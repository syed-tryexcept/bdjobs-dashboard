"""bdjobs_core.py - bdjobs.com API theke job list/details tana ar Excel banano (dashboard er engine)."""
import os, re, io, json, time, html, threading
from concurrent.futures import ThreadPoolExecutor, as_completed
import requests
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

API = "https://api.bdjobs.com/jobs/api/v1"
CAT_URL = "https://storage.googleapis.com/bdjobs-home-static/CategorywiseJobStats.json"
RPP = 50

SEARCH_KEYS = ["Icat", "industry", "category", "org", "jobNature", "Fcat", "location", "Qot", "jobType",
               "jobLevel", "postedWithin", "deadline", "keyword", "pg", "qAge", "Salary", "experience",
               "gender", "MExp", "genderB", "MPostings", "MCat", "version", "rpp", "Newspaper", "armyp",
               "QDisablePerson", "pwd", "workplace", "facilitiesForPWD", "SaveFilterList", "UserFilterName",
               "HUserFilterName", "earlyJobAccess", "ToggleJobs", "isFresher"]

COLS = ["Category", "Job ID", "Job Title", "Company", "Vacancies", "Job Location", "Salary", "Education",
        "Experience", "Application Deadline", "Posted On", "Job Nature", "Job Level", "Age", "Gender",
        "Workplace", "Link"]

# Excel column -> key pattern (lowercase, shudhu a-z0-9). Age match = age priority.
FIELDS = [
    ("Job Title",            [r"^jobtitle$", r"^title$", r"^jobname$", r"^position", r"title"]),
    ("Company",              [r"^companyname$", r"^organization", r"^orgname", r"company", r"employer"]),
    ("Vacancies",            [r"vacanc"]),
    ("Job Location",         [r"^joblocation", r"^location", r"district", r"city", r"location"]),
    ("Salary",               [r"^salaryrange$", r"^salary$", r"^salary", r"salary"]),
    ("Education",            [r"^education", r"^edu", r"education"]),
    ("Experience",           [r"^experience", r"^exp(?!ir)", r"experience"]),
    ("Application Deadline", [r"^deadline$", r"^applicationdeadline", r"^deadline(?!db)", r"deadline"]),
    ("Posted On",            [r"^posteddate", r"^posted", r"^publish", r"^postdate"]),
    ("Job Nature",           [r"^jobnature", r"^nature", r"^jobtype", r"^employmentstatus", r"^employment"]),
    ("Job Level",            [r"^joblevel", r"^level"]),
    ("Age",                  [r"^age", r"^agerange"]),
    ("Gender",               [r"^gender"]),
    ("Workplace",            [r"^workplace"]),
]
FIELDS = [(c, [re.compile(p) for p in ps]) for c, ps in FIELDS]


# ------------------------------------------------------------------ JSON helpers
def find_jobs(obj):
    best = []

    def walk(o):
        nonlocal best
        if isinstance(o, list):
            if o and all(isinstance(x, dict) for x in o) and any(re.search(r"job_?id", k, re.I) for k in o[0]):
                if len(o) > len(best):
                    best = o
            for x in o:
                walk(x)
        elif isinstance(o, dict):
            for v in o.values():
                walk(v)

    walk(obj)
    return best


def find_total(obj):
    if isinstance(obj, (int, float)) and not isinstance(obj, bool):
        return int(obj)
    if isinstance(obj, dict):
        for k, v in obj.items():
            if re.search(r"total|count", k, re.I) and isinstance(v, (int, float)) and not isinstance(v, bool):
                return int(v)
        for v in obj.values():
            t = find_total(v)
            if t is not None:
                return t
    if isinstance(obj, list):
        for v in obj:
            t = find_total(v)
            if t is not None:
                return t
    return None


def clean(v):
    if v is None:
        return ""
    if not isinstance(v, str):
        return v
    v = re.sub(r"<(br|/p|/li|/h\d|/div|/tr)[^>]*>", "\n", v, flags=re.I)
    v = re.sub(r"<[^>]+>", " ", v)
    v = html.unescape(v).replace("\xa0", " ")
    v = re.sub(r"[ \t]+", " ", v)
    v = re.sub(r"\n\s*\n+", "\n", v).strip()
    return v[:30000]


def flatten(o, prefix="", out=None):
    out = {} if out is None else out
    if isinstance(o, dict):
        for k, v in o.items():
            flatten(v, f"{prefix}.{k}" if prefix else k, out)
    elif isinstance(o, list):
        if all(not isinstance(x, (dict, list)) for x in o):
            out[prefix] = ", ".join(str(clean(x)) for x in o if x not in (None, ""))
        else:
            for i, x in enumerate(o[:50]):
                flatten(x, f"{prefix}[{i}]", out)
    else:
        out[prefix] = clean(o)
    return out


def _norm(key):
    last = re.sub(r"\[\d+\]", "", key.split(".")[-1])
    return re.sub(r"[^a-z0-9]", "", last.lower())


def _prep(flat):
    return [(_norm(k), v) for k, v in flat.items() if v not in ("", None)]


def _pick(*preps):
    row = {}
    for col, pats in FIELDS:
        val = ""
        for pr in preps:
            for p in pats:
                for nk, v in pr:
                    if p.search(nk):
                        val = v
                        break
                if val != "":
                    break
            if val != "":
                break
        row[col] = val
    return row


def job_id_of(job):
    for k, v in job.items():
        if re.fullmatch(r"job_?id", k, re.I) and v not in (None, ""):
            return str(v)
    return None


def build_rows(jobs, cat_of, details):
    """jobs{jid:listdict}, cat_of{jid:[names]}, details{jid:json|None} -> (rows, all_flat)"""
    rows, all_flat = [], {}
    for jid, j in jobs.items():
        fl = flatten(j)
        fd = flatten(details[jid]) if details.get(jid) else {}
        row = _pick(_prep(fd), _prep(fl))
        row["Category"] = ", ".join(cat_of.get(jid, []))
        row["Job ID"] = jid
        row["Link"] = f"https://bdjobs.com/h/details/{jid}?ln=1"
        row["Has details"] = bool(fd)
        rows.append(row)
        all_flat[jid] = {**{"list." + k: v for k, v in fl.items()}, **{"detail." + k: v for k, v in fd.items()}}
    return rows, all_flat


# ------------------------------------------------------------------ Excel
def to_excel_bytes(rows, all_flat):
    wb = Workbook()
    ws = wb.active
    ws.title = "Jobs"
    ws.append(COLS)
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in rows:
        ws.append([r.get(c, "") for c in COLS])
        cell = ws.cell(row=ws.max_row, column=len(COLS))
        cell.hyperlink = r["Link"]
        cell.font = Font(color="0563C1", underline="single")
    widths = {"Category": 24, "Job ID": 10, "Job Title": 42, "Company": 32, "Vacancies": 10, "Job Location": 28,
              "Salary": 22, "Education": 40, "Experience": 22, "Application Deadline": 18, "Posted On": 16,
              "Job Nature": 14, "Job Level": 14, "Age": 12, "Gender": 10, "Workplace": 12, "Link": 38}
    for i, c in enumerate(COLS, 1):
        ws.column_dimensions[get_column_letter(i)].width = widths.get(c, 14)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = ws.dimensions

    ws2 = wb.create_sheet("All fields")
    keys = []
    seen = set()
    for f in all_flat.values():
        for k in f:
            if k not in seen:
                seen.add(k)
                keys.append(k)
    keys = keys[:300]
    ws2.append(["Job ID"] + keys)
    for c in ws2[1]:
        c.font = Font(bold=True)
    for jid, f in all_flat.items():
        ws2.append([jid] + [f.get(k, "") for k in keys])
    ws2.freeze_panes = "B2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ------------------------------------------------------------------ API client
class Client:
    def __init__(self, token_url=None, cache_file="details_cache.jsonl", delay=0.3):
        self.s = requests.Session()
        self.s.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json, text/plain, */*",
                               "Origin": "https://bdjobs.com", "Referer": "https://bdjobs.com/"})
        self.token_url = token_url
        self.delay = delay
        self.cache, self.cache_file = {}, cache_file
        self.lock = threading.Lock()
        self.last_error = ""
        self._load_cache()

    # --- cache (disk e lekha jay na hole shudhu memory te)
    def _load_cache(self):
        try:
            if self.cache_file and os.path.exists(self.cache_file):
                for line in open(self.cache_file, encoding="utf-8"):
                    try:
                        o = json.loads(line)
                        self.cache[o["id"]] = o["data"]
                    except Exception:
                        pass
        except Exception:
            pass

    def _save_cache(self, jid, data):
        try:
            if self.cache_file:
                with open(self.cache_file, "a", encoding="utf-8") as f:
                    f.write(json.dumps({"id": jid, "data": data}, ensure_ascii=False) + "\n")
        except Exception:
            pass

    # --- token (shudhu 401/403 dile dorkar)
    def _refresh_token(self):
        if not self.token_url:
            self.last_error = "API 401/403 dilo - TOKEN_URL (login.bdjobs.com GetToken URL) set koro."
            return False
        try:
            r = requests.get(self.token_url, headers={"Origin": "https://bdjobs.com", "Referer": "https://bdjobs.com/",
                                                      "User-Agent": "Mozilla/5.0"}, timeout=30)
            tok = None
            try:
                j = r.json()
                if isinstance(j, str):
                    tok = j
                elif isinstance(j, dict):
                    for k, v in j.items():
                        if re.search(r"token", k, re.I) and isinstance(v, str):
                            tok = v
                            break
                    if not tok:
                        for v in j.values():
                            if isinstance(v, str) and len(v) > 40:
                                tok = v
            except Exception:
                tok = r.text.strip().strip('"')
            if tok:
                self.s.headers["Authorization"] = f"Bearer {tok}"
                return True
        except Exception as e:
            self.last_error = f"token fetch fail: {e}"
        return False

    def get_json(self, url, params=None, tries=4):
        for i in range(tries):
            try:
                r = self.s.get(url, params=params, timeout=40)
                if r.status_code in (401, 403):
                    if i == 0 and self._refresh_token():
                        continue
                    self.last_error = f"auth fail {r.status_code}"
                    return None
                if r.status_code == 429 or r.status_code >= 500:
                    time.sleep(3 * (i + 1))
                    continue
                r.raise_for_status()
                return r.json()
            except Exception as e:
                self.last_error = str(e)
                time.sleep(2)
        return None

    # --- data
    def categories(self):
        data = self.get_json(CAT_URL) or []
        cats = [(c["Cat_ID"], c["Cat_Name"], c.get("Total", 0)) for c in data if c.get("Cat_ID", 0) > 0]
        return sorted(cats, key=lambda c: c[1].lower())

    @staticmethod
    def _params(cat, pg):
        p = {k: "" for k in SEARCH_KEYS}
        p.update({"category": cat, "pg": pg, "rpp": RPP, "ToggleJobs": "true", "isFresher": "false"})
        return p

    def list_jobs(self, cat_id, limit=None, on_page=None):
        jobs, seen, pg, total = [], set(), 1, None
        cnt = self.get_json(f"{API}/JobSearch/GetJobSearchCount", self._params(cat_id, 1))
        if cnt is not None:
            total = find_total(cnt)
        while True:
            resp = self.get_json(f"{API}/JobSearch/GetJobSearch", self._params(cat_id, pg))
            if resp is None:
                break
            fresh = []
            for j in find_jobs(resp):
                jid = job_id_of(j)
                if jid and jid not in seen:
                    seen.add(jid)
                    fresh.append(j)
            if on_page:
                on_page(pg, len(fresh), total)
            if not fresh:
                break
            jobs += fresh
            if limit and len(jobs) >= limit:
                return jobs[:limit]
            if total and len(jobs) >= total:
                break
            pg += 1
            if pg > 200:
                break
            time.sleep(0.5)
        return jobs

    def _detail(self, jid):
        if jid in self.cache:
            return self.cache[jid]
        d = self.get_json(f"{API}/JobSubsystem/jobDetails", {"jobId": jid, "ln": 1, "IsCorporate": "false"})
        if d is not None:
            with self.lock:
                self.cache[jid] = d
                self._save_cache(jid, d)
        time.sleep(self.delay)
        return d

    def details(self, ids, workers=4, on_progress=None):
        """ids -> {jid: json|None}. on_progress(done,total) shudhu main thread theke dake."""
        out, done = {}, 0
        with ThreadPoolExecutor(max_workers=workers) as ex:
            futs = {ex.submit(self._detail, i): i for i in ids}
            for f in as_completed(futs):
                out[futs[f]] = f.result()
                done += 1
                if on_progress:
                    on_progress(done, len(ids))
        return out
