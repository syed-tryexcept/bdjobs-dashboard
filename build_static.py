"""build_static.py - bdjobs job data theke ekta single-file static dashboard (docs/index.html) banay.
GitHub Pages-e host kora jay (Python server lage na). Data snapshot hishabe HTML-er bhitor embed thake.

Usage:
  python build_static.py --cache ..\\details_cache.jsonl   # local PC: ager scraper-er cache use kore
  python build_static.py --reuse docs/index.html --cache ""  # GitHub Actions: ager data reuse, shudhu notun job-er details ane
  python build_static.py --no-fetch               # notun job-er details tane na
"""
import re, json, time, argparse, os
from datetime import datetime, timezone, timedelta
import bdjobs_core as core

TEMPLATE = r"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Bdjobs Category Job Explorer</title>
<style>
:root{--bg:#f4f6fa;--card:#fff;--ink:#1c2333;--mut:#6b7488;--line:#e3e7ef;--brand:#1d2540;--acc:#3566d6;--accbg:#eaf0fe}
*{box-sizing:border-box}
body{margin:0;font-family:Inter,system-ui,Segoe UI,Roboto,Arial,sans-serif;background:var(--bg);color:var(--ink)}
header{background:var(--brand);color:#fff;padding:22px 26px;display:flex;align-items:baseline;gap:14px;flex-wrap:wrap}
header h1{margin:0;font-size:22px;font-weight:600}
header span{color:#aeb6cf;font-size:13px}
.wrap{display:grid;grid-template-columns:290px 1fr;gap:16px;padding:16px 20px;max-width:1700px;margin:0 auto}
@media(max-width:900px){.wrap{grid-template-columns:1fr}}
.card{background:var(--card);border-radius:10px;box-shadow:0 1px 3px rgba(20,30,60,.08)}
aside.card{padding:14px;align-self:start;position:sticky;top:12px;max-height:calc(100vh - 24px);display:flex;flex-direction:column}
@media(max-width:900px){aside.card{position:static;max-height:none}}
aside h3{margin:0 0 4px;font-size:15px}
aside small{color:var(--mut)}
.row{display:flex;gap:8px;flex-wrap:wrap;align-items:center}
input[type=text],select{padding:8px 10px;border:1px solid #c9cfdc;border-radius:6px;font-size:14px;background:#fff}
button{padding:8px 12px;border:1px solid #c9cfdc;border-radius:6px;background:#fff;cursor:pointer;font-size:13px}
button:hover{background:#f0f3fa}
button.pri{background:var(--acc);color:#fff;border-color:var(--acc)}
button.pri:hover{background:#2b58bd}
button:disabled{opacity:.5;cursor:not-allowed}
#catlist{overflow:auto;margin-top:8px;border-top:1px solid var(--line);padding-top:6px;min-height:120px}
#catlist label{display:flex;align-items:center;gap:8px;padding:5px 4px;border-radius:5px;font-size:14px;cursor:pointer}
#catlist label:hover{background:var(--accbg)}
#catlist .n{margin-left:auto;color:var(--mut);font-size:12px}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px;margin-bottom:12px}
.kpi{padding:14px 16px}
.kpi b{display:block;font-size:26px;margin-top:4px}
.kpi span{color:var(--mut);font-size:13px}
.filters{padding:12px 14px;margin-bottom:12px}
.tablecard{padding:0;overflow:hidden}
.scroll{overflow:auto;max-height:68vh}
table{border-collapse:collapse;width:100%;font-size:13.5px}
th{position:sticky;top:0;background:#f7f9fd;text-align:left;padding:10px 12px;border-bottom:1px solid var(--line);white-space:nowrap}
td{padding:9px 12px;border-bottom:1px solid var(--line);vertical-align:top}
td.t a{color:var(--acc);text-decoration:none;font-weight:500}
td.t a:hover{text-decoration:underline}
td.cat{color:var(--mut);font-size:12px;min-width:140px}
.pager{display:flex;gap:10px;align-items:center;justify-content:space-between;padding:10px 14px;flex-wrap:wrap}
.empty{padding:40px;text-align:center;color:var(--mut)}
.chips{display:flex;gap:6px;flex-wrap:wrap;margin-top:8px}
.chip{background:var(--accbg);color:var(--acc);border-radius:999px;padding:3px 10px;font-size:12px}
</style>
</head>
<body>
<header><h1>Bdjobs Category Job Explorer</h1><span id="upd"></span></header>
<div class="wrap">
  <aside class="card">
    <h3>Category</h3>
    <small>Kichu select na korle shob category dekhabe</small>
    <div class="row" style="margin:10px 0 4px">
      <input type="text" id="catq" placeholder="Category khujo" style="flex:1;min-width:0">
    </div>
    <div class="row">
      <button id="selall">Select all</button>
      <button id="clear">Clear</button>
    </div>
    <div id="catlist"></div>
  </aside>
  <main>
    <div class="kpis">
      <div class="card kpi"><span>Mot job</span><b id="k1">0</b></div>
      <div class="card kpi"><span>Filter-er por</span><b id="k2">0</b></div>
      <div class="card kpi"><span>Salary deya ache</span><b id="k3">0</b></div>
      <div class="card kpi"><span>Selected category</span><b id="k4">All</b></div>
    </div>
    <div class="card filters">
      <div class="row">
        <input type="text" id="q" placeholder="Title / company / education khujo" style="flex:2;min-width:200px">
        <input type="text" id="loc" placeholder="Location (jemon Dhaka)" style="flex:1;min-width:140px">
        <label class="row" style="gap:5px"><input type="checkbox" id="sal"> Salary ache</label>
        <select id="sort">
          <option value="">Sort: default</option>
          <option value="dl">Deadline (nikot-tomo age)</option>
          <option value="title">Title A-Z</option>
          <option value="co">Company A-Z</option>
        </select>
        <button class="pri" id="xlsx">Excel download</button>
        <button id="csv">CSV download</button>
      </div>
      <div class="chips" id="chips"></div>
    </div>
    <div class="card tablecard">
      <div class="scroll">
        <table>
          <thead><tr><th>Job Title</th><th>Company</th><th>Location</th><th>Salary</th><th>Education</th><th>Experience</th><th>Deadline</th><th>Vac.</th><th>Category</th></tr></thead>
          <tbody id="tb"></tbody>
        </table>
        <div class="empty" id="empty" style="display:none">Kono job paoa jay nai.</div>
      </div>
      <div class="pager">
        <span id="pinfo"></span>
        <span class="row"><button id="prev">&larr; Prev</button><button id="next">Next &rarr;</button></span>
      </div>
    </div>
  </main>
</div>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<script>
const DATA = __DATA__;
// row = [title, company, location, salary, education, experience, deadline, vacancies, nature, jobId, [catIdx...]]
const T=0,CO=1,LO=2,SA=3,ED=4,EX=5,DL=6,VA=7,NA=8,ID=9,CT=10;
const PAGE=100;
let selected=new Set(), page=0, view=[];
const $=id=>document.getElementById(id);
const esc=s=>String(s==null?"":s).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const link=id=>"https://bdjobs.com/h/details/"+encodeURIComponent(id)+"?ln=1";

$("upd").textContent="Data snapshot: "+DATA.updated+" \u00b7 "+DATA.rows.length+" jobs";
$("k1").textContent=DATA.rows.length.toLocaleString();

function renderCats(){
  const q=$("catq").value.toLowerCase();
  $("catlist").innerHTML=DATA.cats.map((c,i)=>({c,i})).filter(x=>x.c.name.toLowerCase().includes(q)).map(x=>
    `<label><input type="checkbox" data-i="${x.i}" ${selected.has(x.i)?"checked":""}> ${esc(x.c.name)}<span class="n">${x.c.n}</span></label>`).join("");
}
$("catlist").addEventListener("change",e=>{
  const i=+e.target.dataset.i; e.target.checked?selected.add(i):selected.delete(i); page=0; apply();
});
$("catq").addEventListener("input",renderCats);
$("selall").onclick=()=>{DATA.cats.forEach((_,i)=>selected.add(i)); page=0; renderCats(); apply();};
$("clear").onclick=()=>{selected.clear(); page=0; renderCats(); apply();};
["q","loc","sal","sort"].forEach(id=>$(id).addEventListener("input",()=>{page=0;apply();}));
$("prev").onclick=()=>{if(page>0){page--;draw();}};
$("next").onclick=()=>{if((page+1)*PAGE<view.length){page++;draw();}};

function dlTime(s){const t=Date.parse(s);return isNaN(t)?Infinity:t;}
function apply(){
  const q=$("q").value.trim().toLowerCase(), loc=$("loc").value.trim().toLowerCase(), sal=$("sal").checked;
  view=DATA.rows.filter(r=>{
    if(selected.size && !r[CT].some(i=>selected.has(i))) return false;
    if(q && !((r[T]+" "+r[CO]+" "+r[ED]).toLowerCase().includes(q))) return false;
    if(loc && !String(r[LO]).toLowerCase().includes(loc)) return false;
    if(sal && !String(r[SA]).trim()) return false;
    return true;
  });
  const s=$("sort").value;
  if(s==="dl") view.sort((a,b)=>dlTime(a[DL])-dlTime(b[DL]));
  else if(s==="title") view.sort((a,b)=>String(a[T]).localeCompare(String(b[T])));
  else if(s==="co") view.sort((a,b)=>String(a[CO]).localeCompare(String(b[CO])));
  $("k2").textContent=view.length.toLocaleString();
  $("k3").textContent=view.filter(r=>String(r[SA]).trim()).length.toLocaleString();
  $("k4").textContent=selected.size?selected.size+" ta":"All";
  $("chips").innerHTML=[...selected].slice(0,12).map(i=>`<span class="chip">${esc(DATA.cats[i].name)}</span>`).join("")+(selected.size>12?`<span class="chip">+${selected.size-12}</span>`:"");
  draw();
}
function draw(){
  const rows=view.slice(page*PAGE,(page+1)*PAGE);
  $("tb").innerHTML=rows.map(r=>`<tr>
    <td class="t"><a href="${link(r[ID])}" target="_blank" rel="noopener">${esc(r[T])}</a></td>
    <td>${esc(r[CO])}</td><td>${esc(r[LO])}</td><td>${esc(r[SA])}</td><td>${esc(r[ED])}</td>
    <td>${esc(r[EX])}</td><td>${esc(r[DL])}</td><td>${esc(r[VA])}</td>
    <td class="cat">${esc(r[CT].map(i=>DATA.cats[i].name).join(", "))}</td></tr>`).join("");
  $("empty").style.display=rows.length?"none":"block";
  const a=view.length?page*PAGE+1:0, b=Math.min((page+1)*PAGE,view.length);
  $("pinfo").textContent=a+"\u2013"+b+" / "+view.length;
  $("prev").disabled=page===0; $("next").disabled=(page+1)*PAGE>=view.length;
}
const HEAD=["Category","Job Title","Company","Job Location","Salary","Education","Experience","Application Deadline","Vacancies","Job Nature","Link"];
const out=r=>[r[CT].map(i=>DATA.cats[i].name).join(", "),r[T],r[CO],r[LO],r[SA],r[ED],r[EX],r[DL],r[VA],r[NA],link(r[ID])];
function save(blob,name){const a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove();},500);}
$("csv").onclick=()=>{
  const q=v=>'"'+String(v==null?"":v).replace(/"/g,'""')+'"';
  const txt=[HEAD,...view.map(out)].map(r=>r.map(q).join(",")).join("\r\n");
  save(new Blob(["\ufeff"+txt],{type:"text/csv;charset=utf-8"}),"bdjobs_jobs.csv");
};
$("xlsx").onclick=()=>{
  if(!window.XLSX){alert("Excel library load hoy nai (internet check koro). CSV download use koro.");return;}
  const ws=XLSX.utils.aoa_to_sheet([HEAD,...view.map(out)]);
  ws["!cols"]=[24,40,30,26,20,40,20,16,9,12,36].map(w=>({wch:w}));
  const wb=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb,ws,"Jobs"); XLSX.writeFile(wb,"bdjobs_jobs.xlsx");
};
renderCats(); apply();
</script>
</body>
</html>
"""


def short(v, n=300):
    if v is None:
        return ""
    v = re.sub(r"\s*\n\s*", "; ", str(v)).strip()
    return v[:n]


SA, ED, EX, VA, CT, HD = 3, 4, 5, 7, 10, 11   # row-er column index


def load_prev(path):
    """Ager index.html-er bhitorer DATA = {...} ber kore (purono job-er data reuse korar jonno)."""
    try:
        txt = open(path, encoding="utf-8").read()
        i = txt.index("const DATA = ") + len("const DATA = ")
        data, _ = json.JSONDecoder().raw_decode(txt, i)
        return data
    except Exception:
        return None


def reusable(row):
    if len(row) > HD:
        return bool(row[HD])
    return any(row[i] for i in (SA, ED, EX, VA))     # purono format (HD column nai)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--cache", default="details_cache.jsonl", help="details cache file ('' dile disk cache lagbe na)")
    ap.add_argument("--reuse", help="ager index.html - purono job-er data reuse kore, shudhu notun job-er details ane")
    ap.add_argument("--rebuild-all", action="store_true", help="--reuse thakleo shob job-er details abar ane")
    ap.add_argument("--out", default=os.path.join("docs", "index.html"))
    ap.add_argument("--no-fetch", action="store_true", help="notun job-er details tane na")
    ap.add_argument("--workers", type=int, default=4)
    a = ap.parse_args()

    client = core.Client(cache_file=a.cache or None)
    cats = client.categories()
    if not cats:
        raise SystemExit("Category list ana gelo na: " + client.last_error)

    prev = load_prev(a.reuse) if a.reuse and not a.rebuild_all else None
    prev_rows = {r[9]: r for r in prev["rows"]} if prev else {}

    jobs, cat_of = {}, {}
    for cid, name, _ in cats:
        got = client.list_jobs(cid, on_page=lambda pg, n, t, nm=name: print(f"[{nm}] page {pg}: {n} new"))
        for j in got:
            jid = core.job_id_of(j)
            jobs.setdefault(jid, j)
            if name not in cat_of.setdefault(jid, []):
                cat_of[jid].append(name)
    print("Unique jobs:", len(jobs))

    # API down/block hole purono data mushe felbo na
    if prev_rows and len(jobs) < 0.5 * len(prev_rows):
        raise SystemExit(f"Shotorkota: mot {len(jobs)} job paoa gelo (ager {len(prev_rows)}). API-te shomossa, data bodlano holo na.")

    need = [jid for jid in jobs if jid not in prev_rows or not reusable(prev_rows[jid])]
    print(f"Purono data reuse: {len(jobs) - len(need)}, notun/details baki: {len(need)}")
    todo = [j for j in need if j not in client.cache]
    if todo and not a.no_fetch:
        client.details(todo, a.workers, lambda d, t: print(f"  details {d}/{t}") if d % 100 == 0 else None)

    names = sorted({n for v in cat_of.values() for n in v}, key=str.lower)
    idx = {n: i for i, n in enumerate(names)}
    counts = {n: 0 for n in names}
    for v in cat_of.values():
        for n in v:
            counts[n] += 1

    details = {jid: client.cache.get(jid) for jid in need}
    new_rows, _ = core.build_rows({j: jobs[j] for j in need}, cat_of, details)
    built = {}
    for r in new_rows:
        jid = r["Job ID"]
        built[jid] = [short(r["Job Title"]), short(r["Company"]), short(r["Job Location"]), short(r["Salary"]),
                      short(r["Education"]), short(r["Experience"]), short(r["Application Deadline"], 60),
                      short(r["Vacancies"], 30), short(r["Job Nature"], 40), jid, [],
                      1 if details.get(jid) else 0]

    out_rows = []
    for jid in jobs:
        row = list(built[jid]) if jid in built else list(prev_rows[jid])
        if len(row) <= HD:
            row.append(1)
        row[CT] = sorted(idx[n] for n in cat_of[jid])
        out_rows.append(row)

    cat_list = [{"name": n, "n": counts[n]} for n in names]
    if prev and prev.get("rows") == out_rows and prev.get("cats") == cat_list and os.path.exists(a.out):
        print("No changes - index.html bodlano holo na.")
        return

    data = {"updated": datetime.now(timezone(timedelta(hours=6))).strftime("%Y-%m-%d %H:%M") + " (UTC+6)",
            "cats": cat_list, "rows": out_rows}
    blob = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    blob = blob.replace("</", "<\\/").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")
    os.makedirs(os.path.dirname(a.out) or ".", exist_ok=True)
    with open(a.out, "w", encoding="utf-8") as f:
        f.write(TEMPLATE.replace("__DATA__", blob))
    print(f"Done: {len(out_rows)} jobs -> {a.out} ({os.path.getsize(a.out)/1e6:.1f} MB)")


if __name__ == "__main__":
    main()
