# app.py - Bdjobs Category Job Explorer (Streamlit dashboard)
import pandas as pd
import streamlit as st
import bdjobs_core as core

st.set_page_config(page_title="Bdjobs Category Job Explorer", page_icon="🔎", layout="wide")


def _token_url():
    try:
        return st.secrets.get("TOKEN_URL")      # optional: Streamlit secrets e rakho
    except Exception:
        return None


@st.cache_resource
def get_client(token_url):
    return core.Client(token_url)


@st.cache_data(ttl=3600, show_spinner="Category list ana hocche...")
def get_cats(token_url):
    return get_client(token_url).categories()


def rebuild():
    st.session_state.rows, st.session_state.flat = core.build_rows(
        st.session_state.jobs, st.session_state.cat_of, st.session_state.details)


for k, v in {"jobs": {}, "cat_of": {}, "details": {}, "rows": [], "flat": {}}.items():
    st.session_state.setdefault(k, v)

token_url = _token_url()
client = get_client(token_url)
cats = get_cats(token_url)

st.title("🔎 Bdjobs Category Job Explorer")
if not cats:
    st.error("Category list ana gelo na. Internet/API check koro. " + (client.last_error or ""))
    st.stop()

label_to_id = {f"{n} ({t})": cid for cid, n, t in cats}
id_to_name = {cid: n for cid, n, _ in cats}

# ------------------------------------------------------------------ sidebar
with st.sidebar:
    st.header("1) Category")
    all_cats = st.checkbox("Shob category (ALL)")
    chosen = st.multiselect("Ek ba ekadhik category", list(label_to_id), disabled=all_cats,
                            placeholder="Category bachai koro")
    limit = st.number_input("Prottek category theke max job (0 = shob)", min_value=0, max_value=5000, value=0, step=50)
    with_details = st.checkbox("Details-o nao (salary, education, deadline...)", value=True,
                               help="Slow: protita job-er jonno alada request. Pore filter kore sudhu dorkari job-er details-o nite paro.")
    workers = st.slider("Parallel request", 1, 8, 4)
    go = st.button("Fetch jobs", type="primary", width="stretch")
    if st.session_state.jobs and st.button("Shob data mucho", width="stretch"):
        for k in ("jobs", "cat_of", "details", "rows", "flat"):
            st.session_state[k] = {} if k in ("jobs", "cat_of", "details", "flat") else []
        st.rerun()

# ------------------------------------------------------------------ fetch
if go:
    ids = [c[0] for c in cats] if all_cats else [label_to_id[x] for x in chosen]
    if not ids:
        st.warning("Kom-pokkhe ekta category bachai koro ba ALL tick koro.")
        st.stop()
    jobs, cat_of = {}, {}
    prog = st.progress(0.0, text="Job list ana hocche...")
    for n, cid in enumerate(ids, 1):
        name = id_to_name[cid]
        prog.progress((n - 1) / len(ids), text=f"[{n}/{len(ids)}] {name}")
        for j in client.list_jobs(cid, limit or None):
            jid = core.job_id_of(j)
            jobs.setdefault(jid, j)
            if name not in cat_of.setdefault(jid, []):
                cat_of[jid].append(name)
    prog.empty()
    if not jobs:
        st.error("Kono job paoa gelo na. " + (client.last_error or ""))
        st.stop()
    st.session_state.jobs, st.session_state.cat_of, st.session_state.details = jobs, cat_of, {}
    if with_details:
        prog = st.progress(0.0, text="Details ana hocche...")
        res = client.details(list(jobs), workers, lambda d, t: prog.progress(d / t, text=f"Details {d}/{t}"))
        st.session_state.details = res
        prog.empty()
    rebuild()

# ------------------------------------------------------------------ results
if not st.session_state.rows:
    st.info("Bam pashe category bachai kore **Fetch jobs** chap.")
    st.stop()

df = pd.DataFrame(st.session_state.rows)
c1, c2, c3, c4 = st.columns([2, 2, 2, 1])
q = c1.text_input("Title / Company khujo")
loc = c2.text_input("Location")
cat_f = c3.multiselect("Category filter", sorted({c.strip() for s in df["Category"] for c in s.split(",") if c.strip()}))
only_sal = c4.checkbox("Salary ache")

m = pd.Series(True, index=df.index)
if q:
    m &= (df["Job Title"].astype(str) + " " + df["Company"].astype(str)).str.contains(q, case=False, na=False)
if loc:
    m &= df["Job Location"].astype(str).str.contains(loc, case=False, na=False)
if cat_f:
    m &= df["Category"].apply(lambda s: any(c in s for c in cat_f))
if only_sal:
    m &= df["Salary"].astype(str).str.strip().ne("")
dff = df[m]

k1, k2, k3 = st.columns(3)
k1.metric("Mot job", len(df))
k2.metric("Filter-er por", len(dff))
k3.metric("Details ache", int(dff["Has details"].sum()))

missing = [jid for jid, has in zip(dff["Job ID"], dff["Has details"]) if not has]
if missing and st.button(f"Filter kora {len(missing)} ta job-er details nao"):
    prog = st.progress(0.0, text="Details ana hocche...")
    res = client.details(missing, workers, lambda d, t: prog.progress(d / t, text=f"Details {d}/{t}"))
    st.session_state.details.update(res)
    prog.empty()
    rebuild()
    st.rerun()

show_cols = [c for c in core.COLS if c != "Job ID"]
st.dataframe(dff[show_cols], width="stretch", hide_index=True, height=560,
             column_config={"Link": st.column_config.LinkColumn("Link", display_text="Open")})

d1, d2, _ = st.columns([1, 1, 4])
sel_rows = [r for r, keep in zip(st.session_state.rows, m) if keep]
sel_flat = {r["Job ID"]: st.session_state.flat[r["Job ID"]] for r in sel_rows}
d1.download_button("⬇ Excel", core.to_excel_bytes(sel_rows, sel_flat), "bdjobs_jobs.xlsx",
                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch")
d2.download_button("⬇ CSV", dff[show_cols].to_csv(index=False).encode("utf-8-sig"), "bdjobs_jobs.csv",
                   "text/csv", width="stretch")
