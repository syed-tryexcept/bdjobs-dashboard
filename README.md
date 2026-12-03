# Bdjobs Category Job Explorer

Streamlit dashboard: bdjobs.com-er category bachai kore (1/2/3 ta ba shob) job list + details (salary, location,
deadline, education...) filter kore Excel/CSV download.

## Local run
```
pip install -r requirements.txt
streamlit run app.py
```

## Streamlit Community Cloud (GitHub repo theke)
1. Ei folder-er file gulo GitHub repo-te push koro (private-o cholbe).
2. share.streamlit.io -> New app -> repo, branch, main file `app.py`.
3. Jodi API 401/403 dey: App settings -> Secrets e dao
   `TOKEN_URL = "<login.bdjobs.com GetToken URL>"` (repo-te commit korbe na).

Note: shob category + details ek sathe nile onek somoy lage (~5,000+ request). Cloud-e prothome category list
(details chhara) nao, filter kore tarpor dorkari job-er details nao.

## GitHub Pages (static HTML, Python server lage na)
Streamlit GitHub Pages-e chole na. Tai static version:
```
python build_static.py --cache ..\details_cache.jsonl
git add docs/index.html build_static.py
git commit -m "Update static dashboard"
git push
```
Tarpor repo Settings -> Pages -> Deploy from a branch -> `main` / `/docs`.
Data HTML-er bhitor snapshot hishabe embed thake; update korte `build_static.py` abar chalao ar push koro.
