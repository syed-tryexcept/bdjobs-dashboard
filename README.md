# Bdjobs Category Job Explorer

A Python-powered job exploration dashboard for browsing and filtering job listings from **Bdjobs.com** by category.

Explore job opportunities, view detailed job information, filter relevant listings, and export job data to Excel or CSV — all through a simple Streamlit dashboard.

---

## Overview

**Bdjobs Category Job Explorer** is a Streamlit-based dashboard designed to make browsing job opportunities easier and more organized.

Users can select one, multiple, or all job categories (1/2/3 or all), browse available job listings, and access detailed job information such as salary, location, application deadline, and educational requirements.

The project also provides filtering and Excel/CSV export functionality for convenient job data analysis.

## Key Features

- **Category-Based Browsing:** Select individual categories, multiple categories, or all available categories.
- **Job Listings:** Browse job opportunities organized by selected categories.
- **Detailed Job Information:** View salary, location, application deadline, educational requirements, and other available details.
- **Job Filtering:** Filter collected job listings based on relevant criteria.
- **Excel & CSV Export:** Download filtered job data for offline use and analysis.
- **Streamlit Dashboard:** Interactive interface for exploring job listings.
- **Static Dashboard:** Generate a static HTML version for GitHub Pages hosting.

## Dashboard Preview

<!-- Add your dashboard screenshot here -->

## Technology Stack

| Technology | Purpose |
|---|---|
| Python | Core programming language |
| Streamlit | Interactive dashboard |
| GitHub Actions | Automated workflow |
| GitHub Pages | Static dashboard hosting |
| HTML | Static dashboard interface |
| Excel / CSV | Job data export |

---

## Getting Started

### 1. Clone the Repository

```bash
git clone https://github.com/syed-tryexcept/bdjobs-dashboard.git
cd bdjobs-dashboard
```

### 2. Install Dependencies

```bash
pip install -r requirements.txt
```

### 3. Run the Dashboard

```bash
streamlit run app.py
```

The dashboard will open in your browser.

---

## Deployment

This project supports two deployment approaches.

### Option 1: Streamlit Community Cloud

Deploy the interactive dashboard using Streamlit Community Cloud.

**Deployment Steps:**

1. Push your project files to a GitHub repository.
2. Visit [Streamlit Community Cloud](https://share.streamlit.io/).
3. Create a new app.
4. Select your GitHub repository.
5. Choose the `main` branch.
6. Set the main application file to `app.py`.
7. Deploy the application.

#### API Configuration

If the Bdjobs API returns a `401` or `403` error, configure the required authentication endpoint through Streamlit Secrets.

Open:

**App Settings → Secrets**

Add the following configuration:

```toml
TOKEN_URL = "<login.bdjobs.com GetToken URL>"
```

Replace the placeholder with the actual Bdjobs GetToken endpoint.

**Important:** Never commit API credentials, authentication tokens, or private configuration details to your public GitHub repository.

### Option 2: GitHub Pages (Static HTML)

GitHub Pages cannot directly run a Streamlit application or a Python server.

For this reason, the project includes a static HTML dashboard generation approach.

The static version uses pre-generated job data embedded into HTML.

**Generate the Static Dashboard:**

```bash
python build_static.py --cache ../details_cache.json
```

Commit and push the generated files:

```bash
git add docs/index.html build_static.py
git commit -m "Update static dashboard"
git push
```

**Enable GitHub Pages:**

1. Open your GitHub repository.
2. Navigate to **Settings → Pages**.
3. Under Build and deployment, select **Deploy from a branch**.
4. Select the `main` branch.
5. Select the `/docs` folder.
6. Save your settings.

GitHub Pages will publish the static dashboard.

**Updating the Static Dashboard:**

Whenever you want to update the static version:

1. Run `build_static.py` again.
2. Generate the updated HTML file.
3. Commit and push the updated files to GitHub.

The published dashboard will reflect the newly generated snapshot after deployment.

---

## Performance Considerations

Fetching job listings and detailed information together can be relatively slow because it may involve approximately 5,000+ requests.

For better performance, especially when deploying to Streamlit Community Cloud:

- Initially fetch the category-based job listings without requesting all job details.
- Allow users to filter the available job listings.
- Fetch detailed information only for the jobs they actually need.

This approach helps reduce unnecessary API requests and improves the browsing experience.

---

## Project Files

| File / Directory | Description |
|---|---|
| `app.py` | Main Streamlit dashboard application |
| `bdjobs_core.py` | Core job-related functionality |
| `build_static.py` | Static HTML dashboard generator |
| `requirements.txt` | Python dependencies |
| `docs/` | GitHub Pages static website |
| `.github/workflows/` | GitHub Actions workflows |
| `README.md` | Project documentation |

---

## License

This project is licensed under the [MIT License](LICENSE).

---

## Author

**Syed AI-Amin**

GitHub: [@syed-tryexcept](https://github.com/syed-tryexcept)

Repository: [bdjobs-dashboard](https://github.com/syed-tryexcept/bdjobs-dashboard)

---

*Built with Python and Streamlit to make job exploration easier.*
