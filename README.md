# fitness-dashboard

I got tired of having my fitness data spread across three apps with no way to see it together. This pulls OrangeTheory workout emails, Garmin activity exports, and smart scale data into one place, then builds an HTML dashboard you just open in a browser. No subscription, no server, no third-party app sitting between you and your own data.

![Dashboard preview](https://img.shields.io/badge/stack-Python%20%7C%20Gmail%20API%20%7C%20Chart.js-informational?style=flat&color=E8634A)

Built with Python and Claude Code. Covers Gmail OAuth, parsing emails, combining data from multiple sources, and Chart.js charts. A real pipeline, not a tutorial project.

---

## What it does

1. **`otf_gmail_pull.py`** — Authenticates with Gmail via OAuth and pulls OTbeatReport workout emails from OrangeTheory Fitness. Parses calories, splat points, heart rate, HR zone breakdown, and treadmill miles into a CSV.
2. **`build_dashboard.py`** — Reads three data sources, computes summaries, and injects everything as JavaScript variables into the HTML template. Outputs a self-contained `katie-fitness-dashboard-built.html` you just open in a browser.
3. **`katie-fitness-dashboard.html`** — The dashboard template. Charts powered by Chart.js, no server needed.

---

## Data sources

| Source | File | How to export |
|---|---|---|
| OTF workout emails | `otf_data.csv` (generated) | Run `otf_gmail_pull.py` |
| Garmin Connect | `Activities.csv` | Garmin Connect > Activities > Export CSV |
| Arboleaf smart scale | `Body Composition-*.xlsx` | Arboleaf app > Profile > Export Data |

---

## Quickstart

### 1. Install dependencies

```bash
pip install google-auth google-auth-oauthlib google-api-python-client beautifulsoup4 openpyxl
```

### 2. Set up Gmail API credentials

- Go to [Google Cloud Console](https://console.cloud.google.com/) > APIs & Services > Credentials
- Create an OAuth 2.0 Client ID (Desktop app)
- Download the JSON and save it as `credentials.json` in this folder
- Enable the Gmail API for your project

### 3. Pull your OTF data

```bash
python3 otf_gmail_pull.py --since 2026-01-01 --dry-run   # preview first
python3 otf_gmail_pull.py --since 2026-01-01              # save to otf_data.csv
```

A browser window will open for Gmail OAuth on first run. Token is saved locally as `token.json`.

### 4. Export Garmin and Arboleaf data

Drop `Activities.csv` and your Arboleaf `.xlsx` export into the same folder.

### 5. Build the dashboard

```bash
python3 build_dashboard.py
```

Open with: `open katie-fitness-dashboard-built.html`

---

## To update

```bash
python3 otf_gmail_pull.py --since YYYY-MM-DD
python3 build_dashboard.py
```

Re-export Garmin and Arboleaf files when you want fresh data from those sources.

---

## Sample data

`sample_data/` contains fictional but realistic CSVs so you can run the pipeline without your own exports. Copy them to the project root to test:

```bash
cp sample_data/otf_data.csv ./otf_data.csv
cp sample_data/Activities.csv ./Activities.csv
```

---

## What the dashboard shows

- **Weekly scorecard** — classes, calories, splat points, treadmill miles, latest weight
- **OTF performance** — monthly class counts, avg pace trend, HR zone breakdown, personal records
- **Running and walking** — recent runs with pace, weekly mileage chart
- **Body composition** — weight trend, body fat %, muscle mass, skeletal muscle %
- **Goals** — progress tracking with context

---

## Security notes

`credentials.json` and `token.json` are gitignored and should never be committed. Your personal data CSVs and built HTML are also gitignored; only the template and scripts are tracked.

---

[katiesalas](https://github.com/katiesalas)
