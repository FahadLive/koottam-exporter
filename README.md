# koottam-export

> Unofficial scraper to export event data from [koottam.tinkerhub.org](https://koottam.tinkerhub.org).

**What it does:** Visits the Koottam events dashboard, scrapes event details (name, dates, location, attendees, ratings, photos), exports `events.xlsx`, and auto-generates a visual HTML dashboard.

---

## ⚠️ Disclaimer

**This project is NOT affiliated with, endorsed by, or approved by TinkerHub.**

It is intended **only for members of the core team** who have legitimate access to the Koottam platform. This tool exists because no official export API exists — use it responsibly and respect the platform's terms of service.

**This software is provided "as-is" without warranty of any kind.** The author shall not be liable for any damages, data loss, or issues arising from the use of this code. Use at your own risk.

---

## Prerequisites

- **Python 3.12 or later**
- **Google Chrome** (browser used to extract your session token)

---

## One-Command Run (Recommended)

From the project root, run:

```bash
python run_all.py
```

This single command will:

1. Create `.venv` if missing
2. Install required Python dependencies
3. Install Playwright Chromium
4. Ask for your **section ID** in terminal
5. Run the scraper
6. Generate an HTML dashboard from scraped data
7. Open the dashboard automatically in your default browser

If you do not want auto-open behavior, run:

```bash
python run_all.py --no-open-dashboard
```

Warning: If you skip dashboard opening for a second time, the browser will be opened automatically and the process will continue.

If you enter a section ID, output files are section-aware:

- `events_<section-id>.xlsx`
- `event_urls_<section-id>.txt`
- `dashboard_<section-id>.html`
- `dashboard_<section-id>_data.js`
- `photos/<section-id>/...`

---

## Step-by-Step Setup

### Step 1: Install Python

If you don't have Python installed yet, download it from [python.org](https://www.python.org/downloads/).

Verify it's installed:

```bash
python --version
# Should output Python 3.12.x or higher
```

### Step 2: Install Dependencies

Open your terminal and run:

```bash
pip install openpyxl playwright
```

This installs:

- `openpyxl` — for generating the Excel file
- `playwright` — for automating the browser

### Step 3: Install Chromium Browser

Playwright needs Chromium to run. Install it with:

```bash
playwright install chromium
```

### Step 4: Get Your Session Token

The scraper needs your logged-in session from the Koottam site. Here's how to get it:

1. Open [koottam.tinkerhub.org](https://koottam.tinkerhub.org) in **Chrome**
2. Log in if prompted
3. Press **F12** to open Developer Tools
4. Click the **Console** tab
5. Paste the following line and press **Enter**:

```javascript
localStorage.getItem("user-storage");
```

6. Copy the entire output — it looks like a large JSON string wrapped in quotes
7. **Do not** close Chrome or clear local storage

### Step 5: Run the Scraper

In your terminal, run:

```bash
python main.py
```

On first run, it will ask you to paste your session token:

```
Paste the value here then press ENTER:
> [paste the token you copied]
```

The script will save this as `session.json` so you don't have to paste it again.

---

## Usage

Once `session.json` exists, just run:

```bash
python main.py
```

Each run will:

1. Open Chrome and log you in automatically via the saved session
2. Collect URLs for all past events (skips events without submitted reports)
3. Visit each event page and scrape details
4. Download banners and photos into `photos/<event-name>/`
5. Export everything to `events.xlsx`
6. Build a visual dashboard page (`dashboard.html`) plus the companion `dashboard_data.js` file it loads in the browser

With `--section-id`, files become section-specific (`events_<id>.xlsx`, `dashboard_<id>.html`, `event_urls_<id>.txt`).

If a session expires (you see a login page), delete `session.json` and run `python main.py` again to re-enter your token.

---

## Output Files

| File / Folder    | Description                                                  |
| ---------------- | ------------------------------------------------------------ |
| `events.xlsx`    | Spreadsheet with all event data                              |
| `dashboard.html` | Visual HTML dashboard for explored/scraped events          |
| `dashboard_data.js` | Companion data file loaded by the dashboard             |
| `photos/`        | Folder containing downloaded images, organized by event name |
| `session.json`   | Your saved browser session (keep this private)               |
| `event_urls.txt` | Cached list of event URLs (skips re-scraping the list)       |

---

## Troubleshooting

**Login failed / redirected to signin page**

> Your session has expired. Delete `session.json` and run `python main.py` to get a fresh token.

**Browser window didn't open**

> Make sure Chromium installed successfully. If you see errors, run `playwright install chromium` again.

**No events found**

> Check that you are a host/organizer on the Koottam platform and that past events with submitted reports exist.

---

## License

Copyright (c) 2025 — Released under the [MIT License](LICENSE).

Permission is hereby granted, free of charge, to any person obtaining a copy of this software to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software.

**THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND.** For full details, see the [MIT License](LICENSE).
