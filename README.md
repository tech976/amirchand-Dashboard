# ACJK Sentiment Dashboard

![Dashboard preview](docs/preview.png)

Cross-platform sentiment analysis dashboard for **Amir Chand Jagdish Kumar (Exports) Ltd.** — built by DigiVeritaz.

Covers 10 data sources (Ambitionbox, Google Reviews, YouTube — Aeroplane Rice, YouTube — ACJK IPO, Reddit, Quora, MoneyControl Forum, E-commerce reviews, Broker & Analyst reports, Trade & Regulatory disclosures) with **895 records** across **Apr 2018 – Jun 2026**.

---

## Quick start

Two ways to view the dashboard:

### Option 1 — Just open it (zero setup)

Open `index.html` in any modern browser (Chrome, Edge, Safari, Firefox).

> **Note:** Some browsers block `fetch()` from `file://` URLs. If charts appear empty, use Option 2.

### Option 2 — Serve locally (recommended)

From the dashboard folder:

```bash
# Python 3
python -m http.server 8000

# Or Node
npx http-server -p 8000
```

Then open <http://localhost:8000>.

### Option 3 — Deploy free

Drop this whole folder into:

- **Vercel**: `vercel deploy` (or drag into the Vercel dashboard)
- **Netlify**: drag-and-drop the folder
- **GitHub Pages**: push to a repo, enable Pages on the main branch
- **Cloudflare Pages**: connect a repo or upload the folder

All are static — no build step, no server, no API keys.

---

## What's inside

```
ACJK_Dashboard/
├── index.html                  # Main dashboard shell
├── README.md                   # This file
├── assets/
│   ├── css/style.css           # All styling (dark mode included)
│   └── js/
│       ├── data-loader.js      # Loads JSON files into window.DATA
│       ├── charts.js           # Chart.js configurations
│       └── main.js             # KPIs, panels, filters, theme toggle
├── data/                       # All sentiment data as JSON
│   ├── dashboard_meta.json
│   ├── ambitionbox.json
│   ├── google_reviews.json
│   ├── youtube_aeroplane.json
│   ├── youtube_acjk_ipo.json
│   ├── reddit.json
│   ├── quora.json
│   ├── moneycontrol.json
│   ├── ecommerce.json
│   ├── broker_analyst.json
│   └── trade_regulatory.json
├── scripts/
│   └── extract_data.py         # Regenerate JSON from the Excel report
└── docs/
    └── methodology.md          # How sentiment was classified
```

---

## Updating the data

The dashboard reads from JSON files in `/data/`. To refresh after new data lands in the Excel report:

```bash
python scripts/extract_data.py path/to/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx data/
```

This regenerates all 8 JSON files. Just reload the browser — no rebuild needed.

---

## Stack

- **HTML / CSS / Vanilla JS** — no framework, no build step
- **Chart.js 4.4** — all visualizations
- **Inter** font from Google Fonts
- **Single-page** — everything renders in one screen

Designed to be readable, hackable, and easy to drop into any hosting setup.

---

## Features

- 4 KPI tiles (total records, pre-listing sentiment, post-listing bearish %, brand health)
- Stacked horizontal bar — sentiment by source
- Side-by-side narrative comparison — pre-listing vs post-listing
- MoneyControl daily trend (75 days, stacked bullish/bearish/neutral)
- Top themes horizontal bar (Price Target, Fraud/Governance, etc.)
- Top 10 user concentration chart (flags rajbha73's 44% dominance)
- Reddit panel — OP loss %, CMP vs issue, sentiment breakdown
- Google Reviews star distribution
- **Comment Explorer** — searchable, filterable table across all 7 sources with pagination
- Platform-by-platform breakdown cards
- Dark mode toggle (persists across sessions)
- Mobile responsive

---

## Branding

- Primary: `#C4D600` (DigiVeritaz lime)
- Accent: `#9DB800` (dark lime — for contrast on white)
- Text: `#111111`
- Font: Inter (headings & body), JetBrains Mono (footer meta)

Edit `assets/css/style.css` — the brand variables are at the top under `:root`.

---

## Notes

- The dashboard is **read-only**. No writes back to the Excel file or any database.
- ACJK IPO YouTube comments are listed in the Explorer as "neutral" because per-comment sentiment classification wasn't carried over from the Excel report (it had aggregate counts only). Run a classifier over `youtube_acjk_ipo.json` if you want per-comment sentiment.
- The "Insights" / "Reputational signals" sections from the Excel summary sheets are intentionally **not** in this dashboard — per the latest brief, narrative takeaways were removed and only data lives here.

---

## License & use

Internal DigiVeritaz deliverable. Not licensed for redistribution outside the client engagement.
