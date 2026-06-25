# Scripts

## Two pipelines

### Pipeline A: Build the Excel report (one-time)

| # | Script | What it does |
|---|---|---|
| 01 | `01_build_initial_report.py` | Builds the initial workbook (Ambitionbox + YouTube Aeroplane + YouTube ACJK IPO) |
| 02 | `02_add_google_reviews.py` | Adds Google Reviews — 37 reviews from PDF OCR |
| 03 | `03_add_reddit.py` | Adds Reddit r/IPO_India thread (23 comments from PDF) |
| 04 | `04_rename_and_add_quora.py` | Renames sheets to platform-prefixed format + adds Quora |
| 05 | `05_add_moneycontrol.py` | Adds MoneyControl Forum (323 comments + users + trend) |
| 06 | `06_build_master_dashboard.py` | Rebuilds Master Summary as dashboard |
| 07 | `07_polish_dashboard.py` | Adds weekly aggregated trend bars |
| 08 | `08_rework_youtube.py` | Filters out Food and Travel (8 real comments) |
| 09 | `09_remove_takeaways.py` | Removes Key takeaways / insights sections |
| 10 | `10_add_aeroplane_reviews.py` | Adds 200 customer reviews (Amazon + Flipkart + Pricee + brokers + RHP) |

These scripts use `openpyxl` and produce a DigiVeritaz-branded Excel workbook.

### Pipeline B: Refresh the web dashboard

| Script | What it does |
|---|---|
| `extract_data.py` | Reads the Excel report, writes JSON files into `../data/` |

Run after updating the Excel report to refresh the web dashboard data:

```bash
python extract_data.py path/to/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx ../data/
```

## Dependencies

```bash
pip install openpyxl pandas
```
