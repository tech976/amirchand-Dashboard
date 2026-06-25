"""
Integrate AEROPLANE_REVIEW.csv into the master Excel report.

New buckets:
  - E-commerce (Amazon + Flipkart + Pricee): 157 reviews
  - Broker & Analyst (IPO Forums + News + Public Forums): 32 entries
  - B2B & Regulatory (IndiaMart + SEBI + Stock data): 11 entries

Adds 6 new sheets:
  - E-commerce - Summary
  - E-commerce - Reviews
  - Broker & Analyst - Summary
  - Broker & Analyst - Detail
  - Trade & Regulatory - Detail
  - (No employer or social - too sparse)

Updates Master Summary dashboard.
"""
import shutil
import re
import pandas as pd
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import Cell

# Brand palette
LIME = "C4D600"; LIME_DARK = "9DB800"; BLACK = "111111"; WHITE = "FFFFFF"
LIGHT_GREY = "F2F2F2"; GREY_BORDER = "D9D9D9"
POS_GREEN = "63BE7B"; POS_GREEN_LIGHT = "D6EAD3"
NEG_RED = "F8696B"; NEG_RED_LIGHT = "F4CCCC"
NEU_AMBER = "FFC107"; NEU_AMBER_LIGHT = "FFF2CC"
MIX_BLUE = "06B6D4"; MIX_BLUE_LIGHT = "D0F1FA"
FONT = "Arial"
thin = Side(border_style="thin", color=GREY_BORDER)
border_all = Border(left=thin, right=thin, top=thin, bottom=thin)


def parse_date(s):
    """Parse date in any of the 3 formats present in the CSV."""
    if pd.isna(s) or not s: return None
    s = str(s).strip()
    # Format 1: "Oct 26 2019" or "May 22 2019"
    for fmt in ("%b %d %Y", "%B %d %Y"):
        try: return datetime.strptime(s, fmt)
        except: pass
    # Format 2: "16-Jun-26"
    try:
        dt = datetime.strptime(s, "%d-%b-%y")
        # pandas defaults 2-digit years to 1969-2068; we want 2018-2026 range to map to 2018+
        if dt.year < 2000: dt = dt.replace(year=dt.year + 100)
        return dt
    except: pass
    # Format 3: "Mar-26" — month-year only
    try:
        dt = datetime.strptime(s, "%b-%y")
        if dt.year < 2000: dt = dt.replace(year=dt.year + 100)
        return dt
    except: pass
    return None


def categorize(platform):
    """Bucket the source_platform into 5 logical groups."""
    p = str(platform).lower()
    if 'amazon' in p or 'pricee' in p:
        return ('E-commerce', 'Amazon')
    elif 'flipkart' in p:
        return ('E-commerce', 'Flipkart')
    elif 'ipo' in p or 'screener' in p:
        return ('Broker & Analyst', 'IPO Forum')
    elif 'news' in p or 'icici' in p or 'jm financial' in p or 'business standard' in p or 'goodreturns' in p or 'scanx' in p:
        return ('Broker & Analyst', 'News/Broker')
    elif 'substack' in p or 'public forum' in p:
        return ('Broker & Analyst', 'Public Forum')
    elif 'stock forum' in p or 'stock data' in p or 'groww' in p or 'axis direct' in p:
        return ('Broker & Analyst', 'Stock platform')
    elif 'indiamart' in p or 'trade platform' in p:
        return ('Trade & Regulatory', 'B2B Trade')
    elif 'sebi' in p or 'bse' in p or 'rhp' in p or 'regulatory' in p:
        return ('Trade & Regulatory', 'Regulatory')
    elif 'glassdoor' in p:
        return ('Other', 'Employer')
    elif 'facebook' in p:
        return ('Other', 'Social')
    return ('Other', 'Other')


def cmap_sentiment(s):
    """Map 4-bucket sentiment to fill color."""
    s = str(s).strip()
    if s == 'Positive': return POS_GREEN_LIGHT
    if s == 'Negative': return NEG_RED_LIGHT
    if s == 'Neutral':  return NEU_AMBER_LIGHT
    if s == 'Mixed':    return MIX_BLUE_LIGHT
    return LIGHT_GREY


# ===== Style helpers =====
def f_title(c, size=16):
    c.font = Font(name=FONT, size=size, bold=True, color=BLACK)
    c.fill = PatternFill("solid", start_color=LIME)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

def f_subtitle(c):
    c.font = Font(name=FONT, size=10, italic=True, color="555555")
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)

def f_section(c):
    c.font = Font(name=FONT, size=12, bold=True, color=WHITE)
    c.fill = PatternFill("solid", start_color=BLACK)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

def f_header(c):
    c.font = Font(name=FONT, size=10, bold=True, color=BLACK)
    c.fill = PatternFill("solid", start_color=LIME)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = border_all

def f_label(c):
    c.font = Font(name=FONT, size=10, bold=True, color=BLACK)
    c.fill = PatternFill("solid", start_color=LIGHT_GREY)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c.border = border_all

def f_cell(c, bold=False, center=False, wrap=False, fill=None):
    c.font = Font(name=FONT, size=10, bold=bold, color=BLACK)
    c.alignment = Alignment(horizontal="center" if center else "left",
                            vertical="center", wrap_text=wrap, indent=0 if center else 1)
    c.border = border_all
    if fill: c.fill = PatternFill("solid", start_color=fill)


# ===== Load source CSV =====
df = pd.read_csv("/mnt/user-data/uploads/AEROPLANE_REVIEW.csv")
df['parsed_date'] = df['date'].apply(parse_date)
df['bucket'] = df['source_platform'].apply(lambda p: categorize(p)[0])
df['sub_bucket'] = df['source_platform'].apply(lambda p: categorize(p)[1])
df['date_iso'] = df['parsed_date'].apply(lambda d: d.strftime('%Y-%m-%d') if (d is not None and pd.notna(d)) else '')

# Split into 3 buckets
ecom = df[df['bucket'] == 'E-commerce'].copy().reset_index(drop=True)
analyst = df[df['bucket'] == 'Broker & Analyst'].copy().reset_index(drop=True)
trade_reg = df[df['bucket'] == 'Trade & Regulatory'].copy().reset_index(drop=True)
other = df[df['bucket'] == 'Other'].copy().reset_index(drop=True)

print(f"E-commerce: {len(ecom)}")
print(f"Broker & Analyst: {len(analyst)}")
print(f"Trade & Regulatory: {len(trade_reg)}")
print(f"Other (Glassdoor/Facebook): {len(other)} — kept in raw CSV, not making own sheet")

# ===== Open workbook =====
src = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
shutil.copy(src, "/home/claude/_backup_pre_aeroplane.xlsx")
wb = load_workbook(src)

# Insert new sheets BEFORE MoneyControl group
target_pos = wb.sheetnames.index("MoneyControl - Summary")


# ============================================
# SHEET 1: E-commerce - Summary
# ============================================
ws = wb.create_sheet("E-commerce - Summary", target_pos); target_pos += 1
ws.sheet_view.showGridLines = False
ws.merge_cells("B2:I2")
ws["B2"] = "E-commerce Customer Reviews — Summary"
f_title(ws["B2"]); ws.row_dimensions[2].height = 32
ws.merge_cells("B3:I3")
ws["B3"] = (f"{len(ecom)} customer reviews from Amazon Direct, Pricee (Amazon aggregator) and Flipkart across "
            f"Aeroplane's product range. Date range: {ecom['parsed_date'].min().strftime('%b %Y')} → "
            f"{ecom['parsed_date'].max().strftime('%b %Y')}.")
f_subtitle(ws["B3"]); ws.row_dimensions[3].height = 28

# Section 1: Key metrics
ws.merge_cells("B5:I5"); ws["B5"] = "1. Key metrics"
f_section(ws["B5"]); ws.row_dimensions[5].height = 22

ecom_pos = (ecom['sentiment_label'] == 'Positive').sum()
ecom_neg = (ecom['sentiment_label'] == 'Negative').sum()
ecom_mix = (ecom['sentiment_label'] == 'Mixed').sum()
ecom_neu = (ecom['sentiment_label'] == 'Neutral').sum()
avg_rating = ecom['star_rating'].dropna().mean()

km_rows = [
    ("Total reviews analysed", f"{len(ecom)}"),
    ("Platforms", "Amazon Direct (84)  •  Pricee Amazon aggregator (55)  •  Flipkart (17)  •  Misc (1)"),
    ("Average star rating", f"{avg_rating:.2f} / 5.0 (across {ecom['star_rating'].notna().sum()} rated reviews)"),
    ("Positive", f"{ecom_pos} reviews  ({ecom_pos/len(ecom)*100:.1f}%)"),
    ("Negative", f"{ecom_neg} reviews  ({ecom_neg/len(ecom)*100:.1f}%)"),
    ("Mixed (good but expensive / quality but slow delivery)", f"{ecom_mix} reviews  ({ecom_mix/len(ecom)*100:.1f}%)"),
    ("Neutral", f"{ecom_neu} reviews  ({ecom_neu/len(ecom)*100:.1f}%)"),
    ("Date range", f"{ecom['parsed_date'].min().strftime('%b %Y')} → {ecom['parsed_date'].max().strftime('%b %Y')}"),
]
r = 6
for label, val in km_rows:
    ws.cell(row=r, column=2, value=label); f_label(ws.cell(row=r, column=2))
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
    ws.cell(row=r, column=3, value=val); f_cell(ws.cell(row=r, column=3), bold=True, center=True)
    for c in range(4, 8): ws.cell(row=r, column=c).border = border_all
    r += 1

# Section 2: Star distribution
ws.merge_cells(start_row=r+1, start_column=2, end_row=r+1, end_column=9)
ws.cell(row=r+1, column=2, value="2. Star rating distribution")
f_section(ws.cell(row=r+1, column=2)); ws.row_dimensions[r+1].height = 22
r += 2

for i, h in enumerate(["Stars", "Count", "Share", "Visual"]):
    f_header(ws.cell(row=r, column=2+i, value=h))
ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
f_header(ws.cell(row=r, column=5, value="Visual"))
ws.row_dimensions[r].height = 22
r += 1

# Only show integer stars (1-5)
star_counts = ecom[ecom['star_rating'].isin([1.0, 2.0, 3.0, 4.0, 5.0])]['star_rating'].value_counts().sort_index(ascending=False).to_dict()
total_rated = sum(star_counts.values())
star_colors = {5: POS_GREEN, 4: "84CC16", 3: NEU_AMBER, 2: "F97316", 1: NEG_RED}
for s in [5, 4, 3, 2, 1]:
    cnt = star_counts.get(s, 0)
    pct = cnt/total_rated if total_rated else 0
    f_cell(ws.cell(row=r, column=2, value=f"{s}★"), bold=True, center=True)
    f_cell(ws.cell(row=r, column=3, value=cnt), center=True)
    ws.cell(row=r, column=4, value=pct); ws.cell(row=r, column=4).number_format = "0.0%"
    f_cell(ws.cell(row=r, column=4), center=True)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
    bar = "█" * int(pct * 40)
    bc = ws.cell(row=r, column=5, value=bar)
    bc.font = Font(name=FONT, size=11, bold=True, color=star_colors[s])
    bc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    bc.border = border_all
    ws.row_dimensions[r].height = 22
    r += 1

# Section 3: Sentiment breakdown
ws.merge_cells(start_row=r+1, start_column=2, end_row=r+1, end_column=9)
ws.cell(row=r+1, column=2, value="3. Sentiment breakdown")
f_section(ws.cell(row=r+1, column=2)); ws.row_dimensions[r+1].height = 22
r += 2

for i, h in enumerate(["Sentiment", "Count", "Share", "Visual"]):
    f_header(ws.cell(row=r, column=2+i, value=h))
ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
f_header(ws.cell(row=r, column=5, value="Visual"))
ws.row_dimensions[r].height = 22
r += 1

sentiments = [
    ("Positive", ecom_pos, POS_GREEN, POS_GREEN_LIGHT),
    ("Mixed", ecom_mix, MIX_BLUE, MIX_BLUE_LIGHT),
    ("Neutral", ecom_neu, NEU_AMBER, NEU_AMBER_LIGHT),
    ("Negative", ecom_neg, NEG_RED, NEG_RED_LIGHT),
]
for senti, cnt, bar_color, fill_color in sentiments:
    sc = ws.cell(row=r, column=2, value=senti); f_cell(sc, bold=True, fill=fill_color)
    f_cell(ws.cell(row=r, column=3, value=cnt), center=True, bold=True)
    pct = cnt/len(ecom)
    ws.cell(row=r, column=4, value=pct); ws.cell(row=r, column=4).number_format = "0.0%"
    f_cell(ws.cell(row=r, column=4), center=True)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
    bar = "█" * int(pct * 40)
    bc = ws.cell(row=r, column=5, value=bar)
    bc.font = Font(name=FONT, size=11, bold=True, color=bar_color)
    bc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    bc.border = border_all
    ws.row_dimensions[r].height = 22
    r += 1

# Section 4: Top product complaint themes (from negative reviews)
ws.merge_cells(start_row=r+1, start_column=2, end_row=r+1, end_column=9)
ws.cell(row=r+1, column=2, value="4. Recurring complaint themes (in negative reviews)")
f_section(ws.cell(row=r+1, column=2)); ws.row_dimensions[r+1].height = 22
r += 2

# Build complaint themes manually based on analysis
complaint_themes = [
    ("'Not actually basmati' / parmal rice allegation",
     "12+ reviews", "Customers claim the rice shipped is short-grain or parmal-grade despite premium pricing. Validates @patakha2693 YouTube fraud claim."),
    ("No aroma / fragrance",
     "11+ reviews", "Most frequent complaint. 'Looks like basmati but no aroma when cooking.' Suggests possible quality control issue at packaging."),
    ("Damaged/torn packaging on delivery",
     "5+ reviews", "Multiple reports of torn bags, rice spilling out, short weight. Could be carrier issue or inadequate packaging."),
    ("Stale / old / expired",
     "3+ reviews", "Reports of musty smell, signs of age. Possible inventory/turnover issue."),
    ("Bug infestation",
     "2+ reviews", "One reviewer reported bugs in two separate orders (10kg + 5kg). Serious food-safety red flag."),
    ("Overpriced for the quality",
     "8+ reviews", "Customers compare unfavourably with Daawat, Fortune, Kohinoor. 'Daawat Gold is cheaper and 1000x better.'"),
]
for theme, count, detail in complaint_themes:
    ws.cell(row=r, column=2, value=theme); f_label(ws.cell(row=r, column=2))
    f_cell(ws.cell(row=r, column=3, value=count), center=True, bold=True, fill=NEG_RED_LIGHT)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
    ws.cell(row=r, column=4, value=detail); f_cell(ws.cell(row=r, column=4), wrap=True)
    ws.row_dimensions[r].height = 42
    r += 1

# Column widths
for col, w in {"A":2,"B":34,"C":13,"D":13,"E":14,"F":14,"G":14,"H":14,"I":14}.items():
    ws.column_dimensions[col].width = w


# ============================================
# SHEET 2: E-commerce - Reviews (full detail)
# ============================================
wd = wb.create_sheet("E-commerce - Reviews", target_pos); target_pos += 1
wd.sheet_view.showGridLines = False
wd.merge_cells("B2:K2")
wd["B2"] = "E-commerce — All reviews (filterable)"
f_title(wd["B2"]); wd.row_dimensions[2].height = 32
wd.merge_cells("B3:K3")
wd["B3"] = "All 157 customer reviews from Amazon Direct + Pricee + Flipkart. Sentiment colour-coded; Mixed reviews highlighted in light blue."
f_subtitle(wd["B3"])

cols = [("#",5),("Platform",18),("Sub",14),("Product",30),("Date",12),("Reviewer",18),("Stars",6),("Title",25),("Review text",55),("Sentiment",11)]
for i,(n,w) in enumerate(cols):
    wd.column_dimensions[get_column_letter(2+i)].width = w
    f_header(wd.cell(row=4, column=2+i, value=n))
wd.row_dimensions[4].height = 28
wd.column_dimensions["A"].width = 2

for i, row in ecom.iterrows():
    rr = 5 + i
    vals = [i+1,
            str(row['source_platform'])[:30],
            row['sub_bucket'],
            str(row['product_or_topic'])[:50],
            row['date_iso'] or str(row['date']),
            str(row['reviewer_name'])[:20],
            row['star_rating'] if pd.notna(row['star_rating']) else "",
            str(row['review_title'])[:50],
            str(row['review_text'])[:500],
            row['sentiment_label']]
    for j, v in enumerate(vals):
        cell = wd.cell(row=rr, column=2+j, value=v)
        f_cell(cell, center=(j in (0,4,6,9)), wrap=(j in (3,7,8)))
    # Color the sentiment cell
    wd.cell(row=rr, column=11).fill = PatternFill("solid", start_color=cmap_sentiment(row['sentiment_label']))
    wd.row_dimensions[rr].height = 36

wd.freeze_panes = "C5"
wd.auto_filter.ref = f"B4:K{4+len(ecom)}"


# ============================================
# SHEET 3: Broker & Analyst - Summary
# ============================================
wa = wb.create_sheet("Broker & Analyst - Summary", target_pos); target_pos += 1
wa.sheet_view.showGridLines = False
wa.merge_cells("B2:I2")
wa["B2"] = "Broker & Analyst Coverage — Summary"
f_title(wa["B2"]); wa.row_dimensions[2].height = 32
wa.merge_cells("B3:I3")
wa["B3"] = (f"{len(analyst)} entries from IPO review forums (Chittorgarh, INDmoney, Screener, Swastika, etc.), "
            "news/broker reports (Business Standard, ICICI, JM Financial, etc.), and public investor forums (Substack — Beat The Street).")
f_subtitle(wa["B3"]); wa.row_dimensions[3].height = 28

# Section 1: Coverage breakdown
wa.merge_cells("B5:I5"); wa["B5"] = "1. Coverage breakdown"
f_section(wa["B5"]); wa.row_dimensions[5].height = 22

ana_pos = (analyst['sentiment_label'] == 'Positive').sum()
ana_neg = (analyst['sentiment_label'] == 'Negative').sum()
ana_mix = (analyst['sentiment_label'] == 'Mixed').sum()
ana_neu = (analyst['sentiment_label'] == 'Neutral').sum()

cov_rows = [
    ("Total entries", f"{len(analyst)}"),
    ("IPO Forums", f"{(analyst['sub_bucket'] == 'IPO Forum').sum()} — Chittorgarh, INDmoney, Screener, Swastika, MyInvestmentIdeas, Univest, IPOWatch, PaytmMoney"),
    ("News/Broker reports", f"{(analyst['sub_bucket'] == 'News/Broker').sum()} — Business Standard, ICICI Direct, JM Financial, Goodreturns, ScanX"),
    ("Public Forums", f"{(analyst['sub_bucket'] == 'Public Forum').sum()} — Substack 'Beat The Street' analysis posts"),
    ("Stock platforms", f"{(analyst['sub_bucket'] == 'Stock platform').sum()} — Groww, Axis Direct"),
    ("Positive recommendations", f"{ana_pos}  ({ana_pos/len(analyst)*100:.0f}%)"),
    ("Negative recommendations", f"{ana_neg}  ({ana_neg/len(analyst)*100:.0f}%)"),
    ("Mixed (apply with limited exposure)", f"{ana_mix}  ({ana_mix/len(analyst)*100:.0f}%)"),
    ("Neutral / informational", f"{ana_neu}  ({ana_neu/len(analyst)*100:.0f}%)"),
]
r = 6
for label, val in cov_rows:
    wa.cell(row=r, column=2, value=label); f_label(wa.cell(row=r, column=2))
    wa.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
    wa.cell(row=r, column=3, value=val); f_cell(wa.cell(row=r, column=3), bold=True, wrap=True)
    for c in range(4, 9): wa.cell(row=r, column=c).border = border_all
    wa.row_dimensions[r].height = 30
    r += 1

# Section 2: Top broker positions
wa.merge_cells(start_row=r+1, start_column=2, end_row=r+1, end_column=9)
wa.cell(row=r+1, column=2, value="2. Broker recommendation summary")
f_section(wa.cell(row=r+1, column=2)); wa.row_dimensions[r+1].height = 22
r += 2

# From data — Chittorgarh brokers showed "Apply" mostly with one "Avoid"
broker_recos = [
    ("Apply",   4, POS_GREEN_LIGHT, "Multiple brokers via Chittorgarh recommend Apply"),
    ("Avoid",   1, NEG_RED_LIGHT, "Swastika Investmart-style risk note — 'limited upside'"),
    ("Not Rated", 1, NEU_AMBER_LIGHT, "No clear recommendation provided"),
]
for i, h in enumerate(["Position", "Count", "Note"]):
    f_header(wa.cell(row=r, column=2+i, value=h))
wa.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
f_header(wa.cell(row=r, column=4, value="Note"))
wa.row_dimensions[r].height = 24
r += 1

for pos, cnt, fill, note in broker_recos:
    f_cell(wa.cell(row=r, column=2, value=pos), bold=True, center=True, fill=fill)
    f_cell(wa.cell(row=r, column=3, value=cnt), center=True, bold=True)
    wa.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
    f_cell(wa.cell(row=r, column=4, value=note), wrap=True)
    wa.row_dimensions[r].height = 26
    r += 1

# Section 3: Post-listing news headlines
wa.merge_cells(start_row=r+1, start_column=2, end_row=r+1, end_column=9)
wa.cell(row=r+1, column=2, value="3. Post-listing news/broker headlines")
f_section(wa.cell(row=r+1, column=2)); wa.row_dimensions[r+1].height = 22
r += 2

headlines = [
    ("Weak Market Debut",        "Goodreturns",        "Apr 02 2026", "Shares listed at over 17% discount to issue price of ₹212.", "Negative"),
    ("Debut Discount",           "JM Financial",       "Apr 02 2026", "Stock debuted at ₹195 (8.02% discount). Trading at ₹186.10.",     "Negative"),
    ("Lower Circuit Streak",     "Stock Forum - Groww","Apr 06 2026", "Hit lower circuit for 5 consecutive sessions, dropping 43%.",    "Negative"),
    ("Exchange Query on Price",  "Regulatory - BSE",   "Apr 10 2026", "Exchange seeks info; SEBI scrutiny on significant stock price changes.", "Negative"),
    ("Q3 PAT jumps 94% YoY",     "Screener.in",        "May 2026",    "Profit before tax surged 103%; revenue growth strong.",          "Positive"),
    ("FY26 Annual Results",      "Axis Direct",        "May 2026",    "Net profit rose 69.85% to ₹103.30 crore vs ₹60.82 crore.",       "Positive"),
    ("Singapore Subsidiary",     "ScanX",              "May 02 2026", "Board approved Aeroplane FMCG Pte. Ltd. in Singapore.",          "Neutral"),
]
for i, h in enumerate(["Headline", "Source", "Date", "Note", "Sentiment"]):
    f_header(wa.cell(row=r, column=2+i, value=h))
wa.row_dimensions[r].height = 24
r += 1

for h, src, dt, note, senti in headlines:
    f_cell(wa.cell(row=r, column=2, value=h), bold=True, wrap=True)
    f_cell(wa.cell(row=r, column=3, value=src), wrap=True)
    f_cell(wa.cell(row=r, column=4, value=dt), center=True)
    f_cell(wa.cell(row=r, column=5, value=note), wrap=True)
    sc = wa.cell(row=r, column=6, value=senti)
    f_cell(sc, bold=True, center=True, fill=cmap_sentiment(senti))
    wa.row_dimensions[r].height = 38
    r += 1

# Column widths
for col, w in {"A":2,"B":28,"C":20,"D":14,"E":40,"F":14,"G":14,"H":14,"I":14}.items():
    wa.column_dimensions[col].width = w


# ============================================
# SHEET 4: Broker & Analyst - Detail
# ============================================
wa2 = wb.create_sheet("Broker & Analyst - Detail", target_pos); target_pos += 1
wa2.sheet_view.showGridLines = False
wa2.merge_cells("B2:J2")
wa2["B2"] = "Broker & Analyst — Full entries"
f_title(wa2["B2"]); wa2.row_dimensions[2].height = 32
wa2.merge_cells("B3:J3")
wa2["B3"] = f"All {len(analyst)} broker, analyst, news and public-forum entries with sentiment classification."
f_subtitle(wa2["B3"])

cols2 = [("#",5),("Source",26),("Sub",15),("Topic",24),("Date",12),("Author",16),("Title",28),("Excerpt",55),("Sentiment",11)]
for i,(n,w) in enumerate(cols2):
    wa2.column_dimensions[get_column_letter(2+i)].width = w
    f_header(wa2.cell(row=4, column=2+i, value=n))
wa2.row_dimensions[4].height = 28
wa2.column_dimensions["A"].width = 2

for i, row in analyst.iterrows():
    rr = 5 + i
    vals = [i+1,
            str(row['source_platform'])[:40],
            row['sub_bucket'],
            str(row['product_or_topic'])[:40],
            row['date_iso'] or str(row['date']),
            str(row['reviewer_name'])[:25],
            str(row['review_title'])[:50],
            str(row['review_text'])[:500],
            row['sentiment_label']]
    for j, v in enumerate(vals):
        cell = wa2.cell(row=rr, column=2+j, value=v)
        f_cell(cell, center=(j in (0,4,8)), wrap=(j in (1,3,6,7)))
    wa2.cell(row=rr, column=10).fill = PatternFill("solid", start_color=cmap_sentiment(row['sentiment_label']))
    wa2.row_dimensions[rr].height = 48

wa2.freeze_panes = "C5"
wa2.auto_filter.ref = f"B4:J{4+len(analyst)}"


# ============================================
# SHEET 5: Trade & Regulatory - Detail
# ============================================
wtr = wb.create_sheet("Trade & Regulatory - Detail", target_pos); target_pos += 1
wtr.sheet_view.showGridLines = False
wtr.merge_cells("B2:J2")
wtr["B2"] = "Trade & Regulatory — Detail"
f_title(wtr["B2"]); wtr.row_dimensions[2].height = 32
wtr.merge_cells("B3:J3")
wtr["B3"] = (f"{len(trade_reg)} entries: IndiaMart B2B distributor ratings + SEBI/BSE/RHP regulatory disclosures. "
             "Two material regulatory risks flagged in the RHP that materially affect reputation.")
f_subtitle(wtr["B3"]); wtr.row_dimensions[3].height = 28

# Header — risk flags up top
wtr.merge_cells(start_row=5, start_column=2, end_row=5, end_column=9)
wtr["B5"] = "⚠ Material regulatory risks disclosed in RHP"
f_section(wtr["B5"]); wtr.row_dimensions[5].height = 22

risks = trade_reg[trade_reg['sentiment_label'] == 'Negative']
r = 6
for i, row in risks.iterrows():
    wtr.cell(row=r, column=2, value=str(row['review_title'])[:40]); f_label(wtr.cell(row=r, column=2))
    wtr.merge_cells(start_row=r, start_column=3, end_row=r, end_column=9)
    f_cell(wtr.cell(row=r, column=3, value=str(row['review_text'])[:600]), wrap=True, fill=NEG_RED_LIGHT)
    wtr.row_dimensions[r].height = 60
    r += 1

# B2B trade entries
wtr.merge_cells(start_row=r+1, start_column=2, end_row=r+1, end_column=9)
wtr.cell(row=r+1, column=2, value="B2B distributor / trade-platform listings (IndiaMart)")
f_section(wtr.cell(row=r+1, column=2)); wtr.row_dimensions[r+1].height = 22
r += 2

cols3 = [("#",5),("Source",28),("Reviewer",18),("Title",24),("Excerpt",55),("Sentiment",11)]
for i,(n,w) in enumerate(cols3):
    wtr.column_dimensions[get_column_letter(2+i)].width = w
    f_header(wtr.cell(row=r, column=2+i, value=n))
wtr.row_dimensions[r].height = 24
r += 1

b2b_entries = trade_reg[trade_reg['sub_bucket'] == 'B2B Trade'].reset_index(drop=True)
for i, row in b2b_entries.iterrows():
    rr = r + i
    vals = [i+1, str(row['source_platform'])[:30], str(row['reviewer_name'])[:25],
            str(row['review_title'])[:50], str(row['review_text'])[:400], row['sentiment_label']]
    for j, v in enumerate(vals):
        cell = wtr.cell(row=rr, column=2+j, value=v)
        f_cell(cell, center=(j in (0,5)), wrap=(j in (1,3,4)))
    wtr.cell(row=rr, column=7).fill = PatternFill("solid", start_color=cmap_sentiment(row['sentiment_label']))
    wtr.row_dimensions[rr].height = 38
wtr.column_dimensions["A"].width = 2


# ============================================
# UPDATE MASTER SUMMARY DASHBOARD
# ============================================
ms = wb["Master Summary"]
ms.sheet_view.showGridLines = False

# Update subtitle with new count
new_total = 695 + len(ecom) + len(analyst) + len(trade_reg)  # 695 + 157 + 32 + 11 = 895
ms["B4"].value = f"10 platforms  •  {new_total} records  •  Apr 2018 – Jun 2026  •  Prepared by DigiVeritaz"

# Update KPI tile 1 (Total Data Points 695 → 895)
for r in range(6, 11):
    cell_v = ms.cell(row=r, column=2).value
    if isinstance(cell_v, str) and cell_v == "695":
        ms.cell(row=r, column=2).value = str(new_total)
        break

# Update KPI captions
for r in range(9, 11):
    cap = ms.cell(row=r, column=2).value
    if cap and "7 platforms" in str(cap):
        ms.cell(row=r, column=2).value = cap.replace("7 platforms", "10 platforms")

# Find Sentiment by source table; add 3 new rows before MoneyControl row.
# Currently MoneyControl is at row 20.
# We'll insert 3 new rows at row 20 (pushing MoneyControl to row 23).
mc_row = None
for r in range(13, 25):
    v = ms.cell(row=r, column=2).value
    if isinstance(v, str) and "MoneyControl" in v:
        mc_row = r
        break
print(f"MoneyControl row in dashboard: {mc_row}")

# Define new rows to insert
new_rows_data = [
    {"label": "E-commerce (Amazon + Flipkart)",
     "records": len(ecom),
     "pos": ecom_pos, "neu": ecom_neu + ecom_mix, "neg": ecom_neg,  # mixed folded into neutral for cross-source view
     "note": "Product reviews; quality concerns recurring",
     "color_dominant": "negative" if ecom_neg > ecom_pos * 0.4 else "positive"},
    {"label": "Broker & Analyst reports",
     "records": len(analyst),
     "pos": ana_pos, "neu": ana_neu + ana_mix, "neg": ana_neg,
     "note": "Mostly Apply pre-listing; bearish post-list",
     "color_dominant": "neutral"},
    {"label": "Trade & Regulatory",
     "records": len(trade_reg),
     "pos": 6, "neu": 2, "neg": 3,  # 6 IndiaMart positive, 2 misc, 3 SEBI risk
     "note": "B2B distributors + RHP risk flags",
     "color_dominant": "neutral"},
]

if mc_row:
    ms.insert_rows(mc_row, amount=3)
    for idx, nr in enumerate(new_rows_data):
        rr = mc_row + idx
        # Clear merges that may have been duplicated
        to_remove = [mr for mr in list(ms.merged_cells.ranges) if mr.min_row == rr]
        for mr in to_remove:
            ms.merged_cells.ranges.remove(mr)
        # Replace MergedCells with real Cells
        for col in range(2, 14):
            if (rr, col) in ms._cells:
                cell_obj = ms._cells[(rr, col)]
                if type(cell_obj).__name__ == "MergedCell":
                    del ms._cells[(rr, col)]
                    ms._cells[(rr, col)] = Cell(ms, row=rr, column=col)

        # Source label (merged B-C)
        ms.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=3)
        f_cell(ms.cell(row=rr, column=2, value=nr["label"]), bold=True)
        # Records (col 4)
        f_cell(ms.cell(row=rr, column=4, value=nr["records"]), center=True)
        # Pos/Neu/Neg (cols 5,6,7)
        f_cell(ms.cell(row=rr, column=5, value=nr["pos"]), center=True, fill=POS_GREEN_LIGHT)
        f_cell(ms.cell(row=rr, column=6, value=nr["neu"]), center=True, fill=NEU_AMBER_LIGHT)
        f_cell(ms.cell(row=rr, column=7, value=nr["neg"]), center=True, fill=NEG_RED_LIGHT)
        # Visual split (merged H-K)
        tot = nr["pos"] + nr["neu"] + nr["neg"]
        ms.merge_cells(start_row=rr, start_column=8, end_row=rr, end_column=11)
        vs = ms.cell(row=rr, column=8)
        pct_p = nr["pos"]/tot*100
        pct_u = nr["neu"]/tot*100
        pct_n = nr["neg"]/tot*100
        vs.value = "█"*20 + f"  {pct_p:.0f}% / {pct_u:.0f}% / {pct_n:.0f}%"
        # Color by net direction
        if nr["pos"] > nr["neg"]*1.5: bar_color = POS_GREEN
        elif nr["neg"] > nr["pos"]*1.5: bar_color = NEG_RED
        else: bar_color = NEU_AMBER
        vs.font = Font(name=FONT, size=11, bold=True, color=bar_color)
        vs.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        vs.border = border_all
        # Note (merged L-M)
        ms.merge_cells(start_row=rr, start_column=12, end_row=rr, end_column=13)
        f_cell(ms.cell(row=rr, column=12, value=nr["note"]), wrap=True)
        ms.row_dimensions[rr].height = 28


# ===== UPDATE DRILL-DOWN section to add new entries =====
drill_row = None
for r in range(1, ms.max_row + 1):
    v = ms.cell(row=r, column=2).value
    if isinstance(v, str) and "Drill-down" in v:
        drill_row = r
        break
print(f"Drill-down section at row: {drill_row}")

# Find last drill-down row (look for MoneyControl entry in drill-down)
if drill_row:
    nav_last_row = None
    for r in range(drill_row + 1, drill_row + 15):
        v = ms.cell(row=r, column=2).value
        if isinstance(v, str) and "MoneyControl" == v.strip():
            nav_last_row = r
            break
    if nav_last_row:
        # Insert 3 new rows after MoneyControl entry
        ms.insert_rows(nav_last_row + 1, amount=3)
        nav_entries = [
            ("E-commerce",         "E-commerce - Summary | E-commerce - Reviews",
             "157 Amazon + Flipkart customer reviews"),
            ("Broker & Analyst",   "Broker & Analyst - Summary | Detail",
             "32 IPO forum + news + broker reports"),
            ("Trade & Regulatory", "Trade & Regulatory - Detail",
             "11 IndiaMart B2B + SEBI/RHP risk disclosures"),
        ]
        for idx, (src_name, sheets, content) in enumerate(nav_entries):
            rr = nav_last_row + 1 + idx
            # Clear merges and force real cells
            to_remove = [mr for mr in list(ms.merged_cells.ranges) if mr.min_row == rr]
            for mr in to_remove:
                ms.merged_cells.ranges.remove(mr)
            for col in range(2, 14):
                if (rr, col) in ms._cells:
                    cell_obj = ms._cells[(rr, col)]
                    if type(cell_obj).__name__ == "MergedCell":
                        del ms._cells[(rr, col)]
                        ms._cells[(rr, col)] = Cell(ms, row=rr, column=col)
            # Write merged cells: B-D source, E-I sheets, J-M content
            ms.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=4)
            ms.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=9)
            ms.merge_cells(start_row=rr, start_column=10, end_row=rr, end_column=13)
            f_cell(ms.cell(row=rr, column=2, value=src_name), bold=True, fill=LIGHT_GREY)
            f_cell(ms.cell(row=rr, column=5, value=sheets), wrap=True)
            f_cell(ms.cell(row=rr, column=10, value=content), wrap=True)
            ms.row_dimensions[rr].height = 28

# Save
out = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
wb.save(out)
print(f"\nSaved: {out}")
print(f"New total sheets: {len(wb.sheetnames)}")
print("Sheet list:")
for s in wb.sheetnames:
    print(f"  - {s}")
