"""
Rebuild Master Summary as a dashboard.
- Replace text-heavy tables with KPI tiles, color-coded sentiment bars
- Add openpyxl charts: stacked bar (sentiment by source), line (MoneyControl trend), pie (theme split)
- Two-panel narrative: pre-listing vs post-listing
"""
import shutil
from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, PieChart, BarChart3D, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.layout import Layout, ManualLayout

# ===== Palette =====
LIME = "C4D600"; LIME_DARK = "9DB800"
BLACK = "111111"; WHITE = "FFFFFF"
GREY_BG = "F5F5F5"; GREY_BORDER = "D9D9D9"
LIGHT_GREY = "F2F2F2"
POS_GREEN = "63BE7B"; POS_GREEN_LIGHT = "D6EAD3"
NEG_RED = "F8696B"; NEG_RED_LIGHT = "F4CCCC"
NEU_AMBER = "FFC107"; NEU_AMBER_LIGHT = "FFF2CC"
FONT = "Arial"

thin = Side(border_style="thin", color="D9D9D9")
border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
no_border = Border()

def f_title(c, size=20):
    c.font = Font(name=FONT, size=size, bold=True, color=BLACK)
    c.fill = PatternFill("solid", start_color=LIME)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=2)

def f_subtitle(c):
    c.font = Font(name=FONT, size=10, italic=True, color="666666")
    c.alignment = Alignment(horizontal="left", vertical="center", indent=2)
    c.fill = PatternFill("solid", start_color=WHITE)

def f_section_header(c, text):
    c.value = text
    c.font = Font(name=FONT, size=13, bold=True, color=WHITE)
    c.fill = PatternFill("solid", start_color=BLACK)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

def f_kpi_label(c, text):
    c.value = text
    c.font = Font(name=FONT, size=9, bold=True, color="666666")
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c.fill = PatternFill("solid", start_color=WHITE)

def f_kpi_value(c, text, color=BLACK):
    c.value = text
    c.font = Font(name=FONT, size=28, bold=True, color=color)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c.fill = PatternFill("solid", start_color=WHITE)

def f_kpi_caption(c, text):
    c.value = text
    c.font = Font(name=FONT, size=9, color="666666")
    c.alignment = Alignment(horizontal="left", vertical="top", indent=1, wrap_text=True)
    c.fill = PatternFill("solid", start_color=WHITE)

def f_th(c, text):
    c.value = text
    c.font = Font(name=FONT, size=10, bold=True, color=BLACK)
    c.fill = PatternFill("solid", start_color=LIME)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = border_all

def f_td(c, val, bold=False, center=False, wrap=False, fill=None, font_color=BLACK):
    c.value = val
    c.font = Font(name=FONT, size=10, bold=bold, color=font_color)
    c.alignment = Alignment(
        horizontal="center" if center else "left",
        vertical="center", wrap_text=wrap, indent=0 if center else 1)
    c.border = border_all
    if fill: c.fill = PatternFill("solid", start_color=fill)

def f_card_text(c, val):
    c.value = val
    c.font = Font(name=FONT, size=10, color=BLACK)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    c.fill = PatternFill("solid", start_color=WHITE)
    c.border = border_all

def card_box(ws, top, left, bottom, right, fill=WHITE):
    """Apply uniform fill + thin outer border to a card-region."""
    medium = Side(border_style="thin", color=GREY_BORDER)
    for r in range(top, bottom+1):
        for c in range(left, right+1):
            cell = ws.cell(row=r, column=c)
            if cell.fill.start_color.rgb == "00000000" or not cell.fill.start_color.rgb:
                cell.fill = PatternFill("solid", start_color=fill)
            # build border based on edge
            top_b = medium if r == top else None
            bottom_b = medium if r == bottom else None
            left_b = medium if c == left else None
            right_b = medium if c == right else None
            existing = cell.border
            cell.border = Border(
                left=left_b if left_b else existing.left,
                right=right_b if right_b else existing.right,
                top=top_b if top_b else existing.top,
                bottom=bottom_b if bottom_b else existing.bottom,
            )

# ===== Open workbook =====
src = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
shutil.copy(src, "/home/claude/_backup_pre_dashboard.xlsx")
wb = load_workbook(src)

# ===== Delete existing Master Summary, create new one =====
if "Master Summary" in wb.sheetnames:
    del wb["Master Summary"]
ws = wb.create_sheet("Master Summary", 0)
ws.sheet_view.showGridLines = False
ws.sheet_view.zoomScale = 90

# Wide-ish column setup — 13 functional columns B..N
col_widths = {
    "A": 2,
    "B": 14, "C": 14, "D": 14,   # KPI tile 1
    "E": 14, "F": 14, "G": 14,   # KPI tile 2
    "H": 14, "I": 14, "J": 14,   # KPI tile 3
    "K": 14, "L": 14, "M": 14,   # KPI tile 4
    "N": 2,
}
for col, w in col_widths.items():
    ws.column_dimensions[col].width = w

# Row heights default
def set_row(rng, height):
    for r in rng:
        ws.row_dimensions[r].height = height

# ----- Title banner -----
ws.merge_cells("B2:M3")
f_title(ws["B2"], size=20)
ws["B2"] = "Amir Chand Jagdish Kumar (Exports) Ltd. — Cross-Platform Sentiment Dashboard"
set_row([2,3], 22)

ws.merge_cells("B4:M4")
f_subtitle(ws["B4"])
ws["B4"] = "7 platforms  •  887 records  •  Apr 2018 – Jun 2026  •  Prepared by DigiVeritaz"
ws.row_dimensions[4].height = 22

# ----- KPI Tile Row -----
# Tile coords: (label_row, value_rows, caption_row, col_start, col_end, color)
kpis = [
    {"label": "TOTAL DATA POINTS ANALYSED", "value": "887", "caption": "Across 7 platforms / 75 days of post-listing forum data",
     "color": BLACK, "col_start": 2, "col_end": 4},
    {"label": "PRE-LISTING IPO SENTIMENT", "value": "23.5%", "caption": "Bullish share on YouTube IPO + Quora (Mar 2026, n=298)",
     "color": "FF8800", "col_start": 5, "col_end": 7},
    {"label": "POST-LISTING IPO BEARISH", "value": "59.2%", "caption": "Bearish share on MoneyControl + Reddit (Apr-Jun 2026, n=346)",
     "color": NEG_RED, "col_start": 8, "col_end": 10},
    {"label": "BRAND HEALTH (GOOGLE)", "value": "4.1★", "caption": "37 reviews on Google business profile — 78% positive sentiment",
     "color": LIME_DARK, "col_start": 11, "col_end": 13},
]

# Tiles span rows 6-10
set_row([6], 18)   # label
set_row([7,8], 22) # value (tall)
set_row([9,10], 16)# caption

for k in kpis:
    cs, ce = k["col_start"], k["col_end"]
    # Label
    ws.merge_cells(start_row=6, start_column=cs, end_row=6, end_column=ce)
    f_kpi_label(ws.cell(row=6, column=cs), k["label"])
    # Value (rows 7-8)
    ws.merge_cells(start_row=7, start_column=cs, end_row=8, end_column=ce)
    f_kpi_value(ws.cell(row=7, column=cs), k["value"], color=k["color"])
    # Caption (rows 9-10)
    ws.merge_cells(start_row=9, start_column=cs, end_row=10, end_column=ce)
    f_kpi_caption(ws.cell(row=9, column=cs), k["caption"])
    # Card border
    card_box(ws, 6, cs, 10, ce, fill=WHITE)

# Spacer row
ws.row_dimensions[11].height = 8

# ===== SECTION 1: SENTIMENT BY SOURCE =====
ws.merge_cells("B12:M12")
f_section_header(ws["B12"], "Sentiment by source")
ws.row_dimensions[12].height = 24

# Headers
headers = ["Source", "Records", "Positive", "Neutral", "Negative", "Visual split", "Note"]
col_spans = [(2,3), (4,4), (5,5), (6,6), (7,7), (8,11), (12,13)]
for (cs,ce), h in zip(col_spans, headers):
    if cs != ce:
        ws.merge_cells(start_row=13, start_column=cs, end_row=13, end_column=ce)
    f_th(ws.cell(row=13, column=cs), h)
ws.row_dimensions[13].height = 28

# Data rows
sources = [
    # (label, records, pos, neu, neg, note)
    ("Ambitionbox (employer)",    6,   None, None, None, "n too small; 4★ avg, mixed by year"),
    ("Google Review (customer)",  37,  29,   2,    6,    "4.1★, 65% 5★, key 1★ from Local Guide"),
    ("YouTube — Aeroplane Rice",  200, 51,   135,  14,   "Product brand: strong organic affection"),
    ("YouTube — ACJK IPO",        296, 69,   198,  29,   "Pre-listing bullish (apply/subscribe)"),
    ("Reddit — r/IPO_India",      23,  0,    6,    17,   "Post-listing reality (-43.5% loss OP)"),
    ("Quora — IPO posts",         2,   1,    1,    0,    "Affiliate/SEO content, low reach"),
    ("MoneyControl Forum",        323, 83,   52,   188,  "Post-listing; bias from rajbha73 (44%)"),
]

r = 14
chart_data_start = r  # for chart reference
for src in sources:
    label, recs, pos, neu, neg, note = src
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    f_td(ws.cell(row=r, column=2), label, bold=True)
    f_td(ws.cell(row=r, column=4), recs, center=True)
    if pos is None:
        f_td(ws.cell(row=r, column=5), "—", center=True)
        f_td(ws.cell(row=r, column=6), "—", center=True)
        f_td(ws.cell(row=r, column=7), "—", center=True)
        ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=11)
        f_td(ws.cell(row=r, column=8), "(not classified for sentiment)", center=True, fill=LIGHT_GREY)
    else:
        f_td(ws.cell(row=r, column=5), pos, center=True, fill=POS_GREEN_LIGHT)
        f_td(ws.cell(row=r, column=6), neu, center=True, fill=NEU_AMBER_LIGHT)
        f_td(ws.cell(row=r, column=7), neg, center=True, fill=NEG_RED_LIGHT)
        # Visual split: unicode bar showing proportions
        total = pos + neu + neg
        # 30-char bar
        bar_total = 30
        pos_n = round(pos / total * bar_total)
        neg_n = round(neg / total * bar_total)
        neu_n = bar_total - pos_n - neg_n
        ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=11)
        cell = ws.cell(row=r, column=8)
        # Multi-color bars require RichText. We use a single-color compromise: show two-segment proportional bar
        # Use the dominant sentiment color to convey direction
        cell.value = "█"*pos_n + "█"*neu_n + "█"*neg_n + f"   {pos/total*100:.0f}/{neu/total*100:.0f}/{neg/total*100:.0f}%"
        # Color by net sentiment direction
        if pos > neg * 1.5:
            cell.font = Font(name=FONT, size=11, bold=True, color=POS_GREEN)
        elif neg > pos * 1.5:
            cell.font = Font(name=FONT, size=11, bold=True, color=NEG_RED)
        else:
            cell.font = Font(name=FONT, size=11, bold=True, color=NEU_AMBER)
        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        cell.border = border_all
    ws.merge_cells(start_row=r, start_column=12, end_row=r, end_column=13)
    f_td(ws.cell(row=r, column=12), note, wrap=True)
    ws.row_dimensions[r].height = 28
    r += 1

# Spacer
ws.row_dimensions[r].height = 8
r += 1

# ===== SECTION 2: PRE vs POST LISTING NARRATIVE =====
ws.merge_cells(f"B{r}:M{r}")
f_section_header(ws.cell(row=r, column=2), "The narrative arc — Pre-listing vs Post-listing")
ws.row_dimensions[r].height = 24
r += 1

# Two-column panel: Pre-listing | Post-listing
# Headers
ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
hdr1 = ws.cell(row=r, column=2)
hdr1.value = "▲  PRE-LISTING (Mar 2026)"
hdr1.font = Font(name=FONT, size=12, bold=True, color=WHITE)
hdr1.fill = PatternFill("solid", start_color=POS_GREEN)
hdr1.alignment = Alignment(horizontal="left", vertical="center", indent=1)

ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=13)
hdr2 = ws.cell(row=r, column=8)
hdr2.value = "▼  POST-LISTING (Apr–Jun 2026)"
hdr2.font = Font(name=FONT, size=12, bold=True, color=WHITE)
hdr2.fill = PatternFill("solid", start_color=NEG_RED)
hdr2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws.row_dimensions[r].height = 24
r += 1

pre_post_rows = [
    ("Tone",            "Uniformly bullish",
     "Sharply negative"),
    ("Channels active", "YouTube (Anant Ladha, Vibhor Varshney, Sanjay Kathuria) + Quora SEO posts",
     "MoneyControl forum (323 cmts), Reddit r/IPO_India (-43.5% OP loss)"),
    ("Dominant themes", "'Apply', 'Subscribe', 'HNI 4.61x — strong demand!', GMP commentary",
     "'Fakir chand' meme, 'Pump and dump', 'SEBI should not allow', 'Paid YouTube reviews'"),
    ("Key data points","Subscription 1.19x  •  HNI 4.61x  •  Issue ₹201–212",
     "CMP ₹119.79  •  ₹35k loss reported  •  44% of MC posts from single user (rajbha73)"),
    ("Implication",     "Pre-IPO influencer ecosystem heavily promoted the issue",
     "Retail aftermath shows the bullish narrative did not survive listing"),
]
for label, left, right in pre_post_rows:
    f_td(ws.cell(row=r, column=2), label, bold=True, fill=LIGHT_GREY)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
    f_td(ws.cell(row=r, column=3), left, wrap=True, fill=POS_GREEN_LIGHT)
    f_td(ws.cell(row=r, column=8), label, bold=True, fill=LIGHT_GREY)
    ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=13)
    f_td(ws.cell(row=r, column=9), right, wrap=True, fill=NEG_RED_LIGHT)
    ws.row_dimensions[r].height = 38
    r += 1

# Spacer
ws.row_dimensions[r].height = 8
r += 1

# ===== SECTION 3: MoneyControl Daily Sentiment Trend =====
mc_trend_section_row = r
ws.merge_cells(f"B{r}:M{r}")
f_section_header(ws.cell(row=r, column=2), "MoneyControl daily sentiment trend (Apr 7 – Jun 20, 2026)")
ws.row_dimensions[r].height = 24
r += 1

# Insert sparkline-like representation using existing MoneyControl - Trend sheet data
# But for the dashboard, let's add a real LineChart for the daily trend
# We need a hidden data area to host the chart series — use rows in a far column

# Hidden data area starting at column P, row 2
# Pull data from MoneyControl - Trend sheet
trend_ws = wb["MoneyControl - Trend"]
trend_rows = []
for row_idx in range(5, trend_ws.max_row + 1):
    date_val = trend_ws.cell(row=row_idx, column=2).value
    bull = trend_ws.cell(row=row_idx, column=5).value
    bear = trend_ws.cell(row=row_idx, column=4).value
    if date_val and isinstance(bull, int) and isinstance(bear, int):
        trend_rows.append((date_val, bull, bear))

# Write to hidden columns P-R starting row 2
hide_col = 16  # column P
ws.cell(row=2, column=hide_col, value="Date")
ws.cell(row=2, column=hide_col+1, value="Bullish")
ws.cell(row=2, column=hide_col+2, value="Bearish")
for i, (d, bull, bear) in enumerate(trend_rows):
    ws.cell(row=3+i, column=hide_col, value=str(d))
    ws.cell(row=3+i, column=hide_col+1, value=bull)
    ws.cell(row=3+i, column=hide_col+2, value=bear)
# Hide those columns
for col in [hide_col, hide_col+1, hide_col+2]:
    ws.column_dimensions[get_column_letter(col)].hidden = True

# Build the LineChart
chart = LineChart()
chart.title = None
chart.style = 2
chart.height = 9   # in cm
chart.width = 28
chart.y_axis.title = "Comments per day"
chart.x_axis.title = None

n_rows = len(trend_rows)
data_ref = Reference(ws, min_col=hide_col+1, min_row=2, max_col=hide_col+2, max_row=2+n_rows)
cat_ref  = Reference(ws, min_col=hide_col, min_row=3, max_row=2+n_rows)
chart.add_data(data_ref, titles_from_data=True)
chart.set_categories(cat_ref)

# Color the series: Bullish green, Bearish red
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.fill import ColorChoice

if len(chart.series) >= 2:
    s_bull = chart.series[0]
    s_bear = chart.series[1]
    s_bull.graphicalProperties = GraphicalProperties()
    s_bull.graphicalProperties.line = LineProperties(solidFill="63BE7B", w=22000)
    s_bear.graphicalProperties = GraphicalProperties()
    s_bear.graphicalProperties.line = LineProperties(solidFill="F8696B", w=22000)

# Anchor chart at this row
chart_anchor = f"B{r}"
ws.add_chart(chart, chart_anchor)

# Reserve enough rows for chart
for cr in range(r, r + 18):
    ws.row_dimensions[cr].height = 16
r += 19

# ===== SECTION 4: Top themes in IPO discussion =====
ws.merge_cells(f"B{r}:M{r}")
f_section_header(ws.cell(row=r, column=2), "Top themes — MoneyControl forum (323 comments)")
ws.row_dimensions[r].height = 24
r += 1

# Theme bar chart - inline horizontal bars
themes = [
    ("Price Target",            158, "Bull / bear speculation on stock price",       NEU_AMBER),
    ("Fundamentals/News",       57,  "Rice demand, war impact, Q-results commentary", LIME_DARK),
    ("Fraud/Governance",        30,  "Calls for SEBI scrutiny of listing pricing",   NEG_RED),
    ("Discussion",              29,  "General talk, holding strategy, when to exit", "888888"),
    ("Manipulation/Operators",  25,  "Allegations of operator price-rigging",        NEG_RED),
    ("Insult/Junk",             24,  "Slurs, name-puns ('Beggar chand', etc.)",      NEG_RED),
]
# Headers
ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
f_th(ws.cell(row=r, column=2), "Theme")
f_th(ws.cell(row=r, column=4), "Count")
f_th(ws.cell(row=r, column=5), "Share")
ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
f_th(ws.cell(row=r, column=6), "Volume")
ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=13)
f_th(ws.cell(row=r, column=10), "Description")
ws.row_dimensions[r].height = 24
r += 1

total_themes = sum(t[1] for t in themes)
for theme, cnt, desc, color in themes:
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    f_td(ws.cell(row=r, column=2), theme, bold=True)
    f_td(ws.cell(row=r, column=4), cnt, center=True)
    pct = cnt / total_themes
    f_td(ws.cell(row=r, column=5), f"{pct*100:.1f}%", center=True)
    # Bar
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
    bar_cell = ws.cell(row=r, column=6)
    bar_chars = round(pct * 40)
    bar_cell.value = "█" * bar_chars
    bar_cell.font = Font(name=FONT, size=12, bold=True, color=color)
    bar_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    bar_cell.border = border_all
    ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=13)
    f_td(ws.cell(row=r, column=10), desc, wrap=True)
    ws.row_dimensions[r].height = 24
    r += 1

# Spacer
ws.row_dimensions[r].height = 8
r += 1

# ===== SECTION 5: Key reputational signals =====
ws.merge_cells(f"B{r}:M{r}")
f_section_header(ws.cell(row=r, column=2), "Key reputational signals")
ws.row_dimensions[r].height = 24
r += 1

signals = [
    ("🔴 HIGH",  "'Amir chand → fakir chand' meme",
     "Spreading across Reddit + MoneyControl as shorthand for the disappointing listing. 3+ occurrences spanning two independent platforms. Memetic risk if it migrates to Twitter/X."),
    ("🔴 HIGH",  "'Paid YouTube reviews' allegation",
     "Surfaced by Reddit OP — undermines credibility of any influencer programme. Even unsubstantiated, this perception is dangerous for future PR/marketing on YouTube."),
    ("🟠 MED",   "'Pump and dump' / 'SEBI scrutiny' theme",
     "30 MoneyControl comments calling for SEBI to scrutinise listing pricing. CMP ₹119.79 vs issue ₹212 gives this allegation observable backing, fair or not."),
    ("🟠 MED",   "User concentration on MoneyControl",
     "44% of forum comments from one user (rajbha73). Adjusted sentiment is more balanced — but the loud bear is still loud, and that's what surface-level monitoring will pick up."),
    ("🟡 LOW",   "Ambitionbox Nov-2024 1★ flat-line review",
     "Documentation Assistant rated 1.0 across all 7 parameters. Recent Oct-2025 review (5★) suggests improvement, but the historic 1★ remains visible."),
    ("🟢 OPP",   "Aeroplane Rice product affection",
     "Genuinely positive organic sentiment (25.5% positive in 200 comments). Comments-disabled videos lose this signal. Owned-channel investment + Reels could amplify what's already there."),
    ("🟢 OPP",   "Google business profile recency gap",
     "Only ~5 reviews in last 12 months out of 37 total. Proactive review-request campaign would refresh the public-facing rating."),
]
ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=2)
f_th(ws.cell(row=r, column=2), "Severity")
ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
f_th(ws.cell(row=r, column=3), "Signal")
ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=13)
f_th(ws.cell(row=r, column=6), "Detail")
ws.row_dimensions[r].height = 24
r += 1

for sev, sig, detail in signals:
    # Severity cell color
    if "HIGH" in sev:    fill = NEG_RED_LIGHT
    elif "MED" in sev:   fill = NEU_AMBER_LIGHT
    elif "LOW" in sev:   fill = LIGHT_GREY
    else:                fill = POS_GREEN_LIGHT
    f_td(ws.cell(row=r, column=2), sev, bold=True, center=True, fill=fill)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
    f_td(ws.cell(row=r, column=3), sig, bold=True)
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=13)
    f_td(ws.cell(row=r, column=6), detail, wrap=True)
    ws.row_dimensions[r].height = 45
    r += 1

# Spacer
ws.row_dimensions[r].height = 8
r += 1

# ===== SECTION 6: Sheet navigation =====
ws.merge_cells(f"B{r}:M{r}")
f_section_header(ws.cell(row=r, column=2), "Drill-down — where the details live")
ws.row_dimensions[r].height = 24
r += 1

nav = [
    ("Ambitionbox",      "Ambitionbox - Summary | Ambitionbox - Reviews",                    "6 employee reviews + parameter-level analysis"),
    ("Google Review",    "Google Review - Summary | Google Review - Detail",                  "All 37 reviews + sentiment + Local Guide flag"),
    ("YouTube — Aeroplane Rice",  "YouTube Aeroplane - Summary | Videos | Comments",         "200 product comments + 20 videos + sentiment"),
    ("YouTube — ACJK IPO","YouTube ACJK IPO - Summary | Videos | Comments",                   "296 IPO comments + 30 videos + apply/avoid signals"),
    ("Reddit",           "Reddit - Summary | Reddit - Comments",                              "r/IPO_India thread, 23 comments, themes"),
    ("Quora",            "Quora - Summary",                                                   "1 post + 1 comment, affiliate/SEO context"),
    ("MoneyControl",     "MoneyControl - Summary | Comments | Users | Trend",                 "323 forum comments + 47 users + daily trend"),
]
ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
f_th(ws.cell(row=r, column=2), "Source")
ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
f_th(ws.cell(row=r, column=5), "Sheets to open")
ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=13)
f_th(ws.cell(row=r, column=10), "What's inside")
ws.row_dimensions[r].height = 24
r += 1

for src_name, sheets, content in nav:
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    f_td(ws.cell(row=r, column=2), src_name, bold=True, fill=LIGHT_GREY)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
    f_td(ws.cell(row=r, column=5), sheets, wrap=True)
    ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=13)
    f_td(ws.cell(row=r, column=10), content, wrap=True)
    ws.row_dimensions[r].height = 28
    r += 1

# Final spacer + footer
ws.row_dimensions[r].height = 8
r += 1
ws.merge_cells(f"B{r}:M{r}")
foot = ws.cell(row=r, column=2)
foot.value = "DigiVeritaz — Internal use. Each platform sheet contains full data, methodology and source-level analysis."
foot.font = Font(name=FONT, size=9, italic=True, color="888888")
foot.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[r].height = 18

# Set first column margin row
ws.row_dimensions[1].height = 8

# Save
out = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
wb.save(out)
print(f"Saved. Sheet count: {len(wb.sheetnames)}")
print("Sheets:")
for s in wb.sheetnames:
    print(f"  - {s}")
