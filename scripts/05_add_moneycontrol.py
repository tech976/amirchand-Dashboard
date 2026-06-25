"""
Add MoneyControl Stocks Forum sentiment data as 7th data source.
- 323 comments, 47 users, Apr 7 - Jun 20 2026
- 188 Bearish / 83 Bullish / 52 Neutral
- Build 4 sheets: Summary, Comments, Users, Trend
- Update Master Summary with new source row + key signal
"""
import shutil
import pandas as pd
from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule

LIME = "C4D600"; LIME_DARK = "9DB800"; BLACK = "111111"; WHITE = "FFFFFF"
LIGHT_GREY = "F2F2F2"; POS_GREEN = "D6EAD3"; NEG_RED = "F4CCCC"; NEU_YEL = "FFF2CC"
FONT = "Arial"
thin = Side(border_style="thin", color="BFBFBF")
border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

def style_title(c):
    c.font = Font(name=FONT, size=16, bold=True, color=BLACK)
    c.fill = PatternFill("solid", start_color=LIME)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
def style_subtitle(c):
    c.font = Font(name=FONT, size=10, italic=True, color=BLACK)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
def style_section(c):
    c.font = Font(name=FONT, size=12, bold=True, color=WHITE)
    c.fill = PatternFill("solid", start_color=BLACK)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
def style_header(c):
    c.font = Font(name=FONT, size=10, bold=True, color=BLACK)
    c.fill = PatternFill("solid", start_color=LIME)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = border_all
def style_label(c):
    c.font = Font(name=FONT, size=10, bold=True, color=BLACK)
    c.fill = PatternFill("solid", start_color=LIGHT_GREY)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c.border = border_all
def style_cell(c, bold=False, center=False, wrap=False):
    c.font = Font(name=FONT, size=10, bold=bold, color=BLACK)
    c.alignment = Alignment(horizontal="center" if center else "left",
                            vertical="center", wrap_text=wrap, indent=0 if center else 1)
    c.border = border_all

def safe_clear_row_merges_and_cells(ws, row):
    """Remove merges that overlap with row, and replace any MergedCell with real Cell."""
    to_remove = [mr for mr in list(ws.merged_cells.ranges) if mr.min_row <= row <= mr.max_row]
    for mr in to_remove:
        ws.merged_cells.ranges.remove(mr)
    for col in range(1, 12):
        if (row, col) in ws._cells:
            cell_obj = ws._cells[(row, col)]
            if type(cell_obj).__name__ == "MergedCell":
                del ws._cells[(row, col)]
                ws._cells[(row, col)] = Cell(ws, row=row, column=col)

# ===== Load source data =====
fp = "/mnt/user-data/uploads/AmirChand_Sentiment_Analysis.xlsx"
mc_comments = pd.read_excel(fp, sheet_name="All Comments")
mc_users    = pd.read_excel(fp, sheet_name="User Analysis", header=1)  # row 1 has headers
mc_trend    = pd.read_excel(fp, sheet_name="Date-wise Trend", header=1)

# Clean up users dataframe — drop TOTAL row
mc_users = mc_users[mc_users["Username"] != "TOTAL"].copy()
mc_trend = mc_trend[mc_trend["Date"] != "TOTAL"].copy()

print(f"Loaded: {len(mc_comments)} comments, {len(mc_users)} users, {len(mc_trend)} dates")

# Key stats
TOTAL = len(mc_comments)
BEAR  = int((mc_comments["Sentiment"] == "Bearish").sum())
BULL  = int((mc_comments["Sentiment"] == "Bullish").sum())
NEU   = int((mc_comments["Sentiment"] == "Neutral").sum())
THEMES = mc_comments["Theme"].value_counts().to_dict()
print(f"Bear:{BEAR} Bull:{BULL} Neu:{NEU}")
print(f"Themes: {THEMES}")

# Top dominant bear concentration check
rajbha = mc_users[mc_users["Username"] == "rajbha73"].iloc[0]
print(f"rajbha73: {rajbha['Total Posts']} posts ({rajbha['Total Posts']/TOTAL*100:.1f}% of all)")

# ===== Open workbook =====
src = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
shutil.copy(src, "/home/claude/_backup_pre_mc.xlsx")
wb = load_workbook(src)

# ===== Build MoneyControl - Summary sheet =====
ws = wb.create_sheet("MoneyControl - Summary")
ws.sheet_view.showGridLines = False
ws.merge_cells("B2:I2")
ws["B2"] = "MoneyControl Stocks Forum — Sentiment Analysis"
style_title(ws["B2"]); ws.row_dimensions[2].height = 32
ws.merge_cells("B3:I3")
ws["B3"] = (f"{TOTAL} comments from {len(mc_users)} unique users on the AMIRCHAND scrip discussion forum  |  "
            "Period: 07 Apr 2026 – 20 Jun 2026 (post-listing)")
style_subtitle(ws["B3"])

# Section 1: Key metrics
ws.merge_cells("B5:I5"); ws["B5"] = "1. Key metrics"
style_section(ws["B5"]); ws.row_dimensions[5].height = 22

km_rows = [
    ("Total comments analysed", TOTAL),
    ("Unique users", len(mc_users)),
    ("Bearish comments", f"{BEAR}  ({BEAR/TOTAL*100:.1f}%)"),
    ("Bullish comments", f"{BULL}  ({BULL/TOTAL*100:.1f}%)"),
    ("Neutral comments", f"{NEU}  ({NEU/TOTAL*100:.1f}%)"),
    ("Net sentiment (Bull − Bear)", BULL - BEAR),
    ("Peak negative day", "Jun 11, 2026 — 13 comments, all bearish, net −13"),
    ("Most-discussed theme", f"Price Target — {THEMES.get('Price Target', 0)} comments ({THEMES.get('Price Target', 0)/TOTAL*100:.1f}%)"),
]
r = 6
for label, val in km_rows:
    ws.cell(row=r, column=2, value=label); style_label(ws.cell(row=r, column=2))
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    ws.cell(row=r, column=3, value=val); style_cell(ws.cell(row=r, column=3), bold=True, center=True)
    for c in range(4,7): ws.cell(row=r, column=c).border = border_all
    r += 1

# Section 2: Sentiment breakdown
sd = r + 1
ws.merge_cells(start_row=sd, start_column=2, end_row=sd, end_column=9)
ws.cell(row=sd, column=2, value="2. Sentiment breakdown")
style_section(ws.cell(row=sd, column=2)); ws.row_dimensions[sd].height = 22
sh = sd + 1
for i, h in enumerate(["Sentiment", "Count", "% of total", "Bar"]):
    style_header(ws.cell(row=sh, column=2+i, value=h))
ws.row_dimensions[sh].height = 22

sentiments = [
    ("Bearish", BEAR, NEG_RED,  "F8696B"),
    ("Bullish", BULL, POS_GREEN, "63BE7B"),
    ("Neutral", NEU,  NEU_YEL,   "E2B007"),
]
srn = sh + 1
for senti, cnt, fill_color, bar_color in sentiments:
    ws.cell(row=srn, column=2, value=senti); style_cell(ws.cell(row=srn, column=2), bold=True)
    ws.cell(row=srn, column=2).fill = PatternFill("solid", start_color=fill_color)
    ws.cell(row=srn, column=3, value=cnt); style_cell(ws.cell(row=srn, column=3), center=True, bold=True)
    ws.cell(row=srn, column=4, value=f"=C{srn}/{TOTAL}")
    ws.cell(row=srn, column=4).number_format = "0.0%"
    style_cell(ws.cell(row=srn, column=4), center=True)
    bar_len = max(1, int(cnt / 5))
    ws.cell(row=srn, column=5, value="█" * bar_len)
    ws.cell(row=srn, column=5).font = Font(name=FONT, size=11, color=bar_color)
    ws.cell(row=srn, column=5).alignment = Alignment(horizontal="left", vertical="center")
    ws.cell(row=srn, column=5).border = border_all
    srn += 1
# Total
ws.cell(row=srn, column=2, value="Total"); style_label(ws.cell(row=srn, column=2))
ws.cell(row=srn, column=3, value=f"=SUM(C{sh+1}:C{srn-1})"); style_cell(ws.cell(row=srn, column=3), bold=True, center=True)
ws.cell(row=srn, column=3).fill = PatternFill("solid", start_color=LIME)
ws.cell(row=srn, column=4, value=f"=SUM(D{sh+1}:D{srn-1})"); style_cell(ws.cell(row=srn, column=4), bold=True, center=True)
ws.cell(row=srn, column=4).fill = PatternFill("solid", start_color=LIME)
ws.cell(row=srn, column=4).number_format = "0.0%"
ws.cell(row=srn, column=5, value=""); ws.cell(row=srn, column=5).border = border_all

# Section 3: Theme breakdown
th_row = srn + 2
ws.merge_cells(start_row=th_row, start_column=2, end_row=th_row, end_column=9)
ws.cell(row=th_row, column=2, value="3. Theme / topic breakdown")
style_section(ws.cell(row=th_row, column=2)); ws.row_dimensions[th_row].height = 22
th_hdr = th_row + 1
for i, h in enumerate(["Theme", "Count", "% of total", "Representative quote (paraphrased)"]):
    style_header(ws.cell(row=th_hdr, column=2+i, value=h))
ws.row_dimensions[th_hdr].height = 22

theme_quotes = {
    "Price Target":          "'Buy this stock up move start'  |  'this crap will never move upwards'",
    "Fundamentals/News":     "'When Hormuz open... this company became rocket'  |  '220 ka share 100????'",
    "Fraud/Governance":      "'SEBI should not allow listing more than 2x book value'  |  'will follow Rajesh Exports path'",
    "Manipulation/Operators":"'Operators aab niche le jao'  |  'few are intentionally dragging the price down every day'",
    "Discussion":            "'Itna sannata kyun hai bhai'  |  'I am waiting for may come'",
    "Insult/Junk":           "'Beggar chand beggar company'  |  'Bikaari chand bikari chand stock'",
}
tr = th_hdr + 1
sorted_themes = sorted(THEMES.items(), key=lambda x: -x[1])
for theme, cnt in sorted_themes:
    ws.cell(row=tr, column=2, value=theme); style_cell(ws.cell(row=tr, column=2), bold=True)
    ws.cell(row=tr, column=3, value=cnt); style_cell(ws.cell(row=tr, column=3), center=True)
    ws.cell(row=tr, column=4, value=f"=C{tr}/{TOTAL}")
    ws.cell(row=tr, column=4).number_format = "0.0%"
    style_cell(ws.cell(row=tr, column=4), center=True)
    ws.merge_cells(start_row=tr, start_column=5, end_row=tr, end_column=9)
    ws.cell(row=tr, column=5, value=theme_quotes.get(theme, ""))
    style_cell(ws.cell(row=tr, column=5), wrap=True)
    ws.row_dimensions[tr].height = 32
    tr += 1

# Section 4: Member tier composition
mt_row = tr + 1
ws.merge_cells(start_row=mt_row, start_column=2, end_row=mt_row, end_column=9)
ws.cell(row=mt_row, column=2, value="4. Member tier composition (credibility signal)")
style_section(ws.cell(row=mt_row, column=2)); ws.row_dimensions[mt_row].height = 22
mt_hdr = mt_row + 1
for i, h in enumerate(["Member tier", "Comments", "% of total", "Note"]):
    style_header(ws.cell(row=mt_hdr, column=2+i, value=h))
ws.row_dimensions[mt_hdr].height = 22

tier_counts = mc_comments["Member Tier"].value_counts().to_dict()
tier_notes = {
    "New":    "Newly-created accounts — limited posting history. Highest noise/sock-puppet risk.",
    "Bronze": "Some posting history but low reputation. Mid-credibility.",
    "Silver": "Established accounts. Most credible voices in this dataset.",
    "Gold":   "Top-tier credibility (none present in this dataset).",
}
mt_r = mt_hdr + 1
for tier in ["New", "Bronze", "Silver"]:
    cnt = tier_counts.get(tier, 0)
    ws.cell(row=mt_r, column=2, value=tier); style_cell(ws.cell(row=mt_r, column=2), bold=True)
    ws.cell(row=mt_r, column=3, value=cnt); style_cell(ws.cell(row=mt_r, column=3), center=True)
    ws.cell(row=mt_r, column=4, value=f"=C{mt_r}/{TOTAL}")
    ws.cell(row=mt_r, column=4).number_format = "0.0%"
    style_cell(ws.cell(row=mt_r, column=4), center=True)
    ws.merge_cells(start_row=mt_r, start_column=5, end_row=mt_r, end_column=9)
    ws.cell(row=mt_r, column=5, value=tier_notes[tier])
    style_cell(ws.cell(row=mt_r, column=5), wrap=True)
    ws.row_dimensions[mt_r].height = 28
    mt_r += 1

# Section 5: User concentration warning
uc_row = mt_r + 1
ws.merge_cells(start_row=uc_row, start_column=2, end_row=uc_row, end_column=9)
ws.cell(row=uc_row, column=2, value="5. User concentration — CRITICAL CAVEAT")
style_section(ws.cell(row=uc_row, column=2)); ws.row_dimensions[uc_row].height = 22

# Compute rajbha73 stats
rb_posts = int(rajbha["Total Posts"])
rb_bear  = int(rajbha["Bearish"])
rb_bull  = int(rajbha["Bullish"])
rb_neu   = int(rajbha["Neutral"])

# Counts excluding rajbha73
ex_total = TOTAL - rb_posts
ex_bear  = BEAR - rb_bear
ex_bull  = BULL - rb_bull
ex_neu   = NEU - rb_neu

uc_text = [
    ("Headline finding",
     f"A single user, rajbha73, posted {rb_posts} comments — {rb_posts/TOTAL*100:.1f}% of the entire dataset. "
     f"This user is dominantly bearish ({rb_bear} Bearish / {rb_bull} Bullish / {rb_neu} Neutral) and "
     "single-handedly drives the headline negativity."),
    ("Re-baseline (excluding rajbha73)",
     f"Excluding rajbha73: {ex_total} comments  |  Bearish {ex_bear} ({ex_bear/ex_total*100:.1f}%)  |  "
     f"Bullish {ex_bull} ({ex_bull/ex_total*100:.1f}%)  |  Neutral {ex_neu} ({ex_neu/ex_total*100:.1f}%). "
     "The 'real' community sentiment is actually NEAR-BALANCED — not the lopsided picture the raw numbers suggest."),
    ("Top 5 users posted",
     f"{142+47+18+12+12} of {TOTAL} comments = {(142+47+18+12+12)/TOTAL*100:.1f}%. "
     "Forum sentiment is dominated by a small handful of voices, not a wide community."),
    ("Reading recommendation",
     "When citing MoneyControl sentiment in client decks, present BOTH the raw number and the rajbha73-adjusted "
     "number. Otherwise the data overstates the bearish consensus."),
]
ur = uc_row + 1
for label, txt in uc_text:
    ws.cell(row=ur, column=2, value=label); style_label(ws.cell(row=ur, column=2))
    ws.merge_cells(start_row=ur, start_column=3, end_row=ur, end_column=9)
    ws.cell(row=ur, column=3, value=txt); style_cell(ws.cell(row=ur, column=3), wrap=True)
    ws.row_dimensions[ur].height = 58
    ur += 1

# Section 6: Timeline highlights
tl_row = ur + 1
ws.merge_cells(start_row=tl_row, start_column=2, end_row=tl_row, end_column=9)
ws.cell(row=tl_row, column=2, value="6. Timeline highlights")
style_section(ws.cell(row=tl_row, column=2)); ws.row_dimensions[tl_row].height = 22

tl_notes = [
    ("Listing-day panic (Apr 7–10)",
     "84 comments / net −23 — heaviest forum activity in the period. New listing reality hitting hard."),
    ("Brief stabilisation (Apr 13–22)",
     "Mixed sentiment with some positive days (Apr 17: +7 net, Apr 21: +3 net). Likely brief technical recovery."),
    ("Sustained May bearishness",
     "Almost every day in May with activity is net-negative. -30 net for the month."),
    ("June acceleration of negativity",
     "Jun 11 alone: 13 comments, ALL bearish, net −13. June overall is the lowest-sentiment month of the dataset."),
    ("Activity declining over time",
     "Comment volume drops from 84 in first 4 days to a handful per day by mid-June. The conversation is dying — but the few who still post are uniformly negative."),
]
tn = tl_row + 1
for label, txt in tl_notes:
    ws.cell(row=tn, column=2, value=label); style_label(ws.cell(row=tn, column=2))
    ws.merge_cells(start_row=tn, start_column=3, end_row=tn, end_column=9)
    ws.cell(row=tn, column=3, value=txt); style_cell(ws.cell(row=tn, column=3), wrap=True)
    ws.row_dimensions[tn].height = 42
    tn += 1

for col, w in {"A":2,"B":28,"C":12,"D":13,"E":24,"F":14,"G":14,"H":14,"I":14}.items():
    ws.column_dimensions[col].width = w

# ===== Build MoneyControl - Comments sheet =====
wc = wb.create_sheet("MoneyControl - Comments")
wc.sheet_view.showGridLines = False
wc.merge_cells("B2:I2")
wc["B2"] = "MoneyControl — All 323 comments with sentiment + theme"
style_title(wc["B2"]); wc.row_dimensions[2].height = 32
wc.merge_cells("B3:I3")
wc["B3"] = "Filterable. Bearish / Bullish / Neutral are colour-coded. New-tier user flag in the Tier column."
style_subtitle(wc["B3"])

cols = [("#",5),("Date",8),("Time",9),("Username",18),("Tier",10),("Sentiment",11),("Theme",22),("Comment",75)]
for i,(n,w) in enumerate(cols):
    wc.column_dimensions[get_column_letter(2+i)].width = w
    style_header(wc.cell(row=4, column=2+i, value=n))
wc.row_dimensions[4].height = 28
wc.column_dimensions["A"].width = 2

for i, row in mc_comments.iterrows():
    r = 5 + i
    vals = [row["#"], row["Date"], row["Time"], row["Username"], row["Member Tier"],
            row["Sentiment"], row["Theme"], str(row["Comment"])[:500]]
    for j, v in enumerate(vals):
        cell = wc.cell(row=r, column=2+j, value=v)
        style_cell(cell, center=(j in (0,1,2,4,5,6)), wrap=(j==7))
    # Sentiment color
    sc = wc.cell(row=r, column=2+5)
    senti = row["Sentiment"]
    if senti == "Bullish": sc.fill = PatternFill("solid", start_color=POS_GREEN)
    elif senti == "Bearish": sc.fill = PatternFill("solid", start_color=NEG_RED)
    else: sc.fill = PatternFill("solid", start_color=NEU_YEL)
    # Highlight rajbha73
    if row["Username"] == "rajbha73":
        wc.cell(row=r, column=2+3).fill = PatternFill("solid", start_color=NEU_YEL)

wc.freeze_panes = "C5"
wc.auto_filter.ref = f"B4:I{4+len(mc_comments)}"

# ===== Build MoneyControl - Users sheet =====
wu = wb.create_sheet("MoneyControl - Users")
wu.sheet_view.showGridLines = False
wu.merge_cells("B2:H2")
wu["B2"] = "MoneyControl — User activity & sentiment"
style_title(wu["B2"]); wu.row_dimensions[2].height = 32
wu.merge_cells("B3:H3")
wu["B3"] = f"{len(mc_users)} unique users ranked by post volume. Top user (rajbha73) made {rb_posts} of {TOTAL} comments ({rb_posts/TOTAL*100:.1f}%) — flagged in lime."
style_subtitle(wu["B3"])

ucols = [("Rank",6),("Username",24),("Total posts",11),("Bearish",10),("Bullish",10),("Neutral",10),("Dominant stance",18),("% of total comments",16)]
for i,(n,w) in enumerate(ucols):
    wu.column_dimensions[get_column_letter(2+i)].width = w
    style_header(wu.cell(row=4, column=2+i, value=n))
wu.row_dimensions[4].height = 28
wu.column_dimensions["A"].width = 2

# Sort users by Total Posts descending
mc_users_sorted = mc_users.sort_values("Total Posts", ascending=False).reset_index(drop=True)
for i, row in mc_users_sorted.iterrows():
    r = 5 + i
    rank = i + 1
    vals = [rank, row["Username"], int(row["Total Posts"]), int(row["Bearish"]),
            int(row["Bullish"]), int(row["Neutral"]), row["Dominant Stance"]]
    for j, v in enumerate(vals):
        cell = wu.cell(row=r, column=2+j, value=v)
        style_cell(cell, center=(j != 1), bold=(j in (1,2)))
    # % column
    pct_cell = wu.cell(row=r, column=2+7, value=f"=D{r}/{TOTAL}")
    pct_cell.number_format = "0.0%"
    style_cell(pct_cell, center=True)
    # Dominant stance color
    sc = wu.cell(row=r, column=2+6)
    stance = row["Dominant Stance"]
    if stance == "Bullish": sc.fill = PatternFill("solid", start_color=POS_GREEN)
    elif stance == "Bearish": sc.fill = PatternFill("solid", start_color=NEG_RED)
    else: sc.fill = PatternFill("solid", start_color=NEU_YEL)
    # Highlight rajbha73
    if row["Username"] == "rajbha73":
        wu.cell(row=r, column=2+1).fill = PatternFill("solid", start_color=LIME)
        wu.cell(row=r, column=2+2).fill = PatternFill("solid", start_color=LIME)

wu.freeze_panes = "C5"

# ===== Build MoneyControl - Trend sheet =====
wt = wb.create_sheet("MoneyControl - Trend")
wt.sheet_view.showGridLines = False
wt.merge_cells("B2:H2")
wt["B2"] = "MoneyControl — Date-wise volume & sentiment trend"
style_title(wt["B2"]); wt.row_dimensions[2].height = 32
wt.merge_cells("B3:H3")
wt["B3"] = "Daily aggregates from Apr 7 to Jun 20, 2026. Net column = Bullish − Bearish (more negative = more bearish day)."
style_subtitle(wt["B3"])

tcols = [("Date",12),("Total",10),("Bearish",10),("Bullish",10),("Neutral",10),("Net (Bull−Bear)",16),("Net bar",30)]
for i,(n,w) in enumerate(tcols):
    wt.column_dimensions[get_column_letter(2+i)].width = w
    style_header(wt.cell(row=4, column=2+i, value=n))
wt.row_dimensions[4].height = 28
wt.column_dimensions["A"].width = 2

for i, row in mc_trend.reset_index(drop=True).iterrows():
    r = 5 + i
    vals = [row["Date"], int(row["Total"]), int(row["Bearish"]), int(row["Bullish"]),
            int(row["Neutral"]), int(row["Net (Bull−Bear)"])]
    for j, v in enumerate(vals):
        cell = wt.cell(row=r, column=2+j, value=v)
        style_cell(cell, center=True, bold=(j==0))
    # Net bar
    net = int(row["Net (Bull−Bear)"])
    if net < 0:
        bar = "█" * min(abs(net), 30)
        bar_text = f"{bar}"
        color = "F8696B"
    elif net > 0:
        bar = "█" * min(net, 30)
        bar_text = f"{bar}"
        color = "63BE7B"
    else:
        bar_text = "—"
        color = "999999"
    bar_cell = wt.cell(row=r, column=2+6, value=bar_text)
    bar_cell.font = Font(name=FONT, size=10, color=color, bold=True)
    bar_cell.alignment = Alignment(horizontal="left", vertical="center")
    bar_cell.border = border_all
    # Color net column
    nc = wt.cell(row=r, column=2+5)
    if net < 0: nc.fill = PatternFill("solid", start_color=NEG_RED)
    elif net > 0: nc.fill = PatternFill("solid", start_color=POS_GREEN)
    else: nc.fill = PatternFill("solid", start_color=NEU_YEL)

# Apply color scale to Total column
wt.conditional_formatting.add(
    f"C5:C{4+len(mc_trend)}",
    ColorScaleRule(start_type="min", start_color="FFFFFF",
                   end_type="max", end_color=LIME_DARK),
)

wt.freeze_panes = "C5"

# ===== UPDATE MASTER SUMMARY =====
ms = wb["Master Summary"]
ms["B3"] = ("Sources: Ambitionbox + Google Review + YouTube (Aeroplane Rice + ACJK IPO) + Reddit + Quora + MoneyControl Forum  |  "
            "Prepared by DigiVeritaz")
style_subtitle(ms["B3"])

# Find "2. Headline numbers" and insert MoneyControl row before it
headline_row = None
for r in range(1, ms.max_row+1):
    if isinstance(ms.cell(row=r, column=2).value, str) and ms.cell(row=r, column=2).value.startswith("2. Headline"):
        headline_row = r
        break

ms.insert_rows(headline_row)
mc_row = headline_row
safe_clear_row_merges_and_cells(ms, mc_row)

def w(col, val, bold=False, center=True, fill=None, num_fmt=None):
    cell = ms.cell(row=mc_row, column=col, value=val)
    cell.font = Font(name=FONT, size=10, bold=bold, color="111111")
    cell.alignment = Alignment(
        horizontal="center" if center else "left",
        vertical="center", wrap_text=True,
        indent=0 if center else 1)
    cell.border = border_all
    if fill: cell.fill = PatternFill("solid", start_color=fill)
    if num_fmt: cell.number_format = num_fmt

w(2, "MoneyControl Stocks Forum", bold=True, center=False)
w(3, "Post-listing investor discussion", center=False)
w(4, TOTAL)
w(5, "—")
w(6, "Apr 7 – Jun 20, 2026")
w(7, f"={BULL}/{TOTAL}", fill=POS_GREEN, num_fmt="0.0%")
w(8, f"={NEU}/{TOTAL}", fill=NEU_YEL, num_fmt="0.0%")
w(9, f"={BEAR}/{TOTAL}", fill=NEG_RED, num_fmt="0.0%")

# Add MoneyControl headline rows after Quora coverage
quora_row = None
for r in range(1, ms.max_row+1):
    if ms.cell(row=r, column=2).value == "Quora coverage":
        quora_row = r
        break

if quora_row:
    ms.insert_rows(quora_row + 1, amount=2)
    for i, (label, val) in enumerate([
        ("MoneyControl forum activity", f"{TOTAL} comments, {len(mc_users)} users (Apr 7 – Jun 20, 2026)"),
        ("MoneyControl headline finding", f"58% bearish raw; ~43% bearish after excluding rajbha73's {rb_posts} dominant-bear posts"),
    ]):
        rr = quora_row + 1 + i
        safe_clear_row_merges_and_cells(ms, rr)
        ms.cell(row=rr, column=2, value=label); style_label(ms.cell(row=rr, column=2))
        ms.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=5)
        cell = ms.cell(row=rr, column=3, value=val)
        cell.font = Font(name=FONT, size=10, bold=True, color="111111")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_all
        for c in range(4,6): ms.cell(row=rr, column=c).border = border_all
        ms.row_dimensions[rr].height = 32

# Add Key Signal entry for MoneyControl - insert just after "Pre-listing narrative"
pln_row = None
for r in range(1, ms.max_row+1):
    if ms.cell(row=r, column=2).value == "Pre-listing narrative":
        pln_row = r
        break

if pln_row:
    ms.insert_rows(pln_row + 1)
    rr = pln_row + 1
    safe_clear_row_merges_and_cells(ms, rr)
    ms.cell(row=rr, column=2, value="MoneyControl forum signal")
    style_label(ms.cell(row=rr, column=2))
    ms.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=9)
    txt = (f"323 MoneyControl forum comments over 75 days (Apr 7 – Jun 20, 2026) show {BEAR/TOTAL*100:.0f}% bearish "
           f"sentiment headline, but the picture is heavily concentrated — one user (rajbha73) alone posted "
           f"{rb_posts} comments ({rb_posts/TOTAL*100:.0f}% of all). Adjusted for this skew, sentiment is more "
           f"like {ex_bear/ex_total*100:.0f}% bearish vs {ex_bull/ex_total*100:.0f}% bullish — still net negative, "
           "but a near-balanced community rather than a stampede. Dominant themes: 'Price Target' speculation "
           "(49%), 'Fundamentals/News' (18%), and 'Fraud/Governance' allegations (9%) calling for SEBI to scrutinise "
           "listing pricing. Crucially, 88% of posts come from 'New' accounts — high noise / possible sock-puppet risk.")
    cell = ms.cell(row=rr, column=3, value=txt)
    cell.font = Font(name=FONT, size=10, color="111111")
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    cell.border = border_all
    ms.row_dimensions[rr].height = 95

# ===== Reorder sheets =====
target_order = [
    "Master Summary",
    "Ambitionbox - Summary",
    "Ambitionbox - Reviews",
    "Google Review - Summary",
    "Google Review - Detail",
    "YouTube Aeroplane - Summary",
    "YouTube Aeroplane - Videos",
    "YouTube Aeroplane - Comments",
    "YouTube ACJK IPO - Summary",
    "YouTube ACJK IPO - Videos",
    "YouTube ACJK IPO - Comments",
    "Reddit - Summary",
    "Reddit - Comments",
    "Quora - Summary",
    "MoneyControl - Summary",
    "MoneyControl - Comments",
    "MoneyControl - Users",
    "MoneyControl - Trend",
]
existing = wb.sheetnames
missing = [s for s in target_order if s not in existing]
print(f"Missing from target: {missing}")
if not missing:
    wb._sheets = [wb[name] for name in target_order]

out = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
wb.save(out)
print(f"Saved. Sheets ({len(wb.sheetnames)}):")
for s in wb.sheetnames:
    print(f"  - {s}")
