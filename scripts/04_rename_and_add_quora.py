"""
1. Rename sheets to use platform names (YouTube / Google Review / Reddit / Quora)
2. Add Quora as 6th data source
3. Update Master Summary
"""
import shutil
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

LIME = "C4D600"; BLACK = "111111"; WHITE = "FFFFFF"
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

src = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
shutil.copy(src, "/home/claude/_backup_pre_rename.xlsx")
wb = load_workbook(src)

# ===== RENAME SHEETS =====
renames = {
    "Ambitionbox - Summary":     "Ambitionbox - Summary",          # unchanged
    "Ambitionbox - Reviews":     "Ambitionbox - Reviews",          # unchanged
    "Google Reviews - Summary":  "Google Review - Summary",
    "Google Reviews - Detail":   "Google Review - Detail",
    "Aeroplane Rice - Summary":  "YouTube Aeroplane - Summary",
    "Aeroplane Rice - Videos":   "YouTube Aeroplane - Videos",
    "Aeroplane Rice - Comments": "YouTube Aeroplane - Comments",
    "ACJK IPO - Summary":        "YouTube ACJK IPO - Summary",
    "ACJK IPO - Videos":         "YouTube ACJK IPO - Videos",
    "ACJK IPO - Comments":       "YouTube ACJK IPO - Comments",
    "ACJK Reddit - Summary":     "Reddit - Summary",
    "ACJK Reddit - Comments":    "Reddit - Comments",
}

# IMPORTANT: cross-sheet formula references must be updated when sheets are renamed.
# Build a list of all formula-bearing cells across the workbook and rewrite references.

def update_formulas_for_rename(workbook, name_map):
    for ws in workbook.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value and isinstance(cell.value, str) and cell.value.startswith("="):
                    new_formula = cell.value
                    for old, new in name_map.items():
                        if old != new and old in new_formula:
                            # Replace 'OldName'! with 'NewName'!  (handles quoted refs)
                            new_formula = new_formula.replace(f"'{old}'!", f"'{new}'!")
                            new_formula = new_formula.replace(f"{old}!", f"'{new}'!")
                    cell.value = new_formula

# First update formulas (using old->new mapping), THEN rename the sheets
update_formulas_for_rename(wb, renames)

for old, new in renames.items():
    if old != new and old in wb.sheetnames:
        wb[old].title = new

# ===== ADD QUORA SHEET =====
# Quora data extracted from user's message
quora_entries = [
    {
        "id": 1,
        "type": "Post",
        "author": "Mahesh",
        "author_bio": "Contractor at Aringar Anna Government Arts College Karaikal (2008–present)",
        "date": "Mar 23, 2026",
        "title": "Amir Chand Jagdish Kumar IPO GMP, Date, Price, Analysis 2026",
        "content": ("The Amir Chand Jagdish Kumar IPO GMP is around ₹0–₹6, opens on 24 March 2026 "
                    "with a price band of ₹201–₹212. Check issue size, lot size, face value, etc. "
                    "(Includes affiliate link to trendytraders.in.)"),
        "views": "12 views",
        "sentiment": "Neutral",
        "theme": "Informational / promotional link post",
    },
    {
        "id": 2,
        "type": "Comment",
        "author": "Mayank Solanki",
        "author_bio": "(no bio shown)",
        "date": "Mar 25, 2026",
        "title": "Reply to Mahesh's post",
        "content": ("Latest live data — Amir Chand IPO: ₹201-212 | GMP: ₹7 (~3.3% gain) | "
                    "Subscription: 1.19x (HNI 4.61x — strong demand!) | "
                    "Live tracking link to ipocracker.com."),
        "views": "—",
        "sentiment": "Positive",
        "theme": "Bullish subscription / GMP commentary",
    },
]

q_total = len(quora_entries)
q_pos = sum(1 for q in quora_entries if q["sentiment"] == "Positive")
q_neu = sum(1 for q in quora_entries if q["sentiment"] == "Neutral")
q_neg = sum(1 for q in quora_entries if q["sentiment"] == "Negative")

qs = wb.create_sheet("Quora - Summary")
qs.sheet_view.showGridLines = False
qs.merge_cells("B2:H2")
qs["B2"] = "Quora — Amir Chand Jagdish Kumar IPO discussion"
style_title(qs["B2"]); qs.row_dimensions[2].height = 32
qs.merge_cells("B3:H3")
qs["B3"] = ("1 post + 1 comment captured. Both pre-listing (Mar 23 & Mar 25, 2026). "
            "Low organic reach — post has only 12 views. Mostly promotional/affiliate content.")
style_subtitle(qs["B3"])

# Section 1: Quora at a glance
qs.merge_cells("B5:H5"); qs["B5"] = "1. Quora at a glance"
style_section(qs["B5"]); qs.row_dimensions[5].height = 22

snap_rows = [
    ("Total entries captured", f"{q_total} (1 post + 1 comment)"),
    ("Post views", "12"),
    ("Date range", "Mar 23 – Mar 25, 2026 (both pre-listing)"),
    ("Sentiment", f"{q_pos} positive, {q_neu} neutral, {q_neg} negative"),
    ("External links present", "trendytraders.in (post) + ipocracker.com (comment) — both affiliate / lead-gen sites"),
    ("Authors' credentials", "Mahesh: Contractor at Govt Arts College Karaikal. Mayank Solanki: no bio shown."),
    ("IPO data points cited", "Price band ₹201–212  •  GMP ₹0–7  •  Subscription 1.19x (HNI 4.61x)"),
]
r = 6
for label, val in snap_rows:
    qs.cell(row=r, column=2, value=label); style_label(qs.cell(row=r, column=2))
    qs.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
    qs.cell(row=r, column=3, value=val); style_cell(qs.cell(row=r, column=3), bold=True)
    for c in range(4,9): qs.cell(row=r, column=c).border = border_all
    r += 1

# Section 2: Full entries
sd = r + 1
qs.merge_cells(start_row=sd, start_column=2, end_row=sd, end_column=8)
qs.cell(row=sd, column=2, value="2. Full entries")
style_section(qs.cell(row=sd, column=2)); qs.row_dimensions[sd].height = 22

hdr = sd + 1
for i, h in enumerate(["#", "Type", "Author", "Date", "Content", "Sentiment", "Theme"]):
    style_header(qs.cell(row=hdr, column=2+i, value=h))
qs.row_dimensions[hdr].height = 22

for i, q in enumerate(quora_entries):
    rr = hdr + 1 + i
    vals = [q["id"], q["type"], f'{q["author"]}\n({q["author_bio"]})', q["date"],
            f'{q["title"]}\n\n{q["content"]}', q["sentiment"], q["theme"]]
    for j, v in enumerate(vals):
        cell = qs.cell(row=rr, column=2+j, value=v)
        style_cell(cell, center=(j in (0,1,3,5)), wrap=(j in (2,4,6)))
    # Color sentiment
    sc = qs.cell(row=rr, column=2+5)
    if q["sentiment"] == "Positive": sc.fill = PatternFill("solid", start_color=POS_GREEN)
    elif q["sentiment"] == "Negative": sc.fill = PatternFill("solid", start_color=NEG_RED)
    else: sc.fill = PatternFill("solid", start_color=NEU_YEL)
    qs.row_dimensions[rr].height = 110

# Section 3: Observations
obs_row = hdr + 1 + len(quora_entries) + 1
qs.merge_cells(start_row=obs_row, start_column=2, end_row=obs_row, end_column=8)
qs.cell(row=obs_row, column=2, value="3. Observations & cross-platform context")
style_section(qs.cell(row=obs_row, column=2)); qs.row_dimensions[obs_row].height = 22

obs_rows = [
    ("Low organic engagement",
     "The post has 12 views and 1 comment — Quora is essentially not an active discussion channel for this IPO. Most Quora 'discussion' visible is affiliate-driven content pushing readers to third-party tracking sites."),
    ("Affiliate / SEO pattern",
     "Both entries embed external links (trendytraders.in, ipocracker.com). This is the classic Quora SEO pattern where users post IPO content with affiliate links to drive traffic to financial blogs — not genuine retail sentiment."),
    ("Pre-listing optimism alignment",
     "Mayank's comment cites 'HNI 4.61x — strong demand!' on Mar 25 — this matches the largely positive pre-listing YouTube IPO sentiment (23% positive). HNI demand was real; the listing aftermath is what changed."),
    ("Data point: subscription strength",
     "Quora records 1.19x overall subscription with HNI 4.61x. This is the kind of pre-listing metric that fed the bullish narrative — and that the post-listing Reddit thread (43.5% loss) reveals to have been a poor predictor of price action."),
    ("Reputation channel value",
     "Quora's value here is more as a leading-indicator of pre-IPO buzz architecture (affiliate SEO + GMP commentary) than as a sentiment channel. For ACJK specifically, Quora reach is minimal — not a priority monitoring channel."),
    ("Sample caveat",
     "n=2 entries. Directional only. Real Quora coverage may extend beyond what was captured in this screenshot."),
]
br = obs_row + 1
for label, txt in obs_rows:
    qs.cell(row=br, column=2, value=label); style_label(qs.cell(row=br, column=2))
    qs.merge_cells(start_row=br, start_column=3, end_row=br, end_column=8)
    qs.cell(row=br, column=3, value=txt); style_cell(qs.cell(row=br, column=3), wrap=True)
    qs.row_dimensions[br].height = 55
    br += 1

# Column widths
for col, w in {"A":2,"B":24,"C":11,"D":24,"E":15,"F":50,"G":12,"H":24}.items():
    qs.column_dimensions[col].width = w

# ===== UPDATE MASTER SUMMARY =====
ms = wb["Master Summary"]
ms["B3"] = ("Sources: Ambitionbox + Google Review + YouTube (Aeroplane Rice + ACJK IPO) + Reddit + Quora  |  "
            "Prepared by DigiVeritaz")
style_subtitle(ms["B3"])

# Update the source-table row labels to reflect platform-based naming
# Find and update existing row labels
relabel = {
    "Aeroplane Rice — YouTube":   "YouTube — Aeroplane Rice",
    "ACJK IPO — YouTube":         "YouTube — ACJK IPO",
    "r/IPO_India Reddit thread":  "Reddit — r/IPO_India thread",
    "Google Search reviews":       "Google Review — business profile",
}
for r in range(1, ms.max_row+1):
    val = ms.cell(row=r, column=2).value
    if isinstance(val, str) and val in relabel:
        ms.cell(row=r, column=2).value = relabel[val]

# Add Quora row to data-sources table. Find "2. Headline numbers"
headline_row = None
for r in range(1, ms.max_row+1):
    if isinstance(ms.cell(row=r, column=2).value, str) and ms.cell(row=r, column=2).value.startswith("2. Headline"):
        headline_row = r
        break

# Insert one row before headline_row for Quora
ms.insert_rows(headline_row)
q_row = headline_row

# Need to clear any propagated merges on this row
to_remove = [mr for mr in list(ms.merged_cells.ranges) if mr.min_row == q_row]
for mr in to_remove:
    ms.merged_cells.ranges.remove(mr)

# Replace any MergedCell objects with real Cells (forcibly)
from openpyxl.cell.cell import Cell
for col in range(1, 12):
    if (q_row, col) in ms._cells:
        cell_obj = ms._cells[(q_row, col)]
        if type(cell_obj).__name__ == "MergedCell":
            del ms._cells[(q_row, col)]
            ms._cells[(q_row, col)] = Cell(ms, row=q_row, column=col)

# Write Quora row
def w(col, val, bold=False, center=True, fill=None, num_fmt=None):
    cell = ms.cell(row=q_row, column=col, value=val)
    cell.font = Font(name=FONT, size=10, bold=bold, color="111111")
    cell.alignment = Alignment(
        horizontal="center" if center else "left",
        vertical="center", wrap_text=True,
        indent=0 if center else 1)
    cell.border = border_all
    if fill: cell.fill = PatternFill("solid", start_color=fill)
    if num_fmt: cell.number_format = num_fmt

w(2, "Quora — IPO post + comment", bold=True, center=False)
w(3, "Pre-listing buzz / affiliate content", center=False)
w(4, q_total)
w(5, "—")
w(6, "Mar 23 – Mar 25, 2026")
w(7, f"={q_pos}/{q_total}", fill=POS_GREEN, num_fmt="0.0%")
w(8, f"={q_neu}/{q_total}", fill=NEU_YEL, num_fmt="0.0%")
w(9, f"={q_neg}/{q_total}", fill=NEG_RED, num_fmt="0.0%")

# Add Quora row in headline numbers section. Find the Reddit headline finding row.
last_headline = None
for r in range(1, ms.max_row+1):
    if ms.cell(row=r, column=2).value == "Reddit headline finding":
        last_headline = r
        break
if last_headline:
    ms.insert_rows(last_headline + 1)
    new_row = last_headline + 1
    # Clear any inherited merges
    to_remove = [mr for mr in list(ms.merged_cells.ranges) if mr.min_row == new_row]
    for mr in to_remove:
        ms.merged_cells.ranges.remove(mr)
    # Force-replace any MergedCell objects
    for col in range(1, 12):
        if (new_row, col) in ms._cells:
            cell_obj = ms._cells[(new_row, col)]
            if type(cell_obj).__name__ == "MergedCell":
                del ms._cells[(new_row, col)]
                ms._cells[(new_row, col)] = Cell(ms, row=new_row, column=col)
    ms.cell(row=new_row, column=2, value="Quora coverage"); style_label(ms.cell(row=new_row, column=2))
    ms.merge_cells(start_row=new_row, start_column=3, end_row=new_row, end_column=5)
    cell = ms.cell(row=new_row, column=3, value="2 entries — 1 post (12 views) + 1 bullish comment; affiliate-driven, minimal reach")
    cell.font = Font(name=FONT, size=10, bold=True, color="111111")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = border_all
    for c in range(4,6): ms.cell(row=new_row, column=c).border = border_all
    ms.row_dimensions[new_row].height = 32

# Add a "Pre-listing narrative alignment" entry in Key signals section
sig_section = None
for r in range(1, ms.max_row+1):
    label = ms.cell(row=r, column=2).value
    if isinstance(label, str) and label.startswith("3. Key signals"):
        sig_section = r
        break

if sig_section:
    # Insert just after existing "Reddit reality check" row
    insert_after = sig_section
    for r in range(sig_section, ms.max_row+1):
        if ms.cell(row=r, column=2).value == "Reddit reality check":
            insert_after = r
            break
    ms.insert_rows(insert_after + 1)
    new_row = insert_after + 1
    to_remove = [mr for mr in list(ms.merged_cells.ranges) if mr.min_row == new_row]
    for mr in to_remove:
        ms.merged_cells.ranges.remove(mr)
    for col in range(1, 12):
        if (new_row, col) in ms._cells:
            cell_obj = ms._cells[(new_row, col)]
            if type(cell_obj).__name__ == "MergedCell":
                del ms._cells[(new_row, col)]
                ms._cells[(new_row, col)] = Cell(ms, row=new_row, column=col)
    ms.cell(row=new_row, column=2, value="Pre-listing narrative")
    style_label(ms.cell(row=new_row, column=2))
    ms.merge_cells(start_row=new_row, start_column=3, end_row=new_row, end_column=9)
    txt = ("Quora + YouTube IPO content (Mar 2026) shows a uniformly bullish pre-listing narrative — "
           "'HNI 4.61x — strong demand!', apply/subscribe signals dominating. Both channels relied on "
           "affiliate links + influencer commentary. The Reddit thread (Apr 2026, post-listing) shows "
           "this narrative did not survive contact with price action. The pattern — bullish pre-listing "
           "ecosystem on YouTube/Quora followed by negative post-listing retail reaction on Reddit — is "
           "the single most actionable insight in this dataset.")
    cell = ms.cell(row=new_row, column=3, value=txt)
    cell.font = Font(name=FONT, size=10, color="111111")
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    cell.border = border_all
    ms.row_dimensions[new_row].height = 75

# ===== REORDER SHEETS =====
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
]
# Ensure all are present
existing = wb.sheetnames
print("Current sheets:", existing)
missing = [s for s in target_order if s not in existing]
extra = [s for s in existing if s not in target_order]
print("Missing from target:", missing)
print("Extra in workbook:", extra)
if not missing:
    wb._sheets = [wb[name] for name in target_order]

out = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
wb.save(out)
print(f"Saved. Sheets: {wb.sheetnames}")
