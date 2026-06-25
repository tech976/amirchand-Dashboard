"""
Final polish — non-destructive approach.
1. Restore from clean backup
2. Fix Visual split (just text rewrite, no structural changes)
3. Remove the broken chart object
4. Write inline weekly bars INTO the existing empty rows (no delete_rows)
5. Set leftover empty rows to height=4 to close the visual gap
"""
import shutil
from collections import defaultdict
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

LIME = "C4D600"; BLACK = "111111"; WHITE = "FFFFFF"
LIGHT_GREY = "F2F2F2"; GREY_BORDER = "D9D9D9"
POS_GREEN = "63BE7B"; POS_GREEN_LIGHT = "D6EAD3"
NEG_RED = "F8696B"; NEG_RED_LIGHT = "F4CCCC"
NEU_AMBER = "FFC107"
FONT = "Arial"
thin = Side(border_style="thin", color=GREY_BORDER)
border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

# Restore clean
shutil.copy("/home/claude/_backup_pre_polish.xlsx",
            "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx")
wb = load_workbook("/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx")
ws = wb["Master Summary"]

# ===== 1. Fix Visual split column =====
source_data = [
    (14, None, None, None), (15, 29, 2, 6), (16, 51, 135, 14),
    (17, 69, 198, 29), (18, 0, 6, 17), (19, 1, 1, 0), (20, 83, 52, 188),
]
for row, pos, neu, neg in source_data:
    if pos is None: continue
    total = pos + neu + neg
    label = f"  {pos/total*100:.0f}% / {neu/total*100:.0f}% / {neg/total*100:.0f}%"
    cell = ws.cell(row=row, column=8)
    cell.value = "█" * 20 + label
    if pos > neg * 1.5: color = POS_GREEN
    elif neg > pos * 1.5: color = NEG_RED
    else: color = NEU_AMBER
    cell.font = Font(name=FONT, size=11, bold=True, color=color)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    cell.border = border_all

# ===== 2. Remove broken charts =====
ws._charts = []

# ===== 3. Build weekly aggregation =====
trend_ws = wb["MoneyControl - Trend"]
trend_data = []
for row_idx in range(5, trend_ws.max_row + 1):
    date_str = trend_ws.cell(row=row_idx, column=2).value
    total = trend_ws.cell(row=row_idx, column=3).value
    bear = trend_ws.cell(row=row_idx, column=4).value
    bull = trend_ws.cell(row=row_idx, column=5).value
    if date_str and isinstance(total, int):
        trend_data.append({"date": str(date_str), "total": total, "bull": bull, "bear": bear})

def parse_date(s):
    try: return datetime.strptime(f"{s} 2026", "%b %d %Y")
    except: return None

weekly = defaultdict(lambda: {"bull": 0, "bear": 0, "total": 0, "dates": []})
for d in trend_data:
    dt = parse_date(d["date"])
    if dt is None: continue
    key = (dt.year, dt.isocalendar()[1])
    weekly[key]["bull"] += d["bull"]
    weekly[key]["bear"] += d["bear"]
    weekly[key]["total"] += d["total"]
    weekly[key]["dates"].append(dt)

weeks_sorted = sorted(weekly.items(), key=lambda x: x[0])
week_rows = []
for (year, week), v in weeks_sorted:
    start, end = min(v["dates"]), max(v["dates"])
    label = f"{start.strftime('%b %d')} – {end.strftime('%b %d')}"
    week_rows.append({"label": label, "total": v["total"], "bull": v["bull"], "bear": v["bear"]})

# ===== 4. Find layout positions =====
trend_section_row = None
themes_section_row = None
for r in range(1, ws.max_row + 1):
    v = ws.cell(row=r, column=2).value
    if isinstance(v, str):
        if "MoneyControl daily sentiment trend" in v:
            trend_section_row = r
        elif "Top themes" in v:
            themes_section_row = r

print(f"Trend section: r{trend_section_row} | Themes section: r{themes_section_row}")
print(f"Available rows between: {themes_section_row - trend_section_row - 1}")
print(f"Need: 1 header + {len(week_rows)} weeks + 1 observation = {len(week_rows) + 2}")

# Available between sections
available = themes_section_row - trend_section_row - 1
needed = len(week_rows) + 2

if available >= needed:
    # Update section title
    ws.cell(row=trend_section_row, column=2).value = "MoneyControl weekly sentiment trend (Apr – Jun 2026)"

    hdr_row = trend_section_row + 1

    # Clear any cells in target rows (write fresh)
    def clear_row(r):
        for c in range(2, 14):
            cell = ws.cell(row=r, column=c)
            cell.value = None
            cell.fill = PatternFill(fill_type=None)
            cell.border = Border()
            cell.alignment = Alignment()
            cell.font = Font()
        # Remove any merges starting in this row
        to_remove = [mr for mr in list(ws.merged_cells.ranges) if mr.min_row == r]
        for mr in to_remove:
            ws.merged_cells.ranges.remove(mr)

    for r in range(hdr_row, themes_section_row):
        clear_row(r)

    # Style helpers
    def f_th(c, text):
        c.value = text
        c.font = Font(name=FONT, size=10, bold=True, color=BLACK)
        c.fill = PatternFill("solid", start_color=LIME)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border_all

    def f_td(c, val, bold=False, center=False, fill=None):
        c.value = val
        c.font = Font(name=FONT, size=10, bold=bold, color=BLACK)
        c.alignment = Alignment(
            horizontal="center" if center else "left",
            vertical="center", indent=0 if center else 1)
        c.border = border_all
        if fill: c.fill = PatternFill("solid", start_color=fill)

    # Header row
    ws.merge_cells(start_row=hdr_row, start_column=2, end_row=hdr_row, end_column=4)
    f_th(ws.cell(row=hdr_row, column=2), "Week")
    f_th(ws.cell(row=hdr_row, column=5), "Total")
    f_th(ws.cell(row=hdr_row, column=6), "Bullish")
    f_th(ws.cell(row=hdr_row, column=7), "Bearish")
    ws.merge_cells(start_row=hdr_row, start_column=8, end_row=hdr_row, end_column=13)
    f_th(ws.cell(row=hdr_row, column=8), "Bullish (green) / Bearish (red) — bars proportional to volume")
    ws.row_dimensions[hdr_row].height = 26

    # Data rows
    max_vol = max(max(w["bull"], w["bear"]) for w in week_rows) if week_rows else 1
    BAR_WIDTH = 38
    for i, w in enumerate(week_rows):
        r = hdr_row + 1 + i
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        f_td(ws.cell(row=r, column=2), w["label"], bold=True)
        f_td(ws.cell(row=r, column=5), w["total"], center=True)
        f_td(ws.cell(row=r, column=6), w["bull"], center=True, fill=POS_GREEN_LIGHT)
        f_td(ws.cell(row=r, column=7), w["bear"], center=True, fill=NEG_RED_LIGHT)

        bull_chars = round(w["bull"] / max_vol * BAR_WIDTH)
        bear_chars = round(w["bear"] / max_vol * BAR_WIDTH)

        ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=10)
        bcell = ws.cell(row=r, column=8)
        bcell.value = ("█" * bull_chars + f"  {w['bull']}") if w["bull"] > 0 else "—"
        bcell.font = Font(name=FONT, size=11, bold=True, color=POS_GREEN)
        bcell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        bcell.border = border_all
        bcell.fill = PatternFill("solid", start_color=WHITE)

        ws.merge_cells(start_row=r, start_column=11, end_row=r, end_column=13)
        rcell = ws.cell(row=r, column=11)
        rcell.value = ("█" * bear_chars + f"  {w['bear']}") if w["bear"] > 0 else "—"
        rcell.font = Font(name=FONT, size=11, bold=True, color=NEG_RED)
        rcell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        rcell.border = border_all
        rcell.fill = PatternFill("solid", start_color=WHITE)

        ws.row_dimensions[r].height = 22

    # Observation
    obs_row = hdr_row + 1 + len(week_rows)
    ws.merge_cells(start_row=obs_row, start_column=2, end_row=obs_row, end_column=13)
    tc = ws.cell(row=obs_row, column=2)
    tc.value = ("Observation: Bullish volume collapses after the listing week (Apr 7-13). "
                "Bearish volume sustains through May-June and peaks in mid-June (Jun 8-12: 38 bearish, 0 bullish). "
                "Conversation thins over time but residual tone stays negative.")
    tc.font = Font(name=FONT, size=10, italic=True, color="555555")
    tc.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    tc.fill = PatternFill("solid", start_color=LIGHT_GREY)
    tc.border = border_all
    ws.row_dimensions[obs_row].height = 32

    # Remaining empty rows: shrink to height 4
    for r in range(obs_row + 1, themes_section_row):
        ws.row_dimensions[r].height = 4

print("Done. Themes section preserved at row:", themes_section_row)

# Save
out = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
wb.save(out)
print(f"Saved: {out}")
