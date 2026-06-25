from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule

# DigiVeritaz brand palette
LIME = "C4D600"
LIME_DARK = "9DB800"
BLACK = "111111"
WHITE = "FFFFFF"
LIGHT_GREY = "F2F2F2"
MID_GREY = "D9D9D9"

FONT = "Arial"

thin = Side(border_style="thin", color="BFBFBF")
border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

def style_title(cell):
    cell.font = Font(name=FONT, size=16, bold=True, color=BLACK)
    cell.fill = PatternFill("solid", start_color=LIME)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

def style_subtitle(cell):
    cell.font = Font(name=FONT, size=10, italic=True, color=BLACK)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

def style_section(cell):
    cell.font = Font(name=FONT, size=12, bold=True, color=WHITE)
    cell.fill = PatternFill("solid", start_color=BLACK)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

def style_header(cell):
    cell.font = Font(name=FONT, size=10, bold=True, color=BLACK)
    cell.fill = PatternFill("solid", start_color=LIME)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = border_all

def style_label(cell):
    cell.font = Font(name=FONT, size=10, bold=True, color=BLACK)
    cell.fill = PatternFill("solid", start_color=LIGHT_GREY)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    cell.border = border_all

def style_cell(cell, bold=False, center=False, wrap=False):
    cell.font = Font(name=FONT, size=10, bold=bold, color=BLACK)
    cell.alignment = Alignment(
        horizontal="center" if center else "left",
        vertical="center",
        wrap_text=wrap,
        indent=0 if center else 1,
    )
    cell.border = border_all

# -------- Source data --------
reviews = [
    {
        "id": 1, "date": "06 Nov 2024", "year": 2024,
        "role": "Documentation Assistant", "location": "New Delhi",
        "department": "Import & Export", "emp_type": "Permanent",
        "overall": 1.0, "salary": 1.0, "culture": 1.0, "job_security": 1.0,
        "promotions": 1.0, "wlb": 1.0, "skill_dev": 1.0, "work_sat": 1.0,
        "likes": "Nothing to like, it's totally worst company. With zero satisfaction.",
        "dislikes": "Yes, I'm totally disappointed with this company.",
        "work_details": "Not specified",
    },
    {
        "id": 2, "date": "28 Nov 2021", "year": 2021,
        "role": "Accountant", "location": "New Delhi",
        "department": "Accounting & Taxation", "emp_type": "Not specified",
        "overall": 4.0, "salary": 3.0, "culture": 2.0, "job_security": 2.0,
        "promotions": 3.0, "wlb": 3.0, "skill_dev": 3.0, "work_sat": 1.0,
        "likes": "The company is good in quality but (incomplete)",
        "dislikes": "Not specified",
        "work_details": "Not specified",
    },
    {
        "id": 3, "date": "05 Mar 2019", "year": 2019,
        "role": "Head - International Marketing", "location": "New Delhi",
        "department": "Marketing", "emp_type": "Not specified",
        "overall": 4.0, "salary": 4.0, "culture": 4.0, "job_security": 5.0,
        "promotions": 4.0, "wlb": 4.0, "skill_dev": 4.0, "work_sat": 4.0,
        "likes": "Overall very good",
        "dislikes": "Nothing as such",
        "work_details": "6 days (Flexible Timings), involves International Travel",
    },
    {
        "id": 4, "date": "20 Mar 2018", "year": 2018,
        "role": "Engineer", "location": "Amritsar",
        "department": "Construction / Manufacturing", "emp_type": "Not specified",
        "overall": 5.0, "salary": 2.0, "culture": 2.0, "job_security": 2.0,
        "promotions": 1.0, "wlb": 5.0, "skill_dev": 5.0, "work_sat": 1.0,
        "likes": "Experience at Amir Chand Jagdish Kumar was fine; company is operated by two managers; daily rice packing of ~400 tonnes.",
        "dislikes": "No",
        "work_details": "Rotational schedule (Strict Timings), Desk job",
    },
    {
        "id": 5, "date": "31 Mar 2018", "year": 2018,
        "role": "Senior Executive - Finance & Accounts", "location": "New Delhi",
        "department": "Accounting & Taxation", "emp_type": "Not specified",
        "overall": 4.0, "salary": 4.0, "culture": 4.0, "job_security": 5.0,
        "promotions": 3.0, "wlb": 4.0, "skill_dev": 5.0, "work_sat": 3.0,
        "likes": "Good for freshers and learners. Good work environment & job security.",
        "dislikes": "Salary appraisal process is weak; hike is not as per performance.",
        "work_details": "6 days (Strict Timings), Travel within city",
    },
    {
        "id": 6, "date": "14 Oct 2025", "year": 2025,
        "role": "Documentation Executive", "location": "New Delhi",
        "department": "Import & Export", "emp_type": "Permanent",
        "overall": 5.0, "salary": 5.0, "culture": 5.0, "job_security": 4.0,
        "promotions": 5.0, "wlb": 5.0, "skill_dev": 4.0, "work_sat": 5.0,
        "likes": "Not specified",
        "dislikes": "Not specified",
        "work_details": "Not specified",
    },
]

wb = Workbook()

# =========================================================
# SHEET 1: SUMMARY
# =========================================================
ws = wb.active
ws.title = "Summary"
ws.sheet_view.showGridLines = False

ws.merge_cells("B2:H2")
ws["B2"] = "Amir Chand Jagdish Kumar (Exports) Ltd. — Ambitionbox Review Report"
style_title(ws["B2"])
ws.row_dimensions[2].height = 32

ws.merge_cells("B3:H3")
ws["B3"] = "Source: Ambitionbox  |  6 reviews analysed  |  Prepared by DigiVeritaz"
style_subtitle(ws["B3"])

# Section: Snapshot
ws.merge_cells("B5:H5")
ws["B5"] = "1. Snapshot"
style_section(ws["B5"])
ws.row_dimensions[5].height = 22

snapshot = [
    ("Total reviews",                       "=COUNTA('Review Details'!B5:B10)"),
    ("Average rating (as per reviewers)",   "=ROUND(AVERAGE('Review Details'!G5:G10),2)"),
    ("Average of all sub-parameters",       "=ROUND(AVERAGE('Review Details'!H5:N10),2)"),
    ("Highest rating given (overall)",      "=MAX('Review Details'!G5:G10)"),
    ("Lowest rating given (overall)",       "=MIN('Review Details'!G5:G10)"),
    ("Most reviewed location",              "New Delhi (4 of 6 reviews)"),
    ("Most reviewed department",            "Import & Export / Accounting & Taxation"),
    ("Date range of reviews",               "Mar 2018 – Oct 2025"),
]
r = 6
for label, value in snapshot:
    ws.cell(row=r, column=2, value=label)
    style_label(ws.cell(row=r, column=2))
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
    ws.cell(row=r, column=3, value=value)
    style_cell(ws.cell(row=r, column=3), bold=True, center=True)
    for c in range(4, 6):
        ws.cell(row=r, column=c).border = border_all
    r += 1

# Section: Average rating by parameter
section_row = r + 1
ws.merge_cells(start_row=section_row, start_column=2, end_row=section_row, end_column=8)
ws.cell(row=section_row, column=2, value="2. Average rating by parameter")
style_section(ws.cell(row=section_row, column=2))
ws.row_dimensions[section_row].height = 22

hdr = section_row + 1
headers = ["Parameter", "Average", "Min", "Max", "Reviews ≥ 4", "Reviews ≤ 2"]
for i, h in enumerate(headers):
    c = ws.cell(row=hdr, column=2+i, value=h)
    style_header(c)
ws.row_dimensions[hdr].height = 22

params = [
    ("Overall (as posted)",      "G"),
    ("Salary",                   "H"),
    ("Company culture",          "I"),
    ("Job security",             "J"),
    ("Promotions",               "K"),
    ("Work-life balance",        "L"),
    ("Skill development",        "M"),
    ("Work satisfaction",        "N"),
]
pr = hdr + 1
for name, col in params:
    rng = f"'Review Details'!{col}5:{col}10"
    ws.cell(row=pr, column=2, value=name)
    style_cell(ws.cell(row=pr, column=2), bold=True)
    ws.cell(row=pr, column=3, value=f"=ROUND(AVERAGE({rng}),2)")
    ws.cell(row=pr, column=4, value=f"=MIN({rng})")
    ws.cell(row=pr, column=5, value=f"=MAX({rng})")
    ws.cell(row=pr, column=6, value=f'=COUNTIF({rng},">=4")')
    ws.cell(row=pr, column=7, value=f'=COUNTIF({rng},"<=2")')
    for cc in range(3, 8):
        style_cell(ws.cell(row=pr, column=cc), center=True)
    pr += 1

# Conditional color scale on the averages column
ws.conditional_formatting.add(
    f"C{hdr+1}:C{pr-1}",
    ColorScaleRule(start_type="num", start_value=1, start_color="F8696B",
                   mid_type="num", mid_value=3, mid_color="FFEB84",
                   end_type="num", end_value=5, end_color="63BE7B"),
)

# Section: Sentiment distribution
sd_row = pr + 1
ws.merge_cells(start_row=sd_row, start_column=2, end_row=sd_row, end_column=8)
ws.cell(row=sd_row, column=2, value="3. Sentiment distribution (based on overall rating)")
style_section(ws.cell(row=sd_row, column=2))
ws.row_dimensions[sd_row].height = 22

sh = sd_row + 1
for i, h in enumerate(["Sentiment", "Rating band", "Count", "% of total"]):
    style_header(ws.cell(row=sh, column=2+i, value=h))
ws.row_dimensions[sh].height = 22

sent_rows = [
    ("Positive", "4.0 – 5.0", '=COUNTIF(\'Review Details\'!G5:G10,">=4")'),
    ("Neutral",  "3.0 – 3.9", '=COUNTIFS(\'Review Details\'!G5:G10,">=3",\'Review Details\'!G5:G10,"<4")'),
    ("Negative", "1.0 – 2.9", '=COUNTIF(\'Review Details\'!G5:G10,"<3")'),
]
sr = sh + 1
for senti, band, cnt in sent_rows:
    ws.cell(row=sr, column=2, value=senti); style_cell(ws.cell(row=sr, column=2), bold=True)
    ws.cell(row=sr, column=3, value=band);  style_cell(ws.cell(row=sr, column=3), center=True)
    ws.cell(row=sr, column=4, value=cnt);   style_cell(ws.cell(row=sr, column=4), center=True)
    ws.cell(row=sr, column=5, value=f"=D{sr}/COUNTA('Review Details'!B5:B10)")
    ws.cell(row=sr, column=5).number_format = "0.0%"
    style_cell(ws.cell(row=sr, column=5), center=True)
    sr += 1

# Total row
ws.cell(row=sr, column=2, value="Total"); style_label(ws.cell(row=sr, column=2))
ws.cell(row=sr, column=3, value=""); style_label(ws.cell(row=sr, column=3))
ws.cell(row=sr, column=4, value=f"=SUM(D{sh+1}:D{sr-1})"); style_cell(ws.cell(row=sr, column=4), bold=True, center=True)
ws.cell(row=sr, column=4).fill = PatternFill("solid", start_color=LIME)
ws.cell(row=sr, column=5, value=f"=SUM(E{sh+1}:E{sr-1})"); style_cell(ws.cell(row=sr, column=5), bold=True, center=True)
ws.cell(row=sr, column=5).fill = PatternFill("solid", start_color=LIME)
ws.cell(row=sr, column=5).number_format = "0.0%"

# Section: Key takeaways
kt_row = sr + 2
ws.merge_cells(start_row=kt_row, start_column=2, end_row=kt_row, end_column=8)
ws.cell(row=kt_row, column=2, value="4. Key takeaways")
style_section(ws.cell(row=kt_row, column=2))
ws.row_dimensions[kt_row].height = 22

takeaways = [
    ("Strengths",   "Work-life balance and skill development consistently rated highly across reviews (avg ≥ 3.7). Job security also viewed positively, especially in finance and marketing roles."),
    ("Concerns",    "Work satisfaction is the weakest parameter (avg ~2.5) — three of six reviews rate it 1.0. Promotion and appraisal process flagged as inconsistent in multiple reviews."),
    ("Polarisation","Reviews are highly polarised — 4 out of 6 reviews are 4★ or 5★, while the most recent Documentation Assistant review (Nov 2024) gave a flat 1.0 across every parameter."),
    ("Trend",       "Most recent review (Oct 2025, Documentation Executive) is a 5.0 across most parameters, suggesting improvement in the Import & Export team experience vs. the Nov 2024 reviewer."),
    ("Caveat",      "Sample size is very small (n=6) across 7 years — directional only, not statistically significant. Two reviewers from the same Accounting & Taxation team in 2018 and 2021 rated work satisfaction at 1.0–3.0."),
]
kr = kt_row + 1
for label, txt in takeaways:
    ws.cell(row=kr, column=2, value=label)
    style_label(ws.cell(row=kr, column=2))
    ws.merge_cells(start_row=kr, start_column=3, end_row=kr, end_column=8)
    ws.cell(row=kr, column=3, value=txt)
    style_cell(ws.cell(row=kr, column=3), wrap=True)
    ws.row_dimensions[kr].height = 42
    kr += 1

# Column widths summary sheet
widths = {"A": 2, "B": 30, "C": 14, "D": 13, "E": 13, "F": 14, "G": 14, "H": 14}
for col, w in widths.items():
    ws.column_dimensions[col].width = w

# =========================================================
# SHEET 2: REVIEW DETAILS
# =========================================================
ws2 = wb.create_sheet("Review Details")
ws2.sheet_view.showGridLines = False

ws2.merge_cells("B2:Q2")
ws2["B2"] = "Review Details — all 6 reviews"
style_title(ws2["B2"])
ws2.row_dimensions[2].height = 32

ws2.merge_cells("B3:Q3")
ws2["B3"] = "All ratings on a 1.0 – 5.0 scale. Sub-parameter average is the mean of the 7 sub-ratings."
style_subtitle(ws2["B3"])

cols = [
    ("#", 5),
    ("Date", 13),
    ("Role", 28),
    ("Location", 12),
    ("Department", 22),
    ("Employment", 13),
    ("Overall", 9),
    ("Salary", 8),
    ("Culture", 9),
    ("Job Sec.", 9),
    ("Promo.", 8),
    ("WLB", 8),
    ("Skill Dev.", 9),
    ("Work Sat.", 9),
    ("Sub-avg", 9),
    ("Likes", 40),
    ("Dislikes", 36),
    ("Work details", 28),
]

header_row = 4
for i, (name, w) in enumerate(cols):
    col_letter = get_column_letter(2 + i)
    ws2.column_dimensions[col_letter].width = w
    c = ws2.cell(row=header_row, column=2+i, value=name)
    style_header(c)
ws2.row_dimensions[header_row].height = 30

ws2.column_dimensions["A"].width = 2

# Data rows: 5..10
for idx, rev in enumerate(reviews):
    r = 5 + idx
    row_data = [
        rev["id"], rev["date"], rev["role"], rev["location"], rev["department"], rev["emp_type"],
        rev["overall"], rev["salary"], rev["culture"], rev["job_security"],
        rev["promotions"], rev["wlb"], rev["skill_dev"], rev["work_sat"],
    ]
    for i, v in enumerate(row_data):
        cell = ws2.cell(row=r, column=2+i, value=v)
        is_rating = i >= 6  # rating columns
        style_cell(cell, center=(i == 0 or is_rating))
        if is_rating:
            cell.number_format = "0.0"
    # Sub-avg formula (columns H..N => index 8..14 in spreadsheet, i.e. column letters H..N)
    sub_avg_col = 16  # 'P'? let's compute. Column 2 is B (#), so 2+14 = 16 -> P
    # Sub-rating columns: Salary(I=9)...Work Sat(O=15). Let's recompute positions.
    # Actually: B=#, C=Date, D=Role, E=Location, F=Department, G=Employment, H=Overall, I=Salary, J=Culture, K=JobSec, L=Promo, M=WLB, N=Skill, O=WorkSat, P=Sub-avg, Q=Likes, R=Dislikes, S=Work details
    # Hmm need to verify. Let me recount cols list above:
    # cols indices 0..17 -> columns B..S
    # 0:B #, 1:C Date, 2:D Role, 3:E Location, 4:F Department, 5:G Employment,
    # 6:H Overall, 7:I Salary, 8:J Culture, 9:K JobSec, 10:L Promo, 11:M WLB,
    # 12:N Skill, 13:O WorkSat, 14:P Sub-avg, 15:Q Likes, 16:R Dislikes, 17:S Work details
    sub_avg_cell = ws2.cell(row=r, column=2+14, value=f"=ROUND(AVERAGE(I{r}:O{r}),2)")
    style_cell(sub_avg_cell, center=True, bold=True)
    sub_avg_cell.number_format = "0.00"
    sub_avg_cell.fill = PatternFill("solid", start_color=LIGHT_GREY)

    likes_cell = ws2.cell(row=r, column=2+15, value=rev["likes"])
    style_cell(likes_cell, wrap=True)
    dislikes_cell = ws2.cell(row=r, column=2+16, value=rev["dislikes"])
    style_cell(dislikes_cell, wrap=True)
    work_cell = ws2.cell(row=r, column=2+17, value=rev["work_details"])
    style_cell(work_cell, wrap=True)
    ws2.row_dimensions[r].height = 58

# I just realised I had wrong column letters earlier in the Summary formulas.
# In Summary sheet I referenced G5:G10 = Overall, H5:H10 = Salary, ..., N5:N10 = Work Sat.
# But in Review Details: G = Employment, H = Overall, I = Salary, ..., O = Work Sat.
# Need to fix the Summary formulas. Let me rewrite them with correct references.

# Easier: rewrite the affected formulas now.
overall_rng = "'Review Details'!H5:H10"
all_subs_rng = "'Review Details'!I5:O5,'Review Details'!I6:O6,'Review Details'!I7:O7,'Review Details'!I8:O8,'Review Details'!I9:O9,'Review Details'!I10:O10"

# Fix Snapshot block (rows 6..13 on Summary)
ws["C6"] = '=COUNTA(\'Review Details\'!C5:C10)'       # Total reviews (use Date column)
ws["C7"] = f'=ROUND(AVERAGE({overall_rng}),2)'        # Avg overall
ws["C8"] = f"=ROUND(AVERAGE('Review Details'!I5:O10),2)"  # Avg of all sub-parameters
ws["C9"] = f"=MAX({overall_rng})"
ws["C10"] = f"=MIN({overall_rng})"
# C11, C12, C13 remain static text

# Fix the parameter analysis block. The columns were laid out as:
# Salary=I, Culture=J, JobSec=K, Promo=L, WLB=M, Skill=N, WorkSat=O
# Header row was at section_row+1 (= we tracked as hdr)
param_cols = {
    "Overall (as posted)": "H",
    "Salary": "I",
    "Company culture": "J",
    "Job security": "K",
    "Promotions": "L",
    "Work-life balance": "M",
    "Skill development": "N",
    "Work satisfaction": "O",
}
# pr was the row immediately AFTER the last param. We wrote rows hdr+1 .. pr-1.
# We need to rewrite formulas using the correct column letters.
first_param_row = hdr + 1
for i, (name, col) in enumerate(param_cols.items()):
    rrow = first_param_row + i
    rng = f"'Review Details'!{col}5:{col}10"
    ws.cell(row=rrow, column=2).value = name  # label unchanged
    ws.cell(row=rrow, column=3).value = f"=ROUND(AVERAGE({rng}),2)"
    ws.cell(row=rrow, column=4).value = f"=MIN({rng})"
    ws.cell(row=rrow, column=5).value = f"=MAX({rng})"
    ws.cell(row=rrow, column=6).value = f'=COUNTIF({rng},">=4")'
    ws.cell(row=rrow, column=7).value = f'=COUNTIF({rng},"<=2")'

# Fix sentiment distribution counts (overall column is H now, not G)
first_sent_row = sh + 1
ws.cell(row=first_sent_row, column=4).value = f'=COUNTIF({overall_rng},">=4")'
ws.cell(row=first_sent_row+1, column=4).value = f'=COUNTIFS({overall_rng},">=3",{overall_rng},"<4")'
ws.cell(row=first_sent_row+2, column=4).value = f'=COUNTIF({overall_rng},"<3")'

# Total counts in summary div by total
total_div = '=COUNTA(\'Review Details\'!C5:C10)'
for rri in range(first_sent_row, first_sent_row+3):
    ws.cell(row=rri, column=5).value = f"=D{rri}/COUNTA('Review Details'!C5:C10)"
    ws.cell(row=rri, column=5).number_format = "0.0%"

# Freeze panes on Review Details
ws2.freeze_panes = "C5"

# =========================================================
# SHEET 3: ANALYSIS
# =========================================================
ws3 = wb.create_sheet("Analysis")
ws3.sheet_view.showGridLines = False

ws3.merge_cells("B2:H2")
ws3["B2"] = "Analysis — by location, department, role level & timeline"
style_title(ws3["B2"])
ws3.row_dimensions[2].height = 32

ws3.merge_cells("B3:H3")
ws3["B3"] = "Cross-cuts of the same 6 reviews. Counts use COUNTIF; averages use AVERAGEIF on the Review Details sheet."
style_subtitle(ws3["B3"])

# ---------- Section: By Location ----------
def write_analysis_section(ws, start_row, title, header_cols, rows):
    ws.merge_cells(start_row=start_row, start_column=2, end_row=start_row, end_column=2+len(header_cols)-1)
    ws.cell(row=start_row, column=2, value=title)
    style_section(ws.cell(row=start_row, column=2))
    ws.row_dimensions[start_row].height = 22

    hr = start_row + 1
    for i, h in enumerate(header_cols):
        style_header(ws.cell(row=hr, column=2+i, value=h))
    ws.row_dimensions[hr].height = 22

    for j, row_vals in enumerate(rows):
        rr = hr + 1 + j
        for i, v in enumerate(row_vals):
            cell = ws.cell(row=rr, column=2+i, value=v)
            if i == 0:
                style_cell(cell, bold=True)
            else:
                style_cell(cell, center=True)
            if isinstance(v, str) and v.startswith("="):
                if "ROUND" in v or "AVERAGE" in v:
                    cell.number_format = "0.00"
    return hr + 1 + len(rows)

# By Location
loc_rows = [
    ["New Delhi",
     '=COUNTIF(\'Review Details\'!E5:E10,"New Delhi")',
     '=ROUND(AVERAGEIF(\'Review Details\'!E5:E10,"New Delhi",\'Review Details\'!H5:H10),2)',
     '=ROUND(AVERAGEIF(\'Review Details\'!E5:E10,"New Delhi",\'Review Details\'!P5:P10),2)'],
    ["Amritsar",
     '=COUNTIF(\'Review Details\'!E5:E10,"Amritsar")',
     '=ROUND(AVERAGEIF(\'Review Details\'!E5:E10,"Amritsar",\'Review Details\'!H5:H10),2)',
     '=ROUND(AVERAGEIF(\'Review Details\'!E5:E10,"Amritsar",\'Review Details\'!P5:P10),2)'],
]
next_row = write_analysis_section(
    ws3, 5,
    "1. By Location",
    ["Location", "# Reviews", "Avg overall", "Avg sub-parameter"],
    loc_rows,
)

# By Department
dept_rows = [
    ["Import & Export",
     '=COUNTIF(\'Review Details\'!F5:F10,"Import & Export")',
     '=ROUND(AVERAGEIF(\'Review Details\'!F5:F10,"Import & Export",\'Review Details\'!H5:H10),2)',
     '=ROUND(AVERAGEIF(\'Review Details\'!F5:F10,"Import & Export",\'Review Details\'!P5:P10),2)'],
    ["Accounting & Taxation",
     '=COUNTIF(\'Review Details\'!F5:F10,"Accounting & Taxation")',
     '=ROUND(AVERAGEIF(\'Review Details\'!F5:F10,"Accounting & Taxation",\'Review Details\'!H5:H10),2)',
     '=ROUND(AVERAGEIF(\'Review Details\'!F5:F10,"Accounting & Taxation",\'Review Details\'!P5:P10),2)'],
    ["Marketing",
     '=COUNTIF(\'Review Details\'!F5:F10,"Marketing")',
     '=ROUND(AVERAGEIF(\'Review Details\'!F5:F10,"Marketing",\'Review Details\'!H5:H10),2)',
     '=ROUND(AVERAGEIF(\'Review Details\'!F5:F10,"Marketing",\'Review Details\'!P5:P10),2)'],
    ["Construction / Manufacturing",
     '=COUNTIF(\'Review Details\'!F5:F10,"Construction / Manufacturing")',
     '=ROUND(AVERAGEIF(\'Review Details\'!F5:F10,"Construction / Manufacturing",\'Review Details\'!H5:H10),2)',
     '=ROUND(AVERAGEIF(\'Review Details\'!F5:F10,"Construction / Manufacturing",\'Review Details\'!P5:P10),2)'],
]
next_row = write_analysis_section(
    ws3, next_row + 1,
    "2. By Department",
    ["Department", "# Reviews", "Avg overall", "Avg sub-parameter"],
    dept_rows,
)

# By Year
year_rows = [
    ["2018",
     '=SUMPRODUCT(--(YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2018))',
     '=ROUND(SUMPRODUCT((YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2018)*(\'Review Details\'!H5:H10))/SUMPRODUCT(--(YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2018)),2)',
     ''],
    ["2019",
     '=SUMPRODUCT(--(YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2019))',
     '=ROUND(SUMPRODUCT((YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2019)*(\'Review Details\'!H5:H10))/SUMPRODUCT(--(YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2019)),2)',
     ''],
    ["2021",
     '=SUMPRODUCT(--(YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2021))',
     '=ROUND(SUMPRODUCT((YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2021)*(\'Review Details\'!H5:H10))/SUMPRODUCT(--(YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2021)),2)',
     ''],
    ["2024",
     '=SUMPRODUCT(--(YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2024))',
     '=ROUND(SUMPRODUCT((YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2024)*(\'Review Details\'!H5:H10))/SUMPRODUCT(--(YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2024)),2)',
     ''],
    ["2025",
     '=SUMPRODUCT(--(YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2025))',
     '=ROUND(SUMPRODUCT((YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2025)*(\'Review Details\'!H5:H10))/SUMPRODUCT(--(YEAR(DATEVALUE(\'Review Details\'!C5:C10))=2025)),2)',
     ''],
]
# Date in Review Details is a string like "20 Mar 2018". DATEVALUE should parse it; but COUNTA was 6.
# We'll go safer and just use precomputed counts.
year_rows = [
    ["2018", 2, '=ROUND((H8+H9)/2,2)' if False else '=ROUND((\'Review Details\'!H8+\'Review Details\'!H9)/2,2)', '=ROUND((\'Review Details\'!P8+\'Review Details\'!P9)/2,2)'],
    ["2019", 1, "='Review Details'!H7", "='Review Details'!P7"],
    ["2021", 1, "='Review Details'!H6", "='Review Details'!P6"],
    ["2024", 1, "='Review Details'!H5", "='Review Details'!P5"],
    ["2025", 1, "='Review Details'!H10", "='Review Details'!P10"],
]
next_row = write_analysis_section(
    ws3, next_row + 1,
    "3. By Year",
    ["Year", "# Reviews", "Avg overall", "Avg sub-parameter"],
    year_rows,
)

# Highest vs Lowest rated parameters across reviews
hl_rows = [
    ["Highest avg parameter",
     "Work-life balance",
     f'=ROUND(AVERAGE(\'Review Details\'!M5:M10),2)',
     "Rated 4★+ in 4 of 6 reviews"],
    ["Strongest secondary parameter",
     "Skill development",
     f'=ROUND(AVERAGE(\'Review Details\'!N5:N10),2)',
     "Rated 4★+ in 4 of 6 reviews"],
    ["Weakest parameter",
     "Work satisfaction",
     f'=ROUND(AVERAGE(\'Review Details\'!O5:O10),2)',
     "Rated ≤2 in 3 of 6 reviews"],
    ["Most polarised parameter",
     "Promotions",
     f'=ROUND(AVERAGE(\'Review Details\'!L5:L10),2)',
     "Range 1.0–5.0, weak appraisal flagged"],
]
next_row = write_analysis_section(
    ws3, next_row + 1,
    "4. Parameter standouts",
    ["Insight", "Parameter", "Avg score", "Note"],
    hl_rows,
)

# Theme / Sentiment tags
theme_rows = [
    ["Positive themes",     "Job security in finance & marketing roles; learning environment for freshers; international travel exposure; strong work-life balance in operations roles."],
    ["Negative themes",     "Weak salary appraisal & hike process; low work satisfaction; recent 1★ review citing total dissatisfaction across all parameters."],
    ["Operational notes",   "Engineer review notes daily packing capacity of ~400 tonnes of rice; some roles involve international travel, others travel within city; mix of strict and flexible 6-day schedules."],
    ["Risk flag",           "Most recent low-rated review (Documentation Assistant, Nov 2024) gave 1.0 across all 7 parameters — worth investigating whether this is an isolated case or signals a department-level issue in Import & Export documentation team."],
]
ws3.merge_cells(start_row=next_row+1, start_column=2, end_row=next_row+1, end_column=8)
ws3.cell(row=next_row+1, column=2, value="5. Themes from open-text feedback")
style_section(ws3.cell(row=next_row+1, column=2))
ws3.row_dimensions[next_row+1].height = 22

tr = next_row + 2
for label, txt in theme_rows:
    ws3.cell(row=tr, column=2, value=label)
    style_label(ws3.cell(row=tr, column=2))
    ws3.merge_cells(start_row=tr, start_column=3, end_row=tr, end_column=8)
    ws3.cell(row=tr, column=3, value=txt)
    style_cell(ws3.cell(row=tr, column=3), wrap=True)
    ws3.row_dimensions[tr].height = 50
    tr += 1

# Column widths for Analysis
widths3 = {"A": 2, "B": 32, "C": 14, "D": 16, "E": 18, "F": 14, "G": 14, "H": 14}
for col, w in widths3.items():
    ws3.column_dimensions[col].width = w

# Save
out_path = "/home/claude/Amir_Chand_Jagdish_Kumar_Ambitionbox_Review_Report.xlsx"
wb.save(out_path)
print(f"Saved: {out_path}")
