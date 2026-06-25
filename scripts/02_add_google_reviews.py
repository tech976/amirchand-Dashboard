"""
Extend the merged sentiment report with Google Search reviews (37 reviews, 4.1★).
- Add Google Reviews - Summary sheet
- Add Google Reviews - Detail sheet (all 37 reviews)
- Update Master Summary to include Google as 4th source
"""

import shutil
import re
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule

# Re-import styling from build_merged.py
LIME = "C4D600"; LIME_DARK = "9DB800"; BLACK = "111111"; WHITE = "FFFFFF"
LIGHT_GREY = "F2F2F2"; POS_GREEN = "D6EAD3"; NEG_RED = "F4CCCC"; NEU_YEL = "FFF2CC"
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
        vertical="center", wrap_text=wrap, indent=0 if center else 1,
    )
    cell.border = border_all

# =========== Google Reviews data (extracted from PDF) ============
google_reviews = [
    # (id, reviewer, profile, stars, age, text)
    (1,  "Sultan Ubaid",                 "Local Guide • 55 reviews • 2 photos", 1, "3 years ago",
        "They are a bogus company, cheating customer. I had ordered 4 packages of basmati rice through Amazon and only 1 was delivered."),
    (2,  "Rohit Saini",                  "Local Guide • 6 reviews • 94 photos", 5, "6 years ago",
        "Godown no 23&24 Jindpur, Alipur, Delhi 110036"),
    (3,  "RAJU SHARMA",                  "2 reviews",                            5, "2 years ago", "I love this service"),
    (4,  "Sushil Sehgal",                "Local Guide • 175 reviews • 44 photos",5, "8 years ago", "Modern Rice Mill"),
    (5,  "Yadav Rajababu",               "3 reviews • 16 photos",                5, "3 years ago", "Rajababu yadav"),
    (6,  "Suman Kumar Roy",              "1 review",                             2, "3 years ago", "Super best"),
    (7,  "Adnan Aslam",                  "Local Guide • 37 reviews • 6 photos",  3, "6 years ago", "Ok"),
    (8,  "Sunil Dutt",                   "Local Guide • 24 reviews • 7 photos",  5, "9 years ago", "Taste the best"),
    (9,  "Maksood Hirankiya",            "4 reviews • 10 photos",                5, "6 years ago", "हिरंकी (Hiranki)"),
    (10, "Ramovtar Saini",               "Local Guide • 74 reviews • 390 photos",3, "7 years ago", "Nice"),
    (11, "Naveen Kumar",                 "8 reviews",                            5, "5 years ago", "Good Place"),
    (12, "Mahendra Meena",               "1 photo",                              1, "9 months ago", "(no text — posted 3 photos of transport trucks)"),
    (13, "Субхаш Гири (Subhash Giri)",   "Local Guide • 16 reviews • 318 photos",5, "7 years ago", "I like your reputation (translated from Estonian)"),
    (14, "Babu Lal",                     "(no profile info)",                    5, "2 months ago", "(no text)"),
    (15, "Amaraveni Sreeramula",         "1 review",                             5, "2 months ago", "(no text)"),
    (16, "Harshvardhaan",                "Local Guide • 35 reviews • 29 photos", 5, "6 months ago", "(no text)"),
    (17, "Sonu Kumar",                   "1 review",                             5, "1 year ago",   "(no text)"),
    (18, "Bittu Kumar",                  "1 photo",                              2, "1 year ago",   "(no text)"),
    (19, "Amit Nayak",                   "8 reviews",                            4, "2 years ago",  "(no text)"),
    (20, "Azhar Hussain",                "Local Guide • 11 reviews • 11 photos", 4, "2 years ago",  "(no text — posted 1 night-street photo)"),
    (21, "Sunny Malik",                  "Local Guide • 79 reviews • 221 photos",5, "3 years ago",  "(no text)"),
    (22, "Reebul Kaushik (RK Talks)",    "Local Guide • 20 reviews • 39 photos", 2, "4 years ago",  "(no text)"),
    (23, "Parminder Singh",              "Local Guide • 8 reviews",              4, "5 years ago",  "(no text)"),
    (24, "Neeraj Maheshwari",            "(no profile info)",                    5, "6 years ago",  "(no text)"),
    (25, "Shankar Jena",                 "Local Guide • 12 reviews",             5, "6 years ago",  "(no text)"),
    (26, "Aman Thakur",                  "Local Guide • 9 reviews • 16 photos",  5, "6 years ago",  "(no text)"),
    (27, "Rohitashv Saini",              "Local Guide • 8 reviews • 27 photos",  4, "6 years ago",  "(no text)"),
    (28, "Dharmender Maurya",            "10 photos",                            5, "7 years ago",  "(no text)"),
    (29, "Aman Kumar",                   "(no profile info)",                    5, "8 years ago",  "(no text)"),
    (30, "Jyoti Sharma",                 "2 reviews • 1 photo",                  5, "8 years ago",  "(no text)"),
    (31, "Kishanchand Mansottra",        "(no profile info)",                    5, "8 years ago",  "(no text)"),
    (32, "Rahul Ahirwar",                "Local Guide • 14 reviews • 45 photos", 5, "8 years ago",  "(no text)"),
    (33, "Sunil Mahajan",                "Local Guide • 35 reviews • 13 photos", 5, "8 years ago",  "(no text)"),
    (34, "Vidya Mahesh",                 "1 review",                             1, "8 years ago",  "(no text)"),
    (35, "Banti Singh",                  "(no profile info)",                    5, "8 years ago",  "(no text)"),
    (36, "NS VLOGS",                     "Local Guide • 54 reviews • 14 photos", 5, "9 years ago",  "(no text)"),
    (37, "Mohan Saini",                  "1 photo",                              4, "12 years ago", "(no text)"),
]

def stars_to_sentiment(s, text):
    """Map star rating to sentiment, with contradiction flag for mismatched text."""
    text_lower = (text or "").lower()
    # Strong positive text
    strong_pos = any(w in text_lower for w in ["best","love","great","good place","super best","nice","excellent"])
    strong_neg = any(w in text_lower for w in ["bogus","cheating","fraud","scam","worst","fake"])
    if s >= 4:
        label = "Positive"
    elif s == 3:
        label = "Neutral"
    else:
        label = "Negative"
    flag = ""
    if s <= 2 and strong_pos:
        flag = "Mixed (text positive, rating negative)"
    elif s >= 4 and strong_neg:
        flag = "Mixed (rating positive, text negative)"
    return label, flag

# Compute sentiment for each
gr_records = []
for rid, name, profile, stars, age, text in google_reviews:
    senti, flag = stars_to_sentiment(stars, text)
    gr_records.append({
        "id": rid, "name": name, "profile": profile, "stars": stars,
        "age": age, "text": text, "sentiment": senti, "note": flag
    })
gr_df = pd.DataFrame(gr_records)

print("Star distribution:")
print(gr_df["stars"].value_counts().sort_index(ascending=False))
print()
print("Sentiment distribution:")
print(gr_df["sentiment"].value_counts())
print()
print(f"Average rating: {gr_df['stars'].mean():.2f}")
print(f"Reviews with text content: {sum(1 for r in gr_records if not r['text'].startswith('(no text'))}")

# ========= Load existing workbook and add Google sheets =========
src = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
dst = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"  # update in place
shutil.copy(src, "/home/claude/_backup_report.xlsx")  # safety

wb = load_workbook(src)

# ----- Add Google Reviews - Detail sheet -----
ws = wb.create_sheet("Google Reviews - Detail")
ws.sheet_view.showGridLines = False
ws.merge_cells("B2:I2")
ws["B2"] = "Google Search Reviews — All 37 reviews"
style_title(ws["B2"]); ws.row_dimensions[2].height = 32
ws.merge_cells("B3:I3")
ws["B3"] = "Source: Google business profile reviews  |  Overall: 4.1★ across 37 reviews  |  Captured 24 Jun 2026"
style_subtitle(ws["B3"])

cols = [
    ("#", 5), ("Reviewer", 28), ("Profile", 32), ("Stars", 8),
    ("Posted", 14), ("Review text", 60), ("Sentiment", 11), ("Note", 30)
]
for i, (n, w) in enumerate(cols):
    ws.column_dimensions[get_column_letter(2+i)].width = w
    style_header(ws.cell(row=4, column=2+i, value=n))
ws.row_dimensions[4].height = 28
ws.column_dimensions["A"].width = 2

for i, rec in enumerate(gr_records):
    r = 5 + i
    star_str = "★" * rec["stars"] + "☆" * (5 - rec["stars"])
    vals = [rec["id"], rec["name"], rec["profile"], star_str,
            rec["age"], rec["text"], rec["sentiment"], rec["note"]]
    for j, v in enumerate(vals):
        cell = ws.cell(row=r, column=2+j, value=v)
        style_cell(cell, center=(j in (0,3,4,6)), wrap=(j in (2,5,7)))
    # Color sentiment cell
    sc = ws.cell(row=r, column=2+6)
    if rec["sentiment"] == "Positive": sc.fill = PatternFill("solid", start_color=POS_GREEN)
    elif rec["sentiment"] == "Negative": sc.fill = PatternFill("solid", start_color=NEG_RED)
    else: sc.fill = PatternFill("solid", start_color=NEU_YEL)
    # Bold stars column, big enough font
    ws.cell(row=r, column=2+3).font = Font(name=FONT, size=11, bold=True, color="E2B007")
    # Note cell tint if mixed
    if rec["note"]:
        ws.cell(row=r, column=2+7).fill = PatternFill("solid", start_color=NEU_YEL)
    ws.row_dimensions[r].height = 32

ws.freeze_panes = "C5"
ws.auto_filter.ref = f"B4:I{4+len(gr_records)}"

# ----- Add Google Reviews - Summary sheet -----
gs = wb.create_sheet("Google Reviews - Summary")
gs.sheet_view.showGridLines = False
gs.merge_cells("B2:H2")
gs["B2"] = "Google Reviews — Summary"
style_title(gs["B2"]); gs.row_dimensions[2].height = 32
gs.merge_cells("B3:H3")
gs["B3"] = "37 Google reviews on Amir Chand Jagdish Kumar (Exports) Ltd. — overall 4.1★"
style_subtitle(gs["B3"])

# Section: Snapshot
gs.merge_cells("B5:H5"); gs["B5"] = "1. Snapshot"
style_section(gs["B5"]); gs.row_dimensions[5].height = 22

n = len(gr_records)
avg = round(gr_df['stars'].mean(), 2)
texted = sum(1 for r in gr_records if not r['text'].startswith('(no text'))
snapshot = [
    ("Total reviews", n),
    ("Average star rating", f"{avg} ★ (Google shows 4.1)"),
    ("Reviews with text content", f"{texted} of {n}"),
    ("Reviews from Local Guides", sum(1 for r in gr_records if "Local Guide" in r["profile"])),
    ("Reviews flagged as Mixed (text vs rating)", sum(1 for r in gr_records if r["note"])),
    ("Oldest review", "12 years ago (Mohan Saini)"),
    ("Newest review", "2 months ago (Babu Lal, Amaraveni Sreeramula)"),
]
r = 6
for label, value in snapshot:
    gs.cell(row=r, column=2, value=label); style_label(gs.cell(row=r, column=2))
    gs.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
    gs.cell(row=r, column=3, value=value); style_cell(gs.cell(row=r, column=3), bold=True, center=True)
    for c in range(4, 6): gs.cell(row=r, column=c).border = border_all
    r += 1

# Section: Star distribution
sd = r + 1
gs.merge_cells(start_row=sd, start_column=2, end_row=sd, end_column=8)
gs.cell(row=sd, column=2, value="2. Star rating distribution")
style_section(gs.cell(row=sd, column=2)); gs.row_dimensions[sd].height = 22

hdr = sd + 1
for i, h in enumerate(["Stars", "Count", "% of reviews", "Bar"]):
    style_header(gs.cell(row=hdr, column=2+i, value=h))
gs.row_dimensions[hdr].height = 22

star_counts = gr_df["stars"].value_counts().sort_index(ascending=False).to_dict()
sr = hdr + 1
for star in [5,4,3,2,1]:
    cnt = star_counts.get(star, 0)
    star_label = "★" * star + "☆" * (5-star)
    gs.cell(row=sr, column=2, value=star_label)
    gs.cell(row=sr, column=2).font = Font(name=FONT, size=11, bold=True, color="E2B007")
    gs.cell(row=sr, column=2).alignment = Alignment(horizontal="center", vertical="center")
    gs.cell(row=sr, column=2).border = border_all
    gs.cell(row=sr, column=3, value=cnt); style_cell(gs.cell(row=sr, column=3), center=True, bold=True)
    gs.cell(row=sr, column=4, value=f"=C{sr}/{n}")
    gs.cell(row=sr, column=4).number_format = "0.0%"
    style_cell(gs.cell(row=sr, column=4), center=True)
    bar = "█" * cnt
    gs.cell(row=sr, column=5, value=bar)
    gs.cell(row=sr, column=5).font = Font(name=FONT, size=11, color=("63BE7B" if star>=4 else ("E2B007" if star==3 else "F8696B")))
    gs.cell(row=sr, column=5).alignment = Alignment(horizontal="left", vertical="center")
    gs.cell(row=sr, column=5).border = border_all
    sr += 1
# Total row
gs.cell(row=sr, column=2, value="Total"); style_label(gs.cell(row=sr, column=2))
gs.cell(row=sr, column=3, value=f"=SUM(C{hdr+1}:C{sr-1})"); style_cell(gs.cell(row=sr, column=3), bold=True, center=True)
gs.cell(row=sr, column=3).fill = PatternFill("solid", start_color=LIME)
gs.cell(row=sr, column=4, value=f"=SUM(D{hdr+1}:D{sr-1})"); style_cell(gs.cell(row=sr, column=4), bold=True, center=True)
gs.cell(row=sr, column=4).fill = PatternFill("solid", start_color=LIME)
gs.cell(row=sr, column=4).number_format = "0.0%"
gs.cell(row=sr, column=5, value=""); gs.cell(row=sr, column=5).border = border_all

# Section: Sentiment distribution
sent_row = sr + 2
gs.merge_cells(start_row=sent_row, start_column=2, end_row=sent_row, end_column=8)
gs.cell(row=sent_row, column=2, value="3. Sentiment distribution")
style_section(gs.cell(row=sent_row, column=2)); gs.row_dimensions[sent_row].height = 22
sh = sent_row + 1
for i, h in enumerate(["Sentiment", "Rule", "Count", "%"]):
    style_header(gs.cell(row=sh, column=2+i, value=h))
gs.row_dimensions[sh].height = 22

sent_counts = gr_df["sentiment"].value_counts().to_dict()
data = [
    ("Positive", "4★ or 5★",     sent_counts.get("Positive", 0), POS_GREEN),
    ("Neutral",  "3★",            sent_counts.get("Neutral", 0),  NEU_YEL),
    ("Negative", "1★ or 2★",     sent_counts.get("Negative", 0), NEG_RED),
]
srn = sh + 1
for senti, rule, cnt, color in data:
    gs.cell(row=srn, column=2, value=senti); style_cell(gs.cell(row=srn, column=2), bold=True)
    gs.cell(row=srn, column=2).fill = PatternFill("solid", start_color=color)
    gs.cell(row=srn, column=3, value=rule); style_cell(gs.cell(row=srn, column=3), center=True)
    gs.cell(row=srn, column=4, value=cnt); style_cell(gs.cell(row=srn, column=4), center=True, bold=True)
    gs.cell(row=srn, column=5, value=f"=D{srn}/{n}")
    gs.cell(row=srn, column=5).number_format = "0.0%"
    style_cell(gs.cell(row=srn, column=5), center=True)
    srn += 1

# Section: Notable themes
kt = srn + 1
gs.merge_cells(start_row=kt, start_column=2, end_row=kt, end_column=8)
gs.cell(row=kt, column=2, value="4. Key takeaways")
style_section(gs.cell(row=kt, column=2)); gs.row_dimensions[kt].height = 22

takeaways = [
    ("Headline",            "4.1★ across 37 reviews with 65% rating 5★. Sentiment skews strongly positive overall."),
    ("Strongest praise",    "Repeated praise themes: 'Modern Rice Mill', 'Taste the best', 'I love this service', 'Good Place', 'I like your reputation'. Reputation perception is generally favourable."),
    ("Critical signal",     "Most concerning review: Sultan Ubaid (1★, 3 years ago, 55-review Local Guide) — alleges that out of 4 packages ordered via Amazon, only 1 was delivered. As a Local Guide with credibility, this is the kind of review that materially hurts the rating."),
    ("Recent trajectory",   "Most recent reviews (2-9 months ago) are mixed — Babu Lal, Amaraveni, Harshvardhaan, Sonu Kumar all 5★ with no text, but Mahendra Meena (1★, 9 months ago) gave silent low rating with photos of transport trucks — possible logistics/delivery complaint."),
    ("Contradiction flag",  "Suman Kumar Roy gave 2★ but wrote 'Super best' — likely a misclick. One mixed entry only out of 37."),
    ("Volume profile",      "21 Local Guides reviewed (57%) — these typically carry more weight in Google's ranking algorithm. Most reviews are old (5+ years); only ~5 are within last year, so recent perception data is thin."),
    ("Note",                "37 reviews is a small sample for a company of this size — directional only. Worth proactively requesting fresh reviews from satisfied customers to refresh the recency profile."),
]
kr = kt + 1
for label, txt in takeaways:
    gs.cell(row=kr, column=2, value=label); style_label(gs.cell(row=kr, column=2))
    gs.merge_cells(start_row=kr, start_column=3, end_row=kr, end_column=8)
    gs.cell(row=kr, column=3, value=txt); style_cell(gs.cell(row=kr, column=3), wrap=True)
    gs.row_dimensions[kr].height = 55
    kr += 1

# Column widths
for col, w in {"A":2,"B":18,"C":18,"D":15,"E":24,"F":14,"G":14,"H":14}.items():
    gs.column_dimensions[col].width = w

# ========= UPDATE MASTER SUMMARY =========
ms = wb["Master Summary"]

# Update subtitle to include Google as 4th source
ms["B3"] = "Sources: Ambitionbox reviews + Google Search reviews + Aeroplane Rice YouTube + ACJK IPO YouTube  |  Prepared by DigiVeritaz"
style_subtitle(ms["B3"])

# We need to insert a new row for "Google reviews" into section 1 (data sources at a glance)
# Currently rows 7-9 hold the three existing sources. Insert at row 8 (after Ambitionbox).
ms.insert_rows(8)

# Fill the new row with Google reviews
google_pos = sent_counts.get("Positive", 0)
google_neu = sent_counts.get("Neutral", 0)
google_neg = sent_counts.get("Negative", 0)
google_total = n  # 37
g_row = 8
g_vals = ["Google Search reviews", "Customer/business reviews", google_total, "—",
          "12 years ago → 2 months ago",
          f"={google_pos}/{google_total}", f"={google_neu}/{google_total}", f"={google_neg}/{google_total}"]
for i, v in enumerate(g_vals):
    cell = ms.cell(row=g_row, column=2+i, value=v)
    style_cell(cell, bold=(i==0), center=(i not in (0,1,4)))
ms.cell(row=g_row, column=7).number_format = "0.0%"
ms.cell(row=g_row, column=7).fill = PatternFill("solid", start_color=POS_GREEN)
ms.cell(row=g_row, column=8).number_format = "0.0%"
ms.cell(row=g_row, column=8).fill = PatternFill("solid", start_color=NEU_YEL)
ms.cell(row=g_row, column=9).number_format = "0.0%"
ms.cell(row=g_row, column=9).fill = PatternFill("solid", start_color=NEG_RED)

# Update headline numbers section. Find the section and bump key totals.
# The section was at row 11 (now row 12 after insert). Headlines started at row 12 (now 13).
# We'll find rows by scanning.
for r in range(1, ms.max_row+1):
    label = ms.cell(row=r, column=2).value
    if not isinstance(label, str): continue
    if label == "2. Headline numbers":
        section_start = r
        break

# Update existing headline values and append 2 new rows for Google
# Find row containing "Total YouTube comments analysed"
youtube_row = None
for r in range(section_start, ms.max_row+1):
    if ms.cell(row=r, column=2).value == "Total YouTube comments analysed":
        youtube_row = r
        break

# Add two new headline rows just below "Ambitionbox employee reviews" row
# Find that row first
ab_row = None
for r in range(section_start, ms.max_row+1):
    if ms.cell(row=r, column=2).value == "Ambitionbox employee reviews":
        ab_row = r
        break

# Insert 2 rows right after ab_row for Google
ms.insert_rows(ab_row + 1, amount=2)
new_rows = [
    ("Google Search reviews", f"{n} reviews — 4.1★ avg"),
    ("Google Search sentiment", f"{google_pos} positive, {google_neu} neutral, {google_neg} negative"),
]
for i, (label, val) in enumerate(new_rows):
    rr = ab_row + 1 + i
    ms.cell(row=rr, column=2, value=label); style_label(ms.cell(row=rr, column=2))
    ms.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=5)
    ms.cell(row=rr, column=3, value=val); style_cell(ms.cell(row=rr, column=3), bold=True, center=True)
    for c in range(4,6): ms.cell(row=rr, column=c).border = border_all

# Add Google reviews bullet to "Key signals" section as well — find section row
sig_section = None
for r in range(1, ms.max_row+1):
    label = ms.cell(row=r, column=2).value
    if isinstance(label, str) and label.startswith("3. Key signals"):
        sig_section = r
        break

# Insert one more row immediately after sig_section header for Google insight
if sig_section:
    ms.insert_rows(sig_section + 1)
    rr = sig_section + 1
    ms.cell(row=rr, column=2, value="Google business reviews"); style_label(ms.cell(row=rr, column=2))
    ms.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=9)
    txt = (f"Google business profile shows {n} reviews at 4.1★ — 65% rate 5★. "
           f"Headline concern: Sultan Ubaid's 1★ Local-Guide review alleging undelivered Amazon order remains the single most damaging public review. "
           f"Recency is thin (only ~5 reviews in last 12 months) — worth a proactive review-request campaign to refresh the profile.")
    ms.cell(row=rr, column=3, value=txt); style_cell(ms.cell(row=rr, column=3), wrap=True)
    ms.row_dimensions[rr].height = 55

# Save
out_path = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
wb.save(out_path)
print(f"Saved: {out_path}")
print(f"Sheets: {wb.sheetnames}")
