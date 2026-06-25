"""
1. Remove Food and Travel channel from Aeroplane Rice YouTube data
2. Rebuild the 3 YouTube Aeroplane sheets cleanly with the 8-comment dataset
3. Update Master Summary dashboard numbers and notes
"""
import shutil
import re
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Brand palette
LIME = "C4D600"; LIME_DARK = "9DB800"; BLACK = "111111"; WHITE = "FFFFFF"
LIGHT_GREY = "F2F2F2"; GREY_BORDER = "D9D9D9"
POS_GREEN = "63BE7B"; POS_GREEN_LIGHT = "D6EAD3"
NEG_RED = "F8696B"; NEG_RED_LIGHT = "F4CCCC"
NEU_AMBER = "FFC107"; NEU_AMBER_LIGHT = "FFF2CC"
FONT = "Arial"
thin = Side(border_style="thin", color=GREY_BORDER)
border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

def style_title(c, size=16):
    c.font = Font(name=FONT, size=size, bold=True, color=BLACK)
    c.fill = PatternFill("solid", start_color=LIME)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
def style_subtitle(c):
    c.font = Font(name=FONT, size=10, italic=True, color="555555")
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
def style_cell(c, bold=False, center=False, wrap=False, fill=None, font_color=BLACK):
    c.font = Font(name=FONT, size=10, bold=bold, color=font_color)
    c.alignment = Alignment(horizontal="center" if center else "left",
                            vertical="center", wrap_text=wrap, indent=0 if center else 1)
    c.border = border_all
    if fill: c.fill = PatternFill("solid", start_color=fill)

# ===== Load source data =====
fp = "/mnt/user-data/uploads/comments_aeroplane_rice_57bc60f8.xlsx"
rice_videos = pd.read_excel(fp, sheet_name='Videos')
rice_comments = pd.read_excel(fp, sheet_name='Comments')

# Filter out Food and Travel channel
clean_videos = rice_videos[rice_videos['channel_name'] != 'Food and Travel'].copy().reset_index(drop=True)
clean_comments = rice_comments[rice_comments['channel_name'] != 'Food and Travel'].copy().reset_index(drop=True)
print(f"Videos: {len(rice_videos)} → {len(clean_videos)} (removed Food and Travel)")
print(f"Comments: {len(rice_comments)} → {len(clean_comments)}")

# Format dates
clean_videos["published_date"] = pd.to_datetime(clean_videos["published_date"], errors="coerce").dt.strftime("%Y-%m-%d")
clean_comments["published_date"] = pd.to_datetime(clean_comments["published_date"], errors="coerce").dt.strftime("%Y-%m-%d")

# Apply sentiment to comments (manual classification of these 8 comments — they're nuanced)
manual_sentiment = {
    "Best rice": ("Positive", 2, "best"),
    "World best my favourite basmati 1121 nice aroma and khila khila best testy 🍚🍚 rice.. mai mere cetruss mai aur restro mai daily use leta hu.. muje bahut salo se yahi quality personally bahut hi badhiya lagi hai aur mai kbhi dusre rice 🍚 ka try bhi nhi karta bus 1121 one of the best hai😋😋👌👌": ("Positive", 8, "best, favourite, aroma, khila khila, badhiya, 😋, 👌"),
    "Where is the Address Sir...": ("Neutral", 0, "info-seeking"),
    "Very nice👍": ("Positive", 2, "nice, 👍"),
    "Thanks a lot": ("Neutral", 0, "brand's own reply"),
    "Nice rice in india": ("Positive", 1, "nice"),
    "Lootera 😂😂😂😂 retailer ka paisa duba diya": ("Negative", -3, "lootera (looter); retailer ka paisa duba diya (sank retailer's money)"),
    "Aeroplane rice is fraud… you take basmati price and send mota rice.": ("Negative", -2, "fraud, basmati price for mota (thick) rice"),
}

def classify(text):
    t = str(text).strip()
    if t in manual_sentiment:
        return manual_sentiment[t]
    return ("Neutral", 0, "")

clean_comments[["sentiment", "sent_score", "sent_keywords"]] = clean_comments["comment_text"].apply(
    lambda x: pd.Series(classify(x)))

sent_counts = clean_comments["sentiment"].value_counts().to_dict()
print(f"Clean sentiment: {sent_counts}")
print()
print("All 8 comments classified:")
for _, c in clean_comments.iterrows():
    print(f"  [{c['sentiment']:8s}] {str(c['comment_text'])[:80]}")

# ===== Open workbook =====
src = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
shutil.copy(src, "/home/claude/_backup_pre_clean.xlsx")
wb = load_workbook(src)

# ===== Delete and rebuild 3 sheets =====
target_position = wb.sheetnames.index("YouTube Aeroplane - Summary")
for sheet_name in ["YouTube Aeroplane - Summary", "YouTube Aeroplane - Videos", "YouTube Aeroplane - Comments"]:
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]

# ===== Build YouTube Aeroplane - Summary =====
ws = wb.create_sheet("YouTube Aeroplane - Summary", target_position)
ws.sheet_view.showGridLines = False
ws.merge_cells("B2:H2")
ws["B2"] = "YouTube — Aeroplane Rice brand channel"
style_title(ws["B2"]); ws.row_dimensions[2].height = 32
ws.merge_cells("B3:H3")
ws["B3"] = (f"{len(clean_comments)} brand-channel comments across {len(clean_videos)} videos  |  "
            "Generic 'How to cook basmati rice' video (Food and Travel channel, 5.2M views) excluded — "
            "those weren't brand sentiment.")
style_subtitle(ws["B3"])

# Section 1: Snapshot
ws.merge_cells("B5:H5"); ws["B5"] = "1. Snapshot"
style_section(ws["B5"]); ws.row_dimensions[5].height = 22

pos_n = sent_counts.get("Positive", 0)
neu_n = sent_counts.get("Neutral", 0)
neg_n = sent_counts.get("Negative", 0)
total_views = int(clean_videos["view_count"].sum())

snap_rows = [
    ("Brand-channel comments analysed", f"{len(clean_comments)}"),
    ("Videos analysed", f"{len(clean_videos)} (all from 'Aeroplane Rice' channel)"),
    ("Total brand-channel views", f"{total_views:,}"),
    ("Date range of comments", f"{clean_comments['published_date'].min()} → {clean_comments['published_date'].max()}"),
    ("Positive", f"{pos_n} of {len(clean_comments)} ({pos_n/len(clean_comments)*100:.0f}%)"),
    ("Neutral", f"{neu_n} of {len(clean_comments)} ({neu_n/len(clean_comments)*100:.0f}%)"),
    ("Negative", f"{neg_n} of {len(clean_comments)} ({neg_n/len(clean_comments)*100:.0f}%)"),
    ("Sample size caveat", "n=8 — directional only, not statistically significant"),
]
r = 6
for label, val in snap_rows:
    ws.cell(row=r, column=2, value=label); style_label(ws.cell(row=r, column=2))
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    ws.cell(row=r, column=3, value=val); style_cell(ws.cell(row=r, column=3), bold=True, center=True)
    for c in range(4, 7): ws.cell(row=r, column=c).border = border_all
    r += 1

# Section 2: All 8 comments (since it's a small sample, show them all here)
ws.merge_cells(start_row=r+1, start_column=2, end_row=r+1, end_column=8)
ws.cell(row=r+1, column=2, value="2. All 8 comments — full text + sentiment")
style_section(ws.cell(row=r+1, column=2))
ws.row_dimensions[r+1].height = 22
r += 2

# Header
for i, h in enumerate(["#", "Date", "Author", "Sentiment", "Comment"]):
    style_header(ws.cell(row=r, column=2+i, value=h))
ws.row_dimensions[r].height = 24
ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
r += 1

for i, c in enumerate(clean_comments.itertuples(index=False)):
    rr = r + i
    style_cell(ws.cell(row=rr, column=2, value=i+1), center=True)
    style_cell(ws.cell(row=rr, column=3, value=c.published_date), center=True)
    style_cell(ws.cell(row=rr, column=4, value=str(c.author_name)[:25]), center=True)
    senti_cell = ws.cell(row=rr, column=5, value=c.sentiment)
    style_cell(senti_cell, bold=True, center=True)
    if c.sentiment == "Positive": senti_cell.fill = PatternFill("solid", start_color=POS_GREEN_LIGHT)
    elif c.sentiment == "Negative": senti_cell.fill = PatternFill("solid", start_color=NEG_RED_LIGHT)
    else: senti_cell.fill = PatternFill("solid", start_color=NEU_AMBER_LIGHT)
    ws.merge_cells(start_row=rr, start_column=6, end_row=rr, end_column=8)
    style_cell(ws.cell(row=rr, column=6, value=str(c.comment_text)), wrap=True)
    ws.row_dimensions[rr].height = 48
r += len(clean_comments)

# Section 3: Key insights
ws.merge_cells(start_row=r+1, start_column=2, end_row=r+1, end_column=8)
ws.cell(row=r+1, column=2, value="3. Key insights")
style_section(ws.cell(row=r+1, column=2))
ws.row_dimensions[r+1].height = 22
r += 2

insights = [
    ("Genuine product affection",
     "Restaurant operator (@AnkitPatel-lo2ir) writes 'I use this in my citrus and restro daily for years, never tried any other rice'. This is real B2B retention sentiment — exactly the kind of advocate a brand wants."),
    ("Product complaint surfacing",
     "@patakha2693 (Sep 2023): 'Aeroplane rice is fraud… you take basmati price and send mota rice.' Specific allegation of mis-selling — pricing premium basmati but shipping inferior (mota/thick) rice. If recurring, this is a serious product-quality issue."),
    ("IPO spillover into brand channel",
     "@dannydilbag7565 (Apr 3, 2026 — just after listing): 'Lootera 😂 retailer ka paisa duba diya' (Looter, sank retailer's money). IPO disappointment is now leaking onto the brand's own YouTube — meaning aggrieved investors are searching the brand and venting where customers will see it."),
    ("Brand reach is thin",
     "Brand-channel videos total only 52,586 views across 19 videos in ~5 years. The 5.2M-view 'how to cook basmati rice' tutorial wasn't even theirs. Owned-channel investment is a clear gap."),
    ("Engagement is quiet",
     "8 comments across 19 videos is light engagement. Several Aeroplane Rice videos have zero or one comment. Comments-disabled flag is set on some videos (loses listening opportunity)."),
]
for label, txt in insights:
    ws.cell(row=r, column=2, value=label); style_label(ws.cell(row=r, column=2))
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
    ws.cell(row=r, column=3, value=txt); style_cell(ws.cell(row=r, column=3), wrap=True)
    ws.row_dimensions[r].height = 60
    r += 1

# Column widths
for col, w in {"A":2,"B":28,"C":13,"D":22,"E":12,"F":24,"G":24,"H":24}.items():
    ws.column_dimensions[col].width = w

# ===== Build YouTube Aeroplane - Videos sheet =====
wv_pos = wb.sheetnames.index("YouTube Aeroplane - Summary") + 1
wv = wb.create_sheet("YouTube Aeroplane - Videos", wv_pos)
wv.sheet_view.showGridLines = False
wv.merge_cells("B2:I2")
wv["B2"] = "YouTube — Aeroplane Rice videos"
style_title(wv["B2"]); wv.row_dimensions[2].height = 32
wv.merge_cells("B3:I3")
wv["B3"] = f"{len(clean_videos)} videos from the official Aeroplane Rice channel. Generic basmati-rice tutorial (5.2M views, different channel) excluded."
style_subtitle(wv["B3"])

cols = [("#",5),("Title",55),("Channel",20),("Published",14),("Views",12),("Likes",10),("Comments",11),("Comments analysed",13),("Comments off?",13)]
for i,(n,w) in enumerate(cols):
    wv.column_dimensions[get_column_letter(2+i)].width = w
    style_header(wv.cell(row=4, column=2+i, value=n))
wv.row_dimensions[4].height = 28
wv.column_dimensions["A"].width = 2

# Sort by view count desc
clean_videos_sorted = clean_videos.sort_values("view_count", ascending=False).reset_index(drop=True)
video_comments_counts = clean_comments.groupby("video_id").size().to_dict()

for i, v in clean_videos_sorted.iterrows():
    rr = 5 + i
    vals = [i+1, str(v["title"])[:120], str(v["channel_name"]), v["published_date"],
            int(v["view_count"]), int(v["like_count"]), int(v["comment_count"]),
            int(video_comments_counts.get(v["video_id"], 0)),
            "Yes" if v["comments_disabled"] else "No"]
    for j, val in enumerate(vals):
        cell = wv.cell(row=rr, column=2+j, value=val)
        style_cell(cell, center=(j not in (1,2)), wrap=(j==1))
        if j in (4,5,6,7): cell.number_format = "#,##0"
    wv.row_dimensions[rr].height = 28
wv.freeze_panes = "C5"

# ===== Build YouTube Aeroplane - Comments sheet =====
wc_pos = wb.sheetnames.index("YouTube Aeroplane - Videos") + 1
wc = wb.create_sheet("YouTube Aeroplane - Comments", wc_pos)
wc.sheet_view.showGridLines = False
wc.merge_cells("B2:I2")
wc["B2"] = "YouTube — Aeroplane Rice comments"
style_title(wc["B2"]); wc.row_dimensions[2].height = 32
wc.merge_cells("B3:I3")
wc["B3"] = f"All {len(clean_comments)} comments from the Aeroplane Rice brand channel (Food and Travel channel excluded)."
style_subtitle(wc["B3"])

cols_c = [("#",5),("Video title",40),("Comment",65),("Author",22),("Date",12),("Likes",8),("Sentiment",11),("Keywords",30)]
for i,(n,w) in enumerate(cols_c):
    wc.column_dimensions[get_column_letter(2+i)].width = w
    style_header(wc.cell(row=4, column=2+i, value=n))
wc.row_dimensions[4].height = 28
wc.column_dimensions["A"].width = 2

for i, c in enumerate(clean_comments.itertuples(index=False)):
    rr = 5 + i
    vals = [i+1, str(c.video_title)[:80], str(c.comment_text)[:500],
            str(c.author_name)[:25], c.published_date,
            int(c.like_count) if pd.notna(c.like_count) else 0,
            c.sentiment, str(c.sent_keywords)]
    for j, v in enumerate(vals):
        cell = wc.cell(row=rr, column=2+j, value=v)
        style_cell(cell, center=(j in (0,4,5,6)), wrap=(j in (1,2,7)))
    sc = wc.cell(row=rr, column=2+6)
    if c.sentiment == "Positive": sc.fill = PatternFill("solid", start_color=POS_GREEN_LIGHT)
    elif c.sentiment == "Negative": sc.fill = PatternFill("solid", start_color=NEG_RED_LIGHT)
    else: sc.fill = PatternFill("solid", start_color=NEU_AMBER_LIGHT)
    wc.row_dimensions[rr].height = 55
wc.freeze_panes = "C5"

# ===== UPDATE MASTER SUMMARY =====
ms = wb["Master Summary"]

# Find and update the YouTube — Aeroplane Rice row in "Sentiment by source" table
# It was at row 16 in the dashboard build (B16:M16)
# Update positive/neutral/negative cells (E16, F16, G16) and the visual split (H16) and note (L16)
for r in range(13, 25):
    cell_b = ms.cell(row=r, column=2).value
    if isinstance(cell_b, str) and "Aeroplane Rice" in cell_b and "YouTube" in cell_b:
        target_row = r
        break

print(f"Aeroplane Rice row in dashboard: {target_row}")

# Update the row
ms.cell(row=target_row, column=4).value = len(clean_comments)  # Records: 8
ms.cell(row=target_row, column=5).value = pos_n
ms.cell(row=target_row, column=6).value = neu_n
ms.cell(row=target_row, column=7).value = neg_n

# Update visual split bar
total_c = len(clean_comments)
label = f"  {pos_n/total_c*100:.0f}% / {neu_n/total_c*100:.0f}% / {neg_n/total_c*100:.0f}%"
vs_cell = ms.cell(row=target_row, column=8)
vs_cell.value = "█" * 20 + label
if pos_n > neg_n * 1.5: color = POS_GREEN
elif neg_n > pos_n * 1.5: color = NEG_RED
else: color = NEU_AMBER
vs_cell.font = Font(name=FONT, size=11, bold=True, color=color)
vs_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
vs_cell.border = border_all

# Update the note (col 12-13 merged)
note_cell = ms.cell(row=target_row, column=12)
note_cell.value = "Brand-channel only (8 cmts); fraud allegation present"
style_cell(note_cell, wrap=True)

# ===== Update KPI tiles on Master Summary =====
# Total data points was 887 (counted 200 for YouTube Aeroplane). Now it's 8 instead of 200.
# New total: 887 - 200 + 8 = 695
# Find the "887" KPI cell — it's the value cell of the first KPI tile
# In the build code, KPI tile 1 value is at row 7-8 merged, cols 2-4
# Let's find by content
for r in range(6, 11):
    cell_b = ms.cell(row=r, column=2).value
    if isinstance(cell_b, str) and "887" in str(cell_b):
        kpi_row = r
        break
else:
    kpi_row = None

if kpi_row:
    print(f"Updating KPI tile at row {kpi_row}")
    ms.cell(row=kpi_row, column=2).value = "695"
    # Update caption too
    # Caption is at rows 9-10
    for r in [9, 10]:
        cap = ms.cell(row=r, column=2).value
        if cap and "887" in str(cap):
            ms.cell(row=r, column=2).value = cap.replace("887", "695")

# ===== Find and update other Master Summary references to old numbers =====
# Look for any mention of "200 product comments" or related
for r in range(1, ms.max_row+1):
    for c in range(2, 14):
        cell = ms.cell(row=r, column=c)
        if isinstance(cell.value, str):
            v = cell.value
            new_v = v
            new_v = new_v.replace("200 product comments", "8 brand-channel comments")
            new_v = new_v.replace("200 comments + 20 videos", "8 comments + 19 videos")
            new_v = new_v.replace("5,278,492", "52,586")
            new_v = new_v.replace("Brand/product comments", "Brand-channel comments")
            new_v = new_v.replace("Product brand: strong organic affection",
                                  "Mixed brand sentiment incl. fraud allegation")
            new_v = new_v.replace("Aeroplane Rice product affection",
                                  "Aeroplane Rice brand mixed signals")
            new_v = new_v.replace(
                "Genuinely positive organic sentiment (25.5% positive in 200 comments). Comments-disabled videos lose this signal. Owned-channel investment + Reels could amplify what's already there.",
                "Brand-channel data is small (n=8) but mixed: 4 positive incl. a restaurant operator's loyalty, but 2 negative incl. a fraud allegation (basmati price for mota rice) and an IPO-spillover comment ('Lootera'). Owned-channel investment + product-quality check needed.")
            if new_v != v:
                cell.value = new_v

# Save
out = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
wb.save(out)
print(f"Saved: {out}")
print(f"Sheets: {wb.sheetnames}")
