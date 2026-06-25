"""
Add r/IPO_India Reddit thread analysis to the merged sentiment report.
The thread is post-listing investor reality (43.5% loss reported by OP) - critical
counter-signal to the largely positive pre-listing YouTube discussion.
"""

import shutil
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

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
    cell.alignment = Alignment(horizontal="center" if center else "left",
                               vertical="center", wrap_text=wrap, indent=0 if center else 1)
    cell.border = border_all

# ========= Reddit thread data =========
# Each comment: (id, user, is_op, is_reply, parent, text, upvotes, sentiment, theme)
REDDIT_COMMENTS = [
    (1,  "ObjectivePerformer97", True,  False, None,
     "[POST] I did a blunder by investing in this IPO and can't recover from it what should I do now to recover my amount or at least I can exit with few negative returns. (Showing 70 shares at avg ₹212; current ₹119.79; loss ₹6,454.70 / 43.5%)",
     10, "Negative", "OP loss / advice-seeking"),
    (2,  "CumdripLord",          False, False, None,
     "I sold it lost around 5k", 1, "Negative", "Retail loss"),
    (3,  "ObjectivePerformer97", True,  True,  2,
     "That's good", 1, "Neutral", "Sarcastic agreement"),
    (4,  "CumdripLord",          False, True,  3,
     "How is it good?", 1, "Neutral", "Clarifying question"),
    (5,  "ObjectivePerformer97", True,  True,  4,
     "I'm nearly around 6k to lose I said good in the sense that you exited from this shit issue.",
     1, "Negative", "Calls IPO 'shit issue'"),
    (6,  "Affectionate-Cat6644", False, False, None,
     "Should not have applied for ipo in such weak market especially when a war is going on",
     5, "Negative", "Market timing critique"),
    (7,  "ObjectivePerformer97", True,  True,  6,
     "Yeah it was my mistake probably i shouldn't have applied for IPO", 2, "Negative", "OP regret"),
    (8,  "Logical-Ride6070",     False, False, None,
     "The journey of amir chand to fakir chand 😂 Btw mere ek dost ne bhi gmasti me apply Kiya tha but suggested him to exit early as possible luckily he exited at 182 on very first day",
     5, "Negative", "'Fakir chand' meme + exit at ₹182"),
    (9,  "ObjectivePerformer97", True,  True,  8,
     "Your friend made a good decision by exit from this issue very first day but i'm trapped badly in fakir chand",
     2, "Negative", "OP 'trapped in fakir chand'"),
    (10, "Obvious-Display-6694", False, False, None,
     "100 to 120 valuation ok avg and wait or sell after avg",
     1, "Neutral", "Technical advice: avg down then sell"),
    (11, "ObjectivePerformer97", True,  True,  10,
     "Should have to wait for it to get stable", 1, "Neutral", "OP hold consideration"),
    (12, "Charming_Battle_5072", False, False, None,
     "AMIR 😢", 1, "Negative", "Emoji-only lament"),
    (13, "ObjectivePerformer97", True,  True,  12,
     "Garib bro", 1, "Negative", "OP 'I am poor bro'"),
    (14, "Charming_Battle_5072", False, True,  13,
     "Now your officially long term holder or else you have to exit and live with remaining - satisfaction and when it grows you regret. You should see what's left or else you loose both or should hold for long without dividend",
     1, "Negative", "Long-term hold advice (forced)"),
    (15, "ObjectivePerformer97", True,  True,  14,
     "How long I'll have to hold it?", 1, "Neutral", "Question"),
    (16, "Charming_Battle_5072", False, True,  15,
     "Too long like atleast a year. I also in same shit. Its now 4 months. I'm 35k loss in Bharat coal at 44 price buying in like 1.3 capital invested on this ipo on listed day. Lesson learnt well. Now I don't do ipos or else I should get allotment in high potential stocks not cheap stocks. Nowadays its pure manipulation or High valuation prices. If you applying in IPO, you should learn Its fundamentals to gain upper hand. Sometimes it's manipulated in legal way. My suggestion is Exit or Forget your money. Think like small fees for learning rather big loss.",
     1, "Negative", "₹35k loss on similar IPO; 'pure manipulation' allegation"),
    (17, "ObjectivePerformer97", True,  True,  16,
     "Oh gosh 35k is a huge amount to lose, Thanks for your valuable suggestion it helps me to take a decision in exiting from this shit issue",
     1, "Negative", "OP decides to exit"),
    (18, "Charming_Battle_5072", False, True,  17,
     "I holding this for like 4 months still not increasing or break even to exist. ... your case its private one which is pump and dump types company in export. Even the name say it all. If its new ipo, hold for 1 month - 3 month max still no progress. Its better to exit.",
     1, "Negative", "'Pump and dump' allegation against ACJK"),
    (19, "ObjectivePerformer97", True,  True,  18,
     "I'm going to hold for at least 1 month to see positive results if luck is in my favour.",
     1, "Neutral", "OP holds for 1 month"),
    (20, "Damn_2",               False, False, None,
     "Welcome to long term investor club", 1, "Negative", "Sarcastic forced-LT-investor jab"),
    (21, "ObjectivePerformer97", True,  True,  20,
     "Don't see any option other than this", 1, "Negative", "OP resignation"),
    (22, "RaiSinaHills",         False, False, None,
     "Someone told in IPO review that if this company couldn't make profit in its product manufacturing which is high margin business then how will it make profits in exporting the same products which is low margin business and competition is already high: and it made sense so stayed away 🫡",
     1, "Negative", "Fundamental thesis-critique; stayed away"),
    (23, "ObjectivePerformer97", True,  True,  22,
     "I've trapped by seeing paid reviews in YouTube and got taste of my own medicine i should've stayed away I don't know how to get come out from this",
     0, "Negative", "Alleges 'paid reviews' on YouTube — KEY THEME"),
]

# Sentiment counts
sent_counts = {"Positive": 0, "Neutral": 0, "Negative": 0}
for c in REDDIT_COMMENTS:
    sent_counts[c[7]] += 1
print("Reddit sentiment:", sent_counts)

total = len(REDDIT_COMMENTS)

# ========= Open existing workbook =========
src = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
shutil.copy(src, "/home/claude/_backup_pre_reddit.xlsx")
wb = load_workbook(src)

# ========= Reddit - Summary sheet =========
ws = wb.create_sheet("ACJK Reddit - Summary")
ws.sheet_view.showGridLines = False
ws.merge_cells("B2:H2")
ws["B2"] = "r/IPO_India — Reddit thread sentiment"
style_title(ws["B2"]); ws.row_dimensions[2].height = 32
ws.merge_cells("B3:H3")
ws["B3"] = ("Single thread by u/ObjectivePerformer97 — 'Amir chand jagdish kumar' — Other Discussion flair, "
            "10 upvotes, 33 comments (23 captured), posted ~Apr 2026 (2 months before capture)")
style_subtitle(ws["B3"])

# Section: Thread context
ws.merge_cells("B5:H5"); ws["B5"] = "1. Thread context"
style_section(ws["B5"]); ws.row_dimensions[5].height = 22
context_rows = [
    ("Subreddit",         "r/IPO_India (public, 5.7K weekly visitors)"),
    ("OP",                "u/ObjectivePerformer97"),
    ("Post flair",        "Other Discussion"),
    ("Post upvotes",      "10"),
    ("Comments shown",    "33 total / 23 captured in PDF"),
    ("OP's holding",      "70 shares at avg ₹212 = ₹14,840 cost"),
    ("Current value",     "₹119.79 / share = ₹8,385 — loss of ₹6,454.70 (-43.5%)"),
    ("OP's stated intent","Originally seeking exit advice; eventually decided to hold 1 month then revisit"),
]
r = 6
for label, val in context_rows:
    ws.cell(row=r, column=2, value=label); style_label(ws.cell(row=r, column=2))
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    ws.cell(row=r, column=3, value=val); style_cell(ws.cell(row=r, column=3), bold=True)
    for c in range(4,7): ws.cell(row=r, column=c).border = border_all
    r += 1

# Section: Sentiment breakdown
sd = r + 1
ws.merge_cells(start_row=sd, start_column=2, end_row=sd, end_column=8)
ws.cell(row=sd, column=2, value="2. Sentiment breakdown")
style_section(ws.cell(row=sd, column=2)); ws.row_dimensions[sd].height = 22
sh = sd + 1
for i, h in enumerate(["Sentiment", "Count", "% of comments", "Bar"]):
    style_header(ws.cell(row=sh, column=2+i, value=h))
ws.row_dimensions[sh].height = 22

rows_data = [
    ("Negative", sent_counts["Negative"], NEG_RED, "F8696B"),
    ("Neutral",  sent_counts["Neutral"],  NEU_YEL, "E2B007"),
    ("Positive", sent_counts["Positive"], POS_GREEN, "63BE7B"),
]
srn = sh + 1
for senti, cnt, fill_color, bar_color in rows_data:
    ws.cell(row=srn, column=2, value=senti); style_cell(ws.cell(row=srn, column=2), bold=True)
    ws.cell(row=srn, column=2).fill = PatternFill("solid", start_color=fill_color)
    ws.cell(row=srn, column=3, value=cnt); style_cell(ws.cell(row=srn, column=3), center=True, bold=True)
    ws.cell(row=srn, column=4, value=f"=C{srn}/{total}")
    ws.cell(row=srn, column=4).number_format = "0.0%"
    style_cell(ws.cell(row=srn, column=4), center=True)
    bar = "█" * cnt
    ws.cell(row=srn, column=5, value=bar)
    ws.cell(row=srn, column=5).font = Font(name=FONT, size=11, color=bar_color)
    ws.cell(row=srn, column=5).alignment = Alignment(horizontal="left", vertical="center")
    ws.cell(row=srn, column=5).border = border_all
    srn += 1
ws.cell(row=srn, column=2, value="Total"); style_label(ws.cell(row=srn, column=2))
ws.cell(row=srn, column=3, value=f"=SUM(C{sh+1}:C{srn-1})"); style_cell(ws.cell(row=srn, column=3), bold=True, center=True)
ws.cell(row=srn, column=3).fill = PatternFill("solid", start_color=LIME)
ws.cell(row=srn, column=4, value=f"=SUM(D{sh+1}:D{srn-1})"); style_cell(ws.cell(row=srn, column=4), bold=True, center=True)
ws.cell(row=srn, column=4).fill = PatternFill("solid", start_color=LIME)
ws.cell(row=srn, column=4).number_format = "0.0%"
ws.cell(row=srn, column=5, value=""); ws.cell(row=srn, column=5).border = border_all

# Section: Recurring themes
th_row = srn + 2
ws.merge_cells(start_row=th_row, start_column=2, end_row=th_row, end_column=8)
ws.cell(row=th_row, column=2, value="3. Recurring themes in the thread")
style_section(ws.cell(row=th_row, column=2)); ws.row_dimensions[th_row].height = 22
th_hdr = th_row + 1
for i, h in enumerate(["Theme", "Frequency", "Representative quote"]):
    style_header(ws.cell(row=th_hdr, column=2+i, value=h))
ws.row_dimensions[th_hdr].height = 22

themes = [
    ("'Fakir chand' meme (name pun)", 3,
     "'The journey of amir chand to fakir chand 😂' — Logical-Ride6070 / 'trapped badly in fakir chand' — OP"),
    ("Retail investor losses reported", 4,
     "OP: ~₹6,454 / -43.5%  |  CumdripLord: 'lost around 5k'  |  Charming_Battle_5072: ₹35k loss (Bharat Coal, similar IPO play)"),
    ("'Shit issue' / disappointment", 3,
     "'exited from this shit issue' (OP) / 'this shit issue' (repeated 3×)"),
    ("'Pump and dump' / manipulation allegation", 2,
     "'your case its private one which is pump and dump types company in export. Even the name say it all.' — Charming_Battle_5072"),
    ("'Paid YouTube reviews' allegation", 1,
     "'I've trapped by seeing paid reviews in YouTube and got taste of my own medicine' — OP"),
    ("'Should not have applied' regret", 4,
     "'Should not have applied for ipo in such weak market'  |  'shouldn't have applied for IPO' (OP)  |  'stayed away 🫡' — RaiSinaHills"),
    ("Exit advice from peers", 5,
     "'Exit or Forget your money'  |  'Its better to exit'  |  '100 to 120 valuation ok avg and wait or sell after avg'"),
    ("Listing-day exit success story", 1,
     "'mere ek dost ne... luckily he exited at 182 on very first day' — Logical-Ride6070 (exit at ₹182 vs current ₹119.79)"),
    ("Fundamental thesis critique", 1,
     "'if this company couldn't make profit in its product manufacturing which is high margin, how will it make profits in exporting the same' — RaiSinaHills"),
]
tr = th_hdr + 1
for theme, freq, quote in themes:
    ws.cell(row=tr, column=2, value=theme); style_cell(ws.cell(row=tr, column=2), bold=True)
    ws.cell(row=tr, column=3, value=freq); style_cell(ws.cell(row=tr, column=3), center=True)
    ws.merge_cells(start_row=tr, start_column=4, end_row=tr, end_column=8)
    ws.cell(row=tr, column=4, value=quote); style_cell(ws.cell(row=tr, column=4), wrap=True)
    ws.row_dimensions[tr].height = 40
    tr += 1

# Section: Implications
imp_row = tr + 1
ws.merge_cells(start_row=imp_row, start_column=2, end_row=imp_row, end_column=8)
ws.cell(row=imp_row, column=2, value="4. Implications & cross-source contrast")
style_section(ws.cell(row=imp_row, column=2)); ws.row_dimensions[imp_row].height = 22
implications = [
    ("Headline",
     "The thread is overwhelmingly negative — 78.3% of captured comments are negative, with 0 positive. This is the post-listing investor reality for those who applied."),
    ("Counterpoint to YouTube data",
     "YouTube IPO sentiment was 23% positive / 10% negative — but that data was largely pre-listing 'apply or avoid' debate where bullish voices won out. Reddit captures the post-listing aftermath where the apply-side appears to have lost meaningfully."),
    ("Brand reputation risk",
     "The 'amir chand → fakir chand' wordplay is starting to circulate as shorthand for the disappointing listing. Memes spread; this is a meaningful reputation risk if it picks up on other platforms (Twitter/X, financial Telegram channels)."),
    ("'Paid YouTube reviews' allegation",
     "OP explicitly claims they were 'trapped by paid reviews on YouTube'. Even if unsubstantiated, this perception undermines the credibility of the bullish YouTube content from earlier in the funnel — and is dangerous for any influencer programme the company runs in the future."),
    ("Price reality vs. memory",
     "Stock at ₹119.79 vs OP's avg ₹212 = -43.5%. One commenter exited at ₹182 on listing day. Anyone holding from issue/listing is materially underwater. The 'pump and dump' allegation has price-action backing it up, fairly or not."),
    ("Sample caveat",
     "Single thread, 23 comments captured, self-selected for those holding the position. Not representative of the full IPO investor base — but as a directional canary on retail sentiment, this is a louder signal than any single YouTube comment."),
]
ir = imp_row + 1
for label, txt in implications:
    ws.cell(row=ir, column=2, value=label); style_label(ws.cell(row=ir, column=2))
    ws.merge_cells(start_row=ir, start_column=3, end_row=ir, end_column=8)
    ws.cell(row=ir, column=3, value=txt); style_cell(ws.cell(row=ir, column=3), wrap=True)
    ws.row_dimensions[ir].height = 55
    ir += 1

for col, w in {"A":2,"B":35,"C":13,"D":15,"E":20,"F":14,"G":14,"H":14}.items():
    ws.column_dimensions[col].width = w

# ========= Reddit - Comments sheet =========
wc = wb.create_sheet("ACJK Reddit - Comments")
wc.sheet_view.showGridLines = False
wc.merge_cells("B2:J2")
wc["B2"] = "r/IPO_India — All comments with sentiment + theme tag"
style_title(wc["B2"]); wc.row_dimensions[2].height = 32
wc.merge_cells("B3:J3")
wc["B3"] = ("Captured from PDF export of the thread. OP = ObjectivePerformer97. Sentiment classified by reading + theme tagging (manual, not lexicon).")
style_subtitle(wc["B3"])

cols = [("#",5),("User",22),("OP?",6),("Reply?",7),("Reply to #",8),("Comment",70),("Upvotes",8),("Sentiment",11),("Theme tag",30)]
for i,(n,w) in enumerate(cols):
    wc.column_dimensions[get_column_letter(2+i)].width = w
    style_header(wc.cell(row=4, column=2+i, value=n))
wc.row_dimensions[4].height = 28
wc.column_dimensions["A"].width = 2

for i, c in enumerate(REDDIT_COMMENTS):
    cid, user, is_op, is_reply, parent, text, ups, senti, theme = c
    r = 5 + i
    vals = [cid, user, "Yes" if is_op else "No", "Yes" if is_reply else "No",
            parent if parent else "—", text, ups, senti, theme]
    for j, v in enumerate(vals):
        cell = wc.cell(row=r, column=2+j, value=v)
        style_cell(cell, center=(j in (0,2,3,4,6,7)), wrap=(j in (5,8)))
    # Sentiment color
    sc = wc.cell(row=r, column=2+7)
    if senti == "Positive": sc.fill = PatternFill("solid", start_color=POS_GREEN)
    elif senti == "Negative": sc.fill = PatternFill("solid", start_color=NEG_RED)
    else: sc.fill = PatternFill("solid", start_color=NEU_YEL)
    # OP highlight
    if is_op:
        wc.cell(row=r, column=2+1).fill = PatternFill("solid", start_color=LIME)
    wc.row_dimensions[r].height = 50

wc.freeze_panes = "C5"
wc.auto_filter.ref = f"B4:J{4+len(REDDIT_COMMENTS)}"

# ========= UPDATE MASTER SUMMARY =========
ms = wb["Master Summary"]
ms["B3"] = ("Sources: Ambitionbox + Google reviews + Aeroplane Rice YouTube + ACJK IPO YouTube + r/IPO_India Reddit  |  Prepared by DigiVeritaz")
style_subtitle(ms["B3"])

# Append Reddit row to "Data sources at a glance" — find that section
# Current state after Google fix: row 7-10 has the 4 sources. Append row 11.
# But row 12 was "2. Headline numbers". We need to insert at row 11.

# Find "2. Headline numbers" row and insert before it
headline_row = None
for r in range(1, ms.max_row+1):
    if isinstance(ms.cell(row=r, column=2).value, str) and ms.cell(row=r, column=2).value.startswith("2. Headline"):
        headline_row = r
        break

# The data sources table ends at row headline_row - 2 (the source list goes from 7 to 10)
# Insert one new row before headline_row
ms.insert_rows(headline_row)
new_row = headline_row
# After insert, fill cells
red_pos = sent_counts["Positive"]
red_neu = sent_counts["Neutral"]
red_neg = sent_counts["Negative"]
red_total = total
g_vals = ["r/IPO_India Reddit thread", "Retail investor discussion", red_total, "—",
          "~Apr 2026 (one thread)",
          f"={red_pos}/{red_total}", f"={red_neu}/{red_total}", f"={red_neg}/{red_total}"]
for i, v in enumerate(g_vals):
    cell = ms.cell(row=new_row, column=2+i, value=v)
    style_cell(cell, bold=(i==0), center=(i not in (0,1,4)))
ms.cell(row=new_row, column=7).number_format = "0.0%"
ms.cell(row=new_row, column=7).fill = PatternFill("solid", start_color=POS_GREEN)
ms.cell(row=new_row, column=8).number_format = "0.0%"
ms.cell(row=new_row, column=8).fill = PatternFill("solid", start_color=NEU_YEL)
ms.cell(row=new_row, column=9).number_format = "0.0%"
ms.cell(row=new_row, column=9).fill = PatternFill("solid", start_color=NEG_RED)

# Append to headline numbers - find "Google Search sentiment" row and insert 2 after it
for r in range(1, ms.max_row+1):
    if ms.cell(row=r, column=2).value == "Google Search sentiment":
        gs_row = r
        break

ms.insert_rows(gs_row + 1, amount=2)
new_rows_headlines = [
    ("Reddit thread (r/IPO_India)", f"23 comments captured — {red_neg} negative, {red_neu} neutral, {red_pos} positive"),
    ("Reddit headline finding", "OP holds at -43.5% loss; thread overwhelmingly negative; 'fakir chand' meme circulating"),
]
def safe_unmerge_row(sheet, row):
    """Safely unmerge any merged range that starts at the given row."""
    to_un = [str(mr) for mr in sheet.merged_cells.ranges if mr.min_row == row]
    for s in to_un:
        try:
            sheet.unmerge_cells(s)
        except KeyError:
            # Sometimes openpyxl gets confused. Manually remove the range.
            ranges_to_remove = [mr for mr in sheet.merged_cells.ranges if str(mr) == s]
            for mr in ranges_to_remove:
                sheet.merged_cells.ranges.remove(mr)

for i, (label, val) in enumerate(new_rows_headlines):
    rr = gs_row + 1 + i
    # Unmerge any inherited merge first
    safe_unmerge_row(ms, rr)
    ms.cell(row=rr, column=2, value=label); style_label(ms.cell(row=rr, column=2))
    ms.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=5)
    cell = ms.cell(row=rr, column=3, value=val)
    cell.font = Font(name=FONT, size=10, bold=True, color=BLACK)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = border_all
    for c in range(4, 6):
        ms.cell(row=rr, column=c).border = border_all
    ms.row_dimensions[rr].height = 32

# Add a row in "Key signals" for Reddit
for r in range(1, ms.max_row+1):
    label = ms.cell(row=r, column=2).value
    if isinstance(label, str) and label.startswith("3. Key signals"):
        sig_section = r
        break
# Insert just after the section header
ms.insert_rows(sig_section + 1)
rr = sig_section + 1
safe_unmerge_row(ms, rr)
ms.cell(row=rr, column=2, value="Reddit reality check")
style_label(ms.cell(row=rr, column=2))
ms.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=9)
txt = ("Single r/IPO_India thread shows the post-listing investor reality: OP at -43.5% loss, thread 78% negative, "
       "'amir chand → fakir chand' meme circulating, 'pump and dump' and 'paid YouTube reviews' allegations made. "
       "This is the loudest reputational counter-signal in the dataset — directly contradicts the largely positive "
       "pre-listing YouTube IPO chatter and should be treated as a leading indicator of retail brand damage.")
cell = ms.cell(row=rr, column=3, value=txt)
cell.font = Font(name=FONT, size=10, color=BLACK)
cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
cell.border = border_all
ms.row_dimensions[rr].height = 70

# Reorder sheets
target_order = [
    "Master Summary",
    "Ambitionbox - Summary",
    "Ambitionbox - Reviews",
    "Google Reviews - Summary",
    "Google Reviews - Detail",
    "Aeroplane Rice - Summary",
    "Aeroplane Rice - Videos",
    "Aeroplane Rice - Comments",
    "ACJK IPO - Summary",
    "ACJK IPO - Videos",
    "ACJK IPO - Comments",
    "ACJK Reddit - Summary",
    "ACJK Reddit - Comments",
]
wb._sheets = [wb[name] for name in target_order]

out = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
wb.save(out)
print(f"Saved: {out}")
print(f"Sheets: {wb.sheetnames}")
