"""
Remove qualitative narrative sections from all summary sheets.
Targets:
  - Ambitionbox - Summary: 'Key takeaways'
  - Google Review - Summary: 'Key takeaways'
  - YouTube Aeroplane - Summary: 'Key insights'
  - Reddit - Summary: 'Implications & cross-source contrast'
  - Quora - Summary: 'Observations & cross-platform context'
  - MoneyControl - Summary: 'User concentration — CRITICAL CAVEAT', 'Timeline highlights'
  - Master Summary: 'Key reputational signals'
"""
import shutil
from openpyxl import load_workbook

src = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
shutil.copy(src, "/home/claude/_backup_pre_remove_takeaways.xlsx")
wb = load_workbook(src)

# Map: sheet name -> list of section title substrings to remove
removals = {
    "Ambitionbox - Summary":     ["Key takeaways"],
    "Google Review - Summary":   ["Key takeaways"],
    "YouTube Aeroplane - Summary": ["Key insights"],
    "Reddit - Summary":          ["Implications & cross-source contrast"],
    "Quora - Summary":           ["Observations & cross-platform context"],
    "MoneyControl - Summary":    ["User concentration", "Timeline highlights"],
    "Master Summary":            ["Key reputational signals"],
}

def find_section_row(ws, title_substring):
    """Find the row where a section with this title starts."""
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=2).value
        if isinstance(v, str) and title_substring in v:
            return r
    return None

def find_next_section_or_end(ws, start_row):
    """
    Find the row where the next section starts, or the row after the
    last meaningful row in the sheet.
    A 'section header' is heuristically: a string in column B that
    starts with a digit + period (e.g. '1.', '2.', '6.') OR matches
    known section/footer patterns.
    """
    section_marker_pattern = None
    last_content_row = start_row
    for r in range(start_row + 1, ws.max_row + 1):
        v = ws.cell(row=r, column=2).value
        if isinstance(v, str):
            # Section header heuristic
            stripped = v.strip()
            if stripped and stripped[0].isdigit() and "." in stripped[:4]:
                return r
            # Also detect footer / "DigiVeritaz" / well-known headers
            if stripped.startswith("DigiVeritaz") or stripped == "Drill-down — where the details live":
                return r
        # Track last row with content
        for c in range(2, ws.max_column + 1):
            if ws.cell(row=r, column=c).value is not None:
                last_content_row = r
                break
    return last_content_row + 1  # end-of-sheet

def delete_section_safely(ws, start_row, end_row):
    """Delete rows [start_row, end_row) safely handling merged cells."""
    rows_to_delete = end_row - start_row
    if rows_to_delete <= 0:
        return 0

    # Remove all merged ranges that lie entirely within the deletion span
    # AND those that overlap (we'll just remove them - subsequent rebuild
    # of any straddling merges would be a separate concern, but in practice
    # our takeaway sections don't have straddling merges)
    to_remove = []
    for mr in list(ws.merged_cells.ranges):
        if mr.min_row >= start_row and mr.max_row < end_row:
            to_remove.append(mr)
    for mr in to_remove:
        ws.merged_cells.ranges.remove(mr)

    # Also: any merges that START at or after end_row but cross will shift
    # after delete_rows - openpyxl handles that. We worry only about merges
    # that overlap the deletion boundary; for our case there should be none.

    # Delete
    ws.delete_rows(start_row, rows_to_delete)
    return rows_to_delete

# Apply removals
for sheet_name, sections in removals.items():
    if sheet_name not in wb.sheetnames:
        print(f"  ⚠ skipping {sheet_name} (not in workbook)")
        continue
    ws = wb[sheet_name]
    print(f"\n=== {sheet_name} ===")
    for section_title in sections:
        # Find each time (rows shift after deletion)
        start_row = find_section_row(ws, section_title)
        if start_row is None:
            print(f"  - '{section_title}' not found (already removed?)")
            continue
        end_row = find_next_section_or_end(ws, start_row)
        # Also include any spacer row before this section
        if start_row > 1:
            prev = ws.cell(row=start_row - 1, column=2).value
            if prev is None:
                # Check that row prev is truly empty (no content in any column)
                empty = True
                for c in range(2, min(ws.max_column + 1, 15)):
                    if ws.cell(row=start_row - 1, column=c).value is not None:
                        empty = False
                        break
                if empty:
                    start_row -= 1
        rows_deleted = delete_section_safely(ws, start_row, end_row)
        print(f"  - removed '{section_title}': {rows_deleted} rows (from r{start_row})")

# Save
out = "/home/claude/Amir_Chand_Jagdish_Kumar_Sentiment_Report.xlsx"
wb.save(out)
print(f"\nSaved: {out}")
