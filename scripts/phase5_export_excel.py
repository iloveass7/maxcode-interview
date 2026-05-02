"""
Phase 5 - Export JSON rows to a formatted Excel workbook
Run: python phase5_export_excel.py

FIX: Replaced bare pd.to_excel() with openpyxl formatting so the output file
has readable column widths, header styling, alternating row colours, and
word-wrap for long hadith text.
"""

import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

EXCEL_OUT = "hadith_data.xlsx"

HEADER_BG  = "1F4E79"   # dark blue
HEADER_FG  = "FFFFFF"
ALT_ROW_BG = "D6E4F0"   # light blue

COL_WIDTHS = {
    "ID":           6,
    "Oddhay_Name":  55,
    "Section_Name": 70,
    "Hadith_Text":  120,
}

def write_sheet(wb, title, headers, rows, first=False):
    ws = wb.active if first else wb.create_sheet(title)
    ws.title = title
    ws.row_dimensions[1].height = 28

    # Header row
    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font      = Font(bold=True, color=HEADER_FG, name="Arial", size=11)
        cell.fill      = PatternFill("solid", fgColor=HEADER_BG)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Data rows
    for row_idx, row_data in enumerate(rows, 2):
        for col_idx, h in enumerate(headers, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=row_data.get(h, ""))
            cell.font      = Font(name="Vrinda", size=11)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if row_idx % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=ALT_ROW_BG)

    # Column widths
    for col_idx, h in enumerate(headers, 1):
        ws.column_dimensions[
            ws.cell(1, col_idx).column_letter
        ].width = COL_WIDTHS.get(h, 20)

    ws.freeze_panes = "A2"


with open("oddhay_rows.json",  "r", encoding="utf-8") as f: oddhay_rows  = json.load(f)
with open("section_rows.json", "r", encoding="utf-8") as f: section_rows = json.load(f)
with open("hadith_rows.json",  "r", encoding="utf-8") as f: hadith_rows  = json.load(f)

wb = Workbook()
write_sheet(wb, "Oddhay",  ["ID", "Oddhay_Name"],  oddhay_rows,  first=True)
write_sheet(wb, "Section", ["ID", "Section_Name"], section_rows)
write_sheet(wb, "Hadith",  ["ID", "Hadith_Text"],  hadith_rows)

wb.save(EXCEL_OUT)

print(f"Done. Excel saved to '{EXCEL_OUT}'")
print(f"  Oddhay:  {len(oddhay_rows)}  rows")
print(f"  Section: {len(section_rows)} rows")
print(f"  Hadith:  {len(hadith_rows)}  rows")