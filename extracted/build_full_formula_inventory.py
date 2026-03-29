"""
Build FULL workbook formula inventory from Heatless_formulas.txt.
Output: WORKBOOK_ALL_FORMULAS.csv with columns Sheet,Cell,Formula (every formula, 100%).
"""
import re
import csv
from pathlib import Path

path = Path(__file__).parent / "Heatless_formulas.txt"
out_path = Path(__file__).parent.parent / "WORKBOOK_ALL_FORMULAS.csv"

sheet = ""
rows = []
with open(path, "r", encoding="utf-8", errors="replace") as f:
    for line in f:
        line = line.rstrip("\n\r")
        m_sheet = re.match(r"^--- SHEET: (.+) ---\s*$", line)
        m_cell = re.match(r"^([A-Z]+\d+)\t=(.*)$", line)
        if m_sheet:
            sheet = m_sheet.group(1).strip()
        elif sheet and m_cell:
            cell, formula = m_cell.group(1), m_cell.group(2)
            rows.append((sheet, cell, formula))

with open(out_path, "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["Sheet", "Cell", "Formula"])
    w.writerows(rows)

print(f"Total formulas: {len(rows)}")
print(f"Written: {out_path}")
