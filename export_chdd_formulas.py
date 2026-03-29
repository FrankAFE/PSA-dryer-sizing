"""
Export all formulas from C-HDD-N Excel workbook for purge/regeneration replication.
Uses win32com to read .xls format (openpyxl doesn't support it).
Run with Excel closed, or it will open a read-only copy.
"""
import win32com.client
from pathlib import Path
import os

EXCEL_PATH = Path(__file__).parent / "sizing software C-HDD-N 1st draft.xls"
OUTPUT_FILE = Path(__file__).parent / "extracted" / "formulas_C-HDD-N.txt"

def main():
    if not EXCEL_PATH.exists():
        print(f"File not found: {EXCEL_PATH}")
        return

    abs_path = str(EXCEL_PATH.resolve())
    print(f"Opening {abs_path}...")

    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        wb = excel.Workbooks.Open(abs_path, ReadOnly=True, UpdateLinks=0)
    except Exception as e:
        print(f"Failed to open: {e}")
        print("Make sure Excel is closed or the file is not open elsewhere.")
        excel.Quit()
        return

    lines = []
    for sheet_idx in range(1, wb.Sheets.Count + 1):
        ws = wb.Sheets(sheet_idx)
        sheet_name = ws.Name
        lines.append(f"\n=== Sheet: {sheet_name} ===")

        try:
            used = ws.UsedRange
            r1, c1 = used.Row, used.Column
            r2 = used.Row + used.Rows.Count - 1
            c2 = used.Column + used.Columns.Count - 1
        except Exception:
            r1, c1, r2, c2 = 1, 1, 120, 30  # default range

        for row in range(r1, min(r2 + 1, r1 + 150)):  # limit rows for large sheets
            row_formulas = []
            for col in range(c1, min(c2 + 1, c1 + 30)):  # cols A-AE typically
                try:
                    cell = ws.Cells(row, col)
                    val = cell.Formula
                    if val and str(val).strip().startswith("="):
                        addr = cell.Address.replace("$", "")  # e.g. A1
                        row_formulas.append(f"{addr}={val}")
                except Exception:
                    pass
            if row_formulas:
                lines.append("  " + " | ".join(row_formulas))

    wb.Close(SaveChanges=False)
    excel.Quit()

    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT_FILE.write_text("\n".join(lines), encoding="utf-8")
    print(f"Written: {OUTPUT_FILE}")
    print(f"Total lines: {len(lines)}")

if __name__ == "__main__":
    main()
