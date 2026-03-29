"""
Minimal formula extraction from C-HDD-N. Focus on rows 1-120, cols A-F (zeit/last columns).
"""
import win32com.client
from pathlib import Path

EXCEL_PATH = Path(__file__).parent / "sizing software C-HDD-N 1st draft.xls"
OUTPUT_FILE = Path(__file__).parent / "extracted" / "formulas_C-HDD-N.txt"

def main():
    abs_path = str(EXCEL_PATH.resolve())
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    wb = excel.Workbooks.Open(abs_path, ReadOnly=True, UpdateLinks=0)

    lines = []
    ws = wb.Sheets(1)  # first sheet
    lines.append(f"=== Sheet: {ws.Name} ===")

    for row in range(1, 121):
        row_f = []
        for col in range(1, 20):  # A through S
            try:
                cell = ws.Cells(row, col)
                f = cell.Formula
                if f and str(f).startswith("="):
                    addr = str(cell.Address).replace("$", "")
                    row_f.append(f"{addr}={f}")
            except:
                pass
        if row_f:
            lines.append(" | ".join(row_f))

    wb.Close(False)
    excel.Quit()

    OUTPUT_FILE.parent.mkdir(exist_ok=True)
    OUTPUT_FILE.write_text("\n".join(lines), encoding="utf-8")
    print(f"Written {len(lines)} lines to {OUTPUT_FILE}")

if __name__ == "__main__":
    main()
