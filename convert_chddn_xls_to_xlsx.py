"""
Convert the legacy .xls C-HDD-N workbook to .xlsx so we can parse it with openpyxl.

This uses Excel COM automation (win32com). Run with Excel closed.
"""

from __future__ import annotations

from pathlib import Path

import win32com.client


def main() -> int:
    root = Path(__file__).parent
    src = root / "sizing software C-HDD-N 1st draft.xls"
    dst = root / "sizing software C-HDD-N 1st draft.xlsx"

    if not src.exists():
        print(f"Missing source file: {src}")
        return 2

    abs_src = str(src.resolve())
    abs_dst = str(dst.resolve())
    print(f"Opening: {abs_src}")
    print(f"Saving as: {abs_dst}")

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        wb = excel.Workbooks.Open(abs_src, ReadOnly=True, UpdateLinks=0)
        # 51 = xlOpenXMLWorkbook (.xlsx)
        wb.SaveAs(abs_dst, FileFormat=51)
        wb.Close(SaveChanges=False)
        print("Done.")
        return 0
    finally:
        try:
            excel.Quit()
        except Exception:
            pass


if __name__ == "__main__":
    raise SystemExit(main())

