from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook


def main() -> int:
    root = Path(__file__).parent
    xlsx = root / "sizing software C-HDD-N 1st draft.xlsx"
    if not xlsx.exists():
        print(f"Missing: {xlsx}")
        return 2

    wb = load_workbook(xlsx, data_only=False, read_only=True)
    print("Sheets:")
    for ws in wb.worksheets:
        print(f"- {ws.title}: rows={ws.max_row} cols={ws.max_column}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

