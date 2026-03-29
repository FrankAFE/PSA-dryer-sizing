"""
Extract formulas from the converted C-HDD-N workbook (.xlsx).

This produces a text dump similar to other extracted/*.txt artifacts so we can
port formulas to C# without relying on Excel links/macros.
"""

from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook


def main() -> int:
    root = Path(__file__).parent
    xlsx = root / "sizing software C-HDD-N 1st draft.xlsx"
    out = root / "extracted" / "formulas_C-HDD-N_xlsx.txt"

    if not xlsx.exists():
        print(f"Missing: {xlsx}")
        return 2

    wb = load_workbook(xlsx, data_only=False, read_only=True)
    lines: list[str] = []

    # Targeted extraction (fast): only the key sheets and a reasonable window.
    # We'll expand ranges later if needed.
    targets = {
        "sheet": (1, 60, 1, 30),
        "start": (1, 120, 1, 60),
        "input": (1, 220, 1, 60),     # A..BH (60 cols) for first 220 rows
        "Angebot": (1, 200, 1, 60),
        "offer": (1, 220, 1, 40),
    }

    for name, (r1, r2, c1, c2) in targets.items():
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        lines.append(f"\n=== Sheet: {ws.title} ===")
        for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
            row_parts: list[str] = []
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    row_parts.append(f"{cell.coordinate}={v}")
            if row_parts:
                lines.append("  " + " | ".join(row_parts))

    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n".join(lines), encoding="utf-8")
    print(f"Written: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

