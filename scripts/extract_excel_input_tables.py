"""
Extract input-sheet lookup tables from VEHDD sizing simple 2011.xlsx into DryerSizingApp/data/.
Run from repo root:  python scripts/extract_excel_input_tables.py [path-to-xlsx]
Default xlsx: ../VEHDD sizing simple 2011.xlsx (sibling of DryerSizingApp)
"""
from __future__ import annotations

import csv
import re
import shutil
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path


def open_xlsx_as_zip(xlsx: Path) -> zipfile.ZipFile:
    try:
        return zipfile.ZipFile(xlsx, "r")
    except PermissionError:
        tmp = Path(tempfile.gettempdir()) / f"vehdd_workbook_copy_{Path(xlsx).stem}.xlsx"
        shutil.copy2(xlsx, tmp)
        return zipfile.ZipFile(tmp, "r")

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def col_letters_to_index(letters: str) -> int:
    n = 0
    for c in letters.upper():
        n = n * 26 + (ord(c) - ord("A") + 1)
    return n


def parse_cell_ref(ref: str) -> tuple[int, int] | None:
    m = re.match(r"^([A-Z]+)(\d+)$", ref.upper())
    if not m:
        return None
    return col_letters_to_index(m.group(1)), int(m.group(2))


def load_shared_strings(z: zipfile.ZipFile) -> list[str]:
    try:
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    out: list[str] = []
    for si in root.findall(".//m:si", NS):
        out.append("".join(si.itertext()))
    return out


def cell_value(c: ET.Element, shared: list[str]) -> str | float | None:
    t = c.get("t")
    v_el = c.find("m:v", NS)
    if v_el is None or v_el.text is None:
        return None
    raw = v_el.text
    if t == "s":
        try:
            return shared[int(raw)]
        except (ValueError, IndexError):
            return raw
    try:
        return float(raw)
    except ValueError:
        return raw


def read_sheet_cells(z: zipfile.ZipFile, sheet_path: str, shared: list[str]) -> dict[tuple[int, int], str | float]:
    root = ET.fromstring(z.read(sheet_path))
    cells: dict[tuple[int, int], str | float] = {}
    for c in root.findall(".//m:c", NS):
        ref = c.get("r")
        if not ref:
            continue
        pr = parse_cell_ref(ref)
        if pr is None:
            continue
        col, row = pr
        val = cell_value(c, shared)
        if val is not None:
            cells[(col, row)] = val
    return cells


def get_cell(cells: dict, col: int, row: int, default: float = 0.0) -> float:
    v = cells.get((col, row))
    if v is None:
        return default
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "."))
    except ValueError:
        return default


def main() -> int:
    repo = Path(__file__).resolve().parent.parent
    default_xlsx = repo / "VEHDD sizing simple 2011.xlsx"
    xlsx = Path(sys.argv[1]) if len(sys.argv) > 1 else default_xlsx
    if not xlsx.is_file():
        print(f"ERROR: Workbook not found: {xlsx}", file=sys.stderr)
        print("  Copy VEHDD sizing simple 2011.xlsx into the repo root, or pass the full path.", file=sys.stderr)
        return 1

    out_dir = repo / "DryerSizingApp" / "data"
    out_dir.mkdir(parents=True, exist_ok=True)

    with open_xlsx_as_zip(xlsx) as z:
        shared = load_shared_strings(z)
        # input sheet = sheet3.xml (verified against workbook)
        cells = read_sheet_cells(z, "xl/worksheets/sheet3.xml", shared)

        # S274:AA283 — 10 rows, cols S(19) .. AA(27)
        s274_rows: list[list[float | str]] = []
        for r in range(274, 284):
            row_vals: list[float | str] = []
            for c in range(19, 28):  # S .. AA
                v = cells.get((c, r))
                if isinstance(v, str) and not v.replace(".", "").replace("-", "").isdigit():
                    row_vals.append(v)
                else:
                    row_vals.append(get_cell(cells, c, r, 0.0) if v is not None else 0.0)
            s274_rows.append(row_vals)

        # W294:Z303 — VLOOKUP key in W (23), 4 cols
        w294_rows: list[list[float]] = []
        for r in range(294, 304):
            row_vals = [
                get_cell(cells, 23, r),
                get_cell(cells, 24, r),
                get_cell(cells, 25, r),
                get_cell(cells, 26, r),
            ]
            w294_rows.append(row_vals)

        # S274:Z283 col Z is often not cached on disk for keys 2..10 (stored 0). Z285 = VLOOKUP uses W294 block Y/Z per key.
        for idx in range(1, len(s274_rows)):
            row = s274_rows[idx]
            z_val = float(row[7]) if isinstance(row[7], (int, float)) else 0.0
            try:
                key = int(float(row[0]))
            except (TypeError, ValueError):
                continue
            if z_val > 1e-9 or not (1 <= key <= 10):
                continue
            wk = w294_rows[key - 1]
            wx, wy, wz = wk[1], wk[2], wk[3]
            if wz < 1e-9:
                wz = float(s274_rows[0][7])
                wy = float(s274_rows[0][6])
                wx = float(s274_rows[0][5])
            base = list(s274_rows[0])
            base[0] = float(key)
            base[1], base[2] = row[1], row[2]
            base[3] = float(s274_rows[0][3])
            base[4] = float(s274_rows[0][4])
            base[5] = wx
            base[6] = wy
            base[7] = wz
            v0 = float(s274_rows[0][3])
            base[8] = v0 / 4.186 if v0 else float(s274_rows[0][8])
            s274_rows[idx] = base

    s274_path = out_dir / "S274_AA283.csv"
    with s274_path.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        for row in s274_rows:
            w.writerow(row)

    w294_path = out_dir / "W294_Z303.csv"
    with w294_path.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        for row in w294_rows:
            w.writerow(row)

    print(f"Wrote {s274_path}")
    print(f"Wrote {w294_path}")
    for i, row in enumerate(w294_rows, start=294):
        print(f"  row {i}: {row}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
