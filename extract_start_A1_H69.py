"""
Build start_A1_H69_cells.csv from extracted files (no need to open Excel).
Range: start sheet A1:H69.
Types: INPUT (user-editable), FORMULA (calculated), TEXT (label/unit/description).
Uses: extracted/formulas_start.txt, extracted/start_input_cells.txt
"""
import csv
import re
from pathlib import Path

EXTRACTED = Path(__file__).parent / "extracted"
FORMULAS_FILE = EXTRACTED / "formulas_start.txt"
INPUTS_FILE = EXTRACTED / "start_input_cells.txt"
OUTPUT_CSV = EXTRACTED / "start_A1_H69_cells.csv"

COLS_A_H = set("ABCDEFGH")


def row_of(coord):
    """Row number from coordinate e.g. G21 -> 21, D62 -> 62."""
    return int(re.sub(r"[^0-9]", "", coord) or "0")


def col_of(coord):
    """Column letter from coordinate e.g. G21 -> G."""
    return re.sub(r"[0-9]", "", coord).upper()


def in_range(coord):
    c = col_of(coord)
    r = row_of(coord)
    return c in COLS_A_H and 1 <= r <= 69


def parse_value(s):
    """Try numeric for INPUT classification."""
    s = (s or "").strip()
    try:
        return float(s.replace(",", "."))
    except ValueError:
        return None


def main():
    EXTRACTED.mkdir(exist_ok=True)

    # 1) Formulas in A1:H69
    formulas = {}  # coord -> formula string
    if FORMULAS_FILE.exists():
        with open(FORMULAS_FILE, "r", encoding="utf-8") as f:
            for line in f:
                line = line.rstrip()
                if not line or line.startswith("#"):
                    continue
                parts = line.split("\t", 1)
                coord = (parts[0] or "").strip()
                formula = (parts[1] or "").strip()
                if coord and in_range(coord):
                    formulas[coord] = formula

    # 2) Constants from start_input_cells (only A1:H69)
    constants = {}  # coord -> value
    if INPUTS_FILE.exists():
        with open(INPUTS_FILE, "r", encoding="utf-8") as f:
            for line in f:
                line = line.rstrip()
                if not line or line.startswith("#"):
                    continue
                parts = line.split("\t", 2)
                coord = (parts[0] or "").strip()
                if not coord or not in_range(coord):
                    continue
                if coord in formulas:
                    continue
                value = (parts[2] if len(parts) > 2 else "").strip()
                constants[coord] = value

    # 3) Classify constants: INPUT vs TEXT
    # INPUT = column G (value column), or column D with numeric value
    def cell_type(coord, value):
        if coord in formulas:
            return "FORMULA", formulas[coord]
        if coord not in constants:
            return None, None
        val = constants[coord]
        col = col_of(coord)
        num = parse_value(val)
        if col == "G":
            return "INPUT", val
        if col == "D" and num is not None:
            return "INPUT", val
        return "TEXT", val

    # 4) Build sorted list (row, then column)
    all_coords = sorted(set(formulas.keys()) | set(constants.keys()), key=lambda c: (row_of(c), col_of(c)))
    rows_out = []
    for coord in all_coords:
        typ, display = cell_type(coord, constants.get(coord))
        if typ is None:
            continue
        display_str = (display or "")[:300].replace("\n", " ").replace("\r", " ")
        rows_out.append((coord, typ, display_str))

    with open(OUTPUT_CSV, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Coordinate", "Type", "ValueOrFormula", "Notes"])
        for coord, typ, display in rows_out:
            w.writerow([coord, typ, display, ""])

    counts = {"INPUT": 0, "FORMULA": 0, "TEXT": 0}
    for _, typ, _ in rows_out:
        counts[typ] = counts.get(typ, 0) + 1

    print(f"Range start!A1:H69: {len(rows_out)} non-empty cells")
    print(f"  INPUT:   {counts['INPUT']}")
    print(f"  FORMULA: {counts['FORMULA']}")
    print(f"  TEXT:    {counts['TEXT']}")
    print(f"\nWritten: {OUTPUT_CSV}")


if __name__ == "__main__":
    main()
