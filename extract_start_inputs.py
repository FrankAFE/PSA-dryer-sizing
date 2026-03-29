"""
Extract ALL cells from sheet 'start' including HIDDEN ROWS.
Identifies input cells (constants) vs formulas and marks which are in hidden rows.
"""
import openpyxl
from pathlib import Path

EXCEL_PATH = Path(__file__).parent / "VEHDD sizing simple 2011.xlsm"
OUTPUT_DIR = Path(__file__).parent / "extracted"

SHEET_NAME = "start"


def main():
    OUTPUT_DIR.mkdir(exist_ok=True)
    print(f"Loading {EXCEL_PATH}...")
    wb = openpyxl.load_workbook(EXCEL_PATH, data_only=False, read_only=False)
    ws = wb[SHEET_NAME]

    # 1) Find all hidden row numbers (1-based in openpyxl)
    hidden_rows = set()
    for row_num, dim in ws.row_dimensions.items():
        if getattr(dim, "hidden", False):
            hidden_rows.add(row_num)
    hidden_rows_sorted = sorted(hidden_rows)
    print(f"\nHidden rows on '{SHEET_NAME}': {len(hidden_rows)} rows -> {hidden_rows_sorted}")

    with open(OUTPUT_DIR / "start_hidden_rows.txt", "w") as f:
        f.write(f"# Sheet: {SHEET_NAME}\n")
        f.write(f"# Hidden row count: {len(hidden_rows)}\n")
        f.write("RowNumbers:\n")
        f.write(", ".join(map(str, hidden_rows_sorted)) + "\n")

    # 2) Iterate ALL rows (including hidden) and collect every non-empty cell
    all_cells = []       # (row, col, coord, is_hidden, is_formula, value_or_formula)
    input_cells = []     # same but only constants (no formula) → potential inputs
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            row_num = cell.row
            is_hidden = row_num in hidden_rows
            is_formula = isinstance(cell.value, str) and cell.value.startswith("=")
            coord = cell.coordinate
            val = cell.value
            entry = (row_num, cell.column, coord, is_hidden, is_formula, val)
            all_cells.append(entry)
            if not is_formula:
                input_cells.append(entry)

    print(f"Total non-empty cells (including hidden rows): {len(all_cells)}")
    print(f"Potential INPUT cells (constants, no formula): {len(input_cells)}")
    input_in_hidden = [e for e in input_cells if e[3]]
    print(f"  -> of which in HIDDEN rows: {len(input_in_hidden)}")

    # 3) Write full list: coord, row_hidden, type, value
    with open(OUTPUT_DIR / "start_all_cells.txt", "w", encoding="utf-8") as f:
        f.write(f"# Sheet: {SHEET_NAME} – ALL cells (including hidden rows)\n")
        f.write("# Column: Coordinate\tRowHidden\tType\tValueOrFormula\n")
        for row_num, col, coord, is_hidden, is_formula, val in all_cells:
            row_mark = "HIDDEN" if is_hidden else ""
            typ = "FORMULA" if is_formula else "VALUE"
            val_str = str(val).replace("\n", " ").replace("\r", " ")[:500]
            f.write(f"{coord}\t{row_mark}\t{typ}\t{val_str}\n")

    # 4) Write input-only list (constants), with HIDDEN marker so you don't miss them
    with open(OUTPUT_DIR / "start_input_cells.txt", "w", encoding="utf-8") as f:
        f.write(f"# Sheet: {SHEET_NAME} – INPUT cells only (constants, including in HIDDEN rows)\n")
        f.write("# Coordinate\tRowHidden\tValue\n")
        for row_num, col, coord, is_hidden, is_formula, val in input_cells:
            row_mark = "HIDDEN" if is_hidden else ""
            val_str = str(val).replace("\n", " ").replace("\r", " ")[:500]
            f.write(f"{coord}\t{row_mark}\t{val_str}\n")

    wb.close()
    print(f"\nOutput written to {OUTPUT_DIR}:")
    print("  start_hidden_rows.txt   – list of hidden row numbers")
    print("  start_all_cells.txt     – every non-empty cell (HIDDEN marker, formula vs value)")
    print("  start_input_cells.txt   – only constants (inputs), including from hidden rows")


if __name__ == "__main__":
    main()
