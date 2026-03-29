"""
Extract structure and formulas from VEHDD sizing Excel workbook for migration to standalone app.
"""
import openpyxl
from pathlib import Path
import json

EXCEL_PATH = Path(__file__).parent / "VEHDD sizing simple 2011.xlsm"
OUTPUT_DIR = Path(__file__).parent / "extracted"

def main():
    OUTPUT_DIR.mkdir(exist_ok=True)
    print(f"Loading {EXCEL_PATH}...")
    wb = openpyxl.load_workbook(EXCEL_PATH, data_only=False, read_only=False)

    # 1. Sheet names
    sheets = wb.sheetnames
    print(f"\nSheets ({len(sheets)}): {sheets}")
    with open(OUTPUT_DIR / "sheets.txt", "w") as f:
        f.write("\n".join(sheets))

    # 2. Named ranges (if any)
    try:
        names = [(n.name, n.attr_text if hasattr(n, 'attr_text') else str(n)) for n in wb.defined_names.definedName]
        print(f"\nDefined names: {len(names)}")
        with open(OUTPUT_DIR / "named_ranges.txt", "w") as f:
            for name, ref in names:
                f.write(f"{name}\t{ref}\n")
    except Exception as e:
        print(f"Named ranges: {e}")

    # 3. Per-sheet: formulas and key cells
    all_formulas = {}
    for sheet_name in sheets:
        ws = wb[sheet_name]
        formulas = []
        values_sample = []
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formulas.append((cell.coordinate, cell.value))
                else:
                    if len(values_sample) < 50:  # sample of non-formula values
                        values_sample.append((cell.coordinate, cell.value))
        all_formulas[sheet_name] = formulas
        print(f"  {sheet_name}: {len(formulas)} formula cells, {len(values_sample)} value sample")
        with open(OUTPUT_DIR / f"formulas_{sheet_name.replace(' ', '_')}.txt", "w", encoding="utf-8") as f:
            for coord, formula in formulas:
                f.write(f"{coord}\t{formula}\n")
        with open(OUTPUT_DIR / f"values_{sheet_name.replace(' ', '_')}.txt", "w", encoding="utf-8") as f:
            for coord, val in values_sample[:200]:
                f.write(f"{coord}\t{val}\n")

    # 4. Summary counts
    total_formulas = sum(len(v) for v in all_formulas.values())
    print(f"\nTotal formula cells: {total_formulas}")
    with open(OUTPUT_DIR / "summary.json", "w") as f:
        json.dump({"sheets": sheets, "total_formulas": total_formulas, "per_sheet": {s: len(v) for s, v in all_formulas.items()}}, f, indent=2)

    wb.close()
    print(f"\nOutput written to {OUTPUT_DIR}")

if __name__ == "__main__":
    main()
