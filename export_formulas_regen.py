"""
Export FORMULAS (not values) for the regen column so we can replicate the calculation in the app.
Run: python export_formulas_regen.py
Requires: VEHDD sizing simple 2011.xlsm in the same folder (workbook can be closed).

Use data_only=False and read_only=False so openpyxl returns formula strings, not cached values.
"""
import openpyxl
from pathlib import Path

EXCEL_PATH = Path(__file__).parent / "VEHDD sizing simple 2011.xlsm"
OUTPUT_FILE = Path(__file__).parent / "extracted" / "formulas_S86_T105_regen.txt"

def main():
    if not EXCEL_PATH.exists():
        print(f"Workbook not found: {EXCEL_PATH}")
        return
    # data_only=False => we want formula strings; read_only=False => formulas are available
    wb = openpyxl.load_workbook(EXCEL_PATH, data_only=False, read_only=False)
    ws = wb["input"]
    lines = []
    # S=col19, T=col20. Rows 86-105.
    for row in range(86, 106):
        c_s = ws.cell(row=row, column=19)
        c_t = ws.cell(row=row, column=20)
        s_val = c_s.value
        t_val = c_t.value
        # data_type 'f' = formula
        s_type = getattr(c_s, "data_type", None)
        t_type = getattr(c_t, "data_type", None)
        t_is_formula = isinstance(t_val, str) and t_val.startswith("=")
        lines.append(f"Row {row}: S{row}={s_val!r} (type={s_type})  T{row}={t_val!r} (type={t_type}, is_formula={t_is_formula})")
    wb.close()
    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT_FILE.write_text("\n".join(lines), encoding="utf-8")
    print(f"Written: {OUTPUT_FILE}")
    for line in lines:
        print(f"  {line}")
    if any("is_formula=True" in l for l in lines):
        print("\nFormulas found in column T - see file for full text.")
    else:
        print("\nNo formula strings in T (cells may be constants or xlsm stored values).")

if __name__ == "__main__":
    main()
