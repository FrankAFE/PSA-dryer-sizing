"""
Export Excel lookup ranges to CSV for the STANDALONE C# app.
Reads the workbook with openpyxl only (no Excel app). Run with workbook CLOSED.

Usage:
  python export_lookup_tables.py
      -> uses "VEHDD sizing simple 2011.xlsm" in this folder
  python export_lookup_tables.py "C:/path/to/your/workbook.xlsx"
      -> uses the given workbook

Before running: Open the workbook in Excel, press Ctrl+Alt+F9 (recalc all), Save, then Close.
So that formula cells (e.g. S86:W105) have current values when we read with data_only=True.
"""
import openpyxl
from pathlib import Path
import csv
import sys

SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_WORKBOOK = SCRIPT_DIR / "VEHDD sizing simple 2011.xlsx"
OUTPUT_DIR = SCRIPT_DIR / "DryerSizingApp" / "data"

# F37 in Excel = (F28/F35)*100 — computed in app from formulas, no export.

# All ranges the standalone app needs (model selection + spec from input sheet)
# Formula replication: X141 = D8/Z153*X140; Z153 needs Y141:AA150, X142:AA148, AA162:AB165
# Thermal chain for F71,F72 -> F87,F88: Y29, S50, V42, AA285
RANGES = [
    ("input", "Q68:R73", "D15_by_dewpoint"),   # D15 = VLOOKUP(D14, Q68:R73, 2)
    ("input", "P27:R28", "R29_lookup"),        # R29 = VLOOKUP(G23, P27:R28, 3)
    ("input", "R2:S22", "R2_S22"),             # S23 = VLOOKUP(X141-0.001, R2:S22, 2)
    ("input", "S63:V82", "S63_V82"),           # G43 = VLOOKUP(G42, S63:V82, J42+1)
    # I76=T107=VLOOKUP(G43,S86:T105,2), F77=V107=col4, F78=W107=col5. Col2 must be regen [h].
    ("input", "S86:W105", "S86_W105"),         # Col1=I76 (regen), Col3=F77, Col4=F78
    ("input", "Y141:AA150", "Y141_AA150"),    # HLOOKUP for Z152, Z154 (Z153 chain)
    ("input", "X142:AA148", "X142_AA148"),     # VLOOKUP(W142/W143) -> Y149..AA150
    ("input", "AA162:AB165", "AA162_AB165"),  # AA166 = VLOOKUP(AB142,...) -> AB143
    ("input", "X21:Y28", "X21_Y28"),           # Y29 = VLOOKUP(D11, X21:Y28, 2)
    ("input", "R42:S49", "R42_S49"),           # S50 = VLOOKUP(D14, R42:S49, 2)
    ("input", "U26:V41", "U26_V41"),           # V42 = VLOOKUP(F35, U26:V41, 2)
    ("input", "S274:AA283", "S274_AA283"),     # AA285 = VLOOKUP(S272, S274:AA283, 9); S272=1 fixed
    ("input", "S2:W22", "S2_W22"),             # T23,U23,W23 = VLOOKUP(G43, S2:T22/W22); F45,F47,S107
    ("input", "L41:N42", "L41_N42"),            # M43,N43 = VLOOKUP(G23, L41:N42, 2/3); F39=N43
]

def main():
    excel_path = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_WORKBOOK
    if not excel_path.is_file():
        print("ERROR: Workbook not found.")
        print(f"  Expected: {excel_path}")
        print("  Either place the workbook there or run:")
        print(r'  python export_lookup_tables.py "C:\path\to\VEHDD sizing simple 2011.xlsm"')
        print("\nBefore export: Open workbook in Excel -> Ctrl+Alt+F9 (recalc) -> Save -> Close.")
        sys.exit(1)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    print(f"Loading {excel_path}...")
    wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)

    for sheet_name, range_str, base_name in RANGES:
        try:
            ws = wb[sheet_name]
            cells = list(ws[range_str])
            out_path = OUTPUT_DIR / f"{base_name}.csv"
            with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f)
                for row in cells:
                    w.writerow([c.value for c in row] if hasattr(row, '__iter__') and not isinstance(row, str) else [row])
            print(f"  {sheet_name}!{range_str} -> {out_path} ({len(cells)} rows)")
        except Exception as e:
            print(f"  Skip {sheet_name}!{range_str}: {e}")

    wb.close()
    print("Done. Rebuild the app so it embeds the new CSVs:")
    print("  dotnet build DryerSizingApp\\DryerSizingApp.csproj")

if __name__ == "__main__":
    main()
