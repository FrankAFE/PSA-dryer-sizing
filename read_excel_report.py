import xlrd

path = r"c:\Users\marketing01\OneDrive - AIRFILTER ENGINEERING (M) SDN BHD\Cursor\Dryer Sizing\sizing software C-HDD-N 1st draft.xls"
wb = xlrd.open_workbook(path)

def col_to_idx(col):
    idx = 0
    for c in col.upper():
        idx = idx * 26 + (ord(c) - ord('A') + 1)
    return idx - 1

def read_cell(sheet, cell_ref):
    col_letter = ''.join(c for c in cell_ref if c.isalpha())
    row_str = ''.join(c for c in cell_ref if c.isdigit())
    col = col_to_idx(col_letter)
    row = int(row_str) - 1
    try:
        return sheet.cell_value(row, col)
    except:
        return None

print("=" * 70)
print("EXCEL WORKBOOK: sizing software C-HDD-N 1st draft.xls")
print("=" * 70)

print("\n--- SHEET NAMES ---")
for i, name in enumerate(wb.sheet_names()):
    print(f"  {i}: {name}")

print("\n--- INPUT SHEET: cells D8, D10, D11, D12 ---")
sh_input = wb.sheet_by_name('input')
for ref in ['D8', 'D10', 'D11', 'D12']:
    val = read_cell(sh_input, ref)
    print(f"  {ref}: {val}")

print("\n--- MODEL OUTPUT (G43) ---")
for name in wb.sheet_names():
    try:
        sh = wb.sheet_by_name(name)
        v = read_cell(sh, 'G43')
        if v is not None and str(v).strip() != '':
            print(f"  {name} G43: {v}")
    except: pass

print("\n" + "=" * 70)
print("CELL MAPPING (which cells contain each parameter)")
print("=" * 70)
print("""
  FLOW:           input D8  (=15.0)  [Volumenstrom Eintritt / inlet flow]
                  start F13 (=15.0)  [1.) inlet flow]
                  offer D20 (=15.0)  [volume flow rate at inlet]

  PRESSURE:       input D10 (=20.0) [bez. auf 1 bar - pressure reference]
                  input D11 (=10.0) [Betriebsdruck absolut / operating pressure]
                  start F16 (=10.0) [3.) working pressure]
                  offer A25  [operating pressure label]

  TEMP:           input D12 (=40.0) [Eintrittstemperatur / inlet temp]
                  start F17 (=40.0) [4.) inlet temp]
                  offer A23  [operating temperature]

  DEW POINT:      input D15 (=60.0) [Drucktaupunkt / pressure dew point]
                  start F20 (=60.0) [5.) pressure dew point]
                  offer A26  [pressure dew point label]

  MODEL:          input G43 (=7.0)  [model index / Berechnung]

  PURGE FIXED:    Angebot D23 (=40.0)  [fixed purge m3/h]
                  offer D23 (=40.0)

  PURGE VARIABLE: Angebot F23 (=40.0)  [variable purge m3/h]
                  offer F23 (=40.0)

  DESICCANT:      input D16 (=5.0)   [Beladungszeit / VLOOKUP result - cycle/desiccant]
                  offer A41, A42     [type of desiccant, desiccant per vessel]
""")
print("=" * 70)
