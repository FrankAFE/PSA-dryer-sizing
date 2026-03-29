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

print("=== ALL SHEET NAMES ===")
for i, name in enumerate(wb.sheet_names()):
    print(f"  {i}: {name}")

# Input sheet cells (from EXCEL_PURGE_REFERENCE: D8=flow, D16=desiccant, D12 used for dew/temp)
sh_input = wb.sheet_by_name('input')
sh_start = wb.sheet_by_name('start')
sh_angebot = wb.sheet_by_name('Angebot') if 'Angebot' in wb.sheet_names() else None
sh_offer = wb.sheet_by_name('offer')

print("\n=== INPUT SHEET - Key cells (D8, D10, D11, D12) ===")
for ref in ['D8', 'D10', 'D11', 'D12']:
    val = read_cell(sh_input, ref)
    print(f"  {ref}: {val}")

# From reference: flow=D8, D16=desiccant, G43=model index
print("\n=== INPUT - Additional (flow, desiccant, model) ===")
print(f"  D8 (flow): {read_cell(sh_input, 'D8')}")
print(f"  D16 (desiccant): {read_cell(sh_input, 'D16')}")
print(f"  G43 (model): {read_cell(sh_input, 'G43')}")

# Check row labels near D10, D11, D12 to identify pressure, temp, dew point
print("\n=== INPUT - Row labels (cols A-C) for rows 8-16 ===")
for r in [7,9,10,11,12,15]:  # 0-indexed for rows 8,10,11,12,16
    row_vals = []
    for c in range(5):
        try:
            v = sh_input.cell_value(r, c)
            if v: row_vals.append(str(v)[:40])
        except: pass
    print(f"  Row {r+1}: {row_vals}")

# Angebot / offer - purge fixed, purge variable
print("\n=== ANGEBOT / OFFER - Purge cells ===")
for name in ['Angebot', 'offer']:
    try:
        sh = wb.sheet_by_name(name)
        for ref in ['D23', 'F23', 'D18', 'F18', 'D20', 'D21']:
            v = read_cell(sh, ref)
            if v is not None and str(v).strip():
                print(f"  {name} {ref}: {v}")
    except: pass

# Check if Angebot K-MT exists
for n in wb.sheet_names():
    if 'K-MT' in n or 'KEN' in n:
        print(f"  Found sheet: {n}")
        sh = wb.sheet_by_name(n)
        print(f"    D23: {read_cell(sh, 'D23')}, F23: {read_cell(sh, 'F23')}")
