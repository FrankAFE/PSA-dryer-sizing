import xlrd

path = r"c:\Users\marketing01\OneDrive - AIRFILTER ENGINEERING (M) SDN BHD\Cursor\Dryer Sizing\sizing software C-HDD-N 1st draft.xls"
wb = xlrd.open_workbook(path)

print("=== SHEET NAMES ===")
for i, name in enumerate(wb.sheet_names()):
    print(f"  {i}: {name}")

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

# Find input sheet (input, start, or first sheet)
input_sheet = None
for name in ['input', 'start', 'Input', 'Start']:
    try:
        input_sheet = wb.sheet_by_name(name)
        input_sheet_name = name
        break
    except xlrd.XLRDError:
        pass
if input_sheet is None:
    input_sheet = wb.sheet_by_index(0)
    input_sheet_name = wb.sheet_names()[0]

print("\n=== INPUT SHEET:", input_sheet_name, "===")
for ref in ['D8', 'D10', 'D11', 'D12']:
    val = read_cell(input_sheet, ref)
    print(f"  {ref}: {val}")

# Scan for model output (G43 or similar) - check all sheets
print("\n=== SCANNING FOR MODEL / OUTPUT CELLS ===")
keywords = ['flow', 'pressure', 'temp', 'dew', 'model', 'purge', 'desiccant', 'fixed', 'variable']
for sheet_idx in range(wb.nsheets):
    sh = wb.sheet_by_index(sheet_idx)
    for row in range(min(sh.nrows, 80)):
        for col in range(min(sh.ncols, 30)):
            try:
                val = sh.cell_value(row, col)
                if val is None or val == '':
                    continue
                s = str(val).lower()
                for kw in keywords:
                    if kw in s:
                        col_letter = chr(65 + col) if col < 26 else chr(64 + col//26) + chr(65 + col%26)
                        cell_ref = f"{col_letter}{row+1}"
                        print(f"  {sh.name} {cell_ref}: {val[:60]}")
                        break
            except:
                pass

# Read G43 from sheets that might have model output
print("\n=== G43 / MODEL OUTPUT CELLS ===")
for sheet_idx in range(wb.nsheets):
    sh = wb.sheet_by_index(sheet_idx)
    val = read_cell(sh, 'G43')
    if val is not None and val != '':
        print(f"  {sh.name} G43: {val}")
