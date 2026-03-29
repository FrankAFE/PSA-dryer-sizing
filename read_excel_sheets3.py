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

# start sheet - F13=flow, F16=pressure, F17=temp, F20=dew point (from labels)
sh_start = wb.sheet_by_name('start')
print("=== START sheet - value cells (F col) rows 13-25 ===")
for r in [12,15,16,17,19,20,24]:
    lbl = read_cell(sh_start, f'B{r+1}') or ''
    val = read_cell(sh_start, f'F{r+1}')
    print(f"  Row {r+1} B={lbl[:35] if lbl else ''} F={val}")

# input - find dew point cell
sh_input = wb.sheet_by_name('input')
print("\n=== INPUT - search for dew point / Taupunkt ===")
for r in range(min(50, sh_input.nrows)):
    for c in range(min(5, sh_input.ncols)):
        try:
            v = str(sh_input.cell_value(r, c) or '')
            if 'taupunkt' in v.lower() or 'dew' in v.lower() or 'rF' in v:
                col_letter = chr(65+c) if c<26 else ''
                print(f"  Row {r+1} col {c}: {v[:50]}")
        except: pass

# D15 might be dew point (from reference K30 uses D12>35, D15)
print("\n=== INPUT D13-D20 values ===")
for r in range(12, 21):
    v = read_cell(sh_input, f'D{r+1}')
    lbl = read_cell(sh_input, f'A{r+1}') or read_cell(sh_input, f'B{r+1}') or ''
    print(f"  D{r+1}: {v}  (label: {str(lbl)[:40]})")
