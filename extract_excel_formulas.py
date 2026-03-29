"""Extract formulas and values from C-HDD-N sizing Excel."""
import xlrd

path = r"C:\Users\marketing01\OneDrive - AIRFILTER ENGINEERING (M) SDN BHD\Cursor\Dryer Sizing\sizing software C-HDD-N 1st draft.xls"
wb = xlrd.open_workbook(path, formatting_info=True)

print("Sheets:", wb.sheet_names())

# Focus on 'input' sheet - key rows for purge: 58-65, 28-32
for sheet_name in ['input']:
    try:
        sh = wb.sheet_by_name(sheet_name)
    except:
        continue
    print(f"\n=== Sheet: {sheet_name} - Key cells D&E&F cols, rows 55-70 ===")
    for row in range(54, min(70, sh.nrows)):
        for col in [3, 4, 5]:  # D, E, F
            cell = sh.cell(row, col)
            col_letter = chr(65 + col)
            cell_ref = f"{col_letter}{row+1}"
            # Check for formula - xlrd stores in different ways
            formula_str = getattr(cell, 'formula', None) or getattr(cell, 'formula_text', None)
            if formula_str:
                print(f"  {cell_ref}: FORMULA = {formula_str}")
            elif cell.ctype != 0 or (cell.ctype == 2 and cell.value != 0):
                print(f"  {cell_ref}: {cell.value} (ctype={cell.ctype})")
