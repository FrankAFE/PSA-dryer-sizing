"""Extract Excel formulas via COM (requires Excel installed)."""
import win32com.client
import os

path = os.path.abspath(r"C:\Users\marketing01\OneDrive - AIRFILTER ENGINEERING (M) SDN BHD\Cursor\Dryer Sizing\sizing software C-HDD-N 1st draft.xls")

xl = win32com.client.Dispatch("Excel.Application")
wb = xl.Workbooks.Open(path)

# Key cells for purge calculation - input sheet
# Rows 58-65: F58, F59, F60, F62, F63, F64, F65
# Also D58, D59, D60, D62, D63, D64, D65
# Row 32: mittl. Reg.-Luftbedarf (D32, F32) - might be in Spezi sheet

sheets_to_check = ["input", "Spezi-1", "Spezi-2 "]
cells_of_interest = [
    ("input", 58, 4), ("input", 58, 5), ("input", 58, 6),  # D58, E58, F58
    ("input", 59, 4), ("input", 59, 5), ("input", 59, 6),  # D59, E59, F59
    ("input", 60, 4), ("input", 60, 5), ("input", 60, 6),  # D60, E60, F60
    ("input", 62, 4), ("input", 62, 5), ("input", 62, 6),  # D62, E62, F62
    ("input", 63, 4), ("input", 63, 5), ("input", 63, 6),  # D63, E63, F63
    ("input", 64, 4), ("input", 64, 5), ("input", 64, 6),  # D64, E64, F64
    ("input", 65, 4), ("input", 65, 5), ("input", 65, 6),  # D65, E65, F65
    ("input", 28, 4), ("input", 28, 5), ("input", 28, 6),  # D28, E28, F28
    ("input", 11, 4), ("input", 11, 5), ("input", 11, 6),  # D11, F11 pressure
    ("input", 12, 4), ("input", 12, 5), ("input", 12, 6),  # D12, F12 temp
    ("input", 16, 4), ("input", 16, 5), ("input", 16, 6),  # D16, F16 load time
    ("input", 8, 4), ("input", 8, 5), ("input", 8, 6),    # D8, F8 flow
]

def col_letter(c):
    return chr(65 + c) if c < 26 else f"col{c}"

for sheet_name in ["input"]:
    try:
        sh = wb.Sheets(sheet_name)
    except:
        continue
    print(f"\n=== {sheet_name} - Formulas ===")
    for row in range(7, 70):
        for col in range(3, 7):  # D, E, F, G
            try:
                cell = sh.Cells(row + 1, col + 1)
                f = cell.Formula
                if f and str(f).strip().startswith("="):
                    print(f"  {col_letter(col)}{row+1}: {f}")
            except Exception as e:
                pass

wb.Close(False)
xl.Quit()
