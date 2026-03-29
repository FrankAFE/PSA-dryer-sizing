import zipfile
import shutil
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def get_cell(root, ref: str):
    c = root.find(f".//m:c[@r='{ref}']", NS)
    if c is None:
        return None, None, None
    f = c.find("m:f", NS)
    v = c.find("m:v", NS)
    return c.get("t"), (f.text if f is not None else None), (v.text if v is not None else None)


def show(root, ref: str):
    t, f, v = get_cell(root, ref)
    print(f"{ref}\tt={t}\tf={f}\tv={v}")


def main() -> None:
    src = Path(
        r"C:\Users\marketing01\OneDrive - AIRFILTER ENGINEERING (M) SDN BHD\Cursor\Dryer Sizing\VEHDD sizing simple 2011.xlsx"
    )
    tmp = Path(tempfile.gettempdir()) / "vehdd_inspect_start_pressure.xlsx"
    shutil.copy2(src, tmp)
    z = zipfile.ZipFile(tmp)

    # workbook: start = sheet2, input = sheet3
    start_root = ET.fromstring(z.read("xl/worksheets/sheet2.xml"))
    input_root = ET.fromstring(z.read("xl/worksheets/sheet3.xml"))

    print("== start sheet (sheet2) around pressure ==")
    for ref in ("F24", "G24", "H24", "F25", "G25", "H25", "F26", "G26", "H26", "F27", "G27", "H27"):
        show(start_root, ref)

    print("\n== input sheet (sheet3) key pressure cells ==")
    for ref in ("D10", "F10", "W142", "W143", "W144"):
        show(input_root, ref)


if __name__ == "__main__":
    main()

