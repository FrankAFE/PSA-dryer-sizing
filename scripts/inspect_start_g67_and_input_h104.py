import zipfile
import shutil
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def show_cell(root, ref: str) -> None:
    c = root.find(f".//m:c[@r='{ref}']", NS)
    if c is None:
        print(ref, "missing")
        return
    f = c.find("m:f", NS)
    v = c.find("m:v", NS)
    print(ref, "f=", (f.text if f is not None else None), "v=", (v.text if v is not None else None), "t=", c.get("t"))


def main() -> None:
    src = Path(
        r"C:\Users\marketing01\OneDrive - AIRFILTER ENGINEERING (M) SDN BHD\Cursor\Dryer Sizing\VEHDD sizing simple 2011.xlsx"
    )
    tmp = Path(tempfile.gettempdir()) / "vehdd_inspect_cells.xlsx"
    shutil.copy2(src, tmp)
    z = zipfile.ZipFile(tmp)

    start_root = ET.fromstring(z.read("xl/worksheets/sheet2.xml"))  # start
    input_root = ET.fromstring(z.read("xl/worksheets/sheet3.xml"))  # input

    show_cell(start_root, "G67")
    show_cell(input_root, "H104")


if __name__ == "__main__":
    main()

