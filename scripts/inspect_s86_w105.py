import zipfile
import shutil
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def main() -> None:
    src = Path(
        r"C:\Users\marketing01\OneDrive - AIRFILTER ENGINEERING (M) SDN BHD\Cursor\Dryer Sizing\VEHDD sizing simple 2011.xlsx"
    )
    tmp = Path(tempfile.gettempdir()) / "vehdd_inspect.xlsx"
    shutil.copy2(src, tmp)
    z = zipfile.ZipFile(tmp)
    root = ET.fromstring(z.read("xl/worksheets/sheet3.xml"))

    refs = ["S86", "T86", "U86", "V86", "W86", "S90", "T90", "U90", "V90", "W90"]
    for ref in refs:
        c = root.find(f".//m:c[@r='{ref}']", NS)
        if c is None:
            print(ref, "missing")
            continue
        f = c.find("m:f", NS)
        v = c.find("m:v", NS)
        print(ref, "f=", (f.text if f is not None else None), "v=", (v.text if v is not None else None), "t=", c.get("t"))


if __name__ == "__main__":
    main()

