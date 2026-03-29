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
    tmp = Path(tempfile.gettempdir()) / "vehdd_find_cells.xlsx"
    shutil.copy2(src, tmp)
    z = zipfile.ZipFile(tmp)

    refs = {"X141", "Z153", "S23", "G43", "W142", "AB142"}
    for name in z.namelist():
        if not name.startswith("xl/worksheets/sheet") or not name.endswith(".xml"):
            continue
        root = ET.fromstring(z.read(name))
        found = []
        for r in refs:
            c = root.find(f".//m:c[@r='{r}']", NS)
            if c is not None:
                f = c.find("m:f", NS)
                v = c.find("m:v", NS)
                found.append((r, f.text if f is not None else None, v.text if v is not None else None))
        if found:
            print(name)
            for r, f, v in found:
                print(" ", r, "f=", f, "v=", v)


if __name__ == "__main__":
    main()

