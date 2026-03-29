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
    tmp = Path(tempfile.gettempdir()) / "vehdd_angebot.xlsx"
    shutil.copy2(src, tmp)
    z = zipfile.ZipFile(tmp)
    root = ET.fromstring(z.read("xl/worksheets/sheet5.xml"))  # Angebot
    offer_root = ET.fromstring(z.read("xl/worksheets/sheet6.xml"))  # Offer
    dampf_root = ET.fromstring(z.read("xl/worksheets/sheet19.xml"))  # Dampfwerte

    def show(label: str, sheet_root, ref: str) -> None:
        c = sheet_root.find(f".//m:c[@r='{ref}']", NS)
        if c is None:
            print(label, ref, "missing")
            return
        f = c.find("m:f", NS)
        v = c.find("m:v", NS)
        print(label, ref, "f=", (f.text if f is not None else None), "v=", (v.text if v is not None else None))

    for ref in ("F31", "F32"):
        show("Angebot", root, ref)
        show("Offer", offer_root, ref)
    show("Dampfwerte", dampf_root, "D6")


if __name__ == "__main__":
    main()

