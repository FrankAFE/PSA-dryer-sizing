import zipfile
import shutil
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def main() -> None:
    src = Path(
        r"C:\Users\marketing01\OneDrive - AIRFILTER ENGINEERING (M) SDN BHD\Cursor\Dryer Sizing\VEHDD sizing simple 2011.xlsx"
    )
    tmp = Path(tempfile.gettempdir()) / "vehdd_list_sheets.xlsx"
    shutil.copy2(src, tmp)
    z = zipfile.ZipFile(tmp)

    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    id_to_target = {}
    for r in rels.findall("rel:Relationship", NS):
        id_to_target[r.get("Id")] = r.get("Target")

    for s in wb.findall(".//m:sheets/m:sheet", NS):
        name = s.get("name")
        sheet_id = s.get("sheetId")
        rid = s.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        target = id_to_target.get(rid)
        print(f"{sheet_id}\t{name}\t{rid}\t{target}")


if __name__ == "__main__":
    main()

