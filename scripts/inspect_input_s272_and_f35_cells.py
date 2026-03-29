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
    tmp = Path(tempfile.gettempdir()) / "vehdd_inspect_f35.xlsx"
    shutil.copy2(src, tmp)
    z = zipfile.ZipFile(tmp)
    input_root = ET.fromstring(z.read("xl/worksheets/sheet3.xml"))  # input
    start_root = ET.fromstring(z.read("xl/worksheets/sheet2.xml"))  # start

    # S272 is used as key for cycle tables; F35 depends on Y285 etc.
    print("== input sheet3 ==")
    for ref in (
        "S272",
        "S274",
        "Y285",
        "F35",
        "O35",
        "O36",
        "O38",
        "M35",
        "N35",
        "G33",
        "P12",
        "P13",
        "B34",
        "M36",
        "N36",
        "D14",
        "F29",
        "F30",
        "O19",
        "O21",
        "F31",
        "F33",
        "L21",
        "D11",
        "D12",
        "D9",
        "L27",
        "F26",
        "F50",
        "F52",
    ):
        show_cell(input_root, ref)

    print("\n== start sheet1 ==")
    for ref in (
        "G16", "G21", "G23", "G25", "G27", "G29", "G33", "G40", "G42", "G44",
        "W142", "W143", "W144", "X140", "X141", "Z152", "Z153", "Z154", "S23", "G42", "G43",
        "AB142", "AB143", "AB144", "AB146", "AB147", "AB140"
    ):
        show_cell(start_root, ref)


if __name__ == "__main__":
    main()

