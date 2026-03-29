import zipfile
import shutil
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def get_shared_strings(z: zipfile.ZipFile):
    try:
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    out = []
    for si in root.findall("m:si", NS):
        # shared string can be <t> or rich text <r><t>
        texts = []
        t = si.find("m:t", NS)
        if t is not None and t.text is not None:
            texts.append(t.text)
        for r in si.findall("m:r", NS):
            rt = r.find("m:t", NS)
            if rt is not None and rt.text is not None:
                texts.append(rt.text)
        out.append("".join(texts))
    return out


def main() -> None:
    src = Path(
        r"C:\Users\marketing01\OneDrive - AIRFILTER ENGINEERING (M) SDN BHD\Cursor\Dryer Sizing\VEHDD sizing simple 2011.xlsx"
    )
    tmp = Path(tempfile.gettempdir()) / "vehdd_shared_strings.xlsx"
    shutil.copy2(src, tmp)
    z = zipfile.ZipFile(tmp)
    sst = get_shared_strings(z)
    for idx in (1852, 593):
        if 0 <= idx < len(sst):
            print(idx, repr(sst[idx]))
        else:
            print(idx, "out of range (count=", len(sst), ")")


if __name__ == "__main__":
    main()

