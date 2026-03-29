"""
Build start_inputs.csv from extracted start_input_cells.txt.
You can edit the CSV in Excel or a text editor: add Label, Unit, Include, Notes.
Re-run extract_start_inputs.py then this script to refresh Value/RowHidden from Excel;
your Label, Unit, Include, Notes columns are preserved.
"""
import csv
from pathlib import Path

EXTRACTED = Path(__file__).parent / "extracted"
INPUT_TXT = EXTRACTED / "start_input_cells.txt"
OUTPUT_CSV = EXTRACTED / "start_inputs.csv"


def main():
    rows = []
    with open(INPUT_TXT, "r", encoding="utf-8") as f:
        for line in f:
            line = line.rstrip("\n\r")
            if not line or line.startswith("#"):
                continue
            parts = line.split("\t", 2)  # coord, row_hidden, value (rest)
            coord = (parts[0] or "").strip()
            row_hidden = (parts[1] or "").strip()
            value = (parts[2] if len(parts) > 2 else "").strip()
            rows.append((coord, row_hidden, value))

    # Keep existing comments if CSV already exists
    existing = {}
    if OUTPUT_CSV.exists():
        with open(OUTPUT_CSV, "r", encoding="utf-8-sig") as f:
            r = csv.DictReader(f)
            for row in r:
                coord = (row.get("Coordinate") or "").strip()
                if not coord:
                    continue
                existing[coord] = {
                    "Label": row.get("Label", "").strip(),
                    "Unit": row.get("Unit", "").strip(),
                    "Include": row.get("Include", "").strip(),
                    "Notes": row.get("Notes", "").strip(),
                }

    with open(OUTPUT_CSV, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Coordinate", "RowHidden", "Value", "Label", "Unit", "Include", "Notes"])
        for coord, row_hidden, value in rows:
            prev = existing.get(coord, {})
            w.writerow([
                coord,
                row_hidden,
                value,
                prev.get("Label", ""),
                prev.get("Unit", ""),
                prev.get("Include", ""),
                prev.get("Notes", ""),
            ])

    print(f"Written {len(rows)} rows to {OUTPUT_CSV}")
    print("Edit the CSV: fill Label, Unit, Include (1/0), Notes. Re-run this script to refresh Value from Excel without losing your comments.")


if __name__ == "__main__":
    main()
