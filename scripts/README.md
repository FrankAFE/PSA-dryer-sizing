# Workbook → app data (no manual CSV editing)

`extract_excel_input_tables.py` pulls **input** sheet ranges from **`VEHDD sizing simple 2011.xlsx`** (repo root) and overwrites:

- `DryerSizingApp/data/W294_Z303.csv`
- `DryerSizingApp/data/S274_AA283.csv`

If Excel has the file open, the script copies the workbook to `%TEMP%` first (read-only), then reads the zip/XML.

Rows **275–283** on the sheet often store **0** for calculated columns; the script fills those from the **W294:Z303** block so `VLOOKUP(S272,…,8)` matches what Excel shows after full calculation.

```bash
python scripts/extract_excel_input_tables.py
python scripts/extract_excel_input_tables.py "D:\path\to\VEHDD sizing simple 2011.xlsx"
```

After running, rebuild the app so embedded resources pick up the new CSVs.
