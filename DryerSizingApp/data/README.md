# Data for standalone app (no Excel at runtime)

The app is **fully standalone**. It never runs or connects to Excel.

**Formula parity:** The app must calculate exactly as the Excel sizing tool. Lookup tables (e.g. S86_W105) must be **exported from the workbook** — do not calibrate or back-calculate values to force a match. If the workbook uses formulas to compute S86:T, V, W, export the resulting values or we implement those formulas in C#.

## Distribution: no extra files

All lookup data is **embedded in the .exe**. You can send only:

- **VEHDD-Dryer-Sizing.exe** (or the whole publish output folder if not single-file),

and it will run. No CSV files or data folder need to be sent.

## How the embedded data is updated (development only)

The CSVs in this folder are compiled into the app as embedded resources. To refresh them from the Excel workbook (with the workbook **closed**), run from the project root:

```bash
python export_lookup_tables.py
```

Then rebuild the app. The script uses **openpyxl** only (no Excel app). It writes into this `data` folder; the next build embeds the new content.

## Files embedded in the app

| File | Source | Purpose |
|------|--------|--------|
| **D15_by_dewpoint.csv** | input!Q68:R73 | D15 (drying period) by dew point |
| **R2_S22.csv** | input!R2:S22 | Capacity key → S23 for model selection |
| **S63_V82.csv** | input!S63:V82 | G42 → model number (G43) |
| **S86_W105.csv** | input!S86:W105 | Col1 = I76 (F76 base), col3 = F77, col5 = F78 (blower flow). Export from workbook; do not calibrate. |
| **spec_by_model.csv** | Excel export only (no manual rows) | Used only for desiccant, pressure drop, outlet temp by model (VLOOKUP/interpolation over exported rows). Regen, heating, blower come 100% from Excel formulas (F76, F77, F78, F87, F88). |
