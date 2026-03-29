# VEHDD dryer sizing (standalone app)

**Engineering rule:** VEHDD C# must follow **workbook formulas only** — no calibration hacks. See `DryerSizingApp/FORMULA_ONLY_POLICY.md` and `.cursor/rules/vehdd-formulas-only.mdc`.

The **Windows app** (`DryerSizingApp`) sizes **heated VEHDD** dryers **without any Excel workbook**. Calculations use:

- Psychrometrics (saturation moisture, nominal flow at catalog conditions)
- Embedded **product data** only (geometry per model, heater/blower table `S86_W105.csv`, curves `R42_S49`, `R29_F58`, `U26_V41`, `X21_Y28`, drying period vs dew point, etc.)

**Heated VEHDD** (`SizingEngine` → `StandaloneVehddEngine`) does **not** call Excel cell logic.

**Heatless HDD / C-HDD-N** still use their own dedicated engines (`HeatlessEngine`, `CHddnEngine`).

There is **no runtime dependency** on `VEHDD sizing simple 2011.xlsx` or any `.xlsx` file.

Optional script `scripts/extract_excel_input_tables.py` is **not** required to run the app; it was only for one-off data comparison.

## VEHDD: Excel workbook vs `SizingEngine` via COM (optional)

**`DryerSizingApp.Tests`** can batch-check your **VEHDD `.xlsx`** against **`SizingEngine`** using **Excel installed + COM** (only touches VEHDD code paths).

```text
dotnet run --project DryerSizingApp.Tests -c Release -- --prove-vehdd
```

If **`VEHDD sizing simple 2011.xlsx`** sits in your repo folder (same level as the `.sln`), the tool finds it automatically. Example with an explicit path:

```text
dotnet run --project DryerSizingApp.Tests -c Release -- --prove-vehdd "C:\Users\marketing01\OneDrive - AIRFILTER ENGINEERING (M) SDN BHD\Cursor\Dryer Sizing\VEHDD sizing simple 2011.xlsx"
dotnet run --project DryerSizingApp.Tests -c Release -- --prove-vehdd "C:\...\VEHDD sizing simple 2011.xlsx" "C:\path\scenarios.csv"
```

Or default workbook + CSV only:

```text
dotnet run --project DryerSizingApp.Tests -c Release -- --prove-vehdd "C:\path\scenarios.csv"
```

**Fill Excel columns into a comparison CSV** (e.g. `--gen50` output): drives the workbook once per row and writes all `*_Excel` fields from `input!`.

```text
dotnet run --project DryerSizingApp.Tests -c Release -- --fill-excel-csv "DryerSizingApp\data\Comparison_50cases_FAD500-5000_P6-10_Tin20-40_Dew-25to-70.csv" "C:\...\VEHDD sizing simple 2011.xlsx"
```

Omit the second argument if the default workbook filename is in the repo folder.

**Column stats** (Excel vs C# in the same CSV):  
`dotnet run --project DryerSizingApp.Tests -c Release -- --analyze-csv DryerSizingApp\data\Comparison_50cases_FAD500-5000_P6-10_Tin20-40_Dew-25to-70.csv`  
Mapping reference: `DryerSizingApp/data/COMPARISON_CSV_COLUMN_MAP.md`.

**If fill/extract fails or Excel hangs:** close the `.xlsx` in Excel first (the script opens its own hidden Excel). If you see **“UNABLE TO REFRESH” / linked workbook** warnings, use **Data → Edit Links** to break or fix links; the tool now opens with **“don’t update links”** to reduce prompts.

- Writes scenarios on **`input`**: `D8`/`F8` (FAD), `D9` (ref 20 °C), `D10`/`F10` (pressure bar a), `D11`/`F11`/`D12` (inlet °C), `D14` (dew magnitude), **`G19` = 1** (variable cycle, same as `ExcelInputSheet.FromInputs` / `--gen50`). If **`start`** exists: mirrors `G16`/`G21`/`G23`/`G25`/`G27`/`G30`/`G33`/`G49`/`G51`, **`G40` = 1**, **`G24` = 0**, **`G42` = 0**, **`G44` = 180**. (`G16` feeds `input!D12` when linked.) Without variable cycle + these flags, Excel often diverges from C# on `F37`, water load, `F80`–`F88`, `F99`/`F101`/`F102`.
- Reads **`input!`** `I7`, `G43`, `F37`, `F49`, `F35`, `F52`, `F50`, `F80`–`F88`, `F101`, `F102`.
- Default scenario grid is VEHDD-oriented (500–5000 m³/h, 6–10 bar, 20–40 °C, dews −25…−70); optional CSV columns **`flow`**, **`p_bar`**, **`tin_C`**, **`dew_C`**.
- Mismatches: **`DryerSizingApp/data/Vehdd_COM_vs_CSharp_Mismatches.csv`**.
