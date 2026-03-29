# Heatless validation – where everything is

One place to see folders, files, and what runs what. No name changes from this map.

---

## What the table actually tells you

**Heatless_Excel_vs_CSharp.csv** – plain meaning:

| What you see | What it means |
|--------------|----------------|
| **CSharp_Path** = C-HDD-N or HDD | Which family C# picked for that row (C-HDD-N or HDD). |
| **Model_CSharp** | The exact model C# chose (e.g. C-HDD-N-45, HDD-106). |
| **Model_Excel_SamePath** = "N/A (Excel HDD required)" | We don’t have an Excel result for that path. So we do **not** show an Excel C-HDD-N value next to C# HDD (we never compare C-HDD-N with HDD). |
| **Model_Excel_SamePath** = "N/A (Excel C-HDD-N required)" | Same idea: no Excel C-HDD-N result for that row, so we don’t fake a comparison. |
| **Compare_Valid** = No | For this row we are **not** doing a comparison (no Excel same-path data). So you **cannot** say “C# is wrong” from this row. |
| **Compare_Valid** = Yes | We have Excel from the same path as C#; you can compare Model_CSharp to Model_Excel_SamePath and treat a mismatch as a real fail. |

So: **all "No"** in Compare_Valid just means “no Excel same-path data yet.” Run `run_heatless_excel_compare.py` to fill **Heatless_Excel_values.csv** with Excel models; then run HeatlessCompare again. Rows where C# and Excel use the same path (both C-HDD-N or both HDD) will then show the Excel model and Compare_Valid = Yes where they match.

---

## Folders (under `Cursor\Dryer Sizing`)

| Folder | Purpose |
|--------|--------|
| **Dryer Sizing** | Project root. Run scripts and `dotnet` from here. |
| **Dryer Sizing\DryerSizingApp** | C# app (heatless logic used by validation). |
| **Dryer Sizing\DryerSizingApp\data** | **All heatless validation CSVs live here.** |
| **Dryer Sizing\HeatlessCompare** | C# console project that runs the validation and writes the comparison CSV. |

---

## Validation CSV files (all in `DryerSizingApp\data`)

| File name | Who writes it | Purpose |
|-----------|----------------|--------|
| **Heatless_Excel_values.csv** | `run_heatless_excel_compare.py` | Excel results: Input, Model_Excel, PurgeFixed_Excel, PurgeVar_Excel. Optional; if missing, comparison shows "—" / N/A for Excel. |
| **Heatless_Excel_vs_CSharp.csv** | `HeatlessCompare` (dotnet run) | **The validation result.** C# runs scenarios, reads Excel from Heatless_Excel_values.csv, writes this file. |

No other CSV names are used for this heatless validation. Nothing writes to a different folder for this flow.

---

## How to run validation

1. **Optional – get Excel into the comparison**  
   From project root:
   ```bash
   python run_heatless_excel_compare.py
   ```
   Writes: `DryerSizingApp\data\Heatless_Excel_values.csv`

2. **Run comparison**  
   From project root:
   ```bash
   dotnet run --project HeatlessCompare
   ```
   Reads: `DryerSizingApp\data\Heatless_Excel_values.csv` (if present)  
   Writes: `DryerSizingApp\data\Heatless_Excel_vs_CSharp.csv`

---

## Columns in `Heatless_Excel_vs_CSharp.csv`

| Column | Meaning |
|--------|--------|
| Input | flow/pressure/inlet_C/dew_C (e.g. 150/10/40/-70) |
| flow, pressure, inlet_C, dew_C | Same inputs as numbers |
| CSharp_Path | Either **C-HDD-N** or **HDD** (what C# selected). |
| Model_Excel_SamePath | Excel model **only when same path as C#**. If C# is HDD and Excel has only C-HDD-N, this is "N/A (Excel HDD required)" so we never compare C-HDD-N to HDD. |
| Model_CSharp | Model(s) chosen by C#. |
| Compare_Valid | **Yes** = same path (C-HDD-N vs C-HDD-N or HDD vs HDD). **No** = different path or no Excel data; do not treat as pass/fail. |
| Desiccant_CSharp, Velocity_CSharp, Contact_CSharp, PurgeFixed_CSharp, PurgeVar_CSharp | C# values. |

---

## Rule

We never compare C# C-HDD-N to Excel HDD, or C# HDD to Excel C-HDD-N.  
`Model_Excel_SamePath` and `Compare_Valid` enforce that in this file.
