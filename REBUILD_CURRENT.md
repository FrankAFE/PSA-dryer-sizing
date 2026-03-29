# You must run the CURRENT build (not an old exe)

## How to know you are on the current build

After you run a calculation, the result text shows at the top:

**Build: 2025-02-24 15:30** (example — this is the date/time of the last build)

- If that **date/time is today** (and you just rebuilt), you are running the current exe.
- If that **date/time is from days ago**, you are still running an **old exe**. The app is not using the code you have open.

---

## What to do when the Build date is old

1. Close the app and close Visual Studio / Cursor.
2. In File Explorer, go to your solution folder and **delete** these 4 folders:
   - `DryerSizingApp\bin`
   - `DryerSizingApp\obj`
   - `DryerSizingApp.Tests\bin`
   - `DryerSizingApp.Tests\obj`
3. Open the solution again and choose **Build → Rebuild Solution**.
4. Run the app (F5). Run a calculation and check the **Build:** line again — it must show **today’s** date and a recent time.

---

## No manual “matching” — use what Excel does

- **F37 (required desiccant)** must come **only from Excel**: run `export_lookup_tables.py` with the workbook, set `F37_RANGE` in that script to the **exact range** that **input!F37** uses in the workbook, then rebuild. Do **not** edit `F37_by_dewpoint.csv` by hand to “match” individual cases.
- All other values (model selection, F26, regen, etc.) are from **Excel formulas** replicated in the app. We do not add one-off fixes or guessed values to make single cases match.
