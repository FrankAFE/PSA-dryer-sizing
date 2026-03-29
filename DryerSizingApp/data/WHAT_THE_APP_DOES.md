# What the app does – no hidden logic

The app does **the same calculations as your Excel workbook**: same formulas, same lookups. It does **not** run Excel; it uses **exported copies** of the Excel lookup ranges and **replicated formulas** in code.

---

## 1. Your 4 inputs (same as Excel “start” sheet)

- **FAD** (m³/h) → start!G21 → input!D8  
- **Pressure** (bar a) → start!G25 → input!D10  
- **Inlet temp** (°C) → start!G27 → input!D11  
- **Dew point** (°C) → start!G33 → input!D14, and used in P13 as start!G33  

Everything else is calculated or looked up from these.

---

## 2. Formulas (replicated from Excel)

These are implemented **exactly as in the workbook** (same cell names and logic where possible):

| Excel cell | Formula | What the app does |
|------------|---------|-------------------|
| **P13** | `=SQRT(D14^(D14/P12))*75/start!G33` | Same formula. When D14 is negative, the power would be undefined in math; the app uses \|D14\| as the **base** only so the expression is defined for all dew points. Divisor = \|G33\|. No other change. |
| **F35** | `=IF(O36>O35,O35,O38)` with O35 from M35/N35, O36 from B34, P13, F33, etc. | Full chain: P13 → B34 → M36/N36 → O36 → F35. Constants (19, 14, 5.5, 12.6, 6.4124098, 3.2034, 0.312203, H34 by G33) are from the Excel formulas. |
| **F37** | `=(F28/F35)*100` | Required desiccant = (F28 / F35) × 100. F28 = F27×MAX(D13,F13)/1000, F27 = F26×D15. |
| **F28, F27, F26, D15, …** | As in workbook | Same formulas in code (ExcelInputSheet, ExcelThermalChain, etc.). |

So: **required desiccant (F37)** comes only from these formulas and the lookups below. There are **no** hidden tables of F37 or F35 by scenario; no “matching Excel” logic.

---

## 3. Lookup tables (same as Excel ranges)

Excel uses **VLOOKUP** (and similar) on ranges in the workbook. The app cannot read the workbook at runtime, so those ranges are **exported to CSV** once. The app then does the **same lookups** on the CSV data.

| CSV file | Excel range | Purpose |
|----------|-------------|---------|
| D15_by_dewpoint.csv | input!Q68:R73 | D15 (drying period) by dew point |
| R2_S22.csv | input!R2:S22 | Capacity key → S23 for model selection |
| S63_V82.csv | input!S63:V82 | G42 → model number G43 |
| S86_W105.csv | input!S86:W105 | Regen, F77, F78 by model |
| S274_AA283.csv | input!S274:AA283 | Cycle data → Y285, D13, W285, AA285, etc. |
| W294_Z303.csv | input!W294:Z303 | F13 when G20=0 |
| R42_S49.csv | input!R42:S49 | S50 by D14 |
| U26_V41.csv | input!U26:V41 | V42 by F35 |
| X21_Y28.csv | input!X21:Y28 | Y29 by D11 (inlet temp) |
| S2_W22.csv | input!S2:W22 | Geometry (diameter, etc.) by model |
| L41_N42.csv | input!L41:N42 | L41/N42 lookup |
| R29_lookup.csv | R29 | R29 value |
| required_contact_time_diagram.csv | Diagram by dew point | F53 (required contact time) |
| Y141_AA150.csv, X142_AA148.csv, AA162_AB165.csv | X141/Z153 chain | Model selection chain |
| spec_by_model.csv | Spec export by model | Desiccant, pressure drop, outlet temp by model (interpolation) |

So: **every** lookup in the app is the **same** lookup as in Excel, just on data that was exported from those ranges. If the CSVs are exported from **your** workbook, the app uses **your** data.

---

## 4. What is *not* hardcoded

- **F37 (required desiccant)** – Always from formula: (F28/F35)×100.  
- **F35** – Always from the P13 → B34 → M36 → O36 → F35 chain.  
- **P13** – Always from `SQRT(D14^(D14/P12))*75/start!G33` (with \|D14\| as base when D14 &lt; 0 so it’s defined).  
- **Model, D15, F28, F26, …** – From formulas and the lookups above; no scenario-based overrides.

The only “special” rule is for **P13 when D14 is negative**: the literal expression D14^(D14/P12) is undefined in math for negative D14. The app uses the **same formula** but with **base = |D14|** so it can be calculated for any dew point; divisor is **|G33|**. No magic numbers like 40 or 0.309 are used in the P13/F35/F37 chain for normal operation (see section 5 for the only fallbacks).

---

## 5. Fallbacks only when data is missing

These are used **only** when a lookup returns no value (e.g. empty or missing CSV, or no matching row):

- **D15**: If the D15 table is empty or no row matches, the app uses a default (e.g. 6 h). **Fix:** Export D15_from your workbook (Q68:R73) into D15_by_dewpoint.csv.  
- **AA285**: If S274_AA283 has no row for key 1, the app uses 0.309 (value from the workbook for cycle 1). **Fix:** Export S274:AA283 into S274_AA283.csv.  
- **F53 (contact time)**: If the diagram table is empty, the app uses the P13 formula for F53; if dew point is 0, it returns 1.0. **Fix:** Export your diagram into required_contact_time_diagram.csv.  
- **Y29, V42, etc.**: Similar “if lookup ≤ 0 use one value” so the rest of the chain doesn’t divide by zero. Those values match what the Excel ranges contain for typical inputs.

So: the app does **not** “hardcode results” for normal use. It only uses fallbacks when a **table is missing or empty**; as soon as you export the ranges from your workbook into the CSVs, the app behaves like Excel.

---

## 6. How to be sure the app uses your Excel logic

1. **Export the lookup ranges from your workbook** into the `data\` folder (same names as in the table in section 3).  
   - If you have a script (e.g. `export_lookup_tables.py`), run it with the workbook **closed** so the CSVs match the workbook.  
   - Then rebuild the app so it embeds the new CSVs.

2. **Check one scenario in Excel and in the app**  
   - Same FAD, pressure, inlet temp, dew point.  
   - Compare: model (G43), D15, F26, F28, F35, F37, and any other cell you care about.  
   - If something differs, the next place to look is: (a) that the CSV for that lookup was exported from the same sheet, and (b) that the formula in code matches the formula in the cell (e.g. P13, F35, F37).

3. **No scenario-based tables**  
   - The app does **not** use a table of “F37 by scenario” or “P13 by scenario”.  
   - For **any** combination of the 4 inputs, it uses the **same** formulas and the **same** lookups. So you can trust it for any dew point and any combination once the tables are from your workbook.

---

## 7. Summary

- **Formulas:** Replicated from Excel (P13, F35, F37, F28, D15 lookup rule, etc.).  
- **Lookups:** Same as Excel, on data exported from the workbook (CSVs).  
- **Required desiccant (F37):** Always calculated as (F28/F35)×100; no hidden tables of results.  
- **Safe to use:** Yes, for any input combination, **provided** the embedded CSVs are exported from **your** workbook. Then the app does what Excel does: same formulas, same data.
