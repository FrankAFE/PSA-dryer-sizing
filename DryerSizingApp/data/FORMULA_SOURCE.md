# Which Excel workbook the app replicates

The app replicates the **"VEHDD sizing simple 2011.xlsx"** (or .xlsm) **input sheet** formulas only. No other workbook or sheet is implemented.

## Model selection (100% from Excel formulas)

- **X141** = D8/Z153×X140 (capacity key; Z153 from pressure/inlet temp; X140 from W140, AB140).
- **S23** = VLOOKUP(X141−0.001, **R2:S22**, 2).
- **G42** = S23×Q3 (Q3=1).
- **G43** = VLOOKUP(G42, **S63:V82**, J42+1) with J42=1 (fixed cycle).

Tables **R2_S22.csv** and **S63_V82.csv** must be exported from that same workbook (`export_lookup_tables.py`). No step-up: the model is the one from this lookup only (same as the workbook formula).

## Water load F28

- **F28** = F27×MAX(D13,F13)/1000. **D13** = VLOOKUP(S272,S274:Z283,8). **F13** = row-13 chain (M20 from W294:Z303 when G42=0). **Data:** run `python scripts/extract_excel_input_tables.py` from repo root (copies xlsx to temp if open in Excel); refreshes **W294_Z303.csv** and **S274_AA283.csv** from the workbook.

## Thermal chain (F76, F77, F78, F80, F82, F84, F87, F88)

- **F76** = IF(D14>45, I76×1.2, I76); I76 = VLOOKUP(G43, **S86:T105**, 2) → from **S86_W105.csv** col 2.
- **F77**, **F78** = VLOOKUP(G43, S86:V105/W105) → S86_W105 cols 4 and 5.
- **F80** = F71/F78, **F81** = F72/F78×0.85, **F82** = F81+F80, **F84** = F82+0.25.
- **F87** = F76×F80/D15, **F88** = F77×F82/D15.

All lookup tables (D15_by_dewpoint, R29_lookup, R42_S49, U26_V41, S274_AA283, S2_W22, L41_N42, Y141_AA150, X142_AA148, AA162_AB165) must be exported from the **same** workbook.

## If your “Excel” reference is from another workbook

Some workbooks use a **different** model selection:

- **G42** = P28 = 'factor kalt'!F28
- **N28** = (D8/R28×8/D11/K30)−0.001
- **Q28** = VLOOKUP(N28/K41, **O2:R27**, J43+1)
- **G43** = Q28

That path uses **O2:R27** and **N28/K41**, not X141/R2:S22/S63:V82. The app does **not** implement that path. So if your reference (e.g. Excel_reference_scenarios.csv) was filled from such a workbook, model selection will not match until either:

1. You use **VEHDD sizing simple 2011** for both the app tables and the reference, or  
2. The app is extended to support the N28/O2:R27 path and the needed tables are exported.

## Pressure convention

The app expects **pressure in bar(a)** (absolute). If your Excel uses bar(g), convert (e.g. 7 bar(g) = 8 bar(a)) before comparing.
