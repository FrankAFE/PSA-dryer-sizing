# 100% Excel formula replication – no calibration

**Rule:** The app must use the **exact same formulas** as Excel. No calibrated factors, no heuristics. If parameters change, Excel and app stay in sync because both use the same logic.

---

## What to remove (current “calibration” code)

- **RequiredDesiccantKg(f26, d15, dewpointC)** with factors 0.22, 0.28, 0.33, 0.38, 0.30 – **delete or replace** with Excel-based calculation.
- **Desiccant step-up loop** (step to next model while model desiccant < required) – **replace** with Excel’s model selection only (no separate “required desiccant” check unless it exists in Excel).
- **maxFadRatio** (1.8) cap on step-up – **remove**; model comes only from Excel’s G43 chain.
- Any other magic numbers or “factor” logic that does not appear in the workbook.

---

## Excel model selection (implement exactly)

From `formulas_input.txt`:

1. **X141** = `D8/Z153*X140`  
   - Capacity key for sizing. **Not** raw FAD; corrected by Z153 and X140.

2. **Z153** = `Z154-(Z154-Z152)*W144`  
   - Depends on: W144 = W143-D10, W143 = W142+0.5, W142 = ROUND(D10-0.5,-0.1)  
   - Z152 = +(AB146*AB144)+AA152, Z154 = +(AB147*AB144)+AA154  
   - AA152, AA154 from HLOOKUP(AB143,Y141:AA149,9) and HLOOKUP(AB143,Y141:AA150,10)  
   - AB142 = IF(D11<30,30,D11), AB143 = AA166, AB144 = (AB143-AB142), AB146, AB147 from formulas with X146,X147, AB137, etc.  
   - So Z153 depends on **pressure D10**, **inlet temp D11**, and lookup tables (Y141:AA150, etc.).  
   - Need to export any ranges referenced here (e.g. Y141:AA150, X142:AA148, etc.) and implement the full chain.

3. **X140** = `MINA(W140,AB140)`  
   - W140 = IF(W142>11,0,1), AB140 = IF(AB142>40,0,1).  
   - So X140 is 0 or 1 depending on pressure and inlet temp.

4. **S23** = `VLOOKUP(X141-0.001, R2:S22, 2)`  
   - Already have R2_S22; key must be **X141**, not D8.

5. **G42** = `S23*Q3`  
   - Q3 = 1 (or from sheet); so G42 = S23.

6. **G43** = `T83` = `VLOOKUP(G42, S63:V82, J42+1)`  
   - Already have S63_V82. Need **J42** (column index). J42 from formulas_input: need to find.

7. **J42** = `IF(C43>3,3,C43)` → column index 1, 2, or 3 for VLOOKUP(G42, S63:V82, J42+1). C43 from D43 = (1-(X141/V23))+0.00001 (and possibly other logic). So G43 uses column 2, 3, or 4.

8. **F99** (total cycle / drying) = `IF(N16>O16,O16,N16)`  
   - N16 = `IF(G19=0,D15,(D15/(F37/F49)*(D13/F13)*(D8/F8)*(F10/D10)))`  
   - O16: search formulas_input for O16.  
   - So F99 is formula-driven, not just D15.

8. **F76, F77, F78, F87, F88, F101, F102, …**  
   - All from formulas in input sheet (F76 = IF(D14>45,I76*1.2,I76), I76 = T107 = VLOOKUP(G43,S86:T105,2), etc.).  
   - Implement the full chain; no “interpolation” or single-row spec unless that is exactly what Excel uses.

---

## Implementation order

1. **Export all ranges** referenced in the X141/Z153/S23/G42/G43 chain (Y141:AA150, X142:AA148, AA162:AB165).
2. **Implement in C#** in dependency order:  
   W142, AB142, W140, AB140, X140 → Z152, Z154, W144 → Z153 → X141 → S23 → G42 → G43.  
   F76, F77, F78, F99 are in ExcelSpecFormulas; F87, F88 still need F71/F72 thermal chain.
3. **Remove** RequiredDesiccantKg factor logic, desiccant step-up, and maxFadRatio from the app.
4. **Use only** Excel-derived tables + replicated formulas for model and all spec outputs.

---

## Next step (concrete)

**Step 1 – Export ranges for model selection (Z153 → X141)**

- Add to `export_lookup_tables.py` and run it (workbook closed):
  - `input!Y141:AA150` → `Y141_AA150.csv` (for HLOOKUP in Z152, Z154)
  - `input!X142:AA148` → `X142_AA148.csv` (feeds Y149/Y150/AA149/AA150 via VLOOKUP(W142/W143,…))
  - `input!AA162:AB165` → `AA162_AB165.csv` (for AA166 → AB143)
- Embed the new CSVs in the app (DryerSizingApp.csproj).

**Step 2 – Implement Excel model selection in C#**

- Add a class (e.g. `ExcelModelSelection`) that implements in order:
  1. W142 = ROUND(D10−0.5, −0.1), W143 = ROUND(W142+0.5, −0.1), W144 = W143−D10  
  2. AB142 = D11&lt;30 ? 30 : D11, AB143 = VLOOKUP(AB142, AA162:AB165, 2), AB144 = AB143−AB142  
  3. Load Y141:AA150 and X142:AA148; compute Y149,Z149,AA149 from VLOOKUP(W142, X142:AA148, 2..4); Y150,Z150,AA150 from VLOOKUP(W143, …)  
  4. Y152 = HLOOKUP(AB142, Y141:AA149, 9), AA152 = HLOOKUP(AB143, Y141:AA149, 9)  
  5. Y154 = HLOOKUP(AB142, Y141:AA150, 10), AA154 = HLOOKUP(AB143, Y141:AA150, 10)  
  6. AB146 = (Y152−AA152)/5, AB147 = (Y154−AA154)/5  
  7. Z152 = (AB146×AB144)+AA152, Z154 = (AB147×AB144)+AA154  
  8. Z153 = Z154−(Z154−Z152)×W144  
  9. W140 = (W142>11)?0:1, AB140 = (AB142>40)?0:1, X140 = MIN(W140, AB140)  
  10. X141 = D8/Z153×X140  
  11. S23 = VLOOKUP(X141−0.001, R2:S22, 2), G42 = S23×1, G43 = VLOOKUP(G42, S63:V82, J42+1) with J42 from C43/D43
- In `SizingEngine.Calculate`, replace the current model block with a call to this class (using only these formulas and the exported tables).

**Step 3 – Remove calibration**

- Delete or bypass `RequiredDesiccantKg`, the desiccant step-up loop, and `maxFadRatio` in `SizingEngine` and `LookupTables`.

After Step 1–3, model selection will follow Excel 100%. Then repeat the same idea for F99/N16/O16 and for the spec chain (F76, F77, …).

---

## References

- `extracted/formulas_input.txt` – cell formulas.
- Export script: add any missing ranges for Z153, N16, O16, F99, and spec chain.
- App: replace `SizingEngine` / `LookupTables` / `ExcelTables` logic with the above chain.

No calibration; only Excel formulas and exported data.
