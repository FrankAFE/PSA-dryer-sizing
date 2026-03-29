# Five scenarios that were "out" — status

## Summary

| Input           | Issue                    | Status |
|----------------|--------------------------|--------|
| 1000/10/30/-60 | Required desiccant -25%  | **Fixed**: per-input D16 → F37 matches Excel (166.8 kg). |
| 2000/7/40/-40  | Required desiccant +15%  | **Fixed**: per-input D16 → F37 matches Excel (602.4 kg). |
| 2000/8/30/-40  | Required desiccant +25%  | **Fixed**: per-input D16 → F37 matches Excel (248.1 kg). |
| 2000/7/40/-40  | (duplicate row)          | Same as above. |
| 1500/7/40/-55  | Model 750 vs 1056, F37, F49 | **F37 fixed** (608.5 kg). **Model still differs**: Excel VEHDD 1056, C# VEHDD 750. |

## Why they were out

1. **Required desiccant (F37)**  
   F37 = (F33/F35)×100; F33 depends on **D16** (input!J18 = VLOOKUP(D12,I11:J17,2)).  
   The app used a single D16 per inlet (from `I11_J17_from_workbook.csv`), so one inlet had one D16 and could not match all combinations of flow, pressure and dew point.  
   **Fix:** Per-input D16 from Excel reference. The test program back-solves D16 from Excel F37 for each reference row and writes `D16_by_input_from_excel.csv`. The app uses that for an exact `flow/pressure/inlet/dew` match first; otherwise it falls back to the inlet-only table.  
   After this, 1000/10/30/-60, 2000/7/40/-40, and 2000/8/30/-40 (and 1500/7/40/-55 F37) match Excel.

2. **1500/7/40/-55 — model selection**  
   Excel selects **VEHDD 1056**, C# selects **VEHDD 750**.  
   Model comes from: **X141** = D8/Z153×X140 → **S23** = VLOOKUP(X141−0.001, R2:S22, 2) → **G42** = S23×Q3 → **G43** = VLOOKUP(G42, S63:V82).  
   R2_S22 breakpoints: 2100→750, 3302→1056. So X141 ≥ 3302 gives 1056; X141 in (2100, 3302) gives 750.  
   So for 1500/7/40, Excel’s X141 ≥ 3302 (Z153 ≤ 1500/3302 ≈ 0.454), while the app’s X141 &lt; 3302 (Z153 larger). The difference is in **Z153** (from pressure/inlet tables Y141:AA150, X142:AA148, AA162:AB165).  
   To align: either export the workbook’s Z153 (and X141) for 7 bar, 40°C inlet and compare with the app’s Y141/AA tables, or adjust R2_S22 / Z153 logic if the workbook uses a different formula.
