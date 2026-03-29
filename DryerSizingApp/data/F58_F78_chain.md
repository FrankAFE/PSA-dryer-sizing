# Excel thermal chain F58 → F78 (heating/cooling time)

---

## Formula parity (no artificial matching)

**The app must calculate exactly as the Excel sizing tool — formula-only. No back-calibrated lookups.**

- **Implemented as formulas in C#:** F58→F72, F80=F71/F78, F81=F72/F78×0.85, F82=F81+F80, F84=F82+0.25, F87=F76×F80/D15, F88=F77×F82/D15. F28 = F27×saturation(D11)/1000 (or Excel uses F27×MAXA(D13,F13)/1000 — need same source).
- **Currently from CSV (must equal workbook):** **F76, F77, F78** are read from `S86_W105.csv` (columns 2, 4, 5). In the workbook these are **S86:T105 col 2 (I76), S86:V105 col 4 (F77), S86:W105 col 5 (F78)**. If Excel **calculates** these cells with formulas, we must implement those formulas in C# instead of using a static table.
- **To get exact match:** (1) Export from the workbook the **formulas** for S86 columns T, V, W (or the calculated values for each model and confirm they are constants). (2) If F28 in Excel uses D13/F13, export D13/F13 logic or provide the lookup so we use the same. (3) Compare one scenario in Excel vs app (F58, S107, F69, F71, F72, F76, F77, F78, F80, F81, F82, F84); the first cell that differs is what to fix in code or data.

---

Compare these cells with the workbook to find the source of regen/heating time differences.

**Regen period (F84) difference:** App uses the literal Excel formulas F80=F71/F78, F81=F72/F78×0.85, F82=F81+F80, F84=F82+0.25. If App regen is higher than Excel/Spec, the cause is either (1) **F28** — Excel has F28=F27×MAXA(D13,F13)/1000; if your workbook D13/F13 differ from our embedded S274/W294 data, F28 and thus F71/F72 will differ; or (2) **F71/F72/F78** — compare in Excel for one scenario: F58, F59, F60, F61, F63, F64, F65, F66, F67, F68, F69, F71, F72, F76, F77, F78, F80, F81, F82, F84. The first cell that differs is the source.

## Inputs (from input sheet or lookups)

| Cell | Excel source | App |
|------|--------------|-----|
| **F28** | F27×MAXA(D13,F13)/1000; F27=F26×D15 | App: F27×saturation(D11)/1000 (Excel uses D13/F13; export from workbook to match) |
| **D14** | PDP dew point °C | input.D14 (dewpointC) |
| **D11** | Inlet temp °C | input.D11 |
| **D10** | Pressure bar(a) | input.D10 |
| **G23** | Ref temp (20°C) | input.G23 |
| **F76** | IF(D14>45, I76×1.2, I76); I76 = VLOOKUP(G43, S86:T105, 2) | ExcelSpecFormulas.GetF76 |
| **F77** | VLOOKUP(G43, S86:V105, 4) | S86_W105 col 4 |
| **F78** | VLOOKUP(G43, S86:W105, 5) blower flow [m³/h] | S86_W105 col 5 |

## Chain F58 → F72

| Cell | Excel formula | App (ExcelThermalChain) |
|------|----------------|-------------------------|
| **R29** | Lookup (ref temp / regen type) | GetR29(G23) → R29_lookup.csv col 3 (160) |
| **F58** | = R29 when valid; 0 if D14>70 | input.D14 > 70 ? 0 : r29 |
| **S50** | VLOOKUP(D14, R42:S49, 2) | VLookup(D14, R42_S49, 2) |
| **F59** | ROUND(S50, 1) | Math.Round(s50, 1) |
| **L63** | (D11-10) capped by (B60+5)=25 | min(D11-10, 25) |
| **F60** | (F59−L63)/LN((F58−L63)/(F58−F59)) | (f59−l63)/Log(denom60) |
| **F61** | (F58−B61)/LN((F58−B60)/(B61−B60)); B60=20, B61=60 (Excel value) | (f58−60)/Log(denom61) |
| **T23,U23,W23** | VLOOKUP(G43, S2:W22) | GetT23U23W23 → S2_W22 |
| **F45** | (T23−2×W23)+B45; B45=0 | (t23−2×w23)+0 |
| **F46** | F45²×0.785/1e6 [m²] | f45×f45×0.785/1e6 |
| **F47** | U23+B47; B47=0 | u23+0 |
| **F39** | N43 = VLOOKUP(G23, L41:N42, 2) | GetN43(G23) → L41_N42; else 0.755 |
| **F49** | F46×F47×F39 [kg desiccant] | f46×f47×f39 |
| **S107** | Vessel mass formula (F45, W23, F47, …) | ((f45+w23)*3.14*(f47+100)*w23*7.85/1e6 + …)×1.025 |
| **F63** | F49×0.25×(65−L63) + F49×0.25×(F58−65) | (f49×0.25×(65−l63)) + (f49×0.25×(f58−65)) |
| **F35/O35** | 19 when D10≤12.5 else 14 | input.D10≤12.5 ? 19 : 14 |
| **V42** | VLOOKUP(F35, U26:V41, 2) | VLookup(f35, U26_V41, 2); if ≤0 then 675 |
| **F64** | (F28×V42) + (F28×(65−L63)) | (f28×v42) + (f28×(65−l63)) |
| **F65** | S107×0.11×(F58−65)×1.775 + S107×0.11×(65−L63)×1.775 | Same |
| **F66** | F63+F64+F65 | f63+f64+f65 |
| **B67** | ROUND(F60×0.08, 0)−1 | Math.Round(f60×0.08, 0)−1 |
| **F67** | F66×B67/100 | f66×b67/100 |
| **F68** | F66+F67 (total regen energy) | f66+f67 |
| **B66** | F64/F68 | f64/f68 |
| **Y29** | VLOOKUP(D11, X21:Y28, 2) | VLookup(D11, X21_Y28, 2); if ≤0 then 31 |
| **S272** | Cycle index (1 = fixed) | 1 |
| **AA285** | VLOOKUP(S272, S274:AA283, 9) | VLookup(1, S274_AA283, 9); if ≤0 then 0.309 |
| **B71** | = F60 | f60 |
| **B72** | = F61 | f61 |
| **F71** | IF(B66<0.7, (F64/Y29)+((F68−F64)/(AA285×B71)), F68/Y29) | b66<0.7 ? (f64/y29)+((f68−f64)/(aa285×b71)) : f68/y29 |
| **F69** | S107×0.11×(F58−B61)×1.775 + F49×0.25×(F58−B61); B61=60 | Same |
| **F72** | F69/(AA285×B72) | f69/(aa285×b72) |

## Timing F80, F81, F82, F84

| Cell | Excel formula | App |
|------|----------------|-----|
| **F80** | F71/F78 (Heizzeit [h]) | F71/F78 |
| **F81** | F72/F78×0.85 | (F72/F78)×0.85 |
| **F82** | F81+F80 | f81+f80 |
| **F83** | 0.25 (pressurisation) | 0.25 |
| **F84** | F82+F83 | f82+0.25 |

## Outputs F87, F88

| Cell | Excel formula | App |
|------|----------------|-----|
| **F87** | F76×F80/D15 | f76×f80/d15 |
| **F88** | F77×F82/D15 | f77×f82/d15 |

## Where to compare in Excel

1. For a given case (e.g. 5000/9/30/-70, model 2389), note **D8, D10, D11, D14, D15** and **G43**.
2. In the workbook, read **F58, F59, F60, F61, F63, F64, F65, F66, F67, F68, F69, F71, F72** and **F76, F77, F78, F80, F81, F82, F84, F87, F88**.
3. Run the app with the same inputs and use the **thermal chain diagnostic** (see test output or API `ComputeF87F88(..., diag)`).
4. Compare cell-by-cell; the first mismatch is the likely cause of heating/cooling time differences.
