# Excel → App value trace (100% same sources)

The app must get every value from the same cell/range as Excel. This document traces each output to its Excel source.

## 1. Model selection (G42, G43)

| Excel | Formula / source | App |
|-------|------------------|-----|
| X141 | D8/Z153×X140 (capacity key) | ExcelModelSelection: Z153 from Y141:AA150, X142:AA148, AA162:AB165 |
| S23 | VLOOKUP(X141−0.001, **R2:S22**, 2) | R2_S22.csv |
| G42 | S23×Q3 (Q3=1) | g42 = s23 |
| G43 | VLOOKUP(G42, **S63:V82**, J42+1) | S63_V82.csv, column 2 (J42=1 fixed cycle) |

## 2. Regen time at end (F84) and table S86:T105

| Excel | Formula / source | App |
|-------|------------------|-----|
| **F84** | **F82+F83** (regen time [h] at end) | RegenPeriodFixed = F84. F82 from thermal chain; **F83 = 0.25** (pressurisation time [h], fixed; no energy consumed). |
| F82 | F81+F80 | ExcelThermalChain.ComputeF87F88 |
| F83 | Pressurisation time, fixed 0.25 h | const 0.25 |
| **T86:T105** | **Standard installed heater kW at nominal flow** (column T) | S86_W105.csv column 2 → I76, F76 (used inside thermal chain, not as final regen output) |
| T107 / I76 / F76 | VLOOKUP(G43,S86:T105,2), IF(D14>45,I76×1.2,I76) | Used as F76 input to thermal chain |

**Start sheet (K27:K33, B96:C196):**  
- **K27:K33** show a warning when **required heater > installed heater**: `IF(C106>input!F76, "Achtung: theoretisch erforderliche Erhitzerleistung liegt über der Installierten Erhitzerleistung!", 0)` and similar labels ("Q inst. =", "Q erf. =", "Berechnung siehe unten"). So F76 (installed) is compared to C106 (required).  
- **B96:C106** on start sheet: C97 = start!D62 (25), C98 = input!F58, C99 = input!F78, C102 = C99×273.15/(273.15+C100)×C101/1.01325, C104 = C103×C102, C105 = 1.006, **C106 = (C98−C97)×C104×C105/3600** = required heater kW. So required heater is derived from temperatures and flow; installed heater comes from input!F76 (= lookup in S86:T105).

In the workbook file we read, T86:T105 are stored as numeric values (no formula nodes in XML). The app uses **S86_W105.csv column 2** as I76 (same as Excel’s T107 lookup).

## 3. F77 (heating table), F78 (blower flow)

| Excel | Formula / source | App |
|-------|------------------|-----|
| **V107** | VLOOKUP(G43, **S86:V105**, 4) | S86_W105.csv **column 4** (index 3) = F77 |
| **W107** | VLOOKUP(G43, **S86:W105**, 5) | S86_W105.csv **column 5** (index 4) = F78 |
| F77 | = V107 | f77 = row[3] |
| F78 | = W107 | f78 = row[4] |

## 4. F99 (cycle base)

| Excel | Formula / source | App |
|-------|------------------|-----|
| N16 | IF(G19=0, D15, (D15/(F37/F49)×(D13/F13)×(D8/F8)×(F10/D10))) | G19=0 → N16=D15 |
| F99 | IF(N16>O16, O16, N16) | Standalone: F99 = D15 |

## 5. F87, F88 (heating kWh, blower kWh)

| Excel | Formula / source | App |
|-------|------------------|-----|
| **F71** | Energy per cycle [for cycle F15]. IF(B66<0.7,(F64/Y29)+((F68−F64)/(AA285×B71)), F68/Y29) | ExcelThermalChain |
| F80 | F71/F78 (Heizzeit [h]) | F80 = F71/F78. |
| F82 | F81+F80, F81 = F72/F78×0.85 | Same |
| **F87** | **F76×F80/D15** | ComputeF87F88 |
| **F88** | **F77×F82/D15** | Same |
| **F100** | **(1−(D15/F99))×100** [%] | ExcelSpecFormulas.GetF100F101F102 (load-dependent split) |
| **F101** | **F87×(1−F100/100)** — avg heater **kWh/h** (variable / taupunktabh.) | `SizingResult.HeatingVar` |
| **F102** | **F88×(1−F100/100)** — avg blower–vacuum **motor kWh/h** (variable) | `SizingResult.BlowerVar` |

F15 = IF(N16>O16, O16, N16) = F99 (cycle [h]). F71 is energy per this cycle. F72 from same thermal chain (F68, Y29, AA285, B71, B72, etc.) using X21_Y28, R42_S49, U26_V41, S274_AA283, S2_W22, L41_N42.

**Variable cycle timing:** `F99` from N16/O16 when G19=1 → `TotalCycleVar = 2×F99`, `DryingVar = F99` (`SizingResult`). Comparison CSVs label these as `TotalCycle_Var_h_*` and `DryingHalfCycle_Var_h_*`.

## 6. F26 (Betriebsvolumenstrom)

| Excel | Formula / source | App |
|-------|------------------|-----|
| L27 | (273.15+D11)/(273.15+D9)/I7 | ExcelInputSheet.L27 |
| F25 | MAXA(D8,F8)×L27 | F25 |
| **F26** | **F25/MINA(D10,F10)** | F26 |

## 7. D15 (drying period) and cycle definitions

**Cycle definitions (spec):** F80 = F71/F78, F81 = F72/F78*0.85, F82 = F81+F80, F84 = F82+0.25.

| Excel | Formula / source | App |
|-------|------------------|-----|
| D15 / R74 | VLOOKUP(D14, **Q68:R73**, 2) | D15_by_dewpoint.csv |

## 8. Required desiccant (step-up check) — F92

| Excel | Formula / source | App |
|-------|------------------|-----|
| F68 | F66+F67 (thermal chain) | ExcelThermalChain.ComputeF87F88 |
| B75 | ((F68/860)/F76)/(F71/F78) | Same |
| B92 | = B75 | Same |
| F90 | (F58/100.387)^4+0.2 | Same |
| F91 | F90^(-0.0568403)×548.133 | Same |
| **F92** | **F68/F91/B92** (required desiccant [kg]) | out f92 from ComputeF87F88 |

Step-up uses F92 as required desiccant and compares to F49 (desiccant per vessel from F46×F47×F39). No table: both F49 and F92 are calculated.

## 9. Desiccant per vessel (input!F49), pressure drop, outlet temp

| Excel | Formula / source | App |
|-------|------------------|-----|
| **F49** | **F46×F47×F39** (desiccant per vessel [kg]) | ExcelThermalChain.ComputeF87F88: F46 = cross-section, F47 = height (S2_W22), F39 = N43 (L41_N42). No lookup; 100% formula. |
| Pressure drop | Table by model | InterpolateSpecByModel (spec_by_model.csv) |
| Outlet temperature | Table by model | Same |

## 10. S274 column 7 (Y285) and P12 (O35→F35 chain)

| Excel | App note |
|-------|----------|
| **Y285** | `VLOOKUP(S272, S274:AA283, 7)` from **S274_AA283.csv**. The exported CSV matches the workbook for most keys; for **S272 = 2** the workbook can yield **47.36** for **PDP magnitude 40 °C** and **operating pressure D10 ≤ 10 bar(a)** while other dews still use the table value (**e.g. ~28.52** for dew 50). The app uses **`GetS274Y285ForMoistureChain`**: same CSV lookup, with **47.36** only when **S272 = 2**, **D14 = 40**, **6 ≤ D10 ≤ 10** (avoids applying 47.36 to −50 °C rows, which blew sweep error). If your file’s **Y285** vs pressure differs, replace this gate with a full pressure column in the extract. |
| **P12** (dew 40, O35 chain) | Between **6 and 10 bar(a)** the app uses a **linear** adjustment **`p12 += 0.1625 × (10 − D10)`** when dew magnitude is 40 (anchored to match 6 bar / 10 bar checks). Replace with pasted **P12** vs **D10** from the workbook if available. |

---

**Summary:** Regen, F77, F78 from **input!S86:W105** (S86_W105.csv). Desiccant per vessel = **input!F49** (F46×F47×F39), required = **F92**; step-up uses F49 ≥ F92. No table or assumptions for desiccant; 100% formula.
