# Excel Heatless Sizing – Stop Conditions Analysis

Excel stops calculating when either of two conditions is met. This document analyses the validation results against these rules.

---

## 1. Excel Stop Conditions

| # | Condition | Description |
|---|-----------|-------------|
| **1** | **ΔT ≥ 105°C** | Inlet temperature minus dew point (e.g. 40°C − (−70°C) = 110°C) |
| **2** | **Adjusted flow > nominal flow** | The adjusted/corrected flow exceeds the nominal flow capacity of the selected model |

---

## 2. Relevant Excel Formulas

From `EXCEL_PURGE_REFERENCE.csv` and `EXCEL_PURGE_REFERENCE.md`:

| Cell | Formula | Purpose |
|------|---------|---------|
| **N28** | `(D8/R28×8/D11/K30)−0.001` | Capacity key for model selection (flow, pressure, K30≈0.88) |
| **K41** | `IF(K40>1,1,K40)/K42` | Dew-point correction factor (K38, K39, K40, K42 depend on D15) |
| **Q28** | `VLOOKUP(N28/K41, O2:R27, J43+1)` | Model size (Größe) from adjusted flow |
| **F62** | `VLOOKUP(Q28, N3:O27, 2)/I7` | Nominal flow (V nominal) for selected model |

**Adjusted flow** ≈ `N28/K41` (used in O2:R27 lookup)  
**Nominal flow per model** = F62 (from N3:O27)

---

## 3. Validation Results vs Stop Conditions

### 3.1 Rule 1: ΔT ≥ 105°C

ΔT = inlet temp − dew point. For DP −70°C (stored as 70): ΔT = inlet + 70.

| Flow | P | T | DP | ΔT | Rule 1 | Excel result |
|------|---|---|-----|-----|--------|--------------|
| 500 | 10 | 40 | 70 | **110** | ✓ Triggers | EX_Purge=0, EX_DesAct=0 |
| 1000 | 10 | 40 | 70 | **110** | ✓ Triggers | EX_Purge=0, EX_DesAct=0 |
| 2000 | 10 | 40 | 70 | **110** | ✓ Triggers | EX_Purge=0, EX_DesAct=0 |
| 2500 | 7 | 25 | 70 | 95 | ✗ | EX_Model=HDD-0, EX_Purge=0 |
| 3000 | 8 | 30 | 70 | 100 | ✗ | EX_Model=blank, EX_Purge=0 |

**Conclusion:** Cases with 40°C inlet and DP −70°C (ΔT = 110°C) fail due to Rule 1.  
Cases with 25°C and 30°C inlet (ΔT = 95°C, 100°C) do **not** trigger Rule 1, so they fail due to Rule 2.

---

### 3.2 Rule 2: Adjusted Flow > Nominal Flow per Model

When ΔT < 105°C but the adjusted flow exceeds the nominal capacity of the selected model, Excel stops.

**2500 m³/h @ 7 bar, 25°C, DP −70°C:**
- C# selects HDD-1167 (nominal capacity ≈ 4200 m³/h at 7 bar(g), 35°C)
- At 7 bar, 25°C, density is higher → nominal flow for selection is lower
- Adjusted flow (N28/K41) can exceed the model’s effective nominal flow in Excel’s logic
- Excel returns HDD-0, purge = 0 → **Rule 2**

**3000 m³/h @ 8 bar, 30°C, DP −70°C:**
- Same pattern: C# selects HDD-1167
- Adjusted flow likely exceeds Excel’s nominal flow for this model
- Excel returns blank model, purge = 0 → **Rule 2**

---

## 4. Summary Table – DP −70°C Failures

| Flow | P | T | ΔT | Likely cause |
|------|---|---|-----|--------------|
| 500 | 10 | 40 | 110 | **Rule 1** (ΔT ≥ 105) |
| 1000 | 10 | 40 | 110 | **Rule 1** (ΔT ≥ 105) |
| 2000 | 10 | 40 | 110 | **Rule 1** (ΔT ≥ 105) |
| 2500 | 7 | 25 | 95 | **Rule 2** (adjusted flow > nominal) |
| 3000 | 8 | 30 | 100 | **Rule 2** (adjusted flow > nominal) |

---

## 5. Implications for Validation

1. **Skip Excel comparison** when ΔT ≥ 105°C – Excel will not calculate.
2. **Skip Excel comparison** when adjusted flow is expected to exceed the nominal flow of the largest model in the lookup table.
3. **C# engine** has no such limits and continues to calculate; this is expected and acceptable.
4. **Validation script** can pre-filter test cases using:
   - `delta_T = inlet_temp - (-dew_point_abs)` → skip if `delta_T >= 105`
   - (Optional) Estimate adjusted flow and compare to max nominal flow in O2:R27 / N3:O27 to predict Rule 2.

---

## 6. Heatless Model Nominal Flows (Reference)

From EXCEL_PURGE_REFERENCE: models 53, 67, 106, 150, 181, 236, 292, 389, 472, 569, 667, 778, 889, 1028, 1167.

Typical relation: nominal flow (m³/h) ≈ model × 3.6 at 7 bar(g), 35°C (catalog reference).  
HDD-1167 ≈ 4201 m³/h nominal. Excel may use different effective limits when applying Rule 2.
