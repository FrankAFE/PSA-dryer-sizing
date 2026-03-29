# Summary: Full comparison CSV (100 cases + 10 Excel reference)

**File:** `Full_comparison_Excel_vs_App_reference.csv`  
**Total rows:** 111 (1 header + 10 Excel reference + 100 grid scenarios)  
**Grid:** flow 500–8000 m³/h (5 steps), 7 & 10 bar, inlet 20 & 40 °C, dew -25, -40, -50, -60, -70 °C

---

## 1. 100 grid scenarios (C# app results)

All 100 grid rows were run; C# outputs are in the `*_CSharp` columns.

### Model (C#) distribution
| Model     | Count |
|----------|-------|
| VEHDD 2833 | 32 |
| VEHDD 1230 | 11 |
| VEHDD 750  |  7 |
| VEHDD 1978 |  6 |
| VEHDD 1167 |  5 |
| VEHDD 65   |  5 |
| VEHDD 333  |  5 |
| VEHDD 917  |  4 |
| VEHDD 583  |  3 |
| VEHDD 50   |  3 |
| VEHDD 2217 |  3 |
| VEHDD 1361 |  3 |
| VEHDD 222  |  3 |
| VEHDD 1450 |  2 |
| VEHDD 2389 |  2 |
| VEHDD 464  |  2 |
| VEHDD 1056 |  2 |
| VEHDD 1556 |  2 |

### Key outputs (C#) over 100 cases
| Quantity        | Min   | Max    |
|-----------------|------|--------|
| RegenPeriod_h   | 2.22 | 6.07 h |
| AvgHeater kWh/h | 1.86 | 91.9   |
| AvgBlower kWh/h | —    | 15.04  |

(5 cases have zero flow/desiccant at -70 °C and are excluded from min where relevant.)

---

## 2. 10 Excel reference scenarios (Excel vs C#)

For these 10 rows the CSV has both Excel (workbook) and C# (app) values.

### Model match
- **8/10** same model (Excel = C#).
- **2/10** different model:
  - **2000/7/40/-40:** Excel VEHDD 1056, C# VEHDD 1230
  - **3000/8/38/-40:** Excel VEHDD 1056, C# VEHDD 1230  
  - **1500/7/40/-55:** Excel VEHDD 1056, C# VEHDD 1167

### Excel vs C# (typical pattern)
- **Regen (F84):** C# often higher (e.g. 3.74 vs 3.35, 4.96 vs 4.59 h).
- **AvgHeater (F87):** C# often higher (e.g. 1.65 vs 0.60, 7.26 vs 5.17 kWh/h).
- **AvgBlower (F88):** C# often higher (e.g. 0.41 vs 0.13, 2.59 vs 1.72 kWh/h).
- **Desiccant per vessel (F49):** Very close (e.g. 71.88 vs 71.90, 219.01 vs 219.00 kg).
- **Required desiccant (F37):** Some differences (e.g. 196.94 vs 157.60, 492.34 vs 393.90 kg) where model or logic differs.

Where the **model** differs (1056 vs 1230/1167), desiccant and heater/blower differ a lot because the app chose a different size from the exported S86/W105 data.

---

## 3. Conclusion

- **100 grid:** All 100 scenarios ran; C# results are in the CSV. Ranges: Regen 2.22–6.07 h, AvgHeater 1.86–91.9 kWh/h, AvgBlower up to 15.04 kWh/h; 18 distinct models selected.
- **10 with Excel:** 8/10 model match; 2/10 app selects a larger model (1230 or 1167 vs Excel 1056). When model matches, regen and average heater/blower are often higher in C# than in Excel; when model differs, gaps are larger.
- **Data source:** Lookup data (including S86_W105) was exported from **VEHDD sizing simple 2011.xlsx**. For exact Excel parity, keep exporting from that workbook after any change, then rebuild the app.
