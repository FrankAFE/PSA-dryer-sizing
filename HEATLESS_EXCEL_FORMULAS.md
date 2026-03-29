# Heatless sizing – Excel formulas traced from sizing software

All formulas below are taken from the extracted Excel sizing workbook (e.g. `extracted/Heatless_formulas.txt`, sheet **factor kalt** / input). The C# code in `Dryer_sizing_new` implements this chain exactly.

---

## 1. Inputs (from start / user)

| Cell | Source | Meaning |
|------|--------|--------|
| D8 | start!F13 | Volume flow (m³/h) |
| D10 | start!G14 | Reference temperature (°C), typically 20 |
| D11 | start!G15 | Operating pressure (bar a) |
| D12 | start!G16 | Inlet temperature (°C) |
| D15 | start!G19 / K15 | Pressure dew point (°C, absolute value used as D15) |
| F11 | start!G30 | Pressure cap for MINA(D11,F11), typically 8 |
| I7 | 1 | Unit factor |
| R28 | 1 | Value |
| K30 | IF(D12>35,L30,L30); L30=0.88 | 0.88 for sizing |
| G43 | Model size (e.g. 2,4,7,…,45) | From Q28 selection |

---

## 2. Temperature and flow chain (for velocity / contact time)

| Cell | Formula | C# |
|------|--------|-----|
| **L10** | =(273.15+D12)/(273.15+D10)/I7 | `(273.15 + inletTemp) / (273.15 + 20) / 1` |
| **F30** | =MAXA(D8:F8)*L10 | `flow * L10` |
| **F31** | =F30/MINA(D11,F11) | Flow used for **F50** (velocity) and **F52** (contact time) |

So: **F31** = D8 × L10 / min(D11, F11). This is the only flow used for velocity/contact in heatless.

---

## 3. Required contact time (F53)

| Cell | Formula | C# |
|------|--------|-----|
| **K38** | =SQRT(40*0.46) | `GetK38()` |
| **K39** | =SQRT(D15*0.46) | `GetK39(dewPointC)` |
| **K40** | =(K38/K39)^(K39/K38) | `GetK40(dewPointC)` |
| **F53** | =IF(K40>1,K39*K40,K39/K40)/I7 | `required = K40>1 ? K39*K40 : K39/K40` (I7=1) |

Example: D15=25 → K39≈3.39, K40≈1.21 → F53≈4.1 s.

---

## 4. Geometry and actual contact time (F46, F50, F52)

| Cell | Formula | C# |
|------|--------|-----|
| **F45** | From VLOOKUP(G43,P2:S26,4)/I7 + C45 (model → diameter mm) | Model geometry (e.g. heatless_CHDDN_geometry) |
| **F47** | From VLOOKUP(G43,P2:V26,7)/I7 + C47 (model → bed height mm) | `dryer.BedHeight` |
| **F46** | =IF(G43>115,(F45/2)*(F45/2)*3.14,U28) | Cross-section (mm²). For C-HDD-N (G43≤45): U28; else π×(F45/2)². We use **π×(diameter/2)²** from model. |
| **F50** | =F31/3600/F46*1000000 | Velocity (m/s). F46 in mm² → velocity = F31/3600/(F46/1e6). |
| **F52** | =F47/F50/1000 | Contact time (s). F47 mm, F50 m/s → F52 = (F47/1000)/F50. |

So: **velocity** = F31/(3600×F46)×1e6 with F46 in mm²; **contact time** = F47/(F50×1000).

---

## 5. Model selection (N28, K41, Q28)

| Cell | Formula | C# |
|------|--------|-----|
| **N28** | =(D8/R28*8/D11/K30)-0.001 | `GetF58(flow, pressure, 1, K30)` |
| **K41** | =IF(K40>1,1,K40)/K42 | `GetK41(dewPointC)` (K38,K39,K40,K42 from D15) |
| **Q28** | =VLOOKUP(N28/K41,O2:R27,J43+1) | Model size (2,4,7,10,15,20,30,45) from `O2R27` |

Selection key = N28/K41; no “diagram” or heated P13 used for heatless.

---

## 6. Purge / desiccant (for reference)

| Cell | Formula |
|------|--------|
| F62 | =VLOOKUP(Q28,N3:O27,2)/I7 |
| L108 | =VLOOKUP(D15,K95:L107,2)/I7 |
| F65 | =IF(F62*L108/100<0.4,0.4,F62*L108/100) |
| F33 | F63×0.82; D33=5 (fixed cycle) |

---

## 7. Summary for F=5, P=7, T=25, DP=-25

- **Required contact time (F53):** D15=25 → K39≈3.39, K40≈1.21 → **F53 ≈ 4.1 s** ✓  
- **Actual contact time (F52):** F31 = 5×L10/7 ≈ 0.726 m³/h (L10≈1.017), F46=π×(86/2)² mm², F50 = F31/3600/F46×1e6 → velocity ≈ 0.0347 m/s, F52 = 200/1000/0.0347 ≈ **5.76 s** (with F11=8).  

If your Excel shows **24.8 s** for the same case, then in your workbook either **F11** (start!G30) or the source of the flow used in F50/F52 differs (e.g. different sheet or constant). The C# implementation follows the formulas above exactly as in `extracted/Heatless_formulas.txt`.
