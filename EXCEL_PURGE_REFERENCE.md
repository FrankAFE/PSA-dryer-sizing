# C-HDD-N Excel Purge Formulas Reference

Extracted from `sizing software C-HDD-N 1st draft.xls` (input sheet, 15 m³/h, 10 bar, 40°C, -60°C case).

## Key Cell Values (input sheet)

| Cell | Label | Zeitabhängig (D) | Lastabhängig (F) |
|------|-------|------------------|------------------|
| D8/F8 | Volumenstrom Eintritt | 15 | 15 m³/h |
| D11/F11 | Betriebsdruck | 10 | 10 bar a |
| D12/F12 | Eintrittstemperatur | 40 | 40 °C |
| D15/F15 | Drucktaupunkt | 60 | 60 -°C |
| D16/F16 | Beladungszeit | 5.0 | 7.91 min |
| D58/F58 | Volumenstrom theo. | (formula) | 13.64 m³/h |
| D59/F59 | Regenerationsluftbedarf | (formula) | 20.34 % |
| D60/F60 | Regenerationsluftmenge | (formula) | 2.77 m³/h |
| D62/F62 | Volumenstrom theo. | (formula) | 25.5 m³/h |
| D63/F63 | Beladungszeit max./gew. | 7.91 | 7.91 min |
| D64/F64 | Zyklus-Druckaufbau / Regeneration | 1.0 | 6.58 min |
| D65/F65 | Regenerationsluftstrom | 2.85 | 4.56 m³/h |

## Model naming (heatless)

| Type | Models |
|------|--------|
| **C-HDD-N** | 2, 4, 7, 10, 15, 20, 30, 45 (models 2 to 46) |
| **HDD** | 39, 53, 67, 106, 150, 181, 236, 292, 389, 472, 569, 667, 778, 889, 1028, 1167 |

## N3:O27 Table (Größe → V nominal)

**Must include models 30 and 45.** If your Excel has 26 and 39 instead, add rows for 30 and 45.

| N (Größe) | O (V nominal) |
|-----------+---------------|
| 2 | 8.5 |
| 4 | 17 |
| 7 | 25.5 |
| 10 | 34 |
| 15 | 65 |
| 20 | 90 |
| **30** | **108** (30 L/s = 108 m³/h) |
| **45** | **162** (45 L/s = 162 m³/h) |


## Spezi Sheet - mittl. Reg.-Luftbedarf (final purge output)

For C-HDD-N 7, 15 m³/h, 10 bar, 40°C, -60°C:
- D32 (zeitabhängig): 2.77 m³/h
- F32 (lastabhängig): 2.66 m³/h

(Excel spec shows 2.8 / 2.7 - close)

## Model selection (Q28)

- **N28** = (D8/R28×8/D11/K30)−0.001  (flow, pressure, K30)
- **K38** = SQRT(40×0.46)
- **K39** = SQRT(D15×0.46)  (D15 = Drucktaupunkt abs)
- **K40** = (K38/K39)^(K39/K38)
- **K41** = IF(K40>1,1,K40)/K42
- **K42** = IF(SQRT(D15/55)<1,1,SQRT(D15/55))  (D15 = Drucktaupunkt abs)
- **J43** = IF(C43>3,3,C43)  (cycle type; app uses 1 for model selection → column P)
- **Q28** = VLOOKUP(N28/K41, O2:R27, J43+1)  → returns Größe (2,4,7,10,15,20,30,45)
- **F62** = VLOOKUP(Q28, N3:O27, 2)/I7  → V nominal for that Größe

**O2:R27** (Col O = lookup key, P/Q/R = Größe): (0,2,2,7), (8.5,4,4,10), (17,7,7,15), (25.5,10,10,20), (34,15,15,30), (65,20,20,45), (90,30,30,200), (140,45,45,300), (190,300,200,400)

## Formulas (from conversation - to be verified)

- **F64** = (D16−D64)×F65/F60
- **D64** = IF(INT(D16/5)<1, 1, INT(D16/5))
- **F58** = (D8/R28×8/D11/K30)−0.001
- **F59** = L108/K30
- **F60** = max(0.4, F58×F59/100)
- **F62** = VLOOKUP(Q28, N3:O27, 2)/I7
- **F65** = max(0.4, F62×L108/100)

## All possible models (overlap zone)

When nominal flow falls in the overlap range (~130–200 m³/h), the sizing can select any of: **C-HDD-N 45**, **HDD 39**, **HDD 53**. The app (`app/engine/heatless_engine.py`) outputs all three in this case.

## Note

Formula text could not be extracted from .xls (xlrd returns values only; win32com had COM errors). To get exact formulas: open the Excel file, enable "Show Formulas" (Ctrl+`), and copy the formula cells D58, D59, D60, D62, D64, D65, F58, F59, F60, F62, F64, F65.
