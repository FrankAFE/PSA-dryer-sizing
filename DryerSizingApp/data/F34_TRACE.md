# F34 / F35 / F37 chain trace (workbook vs app)

## Excel load factor: F35 = IF(O36>O35,O35,O38)

Your workbook uses this formula for the load factor. The app implements the full **O35/O36/O38 chain** so F35 matches.

### O35 chain (from Excel_formulas_reference / DryerSizing_Clean)

| Cell | Formula |
|------|--------|
| **L21** | Y285/I7 |
| **F29** | (L21*N14)/MINA(D10,F10)/I7 |
| **F30** (chain) | D11+F29 |
| **O19** | EXP(11.77-3881/(230+F30)) |
| **O21** | (O19*8.03526*100)/(1.0133-O19) |
| **F31** | L21, **F32** | O21 |
| **F33** (chain) | (F31/F32)*100  [%] |
| **P13** | SQRT(D14^(D14/60))*75/G33 |
| **H34** | IF(G33<40.1,1.1,IF(G33<55.1,0.95,0.8)) |
| **B34** | IF((F33^-1.26)*F33*12.6>5.5,5.5,…)*H34*6.4124098/P13 |
| **M36** | (3.2034+0.312203*F33*B34/5)+M4*O33 |
| **N36** | F33^0.62 |
| **O35** | IF(D10>12.5,N35,M35)  — M35=19, N35=14 |
| **O36** | IF(D10>12.5,N36,M36) |
| **O37** | 7 (constant) |
| **O38** | IF(O36<O37,O37,O36) |
| **F35** | IF(O36>O35,O35,O38) → returned as decimal (e.g. 0.19) |

### F37 and the other F33

| Cell | Formula |
|------|--------|
| **L10** | (273.15+D12)/(273.15+D10)/I7 |
| **F30** | MAXA(D8,F8)*L10 |
| **F31** | F30/MINA(D11,F11) |
| **F32** | (F31*D16/60) |
| **F33** | (F32*MAXA(D14,F14))/1000  [for F37] |
| **F37** | ((F33/F35)*100) |

## App implementation

- **F35:** `GetInputSheetF35FromO35Chain` → Y285, L21, F29, F30_chain, O19, O21, F33_chain, P13, H34, B34, M36, N36, O35/O36/O37/O38, then IF(O36>O35,O35,O38). `GetInputSheetF35` returns this (as decimal).
- **F33** (for F37): F32*MAX(D14,F14)/1000. `GetInputSheetF33`.
- **F37:** (F33/F35)*100. `GetInputSheetF37`.

## Why app F34 can differ from Excel (e.g. 19%)

1. **K10 empty**  
   Workbook: F35 = IF(D12+D15>=106, K10, F34). input!K10 is empty, so the app always uses F34. No K10 branch.

2. **F34 from formula**  
   For 2800/9/30/-40: D15=6, I7=1, K41≈1 → (0.45+(6-25)/900)*1 = 0.4289 → F34 = **42.9%** (capped at 0.45). The app uses this.

3. **Excel showing 19%**  
   Some workbooks use an **alternative F35 chain** (O35/O36/O38) or a **fallback** (e.g. F35 = 19% when pressure ≤ 12.5). See DryerSizing_Clean CELL_TO_CODE.md: “Fallback when chain fails: F35 = 19 (pressure≤12.5) or 14.” So 19% can come from that fallback, not from the F34 formula above.

4. **D16 source**  
   D16 = VLOOKUP(D12, I11:J17, 2). The workbook’s I11:J17 breakpoints are (5.1,5), (25.1,5), (30.1,5), (35.1,5), (40.1,4), (45.1,3), (50.1,3). The app may use `I11_J17_from_workbook.csv`, which can have different values (e.g. 34.4 for 30°C). That changes F32, F33, F37.

## 2800/9/30/-40 summary

| Quantity   | Excel (ref) | App (current) | Note |
|-----------|-------------|----------------|------|
| F34 / F35 | 19%         | 42.9%          | App = formula; 19% likely from O35/O38 or fallback in Excel. |
| F37       | 308.8 kg    | 423.1 kg       | F37 = F33/F35×100; lower F35 in Excel → lower F37. |
| D16       | (unknown)   | from CSV/cache | If Excel uses I11:J17 → 5 for 30°C; CSV gives 34.4. |

**Optional Excel fallback:** Set `ExcelInputSheet.UseExcelF35Fallback = true` to cap F35 at 19% when pressure ≤ 12.5 bar and 14% when pressure > 12.5 (same as DryerSizing_Clean fallback). This only matches Excel F37 if the rest of the chain (e.g. D16, F33) also matches; with the current D16/F33, F37 can still differ from 308.8.
