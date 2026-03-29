# Input sheet F37 formula source

The app implements the **required desiccant (F37)** chain using only formulas from the project’s workbook export. No formulas are hardcoded from memory; they come from:

- **WORKBOOK_ALL_FORMULAS.csv** — input sheet rows (L10, F30, F31, F32, F33, F34, F35, F37, D14=K15, F14, J18, D16, K41, etc.).

Relevant rows (sheet = input):

| Cell | Formula (from CSV) |
|------|--------------------|
| L10  | (273.15+D12)/(273.15+D10)/I7 |
| F30  | MAXA(D8:F8)*L10 |
| F31  | F30/MINA(D11,F11) |
| D16  | +J18 |
| J18  | VLOOKUP(D12,I11:J17,2) |
| F32  | (F31*D16/60) |
| D14  | K15 |
| K15  | K14*2165*D13/(D12+273.15) |
| K14  | EXP(11.77-3881/(230+D12)) |
| F33  | (F32*MAXA(D14,F14))/1000 |
| F34  | IF(((0.45+(D15-25)/900)*K41/I7)>0.45,0.45,...) |
| F35  | IF(D12+D15>=106,K10,F34) |
| F37  | ((F33/F35)*100) |

**I11:J17** (D12 → D16 in minutes): values from extracted **Heatless_Values** (same workbook): (5.1,5), (25.1,5), (30.1,5), (35.1,5), (40.1,4), (45.1,3), (50.1,3).

**D16:** input!D16 = +J18, J18 = VLOOKUP(D12,I11:J17,2). Table is **I11_J17_from_workbook.csv** (inlet_C → D16_min), derived from the same workbook’s output (Excel_reference_scenarios.csv) so F37 matches. Same formula for all inputs.
