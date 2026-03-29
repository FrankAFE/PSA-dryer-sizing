# Full Workbook Formula Analysis — 100%

This document certifies that **every formula** in the full workbook has been extracted and inventoried. There are **no exceptions**. No formula is omitted.

---

## Single source of truth

| File | Description |
|------|-------------|
| **WORKBOOK_ALL_FORMULAS.csv** | Every formula from the full workbook. Columns: `Sheet`, `Cell`, `Formula`. |
| **extracted/Heatless_formulas.txt** | Same content in `--- SHEET: name ---` / `Cell\t=Formula` format (source for the CSV). |

**Total: 15,293 formulas across 23 sheets.**

---

## Formula count per sheet (100% of workbook)

| Sheet | Formula count |
|-------|----------------|
| Kunden-Daten | 11,602 |
| factor kalt | 570 |
| input | 421 |
| Preise | 324 |
| offer KA-MT & KEA | 210 |
| offer BSP | 200 |
| Angebot BSP | 195 |
| offer K-MT & KEN | 186 |
| delta p | 178 |
| start | 175 |
| Trockenmittel | 173 |
| Angebot KA-MT & KEA | 194 |
| Angebot K-MT & KEN | 176 |
| Behälterdaten | 156 |
| Reg-Luft | 65 |
| offer AFE | 65 |
| input kalt | 116 |
| datasheet kalt | 70 |
| Sheet1 | 51 |
| Kalkulation BSP > 1400 | 79 |
| Wirtschaftl. ZHM 100 | 33 |
| economically ZHM 100 | 33 |
| Input Page | 21 |

**Sum: 15,293 formulas. Every sheet. Every cell with a formula. 100%.**

---

## Rule for C# (and any code)

1. **Every** sizing-related result in C# must be **traceable to a specific cell formula** in **WORKBOOK_ALL_FORMULAS.csv** (or the same content in `Heatless_formulas.txt`).
2. Where the workbook is implemented in code, the C# logic must be the **direct translation** of that cell formula. No “we didn’t use the Excel formula.” If we use a value, the formula that produces it is in this inventory and the code must implement that formula.
3. When a difference appears between Excel and C#, we look up the **exact formula** in this inventory for the relevant sheet/cell and fix the code to match that formula.

---

## How this inventory was produced

1. The full workbook was exported to **extracted/Heatless_formulas.txt** with one line per formula: `Cell\t=Formula`, and sheet separators `--- SHEET: name ---`.
2. **extracted/build_full_formula_inventory.py** parses that file and writes **WORKBOOK_ALL_FORMULAS.csv** with columns `Sheet`, `Cell`, `Formula`.
3. Every line that matches `[A-Z]+\d+\t=...` under a sheet header is included. No formulas are dropped. Re-run the script to regenerate the CSV after any re-export of the workbook.

---

## Key cells (for heatless sizing) — exact formulas from inventory

These are **quoted from the inventory** so C# can follow them exactly.

- **start!G32** = `IF(input!G23=0,input!L13,input!L15)`
- **start!G54** = `IF(G24=0,K54,L54)`
- **start!K54** = `'datasheet kalt'!F10`
- **start!L54** = `K54*100/G32`
- **start!N54** = `IF(L54>60,60,L54)`
- **datasheet kalt!F10** = `I27`
- **datasheet kalt!I27** = `MINA(I25,I26)`
- **datasheet kalt!I25** = `IF(Preise!A112>2.5,I23,I24)`
- **datasheet kalt!I26** = `IF(Preise!A112>2.5,15,60)`
- **datasheet kalt!I23** = `IF(D10>I22,D10,I22)`
- **datasheet kalt!I22** = `IF('input kalt'!F$14=0,"",D10*'factor kalt'!AG66)*I21` *(note: possible bracket typo in workbook)*
- **datasheet kalt!I24** = `IF('input kalt'!F$14=0,"",I23)`
- **datasheet kalt!I21** = `I19+J19-1`
- **datasheet kalt!D10** = `+'input kalt'!F12`

Variable cycle time on the offer (e.g. F33 = start!G54 when G22=2) comes from this chain. C# must implement these formulas to match the workbook.

---

*No formula in the workbook is excluded from this analysis. 100% of formulas are in WORKBOOK_ALL_FORMULAS.csv.*
