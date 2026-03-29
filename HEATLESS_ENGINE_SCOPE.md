# Heatless C# Engine – What Is and Isn’t Implemented

This document states clearly **which Excel logic is implemented** in `HeatlessEngine.cs` and **which is not**. Earlier “100% formulas converted” meant the **input-sheet chain and model selection** that were in the proof; it did **not** mean every cell on every sheet.

---

## Implemented (input sheet + model + purge from start/input)

- **input sheet:** N28, K41, K30, D14, F14, F30, F31, F32, F33, F34, F35, F37; D16 (loading time from I11:J17); K12, F16, **F63** (variable half cycle on **input** sheet, capped at 32); F60 (purge fixed formula).
- **Model selection:** O2:R27, N3:O27, Q28 from N28/K41; F62 (V nominal); model table P2:V25 (F45, F46, F47, F49).
- **Purge:** Fixed purge = **input!F60** (F58=N28, F59=L108/K30; used on offer as start!C52 → D23). Variable purge = F60/AG66 (offer F23 chain).
- **Cycle time (fixed):** We use **input!D16** (loading time, e.g. 5 min) and report full = 2×D16, half = D16. This matches the **fixed** column on the datasheet (e.g. 10 / 5 min).

So: **model, fixed purge, variable purge, and fixed cycle times** are implemented from the **input** sheet and the parts of **start** that we use (e.g. C52 = F60).

---

## Not implemented (why you see differences)

### 1. Offer / start cycle times when G22=2 (variable / taupunktabhängig)

- **Angebot K-MT & KEN F33** (variable half cycle) = **start!G54** when G22=2.
- **start!G54** = IF(G24=0, K54, L54). **K54** = 'datasheet kalt'!F10; **L54** = K54×100/G32; **N54** = IF(L54>60, 60, L54).
- So the **variable** cycle time shown on the **offer/datasheet** (e.g. 5.4 min half, 10.8 min full) comes from **start** and **datasheet kalt**, not from input!F63.
- We **do not** implement: start!G54, start!K54, L54, N54, or the **datasheet kalt** sheet. So we **cannot** reproduce the “taupunktabhängig” cycle times (5.4 / 10.8) in C#; we only have **input!F63** (e.g. 32 min capped).

### 2. start sheet when it uses datasheet kalt

- **start!F53, F54** (and thus offer D32, D33) are defined as **'datasheet kalt'!D9, D10** on the start sheet.
- We do **not** implement datasheet kalt (or input kalt / factor kalt for heatless). So we **derive** offer-style cycle times in C# as: full = 2×D16, half = D16 (fixed) and full = 2×F63, half = F63 (variable from **input**), which does **not** match the workbook’s variable column (5.4 / 10.8).

### 3. Fridge-upfront path (G22=3 / start G24,G25)

- Fridge-upfront sizing uses **input kalt** → **factor kalt** → **datasheet kalt**. We have a **simplified** path in `HeatlessEngineFridgeUpfront.cs` (after-fridge conditions + same heatless math), not the full factor kalt / datasheet kalt chain.

---

## How I work (so it’s predictable)

1. **Source of truth:** **WORKBOOK_ALL_FORMULAS.csv** (see **WORKBOOK_FORMULA_ANALYSIS.md** for 100% formula inventory). Extracted formulas (e.g. `extracted/Heatless_formulas.txt`) and your reference (e.g. `EXCEL_PURGE_REFERENCE.csv`).
2. **Scope per task:** Each change is scoped to specific cells/sheets (e.g. “input sheet”, “offer D23 from start!C52”). I do **not** assume “all sheets” unless we explicitly trace and add them.
3. **Proof / match:** The earlier “100% match” referred to the **input-sheet and model/purge scenario set** used in the proof (e.g. N28, F37, model, purge). It did **not** include the **offer** variable cycle times (F33 = start!G54) or the full start/datasheet kalt chain.
4. **When you find a difference:** We identify the **Excel cell and sheet** (e.g. “Angebot F33 = start!G54”), then either add that chain to the scope and implement it, or document it here as “not implemented”.

---

## Next step to get variable cycle (5.4 / 10.8) in C#

To match the **taupunktabhängig** column on the datasheet we need to implement the chain that feeds **start!G54** when G22=2:

- start!G54 = IF(G24=0, K54, L54)
- start!K54 = 'datasheet kalt'!F10
- start!L54 = K54×100/G32
- start!N54 = IF(L54>60, 60, L54)

That requires implementing the **start** sheet cells that depend on **datasheet kalt** (and, for datasheet kalt, either the full “input kalt / factor kalt” chain or the values that the workbook actually uses for heatless). I can trace and implement that chain next so C# outputs the same variable cycle times as the Excel datasheet.
