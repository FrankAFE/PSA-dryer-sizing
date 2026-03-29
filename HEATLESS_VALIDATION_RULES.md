# Heatless validation: compare like-with-like

## Rule: never compare C-HDD-N with HDD

**The validation file must never compare C# C-HDD-N to Excel HDD, or C# HDD to Excel C-HDD-N.**

- When **C# selects C-HDD-N** → the Excel column must show **Excel C-HDD-N** result only. If you only have Excel HDD for that row, show **N/A (Excel C-HDD-N required)** — do not show Excel HDD.
- When **C# selects HDD** → the Excel column must show **Excel HDD** result only. If you only have Excel C-HDD-N (or C-HDD-N000) for that row, show **N/A (Excel HDD required)** — do not show Excel C-HDD-N.

So for each scenario:

1. Run C# → get **C#_Model** and **C#_Path** (C-HDD-N or HDD).
2. For the validation row, set **Model_Excel** (or **Model_Excel_SamePath**) as follows:
   - If C# path is **C-HDD-N** and you have Excel C-HDD-N for this scenario → use that Excel value.
   - If C# path is **HDD** and you have Excel HDD for this scenario → use that Excel value.
   - Otherwise → use **N/A (Excel HDD required)** or **N/A (Excel C-HDD-N required)** so the row is not a false comparison.
3. **Compare_Valid = Yes** only when both sides are from the same path (C-HDD-N vs C-HDD-N or HDD vs HDD). Otherwise **Compare_Valid = No** and do not count as pass/fail.

HeatlessCompare and the generated CSV now enforce this: when C# path and Excel path differ, the Excel column shows N/A and Compare_Valid = No.
