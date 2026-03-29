# Why required desiccant (F37) differs: Excel 102.9 kg vs C# 123.5 kg

**Case:** Same inputs → Excel picks HDD-389 (F37 = 102.9 kg), C# picks HDD-472 (F37 = 123.5 kg). The higher F37 in C# forces a larger model (389 has less than 123.5 kg actual desiccant, so step-up goes to 472).

**Formula (both):** F37 = (F33 / F35) × 100  
So F37 is proportional to **F33**. F35 does not depend on flow.

**F33 chain:**  
F33 = F32 × MAX(D14,F14) / 1000  
F32 = F31 × D16 / 60  
F31 = F30 / MIN(D11, F11)  
F30 = **D8** × L10  (D8 = flow)

So **F37 is proportional to flow (D8)**. If everything else is identical, F37 ratio = flow ratio.

---

## 1. Flow used (most likely)

**Ratio:** 123.5 / 102.9 ≈ **1.20** = 1200 / 1000.

If **Excel** used **1000** m³/h and **C#** used **1200** m³/h for the same “case”, then F37 would be 20% higher in C# (102.9 × 1.2 ≈ 123.5). In your screenshot the **input** shows 1000 m³/h but the **results** header shows “Volume Flow Rate: **1200** m³/h” — so the run that produced 123.5 kg was for **1200** m³/h.

**Check:** For the **exact** same flow in both (e.g. 1000 in Excel and 1000 in the app), confirm what flow value the app uses when you click Calculate (the report shows “Volume Flow Rate: X m³/h” — that X is the flow used for F30/F33/F37). If that X is 1200 while Excel has 1000, the difference comes from **flow**, not from the formula.

---

## 2. If flow is the same in both (e.g. both 1000)

Then the difference must come from the **F33** or **F35** chain. F37 = F33/F35×100, so either:

- **F33 larger in C#** (so F37 larger), or  
- **F35 larger in Excel** (so F37 smaller in Excel).

**F33** depends on: flow (D8), L10 (from D12), D11 (pressure), **D16**, D14, F14.  
**F35** = F34 for this case; **F34** = min(0.45, (0.45+(D15−25)/900)×K41), so depends on **D15** (dew) and **K41**.

Possible causes:

- **D16 (loading time)**  
  - Excel: `input!D16 = J18 = VLOOKUP(D12, I11:J17, 2)`.  
  - C#: `GetD16(d12)` from same table.  
  - If Excel used a different table or rounding and got a different D16, F32 and then F33 would change (e.g. smaller D16 → smaller F33 → smaller F37).

- **D14 or F14**  
  - Used in F33 as MAX(D14,F14). Different saturation or temperature handling could change these and hence F33.

- **F34 / K41**  
  - If Excel’s K41 (or F34) were larger, F35 would be larger, F37 = F33/F35×100 would be smaller (e.g. 102.9). So C# would have a **smaller** K41 or F34 than Excel for the same inputs.

- **Rounding**  
  - Intermediate rounding in Excel (e.g. in F32, F33, or F35) could shift F37 by a few percent; 20% is more likely from flow or a structural difference (e.g. D16 or which flow is used for F30).

---

## 3. Summary

| Cause | What to check |
|-------|----------------|
| **Different flow** | Same flow in Excel and in the app when you run (report line “Volume Flow Rate: X m³/h”). If Excel = 1000 and app = 1200, F37 difference (102.9 vs 123.5) is from flow. |
| **D16** | In Excel for the same D12 (inlet °C): value of `input!D16`. Compare to C# GetD16(35) = 5. |
| **F33 / F30 chain** | In Excel: `input!F30`, `input!F31`, `input!F32`, `input!F33` for the same D8, D11, D12, D16. Compare to C# F30/F31/F32/F33. |
| **F34 / F35 / K41** | In Excel: `input!F34`, `input!F35`, `input!K41` for the same D15, D12. Compare to C# GetF34, GetF35, K41. |

**Recommendation:** First confirm the flow used in the run that gave 123.5 kg (report “Volume Flow Rate: X m³/h”). If X = 1200 and Excel is 1000, the difference is flow. If both use the same flow, compare F30, F31, F32, F33, F34, F35, D16 and K41 cell-by-cell between Excel and C# for that flow/pressure/inlet/dew.
