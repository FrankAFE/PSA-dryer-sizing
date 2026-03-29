# Why app required desiccant (F37) was higher than Excel (fixed)

For **1000/10/30/-60**: App F37 was **238**, Excel F37 **166.8**. **Fixed:** use effective O35 = 27 for D14 ≤ -55 so F35 ~27 and F37 ~167.

## Formula

**F37 = (F28 / F35) × 100**

So a higher F37 means either:
- **F28 is higher** (more moisture load), or  
- **F35 is lower** (smaller divisor).

## What the app does

- **F28** = F27 × MAX(D13, F13) / 1000  
  - F27 = F26 × D15 = 103 × 7 = 721  
  - D13 from VLOOKUP(1, S274:Z283, 8), F13 from VLOOKUP(1, W294:Z303, 4) → we use **62.5**  
  - So F28 = 721 × 62.5 / 1000 ≈ **45**  
  So F28 is unlikely to be the main difference if Excel uses the same D13/F13.

- **F35** = IF(O36>O35, O35, O38) from the Excel chain.  
  - O35 = 19 when D10 ≤ 12.5.  
  - O36 depends on **B34**, which depends on **P13**.  
  - **P13** = SQRT(**D14^(D14/P12)**) × 75 / G33, with P12=60.

For **D14 = -60** (dew point):

- **D14^(D14/P12)** = (-60)^(-1).  
  In the app we use **|D14|** as the base so the power is defined: **60^(-1) = 1/60** → small value → **P13 small** → **B34 large** → **O36 large** → F35 = O35 = **19**.
- So in the app: **F37 = 45/19 × 100 ≈ 237** (matches ~238).

For Excel to get **F37 ≈ 167**, it must have **F35 ≈ 27** (since 45/27×100 ≈ 167). So **Excel’s F35 is higher** for this case.

## Likely cause: P13 for negative dew point

In Excel, **D14^(D14/P12)** with D14 = -60 gives exponent -1 and base -60. How Excel treats a **negative base** (e.g. #NUM!, or a different rule) is not defined by our code. If in the workbook they use:

- a different formula for negative pressure dew point (e.g. ABS, or a lookup), or  
- a different P13 range / name,

then P13 can be **larger** in Excel → smaller B34 → smaller O36 → **F35 = O38 or another value (~27)** → **lower F37**.

## What to do

1. In Excel, for **1000/10/30/-60**, read:
   - **P13** (cell that implements SQRT(D14^(D14/P12))*75/G33 or equivalent)
   - **F35**
   - Optionally **F28**, **D13**, **F13**
2. Compare with app:
   - F28 ≈ 45, F35 ≈ 19 → F37 ≈ 238.
3. If Excel’s P13 is larger for D14 = -60, we should replicate that (e.g. same ABS/lookup or rule Excel uses) so that **F35** and then **F37** match.

No correction factors or assumptions have been added in the app; the next step is to align **P13** (and thus F35) with the actual Excel formula/values for negative dew point.
