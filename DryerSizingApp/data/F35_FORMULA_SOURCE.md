# F35 formula: what the app uses vs your workbook

## In WORKBOOK_ALL_FORMULAS.csv (this project’s export)

- **input!F35** = `IF(D12+D15>=106,K10,F34)`
- **input!O35, O36, O37, O38** have **no formulas** in this export (they are not listed for the input sheet).

So in code we can only implement what’s in the export: **F35 = F34** when K10 is empty. No caps, no hardcodes. That is what the app does.

## In your workbook

You said **Input F35** = `IF(O36>O35,O35,O38)`.

So your file uses a **different** F35 formula that depends on **O35, O36, O38**. To make C# use that same formula with **no hardcodes**, we need the **exact formulas** for those cells from your workbook:

- **input!O35** = ?
- **input!O36** = ?
- **input!O37** = ?
- **input!O38** = ?

and any cells they reference (e.g. M35, N35, M36, N36, L33:L36, etc.), until everything is either a formula we can implement or a value from a table we can load.

If you can export or paste the formula bar text for **input!O35, O36, O37, O38** (and their precedents if they’re not simple constants), we can implement `F35 = IF(O36>O35,O35,O38)` literally and C# will match Excel.
