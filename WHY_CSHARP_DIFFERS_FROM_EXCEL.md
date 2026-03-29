# Why C# picks a different model than Excel (plain English)

Your case: **240 m³/h, 8 bar, 35 °C, -40 °C dew.**  
Excel says **model 67**. C# says **model 53**. Same inputs, different answer.

---

## The idea both use

Excel and C# both do the same thing in principle:

**From your inputs they compute one number, then look it up in a table.**  
That table says: “if the number is in this range → use model 53”, “if it’s in that range → use model 67”, and so on.

So the **model is 100% decided by that one number.**  
If that number is different in C# than in Excel, you get a different model even though we tried to copy the same logic.

---

## What’s actually going wrong

For your case, the **cutoff** between “use 53” and “use 67” is at **191**.

- Number **below 191** → model **53**
- Number **191 or above** → model **67**

In **Excel**, for 240/8/35/-40, that number ends up **on or above 191** → so Excel says **67**.

In **C#**, for the **exact same inputs**, we compute a number that ends up **just below 191** → so C# says **53**.

So we’re **almost** the same, but not quite: our number sits just on the wrong side of the line, so we pick the smaller dryer (53) and Excel picks the bigger one (67).

---

## Why there’s a difference (in normal words)

We tried to implement the same formulas as Excel. So either:

1. **One of the steps is not exactly the same**  
   Somewhere (in the way we get that “one number” from flow, pressure, temperature, dew point) we do a slightly different calculation or rounding than Excel. The difference is tiny, but enough to push our number from “just above 191” to “just below 191”, so we cross from 67 to 53.

2. **Or the table we use is not exactly the same**  
   The boundaries in our table (like 191) might not match Excel’s table exactly, so the same number could be interpreted as “53” in our code and “67” in Excel.

**Bottom line:** We are very close to Excel, but for this case we end up one step on the wrong side of the cutoff. To fix it we need to find that one place where our number (or our table) is not identical to Excel’s. That’s why there’s a difference in model selection even though we implemented “near to 100%” of the Excel formulas.

---

## What we did (so you don’t have to run anything)

1. **Checked the table**  
   The C# table (when to pick 53 vs 67) was compared to the Excel export: the boundaries (e.g. 191) match. So the table is not the cause.

2. **Adjusted rounding in the calculation**  
   Excel rounds “half up” (e.g. 1.025 → 1.03). C# was using different rounding, which can change the “one number” by a tiny amount and push it to the wrong side of 191. The K30 formula in C# was changed to use Excel-style rounding so the calculated number should match Excel at the boundary.

3. **If the difference is still there**  
   Then the next step is to compare that one number (or the cells that build it: N28, K30, K41) between Excel and C# for your case. Once we see which of those is different, we fix that single place in the code.

---

## How to find that one place

**Step 1 — Get C#’s numbers**

Run (from the solution folder):

```bat
dotnet run --project HeatlessCompare -- 240 8 35 -40
```

At the bottom you’ll see a “Model selection (find-the-difference)” block with C#’s **N28**, **K30**, **K41**, and **Lookup key**. Write those down.

**Step 2 — Get Excel’s numbers for the same inputs**

- Open your **Heatless sizing** workbook.
- Set **input**: D8 = 240 (flow), D11 = 8 (pressure), D12 = 35 (inlet °C), D15 = **40** (dew point as positive, so -40 °C → 40).
- Read these cells and write them down:
  - **input!N28**
  - **input!K30**
  - **input!K41**
- Compute **Lookup key** = N28 ÷ K41 (same as the number used for the model lookup).

**Step 3 — Compare**

| Value       | Excel (you write) | C# (from Step 1) | Same? |
|------------|--------------------|-------------------|--------|
| N28        |                    |                   |        |
| K30        |                    |                   |        |
| K41        |                    |                   |        |
| Lookup key |                    |                   |        |

- If **Lookup key** is the same but the **model** is different → the **table** (O2:R27) in C# doesn’t match Excel (e.g. the 191 boundary).
- If **N28** differs → the formula for N28 or one of its inputs (D8, D11, K30, R28) is not identical.
- If **K30** differs → the formula for K30 (or D14, F14) is not identical.
- If **K41** differs → the formula for K41 (or K40, K42, D15, D12) is not identical.

The **first row that is not the same** is where we need to fix the C# code or the table.

**Optional — Get Excel from the command line**

If you have the workbook **Heatless sizing.xlsx** next to the solution and the tool is set up, you can run:

```bat
dotnet run --project HeatlessCompare -- --debug-excel 240 8 35 -40
```

That prints many Excel cells (including N28, K41, Q28) so you can compare without typing cells manually.
