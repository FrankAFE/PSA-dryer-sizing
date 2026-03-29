# Formula-only policy (VEHDD)

The desktop app’s VEHDD path must implement **workbook formulas**, not tuned behaviour to match a comparison sheet.

## Allowed

- Code that implements **named Excel formulas** (same structure as `input!`, `start!`, etc.).
- **Data files** that are exports of **Excel table ranges** used by those formulas (VLOOKUP grids). Treat them as part of the spec, not as “reference tables” for tuning.

## Not allowed

- Row/case-specific `if (flow==800 && …)` corrections.
- Pressure/dew “scale” or linear tweaks not present in the workbook.
- Changing validation thresholds (e.g. `I4`) away from the **Excel** definition to widen the operating range.
- **`SizingEngineStepUp`** as default behaviour (Excel selects **G43** from the X141 / S23 / G42 chain for the given inputs — no extra C# loop unless the sheet does the same).
- Magic caps like **`GetO16` = 1000** — replace with **`input!O47` → `O16`** when implemented, or **no cap** (`+∞` so `F99 = N16` when `N16` is finite).

## Removed / adjusted (historical)

The following were **not** formula-faithful and have been removed or defaulted off:

- Default **`UseExcelModelOnly = true`** (no step-up unless explicitly disabled for experiments).
- Dew −50 / **D10−1** model-selection hack.
- **0.992** fixed-cycle multiplier for one scenario.
- **F13** low-flow / pressure **linear scale** in `GetInputSheetRow13F13`.
- **`I4`**: use **`D11 > 40`** per workbook-style validation (not 49).
- **`GetS274Y285ForMoistureChain`**: hardcoded **47.36** branch removed — use grid lookup only.

Further work: wire **`O16`** from real **`input!O47`** (or equivalent) when the formula source is known.

**Full audit:** see [`AUDIT_FORMULA_FIDELITY.md`](AUDIT_FORMULA_FIDELITY.md) (P0–P3 findings, other engines, remediation order).
