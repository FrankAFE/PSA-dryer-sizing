# Full audit: VEHDD C# vs “formulas only” (Excel workbook as spec)

**Scope:** Primary path `SizingEngine` → `ExcelBasedSizingEngine` → `ExcelInputSheet`, `ExcelModelSelection`, `ExcelThermalChain`, `ExcelSpecFormulas`, `LookupTables`.  
**Out of scope (separate products):** `HeatlessEngine`, `CHddnEngine`, `HeatlessEngineFridgeUpfront`, `StandaloneVehddEngine` (listed briefly at end).

**Severity:** **P0** = not workbook-faithful / invents behaviour · **P1** = assumption or fallback that can change I7 or core numbers · **P2** = duplicate guard or presentation · **P3** = OK if tied to a named sheet constant / psychrometry.

---

## P0 — Must replace with sheet logic or named-range data

| Location | Issue |
|----------|--------|
| `SizingEngine_OldExcel.cs` (~110–111) | **`LookupTables.InterpolateSpecByModel`** for **`pressureDropBar`** and **`outletTempC`**. Excel does not “linearly interpolate spec_by_model.csv between 333 and 583” for arbitrary **G43**. **Outlet** is already taken from **`GetF30FromExcel`** (rounded) — good. **Pressure drop** should come from the **same VLOOKUP / sheet chain** as the workbook (document exact `input!` / other sheet refs and implement). |
| `LookupTables.cs` `InterpolateSpecByModel` | Entire routine is a **synthetic model** for intermediate **G43** values. Either remove from VEHDD path or restrict use to non-Excel UI only. |
| `ExcelThermalChain.cs` `GetInputSheetF35FromO35Chain` (~362–380) | **`P12`** adjustment: **`p12 += 0.1625 * (10.0 - d10)`** for dew magnitude 40 and 6≤D10≤10; else legacy **`p12Offset * 1.1`** and **`+5.05`** for D10&lt;6. Comments admit this is **anchored to checks**, not a pasted single formula. **Violates formula-only policy.** Replace with **exact Excel expression** for **`input!P12`** (and dependencies) from the workbook export. |
| `ExcelThermalChain.cs` `GetR29` (~155–165) | Ignores **`g23`** argument; reads first numeric from **`R29_lookup.csv`**. If Excel is **`VLOOKUP(G23, …)`**, this is **wrong**. |
| `ExcelSpecFormulas.cs` `GetO16` | **`double.PositiveInfinity`** placeholder. Real sheet: **`F99 = IF(N16>O16,O16,N16)`** with **`O16`** from chain (e.g. **`O47`**). **TODO: implement formula.** |

---

## P1 — Assumptions / shortcuts that change validation or chain

| Location | Issue |
|----------|--------|
| `ExcelInputSheet.cs` **I5**, **I6** | Hardcoded **`1`**. Sheet uses **`X141`** (capacity key). Should compute **`X141`** from the same cells as Excel (**`D8/Z153*X140`** chain per `ExcelModelSelection`) and evaluate **I5/I6**. Until then, **I7** can disagree with Excel when **X141** is out of range. |
| `ExcelInputSheet.cs` **`F99` property** | Returns **`D15`** only. Engine computes variable **`f99Var`** separately; property name is misleading. Risk: someone uses **`input.F99`** thinking it is **`input!F99`** after **N16**. |
| `ExcelInputSheet.cs` **`G24` in `FromInputs`** | Set to **`9`** while comments also tie **`G24`** to **`start!G25`**. Confusing; verify against **VEHDD 2011** which cell drives **`K20`** in **`GetInputSheetF14`**. |
| `LookupTables.cs` `GetD15` | Fallback **`dewpointC <= -30 ? 6 : …`** if CSV empty — OK for robustness; if CSV present, behaviour is **VLOOKUP-style** (good). |
| `ExcelThermalChain.cs` `TryLoadM35N35` | Single row from **`input_M35_N35.csv`**. If workbook uses **live `M35/N35`**, this is a **snapshot**; must be regenerated when sheet changes. |
| `ExcelThermalChain.cs` `f35_chain_P12_by_magnitude.csv` | Used for **base P12** before pressure tweaks. **Verify** every row/column is an **export** of Excel, not hand-tuned. |
| `SizingEngineStepUp` (`SizingEngine_OldExcel.cs`) | **Optional** when **`UseExcelModelOnly == false`**. Not a workbook formula; it is **extra C# policy**. Default is now **`true`** (formula-aligned). If ever re-enabled, document as **non-Excel**. |
| `ExcelModelSelection` / `ExcelSpecFormulas` | **`Math.Round(g43)`** for table row — intended to mimic **VLOOKUP approximate** bucket; confirm against Excel behaviour. |

---

## P2 — Duplicate or presentation-only

| Location | Issue |
|----------|--------|
| `SizingEngine.cs` | Front-door checks (**ΔT 105**, **p≤11**, **Tin≤40**) partially overlap **`I1–I4`**. Prefer **one** source of truth (either only **`I7`** from **`ExcelInputSheet`**, or document why UI rejects earlier). |
| `SizingEngine_OldExcel.cs` | **`OpTempMaxC = 40`**, **`RefTempC = 20`** on result — confirm they mirror **`input!`** / offer sheet or drop if unused in UI. |
| `LookupTables.cs` `RequiredDesiccantKg` | **Obsolete**; **dewpoint bucket factors** — **remove** from codebase to avoid accidental use. |
| `LookupTables.cs` `TryGetSpec` / `spec_by_dewpoint_flow.csv` | **Legacy** “standalone” path; ensure **VEHDD** never uses it for “Excel parity” claims. |

---

## P3 — Likely acceptable (constants / physics / table VLOOKUP)

| Location | Note |
|----------|------|
| `ExcelThermalChain` | **`N14InputSheetL24 = 2.2`**, **`D13Saturation = 100`**, **`F83_PressurisationHours = 0.25`** — OK **if** they are fixed **input!** values in the workbook (re-verify names). |
| `SaturationWaterContentGPerM3` / **`GetEintrittsfeuchte`** | **`11.77`, `3881`, `230`, `2165`, `8.314`, `0.018`** — standard Magnus/Antoine-style sheet constants; OK if same as Excel cells. |
| **`1.0133`**, **`8.03526`**, **`100`** in moisture chain | Must match **exact** Excel constants (sometimes **`1.01325`**); diff causes drift. |
| `ExcelModelSelection` | Grids **`R2_S22`**, **`S63_V82`**, **`Y141_AA150`**, **`X142_AA148`**, **`AA162_AB165`** — **OK** as embedded **Excel range** data **if** exports are current. |
| `ExcelSpecFormulas` **`S86_W105.csv`** | **OK** as **T107/V107/W107** table data. |
| `ExcelThermalChain` **`S274_AA283`**, **`W294_Z303`**, **`R42_S49`**, **`U26_V41`**, **`X21_Y28`**, **`required_contact_time_diagram`**, etc. | **OK** **if** each file is a **direct export** of the referenced range; re-export when workbook changes. |

---

## Possible formula mismatch (verify against workbook)

| Location | Question |
|----------|----------|
| `ExcelThermalChain.GetL10` | Uses **`(273.15+D12)/(273.15+D10)/I7`**. Docs elsewhere say **`L27`** uses **`D11`** and **`D9`**. **`GetInputSheetL10`** uses **D12/D10**. Align **all** L10/L27 paths with **exact** Excel references. |
| `GetF30` vs `GetF30FromExcel` | **`--one`** debug once showed **`GetInputSheetF30`** vs **`GetF30FromExcel`** vastly different — suggests **two chains**; only one should be “the” **`input!F30`**. |

---

## Other engines (not VEHDD Excel path)

| Module | Notes |
|--------|--------|
| `StandaloneVehddEngine.cs` | Simplified / duplicate logic; **constants** (**`PNominalBara`**, **`DesiccantDensityKgDm3`**, etc.). Do not treat as Excel parity. |
| `HeatlessEngine.cs` / `CHddnEngine.cs` | Large embedded tables and **tolerance** matching (`CHddnEngine` **15% flow**). Separate from VEHDD formula audit. |
| `DryerSizingApp.Tests` `VehddExcelComProve` | COM driver for workbook; not sizing logic. |

---

## Suggested remediation order

1. **Remove or bypass `InterpolateSpecByModel`** on the VEHDD result path; implement **pressure drop** (and any other fields still taken from it) from **workbook formulas**.  
2. **Replace `GetInputSheetF35FromO35Chain` P12 branch** with the **exact Excel formula** for **`P12`** (no `0.1625` / `5.05` tuning).  
3. **Implement `I5`/`I6` from `X141`** (reuse `ExcelModelSelection` intermediates).  
4. **Implement `GetO16`** from **`O47`** (or equivalent).  
5. **Fix `GetR29`** to use **`G23`** if the sheet does.  
6. **Reconcile `GetL10` / `L27` / `F30`** with a single trace from **`WORKBOOK_ALL_FORMULAS.csv`** or live **`formulas_input.txt`**.  
7. **Delete** obsolete **`LookupTables.RequiredDesiccantKg`** and clarify **legacy** `TryGetSpec` usage.  
8. **Re-export all CSVs** from the authoritative **VEHDD 2011** file and add **`data/README.md`** listing **sheet!range → file** provenance.

---

## Change log

| Date | Action |
|------|--------|
| 2026-03-19 | Initial full audit document created. |
