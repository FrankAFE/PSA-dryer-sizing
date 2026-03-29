# Contact time and required desiccant from Excel diagrams

The app uses two diagram-based lookups so sizing matches Excel process-engineering limits.

## 1. Contact time per dew point range (F53)

**File:** `required_contact_time_diagram.csv`  
**Columns:** `dewpointC`, `required_contact_time_s`

- Each row is the **coldest dew point** of a range; that value applies to that dew point and all **colder** (more negative) conditions.
- Example: `-70, 12.77` means for PDP -70°C and colder, required contact time = 12.77 s (Excel "It. Diagramm").
- Fill the other rows from your Excel **contact time diagram** (Verweilzeit / residence time per dew point range). Use `0` where you still use the formula fallback.

**Why:** Excel's "It. Diagramm" (required contact time) comes from a diagram per dew point range. The app's P13 formula does not match that diagram; so we use the diagram table when present.

## 2. input!F37 — Required desiccant from moisture in incoming air

**Required desiccant has nothing to do with dew point alone.** It comes from how much desiccant is needed to adsorb the moisture content in the incoming air (flow, pressure, temperature, saturation, cycle).

**F37** in the app = **input!F37**: **=(F28/F35)*100**.

- **F28** = F27*MAXA(D13,F13)/1000 — F27 = F26×D15 (flow × drying period), D13/F13 saturation/moisture terms.
- **F35** = IF(O36>O35,O35,O38) — from Excel thermal chain.

So F37 is driven by moisture load (incoming air), not by a dew-point-only table.
