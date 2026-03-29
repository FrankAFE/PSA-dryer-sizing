# Fixed test case – app must match Excel

**Input (single source of truth):**
| Parameter | Value | Excel cell |
|-----------|--------|------------|
| Volumenstrom (FAD) | 2000 m³/h | start!G21 = input!D8 |
| Operating pressure | 7 bar(a) | start!G25 = input!D10 |
| Inlet temperature | 40 °C | start!G27 = input!D11 |
| Required dew point | -40 °C | start!G33 = input!D14 |

---

## Reference: Excel output (from workbook for this input)

### Flow / base
| Parameter | Excel value | Unit |
|-----------|-------------|------|
| Volumenstrom (at inlet) | 2000 | m³/h |
| Betriebsvolumenstrom (F26) | 305.21 | m³/h |
| Model | VEHDD 1056 | |

### Operational parameters (fixed cycle / variable cycle)
| Parameter | Fixed | Variable | Unit |
|-----------|--------|----------|------|
| volume flow rate at inlet | 2000 | 2000 | m³/h |
| referring to 1 bar and | 20 | 20 | °C |
| operation temperature max. | 40 | 40 | °C |
| relative humidity | 100 | 100 | % |
| operation pressure min. | 7.0 | 7.0 | bar(a) |
| pressure dew point | -40 | -40 | °C |
| outlet temperature | 60 | 60 | °C |
| total cycle | 12.0 | 13.5 | h |
| drying period | 6.0 | 6.7 | h |
| regeneration period | 4.2 | 4.2 | h |
| power of heating on average | 20.2 | 18.0 | kWh/h |
| power of blower on average | 4.1 | 3.6 | kWh/h |
| volume flow rate of blower | 900 | | m³/h |
| regeneration end temperature | 98 | | °C |

### Desiccant
| Parameter | Excel value | Unit |
|-----------|-------------|------|
| desiccant per vessel | 677 | kg |
| pressure drop dryer | 0.09 | bar |

---

## App output (current)

We will update this section after each change until it matches the Excel table above.

---

## Mismatch list

Once you paste Excel figures, we will list any parameter where app ≠ Excel and fix them one by one. No new test parameters until this case matches.
