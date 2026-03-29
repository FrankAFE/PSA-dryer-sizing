"""
Heatless dryer sizing engine (C-HDD-N / HDD).
Outputs all possible models when sizing falls in overlap zone (C-HDD-N 45, HDD 39, HDD 53).
"""
from typing import Any


# O2:R27 lookup: (key m³/h, Größe P, Q, R). J43=1 uses column P.
# Keys in ascending order for VLOOKUP. 30 L/s=108, 45 L/s=162, 39 L/s=140.4, 53 L/s=190.8.
O2_R27_LOOKUP = [
    (0, 2, 2, 7),
    (8.5, 4, 4, 10),
    (17, 7, 7, 15),
    (25.5, 10, 10, 20),
    (34, 15, 15, 30),
    (65, 20, 20, 45),
    (90, 30, 30, 200),
    (108, 30, 30, 200),    # C-HDD-N 30: 30 L/s
    (140.4, 39, 39, 200),  # HDD 39: 39 L/s
    (162, 45, 45, 300),   # C-HDD-N 45: 45 L/s
    (190.8, 53, 53, 300), # HDD 53: 53 L/s
    (9999, 67, 67, 400),  # HDD 67+ (placeholder; extend with full table)
]

# Overlap zone: nominal flow (m³/h) where C-HDD-N 45, HDD 39, HDD 53 all apply
OVERLAP_NOMINAL_MIN = 130   # ~HDD 39 lower bound
OVERLAP_NOMINAL_MAX = 200   # ~HDD 53 upper bound
OVERLAP_MODELS = ["C-HDD-N 45", "HDD 39", "HDD 53"]


def _model_name(size: int) -> str:
    """C-HDD-N for 2-46 (except 39); HDD for 39, 53+."""
    if size in (39, 53) or size >= 67:
        return f"HDD {size}"
    return f"C-HDD-N {size}"


def _vlookup(key: float, table: list[tuple], col: int) -> int:
    """VLOOKUP: find largest row where table[row][0] <= key, return table[row][col]."""
    result = None
    for row in table:
        if row[0] <= key:
            result = row[col]
        else:
            break
    return int(result) if result is not None else 2


def _k41(dewpoint_c: float, inlet_temp_c: float) -> float:
    """K41 = IF(K40>1,1,K40)/K42. K38=sqrt(40*0.46), K39=sqrt(D15*0.46), K40=(K38/K39)^(K39/K38), K42=IF(sqrt(D15/55)<1,1,sqrt(D15/55))."""
    import math
    d15 = abs(dewpoint_c)  # Drucktaupunkt abs
    if d15 <= 0:
        d15 = 1
    k38 = math.sqrt(40 * 0.46)
    k39 = math.sqrt(d15 * 0.46)
    k40 = (k38 / k39) ** (k39 / k38)
    k42 = max(1.0, math.sqrt(d15 / 55))
    k41 = min(1.0, k40) / k42
    return k41 if k41 > 0 else 1.0


def _k30(inlet_temp_c: float) -> float:
    """K30 by inlet temp: 40°C→0.88, 35°C→1.0, 25-30°C→1.03."""
    if inlet_temp_c >= 40:
        return 0.88
    if inlet_temp_c >= 35:
        return 1.0
    return 1.03


class HeatlessEngine:
    """
    Heatless dryer sizing. Returns all possible models when in overlap zone.
    Excel: N28 = (D8/R28*8/D11/K30)-0.001, Q28 = VLOOKUP(N28/K41, O2:R27, J43+1)
    """

    def calculate(
        self,
        flow_m3h: float,
        pressure_bara: float,
        inlet_temp_c: float,
        dewpoint_c: float,
        *,
        r28: float = 1.0,
        j43: int = 1,
    ) -> dict[str, Any]:
        """
        Returns report, flow_ref_nm3h, primary_model, and all_models.
        all_models: list of all possible model names (e.g. ["C-HDD-N 45", "HDD 39", "HDD 53"] in overlap).
        """
        k30 = _k30(inlet_temp_c)
        k41 = _k41(dewpoint_c, inlet_temp_c)

        # N28 = (D8/R28*8/D11/K30) - 0.001
        n28 = (flow_m3h / r28 * 8 / pressure_bara / k30) - 0.001
        n28 = max(0, n28)

        # Q28 = VLOOKUP(N28/K41, O2:R27, J43+1) → Größe
        lookup_key = n28 / k41
        primary_grosse = _vlookup(lookup_key, O2_R27_LOOKUP, j43)

        primary_model = _model_name(primary_grosse)

        # All possible models: in overlap zone return all three
        nominal_flow = n28 / k41  # approximate nominal m³/h for overlap check
        if OVERLAP_NOMINAL_MIN <= nominal_flow <= OVERLAP_NOMINAL_MAX:
            all_models = OVERLAP_MODELS.copy()
        else:
            all_models = [primary_model]

        # Corrected flow
        t_k = 273.15 + inlet_temp_c
        flow_ref = flow_m3h * (273.15 / t_k) * (pressure_bara / 1.01325)

        report = [
            "--- Heatless dryer sizing ---",
            f"  Flow: {flow_m3h} m³/h @ {pressure_bara} bar(a), {inlet_temp_c}°C",
            f"  Dew point: {dewpoint_c} °C",
            f"  N28/K41: {lookup_key:.2f}",
            "",
            "--- All possible models ---",
        ]
        for m in all_models:
            report.append(f"  • {m}")
        report.append("")
        report.append(f"  Corrected flow (ref): {flow_ref:.2f} Nm³/h")

        return {
            "report": "\n".join(report),
            "flow_ref_nm3h": round(flow_ref, 2),
            "primary_model": primary_model,
            "all_models": all_models,
            "n28": n28,
            "lookup_key": lookup_key,
        }
