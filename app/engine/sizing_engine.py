"""
Simple sizing engine: 4 inputs → corrected flow and basic results.
Start simple; extend with more parameters and formulas later.
"""
from typing import Any


class SizingEngine:
    """
    Inputs (for now):
      flow_m3h       – volumetric flow into dryer (m³/h)
      pressure_bara – operating pressure (bara)
      inlet_temp_c  – inlet temperature (°C)
      dewpoint_c    – required pressure dew point (°C)
    """

    def calculate(self, inputs: dict[str, Any]) -> dict[str, Any]:
        flow = inputs.get("flow_m3h")
        pressure = inputs.get("pressure_bara")
        t_inlet = inputs.get("inlet_temp_c")
        dewpoint = inputs.get("dewpoint_c")

        report = ["--- Input ---"]
        report.append(f"  Flow rate:          {flow} m³/h")
        report.append(f"  Operating pressure: {pressure} bara")
        report.append(f"  Inlet temperature: {t_inlet} °C")
        report.append(f"  Required dew point: {dewpoint} °C")

        missing = [k for k, v in inputs.items() if v is None]
        if missing:
            report.append("")
            report.append("Please fill in all four values.")
            return {"report": "\n".join(report)}

        # Corrected volume flow to reference conditions (1.01325 bara, 0°C)
        # Same idea as Excel: V_ref = V * (273.15/(273.15+T)) * (p/1.01325)
        t_k = 273.15 + t_inlet
        flow_ref = flow * (273.15 / t_k) * (pressure / 1.01325)
        flow_ref = round(flow_ref, 2)

        report.append("")
        report.append("--- Result ---")
        report.append(f"  Corrected flow (ref. 1.013 bar, 0°C):  {flow_ref} Nm³/h")
        report.append("")
        report.append("Use this value for dryer selection. More outputs (e.g. heater power) can be added here later.")

        return {
            "report": "\n".join(report),
            "flow_ref_nm3h": flow_ref,
            "all_models": None,  # Heated: single model from Excel; not implemented here
        }
