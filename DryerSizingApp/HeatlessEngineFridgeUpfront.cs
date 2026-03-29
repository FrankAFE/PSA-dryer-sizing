using System;
using System.Globalization;

namespace DryerSizingApp;

/// <summary>
/// Heatless dryer sizing when a refrigeration dryer is installed upfront.
/// In the Excel sizing, this function is activated on the start sheet in cells G24 and G25
/// (input kalt!F15 = start!G24, input kalt!F16 = start!G25; other formulas use IF(start!G24=0,...)).
/// When active, start!F49, F62, F63, F64, etc. come from 'datasheet kalt', fed by 'input kalt' and 'factor kalt'.
/// This implementation uses the same heatless formula chain with "after fridge" conditions
/// at the desiccant inlet (cooler temp, fridge outlet dew point). The existing <see cref="HeatlessEngine"/>
/// remains the "normal" path (start!G24=0). For exact Excel parity, the full factor kalt / datasheet kalt
/// chain could be implemented using the same tables and formulas as the workbook.
/// </summary>
public static class HeatlessEngineFridgeUpfront
{
    /// <summary>
    /// Default inlet temperature at desiccant inlet when air comes from a refrigeration dryer (typical 3–10 °C).
    /// Excel: input kalt gets start!G16 (loading), start!G19 (dew point), etc.; after fridge air is cooler.
    /// </summary>
    private const double DefaultAfterFridgeInletTempC = 5.0;

    /// <summary>
    /// When fridge outlet dew point is not specified, use this value (typical fridge PDP +3 to +5 °C).
    /// </summary>
    private const double DefaultFridgeOutletDewpointC = 3.0;

    /// <summary>
    /// Calculate heatless dryer size with refrigeration dryer upfront (activated by start!G24 and start!G25).
    /// Uses the same formula chain as <see cref="HeatlessEngine"/> but with "after fridge" conditions
    /// at the desiccant inlet (cooler temp, fridge outlet dew point), so the required capacity is lower.
    /// </summary>
    /// <param name="flowM3h">Volume flow rate (m³/h) at line conditions.</param>
    /// <param name="pressureBara">Operating pressure (bar a).</param>
    /// <param name="inletTempC">Main line inlet temperature (°C) — used only for reference in report when fridge is used.</param>
    /// <param name="dewpointC">Required pressure dew point (°C) at outlet — used only for reference when fridge is used.</param>
    /// <param name="fridgeOutletDewpointC">Dew point at fridge outlet (°C), e.g. +3. This is the moisture load at desiccant inlet. If null, uses default.</param>
    /// <param name="afterFridgeInletTempC">Temperature at desiccant inlet after fridge (°C). If null, uses default.</param>
    /// <returns>Same result type as HeatlessEngine, with report indicating "refrigeration dryer upstream".</returns>
    public static HeatlessEngine.Result Calculate(
        double flowM3h,
        double pressureBara,
        double inletTempC,
        double dewpointC,
        double? fridgeOutletDewpointC = null,
        double? afterFridgeInletTempC = null)
    {
        double atDesiccantTemp = afterFridgeInletTempC ?? DefaultAfterFridgeInletTempC;
        double atDesiccantDewpoint = fridgeOutletDewpointC ?? DefaultFridgeOutletDewpointC;

        // Size the desiccant dryer for the air *at desiccant inlet* (after fridge): same flow and pressure, but cooler and pre-dried.
        HeatlessEngine.Result result = HeatlessEngine.Calculate(flowM3h, pressureBara, atDesiccantTemp, atDesiccantDewpoint);

        // Prepend fridge-upstream notice to the report (same result numbers, different header).
        string header = "=============================\r\n"
            + "ADSORPTION DRYER SIZING (WITH REFRIGERATION DRYER UPSTREAM)\r\n"
            + "=============================\r\n\r\n"
            + "Line conditions (before fridge): "
            + FormattableString.Invariant($"{flowM3h:F0} m³/h, {pressureBara:F1} bar a, {inletTempC:F0} °C inlet, {dewpointC:F0} °C PDP required.\r\n")
            + FormattableString.Invariant($"Desiccant inlet (after fridge): {atDesiccantTemp:F0} °C, {atDesiccantDewpoint:F0} °C PDP (fridge outlet).\r\n\r\n");

        string body = result.Report;
        // Skip the first "=============" block from the inner report so we don't duplicate
        int idx = body.IndexOf("INLET CONDITIONS::", StringComparison.Ordinal);
        if (idx > 0)
            body = body.Substring(idx);

        string report = result.IsOutOfRange ? result.Report : (header + body);

        return new HeatlessEngine.Result(
            report,
            result.FlowRefNm3h,
            result.PrimaryModel,
            result.AllModels,
            result.PurgeFixed,
            result.PurgeVariable,
            result.LookupKeyN28OverK41,
            result.DesiccantActualKg,
            result.DesiccantRequiredKg,
            result.VelocityMps,
            result.ContactActualSec,
            result.ContactRequiredSec,
            result.F63,
            result.D16,
            result.VariableCycleHalfMin,
            result.VariableCycleFullMin,
            result.FixedCycleHalfMin,
            result.FixedCycleFullMin,
            result.IsOutOfRange);
    }
}
