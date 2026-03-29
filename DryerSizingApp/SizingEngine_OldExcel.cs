namespace DryerSizingApp;

/// <summary>
/// Sizing that mirrors the Excel workbook: uses ExcelInputSheet, ExcelModelSelection, ExcelThermalChain, ExcelSpecFormulas.
/// This is kept as a reference so we can restore Excel-identical behaviour for VEHDD without touching heatless paths.
/// </summary>
public static class ExcelBasedSizingEngine
{
    /// <summary>
    /// When <c>true</c> (default), use Excel’s VLOOKUP model only — same as the workbook for given inputs.
    /// When <c>false</c>, step up <c>G43</c> until desiccant/velocity/contact checks pass (extra C# behaviour, not a sheet formula).
    /// </summary>
    public static bool UseExcelModelOnly { get; set; } = true;

    public static SizingResult Calculate(double fadM3h, double pressureBara, double inletTempC, double dewpointC)
    {
        var input = ExcelInputSheet.FromInputs(fadM3h, pressureBara, inletTempC, dewpointC);

        bool valid = input.I7 == 1;
        double f26 = input.F26;

        // Pure Excel-based sizing: do not substitute any standalone/approximate results.
        double requiredDesiccantFromExcel = input.F37;
        double loadFactorFromExcel = ExcelThermalChain.GetInputSheetF35(input);

        // Model selection: X141/Z153/S23/G42/G43 chain from ExcelModelSelection.
        // Use the same pressure basis as the workbook input: D10 is bar(a).
        // Temperature input is the inlet temperature (AB142 = max(30, Tin)), which in our input mapping is D12.
        (double g42, double g43) = ExcelModelSelection.GetG42AndG43(input.D8, input.D10, input.D12);

        if (!UseExcelModelOnly)
            (g42, g43) = SizingEngineStepUp.StepUpUntilChecksPass(input, f26, g42, g43, requiredDesiccantFromExcel);
        string model = $"VEHDD {(int)Math.Round(g43)}";

        // Spec: regen F76, blower flow F78, cycle F99, heating F87, blower F88 from Excel formulas; desiccant per vessel = input!F49 (F46×F47×F39); outlet, pressure from spec table.
        double regenH, heatingKwh, blowerKwh, blowerFlowM3h, outletTempC, totalCycleFixed, dryingPeriodFixed;
        double totalCycleVar, dryingVar, regenVar, heatingVar, blowerVar, desiccantKg, pressureDropBar;
        ExcelSpecFormulas.GetSpecFromFormulas(input, g43, out double f76, out double motorDisplayKw, out double motorVacuumKw, out blowerFlowM3h, out double f99);

        // Excel: full cycle base = 2*D15; adsorption half-cycle = D15.
        totalCycleFixed = f99 * 2;
        dryingPeriodFixed = f99;
        ExcelSpecFormulas.GetF87F88(
            input, g42, g43, f76, motorVacuumKw, blowerFlowM3h, input.D15,
            out heatingKwh, out blowerKwh,
            out double f80, out double f81, out double f82, out double f83, out double f84, out double f85,
            out double f49DesiccantPerVessel, out _);
        // Excel UI shows regen time as F82 (vacuum pump run time); F84 = F82+F83 is internal.
        regenH = f82;

        // Variable cycle: Excel N16 = IF(G19=0,D15,(D15/(F37/F49)*(D13/F13)*(D8/F8)*(F10/D10))).
        // F99 = IF(N16>O16,O16,N16) — effective half-cycle [h]. Variable total = 2*F99, drying = F99.
        // O16 from workbook is input!O47 (not in our extract); use cap when O16 not available.
        double f37Required = requiredDesiccantFromExcel; // Excel: required desiccant = input!F37
        double n16Variable = input.D15;
        if (f37Required > 0 && f49DesiccantPerVessel > 0)
        {
            double d13 = ExcelThermalChain.GetD13(input);
            // Excel variable-cycle chain uses input!F13 (row 13): IF(G20=0,M20*F12/D12,N20).
            // Do NOT use start!G32 (ExcelThermalChain.GetF13) here.
            double f13 = ExcelThermalChain.GetInputSheetRow13F13(input);
            double d8 = input.D8;
            double f8 = input.F8;
            double f10 = input.F10;
            double d10 = input.D10;

            if (d13 > 0 && f13 > 0 && d8 > 0 && f8 > 0 && f10 > 0 && d10 > 0)
            {
                double term1 = input.D15 / (f37Required / f49DesiccantPerVessel);
                double term2 = d13 / f13;
                double term3 = d8 / f8;
                double term4 = f10 / d10;
                n16Variable = term1 * term2 * term3 * term4;
            }
        }
        double o16 = ExcelSpecFormulas.GetO16(input);
        double f99Var = (n16Variable > o16) ? o16 : n16Variable; // Excel: F99 = IF(N16>O16,O16,N16)
        totalCycleVar = f99Var * 2;
        dryingVar = f99Var;
        regenVar = f82;
        // Variable averages: F100 = (1-(D15/F99))*100; F101/F102 from F87/F88 and F100.
        ExcelSpecFormulas.GetF100F101F102(input.D15, f99Var, heatingKwh, blowerKwh, out _, out heatingVar, out blowerVar);
        // Desiccant per vessel = Excel input!F49 (F46×F47×F39), no lookup. Pressure drop, outlet temp: from table.
        desiccantKg = f49DesiccantPerVessel;
        ExcelThermalChain.GetVelocityAndContactTime(f26, g43, input.ActualDewpointC, input.I7, out _, out _, out double f52, out double f53);
        LookupTables.InterpolateSpecByModel(g43, out _, out _, out _, out pressureDropBar,
            out _, out _, out _, out _, out _, out outletTempC);

        // Workbook outlet temperature display is derived from F30 chain (H35 = ROUND(F30, ...)).
        // Use that instead of the spec-table outlet temp to keep "formula calculated" checks consistent.
        double f30 = ExcelThermalChain.GetF30FromExcel(input);
        // Display with 1 decimal to match Excel's C3 formatting in the comparison set.
        outletTempC = Math.Round(f30, 1, MidpointRounding.AwayFromZero);

        // Extra fields for reporting
        double waterLoadKgPerCycle = input.F28;
        double loadFactorPercent = loadFactorFromExcel;

        return new SizingResult
        {
            ErrorMessage = null,
            WaterLoadKgPerCycle = waterLoadKgPerCycle,
            LoadFactorPercent = loadFactorPercent,
            FlowRefNm3h = Math.Round(f26, 0),
            Success = valid,
            ValidationOk = valid,
            InputSheet = input,
            Model = model,
            VolumeFlowInletFixed = fadM3h,
            VolumeFlowInletVar = fadM3h,
            RefTempC = 20,
            OpTempMaxC = 40,
            MinPressureFixed = pressureBara,
            MinPressureVar = pressureBara,
            PressureDewPointC = dewpointC,
            OutletTempC = outletTempC,
            TotalCycleFixed = totalCycleFixed,
            DryingPeriodFixed = dryingPeriodFixed,
            RegenPeriodFixed = regenH,
            HeatingKwhFixed = heatingKwh,
            BlowerKwhFixed = blowerKwh,
            BlowerFlowM3h = blowerFlowM3h,
            TotalCycleVar = totalCycleVar,
            DryingVar = dryingVar,
            RegenVar = regenVar,
            HeatingVar = heatingVar,
            BlowerVar = blowerVar,
            DesiccantKg = desiccantKg,
            PressureDropBar = pressureDropBar,
            HeizzeitHours = f80,
            LaufzeitVacuumpumpeHours = f82,
            InputF30 = ExcelThermalChain.GetF30FromExcel(input),
            F80 = f80,
            F81 = f81,
            F82 = f82,
            F83 = f83,
            F84 = f84,
            F85 = f85,
            RequiredDesiccantKg = f37Required,
            ContactTimeActualSec = f52,
            ContactTimeRequiredSec = f53,
            InstalledHeaterKw = f76,
            InstalledMotorKw = motorDisplayKw
        };
    }
}

internal static partial class SizingEngineStepUp
{
    /// <summary>Step up model until desiccant (F49 ≥ F37), velocity (F50 ≤ F51) and contact time (F52 ≥ F53) are all OK. Required desiccant = input!F37 (formula).</summary>
    public static (double g42, double g43) StepUpUntilChecksPass(ExcelInputSheet input, double f26, double g42, double g43, double requiredDesiccant)
    {
        const int maxIterations = 25;
        for (int i = 0; i < maxIterations; i++)
        {
            ExcelSpecFormulas.GetSpecFromFormulas(input, g43, out _, out _, out double motorVacuumKw, out double f78, out _);
            double f76 = ExcelSpecFormulas.GetF76(input.D14, g43);
            ExcelThermalChain.ComputeF87F88(input, g42, g43, f76, motorVacuumKw, f78, input.D15, input.F28, out _, out _, out _, out _, out _, out _, out _, out double f49DesiccantPerVessel);
            ExcelThermalChain.GetVelocityAndContactTime(f26, g43, input.ActualDewpointC, input.I7,
                out double f50, out double f51, out double f52, out double f53);
            bool velocityOk = f50 <= f51 + 1e-6;
            // Excel displays contact times rounded; step-up boundary cases can differ by tiny float eps.
            // Compare at 2 decimals to avoid stepping up when Excel would accept the model.
            bool contactTimeOk = Math.Round(f52, 2) >= Math.Round(f53, 2);
            bool desiccantOk = f49DesiccantPerVessel >= requiredDesiccant - 1e-6;

            if (desiccantOk && velocityOk && contactTimeOk)
                return (g42, g43);

            double next = ExcelTables.GetNextModelOrCurrent(g43);
            if (next <= g43)
                return (g42, g43);
            g43 = next;
            g42 = ExcelTables.GetG42ForModel(g43);
        }
        return (g42, g43);
    }
}

