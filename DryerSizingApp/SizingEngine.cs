namespace DryerSizingApp;

/// <summary>
/// Public façade for VEHDD sizing. Delegates to ExcelBasedSizingEngine which mirrors the workbook formulas.
/// </summary>
public static class SizingEngine
{
    public static SizingResult Calculate(double fadM3h, double pressureBara, double inletTempC, double dewpointC)
    {
        // Keep the same front-door validation as before.
        // Keep only physical limits not already expressed on the input sheet; I7/I4 match workbook formulas.
        if (inletTempC - dewpointC >= 105 || pressureBara > 11 || inletTempC > 40)
        {
            return new SizingResult
            {
                Success = false,
                ValidationOk = false,
                ErrorMessage = "Input parameters out of standard range.",
                Model = "—"
            };
        }

        return ExcelBasedSizingEngine.Calculate(fadM3h, pressureBara, inletTempC, dewpointC);
    }
}

public record SizingResult
{
    public string? ErrorMessage { get; init; }
    public double WaterLoadKgPerCycle { get; init; }
    public double LoadFactorPercent { get; init; }
    public double FlowRefNm3h { get; init; }
    public bool Success { get; init; } = true;
    public bool ValidationOk { get; init; }
    public ExcelInputSheet? InputSheet { get; init; }
    public string Model { get; init; } = "VEHDD 333";
    public double VolumeFlowInletFixed { get; init; }
    public double VolumeFlowInletVar { get; init; }
    public double RefTempC { get; init; }
    public double OpTempMaxC { get; init; }
    public double MinPressureFixed { get; init; }
    public double MinPressureVar { get; init; }
    public double PressureDewPointC { get; init; }
    public double OutletTempC { get; init; }
    public double TotalCycleFixed { get; init; }
    public double DryingPeriodFixed { get; init; }
    public double RegenPeriodFixed { get; init; }
    public double HeatingKwhFixed { get; init; }
    public double BlowerKwhFixed { get; init; }
    public double BlowerFlowM3h { get; init; }
    public double TotalCycleVar { get; init; }
    public double DryingVar { get; init; }
    public double RegenVar { get; init; }
    public double HeatingVar { get; init; }
    public double BlowerVar { get; init; }
    public double DesiccantKg { get; init; }
    public double PressureDropBar { get; init; }
    public double HeizzeitHours { get; init; }
    public double LaufzeitVacuumpumpeHours { get; init; }
    public double InputF30 { get; init; }
    public double F80 { get; init; }
    public double F81 { get; init; }
    public double F82 { get; init; }
    public double F83 { get; init; }
    public double F84 { get; init; }
    public double F85 { get; init; }
    public double RequiredDesiccantKg { get; init; }
    public double ContactTimeActualSec { get; init; }
    public double ContactTimeRequiredSec { get; init; }
    public double InstalledHeaterKw { get; init; }
    public double InstalledMotorKw { get; init; }
}
