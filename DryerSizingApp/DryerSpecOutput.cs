namespace DryerSizingApp;

/// <summary>Plain-language report for heated VEHDD standalone sizing.</summary>
public static class DryerSpecOutput
{
    public static string Build(SizingResult r)
    {
        if (!string.IsNullOrEmpty(r.ErrorMessage))
            return r.ErrorMessage;

        return $@"Model: {r.Model}

Desiccant installed (per vessel): {r.DesiccantKg:F1} kg
Desiccant required (calc.):      {r.RequiredDesiccantKg:F1} kg
Water load per adsorption:       {r.WaterLoadKgPerCycle:F3} kg
Loading factor used:             {r.LoadFactorPercent:F1} %

Contact time (actual / min.):     {r.ContactTimeActualSec:F1} s / {r.ContactTimeRequiredSec:F1} s

Installed heater: {r.InstalledHeaterKw:F1} kW
Installed motor:  {r.InstalledMotorKw:F1} kW

Average heater (fixed half-cycle): {r.HeatingKwhFixed:F2} kWh/h   (variable): {r.HeatingVar:F2} kWh/h
Average motor  (fixed half-cycle): {r.BlowerKwhFixed:F2} kWh/h   (variable): {r.BlowerVar:F2} kWh/h

Regeneration timing (per vessel):
  Heating time:           {r.HeizzeitHours:F2} h
  Cooling time:           {r.F81:F2} h
  Vacuum pump runtime:    {r.LaufzeitVacuumpumpeHours:F2} h
  Pressurisation (+):     {r.F83:F2} h
  Total regen block:      {r.F84:F2} h

Fixed cycle:    total {r.TotalCycleFixed:F1} h   (drying {r.DryingPeriodFixed:F1} h, regen {r.RegenPeriodFixed:F1} h)
Variable cycle: total {r.TotalCycleVar:F1} h   (drying {r.DryingVar:F1} h, regen {r.RegenVar:F1} h)

Outlet temp (ref.): {r.OutletTempC:F0} °C   Δp (ref.): {r.PressureDropBar:F2} bar
";
    }
}
