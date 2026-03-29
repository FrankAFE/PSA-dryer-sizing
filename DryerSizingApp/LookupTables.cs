namespace DryerSizingApp;

/// <summary>
/// Loads lookup data from embedded CSVs (no extra files to ship). All spec-related values from formulas or this data.
/// </summary>
public static class LookupTables
{
    /// <summary>D15 (drying period) by dew point °C. input!R74 = VLOOKUP(D14, Q68:R73, 2). Excel export has no header; VLOOKUP = largest col1 &lt;= lookup.</summary>
    public static double GetD15(double dewpointC)
    {
        var lines = EmbeddedData.ReadAllLines("D15_by_dewpoint.csv");
        if (lines.Length == 0) return dewpointC <= -30 ? 6 : (dewpointC <= -10 ? 4 : 2);

        double bestDp = double.MinValue;
        double resultD15 = 6;
        foreach (var line in lines)
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var parts = line.Split(',');
            if (parts.Length < 2 || !double.TryParse(parts[0].Trim(), out var dp)) continue;
            if (!double.TryParse(parts[1].Trim(), out var d15)) continue;
            if (dp <= dewpointC && dp >= bestDp) { bestDp = dp; resultD15 = d15; }
        }
        return bestDp > double.MinValue ? resultD15 : 6;
    }

    /// <summary>Spec row by dew point and F26 flow (legacy; standalone uses TryGetSpecByModel).</summary>
    public static bool TryGetSpec(double dewpointC, double f26,
        out double regenH, out double heatingKwh, out double blowerKwh, out double blowerFlowM3h, out double outletTempC,
        out double totalCycleVar, out double dryingVar, out double regenVar, out double heatingVar, out double blowerVar,
        out string model, out double volumeFlowFixed, out double volumeFlowVar, out double minPressureFixed, out double minPressureVar,
        out double opTempMax, out double desiccantKg, out double pressureDropBar)
    {
        regenH = 0; heatingKwh = 0; blowerKwh = 0; blowerFlowM3h = 0; outletTempC = 40;
        totalCycleVar = 0; dryingVar = 0; regenVar = 0; heatingVar = 0; blowerVar = 0;
        model = "VEHDD 333"; volumeFlowFixed = f26; volumeFlowVar = f26; minPressureFixed = 0; minPressureVar = 0;
        opTempMax = 30; desiccantKg = 219; pressureDropBar = 0.08;
        var lines = EmbeddedData.ReadAllLines("spec_by_dewpoint_flow.csv");
        if (lines.Length < 2) return false;
        if (lines.Length < 2) return false;
        for (int i = 1; i < lines.Length; i++)
        {
            var parts = lines[i].Split(',');
            if (parts.Length < 8) continue;
            if (!double.TryParse(parts[0].Trim(), out var dp)) continue;
            if (!double.TryParse(parts[1].Trim(), out var flowMin)) continue;
            if (!double.TryParse(parts[2].Trim(), out var flowMax)) continue;
            if (dewpointC > dp + 0.01) continue;
            if (f26 < flowMin || f26 > flowMax) continue;
            if (!double.TryParse(parts[3].Trim(), out regenH)) continue;
            if (!double.TryParse(parts[4].Trim(), out heatingKwh)) continue;
            if (!double.TryParse(parts[5].Trim(), out blowerKwh)) continue;
            if (!double.TryParse(parts[6].Trim(), out blowerFlowM3h)) continue;
            if (!double.TryParse(parts[7].Trim(), out outletTempC)) continue;
            if (parts.Length >= 13)
            {
                double.TryParse(parts[8].Trim(), out totalCycleVar);
                double.TryParse(parts[9].Trim(), out dryingVar);
                double.TryParse(parts[10].Trim(), out regenVar);
                double.TryParse(parts[11].Trim(), out heatingVar);
                double.TryParse(parts[12].Trim(), out blowerVar);
            }
            if (parts.Length >= 21)
            {
                if (!string.IsNullOrWhiteSpace(parts[13].Trim())) model = parts[13].Trim();
                double.TryParse(parts[14].Trim(), out volumeFlowFixed);
                double.TryParse(parts[15].Trim(), out volumeFlowVar);
                double.TryParse(parts[16].Trim(), out minPressureFixed);
                double.TryParse(parts[17].Trim(), out minPressureVar);
                double.TryParse(parts[18].Trim(), out opTempMax);
                double.TryParse(parts[19].Trim(), out desiccantKg);
                double.TryParse(parts[20].Trim(), out pressureDropBar);
            }
            return true;
        }
        return false;
    }

    /// <summary>True if spec_by_model has a row for this model number.</summary>
    public static bool HasSpecForModel(int modelNumber)
    {
        var lines = EmbeddedData.ReadAllLines("spec_by_model.csv");
        if (lines.Length < 2) return false;
        for (int i = 1; i < lines.Length; i++)
        {
            var p = lines[i].Split(',');
            if (p.Length >= 1 && int.TryParse(p[0].Trim(), out int m) && m == modelNumber)
                return true;
        }
        return false;
    }

    /// <summary>Standalone path: get spec by model number (333, 583, 917, ...) from spec_by_model.csv. Used as reference for interpolation.</summary>
    public static bool TryGetSpecByModel(double modelNumber,
        out double regenH, out double heatingKwh, out double blowerKwh, out double blowerFlowM3h, out double outletTempC,
        out double totalCycleVar, out double dryingVar, out double regenVar, out double heatingVar, out double blowerVar,
        out double desiccantKg, out double pressureDropBar)
    {
        regenH = 0; heatingKwh = 0; blowerKwh = 0; blowerFlowM3h = 0; outletTempC = 40;
        totalCycleVar = 0; dryingVar = 0; regenVar = 0; heatingVar = 0; blowerVar = 0;
        desiccantKg = 219; pressureDropBar = 0.08;
        var lines = EmbeddedData.ReadAllLines("spec_by_model.csv");
        if (lines.Length < 2) return false;
        int modelInt = (int)Math.Round(modelNumber);
        for (int i = 1; i < lines.Length; i++)
        {
            var p = lines[i].Split(',');
            if (p.Length < 13) continue;
            if (!int.TryParse(p[0].Trim(), out int m) || m != modelInt) continue;
            double.TryParse(p[1].Trim(), out regenH);
            double.TryParse(p[2].Trim(), out heatingKwh);
            double.TryParse(p[3].Trim(), out blowerKwh);
            double.TryParse(p[4].Trim(), out blowerFlowM3h);
            double.TryParse(p[5].Trim(), out desiccantKg);
            double.TryParse(p[6].Trim(), out pressureDropBar);
            double.TryParse(p[7].Trim(), out totalCycleVar);
            double.TryParse(p[8].Trim(), out dryingVar);
            double.TryParse(p[9].Trim(), out regenVar);
            double.TryParse(p[10].Trim(), out heatingVar);
            double.TryParse(p[11].Trim(), out blowerVar);
            if (p.Length >= 13) double.TryParse(p[12].Trim(), out outletTempC);
            return true;
        }
        return false;
    }

    /// <summary>Reference spec row for interpolation (model number + all spec fields).</summary>
    private record RefSpec(int Model, double RegenH, double HeatingKwh, double BlowerKwh, double BlowerFlowM3h,
        double DesiccantKg, double PressureDropBar, double TotalCycleVar, double DryingVar, double RegenVar, double HeatingVar, double BlowerVar, double OutletTempC);

    /// <summary>Load reference specs from spec_by_model.csv (used to interpolate for any model).</summary>
    private static List<RefSpec>? _refSpecs;

    private static List<RefSpec> LoadRefSpecs()
    {
        var list = new List<RefSpec>();
        var lines = EmbeddedData.ReadAllLines("spec_by_model.csv");
        for (int i = 1; i < lines.Length; i++)
        {
            var p = lines[i].Split(',');
            if (p.Length < 13) continue;
            if (!int.TryParse(p[0].Trim(), out int m)) continue;
            double.TryParse(p[1].Trim(), out double regenH);
            double.TryParse(p[2].Trim(), out double heatingKwh);
            double.TryParse(p[3].Trim(), out double blowerKwh);
            double.TryParse(p[4].Trim(), out double blowerFlowM3h);
            double.TryParse(p[5].Trim(), out double desiccantKg);
            double.TryParse(p[6].Trim(), out double pressureDropBar);
            double.TryParse(p[7].Trim(), out double totalCycleVar);
            double.TryParse(p[8].Trim(), out double dryingVar);
            double.TryParse(p[9].Trim(), out double regenVar);
            double.TryParse(p[10].Trim(), out double heatingVar);
            double.TryParse(p[11].Trim(), out double blowerVar);
            double outletTempC = 40;
            if (p.Length > 12) double.TryParse(p[12].Trim(), out outletTempC);
            list.Add(new RefSpec(m, regenH, heatingKwh, blowerKwh, blowerFlowM3h, desiccantKg, pressureDropBar,
                totalCycleVar, dryingVar, regenVar, heatingVar, blowerVar, outletTempC));
        }
        return list.OrderBy(r => r.Model).ToList();
    }

    /// <summary>Obsolete: required desiccant = input!F37 (formula). Kept for compatibility.</summary>
    [Obsolete("Required desiccant = input.F37 (Excel formula).")]
    public static double RequiredDesiccantKg(double f26, double d15, double dewpointC)
    {
        double factor = dewpointC <= -60 ? 0.30 : dewpointC <= -50 ? 0.38 : dewpointC <= -40 ? 0.33 : dewpointC <= -20 ? 0.28 : 0.22;
        double required = f26 * d15 * factor;
        return Math.Max(50, Math.Round(required, 0));
    }

    /// <summary>Desiccant capacity [kg] for a given model (from spec_by_model / interpolation).</summary>
    public static double GetDesiccantForModel(double modelNumber)
    {
        InterpolateSpecByModel(modelNumber, out _, out _, out double desiccantKg, out _, out _, out _, out _, out _, out _, out _);
        return desiccantKg;
    }

    /// <summary>Interpolate spec fields by model number using reference rows (333, 583, 917, 1056). Regen and blower_flow from S86 or spec_by_model.</summary>
    public static void InterpolateSpecByModel(double modelNumber,
        out double heatingKwh, out double blowerKwh, out double desiccantKg, out double pressureDropBar,
        out double totalCycleVar, out double dryingVar, out double regenVar, out double heatingVar, out double blowerVar,
        out double outletTempC)
    {
        heatingKwh = 6.3; blowerKwh = 2.1; desiccantKg = 219; pressureDropBar = 0.08;
        totalCycleVar = 21.2; dryingVar = 10.6; regenVar = 3.9; heatingVar = 3.5; blowerVar = 1.2;
        outletTempC = 40;
        _refSpecs ??= LoadRefSpecs();
        if (_refSpecs.Count < 2) return;
        double m = modelNumber;
        var a = _refSpecs[0];
        var b = _refSpecs[_refSpecs.Count - 1];
        if (m <= a.Model)
        {
            heatingKwh = a.HeatingKwh; blowerKwh = a.BlowerKwh; desiccantKg = a.DesiccantKg; pressureDropBar = a.PressureDropBar;
            totalCycleVar = a.TotalCycleVar; dryingVar = a.DryingVar; regenVar = a.RegenVar; heatingVar = a.HeatingVar; blowerVar = a.BlowerVar;
            outletTempC = a.OutletTempC;
            return;
        }
        if (m >= b.Model)
        {
            heatingKwh = b.HeatingKwh; blowerKwh = b.BlowerKwh; desiccantKg = b.DesiccantKg; pressureDropBar = b.PressureDropBar;
            totalCycleVar = b.TotalCycleVar; dryingVar = b.DryingVar; regenVar = b.RegenVar; heatingVar = b.HeatingVar; blowerVar = b.BlowerVar;
            outletTempC = b.OutletTempC;
            return;
        }
        RefSpec? lo = null, hi = null;
        foreach (var r in _refSpecs)
        {
            if (r.Model <= m) lo = r;
            if (r.Model >= m && hi == null) { hi = r; break; }
        }
        if (lo == null)
        {
            hi = _refSpecs[0];
            heatingKwh = hi.HeatingKwh; blowerKwh = hi.BlowerKwh; desiccantKg = hi.DesiccantKg; pressureDropBar = hi.PressureDropBar;
            totalCycleVar = hi.TotalCycleVar; dryingVar = hi.DryingVar; regenVar = hi.RegenVar; heatingVar = hi.HeatingVar; blowerVar = hi.BlowerVar;
            outletTempC = hi.OutletTempC;
            return;
        }
        if (hi == null)
        {
            heatingKwh = lo.HeatingKwh; blowerKwh = lo.BlowerKwh; desiccantKg = lo.DesiccantKg; pressureDropBar = lo.PressureDropBar;
            totalCycleVar = lo.TotalCycleVar; dryingVar = lo.DryingVar; regenVar = lo.RegenVar; heatingVar = lo.HeatingVar; blowerVar = lo.BlowerVar;
            outletTempC = lo.OutletTempC;
            return;
        }
        if (lo.Model == hi.Model)
        {
            heatingKwh = lo.HeatingKwh; blowerKwh = lo.BlowerKwh; desiccantKg = lo.DesiccantKg; pressureDropBar = lo.PressureDropBar;
            totalCycleVar = lo.TotalCycleVar; dryingVar = lo.DryingVar; regenVar = lo.RegenVar; heatingVar = lo.HeatingVar; blowerVar = lo.BlowerVar;
            outletTempC = lo.OutletTempC;
            return;
        }
        double t = (m - lo.Model) / (hi.Model - lo.Model);
        heatingKwh = lo.HeatingKwh + t * (hi.HeatingKwh - lo.HeatingKwh);
        blowerKwh = lo.BlowerKwh + t * (hi.BlowerKwh - lo.BlowerKwh);
        desiccantKg = lo.DesiccantKg + t * (hi.DesiccantKg - lo.DesiccantKg);
        pressureDropBar = lo.PressureDropBar + t * (hi.PressureDropBar - lo.PressureDropBar);
        totalCycleVar = lo.TotalCycleVar + t * (hi.TotalCycleVar - lo.TotalCycleVar);
        dryingVar = lo.DryingVar + t * (hi.DryingVar - lo.DryingVar);
        regenVar = lo.RegenVar + t * (hi.RegenVar - lo.RegenVar);
        heatingVar = lo.HeatingVar + t * (hi.HeatingVar - lo.HeatingVar);
        blowerVar = lo.BlowerVar + t * (hi.BlowerVar - lo.BlowerVar);
        outletTempC = lo.OutletTempC + t * (hi.OutletTempC - lo.OutletTempC);
    }
}
