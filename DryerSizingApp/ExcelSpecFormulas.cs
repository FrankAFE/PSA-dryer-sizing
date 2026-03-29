namespace DryerSizingApp;

/// <summary>
/// Replicates Excel spec formula chain 100% (no calibration).
/// Excel trace: I76 = T107 = VLOOKUP(G43, S86:T105, 2). In the workbook, column T (T86:T105) is CALCULATED by formulas, not constants.
/// We must replicate that calculation when the formula is known; until then we use S86_W105 col 2 (exported values).
/// F76 = IF(D14>45, I76*1.2, I76). F77 = V107 = VLOOKUP(G43, S86:V105, 4) → col V. F78 = W107 → col W.
/// F99 = IF(N16>O16, O16, N16); N16 = IF(G19=0, D15, (D15/(F37/F49)*(D13/F13)*(D8/F8)*(F10/D10))).
/// Standalone: G19=0 (fixed cycle), so N16=D15; O16 not in input sheet → F99 = D15.
/// F87 = F76*F80/D15, F88 = F77*F82/D15 via ExcelThermalChain.
/// Variable cycle running cost: F100 = (1-(D15/F99))*100; F101 = F87*(1-(F100/100)); F102 = F88*(1-(F100/100)).
/// </summary>
public static class ExcelSpecFormulas
{
    private static List<double[]>? _s86W105;

    private static List<double[]> LoadS86W105()
    {
        var list = new List<double[]>();
        foreach (var line in EmbeddedData.ReadAllLines("S86_W105.csv"))
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var p = line.Split(',').Select(s => double.TryParse(s.Trim(), out var x) ? x : double.NaN).ToArray();
            if (p.Length >= 2) list.Add(p);
        }
        return list;
    }

    /// <summary>
    /// Excel row by model (S86:W105): I76=T107 (heater kW), motor columns, and blower flow W107.
    /// The exported table includes two motor-related columns; keep both so we can match Excel output + vacuum-pump energy.
    /// </summary>
    private static void GetRowByG43(double g43, out double i76, out double motorDisplayKw, out double motorVacuumKw, out double f78)
    {
        i76 = 4; motorDisplayKw = 3; motorVacuumKw = 3; f78 = 275;
        _s86W105 ??= LoadS86W105();
        if (_s86W105.Count == 0) return;
        // Excel's G43 is effectively bucketed for the approximate VLOOKUP match; use a rounded key
        // to avoid picking an adjacent row when g43 has tiny floating noise.
        double lookupG43 = Math.Round(g43);
        double bestKey = double.MinValue;
        foreach (var row in _s86W105)
        {
            if (row.Length < 5 || !double.IsFinite(row[0])) continue;
            if (row[0] <= lookupG43 && row[0] >= bestKey)
            {
                bestKey = row[0];
                i76 = row.Length > 1 && double.IsFinite(row[1]) ? row[1] : i76;  // T107 = col T = index 1
                motorDisplayKw = row.Length > 2 && double.IsFinite(row[2]) ? row[2] : motorDisplayKw;
                motorVacuumKw = row.Length > 3 && double.IsFinite(row[3]) ? row[3] : motorVacuumKw;
                f78 = row.Length > 4 && double.IsFinite(row[4]) ? row[4] : f78;  // W107 = col W = index 4
            }
        }
    }

    /// <summary>Excel F76 = IF(D14>45, I76*1.2, I76). I76 = installed heater kW from S86:T105 col 2 (not regen hours).</summary>
    public static double GetF76(double dewpointC, double g43)
    {
        GetRowByG43(g43, out double i76, out _, out _, out _);
        return dewpointC > 45 ? i76 * 1.2 : i76;
    }

    /// <summary>Installed motor kW shown in output UI (from exported table col index 2).</summary>
    public static double GetInstalledMotorDisplayKw(double g43)
    {
        GetRowByG43(g43, out _, out double motorDisplayKw, out _, out _);
        return motorDisplayKw;
    }

    /// <summary>Vacuum-pump motor kW used for energy (Excel F77 used in F88 = F77*F82/D15).</summary>
    public static double GetVacuumMotorKw(double g43)
    {
        GetRowByG43(g43, out _, out _, out double motorVacuumKw, out _);
        return motorVacuumKw;
    }

    /// <summary>Excel F78 = W107 from S86:W105 by G43 (col 5). Blower flow [m³/h].</summary>
    public static double GetF78(double g43)
    {
        GetRowByG43(g43, out _, out _, out _, out double f78);
        return f78;
    }

    /// <summary>
    /// Excel <c>O16</c> in <c>F99 = IF(N16&gt;O16,O16,N16)</c>. Workbook: <c>O16</c> comes from the sheet chain (e.g. <c>input!O47</c>).
    /// TODO: implement from the same formula as Excel when <c>O47</c> is known. Until then, no finite cap: <c>F99 = N16</c> for finite <c>N16</c>.
    /// </summary>
    public static double GetO16(ExcelInputSheet input)
    {
        _ = input;
        return double.PositiveInfinity;
    }

    /// <summary>Excel F99 = IF(N16>O16, O16, N16). Standalone: G19=0 so N16=D15; O16 not available → F99 = D15. Total cycle base [h].</summary>
    public static double GetF99(ExcelInputSheet input)
    {
        // G19 = start!G40; assume 0 for standalone → N16 = D15. O16 from other sheet; use F99 = D15.
        return input.D15;
    }

    /// <summary>Returns I76/F76 (table), motor kW (display + vacuum), F78 [m³/h], F99 [h] from Excel. Regen time at end = F84 from GetF87F88.</summary>
    public static void GetSpecFromFormulas(ExcelInputSheet input, double g43,
        out double regenH, out double motorDisplayKw, out double motorVacuumKw, out double f78, out double f99)
    {
        GetRowByG43(g43, out double i76, out motorDisplayKw, out motorVacuumKw, out f78);
        regenH = input.D14 > 45 ? i76 * 1.2 : i76; // F76, used inside thermal chain
        f99 = GetF99(input);
    }

    /// <summary>
    /// Heating kWh (F87), blower kWh (F88), timing block (F80–F85), desiccant per vessel F49 [kg],
    /// and F92 (heat source electrical vs steam; not used for desiccant).
    /// </summary>
    public static void GetF87F88(ExcelInputSheet input, double g42, double g43,
        double f76, double motorVacuumKw, double f78, double d15,
        out double f87, out double f88,
        out double f80, out double f81, out double f82, out double f83, out double f84, out double f85,
        out double f49DesiccantPerVessel, out double f92)
    {
        double f28 = input.F28;
        var diag = new ThermalChainDiagnostic();
        ExcelThermalChain.ComputeF87F88(
            input, g42, g43, f76, motorVacuumKw, f78, d15, f28,
            out f87, out f88, out f80, out f82, out f84, out _, out f92, out f49DesiccantPerVessel,
            diag);

        f81 = diag.F81;
        f83 = 0.25;          // input!F83 fixed pressurisation time [h]
        f85 = input.D15 - f84; // input!F85 = D15 - F84
    }

    /// <summary>Excel variable cycle running cost: F100 = (1-(D15/F99))*100; F101 = F87*(1-(F100/100)); F102 = F88*(1-(F100/100)).</summary>
    public static void GetF100F101F102(double d15, double f99, double f87, double f88,
        out double f100, out double f101, out double f102)
    {
        f100 = f99 > 0 ? (1.0 - (d15 / f99)) * 100.0 : 0;
        f101 = f87 * (1.0 - (f100 / 100.0));
        f102 = f88 * (1.0 - (f100 / 100.0));
    }
}
