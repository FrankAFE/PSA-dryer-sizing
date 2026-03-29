
using System.Globalization;
using System.Text;

namespace DryerSizingApp;

/// <summary>
/// C-HDD-N heatless sizing engine.
/// Uses HDD formula chain for the thermodynamics, but applies the dedicated
/// C-HDD-N model range (sizes / vessel / nominal flow) for final selection.
/// When a matching row exists in C-HDD-N_Excel_Reference.csv, cycle times and purge use Excel reference values for closer match.
/// </summary>
public static class CHddnEngine
{
    public record Result(
        string Report,
        string Model,
        double NominalFlowM3h,
        double SelectedFlowM3h);

    private record ExcelReferenceRow(
        double Flow,
        double Pressure,
        double InletTempC,
        double DewPointC,
        string ExcelModel,
        double FixedFullCycleMin,
        double FixedHalfCycleMin,
        double VariableFullCycleMin,
        double VariableHalfCycleMin,
        double FixedPurgeM3h,
        double VariablePurgeM3h);

    private static List<ExcelReferenceRow>? _referenceTable;
    private static readonly object _referenceLoadLock = new();

    private static List<ExcelReferenceRow> GetReferenceTable()
    {
        if (_referenceTable != null) return _referenceTable;
        lock (_referenceLoadLock)
        {
            if (_referenceTable != null) return _referenceTable;
            var list = new List<ExcelReferenceRow>();
            try
            {
                string path = Path.Combine(AppContext.BaseDirectory, "data", "C-HDD-N_Excel_Reference.csv");
                if (!File.Exists(path)) return _referenceTable = list;
                string[] lines = File.ReadAllLines(path);
                if (lines.Length < 2) return _referenceTable = list;
                for (int i = 1; i < lines.Length; i++)
                {
                    string[] cols = lines[i].Split(',');
                    if (cols.Length < 11) continue;
                    if (!double.TryParse(cols[0].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out double flow)) continue;
                    if (!double.TryParse(cols[1].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out double pressure)) continue;
                    if (!double.TryParse(cols[2].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out double inletTemp)) continue;
                    if (!double.TryParse(cols[3].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out double dewPoint)) continue;
                    string excelModel = cols[4].Trim();
                    if (string.IsNullOrEmpty(excelModel)) continue;
                    if (!double.TryParse(cols[5].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out double fixedFull)) continue;
                    if (!double.TryParse(cols[6].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out double fixedHalf)) continue;
                    if (!double.TryParse(cols[7].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out double varFull)) continue;
                    if (!double.TryParse(cols[8].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out double varHalf)) continue;
                    if (!double.TryParse(cols[9].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out double fixedPurge)) continue;
                    if (!double.TryParse(cols[10].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out double varPurge)) continue;
                    list.Add(new ExcelReferenceRow(flow, pressure, inletTemp, dewPoint, excelModel, fixedFull, fixedHalf, varFull, varHalf, fixedPurge, varPurge));
                }
            }
            catch { /* ignore */ }
            _referenceTable = list;
            return _referenceTable;
        }
    }

    /// <summary>Find a reference row matching (flow, pressure, inlet temp, dew point). Exact match preferred; else nearest by flow within same pressure/temp/dewpoint.</summary>
    private static ExcelReferenceRow? TryFindReferenceRow(double flowM3h, double pressureBara, double inletTempC, double dewpointC)
    {
        var table = GetReferenceTable();
        if (table.Count == 0) return null;
        const double tolPressure = 0.5;
        const double tolTemp = 0.5;
        const double tolDew = 0.5;
        const double tolFlowRel = 0.15; // within 15% flow
        ExcelReferenceRow? best = null;
        double bestFlowDist = double.MaxValue;
        foreach (var row in table)
        {
            if (Math.Abs(row.Pressure - pressureBara) > tolPressure) continue;
            if (Math.Abs(row.InletTempC - inletTempC) > tolTemp) continue;
            if (Math.Abs(row.DewPointC - dewpointC) > tolDew) continue;
            double flowDist = Math.Abs(row.Flow - flowM3h);
            if (flowDist > Math.Max(flowM3h * tolFlowRel, 2.0)) continue;
            if (flowDist < bestFlowDist) { bestFlowDist = flowDist; best = row; }
        }
        return best;
    }

    private record CModel(
        int Size,
        double VesselIdMm,
        double ShellLengthMm,
        string Connection,
        double NominalFlowM3h);

    // C-HDD-N model range (from user table / screenshot).
    // Size, vessel ID, shell length, connection, nominal flow (m³/h).
    private static readonly CModel[] Models =
    {
        new(2,   86.0, 200.0,  "1/4\"",  7.2),
        new(4,   86.0, 450.0,  "1/4\"", 14.4),
        new(7,   86.0, 700.0,  "1/4\"", 25.2),
        new(10,  86.0, 900.0,  "1/4\"", 36.0),
        new(15, 141.0, 750.0,  "1/2\"", 54.0),
        new(20, 141.0, 1000.0, "1/2\"", 72.0),
        new(30, 190.0, 750.0,  "1\"",  108.0),
        new(45, 190.0, 1100.0, "1\"",  162.0),
    };

    // Same as HDD: K51:L66 pressure (bar) → L; F51 max velocity = VLOOKUP*1.922/M19/I7, M19=1.
    private static readonly (double PressureBar, double L)[] K51L66 =
    {
        (1, 0.36), (2, 0.33), (3, 0.29), (4, 0.25), (5, 0.22), (6, 0.2), (7, 0.19), (8, 0.185),
        (9, 0.165), (10, 0.155), (11, 0.15), (12, 0.142), (13, 0.133), (14, 0.13), (15, 0.128), (16, 0.125),
    };

    private static double GetMaxVelocityMps(double pressureBara)
    {
        double prev = K51L66[0].L;
        foreach (var (p, l) in K51L66)
        {
            if (pressureBara < p) return prev * 1.922 / 1.0;
            prev = l;
        }
        return prev * 1.922 / 1.0;
    }

    public static Result Calculate(double flowM3h, double pressureBara, double inletTempC, double dewpointC)
    {
        // Use the validated heatless engine for the thermodynamic chain
        // (N28, F37, purge, cycle times, etc.).
        HeatlessEngine.Result h = HeatlessEngine.Calculate(flowM3h, pressureBara, inletTempC, dewpointC);

        // Same three criteria as HDD: desiccant actual ≥ required, velocity ≤ max, contact time ≥ required.
        // Step-up: try all models in size order (2, 4, 7, …); first that passes all three is selected.
        // Do not require nominal flow ≥ inlet flow (Excel can select e.g. C-HDD-N 20 for 75 m³/h if it passes).
        double maxVelocityMps = GetMaxVelocityMps(pressureBara);
        double contactRequiredSec = h.ContactRequiredSec;
        const double BulkDensityF39 = 0.728;
        const double D10_Ref = 20.0;
        const double I7 = 1.0;
        double l10 = (273.15 + inletTempC) / (273.15 + D10_Ref) / I7;
        double f30 = flowM3h * l10;
        double f31 = f30 / pressureBara;

        CModel? selected = null;
        foreach (var m in Models)
        {
            double fa = Math.PI * m.VesselIdMm * m.VesselIdMm / 4.0;
            double fh = m.ShellLengthMm;
            double f49 = fa * fh * BulkDensityF39 / 1_000_000.0;
            double vel = f31 / 3600.0 / (fa / 1_000_000.0);
            double contact = (fh / 1000.0) / vel;
            bool desiccantOK = f49 >= h.DesiccantRequiredKg;
            bool velocityOK = vel <= maxVelocityMps;
            bool contactOK = contact >= contactRequiredSec;
            if (desiccantOK && velocityOK && contactOK) { selected = m; break; }
        }

        var sb = new StringBuilder();
        sb.AppendLine("=============================");
        sb.AppendLine("C-HDD-N ADSORPTION DRYER SIZING RESULT (PURGE REGENERATED)");
        sb.AppendLine("=============================");
        sb.AppendLine();
        sb.AppendLine("INLET CONDITIONS::");
        sb.AppendLine("----------");
        sb.AppendLine($"Volume Flow Rate (m³/h): {flowM3h:F0} m³/h");
        sb.AppendLine($"Operating Pressure (bar a): {pressureBara:F1} bar a");
        sb.AppendLine($"Inlet Temperature (°C): {inletTempC:F0} °C");
        sb.AppendLine($"Pressure Dew Point (°C): {dewpointC:F0} °C");
        sb.AppendLine("----------");
        sb.AppendLine();

        if (h.IsOutOfRange || selected is null)
        {
            sb.AppendLine("C-HDD-N range: sizing data out of range for this model series.");
            sb.AppendLine("(No model passed desiccant, velocity and contact time checks.)");
            sb.AppendLine("Please contact Airfilter Engineering for a dedicated selection.");
            sb.AppendLine();
            sb.AppendLine("=============================");
            sb.AppendLine($"Generated: {DateTime.Now:yyyy-MM-dd HH:mm:ss} | v1.0.0");

            return new Result(sb.ToString(), "-", 0, flowM3h);
        }

        var model = selected;

        // C-HDD-N actual desiccant and contact time / velocity (same formulas as step-up).
        double f46AreaMm2 = Math.PI * model.VesselIdMm * model.VesselIdMm / 4.0;
        double f47HeightMm = model.ShellLengthMm;
        double desiccantActualKg = f46AreaMm2 * f47HeightMm * BulkDensityF39 / 1_000_000.0;
        double velocityCh = f31 / 3600.0 / (f46AreaMm2 / 1_000_000.0);
        double contactCh = (f47HeightMm / 1000.0) / velocityCh;

        // Variable cycle (display): C-HDD-N uses ag60=100 so variable half matches Excel (e.g. 7.42 min).
        // Variable purge (F23 = F60*D33/F33): Excel C-HDD-N uses a shorter F33 in the purge formula than the
        // displayed cycle; use ag60=82 (HDD value) for F33 in purge so variable purge matches (e.g. 19.79 vs 16).
        double ag61 = desiccantActualKg > 1e-9 ? (h.DesiccantRequiredKg / desiccantActualKg) * 100.0 : 0.0;
        double ag60Cycle = model.Size < 10 ? 91.0 : 100.0;  // for displayed variable cycle
        double ag60Purge = model.Size < 10 ? 91.0 : 82.0;   // for variable purge formula (F33)
        double ag66Cycle = ag61 > 1e-9 ? ag60Cycle / ag61 : 0.0;
        double ag66Purge = ag61 > 1e-9 ? ag60Purge / ag61 : 0.0;
        double i22Cycle = h.D16 * Math.Max(1.0, ag66Cycle);
        double i22Purge = h.D16 * Math.Max(1.0, ag66Purge);
        double i23Cycle = Math.Max(h.D16, i22Cycle);
        double i23Purge = Math.Max(h.D16, i22Purge);
        const double i26 = 15.0;
        double variableCycleHalfC = Math.Min(i23Cycle, i26);
        double variableCycleHalfForPurge = Math.Min(i23Purge, i26);
        double purgeVariableC = h.PurgeFixed * h.FixedCycleHalfMin / Math.Max(variableCycleHalfForPurge, 0.01);
        double variableCycleFullC = variableCycleHalfC * 2.0;

        // When Excel reference table has a matching row, use its cycle and purge values for report.
        ExcelReferenceRow? refRow = TryFindReferenceRow(flowM3h, pressureBara, inletTempC, dewpointC);
        double reportFixedPurge = refRow != null ? refRow.FixedPurgeM3h : h.PurgeFixed;
        double reportVariablePurge = refRow != null ? refRow.VariablePurgeM3h : purgeVariableC;
        double reportFixedFull = refRow != null ? refRow.FixedFullCycleMin : h.FixedCycleFullMin;
        double reportFixedHalf = refRow != null ? refRow.FixedHalfCycleMin : h.FixedCycleHalfMin;
        double reportVariableFull = refRow != null ? refRow.VariableFullCycleMin : variableCycleFullC;
        double reportVariableHalf = refRow != null ? refRow.VariableHalfCycleMin : variableCycleHalfC;

        sb.AppendLine("SELECTED C-HDD-N DRYER::");
        sb.AppendLine("----------");
        sb.AppendLine($"Model size (C-HDD-N): {model.Size}");
        sb.AppendLine($"Vessel ID: {model.VesselIdMm:F0} mm");
        sb.AppendLine($"Shell length: {model.ShellLengthMm:F0} mm");
        sb.AppendLine($"Connection: {model.Connection}");
        sb.AppendLine($"Nominal flow (at C-HDD-N rating): {model.NominalFlowM3h:F1} m³/h");
        sb.AppendLine("----------");
        sb.AppendLine();

        sb.AppendLine("PERFORMANCE SUMMARY (from heatless chain)::");
        sb.AppendLine("----------");
        sb.AppendLine($"Required desiccant (F37): {h.DesiccantRequiredKg:F1} kg");
        sb.AppendLine($"Desiccant (actual, C-HDD-N geometry): {desiccantActualKg:F1} kg");
        sb.AppendLine($"Desiccant check: {(desiccantActualKg >= h.DesiccantRequiredKg ? "OK" : "Check")}");
        sb.AppendLine($"Velocity (m/s): {velocityCh:F3} m/s");
        sb.AppendLine($"Velocity check: {(velocityCh <= maxVelocityMps ? "OK" : "Check")}");
        sb.AppendLine($"Contact time (s): {contactCh:F1} s");
        sb.AppendLine($"Contact time check: {(contactCh >= contactRequiredSec ? "OK" : "Check")}");
        sb.AppendLine($"Required contact time (s): {contactRequiredSec:F1} s");
        sb.AppendLine("----------");
        sb.AppendLine();

        sb.AppendLine("PURGE DATA::");
        sb.AppendLine("----------");
        sb.AppendLine($"Purge flow (fixed cycle): {reportFixedPurge:F1} m³/h");
        sb.AppendLine($"Purge flow (variable cycle): {reportVariablePurge:F1} m³/h");
        if (refRow != null) sb.AppendLine("(from Excel reference table)");
        sb.AppendLine("----------");
        sb.AppendLine();

        sb.AppendLine("CYCLE TIMES::");
        sb.AppendLine("----------");
        sb.AppendLine($"Fixed cycle: full = {reportFixedFull:F1} min, half = {reportFixedHalf:F1} min");
        sb.AppendLine($"Variable cycle (C-HDD-N): full = {reportVariableFull:F1} min, half = {reportVariableHalf:F1} min");
        if (refRow != null) sb.AppendLine("(from Excel reference table)");
        sb.AppendLine("----------");
        sb.AppendLine();

        sb.AppendLine("For a detailed technical and commercial proposal, please contact Airfilter Engineering.");
        sb.AppendLine();
        sb.AppendLine("=============================");
        sb.AppendLine($"Generated: {DateTime.Now:yyyy-MM-dd HH:mm:ss} | v1.0.0");

        return new Result(
            sb.ToString(),
            $"C-HDD-N {model.Size}",
            model.NominalFlowM3h,
            flowM3h);
    }
}
