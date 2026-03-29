namespace DryerSizingApp;

/// <summary>
/// Loads Excel-derived tables from embedded resources (no extra files to ship). Replicates Excel VLOOKUP logic.
/// </summary>
public static class ExcelTables
{
    /// <summary>VLOOKUP: largest key &lt;= lookupValue in col0, return col 1. Returns null if no match.</summary>
    private static double? VLookup(double lookupValue, List<(double key, double value)> table)
    {
        double bestKey = double.MinValue;
        double? result = null;
        foreach (var (key, value) in table)
        {
            if (key <= lookupValue && key >= bestKey) { bestKey = key; result = value; }
        }
        return result;
    }

    /// <summary>VLOOKUP: largest key &lt;= lookupValue in col0, return column by index (1-based).</summary>
    private static double? VLookup(double lookupValue, List<double[]> table, int columnIndex)
    {
        if (table.Count == 0 || columnIndex >= table[0].Length) return null;
        double bestKey = double.MinValue;
        double? result = null;
        foreach (var row in table)
        {
            if (row.Length < 2 || !double.IsFinite(row[0])) continue;
            if (row[0] <= lookupValue && row[0] >= bestKey)
            {
                bestKey = row[0];
                result = columnIndex < row.Length && double.IsFinite(row[columnIndex]) ? row[columnIndex] : null;
            }
        }
        return result;
    }

    private static List<(double key, double value)>? _r2S22;
    private static List<double[]>? _s63V82;
    private static List<double[]>? _s86W105;

    private static List<(double key, double value)> LoadR2S22()
    {
        var list = new List<(double, double)>();
        foreach (var line in EmbeddedData.ReadAllLines("R2_S22.csv"))
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var p = line.Split(',');
            if (p.Length >= 2 && double.TryParse(p[0].Trim(), out var k) && double.TryParse(p[1].Trim(), out var v))
                list.Add((k, v));
        }
        return list;
    }

    private static List<double[]> LoadS63V82()
    {
        var list = new List<double[]>();
        foreach (var line in EmbeddedData.ReadAllLines("S63_V82.csv"))
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var p = line.Split(',').Select(s => double.TryParse(s.Trim(), out var x) ? x : double.NaN).ToArray();
            if (p.Length >= 2) list.Add(p);
        }
        return list;
    }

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

    /// <summary>Excel: S23 = VLOOKUP(X141-0.001, R2:S22, 2). X141 is proportional to D8 (FAD). Use FAD as key.</summary>
    public static double GetS23FromFAD(double fadM3h)
    {
        _r2S22 ??= LoadR2S22();
        var s23 = VLookup(fadM3h, _r2S22);
        return s23 ?? 40;
    }

    /// <summary>Excel: G43 = T83 = VLOOKUP(G42, S63:V82, J42+1). G42 = S23*Q3; Q3=1. Column 2 = index 1 (fixed cycle).</summary>
    public static double GetG43FromS23(double s23)
    {
        _s63V82 ??= LoadS63V82();
        var g43 = VLookup(s23, _s63V82, 1);
        return g43 ?? 333;
    }

    /// <summary>Model selection from FAD (flow at inlet). Returns model number e.g. 333, 583, 917.</summary>
    public static double GetModelNumberFromFAD(double fadM3h)
    {
        double s23 = GetS23FromFAD(fadM3h);
        return GetG43FromS23(s23);
    }

    /// <summary>Ordered list of model numbers (from S86:W105 col0) for step-up sizing. Smallest to largest.</summary>
    public static IReadOnlyList<double> GetOrderedModelNumbers()
    {
        _s86W105 ??= LoadS86W105();
        var models = _s86W105
            .Where(r => r.Length >= 1 && double.IsFinite(r[0]))
            .Select(r => r[0])
            .Distinct()
            .OrderBy(x => x)
            .ToList();
        return models;
    }

    /// <summary>Next larger model than current, or current if already max. Used to step up when desiccant/velocity/contact time fail.</summary>
    public static double GetNextModelOrCurrent(double currentModel)
    {
        var ordered = GetOrderedModelNumbers();
        if (ordered.Count == 0) return currentModel;
        foreach (double m in ordered)
        {
            if (m > currentModel) return m;
        }
        return ordered[ordered.Count - 1];
    }

    /// <summary>Minimum G42 (capacity) that maps to this model in S63:V82. Use when stepping up so thermal chain has correct G42.</summary>
    public static double GetG42ForModel(double g43)
    {
        _s63V82 ??= LoadS63V82();
        if (_s63V82 == null || _s63V82.Count == 0) return g43;
        foreach (var row in _s63V82.OrderBy(r => r[0]))
        {
            if (row.Length >= 2 && double.IsFinite(row[0]) && row[1] >= g43 - 0.5)
                return row[0];
        }
        return _s63V82[_s63V82.Count - 1][0];
    }

    /// <summary>Minimum FAD [m³/h] that would select this model from R2_S22/S63. Used to cap step-up (don't pick a model sized for much higher flow).</summary>
    public static double GetMinFADForModel(double modelNumber)
    {
        _r2S22 ??= LoadR2S22();
        foreach (var (fad, s23) in _r2S22.OrderBy(x => x.key))
        {
            var g43 = GetG43FromS23(s23);
            if (g43 >= modelNumber - 0.5) return fad;
        }
        return double.MaxValue;
    }

    /// <summary>Excel: F77 = V107 = col 4 (index 3), F78 = W107 = col 5 (index 4) of S86:W105 by G43.</summary>
    public static bool TryGetF77F78(double g43, out double f77, out double f78)
    {
        f77 = 0; f78 = 0;
        _s86W105 ??= LoadS86W105();
        if (_s86W105.Count == 0) return false;
        double? v3 = null, v4 = null;
        double bestKey = double.MinValue;
        foreach (var row in _s86W105)
        {
            if (row.Length < 5 || !double.IsFinite(row[0])) continue;
            if (row[0] <= g43 && row[0] >= bestKey)
            {
                bestKey = row[0];
                v3 = row.Length > 3 && double.IsFinite(row[3]) ? row[3] : null;
                v4 = row.Length > 4 && double.IsFinite(row[4]) ? row[4] : null;
            }
        }
        if (bestKey == double.MinValue) return false;
        f77 = v3 ?? 0;
        f78 = v4 ?? 0;
        return true;
    }

    /// <summary>Get spec row from S86:W105 by model (col0=model, col1=I76 regen, col2=U107, col3=F77, col4=F78). Excel F76 = IF(D14&gt;45,I76*1.2,I76).</summary>
    public static bool TryGetSpecFromS86Table(double g43, double dewpointC,
        out double regenH, out double f77, out double f78)
    {
        regenH = 0; f77 = 0; f78 = 0;
        _s86W105 ??= LoadS86W105();
        if (_s86W105.Count == 0) return false;
        double? i76 = null, v3 = null, v4 = null;
        double bestKey = double.MinValue;
        foreach (var row in _s86W105)
        {
            if (row.Length < 5 || !double.IsFinite(row[0])) continue;
            if (row[0] <= g43 && row[0] >= bestKey)
            {
                bestKey = row[0];
                i76 = row.Length > 1 && double.IsFinite(row[1]) ? row[1] : null;
                v3 = row.Length > 3 && double.IsFinite(row[3]) ? row[3] : null;
                v4 = row.Length > 4 && double.IsFinite(row[4]) ? row[4] : null;
            }
        }
        if (bestKey == double.MinValue) return false;
        double i76Val = i76 ?? 4;
        regenH = dewpointC > 45 ? i76Val * 1.2 : i76Val;
        f77 = v3 ?? 0;
        f78 = v4 ?? 0;
        return true;
    }
}
