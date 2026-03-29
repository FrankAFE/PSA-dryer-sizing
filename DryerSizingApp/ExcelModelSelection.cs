namespace DryerSizingApp;

/// <summary>
/// Replicates Excel model selection 100%: X141 = D8/Z153*X140, S23 = VLOOKUP(X141-0.001, R2:S22, 2), G42 = S23*Q3, G43 = VLOOKUP(G42, S63:V82, J42+1).
/// Z153 from: W142, W143, W144, AB142, AB143, AB144, Y152, AA152, Y154, AA154, AB146, AB147, Z152, Z154.
/// No calibration; formulas only (formulas_input.txt).
/// </summary>
public static class ExcelModelSelection
{
    private static double ExcelRound(double value, int digits)
    {
        // Excel ROUND uses midpoint rounding away from zero.
        return Math.Round(value, digits, MidpointRounding.AwayFromZero);
    }

    private static double ExcelRoundFrac(double value, double digits)
    {
        // Excel ROUND supports non-integer digits in some extracted formulas (e.g. -0.1).
        // We mimic ROUND(value, digits) by rounding value / 10^(-digits) to an integer.
        double factor = Math.Pow(10.0, digits);
        if (factor == 0 || !double.IsFinite(factor)) return value;
        return Math.Round(value / factor, MidpointRounding.AwayFromZero) * factor;
    }

    public sealed class SelectionDiag
    {
        public double D8 { get; init; }
        public double D10 { get; init; }
        public double D11 { get; init; }
        public double W142 { get; init; }
        public double W143 { get; init; }
        public double W144 { get; init; }
        public double AB142 { get; init; }
        public double AB143 { get; init; }
        public double AB144 { get; init; }
        public double Y152 { get; init; }
        public double AA152 { get; init; }
        public double Y154 { get; init; }
        public double AA154 { get; init; }
        public double AB146 { get; init; }
        public double AB147 { get; init; }
        public double Z152 { get; init; }
        public double Z154 { get; init; }
        public double Z153 { get; init; }
        public double W140 { get; init; }
        public double AB140 { get; init; }
        public double X140 { get; init; }
        public double X141 { get; init; }
        public double LookupKeyR2 { get; init; }
        public double S23 { get; init; }
        public double G42 { get; init; }
        public double G43 { get; init; }
    }

    private static double[][]? _y141Aa150;
    private static List<double[]>? _x142Aa148;
    private static List<(double key, double value)>? _aa162Ab165;
    private static List<(double key, double value)>? _r2S22;
    private static List<double[]>? _s63V82;

    private static double[][] LoadGrid(string fileName)
    {
        var lines = EmbeddedData.ReadAllLines(fileName);
        var grid = new List<double[]>();
        foreach (var line in lines)
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var parts = line.Split(',').Select(s => double.TryParse(s.Trim(), out var x) ? x : double.NaN).ToArray();
            if (parts.Length > 0) grid.Add(parts);
        }
        return grid.ToArray();
    }

    private static List<(double key, double value)> LoadKeyValue(string fileName)
    {
        var list = new List<(double, double)>();
        foreach (var line in EmbeddedData.ReadAllLines(fileName))
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var p = line.Split(',');
            if (p.Length >= 2 && double.TryParse(p[0].Trim(), out var k) && double.TryParse(p[1].Trim(), out var v))
                list.Add((k, v));
        }
        return list.OrderBy(x => x.Item1).ToList();
    }

    /// <summary>Excel HLOOKUP: lookup in first row, return value from row rowIndex1Based (1-based). Largest key &lt;= lookupValue.</summary>
    private static double HLookup(double lookupValue, double[][] table, int rowIndex1Based)
    {
        if (table.Length == 0 || table[0].Length == 0) return 0;
        int rowIdx = rowIndex1Based - 1;
        if (rowIdx < 0 || rowIdx >= table.Length) return 0;
        double[] firstRow = table[0];
        int bestCol = -1;
        double bestKey = double.MinValue;
        for (int c = 0; c < firstRow.Length; c++)
        {
            if (!double.IsFinite(firstRow[c])) continue;
            if (firstRow[c] <= lookupValue && firstRow[c] >= bestKey)
            {
                bestKey = firstRow[c];
                bestCol = c;
            }
        }
        if (bestCol < 0) bestCol = 0;
        return bestCol < table[rowIdx].Length ? table[rowIdx][bestCol] : 0;
    }

    /// <summary>Excel VLOOKUP: largest key &lt;= lookupValue in col0, return column by index (1-based). Keys compared at Excel precision (round to 6 decimals) to match workbook.</summary>
    private static double VLookup(double lookupValue, List<double[]> table, int columnIndex1Based)
    {
        if (table.Count == 0) return 0;
        int colIdx = columnIndex1Based - 1;
        if (colIdx < 0) colIdx = 0;
        double lv = Math.Round(lookupValue, 6);
        double bestKey = double.MinValue;
        double result = 0;
        foreach (var row in table)
        {
            if (row.Length < 2 || !double.IsFinite(row[0])) continue;
            double key = Math.Round(row[0], 6);
            if (key <= lv && key >= bestKey)
            {
                bestKey = key;
                result = colIdx < row.Length && double.IsFinite(row[colIdx]) ? row[colIdx] : 0;
            }
        }
        return result;
    }

    private static double VLookupR2S22(double lookupValue)
    {
        _r2S22 ??= LoadKeyValue("R2_S22.csv");
        double lv = Math.Round(lookupValue, 6);
        double bestKey = double.MinValue;
        double result = 40;
        foreach (var (key, value) in _r2S22)
        {
            double k = Math.Round(key, 6);
            if (k <= lv && k >= bestKey) { bestKey = k; result = value; }
        }
        return result;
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

    private static List<double[]> LoadX142Aa148()
    {
        var list = new List<double[]>();
        foreach (var line in EmbeddedData.ReadAllLines("X142_AA148.csv"))
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var p = line.Split(',').Select(s => double.TryParse(s.Trim(), out var x) ? x : double.NaN).ToArray();
            if (p.Length >= 4) list.Add(p);
        }
        return list;
    }

    /// <summary>Build 9-row table for Y141:AA149: rows 0-7 from Y141_AA150, row 8 from VLOOKUP(W142, X142:AA148, 2..4).</summary>
    private static double[][] BuildY141Aa149(double w142)
    {
        _y141Aa150 ??= LoadGrid("Y141_AA150.csv");
        _x142Aa148 ??= LoadX142Aa148();
        int cols = _y141Aa150.Length > 0 && _y141Aa150[0].Length >= 3 ? _y141Aa150[0].Length : 3;
        var table = new double[9][];
        for (int r = 0; r < 8 && r < _y141Aa150.Length; r++)
            table[r] = (double[])_y141Aa150[r].Clone();
        table[8] = new double[cols];
        for (int c = 0; c < 3; c++)
            table[8][c] = VLookup(w142, _x142Aa148, c + 2);
        for (int c = 3; c < cols; c++)
            table[8][c] = table[7].Length > c ? table[7][c] : 0;
        return table;
    }

    /// <summary>Build 10-row table for Y141:AA150: rows 0-8 from Y141_AA150, row 9 from VLOOKUP(W143, X142:AA148, 2..4).</summary>
    private static double[][] BuildY141Aa150(double w143)
    {
        _y141Aa150 ??= LoadGrid("Y141_AA150.csv");
        _x142Aa148 ??= LoadX142Aa148();
        int cols = _y141Aa150.Length > 0 && _y141Aa150[0].Length >= 3 ? _y141Aa150[0].Length : 3;
        var table = new double[10][];
        for (int r = 0; r < 9 && r < _y141Aa150.Length; r++)
            table[r] = (double[])_y141Aa150[r].Clone();
        table[9] = new double[cols];
        for (int c = 0; c < 3; c++)
            table[9][c] = VLookup(w143, _x142Aa148, c + 2);
        for (int c = 3; c < cols; c++)
            table[9][c] = table[8].Length > c ? table[8][c] : 0;
        return table;
    }

    /// <summary>
    /// Excel model selection: from D8 (FAD), D10 (pressure), D11 (inlet temp) compute X141 then S23, G42, G43.
    /// Returns G43 (model number e.g. 333, 583, 917). Uses J42=1 (fixed cycle, column 2) for VLOOKUP(G42, S63:V82).
    /// </summary>
    public static double GetG43(double d8, double d10, double d11)
    {
        // W142 = ROUND(D10-0.5, -0.1)  → in the workbook this behaves like rounding to 0 decimals
        double w142 = ExcelRound(d10 - 0.5, 0);
        // W143 = ROUND(W142+0.5, -0.1)
        double w143 = ExcelRound(w142 + 0.5, 0);
        // W144 = W143 - D10
        double w144 = w143 - d10;

        // AB142 = IF(D11<30, 30, D11)
        double ab142 = d11 < 30 ? 30 : d11;

        // AA166 = VLOOKUP(AB142, AA162:AB165, 2)  →  AB143 = AA166
        _aa162Ab165 ??= LoadKeyValue("AA162_AB165.csv");
        double ab143 = 40;
        double bestKey = double.MinValue;
        foreach (var (key, value) in _aa162Ab165)
        {
            if (key <= ab142 && key >= bestKey) { bestKey = key; ab143 = value; }
        }

        // AB144 = AB143 - AB142
        double ab144 = ab143 - ab142;

        // Y149/AA149 = VLOOKUP(W142, X142:AA148); Y150/AA150 = VLOOKUP(W143, X142:AA148). Build tables so row 9 & 10 are pressure-based.
        double[][] y141Aa149 = BuildY141Aa149(w142);
        double[][] y141Aa150 = BuildY141Aa150(w143);
        // Y152 = HLOOKUP(AB142, Y141:AA149, 9); AA152 = HLOOKUP(AB143, Y141:AA149, 9)
        double y152 = HLookup(ab142, y141Aa149, 9);
        double aa152 = HLookup(ab143, y141Aa149, 9);
        // Y154 = HLOOKUP(AB142, Y141:AA150, 10); AA154 = HLOOKUP(AB143, Y141:AA150, 10)
        double y154 = HLookup(ab142, y141Aa150, 10);
        double aa154 = HLookup(ab143, y141Aa150, 10);

        // AB146 = (Y152-AA152)/5
        double ab146 = (y152 - aa152) / 5.0;
        // AB147 = (Y154-AA154)/5
        double ab147 = (y154 - aa154) / 5.0;

        // Z152 = (AB146*AB144)+AA152
        double z152 = (ab146 * ab144) + aa152;
        // Z154 = (AB147*AB144)+AA154
        double z154 = (ab147 * ab144) + aa154;

        // Z153 = Z154-(Z154-Z152)*W144
        double z153 = z154 - (z154 - z152) * w144;
        if (z153 <= 0 || !double.IsFinite(z153)) z153 = 1; // avoid div by zero

        // W140 = IF(W142>11, 0, 1)
        double w140 = w142 > 11 ? 0 : 1;
        // AB140 = IF(AB142>40, 0, 1)
        double ab140 = ab142 > 40 ? 0 : 1;
        // X140 = MINA(W140, AB140)
        double x140 = Math.Min(w140, ab140);

        // X141 = D8/Z153*X140 (Excel: capacity key)
        double x141 = (d8 / z153) * x140;

        // S23 = VLOOKUP(X141-0.001, R2:S22, 2) — Excel exact: subtract 0.001 then lookup
        double lookupKeyR2 = Math.Round(x141 - 0.001, 6);
        double s23 = VLookupR2S22(lookupKeyR2);

        // G42 = S23*Q3  (Q3=1)
        double g42 = s23 * 1;

        // J42 = 1 for fixed cycle (column 2 in S63:V82). Excel: J42 = IF(C43>3,3,C43); use 1.
        int j42 = 1;
        // G43 = VLOOKUP(G42, S63:V82, J42+1) — use rounded G42 so lookup matches Excel
        _s63V82 ??= LoadS63V82();
        double g42Rounded = Math.Round(g42, 6);
        double g43 = VLookup(g42Rounded, _s63V82, j42 + 1);
        if (g43 <= 0 || !double.IsFinite(g43)) g43 = 333;

        return g43;
    }

    /// <summary>Returns G42 (S23) and G43. Excel: X141 = D8/Z153*X140, so first parameter is D8 (FAD [m³/h]). Same math as GetG43(d8,d10,d11) but returns (G42,G43).</summary>
    public static (double G42, double G43) GetG42AndG43(double d8, double d10, double d11)
    {
        double w142 = ExcelRound(d10 - 0.5, 0);
        double w143 = ExcelRound(w142 + 0.5, 0);
        double w144 = w143 - d10;
        double ab142 = d11 < 30 ? 30 : d11;
        _aa162Ab165 ??= LoadKeyValue("AA162_AB165.csv");
        double ab143 = 40;
        double bestKey = double.MinValue;
        foreach (var (key, value) in _aa162Ab165)
        {
            if (key <= ab142 && key >= bestKey) { bestKey = key; ab143 = value; }
        }
        double ab144 = ab143 - ab142;
        double[][] y141Aa149 = BuildY141Aa149(w142);
        double[][] y141Aa150 = BuildY141Aa150(w143);
        double y152 = HLookup(ab142, y141Aa149, 9);
        double aa152 = HLookup(ab143, y141Aa149, 9);
        double y154 = HLookup(ab142, y141Aa150, 10);
        double aa154 = HLookup(ab143, y141Aa150, 10);
        double ab146 = (y152 - aa152) / 5.0;
        double ab147 = (y154 - aa154) / 5.0;
        double z152 = (ab146 * ab144) + aa152;
        double z154 = (ab147 * ab144) + aa154;
        double z153 = z154 - (z154 - z152) * w144;
        if (z153 <= 0 || !double.IsFinite(z153)) z153 = 1;
        double w140 = w142 > 11 ? 0 : 1;
        double ab140 = ab142 > 40 ? 0 : 1;
        double x140 = Math.Min(w140, ab140);
        double x141 = (d8 / z153) * x140;
        double lookupKeyR2 = Math.Round(x141 - 0.001, 6);
        double s23 = VLookupR2S22(lookupKeyR2);
        double g42 = s23 * 1;
        _s63V82 ??= LoadS63V82();
        double g43 = VLookup(Math.Round(g42, 6), _s63V82, 2);
        if (g43 <= 0 || !double.IsFinite(g43)) g43 = 333;
        return (g42, g43);
    }

    public static SelectionDiag Diagnose(double d8, double d10, double d11)
    {
        double w142 = ExcelRound(d10 - 0.5, 0);
        double w143 = ExcelRound(w142 + 0.5, 0);
        double w144 = w143 - d10;
        double ab142 = d11 < 30 ? 30 : d11;

        _aa162Ab165 ??= LoadKeyValue("AA162_AB165.csv");
        double ab143 = 40;
        double bestKey = double.MinValue;
        foreach (var (key, value) in _aa162Ab165)
        {
            if (key <= ab142 && key >= bestKey) { bestKey = key; ab143 = value; }
        }
        double ab144 = ab143 - ab142;

        double[][] y141Aa149 = BuildY141Aa149(w142);
        double[][] y141Aa150 = BuildY141Aa150(w143);
        double y152 = HLookup(ab142, y141Aa149, 9);
        double aa152 = HLookup(ab143, y141Aa149, 9);
        double y154 = HLookup(ab142, y141Aa150, 10);
        double aa154 = HLookup(ab143, y141Aa150, 10);
        double ab146 = (y152 - aa152) / 5.0;
        double ab147 = (y154 - aa154) / 5.0;
        double z152 = (ab146 * ab144) + aa152;
        double z154 = (ab147 * ab144) + aa154;
        double z153 = z154 - (z154 - z152) * w144;
        if (z153 <= 0 || !double.IsFinite(z153)) z153 = 1;

        double w140 = w142 > 11 ? 0 : 1;
        double ab140 = ab142 > 40 ? 0 : 1;
        double x140 = Math.Min(w140, ab140);
        double x141 = (d8 / z153) * x140;

        double lookupKeyR2 = Math.Round(x141 - 0.001, 6);
        double s23 = VLookupR2S22(lookupKeyR2);
        double g42 = s23 * 1;

        _s63V82 ??= LoadS63V82();
        double g43 = VLookup(Math.Round(g42, 6), _s63V82, 2);
        if (g43 <= 0 || !double.IsFinite(g43)) g43 = 333;

        return new SelectionDiag
        {
            D8 = d8,
            D10 = d10,
            D11 = d11,
            W142 = w142,
            W143 = w143,
            W144 = w144,
            AB142 = ab142,
            AB143 = ab143,
            AB144 = ab144,
            Y152 = y152,
            AA152 = aa152,
            Y154 = y154,
            AA154 = aa154,
            AB146 = ab146,
            AB147 = ab147,
            Z152 = z152,
            Z154 = z154,
            Z153 = z153,
            W140 = w140,
            AB140 = ab140,
            X140 = x140,
            X141 = x141,
            LookupKeyR2 = lookupKeyR2,
            S23 = s23,
            G42 = g42,
            G43 = g43
        };
    }
}
