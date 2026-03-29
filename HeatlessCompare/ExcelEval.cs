using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using ClosedXML.Excel;

namespace HeatlessCompare;

/// <summary>
/// Minimal Excel-like evaluator for this workbook:
/// Supports operators, A1 refs/ranges (incl. sheet refs), and only the functions actually used in the workbook:
/// IF, VLOOKUP, ROUND, SUM, SQRT, MAXA, MINA, TODAY, NOW, MAX, MIN, OR, AND, EXP, INT, ROUNDUP, TRUNC.
/// </summary>
public sealed class ExcelEval
{
    public enum ValueKind { Blank, Number, Text, Bool, Error }

    public readonly record struct XValue(ValueKind Kind, double Number, string Text, bool Bool, string Error)
    {
        public static XValue Blank() => new(ValueKind.Blank, 0, "", false, "");
        public static XValue Num(double n) => new(ValueKind.Number, n, "", false, "");
        public static XValue Str(string s) => new(ValueKind.Text, 0, s ?? "", false, "");
        public static XValue BoolV(bool b) => new(ValueKind.Bool, 0, "", b, "");
        public static XValue Err(string e) => new(ValueKind.Error, double.NaN, "", false, e ?? "ERR");

        public bool IsBlank => Kind == ValueKind.Blank;
        public bool IsError => Kind == ValueKind.Error;

        public double AsNumber()
        {
            return Kind switch
            {
                ValueKind.Number => Number,
                ValueKind.Bool => Bool ? 1 : 0,
                ValueKind.Text => double.TryParse(Text, NumberStyles.Any, CultureInfo.InvariantCulture, out var d) ? d : 0,
                ValueKind.Blank => 0,
                _ => 0
            };
        }

        public bool AsBool()
        {
            return Kind switch
            {
                ValueKind.Bool => Bool,
                ValueKind.Number => Math.Abs(Number) > 1e-12,
                ValueKind.Text => !string.IsNullOrWhiteSpace(Text),
                _ => false
            };
        }

        public override string ToString()
        {
            return Kind switch
            {
                ValueKind.Blank => "",
                ValueKind.Number => Number.ToString("G17", CultureInfo.InvariantCulture),
                ValueKind.Text => Text,
                ValueKind.Bool => Bool ? "TRUE" : "FALSE",
                ValueKind.Error => "#" + Error,
                _ => ""
            };
        }
    }

    private readonly Dictionary<(string sheet, int r, int c), CellDef> _cells = new();
    private readonly Dictionary<(string sheet, int r, int c), XValue> _cache = new();
    private readonly HashSet<(string sheet, int r, int c)> _visiting = new();
    private readonly HashSet<string> _sheetNames = new(StringComparer.OrdinalIgnoreCase);

    private sealed record CellDef(string Sheet, int Row, int Col, string? FormulaA1, XValue Literal);
    private readonly Dictionary<(string sheet, int r, int c), XValue> _overrides = new();

    public static ExcelEval LoadWorkbook(string xlsxPath)
    {
        var eval = new ExcelEval();
        using var wb = OpenWorkbookResilient(xlsxPath);
        foreach (var ws in wb.Worksheets)
        {
            eval._sheetNames.Add(ws.Name);
            foreach (var cell in ws.CellsUsed(c => true))
            {
                var addr = cell.Address;
                var r = addr.RowNumber;
                var c = addr.ColumnNumber;
                var sheet = ws.Name;
                string? formula = null;
                if (cell.HasFormula)
                {
                    formula = cell.FormulaA1?.Trim();
                    if (string.IsNullOrWhiteSpace(formula)) formula = null;
                }

                var literal = ConvertLiteral(cell.Value);
                eval._cells[(sheet, r, c)] = new CellDef(sheet, r, c, formula, literal);
            }
        }
        return eval;
    }

    private static XLWorkbook OpenWorkbookResilient(string xlsxPath)
    {
        try
        {
            var fs = new FileStream(xlsxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            try
            {
                return new XLWorkbook(fs);
            }
            catch
            {
                fs.Dispose();
                throw;
            }
        }
        catch (IOException)
        {
            var tempDir = Path.Combine(Path.GetTempPath(), "DryerSizingApp");
            Directory.CreateDirectory(tempDir);
            var tmp = Path.Combine(tempDir, $"Heatless sizing_{Guid.NewGuid():N}.xlsx");
            File.Copy(xlsxPath, tmp, overwrite: true);
            return new XLWorkbook(tmp);
        }
    }

    private static XValue ConvertLiteral(XLCellValue v)
    {
        if (v.IsBlank) return XValue.Blank();
        if (v.IsBoolean) return XValue.BoolV(v.GetBoolean());
        if (v.IsNumber) return XValue.Num(v.GetNumber());
        if (v.IsDateTime)
        {
            // Excel serial date: days since 1899-12-30 (Excel's epoch for OADate in .NET).
            return XValue.Num(v.GetDateTime().ToOADate());
        }
        if (v.IsText) return XValue.Str(v.GetText());
        return XValue.Str(v.ToString(CultureInfo.InvariantCulture));
    }

    public IReadOnlyList<(string sheet, string addrA1, string formula)> GetAllFormulas()
    {
        var res = new List<(string, string, string)>();
        foreach (var kv in _cells)
        {
            var cd = kv.Value;
            if (!string.IsNullOrWhiteSpace(cd.FormulaA1))
                res.Add((cd.Sheet, ToA1(cd.Row, cd.Col), cd.FormulaA1!));
        }
        return res;
    }

    public XValue Eval(string sheet, string addrA1)
    {
        var (r, c) = ParseA1(addrA1);
        return Eval(sheet, r, c);
    }

    public XValue Eval(string sheet, int row, int col)
    {
        var key = (sheet, row, col);
        if (_cache.TryGetValue(key, out var cached)) return cached;
        if (_visiting.Contains(key)) return XValue.Err("CYCLE");
        _visiting.Add(key);
        try
        {
            if (_overrides.TryGetValue(key, out var ov))
            {
                _cache[key] = ov;
                return ov;
            }
            if (!_cells.TryGetValue(key, out var cd))
            {
                // Missing cell behaves like blank.
                var blank = XValue.Blank();
                _cache[key] = blank;
                return blank;
            }

            if (string.IsNullOrWhiteSpace(cd.FormulaA1))
            {
                _cache[key] = cd.Literal;
                return cd.Literal;
            }

            var formula = cd.FormulaA1!;
            if (formula.StartsWith("=", StringComparison.Ordinal))
                formula = formula.Substring(1);
            var parser = new Parser(formula);
            var expr = parser.ParseExpression();
            var value = expr.Eval(this, sheet);
            _cache[key] = value;
            return value;
        }
        catch (Exception ex)
        {
            var err = XValue.Err("EX:" + ex.GetType().Name);
            _cache[key] = err;
            return err;
        }
        finally
        {
            _visiting.Remove(key);
        }
    }

    public void ClearCache() => _cache.Clear();

    public void SetNumber(string sheet, string addrA1, double value)
    {
        var (r, c) = ParseA1(addrA1);
        _overrides[(sheet, r, c)] = XValue.Num(value);
        ClearCache();
    }

    public void SetText(string sheet, string addrA1, string value)
    {
        var (r, c) = ParseA1(addrA1);
        _overrides[(sheet, r, c)] = XValue.Str(value);
        ClearCache();
    }

    public void ClearOverrides()
    {
        _overrides.Clear();
        ClearCache();
    }

    public IEnumerable<XValue> EvalRange(string sheet, int r1, int c1, int r2, int c2)
    {
        if (r2 < r1) (r1, r2) = (r2, r1);
        if (c2 < c1) (c1, c2) = (c2, c1);
        for (var r = r1; r <= r2; r++)
            for (var c = c1; c <= c2; c++)
                yield return Eval(sheet, r, c);
    }

    public static string ToA1(int row, int col)
    {
        var c = col;
        var sb = new StringBuilder();
        while (c > 0)
        {
            c--;
            sb.Insert(0, (char)('A' + (c % 26)));
            c /= 26;
        }
        return sb + row.ToString(CultureInfo.InvariantCulture);
    }

    public static (int row, int col) ParseA1(string a1)
    {
        a1 = a1.Trim().Replace("$", "");
        int i = 0;
        int col = 0;
        while (i < a1.Length && char.IsLetter(a1[i]))
        {
            col = col * 26 + (char.ToUpperInvariant(a1[i]) - 'A' + 1);
            i++;
        }
        var rowStr = a1.Substring(i);
        var row = int.Parse(rowStr, CultureInfo.InvariantCulture);
        return (row, col);
    }

    // ------------------ Parser / AST ------------------
    private sealed class Parser
    {
        private readonly string _s;
        private int _i;
        public Parser(string s) => _s = s ?? "";

        public IExpr ParseExpression() => ParseComparison();

        private IExpr ParseComparison()
        {
            var left = ParseConcat();
            SkipWs();
            while (true)
            {
                var op = PeekOp(new[] { ">=", "<=", "<>", "=", ">", "<" });
                if (op == null) break;
                _i += op.Length;
                var right = ParseConcat();
                left = new BinExpr(op, left, right);
                SkipWs();
            }
            return left;
        }

        // Excel string concatenation
        private IExpr ParseConcat()
        {
            var left = ParseAddSub();
            SkipWs();
            while (true)
            {
                if (Match("&")) { var r = ParseAddSub(); left = new BinExpr("&", left, r); }
                else break;
                SkipWs();
            }
            return left;
        }

        private IExpr ParseAddSub()
        {
            var left = ParseMulDiv();
            SkipWs();
            while (true)
            {
                if (Match("+")) { var r = ParseMulDiv(); left = new BinExpr("+", left, r); }
                else if (Match("-")) { var r = ParseMulDiv(); left = new BinExpr("-", left, r); }
                else break;
                SkipWs();
            }
            return left;
        }

        private IExpr ParseMulDiv()
        {
            var left = ParsePower();
            SkipWs();
            while (true)
            {
                if (Match("*")) { var r = ParsePower(); left = new BinExpr("*", left, r); }
                else if (Match("/")) { var r = ParsePower(); left = new BinExpr("/", left, r); }
                else break;
                SkipWs();
            }
            return left;
        }

        private IExpr ParsePower()
        {
            var left = ParseUnary();
            SkipWs();
            if (Match("^"))
            {
                var right = ParsePower(); // right-associative
                return new BinExpr("^", left, right);
            }
            return left;
        }

        private IExpr ParseUnary()
        {
            SkipWs();
            if (Match("+")) return ParseUnary();
            if (Match("-")) return new UnaryExpr("-", ParseUnary());
            return ParsePrimary();
        }

        private IExpr ParsePrimary()
        {
            SkipWs();
            if (Match("("))
            {
                var e = ParseExpression();
                Expect(")");
                return e;
            }

            if (Peek() == '"')
            {
                var s = ParseString();
                return new LitExpr(XValue.Str(s));
            }

            // number
            if (char.IsDigit(Peek()) || (Peek() == '.' && char.IsDigit(Peek(1))))
            {
                var n = ParseNumber();
                return new LitExpr(XValue.Num(n));
            }

            // identifier: TRUE/FALSE, function, or cell ref (with optional sheet)
            var ident = ParseIdentifierLike();
            if (ident.Length == 0) return new LitExpr(XValue.Blank());

            var upper = ident.ToUpperInvariant();
            if (upper is "TRUE") return new LitExpr(XValue.BoolV(true));
            if (upper is "FALSE") return new LitExpr(XValue.BoolV(false));

            SkipWs();
            if (Match("("))
            {
                var args = new List<IExpr>();
                SkipWs();
                if (!Match(")"))
                {
                    while (true)
                    {
                        args.Add(ParseExpression());
                        SkipWs();
                        if (Match(")")) break;
                        Expect(",");
                    }
                }
                return new FuncExpr(upper, args);
            }

            // cell ref or named sheet!cell/range already handled in identifier parsing
            // identifier-like may already include sheet!A1 or A1
            // also support range A1:B2
            if (Match(":"))
            {
                var ident2 = ParseIdentifierLike();
                return new RangeExpr(ident, ident2);
            }
            return new RefExpr(ident);
        }

        private string ParseIdentifierLike()
        {
            SkipWs();
            // sheet names may be quoted in single quotes: 'offer AFE'!D22
            if (Peek() == '\'')
            {
                _i++; // opening '
                var start = _i;
                while (_i < _s.Length)
                {
                    if (_s[_i] == '\'')
                    {
                        // doubled '' inside sheet name
                        if (_i + 1 < _s.Length && _s[_i + 1] == '\'') { _i += 2; continue; }
                        break;
                    }
                    _i++;
                }
                var raw = _s.Substring(start, _i - start).Replace("''", "'");
                if (Peek() == '\'') _i++;
                if (!Match("!")) return raw;
                var tail = ParseBareToken();
                return raw + "!" + tail;
            }

            // unquoted token (function name, cell ref, or sheet name)
            var token = ParseBareToken();
            if (string.IsNullOrEmpty(token)) return "";
            if (!Match("!")) return token;
            // sheet name + ! + cell/range token
            var tail2 = ParseBareToken();
            return token + "!" + tail2;
        }

        private string ParseBareToken()
        {
            SkipWs();
            var st = _i;
            while (_i < _s.Length)
            {
                var ch = _s[_i];
                if (char.IsLetterOrDigit(ch) || ch == '_' || ch == '.' || ch == '$')
                {
                    _i++;
                    continue;
                }
                break;
            }
            return _s.Substring(st, _i - st);
        }

        private string ParseString()
        {
            Expect("\"");
            var sb = new StringBuilder();
            while (_i < _s.Length)
            {
                var ch = _s[_i++];
                if (ch == '"')
                {
                    if (_i < _s.Length && _s[_i] == '"') { sb.Append('"'); _i++; continue; }
                    break;
                }
                sb.Append(ch);
            }
            return sb.ToString();
        }

        private double ParseNumber()
        {
            var st = _i;
            // number := digits? ('.' digits)? (('E'|'e') ('+'|'-')? digits)?
            // Unary +/- is handled outside, so do NOT consume '+'/'-' here except after exponent.
            while (_i < _s.Length && char.IsDigit(_s[_i])) _i++;
            if (_i < _s.Length && _s[_i] == '.')
            {
                _i++;
                while (_i < _s.Length && char.IsDigit(_s[_i])) _i++;
            }
            if (_i < _s.Length && (_s[_i] == 'E' || _s[_i] == 'e'))
            {
                var ePos = _i;
                _i++;
                if (_i < _s.Length && (_s[_i] == '+' || _s[_i] == '-')) _i++;
                var digitsStart = _i;
                while (_i < _s.Length && char.IsDigit(_s[_i])) _i++;
                if (digitsStart == _i)
                {
                    // rollback: "e" was not actually an exponent
                    _i = ePos;
                }
            }
            var token = _s.Substring(st, _i - st);
            if (double.TryParse(token, NumberStyles.Any, CultureInfo.InvariantCulture, out var d)) return d;
            return 0;
        }

        private string? PeekOp(string[] ops)
        {
            SkipWs();
            foreach (var op in ops.OrderByDescending(o => o.Length))
                if (_s.AsSpan(_i).StartsWith(op, StringComparison.Ordinal)) return op;
            return null;
        }

        private char Peek(int k = 0) => _i + k < _s.Length ? _s[_i + k] : '\0';
        private bool Match(string t)
        {
            SkipWs();
            if (_s.AsSpan(_i).StartsWith(t, StringComparison.Ordinal))
            {
                _i += t.Length;
                return true;
            }
            return false;
        }

        private void Expect(string t)
        {
            if (!Match(t)) throw new FormatException($"Expected '{t}' at {_i} in '{_s}'");
        }

        private void SkipWs()
        {
            while (_i < _s.Length && char.IsWhiteSpace(_s[_i])) _i++;
        }
    }

    private interface IExpr { XValue Eval(ExcelEval wb, string currentSheet); }

    private sealed record LitExpr(XValue V) : IExpr
    {
        public XValue Eval(ExcelEval wb, string currentSheet) => V;
    }

    private sealed record UnaryExpr(string Op, IExpr A) : IExpr
    {
        public XValue Eval(ExcelEval wb, string currentSheet)
        {
            var av = A.Eval(wb, currentSheet);
            if (av.IsError) return av;
            if (Op == "-") return XValue.Num(-av.AsNumber());
            return av;
        }
    }

    private sealed record BinExpr(string Op, IExpr L, IExpr R) : IExpr
    {
        public XValue Eval(ExcelEval wb, string currentSheet)
        {
            var lv = L.Eval(wb, currentSheet);
            if (lv.IsError) return lv;
            var rv = R.Eval(wb, currentSheet);
            if (rv.IsError) return rv;

            double ln = lv.AsNumber();
            double rn = rv.AsNumber();
            return Op switch
            {
                "+" => XValue.Num(ln + rn),
                "-" => XValue.Num(ln - rn),
                "*" => XValue.Num(ln * rn),
                "/" => XValue.Num(rn == 0 ? 0 : ln / rn),
                "^" => XValue.Num(Math.Pow(ln, rn)),
                "&" => XValue.Str(lv.ToString() + rv.ToString()),
                "=" => XValue.BoolV(Math.Abs(ln - rn) < 1e-12 && (lv.Kind != ValueKind.Text || rv.Kind != ValueKind.Text || string.Equals(lv.Text, rv.Text, StringComparison.Ordinal))),
                "<>" => XValue.BoolV(!(Math.Abs(ln - rn) < 1e-12)),
                ">" => XValue.BoolV(ln > rn),
                "<" => XValue.BoolV(ln < rn),
                ">=" => XValue.BoolV(ln >= rn),
                "<=" => XValue.BoolV(ln <= rn),
                _ => XValue.Err("OP")
            };
        }
    }

    private sealed record RefExpr(string Ref) : IExpr
    {
        public XValue Eval(ExcelEval wb, string currentSheet)
        {
            var (sheet, a1) = SplitSheetRef(Ref, currentSheet);
            if (IsA1(a1))
            {
                var (r, c) = ParseA1(a1);
                return wb.Eval(sheet, r, c);
            }
            // unknown named ref: treat as blank
            return XValue.Blank();
        }
    }

    private sealed record RangeExpr(string A, string B) : IExpr
    {
        public XValue Eval(ExcelEval wb, string currentSheet)
        {
            // Ranges are only meaningful as function args. If a naked range occurs, return first cell.
            var (sheetA, a1) = SplitSheetRef(A, currentSheet);
            var (sheetB, b1) = SplitSheetRef(B, sheetA);
            var sheet = sheetA;
            if (!string.Equals(sheetA, sheetB, StringComparison.OrdinalIgnoreCase)) sheet = sheetA;
            var (r1, c1) = ParseA1(a1);
            var (r2, c2) = ParseA1(b1);
            return wb.Eval(sheet, r1, c1);
        }
    }

    private sealed record FuncExpr(string Name, List<IExpr> Args) : IExpr
    {
        public XValue Eval(ExcelEval wb, string currentSheet)
        {
            switch (Name)
            {
                case "NOW":
                    return XValue.Num(DateTime.Now.ToOADate());
                case "TODAY":
                    return XValue.Num(DateTime.Today.ToOADate());
            }

            if (Name == "IF")
            {
                var cond = Args.Count > 0 ? Args[0].Eval(wb, currentSheet).AsBool() : false;
                if (cond) return Args.Count > 1 ? Args[1].Eval(wb, currentSheet) : XValue.Blank();
                return Args.Count > 2 ? Args[2].Eval(wb, currentSheet) : XValue.Blank();
            }

            if (Name is "AND" or "OR")
            {
                bool agg = Name == "AND";
                foreach (var a in Args)
                {
                    var b = a.Eval(wb, currentSheet).AsBool();
                    if (Name == "AND") agg &= b;
                    else agg |= b;
                }
                return XValue.BoolV(agg);
            }

            if (Name is "MAX" or "MIN" or "MAXA" or "MINA" or "SUM")
            {
                var vals = ExpandArgsToValues(wb, currentSheet, Args);
                if (Name == "SUM") return XValue.Num(vals.Sum(v => v.AsNumber()));
                if (Name.StartsWith("MAX", StringComparison.Ordinal)) return XValue.Num(vals.Select(v => v.AsNumber()).DefaultIfEmpty(0).Max());
                return XValue.Num(vals.Select(v => v.AsNumber()).DefaultIfEmpty(0).Min());
            }

            if (Name == "SQRT")
            {
                var x = Args.Count > 0 ? Args[0].Eval(wb, currentSheet).AsNumber() : 0;
                return XValue.Num(Math.Sqrt(Math.Max(0, x)));
            }
            if (Name == "EXP")
            {
                var x = Args.Count > 0 ? Args[0].Eval(wb, currentSheet).AsNumber() : 0;
                return XValue.Num(Math.Exp(x));
            }
            if (Name == "INT")
            {
                var x = Args.Count > 0 ? Args[0].Eval(wb, currentSheet).AsNumber() : 0;
                return XValue.Num(Math.Floor(x));
            }
            if (Name == "TRUNC")
            {
                var x = Args.Count > 0 ? Args[0].Eval(wb, currentSheet).AsNumber() : 0;
                return XValue.Num(Math.Truncate(x));
            }
            if (Name is "ROUND" or "ROUNDUP")
            {
                var x = Args.Count > 0 ? Args[0].Eval(wb, currentSheet).AsNumber() : 0;
                var n = Args.Count > 1 ? (int)Math.Round(Args[1].Eval(wb, currentSheet).AsNumber()) : 0;
                if (Name == "ROUND")
                {
                    return XValue.Num(Math.Round(x, n, MidpointRounding.AwayFromZero));
                }
                // ROUNDUP: away from zero
                double factor = Math.Pow(10, n);
                if (factor == 0) return XValue.Num(x);
                var y = x * factor;
                var ru = x >= 0 ? Math.Ceiling(y) : Math.Floor(y);
                return XValue.Num(ru / factor);
            }

            if (Name == "VLOOKUP")
            {
                // VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])
                if (Args.Count < 3) return XValue.Blank();
                var lookup = Args[0].Eval(wb, currentSheet).AsNumber();
                var tableArg = Args[1];
                var colIndex = (int)Math.Round(Args[2].Eval(wb, currentSheet).AsNumber());
                var rangeLookup = Args.Count >= 4 ? Args[3].Eval(wb, currentSheet).AsBool() : true;

                if (!TryGetRange(tableArg, currentSheet, out var sheet, out var r1, out var c1, out var r2, out var c2))
                    return XValue.Blank();

                // Excel col_index is 1-based inside the table_array
                var width = Math.Abs(c2 - c1) + 1;
                if (colIndex < 1 || colIndex > width) return XValue.Blank();

                // We assume lookup on first column of the range.
                var bestRow = -1;
                double bestKey = double.NegativeInfinity;
                int startR = Math.Min(r1, r2), endR = Math.Max(r1, r2);
                int keyCol = Math.Min(c1, c2);
                int retCol = keyCol + (colIndex - 1);
                for (int r = startR; r <= endR; r++)
                {
                    var keyV = wb.Eval(sheet, r, keyCol);
                    var keyN = keyV.AsNumber();
                    if (!rangeLookup)
                    {
                        if (Math.Abs(keyN - lookup) < 1e-9) { bestRow = r; break; }
                        continue;
                    }
                    if (keyN <= lookup && keyN >= bestKey)
                    {
                        bestKey = keyN;
                        bestRow = r;
                    }
                }
                if (bestRow < 0) return XValue.Blank();
                return wb.Eval(sheet, bestRow, retCol);
            }

            return XValue.Err("FUNC:" + Name);
        }

        private static List<XValue> ExpandArgsToValues(ExcelEval wb, string currentSheet, List<IExpr> args)
        {
            var res = new List<XValue>();
            foreach (var a in args)
            {
                if (TryGetRange(a, currentSheet, out var sheet, out var r1, out var c1, out var r2, out var c2))
                    res.AddRange(wb.EvalRange(sheet, r1, c1, r2, c2));
                else
                    res.Add(a.Eval(wb, currentSheet));
            }
            return res;
        }
    }

    private static bool TryGetRange(IExpr expr, string currentSheet, out string sheet, out int r1, out int c1, out int r2, out int c2)
    {
        sheet = currentSheet; r1 = c1 = r2 = c2 = 0;
        if (expr is RangeExpr re)
        {
            var (s1, a1) = SplitSheetRef(re.A, currentSheet);
            var (s2, b1) = SplitSheetRef(re.B, s1);
            sheet = s1;
            (r1, c1) = ParseA1(a1);
            (r2, c2) = ParseA1(b1);
            return true;
        }
        // ranges can also appear as RefExpr with "A1:B2" (ClosedXML sometimes emits like that)
        if (expr is RefExpr rr && rr.Ref.Contains(':'))
        {
            var parts = rr.Ref.Split(':');
            if (parts.Length == 2)
            {
                var (s1, a1) = SplitSheetRef(parts[0], currentSheet);
                var (s2, b1) = SplitSheetRef(parts[1], s1);
                sheet = s1;
                (r1, c1) = ParseA1(a1);
                (r2, c2) = ParseA1(b1);
                return true;
            }
        }
        return false;
    }

    private static (string sheet, string a1) SplitSheetRef(string s, string currentSheet)
    {
        s = s.Trim();
        var bang = s.IndexOf('!');
        if (bang < 0) return (currentSheet, s.Replace("$", ""));
        var sh = s.Substring(0, bang);
        var a1 = s.Substring(bang + 1);
        return (sh.Trim('\''), a1.Replace("$", ""));
    }

    private static bool IsA1(string s)
    {
        s = s.Trim().Replace("$", "");
        if (s.Length < 2) return false;
        int i = 0;
        while (i < s.Length && char.IsLetter(s[i])) i++;
        if (i == 0 || i >= s.Length) return false;
        while (i < s.Length && char.IsDigit(s[i])) i++;
        return i == s.Length;
    }
}

