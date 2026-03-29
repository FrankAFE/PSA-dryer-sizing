using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using DryerSizingApp;

namespace DryerSizingApp.Tests;

/// <summary>
/// Drives the VEHDD Excel workbook via COM and compares <b>input!</b> cells to <see cref="SizingEngine.Calculate"/>.
/// </summary>
public static class VehddExcelComProve
{
    // Do not combine SetProperty/GetProperty with InvokeMethod — .NET throws ArgumentException.
    const BindingFlags GetProp = BindingFlags.GetProperty | BindingFlags.Public | BindingFlags.Instance;
    const BindingFlags SetProp = BindingFlags.SetProperty | BindingFlags.Public | BindingFlags.Instance;
    const BindingFlags InvokeMeth = BindingFlags.InvokeMethod | BindingFlags.Public | BindingFlags.Instance;

    /// <summary>Place this file next to the solution / repo root so <see cref="ResolveDefaultWorkbookPath"/> can find it.</summary>
    public const string DefaultWorkbookFileName = "VEHDD sizing simple 2011.xlsx";

    /// <summary>
    /// Looks for <see cref="DefaultWorkbookFileName"/> walking up from
    /// <paramref name="firstSearchRoot"/> (e.g. folder containing your CSV), then cwd, then the test assembly folder.
    /// Use this so running from <c>C:\Windows\System32</c> still finds the workbook next to the repo.
    /// </summary>
    public static string? ResolveDefaultWorkbookPath(string? firstSearchRoot = null)
    {
        static IEnumerable<string> AncestorDirectories(string startDir)
        {
            var d = new DirectoryInfo(Path.GetFullPath(startDir));
            for (int i = 0; i < 12 && d != null; i++)
            {
                yield return d.FullName;
                d = d.Parent;
            }
        }

        var seeds = new List<string>();
        if (!string.IsNullOrWhiteSpace(firstSearchRoot))
            seeds.Add(firstSearchRoot);
        seeds.Add(Environment.CurrentDirectory);
        var asmDir = Path.GetDirectoryName(typeof(VehddExcelComProve).Assembly.Location);
        if (!string.IsNullOrWhiteSpace(asmDir))
        {
            seeds.Add(asmDir);
            try
            {
                seeds.Add(Path.GetFullPath(Path.Combine(asmDir, "..", "..", "..", "..")));
            }
            catch { /* ignore */ }
        }

        foreach (var seed in seeds.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (string.IsNullOrWhiteSpace(seed) || !Directory.Exists(seed)) continue;
            foreach (var dir in AncestorDirectories(seed))
            {
                var candidate = Path.Combine(dir, DefaultWorkbookFileName);
                if (File.Exists(candidate)) return candidate;
            }
        }

        return null;
    }

    public static int Run(string workbookPath, string? scenariosCsvPath)
    {
        if (string.IsNullOrWhiteSpace(workbookPath) || !File.Exists(workbookPath))
        {
            Console.Error.WriteLine("VEHDD prove: workbook path missing or file not found.");
            return 1;
        }

        var scenarios = scenariosCsvPath != null
            ? LoadScenariosFromCsv(scenariosCsvPath)
            : BuildDefaultScenarioGrid();
        if (scenarios.Count == 0)
        {
            Console.Error.WriteLine("VEHDD prove: no scenarios to run.");
            return 1;
        }

        Console.WriteLine($"VEHDD COM prove: {workbookPath}");
        Console.WriteLine($"Scenarios: {scenarios.Count} (Excel must be installed; workbook opens once, hidden).");

        var mismatches = new List<string> { "key,field,excel,csharp,delta" };
        int ok = 0, compared = 0, skippedCs = 0, skippedEx = 0;

        using var session = ExcelComSession.Open(workbookPath, out var openErr);
        if (session == null)
        {
            Console.Error.WriteLine("VEHDD prove: " + (openErr ?? "could not start Excel or open workbook."));
            return 1;
        }

        int n = 0;
        foreach (var (f, p, tin, dew) in scenarios)
        {
            n++;
            if (n % 200 == 0) Console.WriteLine($"  ... {n}/{scenarios.Count}");

            var key = ScenarioKey(f, p, tin, dew);
            var cs = SizingEngine.Calculate(f, p, tin, dew);
            if (!cs.Success || cs.InputSheet == null || cs.InputSheet.I7 == 0)
            {
                skippedCs++;
                continue;
            }

            session.ApplyScenario(f, p, tin, dew);
            var ex = session.ReadInputOutputs();
            if (ex.I7 <= 0.5)
            {
                skippedEx++;
                continue;
            }

            compared++;
            bool all = true;
            all &= EqNum(key, "G43_model", ex.G43, ModelG43FromString(cs.Model), mismatches, 0.51);
            all &= EqNum(key, "F37_reqDes_kg", ex.F37, cs.RequiredDesiccantKg, mismatches, Math.Max(0.05, Math.Abs(ex.F37) * 1e-3));
            all &= EqNum(key, "F49_desVessel_kg", ex.F49, cs.DesiccantKg, mismatches, Math.Max(0.05, Math.Abs(ex.F49) * 1e-3));
            all &= EqNum(key, "F35_load_%", ex.F35, cs.LoadFactorPercent, mismatches, 0.08);
            all &= EqNum(key, "F52_contact_s", ex.F52, cs.ContactTimeActualSec, mismatches, 0.05);
            all &= EqNum(key, "F50_velocity_mps", ex.F50, CSharpVelocity(cs), mismatches, 5e-4);
            all &= EqNum(key, "F80_h", ex.F80, cs.F80, mismatches, 0.02);
            all &= EqNum(key, "F82_h", ex.F82, cs.F82, mismatches, 0.02);
            all &= EqNum(key, "F84_h", ex.F84, cs.F84, mismatches, 0.02);
            all &= EqNum(key, "F87_kWh_per_h", ex.F87, cs.HeatingKwhFixed, mismatches, Math.Max(0.02, Math.Abs(ex.F87) * 2e-3));
            all &= EqNum(key, "F88_kWh_per_h", ex.F88, cs.BlowerKwhFixed, mismatches, Math.Max(0.02, Math.Abs(ex.F88) * 2e-3));
            all &= EqNum(key, "F101_varHeater_kWh_per_h", ex.F101, cs.HeatingVar, mismatches, Math.Max(0.02, Math.Abs(ex.F101) * 2e-3));
            all &= EqNum(key, "F102_varMotor_kWh_per_h", ex.F102, cs.BlowerVar, mismatches, Math.Max(0.02, Math.Abs(ex.F102) * 2e-3));
            if (all) ok++;
        }

        Console.WriteLine($"Compared (both Excel+C# valid): {compared}. Exact-enough match: {ok}/{compared}.");
        Console.WriteLine($"Skipped (C# invalid): {skippedCs}, skipped (Excel I7=0): {skippedEx}.");

        if (compared == 0)
        {
            Console.WriteLine("VEHDD prove: no overlapping valid scenarios (check workbook + input limits).");
            return 1;
        }

        var outDir = Path.GetFullPath(Path.Combine(Environment.CurrentDirectory, "..", "DryerSizingApp", "data"));
        if (!Directory.Exists(outDir))
            outDir = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory ?? ".", "data"));
        Directory.CreateDirectory(outDir);
        var outPath = Path.Combine(outDir, "Vehdd_COM_vs_CSharp_Mismatches.csv");
        if (mismatches.Count > 1)
        {
            File.WriteAllLines(outPath, mismatches, new UTF8Encoding(true));
            Console.WriteLine($"Mismatches written to: {outPath}");
            return compared > 0 && ok < compared ? 2 : 0;
        }

        Console.WriteLine("PASS: no mismatches recorded.");
        return 0;
    }

    /// <summary>
    /// For each row, drives Excel COM and writes <c>*_Excel</c> columns from <b>input!</b> (matches <c>--gen50</c> layout).
    /// </summary>
    public static int FillComparisonCsvFromExcel(string csvPath, string workbookPath)
    {
        if (string.IsNullOrWhiteSpace(csvPath) || !File.Exists(csvPath))
        {
            Console.Error.WriteLine("fill-excel-csv: CSV not found.");
            return 1;
        }

        if (string.IsNullOrWhiteSpace(workbookPath) || !File.Exists(workbookPath))
        {
            Console.Error.WriteLine("fill-excel-csv: workbook not found: " + workbookPath);
            return 1;
        }

        string[] lines;
        try
        {
            using var fs = new FileStream(csvPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var sr = new StreamReader(fs, Encoding.UTF8, true);
            var all = sr.ReadToEnd();
            lines = all.Replace("\r\n", "\n").Split('\n');
            if (lines.Length > 0 && lines[^1].Length == 0) lines = lines[..^1];
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("fill-excel-csv: read failed: " + ex.Message);
            return 1;
        }

        if (lines.Length < 2)
        {
            Console.Error.WriteLine("fill-excel-csv: CSV has no data rows.");
            return 1;
        }

        var header = ParseCsvLine(lines[0]);
        var col = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < header.Length; i++)
        {
            var key = header[i].Trim();
            if (!col.ContainsKey(key)) col[key] = i;
        }

        int Idx(string name) => col.TryGetValue(name, out var i) ? i : -1;
        int iFlow = Idx("flow"), iP = Idx("p_bar"), iTin = Idx("tin_C"), iDew = Idx("dew_C");
        if (iFlow < 0 || iP < 0 || iTin < 0 || iDew < 0)
        {
            Console.Error.WriteLine("fill-excel-csv: need columns flow, p_bar, tin_C, dew_C.");
            return 1;
        }

        static string Fmt(double v, int decimals) =>
            v.ToString($"F{decimals}", CultureInfo.InvariantCulture);

        static double? ParseD(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return null;
            if (double.TryParse(s.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var v)) return v;
            if (double.TryParse(s.Trim().Replace(',', '.'), NumberStyles.Any, CultureInfo.InvariantCulture, out v)) return v;
            return null;
        }

        Console.WriteLine("fill-excel-csv: workbook = " + workbookPath);
        using var session = ExcelComSession.Open(workbookPath, out var openErr);
        if (session == null)
        {
            Console.Error.WriteLine("fill-excel-csv: " + (openErr ?? "Excel not available or workbook failed to open."));
            return 1;
        }

        Console.WriteLine("fill-excel-csv: using worksheet tab '" + session.CalculationSheetTab + "' (F37, G43, …).");

        int filled = 0, skipped = 0;
        for (int li = 1; li < lines.Length; li++)
        {
            var row = ParseCsvLine(lines[li]);
            if (row.All(string.IsNullOrWhiteSpace)) continue;
            if (row.Length < header.Length) Array.Resize(ref row, header.Length);

            var flow = ParseD(row[iFlow]);
            var p = ParseD(row[iP]);
            var tin = ParseD(row[iTin]);
            var dew = ParseD(row[iDew]);
            if (flow == null || p == null || tin == null || dew == null) continue;

            session.ApplyScenario(flow.Value, p.Value, tin.Value, dew.Value);
            var ex = session.ReadInputOutputs();
            if (ex.I7 <= 0.5)
            {
                skipped++;
                continue;
            }

            double d15 = session.ReadInputCell("D15");
            double f26 = session.ReadInputCell("F26");
            double f28 = session.ReadInputCell("F28");
            double f99 = session.ReadInputCell("F99");
            double waterPerH = d15 > 1e-9 ? f28 / d15 : 0;
            double totalVar = 2.0 * f99;

            void SetCol(string name, string value)
            {
                int ix = Idx(name);
                if (ix >= 0) row[ix] = value;
            }

            if (ex.G43 > 0)
                SetCol("Model_Excel", "VEHDD " + ((int)Math.Round(ex.G43)).ToString(CultureInfo.InvariantCulture));
            SetCol("DesiccantPerVessel_kg_Excel", Fmt(ex.F49, 2));
            SetCol("RequiredDesiccant_kg_Excel", Fmt(ex.F37, 1));
            SetCol("DryingPeriod_h_Excel", Fmt(d15, 2));
            SetCol("ContactTime_s_Excel", Fmt(ex.F52, 4));
            SetCol("Velocity_m_per_s_Excel", Fmt(ex.F50, 4));
            SetCol("FlowRef_Nm3_per_h_Excel", Fmt(f26, 0));
            SetCol("WaterLoad_kg_per_h_Excel", Fmt(waterPerH, 2));
            SetCol("HalfCycle_h_Excel", Fmt(d15, 2));
            SetCol("HeatingTime_h_Excel", Fmt(ex.F80, 2));
            SetCol("VacuumPumpRunTime_h_Excel", Fmt(ex.F82, 2));
            SetCol("RegenPeriod_h_Excel", Fmt(ex.F84, 2));
            SetCol("AvgHeater_kWh_per_h_Excel", Fmt(ex.F87, 2));
            SetCol("AvgBlower_kWh_per_h_Excel", Fmt(ex.F88, 2));
            SetCol("TotalCycle_Var_h_Excel", Fmt(totalVar, 2));
            SetCol("DryingHalfCycle_Var_h_Excel", Fmt(f99, 2));
            SetCol("AvgHeater_VarCycle_kWh_per_h_Excel", Fmt(ex.F101, 2));
            SetCol("AvgBlower_VarCycle_kWh_per_h_Excel", Fmt(ex.F102, 2));

            lines[li] = ToCsvLine(row);
            filled++;
            if (filled % 10 == 0) Console.WriteLine($"  filled {filled} rows...");
        }

        try
        {
            File.WriteAllLines(csvPath, lines, Encoding.UTF8);
            Console.WriteLine($"fill-excel-csv: wrote {filled} row(s); skipped (Excel I7=0): {skipped}. File: {csvPath}");
        }
        catch (IOException)
        {
            var alt = Path.Combine(
                Path.GetDirectoryName(csvPath) ?? ".",
                Path.GetFileNameWithoutExtension(csvPath) + "_excel_filled" + Path.GetExtension(csvPath));
            File.WriteAllLines(alt, lines, Encoding.UTF8);
            Console.WriteLine($"fill-excel-csv: target locked; wrote {filled} row(s) to: {alt}");
        }

        return 0;
    }

    static string ToCsvLine(string[] cells)
    {
        static string Esc(string s)
        {
            if (s.Contains('"') || s.Contains(',') || s.Contains('\n') || s.Contains('\r'))
                return "\"" + s.Replace("\"", "\"\"") + "\"";
            return s;
        }

        return string.Join(",", cells.Select(Esc));
    }

    static double CSharpVelocity(SizingResult cs)
    {
        if (cs.InputSheet == null) return 0;
        if (!TryParseModelG43(cs.Model, out var g43)) return 0;
        ExcelThermalChain.GetVelocityAndContactTime(
            cs.InputSheet.F26, g43, cs.InputSheet.ActualDewpointC, cs.InputSheet.I7,
            out double f50, out _, out _, out _);
        return f50;
    }

    static bool EqNum(string key, string field, double excel, double csharp, List<string> rows, double tol)
    {
        var d = excel - csharp;
        if (double.IsNaN(excel) && double.IsNaN(csharp)) return true;
        if (Math.Abs(d) <= tol) return true;
        rows.Add($"{key},{field},{excel.ToString("G12", CultureInfo.InvariantCulture)},{csharp.ToString("G12", CultureInfo.InvariantCulture)},{d.ToString("G12", CultureInfo.InvariantCulture)}");
        return false;
    }

    static double ModelG43FromString(string model)
    {
        return TryParseModelG43(model, out var g) ? g : double.NaN;
    }

    static bool TryParseModelG43(string model, out double g43)
    {
        g43 = 0;
        var parts = model.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length < 2) return false;
        return double.TryParse(parts[^1], NumberStyles.Any, CultureInfo.InvariantCulture, out g43);
    }

    static string ScenarioKey(double f, double p, double tin, double dew)
    {
        var inv = CultureInfo.InvariantCulture;
        var pWhole = Math.Abs(p - Math.Round(p)) < 1e-6;
        var pStr = pWhole ? p.ToString("F0", inv) : p.ToString("F1", inv);
        return $"{f:F0}/{pStr}/{tin:F0}/{dew:F0}";
    }

    /// <summary>Default VEHDD-oriented grid when no CSV is passed (not related to other dryer product lines).</summary>
    static List<(double f, double p, double tin, double dew)> BuildDefaultScenarioGrid()
    {
        double[] flows = { 500, 1000, 1500, 2000, 2500, 3000, 3500, 4000, 4500, 5000 };
        double[] pressures = { 6, 7, 8, 9, 10 };
        double[] tins = { 20, 25, 30, 35, 40 };
        double[] dews = { -25, -40, -50, -60, -70 };
        var list = new List<(double, double, double, double)>();
        foreach (var f in flows)
        foreach (var p in pressures)
        foreach (var tin in tins)
        foreach (var dew in dews)
        {
            if (!ExcelInputSheet.IsValidDeltaT(tin, dew)) continue;
            list.Add((f, p, tin, dew));
        }
        return list;
    }

    static List<(double f, double p, double tin, double dew)> LoadScenariosFromCsv(string path)
    {
        var list = new List<(double, double, double, double)>();
        var lines = File.ReadAllLines(path);
        if (lines.Length < 2) return list;
        var header = ParseCsvLine(lines[0]);
        int iF = FindCol(header, "flow");
        int iP = FindCol(header, "p_bar");
        int iT = FindCol(header, "tin_C");
        int iD = FindCol(header, "dew_C");
        if (iF < 0 || iP < 0 || iT < 0 || iD < 0)
        {
            Console.Error.WriteLine("CSV needs columns: flow, p_bar, tin_C, dew_C");
            return list;
        }
        for (int li = 1; li < lines.Length; li++)
        {
            var row = ParseCsvLine(lines[li]);
            if (row.All(string.IsNullOrWhiteSpace)) continue;
            if (row.Length <= Math.Max(Math.Max(iF, iP), Math.Max(iT, iD))) continue;
            if (!double.TryParse(row[iF].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var f)) continue;
            if (!double.TryParse(row[iP].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var p)) continue;
            if (!double.TryParse(row[iT].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var tin)) continue;
            if (!double.TryParse(row[iD].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var dew)) continue;
            list.Add((f, p, tin, dew));
        }
        return list;
    }

    static int FindCol(string[] header, string name)
    {
        for (int i = 0; i < header.Length; i++)
            if (string.Equals(header[i].Trim(), name, StringComparison.OrdinalIgnoreCase))
                return i;
        return -1;
    }

    static string[] ParseCsvLine(string line)
    {
        var list = new List<string>();
        var sb = new StringBuilder();
        bool q = false;
        for (int i = 0; i < line.Length; i++)
        {
            char ch = line[i];
            if (q)
            {
                if (ch == '"')
                {
                    if (i + 1 < line.Length && line[i + 1] == '"') { sb.Append('"'); i++; }
                    else q = false;
                }
                else sb.Append(ch);
            }
            else
            {
                if (ch == ',') { list.Add(sb.ToString()); sb.Clear(); }
                else if (ch == '"') q = true;
                else sb.Append(ch);
            }
        }
        list.Add(sb.ToString());
        return list.ToArray();
    }

    public readonly record struct ExcelOutputs(
        double I7, double G43, double F37, double F49, double F35, double F52, double F50,
        double F80, double F82, double F84, double F87, double F88, double F101, double F102);

    sealed class ExcelComSession : IDisposable
    {
        object? _app;
        object? _wb;
        object? _input;
        object? _start;

        /// <summary>Tab name used for F37, G43, etc. (for logging).</summary>
        public string CalculationSheetTab { get; private set; } = "";

        static string FormatExceptionChain(Exception ex)
        {
            if (ex is TargetInvocationException tie && tie.InnerException != null)
                ex = tie.InnerException;
            var sb = new StringBuilder();
            for (Exception? e = ex; e != null; e = e.InnerException)
            {
                if (sb.Length > 0) sb.Append(" → ");
                sb.Append(e.GetType().Name).Append(": ").Append(e.Message);
                if (e is COMException com)
                    sb.Append(" [HRESULT 0x").Append(com.ErrorCode.ToString("X8")).Append(']');
            }
            return sb.ToString();
        }

        /// <summary>Excel <c>Workbooks.Open</c> has 15 parameters; late-binding with only Filename often fails.</summary>
        /// <remarks>
        /// <paramref name="updateLinks"/> = 2 is <c>xlUpdateLinksNever</c>: skip refreshing external links (avoids
        /// "UNABLE TO REFRESH" / linked-workbook prompts that break automation).
        /// </remarks>
        static object? OpenWorkbookCom(object workbooks, string fullPath, int updateLinks = 2)
        {
            // Some Excel builds / IDispatch wrappers reject the full 15-arg Open signature (DISP_E_MEMBERNOTFOUND).
            try
            {
                var args = new object[15];
                args[0] = fullPath;
                args[1] = updateLinks; // xlUpdateLinksNever = 2
                for (int i = 2; i < 15; i++)
                    args[i] = Type.Missing;
                return workbooks.GetType().InvokeMember(
                    "Open",
                    InvokeMeth,
                    null,
                    workbooks,
                    args,
                    CultureInfo.InvariantCulture);
            }
            catch
            {
                try
                {
                    return workbooks.GetType().InvokeMember(
                        "Open",
                        InvokeMeth,
                        null,
                        workbooks,
                        new object[] { fullPath, updateLinks },
                        CultureInfo.InvariantCulture);
                }
                catch
                {
                    return workbooks.GetType().InvokeMember(
                        "Open",
                        InvokeMeth,
                        null,
                        workbooks,
                        new object[] { fullPath },
                        CultureInfo.InvariantCulture);
                }
            }
        }

        public static ExcelComSession? Open(string path, out string? error)
        {
            error = null;
            object? app = null;
            object? wb = null;
            try
            {
                var fullPath = Path.GetFullPath(path.Trim().Trim('"'));
                if (!File.Exists(fullPath))
                {
                    error = "Workbook file not found: " + fullPath;
                    return null;
                }

                var excelType = Type.GetTypeFromProgID("Excel.Application");
                if (excelType == null)
                {
                    error = "Excel.Application is not registered. Install Microsoft Excel (desktop) for Windows.";
                    return null;
                }

                app = Activator.CreateInstance(excelType);
                if (app == null)
                {
                    error = "Could not create Excel.Application instance.";
                    return null;
                }

                SetProperty(app, "Visible", false);
                SetProperty(app, "DisplayAlerts", false);
                SetProperty(app, "ScreenUpdating", false);
                // xlCalculationAutomatic = -4105 — manual mode leaves I7 / result cells stale after Value2 writes.
                try { SetProperty(app, "Calculation", -4105); } catch { /* ignore */ }
                // Suppress "update links?" prompts (linked workbooks that fail to refresh break COM otherwise).
                try { SetProperty(app, "AskToUpdateLinks", false); } catch { /* not all Excel builds expose it */ }

                var workbooks = GetProperty(app, "Workbooks");
                if (workbooks == null)
                {
                    error = "Could not get Excel Workbooks collection.";
                    Release(app);
                    return null;
                }

                try
                {
                    wb = OpenWorkbookCom(workbooks, fullPath);
                }
                catch (TargetInvocationException tie)
                {
                    error = "Workbooks.Open failed: " + FormatExceptionChain(tie.InnerException ?? tie);
                    Release(workbooks);
                    Quit(app);
                    return null;
                }
                catch (Exception ex)
                {
                    error = "Workbooks.Open failed: " + FormatExceptionChain(ex);
                    Release(workbooks);
                    Quit(app);
                    return null;
                }

                Release(workbooks);
                if (wb == null)
                {
                    error = "Workbooks.Open returned null for: " + fullPath;
                    Quit(app);
                    return null;
                }

                // Protected View / OneDrive: the Workbook reference from Open may not allow Worksheets until Edit.
                // Re-bind via Workbooks only when the live workbook cannot enumerate sheets (avoids blind Release).
                TryExitProtectedView(app);
                var wbNav = FindWorkbookByPath(app, fullPath) ?? TryGetActiveWorkbookForPath(app, fullPath);
                bool wbOk = TryVerifyWorkbookSheets(wb);
                bool navOk = wbNav != null && TryVerifyWorkbookSheets(wbNav);
                if (!wbOk && navOk && wbNav != null)
                {
                    Release(wb);
                    wb = wbNav;
                }
                else if (wbNav != null)
                    Release(wbNav);

                var input = ResolveCalculationSheet(wb, out var tabName);
                if (input == null)
                {
                    var all = EnumerateSheetNames(wb, out var sheetDiag);
                    var listed = all.Count > 0
                        ? string.Join(", ", all.Select(n => "'" + n + "'"))
                        : "(could not read sheet names" + (sheetDiag != null ? "; detail: " + sheetDiag : "") + ")";
                    error =
                        "Opened file but no known calculation sheet. Tried: input, Input Page, Eingabe, Berechnung, … " +
                        "or any tab whose name contains 'input'. Tabs in this file: " + listed + ".";
                    CloseWb(wb);
                    Quit(app);
                    return null;
                }

                var start = ResolveStartSheet(wb);
                return new ExcelComSession
                {
                    _app = app,
                    _wb = wb,
                    _input = input,
                    _start = start,
                    CalculationSheetTab = tabName ?? ""
                };
            }
            catch (Exception ex)
            {
                error = "Excel COM error: " + FormatExceptionChain(ex);
                try { if (wb != null) CloseWb(wb); } catch { }
                try { if (app != null) Quit(app); } catch { }
                return null;
            }
        }

        /// <summary>
        /// True if we can get a real sheet via <c>Item(1)</c>. In Protected View, <c>Worksheets.Count</c> may be 0 while
        /// <c>Sheets.Count</c> &gt; 0 but <c>Item</c> still fails — counting alone is not enough.
        /// </summary>
        static bool TryVerifyWorkbookSheets(object wb)
        {
            foreach (var prop in new[] { "Worksheets", "Sheets" })
            {
                object? coll = null;
                try
                {
                    coll = GetProperty(wb, prop);
                    if (coll == null) continue;
                    if (ComCount(coll) <= 0) continue;
                    object? sh = null;
                    try
                    {
                        sh = GetCollectionItem(coll, 1);
                        if (sh != null) return true;
                    }
                    catch
                    {
                        /* blocked PV / COM — try other collection */
                    }
                    finally
                    {
                        if (sh != null) Release(sh);
                    }
                }
                catch
                {
                    /* next */
                }
                finally
                {
                    if (coll != null) Release(coll);
                }
            }

            return false;
        }

        public void ApplyScenario(double fad, double pressure, double inlet, double dewSigned)
        {
            double dewMag = Math.Abs(dewSigned);
            // ReadInputOutputs always uses the calculation ("input") sheet. A "start" menu sheet must not be the
            // only write target or I7/F37 stay zero while start!G21 etc. are updated.
            // Align with <see cref="ExcelInputSheet.FromInputs"/>: D9 ref 20°C, D12 moisture chain, F10/F11 mirrors.
            const double refTempC = 20;
            SetCell(_input!, "D8", fad);
            SetCell(_input!, "F8", fad);
            SetCell(_input!, "D9", refTempC);
            SetCell(_input!, "D10", pressure);
            SetCell(_input!, "F10", pressure);
            SetCell(_input!, "D11", inlet);
            SetCell(_input!, "F11", inlet);
            SetCell(_input!, "D12", inlet);
            SetCell(_input!, "D14", dewMag);

            // Match <see cref="ExcelInputSheet.FromInputs"/>: G19=1 = variable cycle (S272=2, N16/F99/F101/F102).
            // Default workbook often has start!G40=0 → input!G19=0 (fixed); C# gen50 / SizingEngine use G19=1.
            const double variableCycleG19 = 1;
            if (_start != null)
                SetCell(_start, "G40", variableCycleG19);
            SetCell(_input!, "G19", variableCycleG19);

            if (_start != null)
            {
                SetCell(_start, "G21", fad);
                SetCell(_start, "G23", refTempC);
                SetCell(_start, "G25", pressure);
                // input!D12 often = +start!G16 (inlet); keep G16 in sync, not only G27→D11.
                SetCell(_start, "G16", inlet);
                SetCell(_start, "G27", inlet);
                SetCell(_start, "G30", inlet);
                SetCell(_start, "G33", dewMag);
                SetCell(_start, "G49", fad);
                SetCell(_start, "G51", pressure);
                // Match <see cref="ExcelInputSheet.FromInputs"/>: no fridge upfront, M20 F13 path, G44 for regen branch.
                SetCell(_start, "G24", 0);
                SetCell(_start, "G42", 0);
                SetCell(_start, "G44", 180);
            }

            // CalculateFullRebuild is not on all Excel builds (DISP_E_MEMBERNOTFOUND on older versions).
            try
            {
                Invoke(_app!, "CalculateFullRebuild");
            }
            catch
            {
                try { Invoke(_app!, "Calculate"); } catch { /* best effort */ }
            }

            try
            {
                if (_wb != null) Invoke(_wb, "Calculate");
            }
            catch
            {
                /* ignore */
            }
        }

        public ExcelOutputs ReadInputOutputs()
        {
            var input = _input!;
            double i7 = GetCellValue(input, "I7");
            double g43 = GetCellValue(input, "G43");
            double f37 = GetCellValue(input, "F37");
            double f49 = GetCellValue(input, "F49");
            double f35 = GetCellValue(input, "F35");
            double f52 = GetCellValue(input, "F52");
            double f50 = GetCellValue(input, "F50");
            double f80 = GetCellValue(input, "F80");
            double f82 = GetCellValue(input, "F82");
            double f84 = GetCellValue(input, "F84");
            double f87 = GetCellValue(input, "F87");
            double f88 = GetCellValue(input, "F88");
            double f101 = GetCellValue(input, "F101");
            double f102 = GetCellValue(input, "F102");
            return new ExcelOutputs(i7, g43, f37, f49, f35, f52, f50, f80, f82, f84, f87, f88, f101, f102);
        }

        /// <summary>Read a numeric value from the <c>input</c> sheet (e.g. D15, F26, F99).</summary>
        public double ReadInputCell(string address) => GetCellValue(_input!, address);

        public void Dispose()
        {
            try { if (_input != null) Release(_input); } catch { }
            _input = null;
            try { if (_start != null) Release(_start); } catch { }
            _start = null;
            try { if (_wb != null) CloseWb(_wb); } catch { }
            _wb = null;
            try { if (_app != null) Quit(_app); } catch { }
            _app = null;
        }

        static void Quit(object app)
        {
            try { Invoke(app, "Quit"); } catch { }
            Release(app);
        }

        static void Release(object? obj)
        {
            if (obj != null) try { Marshal.ReleaseComObject(obj); } catch { }
        }

        static object? GetProperty(object obj, string name) =>
            obj.GetType().InvokeMember(name, GetProp, null, obj, null, CultureInfo.InvariantCulture);

        static void SetProperty(object obj, string name, object value) =>
            obj.GetType().InvokeMember(name, SetProp, null, obj, new[] { value }, CultureInfo.InvariantCulture);

        static object? Invoke(object obj, string method, params object?[] args)
        {
            var a = new object[args.Length];
            for (int i = 0; i < args.Length; i++) a[i] = args[i] ?? Type.Missing;
            return obj.GetType().InvokeMember(method, InvokeMeth, null, obj, a, CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Excel <c>Workbooks</c>, <c>Worksheets</c>, <c>Sheets</c>, <c>ProtectedViewWindows</c>, etc. expose
        /// <c>Item</c> as an indexed <b>property</b>. Using <see cref="Invoke"/> (InvokeMethod) often yields
        /// <c>DISP_E_MEMBERNOTFOUND</c> under late binding.
        /// </summary>
        static object? GetCollectionItem(object comCollection, int oneBasedIndex)
        {
            object[] ix = { oneBasedIndex };
            var t = comCollection.GetType();
            try
            {
                return t.InvokeMember("Item", GetProp, null, comCollection, ix, CultureInfo.InvariantCulture);
            }
            catch
            {
                try
                {
                    return t.InvokeMember("Item", InvokeMeth, null, comCollection, ix, CultureInfo.InvariantCulture);
                }
                catch
                {
                    try
                    {
                        return t.InvokeMember("get_Item", InvokeMeth, null, comCollection, ix, CultureInfo.InvariantCulture);
                    }
                    catch
                    {
                        return null;
                    }
                }
            }
        }

        /// <summary>Excel COM often returns <see cref="double"/> for <c>Count</c>; direct <c>(int)</c> cast throws.</summary>
        static int ComCount(object? comObj)
        {
            if (comObj == null) return 0;
            try
            {
                var v = GetProperty(comObj, "Count");
                if (v == null) return 0;
                return v switch
                {
                    int i => i,
                    long l => (int)l,
                    short s => s,
                    ushort us => us,
                    double d => (int)d,
                    float f => (int)f,
                    _ => Convert.ToInt32(v, CultureInfo.InvariantCulture)
                };
            }
            catch
            {
                return 0;
            }
        }

        /// <summary>Files from OneDrive/internet open in Protected View — sheets are blocked until <c>Edit</c>.</summary>
        static void TryExitProtectedView(object app)
        {
            try
            {
                // After each Edit(), the PV window count drops; repeat until none remain.
                for (int round = 0; round < 8; round++)
                {
                    object? pvws = GetProperty(app, "ProtectedViewWindows");
                    if (pvws == null) return;
                    int n = ComCount(pvws);
                    if (n <= 0)
                    {
                        Release(pvws);
                        return;
                    }

                    object? pvw = null;
                    try
                    {
                        pvw = GetCollectionItem(pvws, 1);
                    }
                    finally
                    {
                        Release(pvws);
                    }

                    if (pvw == null) return;
                    try
                    {
                        Invoke(pvw, "Edit");
                    }
                    finally
                    {
                        Release(pvw);
                    }
                }
            }
            catch
            {
                /* ignore */
            }
        }

        /// <summary>When <see cref="FindWorkbookByPath"/> cannot match (e.g. odd FullName), use the active book if it is our file.</summary>
        static object? TryGetActiveWorkbookForPath(object app, string fullPath)
        {
            object? awb = null;
            try
            {
                awb = GetProperty(app, "ActiveWorkbook");
                if (awb == null) return null;
                var want = Path.GetFullPath(fullPath);
                var file = Path.GetFileName(want);
                try
                {
                    var fullObj = GetProperty(awb, "FullName")?.ToString();
                    if (!string.IsNullOrEmpty(fullObj))
                    {
                        try
                        {
                            if (string.Equals(Path.GetFullPath(fullObj), want, StringComparison.OrdinalIgnoreCase))
                                return awb;
                        }
                        catch
                        {
                            if (string.Equals(fullObj.Trim(), want.Trim(), StringComparison.OrdinalIgnoreCase))
                                return awb;
                        }
                    }

                    var name = GetProperty(awb, "Name")?.ToString();
                    if (string.Equals(name, file, StringComparison.OrdinalIgnoreCase))
                        return awb;
                }
                catch
                {
                    /* fall through to release */
                }

                Release(awb);
                return null;
            }
            catch
            {
                if (awb != null) try { Release(awb); } catch { /* ignore */ }
                return null;
            }
        }

        /// <summary>After Protected View <c>Edit</c>, prefer the real workbook reference from <c>Workbooks</c>.</summary>
        static object? FindWorkbookByPath(object app, string fullPath)
        {
            fullPath = Path.GetFullPath(fullPath);
            var file = Path.GetFileName(fullPath);
            object? wbs = null;
            try
            {
                wbs = GetProperty(app, "Workbooks");
                if (wbs == null) return null;
                int n = ComCount(wbs);
                for (int i = 1; i <= n; i++)
                {
                    var w = GetCollectionItem(wbs, i);
                    if (w == null) continue;
                    try
                    {
                        var full = GetProperty(w, "FullName")?.ToString();
                        var name = GetProperty(w, "Name")?.ToString();
                        if (string.Equals(full, fullPath, StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(name, file, StringComparison.OrdinalIgnoreCase))
                            return w;
                    }
                    catch
                    {
                        /* next */
                    }
                    Release(w);
                }

                return null;
            }
            catch
            {
                return null;
            }
            finally
            {
                if (wbs != null) Release(wbs);
            }
        }

        static List<string> EnumerateSheetNames(object wb, out string? diagnostic)
        {
            diagnostic = null;
            var list = new List<string>();
            foreach (var collProp in new[] { "Worksheets", "Sheets" })
            {
                object? coll = null;
                try
                {
                    try
                    {
                        coll = GetProperty(wb, collProp);
                    }
                    catch
                    {
                        continue;
                    }

                    if (coll == null) continue;
                    var collNonNull = coll;
                    int count = ComCount(collNonNull);
                    for (int i = 1; i <= count; i++)
                    {
                        object? sh = null;
                        try
                        {
                            sh = GetCollectionItem(collNonNull, i);
                            if (sh == null) continue;
                            try
                            {
                                list.Add(GetProperty(sh, "Name")?.ToString()?.Trim() ?? "?");
                            }
                            catch
                            {
                                list.Add("?");
                            }
                        }
                        finally
                        {
                            if (sh != null) Release(sh);
                        }
                    }
                }
                catch (Exception ex)
                {
                    diagnostic = collProp + ": " + FormatExceptionChain(ex);
                }
                finally
                {
                    if (coll != null) Release(coll);
                }

                if (list.Count > 0) return list;
            }

            return list;
        }

        static List<string> EnumerateSheetNames(object wb) => EnumerateSheetNames(wb, out _);

        static object? GetSheet(object wb, string sheetName)
        {
            var want = sheetName.Trim();
            foreach (var collProp in new[] { "Worksheets", "Sheets" })
            {
                object? coll = null;
                try
                {
                    try
                    {
                        coll = GetProperty(wb, collProp);
                    }
                    catch
                    {
                        continue;
                    }

                    if (coll == null) continue;
                    var collNonNull = coll;
                    int count = ComCount(collNonNull);
                    for (int i = 1; i <= count; i++)
                    {
                        object? sh = null;
                        try
                        {
                            sh = GetCollectionItem(collNonNull, i);
                            if (sh == null) continue;
                            string? name;
                            try
                            {
                                name = GetProperty(sh, "Name")?.ToString()?.Trim();
                            }
                            catch
                            {
                                Release(sh);
                                continue;
                            }

                            if (string.Equals(name, want, StringComparison.OrdinalIgnoreCase))
                            {
                                Release(coll);
                                coll = null;
                                return sh;
                            }

                            Release(sh);
                        }
                        catch
                        {
                            if (sh != null) Release(sh);
                        }
                    }

                    Release(coll);
                    coll = null;
                }
                finally
                {
                    if (coll != null) Release(coll);
                }
            }

            return null;
        }

        /// <summary>VEHDD 2011 books may use "input", "Input Page", German names, etc.</summary>
        static object? ResolveCalculationSheet(object wb, out string? chosenTabName)
        {
            chosenTabName = null;
            string[] tryExact =
            {
                "input",
                "Input Page",
                "INPUT PAGE",
                "Input",
                "INPUT",
                "Eingabe",
                "EINGABE",
                "Berechnung",
                "Calculation",
                "Daten",
                "Rechenblatt",
            };

            foreach (var n in tryExact)
            {
                var sh = GetSheet(wb, n);
                if (sh != null)
                {
                    try
                    {
                        chosenTabName = GetProperty(sh, "Name")?.ToString()?.Trim() ?? n;
                    }
                    catch
                    {
                        chosenTabName = n;
                    }

                    return sh;
                }
            }

            foreach (var actual in EnumerateSheetNames(wb))
            {
                if (actual.IndexOf("input", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    var sh = GetSheet(wb, actual);
                    if (sh != null)
                    {
                        chosenTabName = actual;
                        return sh;
                    }
                }
            }

            return null;
        }

        static object? ResolveStartSheet(object wb)
        {
            foreach (var n in new[] { "start", "Start", "START", "Anfang" })
            {
                var sh = GetSheet(wb, n);
                if (sh != null) return sh;
            }

            return null;
        }

        static void CloseWb(object wb)
        {
            try { Invoke(wb, "Close", false); } catch { }
            Release(wb);
        }

        /// <summary>
        /// <c>Worksheet.Range</c> is a parameterized property; <see cref="Invoke"/> (InvokeMethod) often fails with
        /// <c>DISP_E_MEMBERNOTFOUND</c> — same pattern as <see cref="GetCollectionItem"/>.
        /// </summary>
        static object? GetRange(object sheet, string address)
        {
            object[] args = { address, Type.Missing };
            var t = sheet.GetType();
            try
            {
                return t.InvokeMember("Range", GetProp, null, sheet, args, CultureInfo.InvariantCulture);
            }
            catch
            {
                try
                {
                    return t.InvokeMember("Range", InvokeMeth, null, sheet, args, CultureInfo.InvariantCulture);
                }
                catch
                {
                    try
                    {
                        return t.InvokeMember("get_Range", InvokeMeth, null, sheet, args, CultureInfo.InvariantCulture);
                    }
                    catch
                    {
                        return null;
                    }
                }
            }
        }

        static void SetCell(object sheet, string address, double value)
        {
            try
            {
                var r = GetRange(sheet, address);
                if (r != null)
                {
                    SetProperty(r, "Value2", value);
                    Release(r);
                }
            }
            catch { }
        }

        static double GetCellValue(object sheet, string address)
        {
            try
            {
                var r = GetRange(sheet, address);
                if (r == null) return 0;
                var v = GetProperty(r, "Value2");
                Release(r);
                if (v is double d) return d;
                if (v is int ii) return ii;
                if (v is float f) return f;
                if (v != null && v != DBNull.Value && double.TryParse(v.ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, out var d2))
                    return d2;
            }
            catch { }
            return 0;
        }
    }
}
