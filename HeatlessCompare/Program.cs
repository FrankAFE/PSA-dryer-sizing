using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using DryerSizingApp;
using HeatlessCompare;

// Single scenario: dotnet run --project HeatlessCompare -- 1000 8 35 -40
var cmdArgs = Environment.GetCommandLineArgs();
if (cmdArgs.Length >= 2 && string.Equals(cmdArgs[1], "--eval-workbook", StringComparison.OrdinalIgnoreCase))
{
    RunWorkbookEval();
    return;
}
if (cmdArgs.Length >= 2 && string.Equals(cmdArgs[1], "--dump-factor-kalt-af-ag", StringComparison.OrdinalIgnoreCase))
{
    DumpFactorKaltAfAg();
    return;
}
if (cmdArgs.Length >= 2 && string.Equals(cmdArgs[1], "--list-snapshot-resources", StringComparison.OrdinalIgnoreCase))
{
    ListSnapshotResources();
    return;
}
if (cmdArgs.Length >= 2 && string.Equals(cmdArgs[1], "--prove-match", StringComparison.OrdinalIgnoreCase))
{
    ProveExcelVsCSharpMatch();
    return;
}
if (cmdArgs.Length >= 6 && string.Equals(cmdArgs[1], "--debug-excel", StringComparison.OrdinalIgnoreCase) &&
    double.TryParse(cmdArgs[2], NumberStyles.Any, CultureInfo.InvariantCulture, out var dFlow) &&
    double.TryParse(cmdArgs[3], NumberStyles.Any, CultureInfo.InvariantCulture, out var dPress) &&
    double.TryParse(cmdArgs[4], NumberStyles.Any, CultureInfo.InvariantCulture, out var dTin) &&
    double.TryParse(cmdArgs[5], NumberStyles.Any, CultureInfo.InvariantCulture, out var dDew))
{
    DebugExcelScenario(dFlow, dPress, dTin, dDew);
    return;
}
if (cmdArgs.Length >= 5 && double.TryParse(cmdArgs[1], NumberStyles.Any, CultureInfo.InvariantCulture, out var sFlow) &&
    double.TryParse(cmdArgs[2], NumberStyles.Any, CultureInfo.InvariantCulture, out var sPress) &&
    double.TryParse(cmdArgs[3], NumberStyles.Any, CultureInfo.InvariantCulture, out var sInlet) &&
    double.TryParse(cmdArgs[4], NumberStyles.Any, CultureInfo.InvariantCulture, out var sDew))
{
    RunSingleScenario(sFlow, sPress, sInlet, sDew);
    return;
}

// Same scenarios in Excel and C#: flow 150–3000, pressure 7–10.5, inlet 20–50 °C, dew -25/-40/-50/-60/-70
var flows = new[] { 150.0, 300.0, 500.0, 700.0, 1000.0, 1500.0, 2000.0, 2500.0, 3000.0 };
var pressures = new[] { 7.0, 7.5, 8.0, 8.5, 9.0, 9.5, 10.0, 10.5 };
var inlets = new[] { 20.0, 25.0, 30.0, 35.0, 40.0, 45.0, 50.0 };
var dews = new[] { -25.0, -40.0, -50.0, -60.0, -70.0 };

var scenarios = new List<(double flow, double pressure, double inlet, double dew)>();
foreach (var f in flows)
foreach (var p in pressures)
foreach (var i in inlets)
foreach (var d in dews)
    scenarios.Add((f, p, i, d));

var outDir = Path.GetFullPath(Path.Combine(Environment.CurrentDirectory, "DryerSizingApp", "data"));
if (!Directory.Exists(outDir))
    outDir = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory ?? ".", "..", "..", "..", "..", "DryerSizingApp", "data"));

var excelPath = Path.Combine(outDir, "Heatless_Excel_values.csv");
// Load Excel results for comparison only (C# engine does not use this; it calculates only)
var excelByKey = new Dictionary<string, ExcelRow>(StringComparer.Ordinal);
if (File.Exists(excelPath))
{
    foreach (var line in File.ReadAllLines(excelPath).Skip(1))
    {
        var p = line.Split(',');
        if (p.Length < 4 || string.IsNullOrWhiteSpace(p[0])) continue;
        var key = p[0].Trim();
        excelByKey[key] = new ExcelRow(
            Model: p.Length > 1 ? p[1].Trim() : "",
            PurgeFixed: ParseD(p, 2),
            PurgeVar: ParseD(p, 3),
            DesiccantActual: ParseD(p, 7),
            DesiccantRequired: ParseD(p, 8),
            Velocity: ParseD(p, 9),
            ContactActual: ParseD(p, 10),
            ContactRequired: ParseD(p, 11),
            CycleTimeFixed: ParseD(p, 13),
            CycleTimeVariable: ParseD(p, 12),
            F59: ParseD(p, 14),
            L108: ParseD(p, 15),
            K30: ParseD(p, 16),
            D32Full: ParseD(p, 17),
            F32FullVar: ParseD(p, 18),
            D33Half: ParseD(p, 19),
            F33HalfVar: ParseD(p, 20));
    }
}

var inv = CultureInfo.InvariantCulture;
var csv = new List<string>();
csv.Add("flow_m3/h,pressure_bars,inlet_C,dew_C," +
    "Model_Excel,Model_Csharp,Model_Match," +
    "PurgeFixed_m3h_Excel,PurgeFixed_m3h_Csharp,PurgeFixed_Match," +
    "PurgeVar_m3h_Excel,PurgeVar_m3h_Csharp,PurgeVar_Match," +
    "Desiccant_kg_Excel,Desiccant_kg_Csharp,Desiccant_Match," +
    "FixedFullCycle_min_Excel,FixedFullCycle_min_Csharp,VariableFullCycle_min_Excel,VariableFullCycle_min_Csharp," +
    "FixedHalfCycle_min_Excel,FixedHalfCycle_min_Csharp,VariableHalfCycle_min_Excel,VariableHalfCycle_min_Csharp," +
    "All_Match");

foreach (var (flow, pressure, inlet, dew) in scenarios)
{
    // Key must match Heatless_Excel_values.csv: 150/7/20/-25 or 150/7.5/20/-25
    var pWhole = Math.Abs(pressure - Math.Round(pressure, 0)) < 1e-6;
    var pStr = pWhole ? pressure.ToString("F0", inv) : pressure.ToString("F1", inv);
    var key = $"{flow:F0}/{pStr}/{inlet:F0}/{dew:F0}";
    excelByKey.TryGetValue(key, out var excel);

    // C# calculates using same formulas as Excel (no lookup)
    var csharp = HeatlessEngine.Calculate(flow, pressure, inlet, dew);

    var excelModel = excel?.Model ?? "";
    var csharpModel = csharp.PrimaryModel;
    var modelMatch = HasExcel(excel) && string.Equals(excel?.Model ?? "", csharpModel, StringComparison.OrdinalIgnoreCase);

    var excelPf = excel?.PurgeFixed;
    var csharpPf = csharp.PurgeFixed;
    const double Tol = 0.5;
    var pfMatch = !HasExcel(excel) || !excelPf.HasValue || Math.Abs(excelPf.Value - csharpPf) < Tol;

    var excelPv = excel?.PurgeVar;
    var csharpPv = csharp.PurgeVariable;
    var pvMatch = !HasExcel(excel) || !excelPv.HasValue || Math.Abs(excelPv.Value - csharpPv) < Tol;

    var excelDes = excel?.DesiccantActual;
    var csharpDes = csharp.DesiccantActualKg;
    var desMatch = !HasExcel(excel) || !excelDes.HasValue || Math.Abs(excelDes.Value - csharpDes) < Tol;

    bool allMatch = HasExcel(excel) && modelMatch && pfMatch && pvMatch && desMatch;

    // Cycle times: from Angebot K-MT & KEN D32,F32,D33,F33 when exported; else fallback to 2*D16, 2*F33, D16, F63.
    double csharpD32 = csharp.FixedCycleFullMin;
    double csharpD33 = csharp.FixedCycleHalfMin;
    double csharpF32 = csharp.VariableCycleFullMin;
    double csharpF33 = csharp.VariableCycleHalfMin;
    double? excelD32 = excel?.D32Full ?? (excel?.CycleTimeFixed.HasValue == true ? 2.0 * excel.CycleTimeFixed.Value : null);
    double? excelD33 = excel?.D33Half ?? excel?.CycleTimeFixed;
    double? excelF32 = excel?.F32FullVar ?? (excel?.CycleTimeVariable.HasValue == true ? 2.0 * excel.CycleTimeVariable.Value : null);
    double? excelF33 = excel?.F33HalfVar ?? excel?.CycleTimeVariable;

    csv.Add(string.Join(",",
        flow.ToString("F0", inv),
        pressure.ToString("F1", inv),
        inlet.ToString("F0", inv),
        dew.ToString("F0", inv),
        excelModel,
        csharpModel,
        modelMatch ? "Yes" : "No",
        excelPf.HasValue ? excelPf.Value.ToString("F1", inv) : "",
        csharpPf.ToString("F1", inv),
        pfMatch ? "Yes" : "No",
        excelPv.HasValue ? excelPv.Value.ToString("F1", inv) : "",
        csharpPv.ToString("F1", inv),
        pvMatch ? "Yes" : "No",
        excelDes.HasValue ? excelDes.Value.ToString("F2", inv) : "",
        csharpDes.ToString("F2", inv),
        desMatch ? "Yes" : "No",
        excelD32.HasValue ? excelD32.Value.ToString("F2", inv) : "",
        csharpD32.ToString("F2", inv),
        excelF32.HasValue ? excelF32.Value.ToString("F2", inv) : "",
        csharpF32.ToString("F2", inv),
        excelD33.HasValue ? excelD33.Value.ToString("F2", inv) : "",
        csharpD33.ToString("F2", inv),
        excelF33.HasValue ? excelF33.Value.ToString("F2", inv) : "",
        csharpF33.ToString("F2", inv),
        allMatch ? "Yes" : "No"));
}

var outPath = Path.Combine(outDir, "Excel_vs_CSharp_Comparison.csv");
Directory.CreateDirectory(Path.GetDirectoryName(outPath)!);
File.WriteAllLines(outPath, csv, new UTF8Encoding(true));

var total = scenarios.Count;
var allMatchIndex = 24; // All_Match column
var matchCount = csv.Skip(1).Count(row =>
{
    var cols = row.Split(',');
    return cols.Length > allMatchIndex && cols[allMatchIndex].Trim() == "Yes";
});
Console.WriteLine($"Comparison written: {outPath}");
Console.WriteLine($"Scenarios: {total}. Excel vs C# match (All_Match=Yes): {matchCount}. No Excel data for: {total - excelByKey.Count}.");

static void RunSingleScenario(double flow, double pressure, double inlet, double dew)
{
    var outDir = Path.GetFullPath(Path.Combine(Environment.CurrentDirectory, "DryerSizingApp", "data"));
    if (!Directory.Exists(outDir))
        outDir = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory ?? ".", "..", "..", "..", "..", "DryerSizingApp", "data"));
    var excelPath = Path.Combine(outDir, "Heatless_Excel_values.csv");
    var key = $"{flow:F0}/{pressure:F0}/{inlet:F0}/{dew:F0}";
    string? excelLine = null;
    if (File.Exists(excelPath))
        excelLine = File.ReadAllLines(excelPath).Skip(1).FirstOrDefault(l => l.StartsWith(key + ",", StringComparison.Ordinal));
    double? exPf = null, exPv = null, exDesAct = null, exDesReq = null, exVel = null, exContactAct = null, exContactReq = null, exF63 = null, exD16 = null;
    var exModel = "N/A";
    if (excelLine != null)
    {
        var cols = excelLine.Split(',');
        exModel = cols.Length > 1 ? cols[1].Trim() : "N/A";
        if (cols.Length > 2 && double.TryParse(cols[2].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var v)) exPf = v;
        if (cols.Length > 3 && double.TryParse(cols[3].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out v)) exPv = v;
        if (cols.Length > 7 && double.TryParse(cols[7].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out v)) exDesAct = v;
        if (cols.Length > 8 && double.TryParse(cols[8].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out v)) exDesReq = v;
        if (cols.Length > 9 && double.TryParse(cols[9].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out v)) exVel = v;
        if (cols.Length > 10 && double.TryParse(cols[10].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out v)) exContactAct = v;
        if (cols.Length > 11 && double.TryParse(cols[11].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out v)) exContactReq = v;
        if (cols.Length > 12 && double.TryParse(cols[12].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out v)) exF63 = v;
        if (cols.Length > 13 && double.TryParse(cols[13].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out v)) exD16 = v;
    }
    var cs = HeatlessEngine.Calculate(flow, pressure, inlet, dew);
    var inv = CultureInfo.InvariantCulture;
    Console.WriteLine($"=== {flow:F0} m³/h, {pressure:F1} bar, {inlet:F0} °C, {dew:F0} °C dew point ===\n");
    Console.WriteLine("| Parameter | Excel | C# |");
    Console.WriteLine("|-----------|-------|-----|");
    Console.WriteLine($"| Model | {exModel} | {cs.PrimaryModel} |");
    Console.WriteLine($"| Required desiccant (kg) | {exDesReq?.ToString("F2", inv) ?? "N/A"} | {cs.DesiccantRequiredKg:F2} |");
    Console.WriteLine($"| Actual desiccant (kg) | {exDesAct?.ToString("F2", inv) ?? "N/A"} | {cs.DesiccantActualKg:F2} |");
    Console.WriteLine($"| Required contact time (s) | {exContactReq?.ToString("F2", inv) ?? "N/A"} | {cs.ContactRequiredSec:F2} |");
    Console.WriteLine($"| Actual contact time (s) | {exContactAct?.ToString("F2", inv) ?? "N/A"} | {cs.ContactActualSec:F2} |");
    Console.WriteLine("| Required velocity (m/s, max) | 0.30 | 0.30 |");
    Console.WriteLine($"| Actual velocity (m/s) | {exVel?.ToString("F3", inv) ?? "N/A"} | {cs.VelocityMps:F3} |");
    Console.WriteLine($"| Fixed purge (m³/h) | {exPf?.ToString("F1", inv) ?? "N/A"} | {cs.PurgeFixed:F1} |");
    Console.WriteLine($"| Variable purge (m³/h) | {exPv?.ToString("F1", inv) ?? "N/A"} | {cs.PurgeVariable:F1} |");
    Console.WriteLine($"| Fixed cycle time (min, D16) | {exD16?.ToString("F1", inv) ?? "N/A"} | {cs.D16:F1} |");
    Console.WriteLine($"| Variable cycle time (min, F63) | {exF63?.ToString("F1", inv) ?? "N/A"} | {cs.F63:F1} |");
    // Model selection: same inputs → one number (lookup key = N28/K41). If key >= 191 → 67, else 53. Print so you can compare to Excel.
    double csharpKey = cs.LookupKeyN28OverK41;
    double csharpK41 = csharpKey > 1e-9 ? cs.N28 / csharpKey : 0;
    Console.WriteLine();
    Console.WriteLine("--- Model selection (find-the-difference) ---");
    Console.WriteLine($"  C#  N28 = {cs.N28:G17}   K30 = {cs.K30:G17}   K41 = {csharpK41:G17}");
    Console.WriteLine($"  C#  Lookup key (N28/K41) = {csharpKey:G17}   → Model {cs.PrimaryModel}");
    Console.WriteLine($"  (Excel picks 67 when key >= 191; 53 when key < 191. Compare your Excel N28, K30, K41 and key to these.)");
    Console.WriteLine();
    var reportPath = Path.Combine(outDir, "OneScenario_Comparison.txt");
    Directory.CreateDirectory(Path.GetDirectoryName(reportPath)!);
    File.WriteAllText(reportPath,
        $"=== {flow:F0} m³/h, {pressure:F1} bar, {inlet:F0} °C, {dew:F0} °C dew point ===\n\n" +
        "| Parameter | Excel | C# |\n" +
        "|-----------|-------|-----|\n" +
        $"| Model | {exModel} | {cs.PrimaryModel} |\n" +
        $"| Required desiccant (kg) | {exDesReq?.ToString("F2", inv) ?? "N/A"} | {cs.DesiccantRequiredKg:F2} |\n" +
        $"| Actual desiccant (kg) | {exDesAct?.ToString("F2", inv) ?? "N/A"} | {cs.DesiccantActualKg:F2} |\n" +
        $"| Required contact time (s) | {exContactReq?.ToString("F2", inv) ?? "N/A"} | {cs.ContactRequiredSec:F2} |\n" +
        $"| Actual contact time (s) | {exContactAct?.ToString("F2", inv) ?? "N/A"} | {cs.ContactActualSec:F2} |\n" +
        "| Required velocity (m/s, max) | 0.30 | 0.30 |\n" +
        $"| Actual velocity (m/s) | {exVel?.ToString("F3", inv) ?? "N/A"} | {cs.VelocityMps:F3} |\n" +
        $"| Fixed purge (m³/h) | {exPf?.ToString("F1", inv) ?? "N/A"} | {cs.PurgeFixed:F1} |\n" +
        $"| Variable purge (m³/h) | {exPv?.ToString("F1", inv) ?? "N/A"} | {cs.PurgeVariable:F1} |\n" +
        $"| Fixed cycle time (min, D16) | {exD16?.ToString("F1", inv) ?? "N/A"} | {cs.D16:F1} |\n" +
        $"| Variable cycle time (min, F63) | {exF63?.ToString("F1", inv) ?? "N/A"} | {cs.F63:F1} |\n");
    Console.WriteLine($"\nSaved: {reportPath}");
}

static bool HasExcel(ExcelRow? r) => r != null;
static double? ParseD(string[] p, int i) => i < p.Length && double.TryParse(p[i].Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var v) ? v : null;

static void RunWorkbookEval()
{
    var wbPath = Path.Combine(Path.GetDirectoryName(typeof(Program).Assembly.Location) ?? ".", "..", "..", "..", "..", "Heatless sizing.xlsx");
    wbPath = Path.GetFullPath(wbPath);
    if (!File.Exists(wbPath))
    {
        // fall back to repo root
        wbPath = Path.GetFullPath(Path.Combine(Environment.CurrentDirectory, "Heatless sizing.xlsx"));
    }
    Console.WriteLine($"Workbook: {wbPath}");
    if (!File.Exists(wbPath))
    {
        Console.WriteLine("ERROR: workbook not found.");
        return;
    }

    var eval = ExcelEval.LoadWorkbook(wbPath);
    var formulas = eval.GetAllFormulas();
    Console.WriteLine($"Sheets loaded: {formulas.Select(f => f.sheet).Distinct(StringComparer.OrdinalIgnoreCase).Count()} (cells used), formulas: {formulas.Count}");

    var failures = new List<string>();
    int ok = 0;
    foreach (var (sheet, addr, formula) in formulas)
    {
        var v = eval.Eval(sheet, addr);
        if (v.IsError)
            failures.Add($"{sheet}!{addr}\t={formula}\t{v}");
        else
            ok++;
    }

    Console.WriteLine($"Evaluated OK: {ok}/{formulas.Count}. Failures: {failures.Count}.");
    if (failures.Count > 0)
    {
        var outDir = Path.GetFullPath(Path.Combine(Environment.CurrentDirectory, "DryerSizingApp", "data"));
        if (!Directory.Exists(outDir))
            outDir = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory ?? ".", "..", "..", "..", "..", "DryerSizingApp", "data"));
        Directory.CreateDirectory(outDir);
        var outPath = Path.Combine(outDir, "WorkbookEval_Failures.txt");
        File.WriteAllLines(outPath, failures.Take(5000), new UTF8Encoding(true));
        Console.WriteLine($"Wrote first failures to: {outPath}");
    }
}

static void ProveExcelVsCSharpMatch()
{
    var wbPath = Path.Combine(Path.GetDirectoryName(typeof(Program).Assembly.Location) ?? ".", "..", "..", "..", "..", "Heatless sizing.xlsx");
    wbPath = Path.GetFullPath(wbPath);
    if (!File.Exists(wbPath))
        wbPath = Path.GetFullPath(Path.Combine(Environment.CurrentDirectory, "Heatless sizing.xlsx"));

    Console.WriteLine($"Workbook: {wbPath}");
    if (!File.Exists(wbPath))
    {
        Console.WriteLine("ERROR: workbook not found.");
        return;
    }

    var eval = ExcelEval.LoadWorkbook(wbPath);

    var flows = new[] { 150.0, 300.0, 500.0, 700.0, 1000.0, 1500.0, 2000.0, 2500.0, 3000.0 };
    var pressures = new[] { 7.0, 7.5, 8.0, 8.5, 9.0, 9.5, 10.0, 10.5 };
    var inlets = new[] { 20.0, 25.0, 30.0, 35.0, 40.0, 45.0, 50.0 };
    var dews = new[] { -25.0, -40.0, -50.0, -60.0, -70.0 };

    var mismatches = new List<string> { "key,field,excel,csharp,delta" };

    int total = 0, valid = 0, ok = 0;
    foreach (var f in flows)
    foreach (var p in pressures)
    foreach (var tin in inlets)
    foreach (var dew in dews)
    {
        total++;
        var key = $"{f:F0}/{p.ToString(Math.Abs(p - Math.Round(p)) < 1e-9 ? "F0" : "F1", CultureInfo.InvariantCulture)}/{tin:F0}/{dew:F0}";

        // Drive the workbook like Excel COM does: write the actual input cells directly.
        eval.SetNumber("input", "D8", f);
        eval.SetNumber("input", "D11", p);
        eval.SetNumber("input", "D12", tin);
        eval.SetNumber("input", "D15", Math.Abs(dew));

        eval.SetNumber("Input Page", "D8", f);
        eval.SetNumber("Input Page", "D11", p);
        eval.SetNumber("Input Page", "D12", tin);
        eval.SetNumber("Input Page", "D15", Math.Abs(dew));

        // Do NOT touch `start` sheet here. Excel COM comparison only sets `input` + `Input Page` cells
        // and relies on the workbook's saved settings (mode, controller type, etc.).

        var exModelN = eval.Eval("input", "Q28").AsNumber();
        var exModel = exModelN > 0 ? $"HDD-{(int)Math.Round(exModelN)}" : "N/A";
        var exPf = eval.Eval("input", "F65").AsNumber();
        var exF23 = TryEvalAny(eval, new[] { ("Angebot K-MT & KEN", "F23"), ("offer K-MT & KEN", "F23") }).AsNumber();
        var exF49 = eval.Eval("input", "F49").AsNumber();
        var exF37 = eval.Eval("input", "F37").AsNumber();
        var exF50 = eval.Eval("input", "F50").AsNumber();
        var exF52 = eval.Eval("input", "F52").AsNumber();
        var exF53 = eval.Eval("input", "F53").AsNumber();
        var exF63 = eval.Eval("input", "F63").AsNumber();
        var exD16 = eval.Eval("input", "D16").AsNumber();

        // Excel workbook returns blanks/zeros for out-of-range scenarios. Those are not meaningful comparisons.
        // Only validate scenarios where Excel produced a real sizing result.
        if (exModelN <= 0 || exF49 <= 0 || exF37 <= 0 || exF50 <= 0 || exF52 <= 0 || exF53 <= 0)
            continue;
        valid++;

        var cs = HeatlessEngine.Calculate(f, p, tin, dew);

        bool allOk = true;
        allOk &= Eq(key, "Model", exModel, cs.PrimaryModel, mismatches);
        allOk &= EqNum(key, "PurgeFixed(F65)", exPf, cs.PurgeFixed, mismatches, 1e-6);
        allOk &= EqNum(key, "PurgeVariable(F23)", exF23, cs.PurgeVariable, mismatches, 1e-6);
        allOk &= EqNum(key, "DesiccantActual(F49)", exF49, cs.DesiccantActualKg, mismatches, 1e-6);
        allOk &= EqNum(key, "DesiccantRequired(F37)", exF37, cs.DesiccantRequiredKg, mismatches, 1e-6);
        allOk &= EqNum(key, "Velocity(F50)", exF50, cs.VelocityMps, mismatches, 1e-6);
        allOk &= EqNum(key, "ContactActual(F52)", exF52, cs.ContactActualSec, mismatches, 1e-6);
        allOk &= EqNum(key, "ContactRequired(F53)", exF53, cs.ContactRequiredSec, mismatches, 1e-6);
        allOk &= EqNum(key, "F63", exF63, cs.F63, mismatches, 1e-6);
        allOk &= EqNum(key, "D16", exD16, cs.D16, mismatches, 1e-6);

        if (allOk) ok++;
    }

    Console.WriteLine($"Excel-formulas vs C# engine match (valid Excel results only): {ok}/{valid} scenarios.");
    if (ok == valid && mismatches.Count == 1)
    {
        Console.WriteLine("PASS: 100% match across all scenarios for the compared output cells.");
        return;
    }

    var outDir = Path.GetFullPath(Path.Combine(Environment.CurrentDirectory, "DryerSizingApp", "data"));
    if (!Directory.Exists(outDir))
        outDir = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory ?? ".", "..", "..", "..", "..", "DryerSizingApp", "data"));
    Directory.CreateDirectory(outDir);
    var outPath = Path.Combine(outDir, "ExcelFormulas_vs_CSharp_Mismatches.csv");
    if (mismatches.Count > 1)
    {
        File.WriteAllLines(outPath, mismatches, new UTF8Encoding(true));
        Console.WriteLine($"FAIL: mismatches written to: {outPath}");
    }
    else
    {
        Console.WriteLine("FAIL: proof harness detected non-100% match, but no mismatches were recorded.");
    }
}

static ExcelEval.XValue TryEvalAny(ExcelEval eval, (string sheet, string addr)[] options)
{
    foreach (var (sheet, addr) in options)
    {
        var v = eval.Eval(sheet, addr);
        if (!v.IsError) return v;
    }
    return ExcelEval.XValue.Num(0);
}

static bool Eq(string key, string field, string excel, string csharp, List<string> outRows)
{
    if (string.Equals(excel, csharp, StringComparison.OrdinalIgnoreCase)) return true;
    outRows.Add($"{key},{field},{excel},{csharp},");
    return false;
}

static bool EqNum(string key, string field, double excel, double csharp, List<string> outRows, double tol)
{
    var d = excel - csharp;
    if (double.IsNaN(excel) && double.IsNaN(csharp)) return true;
    if (Math.Abs(d) <= tol) return true;
    outRows.Add($"{key},{field},{excel.ToString("G17", CultureInfo.InvariantCulture)},{csharp.ToString("G17", CultureInfo.InvariantCulture)},{d.ToString("G17", CultureInfo.InvariantCulture)}");
    return false;
}

static void DebugExcelScenario(double flow, double pressure, double inlet, double dew)
{
    var wbPath = Path.GetFullPath(Path.Combine(Environment.CurrentDirectory, "Heatless sizing.xlsx"));
    Console.WriteLine($"Workbook: {wbPath}");
    var eval = ExcelEval.LoadWorkbook(wbPath);

    eval.SetNumber("input", "D8", flow);
    eval.SetNumber("input", "D11", pressure);
    eval.SetNumber("input", "D12", inlet);
    eval.SetNumber("input", "D15", Math.Abs(dew));

    eval.SetNumber("Input Page", "D8", flow);
    eval.SetNumber("Input Page", "D11", pressure);
    eval.SetNumber("Input Page", "D12", inlet);
    eval.SetNumber("Input Page", "D15", Math.Abs(dew));

    // Don't override `start` sheet; mimic Excel COM behavior.

    void P(string sheet, string addr) => Console.WriteLine($"{sheet}!{addr} = {eval.Eval(sheet, addr)}");

    Console.WriteLine($"Scenario: {flow}/{pressure}/{inlet}/{dew}");
    P("input", "D8");
    P("input", "D11");
    P("input", "D12");
    P("input", "D15");
    P("input", "F8");
    P("input", "F10");
    P("input", "F11");
    P("input", "F12");
    P("input", "F13");
    P("input", "G23");
    P("input", "G24");
    P("input", "K14");
    P("input", "K15");
    P("input", "K17");
    P("input", "K18");
    P("input", "K20");
    P("input", "K21");
    P("input", "D14");
    P("input", "F14");
    P("input", "K12");
    P("input", "N28");
    P("input", "K41");
    P("input", "Q28");
    P("input", "P28");
    P("input", "G42");
    P("input", "H43");
    P("input", "G43");
    P("input", "F45");
    P("input", "F47");
    P("input", "F46");
    P("input", "F49");
    P("input", "F37");
    P("input", "F50");
    P("input", "F52");
    P("input", "F53");
    P("input", "F65");
    P("input", "F63");
    P("input", "D16");
    P("input", "F60");
    P("input", "D64");
    P("input", "F64");
    P("start", "G22");
    P("start", "G28");
    P("start", "C49");
    P("start", "C50");
    P("start", "C52");
    P("start", "C54");
    P("start", "C55");
    P("start", "C56");
    P("start", "F54");
    P("start", "G54");
    P("start", "G24");
    P("start", "K54");
    P("start", "L54");
    P("start", "N54");
    P("start", "G32");
    P("datasheet kalt", "F10");
    P("datasheet kalt", "I27");
    P("datasheet kalt", "I26");
    P("datasheet kalt", "I25");
    P("datasheet kalt", "I22");
    P("datasheet kalt", "I21");
    P("datasheet kalt", "I23");
    P("datasheet kalt", "I24");
    P("datasheet kalt", "D10");
    P("factor kalt", "AG66");
    P("factor kalt", "AG60");
    P("factor kalt", "AG61");
    P("factor kalt", "AG62");
    P("factor kalt", "AG63");
    P("factor kalt", "AG64");
    P("factor kalt", "AG54");
    P("factor kalt", "AG56");
    P("Preise", "B31");
    P("start", "H6");
    P("start", "G12");
    P("start", "G15");
    P("input kalt", "F14");
    P("input kalt", "F12");
    P("input kalt", "F9");
    P("input kalt", "F7");
    P("input kalt", "F21");
    P("factor kalt", "F28");
    P("Preise", "A30");
    P("Preise", "B27");
    P("Input Page", "D8");
    P("Input Page", "D11");
    P("Input Page", "D12");
    P("Input Page", "D15");
    P("Angebot K-MT & KEN", "D23");
    P("Angebot K-MT & KEN", "F23");
}

static void ListSnapshotResources()
{
    var asm = typeof(DryerSizingApp.HeatlessEngine).Assembly;
    var names = asm.GetManifestResourceNames().OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToList();
    Console.WriteLine($"DryerSizingApp embedded resources: {names.Count}");
    foreach (var n in names.Where(n => n.Contains("extracted", StringComparison.OrdinalIgnoreCase) ||
                                       n.Contains("Heatless_formulas", StringComparison.OrdinalIgnoreCase) ||
                                       n.Contains("values_", StringComparison.OrdinalIgnoreCase) ||
                                       n.Contains("formulas_", StringComparison.OrdinalIgnoreCase)))
    {
        Console.WriteLine(n);
    }
}

static void DumpFactorKaltAfAg()
{
    var wbPath = Path.GetFullPath(Path.Combine(Environment.CurrentDirectory, "Heatless sizing.xlsx"));
    if (!File.Exists(wbPath))
    {
        Console.WriteLine("Workbook not found next to current directory.");
        return;
    }
    using var wb = new ClosedXML.Excel.XLWorkbook(wbPath);
    var ws = wb.Worksheets.FirstOrDefault(s => string.Equals(s.Name, "factor kalt", StringComparison.OrdinalIgnoreCase));
    if (ws == null)
    {
        Console.WriteLine("Sheet 'factor kalt' not found.");
        return;
    }

    // Dump AF1:AG52 (key/value) as CSV lines.
    Console.WriteLine("key,value");
    for (int r = 1; r <= 52; r++)
    {
        var key = ws.Cell(r, ClosedXML.Excel.XLHelper.GetColumnNumberFromLetter("AF")).GetValue<string>().Trim();
        var val = ws.Cell(r, ClosedXML.Excel.XLHelper.GetColumnNumberFromLetter("AG")).GetValue<string>().Trim();
        if (string.IsNullOrWhiteSpace(key) && string.IsNullOrWhiteSpace(val)) continue;
        Console.WriteLine($"{key},{val}");
    }
}

record ExcelRow(string Model, double? PurgeFixed, double? PurgeVar, double? DesiccantActual, double? DesiccantRequired, double? Velocity, double? ContactActual, double? ContactRequired, double? CycleTimeFixed, double? CycleTimeVariable, double? F59, double? L108, double? K30, double? D32Full, double? F32FullVar, double? D33Half, double? F33HalfVar);
