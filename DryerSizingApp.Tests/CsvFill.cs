using System.Globalization;
using System.Linq;
using System.Text;
using DryerSizingApp;

namespace DryerSizingApp.Tests;

public static class CsvFill
{
    private static string[] ParseCsvLine(string line)
    {
        var list = new List<string>();
        var sb = new StringBuilder();
        bool inQuotes = false;
        for (int i = 0; i < line.Length; i++)
        {
            char ch = line[i];
            if (inQuotes)
            {
                if (ch == '"')
                {
                    if (i + 1 < line.Length && line[i + 1] == '"') { sb.Append('"'); i++; }
                    else inQuotes = false;
                }
                else sb.Append(ch);
            }
            else
            {
                if (ch == ',') { list.Add(sb.ToString()); sb.Clear(); }
                else if (ch == '"') inQuotes = true;
                else sb.Append(ch);
            }
        }
        list.Add(sb.ToString());
        return list.ToArray();
    }

    private static string ToCsvLine(string[] cells)
    {
        static string Esc(string s)
        {
            if (s.Contains('"') || s.Contains(',') || s.Contains('\n') || s.Contains('\r'))
                return "\"" + s.Replace("\"", "\"\"") + "\"";
            return s;
        }
        return string.Join(",", cells.Select(Esc));
    }

    private static double? ParseDouble(string s)
    {
        if (string.IsNullOrWhiteSpace(s)) return null;
        if (double.TryParse(s.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var v)) return v;
        if (double.TryParse(s.Trim().Replace(',', '.'), NumberStyles.Any, CultureInfo.InvariantCulture, out v)) return v;
        return null;
    }

    private static string F(double v, int decimals) => v.ToString($"F{decimals}", CultureInfo.InvariantCulture);

    private static string PctDiff(double excel, double actual, int decimals = 0)
    {
        if (!double.IsFinite(excel) || Math.Abs(excel) < 1e-12) return "";
        double pct = (actual - excel) / excel * 100.0;
        return pct.ToString($"F{decimals}", CultureInfo.InvariantCulture) + "%";
    }

    private static bool IsBlankRow(string[] row) => row.All(s => string.IsNullOrWhiteSpace(s));

    public static int Main(string[] args)
    {
        // Debug mode: compute a single case and print key intermediates.
        // Usage:
        //   dotnet run --project DryerSizingApp.Tests -- --one 1200 8 35 -40
        if (args.Length >= 5 && string.Equals(args[0], "--one", StringComparison.OrdinalIgnoreCase)
            && double.TryParse(args[1], out var fOne)
            && double.TryParse(args[2], out var pOne)
            && double.TryParse(args[3], out var tOne)
            && double.TryParse(args[4], out var dpOne))
        {
            var r = SizingEngine.Calculate(fOne, pOne, tOne, dpOne);
            if (r.InputSheet == null)
            {
                Console.WriteLine("Calculation failed / validation.");
                Console.WriteLine(r.ErrorMessage);
                return 2;
            }
            Console.WriteLine($"CASE f={fOne}, p={pOne}, t={tOne}, dew={dpOne}");
            Console.WriteLine($"Model={r.Model}, Success={r.Success}, ValidationOk={r.ValidationOk}, Error={r.ErrorMessage}");
            Console.WriteLine($"InputSheet: D10(p)={r.InputSheet.D10}, D11(inlet→Excel)={r.InputSheet.D11}, D12(inlet)={r.InputSheet.D12}, D14(dewMag)={r.InputSheet.D14}, I7={r.InputSheet.I7}");
            Console.WriteLine($"InputF30(C#)={r.InputF30}");
            Console.WriteLine($"OutletTempC(C#)={r.OutletTempC}");
            // Extra: compute F30 directly from the input-sheet chain used in Excel.
            var f30Chain = ExcelThermalChain.GetInputSheetF30(r.InputSheet);
            var f30FromExcelChain = ExcelThermalChain.GetF30FromExcel(r.InputSheet);
            Console.WriteLine($"F30 input-sheet chain={f30Chain}, F30 from Excel chain={f30FromExcelChain}");
            double f35Chain = ExcelThermalChain.GetInputSheetF35(r.InputSheet);
            Console.WriteLine($"F35(input chain, unrounded)={f35Chain}, F35(display/rounded)={r.InputSheet.F35}, F28={r.InputSheet.F28:F6}, F37(required desiccant)={r.RequiredDesiccantKg:F2} kg");
            return 0;
        }

        // Usage: dotnet run --project DryerSizingApp.Tests -- --sweep path\to\comparison.csv
        if (args.Length >= 2 && string.Equals(args[0], "--sweep", StringComparison.OrdinalIgnoreCase))
            return RunSweep(Path.GetFullPath(args[1]));

        // Usage: dotnet run --project DryerSizingApp.Tests -- --gen50 [optional_output.csv]
        // 50 cases: FAD 500–5000, 6–10 bar(a), inlet 20–40 °C, PDP −25/−40/−50/−60/−70 °C (Excel columns left blank).
        // Includes fixed-cycle kWh/h plus variable cycle: total/drying half-cycle [h] and F101/F102-style heater & motor kWh/h.
        if (args.Length >= 1 && string.Equals(args[0], "--gen50", StringComparison.OrdinalIgnoreCase))
        {
            string outPath = args.Length >= 2
                ? Path.GetFullPath(args[1])
                : Path.GetFullPath(Path.Combine("..", "DryerSizingApp", "data",
                    "Comparison_50cases_FAD500-5000_P6-10_Tin20-40_Dew-25to-70.csv"));
            return RunGenerate50ComparisonCsv(outPath);
        }

        // VEHDD only: Excel COM vs SizingEngine (does not use HeatlessCompare / heatless engines).
        // Usage:
        //   dotnet run --project DryerSizingApp.Tests -- --prove-vehdd
        //     → uses "VEHDD sizing simple 2011.xlsx" if found under cwd or repo parents
        //   dotnet run --project DryerSizingApp.Tests -- --prove-vehdd "path\to\book.xlsx" [scenarios.csv]
        //   dotnet run --project DryerSizingApp.Tests -- --prove-vehdd "path\to\scenarios.csv"
        //     → default workbook + that CSV (if first arg is an existing .csv)
        if (args.Length >= 1 && string.Equals(args[0], "--prove-vehdd", StringComparison.OrdinalIgnoreCase))
        {
            string wb;
            string? scenarioCsv = null;

            if (args.Length == 1)
            {
                wb = VehddExcelComProve.ResolveDefaultWorkbookPath() ?? "";
                if (string.IsNullOrWhiteSpace(wb) || !File.Exists(wb))
                {
                    Console.Error.WriteLine(
                        "VEHDD prove: pass the workbook path, or copy \"" + VehddExcelComProve.DefaultWorkbookFileName +
                        "\" into the repo / solution folder so it can be found automatically.");
                    return 1;
                }
            }
            else
            {
                string a1 = args[1].Trim('"');
                var full1 = Path.GetFullPath(a1);
                bool onlyCsv = args.Length == 2 &&
                    a1.EndsWith(".csv", StringComparison.OrdinalIgnoreCase) &&
                    File.Exists(full1);
                if (onlyCsv)
                {
                    var nearCsv = Path.GetDirectoryName(full1);
                    wb = VehddExcelComProve.ResolveDefaultWorkbookPath(nearCsv) ?? "";
                    scenarioCsv = full1;
                    if (string.IsNullOrWhiteSpace(wb) || !File.Exists(wb))
                    {
                        Console.Error.WriteLine(
                            "VEHDD prove: could not find \"" + VehddExcelComProve.DefaultWorkbookFileName +
                            "\"; pass the .xlsx path as the first argument.");
                        return 1;
                    }
                }
                else
                {
                    wb = full1;
                    if (args.Length >= 3)
                        scenarioCsv = Path.GetFullPath(args[2].Trim('"'));
                }
            }

            return VehddExcelComProve.Run(wb, scenarioCsv);
        }

        // Compare *_Excel vs *_CSharp columns (after --fill-excel-csv). Usage: ... -- --analyze-csv path\to\cases.csv
        if (args.Length >= 2 && string.Equals(args[0], "--analyze-csv", StringComparison.OrdinalIgnoreCase))
        {
            string path = Path.GetFullPath(args[1].Trim('"'));
            return RunAnalyzeComparisonCsv(path);
        }

        // Fill *_Excel columns from real Excel (COM) for a comparison CSV (e.g. --gen50 output).
        // Usage: dotnet run --project DryerSizingApp.Tests -- --fill-excel-csv path\to\cases.csv [workbook.xlsx]
        if (args.Length >= 2 && string.Equals(args[0], "--fill-excel-csv", StringComparison.OrdinalIgnoreCase))
        {
            string csvPath = Path.GetFullPath(args[1].Trim('"'));
            string wbPath;
            if (args.Length >= 3)
                wbPath = Path.GetFullPath(args[2].Trim('"'));
            else
            {
                var csvDir = Path.GetDirectoryName(csvPath);
                wbPath = VehddExcelComProve.ResolveDefaultWorkbookPath(csvDir) ?? "";
                if (string.IsNullOrWhiteSpace(wbPath))
                {
                    Console.Error.WriteLine(
                        "fill-excel-csv: pass workbook path, or place \"" + VehddExcelComProve.DefaultWorkbookFileName +
                        "\" in the repo (searched upward from the CSV folder and from the test assembly).");
                    return 1;
                }
            }

            return VehddExcelComProve.FillComparisonCsvFromExcel(csvPath, wbPath);
        }

        string filePath = args.Length > 0
            ? args[0]
            : Path.Combine("..", "DryerSizingApp", "data", "Case_By_case_comparison C#_vs_excel.csv");
        filePath = Path.GetFullPath(filePath);
        string? outputPath = args.Length > 1 ? Path.GetFullPath(args[1]) : null;
        if (!File.Exists(filePath))
        {
            Console.Error.WriteLine("CSV not found: " + filePath);
            return 1;
        }

        string[] lines;
        try
        {
            // Allow reading even if the CSV is open in Excel.
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var sr = new StreamReader(fs, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            var all = sr.ReadToEnd();
            lines = all.Replace("\r\n", "\n").Split('\n');
            if (lines.Length > 0 && lines[^1].Length == 0) lines = lines[..^1];
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Failed to read CSV: " + filePath);
            Console.Error.WriteLine(ex.GetType().Name + ": " + ex.Message);
            return 1;
        }
        if (lines.Length < 2)
        {
            Console.Error.WriteLine("CSV empty: " + filePath);
            return 1;
        }

        var header = ParseCsvLine(lines[0]);
        var col = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < header.Length; i++)
        {
            string key = header[i].Trim();
            // Some sheets have duplicate column names (e.g. "difference in %").
            // Keep the first occurrence so indexing stays aligned with the user's layout.
            if (!col.ContainsKey(key)) col[key] = i;
        }
        int Idx(string name) => col.TryGetValue(name, out var i) ? i : -1;

        int iFlow = Idx("flow"), iP = Idx("p_bar"), iTin = Idx("tin_C"), iDew = Idx("dew_C");
        if (iFlow < 0 || iP < 0 || iTin < 0 || iDew < 0)
        {
            Console.Error.WriteLine("Missing required input columns (flow,p_bar,tin_C,dew_C).");
            return 1;
        }

        int iModelExcel = Idx("Model_Excel");
        int iModelC = Idx("Model_C#");
        int iMatch = Idx("match (Y/N)");

        int iDesExcel = Idx("DesiccantPerVessel_kg_Excel");
        int iDesC = Idx("DesiccantPerVessel_kg_C#");
        int iDesDiff = iDesC >= 0 ? iDesC + 1 : -1;

        int iReqExcel = Idx("RequiredDesiccant_kg_Excel");
        int iReqC = Idx("RequiredDesiccant_kg_C#");
        int iReqDiff = iReqC >= 0 ? iReqC + 1 : -1;

        int iLoadExcel = Idx("LoadingFactor_%_Excel");
        int iLoadC = Idx("LoadingFactor_%_C#");
        int iLoadDiff = iLoadC >= 0 ? iLoadC + 1 : -1;

        int iReqContactExcel = Idx("required contact excel");
        int iReqContactC = Idx("required contact C#");
        int iReqContactDiff = iReqContactC >= 0 ? iReqContactC + 1 : -1;

        int iActContactExcel = Idx("Actual ContactTime_s_Excel");
        int iActContactC = Idx("Actual ContactTime_s_C#");
        int iActContactDiff = iActContactC >= 0 ? iActContactC + 1 : -1;

        int iWaterExcel = Idx("WaterLoad_kg_per_cycle_Excel");
        int iWaterC = Idx("WaterLoad_kg_per_Cycle_C#");
        int iWaterDiff = iWaterC >= 0 ? iWaterC + 1 : -1;

        int iHeatTimeExcel = Idx("HeatingTime_h_Excel");
        int iHeatTimeC = Idx("HeatingTime_h_C#");
        int iHeatTimeDiff = iHeatTimeC >= 0 ? iHeatTimeC + 1 : -1;

        int iVacExcel = Idx("VacuumPumpRunTime_h_Excel");
        int iVacC = Idx("VacuumPumpRunTime_h_C#");
        int iVacDiff = iVacC >= 0 ? iVacC + 1 : -1;

        int iRegenExcel = Idx("RegenPeriod_h_Excel");
        int iRegenC = Idx("RegenPeriod_h_C#");
        int iRegenDiff = iRegenC >= 0 ? iRegenC + 1 : -1;

        // Two average columns in Excel:
        // - time-based (zeitabhängig): fixed-cycle averages F87/F88
        // - dewpoint/load-dependent (taupunktabhängig): Angebot!F31/F32 = input!F101/F102 (variable averages)
        int iAvgHeatTimeExcel = Idx("AvgHeater_timeBased_Excel");
        int iAvgHeatTimeC = Idx("AvgHeater_timeBased_C#");
        int iAvgHeatTimeDiff = iAvgHeatTimeC >= 0 ? iAvgHeatTimeC + 1 : -1;

        int iAvgVacTimeExcel = Idx("AvgVacuum_timeBased_Excel");
        int iAvgVacTimeC = Idx("AvgVacuum_timeBased_C#");
        int iAvgVacTimeDiff = iAvgVacTimeC >= 0 ? iAvgVacTimeC + 1 : -1;

        int iAvgHeatDewExcel = Idx("AvgHeater_dewBased_Excel");
        int iAvgHeatDewC = Idx("AvgHeater_dewBased_C#");
        int iAvgHeatDewDiff = iAvgHeatDewC >= 0 ? iAvgHeatDewC + 1 : -1;

        int iAvgVacDewExcel = Idx("AvgVacuum_dewBased_Excel");
        int iAvgVacDewC = Idx("AvgVacuum_dewBased_C#");
        int iAvgVacDewDiff = iAvgVacDewC >= 0 ? iAvgVacDewC + 1 : -1;

        // Variable cycle (Excel input!F101/F102, taupunktabh.): same values as dewBased — alternate column names for comparison sheets
        int iAvgHeatVarExcel = Idx("AvgHeater_VarCycle_kWh_per_h_Excel");
        int iAvgHeatVarC = Idx("AvgHeater_VarCycle_kWh_per_h_CSharp");
        int iAvgHeatVarDiff = iAvgHeatVarC >= 0 ? iAvgHeatVarC + 1 : -1;
        int iAvgBlowVarExcel = Idx("AvgBlower_VarCycle_kWh_per_h_Excel");
        int iAvgBlowVarC = Idx("AvgBlower_VarCycle_kWh_per_h_CSharp");
        int iAvgBlowVarDiff = iAvgBlowVarC >= 0 ? iAvgBlowVarC + 1 : -1;

        int iTotVarExcel = Idx("TotalCycle_Var_h_Excel");
        int iTotVarC = Idx("TotalCycle_Var_h_CSharp");
        int iTotVarDiff = iTotVarC >= 0 ? iTotVarC + 1 : -1;
        int iDryVarExcel = Idx("DryingHalfCycle_Var_h_Excel");
        int iDryVarC = Idx("DryingHalfCycle_Var_h_CSharp");
        int iDryVarDiff = iDryVarC >= 0 ? iDryVarC + 1 : -1;

        int filled = 0;
        for (int li = 1; li < lines.Length; li++)
        {
            var row = ParseCsvLine(lines[li]);
            if (IsBlankRow(row)) continue;
            if (row.Length < header.Length) Array.Resize(ref row, header.Length);

            var flow = ParseDouble(row[iFlow]);
            var p = ParseDouble(row[iP]);
            var tin = ParseDouble(row[iTin]);
            var dew = ParseDouble(row[iDew]);
            if (flow == null || p == null || tin == null || dew == null) continue;

            var r = SizingEngine.Calculate(flow.Value, p.Value, tin.Value, dew.Value);

            // no debug output in normal runs

            if (iModelC >= 0) row[iModelC] = r.Model;
            bool hadModelExcel = iModelExcel >= 0 && !string.IsNullOrWhiteSpace(row[iModelExcel]);
            if (iModelExcel >= 0 && !hadModelExcel) row[iModelExcel] = r.Model; // predict Excel if blank
            if (iMatch >= 0 && iModelExcel >= 0)
            {
                if (!hadModelExcel) row[iMatch] = "P"; // predicted
                else
                {
                    static string Norm(string s) =>
                        string.IsNullOrEmpty(s)
                            ? ""
                            : new string(s.Where(c => !char.IsWhiteSpace(c)).ToArray());
                    row[iMatch] = string.Equals(Norm(row[iModelExcel]), Norm(r.Model), StringComparison.OrdinalIgnoreCase) ? "Y" : "N";
                }
            }

            if (iDesC >= 0) row[iDesC] = F(r.DesiccantKg, 1);
            if (iDesDiff >= 0 && iDesExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iDesExcel]);
                if (!hadExcel) row[iDesExcel] = F(r.DesiccantKg, 1);
                var ex = ParseDouble(row[iDesExcel]);
                row[iDesDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.DesiccantKg) : "";
            }

            if (iReqC >= 0) row[iReqC] = F(r.RequiredDesiccantKg, 1);
            if (iReqDiff >= 0 && iReqExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iReqExcel]);
                if (!hadExcel) row[iReqExcel] = F(r.RequiredDesiccantKg, 1);
                var ex = ParseDouble(row[iReqExcel]);
                row[iReqDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.RequiredDesiccantKg) : "";
            }

            // Loading factor (F35) as percent
            if (iLoadC >= 0) row[iLoadC] = F(r.LoadFactorPercent, 2);
            if (iLoadDiff >= 0 && iLoadExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iLoadExcel]);
                if (!hadExcel) row[iLoadExcel] = F(r.LoadFactorPercent, 2);
                var ex = ParseDouble(row[iLoadExcel]);
                row[iLoadDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.LoadFactorPercent) : "";
            }

            if (iReqContactC >= 0) row[iReqContactC] = F(r.ContactTimeRequiredSec, 2);
            if (iReqContactDiff >= 0 && iReqContactExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iReqContactExcel]);
                if (!hadExcel) row[iReqContactExcel] = F(r.ContactTimeRequiredSec, 2);
                var ex = ParseDouble(row[iReqContactExcel]);
                row[iReqContactDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.ContactTimeRequiredSec) : "";
            }

            if (iActContactC >= 0) row[iActContactC] = F(r.ContactTimeActualSec, 2);
            if (iActContactDiff >= 0 && iActContactExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iActContactExcel]);
                if (!hadExcel) row[iActContactExcel] = F(r.ContactTimeActualSec, 2);
                var ex = ParseDouble(row[iActContactExcel]);
                row[iActContactDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.ContactTimeActualSec) : "";
            }

            if (iWaterC >= 0) row[iWaterC] = F(r.WaterLoadKgPerCycle, 1);
            if (iWaterDiff >= 0 && iWaterExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iWaterExcel]);
                if (!hadExcel) row[iWaterExcel] = F(r.WaterLoadKgPerCycle, 1);
                var ex = ParseDouble(row[iWaterExcel]);
                row[iWaterDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.WaterLoadKgPerCycle) : "";
            }

            if (iHeatTimeC >= 0) row[iHeatTimeC] = F(r.F80, 2);
            if (iHeatTimeDiff >= 0 && iHeatTimeExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iHeatTimeExcel]);
                if (!hadExcel) row[iHeatTimeExcel] = F(r.F80, 2);
                var ex = ParseDouble(row[iHeatTimeExcel]);
                row[iHeatTimeDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.F80) : "";
            }

            if (iVacC >= 0) row[iVacC] = F(r.F82, 2);
            if (iVacDiff >= 0 && iVacExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iVacExcel]);
                if (!hadExcel) row[iVacExcel] = F(r.F82, 2);
                var ex = ParseDouble(row[iVacExcel]);
                row[iVacDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.F82) : "";
            }

            if (iRegenC >= 0) row[iRegenC] = F(r.F84, 2);
            if (iRegenDiff >= 0 && iRegenExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iRegenExcel]);
                if (!hadExcel) row[iRegenExcel] = F(r.F84, 2);
                var ex = ParseDouble(row[iRegenExcel]);
                row[iRegenDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.F84) : "";
            }

            // Time-based averages (fixed-cycle): use HeatingKwhFixed / BlowerKwhFixed
            if (iAvgHeatTimeC >= 0) row[iAvgHeatTimeC] = F(r.HeatingKwhFixed, 2);
            if (iAvgHeatTimeDiff >= 0 && iAvgHeatTimeExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iAvgHeatTimeExcel]);
                if (!hadExcel) row[iAvgHeatTimeExcel] = F(r.HeatingKwhFixed, 2);
                var ex = ParseDouble(row[iAvgHeatTimeExcel]);
                row[iAvgHeatTimeDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.HeatingKwhFixed) : "";
            }
            if (iAvgVacTimeC >= 0) row[iAvgVacTimeC] = F(r.BlowerKwhFixed, 2);
            if (iAvgVacTimeDiff >= 0 && iAvgVacTimeExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iAvgVacTimeExcel]);
                if (!hadExcel) row[iAvgVacTimeExcel] = F(r.BlowerKwhFixed, 2);
                var ex = ParseDouble(row[iAvgVacTimeExcel]);
                row[iAvgVacTimeDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.BlowerKwhFixed) : "";
            }

            // Dewpoint/load-dependent averages (Angebot!F31/F32): use HeatingVar / BlowerVar
            if (iAvgHeatDewC >= 0) row[iAvgHeatDewC] = F(r.HeatingVar, 2);
            if (iAvgHeatDewDiff >= 0 && iAvgHeatDewExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iAvgHeatDewExcel]);
                if (!hadExcel) row[iAvgHeatDewExcel] = F(r.HeatingVar, 2);
                var ex = ParseDouble(row[iAvgHeatDewExcel]);
                row[iAvgHeatDewDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.HeatingVar) : "";
            }
            if (iAvgVacDewC >= 0) row[iAvgVacDewC] = F(r.BlowerVar, 2);
            if (iAvgVacDewDiff >= 0 && iAvgVacDewExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iAvgVacDewExcel]);
                if (!hadExcel) row[iAvgVacDewExcel] = F(r.BlowerVar, 2);
                var ex = ParseDouble(row[iAvgVacDewExcel]);
                row[iAvgVacDewDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.BlowerVar) : "";
            }

            if (iAvgHeatVarC >= 0) row[iAvgHeatVarC] = F(r.HeatingVar, 2);
            if (iAvgHeatVarDiff >= 0 && iAvgHeatVarExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iAvgHeatVarExcel]);
                if (!hadExcel) row[iAvgHeatVarExcel] = F(r.HeatingVar, 2);
                var ex = ParseDouble(row[iAvgHeatVarExcel]);
                row[iAvgHeatVarDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.HeatingVar) : "";
            }
            if (iAvgBlowVarC >= 0) row[iAvgBlowVarC] = F(r.BlowerVar, 2);
            if (iAvgBlowVarDiff >= 0 && iAvgBlowVarExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iAvgBlowVarExcel]);
                if (!hadExcel) row[iAvgBlowVarExcel] = F(r.BlowerVar, 2);
                var ex = ParseDouble(row[iAvgBlowVarExcel]);
                row[iAvgBlowVarDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.BlowerVar) : "";
            }

            if (iTotVarC >= 0) row[iTotVarC] = F(r.TotalCycleVar, 2);
            if (iTotVarDiff >= 0 && iTotVarExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iTotVarExcel]);
                if (!hadExcel) row[iTotVarExcel] = F(r.TotalCycleVar, 2);
                var ex = ParseDouble(row[iTotVarExcel]);
                row[iTotVarDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.TotalCycleVar) : "";
            }
            if (iDryVarC >= 0) row[iDryVarC] = F(r.DryingVar, 2);
            if (iDryVarDiff >= 0 && iDryVarExcel >= 0)
            {
                bool hadExcel = !string.IsNullOrWhiteSpace(row[iDryVarExcel]);
                if (!hadExcel) row[iDryVarExcel] = F(r.DryingVar, 2);
                var ex = ParseDouble(row[iDryVarExcel]);
                row[iDryVarDiff] = (hadExcel && ex.HasValue) ? PctDiff(ex.Value, r.DryingVar) : "";
            }

            lines[li] = ToCsvLine(row);
            filled++;
        }

        string target = outputPath ?? filePath;
        try
        {
            File.WriteAllLines(target, lines);
            Console.WriteLine($"Updated {filled} row(s): {target}");
        }
        catch (IOException)
        {
            string alt = Path.Combine(
                Path.GetDirectoryName(filePath) ?? ".",
                Path.GetFileNameWithoutExtension(filePath) + "_filled" + Path.GetExtension(filePath)
            );
            File.WriteAllLines(alt, lines);
            Console.WriteLine($"Input was locked; wrote {filled} row(s) to: {alt}");
        }
        return 0;
    }

    /// <summary>
    /// Extends <c>Full_comparison_Excel_vs_App_reference.csv</c> with variable-cycle averages (Excel input!F101/F102, kWh/h).
    /// Excel side blank for manual paste. Cases: FAD 500–5000, 6–10 bar(a), inlet 20–40 °C, dew −25…−70 °C; seed 42.
    /// </summary>
    private static int RunGenerate50ComparisonCsv(string outputPath)
    {
        const string Header =
            "Input,flow,p_bar,tin_C,dew_C,Model_Excel,Model_CSharp,DesiccantPerVessel_kg_Excel,DesiccantPerVessel_kg_CSharp," +
            "RequiredDesiccant_kg_Excel,RequiredDesiccant_kg_CSharp,DryingPeriod_h_Excel,DryingPeriod_h_CSharp," +
            "ContactTime_s_Excel,ContactTime_s_CSharp,Velocity_m_per_s_Excel,Velocity_m_per_s_CSharp," +
            "FlowRef_Nm3_per_h_Excel,FlowRef_Nm3_per_h_CSharp,WaterLoad_kg_per_h_Excel,WaterLoad_kg_per_h_CSharp,," +
            "HalfCycle_h_Excel,HalfCycle_h_CSharp,,HeatingTime_h_Excel,HeatingTime_h_CSharp,," +
            "VacuumPumpRunTime_h_Excel,VacuumPumpRunTime_h_CSharp,,RegenPeriod_h_Excel,RegenPeriod_h_CSharp,," +
            "AvgHeater_kWh_per_h_Excel,AvgHeater_kWh_per_h_CSharp,,AvgBlower_kWh_per_h_Excel,AvgBlower_kWh_per_h_CSharp,," +
            "TotalCycle_Var_h_Excel,TotalCycle_Var_h_CSharp,,DryingHalfCycle_Var_h_Excel,DryingHalfCycle_Var_h_CSharp,," +
            "AvgHeater_VarCycle_kWh_per_h_Excel,AvgHeater_VarCycle_kWh_per_h_CSharp,,AvgBlower_VarCycle_kWh_per_h_Excel,AvgBlower_VarCycle_kWh_per_h_CSharp";

        static bool TryModelG43(string model, out double g43)
        {
            g43 = 0;
            var parts = model.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length < 2) return false;
            return double.TryParse(parts[^1], NumberStyles.Any, CultureInfo.InvariantCulture, out g43);
        }

        double[] flows = { 500, 1000, 1500, 2000, 2500, 3000, 3500, 4000, 4500, 5000 };
        double[] pressures = { 6, 7, 8, 9, 10 };
        double[] tins = { 20, 25, 30, 35, 40 };
        double[] dews = { -25, -40, -50, -60, -70 };

        var candidates = new List<(double f, double p, double tin, double dew)>();
        foreach (var f in flows)
        foreach (var p in pressures)
        foreach (var tin in tins)
        foreach (var dew in dews)
        {
            if (!ExcelInputSheet.IsValidDeltaT(tin, dew)) continue;
            candidates.Add((f, p, tin, dew));
        }

        var rnd = new Random(42);
        var shuffled = candidates.OrderBy(_ => rnd.Next()).ToList();

        var lines = new List<string> { Header };
        int written = 0;
        foreach (var (f, p, tin, dew) in shuffled)
        {
            if (written >= 50) break;
            var r = SizingEngine.Calculate(f, p, tin, dew);
            if (!r.Success || r.InputSheet == null) continue;

            double vel = 0;
            if (TryModelG43(r.Model, out var g43))
            {
                ExcelThermalChain.GetVelocityAndContactTime(
                    r.InputSheet.F26, g43, r.InputSheet.ActualDewpointC, r.InputSheet.I7,
                    out double f50, out _, out _, out _);
                vel = f50;
            }

            double waterKgPerH = r.DryingPeriodFixed > 1e-9
                ? r.WaterLoadKgPerCycle / r.DryingPeriodFixed
                : 0;

            string inputKey = $"{f.ToString("0", CultureInfo.InvariantCulture)}/{p.ToString("0", CultureInfo.InvariantCulture)}/{tin.ToString("0", CultureInfo.InvariantCulture)}/{dew.ToString("0", CultureInfo.InvariantCulture)}";

            string[] row =
            {
                inputKey,
                f.ToString(CultureInfo.InvariantCulture),
                p.ToString(CultureInfo.InvariantCulture),
                tin.ToString(CultureInfo.InvariantCulture),
                dew.ToString(CultureInfo.InvariantCulture),
                "", r.Model,
                "", F(r.DesiccantKg, 2),
                "", F(r.RequiredDesiccantKg, 1),
                "", F(r.DryingPeriodFixed, 2),
                "", F(r.ContactTimeActualSec, 4),
                "", F(vel, 4),
                "", F(r.FlowRefNm3h, 0),
                "", F(waterKgPerH, 2),
                "", // pct column
                "", F(r.DryingPeriodFixed, 2),
                "",
                "", F(r.F80, 2),
                "",
                "", F(r.F82, 2),
                "",
                "", F(r.F84, 2),
                "",
                "", F(r.HeatingKwhFixed, 2),
                "",
                "", F(r.BlowerKwhFixed, 2),
                "", "", F(r.TotalCycleVar, 2),
                "", "", F(r.DryingVar, 2),
                "", "", F(r.HeatingVar, 2),
                "", "", F(r.BlowerVar, 2)
            };

            lines.Add(ToCsvLine(row));
            written++;
        }

        if (written < 50)
        {
            Console.Error.WriteLine($"Only {written} valid cases (target 50). Expand grids or check validation.");
            if (written == 0) return 1;
        }

        var dir = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
        File.WriteAllLines(outputPath, lines, Encoding.UTF8);
        Console.WriteLine($"Wrote {written} rows to: {outputPath}");
        return 0;
    }

    /// <summary>Scan a comparison CSV: compare current C# engine vs Excel columns (no file write).</summary>
    private static int RunSweep(string filePath)
    {
        if (!File.Exists(filePath))
        {
            Console.Error.WriteLine("CSV not found: " + filePath);
            return 1;
        }

        string[] lines;
        try
        {
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var sr = new StreamReader(fs, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            var all = sr.ReadToEnd();
            lines = all.Replace("\r\n", "\n").Split('\n');
            if (lines.Length > 0 && lines[^1].Length == 0) lines = lines[..^1];
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Failed to read CSV: " + ex.Message);
            return 1;
        }

        if (lines.Length < 2)
        {
            Console.Error.WriteLine("CSV empty.");
            return 1;
        }

        var header = ParseCsvLine(lines[0]);
        var col = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < header.Length; i++)
        {
            string key = header[i].Trim();
            if (!col.ContainsKey(key)) col[key] = i;
        }
        int Idx(string name) => col.TryGetValue(name, out var i) ? i : -1;

        int iFlow = Idx("flow"), iP = Idx("p_bar"), iTin = Idx("tin_C"), iDew = Idx("dew_C");
        if (iFlow < 0 || iP < 0 || iTin < 0 || iDew < 0)
        {
            Console.Error.WriteLine("Sweep needs columns: flow, p_bar, tin_C, dew_C");
            return 1;
        }

        int iReqExcel = Idx("RequiredDesiccant_kg_Excel");
        int iLoadExcel = Idx("LoadingFactor_%_Excel");
        if (iLoadExcel < 0) iLoadExcel = Idx("LoadingFactor_%_CSharp"); // some sheets only have one LF column
        int iModelExcel = Idx("Model_Excel");
        if (iModelExcel < 0) iModelExcel = Idx("Model_CSharp");

        int n = 0, modelMiss = 0, failCalc = 0;
        double maxAbsReq = 0, maxAbsLoad = 0;
        var worstReq = new List<(double absPct, string line)>();

        for (int li = 1; li < lines.Length; li++)
        {
            var row = ParseCsvLine(lines[li]);
            if (IsBlankRow(row)) continue;
            if (row.Length < header.Length) Array.Resize(ref row, header.Length);

            var flow = ParseDouble(row[iFlow]);
            var p = ParseDouble(row[iP]);
            var tin = ParseDouble(row[iTin]);
            var dew = ParseDouble(row[iDew]);
            if (flow == null || p == null || tin == null || dew == null) continue;

            var r = SizingEngine.Calculate(flow.Value, p.Value, tin.Value, dew.Value);
            n++;
            if (!r.Success || r.InputSheet == null)
            {
                failCalc++;
                continue;
            }

            if (iModelExcel >= 0 && !string.IsNullOrWhiteSpace(row[iModelExcel]))
            {
                static string Norm(string s) =>
                    string.IsNullOrEmpty(s) ? "" : new string(s.Where(c => !char.IsWhiteSpace(c)).ToArray());
                if (!string.Equals(Norm(row[iModelExcel]), Norm(r.Model), StringComparison.OrdinalIgnoreCase))
                    modelMiss++;
            }

            if (iReqExcel >= 0)
            {
                var ex = ParseDouble(row[iReqExcel]);
                if (ex.HasValue && Math.Abs(ex.Value) > 1e-9)
                {
                    double pct = (r.RequiredDesiccantKg - ex.Value) / ex.Value * 100.0;
                    double a = Math.Abs(pct);
                    if (a > maxAbsReq) maxAbsReq = a;
                    worstReq.Add((a, $"{flow}/{p}/{tin}/{dew} req%={pct:F2} (Ex={ex:F1} C#={r.RequiredDesiccantKg:F1})"));
                }
            }

            if (iLoadExcel >= 0)
            {
                var ex = ParseDouble(row[iLoadExcel]);
                if (ex.HasValue && Math.Abs(ex.Value) > 1e-9)
                {
                    double pct = (r.LoadFactorPercent - ex.Value) / ex.Value * 100.0;
                    maxAbsLoad = Math.Max(maxAbsLoad, Math.Abs(pct));
                }
            }
        }

        worstReq.Sort((a, b) => b.absPct.CompareTo(a.absPct));
        Console.WriteLine($"Sweep: {filePath}");
        Console.WriteLine($"Rows calculated: {n}, calc failed: {failCalc}, model mismatches vs Model_Excel: {modelMiss}");
        Console.WriteLine($"Max |%| RequiredDesiccant: {maxAbsReq:F2}%");
        Console.WriteLine($"Max |%| LoadingFactor:      {maxAbsLoad:F2}%");
        Console.WriteLine("Worst 8 RequiredDesiccant rows:");
        foreach (var w in worstReq.Take(8))
            Console.WriteLine("  " + w.line);
        return 0;
    }

    /// <summary>
    /// Column-by-column stats: <c>*_Excel</c> vs <c>*_CSharp</c> (relative % diff vs C# as reference).
    /// See <c>DryerSizingApp/data/COMPARISON_CSV_COLUMN_MAP.md</c> for cell mapping.
    /// </summary>
    private static int RunAnalyzeComparisonCsv(string filePath)
    {
        if (!File.Exists(filePath))
        {
            Console.Error.WriteLine("CSV not found: " + filePath);
            return 1;
        }

        string[] lines;
        try
        {
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var sr = new StreamReader(fs, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            var all = sr.ReadToEnd();
            lines = all.Replace("\r\n", "\n").Split('\n');
            if (lines.Length > 0 && lines[^1].Length == 0) lines = lines[..^1];
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Failed to read CSV: " + ex.Message);
            return 1;
        }

        if (lines.Length < 2)
        {
            Console.Error.WriteLine("CSV empty.");
            return 1;
        }

        var header = ParseCsvLine(lines[0]);
        var col = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < header.Length; i++)
        {
            string key = header[i].Trim();
            if (!col.ContainsKey(key)) col[key] = i;
        }

        int Idx(string name) => col.TryGetValue(name, out var i) ? i : -1;

        static bool TryVehddG43(string? s, out double g43)
        {
            g43 = 0;
            if (string.IsNullOrWhiteSpace(s)) return false;
            var parts = s.Trim().Split(' ', StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length < 2) return false;
            return double.TryParse(parts[^1], NumberStyles.Any, CultureInfo.InvariantCulture, out g43);
        }

        var pairs = new List<(string name, int iEx, int iCs)>();
        foreach (var h in header)
        {
            var t = h.Trim();
            if (!t.EndsWith("_Excel", StringComparison.OrdinalIgnoreCase)) continue;
            var baseName = t[..^6];
            string csName = baseName + "_CSharp";
            int iEx = Idx(t);
            int iCs = Idx(csName);
            if (iEx < 0 || iCs < 0) continue;
            pairs.Add((baseName, iEx, iCs));
        }

        Console.WriteLine("analyze-csv: " + filePath);
        Console.WriteLine("Pairs found: " + pairs.Count);
        Console.WriteLine();

        var modelEx = Idx("Model_Excel");
        var modelCs = Idx("Model_CSharp");
        if (modelEx >= 0 && modelCs >= 0)
        {
            int ok = 0, n = 0, blank = 0;
            for (int li = 1; li < lines.Length; li++)
            {
                var row = ParseCsvLine(lines[li]);
                if (IsBlankRow(row)) continue;
                if (row.Length < header.Length) Array.Resize(ref row, header.Length);
                string se = row[modelEx].Trim(), sc = row[modelCs].Trim();
                if (string.IsNullOrEmpty(se) || string.IsNullOrEmpty(sc))
                {
                    blank++;
                    continue;
                }

                n++;
                if (TryVehddG43(se, out var ge) && TryVehddG43(sc, out var gc) && Math.Abs(ge - gc) < 0.51)
                    ok++;
                else if (string.Equals(se, sc, StringComparison.OrdinalIgnoreCase))
                    ok++;
            }

            Console.WriteLine($"Model (VEHDD n): rows both non-blank={n}, within 0.51 G43 or exact string={ok}, blank pair={blank}");
            Console.WriteLine();
        }

        foreach (var (name, iEx, iCs) in pairs.OrderBy(p => p.name, StringComparer.OrdinalIgnoreCase))
        {
            if (name.Equals("Model", StringComparison.OrdinalIgnoreCase)) continue;

            int n = 0;
            double sumPct = 0, maxPct = 0;
            int within1 = 0, within5 = 0;
            for (int li = 1; li < lines.Length; li++)
            {
                var row = ParseCsvLine(lines[li]);
                if (IsBlankRow(row)) continue;
                if (row.Length < header.Length) Array.Resize(ref row, header.Length);
                var ex = ParseDouble(row[iEx]);
                var cs = ParseDouble(row[iCs]);
                if (ex == null || cs == null) continue;
                n++;
                double denom = Math.Max(Math.Abs(cs.Value), 1e-9);
                double pct = Math.Abs(ex.Value - cs.Value) / denom * 100.0;
                sumPct += pct;
                if (pct > maxPct) maxPct = pct;
                if (pct <= 1.0001) within1++;
                if (pct <= 5.0001) within5++;
            }

            if (n == 0)
            {
                Console.WriteLine($"{name,-42} no numeric pairs");
                continue;
            }

            double mean = sumPct / n;
            Console.WriteLine(
                $"{name,-42} n={n,3} mean|rel%|={mean,7:F2} max={maxPct,7:F2}  <=1%:{within1,3}/{n}  <=5%:{within5,3}/{n}");
        }

        Console.WriteLine();
        Console.WriteLine("Note: Large gaps often mean Excel workbook vs C# formula drift (see EXCEL_VALUE_TRACE.md) or model step-up only in C#.");
        return 0;
    }
}

