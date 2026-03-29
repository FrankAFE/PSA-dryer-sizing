using System;
using System.IO;
using System.Collections.Generic;
using DryerSizingApp;

Console.WriteLine("+++ VEHDD CSV validation harness +++");
if (args.Length >= 4
    && double.TryParse(args[0], out var f)
    && double.TryParse(args[1], out var p)
    && double.TryParse(args[2], out var t)
    && double.TryParse(args[3], out var dp))
{
    var r = SizingEngine.Calculate(f, p, t, dp);
    if (r.InputSheet == null)
    {
        Console.WriteLine("No InputSheet (calculation failed / validation).");
        return;
    }
    Console.WriteLine($"CASE f={f}, p={p}, t={t}, dew={dp}");
    Console.WriteLine($"Model={r.Model}, Success={r.Success}, ValidationOk={r.ValidationOk}, Error={r.ErrorMessage}");
    Console.WriteLine($"InputSheet: D10(p)={r.InputSheet.D10}, D11(refTemp)={r.InputSheet.D11}, D12(inletTemp)={r.InputSheet.D12}, D14(dewMag)={r.InputSheet.D14}, I7={r.InputSheet.I7}");
    Console.WriteLine($"InputF30(C#)={r.InputF30}");
    Console.WriteLine($"OutletTempC(C#)={r.OutletTempC}");
    return;
}

GenerateComparisonCsv50Cases();
return;

static void GenerateComparisonCsv50Cases()
{
    var flows = new[] {500.0,1000.0,1500.0,2000.0,2500.0,3000.0,3500.0,4000.0,4500.0,5000.0,5500.0,6000.0};
    var pressures = new[] {7.0,8.0,9.0,10.0};
    var tins = new[] {20.0,30.0,40.0};
    var dews = new[] {-20.0,-30.0,-40.0,-55.0,-70.0};

    var lines = new List<string>
    {
        "FAD,pbar,Tin,PDP,ExcelModel,AppModel,F35,F37,RequiredDesiccantKg,ContactReq,ContactAct,FixedTotal,VarTotal,HeaterKw,MotorKw,OutletTempC"
    };

    int count = 0;
    foreach (var f in flows)
    {
        foreach (var p in pressures)
        {
            foreach (var t in tins)
            {
                foreach (var dp in dews)
                {
                    if (count >= 50) break;
                    if (!ExcelInputSheet.IsValidDeltaT(t, dp)) continue;
                    var r = SizingEngine.Calculate(f, p, t, dp);
                    if (r?.InputSheet == null) continue;
                    var m = ExcelModelSelection.GetG42AndG43(r.InputSheet.D8, r.InputSheet.D10, r.InputSheet.D11);
                    var f35 = ExcelThermalChain.GetInputSheetF35(r.InputSheet);
                    var f37 = ExcelThermalChain.GetInputSheetF37(r.InputSheet);
                    lines.Add($"{f},{p},{t},{dp},VEHDD{(int)m.G43},{r.Model},{f35:F4},{f37:F4},{r.RequiredDesiccantKg:F2},{r.ContactTimeRequiredSec:F3},{r.ContactTimeActualSec:F3},{r.TotalCycleFixed:F3},{r.TotalCycleVar:F3},{r.InstalledHeaterKw:F3},{r.InstalledMotorKw:F3},{r.OutletTempC:F2}");
                    count++;
                }
                if (count >= 50) break;
            }
            if (count >= 50) break;
        }
        if (count >= 50) break;
    }

    File.WriteAllLines(Path.Combine(Environment.CurrentDirectory, "Excel_vs_App_50cases.csv"), lines);
    Console.WriteLine($"Wrote {count} rows to Excel_vs_App_50cases.csv");
}