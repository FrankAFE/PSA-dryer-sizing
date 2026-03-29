namespace DryerSizingApp;

/// <summary>
/// Standalone heated VEHDD sizing: psychrometrics, desiccant balance, vessel geometry, regeneration energy.
/// Uses only embedded CSV tables (catalog geometry, heater/blower specs, curves). No Excel workbook.
/// </summary>
public static class StandaloneVehddEngine
{
    const double PNominalBara = 8;
    const double TNominalC = 35;
    const double PressureCapForLoadBara = 8;
    const double MaxNominalFlowM3h = 2833 * 3.6;
    const double DesiccantDensityKgDm3 = 0.755;
    static readonly int[] ModelNumbers = { 130, 155, 180, 222, 333, 464, 583, 750, 917, 1056, 1167, 1361, 1556, 1708, 1978, 2217, 2389, 2833 };

    public sealed record Result(
        bool Success,
        string? ErrorMessage,
        double NominalFlowM3h,
        int? SelectedModel,
        double DryingPeriodH,
        double DryingPeriodVariableH,
        double DesiccantPerVesselKg,
        double RequiredDesiccantKg,
        double WaterLoadKgPerCycle,
        double LoadFactorPercent,
        double VelocityMps,
        double ContactTimeSec,
        double RequiredContactTimeSec,
        double HeaterKw,
        double MotorKw,
        double BlowerFlowM3h,
        double HeatingTimeH,
        double CoolingTimeH,
        double VacuumPumpRuntimeH,
        double RegenTotalH,
        double HeatingKwhPerH_Fixed,
        double BlowerKwhPerH_Fixed,
        double HeatingKwhPerH_Var,
        double BlowerKwhPerH_Var);

    public static Result Compute(double fadM3h, double pressureBara, double inletTempC, double dewpointC)
    {
        double pEff = Math.Min(pressureBara, PressureCapForLoadBara);
        double nominalFlow = ActualToNominalFlow(fadM3h, pressureBara, inletTempC);
        var lines = EmbeddedData.ReadAllLines("D15_by_dewpoint.csv");
        if (lines.Length == 0)
            return Fail("Missing drying-period table (D15_by_dewpoint.csv).");

        double d15 = LookupD15(dewpointC, lines);
        if (d15 <= 0)
            return Fail("No drying period for this dew point.");

        const double refTempC = 20;
        double l27 = (273.15 + inletTempC) / (273.15 + refTempC);
        double f26 = fadM3h * l27 / pressureBara;
        double f27 = f26 * d15;
        double wSat = SaturationWaterGPerM3(inletTempC);
        double waterLoad = f27 * wSat / 1000.0;
        double loadPct = GetLoadFactorPercent(pEff, inletTempC, dewpointC);
        double reqDesiccant = loadPct > 0 ? waterLoad / loadPct * 100.0 : 0;
        double reqContact = RequiredContactTimeSec(dewpointC);

        if (nominalFlow > MaxNominalFlowM3h)
            return Fail($"Flow above catalog limit ({MaxNominalFlowM3h:F0} m³/h nominal).");

        int? model = SelectModel(nominalFlow, reqDesiccant, reqContact, f26);
        if (!model.HasValue)
            return Fail("No catalog model meets flow, desiccant capacity, and contact time.");

        GetGeometry(model.Value, out double f45, out double f47, out double desiccantKg);
        double d15Var = reqDesiccant > 0 && desiccantKg > 0 ? d15 * (desiccantKg / reqDesiccant) : d15;

        double f46 = f45 * f45 * 0.785 / 1e6;
        double vMps = f46 > 0 ? f26 / 3600.0 / f46 : 0;
        double contactSec = vMps > 0 ? (f47 / 1000.0) / vMps : 0;

        ComputeRegen(model.Value, dewpointC, inletTempC, d15Var, waterLoad, loadPct, f45, f47, desiccantKg,
            out double f76, out double f77, out double f78, out double f80, out double f81, out double f82, out double f84,
            out double f87, out double f88);

        double f87Var = d15Var > 0 ? f76 * f80 / d15Var : 0;
        double f88Var = d15Var > 0 ? f77 * f82 / d15Var : 0;

        return new Result(
            true, null, nominalFlow, model, d15, d15Var, desiccantKg, reqDesiccant, waterLoad, loadPct,
            vMps, contactSec, reqContact, f76, f77, f78, f80, f81, f82, f84, f87, f88, f87Var, f88Var);
    }

    static Result Fail(string msg) => new Result(
        Success: false,
        ErrorMessage: msg,
        NominalFlowM3h: 0,
        SelectedModel: null,
        DryingPeriodH: 0,
        DryingPeriodVariableH: 0,
        DesiccantPerVesselKg: 0,
        RequiredDesiccantKg: 0,
        WaterLoadKgPerCycle: 0,
        LoadFactorPercent: 0,
        VelocityMps: 0,
        ContactTimeSec: 0,
        RequiredContactTimeSec: 0,
        HeaterKw: 0,
        MotorKw: 0,
        BlowerFlowM3h: 0,
        HeatingTimeH: 0,
        CoolingTimeH: 0,
        VacuumPumpRuntimeH: 0,
        RegenTotalH: 0,
        HeatingKwhPerH_Fixed: 0,
        BlowerKwhPerH_Fixed: 0,
        HeatingKwhPerH_Var: 0,
        BlowerKwhPerH_Var: 0);

    static double LookupD15(double dewpointC, string[] lines)
    {
        double best = double.MinValue;
        double d15 = 0;
        foreach (var line in lines)
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var p = line.Split(',');
            if (p.Length < 2) continue;
            if (!double.TryParse(p[0].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double dp)) continue;
            if (!double.TryParse(p[1].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double d)) continue;
            if (dp <= dewpointC && dp >= best) { best = dp; d15 = d; }
        }
        return d15;
    }

    static double ActualToNominalFlow(double actualM3h, double pressureBara, double inletTempC)
    {
        double ra = MoistAirDensityKgM3(pressureBara, inletTempC);
        double rn = MoistAirDensityKgM3(PNominalBara, TNominalC);
        return ra > 0 ? actualM3h * (rn / ra) : 0;
    }

    static double SatVapPressureBar(double tempC)
    {
        if (tempC < -50 || tempC > 60) return 0;
        double esHpa = 6.112 * Math.Exp(17.62 * tempC / (243.12 + tempC));
        return Math.Min(esHpa / 1000.0, 0.99);
    }

    static double SaturationWaterGPerM3(double tempC)
    {
        const double R = 8.314462618;
        const double Mv = 0.018015;
        double pPa = SatVapPressureBar(tempC) * 1e5;
        if (pPa <= 0) return 0;
        double tK = tempC + 273.15;
        return pPa * Mv / (R * tK) * 1000;
    }

    static double MoistAirDensityKgM3(double pressureBara, double tempC)
    {
        const double R = 8.314462618;
        const double Mair = 0.028965;
        const double Mv = 0.018015;
        double tK = tempC + 273.15;
        double pPa = pressureBara * 1e5;
        double pSat = SatVapPressureBar(tempC) * 1e5;
        double pDry = Math.Max(0, pPa - pSat);
        double rho = (pDry * Mair + pSat * Mv) / (R * tK);
        return rho > 0 ? rho : 1;
    }

    static double GetLoadFactorPercent(double pressureBara, double inletTempC, double dewPointC)
    {
        const double n14 = 2.2;
        double y285 = 0;
        foreach (var line in EmbeddedData.ReadAllLines("S274_AA283.csv"))
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var parts = line.Split(',');
            if (parts.Length < 7) continue;
            if (!double.TryParse(parts[0].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double k) || Math.Abs(k - 1) > 0.01) continue;
            if (double.TryParse(parts[6].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double c7) && c7 > 0) y285 = c7;
            break;
        }
        double x274 = Math.Exp(11.77 - 3881.0 / (230.0 + inletTempC));
        double den = 1.0133 - x274;
        double yUse = den > 0.001 ? x274 * 8.03526 * 100.0 / den : y285;
        double g33 = Math.Max(1e-6, Math.Abs(dewPointC));
        double l21 = yUse;
        double minP = Math.Max(1e-6, pressureBara);
        double f29 = l21 * n14 / minP;
        double f30 = inletTempC + f29;
        double o19 = Math.Exp(11.77 - 3881.0 / (230 + f30));
        double o21 = o19 * 8.03526 * 100 / (1.0133 - o19);
        if (o21 <= 0) return pressureBara <= 12.5 ? 19 : 14;
        double f33 = (l21 / o21) * 100;
        double p13 = RequiredContactTimeSec(dewPointC);
        if (p13 <= 0) return pressureBara <= 12.5 ? 19 : 14;
        double h34 = g33 < 40.1 ? 1.1 : (g33 < 55.1 ? 0.95 : 0.8);
        double b34Raw = Math.Pow(f33, -1.26) * f33 * 12.6;
        double b34 = (Math.Min(5.5, b34Raw)) * h34 * 6.4124098 / p13;
        double m36 = 3.2034 + (0.312203 * f33 * b34 / 5) + 1;
        double n36 = Math.Pow(f33, 0.62);
        double o36 = pressureBara > 12.5 ? n36 : m36;
        const double o37 = 7;
        double o35 = pressureBara > 12.5 ? 14 : 19;
        double o38 = Math.Max(o37, o36);
        return o36 > o35 ? o35 : o38;
    }

    static double RequiredContactTimeSec(double dewPointC)
    {
        var lines = EmbeddedData.ReadAllLines("required_contact_time_diagram.csv");
        double best = double.MinValue;
        double sec = 0;
        foreach (var line in lines)
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var p = line.Split(',');
            if (p.Length < 2) continue;
            if (!double.TryParse(p[0].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double dp)) continue;
            if (!double.TryParse(p[1].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double s)) continue;
            if (dp <= dewPointC && dp >= best) { best = dp; sec = s; }
        }
        if (sec > 0) return sec;
        const double p12 = 60;
        double g33 = Math.Max(1e-6, Math.Abs(dewPointC));
        if (dewPointC >= 0) return 0;
        double inner = Math.Pow(Math.Abs(dewPointC), Math.Abs(dewPointC) / p12);
        return inner > 0 ? Math.Sqrt(inner) * 75.0 / g33 : 0;
    }

    static void GetGeometry(int model, out double f45Mm, out double f47Mm, out double kg)
    {
        f45Mm = f47Mm = kg = 0;
        foreach (var line in EmbeddedData.ReadAllLines("geometry_by_model.csv"))
        {
            if (string.IsNullOrWhiteSpace(line) || line.StartsWith("model", StringComparison.OrdinalIgnoreCase)) continue;
            var p = line.Split(',');
            if (p.Length < 3) continue;
            if (!int.TryParse(p[0].Trim(), out int m) || m != model) continue;
            if (!double.TryParse(p[1].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out f45Mm)) continue;
            if (!double.TryParse(p[2].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out f47Mm)) continue;
            double volDm3 = Math.PI * f45Mm * f45Mm * f47Mm / 4_000_000.0;
            kg = volDm3 * DesiccantDensityKgDm3;
            return;
        }
    }

    static int? SelectModel(double nominalM3h, double reqDesiccantKg, double reqContactSec, double f26)
    {
        foreach (int model in ModelNumbers)
        {
            if (model * 3.6 < nominalM3h) continue;
            GetGeometry(model, out double f45, out double f47, out double dkg);
            if (dkg < reqDesiccantKg) continue;
            if (reqContactSec > 0 && f26 > 0 && f45 > 0 && f47 > 0)
            {
                double f46 = f45 * f45 * 0.785 / 1e6;
                double v = f26 / 3600.0 / f46;
                if (v > 0 && (f47 / 1000.0) / v < reqContactSec) continue;
            }
            return model;
        }
        return null;
    }

    static void ComputeRegen(int model, double dewC, double inletC, double d15, double waterKg, double loadPct,
        double f45, double f47, double f49, out double f76, out double f77, out double f78, out double f80, out double f81, out double f82, out double f84,
        out double f87, out double f88)
    {
        f76 = f77 = f78 = f80 = f81 = f82 = f84 = f87 = f88 = 0;
        double f58 = VLookup("R29_F58.csv", dewC, 1);
        if (f58 <= 0) return;
        double s50 = VLookup("R42_S49.csv", dewC, 1);
        if (s50 <= 0) return;
        double f59 = Math.Round(s50, 1);
        const double b60 = 20, b61 = 60;
        double l63 = (inletC - 10) < (b60 + 5) ? (inletC - 10) : (b60 + 5);
        double d60 = (f58 - l63) / (f58 - f59);
        if (d60 <= 0 || Math.Abs(d60 - 1) < 1e-9) return;
        double f60 = (f59 - l63) / Math.Log(d60);
        double d61 = (f58 - b60) / (b61 - b60);
        if (d61 <= 0 || Math.Abs(d61 - 1) < 1e-9) return;
        double f61 = (f58 - b61) / Math.Log(d61);
        GetHeaterMotorBlower(model, dewC, out f76, out f77, out f78);
        if (f78 <= 0) return;
        const double cp = 1.006, rhoN = 1.2928;
        double vn = f78 * (273.15 + 20) / (273.15 + inletC);
        double mGas = vn * rhoN;
        double qerf = (f58 - inletC) * mGas * cp / 3600.0;
        double reqRaw = dewC > 45 ? qerf / 1.2 : qerf;
        double minH = MinHeaterAtLeast(reqRaw);
        if (minH > 0)
        {
            double fac = dewC > 45 ? minH * 1.2 : minH;
            if (fac > f76) f76 = fac;
        }
        double w23 = 0, w24 = 1;
        double s107 = (((f45 + w23) * Math.PI * (f47 + 2 * 50) * w23 * 7.85 / 1e6)
            + ((f45 + w23 + w24) * (f45 + w23 + w24) * 0.785 / 1e6 * (w23 + w24) * 7.85 * 2)) * 1.025;
        double f63 = f49 * 0.25 * (65 - l63) + f49 * 0.25 * (f58 - 65);
        double v42 = VLookup("U26_V41.csv", loadPct, 1);
        if (v42 <= 0) return;
        double f64 = waterKg * v42 + waterKg * (65 - l63);
        double f65 = s107 * 0.11 * (f58 - 65) * 1.775 + s107 * 0.11 * (65 - l63) * 1.775;
        double f66 = f63 + f64 + f65;
        double b67 = Math.Round(f60 * 0.08, 0) - 1;
        double f67 = f66 * b67 / 100;
        double f68 = f66 + f67;
        if (f68 <= 0) return;
        double b66 = f64 / f68;
        double y29 = VLookup("X21_Y28.csv", inletC, 1);
        if (y29 <= 0) return;
        double aa285 = S274Aa285();
        if (aa285 <= 0) return;
        double b71 = Math.Abs(f60) < 1e-9 ? 1 : f60;
        double b72 = Math.Abs(f61) < 1e-9 ? 1 : f61;
        double f71 = b66 < 0.7 ? f64 / y29 + (f68 - f64) / (aa285 * b71) : f68 / y29;
        double f69 = s107 * 0.11 * (f58 - b61) * 1.775 + f49 * 0.25 * (f58 - b61);
        double f72 = f69 / (aa285 * b72);
        f80 = f71 / f78;
        f81 = (f72 / f78) * 0.85;
        f82 = f81 + f80;
        f84 = f82 + 0.25;
        if (d15 <= 0) return;
        f87 = f76 * f80 / d15;
        f88 = f77 * f82 / d15;
    }

    static double S274Aa285()
    {
        foreach (var line in EmbeddedData.ReadAllLines("S274_AA283.csv"))
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var p = line.Split(',');
            if (p.Length < 9) continue;
            if (!double.TryParse(p[0].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double k) || Math.Abs(k - 1) > 0.01) continue;
            if (double.TryParse(p[8].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double aa) && aa > 0) return aa;
        }
        return 0.309;
    }

    static double VLookup(string file, double key, int colIdx)
    {
        double best = double.MinValue;
        double res = 0;
        foreach (var line in EmbeddedData.ReadAllLines(file))
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var p = line.Split(',');
            if (p.Length <= colIdx) continue;
            if (!double.TryParse(p[0].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double k)) continue;
            if (k <= key && k >= best)
            {
                best = k;
                double.TryParse(p[colIdx].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out res);
            }
        }
        return res;
    }

    static void GetHeaterMotorBlower(int model, double dewC, out double f76, out double f77, out double f78)
    {
        f76 = 4; f77 = 3; f78 = 275;
        double best = double.MinValue;
        foreach (var line in EmbeddedData.ReadAllLines("S86_W105.csv"))
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var p = line.Split(',');
            if (p.Length < 5) continue;
            if (!double.TryParse(p[0].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double k)) continue;
            if (k <= model && k >= best)
            {
                best = k;
                double.TryParse(p[1].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out f76);
                double.TryParse(p[2].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out f77);
                double.TryParse(p[4].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out f78);
            }
        }
        if (dewC > 45) f76 *= 1.2;
    }

    static double MinHeaterAtLeast(double req)
    {
        if (req <= 0) return 0;
        double best = 0;
        foreach (var line in EmbeddedData.ReadAllLines("S86_W105.csv"))
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var p = line.Split(',');
            if (p.Length < 2) continue;
            if (!double.TryParse(p[1].Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double i76)) continue;
            if (i76 >= req && (best <= 0 || i76 < best)) best = i76;
        }
        return best;
    }
}
