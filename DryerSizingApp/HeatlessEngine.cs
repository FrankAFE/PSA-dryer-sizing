using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace DryerSizingApp;

/// <summary>
/// Heatless dryer sizing (HDD only). Implements the input sheet chain (N28, F37, D16, F63, F60, model selection, purge)
/// and offer cycle times from start!G32, G53, G54, K54, L54, N54 and datasheet kalt!F10 (I27 chain).
/// All formulas used here are from WORKBOOK_ALL_FORMULAS.csv (see WORKBOOK_FORMULA_ANALYSIS.md).
/// Result includes fixed and variable cycle times (Offer D32/D33, F32/F33). See HEATLESS_ENGINE_SCOPE.md.
/// </summary>
public static class HeatlessEngine
{
    private const double I7 = 1.0;
    private const double R28 = 1.0;
    private const double D10 = 20.0;   // start!G14 reference temp °C
    private const double D13 = 100.0;  // start!G17 saturation %
    private const double F11 = 8.0;    // start!G30 pressure cap bar
    private const double L12 = 32.0;   // max loading time min

    /// <summary>input!I11:J17 — D12 (inlet temp °C) → D16 (loading time min). VLOOKUP(D12,I11:J17,2,TRUE). Exact from Heatless_Values.txt.</summary>
    private static readonly (double InletTemp, double LoadingMin)[] I11J17 = [
        (5.1, 5), (25.1, 5), (30.1, 5), (35.1, 5), (40.1, 4), (45.1, 3), (50.1, 3),
    ];

    /// <summary>Excel D16 = J18 = VLOOKUP(D12,I11:J17,2,TRUE).</summary>
    private static double GetD16(double d12)
    {
        double prev = I11J17[0].LoadingMin;
        foreach (var (t, min) in I11J17)
        {
            if (d12 < t) return prev;
            prev = min;
        }
        return prev;
    }

    // --- Excel input sheet: D14, F14, F30, F31, F32, F33, F34, F35, F37 (exact formulas) ---
    /// <summary>K14 = EXP(11.77-3881/(230+D12)).</summary>
    private static double GetK14(double d12) => Math.Exp(11.77 - 3881.0 / (230.0 + d12));
    /// <summary>D14 = K15 = K14*2165*D13/(D12+273.15).</summary>
    private static double GetD14(double d12) => GetK14(d12) * 2165.0 * D13 / (d12 + 273.15);
    /// <summary>Excel K17 = EXP(11.77-3881/(230+F12)).</summary>
    private static double GetK17(double f12) => Math.Exp(11.77 - 3881.0 / (230.0 + f12));
    /// <summary>Excel K18 = K17*2165*D13/(D12+273.15).</summary>
    private static double GetK18(double d12, double f12) => GetK17(f12) * 2165.0 * D13 / (d12 + 273.15);
    /// <summary>Excel K20 = EXP(11.77-3881/(230+G24)).</summary>
    private static double GetK20(double g24) => Math.Exp(11.77 - 3881.0 / (230.0 + g24));
    /// <summary>Excel K21 = K20*2165*D13/(G24+273.15).</summary>
    private static double GetK21(double g24) => GetK20(g24) * 2165.0 * D13 / (g24 + 273.15);

    /// <summary>Excel F14 = IF(G23=0, K18*F13/D13, K21).</summary>
    private static double GetF14(double d12, double f12, double f13, int g23, double g24)
    {
        return g23 == 0
            ? GetK18(d12, f12) * f13 / D13
            : GetK21(g24);
    }
    /// <summary>L10 = (273.15+D12)/(273.15+D10)/I7.</summary>
    private static double GetL10(double d12) => (273.15 + d12) / (273.15 + D10) / I7;
    /// <summary>F30 = MAXA(D8,F8)*L10 = D8*L10.</summary>
    private static double GetF30(double d8, double d12) => d8 * GetL10(d12);
    /// <summary>F31 = F30/D11 (use entered operating pressure, no cap).</summary>
    private static double GetF31(double f30, double d11) => f30 / d11;
    /// <summary>F32 = (F31*D16/60).</summary>
    private static double GetF32(double f31, double d16) => f31 * d16 / 60.0;
    /// <summary>F33 = (F32*MAXA(D14,F14))/1000.</summary>
    private static double GetF33(double f32, double d14, double f14) => f32 * Math.Max(d14, f14) / 1000.0;
    /// <summary>F34 = IF(((0.45+(D15-25)/900)*K41/I7)>0.45, 0.45, (0.45+(D15-25)/900)*K41/I7).</summary>
    private static double GetF34(double d15, double k41) => Math.Min(0.45, (0.45 + (d15 - 25.0) / 900.0) * k41 / I7);
    /// <summary>F35 = IF(D12+D15>=106, K10, F34). K10 not in heatless input; use F34.</summary>
    private static double GetF35(double d12, double d15, double f34)
    {
        if (d12 + d15 >= 106) return f34; // K10 would be lookup; use F34
        return f34;
    }
    /// <summary>F37 = ((F33/F35)*100).</summary>
    private static double GetF37(double f33, double f35) => f35 > 1e-9 ? (f33 / f35) * 100.0 : 100.0;

    /// <summary>Excel K12 = IF(G22=0,D16,(D16*F49/F37*D14/F14*D8/F8*F11/D11)). Exact.</summary>
    private static double GetK12(int g22, double d16, double f49, double f37, double d14, double f14, double d8, double f8, double d11)
    {
        if (g22 == 0) return d16;
        if (f37 < 1e-9 || f14 < 1e-9) return d16;
        return d16 * (f49 / f37) * (d14 / f14) * (d8 / f8) * (F11 / d11);
    }
    /// <summary>Excel F16 = IF(K12>L12,L12,K12).</summary>
    private static double GetF16(double k12) => Math.Min(L12, k12);
    /// <summary>Excel D63 = F16. F63 = IF(D63>32,32,D63).</summary>
    private static double GetF63(double f16) => Math.Min(32.0, f16);

    // --- start sheet (Excel formulas from WORKBOOK_ALL_FORMULAS.csv) ---
    /// <summary>start!G32 = IF(input!G23=0,input!L13,input!L15). input!L13=D13=100; L15=K21/K18*100.</summary>
    private static double GetStartG32(int g23, double k21, double k18)
    {
        if (g23 == 0) return D13; // L13 = D13
        if (k18 < 1e-9) return 100.0;
        return k21 / k18 * 100.0; // L15 = K21/K18*100
    }

    // --- datasheet kalt (Excel formulas: F10 = I27, I27 = MINA(I25,I26), I25/I26/I23/I24/I22/I21) ---
    /// <summary>datasheet kalt!D10 = 'input kalt'!F12. For heatless we use input!D16 as proxy (same loading time).</summary>
    private static double GetDatasheetKaltD10(double d16) => d16;
    /// <summary>datasheet kalt!I21 = I19+J19-1. When Preise!A112 is not 3 or 4, I19=1,J19=1 so I21=1.</summary>
    private static double GetI21(double preiseA112, double i18, double j18)
    {
        double i19 = preiseA112 >= 4 ? i18 : 1.0;  // I19 = IF(Preise!A112=4,I18,1)
        double j19 = preiseA112 >= 3 ? j18 : 1.0;  // J19 = IF(Preise!A112=3,J18,1)
        return i19 + j19 - 1.0;  // I21 = I19+J19-1
    }
    /// <summary>datasheet kalt!I22 = IF('input kalt'!F$14=0,"",D10*'factor kalt'!AG66)*I21. Interpreted as (D10*AG66)*I21 when F14<>0.</summary>
    private static double GetI22(double inputKaltF14, double d10, double ag66, double i21)
    {
        if (inputKaltF14 == 0) return 0.0;
        return d10 * ag66 * i21;
    }
    /// <summary>datasheet kalt!I23 = IF(D10>I22,D10,I22).</summary>
    private static double GetI23(double d10, double i22) => Math.Max(d10, i22);
    /// <summary>datasheet kalt!I24 = IF('input kalt'!F$14=0,"",I23).</summary>
    private static double GetI24(double inputKaltF14, double i23) => inputKaltF14 != 0 ? i23 : 0.0;
    /// <summary>datasheet kalt!I25 = IF(Preise!A112>2.5,I23,I24).</summary>
    private static double GetI25(double preiseA112, double i23, double i24) => preiseA112 > 2.5 ? i23 : i24;
    /// <summary>datasheet kalt!I26 = IF(Preise!A112>2.5,15,60).</summary>
    private static double GetI26(double preiseA112) => preiseA112 > 2.5 ? 15.0 : 60.0;
    /// <summary>datasheet kalt!I27 = MINA(I25,I26). This is datasheet kalt!F10 = start!K54 (variable half cycle min).</summary>
    private static double GetDatasheetKaltF10(double i25, double i26) => Math.Min(i25, i26);
    /// <summary>start!L54 = K54*100/G32. start!N54 = IF(L54>60,60,L54).</summary>
    private static double GetStartN54(double k54, double g32)
    {
        double l54 = g32 > 1e-9 ? k54 * 100.0 / g32 : 60.0;
        return l54 > 60 ? 60.0 : l54;
    }
    /// <summary>start!G54 = IF(G24=0,K54,L54). When G24=0 (no fridge upfront): G54 = K54. L54 = K54*100/G32 (then N54 caps at 60).</summary>
    private static double GetStartG54(int g24, double k54, double g32)
    {
        if (g24 == 0) return k54;  // K54 = datasheet kalt!F10
        double l54 = g32 > 1e-9 ? k54 * 100.0 / g32 : k54;
        return l54;
    }
    /// <summary>start!K53 = K54*2. start!G53 = IF(G24=0,K53,N53). So when G24=0: G53 = K53 = K54*2 (variable full cycle min).</summary>
    private static double GetStartG53(int g24, double k54, double n54) => g24 == 0 ? k54 * 2.0 : n54 * 2.0;

    /// <summary>HDD O2:R27. VLOOKUP(N28/K41,O2:R27,J43+1) → Q28 model size.</summary>
    private static readonly (double Key, int Size)[] O2R27_HDD = [
        // Exact Excel table from Heatless sizing AFE (input!O2:P25) extracted in extracted/Heatless_Values.txt
        (0, 2), (8.2, 4), (15.5, 7), (25.4, 10), (35.1, 15), (56.3, 20), (72, 26), (95, 39), (140, 53),
        (191, 67), (242, 106), (382, 150), (541, 181), (652, 236), (852, 292), (1054, 389), (1405, 472),
        (1700, 569), (2050, 667), (2400, 778), (2800, 889), (3200, 1028), (3800, 1167), (4200, 1167),
    ];

    // N3:O27 Größe -> V nominal (m³/h). Excel F62 = VLOOKUP(Q28,N3:O27,2,TRUE)/I7.
    // Exact rows from extracted/Heatless_Values.txt (includes duplicate 106 key; Excel returns the last matching row).
    private static readonly (int Grosse, double VNominal)[] N3O27 = [
        (2, 8.2),
        (4, 15.5),
        (7, 25.4),
        (10, 35.1),
        (15, 56.3),
        (20, 72),
        (26, 95),
        (39, 140),
        (53, 191),
        (67, 242),
        (106, 382),
        (106, 541),
        (150, 652),
        (181, 852),
        (236, 1054),
        (292, 1405),
        (389, 1700),
        (569, 2050),
        (667, 2400),
        (778, 2800),
        (1028, 3200),
        (1167, 3800),
        (10000, 4200),
    ];

    // K95:L107 D15 (dew point abs) -> L108 (regen %). Exact from extracted/Heatless_Values.txt (input sheet).
    private static readonly (double D15, double L)[] K95L107 = [
        (20, 13.5), (25, 13.75), (30, 14), (35, 14.25), (40, 14.5), (45, 15.35),
        (50, 16.2), (55, 17.05), (60, 17.9), (65, 18.75), (70, 19.6), (75, 20.45), (80, 21.3),
    ];

    // Excel input sheet model table P2:V25 (extracted/Heatless_Values.txt):
    // P = model, S = diameter (mm), U = area (mm²), V = bed height (mm).
    private static readonly (int Model, double DiameterMm, double AreaMm2, double BedHeightMm)[] ModelTable_P2V25 = [
        (2, 75, 5770, 200),
        (4, 75, 5770, 375),
        (7, 75, 5770, 625),
        (10, 75, 5770, 875),
        (15, 128, 9775, 875),
        (20, 128, 9775, 1100),
        (26, 128, 12861.44, 1200),
        (39, 154, 18617.06, 1190),
        (53, 203, 32349.065000000002, 1190),
        (67, 203, 32349.065000000002, 1350),
        (106, 305, 73024.625, 1190),
        (150, 305, 73024.625, 1350),
        (181, 305, 73024.625, 1450),
        (236, 387.4, 117811.82659999999, 1190),
        (292, 387.4, 117811.82659999999, 1450),
        (389, 489, 187709.98500000002, 1190),
        (472, 540, 228906, 1190),
        (569, 590, 273258.5, 1190),
        (667, 635, 316531.625, 1190),
        (778, 685.8, 369202.4874, 1190),
        (889, 736, 425231.36000000004, 1190),
        (1028, 787.4, 486699.02660000004, 1190),
        (1167, 836, 548633.36, 1190),
    ];

    /// <summary>Excel input!F39 Schüttdichte (kg/dm³). Workbook value 0.78.</summary>
    private const double F39_Schuttdichte = 0.78;

    /// <summary>Excel input!K51:L66 — D11 (pressure bar) → L column. VLOOKUP(D11,K51:L66,2,TRUE). Exact from Heatless_Values.txt.</summary>
    private static readonly (double PressureBar, double L)[] K51L66 = [
        (1, 0.36), (2, 0.33), (3, 0.29), (4, 0.25), (5, 0.22), (6, 0.2), (7, 0.19), (8, 0.185),
        (9, 0.165), (10, 0.155), (11, 0.15), (12, 0.142), (13, 0.133), (14, 0.13), (15, 0.128), (16, 0.125),
    ];

    /// <summary>Excel L67 = VLOOKUP(D11,K51:L66,2)*1.922/M19/I7; L68 = VLOOKUP(D11,K51:L66,2)*1.6545/I7. F51 = IF(M19=1,L67,L68). HDD → M19=1.</summary>
    private static double GetF51_MaxVelocityMps(double d11Bar, int m19 = 1)
    {
        double prev = K51L66[0].L;
        foreach (var (p, l) in K51L66)
        {
            if (d11Bar < p) return prev * (m19 == 1 ? 1.922 : 1.6545) / Math.Max(1, m19) / I7;
            prev = l;
        }
        return prev * (m19 == 1 ? 1.922 : 1.6545) / Math.Max(1, m19) / I7;
    }

    // No Excel, no .xlsx, no embedded workbook snapshot at runtime.

    public record Result(
        string Report,
        double FlowRefNm3h,
        string PrimaryModel,
        IReadOnlyList<string> AllModels,
        double PurgeFixed,
        double PurgeVariable,
        double LookupKeyN28OverK41,
        double DesiccantActualKg,
        double DesiccantRequiredKg,
        double VelocityMps,
        double ContactActualSec,
        double ContactRequiredSec,
        double F63,
        double D16,
        /// <summary>Offer variable half cycle (min). Angebot F33 = start!G54 when G22=2. From datasheet kalt!F10 = I27.</summary>
        double VariableCycleHalfMin,
        /// <summary>Offer variable full cycle (min). Angebot F32 = start!G53 when G22=2. K53 = K54*2.</summary>
        double VariableCycleFullMin,
        /// <summary>Offer fixed half cycle (min). Angebot D33 = start!F54 = datasheet kalt!D10 = input kalt!F12; we use D16.</summary>
        double FixedCycleHalfMin,
        /// <summary>Offer fixed full cycle (min). Angebot D32 = start!F53 = 2*D16.</summary>
        double FixedCycleFullMin,
        /// <summary>True when desiccant actual &lt; F37 or contact actual &lt; required or velocity &gt; max (Excel would show N/A). UI should show Report only, no dryer result.</summary>
        bool IsOutOfRange = false,
        /// <summary>input!N28 (for purge diagnostic comparison with Excel).</summary>
        double N28 = 0,
        /// <summary>input!K30 (for purge diagnostic comparison with Excel).</summary>
        double K30 = 0,
        /// <summary>input!L108 from VLOOKUP(D15,K95:L107,2)/I7 (for purge diagnostic comparison with Excel).</summary>
        double L108 = 0);

    private static string ModelName(int size) => $"HDD-{size}";

    /// <summary>Parse "HDD-106" -> 106; returns 0 if not HDD-N.</summary>
    private static int ParseModelSize(string model)
    {
        if (string.IsNullOrWhiteSpace(model)) return 0;
        var s = model.Trim();
        if (s.StartsWith("HDD-", StringComparison.OrdinalIgnoreCase) && s.Length > 4 &&
            int.TryParse(s.Substring(4), NumberStyles.Integer, CultureInfo.InvariantCulture, out var size))
            return size;
        return 0;
    }

    private static int VLookupQ28(double lookupKey)
    {
        int result = 2;
        foreach (var (key, size) in O2R27_HDD)
        {
            if (key <= lookupKey) result = size;
            else break;
        }
        return result;
    }

    private static double GetVNominal(int grosse)
    {
        // VLOOKUP approximate match: return VNominal for the last row with key <= grosse.
        double result = N3O27[0].VNominal;
        foreach (var (g, v) in N3O27)
        {
            if (g <= grosse) result = v;
            else break;
        }
        return result;
    }

    /// <summary>Excel L108 = VLOOKUP(D15,K95:L107,2,TRUE): return L for largest D15 &lt;= dew (approximate match).</summary>
    private static double GetL108(double dewpointC)
    {
        double d15 = Math.Abs(dewpointC);
        double prev = K95L107[0].L / 1.0;
        foreach (var (d, l) in K95L107)
        {
            if (d15 < d) return prev;  // largest D15 <= d15 → use previous row's L
            prev = l / 1.0;
        }
        return prev;
    }

    /// <summary>Excel F45/F46/F47/F49 for given model. Returns (F49 kg, F45 mm, F47 mm, F46 mm²).</summary>
    private static (double F49Kg, double F45, double F47, double F46Mm2) GetModelSpec(int model)
    {
        foreach (var (m, diam, areaMm2, bedHeight) in ModelTable_P2V25)
        {
            if (m == model)
            {
                // Excel: F45 = S28 + C45 (C45 is 0 in extracted sheet)
                double f45 = diam;
                // Excel: F47 = V28 + C47 (C47 is 0 in extracted sheet)
                double f47 = bedHeight;
                // Excel: F46 = IF(G43>115,(F45/2)^2*3.14,U28)
                double f46Mm2 = model > 115
                    ? (f45 / 2.0) * (f45 / 2.0) * 3.14
                    : areaMm2;
                // Excel: F49 = F46*F47*F39/1000000
                double f49Kg = f46Mm2 * f47 * F39_Schuttdichte / 1_000_000.0;
                return (f49Kg, f45, f47, f46Mm2);
            }
        }
        return (0, 0, 0, 0);
    }

    private static double K41(double dewpointC, double inletTempC)
    {
        double d15 = Math.Abs(dewpointC);
        if (d15 <= 0) d15 = 1;
        double k38 = Math.Sqrt(40 * 0.46);
        double k39 = Math.Sqrt(d15 * 0.46);
        double k40 = Math.Pow(k38 / k39, k39 / k38);
        double k42 = Math.Max(1.0, Math.Sqrt(d15 / 55));
        double k41 = Math.Min(1.0, k40) / k42;
        return k41 > 0 ? k41 : 1.0;
    }

    /// <summary>Excel input!K30 = L30. L30 = IF(L29>1.03,1.03,L29). L29 = ROUND(L28,2). L28 = L27^K28. K28 = (K27-L27)^0.48. K27 = 51.733061922/MAXA(D14,F14), L27 = 39.625629961/D14.</summary>
    private static double K30(double d14, double f14)
    {
        double k27 = 51.733061922 / Math.Max(d14, f14);
        double l27 = 39.625629961 / d14;
        if (l27 <= 0) return 1.03;
        double diff = k27 - l27;
        if (diff <= 0) return 1.03;
        double k28 = Math.Pow(diff, 0.48);
        double l28 = Math.Pow(l27, k28);
        // Excel ROUND rounds 0.5 up; C# default is banker's rounding. Use AwayFromZero to match Excel.
        double l29 = Math.Round(l28, 2, MidpointRounding.AwayFromZero);
        return l29 > 1.03 ? 1.03 : l29;
    }

    /// <param name="f63Override">When set, use this for variable purge (F33 = f63Override*0.82).</param>
    public static Result Calculate(double flowM3h, double pressureBara, double inletTempC, double dewpointC,
        double r28 = 1.0, int j43 = 1, double? f63Override = null)
    {
        // Pure C# implementation of the Excel workbook formulas (no Excel, no .xlsx, no snapshot).
        // Calculation only. No lookup. Results must match Excel by implementing the same formulas.
        double d12 = inletTempC;
        double d15 = Math.Abs(dewpointC);
        double d14 = GetD14(d12);
        // Workbook defaults (seen in Excel debug):
        // F12 = operating pressure, F13 = 100 (saturation), G23 = 0, G24 = 3
        double f12 = pressureBara;
        double f13 = 100.0;
        int g23 = 0;
        double g24 = 3.0;
        double f14 = GetF14(d12, f12, f13, g23, g24);
        double k30 = K30(d14, f14);
        double k41 = K41(dewpointC, inletTempC);
        double n28 = (flowM3h / r28 * 8 / pressureBara / k30) - 0.001;
        n28 = Math.Max(0, n28);

        double lookupKey = n28 / k41;
        int primaryGrosse = VLookupQ28(lookupKey);
        string primaryModel = ModelName(primaryGrosse);
        List<string> allModels = [primaryModel];

        double l108 = GetL108(dewpointC);
        double d16 = GetD16(d12);
        double f30 = GetF30(flowM3h, d12);
        double f31 = GetF31(f30, pressureBara);
        double f32 = GetF32(f31, d16);
        double f33_input = GetF33(f32, d14, f14);
        double f34 = GetF34(d15, k41);
        double f35 = GetF35(d12, d15, f34);
        double f37 = GetF37(f33_input, f35);

        // Excel F51 = IF(M19=1,L67,L68). L67 = VLOOKUP(D11,K51:L66,2)*1.922/M19/I7. HDD → M19=1.
        double maxVelocityF51 = GetF51_MaxVelocityMps(pressureBara, 1);
        const double MinContactTime = 5.0;

        // Step-up: try primary model and all larger models until one passes desiccant, contact time, and velocity.
        int[] allSizesInOrder = ModelTable_P2V25.Select(t => t.Model).ToArray();
        int[] modelSizes = allSizesInOrder.SkipWhile(s => s < primaryGrosse).ToArray();

        var sb = new System.Text.StringBuilder();
        sb.AppendLine("=============================");
        sb.AppendLine("ADSORPTION DRYER SIZING RESULT (PURGE REGENERATED)");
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

        double purgeFixed = 0;
        double purgeVariable = 0;
        double desiccantKg = 0;
        double velocity = 0;
        double contactTime = 0;
        double f63 = 0;
        double variableCycleHalf = 0;
        double variableCycleFull = 0;
        double fixedCycleHalf = 0;
        double fixedCycleFull = 0;

        // Excel F53: required contact time = IF(K40>1,K39*K40,K39/K40)
        double k39 = Math.Sqrt(Math.Abs(dewpointC) * 0.46);
        if (k39 <= 0) k39 = 1e-6;
        double k38 = Math.Sqrt(40 * 0.46);
        double k40 = Math.Pow(k38 / k39, k39 / k38);
        double contactRequiredSec = k40 > 1 ? k39 * k40 : k39 / k40;

        bool found = false;
        string selectedModelName = primaryModel;
        foreach (int modelSize in modelSizes)
        {
            string modelName = ModelName(modelSize);
            // Excel: F62 = VLOOKUP(Q28,N3:O27,2)/I7 (V nominal for model)
            double f62 = GetVNominal(modelSize);

            var (f49, f45mm, f47mm, f46Mm2) = GetModelSpec(modelSize);
            desiccantKg = f49;
            // Excel: K12 = IF(G22=0,D16, D16*F49/F37*...); F16 = min(K12,L12); F63 = min(32,F16). When f63Override set (from Excel), use it so purge matches.
            if (f63Override.HasValue && f63Override.Value > 0)
            {
                f63 = Math.Min(32.0, f63Override.Value);
            }
            else
            {
                double k12 = GetK12(2, d16, f49, f37, d14, f14, flowM3h, flowM3h, pressureBara);
                double f16 = GetF16(k12);
                f63 = GetF63(f16);
            }
            // Fixed purge in Excel: Angebot K-MT & KEN D23 = start!C52 = (C49-C50)*C54/(C55+C56) = input!F60.
            // input!F60 = IF(F58*F59/100<0.4,0.4,F58*F59/100) with F58=N28, F59=L108/K30.
            double f60 = Math.Max(0.4, n28 * (l108 / k30) / 100.0);
            purgeFixed = f60;

            // Excel offer variable purge (Angebot K-MT & KEN!F23): F23 = IF(start!G22=2, D23/F33*D33, "").
            // D23 = input!F60, D33 = start!F54 (fixed half cycle min), F33 = start!G54 (variable half cycle min).
            // So F23 = F60 * D33/F33 — use exact workbook formula after we have cycle times.
            double ag61 = (f49 > 1e-9) ? (f37 / f49) * 100.0 : 0.0; // start!H6
            double ag60 = modelSize < 10 ? 91.0 : 82.0; // IF(Preise!B31<10,91,82)
            double ag66 = ag61 > 1e-9 ? (ag60 / ag61) : 0.0;

            // Offer cycle times from Excel formulas (start!F53,F54,G53,G54; datasheet kalt!F10 = I27).
            double k18 = GetK18(d12, f12);
            double k21 = GetK21(g24);
            double g32_start = GetStartG32(g23, k21, k18);
            double d10_kalt = GetDatasheetKaltD10(d16);  // input kalt!F12 proxy = D16
            const double PreiseA112 = 3.0;  // workbook mode; >2.5 => I26=15, I25=I23
            const double InputKaltF14 = 1.0;  // taupunktabhängig
            double i18 = 1.0; double j18 = 1.0;  // factor kalt AC7/AC9 not implemented; use 1
            double i21 = GetI21(PreiseA112, i18, j18);
            double i22 = GetI22(InputKaltF14, d10_kalt, Math.Max(1.0, ag66), i21);
            double i23 = GetI23(d10_kalt, i22);
            double i24 = GetI24(InputKaltF14, i23);
            double i25 = GetI25(PreiseA112, i23, i24);
            double i26 = GetI26(PreiseA112);
            double k54 = GetDatasheetKaltF10(i25, i26);  // datasheet kalt!F10 = start!K54
            double n54 = GetStartN54(k54, g32_start);
            variableCycleHalf = GetStartG54((int)g24, k54, g32_start);   // start!G54 → Offer F33
            variableCycleFull = GetStartG53((int)g24, k54, n54);         // start!G53 → Offer F32
            fixedCycleHalf = d16;   // Offer D33 = start!F54 = datasheet kalt!D10; we use D16
            fixedCycleFull = d16 * 2.0;  // Offer D32 = start!F53 = 2*D16
            // Variable purge = F60 * D33/F33 (exact Excel F23)
            purgeVariable = f60 * fixedCycleHalf / Math.Max(variableCycleHalf, 0.01);
            // Excel F50 = F31/3600/F46*1000000 (F46 in mm²) → velocity m/s
            velocity = f31 / 3600.0 / (f46Mm2 / 1_000_000.0);
            contactTime = (f47mm / 1000.0) / velocity;  // Excel F52 = F47/F50/1000

            // Excel input! D49=IF(H49<0,K9,""), D50=IF(H50<0,K9,""), D52=IF(H52<0,K9,""). H49=1-F37/F49. When desiccant actual < required, or velocity > max, or contact actual < required, try next model.
            bool desiccantOK = f49 >= f37;
            bool contactOK = contactTime >= contactRequiredSec;
            bool velocityOK = velocity <= maxVelocityF51;
            if (!desiccantOK || !contactOK || !velocityOK)
                continue;

            found = true;
            selectedModelName = modelName;
            sb.AppendLine("SELECTED DRYER::");
            if (modelSizes.Length > 1)
                sb.AppendLine($"  --- {modelName} ---");
            sb.AppendLine("----------");
            sb.AppendLine($"Model: {modelName}");
            sb.AppendLine($"Required desiccant (F37): {f37:F1} kg");
            sb.AppendLine($"Desiccant (actual): {desiccantKg:F1} kg");
            sb.AppendLine($"Desiccant check: OK");
            sb.AppendLine($"Velocity (m/s): {velocity:F3} m/s");
            sb.AppendLine($"Velocity check: {(velocity <= maxVelocityF51 ? "OK" : "Check")}");
            sb.AppendLine($"Contact time (s): {contactTime:F1} s");
            sb.AppendLine($"Contact time check: {(contactTime >= MinContactTime ? "OK" : "Check")}");
            sb.AppendLine("----------");
            sb.AppendLine();
            sb.AppendLine("PURGE DATA::");
            sb.AppendLine("----------");
            sb.AppendLine($"Purge flow (fixed cycle): {purgeFixed:F1} m³/h");
            sb.AppendLine($"Purge flow (variable cycle): {purgeVariable:F1} m³/h");
            sb.AppendLine("----------");
            sb.AppendLine();
            sb.AppendLine("CYCLE TIMES (as per Excel offer):");
            sb.AppendLine("----------");
            sb.AppendLine($"Fixed cycle: full = {fixedCycleFull:F1} min, half = {fixedCycleHalf:F1} min");
            sb.AppendLine($"Variable cycle (taupunktabh.): full = {variableCycleFull:F1} min, half = {variableCycleHalf:F1} min");
            sb.AppendLine("----------");
            sb.AppendLine();
            break;
        }

        if (!found)
        {
            const string OutOfRangeMessage = "Sizing data out of standard range, please contact Airfilter Engineering.";
            return new Result(
                OutOfRangeMessage,
                0, primaryModel, allModels,
                0, 0, lookupKey, 0, 0, 0, 0, contactRequiredSec, 0, d16,
                0, 0, 0, 0,
                IsOutOfRange: true, N28: n28, K30: k30, L108: l108);
        }

        sb.AppendLine();
        sb.AppendLine("For a detailed technical and commercial proposal, please contact Airfilter Engineering.");
        sb.AppendLine();
        sb.AppendLine("=============================");
        sb.AppendLine($"Generated: {DateTime.Now:yyyy-MM-dd HH:mm:ss} | v1.0.0");

        return new Result(
            sb.ToString(),
            0,
            selectedModelName,
            allModels,
            purgeFixed,
            purgeVariable,
            lookupKey,
            desiccantKg,
            f37,  // DesiccantRequiredKg (F37)
            velocity,
            contactTime,
            contactRequiredSec,
            f63,
            d16,
            variableCycleHalf,
            variableCycleFull,
            fixedCycleHalf,
            fixedCycleFull,
            IsOutOfRange: false, N28: n28, K30: k30, L108: l108);
    }
}
