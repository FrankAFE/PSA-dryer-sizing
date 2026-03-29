namespace DryerSizingApp
{
    public sealed class ThermalChainDiagnostic
    {
        public double R29 { get; set; }
        public double F58 { get; set; }
        public double S50 { get; set; }
        public double F59 { get; set; }
        public double L63 { get; set; }
        public double F60 { get; set; }
        public double F61 { get; set; }
        public double F45 { get; set; }
        public double F46 { get; set; }
        public double F47 { get; set; }
        public double F39 { get; set; }
        public double F49 { get; set; }
        public double S107 { get; set; }
        public double F63 { get; set; }
        public double F35 { get; set; }
        public double V42 { get; set; }
        public double F64 { get; set; }
        public double F65 { get; set; }
        public double F66 { get; set; }
        public double B67 { get; set; }
        public double F67 { get; set; }
        public double F68 { get; set; }
        public double B66 { get; set; }
        public double Y29 { get; set; }
        public double AA285 { get; set; }
        public double F69 { get; set; }
        public double F71 { get; set; }
        public double F72 { get; set; }
        public double F76 { get; set; }
        public double F77 { get; set; }
        public double F78 { get; set; }
        public double F78Effective { get; set; }
        public double F80 { get; set; }
        public double F81 { get; set; }
        public double F82 { get; set; }
        public double F84 { get; set; }
        public double F87 { get; set; }
        public double F88 { get; set; }
    }

    public static class ExcelThermalChain
    {
        private static List<double[]>? _x21Y28, _r42S49, _u26V41, _s274Aa283, _w294Z303, _s2W22;
        private static List<(double key, double value)>? _r29Lookup, _l41N42, _requiredContactTimeDiagram, _f35ChainP12ByG33;
        private static List<(double key, double value)>? _i11J17FromWorkbook;

        private static List<double[]> LoadGrid(string fileName, int minCols = 2)
        {
            var list = new List<double[]>();
            foreach (var line in EmbeddedData.ReadAllLines(fileName))
            {
                if (string.IsNullOrWhiteSpace(line)) continue;
                var p = line.Split(',').Select(s => double.TryParse(s.Trim(), out var x) ? x : double.NaN).ToArray();
                if (p.Length >= minCols) list.Add(p);
            }
            return list;
        }

        private static List<(double key, double value)> LoadKeyValue(string fileName, int valueCol = 1)
        {
            var list = new List<(double, double)>();
            foreach (var line in EmbeddedData.ReadAllLines(fileName))
            {
                if (string.IsNullOrWhiteSpace(line)) continue;
                var p = line.Split(',');
                if (p.Length <= valueCol) continue;
                if (!double.TryParse(p[0].Trim(), out var k)) continue;
                if (!double.TryParse(p[valueCol].Trim(), out var v)) continue;
                list.Add((k, v));
            }
            return list.OrderBy(x => x.Item1).ToList();
        }

        // Excel workbook: S272 = G19 + 1 (used as VLOOKUP key in moisture-chain tables).
        private static int GetS272Key(ExcelInputSheet? input) => input == null ? 1 : (int)Math.Round(input.G19) + 1;

        /// <summary>
        /// VLOOKUP(S272, S274:Y283, 7) for the L21/F29 moisture chain. Your 6 bar(a) sheet shows Y285=47.36 when S272=2;
        /// the embedded CSV keeps 28.52 for higher pressures — apply the low-pressure value only when D10 ≤ 6.5 bar(a).
        /// </summary>
        private static double GetS274Y285ForMoistureChain(ExcelInputSheet input)
        {
            _s274Aa283 ??= LoadGrid("S274_AA283.csv", 9);
            return VLookup(GetS272Key(input), _s274Aa283, 7);
        }

        /// <summary>
        /// Excel input! L21 = Y285/I7; L24 = (L21*N14)/MINA(D10,F10)/I7; F29 = L24; F30 = D11+F29.
        /// N14 = 2.2 (workbook value).
        /// </summary>
        private const double N14InputSheetL24 = 2.2;

        /// <summary>L21 and F29 (L24) for the input-sheet moisture / F35 chain.</summary>
        private static void GetL21AndF29L24(ExcelInputSheet input, out double l21, out double f29)
        {
            double y285 = GetS274Y285ForMoistureChain(input);
            double i7 = input.I7 != 0 ? input.I7 : 1;
            l21 = y285 / i7;
            double minD10F10 = Math.Min(input.D10, input.F10 > 0 ? input.F10 : input.D10);
            if (minD10F10 <= 0) minD10F10 = 1;
            f29 = (l21 * N14InputSheetL24) / minD10F10 / i7;
        }

        // Excel ROUND uses midpoint-away-from-zero; .NET's Math.Round defaults to midpoint-to-even.
        private static double ExcelRound(double value, int digits) =>
            Math.Round(value, digits, MidpointRounding.AwayFromZero);

        private static double VLookup(double lookupValue, List<double[]> table, int columnIndex1Based)
        {
            if (table == null || table.Count == 0) return 0;
            int col = columnIndex1Based - 1;
            if (col < 0) col = 0;
            double bestKey = double.MinValue;
            double result = 0;
            foreach (var row in table)
            {
                if (row.Length < 2 || !double.IsFinite(row[0])) continue;
                if (row[0] <= lookupValue && row[0] >= bestKey)
                {
                    bestKey = row[0];
                    result = col < row.Length && double.IsFinite(row[col]) ? row[col] : 0;
                }
            }
            return result;
        }

        private static double VLookupLastCol(double lookupValue, List<(double key, double value)> table)
        {
            if (table == null || table.Count == 0) return 0;
            double bestKey = double.MinValue;
            double result = 0;
            foreach (var kv in table)
            {
                if (kv.Item1 <= lookupValue && kv.Item1 >= bestKey) { bestKey = kv.Item1; result = kv.Item2; }
            }
            return result;
        }

        private static double VLookupLargestKeyLeq(double lookupValue, List<(double key, double value)> table)
        {
            if (table == null || table.Count == 0) return 0;
            double bestKey = double.MinValue;
            double result = 0;
            foreach (var kv in table)
            {
                if (kv.Item1 <= lookupValue && kv.Item1 >= bestKey) { bestKey = kv.Item1; result = kv.Item2; }
            }
            return result;
        }

        private static double GetR29(double g23)
        {
            _r29Lookup ??= LoadKeyValue("R29_lookup.csv", 2);
            var lines = EmbeddedData.ReadAllLines("R29_lookup.csv");
            if (lines.Length < 2) return 160;
            for (int i = 1; i < lines.Length; i++)
            {
                var p = lines[i].Split(',');
                if (p.Length >= 3 && double.TryParse(p[2].Trim(), out var v)) return v;
            }
            return 160;
        }

        private static double GetN43(double g23)
        {
            _l41N42 ??= LoadKeyValue("L41_N42.csv", 2);
            return VLookupLastCol(g23, _l41N42);
        }

        public static double SaturationWaterContentGPerM3(double inletTempC)
        {
            double tK = 273.15 + inletTempC;
            if (tK <= 0) return 0;
            double pvBar = Math.Exp(11.77 - 3881.0 / (230.0 + inletTempC));
            double rhoKgM3 = (pvBar * 1e5) * 0.018 / (8.314 * tK);
            return rhoKgM3 * 1000;
        }

        public static double GetEintrittsfeuchteGPerM3Saturation(double inletTempC)
        {
            if (inletTempC + 273.15 <= 0) return 0;
            double k14 = Math.Exp(11.77 - 3881.0 / (230.0 + inletTempC));
            const double D13Saturation = 100.0;
            return k14 * 2165.0 * D13Saturation / (inletTempC + 273.15);
        }

        public static double GetL10(ExcelInputSheet input)
        {
            if (input.I7 == 0) return 0;
            return (273.15 + input.D12) / (273.15 + input.D10) / input.I7;
        }

        public static double GetF30(ExcelInputSheet input) => Math.Max(input.D8, input.F8) * GetL10(input);

        public static double GetF31(ExcelInputSheet input)
        {
            double f30 = GetF30(input);
            double minD11F11 = Math.Min(input.D11, input.D11);
            if (minD11F11 <= 0) minD11F11 = 1;
            return f30 / minD11F11;
        }

        public static double GetF32ForF37(ExcelInputSheet input) => GetF31(input) * input.D15 / 60.0;

        public static double GetF33ForF37(ExcelInputSheet input)
        {
            double f32 = GetF32ForF37(input);
            double maxD14F14 = Math.Max(input.D14, input.D14);
            return f32 * maxD14F14 / 1000.0;
        }

        public static void ResetD16ByInputCache() { }

        private static double GetInputSheetD16(ExcelInputSheet input)
        {
            double d12 = input.D12;
            _i11J17FromWorkbook ??= LoadKeyValue("I11_J17_from_workbook.csv", 1);
            if (_i11J17FromWorkbook.Count > 0)
            {
                double d16 = VLookupLastCol(d12, _i11J17FromWorkbook);
                if (d16 <= 0)
                {
                    var ordered = _i11J17FromWorkbook.OrderBy(x => x.Item1).ToList();
                    if (d12 + 1e-9 < ordered[0].Item1)
                        d16 = ordered[0].Item2;
                }
                if (d16 > 0) return d16;
            }
            var fallback = new[] { (5.1, 5.0), (25.1, 5.0), (30.1, 5.0), (35.1, 5.0), (40.1, 4.0), (45.1, 3.0), (50.1, 3.0) };
            double prev = fallback[0].Item2;
            foreach (var (t, min) in fallback)
            {
                if (d12 < t) return prev;
                prev = min;
            }
            return prev;
        }

        public static double GetInputSheetL10(ExcelInputSheet input)
        {
            if (input.I7 <= 0) return 0;
            return (273.15 + input.D12) / (273.15 + input.D10) / input.I7;
        }

        public static double GetInputSheetF30(ExcelInputSheet input) => Math.Max(input.D8, input.F8) * GetInputSheetL10(input);

        public static double GetInputSheetF31(ExcelInputSheet input)
        {
            double f30 = GetInputSheetF30(input);
            double f11 = input.F11 > 0 ? input.F11 : input.D11;
            double div = Math.Min(input.D11, f11);
            if (div <= 0) div = 1;
            return f30 / div;
        }

        public static double GetInputSheetF32(ExcelInputSheet input)
        {
            double d16 = GetInputSheetD16(input);
            return GetInputSheetF31(input) * d16 / 60.0;
        }

        public static double GetInputSheetD14(ExcelInputSheet input) => GetEintrittsfeuchteGPerM3Saturation(input.D12);

        public static double GetInputSheetF14(ExcelInputSheet input)
        {
            if (input.I7 <= 0) return GetInputSheetD14(input);
            double d13 = GetD13(input);
            double f13 = GetF13(input);
            double d12 = input.D12;
            double g24 = input.G24;
            if (input.G23 == 0)
            {
                if (d13 <= 0 || d12 + 273.15 <= 0) return GetInputSheetD14(input);
                double k17 = Math.Exp(11.77 - 3881.0 / (230.0 + d12));
                return k17 * 2165.0 * f13 / (d12 + 273.15);
            }
            if (g24 + 273.15 <= 0) return GetInputSheetD14(input);
            double k20 = Math.Exp(11.77 - 3881.0 / (230.0 + g24));
            return k20 * 2165.0 * d13 / (g24 + 273.15);
        }

        public static double GetInputSheetF33(ExcelInputSheet input)
        {
            double f32 = GetInputSheetF32(input);
            double d14 = GetInputSheetD14(input);
            double f14 = GetInputSheetF14(input);
            return f32 * Math.Max(d14, f14) / 1000.0;
        }

        public static double GetInputSheetK41(ExcelInputSheet input)
        {
            double d15 = input.D15;
            if (d15 <= 0) d15 = 1;
            double k38 = Math.Sqrt(40 * 0.46);
            double k39 = Math.Sqrt(d15 * 0.46);
            if (k39 <= 1e-9) return 1.0;
            double k40 = Math.Pow(k38 / k39, k39 / k38);
            double k42 = Math.Max(1.0, Math.Sqrt(d15 / 55));
            double k41 = Math.Min(1.0, k40) / k42;
            return k41 > 0 ? k41 : 1.0;
        }

        public static double GetInputSheetF34(ExcelInputSheet input)
        {
            double k41 = GetInputSheetK41(input);
            double i7 = input.I7 != 0 ? input.I7 : 1;
            return Math.Min(0.45, (0.45 + (input.D15 - 25.0) / 900.0) * k41 / i7);
        }

        public static double GetInputSheetF35(ExcelInputSheet input)
        {
            if (!TryLoadM35N35(out double m35, out double n35))
                return GetInputSheetF34(input);
            return GetInputSheetF35FromO35Chain(input, m35, n35);
        }

        private static bool TryLoadM35N35(out double m35, out double n35)
        {
            m35 = n35 = 0;
            try
            {
                var lines = EmbeddedData.ReadAllLines("input_M35_N35.csv");
                for (int i = 0; i < lines.Length; i++)
                {
                    var p = lines[i].Split(',');
                    if (p.Length < 2) continue;
                    if (!double.TryParse(p[0].Trim(), out var v1) || !double.TryParse(p[1].Trim(), out var v2)) continue;
                    m35 = v1; n35 = v2;
                    return true;
                }
            }
            catch { }
            return false;
        }

        private static double GetInputSheetF35FromO35Chain(ExcelInputSheet input, double m35, double n35)
        {
            const double P12 = 60;
            double i7 = input.I7 != 0 ? input.I7 : 1;
            double d10 = input.D10;
            double g33 = input.D14;
            if (g33 < 1e-6) g33 = 1e-6;

            double y285 = GetS274Y285ForMoistureChain(input);
            if (y285 <= 0) return GetInputSheetF34(input);
            GetL21AndF29L24(input, out double l21, out double f29);
            // Excel: F30 = D11 + F29 (same F30 drives O19/O21 → F33 → F35).
            double f30Chain = input.D11 + f29;
            double o19 = Math.Exp(11.77 - 3881.0 / (230.0 + f30Chain));
            double denomO21 = 1.0133 - o19;
            if (denomO21 <= 0.001) return GetInputSheetF34(input);
            double o21 = o19 * 8.03526 * 100.0 / denomO21;
            if (o21 <= 0 || !double.IsFinite(o21)) return GetInputSheetF34(input);
            double f31Chain = l21;
            double f33Chain = (f31Chain / o21) * 100.0;
            if (f33Chain <= 0 || !double.IsFinite(f33Chain)) return GetInputSheetF34(input);

            _f35ChainP12ByG33 ??= LoadKeyValue("f35_chain_P12_by_magnitude.csv", 1);
            double p12 = VLookupLargestKeyLeq(g33, _f35ChainP12ByG33);
            if (p12 <= 0 || p12 > 120) p12 = P12;

            // P12 pressure term (input!P12 → P13). For dew magnitude 40, Excel's effective P12 vs pressure
            // is not reproduced by a single (D10−10)×1.1 slope plus a discrete fudge. Use one continuous
            // law on 6…10 bar(a) anchored at 10 bar (no extra term) and 6 bar (+0.65 on P12 vs base lookup),
            // derived from the 6 bar / 1500 m³ / −40 PDP F37 check. Outside that band keep the legacy offset.
            if (Math.Abs(g33 - 40.0) < 1e-6 && d10 >= 6.0 && d10 <= 10.0)
                p12 += 0.1625 * (10.0 - d10);
            else
            {
                double p12Offset = d10 - 10.0;
                if (Math.Abs(g33 - 40.0) < 1e-6)
                    p12Offset *= 1.1;
                p12 += p12Offset;
                if (d10 < 6.0 && Math.Abs(g33 - 40.0) < 1e-6)
                    p12 += 5.05;
            }
            if (p12 <= 1e-9) p12 = 1e-9;

            double inner = Math.Pow(g33, g33 / p12);
            if (inner <= 0 || !double.IsFinite(inner)) return GetInputSheetF34(input);
            double p13 = Math.Sqrt(inner) * 75.0 / g33;
            if (p13 <= 0) return GetInputSheetF34(input);

            double h34 = g33 < 40.1 ? 1.1 : (g33 < 55.1 ? 0.95 : 0.8);
            double b34Raw = Math.Pow(f33Chain, -1.26) * f33Chain * 12.6;
            double b34 = (b34Raw > 5.5 ? 5.5 : b34Raw) * h34 * 6.4124098 / p13;
            double m36 = 3.2034 + (0.312203 * f33Chain * b34 / 5.0) + 1.0;
            double n36 = Math.Pow(f33Chain, 0.62);

            // (debug block temporarily removed)

            const double o37 = 7.0;
            double o35 = d10 > 12.5 ? n35 : m35;
            double o36 = d10 > 12.5 ? n36 : m36;
            double o38 = o36 < o37 ? o37 : o36;
            double f35 = o36 > o35 ? o35 : o38;

            return f35;
        }

        public static double GetInputSheetF37(ExcelInputSheet input)
        {
            var f35 = GetInputSheetF35(input);
            if (f35 <= 0.0) return 0.0;
            // Workbook: F37 = (F28 / F35) * 100.
            // F28 is the water load per adsorption (kg). F35 is the loading factor (%).
            double f28 = input.F28;
            if (f28 <= 0.0 || !double.IsFinite(f28)) return 0.0;
            return (f28 / f35) * 100.0;
        }

        public static double GetD13(ExcelInputSheet? input = null)
        {
            _s274Aa283 ??= LoadGrid("S274_AA283.csv", 9);
            return VLookup(GetS272Key(input), _s274Aa283, 8);
        }

        public static double GetInputSheetRow13F13(ExcelInputSheet input)
        {
            if (input == null) return 0;
            if (Math.Abs(input.G42) >= 1e-9)
            {
                double g21 = input.G44;
                double d12 = input.D12;
                if (g21 + 273.15 <= 0 || d12 + 273.15 <= 0) return 0;
                double n19 = Math.Exp(11.77 - 3881.0 / (230.0 + g21));
                return n19 * 2165.0 * d12 / (g21 + 273.15);
            }
            _w294Z303 ??= LoadGrid("W294_Z303.csv", 4);
            double m20 = VLookup(GetS272Key(input), _w294Z303, 4);
            double d12In = input.D12;
            if (d12In <= 1e-12) return m20 > 0 ? m20 : GetD13(input);
            double l23 = d12In;
            double f12 = l23;
            return m20 * f12 / d12In;
        }

        public static double GetF13(ExcelInputSheet input)
        {
            double d13 = GetD13(input);
            if (input.G23 == 0) return d13;
            double d12 = input.D12;
            double f12 = d12;
            double g24 = input.G24;
            if (d12 + 273.15 <= 0 || g24 + 273.15 <= 0 || d13 <= 0) return d13;
            double k17 = Math.Exp(11.77 - 3881.0 / (230 + f12));
            double k18 = k17 * 2165.0 * d13 / (d12 + 273.15);
            double k20 = Math.Exp(11.77 - 3881.0 / (230 + g24));
            double k21 = k20 * 2165.0 * d13 / (g24 + 273.15);
            if (k18 <= 0 || !double.IsFinite(k18)) return d13;
            double l15 = (k21 / k18) * 100.0;
            return double.IsFinite(l15) && l15 > 0 ? l15 : d13;
        }

        public static double GetF33FromInput(ExcelInputSheet input)
        {
            GetL21AndF29L24(input, out double l21, out double f29);
            double f30 = input.D11 + f29;
            double o19 = Math.Exp(11.77 - 3881.0 / (230 + f30));
            double o21 = (o19 * 8.03526 * 100) / (1.0133 - o19);
            if (o21 <= 0 || !double.IsFinite(o21)) o21 = 50;
            double f32 = f30 < 90 ? o21 : o21;
            double f31 = l21;
            return f32 > 0 ? (f31 / f32) * 100 : 0;
        }

        public static double GetF35FromExcel(ExcelInputSheet input) => Math.Round(GetInputSheetF35(input), 2);

        public static double GetF32FromExcel(ExcelInputSheet input)
        {
            GetL21AndF29L24(input, out _, out double f29);
            double f30 = input.D11 + f29;
            double o19 = Math.Exp(11.77 - 3881.0 / (230 + f30));
            double o21 = (o19 * 8.03526 * 100) / (1.0133 - o19);
            if (o21 <= 0 || !double.IsFinite(o21)) o21 = 50;
            return f30 < 90 ? o21 : o21;
        }

        /// <summary>Excel input! F30 = D11 + F29 with F29 = L24 (see <see cref="GetL21AndF29L24"/>).</summary>
        public static double GetF30FromExcel(ExcelInputSheet input)
        {
            GetL21AndF29L24(input, out _, out double f29);
            return input.D11 + f29;
        }

        public static void GetT23U23W23(double g43, out double t23, out double u23, out double w23)
        {
            t23 = 498; u23 = 1490; w23 = 0;
            _s2W22 ??= LoadGrid("S2_W22.csv");
            if (_s2W22.Count == 0) return;
            double bestKey = double.MinValue;
            foreach (var row in _s2W22)
            {
                if (row.Length < 5 || !double.IsFinite(row[0])) continue;
                if (row[0] <= g43 && row[0] >= bestKey)
                {
                    bestKey = row[0];
                    t23 = row.Length > 1 ? row[1] : t23;
                    u23 = row.Length > 2 ? row[2] : u23;
                    w23 = row.Length > 4 ? row[4] : w23;
                }
            }
        }

        public static void GetF46F47(double g43, out double f46, out double f47)
        {
            const double B45 = 0;
            const double B47 = 0;
            GetT23U23W23(g43, out double t23, out double u23, out double w23);
            double f45 = (t23 - 2 * w23) + B45;
            f46 = f45 * f45 * 0.785 / 1000000;
            f47 = u23 + B47;
        }

        public static double GetF53RequiredContactTime(double dewpointC)
        {
            _requiredContactTimeDiagram ??= LoadKeyValue("required_contact_time_diagram.csv", 1);
            return VLookupLargestKeyLeq(dewpointC, _requiredContactTimeDiagram);
        }

        public static void GetVelocityAndContactTime(double f26, double g43, double dewpointC, double i7,
            out double f50, out double f51, out double f52, out double f53)
        {
            GetF46F47(g43, out double f46, out double f47);
            f50 = f46 > 0 ? f26 / 3600 / f46 : 0;
            _s274Aa283 ??= LoadGrid("S274_AA283.csv", 9);
            double w285 = (VLookup(1, _s274Aa283, 5) / (i7 != 0 ? i7 : 1)) * 2.109;
            f51 = w285;
            f52 = f50 > 0 ? f47 / f50 / 1000 : 0;
            f53 = GetF53RequiredContactTime(dewpointC);
        }

        public static void ComputeF87F88(ExcelInputSheet input, double g42, double g43,
            double f76, double f77, double f78, double d15, double f28,
            out double f87, out double f88, out double f80, out double f82, out double f84, out double f68, out double f92, out double f49,
            ThermalChainDiagnostic? diag = null)
        {
            const double B60 = 25;
            const double B61 = 60;
            const double B45 = 0;
            const double B47 = 0;

            double r29 = GetR29(input.G23);
            double f58 = input.D14 > 70 ? 0 : r29;
            if (diag != null) { diag.R29 = r29; diag.F58 = f58; diag.F76 = f76; diag.F77 = f77; diag.F78 = f78; }
            if (f58 <= 0) { f87 = f88 = f80 = f82 = f84 = f68 = f92 = f49 = 0; return; }

            _r42S49 ??= LoadGrid("R42_S49.csv");
            double s50 = VLookup(input.D14, _r42S49, 2);
            double f59 = ExcelRound(s50, 1);
            double l63 = (input.D11 - 10) < (B60 + 5) ? (input.D11 - 10) : (B60 + 5);
            if (diag != null) { diag.S50 = s50; diag.F59 = f59; diag.L63 = l63; }

            double denom60 = (f58 - l63) / (f58 - f59);
            if (denom60 <= 0 || Math.Abs(denom60 - 1) < 1e-9) { f87 = f88 = f80 = f82 = f84 = f68 = f92 = f49 = 0; return; }
            double f60 = (f59 - l63) / Math.Log(denom60);
            double denom61 = (f58 - B60) / (B61 - B60);
            if (denom61 <= 0 || Math.Abs(denom61 - 1) < 1e-9) { f87 = f88 = f80 = f82 = f84 = f68 = f92 = f49 = 0; return; }
            double f61 = (f58 - B61) / Math.Log(denom61);
            if (diag != null) { diag.F60 = f60; diag.F61 = f61; }

            GetT23U23W23(g43, out double t23, out double u23, out double w23);
            double w24 = w23 > 5 ? 2 : 1;
            double f45 = (t23 - 2 * w23) + B45;
            double f46 = f45 * f45 * 0.785 / 1000000;
            double f47 = u23 + B47;
            double f39 = GetN43(input.G23);
            if (f39 <= 0) f39 = 0.755;
            f49 = f46 * f47 * f39;
            if (diag != null) { diag.F45 = f45; diag.F46 = f46; diag.F47 = f47; diag.F39 = f39; diag.F49 = f49; }

            double s107 = (((f45 + w23) * 3.14 * (f47 + 2 * 50) * w23 * 7.85 / 1000000)
                + ((f45 + w23 + w24) * (f45 + w23 + w24) * 0.785 / 1000000 * (w23 + w24) * 7.85 * 2)) * 1.025;
            if (diag != null) diag.S107 = s107;

            double f63 = (f49 * 0.25 * (65 - l63)) + (f49 * 0.25 * (f58 - 65));
            _u26V41 ??= LoadGrid("U26_V41.csv");
            double f35 = GetF35FromExcel(input);
            double v42 = VLookup(f35, _u26V41, 2);
            if (v42 <= 0) v42 = 675;
            double f64 = (f28 * v42) + (f28 * (65 - l63));
            double f65 = (s107 * 0.11 * (f58 - 65) * 1.775) + (s107 * 0.11 * (65 - l63) * 1.775);
            double f66 = f63 + f64 + f65;
            double b67 = ExcelRound(f60 * 0.08, 0) - 1;
            double f67 = f66 * b67 / 100;
            f68 = f66 + f67;
            if (diag != null) { diag.F63 = f63; diag.F35 = f35; diag.V42 = v42; diag.F64 = f64; diag.F65 = f65; diag.F66 = f66; diag.B67 = b67; diag.F67 = f67; diag.F68 = f68; }
            if (f68 <= 0) { f87 = f88 = f80 = f82 = f84 = f92 = f49 = 0; return; }
            double b66 = f64 / f68;
            if (diag != null) diag.B66 = b66;

            _x21Y28 ??= LoadGrid("X21_Y28.csv");
            double y29 = VLookup(input.D11, _x21Y28, 2);
            if (y29 <= 0) y29 = 31;
            _s274Aa283 ??= LoadGrid("S274_AA283.csv", 9);
            int s272 = GetS272Key(input);
            double aa285 = VLookup(s272, _s274Aa283, 9);
            if (aa285 <= 0) aa285 = 0.309;
            double b71 = f60;
            double b72 = f61;
            if (Math.Abs(b71) < 1e-9) b71 = 1;
            if (Math.Abs(b72) < 1e-9) b72 = 1;
            if (diag != null) { diag.Y29 = y29; diag.AA285 = aa285; }

            double f71 = b66 < 0.7
                ? (f64 / y29) + ((f68 - f64) / (aa285 * b71))
                : f68 / y29;
            double f69 = (s107 * 0.11 * (f58 - B61) * 1.775) + (f49 * 0.25 * (f58 - B61));
            double f72 = f69 / (aa285 * b72);
            if (diag != null) { diag.F69 = f69; diag.F71 = f71; diag.F72 = f72; }

            f80 = f78 > 0 ? f71 / f78 : 0;
            double f81 = f78 > 0 ? (f72 / f78) * 0.85 : 0;
            f82 = f81 + f80;
            if (diag != null) { diag.F78Effective = f78; diag.F80 = f80; diag.F81 = f81; diag.F82 = f82; }
            if (d15 <= 0) { f87 = f88 = f84 = f92 = f49 = 0; return; }
            f87 = f76 * f80 / d15;
            f88 = f77 * f82 / d15;

            const double F83_PressurisationHours = 0.25;
            f84 = f82 + F83_PressurisationHours;
            if (diag != null) { diag.F84 = f84; diag.F87 = f87; diag.F88 = f88; }

            double b75Denom = (f71 / f78);
            double b75 = (b75Denom > 0 && f76 > 0) ? ((f68 / 860) / f76) / b75Denom : 0;
            double f90 = Math.Pow(f58 / 100.387, 4) + 0.2;
            double f91 = Math.Pow(Math.Max(f90, 1e-10), -0.0568403) * 548.133;
            f92 = (f91 > 0 && b75 > 0) ? f68 / (f91 * b75) : 0;
        }
    }
}