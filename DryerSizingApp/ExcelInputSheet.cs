namespace DryerSizingApp;

/// <summary>
/// Replicates the Excel "input" sheet flow chain in formula order.
/// Cell names and formulas match the workbook so results match Excel.
/// </summary>
public sealed class ExcelInputSheet
{
    // ---- From start sheet (our 4 inputs map here) ----
    /// <summary>start!G21 → FAD (Volumenstrom)</summary>
    public double G21 { get; set; }
    /// <summary>start!G23 → ref temp °C (20, from Excel "ref. to 1 bar and")</summary>
    public double G23 { get; set; }
    /// <summary>start!G25 → working pressure bara</summary>
    public double G25 { get; set; }
    /// <summary>start!G27 → inlet temperature °C</summary>
    public double G27 { get; set; }
    /// <summary>start!G33 → PDP dew point magnitude (positive). Start sheet stores e.g. 40 for -40°C; H33 shows " - °C ".</summary>
    public double G33 { get; set; }
    /// <summary>Actual dew point °C (signed, e.g. -40). Use for diagram lookups (F53, D15) that key by real dew point.</summary>
    public double ActualDewpointC { get; set; }
    /// <summary>start!G42 → input!G20. If 0: F13 row13 = M20×F12/D12; if ≠0: F13 row13 = N20 (regen moisture path).</summary>
    public double G42 { get; set; }
    /// <summary>start!G44 → input!G21 for N19/N20 when G20≠0. N20 = N19×2165×D12/(G21+273.15).</summary>
    public double G44 { get; set; }
    /// <summary>input!G19 = +start!G40. 0 = fixed cycle, 1 = variable cycle. Used as S272 key: S272 = G19+1 (1 or 2) for VLOOKUP(S272, S274:Y283, …).</summary>
    public double G19 { get; set; }
    /// <summary>input!D12 = +start!G16 = Input Page!D11 (inlet temp °C). Used in moisture chain.</summary>
    public double D12 { get; set; }
    /// <summary>input!G24 = +start!G25. Used in K20,K21 for F13/L15. When not from start sheet, use D11 (inlet) so formula runs.</summary>
    public double G24 { get; set; }

    // ---- input sheet: D8, F8, D9, D10, F10, D11, D14 (from start) ----
    /// <summary>input!D8 = +start!G21</summary>
    public double D8 => G21;
    /// <summary>input!F8 = +start!G49; start!G49 = +G21</summary>
    public double F8 => G21;
    /// <summary>input!D9 = +start!G23</summary>
    public double D9 => G23;
    /// <summary>input!D10 = +start!G25</summary>
    public double D10 => G25;
    /// <summary>input!F10 = +start!G51; start!G51 = +G25</summary>
    public double F10 => G25;
    /// <summary>input!D11 = +start!G27 (inlet temp °C)</summary>
    public double D11 => G27;
    /// <summary>input!F11 = +start!G30 (second inlet temp °C). When not set, use D11 so MINA(D11,F11)=D11.</summary>
    public double F11 { get; set; }
    /// <summary>input!D14 = +start!G33 (dew point magnitude, e.g. 40 for -40°C).</summary>
    public double D14 => G33;

    // ---- input!I1..I6 validation (formulas from input sheet) ----
    /// <summary>I1 = IF(D14>70,0,1)</summary>
    public double I1 => D14 > 70 ? 0 : 1;
    /// <summary>I2 = IF(D10<5,0,1)</summary>
    public double I2 => D10 < 5 ? 0 : 1;
    /// <summary>I3 = IF(D10-1>10,0,IF(F10-1>10,0,1))</summary>
    public double I3 => (D10 - 1) > 10 ? 0 : (F10 - 1) > 10 ? 0 : 1;
    /// <summary>Max delta T (inlet − dew point) °C; Excel error when exceeded (I4=0).</summary>
    public const double MaxDeltaTInletDewpointC = 105;
    /// <summary>Excel-style: I4 = IF(D11&gt;40,0,IF((D11+D14)&gt;105,0,1)).</summary>
    public double I4 => D11 > 40 ? 0 : (D11 + D14) > MaxDeltaTInletDewpointC ? 0 : 1;
    /// <summary>True when delta T (inlet − dew point) is valid (≤ 105 °C).</summary>
    public static bool IsValidDeltaT(double inletTempC, double dewpointC) => (inletTempC - dewpointC) <= MaxDeltaTInletDewpointC;
    /// <summary>I5 = IF(X141<100,0,1) — X141 not available from 4 inputs; assume valid so I5=1</summary>
    public double I5 => 1;
    /// <summary>I6 = IF(X141>14500.1,0,1) — assume valid so I6=1</summary>
    public double I6 => 1;
    /// <summary>I7 = IF(SUM(I1:I6)/6=1,1,0)</summary>
    public double I7 => (I1 + I2 + I3 + I4 + I5 + I6) / 6.0 == 1 ? 1 : 0;

    // ---- input!L27, F25, F26 (flow chain) ----
    /// <summary>
    /// Excel input! L27 = (273.15+D11)/(273.15+D9)/I7 (formulas_input.txt). D11 is start!G27 → inlet °C.
    /// </summary>
    public double L27
    {
        get
        {
            if (I7 == 0) return 0; // Excel would #DIV/0!; we avoid
            return (273.15 + D11) / (273.15 + D9) / I7;
        }
    }
    /// <summary>F25 = MAXA(D8,F8)*L27</summary>
    public double F25 => Math.Max(D8, F8) * L27;
    /// <summary>F26 = F25/MINA(D10,F10)</summary>
    public double F26
    {
        get
        {
            double minD10F10 = Math.Min(D10, F10);
            if (minD10F10 == 0) return 0;
            return F25 / minD10F10;
        }
    }

    // ---- input!D15 (from VLOOKUP D14 → Q68:R73), F37, F27, F28, F35, F99 (Excel formulas) ----
    /// <summary>input!D15 = R74 = VLOOKUP(D14, input!Q68:R73, 2) — drying period [h]. Set from lookup.</summary>
    public double D15 { get; set; }
    /// <summary>F37 = required desiccant [kg]. ((F28/F35)*100); F28 water load per adsorption (F27×K15/1000).</summary>
    public double F37 => ExcelThermalChain.GetInputSheetF37(this);
    /// <summary>input!F27 = F26*D15</summary>
    public double F27 => F26 * D15;
    /// <summary>input!F28 = F27×K15/1000 where K15 is inlet absolute moisture [g/m³].</summary>
    public double F28
    {
        get
        {
            // Excel: F28 = F27 * K15 / 1000. In this app we compute K15 from psychrometrics (100% RH at inlet temp).
            double moistureGPerM3 = ExcelThermalChain.GetInputSheetD14(this);
            if (moistureGPerM3 <= 0 || !double.IsFinite(moistureGPerM3)) return 0;
            return F27 * moistureGPerM3 / 1000.0;
        }
    }
    /// <summary>input!F35 = IF(O36>O35,O35,O38) — from Excel chain, used in thermal chain.</summary>
    public double F35 => ExcelThermalChain.GetF35FromExcel(this);
    /// <summary>input!F99 = IF(N16>O16,O16,N16); when G19=0, N16=D15; use F99 = D15 so total cycle = 2*D15, drying = D15</summary>
    public double F99 => D15;

    /// <summary>Build from the 4 user inputs (same as start sheet). Ref temp D9 = start!G23 = 20°C. G33 stored as magnitude (match start: cannot enter negative; H33 shows -°C). D15 from lookup by actual dew point.</summary>
    public static ExcelInputSheet FromInputs(double fadM3h, double pressureBara, double inletTempC, double dewpointC)
    {
        var sheet = new ExcelInputSheet
        {
            G21 = fadM3h,
            G23 = 20,
            G25 = pressureBara,
            // Excel: start!G27 → input!D11 (inlet °C). Required for F30=D11+F29, L27, and F37/F35 chain.
            G27 = inletTempC,
            G33 = Math.Abs(dewpointC),
            ActualDewpointC = dewpointC,
            G42 = 0,
            // Use variable cycle by default (G19=1)
            G19 = 1,
            D12 = inletTempC,
            G24 = 9,
            G44 = 180
        };
        sheet.D15 = LookupTables.GetD15(dewpointC);
        sheet.F11 = inletTempC; // F11 = start!G30; single-inlet → same as D11
        return sheet;
    }
}
