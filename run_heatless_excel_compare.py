"""
Run heatless Excel vs C# comparison (HDD only vs Heatless sizing AFE).
1. Runs Excel via COM for Heatless sizing AFE workbook only; reads model (Q28) per scenario.
2. Writes Heatless_Excel_values.csv with Model_Excel and purge/desiccant per scenario.
3. Runs dotnet HeatlessCompare to compare C# HDD vs Excel Heatless AFE.

Scenarios: flow 150–3000 m³/h, pressure 7–10.5 bara, inlet 20–50 °C, dew -25/-40/-50/-60/-70 °C.
Requires: Excel installed, pywin32; Heatless sizing.xlsx at EXCEL_HEATLESS_AFE path.

If Excel hangs (e.g. at scenario 1250), stop and run with:
  python run_heatless_excel_compare.py --max-scenarios 1200
to get a partial CSV and comparison, or use --skip-excel to skip Excel and use existing CSV.
"""
import shutil
import subprocess
import tempfile
import time
from datetime import datetime
from pathlib import Path

# Scenarios: flow 150–3000 m³/h, pressure 7–10.5 bara, inlet 20–50 °C, dew -25/-40/-50/-60/-70 °C.
# Use stepped grid for Excel COM (full grid would be very slow).
_flows = [150, 300, 500, 700, 1000, 1500, 2000, 2500, 3000]
_pressures = [7, 7.5, 8, 8.5, 9, 9.5, 10, 10.5]
_inlets = [20, 25, 30, 35, 40, 45, 50]
_dews = [-25, -40, -50, -60, -70]
SCENARIOS = [(f, p, i, d) for f in _flows for p in _pressures for i in _inlets for d in _dews]

# Explicit path to Heatless sizing workbook (same folder as this script).
EXCEL_HEATLESS_AFE = Path(r"C:\Users\marketing01\OneDrive - AIRFILTER ENGINEERING (M) SDN BHD\Cursor\Dryer Sizing\Heatless sizing.xlsx")
OUTPUT_CSV = Path(__file__).parent / "DryerSizingApp" / "data" / "Heatless_Excel_values.csv"
NA = "N/A"


def run_one_workbook(excel, excel_path, max_scenarios=None):
    """Open Heatless sizing AFE workbook, set each scenario, read Q28 model. Returns list of (in_str, model, purge_fix, purge_var, ...).
    If max_scenarios is set, only run that many (use to avoid a known hang or get a quick partial CSV)."""
    if not excel_path.exists():
        return None
    # Copy to temp file so Excel can open it even when the original is open elsewhere.
    tmp_dir = tempfile.mkdtemp()
    tmp_path = Path(tmp_dir) / excel_path.name
    try:
        shutil.copy2(excel_path, tmp_path)
    except Exception as e:
        print(f"Could not copy workbook: {e}")
        return None
    wb = None
    for attempt in range(1, 8):
        try:
            wb = excel.Workbooks.Open(str(tmp_path.resolve()), ReadOnly=False, UpdateLinks=0)
            break
        except Exception as e:
            if attempt == 7:
                print(f"Could not open workbook: {e}")
                try:
                    tmp_path.unlink(missing_ok=True)
                    Path(tmp_dir).rmdir()
                except Exception:
                    pass
                return None
            time.sleep(0.5)

    input_page = input_ws = angebot_ws = kunden_ws = datasheet_ws = start_ws = None
    for i in range(1, wb.Sheets.Count + 1):
        sh = wb.Sheets(i)
        n, nlo = sh.Name, sh.Name.lower()
        if "input page" in nlo:
            input_page = sh
        elif nlo == "input":
            input_ws = sh
        elif "angebot k-mt" in nlo or "offer k-mt" in nlo:
            angebot_ws = sh
        elif "kunden-daten" in nlo:
            kunden_ws = sh
        elif "datasheet" in nlo and "kalt" in nlo:
            datasheet_ws = sh
        elif nlo == "start":
            start_ws = sh
    if not input_page:
        input_page = input_ws or wb.Sheets(1)
    if not input_ws:
        input_ws = wb.Sheets(1)

    scenarios_to_run = SCENARIOS[:max_scenarios] if max_scenarios else SCENARIOS
    total = len(scenarios_to_run)
    if max_scenarios:
        print(f"  Workbook open, running first {total} scenarios (--max-scenarios {max_scenarios})...", flush=True)
    else:
        print("  Workbook open, running scenarios...", flush=True)
    def set_cell(ws, addr, val):
        if ws is None:
            return
        try:
            ws.Range(addr).Value = val
        except Exception:
            pass

    def get_cell(ws, addr):
        try:
            v = ws.Range(addr).Value
            if v is None:
                return ""
            if isinstance(v, (int, float)) and v < -2e9:
                return ""
            s = str(v).strip()
            return "" if s.startswith("#") else s
        except Exception:
            return ""

    def clean_or_empty(v, field="", in_str=""):
        """Return numeric string if valid; otherwise empty string (no error). Same Excel can run all parameters."""
        if not v:
            return ""
        s = str(v).strip()
        if not s or s.startswith("#"):
            return ""
        if "includet" in s.lower() or "nein" in s.lower() or "ja " in s.lower():
            return ""
        try:
            x = float(s)
            return f"{x:.1f}" if x < 1000 else str(int(round(x)))
        except ValueError:
            return ""

    def optional_num(ws, addr, fmt=".3f"):
        """Return numeric value as string or "" if missing/invalid. No N/A, no fake zeros."""
        if ws is None:
            return ""
        v = get_cell(ws, addr)
        if not v:
            return ""
        try:
            x = float(str(v).strip())
            if x != x or x < -1e30 or x > 1e30:  # NaN or absurd
                return ""
            return f"{x:.1f}" if fmt == ".1f" else f"{x:.3f}" if fmt == ".3f" else f"{x:.2f}"
        except (ValueError, TypeError):
            return ""

    results = []
    for idx, (flow, pressure, inlet, dew) in enumerate(scenarios_to_run, 1):
        if idx % 50 == 0 or idx == 1:
            print(f"  Excel scenario {idx}/{total} ({datetime.now().strftime('%H:%M')})...", flush=True)
        in_str = f"{flow}/{pressure}/{inlet}/{dew}"
        dew_abs = abs(dew)
        try:
            # input sheet mapping (per EXCEL_PURGE_REFERENCE.csv / extracted Heatless workbook):
            # D8=flow, D11=pressure, D12=inlet temp, D15=dew point abs
            set_cell(input_page, "D8", flow)
            set_cell(input_page, "D11", pressure)
            set_cell(input_page, "D12", inlet)
            set_cell(input_page, "D15", dew_abs)
            set_cell(input_ws, "D8", flow)
            set_cell(input_ws, "D11", pressure)
            set_cell(input_ws, "D12", inlet)
            set_cell(input_ws, "D15", dew_abs)
            # Avoid writing to other sheets (varies by workbook; can cause inconsistent results).

            for _ in range(6):
                try:
                    try:
                        excel.CalculateFullRebuild()
                    except Exception:
                        excel.Calculate()
                    break
                except Exception:
                    time.sleep(0.2)
            q28 = get_cell(input_ws, "Q28")
            n28_cell = get_cell(input_ws, "N28")
            k41_cell = get_cell(input_ws, "K41")
            f65 = get_cell(input_ws, "F65")
            d23 = f23 = ""
            if angebot_ws:
                d23 = get_cell(angebot_ws, "D23")
                f23 = get_cell(angebot_ws, "F23")
            if not f65 and d23:
                f65 = d23

            try:
                m = int(float(q28)) if q28 else None
                model = f"HDD-{m}" if m else NA
            except (ValueError, TypeError):
                model = str(q28).strip() if q28 else NA
            purge_fix_raw = (
                f65
                or get_cell(input_ws, "F60")
                or (get_cell(datasheet_ws, "J8") if datasheet_ws else "")
                or d23
            )
            purge_var_raw = (
                f23
                or (get_cell(datasheet_ws, "J12") if datasheet_ws else "")
            )
            purge_fix = clean_or_empty(purge_fix_raw, "PurgeFixed", in_str)
            purge_var = clean_or_empty(purge_var_raw, "PurgeVar", in_str)
            try:
                n28_dbg = float(str(n28_cell).strip()) if n28_cell else None
            except Exception:
                n28_dbg = None
            try:
                k41_dbg = float(str(k41_cell).strip()) if k41_cell else None
            except Exception:
                k41_dbg = None
            key_dbg = (n28_dbg / k41_dbg) if (n28_dbg is not None and k41_dbg not in (None, 0)) else None
            f49 = optional_num(input_ws, "F49", ".2f")
            f37 = optional_num(input_ws, "F37", ".2f")
            f50 = optional_num(input_ws, "F50", ".3f")
            f52 = optional_num(input_ws, "F52", ".2f")
            f53 = optional_num(input_ws, "F53", ".2f")
            f63_excel = optional_num(input_ws, "F63", ".3f")
            d16_excel = optional_num(input_ws, "D16", ".3f")
            f59_excel = optional_num(input_ws, "F59", ".4f")
            l108_excel = optional_num(input_ws, "L108", ".4f")
            k30_excel = optional_num(input_ws, "K30", ".4f")
            d32_excel = optional_num(angebot_ws, "D32", ".2f") if angebot_ws else ""
            f32_excel = optional_num(angebot_ws, "F32", ".2f") if angebot_ws else ""
            d33_excel = optional_num(angebot_ws, "D33", ".2f") if angebot_ws else ""
            f33_excel = optional_num(angebot_ws, "F33", ".2f") if angebot_ws else ""
            if not f33_excel and start_ws:
                f33_excel = optional_num(start_ws, "G54", ".2f")
            if not f32_excel and start_ws:
                f32_excel = optional_num(start_ws, "G53", ".2f")
            results.append((in_str, model, purge_fix, purge_var, n28_dbg, k41_dbg, key_dbg, f49, f37, f50, f52, f53, f63_excel, d16_excel, f59_excel, l108_excel, k30_excel, d32_excel, f32_excel, d33_excel, f33_excel))
        except Exception as e:
            print(f"  Failed scenario {idx} {in_str}: {e}", flush=True)
            results.append((in_str, NA, "", "", None, None, None, "", "", "", "", "", "", "", "", "", "", "", "", "", ""))

    print("  Excel scenarios done, closing workbook...", flush=True)
    wb.Close(False)
    try:
        tmp_path.unlink(missing_ok=True)
        Path(tmp_dir).rmdir()
    except Exception:
        pass
    return results


def run_excel_and_collect(max_scenarios=None):
    """Run Heatless sizing AFE workbook only; one row per scenario with Model_Excel and extra columns.
    If max_scenarios is set, only run that many (avoids hang or for quick partial CSV)."""
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        print("Install pywin32: pip install pywin32")
        return None

    if not EXCEL_HEATLESS_AFE.exists():
        print(f"Workbook not found: {EXCEL_HEATLESS_AFE}")
        return None

    pythoncom.CoInitialize()
    # Use a fresh Excel instance; avoids makepy/EnsureDispatch issues on some machines.
    excel = win32com.client.DispatchEx("Excel.Application")
    try:
        excel.Visible = False
    except Exception:
        pass
    try:
        excel.DisplayAlerts = False
    except Exception:
        pass
    # Ensure formulas actually recalc for every scenario.
    # xlCalculationAutomatic = -4105
    try:
        excel.Calculation = -4105
    except Exception:
        pass

    try:
        rows = run_one_workbook(excel, EXCEL_HEATLESS_AFE, max_scenarios=max_scenarios)
    finally:
        try:
            excel.Quit()
        except Exception:
            pass

    if not rows:
        return None
    return rows


def main():
    import sys
    skip_excel = "--skip-excel" in sys.argv or "-n" in sys.argv
    max_scenarios = None
    for i, a in enumerate(sys.argv):
        if a == "--max-scenarios" and i + 1 < len(sys.argv):
            try:
                max_scenarios = int(sys.argv[i + 1])
                break
            except ValueError:
                pass
    print("=== Heatless Excel vs C# Comparison ===\n", flush=True)
    if max_scenarios:
        print(f"Using --max-scenarios {max_scenarios} (first {max_scenarios} scenarios only).\n", flush=True)
    if skip_excel:
        print("Skipping Excel COM (use without --skip-excel to refresh Heatless_Excel_values.csv).\n", flush=True)
        excel_results = None
    else:
        print("Automatic validation: Excel is driven via COM for all scenarios (no manual sizing).\n", flush=True)
        excel_results = run_excel_and_collect(max_scenarios)
    if excel_results:
        OUTPUT_CSV.parent.mkdir(parents=True, exist_ok=True)
        with open(OUTPUT_CSV, "w", encoding="utf-8") as f:
            f.write(
                "Input,Model_Excel,PurgeFixed_Excel,PurgeVar_Excel,N28_Excel,K41_Excel,LookupKey_Excel,"
                "DesiccantActual_Excel,DesiccantRequired_Excel,Velocity_Excel,ContactActual_Excel,ContactRequired_Excel,F63_Excel,D16_Excel,F59_Excel,L108_Excel,K30_Excel,"
                "D32_Excel,F32_Excel,D33_Excel,F33_Excel\n"
            )
            for row in excel_results:
                in_str, model, pf, pv, n28, k41, key, f49, f37, f50, f52, f53, f63_excel, d16_excel, f59_excel, l108_excel, k30_excel, d32_excel, f32_excel, d33_excel, f33_excel = row
                n28s = "" if n28 is None else f"{n28:.6f}"
                k41s = "" if k41 is None else f"{k41:.6f}"
                keys = "" if key is None else f"{key:.6f}"
                f.write(f"{in_str},{model},{pf},{pv},{n28s},{k41s},{keys},{f49},{f37},{f50},{f52},{f53},{f63_excel},{d16_excel},{f59_excel or ''},{l108_excel or ''},{k30_excel or ''},{d32_excel or ''},{f32_excel or ''},{d33_excel or ''},{f33_excel or ''}\n")
        print(f"Excel values saved: {OUTPUT_CSV}\n", flush=True)
    else:
        msg = "Excel values not available. C# comparison will use existing Heatless_Excel_values.csv if present.\n"
        if not skip_excel:
            msg += "Tip: If Excel COM crashes, close Excel and run again, or run with: python run_heatless_excel_compare.py --skip-excel\n"
        print(msg, flush=True)

    proj = Path(__file__).parent / "HeatlessCompare" / "HeatlessCompare.csproj"
    print("Running C# HeatlessCompare (HDD vs Excel Heatless sizing AFE)...\n", flush=True)
    subprocess.run(
        ["dotnet", "run", "--project", str(proj)],
        cwd=Path(__file__).parent,
        check=False,
    )


if __name__ == "__main__":
    main()
