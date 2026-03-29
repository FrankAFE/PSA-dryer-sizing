@echo off
cd /d "%~dp0"
echo ============================================
echo  Heatless: run app + Excel, compare, write CSV
echo ============================================
echo.
python run_heatless_excel_compare.py
if errorlevel 1 py run_heatless_excel_compare.py
echo.
echo COMPARISON CSV (open in Excel):
echo %~dp0DryerSizingApp\data\Heatless_Excel_vs_CSharp.csv
echo.
pause
