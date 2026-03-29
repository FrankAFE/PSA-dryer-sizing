# Export lookup tables from the Excel workbook, then build the app.
# The app will then use the same values as your workbook (formula parity).
#
# Usage:
#   .\ExportFromExcelThenBuild.ps1
#       Uses "VEHDD sizing simple 2011.xlsm" in this folder.
#   .\ExportFromExcelThenBuild.ps1 "C:\path\to\workbook.xlsm"
#
# Before running:
#   1. Open the workbook in Excel.
#   2. Press Ctrl+Alt+F9 to recalculate all formulas.
#   3. Save and close the workbook.
#   4. Run this script.

param([string]$WorkbookPath = "")

$ErrorActionPreference = "Stop"
$root = $PSScriptRoot

if ($WorkbookPath) {
    $wb = $WorkbookPath
} else {
    $wb = Join-Path $root "VEHDD sizing simple 2011.xlsx"
}

if (-not (Test-Path $wb)) {
    Write-Host "ERROR: Workbook not found: $wb" -ForegroundColor Red
    Write-Host "Place the workbook in: $root" -ForegroundColor Yellow
    Write-Host "Or run: .\ExportFromExcelThenBuild.ps1 `"C:\path\to\your\workbook.xlsx`"" -ForegroundColor Yellow
    exit 1
}

Write-Host "Exporting from: $wb" -ForegroundColor Cyan
& python (Join-Path $root "export_lookup_tables.py") $wb
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "Building app..." -ForegroundColor Cyan
Push-Location (Join-Path $root "DryerSizingApp")
try {
    dotnet build DryerSizingApp.csproj
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
    Write-Host "Done. App now uses data exported from your workbook." -ForegroundColor Green
} finally {
    Pop-Location
}
