# =====================================================================
#  build_all.ps1 - rebuilds the whole project from scratch (Windows + Excel).
#  Usage (from the project folder):  powershell -ExecutionPolicy Bypass -File build\build_all.ps1
#  Steps: generate data -> workbook (Power Query, quality, analysis, pivots,
#  dashboard, insights, README) -> QA (truth reconciliation, error scan,
#  independent KPI check) -> screenshots.
# =====================================================================
param([switch]$SkipData, [switch]$SkipScreenshots)
$ErrorActionPreference = 'Stop'
$sw = [Diagnostics.Stopwatch]::StartNew()
$steps = @()
if (-not $SkipData) { $steps += '01_generate_data.ps1' }
$steps += '11_build_data.ps1', '12_build_quality.ps1', '13_build_analysis.ps1', '14_build_pivots.ps1', '15_build_insights.ps1', '16_build_readme.ps1', '17_finalize.ps1', '20_validate_clean.ps1', '21_scan_errors.ps1', '22_validate_kpis.ps1'
if (-not $SkipScreenshots) { $steps += '30_screenshots.ps1' }
foreach ($s in $steps) {
    "`n==================== $s ===================="
    & (Join-Path $PSScriptRoot $s)
}
"`nBuild finished in {0:N0} s" -f $sw.Elapsed.TotalSeconds
