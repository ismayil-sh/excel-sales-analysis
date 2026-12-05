# =====================================================================
#  30_screenshots.ps1 - exports PNG images of sheet areas into /screenshots
#  Technique: Range.CopyPicture -> paste into a temporary chart -> Chart.Export
# =====================================================================
param([string[]]$Only)
. (Join-Path $PSScriptRoot '10_helpers.ps1')
$shots = @(
    @('Sales Dashboard', 'A1:P13', '01_sales_dashboard.png', 1.0),
    @('Data Quality', 'A1:J41', '02_data_quality_checks.png', 1.0),
    @('Data Quality', 'L9:AA32', '03_formula_cleaning_workbench.png', 1.0),
    @('Analysis', 'A1:L52', '04_analysis_headline_monthly.png', 1.0),
    @('Analysis', 'A185:V205', '05_analysis_discount_impact.png', 1.0),
    @('Business Insights', 'A1:H22', '06_business_insights.png', 1.0),
    @('Clean Data', 'A1:AH30', '07_clean_data.png', 1.0),
    @('Raw Data', 'A1:S30', '08_raw_data.png', 1.0),
    @('Pivot Analysis', 'A1:R44', '09_pivot_engine.png', 1.0)
)
$out = Join-Path $Root 'screenshots'
$xl = Open-Excel; $xl.Visible = $true; $xl.ScreenUpdating = $true
try {
    $wb = $xl.Workbooks.Open($WorkbookPath); $xl.WindowState = -4137
    $tmp = $wb.Worksheets.Add(); $tmp.Name = 'zzShot'   # scratch sheet for the paste (protected sheets reject charts); workbook is NOT saved
    foreach ($s in $shots) {
        if ($Only -and ($Only -notcontains $s[2])) { continue }
        $ws = Get-Sheet $wb $s[0]; $ws.Activate(); $xl.ActiveWindow.ScrollRow = 1; $xl.ActiveWindow.ScrollColumn = 1
        $rng = $ws.Range($s[1])
        $ok = $false
        for ($try = 0; $try -lt 4 -and -not $ok; $try++) {
            try {
                Start-Sleep -Milliseconds 400
                [void]$rng.CopyPicture(1, 2)
                $co = $tmp.ChartObjects().Add(0, 0, $rng.Width * $s[3], $rng.Height * $s[3])
                $co.Chart.ChartArea.Format.Line.Visible = 0
                $tmp.Activate(); $co.Activate(); Start-Sleep -Milliseconds 200; [void]$co.Chart.Paste()
                $file = Join-Path $out $s[2]; if (Test-Path $file) { Remove-Item $file -Force }
                [void]$co.Chart.Export($file, 'PNG'); $co.Delete(); $ok = $true
                "{0,-40} {1,8:N0} bytes" -f $s[2], (Get-Item $file).Length
            } catch { "  retry $($s[2]): $($_.Exception.Message)"; try { $co.Delete() } catch { } }
        }
    }
    $wb.Saved = $true
}
finally { Close-Excel $xl $wb }
