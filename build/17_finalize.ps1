# =====================================================================
#  17_finalize.ps1 - protect Raw Data, tidy views, document properties,
#  export the clean table to data/sales_dataset_clean.csv, open on dashboard.
# =====================================================================
. (Join-Path $PSScriptRoot '10_helpers.ps1')
$xl = Open-Excel
try {
    $wb = $xl.Workbooks.Open($WorkbookPath)
    $xl.CalculateFull()
    # protect the raw sheet (no password): read-only, filtering and sorting still allowed
    $raw = Get-Sheet $wb 'Raw Data'
    try { $raw.Unprotect('') } catch { }
    $raw.Protect('', $true, $true, $true, $false, $false, $true, $false, $false, $false, $false, $false, $false, $true, $true, $false)
    # tidy every sheet: top-left selected
    foreach ($ws in $wb.Worksheets) { $ws.Activate(); $xl.ActiveWindow.ScrollRow = 1; $xl.ActiveWindow.ScrollColumn = 1; try { $ws.Range('A1').Select() | Out-Null } catch { } }
    # document properties (no personal data)
    $p = $wb.BuiltinDocumentProperties
    foreach ($kv in @(@('Title', 'Sales Performance & Business Intelligence Dashboard'), @('Subject', 'Excel data analytics portfolio project - Caspian Lane Retail (fictional)'), @('Keywords', 'Excel, Power Query, PivotTables, Dashboard, Data Cleaning, Sales Analysis'), @('Comments', 'Synthetic dataset. Built with Excel automation; see README.md.'))) {
        try { $p.Item($kv[0]).Value = $kv[1] } catch { }
    }
    # export tblClean (values) as an analysis-ready CSV
    $lo = (Get-Sheet $wb 'Clean Data').ListObjects.Item('tblClean')
    $hdr = @($lo.HeaderRowRange.Value2); $v = $lo.DataBodyRange.Value2
    $dateCols = @{}; foreach ($n in 'Order Date', 'Month Start') { $dateCols[[array]::IndexOf($hdr, $n) + 1] = $true }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine(($hdr | ForEach-Object { '"' + $_ + '"' }) -join ',')
    for ($i = 1; $i -le $v.GetLength(0); $i++) {
        $cells = for ($j = 1; $j -le $hdr.Count; $j++) {
            $x = $v[$i, $j]
            if ($null -eq $x) { '' }
            elseif ($dateCols.ContainsKey($j)) { [datetime]::FromOADate($x).ToString('yyyy-MM-dd', $inv) }
            elseif ($x -is [double]) { [math]::Round($x, 4).ToString('0.####', $inv) }
            else { $s = [string]$x; if ($s -match '[",]') { '"' + $s.Replace('"', '""') + '"' } else { $s } }
        }
        [void]$sb.AppendLine($cells -join ',')
    }
    [IO.File]::WriteAllText((Join-Path $Root 'data\sales_dataset_clean.csv'), $sb.ToString(), (New-Object Text.UTF8Encoding $true))
    "Exported data\sales_dataset_clean.csv ($($v.GetLength(0)) rows x $($hdr.Count) columns)"
    # open on the dashboard
    (Get-Sheet $wb 'Sales Dashboard').Activate(); $xl.ActiveWindow.ScrollRow = 1
    $wb.Save(); 'Finalized.'
}
finally { Close-Excel $xl $wb }
