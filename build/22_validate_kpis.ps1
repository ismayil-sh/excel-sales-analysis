# =====================================================================
#  22_validate_kpis.ps1 - QA: independent recomputation (PowerShell, no Excel
#  formulas) vs Analysis sheet vs Dashboard KPI cards vs PivotTables; row-level
#  math check; slicer interaction test; chart binding check. Does not save.
# =====================================================================
. (Join-Path $PSScriptRoot '10_helpers.ps1')
$rows = Import-Csv (Join-Path $Root 'data\sales_dataset_clean.csv') -Encoding UTF8
$fails = 0
function Check([string]$name, [double]$expected, [double]$actual, [double]$tol = 0.01) {
    $ok = [math]::Abs($expected - $actual) -le $tol
    if (-not $ok) { $script:fails++ }
    "{0,-58} expected {1,16:N4}  workbook {2,16:N4}  {3}" -f $name, $expected, $actual, $(if ($ok) { 'OK' } else { '<<< MISMATCH' })
}
# ---- independent recomputation from raw columns (qty, price, cost, discount) ----
$S = @{}; $maxRowErr = 0.0
foreach ($r in $rows) {
    $q = [double]$r.Quantity; $pr = [double]$r.'Unit Price'; $cst = [double]$r.'Unit Cost'; $d = [double]$r.Discount
    $gross = $q * $pr; $net = $gross - [math]::Round($gross * $d, 2, [MidpointRounding]::AwayFromZero); $profit = $net - $q * $cst
    $maxRowErr = [math]::Max($maxRowErr, [math]::Abs($net - [double]$r.'Net Revenue') + [math]::Abs($profit - [double]$r.Profit))
    if ($r.'Order Status' -ne 'Completed') { continue }
    $keys = @('ALL', "Y$($r.Year)", "C|$($r.Category)", "H|$($r.'Sales Channel')"); if ($r.Year -eq '2025') { $keys += "Y2025|H|$($r.'Sales Channel')" }
    foreach ($k in $keys) {
        if (-not $S.ContainsKey($k)) { $S[$k] = @{ Net = 0.0; Profit = 0.0; Orders = 0; Units = 0.0; Gross = 0.0; Disc = 0.0 } }
        $S[$k].Net += $net; $S[$k].Profit += $profit; $S[$k].Orders++; $S[$k].Units += $q; $S[$k].Gross += $gross; $S[$k].Disc += $gross - $net
    }
}
"Row-level check: max |recomputed - workbook| over net revenue + profit = {0:N6} AZN" -f $maxRowErr; if ($maxRowErr -gt 0.005) { $fails++ }
$A = $S['ALL']
$xl = Open-Excel
try {
    $wb = $xl.Workbooks.Open($WorkbookPath, 0, $true); $xl.CalculateFull()
    $an = Get-Sheet $wb 'Analysis'; $db = Get-Sheet $wb 'Sales Dashboard'
    "`n--- Headline KPIs: independent vs Analysis vs Dashboard ---"
    Check 'Net revenue (Analysis E9)' $A.Net $an.Range('E9').Value2
    Check 'Net revenue (Dashboard card)' $A.Net $db.Range('E6').Value2
    Check 'Gross profit (Analysis E10)' $A.Profit $an.Range('E10').Value2
    Check 'Gross profit (Dashboard card)' $A.Profit $db.Range('G6').Value2
    Check 'Profit margin (Dashboard card)' ($A.Profit / $A.Net) $db.Range('I6').Value2 0.000001
    Check 'Orders (Dashboard card)' $A.Orders $db.Range('K6').Value2 0
    Check 'Avg order value (Dashboard card)' ($A.Net / $A.Orders) $db.Range('M6').Value2
    Check 'Avg discount weighted (Dashboard card)' ($A.Disc / $A.Gross) $db.Range('O6').Value2 0.000001
    Check 'Net revenue 2024 (Analysis C9)' $S['Y2024'].Net $an.Range('C9').Value2
    Check 'Net revenue 2025 (Analysis D9)' $S['Y2025'].Net $an.Range('D9').Value2
    Check 'Revenue identity: gross - discounts = net' ($A.Gross - $A.Disc) $A.Net
    "`n--- Category & channel (independent vs Analysis tables) ---"
    $cat = $wb.Names.Item('anaCategory').RefersToRange.Value2
    for ($i = 1; $i -le $cat.GetLength(0); $i++) { $k = "C|$($cat[$i,1])"; Check "Category $($cat[$i,1]) net revenue" $S[$k].Net $cat[$i, 2]; Check "Category $($cat[$i,1]) margin" ($S[$k].Profit / $S[$k].Net) $cat[$i, 5] 0.000001 }
    $ch = $wb.Names.Item('anaChannel').RefersToRange.Value2
    for ($i = 1; $i -le $ch.GetLength(0); $i++) { $k = "Y2025|H|$($ch[$i,1])"; Check "Channel $($ch[$i,1]) net revenue 2025" $S[$k].Net $ch[$i, 3] }
    "`n--- PivotTables vs independent ---"
    $pws = Get-Sheet $wb 'Pivot Analysis'
    Check 'ptKPI Revenue (AZN)' $A.Net ($pws.PivotTables('ptKPI').GetPivotData('Revenue (AZN)').Value2)
    Check 'ptCategory Electronics revenue' $S['C|Electronics'].Net ($pws.PivotTables('ptCategory').GetPivotData('Revenue (AZN)', 'Category', 'Electronics').Value2)
    "`n--- Slicer interaction test (not saved) ---"
    $sY = $wb.SlicerCaches.Item('slcYear'); $sY.SlicerItems.Item('2024').Selected = $false; $xl.Calculate()
    Check 'Year slicer = 2025 -> Dashboard net revenue' $S['Y2025'].Net $db.Range('E6').Value2
    $sH = $wb.SlicerCaches.Item('slcSalesChannel')
    foreach ($it in @($sH.SlicerItems)) { $it.Selected = ($it.Name -eq 'Mobile App') }
    $xl.Calculate()
    Check 'Year 2025 + Channel Mobile App -> Dashboard net revenue' $S['Y2025|H|Mobile App'].Net $db.Range('E6').Value2
    Check 'ptChannel shows the same filtered revenue' $S['Y2025|H|Mobile App'].Net ($pws.PivotTables('ptChannel').GetPivotData('Revenue (AZN)').Value2)
    $sY.ClearManualFilter(); $sH.ClearManualFilter(); $xl.Calculate()
    Check 'Filters cleared -> Dashboard net revenue back to total' $A.Net $db.Range('E6').Value2
    "`n--- Chart bindings ---"
    foreach ($co in @($db.ChartObjects())) { $pt = $null; try { $pt = $co.Chart.PivotLayout.PivotTable.Name } catch { }; "{0,-14} series={1}  pivot source={2}" -f $co.Name, $co.Chart.SeriesCollection().Count, $pt }
    $dc = $an.ChartObjects('chtDiscountImpact').Chart; for ($i = 1; $i -le $dc.SeriesCollection().Count; $i++) { "chtDiscountImpact series $i formula: " + $dc.SeriesCollection($i).Formula }
    "`nSlicers: " + ((@($wb.SlicerCaches) | ForEach-Object { $_.Name + ' -> ' + $_.PivotTables.Count + ' pivots' }) -join '; ')
    "`nRESULT: $fails mismatch(es)"
}
finally { if ($wb) { $wb.Close($false) }; $wb = $null; Close-Excel $xl $null }
