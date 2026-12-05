# =====================================================================
#  14_build_pivots.ps1 - Pivot Analysis sheet: one PivotCache on tblClean,
#  7 real PivotTables, then (14b) the Sales Dashboard with PivotCharts,
#  KPI cards (GETPIVOTDATA) and 4 slicers connected to every pivot.
# =====================================================================
. (Join-Path $PSScriptRoot '10_helpers.ps1')
$MS = [Reflection.Missing]::Value
$xl = Open-Excel
try {
    $wb = $xl.Workbooks.Open($WorkbookPath)
    # remove previous build artefacts (re-runnable)
    while ($wb.SlicerCaches.Count -gt 0) { $wb.SlicerCaches.Item(1).Delete() }
    $pws = Get-Sheet $wb 'Pivot Analysis'
    foreach ($pt in @($pws.PivotTables())) { $pt.TableRange2.Clear() | Out-Null }
    $pws.Cells.Clear() | Out-Null; Set-SheetBase $pws '6B7280'
    Set-Title $pws 'Pivot Analysis - PivotTable engine' 'Seven PivotTables on one PivotCache (source: tblClean). They feed the PivotCharts, KPI cards (GETPIVOTDATA) and the four slicers on Sales Dashboard. Refresh: Data > Refresh All.' 22

    $pc = $wb.PivotCaches().Create(1, 'tblClean', 6)
    function New-Pivot([string]$name, [string]$addr, [string]$title) {
        $cell = $pws.Range($addr)
        $t = $pws.Cells.Item($cell.Row - 3, $cell.Column); $t.Value2 = $title; $t.Font.Bold = $true; $t.Font.Color = $C.Navy; $t.Font.Size = 10
        $p = $pc.CreatePivotTable($cell, $name, $true, 6)
        $p.TableStyle2 = 'PivotStyleLight16'; $p.RowAxisLayout(1); $p.ShowDrillIndicators = $false
        $p.HasAutoFormat = $false; $p.DisplayErrorString = $true; $p.ErrorString = '-'
        $fld = $p.PivotFields('Order Status'); $fld.Orientation = 3; $fld.CurrentPage = 'Completed'
        return $p
    }
    function Add-Val($p, [string]$field, [string]$caption, [int]$fn, [string]$fmt) { $d = $p.AddDataField($p.PivotFields($field), $caption, $fn); $d.NumberFormat = $fmt; return $d }
    function Add-Row($p, [string]$field) { $fld = $p.PivotFields($field); $fld.Orientation = 1; $fld.Position = 1; return $fld }
    $sum = -4157; $cnt = -4112

    # KPI pivot (feeds the six KPI cards)
    $ptKPI = New-Pivot 'ptKPI' 'B9' 'KPI totals (GETPIVOTDATA source for KPI cards)'
    [void](Add-Val $ptKPI 'Net Revenue' 'Revenue (AZN)' $sum $F.Money0)
    [void](Add-Val $ptKPI 'Profit' 'Profit (AZN)' $sum $F.Money0)
    [void](Add-Val $ptKPI 'Order ID' 'Orders (#)' $cnt $F.Int)
    [void](Add-Val $ptKPI 'Quantity' 'Units (#)' $sum $F.Int)
    [void](Add-Val $ptKPI 'Gross Sales' 'Gross Sales (AZN)' $sum $F.Money0)
    [void](Add-Val $ptKPI 'Discount Amount' 'Discounts (AZN)' $sum $F.Money0)

    # Monthly trend
    $ptMonth = New-Pivot 'ptMonthly' 'B17' 'Monthly net revenue & profit'
    $rf = Add-Row $ptMonth 'Month Start'
    [void](Add-Val $ptMonth 'Net Revenue' 'Revenue (AZN)' $sum $F.Money0); [void](Add-Val $ptMonth 'Profit' 'Profit (AZN)' $sum $F.Money0)
    $ptMonth.ColumnGrand = $true

    # Region
    $ptRegion = New-Pivot 'ptRegion' 'F17' 'Net revenue by region'
    $rf = Add-Row $ptRegion 'Region'; [void](Add-Val $ptRegion 'Net Revenue' 'Revenue (AZN)' $sum $F.Money0)
    $rf.AutoSort(2, 'Revenue (AZN)')

    # Category
    $ptCat = New-Pivot 'ptCategory' 'I17' 'Net revenue & profit by category'
    $rf = Add-Row $ptCat 'Category'; [void](Add-Val $ptCat 'Net Revenue' 'Revenue (AZN)' $sum $F.Money0); [void](Add-Val $ptCat 'Profit' 'Profit (AZN)' $sum $F.Money0)
    $rf.AutoSort(2, 'Revenue (AZN)')

    # Top 10 products
    $ptTop = New-Pivot 'ptTop10' 'M17' 'Top 10 products by net revenue (Top 10 filter)'
    $rf = Add-Row $ptTop 'Product Name'; $dTop = Add-Val $ptTop 'Net Revenue' 'Revenue (AZN)' $sum $F.Money0
    [void]$rf.PivotFilters.Add2(1, $dTop, 10); $rf.AutoSort(2, 'Revenue (AZN)')

    # Sales channel
    $ptChan = New-Pivot 'ptChannel' 'P17' 'Net revenue by sales channel'
    $rf = Add-Row $ptChan 'Sales Channel'; [void](Add-Val $ptChan 'Net Revenue' 'Revenue (AZN)' $sum $F.Money0); [void](Add-Val $ptChan 'Profit' 'Profit (AZN)' $sum $F.Money0)
    $rf.AutoSort(2, 'Revenue (AZN)')

    # Region x Category matrix (exploration)
    $ptMx = New-Pivot 'ptRegionCategory' 'B49' 'Exploration: region x category matrix (net revenue)'
    $rf = Add-Row $ptMx 'Region'; $cf = $ptMx.PivotFields('Category'); $cf.Orientation = 2
    [void](Add-Val $ptMx 'Net Revenue' 'Revenue (AZN)' $sum $F.Money0); $rf.AutoSort(2, 'Revenue (AZN)')

    $pws.Columns.Item(1).ColumnWidth = [double](2)
    foreach ($k in 2..22) { $pws.Columns.Item($k).ColumnWidth = [double](14 )}
    foreach ($k in 5, 8, 12, 15) { $pws.Columns.Item($k).ColumnWidth = [double](3 )}
    $pws.Columns.Item(13).ColumnWidth = [double](30); $pws.Columns.Item(6).ColumnWidth = [double](18)
    $pws.Range('B4').Value2 = 'Do not move these PivotTables: dashboard KPI formulas use GETPIVOTDATA on ptKPI (B9) and the PivotCharts are bound to the tables below. All pivots are filtered to Order Status = Completed.'
    $pws.Range('B4').Font.Size = 9; $pws.Range('B4').Font.Italic = $true; $pws.Range('B4').Font.Color = $C.Muted
    $Pivots = @($ptKPI, $ptMonth, $ptRegion, $ptCat, $ptTop, $ptChan, $ptMx)
    "PivotTables: " + (($Pivots | ForEach-Object { $_.Name + '@' + $_.TableRange1.Address($false, $false) }) -join ', ')

    . (Join-Path $PSScriptRoot '14b_dashboard.ps1')

    $wb.Save(); 'Pivots + dashboard built.'
}
finally { Close-Excel $xl $wb }
