# =====================================================================
#  16_build_readme.ps1 - README sheet: purpose, navigation, data dictionary,
#  KPI definitions, assumptions.
# =====================================================================
. (Join-Path $PSScriptRoot '10_helpers.ps1')
$xl = Open-Excel
try {
    $wb = $xl.Workbooks.Open($WorkbookPath)
    $ws = Get-Sheet $wb 'README'; $ws.Cells.Clear() | Out-Null; Set-SheetBase $ws '0B1F3A'
    foreach ($h in @($ws.Hyperlinks)) { $h.Delete() }
    Set-Title $ws 'Sales Performance & Business Intelligence Dashboard' 'Caspian Lane Retail (fictional omnichannel retailer, Azerbaijan)  |  10,150 raw transactions, Jan 2024 - Dec 2025  |  Excel 2024 / Microsoft 365' 5
    $w = @{ 1 = 2; 2 = 26; 3 = 64; 4 = 46; 5 = 16 }; foreach ($k in $w.Keys) { $ws.Columns.Item($k).ColumnWidth = [double]$w[$k] }
    function Para([int]$row, [string]$text, [int]$size = 10) { $c = $ws.Cells.Item($row, 2); $c.Value2 = $text; $c.Font.Size = $size; $c.WrapText = $false; return $row + 1 }

    Set-Section $ws 5 2 4 'Business problem'
    $r = 6
    $r = Para $r 'Management of Caspian Lane Retail (12 cities, 4 sales channels, 44 products in 5 categories) wants to know where revenue and profit come from, how discounts affect'
    $r = Para $r 'profitability, which channels, regions and customers matter most, and what to do next. The raw export from the POS / e-commerce systems is messy and cannot be used as is.'
    $r = Para $r 'This workbook cleans the data (Power Query + formula checks), analyses it (formulas + PivotTables) and presents a slicer-driven dashboard and 9 data-backed recommendations.'

    Set-Section $ws ($r + 1) 2 4 'How to use'
    $r += 2
    $steps = @(
        '1.  Sales Dashboard - management view. Use the Year toggle (top right) and the Sales Channel / Category / Region slicers; every KPI card and chart updates.',
        '2.  Business Insights - executive summary, top 5 priorities and 9 insights (what happened / evidence / why it matters / action) with live check formulas.',
        '3.  Analysis - detailed tables. Change "Order status in scope" (C5) to profile returned or cancelled orders; pick any product in the scorecard (I8).',
        '4.  Data Quality - 29 automated raw-vs-clean checks (all PASS) and a formula cleaning workbench; Raw Data stays untouched (sheet protected, no password).',
        '5.  Refresh after the source changes: Data > Refresh All (runs Power Query qCleanSales, then the PivotTables).'
    )
    foreach ($s in $steps) { $r = Para $r $s }

    Set-Section $ws ($r + 1) 2 4 'Workbook map'
    $r += 2; $hr = Put $ws $r 2 (To-2D @(, @('Sheet', 'Purpose', 'Main techniques', 'Go to')) 4); Set-HeaderStyle $hr
    $map = @(
        @('Raw Data', 'Untouched source export (tblRaw, 10,150 rows) incl. duplicates, blanks, mixed date formats, invalid values.', 'Excel Table, sheet protection'),
        @('Clean Data', 'Analysis-ready table tblClean (9,986 rows): Power Query output + 15 calculated columns.', 'Power Query (M), structured references, IF / nested IF / AND / OR, YEAR, MONTH, TEXT, DATE'),
        @('Data Quality', 'Live data-quality report: 29 checks raw vs clean, missing-value profile, formula cleaning workbench.', 'COUNTIFS, SUMPRODUCT, UNIQUE, XLOOKUP, EXACT, TRIM, CLEAN, PROPER, LEFT / MID / RIGHT, FORMULATEXT'),
        @('Analysis', 'Headline KPIs, monthly trend, regions, cities, categories, products, discounts, channels, payments, customers, demographics.', 'SUMIFS, COUNTIFS, AVERAGEIFS, XLOOKUP, INDEX/MATCH, UNIQUE, FILTER, SORT / SORTBY, LET, TAKE, conditional formatting'),
        @('Sales Dashboard', 'One-screen management dashboard: 6 KPI cards, 5 PivotCharts, Year toggle + 3 slicers.', 'PivotCharts, slicers, GETPIVOTDATA, custom slicer style'),
        @('Business Insights', 'Executive summary, priorities and 9 insights with live check formulas.', 'Narrative from calculated results, LET / SUMIFS checks'),
        @('Pivot Analysis', 'PivotTable engine (7 PivotTables on one PivotCache) feeding the dashboard.', 'PivotTables, Top-10 filter, page filters, slicer connections'),
        @('Lookups', 'Master data: product master, city -> region, city spelling map; data-validation list.', 'Excel Tables, defined names')
    )
    for ($i = 0; $i -lt $map.Count; $i++) {
        $rr = $r + 1 + $i; $ws.Cells.Item($rr, 2).Value2 = $map[$i][0]; $ws.Cells.Item($rr, 3).Value2 = $map[$i][1]; $ws.Cells.Item($rr, 4).Value2 = $map[$i][2]
        [void]$ws.Hyperlinks.Add($ws.Cells.Item($rr, 5), '', "'$($map[$i][0])'!A1", "Open $($map[$i][0])", 'Open ->')
    }
    $body = Rg $ws ($r + 1) 2 ($r + $map.Count) 5; Set-BodyStyle $body; $body.WrapText = $true; $body.VerticalAlignment = -4108
    (Rg $ws ($r + 1) 2 ($r + $map.Count) 2).Font.Bold = $true; (Rg $ws ($r + 1) 4 ($r + $map.Count) 4).Font.Size = 9
    $body.Rows.AutoFit() | Out-Null
    $r += $map.Count + 2

    Set-Section $ws $r 2 4 'KPI definitions'
    $r++; $hr = Put $ws $r 2 (To-2D @(, @('KPI', 'Definition', 'Excel logic', '')) 4); Set-HeaderStyle $hr
    $kpis = @(
        @('Net revenue', 'Quantity x unit price x (1 - discount), completed orders only', 'SUMIFS(tblClean[Net Revenue], ..., [Order Status], "Completed")'),
        @('Gross profit', 'Net revenue - quantity x unit cost (no operating costs)', 'SUMIFS(tblClean[Profit], ...)'),
        @('Profit margin', 'Gross profit / net revenue', 'profit / revenue (never an average of row margins)'),
        @('Orders', 'Number of completed orders (1 row = 1 order line)', 'COUNTIFS(...)'),
        @('Average order value', 'Net revenue / orders', 'AVERAGEIFS(tblClean[Net Revenue], ...)'),
        @('Average discount', 'Discount amount / gross sales (weighted)', 'SUMIFS(Discount Amount) / SUMIFS(Gross Sales)'),
        @('Return / cancellation rate', 'Returned (cancelled) orders / all orders of the segment', 'COUNTIFS(..., "Returned") / COUNTIFS(...)'),
        @('Active customers', 'Distinct customers with at least one completed order', 'ROWS(UNIQUE(FILTER(tblClean[Customer ID], ...)))')
    )
    for ($i = 0; $i -lt $kpis.Count; $i++) { $rr = $r + 1 + $i; for ($j = 0; $j -lt 3; $j++) { $ws.Cells.Item($rr, 2 + $j).Value2 = $kpis[$i][$j] } }
    $body = Rg $ws ($r + 1) 2 ($r + $kpis.Count) 4; Set-BodyStyle $body; (Rg $ws ($r + 1) 2 ($r + $kpis.Count) 2).Font.Bold = $true
    $f9 = (Rg $ws ($r + 1) 4 ($r + $kpis.Count) 4).Font; $f9.Name = 'Consolas'; $f9.Size = 8.5; $f9.Color = $C.Navy3
    $r += $kpis.Count + 2

    Set-Section $ws $r 2 4 'Data dictionary - tblClean'
    $r++; $hr = Put $ws $r 2 (To-2D @(, @('Column', 'Description', 'Source / rule', '')) 4); Set-HeaderStyle $hr
    $dict = @(
        @('Order ID', 'Unique order line id ORD-yyyy-nnnnn (year encoded in characters 5-8)', 'Loaded (Power Query)'),
        @('Order Date', 'Order date (mixed text / timestamps in raw parsed to a real date)', 'Loaded - fnDate, year typos fixed from Order ID'),
        @('Customer ID / Name', 'Customer key and full name', 'Loaded - TRIM/CLEAN/PROPER, blanks recovered from the same Customer ID'),
        @('Gender / Age', 'Male, Female, Unknown / age 18-85', 'Loaded - codes standardised, invalid ages removed then recovered'),
        @('City / Region', 'Standard city and economic region', 'Loaded - tblCityMap + tblCities (raw Region ignored)'),
        @('Product ID / Name / Category / Subcategory', 'Product attributes', 'Loaded - taken from tblProducts by Product ID'),
        @('Quantity / Unit Price / Unit Cost', 'Units and per-unit price and cost in AZN', 'Loaded - missing or zero price/cost from tblProducts; qty <= 0 rows removed'),
        @('Discount', 'Discount rate 0-30%', 'Loaded - "15" -> 15%, blank -> 0%'),
        @('Sales Channel / Payment Method / Order Status', 'In-Store, Website, Mobile App, Marketplace / 6 payment methods / Completed, Returned, Cancelled', 'Loaded - mapping tables, blanks -> "Unknown"'),
        @('Gross Sales, Discount Amount, Net Revenue', 'Quantity x price; gross x discount (rounded 0.01); gross - discount', 'Calculated column (formula)'),
        @('Total Cost, Profit, Profit Margin', 'Quantity x cost; net revenue - cost; profit / revenue', 'Calculated column (formula, IFERROR)'),
        @('Year, Month, Month Start, Year-Month, Quarter', 'Date parts used by pivots and SUMIFS', 'Calculated - YEAR, MONTH, DATE, TEXT, ROUNDUP'),
        @('Age Group, Discount Band, Order Size', 'Segmentation buckets', 'Calculated - nested IF'),
        @('Campaign Period', 'Year-End Sale (22 Nov-2 Dec, 15-31 Dec), Novruz Campaign (10-20 Mar), Regular', 'Calculated - IF with AND / OR')
    )
    for ($i = 0; $i -lt $dict.Count; $i++) { $rr = $r + 1 + $i; for ($j = 0; $j -lt 3; $j++) { $ws.Cells.Item($rr, 2 + $j).Value2 = $dict[$i][$j] } }
    $body = Rg $ws ($r + 1) 2 ($r + $dict.Count) 4; Set-BodyStyle $body; $body.WrapText = $true; $body.VerticalAlignment = -4108
    (Rg $ws ($r + 1) 2 ($r + $dict.Count) 2).Font.Bold = $true; $body.Rows.AutoFit() | Out-Null
    $r += $dict.Count + 2

    Set-Section $ws $r 2 4 'Assumptions & limitations'
    $r++
    $as = @(
        'Data are synthetic (generated with a fixed random seed) for a fictional company; patterns are realistic but no real business is described.',
        'Revenue KPIs use completed orders only; returned and cancelled orders are reported as rates. Gross profit excludes operating costs, delivery and marketplace fees.',
        'Blank discounts were set to 0% (55 rows) - this slightly overstates revenue. Values that could not be recovered are labelled "Unknown" rather than guessed.',
        'List prices and unit costs are constant over the two years (no price changes modelled).',
        'Locale note: on Azerbaijani/Turkish regional settings PROPER/LOWER treat I and i differently; the Power Query step fixes the culture to en-US.'
    )
    foreach ($a in $as) { $r = Para $r ('-  ' + $a) 9.5 }
    $ws.Activate(); $xl.ActiveWindow.Zoom = 90; $xl.ActiveWindow.ScrollRow = 1; $ws.Range('A1').Select() | Out-Null
    $wb.Save(); 'README sheet built.'
}
finally { Close-Excel $xl $wb }
