# =====================================================================
#  11_build_data.ps1 - creates the workbook, styles, Lookups, Raw Data,
#  and Clean Data (Power Query qCleanSales + calculated columns)
# =====================================================================
. (Join-Path $PSScriptRoot '10_helpers.ps1')
$M = [Reflection.Missing]::Value
$xl = Open-Excel
try {
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item(2).Delete() }
    $names = 'README', 'Raw Data', 'Clean Data', 'Data Quality', 'Analysis', 'Sales Dashboard', 'Business Insights', 'Pivot Analysis', 'Lookups'
    $wb.Worksheets.Item(1).Name = $names[0]
    for ($i = 1; $i -lt $names.Count; $i++) { $s = $wb.Worksheets.Add($M, $wb.Worksheets.Item($wb.Worksheets.Count)); $s.Name = $names[$i] }
    $st = $wb.Styles.Item('Normal'); $st.Font.Name = $Font; $st.Font.Size = 10

    # ---- custom table style (navy header, subtle blue banding) ----------------------
    $ts = $wb.TableStyles.Add('CL Navy'); $ts.ShowAsAvailableTableStyle = $true
    $h = $ts.TableStyleElements.Item(1); $h.Interior.Color = $C.Navy; $h.Font.Color = $C.White; $h.Font.Bold = $true
    $s1 = $ts.TableStyleElements.Item(5); $s1.Interior.Color = $C.Blue5
    $wt = $ts.TableStyleElements.Item(0); $b = $wt.Borders.Item(12); $b.LineStyle = 1; $b.Color = $C.Border
    $b = $wt.Borders.Item(9); $b.LineStyle = 1; $b.Color = $C.Blue3
    $wb.DefaultTableStyle = 'CL Navy'

    # ---- Lookups ----------------------------------------------------------------------
    $ws = Get-Sheet $wb 'Lookups'; Set-SheetBase $ws '6B7280'
    Set-Title $ws 'Lookups & Master Data' 'Reference tables used by Power Query, XLOOKUP / INDEX-MATCH formulas and data validation lists. Edit here, then Data > Refresh All.' 13
    $pm = Import-Csv (Join-Path $Root 'data\product_master.csv') -Encoding UTF8
    $rows = @(, @('Product ID', 'Product Name', 'Category', 'Subcategory', 'List Price', 'Unit Cost', 'Unit Margin %'))
    foreach ($p in $pm) { $rows += , @($p.'Product ID', $p.'Product Name', $p.Category, $p.Subcategory, [double]::Parse($p.'List Price', $inv), [double]::Parse($p.'Unit Cost', $inv), $null) }
    Set-Section $ws 4 1 7 'Product master (44 SKUs)'
    $r = Put $ws 5 1 (To-2D $rows 7); $lo = New-Table $ws $r 'tblProducts'
    $lo.ListColumns.Item('Unit Margin %').DataBodyRange.Formula = '=IFERROR(1-[@[Unit Cost]]/[@[List Price]],0)'
    $lo.ListColumns.Item('List Price').DataBodyRange.NumberFormat = $F.Money
    $lo.ListColumns.Item('Unit Cost').DataBodyRange.NumberFormat = $F.Money
    $lo.ListColumns.Item('Unit Margin %').DataBodyRange.NumberFormat = $F.Pct

    $cr = Import-Csv (Join-Path $Root 'data\city_reference.csv') -Encoding UTF8
    $rows = @(, @('City', 'Region')); foreach ($x in $cr) { $rows += , @($x.City, $x.Region) }
    Set-Section $ws 4 9 2 'City -> region'
    $r = Put $ws 5 9 (To-2D $rows 2); [void](New-Table $ws $r 'tblCities')

    $cm = Import-Csv (Join-Path $Root 'data\city_mapping.csv') -Encoding UTF8
    $rows = @(, @('City Key (trimmed, lower-case)', 'Standard City')); foreach ($x in $cm) { $rows += , @($x.'City Key (trimmed, lower-case)', $x.'Standard City') }
    Set-Section $ws 4 12 2 'City spelling map'
    $r = Put $ws 5 12 (To-2D $rows 2); [void](New-Table $ws $r 'tblCityMap')
    $ws.Columns.Item('A:M').AutoFit() | Out-Null
    $ws.Columns.Item(8).ColumnWidth = 3; $ws.Columns.Item(11).ColumnWidth = 3; $ws.Columns.Item(12).ColumnWidth = 30
    $wb.Names.Add('lstProductID', '=tblProducts[Product ID]') | Out-Null

    # ---- Raw Data (exact load of sales_dataset.csv; Excel-style type detection) -------
    $ws = Get-Sheet $wb 'Raw Data'; Set-SheetBase $ws 'B03A2E'
    $raw = Import-Csv (Join-Path $Root 'sales_dataset.csv') -Encoding UTF8
    $cols = @('Order ID', 'Order Date', 'Customer ID', 'Customer Name', 'Gender', 'Age', 'City', 'Region', 'Product ID', 'Product Name', 'Category', 'Subcategory', 'Quantity', 'Unit Price', 'Unit Cost', 'Discount', 'Sales Channel', 'Payment Method', 'Order Status')
    $numeric = @{ 'Age' = 1; 'Quantity' = 1; 'Unit Price' = 1; 'Unit Cost' = 1; 'Discount' = 1 }
    $a = New-Object 'object[,]' ($raw.Count + 1), $cols.Count
    for ($j = 0; $j -lt $cols.Count; $j++) { $a[0, $j] = $cols[$j] }
    $styles = [Globalization.DateTimeStyles]::None
    for ($i = 0; $i -lt $raw.Count; $i++) {
        $rw = $raw[$i]
        for ($j = 0; $j -lt $cols.Count; $j++) {
            $v = [string]$rw.($cols[$j]); $out = $null
            if ($v -eq '') { $out = $null }
            elseif ($cols[$j] -eq 'Order Date') {
                $dt = [datetime]::MinValue
                if ([datetime]::TryParseExact($v, [string[]]@('yyyy-MM-dd', 'yyyy-MM-dd HH:mm:ss'), $inv, $styles, [ref]$dt)) { $out = $dt.ToOADate() } else { $out = "'" + $v }
            }
            elseif ($numeric.ContainsKey($cols[$j])) { $d = 0.0; if ([double]::TryParse($v, [Globalization.NumberStyles]::Float, $inv, [ref]$d)) { $out = $d } else { $out = [string]$v } }
            else { $out = [string]$v }
            $a[($i + 1), $j] = $out
        }
    }
    Set-Title $ws 'Raw Data - source export (untouched)' ("Exactly as exported from the POS / e-commerce systems: {0:N0} rows incl. duplicates, blanks, mixed date formats and invalid values. Sheet is protected (no password) - never edit; all fixes happen in Power Query." -f $raw.Count) 19
    $r = Put $ws 4 1 $a; $lo = New-Table $ws $r 'tblRaw' 'TableStyleLight1'
    $lo.ListColumns.Item('Order Date').DataBodyRange.NumberFormat = (NF 'yyyy-mm-dd;@')
    $lo.ListColumns.Item('Order Date').DataBodyRange.HorizontalAlignment = -4131
    $hdr = $lo.HeaderRowRange; $hdr.Interior.Color = $C.Red; $hdr.Font.Color = $C.White; $hdr.Font.Bold = $true
    $ws.Columns.Item('A:S').ColumnWidth = 15; $ws.Columns.Item(4).ColumnWidth = 22; $ws.Columns.Item(10).ColumnWidth = 30
    $ws.Activate(); $xl.ActiveWindow.SplitRow = 4; $xl.ActiveWindow.SplitColumn = 0; $xl.ActiveWindow.FreezePanes = $true

    # ---- Clean Data via Power Query -----------------------------------------------------
    $mcode = [IO.File]::ReadAllText((Join-Path $Root 'power_query_cleaning.m'), [Text.Encoding]::UTF8)
    [void]$wb.Queries.Add('qCleanSales', $mcode, 'Cleans tblRaw: trim/clean/proper, standardises cities/channels/status, fixes dates & numbers, recovers missing values, removes invalid rows and duplicates.')
    $ws = Get-Sheet $wb 'Clean Data'; Set-SheetBase $ws '2E7D5B'
    $conn = 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=qCleanSales;Extended Properties=""'
    $lo = $ws.ListObjects.Add(0, $conn, $true, 1, $ws.Range('A4'))
    $qt = $lo.QueryTable; $qt.CommandType = 2; $qt.CommandText = 'SELECT * FROM [qCleanSales]'
    # optional QueryTable settings - some are read-only for table-based queries, so set each defensively
    foreach ($kv in @(@('PreserveFormatting', $true), @('RefreshOnFileOpen', $false), @('BackgroundQuery', $false), @('AdjustColumnWidth', $false), @('PreserveColumnInfo', $true))) {
        try { $qt.($kv[0]) = $kv[1] } catch { "  (QueryTable.$($kv[0]) not settable - skipped)" }
    }
    $sw = [Diagnostics.Stopwatch]::StartNew(); [void]$qt.Refresh($false); "Power Query refresh: {0:N1}s, rows = {1}" -f $sw.Elapsed.TotalSeconds, $lo.ListRows.Count
    $lo.Name = 'tblClean'; $lo.TableStyle = 'CL Navy'

    $calc = [ordered]@{
        'Gross Sales'     = '=[@Quantity]*[@[Unit Price]]'
        'Discount Amount' = '=ROUND([@[Gross Sales]]*[@Discount],2)'
        'Net Revenue'     = '=[@[Gross Sales]]-[@[Discount Amount]]'
        'Total Cost'      = '=[@Quantity]*[@[Unit Cost]]'
        'Profit'          = '=[@[Net Revenue]]-[@[Total Cost]]'
        'Profit Margin'   = '=IFERROR([@Profit]/[@[Net Revenue]],0)'
        'Year'            = '=YEAR([@[Order Date]])'
        'Month'           = '=MONTH([@[Order Date]])'
        'Month Start'     = '=DATE([@Year],[@Month],1)'
        'Year-Month'      = '=[@Year]&"-"&TEXT([@Month],"00")'
        'Quarter'         = '="Q"&ROUNDUP([@Month]/3,0)'
        'Age Group'       = '=IF([@Age]="","Unknown",IF([@Age]<25,"18-24",IF([@Age]<35,"25-34",IF([@Age]<45,"35-44",IF([@Age]<55,"45-54","55+")))))'
        'Discount Band'   = '=IF([@Discount]=0,"0% (none)",IF([@Discount]<=0.1,"1-10%",IF([@Discount]<=0.2,"11-20%","21-30%")))'
        'Order Size'      = '=IF([@[Net Revenue]]>=1500,"Large (1,500+)",IF([@[Net Revenue]]>=300,"Medium (300-1,499)","Small (<300)"))'
        'Campaign Period' = '=IF(OR(AND([@Month]=11,DAY([@[Order Date]])>=22),AND([@Month]=12,OR(DAY([@[Order Date]])<=2,DAY([@[Order Date]])>=15))),"Year-End Sale",IF(AND([@Month]=3,DAY([@[Order Date]])>=10,DAY([@[Order Date]])<=20),"Novruz Campaign","Regular"))'
    }
    foreach ($k in $calc.Keys) { $lc = $lo.ListColumns.Add(); $lc.Name = $k; $lc.DataBodyRange.Formula = $calc[$k] }
    $fmt = @{ 'Order Date' = $F.Date; 'Unit Price' = $F.Money; 'Unit Cost' = $F.Money; 'Discount' = $F.Pct0; 'Age' = '0'; 'Quantity' = '0'
        'Gross Sales' = $F.Money; 'Discount Amount' = $F.Money; 'Net Revenue' = $F.Money; 'Total Cost' = $F.Money; 'Profit' = (NF '#,##0.00;[Red]-#,##0.00')
        'Profit Margin' = $F.Pct; 'Year' = '0'; 'Month' = '0'; 'Month Start' = $F.Month }
    foreach ($k in $fmt.Keys) { $lo.ListColumns.Item($k).DataBodyRange.NumberFormat = $fmt[$k] }
    # visually separate calculated columns (formula columns) from loaded columns
    $first = $lo.ListColumns.Item('Gross Sales').Index
    (Rg $ws 4 $first 4 $lo.ListColumns.Count).Interior.Color = $C.Blue2
    Set-Title $ws 'Clean Data - analysis-ready dataset' ("Output of Power Query qCleanSales (columns A-S, refresh with Data > Refresh All) + 15 Excel calculated columns (blue headers, structured-reference formulas). 1 row = 1 order line.") 34
    $ws.Columns.Item('A:AH').ColumnWidth = 14; $ws.Columns.Item(4).ColumnWidth = 22; $ws.Columns.Item(10).ColumnWidth = 30
    $ws.Activate(); $xl.ActiveWindow.SplitRow = 4; $xl.ActiveWindow.SplitColumn = 1; $xl.ActiveWindow.FreezePanes = $true

    $xl.Calculate()
    $wb.SaveAs($WorkbookPath, 51)
    "Saved $WorkbookPath"
}
finally { Close-Excel $xl $wb }
