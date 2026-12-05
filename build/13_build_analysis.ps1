# =====================================================================
#  13_build_analysis.ps1 - Analysis sheet (formula-driven, fully live)
#  Part 1: scope selector, headline KPIs, product scorecard, monthly,
#          regions, cities, categories, subcategories, products.
#  Part 2 (13b): discounts, channels, payments, customers, demographics.
# =====================================================================
. (Join-Path $PSScriptRoot '10_helpers.ps1')
$MS = [Reflection.Missing]::Value
$xl = Open-Excel
try {
    $wb = $xl.Workbooks.Open($WorkbookPath)
    $ws = Get-Sheet $wb 'Analysis'; $ws.Cells.Clear() | Out-Null; Set-SheetBase $ws '1F4E79'
    foreach ($o in @($ws.ChartObjects())) { $o.Delete() }
    Set-Title $ws 'Analysis - Sales, Profit, Product & Customer Performance' 'All tables are live formulas over tblClean (SUMIFS, COUNTIFS, AVERAGEIFS, XLOOKUP, INDEX/MATCH, UNIQUE, FILTER, SORTBY, LET, TAKE). Amounts in AZN.' 12
    $ws.Columns.Item(1).ColumnWidth = 2; $ws.Columns.Item(2).ColumnWidth = 36
    foreach ($k in 3..12) { $ws.Columns.Item($k).ColumnWidth = 13.5 }
    $S = 'tblClean[Order Status],$C$5'      # status scope criterion used everywhere

    # ---------- helpers local to this sheet ----------
    function Hdr([int]$row, [int]$col, [string[]]$labels) { $h = Put $ws $row $col (To-2D @(, $labels) $labels.Count); Set-HeaderStyle $h }
    function SetCol([int]$r1, [int]$r2, [int]$col, [string]$formula) { (Rg $ws $r1 $col $r2 $col).Formula2 = $formula }
    function NFm([int]$r1, [int]$r2, [int]$c1, [int]$c2, [string]$fmt) { (Rg $ws $r1 $c1 $r2 $c2).NumberFormat = $fmt }
    function Body([int]$r1, [int]$r2, [int]$c1, [int]$c2) { Set-BodyStyle (Rg $ws $r1 $c1 $r2 $c2) }
    function Bar([int]$r1, [int]$r2, [int]$col) { $d = (Rg $ws $r1 $col $r2 $col).FormatConditions.AddDatabar(); $d.BarColor.Color = $C.Blue3; $d.BarFillType = 0 }
    function Scale3([int]$r1, [int]$r2, [int]$c1, [int]$c2, [bool]$zeroMid = $false) {
        $cs = (Rg $ws $r1 $c1 $r2 $c2).FormatConditions.AddColorScale(3)
        $cs.ColorScaleCriteria.Item(1).Type = 1; $cs.ColorScaleCriteria.Item(1).FormatColor.Color = (Hex 'F4C7C0')
        if ($zeroMid) { $cs.ColorScaleCriteria.Item(2).Type = 0; $cs.ColorScaleCriteria.Item(2).Value = 0 } else { $cs.ColorScaleCriteria.Item(2).Type = 5; $cs.ColorScaleCriteria.Item(2).Value = 50 }
        $cs.ColorScaleCriteria.Item(2).FormatColor.Color = $C.White
        $cs.ColorScaleCriteria.Item(3).Type = 2; $cs.ColorScaleCriteria.Item(3).FormatColor.Color = (Hex 'BFDCC9')
    }
    function Total([int]$row, [int]$c1, [int]$c2) { $t = Rg $ws $row $c1 $row $c2; $t.Font.Bold = $true; $t.Interior.Color = $C.Blue4; $b = $t.Borders.Item(8); $b.LineStyle = 1; $b.Color = $C.Navy }

    # ---------- scope selector + contents ----------
    $ws.Range('B5').Value2 = 'Order status in scope'; $ws.Range('B5').Font.Bold = $true
    $sc = $ws.Range('C5'); $sc.Value2 = 'Completed'; $sc.Interior.Color = (Hex 'FFF6D5'); $sc.Font.Bold = $true; $sc.Font.Color = $C.Blue
    $bd = $sc.Borders; $bd.LineStyle = 1; $bd.Color = $C.Amber
    [void]$sc.Validation.Add(3, 1, 1, (LF 'Completed,Returned,Cancelled'))
    $ws.Range('D5').Value2 = '<- input (drop-down). Completed = recognised revenue; switch to Returned / Cancelled to profile lost sales.'; $ws.Range('D5').Font.Size = 9; $ws.Range('D5').Font.Color = $C.Muted
    $ws.Rows.Item(5).RowHeight = 22

    # ---------- A. Headline KPIs (rows 8-20) ----------
    Set-Section $ws 7 2 5 'A. Headline performance'
    $ws.Range('B8').Value2 = 'Metric'; $ws.Range('C8').Formula = '2024'; $ws.Range('D8').Formula = '2025'; $ws.Range('E8').Value2 = 'Total'; $ws.Range('F8').Value2 = 'YoY change'
    Set-HeaderStyle $ws.Range('B8:F8'); $ws.Range('C8:D8').NumberFormat = '0'
    $kpi = @(
        @('Net revenue (AZN)', "=SUMIFS(tblClean[Net Revenue],tblClean[Year],C`$8,$S)", "=SUMIFS(tblClean[Net Revenue],$S)", 'g', $F.Money0),
        @('Gross profit (AZN)', "=SUMIFS(tblClean[Profit],tblClean[Year],C`$8,$S)", "=SUMIFS(tblClean[Profit],$S)", 'g', $F.Money0),
        @('Profit margin', '=IFERROR(C10/C9,0)', '=IFERROR(E10/E9,0)', 'pp', $F.Pct),
        @('Orders', "=COUNTIFS(tblClean[Year],C`$8,$S)", "=COUNTIFS($S)", 'g', $F.Int),
        @('Units sold', "=SUMIFS(tblClean[Quantity],tblClean[Year],C`$8,$S)", "=SUMIFS(tblClean[Quantity],$S)", 'g', $F.Int),
        @('Average order value (AVERAGEIFS)', "=IFERROR(AVERAGEIFS(tblClean[Net Revenue],tblClean[Year],C`$8,$S),0)", "=IFERROR(AVERAGEIFS(tblClean[Net Revenue],$S),0)", 'g', $F.Money),
        @('Average discount (weighted)', "=IFERROR(SUMIFS(tblClean[Discount Amount],tblClean[Year],C`$8,$S)/SUMIFS(tblClean[Gross Sales],tblClean[Year],C`$8,$S),0)", "=IFERROR(SUMIFS(tblClean[Discount Amount],$S)/SUMIFS(tblClean[Gross Sales],$S),0)", 'pp', $F.Pct),
        @('Active customers (UNIQUE + FILTER)', "=IFERROR(ROWS(UNIQUE(FILTER(tblClean[Customer ID],(tblClean[Year]=C`$8)*(tblClean[Order Status]=`$C`$5)))),0)", "=IFERROR(ROWS(UNIQUE(FILTER(tblClean[Customer ID],tblClean[Order Status]=`$C`$5))),0)", 'g', $F.Int),
        @('Revenue per customer (AZN)', '=IFERROR(C9/C16,0)', '=IFERROR(E9/E16,0)', 'g', $F.Money),
        @('Return rate (share of all orders)', '=IFERROR(COUNTIFS(tblClean[Year],C$8,tblClean[Order Status],"Returned")/COUNTIFS(tblClean[Year],C$8),0)', '=IFERROR(COUNTIF(tblClean[Order Status],"Returned")/ROWS(tblClean[Order ID]),0)', 'pp', $F.Pct),
        @('Cancellation rate (share of all orders)', '=IFERROR(COUNTIFS(tblClean[Year],C$8,tblClean[Order Status],"Cancelled")/COUNTIFS(tblClean[Year],C$8),0)', '=IFERROR(COUNTIF(tblClean[Order Status],"Cancelled")/ROWS(tblClean[Order ID]),0)', 'pp', $F.Pct)
    )
    for ($i = 0; $i -lt $kpi.Count; $i++) {
        $r = 9 + $i; $k = $kpi[$i]
        $ws.Cells.Item($r, 2).Value2 = $k[0]
        (Rg $ws $r 3 $r 4).Formula2 = $k[1]; $ws.Cells.Item($r, 5).Formula2 = $k[2]
        if ($k[3] -eq 'g') { $ws.Cells.Item($r, 6).Formula2 = "=IFERROR(D$r/C$r-1,`"`")"; $ws.Cells.Item($r, 6).NumberFormat = (NF '+0.0%;-0.0%;0.0%') }
        else { $ws.Cells.Item($r, 6).Formula2 = "=(D$r-C$r)*100"; $ws.Cells.Item($r, 6).NumberFormat = (NF '+0.0" pp";-0.0" pp";0.0" pp"') }
        NFm $r $r 3 5 $k[4]
    }
    Body 9 19 2 6; $ws.Range('E9:E19').Font.Bold = $true
    foreach ($rr in 9..19) { try { $ws.Cells.Item($rr, 6).Errors.Item(4).Ignore = $true } catch { } }   # mixed % / pp rows are intentional
    $p = $ws.Range('F9:F19').FormatConditions.Add(1, 6, '=0'); $p.Font.Color = $C.Red
    $p = $ws.Range('F9:F19').FormatConditions.Add(1, 5, '=0'); $p.Font.Color = $C.Green

    # ---------- Product scorecard (interactive INDEX/MATCH + XLOOKUP), H7:K20 ----------
    Set-Section $ws 7 8 5 'Product scorecard (pick a Product ID)'
    $ws.Range('H8').Value2 = 'Product ID'; $pc = $ws.Range('I8'); $pc.Value2 = 'EL-MP-001'; $pc.Interior.Color = (Hex 'FFF6D5'); $pc.Font.Bold = $true; $pc.Font.Color = $C.Blue
    $bd = $pc.Borders; $bd.LineStyle = 1; $bd.Color = $C.Amber; [void]$pc.Validation.Add(3, 1, 1, '=lstProductID')
    $sc2 = @(
        @('Product name (INDEX/MATCH)', '=INDEX(tblProducts[Product Name],MATCH($I$8,tblProducts[Product ID],0))', '@'),
        @('Category (XLOOKUP)', '=XLOOKUP($I$8,tblProducts[Product ID],tblProducts[Category],"not found")', '@'),
        @('Subcategory', '=XLOOKUP($I$8,tblProducts[Product ID],tblProducts[Subcategory],"not found")', '@'),
        @('List price / unit cost', '=XLOOKUP($I$8,tblProducts[Product ID],tblProducts[List Price])', $F.Money),
        @('Units sold', "=SUMIFS(tblClean[Quantity],tblClean[Product ID],`$I`$8,$S)", $F.Int),
        @('Net revenue (AZN)', "=SUMIFS(tblClean[Net Revenue],tblClean[Product ID],`$I`$8,$S)", $F.Money0),
        @('Gross profit (AZN)', "=SUMIFS(tblClean[Profit],tblClean[Product ID],`$I`$8,$S)", $F.Money0),
        @('Profit margin', '=IFERROR(I15/I14,0)', $F.Pct),
        @('Revenue rank (of 44)', '=IFERROR(MATCH(I9,$B$118:$B$161,0),"-")', '0'),
        @('Best month', "=LET(m,DATE(2024,SEQUENCE(24),1),v,SUMIFS(tblClean[Net Revenue],tblClean[Product ID],`$I`$8,tblClean[Month Start],m,$S),INDEX(m,MATCH(MAX(v),v,0)))", $F.Month),
        @('Top city (INDEX/MATCH)', "=LET(c,tblCities[City],v,SUMIFS(tblClean[Net Revenue],tblClean[Product ID],`$I`$8,tblClean[City],c,$S),INDEX(c,MATCH(MAX(v),v,0)))", '@'),
        @('Return rate', '=IFERROR(COUNTIFS(tblClean[Product ID],$I$8,tblClean[Order Status],"Returned")/COUNTIFS(tblClean[Product ID],$I$8),0)', $F.Pct)
    )
    for ($i = 0; $i -lt $sc2.Count; $i++) {
        $r = 9 + $i; $ws.Cells.Item($r, 8).Value2 = $sc2[$i][0]; $cell = $ws.Cells.Item($r, 9); $cell.Formula2 = $sc2[$i][1]
        if ($sc2[$i][2] -ne '@') { $cell.NumberFormat = $sc2[$i][2] }; $cell.HorizontalAlignment = -4131
    }
    $ws.Range('J12').Formula2 = '=XLOOKUP($I$8,tblProducts[Product ID],tblProducts[Unit Cost])'; $ws.Range('J12').NumberFormat = $F.Money
    Body 9 20 8 10; $ws.Range('I9:I20').Font.Bold = $true; $ws.Range('I9:I20').Font.Color = $C.Navy
    $ws.Columns.Item(8).ColumnWidth = 27

    $script:Cur = 23     # running row pointer (NB: not $R - it would collide with loop variable $r)
    . (Join-Path $PSScriptRoot '13a_sections.ps1')
    . (Join-Path $PSScriptRoot '13b_sections.ps1')

    $ws.Activate(); $xl.ActiveWindow.Zoom = 90; $xl.ActiveWindow.ScrollRow = 1
    $ws.Range('A6').Select() | Out-Null
    $xl.Calculate(); $wb.Save(); 'Analysis sheet built.'
}
finally { Close-Excel $xl $wb }
