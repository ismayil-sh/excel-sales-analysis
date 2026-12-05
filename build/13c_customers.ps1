# =====================================================================
#  13c_customers.ps1 (dot-sourced) - customers, demographics, contents
#  links, scorecard rank and named ranges used by Business Insights.
# =====================================================================
$IDS = 'UNIQUE(FILTER(tblClean[Customer ID],tblClean[Order Status]=$C$5))'
$O = 'COUNTIFS(tblClean[Customer ID],ids,tblClean[Order Status],$C$5)'
$RV = 'SUMIFS(tblClean[Net Revenue],tblClean[Customer ID],ids,tblClean[Order Status],$C$5)'

# ---------- J. Customers ----------
$TOC['Customers'] = $Cur
Set-Section $ws $Cur 2 10 'J. Customer value' 'Customer-level arrays are built once per formula with LET(ids, UNIQUE(FILTER(...))) and aggregated with COUNTIFS / SUMIFS.'
$h = $Cur + 2; Hdr $h 2 @('Customer metric', 'Value')
$cm = @(
    @('Active customers', "=LET(ids,$IDS,ROWS(ids))", $F.Int),
    @('Repeat customers (2+ orders)', "=LET(ids,$IDS,o,$O,SUM(--(o>=2))/ROWS(ids))", $F.Pct),
    @('Average orders per customer', "=LET(ids,$IDS,o,$O,AVERAGE(o))", (NF '0.00')),
    @('Median revenue per customer (AZN)', "=LET(ids,$IDS,rv,$RV,MEDIAN(rv))", $F.Money),
    @('Revenue share - top 10% of customers', "=LET(ids,$IDS,rv,$RV,s,SORT(rv,,-1),SUM(TAKE(s,ROUND(ROWS(s)*0.1,0)))/SUM(s))", $F.Pct),
    @('Revenue share - top 20% of customers', "=LET(ids,$IDS,rv,$RV,s,SORT(rv,,-1),SUM(TAKE(s,ROUND(ROWS(s)*0.2,0)))/SUM(s))", $F.Pct)
)
for ($i = 0; $i -lt $cm.Count; $i++) { $r = $h + 1 + $i; $ws.Cells.Item($r, 2).Value2 = $cm[$i][0]; $ws.Cells.Item($r, 3).Formula2 = $cm[$i][1]; $ws.Cells.Item($r, 3).NumberFormat = $cm[$i][2] }
Body ($h + 1) ($h + $cm.Count) 2 3; (Rg $ws ($h + 1) 3 ($h + $cm.Count) 3).Font.Bold = $true
$script:CustKpi = @(($h + 1), ($h + $cm.Count))

# frequency segments (to the right)
Hdr $h 5 @('Frequency segment', 'Min orders', 'Max orders', 'Customers', '% of customers', 'Net revenue', '% of revenue')
$seg = @(@('One-time buyers', 1, 1), @('Occasional (2-3)', 2, 3), @('Regular (4-6)', 4, 6), @('Loyal (7+)', 7, 999))
for ($i = 0; $i -lt $seg.Count; $i++) {
    $r = $h + 1 + $i; $ws.Cells.Item($r, 5).Value2 = $seg[$i][0]; $ws.Cells.Item($r, 6).Formula = [string]$seg[$i][1]; $ws.Cells.Item($r, 7).Formula = [string]$seg[$i][2]
    $ws.Cells.Item($r, 8).Formula2 = "=LET(ids,$IDS,o,$O,SUM((o>=`$F$r)*(o<=`$G$r)))"
    $ws.Cells.Item($r, 9).Formula2 = "=IFERROR(H$r/SUM(`$H`$$($h + 1):`$H`$$($h + 4)),0)"
    $ws.Cells.Item($r, 10).Formula2 = "=LET(ids,$IDS,o,$O,rv,$RV,SUM(rv*(o>=`$F$r)*(o<=`$G$r)))"
    $ws.Cells.Item($r, 11).Formula2 = "=IFERROR(J$r/SUM(`$J`$$($h + 1):`$J`$$($h + 4)),0)"
}
NFm ($h + 1) ($h + 4) 6 8 $F.Int; NFm ($h + 1) ($h + 4) 9 9 $F.Pct; NFm ($h + 1) ($h + 4) 10 10 $F.Money0; NFm ($h + 1) ($h + 4) 11 11 $F.Pct
(Rg $ws ($h + 1) 6 ($h + 4) 7).Font.Color = $C.Blue; Body ($h + 1) ($h + 4) 5 11; Bar ($h + 1) ($h + 4) 11
$script:FreqRows = @(($h + 1), ($h + 4))
$Cur = $h + $cm.Count + 3

# top 10 customers
$ws.Cells.Item($Cur, 2).Value2 = 'Top 10 customers by net revenue (TAKE + SORTBY)'; $ws.Cells.Item($Cur, 2).Font.Bold = $true; $ws.Cells.Item($Cur, 2).Font.Color = $C.Navy
$h = $Cur + 1; Hdr $h 2 @('Customer ID', 'Customer name', 'City', 'Orders', 'Net revenue', 'Avg order value', 'Favourite category', 'First order', 'Last order')
$r1 = $h + 1; $r2 = $r1 + 9
$ws.Cells.Item($r1, 2).Formula2 = "=LET(ids,$IDS,rv,$RV,TAKE(SORTBY(ids,rv,-1),10))"
SetCol $r1 $r2 3 "=XLOOKUP(`$B$r1,tblClean[Customer ID],tblClean[Customer Name])"
SetCol $r1 $r2 4 "=XLOOKUP(`$B$r1,tblClean[Customer ID],tblClean[City])"
SetCol $r1 $r2 5 "=COUNTIFS(tblClean[Customer ID],`$B$r1,$S)"
SetCol $r1 $r2 6 "=SUMIFS(tblClean[Net Revenue],tblClean[Customer ID],`$B$r1,$S)"
SetCol $r1 $r2 7 "=IFERROR(F$r1/E$r1,0)"
SetCol $r1 $r2 8 "=LET(c,UNIQUE(tblProducts[Category]),v,SUMIFS(tblClean[Net Revenue],tblClean[Customer ID],`$B$r1,tblClean[Category],c,$S),INDEX(c,MATCH(MAX(v),v,0)))"
SetCol $r1 $r2 9 "=MINIFS(tblClean[Order Date],tblClean[Customer ID],`$B$r1,$S)"
SetCol $r1 $r2 10 "=MAXIFS(tblClean[Order Date],tblClean[Customer ID],`$B$r1,$S)"
NFm $r1 $r2 5 5 $F.Int; NFm $r1 $r2 6 6 $F.Money0; NFm $r1 $r2 7 7 $F.Money; NFm $r1 $r2 9 10 $F.Date
Body $r1 $r2 2 10; Bar $r1 $r2 6
$script:TopCustRows = @($r1, $r2)
$Cur = $r2 + 3

# ---------- K. Demographics ----------
$TOC['Demographics'] = $Cur
Set-Section $ws $Cur 2 10 'K. Customer demographics' 'Age group and gender are calculated columns in tblClean (nested IF). Top category = INDEX/MATCH on the MAX of a SUMIFS array.'
foreach ($blk in @(@('Age group', @('18-24', '25-34', '35-44', '45-54', '55+', 'Unknown'), 'Age Group'), @('Gender', @('Female', 'Male', 'Unknown'), 'Gender'))) {
    $h = $Cur + 2; Hdr $h 2 @($blk[0], 'Orders', 'Net revenue', 'Share of revenue', 'Avg order value', 'Margin', 'Top category')
    $col = $blk[2]; $items = $blk[1]; $r1 = $h + 1; $r2 = $r1 + $items.Count - 1
    for ($i = 0; $i -lt $items.Count; $i++) { $ws.Cells.Item($r1 + $i, 2).Value2 = $items[$i] }
    SetCol $r1 $r2 3 "=COUNTIFS(tblClean[$col],`$B$r1,$S)"
    SetCol $r1 $r2 4 "=SUMIFS(tblClean[Net Revenue],tblClean[$col],`$B$r1,$S)"
    SetCol $r1 $r2 5 "=IFERROR(D$r1/`$E`$9,0)"
    SetCol $r1 $r2 6 "=IFERROR(D$r1/C$r1,0)"
    SetCol $r1 $r2 7 "=IFERROR(SUMIFS(tblClean[Profit],tblClean[$col],`$B$r1,$S)/D$r1,0)"
    SetCol $r1 $r2 8 "=IFERROR(LET(c,UNIQUE(tblProducts[Category]),v,SUMIFS(tblClean[Net Revenue],tblClean[$col],`$B$r1,tblClean[Category],c,$S),INDEX(c,MATCH(MAX(v),v,0))),`"-`")"
    NFm $r1 $r2 3 3 $F.Int; NFm $r1 $r2 4 4 $F.Money0; NFm $r1 $r2 5 5 $F.Pct; NFm $r1 $r2 6 6 $F.Money; NFm $r1 $r2 7 7 $F.Pct
    Body $r1 $r2 2 8; Bar $r1 $r2 4
    if ($blk[0] -eq 'Age group') { $script:AgeRows = @($r1, $r2) } else { $script:GenderRows = @($r1, $r2) }
    $Cur = $r2 + 1
}
$Cur = $Cur + 2
$ws.Cells.Item($Cur, 2).Value2 = 'End of analysis - see Business Insights for conclusions and Sales Dashboard for the visual summary.'; $ws.Cells.Item($Cur, 2).Font.Italic = $true; $ws.Cells.Item($Cur, 2).Font.Color = $C.Muted

# ---------- contents links (row 6) ----------
$ws.Range('B6').Value2 = 'Jump to:'; $ws.Range('B6').Font.Color = $C.Muted; $ws.Range('B6').HorizontalAlignment = -4152
$col = 3
foreach ($k in $TOC.Keys) {
    if ($col -gt 13) { break }
    $cell = $ws.Cells.Item(6, $col)
    [void]$ws.Hyperlinks.Add($cell, '', "'Analysis'!B$($TOC[$k])", "Go to $k", $k)
    $cell.Font.Size = 9; $cell.Font.Color = $C.Blue2; $cell.Font.Underline = 2; $col++
}

# ---------- scorecard rank now that the product table position is known ----------
$ws.Range('I17').Formula2 = "=IFERROR(MATCH(`$I`$9,`$B`$$($ProdRows[0]):`$B`$$($ProdRows[1]),0),`"-`")"

# ---------- named ranges for the Business Insights sheet ----------
function NameIt([string]$n, [int]$r1, [int]$c1, [int]$r2, [int]$c2) {
    try { $wb.Names.Item($n).Delete() } catch { }
    [void]$wb.Names.Add($n, "='Analysis'!`$$(ColL $c1)`$${r1}:`$$(ColL $c2)`$$r2")
}
NameIt 'anaMonthly' $MonthRows[0] 2 $MonthRows[1] 9
NameIt 'anaRegion' $RegionRows[0] 2 $RegionRows[1] 11
NameIt 'anaCategory' $CatRows[0] 2 $CatRows[1] 11
NameIt 'anaProduct' $ProdRows[0] 2 $ProdRows[1] 11
NameIt 'anaDiscount' $DiscRows[0] 2 $DiscRows[1] 10
NameIt 'anaHeat' $HeatRows[0] 2 $HeatRows[1] 7
NameIt 'anaChannel' $ChanRows[0] 2 $ChanRows[1] 11
NameIt 'anaPayment' $PayRows[0] 2 $PayRows[1] 9
NameIt 'anaCustKpi' $CustKpi[0] 2 $CustKpi[1] 3
NameIt 'anaFreq' $FreqRows[0] 5 $FreqRows[1] 11
NameIt 'anaTopCust' $TopCustRows[0] 2 $TopCustRows[1] 10
NameIt 'anaAge' $AgeRows[0] 2 $AgeRows[1] 8
"Sections: " + (($TOC.GetEnumerator() | ForEach-Object { "$($_.Key)@$($_.Value)" }) -join ', ')
