# =====================================================================
#  13a_sections.ps1 (dot-sourced) - monthly, regions, cities, categories,
#  subcategories, products.  Uses $Cur as the running row pointer.
# =====================================================================
$TOC = [ordered]@{}

# ---------- B. Monthly trend ----------
$TOC['Monthly trend'] = $Cur
Set-Section $ws $Cur 2 9 'B. Monthly performance (24 months)' 'Month list = DATE(2024,SEQUENCE(24),1) (dynamic array). MoM = month over month; YoY = same month last year.'
$h = $Cur + 2; Hdr $h 2 @('Month', 'Net revenue', 'Gross profit', 'Margin', 'Orders', 'Avg order value', 'MoM growth', 'YoY growth')
$r1 = $h + 1; $r2 = $r1 + 23
$ws.Cells.Item($r1, 2).Formula2 = '=DATE(2024,SEQUENCE(24),1)'
SetCol $r1 $r2 3 "=SUMIFS(tblClean[Net Revenue],tblClean[Month Start],`$B$r1,$S)"
SetCol $r1 $r2 4 "=SUMIFS(tblClean[Profit],tblClean[Month Start],`$B$r1,$S)"
SetCol $r1 $r2 5 "=IFERROR(D$r1/C$r1,0)"
SetCol $r1 $r2 6 "=COUNTIFS(tblClean[Month Start],`$B$r1,$S)"
SetCol $r1 $r2 7 "=IFERROR(C$r1/F$r1,0)"
$ws.Cells.Item($r1, 8).Value2 = '-'; SetCol ($r1 + 1) $r2 8 "=IFERROR(C$($r1 + 1)/C$r1-1,`"`")"
SetCol $r1 ($r1 + 11) 9 '="-"'; SetCol ($r1 + 12) $r2 9 "=IFERROR(C$($r1 + 12)/C$r1-1,`"`")"
$tr = $r2 + 1; $ws.Cells.Item($tr, 2).Value2 = 'Total'
$ws.Cells.Item($tr, 3).Formula2 = "=SUM(C${r1}:C$r2)"; $ws.Cells.Item($tr, 4).Formula2 = "=SUM(D${r1}:D$r2)"; $ws.Cells.Item($tr, 5).Formula2 = "=IFERROR(D$tr/C$tr,0)"
$ws.Cells.Item($tr, 6).Formula2 = "=SUM(F${r1}:F$r2)"; $ws.Cells.Item($tr, 7).Formula2 = "=IFERROR(C$tr/F$tr,0)"
NFm $r1 $tr 2 2 $F.Month; NFm $r1 $tr 3 4 $F.Money0; NFm $r1 $tr 5 5 $F.Pct; NFm $r1 $tr 6 6 $F.Int; NFm $r1 $tr 7 7 $F.Money; NFm $r1 $tr 8 9 (NF '+0.0%;-0.0%;0.0%')
(Rg $ws $r1 2 $tr 2).HorizontalAlignment = -4131
Body $r1 $r2 2 9; Total $tr 2 9; Bar $r1 $r2 3; Scale3 $r1 $r2 5 5; Scale3 $r1 $r2 8 9 $true
$script:MonthRows = @($r1, $r2)
$Cur = $tr + 3

# ---------- C. Regions ----------
$TOC['Regions'] = $Cur
Set-Section $ws $Cur 2 10 'C. Regional performance' 'Region list = LET + UNIQUE + SORTBY (sorted by net revenue). AOV uses AVERAGEIFS; customers = ROWS(UNIQUE(FILTER())).'
$h = $Cur + 2; Hdr $h 2 @('Region', 'Net revenue', 'Share of total', 'Gross profit', 'Margin', 'Orders', 'Avg order value', 'Customers', 'Revenue per customer', 'YoY growth')
$r1 = $h + 1; $r2 = $r1 + 8
$ws.Cells.Item($r1, 2).Formula2 = "=LET(r,UNIQUE(tblCities[Region]),SORTBY(r,SUMIFS(tblClean[Net Revenue],tblClean[Region],r,$S),-1))"
SetCol $r1 $r2 3 "=SUMIFS(tblClean[Net Revenue],tblClean[Region],`$B$r1,$S)"
SetCol $r1 $r2 4 "=IFERROR(C$r1/`$E`$9,0)"
SetCol $r1 $r2 5 "=SUMIFS(tblClean[Profit],tblClean[Region],`$B$r1,$S)"
SetCol $r1 $r2 6 "=IFERROR(E$r1/C$r1,0)"
SetCol $r1 $r2 7 "=COUNTIFS(tblClean[Region],`$B$r1,$S)"
SetCol $r1 $r2 8 "=IFERROR(AVERAGEIFS(tblClean[Net Revenue],tblClean[Region],`$B$r1,$S),0)"
SetCol $r1 $r2 9 "=IFERROR(ROWS(UNIQUE(FILTER(tblClean[Customer ID],(tblClean[Region]=`$B$r1)*(tblClean[Order Status]=`$C`$5)))),0)"
SetCol $r1 $r2 10 "=IFERROR(C$r1/I$r1,0)"
SetCol $r1 $r2 11 "=IFERROR(SUMIFS(tblClean[Net Revenue],tblClean[Region],`$B$r1,tblClean[Year],2025,$S)/SUMIFS(tblClean[Net Revenue],tblClean[Region],`$B$r1,tblClean[Year],2024,$S)-1,`"`")"
NFm $r1 $r2 3 3 $F.Money0; NFm $r1 $r2 4 4 $F.Pct; NFm $r1 $r2 5 5 $F.Money0; NFm $r1 $r2 6 6 $F.Pct; NFm $r1 $r2 7 7 $F.Int; NFm $r1 $r2 8 8 $F.Money; NFm $r1 $r2 9 9 $F.Int; NFm $r1 $r2 10 10 $F.Money; NFm $r1 $r2 11 11 (NF '+0.0%;-0.0%;0.0%')
Body $r1 $r2 2 11; Bar $r1 $r2 3; Scale3 $r1 $r2 6 6; Scale3 $r1 $r2 11 11 $true
$script:RegionRows = @($r1, $r2)
$Cur = $r2 + 3

# ---------- D. Cities ----------
$TOC['Cities'] = $Cur
Set-Section $ws $Cur 2 10 'D. City performance' 'Region via XLOOKUP from tblCities. Return rate is measured on all orders (not only the status in scope).'
$h = $Cur + 2; Hdr $h 2 @('City', 'Region (XLOOKUP)', 'Net revenue', 'Share of total', 'Margin', 'Orders', 'Avg order value', 'Customers', 'Revenue per customer', 'Return rate')
$r1 = $h + 1; $r2 = $r1 + 11
$ws.Cells.Item($r1, 2).Formula2 = "=LET(c,tblCities[City],SORTBY(c,SUMIFS(tblClean[Net Revenue],tblClean[City],c,$S),-1))"
SetCol $r1 $r2 3 "=XLOOKUP(`$B$r1,tblCities[City],tblCities[Region],`"-`")"
SetCol $r1 $r2 4 "=SUMIFS(tblClean[Net Revenue],tblClean[City],`$B$r1,$S)"
SetCol $r1 $r2 5 "=IFERROR(D$r1/`$E`$9,0)"
SetCol $r1 $r2 6 "=IFERROR(SUMIFS(tblClean[Profit],tblClean[City],`$B$r1,$S)/D$r1,0)"
SetCol $r1 $r2 7 "=COUNTIFS(tblClean[City],`$B$r1,$S)"
SetCol $r1 $r2 8 "=IFERROR(D$r1/G$r1,0)"
SetCol $r1 $r2 9 "=IFERROR(ROWS(UNIQUE(FILTER(tblClean[Customer ID],(tblClean[City]=`$B$r1)*(tblClean[Order Status]=`$C`$5)))),0)"
SetCol $r1 $r2 10 "=IFERROR(D$r1/I$r1,0)"
SetCol $r1 $r2 11 "=IFERROR(COUNTIFS(tblClean[City],`$B$r1,tblClean[Order Status],`"Returned`")/COUNTIFS(tblClean[City],`$B$r1),0)"
NFm $r1 $r2 4 4 $F.Money0; NFm $r1 $r2 5 6 $F.Pct; NFm $r1 $r2 7 7 $F.Int; NFm $r1 $r2 8 8 $F.Money; NFm $r1 $r2 9 9 $F.Int; NFm $r1 $r2 10 10 $F.Money; NFm $r1 $r2 11 11 $F.Pct
Body $r1 $r2 2 11; Bar $r1 $r2 4; Scale3 $r1 $r2 6 6; Scale3 $r1 $r2 10 10
$Cur = $r2 + 3

# ---------- E. Categories ----------
$TOC['Categories'] = $Cur
Set-Section $ws $Cur 2 10 'E. Category performance' 'Average discount is weighted (discount amount / gross sales). Margin colour scale: red = weakest.'
$h = $Cur + 2; Hdr $h 2 @('Category', 'Net revenue', 'Share of total', 'Gross profit', 'Margin', 'Share of profit', 'Avg discount', 'Units sold', 'Return rate', 'YoY growth')
$r1 = $h + 1; $r2 = $r1 + 4
$ws.Cells.Item($r1, 2).Formula2 = "=LET(c,UNIQUE(tblProducts[Category]),SORTBY(c,SUMIFS(tblClean[Net Revenue],tblClean[Category],c,$S),-1))"
SetCol $r1 $r2 3 "=SUMIFS(tblClean[Net Revenue],tblClean[Category],`$B$r1,$S)"
SetCol $r1 $r2 4 "=IFERROR(C$r1/`$E`$9,0)"
SetCol $r1 $r2 5 "=SUMIFS(tblClean[Profit],tblClean[Category],`$B$r1,$S)"
SetCol $r1 $r2 6 "=IFERROR(E$r1/C$r1,0)"
SetCol $r1 $r2 7 "=IFERROR(E$r1/`$E`$10,0)"
SetCol $r1 $r2 8 "=IFERROR(SUMIFS(tblClean[Discount Amount],tblClean[Category],`$B$r1,$S)/SUMIFS(tblClean[Gross Sales],tblClean[Category],`$B$r1,$S),0)"
SetCol $r1 $r2 9 "=SUMIFS(tblClean[Quantity],tblClean[Category],`$B$r1,$S)"
SetCol $r1 $r2 10 "=IFERROR(COUNTIFS(tblClean[Category],`$B$r1,tblClean[Order Status],`"Returned`")/COUNTIFS(tblClean[Category],`$B$r1),0)"
SetCol $r1 $r2 11 "=IFERROR(SUMIFS(tblClean[Net Revenue],tblClean[Category],`$B$r1,tblClean[Year],2025,$S)/SUMIFS(tblClean[Net Revenue],tblClean[Category],`$B$r1,tblClean[Year],2024,$S)-1,`"`")"
NFm $r1 $r2 3 3 $F.Money0; NFm $r1 $r2 4 4 $F.Pct; NFm $r1 $r2 5 5 $F.Money0; NFm $r1 $r2 6 8 $F.Pct; NFm $r1 $r2 9 9 $F.Int; NFm $r1 $r2 10 10 $F.Pct; NFm $r1 $r2 11 11 (NF '+0.0%;-0.0%;0.0%')
Body $r1 $r2 2 11; Bar $r1 $r2 3; Scale3 $r1 $r2 6 6; Scale3 $r1 $r2 11 11 $true
$script:CatRows = @($r1, $r2)
$Cur = $r2 + 2

# subcategories
$h = $Cur; Hdr $h 2 @('Subcategory', 'Category (INDEX/MATCH)', 'Net revenue', 'Share of total', 'Gross profit', 'Margin', 'Avg discount', 'Units sold', 'Return rate', 'YoY growth')
$r1 = $h + 1; $r2 = $r1 + 13     # 14 subcategories
$ws.Cells.Item($r1, 2).Formula2 = "=LET(s,UNIQUE(tblProducts[Subcategory]),SORTBY(s,SUMIFS(tblClean[Net Revenue],tblClean[Subcategory],s,$S),-1))"
SetCol $r1 $r2 3 "=INDEX(tblProducts[Category],MATCH(`$B$r1,tblProducts[Subcategory],0))"
SetCol $r1 $r2 4 "=SUMIFS(tblClean[Net Revenue],tblClean[Subcategory],`$B$r1,$S)"
SetCol $r1 $r2 5 "=IFERROR(D$r1/`$E`$9,0)"
SetCol $r1 $r2 6 "=SUMIFS(tblClean[Profit],tblClean[Subcategory],`$B$r1,$S)"
SetCol $r1 $r2 7 "=IFERROR(F$r1/D$r1,0)"
SetCol $r1 $r2 8 "=IFERROR(SUMIFS(tblClean[Discount Amount],tblClean[Subcategory],`$B$r1,$S)/SUMIFS(tblClean[Gross Sales],tblClean[Subcategory],`$B$r1,$S),0)"
SetCol $r1 $r2 9 "=SUMIFS(tblClean[Quantity],tblClean[Subcategory],`$B$r1,$S)"
SetCol $r1 $r2 10 "=IFERROR(COUNTIFS(tblClean[Subcategory],`$B$r1,tblClean[Order Status],`"Returned`")/COUNTIFS(tblClean[Subcategory],`$B$r1),0)"
SetCol $r1 $r2 11 "=IFERROR(SUMIFS(tblClean[Net Revenue],tblClean[Subcategory],`$B$r1,tblClean[Year],2025,$S)/SUMIFS(tblClean[Net Revenue],tblClean[Subcategory],`$B$r1,tblClean[Year],2024,$S)-1,`"`")"
NFm $r1 $r2 4 4 $F.Money0; NFm $r1 $r2 5 5 $F.Pct; NFm $r1 $r2 6 6 $F.Money0; NFm $r1 $r2 7 8 $F.Pct; NFm $r1 $r2 9 9 $F.Int; NFm $r1 $r2 10 10 $F.Pct; NFm $r1 $r2 11 11 (NF '+0.0%;-0.0%;0.0%')
Body $r1 $r2 2 11; Bar $r1 $r2 4; Scale3 $r1 $r2 7 7; Scale3 $r1 $r2 11 11 $true
$Cur = $r2 + 3

# ---------- F. Products ----------
$TOC['Products'] = $Cur
Set-Section $ws $Cur 2 10 'F. Product performance (all 44 SKUs, ranked by net revenue)' 'Red rows: margin below the watch-list threshold (conditional formatting with a formula rule).'
$h = $Cur + 2; Hdr $h 2 @('Product', 'Product ID (INDEX/MATCH)', 'Category (XLOOKUP)', 'Units sold', 'Net revenue', 'Gross profit', 'Margin', 'Avg discount', 'Return rate', 'Revenue rank')
$r1 = $h + 1; $r2 = $r1 + 43
$ws.Cells.Item($r1, 2).Formula2 = "=LET(p,tblProducts[Product Name],SORTBY(p,SUMIFS(tblClean[Net Revenue],tblClean[Product Name],p,$S),-1))"
SetCol $r1 $r2 3 "=INDEX(tblProducts[Product ID],MATCH(`$B$r1,tblProducts[Product Name],0))"
SetCol $r1 $r2 4 "=XLOOKUP(`$C$r1,tblProducts[Product ID],tblProducts[Category])"
SetCol $r1 $r2 5 "=SUMIFS(tblClean[Quantity],tblClean[Product ID],`$C$r1,$S)"
SetCol $r1 $r2 6 "=SUMIFS(tblClean[Net Revenue],tblClean[Product ID],`$C$r1,$S)"
SetCol $r1 $r2 7 "=SUMIFS(tblClean[Profit],tblClean[Product ID],`$C$r1,$S)"
SetCol $r1 $r2 8 "=IFERROR(G$r1/F$r1,0)"
SetCol $r1 $r2 9 "=IFERROR(SUMIFS(tblClean[Discount Amount],tblClean[Product ID],`$C$r1,$S)/SUMIFS(tblClean[Gross Sales],tblClean[Product ID],`$C$r1,$S),0)"
SetCol $r1 $r2 10 "=IFERROR(COUNTIFS(tblClean[Product ID],`$C$r1,tblClean[Order Status],`"Returned`")/COUNTIFS(tblClean[Product ID],`$C$r1),0)"
SetCol $r1 $r2 11 "=RANK.EQ(F$r1,`$F`$${r1}:`$F`$$r2)"
NFm $r1 $r2 5 5 $F.Int; NFm $r1 $r2 6 7 $F.Money0; NFm $r1 $r2 8 10 $F.Pct; NFm $r1 $r2 11 11 '0'
Body $r1 $r2 2 11; Bar $r1 $r2 6; Scale3 $r1 $r2 8 8
$script:ProdRows = @($r1, $r2)
$Cur = $r2 + 2
# threshold input used by the conditional format and the FILTER watch-list
$ws.Cells.Item($Cur, 2).Value2 = 'Margin watch-list threshold'; $ws.Cells.Item($Cur, 2).Font.Bold = $true
$th = $ws.Cells.Item($Cur, 3); $th.Formula = '0.15'; $th.NumberFormat = $F.Pct0; $th.Interior.Color = (Hex 'FFF6D5'); $th.Font.Bold = $true; $th.Font.Color = $C.Blue
$bd = $th.Borders; $bd.LineStyle = 1; $bd.Color = $C.Amber
$script:ThAddr = '$C$' + $Cur
$cf = (Rg $ws $r1 2 $r2 11).FormatConditions.Add(2, $MS, (LF "=`$H$r1<$($script:ThAddr)"))
$cf.Font.Color = $C.Red
$Cur = $Cur + 2

# Top 10 by profit (TAKE + SORTBY + HSTACK) and low-margin watch-list (FILTER)
Set-Section $ws $Cur 2 4 'Top 10 products by gross profit'
Set-Section $ws $Cur 7 5 'Watch-list: products below margin threshold'
$h = $Cur + 1; Hdr $h 2 @('Product', 'Gross profit', 'Margin'); Hdr $h 7 @('Product', 'Net revenue', 'Gross profit', 'Margin', 'Avg discount')
$ws.Cells.Item($h + 1, 2).Formula2 = "=LET(id,tblProducts[Product ID],p,tblProducts[Product Name],pr,SUMIFS(tblClean[Profit],tblClean[Product ID],id,$S),rv,SUMIFS(tblClean[Net Revenue],tblClean[Product ID],id,$S),TAKE(SORTBY(HSTACK(p,pr,IFERROR(pr/rv,0)),pr,-1),10))"
$ws.Cells.Item($h + 1, 7).Formula2 = "=LET(id,tblProducts[Product ID],p,tblProducts[Product Name],rv,SUMIFS(tblClean[Net Revenue],tblClean[Product ID],id,$S),pr,SUMIFS(tblClean[Profit],tblClean[Product ID],id,$S),ds,SUMIFS(tblClean[Discount Amount],tblClean[Product ID],id,$S)/SUMIFS(tblClean[Gross Sales],tblClean[Product ID],id,$S),m,IFERROR(pr/rv,0),SORT(FILTER(HSTACK(p,rv,pr,m,ds),m<$($script:ThAddr),`"None below threshold`"),4,1))"
NFm ($h + 1) ($h + 10) 3 3 $F.Money0; NFm ($h + 1) ($h + 10) 4 4 $F.Pct
NFm ($h + 1) ($h + 15) 8 9 $F.Money0; NFm ($h + 1) ($h + 15) 10 11 $F.Pct
Body ($h + 1) ($h + 10) 2 4; Body ($h + 1) ($h + 15) 7 11
$Cur = $h + 26     # room for the FILTER spill
