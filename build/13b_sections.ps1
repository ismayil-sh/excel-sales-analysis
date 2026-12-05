# =====================================================================
#  13b_sections.ps1 (dot-sourced) - discounts, channels, payments,
#  customers, demographics, discount chart, contents links.
# =====================================================================

# ---------- G. Discount impact ----------
$TOC['Discounts'] = $Cur
Set-Section $ws $Cur 2 10 'G. Discount impact on profitability' 'One row per discount level actually used. Margin = gross profit / net revenue after discount.'
$h = $Cur + 2; Hdr $h 2 @('Discount level', 'Orders', 'Share of orders', 'Gross sales', 'Discount given', 'Net revenue', 'Gross profit', 'Margin', 'Avg units / order')
$r1 = $h + 1; $r2 = $r1 + 6
for ($i = 0; $i -le 6; $i++) { $ws.Cells.Item($r1 + $i, 2).Formula = ('{0}' -f ($i * 0.05).ToString('0.00', $inv)) }
SetCol $r1 $r2 3 "=COUNTIFS(tblClean[Discount],`$B$r1,$S)"
SetCol $r1 $r2 4 "=IFERROR(C$r1/SUM(`$C`$${r1}:`$C`$$r2),0)"
SetCol $r1 $r2 5 "=SUMIFS(tblClean[Gross Sales],tblClean[Discount],`$B$r1,$S)"
SetCol $r1 $r2 6 "=SUMIFS(tblClean[Discount Amount],tblClean[Discount],`$B$r1,$S)"
SetCol $r1 $r2 7 "=SUMIFS(tblClean[Net Revenue],tblClean[Discount],`$B$r1,$S)"
SetCol $r1 $r2 8 "=SUMIFS(tblClean[Profit],tblClean[Discount],`$B$r1,$S)"
SetCol $r1 $r2 9 "=IFERROR(H$r1/G$r1,0)"
SetCol $r1 $r2 10 "=IFERROR(AVERAGEIFS(tblClean[Quantity],tblClean[Discount],`$B$r1,$S),0)"
NFm $r1 $r2 2 2 $F.Pct0; NFm $r1 $r2 3 3 $F.Int; NFm $r1 $r2 4 4 $F.Pct; NFm $r1 $r2 5 8 $F.Money0; NFm $r1 $r2 9 9 $F.Pct; NFm $r1 $r2 10 10 (NF '0.00')
(Rg $ws $r1 2 $r2 2).HorizontalAlignment = -4131
Body $r1 $r2 2 10; Scale3 $r1 $r2 9 9; Bar $r1 $r2 3
$script:DiscRows = @($r1, $r2)
# discount impact chart (column = net revenue, line = margin on secondary axis)
$top = $ws.Cells.Item($Cur, 12).Top; $left = $ws.Cells.Item($Cur, 12).Left + 10
$co = $ws.ChartObjects().Add($left, $top, 430, 240); $ch = $co.Chart; $co.Name = 'chtDiscountImpact'
$ch.ChartType = 51
$s1 = $ch.SeriesCollection().NewSeries(); $s1.Name = 'Net revenue'; $s1.Values = (Rg $ws $r1 7 $r2 7); $s1.XValues = (Rg $ws $r1 2 $r2 2)
$s2 = $ch.SeriesCollection().NewSeries(); $s2.Name = 'Margin'; $s2.Values = (Rg $ws $r1 9 $r2 9); $s2.ChartType = 65; $s2.AxisGroup = 2
$s1.Format.Fill.ForeColor.RGB = $C.Blue3; $s2.Format.Line.ForeColor.RGB = $C.Navy; $s2.Format.Line.Weight = 2.25; $s2.MarkerStyle = 8; $s2.MarkerSize = 6
$s2.MarkerBackgroundColor = $C.Navy; $s2.MarkerForegroundColor = $C.Navy
$ch.HasTitle = $true; $ch.ChartTitle.Text = 'Deeper discounts erode margin'; $ch.ChartTitle.Format.TextFrame2.TextRange.Font.Size = 11; $ch.ChartTitle.Format.TextFrame2.TextRange.Font.Bold = $true
$ch.HasLegend = $true; $ch.Legend.Position = -4107
$ch.Axes(2, 1).TickLabels.NumberFormat = (NF '#,##0,"K"'); $ch.Axes(2, 2).TickLabels.NumberFormat = (NF '0%')
$ch.Axes(2, 1).MajorGridlines.Format.Line.ForeColor.RGB = $C.Border
$ch.ChartArea.Format.Line.Visible = 0; $ch.ChartArea.Format.TextFrame2.TextRange.Font.Name = $Font
$Cur = $r2 + 2

# margin heat-map: category x discount band
$h = $Cur; $ws.Cells.Item($h, 2).Value2 = 'Margin by category and discount band'; $ws.Cells.Item($h, 2).Font.Bold = $true; $ws.Cells.Item($h, 2).Font.Color = $C.Navy
$h = $h + 1; Hdr $h 2 @('Category', '0% (none)', '1-10%', '11-20%', '21-30%', 'Orders at 21-30%')
$r1 = $h + 1; $r2 = $r1 + 4
$ws.Cells.Item($r1, 2).Formula2 = '=UNIQUE(tblProducts[Category])'
SetCol $r1 $r2 3 "=IFERROR(SUMIFS(tblClean[Profit],tblClean[Category],`$B$r1,tblClean[Discount Band],C`$$h,$S)/SUMIFS(tblClean[Net Revenue],tblClean[Category],`$B$r1,tblClean[Discount Band],C`$$h,$S),`"`")"
(Rg $ws $r1 3 $r2 6).Formula2 = "=IFERROR(SUMIFS(tblClean[Profit],tblClean[Category],`$B$r1,tblClean[Discount Band],C`$$h,$S)/SUMIFS(tblClean[Net Revenue],tblClean[Category],`$B$r1,tblClean[Discount Band],C`$$h,$S),`"`")"
SetCol $r1 $r2 7 "=COUNTIFS(tblClean[Category],`$B$r1,tblClean[Discount Band],`"21-30%`",$S)"
NFm $r1 $r2 3 6 $F.Pct; NFm $r1 $r2 7 7 $F.Int; (Rg $ws $r1 3 $r2 6).HorizontalAlignment = -4108
Body $r1 $r2 2 7; Scale3 $r1 $r2 3 6 $true
$script:HeatRows = @($r1, $r2)
$Cur = $r2 + 3

# ---------- H. Sales channels ----------
$TOC['Channels'] = $Cur
Set-Section $ws $Cur 2 10 'H. Sales channel comparison' 'Return and cancellation rates use all orders of the channel. "Unknown" = channel missing in the source export.'
$h = $Cur + 2; Hdr $h 2 @('Sales channel', 'Net revenue 2024', 'Net revenue 2025', 'YoY growth', 'Share of 2025', 'Margin', 'Avg order value', 'Avg discount', 'Return rate', 'Cancellation rate')
$r1 = $h + 1; $r2 = $r1 + 4
$ws.Cells.Item($r1, 2).Formula2 = "=LET(c,UNIQUE(tblClean[Sales Channel]),SORTBY(c,SUMIFS(tblClean[Net Revenue],tblClean[Sales Channel],c,$S),-1))"
SetCol $r1 $r2 3 "=SUMIFS(tblClean[Net Revenue],tblClean[Sales Channel],`$B$r1,tblClean[Year],2024,$S)"
SetCol $r1 $r2 4 "=SUMIFS(tblClean[Net Revenue],tblClean[Sales Channel],`$B$r1,tblClean[Year],2025,$S)"
SetCol $r1 $r2 5 "=IFERROR(D$r1/C$r1-1,`"`")"
SetCol $r1 $r2 6 "=IFERROR(D$r1/`$D`$9,0)"
SetCol $r1 $r2 7 "=IFERROR(SUMIFS(tblClean[Profit],tblClean[Sales Channel],`$B$r1,$S)/SUMIFS(tblClean[Net Revenue],tblClean[Sales Channel],`$B$r1,$S),0)"
SetCol $r1 $r2 8 "=IFERROR(AVERAGEIFS(tblClean[Net Revenue],tblClean[Sales Channel],`$B$r1,$S),0)"
SetCol $r1 $r2 9 "=IFERROR(SUMIFS(tblClean[Discount Amount],tblClean[Sales Channel],`$B$r1,$S)/SUMIFS(tblClean[Gross Sales],tblClean[Sales Channel],`$B$r1,$S),0)"
SetCol $r1 $r2 10 "=IFERROR(COUNTIFS(tblClean[Sales Channel],`$B$r1,tblClean[Order Status],`"Returned`")/COUNTIFS(tblClean[Sales Channel],`$B$r1),0)"
SetCol $r1 $r2 11 "=IFERROR(COUNTIFS(tblClean[Sales Channel],`$B$r1,tblClean[Order Status],`"Cancelled`")/COUNTIFS(tblClean[Sales Channel],`$B$r1),0)"
NFm $r1 $r2 3 4 $F.Money0; NFm $r1 $r2 5 5 (NF '+0.0%;-0.0%;0.0%'); NFm $r1 $r2 6 7 $F.Pct; NFm $r1 $r2 8 8 $F.Money; NFm $r1 $r2 9 11 $F.Pct
Body $r1 $r2 2 11; Bar $r1 $r2 4; Scale3 $r1 $r2 5 5 $true; Scale3 $r1 $r2 7 7
$script:ChanRows = @($r1, $r2)
$Cur = $r2 + 3

# ---------- I. Payment methods ----------
$TOC['Payments'] = $Cur
Set-Section $ws $Cur 2 10 'I. Payment methods'
$h = $Cur + 1; Hdr $h 2 @('Payment method', 'Orders', 'Share of orders', 'Net revenue', 'Share of revenue', 'Avg order value', 'Large orders (1,500+)', 'Cancellation rate')
$r1 = $h + 1; $r2 = $r1 + 6
$ws.Cells.Item($r1, 2).Formula2 = "=LET(c,UNIQUE(tblClean[Payment Method]),SORTBY(c,SUMIFS(tblClean[Net Revenue],tblClean[Payment Method],c,$S),-1))"
SetCol $r1 $r2 3 "=COUNTIFS(tblClean[Payment Method],`$B$r1,$S)"
SetCol $r1 $r2 4 "=IFERROR(C$r1/`$E`$12,0)"
SetCol $r1 $r2 5 "=SUMIFS(tblClean[Net Revenue],tblClean[Payment Method],`$B$r1,$S)"
SetCol $r1 $r2 6 "=IFERROR(E$r1/`$E`$9,0)"
SetCol $r1 $r2 7 "=IFERROR(E$r1/C$r1,0)"
SetCol $r1 $r2 8 "=COUNTIFS(tblClean[Payment Method],`$B$r1,tblClean[Order Size],`"Large (1,500+)`",$S)"
SetCol $r1 $r2 9 "=IFERROR(COUNTIFS(tblClean[Payment Method],`$B$r1,tblClean[Order Status],`"Cancelled`")/COUNTIFS(tblClean[Payment Method],`$B$r1),0)"
NFm $r1 $r2 3 3 $F.Int; NFm $r1 $r2 4 4 $F.Pct; NFm $r1 $r2 5 5 $F.Money0; NFm $r1 $r2 6 6 $F.Pct; NFm $r1 $r2 7 7 $F.Money; NFm $r1 $r2 8 8 $F.Int; NFm $r1 $r2 9 9 $F.Pct
Body $r1 $r2 2 9; Bar $r1 $r2 7
$script:PayRows = @($r1, $r2)
$Cur = $r2 + 3

. (Join-Path $PSScriptRoot '13c_customers.ps1')
