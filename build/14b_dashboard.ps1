# =====================================================================
#  14b_dashboard.ps1 (dot-sourced by 14_build_pivots.ps1)
#  Sales Dashboard: navy sidebar with 4 slicers, 6 KPI cards (GETPIVOTDATA),
#  5 PivotCharts. Grid: A-C sidebar | E,G,I,K,M,O card columns.
# =====================================================================
$dws = Get-Sheet $wb 'Sales Dashboard'
foreach ($s in @($dws.Shapes)) { try { $s.Delete() } catch { } }
$dws.Cells.Clear() | Out-Null; Set-SheetBase $dws '0B1F3A'
$dws.Cells.Interior.Color = $C.Bg
$cw = @(1.3, 32, 1.3, 2.2, 21, 1.6, 21, 1.6, 21, 1.6, 21, 1.6, 21, 1.6, 21, 2.2)
for ($k = 0; $k -lt $cw.Count; $k++) { $dws.Columns.Item($k + 1).ColumnWidth = [double]($cw[$k] )}
$rh = @(8, 30, 16, 10, 15, 30, 15, 12, 218, 10, 218, 10, 16)   # chart rows sized so all slicer buttons fit without scrolling
for ($k = 0; $k -lt $rh.Count; $k++) { $dws.Rows.Item($k + 1).RowHeight = [double]($rh[$k] )}
(Rg $dws 1 1 80 3).Interior.Color = $C.Navy

function Txt($cell, [string]$text, [double]$size, $color, [bool]$bold = $false) { $cell.Value2 = $text; $cell.Font.Size = $size; $cell.Font.Color = $color; $cell.Font.Bold = $bold }
Txt $dws.Range('B2') 'CASPIAN LANE' 15 $C.White $true
Txt $dws.Range('B3') 'RETAIL ANALYTICS  |  AZERBAIJAN' 7.5 $C.Blue3 $true
Txt $dws.Range('B5') 'FILTERS' 8 $C.Blue3 $true
Txt $dws.Range('B13') 'Source: tblClean via Power Query' 7 $C.Blue3
Txt $dws.Range('E2') 'Sales Performance Dashboard' 20 $C.Navy $true
Txt $dws.Range('E3') 'Net revenue from completed orders  |  Jan 2024 - Dec 2025  |  all amounts in AZN' 9 $C.Muted
$m = $dws.Range('K2:K3'); $m.Merge(); Txt $m 'YEAR' 8 $C.Muted $true; $m.HorizontalAlignment = -4152; $m.VerticalAlignment = -4108; $m.IndentLevel = 1
# (filter hint lives in the footer to keep the header clean)
$dws.Range('E2').VerticalAlignment = -4107
$m = $dws.Range('E13:O13'); $m.Merge(); Txt $m 'Year toggle (top right) and slicers (left) filter every KPI and chart.  KPIs = GETPIVOTDATA on ptKPI; charts = PivotCharts (Pivot Analysis sheet). Data > Refresh All after the source changes.' 7.5 $C.Muted

# ---------------- KPI cards ----------------
$kp = "'Pivot Analysis'!`$B`$9"
function GPD([string]$fld) { return "GETPIVOTDATA(`"$fld`",$kp)" }
$cards = @(
    @(5, 'NET REVENUE', "=IFERROR($(GPD 'Revenue (AZN)'),0)", $F.Mega, 'AZN, after discounts'),
    @(7, 'GROSS PROFIT', "=IFERROR($(GPD 'Profit (AZN)'),0)", $F.Kilo, 'AZN, revenue minus COGS'),
    @(9, 'PROFIT MARGIN', '=IFERROR(G6/E6,0)', $F.Pct, 'gross profit / net revenue'),
    @(11, 'TOTAL ORDERS', "=IFERROR($(GPD 'Orders (#)'),0)", $F.Int, "=`"Units sold: `"&FIXED(IFERROR($(GPD 'Units (#)'),0),0)"),
    @(13, 'AVG ORDER VALUE', '=IFERROR(E6/K6,0)', $F.Money, 'AZN per completed order'),
    @(15, 'AVG DISCOUNT', "=IFERROR($(GPD 'Discounts (AZN)')/$(GPD 'Gross Sales (AZN)'),0)", $F.Pct, "=`"Discounts given: `"&FIXED(IFERROR($(GPD 'Discounts (AZN)'),0)/1000,0)&`"K AZN`"")
)
foreach ($cd in $cards) {
    $col = $cd[0]; $box = Rg $dws 5 $col 7 $col; $box.Interior.Color = $C.White; $box.IndentLevel = 1
    foreach ($e in 8, 9, 10) { $b = $box.Borders.Item($e); $b.LineStyle = 1; $b.Weight = 2; $b.Color = $C.Border }
    $b = $box.Borders.Item(7); $b.LineStyle = 1; $b.Weight = 4; $b.Color = $C.Blue2
    $l = $dws.Cells.Item(5, $col); Txt $l $cd[1] 7.5 $C.Muted $true; $l.VerticalAlignment = -4107
    $v = $dws.Cells.Item(6, $col); $v.Formula2 = $cd[2]; $v.NumberFormat = $cd[3]; $v.Font.Size = 20; $v.Font.Bold = $true; $v.Font.Color = $C.Navy; $v.HorizontalAlignment = -4131; $v.VerticalAlignment = -4108
    $cap = $dws.Cells.Item(7, $col); if ($cd[4].StartsWith('=')) { $cap.Formula2 = $cd[4] } else { $cap.Value2 = $cd[4] }; $cap.Font.Size = 7.5; $cap.Font.Color = $C.Muted; $cap.VerticalAlignment = -4160; $cap.ShrinkToFit = $true
}

# ---------------- PivotCharts ----------------
function Style-Chart($ch, [string]$title) {
    try { $ch.ShowAllFieldButtons = $false } catch { }
    $ch.ChartArea.RoundedCorners = $false
    $ca = $ch.ChartArea.Format; $ca.Fill.Visible = -1; $ca.Fill.Solid(); $ca.Fill.ForeColor.RGB = $C.White
    $ca.Line.Visible = -1; $ca.Line.ForeColor.RGB = $C.Border; $ca.Line.Weight = 0.75
    $ch.PlotArea.Format.Fill.Visible = 0
    $tf = $ch.ChartArea.Format.TextFrame2.TextRange.Font; $tf.Name = $Font; $tf.Size = 8; $tf.Fill.ForeColor.RGB = $C.Muted
    $ch.HasTitle = $true; $ch.ChartTitle.Text = $title
    $tt = $ch.ChartTitle.Format.TextFrame2.TextRange.Font; $tt.Size = 10.5; $tt.Bold = -1; $tt.Fill.ForeColor.RGB = $C.Navy
    $ch.ChartTitle.Left = 8; $ch.ChartTitle.Top = 5
}
function New-PChart($pt, [int]$type, [int]$row, [int]$c1, [int]$c2, [string]$title, [string]$name) {
    $rng = Rg $dws $row $c1 $row $c2
    $shp = $dws.Shapes.AddChart2(-1, $type, $rng.Left, $rng.Top, $rng.Width, $rng.Height)
    $shp.Name = $name; $ch = $shp.Chart; $ch.SetSourceData($pt.TableRange1); $ch.ChartType = $type
    Style-Chart $ch $title; return $ch
}
function Style-Bars($ch, [string]$labelFmt, [bool]$legend) {
    $ch.ChartGroups(1).GapWidth = 45; try { $ch.ChartGroups(1).Overlap = -5 } catch { }
    $cols = @($C.Blue, $C.Blue3)
    for ($i = 1; $i -le $ch.SeriesCollection().Count; $i++) {
        $s = $ch.SeriesCollection($i); $s.Format.Fill.Visible = -1; $s.Format.Fill.Solid(); $s.Format.Fill.ForeColor.RGB = $cols[($i - 1) % 2]; $s.Format.Line.Visible = 0
        $s.HasDataLabels = $true; $dl = $s.DataLabels(); $dl.NumberFormat = $labelFmt; $dl.Position = 2
        $dl.Format.TextFrame2.TextRange.Font.Size = 7.5; $dl.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = $C.Text
    }
    $va = $ch.Axes(2); $va.HasMajorGridlines = $false; $va.Delete()
    $ax = $ch.Axes(1); $ax.ReversePlotOrder = $true; $ax.MajorTickMark = -4142; $ax.Format.Line.Visible = -1; $ax.Format.Line.ForeColor.RGB = $C.Border
    $ax.TickLabels.Font.Color = $C.Text; $ax.TickLabels.Font.Size = 8
    $ch.HasLegend = $legend; if ($legend) { $ch.Legend.Position = -4107; $ch.Legend.Font.Size = 8 }
}
$K0 = NF '[>=1000000]#,##0.00,,"M";#,##0,"K"'
# 1. monthly trend (line)
$ch = New-PChart $ptMonth 4 9 5 11 'Monthly net revenue and gross profit (AZN)' 'chtMonthly'
$s = $ch.SeriesCollection(1); $s.Format.Line.ForeColor.RGB = $C.Blue; $s.Format.Line.Weight = 2.5; $s.MarkerStyle = -4142
$s = $ch.SeriesCollection(2); $s.Format.Line.ForeColor.RGB = $C.Blue3; $s.Format.Line.Weight = 2.25; $s.MarkerStyle = -4142
$va = $ch.Axes(2); $va.TickLabels.NumberFormat = $K0; $va.MajorGridlines.Format.Line.ForeColor.RGB = $C.Border; $va.MajorGridlines.Format.Line.Weight = 0.5; $va.Format.Line.Visible = 0
$ax = $ch.Axes(1); $ax.TickLabelSpacing = 3; $ax.MajorTickMark = -4142; $ax.Format.Line.ForeColor.RGB = $C.Border
$ch.HasLegend = $true; $ch.Legend.Position = -4107; $ch.Legend.Font.Size = 8
# 2. channel comparison
$ch = New-PChart $ptChan 57 9 13 15 'Sales channel comparison' 'chtChannel'; Style-Bars $ch $K0 $true
# 3. top 10 products
$ch = New-PChart $ptTop 57 11 5 7 'Top 10 products by net revenue' 'chtTop10'; Style-Bars $ch $K0 $false
# 4. region
$ch = New-PChart $ptRegion 57 11 9 11 'Net revenue by region' 'chtRegion'; Style-Bars $ch $K0 $false
# 5. category
$ch = New-PChart $ptCat 57 11 13 15 'Net revenue and profit by category' 'chtCategory'; Style-Bars $ch $K0 $true

# ---------------- slicer style + slicers ----------------
$sty = 'SlicerStyleDark1'
try {
    $ss = $null; try { $ss = $wb.TableStyles.Item('CL Slicer') } catch { }
    if (-not $ss) { $ss = $wb.TableStyles.Add('CL Slicer') }
    $ss.ShowAsAvailableSlicerStyle = $true; $ss.ShowAsAvailableTableStyle = $false; $ss.ShowAsAvailablePivotTableStyle = $false
    $el = $ss.TableStyleElements
    $e = $el.Item(0); $e.Interior.Color = $C.Navy; $e.Font.Color = $C.White
    $e = $el.Item(1); $e.Font.Color = $C.Blue3; $e.Font.Bold = $true
    $map = @{ 28 = @('1F3A5F', 'DEEBF7'); 29 = @('13294B', '5C6F8A'); 30 = @('2E75B6', 'FFFFFF'); 31 = @('24496F', '9DB0C8'); 32 = @('2B4C75', 'FFFFFF'); 33 = @('3A86C8', 'FFFFFF'); 34 = @('1B3354', '8090A8'); 35 = @('2F5F8F', 'DDDDDD') }
    foreach ($k in $map.Keys) { $e = $el.Item($k); $e.Interior.Color = (Hex $map[$k][0]); $e.Font.Color = (Hex $map[$k][1]); foreach ($bi in 7, 8, 9, 10) { try { $bb = $e.Borders.Item($bi); $bb.LineStyle = 1; $bb.Color = $C.Navy } catch { } } }
    $sty = 'CL Slicer'
} catch { "  custom slicer style failed ($($_.Exception.Message)) - using $sty" }

$left = $dws.Range('B1').Left + 1; $wid = $dws.Range('B1').Width - 2; $topY = $dws.Range('B6').Top + 2
# Year = header toggle (no caption); the other three stack in the sidebar
$specs = @(@('Year', 'Year', 2, 36), @('Sales Channel', 'Sales Channel', 2, 99), @('Category', 'Category', 1, 142), @('Region', 'Region', 1, 250))
foreach ($sp in $specs) {
    $scache = $wb.SlicerCaches.Add2($ptKPI, $sp[0], ('slc' + ($sp[0] -replace ' ', '')))
    foreach ($p in $Pivots) { if ($p.Name -ne 'ptKPI') { $scache.PivotTables.AddPivotTable($p) } }
    try { $scache.CrossFilterType = 2 } catch { "  CrossFilterType not set: $($_.Exception.Message)" }
    try { $scache.SortItems = 2 } catch { "  SortItems not set: $($_.Exception.Message)" }
    if ($sp[0] -eq 'Year') {
        # header toggle, top right, no caption
        $yl = $dws.Range('M2').Left; $yw = $dws.Range('O2').Left + $dws.Range('O2').Width - $yl
        $sl = $scache.Slicers.Add($dws, $MS, 'slYear', 'Year', ($dws.Range('B2').Top + 2), $yl, $yw, $sp[3])
        $sl.Style = $sty; $sl.NumberOfColumns = 2; $sl.RowHeight = [double](22); $sl.DisplayHeader = $false
        continue
    }
    $sl = $scache.Slicers.Add($dws, $MS, ('sl' + ($sp[0] -replace ' ', '')), $sp[1], $topY, $left, $wid, $sp[3])
    $sl.Style = $sty; $sl.NumberOfColumns = $sp[2]; $sl.RowHeight = [double](17); $sl.DisplayHeader = $true
    $topY += $sp[3] + 8
}

# ---------------- view + print ----------------
$dws.Activate(); $win = $xl.ActiveWindow; $win.DisplayGridlines = $false; $win.DisplayHeadings = $false; $win.Zoom = 85; $win.ScrollRow = 1; $win.ScrollColumn = 1
$dws.Range('A1').Select() | Out-Null
try { $ps = $dws.PageSetup; $ps.PrintArea = '$A$1:$P$13'; $ps.Orientation = 2; $ps.Zoom = $false; $ps.FitToPagesWide = 1; $ps.FitToPagesTall = 1 } catch { '  page setup skipped' }
'Dashboard: 6 KPI cards, 5 PivotCharts, 4 slicers (style ' + $sty + ')'
