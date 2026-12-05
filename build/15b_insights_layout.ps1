# =====================================================================
#  15b_insights_layout.ps1 (dot-sourced) - lays out executive summary,
#  priorities and the 9 insight cards with live check formulas.
# =====================================================================
$ws = Get-Sheet $wb 'Business Insights'; $ws.Cells.Clear() | Out-Null; Set-SheetBase $ws '2E7D5B'
Set-Title $ws 'Business Insights & Recommendations' 'Nine findings calculated from tblClean (completed orders, Jan 2024 - Dec 2025). Narrative figures were computed at build time; LIVE CHECK cells are formulas that recalculate with the data.' 7
$w = @{ 1 = 2; 2 = 5; 3 = 26; 4 = 100; 5 = 2; 6 = 34; 7 = 13 }; foreach ($k in $w.Keys) { $ws.Columns.Item($k).ColumnWidth = [double]$w[$k] }
$ws.Columns.Item(4).WrapText = $true
$pctF = $F.Pct; $pctS = (NF '+0.0%;-0.0%;0.0%')
$Hd = $script:Head

# ---------- executive summary ----------
Set-Section $ws 5 2 6 'Executive summary'
$sum = @(
    "FY2025 net revenue was $(K $Hd['Net revenue (AZN)'][1]) AZN ($(SPct $Hd['Net revenue (AZN)'][3]) YoY) and gross profit $(K $Hd['Gross profit (AZN)'][1]) AZN ($(SPct $Hd['Gross profit (AZN)'][3])); gross margin improved to $(P $Hd['Profit margin'][1]).",
    "Growth was driven by more customers ($(SPct $Hd['Active customers (UNIQUE + FILTER)'][3]) active customers) and more orders; the average basket did not grow ($(SPct $Hd['Average order value (AVERAGEIFS)'][3])).",
    'Main profit risks: discounts deeper than 20% (loss-making in Electronics) and thin-margin electronic devices that dominate revenue.',
    'Main opportunities: the Mobile App channel, the Furniture category and the loyal-customer base, which already produces most of the revenue.'
)
for ($i = 0; $i -lt $sum.Count; $i++) { $c1 = $ws.Cells.Item(6 + $i, 3); $c1.Value2 = [string][char]0x25A0; $c1.HorizontalAlignment = -4152; $c1.VerticalAlignment = -4160; $c1.Font.Color = $C.Blue2; $c1.Font.Size = 8
    $c2 = $ws.Cells.Item(6 + $i, 4); $c2.Value2 = $sum[$i]; $c2.Font.Size = 10; $c2.VerticalAlignment = -4160 }

# ---------- priorities ----------
Set-Section $ws 11 2 6 'Top 5 priorities for management'
$hr = Put $ws 12 2 (To-2D @(, @('#', 'Area / owner', 'Action', '', 'KPI to track', 'Insight')) 6); Set-HeaderStyle $hr
$pri = @(
    @('1', 'Pricing / Commercial', 'Cap standard discounts at 20% (15% for Electronics); require manager approval above the cap and stop stacking campaign + marketplace discounts.', 'Margin of orders above 20% discount; share of orders above 20%', '#3'),
    @('2', 'Category management', 'Recover Electronics device margin: supplier rebates on the top-4 devices, a margin floor for device promotions, accessory attach target for every phone/laptop sale.', 'Electronics margin; accessory attach rate', '#2'),
    @('3', 'Digital / Marketing', 'Move promotional budget from Marketplace to Mobile App offers; renegotiate Marketplace commission and discount participation; analyse Marketplace return reasons.', 'App share of revenue; Marketplace margin and return rate', '#4'),
    @('4', 'CRM / Loyalty', 'Launch a tiered loyalty programme with VIP service for the top 10% and a 30-day second-purchase campaign for first-time buyers.', 'Repeat-customer rate; top-20% revenue share; churn of top customers', '#7'),
    @('5', 'Operations', 'Cut Furniture returns (product content, delivery-damage checks, assembly) and Cash-on-Delivery cancellations (confirmation calls); staff and stock for Nov-Dec and March peaks.', 'Furniture return rate; COD cancellation rate; peak-season stock-outs', '#5 #8 #9')
)
$pr = Put $ws 13 2 (To-2D $pri 6); (Rg $ws 13 6 17 6).Value2 = $null
for ($i = 0; $i -lt 5; $i++) { $ws.Cells.Item(13 + $i, 6).Value2 = $pri[$i][3]; $ws.Cells.Item(13 + $i, 7).Value2 = $pri[$i][4]; $ws.Cells.Item(13 + $i, 5).Value2 = $null; $ws.Cells.Item(13 + $i, 4).Value2 = $pri[$i][2] }
$body = Rg $ws 13 2 17 7; Set-BodyStyle $body; $body.VerticalAlignment = -4108; $body.WrapText = $true
(Rg $ws 13 2 17 2).Font.Bold = $true; (Rg $ws 13 2 17 2).Font.Color = $C.Blue2; (Rg $ws 13 2 17 2).HorizontalAlignment = -4108
(Rg $ws 13 3 17 3).Font.Bold = $true; (Rg $ws 13 6 17 6).Font.Size = 9; (Rg $ws 13 7 17 7).HorizontalAlignment = -4108
(Rg $ws 13 2 17 7).Rows.AutoFit() | Out-Null

# ---------- insight cards ----------
$r = 20
Set-Section $ws ($r - 1) 2 6 'Insights'
$labels = @('What happened', 'What the data shows', 'Why it matters', 'What management should do')
for ($n = 0; $n -lt $Insights.Count; $n++) {
    $it = $Insights[$n]
    $hdr = Rg $ws $r 2 $r 4; $hdr.Interior.Color = $C.Navy; $hdr.Font.Color = $C.White; $hdr.Font.Bold = $true; $hdr.Font.Size = 11
    $ws.Cells.Item($r, 2).Value2 = "#$($n + 1)"; $ws.Cells.Item($r, 3).Value2 = $it[0]; $ws.Rows.Item($r).RowHeight = [double]24; $hdr.VerticalAlignment = -4108
    $lh = Rg $ws $r 6 $r 7; $lh.Interior.Color = $C.Blue4; $lh.Font.Bold = $true; $lh.Font.Size = 8; $lh.Font.Color = $C.Navy
    $ws.Cells.Item($r, 6).Value2 = 'LIVE CHECK (formula on tblClean)'
    for ($j = 0; $j -lt 4; $j++) {
        $rr = $r + 1 + $j
        $lc = $ws.Cells.Item($rr, 3); $lc.Value2 = $labels[$j]; $lc.Font.Bold = $true; $lc.Font.Size = 9; $lc.Font.Color = $C.Navy; $lc.VerticalAlignment = -4160; $lc.IndentLevel = 1
        $tc = $ws.Cells.Item($rr, 4); $tc.Value2 = $it[1 + $j]; $tc.Font.Size = 10; $tc.VerticalAlignment = -4160
        if ($j -eq 3) { $tc.Font.Color = $C.Blue; $tc.Font.Bold = $true }
        if ($j -eq 1) { (Rg $ws $rr 3 $rr 4).Interior.Color = $C.Blue5 }
    }
    for ($m = 0; $m -lt 2; $m++) {
        $rr = $r + 1 + $m; $lab = $ws.Cells.Item($rr, 6); $lab.Value2 = $it[5 + 3 * $m]; $lab.Font.Size = 9; $lab.Font.Color = $C.Muted; $lab.WrapText = $true; $lab.VerticalAlignment = -4160
        $val = $ws.Cells.Item($rr, 7); $val.Formula2 = $it[6 + 3 * $m]; $val.Font.Bold = $true; $val.Font.Color = $C.Navy; $val.VerticalAlignment = -4160; $val.HorizontalAlignment = -4152
        if ($it[7 + 3 * $m] -eq 'pctS') { $val.NumberFormat = $pctS } else { $val.NumberFormat = $pctF }
    }
    (Rg $ws ($r + 1) 3 ($r + 4) 4).Rows.AutoFit() | Out-Null
    for ($j = 1; $j -le 4; $j++) { $rw = $ws.Rows.Item($r + $j); if ($rw.RowHeight -lt 30) { $rw.RowHeight = [double]30 } else { $rw.RowHeight = [double]($rw.RowHeight + 4) } }
    $b = (Rg $ws ($r + 4) 2 ($r + 4) 7).Borders.Item(9); $b.LineStyle = 1; $b.Color = $C.Border
    $r += 7
}
$ws.Cells.Item($r, 3).Value2 = 'Method note: figures use completed orders only (returned and cancelled orders excluded from revenue). Gross profit = net revenue - quantity x unit cost (no operating costs). The discount-cap scenario in #3 assumes unchanged volume and is an upper bound, not a forecast.'
$ws.Cells.Item($r, 3).Font.Size = 8.5; $ws.Cells.Item($r, 3).Font.Italic = $true; $ws.Cells.Item($r, 3).Font.Color = $C.Muted; $ws.Cells.Item($r, 3).WrapText = $false
$ws.Activate(); $xl.ActiveWindow.Zoom = 90; $xl.ActiveWindow.ScrollRow = 1; $ws.Range('A1').Select() | Out-Null
