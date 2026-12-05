# =====================================================================
#  15_build_insights.ps1 - Business Insights sheet.
#  Narrative numbers are read from the recalculated Analysis tables at build
#  time; every insight also carries two LIVE check formulas on tblClean.
# =====================================================================
. (Join-Path $PSScriptRoot '10_helpers.ps1')
$xl = Open-Excel
try {
    $wb = $xl.Workbooks.Open($WorkbookPath); $xl.CalculateFull()
    $an = Get-Sheet $wb 'Analysis'
    if ($an.Range('C5').Value2 -ne 'Completed') { throw 'Analysis scope must be Completed when building insights' }
    # ---- read analysis tables into lookups: T['anaRegion']['Baku'][col] (col 1 = first value column)
    $T = @{}
    foreach ($nm in 'anaMonthly', 'anaRegion', 'anaCategory', 'anaDiscount', 'anaHeat', 'anaChannel', 'anaPayment', 'anaCustKpi', 'anaFreq', 'anaAge') {
        $v = $wb.Names.Item($nm).RefersToRange.Value2; $d = @{}
        for ($i = 1; $i -le $v.GetLength(0); $i++) { $key = [string]$v[$i, 1]; if ($nm -eq 'anaDiscount') { $key = ([double]$v[$i, 1]).ToString('0.00', $inv) }; if ($nm -eq 'anaFreq') { $key = [string]$v[$i, 1] }
            $row = @(); for ($j = 2; $j -le $v.GetLength(1); $j++) { $row += , $v[$i, $j] }; $d[$key] = $row }
        $T[$nm] = $d
    }
    $hv = $an.Range('B9:F19').Value2; $H = @{}; for ($i = 1; $i -le 11; $i++) { $H[[string]$hv[$i, 1]] = @($hv[$i, 2], $hv[$i, 3], $hv[$i, 4], $hv[$i, 5]) }
    function P([double]$x, [int]$d = 1) { return ($x * 100).ToString("0.$('0' * $d)", $inv) + '%' }
    function SPct([double]$x) { $s = ($x * 100).ToString('0.0', $inv); if ($x -ge 0) { return "+$s%" } else { return "$s%" } }
    function K([double]$x) { if ([math]::Abs($x) -ge 1e6) { return ($x / 1e6).ToString('0.00', $inv) + 'M' } elseif ([math]::Abs($x) -ge 1e3) { return ($x / 1e3).ToString('0', $inv) + 'K' } else { return $x.ToString('0', $inv) } }
    function N([double]$x) { return $x.ToString('#,##0', $inv) }

    $rev = $H['Net revenue (AZN)']; $prof = $H['Gross profit (AZN)']; $mar = $H['Profit margin']; $ord = $H['Orders']; $aov = $H['Average order value (AVERAGEIFS)']; $cus = $H['Active customers (UNIQUE + FILTER)']
    $cat = $T['anaCategory']; $disc = $T['anaDiscount']; $heat = $T['anaHeat']; $chn = $T['anaChannel']; $reg = $T['anaRegion']; $pay = $T['anaPayment']; $ck = $T['anaCustKpi']; $fq = $T['anaFreq']; $mo = $T['anaMonthly']
    $elec = $cat['Electronics']; $furn = $cat['Furniture']; $offc = $cat['Office Supplies']
    $hiDiscOrders = $disc['0.25'][0] + $disc['0.30'][0]; $hiDiscShare = $disc['0.25'][1] + $disc['0.30'][1]
    $moKeys = @($mo.Keys)   # Month labels are serials; compute Nov/Dec share from the 24 rows
    $nd = 0.0; $decRev = 0.0; $decProf = 0.0; $janFeb = @(); $allM = 0.0
    foreach ($k in $moKeys) { $dt = [datetime]::FromOADate([double]$k); $r = $mo[$k]; $allM += $r[0]; if ($dt.Month -ge 11) { $nd += $r[0] }; if ($dt.Month -eq 12) { $decRev += $r[0]; $decProf += $r[1] }; if ($dt.Month -le 2) { $janFeb += $r[0] } }
    $mar24 = $mo[[string](([datetime]'2024-03-01').ToOADate())]; $feb24 = $mo[[string](([datetime]'2024-02-01').ToOADate())]
    $mar25 = $mo[[string](([datetime]'2025-03-01').ToOADate())]; $feb25 = $mo[[string](([datetime]'2025-02-01').ToOADate())]
    $top3 = $reg['Baku'][1] + ($T['anaRegion']['Absheron-Khizi'][1]) ; $bakuShare = $reg['Baku'][1]
    # product-level facts from the Analysis product table (B name, C id, D category, ..., F revenue, G profit, H margin)
    $pv = $wb.Names.Item('anaProduct').RefersToRange.Value2; $prods = @()
    for ($i = 1; $i -le $pv.GetLength(0); $i++) { $prods += [pscustomobject]@{ Name = $pv[$i, 1]; Cat = $pv[$i, 3]; Rev = [double]$pv[$i, 5]; Prof = [double]$pv[$i, 6]; Mar = [double]$pv[$i, 7] } }
    $watch = @($prods | Where-Object { $_.Mar -lt 0.15 }); $watchElec = @($watch | Where-Object { $_.Cat -eq 'Electronics' }).Count
    $top4 = @($prods | Sort-Object Rev -Descending | Select-Object -First 4); $top4Watch = @($top4 | Where-Object { $_.Mar -lt 0.15 }).Count
    $top4Min = ($top4 | Measure-Object Mar -Minimum).Minimum; $top4Max = ($top4 | Measure-Object Mar -Maximum).Maximum
    $topProfit = ($prods | Sort-Object Prof -Descending | Select-Object -First 1).Name
    $accM = $xl.Evaluate('SUMIFS(tblClean[Profit],tblClean[Subcategory],"Accessories",tblClean[Order Status],"Completed")/SUMIFS(tblClean[Net Revenue],tblClean[Subcategory],"Accessories",tblClean[Order Status],"Completed")')
    $deepCamp = $xl.Evaluate('COUNTIFS(tblClean[Discount],">="&0.25,tblClean[Campaign Period],"<>Regular",tblClean[Order Status],"Completed")/COUNTIFS(tblClean[Discount],">="&0.25,tblClean[Order Status],"Completed")')
    $decDisc = $xl.Evaluate('SUMIFS(tblClean[Discount Amount],tblClean[Month],12,tblClean[Order Status],"Completed")/SUMIFS(tblClean[Gross Sales],tblClean[Month],12,tblClean[Order Status],"Completed")')
    $avgDisc = $H['Average discount (weighted)'][2]
    $regM = @($reg.Values | ForEach-Object { [double]$_[3] }); $regMin = ($regM | Measure-Object -Minimum).Minimum; $regMax = ($regM | Measure-Object -Maximum).Maximum
    $capGain = $xl.Evaluate('SUMPRODUCT((tblClean[Order Status]="Completed")*(tblClean[Discount]>0.2)*tblClean[Gross Sales]*(tblClean[Discount]-0.2))')

    $ins = @(
        @('Growth is volume-led, not basket-led',
          "Net revenue grew $(SPct $rev[3]) year over year ($(K $rev[0]) to $(K $rev[1]) AZN) and gross profit grew faster, $(SPct $prof[3]).",
          "Orders rose $(SPct $ord[3]) and active customers $(SPct $cus[3]), while average order value was flat ($(SPct $aov[3]); $(N $aov[0]) vs $(N $aov[1]) AZN). Margin improved from $(P $mar[0]) to $(P $mar[1]).",
          'All growth came from more customers and more orders. Basket size is a lever that has not been used yet, and acquisition-led growth is more expensive to sustain.',
          'Keep acquisition spend focused on the channels that drive new customers (Mobile App), and add basket-building tactics: bundles (phone + case + charger), "complete the set" offers in Furniture, free delivery thresholds.',
          'Net revenue YoY (2025 vs 2024)', '=SUMIFS(tblClean[Net Revenue],tblClean[Year],2025,tblClean[Order Status],"Completed")/SUMIFS(tblClean[Net Revenue],tblClean[Year],2024,tblClean[Order Status],"Completed")-1', 'pctS',
          'Avg order value YoY', '=AVERAGEIFS(tblClean[Net Revenue],tblClean[Year],2025,tblClean[Order Status],"Completed")/AVERAGEIFS(tblClean[Net Revenue],tblClean[Year],2024,tblClean[Order Status],"Completed")-1', 'pctS'),
        @('Electronics drives revenue but dilutes margin',
          "Electronics is the largest category with $(P $elec[1]) of net revenue ($(K $elec[0]) AZN) but earns only a $(P $elec[3]) margin, versus $(P $mar[2]) for the business overall.",
          "Electronics delivers $(P $elec[4]) of gross profit. $(if ($watchElec -eq $watch.Count) { "All $($watch.Count)" } else { "$watchElec of the $($watch.Count)" }) products on the Analysis watch-list (margin below 15%) are electronics, including $(if ($top4Watch -eq 4) { "all 4" } else { "$top4Watch" }) of the largest SKUs by revenue ($(P $top4Min)-$(P $top4Max) margin). The Accessories subcategory in the same category earns a $(P $accM) margin.",
          'A large share of sales effort and working capital sits in products that barely cover cost. A small extra discount or cost increase turns them loss-making.',
          'Negotiate supplier costs / rebates on the top-4 devices, set a margin floor for device promotions, and make accessory attachment (cases, chargers, earbuds) a KPI for every phone and laptop sale.',
          'Electronics share of net revenue', '=SUMIFS(tblClean[Net Revenue],tblClean[Category],"Electronics",tblClean[Order Status],"Completed")/SUMIFS(tblClean[Net Revenue],tblClean[Order Status],"Completed")', 'pct',
          'Electronics profit margin', '=SUMIFS(tblClean[Profit],tblClean[Category],"Electronics",tblClean[Order Status],"Completed")/SUMIFS(tblClean[Net Revenue],tblClean[Category],"Electronics",tblClean[Order Status],"Completed")', 'pct'),
        @('Discounts above 20% destroy profit',
          "Margin falls steadily with discount depth: $(P $disc['0.00'][6]) with no discount, $(P $disc['0.20'][6]) at 20%, $(P $disc['0.25'][6]) at 25% and $(P $disc['0.30'][6]) at 30%.",
          "$(N $hiDiscOrders) completed orders ($(P $hiDiscShare) of orders) were sold at 25-30% off. In the 21-30% band Electronics runs at $(P $heat['Electronics'][3]) margin and Home Appliances at $(P $heat['Home Appliances'][3]) - every such sale loses money.",
          "$(P $deepCamp) of the 25-30% orders fell in campaign periods (Year-End Sale, Novruz) that cover only 39 of 365 days, and Marketplace has the deepest average discount. These sales add revenue but no profit, and train customers to wait for promotions.",
          "Cap standard discounts at 20% (15% for Electronics) with manager approval above the cap. Illustrative upper bound: had the 25-30% orders been capped at 20% with unchanged volume, gross profit would have been $(K $capGain) AZN higher ($(SPct ($capGain / $prof[2])) on total profit).",
          'Margin at 0% discount', '=SUMIFS(tblClean[Profit],tblClean[Discount],0,tblClean[Order Status],"Completed")/SUMIFS(tblClean[Net Revenue],tblClean[Discount],0,tblClean[Order Status],"Completed")', 'pct',
          'Margin at 25-30% discount', '=SUMIFS(tblClean[Profit],tblClean[Discount],">="&0.25,tblClean[Order Status],"Completed")/SUMIFS(tblClean[Net Revenue],tblClean[Discount],">="&0.25,tblClean[Order Status],"Completed")', 'pct'),
        @('Mobile App is the growth engine; Marketplace is the weakest channel',
          "Mobile App net revenue grew $(SPct $chn['Mobile App'][2]) ($(K $chn['Mobile App'][0]) to $(K $chn['Mobile App'][1]) AZN) and is now $(P $chn['Mobile App'][3]) of 2025 revenue. In-Store ($(SPct $chn['In-Store'][2])) and Marketplace ($(SPct $chn['Marketplace'][2])) declined.",
          "Marketplace has the lowest margin ($(P $chn['Marketplace'][4])), the deepest average discount ($(P $chn['Marketplace'][6])) and the highest return rate ($(P $chn['Marketplace'][7]) vs $(P $chn['Website'][7]) on the Website). Mobile App has the lowest cancellation rate ($(P $chn['Mobile App'][8])).",
          'Customers are moving to the app on their own. Marketplace sales are bought with discounts and generate costly returns.',
          'Shift promotional budget from Marketplace to app-exclusive offers and push notifications; renegotiate Marketplace commission / discount participation, and review its return reasons. Keep In-Store for high-value assisted sales.',
          'Mobile App revenue YoY', '=SUMIFS(tblClean[Net Revenue],tblClean[Sales Channel],"Mobile App",tblClean[Year],2025,tblClean[Order Status],"Completed")/SUMIFS(tblClean[Net Revenue],tblClean[Sales Channel],"Mobile App",tblClean[Year],2024,tblClean[Order Status],"Completed")-1', 'pctS',
          'Marketplace return rate', '=COUNTIFS(tblClean[Sales Channel],"Marketplace",tblClean[Order Status],"Returned")/COUNTIFS(tblClean[Sales Channel],"Marketplace")', 'pct'),
        @('Strong seasonality: Nov-Dec peak, March Novruz spike, Jan-Feb trough',
          "November and December generate $(P ($nd / $allM)) of annual net revenue (2 of 12 months). March revenue jumps $(SPct ($mar24[0] / $feb24[0] - 1)) (2024) and $(SPct ($mar25[0] / $feb25[0] - 1)) (2025) over February with Novruz shopping.",
          "December is the biggest month but the least profitable: December margin is $(P ($decProf / $decRev)) vs $(P $mar[2]) on average, because year-end campaigns push the average discount to $(P $decDisc) (vs $(P $avgDisc) for the year). January and February are the weakest months ($(K ($janFeb | Measure-Object -Minimum).Minimum)-$(K ($janFeb | Measure-Object -Maximum).Maximum) AZN).",
          'Stock, staffing and cash flow must be planned around three peaks. Peak-season discounting is giving away a large part of the extra profit.',
          'Build inventory and delivery capacity from October; set campaign discount budgets by category (protect Electronics margin in December); plan Novruz home/furniture campaigns in early March; use Jan-Feb for clearance and loyalty activities.',
          'Nov-Dec share of annual revenue', '=SUMPRODUCT((tblClean[Month]>=11)*(tblClean[Order Status]="Completed")*tblClean[Net Revenue])/SUMIFS(tblClean[Net Revenue],tblClean[Order Status],"Completed")', 'pct',
          'December profit margin', '=SUMIFS(tblClean[Profit],tblClean[Month],12,tblClean[Order Status],"Completed")/SUMIFS(tblClean[Net Revenue],tblClean[Month],12,tblClean[Order Status],"Completed")', 'pct'),
        @('Baku dominates; regional performance is diverging',
          "Baku generates $(P $bakuShare) of net revenue; together with Absheron-Khizi (Sumgait, Khirdalan) the capital area is $(P $top3).",
          "Outside the capital, Shirvan-Salyan ($(SPct $reg['Shirvan-Salyan'][8])), Central Aran ($(SPct $reg['Central Aran'][8])) and Lankaran-Astara ($(SPct $reg['Lankaran-Astara'][8])) grew, while Guba-Khachmaz ($(SPct $reg['Guba-Khachmaz'][8])), Shaki-Zagatala ($(SPct $reg['Shaki-Zagatala'][8])) and Nakhchivan ($(SPct $reg['Nakhchivan'][8])) declined. Margins are similar everywhere ($(P $regMin)-$(P $regMax)).",
          'Concentration in one city is a risk, and the declining regions point to local problems (store operations, delivery coverage, competition) rather than pricing.',
          'Run a root-cause review in the three declining regions (traffic, stock availability, delivery times); extend app marketing and delivery coverage to the regions that are already growing.',
          'Baku share of net revenue', '=SUMIFS(tblClean[Net Revenue],tblClean[Region],"Baku",tblClean[Order Status],"Completed")/SUMIFS(tblClean[Net Revenue],tblClean[Order Status],"Completed")', 'pct',
          'Guba-Khachmaz revenue YoY', '=SUMIFS(tblClean[Net Revenue],tblClean[Region],"Guba-Khachmaz",tblClean[Year],2025,tblClean[Order Status],"Completed")/SUMIFS(tblClean[Net Revenue],tblClean[Region],"Guba-Khachmaz",tblClean[Year],2024,tblClean[Order Status],"Completed")-1', 'pctS'),
        @('A small group of loyal customers carries the business',
          "The top 20% of customers generate $(P $ck['Revenue share - top 20% of customers'][0]) of net revenue and the top 10% generate $(P $ck['Revenue share - top 10% of customers'][0]).",
          "Loyal customers (7+ orders) are $(P $fq['Loyal (7+)'][3]) of active customers but $(P $fq['Loyal (7+)'][5]) of revenue. One-time buyers are $(P $fq['One-time buyers'][3]) of customers but only $(P $fq['One-time buyers'][5]) of revenue. $(P $ck['Repeat customers (2+ orders)'][0]) of customers ordered more than once.",
          'Losing a few top customers would hit revenue hard, while a quarter of new customers never return.',
          'Launch a tiered loyalty programme (VIP service for the top 10%), monitor top-customer churn monthly, and run a second-purchase campaign for one-time buyers within 30 days of their first order.',
          'Revenue share of top 20% customers', '=LET(ids,UNIQUE(FILTER(tblClean[Customer ID],tblClean[Order Status]="Completed")),rv,SUMIFS(tblClean[Net Revenue],tblClean[Customer ID],ids,tblClean[Order Status],"Completed"),s,SORT(rv,,-1),SUM(TAKE(s,ROUND(ROWS(s)*0.2,0)))/SUM(s))', 'pct',
          'Repeat-customer rate', '=LET(ids,UNIQUE(FILTER(tblClean[Customer ID],tblClean[Order Status]="Completed")),o,COUNTIFS(tblClean[Customer ID],ids,tblClean[Order Status],"Completed"),SUM(--(o>=2))/ROWS(ids))', 'pct'),
        @('Furniture: fastest-growing, high-margin - but returns are a problem',
          "Furniture revenue grew $(SPct $furn[8]), the fastest of all categories, at a $(P $furn[3]) margin. The $($topProfit) is the #1 product in the whole range by gross profit.",
          "Furniture has the highest return rate ($(P $furn[7]) of orders vs $(P $H['Return rate (share of all orders)'][2]) company-wide) and the highest average discount ($(P $furn[5])). Office Supplies has the best margin ($(P $offc[3])) but is only $(P $offc[1]) of revenue.",
          'Furniture is the best opportunity for profitable growth, but returns of bulky items are expensive (reverse logistics, damage) and erase part of the margin.',
          'Invest in Furniture range and marketing; attack returns (better product photos and dimensions, delivery-damage checks, assembly service). Reduce blanket Furniture discounts. Cross-sell Office Supplies with Office Furniture.',
          'Furniture return rate', '=COUNTIFS(tblClean[Category],"Furniture",tblClean[Order Status],"Returned")/COUNTIFS(tblClean[Category],"Furniture")', 'pct',
          'Furniture revenue YoY', '=SUMIFS(tblClean[Net Revenue],tblClean[Category],"Furniture",tblClean[Year],2025,tblClean[Order Status],"Completed")/SUMIFS(tblClean[Net Revenue],tblClean[Category],"Furniture",tblClean[Year],2024,tblClean[Order Status],"Completed")-1', 'pctS'),
        @('Installment cards enable big-ticket sales; Cash on Delivery leaks orders',
          "Installment cards are $(P $pay['Installment Card'][1]) of orders but $(P $pay['Installment Card'][3]) of net revenue, with an average order of $(N $pay['Installment Card'][4]) AZN vs $(N $pay['Debit Card'][4]) AZN for debit cards.",
          "$(N $pay['Installment Card'][5]) of the large orders (1,500+ AZN) were paid by installment card - more than any other method. Cash on Delivery has the highest cancellation rate ($(P $pay['Cash on Delivery'][6])) against $(P $pay['Credit Card'][6]) for credit cards.",
          'Installment availability is a key enabler for expensive appliances, furniture and laptops. Cancelled COD orders waste picking and delivery capacity.',
          'Promote 0% installment offers on big-ticket categories (with the bank partner bearing part of the cost), and add order confirmation calls / small prepayment for COD orders above a threshold.',
          'Installment share of net revenue', '=SUMIFS(tblClean[Net Revenue],tblClean[Payment Method],"Installment Card",tblClean[Order Status],"Completed")/SUMIFS(tblClean[Net Revenue],tblClean[Order Status],"Completed")', 'pct',
          'Cash-on-Delivery cancellation rate', '=COUNTIFS(tblClean[Payment Method],"Cash on Delivery",tblClean[Order Status],"Cancelled")/COUNTIFS(tblClean[Payment Method],"Cash on Delivery")', 'pct')
    )
    $script:Insights = $ins; $script:CapGain = $capGain; $script:Head = $H
    . (Join-Path $PSScriptRoot '15b_insights_layout.ps1')
    $wb.Save(); 'Business Insights built.'
}
finally { Close-Excel $xl $wb }
