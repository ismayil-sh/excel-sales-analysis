# =====================================================================
#  12_build_quality.ps1 - Data Quality sheet: live Raw-vs-Clean checks,
#  missing-value profile and a formula cleaning workbench.
# =====================================================================
. (Join-Path $PSScriptRoot '10_helpers.ps1')
$xl = Open-Excel
try {
    $wb = $xl.Workbooks.Open($WorkbookPath)
    $ws = Get-Sheet $wb 'Data Quality'; $ws.Cells.Clear() | Out-Null; Set-SheetBase $ws 'B9770E'
    Set-Title $ws 'Data Quality Report' 'Every number on this sheet is a live formula over tblRaw (source) and tblClean (Power Query output). Status turns red if a future refresh re-introduces a problem.' 10
    $w = @{ 1 = 2; 2 = 4; 3 = 34; 4 = 15; 5 = 46; 6 = 11; 7 = 11; 8 = 12; 9 = 9; 10 = 44 }
    foreach ($k in $w.Keys) { $ws.Columns.Item($k).ColumnWidth = $w[$k] }

    # ---------------- KPI tiles -------------------------------------------------------
    $tiles = @(
        @(3, 3, 'RAW ROWS', '=ROWS(tblRaw)'),
        @(4, 5, 'DUPLICATES REMOVED', '=ROWS(tblRaw)-COUNTIFS(tblRaw[Quantity],"<=0")-ROWS(tblClean)'),
        @(6, 7, 'INVALID ROWS REMOVED', '=COUNTIFS(tblRaw[Quantity],"<=0")'),
        @(8, 9, 'CLEAN ROWS', '=ROWS(tblClean)'),
        @(10, 10, 'CHECKS PASSED', '=COUNTIF($I$13:$I$41,"PASS")&" / "&COUNTA($I$13:$I$41)'))
    foreach ($t in $tiles) {
        $lab = Rg $ws 5 $t[0] 5 $t[1]; $lab.Merge(); $lab.Value2 = $t[2]; $lab.Font.Size = 8; $lab.Font.Bold = $true; $lab.Font.Color = $C.Muted
        $val = Rg $ws 6 $t[0] 6 $t[1]; $val.Merge(); $val.Formula2 = $t[3]; $val.Font.Size = 20; $val.Font.Bold = $true; $val.Font.Color = $C.Navy; $val.NumberFormat = (NF '#,##0')
        $box = Rg $ws 5 $t[0] 6 $t[1]; $box.Interior.Color = $C.Blue5; $box.HorizontalAlignment = -4131; $box.IndentLevel = 1
        $bl = $box.Borders.Item(7); $bl.LineStyle = 1; $bl.Weight = -4138; $bl.Color = $C.Blue2
    }
    $ws.Rows.Item(5).RowHeight = 18; $ws.Rows.Item(6).RowHeight = 34
    $n = $ws.Cells.Item(7, 3); $n.Value2 = 'Reconciliation: raw rows - invalid rows - duplicate rows = clean rows. Duplicates include 30 near-duplicates that only become identical after trimming / case standardisation.'; $n.Font.Size = 8.5; $n.Font.Italic = $true; $n.Font.Color = $C.Muted

    # ---------------- checks table ----------------------------------------------------
    Set-Section $ws 10 2 9 'Data quality checks - raw vs clean'
    $hdr = @('#', 'Check', 'Column', 'Detection formula (live FORMULATEXT)', 'Raw Data', 'Clean Data', 'Unknown / defaulted', 'Status', 'Treatment (Power Query qCleanSales)')
    $hr = Put $ws 12 2 (To-2D @(, $hdr) 9); Set-HeaderStyle $hr
    $ch = '{"In-Store","Website","Mobile App","Marketplace"}'
    $pmL = '{"Cash","Debit Card","Credit Card","Installment Card","Mobile Wallet","Cash on Delivery"}'
    $stL = '{"Completed","Returned","Cancelled"}'
    $checks = @(
        @('Exact duplicate rows', '(all)', '=ROWS(tblRaw)-ROWS(UNIQUE(tblRaw))', '=ROWS(tblClean[[Order ID]:[Order Status]])-ROWS(UNIQUE(tblClean[[Order ID]:[Order Status]]))', '', 'Table.Distinct after standardisation - also catches near-duplicates (extra spaces / case)'),
        @('Duplicate Order IDs', 'Order ID', '=ROWS(tblRaw[Order ID])-ROWS(UNIQUE(tblRaw[Order ID]))', '=ROWS(tblClean[Order ID])-ROWS(UNIQUE(tblClean[Order ID]))', '', 'Verified: exactly one row per Order ID after de-duplication'),
        @('Order Date stored as text', 'Order Date', '=SUMPRODUCT(--ISTEXT(tblRaw[Order Date]))', '=SUMPRODUCT(--ISTEXT(tblClean[Order Date]))', '', 'fnDate parses dd/mm/yyyy, yyyy.mm.dd, dd-mm-yyyy and "Mmm d, yyyy"'),
        @('Order Date contains a time stamp', 'Order Date', '=SUMPRODUCT(--(IFERROR(tblRaw[Order Date]-INT(tblRaw[Order Date]),0)>0))', '=SUMPRODUCT(--(tblClean[Order Date]-INT(tblClean[Order Date])>0))', '', 'Date.From() keeps the date part only'),
        @('Order Date outside 2024-2025', 'Order Date', '=COUNTIFS(tblRaw[Order Date],">="&DATE(2026,1,1))+COUNTIFS(tblRaw[Order Date],"<"&DATE(2024,1,1))', '=COUNTIFS(tblClean[Order Date],">="&DATE(2026,1,1))+COUNTIFS(tblClean[Order Date],"<"&DATE(2024,1,1))', '', 'Year typos (2042 for 2024): year replaced by the year encoded in the Order ID'),
        @('Order year <> year in Order ID (MID)', 'Order ID', '=SUMPRODUCT(ISNUMBER(tblRaw[Order Date])*(IFERROR(YEAR(tblRaw[Order Date]),0)<>--MID(tblRaw[Order ID],5,4)))', '=SUMPRODUCT(--(YEAR(tblClean[Order Date])<>--MID(tblClean[Order ID],5,4)))', '', 'Integrity check: ORD-2024-00001 must be dated 2024'),
        @('Customer Name missing', 'Customer Name', '=COUNTBLANK(tblRaw[Customer Name])', '=COUNTBLANK(tblClean[Customer Name])', '=COUNTIF(tblClean[Customer Name],"Unknown")', 'Recovered from the same Customer ID on other orders; otherwise "Unknown"'),
        @('Customer Name has extra spaces', 'Customer Name', '=SUMPRODUCT(--(LEN(tblRaw[Customer Name])<>LEN(TRIM(tblRaw[Customer Name]))))', '=SUMPRODUCT(--(LEN(tblClean[Customer Name])<>LEN(TRIM(tblClean[Customer Name]))))', '', 'fnTrim = Excel TRIM(CLEAN()): trims ends, collapses inner spaces'),
        @('Customer Name capitalisation', 'Customer Name', '=SUMPRODUCT(--NOT(EXACT(TRIM(tblRaw[Customer Name]),PROPER(TRIM(tblRaw[Customer Name])))))', '=SUMPRODUCT(--NOT(EXACT(tblClean[Customer Name],PROPER(tblClean[Customer Name]))))', '', 'Text.Proper(..., "en-US") - culture fixed to avoid the Azerbaijani dotless-i problem'),
        @('Gender blank or non-standard code', 'Gender', '=SUMPRODUCT(--NOT(EXACT(tblRaw[Gender],"Male")+EXACT(tblRaw[Gender],"Female")))', '=SUMPRODUCT(--NOT(EXACT(tblClean[Gender],"Male")+EXACT(tblClean[Gender],"Female")+EXACT(tblClean[Gender],"Unknown")))', '=COUNTIF(tblClean[Gender],"Unknown")', 'M / f / MALE -> Male, Female; blanks recovered from customer, else "Unknown"'),
        @('Age blank, text or outside 18-85', 'Age', '=COUNTBLANK(tblRaw[Age])+SUMPRODUCT(--ISTEXT(tblRaw[Age]))+COUNTIFS(tblRaw[Age],"<18")+COUNTIFS(tblRaw[Age],">85")', '=SUMPRODUCT(--ISTEXT(tblClean[Age]))+COUNTIFS(tblClean[Age],"<18")+COUNTIFS(tblClean[Age],">85")', '=COUNTBLANK(tblClean[Age])', '"N/A", 0, 150, 999 -> null, then recovered from the customer''s other orders; unrecoverable stay blank ("Unknown" age group)'),
        @('City spelling / case / spaces / blank', 'City', '=SUMPRODUCT(--NOT(EXACT(tblRaw[City],XLOOKUP(tblRaw[City],tblCities[City],tblCities[City],"#"))))', '=SUMPRODUCT(NOT(EXACT(tblClean[City],XLOOKUP(tblClean[City],tblCities[City],tblCities[City],"#")))*(tblClean[City]<>"Unknown"))', '=COUNTIF(tblClean[City],"Unknown")', 'Trimmed lower-case key -> tblCityMap (Bakı, Baki, " Baku" -> Baku; Gəncə -> Ganja)'),
        @('Region blank / case / outdated name', 'Region', '=SUMPRODUCT(--NOT(EXACT(tblRaw[Region],XLOOKUP(tblRaw[Region],tblCities[Region],tblCities[Region],"#"))))', '=SUMPRODUCT(NOT(EXACT(tblClean[Region],XLOOKUP(tblClean[Region],tblCities[Region],tblCities[Region],"#")))*(tblClean[Region]<>"Unknown"))', '=COUNTIF(tblClean[Region],"Unknown")', 'Raw Region is not trusted - re-derived from the standard City via tblCities'),
        @('Region does not match City', 'Region', '', '=SUMPRODUCT(--(XLOOKUP(tblClean[City],tblCities[City],tblCities[Region],"Unknown")<>tblClean[Region]))', '', 'Integrity check (XLOOKUP City -> Region)'),
        @('Product Name differs from master', 'Product Name', '=SUMPRODUCT(--NOT(EXACT(tblRaw[Product Name],XLOOKUP(tblRaw[Product ID],tblProducts[Product ID],tblProducts[Product Name],"#"))))', '=SUMPRODUCT(--NOT(EXACT(tblClean[Product Name],XLOOKUP(tblClean[Product ID],tblProducts[Product ID],tblProducts[Product Name],"#"))))', '', 'Product attributes taken from tblProducts by Product ID (single source of truth)'),
        @('Category differs from master', 'Category', '=SUMPRODUCT(--NOT(EXACT(tblRaw[Category],XLOOKUP(tblRaw[Product ID],tblProducts[Product ID],tblProducts[Category],"#"))))', '=SUMPRODUCT(--NOT(EXACT(tblClean[Category],XLOOKUP(tblClean[Product ID],tblProducts[Product ID],tblProducts[Category],"#"))))', '', 'From product master (fixes ELECTRONICS, " electronics ")'),
        @('Subcategory differs from master', 'Subcategory', '=SUMPRODUCT(--NOT(EXACT(tblRaw[Subcategory],XLOOKUP(tblRaw[Product ID],tblProducts[Product ID],tblProducts[Subcategory],"#"))))', '=SUMPRODUCT(--NOT(EXACT(tblClean[Subcategory],XLOOKUP(tblClean[Product ID],tblProducts[Product ID],tblProducts[Subcategory],"#"))))', '', 'From product master'),
        @('Category code <> Product ID prefix (LEFT)', 'Product ID', '', '=SUMPRODUCT(--(LEFT(tblClean[Product ID],2)<>XLOOKUP(tblClean[Category],{"Electronics","Home Appliances","Furniture","Office Supplies","Sports & Outdoors"},{"EL","HA","FU","OS","SP"},"#")))', '', 'Integrity check: EL-MP-001 must be Electronics'),
        @('Quantity zero or negative', 'Quantity', '=COUNTIFS(tblRaw[Quantity],"<=0")', '=COUNTIFS(tblClean[Quantity],"<=0")', '', 'Rows removed - quantity cannot be inferred reliably'),
        @('Unit Price blank or <= 0', 'Unit Price', '=COUNTBLANK(tblRaw[Unit Price])+COUNTIFS(tblRaw[Unit Price],"<=0")', '=COUNTBLANK(tblClean[Unit Price])+COUNTIFS(tblClean[Unit Price],"<=0")', '', 'Replaced with List Price from the product master'),
        @('Unit Price <> list price', 'Unit Price', '', '=SUMPRODUCT(--(tblClean[Unit Price]<>XLOOKUP(tblClean[Product ID],tblProducts[Product ID],tblProducts[List Price])))', '', 'Integrity check against tblProducts'),
        @('Unit Cost blank', 'Unit Cost', '=COUNTBLANK(tblRaw[Unit Cost])', '=COUNTBLANK(tblClean[Unit Cost])', '', 'Replaced with Unit Cost from the product master'),
        @('Discount blank', 'Discount', '=COUNTBLANK(tblRaw[Discount])', '=COUNTBLANK(tblClean[Discount])', '=COUNTBLANK(tblRaw[Discount])', 'Assumption: blank = 0% (no discount recorded). Slightly overstates revenue - disclosed in README'),
        @('Discount on wrong scale (>100%)', 'Discount', '=COUNTIFS(tblRaw[Discount],">1")', '=COUNTIFS(tblClean[Discount],">1")', '', '15 -> 15% (divided by 100)'),
        @('Sales Channel non-standard / blank', 'Sales Channel', "=SUMPRODUCT(--NOT(EXACT(tblRaw[Sales Channel],XLOOKUP(tblRaw[Sales Channel],$ch,$ch,`"#`"))))", "=SUMPRODUCT(NOT(EXACT(tblClean[Sales Channel],XLOOKUP(tblClean[Sales Channel],$ch,$ch,`"#`")))*(tblClean[Sales Channel]<>`"Unknown`"))", '=COUNTIF(tblClean[Sales Channel],"Unknown")', 'Mapping record: in store / Instore -> In-Store, Web Site -> Website, App -> Mobile App'),
        @('Payment Method non-standard / blank', 'Payment Method', "=SUMPRODUCT(--NOT(EXACT(tblRaw[Payment Method],XLOOKUP(tblRaw[Payment Method],$pmL,$pmL,`"#`"))))", "=SUMPRODUCT(NOT(EXACT(tblClean[Payment Method],XLOOKUP(tblClean[Payment Method],$pmL,$pmL,`"#`")))*(tblClean[Payment Method]<>`"Unknown`"))", '=COUNTIF(tblClean[Payment Method],"Unknown")', 'Text.Proper (en-US) + "Cash on Delivery" fix; blanks -> "Unknown"'),
        @('Order Status non-standard', 'Order Status', "=SUMPRODUCT(--NOT(EXACT(tblRaw[Order Status],XLOOKUP(tblRaw[Order Status],$stL,$stL,`"#`"))))", "=SUMPRODUCT(--NOT(EXACT(tblClean[Order Status],XLOOKUP(tblClean[Order Status],$stL,$stL,`"#`"))))", '', 'Complete -> Completed, Canceled -> Cancelled, case fixed'),
        @('Net Revenue = Qty x Price x (1 - Discount)', 'Net Revenue', '', '=ROUND(ABS(SUM(tblClean[Net Revenue])-SUMPRODUCT(tblClean[Quantity]*tblClean[Unit Price]*(1-tblClean[Discount]))),0)', '', 'Recalculation test in AZN (row-level discount rounded to 0.01)'),
        @('Profit = Net Revenue - Total Cost', 'Profit', '', '=ROUND(ABS(SUM(tblClean[Profit])-(SUM(tblClean[Net Revenue])-SUM(tblClean[Total Cost]))),2)', '', 'Recalculation test in AZN')
    )
    $r0 = 13
    for ($i = 0; $i -lt $checks.Count; $i++) {
        $r = $r0 + $i; $ck = $checks[$i]
        $ws.Cells.Item($r, 2).Formula = [string]($i + 1); $ws.Cells.Item($r, 3).Value2 = $ck[0]; $ws.Cells.Item($r, 4).Value2 = $ck[1]
        if ($ck[2]) { $ws.Cells.Item($r, 6).Formula2 = $ck[2] } else { $ws.Cells.Item($r, 6).Value2 = 'n/a' }
        $ws.Cells.Item($r, 7).Formula2 = $ck[3]
        if ($ck[4]) { $ws.Cells.Item($r, 8).Formula2 = $ck[4] } else { $ws.Cells.Item($r, 8).Value2 = '-' }
        $ws.Cells.Item($r, 5).Formula2 = "=IFERROR(FORMULATEXT(F$r),FORMULATEXT(G$r))"
        $ws.Cells.Item($r, 9).Formula2 = "=IF(G$r=0,`"PASS`",`"CHECK`")"
        $ws.Cells.Item($r, 10).Value2 = $ck[5]
    }
    $rl = $r0 + $checks.Count - 1
    $body = Rg $ws $r0 2 $rl 10; Set-BodyStyle $body; $body.VerticalAlignment = -4108; $body.WrapText = $true
    $fnt = (Rg $ws $r0 5 $rl 5).Font; $fnt.Name = 'Consolas'; $fnt.Size = 8; $fnt.Color = $C.Navy3
    (Rg $ws $r0 10 $rl 10).Font.Size = 9; (Rg $ws $r0 2 $rl 2).Font.Color = $C.Muted
    $num = Rg $ws $r0 6 $rl 8; $num.NumberFormat = (NF '#,##0'); $num.HorizontalAlignment = -4108
    (Rg $ws $r0 9 $rl 9).HorizontalAlignment = -4108; (Rg $ws $r0 9 $rl 9).Font.Bold = $true
    $fc = (Rg $ws $r0 9 $rl 9).FormatConditions
    $p = $fc.Add(1, 3, '="PASS"'); $p.Interior.Color = $C.GreenBg; $p.Font.Color = $C.Green
    $p = $fc.Add(1, 3, '="CHECK"'); $p.Interior.Color = $C.RedBg; $p.Font.Color = $C.Red
    $p = (Rg $ws $r0 6 $rl 6).FormatConditions.Add(1, 5, '=0'); $p.Font.Color = $C.Red; $p.Font.Bold = $true   # raw issues > 0
    $xl.Calculate(); foreach ($rr in $r0..$rl) { $len = ([string]$ws.Cells.Item($rr, 5).Text).Length; if ($len -gt 150) { $ws.Rows.Item($rr).RowHeight = [double]56 } elseif ($len -gt 100) { $ws.Rows.Item($rr).RowHeight = [double]45 } else { $ws.Rows.Item($rr).RowHeight = [double]33 } }

    # ---------------- missing-value profile -------------------------------------------
    $mr = $rl + 3
    Set-Section $ws $mr 2 9 'Missing values by column' 'Blank cells per column. Clean "Unknown" = value could not be recovered and was labelled explicitly instead of guessed.'
    $hh = Put $ws ($mr + 2) 3 (To-2D @(, @('Column', 'Raw blanks', 'Raw % of rows', 'Clean blanks', 'Clean "Unknown"')) 5); Set-HeaderStyle $hh
    $cols = @('Order ID', 'Order Date', 'Customer ID', 'Customer Name', 'Gender', 'Age', 'City', 'Region', 'Product ID', 'Product Name', 'Category', 'Subcategory', 'Quantity', 'Unit Price', 'Unit Cost', 'Discount', 'Sales Channel', 'Payment Method', 'Order Status')
    for ($i = 0; $i -lt $cols.Count; $i++) {
        $r = $mr + 3 + $i; $cn = $cols[$i]
        $ws.Cells.Item($r, 3).Value2 = $cn
        $ws.Cells.Item($r, 4).Formula2 = "=COUNTBLANK(tblRaw[$cn])"
        $ws.Cells.Item($r, 5).Formula2 = "=D$r/ROWS(tblRaw)"
        $ws.Cells.Item($r, 6).Formula2 = "=COUNTBLANK(tblClean[$cn])"
        $ws.Cells.Item($r, 7).Formula2 = "=COUNTIF(tblClean[$cn],`"Unknown`")"
    }
    $me = $mr + 2 + $cols.Count
    Set-BodyStyle (Rg $ws ($mr + 3) 3 $me 7)
    (Rg $ws ($mr + 3) 4 $me 4).NumberFormat = (NF '#,##0'); (Rg $ws ($mr + 3) 6 $me 7).NumberFormat = (NF '#,##0')
    (Rg $ws ($mr + 3) 5 $me 5).NumberFormat = (NF '0.0%'); (Rg $ws ($mr + 3) 4 $me 7).HorizontalAlignment = -4108
    $db = (Rg $ws ($mr + 3) 5 $me 5).FormatConditions.AddDatabar(); $db.BarColor.Color = $C.Blue3; $db.BarFillType = 0
    $db.MinPoint.Modify(0, 0); $db.MaxPoint.Modify(0, 0.05)

    $script:WorkbenchTop = 9     # header lands on row 12, rows align with the checks table
    . (Join-Path $PSScriptRoot '12b_workbench.ps1')

    $ws.Activate(); $xl.ActiveWindow.ScrollRow = 1; $xl.ActiveWindow.ScrollColumn = 1; $xl.ActiveWindow.Zoom = 90
    $xl.Calculate(); $wb.Save(); 'Data Quality sheet built.'
}
finally { Close-Excel $xl $wb }
