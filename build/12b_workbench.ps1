# =====================================================================
#  12b_workbench.ps1 (dot-sourced by 12_build_quality.ps1)
#  "Formula cleaning workbench": the same cleaning rules written as Excel
#  formulas on real problem rows of tblRaw, reconciled to Power Query output.
# =====================================================================
$raw = Import-Csv (Join-Path $Root 'sales_dataset.csv') -Encoding UTF8
$picks = New-Object System.Collections.Generic.List[int]
$rules = @(
    { param($x) $x.'Order Date' -match '^\d{2}/\d{2}/\d{4}$' },
    { param($x) $x.'Order Date' -match '^\d{4}\.\d{2}\.\d{2}$' },
    { param($x) $x.'Order Date' -match '^\d{2}-\d{2}-\d{4}$' },
    { param($x) $x.'Order Date' -match '^[A-Z][a-z]{2} \d{1,2}, \d{4}$' },
    { param($x) $x.'Order Date' -match ':\d{2}$' },
    { param($x) $x.'Order Date' -match '^20(42|52)' },
    { param($x) $x.City -ceq 'Bakı' },
    { param($x) $x.City -cmatch '^ \S|\S  +$' },
    { param($x) $x.City -ceq 'Gəncə' },
    { param($x) $x.City -ceq 'Sumqayit' },
    { param($x) $x.City -eq '' },
    { param($x) $x.Gender -ceq 'F' -or $x.Gender -ceq 'M' },
    { param($x) $x.Gender -ceq 'female' },
    { param($x) $x.Discount -match '^\d{2}$' },
    { param($x) $x.Discount -eq '' },
    { param($x) $x.'Customer Name' -cmatch '^[a-z ]+$' -and $x.'Customer Name' -match '\w' },
    { param($x) $x.'Customer Name' -match '  ' }
)
foreach ($rule in $rules) {
    for ($i = 0; $i -lt $raw.Count; $i++) {
        $x = $raw[$i]
        if ($picks.Contains($i + 1)) { continue }
        if ($x.City -cmatch 'I' -and $x.City -cne $x.City.Trim()) { continue }      # avoid upper-case I (locale-sensitive compare)
        if ($x.City -ceq 'SUMGAIT') { continue }
        if ($x.'Customer Name' -cmatch '[A-Z]{2}' -and $x.'Customer Name' -cmatch 'I') { continue }
        $qd = 0.0; if ([double]::TryParse($x.Quantity, [Globalization.NumberStyles]::Float, $inv, [ref]$qd) -and $qd -le 0) { continue }
        if (& $rule $x) { $picks.Add($i + 1); break }
    }
}
$L = 12   # first workbench column (L)
$wbw = @(7, 15, 22, 22, 13, 13, 13, 16, 8, 9, 17, 12, 12, 9, 9, 16)
for ($k = 0; $k -lt $wbw.Count; $k++) { $ws.Columns.Item($L + $k).ColumnWidth = $wbw[$k] }
$ws.Columns.Item($L - 1).ColumnWidth = 4
$top = $script:WorkbenchTop
Set-Section $ws $top $L 16 'Formula cleaning workbench - same rules as Power Query, written as Excel formulas'
$nt = $ws.Cells.Item($top + 1, $L); $nt.Value2 = 'Change a number in "Raw row" (row inside tblRaw) to test any record. Grey columns = raw values pulled with INDEX; blue = cleaning formulas; last column reconciles with tblClean via XLOOKUP.'; $nt.Font.Size = 9; $nt.Font.Italic = $true; $nt.Font.Color = $C.Muted
$hdr = @('Raw row', 'Order ID', 'Raw Customer Name', 'PROPER(TRIM(CLEAN()))', 'Raw City', 'TRIM(CLEAN())', 'Standard City (XLOOKUP)', 'Region (INDEX/MATCH)', 'Raw Gender', 'Gender (IF/OR)', 'Raw Order Date', 'Parsed date (LEFT/MID/RIGHT)', 'Year fix (MID on ID)', 'Raw Discount', 'Discount (nested IF)', 'Matches Power Query?')
$h0 = $top + 3
$hr = Put $ws $h0 $L (To-2D @(, $hdr) 16); Set-HeaderStyle $hr; $hr.RowHeight = 42
foreach ($k in 0, 2, 4, 8, 10, 13) { $ws.Cells.Item($h0, $L + $k).Interior.Color = $C.Muted }
$mon = '{"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"}'
for ($i = 0; $i -lt $picks.Count; $i++) {
    $r = $h0 + 1 + $i
    $ws.Cells.Item($r, $L).Formula = [string]$picks[$i]
    $fx = @(
        "=INDEX(tblRaw[Order ID],`$L$r)",
        "=INDEX(tblRaw[Customer Name],`$L$r)&`"`"",
        "=PROPER(TRIM(CLEAN(N$r)))",
        "=INDEX(tblRaw[City],`$L$r)&`"`"",
        "=TRIM(CLEAN(P$r))",
        "=IF(Q$r=`"`",`"(blank)`",XLOOKUP(Q$r,tblCityMap[City Key (trimmed, lower-case)],tblCityMap[Standard City],`"Unmapped`"))",
        "=IFERROR(INDEX(tblCities[Region],MATCH(R$r,tblCities[City],0)),`"recover from customer`")",
        "=INDEX(tblRaw[Gender],`$L$r)&`"`"",
        "=IF(OR(T$r=`"M`",T$r=`"Male`"),`"Male`",IF(OR(T$r=`"F`",T$r=`"Female`"),`"Female`",`"Unknown`"))",
        "=INDEX(tblRaw[Order Date],`$L$r)",
        "=IF(ISNUMBER(V$r),INT(V$r),IF(ISNUMBER(SEARCH(`"/`",V$r)),DATE(VALUE(RIGHT(V$r,4)),VALUE(MID(V$r,4,2)),VALUE(LEFT(V$r,2))),IF(ISNUMBER(SEARCH(`".`",V$r)),DATE(VALUE(LEFT(V$r,4)),VALUE(MID(V$r,6,2)),VALUE(RIGHT(V$r,2))),IF(ISNUMBER(SEARCH(`"-`",V$r)),DATE(VALUE(RIGHT(V$r,4)),VALUE(MID(V$r,4,2)),VALUE(LEFT(V$r,2))),DATE(VALUE(RIGHT(V$r,4)),MATCH(LEFT(V$r,3),$mon,0),VALUE(MID(V$r,5,FIND(`",`",V$r)-5)))))))",
        "=IF(YEAR(W$r)<>VALUE(MID(M$r,5,4)),DATE(VALUE(MID(M$r,5,4)),MONTH(W$r),DAY(W$r)),W$r)",
        "=IF(INDEX(tblRaw[Discount],`$L$r)=`"`",`"`",INDEX(tblRaw[Discount],`$L$r))",
        "=IF(Y$r=`"`",0,IF(Y$r>1,Y$r/100,Y$r))",
        "=IFERROR(IF(AND(XLOOKUP(M$r,tblClean[Order ID],tblClean[Order Date])=X$r,XLOOKUP(M$r,tblClean[Order ID],tblClean[Discount])=Z$r,OR(R$r=`"(blank)`",XLOOKUP(M$r,tblClean[Order ID],tblClean[City])=R$r)),`"Yes`",`"No`"),`"row removed`")"
    )
    for ($k = 0; $k -lt $fx.Count; $k++) { $ws.Cells.Item($r, $L + 1 + $k).Formula2 = $fx[$k] }
}
$last = $h0 + $picks.Count
$body = Rg $ws ($h0 + 1) $L $last ($L + 15); Set-BodyStyle $body; $body.Font.Size = 9
foreach ($k in 0, 2, 4, 8, 10, 13) { (Rg $ws ($h0 + 1) ($L + $k) $last ($L + $k)).Interior.Color = $C.Bg }
foreach ($k in 3, 5, 6, 7, 9, 11, 12, 14) { (Rg $ws ($h0 + 1) ($L + $k) $last ($L + $k)).Font.Color = $C.Blue }
(Rg $ws ($h0 + 1) $L $last $L).Font.Bold = $true; (Rg $ws ($h0 + 1) $L $last $L).Font.Color = $C.Blue2
(Rg $ws ($h0 + 1) ($L + 10) $last ($L + 10)).NumberFormat = (NF '[$-en-US]yyyy-mm-dd hh:mm;@')
(Rg $ws ($h0 + 1) ($L + 11) $last ($L + 12)).NumberFormat = (NF '[$-en-US]dd mmm yyyy')
(Rg $ws ($h0 + 1) ($L + 13) $last ($L + 13)).NumberFormat = 'General'
(Rg $ws ($h0 + 1) ($L + 14) $last ($L + 14)).NumberFormat = (NF '0%')
$fc = (Rg $ws ($h0 + 1) ($L + 15) $last ($L + 15)).FormatConditions
$p = $fc.Add(1, 3, '="Yes"'); $p.Font.Color = $C.Green; $p.Font.Bold = $true
$p = $fc.Add(1, 3, '="No"'); $p.Font.Color = $C.Red; $p.Font.Bold = $true
# locale lesson learned
$lr = $last + 2
$ws.Cells.Item($lr, $L).Value2 = 'Lesson learned'; $ws.Cells.Item($lr, $L).Font.Bold = $true; $ws.Cells.Item($lr, $L).Font.Color = $C.Amber
$ws.Cells.Item($lr, $L + 1).Value2 = 'PROPER / LOWER / UPPER follow Windows regional settings. On Azerbaijani or Turkish settings =PROPER("ILKIN") returns "Ilkın" (dotless i).'
$ws.Cells.Item($lr + 1, $L + 1).Value2 = 'That is why Power Query fixes the culture to "en-US" (Text.Proper(x, "en-US")) and city keys are matched with XLOOKUP, which is case-insensitive.'
$ws.Cells.Item($lr + 2, $L + 1).Value2 = 'Live demo:'; $ws.Cells.Item($lr + 2, $L + 2).Value2 = 'ILKIN ISMAYILOV'
$ws.Cells.Item($lr + 2, $L + 3).Formula2 = "=PROPER(N$($lr + 2))"
$ws.Cells.Item($lr + 2, $L + 4).Formula2 = "=IF(EXACT(O$($lr + 2),`"Ilkin Ismayilov`"),`"OK on this PC's locale`",`"Locale changed the result`")"
(Rg $ws $lr ($L + 1) ($lr + 2) ($L + 6)).Font.Size = 9
"Workbench rows: $($picks.Count) -> " + ($picks -join ', ')
