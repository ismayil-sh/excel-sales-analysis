# =====================================================================
#  01b_inject_issues.ps1  (dot-sourced by 01_generate_data.ps1)
#  Copies the clean generated orders and injects realistic export problems.
# =====================================================================
$N = $sorted.Count
$col = @{}; for ($j = 0; $j -lt $Columns.Count; $j++) { $col[$Columns[$j]] = $j }
function Fmt($v) {
    if ($v -is [datetime]) { return $v.ToString('yyyy-MM-dd', $inv) }
    if ($v -is [double] -or $v -is [int]) { return ([double]$v).ToString('0.####', $inv) }
    return [string]$v
}
function Q([string]$s) { if ($s -match '[",\r\n]') { return '"' + $s.Replace('"', '""') + '"' } else { return $s } }
function Write-Csv($path, $header, $data) {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add((($header | ForEach-Object { Q $_ }) -join ','))
    foreach ($r in $data) { $lines.Add((($r | ForEach-Object { Q $_ }) -join ',')) }
    [IO.File]::WriteAllLines($path, $lines, (New-Object Text.UTF8Encoding $true))
}

# truth copy (QA only)
$truth = New-Object 'object[]' $N
for ($i = 0; $i -lt $N; $i++) { $a = New-Object string[] $Columns.Count; for ($j = 0; $j -lt $Columns.Count; $j++) { $a[$j] = Fmt $sorted[$i][$Columns[$j]] }; $truth[$i] = $a }
Write-Csv $TruthPath $Columns $truth

$dirty = New-Object 'object[]' $N
for ($i = 0; $i -lt $N; $i++) { $dirty[$i] = [string[]]$truth[$i].Clone() }
function G($i, $c) { return $dirty[$i][$col[$c]] }
function S($i, $c, $v) { $dirty[$i][$col[$c]] = $v }
function Sample([int]$howMany, [scriptblock]$ok) {
    # NB: PowerShell variable names are case-insensitive - do not name this parameter $n (collides with $N)
    $set = New-Object 'System.Collections.Generic.HashSet[int]'; $guard = 0
    while ($set.Count -lt $howMany -and $guard -lt 500000) { $guard++; $k = $rng.Next($script:N); if ($ok -and -not (& $ok $k)) { continue }; [void]$set.Add($k) }
    return , ([int[]]@($set))
}
$log = New-Object System.Collections.Generic.List[object]
function L($issue, $column, $n) { $log.Add([pscustomobject]@{ Issue = $issue; Column = $column; Rows = $n }) }
function SpaceNoise([string]$s) {
    switch ($rng.Next(3)) { 0 { return "  $s" } 1 { return "$s   " } default { return ($s -replace ' ', '  ') } }
}
function SentenceCase([string]$s) { if ($s.Length -lt 2) { return $s }; return $s.Substring(0, 1).ToUpper() + $s.Substring(1).ToLower() }

# --- City / Region -----------------------------------------------------
$ix = Sample 620; foreach ($i in $ix) { $v = $CityVariants[(G $i 'City')]; S $i 'City' $v[$rng.Next($v.Count)] }; L 'Inconsistent city spelling / case / spaces' 'City' $ix.Count
$ix = Sample 25;  foreach ($i in $ix) { S $i 'City' '' }; L 'Missing value' 'City' $ix.Count
$ix = Sample 40;  foreach ($i in $ix) { S $i 'Region' '' }; L 'Missing value' 'Region' $ix.Count
$ix = Sample 90;  foreach ($i in $ix) { S $i 'Region' ((G $i 'Region').ToLower()) }; L 'Lower-case text' 'Region' $ix.Count
$ix = Sample 45 { param($k) $dirty[$k][$col['Region']] -eq 'Absheron-Khizi' }; foreach ($i in $ix) { S $i 'Region' 'Absheron' }; L 'Outdated region name' 'Region' $ix.Count

# --- Customer fields ---------------------------------------------------
$ix = Sample 340; foreach ($i in $ix) { S $i 'Customer Name' (SpaceNoise (G $i 'Customer Name')) }; L 'Extra spaces' 'Customer Name' $ix.Count
$ix = Sample 110; foreach ($i in $ix) { S $i 'Customer Name' ((G $i 'Customer Name').ToLower()) }; L 'Lower-case text' 'Customer Name' $ix.Count
$ix = Sample 75;  foreach ($i in $ix) { S $i 'Customer Name' ((G $i 'Customer Name').ToUpper()) }; L 'Upper-case text' 'Customer Name' $ix.Count
$ix = Sample 35;  foreach ($i in $ix) { S $i 'Customer Name' '' }; L 'Missing value' 'Customer Name' $ix.Count
$ix = Sample 240; foreach ($i in $ix) { S $i 'Gender' ((G $i 'Gender').Substring(0, 1)) }; L 'Abbreviated code (M/F)' 'Gender' $ix.Count
$ix = Sample 150; foreach ($i in $ix) { S $i 'Gender' ((G $i 'Gender').ToLower()) }; L 'Lower-case text' 'Gender' $ix.Count
$ix = Sample 50;  foreach ($i in $ix) { S $i 'Gender' ((G $i 'Gender').ToUpper()) }; L 'Upper-case text' 'Gender' $ix.Count
$ix = Sample 110; foreach ($i in $ix) { S $i 'Gender' '' }; L 'Missing value' 'Gender' $ix.Count
$ix = Sample 140; foreach ($i in $ix) { S $i 'Age' '' }; L 'Missing value' 'Age' $ix.Count
$ix = Sample 25;  foreach ($i in $ix) { S $i 'Age' 'N/A' }; L 'Text in numeric column' 'Age' $ix.Count
$bad = @('0', '-4', '150', '999', '7', '3'); $ix = Sample 30; foreach ($i in $ix) { S $i 'Age' $bad[$rng.Next($bad.Count)] }; L 'Invalid value (outside 18-85)' 'Age' $ix.Count

# --- Product fields ----------------------------------------------------
$ix = Sample 210; foreach ($i in $ix) { S $i 'Product Name' (SpaceNoise (G $i 'Product Name')) }; L 'Extra spaces' 'Product Name' $ix.Count
$ix = Sample 95;  foreach ($i in $ix) { S $i 'Product Name' ((G $i 'Product Name').ToLower()) }; L 'Lower-case text' 'Product Name' $ix.Count
$ix = Sample 40;  foreach ($i in $ix) { S $i 'Product Name' ((G $i 'Product Name').ToUpper()) }; L 'Upper-case text' 'Product Name' $ix.Count
$ix = Sample 150; foreach ($i in $ix) { S $i 'Category' ((G $i 'Category').ToLower()) }; L 'Lower-case text' 'Category' $ix.Count
$ix = Sample 110; foreach ($i in $ix) { S $i 'Category' ((G $i 'Category').ToUpper()) }; L 'Upper-case text' 'Category' $ix.Count
$ix = Sample 100; foreach ($i in $ix) { S $i 'Category' (SpaceNoise (G $i 'Category')) }; L 'Extra spaces' 'Category' $ix.Count
$ix = Sample 80;  foreach ($i in $ix) { S $i 'Subcategory' ((G $i 'Subcategory').ToLower()) }; L 'Lower-case text' 'Subcategory' $ix.Count
$ix = Sample 60;  foreach ($i in $ix) { S $i 'Subcategory' (SpaceNoise (G $i 'Subcategory')) }; L 'Extra spaces' 'Subcategory' $ix.Count

# --- Numeric fields ----------------------------------------------------
$ix = Sample 8;  foreach ($i in $ix) { S $i 'Quantity' '0' }; L 'Invalid value (zero quantity)' 'Quantity' $ix.Count
$ix = Sample 6;  foreach ($i in $ix) { S $i 'Quantity' ('-' + (G $i 'Quantity')) }; L 'Invalid value (negative quantity)' 'Quantity' $ix.Count
$ix = Sample 7;  foreach ($i in $ix) { S $i 'Unit Price' '0' }; L 'Invalid value (zero price)' 'Unit Price' $ix.Count
$ix = Sample 8;  foreach ($i in $ix) { S $i 'Unit Price' '' }; L 'Missing value' 'Unit Price' $ix.Count
$ix = Sample 40; foreach ($i in $ix) { S $i 'Unit Cost' '' }; L 'Missing value' 'Unit Cost' $ix.Count
$ix = Sample 30 { param($k) [double]::Parse($dirty[$k][$col['Discount']], $inv) -gt 0 }
foreach ($i in $ix) { S $i 'Discount' (([double]::Parse((G $i 'Discount'), $inv) * 100).ToString('0', $inv)) }; L 'Wrong scale (15 instead of 0.15)' 'Discount' $ix.Count
$ix = Sample 55; foreach ($i in $ix) { S $i 'Discount' '' }; L 'Missing value' 'Discount' $ix.Count

# --- Channel / payment / status ---------------------------------------
$chVar = @{ 'In-Store' = @('in store', 'in-store', 'IN-STORE', 'Instore'); 'Website' = @('website', 'Web Site', 'WEBSITE', 'web-site'); 'Mobile App' = @('mobile app', 'App', 'MOBILE APP'); 'Marketplace' = @('marketplace', 'Marketplace ', 'MARKETPLACE') }
$ix = Sample 380; foreach ($i in $ix) { $v = $chVar[(G $i 'Sales Channel')]; S $i 'Sales Channel' $v[$rng.Next($v.Count)] }; L 'Inconsistent naming / case' 'Sales Channel' $ix.Count
$ix = Sample 30;  foreach ($i in $ix) { S $i 'Sales Channel' '' }; L 'Missing value' 'Sales Channel' $ix.Count
$ix = Sample 100; foreach ($i in $ix) { S $i 'Payment Method' ((G $i 'Payment Method').ToLower()) }; L 'Lower-case text' 'Payment Method' $ix.Count
$ix = Sample 40;  foreach ($i in $ix) { S $i 'Payment Method' ((G $i 'Payment Method').ToUpper()) }; L 'Upper-case text' 'Payment Method' $ix.Count
$ix = Sample 60 { param($k) $dirty[$k][$col['Payment Method']].Contains(' ') }; foreach ($i in $ix) { S $i 'Payment Method' (SentenceCase (G $i 'Payment Method')) }; L 'Inconsistent capitalization' 'Payment Method' $ix.Count
$ix = Sample 60;  foreach ($i in $ix) { S $i 'Payment Method' '' }; L 'Missing value' 'Payment Method' $ix.Count
$ix = Sample 120; foreach ($i in $ix) { S $i 'Order Status' ((G $i 'Order Status').ToLower()) }; L 'Lower-case text' 'Order Status' $ix.Count
$ix = Sample 60;  foreach ($i in $ix) { S $i 'Order Status' ((G $i 'Order Status').ToUpper()) }; L 'Upper-case text' 'Order Status' $ix.Count
$ix = Sample 40 { param($k) $dirty[$k][$col['Order Status']] -eq 'Completed' }; foreach ($i in $ix) { S $i 'Order Status' 'Complete' }; L 'Non-standard label' 'Order Status' $ix.Count
$ix = Sample 25 { param($k) $dirty[$k][$col['Order Status']] -eq 'Cancelled' }; foreach ($i in $ix) { S $i 'Order Status' 'Canceled' }; L 'Non-standard label (US spelling)' 'Order Status' $ix.Count

# --- Dates -------------------------------------------------------------
$ix = Sample 378
$us = [Globalization.CultureInfo]::GetCultureInfo('en-US')
for ($k = 0; $k -lt $ix.Count; $k++) {
    $i = $ix[$k]; $d = [datetime]::ParseExact((G $i 'Order Date'), 'yyyy-MM-dd', $inv)
    if ($k -lt 130)     { S $i 'Order Date' $d.ToString('dd/MM/yyyy', $inv) }
    elseif ($k -lt 190) { S $i 'Order Date' $d.ToString('yyyy.MM.dd', $inv) }
    elseif ($k -lt 250) { S $i 'Order Date' $d.ToString('dd-MM-yyyy', $inv) }
    elseif ($k -lt 290) { S $i 'Order Date' $d.ToString('MMM d, yyyy', $us) }
    elseif ($k -lt 370) { S $i 'Order Date' ($d.ToString('yyyy-MM-dd', $inv) + ' ' + ('{0:00}:{1:00}:{2:00}' -f (9 + $rng.Next(12)), $rng.Next(60), $rng.Next(60))) }
    else { $y = $d.Year.ToString(); $typo = $y.Substring(0, 2) + $y[3] + $y[2]; S $i 'Order Date' ($typo + $d.ToString('-MM-dd', $inv)) }
}
L 'Text date dd/mm/yyyy' 'Order Date' 130; L 'Text date yyyy.mm.dd' 'Order Date' 60; L 'Text date dd-mm-yyyy' 'Order Date' 60
L 'Text date "Mmm d, yyyy"' 'Order Date' 40; L 'Timestamp instead of date' 'Order Date' 80; L 'Year typo (e.g. 2042 for 2024)' 'Order Date' 8

# --- Duplicates ----------------------------------------------------------
$exact = Sample 120; $near = Sample 30 { param($k) $exact -notcontains $k }
$exactSet = New-Object 'System.Collections.Generic.HashSet[int]' (, $exact); $nearSet = New-Object 'System.Collections.Generic.HashSet[int]' (, $near)
$raw = New-Object System.Collections.Generic.List[object]
for ($i = 0; $i -lt $N; $i++) {
    $raw.Add($dirty[$i])
    if ($exactSet.Contains($i)) { $raw.Add([string[]]$dirty[$i].Clone()) }
    if ($nearSet.Contains($i)) {
        $c = [string[]]$dirty[$i].Clone()
        $c[$col['Customer Name']] = $c[$col['Customer Name']] + ' '
        $c[$col['Category']] = $c[$col['Category']].ToUpper()
        $c[$col['City']] = ' ' + $c[$col['City']]
        $raw.Add($c)
    }
}
L 'Exact duplicate row' '(all)' 120; L 'Near-duplicate row (differs only in spaces/case)' '(all)' 30

# --- Outputs -------------------------------------------------------------
Write-Csv (Join-Path $Root 'data\sales_dataset.csv') $Columns $raw
Write-Csv (Join-Path $Root 'data\product_master.csv') @('Product ID', 'Product Name', 'Category', 'Subcategory', 'List Price', 'Unit Cost') ($Products | ForEach-Object { , @($_.ID, $_.Name, $_.Category, $_.Subcategory, (Fmt $_.Price), (Fmt $_.Cost)) })
Write-Csv (Join-Path $Root 'data\city_reference.csv') @('City', 'Region') ($Cities | ForEach-Object { , @($_.City, $_.Region) })
$map = [ordered]@{}
foreach ($std in $CityVariants.Keys) { $map[$std.ToLower()] = $std; foreach ($v in $CityVariants[$std]) { $map[$v.Trim().ToLower()] = $std } }
Write-Csv (Join-Path $Root 'data\city_mapping.csv') @('City Key (trimmed, lower-case)', 'Standard City') ($map.Keys | ForEach-Object { , @($_, $map[$_]) })
$log | Export-Csv (Join-Path $env:TEMP 'caspian_issue_log.csv') -NoTypeInformation -Encoding UTF8
"Generated $N orders, $($raw.Count) raw rows, $($Customers) customers. Truth: $TruthPath"
