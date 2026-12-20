# =====================================================================
#  01_generate_data.ps1
#  Generates the synthetic Caspian Lane Retail sales export (2024-2025),
#  then injects realistic data-quality problems into a copy of it.
#  Output:  data/sales_dataset.csv   (raw export WITH quality issues)
#           data/product_master.csv, data/city_reference.csv, data/city_mapping.csv
#           <TruthPath>              (pre-injection data, used only for QA)
#  Deterministic: fixed random seed -> identical output on every run.
# =====================================================================
param(
    [string]$Root = (Split-Path -Parent $PSScriptRoot),
    [string]$TruthPath = (Join-Path $env:TEMP 'caspian_truth.csv'),
    [int]$Orders = 10000,
    [int]$Customers = 2600
)
$ErrorActionPreference = 'Stop'
$inv = [Globalization.CultureInfo]::InvariantCulture
[Threading.Thread]::CurrentThread.CurrentCulture = $inv
. (Join-Path $PSScriptRoot '00_reference.ps1')
$rng = New-Object System.Random 20251231

function To-Cum([double[]]$w) { $c = New-Object double[] $w.Length; $s = 0.0; for ($i = 0; $i -lt $w.Length; $i++) { $s += $w[$i]; $c[$i] = $s }; return ,$c }
function Pick([double[]]$cum) {
    $r = $rng.NextDouble() * $cum[$cum.Length - 1]
    $i = [Array]::BinarySearch($cum, $r); if ($i -lt 0) { $i = -bnot $i }
    if ($i -ge $cum.Length) { $i = $cum.Length - 1 }; return $i
}
function PickW([double[]]$w) { return (Pick (To-Cum $w)) }
function Gauss { $u1 = 1.0 - $rng.NextDouble(); $u2 = $rng.NextDouble(); return [Math]::Sqrt(-2.0 * [Math]::Log($u1)) * [Math]::Cos(2.0 * [Math]::PI * $u2) }

# ---------------------------------------------------------------- customers
$start = [datetime]'2024-01-01'; $end = [datetime]'2025-12-31'
$cityCum = To-Cum ([double[]]($Cities | ForEach-Object { $_.Weight }))
$cust = New-Object 'object[]' $Customers
$custW = New-Object double[] $Customers
for ($c = 0; $c -lt $Customers; $c++) {
    $male = $rng.NextDouble() -lt 0.51
    $first = if ($male) { $MaleFirst[$rng.Next($MaleFirst.Count)] } else { $FemaleFirst[$rng.Next($FemaleFirst.Count)] }
    $sur = $SurnameRoot[$rng.Next($SurnameRoot.Count)]; if (-not $male) { $sur += 'a' }
    $age = [int][Math]::Round(36 + 11 * (Gauss)); if ($age -lt 18) { $age = 18 + $rng.Next(4) }; if ($age -gt 72) { $age = 66 + $rng.Next(7) }
    $city = $Cities[(Pick $cityCum)]
    $join = if ($rng.NextDouble() -lt 0.6) { $start.AddDays(-1) } else { $start.AddDays($rng.Next(0, 700)) }
    $cust[$c] = [pscustomobject]@{ ID = ('CUST-{0:00000}' -f ($c + 1)); Name = "$first $sur"; Gender = $(if ($male) { 'Male' } else { 'Female' }); Age = $age; City = $city.City; Region = $city.Region; Join = $join }
    $custW[$c] = [Math]::Exp(1.05 * (Gauss))          # heavy-tailed purchase frequency
}
$custCum = To-Cum $custW

# ---------------------------------------------------------------- calendar
$monthVol = @(0, 0.82, 0.78, 1.08, 0.92, 0.96, 1.00, 1.04, 1.02, 0.98, 0.97, 1.32, 1.48)
$dowVol = @{ 'Monday' = 0.92; 'Tuesday' = 0.92; 'Wednesday' = 0.94; 'Thursday' = 0.96; 'Friday' = 1.05; 'Saturday' = 1.25; 'Sunday' = 1.15 }
$days = @(); $dayW = @()
for ($d = $start; $d -le $end; $d = $d.AddDays(1)) {
    $mi = ($d.Year - 2024) * 12 + $d.Month - 1
    $w = $monthVol[$d.Month] * $dowVol[$d.DayOfWeek.ToString()] * (1 + 0.011 * $mi)
    $bf = if ($d.Year -eq 2024) { [datetime]'2024-11-29' } else { [datetime]'2025-11-28' }
    if ($d -eq $bf) { $w *= 3.0 } elseif ([Math]::Abs(($d - $bf).TotalDays) -le 4) { $w *= 1.5 }
    if ($d.Month -eq 12 -and $d.Day -ge 24) { $w *= 1.6 }
    if ($d.Month -eq 3 -and $d.Day -ge 14 -and $d.Day -le 20) { $w *= 1.5 }   # Novruz shopping
    if ($d.Month -eq 3 -and $d.Day -ge 5 -and $d.Day -le 8) { $w *= 1.3 }     # 8 March gifts
    if ($d.Month -eq 1 -and $d.Day -le 3) { $w *= 0.5 }
    $days += $d; $dayW += $w
}
$dayCum = To-Cum ([double[]]$dayW)

# ---------------------------------------------------------------- category / product weights
$catNames = @('Electronics', 'Home Appliances', 'Furniture', 'Office Supplies', 'Sports & Outdoors')
$catBase = @(0.33, 0.19, 0.12, 0.21, 0.15)
function CatSeason([string]$cat, [int]$m) {
    switch ($cat) {
        'Electronics'       { if ($m -ge 11) { 1.35 } elseif ($m -eq 3) { 1.1 } else { 1.0 } }
        'Home Appliances'   { if ($m -ge 6 -and $m -le 8) { 1.2 } elseif ($m -eq 12) { 1.1 } else { 1.0 } }
        'Furniture'         { if ($m -eq 3) { 1.35 } elseif ($m -eq 9) { 1.1 } elseif ($m -eq 12) { 0.9 } else { 1.0 } }
        'Office Supplies'   { if ($m -eq 8) { 1.6 } elseif ($m -eq 9) { 1.8 } elseif ($m -eq 1) { 1.2 } elseif ($m -eq 7) { 0.8 } else { 1.0 } }
        'Sports & Outdoors' { if ($m -ge 4 -and $m -le 6) { 1.35 } elseif ($m -eq 7 -or $m -eq 1) { 1.2 } elseif ($m -eq 12 -or $m -eq 2) { 0.78 } else { 1.0 } }
    }
}
function ProdSeason([string]$id, [int]$m) {
    switch ($id) {
        'HA-CC-017' { if ($m -ge 6 -and $m -le 8) { 3.2 } elseif ($m -eq 5 -or $m -eq 9) { 1.4 } else { 0.35 } }
        'HA-CC-018' { if ($m -ge 11 -or $m -le 2) { 2.8 } elseif ($m -eq 3 -or $m -eq 10) { 1.0 } else { 0.15 } }
        'SP-FE-038' { if ($m -eq 1) { 1.8 } else { 1.0 } }
        { $_ -in 'SP-OC-042', 'SP-OC-043' } { if ($m -ge 4 -and $m -le 8) { 1.6 } elseif ($m -ge 11 -or $m -le 2) { 0.4 } else { 1.0 } }
        default { 1.0 }
    }
}
# pre-computed product cumulative weights per [month][metro 0/1][category]
$prodTables = @{}
foreach ($m in 1..12) { foreach ($metro in 0, 1) { foreach ($cat in $catNames) {
    $plist = @($Products | Where-Object { $_.Category -eq $cat })
    $w = [double[]]($plist | ForEach-Object {
        $x = $_.Weight * (ProdSeason $_.ID $m)
        if ($_.Price -ge 1000) { if ($metro -eq 1) { $x *= 1.25 } else { $x *= 0.85 } }
        $x })
    $prodTables["$m|$metro|$cat"] = @{ P = $plist; Cum = (To-Cum $w) }
} } }

$discLevels = @(0.0, 0.05, 0.10, 0.15, 0.20, 0.25, 0.30)
$discByCh = @{
    'In-Store'    = @(0.55, 0.20, 0.15, 0.06, 0.03, 0.01, 0.00)
    'Website'     = @(0.35, 0.25, 0.20, 0.12, 0.05, 0.02, 0.01)
    'Mobile App'  = @(0.20, 0.25, 0.30, 0.15, 0.07, 0.02, 0.01)
    'Marketplace' = @(0.15, 0.15, 0.20, 0.20, 0.15, 0.10, 0.05)
}

# ---------------------------------------------------------------- orders
$rows = New-Object System.Collections.Generic.List[object]
for ($i = 0; $i -lt $Orders; $i++) {
    $d = $days[(Pick $dayCum)]; $m = $d.Month
    do { $cu = $cust[(Pick $custCum)] } while ($cu.Join -gt $d)
    $metro = [int]($cu.Region -in 'Baku', 'Absheron-Khizi')
    $campaign = ($m -eq 11 -and $d.Day -ge 22) -or ($m -eq 12 -and ($d.Day -le 2 -or $d.Day -ge 15)) -or ($m -eq 3 -and $d.Day -ge 10 -and $d.Day -le 20)

    # channel
    $chw = if ($d.Year -eq 2024) { @(0.47, 0.24, 0.11, 0.18) } else { @(0.41, 0.23, 0.20, 0.16) }
    if ($metro) { $chw[0] *= 0.9; $chw[1] *= 1.15; $chw[2] *= 1.15 } else { $chw[0] *= 1.2; $chw[2] *= 0.8; $chw[3] *= 1.1 }
    if ($campaign) { $chw[1] *= 1.25; $chw[2] *= 1.25 }
    $ch = $Channels[(PickW ([double[]]$chw))]

    # category -> product
    $cw = New-Object double[] 5
    for ($k = 0; $k -lt 5; $k++) {
        $x = $catBase[$k] * (CatSeason $catNames[$k] $m)
        if ($cu.Age -lt 30) { if ($k -eq 4) { $x *= 1.4 } elseif ($k -eq 0) { $x *= 1.15 } elseif ($k -eq 2) { $x *= 0.7 } }
        if ($cu.Age -gt 50) { if ($k -eq 1) { $x *= 1.3 } elseif ($k -eq 4) { $x *= 0.7 } }
        $cw[$k] = $x
    }
    $cat = $catNames[(PickW $cw)]
    $t = $prodTables["$m|$metro|$cat"]; $p = $t.P[(Pick $t.Cum)]

    # quantity
    $r = $rng.NextDouble()
    if ($p.Price -ge 700) { $q = if ($r -lt 0.93) { 1 } else { 2 } }
    elseif ($p.Price -ge 150) { $q = if ($r -lt 0.75) { 1 } elseif ($r -lt 0.95) { 2 } else { 3 } }
    elseif ($p.Price -ge 50) { $q = 1 + (PickW ([double[]]@(0.5, 0.3, 0.12, 0.08))) }
    else { $q = 1 + (PickW ([double[]]@(0.3, 0.25, 0.15, 0.12, 0.06, 0.05, 0.04, 0.03))); if ($p.Category -eq 'Office Supplies' -and $rng.NextDouble() -lt 0.04) { $q = 10 + $rng.Next(11) } }

    # discount
    $lvl = PickW ([double[]]$discByCh[$ch])
    if ($campaign -and $rng.NextDouble() -lt 0.6) { $lvl += 1 + $rng.Next(2) }
    if ($cat -eq 'Furniture' -and $rng.NextDouble() -lt 0.5) { $lvl += 1 }
    if ($lvl -gt 6) { $lvl = 6 }
    $disc = $discLevels[$lvl]

    # payment
    $gross = $q * $p.Price
    switch ($ch) {
        'In-Store'    { $pw = if ($gross -gt 700) { @(0.12, 0.25, 0.25, 0.38, 0, 0) } else { @(0.40, 0.38, 0.15, 0.02, 0.05, 0) } }
        'Marketplace' { $pw = if ($gross -gt 700) { @(0, 0.35, 0.30, 0.35, 0, 0) } else { @(0, 0.45, 0.30, 0.10, 0.05, 0.10) } }
        'Mobile App'  { $pw = if ($gross -gt 700) { @(0, 0.25, 0.30, 0.40, 0.03, 0.02) } else { @(0, 0.38, 0.17, 0.03, 0.27, 0.15) } }
        default       { $pw = if ($gross -gt 700) { @(0, 0.25, 0.30, 0.40, 0, 0.05) } else { @(0, 0.42, 0.20, 0.04, 0.12, 0.22) } }
    }
    $pay = $PaymentMethods[(PickW ([double[]]$pw))]

    # status
    $ret = 0.035; if ($ch -eq 'Marketplace') { $ret += 0.05 }; if ($cat -eq 'Furniture') { $ret += 0.045 }; if ($cat -eq 'Electronics') { $ret += 0.01 }; if ($disc -ge 0.25) { $ret += 0.02 }
    $can = 0.03; if ($ch -eq 'Website') { $can += 0.025 }; if ($pay -eq 'Installment Card') { $can += 0.02 }; if ($pay -eq 'Cash on Delivery') { $can += 0.03 }
    $r = $rng.NextDouble(); $status = if ($r -lt $ret) { 'Returned' } elseif ($r -lt $ret + $can) { 'Cancelled' } else { 'Completed' }

    $rows.Add([ordered]@{
        'Order ID' = ''; 'Order Date' = $d; 'Customer ID' = $cu.ID; 'Customer Name' = $cu.Name; 'Gender' = $cu.Gender; 'Age' = $cu.Age
        'City' = $cu.City; 'Region' = $cu.Region; 'Product ID' = $p.ID; 'Product Name' = $p.Name; 'Category' = $p.Category; 'Subcategory' = $p.Subcategory
        'Quantity' = $q; 'Unit Price' = $p.Price; 'Unit Cost' = $p.Cost; 'Discount' = $disc; 'Sales Channel' = $ch; 'Payment Method' = $pay; 'Order Status' = $status
    })
}
# sort by date, assign sequential Order IDs per year: ORD-2024-00001
$sorted = @($rows | Sort-Object { $_['Order Date'] }, { $rng.Next() })
$seq = @{ 2024 = 0; 2025 = 0 }
foreach ($o in $sorted) { $y = $o['Order Date'].Year; $seq[$y]++; $o['Order ID'] = ('ORD-{0}-{1:00000}' -f $y, $seq[$y]) }
$Columns = @('Order ID', 'Order Date', 'Customer ID', 'Customer Name', 'Gender', 'Age', 'City', 'Region', 'Product ID', 'Product Name', 'Category', 'Subcategory', 'Quantity', 'Unit Price', 'Unit Cost', 'Discount', 'Sales Channel', 'Payment Method', 'Order Status')

. (Join-Path $PSScriptRoot '01b_inject_issues.ps1')
