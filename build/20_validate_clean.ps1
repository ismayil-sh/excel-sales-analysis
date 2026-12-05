# =====================================================================
#  20_validate_clean.ps1 - QA: reconcile tblClean (Power Query output)
#  field-by-field against the generator's pre-injection "truth" file.
# =====================================================================
param([string]$TruthPath = (Join-Path $env:TEMP 'caspian_truth.csv'))
. (Join-Path $PSScriptRoot '10_helpers.ps1')
$truth = @{}; foreach ($t in (Import-Csv $TruthPath -Encoding UTF8)) { $truth[$t.'Order ID'] = $t }
$xl = Open-Excel
try {
    $wb = $xl.Workbooks.Open($WorkbookPath)
    $lo = (Get-Sheet $wb 'Clean Data').ListObjects.Item('tblClean')
    $hdr = @($lo.HeaderRowRange.Value2); $v = $lo.DataBodyRange.Value2
    $ix = @{}; for ($j = 0; $j -lt $hdr.Count; $j++) { $ix[$hdr[$j]] = $j + 1 }
    $n = $v.GetLength(0); "tblClean rows: $n  (truth rows: $($truth.Count))"
    $diff = @{}; $ids = New-Object 'System.Collections.Generic.HashSet[string]'; $sumNet = 0.0; $sumNetTruth = 0.0
    $fields = 'Order Date', 'Customer ID', 'Customer Name', 'Gender', 'Age', 'City', 'Region', 'Product ID', 'Product Name', 'Category', 'Subcategory', 'Quantity', 'Unit Price', 'Unit Cost', 'Discount', 'Sales Channel', 'Payment Method', 'Order Status'
    for ($i = 1; $i -le $n; $i++) {
        $id = [string]$v[$i, $ix['Order ID']]; if (-not $ids.Add($id)) { $diff['DUPLICATE ID'] = 1 + [int]$diff['DUPLICATE ID'] }
        $t = $truth[$id]; if (-not $t) { $diff['ID not in truth'] = 1 + [int]$diff['ID not in truth']; continue }
        foreach ($f in $fields) {
            $cv = $v[$i, $ix[$f]]; $tv = $t.$f
            if ($f -eq 'Order Date') { $cv = [datetime]::FromOADate($cv).ToString('yyyy-MM-dd') }
            elseif ($cv -is [double]) { $cv = $cv.ToString('0.####', $inv) }
            if ([string]$cv -ne [string]$tv) { $k = "$f : truth '$tv' -> clean '$cv'"; if ($f -in 'Discount', 'Sales Channel', 'Payment Method') { $k = "$f (expected: blank in raw -> default)" }; $diff[$k] = 1 + [int]$diff[$k] }
        }
        $sumNet += [double]$v[$i, $ix['Net Revenue']]
        $sumNetTruth += [math]::Round([double]$t.Quantity * [double]$t.'Unit Price' * [double]$t.Discount, 2) * -1 + [double]$t.Quantity * [double]$t.'Unit Price'
    }
    "Differences vs truth:"; $diff.GetEnumerator() | Sort-Object Name | ForEach-Object { "  {0,-70} {1}" -f $_.Name, $_.Value }
    "Net revenue (all statuses) clean = {0:N2} | truth on same rows = {1:N2}" -f $sumNet, $sumNetTruth
    $missing = @($truth.Keys | Where-Object { -not $ids.Contains($_) }); "Truth orders not in clean (expected = 14 invalid-quantity rows): $($missing.Count)"
}
finally { Close-Excel $xl $wb }
