# =====================================================================
#  21_scan_errors.ps1 - QA: full recalculation, then list every formula
#  cell that returns an error (#REF!, #VALUE!, #SPILL!, #N/A, #NAME?...)
# =====================================================================
. (Join-Path $PSScriptRoot '10_helpers.ps1')
$xl = Open-Excel
try {
    $wb = $xl.Workbooks.Open($WorkbookPath); $xl.CalculateFull()
    $tot = 0; $errTot = 0
    foreach ($ws in $wb.Worksheets) {
        $nF = 0; $errs = @()
        try { $fr = $ws.UsedRange.SpecialCells(-4123); $nF = $fr.Count } catch { }
        try { $er = $ws.UsedRange.SpecialCells(-4123, 16); foreach ($c in $er.Cells) { $errs += ($c.Address($false, $false) + '=' + $c.Text) } } catch { }
        $tot += $nF; $errTot += $errs.Count
        "{0,-18} formulas: {1,7:N0}   errors: {2}" -f $ws.Name, $nF, $errs.Count
        if ($errs.Count) { '    ' + (($errs | Select-Object -First 15) -join '; ') }
    }
    "TOTAL formulas: {0:N0}  errors: {1}" -f $tot, $errTot
}
finally { Close-Excel $xl $wb }
