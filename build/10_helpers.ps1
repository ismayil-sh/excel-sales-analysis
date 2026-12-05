# =====================================================================
#  10_helpers.ps1 - shared palette and Excel COM helpers (dot-sourced)
# =====================================================================
$ErrorActionPreference = 'Stop'
$inv = [Globalization.CultureInfo]::InvariantCulture
[Threading.Thread]::CurrentThread.CurrentCulture = $inv
$Root = Split-Path -Parent $PSScriptRoot
$WorkbookPath = Join-Path $Root 'Sales_Analytics_Portfolio.xlsx'
$Font = 'Segoe UI'

function Hex([string]$h) { $h = $h.TrimStart('#'); [int]('0x' + $h.Substring(4, 2)) * 65536 + [int]('0x' + $h.Substring(2, 2)) * 256 + [int]('0x' + $h.Substring(0, 2)) }
$C = @{
    Navy = Hex '0B1F3A'; Navy2 = Hex '13294B'; Navy3 = Hex '1F3A5F'; Blue = Hex '1F4E79'; Blue2 = Hex '2E75B6'
    Blue3 = Hex '9DC3E6'; Blue4 = Hex 'DEEBF7'; Blue5 = Hex 'F2F7FC'; Bg = Hex 'F4F6FA'; Border = Hex 'D9E1EA'
    Text = Hex '1F2937'; Muted = Hex '6B7280'; White = Hex 'FFFFFF'; Green = Hex '2E7D5B'; Red = Hex 'B03A2E'; Amber = Hex 'B9770E'
    GreenBg = Hex 'E3F2EA'; RedBg = Hex 'F9E3E0'; AmberBg = Hex 'FCF1DE'
}
# number formats (English codes - Excel localises the separators on display)
$F = @{
    Money = '#,##0.00'; Money0 = '#,##0'; Int = '#,##0'; Pct = '0.0%'; Pct0 = '0%'
    Date = '[$-en-US]dd mmm yyyy'; Month = '[$-en-US]mmm yyyy'; Kilo = '#,##0.0,"K"'; Mega = '#,##0.00,,"M"'
}

function Open-Excel {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false; $xl.EnableEvents = $false
    # PowerShell calls Excel COM with the user's locale, so .NumberFormat and conditional-format
    # formulas are parsed with LOCAL separators (az-Latn-AZ: decimal ',' / thousands '.').
    $script:XlDec = [string]$xl.International(3); $script:XlTho = [string]$xl.International(4); $script:XlList = [string]$xl.International(5)
    if (-not $script:FLocalised) { foreach ($k in @($F.Keys)) { $F[$k] = NF $F[$k] }; $script:FLocalised = $true }
    return $xl
}
# Convert an en-US number format code to the local syntax Excel expects through COM.
# Excel stores it back in the file in standard (en-US) form, so it displays correctly everywhere.
function NF([string]$fmt) {
    if ($script:XlDec -eq '.' -and $script:XlTho -eq ',') { return $fmt }
    $sb = New-Object System.Text.StringBuilder; $q = $false; $br = $false
    foreach ($ch in $fmt.ToCharArray()) {
        if ($ch -eq '"') { $q = -not $q } elseif (-not $q -and $ch -eq '[') { $br = $true } elseif (-not $q -and $ch -eq ']') { $br = $false }
        if (-not $q -and -not $br) { if ($ch -eq '.') { [void]$sb.Append($script:XlDec); continue } elseif ($ch -eq ',') { [void]$sb.Append($script:XlTho); continue } }
        [void]$sb.Append($ch)
    }
    return $sb.ToString()
}
# Conditional-format / validation formulas are also parsed in local syntax: swap the list separator
function LF([string]$formula) { if ($script:XlList -eq ',') { return $formula }; return $formula.Replace(',', $script:XlList) }
function Close-Excel($xl, $wb, [switch]$Save) {
    if ($wb) { if ($Save) { $wb.Save() }; $wb.Close($false) }
    if ($xl) { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
function Get-Sheet($wb, [string]$name) { return $wb.Worksheets.Item($name) }

function Set-SheetBase($ws, [string]$tab = $null) {
    $ws.Activate(); $ws.Application.ActiveWindow.DisplayGridlines = $false
    $ws.Cells.Font.Name = $Font; $ws.Cells.Font.Size = 10; $ws.Cells.Font.Color = $C.Text
    if ($tab) { $ws.Tab.Color = (Hex $tab) }
}
# Title block: row 1 title, row 2 subtitle, thin navy rule under it
function Set-Title($ws, [string]$title, [string]$subtitle, [int]$lastCol = 12) {
    $ws.Rows.Item(1).RowHeight = 34; $ws.Rows.Item(2).RowHeight = 18; $ws.Rows.Item(3).RowHeight = 10
    $t = $ws.Cells.Item(1, 1); $t.Value2 = $title; $t.Font.Size = 18; $t.Font.Bold = $true; $t.Font.Color = $C.Navy; $t.VerticalAlignment = -4108
    $s = $ws.Cells.Item(2, 1); $s.Value2 = $subtitle; $s.Font.Size = 10; $s.Font.Color = $C.Muted
    $rule = $ws.Range($ws.Cells.Item(3, 1), $ws.Cells.Item(3, $lastCol)).Borders.Item(9)   # xlEdgeBottom
    $rule.LineStyle = 1; $rule.Weight = -4138; $rule.Color = $C.Navy
}
# Section header (dark text, blue underline) used on analysis-style sheets
function Set-Section($ws, [int]$row, [int]$col, [int]$width, [string]$text, [string]$note = $null) {
    $r = $ws.Range($ws.Cells.Item($row, $col), $ws.Cells.Item($row, $col + $width - 1))
    # NB: never name a local $c - PowerShell is case-insensitive and it would shadow the $C palette
    $cell = $ws.Cells.Item($row, $col); $cell.Value2 = $text.ToUpper(); $cell.Font.Bold = $true; $cell.Font.Size = 11; $cell.Font.Color = $C.Navy
    $b = $r.Borders.Item(9); $b.LineStyle = 1; $b.Weight = 2; $b.Color = $C.Blue2
    $ws.Rows.Item($row).RowHeight = 22
    if ($note) { $n = $ws.Cells.Item($row + 1, $col); $n.Value2 = $note; $n.Font.Size = 9; $n.Font.Italic = $true; $n.Font.Color = $C.Muted }
}
# Style a header row range (navy fill, white bold text)
function Set-HeaderStyle($rng) {
    $rng.Interior.Color = $C.Navy; $rng.Font.Color = $C.White; $rng.Font.Bold = $true
    $rng.VerticalAlignment = -4108; $rng.WrapText = $true; $rng.RowHeight = 30
}
# Light body styling for formula tables (thin horizontal rules)
function Set-BodyStyle($rng) {
    $b = $rng.Borders.Item(12); $b.LineStyle = 1; $b.Weight = 1; $b.Color = $C.Border     # inside horizontal
    $b = $rng.Borders.Item(9);  $b.LineStyle = 1; $b.Weight = 2; $b.Color = $C.Blue3      # bottom edge
}
function New-Table($ws, $rng, [string]$name, [string]$style = 'CL Navy') {
    $lo = $ws.ListObjects.Add(1, $rng, [Reflection.Missing]::Value, 1); $lo.Name = $name
    try { $lo.TableStyle = $style } catch { $lo.TableStyle = 'TableStyleLight9' }
    return $lo
}
# Convert a list of arrays to a 2D object array for fast Range.Value2 assignment
function To-2D($rows, [int]$ncol) {
    $n = @($rows).Count; $a = New-Object 'object[,]' $n, $ncol
    for ($i = 0; $i -lt $n; $i++) {
        $r = $rows[$i]
        for ($j = 0; $j -lt $ncol; $j++) {
            $v = $r[$j]; if ($v -is [System.Management.Automation.PSObject]) { $v = $v.PSObject.BaseObject }   # COM rejects PSObject wrappers
            $a[$i, $j] = $v
        }
    }
    return , $a
}
function Put($ws, [int]$row, [int]$col, $arr2d) {
    $nr = $arr2d.GetLength(0); $nc = $arr2d.GetLength(1)
    # .Value (not .Value2): PowerShell's COM binder caches Value2 as a String setter after scalar writes
    $rng = $ws.Range($ws.Cells.Item($row, $col), $ws.Cells.Item($row + $nr - 1, $col + $nc - 1)); $rng.Value = $arr2d
    return , $rng     # leading comma: stop PowerShell from enumerating the Range into single cells
}
function Rg($ws, [int]$r1, [int]$c1, [int]$r2, [int]$c2) { return , $ws.Range($ws.Cells.Item($r1, $c1), $ws.Cells.Item($r2, $c2)) }
# Column letter from index
function ColL([int]$n) { $s = ''; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [int][Math]::Floor(($n - 1) / 26) }; return $s }

# NOTE: write numeric constants with .Formula = [string]n - after a string write PowerShell's COM binder treats .Value2 as String-only.
