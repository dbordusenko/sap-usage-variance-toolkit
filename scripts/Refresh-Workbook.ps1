<#
.SYNOPSIS
  Rebuilds 'Report Pivot' from the export sheet, refreshes the internal pivots, recalculates and saves the workbook.
  Gate for the weekly cycle: stops if the period is missing, the capacity is exceeded or formulas return errors.

.DESCRIPTION
  Report Pivot contract (docs\METHODOLOGY.md 1.4): rows 6.. of 'Process Order Sum with Order' up to 'Grand Total';
  only lines with a component material code (not blank, not '#'); group by Product Family, Material, Material
  Description, Order, Component, Component Description, Component LIFO Pool; SUM Actual Quantity, Actual Quantity KG,
  Target Quantity, Actual Amount; Actual CPU per 100 KG = Actual Amount / Actual KG x 100. Sorted by family, material,
  order, component. Data from row 7, 'Grand Total' right after the last row; columns M:P keep their formulas.
  Workbook names (thresholds, plant, RunDate) are re-synced from config\settings.json. A copy goes to backup\ first.

.EXAMPLE
  .\scripts\Refresh-Workbook.ps1 -RunDate 2026-12-31
#>
[CmdletBinding()]
param([string]$WorkbookPath, [datetime]$RunDate = (Get-Date).Date)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
$WorkbookPath = Resolve-WorkbookPath $WorkbookPath
Assert-NotLocked $WorkbookPath
$N = [int]$Cfg.capacity.detailsRows
Write-Host "Workbook: $WorkbookPath  (run date $(DStr $RunDate))"
Backup-Workbook $WorkbookPath

$xl = New-HiddenExcel; $wb = $null
try {
    $wb = Open-WorkbookRW $xl $WorkbookPath
    $xl.Calculation = -4135
    Set-WorkbookNames $wb $RunDate
    $src = $wb.Worksheets.Item('Process Order Sum with Order'); $rp = $wb.Worksheets.Item('Report Pivot'); $det = $wb.Worksheets.Item('Details')
    foreach ($s in $src, $rp, $det) { Clear-SheetFilter $s }
    $sap = Txt $src.Range('B2').Value2
    if ($sap -notmatch '^\d{7}$') { throw "'Process Order Sum with Order'!B2 = '$sap' - expected one fiscal period like 2027001." }
    $sap2 = Txt $wb.Worksheets.Item('Process Order Summarization').Range('B2').Value2
    if ($sap2 -ne $sap) { throw "Export sheets have different periods: $sap2 vs $sap." }

    # ---------- read the export ----------
    $used = $src.UsedRange
    $lastR = $used.Row + $used.Rows.Count - 1; $lastC = $used.Column + $used.Columns.Count - 1
    $v = $src.Range($src.Cells.Item(5, 1), $src.Cells.Item($lastR, $lastC)).Value2
    $h = @{}; for ($c = 1; $c -le $lastC; $c++) { $k = Norm (Txt $v[1, $c]); if ($k -and -not $h.ContainsKey($k)) { $h[$k] = $c } }
    function Col([string]$name) { $k = Norm $name; if (-not $h.ContainsKey($k)) { throw "Column '$name' not found in row 5 of 'Process Order Sum with Order'." }; return $h[$k] }
    $cPF = Col 'Product Family Code'; $cMat = Col 'Material Code'; $cMD = Col 'Material Description'; $cOrd = Col 'Order'; $cComp = Col 'Component Material Code'
    $cCD = Col 'Component Material Description'; $cCL = Col 'Component LIFO Pool Code'; $cAQ = Col 'Actual Quantity'; $cAK = Col 'Actual Quantity KG'
    $cTQ = Col 'Target Quantity'; $cAA = Col 'Actual Amount USD'
    $agg = @{}; $nIn = 0
    for ($r = 2; $r -le $lastR - 4; $r++) {
        $first = Txt $v[$r, 1]
        if ($first -eq 'Grand Total') { break }
        $comp = $v[$r, $cComp]; $ct = Txt $comp
        if ($ct -eq '' -or $ct -eq '#') { continue }
        $nIn++
        $key = (Txt $v[$r, $cPF]), (Txt $v[$r, $cMat]), (Txt $v[$r, $cMD]), (Txt $v[$r, $cOrd]), $ct, (Txt $v[$r, $cCD]), (Txt $v[$r, $cCL]) -join [char]31
        if (-not $agg.ContainsKey($key)) {
            $agg[$key] = [pscustomobject]@{ PF = (Txt $v[$r, $cPF]); Mat = (Txt $v[$r, $cMat]); MD = (Txt $v[$r, $cMD]); Ord = (Txt $v[$r, $cOrd]); Comp = $comp; CompT = $ct
                CD = (Txt $v[$r, $cCD]); CL = (Txt $v[$r, $cCL]); AQ = 0.0; AK = 0.0; TQ = 0.0; AA = 0.0 }
        }
        $a = $agg[$key]; $a.AQ += (Num $v[$r, $cAQ]); $a.AK += (Num $v[$r, $cAK]); $a.TQ += (Num $v[$r, $cTQ]); $a.AA += (Num $v[$r, $cAA])
    }
    $lines = @($agg.Values | Sort-Object PF, Mat, Ord, CompT)
    if ($lines.Count -gt $N - 1) { throw "Report Pivot needs $($lines.Count) rows but Details capacity is $($N - 1) rows - run scripts\Extend-Capacity.ps1 -Rows $([math]::Ceiling($lines.Count * 1.5 / 1000) * 1000)." }

    # ---------- write Report Pivot ----------
    $RPL = $N + 6
    [void]$rp.Range("A7:L$RPL").ClearContents()
    $rows = New-Object System.Collections.Generic.List[object]
    $tot = @(0.0, 0.0, 0.0, 0.0)
    foreach ($l in $lines) {
        $cpu = if ($l.AK -ne 0) { [math]::Round($l.AA / $l.AK * 100, 4) } else { 0.0 }
        $rows.Add(@($l.PF, $l.Mat, $l.MD, $l.Ord, $l.Comp, $l.CD, $l.CL, [math]::Round($l.AQ, 6), [math]::Round($l.AK, 6), [math]::Round($l.TQ, 6), [math]::Round($l.AA, 4), $cpu))
        $tot[0] += $l.AQ; $tot[1] += $l.AK; $tot[2] += $l.TQ; $tot[3] += $l.AA
    }
    $rows.Add(@('Grand Total', '', '', '', '', '', '', [math]::Round($tot[0], 6), [math]::Round($tot[1], 6), [math]::Round($tot[2], 6), [math]::Round($tot[3], 4), ''))
    $rp.Range("D7:D$RPL").NumberFormat = '@'
    Put-Block $rp 7 1 $rows.ToArray()
    $rp.Range('B2').NumberFormat = '@'; Set-Cell $rp 2 2 $sap; Set-Cell $rp 3 2 ([string]$Cfg.plant)
    Write-Host "Report Pivot: $($lines.Count) order x component lines from $nIn export lines (period $sap)"

    # ---------- recalc, pivots ----------
    $xl.Calculation = -4105
    $xl.CalculateFull()
    $np = 0
    foreach ($ws in $wb.Worksheets) { foreach ($pt in $ws.PivotTables()) { if ($pt.PivotCache().SourceType -eq 1) { [void]$pt.RefreshTable(); $np++ } } }
    # hide the empty variance type column (lines without a type) in pivots that have the field on an axis
    foreach ($ws in $wb.Worksheets) { foreach ($pt in $ws.PivotTables()) {
        try { $pf = $pt.PivotFields('Variance Type'); if ($pf.Orientation -ne 0) { foreach ($it in $pf.PivotItems()) { if ((Txt $it.Name) -eq '' -or $it.Name -eq '(blank)') { try { $it.Visible = $false } catch { } } } } } catch { }
    } }
    if ($np) { $xl.CalculateFull() }
    Write-Host "Internal pivots refreshed: $np"
    $chk = $wb.Worksheets.Item('Checks')
    $cap = [string]$chk.Range('D12').Text; Write-Host "  Capacity: $cap"
    if ($cap -like 'EXCEEDED*') { throw "Details capacity exceeded: $cap" }
    $err = [int](Num $chk.Range('C13').Value2); Write-Host "  Formula errors: $err"
    if ($err -gt 0) { throw "Formula errors on Details / Report Pivot / UV Comments: $err - fix before loading." }
    Write-Host ("  Tie-out total - types: {0}; Total Usage F/(U) {1:N0}" -f $chk.Range('B14').Text, (Num $chk.Range('B4').Value2))
    $wb.Save()
    Write-Host 'Recalculated and saved.' -ForegroundColor Green
} finally { Close-Excel $xl $wb }
