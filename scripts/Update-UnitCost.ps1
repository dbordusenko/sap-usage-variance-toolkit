<#
.SYNOPSIS
  Unit cost monitoring: actual vs target cost per kg by material and period, split material vs conversion.
  Writes Access VA_Hist_UnitCost and the workbook sheet 'Unit Cost' (tables + chart).

.DESCRIPTION
  Source: POSumm_Order_Detail (every loaded period; the latest load of a period replaces it).
    KG produced        = |actual KG of output lines| (component = material)
    Material USD       = component lines (component <> material); Conversion USD = activity lines (excluded activity types skipped)
    Actual cost / kg   = (material + conversion actual USD) / KG produced
    Target cost / kg   = (material + conversion target USD) / KG produced by orders that have a target
                         (orders without plan have no target and would understate it)
  VA_Hist_UnitCost: one row per period x material, replaced on every run (SnapshotDate = latest snapshot of the period on or
  before -RunDate; the cost data itself is the latest load of each period).
  A copy of the workbook goes to backup\ first.

.EXAMPLE
  .\scripts\Update-UnitCost.ps1
#>
[CmdletBinding()]
param([string]$WorkbookPath, [string]$AccessPath, [int]$Periods = 6, [datetime]$RunDate = (Get-Date).Date)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
$WorkbookPath = Resolve-WorkbookPath $WorkbookPath
$AccessPath = Resolve-DatabasePath $AccessPath
Assert-NotLocked $WorkbookPath
$excl = @($Cfg.machineHours.exclude)

$ac = Open-Access $AccessPath
try {
    Ensure-Tables $ac @('VA_Hist_UnitCost')
    $rows = Query $ac "SELECT [Period] AS xP, [Material] AS xM, [Material Desc] AS xD, [Order] AS xO, [Component] AS xC, [Activity Type] AS xA, [Actual Quantity KG] AS xK, [Actual Amount] AS xAA, [Target Amount] AS xTA, [Target Quantity] AS xTQ FROM POSumm_Order_Detail"
    $hasT = @{}; foreach ($r in $rows.Rows) { if ((Num $r.xTQ) -ne 0) { $hasT["$(Txt $r.xP)|$(Txt $r.xO)"] = $true } }
    $uc = @{}
    foreach ($r in $rows.Rows) {
        $p = Txt $r.xP; $m = Txt $r.xM; $k = "$p|$m"; $c = Txt $r.xC; $a = Txt $r.xA
        if (-not $uc.ContainsKey($k)) { $uc[$k] = [pscustomobject]@{ P = $p; M = $m; D = (Txt $r.xD); Kg = 0.0; KgT = 0.0; AM = 0.0; AC = 0.0; TM = 0.0; TC = 0.0 } }
        $x = $uc[$k]; $tgtOrder = $hasT.ContainsKey("$p|$(Txt $r.xO)")
        if ($c -ne '' -and $c -eq $m) { $kg = [math]::Abs((Num $r.xK)); $x.Kg += $kg; if ($tgtOrder) { $x.KgT += $kg } }
        elseif ($c -ne '') { $x.AM += (Num $r.xAA); $x.TM += (Num $r.xTA) }
        elseif ($a -ne '' -and $excl -notcontains $a) { $x.AC += (Num $r.xAA); $x.TC += (Num $r.xTA) }
    }
    $snaps = @{}; foreach ($r in (Query $ac "SELECT YYPP, MAX(SnapshotDate) AS xD FROM VA_Hist_Usage WHERE SnapshotDate <= $(AccDate $RunDate.Date) GROUP BY YYPP").Rows) { $snaps[(Txt $r.YYPP)] = ([datetime]$r.xD).Date }
    $tx = $ac.BeginTransaction()
    try {
        foreach ($p in @($uc.Values | ForEach-Object { $_.P } | Sort-Object -Unique)) { [void](Exec $ac "DELETE FROM VA_Hist_UnitCost WHERE YYPP = '$p'" $tx) }
        $ins = New-Cmd $ac 'INSERT INTO VA_Hist_UnitCost (SnapshotDate, YYPP, Material, MaterialDesc, KgProduced, KgWithTarget, ActMaterialUSD, ActConversionUSD, TgtMaterialUSD, TgtConversionUSD) VALUES (?,?,?,?,?,?,?,?,?,?)' @($TD, $TW, $TW, $TW, $TF, $TF, $TF, $TF, $TF, $TF) $tx
        foreach ($x in $uc.Values) { if ($x.Kg -le 0) { continue }; [void](Invoke-Cmd $ins @($(if ($snaps.ContainsKey($x.P)) { $snaps[$x.P] } else { $null }), $x.P, $x.M, (Cut $x.D 120), $x.Kg, $x.KgT, $x.AM, $x.AC, $x.TM, $x.TC)) }
        $tx.Commit()
    } catch { $tx.Rollback(); throw }
} finally { $ac.Close() }

$data = @($uc.Values | Where-Object { $_.Kg -gt 0 })
if (-not $data) { throw 'No output lines (component = material) in POSumm_Order_Detail - load the exports first.' }
$per = @($data | ForEach-Object { $_.P } | Sort-Object -Unique | Select-Object -Last $Periods); $lastP = $per[-1]
function PerKg([double]$usd, [double]$kg) { if ($kg -gt 0) { return [math]::Round($usd / $kg, 4) }; return $null }
$idx = @{}; foreach ($x in $data) { $idx["$($x.P)|$($x.M)"] = $x }
$mats = @($data | Where-Object { $_.P -eq $lastP } | Sort-Object { -[math]::Abs((($_.AM + $_.AC) / $_.Kg - $(if ($_.KgT -gt 0) { ($_.TM + $_.TC) / $_.KgT } else { ($_.AM + $_.AC) / $_.Kg })) * $_.Kg) })
$allMats = @($data | ForEach-Object { $_.M } | Sort-Object -Unique)

Backup-Workbook $WorkbookPath
$xl = New-HiddenExcel; $wb = $null
try {
    $wb = Open-WorkbookRW $xl $WorkbookPath
    $ws = Get-Sheet $wb 'Unit Cost'
    foreach ($co in @($ws.ChartObjects())) { [void]$co.Delete() }
    [void]$ws.Cells.Clear()
    Set-Cell $ws 1 1 "Unit cost per kg - actual vs target by material (latest period $lastP; source POSumm_Order_Detail). + = actual above target"
    $ws.Range('A1').Font.Bold = $true; $ws.Range('A1').Font.Size = 14
    Set-Cell $ws 2 1 'Actual cost/kg = (material + conversion actual USD) / KG produced. Target cost/kg = target USD / KG of orders with a target. Material = component lines, conversion = activity lines.'
    $ws.Range('A2').Font.Italic = $true
    # 1 latest period
    $r = 4; Set-Cell $ws $r 1 "1. Latest period $lastP"; $ws.Cells.Item($r, 1).Font.Bold = $true; $ws.Cells.Item($r, 1).Font.Size = 12
    $hdr = @('Material', 'Description', 'KG produced', 'Actual cost/kg', 'Target cost/kg', 'Variance USD/kg', 'Variance %', 'Actual material/kg', 'Target material/kg', 'Actual conversion/kg', 'Target conversion/kg', 'Material var/kg', 'Conversion var/kg', 'Variance USD (var/kg x KG)')
    $tab = @(, $hdr)
    foreach ($x in $mats) {
        $a = PerKg ($x.AM + $x.AC) $x.Kg; $t = PerKg ($x.TM + $x.TC) $x.KgT; $am = PerKg $x.AM $x.Kg; $tm = PerKg $x.TM $x.KgT; $acv = PerKg $x.AC $x.Kg; $tcv = PerKg $x.TC $x.KgT
        $v = if ($null -ne $t) { [math]::Round($a - $t, 4) } else { $null }
        $tab += , @($x.M, $x.D, [math]::Round($x.Kg, 0), $a, $t, $v, $(if ($t) { [math]::Round($v / $t, 4) } else { $null }), $am, $tm, $acv, $tcv,
            $(if ($null -ne $tm) { [math]::Round($am - $tm, 4) } else { $null }), $(if ($null -ne $tcv) { [math]::Round($acv - $tcv, 4) } else { $null }), $(if ($null -ne $v) { [math]::Round($v * $x.Kg, 0) } else { $null }))
    }
    Put-Block $ws ($r + 1) 1 $tab
    $h = $ws.Range($ws.Cells.Item($r + 1, 1), $ws.Cells.Item($r + 1, $hdr.Count)); $h.Font.Bold = $true; $h.Interior.Color = $HDRFILL; $h.WrapText = $true
    $l1 = $r + 1 + $mats.Count
    $ws.Range($ws.Cells.Item($r + 2, 3), $ws.Cells.Item($l1, 3)).NumberFormat = '#,##0'
    $ws.Range($ws.Cells.Item($r + 2, 4), $ws.Cells.Item($l1, 6)).NumberFormat = '0.0000;[Red]-0.0000'
    $ws.Range($ws.Cells.Item($r + 2, 7), $ws.Cells.Item($l1, 7)).NumberFormat = '0.0%;[Red]-0.0%'
    $ws.Range($ws.Cells.Item($r + 2, 8), $ws.Cells.Item($l1, 13)).NumberFormat = '0.0000;[Red]-0.0000'
    $ws.Range($ws.Cells.Item($r + 2, 14), $ws.Cells.Item($l1, 14)).NumberFormat = $USDFMT
    # 2 trend: actual cost/kg, 3 variance %
    $r = $l1 + 2
    foreach ($blk in @(@('2. Trend - actual cost per kg by period', 'A'), @('3. Trend - target cost per kg by period', 'T'), @('4. Trend - variance % vs target by period', 'V'))) {
        Set-Cell $ws $r 1 $blk[0]; $ws.Cells.Item($r, 1).Font.Bold = $true; $ws.Cells.Item($r, 1).Font.Size = 12
        $tb = @(, (@('Material', 'Description') + $per))
        foreach ($m in $allMats) {
            $vals = @(); $desc = ''
            foreach ($p in $per) {
                $val = $null; $x = $idx["$p|$m"]
                if ($x) {
                    $desc = $x.D; $a = PerKg ($x.AM + $x.AC) $x.Kg; $t = PerKg ($x.TM + $x.TC) $x.KgT
                    if ($blk[1] -eq 'A') { $val = $a } elseif ($blk[1] -eq 'T') { $val = $t } elseif ($t) { $val = [math]::Round(($a - $t) / $t, 4) }
                }
                $vals += , $val
            }
            $tb += , (@($m, $desc) + $vals)
        }
        Put-Block $ws ($r + 1) 1 $tb
        $h = $ws.Range($ws.Cells.Item($r + 1, 1), $ws.Cells.Item($r + 1, $per.Count + 2)); $h.Font.Bold = $true; $h.Interior.Color = $HDRFILL
        $fmt = if ($blk[1] -eq 'V') { '0.0%;[Red]-0.0%' } else { '0.0000' }
        $ws.Range($ws.Cells.Item($r + 2, 3), $ws.Cells.Item($r + 1 + $allMats.Count, $per.Count + 2)).NumberFormat = $fmt
        if ($blk[1] -eq 'V') { $vr = $r }
        $r = $r + 3 + $allMats.Count
    }
    # chart: variance % trend for the 6 materials with the largest |variance USD| in the latest period
    $top = @($mats | Select-Object -First 6 | ForEach-Object { $_.M })
    $co = $ws.ChartObjects().Add(20, $ws.Cells.Item($r + 1, 1).Top, 640, 300)
    $ch = $co.Chart; $ch.ChartType = 65   # xlLineMarkers
    while ($ch.SeriesCollection().Count -gt 0) { [void]$ch.SeriesCollection(1).Delete() }
    $k = 0
    for ($i = 0; $i -lt $allMats.Count; $i++) {
        if ($top -notcontains $allMats[$i]) { continue }
        $rr = $vr + 2 + $i
        $s = $ch.SeriesCollection().NewSeries(); $s.Name = [string]$allMats[$i]
        $s.Values = $ws.Range($ws.Cells.Item($rr, 3), $ws.Cells.Item($rr, $per.Count + 2)); $s.XValues = $ws.Range($ws.Cells.Item($vr + 1, 3), $ws.Cells.Item($vr + 1, $per.Count + 2))
        $s.Format.Line.ForeColor.RGB = $PAL[$k % 8]; $s.MarkerBackgroundColor = $PAL[$k % 8]; $s.MarkerForegroundColor = $PAL[$k % 8]; $k++
    }
    $ch.HasTitle = $true; $ch.ChartTitle.Text = 'Unit cost variance % vs target by period (top materials by |variance USD|)'; $ch.ChartTitle.Font.Size = 12
    $ch.Axes(2).TickLabels.NumberFormat = '0%'; $ch.HasLegend = $true; $ch.Legend.Position = -4107
    $ws.Columns.Item(1).ColumnWidth = 12; $ws.Columns.Item(2).ColumnWidth = 28; $ws.Range('C1:N1').EntireColumn.ColumnWidth = 13
    $wb.Save()
    Write-Host ("Unit Cost: {0} materials, periods {1}; VA_Hist_UnitCost updated. Saved." -f $allMats.Count, ($per -join ', ')) -ForegroundColor Green
} finally { Close-Excel $xl $wb }
