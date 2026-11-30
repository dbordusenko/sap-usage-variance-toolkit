<#
.SYNOPSIS
  Builds the 'KPI' sheet of the workbook and appends the run's KPIs to Access table VA_KPI_History.

.DESCRIPTION
  Run after Snapshot-History, Update-UVComments, Sync-IssueLog, Build-HistoryReport and Update-UnitCost (Run-Weekly).
  A copy of the workbook goes to backup\ first. Re-running for the same snapshot replaces that snapshot's KPI rows.
  Sections
   1 Master data quality (live formulas on 'Checks'); master-data share of |variance| = (|Substitution| + |No plan|) / sum |all types|
   2 Month-end run rate (latest snapshot): PTD / days covered x days in month for Usage, Substitution, No plan;
     Not issued is a posting-timing item and is not extrapolated. Same rule by equipment.
   3 Issues week over week (VA_Issue_Events 'seen'): exposure now vs previous run
   4 Decision latency and AAR (VA_Alerts): DT = Intervention on - Alert generated; AAR = Tier 1-2 alerts acted on within
     aar.businessDays business days / mature alerts (alert >= businessDays old); zone vs the 55-75 % band; immature alerts,
     false-positive rate, playbook vs non-playbook DT, threshold widenings (frequency cap)
   5 Capacity: hours per day by equipment, latest vs average of the previous <= capacity.historyPeriods periods,
     efficiency (std / actual hours), under-load flag below capacity.underLoadPct
   6 Unit cost: materials with the largest variance per kg (VA_Hist_UnitCost, latest period)
   7 KPI history (VA_KPI_History): one row per snapshot
#>
[CmdletBinding()]
param([string]$WorkbookPath, [string]$AccessPath, [datetime]$RunDate = (Get-Date).Date, [int]$KeepBackups = 10)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
$WorkbookPath = Resolve-WorkbookPath $WorkbookPath
$AccessPath = Resolve-DatabasePath $AccessPath
Assert-NotLocked $WorkbookPath
$RunDate = $RunDate.Date
$aarDays = [int]$Cfg.aar.businessDays
Write-Host "Workbook: $WorkbookPath`nAccess  : $AccessPath`nRun     : $(DStr $RunDate)"

# ---------------- Access: read ----------------
$ac = Open-Access $AccessPath
Ensure-Tables $ac @('VA_KPI_History', 'VA_Alerts', 'VA_Threshold_Log', 'VA_Hist_UnitCost')
$snapRow = Query $ac "SELECT TOP 1 YYPP AS xP, SapPeriod AS xS, MAX(SnapshotDate) AS xD FROM VA_Hist_Usage WHERE SnapshotDate <= $(AccDate $RunDate) GROUP BY YYPP, SapPeriod ORDER BY MAX(SnapshotDate) DESC"
if ($snapRow.Rows.Count -eq 0) { $ac.Close(); throw 'VA_Hist_Usage is empty - run Snapshot-History.ps1 -Apply first.' }
$yypp = Txt $snapRow.Rows[0].xP; $sap = Txt $snapRow.Rows[0].xS; $snapD = ([datetime]$snapRow.Rows[0].xD).Date
$dim = Get-DaysInPeriod $sap; $daysCov = Get-DaysCovered $sap $snapD; $factor = $dim / $daysCov
Write-Host "Period $sap ($yypp), snapshot $(DStr $snapD), days covered $daysCov of $dim"
$byType = Query $ac "SELECT VarianceType AS xT, SUM(UsageUSD) AS xU, COUNT(*) AS xN FROM VA_Hist_Usage WHERE YYPP='$yypp' AND SnapshotDate=$(AccDate $snapD) GROUP BY VarianceType"
$byEq = Query $ac "SELECT u.CCTR AS xC, e.Equipment AS xE, SUM(u.UsageUSD) AS xU, SUM(IIF(u.VarianceType='Not issued', u.UsageUSD, 0)) AS xNI FROM VA_Hist_Usage AS u LEFT JOIN VA_Equipment AS e ON u.CCTR = e.CCTR WHERE u.YYPP='$yypp' AND u.SnapshotDate=$(AccDate $snapD) GROUP BY u.CCTR, e.Equipment"
$eqName = @{}; $eqList = @(); foreach ($r in (Query $ac 'SELECT CCTR, Equipment, InList FROM VA_Equipment ORDER BY SortOrder, CCTR').Rows) { $eqName[(Txt $r.CCTR)] = Txt $r.Equipment; if ($r.InList -eq $true) { $eqList += (Txt $r.CCTR) } }

$issues = @(); $seenNow = @{}; $seenPrev = @{}; $prevRun = $null; $lastRun = $null
if (Has-Table $ac 'VA_Issue_State') {
    foreach ($r in (Query $ac 'SELECT * FROM VA_Issue_State').Rows) {
        $issues += [pscustomobject]@{ Key = Txt $r.IssueKey; ID = Txt $r.IssueID; Mat = Txt $r.Material; Status = Txt $r.Status; Owner = Txt $r.Owner
            FD = $(if ($r.FirstDetected -is [DBNull]) { $null } else { ([datetime]$r.FirstDetected).Date }); Ack = $(if ($r.ReviewedOn -is [DBNull]) { $null } else { ([datetime]$r.ReviewedOn).Date })
            Dec = $(if ($r.DecisionOn -is [DBNull]) { $null } else { ([datetime]$r.DecisionOn).Date }); Res = $(if ($r.ResolvedOn -is [DBNull]) { $null } else { ([datetime]$r.ResolvedOn).Date }); Exp = Num $r.ExposureUSD; Tier = Num $r.Tier }
    }
    $runs = Query $ac "SELECT DISTINCT RunDate AS xR FROM VA_Issue_Events WHERE EventType='seen' AND RunDate <= $(AccDate $RunDate) ORDER BY RunDate DESC"
    if ($runs.Rows.Count -ge 1) { $lastRun = ([datetime]$runs.Rows[0].xR).Date }
    if ($runs.Rows.Count -ge 2) { $prevRun = ([datetime]$runs.Rows[1].xR).Date }
    foreach ($pair in @(@($lastRun, $seenNow), @($prevRun, $seenPrev))) {
        if (-not $pair[0]) { continue }
        foreach ($r in (Query $ac "SELECT IssueKey AS xK, ExposureUSD AS xU FROM VA_Issue_Events WHERE EventType='seen' AND RunDate=$(AccDate $pair[0])").Rows) { $pair[1][(Txt $r.xK)] = Num $r.xU }
    }
}
$alerts = @(); foreach ($r in (Query $ac "SELECT * FROM VA_Alerts WHERE AlertGenerated <= $(AccDate $RunDate)").Rows) {
    $alerts += [pscustomobject]@{ ID = Txt $r.AlertID; Tier = Num $r.Tier; AG = ([datetime]$r.AlertGenerated).Date; IO = $(if ($r.InterventionOn -is [DBNull]) { $null } else { ([datetime]$r.InterventionOn).Date })
        RR = Txt $r.ReviewResult; PB = Txt $r.PlaybookInvoked; Basis = Txt $r.TierBasis }
}
$widenN = [int](Query $ac "SELECT COUNT(*) FROM VA_Threshold_Log WHERE RunDate > $(AccDate $RunDate.AddDays(-30)) AND RunDate <= $(AccDate $RunDate)").Rows[0][0]
$mh = Get-MachineHours $ac
$ucRows = Query $ac "SELECT Material AS xM, MaterialDesc AS xD, KgProduced AS xK, KgWithTarget AS xKT, ActMaterialUSD AS xAM, ActConversionUSD AS xAC, TgtMaterialUSD AS xTM, TgtConversionUSD AS xTC FROM VA_Hist_UnitCost WHERE YYPP='$yypp'"

# ---------------- metrics ----------------
$TypeTot = @{}; foreach ($r in $byType.Rows) { $TypeTot[(Txt $r.xT)] = Num $r.xU }
function TU($k) { if ($TypeTot.ContainsKey($k)) { return $TypeTot[$k] }; return 0.0 }
$uUsage = TU 'Usage'; $uNI = TU 'Not issued'; $uSub = TU 'Substitution / unplanned'; $uNP = TU 'No plan - target by BOM'
$absAll = [math]::Abs($uUsage) + [math]::Abs($uNI) + [math]::Abs($uSub) + [math]::Abs($uNP)
$mdShare = if ($absAll) { ([math]::Abs($uSub) + [math]::Abs($uNP)) / $absAll } else { $null }
$fcUsage = $uUsage * $factor; $fcSub = $uSub * $factor; $fcNP = $uNP * $factor; $fcTotal = $fcUsage + $fcSub + $fcNP + $uNI

$open = @($issues | Where-Object { -not $_.Res })
$nAck = @($issues | Where-Object { $_.Ack }).Count; $nDec = @($issues | Where-Object { $_.Dec }).Count
$medAck = Median @($issues | Where-Object { $_.Ack -and $_.FD } | ForEach-Object { ($_.Ack - $_.FD).TotalDays })
$medDec = Median @($issues | Where-Object { $_.Dec -and $_.FD } | ForEach-Object { ($_.Dec - $_.FD).TotalDays })
$a12 = @($alerts | Where-Object { $_.Tier -in 1, 2 })
$mature = @($a12 | Where-Object { (Busdays $_.AG $RunDate) -ge $aarDays })
$acted = @($mature | Where-Object { $_.IO -and $_.IO -ge $_.AG -and (Busdays $_.AG $_.IO) -le $aarDays })
$aar = if ($mature.Count) { $acted.Count / $mature.Count } else { $null }
$zone = if ($null -eq $aar) { 'no mature alerts yet' } elseif ($aar -lt $Cfg.aar.fatigueBelow) { 'alert fatigue (< 40%)' } elseif ($aar -lt $Cfg.aar.bandLow) { 'below target band' } elseif ($aar -le $Cfg.aar.bandHigh) { 'target band 55-75%' } elseif ($aar -le $Cfg.aar.conservativeAbove) { 'above band' } else { 'thresholds too conservative (> 85%)' }
$dtBd = @($a12 | Where-Object { $_.IO -and $_.IO -ge $_.AG } | ForEach-Object { [double](Busdays $_.AG $_.IO) })
$medDT = Median $dtBd
$dtPb = @($a12 | Where-Object { $_.PB -eq 'Y' -and $_.IO -and $_.IO -ge $_.AG } | ForEach-Object { ($_.IO - $_.AG).TotalDays })
$dtNo = @($a12 | Where-Object { $_.PB -ne 'Y' -and $_.IO -and $_.IO -ge $_.AG } | ForEach-Object { ($_.IO - $_.AG).TotalDays })
$reviewed = @($a12 | Where-Object { $_.RR -in 'Confirmed', 'False positive' }); $fp = @($reviewed | Where-Object { $_.RR -eq 'False positive' })
$fpRate = if ($reviewed.Count) { $fp.Count / $reviewed.Count } else { $null }
$openExp = ($open | ForEach-Object { [math]::Abs($(if ($seenNow.ContainsKey($_.Key)) { $seenNow[$_.Key] } else { $_.Exp })) } | Measure-Object -Sum).Sum

# capacity
$loadPer = @($mh.Hrs.Keys | ForEach-Object { ($_ -split '\|')[1] } | Sort-Object -Unique)
$lastP = if ($loadPer -contains $yypp) { $yypp } elseif ($loadPer.Count) { $loadPer[-1] } else { '' }
$prevPer = @($loadPer | Where-Object { $_ -lt $lastP } | Select-Object -Last ([int]$Cfg.capacity.historyPeriods))
function Days-Of([string]$p) { $sp = Get-SapFromYypp $p; if ($p -eq $yypp) { return $daysCov }; return (Get-DaysInPeriod $sp) }
$cap = @(); $plantH = 0.0; $plantT = 0.0
foreach ($cc in @($eqList + @($mh.Hrs.Keys | ForEach-Object { ($_ -split '\|')[0] } | Where-Object { $eqList -notcontains $_ } | Sort-Object -Unique))) {
    $k = "$cc|$lastP"; $h = Num $mh.Hrs[$k]; $t = Num $mh.Tgt[$k]
    $hd = if ($lastP) { $h / (Days-Of $lastP) } else { 0.0 }
    $prevD = @($prevPer | ForEach-Object { (Num $mh.Hrs["$cc|$_"]) / (Days-Of $_) })
    $avg = if ($prevD.Count) { ($prevD | Measure-Object -Average).Average } else { $null }
    $vs = if ($avg) { $hd / $avg - 1 } else { $null }
    $plantH += $h; $plantT += $t
    $cap += [pscustomobject]@{ CC = $cc; Name = $eqName[$cc]; Rule = [string]$mh.Rule[$k]; Hrs = $h; HD = $hd; Avg = $avg; Vs = $vs; Eff = $(if ($h) { $t / $h } else { $null })
        Flag = $(if ($null -ne $vs -and $vs -lt [double]$Cfg.capacity.underLoadPct) { 'UNDER-LOAD' } elseif ($h -and $t / $h -lt 0.9) { 'efficiency < 90%' } else { '' }) }
}
$plantHD = if ($lastP) { $plantH / (Days-Of $lastP) } else { $null }
$plantEff = if ($plantH) { $plantT / $plantH } else { $null }
$under = @($cap | Where-Object { $_.Flag -eq 'UNDER-LOAD' }).Count
# unit cost
$uc = @($ucRows.Rows | Where-Object { (Num $_.xK) -gt 0 } | ForEach-Object {
        $a = ((Num $_.xAM) + (Num $_.xAC)) / (Num $_.xK); $t = if ((Num $_.xKT) -gt 0) { ((Num $_.xTM) + (Num $_.xTC)) / (Num $_.xKT) } else { $null }
        [pscustomobject]@{ M = Txt $_.xM; D = Txt $_.xD; Kg = Num $_.xK; A = $a; T = $t; V = $(if ($null -ne $t) { $a - $t } else { $null }); VUSD = $(if ($null -ne $t) { ($a - $t) * (Num $_.xK) } else { 0.0 }) } })
$ucVar = ($uc | Measure-Object VUSD -Sum).Sum
Write-Host ("Usage PTD {0:N0}; master-data share {1}; month-end estimate {2:N0}; open {3}; AAR {4} ({5} of {6} mature) - {7}; plant hrs/day {8:N1}, efficiency {9}" -f ($uUsage + $uNI + $uSub + $uNP), $(if ($null -ne $mdShare) { $mdShare.ToString('P0') } else { 'n/a' }), $fcTotal, $open.Count, $(if ($null -ne $aar) { $aar.ToString('P0') } else { 'n/a' }), $acted.Count, $mature.Count, $zone, $plantHD, $(if ($null -ne $plantEff) { $plantEff.ToString('P0') } else { 'n/a' }))

# ---------------- Access: KPI history ----------------
$kpi = [ordered]@{
    'Usage F/(U) PTD total' = ($uUsage + $uNI + $uSub + $uNP); 'Usage PTD' = $uUsage; 'Not issued PTD' = $uNI; 'Substitution PTD' = $uSub; 'No plan PTD' = $uNP
    'Master-data share of |variance|' = $mdShare; 'Month-end estimate total' = $fcTotal; 'Days covered' = $daysCov
    'Issues' = $issues.Count; 'Open issues' = $open.Count; 'Open exposure USD' = $openExp; 'Acknowledged' = $nAck; 'Decided' = $nDec
    'Median ack latency d' = $medAck; 'Median decision latency d' = $medDec; 'Median DT business days' = $medDT; 'AAR' = $aar; 'AAR mature alerts' = $mature.Count
    'False-positive rate' = $fpRate; 'Thresholds widened 30d' = $widenN; 'Plant machine hrs per day' = $plantHD; 'Plant efficiency std/actual' = $plantEff; 'Equipment under-loaded' = $under
    'Unit cost variance USD' = $ucVar }
$tx = $ac.BeginTransaction()
try {
    $d = New-Cmd $ac 'DELETE FROM VA_KPI_History WHERE SnapshotDate = ? AND YYPP = ?' @($TD, $TW) $tx; [void](Invoke-Cmd $d @($snapD, $yypp))
    $i = New-Cmd $ac 'INSERT INTO VA_KPI_History (SnapshotDate, YYPP, Metric, MetricValue, LoggedAt) VALUES (?,?,?,?,?)' @($TD, $TW, $TW, $TF, $TD) $tx
    foreach ($k in $kpi.Keys) { [void](Invoke-Cmd $i @($snapD, $yypp, $k, $(if ($null -eq $kpi[$k]) { $null } else { [double]$kpi[$k] }), (Get-Date))) }
    $tx.Commit()
} catch { $tx.Rollback(); $ac.Close(); throw }
$hist = Query $ac 'SELECT SnapshotDate AS xD, YYPP AS xP, Metric AS xM, MetricValue AS xV FROM VA_KPI_History ORDER BY SnapshotDate'
$ac.Close()

# ---------------- workbook ----------------
Backup-Workbook $WorkbookPath $KeepBackups
$xl = New-HiddenExcel; $wb = $null
try {
    $wb = Open-WorkbookRW $xl $WorkbookPath
    $ws = Get-Sheet $wb 'KPI'
    foreach ($co in @($ws.ChartObjects())) { [void]$co.Delete() }
    [void]$ws.Cells.Clear()
    $script:row = 1
    function Put-Row([object[]]$v, [string]$style = '') {
        $vals = @(); $forms = @()
        for ($j = 0; $j -lt $v.Count; $j++) { $x = $v[$j]; if ($x -is [string] -and $x.StartsWith('=')) { $forms += , @($j, $x); $vals += , $null } else { $vals += , $x } }
        if ($v.Count) { Put-Block $ws $script:row 1 @(, $vals) }
        foreach ($fm in $forms) { $ws.Cells.Item($script:row, $fm[0] + 1).Formula = $fm[1] }
        if ($style -eq 'title') { $ws.Cells.Item($script:row, 1).Font.Bold = $true; $ws.Cells.Item($script:row, 1).Font.Size = 12 }
        if ($style -eq 'hdr') { $rg = $ws.Range($ws.Cells.Item($script:row, 1), $ws.Cells.Item($script:row, $v.Count)); $rg.Font.Bold = $true; $rg.Interior.Color = $HDRFILL; $rg.WrapText = $true }
        if ($style -eq 'note') { $ws.Cells.Item($script:row, 1).Font.Italic = $true }
        $script:row++
    }
    function Fmt-Col([int]$col, [int]$r1, [int]$r2, [string]$f) { if ($r2 -ge $r1) { $ws.Range($ws.Cells.Item($r1, $col), $ws.Cells.Item($r2, $col)).NumberFormat = $f } }
    $usd = $USDFMT
    Put-Row @("KPI - period $sap, snapshot $(DStr $snapD) ($daysCov of $dim days covered), run $(DStr $RunDate). Built by scripts\Update-KPI.ps1") 'title'
    $ws.Cells.Item(1, 1).Font.Size = 14; $script:row++

    Put-Row @('1. Master data quality (live from sheet Checks)') 'title'
    Put-Row @('Indicator', 'Lines / orders', 'USD', 'Meaning') 'hdr'; $r1 = $script:row
    Put-Row @('BOM vs SAP target mismatch > 1%', '=Checks!N5', $null, 'Master data: BOM and SAP target disagree')
    Put-Row @('SAP target component not in BOM', '=Checks!N6', $null, 'Master data: BOM incomplete')
    Put-Row @('Substitution / unplanned (no Alt BOM)', '=Checks!C7', '=Checks!B7', 'Alt BOM missing in SAP')
    Put-Row @('Orders without plan (target by BOM)', '=Checks!C8', '=Checks!B8', 'Planning: orders released without plan')
    Put-Row @('Not issued (timing)', '=Checks!C6', '=Checks!B6', 'Plant: goods issue missing - fix before close')
    Put-Row @('Usage (real over/under consumption)', '=Checks!C5', '=Checks!B5', 'Operations')
    Put-Row @('Master-data share of |variance|', $null, '=IFERROR((ABS(Checks!B7)+ABS(Checks!B8))/(ABS(Checks!B5)+ABS(Checks!B6)+ABS(Checks!B7)+ABS(Checks!B8)),"n/a")', '(|Substitution| + |No plan|) / sum of |all types|')
    Fmt-Col 2 $r1 ($script:row - 1) '#,##0'; Fmt-Col 3 $r1 ($script:row - 2) $usd; Fmt-Col 3 ($script:row - 1) ($script:row - 1) '0%'
    $script:row++

    Put-Row @("2. Month-end run-rate estimate ($daysCov of $dim days; x $([math]::Round($factor, 3).ToString($script:Inv)))") 'title'
    Put-Row @('Variance type', 'Period-to-date USD', 'Month-end estimate USD', 'Note') 'hdr'; $r1 = $script:row
    Put-Row @('Usage', [math]::Round($uUsage, 0), [math]::Round($fcUsage, 0), 'linear run rate')
    Put-Row @('Substitution / unplanned', [math]::Round($uSub, 0), [math]::Round($fcSub, 0), 'linear run rate')
    Put-Row @('No plan - target by BOM', [math]::Round($uNP, 0), [math]::Round($fcNP, 0), 'linear run rate')
    Put-Row @('Not issued', [math]::Round($uNI, 0), [math]::Round($uNI, 0), 'timing - not extrapolated; should clear when posted')
    Put-Row @('Total', [math]::Round($uUsage + $uSub + $uNP + $uNI, 0), [math]::Round($fcTotal, 0), '')
    $ws.Range($ws.Cells.Item($script:row - 1, 1), $ws.Cells.Item($script:row - 1, 3)).Font.Bold = $true
    Fmt-Col 2 $r1 ($script:row - 1) $usd; Fmt-Col 3 $r1 ($script:row - 1) $usd
    $script:row++
    Put-Row @('By equipment: estimate = (period-to-date excl. Not issued) x factor + Not issued (not extrapolated)') 'note'
    Put-Row @('CCTR', 'Equipment', 'Period-to-date USD', 'Month-end estimate USD') 'hdr'; $r1 = $script:row
    foreach ($r in @($byEq.Rows | Sort-Object { -[math]::Abs((Num $_.xU)) })) { $uu = Num $r.xU; $nn = Num $r.xNI; Put-Row @((Txt $r.xC), (Txt $r.xE), [math]::Round($uu, 0), [math]::Round(($uu - $nn) * $factor + $nn, 0)) }
    Fmt-Col 3 $r1 ($script:row - 1) $usd; Fmt-Col 4 $r1 ($script:row - 1) $usd
    $script:row++

    Put-Row @("3. Issues - exposure now vs previous run ($(if ($lastRun) { DStr $lastRun } else { 'n/a' }) vs $(if ($prevRun) { DStr $prevRun } else { 'no previous run yet' }))") 'title'
    Put-Row @('Issue ID', 'Material', 'Owner', 'First detected', 'Age, days', 'Exposure now USD', 'Previous run USD', 'Change USD', 'Trend', 'Decided', 'Tier') 'hdr'; $r1 = $script:row
    foreach ($is in @($issues | Sort-Object { -[math]::Abs($(if ($seenNow.ContainsKey($_.Key)) { $seenNow[$_.Key] } else { $_.Exp })) })) {
        $now = if ($seenNow.ContainsKey($is.Key)) { $seenNow[$is.Key] } else { $null }; $prv = if ($seenPrev.ContainsKey($is.Key)) { $seenPrev[$is.Key] } else { $null }
        $chg = if ($null -ne $now -and $null -ne $prv) { [math]::Round($now - $prv, 0) } else { $null }
        $trend = if ($is.Res) { 'closed' } elseif ($null -eq $prv) { $(if ($prevRun) { 'new' } else { 'first run' }) } elseif ([math]::Abs($now) -gt [math]::Abs($prv) + 500) { 'growing' } elseif ([math]::Abs($now) -lt [math]::Abs($prv) - 500) { 'shrinking' } else { 'flat' }
        Put-Row @($is.ID, $is.Mat, $is.Owner, $is.FD, $(if ($is.FD) { ($(if ($is.Res) { $is.Res } else { $RunDate }) - $is.FD).Days } else { $null }),
            $(if ($null -ne $now) { [math]::Round($now, 0) } else { [math]::Round($is.Exp, 0) }), $(if ($null -ne $prv) { [math]::Round($prv, 0) } else { $null }), $chg, $trend, $(if ($is.Dec) { $is.Dec } else { 'no' }), $is.Tier)
    }
    Fmt-Col 4 $r1 ($script:row - 1) 'yyyy-mm-dd'; Fmt-Col 10 $r1 ($script:row - 1) 'yyyy-mm-dd'
    foreach ($cc in 6, 7, 8) { Fmt-Col $cc $r1 ($script:row - 1) $usd }
    $script:row++

    Put-Row @('4. Decision latency and Alert-to-Action Ratio (per alert, VA_Alerts)') 'title'
    Put-Row @('Metric', 'Value', 'Definition') 'hdr'
    Put-Row @('Issues tracked / open', "$($issues.Count) tracked, $($open.Count) open", 'UV Comments rows (material x period at or above the Tier 2 threshold)')
    Put-Row @('Alerts Tier 1 / Tier 2', "$(@($a12 | Where-Object { $_.Tier -eq 1 }).Count) / $(@($a12 | Where-Object { $_.Tier -eq 2 }).Count)", "provisional (cold-start) thresholds: $(@($a12 | Where-Object { $_.Basis -eq 'provisional' }).Count)")
    Put-Row @('Acknowledged / decided issues', "$nAck / $nDec of $($issues.Count)", 'Reviewed on set / Decision on set')
    Put-Row @('Median acknowledgement latency, days', $(if ($null -ne $medAck) { $medAck } else { 'n/a' }), 'Reviewed on - First detected')
    Put-Row @('Median decision latency, days', $(if ($null -ne $medDec) { $medDec } else { 'n/a' }), 'Decision on - First detected')
    Put-Row @('Median DT, business days', $(if ($null -ne $medDT) { $medDT } else { 'n/a' }), 'Intervention on - Alert generated (alerts with an intervention; open alerts are censored)')
    $rA = $script:row
    Put-Row @('Alert-to-Action Ratio (AAR)', $(if ($null -ne $aar) { $aar } else { 'n/a' }), "$($acted.Count) of $($mature.Count) mature Tier 1-2 alerts acted on within $aarDays business days; $($a12.Count - $mature.Count) immature. Zone: $zone (target band 55-75%)")
    Put-Row @('False-positive rate', $(if ($null -ne $fpRate) { $fpRate } else { 'n/a' }), "$($fp.Count) false positive of $($reviewed.Count) reviewed alerts (pending excluded)")
    $rF = $script:row - 1
    $pbTxt = if ($dtPb.Count) { '{0:N1}' -f ($dtPb | Measure-Object -Average).Average } else { 'n/a' }
    $noTxt = if ($dtNo.Count) { '{0:N1}' -f ($dtNo | Measure-Object -Average).Average } else { 'n/a' }
    Put-Row @('Avg DT playbook / non-playbook, days', "$pbTxt / $noTxt", 'Pre-authorized playbooks are Tier 1 only')
    Put-Row @('Thresholds widened (frequency cap), last 30 days', $widenN, "more than $($Cfg.tiers.capTier2Per30d) Tier 2 alerts of one material in 30 days -> VA_Threshold_Log, manual review")
    Put-Row @('Open exposure, USD', [math]::Round($openExp, 0), 'sum of |exposure| of open issues (latest run)')
    if ($null -ne $aar) { $ws.Cells.Item($rA, 2).NumberFormat = '0%' }; if ($null -ne $fpRate) { $ws.Cells.Item($rF, 2).NumberFormat = '0%' }
    $ws.Cells.Item($script:row - 1, 2).NumberFormat = $usd
    $script:row++

    Put-Row @("5. Capacity - machine hours, period $lastP ($(if ($lastP) { Days-Of $lastP } else { 0 }) days) vs average of previous $($prevPer.Count) period(s)") 'title'
    Put-Row @('CCTR', 'Equipment', 'Rule', 'Actual hrs', 'Hrs per day', 'Avg hrs/day previous', 'Load vs average', 'Efficiency std/actual', 'Flag') 'hdr'; $r1 = $script:row
    foreach ($c in $cap) { Put-Row @($c.CC, $c.Name, $c.Rule, [math]::Round($c.Hrs, 1), [math]::Round($c.HD, 2), $(if ($null -ne $c.Avg) { [math]::Round($c.Avg, 2) } else { $null }), $c.Vs, $c.Eff, $c.Flag) }
    Put-Row @('Plant', '', '', [math]::Round($plantH, 1), $(if ($null -ne $plantHD) { [math]::Round($plantHD, 2) } else { $null }), $null, $null, $plantEff, "$under under-loaded")
    $ws.Range($ws.Cells.Item($script:row - 1, 1), $ws.Cells.Item($script:row - 1, 9)).Font.Bold = $true
    Fmt-Col 4 $r1 ($script:row - 1) '#,##0.0'; Fmt-Col 5 $r1 ($script:row - 1) '0.00'; Fmt-Col 6 $r1 ($script:row - 1) '0.00'; Fmt-Col 7 $r1 ($script:row - 1) '0%;[Red]-0%'; Fmt-Col 8 $r1 ($script:row - 1) '0%'
    Put-Row @('Hours per day is not % utilization (no capacity data). Under-load = hours/day below the average of previous periods by more than capacity.underLoadPct.') 'note'
    $script:row++

    Put-Row @("6. Unit cost - largest variance per kg, period $yypp (sheet Unit Cost)") 'title'
    Put-Row @('Material', 'Description', 'KG produced', 'Actual cost/kg', 'Target cost/kg', 'Variance USD/kg', 'Variance USD') 'hdr'; $r1 = $script:row
    foreach ($u in @($uc | Sort-Object { -[math]::Abs($_.VUSD) } | Select-Object -First 5)) { Put-Row @($u.M, $u.D, [math]::Round($u.Kg, 0), $u.A, $u.T, $u.V, [math]::Round($u.VUSD, 0)) }
    Fmt-Col 3 $r1 ($script:row - 1) '#,##0'; foreach ($cc in 4, 5, 6) { Fmt-Col $cc $r1 ($script:row - 1) '0.0000;[Red]-0.0000' }; Fmt-Col 7 $r1 ($script:row - 1) $usd
    $script:row++

    Put-Row @('7. KPI history (Access VA_KPI_History, one row per snapshot)') 'title'
    $metrics = @($kpi.Keys)
    Put-Row (@('Snapshot', 'Period') + $metrics) 'hdr'; $r1 = $script:row
    $byDate = [ordered]@{}
    foreach ($h in $hist.Rows) { $k = (DStr ([datetime]$h.xD)) + '|' + (Txt $h.xP); if (-not $byDate.Contains($k)) { $byDate[$k] = @{} }; $byDate[$k][(Txt $h.xM)] = $(if ($h.xV -is [DBNull]) { $null } else { [double]$h.xV }) }
    foreach ($k in $byDate.Keys) {
        $p = $k -split '\|'; $vals = @([datetime]::ParseExact($p[0], 'yyyy-MM-dd', $script:Inv), $p[1])
        foreach ($m in $metrics) { $vals += , $(if ($byDate[$k].ContainsKey($m)) { $byDate[$k][$m] } else { $null }) }
        Put-Row $vals
    }
    Fmt-Col 1 $r1 ($script:row - 1) 'yyyy-mm-dd'
    for ($j = 0; $j -lt $metrics.Count; $j++) {
        $f = if ($metrics[$j] -match 'share|AAR$|rate|efficiency') { '0%' } elseif ($metrics[$j] -match 'USD|PTD|estimate') { $usd } else { '0.0' }
        Fmt-Col ($j + 3) $r1 ($script:row - 1) $f
    }
    $ws.Columns.Item(1).ColumnWidth = 44; $ws.Range('B1:Z1').EntireColumn.ColumnWidth = 14; $ws.Columns.Item(3).ColumnWidth = 18
    # alert-level AAR also on Latency Dashboard row 40 (the formula block above it counts the current alert of each issue)
    $ld = $wb.Worksheets.Item('Latency Dashboard')
    Put-Block $ld 40 2 @(, @($(if ($null -ne $aar) { [double]$aar } else { 'n/a' }), "$($acted.Count) of $($mature.Count) mature Tier 1-2 alerts acted on within $aarDays business days; zone: $zone"))
    $xl.CalculateFull()
    $wb.Save()
    Write-Host "KPI sheet written ($($script:row) rows); VA_KPI_History: $($byDate.Count) snapshot(s). Saved." -ForegroundColor Green
} finally { Close-Excel $xl $wb }
