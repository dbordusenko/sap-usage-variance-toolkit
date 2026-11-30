<#
.SYNOPSIS
  Issue / alert lifecycle log for 'UV Comments' (decision latency). Compares the saved workbook with the last known state
  in Access and appends events; keeps one record per alert in VA_Alerts; applies the alert frequency cap; prints
  latency metrics incl. AAR and Kaplan-Meier.

.DESCRIPTION
  Run after Update-UVComments.ps1 (workbook saved). Default = DRY RUN.
  Tables: VA_Issue_State (last seen values per issue), VA_Issue_Events (append-only), VA_Alerts (one row per alert =
  issue + alert number; Td = AlertGenerated, Tr = InterventionOn when on/after Td), VA_Threshold_Log (frequency cap).
  Events: detected, alert_generated, routed, acknowledged, decided, decision_text, due_set, owner_changed, root_cause,
  status, resolved, reopened, removed, tier_changed, intervention, review, playbook_invoked, threshold_widened, seen.
  EventDate = the user-entered date where there is one (Reviewed on, Decision on, Intervention on, Review date,
  Resolved on), otherwise the run date. A rerun on the same day writes no duplicate events ('seen' is replaced).

  Frequency cap: more than tiers.capTier2Per30d Tier 2 alerts of one material with AlertGenerated in the 30 days up to
  the run date -> thresholds of that material widened (capWidenSigma, or capWidenColdStartPct for provisional
  thresholds) in VA_Threshold_Log (at most once per material per 30 days); applied by Update-UVComments from the next run.

.EXAMPLE
  .\scripts\Sync-IssueLog.ps1 -RunDate 2026-12-31            # dry run
  .\scripts\Sync-IssueLog.ps1 -RunDate 2026-12-31 -Apply
#>
[CmdletBinding()]
param([string]$ExcelPath, [string]$AccessPath, [datetime]$RunDate = (Get-Date).Date, [switch]$Apply)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
$RunDate = $RunDate.Date
$ExcelPath = Resolve-WorkbookPath $ExcelPath
$AccessPath = Resolve-DatabasePath $AccessPath
$aarDays = [int]$Cfg.aar.businessDays
Write-Host "Excel : $ExcelPath`nAccess: $AccessPath"
Write-Host ("Run   : {0:yyyy-MM-dd}  Mode: {1}" -f $RunDate, $(if ($Apply) { 'APPLY' } else { 'DRY RUN (add -Apply to write)' })) -ForegroundColor Cyan

# ---------- read UV Comments ----------
$xc = Open-ExcelData $ExcelPath
$dt = Query $xc "SELECT * FROM [UV Comments`$A1:AW2000]"
$xc.Close()
if ((Txt $dt.Rows[0][16]) -ne 'Issue ID' -or (Txt $dt.Rows[0][18]) -ne 'Decision on' -or (Txt $dt.Rows[0][32]) -notlike 'Alert generated*') { throw "UV Comments: lifecycle columns not found (Q1 'Issue ID', S1 'Decision on', AG1 'Alert generated')." }
$issues = [ordered]@{}
for ($r = 1; $r -lt $dt.Rows.Count; $r++) {
    $row = $dt.Rows[$r]; $mat = Txt $row[0]; if ($mat -eq '') { continue }
    $per = Txt $row[2]; $key = "$mat|$per"
    $id = if ((Txt $row[16]) -ne '') { Txt $row[16] } else { "UV-$per-$mat" }
    $tierTxt = Txt $row[30]; $an = Txt $row[48]
    $issues[$key] = [pscustomobject]@{
        Key = $key; Material = $mat; Period = $per; IssueID = $id
        Status = Txt $row[3]; FirstDetected = To-Date $row[6]; ReviewedOn = To-Date $row[7]; ResolvedOn = To-Date $row[8]
        Owner = Txt $row[17]; DecisionOn = To-Date $row[18]; Decision = Txt $row[19]; DueDate = To-Date $row[20]; RootCause = Txt $row[21]; ReopenedOn = To-Date $row[26]
        Tier = $(if ($tierTxt -match '^\d') { [int](Num $tierTxt) } else { 0 }); TierBasis = Txt $row[31]; AlertGenerated = To-Date $row[32]; RoutedTo = Txt $row[33]; RoutedOn = To-Date $row[34]
        InterventionOn = To-Date $row[35]; Intervention = Txt $row[36]; ReviewResult = Txt $row[37]; Reviewer = Txt $row[38]; ReviewDate = To-Date $row[39]
        Playbook = Txt $row[40]; PlaybookInvoked = Txt $row[41]; SourceAsOf = To-Date $row[42]; AlertNo = $(if ($an -ne '') { [int](Num $an) } else { 1 }); Exposure = $null }
}
Write-Host "UV Comments: $($issues.Count) issues"

# ---------- Access ----------
$ac = Open-Access $AccessPath
Ensure-Tables $ac @('VA_Issue_State', 'VA_Issue_Events', 'VA_Alerts', 'VA_Threshold_Log')
$expoNote = 'no VA_Hist_Usage'
if (Has-Table $ac 'VA_Hist_Usage') {
    foreach ($p in @($issues.Values | ForEach-Object { $_.Period } | Sort-Object -Unique)) {
        if ($p -notmatch '^\d{7}$') { continue }
        $yy = Get-Yypp $p
        $snap = Query $ac "SELECT MAX(SnapshotDate) FROM VA_Hist_Usage WHERE YYPP='$yy' AND SnapshotDate <= $(AccDate $RunDate)"
        if ($snap.Rows[0][0] -is [DBNull]) { continue }
        $sd = [datetime]$snap.Rows[0][0]; $expoNote = "VA_Hist_Usage snapshot $(DStr $sd)"
        foreach ($e in (Query $ac "SELECT Material, SUM(UsageUSD) AS U FROM VA_Hist_Usage WHERE YYPP='$yy' AND SnapshotDate=$(AccDate $sd) GROUP BY Material").Rows) {
            $k = "$(Txt $e.Material)|$p"; if ($issues.Contains($k)) { $issues[$k].Exposure = [math]::Round([double]$e.U, 2) }
        }
    }
}
foreach ($i in $issues.Values) { if ($null -eq $i.Exposure) { $i.Exposure = 0.0 } }
Write-Host "Exposure: $expoNote"
function DbDate($v) { if ($v -is [DBNull] -or $null -eq $v) { return $null }; return ([datetime]$v).Date }
$prev = @{}
foreach ($s in (Query $ac 'SELECT * FROM VA_Issue_State').Rows) {
    $prev[(Txt $s.IssueKey)] = [pscustomobject]@{ Status = Txt $s.Status; ReviewedOn = DbDate $s.ReviewedOn; DecisionOn = DbDate $s.DecisionOn; Decision = Txt $s.Decision
        DueDate = DbDate $s.DueDate; ResolvedOn = DbDate $s.ResolvedOn; FirstDetected = DbDate $s.FirstDetected; Owner = Txt $s.Owner; RootCause = Txt $s.RootCause
        IssueID = Txt $s.IssueID; Material = Txt $s.Material; Period = Txt $s.Period; Tier = $(if ($s.Tier -is [DBNull]) { 0 } else { [int]$s.Tier })
        InterventionOn = DbDate $s.InterventionOn; ReviewResult = Txt $s.ReviewResult; PlaybookInvoked = Txt $s.PlaybookInvoked; RoutedOn = DbDate $s.RoutedOn }
}
$firstRun = ($prev.Count -eq 0)
$alerts = @{}; foreach ($a in (Query $ac 'SELECT * FROM VA_Alerts').Rows) { $alerts[(Txt $a.AlertID)] = $a }

# ---------- events ----------
$events = New-Object System.Collections.Generic.List[object]
function Ev($i, [string]$type, [string]$field, [string]$old, [string]$new, $date, [string]$actor) {
    $events.Add([pscustomobject]@{ EventDate = $(if ($date) { $date } else { $RunDate }); IssueID = $i.IssueID; Key = $i.Key; Material = $i.Material; Period = $i.Period
        Type = $type; Field = $field; Old = $old; New = $new; USD = $i.Exposure; Actor = $actor }) }
$src = if ($firstRun) { 'baseline' } else { 'run' }
$noDate = 0
foreach ($i in $issues.Values) {
    $p = if ($prev.ContainsKey($i.Key)) { $prev[$i.Key] } else { $null }
    if ($null -eq $i.FirstDetected -and $p -and $p.FirstDetected) { $i.FirstDetected = $p.FirstDetected }   # First detected never changes
    if ($null -eq $i.FirstDetected) { $noDate++ }
    $isNew = -not $p
    if ($isNew) {
        Ev $i 'detected' 'First detected' '' (DStr $i.FirstDetected) $i.FirstDetected 'agent'
        $p = [pscustomobject]@{ Status = ''; ReviewedOn = $null; DecisionOn = $null; Decision = ''; DueDate = $null; ResolvedOn = $null; Owner = ''; RootCause = ''; Tier = 0; InterventionOn = $null; ReviewResult = ''; PlaybookInvoked = ''; RoutedOn = $null }
    }
    if ($i.Status -ne $p.Status) {
        $actor = if ($i.Status -eq 'Reviewed') { 'user' } else { 'agent' }
        if ($p.Status -eq 'Closed' -and $i.Status -ne 'Closed') { Ev $i 'reopened' 'Status' 'Closed' $i.Status $i.ReopenedOn 'agent' }
        elseif (-not ($isNew -and $i.Status -eq 'Auto')) { Ev $i 'status' 'Status' $p.Status $i.Status $(if ($i.Status -eq 'Closed') { $i.ResolvedOn } else { $null }) $actor }
    }
    if ((DStr $i.ReviewedOn) -ne (DStr $p.ReviewedOn)) { Ev $i 'acknowledged' 'Reviewed on' (DStr $p.ReviewedOn) (DStr $i.ReviewedOn) $i.ReviewedOn 'user' }
    if ((DStr $i.DecisionOn) -ne (DStr $p.DecisionOn)) { Ev $i 'decided' 'Decision on' (DStr $p.DecisionOn) (DStr $i.DecisionOn) $i.DecisionOn 'user' }
    if ($i.Decision -ne $p.Decision) { Ev $i 'decision_text' 'Decision' $p.Decision $i.Decision $i.DecisionOn 'user' }
    if ((DStr $i.DueDate) -ne (DStr $p.DueDate)) { Ev $i 'due_set' 'Due date' (DStr $p.DueDate) (DStr $i.DueDate) $null 'user' }
    if ((DStr $i.ResolvedOn) -ne (DStr $p.ResolvedOn) -and $i.ResolvedOn) { Ev $i 'resolved' 'Resolved on' (DStr $p.ResolvedOn) (DStr $i.ResolvedOn) $i.ResolvedOn 'agent' }
    if ($i.Owner -ne $p.Owner) { Ev $i 'owner_changed' 'Owner group' $p.Owner $i.Owner $null $(if ($isNew) { 'agent' } else { 'user' }) }
    if ($i.RootCause -ne $p.RootCause) { Ev $i 'root_cause' 'Root cause' $p.RootCause $i.RootCause $null 'user' }
    if ($i.Tier -ne $p.Tier -and -not $isNew) { Ev $i 'tier_changed' 'Tier' ([string]$p.Tier) ([string]$i.Tier) $null 'agent' }
    if ((DStr $i.InterventionOn) -ne (DStr $p.InterventionOn) -and $i.InterventionOn) { Ev $i 'intervention' 'Intervention on' (DStr $p.InterventionOn) (DStr $i.InterventionOn) $i.InterventionOn 'user' }
    if ($i.ReviewResult -ne $p.ReviewResult -and $i.ReviewResult) { Ev $i 'review' 'Review result' $p.ReviewResult $i.ReviewResult $i.ReviewDate 'user' }
    if ($i.PlaybookInvoked -eq 'Y' -and $p.PlaybookInvoked -ne 'Y') { Ev $i 'playbook_invoked' 'Playbook invoked' $p.PlaybookInvoked 'Y' $i.InterventionOn 'user' }
    # alert records
    if ($i.AlertGenerated) {
        $aid = "$($i.IssueID)-A$($i.AlertNo)"
        if (-not $alerts.ContainsKey($aid)) {
            Ev $i 'alert_generated' 'Alert' '' $aid $i.AlertGenerated 'agent'
            if ($i.RoutedTo) { Ev $i 'routed' 'Routed to' '' $i.RoutedTo $i.RoutedOn 'agent' }
        }
    }
}
foreach ($k in $prev.Keys) { if (-not $issues.Contains($k)) { $p = $prev[$k]; Ev ([pscustomobject]@{ IssueID = $p.IssueID; Key = $k; Material = $p.Material; Period = $p.Period; Exposure = $null }) 'removed' 'row' 'present' '' $null 'user' } }
$seen = @($issues.Values | Where-Object { $_.Status -ne 'Closed' -and -not $_.ResolvedOn })

# ---------- alert rows (upsert) ----------
$alertRows = @()
foreach ($i in $issues.Values) {
    if (-not $i.AlertGenerated) { continue }
    $aid = "$($i.IssueID)-A$($i.AlertNo)"
    $io = if ($i.InterventionOn -and $i.InterventionOn -ge $i.AlertGenerated) { $i.InterventionOn } else { $null }
    $alertRows += [pscustomobject]@{ AlertID = $aid; I = $i; InterventionOn = $io; Closed = $(if ($i.ResolvedOn -and $i.ResolvedOn -ge $i.AlertGenerated) { $i.ResolvedOn } else { $null }) }
}
# frequency cap (rolling 30 days, per material, Tier 2 alerts incl. older alerts already in VA_Alerts)
$cap = [int]$Cfg.tiers.capTier2Per30d; $widenRows = @()
$t2 = @{}
foreach ($a in $alerts.Values) { if ((Num $a.Tier) -eq 2 -and -not ($a.AlertGenerated -is [DBNull])) { $d = ([datetime]$a.AlertGenerated).Date; if ($d -gt $RunDate.AddDays(-30) -and $d -le $RunDate) { $m = Txt $a.Material; $t2[$m] = 1 + [int]$t2[$m] } } }
foreach ($r in $alertRows) { if (-not $alerts.ContainsKey($r.AlertID) -and $r.I.Tier -eq 2 -and $r.I.AlertGenerated -gt $RunDate.AddDays(-30)) { $t2[$r.I.Material] = 1 + [int]$t2[$r.I.Material] } }
$recentWiden = @{}; foreach ($w in (Query $ac "SELECT Material FROM VA_Threshold_Log WHERE RunDate > $(AccDate $RunDate.AddDays(-30))").Rows) { $recentWiden[(Txt $w.Material)] = 1 }
foreach ($m in $t2.Keys) {
    if ($t2[$m] -gt $cap -and -not $recentWiden.ContainsKey($m)) {
        $basis = ($issues.Values | Where-Object { $_.Material -eq $m } | Select-Object -Last 1).TierBasis
        $widenRows += [pscustomobject]@{ Material = $m; N = $t2[$m]; Sigma = $(if ($basis -eq 'sigma') { [double]$Cfg.tiers.capWidenSigma } else { 0.0 }); Pct = $(if ($basis -ne 'sigma') { [double]$Cfg.tiers.capWidenColdStartPct } else { 0.0 }) }
        Ev ([pscustomobject]@{ IssueID = ''; Key = ''; Material = $m; Period = ''; Exposure = $null }) 'threshold_widened' 'Thresholds' '' "Tier 2 alerts in 30 d: $($t2[$m]) > $cap - manual review" $null 'agent'
    }
}

Write-Host "`nEvents to write ($src): $($events.Count) + $($seen.Count) 'seen' exposure records; alerts: $($alertRows.Count) (new $(@($alertRows | Where-Object { -not $alerts.ContainsKey($_.AlertID) }).Count)); thresholds widened: $($widenRows.Count)"
$events | Sort-Object Key, EventDate | Format-Table @{n = 'Date'; e = { DStr $_.EventDate } }, IssueID, Type, Old, New, @{n = 'USD'; e = { '{0:N0}' -f $_.USD } }, Actor -AutoSize | Out-String -Width 220 | Write-Host

# ---------- metrics ----------
function Fmt($v) { if ($null -eq $v) { return 'n/a' }; return ('{0:N1}' -f $v) }
$all = @($issues.Values)
$open = @($all | Where-Object { $null -eq $_.ResolvedOn })
$ack = @($all | Where-Object { $_.ReviewedOn -and $_.FirstDetected } | ForEach-Object { ($_.ReviewedOn - $_.FirstDetected).TotalDays })
$dec = @($all | Where-Object { $_.DecisionOn -and $_.FirstDetected } | ForEach-Object { ($_.DecisionOn - $_.FirstDetected).TotalDays })
$openUsd = ($open | ForEach-Object { [math]::Abs($_.Exposure) } | Measure-Object -Sum).Sum
if ($noDate) { Write-Host "Warning: $noDate issue(s) without First detected." -ForegroundColor Yellow }
$openD = @($open | Where-Object { $_.FirstDetected })
$openUsdD = ($openD | ForEach-Object { [math]::Abs($_.Exposure) } | Measure-Object -Sum).Sum
$wAge = if ($openUsdD -gt 0) { (($openD | ForEach-Object { [math]::Abs($_.Exposure) * ($RunDate - $_.FirstDetected).TotalDays }) | Measure-Object -Sum).Sum / $openUsdD } else { $null }
function KM($obs) {
    $S = 1.0; $med = $null; $lines = @()
    foreach ($t in @($obs | Where-Object E | ForEach-Object T | Sort-Object -Unique)) {
        $atRisk = @($obs | Where-Object { $_.T -ge $t }).Count; $d = @($obs | Where-Object { $_.E -and $_.T -eq $t }).Count
        $S = $S * (1 - $d / $atRisk); $lines += ('t={0} d: S={1:P0} (at risk {2}, events {3})' -f $t, $S, $atRisk, $d)
        if ($null -eq $med -and $S -le 0.5) { $med = $t }
    }
    return @($med, $lines)
}
$obsClose = @($all | Where-Object { $_.FirstDetected } | ForEach-Object { [pscustomobject]@{ T = $(if ($_.ResolvedOn) { ($_.ResolvedOn - $_.FirstDetected).TotalDays } else { ($RunDate - $_.FirstDetected).TotalDays }); E = [bool]$_.ResolvedOn } })
# all alerts = alerts already stored in VA_Alerts (e.g. the first alert of a reopened issue) + the alerts of this run
# (same population as Update-KPI.ps1)
$allAlerts = @($alertRows | ForEach-Object { [pscustomobject]@{ Tier = $_.I.Tier; AG = $_.I.AlertGenerated; IO = $_.InterventionOn } })
$runIds = @($alertRows | ForEach-Object { $_.AlertID })
foreach ($a in $alerts.Values) { if ($runIds -notcontains (Txt $a.AlertID) -and -not ($a.AlertGenerated -is [DBNull])) { $allAlerts += [pscustomobject]@{ Tier = (Num $a.Tier); AG = ([datetime]$a.AlertGenerated).Date; IO = $(if ($a.InterventionOn -is [DBNull]) { $null } else { ([datetime]$a.InterventionOn).Date }) } } }
$allAlerts = @($allAlerts | Where-Object { $_.AG -le $RunDate })
$obsAct = @($allAlerts | Where-Object { $_.Tier -in 1, 2 } | ForEach-Object { [pscustomobject]@{ T = $(if ($_.IO) { ($_.IO - $_.AG).TotalDays } else { ($RunDate - $_.AG).TotalDays }); E = [bool]$_.IO } })
$kmC = KM $obsClose; $kmA = KM $obsAct
$mature = @($allAlerts | Where-Object { $_.Tier -in 1, 2 -and (Busdays $_.AG $RunDate) -ge $aarDays })
$acted = @($mature | Where-Object { $_.IO -and $_.IO -ge $_.AG -and (Busdays $_.AG $_.IO) -le $aarDays })
$aar = if ($mature.Count) { $acted.Count / $mature.Count } else { $null }
Write-Host "Lifecycle metrics (as of $(DStr $RunDate)):" -ForegroundColor Green
Write-Host ("  Issues {0}, open {1}, open exposure {2:N0} USD, USD-weighted age of open issues {3} d" -f $all.Count, $open.Count, $openUsd, (Fmt $wAge))
Write-Host ("  Acknowledged {0} of {1}: median ack latency {2} d; decided {3} of {1}: median decision latency {4} d" -f $ack.Count, $all.Count, (Fmt (Median $ack)), $dec.Count, (Fmt (Median $dec)))
Write-Host ("  AAR {0} ({1} of {2} mature Tier 1-2 alerts acted on within {3} business days; {4} immature)" -f $(if ($null -ne $aar) { $aar.ToString('P0') } else { 'n/a' }), $acted.Count, $mature.Count, $aarDays, (@($allAlerts | Where-Object { $_.Tier -in 1, 2 }).Count - $mature.Count))
Write-Host ("  Kaplan-Meier time to close: median {0}; time to intervention: median {1}" -f $(if ($null -ne $kmC[0]) { "$($kmC[0]) d" } else { 'not reached' }), $(if ($null -ne $kmA[0]) { "$($kmA[0]) d" } else { 'not reached' }))
foreach ($l in $kmA[1]) { Write-Host "    intervention $l" }

if (-not $Apply) { $ac.Close(); Write-Host "`nDry run - nothing written." -ForegroundColor Yellow; return }

# ---------- write ----------
$now = Get-Date
$tx = $ac.BeginTransaction()
try {
    $ins = New-Cmd $ac 'INSERT INTO VA_Issue_Events (LoggedAt, RunDate, EventDate, IssueID, IssueKey, Material, Period, EventType, Field, OldValue, NewValue, ExposureUSD, Actor, Source) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)' @($TD, $TD, $TD, $TW, $TW, $TW, $TW, $TW, $TW, $TW, $TW, $TF, $TW, $TW) $tx
    function Put-Ev($e, [string]$source) { [void](Invoke-Cmd $ins @($now, $RunDate, $e.EventDate, (Cut $e.IssueID 40), (Cut $e.Key 40), (Cut $e.Material 20), (Cut $e.Period 10), $e.Type, $e.Field, (Cut $e.Old 255), (Cut $e.New 255), $(if ($null -eq $e.USD) { $null } else { [double]$e.USD }), $e.Actor, $source)) }
    foreach ($e in $events) { Put-Ev $e $src }
    $del = New-Cmd $ac "DELETE FROM VA_Issue_Events WHERE EventType = 'seen' AND RunDate = ?" @($TD) $tx; [void](Invoke-Cmd $del @($RunDate))
    foreach ($i in $seen) { Put-Ev ([pscustomobject]@{ EventDate = $RunDate; IssueID = $i.IssueID; Key = $i.Key; Material = $i.Material; Period = $i.Period; Type = 'seen'; Field = 'Exposure'; Old = ''; New = ([double]$i.Exposure).ToString('0.00', $script:Inv); USD = $i.Exposure; Actor = 'agent' }) $src }

    [void](Exec $ac 'DELETE FROM VA_Issue_State' $tx)
    $st = New-Cmd $ac 'INSERT INTO VA_Issue_State (IssueKey, IssueID, Material, Period, Status, FirstDetected, ReviewedOn, DecisionOn, Decision, DueDate, ResolvedOn, ReopenedOn, Owner, RootCause, ExposureUSD, Tier, TierBasis, AlertGenerated, RoutedTo, RoutedOn, InterventionOn, Intervention, ReviewResult, Reviewer, ReviewDate, Playbook, PlaybookInvoked, LastRun) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)' @($TW, $TW, $TW, $TW, $TW, $TD, $TD, $TD, $TW, $TD, $TD, $TD, $TW, $TW, $TF, $TS, $TW, $TD, $TW, $TD, $TD, $TW, $TW, $TW, $TD, $TW, $TW, $TD) $tx
    foreach ($i in $issues.Values) {
        [void](Invoke-Cmd $st @((Cut $i.Key 40), (Cut $i.IssueID 40), $i.Material, $i.Period, $i.Status, $i.FirstDetected, $i.ReviewedOn, $i.DecisionOn, (Cut $i.Decision 255), $i.DueDate, $i.ResolvedOn, $i.ReopenedOn, $i.Owner, (Cut $i.RootCause 255), [double]$i.Exposure,
            $i.Tier, $i.TierBasis, $i.AlertGenerated, $i.RoutedTo, $i.RoutedOn, $i.InterventionOn, (Cut $i.Intervention 255), $i.ReviewResult, (Cut $i.Reviewer 60), $i.ReviewDate, $i.Playbook, $i.PlaybookInvoked, $RunDate))
    }
    $insA = New-Cmd $ac 'INSERT INTO VA_Alerts (AlertID, IssueID, IssueKey, Material, Period, AlertNo, Tier, TierBasis, ExposureAtAlert, SourceAsOf, AlertGenerated, RoutedTo, RoutedOn, Playbook, LastRun) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)' @($TW, $TW, $TW, $TW, $TW, $TS, $TS, $TW, $TF, $TD, $TD, $TW, $TD, $TW, $TD) $tx
    $updA = New-Cmd $ac 'UPDATE VA_Alerts SET PlaybookInvoked = ?, ReviewedOn = ?, InterventionOn = ?, Intervention = ?, ReviewResult = ?, Reviewer = ?, ReviewDate = ?, ClosedOn = ?, LastTier = ?, LastExposure = ?, LastRun = ? WHERE AlertID = ?' @($TW, $TD, $TD, $TW, $TW, $TW, $TD, $TD, $TS, $TF, $TD, $TW) $tx
    foreach ($r in $alertRows) {
        $i = $r.I
        if (-not $alerts.ContainsKey($r.AlertID)) { [void](Invoke-Cmd $insA @($r.AlertID, $i.IssueID, $i.Key, $i.Material, $i.Period, $i.AlertNo, $i.Tier, $i.TierBasis, [double]$i.Exposure, $i.SourceAsOf, $i.AlertGenerated, $i.RoutedTo, $i.RoutedOn, $i.Playbook, $RunDate)) }
        $rev = if ($i.ReviewedOn -and $i.ReviewedOn -ge $i.AlertGenerated) { $i.ReviewedOn } else { $null }
        [void](Invoke-Cmd $updA @($i.PlaybookInvoked, $rev, $r.InterventionOn, $(if ($r.InterventionOn) { Cut $i.Intervention 255 } else { $null }), $i.ReviewResult, (Cut $i.Reviewer 60), $i.ReviewDate, $r.Closed, $i.Tier, [double]$i.Exposure, $RunDate, $r.AlertID))
    }
    $insW = New-Cmd $ac 'INSERT INTO VA_Threshold_Log (RunDate, Material, Tier2Alerts30d, WidenSigma, WidenPct, [LogNote]) VALUES (?,?,?,?,?,?)' @($TD, $TW, $TS, $TF, $TF, $TW) $tx
    foreach ($w in $widenRows) { [void](Invoke-Cmd $insW @($RunDate, $w.Material, $w.N, $w.Sigma, $w.Pct, 'frequency cap exceeded - manual review of thresholds')) }
    $tx.Commit()
} catch { $tx.Rollback(); $ac.Close(); throw }
$n = (Query $ac 'SELECT COUNT(*) FROM VA_Issue_Events').Rows[0][0]; $na = (Query $ac 'SELECT COUNT(*) FROM VA_Alerts').Rows[0][0]
$ac.Close()
Write-Host ("Written: {0} events + {1} seen; VA_Issue_Events now {2} rows; VA_Alerts {3}; VA_Issue_State {4} issues." -f $events.Count, $seen.Count, $n, $na, $issues.Count) -ForegroundColor Green
