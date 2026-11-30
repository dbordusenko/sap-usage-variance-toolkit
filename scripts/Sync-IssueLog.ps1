<#
.SYNOPSIS
  Issue / alert lifecycle log for 'UV Comments' (decision latency). Compares the saved workbook with the last known state
  in the data workbook and appends events; keeps one record per alert in VA_Alerts; applies the alert frequency cap; prints
  latency metrics incl. AAR and Kaplan-Meier.

.DESCRIPTION
  Run after Update-UVComments.ps1 (workbook saved). Default = DRY RUN.
  Sheets of the data workbook: VA_Issue_State (last seen values per issue), VA_Issue_Events (append-only), VA_Alerts (one row per alert =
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
param([string]$ExcelPath, [string]$DataPath, [datetime]$RunDate = (Get-Date).Date, [switch]$Apply)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
$RunDate = $RunDate.Date
$ExcelPath = Resolve-WorkbookPath $ExcelPath
$DataPath = Resolve-DataPath $DataPath
$aarDays = [int]$Cfg.aar.businessDays
Write-Host "Excel : $ExcelPath`nData  : $DataPath"
Write-Host ("Run   : {0:yyyy-MM-dd}  Mode: {1}" -f $RunDate, $(if ($Apply) { 'APPLY' } else { 'DRY RUN (add -Apply to write)' })) -ForegroundColor Cyan

# ---------- read UV Comments (through Excel, read-only) ----------
$v = (Read-Ranges $ExcelPath @{ uv = "'UV Comments'!A1:AW2000" }).uv
if ((Txt $v[1, 17]) -ne 'Issue ID' -or (Txt $v[1, 19]) -ne 'Decision on' -or (Txt $v[1, 33]) -notlike 'Alert generated*') { throw "UV Comments: lifecycle columns not found (Q1 'Issue ID', S1 'Decision on', AG1 'Alert generated')." }
function C([int]$r, [int]$c) { return $v[$r, $c] }
$issues = [ordered]@{}
for ($r = 2; $r -le $v.GetLength(0); $r++) {
    $mat = Txt (C $r 1); if ($mat -eq '') { continue }
    $per = ConvertFrom-Cell (C $r 3) 'T'; $key = "$mat|$per"
    $id = if ((Txt (C $r 17)) -ne '') { Txt (C $r 17) } else { "UV-$per-$mat" }
    $tierTxt = Txt (C $r 31); $an = Txt (C $r 49)
    $issues[$key] = [pscustomobject]@{
        Key = $key; Material = $mat; Period = $per; IssueID = $id
        Status = Txt (C $r 4); FirstDetected = To-Date (C $r 7); ReviewedOn = To-Date (C $r 8); ResolvedOn = To-Date (C $r 9)
        Owner = Txt (C $r 18); DecisionOn = To-Date (C $r 19); Decision = Txt (C $r 20); DueDate = To-Date (C $r 21); RootCause = Txt (C $r 22); ReopenedOn = To-Date (C $r 27)
        Tier = $(if ($tierTxt -match '^\d') { [int](Num $tierTxt) } else { 0 }); TierBasis = Txt (C $r 32); AlertGenerated = To-Date (C $r 33); RoutedTo = Txt (C $r 34); RoutedOn = To-Date (C $r 35)
        InterventionOn = To-Date (C $r 36); Intervention = Txt (C $r 37); ReviewResult = Txt (C $r 38); Reviewer = Txt (C $r 39); ReviewDate = To-Date (C $r 40)
        Playbook = Txt (C $r 41); PlaybookInvoked = Txt (C $r 42); SourceAsOf = To-Date (C $r 43); AlertNo = $(if ($an -ne '') { [int](Num $an) } else { 1 }); Exposure = $null }
}
Write-Host "UV Comments: $($issues.Count) issues"

# ---------- data store ----------
$store = Open-Store $DataPath
$hist = $store.Tables['VA_Hist_Usage']
$expoNote = 'no snapshot'
foreach ($pp in @($issues.Values | ForEach-Object { $_.Period } | Sort-Object -Unique)) {
    if ($pp -notmatch '^\d{7}$') { continue }
    $yy = Get-Yypp $pp
    $sd = $null; foreach ($h in $hist) { if ($h.YYPP -eq $yy -and $h.SnapshotDate.Date -le $RunDate -and ($null -eq $sd -or $h.SnapshotDate.Date -gt $sd)) { $sd = $h.SnapshotDate.Date } }
    if ($null -eq $sd) { continue }
    $expoNote = "VA_Hist_Usage snapshot $(DStr $sd)"
    $sum = @{}; foreach ($h in $hist) { if ($h.YYPP -eq $yy -and $h.SnapshotDate.Date -eq $sd) { $sum[$h.Material] = (Num $sum[$h.Material]) + (Num $h.UsageUSD) } }
    foreach ($m in $sum.Keys) { $k = "$m|$pp"; if ($issues.Contains($k)) { $issues[$k].Exposure = [math]::Round($sum[$m], 2) } }
}
foreach ($i in $issues.Values) { if ($null -eq $i.Exposure) { $i.Exposure = 0.0 } }
Write-Host "Exposure: $expoNote"
function DbDate($x) { if ($null -eq $x) { return $null }; return ([datetime]$x).Date }
$prev = @{}
foreach ($s in $store.Tables['VA_Issue_State']) {
    $prev[(Txt $s.IssueKey)] = [pscustomobject]@{ Status = Txt $s.Status; ReviewedOn = DbDate $s.ReviewedOn; DecisionOn = DbDate $s.DecisionOn; Decision = Txt $s.Decision
        DueDate = DbDate $s.DueDate; ResolvedOn = DbDate $s.ResolvedOn; FirstDetected = DbDate $s.FirstDetected; Owner = Txt $s.Owner; RootCause = Txt $s.RootCause
        IssueID = Txt $s.IssueID; Material = Txt $s.Material; Period = Txt $s.Period; Tier = $(if ($null -eq $s.Tier) { 0 } else { [int]$s.Tier })
        InterventionOn = DbDate $s.InterventionOn; ReviewResult = Txt $s.ReviewResult; PlaybookInvoked = Txt $s.PlaybookInvoked; RoutedOn = DbDate $s.RoutedOn }
}
$firstRun = ($prev.Count -eq 0)
$alerts = @{}; foreach ($a in $store.Tables['VA_Alerts']) { $alerts[(Txt $a.AlertID)] = $a }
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
foreach ($a in $alerts.Values) { if ((Num $a.Tier) -eq 2 -and $null -ne $a.AlertGenerated) { $d = ([datetime]$a.AlertGenerated).Date; if ($d -gt $RunDate.AddDays(-30) -and $d -le $RunDate) { $m = Txt $a.Material; $t2[$m] = 1 + [int]$t2[$m] } } }
foreach ($r in $alertRows) { if (-not $alerts.ContainsKey($r.AlertID) -and $r.I.Tier -eq 2 -and $r.I.AlertGenerated -gt $RunDate.AddDays(-30)) { $t2[$r.I.Material] = 1 + [int]$t2[$r.I.Material] } }
$recentWiden = @{}; foreach ($w in $store.Tables['VA_Threshold_Log']) { if ($w.RunDate -gt $RunDate.AddDays(-30)) { $recentWiden[(Txt $w.Material)] = 1 } }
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
foreach ($a in $alerts.Values) { if ($runIds -notcontains (Txt $a.AlertID) -and $null -ne $a.AlertGenerated) { $allAlerts += [pscustomobject]@{ Tier = (Num $a.Tier); AG = ([datetime]$a.AlertGenerated).Date; IO = $(if ($null -eq $a.InterventionOn) { $null } else { ([datetime]$a.InterventionOn).Date }) } } }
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

if (-not $Apply) { Write-Host "`nDry run - nothing written." -ForegroundColor Yellow; return }

# ---------- write (one atomic save of the data workbook) ----------
$now = Get-Date
$evRows = New-Object System.Collections.Generic.List[object]
foreach ($e in $store.Tables['VA_Issue_Events']) { if (-not ($e.EventType -eq 'seen' -and $e.RunDate.Date -eq $RunDate)) { $evRows.Add($e) } }   # 'seen' of this run date is replaced
$nextId = 1; foreach ($e in $store.Tables['VA_Issue_Events']) { if ($e.EventID -ge $nextId) { $nextId = $e.EventID + 1 } }
function Put-Ev($e, [string]$source) {
    $evRows.Add((New-StoreRow 'VA_Issue_Events' @{ EventID = $script:nextId; LoggedAt = $now; RunDate = $RunDate; EventDate = $e.EventDate; IssueID = $e.IssueID; IssueKey = $e.Key; Material = $e.Material; Period = $e.Period
        EventType = $e.Type; Field = $e.Field; OldValue = (Cut $e.Old 255); NewValue = (Cut $e.New 255); ExposureUSD = $(if ($null -eq $e.USD) { $null } else { [double]$e.USD }); Actor = $e.Actor; Source = $source }))
    $script:nextId++
}
foreach ($e in $events) { Put-Ev $e $src }
foreach ($i in $seen) { Put-Ev ([pscustomobject]@{ EventDate = $RunDate; IssueID = $i.IssueID; Key = $i.Key; Material = $i.Material; Period = $i.Period; Type = 'seen'; Field = 'Exposure'; Old = ''; New = ([double]$i.Exposure).ToString('0.00', $script:Inv); USD = $i.Exposure; Actor = 'agent' }) $src }
Set-Table $store 'VA_Issue_Events' $evRows
$stRows = foreach ($i in $issues.Values) {
    New-StoreRow 'VA_Issue_State' @{ IssueKey = $i.Key; IssueID = $i.IssueID; Material = $i.Material; Period = $i.Period; Status = $i.Status; FirstDetected = $i.FirstDetected; ReviewedOn = $i.ReviewedOn; DecisionOn = $i.DecisionOn
        Decision = (Cut $i.Decision 255); DueDate = $i.DueDate; ResolvedOn = $i.ResolvedOn; ReopenedOn = $i.ReopenedOn; Owner = $i.Owner; RootCause = (Cut $i.RootCause 255); ExposureUSD = [double]$i.Exposure
        Tier = $i.Tier; TierBasis = $i.TierBasis; AlertGenerated = $i.AlertGenerated; RoutedTo = $i.RoutedTo; RoutedOn = $i.RoutedOn; InterventionOn = $i.InterventionOn; Intervention = (Cut $i.Intervention 255)
        ReviewResult = $i.ReviewResult; Reviewer = $i.Reviewer; ReviewDate = $i.ReviewDate; Playbook = $i.Playbook; PlaybookInvoked = $i.PlaybookInvoked; LastRun = $RunDate }
}
Set-Table $store 'VA_Issue_State' $stRows
foreach ($r in $alertRows) {
    $i = $r.I
    if (-not $alerts.ContainsKey($r.AlertID)) {
        $a = New-StoreRow 'VA_Alerts' @{ AlertID = $r.AlertID; IssueID = $i.IssueID; IssueKey = $i.Key; Material = $i.Material; Period = $i.Period; AlertNo = $i.AlertNo; Tier = $i.Tier; TierBasis = $i.TierBasis
            ExposureAtAlert = [double]$i.Exposure; SourceAsOf = $i.SourceAsOf; AlertGenerated = $i.AlertGenerated; RoutedTo = $i.RoutedTo; RoutedOn = $i.RoutedOn; Playbook = $i.Playbook }
        $store.Tables['VA_Alerts'].Add($a); $alerts[$r.AlertID] = $a
    }
    $a = $alerts[$r.AlertID]
    $a.PlaybookInvoked = $i.PlaybookInvoked; $a.ReviewedOn = $(if ($i.ReviewedOn -and $i.ReviewedOn -ge $i.AlertGenerated) { $i.ReviewedOn } else { $null })
    $a.InterventionOn = $r.InterventionOn; $a.Intervention = $(if ($r.InterventionOn) { Cut $i.Intervention 255 } else { $null }); $a.ReviewResult = $i.ReviewResult; $a.Reviewer = $i.Reviewer
    $a.ReviewDate = $i.ReviewDate; $a.ClosedOn = $r.Closed; $a.LastTier = $i.Tier; $a.LastExposure = [double]$i.Exposure; $a.LastRun = $RunDate
}
$store.Dirty['VA_Alerts'] = $true
if ($widenRows.Count) {
    $nl = 1; foreach ($w in $store.Tables['VA_Threshold_Log']) { if ($w.LogID -ge $nl) { $nl = $w.LogID + 1 } }
    foreach ($w in $widenRows) { Add-Rows $store 'VA_Threshold_Log' (New-StoreRow 'VA_Threshold_Log' @{ LogID = $nl; RunDate = $RunDate; Material = $w.Material; Tier2Alerts30d = $w.N; WidenSigma = $w.Sigma; WidenPct = $w.Pct; LogNote = 'frequency cap exceeded - manual review of thresholds' }); $nl++ }
}
Save-Store $store
Write-Host ("Written: {0} events + {1} seen; VA_Issue_Events now {2} rows; VA_Alerts {3}; VA_Issue_State {4} issues." -f $events.Count, $seen.Count, $evRows.Count, $store.Tables['VA_Alerts'].Count, $issues.Count) -ForegroundColor Green