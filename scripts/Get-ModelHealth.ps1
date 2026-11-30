<#
.SYNOPSIS
  Model health check for the improvement loop (AGENTS.md workflow 4): computes signals from Access, the workbook and
  the latest test result, and proposes config\settings.json changes. Read-only - it never changes settings or data.

.DESCRIPTION
  Signals (green / amber / red):
    aar             AAR of mature Tier 1-2 alerts vs the band (< fatigueBelow / > conservativeAbove -> threshold change)
    false_positive  false-positive rate of reviewed alerts (> 30 % with >= 3 reviewed -> raise Tier 2 threshold)
    run_rate        error of the month-end run-rate estimate of earlier snapshots vs the final value of closed periods
    tiers_basis     alerts still on provisional (cold-start) thresholds although enough history exists
    frequency_cap   thresholds widened by the frequency cap in the last 30 days
    not_issued      the same material 'Not issued' in two or more periods (playbook / posting discipline)
    stale_issues    open issues older than 30 days without a decision (escalation)
    checks          failed checks (other than Not issued) in the last Run Log rows
    capacity        equipment flagged under-loaded in the last two snapshots
    tests           latest logs\test_result.json
  Output: console table + logs\model_health.json (signals with evidence and a proposed change: path, from, to).

.EXAMPLE
  .\scripts\Get-ModelHealth.ps1
  .\scripts\Get-ModelHealth.ps1 -RunDate 2026-12-31 -AccessPath $env:TEMP\x.accdb -WorkbookPath $env:TEMP\x.xlsx
#>
[CmdletBinding()]
param([string]$AccessPath, [string]$WorkbookPath, [datetime]$RunDate)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
$AccessPath = Resolve-DatabasePath $AccessPath
$ac = Open-Access $AccessPath
$signals = New-Object System.Collections.Generic.List[object]
function Sig([string]$id, [string]$status, [string]$evidence, [string]$rec = '', $path = $null, $from = $null, $to = $null) {
    $signals.Add([pscustomobject][ordered]@{ id = $id; status = $status; evidence = $evidence; recommendation = $rec; change = $(if ($path) { [ordered]@{ path = $path; from = $from; to = $to } } else { $null }) })
}
try {
    if (-not $RunDate) { $d = Query $ac 'SELECT MAX(SnapshotDate) AS xD FROM VA_Hist_Usage'; $RunDate = if ($d.Rows[0].xD -is [DBNull]) { (Get-Date).Date } else { ([datetime]$d.Rows[0].xD).Date } }
    $RunDate = $RunDate.Date
    $bd = [int]$Cfg.aar.businessDays
    $al = @(); foreach ($r in (Query $ac "SELECT * FROM VA_Alerts WHERE AlertGenerated <= $(AccDate $RunDate)").Rows) { $al += [pscustomobject]@{ Mat = Txt $r.Material; Tier = Num $r.Tier; Basis = Txt $r.TierBasis; AG = ([datetime]$r.AlertGenerated).Date; IO = $(if ($r.InterventionOn -is [DBNull]) { $null } else { ([datetime]$r.InterventionOn).Date }); RR = Txt $r.ReviewResult } }
    $a12 = @($al | Where-Object { $_.Tier -in 1, 2 })
    $basis = if (@($a12 | Where-Object { $_.Basis -eq 'sigma' }).Count -gt @($a12 | Where-Object { $_.Basis -eq 'provisional' }).Count) { 'sigma' } else { 'provisional' }
    # --- AAR ---
    $mature = @($a12 | Where-Object { (Busdays $_.AG $RunDate) -ge $bd }); $acted = @($mature | Where-Object { $_.IO -and $_.IO -ge $_.AG -and (Busdays $_.AG $_.IO) -le $bd })
    if ($mature.Count -lt 5) { Sig 'aar' 'amber' "only $($mature.Count) mature alert(s) - too few to tune thresholds" 'Collect more weeks before changing thresholds.' }
    else {
        $aar = $acted.Count / $mature.Count; $ev = "AAR {0:P0} ({1} of {2} mature alerts acted on within {3} business days)" -f $aar, $acted.Count, $mature.Count, $bd
        if ($aar -lt [double]$Cfg.aar.fatigueBelow) {
            if ($basis -eq 'sigma') { Sig 'aar' 'red' $ev 'Alert fatigue: fewer, larger alerts - widen Tier 2.' 'tiers.tier2Sigma' $Cfg.tiers.tier2Sigma ([double]$Cfg.tiers.tier2Sigma + 0.5) }
            else { Sig 'aar' 'red' $ev 'Alert fatigue: fewer, larger alerts - raise the cold-start Tier 2 threshold (also check that owners log interventions).' 'tiers.coldStartTier2Usd' $Cfg.tiers.coldStartTier2Usd (([math]::Round(([double]$Cfg.tiers.coldStartTier2Usd * 1.25) / 100) * 100)) }
        } elseif ($aar -lt [double]$Cfg.aar.bandLow) { Sig 'aar' 'amber' $ev 'Below the 55-75 % band: check routing / owners before changing thresholds.' }
        elseif ($aar -gt [double]$Cfg.aar.conservativeAbove) {
            if ($basis -eq 'sigma') { Sig 'aar' 'amber' $ev 'Thresholds probably too conservative - lower Tier 2.' 'tiers.tier2Sigma' $Cfg.tiers.tier2Sigma ([math]::Max(1.5, [double]$Cfg.tiers.tier2Sigma - 0.5)) }
            else { Sig 'aar' 'amber' $ev 'Thresholds probably too conservative - lower the cold-start Tier 2 threshold.' 'tiers.coldStartTier2Usd' $Cfg.tiers.coldStartTier2Usd (([math]::Round(([double]$Cfg.tiers.coldStartTier2Usd * 0.8) / 100) * 100)) }
        } else { Sig 'aar' 'green' $ev }
    }
    # --- false positives ---
    $rev = @($a12 | Where-Object { $_.RR -in 'Confirmed', 'False positive' }); $fp = @($rev | Where-Object { $_.RR -eq 'False positive' })
    if ($rev.Count -lt 3) { Sig 'false_positive' 'amber' "$($rev.Count) reviewed alert(s) - review result missing for most alerts" 'Ask owners to fill Review result weekly (queue on Latency Dashboard).' }
    else { $r = $fp.Count / $rev.Count; $ev = "{0:P0} false positive ({1} of {2} reviewed)" -f $r, $fp.Count, $rev.Count
        if ($r -gt 0.3) { Sig 'false_positive' 'red' $ev 'Too many false alarms - raise Tier 2.' $(if ($basis -eq 'sigma') { 'tiers.tier2Sigma' } else { 'tiers.coldStartTier2Usd' }) $(if ($basis -eq 'sigma') { $Cfg.tiers.tier2Sigma } else { $Cfg.tiers.coldStartTier2Usd }) $(if ($basis -eq 'sigma') { [double]$Cfg.tiers.tier2Sigma + 0.5 } else { ([math]::Round(([double]$Cfg.tiers.coldStartTier2Usd * 1.25) / 100) * 100) }) } else { Sig 'false_positive' 'green' $ev } }
    # --- run-rate forecast error (closed periods with more than one snapshot) ---
    $k = @{}; foreach ($r in (Query $ac "SELECT SnapshotDate AS xD, YYPP AS xP, Metric AS xM, MetricValue AS xV FROM VA_KPI_History WHERE Metric IN ('Month-end estimate total','Usage F/(U) PTD total') AND SnapshotDate <= $(AccDate $RunDate)").Rows) { if ($r.xV -is [DBNull]) { continue }; $kk = "$(Txt $r.xP)|$(DStr ([datetime]$r.xD))"; if (-not $k.ContainsKey($kk)) { $k[$kk] = @{} }; $k[$kk][(Txt $r.xM)] = [double]$r.xV }
    $errs = @(); $thr = [double]$Cfg.thresholds.usd
    foreach ($p in @($k.Keys | ForEach-Object { ($_ -split '\|')[0] } | Sort-Object -Unique)) {
        $sn = @($k.Keys | Where-Object { $_ -like "$p|*" } | Sort-Object)
        $periodEnd = (Get-PeriodStart (Get-SapFromYypp $p)).AddMonths(1).AddDays(-1)
        $last = [datetime]::ParseExact(($sn[-1] -split '\|')[1], 'yyyy-MM-dd', $script:Inv)
        if ($sn.Count -lt 2 -or $last -lt $periodEnd) { continue }
        $final = $k[$sn[-1]]['Usage F/(U) PTD total']
        foreach ($s in $sn[0..($sn.Count - 2)]) { $est = $k[$s]['Month-end estimate total']; if ($null -ne $est) { $errs += [math]::Abs($est - $final) / [math]::Max([math]::Abs($final), $thr) } }
    }
    if ($errs.Count -eq 0) { Sig 'run_rate' 'amber' 'no closed period with mid-period snapshots yet' }
    else { $m = ($errs | Measure-Object -Average).Average; $ev = "mean absolute error of mid-period month-end estimates {0:P0} ({1} estimate(s))" -f $m, $errs.Count
        if ($m -gt 0.5) { Sig 'run_rate' 'red' $ev 'Linear run rate unreliable early in the period (lumpy batches / Not issued timing): read it with the weekly trend, or only after mid-month.' } elseif ($m -gt 0.25) { Sig 'run_rate' 'amber' $ev 'Moderate error: treat early-month estimates as indicative.' } else { Sig 'run_rate' 'green' $ev } }
    # --- tiers basis ---
    $periods = @((Query $ac 'SELECT DISTINCT YYPP FROM VA_Hist_Usage').Rows).Count
    if ($basis -eq 'provisional' -and $periods -gt [int]$Cfg.tiers.minHistory) { Sig 'tiers_basis' 'amber' "$periods periods of history but alerts are on provisional thresholds" 'Check that materials have history in VA_Hist_Usage (sigma tiers need tiers.minHistory prior periods per material).' }
    else { Sig 'tiers_basis' 'green' "basis $basis; $periods period(s) of history, sigma tiers from $($Cfg.tiers.minHistory) prior periods" }
    # --- frequency cap ---
    $w = @((Query $ac "SELECT Material, RunDate FROM VA_Threshold_Log WHERE RunDate > $(AccDate $RunDate.AddDays(-30)) AND RunDate <= $(AccDate $RunDate)").Rows)
    if ($w.Count) { Sig 'frequency_cap' 'amber' "thresholds widened for $($w.Count) material(s): $((@($w | ForEach-Object { Txt $_.Material }) | Sort-Object -Unique) -join ', ')" 'Manual review of these materials: real recurring issue (fix the cause) or noisy threshold.' } else { Sig 'frequency_cap' 'green' 'no widening in the last 30 days' }
    # --- recurring not issued ---
    $ni = Query $ac "SELECT u.Material AS xM, COUNT(*) AS xN FROM (SELECT DISTINCT h.Material, h.YYPP FROM VA_Hist_Usage AS h INNER JOIN qVA_LastSnap_Usage AS l ON (h.YYPP = l.YYPP) AND (h.SnapshotDate = l.LastSnap) WHERE h.VarianceType = 'Not issued') AS u GROUP BY u.Material HAVING COUNT(*) >= 2"
    if ($ni.Rows.Count) { Sig 'not_issued' 'amber' ("Not issued at period end in 2+ periods: " + ((@($ni.Rows) | ForEach-Object { "$(Txt $_.xM) ($($_.xN))" }) -join ', ')) 'Posting discipline: extend playbook PB-NI to these materials / add a weekly goods-issue check.' } else { Sig 'not_issued' 'green' 'no material with Not issued at the end of two or more periods' }
    # --- stale issues ---
    $stale = @((Query $ac "SELECT IssueID, FirstDetected FROM VA_Issue_State WHERE ResolvedOn IS NULL AND DecisionOn IS NULL AND FirstDetected <= $(AccDate $RunDate.AddDays(-30))").Rows)
    if ($stale.Count) { Sig 'stale_issues' 'red' ("open > 30 days without decision: " + ((@($stale) | ForEach-Object { Txt $_.IssueID }) -join ', ')) 'Escalate to the owners; record a decision or close the issue.' } else { Sig 'stale_issues' 'green' 'no open issue older than 30 days without a decision' }
    # --- capacity ---
    $cu = @((Query $ac "SELECT TOP 2 SnapshotDate, MetricValue FROM VA_KPI_History WHERE Metric = 'Equipment under-loaded' AND SnapshotDate <= $(AccDate $RunDate) ORDER BY SnapshotDate DESC").Rows)
    if ($cu.Count -ge 2 -and (Num $cu[0].MetricValue) -gt 0 -and (Num $cu[1].MetricValue) -gt 0) { Sig 'capacity' 'amber' "equipment under-loaded in the last two snapshots ($(Num $cu[0].MetricValue))" 'See KPI section 5: confirm planned downtime or reallocate volume.' } else { Sig 'capacity' 'green' 'no persistent under-load' }
} finally { $ac.Close() }
# --- checks (Run Log) ---
try {
    $wbp = Resolve-WorkbookPath $WorkbookPath
    $xc = Open-ExcelData $wbp; $rl = Query $xc "SELECT * FROM [Run Log`$A1:O5000]"; $xc.Close()
    $rows = @(); for ($i = 1; $i -lt $rl.Rows.Count; $i++) { if ((Txt $rl.Rows[$i][0]) -ne '') { $rows += , @((Txt $rl.Rows[$i][4]), (Txt $rl.Rows[$i][3])) } }
    $lastRows = @($rows | Select-Object -Last 5)
    $bad = @($lastRows | Where-Object { ($_[0] -split '; ' | Where-Object { $_ -and $_ -ne 'none' -and $_ -notlike 'Not issued*' }).Count -gt 0 })
    if ($bad.Count) { Sig 'checks' 'red' "$($bad.Count) of the last $($lastRows.Count) runs had failed checks: $($bad[-1][0])" 'Fix master data / mapping (see Checks) before the next close.' } else { Sig 'checks' 'green' "last $($lastRows.Count) run(s) without failed checks (Not issued listed separately)" }
} catch { Sig 'checks' 'amber' "Run Log not readable: $($_.Exception.Message)" }
# --- tests ---
$tf = Join-Path (Get-RootPath $Cfg.paths.logs) 'test_result.json'
if (Test-Path $tf) { $t = Get-Content $tf -Raw -Encoding UTF8 | ConvertFrom-Json; Sig 'tests' $(if ([int]$t.failed -eq 0) { 'green' } else { 'red' }) "Test-Template $($t.run): $($t.passed) passed, $($t.failed) failed" $(if ([int]$t.failed) { 'Fix the failing checks before any further change.' } else { '' }) }
else { Sig 'tests' 'amber' 'no logs\test_result.json - run scripts\Test-Template.ps1' }

$out = [ordered]@{ runDate = (DStr $RunDate); access = (Split-Path $AccessPath -Leaf); signals = $signals }
$logs = Get-RootPath $Cfg.paths.logs; $null = New-Item -ItemType Directory -Force $logs
$out | ConvertTo-Json -Depth 5 | Set-Content (Join-Path $logs 'model_health.json') -Encoding UTF8
foreach ($s in $signals) {
    $c = switch ($s.status) { 'green' { 'Green' } 'amber' { 'Yellow' } default { 'Red' } }
    Write-Host ("[{0,-5}] {1,-15} {2}" -f $s.status, $s.id, $s.evidence) -ForegroundColor $c
    if ($s.recommendation) { Write-Host ("        -> {0}{1}" -f $s.recommendation, $(if ($s.change) { "  [settings: $($s.change.path) $($s.change.from) -> $($s.change.to)]" } else { '' })) }
}
Write-Host "Model health written to logs\model_health.json (run date $(DStr $RunDate)). Nothing was changed." -ForegroundColor Cyan
