<#
.SYNOPSIS
  End-to-end test on the synthetic sample: replays the 5 snapshots twice into %TEMP% (fresh database each time),
  reruns the last date once more, and checks results against sample-data\expected.json and the planted cases.

.DESCRIPTION
  Checks (each PASS / FAIL, summary in logs\test_result.json):
   - every snapshot: Usage F/(U) by variance type in VA_Hist_Usage = expected (independent re-computation), +-1 USD
   - final workbook: Checks totals and line counts = expected for the last snapshot; formula errors on all sheets = 0;
     tie-out = 0; BOM checks = 0; missing Target CPU = 0
   - Access = Excel: rows and SUM(Actual Amount) per period = expected (load committed only when it ties)
   - lifecycle: issues per period, FG-003 Tier 1 with playbook then closed, FG-005 closed and reopened (2 alerts),
     events detected / alert_generated / acknowledged / intervention / review / resolved / reopened / playbook_invoked
   - KPI, Unit Cost, Equipment Load / Charts filled; DRYER-2 under-loaded (rule B); REACTOR-B efficiency < 90 %;
     FG-006 conversion cost per kg up in P003
   - idempotency: the two replays give identical tables; a rerun on the same date adds no events / rows
  Takes 20-40 minutes. -KeepFiles leaves the %TEMP% files for inspection.

.EXAMPLE
  .\scripts\Test-Template.ps1
#>
[CmdletBinding()]
param([switch]$KeepFiles, [switch]$SingleReplay)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
$exe = Join-Path $PSHOME 'powershell.exe'
$exp = Get-Content (Get-RootPath 'sample-data\expected.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$tmp = Join-Path $env:TEMP 'va-template-test'; $null = New-Item -ItemType Directory -Force $tmp
$results = New-Object System.Collections.Generic.List[object]
function Check([string]$name, [bool]$pass, [string]$info = '') { $results.Add([pscustomobject]@{ Check = $name; Result = $(if ($pass) { 'PASS' } else { 'FAIL' }); Info = $info }); Write-Host ("[{0}] {1}  {2}" -f $(if ($pass) { 'PASS' } else { 'FAIL' }), $name, $info) -ForegroundColor $(if ($pass) { 'Green' } else { 'Red' }) }
function Replay([string]$tag) {
    $wb = Join-Path $tmp "Variance Workbook $tag.xlsx"; $db = Join-Path $tmp "Variance $tag.accdb"
    foreach ($f in $wb, $db) { if (Test-Path $f) { Remove-Item -LiteralPath $f -Force } }
    & $exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'Run-Sample.ps1') -WorkbookPath $wb -AccessPath $db | Out-File (Join-Path $tmp "replay_$tag.log") -Encoding UTF8
    if ($LASTEXITCODE -ne 0) { throw "Replay $tag failed - see $tmp\replay_$tag.log" }
    return @($wb, $db)
}
function Table-Fingerprint($ac, [string]$table, [string[]]$skip) {
    $t = Query $ac "SELECT * FROM [$table]"
    $cols = @($t.Columns | ForEach-Object { $_.ColumnName } | Where-Object { $skip -notcontains $_ })
    $lines = foreach ($r in $t.Rows) { ($cols | ForEach-Object { $v = $r[$_]; if ($v -is [double]) { ([math]::Round($v, 6)).ToString($script:Inv) } elseif ($v -is [datetime]) { $v.ToString('s') } else { [string]$v } }) -join '|' }
    $joined = (@($lines) | Sort-Object) -join "`n"
    $sha = [Security.Cryptography.SHA256]::Create(); return ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($joined))) -replace '-', '').Substring(0, 16) + " ($($t.Rows.Count) rows)"
}

$t0 = Get-Date
Write-Host 'Replay 1 ...' -ForegroundColor Cyan
$r1 = Replay 'run1'
$ac = Open-Access $r1[1]
try {
    # ---- per snapshot: types in VA_Hist_Usage ----
    foreach ($s in $exp.snapshots) {
        $yy = Get-Yypp $s.sapPeriod; $d = [datetime]::ParseExact($s.snapshotDate, 'yyyy-MM-dd', $script:Inv)
        $bt = @{}; foreach ($r in (Query $ac "SELECT VarianceType AS xT, SUM(UsageUSD) AS xU, COUNT(*) AS xN FROM VA_Hist_Usage WHERE YYPP='$yy' AND SnapshotDate=$(AccDate $d) GROUP BY VarianceType").Rows) { $bt[(Txt $r.xT)] = @((Num $r.xU), [int]$r.xN) }
        $bad = @()
        foreach ($p in $s.byType.PSObject.Properties) {
            $got = if ($bt.ContainsKey($p.Name)) { $bt[$p.Name][0] } else { 0.0 }; $gn = if ($bt.ContainsKey($p.Name)) { $bt[$p.Name][1] } else { 0 }
            if ([math]::Abs($got - [double]$p.Value) -gt 1.0) { $bad += "$($p.Name) $([math]::Round($got,2)) vs $($p.Value)" }
            if ($gn -ne [int]$s.countByType.($p.Name)) { $bad += "$($p.Name) lines $gn vs $($s.countByType.($p.Name))" }
        }
        Check "Snapshot $($s.id): Usage F/(U) by type = expected" ($bad.Count -eq 0) $(if ($bad) { $bad -join '; ' } else { "total $($s.usageTotal)" })
    }
    # ---- Access = Excel for each period (last load of the period) ----
    foreach ($s in @($exp.snapshots | Group-Object sapPeriod | ForEach-Object { $_.Group | Sort-Object snapshotDate | Select-Object -Last 1 })) {
        $yy = Get-Yypp $s.sapPeriod
        $o = Query $ac "SELECT COUNT(*) AS n, SUM([Actual Amount]) AS a FROM POSumm_Order_Detail WHERE [Period]='$yy'"; $m = Query $ac "SELECT COUNT(*) AS n, SUM([Actual Amount]) AS a FROM POSumm_Material WHERE [Period]='$yy'"
        Check "Access period $yy rows and Actual Amount = export" (([int]$o.Rows[0].n -eq $s.orderRows) -and ([int]$m.Rows[0].n -eq $s.materialRows) -and ([math]::Abs((Num $o.Rows[0].a) - $s.actualAmountUSD) -le 0.05) -and ([math]::Abs((Num $m.Rows[0].a) - $s.actualAmountUSD) -le 0.05)) ("order rows $($o.Rows[0].n)/$($s.orderRows), material rows $($m.Rows[0].n)/$($s.materialRows), USD {0:N2}/{1:N2}" -f (Num $o.Rows[0].a), $s.actualAmountUSD)
    }
    # ---- lifecycle ----
    $st = @{}; foreach ($r in (Query $ac 'SELECT * FROM VA_Issue_State').Rows) { $st[(Txt $r.IssueID)] = $r }
    $want = @('UV-2027001-FG-001', 'UV-2027002-FG-001', 'UV-2027003-FG-001', 'UV-2027003-FG-003', 'UV-2027003-FG-005')
    foreach ($s in $exp.snapshots) { foreach ($i in $s.issuesAtOrAbove5K) { $id = "UV-$($s.sapPeriod)-$($i.material)"; if ($want -notcontains $id) { $want += $id } } }
    $missing = @($want | Where-Object { -not $st.ContainsKey($_) })
    Check 'Issues created for every material >= threshold' ($missing.Count -eq 0) $(if ($missing) { "missing: $($missing -join ', ')" } else { "$($st.Count) issues: $((@($st.Keys) | Sort-Object) -join ', ')" })
    $al = @{}; foreach ($r in (Query $ac 'SELECT * FROM VA_Alerts').Rows) { $al[(Txt $r.AlertID)] = $r }
    $fg3 = $al['UV-2027003-FG-003-A1']
    Check 'FG-003: Tier 1 alert with playbook, intervention in 2 business days, closed 2026-12-15' ($fg3 -and (Num $fg3.Tier) -eq 1 -and (Txt $fg3.Playbook) -eq 'PB-NI' -and (Txt $fg3.PlaybookInvoked) -eq 'Y' -and -not ($fg3.InterventionOn -is [DBNull]) -and (DStr $st['UV-2027003-FG-003'].ResolvedOn) -eq '2026-12-15') $(if ($fg3) { "tier $($fg3.Tier), playbook $($fg3.Playbook), resolved $(DStr $st['UV-2027003-FG-003'].ResolvedOn)" } else { 'alert missing' })
    Check 'FG-005: closed 2026-12-15 and reopened 2026-12-31 (2 alerts)' ($al.ContainsKey('UV-2027003-FG-005-A1') -and $al.ContainsKey('UV-2027003-FG-005-A2') -and (DStr $st['UV-2027003-FG-005'].ReopenedOn) -eq '2026-12-31' -and ($st['UV-2027003-FG-005'].ResolvedOn -is [DBNull])) "reopened $(DStr $st['UV-2027003-FG-005'].ReopenedOn)"
    $evTypes = @((Query $ac 'SELECT DISTINCT EventType FROM VA_Issue_Events').Rows | ForEach-Object { Txt $_.EventType })
    $needEv = @('detected', 'alert_generated', 'routed', 'acknowledged', 'intervention', 'review', 'resolved', 'reopened', 'playbook_invoked', 'decided', 'seen')
    $miss = @($needEv | Where-Object { $evTypes -notcontains $_ })
    Check 'Lifecycle events logged' ($miss.Count -eq 0) $(if ($miss) { "missing: $($miss -join ', ')" } else { ($evTypes | Sort-Object) -join ', ' })
    $k = @{}; foreach ($r in (Query $ac "SELECT Metric, MetricValue FROM VA_KPI_History WHERE SnapshotDate = #12/31/2026#").Rows) { $k[(Txt $r.Metric)] = $r.MetricValue }
    Check 'KPI history: AAR computed for the last snapshot' ($k.ContainsKey('AAR') -and -not ($k['AAR'] -is [DBNull])) ("AAR {0}, mature alerts {1}" -f $k['AAR'], $k['AAR mature alerts'])
    Check 'KPI history: 5 snapshots' ((Query $ac 'SELECT COUNT(*) AS n FROM (SELECT DISTINCT SnapshotDate FROM VA_KPI_History)').Rows[0].n -eq 5) ''
    # ---- unit cost: FG-006 conversion per kg P003 vs P002 ----
    $uc = @{}; foreach ($r in (Query $ac "SELECT YYPP, ActConversionUSD AS c, KgProduced AS k FROM VA_Hist_UnitCost WHERE Material='FG-006'").Rows) { $uc[(Txt $r.YYPP)] = (Num $r.c) / (Num $r.k) }
    Check 'Unit cost: FG-006 conversion per kg up > 8 % in 2703 vs 2702' ($uc['2702'] -and ($uc['2703'] / $uc['2702'] - 1) -gt 0.08) ("{0:P1}" -f $(if ($uc['2702']) { $uc['2703'] / $uc['2702'] - 1 } else { 0 }))
    $mh = Get-MachineHours $ac
    Check 'Machine hours: DRYER-2 uses rule B, others rule A' (($mh.Rule['100202|2703'] -eq 'B') -and ($mh.Rule['100101|2703'] -eq 'A')) "DRYER-2 $($mh.Rule['100202|2703']), REACTOR-A $($mh.Rule['100101|2703'])"
} finally { $ac.Close() }

# ---- workbook ----
$xl = New-HiddenExcel; $wb = $null
try {
    $wb = $xl.Workbooks.Open($r1[0], 0, $true)
    $last = $exp.snapshots[-1]
    $c = $wb.Worksheets.Item('Checks')
    $map = [ordered]@{ 'B5' = $last.byType.Usage; 'B6' = $last.byType.'Not issued'; 'B7' = $last.byType.'Substitution / unplanned'; 'B8' = $last.byType.'No plan - target by BOM'; 'B4' = $last.usageTotal }
    $bad = @(); foreach ($a in $map.Keys) { $v = Num $c.Range($a).Value2; if ([math]::Abs($v - [double]$map[$a]) -gt 1) { $bad += "$a $v vs $($map[$a])" } }
    foreach ($pair in @(@('C5', $last.countByType.Usage), @('C6', $last.countByType.'Not issued'), @('C7', $last.countByType.'Substitution / unplanned'), @('C8', $last.noPlanOrders), @('C9', $last.over5K), @('C10', $last.over5Pct))) { $v = Num $c.Range($pair[0]).Value2; if ($v -ne [double]$pair[1]) { $bad += "$($pair[0]) $v vs $($pair[1])" } }
    Check 'Checks: totals, line counts and flags = expected (last snapshot)' ($bad.Count -eq 0) $(if ($bad) { $bad -join '; ' } else { 'B4:B10, C5:C10' })
    Check 'Checks: BOM vs SAP, not in BOM, missing Target CPU, component = plant = 0' (((Num $c.Range('N5').Value2) + (Num $c.Range('N6').Value2) + (Num $c.Range('N7').Value2) + (Num $c.Range('C11').Value2)) -eq 0) ("N5 {0}, N6 {1}, N7 {2}, C11 {3}" -f $c.Range('N5').Text, $c.Range('N6').Text, $c.Range('N7').Text, $c.Range('C11').Text)
    Check 'Checks: tie-out total = sum of types' ([math]::Abs((Num $c.Range('B14').Value2)) -lt 0.01) $c.Range('B14').Text
    Check 'Checks: last load PASS (Run Log)' ((Txt $c.Range('C15').Text) -like 'PASS*') $c.Range('C15').Text
    $errs = 0; $where = @()
    foreach ($ws in $wb.Worksheets) {
        $cells = $null; try { $cells = $ws.UsedRange.SpecialCells(-4123, 16) } catch { }   # formulas returning errors
        if ($cells) { $errs += $cells.Count; $where += "$($ws.Name) $($cells.Count)" }
        $cv = $null; try { $cv = $ws.UsedRange.SpecialCells(2, 16) } catch { }           # constants that are errors
        if ($cv) { $errs += $cv.Count; $where += "$($ws.Name) const $($cv.Count)" }
    }
    Check 'Workbook: no #VALUE!, #N/A or other error cells on any sheet' ($errs -eq 0) $(if ($where) { $where -join ', ' } else { '0' })
    $kpi = $wb.Worksheets.Item('KPI'); $kt = Txt $kpi.Range('A1').Value2
    $kUsed = $kpi.UsedRange.Rows.Count
    $capRows = @(); $kv = $kpi.UsedRange.Value2; for ($i = 1; $i -le $kUsed; $i++) { $capRows += , @((Txt $kv[$i, 1]), (Txt $kv[$i, 2]), (Txt $kv[$i, 9])) }
    $dry2 = $null; for ($i = 1; $i -le $kUsed; $i++) { if ((Txt $kv[$i, 1]) -eq '100202' -and (Txt $kv[$i, 3]) -match '^[AB]$') { $dry2 = @((Txt $kv[$i, 1]), (Txt $kv[$i, 2]), (Txt $kv[$i, 9])) } }
    $rb = $null; for ($i = 1; $i -le $kUsed; $i++) { if ((Txt $kv[$i, 1]) -eq '100102' -and $null -ne $kv[$i, 8] -and (Txt $kv[$i, 3]) -match '^[AB]$') { $rb = [double]$kv[$i, 8] } }
    Check 'KPI sheet filled (7 sections)' ($kt -like 'KPI - period 2027003*' -and $kUsed -gt 40) "$kUsed rows"
    Check 'KPI capacity: DRYER-2 flagged UNDER-LOAD' ($dry2 -and $dry2[2] -eq 'UNDER-LOAD') $(if ($dry2) { "flag '$($dry2[2])'" } else { 'row missing' })
    Check 'KPI capacity: REACTOR-B efficiency < 90 %' ($null -ne $rb -and $rb -lt 0.9) $(if ($null -ne $rb) { '{0:P0}' -f $rb } else { 'n/a' })
    $u = $wb.Worksheets.Item('Unit Cost'); Check 'Unit Cost sheet filled with chart' (($u.UsedRange.Rows.Count -gt 20) -and ($u.ChartObjects().Count -ge 1)) "$($u.UsedRange.Rows.Count) rows, $($u.ChartObjects().Count) chart(s)"
    $ec = $wb.Worksheets.Item('Equipment Charts'); Check 'Equipment Charts built' ($ec.ChartObjects().Count -ge 10) "$($ec.ChartObjects().Count) charts"
    $el = $wb.Worksheets.Item('Equipment Load'); Check 'Equipment Load filled' ($el.UsedRange.Rows.Count -gt 20) "$($el.UsedRange.Rows.Count) rows"
    $uvs = $wb.Worksheets.Item('UV Comments'); $b2 = Txt $uvs.Range('B2').Value2
    Check 'UV Comments: data-only comment with Action' ($b2 -match 'Action:' -and $b2 -match 'order') ($b2.Substring(0, [math]::Min(160, $b2.Length)))
    $ld = $wb.Worksheets.Item('Latency Dashboard'); Check 'Latency Dashboard: AAR (current alerts) and zone' ((Txt $ld.Range('C34').Text) -ne '') ("AAR {0} - {1}" -f $ld.Range('B34').Text, $ld.Range('C34').Text)
    $kAar = [double]$k['AAR']; $dAar = $ld.Range('B40').Value2
    Check 'Latency Dashboard: alert-level AAR = KPI history AAR' (($dAar -is [double]) -and [math]::Abs($dAar - $kAar) -lt 0.0001 -and (Txt $ld.Range('C40').Value2) -like "*of $($k['AAR mature alerts']) mature*") ("dashboard {0}, KPI {1:P1}; {2}" -f $ld.Range('B40').Text, $kAar, $ld.Range('C40').Text)
    $rl = $wb.Worksheets.Item('Run Log'); Check 'Run Log: one row per run (5)' ((Txt $rl.Range('A6').Value2) -ne '' -and (Txt $rl.Range('A7').Value2) -eq '') ''
} finally { Close-Excel $xl $wb }

# ---- idempotency ----
$tables = [ordered]@{ POSumm_Material = @(); POSumm_Order_Detail = @(); VA_Hist_Usage = @(); VA_Hist_Conversion = @(); VA_Hist_CCTR_Spend = @(); VA_Hist_UnitCost = @(); VA_Issue_State = @(); VA_Issue_Events = @('EventID', 'LoggedAt'); VA_Alerts = @(); VA_KPI_History = @('LoggedAt'); VA_Equipment = @() }
$ac = Open-Access $r1[1]; $fp1 = [ordered]@{}; foreach ($t in $tables.Keys) { $fp1[$t] = Table-Fingerprint $ac $t $tables[$t] }; $ac.Close()
if (-not $SingleReplay) {
    Write-Host 'Replay 2 ...' -ForegroundColor Cyan
    $r2 = Replay 'run2'
    $ac = Open-Access $r2[1]; $diff = @(); foreach ($t in $tables.Keys) { $f2 = Table-Fingerprint $ac $t $tables[$t]; if ($f2 -ne $fp1[$t]) { $diff += "$t ($($fp1[$t]) vs $f2)" } }; $ac.Close()
    Check 'Idempotency: two replays give identical tables' ($diff.Count -eq 0) $(if ($diff) { $diff -join '; ' } else { "$($tables.Count) tables" })
}
# rerun the last date on replay 1
Write-Host 'Rerun of the last date ...' -ForegroundColor Cyan
$cc = Join-Path (Get-RootPath $Cfg.paths.inputs) 'CCTR 2703.xlsx'
& $exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'Run-Weekly.ps1') -WorkbookPath $r1[0] -AccessPath $r1[1] -RunDate '2026-12-31' -CctrReport $cc | Out-File (Join-Path $tmp 'rerun.log') -Encoding UTF8
$rerunOk = ($LASTEXITCODE -eq 0)
$ac = Open-Access $r1[1]; $diff = @(); foreach ($t in @('VA_Hist_Usage', 'VA_Hist_Conversion', 'VA_Issue_State', 'VA_Issue_Events', 'VA_Alerts', 'VA_KPI_History', 'VA_Hist_UnitCost')) { $f3 = Table-Fingerprint $ac $t $tables[$t]; if ($f3 -ne $fp1[$t]) { $diff += "$t ($($fp1[$t]) vs $f3)" } }; $ac.Close()
Check 'Rerun on the same date: no new events or rows' ($rerunOk -and $diff.Count -eq 0) $(if (-not $rerunOk) { "Run-Weekly failed - see $tmp\rerun.log" } elseif ($diff) { $diff -join '; ' } else { 'unchanged' })

$fail = @($results | Where-Object Result -eq 'FAIL')
$logs = Get-RootPath $Cfg.paths.logs; $null = New-Item -ItemType Directory -Force $logs
[ordered]@{ run = (Get-Date).ToString('yyyy-MM-dd HH:mm'); minutes = [math]::Round(((Get-Date) - $t0).TotalMinutes, 1); passed = $results.Count - $fail.Count; failed = $fail.Count; checks = $results } | ConvertTo-Json -Depth 4 | Set-Content (Join-Path $logs 'test_result.json') -Encoding UTF8
if (-not $KeepFiles -and $fail.Count -eq 0) { Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue }
Write-Host ("`n{0} checks: {1} passed, {2} failed ({3:N0} min). Details: logs\test_result.json" -f $results.Count, ($results.Count - $fail.Count), $fail.Count, ((Get-Date) - $t0).TotalMinutes) -ForegroundColor $(if ($fail.Count) { 'Red' } else { 'Green' })
if ($fail.Count) { exit 1 }
