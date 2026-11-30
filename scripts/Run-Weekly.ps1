<#
.SYNOPSIS
  Weekly / month-end cycle in one run, with safety gates. Stops at the first failed step.

   1 Workbook   Refresh-Workbook.ps1       rebuild Report Pivot, refresh pivots, recalculate, gates (period, capacity, formula errors)
   2 Load gate  Load-POSumm.ps1 dry run    continue only if every Excel column is mapped, both sheets have rows and one period
   3 Load       Load-POSumm.ps1 -Apply     transaction, committed only if rows and Actual Amount USD tie
   4 Snapshot   Snapshot-History.ps1 -Apply (+ -CctrReport, or the newest inputs\CCTR*.xlsx of the period)
   5 Issues     Update-UVComments.ps1      issue register, tiers, routing, comments
   6 Issue log  Sync-IssueLog.ps1 -Apply   events, alerts, frequency cap
   7 Report     Build-HistoryReport.ps1    history\Variance History.xlsx
   8 Equipment  Update-EquipmentLoad.ps1   sheets Equipment Load + Equipment Charts
   9 Unit cost  Update-UnitCost.ps1        sheet Unit Cost + VA_Hist_UnitCost
  10 KPI        Update-KPI.ps1             sheet KPI + VA_KPI_History
  11 Run Log    Append-RunLog.ps1          row of this run

  One frozen -RunDate (default today) is passed to every step, so a past date can be replayed. One run at a time
  (logs\run-weekly.lock; a lock older than 3 h is taken over). Log: logs\weekly_<timestamp>.log and .json.
  Not automated: decisions, interventions and reviews in UV Comments (user).

.EXAMPLE
  .\scripts\Run-Weekly.ps1
  .\scripts\Run-Weekly.ps1 -RunDate 2026-12-31 -CctrReport '.\inputs\CCTR 2703.xlsx'
  .\scripts\Run-Weekly.ps1 -NoLoad          # skip the Access load (steps 2-3)
#>
[CmdletBinding()]
param([string]$WorkbookPath, [string]$AccessPath, [datetime]$RunDate = (Get-Date).Date, [string]$CctrReport, [switch]$NoLoad)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
$RunDate = $RunDate.Date
$WorkbookPath = Resolve-WorkbookPath $WorkbookPath
$AccessPath = Resolve-DatabasePath $AccessPath
$logs = Get-RootPath $Cfg.paths.logs; $null = New-Item -ItemType Directory -Force $logs
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$logFile = Join-Path $logs "weekly_$stamp.log"
$summary = [ordered]@{ started = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); runDate = (DStr $RunDate); workbook = $WorkbookPath; access = $AccessPath; steps = @(); result = 'RUNNING' }

$lockPath = Join-Path $logs 'run-weekly.lock'; $lockStream = $null
for ($try = 0; $try -lt 2 -and -not $lockStream; $try++) {
    try { $lockStream = [IO.File]::Open($lockPath, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None) }
    catch [IO.IOException] {
        $age = (Get-Date) - (Get-Item $lockPath -ErrorAction SilentlyContinue).LastWriteTime
        if ($try -eq 0 -and $age.TotalHours -gt 3) { Remove-Item $lockPath -Force -ErrorAction SilentlyContinue; continue }
        Write-Host "Another weekly run is in progress (lock $lockPath, $([int]$age.TotalMinutes) min old). Stopped." -ForegroundColor Red; exit 3
    }
}
$b = [Text.Encoding]::UTF8.GetBytes("pid $PID started $($summary.started)"); $lockStream.Write($b, 0, $b.Length); $lockStream.Flush()

function Log([string]$m, [string]$color = 'Gray') { $l = "{0:HH:mm:ss} {1}" -f (Get-Date), $m; Write-Host $l -ForegroundColor $color; Add-Content -Path $logFile -Value $l -Encoding UTF8 }
function Run-Script([string]$name, [string[]]$scriptArgs) {
    $file = Join-Path $PSScriptRoot $name
    $exe = Join-Path $PSHOME 'powershell.exe'   # same bitness as this host (ACE / Excel bitness)
    $out = & $exe -NoProfile -ExecutionPolicy Bypass -File $file @scriptArgs 2>&1 | ForEach-Object { "$_" }
    $code = $LASTEXITCODE
    Add-Content -Path $logFile -Value ($out -join "`r`n") -Encoding UTF8
    return @{ Code = $code; Out = $out }
}
function Step([string]$title, [scriptblock]$body) {
    $t0 = Get-Date; Log "== $title" 'Cyan'
    $st = [ordered]@{ step = $title; status = 'OK'; seconds = 0; note = '' }
    try { $note = & $body; if ($note) { $st.note = [string]$note; Log "   $note" } }
    catch { $st.status = 'FAILED'; $st.note = $_.Exception.Message; Log "   FAILED: $($_.Exception.Message)" 'Red' }
    $st.seconds = [int]((Get-Date) - $t0).TotalSeconds
    $script:summary.steps += $st
    if ($st.status -ne 'OK') { throw "Step '$title' failed: $($st.note)" }
}
function Must($r) { if ($r.Code -ne 0) { throw (($r.Out | Select-Object -Last 4) -join ' | ') } }
$wbA = @('-WorkbookPath', $WorkbookPath); $acA = @('-AccessPath', $AccessPath); $rdA = @('-RunDate', (DStr $RunDate))

try {
    Log "Weekly run started: run date $(DStr $RunDate), workbook $WorkbookPath (log $logFile)"
    Step '1 Workbook: Report Pivot, pivots, recalculation, gates' { $r = Run-Script 'Refresh-Workbook.ps1' ($wbA + $rdA); Must $r; ($r.Out | Where-Object { $_ -match 'Report Pivot:|Capacity|errors|Tie-out' }) -join '; ' }
    if (-not $NoLoad) {
        Step '2 Load gate (dry run)' {
            $gateStart = (Get-Date).AddSeconds(-2)
            $r = Run-Script 'Load-POSumm.ps1' @('-ExcelPath', $WorkbookPath, '-AccessPath', $AccessPath); Must $r
            $j = Get-ChildItem $logs -Filter 'load_result_*.json' | Where-Object { $_.LastWriteTime -ge $gateStart } | Sort-Object LastWriteTime -Descending | Select-Object -First 1
            if (-not $j) { throw 'gate not passed - the dry run wrote no load_result_*.json' }
            $res = Get-Content $j.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
            $bad = @()
            if ([string]$res.excel -ne $WorkbookPath) { $bad += "dry-run result is for another workbook: $($res.excel)" }
            if ($res.applied) { $bad += 'dry-run result says applied=true' }
            if (@($res.tables).Count -ne 2) { $bad += "expected 2 tables, got $(@($res.tables).Count)" }
            foreach ($t in $res.tables) {
                if (@($t.unmapped_excel).Count -gt 0) { $bad += "$($t.table): Excel columns not mapped: $(@($t.unmapped_excel) -join ', ')" }
                if ([int]$t.excel_rows -le 0) { $bad += "$($t.table): no rows" }
            }
            $pers = @($res.tables | ForEach-Object { $_.sap_period } | Sort-Object -Unique)
            if ($pers.Count -ne 1) { $bad += "sheets have different periods: $($pers -join ', ')" }
            if ($bad) { throw ('gate not passed - load NOT applied: ' + ($bad -join '; ')) }
            "period $($pers[0]); " + (($res.tables | ForEach-Object { "$($_.table) $($_.excel_rows) rows, USD {0:N2}" -f [double]$_.excel_actual_usd }) -join '; ')
        }
        Step '3 Load to Access (-Apply)' {
            $r = Run-Script 'Load-POSumm.ps1' @('-ExcelPath', $WorkbookPath, '-AccessPath', $AccessPath, '-Apply')
            $tie = @($r.Out | Where-Object { $_ -match 'TIES|DOES NOT TIE' })
            if ($r.Code -ne 0) { throw ('load FAILED (rolled back): ' + (($tie + ($r.Out | Select-Object -Last 2)) -join ' | ')) }
            ($tie -join ' | ')
        }
    }
    Step '4 History snapshot' {
        $a = @('-ExcelPath', $WorkbookPath, '-AccessPath', $AccessPath, '-SnapshotDate', (DStr $RunDate), '-Apply')
        $cc = $CctrReport
        if (-not $cc) {
            $xc = Open-ExcelData $WorkbookPath; $sapP = Txt (Query $xc "SELECT * FROM [Report Pivot`$A1:B3]").Rows[1][1]; $xc.Close()
            $f = Get-ChildItem (Get-RootPath $Cfg.paths.inputs) -Filter "CCTR $(Get-Yypp $sapP)*.xlsx" -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
            if ($f) { $cc = $f.FullName }
        }
        if ($cc) { $a += @('-CctrReport', $cc) }
        $r = Run-Script 'Snapshot-History.ps1' $a; Must $r
        (($r.Out | Where-Object { $_ -match 'Saved snapshot|CCTR report sheet' }) -join ' | ')
    }
    Step '5 Issue register (UV Comments)' { $r = Run-Script 'Update-UVComments.ps1' ($wbA + $acA + $rdA); Must $r; (($r.Out | Where-Object { $_ -match 'UV Comments:' }) -join ' ') }
    Step '6 Issue event log and alerts' { $r = Run-Script 'Sync-IssueLog.ps1' @('-ExcelPath', $WorkbookPath, '-AccessPath', $AccessPath, '-RunDate', (DStr $RunDate), '-Apply'); Must $r; (($r.Out | Where-Object { $_ -match 'Written:|AAR' }) -join ' | ') }
    Step '7 History report' { $r = Run-Script 'Build-HistoryReport.ps1' ($acA + $rdA + @('-Months', '14')); Must $r; (($r.Out | Where-Object { $_ -match 'Report:' }) -join ' ') }
    Step '8 Equipment Load and charts' { $r = Run-Script 'Update-EquipmentLoad.ps1' $wbA; Must $r; (($r.Out | Where-Object { $_ -match 'Equipment Load:' }) -join ' ') }
    Step '9 Unit cost' { $r = Run-Script 'Update-UnitCost.ps1' ($wbA + $acA + $rdA); Must $r; (($r.Out | Where-Object { $_ -match 'Unit Cost:' }) -join ' ') }
    Step '10 KPI sheet and history' { $r = Run-Script 'Update-KPI.ps1' ($wbA + $acA + $rdA); Must $r; (($r.Out | Where-Object { $_ -match 'master-data share|KPI sheet written' }) -join ' | ') }
    Step '11 Run Log' { $r = Run-Script 'Append-RunLog.ps1' ($wbA + $rdA); Must $r; (($r.Out | Where-Object { $_ -match 'Run Log row' }) -join ' ') }
    $summary.result = 'OK'
    Log 'Weekly run finished OK. Next: review UV Comments (Status, Owner, Intervention, Decision, Review result).' 'Green'
} catch {
    $summary.result = 'FAILED'; Log "Weekly run STOPPED: $($_.Exception.Message)" 'Red'
} finally {
    if ($lockStream) { $lockStream.Close(); Remove-Item $lockPath -Force -ErrorAction SilentlyContinue }
    $summary.finished = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    $summary | ConvertTo-Json -Depth 4 | Set-Content -Path (Join-Path $logs "weekly_$stamp.json") -Encoding UTF8
}
if ($summary.result -ne 'OK') { exit 1 }
