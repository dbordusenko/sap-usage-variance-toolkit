<#
.SYNOPSIS
  Maintains the issue register 'UV Comments': creates, updates, closes and reopens issues (material x period) from the
  latest history snapshot, assigns the severity tier, routes the alert and writes a data-only comment.

.DESCRIPTION
  Run after Snapshot-History.ps1 -Apply (Run-Weekly step 5). Reads Access (VA_Hist_Usage, VA_Threshold_Log), writes
  only the workbook. Field ownership (README):
    write-once  : A Material, C Period, G First detected, Q Issue ID, W Exposure first logged, AG Alert generated (per alert)
    every run   : E Updated, X Current exposure, Y Peak, Z Last seen >= threshold, AE Tier, AF Threshold basis, AQ Source as of
    comment B   : only while Status = Auto
    status D    : Auto -> Closed below threshold, Closed -> Auto when it comes back (reopen = new alert); Reviewed is never changed
    I, AA       : Resolved on / Reopened on
    R Owner     : only if empty
    H           : stamped once when Status = Reviewed and H is empty
    never       : S-V (decision, due date, root cause), AJ-AN (intervention, review), AP (playbook invoked)
  Tiers (config tiers): with >= minHistory prior periods of the material: mu + k*sigma of |monthly Usage F/(U)| (Tier 1 also
  when |var %| > tier1Pct), never below the USD threshold; otherwise provisional fixed bands (coldStartTier1Usd /
  coldStartTier2Usd). Widening from VA_Threshold_Log (frequency cap) is applied. Tier 1-2 create issues; Tier 3 stays in Checks.
  Comment = driver component(s), orders, kg and USD, actual vs target kg, repeat in prior periods, then 'Action:'.

.EXAMPLE
  .\scripts\Update-UVComments.ps1 -RunDate 2026-12-31
#>
[CmdletBinding()]
param([string]$WorkbookPath, [string]$AccessPath, [datetime]$RunDate = (Get-Date).Date)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
$RunDate = $RunDate.Date
$WorkbookPath = Resolve-WorkbookPath $WorkbookPath
$AccessPath = Resolve-DatabasePath $AccessPath
Assert-NotLocked $WorkbookPath
$pbFile = Get-RootPath 'config\playbooks.json'
$Playbooks = @(); if (Test-Path $pbFile) { $Playbooks = @((Get-Content $pbFile -Raw -Encoding UTF8 | ConvertFrom-Json).playbooks) }
$T = $Cfg.tiers; $thr = [double]$T.coldStartTier2Usd
Write-Host "Workbook: $WorkbookPath`nAccess  : $AccessPath`nRun     : $(DStr $RunDate)"

# ---------------- period of the workbook ----------------
$xc = Open-ExcelData $WorkbookPath
$sap = Txt (Query $xc "SELECT * FROM [Report Pivot`$A1:B3]").Rows[1][1]
$xc.Close()
if ($sap -notmatch '^\d{7}$') { throw "'Report Pivot'!B2 = '$sap' - run Refresh-Workbook.ps1 first." }
$yypp = Get-Yypp $sap

# ---------------- Access: snapshot, history, widening ----------------
$ac = Open-Access $AccessPath
try {
    $sn = Query $ac "SELECT MAX(SnapshotDate) AS xD FROM VA_Hist_Usage WHERE YYPP='$yypp' AND SnapshotDate <= $(AccDate $RunDate)"
    if ($sn.Rows[0].xD -is [DBNull]) { throw "No snapshot for period $yypp on or before $(DStr $RunDate) - run Snapshot-History.ps1 -Apply first." }
    $snapD = ([datetime]$sn.Rows[0].xD).Date
    $lines = Query $ac "SELECT Material, MaterialDesc, OrderNo, Component, ComponentDesc, VarianceType, ActQty, TgtQty, TargetCPU, UsageQty, UsageUSD FROM VA_Hist_Usage WHERE YYPP='$yypp' AND SnapshotDate=$(AccDate $snapD)"
    # final snapshot of every earlier period (history for tiers and repeat detection)
    $prior = Query $ac "SELECT u.YYPP AS xP, u.Material AS xM, u.Component AS xC, u.VarianceType AS xT, SUM(u.UsageUSD) AS xU FROM VA_Hist_Usage AS u INNER JOIN (SELECT YYPP, MAX(SnapshotDate) AS LastSnap FROM VA_Hist_Usage WHERE YYPP < '$yypp' GROUP BY YYPP) AS l ON (u.YYPP = l.YYPP) AND (u.SnapshotDate = l.LastSnap) GROUP BY u.YYPP, u.Material, u.Component, u.VarianceType"
    $widen = @{}
    if (Has-Table $ac 'VA_Threshold_Log') { foreach ($r in (Query $ac "SELECT Material, SUM(WidenSigma) AS xS, SUM(WidenPct) AS xP FROM VA_Threshold_Log WHERE RunDate <= $(AccDate $RunDate) GROUP BY Material").Rows) { $widen[(Txt $r.Material)] = @((Num $r.xS), (Num $r.xP)) } }
} finally { $ac.Close() }
Write-Host "Period $sap, snapshot $(DStr $snapD): $($lines.Rows.Count) usage lines"

# per material totals and per component drivers
$mat = @{}
foreach ($r in $lines.Rows) {
    $m = Txt $r.Material
    if (-not $mat.ContainsKey($m)) { $mat[$m] = [pscustomobject]@{ Mat = $m; Desc = (Txt $r.MaterialDesc); USD = 0.0; TgtUSD = 0.0; Comp = @{} } }
    $x = $mat[$m]; $u = Num $r.UsageUSD; $x.USD += $u; $x.TgtUSD += [math]::Abs((Num $r.TgtQty) * (Num $r.TargetCPU))
    $c = Txt $r.Component
    if (-not $x.Comp.ContainsKey($c)) { $x.Comp[$c] = [pscustomobject]@{ Comp = $c; Desc = (Txt $r.ComponentDesc); USD = 0.0; Qty = 0.0; Act = 0.0; Tgt = 0.0; Orders = @{}; Types = @{} } }
    $y = $x.Comp[$c]; $y.USD += $u; $y.Qty += (Num $r.UsageQty); $y.Act += (Num $r.ActQty); $y.Tgt += (Num $r.TgtQty)
    $y.Orders[(Txt $r.OrderNo)] = 1; $vt = Txt $r.VarianceType; $y.Types[$vt] = (Num $y.Types[$vt]) + $u
}
$histMat = @{}; $histComp = @{}
foreach ($r in $prior.Rows) {
    $k = "$(Txt $r.xM)|$(Txt $r.xP)"; $histMat[$k] = (Num $histMat[$k]) + (Num $r.xU)
    $kc = "$(Txt $r.xM)|$(Txt $r.xC)|$(Txt $r.xP)"; $histComp[$kc] = (Num $histComp[$kc]) + (Num $r.xU)
}
$priorPeriods = @($prior.Rows | ForEach-Object { Txt $_.xP } | Sort-Object -Unique)

function Get-Tier($x) {
    $abs = [math]::Abs($x.USD); $pct = if ($x.TgtUSD -gt 0) { $abs / $x.TgtUSD } else { 0.0 }
    $w = if ($widen.ContainsKey($x.Mat)) { $widen[$x.Mat] } else { @(0.0, 0.0) }
    $hist = @($priorPeriods | ForEach-Object { [math]::Abs((Num $histMat["$($x.Mat)|$_"])) })
    $floor = [double]$Cfg.thresholds.usd
    if ($hist.Count -ge [int]$T.minHistory) {
        $mu = ($hist | Measure-Object -Average).Average
        $sd = [math]::Sqrt((($hist | ForEach-Object { ($_ - $mu) * ($_ - $mu) }) | Measure-Object -Sum).Sum / [math]::Max(1, $hist.Count - 1))
        $b1 = [math]::Max($floor, $mu + ([double]$T.tier1Sigma + $w[0]) * $sd); $b2 = [math]::Max($floor, $mu + ([double]$T.tier2Sigma + $w[0]) * $sd); $b3 = $mu + ([double]$T.tier3Sigma + $w[0]) * $sd
        $tier = if ($abs -ge $b1 -or ($pct -gt [double]$T.tier1Pct -and $abs -ge $floor)) { 1 } elseif ($abs -ge $b2) { 2 } elseif ($abs -ge $b3) { 3 } else { 0 }
        return @($tier, 'sigma', $b2)
    }
    $b1 = [double]$T.coldStartTier1Usd * (1 + $w[1]); $b2 = $thr * (1 + $w[1])
    $tier = if ($abs -ge $b1 -or ($pct -gt [double]$T.tier1Pct -and $abs -ge $b2)) { 1 } elseif ($abs -ge $b2) { 2 } else { 0 }
    return @($tier, 'provisional', $b2)
}
function K([double]$v) { return ('{0}{1:N1}K' -f $(if ($v -ge 0) { '+' } else { '-' }), ([math]::Abs($v) / 1000)) }
function Kg([double]$v) { return ('{0}{1:N0} kg' -f $(if ($v -ge 0) { '+' } else { '-' }), [math]::Abs($v)) }
function Main-Type($y) { return ($y.Types.GetEnumerator() | Sort-Object { [math]::Abs($_.Value) } -Descending | Select-Object -First 1).Key }
function New-Comment($x, [int]$tier) {
    $drivers = @($x.Comp.Values | Sort-Object { [math]::Abs($_.USD) } -Descending)
    $sel = @($drivers | Select-Object -First 1); foreach ($d in ($drivers | Select-Object -Skip 1 -First 2)) { if ([math]::Abs($d.USD) -ge 0.25 * [math]::Abs($x.USD)) { $sel += $d } }
    $parts = @()
    foreach ($d in $sel) {
        $vt = Main-Type $d
        $verb = switch ($vt) { 'Not issued' { 'not issued' } 'Substitution / unplanned' { 'issued without plan (substitution)' } 'No plan - target by BOM' { 'on orders without plan (target by BOM)' } default { $(if ($d.USD -ge 0) { 'over-used' } else { 'under-used' }) } }
        $ords = @($d.Orders.Keys | Sort-Object); $ol = ($ords | Select-Object -First 5) -join ', '; if ($ords.Count -gt 5) { $ol += ', ...' }
        $pct = if ($d.Tgt -ne 0) { ' ({0:+0.0%;-0.0%})' -f (($d.Act - $d.Tgt) / [math]::Abs($d.Tgt)) } else { '' }
        $rep = @($priorPeriods | Where-Object { $v = Num $histComp["$($x.Mat)|$($d.Comp)|$_"]; [math]::Abs($v) -ge [double]$Cfg.thresholds.minUsd -and [math]::Sign($v) -eq [math]::Sign($d.USD) })
        $repTxt = if ($rep.Count) { "same in $($rep -join ', ')" } else { 'not seen in earlier periods' }
        $parts += ("{0} ({1}) {2} on {3} order(s) {4}: {5} = {6}, actual {7:N0} vs target {8:N0} kg{9}; {10}" -f $d.Desc, $d.Comp, $verb, $ords.Count, $ol, (Kg $d.Qty), (K $d.USD), $d.Act, $d.Tgt, $pct, $repTxt)
    }
    $mainType = Main-Type $sel[0]
    $pb = $null
    if ($tier -eq 1) { $pb = $Playbooks | Where-Object { $_.trigger -eq $mainType -and [math]::Abs($x.USD) -le [double]$_.maxUSD } | Select-Object -First 1 }
    $owner = if ($pb) { [string]$pb.owner } else { [string]$Cfg.ownerByType.$mainType }
    $action = if ($pb) { "Playbook $($pb.id) ($owner): $($pb.actions)" } else { [string]$Cfg.actionByType.$mainType }
    $text = ($parts -join ' ') + ". Total $(K $x.USD) (Tier $tier). Action: $action"
    return @($text, $owner, $(if ($pb) { [string]$pb.id } else { '' }))
}

# ---------------- workbook ----------------
Backup-Workbook $WorkbookPath
$Col = @{ A = 1; B = 2; C = 3; D = 4; E = 5; G = 7; H = 8; I = 9; Q = 17; R = 18; W = 23; X = 24; Y = 25; Z = 26; AA = 27; AE = 31; AF = 32; AG = 33; AH = 34; AI = 35; AJ = 36; AO = 41; AQ = 43; AW = 49 }
$stats = [ordered]@{ created = 0; updated = 0; closed = 0; reopened = 0; commentsWritten = 0; reviewedKept = 0; tier1 = 0; tier2 = 0 }
$xl = New-HiddenExcel; $wb = $null
try {
    $wb = Open-WorkbookRW $xl $WorkbookPath
    $ws = $wb.Worksheets.Item('UV Comments'); Clear-SheetFilter $ws
    if ((Txt $ws.Cells.Item(1, 17).Value2) -ne 'Issue ID' -or (Txt $ws.Cells.Item(1, 33).Value2) -notlike 'Alert generated*') { throw "UV Comments layout not recognised (Q1 'Issue ID', AG1 'Alert generated')." }
    $last = 1; $colA = $ws.Range('A2:A1000').Value2; for ($i = 1; $i -le 999; $i++) { if ((Txt $colA[$i, 1]) -ne '') { $last = $i + 1 } }
    $vals = $null; if ($last -ge 2) { $vals = $ws.Range("A2:AW$last").Value2 }   # no "= if {...}": PowerShell would flatten the 2-D array
    $rowOf = @{}
    for ($i = 1; $i -le ($last - 1); $i++) { $k = "$(Txt $vals[$i, 1])|$(Txt $vals[$i, 3])"; $rowOf[$k] = $i + 1 }
    function V([int]$row, [string]$cn) { if ($row -le $last) { return $vals[($row - 1), $Col[$cn]] }; return $null }
    function Put([int]$row, [string]$cn, $value) { Set-Cell $ws $row $Col[$cn] $value }
    $rd = $RunDate.ToOADate(); $sdv = $snapD.ToOADate()
    $nextRow = $last + 1

    # 1) current period materials
    foreach ($x in @($mat.Values | Sort-Object { -[math]::Abs($_.USD) })) {
        $key = "$($x.Mat)|$sap"; $tierInfo = Get-Tier $x; $tier = [int]$tierInfo[0]; $basis = $tierInfo[1]; $bound = [double]$tierInfo[2]
        $above = ($tier -ge 1 -and $tier -le 2)
        if ($rowOf.ContainsKey($key)) {
            $r = $rowOf[$key]; $st = Txt (V $r 'D'); $resolved = Txt (V $r 'I')
            Put $r 'E' $rd; Put $r 'X' ([math]::Round($x.USD, 2)); Put $r 'Y' ([math]::Round([math]::Max([math]::Abs((Num (V $r 'Y'))), [math]::Abs($x.USD)), 2))
            if ($above) { Put $r 'AE' ([double]$tier); Put $r 'AF' $basis }   # tier of the current alert is kept after it falls below
            if ($above) { Put $r 'Z' $rd }
            if ($above -and $resolved -ne '') {
                # reopen: new alert
                if ($st -ne 'Reviewed') { Put $r 'D' 'Auto'; $st = 'Auto' }
                Put $r 'I' $null; Put $r 'AA' $rd; Put $r 'AG' $rd; Put $r 'AI' $rd; Put $r 'AQ' $sdv; Put $r 'AW' ([double]((Num (V $r 'AW')) + 1))
                $stats.reopened++
            } elseif (-not $above -and $resolved -eq '') {
                if ($st -eq 'Auto') { Put $r 'D' 'Closed'; $st = 'Closed' }
                Put $r 'I' $rd; $stats.closed++
            }
            if ($st -eq 'Reviewed') { $stats.reviewedKept++; if ((Txt (V $r 'H')) -eq '') { Put $r 'H' $rd } }
            if ($above) {
                $cm = New-Comment $x $tier
                if ($st -eq 'Auto') { Put $r 'B' $cm[0]; $stats.commentsWritten++ }
                if ((Txt (V $r 'R')) -eq '') { Put $r 'R' $cm[1] }
                Put $r 'AH' $cm[1]; if ($cm[2]) { Put $r 'AO' $cm[2] }
                if ($tier -eq 1) { $stats.tier1++ } else { $stats.tier2++ }
            }
            $stats.updated++
        } elseif ($above) {
            $r = $nextRow; $nextRow++
            $cm = New-Comment $x $tier
            Put-Block $ws $r 1 @(, @($x.Mat, $cm[0], $sap, 'Auto', $rd))
            Put $r 'G' $rd; Put $r 'Q' "UV-$sap-$($x.Mat)"; Put $r 'R' $cm[1]; Put $r 'W' ([math]::Round($x.USD, 2)); Put $r 'X' ([math]::Round($x.USD, 2))
            Put $r 'Y' ([math]::Round([math]::Abs($x.USD), 2)); Put $r 'Z' $rd; Put $r 'AE' ([double]$tier); Put $r 'AF' $basis; Put $r 'AG' $rd; Put $r 'AH' $cm[1]; Put $r 'AI' $rd
            if ($cm[2]) { Put $r 'AO' $cm[2] }
            Put $r 'AQ' $sdv; Put $r 'AW' 1.0
            $stats.created++; $stats.commentsWritten++; if ($tier -eq 1) { $stats.tier1++ } else { $stats.tier2++ }
        }
    }
    # 2) current-period issues whose material has no usage lines any more -> exposure 0, close
    for ($r = 2; $r -le $last; $r++) {
        $m = Txt (V $r 'A'); $p = Txt (V $r 'C'); $st = Txt (V $r 'D')
        if ($p -eq $sap -and -not $mat.ContainsKey($m) -and (Txt (V $r 'I')) -eq '') {
            Put $r 'X' 0.0; Put $r 'E' $rd; if ($st -eq 'Auto') { Put $r 'D' 'Closed' }; Put $r 'I' $rd; $stats.closed++
        }
        # 3) any period: user set Closed -> stamp Resolved on; Reviewed -> stamp Reviewed on
        if ($st -eq 'Closed' -and (Txt (V $r 'I')) -eq '' -and $p -ne $sap) { Put $r 'I' $rd; $stats.closed++ }
        if ($st -eq 'Reviewed' -and (Txt (V $r 'H')) -eq '' -and $p -ne $sap) { Put $r 'H' $rd }
    }
    $xl.CalculateFull()
    $wb.Save()
} finally { Close-Excel $xl $wb }
$logs = Get-RootPath $Cfg.paths.logs; $null = New-Item -ItemType Directory -Force $logs
$stats | ConvertTo-Json | Set-Content (Join-Path $logs "uv_result_$yypp.json") -Encoding UTF8
Write-Host ("UV Comments: created {0}, updated {1}, closed {2}, reopened {3}; comments written {4}, Reviewed kept {5}; Tier 1 {6}, Tier 2 {7}" -f $stats.created, $stats.updated, $stats.closed, $stats.reopened, $stats.commentsWritten, $stats.reviewedKept, $stats.tier1, $stats.tier2) -ForegroundColor Green
