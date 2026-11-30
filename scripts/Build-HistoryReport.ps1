<#
.SYNOPSIS
  Builds history\Variance History.xlsx from the history sheets of the data workbook (Snapshot-History.ps1).

  Sheets
    Monthly        equipment x period (final = last snapshot of each period): Usage F/(U), Not issued, conversion variance
                   (activity actual - target), cost center spend Act vs Plan / Fcst (if the cost center report was loaded)
    Weekly         equipment x snapshot for the last -Periods periods: period-to-date Usage F/(U) and movement since the
                   previous snapshot of the same period
    By Type        equipment x variance type x period
    Top Materials  top 30 material / component lines by |Usage F/(U)| over the shown periods
    Equipment Load machine hours by cost center (rule in config\settings.json -> machineHours), hours per day, std vs
                   actual hours, efficiency, conversion USD, hours effect vs rate effect (latest period)
    Trend          line chart of Usage F/(U) by period for the biggest equipment
  Sign convention: value = Actual - Target (Plan), + = above target.
#>
[CmdletBinding()]
param([string]$DataPath, [int]$Months = 13, [int]$Periods = 3, [string]$OutFile, [datetime]$RunDate = (Get-Date).Date)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
$DataPath = Resolve-DataPath $DataPath
if (-not $OutFile) { $OutFile = Get-RootPath $Cfg.paths.historyReport }
$null = New-Item -ItemType Directory -Force (Split-Path $OutFile)
$store = Open-Store $DataPath
function V($x) { if ($null -eq $x) { return 0.0 }; return [double]$x }
function T($x) { if ($null -eq $x) { return '' }; return [string]$x }

# Rows = equipment list (VA_Equipment.InList, in list order, always shown), then cost centers outside the list
$eq = @{}; $listCC = @()
foreach ($r in @($store.Tables['VA_Equipment'] | Sort-Object SortOrder, CCTR)) { $eq[(T $r.CCTR)] = $r; if ($r.InList -eq $true) { $listCC += (T $r.CCTR) } }
function EqName($cc) { if ($eq.ContainsKey($cc)) { return (T $eq[$cc].Equipment) }; return '' }
function EqNote($cc) { if ($listCC -contains $cc) { return '' }; return 'not in equipment list' }

# month = last snapshot of each period (period-to-date data); week = every snapshot
function Last-Of([string]$table) { $ls = Get-LastSnapshots $store.Tables[$table]; return @($store.Tables[$table] | Where-Object { $ls.ContainsKey($_.YYPP) -and $_.SnapshotDate -eq $ls[$_.YYPP] }) }
function Group-Sum($rows, [string[]]$keys, [string[]]$sums) {
    $h = [ordered]@{}
    foreach ($r in $rows) {
        $k = ($keys | ForEach-Object { [string]$r.$_ }) -join [char]31
        if (-not $h.Contains($k)) { $o = [ordered]@{}; foreach ($kk in $keys) { $o[$kk] = $r.$kk }; foreach ($s in $sums) { $o[$s] = 0.0 }; $h[$k] = $o }
        foreach ($s in $sums) { $h[$k][$s] += (V $r.$s) }
    }
    return @($h.Values | ForEach-Object { [pscustomobject]$_ })
}
$uP = Group-Sum (Last-Of 'VA_Hist_Usage') @('YYPP', 'CCTR', 'VarianceType') @('UsageUSD')
$cP = Group-Sum (Last-Of 'VA_Hist_Conversion') @('YYPP', 'CCTR') @('VarUSD', 'ActualUSD')
$sP = @(Last-Of 'VA_Hist_CCTR_Spend')
$uW = Group-Sum $store.Tables['VA_Hist_Usage'] @('SnapshotDate', 'PeriodWeek', 'YYPP', 'CCTR') @('UsageUSD')
$mP = Group-Sum (Last-Of 'VA_Hist_Usage') @('YYPP', 'CCTR', 'Material', 'MaterialDesc', 'Component', 'ComponentDesc', 'VarianceType') @('UsageUSD')
$allPer = @(@($uP | ForEach-Object { T $_.YYPP }) + @($cP | ForEach-Object { T $_.YYPP }) + @($sP | ForEach-Object { T $_.YYPP }) | Sort-Object -Unique)
if ($allPer.Count -eq 0) { throw 'History tables are empty - run Snapshot-History.ps1 -Apply first.' }
$per = @($allPer | Select-Object -Last $Months)

# ---------- pivots ----------
function Pivot($rows, [scriptblock]$rowKey, [scriptblock]$colKey, [scriptblock]$val, [scriptblock]$filter = { $true }) {
    $p = @{}
    foreach ($r in $rows) { if (& $filter $r) { $k = (& $rowKey $r) + '|' + (& $colKey $r); $p[$k] = (V $p[$k]) + (& $val $r) } }
    return $p
}
$pUsage  = Pivot $uP { T $args[0].CCTR } { T $args[0].YYPP } { V $args[0].UsageUSD }
$pNotIss = Pivot $uP { T $args[0].CCTR } { T $args[0].YYPP } { V $args[0].UsageUSD } { (T $args[0].VarianceType) -eq 'Not issued' }
$pConv   = Pivot $cP { T $args[0].CCTR } { T $args[0].YYPP } { V $args[0].VarUSD }
$pSpPlan = Pivot $sP { T $args[0].CCTR } { T $args[0].YYPP } { V $args[0].VsPlan }
$pSpFc   = Pivot $sP { T $args[0].CCTR } { T $args[0].YYPP } { V $args[0].VsFcst }
$pSpAct  = Pivot $sP { T $args[0].CCTR } { T $args[0].YYPP } { V $args[0].ActAbs }

$found = @(@($uP | ForEach-Object { T $_.CCTR }) + @($cP | ForEach-Object { T $_.CCTR }) + @($sP | ForEach-Object { T $_.CCTR }) | Sort-Object -Unique)
$ccs = @($listCC) + @($found | Where-Object { $listCC -notcontains $_ })

# ---------- equipment load (machine hours) from POSumm_Order_Detail activity lines (rule: Common.ps1 Get-MachineHours) ----------
# Amounts of closed periods net to ~0 after settlement in a real ERP, so USD is shown for the latest period only.
$mhr = Get-MachineHours $store.Tables['POSumm_Order_Detail']
$pHrs = $mhr.Hrs; $pTgt = $mhr.Tgt; $pPlan = $mhr.Plan; $convA = $mhr.ConvA; $convT = $mhr.ConvT; $pOrders = $mhr.Orders
$loadPer = @($pHrs.Keys | ForEach-Object { ($_ -split '\|')[1] } | Sort-Object -Unique | Select-Object -Last $Months)
$lastP = if ($loadPer.Count) { $loadPer[-1] } else { '' }
# days covered: full month for closed periods; latest period = full days BEFORE the last snapshot date
$daysOf = @{}
foreach ($p in $loadPer) {
    $sapP = Get-SapFromYypp $p; $daysOf[$p] = Get-DaysInPeriod $sapP
    if ($p -eq $lastP) {
        $ls = Get-LastSnapshots $store.Tables['VA_Hist_Usage']
        if ($ls.ContainsKey($p)) { $daysOf[$p] = Get-DaysCovered $sapP ([datetime]$ls[$p]) }
    }
}
$pHrsDay = @{}; foreach ($k in $pHrs.Keys) { $p = ($k -split '\|')[1]; if ($daysOf.ContainsKey($p)) { $pHrsDay[$k] = $pHrs[$k] / $daysOf[$p] } }
foreach ($k in $pHrs.Keys) { $cc = ($k -split '\|')[0]; if ($ccs -notcontains $cc) { $ccs += $cc } }

# ---------- Excel ----------
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
$wb = $null
try {   # Excel is always released, also on error
$wb = $xl.Workbooks.Add()
$names = 'Monthly','Weekly','By Type','Top Materials','Equipment Load','Trend'
while ($wb.Worksheets.Count -lt $names.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
for ($i = 0; $i -lt $names.Count; $i++) { $wb.Worksheets.Item($i + 1).Name = $names[$i] }
$numFmt = '#,##0;[Red](#,##0);-'

function Put($ws, [int]$row, [int]$col, [object[][]]$data) {
    if ($data.Count -eq 0) { return }
    $nc = ($data | ForEach-Object { $_.Count } | Measure-Object -Maximum).Maximum
    $arr = New-Object 'object[,]' $data.Count, $nc
    for ($i = 0; $i -lt $data.Count; $i++) {
        for ($j = 0; $j -lt $data[$i].Count; $j++) {
            # COM cannot marshal PSObject-wrapped values (OutOfMemoryException) - pass plain .NET values only
            $x = $data[$i][$j]
            if ($null -eq $x) { continue }
            if ($x -is [System.Management.Automation.PSObject]) { $x = $x.PSObject.BaseObject }
            if ($x -is [string] -or $x -is [double] -or $x -is [int] -or $x -is [long] -or $x -is [decimal] -or $x -is [bool] -or $x -is [datetime]) { $arr[$i, $j] = $x }
            else { $arr[$i, $j] = [string]$x }
        }
    }
    $ws.Range($ws.Cells.Item($row, $col), $ws.Cells.Item($row + $data.Count - 1, $col + $nc - 1)).Value2 = $arr
}
# One block: rows = equipment, columns = $colKeys, values from pivot. Returns next free row.
function Block($ws, [int]$row, [string]$title, $pivot, [string[]]$colKeys, [string[]]$colLabels, [string]$note = '') {
    $ws.Cells.Item($row, 1).Value2 = $title; $ws.Cells.Item($row, 1).Font.Bold = $true; $ws.Cells.Item($row, 1).Font.Size = 12
    if ($note) { $ws.Cells.Item($row, 4).Value2 = $note; $ws.Cells.Item($row, 4).Font.Italic = $true }
    $data = New-Object System.Collections.Generic.List[object[]]
    $data.Add([object[]](@('CCTR', 'Equipment', 'Note') + $colLabels + @('Total')))
    $tot = New-Object double[] ($colKeys.Count + 1)
    foreach ($cc in $ccs) {
        $vals = @(); $sum = 0.0; $any = $false
        for ($j = 0; $j -lt $colKeys.Count; $j++) {
            $k = "$cc|$($colKeys[$j])"
            if ($pivot.ContainsKey($k)) { $v = [math]::Round($pivot[$k], 0); $any = $true } else { $v = $null }
            $vals += $v; if ($null -ne $v) { $sum += $v; $tot[$j] += $v }
        }
        if (-not $any -and $listCC -notcontains $cc) { continue }   # list equipment always shown
        $tot[$colKeys.Count] += $sum
        $data.Add([object[]](@($cc, (EqName $cc), (EqNote $cc)) + $vals + @($sum)))
    }
    $data.Add([object[]](@('Total', '', '') + @($tot | ForEach-Object { $_ })))
    Put $ws ($row + 1) 1 $data.ToArray()
    $last = $row + $data.Count
    $hdr = $ws.Range($ws.Cells.Item($row + 1, 1), $ws.Cells.Item($row + 1, $colKeys.Count + 4)); $hdr.Font.Bold = $true; $hdr.Interior.Color = 0xEFE6DD
    $ws.Range($ws.Cells.Item($last, 1), $ws.Cells.Item($last, $colKeys.Count + 4)).Font.Bold = $true
    $ws.Range($ws.Cells.Item($row + 2, 4), $ws.Cells.Item($last, $colKeys.Count + 4)).NumberFormat = $numFmt
    return $last + 2
}

# Monthly
$ws = $wb.Worksheets.Item('Monthly')
$ws.Cells.Item(1, 1).Value2 = "Variance history by equipment - monthly (last snapshot of each period). Built $(Get-Date -Format 'yyyy-MM-dd HH:mm'). + = actual above target / plan"
$r = 3
$r = Block $ws $r 'Usage F/(U), USD - material usage variance (Details logic), by equipment of the order' $pUsage $per $per
$r = Block $ws $r 'Not issued, USD (planned component without goods issue)' $pNotIss $per $per
$r = Block $ws $r 'Conversion variance, USD - activity actual - target (labor, overhead, utilities, depreciation)' $pConv $per $per
if ($sP.Count -gt 0) {
    $r = Block $ws $r 'Cost center spend - Act Abs, USD' $pSpAct $per $per
    $r = Block $ws $r 'Cost center spend - vs RF0 (Act - Plan), USD' $pSpPlan $per $per
    $r = Block $ws $r 'Cost center spend - vs Fcst (Act - Fcst), USD' $pSpFc $per $per
}
$ws.Columns.Item(2).ColumnWidth = 30; $ws.Columns.Item(1).ColumnWidth = 9; $ws.Columns.Item(3).ColumnWidth = 12
$ws.Range($ws.Cells.Item(1, 4), $ws.Cells.Item(1, $per.Count + 4)).EntireColumn.ColumnWidth = 12

# Weekly
$ws = $wb.Worksheets.Item('Weekly')
$wPer = @($per | Select-Object -Last $Periods)
$snaps = @($uW | Where-Object { $wPer -contains (T $_.YYPP) } | ForEach-Object { '{0}|{1:yyyy-MM-dd}|{2}' -f (T $_.YYPP), ([datetime]$_.SnapshotDate), (T $_.PeriodWeek) } | Sort-Object -Unique)
$colKeys = @($snaps | ForEach-Object { ($_ -split '\|')[0] + '|' + ($_ -split '\|')[1] })
$colLabels = @($snaps | ForEach-Object { $p = $_ -split '\|'; "$($p[0]) W$($p[2]) $($p[1].Substring(5))" })
$pPTD = Pivot $uW { T $args[0].CCTR } { '{0}|{1:yyyy-MM-dd}' -f (T $args[0].YYPP), ([datetime]$args[0].SnapshotDate) } { V $args[0].UsageUSD }
$pMove = @{}
foreach ($cc in $ccs) {
    $prevPer = ''; $prev = 0.0
    foreach ($ck in $colKeys) {
        $p = ($ck -split '\|')[0]; if ($p -ne $prevPer) { $prev = 0.0; $prevPer = $p }
        $k = "$cc|$ck"; $cur = V $pPTD[$k]
        if ($pPTD.ContainsKey($k) -or $prev -ne 0) { $pMove[$k] = $cur - $prev }
        $prev = $cur
    }
}
$ws.Cells.Item(1, 1).Value2 = "Weekly snapshots, last $Periods periods. Column = period, week of period, snapshot date. SAP data is period-to-date."
$r = 3
$r = Block $ws $r 'Usage F/(U) period-to-date, USD' $pPTD $colKeys $colLabels
$r = Block $ws $r 'Weekly movement (change since previous snapshot of the same period), USD' $pMove $colKeys $colLabels 'Total column of this block = period-to-date of the last snapshot summed over periods'
$ws.Columns.Item(2).ColumnWidth = 30; $ws.Range($ws.Cells.Item(1, 4), $ws.Cells.Item(1, $colKeys.Count + 4)).EntireColumn.ColumnWidth = 14

# By Type
$ws = $wb.Worksheets.Item('By Type')
$types = 'Usage', 'Not issued', 'Substitution / unplanned', 'No plan - target by BOM'
$ws.Cells.Item(1, 1).Value2 = 'Usage F/(U) by equipment and variance type, USD (monthly, last snapshot)'
$r = 3
foreach ($t in $types) {
    $flt = [scriptblock]::Create("(T `$args[0].VarianceType) -eq '$t'")
    $pv = Pivot $uP { T $args[0].CCTR } { T $args[0].YYPP } { V $args[0].UsageUSD } $flt
    $r = Block $ws $r $t $pv $per $per
}
$ws.Columns.Item(2).ColumnWidth = 30

# Top Materials
$ws = $wb.Worksheets.Item('Top Materials')
$agg = @{}
foreach ($m in $mP) {
    if ($per -notcontains (T $m.YYPP)) { continue }
    $k = (T $m.CCTR) + '|' + (T $m.Material) + '|' + (T $m.Component)
    if (-not $agg.ContainsKey($k)) { $agg[$k] = @{ cc = (T $m.CCTR); mat = (T $m.Material); md = (T $m.MaterialDesc); comp = (T $m.Component); cd = (T $m.ComponentDesc); p = @{}; tot = 0.0 } }
    $a = $agg[$k]; $a.p[(T $m.YYPP)] = (V $a.p[(T $m.YYPP)]) + (V $m.UsageUSD); $a.tot += (V $m.UsageUSD)
}
$data = New-Object System.Collections.Generic.List[object[]]
$data.Add([object[]](@('CCTR', 'Equipment', 'Material', 'Material Description', 'Component', 'Component Description') + $per + @('Total')))
foreach ($a in ($agg.Values | Sort-Object { [math]::Abs($_.tot) } -Descending | Select-Object -First 30)) {
    $vals = @($per | ForEach-Object { if ($a.p.ContainsKey($_)) { [math]::Round($a.p[$_], 0) } else { $null } })
    $data.Add([object[]](@($a.cc, (EqName $a.cc), $a.mat, $a.md, $a.comp, $a.cd) + $vals + @([math]::Round($a.tot, 0))))
}
$ws.Cells.Item(1, 1).Value2 = 'Top 30 material / component lines by |Usage F/(U)| over the shown periods, USD'
Put $ws 3 1 $data.ToArray()
$ws.Range($ws.Cells.Item(3, 1), $ws.Cells.Item(3, $per.Count + 7)).Font.Bold = $true
$ws.Range($ws.Cells.Item(4, 7), $ws.Cells.Item($data.Count + 3, $per.Count + 7)).NumberFormat = $numFmt
$ws.Columns.Item(2).ColumnWidth = 24; $ws.Columns.Item(4).ColumnWidth = 34; $ws.Columns.Item(6).ColumnWidth = 34

# Equipment Load
$ws = $wb.Worksheets.Item('Equipment Load')
$ws.Cells.Item(1, 1).Value2 = "Equipment load - machine hours by cost center (activity lines; rule A single machine-hour activity, rule B paired activities, see config\settings.json). Latest period $lastP = period-to-date, $($daysOf[$lastP]) days."
if ($loadPer.Count) {
    $lbl = @($loadPer | ForEach-Object { "$_ ($($daysOf[$_])d)" })
    $r = 3
    $r = Block $ws $r 'Machine hours, actual' $pHrs $loadPer $lbl
    $r = Block $ws $r 'Machine hours per calendar day (actual / days covered) - comparable across periods' $pHrsDay $loadPer $lbl 'Total column = sum of daily rates (ignore)'
    # excluded activities (machineHours.exclude) are not idle time and are not shown
    # latest period detail
    $ws.Cells.Item($r, 1).Value2 = "Latest period $lastP - load vs standard and plan, conversion cost"; $ws.Cells.Item($r, 1).Font.Bold = $true; $ws.Cells.Item($r, 1).Font.Size = 12
    $det = New-Object System.Collections.Generic.List[object[]]
    $det.Add([object[]]@('CCTR', 'Equipment', 'Note', 'Orders with hours', 'Actual hrs', 'Std hrs for output', 'Plan hrs (orders)', 'Hrs per day', 'Efficiency % (std/actual)', 'Actual % of plan', 'Conversion actual USD', 'Conversion target USD', 'Conversion var USD', 'Actual USD per hr', 'Usage F/(U) USD', 'Usage USD per hr', 'Std rate USD per hr', 'Hours effect USD', 'Rate effect USD'))
    $tot = @(0.0) * 16
    foreach ($cc in $ccs) {
        $k = "$cc|$lastP"; $a = V $pHrs[$k]; $t = V $pTgt[$k]; $pl = V $pPlan[$k]; $ca = V $convA[$k]; $ct = V $convT[$k]; $u = V $pUsage[$k]; $o = [int]$pOrders[$k]
        # conversion variance = hours effect (actual - std hours) x std rate  +  rate effect (the rest: rate/spending, incl. orders without standard)
        $sr = if ($t -gt 0) { $ct / $t } else { 0.0 }; $he = [math]::Round(($a - $t) * $sr, 0); $re = [math]::Round($ca - $ct, 0) - $he
        if ($a -eq 0 -and $pl -eq 0 -and $ca -eq 0 -and $listCC -notcontains $cc) { continue }
        $det.Add([object[]]@($cc, (EqName $cc), (EqNote $cc), $o, [math]::Round($a, 1), [math]::Round($t, 1), [math]::Round($pl, 1), [math]::Round($a / $daysOf[$lastP], 1),
            $(if ($a) { [math]::Round($t / $a, 3) } else { $null }), $(if ($pl) { [math]::Round($a / $pl, 3) } else { $null }),
            [math]::Round($ca, 0), [math]::Round($ct, 0), [math]::Round($ca - $ct, 0), $(if ($a) { [math]::Round($ca / $a, 0) } else { $null }),
            [math]::Round($u, 0), $(if ($a) { [math]::Round($u / $a, 0) } else { $null }), $(if ($t -gt 0) { [math]::Round($sr, 0) } else { $null }), $he, $re))
        # totals are sums of the DISPLAYED (rounded) values, so the visible Total equals the sum of the visible rows
        $vals = @($o, [math]::Round($a, 1), [math]::Round($t, 1), [math]::Round($pl, 1), 0, 0, 0, [math]::Round($ca, 0), [math]::Round($ct, 0), [math]::Round($ca - $ct, 0), 0, [math]::Round($u, 0), 0, 0, $he, $re); for ($j = 0; $j -lt 16; $j++) { $tot[$j] += $vals[$j] }
    }
    $det.Add([object[]]@('Total', '', '', [int]$tot[0], [math]::Round($tot[1], 1), [math]::Round($tot[2], 1), [math]::Round($tot[3], 1), [math]::Round($tot[1] / $daysOf[$lastP], 1),
        $(if ($tot[1]) { [math]::Round($tot[2] / $tot[1], 3) } else { $null }), $(if ($tot[3]) { [math]::Round($tot[1] / $tot[3], 3) } else { $null }),
        [math]::Round($tot[7], 0), [math]::Round($tot[8], 0), [math]::Round($tot[9], 0), $(if ($tot[1]) { [math]::Round($tot[7] / $tot[1], 0) } else { $null }), [math]::Round($tot[11], 0), $(if ($tot[1]) { [math]::Round($tot[11] / $tot[1], 0) } else { $null }), $(if ($tot[2]) { [math]::Round($tot[8] / $tot[2], 0) } else { $null }), $tot[14], $tot[15]))
    Put $ws ($r + 1) 1 $det.ToArray()
    $last = $r + $det.Count
    $hdr = $ws.Range($ws.Cells.Item($r + 1, 1), $ws.Cells.Item($r + 1, 19)); $hdr.Font.Bold = $true; $hdr.Interior.Color = 0xEFE6DD; $hdr.WrapText = $true
    $ws.Range($ws.Cells.Item($last, 1), $ws.Cells.Item($last, 19)).Font.Bold = $true
    $ws.Range($ws.Cells.Item($r + 2, 4), $ws.Cells.Item($last, 8)).NumberFormat = '#,##0.0'
    $ws.Range($ws.Cells.Item($r + 2, 9), $ws.Cells.Item($last, 10)).NumberFormat = '0%'
    $ws.Range($ws.Cells.Item($r + 2, 11), $ws.Cells.Item($last, 19)).NumberFormat = $numFmt
    $n = $last + 2
    foreach ($line in @(
        'Notes: Std hrs for output = SAP target quantity of the activity (standard hours for the quantity actually produced). Plan hrs = planned hours of the orders (whole order, incl. not yet produced).',
        'Efficiency below 100% = more machine hours than standard for the output (slow run, rework, downtime booked to the order). Hours per day is not % utilization: a cost center can hold several units and no capacity data is loaded.',
        'Conversion USD and Usage USD only for the latest (open) period: in a real ERP closed periods are settled and net to ~0 in the export.',
        'Hours effect = (actual - std hours) x std rate (target USD / std hours): extra machine time. Rate effect = conversion variance - hours effect: cost per hour vs standard; for orders without a standard (std hrs 0) the whole variance is rate effect.')) { $ws.Cells.Item($n, 1).Value2 = $line; $ws.Cells.Item($n, 1).Font.Italic = $true; $n++ }
}
$ws.Columns.Item(2).ColumnWidth = 24; $ws.Range($ws.Cells.Item(1, 4), $ws.Cells.Item(1, 18)).EntireColumn.ColumnWidth = 12

# Trend chart: top 8 equipment by |usage| over the shown periods
$ws = $wb.Worksheets.Item('Trend')
try {
    $top = @($ccs | Sort-Object { $c = $_; -[math]::Abs((($per | ForEach-Object { V $pUsage["$c|$_"] }) | Measure-Object -Sum).Sum) } | Select-Object -First 8)
    $data = New-Object System.Collections.Generic.List[object[]]
    $data.Add([object[]](@('Period') + @($top | ForEach-Object { "$_ $(EqName $_)" })))
    foreach ($p in $per) { $data.Add([object[]](@("'$p") + @($top | ForEach-Object { [math]::Round((V $pUsage["$_|$p"]), 0) }))) }
    Put $ws 1 1 $data.ToArray()
    $co = $ws.ChartObjects().Add(20, 20 + 15 * ($per.Count + 2), 900, 380)
    $co.Chart.ChartType = 4   # xlLine
    $co.Chart.SetSourceData($ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($per.Count + 1, $top.Count + 1)))
    $co.Chart.HasTitle = $true; $co.Chart.ChartTitle.Text = 'Usage F/(U) by equipment, USD per period'
} catch { Write-Host "Chart skipped: $($_.Exception.Message)" -ForegroundColor Yellow }

foreach ($n in 'Monthly','Weekly','By Type') {
    $w = $wb.Worksheets.Item($n); $w.Activate(); $xl.ActiveWindow.SplitRow = 0; $xl.ActiveWindow.SplitColumn = 3; $xl.ActiveWindow.FreezePanes = $true
}
$wb.Worksheets.Item('Monthly').Activate()
try { $wb.SaveAs($OutFile, 51) } catch { $OutFile = $OutFile -replace '\.xlsx$', (' ' + (Get-Date -Format 'yyyyMMdd-HHmm') + '.xlsx'); $wb.SaveAs($OutFile, 51) }
}
finally {
    if ($wb) { $wb.Close($false) }
    $xl.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl); [GC]::Collect()
}
Write-Host "Report: $OutFile  (periods: $($per -join ', '))" -ForegroundColor Green
