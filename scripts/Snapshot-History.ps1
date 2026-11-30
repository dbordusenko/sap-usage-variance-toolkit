<#
.SYNOPSIS
  Saves a dated snapshot of the variance analysis into Access history tables (by period, week and equipment).

.DESCRIPTION
  Sources (ACE OLEDB, Excel is not opened - save the recalculated workbook first):
    'Details'                      usage variance per order x component (results of the workbook formulas)
    'Process Order Sum with Order' activity lines (Component Cost Center = equipment): conversion actual vs target,
                                   order -> equipment link
    'Report Pivot' B2              fiscal period
    optional -CctrReport           xlsx with a header row Period | Plant | CCTR | Description | Act Abs | Plan Abs | Fcst Abs

  Equipment of an order = cost center with the largest actual activity amount on that order; the order's material
  variance is attributed to it. Equipment list = config\settings.json (equipment[]); cost centers outside the list are
  stored with InList = False and shown separately in the reports.
  Tables: VA_Hist_Usage, VA_Hist_Conversion, VA_Hist_CCTR_Spend, VA_Equipment (+ queries qVA_*, recreated every run).
  A rerun with the same snapshot date and period replaces that snapshot. Snapshots are period-to-date.

.EXAMPLE
  .\scripts\Snapshot-History.ps1                                  # dry run
  .\scripts\Snapshot-History.ps1 -SnapshotDate 2026-12-31 -CctrReport '.\inputs\CCTR 2703.xlsx' -Apply
#>
[CmdletBinding()]
param([string]$ExcelPath, [string]$AccessPath, [string]$CctrReport, [datetime]$SnapshotDate = (Get-Date).Date, [string]$Plant, [switch]$Apply)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
if (-not $Plant) { $Plant = [string]$Cfg.plant }
$SnapshotDate = $SnapshotDate.Date
$ExcelPath = Resolve-WorkbookPath $ExcelPath
$AccessPath = Resolve-DatabasePath $AccessPath
$EquipmentList = [ordered]@{}; foreach ($e in $Cfg.equipment) { $EquipmentList[[string]$e.cctr] = [string]$e.name }
Write-Host "Excel   : $ExcelPath`nAccess  : $AccessPath"
if ($CctrReport) { $CctrReport = (Resolve-Path $CctrReport).Path; Write-Host "CCTR rpt: $CctrReport" }
Write-Host ("Snapshot: {0:yyyy-MM-dd}   Mode: {1}" -f $SnapshotDate, $(if ($Apply) { 'APPLY' } else { 'DRY RUN (add -Apply to save)' })) -ForegroundColor Cyan

function Header-Index($row) { $h = @{}; for ($i = 0; $i -lt $row.ItemArray.Count; $i++) { $k = Norm (Txt $row[$i]); if ($k -ne '' -and -not $h.ContainsKey($k)) { $h[$k] = $i } }; return $h }
function Need($h, [string]$name, [string]$where) { $k = Norm $name; if (-not $h.ContainsKey($k)) { throw "Column '$name' not found in $where" }; return $h[$k] }

$xc = Open-ExcelData $ExcelPath
$top = Query $xc "SELECT * FROM [Report Pivot`$A1:B3]"
$sap = Txt $top.Rows[1][1]
if ($sap -notmatch '^\d{7}$') { throw "'Report Pivot'!B2 = '$sap' - run Refresh-Workbook.ps1 first." }
$yypp = Get-Yypp $sap
$periodStart = Get-PeriodStart $sap
$periodWeek = [int][math]::Floor(($SnapshotDate - $periodStart).TotalDays / 7) + 1
$weekStart = $SnapshotDate.AddDays(-(([int]$SnapshotDate.DayOfWeek + 6) % 7))
Write-Host "Period  : $sap (YYPP $yypp), starts $(DStr $periodStart), week $periodWeek of period, week starting $(DStr $weekStart)"
if ($periodWeek -lt 1) { throw "SnapshotDate is before the start of period $sap." }

# ---------- order -> equipment, conversion cost ----------
$od = Query $xc "SELECT * FROM [Process Order Sum with Order`$A5:BZ1048576]"
$h = Header-Index $od.Rows[0]; $w = 'Process Order Sum with Order'
$iOrd = Need $h 'Order' $w; $iCC = Need $h 'Component Cost Center Code' $w; $iCCd = Need $h 'Component Cost Center Description' $w
$iAT = Need $h 'Component Activity Type Code' $w; $iATd = Need $h 'Component Activity Type Description' $w
$iAct = Need $h 'Actual Amount USD' $w; $iTgt = Need $h 'Target Amount USD' $w; $iTime = Need $h 'Actual Time' $w
$ordCC = @{}; $ccName = @{}; $conv = @{}
for ($r = 1; $r -lt $od.Rows.Count; $r++) {
    $row = $od.Rows[$r]
    if ((Txt $row[0]) -eq 'Grand Total') { break }
    $cc = Cc6 $row[$iCC]; if ($cc -eq '') { continue }
    $o = Ord7 $row[$iOrd]; $a = Num $row[$iAct]; $t = Num $row[$iTgt]
    if (-not $ccName.ContainsKey($cc)) { $ccName[$cc] = Txt $row[$iCCd] }
    if (-not $ordCC.ContainsKey($o)) { $ordCC[$o] = @{} }
    if (-not $ordCC[$o].ContainsKey($cc)) { $ordCC[$o][$cc] = @(0.0, 0.0) }
    $ordCC[$o][$cc][0] += $a; $ordCC[$o][$cc][1] += $t
    $at = Txt $row[$iAT]; $k = "$cc|$at"
    if (-not $conv.ContainsKey($k)) { $conv[$k] = [pscustomobject]@{ CCTR = $cc; AT = $at; ATd = (Txt $row[$iATd]); Orders = @{}; Time = 0.0; Act = 0.0; Tgt = 0.0 } }
    $x = $conv[$k]; $x.Orders[$o] = 1; $x.Time += (Num $row[$iTime]); $x.Act += $a; $x.Tgt += $t
}
$primary = @{}
foreach ($o in $ordCC.Keys) { $primary[$o] = ($ordCC[$o].GetEnumerator() | Sort-Object @{e = { $_.Value[0] }; Descending = $true }, @{e = { $_.Value[1] }; Descending = $true }, @{e = { $_.Key } } | Select-Object -First 1).Key }
Write-Host ("Orders with equipment: {0}; equipment: {1}; conversion lines: {2}" -f $primary.Count, $ccName.Count, $conv.Count)

# ---------- usage variance from Details ----------
$det = Query $xc "SELECT * FROM [Details`$A1:U100000]"
$h = Header-Index $det.Rows[0]; $cols = @{}
foreach ($n in 'Product Family Code', 'Material Code', 'Material Description', 'Order', 'Component Material Code', 'Component Material Description',
    'Actual Quantity', 'Target Quantity', 'Target CPU', 'Usage Var Qty F/(U)', 'Usage F/(U)', 'Variance Type', 'Flag') { $cols[$n] = Need $h $n 'Details' }
$usage = New-Object System.Collections.Generic.List[object]; $noEquip = 0; $sumUsage = 0.0
for ($r = 1; $r -lt $det.Rows.Count; $r++) {
    $row = $det.Rows[$r]
    $vt = Txt $row[$cols['Variance Type']]; if ($vt -eq '' -or $vt -match '^#') { continue }
    $o = Ord7 $row[$cols['Order']]
    $cc = if ($primary.ContainsKey($o)) { $primary[$o] } else { $noEquip++; 'N/A' }
    $u = Num $row[$cols['Usage F/(U)']]; $sumUsage += $u
    $usage.Add([pscustomobject]@{ CCTR = $cc; PF = Txt $row[$cols['Product Family Code']]; Mat = Txt $row[$cols['Material Code']]; MatD = Txt $row[$cols['Material Description']]
        Ord = $o; Comp = Txt $row[$cols['Component Material Code']]; CompD = Txt $row[$cols['Component Material Description']]; VT = $vt
        AQ = Num $row[$cols['Actual Quantity']]; TQ = Num $row[$cols['Target Quantity']]; CPU = Num $row[$cols['Target CPU']]
        UQ = Num $row[$cols['Usage Var Qty F/(U)']]; USD = $u; Flag = Txt $row[$cols['Flag']] })
}
Write-Host ("Usage lines: {0}; Usage F/(U) total {1:N0}; lines without equipment: {2}" -f $usage.Count, $sumUsage, $noEquip)
if ($usage.Count -eq 0) { throw "No classified lines in 'Details' - run Refresh-Workbook.ps1 (recalculate and save) and rerun." }
$xc.Close()

# ---------- cost center report (optional) ----------
$spend = New-Object System.Collections.Generic.List[object]
if ($CctrReport) {
    $rc = Open-ExcelData $CctrReport
    $sheets = $rc.GetOleDbSchemaTable([System.Data.OleDb.OleDbSchemaGuid]::Tables, $null) | Where-Object { $_.TABLE_NAME -match '\$''?$' }
    foreach ($s in $sheets) {
        $t = Query $rc "SELECT * FROM [$($s.TABLE_NAME.Trim("'"))]"
        $hr = -1
        for ($i = 0; $i -lt [math]::Min(30, $t.Rows.Count); $i++) { $hx = Header-Index $t.Rows[$i]; if ($hx.ContainsKey('cctr') -and $hx.ContainsKey('actabs')) { $hr = $i; break } }
        if ($hr -lt 0) { continue }
        $hx = Header-Index $t.Rows[$hr]
        $iP = if ($hx.ContainsKey('period')) { $hx['period'] } else { -1 }; $iPl = if ($hx.ContainsKey('plant')) { $hx['plant'] } else { -1 }
        $iD = if ($hx.ContainsKey('description')) { $hx['description'] } else { -1 }; $iF = if ($hx.ContainsKey('fcstabs')) { $hx['fcstabs'] } else { -1 }
        $skipPlant = 0; $skipPer = @{}
        for ($i = $hr + 1; $i -lt $t.Rows.Count; $i++) {
            $row = $t.Rows[$i]; $cc = Txt $row[$hx['cctr']]
            if ($cc -notmatch '^\d+$') { continue }
            if ($iPl -ge 0) { $pl = Txt $row[$iPl]; if ($pl -ne '' -and $pl -notmatch "^0*$Plant(\D|$)") { $skipPlant++; continue } }
            $per = if ($iP -ge 0) { Txt $row[$iP] } else { $yypp }
            if ($per -match '^\d{7}$') { $per = Get-Yypp $per }
            if ($per -eq '') { $per = $yypp }
            if ($per -notmatch '^\d{4}$') { throw "CCTR report row $($i + 1): period '$per' not recognised (expected YYPP like $yypp or YYYYPPP like $sap)." }
            if ($per -ne $yypp) { $skipPer[$per] = 1 + [int]$skipPer[$per]; continue }
            $act = Num $row[$hx['actabs']]; $plan = Num $row[$hx['planabs']]; $fc = if ($iF -ge 0) { Num $row[$iF] } else { 0.0 }
            $spend.Add([pscustomobject]@{ YYPP = $per; Plant = $(if ($iPl -ge 0) { Txt $row[$iPl] } else { '' }); CCTR = (Cc6 $cc); Desc = $(if ($iD -ge 0) { Txt $row[$iD] } else { '' }); Act = $act; Plan = $plan; Fcst = $fc })
        }
        if ($skipPlant) { Write-Host "CCTR report: skipped $skipPlant rows of other plants (kept plant $Plant)" -ForegroundColor Yellow }
        if ($skipPer.Count) { Write-Host ("CCTR report: skipped rows of other periods (kept {0}): {1}" -f $yypp, (($skipPer.GetEnumerator() | Sort-Object Key | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ', ')) -ForegroundColor Yellow }
        $dup = @($spend | Group-Object CCTR | Where-Object Count -gt 1 | ForEach-Object Name)
        if ($dup) { throw "CCTR report: cost center(s) appear more than once for period ${yypp}: $($dup -join ', ')." }
        Write-Host ("CCTR report sheet '{0}': {1} cost centers, Act {2:N0}, Plan {3:N0}, Fcst {4:N0}" -f $s.TABLE_NAME, $spend.Count, ($spend | Measure-Object Act -Sum).Sum, ($spend | Measure-Object Plan -Sum).Sum, ($spend | Measure-Object Fcst -Sum).Sum)
        break
    }
    $rc.Close()
    if ($spend.Count -eq 0) { throw "No rows for plant $Plant and period $yypp found in $CctrReport." }
}

# ---------- preview by equipment ----------
$names = @{}; foreach ($k in $ccName.Keys) { $names[$k] = $ccName[$k] }; foreach ($s in $spend) { if ($s.Desc) { $names[$s.CCTR] = $s.Desc } }
foreach ($k in $EquipmentList.Keys) { $names[$k] = $EquipmentList[$k] }
$outside = @($names.Keys | Where-Object { -not $EquipmentList.Contains($_) } | Sort-Object)
if ($outside) { Write-Host ("Cost centers NOT in the equipment list (shown separately): " + (($outside | ForEach-Object { "$_ $($names[$_])" }) -join ', ')) -ForegroundColor Yellow }
Write-Host "`nUsage F/(U) by equipment (period-to-date):"
$usage | Group-Object CCTR | ForEach-Object {
    [pscustomobject]@{ CCTR = $_.Name; Equipment = $names[$_.Name]
        Usage = [math]::Round((($_.Group | Where-Object VT -eq 'Usage' | Measure-Object USD -Sum).Sum), 0)
        NotIssued = [math]::Round((($_.Group | Where-Object VT -eq 'Not issued' | Measure-Object USD -Sum).Sum), 0)
        Substitution = [math]::Round((($_.Group | Where-Object VT -like 'Substitution*' | Measure-Object USD -Sum).Sum), 0)
        NoPlan = [math]::Round((($_.Group | Where-Object VT -like 'No plan*' | Measure-Object USD -Sum).Sum), 0)
        Total = [math]::Round((($_.Group | Measure-Object USD -Sum).Sum), 0) }
} | Sort-Object Total | Format-Table -AutoSize | Out-String | Write-Host
if (-not $Apply) { Write-Host 'Dry run - nothing saved.' -ForegroundColor Yellow; return }

# ---------- write to Access ----------
$ac = Open-Access $AccessPath
Ensure-Tables $ac @('VA_Equipment', 'VA_Hist_Usage', 'VA_Hist_Conversion', 'VA_Hist_CCTR_Spend')
$views = [ordered]@{
    qVA_LastSnap_Usage  = 'SELECT YYPP, MAX(SnapshotDate) AS LastSnap FROM VA_Hist_Usage GROUP BY YYPP'
    qVA_LastSnap_Conv   = 'SELECT YYPP, MAX(SnapshotDate) AS LastSnap FROM VA_Hist_Conversion GROUP BY YYPP'
    qVA_LastSnap_Spend  = 'SELECT YYPP, MAX(SnapshotDate) AS LastSnap FROM VA_Hist_CCTR_Spend GROUP BY YYPP'
    qVA_Usage_Period    = 'SELECT u.YYPP, u.CCTR, e.Equipment, e.InList, u.VarianceType, SUM(u.UsageUSD) AS UsageUSD, COUNT(*) AS Lines FROM (VA_Hist_Usage AS u INNER JOIN qVA_LastSnap_Usage AS l ON (u.YYPP = l.YYPP) AND (u.SnapshotDate = l.LastSnap)) LEFT JOIN VA_Equipment AS e ON u.CCTR = e.CCTR GROUP BY u.YYPP, u.CCTR, e.Equipment, e.InList, u.VarianceType'
    qVA_Usage_Week      = 'SELECT u.SnapshotDate, u.WeekStart, u.PeriodWeek, u.YYPP, u.CCTR, e.Equipment, e.InList, u.VarianceType, SUM(u.UsageUSD) AS UsageUSD FROM VA_Hist_Usage AS u LEFT JOIN VA_Equipment AS e ON u.CCTR = e.CCTR GROUP BY u.SnapshotDate, u.WeekStart, u.PeriodWeek, u.YYPP, u.CCTR, e.Equipment, e.InList, u.VarianceType'
    qVA_Material_Period = 'SELECT u.YYPP, u.CCTR, u.Material, u.MaterialDesc, u.Component, u.ComponentDesc, u.VarianceType, SUM(u.UsageUSD) AS UsageUSD, SUM(u.UsageQty) AS UsageQty FROM VA_Hist_Usage AS u INNER JOIN qVA_LastSnap_Usage AS l ON (u.YYPP = l.YYPP) AND (u.SnapshotDate = l.LastSnap) GROUP BY u.YYPP, u.CCTR, u.Material, u.MaterialDesc, u.Component, u.ComponentDesc, u.VarianceType'
    qVA_Conv_Period     = 'SELECT c.YYPP, c.CCTR, e.Equipment, e.InList, c.ActivityType, c.ActivityDesc, SUM(c.ActualUSD) AS ActualUSD, SUM(c.TargetUSD) AS TargetUSD, SUM(c.VarUSD) AS VarUSD, SUM(c.ActualTime) AS ActualTime FROM (VA_Hist_Conversion AS c INNER JOIN qVA_LastSnap_Conv AS l ON (c.YYPP = l.YYPP) AND (c.SnapshotDate = l.LastSnap)) LEFT JOIN VA_Equipment AS e ON c.CCTR = e.CCTR GROUP BY c.YYPP, c.CCTR, e.Equipment, e.InList, c.ActivityType, c.ActivityDesc'
    qVA_Conv_Week       = 'SELECT c.SnapshotDate, c.WeekStart, c.PeriodWeek, c.YYPP, c.CCTR, e.Equipment, SUM(c.ActualUSD) AS ActualUSD, SUM(c.TargetUSD) AS TargetUSD, SUM(c.VarUSD) AS VarUSD FROM VA_Hist_Conversion AS c LEFT JOIN VA_Equipment AS e ON c.CCTR = e.CCTR GROUP BY c.SnapshotDate, c.WeekStart, c.PeriodWeek, c.YYPP, c.CCTR, e.Equipment'
    qVA_Spend_Period    = 'SELECT s.YYPP, s.CCTR, s.Description, e.InList, s.ActAbs, s.PlanAbs, s.FcstAbs, s.VsPlan, s.VsFcst FROM (VA_Hist_CCTR_Spend AS s INNER JOIN qVA_LastSnap_Spend AS l ON (s.YYPP = l.YYPP) AND (s.SnapshotDate = l.LastSnap)) LEFT JOIN VA_Equipment AS e ON s.CCTR = e.CCTR'
}
$viewNames = @($views.Keys)
for ($j = $viewNames.Count - 1; $j -ge 0; $j--) { $v = $viewNames[$j]; if (Has-Table $ac $v) { try { [void](Exec $ac "DROP VIEW $v") } catch { [void](Exec $ac "DROP TABLE [$v]") } } }
foreach ($v in $viewNames) { [void](Exec $ac "CREATE VIEW $v AS $($views[$v])") }
Write-Host "Queries refreshed: $($viewNames -join ', ')"

$tx = $ac.BeginTransaction()
try {
    $known = @{}; foreach ($r in (Query $ac 'SELECT CCTR FROM VA_Equipment' $tx).Rows) { $known[(Txt $r.CCTR)] = 1 }
    $ins = New-Cmd $ac 'INSERT INTO VA_Equipment (CCTR, Equipment, InList, SortOrder) VALUES (?, ?, ?, ?)' @($TW, $TW, $TB, $TS) $tx
    $newEq = 0; $i = 0
    foreach ($cc in @($EquipmentList.Keys) + $outside) { $i++; if ($known.ContainsKey($cc)) { continue }; [void](Invoke-Cmd $ins @($cc, (Cut $names[$cc] 80), $EquipmentList.Contains($cc), $i)); $newEq++ }
    foreach ($t in 'VA_Hist_Usage', 'VA_Hist_Conversion') { $del = New-Cmd $ac "DELETE FROM $t WHERE SnapshotDate = ? AND YYPP = ?" @($TD, $TW) $tx; [void](Invoke-Cmd $del @($SnapshotDate, $yypp)) }
    $ins = New-Cmd $ac 'INSERT INTO VA_Hist_Usage (SnapshotDate, WeekStart, PeriodWeek, SapPeriod, YYPP, CCTR, ProductFamily, Material, MaterialDesc, OrderNo, Component, ComponentDesc, VarianceType, ActQty, TgtQty, TargetCPU, UsageQty, UsageUSD, Flag) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)' @($TD, $TD, $TS, $TW, $TW, $TW, $TW, $TW, $TW, $TW, $TW, $TW, $TW, $TF, $TF, $TF, $TF, $TF, $TW) $tx
    foreach ($u in $usage) { [void](Invoke-Cmd $ins @($SnapshotDate, $weekStart, $periodWeek, $sap, $yypp, $u.CCTR, (Cut $u.PF 20), (Cut $u.Mat 20), (Cut $u.MatD 120), $u.Ord, (Cut $u.Comp 20), (Cut $u.CompD 120), (Cut $u.VT 40), $u.AQ, $u.TQ, $u.CPU, $u.UQ, $u.USD, (Cut $u.Flag 20))) }
    $ins = New-Cmd $ac 'INSERT INTO VA_Hist_Conversion (SnapshotDate, WeekStart, PeriodWeek, SapPeriod, YYPP, CCTR, ActivityType, ActivityDesc, Orders, ActualTime, ActualUSD, TargetUSD, VarUSD) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)' @($TD, $TD, $TS, $TW, $TW, $TW, $TW, $TW, $TI, $TF, $TF, $TF, $TF) $tx
    foreach ($x in $conv.Values) { [void](Invoke-Cmd $ins @($SnapshotDate, $weekStart, $periodWeek, $sap, $yypp, $x.CCTR, (Cut $x.AT 20), (Cut $x.ATd 80), $x.Orders.Count, $x.Time, $x.Act, $x.Tgt, ($x.Act - $x.Tgt))) }
    if ($spend.Count -gt 0) {
        $del = New-Cmd $ac 'DELETE FROM VA_Hist_CCTR_Spend WHERE SnapshotDate = ? AND YYPP = ?' @($TD, $TW) $tx; [void](Invoke-Cmd $del @($SnapshotDate, $yypp))
        $ins = New-Cmd $ac 'INSERT INTO VA_Hist_CCTR_Spend (SnapshotDate, WeekStart, YYPP, Plant, CCTR, Description, ActAbs, PlanAbs, FcstAbs, VsPlan, VsFcst) VALUES (?,?,?,?,?,?,?,?,?,?,?)' @($TD, $TD, $TW, $TW, $TW, $TW, $TF, $TF, $TF, $TF, $TF) $tx
        foreach ($s in $spend) { [void](Invoke-Cmd $ins @($SnapshotDate, $weekStart, $s.YYPP, $s.Plant, $s.CCTR, (Cut $s.Desc 80), $s.Act, $s.Plan, $s.Fcst, ($s.Act - $s.Plan), ($s.Act - $s.Fcst))) }
    }
    $tx.Commit()
} catch { $tx.Rollback(); $ac.Close(); throw }
$chk = Query $ac ("SELECT COUNT(*), SUM(UsageUSD) FROM VA_Hist_Usage WHERE YYPP = '$yypp' AND SnapshotDate = " + (AccDate $SnapshotDate))
$ok = ([int]$chk.Rows[0][0] -eq $usage.Count) -and ([math]::Abs((Num $chk.Rows[0][1]) - $sumUsage) -le 0.05)
Write-Host ("Saved snapshot {0:yyyy-MM-dd} / {1}: {2} usage lines ({3:N0} USD), {4} conversion lines, {5} CCTR spend lines, {6} new equipment. {7}" -f $SnapshotDate, $yypp, $chk.Rows[0][0], (Num $chk.Rows[0][1]), $conv.Count, $spend.Count, $newEq, $(if ($ok) { 'TIES' } else { 'DOES NOT TIE' })) -ForegroundColor $(if ($ok) { 'Green' } else { 'Red' })
$ac.Close()
if (-not $ok) { exit 2 }
