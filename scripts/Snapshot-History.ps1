<#
.SYNOPSIS
  Saves a dated snapshot of the variance analysis into the data workbook (by period, week and equipment).

.DESCRIPTION
  Sources (read through Excel, read-only - save the recalculated workbook first):
    'Details'                      usage variance per order x component (results of the workbook formulas)
    'Process Order Sum with Order' activity lines (Component Cost Center = equipment): conversion actual vs target,
                                   order -> equipment link
    'Report Pivot' B2              fiscal period
    optional -CctrReport           xlsx (first sheet) with a header row Period | Plant | CCTR | Description | Act Abs | Plan Abs | Fcst Abs
  Equipment of an order = cost center with the largest actual activity amount on that order; the order's material
  variance is attributed to it. Equipment list = config\settings.json (equipment[]); other cost centers are stored with
  InList = False and shown separately in the reports.
  Tables: VA_Hist_Usage, VA_Hist_Conversion, VA_Hist_CCTR_Spend, VA_Equipment. A rerun with the same snapshot date and
  period replaces that snapshot. Snapshots are period-to-date (SAP is cumulative within a period).

.EXAMPLE
  .\scripts\Snapshot-History.ps1                                  # dry run
  .\scripts\Snapshot-History.ps1 -SnapshotDate 2026-12-31 -CctrReport '.\inputs\CCTR 2703.xlsx' -Apply
#>
[CmdletBinding()]
param([string]$ExcelPath, [string]$DataPath, [string]$CctrReport, [datetime]$SnapshotDate = (Get-Date).Date, [string]$Plant, [switch]$Apply)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
if (-not $Plant) { $Plant = [string]$Cfg.plant }
$SnapshotDate = $SnapshotDate.Date
$ExcelPath = Resolve-WorkbookPath $ExcelPath
$DataPath = Resolve-DataPath $DataPath
Assert-NotLocked $ExcelPath
$EquipmentList = [ordered]@{}; foreach ($e in $Cfg.equipment) { $EquipmentList[[string]$e.cctr] = [string]$e.name }
Write-Host "Excel   : $ExcelPath`nData    : $DataPath"
if ($CctrReport) { $CctrReport = (Resolve-Path $CctrReport).Path; Write-Host "CCTR rpt: $CctrReport" }
Write-Host ("Snapshot: {0:yyyy-MM-dd}   Mode: {1}" -f $SnapshotDate, $(if ($Apply) { 'APPLY' } else { 'DRY RUN (add -Apply to save)' })) -ForegroundColor Cyan

function Header-Index($v, [int]$row) { $h = @{}; for ($c = 1; $c -le $v.GetLength(1); $c++) { $k = Norm (Txt $v[$row, $c]); if ($k -ne '' -and -not $h.ContainsKey($k)) { $h[$k] = $c } }; return $h }
function Need($h, [string]$name, [string]$where) { $k = Norm $name; if (-not $h.ContainsKey($k)) { throw "Column '$name' not found in $where" }; return $h[$k] }

$x = Read-Ranges $ExcelPath @{ top = "'Report Pivot'!A1:B3"; od = "'Process Order Sum with Order'!A5:*"; det = 'Details!A1:*' }
$sap = Txt $x.top[2, 2]
if ($sap -notmatch '^\d{7}$') { throw "'Report Pivot'!B2 = '$sap' - run Refresh-Workbook.ps1 first." }
$yypp = Get-Yypp $sap
$periodStart = Get-PeriodStart $sap
$periodWeek = [int][math]::Floor(($SnapshotDate - $periodStart).TotalDays / 7) + 1
$weekStart = $SnapshotDate.AddDays(-(([int]$SnapshotDate.DayOfWeek + 6) % 7))
Write-Host "Period  : $sap (YYPP $yypp), starts $(DStr $periodStart), week $periodWeek of period, week starting $(DStr $weekStart)"
if ($periodWeek -lt 1) { throw "SnapshotDate is before the start of period $sap." }

# ---------- order -> equipment, conversion cost ----------
$od = $x.od; $h = Header-Index $od 1; $w = 'Process Order Sum with Order'
$iOrd = Need $h 'Order' $w; $iCC = Need $h 'Component Cost Center Code' $w; $iCCd = Need $h 'Component Cost Center Description' $w
$iAT = Need $h 'Component Activity Type Code' $w; $iATd = Need $h 'Component Activity Type Description' $w
$iAct = Need $h 'Actual Amount USD' $w; $iTgt = Need $h 'Target Amount USD' $w; $iTime = Need $h 'Actual Time' $w
$ordCC = @{}; $ccName = @{}; $conv = @{}
for ($r = 2; $r -le $od.GetLength(0); $r++) {
    if ((Txt $od[$r, 1]) -eq 'Grand Total') { break }
    $cc = Cc6 $od[$r, $iCC]; if ($cc -eq '') { continue }
    $o = Ord7 $od[$r, $iOrd]; $a = Num $od[$r, $iAct]; $t = Num $od[$r, $iTgt]
    if (-not $ccName.ContainsKey($cc)) { $ccName[$cc] = Txt $od[$r, $iCCd] }
    if (-not $ordCC.ContainsKey($o)) { $ordCC[$o] = @{} }
    if (-not $ordCC[$o].ContainsKey($cc)) { $ordCC[$o][$cc] = @(0.0, 0.0) }
    $ordCC[$o][$cc][0] += $a; $ordCC[$o][$cc][1] += $t
    $at = Txt $od[$r, $iAT]; $k = "$cc|$at"
    if (-not $conv.ContainsKey($k)) { $conv[$k] = [pscustomobject]@{ CCTR = $cc; AT = $at; ATd = (Txt $od[$r, $iATd]); Orders = @{}; Time = 0.0; Act = 0.0; Tgt = 0.0 } }
    $y = $conv[$k]; $y.Orders[$o] = 1; $y.Time += (Num $od[$r, $iTime]); $y.Act += $a; $y.Tgt += $t
}
$primary = @{}
foreach ($o in $ordCC.Keys) { $primary[$o] = ($ordCC[$o].GetEnumerator() | Sort-Object @{e = { $_.Value[0] }; Descending = $true }, @{e = { $_.Value[1] }; Descending = $true }, @{e = { $_.Key } } | Select-Object -First 1).Key }
Write-Host ("Orders with equipment: {0}; equipment: {1}; conversion lines: {2}" -f $primary.Count, $ccName.Count, $conv.Count)

# ---------- usage variance from Details ----------
$det = $x.det; $h = Header-Index $det 1; $cols = @{}
foreach ($n in 'Product Family Code', 'Material Code', 'Material Description', 'Order', 'Component Material Code', 'Component Material Description',
    'Actual Quantity', 'Target Quantity', 'Target CPU', 'Usage Var Qty F/(U)', 'Usage F/(U)', 'Variance Type', 'Flag') { $cols[$n] = Need $h $n 'Details' }
$usage = New-Object System.Collections.Generic.List[object]; $noEquip = 0; $sumUsage = 0.0
for ($r = 2; $r -le $det.GetLength(0); $r++) {
    $vt = (Txt $det[$r, $cols['Variance Type']]); if ($vt -eq '' -or $vt -match '^#') { continue }
    $o = Ord7 $det[$r, $cols['Order']]
    $cc = if ($primary.ContainsKey($o)) { $primary[$o] } else { $noEquip++; 'N/A' }
    $u = (Num $det[$r, $cols['Usage F/(U)']]); $sumUsage += $u
    $usage.Add([pscustomobject]@{ CCTR = $cc; PF = (Txt $det[$r, $cols['Product Family Code']]); Mat = (Txt $det[$r, $cols['Material Code']]); MatD = (Txt $det[$r, $cols['Material Description']])
        Ord = $o; Comp = (ConvertFrom-Cell $det[$r, $cols['Component Material Code']] 'T'); CompD = (Txt $det[$r, $cols['Component Material Description']]); VT = $vt
        AQ = (Num $det[$r, $cols['Actual Quantity']]); TQ = (Num $det[$r, $cols['Target Quantity']]); CPU = (Num $det[$r, $cols['Target CPU']])
        UQ = (Num $det[$r, $cols['Usage Var Qty F/(U)']]); USD = $u; Flag = (Txt $det[$r, $cols['Flag']]) })
}
Write-Host ("Usage lines: {0}; Usage F/(U) total {1:N2}; lines without equipment: {2}" -f $usage.Count, $sumUsage, $noEquip)
if ($usage.Count -eq 0) { throw "No classified lines in 'Details' - run Refresh-Workbook.ps1 (recalculate and save) and rerun." }

# ---------- cost center report (optional) ----------
$spend = New-Object System.Collections.Generic.List[object]
if ($CctrReport) {
    $t = (Read-Ranges $CctrReport @{ s = '#1!A1:*' }).s
    $hr = 0
    for ($i = 1; $i -le [math]::Min(30, $t.GetLength(0)); $i++) { $hx = Header-Index $t $i; if ($hx.ContainsKey('cctr') -and $hx.ContainsKey('actabs')) { $hr = $i; break } }
    if (-not $hr) { throw "CCTR report: no header row with 'CCTR' and 'Act Abs' in the first sheet of $CctrReport." }
    $hx = Header-Index $t $hr
    $iP = $hx['period']; $iPl = $hx['plant']; $iD = $hx['description']; $iF = $hx['fcstabs']
    $skipPlant = 0; $skipPer = @{}
    for ($i = $hr + 1; $i -le $t.GetLength(0); $i++) {
        $cc = ConvertFrom-Cell $t[$i, $hx['cctr']] 'T'
        if ($cc -notmatch '^\d+$') { continue }
        if ($iPl) { $pl = ConvertFrom-Cell $t[$i, $iPl] 'T'; if ($pl -and $pl -notmatch "^0*$Plant(\D|$)") { $skipPlant++; continue } }
        $per = if ($iP) { ConvertFrom-Cell $t[$i, $iP] 'T' } else { $yypp }
        if ($per -match '^\d{7}$') { $per = Get-Yypp $per }
        if (-not $per) { $per = $yypp }
        if ($per -notmatch '^\d{4}$') { throw "CCTR report row ${i}: period '$per' not recognised (expected YYPP like $yypp or YYYYPPP like $sap)." }
        if ($per -ne $yypp) { $skipPer[$per] = 1 + [int]$skipPer[$per]; continue }
        $spend.Add([pscustomobject]@{ YYPP = $per; Plant = $(if ($iPl) { ConvertFrom-Cell $t[$i, $iPl] 'T' } else { '' }); CCTR = (Cc6 $cc); Desc = $(if ($iD) { Txt $t[$i, $iD] } else { '' })
            Act = (Num $t[$i, $hx['actabs']]); Plan = (Num $t[$i, $hx['planabs']]); Fcst = $(if ($iF) { Num $t[$i, $iF] } else { 0.0 }) })
    }
    if ($skipPlant) { Write-Host "CCTR report: skipped $skipPlant rows of other plants (kept plant $Plant)" -ForegroundColor Yellow }
    if ($skipPer.Count) { Write-Host ("CCTR report: skipped rows of other periods (kept {0}): {1}" -f $yypp, (($skipPer.GetEnumerator() | Sort-Object Key | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ', ')) -ForegroundColor Yellow }
    $dup = @($spend | Group-Object CCTR | Where-Object Count -gt 1 | ForEach-Object Name)
    if ($dup) { throw "CCTR report: cost center(s) appear more than once for period ${yypp}: $($dup -join ', ')." }
    if ($spend.Count -eq 0) { throw "No rows for plant $Plant and period $yypp found in $CctrReport." }
    Write-Host ("CCTR report: {0} cost centers, Act {1:N0}, Plan {2:N0}, Fcst {3:N0}" -f $spend.Count, ($spend | Measure-Object Act -Sum).Sum, ($spend | Measure-Object Plan -Sum).Sum, ($spend | Measure-Object Fcst -Sum).Sum)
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

# ---------- write to the data workbook ----------
$store = Open-Store $DataPath
$known = @{}; foreach ($r in $store.Tables['VA_Equipment']) { $known[$r.CCTR] = 1 }
$newEq = 0; $i = $store.Tables['VA_Equipment'].Count
foreach ($cc in @($EquipmentList.Keys) + $outside) { if ($known.ContainsKey($cc)) { continue }; $i++; Add-Rows $store 'VA_Equipment' (New-StoreRow 'VA_Equipment' @{ CCTR = $cc; Equipment = (Cut $names[$cc] 80); InList = $EquipmentList.Contains($cc); SortOrder = $i }); $newEq++ }
function Keep-Other($table) { $l = New-Object System.Collections.Generic.List[object]; foreach ($r in $store.Tables[$table]) { if (-not ($r.SnapshotDate -and $r.SnapshotDate.Date -eq $SnapshotDate -and $r.YYPP -eq $yypp)) { $l.Add($r) } }; return , $l }
$hu = Keep-Other 'VA_Hist_Usage'
foreach ($u in $usage) { $hu.Add((New-StoreRow 'VA_Hist_Usage' @{ SnapshotDate = $SnapshotDate; WeekStart = $weekStart; PeriodWeek = $periodWeek; SapPeriod = $sap; YYPP = $yypp; CCTR = $u.CCTR; ProductFamily = $u.PF; Material = $u.Mat; MaterialDesc = $u.MatD; OrderNo = $u.Ord; Component = $u.Comp; ComponentDesc = $u.CompD; VarianceType = $u.VT; ActQty = $u.AQ; TgtQty = $u.TQ; TargetCPU = $u.CPU; UsageQty = $u.UQ; UsageUSD = $u.USD; Flag = $u.Flag })) }
Set-Table $store 'VA_Hist_Usage' $hu
$hc = Keep-Other 'VA_Hist_Conversion'
foreach ($y in $conv.Values) { $hc.Add((New-StoreRow 'VA_Hist_Conversion' @{ SnapshotDate = $SnapshotDate; WeekStart = $weekStart; PeriodWeek = $periodWeek; SapPeriod = $sap; YYPP = $yypp; CCTR = $y.CCTR; ActivityType = $y.AT; ActivityDesc = $y.ATd; Orders = $y.Orders.Count; ActualTime = $y.Time; ActualUSD = $y.Act; TargetUSD = $y.Tgt; VarUSD = ($y.Act - $y.Tgt) })) }
Set-Table $store 'VA_Hist_Conversion' $hc
# CCTR spend of this snapshot is always replaced (a rerun without -CctrReport removes the old rows of this snapshot)
$hs = Keep-Other 'VA_Hist_CCTR_Spend'
if ($spend.Count -gt 0) {
    # same sign as the cost center report: vs Plan = Act - Plan, vs Fcst = Act - Fcst
    foreach ($s in $spend) { $hs.Add((New-StoreRow 'VA_Hist_CCTR_Spend' @{ SnapshotDate = $SnapshotDate; WeekStart = $weekStart; YYPP = $s.YYPP; Plant = $s.Plant; CCTR = $s.CCTR; Description = $s.Desc; ActAbs = $s.Act; PlanAbs = $s.Plan; FcstAbs = $s.Fcst; VsPlan = ($s.Act - $s.Plan); VsFcst = ($s.Act - $s.Fcst) })) }
}
Set-Table $store 'VA_Hist_CCTR_Spend' $hs
$bak = Backup-Store $DataPath
Save-Store $store
$chk = Open-Store $DataPath
$saved = @($chk.Tables['VA_Hist_Usage'] | Where-Object { $_.YYPP -eq $yypp -and $_.SnapshotDate.Date -eq $SnapshotDate })
$savedSum = ($saved | Measure-Object UsageUSD -Sum).Sum
$ok = ($saved.Count -eq $usage.Count) -and ([math]::Abs($savedSum - $sumUsage) -le 0.05)
Write-Host ("Saved snapshot {0:yyyy-MM-dd} / {1}: {2} usage lines ({3:N2} USD), {4} conversion lines, {5} CCTR spend lines, {6} new equipment. {7}" -f $SnapshotDate, $yypp, $saved.Count, $savedSum, $conv.Count, $spend.Count, $newEq, $(if ($ok) { 'TIES' } else { 'DOES NOT TIE' })) -ForegroundColor $(if ($ok) { 'Green' } else { 'Red' })
if (-not $ok) { Copy-Item -LiteralPath $bak $DataPath -Force; Write-Host "Snapshot ROLLED BACK - data workbook restored from $bak" -ForegroundColor Red; exit 2 }
