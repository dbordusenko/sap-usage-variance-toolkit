<#
.SYNOPSIS
  Shared helpers for all scripts (dot-source: . "$PSScriptRoot\Common.ps1").
  Settings, paths, conversions, fiscal periods, ACE/Access access, Excel COM helpers, Access DDL and the
  machine-hour rule. Keep site-specific values in config\settings.json, never in the scripts.

  COM / Excel lessons kept here on purpose:
  - Clear AutoFilter before filling formulas: Excel writes only to visible rows when a filter is active.
  - A single double cannot be assigned to Range.Value2 through COM in PowerShell 5.1: always pass object[,] arrays.
  - Never pass PSObject-wrapped values to COM (unwrap with .PSObject.BaseObject).
  - Each script opens and closes its own hidden Excel; other Excel processes are never touched.
  - Never re-save the workbook with other tools (openpyxl, LibreOffice): pivots and names get lost.
  - The workbook must not contain refresh-on-open external connections (hidden Excel would hang).
#>

$ErrorActionPreference = 'Stop'
$script:Inv = [System.Globalization.CultureInfo]::InvariantCulture
$script:Root = Split-Path -Parent $PSScriptRoot
if (-not $script:Root) { $script:Root = (Get-Location).Path }

# ---------------- settings and paths ----------------
$script:SettingsCache = $null
function Get-Settings {
    if ($script:SettingsCache) { return $script:SettingsCache }
    $p = Join-Path $script:Root 'config\settings.json'
    if (-not (Test-Path $p)) { throw "Settings file not found: $p" }
    $script:SettingsCache = Get-Content $p -Raw -Encoding UTF8 | ConvertFrom-Json
    return $script:SettingsCache
}
function Get-RootPath([string]$rel) { if ([IO.Path]::IsPathRooted($rel)) { return $rel }; return (Join-Path $script:Root $rel) }
function Resolve-WorkbookPath([string]$path) {
    if (-not $path) { $path = Get-RootPath (Get-Settings).paths.workbook }
    if (-not (Test-Path $path)) { throw "Workbook not found: $path (copy template\Variance Template.xlsx to it, or pass -WorkbookPath)." }
    return (Resolve-Path $path).Path
}
function Resolve-DatabasePath([string]$path) {
    if (-not $path) { $path = Get-RootPath (Get-Settings).paths.database }
    if (-not (Test-Path $path)) { throw "Access database not found: $path (run scripts\New-Database.ps1 first, or pass -AccessPath)." }
    return (Resolve-Path $path).Path
}
function Assert-NotLocked([string]$wbPath) {
    $lock = Join-Path (Split-Path $wbPath) ('~$' + (Split-Path $wbPath -Leaf))
    if (Test-Path $lock) { throw "Workbook is open in Excel (lock file $lock) - close it first." }
}

# ---------------- conversions ----------------
function Txt($v) { if ($null -eq $v -or $v -is [DBNull]) { return '' }; return ([string]$v).Trim() }
function Norm([string]$s) { if ($null -eq $s) { return '' }; return ($s.ToLowerInvariant() -replace '[^a-z0-9]', '') }
function Num($v) {
    if ($null -eq $v -or $v -is [DBNull]) { return 0.0 }
    if ($v -is [double] -or $v -is [int] -or $v -is [long] -or $v -is [decimal] -or $v -is [single]) { return [double]$v }
    $s = Txt $v
    if ($s -eq '' -or $s -eq '-' -or $s -match '^#') { return 0.0 }
    $neg = $false
    if ($s.StartsWith('(') -and $s.EndsWith(')')) { $neg = $true; $s = $s.Trim('(', ')') }
    $s = $s -replace '[\$\s]', ''
    if ($s -match '^-?\d{1,3}(,\d{3})+(\.\d+)?$') { $s = $s -replace ',', '' }
    $d = 0.0; $st = [System.Globalization.NumberStyles]::Float
    if (-not [double]::TryParse($s, $st, $script:Inv, [ref]$d)) {
        if (-not [double]::TryParse($s, $st, [System.Globalization.CultureInfo]::CurrentCulture, [ref]$d)) { throw "Cannot convert '$v' to a number" }
    }
    if ($neg) { $d = -$d }
    return $d
}
function To-Date($v) {
    if ($null -eq $v -or $v -is [DBNull]) { return $null }
    if ($v -is [datetime]) { return $v.Date }
    if ($v -is [double]) { if ($v -gt 20000 -and $v -lt 80000) { return [datetime]::FromOADate($v).Date }; return $null }
    $s = Txt $v; if ($s -eq '') { return $null }
    $d = [datetime]::MinValue
    foreach ($fmt in 'yyyy-MM-dd', 'yyyy-MM-dd HH:mm:ss', 'M/d/yyyy', 'M/d/yyyy H:mm:ss', 'd.M.yyyy', 'dd.MM.yyyy') {
        if ([datetime]::TryParseExact($s, $fmt, $script:Inv, 'None', [ref]$d)) { return $d.Date }
    }
    $n = 0.0; if ([double]::TryParse($s, [System.Globalization.NumberStyles]::Float, $script:Inv, [ref]$n) -and $n -gt 20000 -and $n -lt 80000) { return [datetime]::FromOADate($n).Date }
    if ([datetime]::TryParse($s, [ref]$d)) { return $d.Date }
    throw "Cannot read date '$s'"
}
function DStr($d) { if ($null -eq $d) { return '' }; return ([datetime]$d).ToString('yyyy-MM-dd') }
function AccDate([datetime]$d) { return '#' + $d.ToString('MM\/dd\/yyyy', $script:Inv) + '#' }
function Cut([string]$s, [int]$n) { if ($null -eq $s) { return '' }; if ($s.Length -gt $n) { return $s.Substring(0, $n) }; return $s }
function Cc6([string]$s) { $s = Txt $s; if ($s -notmatch '^\d+$') { return '' }; if ($s.Length -gt 6) { return $s.Substring($s.Length - 6) }; return $s }
function Ord7([string]$s) { $s = Txt $s; if ($s.Length -gt 7) { return $s.Substring($s.Length - 7) }; return $s }
function Busdays([datetime]$a, [datetime]$b) {
    # business days from a (exclusive) to b (inclusive); 0 if b <= a
    $n = 0; $d = $a.Date
    while ($d -lt $b.Date) { $d = $d.AddDays(1); if ($d.DayOfWeek -ne 'Saturday' -and $d.DayOfWeek -ne 'Sunday') { $n++ } }
    return $n
}
function Median([double[]]$x) { if (-not $x -or $x.Count -eq 0) { return $null }; $s = @($x | Sort-Object); $m = $s.Count; if ($m % 2) { return $s[[int](($m - 1) / 2)] }; return ($s[$m / 2 - 1] + $s[$m / 2]) / 2 }

# ---------------- fiscal periods ----------------
# SAP period YYYYPPP (e.g. 2027001); YYPP = '2701'. Period 001 = month fiscalYearStartMonth of the previous calendar year
# when the fiscal year does not start in January.
function Get-Yypp([string]$sap) { return $sap.Substring(2, 2) + $sap.Substring(5, 2) }
function Get-SapFromYypp([string]$yypp) { return ('20' + $yypp.Substring(0, 2) + '0' + $yypp.Substring(2, 2)) }
function Get-PeriodStart([string]$sap) {
    $start = [int](Get-Settings).fiscalYearStartMonth
    $fy = [int]$sap.Substring(0, 4); $pp = [int]$sap.Substring(4, 3)
    $m = (($start - 1 + $pp - 1) % 12) + 1
    $y = if ($start -gt 1 -and $m -ge $start) { $fy - 1 } else { $fy }
    return (Get-Date -Year $y -Month $m -Day 1).Date
}
function Get-DaysInPeriod([string]$sap) { $s = Get-PeriodStart $sap; return [DateTime]::DaysInMonth($s.Year, $s.Month) }
function Get-DaysCovered([string]$sap, [datetime]$snapshot) {
    # closed period = whole month; open period = full days BEFORE the snapshot date (the snapshot day is incomplete)
    $s = Get-PeriodStart $sap; $dim = Get-DaysInPeriod $sap
    return [math]::Max(1, [math]::Min($dim, ($snapshot.Date - $s).Days))
}

# ---------------- ACE / Access ----------------
function Open-Conn([string]$cs) {
    $c = New-Object System.Data.OleDb.OleDbConnection $cs
    try { $c.Open() } catch {
        if ($_.Exception.Message -match 'not registered') {
            throw ("ACE OLEDB provider not registered for this PowerShell ($([IntPtr]::Size * 8)-bit). With 32-bit Office run " +
                   "C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe, or install the Microsoft Access Database Engine of the same bitness.")
        }
        throw
    }
    return $c
}
function Get-AceProvider {
    foreach ($p in 'Microsoft.ACE.OLEDB.16.0', 'Microsoft.ACE.OLEDB.12.0') {
        try { $c = New-Object System.Data.OleDb.OleDbConnection "Provider=$p;Data Source=$env:TEMP\__probe_does_not_exist.accdb"; $c.Open() } catch {
            if ($_.Exception.Message -notmatch 'not registered') { return $p }
        }
    }
    return 'Microsoft.ACE.OLEDB.12.0'
}
function Open-Access([string]$path) { return Open-Conn "Provider=$(Get-AceProvider);Data Source=$path;Persist Security Info=False" }
function Open-ExcelData([string]$path) { return Open-Conn "Provider=$(Get-AceProvider);Data Source=$path;Extended Properties=`"Excel 12.0 Xml;HDR=NO;IMEX=1`"" }
function Query($c, [string]$sql, $tx = $null) {
    $cmd = $c.CreateCommand(); $cmd.CommandText = $sql; if ($tx) { $cmd.Transaction = $tx }
    $dt = New-Object System.Data.DataTable
    (New-Object System.Data.OleDb.OleDbDataAdapter $cmd).Fill($dt) | Out-Null
    return , $dt
}
function Exec($c, [string]$sql, $tx = $null) { $cmd = $c.CreateCommand(); $cmd.CommandText = $sql; if ($tx) { $cmd.Transaction = $tx }; return $cmd.ExecuteNonQuery() }
function Has-Table($c, [string]$name) { return $c.GetOleDbSchemaTable([System.Data.OleDb.OleDbSchemaGuid]::Tables, @($null, $null, $name, $null)).Rows.Count -gt 0 }
function New-Cmd($c, [string]$sql, [object[]]$types, $tx = $null) {
    $cmd = $c.CreateCommand(); $cmd.CommandText = $sql; if ($tx) { $cmd.Transaction = $tx }
    foreach ($t in $types) { [void]$cmd.Parameters.Add((New-Object System.Data.OleDb.OleDbParameter("p$($cmd.Parameters.Count)", $t))) }
    return $cmd
}
function Invoke-Cmd($cmd, [object[]]$vals) {
    for ($k = 0; $k -lt $vals.Count; $k++) { $v = $vals[$k]; if ($null -eq $v) { $v = [DBNull]::Value }; $cmd.Parameters[$k].Value = $v }
    return $cmd.ExecuteNonQuery()
}
$script:TD = [System.Data.OleDb.OleDbType]::Date
$script:TW = [System.Data.OleDb.OleDbType]::VarWChar
$script:TF = [System.Data.OleDb.OleDbType]::Double
$script:TI = [System.Data.OleDb.OleDbType]::Integer
$script:TS = [System.Data.OleDb.OleDbType]::SmallInt
$script:TB = [System.Data.OleDb.OleDbType]::Boolean

# All Access tables (created by New-Database.ps1; scripts also create a missing table on first use).
function Get-TableDdl {
    $t = [ordered]@{}
    $t.POSumm_Material = 'CREATE TABLE POSumm_Material ([Plant] TEXT(10), [Material] TEXT(20), [Material Desc] TEXT(120), [Cost Element] TEXT(20), [Cost Element Desc] TEXT(80), [LIFO Pool - Material] TEXT(20), [LIFO Pool-Material Desc] TEXT(80), [Cost Center] TEXT(20), [Cost Center Desc] TEXT(80), [Activity Type] TEXT(20), [Activity Type Desc] TEXT(80), [Component] TEXT(20), [Component Desc] TEXT(120), [LIFO Pool - Component] TEXT(20), [LIFO Pool-Component Desc] TEXT(80), [Actual Quantity] DOUBLE, [Actual Quantity KG] DOUBLE, [Actual Quantity DWQ] DOUBLE, [Actual Quantity DWT] DOUBLE, [Actual Time] DOUBLE, [Actual Amount] DOUBLE, [Actual CPU] DOUBLE, [Target Quantity] DOUBLE, [Target Quantity KG] DOUBLE, [Target Amount] DOUBLE, [Target CPU] DOUBLE, [Period] TEXT(4))'
    $t.POSumm_Order_Detail = 'CREATE TABLE POSumm_Order_Detail ([Plant] TEXT(10), [Material] TEXT(20), [Material Desc] TEXT(120), [Cost Element] TEXT(20), [Cost Element Desc] TEXT(80), [LIFO Pool - Material] TEXT(20), [LIFO Pool-Material Desc] TEXT(80), [Activity Type] TEXT(20), [Activity Type Desc] TEXT(80), [Cost Center] TEXT(20), [Cost Center Desc] TEXT(80), [Family] TEXT(20), [Family Desc] TEXT(80), [Order] TEXT(20), [Component] TEXT(20), [Component Desc] TEXT(120), [LIFO Pool - Component] TEXT(20), [LIFO Pool-Component Desc] TEXT(80), [Actual Quantity] DOUBLE, [Actual Quantity KG] DOUBLE, [Actual Time] DOUBLE, [Actual Amount] DOUBLE, [Act CPU per 100] DOUBLE, [Target Quantity] DOUBLE, [Target Quantity KG] DOUBLE, [Target Amount] DOUBLE, [Target CPU per 100] DOUBLE, [Quantity Variance] DOUBLE, [Quantity Variance KG] DOUBLE, [Quantity Variance Value] DOUBLE, [Price Variance Value] DOUBLE, [Price Variance CPU per 100] DOUBLE, [Total Variance] DOUBLE, [Plan Quantity] DOUBLE, [Plan Time] DOUBLE, [Plan Amount] DOUBLE, [Period] TEXT(4))'
    $t.VA_Equipment = 'CREATE TABLE VA_Equipment (CCTR TEXT(10) CONSTRAINT pk_VA_Equipment PRIMARY KEY, Equipment TEXT(80), InList YESNO, SortOrder SHORT)'
    $t.VA_Hist_Usage = 'CREATE TABLE VA_Hist_Usage (SnapshotDate DATETIME, WeekStart DATETIME, PeriodWeek SHORT, SapPeriod TEXT(7), YYPP TEXT(4), CCTR TEXT(10), ProductFamily TEXT(20), Material TEXT(20), MaterialDesc TEXT(120), OrderNo TEXT(20), Component TEXT(20), ComponentDesc TEXT(120), VarianceType TEXT(40), ActQty DOUBLE, TgtQty DOUBLE, TargetCPU DOUBLE, UsageQty DOUBLE, UsageUSD DOUBLE, Flag TEXT(20))'
    $t.VA_Hist_Conversion = 'CREATE TABLE VA_Hist_Conversion (SnapshotDate DATETIME, WeekStart DATETIME, PeriodWeek SHORT, SapPeriod TEXT(7), YYPP TEXT(4), CCTR TEXT(10), ActivityType TEXT(20), ActivityDesc TEXT(80), Orders LONG, ActualTime DOUBLE, ActualUSD DOUBLE, TargetUSD DOUBLE, VarUSD DOUBLE)'
    $t.VA_Hist_CCTR_Spend = 'CREATE TABLE VA_Hist_CCTR_Spend (SnapshotDate DATETIME, WeekStart DATETIME, YYPP TEXT(4), Plant TEXT(10), CCTR TEXT(10), Description TEXT(80), ActAbs DOUBLE, PlanAbs DOUBLE, FcstAbs DOUBLE, VsPlan DOUBLE, VsFcst DOUBLE)'
    $t.VA_Hist_UnitCost = 'CREATE TABLE VA_Hist_UnitCost (SnapshotDate DATETIME, YYPP TEXT(4), Material TEXT(20), MaterialDesc TEXT(120), KgProduced DOUBLE, KgWithTarget DOUBLE, ActMaterialUSD DOUBLE, ActConversionUSD DOUBLE, TgtMaterialUSD DOUBLE, TgtConversionUSD DOUBLE)'
    $t.VA_Issue_State = 'CREATE TABLE VA_Issue_State (IssueKey TEXT(40) CONSTRAINT pk_VA_Issue_State PRIMARY KEY, IssueID TEXT(40), Material TEXT(20), Period TEXT(10), Status TEXT(20), FirstDetected DATETIME, ReviewedOn DATETIME, DecisionOn DATETIME, Decision TEXT(255), DueDate DATETIME, ResolvedOn DATETIME, ReopenedOn DATETIME, Owner TEXT(40), RootCause TEXT(255), ExposureUSD DOUBLE, Tier SHORT, TierBasis TEXT(20), AlertGenerated DATETIME, RoutedTo TEXT(40), RoutedOn DATETIME, InterventionOn DATETIME, Intervention TEXT(255), ReviewResult TEXT(20), Reviewer TEXT(60), ReviewDate DATETIME, Playbook TEXT(20), PlaybookInvoked TEXT(3), LastRun DATETIME)'
    $t.VA_Issue_Events = 'CREATE TABLE VA_Issue_Events (EventID COUNTER CONSTRAINT pk_VA_Issue_Events PRIMARY KEY, LoggedAt DATETIME, RunDate DATETIME, EventDate DATETIME, IssueID TEXT(40), IssueKey TEXT(40), Material TEXT(20), Period TEXT(10), EventType TEXT(20), Field TEXT(30), OldValue TEXT(255), NewValue TEXT(255), ExposureUSD DOUBLE, Actor TEXT(10), Source TEXT(10))'
    $t.VA_Alerts = 'CREATE TABLE VA_Alerts (AlertID TEXT(60) CONSTRAINT pk_VA_Alerts PRIMARY KEY, IssueID TEXT(40), IssueKey TEXT(40), Material TEXT(20), Period TEXT(10), AlertNo SHORT, Tier SHORT, TierBasis TEXT(20), ExposureAtAlert DOUBLE, SourceAsOf DATETIME, AlertGenerated DATETIME, RoutedTo TEXT(40), RoutedOn DATETIME, Playbook TEXT(20), PlaybookInvoked TEXT(3), ReviewedOn DATETIME, InterventionOn DATETIME, Intervention TEXT(255), ReviewResult TEXT(20), Reviewer TEXT(60), ReviewDate DATETIME, ClosedOn DATETIME, LastTier SHORT, LastExposure DOUBLE, LastRun DATETIME)'
    $t.VA_Threshold_Log = 'CREATE TABLE VA_Threshold_Log (LogID COUNTER CONSTRAINT pk_VA_Threshold_Log PRIMARY KEY, RunDate DATETIME, Material TEXT(20), Tier2Alerts30d SHORT, WidenSigma DOUBLE, WidenPct DOUBLE, [LogNote] TEXT(255))'
    $t.VA_KPI_History = 'CREATE TABLE VA_KPI_History (SnapshotDate DATETIME, YYPP TEXT(4), Metric TEXT(60), MetricValue DOUBLE, LoggedAt DATETIME)'
    return $t
}
function Ensure-Tables($ac, [string[]]$names) {
    $ddl = Get-TableDdl
    foreach ($n in $names) { if (-not (Has-Table $ac $n)) { [void](Exec $ac $ddl[$n]); Write-Host "Created table $n" } }
}

# ---------------- machine hours (shared by Build-HistoryReport and Update-KPI) ----------------
# Rule A: activity settings.machineHours.singleActivity carries the hours. Rule B (per cost center x period when rule A
# has no rows there): activities matching pairPattern (the '...U' member of a pair). Excluded activities are skipped.
# Returns hashtables keyed 'cctr|yypp'.
function Get-MachineHours($ac) {
    $mh = (Get-Settings).machineHours
    $single = [string]$mh.singleActivity; $pair = [string]$mh.pairPattern; $excl = @($mh.exclude)
    $ld = Query $ac "SELECT [Period] AS xP, [Cost Center] AS xCC, [Activity Type] AS xAT, [Order] AS xOrd, [Actual Quantity] AS xAQ, [Target Quantity] AS xTQ, [Plan Quantity] AS xPQ, [Actual Amount] AS xAA, [Target Amount] AS xTA FROM POSumm_Order_Detail WHERE [Activity Type] IS NOT NULL AND [Activity Type] <> '#' AND [Cost Center] IS NOT NULL AND [Cost Center] <> '#'"
    $hasA = @{}
    foreach ($r in $ld.Rows) { if ((Txt $r.xAT) -eq $single) { $c = Cc6 (Txt $r.xCC); if ($c) { $hasA["$c|$(Txt $r.xP)"] = $true } } }
    $res = @{ Hrs = @{}; Tgt = @{}; Plan = @{}; Orders = @{}; ConvA = @{}; ConvT = @{}; Rule = @{} }
    $ordSet = @{}
    foreach ($r in $ld.Rows) {
        $p = Txt $r.xP; $cc = Cc6 (Txt $r.xCC); if (-not $cc) { continue }
        $at = Txt $r.xAT; $k = "$cc|$p"
        if ($excl -contains $at) { continue }
        $res.ConvA[$k] = (Num $res.ConvA[$k]) + (Num $r.xAA); $res.ConvT[$k] = (Num $res.ConvT[$k]) + (Num $r.xTA)
        $isHrs = if ($hasA.ContainsKey($k)) { $at -eq $single } else { $at -match $pair }
        if (-not $isHrs) { continue }
        $res.Rule[$k] = if ($hasA.ContainsKey($k)) { 'A' } else { 'B' }
        $res.Hrs[$k] = (Num $res.Hrs[$k]) + (Num $r.xAQ); $res.Tgt[$k] = (Num $res.Tgt[$k]) + (Num $r.xTQ); $res.Plan[$k] = (Num $res.Plan[$k]) + (Num $r.xPQ)
        if ((Num $r.xAQ) -ne 0) { $ordSet["$k|$(Txt $r.xOrd)"] = 1 }
    }
    foreach ($k in $ordSet.Keys) { $kk = ($k -split '\|')[0..1] -join '|'; $res.Orders[$kk] = 1 + [int]$res.Orders[$kk] }
    return $res
}

# ---------------- Excel COM ----------------
function New-HiddenExcel {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false; $xl.AskToUpdateLinks = $false
    try { $xl.AutomationSecurity = 3 } catch { }   # msoAutomationSecurityForceDisable: no macros
    return $xl
}
function Close-Excel($xl, $wb) {
    if ($wb) { try { $wb.Close($false) } catch { } }
    if ($xl) {
        try { $xl.Calculation = -4105 } catch { }
        try { $xl.Quit() } catch { }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
function Open-WorkbookRW($xl, [string]$path) {
    Assert-NotLocked $path
    $wb = $xl.Workbooks.Open($path, 0, $false)
    if ($wb.ReadOnly) { throw 'Workbook opened read-only (locked by another user/process).' }
    return $wb
}
function Backup-Workbook([string]$wbPath, [int]$keep = 10) {
    $bdir = Get-RootPath (Get-Settings).paths.backup; $null = New-Item -ItemType Directory -Force $bdir
    $bname = [IO.Path]::GetFileNameWithoutExtension($wbPath)
    Copy-Item -LiteralPath $wbPath (Join-Path $bdir ("{0} {1}.xlsx" -f $bname, (Get-Date -Format 'yyyyMMdd_HHmmss_fff')))
    # retention only for backups of THIS workbook
    Get-ChildItem $bdir -Filter '*.xlsx' | Where-Object { $_.BaseName -match ('^' + [regex]::Escape($bname) + ' \d{8}_\d{6}(_\d{3})?$') } |
        Sort-Object LastWriteTime -Descending | Select-Object -Skip $keep | Remove-Item -Force
}
function Get-Sheet($wb, [string]$name, $after = $null) {
    foreach ($s in $wb.Worksheets) { if ($s.Name -eq $name) { return $s } }
    if (-not $after) { $after = $wb.Worksheets.Item($wb.Worksheets.Count) }
    $s = $wb.Worksheets.Add([Type]::Missing, $after); $s.Name = $name; return $s
}
function Clear-SheetFilter($ws) { try { if ($ws.FilterMode) { $ws.ShowAllData() } } catch { } }
function ConvertTo-ComValue($x) {
    if ($null -eq $x) { return $null }
    if ($x -is [System.Management.Automation.PSObject]) { $x = $x.PSObject.BaseObject }
    if ($x -is [DBNull]) { return $null }
    if ($x -is [string] -or $x -is [double] -or $x -is [bool]) { return $x }
    if ($x -is [int] -or $x -is [long] -or $x -is [decimal] -or $x -is [single] -or $x -is [int16]) { return [double]$x }
    if ($x -is [datetime]) { return $x.ToOADate() }
    return [string]$x
}
# Writes a jagged array (rows of values) at (row, col) in one COM call. Values starting with '=' are written as text
# unless -Formulas is given (then the block is assigned to .Formula).
function Put-Block($ws, [int]$row, [int]$col, [object[]]$rows, [switch]$Formulas) {
    if (-not $rows -or $rows.Count -eq 0) { return }
    $nc = 1; foreach ($r in $rows) { if (@($r).Count -gt $nc) { $nc = @($r).Count } }
    $arr = New-Object 'object[,]' $rows.Count, $nc
    for ($i = 0; $i -lt $rows.Count; $i++) { $r = @($rows[$i]); for ($j = 0; $j -lt $r.Count; $j++) { $arr[$i, $j] = ConvertTo-ComValue $r[$j] } }
    $rg = $ws.Range($ws.Cells.Item($row, $col), $ws.Cells.Item($row + $rows.Count - 1, $col + $nc - 1))
    if ($Formulas) { $rg.Formula = $arr } else { $rg.Value2 = $arr }
}
function Set-Cell($ws, [int]$row, [int]$col, $value) { Put-Block $ws $row $col @(, @($value)) }
function Rgb([string]$hex) { $h = $hex.TrimStart('#'); return [int]('0x' + $h.Substring(0, 2)) + 256 * [int]('0x' + $h.Substring(2, 2)) + 65536 * [int]('0x' + $h.Substring(4, 2)) }
$script:PAL = @('#2a78d6', '#eb6834', '#1baf7a', '#eda100', '#e87ba4', '#008300', '#6250d6', '#e34948') | ForEach-Object { Rgb $_ }
$script:HDRFILL = Rgb '#efe6dd'; $script:INK2 = Rgb '#52514e'; $script:GRID = Rgb '#e1e0d9'
$script:USDFMT = '#,##0;[Red](#,##0);-'

# Sets workbook names from settings.json (thresholds, plant, fiscal year start, run date).
function Set-WorkbookNames($wb, [datetime]$runDate) {
    $s = Get-Settings
    $vals = [ordered]@{
        PlantCode = '"' + $s.plant + '"'; ThrUSD = $s.thresholds.usd; ThrPct = $s.thresholds.pct; ThrMinUSD = $s.thresholds.minUsd
        ThrBomPct = $s.thresholds.bomPct; FYStart = $s.fiscalYearStartMonth; RunDate = [int]$runDate.ToOADate()
        AARDays = $s.aar.businessDays; AARFatigue = $s.aar.fatigueBelow; AARLow = $s.aar.bandLow; AARHigh = $s.aar.bandHigh; AARConservative = $s.aar.conservativeAbove
    }
    foreach ($k in $vals.Keys) {
        $v = $vals[$k]; if ($v -isnot [string]) { $v = ([double]$v).ToString($script:Inv) }
        $ex = $null; try { $ex = $wb.Names.Item($k) } catch { }
        if ($ex) { $ex.RefersTo = "=$v" } else { [void]$wb.Names.Add($k, "=$v") }
    }
}
