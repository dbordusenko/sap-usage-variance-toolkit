<#
.SYNOPSIS
  Shared helpers for all scripts (dot-source: . "$PSScriptRoot\Common.ps1").
  Settings, paths, conversions, fiscal periods, the Excel data store (history / issue log / KPI history), Excel COM
  helpers and the machine-hour rule. Only Excel is needed - no Access, no ACE / OLEDB provider. Keep site-specific values in config\settings.json, never in the scripts.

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

# ---------------- data store (Excel workbook, one sheet per table) ----------------
# The history, issue log, alerts and KPI history live in an ordinary Excel workbook (settings.paths.data), one sheet per
# table, headers in row 1. Scripts read it into memory (Open-Store), change tables in memory and write it back
# (Save-Store). Save is atomic: the workbook is saved to a temporary file that then replaces the original, so a failed
# run never leaves a half-written store. Column types: T text, N number, D date/time, I integer, B yes/no.
function Get-StoreSchema {
    $s = [ordered]@{}
    $s.POSumm_Material = @('Plant:T', 'Material:T', 'Material Desc:T', 'Cost Element:T', 'Cost Element Desc:T', 'LIFO Pool - Material:T', 'LIFO Pool-Material Desc:T', 'Cost Center:T', 'Cost Center Desc:T', 'Activity Type:T', 'Activity Type Desc:T', 'Component:T', 'Component Desc:T', 'LIFO Pool - Component:T', 'LIFO Pool-Component Desc:T', 'Actual Quantity:N', 'Actual Quantity KG:N', 'Actual Quantity DWQ:N', 'Actual Quantity DWT:N', 'Actual Time:N', 'Actual Amount:N', 'Actual CPU:N', 'Target Quantity:N', 'Target Quantity KG:N', 'Target Amount:N', 'Target CPU:N', 'Period:T')
    $s.POSumm_Order_Detail = @('Plant:T', 'Material:T', 'Material Desc:T', 'Cost Element:T', 'Cost Element Desc:T', 'LIFO Pool - Material:T', 'LIFO Pool-Material Desc:T', 'Activity Type:T', 'Activity Type Desc:T', 'Cost Center:T', 'Cost Center Desc:T', 'Family:T', 'Family Desc:T', 'Order:T', 'Component:T', 'Component Desc:T', 'LIFO Pool - Component:T', 'LIFO Pool-Component Desc:T', 'Actual Quantity:N', 'Actual Quantity KG:N', 'Actual Time:N', 'Actual Amount:N', 'Act CPU per 100:N', 'Target Quantity:N', 'Target Quantity KG:N', 'Target Amount:N', 'Target CPU per 100:N', 'Quantity Variance:N', 'Quantity Variance KG:N', 'Quantity Variance Value:N', 'Price Variance Value:N', 'Price Variance CPU per 100:N', 'Total Variance:N', 'Plan Quantity:N', 'Plan Time:N', 'Plan Amount:N', 'Period:T')
    $s.VA_Equipment = @('CCTR:T', 'Equipment:T', 'InList:B', 'SortOrder:I')
    $s.VA_Hist_Usage = @('SnapshotDate:D', 'WeekStart:D', 'PeriodWeek:I', 'SapPeriod:T', 'YYPP:T', 'CCTR:T', 'ProductFamily:T', 'Material:T', 'MaterialDesc:T', 'OrderNo:T', 'Component:T', 'ComponentDesc:T', 'VarianceType:T', 'ActQty:N', 'TgtQty:N', 'TargetCPU:N', 'UsageQty:N', 'UsageUSD:N', 'Flag:T')
    $s.VA_Hist_Conversion = @('SnapshotDate:D', 'WeekStart:D', 'PeriodWeek:I', 'SapPeriod:T', 'YYPP:T', 'CCTR:T', 'ActivityType:T', 'ActivityDesc:T', 'Orders:I', 'ActualTime:N', 'ActualUSD:N', 'TargetUSD:N', 'VarUSD:N')
    $s.VA_Hist_CCTR_Spend = @('SnapshotDate:D', 'WeekStart:D', 'YYPP:T', 'Plant:T', 'CCTR:T', 'Description:T', 'ActAbs:N', 'PlanAbs:N', 'FcstAbs:N', 'VsPlan:N', 'VsFcst:N')
    $s.VA_Hist_UnitCost = @('SnapshotDate:D', 'YYPP:T', 'Material:T', 'MaterialDesc:T', 'KgProduced:N', 'KgWithTarget:N', 'ActMaterialUSD:N', 'ActConversionUSD:N', 'TgtMaterialUSD:N', 'TgtConversionUSD:N')
    $s.VA_Issue_State = @('IssueKey:T', 'IssueID:T', 'Material:T', 'Period:T', 'Status:T', 'FirstDetected:D', 'ReviewedOn:D', 'DecisionOn:D', 'Decision:T', 'DueDate:D', 'ResolvedOn:D', 'ReopenedOn:D', 'Owner:T', 'RootCause:T', 'ExposureUSD:N', 'Tier:I', 'TierBasis:T', 'AlertGenerated:D', 'RoutedTo:T', 'RoutedOn:D', 'InterventionOn:D', 'Intervention:T', 'ReviewResult:T', 'Reviewer:T', 'ReviewDate:D', 'Playbook:T', 'PlaybookInvoked:T', 'LastRun:D')
    $s.VA_Issue_Events = @('EventID:I', 'LoggedAt:D', 'RunDate:D', 'EventDate:D', 'IssueID:T', 'IssueKey:T', 'Material:T', 'Period:T', 'EventType:T', 'Field:T', 'OldValue:T', 'NewValue:T', 'ExposureUSD:N', 'Actor:T', 'Source:T')
    $s.VA_Alerts = @('AlertID:T', 'IssueID:T', 'IssueKey:T', 'Material:T', 'Period:T', 'AlertNo:I', 'Tier:I', 'TierBasis:T', 'ExposureAtAlert:N', 'SourceAsOf:D', 'AlertGenerated:D', 'RoutedTo:T', 'RoutedOn:D', 'Playbook:T', 'PlaybookInvoked:T', 'ReviewedOn:D', 'InterventionOn:D', 'Intervention:T', 'ReviewResult:T', 'Reviewer:T', 'ReviewDate:D', 'ClosedOn:D', 'LastTier:I', 'LastExposure:N', 'LastRun:D')
    $s.VA_Threshold_Log = @('LogID:I', 'RunDate:D', 'Material:T', 'Tier2Alerts30d:I', 'WidenSigma:N', 'WidenPct:N', 'LogNote:T')
    $s.VA_KPI_History = @('SnapshotDate:D', 'YYPP:T', 'Metric:T', 'MetricValue:N', 'LoggedAt:D')
    return $s
}
function Get-StoreColumns([string]$table) { return @((Get-StoreSchema)[$table] | ForEach-Object { ($_ -split ':')[0] }) }
function Resolve-DataPath([string]$path) {
    if (-not $path) { $path = Get-RootPath (Get-Settings).paths.data }
    if (-not (Test-Path $path)) { throw "Data workbook not found: $path (run scripts\New-DataStore.ps1 first, or pass -DataPath)." }
    return (Resolve-Path $path).Path
}
function ConvertFrom-Cell($v, [string]$type) {
    if ($null -eq $v) { return $null }
    if ($v -is [string] -and $v.Trim() -eq '') { return $null }
    switch ($type) {
        'T' { if ($v -is [double] -and [math]::Floor($v) -eq $v -and [math]::Abs($v) -lt 1e15) { return ([long]$v).ToString() }; return ([string]$v).Trim() }
        'N' { return (Num $v) }
        'I' { return [int][math]::Round((Num $v)) }
        'D' { if ($v -is [double]) { return [datetime]::FromOADate($v) }; if ($v -is [datetime]) { return $v }; return (To-Date $v) }
        'B' { if ($v -is [bool]) { return $v }; return ([string]$v -match '^(1|true|yes|-1)$') }
    }
    return $v
}
function New-StoreRow([string]$table, [hashtable]$values) {
    $o = [ordered]@{}
    foreach ($c in (Get-StoreColumns $table)) { $o[$c] = $(if ($values.ContainsKey($c)) { $values[$c] } else { $null }) }
    return [pscustomobject]$o
}
# Reads every table of the store into memory: returns @{ Path; Tables = @{ name = List[pscustomobject] }; Dirty = @{} }
function Open-Store([string]$path) {
    $path = Resolve-DataPath $path
    Assert-NotLocked $path
    $schema = Get-StoreSchema
    $store = [pscustomobject]@{ Path = $path; Tables = @{}; Dirty = @{}; Stamp = (Get-Item -LiteralPath $path).LastWriteTimeUtc }
    $xl = New-HiddenExcel; $wb = $null
    try {
        $wb = $xl.Workbooks.Open($path, 0, $true)
        foreach ($t in $schema.Keys) {
            $list = New-Object System.Collections.Generic.List[object]
            $ws = $null; foreach ($s in $wb.Worksheets) { if ($s.Name -eq $t) { $ws = $s } }
            if ($ws) {
                $cols = @($schema[$t] | ForEach-Object { , ($_ -split ':') })
                $last = $ws.Cells.Item($ws.Rows.Count, 1).End(-4162).Row
                if ($last -ge 2) {
                    $v = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($last, $cols.Count)).Value2
                    for ($c = 0; $c -lt $cols.Count; $c++) { if ((Txt $v[1, ($c + 1)]) -ne $cols[$c][0]) { throw "Data workbook sheet '$t': column $($c + 1) is '$(Txt $v[1, ($c + 1)])', expected '$($cols[$c][0])'." } }
                    for ($r = 2; $r -le $last; $r++) {
                        $o = [ordered]@{}
                        for ($c = 0; $c -lt $cols.Count; $c++) { $o[$cols[$c][0]] = ConvertFrom-Cell $v[$r, ($c + 1)] $cols[$c][1] }
                        $list.Add([pscustomobject]$o)
                    }
                }
            }
            $store.Tables[$t] = $list
        }
    } finally { Close-Excel $xl $wb }
    return $store
}
function Get-Table($store, [string]$table) { return , $store.Tables[$table] }
function Set-Table($store, [string]$table, $rows) {
    $list = New-Object System.Collections.Generic.List[object]
    # no @($rows): in PowerShell 5.1 @() on a List[object] of PSObjects throws "Argument types do not match"
    if ($rows -is [System.Collections.IEnumerable] -and $rows -isnot [string]) { foreach ($r in $rows) { if ($null -ne $r) { $list.Add($r) } } } elseif ($null -ne $rows) { $list.Add($rows) }
    $store.Tables[$table] = $list; $store.Dirty[$table] = $true
}
function Add-Rows($store, [string]$table, $rows) {
    if ($rows -is [System.Collections.IEnumerable] -and $rows -isnot [string]) { foreach ($r in $rows) { if ($null -ne $r) { $store.Tables[$table].Add($r) } } } elseif ($null -ne $rows) { $store.Tables[$table].Add($rows) }
    $store.Dirty[$table] = $true
}
# Writes the changed tables back. Atomic: Save As a temporary file, then replace the original.
function Save-Store($store) {
    $dirty = @($store.Dirty.Keys)
    if ($dirty.Count -eq 0) { return }
    Assert-NotLocked $store.Path
    # optimistic concurrency: refuse to overwrite changes another process saved after this store was read
    if ((Get-Item -LiteralPath $store.Path).LastWriteTimeUtc -ne $store.Stamp) { throw "Data workbook $($store.Path) was changed by another process after it was read - rerun the step (nothing was written)." }
    $schema = Get-StoreSchema
    $tmp = Join-Path (Split-Path $store.Path) ('~tmp_' + [guid]::NewGuid().ToString('N') + '.xlsx')
    $xl = New-HiddenExcel; $wb = $null
    try {
        $wb = $xl.Workbooks.Open($store.Path, 0, $false)
        $xl.Calculation = -4135
        foreach ($t in $dirty) {
            $ws = Get-Sheet $wb $t
            $cols = @($schema[$t] | ForEach-Object { , ($_ -split ':') })
            [void]$ws.Cells.Clear()
            for ($c = 0; $c -lt $cols.Count; $c++) {
                $col = $ws.Columns.Item($c + 1)
                $col.NumberFormat = switch ($cols[$c][1]) { 'T' { '@' } 'D' { 'yyyy-mm-dd hh:mm' } 'N' { 'General' } default { 'General' } }
            }
            $rows = $store.Tables[$t]
            $arr = New-Object 'object[,]' ($rows.Count + 1), $cols.Count
            for ($c = 0; $c -lt $cols.Count; $c++) { $arr[0, $c] = $cols[$c][0] }
            for ($i = 0; $i -lt $rows.Count; $i++) {
                $r = $rows[$i]
                for ($c = 0; $c -lt $cols.Count; $c++) {
                    $x = $r.($cols[$c][0]); if ($null -eq $x) { continue }
                    switch ($cols[$c][1]) {
                        'T' { $arr[($i + 1), $c] = [string]$x }
                        'D' { $arr[($i + 1), $c] = ([datetime]$x).ToOADate() }
                        'B' { $arr[($i + 1), $c] = [bool]$x }
                        default { $arr[($i + 1), $c] = [double]$x }
                    }
                }
            }
            $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($rows.Count + 1, $cols.Count)).Value2 = $arr
            $ws.Rows.Item(1).Font.Bold = $true
        }
        $xl.Calculation = -4105
        try { $wb.RemovePersonalInformation = $true } catch { }
        $wb.SaveAs($tmp, 51)
    } finally { Close-Excel $xl $wb }
    Move-Item -LiteralPath $tmp -Destination $store.Path -Force
    $store.Dirty = @{}; $store.Stamp = (Get-Item -LiteralPath $store.Path).LastWriteTimeUtc
}
function Backup-Store([string]$path, [int]$keep = 10) {
    $bdir = Get-RootPath (Get-Settings).paths.backup; $null = New-Item -ItemType Directory -Force $bdir
    $bname = [IO.Path]::GetFileNameWithoutExtension($path)
    $dest = Join-Path $bdir ("{0} {1}.xlsx" -f $bname, (Get-Date -Format 'yyyyMMdd_HHmmss_fff'))
    Copy-Item -LiteralPath $path $dest
    Get-ChildItem $bdir -Filter '*.xlsx' | Where-Object { $_.BaseName -match ('^' + [regex]::Escape($bname) + ' \d{8}_\d{6}(_\d{3})?$') } | Sort-Object LastWriteTime -Descending | Select-Object -Skip $keep | Remove-Item -Force
    return $dest
}
# Last snapshot date per period (YYPP) of a history table, optionally up to a date
function Get-LastSnapshots($rows, $upTo = $null) {
    $h = @{}
    foreach ($r in $rows) { $d = $r.SnapshotDate; if ($null -eq $d) { continue }; if ($upTo -and $d -gt $upTo) { continue }; $p = $r.YYPP; if (-not $h.ContainsKey($p) -or $d -gt $h[$p]) { $h[$p] = $d } }
    return $h
}
# Reads ranges of a workbook through Excel (read-only): @{ key = 'Sheet!A1:B2' } -> @{ key = 2-D array (1-based) };
# a range 'Sheet!A5:*' means from A5 to the last used row / column of the sheet.
function Read-Ranges([string]$path, [hashtable]$ranges) {
    $res = @{}
    $xl = New-HiddenExcel; $wb = $null
    try {
        $wb = $xl.Workbooks.Open($path, 0, $true)
        foreach ($k in $ranges.Keys) {
            $sp = $ranges[$k].Split('!'); $sn = $sp[0].Trim("'"); $ws = if ($sn -match '^#(\d+)$') { $wb.Worksheets.Item([int]$Matches[1]) } else { $wb.Worksheets.Item($sn) }   # '#1' = first sheet
            $addr = $sp[1]
            if ($addr -match '^([A-Z]+)(\d+):\*$') {
                $u = $ws.UsedRange; $lr = $u.Row + $u.Rows.Count - 1; $lc = $u.Column + $u.Columns.Count - 1
                $rg = $ws.Range($ws.Range($Matches[1] + $Matches[2]), $ws.Cells.Item([math]::Max($lr, [int]$Matches[2]), $lc))
            } else { $rg = $ws.Range($addr) }
            $v = $rg.Value2
            if ($v -isnot [Array]) { $a = [Array]::CreateInstance([object], [int[]]@(1, 1), [int[]]@(1, 1)); $a.SetValue($v, 1, 1); $v = $a }
            $res[$k] = $v
        }
    } finally { Close-Excel $xl $wb }
    return $res
}

# ---------------- machine hours (shared by Build-HistoryReport, Update-KPI, Test-Template) ----------------
# Rule A: activity settings.machineHours.singleActivity carries the hours. Rule B (per cost center x period when rule A
# has no rows there): activities matching pairPattern (the '...U' member of a pair). Excluded activities are skipped.
# Input: the POSumm_Order_Detail rows of the store. Returns hashtables keyed 'cctr|yypp'.
function Get-MachineHours($rows) {
    $mh = (Get-Settings).machineHours
    $single = [string]$mh.singleActivity; $pair = [string]$mh.pairPattern; $excl = @($mh.exclude)
    $ld = @($rows | Where-Object { (Txt $_.'Activity Type') -notin '', '#' -and (Txt $_.'Cost Center') -notin '', '#' })
    $hasA = @{}
    foreach ($r in $ld) { if ((Txt $r.'Activity Type') -eq $single) { $c = Cc6 (Txt $r.'Cost Center'); if ($c) { $hasA["$c|$(Txt $r.Period)"] = $true } } }
    $res = @{ Hrs = @{}; Tgt = @{}; Plan = @{}; Orders = @{}; ConvA = @{}; ConvT = @{}; Rule = @{} }
    $ordSet = @{}
    foreach ($r in $ld) {
        $p = Txt $r.Period; $cc = Cc6 (Txt $r.'Cost Center'); if (-not $cc) { continue }
        $at = Txt $r.'Activity Type'; $k = "$cc|$p"
        if ($excl -contains $at) { continue }
        $res.ConvA[$k] = (Num $res.ConvA[$k]) + (Num $r.'Actual Amount'); $res.ConvT[$k] = (Num $res.ConvT[$k]) + (Num $r.'Target Amount')
        $isHrs = if ($hasA.ContainsKey($k)) { $at -eq $single } else { $at -match $pair }
        if (-not $isHrs) { continue }
        $res.Rule[$k] = if ($hasA.ContainsKey($k)) { 'A' } else { 'B' }
        $res.Hrs[$k] = (Num $res.Hrs[$k]) + (Num $r.'Actual Quantity'); $res.Tgt[$k] = (Num $res.Tgt[$k]) + (Num $r.'Target Quantity'); $res.Plan[$k] = (Num $res.Plan[$k]) + (Num $r.'Plan Quantity')
        if ((Num $r.'Actual Quantity') -ne 0) { $ordSet["$k|$(Txt $r.Order)"] = 1 }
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
