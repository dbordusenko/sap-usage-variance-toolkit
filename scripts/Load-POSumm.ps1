<#
.SYNOPSIS
  Loads the two export sheets of the workbook into Access:
    'Process Order Summarization'   -> POSumm_Material
    'Process Order Sum with Order'  -> POSumm_Order_Detail

.DESCRIPTION
  Default mode is a DRY RUN: reads both sheets and the Access table structure, shows how Excel columns map to Access
  columns and what would be replaced. Nothing is written until -Apply.

  With -Apply, for each table:
    1. backup : SELECT * INTO <table>_bak_<YYPP>_<yyyyMMdd_HHmmss>  (new table every run, old backups kept; -NoBackup skips)
    2. delete : rows of the same period (period column auto-detected, or -PeriodColumn)
    3. insert : all data rows (stops at 'Grand Total', skips blank rows)
    4. verify : row count and SUM(Actual Amount USD) vs Excel
  Steps 2-4 run in one transaction: committed only if step 4 ties (+-0.05); otherwise rolled back.

  Reads Excel through ACE OLEDB (Excel is not opened) - save the workbook first. Result: logs\load_result_<YYPP>.json.
  Columns are matched by name ignoring case, spaces and '_'; anything else goes into config\column-map.json.

.EXAMPLE
  .\scripts\Load-POSumm.ps1            # dry run
  .\scripts\Load-POSumm.ps1 -Apply     # load
#>
[CmdletBinding()]
param(
    [string]$ExcelPath,
    [string]$AccessPath,
    [string]$SapPeriod,          # e.g. 2027001; default = cell B2 of each sheet
    [string]$PeriodColumn,       # Access column that holds the period; default = auto-detect
    [string]$MapFile,            # default = config\column-map.json
    [switch]$Apply,
    [switch]$ReplaceAll,         # only if the table has NO period column: delete all rows before insert
    [switch]$NoBackup
)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
if (-not $MapFile) { $MapFile = Get-RootPath 'config\column-map.json' }
$ExcelPath = Resolve-WorkbookPath $ExcelPath
$AccessPath = Resolve-DatabasePath $AccessPath
$Jobs = @(
    @{ Sheet = 'Process Order Summarization'; Table = 'POSumm_Material' },
    @{ Sheet = 'Process Order Sum with Order'; Table = 'POSumm_Order_Detail' }
)
$PeriodNames = @('yypp', 'period', 'fiscalperiod', 'sapfiscalperiod', 'sapperiod', 'periodyypp', 'fiscalyearperiod', 'yyyyppp', 'perid')
Write-Host "Excel : $ExcelPath"
Write-Host "Access: $AccessPath"
Write-Host ("Mode  : " + $(if ($Apply) { 'APPLY (writes to Access)' } else { 'DRY RUN (nothing is written; add -Apply to load)' })) -ForegroundColor Cyan

function To-Number($v) {
    if ($null -eq $v -or $v -is [DBNull]) { return $null }
    $s = ([string]$v).Trim(); if ($s -eq '' -or $s -eq '-') { return $null }
    return (Num $s)
}
$TextTypes = @(129, 130, 200, 201, 202, 203); $IntTypes = @(2, 3, 16, 17, 18, 19, 20, 21); $NumTypes = @(4, 5); $DecTypes = @(6, 14, 131, 139); $DateTypes = @(7, 133, 134, 135)
function Convert-For($v, $col) {
    $t = [int]$col.DATA_TYPE
    if ($null -eq $v -or $v -is [DBNull]) { return [DBNull]::Value }
    $s = ([string]$v).Trim()
    if ($TextTypes -contains $t) {
        if ($s -eq '') { return [DBNull]::Value }
        $max = 0; if ($col.CHARACTER_MAXIMUM_LENGTH -isnot [DBNull]) { $max = [long]$col.CHARACTER_MAXIMUM_LENGTH }
        if ($max -gt 0 -and $max -lt 65536 -and $s.Length -gt $max) { $script:Truncated++; $s = $s.Substring(0, $max) }
        return $s
    }
    if ($s -eq '') { return [DBNull]::Value }
    if ($IntTypes -contains $t) { $r = [math]::Round((To-Number $s)); if ($t -eq 3) { return [int]$r }; if ($t -eq 2) { return [int16]$r }; if ($t -eq 17) { return [byte]$r }; return [long]$r }
    if ($NumTypes -contains $t) { return [double](To-Number $s) }
    if ($DecTypes -contains $t) { return [decimal](To-Number $s) }
    if ($DateTypes -contains $t) { $n = 0.0; if ([double]::TryParse($s, [ref]$n)) { return [DateTime]::FromOADate($n) }; return [DateTime]::Parse($s, $script:Inv) }
    if ($t -eq 11) { return [bool]($s -match '^(1|true|yes|-1)$') }
    return $s
}

$manual = @{}; $json = $null
if (Test-Path $MapFile) { $json = Get-Content $MapFile -Raw -Encoding UTF8 | ConvertFrom-Json; foreach ($p in $json.PSObject.Properties) { if ($p.Name -notlike '_*') { $manual[$p.Name] = $p.Value } } }
$stripZeros = @{}
if ($json -and $json._strip_leading_zeros) { foreach ($p in $json._strip_leading_zeros.PSObject.Properties) { $stripZeros[$p.Name] = @($p.Value) } }

$xc = Open-ExcelData $ExcelPath
$ac = Open-Access $AccessPath
$summary = [ordered]@{ run = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); excel = $ExcelPath; access = $AccessPath; applied = [bool]$Apply; tables = @() }
$failed = $false
try {
    Ensure-Tables $ac @('POSumm_Material', 'POSumm_Order_Detail')
    foreach ($job in $Jobs) {
        $sheet = $job.Sheet; $table = $job.Table
        Write-Host "`n=== $sheet  ->  $table ===" -ForegroundColor Green
        $script:Truncated = 0
        $stripCols = if ($stripZeros.ContainsKey($table)) { $stripZeros[$table] } else { @() }

        $hdrTop = Query $xc "SELECT * FROM [$sheet`$A1:B2]"
        $sheetPeriod = ([string]$hdrTop.Rows[1][1]).Trim()
        $sap = if ($SapPeriod) { $SapPeriod } else { $sheetPeriod }
        if ($sap -notmatch '^\d{7}$') { throw "Sheet '$sheet': period in B2 is '$sheetPeriod' (expected one period like 2027001)." }
        if ($SapPeriod -and $sheetPeriod -and $sheetPeriod -ne $SapPeriod) { throw "Sheet '$sheet' has period $sheetPeriod but -SapPeriod is $SapPeriod." }
        $yypp = Get-Yypp $sap

        $raw = Query $xc "SELECT * FROM [$sheet`$A5:BZ1048576]"
        $hdr = @{}
        for ($i = 0; $i -lt $raw.Columns.Count; $i++) { $h = ([string]$raw.Rows[0][$i]).Trim(); if ($h -ne '' -and -not $hdr.ContainsKey($h)) { $hdr[$h] = $i } }
        if (-not $hdr.ContainsKey('Plant Code')) { throw "Sheet '$sheet': row 5 does not look like the header row (no 'Plant Code')." }
        $rows = New-Object System.Collections.Generic.List[object]; $grand = $null
        for ($r = 1; $r -lt $raw.Rows.Count; $r++) {
            $first = ([string]$raw.Rows[$r][0]).Trim()
            if ($first -eq 'Grand Total') { $grand = $raw.Rows[$r]; break }
            $blank = $true; foreach ($x in $raw.Rows[$r].ItemArray) { if (-not ($x -is [DBNull]) -and ([string]$x).Trim() -ne '') { $blank = $false; break } }
            if (-not $blank) { $rows.Add($raw.Rows[$r]) }
        }
        $amtIdx = $hdr['Actual Amount USD']
        $xlSum = 0.0; foreach ($row in $rows) { $n = To-Number $row[$amtIdx]; if ($null -ne $n) { $xlSum += $n } }
        $gtSum = if ($grand) { To-Number $grand[$amtIdx] } else { $null }
        Write-Host ("Excel rows: {0}   period {1} -> YYPP {2}   Actual Amount USD: {3:N2}{4}" -f $rows.Count, $sap, $yypp, $xlSum, $(if ($null -ne $gtSum) { "  (Grand Total {0:N2})" -f $gtSum } else { '  (no Grand Total row)' }))
        if ($null -ne $gtSum -and [math]::Abs($gtSum - $xlSum) -gt 0.05) { throw "Sheet '$sheet': sum of rows $xlSum <> Grand Total $gtSum - export is incomplete." }

        $cols = $ac.GetOleDbSchemaTable([System.Data.OleDb.OleDbSchemaGuid]::Columns, @($null, $null, $table, $null))
        if ($cols.Rows.Count -eq 0) { throw "Table '$table' not found in $AccessPath." }
        $accCols = @($cols.Rows | Sort-Object { [int]$_.ORDINAL_POSITION })
        $pcol = $null
        if ($PeriodColumn) { $pcol = $accCols | Where-Object { $_.COLUMN_NAME -eq $PeriodColumn } | Select-Object -First 1; if (-not $pcol) { throw "Period column '$PeriodColumn' not found in $table." } }
        else { foreach ($pn in $PeriodNames) { $pcol = $accCols | Where-Object { (Norm $_.COLUMN_NAME) -eq $pn } | Select-Object -First 1; if ($pcol) { break } } }
        $periodValue = $null
        if ($pcol) {
            $pname = $pcol.COLUMN_NAME
            $sample = Query $ac "SELECT TOP 1 [$pname] FROM [$table] WHERE [$pname] IS NOT NULL"
            $useSap = $false
            if ($sample.Rows.Count -gt 0) { $useSap = (([string]$sample.Rows[0][0]).Trim().Length -eq 7) } elseif ((Norm $pname) -match 'sap|yyyyppp') { $useSap = $true }
            $periodValue = Convert-For $(if ($useSap) { $sap } else { $yypp }) $pcol
            Write-Host "Period column: [$pname] = $periodValue"
        } else { Write-Host "Period column: none found in $table (use -PeriodColumn, or -ReplaceAll)" -ForegroundColor Yellow }

        $tableMap = @{}; if ($manual.ContainsKey($table)) { foreach ($p in $manual[$table].PSObject.Properties) { $tableMap[$p.Name] = $p.Value } }
        $byNorm = @{}; foreach ($h in $hdr.Keys) { $byNorm[(Norm $h)] = $h }
        $map = @(); $unmappedAcc = @()
        foreach ($c in $accCols) {
            $name = $c.COLUMN_NAME
            if ($pcol -and $name -eq $pcol.COLUMN_NAME) { continue }
            $xh = $null
            $hit = $tableMap.GetEnumerator() | Where-Object { $_.Value -eq $name } | Select-Object -First 1
            if ($hit) { $xh = $hit.Key } elseif ($byNorm.ContainsKey((Norm $name))) { $xh = $byNorm[(Norm $name)] }
            if ($xh -and $hdr.ContainsKey($xh)) { $map += @{ Col = $c; Idx = $hdr[$xh]; Excel = $xh } } else { $unmappedAcc += $name }
        }
        $usedX = $map | ForEach-Object { $_.Excel }
        $unmappedX = @($hdr.Keys | Where-Object { $usedX -notcontains $_ })
        Write-Host ("Mapped columns: {0}" -f $map.Count)
        if ($unmappedAcc) { Write-Host ("Access columns with no Excel source (left empty): " + ($unmappedAcc -join ', ')) -ForegroundColor Yellow }
        if ($unmappedX) { Write-Host ("Excel columns not loaded (no Access column): " + ($unmappedX -join ', ')) -ForegroundColor Yellow }
        if ($map.Count -eq 0) { throw "No columns could be mapped for $table - fill config\column-map.json." }
        $accAmt = ($map | Where-Object { $_.Excel -eq 'Actual Amount USD' } | Select-Object -First 1)

        $where = if ($pcol) { " WHERE [$($pcol.COLUMN_NAME)] = ?" } else { '' }
        $cntCmd = $ac.CreateCommand(); $cntCmd.CommandText = "SELECT COUNT(*) FROM [$table]$where"
        if ($pcol) { [void]$cntCmd.Parameters.AddWithValue('p', $periodValue) }
        $before = [int]$cntCmd.ExecuteScalar()
        $total = [int](Query $ac "SELECT COUNT(*) FROM [$table]").Rows[0][0]
        Write-Host ("Access now: {0} rows total, {1} rows {2}" -f $total, $before, $(if ($pcol) { "for period $periodValue (will be replaced)" } else { '(whole table)' }))
        $res = [ordered]@{ table = $table; sheet = $sheet; sap_period = $sap; yypp = $yypp; excel_rows = $rows.Count; excel_actual_usd = [math]::Round($xlSum, 2)
            period_column = $(if ($pcol) { $pcol.COLUMN_NAME } else { $null }); rows_replaced = $before; unmapped_access = $unmappedAcc; unmapped_excel = $unmappedX }
        if (-not $Apply) { $res.status = 'dry-run'; $summary.tables += $res; continue }
        if (-not $pcol -and -not $ReplaceAll) { throw "$table has no period column: pass -PeriodColumn <name>, or -ReplaceAll." }

        if (-not $NoBackup) {
            $bak = "${table}_bak_${yypp}_" + (Get-Date -Format 'yyyyMMdd_HHmmss')
            if (Has-Table $ac $bak) { throw "Backup table $bak already exists - rerun in a second." }
            [void](Exec $ac "SELECT * INTO [$bak] FROM [$table]")
            Write-Host "Backup: $bak ($total rows)"; $res.backup = $bak
        }
        $tx = $ac.BeginTransaction()
        try {
            $del = $ac.CreateCommand(); $del.Transaction = $tx; $del.CommandText = "DELETE FROM [$table]$where"
            if ($pcol) { [void]$del.Parameters.AddWithValue('p', $periodValue) }
            $deleted = $del.ExecuteNonQuery()
            $insCols = @($map | ForEach-Object { "[$($_.Col.COLUMN_NAME)]" }); if ($pcol) { $insCols += "[$($pcol.COLUMN_NAME)]" }
            $ins = $ac.CreateCommand(); $ins.Transaction = $tx
            $ins.CommandText = "INSERT INTO [$table] (" + ($insCols -join ', ') + ") VALUES (" + ((1..$insCols.Count | ForEach-Object { '?' }) -join ', ') + ")"
            foreach ($m in $map) { [void]$ins.Parameters.Add((New-Object System.Data.OleDb.OleDbParameter("p$($ins.Parameters.Count)", [System.Data.OleDb.OleDbType]([int]$m.Col.DATA_TYPE)))) }
            if ($pcol) { [void]$ins.Parameters.Add((New-Object System.Data.OleDb.OleDbParameter('pp', [System.Data.OleDb.OleDbType]([int]$pcol.DATA_TYPE)))) }
            $n = 0; $ri = 0
            foreach ($row in $rows) {
                for ($k = 0; $k -lt $map.Count; $k++) {
                    try {
                        $v = Convert-For $row[$map[$k].Idx] $map[$k].Col
                        if ($v -is [string] -and $stripCols -contains $map[$k].Col.COLUMN_NAME -and $v -match '^0+\d') { $v = $v.TrimStart('0'); if ($v -eq '') { $v = '0' } }
                        $ins.Parameters[$k].Value = $v
                    } catch { throw "Excel row $($ri + 6), column '$($map[$k].Excel)': $($_.Exception.Message)" }
                }
                if ($pcol) { $ins.Parameters[$map.Count].Value = $periodValue }
                [void]$ins.ExecuteNonQuery(); $n++; $ri++
            }
            $chk = $ac.CreateCommand(); $chk.Transaction = $tx
            $sumExpr = if ($accAmt) { "SUM([$($accAmt.Col.COLUMN_NAME)])" } else { 'NULL' }
            $chk.CommandText = "SELECT COUNT(*), $sumExpr FROM [$table]$where"
            if ($pcol) { [void]$chk.Parameters.AddWithValue('p', $periodValue) }
            $rd = $chk.ExecuteReader(); [void]$rd.Read()
            $after = [int]$rd.GetValue(0); $accSum = if ($rd.IsDBNull(1)) { $null } else { [double]$rd.GetValue(1) }; $rd.Close()
            $ok = ($after -eq $rows.Count) -and ($null -ne $accSum) -and ([math]::Abs($accSum - $xlSum) -le 0.05)
            if ($ok) { $tx.Commit() } else { $tx.Rollback() }
        } catch { $tx.Rollback(); throw }
        Write-Host ("Deleted {0}, inserted {1}. Access {2} rows, Actual Amount USD {3}. {4}" -f $deleted, $n, $after, $(if ($null -ne $accSum) { '{0:N2}' -f $accSum } else { 'n/a' }),
            $(if ($ok) { 'TIES - committed' } else { 'DOES NOT TIE - ROLLED BACK, Access unchanged' })) -ForegroundColor $(if ($ok) { 'Green' } else { 'Red' })
        if ($script:Truncated) { Write-Host "Warning: $($script:Truncated) text values were truncated to the Access field size." -ForegroundColor Yellow }
        $res.committed = $ok; $res.rows_deleted = $deleted; $res.rows_inserted = $n; $res.access_rows = $after
        $res.access_actual_usd = $(if ($null -ne $accSum) { [math]::Round($accSum, 2) } else { $null }); $res.truncated_values = $script:Truncated
        $res.status = $(if ($ok) { 'PASS' } else { 'FAIL' }); if (-not $ok) { $failed = $true }
        $summary.tables += $res
    }
} finally { $xc.Close(); $ac.Close() }

$logs = Get-RootPath $Cfg.paths.logs; $null = New-Item -ItemType Directory -Force $logs
$out = Join-Path $logs ("load_result_{0}.json" -f ($summary.tables | Select-Object -First 1).yypp)
$summary | ConvertTo-Json -Depth 5 | Set-Content -Path $out -Encoding UTF8
Write-Host "`nSummary written to $out"
if ($failed) { exit 2 }
