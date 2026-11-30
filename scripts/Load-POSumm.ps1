<#
.SYNOPSIS
  Loads the two export sheets of the workbook into the data workbook (Excel only):
    'Process Order Summarization'   -> sheet POSumm_Material
    'Process Order Sum with Order'  -> sheet POSumm_Order_Detail

.DESCRIPTION
  Default mode is a DRY RUN: reads both export sheets, shows how Excel columns map to the store columns and how many rows
  of the period would be replaced. Nothing is written until -Apply.
  With -Apply: 1 copy of the data workbook to backup\ (last 10 kept); 2 rows of the same period replaced in memory;
  3 data workbook saved (atomically); 4 tie-out: the saved store is read again and row count and SUM(Actual Amount USD)
  per table must equal the export (+-0.05). If it does not tie, the backup copy is restored and the run fails.
  Columns are matched by name ignoring case, spaces and '_'; anything else goes into config\column-map.json.
  Result: logs\load_result_<YYPP>.json (used by the Run-Weekly gate and the Run Log). Save the workbook first.

.EXAMPLE
  .\scripts\Load-POSumm.ps1            # dry run
  .\scripts\Load-POSumm.ps1 -Apply     # load
#>
[CmdletBinding()]
param([string]$ExcelPath, [string]$DataPath, [string]$SapPeriod, [string]$MapFile, [switch]$Apply)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
if (-not $MapFile) { $MapFile = Get-RootPath 'config\column-map.json' }
$ExcelPath = Resolve-WorkbookPath $ExcelPath
$DataPath = Resolve-DataPath $DataPath
Assert-NotLocked $ExcelPath
$Jobs = @(
    @{ Sheet = 'Process Order Summarization'; Table = 'POSumm_Material' },
    @{ Sheet = 'Process Order Sum with Order'; Table = 'POSumm_Order_Detail' }
)
Write-Host "Excel : $ExcelPath`nData  : $DataPath"
Write-Host ("Mode  : " + $(if ($Apply) { 'APPLY (writes to the data workbook)' } else { 'DRY RUN (nothing is written; add -Apply to load)' })) -ForegroundColor Cyan

$manual = @{}; $json = $null
if (Test-Path $MapFile) { $json = Get-Content $MapFile -Raw -Encoding UTF8 | ConvertFrom-Json; foreach ($p in $json.PSObject.Properties) { if ($p.Name -notlike '_*') { $manual[$p.Name] = $p.Value } } }
$stripZeros = @{}
if ($json -and $json._strip_leading_zeros) { foreach ($p in $json._strip_leading_zeros.PSObject.Properties) { $stripZeros[$p.Name] = @($p.Value) } }
$schema = Get-StoreSchema

$rd = @{}; foreach ($j in $Jobs) { $rd["$($j.Table)|top"] = "'$($j.Sheet)'!A1:B2"; $rd["$($j.Table)|data"] = "'$($j.Sheet)'!A5:*" }
$x = Read-Ranges $ExcelPath $rd
$store = Open-Store $DataPath
$summary = [ordered]@{ run = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); excel = $ExcelPath; data = $DataPath; applied = [bool]$Apply; tables = @() }
$prepared = @()
foreach ($job in $Jobs) {
    $sheet = $job.Sheet; $table = $job.Table
    Write-Host "`n=== $sheet  ->  $table ===" -ForegroundColor Green
    $top = $x["$table|top"]; $sheetPeriod = Txt $top[2, 2]
    $sap = if ($SapPeriod) { $SapPeriod } else { $sheetPeriod }
    if ($sap -notmatch '^\d{7}$') { throw "Sheet '$sheet': period in B2 is '$sheetPeriod' (expected one period like 2027001)." }
    if ($SapPeriod -and $sheetPeriod -and $sheetPeriod -ne $SapPeriod) { throw "Sheet '$sheet' has period $sheetPeriod but -SapPeriod is $SapPeriod." }
    $yypp = Get-Yypp $sap
    $v = $x["$table|data"]; $nr = $v.GetLength(0); $nc = $v.GetLength(1)
    $hdr = @{}; for ($c = 1; $c -le $nc; $c++) { $h = Txt $v[1, $c]; if ($h -ne '' -and -not $hdr.ContainsKey($h)) { $hdr[$h] = $c } }
    if (-not $hdr.ContainsKey('Plant Code')) { throw "Sheet '$sheet': row 5 does not look like the header row (no 'Plant Code')." }
    $rows = New-Object System.Collections.Generic.List[int]; $grand = 0
    for ($r = 2; $r -le $nr; $r++) {
        if ((Txt $v[$r, 1]) -eq 'Grand Total') { $grand = $r; break }
        $blank = $true; for ($c = 1; $c -le $nc; $c++) { if ((Txt $v[$r, $c]) -ne '') { $blank = $false; break } }
        if (-not $blank) { $rows.Add($r) }
    }
    $amtC = $hdr['Actual Amount USD']
    $xlSum = 0.0; foreach ($r in $rows) { $xlSum += (Num $v[$r, $amtC]) }
    $gtSum = if ($grand) { Num $v[$grand, $amtC] } else { $null }
    Write-Host ("Excel rows: {0}   period {1} -> YYPP {2}   Actual Amount USD: {3:N2}{4}" -f $rows.Count, $sap, $yypp, $xlSum, $(if ($null -ne $gtSum) { "  (Grand Total {0:N2})" -f $gtSum } else { '  (no Grand Total row)' }))
    if ($null -ne $gtSum -and [math]::Abs($gtSum - $xlSum) -gt 0.05) { throw "Sheet '$sheet': sum of rows $xlSum <> Grand Total $gtSum - export is incomplete." }

    # mapping store column <- Excel header
    $cols = @($schema[$table] | ForEach-Object { , ($_ -split ':') })
    $tableMap = @{}; if ($manual.ContainsKey($table)) { foreach ($p in $manual[$table].PSObject.Properties) { $tableMap[$p.Name] = $p.Value } }
    $byNorm = @{}; foreach ($h in $hdr.Keys) { $byNorm[(Norm $h)] = $h }
    $map = @(); $unmappedStore = @()
    foreach ($c in $cols) {
        $name = $c[0]; if ($name -eq 'Period') { continue }
        $xh = $null
        $hit = $tableMap.GetEnumerator() | Where-Object { $_.Value -eq $name } | Select-Object -First 1
        if ($hit) { $xh = $hit.Key } elseif ($byNorm.ContainsKey((Norm $name))) { $xh = $byNorm[(Norm $name)] }
        if ($xh -and $hdr.ContainsKey($xh)) { $map += @{ Col = $name; Type = $c[1]; Idx = $hdr[$xh]; Excel = $xh } } else { $unmappedStore += $name }
    }
    $usedX = $map | ForEach-Object { $_.Excel }
    $unmappedX = @($hdr.Keys | Where-Object { $usedX -notcontains $_ })
    Write-Host ("Mapped columns: {0}" -f $map.Count)
    if ($unmappedStore) { Write-Host ("Store columns with no Excel source (left empty): " + ($unmappedStore -join ', ')) -ForegroundColor Yellow }
    if ($unmappedX) { Write-Host ("Excel columns not loaded (no store column): " + ($unmappedX -join ', ')) -ForegroundColor Yellow }
    if ($map.Count -eq 0) { throw "No columns could be mapped for $table - fill config\column-map.json." }
    $before = @($store.Tables[$table] | Where-Object { $_.Period -eq $yypp }).Count
    Write-Host ("Store now: {0} rows total, {1} rows for period {2} (will be replaced)" -f $store.Tables[$table].Count, $before, $yypp)
    $res = [ordered]@{ table = $table; sheet = $sheet; sap_period = $sap; yypp = $yypp; excel_rows = $rows.Count; excel_actual_usd = [math]::Round($xlSum, 2)
        period_column = 'Period'; rows_replaced = $before; unmapped_store = $unmappedStore; unmapped_excel = $unmappedX }
    $strip = if ($stripZeros.ContainsKey($table)) { $stripZeros[$table] } else { @() }
    $newRows = New-Object System.Collections.Generic.List[object]
    foreach ($r in $rows) {
        $h = @{ Period = $yypp }
        foreach ($m in $map) {
            try {
                $val = ConvertFrom-Cell $v[$r, $m.Idx] $m.Type
                if ($val -is [string] -and $strip -contains $m.Col -and $val -match '^0+\d') { $val = $val.TrimStart('0'); if ($val -eq '') { $val = '0' } }
                $h[$m.Col] = $val
            } catch { throw "Excel row $($r + 4) of '$sheet', column '$($m.Excel)': $($_.Exception.Message)" }
        }
        $newRows.Add((New-StoreRow $table $h))
    }
    $prepared += @{ Table = $table; Yypp = $yypp; Rows = $newRows; Res = $res; XlSum = $xlSum }
    $summary.tables += $res
}

$failed = $false
if ($Apply) {
    $bak = Backup-Store $DataPath
    Write-Host "`nBackup of the data workbook: $bak"
    foreach ($p in $prepared) {
        $keep = New-Object System.Collections.Generic.List[object]
        foreach ($r in $store.Tables[$p.Table]) { if ($r.Period -ne $p.Yypp) { $keep.Add($r) } }
        foreach ($r in $p.Rows) { $keep.Add($r) }
        Set-Table $store $p.Table $keep
    }
    Save-Store $store
    # tie-out on the SAVED store
    $chk = Open-Store $DataPath
    foreach ($p in $prepared) {
        $t = @($chk.Tables[$p.Table] | Where-Object { $_.Period -eq $p.Yypp })
        $sum = 0.0; foreach ($r in $t) { $sum += (Num $r.'Actual Amount') }
        $ok = ($t.Count -eq $p.Rows.Count) -and ([math]::Abs($sum - $p.XlSum) -le 0.05)
        $p.Res.rows_after = $t.Count; $p.Res.store_actual_usd = [math]::Round($sum, 2); $p.Res.backup = (Split-Path $bak -Leaf)
        $p.Res.status = $(if ($ok) { 'PASS' } else { 'FAIL' }); $p.Res.committed = $ok
        Write-Host ("{0}: store {1} rows, Actual Amount USD {2:N2} vs export {3} rows, {4:N2}. {5}" -f $p.Table, $t.Count, $sum, $p.Rows.Count, $p.XlSum, $(if ($ok) { 'TIES - committed' } else { 'DOES NOT TIE' })) -ForegroundColor $(if ($ok) { 'Green' } else { 'Red' })
        if (-not $ok) { $failed = $true }
    }
    if ($failed) {
        Copy-Item -LiteralPath $bak $DataPath -Force
        foreach ($p in $prepared) { $p.Res.committed = $false }
        Write-Host 'Load ROLLED BACK - the data workbook was restored from the backup copy.' -ForegroundColor Red
    }
} else { foreach ($p in $prepared) { $p.Res.status = 'dry-run' } }

$logs = Get-RootPath $Cfg.paths.logs; $null = New-Item -ItemType Directory -Force $logs
$out = Join-Path $logs ("load_result_{0}.json" -f ($summary.tables | Select-Object -First 1).yypp)
$summary | ConvertTo-Json -Depth 5 | Set-Content -Path $out -Encoding UTF8
Write-Host "`nSummary written to $out"
if ($failed) { exit 2 }
