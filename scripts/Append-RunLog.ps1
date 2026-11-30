<#
.SYNOPSIS
  Appends (or replaces) the row of this run in the workbook sheet 'Run Log'.

.DESCRIPTION
  Key = run date + fiscal period: a rerun on the same date replaces the row. Values come from the sheet 'Checks', the load
  result logs\load_result_<YYPP>.json and the issue register result logs\uv_result_<YYPP>.json.
  Validation status = PASS when both tables tied in the load (or the load was skipped and the data workbook already holds the period)
  and no check failed. Failed checks: BOM vs SAP > 1 %, component not in BOM, missing Target CPU, component = plant code,
  formula errors, tie-out, capacity, Not issued lines (to be cleared before close).

.EXAMPLE
  .\scripts\Append-RunLog.ps1 -RunDate 2026-12-31 -Notes 'month-end'
#>
[CmdletBinding()]
param([string]$WorkbookPath, [datetime]$RunDate = (Get-Date).Date, [string]$Notes = '')
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
$WorkbookPath = Resolve-WorkbookPath $WorkbookPath
Assert-NotLocked $WorkbookPath
$logs = Get-RootPath $Cfg.paths.logs
Backup-Workbook $WorkbookPath
$xl = New-HiddenExcel; $wb = $null
try {
    $wb = Open-WorkbookRW $xl $WorkbookPath
    $c = $wb.Worksheets.Item('Checks'); $rp = $wb.Worksheets.Item('Report Pivot')
    $sap = Txt $rp.Range('B2').Value2; $yypp = if ($sap -match '^\d{7}$') { Get-Yypp $sap } else { '' }
    function CV([string]$a) { return (Num $c.Range($a).Value2) }
    $failed = @()
    if ((CV 'N5') -gt 0) { $failed += "BOM vs SAP > 1%: $(CV 'N5')" }
    if ((CV 'N6') -gt 0) { $failed += "not in BOM: $(CV 'N6')" }
    if ((CV 'N7') -gt 0) { $failed += "no Target CPU: $(CV 'N7')" }
    if ((CV 'C11') -gt 0) { $failed += "component = plant code: $(CV 'C11')" }
    if ((CV 'C13') -gt 0) { $failed += "formula errors: $(CV 'C13')" }
    if ([math]::Abs((CV 'B14')) -gt 0.01) { $failed += "tie-out $(CV 'B14')" }
    if ((Txt $c.Range('D12').Text) -like 'EXCEEDED*') { $failed += 'capacity exceeded' }
    if ((CV 'C6') -gt 0) { $failed += "Not issued: $(CV 'C6') lines" }
    $load = $null; $lf = Join-Path $logs "load_result_$yypp.json"
    if (Test-Path $lf) { $load = Get-Content $lf -Raw -Encoding UTF8 | ConvertFrom-Json }
    $loadOk = $load -and $load.applied -and (@($load.tables | Where-Object { $_.status -eq 'PASS' }).Count -eq 2)
    $uv = $null; $uf = Join-Path $logs "uv_result_$yypp.json"; if (Test-Path $uf) { $uv = Get-Content $uf -Raw -Encoding UTF8 | ConvertFrom-Json }
    $status = if ($loadOk -and @($failed | Where-Object { $_ -notlike 'Not issued*' }).Count -eq 0) { 'PASS' } elseif (-not $loadOk) { 'FAIL (load)' } else { 'FAIL' }
    $od = if ($load) { ($load.tables | Where-Object { $_.table -eq 'POSumm_Order_Detail' }).excel_rows } else { $null }
    $ma = if ($load) { ($load.tables | Where-Object { $_.table -eq 'POSumm_Material' }).excel_rows } else { $null }
    $bak = if ($load) { (@($load.tables | ForEach-Object { $_.backup }) | Where-Object { $_ }) -join ', ' } else { '' }
    $note = @(); if ($bak) { $note += "Data workbook backup: $bak" }; if ($loadOk) { $note += 'Data workbook = export: TIES (rows and Actual Amount USD)' }
    if ($uv) { $note += "UV: created $($uv.created), closed $($uv.closed), reopened $($uv.reopened); Tier 1 $($uv.tier1), Tier 2 $($uv.tier2)" }
    if ($Notes) { $note += $Notes }
    $ws = $wb.Worksheets.Item('Run Log')
    $last = 1; $colA = $ws.Range('A2:B5000').Value2
    $target = 0
    for ($i = 1; $i -le 4999; $i++) {
        if ($null -eq $colA[$i, 1] -or (Txt $colA[$i, 1]) -eq '') { break }
        $last = $i + 1
        $d = To-Date $colA[$i, 1]
        if ($d -and $d -eq $RunDate.Date -and (Txt $colA[$i, 2]) -eq $sap) { $target = $i + 1 }
    }
    if (-not $target) { $target = $last + 1 }
    $stamp = $RunDate.Date.Add((Get-Date).TimeOfDay)
    Put-Block $ws $target 1 @(, @($stamp, $sap, $yypp, $status, $(if ($failed) { $failed -join '; ' } else { 'none' }), $od, $ma,
        (CV 'B4'), (CV 'B5'), (CV 'B6'), (CV 'B7'), (CV 'B8'), $(if ($uv) { [double]$uv.commentsWritten } else { $null }), $(if ($uv) { [double]$uv.reviewedKept } else { $null }), ($note -join '. ')))
    $wb.Save()
    Write-Host "Run Log row $target : $status; failed checks: $(if ($failed) { $failed -join '; ' } else { 'none' })" -ForegroundColor Green
} finally { Close-Excel $xl $wb }
