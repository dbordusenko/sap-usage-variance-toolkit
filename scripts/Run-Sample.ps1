<#
.SYNOPSIS
  Replays the synthetic sample (sample-data\, 5 snapshots of FY2027 P001-P003) through the full weekly cycle.

.DESCRIPTION
  1 builds template\Variance Template.xlsx if it is missing (Build-Template.ps1)
  2 creates a new empty database (New-Database.ps1 -Force; an existing one is copied to backup\ first)
  3 copies the template to the working workbook (an existing workbook is copied to backup\ first)
  4 for every snapshot in date order: Import-Inputs -> Run-Weekly -RunDate <snapshot date> -> Apply-DemoUserActions
  Stops at the first failure. -WorkbookPath / -AccessPath allow a replay into other files (used by Test-Template.ps1).

.EXAMPLE
  .\scripts\Run-Sample.ps1
#>
[CmdletBinding()]
param([string]$WorkbookPath, [string]$AccessPath, [string]$SampleDir)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
if (-not $WorkbookPath) { $WorkbookPath = Get-RootPath $Cfg.paths.workbook }
if (-not $AccessPath) { $AccessPath = Get-RootPath $Cfg.paths.database }
if (-not $SampleDir) { $SampleDir = Get-RootPath 'sample-data' }
$WorkbookPath = [IO.Path]::GetFullPath($WorkbookPath); $AccessPath = [IO.Path]::GetFullPath($AccessPath)
$exe = Join-Path $PSHOME 'powershell.exe'
function Invoke-Step([string]$name, [string[]]$a) {
    Write-Host "`n>>> $name $($a -join ' ')" -ForegroundColor Cyan
    & $exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot $name) @a
    if ($LASTEXITCODE -ne 0) { throw "$name failed (exit $LASTEXITCODE)." }
}
$t0 = Get-Date
$tpl = Get-RootPath $Cfg.paths.template
if (-not (Test-Path $tpl)) { Invoke-Step 'Build-Template.ps1' @() }
Invoke-Step 'New-Database.ps1' @('-AccessPath', $AccessPath, '-Force')
if (Test-Path $WorkbookPath) { Assert-NotLocked $WorkbookPath; Backup-Workbook $WorkbookPath; Remove-Item -LiteralPath $WorkbookPath -Force }
$null = New-Item -ItemType Directory -Force (Split-Path $WorkbookPath)
Copy-Item -LiteralPath $tpl $WorkbookPath
$snaps = @(Get-ChildItem $SampleDir -Directory | Where-Object { Test-Path (Join-Path $_.FullName 'meta.json') } | ForEach-Object {
        $m = Get-Content (Join-Path $_.FullName 'meta.json') -Raw -Encoding UTF8 | ConvertFrom-Json
        [pscustomobject]@{ Dir = $_.FullName; Date = [string]$m.snapshotDate; Sap = [string]$m.sapPeriod } } | Sort-Object Date)
if (-not $snaps) { throw "No snapshots in $SampleDir - run scripts\New-SampleData.ps1." }
foreach ($s in $snaps) {
    Write-Host ("`n========== snapshot {0} (period {1}) ==========" -f $s.Date, $s.Sap) -ForegroundColor Green
    Invoke-Step 'Import-Inputs.ps1' @('-InputDir', $s.Dir, '-WorkbookPath', $WorkbookPath)
    $cc = Join-Path (Get-RootPath $Cfg.paths.inputs) "CCTR $(Get-Yypp $s.Sap).xlsx"
    $a = @('-WorkbookPath', $WorkbookPath, '-AccessPath', $AccessPath, '-RunDate', $s.Date); if (Test-Path $cc) { $a += @('-CctrReport', $cc) }
    Invoke-Step 'Run-Weekly.ps1' $a
    Invoke-Step 'Apply-DemoUserActions.ps1' @('-WorkbookPath', $WorkbookPath, '-RunDate', $s.Date)
}
Write-Host ("`nSample replay finished in {0:N0} min: {1} snapshots. Workbook: {2}; database: {3}" -f ((Get-Date) - $t0).TotalMinutes, $snaps.Count, $WorkbookPath, $AccessPath) -ForegroundColor Green
