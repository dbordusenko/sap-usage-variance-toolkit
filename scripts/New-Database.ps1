<#
.SYNOPSIS
  Creates an empty Access database with every table used by the toolkit (ADOX + DDL from Common.ps1).

.DESCRIPTION
  Tables: POSumm_Material, POSumm_Order_Detail (load targets, one row per export line, column [Period] = YYPP),
  VA_Equipment, VA_Hist_Usage, VA_Hist_Conversion, VA_Hist_CCTR_Spend, VA_Hist_UnitCost, VA_Issue_State,
  VA_Issue_Events, VA_Alerts, VA_Threshold_Log, VA_KPI_History. Saved queries qVA_* are (re)created by
  Snapshot-History.ps1. An existing file is never overwritten unless -Force is given (then it is first copied to backup\).

.EXAMPLE
  .\scripts\New-Database.ps1
  .\scripts\New-Database.ps1 -AccessPath .\test.accdb -Force
#>
[CmdletBinding()]
param([string]$AccessPath, [switch]$Force)
. "$PSScriptRoot\Common.ps1"

if (-not $AccessPath) { $AccessPath = Get-RootPath (Get-Settings).paths.database }
$AccessPath = [IO.Path]::GetFullPath($AccessPath)
if (Test-Path $AccessPath) {
    if (-not $Force) { throw "Database already exists: $AccessPath (use -Force to replace it; a copy goes to backup\)." }
    $bdir = Get-RootPath (Get-Settings).paths.backup; $null = New-Item -ItemType Directory -Force $bdir
    Copy-Item -LiteralPath $AccessPath (Join-Path $bdir ("{0} {1}.accdb" -f [IO.Path]::GetFileNameWithoutExtension($AccessPath), (Get-Date -Format 'yyyyMMdd_HHmmss')))
    Remove-Item -LiteralPath $AccessPath -Force
}
$null = New-Item -ItemType Directory -Force (Split-Path $AccessPath)

$prov = Get-AceProvider
$cat = New-Object -ComObject ADOX.Catalog
try { [void]$cat.Create("Provider=$prov;Data Source=$AccessPath;Jet OLEDB:Engine Type=6") }
finally { try { $cat.ActiveConnection.Close() } catch { }; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cat) }

$ac = Open-Access $AccessPath
try {
    $ddl = Get-TableDdl
    Ensure-Tables $ac @($ddl.Keys)
    # equipment list from settings
    $s = Get-Settings; $i = 0
    $ins = New-Cmd $ac 'INSERT INTO VA_Equipment (CCTR, Equipment, InList, SortOrder) VALUES (?, ?, ?, ?)' @($TW, $TW, $TB, $TS)
    foreach ($e in $s.equipment) { $i++; [void](Invoke-Cmd $ins @([string]$e.cctr, [string]$e.name, $true, $i)) }
    Write-Host "Equipment list: $i cost centers from config\settings.json"
} finally { $ac.Close() }
Write-Host "Database created: $AccessPath ($prov)" -ForegroundColor Green
