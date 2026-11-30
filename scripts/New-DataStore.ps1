<#
.SYNOPSIS
  Creates the empty data workbook (settings.paths.data, default 'Variance Data.xlsx'): one sheet per table with the
  header row, plus the equipment list from config\settings.json. Only Excel is needed.

.DESCRIPTION
  Tables (sheets): POSumm_Material, POSumm_Order_Detail (loaded exports, column Period = YYPP), VA_Equipment,
  VA_Hist_Usage, VA_Hist_Conversion, VA_Hist_CCTR_Spend, VA_Hist_UnitCost, VA_Issue_State, VA_Issue_Events, VA_Alerts,
  VA_Threshold_Log, VA_KPI_History (columns: Common.ps1 Get-StoreSchema). The scripts own these sheets - do not edit
  them by hand. An existing file is never overwritten unless -Force is given (then it is first copied to backup\).

.EXAMPLE
  .\scripts\New-DataStore.ps1
  .\scripts\New-DataStore.ps1 -DataPath $env:TEMP\test.xlsx -Force
#>
[CmdletBinding()]
param([string]$DataPath, [switch]$Force)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
if (-not $DataPath) { $DataPath = Get-RootPath $Cfg.paths.data }
$DataPath = [IO.Path]::GetFullPath($DataPath)
if (Test-Path $DataPath) {
    if (-not $Force) { throw "Data workbook already exists: $DataPath (use -Force to replace it; a copy goes to backup\)." }
    Assert-NotLocked $DataPath
    [void](Backup-Store $DataPath)
    Remove-Item -LiteralPath $DataPath -Force
}
$null = New-Item -ItemType Directory -Force (Split-Path $DataPath)
$schema = Get-StoreSchema
$xl = New-HiddenExcel; $wb = $null
try {
    $wb = $xl.Workbooks.Add()
    $names = @('About') + @($schema.Keys)
    while ($wb.Worksheets.Count -lt $names.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    for ($i = 0; $i -lt $names.Count; $i++) { $wb.Worksheets.Item($i + 1).Name = $names[$i] }
    $ab = $wb.Worksheets.Item('About')
    Put-Block $ab 1 1 @(@('Data store of the variance toolkit (history, issue log, alerts, KPI history).'), @('Written only by the scripts in scripts\ - do not edit the table sheets by hand.'), @('One sheet per table, headers in row 1. Columns and types: scripts\Common.ps1, Get-StoreSchema.'))
    $ab.Range('A1').Font.Bold = $true
    foreach ($t in $schema.Keys) {
        $ws = $wb.Worksheets.Item($t)
        $cols = Get-StoreColumns $t
        Put-Block $ws 1 1 @(, $cols)
        $ws.Rows.Item(1).Font.Bold = $true
    }
    try { $wb.RemovePersonalInformation = $true } catch { }
    $wb.SaveAs($DataPath, 51)
} finally { Close-Excel $xl $wb }
# equipment list
$store = Open-Store $DataPath
$i = 0; $rows = foreach ($e in $Cfg.equipment) { $i++; New-StoreRow 'VA_Equipment' @{ CCTR = [string]$e.cctr; Equipment = [string]$e.name; InList = $true; SortOrder = $i } }
Set-Table $store 'VA_Equipment' $rows
Save-Store $store
Write-Host "Data workbook created: $DataPath ($($schema.Count) tables, $i equipment from config\settings.json)" -ForegroundColor Green
