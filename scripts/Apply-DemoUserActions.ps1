<#
.SYNOPSIS
  DEMO ONLY - types the scripted "user" inputs of sample-data\user-actions.json into 'UV Comments' (status, review,
  intervention, decision), as a user would between two weekly runs. Used by Run-Sample.ps1; never part of a real cycle.

.DESCRIPTION
  Applies every action whose applyAfter equals -RunDate (the run that just finished) to the row with that Issue ID.
  Field names = UV Comments headers (short form): Status, Reviewed on, Owner group, Decision on, Decision, Due date,
  Root cause, Intervention on, Intervention, Review result, Reviewer, Review date, Playbook invoked.

.EXAMPLE
  .\scripts\Apply-DemoUserActions.ps1 -RunDate 2026-12-08
#>
[CmdletBinding()]
param([string]$WorkbookPath, [Parameter(Mandatory)][datetime]$RunDate, [string]$ActionsFile)
. "$PSScriptRoot\Common.ps1"
$WorkbookPath = Resolve-WorkbookPath $WorkbookPath
if (-not $ActionsFile) { $ActionsFile = Get-RootPath 'sample-data\user-actions.json' }
$acts = @((Get-Content $ActionsFile -Raw -Encoding UTF8 | ConvertFrom-Json).actions | Where-Object { $_.applyAfter -eq (DStr $RunDate) })
if (-not $acts) { Write-Host "Demo user actions after $(DStr $RunDate): none"; return }
$Col = @{ 'Status' = 4; 'Reviewed on' = 8; 'Owner group' = 18; 'Decision on' = 19; 'Decision' = 20; 'Due date' = 21; 'Root cause' = 22; 'Intervention on' = 36; 'Intervention' = 37
    'Review result' = 38; 'Reviewer' = 39; 'Review date' = 40; 'Playbook invoked' = 42 }
$dateFields = @('Reviewed on', 'Decision on', 'Due date', 'Intervention on', 'Review date')
Assert-NotLocked $WorkbookPath
$xl = New-HiddenExcel; $wb = $null
try {
    $wb = Open-WorkbookRW $xl $WorkbookPath
    $ws = $wb.Worksheets.Item('UV Comments')
    $ids = $ws.Range('Q2:Q1000').Value2
    foreach ($a in $acts) {
        $row = 0; for ($i = 1; $i -le 999; $i++) { if ((Txt $ids[$i, 1]) -eq $a.issueId) { $row = $i + 1; break } }
        if (-not $row) { Write-Host "  $($a.issueId): not in UV Comments - skipped" -ForegroundColor Yellow; continue }
        foreach ($p in $a.fields.PSObject.Properties) {
            if (-not $Col.ContainsKey($p.Name)) { throw "Unknown field '$($p.Name)' in $ActionsFile" }
            $v = if ($dateFields -contains $p.Name) { ([datetime]::ParseExact([string]$p.Value, 'yyyy-MM-dd', $script:Inv)).ToOADate() } else { [string]$p.Value }
            Set-Cell $ws $row $Col[$p.Name] $v
        }
        Write-Host "  $($a.issueId): $((@($a.fields.PSObject.Properties | ForEach-Object { $_.Name })) -join ', ')"
    }
    $wb.Save()
} finally { Close-Excel $xl $wb }
Write-Host "Demo user actions applied after $(DStr $RunDate): $($acts.Count)" -ForegroundColor Green
