<#
.SYNOPSIS
  Extends the formula capacity of the analysis sheets so month-end data is not cut off silently (Checks D12 = EXCEEDED).

.DESCRIPTION
  'Details' mirrors 'Report Pivot' row by row (Details row r = Report Pivot row r+5). Excel COM, idempotent:
  Report Pivot M:P -> row Rows+5 (and N4/O4 totals), Details A:V -> row Rows (row 2 is the template; its fixed ranges on
  'Report Pivot' are re-pointed first), ranges on Details / Report Pivot in Checks and Latency formulas, the source of
  the pivots on Details, and config\settings.json capacity.detailsRows. AutoFilters are cleared first (a filter makes
  Excel fill only visible rows). A copy of the workbook goes to backup\ first. Run it on the working workbook and,
  for new copies, on template\Variance Template.xlsx (or rebuild the template with Build-Template.ps1).

.EXAMPLE
  .\scripts\Extend-Capacity.ps1 -Rows 6000
#>
[CmdletBinding()]
param([string]$WorkbookPath, [int]$Rows = 4000)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
$WorkbookPath = Resolve-WorkbookPath $WorkbookPath
Assert-NotLocked $WorkbookPath
Backup-Workbook $WorkbookPath
$rpLast = $Rows + 5
$xl = New-HiddenExcel; $wb = $null
try {
    $wb = Open-WorkbookRW $xl $WorkbookPath
    $xl.Calculation = -4135
    $rp = $wb.Worksheets.Item('Report Pivot'); $det = $wb.Worksheets.Item('Details'); $chk = $wb.Worksheets.Item('Checks')
    foreach ($s in $rp, $det) { Clear-SheetFilter $s }
    [void]$rp.Range('M7:P7').Copy($rp.Range("M8:P$rpLast"))
    foreach ($a in 'N4', 'O4') { $rp.Range($a).Formula = ([string]$rp.Range($a).Formula -replace '7:([A-Z])\d+', "7:`${1}$rpLast") }
    $nfix = 0
    foreach ($c in $det.Range('A2:V2').Cells) {
        if (-not $c.HasFormula) { continue }
        $f = [string]$c.Formula
        $g = [regex]::Replace($f, '(''Report Pivot''!\$[A-Z]{1,2}\$7:\$[A-Z]{1,2}\$)\d+', ('${1}' + $rpLast))
        if ($g -ne $f) { $c.Formula = $g; $nfix++ }
    }
    [void]$det.Range('A2:V2').Copy($det.Range("A3:V$Rows"))
    Write-Host "Report Pivot M:P rows 7..$rpLast; Details A:V rows 2..$Rows ($nfix template formulas re-pointed)"
    $n = 0
    foreach ($ws in $chk, $wb.Worksheets.Item('Latency Dashboard')) {
        foreach ($c in $ws.UsedRange.Cells) {
            if (-not $c.HasFormula) { continue }
            $f = [string]$c.Formula2
            $g = [regex]::Replace($f, '(Details!\$?[A-Z]{1,2}\$?2:\$?[A-Z]{1,2}\$?)\d+', "`${1}$Rows")
            $g = [regex]::Replace($g, '(''Report Pivot''!\$?[A-Z]{1,2}\$?6:\$?[A-Z]{1,2}\$?)\d+', "`${1}$rpLast")
            if ($g -ne $f) { $c.Formula2 = $g; $n++ }
        }
    }
    Write-Host "Checks / Latency Dashboard: $n formulas re-pointed"
    foreach ($sn in 'Usage Variance Summary', 'Variance by Type') {
        foreach ($pt in $wb.Worksheets.Item($sn).PivotTables()) {
            $old = [string]$pt.SourceData
            $newSrc = [regex]::Replace($old, 'R(\d+)C(\d+):R\d+C(\d+)$', "R`$1C`$2:R${Rows}C`$3")
            if ($newSrc -ne $old) { $pt.ChangePivotCache($wb.PivotCaches().Create(1, $newSrc, 6)) }
            [void]$pt.RefreshTable()
            Write-Host "Pivot '$($pt.Name)': $old -> $([string]$pt.SourceData)"
        }
    }
    $xl.Calculation = -4105; $xl.CalculateFull()
    Write-Host ("Capacity: {0} | {1}" -f $chk.Range('B12').Text, $chk.Range('D12').Text)
    $wb.Save()
} finally { Close-Excel $xl $wb }
# keep settings in line (Refresh-Workbook checks the number of Report Pivot lines against it)
$sp = Get-RootPath 'config\settings.json'
$txt = [IO.File]::ReadAllText($sp)
$txt = [regex]::Replace($txt, '("detailsRows"\s*:\s*)\d+', "`${1}$Rows")
[IO.File]::WriteAllText($sp, $txt, (New-Object System.Text.UTF8Encoding $false))
Write-Host "config\settings.json capacity.detailsRows = $Rows. Saved." -ForegroundColor Green
