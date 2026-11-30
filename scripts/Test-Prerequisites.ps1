<#
.SYNOPSIS
  Checks that this machine can run the toolkit: Windows PowerShell 5.1, Excel through COM (version and dynamic-array
  functions), write access to the folder, workbooks not open. Only Excel is needed - no Access, no database engine.

.EXAMPLE
  .\scripts\Test-Prerequisites.ps1
#>
[CmdletBinding()]
param()
. "$PSScriptRoot\Common.ps1"
$ok = $true
function Res([string]$name, [bool]$pass, [string]$info) { Write-Host ("[{0}] {1,-38} {2}" -f $(if ($pass) { ' OK ' } else { 'FAIL' }), $name, $info) -ForegroundColor $(if ($pass) { 'Green' } else { 'Red' }); if (-not $pass) { $script:ok = $false } }
Res 'Windows PowerShell 5.1' ($PSVersionTable.PSVersion.Major -eq 5) "$($PSVersionTable.PSVersion) ($([IntPtr]::Size * 8)-bit, $PSHOME)"
try {
    $xl = New-Object -ComObject Excel.Application
    try {
        $ver = [double]$xl.Version
        $wb = $xl.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
        $ws.Range('A1').Formula2 = '=LET(x,SEQUENCE(3),SUM(FILTER(x,x>1)))'
        $dyn = ([string]$ws.Range('A1').Text -eq '5')
        $tmp = Join-Path $env:TEMP ("va_probe_{0}.xlsx" -f $PID); $wb.SaveAs($tmp, 51); $wb.Close($false); Remove-Item $tmp -Force
        Res 'Excel installed (COM)' $true "version $ver"
        Res 'Excel dynamic arrays (LET, FILTER)' $dyn $(if ($dyn) { 'Excel 2021 / Microsoft 365' } else { 'needs Excel 2021 or Microsoft 365' })
        Res 'Excel can save a workbook' $true 'ok'
    } finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
} catch { Res 'Excel installed (COM)' $false $_.Exception.Message }
try { $f = Join-Path $script:Root ('.write_probe_' + $PID); Set-Content $f 'x'; Remove-Item $f; Res 'Write access to the folder' $true $script:Root } catch { Res 'Write access to the folder' $false $_.Exception.Message }
$s = Get-Settings
foreach ($p in @($s.paths.workbook, $s.paths.data)) {
    $wbp = Get-RootPath $p
    $locked = Test-Path (Join-Path (Split-Path $wbp) ('~$' + (Split-Path $wbp -Leaf)))
    Res "$(Split-Path $wbp -Leaf) not open in Excel" (-not $locked) $(if ($locked) { "close $wbp" } else { 'ok' })
}
if ($ok) { Write-Host "`nAll prerequisites met." -ForegroundColor Green } else { Write-Host "`nFix the FAIL items first." -ForegroundColor Red; exit 1 }
