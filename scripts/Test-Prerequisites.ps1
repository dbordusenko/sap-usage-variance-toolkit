<#
.SYNOPSIS
  Checks that this machine can run the toolkit: PowerShell, Excel (version and dynamic-array functions), ACE OLEDB and
  ADOX in the same bitness as this PowerShell, write access to the folder, no open workbook.

.EXAMPLE
  .\scripts\Test-Prerequisites.ps1
#>
[CmdletBinding()]
param()
. "$PSScriptRoot\Common.ps1"
$ok = $true
function Res([string]$name, [bool]$pass, [string]$info) { Write-Host ("[{0}] {1,-38} {2}" -f $(if ($pass) { ' OK ' } else { 'FAIL' }), $name, $info) -ForegroundColor $(if ($pass) { 'Green' } else { 'Red' }); if (-not $pass) { $script:ok = $false } }
$bits = [IntPtr]::Size * 8
Res 'Windows PowerShell 5.1' ($PSVersionTable.PSVersion.Major -eq 5) "$($PSVersionTable.PSVersion) ($bits-bit, $PSHOME)"
$xlBits = $null
try {
    $xl = New-Object -ComObject Excel.Application
    try {
        $ver = [double]$xl.Version
        $wb = $xl.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
        $ws.Range('A1').Formula2 = '=LET(x,SEQUENCE(3),SUM(FILTER(x,x>1)))'
        $dyn = ([string]$ws.Range('A1').Text -eq '5')
        try { $xlBits = if ($xl.OperatingSystem -match '64') { 64 } else { 32 } } catch { }
        $wb.Close($false)
        Res 'Excel installed (COM)' $true "version $ver"
        Res 'Excel dynamic arrays (LET, FILTER)' $dyn $(if ($dyn) { 'Excel 2021 / Microsoft 365' } else { 'needs Excel 2021 or Microsoft 365' })
    } finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
} catch { Res 'Excel installed (COM)' $false $_.Exception.Message }
$prov = $null
foreach ($p in 'Microsoft.ACE.OLEDB.16.0', 'Microsoft.ACE.OLEDB.12.0') {
    try { $c = New-Object System.Data.OleDb.OleDbConnection "Provider=$p;Data Source=$env:TEMP\__probe.accdb"; $c.Open() } catch { if ($_.Exception.Message -notmatch 'not registered') { $prov = $p; break } }
}
Res "ACE OLEDB provider ($bits-bit)" ([bool]$prov) $(if ($prov) { $prov } else { "not registered for $bits-bit PowerShell: install the Microsoft Access Database Engine 2016 Redistributable ($bits-bit), or with 32-bit Office run C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe" })
try { $cat = New-Object -ComObject ADOX.Catalog; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cat); Res 'ADOX (create .accdb)' $true 'available' } catch { Res 'ADOX (create .accdb)' $false $_.Exception.Message }
if ($prov) {
    $t = Join-Path $env:TEMP ("va_probe_{0}.accdb" -f $PID)
    try {
        $cat = New-Object -ComObject ADOX.Catalog; [void]$cat.Create("Provider=$prov;Data Source=$t"); try { $cat.ActiveConnection.Close() } catch { }
        $ac = Open-Access $t; [void](Exec $ac 'CREATE TABLE T1 (A TEXT(10))'); $ac.Close(); Remove-Item $t -Force
        Res 'Create / write a test database' $true 'ok'
    } catch { Res 'Create / write a test database' $false $_.Exception.Message }
}
try { $f = Join-Path $script:Root ('.write_probe_' + $PID); Set-Content $f 'x'; Remove-Item $f; Res 'Write access to the folder' $true $script:Root } catch { Res 'Write access to the folder' $false $_.Exception.Message }
$wbp = Get-RootPath (Get-Settings).paths.workbook
$locked = Test-Path (Join-Path (Split-Path $wbp) ('~$' + (Split-Path $wbp -Leaf)))
Res 'Workbook not open in Excel' (-not $locked) $(if ($locked) { "close $wbp" } else { 'ok' })
if ($ok) { Write-Host "`nAll prerequisites met." -ForegroundColor Green } else { Write-Host "`nFix the FAIL items first." -ForegroundColor Red; exit 1 }
