<#
.SYNOPSIS
  Pastes input CSV files into the workbook input sheets (Excel COM), so exports do not have to be pasted by hand.

.DESCRIPTION
  -InputDir must contain (any subset; missing files leave the sheet as it is):
    po_material.csv  -> 'Process Order Summarization'  (row 5 headers, data from row 6, 'Grand Total' row added)
    po_order.csv     -> 'Process Order Sum with Order' (same layout)
    production.csv   -> 'Production'                   (row 1 headers)
    bom.csv          -> 'BOM'                          (row 1 headers, columns A:AA; AB is a formula)
    target_cpu.csv   -> 'Target CPU'                   (row 2 headers; column B is a formula)
    cctr.csv         -> inputs\CCTR <YYPP>.xlsx        (cost center report for Snapshot-History -CctrReport)
    meta.json        -> sapPeriod (B2 of both export sheets), plant (B3)
  CSV headers must match the sheet headers (same names and order). Numbers use '.' as decimal separator.
  The 'Order' column of the exports and code columns of the BOM are kept as text (leading zeros).
  A copy of the workbook goes to backup\ first.

.EXAMPLE
  .\scripts\Import-Inputs.ps1 -InputDir .\sample-data\2701
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string]$InputDir, [string]$WorkbookPath, [string]$SapPeriod)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
$InputDir = (Resolve-Path $InputDir).Path
$WorkbookPath = Resolve-WorkbookPath $WorkbookPath
Assert-NotLocked $WorkbookPath
$meta = $null; $mf = Join-Path $InputDir 'meta.json'
if (Test-Path $mf) { $meta = Get-Content $mf -Raw -Encoding UTF8 | ConvertFrom-Json }
if (-not $SapPeriod -and $meta) { $SapPeriod = [string]$meta.sapPeriod }
$plant = if ($meta -and $meta.plant) { [string]$meta.plant } else { [string]$Cfg.plant }
Write-Host "Workbook: $WorkbookPath`nInputs  : $InputDir  (period $SapPeriod)"

function Read-CsvRows([string]$path) {
    $lines = [IO.File]::ReadAllLines($path, [Text.Encoding]::UTF8)
    $parser = New-Object Microsoft.VisualBasic.FileIO.TextFieldParser (New-Object IO.StringReader ([string]::Join("`n", $lines)))
    $parser.TextFieldType = 'Delimited'; $parser.SetDelimiters(','); $parser.HasFieldsEnclosedInQuotes = $true
    $rows = New-Object System.Collections.Generic.List[object]
    while (-not $parser.EndOfData) { $rows.Add([object[]]$parser.ReadFields()) }
    $parser.Close()
    return , $rows
}
Add-Type -AssemblyName Microsoft.VisualBasic
function Convert-Row([object[]]$r, [int[]]$textCols) {
    $out = New-Object object[] $r.Count
    for ($j = 0; $j -lt $r.Count; $j++) {
        $v = [string]$r[$j]
        if ($v -eq '') { $out[$j] = $null; continue }
        $d = 0.0
        if (($textCols -notcontains $j) -and $v -match '^-?\d+(\.\d+)?([eE]-?\d+)?$' -and [double]::TryParse($v, [Globalization.NumberStyles]::Float, $script:Inv, [ref]$d)) { $out[$j] = $d } else { $out[$j] = $v }
    }
    return , $out
}
function Col-Letter([int]$n) { $s = ''; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [int][math]::Floor(($n - 1) / 26) }; return $s }

Backup-Workbook $WorkbookPath
$xl = New-HiddenExcel; $wb = $null
try {
    $wb = Open-WorkbookRW $xl $WorkbookPath
    $xl.Calculation = -4135
    $done = @()
    $jobs = @(
        @{ File = 'po_material.csv'; Sheet = 'Process Order Summarization'; HdrRow = 5; Text = @('Material Code', 'Cost Element Code', 'Material LIFO Pool Code', 'Component LIFO Pool Code'); Grand = $true },
        @{ File = 'po_order.csv'; Sheet = 'Process Order Sum with Order'; HdrRow = 5; Text = @('Order', 'Material Code', 'Cost Element Code', 'Product Family Code', 'Material LIFO Pool Code', 'Component LIFO Pool Code'); Grand = $true },
        @{ File = 'production.csv'; Sheet = 'Production'; HdrRow = 1; Text = @('Period', 'Family'); Grand = $false },
        @{ File = 'bom.csv'; Sheet = 'BOM'; HdrRow = 1; Text = @('Company Code', 'Plant', 'Parent', 'BOM', 'Alt BOM', 'Component Sequence', 'Component'); Grand = $false },
        @{ File = 'target_cpu.csv'; Sheet = 'Target CPU'; HdrRow = 2; Text = @(); Grand = $false }
    )
    foreach ($j in $jobs) {
        $f = Join-Path $InputDir $j.File; if (-not (Test-Path $f)) { continue }
        $rows = Read-CsvRows $f
        $hdr = [string[]]$rows[0]; $data = @($rows | Select-Object -Skip 1)
        $ws = $wb.Worksheets.Item($j.Sheet); Clear-SheetFilter $ws
        # header check against the sheet
        $sheetCols = if ($j.Sheet -eq 'Target CPU') { @(1) + (3..10) } else { 1..$hdr.Count }
        for ($k = 0; $k -lt $hdr.Count; $k++) {
            $sh = [string]$ws.Cells.Item($j.HdrRow, $sheetCols[$k]).Value2
            if ((Norm $sh) -ne (Norm $hdr[$k])) { throw "$($j.File): column $($k + 1) is '$($hdr[$k])' but sheet '$($j.Sheet)' expects '$sh'." }
        }
        $textIdx = @(); for ($k = 0; $k -lt $hdr.Count; $k++) { if ($j.Text -contains $hdr[$k]) { $textIdx += $k } }
        $first = $j.HdrRow + 1
        $lastCol = $(if ($j.Sheet -eq 'Target CPU') { 10 } else { $hdr.Count })
        $used = $ws.UsedRange; $lastRow = [math]::Max($first, $used.Row + $used.Rows.Count)
        # clear old values (formula columns are kept: Target CPU B, BOM AB)
        if ($j.Sheet -eq 'Target CPU') { [void]$ws.Range("A${first}:A$lastRow").ClearContents(); [void]$ws.Range("C${first}:J$lastRow").ClearContents() }
        else { [void]$ws.Range("A${first}:$(Col-Letter $lastCol)$lastRow").ClearContents() }
        foreach ($k in $textIdx) { $c = if ($j.Sheet -eq 'Target CPU') { $sheetCols[$k] } else { $k + 1 }; $ws.Range($ws.Cells.Item($first, $c), $ws.Cells.Item($first + [math]::Max(1, $data.Count) + 1, $c)).NumberFormat = '@' }
        $conv = New-Object System.Collections.Generic.List[object]
        foreach ($r in $data) { $conv.Add((Convert-Row $r $textIdx)) }
        if ($j.Sheet -eq 'Target CPU') {
            Put-Block $ws $first 1 @($conv | ForEach-Object { , @($_[0]) })
            Put-Block $ws $first 3 @($conv | ForEach-Object { , @($_[1..8]) })
        } elseif ($conv.Count) { Put-Block $ws $first 1 $conv.ToArray() }
        if ($j.Grand) {
            $gt = New-Object object[] $hdr.Count; $gt[0] = 'Grand Total'
            $numStart = [array]::IndexOf($hdr, 'Actual Quantity')
            for ($k = $numStart; $k -lt $hdr.Count; $k++) { $sum = 0.0; foreach ($r in $conv) { if ($r[$k] -is [double]) { $sum += $r[$k] } }; $gt[$k] = [math]::Round($sum, 4) }
            Put-Block $ws ($first + $conv.Count) 1 @(, $gt)
            $ws.Range('B2').NumberFormat = '@'
            if ($SapPeriod) { Set-Cell $ws 2 2 ([string]$SapPeriod) }
            Set-Cell $ws 3 2 ([string]$plant)
        }
        $done += "$($j.Sheet): $($conv.Count) rows"
    }
    $xl.Calculation = -4105
    $wb.Save()
    foreach ($d in $done) { Write-Host "  $d" }
} finally { Close-Excel $xl $wb }

# cost center report -> xlsx (read by Snapshot-History -CctrReport)
$cf = Join-Path $InputDir 'cctr.csv'
if (Test-Path $cf) {
    $rows = Read-CsvRows $cf
    $yy = if ($SapPeriod) { Get-Yypp $SapPeriod } else { [string]$rows[1][0] }
    $idir = Get-RootPath $Cfg.paths.inputs; $null = New-Item -ItemType Directory -Force $idir
    $out = Join-Path $idir "CCTR $yy.xlsx"
    $xl = New-HiddenExcel; $cw = $null
    try {
        $cw = $xl.Workbooks.Add()
        $ws = $cw.Worksheets.Item(1); $ws.Name = 'CCTR'
        $ws.Range("A1:C$($rows.Count)").NumberFormat = '@'
        $conv = @(); $conv += , ([object[]]$rows[0]); foreach ($r in @($rows | Select-Object -Skip 1)) { $conv += , (Convert-Row $r @(0, 1, 2)) }
        Put-Block $ws 1 1 $conv
        try { $cw.RemovePersonalInformation = $true } catch { }
        if (Test-Path $out) { Remove-Item -LiteralPath $out -Force }
        $cw.SaveAs($out, 51)
    } finally { Close-Excel $xl $cw }
    Write-Host "  Cost center report: $out"
}
Write-Host 'Inputs imported.' -ForegroundColor Green
