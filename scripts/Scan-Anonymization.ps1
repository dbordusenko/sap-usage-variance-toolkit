<#
.SYNOPSIS
  Scans the repository folder for identifying information before publishing and writes docs\ANONYMIZATION_CHECK.md.

.DESCRIPTION
  What is scanned: every file under the folder (names, paths and content). .xlsx files are unzipped and every part is
  scanned (sheets incl. formulas, sharedStrings, workbook names, hidden sheets, pivot caches, comments, charts, drawings,
  docProps, relationships). Binary files are scanned as ASCII and UTF-16 text.
  Built-in checks (generic, nothing identifying is stored in this script):
    - user profile paths (drive letter + the profile folder), e-mail addresses
    - Power BI cloud / OLAP connection strings, connections.xml, externalLinks, webextensions,
      vbaProject, customXml parts in workbooks
    - docProps creator / lastModifiedBy / company not empty
  Private term lists (kept OUTSIDE the repository, never written into it or into the report):
    -TermsFile       text file, one 'category<TAB>term' per line (company, site, people, products, trade marks ...)
    -HarvestFile     same format, e.g. codes / descriptions / order numbers harvested from the original data
  Terms match case-insensitively as whole words; numeric terms match as whole numbers (not inside a decimal number).
  -Allow 'term=relative\path' (repeatable) whitelists one term in one file (e.g. the author name in a citation).
  The report lists categories, counts and file names only - never the terms.
  -IncludeIgnored also scans the run outputs ignored by git (logs, backup, history, inputs, working copies).

.EXAMPLE
  .\scripts\Scan-Anonymization.ps1 -TermsFile $env:TEMP\terms.txt -HarvestFile $env:TEMP\harvest.txt
#>
[CmdletBinding()]
param([string]$TermsFile, [string]$HarvestFile, [string[]]$Allow = @(), [switch]$IncludeIgnored, [string]$Report)
. "$PSScriptRoot\Common.ps1"
$root = $script:Root
if (-not $Report) { $Report = Join-Path $root 'docs\ANONYMIZATION_CHECK.md' }
$ignoredDirs = @('logs', 'backup', 'history', 'inputs', 'reports', '.git')
$ignoredFiles = @('Variance Workbook.xlsx', 'Variance.accdb')

# ---------------- terms ----------------
$terms = New-Object System.Collections.Generic.List[object]
foreach ($f in @($TermsFile, $HarvestFile)) {
    if (-not $f) { continue }
    foreach ($l in [IO.File]::ReadAllLines((Resolve-Path $f).Path, [Text.Encoding]::UTF8)) {
        if ($l.Trim() -eq '' -or $l.StartsWith('#')) { continue }
        $p = $l.Split("`t"); if ($p.Count -lt 2) { continue }
        $t = $p[1].Trim(); if ($t.Length -lt 2) { continue }
        $terms.Add([pscustomobject]@{ Cat = $p[0].Trim(); Term = $t; Rx = $null })
    }
}
foreach ($t in $terms) {
    $e = [regex]::Escape($t.Term)
    $t.Rx = if ($t.Term -match '^\d+$') { New-Object regex ('(?<![\d.,])' + $e + '(?![\d]|[.,]\d)') } else { New-Object regex ('(?<![A-Za-z0-9])' + $e + '(?![A-Za-z0-9])'), 'IgnoreCase' }
}
$allowMap = @{}; foreach ($a in $Allow) { $kv = $a.Split('=', 2); if ($kv.Count -eq 2) { $allowMap["$($kv[0].ToLowerInvariant())|$($kv[1].ToLowerInvariant())"] = $true } }
$generic = [ordered]@{
    'user profile path' = New-Object regex ('[A-Za-z]:\\+' + 'Us' + 'ers\\+'), 'IgnoreCase'
    'e-mail address'    = New-Object regex '[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}'
    'Power BI / OLAP connection' = New-Object regex ('(' + 'pbi' + 'azure|' + 'power' + 'bi\.com|' + 'MSO' + 'LAP)'), 'IgnoreCase'   # split literals: the script must not match itself
}
$hits = New-Object System.Collections.Generic.List[object]
function Scan-Text([string]$text, [string]$where, [string]$relFile) {
    foreach ($g in $generic.Keys) { $m = $generic[$g].Matches($text); if ($m.Count) { $hits.Add([pscustomobject]@{ Cat = $g; Where = $where; N = $m.Count }) } }
    foreach ($t in $terms) {
        $m = $t.Rx.Matches($text); if ($m.Count -eq 0) { continue }
        if ($allowMap.ContainsKey("$($t.Term.ToLowerInvariant())|$($relFile.ToLowerInvariant())")) { continue }
        $hits.Add([pscustomobject]@{ Cat = $t.Cat; Where = $where; N = $m.Count })
    }
}
$files = @(Get-ChildItem $root -Recurse -File -Force | Where-Object {
        $rel = $_.FullName.Substring($root.Length + 1)
        $top = $rel.Split('\')[0]
        $IncludeIgnored -or (($ignoredDirs -notcontains $top) -and ($ignoredFiles -notcontains $rel) -and $_.Name -notlike '~$*' -and $_.Extension -notin '.accdb', '.laccdb')
    })
$tmp = Join-Path $env:TEMP ('va_scan_' + $PID); $null = New-Item -ItemType Directory -Force $tmp
$parts = 0; $struct = New-Object System.Collections.Generic.List[string]
try {
    foreach ($f in $files) {
        $rel = $f.FullName.Substring($root.Length + 1)
        Scan-Text $rel "$rel (file name)" $rel
        if ($f.Extension -eq '.xlsx') {
            $x = Join-Path $tmp ([guid]::NewGuid().ToString('N')); $null = New-Item -ItemType Directory $x
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            [IO.Compression.ZipFile]::ExtractToDirectory($f.FullName, $x)
            foreach ($p in Get-ChildItem $x -Recurse -File) {
                $pr = $p.FullName.Substring($x.Length + 1).Replace('\', '/'); $parts++
                if ($pr -match '(^|/)(connections\.xml|externalLinks/|webextensions/|vbaProject\.bin|customXml/)') { $struct.Add("$rel :: $pr") }
                $txt = [IO.File]::ReadAllText($p.FullName)
                if ($pr -eq 'docProps/core.xml' -or $pr -eq 'docProps/app.xml') {
                    foreach ($tag in 'dc:creator', 'cp:lastModifiedBy', 'Company', 'Manager') { if ($txt -match "<$tag>([^<]+)</$tag>") { $struct.Add("$rel :: $pr <$tag> not empty") } }
                }
                Scan-Text $txt "$rel :: $pr" $rel
            }
        } elseif ($f.Extension -in '.ps1', '.json', '.md', '.csv', '.txt', '.xml', '.gitignore', '.log', '') {
            Scan-Text ([IO.File]::ReadAllText($f.FullName)) $rel $rel
        } else {
            $b = [IO.File]::ReadAllBytes($f.FullName)
            Scan-Text ([Text.Encoding]::ASCII.GetString($b)) "$rel (ascii)" $rel
            Scan-Text ([Text.Encoding]::Unicode.GetString($b)) "$rel (utf-16)" $rel
        }
    }
} finally { Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue }

# ---------------- report ----------------
$byCat = [ordered]@{}
foreach ($t in $terms) { if (-not $byCat.Contains($t.Cat)) { $byCat[$t.Cat] = @{ Terms = 0; Hits = 0; Files = @{} } }; $byCat[$t.Cat].Terms++ }
foreach ($g in $generic.Keys) { if (-not $byCat.Contains($g)) { $byCat[$g] = @{ Terms = 'built-in'; Hits = 0; Files = @{} } } }
foreach ($h in $hits) { if (-not $byCat.Contains($h.Cat)) { $byCat[$h.Cat] = @{ Terms = '?'; Hits = 0; Files = @{} } }; $byCat[$h.Cat].Hits += $h.N; $byCat[$h.Cat].Files[$h.Where] = 1 }
$total = ($hits | Measure-Object N -Sum).Sum; if (-not $total) { $total = 0 }
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine('# Anonymization check'); [void]$sb.AppendLine()
[void]$sb.AppendLine("Run: $(Get-Date -Format 'yyyy-MM-dd HH:mm') by ``scripts\Scan-Anonymization.ps1``. Scope: $($files.Count) files$(if ($IncludeIgnored) { ' (including run outputs ignored by git)' } else { ' (repository content; run outputs ignored by git excluded)' }), $parts parts inside .xlsx files.")
[void]$sb.AppendLine("Private term lists: $(if ($TermsFile) { 'terms file' } else { 'none' }); $(if ($HarvestFile) { 'harvested list' } else { 'none' }) - kept outside the repository, terms are not listed here. Whitelisted: $($Allow.Count) term/file pair(s).")
[void]$sb.AppendLine(); [void]$sb.AppendLine("**Result: $total match(es); workbook structure findings: $($struct.Count).**"); [void]$sb.AppendLine()
[void]$sb.AppendLine('| Category | Terms | Matches | Where |'); [void]$sb.AppendLine('|---|---|---|---|')
foreach ($k in $byCat.Keys) { [void]$sb.AppendLine("| $k | $($byCat[$k].Terms) | $($byCat[$k].Hits) | $((@($byCat[$k].Files.Keys) | Select-Object -First 5) -join '<br>') |") }
[void]$sb.AppendLine(); [void]$sb.AppendLine('Workbook structure (connections, external links, add-ins, macros, custom XML, document properties):'); [void]$sb.AppendLine()
if ($struct.Count) { foreach ($s in $struct) { [void]$sb.AppendLine("- $s") } } else { [void]$sb.AppendLine('- none found') }
[IO.File]::WriteAllText($Report, $sb.ToString(), (New-Object System.Text.UTF8Encoding $false))
Write-Host ("Scanned {0} files, {1} xlsx parts, {2} terms: {3} match(es), {4} structure finding(s). Report: {5}" -f $files.Count, $parts, $terms.Count, $total, $struct.Count, $Report) -ForegroundColor $(if ($total -or $struct.Count) { 'Red' } else { 'Green' })
if ($hits.Count) { $hits | Group-Object Cat | ForEach-Object { Write-Host ("  {0}: {1} in {2}" -f $_.Name, ($_.Group | Measure-Object N -Sum).Sum, ((@($_.Group | ForEach-Object Where) | Select-Object -Unique -First 6) -join '; ')) -ForegroundColor Red } }
if ($total -or $struct.Count) { exit 1 }
