<#
.SYNOPSIS
  Copies the 'Equipment Load' sheet of history\Variance History.xlsx into the workbook and (re)builds 'Equipment Charts'.
  Uses Excel itself (COM), so charts, pivots and names are kept.

.DESCRIPTION
  Run after Build-HistoryReport.ps1. Every run replaces the values of 'Equipment Load' and re-creates all charts on
  'Equipment Charts' (idempotent). A copy of the workbook goes to backup\ first (last 10 kept).
  Charts (categorical palette blue, orange, aqua, yellow, magenta, green, violet, red):
    1 Plant machine hours per day by period            (line)
    2 Hours per day: latest period vs average of the previous periods (bars)
    3 Latest period: actual vs standard vs plan hours  (bars)
    4 Latest period: efficiency, standard / actual     (bars)
    5 Latest period: conversion cost variance, USD     (bars)
    6 Latest period: hours effect vs rate effect, USD  (bars)
    + small multiples of hours per day for the top 8 equipment (shared scale) and a heat map on the per-day table.

.EXAMPLE
  .\scripts\Update-EquipmentLoad.ps1
#>
[CmdletBinding()]
param([string]$WorkbookPath, [string]$ReportPath, [int]$KeepBackups = 10)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
$WorkbookPath = Resolve-WorkbookPath $WorkbookPath
if (-not $ReportPath) { $ReportPath = Get-RootPath $Cfg.paths.historyReport }
$ReportPath = (Resolve-Path $ReportPath).Path
Assert-NotLocked $WorkbookPath
Write-Host "Workbook: $WorkbookPath"; Write-Host "Report  : $ReportPath"
$INK2 = $script:INK2; $GRID = $script:GRID; $HDRFILL = $script:HDRFILL; $PAL = $script:PAL
Backup-Workbook $WorkbookPath $KeepBackups
$xl = New-HiddenExcel
$rw = $null; $wb = $null
try {
    $rw = $xl.Workbooks.Open($ReportPath, 0, $true)
    $src = $rw.Worksheets.Item('Equipment Load').UsedRange
    $vals = $src.Value2; $nr = $src.Rows.Count; $nc = $src.Columns.Count
    $built = (Get-Item $ReportPath).LastWriteTime.ToString('yyyy-MM-dd HH:mm')
    $rw.Close($false); $rw = $null

    $wb = Open-WorkbookRW $xl $WorkbookPath
    $ws = Get-Sheet $wb 'Equipment Load'
    foreach ($co in @($ws.ChartObjects())) { [void]$co.Delete() }
    [void]$ws.Cells.Clear()
    $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($nr, $nc)).Value2 = $vals
    Set-Cell $ws 1 1 ([string]$vals[1, 1] + "  [from history\Variance History.xlsx built $built]")
    $ws.Cells.Item(1, 1).Font.Bold = $true; $ws.Cells.Item(1, 1).Font.Size = 14

    # locate blocks
    $A = @{}; for ($r = 1; $r -le $nr; $r++) { $A[$r] = [string]$vals[$r, 1] }
    function Find-Row([string]$prefix, [int]$from = 1) { for ($r = $from; $r -le $nr; $r++) { if ($A[$r].StartsWith($prefix)) { return $r } }; return 0 }
    $hT = Find-Row 'Machine hours, actual'; $dT = Find-Row 'Machine hours per calendar day'; $xT = Find-Row 'Latest period'
    if (-not ($hT -and $dT -and $xT)) { throw "Equipment Load in the report has an unexpected layout (blocks not found)." }
    $hH = $hT + 1; $hTot = Find-Row 'Total' $hH; $dH = $dT + 1; $dTot = Find-Row 'Total' $dH; $xH = $xT + 1; $xTot = Find-Row 'Total' $xH
    $nPer = 0; for ($c = 4; $c -le $nc; $c++) { if ([string]$vals[$hH, $c] -match '^\d{4} ') { $nPer++ } }
    $lastC = 3 + $nPer; $totC = $lastC + 1
    $lastLbl = [string]$vals[$hH, $lastC]

    # last used column of the latest-period table (header row), e.g. 19 with the hours/rate effect columns
    $xLastC = 1; for ($c = 1; $c -le $nc; $c++) { if ([string]$vals[$xH, $c]) { $xLastC = $c } }
    $hrsEffC = 0; $rateEffC = 0; for ($c = 1; $c -le $xLastC; $c++) { if ([string]$vals[$xH, $c] -eq 'Hours effect USD') { $hrsEffC = $c }; if ([string]$vals[$xH, $c] -eq 'Rate effect USD') { $rateEffC = $c } }
    # formats
    foreach ($t in $hT, $dT, $xT) { $ws.Cells.Item($t, 1).Font.Bold = $true; $ws.Cells.Item($t, 1).Font.Size = 12 }
    foreach ($h in @(@($hH, $totC), @($dH, $totC), @($xH, $xLastC))) { $rg = $ws.Range($ws.Cells.Item($h[0], 1), $ws.Cells.Item($h[0], $h[1])); $rg.Font.Bold = $true; $rg.Interior.Color = $HDRFILL; $rg.WrapText = $true }
    foreach ($t in @(@($hTot, $totC), @($dTot, $totC), @($xTot, $xLastC))) { $ws.Range($ws.Cells.Item($t[0], 1), $ws.Cells.Item($t[0], $t[1])).Font.Bold = $true }
    $ws.Range($ws.Cells.Item($hH + 1, 4), $ws.Cells.Item($hTot, $totC)).NumberFormat = '#,##0'
    $ws.Range($ws.Cells.Item($dH + 1, 4), $ws.Cells.Item($dTot, $totC)).NumberFormat = '0.0'
    $ws.Range($ws.Cells.Item($xH + 1, 4), $ws.Cells.Item($xTot, 4)).NumberFormat = '0'
    $ws.Range($ws.Cells.Item($xH + 1, 5), $ws.Cells.Item($xTot, 8)).NumberFormat = '#,##0.0'
    $ws.Range($ws.Cells.Item($xH + 1, 9), $ws.Cells.Item($xTot, 10)).NumberFormat = '0%'
    $ws.Range($ws.Cells.Item($xH + 1, 11), $ws.Cells.Item($xTot, $xLastC)).NumberFormat = '#,##0;[Red](#,##0);-'
    $ws.Columns.Item(1).ColumnWidth = 9; $ws.Columns.Item(2).ColumnWidth = 24; $ws.Columns.Item(3).ColumnWidth = 10
    $ws.Range($ws.Cells.Item(1, 4), $ws.Cells.Item(1, [math]::Max($totC, $xLastC))).EntireColumn.ColumnWidth = 12
    # heat map on hours per day (equipment rows only), light -> dark blue
    $heat = $ws.Range($ws.Cells.Item($dH + 1, 4), $ws.Cells.Item($dTot - 1, $lastC))
    $cs = $heat.FormatConditions.AddColorScale(2)
    $cs.ColorScaleCriteria.Item(1).Type = 1; $cs.ColorScaleCriteria.Item(1).FormatColor.Color = (Rgb '#fcfcfb')
    $cs.ColorScaleCriteria.Item(2).Type = 2; $cs.ColorScaleCriteria.Item(2).FormatColor.Color = (Rgb '#86b6ef')

    # ---------- charts ----------
    $cw = Get-Sheet $wb 'Equipment Charts' $ws
    foreach ($co in @($cw.ChartObjects())) { [void]$co.Delete() }
    [void]$cw.Cells.Clear()
    $cw.Cells.Item(1, 1).Value2 = "Equipment load charts - data: sheet 'Equipment Load' (machine hours from SAP activity lines). Refreshed $(Get-Date -Format 'yyyy-MM-dd HH:mm'); latest period $lastLbl is period-to-date."
    $cw.Cells.Item(1, 1).Font.Bold = $true; $cw.Cells.Item(1, 1).Font.Size = 12
    $chartW = 560; $chartH = 320; $L0 = 10; $T0 = 40; $gap = 16
    function New-Chart([int]$slot, [int]$type, [string]$title) {
        $col = $slot % 2; $row = [math]::Floor($slot / 2)
        $co = $cw.ChartObjects().Add($L0 + $col * ($chartW + $gap), $T0 + $row * ($chartH + $gap), $chartW, $chartH)
        $ch = $co.Chart; $ch.ChartType = $type
        while ($ch.SeriesCollection().Count -gt 0) { [void]$ch.SeriesCollection(1).Delete() }
        $ch.HasTitle = $true; $ch.ChartTitle.Text = $title; $ch.ChartTitle.Font.Size = 12; $ch.ChartTitle.Font.Bold = $true
        return $ch
    }
    function Style-Axes($ch, [string]$valFmt) {
        $va = $ch.Axes(2); $va.MajorGridlines.Format.Line.ForeColor.RGB = $GRID; $va.MajorGridlines.Format.Line.Weight = 0.5
        $va.TickLabels.Font.Color = $INK2; $va.TickLabels.Font.Size = 9; if ($valFmt) { $va.TickLabels.NumberFormat = $valFmt }
        $ca = $ch.Axes(1); $ca.TickLabels.Font.Color = $INK2; $ca.TickLabels.Font.Size = 9; $ca.Format.Line.ForeColor.RGB = (Rgb '#c3c2b7')
    }
    $cats = $ws.Range($ws.Cells.Item($dH, 4), $ws.Cells.Item($dH, $lastC))

    # 1 plant total per day
    $ch = New-Chart 0 4 'Plant machine hours per day, by period'
    $s = $ch.SeriesCollection().NewSeries(); $s.Name = 'Plant total'; $s.Values = $ws.Range($ws.Cells.Item($dTot, 4), $ws.Cells.Item($dTot, $lastC)); $s.XValues = $cats
    $s.Format.Line.ForeColor.RGB = $PAL[0]; $s.Format.Line.Weight = 2; $s.MarkerStyle = 8; $s.MarkerSize = 6; $s.MarkerBackgroundColor = $PAL[0]; $s.MarkerForegroundColor = $PAL[0]
    $pt = $s.Points($nPer); $pt.HasDataLabel = $true; $pt.DataLabel.NumberFormat = '0'; $pt.DataLabel.Font.Size = 9
    $ch.HasLegend = $false; Style-Axes $ch '0'

    # equipment rows, per-day values
    $eq = @()
    for ($r = $hH + 1; $r -lt $hTot; $r++) {
        $dr = $dH + ($r - $hH); $prev = @()
        for ($c = [math]::Max(4, $lastC - 12); $c -lt $lastC; $c++) { $v = $vals[$dr, $c]; $prev += $(if ($null -eq $v) { 0.0 } else { [double]$v }) }
        $lv = $vals[$dr, $lastC]
        $eq += [pscustomobject]@{ R = $r; DR = $dr; Tot = [double]$vals[$r, $totC]; Name = [string]$vals[$r, 2]; Code = [string]$vals[$r, 1]
            Avg = $(if ($prev.Count) { ($prev | Measure-Object -Average).Average } else { 0.0 }); Last = $(if ($null -eq $lv) { 0.0 } else { [double]$lv }) }
    }
    # helper table (chart source) on the charts sheet, columns AA:AC
    $nPrev = [math]::Min(12, $nPer - 1)
    $cw.Cells.Item(3, 27).Value2 = 'Equipment'; $cw.Cells.Item(3, 28).Value2 = "Avg previous $nPrev periods"; $cw.Cells.Item(3, 29).Value2 = $lastLbl
    $hr = 4; foreach ($e in $eq) { $cw.Cells.Item($hr, 27).Value2 = $e.Name; $cw.Cells.Item($hr, 28).Value2 = [math]::Round($e.Avg, 1); $cw.Cells.Item($hr, 29).Value2 = [math]::Round($e.Last, 1); $hr++ }
    $cw.Range($cw.Cells.Item(3, 27), $cw.Cells.Item($hr - 1, 29)).Font.Color = $INK2
    # 2 latest vs average (hours per day)
    $ch = New-Chart 1 57 "Machine hours per day: $lastLbl vs average of previous $nPrev periods"
    $k = 0
    foreach ($c in 28, 29) {
        $s = $ch.SeriesCollection().NewSeries(); $s.Name = [string]$cw.Cells.Item(3, $c).Value2
        $s.Values = $cw.Range($cw.Cells.Item(4, $c), $cw.Cells.Item($hr - 1, $c)); $s.XValues = $cw.Range($cw.Cells.Item(4, 27), $cw.Cells.Item($hr - 1, 27))
        $s.Format.Fill.ForeColor.RGB = $PAL[$k]; $k++
    }
    $ch.ChartGroups(1).GapWidth = 60; $ch.ChartGroups(1).Overlap = 0
    $ch.Axes(1).ReversePlotOrder = $true; $ch.HasLegend = $true; $ch.Legend.Position = -4107; Style-Axes $ch '0'

    # small multiples: trend of hours per day for the 8 equipment with most hours, one shared scale
    $top = @($eq | Sort-Object Tot -Descending | Select-Object -First 8)
    $ymax = 0.0; foreach ($e in $top) { for ($c = 4; $c -le $lastC; $c++) { $v = $vals[$e.DR, $c]; if ($null -ne $v -and [double]$v -gt $ymax) { $ymax = [double]$v } } }
    $ymax = [math]::Ceiling($ymax / 5) * 5
    $smW = 275; $smH = 170; $smTop = $T0 + 3 * ($chartH + $gap) + 24
    $lblRow = 1; while ($cw.Cells.Item($lblRow + 1, 1).Top -lt ($smTop - 20)) { $lblRow++ }
    $cw.Cells.Item($lblRow, 1).Value2 = "Hours per day by period - top 8 equipment by machine hours (same scale 0-$ymax)"; $cw.Cells.Item($lblRow, 1).Font.Bold = $true
    $i = 0
    foreach ($e in $top) {
        $co = $cw.ChartObjects().Add($L0 + ($i % 4) * ($smW + 8), $smTop + [math]::Floor($i / 4) * ($smH + 8), $smW, $smH)
        $mc = $co.Chart; $mc.ChartType = 4
        while ($mc.SeriesCollection().Count -gt 0) { [void]$mc.SeriesCollection(1).Delete() }
        $s = $mc.SeriesCollection().NewSeries(); $s.Name = $e.Name; $s.Values = $ws.Range($ws.Cells.Item($e.DR, 4), $ws.Cells.Item($e.DR, $lastC)); $s.XValues = $cats
        $s.Format.Line.ForeColor.RGB = $PAL[0]; $s.Format.Line.Weight = 2; $s.MarkerStyle = -4142
        $p = $s.Points($nPer); $p.MarkerStyle = 8; $p.MarkerSize = 6; $p.MarkerBackgroundColor = $PAL[1]; $p.MarkerForegroundColor = $PAL[1]
        $mc.HasTitle = $true; $mc.ChartTitle.Text = "$($e.Code) $($e.Name)"; $mc.ChartTitle.Font.Size = 9; $mc.ChartTitle.Font.Bold = $true
        $mc.HasLegend = $false; Style-Axes $mc '0'
        $mc.Axes(2).MinimumScale = 0; $mc.Axes(2).MaximumScale = $ymax; $mc.Axes(1).TickLabelSpacing = 3; $mc.Axes(1).TickLabels.Font.Size = 7
        $i++
    }

    # detail rows of the latest period
    $x1 = $xH + 1; $x2 = $xTot - 1
    $xcat = $ws.Range($ws.Cells.Item($x1, 2), $ws.Cells.Item($x2, 2))
    # 3 actual vs std vs plan
    $ch = New-Chart 2 57 "Latest period ($lastLbl): machine hours - actual vs standard vs plan"
    $k = 0
    foreach ($c in 5, 6, 7) {
        $s = $ch.SeriesCollection().NewSeries(); $s.Name = [string]$vals[$xH, $c]; $s.Values = $ws.Range($ws.Cells.Item($x1, $c), $ws.Cells.Item($x2, $c)); $s.XValues = $xcat
        $s.Format.Fill.ForeColor.RGB = $PAL[$k]; $k++
    }
    $ch.ChartGroups(1).GapWidth = 60; $ch.ChartGroups(1).Overlap = 0
    $ch.Axes(1).ReversePlotOrder = $true; $ch.HasLegend = $true; $ch.Legend.Position = -4107; Style-Axes $ch '#,##0'
    # 4 efficiency
    $ch = New-Chart 3 57 "Latest period ($lastLbl): efficiency = standard / actual hours"
    $s = $ch.SeriesCollection().NewSeries(); $s.Name = 'Efficiency'; $s.Values = $ws.Range($ws.Cells.Item($x1, 9), $ws.Cells.Item($x2, 9)); $s.XValues = $xcat
    $s.Format.Fill.ForeColor.RGB = $PAL[0]; $s.HasDataLabels = $true; $s.DataLabels().NumberFormat = '0%'; $s.DataLabels().Font.Size = 8
    $ch.ChartGroups(1).GapWidth = 60; $ch.Axes(1).ReversePlotOrder = $true; $ch.HasLegend = $false; Style-Axes $ch '0%'
    $ch.Axes(2).MinimumScale = 0; $ch.Axes(2).MaximumScale = 1.25; $ch.Axes(2).MajorUnit = 0.25
    # 5 conversion variance
    $ch = New-Chart 4 57 "Latest period ($lastLbl): conversion cost variance, USD (actual - target; + = over)"
    $s = $ch.SeriesCollection().NewSeries(); $s.Name = 'Conversion var USD'; $s.Values = $ws.Range($ws.Cells.Item($x1, 13), $ws.Cells.Item($x2, 13)); $s.XValues = $xcat
    $s.Format.Fill.ForeColor.RGB = $PAL[0]; $s.HasDataLabels = $true; $s.DataLabels().NumberFormat = '#,##0,"K";-#,##0,"K";""'; $s.DataLabels().Font.Size = 8
    $ch.ChartGroups(1).GapWidth = 60; $ch.Axes(1).ReversePlotOrder = $true; $ch.HasLegend = $false; Style-Axes $ch '#,##0,"K"'; $ch.Axes(1).TickLabelPosition = -4134   # labels at the axis edge, clear of negative bars
    # 6 conversion variance split: hours effect vs rate effect
    if ($hrsEffC -and $rateEffC) {
        $ch = New-Chart 5 57 "Latest period ($lastLbl): conversion variance = hours effect + rate effect, USD"
        $k = 0
        foreach ($c in $hrsEffC, $rateEffC) {
            $s = $ch.SeriesCollection().NewSeries(); $s.Name = [string]$vals[$xH, $c]; $s.Values = $ws.Range($ws.Cells.Item($x1, $c), $ws.Cells.Item($x2, $c)); $s.XValues = $xcat
            $s.Format.Fill.ForeColor.RGB = $PAL[$k]; $k++
        }
        $ch.ChartGroups(1).GapWidth = 60; $ch.ChartGroups(1).Overlap = 0
        $ch.Axes(1).ReversePlotOrder = $true; $ch.HasLegend = $true; $ch.Legend.Position = -4107; Style-Axes $ch '#,##0,"K"'; $ch.Axes(1).TickLabelPosition = -4134
    }

    $cw.Cells.Item(2, 1).Value2 = 'Notes: hours per day = actual machine hours / days covered (latest period up to the last snapshot). Efficiency < 100% = more hours than standard for the output. No capacity data -> no % utilization.'
    $cw.Cells.Item(2, 1).Font.Italic = $true
    $wb.Save()
    Write-Host ("Equipment Load: {0} rows x {1} cols; Equipment Charts: 6 charts; periods {2}..{3}. Saved." -f $nr, $nc, [string]$vals[$hH, 4], $lastLbl) -ForegroundColor Green
}
finally {
    if ($rw) { try { $rw.Close($false) } catch { } }
    Close-Excel $xl $wb
}
