<#
.SYNOPSIS
  Generates the synthetic sample data (fixed seed) for 3 fiscal periods / 5 snapshots into sample-data\.

.DESCRIPTION
  Everything is invented: plant 1000, materials FG-001.., INT-010.., RM-100.., equipment REACTOR-A.. (cost centers
  1001xx-1005xx), activity types MACHHR / LABOR / UTIL (rule A), EQ1L / EQ1U (rule B), IDLE (excluded).

  Output per snapshot folder (sample-data\<id>\):
    meta.json         SAP period, snapshot date
    po_material.csv   export 'Process Order Summarization' (26 columns)
    po_order.csv      export 'Process Order Sum with Order' (37 columns)
    production.csv    sheet 'Production'
    bom.csv           sheet 'BOM' (27 columns)
    target_cpu.csv    sheet 'Target CPU'
    cctr.csv          cost center report (Period | Plant | CCTR | Description | Act Abs | Plan Abs | Fcst Abs)
  plus sample-data\expected.json (independent re-computation of the Details logic for every snapshot) and
  sample-data\user-actions.json (scripted demo "user" inputs between runs).

  Planted cases (see PLAN.md / README): FG-001 RM-101 over-use +8 % in all periods (issue >= 5K, persists);
  FG-002 RM-104 one order -7 % (Over 5%); FG-003 RM-107 not issued on 2 orders at the 2026-12-08 snapshot only
  (Tier 1, playbook, then closed); INT-011 RM-115 substitutes RM-110 on one order per period; FG-004 two orders per
  period without plan (target by Production KG) and in P002 one more without a Production row (target by output line);
  component 012345 exported without leading zero (12345); FG-005 above 5K at 12-08, below at 12-15, above again at
  12-31 (close + reopen); DRYER-2 (rule B) -40 % hours in P003; REACTOR-B 115 % of standard hours; FG-006 conversion
  rate +12 % in P003 (unit cost).

.EXAMPLE
  .\scripts\New-SampleData.ps1            # regenerate (same output every time)
#>
[CmdletBinding()]
param([int]$Seed = 20270101, [string]$OutDir)
. "$PSScriptRoot\Common.ps1"
if (-not $OutDir) { $OutDir = Get-RootPath 'sample-data' }
$null = New-Item -ItemType Directory -Force $OutDir
$inv = $script:Inv
$rng = New-Object System.Random $Seed
function U([double]$a, [double]$b) { return $a + ($b - $a) * $rng.NextDouble() }
function G([double]$sd) { $u1 = 1.0 - $rng.NextDouble(); $u2 = $rng.NextDouble(); return $sd * [math]::Sqrt(-2.0 * [math]::Log($u1)) * [math]::Sin(2.0 * [math]::PI * $u2) }
function R3([double]$x) { return [math]::Round($x, 3) }
function R2([double]$x) { return [math]::Round($x, 2) }

$Cfg = Get-Settings
$Plant = [string]$Cfg.plant; $PlantDesc = "Sample Plant $Plant"

# ---------------- master data ----------------
# component code -> description, price USD per KG, cost element group
$Comp = [ordered]@{
    'RM-101' = @('Monomer A', 3.10, 'RAW'); 'RM-102' = @('Solvent B', 1.20, 'RAW'); 'RM-103' = @('Monomer C', 2.40, 'RAW')
    'RM-104' = @('Additive D', 2.30, 'RAW'); 'RM-105' = @('Base resin E', 1.80, 'RAW'); 'RM-106' = @('Catalyst F', 9.50, 'RAW')
    'RM-107' = @('Stabilizer G', 28.00, 'RAW'); 'RM-108' = @('Filler H', 0.85, 'RAW'); 'RM-109' = @('Binder J', 3.60, 'RAW')
    'RM-110' = @('Reagent K', 2.80, 'RAW'); 'RM-111' = @('Initiator L', 14.00, 'RAW'); 'RM-112' = @('Polymer M', 2.20, 'RAW')
    'RM-113' = @('Treated water', 0.05, 'RAW'); 'RM-114' = @('Base oil N', 1.40, 'RAW'); 'RM-115' = @('Reagent K alternative', 3.05, 'RAW')
    '012345' = @('Catalyst P', 45.00, 'RAW'); 'PK-201' = @('Wrapping film', 4.50, 'RAW')
    'INT-010' = @('Intermediate resin 10', 3.20, 'WIP'); 'INT-011' = @('Intermediate solution 11', 3.90, 'WIP')
}
$Pool = @{ RAW = @('RAW', 'Raw materials', '510000', 'Raw material consumption'); WIP = @('WIP', 'Work in process', '520000', 'Semi-finished consumption'); FG = @('FG', 'Finished goods', '590000', 'Goods receipt from production') }
$CcName = @{}; foreach ($e in $Cfg.equipment) { $CcName[[string]$e.cctr] = [string]$e.name }
# activity rates (standard USD per hour)
$Rate = @{ MACHHR = 150.0; LABOR = 85.0; UTIL = 35.0; EQ1L = 120.0; EQ1U = 60.0; IDLE = 20.0 }
$ActDesc = @{ MACHHR = 'Machine hours'; LABOR = 'Labour hours'; UTIL = 'Utilities'; EQ1L = 'Equipment 1 load'; EQ1U = 'Equipment 1 unload'; IDLE = 'Idle capacity' }
$RuleB = @('100202')   # DRYER-2 books paired activities EQ1L/EQ1U
# products: desc, family, pool, batch kg range, BOM (component, qty per 1 KG), equipment (cctr, std hrs per ton), orders per period P1..P3
$Prod = [ordered]@{
    'FG-001'  = @{ D = 'Product A powder';      F = 'PF-A'; P = 'FG';  B = @(18000, 22000); Bom = @(@('RM-101', 0.62), @('RM-102', 0.40), @('PK-201', 0.010)); Eq = @(@('100101', 1.2), @('100201', 0.6)); N = @(6, 6, 6) }
    'FG-002'  = @{ D = 'Product B solution';    F = 'PF-B'; P = 'FG';  B = @(13500, 14500); Bom = @(@('RM-103', 0.55), @('RM-104', 0.48)); Eq = @(, @('100102', 1.0)); N = @(5, 5, 5) }
    'FG-003'  = @{ D = 'Product C granules';    F = 'PF-A'; P = 'FG';  B = @(19000, 21000); Bom = @(@('INT-010', 1.000), @('RM-107', 0.050)); Eq = @(@('100202', 0.8), @('100401', 0.3)); N = @(5, 5, 3) }
    'INT-010' = @{ D = 'Intermediate resin 10'; F = 'PF-I'; P = 'WIP'; B = @(24000, 28000); Bom = @(@('RM-105', 0.70), @('RM-106', 0.35)); Eq = @(, @('100101', 1.5)); N = @(4, 4, 4) }
    'FG-004'  = @{ D = 'Product D compound';    F = 'PF-C'; P = 'FG';  B = @(22000, 26000); Bom = @(@('RM-108', 0.80), @('RM-109', 0.25)); Eq = @(@('100301', 0.5), @('100401', 0.3)); N = @(4, 5, 4) }
    'INT-011' = @{ D = 'Intermediate solution 11'; F = 'PF-I'; P = 'WIP'; B = @(9500, 10500); Bom = @(@('RM-110', 0.90), @('RM-111', 0.12)); Eq = @(, @('100102', 1.3)); N = @(3, 3, 3) }
    'FG-005'  = @{ D = 'Product E emulsion';    F = 'PF-B'; P = 'FG';  B = @(19500, 20500); Bom = @(@('RM-112', 0.45), @('RM-113', 0.60)); Eq = @(@('100301', 0.4), @('100401', 0.3)); N = @(3, 3, 5) }
    'FG-006'  = @{ D = 'Product F lubricant';   F = 'PF-C'; P = 'FG';  B = @(15000, 17000); Bom = @(@('RM-114', 1.02), @('012345', 0.002)); Eq = @(, @('100501', 0.9)); N = @(4, 4, 4) }
}
$FamDesc = @{ 'PF-A' = 'Family A powders'; 'PF-B' = 'Family B liquids'; 'PF-C' = 'Family C compounds'; 'PF-I' = 'Intermediates' }
$Periods = @(
    @{ Sap = '2027001'; Yypp = '2701'; Idx = 0 },
    @{ Sap = '2027002'; Yypp = '2702'; Idx = 1 },
    @{ Sap = '2027003'; Yypp = '2703'; Idx = 2 }
)
$Snapshots = @(
    @{ Id = '2701';    Sap = '2027001'; Date = '2026-10-31'; Final = $true },
    @{ Id = '2702';    Sap = '2027002'; Date = '2026-11-30'; Final = $true },
    @{ Id = '2703-w1'; Sap = '2027003'; Date = '2026-12-08'; Final = $false },
    @{ Id = '2703-w2'; Sap = '2027003'; Date = '2026-12-15'; Final = $false },
    @{ Id = '2703';    Sap = '2027003'; Date = '2026-12-31'; Final = $true }
)
# fixed completion days for planted P003 orders (FG-001, FG-003, FG-005)
$FixedDays = @{ 'FG-001|2' = @(1, 4, 9, 13, 18, 24); 'FG-003|2' = @(3, 6, 22); 'FG-005|2' = @(2, 5, 11, 20, 25) }
$Fg005Bias = @(0.15, 0.15, -0.15, 0.15, 0.15)

# ---------------- orders ----------------
$orderNo = 1000000
$orders = New-Object System.Collections.Generic.List[object]
foreach ($per in $Periods) {
    $dim = Get-DaysInPeriod $per.Sap
    foreach ($m in $Prod.Keys) {
        $p = $Prod[$m]; $n = $p.N[$per.Idx]
        for ($i = 0; $i -lt $n; $i++) {
            $orderNo++
            $kg = R3 (U $p.B[0] $p.B[1])
            $planKg = R3 ($kg * (1 + (U -0.03 0.03)))
            $fk = "$m|$($per.Idx)"
            $day = if ($FixedDays.ContainsKey($fk)) { $FixedDays[$fk][$i] } else { $rng.Next(1, $dim + 1) }
            $noPlan = ($m -eq 'FG-004' -and $i -lt 2) -or ($m -eq 'FG-004' -and $per.Idx -eq 1 -and $i -eq 4)
            $noProdRow = ($m -eq 'FG-004' -and $per.Idx -eq 1 -and $i -eq 4)
            $o = [pscustomobject]@{ Order = ('{0:000000000000}' -f $orderNo); Ord7 = [string]$orderNo; Mat = $m; Per = $per; Day = $day; Kg = $kg; PlanKg = $planKg
                NoPlan = $noPlan; NoProdRow = $noProdRow; Lines = New-Object System.Collections.Generic.List[object] }
            # component lines
            foreach ($b in $p.Bom) {
                $c = $b[0]; $q = [double]$b[1]
                $tgt = R3 ($kg * $q)
                $bias = 0.0
                if ($m -eq 'FG-001' -and $c -eq 'RM-101') { $bias = 0.08 }
                if ($m -eq 'FG-002' -and $c -eq 'RM-104' -and $i -eq 0) { $bias = -0.07 }
                if ($m -eq 'FG-004' -and $c -eq 'RM-108') { $bias = 0.075 }
                if ($m -eq 'FG-005' -and $c -eq 'RM-112' -and $per.Idx -eq 2) { $bias = $Fg005Bias[$i] }
                $act = R3 ($tgt * (1 + $bias + (G 0.006)))
                $line = [pscustomobject]@{ Kind = 'C'; Comp = $c; Act = $act; Tgt = $tgt; Plan = (R3 ($planKg * $q)); PriceNoise = (G 0.01); NotIssuedBefore = $null }
                if ($m -eq 'FG-003' -and $c -eq 'RM-107' -and $per.Idx -eq 2 -and $i -lt 2) { $line.NotIssuedBefore = [datetime]'2026-12-15' }
                # substitution: INT-011 order 0 uses RM-115 instead of RM-110
                if ($m -eq 'INT-011' -and $c -eq 'RM-110' -and $i -eq 0) {
                    $o.Lines.Add([pscustomobject]@{ Kind = 'C'; Comp = 'RM-115'; Act = (R3 ($tgt * (1 + (G 0.006)))); Tgt = 0.0; Plan = 0.0; PriceNoise = (G 0.01); NotIssuedBefore = $null })
                    $line.Act = 0.0
                }
                $o.Lines.Add($line)
            }
            # activity lines per equipment
            foreach ($e in $p.Eq) {
                $cc = $e[0]; $std = R3 ($kg / 1000.0 * [double]$e[1]); $planH = R3 ($planKg / 1000.0 * [double]$e[1])
                $eff = if ($cc -eq '100102') { 1.15 } else { 1.0 }
                $hrs = R3 ($std * ($eff + (G 0.03)))
                $rateUp = if ($cc -eq '100501' -and $per.Idx -eq 2) { 1.12 } else { 1.0 }
                $acts = if ($RuleB -contains $cc) { @('EQ1L', 'EQ1U') } else { @('MACHHR', 'LABOR', 'UTIL') }
                foreach ($a in $acts) { $o.Lines.Add([pscustomobject]@{ Kind = 'A'; CC = $cc; AT = $a; Act = $hrs; Tgt = $std; Plan = $planH; RateF = ($rateUp * (1 + (G 0.02))) }) }
                if ($cc -eq '100401' -and $m -eq 'FG-004') { $o.Lines.Add([pscustomobject]@{ Kind = 'A'; CC = $cc; AT = 'IDLE'; Act = 0.5; Tgt = 0.0; Plan = 0.0; RateF = 1.0 }) }
            }
            $orders.Add($o)
        }
    }
}

# standard cost per KG of each product (material + conversion), used for the goods receipt credit
$StdCost = @{}
foreach ($m in $Prod.Keys) {
    $p = $Prod[$m]; $c = 0.0
    foreach ($b in $p.Bom) { $c += [double]$b[1] * [double]$Comp[$b[0]][1] }
    foreach ($e in $p.Eq) { $acts = if ($RuleB -contains $e[0]) { @('EQ1L', 'EQ1U') } else { @('MACHHR', 'LABOR', 'UTIL') }; foreach ($a in $acts) { $c += [double]$e[1] / 1000.0 * $Rate[$a] } }
    $StdCost[$m] = $c
}

# ---------------- CSV helpers ----------------
function Fmt($v) {
    if ($null -eq $v) { return '' }
    if ($v -is [double] -or $v -is [int] -or $v -is [decimal]) { return ([double]$v).ToString('0.######', $inv) }
    $s = [string]$v
    if ($s -match '[",\r\n]') { return '"' + $s.Replace('"', '""') + '"' }
    return $s
}
function Write-Csv([string]$path, [string[]]$header, $rows) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine((($header | ForEach-Object { Fmt $_ }) -join ','))
    foreach ($r in $rows) { [void]$sb.AppendLine(((@($r) | ForEach-Object { Fmt $_ }) -join ',')) }
    [IO.File]::WriteAllText($path, $sb.ToString(), (New-Object System.Text.UTF8Encoding $false))
}
$HdrMat = @('Plant Code', 'Material Code', 'Material Description', 'Cost Element Code', 'Cost Element Description', 'Material LIFO Pool Code', 'Material LIFO Pool Description',
    'Component Cost Center Description', 'Component Cost Center Code', 'Component Activity Type Code', 'Component Activity Type Description', 'Component Material Code',
    'Component Material Description', 'Component LIFO Pool Code', 'Component LIFO Pool Description', 'Actual Quantity', 'Actual Quantity KG', 'Actual Quantity DWQ',
    'Actual Quantity DWT', 'Actual Time', 'Actual Amount USD', 'Actual CPU Per 100 KG Local', 'Target Quantity', 'Target Quantity KG', 'Target Amount USD', 'Target CPU Per 100 KG USD')
$HdrOrd = @('Plant Code', 'Material Code', 'Material Description', 'Cost Element Code', 'Cost Element Description', 'Material LIFO Pool Code', 'Material LIFO Pool Description',
    'Component Activity Type Code', 'Component Activity Type Description', 'Component Cost Center Code', 'Component Cost Center Description', 'Product Family Code',
    'Product Family Description', 'Order', 'Component Material Code', 'Component Material Description', 'Component LIFO Pool Code', 'Component LIFO Pool Description',
    'Actual Quantity', 'Actual Quantity KG', 'Actual Time', 'Actual Amount USD', 'Actual CPU Per 100 KG USD', 'Target Quantity', 'Target Quantity KG', 'Target Amount USD',
    'Target CPU Per 100 KG USD', 'Quantity Variance', 'Quantity Variance KG', 'Quantity Variance Value USD', 'Price Variance Value USD', 'Price Variance CPU per 100 Kg USD',
    'Total Variance USD', 'Plan Quantity', 'Plan Time', 'Plan Amount USD')
if ($HdrMat.Count -ne 26 -or $HdrOrd.Count -ne 36) { throw 'Export header definition broken (expected 26 / 36 columns).' }
$HdrBom = @('Company Code', 'Plant', 'Plant Description', 'Parent Procurement Type', 'Parent LIFO Pool', 'Parent UOM', 'Parent', 'Parent Description', 'Costing Version', 'BOM',
    'Alt BOM', 'Component Sequence', 'Component Procurement Type', 'Component LIFO Pool', 'Special Procurement Type', 'Special Procurement Description', 'Component Company Code',
    'Component Plant', 'Component UOM', 'Component Material Type', 'Component', 'Component Description', 'Base Quantity', 'Component Quantity', 'Quantity Per 1', 'Bulk Material', 'Spec_Costing')
$HdrCpu = @('Material Code', 'Material Description', 'Plant Code', 'Plant Description', 'Currency Code', 'UOM Code', 'Amount', 'LOT Size KG', 'Total Amount Per Unit')
$HdrProd = @('Period', 'Plant', 'Activity Type', 'LIFO Pool - Material', 'Family', 'Material', 'Material Desc', 'Order', 'KG Prod', 'KG Planned')
$HdrCctr = @('Period', 'Plant', 'CCTR', 'Description', 'Act Abs', 'Plan Abs', 'Fcst Abs')

function CompCode([string]$c) { if ($c -match '^\d+$') { return [double]$c } else { return $c } }   # numeric codes exported as numbers (leading zeros lost)

# BOM and Target CPU (same for all snapshots)
$bomRows = New-Object System.Collections.Generic.List[object]
foreach ($m in $Prod.Keys) {
    $p = $Prod[$m]; $seq = 0
    foreach ($b in $p.Bom) {
        $seq += 10; $c = $b[0]; $cd = $Comp[$c]; $pp = $Pool[$cd[2]]
        $bomRows.Add(@('C100', $Plant, $PlantDesc, 'E', $Pool[$p.P][0], 'KG', $m, $p.D, '', '00000001', '01', ('{0:0000}' -f $seq), $(if ($cd[2] -eq 'WIP') { 'E' } else { 'F' }), $pp[0], '', '', 'C100', $Plant, 'KG',
            $(if ($cd[2] -eq 'WIP') { 'HALB' } else { 'ROH' }), $c, $cd[0], 1000.0, (R3 (1000 * [double]$b[1])), [double]$b[1], '', ''))
    }
}
$cpuRows = New-Object System.Collections.Generic.List[object]
foreach ($c in $Comp.Keys) { $cd = $Comp[$c]; $cpuRows.Add(@((CompCode $c), $cd[0], $Plant, $PlantDesc, 'USD', 'KG', (R2 ([double]$cd[1] * 100)), 100.0, [double]$cd[1])) }

# ---------------- snapshots ----------------
$expected = [ordered]@{ seed = $Seed; snapshots = @() }
foreach ($snap in $Snapshots) {
    $sd = [datetime]$snap.Date; $per = $Periods | Where-Object { $_.Sap -eq $snap.Sap }
    $dir = Join-Path $OutDir $snap.Id; $null = New-Item -ItemType Directory -Force $dir
    $sel = @($orders | Where-Object { $_.Per.Sap -eq $snap.Sap -and ($snap.Final -or $_.Day -lt $sd.Day) })
    $ordRows = New-Object System.Collections.Generic.List[object]
    $prodRows = New-Object System.Collections.Generic.List[object]
    $exp = New-Object System.Collections.Generic.List[object]   # expected order x component lines
    foreach ($o in $sel) {
        $p = $Prod[$o.Mat]; $mp = $Pool[$p.P]
        $tgtF = if ($o.NoPlan) { 0.0 } else { 1.0 }
        foreach ($l in $o.Lines) {
            if ($l.Kind -eq 'C') {
                $cd = $Comp[$l.Comp]; $cp = $Pool[$cd[2]]; $price = [double]$cd[1]
                $act = if ($l.NotIssuedBefore -and $sd -lt $l.NotIssuedBefore) { 0.0 } else { $l.Act }
                $tq = $l.Tgt * $tgtF; $pq = $l.Plan * $tgtF
                $aa = R2 ($act * $price * (1 + $l.PriceNoise)); $ta = R2 ($tq * $price); $pa = R2 ($pq * $price)
                $ordRows.Add(@([double]$Plant, $o.Mat, $p.D, $cp[2], $cp[3], $mp[0], $mp[1], '', '', '', '', $p.F, $FamDesc[$p.F], $o.Order, (CompCode $l.Comp), $cd[0], $cp[0], $cp[1],
                    $act, $act, 0.0, $aa, $(if ($act) { R2 ($aa / $act * 100) } else { 0.0 }), $tq, $tq, $ta, (R2 ($price * 100)), (R3 ($act - $tq)), (R3 ($act - $tq)), (R2 (($act - $tq) * $price)),
                    (R2 ($aa - $act * $price)), $(if ($act) { R2 (($aa / $act - $price) * 100) } else { 0.0 }), (R2 ($aa - $ta)), $pq, 0.0, $pa))
                $exp.Add([pscustomobject]@{ Order = $o.Ord7; Mat = $o.Mat; Comp = $l.Comp; Act = $act; Tgt = $tq; Price = $price; NoPlan = $o.NoPlan; Q = 0.0; Kg = $o.Kg; NoProdRow = $o.NoProdRow })
            } else {
                $r = $Rate[$l.AT]; $aa = R2 ($l.Act * $r * $l.RateF); $tq = $l.Tgt * $tgtF; $ta = R2 ($tq * $r); $pa = R2 ($l.Plan * $tgtF * $r)
                $ordRows.Add(@([double]$Plant, $o.Mat, $p.D, '620000', 'Activity allocation', $mp[0], $mp[1], $l.AT, $ActDesc[$l.AT], [double]$l.CC, $CcName[$l.CC], $p.F, $FamDesc[$p.F], $o.Order, '', '', '', '',
                    $l.Act, 0.0, $l.Act, $aa, 0.0, $tq, 0.0, $ta, 0.0, (R3 ($l.Act - $tq)), 0.0, (R2 (($l.Act - $tq) * $r)), (R2 ($aa - $l.Act * $r)), 0.0, (R2 ($aa - $ta)), (R3 ($l.Plan * $tgtF)), (R3 ($l.Plan * $tgtF)), $pa))
            }
        }
        # output line (goods receipt at standard cost): component = material, negative quantity
        $gr = R2 (-$o.Kg * $StdCost[$o.Mat]); $tgr = if ($o.NoPlan) { 0.0 } else { $gr }; $tqo = if ($o.NoPlan) { 0.0 } else { -$o.Kg }
        $ordRows.Add(@([double]$Plant, $o.Mat, $p.D, $Pool.FG[2], $Pool.FG[3], $mp[0], $mp[1], '', '', '', '', $p.F, $FamDesc[$p.F], $o.Order, $o.Mat, $p.D, $mp[0], $mp[1],
            (-$o.Kg), (-$o.Kg), 0.0, $gr, (R2 ($StdCost[$o.Mat] * 100)), $tqo, $tqo, $tgr, (R2 ($StdCost[$o.Mat] * 100)), (R3 (-$o.Kg - $tqo)), (R3 (-$o.Kg - $tqo)), (R2 ($gr - $tgr)), 0.0, 0.0, (R2 ($gr - $tgr)),
            $(if ($o.NoPlan) { 0.0 } else { -$o.PlanKg }), 0.0, $(if ($o.NoPlan) { 0.0 } else { R2 (-$o.PlanKg * $StdCost[$o.Mat]) })))
        if (-not $o.NoProdRow) { $prodRows.Add(@($per.Yypp, [double]$Plant, '', $mp[0], $p.F, $o.Mat, $p.D, [double]$o.Ord7, $o.Kg, $o.PlanKg)) }
    }
    # material-level export = aggregation of the order export without Order / Product Family
    $agg = [ordered]@{}
    foreach ($r in $ordRows) {
        $k = ($r[0], $r[1], $r[3], $r[5], $r[9], $r[7], $r[14], $r[16]) -join '|'
        if (-not $agg.Contains($k)) { $agg[$k] = [pscustomobject]@{ R = $r; AQ = 0.0; AT = 0.0; AA = 0.0; TQ = 0.0; TA = 0.0 } }
        $a = $agg[$k]; $a.AQ += $r[18]; $a.AT += $r[20]; $a.AA += $r[21]; $a.TQ += $r[23]; $a.TA += $r[25]
    }
    $matRows = New-Object System.Collections.Generic.List[object]
    foreach ($a in $agg.Values) {
        $r = $a.R; $isComp = ($r[14] -ne '')
        $matRows.Add(@($r[0], $r[1], $r[2], $r[3], $r[4], $r[5], $r[6], $r[10], $r[9], $r[7], $r[8], $r[14], $r[15], $r[16], $r[17], (R3 $a.AQ), $(if ($isComp) { R3 $a.AQ } else { 0.0 }), 0.0, 0.0, (R3 $a.AT),
            (R2 $a.AA), $(if ($isComp -and $a.AQ) { R2 ($a.AA / $a.AQ * 100) } else { 0.0 }), (R3 $a.TQ), $(if ($isComp) { R3 $a.TQ } else { 0.0 }), (R2 $a.TA), $(if ($isComp -and $a.TQ) { R2 ($a.TA / $a.TQ * 100) } else { 0.0 })))
    }
    # cost center report: actual / plan of activity lines by cost center
    $ccAct = @{}; $ccPlan = @{}
    foreach ($r in $ordRows) { if ($r[7] -ne '' -and $r[7] -ne 'IDLE') { $k = ([int]($r[9])).ToString(); $ccAct[$k] = (Num $ccAct[$k]) + $r[21]; $ccPlan[$k] = (Num $ccPlan[$k]) + $r[35] } }
    $cctrRows = @($Cfg.equipment | ForEach-Object { $k = [string]$_.cctr; , @($per.Yypp, $Plant, $k, $CcName[$k], (R2 ((Num $ccAct[$k]) * 1.08)), (R2 ((Num $ccPlan[$k]) * 1.05)), (R2 ((Num $ccPlan[$k]) * 1.07))) })

    Write-Csv (Join-Path $dir 'po_order.csv') $HdrOrd $ordRows
    Write-Csv (Join-Path $dir 'po_material.csv') $HdrMat $matRows
    Write-Csv (Join-Path $dir 'production.csv') $HdrProd $prodRows
    Write-Csv (Join-Path $dir 'bom.csv') $HdrBom $bomRows
    Write-Csv (Join-Path $dir 'target_cpu.csv') $HdrCpu $cpuRows
    Write-Csv (Join-Path $dir 'cctr.csv') $HdrCctr $cctrRows
    [IO.File]::WriteAllText((Join-Path $dir 'meta.json'), (([ordered]@{ id = $snap.Id; sapPeriod = $snap.Sap; snapshotDate = $snap.Date; final = $snap.Final; plant = $Plant } | ConvertTo-Json)), (New-Object System.Text.UTF8Encoding $false))

    # ---------- expected values: independent re-computation of the Details logic ----------
    $byOrderHasTarget = @{}; foreach ($e in $exp) { if ($e.Tgt -ne 0) { $byOrderHasTarget[$e.Order] = $true } }
    $types = [ordered]@{ 'Usage' = 0.0; 'Not issued' = 0.0; 'Substitution / unplanned' = 0.0; 'No plan - target by BOM' = 0.0 }
    $counts = [ordered]@{ 'Usage' = 0; 'Not issued' = 0; 'Substitution / unplanned' = 0; 'No plan - target by BOM' = 0 }
    $byMat = @{}; $over5k = 0; $over5p = 0; $noPlanOrders = @{}
    foreach ($e in $exp) {
        $tgt = $e.Tgt
        if (-not $byOrderHasTarget.ContainsKey($e.Order)) {
            $q = [double](($Prod[$e.Mat].Bom | Where-Object { $_[0] -eq $e.Comp } | Select-Object -First 1)[1])
            $tgt = $e.Kg * $q     # Production KG, or (no Production row) |output line KG| - both equal the produced KG here
        }
        $usd = ($e.Act - $tgt) * $e.Price
        if ($e.Act -eq 0 -and $tgt -eq 0) { continue }
        $t = if (-not $byOrderHasTarget.ContainsKey($e.Order)) { 'No plan - target by BOM' } elseif ($tgt -ne 0 -and $e.Act -eq 0) { 'Not issued' } elseif ($tgt -eq 0 -and $e.Act -ne 0) { 'Substitution / unplanned' } elseif ($usd -ne 0) { 'Usage' } else { '' }
        if ($t -eq '') { continue }
        if ($t -eq 'No plan - target by BOM') { $noPlanOrders[$e.Order] = 1 }
        $types[$t] += $usd; $counts[$t]++
        $byMat[$e.Mat] = (Num $byMat[$e.Mat]) + $usd
        $pct = if ($tgt -ne 0) { ($e.Act - $tgt) / [math]::Abs($tgt) } else { $null }
        if ([math]::Abs($usd) -ge $Cfg.thresholds.usd) { $over5k++ } elseif ($null -ne $pct -and [math]::Abs($pct) -gt $Cfg.thresholds.pct -and [math]::Abs($usd) -ge $Cfg.thresholds.minUsd) { $over5p++ }
    }
    $total = 0.0; foreach ($v in $types.Values) { $total += $v }
    $issues = @($byMat.Keys | Where-Object { [math]::Abs($byMat[$_]) -ge $Cfg.tiers.coldStartTier2Usd } | Sort-Object | ForEach-Object {
        [ordered]@{ material = $_; usd = (R2 $byMat[$_]); tier = $(if ([math]::Abs($byMat[$_]) -ge $Cfg.tiers.coldStartTier1Usd) { 1 } else { 2 }) } })
    $ordAmt = 0.0; foreach ($r in $ordRows) { $ordAmt += $r[21] }
    $expected.snapshots += [ordered]@{
        id = $snap.Id; sapPeriod = $snap.Sap; snapshotDate = $snap.Date; orders = $sel.Count; orderRows = $ordRows.Count; materialRows = $matRows.Count
        actualAmountUSD = (R2 $ordAmt); usageTotal = (R2 $total)
        byType = [ordered]@{ Usage = (R2 $types['Usage']); 'Not issued' = (R2 $types['Not issued']); 'Substitution / unplanned' = (R2 $types['Substitution / unplanned']); 'No plan - target by BOM' = (R2 $types['No plan - target by BOM']) }
        countByType = $counts; noPlanOrders = $noPlanOrders.Count; over5K = $over5k; over5Pct = $over5p; missingTargetCpu = 0; issuesAtOrAbove5K = $issues
    }
    Write-Host ("{0,-8} {1}  orders {2,3}  order rows {3,4}  material rows {4,4}  Usage F/(U) {5,12:N0}  issues: {6}" -f $snap.Id, $snap.Date, $sel.Count, $ordRows.Count, $matRows.Count, $total, (($issues | ForEach-Object { "$($_.material) {0:N0} T$($_.tier)" -f $_.usd }) -join ', '))
}
[IO.File]::WriteAllText((Join-Path $OutDir 'expected.json'), ($expected | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding $false))

# ---------------- demo "user" actions between runs (applied by Apply-DemoUserActions.ps1) ----------------
$ua = [ordered]@{
    _comment = 'Demo only: what a user would type into UV Comments between weekly runs. applyAfter = run date after which the change is made (before the next run).'
    actions = @(
        [ordered]@{ applyAfter = '2026-10-31'; issueId = 'UV-2027001-FG-001'; fields = [ordered]@{ 'Status' = 'Reviewed'; 'Reviewed on' = '2026-11-02'; 'Owner group' = 'Plant'; 'Review result' = 'Confirmed'; 'Reviewer' = 'Cost accountant'; 'Review date' = '2026-11-02'; 'Intervention on' = '2026-11-04'; 'Intervention' = 'Dosing of RM-101 re-checked; scale recalibrated'; 'Decision on' = '2026-11-04'; 'Decision' = 'Recalibrate scale monthly'; 'Root cause' = 'Scale drift' } },
        [ordered]@{ applyAfter = '2026-11-30'; issueId = 'UV-2027002-FG-001'; fields = [ordered]@{ 'Status' = 'Reviewed'; 'Reviewed on' = '2026-12-01'; 'Owner group' = 'Plant'; 'Review result' = 'Confirmed'; 'Reviewer' = 'Cost accountant'; 'Review date' = '2026-12-01'; 'Due date' = '2026-12-20' } },
        [ordered]@{ applyAfter = '2026-12-08'; issueId = 'UV-2027002-FG-001'; fields = [ordered]@{ 'Intervention on' = '2026-12-14'; 'Intervention' = 'Dosing scale replaced'; 'Decision on' = '2026-12-14'; 'Decision' = 'Replace dosing scale' } },
        [ordered]@{ applyAfter = '2026-12-08'; issueId = 'UV-2027003-FG-003'; fields = [ordered]@{ 'Status' = 'Reviewed'; 'Reviewed on' = '2026-12-09'; 'Review result' = 'Confirmed'; 'Reviewer' = 'Cost accountant'; 'Review date' = '2026-12-09'; 'Playbook invoked' = 'Y'; 'Intervention on' = '2026-12-10'; 'Intervention' = 'Goods issue of RM-107 posted for both orders (playbook PB-NI)' } },
        [ordered]@{ applyAfter = '2026-12-08'; issueId = 'UV-2027003-FG-005'; fields = [ordered]@{ 'Reviewed on' = '2026-12-09'; 'Review result' = 'False positive'; 'Reviewer' = 'Cost accountant'; 'Review date' = '2026-12-09' } }
    )
}
[IO.File]::WriteAllText((Join-Path $OutDir 'user-actions.json'), ($ua | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding $false))
Write-Host "Sample data written to $OutDir (seed $Seed)" -ForegroundColor Green
