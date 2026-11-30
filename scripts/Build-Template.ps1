<#
.SYNOPSIS
  Builds template\Variance Template.xlsx from scratch through Excel COM: sheets, headers, formulas, names, pivots,
  validation lists and formats. No data, no external connections, no macros.

.DESCRIPTION
  Formula capacity: settings.capacity.detailsRows (Details rows 2..N, Report Pivot rows 7..N+5). BOM rows 2..5000,
  Target CPU rows 3..1002, UV Comments rows 2..1000. Thresholds are workbook names filled from config\settings.json
  (re-synced on every run by Refresh-Workbook.ps1). The sheets Equipment Load, Equipment Charts, Unit Cost and KPI
  are filled by their scripts.
  Personal information (author, last modified by) is removed on save (Workbook.RemovePersonalInformation).

.EXAMPLE
  .\scripts\Build-Template.ps1            # refuses to overwrite an existing template
  .\scripts\Build-Template.ps1 -Force
#>
[CmdletBinding()]
param([string]$OutFile, [switch]$Force)
. "$PSScriptRoot\Common.ps1"
$Cfg = Get-Settings
if (-not $OutFile) { $OutFile = Get-RootPath $Cfg.paths.template }
$OutFile = [IO.Path]::GetFullPath($OutFile)
if ((Test-Path $OutFile) -and -not $Force) { throw "Template exists: $OutFile (use -Force to rebuild)." }
$null = New-Item -ItemType Directory -Force (Split-Path $OutFile)

$N = [int]$Cfg.capacity.detailsRows          # Details last formula row
$RPL = $N + 5                               # Report Pivot last formula row
$BOML = 5000; $CPUL = 1002; $UVL = 1000

$Sheets = @('Checks', 'Latency Dashboard', 'Process Order Summarization', 'Process Order Sum with Order', 'Target CPU', 'Report Pivot', 'Details', 'Production',
    'Usage Variance Summary', 'Variance by Type', 'BOM', 'UV Comments', 'Run Log', 'Equipment Load', 'Equipment Charts', 'Unit Cost', 'KPI')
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
$HdrBom = @('Company Code', 'Plant', 'Plant Description', 'Parent Procurement Type', 'Parent LIFO Pool', 'Parent UOM', 'Parent', 'Parent Description', 'Costing Version', 'BOM',
    'Alt BOM', 'Component Sequence', 'Component Procurement Type', 'Component LIFO Pool', 'Special Procurement Type', 'Special Procurement Description', 'Component Company Code',
    'Component Plant', 'Component UOM', 'Component Material Type', 'Component', 'Component Description', 'Base Quantity', 'Component Quantity', 'Quantity Per 1', 'Bulk Material', 'Spec_Costing', 'Key (Parent & Component)')
$HdrProd = @('Period', 'Plant', 'Activity Type', 'LIFO Pool - Material', 'Family', 'Material', 'Material Desc', 'Order', 'KG Prod', 'KG Planned')
$HdrUV = @('Material Code', 'Comment', 'Period', 'Status (Auto / Reviewed / Closed)', 'Updated', 'Key (Material|Period)', 'First detected', 'Reviewed on', 'Resolved on', 'Period start',
    'Days into period at detection (proxy)', 'Ack latency (d) = Reviewed on - First detected', 'Resolution latency (d)', '', 'Notes', 'Days open', 'Issue ID',
    'Owner group (Plant / Planning / Master data / Costing)', 'Decision on', 'Decision (what was decided)', 'Due date', 'Root cause', 'Exposure first logged, USD',
    'Current exposure, USD', 'Peak |exposure|, USD', 'Last seen >= threshold', 'Reopened on', 'Decision latency (d) = Decision on - First detected',
    'Time to close (d) = Resolved on - First detected', 'Overdue', 'Tier', 'Threshold basis', 'Alert generated (Td)', 'Routed to', 'Routed on', 'Intervention on (Tr)',
    'Intervention (what was done)', 'Review result (Confirmed / False positive / Pending)', 'Reviewer', 'Review date', 'Playbook', 'Playbook invoked (Y/N)', 'Source as of',
    'Data lag (d) = Td - Source as of', 'DT (d) = Tr - Td', 'DT business days', 'Ack lag (d) = Reviewed on - Td', 'Action lag (d) = Tr - Reviewed on', 'Alert no.', 'Mature for AAR (1/0)', 'Acted within AARDays (1/0)')
$HdrLog = @('Run date/time', 'SAP period', 'Access YYPP', 'Validation status', 'Failed checks', 'Order_Detail rows loaded', 'Material rows loaded', 'Total Usage F/(U)', 'Usage', 'Not issued',
    'Substitution', 'No plan (BOM)', 'Comments written', 'Comments kept (Reviewed)', 'Notes')

function Hdr($ws, [int]$row, [string[]]$h) { Put-Block $ws $row 1 @(, $h); $rg = $ws.Range($ws.Cells.Item($row, 1), $ws.Cells.Item($row, $h.Count)); $rg.Font.Bold = $true; $rg.Interior.Color = $HDRFILL; $rg.WrapText = $true }
function F($ws, [string]$addr, [string]$f) { $ws.Range($addr).Formula = $f }
function F2($ws, [string]$addr, [string]$f) { $ws.Range($addr).Formula2 = $f }
function Title($ws, [string]$addr, [string]$text, [int]$size = 12) { $ws.Range($addr).Value2 = $text; $ws.Range($addr).Font.Bold = $true; $ws.Range($addr).Font.Size = $size }

$xl = New-HiddenExcel
$wb = $null
try {
    $wb = $xl.Workbooks.Add()
    $xl.Calculation = -4135   # manual while building (needs an open workbook)
    while ($wb.Worksheets.Count -lt $Sheets.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    for ($i = 0; $i -lt $Sheets.Count; $i++) { $wb.Worksheets.Item($i + 1).Name = $Sheets[$i] }
    Set-WorkbookNames $wb (Get-Date).Date
    $W = @{}; foreach ($sn in $Sheets) { $W[$sn] = $wb.Worksheets.Item($sn) }

    # ---------- export sheets (plain tables) ----------
    foreach ($pair in @(@('Process Order Summarization', $HdrMat), @('Process Order Sum with Order', $HdrOrd))) {
        $ws = $W[$pair[0]]
        Put-Block $ws 1 1 @(@('Fiscal Period', 'All'), @('SAP Fiscal Period', ''), @('Plant Code', ''))
        $ws.Range('A4').Value2 = 'Paste the export below: headers in row 5, data from row 6, last row "Grand Total". B2 = fiscal period YYYYPPP.'
        $ws.Range('A4').Font.Italic = $true
        Hdr $ws 5 $pair[1]
        $ws.Range('B2').NumberFormat = '@'
    }

    # ---------- Target CPU ----------
    $ws = $W['Target CPU']
    Put-Block $ws 1 1 @(, @('Cost Component Description', '', '', '', '', '', '', 'Total', 'Total', 'Total'))
    Hdr $ws 2 @('Material Code', 'Price key', 'Material Description', 'Plant Code', 'Plant Description', 'Currency Code', 'UOM Code', 'Amount', 'LOT Size KG', 'Total Amount Per Unit')
    # price key: numeric codes padded to 6 digits (exports drop leading zeros), other codes as text
    F $ws "B3:B$CPUL" '=IF(A3="","",IF(ISNUMBER(A3),TEXT(A3,"000000"),A3&""))'

    # ---------- Report Pivot ----------
    $ws = $W['Report Pivot']
    Put-Block $ws 1 1 @(@('Fiscal Period', 'All'), @('SAP Fiscal Period', ''), @('Plant Code', ''))
    $ws.Range('B2').NumberFormat = '@'
    $ws.Range('A4').Value2 = 'Built by scripts\Refresh-Workbook.ps1 from "Process Order Sum with Order" (component lines, order x component). Columns M:P are formulas.'
    $ws.Range('A4').Font.Italic = $true
    F $ws 'N4' "=SUMIF(A7:A$RPL,`"<>Grand Total`",N7:N$RPL)"
    F $ws 'O4' "=SUMIF(A7:A$RPL,`"<>Grand Total`",O7:O$RPL)"
    Hdr $ws 6 @('Product Family Code', 'Material Code', 'Material Description', 'Order', 'Component Material Code', 'Component Material Description', 'Component LIFO Pool Code',
        'Actual Quantity', 'Actual Quantity KG', 'Target Quantity', 'Actual Amount USD', 'Actual CPU Per 100 KG USD', 'Target CPU', 'Usage Var Qty F/(U)', 'Usage F/(U)', 'Component')
    F $ws "M7:M$RPL" '=IFERROR(VLOOKUP($P7,''Target CPU''!$B:$J,9,FALSE),"")'
    F $ws "N7:N$RPL" '=H7-J7'
    F $ws "O7:O$RPL" '=IFERROR(M7*N7,0)'
    # component key: numeric codes padded to 6 digits so 12345 finds price key 012345
    F $ws "P7:P$RPL" '=IF(E7="","",IF(ISNUMBER(-E7),RIGHT("000000"&E7,6),E7&""))'
    $ws.Range("D7:D$RPL").NumberFormat = '@'

    # ---------- Details ----------
    $ws = $W['Details']
    $hd = @(); foreach ($c in 'A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O') { $hd += "='Report Pivot'!${c}6" }
    $hd += '=B1&E1'; $hd += 'Variance Type'; $hd += 'Usage Var %'; $hd += 'Flag'; $hd += 'BOM Target (prod KG x Qty Per 1)'; $hd += 'BOM vs SAP Target %'; $hd += 'Production Q-ty'
    Put-Block $ws 1 1 @(, $hd) -Formulas
    $rg = $ws.Range('A1:V1'); $rg.Font.Bold = $true; $rg.Interior.Color = $HDRFILL; $rg.WrapText = $true
    $rp = "'Report Pivot'!"
    $D7 = "${rp}`$D`$7:`$D`$$RPL"; $E7 = "${rp}`$E`$7:`$E`$$RPL"; $I7 = "${rp}`$I`$7:`$I`$$RPL"; $J7 = "${rp}`$J`$7:`$J`$$RPL"
    $bomU = "BOM!`$U`$2:`$U`$$BOML"; $bomG = "BOM!`$G`$2:`$G`$$BOML"; $bomY = "BOM!`$Y`$2:`$Y`$$BOML"; $bomK = "BOM!`$AB`$2:`$AB`$$BOML"
    # KG of the order: output line (component = material), else the pass-through intermediate (BOM Quantity Per 1 = 1)
    $outKg = "IF(ABS(SUMIFS($I7,$D7,${rp}D7,$E7,${rp}B7))>0,ABS(SUMIFS($I7,$D7,${rp}D7,$E7,${rp}B7)),IFERROR(ABS(SUMIFS($I7,$D7,${rp}D7,$E7,INDEX($bomU,MATCH(1,INDEX(($bomG=${rp}B7)*($bomY&`"`"=`"1`"),0),0)))),0))"
    $bomQty = "VALUE(INDEX($bomY,MATCH(${rp}B7&${rp}P7,$bomK,0)))"
    foreach ($c in 'A', 'B', 'C', 'E', 'F', 'G', 'H', 'I', 'K', 'L', 'M') { F $ws "${c}2:${c}$N" "=${rp}${c}7" }
    F $ws "D2:D$N" "=RIGHT(${rp}D7,7)"
    # Target: SAP target; order without any target -> produced KG (Production, else output line) x BOM Quantity Per 1; output line -> actual
    F $ws "J2:J$N" "=IF(OR(${rp}J7<>0,${rp}E7=`"`",COUNTIFS($D7,${rp}D7,$J7,`"<>0`")>0),${rp}J7,IF(${rp}E7=${rp}B7,${rp}H7,IF(N(`$V2)>0,`$V2,$outKg)*IFERROR($bomQty,0)))"
    F $ws "N2:N$N" '=H2-J2'
    F $ws "O2:O$N" '=IFERROR(M2*N2,0)'
    F $ws "P2:P$N" '=B2&E2'
    F $ws "Q2:Q$N" "=IF(OR(E2=`"`",E2=0,E2=B2,AND(H2=0,J2=0)),`"`",IF(COUNTIFS($D7,${rp}D7,$J7,`"<>0`")=0,`"No plan - target by BOM`",IF(AND(J2<>0,H2=0),`"Not issued`",IF(AND(J2=0,H2<>0),`"Substitution / unplanned`",IF(O2<>0,`"Usage`",`"`")))))"
    F $ws "R2:R$N" '=IF(OR(Q2="",J2=0),"",N2/ABS(J2))'
    F $ws "S2:S$N" '=IF(Q2="","",IF(ABS(N(O2))>=ThrUSD,"Over 5K",IF(ISNUMBER(R2),IF(AND(ABS(R2)>ThrPct,ABS(N(O2))>=ThrMinUSD),"Over 5%",""),"")))'
    F $ws "T2:T$N" "=IF(OR(E2=`"`",E2=0,E2=B2,N(${rp}J7)=0),`"`",IF($outKg=0,`"`",IFERROR($outKg*$bomQty,`"not in BOM`")))"
    F $ws "U2:U$N" "=IF(ISNUMBER(T2),T2/${rp}J7-1,`"`")"
    F $ws "V2:V$N" '=IF(OR(E2="",E2=0,E2=B2),"",IFERROR(SUMIFS(Production!$I:$I,Production!$H:$H,D2),0))'
    # formats keep full precision in the displayed text: ACE (IMEX=1) reads mixed columns as displayed text
    $ws.Range("H2:J$N").NumberFormat = '#,##0.000###'; $ws.Range("K2:K$N").NumberFormat = '#,##0.00##'; $ws.Range("M2:M$N").NumberFormat = '0.0000##'
    $ws.Range("N2:N$N").NumberFormat = '#,##0.000###'; $ws.Range("O2:O$N").NumberFormat = '#,##0.00##;[Red]-#,##0.00##;0'; $ws.Range("R2:R$N").NumberFormat = '0.0%'; $ws.Range("U2:U$N").NumberFormat = '0.0%'
    $ws.Range("T2:T$N").NumberFormat = '#,##0.000'; $ws.Range("V2:V$N").NumberFormat = '#,##0'

    # ---------- Production, BOM ----------
    $ws = $W['Production']; Hdr $ws 1 $HdrProd
    $ws = $W['BOM']; Hdr $ws 1 $HdrBom
    F $ws "AB2:AB$BOML" '=IF(G2="","",G2&IF(ISNUMBER(-U2),RIGHT("000000"&U2,6),U2&""))'

    # ---------- UV Comments ----------
    $ws = $W['UV Comments']; Hdr $ws 1 $HdrUV
    $ws.Range('O1').Value2 = 'Status: Auto = script may overwrite the comment; Reviewed = your comment, never overwritten; Closed = exposure fell below the Tier 2 threshold (Resolved on set by the script). Grey columns are formulas; S-V, AJ-AN, AP are yours.'
    $ws.Range('O1').WrapText = $false
    F $ws "F2:F$UVL" '=IF(A2="","",A2&"|"&C2)'
    F $ws "J2:J$UVL" '=IF(C2="","",DATE(VALUE(LEFT(C2,4))-IF(AND(FYStart>1,MOD(FYStart-1+VALUE(RIGHT(C2,3))-1,12)+1>=FYStart),1,0),MOD(FYStart-1+VALUE(RIGHT(C2,3))-1,12)+1,1))'
    F $ws "K2:K$UVL" '=IF(OR(G2="",J2=""),"",G2-J2)'
    F $ws "L2:L$UVL" '=IF(OR(G2="",H2=""),"",H2-G2)'
    F $ws "M2:M$UVL" '=IF(OR(H2="",I2=""),"",I2-H2)'
    F $ws "P2:P$UVL" '=IF(G2="","",IF(I2="",RunDate,I2)-G2)'
    F $ws "AB2:AB$UVL" '=IF(OR(G2="",S2=""),"",S2-G2)'
    F $ws "AC2:AC$UVL" '=IF(OR(G2="",I2=""),"",I2-G2)'
    F $ws "AD2:AD$UVL" '=IF(AND(U2<>"",I2=""),IF(RunDate>U2,"Overdue",""),"")'
    F $ws "AR2:AR$UVL" '=IF(OR(AG2="",AQ2=""),"",AG2-AQ2)'
    F $ws "AS2:AS$UVL" '=IF(OR(AG2="",AJ2=""),"",IF(AJ2<AG2,"",AJ2-AG2))'
    F $ws "AT2:AT$UVL" '=IF(OR(AG2="",AJ2=""),"",IF(AJ2<AG2,"",NETWORKDAYS(AG2+1,AJ2)))'
    F $ws "AU2:AU$UVL" '=IF(OR(AG2="",H2=""),"",IF(H2<AG2,"",H2-AG2))'
    F $ws "AV2:AV$UVL" '=IF(OR(AJ2="",H2="",AG2=""),"",IF(OR(AJ2<AG2,H2<AG2),"",AJ2-H2))'
    F $ws "AX2:AX$UVL" '=IF(OR(A2="",AG2="",AND(AE2<>1,AE2<>2)),"",IF(NETWORKDAYS(AG2+1,RunDate)>=AARDays,1,0))'
    F $ws "AY2:AY$UVL" '=IF(AX2<>1,"",IF(AND(ISNUMBER(AT2),AT2<=AARDays),1,0))'
    foreach ($c in 'E', 'G', 'H', 'I', 'J', 'S', 'U', 'Z', 'AA', 'AG', 'AI', 'AJ', 'AN', 'AQ') { $ws.Range("${c}2:${c}$UVL").NumberFormat = 'yyyy-mm-dd' }
    foreach ($c in 'W', 'X', 'Y') { $ws.Range("${c}2:${c}$UVL").NumberFormat = $USDFMT }
    $ws.Range("C2:C$UVL").NumberFormat = '@'
    foreach ($c in 'F', 'J', 'K', 'L', 'M', 'P', 'AB', 'AC', 'AD', 'AR', 'AS', 'AT', 'AU', 'AV', 'AX', 'AY') { $ws.Range("${c}1").Interior.Color = (Rgb '#d9d9d9') }
    foreach ($c in 'S', 'T', 'U', 'V', 'AJ', 'AK', 'AL', 'AM', 'AN', 'AP') { $ws.Range("${c}1").Interior.Color = (Rgb '#fff2cc') }
    $dv = @(@("D2:D$UVL", 'Auto,Reviewed,Closed'), @("R2:R$UVL", 'Plant,Planning,Master data,Costing'), @("AL2:AL$UVL", 'Confirmed,False positive,Pending'), @("AP2:AP$UVL", 'Y,N'))
    foreach ($d in $dv) { $v = $ws.Range($d[0]).Validation; $v.Delete(); [void]$v.Add(3, 1, 1, $d[1]); $v.IgnoreBlank = $true }
    $ws.Columns.Item(2).ColumnWidth = 90; $ws.Columns.Item(2).WrapText = $true
    $ws.Range('A1:AY1').RowHeight = 60

    # ---------- Run Log ----------
    $ws = $W['Run Log']; Hdr $ws 1 $HdrLog
    $ws.Range("A2:A5000").NumberFormat = 'yyyy-mm-dd hh:mm'; $ws.Range("H2:L5000").NumberFormat = $USDFMT; $ws.Range("B2:C5000").NumberFormat = '@'

    # ---------- Checks ----------
    $ws = $W['Checks']
    F $ws 'A1' '="Month-end checks - process order usage variance (plant "&PlantCode&", period "&''Report Pivot''!B2&")"'
    $ws.Range('A1').Font.Bold = $true; $ws.Range('A1').Font.Size = 14
    Hdr $ws 3 @('KPI', 'Value', 'Lines', 'Target / meaning')
    $ws.Range('M3').Value2 = 'BOM check (SAP Target vs prod KG x BOM)'; $ws.Range('N3').Value2 = 'Value'; $ws.Range('O3').Value2 = 'Target / meaning'
    $ws.Range('M3:O3').Font.Bold = $true; $ws.Range('M3:O3').Interior.Color = $HDRFILL
    $d = "Details!"; $q = "${d}Q2:Q$N"; $o = "${d}O2:O$N"; $sF = "${d}S2:S$N"
    $rows = @(
        @(4, 'Total usage variance F/(U)', "=SUM($o)", '', ''),
        @(5, 'Real usage variance (Usage)', "=SUMIF($q,`"Usage`",$o)", "=COUNTIF($q,`"Usage`")", 'True over/under consumption vs BOM'),
        @(6, 'Not issued (planned, no goods issue)', "=SUMIF($q,`"Not issued`",$o)", "=COUNTIF($q,`"Not issued`")", 'Target 0 - posting issue, fix before close'),
        @(7, 'Substitution / unplanned component', "=SUMIF($q,`"Substitution / unplanned`",$o)", "=COUNTIF($q,`"Substitution / unplanned`")", 'Should be covered by Alt BOM'),
        @(8, 'Orders without plan (target by BOM)', "=SUMIF($q,`"No plan - target by BOM`",$o)", "=IFERROR(ROWS(UNIQUE(FILTER(${d}D2:D$N,$q=`"No plan - target by BOM`"))),0)", 'Target 0 orders - Lines column = number of orders'),
        @(9, 'Lines flagged Over 5K', "=SUMIF($sF,`"Over 5K`",$o)", "=COUNTIF($sF,`"Over 5K`")", '|Usage F/(U)| >= ThrUSD'),
        @(10, 'Lines flagged Over 5% (and >= 1K)', "=SUMIF($sF,`"Over 5%`",$o)", "=COUNTIF($sF,`"Over 5%`")", '|var %| > ThrPct and |USD| >= ThrMinUSD'),
        @(11, 'Data check: component = plant code', '', "=COUNTIF(${d}E2:E$N,PlantCode)", 'Must be 0 (wrong column mapping)'),
        @(12, 'Data capacity: Report Pivot data rows | Details capacity', "=IFERROR(MATCH(`"Grand Total`",'Report Pivot'!A:A,0)-7,0)", "=ROWS(${d}A2:A$N)", ''),
        @(13, 'Formula errors (Details, Report Pivot, UV Comments)', '', "=SUMPRODUCT(--ISERROR(${d}A2:V$N))+SUMPRODUCT(--ISERROR('Report Pivot'!A6:P$RPL))+SUMPRODUCT(--ISERROR('UV Comments'!A2:AY$UVL))", 'Must be 0'),
        @(14, 'Tie-out: total - sum of the four types', '=ROUND(B4-SUM(B5:B8),2)', '', 'Must be 0'),
        @(15, 'Last load Access = Excel (Run Log)', '', "=IFERROR(LOOKUP(2,1/('Run Log'!D2:D5000<>`"`"),'Run Log'!D2:D5000),`"no run yet`")", 'PASS = rows and Actual Amount USD tie (load committed)')
    )
    foreach ($r in $rows) { $ws.Cells.Item($r[0], 1).Value2 = $r[1]; if ($r[2]) { $ws.Cells.Item($r[0], 2).Formula2 = $r[2] }; if ($r[3]) { $ws.Cells.Item($r[0], 3).Formula2 = $r[3] }; if ($r[4]) { $ws.Cells.Item($r[0], 4).Value2 = $r[4] } }
    F $ws 'D12' '=IF(B12<=C12,"OK - "&TEXT(B12/C12,"0%")&" used","EXCEEDED - run scripts\Extend-Capacity.ps1 -Rows "&ROUNDUP(B12*1.5,-3))'
    $ws.Range('B4:B10').NumberFormat = $USDFMT; $ws.Range('B14').NumberFormat = '#,##0.00'; $ws.Range('C4:C13').NumberFormat = '#,##0'; $ws.Range('B12:C12').NumberFormat = '#,##0'
    $ws.Range('M4').Value2 = 'Lines compared'; F2 $ws 'N4' "=COUNT(${d}T2:T$N)"
    $ws.Range('M5').Value2 = 'Lines with BOM vs SAP Target diff > 1%'; F2 $ws 'N5' "=SUMPRODUCT(--(IFERROR(ABS(${d}U2:U$N),0)>ThrBomPct))"
    $ws.Range('O5').Value2 = 'Must be 0 - otherwise order components changed or BOM updated after order release'
    $ws.Range('M6').Value2 = 'SAP target component not in BOM'; F2 $ws 'N6' "=COUNTIF(${d}T2:T$N,`"not in BOM`")"
    $ws.Range('O6').Value2 = 'Must be 0 - BOM sheet missing component / alternative BOM used'
    $ws.Range('M7').Value2 = 'Component lines without Target CPU (price)'
    F2 $ws 'N7' "=SUMPRODUCT((${d}`$E`$2:`$E`$$N<>`"`")*(${d}`$E`$2:`$E`$$N<>0)*(${d}`$E`$2:`$E`$$N<>${d}`$B`$2:`$B`$$N)*(${d}`$M`$2:`$M`$$N=`"`")*(((${d}`$H`$2:`$H`$$N<>0)+(${d}`$J`$2:`$J`$$N<>0))>0))"
    $ws.Range('O7').Value2 = "Must be 0 - add the component to 'Target CPU' (else its usage variance shows as 0 USD)"
    Title $ws 'A19' 'Exceptions (Not issued, Substitution, No plan, flagged lines) - sorted by absolute variance'
    Hdr $ws 20 @('Material', 'Material Description', 'Order', 'Component', 'Component Description', 'Variance Type', 'Actual Qty', 'Target Qty', 'Usage Var %', 'Usage F/(U)', 'Flag')
    F2 $ws 'A21' "=LET(d,${d}A2:S$N,cond,(${d}Q2:Q$N=`"Not issued`")+(${d}Q2:Q$N=`"Substitution / unplanned`")+(${d}Q2:Q$N=`"No plan - target by BOM`")+(${d}S2:S$N<>`"`"),x,FILTER(INDEX(d,SEQUENCE(ROWS(d)),{2,3,4,5,6,17,8,10,18,15,19}),cond>0,`"none`"),IFERROR(SORTBY(x,ABS(INDEX(x,0,10)),-1),x))"
    $ws.Range('M19').Value2 = 'BOM vs SAP Target mismatches (> 1% or component not in BOM)'; $ws.Range('M19').Font.Bold = $true
    $ws.Range('M20:S20').Value2 = [object[]]@('Material', 'Order', 'Component', 'Component Description', 'SAP Target', 'BOM Target', 'Diff %')
    $ws.Range('M20:S20').Font.Bold = $true; $ws.Range('M20:S20').Interior.Color = $HDRFILL
    F2 $ws 'M21' "=LET(d,${d}A2:U$N,t,${d}T2:T$N,u,${d}U2:U$N,cond,(IFERROR(ABS(u),0)>ThrBomPct)+(t=`"not in BOM`"),FILTER(INDEX(d,SEQUENCE(ROWS(d)),{2,4,5,6,10,20,21}),cond>0,`"none - BOM matches SAP target`"))"
    $ws.Range("G21:H2000").NumberFormat = '#,##0'; $ws.Range("I21:I2000").NumberFormat = '0.0%'; $ws.Range("J21:J2000").NumberFormat = $USDFMT
    $ws.Columns.Item(1).ColumnWidth = 44; $ws.Columns.Item(2).ColumnWidth = 16; $ws.Columns.Item(4).ColumnWidth = 40; $ws.Columns.Item(13).ColumnWidth = 40

    # ---------- Latency Dashboard ----------
    $ws = $W['Latency Dashboard']; $u = "'UV Comments'!"
    $A = "${u}A2:A$UVL"; function UV([string]$c) { return "'UV Comments'!${c}2:${c}$UVL" }
    F $ws 'A1' '="Decision latency dashboard - usage variance issues (run date "&TEXT(RunDate,"yyyy-mm-dd")&")"'; $ws.Range('A1').Font.Bold = $true; $ws.Range('A1').Font.Size = 14
    $t12 = "((($(UV 'AE'))=1)+(($(UV 'AE'))=2))"
    $mature = "($A<>`"`")*$t12*(IFERROR(NETWORKDAYS($(UV 'AG')+1,RunDate),0)>=AARDays)"
    $lat = @(
        @('Issue lifecycle', '', ''),
        @('Issues tracked', "=COUNTA($A)", 'Rows in UV Comments (material x period at or above the Tier 2 threshold)'),
        @('Open issues', "=COUNTIFS($A,`"<>`",$(UV 'I'),`"`")", 'Resolved on is empty'),
        @('Waiting for review', "=COUNTIFS($A,`"<>`",$(UV 'D'),`"Auto`",$(UV 'I'),`"`")", 'Open and Status = Auto'),
        @('Avg days into period at detection (proxy)', "=IFERROR(AVERAGE($(UV 'K')),`"n/a`")", 'First detected - period start. Proxy only, not the detection latency'),
        @('Avg acknowledgement latency, days', "=IFERROR(AVERAGE($(UV 'L')),`"n/a`")", 'Reviewed on - First detected'),
        @('Avg resolution latency, days', "=IFERROR(AVERAGE($(UV 'M')),`"n/a`")", 'Resolved on - Reviewed on'),
        @('Oldest open issue, days', "=IFERROR(MAX(FILTER($(UV 'P'),($A<>`"`")*($(UV 'I')=`"`"))),`"n/a`")", 'Max days open among open issues'),
        @('Acknowledged (Reviewed on set)', "=COUNTIFS($A,`"<>`",$(UV 'H'),`"<>`")&`" of `"&COUNTA($A)", ''),
        @('Decided (Decision on set)', "=COUNTIFS($A,`"<>`",$(UV 'S'),`"<>`")&`" of `"&COUNTA($A)", ''),
        @('Avg decision latency, days (observed)', "=IFERROR(AVERAGE($(UV 'AB')),`"n/a`")", 'Decision on - First detected; decided issues only (open = censored, see Kaplan-Meier in Sync-IssueLog output)'),
        @('Avg time to close, days (closed only)', "=IFERROR(AVERAGE($(UV 'AC')),`"n/a`")", 'Resolved on - First detected'),
        @('Open exposure, USD', "=SUMPRODUCT(($A<>`"`")*($(UV 'I')=`"`")*IFERROR(ABS($(UV 'X')),0))", 'Sum of |Current exposure| of open issues'),
        @('USD-weighted age of open issues, days', "=IFERROR(SUMPRODUCT(($A<>`"`")*($(UV 'I')=`"`")*IFERROR(ABS($(UV 'X')),0)*IFERROR($(UV 'P')*1,0))/B16,`"n/a`")", 'Days open weighted by |Current exposure|'),
        @('Open past due date', "=COUNTIF($(UV 'AD'),`"Overdue`")", 'Open issues with Due date in the past'),
        @('Open - owner Plant', "=COUNTIFS($A,`"<>`",$(UV 'I'),`"`",$(UV 'R'),`"Plant`")", ''),
        @('Open - owner Planning', "=COUNTIFS($A,`"<>`",$(UV 'I'),`"`",$(UV 'R'),`"Planning`")", ''),
        @('Open - owner Master data', "=COUNTIFS($A,`"<>`",$(UV 'I'),`"`",$(UV 'R'),`"Master data`")", ''),
        @('Open - owner Costing', "=COUNTIFS($A,`"<>`",$(UV 'I'),`"`",$(UV 'R'),`"Costing`")", ''),
        @('Reopened issues', "=COUNTIFS($A,`"<>`",$(UV 'AA'),`"<>`")", 'Closed issues that came back (Reopened on set)'),
        @('Decision latency model - per issue, current alert only (alert-level AAR incl. earlier alerts of reopened issues: sheet KPI, section 4)', '', ''),
        @('Alerts Tier 1 / Tier 2', "=COUNTIFS($A,`"<>`",$(UV 'AE'),1)&`" / `"&COUNTIFS($A,`"<>`",$(UV 'AE'),2)", 'Tier 3 is informational (Checks), never routed'),
        @('Provisional thresholds (cold start)', "=COUNTIFS($A,`"<>`",$(UV 'AF'),`"provisional`")", 'Fewer than tiers.minHistory periods of history: fixed USD bands'),
        @('Avg DT, days = Intervention on - Alert generated', "=IFERROR(AVERAGE($(UV 'AS')),`"n/a`")", 'Alerts with a logged intervention; open alerts are censored'),
        @('Median DT, business days', "=IFERROR(MEDIAN($(UV 'AT')),`"n/a`")", ''),
        @('Avg data lag, days', "=IFERROR(AVERAGE($(UV 'AR')),`"n/a`")", 'Alert generated - Source as of (pipeline latency)'),
        @('Avg ack lag, days', "=IFERROR(AVERAGE($(UV 'AU')),`"n/a`")", 'Reviewed on - Alert generated'),
        @('Avg action lag, days', "=IFERROR(AVERAGE($(UV 'AV')),`"n/a`")", 'Intervention on - Reviewed on'),
        @('Mature alerts (>= AARDays business days old)', "=SUM($(UV 'AX'))", 'Denominator of AAR (UV Comments AX)'),
        @('Acted on within AARDays business days', "=SUM($(UV 'AY'))", 'Numerator of AAR (UV Comments AY)'),
        @('Alert-to-Action Ratio (AAR)', '=IF(B32=0,"n/a",B33/B32)', ''),
        @('Immature alerts (not yet in AAR)', "=SUMPRODUCT(($A<>`"`")*$t12)-B32", 'Younger than AARDays business days'),
        @('Reviewed alerts / false positives', "=COUNTIFS($A,`"<>`",$(UV 'AL'),`"Confirmed`")+COUNTIFS($A,`"<>`",$(UV 'AL'),`"False positive`")&`" / `"&COUNTIFS($A,`"<>`",$(UV 'AL'),`"False positive`")", 'Weekly false-positive review'),
        @('False-positive rate', "=IFERROR(COUNTIFS($A,`"<>`",$(UV 'AL'),`"False positive`")/(COUNTIFS($A,`"<>`",$(UV 'AL'),`"Confirmed`")+COUNTIFS($A,`"<>`",$(UV 'AL'),`"False positive`")),`"n/a`")", 'False positive / reviewed (pending excluded)'),
        @('Playbook alerts invoked / Tier 1 alerts', "=COUNTIFS($A,`"<>`",$(UV 'AP'),`"Y`")&`" / `"&COUNTIFS($A,`"<>`",$(UV 'AE'),1)", 'Pre-authorized playbooks (Tier 1 only)'),
        @('Avg DT playbook / non-playbook, days', "=IFERROR(TEXT(AVERAGEIFS($(UV 'AS'),$(UV 'AP'),`"Y`"),`"0.0`"),`"n/a`")&`" / `"&IFERROR(TEXT(AVERAGEIFS($(UV 'AS'),$(UV 'AP'),`"<>Y`"),`"0.0`"),`"n/a`")", '')
    )
    Hdr $ws 3 @('Metric', 'Value', 'Definition')
    $r = 4
    foreach ($l in $lat) {
        $ws.Cells.Item($r, 1).Value2 = $l[0]
        if ($l[1]) { $ws.Cells.Item($r, 2).Formula2 = $l[1] } elseif (-not $l[2]) { $ws.Cells.Item($r, 1).Font.Bold = $true; $ws.Cells.Item($r, 1).Interior.Color = $HDRFILL }
        if ($l[2]) { $ws.Cells.Item($r, 3).Value2 = $l[2] }
        $r++
    }
    # zone of AAR next to the value (row of 'Alert-to-Action Ratio (AAR)')
    $aarRow = 4; while ([string]$ws.Cells.Item($aarRow, 1).Value2 -ne 'Alert-to-Action Ratio (AAR)') { $aarRow++ }
    if ($aarRow -ne 34 -or [string]$ws.Cells.Item(32, 1).Value2 -notlike 'Mature alerts*') { throw "Latency Dashboard layout changed: AAR row $aarRow (formulas expect 32/33/34)." }
    F $ws "C$aarRow" '=IF(B32=0,"no mature alerts yet",IF(B34<AARFatigue,"alert fatigue (< 40%)",IF(B34<AARLow,"below target band",IF(B34<=AARHigh,"target band 55-75%",IF(B34<=AARConservative,"above band","thresholds too conservative (> 85%)")))))'
    $ws.Range("B$aarRow").NumberFormat = '0%'; $ws.Range('B16').NumberFormat = $USDFMT; $ws.Range('B37').NumberFormat = '0%'
    $ws.Range('B8:B10').NumberFormat = '0.0'; $ws.Range('B14:B15').NumberFormat = '0.0'; $ws.Range('B17').NumberFormat = '0.0'; $ws.Range('B27:B31').NumberFormat = '0.0'
    # row 40: alert-level AAR (all alerts in VA_Alerts incl. earlier alerts of reopened issues) - value written by Update-KPI.ps1
    if ($r -ne 40) { throw "Latency Dashboard layout changed: first free row $r (expected 40)." }
    $ws.Cells.Item(40, 1).Value2 = 'AAR - all alerts (VA_Alerts, same as KPI section 4)'; $ws.Cells.Item(40, 1).Font.Bold = $true
    $ws.Cells.Item(40, 3).Value2 = 'written by scripts\Update-KPI.ps1 on every run'
    $ws.Range('B40').NumberFormat = '0%'
    $qr = $r + 2
    Title $ws "A$qr" 'False-positive review queue (Tier 1-2 alerts without a review result, or Pending)'
    Hdr $ws ($qr + 1) @('Issue ID', 'Material', 'Tier', 'Current exposure, USD', 'Alert generated', 'Owner group')
    F2 $ws "A$($qr + 2)" "=IFERROR(FILTER(CHOOSE({1,2,3,4,5,6},$(UV 'Q'),$A,$(UV 'AE'),$(UV 'X'),$(UV 'AG'),$(UV 'R')),($A<>`"`")*(($(UV 'AL')=`"`")+($(UV 'AL')=`"Pending`"))*$t12),`"queue empty`")"
    $ws.Range("D$($qr + 2):D$($qr + 300)").NumberFormat = $USDFMT; $ws.Range("E$($qr + 2):E$($qr + 300)").NumberFormat = 'yyyy-mm-dd'
    $ws.Columns.Item(1).ColumnWidth = 48; $ws.Columns.Item(2).ColumnWidth = 16; $ws.Columns.Item(3).ColumnWidth = 90

    # ---------- pivots on Details ----------
    $src = "Details!R1C1:R${N}C22"
    foreach ($pv in @(@('Usage Variance Summary', 'UVSummary', $false), @('Variance by Type', 'VarByType', $true))) {
        $ws = $W[$pv[0]]
        $title = if ($pv[2]) { 'Usage variance by type (source: Details; refreshed by Refresh-Workbook.ps1)' } else { 'Usage variance by material (source: Details; refreshed by Refresh-Workbook.ps1)' }
        $ws.Range('A1').Value2 = $title; $ws.Range('A1').Font.Bold = $true
        $pc = $wb.PivotCaches().Create(1, $src, 6)
        $pt = $pc.CreatePivotTable("'$($pv[0])'!R3C1", $pv[1], $true, 6)
        $pt.RowAxisLayout(1)
        $f1 = $pt.PivotFields('Material Code'); $f1.Orientation = 1; $f1.Position = 1
        $f2 = $pt.PivotFields('Material Description'); $f2.Orientation = 1; $f2.Position = 2
        foreach ($f in $f1, $f2) { try { $f.Subtotals = [object[]]@($false, $false, $false, $false, $false, $false, $false, $false, $false, $false, $false, $false) } catch { } }
        if ($pv[2]) { $f3 = $pt.PivotFields('Variance Type'); $f3.Orientation = 2 }
        $df = $pt.AddDataField($pt.PivotFields('Usage F/(U)'), 'Usage F/(U) ', -4157); $df.NumberFormat = $USDFMT
        try { [void]$f1.PivotFilters.Add2(16, [Type]::Missing, '0') } catch { }       # hide the empty rows (material code 0)
        $pt.RepeatAllLabels(2)
    }

    # ---------- placeholder sheets ----------
    $W['Equipment Load'].Range('A1').Value2 = 'Filled by scripts\Update-EquipmentLoad.ps1 (machine hours per cost center, hours per day, std vs actual, efficiency, hours vs rate effect).'
    $W['Equipment Charts'].Range('A1').Value2 = 'Filled by scripts\Update-EquipmentLoad.ps1 (charts).'
    $W['Unit Cost'].Range('A1').Value2 = 'Filled by scripts\Update-UnitCost.ps1 (actual vs target cost per kg by material and period).'
    $W['KPI'].Range('A1').Value2 = 'Filled by scripts\Update-KPI.ps1.'

    foreach ($sn in 'Details', 'Report Pivot', 'UV Comments', 'Run Log', 'BOM', 'Production') { $ws = $W[$sn]; $ws.Activate(); $xl.ActiveWindow.FreezePanes = $false; $xl.ActiveWindow.SplitRow = $(if ($sn -eq 'Report Pivot') { 6 } else { 1 }); $xl.ActiveWindow.SplitColumn = 0; $xl.ActiveWindow.FreezePanes = $true }
    foreach ($sn in 'Process Order Summarization', 'Process Order Sum with Order') { $ws = $W[$sn]; $ws.Activate(); $xl.ActiveWindow.SplitRow = 5; $xl.ActiveWindow.SplitColumn = 0; $xl.ActiveWindow.FreezePanes = $true }
    $W['Checks'].Activate()
    $xl.Calculation = -4105
    $xl.CalculateFull()
    try { $wb.RemovePersonalInformation = $true } catch { }
    try { $wb.BuiltinDocumentProperties.Item('Title').Value = 'Process order usage variance template' } catch { }
    if (Test-Path $OutFile) { Remove-Item -LiteralPath $OutFile -Force }
    $wb.SaveAs($OutFile, 51)
    Write-Host "Template saved: $OutFile ($($Sheets.Count) sheets, Details capacity $N rows)" -ForegroundColor Green
} finally { Close-Excel $xl $wb }
