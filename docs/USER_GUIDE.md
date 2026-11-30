# User guide

For: a cost accountant / controller who reviews material usage variances of SAP process orders every week and at
month-end. You need Windows, Excel and PowerShell (built into Windows) - nothing else.
Russian version: [USER_GUIDE.ru.md](USER_GUIDE.ru.md). Every formula: [METHODOLOGY.md](METHODOLOGY.md).

## 1. What the toolkit does
Every week (and at month-end) it:
1. takes the process order cost export (material x component x order) and checks it against the BOM and standard prices;
2. computes **Usage F/(U) = (actual - target) x standard price per kg** (+ = over-consumption) and splits it into four
   types: usage, not issued, substitution, order without plan;
3. keeps an issue register for variances of 5,000 USD and more: owner, when it was detected, when action was taken,
   how long it took (decision latency, AAR);
4. builds history by week, month and equipment, KPIs, unit cost per kg and equipment load.

Files you work with:
| File | What it is |
|---|---|
| `Variance Workbook.xlsx` | working workbook: paste exports, read results, record decisions |
| `Variance Data.xlsx` | history store (written only by the scripts, do not edit) |
| `history\Variance History.xlsx` | report by week / month / equipment |
| `config\settings.json` | your settings: plant, thresholds, equipment |

## 2. First run (15 minutes, synthetic data)
1. Download the repository (Code -> Download ZIP) and unzip it, e.g. to `C:\Variance`.
2. Open PowerShell in that folder (Shift + right-click the folder -> "Open PowerShell window here").
3. Check the machine:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\scripts\Test-Prerequisites.ps1
   ```
   All lines must be `OK`. Excel 2021 or Microsoft 365 is required.
4. Demo replay of three months (5 snapshots) - creates `Variance Workbook.xlsx` and `Variance Data.xlsx`:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\scripts\Run-Sample.ps1
   ```
5. Open `Variance Workbook.xlsx` and go through the sheets in the order of section 5.
6. (optional) full self-test, about 30 minutes: `scripts\Test-Template.ps1`.

## 3. Set up for your plant (once)
1. Edit `config\settings.json` (Notepad is fine):
   - `plant` - plant code; `fiscalYearStartMonth` - first month of the fiscal year (10 = October);
   - `thresholds` - `usd` (5000), `pct` (0.05), `minUsd` (1000), `bomPct` (0.01);
   - `equipment` - cost center code and name of each piece of equipment;
   - `machineHours` - activity type that carries machine hours (`singleActivity`), pattern of paired activity types
     (`pairPattern`), activity types to ignore (`exclude`);
   - `ownerByType`, `actionByType` - default owner and action per variance type.
2. `config\playbooks.json` - pre-agreed responses for critical (Tier 1) variances.
3. Create empty working files:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\scripts\New-DataStore.ps1
   Copy-Item ".\template\Variance Template.xlsx" ".\Variance Workbook.xlsx"
   ```

## 4. Weekly routine (10-20 minutes)
**Step 1. Paste the data** into `Variance Workbook.xlsx` (close the workbook afterwards):
| Sheet | What | How |
|---|---|---|
| `Process Order Summarization` | cost export by material (26 columns) | headers in row 5, data from row 6, last row `Grand Total`; B2 = period `YYYYPPP` (e.g. 2027003) |
| `Process Order Sum with Order` | the same export with the order number (36 columns) | same |
| `Production` | KG produced by order | headers in row 1; H = Order, I = KG Prod |
| `BOM` | bills of material | headers in row 1 |
| `Target CPU` | standard prices | headers in row 2; A = code, H = amount, I = lot size |

If the exports come as CSV files with the same headers, put them in a folder and run
`scripts\Import-Inputs.ps1 -InputDir <folder>` (file names as in `sample-data\2701\`).

**Step 2. Run the cycle:**
```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\Run-Weekly.ps1
```
Cost center report (optional): `-CctrReport ".\inputs\CCTR 2703.xlsx"`. Replay a past date: `-RunDate 2026-12-31`.
The cycle stops by itself when something is wrong (no period, unmapped columns, store does not tie to the export,
formula errors). The reason is in the last lines of the window and in `logs\weekly_*.log`.

**Step 3. Check the `Checks` sheet** (section 5). Everything must be 0 / OK / PASS; otherwise fix the data and rerun.

**Step 4. Work through `UV Comments`** - one row per material x period at or above the threshold:
- read the comment (B): driver component, orders, kg, USD, actual vs target, repeat in earlier periods;
- fill the **yellow columns** - they are yours, the scripts never write them:
| Column | What to enter |
|---|---|
| D Status | `Reviewed` - you looked at it (your comment is no longer overwritten) |
| R Owner group | who fixes it: Plant / Planning / Master data / Costing |
| S, T Decision on / Decision | date and content of the decision |
| U Due date | deadline |
| V Root cause | cause |
| AJ, AK Intervention on / Intervention | date and what was done (response time Tr) |
| AL, AM, AN Review result / Reviewer / Review date | Confirmed / False positive / Pending |
| AP Playbook invoked | Y if a pre-agreed playbook was used |
- save the workbook. The next run logs your changes as events and updates the metrics.

**Step 5. Send the to-do lists:** not issued lines to the plant, substitutions without Alt BOM to master data, orders
without plan to planning (ready-made lists on `Checks` from row 21).

## 5. Reading the results
| Sheet | Look at | Good when |
|---|---|---|
| `Checks` | N5:N7 (BOM vs SAP, component not in BOM, missing price), C11, C13 (errors), B14 (tie-out), D12 (capacity), C15 (load) | 0 / 0 / OK / PASS |
| `Checks` B4:B10 | totals by type and flag | amounts to analyse, not controls |
| `Details` | line by line: target, variance, type, flag | - |
| `UV Comments` | issue register and latencies | every issue has an owner and a decision |
| `Latency Dashboard` | AAR, latencies, false-positive review queue | AAR 55-75 % |
| `KPI` | master data, month-end run rate, issues week over week, AAR, capacity, unit cost, history | - |
| `Equipment Load`, `Equipment Charts` | hours per day, efficiency (std / actual), hours vs rate effect | efficiency near 100 % |
| `Unit Cost` | actual vs target cost per kg, trend | variance % near 0 |

AAR (Alert-to-Action Ratio) = share of alerts acted on within 5 business days: below 40 % alert fatigue (threshold too
low or alerts ignored), 55-75 % healthy, above 85 % the threshold is probably too high.

## 6. Month-end
- Run the cycle on the last day of the period as usual; if needed rerun in the first working days of the next month
  with the previous period's export (`-RunDate` = snapshot date) - a snapshot with the same date is replaced.
- `Not issued` must be 0: a missing goods issue is a posting error, not a real variance.
- Before closing: every issue at or above the threshold has an owner and a decision, or is closed.

## 7. Improving the model
```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\Get-ModelHealth.ps1
```
It shows signals (green / amber / red) and proposes `settings.json` changes, e.g. "raise the Tier 2 threshold from 5000
to 6200" when AAR is in the fatigue zone. It never changes anything itself. Change the setting, check it on a copy
(`Run-Sample.ps1 -WorkbookPath $env:TEMP\x.xlsx -DataPath $env:TEMP\x-data.xlsx`) and log it in
`docs\MODEL_CHANGELOG.md`.

## 8. AI agents (optional)
`AGENTS.md` instructs AI assistants (Claude Code, Codex, Gemini CLI). Ask `variance-analyst` "update the week and write
the analysis", or `model-reviewer` "check the model and propose improvements". Agents never touch your yellow columns
and ask before changing settings.

## 9. Troubleshooting
| Message | What to do |
|---|---|
| `Workbook is open in Excel` | close the workbook (and `Variance Data.xlsx`) and rerun |
| `B2 = '' - expected one fiscal period` | enter the period `YYYYPPP` in B2 of both export sheets |
| `Excel columns not mapped` | the export uses other column names - add them to `config\column-map.json` |
| `Details capacity exceeded` | `scripts\Extend-Capacity.ps1 -Rows 6000` |
| `Component lines without Target CPU` > 0 | add the component price to the `Target CPU` sheet |
| `DOES NOT TIE - restored` | the export is incomplete or changed during the load: check `Grand Total` and rerun |
| "running scripts is disabled" | run with `powershell -ExecutionPolicy Bypass -File ...` as in the examples |

Copies of the workbook and the store before every write are kept in `backup\` (last 10).
Weekly schedule: `scripts\Register-WeeklyTask.ps1` (Monday 07:00, while you are logged on).
