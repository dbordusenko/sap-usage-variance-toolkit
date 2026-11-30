# Methodology

All amounts in USD. Sign convention everywhere: **value = Actual − Target**, so **+ = unfavourable (U, over-consumption /
over-spend)** and **− = favourable (F)**. Thresholds live in `config\settings.json` (defaults shown) and are copied into
workbook names (`ThrUSD`, `ThrPct`, …) on every run.

## 1. Usage variance (sheets `Report Pivot` → `Details`)

One row per **Order × Component** (`Report Pivot`, built by `scripts\Refresh-Workbook.ps1` from the export sheet
`Process Order Sum with Order`, see §1.4).

| Column | Formula |
|---|---|
| Target CPU (M) | price per 1 KG from sheet `Target CPU` (column J = Amount / Lot size), key = component code; numeric codes are padded to 6 digits (`012345` and `12345` are the same key, ERP exports often drop leading zeros) |
| Usage Var Qty F/(U) (N) | Actual Quantity − Target Quantity |
| **Usage F/(U)** (O) | Usage Var Qty × Target CPU |
| Usage Var % (R) | Usage Var Qty / \|Target Quantity\| |

### 1.1 Target of an order without a plan
If an order has **no target on any component** ("released without plan"), the target of each component is rebuilt
from the BOM:

```
Target = Produced KG × BOM Quantity Per 1 (sheet BOM, column Y, key = Parent & Component)
Produced KG = sheet Production, KG Prod of the order (if > 0)
              otherwise |actual KG of the order's output line| (component = material),
              otherwise |actual KG of the pass-through intermediate| (BOM component with Quantity Per 1 = 1)
```
The output line itself (component = material) gets Target = Actual (it is not a variance).

### 1.2 Variance type (Details Q) — mutually exclusive, evaluated in this order
| Type | Rule | Meaning / owner |
|---|---|---|
| `No plan - target by BOM` | the order has no SAP target on any component | Planning: orders released without plan |
| `Not issued` | target ≠ 0, actual = 0 | Plant: goods issue missing — fix before period close (timing) |
| `Substitution / unplanned` | target = 0, actual ≠ 0 | Master data: alternative component without Alt BOM |
| `Usage` | everything else with Usage F/(U) ≠ 0 | Operations: real over/under consumption vs BOM |

### 1.3 Flags (Details S)
- `Over 5K`: \|Usage F/(U)\| ≥ `ThrUSD` (5,000)
- `Over 5%`: \|Usage Var %\| > `ThrPct` (5 %) **and** \|Usage F/(U)\| ≥ `ThrMinUSD` (1,000)

### 1.4 Report Pivot contract
Source rows: export sheet `Process Order Sum with Order`, row 6 up to `Grand Total`. Only lines with a component
material code are kept (activity lines feed equipment/conversion). Group by Product Family, Material, Material
Description, Order, Component, Component Description, Component LIFO Pool; SUM Actual Quantity, Actual Quantity KG,
Target Quantity, Actual Amount; Actual CPU per 100 KG = Actual Amount / Actual KG × 100. Sorted by family, material,
order, component. Header row 6, data from row 7, `Grand Total` right after the last row. `Details` row r = `Report
Pivot` row r + 5.

## 2. Checks (sheet `Checks`) — all must be 0 / OK before close
| Check | Rule |
|---|---|
| BOM vs SAP target | lines where \|BOM target / SAP target − 1\| > `ThrBomPct` (1 %) |
| Component not in BOM | SAP target component missing in the BOM of the parent |
| Missing Target CPU | component lines with quantity but no price (their Usage F/(U) would show 0 USD) |
| Component = plant code | wrong column mapping in the export |
| Not issued | count and USD — list goes to the plant |
| Formula errors | `#VALUE!`, `#N/A`, … on Details / Report Pivot / UV Comments = 0 |
| Tie-out | total Usage F/(U) − sum of the four types = 0 |
| Capacity | rows in Report Pivot ≤ formula capacity of Details (`scripts\Extend-Capacity.ps1`) |
| Data workbook = export | rows and SUM(Actual Amount USD) per table, ±0.05, checked on the saved data workbook (otherwise it is restored from the backup copy) |

## 3. History, weeks and equipment
SAP data is cumulative within a period, so every snapshot is **period-to-date**; the month = the last snapshot of the
period; weekly movement = snapshot − previous snapshot of the same period. The equipment of an order = cost center with
the largest actual activity amount on that order; the order's material variance is attributed to it.

### 3.1 Machine hours (capacity)
Rules (configurable in `settings.json → machineHours`), chosen per cost center × period:
- **Rule A** — one activity carries machine hours (`MACHHR`); other activities of the same order (labour, utilities)
  repeat the same hours and are **not** added.
- **Rule B** — paired activities (`xxxL` / `xxxU`) carry the same hours twice: only the `…U` member counts.
- Excluded activity (`IDLE`) is not idle time and is ignored. Cost center = digits only, last 6.

| Metric | Formula |
|---|---|
| Hours per day | actual machine hours / days covered (closed period: days in month; open period: full days **before** the snapshot date — the snapshot day itself is incomplete) |
| Load vs average | hours/day of the latest period ÷ average hours/day of the previous ≤ 12 periods − 1; under-load flag below `underLoadPct` (−25 %) |
| Std hours | SAP target quantity of the activity = standard hours for the output actually produced |
| Efficiency | std hours / actual hours (< 100 % = more hours than standard) |
| Hours effect USD | (actual − std hours) × std rate, std rate = target USD / std hours |
| Rate effect USD | conversion variance − hours effect (orders without standard: the whole variance) |

Hours per day is **not** % utilization (no capacity data; a cost center can hold several units). Conversion USD is
shown for the latest period only (in a real ERP closed periods settle to ~0).

## 4. Unit cost (sheet `Unit Cost`, table `VA_Hist_UnitCost`)
Per material × period, from the loaded `POSumm_Order_Detail` rows:

```
KG produced           = |actual KG of output lines| (component = material)
Actual cost per kg    = (material actual USD + conversion actual USD) / KG produced
Target cost per kg    = (material target USD + conversion target USD) / KG produced
Variance per kg       = actual − target;  Variance % = variance / target
Material              = component lines (component ≠ material);  Conversion = activity lines
```
Trend = the same per period; the sheet shows the latest periods side by side and a chart of the materials with the
largest \|variance per kg\|.

## 5. KPI (sheet `KPI`, table `VA_KPI_History`)
1. **Master data quality** (live from `Checks`): BOM vs SAP mismatches, components not in BOM, substitutions without
   Alt BOM, orders without plan; master-data share of \|variance\| = (\|Substitution\| + \|No plan\|) / Σ \|all types\|.
2. **Month-end run rate**: PTD / days covered × days in month for Usage, Substitution, No plan; `Not issued` is a
   posting-timing item and is **not** extrapolated. Same rule per equipment.
3. **Issues ≥ 5K week over week**: exposure now vs previous run, change, trend, age, owner, decision.
4. **Decision latency and AAR** (§6).
5. **KPI history**: one row per snapshot date (rerun on the same date replaces it).
6. **Capacity**: hours/day by equipment, efficiency, load vs 12-period average, under-load flags.
7. **Unit cost**: materials with the largest variance per kg.

## 6. Decision latency model

An **issue** is a row of `UV Comments` (material × period with \|Usage F/(U)\| at or above the Tier 2 threshold). An
**alert** is an immutable record in `VA_Alerts` created by the run on which the issue crosses the threshold (first
detection, and again on every reopen): one issue can have several alerts. AAR and DT are measured per alert. The model
follows Bordusenko (2026), see References.

| Stamp | Meaning |
|---|---|
| Source as of | snapshot date of the export (data availability) |
| **Td** = Alert generated | the run that created the alert; signal available to the owner |
| Routed to / on | owner group (playbook or variance-type default); Tier 3 is never routed |
| Reviewed on | acknowledgement |
| **Tr** = Intervention on | logged management intervention (what was done) |
| Decision on | decision record |

```
DT (decision latency)      = Tr − Td            calendar days and business days
Data lag                   = Td − Source as of  pipeline / reporting latency
Ack lag                    = Reviewed on − Td
Action lag                 = Intervention on − Reviewed on
Days into period at Td     = Td − period start  (proxy only, not the detection latency)
```
Open alerts are **censored**, never counted as 0: time to intervention and time to close use Kaplan-Meier
(`scripts\Sync-IssueLog.ps1`).

**Severity tiers** on \|Usage F/(U)\| of the material in the period; μ, σ = mean and standard deviation of the
material's \|monthly Usage F/(U)\| over prior periods (at least `tiers.minHistory` = 6):

| Tier | Threshold | Routing |
|---|---|---|
| 1 critical | ≥ μ + 3σ, or \|var %\| > 10 % with ≥ `ThrUSD` | owner + escalation; playbook may apply |
| 2 warning | μ + 2σ ≤ x < μ + 3σ | owner |
| 3 info | μ + 1.5σ ≤ x < μ + 2σ | not routed, stays in Checks |

Cold start (fewer than 6 periods of history): fixed bands Tier 1 ≥ 25,000, Tier 2 ≥ 5,000, Tier 3 = `Over 5%` lines,
marked `provisional`.

**Alert-to-Action Ratio (AAR)** = Tier 1–2 alerts with an intervention logged ≤ 5 business days after Td ÷ alerts in
the **mature cohort** (Td ≥ 5 business days before the run). Alerts younger than that are shown separately.

| AAR | Reading |
|---|---|
| < 40 % | alert fatigue / thresholds too sensitive or distrusted |
| 40–55 % | below target band |
| **55–75 %** | target band |
| 75–85 % | above band |
| > 85 % | thresholds probably too conservative (minor deviations missed) |

**Governance loop**
- *Frequency cap*: more than `tiers.capTier2Per30d` (10) Tier 2 alerts of one material in a rolling 30 days → the
  material's thresholds are widened (+0.5σ, or +25 % on cold start), logged in `VA_Threshold_Log`, flagged for manual
  review.
- *False-positive review* (weekly queue on `Latency Dashboard`): Review result Confirmed / False positive / Pending;
  false-positive rate = false positives ÷ reviewed alerts (pending excluded).
- *Pre-authorized playbooks* (`config\playbooks.json`, Tier 1 only, bounded by `maxUSD`): owner and pre-approved actions
  per variance type; `Playbook invoked` is logged and response time is reported for playbook vs non-playbook alerts.
- *Not implemented* (no forecast baseline in this template): forecast drift / MAPE monitor, ML forecasting, Monte Carlo.

Lifecycle fields in `UV Comments` are owned either by the script or by the user (`README` → Field ownership); the
script never writes decisions, interventions, review results, due dates or root causes.

## References
Bordusenko, D. (2026). *Decision Latency and the Predictive Operational Financial Control Framework in
Capital-Intensive Industries*. Manuscript under review, Journal of Emerging Technologies in Accounting.
