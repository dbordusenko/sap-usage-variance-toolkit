# Review log

Independent reviews of the plan and the code by a second AI agent (Codex CLI, read-only sandbox). Each finding is
listed with the decision taken.

## Review 1 - plan (before implementation)
| # | Finding | Decision |
|---|---|---|
| 1 | Keep variance taxonomy, sign and no-plan rule exactly; test every planted case | Taken: `sample-data\expected.json` + `Test-Template.ps1` |
| 2 | Do not weaken validation gates; new checks are additions | Taken |
| 3 | Define an exact Report Pivot contract | Taken: METHODOLOGY 1.4 |
| 4 | Td = alert available to the owner; immutable timestamps; "days into period" only a proxy | Taken: METHODOLOGY 6 |
| 5 | AAR on alerts and logged interventions, mature cohort | Taken |
| 6 | Tiers as in the model incl. cold start; rolling 30-day frequency cap with logged widening | Taken |
| 7 | Routing, weekly false-positive review, Tier-1 playbooks with invocation log; drift / MAPE out of scope | Taken |
| 8 | Keep both machine-hour rules, parameterized and tested | Taken: `settings.json -> machineHours`, DRYER-2 uses rule B |
| 9 | One frozen run date for all scripts; upsert keys; replay twice and compare | Taken: `Run-Weekly -RunDate`, `Test-Template.ps1` |
| 10a | Preflight checks and a wider anonymization scan | Taken: `Test-Prerequisites.ps1`, `Scan-Anonymization.ps1` |
| 10b | Drop Unit Cost / capacity KPI | Rejected: both are required features |
| + | Field ownership matrix for `UV Comments` | Taken: README, `Update-UVComments.ps1` |

## Review 2 - scripts
| # | Finding | Decision |
|---|---|---|
| 1 | `Update-UnitCost.ps1` has no run date (replay would pick later snapshots) | Fixed: `-RunDate`, snapshots `<= RunDate` |
| 2 | `Run-Weekly.ps1` does not pass the run date to Unit Cost | Fixed |
| 3 | Latency Dashboard AAR is per issue (current alert), not per alert | Partly: dashboard block labelled "current alert only"; alert-level AAR is on sheet KPI (from `VA_Alerts`) |
| 4 | METHODOLOGY called each issue an alert | Fixed: issue vs alert defined |
| 5 | Report Pivot key omitted the descriptions | Fixed |
| 6 | Pass-through intermediate fallback for orders without plan | Rejected: this fallback is part of the original target formula (after Production KG and the output line) |
| 7 | Capacity gate allowed N lines for N-1 Details rows | Fixed |
| 8 | Run logs contain local paths | Not committed (`logs/` in `.gitignore`); run outputs are removed from the folder before publishing and the scan covers them |

## Review 3 - independent acceptance test of the results (Codex recomputed from the CSV inputs)
Confirmed: Usage F/(U) total and the four types for the last snapshot to the cent (30,633.38 = 26,516.71 - 25,696.60 +
27,813.69 + 1,999.58); rows and Actual Amount per period (264 / 274 / 266 order rows, 62 material rows); AAR 2 of 6 =
33.3 %; FG-003 and FG-005 lifecycle; FG-006 conversion cost per kg +10.97 %; machine hours per cost center incl. rule B
for the paired activities and the excluded activity. Access could not be queried directly from its sandbox.
| # | Finding | Decision |
|---|---|---|
| 1 | AAR printed by Sync-IssueLog / shown on the dashboard (40 %) differed from KPI (33 %): only current alerts counted | Fixed: Sync-IssueLog uses all alerts (stored + this run); dashboard row 40 shows the alert-level AAR written by Update-KPI; test asserts dashboard = KPI |
| 2 | AGENTS.md called Checks rows 5-15 controls although B4:B10 are USD totals | Fixed: control cells named explicitly |
| 3 | The two reviewer agents named opposite tools for the cross-model check | Fixed: "a different available model", both tools as examples |
