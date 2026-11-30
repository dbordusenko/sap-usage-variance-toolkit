# Test results

`scripts\Test-Template.ps1` on 2026-11-29 20:55: **33 passed, 0 failed** (73.7 min; two full replays of the 5 synthetic snapshots + a rerun of the last date).

| Check | Result | Detail |
|---|---|---|
| Snapshot 2701: Usage F/(U) by type = expected | PASS | total 22562.71 |
| Snapshot 2702: Usage F/(U) by type = expected | PASS | total 26819.29 |
| Snapshot 2703-w1: Usage F/(U) by type = expected | PASS | total -43073.66 |
| Snapshot 2703-w2: Usage F/(U) by type = expected | PASS | total 14584.78 |
| Snapshot 2703: Usage F/(U) by type = expected | PASS | total 30633.38 |
| Data workbook period 2701 rows and Actual Amount = export | PASS | order rows 264/264, material rows 62/62, USD 29,454.12/29,454.12 |
| Data workbook period 2702 rows and Actual Amount = export | PASS | order rows 274/274, material rows 62/62, USD 34,352.21/34,352.21 |
| Data workbook period 2703 rows and Actual Amount = export | PASS | order rows 266/266, material rows 62/62, USD 30,404.88/30,404.88 |
| Issues created for every material >= threshold | PASS | 6 issues: UV-2027001-FG-001, UV-2027002-FG-001, UV-2027002-FG-004, UV-2027003-FG-001, UV-2027003-FG-003, UV-2027003-FG-005 |
| FG-003: Tier 1 alert with playbook, intervention in 2 business days, closed 2026-12-15 | PASS | tier 1, playbook PB-NI, resolved 2026-12-15 |
| FG-005: closed 2026-12-15 and reopened 2026-12-31 (2 alerts) | PASS | reopened 2026-12-31 |
| Lifecycle events logged | PASS | acknowledged, alert_generated, decided, decision_text, detected, due_set, intervention, owner_changed, playbook_invoked, reopened, resolved, review, root_cause, routed, seen, status, tier_changed |
| KPI history: AAR computed for the last snapshot | PASS | AAR 0.333333333333333, mature alerts 6 |
| KPI history: 5 snapshots | PASS |  |
| Unit cost: FG-006 conversion per kg up > 8 % in 2703 vs 2702 | PASS | 11.0% |
| Machine hours: DRYER-2 uses rule B, others rule A | PASS | DRYER-2 B, REACTOR-A A |
| Checks: totals, line counts and flags = expected (last snapshot) | PASS | B4:B10, C5:C10 |
| Checks: BOM vs SAP, not in BOM, missing Target CPU, component = plant = 0 | PASS | N5 0, N6 0, N7 0, C11 0 |
| Checks: tie-out total = sum of types | PASS | 0.00 |
| Checks: last load PASS (Run Log) | PASS | PASS |
| Workbook: no #VALUE!, #N/A or other error cells on any sheet | PASS | 0 |
| KPI sheet filled (7 sections) | PASS | 78 rows |
| KPI capacity: DRYER-2 flagged UNDER-LOAD | PASS | flag 'UNDER-LOAD' |
| KPI capacity: REACTOR-B efficiency < 90 % | PASS | 86% |
| Unit Cost sheet filled with chart | PASS | 46 rows, 1 chart(s) |
| Equipment Charts built | PASS | 13 charts |
| Equipment Load filled | PASS | 39 rows |
| UV Comments: data-only comment with Action | PASS | Monomer A (RM-101) over-used on 6 order(s) 1000001, 1000002, 1000003, 1000004, 1000005, ...: +5,543 kg = +17.2K, actual 77,279 vs target 71,736 kg (+7.7%); not  |
| Latency Dashboard: AAR (current alerts) and zone | PASS | AAR 40% - below target band |
| Latency Dashboard: alert-level AAR = KPI history AAR | PASS | dashboard 33%, KPI 33.3%; 2 of 6 mature Tier 1-2 alerts acted on within 5 business days; zone: alert fatigue (< 40%) |
| Run Log: one row per run (5) | PASS |  |
| Idempotency: two replays give identical tables | PASS | 11 tables |
| Rerun on the same date: no new events or rows | PASS | unchanged |

Independent recomputation of the same results from the CSV inputs by a second AI model: see `docs\REVIEW_LOG.md`, review 3.
