# Examples (synthetic data)

Outputs of `scripts\Run-Sample.ps1` - the five synthetic snapshots of FY2027 P001-P003 (plant 1000, all data invented
by `scripts\New-SampleData.ps1`). Open them to see what the toolkit produces before connecting your own data.

| File | What to look at |
|---|---|
| `Variance Workbook - sample.xlsx` | the working workbook after the last snapshot (2026-12-31): `Checks`, `Details`, `UV Comments` (issue register incl. the scripted demo decisions), `Latency Dashboard`, `KPI`, `Unit Cost`, `Equipment Load`, `Equipment Charts` |
| `Variance Data - sample.xlsx` | the data workbook: history by snapshot (`VA_Hist_*`), issue state and event log (`VA_Issue_*`), alerts, KPI history |
| `Variance History - sample.xlsx` | the history report: by month, by week (movement between snapshots), by type, top materials, equipment load, trend |

Planted cases you can find in them: FG-001 over-consumption of RM-101 in every period; FG-003 RM-107 not issued at the
2026-12-08 snapshot (Tier 1, playbook, closed 2026-12-15); FG-005 closed and reopened in P003; INT-011 substitution of
RM-110 by RM-115; FG-004 orders without plan; DRYER-2 under-loaded in P003; REACTOR-B at 115 % of standard hours;
FG-006 conversion cost per kg up about 11 % in P003.

These files are examples only - the scripts never read them. To produce your own, see the
[user guide](../docs/USER_GUIDE.md).
