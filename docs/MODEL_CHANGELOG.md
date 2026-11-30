# Model changelog

Every change of thresholds, tiers, AAR band, capacity rules or formulas, with the evidence (from
`scripts\Get-ModelHealth.ps1` / `logs\model_health.json`) and the result after the change.

| Date | Signal (evidence) | Change (setting / script, from -> to) | Metrics before -> after | Test-Template | Proposed by / reviewed by |
|---|---|---|---|---|---|
| 2026-11-29 | initial version | settings.json defaults (USD 5,000 / 5 %, cold-start tiers 25K / 5K, AAR band 55-75 %) | - | see logs\test_result.json | template build |
