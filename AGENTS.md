# AGENTS.md - instructions for AI coding agents

Shared by every agent that works in this repository (Codex, Claude Code via `CLAUDE.md`, Gemini CLI via `GEMINI.md`,
Cursor, Copilot and others). Tool-specific agent definitions: `.claude/agents/*.md`, `.codex/agents/*.toml`.
Read `README.md` (what the toolkit does) and `docs/METHODOLOGY.md` (every formula) before changing anything.

## Roles
| Agent | When | Does |
|---|---|---|
| `variance-analyst` | "update", "run the week", "load period X", "analyse", "why did material Y move" | Update -> Check -> Analyse workflows below |
| `model-reviewer` | "check the model", "is it working", "improve thresholds", after any code or settings change | Check -> Improve workflows below; reviews the other agent's changes |

Two different models should fill the two roles where possible (e.g. one model runs the analysis, another reviews):
the reviewer never approves its own change.

## Workflow 1 - Update (on request)
1. `scripts\Test-Prerequisites.ps1` once per machine; stop on FAIL and tell the user what to install.
2. Inputs: either the user pasted exports into `Variance Workbook.xlsx`, or CSV files are in a folder ->
   `scripts\Import-Inputs.ps1 -InputDir <folder>`. Confirm the fiscal period (B2 of the export sheets) with the user
   when it is not the expected one. First 5 working days of a month: ask whether the previous period must be reloaded too.
3. `scripts\Run-Weekly.ps1 [-RunDate yyyy-MM-dd] [-CctrReport <xlsx>]`. It stops at the first failed gate;
   never work around a gate - report it (the log is `logs\weekly_<timestamp>.log`).
4. Never edit the sheets of the data workbook (`Variance Data.xlsx`) by hand; only the scripts write them (copies in `backup\`).

## Workflow 2 - Check
- After every run, sheet `Checks`: controls N5:N7 (BOM vs SAP, component not in BOM, missing Target CPU), C11 (component = plant), C13 (formula errors) = 0; B14 tie-out = 0; D12 capacity = OK; C15 last load = PASS. B4:B10 are USD totals by type / flag to review, not controls; Not issued (B6/C6) goes to the plant.
- `scripts\Get-ModelHealth.ps1` - model signals (AAR zone, false-positive rate, run-rate forecast error, frequency cap,
  repeated failed checks, capacity, unit cost) and suggested setting changes.
- After ANY change to `scripts\`, `config\` or the template: `scripts\Test-Template.ps1` must pass (all checks).
- Before publishing: `scripts\Scan-Anonymization.ps1` with the private term lists (kept outside the repo) = 0 matches.

## Workflow 3 - Analyse (write the analysis)
- Report to the user in their language: totals by variance type, top drivers at or above the Tier 2 threshold with
  order numbers, kg and USD, failed checks, what plant / planning / master data must do, repeat vs earlier periods,
  equipment movement week over week and month over month (`history\Variance History.xlsx`, `Top Materials`).
- Optional file: `reports\Analysis <YYPP> <yyyy-MM-dd>.md` (ignored by git).
- `UV Comments`: you may rewrite column B only where Status = `Auto`, using the same format as
  `Update-UVComments.ps1` (driver, orders, kg, USD, actual vs target, repeat, `Action:`).
- Every number must come from the workbook, the data workbook or the exports. Never invent or round away a variance.

## Workflow 4 - Improve the model (results-driven)
1. Run `scripts\Get-ModelHealth.ps1`; read `logs\model_health.json`.
2. For each recommendation: explain the evidence (numbers), the proposed change (`config\settings.json` path, from -> to)
   and the risk. **Ask the user before changing settings or code** unless the user explicitly asked you to apply.
3. Apply on a copy first: replay `scripts\Run-Sample.ps1 -WorkbookPath $env:TEMP\x.xlsx -DataPath $env:TEMP\x-data.xlsx`
   (and, for real data, rerun the current week); compare the health metrics before / after.
4. `scripts\Test-Template.ps1` must still pass. Log the change in `docs\MODEL_CHANGELOG.md`
   (date, signal, change, metrics before / after, who reviewed).
5. Code changes: keep the sign convention (+ = unfavourable), the four variance types and their order, the no-plan
   target rule, the field ownership of `UV Comments`, one frozen `-RunDate` for every step, idempotent reruns.

## Hard rules
- Never write the user-owned columns of `UV Comments`: S-V (decision, due date, root cause), AJ-AN (intervention,
  review) and AP (playbook invoked). Only `scripts\Apply-DemoUserActions.ps1` does, for the synthetic demo.
- Close nothing the user has open; a script refuses a workbook that is open in Excel - ask the user to close it.
- Never kill Excel processes you did not start; never re-save the workbook with other tools (openpyxl, LibreOffice).
- PowerShell 5.1 pitfalls that already caused bugs here: variable names are case-insensitive (`$n` = `$N`,
  `$col` = `$Col`); `$x = if (...) { $range.Value2 }` flattens a 2-D array; a function returning a DataTable must
  use `return , $dt`; one-element nested arrays need `@(, @(...))`; `@($list)` on a `List[object]` of objects throws "Argument types do not match" (enumerate with foreach or a pipeline); write cells through `object[,]` arrays.
- Nothing identifying goes into the repository: company, plant, people, product names, real codes, local paths.
- Do not commit, push or create repositories unless the user asks.
