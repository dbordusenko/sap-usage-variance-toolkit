# CLAUDE.md

All instructions for agents are in AGENTS.md (shared with other AI tools):

@AGENTS.md

Claude Code specifics: subagents are in `.claude/agents/` (`variance-analyst`, `model-reviewer`). For a second
opinion from another model, the reviewer may run the Codex CLI read-only, e.g.
`codex exec -s read-only "Review scripts/Update-KPI.ps1 against docs/METHODOLOGY.md"`, if it is installed.
