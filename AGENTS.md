# Repository Instructions

## Session Continuity

- Start each session here and at [HANDOFF](docs/ai-context/HANDOFF.md). Read
  [PROJECT_CONTEXT](docs/ai-context/PROJECT_CONTEXT.md) and the relevant
  [DECISIONS](docs/ai-context/DECISIONS.md),
  [PROGRESS](docs/ai-context/PROGRESS.md), and [TODO](docs/ai-context/TODO.md)
  entries before taking action.
- Check the actual checkout, branch, Git status and diff, relevant code, and
  available evidence before resuming. Investigate disagreements between docs
  and implementation; do not silently choose a version or revert user edits.
- Record durable user instructions in the owning document and significant
  technical decisions in DECISIONS, including rationale, alternatives and
  consequences. Keep detailed report rules in the existing report guides.
- Checkpoint before major changes and after each significant milestone. Update
  PROGRESS and TODO as work advances, and refresh HANDOFF whenever the status
  changes materially. Do not wait until the end of the session.
- In each checkpoint, record changed files, checks and their outcomes, work
  remaining, blockers, and the next safe step. Mark verified facts,
  historical observations, assumptions and open questions separately. Keep
  notes concise and link to source evidence instead of duplicating it.
- After interruption or a change of agent, resume from the recorded checkpoint
  only after reconciling it with the worktree. A handoff is context, not
  authorization to start a deferred task, commit, push, or deploy.
- Never record credentials, tokens, passwords, or sensitive customer data.
  Commit or push only with the applicable repository authorization.

## Engineering Guardrails

- Read [the repository map](docs/project-structure.md) and the affected report
  guide before editing. Keep report business rules in the report guide.
- Keep URL paths, upload field names, CLI commands, output names, and runtime
  directories compatible. Do not change pivot defaults, calculations, or
  workbook presentation as part of a structural refactor.
- Windows Excel automation must continue to use the shared process lock and
  existing stage runner. Do not add a parallel COM path.
- Report 4's web form is for IDE List exports. Preserve the legacy Dashboard
  and Collabs path in the API and CLI unless explicitly asked to retire it.
- Run the checks in the repository map. For changes affecting workbook output,
  run the relevant generators on Windows with the same inputs before and
  after. Compare values, formulas, pivot sources/filters/totals, and formatting.
  Distinguish approved manual differences from regressions; do not hardcode
  values to match one sample.
- Keep credentials, source reports, and generated artifacts out of Git. Use
  synthetic fixtures for new automated tests. Do not send emails during tests.
- Keep behavior fixes and structural changes separate so each can be reviewed
  and reverted independently.
