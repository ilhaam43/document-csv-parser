# Current Handoff

**Checkpoint: 2026-12-16.** Baseline `dev` at `ed12e69`. This session is
for context recovery and documentation only. No app changes or deployment
authorized. There is no active BigQuery implementation or incident response.

## Resume Here

1. Read [AGENTS.md](../../AGENTS.md), this handoff, and [PROJECT_CONTEXT](PROJECT_CONTEXT.md).
2. Check `git status --short --branch`, `git log -1 --oneline`,
   `git diff`, and `git diff --cached`. Confirm the path and whether
   any changes are yours before editing.
3. Read [TODO](TODO.md), [DECISIONS](DECISIONS.md), and the relevant guide
   from the [repo map](../project-structure.md). Treat archived evidence
   as historical. If resuming a task, verify its last completed check
   and continue from the first unfinished step, not from the start.

## Latest State

| Area | State | Next Safe Step |
| --- | --- | --- |
| Context management | Documentation baseline; see [PROGRESS](PROGRESS.md) for changes and checks. | Review the doc diff before any requested commit or push. |
| Daily BigQuery | Not implemented. `delivery_report` is a candidate for DataOrderSD. Seeing its schema does not prove read/query permission or parity. Status-history source and approved reference storage are unresolved. | Confirm project/identity permissions, official source mapping and cutoff, and where approved reference workbooks are stored. |
| Download incident | User reported recovery after timeout. Root cause unverified; no fix or retention change made. | If it recurs, correlate app status with proxy and browser evidence before asking for repeated generation. |
| IDE / Weekly | Current flows remain separate from Daily automation. No authorized feature work here. | For any new report issue, validate the exact input/reference pair and deployed revision. |

## Recovery Boundaries

The MSCO-FE example supplies the persistence pattern, not SECM rules. No
complete recovery of older messages or attachments is claimed. The source
owner's unpublished edits, actual production revision and configuration,
and BigQuery data equivalence are not established by this checkpoint.

On interruption, model/chat change, or usage limit, another agent can use
the checkout, these docs and the latest diff. Keep checkpoints in the shared
workspace during work. Uncommitted notes do not follow a fresh clone, and
machine-local samples are not portable. Transfer only approved context via
normal version control or approved storage; never commit customer files.
