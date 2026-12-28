# Current Handoff

**Security follow-up for dev:** shared web preflight, Excel settings and
browser reservations passed local checks (see PROGRESS). Preserve independent
W51 edits in shared files. Review release contents before packaging; no live
probes, server changes or VA closure. Follow P0 items in TODO.

**DevOps handoff:** Security patch `77dd646` pushed to dev. Indonesian
[operator runbook](../devops-secm-id.md) prepared; production deployment and
security retest still pending.

**Security checkpoint:** See [PROGRESS](PROGRESS.md) for test limits.
Drain active jobs before restarting the service.
Before restarting, provision accounts and verify the [HTTPS proxy and
email settings](../windows-server-public-deployment.md#report-access).
Scope: security patch for dev only. Pending Weekly work is separate.
Production rollout and security retest remain pending.

**Checkpoint: 2026-12-18.** The Weekly Mobile PPT missing-week fix passed
local W50 replay and W38 chart parity and was pushed to `dev` in `09d1f89`.
The layout extraction is tracked separately from the W50 fix. See
[PROGRESS](PROGRESS.md) for validation scope. No server deployment was made.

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
| Context management | Documentation baseline published at `19efb39`; GitHub Actions passed. | Use [PROGRESS](PROGRESS.md) for the latest refactor evidence. |
| Daily BigQuery | Not implemented. `delivery_report` is a candidate for DataOrderSD. Seeing its schema does not prove read/query permission or parity. Status-history source and approved reference storage are unresolved. | Confirm project/identity permissions, official source mapping and cutoff, and where approved reference workbooks are stored. |
| Download incident | User reported recovery after timeout. Root cause unverified; no fix or retention change made. | If it recurs, correlate app status with proxy and browser evidence before asking for repeated generation. |
| IDE / Weekly | Both remain separate from Daily automation. The W50 PPT fix is on `dev`; see [PROGRESS](PROGRESS.md) for evidence. | Deploy only after authorization. Retry with the already reviewed Catalyst file; no recapture is needed. |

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
