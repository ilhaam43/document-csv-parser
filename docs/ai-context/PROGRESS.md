# Progress And Validation

## 2026-12-16: Context Baseline

- Baseline inspected: local `dev` at `ed12e69`, matching the local
  `origin/dev` tracking ref; clean index and worktree before documentation
  changes. This does not establish the production revision.
- Cross-checked Git, report guides, Pipeline routes/input validator, IDE List
  writer, Weekly lifecycle, retention code, and the CI definition. Local W38
  validation artifacts exist; their presence does not establish fresh parity.
- Recovery uses the current SECM conversation and available local SECM
  summaries. The local session index and readable archive metadata confirm
  the named chat belongs to MSCO-FE; its recovery summary was used for the
  documentation pattern only. No exhaustive historical review or original
  attachment recovery was performed.
- Added these five context documents and updated `AGENTS.md` and `README.md`.
  The change is documentation-only.
- Local Windows verification: Ruff lint and scoped format check passed;
  `unittest discover -s tests` ran 533 tests (531 passed, 2 opt-in
  Weekly reference tests skipped). Native Excel parity and deployment
  were not re-run for this documentation change.

## Recovered Milestones

| Evidence | What it establishes |
| --- | --- |
| `39dffe6`, `b771a01`, `0266907` | Extracted Pipeline routes/orchestration, shared validation/packaging, and centralized Daily/Pipeline status. |
| `4297326` | IDE List pivot-refresh fix across month boundaries. The older Nov 20 reference checked layout/values; no manual Dec 1 result was available for exact parity. |
| `9e98d08`, `aaa8a7a` | Added temporary job cleanup; fixed the Weekly API tests' Windows short-path comparison. Prior GitHub Actions run #7 passed Python and Docker. |
| `46342f4`, `ed12e69` | Split Weekly operator, technical, and validation docs; removed two old Ongoing input samples from Git without changing CLI defaults. Prior run #8 passed Python and Docker. |
| [Weekly Validation History](../weekly-validation-history.md) | Historical W38 onward comparisons, Catalyst fixtures, M2M coverage, late FAB, filter differences and other approved or unresolved exceptions. Not a claim of exact parity for all reports. |

## Operational Findings

- **IDE, Dec 2/4/7:** a pre-1900 SO Completion Date in the source List can
  fail Windows month formatting. Correction must come from the source owner;
  don't guess dates or delete an order. The Dec 7 corrected file passed row
  building and the user reported web generation succeeded. The underlying
  parser behavior was not changed as part of that incident. The IDE guide's
  general unusual-year preservation statement does not guarantee that a
  pre-1900 completion field can pass this formatter.
- **Local Pipeline, Dec 7/8:** a browser timer can show a stage even when the
  job endpoint returns 404. The Dec 7 missing job's initial POST was not
  captured, so why it did not register is unknown. A separate Dec 8 run was
  observed still running with Daily and Ongoing produced and iPhone in work;
  its final completion was not observed in that check. Verify API and worker
  state before restarting or rerunning.
- **Deployed Pipeline download, Dec 16:** generation was successful; the
  application's status marked the ZIP response sent while the browser
  reported a timeout. The user later reported the download worked. Proxy
  buffering or a client/network interruption is plausible, not proven.
  Production IIS/ARR logs were not available for root-cause verification.

For follow-up, add dated milestones and outcomes here; keep a single current
checkpoint in [HANDOFF](HANDOFF.md). Run results are tied to their revision,
inputs and environment, not to all future reports.
