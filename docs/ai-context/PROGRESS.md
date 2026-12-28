# Progress And Validation

## Local follow-up after 77dd646

- DLDV-ARS-02/03/04, EKYC-008, DSSTI-003 and related controls: see
  report_web/{auth,email,limits,uploads,common,jobs}.py, app.py, report
  routes, weekly/api.py, static and templates. Added shared upload checks,
  email header checks and audit logging, server reservations and Excel
  automation safeguards. These are mitigations, not VA closure.
- Local suite: 555 tests, 2 skipped, 0 failures including tests/test_upload_controls.py.
  Read-only preflight accepted 20 files across W51, IDE Nov 20 and Pipeline Nov 2.
  Chrome verified authenticated reservations and submission IDs on six forms
  with intercepted job uploads. No Excel end-to-end, SMTP or production test.

## API access remediation (dev, not deployed)

- Security patch `77dd646` pushed to dev. Isolated patch suite: 547 tests,
  2 skipped, no failures. Indonesian [DevOps runbook](../devops-secm-id.md)
  added locally. Parsed all seven PowerShell blocks and tested synthetic
  account creation, addition, rotation, removal and API digest-map parsing.
  No production credentials, service changes, SMTP or rollout.

- Follow-up: report_web/limits.py and auth.py enforce separate rolling budgets,
  log limit events and email preparation attempts. Daily, Pipeline, Weekly
  and email HTTP errors no longer forward raw exceptions; keep curated upload
  validation. Synchronous output_file is now a basename. Email responses use
  public_images, not image_dir/image_path. No generator changes.
- Latest suite: 549 tests including 2 skips, no failures. Ruff and Compose
  config passed. Docker engine unavailable for build. Prior loopback test
  predates these follow-up changes. Recheck after service restart.

- DLDV-ARS-01, DPATH-003, EXP-PATH4-001: app.py and report_web/auth.py
  gate HTTP before parsing. report_web/report_1.py retires the path handler;
  report_web/email.py and local_send_report_email.py restrict preparation
  and scope credentials. Updated Windows, Compose, docs and route tests.
- 544 unittest cases, 2 skipped, no failures. Ruff checks, Compose config,
  PowerShell syntax and local Uvicorn checks passed (anonymous challenge,
  signed-in report pages and static JS, retired endpoint, local health).
  No real Excel, SMTP, IIS or deployed VA retest. Windows execution policy
  prevented running the deployment verification script. See TODO.

## 2026-12-18: Weekly Mobile Missing-Week Fix

- Changed `weekly/presentation.py` and `tests/test_weekly_presentation.py`:
  use the selected report week's chart window; distinguish empty service
  weeks from missing pivot values backed by completed rows or lead times.
  No changes to workbook calculations, Catalyst, Master, or M2M.
- Local W50 replay used the W49 Mobile/Master inputs and PPT, the Dec 17
  BQ export, 359 submitted Catalyst decisions and the available W46 holiday
  workbook. Finalized data had 170 Mobile completions and no Bulk completions
  in W50. On the same native Excel Mobile workbook, the baseline reproduced
  the reported error and the fix generated the PPT. Chart caches and embedded
  data showed W47-W50, zero Bulk quantity/revenue and blank Bulk lead times
  at W50. W38 chart inputs and averages matched the baseline.
- Ruff passed, 534 tests passed and 2 opt-in tests were skipped. Local
  replay is not an exact server-run or manual-output parity claim. The fix,
  tests and Weekly guide were pushed to `dev` in `09d1f89`. No deployment;
  the layout extraction is a separate change.

## 2026-12-17: Weekly Workbook Layout Extraction

- Moved pivot tail visibility, column sizing and row height helpers from
  `weekly/workbook.py` to `weekly/workbook_layout.py`. Kept the writer,
  CLI, pivot refresh order, formula styling and business rules unchanged.
  Updated `tests/test_weekly_workbook.py` imports and mocks and the repo map.
- Ruff lint and formatting checks passed; 28 focused layout/workbook tests
  passed. The full local suite passed 531 tests (2 opt-in reference tests
  skipped) with a separate temporary directory to avoid contention with the
  active native Excel run's process lock. With the W50 fix included, the
  pre-push rerun passed 534 tests (2 opt-in tests skipped).
- Windows Excel replay: W38 Mobile final CSV and W37 Mobile template, same
  report date and week before/after. Worksheets (values, formulas, totals,
  widths and hidden rows), styles, table, pivot definitions/filters, and
  pivot cache records were identical. The cache refresh timestamp, save
  metadata, calculation-chain order/flags and a binary printer settings part
  differed. The formula cell references in the calculation chain matched.
  No byte-for-byte or print-output parity is claimed; Master/M2M were not replayed.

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
