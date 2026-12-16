# Project Context

## Scope

SECM generates Excel and PowerPoint reports from operational exports and
previously published workbooks. This is not the MSCO-FE Power Automate project.
Start at [HANDOFF](HANDOFF.md) for the current checkout and [the repository
map](../project-structure.md) for module ownership and test commands.

| Flow | Input, processing, and output | Source of truth |
| --- | --- | --- |
| Daily Pipeline, Reports 1-3 | DataOrder and Log Update CSVs plus three previous workbooks. Daily builds the current tracking workbook; Ongoing and iPhone use that workbook, their own references, and the log where applicable. One ZIP contains the three reports. | [Daily guide](../daily-reports.md) and `report_web/pipeline.py` |
| IDE, Report 4 | Separate flow. The web form accepts IDE List and prior IDE workbook. List uses source Revenue and does not use Collabs. Preserve the legacy Dashboard/Collabs API and CLI. | [IDE List rules](../ide-list-format.md) and [legacy IDE rules](../ide-dashboard-legacy.md) |
| Weekly | Upload BQ snapshot, published prior references/templates, and holidays. Prepare Master, resolve remaining statuses through Catalyst, then finalize Master and selected Mobile/M2M Excel and PPT outputs. The user queries Catalyst; the app does not. Power BI content is carried over, not refreshed. | [Operator guide](../weekly-operator-guide.md), [technical rules](../weekly-report-development.md), [validation history](../weekly-validation-history.md) |

## Architecture And Constraints

- FastAPI in `app.py` serves browser forms and job/download APIs. Daily
  and Pipeline status is held in memory in `report_web/jobs.py`; Weekly has
  on-disk state in `weekly/api.py`. This does not imply restart recovery
  for a generation already in progress.
- Native Excel stages use Windows and Microsoft Excel through the existing
  shared lock and isolated stage runner. A Daily Pipeline holds the shared
  Excel lock for its background run; Report 4 can be submitted while it
  runs but waits for the lock. Docker's documented portable path is not a
  substitute for native pivot validation.
- Web job directories are temporary. The current retention contract and
  defaults (including Weekly's 72-hour Catalyst review window) are in the
  [deployment guide](../windows-server-public-deployment.md#temporary-web-job-retention).
  CLI outputs have separate paths and are not managed by that web cleanup.
- Preserve the report contracts and keep changes scoped. Reconcile source
  snapshots, approved manual adjustments, workbook data, pivot filters/totals,
  layout and PPT values separately. Document approved differences; do not
  hardcode values to force sample parity.

## Proposed Daily Automation

The intended future scope is Daily Reports 1-3 with no recurring manual
BEDUL exports or reference uploads. The proposed backend reads source data
directly from BigQuery and adapts it to existing generator inputs. It also
resolves the last approved set of Daily, Ongoing, and iPhone references before
the report date. This is not implemented. Weekly and IDE are out of scope.
See [DECISIONS](DECISIONS.md) for architecture and [TODO](TODO.md) for blockers.

## Evidence Guide

Use code and Git to verify implementation, report guides for the intended
rules, and named validation runs for sample outcomes. Check live service
state separately when diagnosing production. Historical chat and local
artifacts are evidence, not policy or a substitute for a new test.
