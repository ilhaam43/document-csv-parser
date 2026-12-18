# Repository Structure

| Flow | Web page | Generator or CLI |
| --- | --- | --- |
| Daily Tracking | `/report-1` | `csv_to_excel.py` |
| Ongoing Tracking | `/report-2` | `csv_to_excel_on_going.py` |
| iPhone Tracking | `/report-3` | `generate_iphone_tracking.py` |
| IDE Tracking | `/report-4` | `generate_ide_tracking.py` |
| Daily Pipeline | `/pipeline` | `run_daily_pipeline.py` (Reports 1, 2, and 3) |
| Weekly | `/weekly` | `weekly/` (prepare, Catalyst review, finalize, and export) |

## Where Changes Belong

- `app.py` is the FastAPI entry point (`app:app`). It registers routes and
  owns shared runtime configuration, Excel locking, and output downloads.
- `report_web/` holds the Report 1 through 4 and Pipeline routes, job handling,
  and shared upload helpers. Reports 1 through 3 submit the same Excel stages
  as the Daily Pipeline. Report 1 also owns the legacy `/convert/path` API.
- `report_web/jobs.py` owns in-memory status for Daily and Pipeline. Each route
  keeps its own store and executor; `report_web/retention.py` manages on-disk
  cleanup and downloads. Weekly keeps its separate on-disk Catalyst job state
  in `weekly/api.py`.
- Weekly documentation is split into the [operator guide](weekly-operator-guide.md),
  [technical reference](weekly-report-development.md), and
  [validation history](weekly-validation-history.md).
- `weekly/workbook.py` owns the Weekly Excel writer and CLI. Its
  `weekly/workbook_layout.py` helpers handle pivot visibility and sizing;
  refresh, filters, and calculations stay in the writer.
- `pipeline_stage_runner.py` runs the daily, ongoing, iPhone, and IDE generator
  stages in isolated processes. `daily_input_validation.py` validates Report 3
  and Pipeline uploads before Excel starts.
- `report_excel/` owns shared pivot layout, filters, completion thresholds,
  and the cross-process Excel lock. Import the package paths in new code.
- `reports/daily/` owns Report 1's column schema, target-month rules,
  prior-workbook lookups, and worksheet presentation. `csv_to_excel.py`
  remains the CLI and owns orchestration and native Excel refresh; existing
  imports still work.
- `reports/ide/` owns the IDE List format, pivot presentation, and workbook
  package checks. `generate_ide_tracking.py` remains the IDE CLI and dispatcher;
  `ide_reference_audit.py` remains the standalone comparison tool.
- `templates/` and `static/` hold the web forms and browser scripts.
  `report_web/email.py` owns email preparation, while `send_report_*_email.py`
  and `local_send_report_email.py` keep their standalone entry points.
- `tests/` holds automated checks. `docs/` and `deployment/windows/` hold
  operational notes and Windows deployment scripts.

## Legacy Scripts

The root `excel_automation_lock.py`, `excel_pivot_layout.py`, and
`completion_threshold_rules.py` are compatibility imports for external audit
tools. They resolve to the same modules in `report_excel/`; they do not have
separate implementations or lock state.

The web app, daily stage runner, checked-in deployment scripts, and known
local validation scripts do not reference `csv_to_excel_api.py` or
`generate_iphone_tracking_api.py`. The former is a separate historical Daily
CSV converter, not an alias of the current generator. The latter is an import
wrapper for iPhone generation, not a registered web route. Keep both unchanged
until any external users are identified and compatibility is verified. For new
integrations, use the current web or CLI entry points.

Keep existing CLI names and default paths stable during structural changes.
Some input, reference, and output directories contain tracked scaffolding or
examples. Verify their usage before moving them and keep new report samples
and generated files outside version control.

## Refactor Checks

From the repository root, activate the project's virtual environment, install
the development dependencies, then run the same checks as CI:

```powershell
python -m pip install -r requirements-dev.txt
python -m ruff check report_web report_excel reports
python -m ruff format --check report_web report_excel reports
python -m unittest discover -s tests
```

Ruff covers the maintained packages above; the existing standalone generators
and Weekly have not been reformatted. GitHub Actions also builds the Docker
image and checks that it can import `app:app`. Hosted tests do not install
Microsoft Excel and do not replace native workbook verification.

For route changes, test valid and invalid uploads, job status, and download.
For Reports 1 through 3, check the affected stage in the Daily Pipeline as
well. For Report 1, also verify that `/convert/path` resolves relative paths
from the application root and accepts the existing JSON options.
For Report 4, check both the IDE List export without Collabs and the legacy
Dashboard with its Collabs CSV. Use the same sample inputs on Windows with
Excel before and after the change. Compare workbook values, formulas, pivot
filters and totals, and visible formatting. ZIP timestamps and workbook save
metadata are not report data.
