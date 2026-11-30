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
- `report_web/` holds the Report 2 and 3 routes, job handling, and shared upload
  helpers. These routes submit the same Ongoing and iPhone stages as the
  Daily Pipeline.
- `pipeline_stage_runner.py` runs the daily, ongoing, iPhone, and IDE generator
  stages in isolated processes. `daily_input_validation.py` validates Report 3
  and Pipeline uploads before Excel starts.
- `templates/` and `static/` hold the web forms and browser scripts.
  The `send_report_*_email.py` scripts handle report email separately.
- `tests/` holds automated checks. `docs/` and `deployment/windows/` hold
  operational notes and Windows deployment scripts.

Keep existing CLI names and default paths stable during structural changes.
Some input, reference, and output directories contain tracked scaffolding or
examples. Verify their usage before moving them and keep new report samples
and generated files outside version control.

## Refactor Checks

Run the suite from the repository root after installing `requirements.txt`
and the HTTP test dependency `httpx`:

```powershell
python -m unittest discover -s tests
```

For changes to the Report 2 or 3 routes, also test valid and invalid uploads,
job status, and download. Run the affected report and the Daily Pipeline with
the same sample inputs on Windows with Excel before and after the change. Compare
workbook values, formulas, pivot filters and totals, and visible formatting.
ZIP timestamps and workbook save metadata are not report data.
