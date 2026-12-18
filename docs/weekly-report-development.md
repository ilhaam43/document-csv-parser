# Weekly SECM Report Technical Reference

Use this reference for the Weekly rules, CLI, API, and validation tooling.
For the web workflow, start with the [operator guide](weekly-operator-guide.md).
For sample results and known manual differences, see the
[validation history](weekly-validation-history.md).

## Current scope

The command-line workflow can prepare a Catalyst review package, finalize the
Master, Mobile, and M2M datasets, and write Excel workbooks with refreshed native
PivotTables. It uses the prior week's workbooks as templates and requires Windows,
Microsoft Excel, and pywin32 for the workbook stage. The original templates are
copied; they are never edited in place.

The Catalyst check is a human checkpoint until dashboard access is available.
The Weekly web page and API implement that checkpoint. Both PowerPoint
generators use the prior week's service-specific PPTX as editable templates
and leave the Power BI dashboard slide content unchanged.

## Weekly web workflow

See the [operator guide](weekly-operator-guide.md) for uploads, Catalyst review,
the final ZIP, and recovery. The web form requires the previous PPTX for each
selected service. API clients may omit the PPTX for Excel-only output.

### API and job lifecycle

Paths below are relative to `/api/weekly/jobs`. Submit files and fields as
multipart form data. `output_services` accepts `mobile` (default), `m2m`, or
`both`; the M2M template fields are `previous_m2m` and `previous_m2m_ppt`.
The reporting month defaults to the report date's month when not supplied.

| Method and path | Purpose |
| --- | --- |
| `POST` (base path) | Upload inputs and queue preparation. |
| `GET /{job_id}` | Read job status, timing, warnings, and available links. |
| `GET /{job_id}/draft` | Download the refreshed Master draft. |
| `GET /{job_id}/review` and `GET /{job_id}/review-data` | Get the Catalyst review CSV or the rows for direct entry. |
| `GET /{job_id}/source-review` and `GET /{job_id}/source-review-data` | Inspect BQ source differences (optional). |
| `GET /{job_id}/slide-review` | Get the template for attributed slide review (optional). |
| `GET /{job_id}/exceptions/{stage}` | Download `preparation` or `final` exceptions if available. |
| `POST /{job_id}/refresh-review` | Rebuild the review for an older job that has no current-format draft. |
| `POST /{job_id}/finalize` | Submit Catalyst statuses or a reviewed file and queue generation. |
| `GET /{job_id}/download` | Download the final ZIP. |

Optional corrections are available through the API and CLI, not as additional
web controls. The API uses saved row identities for submitted statuses.
Generation retries reuse completed artifacts only when the input, review, and
code fingerprints and saved SHA-256 checksums still match. Native Excel work
stays serialized in the existing queue. A restart does not resume an actively
running job.

Job data is temporary under `generated/weekly/api-jobs/`. A complete final ZIP
response consumes the job; older completed jobs are repackaged to include only
reports before transfer. See
[retention settings](windows-server-public-deployment.md#temporary-web-job-retention)
for expiration, interrupted downloads, and folders from older deployments.

## Business rules implemented

- Master services: `Bulk Service`, `Mobile`, and `M2M`.
- Mobile output services: `Bulk Service` and `Mobile`.
- M2M output service: `M2M`, filtered from the same finalized Master, with
  independent sequential numbering. It does not repeat Catalyst review or
  introduce a second lead-time/achievement calculation.
- A source quote already present in the previous master is not appended again.
- Normal new source rows must have `FAB_Upload` in the explicitly selected reporting
  month and no later than the report date. A first-week-of-October W39 report
  may still add September FAB rows.
  An older FAB row is also eligible when it has a real `order_number` and a
  `cash_date` or `order_completion_date` in the reporting month, no later than
  the report date. The source quote must still be absent from the previous
  Master, the service must be in scope, and FAB must be populated. Future FAB,
  quote-only records and unrelated historical activity remain excluded.
  There is no fixed month lookback, week-specific rule, or reference-quote list.
  Original dates and source row order are retained; a late-loaded order is not
  relabeled into the current FAB/completion week. Malformed historical activity
  dates are reported instead of guessed.
  The owner's Thursday-to-Wednesday FAB periods were W37: 10-16 September,
  W38: 17-23 September, and W39: 24-30 September 2026. They describe the
  reporting window, not a strict new-row cutoff: the manual W38 Master also
  appended 597 previously missing W37-period rows, and W39 appended one
  W38-period row. Existing Master rows may have much older FAB dates.
- Blank status on a new BQ row follows the historical `In Progress` default.
  An existing unresolved row matched to BQ with both `order_status` and
  `order_completion_date` blank becomes `In Progress` before Catalyst review.
  This models the manual empty-date lookup without relying on Excel's 1900
  display. Existing active rows with no BQ match are flagged `#N/A` in the raw
  status and keep their prior pivot status until Catalyst review. An explicit
  BQ status refreshes active rows; prior `COMPLETE` or `CANCEL` is not
  downgraded by an unreviewed BQ status. Complete and cancel variants are
  normalized to `COMPLETE` and `CANCEL`.
- Week fields match Excel `WEEKNUM(date, 14)`.
- Lead time uses inclusive working days and the supplied holiday list.
- A calculated FAB-CASH lead time of zero is preserved, matching the subsequently
  approved manual-file behavior. CASH-COMPLETE uses a minimum of one day for a
  calculated zero (confirmed by 456 newly added W38 rows). This is a column-level
  calculation policy, not a global replacement of zeros. Published, integer
  FAB-CASH values are retained when both supporting dates remain unchanged.
  Missing/invalid results and rows with changed dates use the same calculation
  as new rows. Missing dates clear stale metrics. Count Cash and both revenue
  totals are always derived from source fields. An explicitly supplied lead-time
  correction takes precedence over the published baseline.
- Negative lead time remains visible as an exception.
- Achievement limits: Mobile 3 days, Bulk Service 5 days, M2M 19 days.
- PM approval must be explicitly recorded in the review CSV to override the
  calculated achievement. A reviewed workbook can also explicitly change
  `NOT ACHIEVED` to `ACHIEVED`; an `ADJUSTMENT` note alone is not approval.
  Published historical CASH-COMPLETE and achievement values are carried from the
  prior master when the supporting dates do not change. Their presence does not
  prove that historical PM approval was obtained. A new approval is never
  inferred from a note. A date change invalidates the inherited SLA calculation.
- New-row sales hierarchy and activation date stay blank to match the reviewed
  master contract.
- A reviewed Catalyst workbook can supply corrected `order_status` and a
  nonblank `order_completion_date`; derived completion fields are recalculated.
  Blank completion-date deletion still requires a reviewed status change or an
  explicit correction workflow.
- Existing rows match BQ on quote and order where available. When the first BQ
  row for a quote disagrees with an active row's matched order status, that row
  appears in `source-review.csv` for audit. New rows are compared with the first
  selected BQ row for their quote. Closed `COMPLETE`/`CANCEL` rows retain their
  lifecycle. Active rows refresh status and completion from the first quote
  match, reproducing the manual lookup workflow. This also applies to newly
  appended active rows, while newly appended closed rows retain their own
  source lifecycle. Cash dates, creation dates, order identity and financial
  fields stay with the matched order. Explicit source overrides remain optional.
  Ambiguous quote-only
  matches remain in `exceptions.csv`.
- Mobile week pivots retain a rolling four-week window and use the prior Mobile
  workbook as their template. Five M2M-only pivots are removed.
- Adjacent formula columns inherit each refreshed pivot row's fill, bold, and
  horizontal borders while retaining their own numeric format. Grand Total
  styling follows the actual total row when a pivot grows or shrinks; obsolete
  helper formulas and their formatting are cleared without removing unrelated notes.
- `PIVOT PERFORMANCE` and `SLIDE GH MEETING` summary pivots default to all
  `ADJUSTMENT` items, following the W46 manual. This changes which orders are
  counted, not `ACHIEVEMENT` or PM approval. Detail/exception sheets retain
  their own filters, and explicit pivot reviews still apply after the default.
- FAB-CASH page filters preserve each template pivot's explicit numeric
  exclusions, including zero when excluded. The writer captures these selections
  before cache refresh and reapplies them by value, not cache index. Newly seen
  values follow the template's `IncludeNewItemsInFilter` setting; an unfiltered
  field includes new valid values. When invalid values are first hidden on an
  unfiltered field, its effective include-new behavior is saved for the next run.
  Negative and missing values remain in ALL DATA but are excluded from these
  average-lead-time populations. Data normalization does not reset pivot scope.
- Summary column fitting covers numeric values, bounded/wrapped column headers,
  page-filter captions and values, and adjacent percentage helpers. It only
  widens columns as needed and does not apply sheet-wide AutoFit to ALL DATA.
- FAB timestamps preserve available time precision. Lifecycle report dates
  (`cash_dt`, `order created`, `order_completion_date`) are date-only values.
- Missing completion dates clear stale completion counts, periods and calculated
  cash-completion SLA values, even when the date was already blank last week.
  An existing published ACHIEVED value accompanied by ADJUSTMENT is preserved;
  merely filling an adjustment note does not grant a new approval.

## Cross-week calculation ownership

The October 2026 review distinguishes reproducible calculations from published
historical decisions. This policy is the same for every week:

| Field | Calculation or ownership |
| --- | --- |
| Historical FAB-CASH | Retain a published integer with unchanged FAB/CASH dates. Calculate missing/invalid results and changed-date rows; clear the value if a required date is missing. Explicit reviewed corrections take precedence. |
| New FAB-CASH | Inclusive NETWORKDAYS(FAB, CASH, uploaded holidays), keeping zero and negative results. |
| Count Cash | Always derive from the presence of a CASH date. |
| OTC+MRC | Always sum the row's raw OTC and MRC with decimal arithmetic. |
| OTC+MRC (inMio) | Always divide the total by 1,000,000, without rounding away source precision. |
| Historical CASH-COMPLETE | Retain a published integer with unchanged supporting dates; recompute missing/invalid results or after a date correction. Missing lifecycle dates clear stale SLA values. |
| New CASH-COMPLETE | Inclusive NETWORKDAYS(CASH, completion, holidays), normalizing calculated zero to one. |
| Historical achievement | Preserve the existing published result with unchanged dates. Do not treat this as newly inferred PM approval. |
| New or corrected achievement | Apply the service SLA; only an explicit reviewed approval can override it. |
| Pivot and PPT | Refresh from the resulting dataset and workbook, not the target manual report. |

## Published-history refresh policy

The current policy is `preserve_published_history_v1`.

- The prior published master is a baseline. Valid historical lead times remain
  stable when their supporting calendar dates do not change, even if the uploaded
  holiday calendar has changed. Invalid/missing values are repaired from dates.
- A changed CASH/completion date invalidates the corresponding inherited metric.
  Missing achievement is calculated from the final CASH-COMPLETE value and the
  service SLA. An adjustment note does not grant PM approval.
- An explicit reviewed FAB-CASH correction or PM approval/rejection takes
  precedence. An inherited ACHIEVED value is not newly certified as PM-approved.
- Revenue remains an arithmetic calculation, not a manual exception. Missing
  revenue formulas are completed instead of copying blanks into pivots.
- `SLIDE GH MEETING` values use current pivot precision. Older manually typed
  numbers and premature integer rounding are not reused as calculation inputs.
- PowerPoint chart caches and editable data also retain pivot precision. Their
  `#,##0` number formats and summary text annotations provide rounded display
  values, without replacing fractional lead times or revenue in the chart data.
- `metric-decisions.csv` in the internal job directory records row identity,
  metric, previous/calculated/final values and the decision method. `audit.json`
  records policy version, the supplied holiday dates, method counts and formula
  variances. Neither file is added to the normal core-report ZIP or requires
  another web review step.

## Late-arriving FAB and audit

Selection policy `fab_or_current_lifecycle_v1` handles orders whose FAB appears
late in BQ with an older date but current reporting-month CASH/completion.
Prepare and finalization use the same selector. Their audits record
`historical_backfill_rows` and `historical_backfill_by_fab_month` under
`source_selection_policy`; these are informational, not extra approval inputs.
The web status includes the selected historical-row count during review and
after generation. There is no extra section, upload, or mandatory review.
Completed historical job downloads are not recalculated; start a new job to
apply the updated selection to the same inputs.

## Create a preparation package

Run this before any Excel-writing stage. The CLI examples use W38 filenames;
replace `.\weekly-inputs\w38` with the directory holding your input files.

```powershell
python -m weekly.prepare `
  --bq-csv ".\weekly-inputs\w38\bq-results-20260924-090453-1790240701004.csv" `
  --previous-master ".\weekly-inputs\w38\Master Raw Mobile Service - W37 2026 old format.xlsx" `
  --holiday-workbook ".\weekly-inputs\w38\list national holiday.xlsx" `
  --report-date 2026-09-24 `
  --output-dir "generated\weekly\w38-preparation"
```

Outputs:

- `new-master-rows.csv`: selected rows in the 34-column master schema.
- `draft-master-data.csv`: refreshed prior Master plus selected new rows.
- `catalyst-review.csv`: only unresolved draft rows for Catalyst status review.
- `source-review.csv`: audit of BQ differences between exact order and first
  quote match; it is not a required review queue.
- `slide-review.csv`: template for attributable manual slide-summary values.
- `exceptions.csv`: invalid dates, negative lead time, and other review items.
- `audit.json`: counts, rejected-row reasons, and output locations.

The `generated/weekly` directory is ignored by Git.

## Complete Catalyst review

Query each listed `quote_num` in Catalyst and select `In Progress`, `Complete`,
or `Cancelled` on the web page. Direct submission requires a decision for every
listed row; the API accepts them as a `reviewed_statuses` JSON form field keyed
by `master_row`. In the CSV fallback, enter the returned status in
`reviewed_status`. This is the only column users edit in the generated
`catalyst-review.csv`; its other columns identify the Master row and provide
context. Older CSVs with additional correction or attribution columns remain
accepted. In the CSV workflow, blank statuses remain unresolved and the prior
pivot status is retained. A reviewed CSV or an existing reviewed workbook with
an `ALL DATA` sheet can be passed to `weekly.finalize`. If the workbook is the
baseline, pass a separate CSV through
`--manual-decisions` for status/date/PM/FAB-CASH corrections; this separate
correction CSV still requires `reviewed_by` and `review_reason`. A reviewed XLSX
checkpoint can restore `fab_upload` seconds for uniquely matched new rows.
The Master and Mobile `No.` columns are both regenerated as consecutive integers
starting at 1; the prior Master's fractional numbering is not retained.
The web applies the closed-order/active-quote lifecycle rule automatically,
so only Catalyst status review is required. BQ quote-first differences remain available through the API.
For an owner-approved exception submitted through the API or CLI, fill `reviewed_source`
with `quote` (or `order`) on only the affected rows in `source-review.csv` and
submit it; blank rows retain the default. The API also accepts a sparse
`reviewed_sources` JSON object keyed by `master_row`. Finalization validates
the identity of every supplied override and writes the effective choice and
method for every conflict to the server-side `output/bq-source-decisions.csv`.
Overrides can change completion, achievement, pivot totals, and PPT charts;
they must not be inferred from the FAB reporting period. Catalyst decisions
remain separate.
A reviewed non-complete status clears its completion date and dependent fields;
the raw cancellation label is `Cancelled`, while pivot statuses use `CANCEL`.

## Finalize data

```powershell
python -m weekly.finalize `
  --bq-csv ".\weekly-inputs\w38\bq-results-20260924-090453-1790240701004.csv" `
  --previous-master ".\weekly-inputs\w38\Master Raw Mobile Service - W37 2026 old format.xlsx" `
  --catalyst-review "generated\weekly\w38-preparation\catalyst-review.csv" `
  --holiday-workbook ".\weekly-inputs\w38\list national holiday.xlsx" `
  --report-date 2026-09-24 `
  --output-dir "generated\weekly\w38-final-data"
```

Finalization writes `master-final-data.csv`, `mobile-data.csv`, and
`m2m-data.csv`, plus `review-decisions.csv`, `bq-source-decisions.csv`,
`metric-decisions.csv`, `exceptions.csv`, and `audit.json`. Review the
exceptions before publishing. Supply `--source-review` or `--manual-decisions`
only for an explicit reviewed correction. A zero FAB-CASH correction is
accepted only when the source dates produce zero business days.

## Write Excel workbooks

```powershell
python -m weekly.workbook `
  --data-csv "generated\weekly\w38-final-data\master-final-data.csv" `
  --template ".\weekly-inputs\w38\Master Raw Mobile Service - W37 2026 old format.xlsx" `
  --output "generated\weekly\w38-final-data\Master Raw Mobile Service - W38 2026 old format.xlsx" `
  --report-date 2026-09-24 `
  --report-week 38

python -m weekly.workbook `
  --data-csv "generated\weekly\w38-final-data\mobile-data.csv" `
  --template ".\weekly-inputs\w38\Master Raw Mobile Service - W37 2026.xlsx" `
  --output "generated\weekly\w38-final-data\Master Raw Mobile Service - W38 2026.xlsx" `
  --mobile `
  --report-week 38 `
  --report-date 2026-09-24
```

Set `--report-week` to the agreed report week. When omitted, the Mobile writer
infers it from the latest `fab_upload`, which may be earlier than the reporting
week when no new data arrived. Use the explicit option in production. For the
workbook command, use a date in the intended reporting month; the web API
passes the first day of that month. Presentation commands accept the actual
BQ cutoff as `--report-date` and the separate `--report-month` when needed.
The writer validates the Table1 shape, sample cell types/dates, PivotTable names,
and pivot cache source before publishing each workbook. It also reveals a pivot's
hidden trailing rows when the refreshed table extends into a hidden separator
inherited from the prior week's template. Existing hidden filter rows and
non-empty hidden sections are preserved; a hidden pivot end blocks publication.
`python -m weekly.compare --reference <manual.xlsx> --generated <output.xlsx>`
checks every sheet's cached cell values, chart source references, and the
visibility of rows containing data. Blank separator-row hide differences do
not affect that parity check. Add `--business-only` to compare every business
cell while ignoring only `ALL DATA` numbering and seconds within `fab_upload`;
this mode also reports visibility differences but does not treat them as data
differences. It still checks status, lead times, achievement, pivot cells, and
chart source references exactly.

The writer rebuilds `SLIDE GH MEETING` chart-source values from its refreshed
pivot. Completed months are collapsed to weighted monthly pivot subtotals;
the reporting month expands into weeks. The reporting month comes from the
Thursday-start report week, not the BQ export month (W39 remains September
even with an October export). Both Master and Mobile retain the full precision
of the refreshed pivot, including weekly values and the weighted grand total.
Chart weeks come from the pivot's current `Month Completion` group. The Excel
week containing the first day of that month is `W1`, even if it started in the
previous month. For example, November W44, W45, and W46 are `W1-Nov`, `W2-Nov`,
and `W3-Nov`. A week without data does not renumber later weeks.
The template's number formats control display precision without rounding the
stored cell values.
All chart series are resized to the resulting range. Helper percentage formulas
are restored relative to each refreshed pivot's data and grand-total rows.
Master, Mobile and M2M retain each template pivot's numeric FAB-CASH exclusions
across cache refresh. Values are captured before refresh and matched by numeric
value, so a changed cache order does not change membership. New nonnegative
values follow the field's `IncludeNewItemsInFilter` setting; existing excluded
values, including zero, stay excluded. Negative/blank metrics are excluded. These template settings define
report population; they are not universal SLA thresholds. Separate
operational/detail filters remain unchanged. Other explicitly
reviewed values belong in
`slide-review.csv` with columns
`workbook,cell,value,reviewed_by,review_reason`. These are optional, attributed
exceptions, not a required way to copy stale manual summaries. No review CSV
is needed to populate normal summaries or charts. A reference fixture copied
from the manual file is useful for regression, but is not production approval.

Excel's inclusion/exclusion tracking behavior is documented in
[PivotField.IncludeNewItemsInFilter](https://learn.microsoft.com/en-us/office/vba/api/excel.pivotfield.includenewitemsinfilter).

An additional exclusion or exceptional ordering still needs an explicit
review decision rather than inference from note text. Such optional decisions
can be supplied in an attributed `pivot-review.csv` alongside the Catalyst
review, or with `--pivot-review` to `weekly.workbook`. Its columns are
`workbook,pivot,field,item,visible,position,reviewed_by,review_reason`.
For an `ADJUSTMENT` filter decision, set `visible` to `true` or `false` and
leave `position` blank. For an approved `Week FAB` or `Week Completion` order,
set a positive `position` and leave `visible` blank. `field` and `position`
may be omitted in a filter-only CSV.

After pivot refresh, the writer grows numeric summary columns to fit their
displayed values, sizes top service filters with dropdown clearance, and fits
the numeric helper column beside the status summary. It preserves wider
template widths and caps filter growth to avoid excessive horizontal spread.
Helper styling is synchronized after Excel's full recalculation, revealing
hidden pivot totals and fitting summary columns. Hidden total rows report
different display borders, so copying styles before unhiding them loses the
visible total separator. This final styling pass does not rewrite formulas or
report values, and runs before automatic calculation is restored.

## Write Mobile PowerPoint

Historical lead-time points refresh from the generated workbook. Fixed template axes and category-label spacing are preserved so weekly
and monthly chart shapes remain comparable. Values outside a fixed axis are not
clamped, replaced, or silently hidden: an editable chart overlay names the
out-of-scale point and its actual value. Old generated overlays are replaced or
removed when the next report changes. Integer chart caches and embedded workbook
cells share the same thousands-separated number format.
An approved historical chart override can be passed as `--presentation-review`
or the API's `presentation_review` upload. Its CSV columns are
`chart,series,label,value,reviewed_by,review_reason`; the loader requires an
integer point value and attribution. Layout, chart editability and non-chart
media remain based on the previous-week deck.

Use the previous week's deck as the template. For W38, use
`Mobile Services W37 - 2026 (Weekly).pptx`; the input W37 file is never edited.
The generator reads six chart series from the final Mobile workbook's refreshed
`PIVOT PERFORMANCE` sheet: weekly Bulk and Mobile FAB quantity/revenue,
weekly FAB-CASH/CASH-COMPLETE lead times, and monthly all-service
quantity/revenue and CASH-COMPLETE lead times. It updates both the visible
chart caches and their embedded Excel workbooks, so chart data remains editable.
In **Edit Data**, each weekly chart shows only the rolling four report weeks;
older week columns are hidden, not deleted. For example, W38 shows W35-W38
and hides W34; W39 shows W36-W39 and also hides W35.
The selected report week defines that window even when a service has no
completions in a week. If a pivot has no value for a week, the PPT writer
checks `ALL DATA` for that service, completion year and week. A week with no
completed rows displays zero for quantity/revenue. Lead time without a
nonnegative source value stays blank. If the corresponding data exists but
the pivot is missing its value, generation fails with the service, metric
and week so a stale or filtered pivot cannot silently turn into zero.
The server needs the updated `requirements.txt` installed (`lxml` is required
for preserving the PPTX XML namespaces).
The current month's labels use the report year rather than stale labels carried
by the prior deck. Slide 4's Power BI/dashboard content is not regenerated.
Slide dates and week footers are updated; the date is made static to prevent
PowerPoint from replacing it with the computer's current date.

```powershell
python -m weekly.presentation `
  --mobile-workbook "generated\weekly\w38-final-data\Master Raw Mobile Service - W38 2026.xlsx" `
  --template ".\weekly-inputs\w38\Mobile Services W37 - 2026 (Weekly).pptx" `
  --output "generated\weekly\w38-final-data\Mobile Services W38 - 2026 (Weekly).pptx" `
  --report-date 2026-09-24 `
  --report-week 38
```

Review the final PPT against its workbook pivots before distribution.

## Write M2M reports

`weekly/profiles.py` holds workbook-specific service scope, weekly window and
summary location. `weekly/workbook.py --report-type m2m` uses the same native
Excel writer as Master/Mobile, without removing the M2M-only pivots.
`weekly/m2m_presentation.py` maps the M2M pivot sections to the existing editable
M2M deck; chart XML, embedded data, layout preservation and validation reuse
`weekly/presentation.py`. No week-specific or quote-specific target values are
used. Master processing, status resolution, holidays and the 19-day M2M SLA
remain shared with the existing pipeline.

Standalone M2M commands after finalization:

```powershell
python -m weekly.workbook --data-csv .\output\m2m-data.csv --template .\previous-m2m.xlsx --output .\output\m2m.xlsx --report-type m2m --report-week 40 --report-date 2026-10-01
python -m weekly.m2m_presentation --m2m-workbook .\output\m2m.xlsx --template .\previous-m2m.pptx --output .\output\m2m.pptx --report-week 40 --report-date 2026-10-08 --report-month 2026-10
```

The supplied M2M templates have four sheets, 20 PivotTables and four editable
PowerPoint charts. Their legacy `MONITORING ORDER - MOBILE` sheet name is
preserved. `SLIDE GH MEETING` uses Q:R instead of Mobile's S:U. The four extra
empty `Table1` columns are retained because pivot metadata references them;
populated unknown extra columns fail with an explicit mapping error instead
of being discarded. Only the canonical 34 columns receive generated data.

The weekly PPT charts show the last four report weeks; earlier embedded columns
remain hidden. The monthly lead-time chart has one M2M series, unlike Mobile's
two. Monthly labels derive their year from the selected reporting period,
correcting stale 2025 labels in the reference decks. Revenue preserves fractional
millions with `#,##0.00` display. Monthly lead-time labels sit above their points
instead of overlapping month labels, without moving chart frames or axes.
Missing M2M periods use zero for count/revenue
and a gap for an undefined lead-time mean, never a fabricated zero-day mean.
Power BI slide imagery remains unchanged.

Legacy optional slide/pivot/chart correction files still apply to Master/Mobile;
their cell/chart coordinates are not silently applied to M2M. Normal M2M output
uses refreshed native pivot values and requires no additional manual checkpoint.

## Audit any weekly reference

`weekly.regression` calls `finalize_weekly_data`, the same finalizer used by the
web API. It does not contain week-specific expected counts, quote-specific
exemptions, or a second implementation of source selection. Master and Mobile
are compared independently, keyed by quote, order, and FAB minute. Duplicate
occurrences, missing and extra rows, and every business column are checked.
Only sequential `No.` and FAB seconds are excluded by the owner's agreed policy.
Numeric comparisons use an absolute tolerance of `1e-8`; text is not rewritten
to make a comparison pass.

The audit separately reports reference FAB-CASH and revenue inconsistencies
against source formulas. It does not repair the reference or excuse an actual
parity mismatch. An audit failure therefore remains a failure even when its
cause is understood. The data audit does not certify workbook layout, pivot
filters, or PPT parity; those need their own native workbook/chart comparisons.

For another sample, replace the paths and report date below. Pass an explicit
`--report-month YYYY-MM` when the FAB month differs from the BQ cutoff month.
Approved correction inputs can be passed as `--manual-decisions` and
`--source-review`; they remain explicit inputs, not inferred expected values.

```powershell
python -m weekly.regression `
  --bq-csv ".\weekly-inputs\w38\bq-results-20260924-090453-1790240701004.csv" `
  --previous-master ".\weekly-inputs\w38\Master Raw Mobile Service - W37 2026 old format.xlsx" `
  --expected-master ".\weekly-inputs\w38\Master Raw Mobile Service - W38 2026 old format.xlsx" `
  --expected-mobile ".\weekly-inputs\w38\Master Raw Mobile Service - W38 2026.xlsx" `
  --holiday-workbook ".\weekly-inputs\w38\list national holiday.xlsx" `
  --catalyst-review ".\weekly-inputs\w38\Master Raw Mobile Service - W38 2026 old format cek manual via catalist.xlsx" `
  --report-date 2026-09-24
```

The same regression is available through `tests/test_weekly_reference_w38.py`:

```powershell
$env:WEEKLY_REFERENCE_DIR = ".\weekly-inputs\w38"
python -m unittest tests.test_weekly_reference_w38 -v
```
