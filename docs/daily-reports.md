# Daily Reports

Use the web pages below or the corresponding CLI. Native pivot refresh
requires Windows with Microsoft Excel.

| Web page | Uploads | Output |
| --- | --- | --- |
| `/report-1` | Raw DataOrder CSV and previous Daily Tracking workbook | Daily Tracking workbook |
| `/report-2` | Current Daily Tracking workbook, Log Update Status CSV, and previous Ongoing workbook | Ongoing Tracking workbook |
| `/report-3` | Current Daily Tracking workbook and previous iPhone workbook | iPhone Tracking workbook |
| `/pipeline` | Raw DataOrder CSV, Log Update Status CSV, and previous Daily, Ongoing, and iPhone workbooks | ZIP of the three current workbooks |

The Pipeline generates Daily first, then uses that workbook for Ongoing and
iPhone. In the web forms, Report 1 and Pipeline refresh the Daily template;
Report 2 and Pipeline use the normal Ongoing flow without forcing a full
`ALL ORDER ON PROGRESS` pivot refresh. The API and CLI still accept their
existing options.

The Daily CSV parser detects encoding and delimiter, normalizes headers and
whitespace, and removes empty rows by default. Duplicate removal, dropping
empty columns, and type inference are opt-in.

## Run Standalone Scripts

Daily Tracking only:

```powershell
python .\csv_to_excel.py .\input-today -o .\output-today
```

Ongoing Tracking only. Supply the current Daily Tracking workbook and
`LogUpdateStatusOrderSD-*.csv` in `input-ongoing/`; these inputs are not
bundled in the repository.

```powershell
python .\csv_to_excel_on_going.py .\input-ongoing -o .\output-outgoing
```

iPhone Tracking only:

```powershell
python .\generate_iphone_tracking.py .\input-iphone -r .\vlookup-iphone -o .\output-iphone
```

The standalone scripts keep their original folders and commands. Use these when you only need one report.

To combine CSVs in a folder into one workbook:

```powershell
python .\csv_to_excel.py .\input-today -o .\output-today\combined.xlsx --combine
```

## Run Full Daily Pipeline

Use this when you want one command to generate all three reports:

1. Daily Tracking
2. Daily Tracking On Progress
3. Daily Tracking iPhone

Required folder structure:

```text
input-pipeline/
  data-order/
    DataOrderSD-YYYYMMDD-*.csv
  log-update/
    LogUpdateStatusOrderSD-YYYYMMDD-*.csv

reference-pipeline/
  daily-yesterday/
    Daily Tracking <yesterday>.xlsx
  ongoing-yesterday/
    Daily Tracking On Progress <yesterday>.xlsx
  iphone-yesterday/
    Daily Tracking Iphone <yesterday>.xlsx

output-pipeline/
```

Run the pipeline:

```powershell
python .\run_daily_pipeline.py `
  --data-order .\input-pipeline\data-order `
  --daily-reference .\reference-pipeline\daily-yesterday `
  --log-update .\input-pipeline\log-update `
  --ongoing-reference .\reference-pipeline\ongoing-yesterday `
  --iphone-reference .\reference-pipeline\iphone-yesterday `
  -o .\output-pipeline
```

The pipeline runs the Excel COM-based steps one by one for reliability. This is intentional because running multiple Excel COM processes in parallel can cause workbook locks, failed saves, or unstable pivot refreshes.

Report 3 and Daily Pipeline web uploads check required worksheet names and
headers before starting Excel. The Pipeline also checks the DataOrder and Log
Update CSV headers. Validation errors identify the upload field and filename.
These are structure checks, not a full validation of every input row.

### Output And Pivot Rules

Daily Tracking copies completion-column styles by locating the actual template
headers, so inserted rows do not break format recovery. Percentage formatting
treats an empty table or Grand Total-only table separately from detail rows.
After refresh, completion blocks recover a missing native traffic-light rule
with the existing report-date thresholds. Unrelated conditional formats and
source data are retained. Completion formulas use the refreshed phase pivot's
body and join denominator rows by their full pivot category path, including
subtotal and Grand Total depth. They do not assume that adjacent pivots have the
same row numbers or order. Empty quote-count totals resolve to zero percent;
missing category matches remain errors. Old standalone percentage blocks are
cleared before refresh so moved or shrunken tables do not retain stale formulas.
The final presentation pass restores template column widths and reveals pivot
result rows without exposing intentionally hidden page-filter rows.
All three Pipeline reports restore PIVOT header and numeric alignment from the
reference after refresh, matching captions and data fields instead of fixed cell
addresses. Empty template pivots retain their numeric alignment when they gain
data. General/right-aligned totals and left-aligned names are not forced to the
center. The bounded ALL ORDER table bodies center RFS Commit, RFS aging, STATUS
ORDER and Survey Date; On Going retains General alignment for its rebuilt
Pre-Installation Start Date and centers the aging/range columns. The alignment
pass retains cell values, date/number formats, filters and aggregation.
New Daily/On Going category headers retain native horizontal alignment and the
reference vertical alignment. iPhone category headers inherit the reference
header style. Categories expanding a previously empty pivot inherit its measure
style. The Daily Non New Registration compact row label retains native alignment,
as do row labels on pivots that must be rebuilt.
Daily and iPhone completion phase tables follow their adjacent summary's row-item
order, including division and department groups. Hidden categories stay hidden;
new categories retain their relative order after known categories. Percentages
are then rebuilt by category identity, not row number.
Pipeline workers losslessly recompress the generated XLSX package before
publication. Every XML part, image and independent PivotCache is retained; the
compression pass checks package CRCs and sizes and only replaces the workbook
when the result is smaller. It does not merge caches, disable saved pivot data or
require a refresh on opening. IDE and Weekly output packaging is unchanged.
Failed Excel rule updates or completion formula errors still fail the job rather
than publishing a workbook with unchecked thresholds or broken percentages.
Successful generation and presentation checks do not establish data parity with
a manual reference; row values, filters and pivot cache coverage need a separate audit.

The current export's recognized Phase takes precedence over historical Phase;
Status is only a fallback when that source Phase is unavailable. Process Adjustment
is rebuilt from the original Process when the template's target period changes:
New Registration becomes New Reg, and other or blank source values become Non New
Reg. Within the same target period, existing classifications are retained and only
missing classifications are inferred. Historical display fallbacks do not change
the original export used for period rebuilding.

iPhone completion pivots are identified by their New/Non New and Phase fields,
not arbitrary names assigned by Excel. Their caches are rebound to local source
tables and checked against the actual table row counts; external or stale caches
cannot silently supply report values. FAB-year filters reset to All for a new
reporting period, including orders without a valid FAB year; daily continuation
preserves the existing selection. Consequently, an old manual pivot still linked
to an external historical workbook can differ intentionally: the generator uses
the current local data, not the historical external snapshot.

Optional pipeline flags:

```text
--skip-ongoing           Generate only Daily Tracking and iPhone output.
--skip-iphone            Generate only Daily Tracking and ongoing output.
--skip-template-refresh  Skip Excel COM refresh for the Daily Tracking step.
--ongoing-with-pivot     Also refresh the ongoing ALL ORDER ON PROGRESS pivots.
--keep-temp              Keep temporary pipeline folders for debugging.
```

## Useful Options

```text
--delimiter ";"          Use a specific delimiter instead of auto-detecting.
--encoding utf-8-sig     Use a specific CSV encoding.
--dedupe                 Remove duplicate rows.
--infer-types            Convert likely numeric and date columns.
--keep-empty             Keep fully empty rows and columns.
--drop-empty-columns     Drop columns where all values are empty.
--no-normalize-headers   Keep original column names.
--skip-template-refresh  Skip Windows Excel COM template refresh.
```

## Verification

Compare the raw sheet values, row counts, formulas, pivot filters and totals,
and visible layout against a result generated from the same inputs before a
change. A generated report can differ from a manual report that still points
to a historical source. Confirm the pivot source before attributing a mismatch
to the generator.

## Troubleshooting

- For upload validation errors, check the named file and confirm it is the
  expected report type, not just a workbook with the right extension.
- If Excel automation fails, check that Excel is available to the account
  running the app. See the [Windows deployment guide](windows-server-public-deployment.md).
