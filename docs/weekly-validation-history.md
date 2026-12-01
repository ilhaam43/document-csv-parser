# Weekly Report Validation History

This archive records previous sample replays, their fixtures, and remaining
differences from manual references. Test counts describe those runs, not the
current test suite. Catalyst or PM decisions replayed from a manual workbook
validate the supplied decisions; they do not prove the generator can infer them.
Use the [technical reference](weekly-report-development.md) for current
rules and audit commands, and the [operator guide](weekly-operator-guide.md)
for the live workflow. Paths under `D:\SECM` refer to evidence stored outside
the repository on the test machine.

## W38 and W39 reference checks

The W38 sample selects 772 new Master rows. The W39 sample uses 2 October
2026 as the BQ cutoff, September 2026 as the FAB month, and W39 as the report
week; it selects 1,270 new rows. The resulting W39 Master and Mobile datasets
have 54,862 and 54,372 rows. In reference testing, the reviewed manual Master
was used as a Catalyst checkpoint. This validates replay of the supplied
review decisions and pivot output; it does **not** establish that all status
decisions can be inferred from BQ without Catalyst access.

The W38 BQ conflict audit has 10 rows; W39 has 34. Analysis with the W40 BQ
snapshot from 8 October identified a consistent lifecycle rule across all
three samples: preserve closed rows and refresh active rows by first quote
match. W38's nine conflicting new rows are already closed; W39's 24 conflicting
new active rows refresh by quote while its six closed rows retain their order
status. Existing active rows follow quote lookup in all three samples. No
quote-specific or week-specific source overrides are needed for these patterns.
Catalyst statuses and new PM approvals are still external review inputs, not
facts inferred by this rule. The new numbering rule intentionally differs
from the manual `No.` column. BQ timestamps are only minute-precision; that is
sufficient for this report's accepted data parity.

The W39 reference also needs attributed pivot and slide review CSVs for its
manual filter, week-order, and chart-source edits. These are separate from
the generator's general business rules. The finalization audit still lists two
negative lead times and 15 quote-first matches; inspect those exceptions before
publishing. The manual PowerPoint has stale 2025 labels on two charts with
2026 data. The generated deck uses 2026 labels while preserving the same chart
numbers.

The BQ files supplied for W38/W39 only contain `FAB_Upload` to the minute,
while the manual workbooks retain seconds. This is accepted: date, hour, and
minute must match. The W39 manual Master's fractional `No.` series skips 20
positions across 16 locations, so the generator deliberately uses sequential
integers instead. `audit.json` retains the count of new rows without source
seconds for traceability; it is not a distribution warning. Use
`python -m weekly.compare --business-only --reference <manual.xlsx> --generated
<output.xlsx>` to validate these agreed fields. Historical replay using
decisions derived from a target manual workbook does **not** prove those
decisions can be inferred automatically for a future week.

### Historical fixture-based replays

The following counts describe earlier runs with target-derived review inputs,
not the current default generator. The [October snapshot validation](#earlier-october-snapshot-validation)
records the later no-source-override runs and their remaining differences.

On the earlier reviewed W39 replay, the strict comparison reported 2,539
differing Master cells: 1,270 in `No.` and 1,269 in `fab_upload`. Mobile had
1,263 differences, all in `fab_upload`; the other sheet values matched. Under
the agreed business comparison, that replay matched all manual workbook cells,
including pivot and slide-summary values; all six Mobile PPT charts matched
numerically. That W39 replay included reviewed
Catalyst, BQ source, pivot, and slide decisions derived from the reference.

On the earlier fully reviewed W38 replay, every pivot and slide-summary
cell matched the manual files. Only two `ALL DATA` cells per workbook differed:
Excel row 15316 in Master (15089 in Mobile) is `Cancelled` with no completion
date, but the manual retains stale `LEADTIME CASH-COMPLETE = 5` and
`ACHIEVEMENT = NOT ACHIEVED`. The generator clears both derived values.
Five of six PPT charts match without extra review; chart 4's historical W37
point needs the recorded presentation review to match the manual deck.
The W38 manual deck also keeps one historical lead-time point at 2 where the
current workbook's pivot yields 1. To reproduce that approved presentation
decision, upload `presentation-review.csv` with columns
`chart,series,label,value,reviewed_by,review_reason` (for this case:
`4,2,W37,2,...`). The writer updates both the chart cache and its editable
embedded workbook. No report-week-specific point is hardcoded in the generator.

### W38 Catalyst checkpoints

For the W38 regression only, the supplied `old format cek manual via catalist`
workbook is the reviewed source.

The W38 BQ export and W37 Master are available, but the W37 BQ export is not.
Use the manually completed W37 Master as the starting point for W38. It is not
valid to replay W37 using the W38 BQ export. The W38 manual pre-Catalyst
checkpoint marks 137 existing `#N/A` rows as `In Progress` because the quote
matches BQ while both its status and completion date are blank. Preparation
now applies that rule before producing the Catalyst review: 772 new rows are
selected and 66 existing rows remain unresolved because their quotes are absent
from BQ. In the final manual workbook, 64 of those 66 statuses become
`In Progress` and two become `Cancelled`; those remaining decisions still
require Catalyst review.

Relative to the supplied pre-Catalyst checkpoint, the W38
manual final includes 64 further `In Progress` decisions and seven other edits:
two cancelled statuses, one completion date, two PM achievement approvals, and
two zero FAB-CASH lead times. These require explicit, attributed review decisions;
they are not embedded as hardcoded report rules.

The supplied pre-Catalyst W38 checkpoint is not a complete set of final Catalyst
and PM decisions. Its audit is expected to expose differences, not report a
golden-file pass. No known quote is exempted, and no missing decision is inferred
to make the regression pass.

### W39 pivot review examples

W39's manual Master also changes two `ADJUSTMENT` pivot filters compared with
W38, including four August orders. The default performance-summary policy now
includes all notes for both roles, covering those orders without a W39-specific
override.

For W39, the confirmed adjustment item is
visible in Master `PivotTable16` and `PivotTable20`, while the manual file puts
`W39` at position 4 in `PivotTable14`. Do not reuse these decisions for another
week without review.

### Additional W38 and W39 findings

The W38 legacy job replay changed from 53,592 full-Master review rows to 66 pending rows.

The supplied manual W38 PPT differs from its W38 workbook
at two historical Mobile lead-time points and has several 2025 month labels on
2026 data. Those manual discrepancies are not reproduced.

## Earlier October snapshot validation

These runs describe an earlier engine and do not establish current
whole-workbook parity. See the separate
[historical recalculation runs](#earlier-validation-before-published-fab-cash-preservation)
for the subsequent cross-week tests.

The W40 retry with the original 8 October BQ snapshot confirmed 97 new rows,
54,959 Master rows and 54,464 Mobile rows. With only 67 Catalyst status decisions
replayed as test inputs, all numerical cells in the four pivot/monitoring sheets
match the original manual W40 Master and Mobile files, and all six Mobile PPT
chart series match numerically. This does not make the entire workbooks identical:
one valid FAB-CASH value is blank in manual, and SLIDE GH MEETING retains a
spelling difference and two Mobile static-source rounding/copy differences.
Those differences remain visible in the comparison results.

A fresh local browser run on 19 October 2026 exercised the complete W40 upload,
67 direct Catalyst selections, generation and ZIP download, without mocked API
responses. It used report date `2026-10-08`, reporting month `2026-10`, week 40,
the 8 October BQ export and W39 templates. Catalyst statuses were replayed only
as test inputs from the original manual W40: 66 InProgress and one Cancelled.
The final run after the hidden-total border fix completed in approximately
10 minutes 46 seconds on the test machine; this includes automated review
entry, not real dashboard review time. The ZIP
contained only the Master workbook, Mobile workbook and Mobile PPT. All six
worksheets in each downloaded workbook matched the previously validated W40
values, chart references and content visibility. Review selections survived a
page reload, and desktop and 390-pixel mobile views had no page overflow or
browser errors. Native Excel inspection found no helper formatting differences
across five Master and four Mobile tables, and all six PPT chart series matched
the manual W40 values while preserving template scales. The automated suite
ran 226 tests without failures, with two opt-in tests skipped.
This confirms the tested local workflow, not deployed-server
status or whole-workbook equivalence to every manual sample.

The W38/W39 data regressions no longer need BQ-source overrides. W38 still
needs two external PM approvals to reproduce the final manual achievement values;
both older samples retain stale completion SLA values on a cancelled order that
the generator clears. Native generation was also rerun for both weeks: five of
six PPT chart parts match numerically for each; the remaining historical chart
points differ from the latest pivots. W39 Mobile PIVOT PERFORMANCE matches, while
W39 Master retains explicit adjustment-filter differences and intentional ascending
week ordering instead of the manual's W39-before-W4 placement. Rebuilt static
summaries also expose manual historical values that differ from current pivots.
These are not whole-workbook parity passes. Catalyst and PM decisions replayed from an expected manual file are
test fixtures, not evidence of automatic access to those external facts.

## Cross-week comparison findings

Read-only inspection of the original W39-W41 references found incompatible
historical calculation bases: W39/W40 retain normalized FAB-CASH constants and
values that differ from the supplied holiday calendar, while W41 recalculates
them. In all three samples, thousands of
published CASH-COMPLETE constants instead match FAB-to-completion, while the
confirmed new-row rule is CASH-to-completion. These historical SLA values are
not silently reinterpreted or overwritten. W41 also leaves both derived revenue
columns empty on all newly appended rows even though raw OTC/MRC are populated.
The generator calculates the revenue rather than dropping it to imitate blanks.

Consequently, a single source-consistent calculation cannot be byte-for-byte or
cell-for-cell identical to every unreconciled manual reference. A consistent
historical SLA restatement needs owner approval and a corrected reference; it
must not be hidden in a week-specific rule. Original source files are never
edited during validation. Status-only Catalyst replay fixtures are test inputs,
not evidence that the application can query Catalyst automatically.

### Earlier validation before published FAB-CASH preservation

The updated production prepare/finalize/workbook/PPT functions were rerun with
the original W39, W40, and W41 BQ snapshots and prior-week templates. Only pending
Catalyst statuses were replayed from each original manual reference: 66, 67, and
67 respectively. No PM, BQ-source, pivot, slide, or presentation overrides were
supplied. Results and previews are stored outside the repository at
`D:\SECM\weekly-crossweek-consistency-20261023`.

| Sample | Master rows | Mobile rows | Remaining ALL DATA differences from manual | PPT charts matching manual |
| --- | ---: | ---: | --- | ---: |
| W39 | 54,862 | 54,372 | Historical FAB-CASH: 249 Master / 245 Mobile; one stale cancelled-order SLA and achievement in each. | 5/6 |
| W40 | 54,959 | 54,464 | Historical FAB-CASH: 250 Master / 246 Mobile. | 6/6 |
| W41 | 56,555 | 56,058 | Both revenue fields blank in manual on 1,596 new Master / 1,594 new Mobile rows. | 3/6 |

All generated source-metric checks pass. Each saved workbook's complete ALL DATA
matches its finalizer CSV, numbering is sequential, all 18 PPT charts match
their generated pivot sources and editable embedded workbooks, and all template
images are preserved. Native Excel independently checked 96 representative
NETWORKDAYS values across positive, zero, negative, weekend, and year categories.
No helper-style mismatches were found across 27 helper tables. All 12 slides
were opened and rendered in PowerPoint. Original input SHA256 hashes are unchanged.

The data consistency and native checks are not manual parity passes. Raw cell
comparisons still report historical filter/order and static summary differences.
The W41 revenue diagnostic that completes only a copy of the manual rows in
memory leaves zero ALL DATA differences, but the original reference remains
unchanged and the actual parity audit still fails. `weekly.regression` was also
executed against W41 and correctly exited nonzero for that unresolved difference.
The standard unit suite includes an API test with the real finalizer/rule engine;
only file adapters and native writers are substituted there. Both opt-in W38
reference tests were separately executed and passed, including the test that
expects the incomplete legacy checkpoint to expose differences.

## Earlier summary population and layout validation

Earlier validation reset `ADJUSTMENT` only on `PIVOT PERFORMANCE`. The W46
manual also includes all adjustments on `SLIDE GH MEETING`; current generation
applies that default on both summary sheets. Monitoring and exception filters
remain unchanged. `AVG Total` is rebuilt from the refreshed pivot even when
the manual chart-source table still contains an older total.

The original validation reset numeric FAB-CASH page filters to all finite
values >= 0. The [October 26 revalidation](#cross-report-filter-reconciliation-october-26)
supersedes that behavior: resetting
explicit exclusions changed the manual report population, even when ALL DATA
matched. The writer now preserves per-pivot template exclusions. Layout fitting is bounded to pivot/filter/
helper ranges, preserves wider columns, wraps oversized headers, and preserves
intentionally hidden rows when AutoFit changes header heights.

The W39-W41 validation compares PIVOT PERFORMANCE by pivot name, row label and
column label as well as the strict whole-workbook coordinate comparison. This
avoids classifying reordered weeks as numeric discrepancies. With the supplied
published history preserved, count and achievement cells match all three
reference samples. Revenue matches W39/W40; W41 retains the documented derived
revenue blanks in the reference. FAB-CASH averages still differ where historical
values or reference numeric selections differ from the declared calculation
policy. These are not full manual-parity passes.

The workbook-only patch reuses the verified prepare/finalize CSV datasets and
re-runs the same native writers called by the web API. Independent aggregate
checks read saved pivot filters and recompute totals and displayed period groups
from source rows; these checks do not use manual target values. Native checks
also cover saved ALL DATA, formula/number overflow, hidden rows, helper fill/
bold/borders, editable chart data and rendered tables. Validation files and
previews are outside the repository at
`D:\SECM\weekly-pivot-validation-20261023`, not in the user's report ZIP.

## Published-history validation

W39's original Master demonstrates the reconciliation issue directly: its
`SLIDE GH MEETING!T18` retains 4 while its own `N19` pivot cell contains
2.090909090909091. The static value and its AVG Total also equal the preceding
W38 static table. A consistent generator follows the refreshed pivot rather
than reproducing both contradictory values.

W41 restates old FAB-CASH values without changing the supporting dates. The
current preservation policy does not silently infer that restatement from the
week number. An intentional historical correction must be supplied explicitly;
matching every unreconciled manual cell is not a generation guarantee.

### Validation of the published-history policy

Fresh production prepare/finalize and native Excel/PPT runs are stored outside
the repository at `D:\SECM\weekly-history-validation-20261023`. These results
supersede the [older unconditional-recalculation run](#earlier-validation-before-published-fab-cash-preservation):

| Sample | Remaining ALL DATA differences from manual (Master / Mobile) | PPT charts with matching rounded label values |
| --- | --- | ---: |
| W39 | One cancelled-order CASH-COMPLETE and achievement in each; FAB-CASH matches. | 5/6 |
| W40 | One missing FAB-CASH result in each; generator calculates the missing value. | 6/6 |
| W41 | Historical FAB-CASH restatement: 249 / 245; both revenue columns blank in manual on 1,596 / 1,594 new rows. | 3/6 |

All 2,730 independent pivot aggregates match final data and saved filters, all
180 static-summary values match native GetPivotData, and 127 calculated metric
samples match native NETWORKDAYS with the declared per-column zero policy.
The six saved ALL DATA datasets match their finalizer CSVs with sequential
numbering. All 18 chart caches match generated pivot precision; editable data
matches within floating-point serialization tolerance and all template images
remain unchanged. All 12 slides were rendered in PowerPoint. Static summary
styles now move with period/total rows instead of leaving old footer formatting
on the newly inserted week, without changing the saved summary values.

W40 using the generated W39 baseline and W41 using the generated W40 baseline
produce the same final datasets as using the respective published manual
baselines. Input hashes remain unchanged. Pending Catalyst statuses were
replayed solely for testing; no new automatic Catalyst access is implied.

The standard suite runs 253 tests: 251 pass and two opt-in reference tests are
skipped when their environment variable is absent. The API test exercises the
real finalizer with file adapters/native writers substituted, checks historical
preservation and revenue completion, and asserts that the user ZIP contains
only the named core reports. This is not a full manual-parity claim: declared
filter differences, manual restatements, blank reference revenue and stale
summary/chart values remain explicitly reported.

## M2M validation

The M2M ALL DATA in the supplied W39/W40/W41 files equals the corresponding
manual Master's M2M subset (490 / 495 / 497 rows). This validates the shared-data
contract, not universal manual parity: the historical Master/filter differences
documented above propagate to the M2M report too. Static manual averages may
also be rounded while the generator retains pivot precision. Do not report
these known differences as a fully identical manual-output pass.

Development samples, native outputs, comparisons and rendered previews are kept
outside the repository at `D:\SECM\m2m-development-20261025`.

### M2M Validation Results

The real multipart prepare/review/finalize API flow for W40 produced all five
core reports in the combined ZIP. Catalyst statuses were replayed from the
supplied manual sample solely for this test; no live Catalyst access is implied.
Native Excel/PowerPoint checks cover M2M W40 and W41:

| Sample | M2M rows | Independent pivot aggregates checked | Remaining ALL DATA differences from manual |
| --- | ---: | ---: | --- |
| W40 | 495 | 247, all pass | None |
| W41 | 497 | 248, all pass | Four inherited FAB-CASH values; four calculated revenue values versus manual blanks |

All generated M2M data cells match their finalized Master subset, extra
structural columns stay blank, and all four chart caches agree with editable
embedded data and current pivot precision. All eight generated slides were
rendered in native PowerPoint and inspected. Table/number-overflow checks pass.
The monthly chart's labels were moved above points after visual inspection.

This is not full pivot/manual parity. Strict coordinate comparisons still find
11 / 12 PIVOT PERFORMANCE differences and 3 / 4 SLIDE GH MEETING differences
for W40 / W41 respectively: existing historical/filter policies, rounded static
values, week-label language and refreshed empty results remain distinguishable.
For example, the manual W40 achievement Grand Total helper is 100%, while its
counts are 239 / 275; the generated formula yields 86.91%.

Browser tests cover Mobile/M2M/both selections, conditional required uploads,
actual multipart field names, zero-row review completion, reset behavior and
desktop/mobile layouts (1440px and 390px) with no page overflow or JS errors.
These browser interaction tests stub job responses; the separate W40 API test
uses the real finalizer and native report writers. Standard tests also cover
legacy Mobile requests, core-only downloads and checksum-verified retries.
A native sparse-week test uses the W41 dataset with a later empty reporting
week and verifies successful workbook/PPT output with zero counts/revenue and
blank lead-time chart points, rather than claiming a live W42 data sample.

## Cross-report filter reconciliation (October 26)

The former unconditional nonnegative FAB-CASH filter reset changed the
population of existing template pivots. Numeric validity in ALL DATA is not
the same as inclusion in a report's average. The writer now captures each
pivot's numeric selection before cache refresh, restores it by numeric value,
and follows `IncludeNewItemsInFilter` for newly appearing values. Unfiltered
fields continue to admit new valid values when used as the next template.
Selections are isolated by worksheet and pivot name; explicit reviewed filter
decisions still apply last. No week-specific values or reference totals are
embedded in the writer.

This fixes a generator discrepancy but cannot reconstruct subsequent manual
changes not represented in the inputs. In particular:

- W40 manual Master changes its monthly FAB-CASH selections to include 57, 58
  and 103, previously excluded in W39. The preceding template does not contain
  that later change. These numbers are diagnostic examples, not generator rules.
- W41 manual changes FAB-CASH cells from published constants to NETWORKDAYS,
  changing 249 historical values without changing their supporting dates.
  Preserving published history and recalculating it are distinct policies.
- Both calculated revenue columns are blank on 1,596 new W41 Master rows.
  Eleven sums are nonzero, totaling IDR 3,463,082,558 before pivot filters.
  The generator completes these sums; copying blank values would omit revenue.
- The original Mobile W39 PPT shows FAB-CASH W37 as 3, while its own manual
  pivot is 1.5287878788 (rounded display 2). M2M W41 PPT shows CASH-COMPLETE W41
  as 4 while its own manual pivot is 5. Generated presentations use pivot values.

The revalidation uses previously verified production finalizer CSVs, rebuilds
all three workbook roles and both presentations for W39-W41, compares against
the original manual files, and independently audits saved pivot aggregates and
editable chart values. W39 M2M lacks a previous W38 workbook: its W39 layout is
used with all table data replaced and pivots refreshed. This is a disclosed
layout/data check, not a full previous-week-template replay. W40/W41 M2M use
their actual previous-week templates. All evidence and output files are outside
the repository at `D:\SECM\weekly-parity-20261025`.

### Final Cross-report Validation

All nine workbooks and six presentations were rebuilt with the filter fix.
The numeric comparison below matches pivot name, metric, period and category,
not worksheet coordinates; it does not claim identical entire files.

| Week | Report | PIVOT PERFORMANCE values compared | Values differing from manual | PPT charts matching manual after display rounding |
| --- | --- | ---: | ---: | --- |
| W39 | Master | 756 | 0 | - |
| W39 | Mobile | 250 | 0 | 5 / 6 |
| W39 | M2M | 130 | 0 | 4 / 4 |
| W40 | Master | 796 | 10 | - |
| W40 | Mobile | 271 | 0 | 6 / 6 |
| W40 | M2M | 141 | 0 | 4 / 4 |
| W41 | Master | 808 | 50 | - |
| W41 | Mobile | 271 | 24 | 3 / 6 |
| W41 | M2M | 141 | 6 | 3 / 4 |

W40 Master's ten differences are FAB-CASH averages. W41 differences comprise
40 FAB-CASH and ten revenue aggregates for Master, 14 FAB-CASH and ten revenue
aggregates for Mobile, and six FAB-CASH aggregates for M2M. Their causes are
documented above; these are not unexplained comparison failures or values
silently copied from the target manual reports.

Independent aggregation of the finalized CSVs using the saved native pivot
filters passed all 3,468 checks. All 30 generated chart caches and their
editable embedded Excel values match their generated workbook pivots. Native
Excel checks found no numeric display overflow or formula errors in the audited
tables. All six generated and six manual decks were rendered in PowerPoint for
visual comparison. The original source/reference checksums remain unchanged.

The unit suite ran 269 tests: 267 passed and two optional reference tests were
skipped. The common workbook writer is also used by the web finalizer; this
specific revalidation did not rerun BQ preparation or browser upload end to end.
Support files remain outside the repository and user-facing core-report ZIP.
The external `hasil-validasi.md` and `hasil-analisis.md` summarize the evidence.

## Late FAB reconciliation (November 2)

Snapshot analysis found the affected W42 quote in W39-W41 BQ with blank FAB.
W40/W41 already had its October CASH/completion dates; only W42 supplied FAB
for five real order rows. The new rule derives their eligibility from dates,
not that quote's identity. W42 selects 160 new rows (155 current FAB and five
September FAB with October activity), while 113,681 unrelated older FAB rows
remain excluded. The Catalyst queue remains 70 rows. Neither the shared SLA
calculations nor the previous quote-lookup/status policy is changed.

Regression evidence and native outputs for this change are outside the repository
at `D:\SECM\weekly-carryover-fix-20261102`.

### Reconciliation Validation

Fresh W42 prepare/finalize and native report generation produce 56,715 Master,
56,205 Mobile and 510 M2M rows, matching the manual row counts. All 820 / 271 /
141 PIVOT PERFORMANCE values respectively match the original manual files.
All ten PPT charts match the manual numbers after integer display rounding;
their caches and editable embedded data retain generated pivot precision.
Independent native aggregation passes 1,202 checks with no audited formula
errors or number overflow. W39-W41 Master/Mobile/M2M datasets remain unchanged
from the pre-fix generator baselines, including previously documented manual
differences. No target totals or historical metric overrides were added.

This still does not mean identical entire files. One historical Mobile order
has raw `Cancelled` in the manual but `In Progress` in both derived status
columns; the generator retains consistent `CANCEL`. Some manual static slide
summaries differ from their own pivot values, and month-language/year labels
and rounding remain distinct. These differences are outside late-FAB selection.

The suite runs 279 tests (277 pass, two optional reference tests skipped).
Browser tests cover count zero/five, Catalyst progress, completion and reset
at desktop/mobile widths without a new input or page overflow. Browser job
responses are stubbed; separate real sample replay exercises production
prepare/finalize and native writers. API tests exercise actual selection and
finalization with synthetic data, stubbing only the native writers. Source
checksums are unchanged. The external `hasil-validasi.md` records remaining
manual differences and the scope of each verification.
