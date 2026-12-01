# Weekly Report Operator Guide

Use `/weekly` to prepare the Master, review unresolved order statuses in
Catalyst, and download the final reports. The app does not query Catalyst for
you. The Master always includes Bulk Service, Mobile, and M2M. Select Mobile,
M2M, or both to control which service workbooks and presentations are included.

## Prepare the inputs

| Web field | What to enter or upload |
| --- | --- |
| **Report date / BQ cutoff** | Date of the BigQuery snapshot used for the report. This is also the report date printed in the presentation. |
| **Reporting month** | Month being reported, which can differ from the BQ cutoff month. |
| **Report week** | Business week number assigned to the report. Use the agreed week, not a week automatically derived from the BQ cutoff. |
| **GCP BQ export CSV** | The BigQuery snapshot for the selected cutoff. |
| **Previous Master old format** | The prior week's published Master workbook with `old format` in its name. |
| **National holiday workbook** | The holiday list used for working-day calculations. |
| **Previous Mobile workbook / weekly PPT** | Both prior-week Mobile templates when Mobile is selected. |
| **Previous M2M workbook / weekly PPT** | Both prior-week M2M templates when M2M is selected. |

For example, W39 used a BQ snapshot on **2 October 2026**, a reporting month of
**September 2026**, and a report week of **39**. These are three separate inputs.
Use the original weekly snapshots and templates; preparation and generation do
not edit the uploaded source workbooks.

## Review Catalyst statuses

1. Click **Prepare Catalyst Review**. The app prepares the Master draft and
   lists the rows that still need a status confirmed in Catalyst.
2. Search the list by quote or customer. Query each listed `quote_num` in
   Catalyst and choose the returned status: **In Progress**, **Complete**, or
   **Cancelled**. Direct entry requires a status for every listed row.
3. To review in Excel instead, use **Download Review CSV**, fill only
   `reviewed_status`, and upload it in **Reviewed CSV or Catalyst workbook**.
   A reviewed Excel workbook with an `ALL DATA` sheet is accepted in the same
   field. Do not change the CSV's row or order identifiers.
4. Click **Generate Weekly Reports**. Review-file submissions can leave statuses
   unresolved. Check the final warning and exceptions instead of assuming that
   a completed generation means every status was confirmed.

The page remembers the job and direct-entry selections in the same browser
while that job remains available. The processing timer excludes time spent
waiting for manual review. Older jobs may show **Refresh Catalyst Review** to
rebuild the review list from their saved inputs without a new upload.

## Check and download the reports

- **Mobile or M2M:** the ZIP contains the Master Excel, the selected service's
  Excel, and its PowerPoint. Selecting **both** produces five files.
- Review warnings and download the exceptions CSV first if you need it.
  Internal audit and review files are not part of the final ZIP. The template's
  Power BI slide content is carried over, not refreshed by the generator.
- Save the final ZIP. After the server sends it in full, the job folder and its
  download link are removed. Review CSV downloads do not close the job. A
  partial or interrupted final download can be retried while the job remains
  available. See [retention and expiration settings](windows-server-public-deployment.md#temporary-web-job-retention).

## Recover from a problem

| Situation | What to do |
| --- | --- |
| The dates or templates are wrong | Use **Start New Weekly Job** and upload the correct inputs. Do not relabel an old snapshot. |
| The review or generation fails but the job is still available | Check the error and exceptions, correct the review if needed, and submit again. The source uploads can be reused. |
| The job is no longer available | Start a new job. Downloaded or expired jobs cannot be resumed. |
| The server restarts during active generation | Start a new job if the active run was interrupted. The server does not automatically resume that run. |

See the [technical reference](weekly-report-development.md) for business rules
and the [validation history](weekly-validation-history.md) for sample replays
and their limitations.
