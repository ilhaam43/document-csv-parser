# Decision Record

Use **Accepted** for a standing choice and **Proposed** for a design still
subject to validation. A decision does not by itself authorize implementation.

| ID | Status | Decision, rationale, and consequences |
| --- | --- | --- |
| D-01 | Accepted | Keep Report 4 separate from Daily Pipeline. Combining the UI was discussed and declined; their inputs are independent and separate jobs keep failures and retries clear. Keep the shared Excel lock rather than running COM stages concurrently on one server. |
| D-02 | Accepted | Keep the new IDE List web form at two Excel inputs. Revenue comes from the List, so do not expose GCP/Collabs in that form. Retain legacy Dashboard/Collabs API/CLI compatibility rather than removing the backend for a UI simplification. |
| D-03 | Accepted | Temporary web files are cleaned after final response delivery or expiry. Keep draft/review downloads and partial transfers from consuming the result. A proxy can acknowledge delivery without proof the file reached the browser; see the deployment guide. Do not change retention without approval. |
| D-04 | Accepted | Keep Weekly business rules in its technical guide and per-sample exceptions in validation history. Catalyst statuses and PM overrides must come from the applicable review; do not infer approvals or make sample-specific calculations to force parity. |
| D-05 | Accepted scope; implementation pending | For Daily automation, use direct backend, read-only BigQuery access for approved sources. Manual export-to-folder was rejected as the target workflow. A Python client is preferred over hand-written REST; it does not bypass permissions. Use an approved application identity for unattended runs and keep one-time IAM setup separate from routine operation. |
| D-06 | Proposed | Resolve one approved set of three prior-date workbooks for Daily, Ongoing and iPhone. A rerun keeps its prior-date baseline, not an earlier attempt's same-day output. Publish the next reference set only after all reports succeed and validation/approval requirements are met. Do not reuse ephemeral download folders as durable storage. Confirm where approved workbooks live, retention, and whether users edit them before finalization. |
| D-07 | Accepted | Require individual random-token HTTP Basic over HTTPS outside loopback, before routing or body parsing. Browser reuse keeps same-origin upload, polling and downloads compatible without embedding a shared key. Retire HTTP server paths instead of maintaining path filters: local operators retain CLI conversion. All operators are one trust group; see the [deployment guide](../windows-server-public-deployment.md#report-access). |
| D-08 | Accepted locally | Validate uploaded content before promoting it, not just extensions. Reserve optional client-visible job IDs on the server so browsers can monitor slow submissions without choosing arbitrary IDs. Reservations expire on restart; deploy frontend and backend together. See [limits](../windows-server-public-deployment.md#request-limits-and-incident-checks). |

Rate limits are per worker because Excel and job state require one worker.
Keep read and write budgets separate so polling continues after excess uploads.
Expose curated input validation only; internal diagnostics belong in restricted
logs, not API responses or persisted job errors.

Detailed report decisions already recorded in [Daily](../daily-reports.md),
[IDE List](../ide-list-format.md), and [Weekly](../weekly-report-development.md)
guides remain there. Add a decision here only when it affects scope,
architecture, compatibility, or ongoing operating policy.
