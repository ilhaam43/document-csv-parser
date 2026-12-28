# Open Work

Priority is relative to the relevant workstream, not authorization to start.
Move completed items to [PROGRESS](PROGRESS.md); keep blockers explicit.

| Priority | Status | Work / Completion Criteria |
| --- | --- | --- |
| P0 | Pending rollout | Deploy the upload and reservation follow-up separately from W51. Confirm matching static assets, Office policy, isolated account and email gateway controls. Baseline 77dd646 alone lacks this follow-up. |
| P0 | Pending operator rollout | Provision individual API credentials and approved recipients; verify TLS proxy, client IP forwarding, rate limits, alerting, firewall, segmentation and Windows service identity. Run deployment checks, browser upload/generate/download UAT and authorized VA retest before closure. |
| P1 | Blocked on source access and confirmation | Daily BigQuery: confirm a query project and approved read identity. Validate the DataOrder column mapping, data types, IDs and report-driving values against the same BEDUL snapshot. Dec 7 is a comparison candidate, not a confirmed partition rule. Confirm cutoff/timezone and readiness with the data owner. |
| P1 | Blocked on upstream source | Identify a status history source for LogUpdateStatusOrderSD with the expected quote and status start-date semantics. A snapshot status or `load_dt` is not a substitute. Validate against the corresponding BEDUL export. |
| P1 | Needs decision | Confirm how the three approved Daily references are stored, versioned and selected, including any manual edits or approvals. Agree on retention, initial reference set, reruns and failure behavior. No durable reference store is implemented. |
| P2 | Deferred until input contracts are validated | Build and test backend acquisition with the existing Report 1-3 generator. Only after parity and operational validation, enable a schedule. Keep existing manual interfaces compatible. |
| P2 | Monitor on recurrence | Download timeouts: verify the exact job, browser result and proxy/app logs. Test an interrupted transfer through the production proxy before proposing any behavior change. |
| P3 | Deferred | Improve misleading progress labels or missing-job recovery if requested. Do not conflate display estimates with worker stages, or change Excel concurrency to fix the UI. |
| P3 | Deferred | Archive old local job and test artifacts only with approval. Keep compatible paths and active inputs. The tracked example workbook remains a legacy Ongoing fallback, not a deletion candidate without a tested replacement. |
