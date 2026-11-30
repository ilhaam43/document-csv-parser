# Repository Instructions

- Read [the repository map](docs/project-structure.md) and the affected report
  guide before editing. Keep report business rules in the report guide.
- Keep URL paths, upload field names, CLI commands, output names, and runtime
  directories compatible. Do not change pivot defaults, calculations, or
  workbook presentation as part of a structural refactor.
- Windows Excel automation must continue to use the shared process lock and
  existing stage runner. Do not add a parallel COM path.
- Report 4's web form is for IDE List exports. Preserve the legacy Dashboard
  and Collabs path in the API and CLI unless explicitly asked to retire it.
- Run the checks in the repository map. For changes affecting workbook output,
  run the relevant generators on Windows with the same inputs before and
  after. Compare values, formulas, pivot sources/filters/totals, and formatting.
  Distinguish approved manual differences from regressions; do not hardcode
  values to match one sample.
- Keep credentials, source reports, and generated artifacts out of Git. Use
  synthetic fixtures for new automated tests. Do not send emails during tests.
- Keep behavior fixes and structural changes separate so each can be reviewed
  and reverted independently.
