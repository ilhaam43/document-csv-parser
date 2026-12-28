# Docker and Portable API

Build the image:

```powershell
docker build -t csv-to-excel .
```

Convert one file:

```powershell
docker run --rm `
  -v "${PWD}:/data" `
  -v "${PWD}\vlookup-yesterday:/app/vlookup-yesterday:ro" `
  csv-to-excel python /app/csv_to_excel.py /data/input-today/report.csv -o /data/output-today/report.xlsx --skip-template-refresh
```

Convert a folder:

```powershell
docker run --rm `
  -v "${PWD}:/data" `
  -v "${PWD}\vlookup-yesterday:/app/vlookup-yesterday:ro" `
  csv-to-excel python /app/csv_to_excel.py /data/input-today -o /data/output-today --skip-template-refresh
```

Combine a folder into one workbook:

```powershell
docker run --rm `
  -v "${PWD}:/data" `
  -v "${PWD}\vlookup-yesterday:/app/vlookup-yesterday:ro" `
  csv-to-excel python /app/csv_to_excel.py /data/input-today -o /data/output-today/combined.xlsx --combine
```

## Run API With Docker Compose

Start the FastAPI service:

```powershell
docker compose up --build
```

Set [report access](windows-server-public-deployment.md#report-access)
before starting Compose. The host port is loopback only. Use an approved
HTTPS reverse proxy with `FORWARDED_ALLOW_IPS` set to its exact trusted peer
address as seen by the container, never a wildcard. Preserve Host, forward
Authorization, and overwrite forwarded headers. Plain HTTP via a Docker bridge
is not direct loopback. Use CLI examples above for file paths.

Upload one raw CSV plus yesterday's cleaned Excel workbook and receive a JSON success response:

```powershell
curl.exe --user operator -X POST https://<approved-host>/convert/upload `
  -F "raw_data=@.\input-today\report.csv;type=text/csv" `
  -F "yesterday_cleaned_data=@.\vlookup-yesterday\Daily Tracking 23 April 2026.xlsx;type=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" `
  -F "refresh_template=false"
```

The response includes a `download_url` field with a relative URL for the generated workbook.

Linux containers cannot run native Excel COM refresh. Use the portable Report 1 flow in Docker and the [Windows deployment](windows-server-public-deployment.md) for workflows requiring native Excel. Use `--skip-template-refresh` for portable CLI output:

```powershell
python csv_to_excel.py .\input-today -o .\output-today --skip-template-refresh
```
