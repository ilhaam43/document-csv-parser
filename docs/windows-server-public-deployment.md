# Windows Server Public Deployment

This deploys the FastAPI app natively on Windows Server, runs it as a background Windows service with NSSM, and exposes it at:

```text
http://<PUBLIC_SERVER_IP>:8000
```

The app is intentionally open with no login for this first deployment. Anyone who can reach the URL can use the upload pages.

## Prerequisites

Install these on the Windows Server first:

- Python 3.12 x64, available as `python` in PowerShell
- Git
- Microsoft Excel, if the report flow needs Excel COM automation
- NSSM, available as `nssm.exe` in `PATH` or from a known full path
- Microsoft Visual C++ runtime, if any Python package requires it

Also confirm the hosting provider firewall, router, or security group allows inbound TCP `8000`. The Windows Firewall rule alone is not enough if the provider blocks the port.

## Prepare The App Directory

Use a stable path for the service:

```powershell
New-Item -ItemType Directory -Force C:\Apps | Out-Null
cd C:\Apps
git clone <REPO_URL> document-csv-parser
cd C:\Apps\document-csv-parser
```

If the code is already copied to the server, place it at:

```text
C:\Apps\document-csv-parser
```

Keep `templates` and `static` inside this directory. The web pages depend on those folders.

## Optional Local Preflight

Before installing the service, you can run the app directly from the server console:

```powershell
cd C:\Apps\document-csv-parser
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
.\.venv\Scripts\python.exe -m uvicorn app:app --host 0.0.0.0 --port 8000 --workers 1
```

In another PowerShell window on the server:

```powershell
Invoke-RestMethod http://localhost:8000/health
```

Stop the preflight server with `Ctrl+C` before installing or starting the Windows service.

## Install Or Update The Windows Service

Open PowerShell as Administrator, then run:

```powershell
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope Process

.\deployment\windows\Install-DocumentCsvParserService.ps1 `
  -AppPath C:\Apps\document-csv-parser `
  -ServiceName document-csv-parser `
  -Port 8000 `
  -NssmPath nssm.exe
```

If NSSM is not in `PATH`, pass the full path:

```powershell
.\deployment\windows\Install-DocumentCsvParserService.ps1 `
  -AppPath C:\Apps\document-csv-parser `
  -NssmPath C:\Tools\nssm\nssm.exe
```

Recommended for public use: run the service under a dedicated local user. Create the user, grant it modify access to the app folder, then pass the account to the installer:

```powershell
$servicePassword = Read-Host "Service account password" -AsSecureString
New-LocalUser `
  -Name svc-doc-csv-parser `
  -Password $servicePassword `
  -PasswordNeverExpires

icacls C:\Apps\document-csv-parser /grant "svc-doc-csv-parser:(OI)(CI)M"

.\deployment\windows\Install-DocumentCsvParserService.ps1 `
  -AppPath C:\Apps\document-csv-parser `
  -ServiceAccount ".\svc-doc-csv-parser" `
  -ServicePassword $servicePassword
```

The install script:

- creates `.venv`
- installs `requirements.txt`
- creates runtime folders: `input-today`, `output-today`, `output-outgoing`, `output-iphone`, `vlookup-yesterday`, and `logs`
- opens Windows Firewall inbound TCP `8000`
- installs or updates the NSSM service named `document-csv-parser`
- configures service stdout/stderr logs in `logs`
- sets the service to restart on failure and start automatically
- starts the service and checks `http://localhost:8000/health`

The service intentionally uses one Uvicorn worker. Excel automation jobs are queued and serialized, and the current job status store is in process memory. Increasing the worker count can split a submitted job and its status polling across different processes.

## Excel Automation Deployment Rules

The report generators automate the desktop Microsoft Excel application. Keep these rules in place on every deployment:

- Run the app from a stable local directory such as `C:\Apps\document-csv-parser`, not a network share or synced folder.
- Run the service under one dedicated Windows user that has Excel installed, activated, and permission to modify the application directory.
- If the service still runs as `LocalSystem`, ensure both Excel service-profile desktop folders exist: `C:\Windows\System32\config\systemprofile\Desktop` and `C:\Windows\SysWOW64\config\systemprofile\Desktop`.
- Keep Uvicorn at `--workers 1`. The app already queues Excel work and also uses a cross-process lock.
- Do not open generated workbooks manually from the server's runtime directories while a report is running.
- Ensure the service user has modify access to `output-today`, `output-outgoing`, `output-iphone`, `output-ide`, and the Windows temporary directory.

After deploying this Excel-isolation update for the first time, clear Excel processes left by the previous app version before restarting the service:

```powershell
Stop-Service document-csv-parser
Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Service document-csv-parser
```

This one-time cleanup is only for the deployment transition. The application now gives every upload a unique job directory, runs each generator in an isolated Python process, validates the complete XLSX container, and atomically publishes the result.

To update service settings without reinstalling Python packages:

```powershell
.\deployment\windows\Install-DocumentCsvParserService.ps1 `
  -AppPath C:\Apps\document-csv-parser `
  -SkipPackageInstall
```

## Temporary Web Job Retention

Daily Reports 1-4 and Pipeline write temporary jobs to `output-today/api`.
Weekly uses `generated/weekly/api-jobs`. A full final response sent by the
application deletes the entire job directory, including uploads and work files.
A review CSV, a `HEAD` request, an HTTP range request, or an interrupted transfer
does not consume the final result. This does not verify that the user's device
wrote the result to disk. Report links are single-use after a completed download;
save the result before leaving the workflow.
If a reverse proxy buffers the download, the app only observes delivery to the
proxy. Disable response buffering for report downloads where supported and test
an interrupted transfer through the production proxy before rollout.

| Environment variable | Default | Applies to |
| --- | ---: | --- |
| `SECM_JOB_READY_SECONDS` | `86400` | Generated results not fully downloaded |
| `SECM_JOB_REVIEW_SECONDS` | `259200` | Weekly waiting for review or retryable review failures |
| `SECM_JOB_FAILED_SECONDS` | `3600` | Terminal failures |
| `SECM_JOB_ORPHAN_SECONDS` | `3600` | Interrupted jobs whose web process and stage worker are no longer running |
| `SECM_JOB_SWEEP_SECONDS` | `900` | Cleanup retry and expiration check interval |

Use positive integer seconds. Restart the app after changing its service
environment. The sweeper also runs at startup and only expires tracked jobs. It
skips active work and file responses. If Windows cannot remove a job because
files are open, the next sweep retries it. Expiration and retry can lag by a
sweep interval. Keep one app worker per job root; do not share these job roots
across independent service instances.

Before rolling out, check job age and disk usage on staging. Inventory folders
from older deployments without deleting or migrating them:

```powershell
.\.venv\Scripts\python.exe -m report_web.retention --list-legacy
```

Only remove listed legacy jobs after confirming they are no longer required.
Successful final downloads still consume legacy jobs on demand. CLI outputs,
shared templates, email files and screenshots are outside this policy. Exclude
temporary job roots from routine backups if permitted by the organization's
backup policy; this application does not remove VPS snapshots or proxy caches.

## Verify Locally

From the server:

```powershell
Invoke-RestMethod http://localhost:8000/health

.\deployment\windows\Test-DocumentCsvParserDeployment.ps1 `
  -BaseUrl http://localhost:8000
```

Expected health response:

```json
{"status":"ok"}
```

## Verify Public Access

From another machine:

```powershell
Invoke-RestMethod http://<PUBLIC_SERVER_IP>:8000/health
```

Then open these pages in a browser:

```text
http://<PUBLIC_SERVER_IP>:8000/report-1
http://<PUBLIC_SERVER_IP>:8000/report-2
http://<PUBLIC_SERVER_IP>:8000/report-3
```

You can also run:

```powershell
.\deployment\windows\Test-DocumentCsvParserDeployment.ps1 `
  -BaseUrl http://<PUBLIC_SERVER_IP>:8000
```

## Service Operations

```powershell
Get-Service document-csv-parser
Restart-Service document-csv-parser
Stop-Service document-csv-parser
Start-Service document-csv-parser
```

For a fuller status check:

```powershell
.\deployment\windows\Get-DocumentCsvParserStatus.ps1 `
  -AppPath C:\Apps\document-csv-parser `
  -BaseUrl http://localhost:8000
```

Logs are written to:

```text
C:\Apps\document-csv-parser\logs\service-out.log
C:\Apps\document-csv-parser\logs\service-error.log
```

If you did not pass `-ServiceAccount`, NSSM defaults to the LocalSystem account. For public use, change the service to a dedicated local user; do not run the service as Administrator.

To remove the Windows service while leaving the application files and generated outputs in place:

```powershell
.\deployment\windows\Remove-DocumentCsvParserService.ps1 `
  -ServiceName document-csv-parser `
  -NssmPath nssm.exe
```

To remove the service and the Windows Firewall rule:

```powershell
.\deployment\windows\Remove-DocumentCsvParserService.ps1 `
  -ServiceName document-csv-parser `
  -NssmPath nssm.exe `
  -RemoveFirewallRule
```

## Upload Workflow Test

After the pages load, run an end-to-end upload test in the browser:

1. Open `/report-1`, upload the raw CSV and yesterday cleaned workbook, then confirm a download link is returned.
2. Open `/report-2`, upload the tracking workbook, log update CSV, and previous ongoing workbook, then confirm a download link is returned.
3. Open `/report-3`, upload the tracking workbook and previous iPhone workbook, then confirm a download link is returned.
4. Open a returned download link from a different public machine.
5. Restart Windows Server and confirm the service starts automatically.

## Security Notes

This deployment exposes the app by raw public IP with no HTTPS and no authentication.

Minimum hardening before public use:

- Keep Windows Server patched.
- Run the service under a dedicated Windows user instead of Administrator.
- Monitor disk usage in the output folders.
- Keep uploaded reference workbooks and generated outputs out of source control.
- Limit upload size at a proxy or network layer if possible.

Recommended later upgrade:

- Put IIS or another reverse proxy in front of Uvicorn.
- Add HTTPS with a real domain name.
- Add authentication before sharing the URL broadly.

## Public Email Screenshots

Email Reports 1-4 publish JPG captures under
`screenshots/YYYY-MM-DD/HHMMSSffffff` and serve them from
`https://auto-report-secm.lintasarta.dev/screenshots/YYYY-MM-DD/HHMMSSffffff/fileN.jpg`.
The default local directory is `<application-root>\\screenshots`. Override it with
`SCREENSHOT_ROOT` when the reverse proxy maps `/screenshots` to another directory,
or override the public prefix with `SCREENSHOT_BASE_URL`.
Override the timestamp directory format with `SCREENSHOT_TIMESTAMP_FORMAT`.

The server does not call the VPN-only SMTP API. Download
`/tools/local_send_report_email.py` to a VPN-connected local computer and run:

```powershell
python .\local_send_report_email.py `
  --report 1 `
  --workbook "C:\Reports\Daily Tracking.xlsx" `
  --to "recipient@example.com"
```

Use `--smtp-cookie "ci_session=..."` only when the SMTP endpoint requires the
session cookie. Use `--prepare-only` to publish and verify screenshots without
sending an email.
