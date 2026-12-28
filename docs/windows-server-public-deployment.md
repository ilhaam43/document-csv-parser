# Windows Server Public Deployment

Panduan operasional Indonesia: [setup multi-user, redeploy dan UAT](devops-secm-id.md).

Publish only through an approved HTTPS proxy on this host. Do not expose Uvicorn.

## Report Access

Before starting the web app, provision a unique random token per operator.
Example for one local session in a private PowerShell terminal with Python installed:

```powershell
$account = python -c "import secrets,hashlib,json; t=secrets.token_urlsafe(32); print(json.dumps(dict(token=t,digest=hashlib.sha256(t.encode()).hexdigest())))" | ConvertFrom-Json
$env:SECM_API_USERS = @{operator=$account.digest} | ConvertTo-Json -Compress
$account.token # transfer once via approved password manager, never into logs
Remove-Variable account
```

Use username `operator` and the generated token as the browser Basic password.
For production use individual usernames and merge their fingerprints into
one JSON object (the example replaces the whole map). Never hash human passwords.
Keep only the fingerprint map in the service's protected environment, not in Git.
A shell variable does not configure NSSM: provision `SECM_API_USERS` for the
service or scheduled task via the approved deployment secret manager. Restart
after adding, rotating or removing an account; drain jobs first. Missing or
invalid configuration returns 503. No anonymous fallback. Use a dedicated
browser profile; Basic credentials can persist until the browser exits.

All accounts belong to one trusted reporting team. Authentication does not
provide per-owner isolation of shared job links. Use an approved identity
gateway for organizational MFA and restrict network access to the team.
Only local GET /health can omit login. The browser reuses login for same-origin
uploads, polls and downloads. Programmatic callers must authenticate each request.
HTTP `/convert/path` and interactive API docs are retired. For trusted local
file conversion use `python csv_to_excel.py` (see [CLI examples](docker.md)).

## Prerequisites

Install these on the Windows Server first:

- Python 3.12 x64, available as `python` in PowerShell
- Git
- Microsoft Excel, if the report flow needs Excel COM automation
- NSSM, available as `nssm.exe` in `PATH` or from a known full path
- Microsoft Visual C++ runtime, if any Python package requires it

Allow inbound HTTPS only from approved networks. Remove any previous direct
TCP 8000 firewall/security group rules after confirming proxy connectivity.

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
.\.venv\Scripts\python.exe -m uvicorn app:app --host 127.0.0.1 --port 8000 --workers 1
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
- binds to loopback only; does not open a firewall rule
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

Configure IIS to preserve the approved Host, forward Authorization and Basic
challenges, replace forwarded headers (including X-Forwarded-Proto: https),
and proxy **all** paths, including downloads and screenshots. Do not map any
application directory directly in IIS. Disable caching, redact credentials in
logs, enforce rate and upload limits and allow long report transfers.
Only trust the local proxy. Do not enable Basic over plaintext HTTP.

### Request limits and incident checks

Deploy backend (including report_web/uploads.py), templates and static files
as one release. Reload old tabs. Clients can omit job_id for a new upload
or POST /api/job-reservations and submit the returned ID once under the same
account within 30 minutes. A restart clears reservations. On 409 check job
status before resubmitting. This does not isolate downloads between operators.

Forward Content-Length for uploads, not chunked bodies. Enforce at most
512 MiB per request including multipart overhead at the proxy. App limits:
300 MiB per file, 1 GiB expanded and 10,000 entries per Office package.
Use plain CSV without NUL bytes and macro-free Excel/PowerPoint files.
Macro-enabled packages, ActiveX, DTD and detected DDE links are rejected.
Test representative large Weekly submissions through the proxy before rollout.

Preflight is not a sandbox or antivirus. Verify isolated low-privilege service
identity (not LocalSystem), network segmentation, Office macro/DDE policies,
malware scanning and relay restrictions with DevOps. Verify the proxy hides
server version headers. Retest Office automation under the actual service account.

The single worker keeps rolling 60-second windows in memory. Per source IP:
120 anonymous challenges and 10 failed credentials. The latter temporarily
blocks even valid logins from that IP. **Verify IIS overwrites X-Forwarded-For
with the actual client address**, or all operators may share one limit.
Per operator: 300 reads (including polls), 30 writes, at most 10 email
preparations within those writes. On 429 wait for Retry-After in seconds;
check job status before retrying a submission. Counters reset on restart.
Apply complementary shared limits at the proxy, particularly before buffering
large uploads. Do not add workers to scale the local counters.

Collect INFO logs for uvicorn.error.report_web.auth (preparation attempts, not SMTP delivery)
and WARN for uvicorn.error.report_web.limits. Restrict access to application logs and
configure alerting for repeated limits and unusual delivery at the gateway.
Check generic responses and server logs separately. Do not submit raw logs,
screen captures, usernames or credentials as public retest evidence.

Run `Test-DocumentCsvParserDeployment.ps1 -BaseUrl https://<approved-host>`
from an approved client. Expect 401 challenges, not anonymous pages. Confirm
the logged-in UI works before switching traffic. Recheck existing services'
launch parameters; updating source alone does not change NSSM configuration.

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
4. Check Report 4, Pipeline and Weekly through review. Check that anonymous
   access fails before downloading with the signed-in browser.
5. Restart Windows Server and confirm the service starts automatically.

## Protected Email Screenshots

Set `SECM_EMAIL_RECIPIENTS` to a comma-separated list of approved exact recipient
addresses; missing means preparation is disabled. Enforce delivery policy on
the SMTP gateway too. Set `SCREENSHOT_BASE_URL` to the same HTTPS origin plus
`/screenshots`. Keep `SCREENSHOT_ROOT` private. Email clients without login
may not render linked images; verify attachments with a test recipient.
The local sender prompts for username/token or accepts client-only
`SECM_API_USER` and `SECM_API_TOKEN` from a secret manager. Do not put tokens
in CLI arguments. Download the updated sender after upgrading.

The server does not call the VPN-only SMTP API. Download
`/tools/local_send_report_email.py` to a VPN-connected local computer and run:

```powershell
python .\local_send_report_email.py `
  --report 1 `
  --workbook "C:\Reports\Daily Tracking.xlsx" `
  --to "recipient@example.com"
```

Use the client environment variable `SMTP_API_COOKIE` only when required.
Use `--prepare-only` to verify screenshot preparation without delivery.
