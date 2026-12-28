# SECM Report Generator

Generate Daily Tracking, Ongoing, iPhone, IDE, and Weekly reports from source
exports and reference workbooks. The web app uses the same generators as the
standalone commands.

## Start Locally

For Windows service upgrades see [Runbook DevOps SECM (Bahasa Indonesia)](docs/devops-secm-id.md).

Use Python 3.12 and, for native workbook refresh, Windows with Microsoft Excel.
Provision [report access](docs/windows-server-public-deployment.md#report-access)
first (required even for local uploads). Then run from the repository root:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m uvicorn app:app --host 127.0.0.1 --port 8000
```

Open [the web app](http://127.0.0.1:8000/). See the
[Windows deployment guide](docs/windows-server-public-deployment.md) for the
server, or [Docker and Portable API](docs/docker.md) for the non-COM workflow.

## Report Guides

| Report | Page | Guide |
| --- | --- | --- |
| Daily Tracking | `/report-1` | [Daily Reports](docs/daily-reports.md) |
| Ongoing Tracking | `/report-2` | [Daily Reports](docs/daily-reports.md) |
| iPhone Tracking | `/report-3` | [Daily Reports](docs/daily-reports.md) |
| IDE Tracking | `/report-4` | [IDE List](docs/ide-list-format.md), [legacy IDE Dashboard](docs/ide-dashboard-legacy.md) |
| Daily Pipeline | `/pipeline` | [Daily Pipeline](docs/daily-reports.md#run-full-daily-pipeline) |
| Weekly | `/weekly` | [Operator guide](docs/weekly-operator-guide.md), [technical reference](docs/weekly-report-development.md) |

## Development

After installing `requirements-dev.txt` in the virtual environment, run
`python -m unittest discover -s tests`.

See the [repository map](docs/project-structure.md) for entry points,
code ownership, and verification. [AGENTS.md](AGENTS.md) records the guardrails
for maintaining report behavior. For work continued across chats or agents,
start with the [project handoff](docs/ai-context/HANDOFF.md).
