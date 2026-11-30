from __future__ import annotations

import time
import uuid
from pathlib import Path
from urllib.parse import quote

from fastapi import HTTPException, Request, UploadFile


def download_url(request: Request, job_id: str, filename: str) -> str:
    return f"/outputs/{job_id}/{quote(filename)}"


async def save_upload_file(upload: UploadFile, destination: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    with destination.open("wb") as handle:
        while chunk := await upload.read(1024 * 1024):
            handle.write(chunk)


def job_input_path(job_dir: Path, input_name: str, filename: str) -> Path:
    """Keep uploaded roles isolated while preserving source filenames."""
    return (job_dir / "input" / input_name / Path(filename).name).resolve()


def now_seconds() -> float:
    return round(time.time(), 3)


def normalize_upload_job_id(job_id: str | None) -> str:
    if not job_id:
        return uuid.uuid4().hex
    try:
        return uuid.UUID(job_id).hex
    except ValueError as exc:
        raise HTTPException(status_code=400, detail="job_id must be a valid UUID.") from exc
