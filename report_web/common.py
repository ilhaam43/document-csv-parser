from __future__ import annotations

import os
import time
import uuid
from pathlib import Path
from tempfile import NamedTemporaryFile
from urllib.parse import quote

from fastapi import HTTPException, Request, UploadFile
from fastapi.concurrency import run_in_threadpool

from daily_input_validation import InputValidationError
from .uploads import CHUNK, MAX_UPLOAD_BYTES, validate_upload


PROCESSING_ERROR = "Report processing failed. Check the inputs or contact support with the job ID."


class UploadSizeError(InputValidationError):
    """The individual file exceeds the web upload budget."""


def upload_error(exc: Exception) -> HTTPException:
    return HTTPException(413 if isinstance(exc, UploadSizeError) else 400, detail=public_error(exc))


def public_error(exc: Exception) -> str:
    """Only explicit input validation messages may cross the HTTP boundary."""
    return str(exc) if isinstance(exc, InputValidationError) else PROCESSING_ERROR


def download_url(request: Request, job_id: str, filename: str) -> str:
    return f"/outputs/{job_id}/{quote(filename)}"


async def save_upload_file(upload: UploadFile, destination: Path) -> None:
    await run_in_threadpool(_save_checked, upload, destination)


def _save_checked(upload: UploadFile, destination: Path) -> None:
    reserved = (
        os.path.isreserved(destination.name)
        if hasattr(os.path, "isreserved")
        else destination.is_reserved()
    )
    if ":" in destination.name or "\\" in destination.name or reserved:
        raise InputValidationError("Invalid filename.")
    destination.parent.mkdir(parents=True, exist_ok=True)
    handle = NamedTemporaryFile(dir=destination.parent, suffix=destination.suffix, delete=False)
    temporary = Path(handle.name)
    try:
        with handle:
            while chunk := upload.file.read(CHUNK):
                if handle.tell() + len(chunk) > MAX_UPLOAD_BYTES:
                    raise UploadSizeError("Upload exceeds 300 MiB per file.")
                handle.write(chunk)
        validate_upload(temporary, destination.name)
        temporary.replace(destination)
    finally:
        temporary.unlink(missing_ok=True)


def job_input_path(job_dir: Path, input_name: str, filename: str) -> Path:
    """Keep uploaded roles isolated while preserving source filenames."""
    return (job_dir / "input" / input_name / Path(filename).name).resolve()


def now_seconds() -> float:
    return round(time.time(), 3)


def normalize_upload_job_id(request: Request, job_id: str | None) -> str:
    if not job_id:
        return uuid.uuid4().hex
    try:
        normalized = uuid.UUID(job_id).hex
    except ValueError as exc:
        raise HTTPException(status_code=400, detail="job_id must be a valid UUID.") from exc
    request.app.state.reservations.consume(normalized, request.state.operator)
    return normalized
