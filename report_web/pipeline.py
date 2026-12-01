"""Daily Pipeline web routes and ordered workbook generation."""

from __future__ import annotations

import logging
import threading
import time
import uuid
import zipfile
from asyncio import CancelledError
from collections.abc import Callable
from concurrent.futures import ThreadPoolExecutor
from contextlib import AbstractContextManager
from pathlib import Path
from typing import NamedTuple

from fastapi import APIRouter, File, Form, HTTPException, Request, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse

from csv_to_excel import output_filename_from_csv_path
from csv_to_excel_on_going import (
    output_filename_for_tracking as ongoing_output_filename_for_tracking,
)
from daily_input_validation import InputValidationError, validate_pipeline_inputs
from generate_iphone_tracking import default_output_path as iphone_default_output_path
from pipeline_stage_runner import run_daily_stage, run_iphone_stage, run_ongoing_stage

from . import report_1, report_2, report_3
from .common import (
    download_url,
    job_input_path,
    normalize_upload_job_id,
    now_seconds,
    save_upload_file,
)
from .retention import finish_daily_job


logger = logging.getLogger(__name__)
PIPELINE_JOBS: dict[str, dict[str, object]] = {}
PIPELINE_JOBS_LOCK = threading.Lock()
PIPELINE_EXECUTOR = ThreadPoolExecutor(max_workers=1, thread_name_prefix="pipeline")
PIPELINE_EXCEL_TIMEOUT_SECONDS = 60 * 60


def set_pipeline_job(job_id: str, **updates: object) -> None:
    with PIPELINE_JOBS_LOCK:
        job = PIPELINE_JOBS.get(job_id)
        if not job:
            return
        job.update(updates)
        job["updated_at"] = now_seconds()
        finish_daily_job(job_id, updates.get("status"))


def _get_pipeline_job(job_id: str) -> dict[str, object] | None:
    with PIPELINE_JOBS_LOCK:
        job = PIPELINE_JOBS.get(job_id)
        return dict(job) if job else None


class _PipelineUpload(NamedTuple):
    field: str
    role: str
    file: UploadFile
    filename: str


def _validate_uploads(
    raw_data: UploadFile,
    yesterday_cleaned_data: UploadFile,
    log_update_status: UploadFile,
    previous_ongoing_workbook: UploadFile,
    previous_iphone_workbook: UploadFile,
) -> tuple[_PipelineUpload, ...]:
    files = (
        ("raw_data", "raw-data", raw_data, ".csv"),
        ("yesterday_cleaned_data", "daily-reference", yesterday_cleaned_data, ".xlsx"),
        ("log_update_status", "log-update", log_update_status, ".csv"),
        ("previous_ongoing_workbook", "ongoing-reference", previous_ongoing_workbook, ".xlsx"),
        ("previous_iphone_workbook", "iphone-reference", previous_iphone_workbook, ".xlsx"),
    )
    uploads = []
    for field, role, file, suffix in files:
        filename = file.filename
        if not filename or not filename.lower().endswith(suffix):
            raise HTTPException(status_code=400, detail=f"{field} must be a {suffix} file.")
        uploads.append(_PipelineUpload(field, role, file, filename))
    return tuple(uploads)


def _pipeline_input_paths(job_dir: Path, uploads: tuple[_PipelineUpload, ...]) -> tuple[Path, ...]:
    job_dir.mkdir(parents=True, exist_ok=True)
    return tuple(job_input_path(job_dir, upload.role, upload.filename) for upload in uploads)


async def _save_and_validate_inputs(
    uploads: tuple[_PipelineUpload, ...], input_paths: tuple[Path, ...], refresh_template: bool
) -> None:
    for upload, path in zip(uploads, input_paths, strict=True):
        await save_upload_file(upload.file, path)
    await run_in_threadpool(validate_pipeline_inputs, *input_paths, refresh_template)


def _write_pipeline_zip(zip_path: Path, output_files: list[str]) -> None:
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for file in output_files:
            path = Path(file)
            archive.write(path, arcname=path.name)


def create_router(
    *,
    frontend_page: Callable[[str], FileResponse],
    job_directory: Callable[[str], Path],
    locked_excel: Callable[[int], AbstractContextManager[None]],
    run_with_excel_watchdog: Callable[..., dict[str, object] | None],
) -> APIRouter:
    router = APIRouter()

    def _run_pipeline_conversion(
        data_order_csv_path: Path,
        daily_reference_workbook_path: Path,
        log_csv_path: Path,
        previous_ongoing_workbook_path: Path,
        previous_iphone_workbook_path: Path,
        output_dir: Path,
        refresh_template: bool,
        ongoing_with_pivot: bool,
    ) -> dict[str, object]:
        started = time.perf_counter()
        output_dir.mkdir(parents=True, exist_ok=True)

        daily_output_path = (
            output_dir / output_filename_from_csv_path(data_order_csv_path)
        ).resolve()
        ongoing_output_path = (
            output_dir / ongoing_output_filename_for_tracking(daily_output_path)
        ).resolve()
        iphone_output_path = (
            output_dir / iphone_default_output_path(daily_output_path).name
        ).resolve()

        stdout_parts: list[str] = []
        stderr_parts: list[str] = []

        def record_stage(stage_name: str, stage_result) -> None:
            if stage_result.stdout:
                stdout_parts.append(f"[{stage_name}]\n{stage_result.stdout}")
            if stage_result.stderr:
                stderr_parts.append(f"[{stage_name}]\n{stage_result.stderr}")

        # Each generator runs in its own process. Process exit guarantees that its
        # Excel COM apartment and workbook handles are released before the next
        # generator opens the output.
        with locked_excel(PIPELINE_EXCEL_TIMEOUT_SECONDS):
            record_stage(
                "Daily Tracking",
                run_daily_stage(
                    data_order_csv_path,
                    daily_reference_workbook_path,
                    daily_output_path,
                    refresh_template,
                    timeout_seconds=report_1.REPORT_1_EXCEL_TIMEOUT_SECONDS,
                ),
            )
            record_stage(
                "Ongoing Tracking",
                run_ongoing_stage(
                    daily_output_path,
                    log_csv_path,
                    previous_ongoing_workbook_path,
                    ongoing_output_path,
                    ongoing_with_pivot,
                    timeout_seconds=report_2.REPORT_2_EXCEL_TIMEOUT_SECONDS,
                ),
            )
            record_stage(
                "iPhone Tracking",
                run_iphone_stage(
                    daily_output_path,
                    previous_iphone_workbook_path,
                    iphone_output_path,
                    report_3.REPORT_3_EXCEL_TIMEOUT_SECONDS,
                ),
            )
        elapsed_seconds = time.perf_counter() - started

        return {
            "elapsed_seconds": round(elapsed_seconds, 3),
            "output_files": [
                str(daily_output_path),
                str(ongoing_output_path),
                str(iphone_output_path),
            ],
            "stdout": "\n".join(stdout_parts),
            "stderr": "\n".join(stderr_parts),
            "refresh_template": refresh_template,
            "ongoing_with_pivot": ongoing_with_pivot,
        }

    def _run_pipeline_upload_job(
        job_id: str,
        raw_path: Path,
        daily_reference_path: Path,
        log_path: Path,
        previous_ongoing_path: Path,
        previous_iphone_path: Path,
        output_dir: Path,
        pipeline_zip_path: Path,
        refresh_template: bool,
        ongoing_with_pivot: bool,
    ) -> None:
        set_pipeline_job(job_id, status="running", started_at=now_seconds())

        def work() -> dict[str, object]:
            result = _run_pipeline_conversion(
                raw_path,
                daily_reference_path,
                log_path,
                previous_ongoing_path,
                previous_iphone_path,
                output_dir,
                refresh_template,
                ongoing_with_pivot,
            )
            _write_pipeline_zip(pipeline_zip_path, result["output_files"])
            return result

        result = run_with_excel_watchdog(
            "Daily Pipeline",
            job_id,
            set_pipeline_job,
            pipeline_zip_path.parent,
            PIPELINE_EXCEL_TIMEOUT_SECONDS,
            work,
        )
        if result is None:
            return
        set_pipeline_job(
            job_id,
            status="succeeded",
            completed_at=now_seconds(),
            elapsed_seconds=result["elapsed_seconds"],
            filename=pipeline_zip_path.name,
            output_files=[Path(path).name for path in result["output_files"]],
            output_file=str(pipeline_zip_path),
            refresh_template=refresh_template,
            ongoing_with_pivot=ongoing_with_pivot,
            stdout=result.get("stdout", ""),
            stderr=result.get("stderr", ""),
        )

    @router.get("/pipeline")
    def pipeline_page() -> FileResponse:
        return frontend_page("pipeline.html")

    @router.get("/jobs/pipeline/{job_id}")
    def pipeline_job_status(request: Request, job_id: str) -> dict[str, object]:
        try:
            uuid.UUID(job_id)
        except ValueError as exc:
            raise HTTPException(status_code=404, detail="Job not found.") from exc

        job = _get_pipeline_job(job_id)
        if not job:
            raise HTTPException(status_code=404, detail="Job not found.")

        response = {
            "job_id": job_id,
            "status": job["status"],
            "created_at": job["created_at"],
            "updated_at": job["updated_at"],
            "raw_data_filename": job.get("raw_data_filename"),
            "yesterday_cleaned_data_filename": job.get("yesterday_cleaned_data_filename"),
            "log_update_status_filename": job.get("log_update_status_filename"),
            "previous_ongoing_workbook_filename": job.get("previous_ongoing_workbook_filename"),
            "previous_iphone_workbook_filename": job.get("previous_iphone_workbook_filename"),
            "filename": job.get("filename"),
            "output_files": job.get("output_files"),
            "elapsed_seconds": job.get("elapsed_seconds"),
            "refresh_template": job.get("refresh_template"),
            "ongoing_with_pivot": job.get("ongoing_with_pivot"),
            "error": job.get("error"),
            "downloaded": job.get("downloaded", False),
            "downloaded_at": job.get("downloaded_at"),
        }
        if job.get("status") == "succeeded" and job.get("filename") and not job.get("downloaded"):
            response["success"] = True
            response["message"] = "Daily pipeline generated successfully."
            response["download_url"] = download_url(request, job_id, str(job["filename"]))
        return response

    @router.post("/convert/pipeline/upload/jobs")
    async def start_pipeline_upload_job(
        request: Request,
        raw_data: UploadFile = File(...),
        yesterday_cleaned_data: UploadFile = File(...),
        log_update_status: UploadFile = File(...),
        previous_ongoing_workbook: UploadFile = File(...),
        previous_iphone_workbook: UploadFile = File(...),
        job_id: str | None = Form(default=None),
        refresh_template: bool = Form(default=True),
        ongoing_with_pivot: bool = Form(default=False),
    ) -> dict[str, object]:
        uploads = _validate_uploads(
            raw_data,
            yesterday_cleaned_data,
            log_update_status,
            previous_ongoing_workbook,
            previous_iphone_workbook,
        )

        job_id = normalize_upload_job_id(job_id)

        with PIPELINE_JOBS_LOCK:
            if job_id in PIPELINE_JOBS:
                raise HTTPException(status_code=409, detail="Pipeline job already exists.")
            job_dir = job_directory(job_id)
            PIPELINE_JOBS[job_id] = {
                "status": "uploading",
                "created_at": now_seconds(),
                "updated_at": now_seconds(),
            }

        input_paths = _pipeline_input_paths(job_dir, uploads)
        output_dir = (job_dir / "pipeline-output").resolve()
        pipeline_zip_path = (job_dir / "daily-pipeline-output.zip").resolve()

        try:
            await _save_and_validate_inputs(uploads, input_paths, refresh_template)
        except CancelledError:
            set_pipeline_job(job_id, status="failed", completed_at=now_seconds())
            raise
        except Exception as exc:
            if not isinstance(exc, InputValidationError):
                logger.exception("Pipeline upload preparation failed for job %s", job_id)
            set_pipeline_job(
                job_id,
                status="failed",
                completed_at=now_seconds(),
                error=str(exc),
            )
            raise HTTPException(status_code=400, detail=str(exc)) from exc

        input_filenames = {
            f"{upload.field}_filename": path.name
            for upload, path in zip(uploads, input_paths, strict=True)
        }
        with PIPELINE_JOBS_LOCK:
            PIPELINE_JOBS[job_id].update(
                {
                    "status": "queued",
                    "updated_at": now_seconds(),
                    **input_filenames,
                    "filename": pipeline_zip_path.name,
                    "refresh_template": refresh_template,
                    "ongoing_with_pivot": ongoing_with_pivot,
                }
            )

        PIPELINE_EXECUTOR.submit(
            _run_pipeline_upload_job,
            job_id,
            *input_paths,
            output_dir,
            pipeline_zip_path,
            refresh_template,
            ongoing_with_pivot,
        )

        return {
            "success": True,
            "message": "Daily pipeline queued.",
            "job_id": job_id,
            "status": "queued",
            "status_url": f"/jobs/pipeline/{job_id}",
            "filename": pipeline_zip_path.name,
            **input_filenames,
            "refresh_template": refresh_template,
            "ongoing_with_pivot": ongoing_with_pivot,
        }

    @router.post("/convert/pipeline/upload")
    async def convert_pipeline_upload(
        request: Request,
        raw_data: UploadFile = File(...),
        yesterday_cleaned_data: UploadFile = File(...),
        log_update_status: UploadFile = File(...),
        previous_ongoing_workbook: UploadFile = File(...),
        previous_iphone_workbook: UploadFile = File(...),
        refresh_template: bool = Form(default=True),
        ongoing_with_pivot: bool = Form(default=False),
    ) -> dict[str, object]:
        uploads = _validate_uploads(
            raw_data,
            yesterday_cleaned_data,
            log_update_status,
            previous_ongoing_workbook,
            previous_iphone_workbook,
        )

        job_dir = job_directory(uuid.uuid4().hex)
        input_paths = _pipeline_input_paths(job_dir, uploads)
        conversion_output_dir = (job_dir / "pipeline-output").resolve()
        pipeline_zip_path = job_dir / "daily-pipeline-output.zip"

        try:
            await _save_and_validate_inputs(uploads, input_paths, refresh_template)

            result = await run_in_threadpool(
                _run_pipeline_conversion,
                *input_paths,
                conversion_output_dir,
                refresh_template,
                ongoing_with_pivot,
            )

            _write_pipeline_zip(pipeline_zip_path, result["output_files"])
        except CancelledError:
            finish_daily_job(job_dir.name, "failed")
            raise
        except Exception as exc:
            finish_daily_job(job_dir.name, "failed")
            raise HTTPException(status_code=400, detail=str(exc)) from exc

        finish_daily_job(job_dir.name, "succeeded")
        return {
            "success": True,
            "message": "Daily pipeline generated successfully.",
            "elapsed_seconds": result["elapsed_seconds"],
            "filename": pipeline_zip_path.name,
            "output_files": [Path(path).name for path in result["output_files"]],
            "download_url": download_url(request, job_dir.name, pipeline_zip_path.name),
            "refresh_template": refresh_template,
            "ongoing_with_pivot": ongoing_with_pivot,
        }

    return router
