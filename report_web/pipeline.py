"""Daily Pipeline web routes and ordered workbook generation."""

from __future__ import annotations

import logging
import threading
import time
import uuid
import zipfile
from collections.abc import Callable
from concurrent.futures import ThreadPoolExecutor
from contextlib import AbstractContextManager
from pathlib import Path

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


def _get_pipeline_job(job_id: str) -> dict[str, object] | None:
    with PIPELINE_JOBS_LOCK:
        job = PIPELINE_JOBS.get(job_id)
        return dict(job) if job else None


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
            output_files = [Path(path) for path in result["output_files"]]
            with zipfile.ZipFile(
                pipeline_zip_path, "w", compression=zipfile.ZIP_DEFLATED
            ) as archive:
                for output_file in output_files:
                    archive.write(output_file, arcname=output_file.name)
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
        if not raw_data.filename or not raw_data.filename.lower().endswith(".csv"):
            raise HTTPException(status_code=400, detail="raw_data must be a .csv file.")
        if (
            not yesterday_cleaned_data.filename
            or not yesterday_cleaned_data.filename.lower().endswith(".xlsx")
        ):
            raise HTTPException(
                status_code=400, detail="yesterday_cleaned_data must be a .xlsx file."
            )
        if not log_update_status.filename or not log_update_status.filename.lower().endswith(
            ".csv"
        ):
            raise HTTPException(status_code=400, detail="log_update_status must be a .csv file.")
        if (
            not previous_ongoing_workbook.filename
            or not previous_ongoing_workbook.filename.lower().endswith(".xlsx")
        ):
            raise HTTPException(
                status_code=400, detail="previous_ongoing_workbook must be a .xlsx file."
            )
        if (
            not previous_iphone_workbook.filename
            or not previous_iphone_workbook.filename.lower().endswith(".xlsx")
        ):
            raise HTTPException(
                status_code=400, detail="previous_iphone_workbook must be a .xlsx file."
            )

        job_id = normalize_upload_job_id(job_id)

        with PIPELINE_JOBS_LOCK:
            if job_id in PIPELINE_JOBS:
                raise HTTPException(status_code=409, detail="Pipeline job already exists.")
            PIPELINE_JOBS[job_id] = {
                "status": "uploading",
                "created_at": now_seconds(),
                "updated_at": now_seconds(),
            }

        job_dir = job_directory(job_id)
        job_dir.mkdir(parents=True, exist_ok=True)
        raw_path = job_input_path(job_dir, "raw-data", raw_data.filename)
        daily_reference_path = job_input_path(
            job_dir, "daily-reference", yesterday_cleaned_data.filename
        )
        log_path = job_input_path(job_dir, "log-update", log_update_status.filename)
        previous_ongoing_path = job_input_path(
            job_dir, "ongoing-reference", previous_ongoing_workbook.filename
        )
        previous_iphone_path = job_input_path(
            job_dir, "iphone-reference", previous_iphone_workbook.filename
        )
        output_dir = (job_dir / "pipeline-output").resolve()
        pipeline_zip_path = (job_dir / "daily-pipeline-output.zip").resolve()

        try:
            await save_upload_file(raw_data, raw_path)
            await save_upload_file(yesterday_cleaned_data, daily_reference_path)
            await save_upload_file(log_update_status, log_path)
            await save_upload_file(previous_ongoing_workbook, previous_ongoing_path)
            await save_upload_file(previous_iphone_workbook, previous_iphone_path)
            await run_in_threadpool(
                validate_pipeline_inputs,
                raw_path,
                daily_reference_path,
                log_path,
                previous_ongoing_path,
                previous_iphone_path,
                refresh_template,
            )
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

        with PIPELINE_JOBS_LOCK:
            PIPELINE_JOBS[job_id].update(
                {
                    "status": "queued",
                    "updated_at": now_seconds(),
                    "raw_data_filename": raw_path.name,
                    "yesterday_cleaned_data_filename": daily_reference_path.name,
                    "log_update_status_filename": log_path.name,
                    "previous_ongoing_workbook_filename": previous_ongoing_path.name,
                    "previous_iphone_workbook_filename": previous_iphone_path.name,
                    "filename": pipeline_zip_path.name,
                    "refresh_template": refresh_template,
                    "ongoing_with_pivot": ongoing_with_pivot,
                }
            )

        PIPELINE_EXECUTOR.submit(
            _run_pipeline_upload_job,
            job_id,
            raw_path,
            daily_reference_path,
            log_path,
            previous_ongoing_path,
            previous_iphone_path,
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
            "raw_data_filename": raw_path.name,
            "yesterday_cleaned_data_filename": daily_reference_path.name,
            "log_update_status_filename": log_path.name,
            "previous_ongoing_workbook_filename": previous_ongoing_path.name,
            "previous_iphone_workbook_filename": previous_iphone_path.name,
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
        if not raw_data.filename or not raw_data.filename.lower().endswith(".csv"):
            raise HTTPException(status_code=400, detail="raw_data must be a .csv file.")
        if (
            not yesterday_cleaned_data.filename
            or not yesterday_cleaned_data.filename.lower().endswith(".xlsx")
        ):
            raise HTTPException(
                status_code=400, detail="yesterday_cleaned_data must be a .xlsx file."
            )
        if not log_update_status.filename or not log_update_status.filename.lower().endswith(
            ".csv"
        ):
            raise HTTPException(status_code=400, detail="log_update_status must be a .csv file.")
        if (
            not previous_ongoing_workbook.filename
            or not previous_ongoing_workbook.filename.lower().endswith(".xlsx")
        ):
            raise HTTPException(
                status_code=400, detail="previous_ongoing_workbook must be a .xlsx file."
            )
        if (
            not previous_iphone_workbook.filename
            or not previous_iphone_workbook.filename.lower().endswith(".xlsx")
        ):
            raise HTTPException(
                status_code=400, detail="previous_iphone_workbook must be a .xlsx file."
            )

        job_dir = job_directory(uuid.uuid4().hex)
        job_dir.mkdir(parents=True, exist_ok=True)
        raw_path = job_input_path(job_dir, "raw-data", raw_data.filename)
        daily_reference_path = job_input_path(
            job_dir, "daily-reference", yesterday_cleaned_data.filename
        )
        log_path = job_input_path(job_dir, "log-update", log_update_status.filename)
        previous_ongoing_path = job_input_path(
            job_dir, "ongoing-reference", previous_ongoing_workbook.filename
        )
        previous_iphone_path = job_input_path(
            job_dir, "iphone-reference", previous_iphone_workbook.filename
        )
        conversion_output_dir = (job_dir / "pipeline-output").resolve()
        pipeline_zip_path = job_dir / "daily-pipeline-output.zip"

        try:
            await save_upload_file(raw_data, raw_path)
            await save_upload_file(yesterday_cleaned_data, daily_reference_path)
            await save_upload_file(log_update_status, log_path)
            await save_upload_file(previous_ongoing_workbook, previous_ongoing_path)
            await save_upload_file(previous_iphone_workbook, previous_iphone_path)
            await run_in_threadpool(
                validate_pipeline_inputs,
                raw_path,
                daily_reference_path,
                log_path,
                previous_ongoing_path,
                previous_iphone_path,
                refresh_template,
            )

            result = await run_in_threadpool(
                _run_pipeline_conversion,
                raw_path,
                daily_reference_path,
                log_path,
                previous_ongoing_path,
                previous_iphone_path,
                conversion_output_dir,
                refresh_template,
                ongoing_with_pivot,
            )

            output_files = [Path(path) for path in result["output_files"]]
            with zipfile.ZipFile(
                pipeline_zip_path, "w", compression=zipfile.ZIP_DEFLATED
            ) as archive:
                for output_file in output_files:
                    archive.write(output_file, arcname=output_file.name)
        except Exception as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc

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
