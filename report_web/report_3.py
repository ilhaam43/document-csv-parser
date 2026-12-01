from __future__ import annotations

import logging
import threading
import uuid
from asyncio import CancelledError
from collections.abc import Callable
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from fastapi import APIRouter, File, Form, HTTPException, Request, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse

from daily_input_validation import InputValidationError, validate_report_3_inputs
from generate_iphone_tracking import default_output_path as iphone_default_output_path
from pipeline_stage_runner import StageProcessResult, run_iphone_stage

from .common import (
    download_url,
    job_input_path,
    normalize_upload_job_id,
    now_seconds,
    save_upload_file,
)
from .retention import finish_daily_job


logger = logging.getLogger(__name__)
REPORT_3_JOBS: dict[str, dict[str, object]] = {}
REPORT_3_JOBS_LOCK = threading.Lock()
REPORT_3_EXECUTOR = ThreadPoolExecutor(max_workers=1, thread_name_prefix="report-3")
REPORT_3_EXCEL_TIMEOUT_SECONDS = 25 * 60


def set_report_3_job(job_id: str, **updates: object) -> None:
    with REPORT_3_JOBS_LOCK:
        job = REPORT_3_JOBS.get(job_id)
        if not job:
            return
        job.update(updates)
        job["updated_at"] = now_seconds()
        finish_daily_job(job_id, updates.get("status"))


def _get_report_3_job(job_id: str) -> dict[str, object] | None:
    with REPORT_3_JOBS_LOCK:
        job = REPORT_3_JOBS.get(job_id)
        return dict(job) if job else None


def create_router(
    *,
    frontend_page: Callable[[str], FileResponse],
    job_directory: Callable[[str], Path],
    run_locked_excel_stage: Callable[..., StageProcessResult],
    run_with_excel_watchdog: Callable[..., dict[str, object] | None],
) -> APIRouter:
    router = APIRouter()

    def _run_report_3_upload_job(
        job_id: str,
        tracking_path: Path,
        reference_path: Path,
        output_path: Path,
    ) -> None:
        set_report_3_job(job_id, status="running", started_at=now_seconds())

        def work() -> dict[str, object]:
            output_path.parent.mkdir(parents=True, exist_ok=True)
            result = run_iphone_stage(
                tracking_path,
                reference_path,
                output_path,
                REPORT_3_EXCEL_TIMEOUT_SECONDS,
            )
            return {
                "elapsed_seconds": round(result.elapsed_seconds, 3),
                "stdout": result.stdout,
                "stderr": result.stderr,
            }

        result = run_with_excel_watchdog(
            "Report 3",
            job_id,
            set_report_3_job,
            output_path.parent,
            REPORT_3_EXCEL_TIMEOUT_SECONDS,
            work,
        )
        if result is None:
            return
        set_report_3_job(
            job_id,
            status="succeeded",
            completed_at=now_seconds(),
            elapsed_seconds=result["elapsed_seconds"],
            filename=output_path.name,
            output_file=str(output_path),
            stdout=result.get("stdout", ""),
            stderr=result.get("stderr", ""),
        )

    @router.get("/report-3")
    def report_3_page() -> FileResponse:
        return frontend_page("report-3.html")

    @router.get("/jobs/report-3/{job_id}")
    def report_3_job_status(request: Request, job_id: str) -> dict[str, object]:
        try:
            uuid.UUID(job_id)
        except ValueError as exc:
            raise HTTPException(status_code=404, detail="Job not found.") from exc

        job = _get_report_3_job(job_id)
        if not job:
            raise HTTPException(status_code=404, detail="Job not found.")

        response = {
            "job_id": job_id,
            "status": job["status"],
            "created_at": job["created_at"],
            "updated_at": job["updated_at"],
            "tracking_workbook_filename": job.get("tracking_workbook_filename"),
            "previous_iphone_workbook_filename": job.get("previous_iphone_workbook_filename"),
            "filename": job.get("filename"),
            "elapsed_seconds": job.get("elapsed_seconds"),
            "error": job.get("error"),
            "downloaded": job.get("downloaded", False),
            "downloaded_at": job.get("downloaded_at"),
        }
        if job.get("status") == "succeeded" and job.get("filename") and not job.get("downloaded"):
            response["success"] = True
            response["message"] = "Report 3 iPhone workbook generated successfully."
            response["download_url"] = download_url(request, job_id, str(job["filename"]))
        return response

    @router.post("/convert/report-3/upload/jobs")
    async def start_report_3_upload_job(
        request: Request,
        tracking_workbook: UploadFile = File(...),
        previous_iphone_workbook: UploadFile = File(...),
        job_id: str | None = Form(default=None),
    ) -> dict[str, object]:
        if not tracking_workbook.filename or not tracking_workbook.filename.lower().endswith(
            ".xlsx"
        ):
            raise HTTPException(status_code=400, detail="tracking_workbook must be a .xlsx file.")
        if (
            not previous_iphone_workbook.filename
            or not previous_iphone_workbook.filename.lower().endswith(".xlsx")
        ):
            raise HTTPException(
                status_code=400, detail="previous_iphone_workbook must be a .xlsx file."
            )

        job_id = normalize_upload_job_id(job_id)
        with REPORT_3_JOBS_LOCK:
            if job_id in REPORT_3_JOBS:
                raise HTTPException(status_code=409, detail="Report 3 job already exists.")
            job_dir = job_directory(job_id)
            REPORT_3_JOBS[job_id] = {
                "status": "uploading",
                "created_at": now_seconds(),
                "updated_at": now_seconds(),
            }

        job_dir.mkdir(parents=True, exist_ok=True)
        tracking_path = job_input_path(job_dir, "daily-tracking", tracking_workbook.filename)
        reference_path = job_input_path(
            job_dir, "iphone-reference", previous_iphone_workbook.filename
        )

        try:
            await save_upload_file(tracking_workbook, tracking_path)
            await save_upload_file(previous_iphone_workbook, reference_path)
            await run_in_threadpool(validate_report_3_inputs, tracking_path, reference_path)
            output_path = (job_dir / iphone_default_output_path(tracking_path).name).resolve()
        except CancelledError:
            set_report_3_job(job_id, status="failed", completed_at=now_seconds())
            raise
        except Exception as exc:
            if not isinstance(exc, InputValidationError):
                logger.exception("Report 3 upload preparation failed for job %s", job_id)
            set_report_3_job(
                job_id,
                status="failed",
                completed_at=now_seconds(),
                error=str(exc),
            )
            raise HTTPException(status_code=400, detail=str(exc)) from exc

        with REPORT_3_JOBS_LOCK:
            REPORT_3_JOBS[job_id].update(
                {
                    "status": "queued",
                    "updated_at": now_seconds(),
                    "tracking_workbook_filename": tracking_path.name,
                    "previous_iphone_workbook_filename": reference_path.name,
                    "filename": output_path.name,
                }
            )

        REPORT_3_EXECUTOR.submit(
            _run_report_3_upload_job,
            job_id,
            tracking_path,
            reference_path,
            output_path,
        )

        return {
            "success": True,
            "message": "Report 3 conversion queued.",
            "job_id": job_id,
            "status": "queued",
            "status_url": f"/jobs/report-3/{job_id}",
            "filename": output_path.name,
            "tracking_workbook_filename": tracking_path.name,
            "previous_iphone_workbook_filename": reference_path.name,
        }

    @router.post("/convert/report-3/upload")
    async def convert_report_3_upload(
        request: Request,
        tracking_workbook: UploadFile = File(...),
        previous_iphone_workbook: UploadFile = File(...),
    ) -> dict[str, object]:
        if not tracking_workbook.filename or not tracking_workbook.filename.lower().endswith(
            ".xlsx"
        ):
            raise HTTPException(status_code=400, detail="tracking_workbook must be a .xlsx file.")
        if (
            not previous_iphone_workbook.filename
            or not previous_iphone_workbook.filename.lower().endswith(".xlsx")
        ):
            raise HTTPException(
                status_code=400, detail="previous_iphone_workbook must be a .xlsx file."
            )

        job_dir = job_directory(uuid.uuid4().hex)
        job_dir.mkdir(parents=True, exist_ok=True)
        tracking_path = job_input_path(job_dir, "daily-tracking", tracking_workbook.filename)
        reference_path = job_input_path(
            job_dir, "iphone-reference", previous_iphone_workbook.filename
        )

        try:
            await save_upload_file(tracking_workbook, tracking_path)
            await save_upload_file(previous_iphone_workbook, reference_path)
            await run_in_threadpool(validate_report_3_inputs, tracking_path, reference_path)
            output_path = (job_dir / iphone_default_output_path(tracking_path).name).resolve()
            stage_result = await run_in_threadpool(
                run_locked_excel_stage,
                run_iphone_stage,
                REPORT_3_EXCEL_TIMEOUT_SECONDS,
                tracking_path,
                reference_path,
                output_path,
                REPORT_3_EXCEL_TIMEOUT_SECONDS,
            )
            result = {"elapsed_seconds": round(stage_result.elapsed_seconds, 3)}
        except CancelledError:
            finish_daily_job(job_dir.name, "failed")
            raise
        except Exception as exc:
            finish_daily_job(job_dir.name, "failed")
            if not isinstance(exc, InputValidationError):
                logger.exception("Report 3 upload conversion failed for job %s", job_dir.name)
            raise HTTPException(status_code=400, detail=str(exc)) from exc

        finish_daily_job(job_dir.name, "succeeded")
        return {
            "success": True,
            "message": "Report 3 iPhone workbook generated successfully.",
            "elapsed_seconds": result["elapsed_seconds"],
            "filename": output_path.name,
            "tracking_workbook_filename": tracking_path.name,
            "previous_iphone_workbook_filename": reference_path.name,
            "output_file": str(output_path),
            "download_url": download_url(request, job_dir.name, output_path.name),
        }

    return router
