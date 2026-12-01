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

from csv_to_excel_on_going import (
    output_filename_for_tracking as ongoing_output_filename_for_tracking,
)
from pipeline_stage_runner import StageProcessResult, run_ongoing_stage

from .common import (
    download_url,
    job_input_path,
    normalize_upload_job_id,
    now_seconds,
    save_upload_file,
)
from .retention import finish_daily_job


logger = logging.getLogger(__name__)
REPORT_2_JOBS: dict[str, dict[str, object]] = {}
REPORT_2_JOBS_LOCK = threading.Lock()
REPORT_2_EXECUTOR = ThreadPoolExecutor(max_workers=1, thread_name_prefix="report-2")
REPORT_2_EXCEL_TIMEOUT_SECONDS = 25 * 60


def set_report_2_job(job_id: str, **updates: object) -> None:
    with REPORT_2_JOBS_LOCK:
        job = REPORT_2_JOBS.get(job_id)
        if not job:
            return
        job.update(updates)
        job["updated_at"] = now_seconds()
        finish_daily_job(job_id, updates.get("status"))


def _get_report_2_job(job_id: str) -> dict[str, object] | None:
    with REPORT_2_JOBS_LOCK:
        job = REPORT_2_JOBS.get(job_id)
        return dict(job) if job else None


def create_router(
    *,
    frontend_page: Callable[[str], FileResponse],
    job_directory: Callable[[str], Path],
    run_locked_excel_stage: Callable[..., StageProcessResult],
    run_with_excel_watchdog: Callable[..., dict[str, object] | None],
) -> APIRouter:
    router = APIRouter()

    def _run_report_2_upload_job(
        job_id: str,
        tracking_path: Path,
        log_path: Path,
        previous_ongoing_path: Path,
        output_path: Path,
        with_pivot: bool,
    ) -> None:
        set_report_2_job(job_id, status="running", started_at=now_seconds())

        def work() -> dict[str, object]:
            output_path.parent.mkdir(parents=True, exist_ok=True)
            result = run_ongoing_stage(
                tracking_path,
                log_path,
                previous_ongoing_path,
                output_path,
                with_pivot,
                timeout_seconds=REPORT_2_EXCEL_TIMEOUT_SECONDS,
            )
            return {
                "elapsed_seconds": round(result.elapsed_seconds, 3),
                "stdout": result.stdout,
                "stderr": result.stderr,
            }

        result = run_with_excel_watchdog(
            "Report 2",
            job_id,
            set_report_2_job,
            output_path.parent,
            REPORT_2_EXCEL_TIMEOUT_SECONDS,
            work,
        )
        if result is None:
            return
        set_report_2_job(
            job_id,
            status="succeeded",
            completed_at=now_seconds(),
            elapsed_seconds=result["elapsed_seconds"],
            filename=output_path.name,
            output_file=str(output_path),
            with_pivot=with_pivot,
            stdout=result.get("stdout", ""),
            stderr=result.get("stderr", ""),
        )

    @router.get("/report-2")
    def report_2_page() -> FileResponse:
        return frontend_page("report-2.html")

    @router.get("/jobs/report-2/{job_id}")
    def report_2_job_status(request: Request, job_id: str) -> dict[str, object]:
        try:
            uuid.UUID(job_id)
        except ValueError as exc:
            raise HTTPException(status_code=404, detail="Job not found.") from exc

        job = _get_report_2_job(job_id)
        if not job:
            raise HTTPException(status_code=404, detail="Job not found.")

        response = {
            "job_id": job_id,
            "status": job["status"],
            "created_at": job["created_at"],
            "updated_at": job["updated_at"],
            "tracking_workbook_filename": job.get("tracking_workbook_filename"),
            "log_update_status_filename": job.get("log_update_status_filename"),
            "previous_ongoing_workbook_filename": job.get("previous_ongoing_workbook_filename"),
            "filename": job.get("filename"),
            "elapsed_seconds": job.get("elapsed_seconds"),
            "with_pivot": job.get("with_pivot"),
            "error": job.get("error"),
            "downloaded": job.get("downloaded", False),
            "downloaded_at": job.get("downloaded_at"),
        }
        if job.get("status") == "succeeded" and job.get("filename") and not job.get("downloaded"):
            response["success"] = True
            response["message"] = "Report 2 workbook generated successfully."
            response["download_url"] = download_url(request, job_id, str(job["filename"]))
        return response

    @router.post("/convert/report-2/upload/jobs")
    async def start_report_2_upload_job(
        request: Request,
        tracking_workbook: UploadFile = File(...),
        log_update_status: UploadFile = File(...),
        previous_ongoing_workbook: UploadFile = File(...),
        job_id: str | None = Form(default=None),
        with_pivot: bool = Form(default=False),
    ) -> dict[str, object]:
        if not tracking_workbook.filename or not tracking_workbook.filename.lower().endswith(
            ".xlsx"
        ):
            raise HTTPException(status_code=400, detail="tracking_workbook must be a .xlsx file.")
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

        job_id = normalize_upload_job_id(job_id)
        with REPORT_2_JOBS_LOCK:
            if job_id in REPORT_2_JOBS:
                raise HTTPException(status_code=409, detail="Report 2 job already exists.")
            job_dir = job_directory(job_id)
            REPORT_2_JOBS[job_id] = {
                "status": "uploading",
                "created_at": now_seconds(),
                "updated_at": now_seconds(),
            }

        job_dir.mkdir(parents=True, exist_ok=True)
        tracking_path = job_input_path(job_dir, "daily-tracking", tracking_workbook.filename)
        log_path = job_input_path(job_dir, "log-update", log_update_status.filename)
        previous_ongoing_path = job_input_path(
            job_dir, "ongoing-reference", previous_ongoing_workbook.filename
        )
        output_filename = ongoing_output_filename_for_tracking(tracking_path)
        output_path = (job_dir / output_filename).resolve()

        try:
            await save_upload_file(tracking_workbook, tracking_path)
            await save_upload_file(log_update_status, log_path)
            await save_upload_file(previous_ongoing_workbook, previous_ongoing_path)
        except CancelledError:
            set_report_2_job(job_id, status="failed", completed_at=now_seconds())
            raise
        except Exception as exc:
            logger.exception("Report 2 upload save failed for job %s", job_id)
            set_report_2_job(
                job_id,
                status="failed",
                completed_at=now_seconds(),
                error=str(exc),
            )
            raise HTTPException(status_code=400, detail=str(exc)) from exc

        with REPORT_2_JOBS_LOCK:
            REPORT_2_JOBS[job_id].update(
                {
                    "status": "queued",
                    "updated_at": now_seconds(),
                    "tracking_workbook_filename": tracking_path.name,
                    "log_update_status_filename": log_path.name,
                    "previous_ongoing_workbook_filename": previous_ongoing_path.name,
                    "filename": output_path.name,
                    "with_pivot": with_pivot,
                }
            )

        REPORT_2_EXECUTOR.submit(
            _run_report_2_upload_job,
            job_id,
            tracking_path,
            log_path,
            previous_ongoing_path,
            output_path,
            with_pivot,
        )

        return {
            "success": True,
            "message": "Report 2 conversion queued.",
            "job_id": job_id,
            "status": "queued",
            "status_url": f"/jobs/report-2/{job_id}",
            "filename": output_path.name,
            "tracking_workbook_filename": tracking_path.name,
            "log_update_status_filename": log_path.name,
            "previous_ongoing_workbook_filename": previous_ongoing_path.name,
            "with_pivot": with_pivot,
        }

    @router.post("/convert/report-2/upload")
    async def convert_report_2_upload(
        request: Request,
        tracking_workbook: UploadFile = File(...),
        log_update_status: UploadFile = File(...),
        previous_ongoing_workbook: UploadFile = File(...),
        with_pivot: bool = Form(default=False),
    ) -> dict[str, object]:
        if not tracking_workbook.filename or not tracking_workbook.filename.lower().endswith(
            ".xlsx"
        ):
            raise HTTPException(status_code=400, detail="tracking_workbook must be a .xlsx file.")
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

        job_dir = job_directory(uuid.uuid4().hex)
        job_dir.mkdir(parents=True, exist_ok=True)
        tracking_path = job_input_path(job_dir, "daily-tracking", tracking_workbook.filename)
        log_path = job_input_path(job_dir, "log-update", log_update_status.filename)
        previous_ongoing_path = job_input_path(
            job_dir, "ongoing-reference", previous_ongoing_workbook.filename
        )
        output_filename = ongoing_output_filename_for_tracking(tracking_path)
        output_path = (job_dir / output_filename).resolve()
        conversion_output_path = output_path

        try:
            await save_upload_file(tracking_workbook, tracking_path)
            await save_upload_file(log_update_status, log_path)
            await save_upload_file(previous_ongoing_workbook, previous_ongoing_path)
            conversion_output_path.parent.mkdir(parents=True, exist_ok=True)

            stage_result = await run_in_threadpool(
                run_locked_excel_stage,
                run_ongoing_stage,
                REPORT_2_EXCEL_TIMEOUT_SECONDS,
                tracking_path,
                log_path,
                previous_ongoing_path,
                conversion_output_path,
                with_pivot,
                None,
                REPORT_2_EXCEL_TIMEOUT_SECONDS,
            )
            result = {"elapsed_seconds": round(stage_result.elapsed_seconds, 3)}
        except CancelledError:
            finish_daily_job(job_dir.name, "failed")
            raise
        except Exception as exc:
            finish_daily_job(job_dir.name, "failed")
            logger.exception("Report 2 upload conversion failed for job %s", job_dir.name)
            raise HTTPException(status_code=400, detail=str(exc)) from exc

        finish_daily_job(job_dir.name, "succeeded")
        return {
            "success": True,
            "message": "Report 2 workbook generated successfully.",
            "elapsed_seconds": result["elapsed_seconds"],
            "filename": output_path.name,
            "tracking_workbook_filename": tracking_path.name,
            "log_update_status_filename": log_path.name,
            "previous_ongoing_workbook_filename": previous_ongoing_path.name,
            "output_file": str(output_path),
            "download_url": download_url(request, job_dir.name, output_path.name),
            "with_pivot": with_pivot,
        }

    return router
