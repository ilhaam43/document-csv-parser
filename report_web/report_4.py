from __future__ import annotations

import logging
import threading
import uuid
from asyncio import CancelledError
from collections.abc import Callable
from concurrent.futures import ThreadPoolExecutor
from datetime import date
from pathlib import Path

from fastapi import APIRouter, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse

from generate_ide_tracking import (
    determine_report_date as determine_ide_report_date,
    output_filename as ide_output_filename,
)
from pipeline_stage_runner import run_ide_stage

from .common import (
    download_url,
    job_input_path,
    normalize_upload_job_id,
    now_seconds,
    save_upload_file,
)
from .retention import discard_failed_upload, finish_daily_job


logger = logging.getLogger(__name__)
REPORT_4_JOBS: dict[str, dict[str, object]] = {}
REPORT_4_JOBS_LOCK = threading.Lock()
REPORT_4_EXECUTOR = ThreadPoolExecutor(max_workers=1, thread_name_prefix="report-4")
REPORT_4_EXCEL_TIMEOUT_SECONDS = 25 * 60


def set_report_4_job(job_id: str, **updates: object) -> None:
    with REPORT_4_JOBS_LOCK:
        job = REPORT_4_JOBS.get(job_id)
        if not job:
            return
        job.update(updates)
        job["updated_at"] = now_seconds()
        finish_daily_job(job_id, updates.get("status"))


def _get_report_4_job(job_id: str) -> dict[str, object] | None:
    with REPORT_4_JOBS_LOCK:
        job = REPORT_4_JOBS.get(job_id)
        return dict(job) if job else None


def create_router(
    *,
    frontend_page: Callable[[str], FileResponse],
    job_directory: Callable[[str], Path],
    run_with_excel_watchdog: Callable[..., dict[str, object] | None],
) -> APIRouter:
    router = APIRouter()

    def _run_report_4_upload_job(
        job_id: str,
        raw_workbook_path: Path,
        previous_workbook_path: Path,
        collabs_csv_path: Path | None,
        output_path: Path,
        report_date: date,
    ) -> None:
        set_report_4_job(job_id, status="running", started_at=now_seconds())

        def work() -> dict[str, object]:
            output_path.parent.mkdir(parents=True, exist_ok=True)
            stage_result = run_ide_stage(
                raw_workbook_path,
                previous_workbook_path,
                collabs_csv_path,
                output_path,
                report_date,
                REPORT_4_EXCEL_TIMEOUT_SECONDS,
            )
            return {
                **(stage_result.metadata or {}),
                "elapsed_seconds": round(stage_result.elapsed_seconds, 3),
                "report_date": report_date.isoformat(),
                "stdout": stage_result.stdout,
                "stderr": stage_result.stderr,
            }

        result = run_with_excel_watchdog(
            "Report 4",
            job_id,
            set_report_4_job,
            output_path.parent,
            REPORT_4_EXCEL_TIMEOUT_SECONDS,
            work,
        )
        if result is None:
            return
        set_report_4_job(
            job_id,
            status="succeeded",
            completed_at=now_seconds(),
            elapsed_seconds=result["elapsed_seconds"],
            filename=output_path.name,
            output_file=str(output_path),
            report_date=result["report_date"],
            rows=result["rows"],
            columns=result["columns"],
            pivot_tables=result["pivot_tables"],
            collabs_fallback_rows=result["collabs_fallback_rows"],
            zero_fallback_rows=result["zero_fallback_rows"],
            format_profile=result.get("format_profile", "legacy-dashboard"),
            financial_source_policy=result.get("financial_source_policy"),
            source_warnings=result.get("source_warnings", []),
            stdout=result.get("stdout", ""),
            stderr=result.get("stderr", ""),
        )

    @router.get("/report-4")
    def report_4_page() -> FileResponse:
        return frontend_page("report-4.html")

    @router.get("/jobs/report-4/{job_id}")
    def report_4_job_status(request: Request, job_id: str) -> dict[str, object]:
        try:
            uuid.UUID(job_id)
        except ValueError as exc:
            raise HTTPException(status_code=404, detail="Job not found.") from exc

        job = _get_report_4_job(job_id)
        if not job:
            raise HTTPException(status_code=404, detail="Job not found.")

        response = {
            "job_id": job_id,
            "status": job["status"],
            "created_at": job["created_at"],
            "updated_at": job["updated_at"],
            "raw_ide_workbook_filename": job.get("raw_ide_workbook_filename"),
            "previous_ide_workbook_filename": job.get("previous_ide_workbook_filename"),
            "collabs_csv_filename": job.get("collabs_csv_filename"),
            "filename": job.get("filename"),
            "report_date": job.get("report_date"),
            "rows": job.get("rows"),
            "columns": job.get("columns"),
            "pivot_tables": job.get("pivot_tables"),
            "collabs_fallback_rows": job.get("collabs_fallback_rows"),
            "zero_fallback_rows": job.get("zero_fallback_rows"),
            "format_profile": job.get("format_profile"),
            "financial_source_policy": job.get("financial_source_policy"),
            "source_warnings": job.get("source_warnings", []),
            "elapsed_seconds": job.get("elapsed_seconds"),
            "error": job.get("error"),
            "downloaded": job.get("downloaded", False),
            "downloaded_at": job.get("downloaded_at"),
        }
        if job.get("status") == "succeeded" and job.get("filename") and not job.get("downloaded"):
            response["success"] = True
            response["message"] = "Report 4 IDE workbook generated successfully."
            response["download_url"] = download_url(request, job_id, str(job["filename"]))
        return response

    @router.post("/convert/report-4/upload/jobs")
    async def start_report_4_upload_job(
        request: Request,
        raw_ide_workbook: UploadFile = File(...),
        previous_ide_workbook: UploadFile = File(...),
        collabs_csv: UploadFile | None = File(default=None),
        job_id: str | None = Form(default=None),
    ) -> dict[str, object]:
        if not raw_ide_workbook.filename or not raw_ide_workbook.filename.lower().endswith(".xlsx"):
            raise HTTPException(status_code=400, detail="raw_ide_workbook must be a .xlsx file.")
        if (
            not previous_ide_workbook.filename
            or not previous_ide_workbook.filename.lower().endswith(".xlsx")
        ):
            raise HTTPException(
                status_code=400, detail="previous_ide_workbook must be a .xlsx file."
            )
        if (
            collabs_csv is not None
            and collabs_csv.filename
            and not collabs_csv.filename.lower().endswith(".csv")
        ):
            raise HTTPException(status_code=400, detail="collabs_csv must be a .csv file.")
        job_id = normalize_upload_job_id(job_id)
        with REPORT_4_JOBS_LOCK:
            if job_id in REPORT_4_JOBS:
                raise HTTPException(status_code=409, detail="Report 4 job already exists.")
            job_dir = job_directory(job_id)
            REPORT_4_JOBS[job_id] = {
                "status": "uploading",
                "created_at": now_seconds(),
                "updated_at": now_seconds(),
            }

        job_dir.mkdir(parents=True, exist_ok=True)
        raw_path = job_input_path(job_dir, "raw-ide", raw_ide_workbook.filename)
        previous_path = job_input_path(job_dir, "ide-reference", previous_ide_workbook.filename)
        collabs_path = (
            job_input_path(job_dir, "collabs", collabs_csv.filename)
            if collabs_csv is not None and collabs_csv.filename
            else None
        )

        try:
            await save_upload_file(raw_ide_workbook, raw_path)
            await save_upload_file(previous_ide_workbook, previous_path)
            if collabs_path is not None:
                await save_upload_file(collabs_csv, collabs_path)
            if collabs_path is None:
                from reports.ide.list_format import is_list_export

                if not is_list_export(raw_path):
                    raise ValueError(
                        "Legacy IDE Dashboard requires the Collabs OTC/MRC CSV. IDE List exports do not."
                    )
            resolved_report_date = determine_ide_report_date(None, raw_path)
        except CancelledError:
            set_report_4_job(job_id, status="failed", completed_at=now_seconds())
            raise
        except Exception as exc:
            logger.exception("Report 4 upload save failed for job %s", job_id)
            set_report_4_job(
                job_id,
                status="failed",
                completed_at=now_seconds(),
                error=str(exc),
            )
            discard_failed_upload(job_dir)
            raise HTTPException(status_code=400, detail=str(exc)) from exc

        output_path = (job_dir / ide_output_filename(resolved_report_date)).resolve()
        with REPORT_4_JOBS_LOCK:
            REPORT_4_JOBS[job_id].update(
                {
                    "status": "queued",
                    "updated_at": now_seconds(),
                    "raw_ide_workbook_filename": raw_path.name,
                    "previous_ide_workbook_filename": previous_path.name,
                    "collabs_csv_filename": collabs_path.name if collabs_path is not None else None,
                    "report_date": resolved_report_date.isoformat(),
                    "filename": output_path.name,
                }
            )

        REPORT_4_EXECUTOR.submit(
            _run_report_4_upload_job,
            job_id,
            raw_path,
            previous_path,
            collabs_path,
            output_path,
            resolved_report_date,
        )

        return {
            "success": True,
            "message": "Report 4 conversion queued.",
            "job_id": job_id,
            "status": "queued",
            "status_url": f"/jobs/report-4/{job_id}",
            "filename": output_path.name,
            "report_date": resolved_report_date.isoformat(),
            "raw_ide_workbook_filename": raw_path.name,
            "previous_ide_workbook_filename": previous_path.name,
            "collabs_csv_filename": collabs_path.name if collabs_path is not None else None,
        }

    return router
