from __future__ import annotations

import contextlib
import io
import logging
import threading
import time
import uuid
from asyncio import CancelledError
from collections.abc import Callable
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from types import SimpleNamespace

from fastapi import APIRouter, File, Form, HTTPException, Request, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse
from pydantic import BaseModel, Field

from csv_to_excel import (
    ConvertOptions,
    convert_many,
    convert_one,
    output_filename_from_csv_path,
    resolve_csv_files,
    resolve_output_path,
)
from pipeline_stage_runner import StageProcessResult, run_daily_stage

from .common import (
    download_url,
    job_input_path,
    normalize_upload_job_id,
    now_seconds,
    save_upload_file,
)
from .retention import finish_daily_job


logger = logging.getLogger(__name__)
REPORT_1_JOBS: dict[str, dict[str, object]] = {}
REPORT_1_JOBS_LOCK = threading.Lock()
REPORT_1_EXECUTOR = ThreadPoolExecutor(max_workers=1, thread_name_prefix="report-1")
REPORT_1_EXCEL_TIMEOUT_SECONDS = 25 * 60


class ConvertPathRequest(BaseModel):
    input_path: str = Field(default="input-today")
    output_path: str | None = None
    delimiter: str | None = None
    encoding: str | None = None
    normalize_headers: bool = True
    keep_empty: bool = False
    drop_empty_columns: bool = False
    dedupe: bool = False
    infer_types: bool = False
    combine: bool = False
    refresh_template: bool = False


def set_report_1_job(job_id: str, **updates: object) -> None:
    with REPORT_1_JOBS_LOCK:
        job = REPORT_1_JOBS.get(job_id)
        if not job:
            return
        job.update(updates)
        job["updated_at"] = now_seconds()
        finish_daily_job(job_id, updates.get("status"))


def _get_report_1_job(job_id: str) -> dict[str, object] | None:
    with REPORT_1_JOBS_LOCK:
        job = REPORT_1_JOBS.get(job_id)
        return dict(job) if job else None


def create_router(
    *,
    app_root: Path,
    frontend_page: Callable[[str], FileResponse],
    job_directory: Callable[[str], Path],
    initialized_com_thread: Callable[[], contextlib.AbstractContextManager[None]],
    run_locked_excel_stage: Callable[..., StageProcessResult],
    run_with_excel_watchdog: Callable[..., dict[str, object] | None],
) -> APIRouter:
    router = APIRouter()

    def _resolve_path(value: str | Path) -> Path:
        path = Path(value)
        if path.is_absolute():
            return path
        return (app_root / path).resolve()

    def _run_conversion(
        input_path: Path,
        output_path: Path | None,
        request: ConvertPathRequest,
        lookup_workbook: Path | None = None,
    ) -> dict[str, object]:
        csv_files = resolve_csv_files(input_path)
        args = SimpleNamespace(output=output_path, combine=request.combine)
        resolved_output = resolve_output_path(input_path, csv_files, args).resolve()
        options = ConvertOptions(
            output=resolved_output,
            delimiter=request.delimiter,
            encoding=request.encoding,
            normalize_headers=request.normalize_headers,
            keep_empty=request.keep_empty,
            drop_empty_columns=request.drop_empty_columns,
            dedupe=request.dedupe,
            infer_types=request.infer_types,
            combine=request.combine,
            refresh_template=request.refresh_template,
            lookup_workbook=lookup_workbook,
        )

        stdout = io.StringIO()
        stderr = io.StringIO()
        started = time.perf_counter()
        with contextlib.redirect_stdout(stdout), contextlib.redirect_stderr(stderr):
            with initialized_com_thread():
                if len(csv_files) == 1 and input_path.is_file():
                    convert_one(csv_files[0], resolved_output, options)
                    output_files = [resolved_output]
                else:
                    convert_many(csv_files, options)
                    if request.combine:
                        output_files = [resolved_output]
                    else:
                        output_files = [
                            resolved_output / output_filename_from_csv_path(csv_path)
                            for csv_path in csv_files
                        ]
        elapsed_seconds = time.perf_counter() - started

        return {
            "elapsed_seconds": round(elapsed_seconds, 3),
            "input_files": [str(path) for path in csv_files],
            "output_path": str(resolved_output),
            "output_files": [str(path) for path in output_files],
            "stdout": stdout.getvalue().strip(),
            "stderr": stderr.getvalue().strip(),
            "refresh_template": request.refresh_template,
        }

    def _run_report_1_upload_job(
        job_id: str,
        input_path: Path,
        lookup_workbook_path: Path,
        output_path: Path,
        conversion_request: ConvertPathRequest,
    ) -> None:
        set_report_1_job(job_id, status="running", started_at=now_seconds())

        def work() -> dict[str, object]:
            result = run_daily_stage(
                input_path,
                lookup_workbook_path,
                output_path,
                conversion_request.refresh_template,
                delimiter=conversion_request.delimiter,
                encoding=conversion_request.encoding,
                normalize_headers=conversion_request.normalize_headers,
                keep_empty=conversion_request.keep_empty,
                drop_empty_columns=conversion_request.drop_empty_columns,
                dedupe=conversion_request.dedupe,
                infer_types=conversion_request.infer_types,
                timeout_seconds=REPORT_1_EXCEL_TIMEOUT_SECONDS,
            )
            return {
                "elapsed_seconds": round(result.elapsed_seconds, 3),
                "stdout": result.stdout,
                "stderr": result.stderr,
            }

        result = run_with_excel_watchdog(
            "Report 1",
            job_id,
            set_report_1_job,
            output_path.parent,
            REPORT_1_EXCEL_TIMEOUT_SECONDS,
            work,
        )
        if result is None:
            return
        set_report_1_job(
            job_id,
            status="succeeded",
            completed_at=now_seconds(),
            elapsed_seconds=result["elapsed_seconds"],
            filename=output_path.name,
            output_file=str(output_path),
            refresh_template=conversion_request.refresh_template,
            stdout=result.get("stdout", ""),
            stderr=result.get("stderr", ""),
        )

    @router.get("/report-1")
    def upload_page() -> FileResponse:
        return frontend_page("index.html")

    @router.get("/jobs/report-1/{job_id}")
    def report_1_job_status(request: Request, job_id: str) -> dict[str, object]:
        try:
            uuid.UUID(job_id)
        except ValueError as exc:
            raise HTTPException(status_code=404, detail="Job not found.") from exc

        job = _get_report_1_job(job_id)
        if not job:
            raise HTTPException(status_code=404, detail="Job not found.")

        response = {
            "job_id": job_id,
            "status": job["status"],
            "created_at": job["created_at"],
            "updated_at": job["updated_at"],
            "raw_data_filename": job.get("raw_data_filename"),
            "yesterday_cleaned_data_filename": job.get("yesterday_cleaned_data_filename"),
            "filename": job.get("filename"),
            "elapsed_seconds": job.get("elapsed_seconds"),
            "refresh_template": job.get("refresh_template"),
            "error": job.get("error"),
            "downloaded": job.get("downloaded", False),
            "downloaded_at": job.get("downloaded_at"),
        }
        if job.get("status") == "succeeded" and job.get("filename") and not job.get("downloaded"):
            response["success"] = True
            response["message"] = "CSV converted successfully."
            response["download_url"] = download_url(request, job_id, str(job["filename"]))
        return response

    @router.post("/convert/path")
    async def convert_path(request: ConvertPathRequest) -> dict[str, object]:
        input_path = _resolve_path(request.input_path)
        output_path = _resolve_path(request.output_path) if request.output_path else None
        try:
            return await run_in_threadpool(_run_conversion, input_path, output_path, request)
        except Exception as exc:
            logger.exception("Path conversion failed for input %s", input_path)
            raise HTTPException(status_code=400, detail=str(exc)) from exc

    @router.post("/convert/upload/jobs")
    async def start_report_1_upload_job(
        request: Request,
        raw_data: UploadFile = File(...),
        yesterday_cleaned_data: UploadFile = File(...),
        job_id: str | None = Form(default=None),
        delimiter: str | None = Form(default=None),
        encoding: str | None = Form(default=None),
        normalize_headers: bool = Form(default=True),
        keep_empty: bool = Form(default=False),
        drop_empty_columns: bool = Form(default=False),
        dedupe: bool = Form(default=False),
        infer_types: bool = Form(default=False),
        refresh_template: bool = Form(default=False),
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

        job_id = normalize_upload_job_id(job_id)
        with REPORT_1_JOBS_LOCK:
            if job_id in REPORT_1_JOBS:
                raise HTTPException(status_code=409, detail="Report 1 job already exists.")
            job_dir = job_directory(job_id)
            REPORT_1_JOBS[job_id] = {
                "status": "uploading",
                "created_at": now_seconds(),
                "updated_at": now_seconds(),
            }

        job_dir.mkdir(parents=True, exist_ok=True)
        input_path = job_input_path(job_dir, "raw-data", raw_data.filename)
        lookup_workbook_path = job_input_path(
            job_dir, "daily-reference", yesterday_cleaned_data.filename
        )
        output_filename = output_filename_from_csv_path(input_path)
        output_path = (job_dir / output_filename).resolve()

        try:
            await save_upload_file(raw_data, input_path)
            await save_upload_file(yesterday_cleaned_data, lookup_workbook_path)
        except CancelledError:
            set_report_1_job(job_id, status="failed", completed_at=now_seconds())
            raise
        except Exception as exc:
            logger.exception("Report 1 upload save failed for job %s", job_id)
            set_report_1_job(
                job_id,
                status="failed",
                completed_at=now_seconds(),
                error=str(exc),
            )
            raise HTTPException(status_code=400, detail=str(exc)) from exc

        conversion_request = ConvertPathRequest(
            input_path=str(input_path),
            output_path=str(output_path),
            delimiter=delimiter or None,
            encoding=encoding or None,
            normalize_headers=normalize_headers,
            keep_empty=keep_empty,
            drop_empty_columns=drop_empty_columns,
            dedupe=dedupe,
            infer_types=infer_types,
            refresh_template=refresh_template,
        )

        with REPORT_1_JOBS_LOCK:
            REPORT_1_JOBS[job_id].update(
                {
                    "status": "queued",
                    "updated_at": now_seconds(),
                    "raw_data_filename": input_path.name,
                    "yesterday_cleaned_data_filename": lookup_workbook_path.name,
                    "filename": output_path.name,
                    "refresh_template": refresh_template,
                }
            )

        REPORT_1_EXECUTOR.submit(
            _run_report_1_upload_job,
            job_id,
            input_path,
            lookup_workbook_path,
            output_path,
            conversion_request,
        )

        return {
            "success": True,
            "message": "Report 1 conversion queued.",
            "job_id": job_id,
            "status": "queued",
            "status_url": f"/jobs/report-1/{job_id}",
            "filename": output_path.name,
            "raw_data_filename": input_path.name,
            "yesterday_cleaned_data_filename": lookup_workbook_path.name,
            "refresh_template": refresh_template,
        }

    @router.post("/convert/upload")
    async def convert_upload(
        request: Request,
        raw_data: UploadFile = File(...),
        yesterday_cleaned_data: UploadFile = File(...),
        delimiter: str | None = Form(default=None),
        encoding: str | None = Form(default=None),
        normalize_headers: bool = Form(default=True),
        keep_empty: bool = Form(default=False),
        drop_empty_columns: bool = Form(default=False),
        dedupe: bool = Form(default=False),
        infer_types: bool = Form(default=False),
        refresh_template: bool = Form(default=False),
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

        job_dir = job_directory(uuid.uuid4().hex)
        job_dir.mkdir(parents=True, exist_ok=True)
        input_path = job_input_path(job_dir, "raw-data", raw_data.filename)
        lookup_workbook_path = job_input_path(
            job_dir, "daily-reference", yesterday_cleaned_data.filename
        )
        output_filename = output_filename_from_csv_path(input_path)
        output_path = (job_dir / output_filename).resolve()

        try:
            await save_upload_file(raw_data, input_path)
            await save_upload_file(yesterday_cleaned_data, lookup_workbook_path)

            conversion_request = ConvertPathRequest(
                input_path=str(input_path),
                output_path=str(output_path),
                delimiter=delimiter or None,
                encoding=encoding or None,
                normalize_headers=normalize_headers,
                keep_empty=keep_empty,
                drop_empty_columns=drop_empty_columns,
                dedupe=dedupe,
                infer_types=infer_types,
                refresh_template=refresh_template,
            )
            stage_result = await run_in_threadpool(
                run_locked_excel_stage,
                run_daily_stage,
                REPORT_1_EXCEL_TIMEOUT_SECONDS,
                input_path,
                lookup_workbook_path,
                output_path,
                conversion_request.refresh_template,
                conversion_request.delimiter,
                conversion_request.encoding,
                conversion_request.normalize_headers,
                conversion_request.keep_empty,
                conversion_request.drop_empty_columns,
                conversion_request.dedupe,
                conversion_request.infer_types,
                REPORT_1_EXCEL_TIMEOUT_SECONDS,
            )
            result = {"elapsed_seconds": round(stage_result.elapsed_seconds, 3)}
        except CancelledError:
            finish_daily_job(job_dir.name, "failed")
            raise
        except Exception as exc:
            finish_daily_job(job_dir.name, "failed")
            logger.exception("Report 1 upload conversion failed for job %s", job_dir.name)
            raise HTTPException(status_code=400, detail=str(exc)) from exc

        finish_daily_job(job_dir.name, "succeeded")
        return {
            "success": True,
            "message": "CSV converted successfully.",
            "elapsed_seconds": result["elapsed_seconds"],
            "filename": output_path.name,
            "raw_data_filename": input_path.name,
            "yesterday_cleaned_data_filename": lookup_workbook_path.name,
            "output_file": str(output_path),
            "download_url": download_url(request, job_dir.name, output_path.name),
            "refresh_template": refresh_template,
        }

    return router
