from __future__ import annotations

import asyncio
import contextlib
import logging
import os
import subprocess
import threading
import uuid
from pathlib import Path

from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles

from report_excel.automation_lock import excel_process_lock as _excel_process_lock
from report_web import email, pipeline, report_1, report_2, report_3, report_4, retention
from report_web.common import now_seconds as _now_seconds
from weekly import api as weekly_api
from weekly.api import router as weekly_router


logger = logging.getLogger(__name__)
APP_ROOT = Path(__file__).resolve().parent
CONVERSION_OUTPUT_DIR = Path("output-today")
ONGOING_CONVERSION_OUTPUT_DIR = Path("output-outgoing")
IPHONE_CONVERSION_OUTPUT_DIR = Path("output-iphone")
IDE_CONVERSION_OUTPUT_DIR = Path("output-ide")
PIPELINE_CONVERSION_OUTPUT_DIR = Path("output-pipeline")
API_WORK_DIR = Path("output-today/api")
SCREENSHOT_DIR = Path(os.getenv("SCREENSHOT_ROOT", str(APP_ROOT / "screenshots"))).resolve()
RUNTIME_DIRS = (
    Path("input-today"),
    CONVERSION_OUTPUT_DIR,
    ONGOING_CONVERSION_OUTPUT_DIR,
    IPHONE_CONVERSION_OUTPUT_DIR,
    IDE_CONVERSION_OUTPUT_DIR,
    PIPELINE_CONVERSION_OUTPUT_DIR,
    Path("vlookup-yesterday"),
    API_WORK_DIR,
    *email.EMAIL_WORK_DIRS.values(),
    SCREENSHOT_DIR,
)


def ensure_runtime_directories() -> None:
    for directory in RUNTIME_DIRS:
        (APP_ROOT / directory).mkdir(parents=True, exist_ok=True)


ensure_runtime_directories()

EXCEL_COM_LOCK = threading.RLock()


@contextlib.asynccontextmanager
async def app_lifespan(_app):
    interval = retention.retention_seconds("SWEEP", 15 * 60)
    stop = asyncio.Event()

    async def cleanup_loop():
        while not stop.is_set():
            try:
                await asyncio.to_thread(_sweep_web_jobs)
            except Exception:
                logger.exception("Temporary web job cleanup failed")
            try:
                await asyncio.wait_for(stop.wait(), timeout=interval)
            except TimeoutError:
                pass

    task = asyncio.create_task(cleanup_loop())
    try:
        yield
    finally:
        stop.set()
        await task


app = FastAPI(
    title="Report CSV Parser API",
    version="1.0.0",
    lifespan=app_lifespan,
)
app.mount("/static", StaticFiles(directory=APP_ROOT / "static"), name="static")
app.mount("/screenshots", StaticFiles(directory=SCREENSHOT_DIR), name="screenshots")
app.include_router(weekly_router)


@contextlib.contextmanager
def _initialized_com_thread():
    """Initialize Windows COM for worker threads that automate Excel."""
    with EXCEL_COM_LOCK:
        with _excel_process_lock(pipeline.PIPELINE_EXCEL_TIMEOUT_SECONDS):
            try:
                import pythoncom  # type: ignore
            except ImportError:
                yield
                return

            pythoncom.CoInitialize()
            try:
                yield
            finally:
                pythoncom.CoUninitialize()


@contextlib.contextmanager
def _locked_excel(timeout_seconds: int):
    with EXCEL_COM_LOCK:
        with _excel_process_lock(timeout_seconds):
            yield


def _run_locked_excel_stage(stage_callable, timeout_seconds: int, *args):
    """Run an isolated Excel stage while honoring the server-wide queue."""
    with _locked_excel(timeout_seconds):
        return stage_callable(*args)


def _api_job_directory(job_id: str) -> Path:
    return (APP_ROOT / API_WORK_DIR).resolve() / job_id


def _start_api_job_directory(job_id: str) -> Path:
    try:
        return retention.start_daily_job(APP_ROOT / API_WORK_DIR, job_id)
    except FileExistsError as exc:
        raise HTTPException(status_code=409, detail="Web job already exists.") from exc


def _sweep_web_jobs() -> None:
    retention.sweep(APP_ROOT / API_WORK_DIR, on_expire=_mark_job_expired)
    retention.sweep(weekly_api.JOB_ROOT)
    cutoff = _now_seconds() - retention.retention_seconds("FAILED", 3600)
    for jobs, lock in _daily_job_stores():
        with lock:
            stale_statuses = [
                job_id
                for job_id, job in jobs.items()
                if job["updated_at"] <= cutoff
                and (
                    job.get("downloaded")
                    or (job["status"] == "failed" and not _api_job_directory(job_id).exists())
                )
            ]
            for job_id in stale_statuses:
                del jobs[job_id]


def _daily_job_stores():
    return (
        (report_1.REPORT_1_JOBS, report_1.REPORT_1_JOBS_LOCK),
        (report_2.REPORT_2_JOBS, report_2.REPORT_2_JOBS_LOCK),
        (report_3.REPORT_3_JOBS, report_3.REPORT_3_JOBS_LOCK),
        (report_4.REPORT_4_JOBS, report_4.REPORT_4_JOBS_LOCK),
        (pipeline.PIPELINE_JOBS, pipeline.PIPELINE_JOBS_LOCK),
    )


def _mark_job_expired(job_id: str) -> None:
    for jobs, lock in _daily_job_stores():
        with lock:
            if not _api_job_directory(job_id).exists():
                jobs.pop(job_id, None)


def _mark_job_downloaded(job_id: str) -> None:
    now = _now_seconds()
    for jobs, lock in _daily_job_stores():
        with lock:
            if (job := jobs.get(job_id)) is not None:
                jobs[job_id] = {
                    "status": "succeeded",
                    "created_at": job["created_at"],
                    "updated_at": now,
                    "downloaded": True,
                    "downloaded_at": now,
                }


def _terminate_excel_processes(reason: str) -> None:
    try:
        result = subprocess.run(
            ["taskkill.exe", "/F", "/IM", "EXCEL.EXE"],
            capture_output=True,
            text=True,
            check=False,
        )
        if result.returncode == 0:
            logger.warning("Stopped Excel processes %s.", reason)
    except Exception:
        logger.exception("Failed to stop Excel processes %s.", reason)


def _cleanup_excel_lock_markers(directory: Path) -> None:
    try:
        for lock_file in directory.rglob("~$*.xlsx"):
            try:
                lock_file.unlink()
            except FileNotFoundError:
                pass
            except Exception:
                logger.warning("Could not remove Excel lock marker: %s", lock_file, exc_info=True)
    except Exception:
        logger.warning("Could not scan Excel lock markers in %s", directory, exc_info=True)


def _run_with_excel_watchdog(
    job_label: str,
    job_id: str,
    set_job,
    cleanup_dir: Path,
    timeout_seconds: int,
    work,
) -> dict[str, object] | None:
    timed_out = threading.Event()
    failed = False

    def expire_job() -> None:
        timed_out.set()
        error = (
            f"Excel processing exceeded {timeout_seconds // 60} minutes. "
            "The workbook may be too large or Excel may be waiting on a hidden dialog."
        )
        logger.error("%s background conversion timed out for job %s", job_label, job_id)
        set_job(
            job_id,
            status="failed",
            completed_at=_now_seconds(),
            error=error,
        )
        _terminate_excel_processes(f"after {job_label} job {job_id} timed out")

    try:
        with retention.working(cleanup_dir), EXCEL_COM_LOCK:
            with _excel_process_lock(timeout_seconds):
                timeout_timer = threading.Timer(timeout_seconds, expire_job)
                timeout_timer.daemon = True
                timeout_timer.start()
                try:
                    result = work()
                    if timed_out.is_set():
                        return None
                    return result
                except Exception as exc:
                    failed = True
                    logger.exception("%s background conversion failed for job %s", job_label, job_id)
                    if not timed_out.is_set():
                        set_job(
                            job_id,
                            status="failed",
                            completed_at=_now_seconds(),
                            error=str(exc),
                        )
                    return None
                finally:
                    timeout_timer.cancel()
                    if timed_out.is_set() or failed:
                        _terminate_excel_processes(f"after failed {job_label} job {job_id}")
                    _cleanup_excel_lock_markers(cleanup_dir)
    except Exception as exc:
        logger.exception("%s could not acquire the Excel automation lock for job %s", job_label, job_id)
        set_job(
            job_id,
            status="failed",
            completed_at=_now_seconds(),
            error=str(exc),
        )
        return None


FRONTEND_PAGE_HEADERS = {
    "Cache-Control": "no-store, max-age=0",
    "Pragma": "no-cache",
}


def frontend_page(filename: str) -> FileResponse:
    return FileResponse(
        APP_ROOT / "templates" / filename,
        media_type="text/html",
        headers=FRONTEND_PAGE_HEADERS,
    )


@app.get("/")
def home() -> RedirectResponse:
    return RedirectResponse(url="/report-1", status_code=302)


@app.get("/weekly")
def weekly_page() -> FileResponse:
    return frontend_page("weekly.html")


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.get("/outputs/{job_id}/{filename}")
@app.head("/outputs/{job_id}/{filename}", include_in_schema=False)
def download_output(job_id: str, filename: str) -> FileResponse:
    try:
        job_id = uuid.UUID(job_id).hex
    except ValueError as exc:
        raise HTTPException(status_code=404, detail="Output file not found.") from exc

    safe_filename = Path(filename).name
    if safe_filename != filename or Path(filename).suffix.lower() not in {".xlsx", ".zip"}:
        raise HTTPException(status_code=404, detail="Output file not found.")

    job_dir = _api_job_directory(job_id)
    output_path = (job_dir / safe_filename).resolve()
    if output_path.parent != job_dir or not output_path.is_file():
        raise HTTPException(status_code=404, detail="Output file not found.")

    media_type = (
        "application/zip"
        if output_path.suffix.lower() == ".zip"
        else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    return retention.JobFileResponse(
        output_path,
        media_type=media_type,
        filename=output_path.name,
        job=job_dir,
        final=True,
        on_download=lambda: _mark_job_downloaded(job_id),
        expired_detail="Output file not found.",
    )


app.include_router(
    report_1.create_router(
        app_root=APP_ROOT,
        frontend_page=frontend_page,
        job_directory=_start_api_job_directory,
        initialized_com_thread=_initialized_com_thread,
        run_locked_excel_stage=_run_locked_excel_stage,
        run_with_excel_watchdog=_run_with_excel_watchdog,
    )
)

for report in (report_2, report_3):
    app.include_router(
        report.create_router(
            frontend_page=frontend_page,
            job_directory=_start_api_job_directory,
            run_locked_excel_stage=_run_locked_excel_stage,
            run_with_excel_watchdog=_run_with_excel_watchdog,
        )
    )

app.include_router(
    report_4.create_router(
        frontend_page=frontend_page,
        job_directory=_start_api_job_directory,
        run_with_excel_watchdog=_run_with_excel_watchdog,
    )
)

app.include_router(
    pipeline.create_router(
        frontend_page=frontend_page,
        job_directory=_start_api_job_directory,
        locked_excel=_locked_excel,
        run_with_excel_watchdog=_run_with_excel_watchdog,
    )
)

app.include_router(email.create_router(app_root=APP_ROOT, frontend_page=frontend_page))
