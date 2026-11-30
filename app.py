from __future__ import annotations

import contextlib
import logging
import os
import shutil
import subprocess
import threading
import time
import uuid
from pathlib import Path

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from starlette.background import BackgroundTask

from report_excel.automation_lock import excel_process_lock as _excel_process_lock
from send_report_1_email import LEGEND_CAPTURE_SCALE, TABLE_CAPTURE_SCALE, discover_pivot_ranges, excel_range_to_png, send_report_email
from send_report_2_email import REPORT_2_IMAGE_IDS, report_2_ranges
from send_report_3_email import report_3_target_complete_range
from send_report_4_email import REPORT_4_IMAGE_IDS, report_4_ranges
from screenshot_upload import report_screenshot_targets, replace_inline_image_sources
from report_web import pipeline, report_1, report_2, report_3, report_4
from report_web.common import (
    now_seconds as _now_seconds,
    save_upload_file as _save_upload_file,
)
from weekly.api import router as weekly_router


logger = logging.getLogger(__name__)
APP_ROOT = Path(__file__).resolve().parent
CONVERSION_OUTPUT_DIR = Path("output-today")
ONGOING_CONVERSION_OUTPUT_DIR = Path("output-outgoing")
IPHONE_CONVERSION_OUTPUT_DIR = Path("output-iphone")
IDE_CONVERSION_OUTPUT_DIR = Path("output-ide")
PIPELINE_CONVERSION_OUTPUT_DIR = Path("output-pipeline")
API_WORK_DIR = Path("output-today/api")
EMAIL_WORK_DIR = Path("output-today/email")
EMAIL_2_WORK_DIR = Path("output-outgoing/email")
EMAIL_3_WORK_DIR = Path("output-iphone/email")
EMAIL_4_WORK_DIR = Path("output-ide/email")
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
    EMAIL_WORK_DIR,
    EMAIL_2_WORK_DIR,
    EMAIL_3_WORK_DIR,
    EMAIL_4_WORK_DIR,
    SCREENSHOT_DIR,
)


def ensure_runtime_directories() -> None:
    for directory in RUNTIME_DIRS:
        (APP_ROOT / directory).mkdir(parents=True, exist_ok=True)


ensure_runtime_directories()

EXCEL_COM_LOCK = threading.RLock()

app = FastAPI(
    title="Report CSV Parser API",
    version="1.0.0",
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
    return (APP_ROOT / API_WORK_DIR / job_id).resolve()


def _prepared_email_result(
    result: dict[str, object],
    message: str,
    content_ids: tuple[str, ...],
    recipient: str,
    subject: str,
) -> dict[str, object]:
    public_images = [str(url) for url in result.get("public_images", [])]
    result.update(
        status="prepared",
        message="Screenshots published. Run the local sender while connected to the VPN.",
        email_message=replace_inline_image_sources(message, list(content_ids), public_images),
        recipient=recipient,
        subject=subject,
        smtp_delivery_required=True,
    )
    return result


def _run_email_report(
    workbook_path: Path,
    image_dir: Path,
    recipient: str,
    subject: str,
    message: str,
    dry_run: bool,
) -> dict[str, object]:
    started = time.perf_counter()
    ranges = discover_pivot_ranges(workbook_path)
    targets = report_screenshot_targets(APP_ROOT, 1, len(ranges))
    images = []
    for (cell_range, content_id), (public_path, public_url) in zip(ranges, targets):
        excel_range_to_png(workbook_path, public_path, "PIVOT", cell_range, scale=LEGEND_CAPTURE_SCALE if "legend" in content_id else TABLE_CAPTURE_SCALE, trim_whitespace="legend" in content_id)
        images.append((public_path, content_id, cell_range, public_url))
    result: dict[str, object] = {
        "image_filenames": [image_path.name for image_path, _, _, _ in images],
        "ranges": [cell_range for _, _, cell_range, _ in images],
        "public_images": [public_url for _, _, _, public_url in images],
        "elapsed_seconds": round(time.perf_counter() - started, 3),
    }
    if dry_run:
        result["status"] = "preview_created"
        result["message"] = "Screenshots published. SMTP was skipped because dry_run=true."
        return result

    public_message = replace_inline_image_sources(
        message,
        [content_id for _, content_id, _, _ in images],
        [public_url for _, _, _, public_url in images],
    )
    smtp_endpoint = os.getenv(
        "SMTP_API_URL",
        "http://10.34.144.197/secm-portal/smtp/api_send_email",
    )
    send_report_email(smtp_endpoint, recipient, subject, public_message, workbook_path, timeout=60, image_paths=[path for path, _, _, _ in images])
    result["status"] = "sent"
    result["message"] = "Screenshots published and sent through the SMTP API."
    result["elapsed_seconds"] = round(time.perf_counter() - started, 3)
    return result


def _run_email_report_2(workbook_path: Path, image_path: Path, recipient: str, subject: str, message: str, dry_run: bool) -> dict[str, object]:
    started = time.perf_counter()
    images = []
    ranges = report_2_ranges(workbook_path)
    targets = report_screenshot_targets(APP_ROOT, 2, len(ranges))
    for (cell_range, content_id), (output_path, public_url) in zip(ranges, targets):
        excel_range_to_png(workbook_path, output_path, "PIVOT", cell_range, scale=LEGEND_CAPTURE_SCALE if "legend" in content_id else TABLE_CAPTURE_SCALE, trim_whitespace="legend" in content_id)
        images.append((output_path, content_id, cell_range, public_url))
    result: dict[str, object] = {"image_filenames": [path.name for path, _, _, _ in images], "ranges": [cell_range for _, _, cell_range, _ in images], "public_images": [url for _, _, _, url in images], "elapsed_seconds": round(time.perf_counter() - started, 3)}
    if dry_run:
        result.update(status="preview_created", message="Report 2 screenshots published. SMTP was skipped because dry_run=true.")
        return result
    public_message = replace_inline_image_sources(message, [content_id for _, content_id, _, _ in images], [url for _, _, _, url in images])
    send_report_email(os.getenv("SMTP_API_URL", "http://10.34.144.197/secm-portal/smtp/api_send_email"), recipient, subject, public_message, workbook_path, timeout=60, image_paths=[path for path, _, _, _ in images])
    result.update(status="sent", message="Report 2 screenshots published and sent through the SMTP API.")
    return result


def _run_email_report_3(workbook_path: Path, image_path: Path, recipient: str, subject: str, message: str, dry_run: bool) -> dict[str, object]:
    started = time.perf_counter()
    cell_range = report_3_target_complete_range(workbook_path)
    public_path, public_url = report_screenshot_targets(APP_ROOT, 3, 1)[0]
    excel_range_to_png(workbook_path, public_path, "PIVOT", cell_range, scale=TABLE_CAPTURE_SCALE)
    result: dict[str, object] = {"image_filename": public_path.name, "range": cell_range, "public_images": [public_url], "elapsed_seconds": round(time.perf_counter() - started, 3)}
    if dry_run:
        result.update(status="preview_created", message="Report 3 screenshot published. SMTP was skipped because dry_run=true.")
        return result
    public_message = replace_inline_image_sources(message, ["report-3-pivot"], [public_url])
    send_report_email(os.getenv("SMTP_API_URL", "http://10.34.144.197/secm-portal/smtp/api_send_email"), recipient, subject, public_message, workbook_path, timeout=60, image_paths=[public_path])
    result.update(status="sent", message="Report 3 screenshot published and sent through the SMTP API.")
    return result


def _run_email_report_4(workbook_path: Path, image_path: Path, recipient: str, subject: str, message: str, dry_run: bool) -> dict[str, object]:
    started = time.perf_counter()
    images = []
    ranges = report_4_ranges(workbook_path)
    targets = report_screenshot_targets(APP_ROOT, 4, len(ranges))
    for (cell_range, content_id), (output_path, public_url) in zip(ranges, targets):
        excel_range_to_png(workbook_path, output_path, "PIVOT", cell_range, scale=LEGEND_CAPTURE_SCALE if "legend" in content_id else TABLE_CAPTURE_SCALE, trim_whitespace="legend" in content_id)
        images.append((output_path, content_id, cell_range, public_url))
    result: dict[str, object] = {"image_filenames": [path.name for path, _, _, _ in images], "ranges": [cell_range for _, _, cell_range, _ in images], "public_images": [url for _, _, _, url in images], "elapsed_seconds": round(time.perf_counter() - started, 3)}
    if dry_run:
        result.update(status="preview_created", message="Report 4 screenshots published. SMTP was skipped because dry_run=true.")
        return result
    public_message = replace_inline_image_sources(message, [content_id for _, content_id, _, _ in images], [url for _, _, _, url in images])
    send_report_email(os.getenv("SMTP_API_URL", "http://10.34.144.197/secm-portal/smtp/api_send_email"), recipient, subject, public_message, workbook_path, timeout=60, image_paths=[path for path, _, _, _ in images])
    result.update(status="sent", message="Report 4 screenshots published and sent through the SMTP API.")
    return result


def _mark_job_downloaded(job_id: str) -> None:
    updates = {
        "downloaded": True,
        "downloaded_at": _now_seconds(),
    }
    report_1.set_report_1_job(job_id, **updates)
    report_2.set_report_2_job(job_id, **updates)
    report_3.set_report_3_job(job_id, **updates)
    report_4.set_report_4_job(job_id, **updates)
    pipeline.set_pipeline_job(job_id, **updates)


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


def _delete_job_dir_after_download(job_id: str, job_dir: Path) -> None:
    api_root = (APP_ROOT / API_WORK_DIR).resolve()
    resolved_job_dir = job_dir.resolve()
    if resolved_job_dir.parent != api_root:
        logger.error("Refusing to delete unexpected download directory: %s", resolved_job_dir)
        return

    _mark_job_downloaded(job_id)
    for attempt in range(1, 9):
        try:
            _cleanup_excel_lock_markers(resolved_job_dir)
            shutil.rmtree(resolved_job_dir)
            logger.info("Deleted job directory after download: %s", resolved_job_dir)
            return
        except FileNotFoundError:
            return
        except Exception:
            if attempt == 8:
                logger.exception("Could not delete job directory after download: %s", resolved_job_dir)
                return
            time.sleep(1.5)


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
        with EXCEL_COM_LOCK:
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


@app.get("/email-report-1")
def email_report_page() -> FileResponse:
    return frontend_page("email-report.html")


@app.get("/email-report")
def legacy_email_report_page() -> RedirectResponse:
    return RedirectResponse(url="/email-report-1", status_code=307)


@app.get("/email-report-2")
def email_report_2_page() -> FileResponse:
    return frontend_page("email-report-2.html")


@app.get("/email-report-3")
def email_report_3_page() -> FileResponse:
    return frontend_page("email-report-3.html")


@app.get("/email-report-4")
def email_report_4_page() -> FileResponse:
    return frontend_page("email-report-4.html")


@app.get("/tools/local_send_report_email.py")
def download_local_email_sender() -> FileResponse:
    script_path = APP_ROOT / "local_send_report_email.py"
    return FileResponse(script_path, media_type="text/x-python", filename=script_path.name)


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.post("/email-report-1/send")
@app.post("/email-report/send")
async def send_email_report(
    workbook: UploadFile = File(...),
    recipient: str = Form(...),
    subject: str = Form(default="Daily Tracking Report 1"),
    message: str = Form(default="<p>Daily Tracking Report 1</p><p><img src=\"cid:target-complete-table\" alt=\"Target complete table\"></p><p><img src=\"cid:target-complete-legend\" alt=\"Target complete legend\"></p><p><img src=\"cid:target-after-table\" alt=\"Target after table\"></p><p><img src=\"cid:target-after-legend\" alt=\"Target after legend\"></p>"),
    dry_run: bool = Form(default=True),
) -> dict[str, object]:
    if not workbook.filename or not workbook.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="workbook must be an .xlsx or .xlsm file.")
    if not recipient.strip():
        raise HTTPException(status_code=400, detail="recipient is required.")
    required_content_ids = ("target-complete-table", "target-complete-legend", "target-after-table", "target-after-legend")
    if any(f"cid:{content_id}" not in message for content_id in required_content_ids):
        raise HTTPException(status_code=400, detail="message must contain all four target image Content-IDs for inline Outlook rendering.")

    job_dir = (APP_ROOT / EMAIL_WORK_DIR / uuid.uuid4().hex).resolve()
    job_dir.mkdir(parents=True, exist_ok=True)
    workbook_path = job_dir / Path(workbook.filename).name
    image_dir = job_dir / "images"
    try:
        await _save_upload_file(workbook, workbook_path)
        result = await run_in_threadpool(
            _run_email_report,
            workbook_path,
            image_dir,
            recipient.strip(),
            subject.strip(),
            message,
            True,
        )
        result["image_dir"] = str(image_dir)
        return _prepared_email_result(result, message, required_content_ids, recipient.strip(), subject.strip())
    except Exception as exc:
        logger.exception("Email report failed for %s", workbook_path)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/email-report-2/send")
async def send_email_report_2(
    workbook: UploadFile = File(...),
    recipient: str = Form(...),
    subject: str = Form(default="Daily Tracking Report 2 Ongoing"),
    message: str = Form(default='<p>Daily Tracking Report 2 Ongoing</p><p><img src="cid:report-2-ongoing-table" alt="Report 2 ongoing table"></p><p><img src="cid:report-2-ongoing-legend" alt="Report 2 ongoing legend"></p><p><img src="cid:report-2-after-table" alt="Report 2 target after table"></p><p><img src="cid:report-2-after-legend" alt="Report 2 target after legend"></p><p><img src="cid:report-2-aging-table" alt="Report 2 order aging table"></p>'),
    dry_run: bool = Form(default=True),
) -> dict[str, object]:
    if not workbook.filename or not workbook.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="workbook must be an .xlsx or .xlsm file.")
    if not recipient.strip():
        raise HTTPException(status_code=400, detail="recipient is required.")
    if any(f"cid:{content_id}" not in message for content_id in REPORT_2_IMAGE_IDS):
        raise HTTPException(status_code=400, detail="message must contain all five Report 2 image Content-IDs for inline Outlook rendering.")

    job_dir = (APP_ROOT / EMAIL_2_WORK_DIR / uuid.uuid4().hex).resolve()
    job_dir.mkdir(parents=True, exist_ok=True)
    workbook_path = job_dir / Path(workbook.filename).name
    image_path = job_dir / f"{workbook_path.stem} - report-2-pivot.png"
    try:
        await _save_upload_file(workbook, workbook_path)
        result = await run_in_threadpool(_run_email_report_2, workbook_path, image_path, recipient.strip(), subject.strip(), message, True)
        result["image_path"] = str(image_path)
        return _prepared_email_result(result, message, REPORT_2_IMAGE_IDS, recipient.strip(), subject.strip())
    except Exception as exc:
        logger.exception("Report 2 email failed for %s", workbook_path)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/email-report-3/send")
async def send_email_report_3(
    workbook: UploadFile = File(...),
    recipient: str = Form(...),
    subject: str = Form(default="Daily Tracking Report 3 iPhone"),
    message: str = Form(default='<p>Daily Tracking Report 3 iPhone</p><p><img src="cid:report-3-pivot" alt="Report 3 iPhone PIVOT"></p>'),
    dry_run: bool = Form(default=True),
) -> dict[str, object]:
    if not workbook.filename or not workbook.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="workbook must be an .xlsx or .xlsm file.")
    if not recipient.strip():
        raise HTTPException(status_code=400, detail="recipient is required.")
    if "cid:report-3-pivot" not in message:
        raise HTTPException(status_code=400, detail="message must contain cid:report-3-pivot for inline Outlook rendering.")
    job_dir = (APP_ROOT / EMAIL_3_WORK_DIR / uuid.uuid4().hex).resolve()
    job_dir.mkdir(parents=True, exist_ok=True)
    workbook_path = job_dir / Path(workbook.filename).name
    image_path = job_dir / f"{workbook_path.stem} - report-3-pivot.png"
    try:
        await _save_upload_file(workbook, workbook_path)
        result = await run_in_threadpool(_run_email_report_3, workbook_path, image_path, recipient.strip(), subject.strip(), message, True)
        result["image_path"] = str(image_path)
        return _prepared_email_result(result, message, ("report-3-pivot",), recipient.strip(), subject.strip())
    except Exception as exc:
        logger.exception("Report 3 email failed for %s", workbook_path)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/email-report-4/send")
async def send_email_report_4(
    workbook: UploadFile = File(...),
    recipient: str = Form(...),
    subject: str = Form(default="Daily Tracking Report 4 IDE"),
    message: str = Form(default='<p>Daily Tracking Report 4 IDE</p><p><img src="cid:report-4-complete-table" alt="Report 4 Target Complete table"></p><p><img src="cid:report-4-complete-legend" alt="Report 4 Target Complete legend"></p><p><img src="cid:report-4-after-table" alt="Report 4 Target After table"></p><p><img src="cid:report-4-after-legend" alt="Report 4 Target After legend"></p>'),
    dry_run: bool = Form(default=True),
) -> dict[str, object]:
    if not workbook.filename or not workbook.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="workbook must be an .xlsx or .xlsm file.")
    if not recipient.strip():
        raise HTTPException(status_code=400, detail="recipient is required.")
    if any(f"cid:{content_id}" not in message for content_id in REPORT_4_IMAGE_IDS):
        raise HTTPException(status_code=400, detail="message must contain all four Report 4 image Content-IDs for inline Outlook rendering.")
    job_dir = (APP_ROOT / EMAIL_4_WORK_DIR / uuid.uuid4().hex).resolve()
    job_dir.mkdir(parents=True, exist_ok=True)
    workbook_path = job_dir / Path(workbook.filename).name
    image_path = job_dir / f"{workbook_path.stem} - report-4-pivot.png"
    try:
        await _save_upload_file(workbook, workbook_path)
        result = await run_in_threadpool(_run_email_report_4, workbook_path, image_path, recipient.strip(), subject.strip(), message, True)
        result["image_path"] = str(image_path)
        return _prepared_email_result(result, message, REPORT_4_IMAGE_IDS, recipient.strip(), subject.strip())
    except Exception as exc:
        logger.exception("Report 4 email failed for %s", workbook_path)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/email-report/prepare")
async def prepare_email_report(
    report_number: int = Form(...),
    workbook: UploadFile = File(...),
    recipient: str = Form(...),
    subject: str = Form(...),
    message: str = Form(...),
) -> dict[str, object]:
    handlers = {
        1: send_email_report,
        2: send_email_report_2,
        3: send_email_report_3,
        4: send_email_report_4,
    }
    handler = handlers.get(report_number)
    if handler is None:
        raise HTTPException(status_code=400, detail="report_number must be 1, 2, 3, or 4.")
    return await handler(
        workbook=workbook,
        recipient=recipient,
        subject=subject,
        message=message,
        dry_run=True,
    )


@app.get("/outputs/{job_id}/{filename}")
def download_output(job_id: str, filename: str) -> FileResponse:
    try:
        uuid.UUID(job_id)
    except ValueError as exc:
        raise HTTPException(status_code=404, detail="Output file not found.") from exc

    safe_filename = Path(filename).name
    if safe_filename != filename:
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
    return FileResponse(
        output_path,
        media_type=media_type,
        filename=output_path.name,
        background=BackgroundTask(_delete_job_dir_after_download, job_id, job_dir),
    )


app.include_router(
    report_1.create_router(
        app_root=APP_ROOT,
        frontend_page=frontend_page,
        job_directory=_api_job_directory,
        initialized_com_thread=_initialized_com_thread,
        run_locked_excel_stage=_run_locked_excel_stage,
        run_with_excel_watchdog=_run_with_excel_watchdog,
    )
)

for report in (report_2, report_3):
    app.include_router(
        report.create_router(
            frontend_page=frontend_page,
            job_directory=_api_job_directory,
            run_locked_excel_stage=_run_locked_excel_stage,
            run_with_excel_watchdog=_run_with_excel_watchdog,
        )
    )

app.include_router(
    report_4.create_router(
        frontend_page=frontend_page,
        job_directory=_api_job_directory,
        run_with_excel_watchdog=_run_with_excel_watchdog,
    )
)

app.include_router(
    pipeline.create_router(
        frontend_page=frontend_page,
        job_directory=_api_job_directory,
        locked_excel=_locked_excel,
        run_with_excel_watchdog=_run_with_excel_watchdog,
    )
)
