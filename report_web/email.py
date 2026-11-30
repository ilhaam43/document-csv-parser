"""Report email preparation pages and endpoints."""

from __future__ import annotations

import logging
import os
import time
import uuid
from collections.abc import Callable
from pathlib import Path

from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse, RedirectResponse

from send_report_1_email import (
    LEGEND_CAPTURE_SCALE,
    TABLE_CAPTURE_SCALE,
    discover_pivot_ranges,
    excel_range_to_png,
    send_report_email,
)
from send_report_2_email import REPORT_2_IMAGE_IDS, report_2_ranges
from send_report_3_email import report_3_target_complete_range
from send_report_4_email import REPORT_4_IMAGE_IDS, report_4_ranges
from screenshot_upload import report_screenshot_targets, replace_inline_image_sources

from .common import save_upload_file


logger = logging.getLogger(__name__)
EMAIL_WORK_DIRS = {
    1: Path("output-today/email"),
    2: Path("output-outgoing/email"),
    3: Path("output-iphone/email"),
    4: Path("output-ide/email"),
}


def create_router(*, app_root: Path, frontend_page: Callable[[str], FileResponse]) -> APIRouter:
    router = APIRouter()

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
        targets = report_screenshot_targets(app_root, 1, len(ranges))
        images = []
        for (cell_range, content_id), (public_path, public_url) in zip(ranges, targets):
            excel_range_to_png(
                workbook_path,
                public_path,
                "PIVOT",
                cell_range,
                scale=LEGEND_CAPTURE_SCALE if "legend" in content_id else TABLE_CAPTURE_SCALE,
                trim_whitespace="legend" in content_id,
            )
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
        send_report_email(
            smtp_endpoint,
            recipient,
            subject,
            public_message,
            workbook_path,
            timeout=60,
            image_paths=[path for path, _, _, _ in images],
        )
        result["status"] = "sent"
        result["message"] = "Screenshots published and sent through the SMTP API."
        result["elapsed_seconds"] = round(time.perf_counter() - started, 3)
        return result

    def _run_email_report_2(
        workbook_path: Path,
        image_path: Path,
        recipient: str,
        subject: str,
        message: str,
        dry_run: bool,
    ) -> dict[str, object]:
        started = time.perf_counter()
        images = []
        ranges = report_2_ranges(workbook_path)
        targets = report_screenshot_targets(app_root, 2, len(ranges))
        for (cell_range, content_id), (output_path, public_url) in zip(ranges, targets):
            excel_range_to_png(
                workbook_path,
                output_path,
                "PIVOT",
                cell_range,
                scale=LEGEND_CAPTURE_SCALE if "legend" in content_id else TABLE_CAPTURE_SCALE,
                trim_whitespace="legend" in content_id,
            )
            images.append((output_path, content_id, cell_range, public_url))
        result: dict[str, object] = {
            "image_filenames": [path.name for path, _, _, _ in images],
            "ranges": [cell_range for _, _, cell_range, _ in images],
            "public_images": [url for _, _, _, url in images],
            "elapsed_seconds": round(time.perf_counter() - started, 3),
        }
        if dry_run:
            result.update(
                status="preview_created",
                message="Report 2 screenshots published. SMTP was skipped because dry_run=true.",
            )
            return result
        public_message = replace_inline_image_sources(
            message,
            [content_id for _, content_id, _, _ in images],
            [url for _, _, _, url in images],
        )
        send_report_email(
            os.getenv("SMTP_API_URL", "http://10.34.144.197/secm-portal/smtp/api_send_email"),
            recipient,
            subject,
            public_message,
            workbook_path,
            timeout=60,
            image_paths=[path for path, _, _, _ in images],
        )
        result.update(
            status="sent", message="Report 2 screenshots published and sent through the SMTP API."
        )
        return result

    def _run_email_report_3(
        workbook_path: Path,
        image_path: Path,
        recipient: str,
        subject: str,
        message: str,
        dry_run: bool,
    ) -> dict[str, object]:
        started = time.perf_counter()
        cell_range = report_3_target_complete_range(workbook_path)
        public_path, public_url = report_screenshot_targets(app_root, 3, 1)[0]
        excel_range_to_png(
            workbook_path, public_path, "PIVOT", cell_range, scale=TABLE_CAPTURE_SCALE
        )
        result: dict[str, object] = {
            "image_filename": public_path.name,
            "range": cell_range,
            "public_images": [public_url],
            "elapsed_seconds": round(time.perf_counter() - started, 3),
        }
        if dry_run:
            result.update(
                status="preview_created",
                message="Report 3 screenshot published. SMTP was skipped because dry_run=true.",
            )
            return result
        public_message = replace_inline_image_sources(message, ["report-3-pivot"], [public_url])
        send_report_email(
            os.getenv("SMTP_API_URL", "http://10.34.144.197/secm-portal/smtp/api_send_email"),
            recipient,
            subject,
            public_message,
            workbook_path,
            timeout=60,
            image_paths=[public_path],
        )
        result.update(
            status="sent", message="Report 3 screenshot published and sent through the SMTP API."
        )
        return result

    def _run_email_report_4(
        workbook_path: Path,
        image_path: Path,
        recipient: str,
        subject: str,
        message: str,
        dry_run: bool,
    ) -> dict[str, object]:
        started = time.perf_counter()
        images = []
        ranges = report_4_ranges(workbook_path)
        targets = report_screenshot_targets(app_root, 4, len(ranges))
        for (cell_range, content_id), (output_path, public_url) in zip(ranges, targets):
            excel_range_to_png(
                workbook_path,
                output_path,
                "PIVOT",
                cell_range,
                scale=LEGEND_CAPTURE_SCALE if "legend" in content_id else TABLE_CAPTURE_SCALE,
                trim_whitespace="legend" in content_id,
            )
            images.append((output_path, content_id, cell_range, public_url))
        result: dict[str, object] = {
            "image_filenames": [path.name for path, _, _, _ in images],
            "ranges": [cell_range for _, _, cell_range, _ in images],
            "public_images": [url for _, _, _, url in images],
            "elapsed_seconds": round(time.perf_counter() - started, 3),
        }
        if dry_run:
            result.update(
                status="preview_created",
                message="Report 4 screenshots published. SMTP was skipped because dry_run=true.",
            )
            return result
        public_message = replace_inline_image_sources(
            message,
            [content_id for _, content_id, _, _ in images],
            [url for _, _, _, url in images],
        )
        send_report_email(
            os.getenv("SMTP_API_URL", "http://10.34.144.197/secm-portal/smtp/api_send_email"),
            recipient,
            subject,
            public_message,
            workbook_path,
            timeout=60,
            image_paths=[path for path, _, _, _ in images],
        )
        result.update(
            status="sent", message="Report 4 screenshots published and sent through the SMTP API."
        )
        return result

    @router.get("/email-report-1")
    def email_report_page() -> FileResponse:
        return frontend_page("email-report.html")

    @router.get("/email-report")
    def legacy_email_report_page() -> RedirectResponse:
        return RedirectResponse(url="/email-report-1", status_code=307)

    @router.get("/email-report-2")
    def email_report_2_page() -> FileResponse:
        return frontend_page("email-report-2.html")

    @router.get("/email-report-3")
    def email_report_3_page() -> FileResponse:
        return frontend_page("email-report-3.html")

    @router.get("/email-report-4")
    def email_report_4_page() -> FileResponse:
        return frontend_page("email-report-4.html")

    @router.get("/tools/local_send_report_email.py")
    def download_local_email_sender() -> FileResponse:
        script_path = app_root / "local_send_report_email.py"
        return FileResponse(script_path, media_type="text/x-python", filename=script_path.name)

    @router.post("/email-report-1/send")
    @router.post("/email-report/send")
    async def send_email_report(
        workbook: UploadFile = File(...),
        recipient: str = Form(...),
        subject: str = Form(default="Daily Tracking Report 1"),
        message: str = Form(
            default='<p>Daily Tracking Report 1</p><p><img src="cid:target-complete-table" alt="Target complete table"></p><p><img src="cid:target-complete-legend" alt="Target complete legend"></p><p><img src="cid:target-after-table" alt="Target after table"></p><p><img src="cid:target-after-legend" alt="Target after legend"></p>'
        ),
        dry_run: bool = Form(default=True),
    ) -> dict[str, object]:
        if not workbook.filename or not workbook.filename.lower().endswith((".xlsx", ".xlsm")):
            raise HTTPException(status_code=400, detail="workbook must be an .xlsx or .xlsm file.")
        if not recipient.strip():
            raise HTTPException(status_code=400, detail="recipient is required.")
        required_content_ids = (
            "target-complete-table",
            "target-complete-legend",
            "target-after-table",
            "target-after-legend",
        )
        if any(f"cid:{content_id}" not in message for content_id in required_content_ids):
            raise HTTPException(
                status_code=400,
                detail="message must contain all four target image Content-IDs for inline Outlook rendering.",
            )

        job_dir = (app_root / EMAIL_WORK_DIRS[1] / uuid.uuid4().hex).resolve()
        job_dir.mkdir(parents=True, exist_ok=True)
        workbook_path = job_dir / Path(workbook.filename).name
        image_dir = job_dir / "images"
        try:
            await save_upload_file(workbook, workbook_path)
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
            return _prepared_email_result(
                result, message, required_content_ids, recipient.strip(), subject.strip()
            )
        except Exception as exc:
            logger.exception("Email report failed for %s", workbook_path)
            raise HTTPException(status_code=400, detail=str(exc)) from exc

    @router.post("/email-report-2/send")
    async def send_email_report_2(
        workbook: UploadFile = File(...),
        recipient: str = Form(...),
        subject: str = Form(default="Daily Tracking Report 2 Ongoing"),
        message: str = Form(
            default='<p>Daily Tracking Report 2 Ongoing</p><p><img src="cid:report-2-ongoing-table" alt="Report 2 ongoing table"></p><p><img src="cid:report-2-ongoing-legend" alt="Report 2 ongoing legend"></p><p><img src="cid:report-2-after-table" alt="Report 2 target after table"></p><p><img src="cid:report-2-after-legend" alt="Report 2 target after legend"></p><p><img src="cid:report-2-aging-table" alt="Report 2 order aging table"></p>'
        ),
        dry_run: bool = Form(default=True),
    ) -> dict[str, object]:
        if not workbook.filename or not workbook.filename.lower().endswith((".xlsx", ".xlsm")):
            raise HTTPException(status_code=400, detail="workbook must be an .xlsx or .xlsm file.")
        if not recipient.strip():
            raise HTTPException(status_code=400, detail="recipient is required.")
        if any(f"cid:{content_id}" not in message for content_id in REPORT_2_IMAGE_IDS):
            raise HTTPException(
                status_code=400,
                detail="message must contain all five Report 2 image Content-IDs for inline Outlook rendering.",
            )

        job_dir = (app_root / EMAIL_WORK_DIRS[2] / uuid.uuid4().hex).resolve()
        job_dir.mkdir(parents=True, exist_ok=True)
        workbook_path = job_dir / Path(workbook.filename).name
        image_path = job_dir / f"{workbook_path.stem} - report-2-pivot.png"
        try:
            await save_upload_file(workbook, workbook_path)
            result = await run_in_threadpool(
                _run_email_report_2,
                workbook_path,
                image_path,
                recipient.strip(),
                subject.strip(),
                message,
                True,
            )
            result["image_path"] = str(image_path)
            return _prepared_email_result(
                result, message, REPORT_2_IMAGE_IDS, recipient.strip(), subject.strip()
            )
        except Exception as exc:
            logger.exception("Report 2 email failed for %s", workbook_path)
            raise HTTPException(status_code=400, detail=str(exc)) from exc

    @router.post("/email-report-3/send")
    async def send_email_report_3(
        workbook: UploadFile = File(...),
        recipient: str = Form(...),
        subject: str = Form(default="Daily Tracking Report 3 iPhone"),
        message: str = Form(
            default='<p>Daily Tracking Report 3 iPhone</p><p><img src="cid:report-3-pivot" alt="Report 3 iPhone PIVOT"></p>'
        ),
        dry_run: bool = Form(default=True),
    ) -> dict[str, object]:
        if not workbook.filename or not workbook.filename.lower().endswith((".xlsx", ".xlsm")):
            raise HTTPException(status_code=400, detail="workbook must be an .xlsx or .xlsm file.")
        if not recipient.strip():
            raise HTTPException(status_code=400, detail="recipient is required.")
        if "cid:report-3-pivot" not in message:
            raise HTTPException(
                status_code=400,
                detail="message must contain cid:report-3-pivot for inline Outlook rendering.",
            )
        job_dir = (app_root / EMAIL_WORK_DIRS[3] / uuid.uuid4().hex).resolve()
        job_dir.mkdir(parents=True, exist_ok=True)
        workbook_path = job_dir / Path(workbook.filename).name
        image_path = job_dir / f"{workbook_path.stem} - report-3-pivot.png"
        try:
            await save_upload_file(workbook, workbook_path)
            result = await run_in_threadpool(
                _run_email_report_3,
                workbook_path,
                image_path,
                recipient.strip(),
                subject.strip(),
                message,
                True,
            )
            result["image_path"] = str(image_path)
            return _prepared_email_result(
                result, message, ("report-3-pivot",), recipient.strip(), subject.strip()
            )
        except Exception as exc:
            logger.exception("Report 3 email failed for %s", workbook_path)
            raise HTTPException(status_code=400, detail=str(exc)) from exc

    @router.post("/email-report-4/send")
    async def send_email_report_4(
        workbook: UploadFile = File(...),
        recipient: str = Form(...),
        subject: str = Form(default="Daily Tracking Report 4 IDE"),
        message: str = Form(
            default='<p>Daily Tracking Report 4 IDE</p><p><img src="cid:report-4-complete-table" alt="Report 4 Target Complete table"></p><p><img src="cid:report-4-complete-legend" alt="Report 4 Target Complete legend"></p><p><img src="cid:report-4-after-table" alt="Report 4 Target After table"></p><p><img src="cid:report-4-after-legend" alt="Report 4 Target After legend"></p>'
        ),
        dry_run: bool = Form(default=True),
    ) -> dict[str, object]:
        if not workbook.filename or not workbook.filename.lower().endswith((".xlsx", ".xlsm")):
            raise HTTPException(status_code=400, detail="workbook must be an .xlsx or .xlsm file.")
        if not recipient.strip():
            raise HTTPException(status_code=400, detail="recipient is required.")
        if any(f"cid:{content_id}" not in message for content_id in REPORT_4_IMAGE_IDS):
            raise HTTPException(
                status_code=400,
                detail="message must contain all four Report 4 image Content-IDs for inline Outlook rendering.",
            )
        job_dir = (app_root / EMAIL_WORK_DIRS[4] / uuid.uuid4().hex).resolve()
        job_dir.mkdir(parents=True, exist_ok=True)
        workbook_path = job_dir / Path(workbook.filename).name
        image_path = job_dir / f"{workbook_path.stem} - report-4-pivot.png"
        try:
            await save_upload_file(workbook, workbook_path)
            result = await run_in_threadpool(
                _run_email_report_4,
                workbook_path,
                image_path,
                recipient.strip(),
                subject.strip(),
                message,
                True,
            )
            result["image_path"] = str(image_path)
            return _prepared_email_result(
                result, message, REPORT_4_IMAGE_IDS, recipient.strip(), subject.strip()
            )
        except Exception as exc:
            logger.exception("Report 4 email failed for %s", workbook_path)
            raise HTTPException(status_code=400, detail=str(exc)) from exc

    @router.post("/email-report/prepare")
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

    return router
