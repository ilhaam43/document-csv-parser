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
)
from send_report_1_email import INLINE_IMAGE_IDS as REPORT_1_IMAGE_IDS
from send_report_2_email import REPORT_2_IMAGE_IDS, report_2_ranges
from send_report_3_email import report_3_target_complete_range
from send_report_4_email import REPORT_4_IMAGE_IDS, report_4_ranges
from screenshot_upload import report_screenshot_targets, replace_inline_image_sources

from daily_input_validation import InputValidationError

from .common import save_upload_file, upload_error


logger = logging.getLogger(__name__)
EMAIL_WORK_DIRS = {
    1: Path("output-today/email"),
    2: Path("output-outgoing/email"),
    3: Path("output-iphone/email"),
    4: Path("output-ide/email"),
}


REPORT_3_IMAGE_IDS = ("report-3-pivot",)


def _capture_report(app_root: Path, report_number: int, workbook_path: Path) -> dict[str, object]:
    started = time.perf_counter()
    if report_number == 3:
        ranges = [(report_3_target_complete_range(workbook_path), REPORT_3_IMAGE_IDS[0])]
    else:
        find_ranges = {1: discover_pivot_ranges, 2: report_2_ranges, 4: report_4_ranges}
        ranges = find_ranges[report_number](workbook_path)

    targets = report_screenshot_targets(app_root, report_number, len(ranges))
    filenames = []
    captured_ranges = []
    public_urls = []
    for (cell_range, content_id), (path, url) in zip(ranges, targets):
        is_legend = "legend" in content_id
        excel_range_to_png(
            workbook_path,
            path,
            "PIVOT",
            cell_range,
            scale=LEGEND_CAPTURE_SCALE if is_legend else TABLE_CAPTURE_SCALE,
            trim_whitespace=is_legend,
        )
        filenames.append(path.name)
        captured_ranges.append(cell_range)
        public_urls.append(url)

    if report_number == 3:
        result: dict[str, object] = {"image_filename": filenames[0], "range": captured_ranges[0]}
    else:
        result = {"image_filenames": filenames, "ranges": captured_ranges}
    result["public_images"] = public_urls
    result["elapsed_seconds"] = round(time.perf_counter() - started, 3)
    return result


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

    async def _prepare_uploaded_report(
        report_number: int,
        workbook: UploadFile,
        recipient: str,
        subject: str,
        message: str,
        content_ids: tuple[str, ...],
        missing_ids_detail: str,
    ) -> dict[str, object]:
        if not workbook.filename or not workbook.filename.lower().endswith((".xlsx", ".xlsm")):
            raise HTTPException(status_code=400, detail="workbook must be an .xlsx or .xlsm file.")
        if any(ch in subject + recipient for ch in "\r\n\x00"):
            raise HTTPException(400, "Invalid email headers.")
        if not recipient.strip():
            raise HTTPException(status_code=400, detail="recipient is required.")
        allowed = {
            address.strip().casefold()
            for address in os.getenv("SECM_EMAIL_RECIPIENTS", "").split(",")
        }
        if recipient.strip().casefold() not in allowed:
            raise HTTPException(status_code=403, detail="Recipient not approved.")
        if any(f"cid:{content_id}" not in message for content_id in content_ids):
            raise HTTPException(status_code=400, detail=missing_ids_detail)

        job_dir = (app_root / EMAIL_WORK_DIRS[report_number] / uuid.uuid4().hex).resolve()
        job_dir.mkdir(parents=True, exist_ok=True)
        workbook_path = job_dir / Path(workbook.filename).name
        try:
            await save_upload_file(workbook, workbook_path)
            # The web endpoints only prepare email; the retained dry_run field
            # does not grant permission for SMTP delivery.
            result = await run_in_threadpool(
                _capture_report, app_root, report_number, workbook_path
            )
            return _prepared_email_result(
                result, message, content_ids, recipient.strip(), subject.strip()
            )
        except InputValidationError as exc:
            raise upload_error(exc) from exc
        except Exception as exc:
            label = "Email report" if report_number == 1 else f"Report {report_number} email"
            logger.exception("%s failed for %s", label, workbook_path)
            raise HTTPException(status_code=400, detail="Could not prepare report images.") from exc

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
        return await _prepare_uploaded_report(
            1,
            workbook,
            recipient,
            subject,
            message,
            REPORT_1_IMAGE_IDS,
            "message must contain all four target image Content-IDs for inline Outlook rendering.",
        )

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
        return await _prepare_uploaded_report(
            2,
            workbook,
            recipient,
            subject,
            message,
            REPORT_2_IMAGE_IDS,
            "message must contain all five Report 2 image Content-IDs for inline Outlook rendering.",
        )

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
        return await _prepare_uploaded_report(
            3,
            workbook,
            recipient,
            subject,
            message,
            REPORT_3_IMAGE_IDS,
            "message must contain cid:report-3-pivot for inline Outlook rendering.",
        )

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
        return await _prepare_uploaded_report(
            4,
            workbook,
            recipient,
            subject,
            message,
            REPORT_4_IMAGE_IDS,
            "message must contain all four Report 4 image Content-IDs for inline Outlook rendering.",
        )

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
