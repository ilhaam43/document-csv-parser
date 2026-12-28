import io
import unittest
import uuid
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from fastapi import HTTPException, UploadFile

from app import app
from daily_input_validation import InputValidationError
from report_web.common import _save_checked
from report_web.jobs import JobReservations
from report_web.uploads import validate_upload
from tests.web_client import PPTX, XLSX, authenticated_client, configured


class FilePolicyTests(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(TemporaryDirectory()))
        self.path = self.root / "sample.xlsx"

    def test_office_types_and_limits(self):
        self.path.write_bytes(XLSX)
        validate_upload(self.path)
        for key in ("MAX_EXPANDED_BYTES", "MAX_PARTS"):
            with patch("report_web.uploads." + key, 1), self.assertRaises(InputValidationError):
                validate_upload(self.path)
        self.path.write_bytes(PPTX)
        with self.assertRaises(InputValidationError):
            validate_upload(self.path)

    def test_dtd_macros_and_dde_rejected_before_processing(self):
        for part, body in [
            ("customXml/item1.xml", b"<!DOCTYPE sample><sample/>"),
            ("customXml/item1.xml", "<!DOCTYPE sample><sample/>".encode("utf-16")),
            ("xl/vbaProject.bin", b"placeholder"),
            ("xl/externalLinks/externalLink1.xml", b"<externalLink><ddeLink/></externalLink>"),
        ]:
            with self.subTest(part=part):
                self.path.write_bytes(XLSX)
                with ZipFile(self.path, "a") as package:
                    package.writestr(part, body)
                with self.assertRaises(InputValidationError):
                    validate_upload(self.path)

    def test_csv_binary_and_file_limit_do_not_replace_previous_file(self):
        path = self.root / "review.csv"
        previous = b"order,status\n1,done"
        path.write_bytes(previous)
        with self.assertRaises(InputValidationError):
            _save_checked(UploadFile(io.BytesIO(XLSX)), path)
        with (
            patch("report_web.common.MAX_UPLOAD_BYTES", 4),
            self.assertRaises(InputValidationError),
        ):
            _save_checked(UploadFile(io.BytesIO(previous)), path)
        self.assertEqual(path.read_bytes(), previous)
        self.assertEqual(list(self.root.iterdir()), [path])


@configured
class UploadAccessTests(unittest.TestCase):
    def test_reservation_ownership_expiry_and_single_use(self):
        store = JobReservations()
        with patch("report_web.jobs.time") as clock:
            clock.monotonic.return_value = 0
            job = store.issue("first")
            with self.assertRaises(HTTPException):
                store.consume(job, "other")
            store.consume(job, "first")
            with self.assertRaises(HTTPException):
                store.consume(job, "first")
            job = store.issue("first")
            clock.monotonic.return_value = 1800
            with self.assertRaises(HTTPException):
                store.consume(job, "first")

    def test_unissued_id_and_request_limit(self):
        client = authenticated_client(app)
        with patch("report_web.common.MAX_UPLOAD_BYTES", 4):
            oversized = client.post(
                "/convert/upload/jobs",
                files={
                    "raw_data": ("raw.csv", b"a,b\n1,2"),
                    "yesterday_cleaned_data": ("old.xlsx", XLSX),
                },
            )
            self.assertEqual(oversized.status_code, 413)
        response = client.post(
            "/convert/upload/jobs",
            data={"job_id": uuid.uuid4().hex},
            files={
                "raw_data": ("sample.csv", b"a,b"),
                "yesterday_cleaned_data": ("sample.xlsx", XLSX),
            },
        )
        self.assertEqual(response.status_code, 409)
        with patch("report_web.auth.MAX_REQUEST_BYTES", 2):
            self.assertEqual(client.post("/api/weekly/jobs", content=b"abc").status_code, 413)

    def test_email_rejects_invalid_headers_before_capture(self):
        with patch("report_web.email._capture_report") as capture:
            response = authenticated_client(app).post(
                "/email-report/prepare",
                data={
                    "report_number": "3",
                    "recipient": "report@example.test",
                    "subject": "invalid\nheader",
                    "message": "cid:report-3-pivot",
                },
                files={"workbook": ("sample.xlsx", XLSX)},
            )
            self.assertEqual(response.status_code, 400)
            capture.assert_not_called()
