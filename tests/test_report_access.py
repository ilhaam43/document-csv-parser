import json
import unittest
import uuid
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from fastapi.testclient import TestClient

from app import app
from report_web.common import PROCESSING_ERROR
from report_web.limits import RequestLimits
from weekly import api as weekly
from tests.web_client import TOKEN, USERS, authenticated_client


class ReportAccessTests(unittest.TestCase):
    def setUp(self):
        self.enterContext(patch.dict("os.environ", SECM_API_USERS=USERS))
        self.enterContext(patch.object(app.state, "report_limits", RequestLimits()))
        self.client = TestClient(app, base_url="https://testserver")

    def test_fail_closed(self):
        for config in ("", "{", "{}", '{"user":"bad"}'):
            with patch.dict("os.environ", SECM_API_USERS=config):
                self.assertEqual(authenticated_client(app).get("/weekly").status_code, 503)
        self.assertEqual(TestClient(app).get("/").status_code, 403)

    def test_all_routes_reject_anonymous_requests_before_body_or_job_lookup(self):
        for route in app.routes:
            for method in getattr(route, "methods", ["GET"]):
                with self.subTest(path=route.path, method=method):
                    result = self.client.request(method, route.path, follow_redirects=False)
                    self.assertEqual(result.status_code, 401)
                    self.assertEqual(result.headers["www-authenticate"], 'Basic realm="SECM"')

    def test_bad_credentials_and_foreign_origin(self):
        for auth in (("operator", "invalid"), ("other", TOKEN)):
            self.assertEqual(self.client.get("/weekly", auth=auth).status_code, 401)
        client = authenticated_client(app)
        page = client.get("/weekly")
        self.assertEqual(page.status_code, 200)
        self.assertIn("no-store", page.headers["cache-control"])
        for headers in ({"Origin": "https://other.test"}, {"Sec-Fetch-Site": "cross-site"}):
            self.assertEqual(client.post("/convert/upload", headers=headers).status_code, 403)
        self.assertEqual(
            client.post("/convert/upload", headers={"Origin": "https://testserver"}).status_code,
            422,
        )

    def test_write_limits_leave_polling_and_other_accounts_available(self):
        client = authenticated_client(app)
        limits = app.state.report_limits
        limits.budgets = dict(limits.budgets, write=1)
        with patch("report_web.limits.time") as clock:
            clock.monotonic.return_value = 100
            self.assertEqual(client.post("/convert/upload").status_code, 422)
            blocked = client.post("/api/weekly/jobs")
            self.assertEqual(blocked.status_code, 429)
            self.assertEqual(blocked.headers["retry-after"], "60")
            self.assertEqual(client.get("/weekly").status_code, 200)
            other = json.dumps({"other": json.loads(USERS)["operator"]})
            with patch.dict("os.environ", SECM_API_USERS=other):
                self.assertEqual(
                    client.post("/convert/upload", auth=("other", TOKEN)).status_code, 422
                )
            clock.monotonic.return_value = 160
            self.assertEqual(client.post("/convert/upload").status_code, 422)

    def test_login_limit_applies_before_verification(self):
        limits = app.state.report_limits
        limits.budgets = dict(limits.budgets, invalid=1)
        bad = ("operator", "wrong")
        self.assertEqual(self.client.get("/", auth=bad).status_code, 401)
        with patch("report_web.auth._basic") as verify:
            self.assertEqual(self.client.get("/", auth=bad).status_code, 429)
            verify.assert_not_called()

    def test_email_limit_covers_all_aliases(self):
        limits = app.state.report_limits
        limits.budgets = dict(limits.budgets, email=1)
        client = authenticated_client(app)
        self.assertEqual(client.post("/email-report/prepare").status_code, 422)
        self.assertEqual(client.post("/email-report-3/send").status_code, 429)
        self.assertEqual(client.post("/convert/upload").status_code, 422)

    def test_legacy_weekly_status_does_not_disclose_exceptions(self):
        state = {"status": "failed", "error": "internal/private/file.xlsx"}
        with patch.object(weekly, "_read_state", return_value=state):
            result = authenticated_client(app).get(f"/api/weekly/jobs/{uuid.uuid4().hex}")
            self.assertEqual(result.json()["error"], PROCESSING_ERROR)

    def test_upload_failure_is_safe_in_response_and_poll(self):
        import app as backend
        from report_web.report_1 import REPORT_1_JOBS

        job = authenticated_client(app).post("/api/job-reservations").json()["job_id"]
        self.addCleanup(REPORT_1_JOBS.discard, job)
        client = authenticated_client(app)
        with (
            TemporaryDirectory() as folder,
            patch.object(backend, "API_WORK_DIR", Path(folder)),
            patch(
                "report_web.report_1.save_upload_file",
                side_effect=OSError("internal/private/file.csv"),
            ),
            self.assertLogs("report_web.report_1", level="ERROR"),
        ):
            response = client.post(
                "/convert/upload/jobs",
                data={"job_id": job},
                files={"raw_data": ("raw.csv", b""), "yesterday_cleaned_data": ("ref.xlsx", b"")},
            )
            self.assertEqual(response.json()["detail"], PROCESSING_ERROR)
            self.assertEqual(client.get(f"/jobs/report-1/{job}").json()["error"], PROCESSING_ERROR)

    def test_removed_surfaces(self):
        client = authenticated_client(app)
        for path in ("/docs", "/redoc", "/openapi.json"):
            self.assertEqual(client.get(path).status_code, 404)
        self.assertEqual(client.post("/convert/path").status_code, 404)

    def test_recipient_restricted_before_capture(self):
        with patch.dict("os.environ", SECM_EMAIL_RECIPIENTS="allowed@example.test"):
            response = authenticated_client(app).post(
                "/email-report/prepare",
                data={
                    "report_number": "1",
                    "recipient": "other@example.test",
                    "subject": "a",
                    "message": "b",
                },
                files={"workbook": ("input.xlsx", b"test")},
            )
            self.assertEqual(response.status_code, 403)
