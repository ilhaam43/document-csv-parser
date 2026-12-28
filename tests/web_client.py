"""Authenticated route tests use synthetic tokens and the real middleware."""

import hashlib
import json
import secrets
from io import BytesIO
from zipfile import ZipFile
from unittest.mock import patch

from fastapi.testclient import TestClient
from openpyxl import Workbook

from app import app as report_app
from report_web.limits import RequestLimits

TOKEN = secrets.token_urlsafe(32)
USERS = json.dumps({"operator": hashlib.sha256(TOKEN.encode()).hexdigest()})


def reserve_id():
    return authenticated_client(report_app).post("/api/job-reservations").json()["job_id"]


def _office_samples():
    book = BytesIO()
    Workbook().save(book)
    slides = BytesIO()
    with ZipFile(slides, "w") as package:
        package.writestr(
            "[Content_Types].xml",
            '<Types><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>',
        )
        package.writestr("_rels/.rels", "<Relationships/>")
        package.writestr("ppt/presentation.xml", "<presentation/>")
    return book.getvalue(), slides.getvalue()


XLSX, PPTX = _office_samples()


def configured(cls):
    setup = cls.setUp

    def setup_test_limits(self):
        self.enterContext(patch.object(report_app.state, "report_limits", RequestLimits()))
        setup(self)

    cls.setUp = setup_test_limits
    return patch.dict(
        "os.environ", SECM_API_USERS=USERS, SECM_EMAIL_RECIPIENTS="report@example.test"
    )(cls)


def authenticated_client(app):
    client = TestClient(app, base_url="https://testserver")
    client.auth = ("operator", TOKEN)
    return client
