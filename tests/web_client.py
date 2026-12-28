"""Authenticated route tests use synthetic tokens and the real middleware."""

import hashlib
import json
import secrets
from unittest.mock import patch

from fastapi.testclient import TestClient

from app import app as report_app
from report_web.limits import RequestLimits

TOKEN = secrets.token_urlsafe(32)
USERS = json.dumps({"operator": hashlib.sha256(TOKEN.encode()).hexdigest()})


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
