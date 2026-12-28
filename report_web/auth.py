"""Authenticate before routing, multipart parsing, static files or streaming."""

import hashlib
import json
import logging
import os
import re
import secrets
from functools import lru_cache

from fastapi import HTTPException, Request
from fastapi.responses import JSONResponse
from fastapi.security import HTTPBasic
from starlette.datastructures import MutableHeaders
from starlette.types import ASGIApp, Message, Receive, Scope, Send

from .limits import RequestLimits
from .uploads import MAX_REQUEST_BYTES

_basic = HTTPBasic(realm="SECM")
logger = logging.getLogger("uvicorn.error.report_web.auth")
_local = re.compile(r"(?:localhost|127\.0\.0\.1|\[::1\])(?::[0-9]+)?", re.I)


@lru_cache(maxsize=1)
def _accounts(config: str) -> dict[str, str]:
    """Only SHA-256 fingerprints of randomly generated 256-bit tokens are stored."""
    try:
        users = json.loads(config)
    except ValueError:
        return {}
    if not isinstance(users, dict) or not all(
        re.fullmatch(r"[A-Za-z0-9_.@-]{1,128}", user)
        and isinstance(digest, str)
        and re.fullmatch(r"[0-9a-f]{64}", digest)
        for user, digest in users.items()
    ):
        return {}
    return users


async def _check(request: Request, limits: RequestLimits) -> None:
    host = request.headers.get("host", "")
    local = (
        request.client is not None
        and request.client.host in {"127.0.0.1", "::1"}
        and _local.fullmatch(host)
    )
    scheme = request.scope["scheme"]
    if scheme != "https" and not local:
        raise HTTPException(403, "HTTPS required.")
    users = _accounts(os.environ.get("SECM_API_USERS", ""))
    if not users:
        raise HTTPException(503, "Report access is not configured.")
    # Only a direct local liveness check may omit credentials.
    if local and request.method == "GET" and request.scope["path"] == "/health":
        return
    peer = request.client.host if request.client else "unknown"
    if "authorization" in request.headers:
        limits.check("invalid", peer, record=False)
    try:
        credentials = await _basic(request)
    except HTTPException:
        limits.check("invalid" if "authorization" in request.headers else "anonymous", peer)
        raise
    expected = users.get(credentials.username)
    actual = hashlib.sha256(credentials.password.encode()).hexdigest()
    if (
        not secrets.compare_digest(actual, expected or "0" * 64)
        or expected is None
        or not re.fullmatch(r"[A-Za-z0-9_-]{43}", credentials.password)
        or len(request.headers.getlist("authorization")) != 1
    ):
        limits.check("invalid", peer)
        raise HTTPException(
            401, "Invalid credentials.", headers={"WWW-Authenticate": 'Basic realm="SECM"'}
        )

    # Browsers automatically reuse Basic credentials. Reject foreign forms
    # and subresources, including GETs that consume a one-time download.
    origin = request.headers.get("origin")
    if (origin is not None and origin != f"{scheme}://{host}") or request.headers.get(
        "sec-fetch-site"
    ) in {"cross-site", "same-site"}:
        raise HTTPException(403, "Same-origin request required.")
    group = "read" if request.method in {"GET", "HEAD"} else "write"
    limits.check(group, credentials.username)
    request.state.operator = credentials.username
    if group == "write" and request.scope["path"] != "/api/job-reservations":
        lengths = request.headers.getlist("content-length")
        if not lengths or "transfer-encoding" in request.headers:
            raise HTTPException(411, "Content-Length required.")
        if len(lengths) != 1 or not re.fullmatch(r"[0-9]{1,18}", lengths[0]):
            raise HTTPException(400, "Invalid Content-Length.")
        if int(lengths[0]) > MAX_REQUEST_BYTES:
            raise HTTPException(413, "Request exceeds 512 MiB.")
    if group == "write" and request.scope["path"].startswith("/email-report"):
        limits.check("email", credentials.username)
        request.state.email_operator = credentials.username


class ReportAccess:
    def __init__(self, app: ASGIApp) -> None:
        self.app = app

    async def __call__(self, scope: Scope, receive: Receive, send: Send) -> None:
        if scope["type"] == "http":

            async def private_send(message: Message) -> None:
                if message["type"] == "http.response.start":
                    if operator := scope.get("state", {}).get("email_operator"):
                        logger.info(
                            "Email preparation operator=%s status=%d", operator, message["status"]
                        )
                    headers = MutableHeaders(scope=message)
                    headers["Cache-Control"] = "private, no-store"
                    headers["X-Content-Type-Options"] = "nosniff"
                    headers["Referrer-Policy"] = "no-referrer"
                await send(message)

            try:
                await _check(Request(scope), scope["app"].state.report_limits)
            except HTTPException as error:
                response = JSONResponse(
                    {"detail": error.detail}, status_code=error.status_code, headers=error.headers
                )
                await response(scope, receive, private_send)
                return
            await self.app(scope, receive, private_send)
            return
        await self.app(scope, receive, send)
