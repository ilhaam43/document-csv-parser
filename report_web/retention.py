"""Retention for temporary web jobs, independent of the report generators."""

from __future__ import annotations

import argparse
import ctypes
import json
import logging
import math
import os
import re
import shutil
import stat
import time
from collections import Counter
from collections.abc import Callable, Iterator
from contextlib import contextmanager
from pathlib import Path
from threading import RLock

import anyio
from starlette.concurrency import run_in_threadpool
from starlette.responses import FileResponse, PlainTextResponse


LOGGER = logging.getLogger(__name__)
LOCK = RLock()
MARKER = ".retention.json"
TRASH = ".cleanup-"
JOB_NAME = re.compile(r"[0-9a-f]{32}")
CHILD = re.compile(r"\.stage-worker-([0-9]+)")
_READERS: Counter[Path] = Counter()
_ACTIVE: Counter[Path] = Counter()
_DAILY: dict[str, Path] = {}
_STATE = {"active", "review", "ready", "failed", "delete"}


def retention_seconds(name: str, default: int) -> int:
    value = int(os.getenv(f"SECM_JOB_{name}_SECONDS", str(default)))
    if value <= 0:
        raise ValueError(f"SECM_JOB_{name}_SECONDS must be positive.")
    return value


def _plain_directory(path: Path) -> bool:
    try:
        info = path.lstat()
    except OSError:
        return False
    return stat.S_ISDIR(info.st_mode) and not (
        getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT
    )


def _job_path(root: Path, job_id: str) -> Path:
    return root.resolve() / job_id


def _safe_directory(path: Path) -> bool:
    name = path.name.removeprefix(TRASH)
    return bool(JOB_NAME.fullmatch(name)) and _plain_directory(path)


def _read(path: Path) -> dict | None:
    try:
        marker = path / MARKER
        if marker.is_symlink():
            return None
        value = json.loads(marker.read_text(encoding="utf-8"))
        if (
            value.get("version") == 1
            and value.get("state") in _STATE
            and type(value.get("pid")) is int
            and value["pid"] > 0
            and math.isfinite(value["at"])
        ):
            return value
    except (OSError, ValueError, TypeError, KeyError, AttributeError):
        pass
    return None


def record(path: Path, state: str, *, allow_create: bool = False) -> None:
    with LOCK:
        if not _safe_directory(path) or (not allow_create and _read(path) is None):
            return
        marker = path / MARKER
        temp = marker.with_suffix(".tmp")
        try:
            temp.write_text(
                json.dumps({"version": 1, "state": state, "at": time.time(), "pid": os.getpid()}),
                encoding="utf-8",
            )
            temp.replace(marker)
        finally:
            temp.unlink(missing_ok=True)


def start_daily_job(root: Path, job_id: str) -> Path:
    if not JOB_NAME.fullmatch(job_id):
        raise ValueError("Invalid web job ID.")
    path = _job_path(root, job_id)
    with LOCK:
        path.mkdir(parents=True, exist_ok=False)
        record(path, "active", allow_create=True)
        _DAILY[job_id] = path
    return path


def finish_daily_job(job_id: str, status: object) -> None:
    if not isinstance(status, str):
        return
    state = {"succeeded": "ready", "failed": "failed"}.get(status)
    if state is None:
        return
    with LOCK:
        if (path := _DAILY.get(job_id)) is not None:
            record(path, state)
            if not path.exists():
                _DAILY.pop(job_id, None)


@contextmanager
def working(path: Path) -> Iterator[None]:
    path = path.resolve()
    with LOCK:
        _ACTIVE[path] += 1
    try:
        yield
    finally:
        with LOCK:
            _ACTIVE[path] -= 1
            if not _ACTIVE[path]:
                del _ACTIVE[path]


@contextmanager
def stage_worker(output: Path) -> Iterator[None]:
    """Let a new web process detect an Excel stage that survived its parent."""
    job = next(
        (p for p in output.resolve().parents if JOB_NAME.fullmatch(p.name) and _read(p)), None
    )
    marker = job / f".stage-worker-{os.getpid()}" if job else None
    if marker:
        marker.touch(exist_ok=False)
    try:
        yield
    finally:
        if marker:
            marker.unlink(missing_ok=True)


def _alive(pid: int) -> bool:
    if os.name == "nt":
        from ctypes import wintypes

        kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
        kernel.OpenProcess.restype = wintypes.HANDLE
        kernel.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
        kernel.WaitForSingleObject.restype = wintypes.DWORD
        kernel.CloseHandle.argtypes = [wintypes.HANDLE]
        handle = kernel.OpenProcess(0x100000, False, pid)  # SYNCHRONIZE
        if not handle:
            return ctypes.get_last_error() != 87  # Invalid parameter: no such process.
        try:
            return kernel.WaitForSingleObject(handle, 0) != 0  # WAIT_OBJECT_0: exited.
        finally:
            kernel.CloseHandle(handle)
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        pass
    return True


def _worker_alive(path: Path) -> bool:
    return any(
        _alive(int(match[1]))
        for child in path.glob(".stage-worker-*")
        if (match := CHILD.fullmatch(child.name))
    )


def _detach(path: Path) -> Path | None:
    if not _safe_directory(path) or _READERS[path] or _ACTIVE[path]:
        return None
    trash = path.with_name(TRASH + path.name)
    try:
        path.rename(trash)
    except FileNotFoundError:
        return None
    except OSError:
        LOGGER.warning("Web job cleanup deferred; folder could not be moved: %s", path.name)
        return None
    if _DAILY.get(path.name) == path:
        del _DAILY[path.name]
    return trash


def _remove(trash: Path | None) -> None:
    if trash is None or not trash.name.startswith(TRASH) or not _safe_directory(trash):
        return
    try:
        shutil.rmtree(trash)
    except FileNotFoundError:
        pass
    except OSError:
        LOGGER.warning("Web job cleanup deferred; files are still in use: %s", trash.name)


def discard_failed_upload(path: Path) -> None:
    with LOCK:
        trash = _detach(path) if (marker := _read(path)) and marker["state"] == "failed" else None
    _remove(trash)


def sweep(root: Path, *, now: float | None = None, on_expire=None) -> None:
    now = time.time() if now is None else now
    ttls = {
        "ready": retention_seconds("READY", 24 * 3600),
        "review": retention_seconds("REVIEW", 72 * 3600),
        "failed": retention_seconds("FAILED", 3600),
        "active": retention_seconds("ORPHAN", 3600),
        "delete": 0,
    }
    if not root.is_dir():
        return
    for candidate in root.resolve().iterdir():
        if not _safe_directory(candidate):
            continue
        if candidate.name.startswith(TRASH):
            _remove(candidate)
            continue
        with LOCK:
            if _ACTIVE[candidate] or _READERS[candidate]:
                continue
            marker = _read(candidate)
            if marker is None or now - marker["at"] < ttls[marker["state"]]:
                continue
            if (marker["state"] == "active" and _alive(marker["pid"])) or _worker_alive(candidate):
                continue
            trash = _detach(candidate)
        if trash is not None:
            _remove(trash)
            if on_expire is not None and marker["state"] != "delete":
                on_expire(candidate.name)


class JobFileResponse(FileResponse):
    """Hold a job while sending a file; only a full final GET consumes it."""

    def __init__(
        self,
        path: Path,
        *,
        job: Path,
        final: bool = False,
        on_download: Callable[[], None] | None = None,
        expired_detail: str = "Job file not found.",
        **kwargs,
    ):
        super().__init__(path, headers={"Cache-Control": "private, no-store"}, **kwargs)
        self.job = job
        self.final = final
        self.on_download = on_download
        self.expired_detail = expired_detail

    def _acquire(self) -> bool:
        with LOCK:
            path = Path(self.path)
            if (
                not _safe_directory(self.job)
                or not path.resolve().is_relative_to(self.job)
                or not path.is_file()
            ):
                return False
            marker = _read(self.job)
            if marker and (
                marker["state"] == "delete" or (self.final and marker["state"] != "ready")
            ):
                return False
            _READERS[self.job] += 1
            return True

    def _release(self, completed: bool) -> None:
        trash = None
        with LOCK:
            _READERS[self.job] -= 1
            last = not _READERS[self.job]
            if last:
                del _READERS[self.job]
            if completed:
                try:
                    record(self.job, "delete", allow_create=True)
                except OSError:
                    LOGGER.warning("Could not record completed web job download: %s", self.job.name)
                    if last:
                        trash = _detach(self.job)
            if last and (marker := _read(self.job)) and marker["state"] == "delete":
                trash = _detach(self.job)
        if completed and self.on_download:
            self.on_download()
        _remove(trash)

    async def __call__(self, scope, receive, send) -> None:
        if not self._acquire():
            # The job could expire between the route lookup and response start.
            await PlainTextResponse(self.expired_detail, 404)(scope, receive, send)
            return
        completed = False
        try:
            is_full_get = scope["method"] == "GET" and not any(
                k.lower() == b"range" for k, _ in scope.get("headers", ())
            )
            if not self.final or not is_full_get:
                await super().__call__(scope, receive, send)
                return

            async def watch_disconnect():
                while (await receive())["type"] != "http.disconnect":
                    pass
                if not completed:
                    group.cancel_scope.cancel()

            info = await run_in_threadpool(os.stat, self.path)
            self.set_stat_headers(info)
            with anyio.CancelScope(shield=True):
                stream = await anyio.open_file(self.path, "rb")
            try:
                async with anyio.create_task_group() as group:
                    group.start_soon(watch_disconnect)
                    await send(
                        {"type": "http.response.start", "status": 200, "headers": self.raw_headers}
                    )
                    written = 0
                    while True:
                        chunk = await stream.read(self.chunk_size)
                        written += len(chunk)
                        more = bool(chunk) and written < info.st_size
                        await send({"type": "http.response.body", "body": chunk, "more_body": more})
                        if not more:
                            completed = written == info.st_size
                            break
                    group.cancel_scope.cancel()
            finally:
                # A client disconnect must not cancel close() and leave a Windows file lock.
                with anyio.CancelScope(shield=True):
                    await stream.aclose()
        finally:
            with anyio.CancelScope(shield=True):
                await run_in_threadpool(self._release, completed)


def list_legacy(root: Path) -> None:
    if not root.is_dir():
        return
    for path in sorted(root.resolve().iterdir()):
        if not JOB_NAME.fullmatch(path.name) or not _safe_directory(path) or _read(path):
            continue
        size = 0
        for directory, subdirs, files in os.walk(path):
            subdirs[:] = [name for name in subdirs if _plain_directory(Path(directory) / name)]
            for name in files:
                try:
                    size += (Path(directory) / name).lstat().st_size
                except FileNotFoundError:
                    continue
        age_hours = max(0.0, (time.time() - path.stat().st_mtime) / 3600)
        print(f"{root.name}/{path.name}\t{age_hours:.1f} h\t{size} bytes")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="List untracked legacy web job folders; never delete."
    )
    parser.add_argument("--list-legacy", action="store_true", required=True)
    parser.parse_args()
    app_root = Path(__file__).resolve().parents[1]
    for job_root in (app_root / "output-today/api", app_root / "generated/weekly/api-jobs"):
        list_legacy(job_root)
