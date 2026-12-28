"""In-memory status for Daily reports and Pipeline web jobs."""

from __future__ import annotations

import time
import uuid

from collections.abc import Callable
from pathlib import Path
from threading import Lock

from fastapi import HTTPException

from .common import now_seconds
from .retention import finish_daily_job


class JobReservations:
    """Single-use IDs keep pre-upload page resume without trusting browser-generated paths."""

    def __init__(self):
        self._pending: dict[str, tuple[str, float]] = {}
        self._lock = Lock()

    def issue(self, operator: str) -> str:
        with self._lock:
            now = time.monotonic()
            while self._pending:
                oldest = next(iter(self._pending))
                if self._pending[oldest][1] > now:
                    break
                del self._pending[oldest]
            if len(self._pending) >= 4096:
                raise HTTPException(429, "Too many pending uploads.")
            job_id = uuid.uuid4().hex
            self._pending[job_id] = operator, now + 1800
            return job_id

    def consume(self, job_id: str, operator: str) -> None:
        with self._lock:
            pending = self._pending.get(job_id)
            if not pending or pending[0] != operator or pending[1] <= time.monotonic():
                raise HTTPException(409, "Upload reservation unavailable. Reload and try again.")
            del self._pending[job_id]


class DailyJobStore:
    def __init__(self, report_name: str) -> None:
        self._report_name = report_name
        self._jobs: dict[str, dict[str, object]] = {}
        self._lock = Lock()

    def register(self, job_id: str, create_directory: Callable[[str], Path]) -> Path:
        with self._lock:
            if job_id in self._jobs:
                raise HTTPException(409, detail=f"{self._report_name} job already exists.")
            path = create_directory(job_id)
            self._jobs[job_id] = {
                "status": "uploading",
                "created_at": now_seconds(),
                "updated_at": now_seconds(),
            }
            return path

    def update(self, job_id: str, **updates: object) -> None:
        with self._lock:
            if (job := self._jobs.get(job_id)) is None:
                return
            job.update(updates, updated_at=now_seconds())
            finish_daily_job(job_id, updates.get("status"))

    def get(self, job_id: str) -> dict[str, object] | None:
        with self._lock:
            job = self._jobs.get(job_id)
            return dict(job) if job is not None else None

    def discard(self, job_id: str) -> None:
        with self._lock:
            self._jobs.pop(job_id, None)

    def mark_downloaded(self, job_id: str, now: float) -> None:
        with self._lock:
            if (job := self._jobs.get(job_id)) is not None:
                self._jobs[job_id] = {
                    "status": "succeeded",
                    "created_at": job["created_at"],
                    "updated_at": now,
                    "downloaded": True,
                    "downloaded_at": now,
                }

    def expire(self, job_id: str, job_directory: Callable[[str], Path]) -> None:
        with self._lock:
            if not job_directory(job_id).exists():
                self._jobs.pop(job_id, None)

    def prune(self, cutoff: float, job_directory: Callable[[str], Path]) -> None:
        with self._lock:
            stale = [
                job_id
                for job_id, job in self._jobs.items()
                if job["updated_at"] <= cutoff
                and (
                    job.get("downloaded")
                    or (job["status"] == "failed" and not job_directory(job_id).exists())
                )
            ]
            for job_id in stale:
                del self._jobs[job_id]


DAILY_JOB_STORES = {f"report-{number}": DailyJobStore(f"Report {number}") for number in range(1, 5)}
DAILY_JOB_STORES["pipeline"] = DailyJobStore("Pipeline")
