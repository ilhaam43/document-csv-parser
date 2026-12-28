import asyncio
import contextlib
import io
import json
import os
import time
import unittest
import uuid
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

from tests.web_client import authenticated_client as TestClient, configured

import app
from report_web import retention
from report_web import report_4
from weekly import api as weekly_api


@configured
class JobRetentionTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve()

    def make_job(self, state="ready", marker=True):
        job = self.root / uuid.uuid4().hex
        job.mkdir()
        (job / "input").mkdir()
        (job / "input" / "source.csv").write_bytes(b"source")
        (job / "report.xlsx").write_bytes(b"report")
        if marker:
            retention.record(job, state, allow_create=True)
        return job

    def test_daily_head_and_partial_download_do_not_consume_report(self):
        job = self.make_job()
        with patch.object(app, "API_WORK_DIR", self.root), TestClient(app.app) as client:
            url = f"/outputs/{job.name}/report.xlsx"
            head = client.head(url)
            self.assertEqual((head.status_code, head.content), (200, b""))
            partial = client.get(url, headers={"Range": "bytes=0-2"})
            self.assertEqual((partial.status_code, partial.content), (206, b"rep"))
            self.assertEqual(client.get(url, headers={"Range": "bytes=9-10"}).status_code, 416)
            self.assertTrue(job.is_dir())
            complete = client.get(url)
            self.assertEqual((complete.status_code, complete.content), (200, b"report"))
            self.assertIn("no-store", complete.headers["cache-control"])
            self.assertFalse(job.exists())
            self.assertEqual(client.get(url).status_code, 404)

    def test_active_job_cannot_be_consumed_through_an_output_url(self):
        job = self.make_job("active")
        with patch.object(app, "API_WORK_DIR", self.root), TestClient(app.app) as client:
            self.assertEqual(client.get(f"/outputs/{job.name}/report.xlsx").status_code, 404)
        self.assertTrue(job.exists())

    def test_daily_download_status_retains_no_filenames_or_workbook_details(self):
        job = self.make_job()
        store = report_4.REPORT_4_JOBS
        self.addCleanup(store.discard, job.name)
        store.register(job.name, lambda _: job)
        store.update(
            job.name,
            status="succeeded",
            filename="report.xlsx",
            stdout="generator output",
            source_warnings=["details"],
        )
        with patch.object(app, "API_WORK_DIR", self.root), TestClient(app.app) as client:
            self.assertEqual(client.get(f"/outputs/{job.name}/report.xlsx").status_code, 200)
            status = client.get(f"/jobs/report-4/{job.name}").json()
            self.assertTrue(status["downloaded"])
            self.assertIsNone(status["filename"])
            self.assertFalse(job.exists())
        self.assertEqual(
            set(store.get(job.name)),
            {
                "status",
                "created_at",
                "updated_at",
                "downloaded",
                "downloaded_at",
            },
        )

    def test_app_lifespan_sweeps_expired_but_not_legacy_jobs(self):
        ready = self.make_job()
        legacy = self.make_job(marker=False)
        with patch.dict(os.environ, {"SECM_JOB_READY_SECONDS": "1"}):
            with patch.object(retention.time, "time", return_value=time.time() - 2):
                retention.record(ready, "ready")
            with (
                patch.object(app, "API_WORK_DIR", self.root),
                patch.object(weekly_api, "JOB_ROOT", self.root / "other"),
                TestClient(app.app) as client,
            ):
                self.assertEqual(client.get("/health").status_code, 200)
            self.assertFalse(ready.exists())
            self.assertTrue(legacy.exists())

    def test_nonfinal_download_keeps_review_job(self):
        job = self.make_job("review")
        review = job / "preparation" / "catalyst-review.csv"
        review.parent.mkdir()
        review.write_text("status\nOpen\n", encoding="utf-8")
        (job / "job.json").write_text(json.dumps({"status": "waiting_review"}), encoding="utf-8")
        before = (job / retention.MARKER).read_bytes()
        with patch.object(weekly_api, "JOB_ROOT", self.root), TestClient(app.app) as client:
            response = client.get(f"/api/weekly/jobs/{job.name}/review")
            self.assertEqual(response.content, review.read_bytes())
            self.assertIn("no-store", response.headers["cache-control"])
        self.assertTrue(job.is_dir())
        self.assertEqual((job / retention.MARKER).read_bytes(), before)

    def test_sweep_classifies_restarted_jobs_using_persisted_status(self):
        ready = self.make_job()
        review = self.make_job("review")
        failed = self.make_job("failed")
        active = self.make_job("active")
        legacy = self.make_job(marker=False)
        malformed = self.make_job(marker=False)
        (malformed / retention.MARKER).write_text("broken", encoding="utf-8")
        with patch.dict(
            os.environ,
            {
                "SECM_JOB_READY_SECONDS": "20",
                "SECM_JOB_FAILED_SECONDS": "10",
                "SECM_JOB_REVIEW_SECONDS": "40",
                "SECM_JOB_ORPHAN_SECONDS": "10",
            },
        ):
            now = time.time()
            retention.sweep(self.root, now=now + 15)
            self.assertFalse(failed.exists())
            self.assertTrue(ready.exists())
            retention.sweep(self.root, now=now + 30)
            self.assertFalse(ready.exists())
            self.assertTrue(review.exists())
            retention.sweep(self.root, now=now + 50)
            self.assertFalse(review.exists())
        self.assertTrue(active.exists())
        self.assertTrue(legacy.exists())
        self.assertTrue(malformed.exists())

    def test_sweep_protects_a_worker_that_survived_the_parent(self):
        job = self.make_job("active")
        (job / ".stage-worker-4312").touch()
        with patch.object(retention, "_alive", side_effect=lambda pid: pid == 4312):
            retention.sweep(self.root, now=time.time() + 4000)
            self.assertTrue(job.exists())
        with patch.object(retention, "_alive", return_value=False):
            retention.sweep(self.root, now=time.time() + 4000)
            self.assertFalse(job.exists())

    def test_stage_worker_marks_its_work_only_for_tracked_jobs(self):
        job = self.make_job("active")
        worker_marker = job / f".stage-worker-{os.getpid()}"
        with retention.stage_worker(job / "pipeline-output" / "report.xlsx"):
            self.assertTrue(worker_marker.is_file())
        self.assertFalse(worker_marker.exists())

    def test_sweep_keeps_working_and_reading_jobs(self):
        job = self.make_job("failed")
        with retention.working(job):
            retention.sweep(self.root, now=time.time() + 4000)
            self.assertTrue(job.exists())
        retention.sweep(self.root, now=time.time() + 4000)
        self.assertFalse(job.exists())

    def test_sweep_retries_files_that_were_locked_on_windows(self):
        job = self.make_job("delete")
        trash = self.root / (retention.TRASH + job.name)
        with patch.object(retention.shutil, "rmtree", side_effect=PermissionError):
            retention.sweep(self.root)
        self.assertFalse(job.exists())
        self.assertTrue(trash.exists())
        retention.sweep(self.root)
        self.assertFalse(trash.exists())

    @unittest.skipUnless(os.name == "nt", "Requires Windows file sharing semantics")
    def test_sweep_retries_an_open_windows_file_handle(self):
        job = self.make_job("delete")
        trash = self.root / (retention.TRASH + job.name)
        with (job / "report.xlsx").open("rb") as handle:
            retention.sweep(self.root)
            self.assertTrue(job.exists() or trash.exists())
            self.assertEqual(handle.read(), b"report")
        retention.sweep(self.root)
        self.assertFalse(job.exists())
        self.assertFalse(trash.exists())

    def test_legacy_inventory_is_read_only(self):
        legacy = self.make_job(marker=False)
        tracked = self.make_job()
        with contextlib.redirect_stdout(io.StringIO()) as output:
            retention.list_legacy(self.root)
        self.assertIn(legacy.name, output.getvalue())
        self.assertNotIn(tracked.name, output.getvalue())
        self.assertTrue(legacy.is_dir())

    def test_sweep_does_not_follow_link_outside_job_root(self):
        target = self.make_job("delete")
        sibling = self.root / "sibling"
        sibling.mkdir()
        link = sibling / uuid.uuid4().hex
        try:
            link.symlink_to(target, target_is_directory=True)
        except OSError:
            self.skipTest("Creating symlinks is unavailable")
        retention.sweep(sibling)
        self.assertTrue(target.is_dir())


class JobDownloadStreamingTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.job = Path(temp.name).resolve() / uuid.uuid4().hex
        self.job.mkdir()
        self.path = self.job / "report.xlsx"
        self.path.write_bytes(b"x" * (retention.JobFileResponse.chunk_size + 1))
        retention.record(self.job, "ready", allow_create=True)
        self.scope = {
            "type": "http",
            "method": "GET",
            "headers": [],
            "extensions": {"http.response.pathsend": {}},
        }

    async def test_client_disconnect_does_not_consume_download(self):
        body_started = asyncio.Event()
        callback = Mock()

        async def receive():
            await body_started.wait()
            return {"type": "http.disconnect"}

        async def send(message):
            if message["type"] == "http.response.body" and message["more_body"]:
                body_started.set()
                await asyncio.Event().wait()

        response = retention.JobFileResponse(
            self.path, job=self.job, final=True, on_download=callback
        )
        await asyncio.wait_for(response(self.scope, receive, send), 3)
        self.assertTrue(self.path.is_file())
        callback.assert_not_called()

    async def test_successful_download_waits_for_existing_reader(self):
        paused = asyncio.Event()
        release = asyncio.Event()

        async def receive():
            await asyncio.Event().wait()

        async def pause_on_start(message):
            if message["type"] == "http.response.start":
                paused.set()
                await release.wait()

        async def send(message):
            self.assertNotEqual(message["type"], "http.response.pathsend")

        slow = retention.JobFileResponse(self.path, job=self.job, final=True)
        fast = retention.JobFileResponse(self.path, job=self.job, final=True)
        reader = asyncio.create_task(slow(self.scope, receive, pause_on_start))
        try:
            await asyncio.wait_for(paused.wait(), 3)
            await asyncio.wait_for(fast(self.scope, receive, send), 3)
            retention.sweep(self.job.parent)
            self.assertTrue(self.path.is_file())
            self.assertEqual(retention._read(self.job)["state"], "delete")
        finally:
            release.set()
            await asyncio.wait_for(reader, 3)
        self.assertFalse(self.job.exists())
