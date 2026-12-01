import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

from fastapi import HTTPException

from report_web.jobs import DAILY_JOB_STORES, DailyJobStore


class DailyJobStoreTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        self.store = DailyJobStore("Report 4")

    def job_path(self, job_id):
        return self.root / job_id

    def test_duplicate_registration_leaves_existing_job_and_directory_intact(self):
        create = Mock(side_effect=self.job_path)
        self.assertEqual(self.store.register("job", create), self.job_path("job"))
        self.store.update("job", status="queued", filename="report.xlsx")
        with self.assertRaises(HTTPException) as error:
            self.store.register("job", create)
        self.assertEqual(
            (error.exception.status_code, error.exception.detail),
            (409, "Report 4 job already exists."),
        )
        create.assert_called_once_with("job")
        self.assertEqual(self.store.get("job")["filename"], "report.xlsx")

    def test_failed_directory_setup_does_not_register_status(self):
        with self.assertRaises(OSError):
            self.store.register("job", Mock(side_effect=OSError))
        self.assertIsNone(self.store.get("job"))

    def test_status_snapshot_is_a_copy_and_does_not_touch_disk(self):
        self.store.register("job", self.job_path)
        with patch("report_web.jobs.finish_daily_job") as finish:
            self.store.update("job", status="succeeded", filename="report.xlsx")
            original = self.store.get("job")
            original["status"] = "failed"
            self.assertEqual(self.store.get("job")["status"], "succeeded")
            self.assertIsNone(self.store.get("missing"))
            self.store.update("missing", status="failed")
            finish.assert_called_once_with("job", "succeeded")

    def test_store_can_expire_removed_artifacts_and_prune_old_statuses(self):
        for job_id in ("removed", "locked", "downloaded", "active", "ready", "expired"):
            self.store.register(job_id, self.job_path)
        self.store.update("removed", status="failed")
        self.store.update("locked", status="failed")
        self.job_path("locked").mkdir()
        self.store.update("ready", status="succeeded")
        self.store.mark_downloaded("downloaded", 1)
        self.store.expire("locked", self.job_path)
        self.store.expire("expired", self.job_path)
        self.store.prune(float("inf"), self.job_path)
        for job_id in ("removed", "downloaded", "expired"):
            self.assertIsNone(self.store.get(job_id))
        for job_id in ("locked", "active", "ready"):
            self.assertIsNotNone(self.store.get(job_id))

    def test_daily_reports_and_pipeline_have_independent_stores(self):
        self.assertEqual(len({id(store) for store in DAILY_JOB_STORES.values()}), 5)
        self.assertEqual(
            set(DAILY_JOB_STORES), {"report-1", "report-2", "report-3", "report-4", "pipeline"}
        )
