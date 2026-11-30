import unittest
import uuid
from contextlib import nullcontext
from html.parser import HTMLParser
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from fastapi import FastAPI
from fastapi.testclient import TestClient
from openpyxl import Workbook

import app as app_module
from csv_to_excel import LOOKUP_REQUIRED_HEADERS
from reports.ide.list_format import REQUIRED as IDE_LIST_REQUIRED_HEADERS
from pipeline_stage_runner import StageProcessResult
from report_web import pipeline, report_1, report_2, report_3, report_4


def workbook_upload(filename, sheets):
    stream = BytesIO()
    book = Workbook()
    book.remove(book.active)
    for title, headers in sheets.items():
        book.create_sheet(title).append(headers)
    book.save(stream)
    book.close()
    return (filename, stream.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def daily_upload():
    return workbook_upload("Daily Tracking 7 September 2026.xlsx", {
        "ALL ORDER": (*LOOKUP_REQUIRED_HEADERS, "Category MLD"), "PIVOT": ("Summary",),
    })


def iphone_upload():
    return workbook_upload("Daily Tracking Iphone 4 September 2026.xlsx", {
        "ALL ORDER": ("Quo",), "ALL ORDER IPHONE": ("#Quo",), "PIVOT": ("Summary",),
        "ALL ORDER ON PROGRESS 4 Sep": ("Summary",),
    })


def ongoing_upload():
    return workbook_upload("Daily Tracking 7 September 2026.xlsx", {
        "ALL ORDER": ("Quo", "Category MLD"), "PIVOT": ("Summary",),
        "ALL ORDER ON PROGRESS 7 Sep": ("Summary",),
    })


def pipeline_uploads():
    return {
        "raw_data": ("DataOrderSD-20260907.csv",
                     b'#Quo,"Category MLD","Product Category",Extra\nQ1,new,iPhone,x\n', "text/csv"),
        "yesterday_cleaned_data": daily_upload(),
        "log_update_status": ("LogUpdateStatusOrderSD.csv", b"#Quo;Start Date\nQ1;2026-09-06\n", "text/csv"),
        "previous_ongoing_workbook": ongoing_upload(),
        "previous_iphone_workbook": iphone_upload(),
    }


class ReportJobPathTests(unittest.TestCase):
    def test_daily_forms_use_hidden_pivot_defaults(self) -> None:
        class PivotInputs(HTMLParser):
            def __init__(self):
                super().__init__()
                self.fields = []

            def handle_starttag(self, tag, attrs):
                field = dict(attrs)
                if tag == "input" and field.get("name") in {"refresh_template", "ongoing_with_pivot"}:
                    self.fields.append((field["name"], field.get("type"), field.get("value")))

        client = TestClient(app_module.app)
        daily_defaults = [("refresh_template", "hidden", "true")]
        for route, expected, labels in (
            ("/report-1", daily_defaults, ("Refresh template pivots",)),
            ("/pipeline", daily_defaults + [("ongoing_with_pivot", "hidden", "false")],
             ("Refresh Daily Tracking template pivots", "Force full ongoing pivot refresh")),
        ):
            with self.subTest(route=route):
                response = client.get(route)
                self.assertEqual(response.status_code, 200)
                parser = PivotInputs()
                parser.feed(response.text)
                self.assertEqual(parser.fields, expected)
                for label in labels:
                    self.assertNotIn(label, response.text)

    def test_report_4_public_form_only_offers_the_two_excel_uploads(self) -> None:
        class Inputs(HTMLParser):
            def __init__(self):
                super().__init__()
                self.files = []
            def handle_starttag(self, tag, attrs):
                attributes = dict(attrs)
                if tag == "input" and attributes.get("type") == "file":
                    self.files.append(attributes)
        response = TestClient(app_module.app).get("/report-4")
        self.assertEqual(response.status_code, 200)
        parser = Inputs()
        parser.feed(response.text)
        self.assertEqual([field["name"] for field in parser.files],
                         ["raw_ide_workbook", "previous_ide_workbook"])
        self.assertTrue(all("required" in field for field in parser.files))
        self.assertNotIn("collabs_csv", response.text)
        self.assertNotIn("Collabs", response.text)
        self.assertIn("IDE List Excel", response.text)

    def test_report_4_download_preserves_new_and_legacy_input_contracts(self) -> None:
        reference = workbook_upload("reference.xlsx", {"ALL ORDER": ("QUOTE ID",)})
        cases = (
            ("ide-list", workbook_upload("IDE-list-2026-11-17.xlsx",
                                         {"List": sorted(IDE_LIST_REQUIRED_HEADERS)}), None),
            ("legacy-dashboard", workbook_upload("IDE DASHBOARD 17 November 2026.xlsx",
                                                 {"ALL ORDER": ("QUOTE ID",)}),
             ("collabs.csv", b"quote_num,otc,mrc\nQ1,1,2\n", "text/csv")),
        )
        for profile, raw, collabs in cases:
            job_id = uuid.uuid4().hex
            metadata = {
                "format_profile": profile,
                "financial_source_policy": "test-policy",
                "rows": 1,
                "columns": 12,
                "pivot_tables": 2,
                "collabs_fallback_rows": int(collabs is not None),
                "zero_fallback_rows": 0,
            }

            def run_ide(raw_path, reference_path, collabs_path, output, report_date, timeout):
                self.assertEqual(raw_path.parent.name, "raw-ide")
                self.assertEqual(reference_path.parent.name, "ide-reference")
                if collabs is None:
                    self.assertIsNone(collabs_path)
                else:
                    self.assertEqual(collabs_path.parent.name, "collabs")
                    self.assertEqual(collabs_path.read_bytes(), collabs[1])
                self.assertEqual(report_date.isoformat(), "2026-11-17")
                self.assertEqual(timeout, 25 * 60)
                output.write_bytes(reference[1])
                return StageProcessResult("", "", 1.5, metadata)

            with (
                self.subTest(profile=profile),
                TemporaryDirectory() as temp_dir,
                TestClient(app_module.app) as client,
                patch.object(app_module, "API_WORK_DIR", Path(temp_dir)),
                patch.object(app_module, "_excel_process_lock", side_effect=lambda _: nullcontext()),
                patch.object(report_4, "run_ide_stage", side_effect=run_ide) as stage,
                patch.object(report_4.REPORT_4_EXECUTOR, "submit",
                             side_effect=lambda run, *args: run(*args)),
            ):
                self.addCleanup(report_4.REPORT_4_JOBS.pop, job_id, None)
                files = {"raw_ide_workbook": raw, "previous_ide_workbook": reference}
                if collabs is not None:
                    files["collabs_csv"] = collabs
                response = client.post(
                    "/convert/report-4/upload/jobs",
                    files=files,
                    data={"job_id": job_id},
                )
                self.assertEqual(response.status_code, 200, response.text)
                queued = response.json()
                self.assertEqual(queued["status"], "queued")
                self.assertEqual(queued["collabs_csv_filename"], collabs[0] if collabs else None)
                self.assertEqual(queued["filename"], "Daily Tracking IDE 17 November 2026.xlsx")
                finished = client.get(queued["status_url"]).json()
                self.assertEqual(finished["status"], "succeeded")
                for key, value in metadata.items():
                    self.assertEqual(finished[key], value)
                download = client.get(finished["download_url"])
                self.assertEqual(download.status_code, 200)
                self.assertEqual(download.content, reference[1])
                self.assertFalse(stage.call_args.args[3].exists())
                downloaded = client.get(queued["status_url"]).json()
                self.assertTrue(downloaded["downloaded"])
                self.assertNotIn("download_url", downloaded)

    def test_report_4_legacy_without_collabs_returns_clear_error(self) -> None:
        with TemporaryDirectory() as temp_dir:
            job_id = uuid.uuid4().hex
            with patch.object(app_module, "API_WORK_DIR", Path(temp_dir)), \
                 patch.object(report_4.REPORT_4_EXECUTOR, "submit") as submit:
                response = TestClient(app_module.app).post(
                    "/convert/report-4/upload/jobs",
                    files={"raw_ide_workbook": workbook_upload("IDE DASHBOARD 17 November 2026.xlsx",
                                                               {"ALL ORDER": ("QUOTE ID",)}),
                           "previous_ide_workbook": workbook_upload("reference.xlsx",
                                                                    {"ALL ORDER": ("QUOTE ID",)})},
                    data={"job_id": job_id},
                )
            self.assertEqual(response.status_code, 400)
            self.assertIn("requires the Collabs", response.json()["detail"])
            submit.assert_not_called()
            self.assertFalse((Path(temp_dir) / job_id).exists())
            with report_4.REPORT_4_JOBS_LOCK:
                self.assertEqual(report_4.REPORT_4_JOBS.pop(job_id)["status"], "failed")

    def test_report_1_uses_job_local_input_and_output_paths(self) -> None:
        with TemporaryDirectory() as temp_dir:
            api_work_dir = Path(temp_dir).resolve()
            client_job_id = uuid.uuid4().hex
            client = TestClient(app_module.app)
            with (
                patch.object(app_module, "API_WORK_DIR", api_work_dir),
                patch.object(report_1.REPORT_1_EXECUTOR, "submit") as submit,
            ):
                response = client.post(
                    "/convert/upload/jobs",
                    files={
                        "raw_data": (
                            "DataOrderSD-20260828-060743.csv",
                            b"quo,status\nQ1,new\n",
                            "text/csv",
                        ),
                        "yesterday_cleaned_data": (
                            "Daily Tracking 27 August 2026.xlsx",
                            b"uploaded-reference",
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        ),
                    },
                    data={"job_id": client_job_id, "refresh_template": "true"},
                )

            self.assertEqual(response.status_code, 200)
            self.assertEqual(response.json()["job_id"], client_job_id)
            submitted = submit.call_args.args
            raw_path = submitted[2]
            reference_path = submitted[3]
            output_path = submitted[4]

            self.assertEqual(raw_path.parent.name, "raw-data")
            self.assertEqual(reference_path.parent.name, "daily-reference")
            self.assertEqual(raw_path.parent.parent, reference_path.parent.parent)
            self.assertEqual(raw_path.parent.parent.name, "input")
            self.assertEqual(output_path.parent, raw_path.parent.parent.parent)
            self.assertNotEqual(output_path.parent, (app_module.APP_ROOT / app_module.CONVERSION_OUTPUT_DIR).resolve())
            self.assertEqual(output_path.name, "Daily Tracking 28 August 2026.xlsx")
            with report_1.REPORT_1_JOBS_LOCK:
                report_1.REPORT_1_JOBS.pop(client_job_id, None)

    def test_report_1_uploads_preserve_refresh_flags_and_download(self) -> None:
        for queued in (True, False):
            job_id = uuid.uuid4().hex
            contents = daily_upload()[1]

            def run_daily(raw, reference, output, refresh, *args, **kwargs):
                self.assertEqual(raw.parent.name, "raw-data")
                self.assertEqual(reference.parent.name, "daily-reference")
                self.assertIs(refresh, queued)
                output.write_bytes(contents)
                return StageProcessResult("", "", 1.5)

            with (
                self.subTest(queued=queued),
                TemporaryDirectory() as temp_dir,
                TestClient(app_module.app) as client,
                patch.object(app_module, "API_WORK_DIR", Path(temp_dir)),
                patch.object(app_module, "_excel_process_lock", side_effect=lambda _: nullcontext()),
                patch.object(report_1, "run_daily_stage", side_effect=run_daily) as stage,
                patch.object(report_1.REPORT_1_EXECUTOR, "submit",
                             side_effect=lambda run, *args: run(*args)),
            ):
                self.addCleanup(report_1.REPORT_1_JOBS.pop, job_id, None)
                inputs = pipeline_uploads()
                files = {key: inputs[key] for key in ("raw_data", "yesterday_cleaned_data")}
                route = "/convert/upload" + ("/jobs" if queued else "")
                data = {"job_id": job_id, "refresh_template": "true"} if queued else {}
                response = client.post(route, files=files, data=data)
                self.assertEqual(response.status_code, 200, response.text)
                payload = response.json()
                self.assertIs(payload["refresh_template"], queued)
                if queued:
                    self.assertEqual(payload["status"], "queued")
                    payload = client.get(payload["status_url"]).json()
                    self.assertEqual(payload["status"], "succeeded")
                self.assertEqual(payload["filename"], "Daily Tracking 7 September 2026.xlsx")
                self.assertEqual(payload["elapsed_seconds"], 1.5)
                download = client.get(payload["download_url"])
                self.assertEqual(download.status_code, 200)
                self.assertEqual(download.content, contents)
                self.assertFalse(stage.call_args.args[2].exists())
                if queued:
                    downloaded = client.get(f"/jobs/report-1/{job_id}").json()
                    self.assertTrue(downloaded["downloaded"])
                    self.assertNotIn("download_url", downloaded)

    def test_report_1_legacy_path_resolves_from_app_root_preserving_options(self) -> None:
        with TemporaryDirectory() as temp_dir:
            root = Path(temp_dir).resolve()
            raw = root / "input-today" / "input.csv"
            raw.parent.mkdir()
            raw.write_text("quo;status\nQ1;new\n", encoding="utf-8")
            web = FastAPI()
            web.include_router(report_1.create_router(
                app_root=root,
                frontend_page=app_module.frontend_page,
                job_directory=app_module._api_job_directory,
                initialized_com_thread=nullcontext,
                run_locked_excel_stage=app_module._run_locked_excel_stage,
                run_with_excel_watchdog=app_module._run_with_excel_watchdog,
            ))
            with TestClient(web) as client, patch.object(report_1, "convert_one") as convert:
                response = client.post("/convert/path", json={
                    "input_path": "input-today/input.csv", "output_path": "export/result.xlsx",
                    "delimiter": ";", "encoding": "utf-8", "dedupe": True,
                })
            self.assertEqual(response.status_code, 200, response.text)
            output = root / "export" / "result.xlsx"
            source, target, options = convert.call_args.args
            self.assertEqual(source, raw)
            self.assertEqual(target, output)
            self.assertEqual(options.delimiter, ";")
            self.assertEqual(options.encoding, "utf-8")
            self.assertTrue(options.dedupe)
            self.assertFalse(options.refresh_template)
            payload = response.json()
            self.assertEqual(payload["input_files"], [str(raw)])
            self.assertEqual(payload["output_files"], [str(output)])
            self.assertFalse(payload["refresh_template"])

    def test_report_4_honors_client_job_id_for_page_resume(self) -> None:
        with TemporaryDirectory() as temp_dir:
            api_work_dir = Path(temp_dir).resolve()
            client_job_id = uuid.uuid4().hex
            client = TestClient(app_module.app)
            with (
                patch.object(app_module, "API_WORK_DIR", api_work_dir),
                patch.object(report_4.REPORT_4_EXECUTOR, "submit") as submit,
            ):
                response = client.post(
                    "/convert/report-4/upload/jobs",
                    files={
                        "raw_ide_workbook": (
                            "IDE DASHBOARD 7 September 2026.xlsx",
                            b"raw-ide",
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        ),
                        "previous_ide_workbook": (
                            "Daily Tracking IDE 4 September 2026.xlsx",
                            b"previous-ide",
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        ),
                        "collabs_csv": (
                            "bq-results.csv",
                            b"quote_id,otc,mrc\nQ1,0,0\n",
                            "text/csv",
                        ),
                    },
                    data={"job_id": client_job_id},
                )

            self.assertEqual(response.status_code, 200)
            self.assertEqual(response.json()["job_id"], client_job_id)
            self.assertEqual(submit.call_args.args[1], client_job_id)
            self.assertEqual(submit.call_args.args[5].name, "Daily Tracking IDE 7 September 2026.xlsx")
            with report_4.REPORT_4_JOBS_LOCK:
                report_4.REPORT_4_JOBS.pop(client_job_id, None)

    def test_report_2_and_3_honor_client_job_ids_for_page_resume(self) -> None:
        cases = (
            (
                "/convert/report-2/upload/jobs",
                report_2.REPORT_2_EXECUTOR,
                report_2.REPORT_2_JOBS,
                report_2.REPORT_2_JOBS_LOCK,
                {
                    "tracking_workbook": (
                        "Daily Tracking 7 September 2026.xlsx",
                        b"daily",
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    ),
                    "log_update_status": ("LogUpdateStatusOrderSD.csv", b"quo,status\nQ1,new\n", "text/csv"),
                    "previous_ongoing_workbook": (
                        "Daily Tracking 4 September 2026 On Going.xlsx",
                        b"ongoing",
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    ),
                },
            ),
            (
                "/convert/report-3/upload/jobs",
                report_3.REPORT_3_EXECUTOR,
                report_3.REPORT_3_JOBS,
                report_3.REPORT_3_JOBS_LOCK,
                {
                    "tracking_workbook": daily_upload(),
                    "previous_iphone_workbook": iphone_upload(),
                },
            ),
        )

        for endpoint, executor, jobs, jobs_lock, files in cases:
            with self.subTest(endpoint=endpoint), TemporaryDirectory() as temp_dir:
                client_job_id = uuid.uuid4().hex
                client = TestClient(app_module.app)
                with (
                    patch.object(app_module, "API_WORK_DIR", Path(temp_dir).resolve()),
                    patch.object(executor, "submit") as submit,
                ):
                    response = client.post(endpoint, files=files, data={"job_id": client_job_id})

                self.assertEqual(response.status_code, 200)
                self.assertEqual(response.json()["job_id"], client_job_id)
                self.assertEqual(submit.call_args.args[1], client_job_id)
                with jobs_lock:
                    jobs.pop(client_job_id, None)

    def test_pipeline_uses_isolated_input_roles_and_job_local_outputs(self) -> None:
        with TemporaryDirectory() as temp_dir:
            api_work_dir = Path(temp_dir).resolve()
            client_job_id = uuid.uuid4().hex
            client = TestClient(app_module.app)
            with (
                patch.object(app_module, "API_WORK_DIR", api_work_dir),
                patch.object(pipeline.PIPELINE_EXECUTOR, "submit") as submit,
            ):
                response = client.post(
                    "/convert/pipeline/upload/jobs",
                    files=pipeline_uploads(),
                    data={
                        "job_id": client_job_id,
                        "refresh_template": "true",
                        "ongoing_with_pivot": "false",
                    },
                )

            self.assertEqual(response.status_code, 200)
            self.assertEqual(response.json()["job_id"], client_job_id)
            submitted = submit.call_args.args
            input_paths = submitted[2:7]
            output_dir = submitted[7]
            zip_path = submitted[8]

            self.assertEqual(
                {path.parent.name for path in input_paths},
                {"raw-data", "daily-reference", "log-update", "ongoing-reference", "iphone-reference"},
            )
            input_root = input_paths[0].parent.parent
            self.assertTrue(all(path.parent.parent == input_root for path in input_paths))
            self.assertEqual(input_root.name, "input")
            self.assertEqual(output_dir.parent, input_root.parent)
            self.assertEqual(output_dir.name, "pipeline-output")
            self.assertEqual(zip_path.parent, input_root.parent)
            self.assertEqual(zip_path.parent.name, client_job_id)
            with pipeline.PIPELINE_JOBS_LOCK:
                pipeline.PIPELINE_JOBS.pop(client_job_id, None)

    def test_report_2_uploads_preserve_pivot_options_and_download_contract(self) -> None:
        for queued in (True, False):
            job_id = uuid.uuid4().hex
            contents = ongoing_upload()[1]

            def run_ongoing(tracking, log, reference, output, with_pivot, *args, **kwargs):
                self.assertEqual(tracking.parent.name, "daily-tracking")
                self.assertEqual(log.parent.name, "log-update")
                self.assertEqual(reference.parent.name, "ongoing-reference")
                self.assertIs(with_pivot, not queued)
                output.write_bytes(contents)
                return StageProcessResult("", "", 1.5)

            with (
                self.subTest(queued=queued),
                TemporaryDirectory() as temp_dir,
                TestClient(app_module.app) as client,
                patch.object(app_module, "API_WORK_DIR", Path(temp_dir)),
                patch.object(app_module, "_excel_process_lock", side_effect=lambda _: nullcontext()),
                patch.object(report_2, "run_ongoing_stage", side_effect=run_ongoing) as stage,
                patch.object(report_2.REPORT_2_EXECUTOR, "submit",
                             side_effect=lambda run, *args: run(*args)),
            ):
                self.addCleanup(report_2.REPORT_2_JOBS.pop, job_id, None)
                inputs = {
                    "tracking_workbook": daily_upload(),
                    "previous_ongoing_workbook": ongoing_upload(),
                    "log_update_status": ("Log.csv", b"#Quo;Start Date\nQ1;2026-09-06\n", "text/csv"),
                }
                route = "/convert/report-2/upload" + ("/jobs" if queued else "")
                data = {"job_id": job_id} if queued else {"with_pivot": "true"}
                response = client.post(route, files=inputs, data=data)
                self.assertEqual(response.status_code, 200, response.text)
                payload = response.json()
                self.assertIs(payload["with_pivot"], not queued)
                if queued:
                    self.assertEqual(payload["status"], "queued")
                    payload = client.get(payload["status_url"]).json()
                    self.assertEqual(payload["status"], "succeeded")
                self.assertEqual(payload["elapsed_seconds"], 1.5)
                self.assertEqual(payload["filename"], "Daily Tracking 7 September 2026 On Going.xlsx")
                download = client.get(payload["download_url"])
                self.assertEqual(download.status_code, 200)
                self.assertEqual(download.content, contents)
                self.assertFalse(stage.call_args.args[3].exists())
                if queued:
                    status = client.get(f"/jobs/report-2/{job_id}").json()
                    self.assertTrue(status["downloaded"])
                    self.assertNotIn("download_url", status)

    def test_report_3_status_and_shared_download_use_the_same_job(self) -> None:
        job_id = uuid.uuid4().hex
        with (
            TemporaryDirectory() as temp_dir,
            TestClient(app_module.app) as client,
            patch.object(app_module, "API_WORK_DIR", Path(temp_dir)),
            patch.object(report_3.REPORT_3_EXECUTOR, "submit") as submit,
        ):
            self.addCleanup(report_3.REPORT_3_JOBS.pop, job_id, None)
            page = client.get("/report-3")
            self.assertEqual(page.status_code, 200)
            self.assertIn("/static/report-3.js", page.text)
            response = client.post(
                "/convert/report-3/upload/jobs",
                files={"tracking_workbook": daily_upload(), "previous_iphone_workbook": iphone_upload()},
                data={"job_id": job_id},
            )
            self.assertEqual(response.status_code, 200, response.text)
            status_url = response.json()["status_url"]
            self.assertEqual(status_url, f"/jobs/report-3/{job_id}")
            queued = client.get(status_url).json()
            self.assertEqual(queued["status"], "queued")
            self.assertNotIn("download_url", queued)

            output_path = submit.call_args.args[-1]
            contents = iphone_upload()[1]
            output_path.write_bytes(contents)
            report_3.set_report_3_job(job_id, status="succeeded", elapsed_seconds=1.5)
            finished = client.get(status_url).json()
            self.assertEqual(finished["elapsed_seconds"], 1.5)
            download = client.get(finished["download_url"])
            self.assertEqual(download.status_code, 200)
            self.assertEqual(download.content, contents)

            downloaded = client.get(status_url).json()
            self.assertTrue(downloaded["downloaded"])
            self.assertNotIn("download_url", downloaded)
            self.assertFalse(output_path.exists())

    def test_report_3_rejects_wrong_reference_and_corrupt_upload_before_excel(self) -> None:
        for tracking, reference, message in (
            (daily_upload(), ongoing_upload(), "Missing worksheet(s): ALL ORDER IPHONE"),
            (("broken.xlsx", b"not a workbook", "application/octet-stream"), iphone_upload(),
             "Daily Tracking Excel (broken.xlsx): Cannot read"),
            (workbook_upload("Daily Tracking 7 September 2026.xlsx", {"ALL ORDER": ("#Quo",)}),
             iphone_upload(), "missing header(s): Product Category"),
            (("undated.xlsx", *daily_upload()[1:]), iphone_upload(), "filename must include the report date"),
        ):
            for queued in (True, False):
                with (
                    self.subTest(message=message, queued=queued),
                    TemporaryDirectory() as temp_dir,
                    patch.object(app_module, "API_WORK_DIR", Path(temp_dir)),
                    patch.object(report_3.REPORT_3_EXECUTOR, "submit") as submit,
                    patch.object(report_3, "run_iphone_stage") as run,
                ):
                    job_id = uuid.uuid4().hex
                    with TestClient(app_module.app) as client:
                        response = client.post(
                            "/convert/report-3/upload" + ("/jobs" if queued else ""),
                            files={"tracking_workbook": tracking, "previous_iphone_workbook": reference},
                            data={"job_id": job_id},
                        )
                    self.assertEqual(response.status_code, 400, response.text)
                    self.assertIn(message, response.json()["detail"])
                    submit.assert_not_called()
                    run.assert_not_called()
                    if queued:
                        self.assertEqual(report_3.REPORT_3_JOBS.pop(job_id)["status"], "failed")

    def test_pipeline_stage_order_defaults_and_zip_download(self) -> None:
        for queued in (True, False):
            stages = []
            inputs = []

            def record(name, tracking, output, refresh=None):
                stages.append((name, refresh))
                inputs.append(tracking)
                output.write_bytes(name.encode())
                return StageProcessResult("", "", 1.0)

            job_id = uuid.uuid4().hex
            with (
                self.subTest(queued=queued),
                TemporaryDirectory() as temp_dir,
                TestClient(app_module.app) as client,
                patch.object(app_module, "API_WORK_DIR", Path(temp_dir)),
                patch.object(app_module, "_excel_process_lock", side_effect=lambda _: nullcontext()),
                patch.object(pipeline.PIPELINE_EXECUTOR, "submit",
                             side_effect=lambda run, *args: run(*args)),
                patch.object(pipeline, "run_daily_stage", side_effect=lambda raw, ref, out, refresh, **kw:
                             record("Daily", raw, out, refresh)),
                patch.object(pipeline, "run_ongoing_stage", side_effect=lambda daily, log, ref, out, refresh, **kw:
                             record("Ongoing", daily, out, refresh)),
                patch.object(pipeline, "run_iphone_stage", side_effect=lambda daily, ref, out, timeout:
                             record("iPhone", daily, out)),
            ):
                self.addCleanup(pipeline.PIPELINE_JOBS.pop, job_id, None)
                fields = {"job_id": job_id} if queued else {}
                route = "/convert/pipeline/upload" + ("/jobs" if queued else "")
                response = client.post(route, files=pipeline_uploads(), data=fields)
                self.assertEqual(response.status_code, 200, response.text)
                result = response.json()
                if queued:
                    self.assertEqual(result["status"], "queued")
                    result = client.get(result["status_url"]).json()
                    self.assertEqual(result["status"], "succeeded")
                self.assertEqual(stages, [("Daily", True), ("Ongoing", False), ("iPhone", None)])
                self.assertEqual(inputs[1], inputs[2])
                self.assertEqual(inputs[1].name, result["output_files"][0])
                download = client.get(result["download_url"])
                self.assertEqual(download.status_code, 200)
                with ZipFile(BytesIO(download.content)) as archive:
                    self.assertEqual(archive.namelist(), result["output_files"])
                    self.assertEqual([archive.read(name) for name in archive.namelist()],
                                     [b"Daily", b"Ongoing", b"iPhone"])
                self.assertEqual(client.get(result["download_url"]).status_code, 404)
                if queued:
                    status = client.get(f"/jobs/pipeline/{job_id}").json()
                    self.assertTrue(status["downloaded"])
                    self.assertNotIn("download_url", status)

    def test_pipeline_rejects_wrong_extensions_before_saving_uploads(self) -> None:
        expected_extensions = {
            "raw_data": ".csv",
            "yesterday_cleaned_data": ".xlsx",
            "log_update_status": ".csv",
            "previous_ongoing_workbook": ".xlsx",
            "previous_iphone_workbook": ".xlsx",
        }
        with (
            TemporaryDirectory() as temp_dir,
            TestClient(app_module.app) as client,
            patch.object(app_module, "API_WORK_DIR", Path(temp_dir)),
            patch.object(pipeline, "save_upload_file") as save,
        ):
            for route in ("/convert/pipeline/upload", "/convert/pipeline/upload/jobs"):
                for field, extension in expected_extensions.items():
                    with self.subTest(route=route, field=field):
                        job_id = uuid.uuid4().hex
                        files = pipeline_uploads()
                        files[field] = ("wrong.txt", b"data", "text/plain")
                        response = client.post(route, files=files, data={"job_id": job_id})
                        self.assertEqual(response.status_code, 400, response.text)
                        self.assertEqual(
                            response.json()["detail"], f"{field} must be a {extension} file."
                        )
                        self.assertNotIn(job_id, pipeline.PIPELINE_JOBS)
            save.assert_not_called()
            self.assertEqual(list(Path(temp_dir).iterdir()), [])

    def test_pipeline_rejects_bad_csv_before_any_stage(self) -> None:
        for queued in (True, False):
            with (
                self.subTest(queued=queued),
                TemporaryDirectory() as temp_dir,
                patch.object(app_module, "API_WORK_DIR", Path(temp_dir)),
                patch.object(pipeline.PIPELINE_EXECUTOR, "submit") as submit,
                patch.object(pipeline, "run_daily_stage") as run,
            ):
                files = pipeline_uploads()
                files["log_update_status"] = ("wrong.csv", b"Quo,Status\nQ1,new\n", "text/csv")
                job_id = uuid.uuid4().hex
                with TestClient(app_module.app) as client:
                    response = client.post("/convert/pipeline/upload" + ("/jobs" if queued else ""),
                                           files=files, data={"job_id": job_id})
                self.assertEqual(response.status_code, 400, response.text)
                self.assertEqual(response.json()["detail"],
                                 "Log Update Status CSV (wrong.csv): Missing CSV header(s): Start Date.")
                submit.assert_not_called()
                run.assert_not_called()
                if queued:
                    self.assertEqual(pipeline.PIPELINE_JOBS.pop(job_id)["status"], "failed")


if __name__ == "__main__":
    unittest.main()
