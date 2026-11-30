import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from fastapi import FastAPI
from fastapi.testclient import TestClient

import app
from report_web import email
from send_report_1_email import LEGEND_CAPTURE_SCALE, TABLE_CAPTURE_SCALE
from send_report_2_email import REPORT_2_IMAGE_IDS
from send_report_4_email import REPORT_4_IMAGE_IDS


class EmailRoutesTests(unittest.TestCase):
    def test_prepare_routes_capture_the_expected_images_without_smtp(self) -> None:
        report_1_ids = (
            "target-complete-table",
            "target-complete-legend",
            "target-after-table",
            "target-after-legend",
        )
        ids_by_report = {
            1: report_1_ids,
            2: REPORT_2_IMAGE_IDS,
            3: ("report-3-pivot",),
            4: REPORT_4_IMAGE_IDS,
        }
        expected_files = {
            1: ["file1.jpg", "file2.png", "file3.jpg", "file4.png"],
            2: ["file5.jpg", "file6.png", "file7.jpg", "file8.png", "file9.jpg"],
            3: ["file10.jpg"],
            4: ["file11.jpg", "file12.png", "file13.jpg", "file14.png"],
        }

        def ranges(number):
            return [("A1:B2", content_id) for content_id in ids_by_report[number]]

        def capture(workbook, image_path, worksheet, cell_range, **kwargs):
            self.assertEqual(workbook.read_bytes(), b"workbook")
            self.assertEqual(worksheet, "PIVOT")
            self.assertEqual(cell_range, "A1:B2")
            is_legend = image_path.suffix == ".png"
            self.assertEqual(
                kwargs["scale"], LEGEND_CAPTURE_SCALE if is_legend else TABLE_CAPTURE_SCALE
            )
            self.assertIs(kwargs.get("trim_whitespace", False), is_legend)
            image_path.write_bytes(b"image")

        with TemporaryDirectory() as directory:
            root = Path(directory)
            web = FastAPI()
            web.include_router(email.create_router(app_root=root, frontend_page=app.frontend_page))
            with (
                TestClient(web) as client,
                patch.dict(
                    "os.environ",
                    {
                        "SCREENSHOT_ROOT": str(root / "screenshots"),
                        "SCREENSHOT_BASE_URL": "https://reports.example/screenshots",
                    },
                ),
                patch.object(email, "discover_pivot_ranges", return_value=ranges(1)),
                patch.object(email, "report_2_ranges", return_value=ranges(2)),
                patch.object(email, "report_3_target_complete_range", return_value="A1:B2"),
                patch.object(email, "report_4_ranges", return_value=ranges(4)),
                patch.object(email, "excel_range_to_png", side_effect=capture),
                patch("send_report_1_email.request.urlopen") as send,
            ):
                for number, content_ids in ids_by_report.items():
                    routes = ["/email-report/prepare", f"/email-report-{number}/send"]
                    if number == 1:
                        routes.append("/email-report/send")
                    for route in routes:
                        with self.subTest(number=number, route=route):
                            payload = {
                                "report_number": str(number),
                                "recipient": "report@example.test",
                                "subject": "Report",
                                "dry_run": "false",
                                "message": "".join(f'<img src="cid:{cid}">' for cid in content_ids),
                            }
                            response = client.post(
                                route,
                                data=payload,
                                files={"workbook": ("reference.xlsx", b"workbook")},
                            )
                            self.assertEqual(response.status_code, 200, response.text)
                            result = response.json()
                            self.assertEqual(result["status"], "prepared")
                            self.assertIs(result["smtp_delivery_required"], True)
                            urls = result["public_images"]
                            self.assertEqual(
                                [url.rsplit("/", 1)[1] for url in urls], expected_files[number]
                            )
                            self.assertEqual(
                                result["email_message"],
                                "".join(f'<img src="{url}">' for url in urls),
                            )
                            if number == 3:
                                self.assertEqual(result["image_filename"], "file10.jpg")
                                self.assertEqual(result["range"], "A1:B2")
                                self.assertNotIn("image_filenames", result)
                                self.assertNotIn("ranges", result)
                            else:
                                self.assertEqual(result["image_filenames"], expected_files[number])
                                self.assertEqual(result["ranges"], ["A1:B2"] * len(content_ids))
                                self.assertNotIn("image_filename", result)
                            if number == 1:
                                self.assertEqual(Path(result["image_dir"]).name, "images")
                            else:
                                self.assertEqual(
                                    Path(result["image_path"]).name,
                                    f"reference - report-{number}-pivot.png",
                                )
                send.assert_not_called()

    def test_legacy_email_page_and_sender_download(self) -> None:
        with TestClient(app.app) as client:
            redirect = client.get("/email-report", follow_redirects=False)
            self.assertEqual(redirect.status_code, 307)
            self.assertEqual(redirect.headers["location"], "/email-report-1")
            for number in range(1, 5):
                self.assertEqual(client.get(f"/email-report-{number}").status_code, 200)
            sender = client.get("/tools/local_send_report_email.py")
            self.assertEqual(sender.status_code, 200)
            self.assertEqual(
                sender.content, (app.APP_ROOT / "local_send_report_email.py").read_bytes()
            )
