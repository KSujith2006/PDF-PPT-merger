import base64
from io import BytesIO
import unittest
import zipfile
from unittest import mock

from pypdf import PdfReader, PdfWriter
from pptx import Presentation

import app as app_module
from app import MERGE_LOCK, app


class UploadSecurityTests(unittest.TestCase):
    def setUp(self):
        app.config.update(TESTING=True)
        self.client = app.test_client()
        with app_module.RATE_LIMIT_LOCK:
            app_module.MERGE_ATTEMPTS.clear()
            app_module.GLOBAL_MERGE_ATTEMPTS.clear()

    def make_pptx(self):
        presentation = Presentation()
        presentation.slides.add_slide(presentation.slide_layouts[6])
        result = BytesIO()
        presentation.save(result)
        result.seek(0)
        return result

    def make_pdf(self, encrypted=False):
        writer = PdfWriter()
        writer.add_blank_page(width=612, height=792)
        if encrypted:
            writer.encrypt("test-password")
        result = BytesIO()
        writer.write(result)
        result.seek(0)
        return result

    def test_pdf_merge_streams_download(self):
        response = self.client.post(
            "/merge",
            data={
                "type": "pdf",
                "files": [
                    (self.make_pdf(), "one.pdf"),
                    (self.make_pdf(), "two.pdf"),
                ],
            },
            content_type="multipart/form-data",
        )
        payload = response.data
        response.close()
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.mimetype, "application/pdf")
        self.assertEqual(len(PdfReader(BytesIO(payload)).pages), 2)

    def test_rejects_mislabeled_pptx(self):
        response = self.client.post(
            "/merge",
            data={"type": "powerpoint", "files": [(BytesIO(b"not a zip"), "bad.pptx")]},
            content_type="multipart/form-data",
        )
        response.close()
        self.assertEqual(response.status_code, 400)

    def test_rejects_malformed_xml_inside_valid_pptx(self):
        source = self.make_pptx()
        malformed = BytesIO()
        with zipfile.ZipFile(source) as source_archive, zipfile.ZipFile(malformed, "w") as target_archive:
            for entry in source_archive.infolist():
                data = source_archive.read(entry.filename)
                if entry.filename == "ppt/slides/slide1.xml":
                    data = b"<broken"
                target_archive.writestr(entry, data)
        malformed.seek(0)

        response = self.client.post(
            "/merge",
            data={"type": "powerpoint", "files": [(malformed, "broken.pptx")]},
            content_type="multipart/form-data",
        )

        self.assertEqual(response.status_code, 400)
        self.assertIn("malformed XML", response.get_json()["error"])
        response.close()

    def test_deduplication_report_identifies_skipped_file_and_slide(self):
        source = self.make_pptx().getvalue()
        response = self.client.post(
            "/merge",
            data={
                "type": "powerpoint",
                "deduplicate": "true",
                "files": [
                    (BytesIO(source), "first.pptx"),
                    (BytesIO(source), "second.pptx"),
                ],
            },
            content_type="multipart/form-data",
        )

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.headers["X-SlideJoin-Skipped-Count"], "1")
        self.assertEqual(response.headers["X-SlideJoin-Skipped-Slides"], "2:1")
        response.close()

    def test_merge_requests_are_rate_limited(self):
        with mock.patch.object(app_module, "MAX_MERGES_PER_CLIENT", 1):
            first = self.client.post("/merge")
            second = self.client.post("/merge")

        self.assertEqual(first.status_code, 400)
        self.assertEqual(second.status_code, 429)
        self.assertIn("Retry-After", second.headers)
        first.close()
        second.close()

    def test_configured_password_protects_app_routes(self):
        credentials = base64.b64encode(b"test-user:test-password").decode("ascii")
        with mock.patch.object(app_module, "AUTH_USERNAME", "test-user"):
            with mock.patch.object(app_module, "AUTH_PASSWORD", "test-password"):
                unauthorized = self.client.get("/")
                authorized = self.client.get(
                    "/",
                    headers={"Authorization": f"Basic {credentials}"},
                )
                health = self.client.get("/health")

        self.assertEqual(unauthorized.status_code, 401)
        self.assertEqual(authorized.status_code, 200)
        self.assertEqual(health.status_code, 200)
        unauthorized.close()
        authorized.close()
        health.close()

    def test_required_authentication_fails_closed_without_a_password(self):
        with self.assertRaises(RuntimeError):
            app_module.validate_auth_configuration(True, "")
        app_module.validate_auth_configuration(True, "configured-secret")

    def test_integer_limits_can_be_configured_and_reject_invalid_values(self):
        with mock.patch.dict(
            app_module.os.environ,
            {"SLIDEJOIN_MAX_CONTENT_LENGTH": str(12 * app_module.MIB)},
        ):
            self.assertEqual(
                app_module.positive_int_setting(
                    "SLIDEJOIN_MAX_CONTENT_LENGTH", 100 * app_module.MIB
                ),
                12 * app_module.MIB,
            )
        with mock.patch.dict(
            app_module.os.environ,
            {"SLIDEJOIN_MAX_MERGES_PER_MINUTE": "0"},
        ):
            with self.assertRaises(RuntimeError):
                app_module.positive_int_setting(
                    "SLIDEJOIN_MAX_MERGES_PER_MINUTE", 30
                )
        self.assertEqual(
            app.config["MAX_CONTENT_LENGTH"],
            app_module.MAX_CONTENT_LENGTH,
        )

    def test_rejects_encrypted_pdf(self):
        response = self.client.post(
            "/merge",
            data={"type": "pdf", "files": [(self.make_pdf(encrypted=True), "locked.pdf")]},
            content_type="multipart/form-data",
        )
        response.close()
        self.assertEqual(response.status_code, 400)

    def test_rejects_parallel_merge_request(self):
        acquired = MERGE_LOCK.acquire(blocking=False)
        self.assertTrue(acquired, "A previous merge request did not release its lock.")
        try:
            response = self.client.post(
                "/merge",
                data={"type": "pdf", "files": [(self.make_pdf(), "one.pdf")]},
                content_type="multipart/form-data",
            )
        finally:
            MERGE_LOCK.release()
        self.assertEqual(response.status_code, 429)


if __name__ == "__main__":
    unittest.main()
