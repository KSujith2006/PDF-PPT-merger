from io import BytesIO
import unittest

from pypdf import PdfReader, PdfWriter

from app import MERGE_LOCK, app


class UploadSecurityTests(unittest.TestCase):
    def setUp(self):
        app.config.update(TESTING=True)
        self.client = app.test_client()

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
