import os
import tempfile
import unittest
import zipfile

import office_bridge


class PagesPreviewTests(unittest.TestCase):
    def test_extracts_embedded_pages_pdf_preview(self):
        with tempfile.TemporaryDirectory() as folder:
            source = os.path.join(folder, "sample.pages")
            target = os.path.join(folder, "sample.pdf")
            with zipfile.ZipFile(source, "w") as archive:
                archive.writestr("preview.pdf", b"%PDF-1.7\npreview")
                archive.writestr("index.apxl", "<document/>")
            self.assertEqual(office_bridge.pages_preview(source, target), target)
            with open(target, "rb") as stream:
                self.assertTrue(stream.read().startswith(b"%PDF-"))

    def test_reports_pages_without_preview(self):
        with tempfile.TemporaryDirectory() as folder:
            source = os.path.join(folder, "sample.pages")
            with zipfile.ZipFile(source, "w") as archive:
                archive.writestr("index.apxl", "<document/>")
            with self.assertRaises(office_bridge.OfficeBridgeError):
                office_bridge.pages_preview(source, os.path.join(folder, "out.pdf"))

    def test_rejects_non_zip_pages_file(self):
        with tempfile.TemporaryDirectory() as folder:
            source = os.path.join(folder, "broken.pages")
            with open(source, "wb") as stream:
                stream.write(b"not a zip")
            with self.assertRaises(office_bridge.OfficeBridgeError):
                office_bridge.pages_preview(source, os.path.join(folder, "out.pdf"))


if __name__ == "__main__":
    unittest.main()
