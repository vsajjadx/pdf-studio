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


    def test_pdf_exports_to_real_docx_package(self):
        try:
            import pymupdf
            from pdf2docx import Converter
        except ImportError:
            self.skipTest("DOCX conversion dependencies are not installed")
        with tempfile.TemporaryDirectory() as folder:
            pdf_path = os.path.join(folder, "source.pdf")
            docx_path = os.path.join(folder, "output.docx")
            doc = pymupdf.open()
            page = doc.new_page()
            page.insert_text((72, 72), "Editable Word export test")
            doc.save(pdf_path)
            doc.close()
            office_bridge.export_pdf_to_docx(pdf_path, docx_path)
            self.assertTrue(zipfile.is_zipfile(docx_path))
            with zipfile.ZipFile(docx_path) as archive:
                self.assertIn("word/document.xml", archive.namelist())


if __name__ == "__main__":
    unittest.main()
