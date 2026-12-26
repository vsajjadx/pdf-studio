import os
import tempfile
import unittest
from unittest import mock

import office_bridge


class BundledOfficeBridgeTests(unittest.TestCase):
    def test_pages_to_docx_uses_bundled_pages_bridge(self):
        with tempfile.TemporaryDirectory() as folder:
            source = os.path.join(folder, "input.pages")
            target = os.path.join(folder, "output.docx")
            open(source, "wb").close()

            def fake_run(args, timeout=180):
                self.assertIn("pages-bridge.exe", args[0])
                self.assertEqual(args[1:3], ["to-docx", source])
                with open(target, "wb") as stream:
                    stream.write(b"PK\\x03\\x04")

            with mock.patch.object(office_bridge, "_pages_bridge", return_value="pages-bridge.exe"), mock.patch.object(office_bridge, "_run", side_effect=fake_run):
                self.assertEqual(office_bridge.pages_to_docx(source, target), target)
            self.assertTrue(os.path.getsize(target))

    def test_word_to_pdf_uses_bundled_python_engine(self):
        with tempfile.TemporaryDirectory() as folder:
            source = os.path.join(folder, "input.docx")
            target = os.path.join(folder, "output.pdf")
            open(source, "wb").close()
            class FakeDocument:
                def __init__(self, path):
                    self.path = path
                def save(self, path, fmt):
                    with open(path, "wb") as stream:
                        stream.write(b"%PDF-1.7\\n")
            class FakeAw:
                Document = FakeDocument
                class SaveFormat:
                    PDF = object()
            with mock.patch.dict("sys.modules", {"aspose_words_foss": FakeAw}):
                self.assertEqual(office_bridge._word_to_pdf(source, target), target)
            with open(target, "rb") as stream:
                self.assertTrue(stream.read(5) == b"%PDF-")

    def test_pages_writeback_calls_bundled_converter(self):
        with tempfile.TemporaryDirectory() as folder:
            docx = os.path.join(folder, "edited.docx")
            pages = os.path.join(folder, "original.pages")
            output = os.path.join(folder, "saved.pages")
            for path in (docx, pages):
                open(path, "wb").close()
            def fake_run(args, timeout=180):
                self.assertEqual(args[1], "to-pages")
                with open(output, "wb") as stream:
                    stream.write(b"PK\\x03\\x04")
            with mock.patch.object(office_bridge, "_pages_bridge", return_value="pages-bridge.exe"), mock.patch.object(office_bridge, "_run", side_effect=fake_run):
                self.assertEqual(office_bridge.docx_to_pages(docx, pages, output), output)


if __name__ == "__main__":
    unittest.main()
