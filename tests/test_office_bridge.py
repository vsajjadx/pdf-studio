import os
import tempfile
import unittest
import zipfile
import hashlib
import types
from unittest import mock

import office_bridge


class BundledOfficeBridgeTests(unittest.TestCase):
    def _write_minimal_docx(self, path):
        """Create a tiny real OOXML package so CI exercises the installed converter, not a mock."""
        content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>'''
        relationships = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>'''
        document = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
<w:p><w:r><w:t>PDF Studio offline Word conversion smoke test</w:t></w:r></w:p>
<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
</w:body></w:document>'''
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as package:
            package.writestr("[Content_Types].xml", content_types)
            package.writestr("_rels/.rels", relationships)
            package.writestr("word/document.xml", document)

    def test_real_ooxml_word_formats_convert_without_mutating_sources(self):
        with tempfile.TemporaryDirectory() as folder:
            for extension in (".docx", ".docm", ".dotx", ".dotm"):
                with self.subTest(extension=extension):
                    source = os.path.join(folder, "input" + extension)
                    target = os.path.join(folder, "output" + extension + ".pdf")
                    self._write_minimal_docx(source)
                    with open(source, "rb") as stream:
                        original_hash = hashlib.sha256(stream.read()).digest()
                    office_bridge._word_to_pdf(source, target)
                    with open(target, "rb") as stream:
                        self.assertTrue(stream.read(5).startswith(b"%PDF-"))
                    with open(source, "rb") as stream:
                        self.assertEqual(hashlib.sha256(stream.read()).digest(), original_hash)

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

    def test_real_rtf_document_converts_to_pdf(self):
        with tempfile.TemporaryDirectory() as folder:
            source = os.path.join(folder, "input.rtf")
            target = os.path.join(folder, "output.pdf")
            with open(source, "w", encoding="ascii") as stream:
                stream.write(r"{\rtf1\ansi\deff0 {\fonttbl{\f0 Arial;}}\f0\fs24 PDF Studio RTF conversion smoke test\par}")
            office_bridge._word_to_pdf(source, target)
            with open(target, "rb") as stream:
                self.assertTrue(stream.read(5).startswith(b"%PDF-"))

    def test_all_supported_extensions_route_to_their_converter(self):
        with tempfile.TemporaryDirectory() as folder:
            for extension in sorted(office_bridge.OFFICE_EXTENSIONS):
                with self.subTest(extension=extension):
                    source = os.path.join(folder, 'input' + extension)
                    output_dir = os.path.join(folder, 'out' + extension.replace('.', '_'))
                    os.makedirs(output_dir)
                    open(source, 'wb').close()
                    expected = os.path.join(output_dir, 'input.pdf')
                    if extension == ".pages":
                        def pages_to_docx(src, dst):
                            open(dst, "wb").write(b"PK\\x03\\x04")
                            return dst
                        with mock.patch.object(office_bridge, "pages_to_docx", side_effect=pages_to_docx), mock.patch.object(office_bridge, "_word_to_pdf", return_value=expected) as convert:
                            self.assertEqual(office_bridge.import_to_pdf(source, output_dir), expected)
                            convert.assert_called_once()
                    else:
                        with mock.patch.object(office_bridge, "_word_to_pdf", return_value=expected) as convert:
                            self.assertEqual(office_bridge.import_to_pdf(source, output_dir), expected)
                            convert.assert_called_once_with(source, expected)

    def test_word_import_routes_to_in_process_converter(self):
        with tempfile.TemporaryDirectory() as folder:
            for extension in (".doc", ".docx", ".docm", ".dotx", ".dotm", ".rtf"):
                with self.subTest(extension=extension):
                    source = os.path.join(folder, "input" + extension)
                    output_dir = os.path.join(folder, "out" + extension.replace(".", "_"))
                    open(source, "wb").close()
                    expected = os.path.join(output_dir, "input.pdf")
                    with mock.patch.object(office_bridge, "_word_to_pdf", return_value=expected) as convert:
                        self.assertEqual(office_bridge.import_to_pdf(source, output_dir), expected)
                        convert.assert_called_once_with(source, expected)

    def test_word_to_pdf_uses_bundled_python_engine(self):
        with tempfile.TemporaryDirectory() as folder:
            source = os.path.join(folder, "input.doc")
            target = os.path.join(folder, "output.pdf")
            open(source, "wb").close()
            class FakeDocument:
                def __init__(self, path):
                    self.source_path = path
                    self.light_document_model = object()
            class FakePdfWriter:
                def write(self, document, output):
                    self.asserted_document = document
                    with open(output, "wb") as stream:
                        stream.write(b"%PDF-1.7\\n")
            fake_aspose = types.ModuleType("aspose")
            fake_aspose.__path__ = []
            fake_words = types.ModuleType("aspose.words_foss")
            fake_words.__path__ = []
            fake_words.Document = FakeDocument
            fake_pdf_writer = types.ModuleType("aspose.words_foss.pdf_writer")
            fake_pdf_writer.LdmPdfWriter = FakePdfWriter
            with mock.patch.dict("sys.modules", {
                    "aspose": fake_aspose,
                    "aspose.words_foss": fake_words,
                    "aspose.words_foss.pdf_writer": fake_pdf_writer}):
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
