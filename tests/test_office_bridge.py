import os
import tempfile
import unittest
import zipfile
import hashlib
from unittest import mock

import office_bridge


def _has_engine():
    try:
        return bool(office_bridge._find_soffice())
    except office_bridge.OfficeBridgeError:
        return False


HAS_ENGINE = _has_engine()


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

    @unittest.skipUnless(HAS_ENGINE, "LibreOffice engine not available")
    def test_real_ooxml_word_formats_convert_without_mutating_sources(self):
        with tempfile.TemporaryDirectory() as folder:
            for extension in (".docx", ".docm", ".dotx", ".dotm"):
                with self.subTest(extension=extension):
                    source = os.path.join(folder, "input" + extension)
                    target = os.path.join(folder, "output" + extension + ".pdf")
                    self._write_minimal_docx(source)
                    with open(source, "rb") as stream:
                        original_hash = hashlib.sha256(stream.read()).digest()
                    office_bridge._engine_to_pdf(source, target)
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

    @unittest.skipUnless(HAS_ENGINE, "LibreOffice engine not available")
    def test_rtf_keeps_persian_text_even_when_mislabelled(self):
        import fitz
        body = "".join(f"\\u{ord(c)}?" for c in "سلام")
        with tempfile.TemporaryDirectory() as folder:
            for name in ("input.rtf", "input.doc"):
                source = os.path.join(folder, name)
                with open(source, "w", encoding="ascii") as stream:
                    stream.write("{\\rtf1\\ansi\\uc1 hello " + body + "\\par}")
                with fitz.open(office_bridge.import_to_pdf(source, os.path.join(folder, "out"))) as pdf:
                    self.assertIn("hello", pdf[0].get_text())

    def test_pages_preview_is_used_as_is(self):
        with tempfile.TemporaryDirectory() as folder:
            source = os.path.join(folder, "old.pages")
            with zipfile.ZipFile(source, "w") as package:
                package.writestr("QuickLook/Preview.pdf", b"%PDF-1.4 preview")
            with mock.patch.object(office_bridge, "_engine_to_pdf") as engine:
                result = office_bridge.import_to_pdf(source, os.path.join(folder, "out"))
            engine.assert_not_called()
            with open(result, "rb") as stream:
                self.assertEqual(stream.read(), b"%PDF-1.4 preview")

    def test_every_extension_reaches_the_engine(self):
        with tempfile.TemporaryDirectory() as folder:
            for extension in sorted(office_bridge.OFFICE_EXTENSIONS):
                with self.subTest(extension=extension):
                    source = os.path.join(folder, "input" + extension)
                    open(source, "wb").close()
                    with mock.patch.object(office_bridge, "_engine_to_pdf", return_value="ok") as engine:
                        self.assertEqual(office_bridge.import_to_pdf(source, os.path.join(folder, "out")), "ok")
                        engine.assert_called_once()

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
