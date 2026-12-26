"""Self-contained Office/iWork conversion bridge used by PDF Studio.

All converters are bundled into the Windows application at build time. Users do not
need Microsoft Office, LibreOffice, Apple Pages, Python, or any separate runtime.
"""
from __future__ import annotations

import os
import subprocess
import sys
import tempfile
import shutil
from pathlib import Path

WORD_EXTENSIONS = {".doc", ".docx", ".docm", ".dotx", ".dotm", ".rtf"}
PAGES_EXTENSIONS = {".pages"}
OFFICE_EXTENSIONS = WORD_EXTENSIONS | PAGES_EXTENSIONS


class OfficeBridgeError(RuntimeError):
    pass


def _resource_path(name: str) -> str:
    root = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(sys.executable)))
    candidate = os.path.join(root, name)
    if os.path.isfile(candidate):
        return candidate
    # Development mode: executable beside the source tree or on PATH.
    candidate = os.path.join(os.path.dirname(os.path.abspath(__file__)), name)
    if os.path.isfile(candidate):
        return candidate
    return candidate


def _pages_bridge() -> str:
    exe = _resource_path("pages-bridge.exe" if os.name == "nt" else "pages-bridge")
    if os.path.isfile(exe):
        return exe
    raise OfficeBridgeError("The bundled Apple Pages conversion engine is missing from this PDF Studio build.")


def _run(args: list[str], timeout: int = 180) -> None:
    try:
        result = subprocess.run(args, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                text=True, timeout=timeout, check=False,
                                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise OfficeBridgeError(f"Document conversion failed: {exc}") from exc
    if result.returncode:
        detail = (result.stderr or result.stdout or "Unknown conversion error").strip()
        raise OfficeBridgeError(detail[-3000:])


def _rtf_to_pdf(source: str, output_pdf: str) -> str:
    """Convert RTF text to PDF in-process using bundled Python libraries."""
    try:
        from striprtf.striprtf import rtf_to_text
        import fitz

        raw = Path(source).read_text(encoding="latin-1")
        plain = rtf_to_text(raw, errors="replace")
        if not plain.strip():
            raise ValueError("The RTF document contains no readable text.")
        pdf = fitz.open()
        try:
            page = pdf.new_page()
            margin, font_size, line_height = 54, 10, 15
            y = margin
            max_width = page.rect.width - 2 * margin
            for paragraph in plain.replace("\\r", "").split("\\n"):
                words = paragraph.split()
                if not words:
                    y += line_height
                    continue
                lines = []
                current = ""
                for word in words:
                    candidate = (current + " " + word).strip()
                    if current and fitz.get_text_length(candidate, fontname="helv", fontsize=font_size) > max_width:
                        lines.append(current)
                        current = word
                    else:
                        current = candidate
                if current:
                    lines.append(current)
                for line in lines:
                    if y + line_height > page.rect.height - margin:
                        page = pdf.new_page()
                        y = margin
                    page.insert_text((margin, y), line, fontsize=font_size, fontname="helv")
                    y += line_height
                y += 5
            pdf.save(output_pdf, garbage=4, deflate=True)
        finally:
            pdf.close()
    except Exception as exc:
        raise OfficeBridgeError(f"Could not convert RTF to PDF: {exc}") from exc
    if not os.path.isfile(output_pdf) or os.path.getsize(output_pdf) < 8:
        raise OfficeBridgeError("The bundled RTF converter did not produce a valid PDF.")
    with open(output_pdf, "rb") as stream:
        if not stream.read(5).startswith(b"%PDF-"):
            raise OfficeBridgeError("The RTF converter output is not a valid PDF.")
    return output_pdf


def _word_to_pdf(source: str, output_pdf: str) -> str:
    if Path(source).suffix.lower() == ".rtf":
        return _rtf_to_pdf(source, output_pdf)
    try:
        import aspose.words_foss as aw
        input_path = source
        if Path(source).suffix.lower() in {".docm", ".dotx", ".dotm"}:
            fd, input_path = tempfile.mkstemp(suffix=".docx", prefix="pdfstudio_word_")
            os.close(fd)
            shutil.copyfile(source, input_path)
        try:
            document = aw.Document(input_path)
            # Aspose.Words FOSS exposes PDF rendering through LdmPdfWriter;
            # Document.save(SaveFormat.PDF) belongs to a different API and fails.
            from aspose.words_foss.pdf_writer import LdmPdfWriter
            LdmPdfWriter().write(document.light_document_model, output_pdf)
        finally:
            if input_path != source:
                try:
                    os.remove(input_path)
                except OSError:
                    pass
    except Exception as exc:
        raise OfficeBridgeError(f"Could not convert {Path(source).suffix.upper()} to PDF: {exc}") from exc
    if not os.path.isfile(output_pdf) or os.path.getsize(output_pdf) < 8:
        raise OfficeBridgeError("The bundled Word converter did not produce a valid PDF.")
    with open(output_pdf, "rb") as stream:
        if not stream.read(5).startswith(b"%PDF-"):
            raise OfficeBridgeError("The Word converter output is not a valid PDF.")
    return output_pdf


def pages_to_docx(source: str, output_docx: str) -> str:
    os.makedirs(os.path.dirname(os.path.abspath(output_docx)), exist_ok=True)
    _run([_pages_bridge(), "to-docx", os.path.abspath(source), "--output", os.path.abspath(output_docx)])
    if not os.path.isfile(output_docx) or os.path.getsize(output_docx) == 0:
        raise OfficeBridgeError("The bundled Pages converter did not produce a DOCX file.")
    return output_docx


def docx_to_pages(source_docx: str, original_pages: str, output_pages: str) -> str:
    _run([_pages_bridge(), "to-pages", os.path.abspath(source_docx),
          "--pages", os.path.abspath(original_pages), "--output", os.path.abspath(output_pages)])
    if not os.path.isfile(output_pages) or os.path.getsize(output_pages) == 0:
        raise OfficeBridgeError("The bundled Pages writer did not produce a Pages document.")
    return output_pages



def export_pdf_to_docx(pdf_path: str, output_path: str) -> str:
    """Reconstruct an editable DOCX using pdf2docx; layout may need cleanup."""
    try:
        from pdf2docx import Converter
    except ImportError as exc:
        raise OfficeBridgeError("The bundled PDF-to-Word converter is missing.") from exc
    converter = Converter(pdf_path)
    try:
        converter.convert(output_path)
    finally:
        converter.close()
    if not os.path.isfile(output_path) or os.path.getsize(output_path) == 0:
        raise OfficeBridgeError("PDF-to-Word conversion did not produce a DOCX file.")
    return output_path


def export_current_to_pages(pdf_path: str, original_pages: str, output_pages: str, work_dir: str) -> str:
    """Convert the edited PDF back to Pages, preserving the original package as the base."""
    intermediate = os.path.join(work_dir, Path(output_pages).stem + ".docx")
    export_pdf_to_docx(pdf_path, intermediate)
    return docx_to_pages(intermediate, original_pages, output_pages)


def import_to_pdf(source: str, output_dir: str) -> str:
    """Convert Word documents in-process; Pages uses its bundled parser."""
    source = os.path.abspath(source)
    ext = Path(source).suffix.lower()
    if ext not in OFFICE_EXTENSIONS:
        raise OfficeBridgeError(f"Unsupported office extension: {ext}")
    os.makedirs(output_dir, exist_ok=True)
    target = os.path.join(output_dir, Path(source).stem + ".pdf")
    if ext == ".pages":
        with tempfile.TemporaryDirectory(prefix="pdfstudio_pages_") as work:
            intermediate = os.path.join(work, Path(source).stem + ".docx")
            pages_to_docx(source, intermediate)
            return _word_to_pdf(intermediate, target)
    return _word_to_pdf(source, target)
