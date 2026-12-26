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


def _word_to_pdf(source: str, output_pdf: str) -> str:
    try:
        import aspose.words_foss as aw
        input_path = source
        if Path(source).suffix.lower() in {".docm", ".dotx", ".dotm"}:
            # These are OOXML ZIP packages with a different extension. The FOSS
            # reader dispatches by extension, so use a temporary .docx copy.
            fd, input_path = tempfile.mkstemp(suffix=".docx", prefix="pdfstudio_word_")
            os.close(fd)
            shutil.copyfile(source, input_path)
        elif Path(source).suffix.lower() == ".rtf":
            # Aspose FOSS's RTF reader handles OLE2-wrapped RTF, not ordinary
            # plain-text RTF files. Extract plain RTF text with the bundled
            # pure-Python parser, then feed it through the normal TXT reader.
            with open(source, "rb") as stream:
                header = stream.read(8)
            if header.startswith(b"{\\rtf"):
                from striprtf.striprtf import rtf_to_text
                raw_rtf = Path(source).read_text(encoding="cp1252", errors="replace")
                plain_text = rtf_to_text(raw_rtf, encoding="cp1252", errors="replace")
                fd, input_path = tempfile.mkstemp(suffix=".txt", prefix="pdfstudio_rtf_")
                with os.fdopen(fd, "w", encoding="utf-8", newline="") as stream:
                    stream.write(plain_text)
        try:
            from aspose.words_foss.pdf_writer import LdmPdfWriter
            document = aw.Document(input_path)
            # The high-level Document loader exposes the Light Document Model
            # required by the PDF writer.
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


def _libreoffice_executable() -> str:
    """Locate the private, bundled LibreOffice runtime (or a developer PATH copy)."""
    root = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    names = ("soffice.exe", "soffice") if os.name == "nt" else ("soffice", "soffice.exe")
    candidates = []
    for name in names:
        candidates.extend((
            os.path.join(root, "LibreOffice", "program", name),
            os.path.join(os.path.dirname(os.path.abspath(__file__)), "vendor", "LibreOffice", "program", name),
        ))
    for candidate in candidates:
        if os.path.isfile(candidate):
            return candidate
    from_path = shutil.which("soffice") or shutil.which("soffice.exe")
    if from_path:
        return from_path
    raise OfficeBridgeError(
        "The bundled Office document engine is missing. Reinstall the complete PDF Studio package."
    )


def _libreoffice_to_pdf(source: str, output_pdf: str) -> str:
    """Import legacy DOC, OOXML, RTF and Apple Pages with the same tested engine."""
    output_dir = os.path.dirname(os.path.abspath(output_pdf))
    os.makedirs(output_dir, exist_ok=True)
    profile_dir = tempfile.mkdtemp(prefix="pdfstudio_lo_profile_")
    try:
        profile_uri = Path(profile_dir).resolve().as_uri()
        args = [
            _libreoffice_executable(), "--headless", "--nologo", "--nodefault",
            "--nofirststartwizard", f"-env:UserInstallation={profile_uri}",
            "--convert-to", "pdf:writer_pdf_Export", "--outdir", output_dir,
            os.path.abspath(source),
        ]
        try:
            result = subprocess.run(
                args, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
                timeout=240, check=False,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except (OSError, subprocess.TimeoutExpired) as exc:
            raise OfficeBridgeError(f"Office engine could not convert {Path(source).name}: {exc}") from exc
        produced = os.path.join(output_dir, Path(source).stem + ".pdf")
        if result.returncode != 0 or not os.path.isfile(produced):
            detail = (result.stderr or result.stdout or "No PDF was produced").strip()
            raise OfficeBridgeError(f"Could not convert {Path(source).suffix.upper()} to PDF: {detail[-2500:]}")
        if os.path.normcase(os.path.abspath(produced)) != os.path.normcase(os.path.abspath(output_pdf)):
            shutil.move(produced, output_pdf)
        if os.path.getsize(output_pdf) < 8:
            raise OfficeBridgeError("The bundled Office engine produced an empty PDF.")
        with open(output_pdf, "rb") as stream:
            if not stream.read(5).startswith(b"%PDF-"):
                raise OfficeBridgeError("The Office engine output is not a valid PDF.")
        return output_pdf
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)


def import_to_pdf(source: str, output_dir: str) -> str:
    """Convert supported Word and Pages documents with the private bundled office engine."""
    source = os.path.abspath(source)
    ext = Path(source).suffix.lower()
    if ext not in OFFICE_EXTENSIONS:
        raise OfficeBridgeError(f"Unsupported office extension: {ext}")
    os.makedirs(output_dir, exist_ok=True)
    target = os.path.join(output_dir, Path(source).stem + ".pdf")
    return _libreoffice_to_pdf(source, target)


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
