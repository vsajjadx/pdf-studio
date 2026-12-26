"""Office document interoperability helpers for PDF Studio.

LibreOffice is an optional system dependency for importing/exporting editable Office
formats. PDF-to-DOCX uses pdf2docx. Apple Pages is a proprietary format: on Windows
we can import the PDF preview embedded in many .pages packages, but cannot author a
genuine .pages document without Apple's Pages application.
"""
from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

WORD_EXTENSIONS = {".doc", ".docx", ".docm", ".rtf", ".odt", ".ott"}
PAGES_EXTENSIONS = {".pages"}
OFFICE_EXTENSIONS = WORD_EXTENSIONS | PAGES_EXTENSIONS


class OfficeBridgeError(RuntimeError):
    pass


def find_libreoffice() -> str | None:
    candidates = [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        os.path.join(os.environ.get("PROGRAMFILES", "C:" + os.sep + "Program Files"), "LibreOffice", "program", "soffice.exe"),
        os.path.join(os.environ.get("PROGRAMFILES(X86)", "C:" + os.sep + "Program Files (x86)"), "LibreOffice", "program", "soffice.exe"),
    ]
    return next((p for p in candidates if p and os.path.isfile(p)), None)


def _run(args: list[str], timeout: int = 180) -> None:
    try:
        result = subprocess.run(args, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                text=True, timeout=timeout, check=False)
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise OfficeBridgeError(f"Could not run document converter: {exc}") from exc
    if result.returncode:
        detail = (result.stderr or result.stdout or "Unknown conversion error").strip()
        raise OfficeBridgeError(detail[-2500:])


def pages_preview(path: str, output_pdf: str) -> str:
    """Extract the best PDF preview carried by an Apple Pages ZIP package."""
    candidates = ("preview.pdf", "QuickLook/Preview.pdf", "QuickLook/preview.pdf",
                  "Data/preview.pdf", "Preview.pdf")
    try:
        with zipfile.ZipFile(path) as archive:
            names = archive.namelist()
            match = next((name for name in candidates if name in names), None)
            if match is None:
                # Some Pages versions use a UUID-prefixed QuickLook path.
                match = next((n for n in names if n.lower().endswith("/preview.pdf")
                              or n.lower() == "preview.pdf"), None)
            if match is None:
                raise OfficeBridgeError(
                    "This .pages file does not contain an embedded PDF preview. "
                    "Export it as PDF or Word from Apple Pages, then open that file."
                )
            data = archive.read(match)
    except zipfile.BadZipFile as exc:
        raise OfficeBridgeError("The .pages file is not a valid Apple Pages package.") from exc
    if not data.startswith(b"%PDF-"):
        raise OfficeBridgeError("The embedded Pages preview is not a valid PDF.")
    Path(output_pdf).write_bytes(data)
    return output_pdf


def import_to_pdf(source: str, output_dir: str) -> str:
    """Convert Word/ODT documents to PDF, or extract a Pages PDF preview."""
    source = os.path.abspath(source)
    ext = Path(source).suffix.lower()
    os.makedirs(output_dir, exist_ok=True)
    target = os.path.join(output_dir, Path(source).stem + ".pdf")
    if ext in PAGES_EXTENSIONS:
        return pages_preview(source, target)
    if ext not in WORD_EXTENSIONS:
        raise OfficeBridgeError(f"Unsupported office extension: {ext}")
    soffice = find_libreoffice()
    if not soffice:
        raise OfficeBridgeError(
            "LibreOffice was not found. Install LibreOffice to open DOC/DOCX/RTF/ODT files; "
            "PDF Studio does not bundle the Office suite."
        )
    profile = Path(output_dir, "lo-profile").resolve().as_uri()
    _run([soffice, "-env:UserInstallation=" + profile, "--headless", "--convert-to", "pdf",
          "--outdir", output_dir, source])
    if not os.path.isfile(target):
        raise OfficeBridgeError("LibreOffice finished without producing a PDF.")
    return target


def export_pdf_to_docx(pdf_path: str, output_path: str) -> str:
    """Reconstruct an editable DOCX using pdf2docx (layout may differ from the source)."""
    try:
        from pdf2docx import Converter
    except ImportError as exc:
        raise OfficeBridgeError("PDF-to-Word export requires the pdf2docx package.") from exc
    converter = Converter(pdf_path)
    try:
        converter.convert(output_path)
    finally:
        converter.close()
    if not os.path.isfile(output_path) or os.path.getsize(output_path) == 0:
        raise OfficeBridgeError("PDF-to-Word conversion did not produce a DOCX file.")
    return output_path


def open_in_word_processor(path: str) -> None:
    """Open the original editable source in LibreOffice Writer or the OS association."""
    soffice = find_libreoffice()
    if soffice and Path(path).suffix.lower() in WORD_EXTENSIONS:
        try:
            subprocess.Popen([soffice, "--writer", os.path.abspath(path)],
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            return
        except OSError as exc:
            raise OfficeBridgeError(str(exc)) from exc
    if Path(path).suffix.lower() == ".pages" and os.name == "nt":
        raise OfficeBridgeError(
            "Apple Pages has no native Windows application. Open this file in Pages on macOS "
            "or at iCloud.com, then export it as PDF or Word."
        )
    try:
        os.startfile(path)  # type: ignore[attr-defined]
    except (AttributeError, OSError) as exc:
        raise OfficeBridgeError(f"No application is associated with this file: {exc}") from exc
