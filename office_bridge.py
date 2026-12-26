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
import zipfile
from pathlib import Path

WORD_EXTENSIONS = {".doc", ".docx", ".docm", ".dotx", ".dotm", ".dot", ".rtf"}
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


def _find_soffice() -> str:
    """Locate the LibreOffice engine shipped inside the application folder."""
    override = os.environ.get("PDFSTUDIO_SOFFICE")
    if override and os.path.isfile(override):
        return override
    roots = [getattr(sys, "_MEIPASS", None), os.path.dirname(os.path.abspath(sys.executable)),
             os.path.dirname(os.path.abspath(__file__))]
    names = ("soffice.com", "soffice.exe") if os.name == "nt" else ("soffice",)
    for root in filter(None, roots):
        for name in names:
            candidate = os.path.join(root, "LibreOffice", "program", name)
            if os.path.isfile(candidate):
                return candidate
    if not getattr(sys, "frozen", False):          # running from source
        found = shutil.which("soffice")
        if found:
            return found
    raise OfficeBridgeError("The bundled document engine is missing from this PDF Studio build.")


def _run_engine(args: list[str], timeout: int = 300) -> str:
    env = {k: v for k, v in os.environ.items() if k not in ("PYTHONHOME", "PYTHONPATH")}
    frozen_windows = os.name == "nt" and getattr(sys, "frozen", False)
    if frozen_windows:                             # don't leak PyInstaller's DLL folder to the child
        import ctypes
        ctypes.windll.kernel32.SetDllDirectoryW(None)
    try:
        process = subprocess.Popen(args, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, env=env,
                                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                                   start_new_session=os.name != "nt")
    except OSError as exc:
        raise OfficeBridgeError(f"Could not start the document engine: {exc}") from exc
    finally:
        if frozen_windows:
            ctypes.windll.kernel32.SetDllDirectoryW(sys._MEIPASS)
    try:
        output, _ = process.communicate(timeout=timeout)
    except subprocess.TimeoutExpired as exc:
        if os.name == "nt":                        # soffice.bin is a child process
            subprocess.run(["taskkill", "/F", "/T", "/PID", str(process.pid)], capture_output=True,
                           creationflags=subprocess.CREATE_NO_WINDOW)
        else:
            os.killpg(process.pid, 9)
        process.communicate()
        raise OfficeBridgeError("Document conversion timed out.") from exc
    return (output or b"").decode("utf-8", "replace").strip()


def _sniff_extension(source: str) -> str:
    """Trust the file contents over its name (renamed or mislabelled documents)."""
    ext = Path(source).suffix.lower()
    with open(source, "rb") as stream:
        header = stream.read(8)
    if header.startswith(b"{\\rtf"):
        return ".rtf"
    if header.startswith(b"\xd0\xcf\x11\xe0"):       # binary Word 97-2003, or encrypted OOXML
        return ext if ext in (".doc", ".dot", ".docx", ".docm") else ".doc"
    if zipfile.is_zipfile(source):
        with zipfile.ZipFile(source) as package:
            if "word/document.xml" in package.namelist():
                return ext if ext in (".docx", ".docm", ".dotx", ".dotm") else ".docx"
        return ".pages" if ext == ".pages" else ext
    return ext


def _pages_preview(source: str, output_pdf: str) -> bool:
    """iWork '09 (and some later) files carry an exact PDF rendering made by Pages itself."""
    try:
        with zipfile.ZipFile(source) as package:
            for name in package.namelist():
                if name.lower().endswith("quicklook/preview.pdf"):
                    data = package.read(name)
                    if data.startswith(b"%PDF-"):
                        Path(output_pdf).write_bytes(data)
                        return True
    except (zipfile.BadZipFile, RuntimeError, OSError):
        pass
    return False


def _engine_to_pdf(source: str, output_pdf: str) -> str:
    engine = _find_soffice()
    with tempfile.TemporaryDirectory(prefix="pdfstudio_engine_", ignore_cleanup_errors=True) as work:
        # Neutral file name + private profile: safe with any path and with a running LibreOffice.
        staged = os.path.join(work, "input" + _sniff_extension(source))
        shutil.copyfile(source, staged)
        profile = Path(work, "profile").as_uri()
        log = _run_engine([engine, "-env:UserInstallation=" + profile, "--headless", "--norestore",
                           "--convert-to", "pdf:writer_pdf_Export", "--outdir", work, staged])
        result = os.path.join(work, "input.pdf")
        if not os.path.isfile(result) or os.path.getsize(result) < 8:
            raise OfficeBridgeError(
                f"Could not open {Path(source).name}. It may be damaged, password-protected, "
                f"or in an unsupported format. {log[-500:]}")
        shutil.move(result, output_pdf)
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
    """Render a Word or Pages document to PDF using only what ships with PDF Studio."""
    source = os.path.abspath(source)
    ext = Path(source).suffix.lower()
    if ext not in OFFICE_EXTENSIONS:
        raise OfficeBridgeError(f"Unsupported office extension: {ext}")
    os.makedirs(output_dir, exist_ok=True)
    target = os.path.join(output_dir, Path(source).stem + ".pdf")
    if ext == ".pages" and _pages_preview(source, target):
        return target
    try:
        return _engine_to_pdf(source, target)
    except OSError as exc:
        raise OfficeBridgeError(f"Could not read {Path(source).name}: {exc}") from exc
