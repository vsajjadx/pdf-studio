"""Explorer thumbnails for Word and Pages files.

PDFStudioThumb.dll (loaded by Explorer) runs ``PDFStudio.exe --thumbnail IN OUT SIZE``.
"""
from __future__ import annotations

import os
import struct
import sys
import zipfile

CLSID = "{6D0E5B7A-3C1F-4B8E-9A52-1F4C7E2B9D31}"
HANDLER = "{e357fccd-a995-4576-b01f-234630154e96}"      # IThumbnailProvider
EXTENSIONS = (".doc", ".docx", ".docm", ".dot", ".dotx", ".dotm", ".rtf", ".pages")


def _embedded_picture(path):
    """Word and Pages often store a ready-made preview inside the file."""
    if not zipfile.is_zipfile(path):
        return None
    with zipfile.ZipFile(path) as package:
        names = {n.lower(): n for n in package.namelist()}
        for wanted in ("preview.jpg", "quicklook/thumbnail.jpg", "docprops/thumbnail.jpeg", "docprops/thumbnail.png"):
            if wanted in names and package.getinfo(names[wanted]).file_size < 20 * 1024 * 1024:
                return package.read(names[wanted])
    return None


def _pages_pdf_preview(source):
    """Older Pages files hold only a PDF preview; MuPDF is loaded just for those."""
    if not zipfile.is_zipfile(source):
        return None
    with zipfile.ZipFile(source) as package:
        name = next((n for n in package.namelist() if n.lower().endswith("quicklook/preview.pdf")), None)
        if not name or package.getinfo(name).file_size > 100 * 1024 * 1024:
            return None
        data = package.read(name)
    import pymupdf

    with pymupdf.open(stream=data, filetype="pdf") as pdf:
        return pdf[0].get_pixmap(alpha=False).tobytes("png")


def make_thumbnail(source: str, output: str, size: int) -> None:
    from PyQt6.QtCore import Qt
    from PyQt6.QtGui import QGuiApplication, QImage

    size = max(32, min(int(size), 1024))
    picture = _embedded_picture(source) or _pages_pdf_preview(source)
    image = QImage.fromData(picture) if picture else QImage()
    if image.isNull():
        import office_reader

        app = QGuiApplication.instance() or QGuiApplication(sys.argv[:1])   # noqa: F841 (fonts)
        image = office_reader.render_first_page(*office_reader.document_to_html(source, limit=60), size)
    if max(image.width(), image.height()) > size:
        image = image.scaled(size, size, Qt.AspectRatioMode.KeepAspectRatio,
                             Qt.TransformationMode.SmoothTransformation)
    image = image.convertToFormat(QImage.Format.Format_RGB32)           # BGRA in memory
    bits = image.constBits()
    bits.setsize(image.sizeInBytes())
    with open(output, "wb") as stream:
        stream.write(b"PSTH" + struct.pack("<ii", image.width(), image.height()) + bytes(bits))


def main(args) -> int:
    try:
        make_thumbnail(args[0], args[1], int(args[2]))
        return 0
    except Exception:
        log = os.environ.get("PDFSTUDIO_THUMB_LOG")
        if log:
            import traceback
            with open(log, "a", encoding="utf-8") as stream:
                traceback.print_exc(file=stream)
        return 1                                   # Explorer then shows the normal icon


def register() -> None:
    """Per-user registration (no administrator rights); refreshed when the app folder moves."""
    if not (sys.platform == "win32" and getattr(sys, "frozen", False)):
        return
    dll = os.path.join(os.path.dirname(sys.executable), "PDFStudioThumb.dll")
    if not os.path.isfile(dll):
        return
    import ctypes
    import winreg

    base = r"Software\Classes"
    server = rf"{base}\CLSID\{CLSID}\InprocServer32"
    try:
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, server) as key:
                if winreg.QueryValueEx(key, "")[0] == dll:
                    return
        except OSError:
            pass
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"{base}\CLSID\{CLSID}") as key:
            winreg.SetValueEx(key, "DisableProcessIsolation", 0, winreg.REG_DWORD, 1)
        for ext in EXTENSIONS:
            for path in (rf"{base}\{ext}\ShellEx\{HANDLER}", rf"{base}\SystemFileAssociations\{ext}\ShellEx\{HANDLER}"):
                with winreg.CreateKey(winreg.HKEY_CURRENT_USER, path) as key:
                    winreg.SetValueEx(key, "", 0, winreg.REG_SZ, CLSID)
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, server) as key:   # last: marks completion
            winreg.SetValueEx(key, "", 0, winreg.REG_SZ, dll)
            winreg.SetValueEx(key, "ThreadingModel", 0, winreg.REG_SZ, "Apartment")
        ctypes.windll.shell32.SHChangeNotify(0x08000000, 0, None, None)   # associations changed
    except OSError:
        pass


def unregister() -> None:
    if sys.platform != "win32":
        return
    import winreg

    base = r"Software\Classes"
    paths = [rf"{base}\CLSID\{CLSID}\InprocServer32", rf"{base}\CLSID\{CLSID}"]
    paths += [rf"{base}\{e}\ShellEx\{HANDLER}" for e in EXTENSIONS]
    paths += [rf"{base}\SystemFileAssociations\{e}\ShellEx\{HANDLER}" for e in EXTENSIONS]
    for path in paths:
        try:
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, path)
        except OSError:
            pass
