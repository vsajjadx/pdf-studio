"""Explorer thumbnails for Word and Pages files.

PDFStudioThumb.dll (loaded by Explorer) runs ``PDFStudio.exe --thumbnail IN OUT SIZE``.
"""
from __future__ import annotations

import os
import struct
import sys
import tempfile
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


def _sniffed_suffix(path):
    with open(path, "rb") as stream:
        head = stream.read(8)
    if head.startswith(b"{\\rt"):
        return ".rtf"
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        return ".doc"
    with zipfile.ZipFile(path) as package:
        return ".docx" if "word/document.xml" in package.namelist() else ".pages"


def make_thumbnail(source: str, output: str, size: int) -> None:
    import pymupdf

    size = max(32, min(int(size), 1024))
    picture = _embedded_picture(source)
    if picture:
        pixmap = pymupdf.Pixmap(picture)
    else:
        from PyQt6.QtGui import QGuiApplication
        from office_bridge import import_to_pdf

        app = QGuiApplication.instance() or QGuiApplication(sys.argv[:1])   # noqa: F841 (fonts)
        with tempfile.TemporaryDirectory(prefix="pdfstudio_thumb_", ignore_cleanup_errors=True) as work:
            staged = os.path.join(work, "document" + _sniffed_suffix(source))
            with open(source, "rb") as src, open(staged, "wb") as dst:
                dst.write(src.read())
            with pymupdf.open(import_to_pdf(staged, os.path.join(work, "out"))) as pdf:
                page = pdf[0]
                zoom = size / max(page.rect.width, page.rect.height)
                pixmap = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
    if pixmap.alpha:
        pixmap = pymupdf.Pixmap(pixmap, 0)
    if pixmap.colorspace is None or pixmap.colorspace.n != 3:
        pixmap = pymupdf.Pixmap(pymupdf.csRGB, pixmap)
    if max(pixmap.width, pixmap.height) > size:
        scale = size / max(pixmap.width, pixmap.height)
        pixmap = pymupdf.Pixmap(pixmap, max(1, int(pixmap.width * scale)), max(1, int(pixmap.height * scale)))

    rgb, count = pixmap.samples, pixmap.width * pixmap.height
    bgra = bytearray(b"\xff") * (count * 4)
    bgra[0::4], bgra[1::4], bgra[2::4] = rgb[2::3], rgb[1::3], rgb[0::3]
    with open(output, "wb") as stream:
        stream.write(b"PSTH" + struct.pack("<ii", pixmap.width, pixmap.height) + bgra)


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
