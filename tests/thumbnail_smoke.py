"""CI: drive the built PDFStudioThumb.dll exactly like Explorer does. Usage: thumbnail_smoke.py APP_DIR"""
import ctypes
import os
import subprocess
import sys
import tempfile
import uuid
from ctypes import wintypes


def guid(text):
    return (ctypes.c_ubyte * 16)(*uuid.UUID(text).bytes_le)


def method(obj, index, *types):
    table = ctypes.cast(obj, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p)))[0]
    return ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, *types)(table[index])


def check(hr, step):
    if hr:
        raise SystemExit(f"{step} failed: 0x{hr & 0xffffffff:08X}")


app = os.path.abspath(sys.argv[1])
dll = ctypes.WinDLL(os.path.join(app, "PDFStudioThumb.dll"))
factory, thumb, provider, stream = (ctypes.c_void_p() for _ in range(4))
check(dll.DllGetClassObject(guid("6D0E5B7A-3C1F-4B8E-9A52-1F4C7E2B9D31"),
                            guid("00000001-0000-0000-C000-000000000046"), ctypes.byref(factory)), "class object")
with tempfile.TemporaryDirectory() as folder:
    source = os.path.join(folder, "sample.rtf")
    with open(source, "w") as handle:
        handle.write(r"{\rtf1\ansi Thumbnail smoke test\par}")
    check(method(factory, 3, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(
        factory, None, guid("b824b49d-22ac-4161-ac8a-9916e8fa3f7f"), ctypes.byref(thumb)), "create")
    check(ctypes.WinDLL("shlwapi").SHCreateStreamOnFileW(source, 0, ctypes.byref(stream)), "stream")
    check(method(thumb, 3, ctypes.c_void_p, wintypes.DWORD)(thumb, stream, 0), "initialize")
    check(method(thumb, 0, ctypes.c_void_p, ctypes.c_void_p)(
        thumb, guid("e357fccd-a995-4576-b01f-234630154e96"), ctypes.byref(provider)), "query provider")
    direct = os.path.join(folder, "direct.bin")               # diagnose the app separately from the DLL
    code = subprocess.run([os.path.join(app, "PDFStudio.exe"), "--thumbnail", source, direct, "256"],
                          timeout=120, env={**os.environ, "PDFSTUDIO_THUMB_LOG": direct + ".log"}).returncode
    if os.path.exists(direct + ".log"):
        print(open(direct + ".log", encoding="utf-8").read()[-1500:])
    print("app exit code", code, "output bytes", os.path.getsize(direct) if os.path.exists(direct) else 0, flush=True)
    bitmap, alpha = wintypes.HBITMAP(), ctypes.c_int()
    check(method(provider, 3, wintypes.UINT, ctypes.c_void_p, ctypes.c_void_p)(
        provider, 256, ctypes.byref(bitmap), ctypes.byref(alpha)), "GetThumbnail")
    method(provider, 2)(provider)
    method(thumb, 2)(thumb)
    method(stream, 2)(stream)
    print("thumbnail OK" if bitmap.value else "no bitmap")
