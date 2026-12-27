import glob
import os
import subprocess
import sys
import tempfile
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

SCRIPT = r'''
import io, os, sys, tempfile, threading, time
sys.path.insert(0, sys.argv[1]); os.environ["USERNAME"] = os.environ["USER"] = "combine-test"
folder = sys.argv[2]
for name in ("TMP", "TEMP", "TMPDIR"):
    os.environ[name] = folder
tempfile.tempdir = folder
sys.argv = ["x", "--export-icon"]
import pdf_studio as p
from PIL import Image
from PyQt6.QtWidgets import QApplication
app = QApplication.instance() or QApplication([])

# slow, staggered Explorer processes: all 20 files must survive
paths = []
for i in range(20):
    path = os.path.join(folder, f"photo{i}.jpg")
    image = Image.new("RGB", (60, 40), "white"); image.paste((255, 0, 0), (0, 0, 20, 20))
    exif = image.getexif(); exif[274] = 6
    image.save(path, exif=exif); paths.append(path)
result = []
leader = threading.Thread(target=lambda: result.append(p.merge_main([paths[0]])))
leader.start()
for path in paths[1:]:
    time.sleep(0.6)
    assert p.merge_main([path]) is None
leader.join()
assert len(result[0]) == 21, len(result[0])

rtf = os.path.join(folder, "note.rtf")
open(rtf, "w").write(r"{\rtf1\ansi combined document\par}")
doc, skipped = p.combine_to_doc(paths + [rtf])
assert not skipped, skipped
assert len(doc) == 21, len(doc)

# EXIF orientation 6 = turn clockwise: the red top-left corner ends up top-right
pix = doc[0].get_pixmap(dpi=36)
dark = [(x, y) for x in range(pix.width) for y in range(pix.height)
        if pix.pixel(x, y)[0] > 200 and pix.pixel(x, y)[1] < 80]
assert dark and sum(x for x, _ in dark) / len(dark) > pix.width / 2
assert sum(y for _, y in dark) / len(dark) < pix.height / 2
print("COMBINE-OK")
'''


class CombineTests(unittest.TestCase):
    def test_slow_multi_select_keeps_every_file(self):
        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as folder:
            done = subprocess.run([sys.executable, "-c", SCRIPT, ROOT, folder], capture_output=True, text=True,
                                  timeout=180, env={**os.environ, "PYTHONUTF8": "1"})
            self.assertIn("COMBINE-OK", done.stdout, done.stderr[-3000:])
