import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import unittest

from PyQt6.QtCore import Qt, QSettings
from PyQt6.QtGui import QColor
from PyQt6.QtWidgets import QApplication, QColorDialog, QFileDialog, QGroupBox, QLabel, QLineEdit, QPushButton, QTabWidget, QWidget

import pdf_studio
import pdfstudio_edit
from PIL import Image


class PersianLocalizationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        QApplication.setAttribute(Qt.ApplicationAttribute.AA_DontUseNativeDialogs, True)
        cls.app = QApplication.instance() or QApplication([])
        QSettings("PDFStudio", "PDFStudio").setValue("ui/language", "en")
        pdf_studio.apply_theme(cls.app)
        cls.main = pdf_studio.Main()
        cls.main._set_language("en")
        cls.app.processEvents()

    @classmethod
    def tearDownClass(cls):
        cls.main.close()
        cls.app.processEvents()

    def test_arabic_presentation_forms_are_detected_and_normalized(self):
        self.assertTrue(pdf_studio._pdfstudio_has_arabic("ﺍﯾﻦ ﺑﯿﻤﻪ"))
        self.assertTrue(pdf_studio._pdfstudio_has_arabic("فارسی"))
        self.assertFalse(pdf_studio._pdfstudio_has_arabic("English 123"))
        self.assertEqual(pdf_studio._pdfstudio_normalize_arabic("ﺍﯾﻦ ﺑﯿﻤﻪ"), "این بیمه")

    def test_unembedded_arabic_font_is_repaired_for_display(self):
        fitz = pdf_studio._ensure_fitz()
        doc = fitz.open()
        page = doc.new_page()
        font_xref = doc.get_new_xref()
        cmap_xref = doc.get_new_xref()
        stream_xref = doc.get_new_xref()
        doc.update_object(
            font_xref,
            f"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica "
            f"/Encoding /WinAnsiEncoding /ToUnicode {cmap_xref} 0 R >>",
        )
        cmap = (
            b"/CIDInit /ProcSet findresource begin\\n12 dict begin\\nbegincmap\\n"
            b"/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\\n"
            b"/CMapName /Adobe-Identity-UCS def\\n/CMapType 2 def\\n"
            b"1 begincodespacerange\\n<00> <FF>\\nendcodespacerange\\n"
            b"1 beginbfchar\\n<41> <FE8D>\\nendbfchar\\n"
            b"endcmap\\nCMapName currentdict /CMap defineresource pop\\nend\\nend"
        )
        doc.update_object(cmap_xref, f"<< /Length {len(cmap)} >>")
        doc.update_stream(cmap_xref, cmap)
        content = b"BT /F1 20 Tf 40 700 Td (A) Tj ET"
        doc.update_object(stream_xref, f"<< /Length {len(content)} >>")
        doc.update_stream(stream_xref, content)
        doc.xref_set_key(page.xref, "Resources", f"<< /Font << /F1 {font_xref} 0 R >> >>")
        doc.xref_set_key(page.xref, "Contents", f"{stream_xref} 0 R")

        self.assertIn("ﺍ", page.get_text())
        self.assertEqual(len(pdf_studio._pdfstudio_unembedded_arabic_spans(page)), 1)
        before = doc.tobytes()
        repaired, owner = pdf_studio._pdfstudio_prepare_render_page(page)
        self.assertIsNotNone(owner)
        self.assertIn("ا", repaired.get_text())
        pix = repaired.get_pixmap(matrix=fitz.Matrix(1, 1), alpha=False)
        self.assertGreater(pix.width, 0)
        owner.close()
        self.assertEqual(doc.tobytes(), before)
        doc.close()

    def test_render_fallback_does_not_mutate_source_pdf(self):
        fitz = pdf_studio._ensure_fitz()
        doc = fitz.open()
        page = doc.new_page()
        page.insert_text((40, 40), "Source document must remain unchanged")
        before = doc.tobytes()
        pix = pdf_studio._pdfstudio_get_pixmap(page, matrix=fitz.Matrix(1, 1), alpha=False)
        self.assertGreater(pix.width, 0)
        self.assertEqual(doc.tobytes(), before)
        doc.close()

    def test_document_names_are_not_translated(self):
        tabs = QTabWidget()
        tabs.addTab(QWidget(), "File")
        pdf_studio._pdfstudio_apply_locale(tabs, "fa")
        self.assertEqual(tabs.tabText(0), "File")
        self.assertEqual(tabs.layoutDirection(), Qt.LayoutDirection.RightToLeft)

    def test_language_menu_and_rtl_toggle(self):
        self.main._set_language("fa")
        self.app.processEvents()
        self.assertEqual(self.main.layoutDirection(), Qt.LayoutDirection.RightToLeft)
        self.assertEqual(self.main._language_fa.text(), "فارسی")
        self.assertEqual(self.main._language_en.text(), "انگلیسی")
        self.assertEqual(self.main._settings.value("ui/language"), "fa")
        self.main._set_language("en")
        self.app.processEvents()
        self.assertEqual(self.main.layoutDirection(), Qt.LayoutDirection.LeftToRight)
        self.assertEqual(self.main._language_fa.text(), "Persian")
        self.assertEqual(self.main._language_en.text(), "English")

    def test_border_dialog_and_editable_values(self):
        self.main._set_language("fa")
        dialog = pdf_studio.BorderDialog(self.main, 8, 2)
        edit = QLineEdit(dialog)
        edit.setText(r"C:\Users\Test User\report.pdf")
        layout = dialog.layout()
        layout.addWidget(edit)

        dialog.show()
        self.app.processEvents()
        self.assertEqual(dialog.layoutDirection(), Qt.LayoutDirection.RightToLeft)
        self.assertEqual(dialog.windowTitle(), "کادر صفحه")
        self.assertEqual(dialog.findChild(QGroupBox).title(), "اعمال روی")
        self.assertEqual(dialog.r_cur.text(), "این صفحه (صفحه ۳)")
        self.assertEqual(dialog.r_all.text(), "همه صفحه‌ها (۸)")
        self.assertEqual(dialog.r_rng.text(), "صفحه‌ها:")
        self.assertEqual(dialog.rng.placeholderText(), "برای نمونه ۱-۳، ۵، ۸-")
        self.assertEqual(dialog.b_col.text(), "رنگ…")
        self.assertEqual(dialog.st.itemText(0), "پیوسته")
        self.assertEqual(edit.text(), r"C:\Users\Test User\report.pdf")

        self.main._set_language("en")
        self.app.processEvents()
        self.assertEqual(dialog.windowTitle(), "Page border")
        self.assertEqual(dialog.r_cur.text(), "This page (page 3)")
        self.assertEqual(dialog.r_all.text(), "All pages (8)")
        self.assertEqual(dialog.rng.placeholderText(), "for example 1-3, 5, 8-")
        self.assertEqual(edit.text(), r"C:\Users\Test User\report.pdf")
        dialog.close()

    def test_print_dialog_controls(self):
        self.main._set_language("fa")
        fitz = pdf_studio._ensure_fitz()
        doc = fitz.open()
        doc.new_page()
        dialog = pdf_studio.PrintDialog(self.main, doc, 0)
        dialog.show()
        self.app.processEvents()
        self.assertEqual(dialog.windowTitle(), "چاپ")
        self.assertEqual(dialog.btn_printer_props.text(), "⚙ تنظیمات…")
        self.assertEqual(dialog.ck_save_toner.text(), "صرفه‌جویی در تونر")
        self.assertEqual(dialog.ck_compress.text(), "فشرده‌سازی")
        self.assertEqual(dialog.rb_all.text(), "همه صفحه‌ها (۱ – ۱)")
        self.assertEqual(dialog.rb_cur.text(), "صفحه جاری (۱)")
        self.assertEqual(dialog.cb_scale._buttons[0].text(), "متناسب با صفحه")
        self.assertEqual(dialog.cb_scale._buttons[1].text(), "اندازه واقعی")
        self.assertEqual(dialog.ed_range.placeholderText(), "مثلاً ۱-۳، ۵، ۸-")
        self.assertIn("برگ ۱ از ۱", dialog.lbl_info.text())
        self.assertNotIn("Sheet", dialog.lbl_info.text())
        self.main._set_language("en")
        self.app.processEvents()
        self.assertEqual(dialog.windowTitle(), "Print")
        self.assertEqual(dialog.btn_printer_props.text(), "⚙ Settings…")
        self.assertEqual(dialog.rb_all.text(), "All pages (1 – 1)")
        dialog.close()
        doc.close()

    def test_paragraph_and_picture_editors(self):
        self.main._set_language("fa")
        fitz = pdf_studio._ensure_fitz()
        obj = {
            "lines": [{"spans": [{"size": 12, "color": 0, "flags": 0, "text": "Editable sample"}]}],
            "rect": fitz.Rect(0, 0, 120, 80),
        }
        paragraph = pdfstudio_edit.ParagraphDialog(self.main, obj, 240)
        paragraph.show()
        self.app.processEvents()
        self.assertEqual(paragraph.windowTitle(), "قالب‌بندی پاراگراف")
        labels = [widget.text() for widget in paragraph.findChildren(QLabel)]
        buttons = [widget.text() for widget in paragraph.findChildren(QPushButton)]
        self.assertIn("عرض کادر متن", labels)
        self.assertIn("تراز پاراگراف", labels)
        self.assertIn("ضخیم", buttons)
        self.assertIn("مورب", buttons)
        self.assertIn("زیرخط‌دار", buttons)
        self.assertEqual(paragraph.editor.toPlainText(), "Editable sample")

        picture = pdfstudio_edit.PictureDialog(self.main, Image.new("RGBA", (24, 24), (20, 40, 60, 255)))
        picture.show()
        self.app.processEvents()
        self.assertEqual(picture.windowTitle(), "ویرایش تصویر")
        picture_labels = [widget.text() for widget in picture.findChildren(QLabel)]
        self.assertIn("روشنایی", picture_labels)
        self.assertIn("کنتراست", picture_labels)
        self.assertIn("برش از چپ", picture_labels)
        self.assertEqual(picture.rotation.itemText(1), "90°")
        self.assertEqual(picture.flip.text(), "برگرداندن افقی")

        paragraph.close()
        picture.close()
        self.main._set_language("en")

    def test_color_dialog_localization(self):
        self.main._set_language("fa")
        dialog = QColorDialog(QColor(10, 20, 30), self.main)
        dialog.setOption(QColorDialog.ColorDialogOption.DontUseNativeDialog, True)
        dialog.setWindowTitle("Select color")
        dialog.show()
        self.app.processEvents()
        self.assertEqual(dialog.windowTitle(), "انتخاب رنگ")
        labels = [widget.text().replace("&", "") for widget in dialog.findChildren(QLabel)]
        buttons = [widget.text().replace("&", "") for widget in dialog.findChildren(QPushButton)]
        self.assertIn("قرمز:", labels)
        self.assertIn("سبز:", labels)
        self.assertIn("آبی:", labels)
        self.assertIn("لغو", buttons)
        self.assertNotIn("Red:", labels)
        self.assertNotIn("Cancel", buttons)
        dialog.close()
        self.main._set_language("en")

    def test_file_dialog_localization(self):
        self.main._set_language("fa")
        dialog = QFileDialog(self.main)
        dialog.setWindowTitle("Open PDF")
        dialog.setFileMode(QFileDialog.FileMode.ExistingFile)
        dialog.show()
        self.app.processEvents()
        self.assertEqual(dialog.windowTitle(), "باز کردن PDF")
        labels = [widget.text() for widget in dialog.findChildren(QLabel)]
        buttons = [widget.text() for widget in dialog.findChildren(QPushButton)]
        self.assertIn("نام فایل:", labels)
        self.assertIn("لغو", buttons)
        self.assertNotIn("File name:", labels)
        self.assertNotIn("Cancel", buttons)
        dialog.close()
        self.main._set_language("en")

    def test_dynamic_page_counter_translation(self):
        self.main._set_language("fa")
        self.assertEqual(pdf_studio._pdfstudio_translate("/ 28"), "/ ۲۸")
        self.assertEqual(pdf_studio._pdfstudio_translate("Page 2 / 28"), "صفحه ۲ از ۲۸")
        self.assertEqual(pdf_studio._pdfstudio_translate("3 selected page(s)"), "۳ صفحه انتخاب‌شده")
        self.assertEqual(pdf_studio._pdfstudio_translate("Sent 4 page(s) to Office Printer"), "۴ صفحه ارسال شد: Office Printer")
        self.assertEqual(pdf_studio._pdfstudio_translate("↗ Drag page 2 to Desktop as PDF"), "↗ کشیدن صفحه ۲ به دسکتاپ به‌صورت PDF")
        self.assertEqual(
            pdf_studio._pdfstudio_translate(
                'Percentage relative to "Fit" — changing it updates the preview immediately and selects Custom Scale.'
            ),
            "درصد نسبت به «متناسب با صفحه»؛ با تغییر آن پیش‌نمایش فوراً به‌روز و مقیاس دلخواه انتخاب می‌شود."
        )
        self.assertEqual(
            pdf_studio._pdfstudio_translate(
                "Sends much less data to the printer so the job starts printing sooner,\n"
                "with no change in print quality: only the part of each page that has\n"
                "content is sent, blank areas are skipped and gray pages go as 8-bit gray."
            ),
            "ارسال داده بسیار کمتر به چاپگر برای شروع سریع‌تر چاپ؛ کیفیت چاپ تغییر نمی‌کند و فقط بخش‌های دارای محتوا ارسال می‌شوند، نواحی خالی حذف و صفحه‌های خاکستری با عمق ۸ بیت فرستاده می‌شوند."
        )
        self.assertEqual(pdf_studio._pdfstudio_translate("Delete page 3  (Ctrl+Z to undo)"), "حذف صفحه ۳ (برای واگرد Ctrl+Z)")
        self.assertEqual(pdf_studio._pdfstudio_translate("Save changes to report.pdf?"), "تغییرات «report.pdf» ذخیره شوند؟")
        self.assertEqual(pdf_studio._pdfstudio_translate("Save changes to this file?"), "تغییرات این فایل ذخیره شوند؟")
        self.assertEqual(pdf_studio._pdfstudio_translate("Windows refused to apply one or more printer settings, including the selected Tray 2"), "ویندوز از اعمال یک یا چند تنظیم چاپگر، از جمله مورد انتخاب‌شده، خودداری کرد: Tray 2")
        self.assertEqual(pdf_studio._pdfstudio_translate("Drag page 3 to a folder or the Desktop to export it. Select several pages to export them together."), "صفحه ۳ را برای خروجی به پوشه یا دسکتاپ بکشید. برای خروجی گروهی چند صفحه را انتخاب کنید.")
        self.main._set_language("en")
        self.assertEqual(pdf_studio._pdfstudio_translate("/ 28"), "/ 28")


if __name__ == "__main__":
    unittest.main()
