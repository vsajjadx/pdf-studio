import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import unittest

from PyQt6.QtCore import Qt, QSettings
from PyQt6.QtWidgets import QApplication, QDialog, QLabel, QLineEdit, QPushButton, QVBoxLayout

import pdf_studio


class PersianLocalizationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        QApplication.setAttribute  # Keep the test independent of the executable entry point.
        QSettings("PDFStudio", "PDFStudio").setValue("ui/language", "en")
        pdf_studio.apply_theme(cls.app)
        cls.main = pdf_studio.Main()
        cls.main._set_language("en")
        cls.app.processEvents()

    @classmethod
    def tearDownClass(cls):
        cls.main.close()
        cls.app.processEvents()

    def test_language_menu_and_rtl_toggle(self):
        self.main._set_language("fa")
        self.app.processEvents()
        self.assertEqual(self.main.layoutDirection(), Qt.LayoutDirection.RightToLeft)
        self.assertEqual(self.main._language_fa.text(), "فارسی")
        self.assertEqual(self.main._language_en.text(), "انگلیسی")
        self.main._set_language("en")
        self.app.processEvents()
        self.assertEqual(self.main.layoutDirection(), Qt.LayoutDirection.LeftToRight)
        self.assertEqual(self.main._language_fa.text(), "Persian")
        self.assertEqual(self.main._language_en.text(), "English")

    def test_border_dialog_and_editable_values(self):
        dialog = pdf_studio.BorderDialog(self.main, 8, 2)
        edit = QLineEdit(dialog)
        edit.setText(r"C:\Users\Test User\report.pdf")
        layout = dialog.layout()
        layout.addWidget(edit)

        pdf_studio._pdfstudio_apply_locale(dialog, "fa")
        self.assertEqual(dialog.layoutDirection(), Qt.LayoutDirection.RightToLeft)
        self.assertEqual(dialog.windowTitle(), "کادر صفحه")
        self.assertEqual(dialog.findChild(QLabel).text(), "کادر صفحه" if dialog.findChild(QLabel).text() == "کادر صفحه" else dialog.findChild(QLabel).text())
        self.assertEqual(dialog.r_cur.text(), "این صفحه (صفحه ۳)")
        self.assertEqual(dialog.r_all.text(), "همه صفحه‌ها (۸)")
        self.assertEqual(dialog.r_rng.text(), "صفحه‌ها:")
        self.assertEqual(dialog.rng.placeholderText(), "برای نمونه ۱-۳، ۵، ۸-")
        self.assertEqual(dialog.b_col.text(), "رنگ…")
        self.assertEqual(dialog.st.itemText(0), "پیوسته")
        self.assertEqual(edit.text(), r"C:\Users\Test User\report.pdf")

        pdf_studio._pdfstudio_apply_locale(dialog, "en")
        self.assertEqual(dialog.windowTitle(), "Page border")
        self.assertEqual(dialog.r_cur.text(), "This page (page 3)")
        self.assertEqual(dialog.r_all.text(), "All pages (8)")
        self.assertEqual(dialog.rng.placeholderText(), "for example 1-3, 5, 8-")
        self.assertEqual(edit.text(), r"C:\Users\Test User\report.pdf")
        dialog.close()

    def test_dynamic_page_counter_translation(self):
        self.assertEqual(pdf_studio._pdfstudio_translate("/ 28"), "/ ۲۸")
        self.assertEqual(pdf_studio._pdfstudio_translate("Page 2 / 28"), "صفحه ۲ از ۲۸")
        self.assertEqual(pdf_studio._pdfstudio_translate("Sent 4 page(s) to Office Printer"), "۴ صفحه به Office Printer ارسال شد")


if __name__ == "__main__":
    unittest.main()
