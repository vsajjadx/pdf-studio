# PDF Studio

A fast PDF reader and editor for Windows, built with PyQt6 and PyMuPDF. It looks and feels like Acrobat (dark grey by default, light with `--light`) and keeps everything in one window. The interface includes English and Persian (فارسی) with right-to-left layout.

![PDF Studio, dark theme](docs/assets/dark-viewer.png)

**Site:** https://vsajjadx.github.io/pdf-studio/

## What it does

- **Tabs, like a browser.** Every PDF you open gets its own tab, in order. Opening another PDF while the app is running adds a tab to the same window.
- **Continuous view.** Scroll through all pages like one document. The status bar shows `Page x / n` and the zoom level. Ctrl + mouse wheel zooms; middle-click starts auto-scroll.
- **Persian / Arabic PDF compatibility.** When a PDF uses non-embedded fonts with Arabic presentation-form text, PDF Studio repairs the display on a temporary page copy using an available system font and right-to-left shaping. The original PDF content is not changed.
- **Page editing.** Delete, add blank, move, rotate and insert pages from other PDFs, merge PDFs at the end, edit text lines, and undo with Ctrl+Z.
- **Edit bar (Ctrl+E).** Edited text keeps its own font (or pick another font, size, bold/italic, colour), align left / centre / right, line spacing, and line up several selected objects. Draw ready-made shapes (line, arrow, rectangle, square, rounded rectangle, ellipse, circle, triangle, right triangle, diamond, pentagon, hexagon, star, plus, block arrow) by clicking and dragging, with outline colour / thickness / style and fill. Add a page border to one page, a page range or all pages.
- **Drag pages out.** Drag thumbnails to a folder or the Desktop to export them as separate PDF or JPG files. Drag thumbnails to reorder.
- **Full print dialog.** Printer, A0–A5 and custom paper sizes, orientation, scale, page range, pages per sheet, duplex with flip on the long or short edge, paper source (auto or the bypass tray), paper type, save-toner and grayscale modes, and a live preview you can drag to reposition the content and zoom with the mouse wheel. Preview adjustments can apply to all printed pages, be edited independently per page, or be copied from one page to every other page or a custom page list.
- **Explorer integration.** Right-click several PDFs or images to combine them, or a single file to open it directly.
- **Word and OpenDocument import.** Open `.doc`, `.docx`, `.docm`, `.rtf`, `.odt` and `.ott` files as PDFs using an installed LibreOffice. The original source stays intact and can be opened in Writer for native editing.
- **Word export.** Export the current PDF to an editable `.docx` using `pdf2docx`; complex layouts may need adjustment in Word because PDF does not retain the original document structure.
- **Apple Pages import.** Open `.pages` packages when they contain an embedded PDF preview. Pages packages without a preview must first be exported from Apple Pages or iCloud as PDF/Word. PDF Studio for Windows cannot author a genuine `.pages` file because Apple's Pages format is proprietary and Pages is not available as a native Windows application.

![Print dialog](docs/assets/dark-print.png)

## Run from source

```
pip install -r requirements.txt
python pdf_studio.py [file.pdf ...]
python pdf_studio.py --light        # light theme
```

Choose the interface language from **Language → Persian / English** in the application menu.

Add the Explorer right-click menu with `python pdf_studio.py --install` (remove it with `--uninstall`), then pick PDF Studio under Settings → Apps → Default apps if you want it as your default PDF app.

## Download / build the .exe

Every tag that starts with `v` (for example `v1.0.0`) runs the **Build Windows exe** workflow, which packages the app with PyInstaller and attaches `PDFStudio.exe` and `PDFStudio-windows.zip` to a GitHub Release. You can also run the workflow by hand from the Actions tab and download the result as an artifact.

To build locally:

```
pip install -r requirements.txt pyinstaller
pyinstaller --noconfirm --onedir --windowed --noupx --runtime-hook pdfstudio_rthook.py --exclude-module pymupdf4llm --exclude-module pymupdf.layout --exclude-module pymupdf_layout --exclude-module onnxruntime --exclude-module numpy --exclude-module networkx --exclude-module yaml --exclude-module psutil --exclude-module tabulate --exclude-module tkinter --exclude-module unittest --exclude-module pydoc --name PDFStudio --icon pdfstudio.ico pdf_studio.py
# Qt 6.11 uses the Windows ICU ABI; remove PyMuPDF's incompatible ICU 78 copy.
Remove-Item dist/PDFStudio/_internal/icuuc.dll -Force -ErrorAction SilentlyContinue
```

## Requirements

Windows 10 or 11, Python 3.10+ when running from source. The print driver features (paper source, paper type) use the Windows print API; the viewer and editor also start on other systems.

## Persian summary / خلاصه

PDF Studio یک نرم‌افزار سبک برای خواندن و ویرایش PDF در ویندوز است: هر فایل در یک تب جدا باز می‌شود، صفحه‌ها پشت‌سرهم نمایش داده می‌شوند و می‌توانید صفحه‌ها را حذف، اضافه، جابه‌جا، بچرخانید یا PDF دیگری را وارد کنید. پنجرهٔ چاپ کامل آن شامل انتخاب چاپگر، اندازهٔ کاغذ (A0 تا A5 و دلخواه)، دوطرفه، سینی دستی (Bypass)، نوع کاغذ و پیش‌نمایش زنده است. ظاهر برنامه شبیه Acrobat است و به‌صورت پیش‌فرض دارک است.

- **Instant open.** Closing the window keeps PDF Studio loaded in the tray, so the next PDF you open appears immediately. Tray menu: keep running in background (on/off), Start with Windows, Exit.
