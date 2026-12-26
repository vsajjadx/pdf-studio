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
- **Standalone Word support.** Open `.doc`, `.docx`, `.docm`, `.dotx`, `.dotm` and `.rtf` files directly; the bundled offline document engine converts them for PDF Studio. No Microsoft Office, LibreOffice, Word, Python, or separate runtime is required.

- **Word export.** Export PDF pages to editable `.docx` with the bundled `pdf2docx` converter. PDF reconstruction cannot restore the original semantic structure perfectly, so complex layouts may need cleanup in a Word-compatible editor.

- **Standalone Apple Pages support.** Open `.pages` documents using the bundled Pages-to-DOCX engine, then render them through the bundled Word converter. Export edited PDFs back to `.pages` using the Pages write-back engine. No Apple Pages or iCloud account is required.

  - **Pages compatibility:** Pages 5 (2013) and newer; iWork ’09 files are not supported. **Write-back limits:** the bundled bridge can update document text, existing paragraph styles/lists, and text in existing table cells. It does not write newly added images/tables, added or removed table rows/columns, text boxes, charts, shapes, footnotes, comments, tracked changes, bookmarks, or multi-section documents. Those structures remain outside the bridge's supported round-trip scope; the app reports conversion errors rather than silently claiming a successful export.
  - **Word behavior:** DOC, DOCX, DOCM, DOTX and DOTM are imported as PDF for editing. Export to DOCX reconstructs the PDF layout and cannot restore all original Word structure or macros. Plain-text RTF is converted through a bundled text extractor, so its original rich formatting is not retained; OLE2-wrapped RTF is handled by the Word reader.


### Bundled Office import engine

Word and Apple Pages imports are handled by a private LibreOffice runtime bundled inside the Windows distribution. This covers legacy binary `.doc`, OOXML Word formats, RTF, and `.pages` files without requiring Microsoft Office, Apple Pages, or a separately installed office suite. The runtime is extracted during the Windows build and shipped inside the application folder; it is not installed system-wide. PDF Studio starts it in headless mode with an isolated temporary profile and removes that profile after conversion.

The existing Pages bridge remains responsible for writing edits back into an original `.pages` package. Import and export are separate paths: the bundled office engine handles reliable document opening, while the Pages bridge handles the constrained write-back operation.
