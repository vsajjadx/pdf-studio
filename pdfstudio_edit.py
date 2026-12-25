"""Dialogs for formatted PDF paragraphs and embedded photographs."""
import unicodedata
from html import escape
from io import BytesIO

from PIL import Image, ImageEnhance, ImageOps
from PyQt6.QtCore import Qt
from PyQt6.QtGui import QColor, QFont, QPixmap, QTextCharFormat
from PyQt6.QtWidgets import (QCheckBox, QColorDialog, QComboBox, QDialog,
                             QDialogButtonBox, QDoubleSpinBox, QFormLayout,
                             QHBoxLayout, QLabel, QPushButton, QSpinBox,
                             QTextEdit, QVBoxLayout)


def buttons(dialog, layout):
    row = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok |
                           QDialogButtonBox.StandardButton.Cancel)
    row.accepted.connect(dialog.accept)
    row.rejected.connect(dialog.reject)
    layout.addWidget(row)


class ParagraphDialog(QDialog):
    def __init__(self, parent, obj, max_width):
        super().__init__(parent)
        self.setWindowTitle("Format paragraph")
        self.resize(620, 380)
        layout = QVBoxLayout(self)
        row = QHBoxLayout()
        layout.addLayout(row)
        self.editor = QTextEdit()
        self.editor.setAcceptRichText(False)
        layout.addWidget(self.editor)
        for label, field in [("Bold", "bold"), ("Italic", "italic"), ("Underline", "underline")]:
            button = QPushButton(label)
            button.clicked.connect(lambda _, key=field: self.toggle(key))
            row.addWidget(button)
        size = QSpinBox()
        size.setRange(1, 200)
        size.setSuffix(" pt")
        size.setValue(round(obj["lines"][0]["spans"][0]["size"]))
        size.valueChanged.connect(self.editor.setFontPointSize)
        row.addWidget(size)
        color = QPushButton("Colour")
        color.clicked.connect(self.pick_color)
        row.addWidget(color)
        form = QFormLayout()
        layout.addLayout(form)
        self.width = QDoubleSpinBox()
        self.width.setRange(min(1, max_width), max_width)
        self.width.setValue(obj["rect"].width + 4)
        self.width.setSuffix(" pt")
        form.addRow("Text box width", self.width)
        self.align = QComboBox()
        self.align.addItems(["Auto", "Left", "Centre", "Right", "Justify"])
        form.addRow("Paragraph alignment", self.align)
        self.continue_pages = QCheckBox("Insert continuation pages if the paragraph overflows")
        form.addRow(self.continue_pages)
        lines = []
        for line in obj["lines"]:
            spans = []
            for sp in line["spans"]:
                style = (f'font-size:{sp["size"]}pt;color:#{sp["color"]:06x};'
                         f'font-weight:{"bold" if sp["flags"] & 16 else "normal"};'
                         f'font-style:{"italic" if sp["flags"] & 2 else "normal"}')
                spans.append(f'<span style="{style}">{escape(sp["text"])}</span>')
            lines.append("".join(spans))
        self.editor.setHtml("<br>".join(lines))
        buttons(self, layout)

    def toggle(self, key):
        current = self.editor.currentCharFormat()
        fmt = QTextCharFormat()
        if key == "bold":
            fmt.setFontWeight(QFont.Weight.Normal if current.fontWeight() >= QFont.Weight.Bold else QFont.Weight.Bold)
        elif key == "italic":
            fmt.setFontItalic(not current.fontItalic())
        else:
            fmt.setFontUnderline(not current.fontUnderline())
        self.editor.mergeCurrentCharFormat(fmt)

    def pick_color(self):
        dialog = QColorDialog(self.editor.textColor(), self)
        dialog.setOption(QColorDialog.ColorDialogOption.DontUseNativeDialog, True)
        dialog.setWindowTitle("Select color")
        if dialog.exec() == QDialog.DialogCode.Accepted:
            color = dialog.selectedColor()
            if color.isValid():
                self.editor.setTextColor(color)

    def markup(self):
        alignment = ["start", "left", "center", "right", "justify"][self.align.currentIndex()]
        parts = []
        block = self.editor.document().begin()
        while block.isValid():
            runs = []
            it = block.begin()
            while not it.atEnd():
                fragment = it.fragment()
                it += 1
                if not fragment.isValid():
                    continue
                fmt = fragment.charFormat()
                text = escape(fragment.text()).replace(chr(0x2028), "<br>")
                style = (f'font-size:{fmt.fontPointSize() or 12}pt;color:{fmt.foreground().color().name()};'
                         f'font-weight:{"bold" if fmt.fontWeight() >= QFont.Weight.Bold else "normal"};'
                         f'font-style:{"italic" if fmt.fontItalic() else "normal"};'
                         f'text-decoration:{"underline" if fmt.fontUnderline() else "none"}')
                runs.append(f'<span style="{style}">{text}</span>')
            direction = next((unicodedata.bidirectional(c) for c in block.text()
                              if unicodedata.bidirectional(c) in {"L", "R", "AL"}), "L")
            parts.append(f'<div dir="{"rtl" if direction in {"R","AL"} else "ltr"}" '
                         f'style="text-align:{alignment}">{"".join(runs) or "<br>"}</div>')
            block = block.next()
        return "".join(parts)


def paginate_paragraph(engine, markup, first_box, paper):
    """Lay out on temporary PDF pages before modifying the user's document."""
    stream = BytesIO()
    writer = engine.DocumentWriter(stream)
    story = engine.Story(html=markup, user_css="body {margin:0}")
    box = engine.Rect(first_box)
    continuation = engine.Rect(box.x0, min(36, paper.height * .08),
                               box.x1, paper.height - min(36, paper.height * .08))
    bounds = []
    try:
        while True:
            more, used = story.place(box)
            device = writer.begin_page(paper)
            story.draw(device)
            writer.end_page()
            bounds.append(engine.Rect(used))
            if not more:
                break
            if len(bounds) > 1 and bounds[-1].height < .01:
                raise ValueError("Text cannot fit at this width and font size.")
            if len(bounds) >= 1000:
                raise ValueError("A paragraph exceeds 1000 pages. Split it into sections.")
            box = continuation
    finally:
        writer.close()
    return engine.open("pdf", stream.getvalue()), bounds


class PictureDialog(QDialog):
    def __init__(self, parent, image):
        super().__init__(parent)
        self.setWindowTitle("Edit picture")
        self.source = image.convert("RGBA")
        self.thumbnail = self.source.copy()
        self.thumbnail.thumbnail((440, 300))
        layout = QVBoxLayout(self)
        self.preview = QLabel()
        self.preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.preview)
        form = QFormLayout()
        layout.addLayout(form)
        self.controls = {}
        for label, low, high, initial in [
                ("Brightness", 0, 200, 100), ("Contrast", 0, 200, 100), ("Saturation", 0, 200, 100),
                ("Crop left", 0, 49, 0), ("Crop right", 0, 49, 0),
                ("Crop top", 0, 49, 0), ("Crop bottom", 0, 49, 0)]:
            control = QSpinBox()
            control.setRange(low, high)
            control.setValue(initial)
            control.setSuffix("%")
            self.controls[label] = control
            form.addRow(label, control)
            control.valueChanged.connect(self.refresh)
        self.rotation = QComboBox()
        self.rotation.addItems(["0°", "90°", "180°", "270°"])
        self.rotation.currentIndexChanged.connect(self.refresh)
        form.addRow("Clockwise rotation", self.rotation)
        self.flip = QCheckBox("Flip horizontally")
        self.flip.toggled.connect(self.refresh)
        layout.addWidget(self.flip)
        buttons(self, layout)
        self.refresh()

    def render(self, image):
        v = {k: c.value() / 100 for k, c in self.controls.items()}
        w, h = image.size
        left, top = int(w * v["Crop left"]), int(h * v["Crop top"])
        image = image.crop((left, top, max(left + 1, round(w * (1 - v["Crop right"]))),
                            max(top + 1, round(h * (1 - v["Crop bottom"])))))
        if self.flip.isChecked():
            image = ImageOps.mirror(image)
        image = image.rotate(-90 * self.rotation.currentIndex(), expand=True)
        for key, op in [("Brightness", ImageEnhance.Brightness), ("Contrast", ImageEnhance.Contrast),
                        ("Saturation", ImageEnhance.Color)]:
            if v[key] != 1:
                image = op(image).enhance(v[key])
        return image

    def png(self, image):
        stream = BytesIO()
        self.render(image).save(stream, "PNG")
        return stream.getvalue()

    def refresh(self):
        pix = QPixmap()
        pix.loadFromData(self.png(self.thumbnail))
        self.preview.setPixmap(pix)

