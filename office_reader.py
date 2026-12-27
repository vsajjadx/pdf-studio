"""Built-in Word / RTF / Pages readers: document -> HTML -> PDF through Qt.

No external program is started; everything here runs inside PDF Studio.
"""
from __future__ import annotations

import base64
import codecs
import html
import posixpath
import re
import struct
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path


class ReaderError(RuntimeError):
    pass


A4 = (595.0, 842.0, 72.0, 72.0, 72.0, 72.0)     # width, height, left, top, right, bottom (points)
_RTL = re.compile("[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]")
_LIMIT = 200 * 1024 * 1024                      # guard against zip bombs


def _esc(text: str) -> str:
    text = re.sub(r"[\x00-\x08\x0b\x0e-\x1f]", "", text)
    return html.escape(text).replace("\t", "&nbsp;" * 4).replace("\n", "<br>")


def _paragraph(body: str, plain: str, css: str = "", align: str = "", rtl: bool | None = None) -> str:
    if rtl is None:
        rtl = bool(_RTL.search(plain))
    attrs = ' dir="rtl"' if rtl else ' dir="ltr"'
    if align:
        attrs += f' align="{align}"'
    return f'<p{attrs} style="margin-top:0;margin-bottom:6px;{css}">{body or "&nbsp;"}</p>'


def _image(data: bytes, width: float = 0) -> str:
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        kind = "png"
    elif data[:3] == b"\xff\xd8\xff":
        kind = "jpeg"
    elif data[:4] == b"GIF8":
        kind = "gif"
    elif data[:2] == b"BM":
        kind = "bmp"
    else:
        return ""                                # WMF/EMF and others cannot be drawn by Qt
    size = f' width="{int(width)}"' if width else ""
    return f'<img src="data:image/{kind};base64,{base64.b64encode(data).decode()}"{size}>'


def _read(package: zipfile.ZipFile, name: str) -> bytes:
    if package.getinfo(name).file_size > _LIMIT:
        raise ReaderError("A part of this document is unreasonably large.")
    return package.read(name)


# ---------------------------------------------------------------- DOCX family
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _val(element, path, default=None):
    node = element.find("/".join(W + p for p in path.split("/"))) if element is not None else None
    return default if node is None else node.get(W + "val", "")


def _props(element) -> dict:
    """Flatten an rPr/pPr element into {tag: value}."""
    out = {}
    for child in (element if element is not None else ()):
        name = child.tag.split("}")[-1]
        out[name] = {k.split("}")[-1]: v for k, v in child.attrib.items()}
    return out


class _Docx:
    def __init__(self, package):
        self.z = package
        self.names = set(package.namelist())
        self.rels = {}
        if "word/_rels/document.xml.rels" in self.names:
            for rel in self.xml("word/_rels/document.xml.rels"):
                self.rels[rel.get("Id")] = (rel.get("Target", ""), rel.get("TargetMode"))
        self.styles, self.default_p, self.default_r, self.default_style = {}, {}, {}, None
        if "word/styles.xml" in self.names:
            root = self.xml("word/styles.xml")
            self.default_r = _props(root.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr"))
            self.default_p = _props(root.find(f"{W}docDefaults/{W}pPrDefault/{W}pPr"))
            for style in root.findall(W + "style"):
                self.styles[style.get(W + "styleId")] = style
                if style.get(W + "type") == "paragraph" and style.get(W + "default") in ("1", "true"):
                    self.default_style = style.get(W + "styleId")
        self.nums, self.counters = {}, {}
        if "word/numbering.xml" in self.names:
            root = self.xml("word/numbering.xml")
            abstract = {a.get(W + "abstractNumId"): a for a in root.findall(W + "abstractNum")}
            for num in root.findall(W + "num"):
                base = abstract.get(_val(num, "abstractNumId"))
                if base is not None:
                    self.nums[num.get(W + "numId")] = {
                        lvl.get(W + "ilvl"): (_val(lvl, "numFmt", "decimal"), _val(lvl, "lvlText", ""),
                                              int(_val(lvl, "start", "1") or 1))
                        for lvl in base.findall(W + "lvl")}

    def xml(self, name):
        data = _read(self.z, name)
        if b"<!DOCTYPE" in data[:2000]:
            raise ReaderError("Unsafe XML in document.")
        return ET.fromstring(data)

    def style_chain(self, style_id):
        chain, seen = [], set()
        while style_id in self.styles and style_id not in seen:
            seen.add(style_id)
            chain.append(self.styles[style_id])
            style_id = _val(self.styles[style_id], "basedOn")
        return chain[::-1]

    def run(self, run, base):
        props = dict(base)
        rpr = run.find(W + "rPr")
        for style in self.style_chain(_val(rpr, "rStyle")):
            props.update(_props(style.find(W + "rPr")))
        props.update(_props(rpr))
        parts = []
        for child in run:
            tag = child.tag.split("}")[-1]
            if tag == "t":
                parts.append(_esc(child.text or ""))
            elif tag == "tab":
                parts.append("&nbsp;" * 4)
            elif tag in ("br", "cr"):
                parts.append("\f" if child.get(W + "type") == "page" else "<br>")
            elif tag == "noBreakHyphen":
                parts.append("-")
            elif tag in ("drawing", "pict", "object", "AlternateContent"):
                parts.append(self.graphic(child))
        body = "".join(parts)
        if not body or "vanish" in props:
            return ""
        on = lambda key: key in props and props[key].get("val") not in ("0", "false", "none")
        css = []
        text = "".join(t.text or "" for t in run.findall(W + "t"))
        complex_script = bool(_RTL.search(text))
        size = props.get("szCs" if complex_script else "sz", props.get("sz", {})).get("val")
        if size:
            css.append(f"font-size:{float(size) / 2}pt")
        fonts = props.get("rFonts", {})
        font = fonts.get("cs" if complex_script else "ascii") or fonts.get("hAnsi")
        if font:
            css.append(f"font-family:'{font.replace(chr(39), '')}'")
        color = props.get("color", {}).get("val", "")
        if re.fullmatch("[0-9A-Fa-f]{6}", color):
            css.append(f"color:#{color}")
        fill = props.get("shd", {}).get("fill", "")
        if re.fullmatch("[0-9A-Fa-f]{6}", fill):
            css.append(f"background-color:#{fill}")
        mark = props.get("highlight", {}).get("val")
        if mark and mark != "none":
            css.append(f"background-color:{mark.replace('dark', '') or 'gray'}")
        if on("b") or (complex_script and on("bCs")):
            body = f"<b>{body}</b>"
        if on("i") or (complex_script and on("iCs")):
            body = f"<i>{body}</i>"
        if on("u"):
            body = f"<u>{body}</u>"
        if on("strike") or on("dstrike"):
            body = f"<s>{body}</s>"
        vertical = props.get("vertAlign", {}).get("val")
        if vertical in ("superscript", "subscript"):
            body = f"<{vertical[:3]}>{body}</{vertical[:3]}>"
        return f'<span style="{html.escape(";".join(css))}">{body}</span>' if css else body

    def graphic(self, element):
        out, width = [], 0
        for node in element.iter():
            tag = node.tag.split("}")[-1]
            if tag == "extent" and node.get("cx"):
                width = int(node.get("cx")) / 9525
            rid = node.get(R + "embed") if tag == "blip" else node.get(R + "id") if tag == "imagedata" else None
            if rid in self.rels:
                target, mode = self.rels[rid]
                name = posixpath.normpath(posixpath.join("word", target)).lstrip("/")
                if mode != "External" and name in self.names:
                    out.append(_image(_read(self.z, name), min(width, 600)))
        boxes = [self.block(p) for box in element.iter(W + "txbxContent") for p in box.findall(W + "p")]
        return "".join(out[:1] if boxes else out) + "".join(boxes[: len(boxes) // 2 or len(boxes)])

    def inline(self, element, base):
        out = []
        for child in element:
            tag = child.tag.split("}")[-1]
            if tag == "r":
                out.append(self.run(child, base))
            elif tag in ("hyperlink", "ins", "smartTag", "sdt", "sdtContent", "fldSimple", "moveTo"):
                out.append(self.inline(child, base))
        return "".join(out)

    def marker(self, num_id, level):
        levels = self.nums.get(num_id)
        if not levels or level not in levels:
            return ""
        counts = self.counters.setdefault(num_id, {})
        depth = int(level)
        counts[depth] = counts.get(depth, levels[level][2] - 1) + 1
        for deeper in [d for d in counts if d > depth]:
            del counts[deeper]
        fmt, text, _ = levels[level]
        if fmt == "bullet":
            return "•"
        def number(match):
            index = int(match.group(1)) - 1
            value = counts.get(index, 1)
            kind = levels.get(str(index), ("decimal",))[0]
            if kind.endswith("Letter"):
                letter = chr(97 + (value - 1) % 26)
                return letter.upper() if kind.startswith("upper") else letter
            return str(value)
        return re.sub(r"%(\d)", number, text)

    def block(self, p):
        ppr = p.find(W + "pPr")
        style_id = _val(ppr, "pStyle", self.default_style)
        para, run = dict(self.default_p), dict(self.default_r)
        number = None
        for element in [s.find(W + "pPr") for s in self.style_chain(style_id)] + [ppr]:
            para.update(_props(element))
            if element is not None and element.find(W + "numPr") is not None:
                number = element.find(W + "numPr")
        for style in self.style_chain(style_id):
            run.update(_props(style.find(W + "rPr")))
        body = self.inline(p, run)
        plain = "".join(t.text or "" for t in p.iter(W + "t"))
        rtl = "bidi" in para and para["bidi"].get("val") not in ("0", "false")
        rtl = rtl or None                        # otherwise decide from the text
        if number is not None:
            mark = self.marker(_val(number, "numId"), _val(number, "ilvl", "0"))
            if mark:
                body = f"{_esc(mark)}&nbsp;&nbsp;{body}"
        css = []
        indent = para.get("ind", {})
        start = indent.get("start") or indent.get("left" if not rtl else "right")
        if start and start.lstrip("-").isdigit():
            css.append(f"margin-{'right' if rtl else 'left'}:{max(int(start), 0) / 20}px")
        jc = para.get("jc", {}).get("val", "")
        is_rtl = rtl if rtl is not None else bool(_RTL.search(plain))
        align = {"center": "center", "both": "justify", "right": "right", "left": "left"}.get(jc, "")
        if jc in ("start", "end") or (is_rtl and jc in ("left", "right")):
            # In a right-to-left paragraph Word's "left" means the leading (right) edge.
            leading = jc in ("start", "left")
            align = "right" if leading == is_rtl else "left"
        chunks = body.split("\f")
        out = []
        for index, chunk in enumerate(chunks):
            brk = "page-break-before:always;" if index or "pageBreakBefore" in para else ""
            out.append(_paragraph(chunk, plain, brk + ";".join(css), align, rtl))
        return "".join(out)

    def table(self, tbl):
        rows = []
        for tr in tbl.iter(W + "tr"):
            column, cells = 0, []
            for tc in tr.findall(W + "tc"):
                span = int(_val(tc, "tcPr/gridSpan", "1") or 1)
                merge = _val(tc, "tcPr/vMerge")
                shade = tc.find(f"{W}tcPr/{W}shd")
                fill = "" if shade is None else shade.get(W + "fill", "")
                cells.append([column, span, merge, fill, self.blocks(tc), 1])
                column += span
            rows.append(cells)
        for r, cells in enumerate(rows):
            for cell in cells:
                if cell[2] == "restart":
                    for below in rows[r + 1:]:
                        if any(c[0] == cell[0] and c[2] == "" for c in below):
                            cell[5] += 1
                        else:
                            break
        out = []
        for cells in rows:
            tds = "".join(
                f'<td colspan="{c[1]}" rowspan="{c[5]}"'
                + (f' bgcolor="#{c[3]}"' if re.fullmatch("[0-9A-Fa-f]{6}", c[3]) else "")
                + f">{c[4]}</td>" for c in cells if c[2] != "")
            out.append(f"<tr>{tds}</tr>")
        direction = ' dir="rtl"' if tbl.find(f"{W}tblPr/{W}bidiVisual") is not None else ""
        return f'<table{direction} border="1" cellspacing="0" cellpadding="4" width="100%">{"".join(out)}</table>'

    def blocks(self, parent):
        out = []
        for child in parent:
            tag = child.tag.split("}")[-1]
            if tag == "p":
                out.append(self.block(child))
            elif tag == "tbl":
                out.append(self.table(child))
            elif tag in ("sdt", "sdtContent", "customXml", "ins"):
                out.append(self.blocks(child))
        return "".join(out)


def read_docx(path, limit=None):
    with zipfile.ZipFile(path) as package:
        doc = _Docx(package)
        body = doc.xml("word/document.xml").find(W + "body")
        if body is None:
            raise ReaderError("The document has no body.")
        page = list(A4)
        section = body.find(W + "sectPr")
        if section is not None:
            size, margin = section.find(W + "pgSz"), section.find(W + "pgMar")
            if size is not None:
                page[0], page[1] = (int(size.get(W + k, d)) / 20 for k, d in (("w", 11906), ("h", 16838)))
            if margin is not None:
                page[2:] = [max(int(margin.get(W + k, 1440)), 0) / 20 for k in ("left", "top", "right", "bottom")]
        if limit:                                            # previews only need the first page
            del body[limit:]
        return doc.blocks(body), tuple(page)


# ---------------------------------------------------------------- RTF
_TOKEN = re.compile(rb"\\([a-zA-Z]+)(-?\d+)? ?|\\'([0-9a-fA-F]{2})|\\(.)|([{}])|[\r\n]+|([^\\{}\r\n]+)", re.S)
_CHARSETS = {0: "cp1252", 161: "cp1253", 162: "cp1254", 177: "cp1255", 178: "cp1256", 186: "cp1257", 204: "cp1251",
             238: "cp1250", 222: "cp874", 128: "cp932", 129: "cp949", 134: "cp936", 136: "cp950"}
_SKIP = {"colortbl", "stylesheet", "info", "header", "footer", "headerl", "headerr", "footerl", "footerr",
         "footnote", "object", "themedata", "datastore", "listtable", "listoverridetable", "generator",
         "nonshppict", "fldinst", "pgdsctbl", "latentstyles", "xmlnstbl", "rsidtbl", "mmathPr"}


def read_rtf(path, limit=None):
    data = Path(path).read_bytes()
    state = {"b": 0, "i": 0, "ul": 0, "fs": 24, "uc": 1, "skip": False, "font": None, "align": "", "rtl": None,
             "dest": "", "intbl": False}
    stack, fonts, raw, spans, blocks, cells, rows, picture = [], {}, bytearray(), [], [], [], [], []
    default_codec, skip_chars, pos = "cp1252", 0, 0

    def decode():
        nonlocal raw
        if raw:
            emit(raw.decode(fonts.get(state["font"], default_codec), "replace"))
            raw = bytearray()

    def emit(text):
        text = re.sub("[\uf000-\uf0ff]", "•", text).replace("\x00", "")   # symbol-font bullets
        style = (state["b"], state["i"], state["ul"], state["fs"])
        spans.append((style, text))

    def paragraph():
        out, plain = [], ""
        for (b, i, ul, fs), text in spans:
            plain += text
            piece = f'<span style="font-size:{fs / 2}pt">{_esc(text)}</span>'
            for flag, tag in ((b, "b"), (i, "i"), (ul, "u")):
                if flag:
                    piece = f"<{tag}>{piece}</{tag}>"
            out.append(piece)
        spans.clear()
        align = state["align"]
        if align == "left" and state["rtl"] is None and _RTL.search(plain):
            align = ""                                           # writers emit \\ql for the leading edge
        return _paragraph("".join(out), plain, "", align, state["rtl"])

    pending = []                                                 # earlier paragraphs of the current cell

    def end_table():
        if rows:
            blocks.append('<table border="1" cellspacing="0" cellpadding="4" width="100%">' + "".join(rows) + "</table>")
            rows.clear()

    while pos < len(data) and not (limit and len(blocks) >= limit):
        match = _TOKEN.match(data, pos)
        if not match:
            pos += 1
            continue
        pos = match.end()
        word, number, hexa, symbol, brace, text = match.groups()
        if brace:
            decode()
            if brace == b"{":
                stack.append(dict(state))
            elif stack:
                if state["dest"] == "pict" and stack[-1]["dest"] != "pict" and picture:
                    try:
                        spans_html = _image(bytes.fromhex(b"".join(picture).decode("ascii", "ignore").strip()), 450)
                        if spans_html:
                            (pending if state["intbl"] else blocks).append(f"<p>{spans_html}</p>")
                            if not state["intbl"]:
                                picture_block = blocks.pop()
                                end_table()
                                blocks.append(picture_block)
                    except ValueError:
                        pass
                    picture.clear()
                state = stack.pop()
            skip_chars = 0
            continue
        if word:
            word = word.decode()
            n = int(number) if number else None
            if word == "bin":                                    # raw bytes follow
                pos += max(n or 0, 0)
                continue
            if word == "fonttbl":
                state["dest"] = "fonttbl"
            elif word == "pict":
                state["dest"] = "pict"
            elif word in _SKIP:
                state["skip"] = True
            elif state["dest"] == "fonttbl":
                if word == "f":
                    state["font"] = n
                elif word == "fcharset" and n in _CHARSETS:
                    fonts[state["font"]] = _CHARSETS[n]
            elif state["skip"] or state["dest"] == "pict":
                continue
            else:
                decode()
                if word == "ansicpg":
                    try:
                        default_codec = codecs.lookup(f"cp{n}").name
                    except LookupError:
                        pass
                elif word == "u" and n is not None:
                    emit(chr(n & 0xFFFF))
                    skip_chars = state["uc"]
                elif word == "uc":
                    state["uc"] = n or 0
                elif word in ("b", "i"):
                    state[word] = 0 if n == 0 else 1
                elif word == "ul":
                    state["ul"] = 0 if n == 0 else 1
                elif word == "ulnone":
                    state["ul"] = 0
                elif word == "plain":
                    state.update(b=0, i=0, ul=0, fs=24)
                elif word == "fs" and n:
                    state["fs"] = n
                elif word == "f":
                    state["font"] = n
                elif word == "pard":
                    state.update(align="", rtl=None, intbl=False)
                elif word in ("qc", "qj", "qr", "ql"):
                    state["align"] = {"qc": "center", "qj": "justify", "qr": "right", "ql": "left"}[word]
                elif word == "intbl":
                    state["intbl"] = True
                elif word == "rtlpar":
                    state["rtl"] = True
                elif word == "par":
                    if state["intbl"]:
                        pending.append(paragraph())
                    else:
                        end_table()
                        blocks.append(paragraph())
                elif word == "cell":
                    cells.append("".join(pending) + paragraph())
                    pending.clear()
                elif word == "row":
                    rows.append("<tr>" + "".join(f"<td>{c}</td>" for c in cells) + "</tr>")
                    cells.clear()
                elif word == "page":
                    blocks.append('<p style="page-break-before:always"></p>')
                elif word in ("line", "tab", "emdash", "endash", "bullet", "lquote", "rquote", "ldblquote", "rdblquote"):
                    emit({"line": "\n", "tab": "\t", "emdash": "—", "endash": "–", "bullet": "•", "lquote": "‘",
                          "rquote": "’", "ldblquote": "“", "rdblquote": "”"}[word])
            continue
        if symbol:
            if symbol == b"*":
                state["skip"] = True
            elif not state["skip"] and symbol in b"\\{}~_-":
                raw += {b"~": b"\xa0", b"_": b"-", b"-": b""}.get(symbol, symbol)
            continue
        if state["skip"] or state["dest"] == "fonttbl":
            continue
        if state["dest"] == "pict":
            picture.append(text or b"")
        elif hexa:
            if skip_chars:
                skip_chars -= 1
            else:
                raw += bytes.fromhex(hexa.decode())
        elif text:
            cut = min(skip_chars, len(text))
            skip_chars -= cut
            raw += text[cut:]
    decode()
    end_table()
    if spans:
        blocks.append(paragraph())
    return "".join(blocks).encode("utf-16", "surrogatepass").decode("utf-16", "replace"), A4


# ---------------------------------------------------------------- binary .doc
def _doc_text(path):
    import olefile
    with olefile.OleFileIO(path) as ole:
        if ole.exists("EncryptedPackage"):
            raise ReaderError("The document is password-protected.")
        if not ole.exists("WordDocument"):
            raise ReaderError("This is not a Word document.")
        main = ole.openstream("WordDocument").read()
        ident, nfib = struct.unpack_from("<HH", main, 0)
        flags = struct.unpack_from("<H", main, 0x0A)[0]
        if flags & 0x0100:
            raise ReaderError("The document is password-protected.")
        language = struct.unpack_from("<H", main, 6)[0]
        ansi = {0x29: "cp1256", 0x01: "cp1256", 0x20: "cp1256", 0x19: "cp1251", 0x0D: "cp1255"}.get(language & 0x3FF,
                                                                                                  "cp1252")
        if ident == 0xA5DC or nfib < 105:                        # Word 6 / 95
            start, end = struct.unpack_from("<II", main, 0x18)
            count = struct.unpack_from("<I", main, 0x34)[0]
            return main[start:end].decode(ansi, "replace")[:count or None]
        table = ole.openstream("1Table" if flags & 0x0200 else "0Table").read()
        count = struct.unpack_from("<i", main, 0x4C)[0]          # characters in the main body
        offset, length = struct.unpack_from("<II", main, 0x1A2)
        clx, i = table[offset:offset + length], 0
        while i < len(clx) and clx[i] == 1:
            i += 3 + struct.unpack_from("<H", clx, i + 1)[0]
        if i >= len(clx) or clx[i] != 2:
            raise ReaderError("The text table of this document is damaged.")
        size = struct.unpack_from("<I", clx, i + 1)[0]
        plc = clx[i + 5:i + 5 + size]
        pieces = (size - 4) // 12
        cps = struct.unpack_from(f"<{pieces + 1}I", plc, 0)
        out = []
        for index in range(pieces):
            fc = struct.unpack_from("<I", plc, 4 * (pieces + 1) + 8 * index + 2)[0]
            chars = cps[index + 1] - cps[index]
            if fc & 0x40000000:
                start = (fc & 0x3FFFFFFF) // 2
                out.append(main[start:start + chars].decode("cp1252", "replace"))
            else:
                out.append(main[fc:fc + 2 * chars].decode("utf-16-le", "replace"))
        return "".join(out)[:count]


def read_doc(path, limit=None):
    text = _doc_text(path)
    text = re.sub("\x13[^\x13\x14\x15]*\x14", "", text)          # keep field results, drop field codes
    text = re.sub("\x13[^\x13\x14\x15]*\x15", "", text).replace("\x15", "")
    text = re.sub("[\x01\x08\x14\x02\x05]", "", text)
    blocks, rows = [], []

    def end_table():
        if rows:
            blocks.append('<table border="1" cellspacing="0" cellpadding="4" width="100%">' + "".join(rows) + "</table>")
            rows.clear()

    for line in re.split("(?<=\r)|(?<=\x07\x07)|(?<=\x0c)", text)[:limit]:
        if "\x07" in line:                                       # cells end in 0x07, a row in two of them
            cells = line.rstrip("\x07\r").split("\x07")
            rows.append("<tr>" + "".join(f"<td>{_paragraph(_esc(c), c)}</td>" for c in cells) + "</tr>")
            continue
        end_table()
        brk = line.endswith("\x0c")
        clean = line.rstrip("\r\x0c").replace("\x0b", "\n")
        if clean or not brk:
            blocks.append(_paragraph(_esc(clean), clean))
        if brk:
            blocks.append('<p style="page-break-before:always"></p>')
    end_table()
    return "".join(blocks), A4


# ---------------------------------------------------------------- Apple Pages
def _unsnappy(block: bytes) -> bytes:
    i = 0
    while block[i] & 0x80:                                       # skip the length preamble
        i += 1
    i += 1
    out = bytearray()
    while i < len(block):
        tag = block[i]
        i += 1
        kind = tag & 3
        if kind == 0:
            length = tag >> 2
            if length >= 60:
                extra = length - 59
                length = int.from_bytes(block[i:i + extra], "little")
                i += extra
            out += block[i:i + length + 1]
            i += length + 1
            continue
        if kind == 1:
            length, offset = ((tag >> 2) & 7) + 4, ((tag >> 5) << 8) | block[i]
            i += 1
        else:
            extra = 2 if kind == 2 else 4
            length, offset = (tag >> 2) + 1, int.from_bytes(block[i:i + extra], "little")
            i += extra
        if not 0 < offset <= len(out) or len(out) > _LIMIT:
            raise ReaderError("Damaged Pages data.")
        for _ in range(length):
            out.append(out[-offset])
    return bytes(out)


def _varint(data, i):
    value = shift = 0
    while True:
        byte = data[i]
        i += 1
        value |= (byte & 0x7F) << shift
        if byte < 0x80:
            return value, i
        shift += 7


def _fields(data):
    i = 0
    while i < len(data):
        key, i = _varint(data, i)
        number, wire = key >> 3, key & 7
        if wire == 0:
            value, i = _varint(data, i)
        elif wire == 2:
            size, i = _varint(data, i)
            value, i = data[i:i + size], i + size
        elif wire in (1, 5):
            size = 8 if wire == 1 else 4
            value, i = data[i:i + size], i + size
        else:
            raise ReaderError("Damaged Pages data.")
        yield number, value


def _iwa_texts(data: bytes):
    """Return (kind, text) for every text storage (TSWP.StorageArchive) in an .iwa file."""
    stream, i = bytearray(), 0
    while i + 4 <= len(data):
        size = int.from_bytes(data[i + 1:i + 4], "little")
        stream += _unsnappy(data[i + 4:i + 4 + size])
        i += 4 + size
    stream, i = bytes(stream), 0
    while i < len(stream):
        size, i = _varint(stream, i)
        info, i = stream[i:i + size], i + size
        for number, message in _fields(info):
            if number != 2:
                continue
            meta = dict(_fields(message))
            payload, i = stream[i:i + meta.get(3, 0)], i + meta.get(3, 0)
            if meta.get(1) in (2001, 2005):
                kind, parts = 0, []
                for field, value in _fields(payload):
                    if field == 1 and isinstance(value, int):
                        kind = value
                    elif field == 3 and isinstance(value, bytes):
                        parts.append(value.decode("utf-8", "replace"))
                yield kind, "".join(parts)


def _pages_xml_text(data: bytes) -> list[str]:
    """iWork '08/'09 index.xml: paragraphs are sf:p elements inside the body storage."""
    if b"<!DOCTYPE" in data[:2000]:
        raise ReaderError("Unsafe XML in document.")
    out = []
    for node in ET.fromstring(data).iter():
        if node.tag.split("}")[-1] == "p" and node.tag.startswith("{http://developer.apple.com/namespaces/sf"):
            text = "".join(node.itertext()).strip()
            if text:
                out.append(text)
    return out


def read_pages(path, limit=None):
    with zipfile.ZipFile(path) as package:
        names = package.namelist()
        lines = []
        xml = next((n for n in names if posixpath.basename(n) in ("index.xml", "index.xml.gz")), None)
        if xml:
            data = _read(package, xml)
            if xml.endswith(".gz"):
                import gzip
                data = gzip.decompress(data)
            lines = _pages_xml_text(data)
        else:
            iwa = [n for n in names if n.endswith(".iwa")]
            inner = next((n for n in names if posixpath.basename(n) == "Index.zip"), None)
            source = package
            if not iwa and inner:
                import io
                source = zipfile.ZipFile(io.BytesIO(_read(package, inner)))
                iwa = [n for n in source.namelist() if n.endswith(".iwa")]
            iwa = [n for n in iwa if not re.search("Stylesheet|Template|Master|Metadata", n)]
            iwa.sort(key=lambda n: not n.endswith("Document.iwa"))
            storages = [s for n in iwa for s in _iwa_texts(_read(source, n))]
            storages.sort(key=lambda s: s[0] != 0)               # body text first
            for _, text in storages:
                text = text.replace("\ufffc", "")
                if text.strip():
                    lines += re.split("[\n\u2029]", text)
        body = "".join(_paragraph(_esc(line.replace("\u2028", "\n")), line) for line in lines[:limit])
        pictures = [n for n in names if re.match(r"(.*/)?Data/.+\.(png|jpe?g)$", n, re.I)
                    and "-small" not in n and not posixpath.basename(n).startswith(("mt-", "st-"))]
        body += "".join(f"<p>{_image(_read(package, n), 450)}</p>" for n in pictures[:1 if limit else 50])
    if not body:
        raise ReaderError("No readable content was found in this Pages document.")
    return body, A4


# ---------------------------------------------------------------- dispatch / render
def document_to_html(path, limit=None):
    with open(path, "rb") as stream:
        head = stream.read(8)
    try:
        if head.startswith(b"{\\rt"):
            return read_rtf(path, limit)
        if head.startswith(b"\xd0\xcf\x11\xe0"):
            return read_doc(path, limit)
        if zipfile.is_zipfile(path):
            with zipfile.ZipFile(path) as package:
                word = "word/document.xml" in package.namelist()
            return read_docx(path, limit) if word else read_pages(path, limit)
    except ReaderError:
        raise
    except Exception as exc:
        raise ReaderError(f"The document is damaged or unsupported ({type(exc).__name__}).") from exc
    raise ReaderError("This file format is not supported (very old or damaged document).")


def _document(body: str):
    from PyQt6.QtGui import QFont, QTextDocument

    class SafeDocument(QTextDocument):
        def loadResource(self, kind, url):                       # embedded data only, never files or network
            return super().loadResource(kind, url) if url.scheme() == "data" else None

    document = SafeDocument()
    document.setDefaultFont(QFont("Arial", 11))
    document.setDocumentMargin(0)
    document.setHtml(body)
    return document


def render_first_page(body: str, page, size: int):
    """Paint only page one straight into an image (no PDF round trip)."""
    from PyQt6.QtCore import QRectF, QSizeF, Qt
    from PyQt6.QtGui import QImage, QPainter

    width, height, left, top, right, bottom = (value * 96 / 72 for value in page)
    scale = size / max(width, height)
    image = QImage(max(1, round(width * scale)), max(1, round(height * scale)), QImage.Format.Format_RGB32)
    image.fill(Qt.GlobalColor.white)
    document = _document(body)
    content = QSizeF(width - left - right, height - top - bottom)
    document.setPageSize(content)
    painter = QPainter(image)
    painter.scale(scale, scale)
    painter.translate(left, top)
    document.drawContents(painter, QRectF(0, 0, content.width(), content.height()))
    painter.end()
    return image


def render_pdf(body: str, page, output_pdf: str) -> None:
    from PyQt6.QtCore import QMarginsF, QSizeF
    from PyQt6.QtGui import QPageLayout, QPageSize, QPdfWriter

    width, height, left, top, right, bottom = page
    writer = QPdfWriter(output_pdf)
    writer.setResolution(96)
    writer.setPageSize(QPageSize(QSizeF(width, height), QPageSize.Unit.Point))
    writer.setPageMargins(QMarginsF(left, top, right, bottom), QPageLayout.Unit.Point)
    document = _document(body)
    document.setPageSize(QSizeF(writer.width(), writer.height()))   # also stops Qt adding page numbers
    document.print(writer)
