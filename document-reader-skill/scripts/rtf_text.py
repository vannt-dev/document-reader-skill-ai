"""Text of RTF documents: .rtf files, and the RTF body Outlook stores compressed in a .msg.

Standard library only. The document comes out as Word-like items (see doc_text.docx_items):
headings, paragraphs, list items with their markers, table rows as `cell | cell`, footnotes and
endnotes where they are cited; page headers and footers apart. The text is what the document
shows: pictures, hidden text, comments, tracked deletions and field instructions are left out.
RTF that wraps an HTML mail (`\\fromhtml`) is turned back into that HTML and read as HTML.

Read-only: nothing is run or fetched. A file cannot make the reader use more than a bounded
amount of time, memory or nesting: see the limits below.
"""

from __future__ import annotations

import io
import re
import struct
import unicodedata
import zlib
from pathlib import Path

from common import codepage_name
from doc_text import HEADING_NAME

# Pictures are stored inside an .rtf file as text, so a real document can be large.
MAX_RTF_BYTES = 256 * 1024 * 1024
MAX_TEXT_BYTES = 64 * 1024 * 1024
MAX_UNPACKED_BYTES = 64 * 1024 * 1024
# Groups open at once, outside the groups that are skipped whole.
MAX_DEPTH = 1000
# Control words, braces and runs of text in a document: this is what bounds the reading time.
MAX_TOKENS = 10_000_000
MAX_ITEMS = 1_000_000
# A row longer than this is cut into several: Word stops at 63 cells.
MAX_ROW_CELLS = 1000
MAX_FONTS = 10_000
MAX_FONT_TABLES = 1000
MAX_NAME = 1000

TOKEN = re.compile(
    rb"([^\\{}]+)"  # 1: a run of text
    rb"|\\([A-Za-z]+)(?:(-?[0-9]{1,10})[0-9]*)? ?"  # 2, 3: a control word, its number
    rb"|((?:\\'[0-9A-Fa-f]{2})+)"  # 4: bytes written in hexadecimal
    rb"|([{}])"  # 5
    rb"|\\(.)",  # 6: a control symbol, or an escaped character
    re.DOTALL,
)
TEXT, WORD, NUMBER, HEX, BRACE, SYMBOL = 1, 2, 3, 4, 5, 6
# What matters inside a group that is skipped: its braces, and binary data that may hold some.
SKIP_TOKEN = re.compile(rb"\\bin([0-9]{1,10}) ?|\\[\\{}]|([{}])")
START = re.compile(rb"(?:\xef\xbb\xbf)?\s*\{\s*\\rtf")
PAGE_PART = re.compile(rb"\\(?:header|footer)[lrf]?(?![a-z])")

# Bytes that are no text; a tab and line ends are.
CONTROL_BYTES = bytes(set(range(32)) - {9, 10} | {127})
COMBINING = re.compile("[\u0300-\u036f]")
# Marks where the text cites a note, until the item is made: \x02 and \x03 cannot come from the file.
NOTE_MARK = re.compile("\x02([0-9]+)\x03")
SYMBOL_FIELD = re.compile(r"\s*SYMBOL\s+(\d{1,5}|0[xX][0-9A-Fa-f]{1,4})\b(.*)", re.DOTALL)
FIELD_FONT = re.compile(r'\\f\s*"?([^"\\]+)')

# The character set of a font (\fcharset) as a code page. 1 is "default": the document's own.
CHARSETS = {
    0: 1252, 77: 10000, 128: 932, 129: 949, 130: 1361, 134: 936, 136: 950, 161: 1253, 162: 1254, 163: 1258,
    177: 1255, 178: 1256, 186: 1257, 204: 1251, 222: 874, 238: 1250, 254: 437, 255: 850,
}
SYMBOL_CHARSET = 2
# The fonts whose letters are signs. A document uses them for bullets, but also for the signs
# of a rule: "≤" typed with the Symbol font is stored as the byte A3.
SYMBOL_FONT = {
    **{code: chr(code) for code in range(0x20, 0x7F)},
    **dict(zip(b'"$\'*-@\\^`~', "∀∃∋∗−≅∴⊥‾∼")),
    **dict(zip(range(0x41, 0x5B), "ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ")),
    **dict(zip(range(0x61, 0x7B), "αβχδεφγηιϕκλμνοπθρστυϖωξψζ")),
    **dict(zip(range(0xA1, 0xBD), "ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…")),
    **dict(zip(range(0xBF, 0xE6), "↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊〈®©™∑")),
    0xF1: "〉", 0xF2: "∫",
}
WINGDINGS_FONT = {
    0x20: " ", 0x4A: "☺", 0x4C: "☹", 0x6C: "●", 0x6E: "■", 0x6F: "□", 0x71: "❑", 0x76: "❖", 0xA7: "▪", 0xA8: "◻",
    0xD8: "➢", 0xDF: "←", 0xE0: "→", 0xE1: "↑", 0xE2: "↓", 0xE8: "➔", 0xF0: "⇨", 0xFB: "✗", 0xFC: "✓", 0xFD: "☒",
    0xFE: "☑",
}

CHARACTERS = {
    b"tab": "\t", b"line": "\n", b"page": "\n", b"column": "\n", b"emdash": "—", b"endash": "–",
    b"emspace": "\u2003", b"enspace": "\u2002", b"qmspace": "\u2005", b"bullet": "•", b"lquote": "‘", b"rquote": "’",
    b"ldblquote": "“", b"rdblquote": "”",
}
ESCAPED = {b"\\": "\\", b"{": "{", b"}": "}", b"~": "\u00a0", b"_": "-", b"\t": "\t"}

# Groups that hold no text of the document, or hold it a second time. A group marked \* that
# the reader does not know is skipped as well; some writers leave the mark out.
SKIPPED = {
    b"colortbl", b"filetbl", b"info", b"listtable", b"listoverridetable", b"revtbl", b"template", b"private",
    b"pict", b"nonshppict", b"shprslt", b"sp", b"objdata", b"objclass", b"objname", b"datafield",
    b"nonesttables", b"xe", b"tc", b"tcn", b"rxe", b"txe", b"pntxta", b"pntxtb", b"falt", b"panose", b"fontemb",
    b"bkmkstart", b"bkmkend", b"ftnsep", b"ftnsepc", b"ftncn", b"aftnsep", b"aftnsepc", b"aftncn",
    b"annotation", b"atnid", b"atnauthor", b"atntime", b"atndate", b"atnref", b"atnicn", b"atnparent",
    b"atrfstart", b"atrfend", b"mhtmltag",
}


def rtf_items(path: Path) -> list[dict]:
    """Like doc_text.docx_items: non-empty paragraphs, headings and table rows, numbered from 1."""
    return rtf_document(_read(path))["items"]


def rtf_headers_footers(path: Path) -> dict:
    """Like doc_text.docx_headers_footers: the text of each page header and footer, once each."""
    data = _read(path)
    if not PAGE_PART.search(data):
        return {}
    document = rtf_document(data)
    return {key: document[key] for key in ("headers", "footers") if document[key]}


def _read(path: Path) -> bytes:
    if path.stat().st_size > MAX_RTF_BYTES:
        raise ValueError(f"RTF file is larger than {MAX_RTF_BYTES // (1024 * 1024)} MB; refusing to read it")
    data = path.read_bytes()
    if not START.match(data):
        raise ValueError("Not a readable .rtf file: it does not start with {\\rtf")
    return data


def rtf_document(data: bytes) -> dict:
    """{"items", "headers", "footers", "html"}: `html` is true when the RTF wrapped an HTML page,
    whose items these then are."""
    if not START.match(data):
        raise ValueError("Not an RTF document: it does not start with {\\rtf")
    reader = _Reader(data)
    reader.run()
    if reader.html is not None:
        from html_text import html_text_document

        return {"items": html_text_document(reader.html.text())["items"], "headers": [], "footers": [], "html": True}
    for index, item in enumerate(reader.body.items, 1):
        item["index"] = index
    page_parts = {name: list(texts) for name, texts in reader.page_parts.items()}
    return {"items": reader.body.items, **page_parts, "html": False}


# --- where text goes -----------------------------------------------------------------


class _Sink:
    """What a group's text is given to. This one drops it: the shapes around a text box."""

    def write(self, text: str) -> None:
        pass

    def paragraph(self, state: _State) -> None:
        pass

    def cell(self, nested: bool) -> None:
        pass

    def row(self) -> None:
        pass


class _Html(_Sink):
    """The HTML page the RTF wraps."""

    def __init__(self) -> None:
        self.buffer = io.StringIO()

    def write(self, text: str) -> None:
        self.buffer.write(text)

    def paragraph(self, state: _State) -> None:
        self.buffer.write("\n")

    def text(self) -> str:
        return self.buffer.getvalue()


class _Instruction(_Sink):
    """A field's instruction, read for the one that is text itself: SYMBOL."""

    def __init__(self) -> None:
        self.text = ""

    def write(self, text: str) -> None:
        if len(self.text) < MAX_NAME:
            self.text += text[:MAX_NAME]


class _Fonts(_Sink):
    """The font table: each font's code page and name, by number."""

    def __init__(self) -> None:
        self.fonts: dict[int, dict] = {}
        self.current: dict = {}

    def begin(self, number: int) -> None:
        self.current = {"codec": None, "symbol": False, "name": ""}
        if len(self.fonts) < MAX_FONTS:
            self.fonts[number] = self.current

    def write(self, text: str) -> None:
        if self.current and len(self.current["name"]) < MAX_NAME:
            self.current["name"] += text[:MAX_NAME]

    def codec(self, number: int) -> str | dict | None:
        """A code page's name, the table of a font of signs, or None for the document's code page."""
        font = self.fonts.get(number)
        if font is None:
            return None
        return sign_table(font["name"]) if font["symbol"] else font["codec"]


class _Styles(_Sink):
    """The style sheet: the heading level of each paragraph style that has one."""

    def __init__(self) -> None:
        self.levels: dict[int, int] = {}
        self.begin(0)

    def begin(self, number: int) -> None:
        self.number, self.outline, self.name = number, None, ""

    def write(self, text: str) -> None:
        for piece in text.split(";")[:-1]:
            # "heading 1,H1": the name, then what the user also calls the style.
            name = (self.name + piece[:MAX_NAME]).split(",")[0].strip()
            level = None
            if match := HEADING_NAME.match(name):
                level = int(match.group(1))
            elif name.lower() == "title":
                level = 1
            elif self.outline is not None and 0 <= self.outline <= 8:
                level = self.outline + 1
            if level and len(self.levels) < MAX_FONTS:
                self.levels[self.number] = level
            self.begin(0)
        if len(self.name) < MAX_NAME:
            self.name += text.rsplit(";", 1)[-1][:MAX_NAME]


class _Flow(_Sink):
    """A run of paragraphs and tables: the document, a page header, a note, a text box, or a
    list marker."""

    def __init__(self, reader: _Reader) -> None:
        self.reader = reader
        self.items: list[dict] = []
        self.buffer = io.StringIO()
        self.marker = ""
        self.parts: list[str] = []  # the paragraphs of the cell being read
        self.cells: list[str] = []  # the cells of the row being read
        self.boxes: list[dict] = []  # text boxes anchored in the paragraph being read
        self.note: dict | None = None  # the footnote or endnote this is the text of

    def write(self, text: str) -> None:
        self.buffer.write(text)

    def _take(self) -> str:
        text = self.buffer.getvalue()
        if text:
            self.buffer = io.StringIO()
        if COMBINING.search(text):
            # Code page 1258 writes a Vietnamese tone after its letter: one character of it.
            text = unicodedata.normalize("NFC", text)
        return text.strip()

    def _end_paragraph(self) -> tuple[str, str, list[dict]]:
        text, marker, boxes = self._take(), self.marker, self.boxes
        self.marker, self.boxes = "", []
        return text, marker, boxes

    def paragraph(self, state: _State) -> None:
        text, marker, boxes = self._end_paragraph()
        if state.table:
            self._add_to_cell(text, marker, boxes)
            return
        self.row()
        level = state.outline + 1 if state.outline is not None and 0 <= state.outline <= 8 else None
        level = level or self.reader.styles.levels.get(state.style)
        if text and marker and not level:
            text = "  " * min(max(state.list_level, 0), 8) + f"{marker} {text}"
        elif text and any(char.isalpha() for char in marker):
            # Word's own reader leaves out the "1.2" of a heading, which moves when a section is
            # added; "REQ-1" or "Article 5." says something the title does not.
            text = f"{marker} {text}"
        self._item("heading" if level else "paragraph", level, text)
        self.items += boxes

    def _add_to_cell(self, text: str, marker: str, boxes: list[dict]) -> None:
        if text:
            self.parts.append(f"{marker} {text}" if marker else text)
        self.parts += [box["text"] for box in boxes]

    def cell(self, nested: bool) -> None:
        """The end of a cell; that of a nested table is one more paragraph of the outer cell."""
        self._add_to_cell(*self._end_paragraph())
        if not nested:
            self.cells.append(" ".join(self.parts).replace("\n", " "))
            self.parts = []
            if len(self.cells) >= MAX_ROW_CELLS:
                self.row()

    def row(self) -> None:
        if self.parts:
            self.cell(nested=False)
        if self.cells:
            cells, self.cells = self.cells, []
            self._item("table_row", None, " | ".join(cells) if any(cells) else "")

    def _item(self, kind: str, level: int | None, text: str) -> None:
        if not text:
            return
        self.reader.count_item()
        item = {"kind": kind, "level": level, "text": text}
        if "\x02" in text:
            notes = self.reader.notes
            plain = NOTE_MARK.sub("", text)
            item["text"] = plain if kind == "table_row" else plain.rstrip()
            item["notes"] = [notes[int(number)] for number in NOTE_MARK.findall(text)]
            item["noted"] = NOTE_MARK.sub(lambda mark: "[{kind} {number}]".format(**notes[int(mark[1])]), text)
        self.items.append(item)

    def finish(self, state: _State) -> None:
        """What a writer left open at the end: a paragraph without its \\par, a row without its \\row."""
        if self.buffer.tell() or self.boxes:
            self.paragraph(state)
        self.row()

    def text(self) -> str:
        return "\n".join(item["text"] for item in self.items)


# --- reading ---------------------------------------------------------------------------


class _State:
    """What a group inherits from the one around it, and gives back when it ends."""

    __slots__ = (
        "sink", "codec", "fallback", "hidden", "deleted", "suppressed", "style", "outline", "table", "list_level",
        "in_shape", "skip_next", "sign", "on_close",
    )

    def __init__(self, sink: _Sink) -> None:
        self.sink = sink
        # The code page of the bytes that follow: a name, the table of a font of signs, or None
        # for the document's own.
        self.codec: str | dict | None = None
        self.fallback = 1  # \uc: how many characters after \uN stand for it in an old reader
        self.hidden = self.deleted = False
        self.suppressed = False  # \htmlrtf: not part of the HTML that is wrapped
        self.style, self.outline, self.table, self.list_level = 0, None, False, 0
        self.in_shape = False
        self._own()

    def _own(self) -> None:
        self.skip_next = False
        self.sign = ""  # the character of a SYMBOL field in this group
        self.on_close = None

    def inner(self) -> _State:
        state = _State.__new__(_State)
        for name in _State.__slots__[:11]:
            setattr(state, name, getattr(self, name))
        state._own()
        return state


class _Reader:
    def __init__(self, data: bytes) -> None:
        self.data = data
        self.body = _Flow(self)
        self.html: _Html | None = None
        self.fonts, self.styles = _Fonts(), _Styles()
        self.page_parts: dict[str, dict[str, None]] = {"headers": {}, "footers": {}}  # each text once, in order
        self.notes: list[dict] = []
        self.note_numbers = {"footnote": 0, "endnote": 0}
        self.state = _State(self.body)
        self.stack: list[_State] = []
        self.position = 0
        self.tokens = self.item_count = self.text_bytes = self.font_tables = 0
        self.codepage = "cp1252"
        self.default_font: int | None = None
        self.pending = bytearray()  # bytes not decoded yet: a character may take several
        self.to_skip = 0  # characters still to skip after a \uN
        self.high = 0  # the first half of a surrogate pair
        self.starred = False

    def run(self) -> None:
        data, token = self.data, TOKEN.match
        while match := token(data, self.position):
            self.position = match.end()
            self.count_token()
            kind = match.lastindex
            if kind == TEXT:
                self.text_bytes += match.end() - match.start()
                if self.text_bytes > MAX_TEXT_BYTES:
                    raise ValueError(f"RTF with more than {MAX_TEXT_BYTES:,} bytes of text; refusing to read it")
                raw = match[1]
                if b"\n" in raw or b"\r" in raw:
                    raw = raw.translate(None, b"\r\n")
                    if not raw:
                        continue
                self.starred = False
                self._bytes(raw)
            elif kind == HEX:
                self._bytes(bytes.fromhex(match[4].replace(b"\\'", b"").decode("ascii")))
            elif kind == BRACE:
                self._flush()
                self.to_skip = 0
                self.starred = False
                if match[5] == b"{":
                    self._open()
                elif self._close():
                    return
            elif kind == SYMBOL:
                self._symbol(match[6])
            else:
                self._word(match[2], int(match[3]) if kind == NUMBER else None)
        # The file ends before its groups do.
        self._flush()
        while not self._close():
            pass

    # Limits.

    def count_token(self) -> None:
        self.tokens += 1
        if self.tokens > MAX_TOKENS:
            raise ValueError(f"RTF with more than {MAX_TOKENS:,} control words and braces; refusing to read it")

    def count_item(self) -> None:
        self.item_count += 1
        if self.item_count > MAX_ITEMS:
            raise ValueError(f"RTF with more than {MAX_ITEMS:,} paragraphs; refusing to read it")

    # Groups.

    def _open(self) -> None:
        if self.state.skip_next:
            self.state.skip_next = False
            self._skip_group()
            return
        if len(self.stack) >= MAX_DEPTH:
            raise ValueError(f"RTF groups are nested more than {MAX_DEPTH:,} deep; refusing to read it")
        self.stack.append(self.state)
        self.state = self.state.inner()

    def _close(self) -> bool:
        """End the group; True when it was the document itself."""
        closed = self.state
        if closed.on_close is not None or len(self.stack) == 1:
            self._settle()
        if len(self.stack) > 1:
            self.state = self.stack.pop()
            if closed.on_close is not None:
                closed.on_close(closed)
            return False
        self.body.finish(closed)
        return True

    def _skip_group(self) -> None:
        """Move past the end of the group just opened, whatever it holds."""
        depth, data = 1, self.data
        while match := SKIP_TOKEN.search(data, self.position):
            self.position = match.end()
            self.count_token()
            if match[1]:
                self._skip_bytes(int(match[1]))
            elif match[2] == b"{":
                depth += 1
            elif match[2] == b"}":
                depth -= 1
                if not depth:
                    return
        self.position = len(data)

    def _skip_bytes(self, count: int) -> None:
        self.position = min(self.position + max(count, 0), len(self.data))

    def _drop_group(self) -> None:
        """Skip the rest of the group a skipped destination opened."""
        self._skip_group()
        self._close()

    # Text.

    def _bytes(self, raw: bytes) -> None:
        if self.to_skip:
            dropped = min(self.to_skip, len(raw))
            self.to_skip -= dropped
            raw = raw[dropped:]
        self.pending += raw

    def _flush(self) -> None:
        """Decode the bytes read so far; called before anything that may change how."""
        if not self.pending:
            return
        raw = self.pending.translate(None, CONTROL_BYTES)
        self.pending = bytearray()
        codec = self.state.codec
        if isinstance(codec, dict):
            self._write("".join(codec.get(byte, "\ufffd") for byte in raw))
        elif raw:
            self._write(bytes(raw).decode(codec or self.codepage, errors="replace"))

    def _write(self, text: str) -> None:
        state = self.state
        if self.high:
            text, self.high = "\ufffd" + text, 0  # the second half never came
        if not (state.hidden or state.deleted or state.suppressed):
            state.sink.write(text)

    def _settle(self) -> None:
        """A first half of a surrogate pair still waiting for its second gets none."""
        if self.high:
            self._write("")

    def _character(self, text: str) -> None:
        """A character written as a control word or symbol; it can be what a \\uN is replaced by."""
        if self.to_skip:
            self.to_skip -= 1
        else:
            self._write(text)

    def _unicode(self, number: int) -> None:
        self.to_skip = 0
        if -0x8000 <= number < 0:
            number += 0x10000  # a signed 16-bit number
        if 0xDC00 <= number <= 0xDFFF and self.high:
            text = chr(0x10000 + ((self.high - 0xD800) << 10) + number - 0xDC00)
            self.high = 0
            self._write(text)
        elif 0xD800 <= number <= 0xDBFF:
            self._settle()
            self.high = number
        elif not 0 <= number <= 0xFFFF or 0xDC00 <= number <= 0xDFFF:
            self._write("\ufffd")
        elif 0xF000 <= number <= 0xF0FF and isinstance(self.state.codec, dict):
            self._write(self.state.codec.get(number - 0xF000, "\ufffd"))
        elif 0x80 <= number < 0xA0:
            self._write(bytes([number]).decode("cp1252", errors="replace"))  # a Windows-1252 byte, not Unicode
        elif number >= 0x20 or number in (9, 10):
            self._write(chr(number))
        self.to_skip = max(self.state.fallback, 0)

    # Control symbols and words.

    def _symbol(self, symbol: bytes) -> None:
        self._flush()
        self.starred = symbol == b"*"
        if self.starred:
            return
        if symbol in b"\r\n":
            self.to_skip = 0
            self._settle()
            self.state.sink.paragraph(self.state)  # a line end with a backslash is a \par
        elif symbol in ESCAPED:
            self._character(ESCAPED[symbol])
        elif self.to_skip:
            self.to_skip -= 1

    def _word(self, word: bytes, number: int | None) -> None:
        self._flush()
        starred, self.starred = self.starred, False
        if word == b"u":
            if number is not None:
                self._unicode(number)
            return
        if word in CHARACTERS:
            self._character(CHARACTERS[word])
            return
        self.to_skip = 0
        if word in ENDS_TEXT or word in DESTINATIONS:
            self._settle()
        if word == b"bin":
            self._skip_bytes(number or 0)
            return
        # A destination is the first word of a group; the document's own group cannot be one.
        in_group = len(self.stack) > 1
        if word in SKIPPED and in_group:
            self._drop_group()
        elif word in DESTINATIONS:
            if in_group and not DESTINATIONS[word](self, word):
                self._drop_group()
        elif starred:
            if in_group:
                self._drop_group()
        elif word in WORDS:
            WORDS[word](self, number)

    # Destinations: each returns False when its group is to be skipped.

    def _flow(self, on_close, note: dict | None = None) -> bool:
        """Read this group as text of its own, given to `on_close` at its end."""
        if self.html is not None or self.state.hidden or self.state.deleted or not isinstance(self.state.sink, _Flow):
            return False
        flow, parent = _Flow(self), self.state.sink
        flow.note = note

        def close(state: _State) -> None:
            flow.finish(state)
            on_close(flow, parent)

        state = self.state
        state.sink, state.on_close = flow, close
        state.style, state.outline, state.table, state.list_level = 0, None, False, 0
        return True

    def _page_part(self, word: bytes) -> bool:
        found = self.page_parts["headers" if word.startswith(b"header") else "footers"]

        def close(flow: _Flow, _parent: _Flow) -> None:
            text = flow.text()
            if text:
                found[text] = None

        return self._flow(close)

    def _note(self, _word: bytes) -> bool:
        note = {"kind": "footnote", "number": 0, "text": ""}

        def close(flow: _Flow, parent: _Flow) -> None:
            self.note_numbers[note["kind"]] += 1
            note.update(number=self.note_numbers[note["kind"]], text=flow.text())
            self.count_item()
            self.notes.append(note)
            parent.write(f"\x02{len(self.notes) - 1}\x03")

        return self._flow(close, note)

    def _endnote(self, _number: int | None) -> None:
        if isinstance(self.state.sink, _Flow) and self.state.sink.note is not None:
            self.state.sink.note["kind"] = "endnote"

    def _marker(self, _word: bytes) -> bool:
        def close(flow: _Flow, parent: _Flow) -> None:
            marker = " ".join(flow.text().split())
            # "o" is a round bullet of the font Courier New.
            bullet = marker == "o" or not any(char.isalnum() for char in marker)
            parent.marker = "-" if marker and bullet else marker

        return self._flow(close)

    def _shape(self, _word: bytes) -> bool:
        if self.html is not None or not isinstance(self.state.sink, _Flow):
            return self.html is None and self.state.in_shape
        flow = self.state.sink
        self.state.in_shape = True
        self.state.sink = _Shape(flow)
        return True

    def _text_box(self, _word: bytes) -> bool:
        shape = self.state.sink
        if not self.state.in_shape or not isinstance(shape, _Shape):
            return False
        self.state.sink, self.state.in_shape = shape.flow, False
        return self._flow(lambda flow, parent: parent.boxes.extend(flow.items))

    def _instruction(self, _word: bytes) -> bool:
        if not isinstance(self.state.sink, _Flow):
            return False
        instruction = _Instruction()

        def close(_state: _State) -> None:
            self.state.sign = _symbol_field(instruction.text)

        self.state.sink, self.state.on_close = instruction, close
        return True

    def _field(self, _word: bytes) -> bool:
        flow = self.state.sink
        if isinstance(flow, _Flow):
            buffer, start = flow.buffer, flow.buffer.tell()

            def close(state: _State) -> None:
                # Word leaves the result of a SYMBOL field empty.
                if state.sign and flow.buffer is buffer and buffer.tell() == start:
                    self._write(state.sign)

            self.state.on_close = close
        return True

    def _font_table(self, _word: bytes) -> bool:
        self.font_tables += 1
        if self.font_tables > MAX_FONT_TABLES:
            return False

        def close(_state: _State) -> None:
            codec = self._font_codec(self.default_font)
            for state in (*self.stack, self.state):
                state.codec = codec

        self.state.sink, self.state.on_close = self.fonts, close
        self.state.codec = None
        return True

    def _style_sheet(self, _word: bytes) -> bool:
        self.state.sink = self.styles
        self.state.codec = None
        return True

    def _html_tag(self, _word: bytes) -> bool:
        if self.html is None:
            return False
        self.state.codec = None  # its bytes are in the document's code page, whatever the font
        return True

    def _unicode_pair(self, _word: bytes) -> bool:
        # {\upr{the text in a code page}{\*\ud{the same text in Unicode}}}
        self.state.skip_next = True
        return True

    # Words that change the state.

    def _font_codec(self, number: int | None) -> str | dict | None:
        return self.fonts.codec(number) if number is not None else None

    def _font(self, number: int | None) -> None:
        if self.state.sink is self.fonts:
            self.fonts.begin(number or 0)
        else:
            self.state.codec = self._font_codec(number or 0)

    def _charset(self, number: int | None) -> None:
        if self.state.sink is self.fonts and self.fonts.current:
            self.fonts.current["symbol"] = number == SYMBOL_CHARSET
            if number in CHARSETS:
                self.fonts.current["codec"] = codepage_name(CHARSETS[number])

    def _font_codepage(self, number: int | None) -> None:
        if self.state.sink is self.fonts and self.fonts.current and number:
            self.fonts.current["codec"] = codepage_name(number)

    def _style(self, number: int | None) -> None:
        if self.state.sink is self.styles:
            self.styles.begin(number or 0)
        else:
            self.state.style = number or 0

    def _outline(self, number: int | None) -> None:
        if self.state.sink is self.styles:
            self.styles.outline = number
        else:
            self.state.outline = number

    def _set_codepage(self, number: int | None) -> None:
        self.codepage = codepage_name(number or 0) or self.codepage

    def _set_default_font(self, number: int | None) -> None:
        self.default_font = number or 0

    def _fallback(self, number: int | None) -> None:
        self.state.fallback = 1 if number is None else number

    def _plain(self, _number: int | None) -> None:
        self.state.codec = self._font_codec(self.default_font)
        self.state.hidden = self.state.deleted = False

    def _paragraph_defaults(self, _number: int | None) -> None:
        state = self.state
        state.style, state.outline, state.table, state.list_level = 0, None, False, 0

    def _table_depth(self, number: int | None) -> None:
        self.state.table = bool(number)

    def _in_table(self, number: int | None) -> None:
        self.state.table = number != 0

    def _list_level(self, number: int | None) -> None:
        self.state.list_level = number or 0

    def _hide(self, number: int | None) -> None:
        # In wrapped HTML only \htmlrtf says what is left out.
        self.state.hidden = number != 0 and self.html is None

    def _delete(self, number: int | None) -> None:
        self.state.deleted = number != 0 and self.html is None

    def _suppress(self, number: int | None) -> None:
        self.state.suppressed = number != 0 and self.html is not None

    def _from_html(self, number: int | None) -> None:
        # Only in the document's header, before any text.
        if number != 0 and len(self.stack) == 1 and self.state.sink is self.body and not self.body.items:
            self.html = self.state.sink = _Html()

    def _end_paragraph(self, _number: int | None) -> None:
        if not self.state.suppressed:
            self.state.sink.paragraph(self.state)

    def _end_cell(self, _number: int | None) -> None:
        self.state.sink.cell(nested=False)

    def _end_nested_cell(self, _number: int | None) -> None:
        self.state.sink.cell(nested=True)

    def _end_row(self, _number: int | None) -> None:
        self.state.sink.row()


class _Shape(_Sink):
    """A drawing: only the text boxes in it are read, into the flow that holds the drawing."""

    def __init__(self, flow: _Flow) -> None:
        self.flow = flow


DESTINATIONS = {
    **dict.fromkeys(
        (b"header", b"headerl", b"headerr", b"headerf", b"footer", b"footerl", b"footerr", b"footerf"),
        _Reader._page_part,
    ),
    b"footnote": _Reader._note, b"listtext": _Reader._marker, b"pntext": _Reader._marker,
    b"shpinst": _Reader._shape, b"do": _Reader._shape, b"shptxt": _Reader._text_box, b"dptxbxtext": _Reader._text_box,
    b"field": _Reader._field, b"fldinst": _Reader._instruction, b"fonttbl": _Reader._font_table,
    b"stylesheet": _Reader._style_sheet, b"htmltag": _Reader._html_tag, b"upr": _Reader._unicode_pair,
    b"ud": lambda reader, word: True,
}
WORDS = {
    b"par": _Reader._end_paragraph, b"sect": _Reader._end_paragraph, b"cell": _Reader._end_cell,
    b"nestcell": _Reader._end_nested_cell, b"row": _Reader._end_row, b"pard": _Reader._paragraph_defaults,
    b"plain": _Reader._plain, b"f": _Reader._font, b"fcharset": _Reader._charset, b"cpg": _Reader._font_codepage,
    b"ansicpg": _Reader._set_codepage, b"deff": _Reader._set_default_font, b"uc": _Reader._fallback,
    b"s": _Reader._style, b"outlinelevel": _Reader._outline, b"ilvl": _Reader._list_level, b"intbl": _Reader._in_table,
    b"itap": _Reader._table_depth, b"v": _Reader._hide, b"deleted": _Reader._delete, b"ftnalt": _Reader._endnote,
    b"fromhtml": _Reader._from_html, b"htmlrtf": _Reader._suppress,
    b"mac": lambda reader, number: reader._set_codepage(10000), b"pc": lambda reader, number: reader._set_codepage(437),
    b"pca": lambda reader, number: reader._set_codepage(850),
}
# Words after which the second half of a surrogate pair cannot follow. Others may stand between the
# halves: LibreOffice writes \uc there.
ENDS_TEXT = {b"par", b"sect", b"cell", b"nestcell", b"row", b"v", b"deleted", b"htmlrtf"}


def sign_table(font: str) -> dict:
    """The characters of a font whose letters are signs, by code; empty for any other font."""
    name = font.strip().rstrip(";").strip().lower()
    return SYMBOL_FONT if name == "symbol" else WINGDINGS_FONT if name == "wingdings" else {}


def _symbol_field(instruction: str) -> str:
    """The character of a field such as `SYMBOL 163 \\f "Symbol"`, "" for any other field."""
    match = SYMBOL_FIELD.match(instruction)
    if not match:
        return ""
    code, switches = int(match.group(1), 0) if match.group(1)[:2] in ("0x", "0X") else int(match.group(1)), match.group(2)
    if re.search(r"\\u\b", switches):
        return chr(code) if 0x20 <= code <= 0xFFFF and not 0xD800 <= code <= 0xDFFF else ""
    if code > 0xFF:
        return ""
    font = FIELD_FONT.search(switches)
    if font and font.group(1).strip().lower().startswith(("symbol", "wingdings", "webdings")):
        return sign_table(font.group(1)).get(code, "\ufffd")
    return bytes([code]).decode("cp1252", errors="replace")


# --- compressed RTF ([MS-OXRTFCP]) ---------------------------------------------------------

PACKED, STORED = b"LZFu", b"MELA"
DICTIONARY_BYTES = 4096
# The text the compressor and the reader both start from, given by the specification.
DICTIONARY_START = (
    rb"{\rtf1\ansi\mac\deff0\deftab720{\fonttbl;}{\f0\fnil \froman \fswiss \fmodern \fscript \fdecor "
    rb"MS Sans SerifSymbolArialTimes New RomanCourier{\colortbl\red0\green0\blue0" + b"\r\n"
    rb"\par \pard\plain\f0\fs20\b\i\u\tab\tx"
)


def compressed_checksum(contents: bytes) -> int:
    """The CRC-32 of the specification: zlib's, without inverting the value first and last."""
    return zlib.crc32(contents, 0xFFFFFFFF) ^ 0xFFFFFFFF


def unpack_rtf(data: bytes) -> tuple[bytes, str | None]:
    """The RTF of a PidTagRtfCompressed property, and what is wrong with it, if anything.

    A stream that is cut short, or whose checksum does not match, still gives what it holds.
    The sizes its header states are not trusted.
    """
    if len(data) < 16:
        raise ValueError("not a compressed RTF stream: it is too short")
    size, _, kind, checksum = struct.unpack_from("<II4sI", data)
    if kind not in (PACKED, STORED):
        raise ValueError("not a compressed RTF stream: its type is unknown")
    contents = data[16:size + 4] if size >= 12 else data[16:]
    if kind == STORED:
        if len(contents) > MAX_UNPACKED_BYTES:
            raise ValueError(f"compressed RTF holds more than {MAX_UNPACKED_BYTES:,} bytes; refusing to read it")
        return contents, None
    text, complete = _unpack(contents)
    if not complete:
        return text, "it is cut short"
    if compressed_checksum(contents) != checksum:
        return text, "its checksum does not match"
    return text, None


def _unpack(contents: bytes) -> tuple[bytes, bool]:
    """(the unpacked bytes, whether the stream had its end mark)."""
    window = bytearray(DICTIONARY_START.ljust(DICTIONARY_BYTES, b"\0"))
    write = len(DICTIONARY_START)
    output = bytearray()
    position, end = 0, len(contents)
    while position < end:
        if len(output) > MAX_UNPACKED_BYTES:
            raise ValueError(f"compressed RTF unpacks to more than {MAX_UNPACKED_BYTES:,} bytes; refusing to read it")
        control = contents[position]
        position += 1
        for bit in range(8):
            if not control >> bit & 1:
                if position >= end:
                    return bytes(output), False
                byte = contents[position]
                position += 1
                output.append(byte)
                window[write] = byte
                write = (write + 1) % DICTIONARY_BYTES
                continue
            if position + 2 > end:
                return bytes(output), False
            reference = contents[position] << 8 | contents[position + 1]
            position += 2
            read = reference >> 4
            if read == write:
                return bytes(output), True
            # Byte by byte: the copy may run into the bytes it is writing.
            for _ in range((reference & 15) + 2):
                byte = window[read]
                output.append(byte)
                window[write] = byte
                read, write = (read + 1) % DICTIONARY_BYTES, (write + 1) % DICTIONARY_BYTES
    return bytes(output), False
