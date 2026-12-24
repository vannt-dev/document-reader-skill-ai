"""Text extraction for PDF, Word (.docx) and PowerPoint (.pptx) documents, and the
charts and SmartArt of Excel workbooks.

Read-only: nothing inside a document is executed, and no external link is followed.
PDF needs pypdf; Office files are read with the standard library only (openpyxl
reads the cells a workbook chart names when the chart keeps no copy of them).
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree

from graphics_text import frame_graphics, graphic_lines, picture_lines

W_URI = b"http://schemas.openxmlformats.org/wordprocessingml/2006/main"
# "Strict Open XML" documents use a different namespace for the same elements.
W_STRICT_URI = b"http://purl.oclc.org/ooxml/wordprocessingml/main"
W = "{" + W_URI.decode() + "}"
MC_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"
MC_ALTERNATE = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"
MC_CHOICE = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Choice"
S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
PIC = "{http://schemas.openxmlformats.org/drawingml/2006/picture}"
VML = "{urn:schemas-microsoft-com:vml}"
# Alt text that is only a picture's file name: some tools write that, and it says nothing.
PICTURE_FILE_NAME = re.compile(r"^[^\\/]*\.(?:png|jpe?g|gif|bmp|tiff?|emf|wmf|svg|webp)$", re.IGNORECASE)
PACKAGE_RELATIONSHIP = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
# Strict Open XML names the same elements under purl.oclc.org; map them back so
# one set of tag names reads both flavours.
STRICT_NAMESPACES = [
    (W_STRICT_URI, W_URI),
    (
        b"http://purl.oclc.org/ooxml/drawingml/main",
        b"http://schemas.openxmlformats.org/drawingml/2006/main",
    ),
    (
        b"http://purl.oclc.org/ooxml/presentationml/main",
        b"http://schemas.openxmlformats.org/presentationml/2006/main",
    ),
    (
        b"http://purl.oclc.org/ooxml/officeDocument/relationships",
        b"http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    ),
    (
        b"http://purl.oclc.org/ooxml/drawingml/chart",
        b"http://schemas.openxmlformats.org/drawingml/2006/chart",
    ),
    (
        b"http://purl.oclc.org/ooxml/drawingml/diagram",
        b"http://schemas.openxmlformats.org/drawingml/2006/diagram",
    ),
    (
        b"http://purl.oclc.org/ooxml/spreadsheetml/main",
        b"http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    ),
    (
        b"http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing",
        b"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    ),
    (
        b"http://purl.oclc.org/ooxml/drawingml/picture",
        b"http://schemas.openxmlformats.org/drawingml/2006/picture",
    ),
]
TITLE_PLACEHOLDERS = {"title", "ctrTitle"}
# A .docx part larger than this is refused rather than inflated into memory.
MAX_DOCX_PART_BYTES = 64 * 1024 * 1024
HEADING_NAME = re.compile(r"^heading\s*([1-9])$", re.IGNORECASE)
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
W15 = "{http://schemas.microsoft.com/office/word/2012/wordml}"
REVISION_TYPES = {
    f"{W}ins": "inserted", f"{W}del": "deleted", f"{W}moveTo": "moved_to", f"{W}moveFrom": "moved_from",
}
# Gone once every change is accepted.
REMOVED_REVISIONS = {"deleted", "moved_from"}
# A note's mark in the body; its text lives in word/footnotes.xml or word/endnotes.xml.
NOTE_REFERENCES = {f"{W}footnoteReference": "footnote", f"{W}endnoteReference": "endnote"}
NOTE_PARTS = {"footnote": "word/footnotes.xml", "endnote": "word/endnotes.xml"}
# Word's own notes that only draw the line above the notes of a page.
NOTE_SEPARATORS = {"separator", "continuationSeparator", "continuationNotice"}
CRITIC_MARKS = {
    "inserted": ("{++", "++}"), "moved_to": ("{++", "++}"),
    "deleted": ("{--", "--}"), "moved_from": ("{--", "--}"),
}


# --- PDF -------------------------------------------------------------------


def open_pdf(path: Path):
    try:
        from pypdf import PdfReader
    except ImportError as exc:
        raise RuntimeError("PDF reading requires pypdf: python -m pip install pypdf") from exc
    reader = PdfReader(str(path))
    if reader.is_encrypted:
        try:
            unlocked = reader.decrypt("")
        except Exception:  # noqa: BLE001 - any failure means we cannot read it
            unlocked = 0
        if not unlocked:
            raise ValueError("PDF is password-protected; remove the password and try again")
    return reader


def pdf_page_text(reader, number: int) -> str:
    """Text of a 1-based page; empty when the page has no text layer."""
    try:
        text = reader.pages[number - 1].extract_text() or ""
    except Exception:  # noqa: BLE001 - one broken page must not hide the others
        return ""
    return "\n".join(line.rstrip() for line in text.splitlines()).strip()


def pdf_bookmarks(reader, limit: int) -> tuple[list[dict], bool]:
    """Flattened outline entries as (items, truncated)."""
    items: list[dict] = []
    truncated = False

    def walk(entries, level: int) -> None:
        nonlocal truncated
        for entry in entries:
            if isinstance(entry, list):
                walk(entry, level + 1)
                continue
            if len(items) >= limit:
                truncated = True
                return
            try:
                page = reader.get_destination_page_number(entry) + 1
            except Exception:  # noqa: BLE001 - a dangling bookmark still has a title
                page = None
            items.append({"level": level, "title": str(entry.title).strip(), "page": page})

    try:
        walk(reader.outline, 1)
    except Exception:  # noqa: BLE001 - a damaged outline is not worth failing the document
        return [], False
    return items, truncated


# --- DOCX ------------------------------------------------------------------


def _read_part(archive: zipfile.ZipFile, name: str) -> bytes | None:
    try:
        info = archive.getinfo(name)
    except KeyError:
        return None
    if info.file_size > MAX_DOCX_PART_BYTES:
        raise ValueError(f"{name} is too large to read safely ({info.file_size} bytes)")
    data = archive.read(info)
    if b"<!DOCTYPE" in data or b"<!ENTITY" in data:
        raise ValueError(f"{name} declares a DTD, which Office documents never need; refusing to parse it")
    for strict, transitional in STRICT_NAMESPACES:
        data = data.replace(strict, transitional)
    return data


def _style_levels(styles_xml: bytes | None) -> dict[str, int]:
    """Map paragraph style ids to heading levels.

    Word stores built-in style names in English ("heading 1") whatever the
    interface language, while the style id is localised, so the name is the
    reliable key.
    """
    levels: dict[str, int] = {}
    if not styles_xml:
        return levels
    for style in ElementTree.fromstring(styles_xml).iter(f"{W}style"):
        style_id = style.get(f"{W}styleId")
        if not style_id:
            continue
        name = style.find(f"{W}name")
        label = (name.get(f"{W}val") if name is not None else "") or ""
        if match := HEADING_NAME.match(label.strip()):
            levels[style_id] = int(match.group(1))
        elif label.strip().lower() == "title":
            levels[style_id] = 1
        else:
            outline = style.find(f"{W}pPr/{W}outlineLvl")
            if outline is not None and (outline.get(f"{W}val") or "").isdigit():
                levels[style_id] = min(int(outline.get(f"{W}val")) + 1, 9)
    return levels


class _Ranges:
    """Comment ranges open while walking a document body; one can span paragraphs."""

    def __init__(self) -> None:
        # Per open range: the text kept once the changes are accepted, and the deleted text.
        self.open: dict[str, tuple[list[str], list[str]]] = {}
        self.anchors: dict[str, dict] = {}
        self.located: set[str] = set()
        # Footnotes and endnotes are numbered, each kind from 1, in the order the body cites them.
        self.note_numbers: dict[str, dict[str, int]] = {"footnote": {}, "endnote": {}}
        # The pictures of the body, by picture element (see _docx_pictures).
        self.pictures: dict = {}

    def note_number(self, kind: str, note_id: str) -> int:
        numbers = self.note_numbers[kind]
        return numbers.setdefault(note_id, len(numbers) + 1)

    def text(self, text: str, removed: bool = False) -> None:
        for kept, deleted in self.open.values():
            (deleted if removed else kept).append(text)

    def close(self, comment_id: str) -> None:
        if comment_id not in self.open:
            return
        kept, deleted = self.open.pop(comment_id)
        anchor = {"anchor": "".join(kept).strip()}
        # A range that holds only deleted text (a commented word later replaced with
        # tracking on) points at that text rather than at nothing.
        if not anchor["anchor"] and "".join(deleted).strip():
            anchor = {"anchor": "".join(deleted).strip(), "anchor_deleted": True}
        self.anchors[comment_id] = anchor


def _sign(node) -> str:
    """The character of a sign inserted from a font (`w:sym`), U+FFFD for one that is not known:
    a "≤" that goes missing changes what a rule says."""
    from rtf_text import sign_table

    font = node.get(f"{W}font") or ""
    try:
        code = int(node.get(f"{W}char") or "", 16)
    except ValueError:
        return "\ufffd"
    if 0xF000 <= code <= 0xF0FF:  # a code of the font itself, not a character
        return sign_table(font).get(code - 0xF000, "\ufffd")
    if code <= 0xFF and sign_table(font):
        return sign_table(font).get(code, "\ufffd")
    return chr(code) if 0x20 <= code <= 0xFFFF and not 0xD800 <= code <= 0xDFFF else "\ufffd"


def _read_paragraph(paragraph, ranges: _Ranges) -> dict:
    """A paragraph's text with every tracked change accepted, and what it holds besides.

    `marked` is the text with the changes written in as CriticMarkup ({++inserted++},
    {--deleted--}), `revisions` lists the changes, and `comments` holds the ids of the
    comments anchored here. `notes` lists the footnotes and endnotes cited here, and `noted`
    is the text with their marks, `[footnote 1]`, where the body cites them. `pictures` lists
    the pictures here that have alt text or text read with OCR.
    """
    current: list[str] = []
    noted: list[str] = []
    notes: list[dict] = []
    pictures: list[dict] = []
    segments: list[tuple[dict | None, list[str]]] = []
    revisions: list[dict] = []
    comments: list[str] = []

    def add(text: str, revision: dict | None) -> None:
        if revision is None or revision["type"] not in REMOVED_REVISIONS:
            current.append(text)
            noted.append(text)
            ranges.text(text)
        else:
            ranges.text(text, removed=True)
        if revision is not None:
            revision["parts"].append(text)
        if segments and segments[-1][0] is revision:
            segments[-1][1].append(text)
        else:
            segments.append((revision, [text]))

    def collect(node, revision: dict | None) -> None:
        for child in node:
            tag = child.tag
            # A text box is stored twice, as a drawing and as a legacy fallback; read it once.
            if tag == MC_FALLBACK:
                continue
            if tag == f"{W}t":
                add(child.text or "", revision)
            elif tag == f"{W}delText":
                if revision is not None and revision["type"] in REMOVED_REVISIONS:
                    add(child.text or "", revision)
            elif tag == f"{W}sym":
                add(_sign(child), revision)
            elif tag == f"{W}noBreakHyphen":
                add("-", revision)
            elif tag == f"{W}tab":
                add("\t", revision)
            elif tag in (f"{W}br", f"{W}cr"):
                add("\n", revision)
            elif tag in NOTE_REFERENCES:
                note_id = child.get(f"{W}id")
                if note_id is None or (revision is not None and revision["type"] in REMOVED_REVISIONS):
                    continue  # a note deleted with its mark is not shown
                kind = NOTE_REFERENCES[tag]
                number = ranges.note_number(kind, note_id)
                notes.append({"kind": kind, "id": note_id, "number": number})
                mark = f"[{kind} {number}]"
                noted.append(mark)
                if segments and segments[-1][0] is revision:
                    segments[-1][1].append(mark)
                else:
                    segments.append((revision, [mark]))
            elif tag in REVISION_TYPES:
                entry = {
                    "type": REVISION_TYPES[tag],
                    "author": child.get(f"{W}author"), "date": child.get(f"{W}date"), "parts": [],
                }
                revisions.append(entry)
                collect(child, entry)
            elif tag in (f"{W}commentRangeStart", f"{W}commentReference"):
                comment_id = child.get(f"{W}id")
                if comment_id is None:
                    continue
                if comment_id not in ranges.located:
                    ranges.located.add(comment_id)
                    comments.append(comment_id)
                if tag == f"{W}commentRangeStart":
                    ranges.open.setdefault(comment_id, ([], []))
            elif tag == f"{W}commentRangeEnd":
                ranges.close(child.get(f"{W}id") or "")
            elif child in ranges.pictures:
                picture = ranges.pictures[child]
                removed = revision is not None and revision["type"] in REMOVED_REVISIONS
                if not removed and picture_lines(picture):
                    pictures.append(picture)
            else:
                collect(child, revision)

    collect(paragraph, None)
    ranges.text("\n")
    result = {
        "text": "".join(current).strip(), "marked": "", "revisions": [], "comments": comments,
        "noted": "".join(noted).strip() if notes else "", "notes": notes, "pictures": pictures,
    }
    for entry in revisions:
        text = "".join(entry["parts"])
        if text.strip():
            result["revisions"].append({
                "type": entry["type"], "text": text,
                **{name: entry[name] for name in ("author", "date") if entry[name]},
            })
    if result["revisions"]:
        pieces = []
        for revision, texts in segments:
            text = "".join(texts)
            if revision is None:
                pieces.append(text)
            elif text.strip():
                opening, closing = CRITIC_MARKS[revision["type"]]
                pieces.append(f"{opening}{text}{closing}")
            elif revision["type"] not in REMOVED_REVISIONS:
                pieces.append(text)
        result["marked"] = "".join(pieces).strip()
    return result


def _paragraph_text(paragraph) -> str:
    return _read_paragraph(paragraph, _Ranges())["text"]


def _paragraph_level(paragraph, style_levels: dict[str, int]) -> int | None:
    properties = paragraph.find(f"{W}pPr")
    if properties is None:
        return None
    outline = properties.find(f"{W}outlineLvl")
    if outline is not None and (outline.get(f"{W}val") or "").isdigit():
        level = int(outline.get(f"{W}val")) + 1
        if level <= 9:
            return level
    style = properties.find(f"{W}pStyle")
    if style is None:
        return None
    style_id = style.get(f"{W}val") or ""
    if style_id in style_levels:
        return style_levels[style_id]
    if match := HEADING_NAME.match(style_id):
        return int(match.group(1))
    return None


def _graphic_items(graphic: dict):
    """A chart or SmartArt diagram as items: its first line a paragraph, a chart's table rows as rows."""
    for position, line in enumerate(graphic_lines(graphic)):
        row = graphic["kind"] == "chart" and position > 0
        yield {
            "kind": "table_row" if row else "paragraph", "level": None, "text": line,
            "marked": "", "revisions": [], "comments": [], "noted": "", "notes": [], "pictures": [],
        }


def _walk(container, style_levels: dict[str, int], ranges: _Ranges, graphics: dict | None = None):
    """Paragraphs and table rows in document order, empty ones too: an empty one
    can still hold a comment or a deletion. The charts and SmartArt of a paragraph
    (`graphics`, by paragraph element) follow it."""
    for child in container:
        if child.tag == f"{W}p":
            read = _read_paragraph(child, ranges)
            level = _paragraph_level(child, style_levels) if read["text"] else None
            yield {"kind": "heading" if level else "paragraph", "level": level, **read}
            for graphic in (graphics or {}).get(child, []):
                yield from _graphic_items(graphic)
        elif child.tag == f"{W}tbl":
            placed: set = set()  # a nested table's rows are rows of the outer one too
            for row in child.iter(f"{W}tr"):
                cells, marked, noted, revisions, comments, notes, pictures = [], [], [], [], [], [], []
                for cell in row.findall(f"{W}tc"):
                    reads = [_read_paragraph(p, ranges) for p in cell.iter(f"{W}p")]
                    cells.append(" ".join(read["text"] for read in reads if read["text"]).replace("\n", " "))
                    shown = (read["marked"] or read["noted"] or read["text"] for read in reads)
                    marked.append(" ".join(text for text in shown if text).replace("\n", " "))
                    with_notes = (read["noted"] or read["text"] for read in reads)
                    noted.append(" ".join(text for text in with_notes if text).replace("\n", " "))
                    for read in reads:
                        revisions += read["revisions"]
                        comments += read["comments"]
                        notes += read["notes"]
                        pictures += read["pictures"]
                yield {
                    "kind": "table_row", "level": None,
                    "text": " | ".join(cells) if any(cells) else "",
                    "marked": " | ".join(marked) if revisions else "",
                    "revisions": revisions, "comments": comments,
                    "noted": " | ".join(noted) if notes else "", "notes": notes, "pictures": pictures,
                }
                for paragraph in row.iter(f"{W}p"):
                    if paragraph in placed:
                        continue
                    placed.add(paragraph)
                    for graphic in (graphics or {}).get(paragraph, []):
                        yield from _graphic_items(graphic)
        elif child.tag == f"{W}sdt":
            content = child.find(f"{W}sdtContent")
            if content is not None:
                yield from _walk(content, style_levels, ranges, graphics)


def _comments(archive: zipfile.ZipFile) -> tuple[dict[str, dict], dict[str, str]]:
    """Comments by id, and the parent of each reply (from commentsExtended.xml)."""
    data = _read_part(archive, "word/comments.xml")
    if not data:
        return {}, {}
    comments: dict[str, dict] = {}
    by_paragraph: dict[str, str] = {}
    for node in ElementTree.fromstring(data).iter(f"{W}comment"):
        comment_id = node.get(f"{W}id")
        if comment_id is None:
            continue
        paragraphs = list(node.iter(f"{W}p"))
        texts = [_paragraph_text(paragraph) for paragraph in paragraphs]
        comments[comment_id] = {
            "id": comment_id,
            **{name: node.get(f"{W}{name}") for name in ("author", "date") if node.get(f"{W}{name}")},
            "text": "\n".join(text for text in texts if text),
        }
        # commentsExtended.xml names a comment by the paraId of its last paragraph.
        for paragraph in paragraphs:
            if paragraph.get(f"{W14}paraId"):
                by_paragraph[paragraph.get(f"{W14}paraId").upper()] = comment_id
    parents: dict[str, str] = {}
    extended = _read_part(archive, "word/commentsExtended.xml")
    for entry in ElementTree.fromstring(extended).iter(f"{W15}commentEx") if extended else ():
        comment_id = by_paragraph.get((entry.get(f"{W15}paraId") or "").upper())
        if comment_id is None:
            continue
        if entry.get(f"{W15}done") in ("1", "true"):
            comments[comment_id]["resolved"] = True
        parent = by_paragraph.get((entry.get(f"{W15}paraIdParent") or "").upper())
        if parent is not None and parent != comment_id:
            parents[comment_id] = parent
    return comments, parents


def _merge(target: dict, source: dict, before: bool) -> None:
    """Carry what an empty item holds onto a neighbour with text."""
    if source["marked"]:
        own = target["marked"] or target["text"]
        target["marked"] = f"{source['marked']}\n{own}" if before else f"{own}\n{source['marked']}"
    for name in ("revisions", "comments", "notes", "pictures"):
        target[name] = source[name] + target[name] if before else target[name] + source[name]


def _finish(item: dict, comments: dict[str, dict], parents: dict[str, str],
            anchors: dict[str, dict], note_texts: dict[tuple[str, str], str]) -> None:
    """Resolve comment ids into threads and note ids into their text; drop the annotation
    keys an item does not need."""
    noted, notes = item.pop("noted"), item.pop("notes")
    pictures = item.pop("pictures")
    if pictures:
        item["pictures"] = pictures
    if notes:
        item["notes"] = [
            {"kind": note["kind"], "number": note["number"], "text": note_texts.get((note["kind"], note["id"]), "")}
            for note in notes
        ]
        if noted:
            item["noted"] = noted
    threads = []
    for comment_id in item.pop("comments"):
        if comment_id not in comments or parents.get(comment_id) in comments:
            continue  # unknown, or a reply: replies sit under their parent
        thread = {**comments[comment_id], **anchors.get(comment_id, {"anchor": ""})}
        replies = [dict(comments[reply]) for reply, parent in parents.items()
                   if parent == comment_id and reply in comments]
        if replies:
            thread["replies"] = replies
        threads.append(thread)
    if threads:
        item["comments"] = threads
    marked = item.pop("marked")
    if item["revisions"]:
        item["marked"] = marked
    else:
        del item["revisions"]


def _part_text(root) -> str:
    """The text of a note, header or footer: its non-empty paragraphs and table rows."""
    return "\n".join(item["text"] for item in _walk(root, {}, _Ranges()) if item["text"])


def _note_texts(archive: zipfile.ZipFile) -> dict[tuple[str, str], str]:
    """The text of each footnote and endnote, by (kind, id)."""
    texts = {}
    for kind, part in NOTE_PARTS.items():
        data = _read_part(archive, part)
        if not data:
            continue
        for note in ElementTree.fromstring(data).iter(f"{W}{kind}"):
            if note.get(f"{W}type") in NOTE_SEPARATORS or note.get(f"{W}id") is None:
                continue
            texts[(kind, note.get(f"{W}id"))] = _part_text(note)
    return texts


def docx_headers_footers(path: Path) -> dict:
    """`headers` and `footers`: the text of each page header and footer of the document, once
    each (a first-page header that repeats the others is not listed again). Empty for a
    document with none, so a plain document gains no keys. An .odt keeps them in styles.xml."""
    if Path(path).suffix.lower() == ".odt":
        from office_formats import odt_headers_footers

        return odt_headers_footers(path)
    if Path(path).suffix.lower() == ".rtf":
        from rtf_text import rtf_headers_footers

        return rtf_headers_footers(Path(path))
    found: dict[str, list[str]] = {"headers": [], "footers": []}
    if not zipfile.is_zipfile(path):
        return {}  # an old .doc is not read for them: that would take a second conversion
    with zipfile.ZipFile(path) as archive:
        document = _read_part(archive, "word/document.xml")
        if not document or (b"headerReference" not in document and b"footerReference" not in document):
            return {}
        relationships = _relationships(archive, "word/document.xml")
        root = ElementTree.fromstring(document)
        for key, tag in (("headers", "headerReference"), ("footers", "footerReference")):
            for reference in root.iter(f"{W}{tag}"):
                target = relationships.get(reference.get(f"{R}id") or "", {}).get("target")
                data = _read_part(archive, target) if target else None
                text = _part_text(ElementTree.fromstring(data)) if data else ""
                if text and text not in found[key]:
                    found[key].append(text)
    return {key: texts for key, texts in found.items() if texts}


def _paragraph_graphics(archive: zipfile.ZipFile, body, document: bytes) -> dict:
    """The charts and SmartArt diagrams of each paragraph that holds any, by paragraph element."""
    if b"graphicData" not in document:
        return {}
    relationships = _relationships(archive, "word/document.xml")
    found = {}

    def visit(element) -> None:
        for child in element:
            if child.tag != f"{W}p":
                visit(child)
                continue
            # A paragraph inside this one (a text box) belongs to it: not visited on its own.
            graphics = frame_graphics(child, relationships, lambda name: _read_part(archive, name))
            if graphics:
                found[child] = graphics

    visit(body)
    return found


def _alt_text(element) -> str:
    """A picture's description, else its title, on one line; "" when it has neither, or when
    it is only the name of the picture's file."""
    if element is None:
        return ""
    text = " ".join((element.get("descr") or element.get("title") or "").split())
    return "" if PICTURE_FILE_NAME.match(text) else text


def _read_media(archive: zipfile.ZipFile, name: str) -> bytes | None:
    """A picture's bytes as stored: not checked or rewritten like an XML part."""
    try:
        info = archive.getinfo(name)
    except KeyError:
        return None
    if info.file_size > MAX_DOCX_PART_BYTES:
        return None  # too large to be worth reading
    return archive.read(info)


def _picture(
    number: int, alt: str, relationship_id: str | None, relationships: dict[str, dict],
    archive: zipfile.ZipFile, pictures,
) -> dict:
    """A picture's `number`, its `alt` text and, with a picture reader, the `text` read in it."""
    picture: dict = {"number": number}
    if alt:
        picture["alt"] = alt
    target = relationships.get(relationship_id or "")
    if pictures is not None and target is not None:
        data = _read_media(archive, target["target"])
        if data:
            text = pictures.text(data, f"picture {number} ({target['target']})")
            if text:
                picture["text"] = text
    return picture


def _docx_pictures(archive: zipfile.ZipFile, body, document: bytes, pictures) -> dict:
    """Every picture of the body by its element, numbered from 1 in document order.

    A picture is a DrawingML `pic:pic`, its alt text on the `wp:docPr` of its drawing, or an
    older VML `v:imagedata`, its alt text on the shape around it. The copy a drawing keeps for
    older versions (`mc:Fallback`) is not counted again.
    """
    if b"blip" not in document and b"imagedata" not in document:
        return {}
    relationships = _relationships(archive, "word/document.xml")
    found: dict = {}

    def visit(element, alt: str) -> None:
        for child in element:
            if child.tag == MC_FALLBACK:
                continue
            if child.tag in (f"{WP}inline", f"{WP}anchor"):
                visit(child, _alt_text(child.find(f"{WP}docPr")))
            elif child.tag == f"{PIC}pic":
                blip = child.find(f"{PIC}blipFill/{A}blip")
                found[child] = _picture(
                    len(found) + 1, alt or _alt_text(child.find(f"{PIC}nvPicPr/{PIC}cNvPr")),
                    blip.get(f"{R}embed") if blip is not None else None, relationships, archive, pictures,
                )
            elif child.tag == f"{VML}imagedata":
                own = " ".join((element.get("alt") or "").split())
                own = "" if PICTURE_FILE_NAME.match(own) else own
                found[child] = _picture(len(found) + 1, own, child.get(f"{R}id"), relationships, archive, pictures)
            else:
                visit(child, alt)

    visit(body, "")
    return found


def docx_items(path: Path, pictures=None) -> list[dict]:
    """Non-empty paragraphs, headings and table rows in document order.

    Each item carries a 1-based `index`, which is the citation unit for .docx.
    The text is the document with every tracked change accepted. A chart follows
    the paragraph that holds it, as a `Chart: title (type)` paragraph and its
    table rows; a SmartArt diagram as a `SmartArt:` paragraph and one a node.
    An item holding comments carries `comments`; one holding tracked changes carries `revisions`
    and `marked`, its text with the changes written in. One citing footnotes or endnotes carries
    `notes` (kind, number, text) and `noted`, its text with their marks. Other items carry none.

    An item holding pictures that have alt text, or text read by `pictures` (an
    ocr.PictureReader), carries `pictures` (number, alt, text). A picture never makes an item
    of its own: one alone in its paragraph goes to the item before it, so the paragraph
    numbers are the same with OCR or without.

    An .odt or .rtf file is read directly, a .doc file through a copy LibreOffice converts to
    .docx. Their pictures are not read.
    """
    suffix = Path(path).suffix.lower()
    if suffix == ".odt":
        from office_formats import odt_items

        return odt_items(path)
    if suffix == ".rtf":
        from rtf_text import rtf_items

        return rtf_items(Path(path))
    if suffix == ".doc":
        from office_formats import converted

        with converted(path) as copy:
            return docx_items(copy, pictures)
    try:
        archive = zipfile.ZipFile(path)
    except zipfile.BadZipFile as exc:
        raise ValueError(
            "Not a readable .docx file (legacy .doc and password-protected files are not supported)"
        ) from exc
    with archive:
        document = _read_part(archive, "word/document.xml")
        if document is None:
            raise ValueError("Not a Word document: word/document.xml is missing")
        style_levels = _style_levels(_read_part(archive, "word/styles.xml"))
        comments, parents = _comments(archive)
        note_texts = _note_texts(archive) if b"noteReference" in document else {}
        body = ElementTree.fromstring(document).find(f"{W}body")
        if body is None:
            return []
        graphics = _paragraph_graphics(archive, body, document)
        found_pictures = _docx_pictures(archive, body, document, pictures)
    ranges = _Ranges()
    ranges.pictures = found_pictures
    items: list[dict] = []
    # A paragraph or row that is empty once the changes are accepted (a deleted one)
    # gets no number; what it holds goes to the item before it, or the first item.
    leading: dict | None = None
    for item in _walk(body, style_levels, ranges, graphics):
        if item["text"]:
            if leading is not None:
                _merge(item, leading, before=True)
                leading = None
            items.append(item)
        elif item["revisions"] or item["comments"] or item["notes"] or item["pictures"]:
            if items:
                _merge(items[-1], item, before=False)
            elif leading is None:
                leading = item
            else:
                _merge(leading, item, before=False)
    if not items and leading is not None and leading["pictures"]:
        # A document of pictures only (pasted scans) keeps them, as one item without text.
        items.append(leading)
    for index, item in enumerate(items, 1):
        item["index"] = index
        _finish(item, comments, parents, ranges.anchors, note_texts)
    return items


def docx_annotations(items: list[dict]) -> dict:
    """The comments and tracked changes of a run of items, each with its paragraph number.

    Empty for items that hold none, so a plain document gains no keys.
    """
    result: dict = {}
    for name in ("comments", "revisions"):
        found = [{"paragraph": item["index"], **entry} for item in items for entry in item.get(name, [])]
        if found:
            result[name] = found
    return result


NO_COMMENT_STATE = (
    "This file does not record whether a comment is resolved or which comment a reply answers "
    "(no word/commentsExtended.xml: older Word, LibreOffice or a Google Docs export), "
    "so every comment is listed as its own open thread."
)


def docx_has_comment_state(path: Path) -> bool:
    """Whether the file records resolved comments and replies (word/commentsExtended.xml)."""
    if Path(path).suffix.lower() != ".docx":
        return False  # .odt and .rtf comments are not read; a .doc copy was not made to keep them
    with zipfile.ZipFile(path) as archive:
        return _read_part(archive, "word/commentsExtended.xml") is not None


def docx_threads(items: list[dict], unresolved_only: bool = False) -> dict:
    """The comment threads of a run of items, each saying whether it is resolved.

    A thread is resolved when its first comment is: a reply does not reopen or close it.
    The counts cover every thread of the items, also when only the open ones are listed.
    """
    threads = []
    for thread in docx_annotations(items).get("comments", []):
        replies = thread.pop("replies", [])
        thread = {**thread, "resolved": bool(thread.get("resolved"))}
        if replies:
            thread["replies"] = [
                {key: value for key, value in reply.items() if key != "resolved"} for reply in replies
            ]
        threads.append(thread)
    open_threads = [thread for thread in threads if not thread["resolved"]]
    return {
        "summary": f"{len(open_threads)} open of {len(threads)} thread{'' if len(threads) == 1 else 's'}",
        "thread_count": len(threads), "open_count": len(open_threads),
        "comments": open_threads if unresolved_only else threads,
    }


def docx_outline(items: list[dict]) -> list[dict]:
    return [
        {"level": item["level"], "title": item["text"], "paragraph": item["index"]}
        for item in items
        if item["kind"] == "heading"
    ]


def docx_sections(items: list[dict]) -> list[dict]:
    """Split items at headings, with a leading untitled section for any preamble."""
    headings = [item for item in items if item["kind"] == "heading"]
    sections = []
    first = headings[0]["index"] if headings else len(items) + 1
    if first > 1:
        sections.append({"title": None, "level": 0, "start": 1, "end": first - 1})
    for position, heading in enumerate(headings):
        end = headings[position + 1]["index"] - 1 if position + 1 < len(headings) else len(items)
        sections.append({
            "title": heading["text"],
            "level": heading["level"],
            "start": heading["index"],
            "end": end,
        })
    return sections


def docx_render(items: list[dict], show_changes: bool = False) -> str:
    """Plain text for a run of items; headings keep their level as Markdown hashes.

    `show_changes` writes tracked changes in, as {++inserted++} and {--deleted--}. A footnote
    or endnote shows as its mark, `[footnote 1]`, where the text cites it, and after the
    items, a blank line, then `Footnote 1: its text`, one line a note, in the order cited.
    A picture follows the item that holds it: `[picture 3: alt text]` and
    `[picture 3 text (OCR): text]`.
    """
    lines = []
    notes: dict[tuple[str, int], str] = {}
    for item in items:
        if show_changes and "marked" in item:
            text = item["marked"]
        else:
            text = item.get("noted") or item["text"]
        if item["kind"] == "heading":
            lines.append(f"{'#' * item['level']} {text}")
        elif text or not item.get("pictures"):
            lines.append(text)
        for picture in item.get("pictures", []):
            lines.extend(picture_lines(picture))
        for note in item.get("notes", []):
            notes.setdefault((note["kind"], note["number"]), note["text"])
    if notes:
        lines.append("")
        lines.extend(f"{kind.capitalize()} {number}: {text}" for (kind, number), text in notes.items())
    return "\n".join(lines)


# --- PPTX ------------------------------------------------------------------


def _relationships(archive: zipfile.ZipFile, part: str) -> dict[str, dict]:
    """Relationships of a package part, keyed by id, with targets as part names."""
    folder, _, name = part.rpartition("/")
    data = _read_part(archive, f"{folder}/_rels/{name}.rels")
    if data is None:
        return {}
    relationships = {}
    for node in ElementTree.fromstring(data).iter(PACKAGE_RELATIONSHIP):
        if node.get("TargetMode") == "External":
            continue
        target = node.get("Target") or ""
        # Targets are relative to the part's folder unless they start with "/".
        segments = [] if target.startswith("/") else folder.split("/")
        for segment in target.split("/"):
            if segment == "..":
                if segments:
                    segments.pop()
            elif segment and segment != ".":
                segments.append(segment)
        relationships[node.get("Id") or ""] = {
            "type": (node.get("Type") or "").rsplit("/", 1)[-1],
            "target": "/".join(segments),
        }
    return relationships


def _drawing_paragraphs(container) -> list[str]:
    """Text of each `a:p` under `container`, one string per non-empty paragraph."""
    paragraphs = []
    for paragraph in container.iter(f"{A}p"):
        parts = []
        for node in paragraph.iter():
            if node.tag == f"{A}t":
                parts.append(node.text or "")
            elif node.tag == f"{A}br":
                parts.append("\n")
        text = "".join(parts).strip()
        if text:
            paragraphs.append(text)
    return paragraphs


def _slide_content(root, graphics=None, pictures=None) -> tuple[str | None, list[str]]:
    """A slide's title and its other text, in the order shapes are stored.

    `graphics`, given a graphic frame, returns its charts and SmartArt diagrams;
    `pictures`, given a picture, returns its lines (see graphics_text.picture_lines).
    """
    title = None
    lines: list[str] = []
    tree = root.find(f"{P}cSld/{P}spTree")
    if tree is None:
        return None, lines

    def visit(container) -> None:
        nonlocal title
        for shape in container:
            if shape.tag == f"{P}sp":
                placeholder = shape.find(f"{P}nvSpPr/{P}nvPr/{P}ph")
                paragraphs = _drawing_paragraphs(shape)
                is_title = placeholder is not None and placeholder.get("type") in TITLE_PLACEHOLDERS
                if is_title and title is None and paragraphs:
                    title = " ".join(paragraphs).replace("\n", " ")
                else:
                    lines.extend(paragraphs)
            elif shape.tag == f"{P}graphicFrame":
                for row in shape.iter(f"{A}tr"):
                    cells = [
                        " ".join(_drawing_paragraphs(cell)).replace("\n", " ")
                        for cell in row.findall(f"{A}tc")
                    ]
                    if any(cells):
                        lines.append(" | ".join(cells))
                for graphic in graphics(shape) if graphics else ():
                    lines.extend(graphic_lines(graphic))
            elif shape.tag == f"{P}pic":
                lines.extend(pictures(shape) if pictures else ())
            elif shape.tag == f"{P}grpSp":
                visit(shape)
            elif shape.tag == MC_ALTERNATE:
                # A shape stored for newer versions (a chart of a newer type) and
                # again as a stand-in for older ones: read the first.
                choice = shape.find(MC_CHOICE)
                if choice is not None:
                    visit(choice)

    visit(tree)
    return title, lines


def _notes_text(root) -> list[str]:
    """Speaker notes, without the slide-number and slide-image placeholders."""
    lines: list[str] = []
    for shape in root.iter(f"{P}sp"):
        placeholder = shape.find(f"{P}nvSpPr/{P}nvPr/{P}ph")
        if placeholder is not None and placeholder.get("type") == "body":
            lines.extend(_drawing_paragraphs(shape))
    return lines


def pptx_slides(path: Path, pictures=None) -> list[dict]:
    """Slides in presentation order.

    Each slide carries a 1-based `slide` number (the citation unit for .pptx),
    its `title` (None when it has no title placeholder), the `lines` of its
    other text with table rows as `cell | cell`, and its speaker `notes`. A chart
    is a `Chart: title (type)` line and its data as rows (categories, then a
    column a series); a SmartArt diagram a `SmartArt:` line and one a node.
    A picture is numbered from 1 across the deck and shows, where it sits, as
    `[picture 3: alt text]` and, with `pictures` (an ocr.PictureReader),
    `[picture 3 text (OCR): text]`.

    An .odp file is read directly, a .ppt file through a copy LibreOffice converts to .pptx.
    Their pictures are not read.
    """
    suffix = Path(path).suffix.lower()
    if suffix == ".odp":
        from office_formats import odp_slides

        return odp_slides(path)
    if suffix == ".ppt":
        from office_formats import converted

        with converted(path) as copy:
            return pptx_slides(copy, pictures)
    try:
        archive = zipfile.ZipFile(path)
    except zipfile.BadZipFile as exc:
        raise ValueError(
            "Not a readable .pptx file (legacy .ppt and password-protected files are not supported)"
        ) from exc
    with archive:
        presentation = _read_part(archive, "ppt/presentation.xml")
        if presentation is None:
            raise ValueError("Not a PowerPoint presentation: ppt/presentation.xml is missing")
        relationships = _relationships(archive, "ppt/presentation.xml")
        slides = []
        numbered = 0
        entries = ElementTree.fromstring(presentation).iter(f"{P}sldId")
        for number, entry in enumerate(entries, 1):
            relationship = relationships.get(entry.get(f"{R}id") or "")
            data = _read_part(archive, relationship["target"]) if relationship else None
            if data is None:
                # Keep the numbering of the deck: a slide whose part is missing
                # is skipped, not renumbered away.
                continue
            linked_parts = _relationships(archive, relationship["target"])

            def graphics(frame, linked_parts=linked_parts):
                return frame_graphics(frame, linked_parts, lambda name: _read_part(archive, name))

            def picture(shape, linked_parts=linked_parts) -> list[str]:
                nonlocal numbered
                numbered += 1
                blip = shape.find(f"{P}blipFill/{A}blip")
                return picture_lines(_picture(
                    numbered, _alt_text(shape.find(f"{P}nvPicPr/{P}cNvPr")),
                    blip.get(f"{R}embed") if blip is not None else None, linked_parts, archive, pictures,
                ))

            title, lines = _slide_content(ElementTree.fromstring(data), graphics, picture)
            notes: list[str] = []
            for linked in linked_parts.values():
                if linked["type"] == "notesSlide":
                    notes_data = _read_part(archive, linked["target"])
                    if notes_data is not None:
                        notes = _notes_text(ElementTree.fromstring(notes_data))
            slides.append({"slide": number, "title": title, "lines": lines, "notes": notes})
    return slides


def pptx_render(slide: dict, include_notes: bool = True) -> str:
    """Plain text of one slide: the title as a heading, then its text and notes."""
    lines = []
    if slide["title"]:
        lines.append(f"# {slide['title']}")
    lines.extend(slide["lines"])
    if include_notes and slide["notes"]:
        lines.append("Notes:")
        lines.extend(slide["notes"])
    return "\n".join(lines)


# --- XLSX charts and SmartArt ------------------------------------------------

CELL_RANGE = re.compile(
    r"\s*(?:'((?:[^']|'')+)'|([^'!]+))!\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?\s*"
)
# Cells read for one series when a chart keeps no copy of its data.
MAX_RESOLVED_CELLS = 10000


class _Cells:
    """Reads the cells a chart names (`'Sales'!$B$2:$B$5`), opening the workbook only when asked.

    Values are those saved in the file: a formula cell gives its last calculated
    value, or nothing when the file was never calculated.
    """

    def __init__(self, path: Path):
        self.path = path
        self.workbook = None

    def __call__(self, formula: str) -> list:
        match = CELL_RANGE.fullmatch(formula)
        if match is None:
            return []  # a union of ranges, a name or a constant: not read
        sheet = match[1].replace("''", "'") if match[1] else match[2].strip()
        if self.workbook is None:
            from openpyxl import load_workbook

            self.workbook = load_workbook(self.path, read_only=True, data_only=True, keep_links=False)
        if sheet not in self.workbook.sheetnames:
            return []
        from openpyxl.utils.cell import column_index_from_string

        first_col = column_index_from_string(match[3].upper())
        last_col = column_index_from_string((match[5] or match[3]).upper())
        first_row, last_row = int(match[4]), int(match[6] or match[4])
        if (last_row - first_row + 1) * (last_col - first_col + 1) > MAX_RESOLVED_CELLS:
            last_row = first_row + MAX_RESOLVED_CELLS // (last_col - first_col + 1) - 1
        values = []
        for row in self.workbook[sheet].iter_rows(
            min_row=first_row, max_row=last_row, min_col=first_col, max_col=last_col, values_only=True,
        ):
            values.extend(row)
        return values

    def close(self) -> None:
        if self.workbook is not None:
            self.workbook.close()


def xlsx_graphics(path: Path) -> dict[str, list[dict]]:
    """The charts and SmartArt diagrams of each sheet that has any, by sheet name, in workbook order.

    A chart is `title`, `chart_type` and `tables` of `headers` and `rows` (see
    graphics_text.chart_data); a chart sheet is listed under its own name. Values
    are the copy the chart keeps; when it keeps none, the cells it names are read.
    """
    try:
        archive = zipfile.ZipFile(path)
    except zipfile.BadZipFile as exc:
        raise ValueError("Not a readable .xlsx file (password-protected files are not supported)") from exc
    cells = _Cells(path)
    found: dict[str, list[dict]] = {}
    try:
        with archive:
            workbook = _read_part(archive, "xl/workbook.xml")
            if workbook is None:
                return {}
            sheets = _relationships(archive, "xl/workbook.xml")
            for entry in ElementTree.fromstring(workbook).iter(f"{S}sheet"):
                sheet = sheets.get(entry.get(f"{R}id") or "")
                if sheet is None:
                    continue
                graphics = []
                for linked in _relationships(archive, sheet["target"]).values():
                    if linked["type"] != "drawing":
                        continue
                    drawing = _read_part(archive, linked["target"])
                    if drawing is None:
                        continue
                    graphics += frame_graphics(
                        ElementTree.fromstring(drawing), _relationships(archive, linked["target"]),
                        lambda name: _read_part(archive, name), cells,
                    )
                if graphics:
                    found[entry.get("name") or ""] = graphics
    finally:
        cells.close()
    return found
