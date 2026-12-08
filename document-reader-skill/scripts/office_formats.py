"""OpenDocument (.odt, .ods, .odp) and old binary Office (.doc, .xls, .ppt, .vsd) documents.

OpenDocument files are zip archives of XML and are read here with the standard library, into
the same shapes as their Office Open XML counterparts: Word-like items for .odt, slides for
.odp, and for .ods a workbook with the small part of openpyxl's read-only interface the
readers use. Old binary files are converted by LibreOffice (`soffice --headless`) into a
temporary folder that is removed when the reading ends; without LibreOffice they cannot be read.
"""

from __future__ import annotations

import os
import shutil
import signal
import subprocess
import sys
import tempfile
import time
import warnings
import zipfile
from contextlib import contextmanager
from pathlib import Path
from xml.etree import ElementTree

OFFICE = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
TEXT = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"
TABLE = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
DRAW = "{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}"
PRESENTATION = "{urn:oasis:names:tc:opendocument:xmlns:presentation:1.0}"
SVG = "{urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0}"
STYLE = "{urn:oasis:names:tc:opendocument:xmlns:style:1.0}"

# What an old binary file is converted to, and its OpenDocument sibling, for messages.
LEGACY_TARGETS = {".doc": (".docx", ".odt"), ".xls": (".xlsx", ".ods"), ".ppt": (".pptx", ".odp")}
# LibreOffice reads old Visio files but cannot write .vsdx: they become OpenDocument drawings.
CONVERTED_TO = {".vsd": ".odg"}
SPREADSHEET_SUFFIXES = {".xlsx", ".xlsm", ".ods", ".xls"}
CONVERT_TIMEOUT_SECONDS = 180
MAX_CONTENT_BYTES = 64 * 1024 * 1024
# Bounds for a sheet whose cells repeat: Excel's own size, and a ceiling on the cells kept.
MAX_ROWS = 1_048_576
MAX_COLUMNS = 16_384
MAX_CELLS = 10_000_000
# A few bytes of XML can ask for a lot of text: `<text:s text:c="2000000000"/>` is two billion
# spaces, a table cell can repeat across 16,384 columns. One run of spaces is cut at MAX_SPACES,
# and a document may add at most MAX_REPEATED_CHARS characters by such repeats in all.
MAX_SPACES = 1000
MAX_REPEATED_CHARS = 32 * 1024 * 1024
CELLS = {f"{TABLE}table-cell", f"{TABLE}covered-table-cell"}
# Elements that group the rows of a table; a row's cells are not looked into (nested tables).
ROW_GROUPS = {f"{TABLE}table-header-rows", f"{TABLE}table-rows", f"{TABLE}table-row-group"}

# Not text of the document: comments, tracked deletions, footnotes, a table of contents
# (it repeats the headings), and the titles and descriptions of pictures.
SKIPPED = {
    f"{OFFICE}annotation", f"{OFFICE}annotation-end", f"{TEXT}tracked-changes", f"{TEXT}note",
    f"{TEXT}table-of-content", f"{SVG}title", f"{SVG}desc",
}


# --- LibreOffice conversion --------------------------------------------------


def _install_places() -> list[Path]:
    """Where LibreOffice installs itself when it is not on PATH."""
    if sys.platform == "win32":
        return [
            Path(os.environ[variable]) / "LibreOffice" / "program" / "soffice.exe"
            for variable in ("ProgramFiles", "ProgramFiles(x86)") if os.environ.get(variable)
        ]
    if sys.platform == "darwin":
        return [Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")]
    return [Path("/usr/lib/libreoffice/program/soffice"), Path("/opt/libreoffice/program/soffice")]


def find_soffice() -> str | None:
    """The LibreOffice program: `soffice` or `libreoffice` on PATH, else its usual install place.

    Only the absolute folders on PATH are searched, never the current folder: `shutil.which`
    looks there first on Windows, and a `soffice.bat` placed among the documents would run.
    On Windows only `.exe` and `.com` programs are taken.
    """
    here = Path.cwd().resolve()
    folders = []
    for entry in os.environ.get("PATH", "").split(os.pathsep):
        entry = entry.strip().strip('"')
        if not entry or not os.path.isabs(entry):
            continue
        try:
            if Path(entry).resolve() == here:
                continue
        except OSError:
            continue
        folders.append(Path(entry))
    extensions = (".exe", ".com") if sys.platform == "win32" else ("",)
    for name in ("soffice", "libreoffice"):
        for folder in folders:
            for extension in extensions:
                candidate = folder / f"{name}{extension}"
                if candidate.is_file() and os.access(candidate, os.X_OK):
                    return str(candidate)
    return next((str(place) for place in _install_places() if place.is_file()), None)


def missing_soffice_message(suffix: str) -> str:
    if suffix == ".vsd":
        return (
            "Reading an old .vsd file needs LibreOffice, which was not found. Install LibreOffice "
            "(https://www.libreoffice.org) so that `soffice` is on PATH, or open the file in Visio "
            "and save it as .vsdx, then read that file."
        )
    target, sibling = LEGACY_TARGETS[suffix]
    return (
        f"Reading an old {suffix} file needs LibreOffice, which was not found. Install LibreOffice "
        f"(https://www.libreoffice.org) so that `soffice` is on PATH, or open the file in Office or "
        f"LibreOffice and save it as {target} (or {sibling}), then read that file."
    )


@contextmanager
def converted(path: Path):
    """The path of `path` (.doc, .xls, .ppt or .vsd) converted to .docx, .xlsx, .pptx or .odg.

    The copy lives in a temporary folder, with LibreOffice's own profile, removed when the
    `with` block ends, whatever happens: read and close the copy inside the block.
    """
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix not in LEGACY_TARGETS and suffix not in CONVERTED_TO:
        raise ValueError(f"Not an old Office file: {path.name}")
    soffice = find_soffice()
    if soffice is None:
        raise ValueError(missing_soffice_message(suffix))
    target = CONVERTED_TO.get(suffix) or LEGACY_TARGETS[suffix][0]
    # What the user is told to save the file as when the conversion fails.
    save_as = ".vsdx" if suffix == ".vsd" else target
    folder = Path(tempfile.mkdtemp(prefix="document-reader-"))
    try:
        # A copy with a plain name: LibreOffice names its output after its input, and a
        # profile of its own lets it run while the user has LibreOffice open.
        source = folder / f"source{suffix}"
        shutil.copyfile(path, source)
        output = folder / "out"
        command = [
            soffice, f"-env:UserInstallation={(folder / 'profile').as_uri()}", "--headless",
            "--norestore", "--nolockcheck", "--convert-to", target.lstrip("."), "--outdir", str(output), str(source),
        ]
        log = folder / "soffice.log"
        try:
            _run_soffice(command, log, CONVERT_TIMEOUT_SECONDS)
        except subprocess.TimeoutExpired as exc:
            raise ValueError(
                f"LibreOffice did not convert {path.name} within {CONVERT_TIMEOUT_SECONDS} seconds"
            ) from exc
        result = output / f"source{target}"
        if not result.is_file():
            detail = (log.read_bytes() if log.is_file() else b"").decode("utf-8", errors="replace").strip()
            raise ValueError(
                f"LibreOffice could not convert {path.name} to {target}"
                + (f": {detail[:300]}" if detail else "")
                + f"; open it in {'Visio' if suffix == '.vsd' else 'Office or LibreOffice'} and save it as {save_as}."
            )
        yield result
    finally:
        _remove(folder)


def _run_soffice(command: list[str], log: Path, timeout: float) -> int:
    """Run LibreOffice, its output going to `log`, and return its exit code.

    `soffice` starts `soffice.bin` and may exit before it: when the time is up the whole tree
    is killed, not only the first program, and nothing waits on a pipe the tree still holds.
    Raises subprocess.TimeoutExpired after the kill.
    """
    group = {} if sys.platform == "win32" else {"start_new_session": True}
    with open(log, "wb") as output:
        process = subprocess.Popen(command, stdin=subprocess.DEVNULL, stdout=output, stderr=subprocess.STDOUT, **group)
        try:
            return process.wait(timeout=timeout)
        except subprocess.TimeoutExpired:
            _kill_tree(process)
            raise


def _kill_tree(process: subprocess.Popen) -> None:
    """Kill a program and every program it started, then wait a little for it to end."""
    if sys.platform == "win32":
        # By its full path: a bare name is looked up in the current folder first.
        taskkill = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "taskkill.exe"
        try:
            subprocess.run(
                [str(taskkill), "/F", "/T", "/PID", str(process.pid)], stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=30, check=False,
            )
        except (OSError, subprocess.TimeoutExpired):
            pass
    else:
        try:
            os.killpg(process.pid, signal.SIGKILL)
        except OSError:
            pass
    process.kill()
    try:
        process.wait(timeout=10)
    except subprocess.TimeoutExpired:
        pass


def _remove(folder: Path) -> None:
    """Remove the temporary folder. LibreOffice can hold its profile for a moment after it
    exits (on Windows the files cannot be deleted then), so try a few times; if it still
    cannot be removed, warn and leave it rather than hide the reading's own result or error."""
    for attempt in range(10):
        try:
            shutil.rmtree(folder)
            return
        except FileNotFoundError:
            return
        except OSError as exc:
            if attempt == 9:
                warnings.warn(f"Could not remove the temporary folder {folder}: {exc}", RuntimeWarning, stacklevel=2)
                return
            time.sleep(0.5)


# --- OpenDocument text --------------------------------------------------------


def _part(path: Path, name: str) -> bytes | None:
    """A part of an OpenDocument file, None when it has none."""
    try:
        with zipfile.ZipFile(path) as archive:
            try:
                info = archive.getinfo(name)
            except KeyError:
                return None
            if info.file_size > MAX_CONTENT_BYTES:
                raise ValueError(f"{name} is larger than {MAX_CONTENT_BYTES // (1024 * 1024)} MB")
            data = archive.read(info)
    except zipfile.BadZipFile:
        return None
    if b"<!DOCTYPE" in data or b"<!ENTITY" in data:
        raise ValueError(f"{name} declares a DTD; refusing to read it")
    return data


def _content(path: Path, kind: str):
    """The parsed content.xml of an OpenDocument file."""
    try:
        archive = zipfile.ZipFile(path)
    except zipfile.BadZipFile as exc:
        raise ValueError(f"Not a readable OpenDocument {kind} (password-protected files are not supported)") from exc
    with archive:
        try:
            info = archive.getinfo("content.xml")
        except KeyError as exc:
            raise ValueError(f"Not an OpenDocument {kind}: content.xml is missing") from exc
        if info.file_size > MAX_CONTENT_BYTES:
            raise ValueError(f"content.xml is larger than {MAX_CONTENT_BYTES // (1024 * 1024)} MB")
        data = archive.read(info)
    if b"<!DOCTYPE" in data or b"<!ENTITY" in data:
        raise ValueError("content.xml declares a DTD; refusing to read it")
    body = ElementTree.fromstring(data).find(f"{OFFICE}body")
    if body is None:
        raise ValueError(f"Not an OpenDocument {kind}: content.xml has no body")
    return body


class _Budget:
    """The characters a document may still add by repeating spaces or table cells."""

    def __init__(self):
        self.left = MAX_REPEATED_CHARS

    def spend(self, count: int) -> None:
        self.left -= count
        if self.left < 0:
            raise ValueError(
                f"content.xml repeats spaces or table cells into more than {MAX_REPEATED_CHARS:,} "
                "characters; refusing to read it"
            )


def _count(element, name: str, cap: int) -> int:
    """A count attribute (a repeat, a number of spaces, a level): 1 when it is missing or not a
    whole number, and never more than `cap`."""
    try:
        value = int(element.get(name) or 1)
    except ValueError:
        return 1
    return max(1, min(value, cap))


def _rows(table):
    """The rows of a table, also those inside header and row groups, not those of a nested table."""
    for child in table:
        if child.tag == f"{TABLE}table-row":
            yield child
        elif child.tag in ROW_GROUPS:
            yield from _rows(child)


class _Notes:
    """The footnotes and endnotes cited while reading a text document, each kind numbered
    from 1 in the order cited, like Word's."""

    def __init__(self, budget: _Budget):
        self.budget = budget
        self.numbers: dict[str, int] = {"footnote": 0, "endnote": 0}

    def cite(self, note) -> dict:
        kind = "endnote" if note.get(f"{TEXT}note-class") == "endnote" else "footnote"
        self.numbers[kind] += 1
        body = note.find(f"{TEXT}note-body")
        text = "\n".join(entry[2] for entry in _blocks(body, self.budget)) if body is not None else ""
        return {"kind": kind, "number": self.numbers[kind], "text": text}


def _odf_texts(element, budget: _Budget, notes: _Notes | None = None) -> tuple[str, str, list[dict]]:
    """(text, noted, cited): the text of a paragraph or heading, spaces, tabs and line breaks as
    written, without comments, deleted text or footnotes; with `notes`, also the text with a
    mark, `[footnote 1]`, where each note is cited, and the notes cited."""
    parts: list[str] = []
    noted: list[str] = []
    cited: list[dict] = []

    def add(text: str) -> None:
        parts.append(text)
        noted.append(text)

    def visit(node) -> None:
        if node.text:
            add(node.text)
        for child in node:
            if child.tag == f"{TEXT}s":
                spaces = _count(child, f"{TEXT}c", MAX_SPACES)
                budget.spend(spaces - 1)
                add(" " * spaces)
            elif child.tag == f"{TEXT}tab":
                add("\t")
            elif child.tag == f"{TEXT}line-break":
                add("\n")
            elif child.tag == f"{TEXT}note" and notes is not None:
                note = notes.cite(child)
                cited.append(note)
                noted.append(f"[{note['kind']} {note['number']}]")
            elif child.tag not in SKIPPED:
                visit(child)
            if child.tail:
                add(child.tail)

    visit(element)
    return "".join(parts).strip(), "".join(noted).strip() if cited else "", cited


def odf_text(element, budget: _Budget) -> str:
    """The text of a paragraph or heading, without comments, deleted text or footnotes."""
    return _odf_texts(element, budget)[0]


def _cell_text(cell, budget: _Budget, notes: _Notes | None = None) -> tuple[str, str, list[dict]]:
    """(text, noted, cited) of a table cell, its paragraphs on one line."""
    blocks = list(_blocks(cell, budget, notes))
    cited = [note for block in blocks for note in block[4]]
    text = " ".join(block[2] for block in blocks).replace("\n", " ")
    noted = " ".join(block[3] or block[2] for block in blocks).replace("\n", " ") if cited else ""
    return text, noted, cited


def _table_rows(table, budget: _Budget, notes: _Notes | None = None) -> list[tuple[str, str, list[dict]]]:
    """A text table's rows as (`cell | cell`, the same with note marks, the notes cited),
    without the empty cells that end a row.

    A row repeated (number-rows-repeated) is shown once; a cell repeated across columns is shown
    as often as it repeats, up to MAX_COLUMNS in a row, its copies counted against `budget`.
    """
    rows = []
    for row in _rows(table):
        cells: list[str] = []
        marked: list[str] = []
        cited: list[dict] = []
        column = 0
        for cell in row:
            if cell.tag not in CELLS:
                continue
            if column >= MAX_COLUMNS:
                break
            repeat = min(_count(cell, f"{TABLE}number-columns-repeated", MAX_COLUMNS), MAX_COLUMNS - column)
            column += repeat
            text, noted, cell_notes = _cell_text(cell, budget, notes)
            cited += cell_notes
            if text:
                budget.spend((len(text) + 3) * (repeat - 1))
                cells.extend([text] * repeat)
                marked.extend([noted or text] * repeat)
            else:
                cells.append(text)
                marked.append(noted)
        while cells and not cells[-1]:
            cells.pop()
            marked.pop()
        if cells:
            rows.append((" | ".join(cells), " | ".join(marked) if cited else "", cited))
    return rows


def _blocks(container, budget: _Budget, notes: _Notes | None = None):
    """(kind, level, text, noted, cited) for the headings, paragraphs and table rows under
    `container`; `noted` and `cited` stay empty unless `notes` is given."""
    for child in container:
        if child.tag == f"{TEXT}h":
            text, noted, cited = _odf_texts(child, budget, notes)
            if text:
                yield "heading", _count(child, f"{TEXT}outline-level", 9), text, noted, cited
        elif child.tag == f"{TEXT}p":
            text, noted, cited = _odf_texts(child, budget, notes)
            if text:
                yield "paragraph", None, text, noted, cited
        elif child.tag == f"{TABLE}table":
            for row, noted, cited in _table_rows(child, budget, notes):
                yield "table_row", None, row, noted, cited
        elif child.tag in SKIPPED:
            continue
        else:  # lists, list items, sections and the like hold paragraphs
            yield from _blocks(child, budget, notes)


def odt_items(path: Path) -> list[dict]:
    """Like doc_text.docx_items: non-empty paragraphs, headings and table rows, numbered from 1.

    The text is what the document shows: comments and tracked deletions are left out. An item
    citing footnotes or endnotes carries `notes` (kind, number, text) and `noted`, its text with
    their marks, as in docx_items.
    """
    body = _content(path, "text document (.odt)")
    text = body.find(f"{OFFICE}text")
    if text is None:
        raise ValueError("Not an OpenDocument text document: no office:text in content.xml")
    budget = _Budget()
    items = []
    for index, (kind, level, value, noted, cited) in enumerate(_blocks(text, budget, _Notes(budget)), 1):
        item = {"kind": kind, "level": level, "text": value, "index": index}
        if cited:
            item["notes"] = cited
            if noted:
                item["noted"] = noted
        items.append(item)
    return items


def odt_headers_footers(path: Path) -> dict:
    """Like doc_text.docx_headers_footers: the text of each page header and footer, once each,
    from the master pages in styles.xml."""
    found: dict[str, list[str]] = {"headers": [], "footers": []}
    data = _part(path, "styles.xml")
    if data is None:
        return {}
    budget = _Budget()
    root = ElementTree.fromstring(data)
    for page in root.iter(f"{STYLE}master-page"):
        for child in page:
            name = child.tag[len(STYLE):] if child.tag.startswith(STYLE) else ""
            key = "headers" if name.startswith("header") else "footers" if name.startswith("footer") else None
            if key is None or name.endswith("-style") or child.get(f"{STYLE}display") == "false":
                continue
            text = "\n".join(entry[2] for entry in _blocks(child, budget))
            if text and text not in found[key]:
                found[key].append(text)
    return {key: texts for key, texts in found.items() if texts}


def odp_slides(path: Path) -> list[dict]:
    """Like doc_text.pptx_slides: each page's number, title, other text and speaker notes."""
    body = _content(path, "presentation (.odp)")
    presentation = body.find(f"{OFFICE}presentation")
    if presentation is None:
        raise ValueError("Not an OpenDocument presentation: no office:presentation in content.xml")
    slides = []
    budget = _Budget()
    for number, page in enumerate(presentation.findall(f"{DRAW}page"), 1):
        title, lines, notes = None, [], []
        for child in page:
            if child.tag in SKIPPED:
                continue  # a comment on the slide
            if child.tag == f"{PRESENTATION}notes":
                for frame in child.iter(f"{DRAW}frame"):
                    if frame.get(f"{PRESENTATION}class") == "notes":
                        notes.extend(entry[2] for entry in _blocks(frame, budget))
                continue
            shown = [entry[2] for entry in _blocks(child, budget)]
            if child.get(f"{PRESENTATION}class") == "title" and title is None and shown:
                title = " ".join(shown)
            else:
                lines.extend(shown)
        slides.append({"slide": number, "title": title, "lines": lines, "notes": notes})
    return slides


# --- OpenDocument spreadsheets -------------------------------------------------


def _cell_value(cell, budget: _Budget):
    kind = cell.get(f"{OFFICE}value-type")
    if kind in ("float", "percentage", "currency"):
        raw = cell.get(f"{OFFICE}value")
        try:
            number = float(raw)
        except (TypeError, ValueError):
            return raw
        return int(number) if number.is_integer() and abs(number) < 2 ** 53 else number
    if kind == "date":
        return cell.get(f"{OFFICE}date-value")
    if kind == "time":
        return cell.get(f"{OFFICE}time-value")
    if kind == "boolean":
        return cell.get(f"{OFFICE}boolean-value") == "true"
    text = "\n".join(odf_text(p, budget) for p in cell if p.tag in (f"{TEXT}p", f"{TEXT}h"))
    return text or None


class OdsCell:
    __slots__ = ("value", "row", "column")

    def __init__(self, value, row: int, column: int):
        self.value, self.row, self.column = value, row, column

    @property
    def coordinate(self) -> str:
        from cache_common import column_letter

        return f"{column_letter(self.column)}{self.row}"


class OdsSheet:
    """One sheet: its cells as rows of values, the empty ones that end a row or sheet dropped."""

    def __init__(self, title: str, rows: dict[int, list]):
        self.title = title
        self._rows = rows
        self.max_row = max(rows, default=0)
        self.max_column = max((len(values) for values in rows.values()), default=0)

    def iter_rows(self, min_row=None, max_row=None, min_col=None, max_col=None, values_only=False):
        min_row, min_col = min_row or 1, min_col or 1
        max_row = min(max_row or self.max_row, self.max_row)
        max_col = max_col or self.max_column
        for number in range(min_row, max_row + 1):
            values = self._rows.get(number, [])
            row = [values[index - 1] if index <= len(values) else None for index in range(min_col, max_col + 1)]
            yield tuple(row) if values_only else tuple(
                OdsCell(value, number, column) for column, value in enumerate(row, min_col)
            )


class OdsWorkbook:
    def __init__(self, sheets: list[OdsSheet]):
        self.worksheets = sheets
        self.sheetnames = [sheet.title for sheet in sheets]

    def __getitem__(self, name: str) -> OdsSheet:
        return self.worksheets[self.sheetnames.index(name)]

    def close(self) -> None:
        pass


def _sheet_rows(table, budget: _Budget) -> dict[int, list]:
    """Row number -> values. Repeated rows and cells are expanded only when they hold something:
    a sheet often repeats an empty row a million times to fill itself."""
    rows: dict[int, list] = {}
    number = 0
    kept = 0
    for row in _rows(table):
        repeat = _count(row, f"{TABLE}number-rows-repeated", MAX_ROWS)
        values: list = []
        column = 0
        for cell in row:
            if cell.tag not in CELLS:
                continue
            span = _count(cell, f"{TABLE}number-columns-repeated", MAX_COLUMNS)
            value = _cell_value(cell, budget) if cell.tag == f"{TABLE}table-cell" else None
            if value is not None:
                span = min(span, MAX_COLUMNS - column)
                values.extend([None] * (column - len(values)))
                values.extend([value] * span)
            column += span
            if column >= MAX_COLUMNS:
                break
        if values:
            for _ in range(min(repeat, MAX_ROWS - number)):
                number += 1
                kept += len(values)
                if kept > MAX_CELLS:
                    raise ValueError(f"The sheet {table.get(f'{TABLE}name')!r} holds more than {MAX_CELLS} cells")
                rows[number] = list(values)
        else:
            number += repeat
        if number >= MAX_ROWS:
            break
    return rows


def ods_workbook(path: Path) -> OdsWorkbook:
    """The sheets of an .ods file, with the values it saved (a formula gives its last result)."""
    body = _content(path, "spreadsheet (.ods)")
    spreadsheet = body.find(f"{OFFICE}spreadsheet")
    if spreadsheet is None:
        raise ValueError("Not an OpenDocument spreadsheet: no office:spreadsheet in content.xml")
    budget = _Budget()
    return OdsWorkbook([
        OdsSheet(table.get(f"{TABLE}name") or f"Sheet{number}", _sheet_rows(table, budget))
        for number, table in enumerate(spreadsheet.findall(f"{TABLE}table"), 1)
    ])


@contextmanager
def open_workbook(path: Path, data_only: bool = False):
    """(workbook, xlsx path) for any spreadsheet the reader supports, closed when the block ends.

    .xlsx and .xlsm open with openpyxl, an .xls through a LibreOffice copy, an .ods with the
    standard library. The xlsx path, for reading charts, is None for an .ods.
    """
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".ods":
        yield ods_workbook(path), None
        return
    from openpyxl import load_workbook

    if suffix == ".xls":
        with converted(path) as copy:
            workbook = load_workbook(copy, read_only=True, data_only=data_only, keep_links=False)
            try:
                yield workbook, copy
            finally:
                workbook.close()  # before the copy is removed: Windows keeps an open file
        return
    workbook = load_workbook(path, read_only=True, data_only=data_only, keep_links=False)
    try:
        yield workbook, path
    finally:
        workbook.close()
