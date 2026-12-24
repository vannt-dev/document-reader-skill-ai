"""Shared helpers for document-reader command-line tools."""

from __future__ import annotations

import argparse
import codecs
import json
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any


def fold_text(text: str) -> str:
    """Text without accents or case: "Đăng nhập" -> "dang nhap". đ is a letter of its own in
    Unicode, not d with a mark, so it is mapped by hand."""
    decomposed = unicodedata.normalize("NFD", text.replace("đ", "d").replace("Đ", "D"))
    return "".join(char for char in decomposed if not unicodedata.combining(char)).casefold()


def text_matcher(query: str, regex: bool = False, case_sensitive: bool = False):
    """A test for whether a text contains the query.

    A query typed without accents matches with or without them ("dang nhap" finds "Đăng nhập"),
    since people often type Vietnamese that way; one typed with accents matches them as written.
    Regular expressions and case-sensitive searches compare exactly, as before.
    """
    if regex or case_sensitive:
        pattern = re.compile(query if regex else re.escape(query), 0 if case_sensitive else re.IGNORECASE)
        return pattern.search
    needle, normalize = _needle(query)
    pattern = _whole_identifiers(needle)
    if pattern:
        return lambda text: pattern.search(normalize(text)) is not None
    return lambda text: needle in normalize(text)


def text_counter(query: str):
    """How many times a text holds the query, under the same accent rule as `text_matcher`."""
    needle, normalize = _needle(query)
    pattern = _whole_identifiers(needle)
    if pattern:
        return lambda text: len(pattern.findall(normalize(text)))
    return lambda text: normalize(text).count(needle)


def _whole_identifiers(needle: str):
    """A pattern for a query that starts or ends with an identifier, a word holding a digit
    (`REQ-1`, `FR-3.1`, `v2`), so that it does not match inside a longer one: `REQ-1` is not
    found in `REQ-10`. A number ending the query may still be followed by letters (`10` finds
    `10MB`). Other words still match inside longer ones; None when there are none."""
    words = needle.split()
    if not words:
        return None
    before = after = ""
    if _is_identifier(words[0]) and needle[0].isalnum():
        before = r"(?<!\d)" if needle[0].isdigit() else r"(?<![^\W_])"
    if _is_identifier(words[-1]) and needle[-1].isalnum():
        after = r"(?!\d)" if needle[-1].isdigit() else r"(?![^\W_])"
    if not (before or after):
        return None
    return re.compile(before + re.escape(needle) + after)


def _is_identifier(word: str) -> bool:
    return any(char.isdigit() for char in word)


def _needle(query: str):
    """The query and the way to normalise a text before looking for it there."""
    query = unicodedata.normalize("NFC", query)
    if fold_text(query) == query.casefold():
        return fold_text(query), fold_text
    return query.casefold(), lambda text: unicodedata.normalize("NFC", text).casefold()


DOCUMENT_TYPES = {
    ".md": "markdown",
    ".markdown": "markdown",
    ".xlsx": "excel",
    ".xlsm": "excel",
    ".pdf": "pdf",
    ".docx": "docx",
    ".pptx": "pptx",
    # OpenDocument, RTF and old binary Office files are read as their Office Open XML kin.
    ".ods": "excel",
    ".xls": "excel",
    ".odt": "docx",
    ".doc": "docx",
    ".rtf": "docx",
    ".odp": "pptx",
    ".ppt": "pptx",
    ".csv": "csv",
    ".tsv": "csv",
    ".txt": "text",
    ".html": "html",
    ".htm": "html",
    ".eml": "email",
    ".msg": "email",
    # Visio drawings; an old .vsd is read through LibreOffice.
    ".vsdx": "visio",
    ".vsdm": "visio",
    ".vsd": "visio",
}



def suffixes_of(doc_type: str) -> set[str]:
    """The file suffixes read as `doc_type`: suffixes_of("docx") is {".docx", ".odt", ".doc"}."""
    return {suffix for suffix, kind in DOCUMENT_TYPES.items() if kind == doc_type}


# Byte-order marks, longest first: the UTF-32 LE mark starts with the UTF-16 LE one.
BOMS = [
    (b"\xff\xfe\x00\x00", "utf-32-le"),
    (b"\x00\x00\xfe\xff", "utf-32-be"),
    (b"\xef\xbb\xbf", "utf-8-sig"),
    (b"\xff\xfe", "utf-16-le"),
    (b"\xfe\xff", "utf-16-be"),
]


def decode_text(data: bytes, declared: str | None = None) -> tuple[str, str]:
    """Return (text, encoding) for the bytes of a text file.

    A byte-order mark wins, then an encoding the file declares itself (an HTML
    meta charset), then UTF-8. UTF-16 without a mark is recognised by its zero
    bytes. Windows-1252 is the last resort; it never fails, so a file always
    reads, at worst with a few wrong characters.
    """
    for mark, encoding in BOMS:
        if data.startswith(mark):
            body = data[len(mark):] if encoding != "utf-8-sig" else data
            return body.decode(encoding, errors="replace"), encoding.replace("-sig", "")
    if declared:
        try:
            return data.decode(declared), declared.lower()
        except (LookupError, UnicodeDecodeError):
            pass
    sample = data[:4096]
    if len(sample) >= 2 and sample.count(0) * 4 >= len(sample):
        # Text in UTF-16 is full of zero bytes; which half they sit in says the byte order.
        encoding = "utf-16-le" if sample[1::2].count(0) > sample[0::2].count(0) else "utf-16-be"
        try:
            return data.decode(encoding), encoding
        except UnicodeDecodeError:
            pass
    try:
        return data.decode("utf-8"), "utf-8"
    except UnicodeDecodeError:
        return data.decode("cp1252", errors="replace"), "cp1252"


# Windows code pages Python knows by another name.
CODEPAGES = {65001: "utf-8", 1361: "johab", 10000: "mac_roman", 10007: "mac_cyrillic", 10029: "mac_latin2"}


def codepage_name(number: int) -> str | None:
    """Python's name for a Windows code page, None for one it does not have."""
    name = CODEPAGES.get(number) or f"cp{number}"
    try:
        codecs.lookup(name)
    except LookupError:
        return None
    return name


def add_output_argument(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--output", help="Write JSON to this file instead of stdout")


def emit(payload: Any, output: str | None = None) -> None:
    text = json.dumps(payload, ensure_ascii=False, indent=2, default=str)
    if output:
        destination = Path(output)
        destination.parent.mkdir(parents=True, exist_ok=True)
        destination.write_text(text + "\n", encoding="utf-8")
    else:
        # UTF-8 whatever the console's code page: on Windows a pipe defaults to cp1252, which
        # cannot hold Vietnamese and made every script with such text in its output fail.
        sys.stdout.flush()
        sys.stdout.buffer.write((text + "\n").encode("utf-8"))
        sys.stdout.buffer.flush()


def require_path(raw: str, suffixes: set[str]) -> Path:
    path = Path(raw).expanduser().resolve()
    if not path.is_file():
        raise FileNotFoundError(f"Document not found: {path}")
    if path.suffix.lower() not in suffixes:
        expected = ", ".join(sorted(suffixes))
        raise ValueError(f"Unsupported document type {path.suffix!r}; expected {expected}")
    return path


def json_value(value: Any) -> Any:
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    return str(value)
