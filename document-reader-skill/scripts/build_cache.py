#!/usr/bin/env python3
"""Extract full document content into a durable per-document JSON cache."""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

from cache_changes import compare
from cache_common import (
    column_letter, doc_id_for, excel_block_ranges, markdown_sections, slugify, unique_doc_id,
)
from common import add_output_argument, emit, json_value
import cache_config

# The document types `--ocr` reads more of: scanned PDF pages, pictures in Word and PowerPoint files.
OCR_TYPES = {"pdf", "docx", "pptx"}


def extract_markdown(path: Path) -> list[dict]:
    lines = path.read_text(encoding="utf-8-sig").splitlines()
    blocks = []
    for section in markdown_sections(lines):
        title = section["title"] or "(preamble)"
        text = "\n".join(lines[section["start"] - 1:section["end"]])
        blocks.append({
            "block_id": f"{slugify(title)}@L{section['start']}-{section['end']}",
            "ref": {
                "heading": section["title"],
                "level": section["level"],
                "lines": [section["start"], section["end"]],
            },
            "label": title,
            "content": {"text": text},
        })
    return blocks


def extract_pdf(path: Path, ocr_languages: str | None = None) -> list[dict]:
    """One block per page that has text.

    With `ocr_languages`, a page without a text layer is read with OCR and its
    block says so, in its label and in `ref.ocr`.
    """
    from doc_text import open_pdf, pdf_page_text

    reader = open_pdf(path)
    texts = {number: pdf_page_text(reader, number) for number in range(1, len(reader.pages) + 1)}
    recognised: dict[int, str] = {}
    scanned = [number for number, text in texts.items() if not text]
    if ocr_languages and scanned:
        import ocr

        recognised = ocr.pdf_pages_text(path, scanned, ocr_languages)
    blocks = []
    for number, text in texts.items():
        if text:
            blocks.append({
                "block_id": f"page-{number}",
                "ref": {"page": number},
                "label": f"Page {number}",
                "content": {"text": text},
            })
        elif recognised.get(number):
            blocks.append({
                "block_id": f"page-{number}",
                "ref": {"page": number, "ocr": True},
                "label": f"Page {number} (OCR)",
                "content": {"text": recognised[number]},
            })
    if not blocks:
        if ocr_languages:
            raise ValueError("No extractable text, and OCR recognised none either")
        raise ValueError(
            "No extractable text; a scanned PDF needs OCR before it can be read (build_cache.py --ocr)"
        )
    return blocks + pdf_table_blocks(path)


def pdf_table_blocks(path: Path) -> list[dict]:
    """Tables as their own blocks, shaped like an Excel sheet, so a query can
    return a table with its header instead of a page of loose text.

    Table extraction is optional: without pdfplumber, or when it cannot read
    the file, the text blocks stand on their own.
    """
    import pdf_tables

    if not pdf_tables.available():
        return []
    try:
        tables = pdf_tables.extract_tables(path)
    except Exception:  # noqa: BLE001 - the page text is already cached
        return []
    blocks = []
    for table in tables:
        page, number, rows = table["page"], table["table"], table["rows"]
        blocks.append({
            "block_id": f"page-{page}-table-{number}",
            "ref": {"page": page, "table": number},
            "label": f"Page {page} table {number}",
            "content": {
                "headers": rows[0],
                "rows": [{"row": index, "cells": cells} for index, cells in enumerate(rows[1:], 2)],
            },
        })
    return blocks


def extract_docx(path: Path, pictures=None) -> list[dict]:
    from doc_text import docx_annotations, docx_headers_footers, docx_items, docx_render, docx_sections

    items = docx_items(path, pictures)
    blocks = []
    for section in docx_sections(items):
        title = section["title"] or "(preamble)"
        selected = items[section["start"] - 1:section["end"]]
        content = {"text": docx_render(selected)}
        # Only a section with comments or tracked changes gains keys, so the blocks of
        # other documents, and the change reports between them, stay as they were.
        annotations = docx_annotations(selected)
        if "revisions" in annotations:
            content["tracked_text"] = docx_render(selected, show_changes=True)
        content.update(annotations)
        blocks.append({
            "block_id": f"{slugify(title)}@P{section['start']}-{section['end']}",
            "ref": {
                "heading": section["title"],
                "level": section["level"],
                "paragraphs": [section["start"], section["end"]],
            },
            "label": title,
            "content": content,
        })
    parts = docx_headers_footers(path)
    if parts:
        lines = [f"Header: {text}" for text in parts.get("headers", [])]
        lines += [f"Footer: {text}" for text in parts.get("footers", [])]
        blocks.append({
            "block_id": "headers-and-footers",
            "ref": {"part": "headers and footers"},
            "label": "Headers and footers",
            "content": {"text": "\n".join(lines)},
        })
    return blocks


def extract_html(path: Path) -> list[dict]:
    """Sections between headings, cited by paragraph number like .docx."""
    from doc_text import docx_render, docx_sections
    from html_text import html_items

    items = html_items(path)
    blocks = []
    for section in docx_sections(items):
        title = section["title"] or "(preamble)"
        blocks.append({
            "block_id": f"{slugify(title)}@P{section['start']}-{section['end']}",
            "ref": {
                "heading": section["title"],
                "level": section["level"],
                "paragraphs": [section["start"], section["end"]],
            },
            "label": title,
            "content": {"text": docx_render(items[section["start"] - 1:section["end"]])},
        })
    return blocks


def extract_text(path: Path, window: int) -> list[dict]:
    """Like Markdown, cited by line; a long section is cut every `window` lines,
    since a plain-text file often has no heading at all."""
    from read_txt import sections, txt_lines

    lines, _ = txt_lines(path)
    blocks = []
    for section in sections(lines, window):
        title = section["title"] or "(preamble)"
        blocks.append({
            "block_id": f"{slugify(title)}@L{section['start']}-{section['end']}",
            "ref": {
                "heading": section["title"],
                "level": section["level"],
                "lines": [section["start"], section["end"]],
            },
            "label": title,
            "content": {"text": "\n".join(lines[section["start"] - 1:section["end"]])},
        })
    return blocks


def extract_pptx(path: Path, pictures=None) -> list[dict]:
    from doc_text import pptx_render, pptx_slides

    blocks = []
    for slide in pptx_slides(path, pictures):
        text = pptx_render(slide)
        if not text:
            continue
        number = slide["slide"]
        blocks.append({
            "block_id": f"slide-{number}",
            "ref": {"slide": number, "title": slide["title"]},
            "label": slide["title"] or f"Slide {number}",
            "content": {"text": text},
        })
    return blocks


def extract_visio(path: Path) -> tuple[list[dict], list[str]]:
    """One block per page that has text, cited by page number and name; and the warnings of
    the pages that could not be read, which have no block."""
    from visio_text import visio_document, visio_render

    document = visio_document(path)
    blocks = []
    for page in document["pages"]:
        text = visio_render(page)
        if not text:
            continue
        number = page["page"]
        blocks.append({
            "block_id": f"page-{number}",
            "ref": {"page": number, "name": page["name"]},
            "label": page["name"] or f"Page {number}",
            "content": {"text": text},
        })
    return blocks, document["warnings"]


def extract_csv(path: Path, window: int) -> list[dict]:
    """Same shape as an Excel sheet: the first row is the header, rows are data."""
    from csv_text import csv_rows

    _, rows = csv_rows(path)
    headers: list[str] = []
    data: list[dict] = []
    width = 0
    for number, cells in rows:
        width = max(width, len(cells))
        if number == 1:
            headers = cells
        else:
            data.append({"row": number, "cells": cells})
    if not headers:
        return []
    last_col = column_letter(max(width, 1))
    blocks = []
    for start, end in excel_block_ranges(len(data) + 1, window):
        cell_range = f"A{start}:{last_col}{end}"
        blocks.append({
            "block_id": f"rows!{cell_range}",
            "ref": {"range": cell_range},
            "label": path.name if len(data) + 1 <= window else f"{path.name} rows {start}-{end}",
            "content": {
                "headers": headers,
                "rows": [row for row in data if start <= row["row"] <= end],
            },
        })
    return blocks


def extract_excel(path: Path, window: int) -> list[dict]:
    from office_formats import open_workbook

    blocks = []
    with open_workbook(path) as (workbook, xlsx):
        for sheet in workbook.worksheets:
            max_row = sheet.max_row or 0
            max_col = sheet.max_column or 0
            if max_row < 1 or max_col < 1:
                continue
            header_cells = next(
                sheet.iter_rows(min_row=1, max_row=1, max_col=max_col, values_only=True), ()
            )
            headers = [json_value(value) for value in header_cells]
            last_col = column_letter(max_col)
            ranges = excel_block_ranges(max_row, window)
            for start, end in ranges:
                rows = []
                # Row 1 is the header; it lives only in `headers`, never in `rows`,
                # so every block (including the first) carries data rows only.
                data_start = max(start, 2)
                for cells in sheet.iter_rows(min_row=data_start, max_row=end, max_col=max_col):
                    rows.append({
                        "row": cells[0].row,
                        "cells": [json_value(cell.value) for cell in cells],
                    })
                cell_range = f"A{start}:{last_col}{end}"
                label = sheet.title if len(ranges) == 1 else f"{sheet.title} rows {start}-{end}"
                blocks.append({
                    "block_id": f"{sheet.title}!{cell_range}",
                    "ref": {"sheet": sheet.title, "range": cell_range},
                    "label": label,
                    "content": {"headers": headers, "rows": rows},
                })
        # Charts are read from Office Open XML: an .xls through its converted copy, an .ods not.
        if xlsx is not None:
            blocks += excel_graphic_blocks(xlsx)
    return blocks


def extract_email(path: Path, window: int, attachments: bool = False) -> tuple[list[dict], list[dict]]:
    """The message as line-cited text blocks (headers, body, the list of attachments).

    With `attachments`, each attachment that is a supported document adds its own
    blocks after them (`attachment-2/page-1`, cited by `ref.attachment`); returns
    (blocks, the attachments not read with the reason).
    """
    from mail_text import attachment_documents, message_blocks, read_message

    message = read_message(path)
    blocks = message_blocks(message, window)
    not_read = []
    if attachments:
        for entry in attachment_documents(message, window):
            if "blocks" not in entry:
                not_read.append({"name": entry["name"], "reason": entry["not_read"]})
                continue
            for block in entry["blocks"]:
                blocks.append({
                    "block_id": f"attachment-{entry['attachment']}/{block['block_id']}",
                    "ref": {"attachment": entry["attachment"], "attachment_name": entry["name"], **block["ref"]},
                    "label": f"{entry['name']} > {block['label']}",
                    "content": block["content"],
                })
    return blocks, not_read


def extract_blocks(
    source: Path, doc_type: str, window: int, ocr_languages: str | None = None, pictures=None,
) -> list[dict]:
    """The cache blocks of one document of a known type; `pictures`, an ocr.PictureReader,
    reads the text in the pictures of a Word or PowerPoint file."""
    if doc_type == "markdown":
        return extract_markdown(source)
    if doc_type == "pdf":
        return extract_pdf(source, ocr_languages)
    if doc_type == "docx":
        return extract_docx(source, pictures)
    if doc_type == "pptx":
        return extract_pptx(source, pictures)
    if doc_type == "csv":
        return extract_csv(source, window)
    if doc_type == "html":
        return extract_html(source)
    if doc_type == "text":
        return extract_text(source, window)
    if doc_type == "email":
        return extract_email(source, window)[0]
    if doc_type == "visio":
        return extract_visio(source)[0]
    return extract_excel(source, window)


def excel_graphic_blocks(path: Path) -> list[dict]:
    """One text block a chart or SmartArt diagram, after the sheets' cells: `Sales!chart-1`."""
    from doc_text import xlsx_graphics
    from graphics_text import graphic_lines

    blocks = []
    for sheet, graphics in xlsx_graphics(path).items():
        counts: dict[str, int] = {}
        for graphic in graphics:
            text = "\n".join(graphic_lines(graphic))
            if not text:
                continue
            kind = "smartart" if graphic["kind"] == "smartart" else "chart"
            counts[kind] = counts.get(kind, 0) + 1
            number = counts[kind]
            title = graphic.get("title")
            name = f"{sheet} {'SmartArt' if kind == 'smartart' else 'chart'} {number}"
            blocks.append({
                "block_id": f"{sheet}!{kind}-{number}",
                "ref": {"sheet": sheet, kind: number},
                "label": f"{name}: {title}" if title else name,
                "content": {"text": text},
            })
    return blocks


def build(
    manifest_path: Path, cache_dir: Path, window: int, force: bool = False,
    ocr_languages: str | None = None, id_pattern: str | None = None, email_attachments: bool = False,
) -> dict:
    """Write one cache file per document of the manifest, and the index of them.

    `ocr_languages` turns OCR on for PDF pages without a text layer and for the
    pictures in Word and PowerPoint files, each distinct picture read once a
    build. Such a file cached earlier without it is read again, since its cache
    may be missing exactly that text.

    When a document's hash changed, its new cache file carries a `changes`
    report against the version cached before (see cache_changes.py);
    `id_pattern` overrides the regular expression for requirement IDs.

    `email_attachments` also reads the attachments of an e-mail that are
    documents of a supported type, as blocks of that e-mail.
    """
    manifest = json.loads(Path(manifest_path).read_text(encoding="utf-8"))
    root = Path(manifest["requirements_root"])
    cache_subdir = cache_dir / "cache"
    cache_subdir.mkdir(parents=True, exist_ok=True)
    documents = []
    used_doc_ids: set[str] = set()
    pictures = None
    if ocr_languages:
        import ocr

        pictures = ocr.PictureReader(ocr_languages)
    for entry in manifest.get("documents", []):
        rel = entry["path"]
        doc_id = unique_doc_id(doc_id_for(rel), used_doc_ids)
        sha256 = entry.get("sha256", "")
        doc_type = entry.get("type", "excel")
        cache_file = cache_subdir / f"{doc_id}.json"

        existing = None
        if cache_file.is_file():
            try:
                existing = json.loads(cache_file.read_text(encoding="utf-8"))
            except (json.JSONDecodeError, OSError):
                existing = None  # unreadable: rebuild it, with nothing to compare against
        if not force and existing is not None:
            wants_ocr = bool(ocr_languages) and doc_type in OCR_TYPES and "ocr" not in existing
            wants_attachments = email_attachments and doc_type == "email" and "email_attachments" not in existing
            if existing.get("sha256") == sha256 and not (wants_ocr or wants_attachments):
                documents.append(_index_entry(existing))
                continue

        cache_payload = {"doc_id": doc_id, "path": rel, "sha256": sha256, "type": doc_type}
        try:
            source = root / rel
            if doc_type in OCR_TYPES and ocr_languages:
                # Recorded even when no page or picture needed it: it is what
                # says this file has already been through OCR.
                cache_payload["ocr"] = {"languages": ocr_languages}
            if doc_type == "email":
                cache_payload["blocks"], not_read = extract_email(source, window, email_attachments)
                if email_attachments:
                    # Like `ocr`, it says this message's attachments have been read.
                    cache_payload["email_attachments"] = {"not_read": not_read}
            elif doc_type == "visio":
                cache_payload["blocks"], warnings = extract_visio(source)
                if warnings:
                    cache_payload["warnings"] = warnings
            else:
                cache_payload["blocks"] = extract_blocks(source, doc_type, window, ocr_languages, pictures)
        except Exception as exc:  # noqa: BLE001 - record, do not abort the whole build
            cache_payload["blocks"] = []
            cache_payload["error"] = str(exc)
        _attach_changes(existing, cache_payload, id_pattern)

        cache_file.write_text(
            json.dumps(cache_payload, ensure_ascii=False, indent=2, default=str) + "\n",
            encoding="utf-8",
        )
        documents.append(_index_entry(cache_payload))

    index = {"schema_version": "1.0", "documents": documents}
    if id_pattern:
        # query_cache.py --requirement and --check-requirements read IDs of the same form.
        index["id_pattern"] = id_pattern
    (cache_dir / "index.json").write_text(
        json.dumps(index, ensure_ascii=False, indent=2, default=str) + "\n",
        encoding="utf-8",
    )
    return index


def _attach_changes(existing: dict | None, cache_payload: dict, id_pattern: str | None) -> None:
    """Compare with the version cached before, when there is one to compare with.

    A rebuild of the same version (--force, --ocr) keeps the report it had, so
    the change stays visible until the document changes again.
    """
    if existing is None or "error" in cache_payload:
        return
    if existing.get("sha256") == cache_payload["sha256"]:
        if "changes" in existing:
            cache_payload["changes"] = existing["changes"]
        return
    if "error" in existing:
        return
    cache_payload["changes"] = {
        "previous_sha256": existing.get("sha256", ""),
        **compare(existing.get("blocks", []), cache_payload["blocks"], id_pattern),
    }


def _index_entry(cache_payload: dict) -> dict:
    entry = {
        "doc_id": cache_payload["doc_id"],
        "path": cache_payload["path"],
        "sha256": cache_payload.get("sha256", ""),
        "type": cache_payload.get("type", "unknown"),
        "blocks": [
            {"block_id": block["block_id"], "label": block["label"]}
            for block in cache_payload.get("blocks", [])
        ],
    }
    if "error" in cache_payload:
        entry["error"] = cache_payload["error"]
    if "changes" in cache_payload:
        changes = cache_payload["changes"]
        entry["changes"] = {"previous_sha256": changes["previous_sha256"], **changes["summary"]}
    return entry


def _cached_hashes(cache_dir: Path) -> dict[str, str]:
    try:
        index = json.loads((cache_dir / "index.json").read_text(encoding="utf-8"))
        return {d["doc_id"]: d.get("sha256", "") for d in index.get("documents", [])}
    except (OSError, ValueError, KeyError, AttributeError):
        return {}


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--manifest", default=".document-reader/manifest.json")
    parser.add_argument("--cache-dir", default=".document-reader")
    parser.add_argument("--max-block-rows", type=int, default=500)
    parser.add_argument("--force", action="store_true")
    parser.add_argument(
        "--ocr", action="store_true",
        help="Read PDF pages that have no text layer, and the pictures in Word and PowerPoint files, with Tesseract",
    )
    parser.add_argument("--ocr-lang", help="Languages for --ocr, such as vie+eng (default: Vietnamese and English)")
    parser.add_argument(
        "--email-attachments", action="store_true",
        help="Also read the attachments of .eml and .msg files that are supported documents",
    )
    parser.add_argument(
        "--id-pattern",
        help="Regular expression for requirement IDs in change reports and requirement lookups "
        "(default: REQ-12, FR-3.1 style)",
    )
    parser.add_argument("--share", choices=["local", "commit"], help="Set cache share scope and adjust .gitignore")
    add_output_argument(parser)
    args = parser.parse_args()
    try:
        if args.max_block_rows < 1:
            raise ValueError("max-block-rows must be positive")
        manifest_path = Path(args.manifest)
        if not manifest_path.is_file():
            raise FileNotFoundError(f"Manifest not found: {manifest_path}; run index_documents.py first")
        if args.id_pattern:
            re.compile(args.id_pattern)
        ocr_languages = None
        if args.ocr:
            import ocr

            # Checked once, up front: a missing program or language is a reason
            # to stop, not an error to record against every PDF.
            ocr_languages = ocr.resolve_languages(args.ocr_lang)
        before = _cached_hashes(Path(args.cache_dir))
        index = build(
            manifest_path, Path(args.cache_dir), args.max_block_rows, args.force, ocr_languages, args.id_pattern,
            args.email_attachments,
        )
        if args.share:
            cache_dir = Path(args.cache_dir)
            cache_config.write_config(cache_dir, args.share)
            cache_config.apply_gitignore(cache_dir.parent, args.share)
            if args.share == "commit":
                print("warning: share=commit will version cache content; verify documents contain no secrets.", file=sys.stderr)
        emit({
            "cache_dir": args.cache_dir,
            "documents": len(index["documents"]),
            "errors": [d["doc_id"] for d in index["documents"] if "error" in d],
            # Documents whose new version this build compared with the one before:
            # `query_cache.py --changes --doc ID` shows what changed.
            "changed": [
                d["doc_id"] for d in index["documents"]
                if "changes" in d and before.get(d["doc_id"]) != d["sha256"]
            ],
        }, args.output)
        return 0
    except Exception as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
