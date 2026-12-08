#!/usr/bin/env python3
"""Read a Visio drawing (.vsdx, .vsdm, old .vsd) page outline or the text of a bounded page range.

Each page gives its shapes in reading order (top to bottom, left to right; the shapes of a
group indented under it) with their master or shape name, shape data and links, then its
connectors as edges, `"A" -> "B" (label)`, then its comments.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from common import add_output_argument, emit, require_path, suffixes_of
from visio_text import visio_document, visio_heading, visio_render


def parse_pages(raw: str | None, last: int) -> tuple[int, int]:
    """Turn "3" or "3-5" into an inclusive 1-based range inside the drawing."""
    if not raw:
        return 1, last
    first, _, end = raw.partition("-")
    try:
        start = int(first)
        stop = int(end) if end else start
    except ValueError as exc:
        raise ValueError(f"pages must look like 3 or 3-5, not {raw!r}") from exc
    if start < 1 or stop < start:
        raise ValueError(f"Invalid page range: {raw!r}")
    if start > last:
        raise ValueError(f"Page {start} is past the end of the drawing ({last} pages)")
    return start, min(stop, last)


def outline(path: Path) -> dict:
    document = visio_document(path)
    result = {
        "document": str(path), "type": "visio", "page_count": len(document["pages"]),
        "outline": [
            {
                "page": page["page"], "name": page["name"], "background": page["background"],
                "shapes": len(page["shapes"]), "connections": len(page["connections"]),
            }
            for page in document["pages"]
        ],
    }
    if document["warnings"]:
        result["warnings"] = document["warnings"]
    return result


def read(path: Path, pages_arg: str | None, max_chars: int) -> dict:
    document = visio_document(path)
    pages = document["pages"]
    if not pages:
        result = {
            "document": str(path), "type": "visio",
            "source": {"start_page": None, "end_page": None},
            "content": "", "truncated": False,
        }
    else:
        start, end = parse_pages(pages_arg, pages[-1]["page"])
        content = "\n\n".join(
            f"{visio_heading(page)}\n{visio_render(page)}".rstrip()
            for page in pages if start <= page["page"] <= end
        )
        result = {
            "document": str(path), "type": "visio",
            "source": {"start_page": start, "end_page": end},
            "content": content[:max_chars], "truncated": len(content) > max_chars,
        }
    if document["warnings"]:
        result["warnings"] = document["warnings"]
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("document")
    parser.add_argument("--outline-only", action="store_true")
    parser.add_argument("--pages", help="One page (3) or an inclusive range (3-5)")
    parser.add_argument("--max-chars", type=int, default=12000)
    add_output_argument(parser)
    args = parser.parse_args()
    try:
        path = require_path(args.document, suffixes_of("visio"))
        if args.max_chars < 1:
            raise ValueError("max-chars must be positive")
        emit(outline(path) if args.outline_only else read(path, args.pages, args.max_chars), args.output)
        return 0
    except Exception as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
