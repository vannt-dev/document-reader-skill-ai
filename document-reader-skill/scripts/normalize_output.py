#!/usr/bin/env python3
"""Normalize reader/search JSON into the document-result schema."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

from common import add_output_argument, emit


def source_ref(payload: dict[str, Any]) -> dict[str, Any]:
    ref = {"document": payload.get("document", ""), "type": payload.get("type", "unknown")}
    for key in ("sheet", "source", "query"):
        if key in payload:
            ref[key] = payload[key]
    return ref


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", help="JSON file produced by another script, or - for stdin")
    parser.add_argument("--query", default="")
    add_output_argument(parser)
    args = parser.parse_args()
    try:
        raw = sys.stdin.read() if args.input == "-" else Path(args.input).read_text(encoding="utf-8")
        payload = json.loads(raw)
        blocks = []
        if payload.get("type") == "pdf" and isinstance(payload.get("tables"), list):
            blocks = [
                {
                    "kind": "table",
                    "source": {**source_ref(payload), "page": table["page"], "table": table["table"]},
                    "data": {
                        "headers": table["cells"][0] if table["cells"] else [],
                        "rows": [{"row": index, "cells": cells} for index, cells in enumerate(table["cells"][1:], 2)],
                    },
                }
                for table in payload["tables"]
            ]
        elif "matches" in payload:
            blocks = [{"kind": "match", "source": source_ref(payload), "data": item} for item in payload["matches"]]
        elif payload.get("type") in {"excel", "csv"} and isinstance(payload.get("rows"), list):
            blocks = [{"kind": "table", "source": source_ref(payload), "data": {"headers": payload.get("headers", []), "rows": payload["rows"]}}]
        elif payload.get("type") == "csv" and "preview" in payload:
            data = {"rows": payload.get("rows"), "columns": payload.get("columns"), "preview": payload["preview"]}
            blocks = [{"kind": "structure", "source": source_ref(payload), "data": data}]
        elif payload.get("type") in {"markdown", "pdf", "docx", "pptx", "html", "text", "email", "visio"} and "content" in payload:
            blocks = [{"kind": "text", "source": source_ref(payload), "data": payload["content"]}]
            # Word comments and tracked changes of the range read, when it has any.
            blocks += [
                {"kind": "structure", "source": {**source_ref(payload), "part": part}, "data": payload[part]}
                for part in ("comments", "revisions") if payload.get(part)
            ]
            # read_email.py --attachments: each attachment read, as text of its own.
            blocks += [
                {"kind": "text", "source": {**source_ref(payload), "attachment": item["name"]}, "data": item["content"]}
                for item in payload.get("attachments", []) if "content" in item
            ]
        elif payload.get("type") == "email" and "headers" in payload:
            # read_email.py --outline-only: the headers and the list of attachments.
            data = {key: payload[key] for key in ("headers", "line_count", "attachments") if key in payload}
            blocks = [{"kind": "structure", "source": source_ref(payload), "data": data}]
        elif payload.get("type") == "docx" and "thread_count" in payload:
            # read_docx.py --comments: the threads alone, with the open count.
            data = {key: payload[key] for key in ("summary", "thread_count", "open_count", "comments")}
            blocks = [{"kind": "structure", "source": {**source_ref(payload), "part": "comments"}, "data": data}]
        elif "sheets" in payload or "outline" in payload:
            blocks = [{"kind": "structure", "source": source_ref(payload), "data": payload.get("sheets", payload.get("outline"))}]
        elif payload.get("type") == "pdf" and "pages" in payload:
            data = {"page_count": payload.get("page_count"), "pages": payload["pages"], "bookmarks": payload.get("bookmarks", [])}
            blocks = [{"kind": "structure", "source": source_ref(payload), "data": data}]
        else:
            raise ValueError("Unrecognized reader output")
        warnings = []
        if payload.get("truncated"):
            warnings.append("Output was truncated by a configured safety limit.")
        if payload.get("pages_without_text"):
            pages = ", ".join(str(page) for page in payload["pages_without_text"])
            warnings.append(f"No text could be extracted from page(s) {pages}; they may be scanned images.")
        if payload.get("note"):
            warnings.append(payload["note"])
        emit({
            "schema_version": "1.0", "query": args.query,
            "documents": [{"path": payload.get("document", ""), "type": payload.get("type", "unknown")}],
            "blocks": blocks, "warnings": warnings,
        }, args.output)
        return 0
    except Exception as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())

