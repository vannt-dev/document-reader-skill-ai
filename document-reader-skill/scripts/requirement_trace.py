"""Where a requirement ID is defined and where it is cited. Pure; reads the cache, no Office library.

A requirement is defined where `cache_changes` keys one: a line, list item, heading or Markdown
table row that starts with its ID (running to the next blank line, heading or ID), or a table row
(Excel, CSV, PDF table) whose ID cell holds it. Every other place the ID appears is a citation:
a sentence, another requirement's text, another cell of a row (`TC-5 | REQ-12` cites REQ-12).
An ID matches only as a whole: `FR-3` is not found inside `FR-3.1`, nor `REQ-1` inside `REQ-10`.

Without a cache, the documents listed in the manifest are read directly, which is slower.
"""

from __future__ import annotations

import json
import re
from pathlib import Path

from cache_changes import DEFAULT_ID_PATTERN, LEADER, MAX_EXCERPT_CHARS, row_requirement, text_requirements
from cache_common import column_letter, doc_id_for, unique_doc_id

# A citation keeps its line; a long line is cut to this many characters.
MAX_LINE_CHARS = 300
# The citations shown with each ID of `check`; `citation_count` stays exact.
CHECK_CITATIONS = 5
# The number that ends an ID, removed to name the kind of ID it is: REQ-12 -> REQ.
TRAILING_NUMBER = re.compile(r"[-_]?\d+(?:\.\d+)*$")


def lookup(cache_dir, requirement: str, id_pattern: str | None = None, doc: str | None = None,
           max_results: int = 50) -> dict:
    """Where `requirement` is defined (with its text) and every place that cites it."""
    documents, source, pattern_text, warnings = _documents(cache_dir, id_pattern, doc)
    return {
        "schema_version": "1.0",
        "query": {"requirement": requirement, "doc": doc, "id_pattern": pattern_text},
        "source": source,
        **trace(documents if source else None, requirement, pattern_text, warnings, max_results),
    }


def trace(documents: list | None, requirement: str, pattern_text: str, warnings: list[str],
          max_results: int = 50) -> dict:
    """`lookup` in documents already read, each an (entry, blocks, stale); None when there are none to read."""
    wanted = requirement.strip()
    pattern = re.compile(pattern_text)
    if not pattern.fullmatch(wanted) and not pattern.fullmatch(wanted.upper()):
        warnings.append(
            f"{wanted!r} does not match the requirement ID pattern {pattern_text!r}; "
            "pass --id-pattern for IDs of another form."
        )
    definitions, citations = [], []
    for found in _occurrences(documents or [], pattern):
        if found["requirement_id"].casefold() == wanted.casefold():
            (definitions if found["kind"] == "definition" else citations).append(found)
    if definitions or citations:
        wanted = (definitions or citations)[0]["requirement_id"]
    if documents is not None and not definitions:
        warnings.append(f"{wanted} is defined in no document read.")
    if len(definitions) > 1:
        warnings.append(f"{wanted} is defined in {len(definitions)} places; check which one is current.")
    truncated = len(definitions) + len(citations) > max_results
    definitions = definitions[:max_results]
    citations = citations[:max_results - len(definitions)]
    for entry in definitions + citations:
        _withhold_if_stale(entry, warnings)
        del entry["kind"], entry["requirement_id"]
    return {
        "requirement_id": wanted,
        "definitions": definitions,
        "citations": citations,
        "truncated": truncated,
        "warnings": sorted(set(warnings)),
    }


def check(cache_dir, id_pattern: str | None = None, doc: str | None = None, uncited: bool = False,
          max_results: int = 50) -> dict:
    """IDs cited somewhere but defined nowhere; with `uncited`, also IDs defined but never cited.

    A cited ID whose kind (`REQ` of `REQ-12`) no document defines at all is listed apart under
    `other_ids`: most such words are not requirements (`UTF-8`, `ISO-8601`, `SHA-256`).
    """
    documents, source, pattern_text, warnings = _documents(cache_dir, id_pattern, doc)
    pattern = re.compile(pattern_text)
    defined: dict[str, list[dict]] = {}
    cited: dict[str, list[dict]] = {}
    for found in _occurrences(documents, pattern):
        target = defined if found["kind"] == "definition" else cited
        target.setdefault(found["requirement_id"], []).append(found)

    kinds = {_kind(requirement) for requirement in defined}
    undefined, other_ids = [], {}
    for requirement, places in cited.items():
        if requirement in defined:
            continue
        if _kind(requirement) in kinds:
            undefined.append(_summary(requirement, "citation", places, warnings))
        else:
            other_ids.setdefault(_kind(requirement), []).append(requirement)
    summary = {"defined": len(defined), "cited": len(cited), "undefined": len(undefined)}
    result = {
        "schema_version": "1.0",
        "query": {"check_requirements": True, "doc": doc, "id_pattern": pattern_text, "uncited": uncited},
        "source": source,
        "summary": summary,
        "undefined": undefined[:max_results],
        "other_ids": {kind: sorted(ids) for kind, ids in sorted(other_ids.items())},
    }
    truncated = len(undefined) > max_results
    if uncited:
        never = [_summary(requirement, "definition", places, warnings)
                 for requirement, places in defined.items() if requirement not in cited]
        summary["uncited"] = len(never)
        budget = max(max_results - len(result["undefined"]), 0)
        result["uncited"] = never[:budget]
        truncated = truncated or len(never) > budget
    result["truncated"] = truncated
    result["warnings"] = sorted(set(warnings))
    return result


def _summary(requirement: str, kind: str, places: list[dict], warnings: list[str]) -> dict:
    shown = []
    for place in places[:CHECK_CITATIONS]:
        entry = {key: value for key, value in place.items() if key not in ("kind", "requirement_id")}
        _withhold_if_stale(entry, warnings)
        shown.append(entry)
    return {"requirement_id": requirement, f"{kind}_count": len(places), f"{kind}s": shown}


def _kind(requirement: str) -> str:
    return TRAILING_NUMBER.sub("", requirement)


def _withhold_if_stale(entry: dict, warnings: list[str]) -> None:
    """Like query_cache.py: a stale document's place is given, its old text is not."""
    if entry.get("stale"):
        entry.pop("text", None)
        warnings.append(f"{entry['doc_id']} is stale; rebuild with build_cache.py.")


def _documents(cache_dir, id_pattern, doc):
    """(documents, source, pattern, warnings); each document is (entry, blocks, stale).

    The cache when there is one, else the documents of the manifest read directly. The ID
    pattern is the one given, else the one build_cache.py was given, else the default.
    """
    cache_dir = Path(cache_dir)
    warnings: list[str] = []
    index, corrupt = _read_json(cache_dir / "index.json")
    if corrupt:
        warnings.append("index.json is unreadable; rebuild with build_cache.py.")
        return [], None, id_pattern or DEFAULT_ID_PATTERN, warnings
    manifest, manifest_corrupt = _read_json(cache_dir / "manifest.json")
    if index is None:
        pattern = id_pattern or DEFAULT_ID_PATTERN
        if manifest_corrupt or manifest is None:
            warnings.append(
                "No cache or manifest found; run index_documents.py and build_cache.py first."
            )
            return [], None, pattern, warnings
        warnings.append("No cache yet: the documents were read directly; build_cache.py makes this fast.")
        return _manifest_documents(manifest, doc, warnings), "documents", pattern, warnings

    hashes = {entry["path"]: entry.get("sha256", "") for entry in (manifest or {}).get("documents", [])}
    documents = []
    for entry in index.get("documents", []):
        if doc and entry["doc_id"] != doc:
            continue
        payload, unreadable = _read_json(cache_dir / "cache" / f"{entry['doc_id']}.json")
        if unreadable or payload is None:
            warnings.append(f"cache for {entry['doc_id']} is unreadable; rebuild with build_cache.py.")
            continue
        if "error" in payload:
            warnings.append(f"{entry['doc_id']} could not be read: {payload['error']}")
        current = hashes.get(entry["path"])
        stale = current is not None and current != entry.get("sha256")
        documents.append((entry, payload.get("blocks", []), stale))
    if doc and not documents:
        warnings.append(f"No document with doc_id {doc!r} in index.json.")
    return documents, "cache", id_pattern or index.get("id_pattern") or DEFAULT_ID_PATTERN, warnings


def _manifest_documents(manifest: dict, doc, warnings: list[str]) -> list:
    from build_cache import extract_blocks

    root = Path(manifest.get("requirements_root", "."))
    documents, used = [], set()
    for item in manifest.get("documents", []):
        doc_id = unique_doc_id(doc_id_for(item["path"]), used)
        if doc and doc_id != doc:
            continue
        try:
            blocks = extract_blocks(root / item["path"], item.get("type", "excel"), 500)
        except Exception as exc:  # noqa: BLE001 - one unreadable file does not stop the others
            warnings.append(f"{doc_id} could not be read: {exc}")
            continue
        documents.append(({"doc_id": doc_id, "path": item["path"]}, blocks, False))
    return documents


def _read_json(path: Path):
    if not path.is_file():
        return None, False
    try:
        return json.loads(path.read_text(encoding="utf-8")), False
    except (json.JSONDecodeError, OSError):
        return None, True


def _occurrences(documents, pattern: re.Pattern):
    """Every definition and citation of every ID, in document order."""
    # The ID as a whole: not inside a longer word or ID, and not cut short of one.
    finder = re.compile(rf"(?<![\w.-])(?:{pattern.pattern})(?!\w)(?![.-]\w)")
    for entry, blocks, stale in documents:
        for block in blocks:
            place = {"doc_id": entry["doc_id"], "path": entry["path"], "block_id": block["block_id"],
                     "label": block.get("label", "")}
            if stale:
                place["stale"] = True
            content, ref = block.get("content", {}), block.get("ref", {})
            if "rows" in content:
                yield from _row_occurrences(content, ref, place, pattern, finder)
            else:
                yield from _text_occurrences(content.get("text", ""), ref, place, pattern, finder)


def _text_occurrences(text: str, ref: dict, place: dict, pattern, finder):
    lines = text.splitlines()
    spans = []  # (first line, last line, id), 1-based lines of the block
    for requirement, line, body in text_requirements(text, pattern):
        spans.append((line, line + len(body.splitlines()) - 1, requirement))
        excerpt = body[:MAX_EXCERPT_CHARS]
        found = {**place, "kind": "definition", "requirement_id": requirement, "ref": ref,
                 "block_line": line, "text": excerpt}
        if len(body) > MAX_EXCERPT_CHARS:
            found["text_truncated"] = True
        yield found
    for number, line in enumerate(lines, 1):
        defining = next((span for span in spans if span[0] == number), None)
        within = next((span for span in reversed(spans) if span[0] <= number <= span[1]), None)
        for match in finder.finditer(line):
            requirement = match.group(0)
            if defining and match.start() == LEADER.match(line).end():
                continue  # the ID that opens its own definition
            if within and within[2] == requirement:
                continue  # a requirement repeating its own ID
            found = {**place, "kind": "citation", "requirement_id": requirement, "ref": ref,
                     "block_line": number, "text": line.strip()[:MAX_LINE_CHARS]}
            if within:
                found["in_requirement"] = within[2]
            yield found


def _row_occurrences(content: dict, ref: dict, place: dict, pattern, finder):
    headers = content.get("headers", [])
    for row in content.get("rows", []):
        cells = row.get("cells", [])
        values = [str(cell).strip() if cell is not None else "" for cell in cells]
        number = row.get("row")
        row_ref = {**{name: ref[name] for name in ("sheet", "page", "table") if name in ref}, "row": number}
        text = " | ".join(values)[:MAX_LINE_CHARS]
        owner = row_requirement(values, pattern)
        owner_cell = values.index(owner) if owner else None
        if owner:
            found = {**place, "kind": "definition", "requirement_id": owner, "ref": row_ref,
                     "headers": headers, "text": text}
            if "range" in ref:
                found["cell"] = f"{column_letter(owner_cell + 1)}{number}"
            yield found
        for column, value in enumerate(values):
            for match in finder.finditer(value):
                requirement = match.group(0)
                if column == owner_cell or requirement == owner:
                    continue
                found = {**place, "kind": "citation", "requirement_id": requirement, "ref": row_ref,
                         "text": text}
                if "range" in ref:  # an Excel sheet or a CSV file: name the cell
                    found["cell"] = f"{column_letter(column + 1)}{number}"
                if owner:
                    found["in_requirement"] = owner
                yield found
