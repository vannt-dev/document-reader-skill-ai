"""Footnotes, endnotes, headers and footers of .docx files."""

import json
import subprocess
import sys
from pathlib import Path

import build_cache
import doc_text
import query_cache
import read_docx
import requirement_trace
from conftest import W_NS, docx_paragraph, write_docx

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
HEADING_STYLE = '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/></w:style>'


def note_reference(kind, note_id):
    return f'<w:r><w:{kind}Reference w:id="{note_id}"/></w:r>'


def run(text):
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


def notes_part(kind, notes):
    """footnotes.xml or endnotes.xml with Word's two separators and the given notes."""
    body = (
        f'<w:{kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:{kind}>'
        f'<w:{kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:{kind}>'
    )
    for note_id, text in notes.items():
        body += (
            f'<w:{kind} w:id="{note_id}"><w:p><w:r><w:{kind}Ref/></w:r>{run(" " + text)}</w:p></w:{kind}>'
        )
    return f'<?xml version="1.0" encoding="UTF-8"?><w:{kind}s xmlns:w="{W_NS}">{body}</w:{kind}s>'


def header_part(tag, text):
    return (
        f'<?xml version="1.0" encoding="UTF-8"?><w:{tag} xmlns:w="{W_NS}">'
        f"{docx_paragraph(text)}<w:p/></w:{tag}>"
    )


def relationships(*targets):
    body = "".join(
        f'<Relationship Id="{rid}" Type="{R_NS}/{kind}" Target="{target}"/>' for rid, kind, target in targets
    )
    return f'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="{REL_NS}">{body}</Relationships>'


BODY = (
    docx_paragraph("Login", "H1")
    + "<w:p>" + run("REQ-1 Users log in") + note_reference("footnote", 2) + run(".") + "</w:p>"
    + "<w:p>" + run("Sessions expire") + note_reference("endnote", 1) + run(" after 30 minutes.")
    + f'<w:del w:id="9" w:author="Lan" w:date="2026-11-01T00:00:00Z">{note_reference("footnote", 4)}</w:del>'
    + "</w:p>"
    + "<w:tbl><w:tr><w:tc>" + docx_paragraph("Attempts") + "</w:tc><w:tc>"
    + "<w:p>" + run("5") + note_reference("footnote", 3) + "</w:p></w:tc></w:tr></w:tbl>"
    + docx_paragraph("Logout", "H1")
    + docx_paragraph("REQ-2 Users log out.")
    + f'<w:sectPr xmlns:r="{R_NS}"><w:headerReference w:type="default" r:id="rIdH1"/>'
    '<w:headerReference w:type="first" r:id="rIdH2"/><w:footerReference w:type="default" r:id="rIdF1"/>'
    "<w:titlePg/></w:sectPr>"
)


def write_noted(path):
    return write_docx(path, BODY, HEADING_STYLE, parts={
        "word/footnotes.xml": notes_part("footnote", {
            2: "Per account, not per device.", 3: "Counted per day.", 4: "Deleted note.",
        }),
        "word/endnotes.xml": notes_part("endnote", {1: "See REQ-9 for the timeout."}),
        "word/header1.xml": header_part("hdr", "ACME SRS v1.2 Confidential"),
        "word/header2.xml": header_part("hdr", "ACME SRS v1.2 Confidential"),
        "word/footer1.xml": header_part("ftr", "Owner: Lan"),
        "word/_rels/document.xml.rels": relationships(
            ("rIdH1", "header", "header1.xml"), ("rIdH2", "header", "header2.xml"),
            ("rIdF1", "footer", "footer1.xml"), ("rIdN1", "footnotes", "footnotes.xml"),
        ),
    })


def test_items_keep_their_text_and_numbers(tmp_path):
    items = doc_text.docx_items(write_noted(tmp_path / "spec.docx"))
    assert [item["text"] for item in items] == [
        "Login", "REQ-1 Users log in.", "Sessions expire after 30 minutes.", "Attempts | 5",
        "Logout", "REQ-2 Users log out.",
    ]
    assert [item["index"] for item in items] == [1, 2, 3, 4, 5, 6]
    assert items[1]["notes"] == [{"kind": "footnote", "number": 1, "text": "Per account, not per device."}]
    assert "notes" not in items[0] and "notes" not in items[5]


def test_render_marks_each_note_and_lists_it_after_the_text(tmp_path):
    items = doc_text.docx_items(write_noted(tmp_path / "spec.docx"))
    assert doc_text.docx_render(items[:4]).splitlines() == [
        "# Login",
        "REQ-1 Users log in[footnote 1].",
        "Sessions expire[endnote 1] after 30 minutes.",
        "Attempts | 5[footnote 2]",
        "",
        "Footnote 1: Per account, not per device.",
        "Endnote 1: See REQ-9 for the timeout.",
        "Footnote 2: Counted per day.",
    ]
    # A note whose reference was deleted with tracking is not shown; the deletion still is.
    rendered = doc_text.docx_render(items, show_changes=True)
    assert "Deleted note." not in rendered and "Deleted note." not in doc_text.docx_render(items)
    assert doc_text.docx_render(items[4:]) == "# Logout\nREQ-2 Users log out."


def test_a_note_in_a_changed_paragraph_keeps_its_mark_in_the_tracked_text(tmp_path):
    body = (
        "<w:p>" + run("Lock after")
        + f'<w:ins w:id="1" w:author="Lan" w:date="2026-11-01T00:00:00Z">{run(" 5 attempts")}</w:ins>'
        + note_reference("footnote", 2) + "</w:p>"
    )
    path = write_docx(tmp_path / "changed.docx", body, parts={
        "word/footnotes.xml": notes_part("footnote", {2: "Counted per day."}),
    })
    items = doc_text.docx_items(path)
    assert doc_text.docx_render(items, show_changes=True).splitlines() == [
        "Lock after{++ 5 attempts++}[footnote 1]", "", "Footnote 1: Counted per day.",
    ]


def test_headers_and_footers_are_read_once_each(tmp_path):
    parts = doc_text.docx_headers_footers(write_noted(tmp_path / "spec.docx"))
    assert parts == {"headers": ["ACME SRS v1.2 Confidential"], "footers": ["Owner: Lan"]}
    plain = write_docx(tmp_path / "plain.docx", docx_paragraph("Only text."))
    assert doc_text.docx_headers_footers(plain) == {}


def test_read_docx_shows_notes_and_headers(tmp_path):
    path = write_noted(tmp_path / "spec.docx")
    outline = read_docx.outline(path)
    assert outline["footnote_count"] == 2 and outline["endnote_count"] == 1
    assert outline["headers"] == ["ACME SRS v1.2 Confidential"] and outline["footers"] == ["Owner: Lan"]

    whole = read_docx.read(path, None, None, None, 12000)
    assert "REQ-1 Users log in[footnote 1]." in whole["content"]
    assert "Footnote 1: Per account, not per device." in whole["content"]
    assert whole["headers"] == ["ACME SRS v1.2 Confidential"] and whole["footers"] == ["Owner: Lan"]

    logout = read_docx.read(path, "Logout", None, None, 12000)
    assert logout["content"] == "# Logout\nREQ-2 Users log out."
    assert "headers" not in logout and "footers" not in logout

    plain = write_docx(tmp_path / "plain.docx", docx_paragraph("Only text."))
    assert set(read_docx.outline(plain)) == {"document", "type", "paragraph_count", "table_rows", "outline"}


def test_search_finds_words_in_notes_and_headers(tmp_path):
    path = write_noted(tmp_path / "spec.docx")

    def search(query):
        done = subprocess.run(
            [sys.executable, str(SCRIPTS / "search_document.py"), str(path), query, "--context-lines", "0"],
            capture_output=True, check=True,
        )
        return json.loads(done.stdout.decode("utf-8"))["matches"]

    found = search("per device")
    assert [match.get("paragraph") for match in found] == [2]
    assert "Footnote 1: Per account, not per device." in found[0]["text"]
    assert search("Confidential") == [{"part": "header", "text": "ACME SRS v1.2 Confidential"}]
    assert search("Owner") == [{"part": "footer", "text": "Owner: Lan"}]


def test_cache_holds_notes_in_their_section_and_a_header_block(tmp_path):
    path = write_noted(tmp_path / "spec.docx")
    blocks = build_cache.extract_docx(path)
    by_label = {block["label"]: block for block in blocks}
    assert "Footnote 1: Per account, not per device." in by_label["Login"]["content"]["text"]
    assert "Footnote" not in by_label["Logout"]["content"]["text"]
    assert by_label["Headers and footers"] == {
        "block_id": "headers-and-footers",
        "ref": {"part": "headers and footers"},
        "label": "Headers and footers",
        "content": {"text": "Header: ACME SRS v1.2 Confidential\nFooter: Owner: Lan"},
    }


def test_cache_search_and_requirement_lookup_see_the_notes(tmp_path):
    folder = tmp_path / "docs"
    folder.mkdir()
    write_noted(folder / "spec.docx")
    manifest = tmp_path / "manifest.json"
    subprocess.run(
        [sys.executable, str(SCRIPTS / "index_documents.py"), str(folder), "--output", str(manifest)],
        capture_output=True, check=True,
    )
    cache_dir = tmp_path / ".document-reader"
    build_cache.build(manifest, cache_dir, window=500)
    results = query_cache.query(cache_dir, keyword="per device")["results"]
    assert [result["label"] for result in results] == ["Login"]
    assert [result["label"] for result in query_cache.query(cache_dir, keyword="Confidential")["results"]] == [
        "Headers and footers",
    ]
    cited = requirement_trace.lookup(cache_dir, "REQ-9")
    assert [place["label"] for place in cited["citations"]] == ["Login"]


def test_a_changed_row_keeps_the_note_mark_of_another_cell(tmp_path):
    body = (
        "<w:tbl><w:tr><w:tc><w:p>"
        + f'<w:ins w:id="1" w:author="Lan" w:date="2026-11-01T00:00:00Z">{run("Attempts")}</w:ins>'
        + "</w:p></w:tc><w:tc><w:p>" + run("5") + note_reference("footnote", 2) + "</w:p></w:tc></w:tr></w:tbl>"
    )
    path = write_docx(tmp_path / "row.docx", body, parts={
        "word/footnotes.xml": notes_part("footnote", {2: "Counted per day."}),
    })
    items = doc_text.docx_items(path)
    assert doc_text.docx_render(items, show_changes=True).splitlines()[0] == "{++Attempts++} | 5[footnote 1]"


def test_a_file_that_is_not_a_zip_has_no_headers(tmp_path):
    old = tmp_path / "old.doc"
    old.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1 old binary Office file")
    assert doc_text.docx_headers_footers(old) == {}
