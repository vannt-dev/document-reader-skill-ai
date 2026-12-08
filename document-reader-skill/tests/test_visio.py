"""Visio drawings: .vsdx pages as text, connectors as edges, and the cache and search on them.

The fixtures are written here part by part, laid out as Visio 2013 and later save them.
"""

import json
import os
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

import build_cache
import index_documents
import office_formats
import read_visio
import requirement_trace
import visio_text

SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
V_NS = "http://schemas.microsoft.com/office/visio/2012/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
PAGE_REL = "http://schemas.microsoft.com/visio/2010/relationships/page"
MASTER_REL = "http://schemas.microsoft.com/visio/2010/relationships/master"


def cell(name, value, unit=None):
    return f'<Cell N="{name}" V="{value}"' + (f' U="{unit}"' if unit else "") + "/>"


def shape(shape_id, text=None, x=None, y=None, master=None, master_shape=None, name=None,
          data=(), links=(), children=(), extra=""):
    """One <Shape>: `data` is (row, label, value) triples, a None label leaving the Label cell
    out (it then comes from the master); `links` is (description, address) pairs."""
    attributes = f'ID="{shape_id}" Type="{"Group" if children else "Shape"}"'
    if name:
        attributes += f' NameU="{name}" Name="{name}"'
    if master is not None:
        attributes += f' Master="{master}"'
    if master_shape is not None:
        attributes += f' MasterShape="{master_shape}"'
    body = (cell("PinX", x) if x is not None else "") + (cell("PinY", y) if y is not None else "")
    body += extra
    if data:
        rows = "".join(
            f'<Row N="{row}">' + (cell("Label", label) if label is not None else "")
            + (cell("Value", value, "STR") if value is not None else "") + "</Row>"
            for row, label, value in data
        )
        body += f'<Section N="Property">{rows}</Section>'
    if links:
        rows = "".join(
            f'<Row N="Row_{number}">{cell("Description", description)}{cell("Address", address)}</Row>'
            for number, (description, address) in enumerate(links, 1)
        )
        body += f'<Section N="Hyperlink">{rows}</Section>'
    if children:
        body += "<Shapes>" + "".join(children) + "</Shapes>"
    if text is not None:
        body += f"<Text>{text}</Text>"
    return f"<Shape {attributes}>{body}</Shape>"


def connect(connector, begin=None, end=None):
    """The <Connect> rows gluing a connector's begin and end to shapes."""
    rows = ""
    if begin is not None:
        rows += f'<Connect FromSheet="{connector}" FromCell="BeginX" FromPart="9" ToSheet="{begin}" ToCell="PinX" ToPart="3"/>'
    if end is not None:
        rows += f'<Connect FromSheet="{connector}" FromCell="EndX" FromPart="12" ToSheet="{end}" ToCell="PinX" ToPart="3"/>'
    return rows


def page_xml(shapes, connects=""):
    return (
        f'<?xml version="1.0" encoding="utf-8"?><PageContents xmlns="{V_NS}" xmlns:r="{R_NS}" xml:space="preserve">'
        f"<Shapes>{''.join(shapes)}</Shapes>" + (f"<Connects>{connects}</Connects>" if connects else "")
        + "</PageContents>"
    )


def rels(targets, kind):
    rows = "".join(
        f'<Relationship Id="rId{number}" Type="{kind}" Target="{target}"/>' for number, target in enumerate(targets, 1)
    )
    return f'<?xml version="1.0" encoding="utf-8"?><Relationships xmlns="{PKG_NS}">{rows}</Relationships>'


def write_vsdx(path, pages, masters=(), comments=None, authors=("Lan",)):
    """`pages` is (name, page XML) pairs, or (name, page XML, background) triples; `masters` is
    (id, name, master XML) triples; `comments` is (page id, shape id, author id, date, text)."""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        archive.writestr("visio/document.xml", f'<?xml version="1.0"?><VisioDocument xmlns="{V_NS}"/>')
        entries = ""
        # The part names are not in page order on purpose: the order is the one pages.xml gives.
        targets = []
        for number, page in enumerate(pages):
            name, xml = page[0], page[1]
            background = ' Background="1"' if len(page) > 2 and page[2] else ""
            target = f"page{len(pages) - number}.xml"
            targets.append(target)
            archive.writestr(f"visio/pages/{target}", xml)
            entries += f'<Page ID="{number * 4}" NameU="{name}" Name="{name}"{background}><Rel r:id="rId{number + 1}"/></Page>'
        archive.writestr(
            "visio/pages/pages.xml",
            f'<?xml version="1.0" encoding="utf-8"?><Pages xmlns="{V_NS}" xmlns:r="{R_NS}">{entries}</Pages>',
        )
        archive.writestr("visio/pages/_rels/pages.xml.rels", rels(targets, PAGE_REL))
        if masters:
            entries = "".join(
                f'<Master ID="{master_id}" NameU="{name}" Name="{name}"><Rel r:id="rId{number}"/></Master>'
                for number, (master_id, name, _) in enumerate(masters, 1)
            )
            archive.writestr(
                "visio/masters/masters.xml",
                f'<?xml version="1.0" encoding="utf-8"?><Masters xmlns="{V_NS}" xmlns:r="{R_NS}">{entries}</Masters>',
            )
            archive.writestr(
                "visio/masters/_rels/masters.xml.rels",
                rels([f"master{number}.xml" for number in range(1, len(masters) + 1)], MASTER_REL),
            )
            for number, (_, _, xml) in enumerate(masters, 1):
                archive.writestr(f"visio/masters/master{number}.xml", xml)
        if comments:
            author_list = "".join(f'<AuthorEntry Name="{name}" Initials="X" ID="{number}"/>' for number, name in enumerate(authors))
            entries = "".join(
                f'<CommentEntry AuthorID="{author}" PageID="{page_id}" ShapeID="{shape_id}" Date="{date}" CommentID="{number}">{text}</CommentEntry>'
                for number, (page_id, shape_id, author, date, text) in enumerate(comments)
            )
            archive.writestr(
                "visio/comments.xml",
                f'<?xml version="1.0" encoding="utf-8"?><Comments xmlns="{V_NS}"><AuthorList>{author_list}</AuthorList>'
                f"<CommentList>{entries}</CommentList></Comments>",
            )
    return path


def master_xml(shapes):
    return f'<?xml version="1.0" encoding="utf-8"?><MasterContents xmlns="{V_NS}"><Shapes>{"".join(shapes)}</Shapes></MasterContents>'


MASTERS = [
    # The Process master gives its shapes an Owner field (label only) and a default position.
    # A field hidden from Visio's users (Invisible) is left out too.
    ("2", "Process", master_xml([shape(
        5, x=1, y=1, data=[("Owner", "Owner", None), ("Status", "Status", "draft")],
        extra='<Section N="Property"><Row N="Code">' + cell("Label", "Code") + cell("Value", "X1")
        + cell("Invisible", 1) + "</Row></Section>",
    )])),
    ("3", "Decision", master_xml([shape(5, x=1, y=1)])),
    ("4", "Dynamic connector", master_xml([shape(5, extra=cell("BeginX", 0) + cell("EndX", 1))])),
]


def flow_page():
    """A login flowchart, its shapes written out of reading order."""
    shapes = [
        shape(3, "Valid password?", 4.25, 6.5, master=3, name="Decision"),
        shape(1, "Start", 4.25, 9, master=2, name="Process", data=[("Owner", None, "Lan")]),
        shape(2, "REQ-7 Lock the account after 5 failures", 1.5, 6.5, master=2, name="Process.4",
              links=[("Policy", "https://example.com/policy")]),
        shape(4, "Home", 7, 6.5, name="Sheet.4"),
        shape(10, None, 4.25, 7.7, master=4, name="Dynamic connector"),
        shape(11, "yes", 5.6, 6.5, master=4, name="Dynamic connector.11"),
        shape(12, "no", 2.9, 6.5, master=4, name="Dynamic connector.12"),
        shape(13, "REQ-7 retry", 2, 5, master=4, name="Dynamic connector.13"),
    ]
    connects = connect(10, 1, 3) + connect(11, 3, 4) + connect(12, 3, 2) + connect(13, 2, 1)
    return page_xml(shapes, connects)


@pytest.fixture
def sample_vsdx(tmp_path):
    group = shape(
        20, "Services", 4, 3, name="Container",
        children=[shape(22, "API", 2, 1), shape(21, "Web", 1, 1), shape(23, "DB", 1, 0.2)],
    )
    architecture = page_xml([group, shape(30, "Client", 4, 5), shape(31, "HTTPS", 4, 4.2, data=[("Row_1", "Protocol", "TLS 1.3")])],
                            connect(31, 30, 21))
    return write_vsdx(
        tmp_path / "flows.vsdx",
        [("Login flow", flow_page()), ("Architecture", architecture)],
        masters=MASTERS,
        comments=[(0, 1, 0, "2026-01-02T10:00:00", "Is this the first step?"), (4, 0, 0, "2026-01-03T09:00:00", "Draft")],
    )


def test_shapes_are_read_top_to_bottom_then_left_to_right(sample_vsdx):
    document = visio_text.visio_document(sample_vsdx)
    login = document["pages"][0]
    assert [page["name"] for page in document["pages"]] == ["Login flow", "Architecture"]
    assert [entry["text"] for entry in login["shapes"]] == [
        "Start", "REQ-7 Lock the account after 5 failures", "Valid password?", "Home",
    ]
    assert document["warnings"] == []


def test_master_names_shape_data_and_links_are_kept(sample_vsdx):
    login = visio_text.visio_document(sample_vsdx)["pages"][0]
    start, lock, decision, home = login["shapes"]
    assert start["name"] == "Process" and decision["name"] == "Decision"
    # The label comes from the master, the value from the shape; a field with no value is left out.
    assert start["data"] == [{"label": "Owner", "value": "Lan"}, {"label": "Status", "value": "draft"}]
    assert lock["data"] == [{"label": "Status", "value": "draft"}]
    assert lock["links"] == [{"description": "Policy", "address": "https://example.com/policy"}]
    # A name Visio made up (Sheet.4) says nothing.
    assert home["name"] is None


def test_connectors_become_edges_with_their_labels(sample_vsdx):
    login = visio_text.visio_document(sample_vsdx)["pages"][0]
    edges = [(edge["from"], edge["to"], edge["label"]) for edge in login["connections"]]
    assert edges == [
        ("Start", "Valid password?", None),
        ("REQ-7 Lock the account after 5 failures", "Start", "REQ-7 retry"),
        ("Valid password?", "REQ-7 Lock the account after 5 failures", "no"),
        ("Valid password?", "Home", "yes"),
    ]
    text = visio_text.visio_render(login)
    assert '"Valid password?" -> "Home" (yes)' in text
    assert '"Start" -> "Valid password?"\n' in text
    assert "Dynamic connector" not in text


def test_groups_are_read_inside_out_and_edges_reach_into_them(sample_vsdx):
    architecture = visio_text.visio_document(sample_vsdx)["pages"][1]
    assert [(entry["text"], entry["depth"]) for entry in architecture["shapes"]] == [
        ("Client", 0), ("Services", 0), ("Web", 1), ("API", 1), ("DB", 1),
    ]
    assert architecture["connections"] == [
        {"from": "Client", "to": "Web", "label": "HTTPS", "data": [{"label": "Protocol", "value": "TLS 1.3"}]},
    ]
    text = visio_text.visio_render(architecture)
    assert "Services [Container]\n\n  Web\n\n  API" in text
    assert '"Client" -> "Web" (HTTPS)\n  Protocol: TLS 1.3' in text


def test_the_rendered_page_has_data_links_and_comments(sample_vsdx):
    document = visio_text.visio_document(sample_vsdx)
    text = visio_text.visio_render(document["pages"][0])
    assert text.startswith("Start [Process]\n  Owner: Lan\n  Status: draft\n\nREQ-7 Lock the account after 5 failures [Process]")
    assert "  Link: Policy (https://example.com/policy)" in text
    assert 'Comments:\nLan (2026-01-02) on "Start": Is this the first step?' in text
    assert "Comments:\nLan (2026-01-03): Draft" in visio_text.visio_render(document["pages"][1])


def test_text_with_fields_and_line_breaks(tmp_path):
    text = 'Line one<cp IX="0"/> Line <fld IX="0">two</fld>\n'
    path = write_vsdx(tmp_path / "t.vsdx", [("P", page_xml([shape(1, text, 1, 1)]))])
    assert visio_text.visio_document(path)["pages"][0]["shapes"][0]["text"] == "Line one\nLine two"


def test_a_malformed_page_is_a_warning_and_the_others_are_read(tmp_path):
    path = write_vsdx(tmp_path / "broken.vsdx", [
        ("Good", page_xml([shape(1, "Kept", 1, 1)])),
        ("Bad", "<PageContents><Shapes><Shape ID='1'>"),
        ("Also good", page_xml([shape(1, "Also kept", 1, 1)])),
    ])
    document = visio_text.visio_document(path)
    assert [page["name"] for page in document["pages"]] == ["Good", "Bad", "Also good"]
    assert document["pages"][1]["shapes"] == [] and "could not be read" in document["pages"][1]["warning"]
    assert len(document["warnings"]) == 1 and "Bad" in document["warnings"][0]
    assert document["pages"][2]["shapes"][0]["text"] == "Also kept"


def test_damaged_masters_and_a_damaged_part_are_warnings(tmp_path):
    deflated = write_vsdx(tmp_path / "deflated.vsdx", [
        ("Good", page_xml([shape(1, "Kept", 1, 1, master=2)])),
        ("Corrupt", page_xml([shape(1, "MARKER-TEXT", 1, 1)])),
    ], masters=[("2", "Process", "<MasterContents>")])
    # Stored, not deflated, so one byte of the second page can be changed in the archive:
    # its checksum then no longer matches.
    path = tmp_path / "damaged.vsdx"
    with zipfile.ZipFile(deflated) as source, zipfile.ZipFile(path, "w") as target:
        for info in source.infolist():
            target.writestr(info.filename, source.read(info), compress_type=zipfile.ZIP_STORED)
    path.write_bytes(path.read_bytes().replace(b"MARKER-TEXT", b"MARKER-TEXX"))
    document = visio_text.visio_document(path)
    assert document["pages"][0]["shapes"][0]["text"] == "Kept"
    # The master list still names it; only what the master's shapes hold is lost.
    assert document["pages"][0]["shapes"][0]["name"] == "Process"
    assert any("Process" in warning for warning in document["warnings"])
    assert "damaged" in document["pages"][1]["warning"]


def test_pages_pointing_at_one_part_are_read_once(tmp_path):
    path = write_vsdx(tmp_path / "shared.vsdx", [("One", page_xml([shape(1, "A", 1, 1)]))])
    with zipfile.ZipFile(path) as archive:
        parts = {info.filename: archive.read(info) for info in archive.infolist()}
    entry = '<Page ID="{0}" Name="Copy {0}"><Rel r:id="rId1"/></Page>'
    parts["visio/pages/pages.xml"] = parts["visio/pages/pages.xml"].replace(
        b"</Pages>", "".join(entry.format(number) for number in range(1, 4)).encode() + b"</Pages>"
    )
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)
    document = visio_text.visio_document(path)
    assert [len(page["shapes"]) for page in document["pages"]] == [1, 0, 0, 0]
    assert len(document["warnings"]) == 3 and "earlier page" in document["warnings"][0]


def test_a_background_page_is_marked(tmp_path):
    path = write_vsdx(tmp_path / "b.vsdx", [("Front", page_xml([shape(1, "A", 1, 1)])),
                                             ("Frame", page_xml([shape(1, "Logo", 1, 1)]), True)])
    pages = visio_text.visio_document(path)["pages"]
    assert [page["background"] for page in pages] == [False, True]


def test_a_dtd_is_refused(tmp_path):
    xml = '<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "aaaa">]><PageContents/>'
    path = write_vsdx(tmp_path / "dtd.vsdx", [("P", xml)])
    document = visio_text.visio_document(path)
    assert "DTD" in document["warnings"][0]


def test_groups_nested_too_deep_stop_with_a_warning(tmp_path, monkeypatch):
    monkeypatch.setattr(visio_text, "MAX_DEPTH", 3)
    inner = shape(9, "deepest", 1, 1)
    for number in range(8, 3, -1):
        inner = shape(number, f"level {number}", 1, 1, children=[inner])
    path = write_vsdx(tmp_path / "deep.vsdx", [("P", page_xml([inner]))])
    document = visio_text.visio_document(path)
    assert "deepest" not in [entry["text"] for entry in document["pages"][0]["shapes"]]
    assert any("nested" in warning for warning in document["warnings"])


def test_too_many_shapes_stop_with_a_warning(tmp_path, monkeypatch):
    monkeypatch.setattr(visio_text, "MAX_SHAPES", 5)
    path = write_vsdx(tmp_path / "many.vsdx", [("P", page_xml([shape(n, f"s{n}", n, 1) for n in range(1, 20)]))])
    document = visio_text.visio_document(path)
    assert len(document["pages"][0]["shapes"]) == 5
    assert any("shapes" in warning for warning in document["warnings"])


def test_not_a_visio_file_says_so(tmp_path):
    path = tmp_path / "fake.vsdx"
    path.write_bytes(b"not a zip")
    with pytest.raises(ValueError, match="Visio"):
        visio_text.visio_document(path)
    empty = tmp_path / "empty.vsdx"
    with zipfile.ZipFile(empty, "w") as archive:
        archive.writestr("word/document.xml", "<x/>")
    with pytest.raises(ValueError, match="pages.xml"):
        visio_text.visio_document(empty)


def test_read_visio_reads_a_range_of_pages_and_an_outline(sample_vsdx):
    result = read_visio.read(sample_vsdx, "2", 12000)
    assert result["type"] == "visio" and result["source"] == {"start_page": 2, "end_page": 2}
    assert result["content"].startswith("--- page 2: Architecture ---\nClient")
    outline = read_visio.outline(sample_vsdx)
    assert outline["page_count"] == 2
    assert outline["outline"][0] == {"page": 1, "name": "Login flow", "background": False, "shapes": 4, "connections": 4}


def test_read_visio_cli_writes_json(sample_vsdx):
    done = subprocess.run(
        [sys.executable, str(SCRIPTS / "read_visio.py"), str(sample_vsdx), "--pages", "1"],
        capture_output=True, env={**os.environ, "PYTHONPATH": str(SCRIPTS)},
    )
    assert done.returncode == 0, done.stderr
    payload = json.loads(done.stdout.decode("utf-8"))
    assert '"Valid password?" -> "Home" (yes)' in payload["content"]


def test_search_document_finds_text_in_a_diagram(sample_vsdx):
    done = subprocess.run(
        [sys.executable, str(SCRIPTS / "search_document.py"), str(sample_vsdx), "TLS"],
        capture_output=True, env={**os.environ, "PYTHONPATH": str(SCRIPTS)},
    )
    assert done.returncode == 0, done.stderr
    payload = json.loads(done.stdout.decode("utf-8"))
    assert payload["type"] == "visio"
    assert [(match["page"], match["name"]) for match in payload["matches"]] == [(2, "Architecture")]


def test_index_and_cache_take_a_vsdx(tmp_path, sample_vsdx, manifest_for):
    cache_dir = tmp_path / ".document-reader"
    index = build_cache.build(manifest_for([sample_vsdx], cache_dir), cache_dir, window=500)
    entry = index["documents"][0]
    assert entry["type"] == "visio" and "error" not in entry
    assert [block["block_id"] for block in entry["blocks"]] == ["page-1", "page-2"]
    payload = json.loads((cache_dir / "cache" / f"{entry['doc_id']}.json").read_text(encoding="utf-8"))
    assert payload["blocks"][0]["ref"] == {"page": 1, "name": "Login flow"}
    assert payload["blocks"][0]["label"] == "Login flow"
    structure = index_documents.visio_metadata(sample_vsdx, 200)
    assert structure["page_count"] == 2 and structure["pages"][1] == {"page": 2, "name": "Architecture"}


def test_a_requirement_in_a_diagram_is_found_once_with_its_citations(tmp_path, sample_vsdx, manifest_for):
    cache_dir = tmp_path / ".document-reader"
    build_cache.build(manifest_for([sample_vsdx], cache_dir), cache_dir, window=500)
    found = requirement_trace.lookup(cache_dir, "REQ-7")
    assert len(found["definitions"]) == 1, found
    definition = found["definitions"][0]
    assert definition["ref"] == {"page": 1, "name": "Login flow"}
    assert definition["text"].startswith("REQ-7 Lock the account after 5 failures [Process]")
    # The edges into and out of the shape, and the connector named after it, cite it.
    assert len(found["citations"]) >= 2
    assert all(citation["text"].startswith('"') for citation in found["citations"])
    assert not any("places" in warning for warning in found["warnings"])


def test_a_broken_page_is_recorded_in_the_cache(tmp_path, manifest_for):
    path = write_vsdx(tmp_path / "broken.vsdx", [
        ("Good", page_xml([shape(1, "Kept", 1, 1)])), ("Bad", "<PageContents>"),
    ])
    cache_dir = tmp_path / ".document-reader"
    build_cache.build(manifest_for([path], cache_dir), cache_dir, window=500)
    payload = json.loads((cache_dir / "cache" / "broken-vsdx.json").read_text(encoding="utf-8"))
    assert [block["block_id"] for block in payload["blocks"]] == ["page-1"]
    assert "Bad" in payload["warnings"][0]


# --- old binary .vsd ------------------------------------------------------------


ODG = (
    '<?xml version="1.0" encoding="UTF-8"?><office:document-content '
    'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
    'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" office:version="1.3">'
    "<office:body><office:drawing>"
    '<draw:page draw:name="Login flow"><draw:custom-shape><text:p>Start</text:p></draw:custom-shape>'
    "<draw:g><draw:custom-shape><text:p>REQ-9 Check the password</text:p></draw:custom-shape></draw:g></draw:page>"
    '<draw:page draw:name="Notes"><draw:frame><draw:text-box><text:p>Second page</text:p></draw:text-box></draw:frame></draw:page>'
    "</office:drawing></office:body></office:document-content>"
)


def _old_vsd(tmp_path):
    path = tmp_path / "old.vsd"
    path.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1 old Visio file")
    return path


def test_without_libreoffice_an_old_vsd_says_what_to_do(tmp_path, monkeypatch):
    monkeypatch.setattr(office_formats, "find_soffice", lambda: None)
    with pytest.raises(ValueError) as caught:
        visio_text.visio_document(_old_vsd(tmp_path))
    message = str(caught.value)
    assert "LibreOffice" in message and "save it as .vsdx" in message


def test_an_old_vsd_is_read_through_a_drawing_libreoffice_converts(tmp_path, monkeypatch):
    drawing = tmp_path / "converted.odg"
    with zipfile.ZipFile(drawing, "w") as archive:
        archive.writestr("mimetype", "application/vnd.oasis.opendocument.graphics")
        archive.writestr("content.xml", ODG)
    commands = []

    def fake(command, log, timeout):
        commands.append(command)
        outdir = Path(command[command.index("--outdir") + 1])
        outdir.mkdir(parents=True, exist_ok=True)
        target = command[command.index("--convert-to") + 1]
        (outdir / f"{Path(command[-1]).stem}.{target}").write_bytes(drawing.read_bytes())
        return 0

    monkeypatch.setattr(office_formats, "find_soffice", lambda: "soffice")
    monkeypatch.setattr(office_formats, "_run_soffice", fake)
    document = visio_text.visio_document(_old_vsd(tmp_path))
    assert commands[0][commands[0].index("--convert-to") + 1] == "odg"
    assert [page["name"] for page in document["pages"]] == ["Login flow", "Notes"]
    assert [entry["text"] for entry in document["pages"][0]["shapes"]] == ["Start", "REQ-9 Check the password"]
    assert any("connections" in warning for warning in document["warnings"])
