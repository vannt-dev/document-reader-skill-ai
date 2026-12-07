import json
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

import pytest

import build_cache
import doc_text
import index_documents
import office_formats
import read_docx
import read_pptx
from conftest import docx_paragraph, pptx_shape, write_docx, write_pptx

SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
NAMESPACES = (
    'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
    'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
    'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" '
    'xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" '
    'xmlns:dc="http://purl.org/dc/elements/1.1/"'
)
MIMETYPES = {
    ".odt": "application/vnd.oasis.opendocument.text",
    ".ods": "application/vnd.oasis.opendocument.spreadsheet",
    ".odp": "application/vnd.oasis.opendocument.presentation",
}


def write_odf(path, body_xml):
    """A minimal OpenDocument file: the mimetype, stored first, and content.xml."""
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("mimetype", MIMETYPES[path.suffix], compress_type=zipfile.ZIP_STORED)
        archive.writestr(
            "content.xml",
            f'<?xml version="1.0" encoding="UTF-8"?><office:document-content {NAMESPACES} office:version="1.3">'
            f"<office:body>{body_xml}</office:body></office:document-content>",
            compress_type=zipfile.ZIP_DEFLATED,
        )
    return path


ODT_BODY = """<office:text>
<text:tracked-changes><text:changed-region text:id="c1"><text:deletion>
<text:p>Deleted words.</text:p></text:deletion></text:changed-region></text:tracked-changes>
<text:p>Preamble.</text:p>
<text:h text:outline-level="1">Đăng nhập</text:h>
<text:p>REQ-1 Users<text:s text:c="3"/>log in.<office:annotation><dc:creator>Lan</dc:creator>
<text:p>Is this final?</text:p></office:annotation><text:line-break/>Second line<text:tab/>tabbed.</text:p>
<text:list><text:list-item><text:p>First item<text:note><text:note-body><text:p>A footnote.</text:p>
</text:note-body></text:note></text:p></text:list-item>
<text:list-item><text:p>Second item</text:p></text:list-item></text:list>
<text:h text:outline-level="2">Rules</text:h>
<table:table table:name="Rules">
<table:table-header-rows><table:table-row><table:table-cell><text:p>ID</text:p></table:table-cell>
<table:table-cell><text:p>Rule</text:p></table:table-cell>
<table:table-cell table:number-columns-repeated="3"/></table:table-row></table:table-header-rows>
<table:table-row><table:table-cell><text:p>R-1</text:p></table:table-cell>
<table:table-cell><text:p>Lock after 5 attempts<office:annotation><dc:creator>Lan</dc:creator>
<text:p>Or 3?</text:p></office:annotation></text:p></table:table-cell></table:table-row>
</table:table>
<text:section><text:p>Inside a section.</text:p></text:section>
</office:text>"""


@pytest.fixture
def sample_odt(tmp_path):
    return write_odf(tmp_path / "spec.odt", ODT_BODY)


def test_odt_reads_headings_paragraphs_lists_and_tables(sample_odt):
    items = doc_text.docx_items(sample_odt)
    assert [(item["kind"], item["level"], item["text"]) for item in items] == [
        ("paragraph", None, "Preamble."),
        ("heading", 1, "Đăng nhập"),
        ("paragraph", None, "REQ-1 Users   log in.\nSecond line\ttabbed."),
        ("paragraph", None, "First item"),
        ("paragraph", None, "Second item"),
        ("heading", 2, "Rules"),
        ("table_row", None, "ID | Rule"),
        ("table_row", None, "R-1 | Lock after 5 attempts"),
        ("paragraph", None, "Inside a section."),
    ]
    assert [item["index"] for item in items] == list(range(1, 10))


def test_read_docx_and_the_cache_take_an_odt(sample_odt):
    outline = read_docx.outline(sample_odt)
    assert [heading["title"] for heading in outline["outline"]] == ["Đăng nhập", "Rules"]
    read = read_docx.read(sample_odt, "Rules", None, None, 12000)
    assert "R-1 | Lock after 5 attempts" in read["content"]
    blocks = build_cache.extract_blocks(sample_odt, "docx", 500)
    assert [block["label"] for block in blocks] == ["(preamble)", "Đăng nhập", "Rules"]
    assert blocks[1]["ref"]["paragraphs"] == [2, 5]


ODS_BODY = """<office:spreadsheet>
<table:table table:name="Requirements">
<table:table-column table:number-columns-repeated="16384"/>
<table:table-row><table:table-cell office:value-type="string"><text:p>ID</text:p></table:table-cell>
<table:table-cell office:value-type="string"><text:p>Limit</text:p></table:table-cell>
<table:table-cell office:value-type="string"><text:p>Ratio</text:p></table:table-cell>
<table:table-cell office:value-type="string"><text:p>Due</text:p></table:table-cell>
<table:table-cell office:value-type="string"><text:p>Done</text:p></table:table-cell>
<table:table-cell table:number-columns-repeated="16379"/></table:table-row>
<table:table-row><table:table-cell office:value-type="string"><text:p>REQ-1</text:p></table:table-cell>
<table:table-cell office:value-type="float" office:value="50" table:formula="of:=25*2"><text:p>50</text:p></table:table-cell>
<table:table-cell office:value-type="percentage" office:value="0.25"><text:p>25%</text:p></table:table-cell>
<table:table-cell office:value-type="date" office:date-value="2026-12-31"><text:p>31/12/2026</text:p></table:table-cell>
<table:table-cell office:value-type="boolean" office:boolean-value="true"><text:p>TRUE</text:p></table:table-cell>
</table:table-row>
<table:table-row table:number-rows-repeated="2"><table:table-cell table:number-columns-repeated="2"/>
<table:table-cell office:value-type="string"><text:p>same</text:p></table:table-cell></table:table-row>
<table:table-row table:number-rows-repeated="1048570"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>
</table:table>
<table:table table:name="Empty"><table:table-row><table:table-cell/></table:table-row></table:table>
</office:spreadsheet>"""


@pytest.fixture
def sample_ods(tmp_path):
    return write_odf(tmp_path / "plan.ods", ODS_BODY)


def test_ods_sheets_skip_the_empty_cells_a_sheet_repeats(sample_ods):
    with office_formats.open_workbook(sample_ods) as (workbook, xlsx):
        assert xlsx is None
        assert workbook.sheetnames == ["Requirements", "Empty"]
        sheet = workbook["Requirements"]
        assert (sheet.max_row, sheet.max_column) == (4, 5)
        assert list(sheet.iter_rows(min_row=2, max_row=4, values_only=True)) == [
            ("REQ-1", 50, 0.25, "2026-12-31", True),
            (None, None, "same", None, None),
            (None, None, "same", None, None),
        ]
        first = next(sheet.iter_rows(min_row=2, max_row=2, min_col=2, max_col=3))
        assert [(cell.coordinate, cell.value) for cell in first] == [("B2", 50), ("C2", 0.25)]
        assert workbook["Empty"].max_row == 0


def test_cache_and_index_take_an_ods(sample_ods):
    blocks = build_cache.extract_blocks(sample_ods, "excel", 500)
    assert [block["block_id"] for block in blocks] == ["Requirements!A1:E4"]
    assert blocks[0]["content"]["headers"] == ["ID", "Limit", "Ratio", "Due", "Done"]
    assert blocks[0]["content"]["rows"][0] == {"row": 2, "cells": ["REQ-1", 50, 0.25, "2026-12-31", True]}
    structure = index_documents.excel_metadata(sample_ods, preview_rows=2, max_columns=3)
    assert structure["sheets"][0]["preview"] == [["ID", "Limit", "Ratio"], ["REQ-1", 50, 0.25]]


def _run(script, *args):
    done = subprocess.run([sys.executable, str(SCRIPTS / script), *map(str, args)], capture_output=True)
    return done.returncode, done.stdout.decode("utf-8"), done.stderr.decode("utf-8")


def test_excel_scripts_take_an_ods(sample_ods):
    code, out, _ = _run("read_excel.py", sample_ods, "--sheet", "Requirements", "--filter", "ID=req-1")
    assert code == 0
    # The header row comes first, as for a workbook.
    assert json.loads(out)["rows"][1:] == [{"row": 2, "cells": ["REQ-1", 50, 0.25, "2026-12-31", True]}]
    code, out, _ = _run("inspect_excel.py", sample_ods, "--preview-rows", "1")
    assert code == 0
    assert [sheet["name"] for sheet in json.loads(out)["sheets"]] == ["Requirements", "Empty"]
    code, out, _ = _run("search_document.py", sample_ods, "same")
    assert code == 0
    assert [match["cell"] for match in json.loads(out)["matches"]] == ["C3", "C4"]


ODP_BODY = """<office:presentation>
<draw:page draw:name="page1">
<draw:frame presentation:class="title"><draw:text-box><text:p>Kickoff</text:p></draw:text-box></draw:frame>
<draw:frame presentation:class="subtitle"><draw:text-box><text:p>Q3 planning</text:p></draw:text-box></draw:frame>
</draw:page>
<draw:page draw:name="page2">
<draw:frame presentation:class="title"><draw:text-box><text:p>Authentication</text:p></draw:text-box></draw:frame>
<draw:frame presentation:class="outline"><draw:text-box><text:list><text:list-item>
<text:p>Users must log in.</text:p></text:list-item></text:list></draw:text-box></draw:frame>
<draw:frame><table:table><table:table-row><table:table-cell><text:p>R-1</text:p></table:table-cell>
<table:table-cell><text:p>Lock after 5 attempts</text:p></table:table-cell></table:table-row></table:table></draw:frame>
<draw:custom-shape><text:p>A shape with text</text:p></draw:custom-shape>
<office:annotation><dc:creator>Lan</dc:creator><text:p>A slide comment.</text:p></office:annotation>
<presentation:notes><draw:page-thumbnail/>
<draw:frame presentation:class="notes"><draw:text-box><text:p>Mention the audit.</text:p></draw:text-box></draw:frame>
</presentation:notes>
</draw:page>
<draw:page draw:name="page3"><draw:frame><draw:image/></draw:frame></draw:page>
</office:presentation>"""


def test_odp_slides_have_titles_text_tables_and_notes(tmp_path):
    deck = write_odf(tmp_path / "kickoff.odp", ODP_BODY)
    slides = doc_text.pptx_slides(deck)
    assert slides == [
        {"slide": 1, "title": "Kickoff", "lines": ["Q3 planning"], "notes": []},
        {"slide": 2, "title": "Authentication",
         "lines": ["Users must log in.", "R-1 | Lock after 5 attempts", "A shape with text"],
         "notes": ["Mention the audit."]},
        {"slide": 3, "title": None, "lines": [], "notes": []},
    ]
    assert read_pptx.outline(deck)["slide_count"] == 3
    assert [block["block_id"] for block in build_cache.extract_blocks(deck, "pptx", 500)] == ["slide-1", "slide-2"]


def test_a_damaged_odf_file_says_what_it_is(tmp_path):
    broken = tmp_path / "broken.odt"
    broken.write_bytes(b"not a zip")
    with pytest.raises(ValueError, match="OpenDocument text"):
        doc_text.docx_items(broken)
    with zipfile.ZipFile(tmp_path / "bomb.odt", "w") as archive:
        archive.writestr("content.xml", '<!DOCTYPE x [<!ENTITY a "a">]><x/>')
    with pytest.raises(ValueError, match="DTD"):
        doc_text.docx_items(tmp_path / "bomb.odt")


# --- old binary formats -------------------------------------------------------


@pytest.fixture
def temp_root(tmp_path, monkeypatch):
    """A temp folder of the test's own, to see that a conversion leaves nothing behind."""
    root = tmp_path / "temp"
    root.mkdir()
    monkeypatch.setattr(tempfile, "tempdir", str(root))
    return root


@pytest.fixture
def no_soffice(monkeypatch):
    monkeypatch.setattr(office_formats, "find_soffice", lambda: None)


def _legacy(tmp_path, name):
    path = tmp_path / name
    path.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1 old binary Office file")
    return path


@pytest.mark.parametrize("name, target", [("old.doc", ".docx"), ("old.xls", ".xlsx"), ("old.ppt", ".pptx")])
def test_without_libreoffice_an_old_file_says_what_to_do(tmp_path, temp_root, no_soffice, name, target):
    path = _legacy(tmp_path, name)
    with pytest.raises(ValueError) as caught:
        if name.endswith(".doc"):
            doc_text.docx_items(path)
        elif name.endswith(".ppt"):
            doc_text.pptx_slides(path)
        else:
            with office_formats.open_workbook(path):
                pass
    message = str(caught.value)
    assert "LibreOffice" in message and "soffice" in message and f"save it as {target}" in message
    assert list(temp_root.iterdir()) == []


def test_without_libreoffice_index_and_cache_record_the_error(tmp_path, temp_root, no_soffice, monkeypatch):
    folder = tmp_path / "requirements"
    folder.mkdir()
    for name in ("old.doc", "old.xls", "old.ppt"):
        _legacy(folder, name)
    (folder / "notes.md").write_text("# Notes\nREQ-1 Users log in.\n", encoding="utf-8")
    output = tmp_path / "manifest.json"
    monkeypatch.setattr(sys, "argv", ["index_documents.py", str(folder), "--output", str(output)])
    assert index_documents.main() == 0
    manifest = json.loads(output.read_text(encoding="utf-8"))
    by_path = {document["path"]: document for document in manifest["documents"]}
    assert {by_path[name]["type"] for name in ("old.doc", "old.xls", "old.ppt")} == {"docx", "excel", "pptx"}
    assert all("LibreOffice" in by_path[name]["structure"]["error"] for name in ("old.doc", "old.xls", "old.ppt"))
    assert {".odt", ".ods", ".odp", ".doc", ".xls", ".ppt"} <= set(manifest["supported_extensions"])

    cache_dir = tmp_path / ".document-reader"
    build_cache.build(output, cache_dir, window=500)
    assert "error" not in json.loads((cache_dir / "cache" / "notes-md.json").read_text(encoding="utf-8"))
    payload = json.loads((cache_dir / "cache" / "old-xls.json").read_text(encoding="utf-8"))
    assert "LibreOffice" in payload["error"]
    assert list(temp_root.iterdir()) == []


def test_cli_without_libreoffice_fails_with_the_hint(tmp_path):
    path = _legacy(tmp_path, "old.doc")
    script = (
        "import sys, office_formats; office_formats.find_soffice = lambda: None; "
        "sys.argv = ['read_docx.py', sys.argv[1]]; import read_docx; raise SystemExit(read_docx.main())"
    )
    done = subprocess.run(
        [sys.executable, "-c", script, str(path)], capture_output=True, cwd=str(SCRIPTS),
        env={**os.environ, "PYTHONPATH": str(SCRIPTS)},
    )
    assert done.returncode == 2
    assert "LibreOffice" in done.stderr.decode("utf-8")


class FakeSoffice:
    """Stands in for `soffice --convert-to`: writes the prepared file where LibreOffice would."""

    def __init__(self, prepared=None, fail=None):
        self.prepared, self.fail, self.commands = prepared, fail, []

    def __call__(self, command, **kwargs):
        self.commands.append(command)
        if self.fail == "timeout":
            raise subprocess.TimeoutExpired(command, kwargs.get("timeout"))
        source = Path(command[-1])
        outdir = Path(command[command.index("--outdir") + 1])
        target = command[command.index("--convert-to") + 1]
        assert source.is_file() and Path(command[0]) == Path("soffice")
        assert any(part.startswith("-env:UserInstallation=file:") for part in command)
        if self.prepared is not None:
            outdir.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(self.prepared, outdir / f"{source.stem}.{target}")
        return subprocess.CompletedProcess(command, 0 if self.fail is None else 1, b"", b"boom")


def _fake(monkeypatch, fake):
    monkeypatch.setattr(office_formats, "find_soffice", lambda: "soffice")
    monkeypatch.setattr(office_formats.subprocess, "run", fake)
    return fake


def test_an_old_doc_is_read_through_a_converted_copy(tmp_path, temp_root, monkeypatch, sample_docx):
    fake = _fake(monkeypatch, FakeSoffice(sample_docx))
    path = _legacy(tmp_path, "old.doc")
    items = doc_text.docx_items(path)
    assert "Use JWT." in [item["text"] for item in items]
    assert fake.commands[0][fake.commands[0].index("--convert-to") + 1] == "docx"
    assert read_docx.read(path, "Tokens", None, None, 12000)["document"] == str(path)
    assert list(temp_root.iterdir()) == []


def test_an_old_xls_is_read_and_closed_before_its_copy_is_removed(tmp_path, temp_root, monkeypatch, sample_xlsx):
    _fake(monkeypatch, FakeSoffice(sample_xlsx))
    path = _legacy(tmp_path, "old.xls")
    blocks = build_cache.extract_blocks(path, "excel", 500)
    assert blocks[0]["content"]["rows"][0]["cells"] == ["REQ-1", "Login endpoint", "pending"]
    assert list(temp_root.iterdir()) == []


def test_an_old_ppt_is_read_through_a_converted_copy(tmp_path, temp_root, monkeypatch):
    deck = write_pptx(tmp_path / "deck.pptx", [(pptx_shape("Kickoff", "title") + pptx_shape("Agenda"), None)])
    _fake(monkeypatch, FakeSoffice(deck))
    slides = doc_text.pptx_slides(_legacy(tmp_path, "old.ppt"))
    assert slides[0]["title"] == "Kickoff" and slides[0]["lines"] == ["Agenda"]
    assert list(temp_root.iterdir()) == []


@pytest.mark.parametrize("fail, expected", [("exit", "could not convert old.doc to .docx: boom"),
                                            ("timeout", "did not convert old.doc within")])
def test_a_failed_conversion_says_so_and_leaves_nothing(tmp_path, temp_root, monkeypatch, fail, expected):
    _fake(monkeypatch, FakeSoffice(None, fail))
    with pytest.raises(ValueError, match=expected):
        doc_text.docx_items(_legacy(tmp_path, "old.doc"))
    assert list(temp_root.iterdir()) == []


# --- with a real LibreOffice --------------------------------------------------

needs_soffice = pytest.mark.skipif(office_formats.find_soffice() is None, reason="LibreOffice is not installed")


def _soffice_convert(source, target, outdir):
    soffice = office_formats.find_soffice()
    profile = (outdir / "profile").as_uri()
    subprocess.run(
        [soffice, f"-env:UserInstallation={profile}", "--headless", "--convert-to", target,
         "--outdir", str(outdir), str(source)],
        capture_output=True, timeout=180, check=True,
    )
    return outdir / f"{source.stem}.{target}"


def _complete_docx(path, text):
    """A .docx with the package parts a real Office program needs to open it."""
    content_types = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    relationships = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Target="word/document.xml" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"/>'
        "</Relationships>"
    )
    return write_docx(path, docx_paragraph(text), parts={
        "[Content_Types].xml": content_types, "_rels/.rels": relationships,
    })


@needs_soffice
def test_real_libreoffice_files(tmp_path, temp_root):
    """Files LibreOffice itself wrote: old binary ones and OpenDocument ones."""
    outdir = tmp_path / "made"
    outdir.mkdir()
    source = _complete_docx(tmp_path / "spec.docx", "REQ-7 Users reset a password.")
    old = _soffice_convert(source, "doc", outdir)
    assert "REQ-7 Users reset a password." in [item["text"] for item in doc_text.docx_items(old)]
    odt = _soffice_convert(source, "odt", outdir)
    assert "REQ-7 Users reset a password." in [item["text"] for item in doc_text.docx_items(odt)]

    from openpyxl import Workbook

    workbook = Workbook()
    workbook.active.title = "Plan"
    workbook.active.append(["ID", "Limit"])
    workbook.active.append(["REQ-8", 42])
    workbook.save(tmp_path / "plan.xlsx")
    for target in ("xls", "ods"):
        made = _soffice_convert(tmp_path / "plan.xlsx", target, outdir)
        blocks = build_cache.extract_blocks(made, "excel", 500)
        assert blocks[0]["content"]["rows"][0]["cells"] == ["REQ-8", 42]

    pptx = pytest.importorskip("pptx")
    presentation = pptx.Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[1])
    slide.shapes.title.text = "Kickoff"
    slide.placeholders[1].text = "Agenda"
    deck = tmp_path / "deck.pptx"
    presentation.save(deck)
    for target in ("ppt", "odp"):
        slides = doc_text.pptx_slides(_soffice_convert(deck, target, outdir))
        assert slides[0]["title"] == "Kickoff" and "Agenda" in slides[0]["lines"]
    assert list(temp_root.iterdir()) == []
