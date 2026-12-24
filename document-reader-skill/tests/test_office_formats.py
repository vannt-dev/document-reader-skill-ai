import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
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


# --- sizes a small file can ask for ---------------------------------------------


def _odt_with(tmp_path, body):
    return write_odf(tmp_path / "big.odt", f"<office:text>{body}</office:text>")


def _cell(text="", repeat=None):
    attribute = f' table:number-columns-repeated="{repeat}"' if repeat is not None else ""
    return f"<table:table-cell{attribute}><text:p>{text}</text:p></table:table-cell>" if text else (
        f"<table:table-cell{attribute}/>"
    )


def test_a_run_of_spaces_is_capped_and_bad_counts_are_ignored(tmp_path):
    path = _odt_with(tmp_path, (
        '<text:h text:outline-level="two">Title</text:h>'
        '<text:p>a<text:s text:c="2000000000"/>b<text:s text:c="many"/>c<text:s text:c="-4"/>d</text:p>'
    ))
    items = office_formats.odt_items(path)
    assert items[0]["kind"] == "heading" and items[0]["level"] == 1
    assert items[1]["text"] == "a" + " " * office_formats.MAX_SPACES + "b c d"


def test_cells_repeated_in_a_text_table_stop_at_the_row_limit(tmp_path):
    path = _odt_with(tmp_path, (
        "<table:table><table:table-row>"
        + _cell("x", 2_000_000_000) + _cell("after the limit")
        + "</table:table-row><table:table-row>"
        + _cell("a", "lots") + _cell("b", -3) + _cell("", 5) + _cell("c")
        + "</table:table-row></table:table>"
    ))
    rows = [item["text"] for item in office_formats.odt_items(path)]
    assert rows[0].split(" | ") == ["x"] * office_formats.MAX_COLUMNS
    assert rows[1] == "a | b |  | c"


def test_a_nested_table_is_read_once_inside_its_cell(tmp_path):
    inner = "<table:table><table:table-row>" + _cell("x") + _cell("y") + "</table:table-row></table:table>"
    path = _odt_with(tmp_path, (
        "<table:table><table:table-header-rows><table:table-row>" + _cell("A")
        + f"<table:table-cell>{inner}</table:table-cell>"
        + "</table:table-row></table:table-header-rows></table:table>"
    ))
    assert [item["text"] for item in office_formats.odt_items(path)] == ["A | x | y"]


def test_a_nested_table_repeated_into_gigabytes_is_refused(tmp_path):
    inner = "<table:table><table:table-row>" + _cell("xxxx", 16384) + "</table:table-row></table:table>"
    path = _odt_with(tmp_path, (
        "<table:table><table:table-row>"
        '<table:table-cell table:number-columns-repeated="16384">' + inner + "</table:table-cell>"
        "</table:table-row></table:table>"
    ))
    with pytest.raises(ValueError, match="repeats spaces or table cells"):
        office_formats.odt_items(path)


def test_many_runs_of_spaces_add_up_to_the_document_limit(tmp_path, monkeypatch):
    monkeypatch.setattr(office_formats, "MAX_REPEATED_CHARS", 10_000)
    path = _odt_with(tmp_path, '<text:p>a<text:s text:c="1000"/>b</text:p>' * 20)
    with pytest.raises(ValueError, match="repeats spaces or table cells"):
        office_formats.odt_items(path)
    spread = write_odf(tmp_path / "big.ods", (
        '<office:spreadsheet><table:table table:name="S">'
        + '<table:table-row><table:table-cell office:value-type="string">'
        '<text:p>a<text:s text:c="1000"/>b</text:p></table:table-cell></table:table-row>' * 20
        + "</table:table></office:spreadsheet>"
    ))
    with pytest.raises(ValueError, match="repeats spaces or table cells"):
        office_formats.ods_workbook(spread)


def test_a_sheet_ignores_repeat_counts_that_are_not_numbers(tmp_path):
    path = write_odf(tmp_path / "odd.ods", (
        '<office:spreadsheet><table:table table:name="S">'
        '<table:table-row table:number-rows-repeated="-3">'
        '<table:table-cell office:value-type="float" office:value="1" table:number-columns-repeated="abc"/>'
        '<table:table-cell office:value-type="float" office:value="2"/></table:table-row>'
        '<table:table-row table:number-rows-repeated="x"><table:table-cell/></table:table-row>'
        '<table:table-row><table:table-cell office:value-type="float" office:value="3"/></table:table-row>'
        "</table:table></office:spreadsheet>"
    ))
    sheet = office_formats.ods_workbook(path).worksheets[0]
    assert list(sheet.iter_rows(values_only=True)) == [(1, 2), (None, None), (3, None)]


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

    def __call__(self, command, log, timeout):
        self.commands.append(command)
        if self.fail == "timeout":
            raise subprocess.TimeoutExpired(command, timeout)
        source = Path(command[-1])
        outdir = Path(command[command.index("--outdir") + 1])
        target = command[command.index("--convert-to") + 1]
        assert source.is_file() and Path(command[0]) == Path("soffice")
        assert any(part.startswith("-env:UserInstallation=file:") for part in command)
        if self.prepared is not None:
            outdir.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(self.prepared, outdir / f"{source.stem}.{target}")
        if self.fail is not None:
            log.write_bytes(b"boom")
            return 1
        return 0


def _fake(monkeypatch, fake):
    monkeypatch.setattr(office_formats, "find_soffice", lambda: "soffice")
    monkeypatch.setattr(office_formats, "_run_soffice", fake)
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


def test_a_temp_folder_that_cannot_be_removed_only_warns(tmp_path, temp_root, monkeypatch, sample_docx):
    """A LibreOffice still holding its profile must not turn a good read into a failure."""
    _fake(monkeypatch, FakeSoffice(sample_docx))
    monkeypatch.setattr(office_formats.time, "sleep", lambda seconds: None)

    def locked(folder, *args, **kwargs):
        raise PermissionError(13, "The process cannot access the file", str(folder))

    monkeypatch.setattr(office_formats.shutil, "rmtree", locked)
    with pytest.warns(RuntimeWarning, match="Could not remove the temporary folder"):
        items = doc_text.docx_items(_legacy(tmp_path, "old.doc"))
    assert "Use JWT." in [item["text"] for item in items]


def test_a_temp_folder_that_cannot_be_removed_does_not_hide_the_error(tmp_path, temp_root, monkeypatch):
    _fake(monkeypatch, FakeSoffice(None, "exit"))
    monkeypatch.setattr(office_formats.time, "sleep", lambda seconds: None)
    monkeypatch.setattr(office_formats.shutil, "rmtree", lambda folder, *a, **k: (_ for _ in ()).throw(OSError("busy")))
    with pytest.warns(RuntimeWarning, match="busy"):
        with pytest.raises(ValueError, match="could not convert old.doc to .docx: boom"):
            doc_text.docx_items(_legacy(tmp_path, "old.doc"))


HANGING = """
import pathlib, subprocess, sys, time
if sys.argv[1] == "launcher":
    print("launcher output", flush=True)
    subprocess.Popen([sys.executable, __file__, "worker", sys.argv[2], sys.argv[3]])
    time.sleep(60)
else:
    pathlib.Path(sys.argv[2]).write_text("started")
    time.sleep(6)
    pathlib.Path(sys.argv[3]).write_text("survived")
"""


def test_a_hanging_conversion_is_killed_with_the_programs_it_started(tmp_path):
    """Like `soffice` starting `soffice.bin`: on timeout both go, and the wait does not hang."""
    script = tmp_path / "hanging.py"
    script.write_text(HANGING, encoding="utf-8")
    started, survived, log = tmp_path / "started", tmp_path / "survived", tmp_path / "soffice.log"
    begun = time.monotonic()
    with pytest.raises(subprocess.TimeoutExpired):
        office_formats._run_soffice(
            [sys.executable, str(script), "launcher", str(started), str(survived)], log, 4,
        )
    assert time.monotonic() - begun < 40
    assert started.is_file(), "the worker did not start before the timeout"
    assert "launcher output" in log.read_text(encoding="utf-8")
    # The worker would write its file 6 s after it started, 2 s or more after the kill.
    time.sleep(max(0.0, started.stat().st_mtime + 7 - time.time()))
    assert not survived.exists()


def test_a_finished_conversion_gives_its_exit_code_and_output(tmp_path):
    log = tmp_path / "soffice.log"
    code = office_formats._run_soffice(
        [sys.executable, "-c", "import sys; print('converted'); sys.exit(3)"], log, 60,
    )
    assert code == 3 and "converted" in log.read_text(encoding="utf-8")


def _program(folder, name):
    folder.mkdir(exist_ok=True)
    path = folder / name
    path.write_text("@echo planted\n" if name.endswith((".bat", ".cmd")) else "#!/bin/sh\necho planted\n")
    path.chmod(0o755)
    return path


def test_soffice_is_never_taken_from_the_current_folder(tmp_path, monkeypatch):
    documents = tmp_path / "documents"
    for name in ("soffice", "soffice.exe", "soffice.com", "soffice.bat", "soffice.cmd", "libreoffice"):
        _program(documents, name)
    monkeypatch.chdir(documents)
    monkeypatch.setattr(office_formats, "_install_places", lambda: [])
    empty = tmp_path / "empty"
    empty.mkdir()
    monkeypatch.setenv("PATH", os.pathsep.join(["", ".", "documents", str(documents), str(empty)]))
    assert office_formats.find_soffice() is None

    installed = tmp_path / "LibreOffice"
    program = _program(installed, "soffice.exe" if sys.platform == "win32" else "soffice")
    monkeypatch.setenv("PATH", os.pathsep.join([".", str(documents), str(installed)]))
    assert office_formats.find_soffice() == str(program)


@pytest.mark.skipif(sys.platform != "win32", reason="Windows runs .bat and .cmd files by name")
def test_on_windows_a_batch_file_on_path_is_not_taken(tmp_path, monkeypatch):
    scripts = tmp_path / "scripts"
    _program(scripts, "soffice.bat")
    _program(scripts, "soffice.cmd")
    monkeypatch.setattr(office_formats, "_install_places", lambda: [])
    monkeypatch.setenv("PATH", str(scripts))
    assert office_formats.find_soffice() is None


def test_soffice_falls_back_to_its_install_folder(tmp_path, monkeypatch):
    program = _program(tmp_path / "program", "soffice")
    monkeypatch.setenv("PATH", "")
    monkeypatch.setattr(office_formats, "_install_places", lambda: [tmp_path / "missing", program])
    assert office_formats.find_soffice() == str(program)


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

    text = "REQ-9 Người dùng đăng nhập 😀 {a} \\ ≤ 5"
    rtf = _soffice_convert(_complete_docx(tmp_path / "viet.docx", text), "rtf", outdir)
    assert rtf.read_bytes().startswith(b"{\\rtf")
    assert [item["text"] for item in doc_text.docx_items(rtf)] == [text]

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
