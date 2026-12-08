"""Pictures inside .docx and .pptx files: their alt text, and their text read with OCR."""

import io
import json
import struct
import sys
import zipfile
import zlib
from pathlib import Path

import pytest

import build_cache
import doc_text
import ocr
import office_formats
import query_cache
import read_docx
import read_pptx
from conftest import REL_NS, REL_TYPE, pptx_shape, write_docx, write_pptx

WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
EMF = b"\x01\x00\x00\x00" + b"\x00" * 36 + b" EMF" + b"\x00" * 60


def png(width, height):
    """A white grayscale PNG of the given size, made with the standard library."""
    def chunk(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF)

    rows = b"".join(b"\x00" + b"\xff" * width for _ in range(height))
    header = struct.pack(">IIBBBBB", width, height, 8, 0, 0, 0, 0)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header) + chunk(b"IDAT", zlib.compress(rows)) + chunk(b"IEND", b"")


SCREENSHOT = png(320, 120)
DIAGRAM = png(400, 300)
LOGO = png(200, 80)
ICON = png(16, 16)


def rels(items):
    body = "".join(
        f'<Relationship Id="{rid}" Type="{REL_TYPE}/{kind}" Target="{target}"/>' for rid, kind, target in items
    )
    return f'<Relationships xmlns="{REL_NS}">{body}</Relationships>'


def docx_picture(rid, alt=None, number=1):
    """An inline picture the way Word stores it: alt text on wp:docPr, the image by relationship."""
    descr = f' descr="{alt}"' if alt else ""
    return (
        f'<w:r><w:drawing><wp:inline xmlns:wp="{WP_NS}">'
        '<wp:extent cx="3048000" cy="1143000"/>'
        f'<wp:docPr id="{number}" name="Picture {number}"{descr}/>'
        f'<a:graphic xmlns:a="{A_NS}"><a:graphicData uri="{PIC_NS}">'
        f'<pic:pic xmlns:pic="{PIC_NS}"><pic:nvPicPr><pic:cNvPr id="0" name="image{number}.png"/><pic:cNvPicPr/>'
        f'</pic:nvPicPr><pic:blipFill><a:blip xmlns:r="{R_NS}" r:embed="{rid}"/></pic:blipFill></pic:pic>'
        "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
    )


def paragraph(*runs):
    return "<w:p>" + "".join(run if run.startswith("<w:r>") else f"<w:r><w:t>{run}</w:t></w:r>" for run in runs) + "</w:p>"


@pytest.fixture
def spec_docx(tmp_path):
    """Text, a picture alone in its paragraph, one beside text, a logo twice, an icon, an EMF, one in a table."""
    body = "".join([
        paragraph("Login"),
        paragraph(docx_picture("rId1", "Login screen", 1)),
        paragraph("See the error message: ", docx_picture("rId2", None, 2)),
        paragraph(docx_picture("rId3", None, 3)),
        paragraph(docx_picture("rId4", "Help icon", 4)),
        paragraph(docx_picture("rId5", "Old drawing", 5)),
        "<w:tbl><w:tr><w:tc>" + paragraph("Flow") + "</w:tc><w:tc>" + paragraph(docx_picture("rId6", None, 6))
        + "</w:tc></w:tr></w:tbl>",
        paragraph(docx_picture("rId3", None, 7)),
        paragraph("The end."),
    ])
    return write_docx(tmp_path / "spec.docx", body, parts={
        "word/_rels/document.xml.rels": rels([
            ("rId1", "image", "media/image1.png"), ("rId2", "image", "media/image2.png"),
            ("rId3", "image", "media/logo.png"), ("rId4", "image", "media/icon.png"),
            ("rId5", "image", "media/drawing.emf"), ("rId6", "image", "media/flow.png"),
        ]),
        "word/media/image1.png": SCREENSHOT, "word/media/image2.png": DIAGRAM,
        "word/media/logo.png": LOGO, "word/media/icon.png": ICON, "word/media/drawing.emf": EMF,
        "word/media/flow.png": png(500, 200),
    })


@pytest.fixture
def engine():
    """Stands in for Tesseract: answers by picture and records each call."""
    answers = {
        SCREENSHOT: "Username\nPassword is required", DIAGRAM: "Error 403: access denied",
        LOGO: "ACME Corp", png(500, 200): "Start -> Review -> Done",
    }
    calls = []

    def read(path, languages):
        data = Path(path).read_bytes()
        calls.append((data, languages))
        return answers.get(data, "")

    read.calls = calls
    return read


def reader(engine, warnings=None):
    return ocr.PictureReader("eng", engine=engine, warn=(warnings.append if warnings is not None else None))


# --- .docx ------------------------------------------------------------------


def test_docx_alt_text_is_shown_where_the_picture_sits_without_ocr(spec_docx):
    result = read_docx.read(spec_docx, None, None, None, 12000)

    assert result["content"].splitlines() == [
        "Login",
        "[picture 1: Login screen]",
        "See the error message:",
        "[picture 4: Help icon]",
        "[picture 5: Old drawing]",
        "Flow | ",
        "The end.",
    ]
    assert "ocr" not in result


def test_docx_pictures_add_no_paragraphs_so_numbers_stay_the_same(spec_docx, engine):
    plain = doc_text.docx_items(spec_docx)
    with_ocr = doc_text.docx_items(spec_docx, reader(engine))

    assert [item["index"] for item in plain] == [item["index"] for item in with_ocr] == [1, 2, 3, 4]
    assert [item["text"] for item in plain] == [item["text"] for item in with_ocr]


def test_docx_ocr_text_is_marked_and_placed_where_the_picture_sits(spec_docx, engine):
    pictures = reader(engine)
    result = read_docx.read(spec_docx, None, None, None, 12000, pictures=pictures)

    assert result["content"].splitlines() == [
        "Login",
        "[picture 1: Login screen]",
        "[picture 1 text (OCR): Username",
        "Password is required]",
        "See the error message:",
        "[picture 2 text (OCR): Error 403: access denied]",
        "[picture 3 text (OCR): ACME Corp]",
        "[picture 4: Help icon]",
        "[picture 5: Old drawing]",
        "Flow | ",
        "[picture 6 text (OCR): Start -> Review -> Done]",
        "[picture 7 text (OCR): ACME Corp]",
        "The end.",
    ]
    assert result["ocr"] == {"languages": "eng", "pictures_read": 4, "pictures_skipped": 2}


def test_a_repeated_picture_is_read_once_and_icons_and_vector_drawings_never(spec_docx, engine):
    doc_text.docx_items(spec_docx, reader(engine))

    read = [data for data, _ in engine.calls]
    assert read.count(LOGO) == 1
    assert ICON not in read and EMF not in read
    assert len(read) == 4
    assert {languages for _, languages in engine.calls} == {"eng"}


def test_one_picture_that_fails_does_not_stop_the_document(spec_docx):
    warnings = []

    def failing(path, languages):
        raise RuntimeError("Tesseract failed on picture.png: Error in pixReadStream")

    result = read_docx.read(spec_docx, None, None, None, 12000, pictures=reader(failing, warnings))

    assert "[picture 1: Login screen]" in result["content"]
    assert "(OCR)" not in result["content"]
    assert warnings and "Error in pixReadStream" in warnings[0]


def test_a_section_read_shows_the_pictures_of_its_paragraphs(spec_docx, engine):
    result = read_docx.read(spec_docx, None, 2, 2, 12000, pictures=reader(engine))

    assert result["content"].splitlines() == [
        "See the error message:",
        "[picture 2 text (OCR): Error 403: access denied]",
        "[picture 3 text (OCR): ACME Corp]",
        "[picture 4: Help icon]",
        "[picture 5: Old drawing]",
    ]


# --- .pptx ------------------------------------------------------------------


def pptx_picture(rid, alt=None, number=1):
    descr = f' descr="{alt}"' if alt else ""
    return (
        f'<p:pic><p:nvPicPr><p:cNvPr id="{number + 10}" name="Picture {number}"{descr}/><p:cNvPicPr/><p:nvPr/>'
        f'</p:nvPicPr><p:blipFill><a:blip r:embed="{rid}"/></p:blipFill><p:spPr/></p:pic>'
    )


@pytest.fixture
def review_pptx(tmp_path):
    path = write_pptx(tmp_path / "review.pptx", [
        (pptx_shape("Architecture", "title") + pptx_picture("rId1", "System overview", 1)
         + pptx_shape("Notes below the diagram."), None),
        (pptx_shape("Screens", "title")
         + f"<p:grpSp><p:nvGrpSpPr/><p:grpSpPr/>{pptx_picture('rId1', None, 2)}{pptx_picture('rId2', 'icon_32.PNG', 3)}</p:grpSp>",
         None),
    ])
    # write_pptx stores the slides in reverse: slide 1 is slide2.xml.
    with zipfile.ZipFile(path, "a") as archive:
        archive.writestr("ppt/slides/_rels/slide2.xml.rels", rels([("rId1", "image", "../media/image1.png")]))
        archive.writestr("ppt/slides/_rels/slide1.xml.rels", rels([
            ("rId1", "image", "../media/image2.png"), ("rId2", "image", "../media/image3.png"),
        ]))
        archive.writestr("ppt/media/image1.png", SCREENSHOT)
        archive.writestr("ppt/media/image2.png", DIAGRAM)
        archive.writestr("ppt/media/image3.png", ICON)
    return path


def test_pptx_alt_text_and_ocr_text_follow_the_shape_order(review_pptx, engine):
    plain = read_pptx.read(review_pptx, None, 12000)
    assert plain["content"] == (
        "--- slide 1 ---\n# Architecture\n[picture 1: System overview]\nNotes below the diagram.\n\n"
        "--- slide 2 ---\n# Screens"
    )
    # Alt text that is only a file name (what some tools write) says nothing about the picture.
    assert "icon_32" not in plain["content"]

    result = read_pptx.read(review_pptx, None, 12000, pictures=reader(engine))
    assert result["content"] == (
        "--- slide 1 ---\n# Architecture\n[picture 1: System overview]\n"
        "[picture 1 text (OCR): Username\nPassword is required]\nNotes below the diagram.\n\n"
        "--- slide 2 ---\n# Screens\n[picture 2 text (OCR): Error 403: access denied]"
    )
    assert result["ocr"]["pictures_read"] == 2
    assert result["ocr"]["pictures_skipped"] == 1


# --- command line: Tesseract missing or present --------------------------------


@pytest.fixture
def no_tesseract(monkeypatch, tmp_path):
    for name in ("DOCUMENT_READER_TESSERACT", "DOCUMENT_READER_TESSDATA", "DOCUMENT_READER_OCR_LANG"):
        monkeypatch.delenv(name, raising=False)
    monkeypatch.setenv("ProgramFiles", str(tmp_path / "programs"))
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))
    monkeypatch.setattr(ocr.shutil, "which", lambda name: None)


@pytest.mark.parametrize("module, fixture", [(read_docx, "spec_docx"), (read_pptx, "review_pptx")])
def test_without_tesseract_ocr_says_so_once_and_reads_the_rest(module, fixture, request, no_tesseract, monkeypatch, capsys):
    path = request.getfixturevalue(fixture)
    monkeypatch.setattr(sys, "argv", [module.__name__, str(path), "--ocr"])

    assert module.main() == 0

    captured = capsys.readouterr()
    result = json.loads(captured.out)
    assert result["ocr_available"] is False
    assert "picture 1: " in result["content"]
    assert "(OCR)" not in result["content"]
    # Said once, on one line, with how to install it.
    assert len(captured.err.strip().splitlines()) == 1
    assert "winget install" in captured.err


def test_the_command_line_reads_pictures_with_the_languages_asked_for(spec_docx, engine, monkeypatch, capsys):
    asked = []
    monkeypatch.setattr(ocr, "available", lambda: True)
    monkeypatch.setattr(ocr, "resolve_languages", lambda requested=None: asked.append(requested) or "vie+eng")
    monkeypatch.setattr(ocr, "image_text", engine)
    monkeypatch.setattr(ocr, "engine_version", lambda: "tesseract 5.5.0")
    monkeypatch.setattr(sys, "argv", ["read_docx", str(spec_docx), "--ocr", "--ocr-lang", "vie+eng"])

    assert read_docx.main() == 0

    result = json.loads(capsys.readouterr().out)
    assert asked == ["vie+eng"]
    assert "[picture 2 text (OCR): Error 403: access denied]" in result["content"]
    assert result["ocr"] == {
        "engine": "tesseract 5.5.0", "languages": "vie+eng", "pictures_read": 4, "pictures_skipped": 2,
    }
    assert {languages for _, languages in engine.calls} == {"vie+eng"}


# --- the cache ------------------------------------------------------------------


def test_the_cache_holds_picture_text_once_ocr_is_on(tmp_path, spec_docx, review_pptx, manifest_for, engine, monkeypatch):
    monkeypatch.setattr(ocr, "image_text", engine)
    cache_dir = tmp_path / ".document-reader"
    manifest = manifest_for([spec_docx, review_pptx], cache_dir)

    build_cache.build(manifest, cache_dir, window=500)
    assert query_cache.query(cache_dir, keyword="access denied")["results"] == []
    assert query_cache.query(cache_dir, keyword="Login screen")["results"]

    # The same files are read again when --ocr is added, since their pictures were not read.
    build_cache.build(manifest, cache_dir, window=500, ocr_languages="eng")
    found = query_cache.query(cache_dir, keyword="access denied")["results"]
    assert sorted(item["doc_id"] for item in found) == ["review-pptx", "spec-docx"]
    cached = json.loads((cache_dir / "cache" / "spec-docx.json").read_text(encoding="utf-8"))
    assert cached["ocr"] == {"languages": "eng"}
    # One run reads a picture once, across documents too.
    assert [data for data, _ in engine.calls].count(DIAGRAM) == 1


# --- with the real program ----------------------------------------------------


@pytest.mark.skipif(not ocr.available(), reason="Tesseract is not installed")
def test_real_a_screenshot_in_a_docx_is_read(tmp_path):
    from test_ocr import picture_of

    if "eng" not in ocr.installed_languages():
        pytest.skip("Tesseract has no English data")
    screenshot = picture_of(["Session timeout is 15 minutes"], tmp_path / "shot.png").read_bytes()
    path = write_docx(tmp_path / "real.docx", paragraph("Rules") + paragraph(docx_picture("rId1", "Settings page")), parts={
        "word/_rels/document.xml.rels": rels([("rId1", "image", "media/image1.png")]),
        "word/media/image1.png": screenshot,
    })

    result = read_docx.read(path, None, None, None, 12000, pictures=ocr.PictureReader("eng"))

    assert "[picture 1: Settings page]" in result["content"]
    assert "[picture 1 text (OCR): " in result["content"]
    assert "Session timeout is 15 minutes" in result["content"]
    assert result["ocr"]["engine"].startswith("tesseract")


# --- with a real LibreOffice --------------------------------------------------


def complete_docx(path, body, media):
    """A .docx with the package parts a real Office program needs to open it, and its pictures."""
    content_types = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    package = rels([("rId1", "officeDocument", "word/document.xml")])
    return write_docx(path, body, parts={
        "[Content_Types].xml": content_types, "_rels/.rels": package,
        "word/_rels/document.xml.rels": rels([(f"rId{n}", "image", f"media/{name}") for n, name in enumerate(media, 1)]),
        **{f"word/media/{name}": data for name, data in media.items()},
    })


@pytest.mark.skipif(office_formats.find_soffice() is None, reason="LibreOffice is not installed")
def test_real_libreoffice_old_files_have_their_pictures_read(tmp_path):
    from test_office_formats import _soffice_convert

    seen = []

    def any_picture(path, languages):
        seen.append(path)
        return "Text in the picture"

    outdir = tmp_path / "made"
    outdir.mkdir()
    source = complete_docx(
        tmp_path / "spec.docx", paragraph("REQ-9 The form") + paragraph(docx_picture("rId1", "Form layout")),
        {"image1.png": SCREENSHOT},
    )
    old = _soffice_convert(source, "doc", outdir)
    content = read_docx.read(old, None, None, None, 12000, pictures=reader(any_picture))["content"]
    assert "REQ-9 The form" in content
    assert "[picture 1 text (OCR): Text in the picture]" in content

    pptx = pytest.importorskip("pptx")
    presentation = pptx.Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[5])
    slide.shapes.title.text = "Kickoff"
    slide.shapes.add_picture(io.BytesIO(DIAGRAM), 0, 0)
    deck = tmp_path / "deck.pptx"
    presentation.save(deck)
    slides = doc_text.pptx_slides(_soffice_convert(deck, "ppt", outdir), reader(any_picture))
    assert "[picture 1 text (OCR): Text in the picture]" in slides[0]["lines"]


def test_search_finds_a_paragraph_by_the_alt_text_of_its_pictures(spec_docx, monkeypatch, capsys):
    import search_document

    monkeypatch.setattr(sys, "argv", ["search_document", str(spec_docx), "Help icon", "--context-lines", "0"])

    assert search_document.main() == 0

    found = json.loads(capsys.readouterr().out)["matches"]
    assert [match["paragraph"] for match in found] == [2]
    assert "[picture 4: Help icon]" in found[0]["text"]


def test_a_document_of_pictures_only_is_not_empty(tmp_path, engine):
    """A specification that is only pasted screenshots, with no typed text at all."""
    path = write_docx(tmp_path / "scans.docx", paragraph(docx_picture("rId1", None, 1)), parts={
        "word/_rels/document.xml.rels": rels([("rId1", "image", "media/image1.png")]),
        "word/media/image1.png": DIAGRAM,
    })

    assert read_docx.read(path, None, None, None, 12000)["content"] == ""

    result = read_docx.read(path, None, None, None, 12000, pictures=reader(engine))
    assert result["content"] == "[picture 1 text (OCR): Error 403: access denied]"
