"""RTF: .rtf files read like Word documents, and Outlook .msg mails whose body is only RTF."""

import json
import struct
import subprocess
import sys
import time
from pathlib import Path

import pytest

import build_cache
import mail_text
import rtf_text
from conftest import msg_tree, write_cfb
from doc_text import docx_headers_footers, docx_items, docx_render

SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"

# The shape Word writes: fonts with a character set, styles by number and English name.
HEADER = (
    rb"{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\froman\fcharset0{\*\panose 02020603050405020304}Times New Roman;}"
    rb"{\f3\froman\fcharset2 Symbol;}{\f10\fnil\fcharset2 Wingdings;}{\f15\fmodern\fcharset128 MS Gothic;}"
    rb"{\f20\fswiss\fcharset163 Arial (Vietnamese);}{\f21\fswiss\fcharset204 Arial Cyr;}}"
    rb"{\colortbl;\red0\green0\blue0;}"
    rb"{\stylesheet{\ql \snext0 Normal;}{\s1\outlinelevel0 \sbasedon0 heading 1;}{\s2\outlinelevel1 heading 2;}"
    rb"{\s5 Title;}{\s6\outlinelevel2 Clause;}{\*\cs10 Default Paragraph Font;}}"
    rb"{\info{\title Not the text}{\author Somebody}}"
)


def rtf(body, header=HEADER):
    return header + b"\r\n" + body + b"}"


def lines(body, header=HEADER):
    return docx_render(rtf_text.rtf_document(rtf(body, header))["items"]).split("\n")


def write_rtf(path, body, header=HEADER):
    path.write_bytes(rtf(body, header))
    return path


def run(script, *args):
    return subprocess.run(
        [sys.executable, "-B", str(SCRIPTS / script), *map(str, args)],
        capture_output=True, text=True, encoding="utf-8",
    )


# --- text ---------------------------------------------------------------------------


def test_paragraphs_headings_and_escapes():
    body = (
        rb"\pard\plain {\b Preamble \{braces\} and a \\ slash}\par\par"
        rb"\pard\plain \s1\outlinelevel0 {Overview\par }"
        rb"\pard\plain One\tab two\line three\emdash four \lquote x\rquote  \ldblquote y\rdblquote\~z non\_break so\-ft\par"
        rb"\pard\plain \s2 Details\par \pard\plain \s5 A title\par \pard\s6 By outline level\par"
        rb"\pard\outlinelevel3 Direct level\par \pard\plain Last, without a closing par"
    )
    assert lines(body) == [
        "Preamble {braces} and a \\ slash", "# Overview",
        "One\ttwo", "three\u2014four \u2018x\u2019 \u201cy\u201d\u00a0z non-break soft",
        "## Details", "# A title", "### By outline level", "#### Direct level", "Last, without a closing par",
    ]


def test_items_are_numbered_like_word_paragraphs():
    items = rtf_text.rtf_document(rtf(rb"\pard One\par\par\pard\s1 Two\par"))["items"]
    assert items == [
        {"kind": "paragraph", "level": None, "text": "One", "index": 1},
        {"kind": "heading", "level": 1, "text": "Two", "index": 2},
    ]


@pytest.mark.parametrize("body", [
    # Word: \uN, then one fallback character, here as a hex escape.
    rb"\pard \uc1 Ng\u432\'75\u7901\'3f\'69 d\'f9ng ph\u7843\'3fi \u273\'64\u259\'61ng nh\u7853\'3fp",
    # No fallback characters, and a group that sets its own count.
    rb"\pard \uc0 Ng\u432 \u7901 i {\uc3 d\u249???ng} ph\u7843 i \u273 \u259 ng nh\u7853 p",
    # Code page 1258: the accents are bytes of their own after the letter, in a Vietnamese font.
    rb"\pard {\f20 Ng\'fd\'f5\'cci d\'f9ng pha\'d2i \'f0\'e3ng nh\'e2\'f2p}",
])
def test_vietnamese_in_unicode_escapes_and_code_page_1258(body):
    assert lines(body) == ["Người dùng phải đăng nhập"]


def test_code_pages_come_from_the_font_then_the_document():
    # The second byte of a Japanese character can be a plain letter: \'83A is one character.
    assert lines(rb"{\f21 \'cf\'f0\'e8\'e2\'e5\'f2} {\f15 \'93\'fa\'96{}\'7b\'83A} \f0\'e9\'80\par") == [
        "Привет 日\ufffd{ア é€"
    ]
    assert lines(rb"{\f15 \'93\'fa\'96\'7b\'8c\'ea \'83A}") == ["日本語 ア"]
    header = rb"{\rtf1\ansi\ansicpg1251\deff0{\fonttbl{\f0 Arial;}{\f1\cpg1253 Greek;}}"
    assert lines(rb"\'cf\'f0\'e8 {\f1 \'c1\'e2} \plain\'e8", header) == ["При Αβ и"]
    # Bytes written as they are, not escaped, and a code page nobody knows.
    assert lines("đã ".encode("utf-8") + b"ok", rb"{\rtf1\ansi\ansicpg65001") == ["đã ok"]
    assert lines(rb"\'e9", rb"{\rtf1\ansi\ansicpg99999") == ["é"]


def test_surrogate_pairs_join_and_a_lone_one_is_replaced():
    body = rb"\uc1 A\u-10179\'3f\u-8704\'3f B\u55357? C\u-8704?D\u150?"
    assert lines(body) == ["A\U0001f600 B\ufffd C\ufffdD\u2013"]


def test_control_words_between_the_halves_of_a_character():
    # LibreOffice converts each half alone, and says so whenever its length changes.
    assert lines(rb"a \uc0 \u-10179\uc1 \u-8704\'3f b") == ["a 😀 b"]
    assert lines(rb"a \u-10179 ?\loch\f0\b \u-8704 ? b") == ["a 😀 b"]
    assert lines(rb"a {\u-10179 ?}{\u-8704 ? b}") == ["a 😀 b"]
    # What ends the text ends the wait for the second half.
    assert lines(rb"a \u-10179 ?\par\u-8704 ? b") == ["a \ufffd", "\ufffd b"]
    assert lines(rb"a \u-10179 ?\v hidden\v0  b") == ["a \ufffd b"]
    assert lines(rb"a \u-10179 ?{\footnote x} b")[0].startswith("a \ufffd")


def test_mac_style_line_ends_and_a_flat_font_table():
    header = rb"{\rtf1\ansi\ansicpg1252\cocoartf2639{\fonttbl\f0\fswiss\fcharset0 Helvetica;\f1\fnil\fcharset163 Arial;}"
    assert lines(b"\\f0 First\\\nSecond \\f1 \\'f0\\\r\nThird", header) == ["First", "Second đ", "Third"]


# --- what is left out -----------------------------------------------------------------


def test_pictures_hidden_text_comments_and_deletions_are_skipped():
    body = (
        rb"\pard Start {\*\shppict{\pict\pngblip 89504e47{\*\blipuid 00}0d0a}}{\nonshppict{\pict\wmetafile8 0100}}"
        rb"{\pict\bin12 }}{{\\\par AB}middle {\v SECRET}{\v\v0 shown }\v GONE\v0 "
        rb"{\*\atnid AB}{\*\atnauthor Name}\chatn{\*\annotation{\*\atnref 1}\pard COMMENT\par}"
        rb"{\deleted old fee}{\revised new fee}{\*\unknowndestination nothing{\par nested}}{\xe\v index entry}"
        rb"{\*\bkmkstart mark}{\object\objemb{\*\objdata 0105}{\result{\pict 00}}} end\par"
    )
    assert lines(body) == ["Start middle shown new fee end"]


def test_the_unicode_version_of_a_pair_is_read():
    assert lines(rb"{\upr{A?B}{\*\ud{A\u7879 ?B}}} next") == ["A\u1ec7B next"]


def test_field_results_are_read_and_instructions_are_not():
    body = (
        rb'\pard See {\field\fldedit{\*\fldinst {HYPERLINK "https://example.com/x"}{{\*\datafield 00}}}'
        rb"{\fldrslt {\ul the spec}}} for more.\par"
    )
    assert lines(body) == ["See the spec for more."]


def test_symbols_keep_their_meaning():
    # Word leaves the result of a SYMBOL field empty: the sign is only in the instruction.
    body = (
        rb'\pard Limit {\field{\*\fldinst SYMBOL 163 \\f "Symbol" \\s 12}{\fldrslt\f3\fs24}} five'
        rb'\par In a result {\field{\*\fldinst SYMBOL 179 \\f "Symbol"}{\fldrslt {\f3\'b3}}} 7'
        rb"\par Font {\f3 a\'b4\u-3917\'b3}, {\f10\'fc\'fe\'20\u-3872?\'61}"
        rb'\par {\field{\*\fldinst SYMBOL 8364 \\u}{\fldrslt}}\par'
    )
    assert lines(body) == ["Limit ≤ five", "In a result ≥ 7", "Font α×≥, ✓☑ →\ufffd", "€"]


def test_a_text_box_is_read_once_after_its_paragraph():
    body = (
        rb"\pard Before {\shp{\*\shpinst\shpleft1{\sp{\sn wzName}{\sv Text Box 1}}"
        rb"{\shptxt \pard\plain REQ-9 in a box\par Second line\par}}"
        rb"{\shprslt{\*\do\dptxbx{\dptxbxtext\pard REQ-9 in a box\par}}}}after\par"
        rb"{\*\do\dobxcolumn{\dptxbxtext\pard Old text box\par}}Next\par"
    )
    assert lines(body) == ["Before after", "REQ-9 in a box", "Second line", "Next", "Old text box"]


# --- lists, tables, notes, headers ---------------------------------------------------------


def test_lists_keep_their_markers():
    body = (
        rb"{\listtext\pard\plain\f3 \'b7\tab}\pard\plain\ls1\ilvl0 REQ-2 bullet\par"
        rb"{\listtext\pard\plain o\tab}\pard\ls1\ilvl1 deeper\par"
        rb"{\pntext\pard\plain\f0 1.\tab}\pard\ls2{\*\pn\pnlvlbody{\pntxta .}} first\par"
        rb"{\listtext\pard\plain REQ-7\tab}\pard\ls3 numbered by its ID\par"
        # A heading's automatic number is left out, as for Word, unless it says more than a number.
        rb"{\listtext\pard\plain 1.2\tab}\pard\s1 Scope\par"
        rb"{\listtext\pard\plain \u272?i\u7873?u 5.\tab}\pard\s2 Payment\par"
    )
    assert lines(body) == [
        "- REQ-2 bullet", "  - deeper", "1. first", "REQ-7 numbered by its ID", "# Scope", "## Điều 5. Payment",
    ]


def test_table_rows_with_empty_cells_paragraphs_and_a_nested_table():
    body = (
        rb"\pard Before\par\trowd\cellx100\cellx200\cellx300\pard\intbl ID\cell Rule\cell Note\cell\row"
        rb"\pard\intbl R-1\cell Lock after 5\par attempts\line now\cell\cell\row"
        rb"\pard\intbl R-2\cell outer\cell \pard\intbl\itap2 in1\nestcell{\nonesttables\par}in2\nestcell"
        rb"{\*\nesttableprops\trowd\cellx50\nestrow}{\nonesttables\par}\pard\intbl\cell\row"
        rb"\pard\intbl\cell\cell\cell\row\pard\itap0 After\par"
    )
    items = rtf_text.rtf_document(rtf(body))["items"]
    assert [(item["kind"], item["text"]) for item in items] == [
        ("paragraph", "Before"), ("table_row", "ID | Rule | Note"),
        ("table_row", "R-1 | Lock after 5 attempts now | "), ("table_row", "R-2 | outer | in1 in2"),
        ("paragraph", "After"),
    ]


def test_a_table_row_that_never_ends_keeps_its_text():
    assert lines(rb"\pard\intbl A\cell B\cell\pard Outside\par\pard\intbl C\cell D") == ["A | B", "Outside", "C | D"]


def test_footnotes_and_endnotes_read_as_in_word():
    body = (
        rb"\pard Fee{\super\chftn{\footnote\pard\plain{\super\chftn} Before tax.\par}} is 2%"
        rb"{\super\chftn{\footnote\ftnalt\pard\chftn  See annex.}}.\par"
        rb"\trowd\pard\intbl R-1\cell Limit{\footnote\pard A second note}\cell\row"
    )
    items = rtf_text.rtf_document(rtf(body))["items"]
    assert items[0]["text"] == "Fee is 2%."
    assert items[0]["noted"] == "Fee[footnote 1] is 2%[endnote 1]."
    assert items[0]["notes"] == [
        {"kind": "footnote", "number": 1, "text": "Before tax."}, {"kind": "endnote", "number": 1, "text": "See annex."},
    ]
    assert docx_render(items) == (
        "Fee[footnote 1] is 2%[endnote 1].\nR-1 | Limit[footnote 2]\n\n"
        "Footnote 1: Before tax.\nEndnote 1: See annex.\nFootnote 2: A second note"
    )


def test_page_headers_and_footers_stay_out_of_the_text(tmp_path):
    body = (
        rb"{\headerl\pard\par}{\headerr\pard Confidential v2.1\par}{\headerf\pard Confidential v2.1\par}"
        rb"{\footer\pard Page {\field{\*\fldinst PAGE}{\fldrslt 1}}\par}\headery720 \pard Body\par"
    )
    path = write_rtf(tmp_path / "h.rtf", body)
    assert [item["text"] for item in docx_items(path)] == ["Body"]
    assert docx_headers_footers(path) == {"headers": ["Confidential v2.1"], "footers": ["Page 1"]}
    assert docx_headers_footers(write_rtf(tmp_path / "plain.rtf", rb"\headery720 Body")) == {}


# --- the scripts ------------------------------------------------------------------------


@pytest.fixture
def sample_rtf(tmp_path):
    return write_rtf(tmp_path / "spec.rtf", (
        rb"{\header Internal\par}\pard\plain\s1 \u272?\u259?ng nh\u7853?p\par"
        rb"\pard\plain REQ-1 Users must log in.\par\pard\s2 Limits\par"
        rb"\trowd\pard\intbl ID\cell Rule\cell\row\pard\intbl REQ-2\cell Lock after 5 attempts\cell\row"
    ))


def test_read_docx_reads_an_rtf_file(sample_rtf):
    result = run("read_docx.py", sample_rtf, "--outline-only")
    assert result.returncode == 0, result.stderr
    outline = json.loads(result.stdout)
    assert outline["outline"] == [
        {"level": 1, "title": "Đăng nhập", "paragraph": 1}, {"level": 2, "title": "Limits", "paragraph": 3},
    ]
    assert (outline["paragraph_count"], outline["table_rows"], outline["headers"]) == (5, 2, ["Internal"])
    result = json.loads(run("read_docx.py", sample_rtf, "--heading", "limits").stdout)
    assert result["content"] == "## Limits\nID | Rule\nREQ-2 | Lock after 5 attempts"


def test_index_cache_and_search_take_an_rtf_file(sample_rtf, tmp_path):
    manifest, cache = tmp_path / "out" / "manifest.json", tmp_path / "out"
    assert run("index_documents.py", tmp_path, "--output", manifest).returncode == 0
    [document] = json.loads(manifest.read_text(encoding="utf-8"))["documents"]
    assert (document["path"], document["type"]) == ("spec.rtf", "docx")
    assert [heading["title"] for heading in document["structure"]["headings"]] == ["Đăng nhập", "Limits"]

    build_cache.build(manifest, cache, window=500)
    blocks = json.loads((cache / "cache" / "spec-rtf.json").read_text(encoding="utf-8"))["blocks"]
    assert [block["block_id"] for block in blocks] == ["ng-nh-p@P1-2", "limits@P3-5", "headers-and-footers"]
    found = json.loads(run("query_cache.py", "--requirement", "REQ-2", "--cache-dir", cache).stdout)
    assert found["definitions"][0]["doc_id"] == "spec-rtf"

    result = json.loads(run("search_document.py", sample_rtf, "dang nhap", "--context-lines", "0").stdout)
    assert result["matches"] == [{"paragraph": 1, "context_start": 1, "context_end": 1, "text": "# Đăng nhập"}]


def test_a_file_that_is_not_rtf_says_so(tmp_path):
    for name, data in (("empty.rtf", b""), ("text.rtf", b"Just words"), ("zip.rtf", b"PK\x03\x04" + b"\0" * 50)):
        path = tmp_path / name
        path.write_bytes(data)
        result = run("read_docx.py", path)
        assert result.returncode == 2 and "error: Not a readable .rtf file" in result.stderr


def test_an_rtf_attachment_is_read_when_asked(tmp_path, sample_rtf):
    pytest.importorskip("olefile")
    path = write_cfb(tmp_path / "mail.msg", msg_tree(
        {0x0037: "Files", 0x1000: "See the file."}, attachments=[("spec.rtf", None, sample_rtf.read_bytes())],
    ))
    [entry] = mail_text.attachment_documents(mail_text.read_message(path), 500)
    assert entry["type"] == "docx" and "REQ-1 Users must log in." in mail_text.blocks_text(entry["blocks"])
    assert mail_text.guess_type("Spec.RTF") == "application/rtf"


# --- HTML wrapped in RTF -----------------------------------------------------------------


# As Outlook wraps an HTML mail: the tags in \*\htmltag groups, the RTF look of them between
# \htmlrtf and \htmlrtf0, the text once, outside both.
WRAPPED_HTML = (
    rb"{\rtf1\ansi\ansicpg1252\fromhtml1 \fbidi \deff0{\fonttbl{\f0\fswiss Arial;}{\f1\fmodern Courier;}"
    rb"{\f2\fnil\fcharset204 Cyr;}}{\colortbl\red0\green0\blue0;}\uc1\pard\plain\deftab360 \f0\fs24 "
    rb"{\*\htmltag19 <html>}{\*\htmltag34 <head>}{\*\htmltag161 <style>\par p \{color:red\}\par </style>}{\*\htmltag41 </head>}"
    rb"{\*\htmltag50 <body lang=3DEN>}{\*\htmltag64 <h2>}\htmlrtf {\b \htmlrtf0 Limits{\*\htmltag72 </h2>}"
    rb"\htmlrtf\par}\htmlrtf0 {\*\htmltag64 <p class=\'22x\'22>}\htmlrtf {\htmlrtf0 Y\'eau c\u7847?u &amp; more: "
    rb"5{\*\htmltag84 &nbsp;}\htmlrtf \'a0\htmlrtf0 {\*\htmltag84 &lt;}\htmlrtf <\htmlrtf0  6 "
    rb"{\*\htmltag84 <b>}\htmlrtf {\b\f2 \htmlrtf0 \'c4\'e0{\*\htmltag92 </b>}\htmlrtf }\htmlrtf0 "
    rb"{\*\htmltag72 </p>}\htmlrtf\par}\htmlrtf0 {\*\mhtmltag84 <img src=cid:1>}"
    rb"{\*\htmltag148 <ul>}{\*\htmltag64 <li>}{\htmlrtf {{\*\pn\pnlvlblt{\pntxtb\'b7}}\li360 {\pntext *\tab} \htmlrtf0 "
    rb"REQ-8 Keep it{\*\htmltag72 </li>}}\htmlrtf\par\htmlrtf0}{\*\htmltag156 </ul>}"
    rb"{\*\htmltag58 </body>}{\*\htmltag27 </html>}}"
)


def test_wrapped_html_is_read_once_as_html():
    document = rtf_text.rtf_document(WRAPPED_HTML)
    assert document["html"] is True
    assert docx_render(document["items"]) == "## Limits\nYêu cầu & more: 5 < 6 Да\n- REQ-8 Keep it"


# --- compressed RTF -----------------------------------------------------------------------


def compress(data):
    """Compressed RTF as [MS-OXRTFCP] defines it, literals only: valid, if not smaller."""
    out, items = bytearray(), [data[index:index + 1] for index in range(len(data))]
    reference = ((207 + len(data)) % 4096) << 4  # to the write position: the end of the data
    items.append(struct.pack(">H", reference))
    for start in range(0, len(items), 8):
        run_items = items[start:start + 8]
        out.append(1 << (len(run_items) - 1) if len(run_items[-1]) == 2 else 0)
        out += b"".join(run_items)
    crc = rtf_text.compressed_checksum(bytes(out))
    return struct.pack("<II4sI", len(out) + 12, len(data), b"LZFu", crc) + bytes(out)


# The worked examples of the specification, sections 3.1.1 and 3.1.2.
SPEC_EXAMPLES = [
    ("2d0000002b0000004c5a4675f1c5c7a703000a007263706731323542320af32068656c090020627705b06c647d0a800fa0",
     b"{\\rtf1\\ansi\\ansicpg1252\\pard hello world}\r\n"),
    ("1a0000001c0000004c5a4675e2d44b51410004205758595a0d6e7d010eb0", b"{\\rtf1 WXYZWXYZWXYZWXYZWXYZ}"),
]


@pytest.mark.parametrize("packed, plain", SPEC_EXAMPLES)
def test_the_examples_of_the_specification_unpack(packed, plain):
    assert rtf_text.unpack_rtf(bytes.fromhex(packed)) == (plain, None)


def test_a_long_text_wraps_around_the_dictionary():
    plain = rtf(b"".join(rb"\pard Line %d of the message\par" % number for number in range(400)))
    assert len(plain) > 8192
    assert rtf_text.unpack_rtf(compress(plain)) == (plain, None)


def test_uncompressed_and_damaged_streams():
    plain = b"{\\rtf1 hello}"
    stored = struct.pack("<II4sI", len(plain) + 12, len(plain), b"MELA", 0) + plain
    assert rtf_text.unpack_rtf(stored) == (plain, None)
    packed = compress(plain)
    data, problem = rtf_text.unpack_rtf(packed[:12] + b"\1\2\3\4" + packed[16:])
    assert data == plain and "checksum" in problem
    data, problem = rtf_text.unpack_rtf(packed[:-6])
    assert plain.startswith(data) and len(data) > 5 and "cut short" in problem
    for bad in (b"", b"\0" * 16, b"LZFu", struct.pack("<II4sI", 12, 5, b"ABCD", 0)):
        with pytest.raises(ValueError, match="compressed RTF"):
            rtf_text.unpack_rtf(bad)


def test_unpacking_stops_at_the_size_limit(monkeypatch):
    # A header that claims little and a stream of references that ask for a lot.
    monkeypatch.setattr(rtf_text, "MAX_UNPACKED_BYTES", 1000)
    body = b"\xff" + b"\x00\x0f" * 8
    bomb = struct.pack("<II4sI", 12 + len(body) * 50, 10, b"LZFu", 0) + body * 50
    with pytest.raises(ValueError, match="more than 1,000 bytes"):
        rtf_text.unpack_rtf(bomb)


def rtf_only_msg(tmp_path, packed, name="rtf.msg"):
    pytest.importorskip("olefile")
    tree = msg_tree({0x0037: "Duyệt", 0x0C1A: "Lan"}, binaries={0x1009: packed}, attachments=[("a.txt", None, b"x")])
    return write_cfb(tmp_path / name, tree)


def test_a_msg_with_only_an_rtf_body_is_read(tmp_path):
    path = rtf_only_msg(tmp_path, compress(rtf(rb"\pard Ch\'e0o,\par\pard REQ-400 Ho\'e0n ti\u7873?n\par")))
    message = mail_text.read_message(path)
    assert (message["body"], message["body_type"]) == ("Chào,\nREQ-400 Hoàn tiền", "text/rtf")
    assert "note" not in message
    found = json.loads(run("search_document.py", path, "REQ-400", "--context-lines", "0").stdout)
    assert found["matches"][0]["text"] == "REQ-400 Hoàn tiền"


def test_a_msg_whose_rtf_wraps_html_is_read_as_html(tmp_path):
    message = mail_text.read_message(rtf_only_msg(tmp_path, compress(WRAPPED_HTML)))
    assert (message["body"].count("REQ-8 Keep it"), message["body_type"]) == (1, "text/html")


def test_a_plain_body_still_comes_first(tmp_path):
    pytest.importorskip("olefile")
    tree = msg_tree({0x0037: "Both", 0x1000: "Plain body"}, binaries={0x1009: compress(rtf(b"RTF body"))})
    assert mail_text.read_message(write_cfb(tmp_path / "both.msg", tree))["body"] == "Plain body"


def test_a_damaged_rtf_body_is_reported_and_the_rest_of_the_mail_is_read(tmp_path):
    good = compress(rtf(rb"\pard REQ-401 Keep\par"))
    message = mail_text.read_message(rtf_only_msg(tmp_path, good[:12] + b"\0\0\0\0" + good[16:], "crc.msg"))
    assert message["body"] == "REQ-401 Keep"
    assert "checksum" in message["note"]
    # The warning goes with the text, so that a search or the cache shows it too.
    shown = mail_text.message_lines(message)
    assert shown[shown.index("") + 1] == f"[{message['note']}]" and "REQ-401 Keep" in shown

    for name, packed in (("zero.msg", b"\0" * 16), ("text.msg", compress(b"no RTF here")), ("none.msg", compress(rtf(b"")))):
        message = mail_text.read_message(rtf_only_msg(tmp_path, packed, name))
        assert message["body"] == "" and message["note"].startswith("the body is only in RTF")
        assert (message["headers"]["subject"], len(message["attachments"])) == ("Duyệt", 1)


# --- hostile files --------------------------------------------------------------------------


def test_deep_groups_are_refused_and_stray_braces_do_no_harm(tmp_path):
    path = tmp_path / "deep.rtf"
    path.write_bytes(b"{\\rtf1 " + b"{" * 1_000_000)
    result = run("read_docx.py", path)
    assert result.returncode == 2 and "nested more than" in result.stderr
    # In a skipped group, the depth costs nothing.
    assert lines(rb"{\*\x " + b"{" * 100_000 + b"}" * 100_000 + b"}Text") == ["Text"]
    assert lines(b"One}Two} {Three") == ["One"]
    assert lines(b"{{{Open") == ["Open"]


def test_counts_that_lie_are_harmless():
    assert lines(rb"One {\pict\bin4000000000 ab} lost") == ["One"]
    assert lines(rb"One {\pict\bin-5 ab}{\bin3 }}}two") == ["One two"]
    assert lines(rb"\uc4000000000 A\u65 BCD{E}\par\uc-3 F\u66 G") == ["AAE", "FBG"]
    assert lines(rb"A\u" + b"9" * 5000 + rb" ?B\par\s" + b"1" * 5000 + b" C\\") == ["A\ufffdB", "C}"]
    assert lines(rb"\'zz\'4 A\u1?\'00\'07B") == ["zz4 AB"]


def test_a_lone_surrogate_does_not_break_the_output(tmp_path):
    result = run("read_docx.py", write_rtf(tmp_path / "s.rtf", rb"A\u55357?"))
    assert result.returncode == 0, result.stderr
    assert json.loads(result.stdout)["content"] == "A\ufffd"


def test_size_and_count_limits(tmp_path, monkeypatch):
    path = write_rtf(tmp_path / "big.rtf", b"x\\par " * 50)
    monkeypatch.setattr(rtf_text, "MAX_RTF_BYTES", 100)
    with pytest.raises(ValueError, match="refusing to read it"):
        docx_items(path)
    monkeypatch.undo()
    monkeypatch.setattr(rtf_text, "MAX_TOKENS", 60)
    with pytest.raises(ValueError, match="more than 60 control words"):
        docx_items(path)
    with pytest.raises(ValueError, match="more than 60 control words"):
        rtf_text.rtf_document(rb"{\rtf1{\*\x " + b"{}" * 100 + b"}}")
    monkeypatch.undo()
    monkeypatch.setattr(rtf_text, "MAX_TEXT_BYTES", 200)
    # Text in a skipped group, such as a picture, does not count.
    assert lines(rb"{\pict " + b"00" * 200 + b"}Text", rb"{\rtf1") == ["Text"]
    with pytest.raises(ValueError, match="more than 200 bytes of text"):
        rtf_text.rtf_document(rtf(b"word " * 50))
    monkeypatch.undo()
    monkeypatch.setattr(rtf_text, "MAX_ITEMS", 20)
    with pytest.raises(ValueError, match="more than 20 paragraphs"):
        docx_items(path)


@pytest.mark.parametrize("piece", [
    b"{\\pict " + b"0123456789abcdef" * 4000 + b"}", b"\\'41", b"\\u7879?", b"{\\b x}", b"x\\cell ", b"{\\*\\x \\{}", b"\\bin1 }",
    b"{\\footnote x}",
])
def test_a_megabyte_of_anything_reads_in_time(piece):
    data = rtf(b"\\pard " + piece * (1_000_000 // len(piece)))
    started = time.monotonic()
    rtf_text.rtf_document(data)
    # About a second at most on a slow machine; the point is that none of them is quadratic.
    assert time.monotonic() - started < 20


@pytest.mark.parametrize("data", [
    # Every header another text, and a font table in every one of a thousand open groups.
    rb"{\rtf1 " + b"".join(b"{\\header h%d\\par}" % number for number in range(150_000)) + b"}",
    rb"{\rtf1 " + b"{" * 990 + rb"{\fonttbl}" * 300_000 + b"}" * 991,
])
def test_many_headers_or_font_tables_read_in_time(data):
    started = time.monotonic()
    rtf_text.rtf_document(data)
    assert time.monotonic() - started < 20


def test_a_second_font_table_counts():
    assert lines(rb"{\fonttbl{\f7\fcharset163 Arial;}}\f7 \'f0") == ["đ"]
