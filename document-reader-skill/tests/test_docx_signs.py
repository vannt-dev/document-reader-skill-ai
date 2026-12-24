"""Signs a .docx keeps as elements of their own, not as text: losing one changes what a rule says."""

import doc_text
import pytest
import requirement_trace
from cache_changes import DEFAULT_ID_PATTERN
from conftest import write_docx


def sign(font, code):
    return f'<w:sym w:font="{font}" w:char="{code}"/>'


def texts(tmp_path, runs):
    path = write_docx(tmp_path / "signs.docx", f"<w:p>{runs}</w:p>")
    return [item["text"] for item in doc_text.docx_items(path)]


@pytest.mark.parametrize("font, code, shown", [
    ("Symbol", "F0A3", "≤"),  # what Word writes: the font's code in the private use area
    ("Symbol", "00A3", "≤"),
    ("Symbol", "F0B3", "≥"),
    ("Symbol", "F0B9", "≠"),
    ("Wingdings", "F0FE", "☑"),
    ("wingdings", "f0fc", "✓"),
    ("Segoe UI Symbol", "2713", "✓"),  # a font with Unicode codes
    ("Arial", "00B5", "µ"),
])
def test_a_sign_is_read_as_its_character(tmp_path, font, code, shown):
    runs = f'<w:r><w:t xml:space="preserve">Limit </w:t>{sign(font, code)}<w:t xml:space="preserve"> five</w:t></w:r>'
    assert texts(tmp_path, runs) == [f"Limit {shown} five"]


@pytest.mark.parametrize("font, code", [("Webdings", "F061"), ("Wingdings 2", "F052"), ("Symbol", "F080"), ("X", "D800")])
def test_a_sign_without_a_known_character_still_shows_that_there_is_one(tmp_path, font, code):
    assert texts(tmp_path, f"<w:r><w:t>a</w:t>{sign(font, code)}<w:t>b</w:t></w:r>") == ["a\ufffdb"]


@pytest.mark.parametrize("attributes", ["", 'w:font="Symbol"', 'w:font="Symbol" w:char="zz"', 'w:char="110000"', 'w:char="0"'])
def test_a_damaged_sign_does_not_stop_the_reader(tmp_path, attributes):
    assert texts(tmp_path, f"<w:r><w:t>a</w:t><w:sym {attributes}/><w:t>b</w:t></w:r>") == ["a\ufffdb"]


def test_a_non_breaking_hyphen_stays_in_a_requirement_id(tmp_path):
    runs = "<w:r><w:t>REQ</w:t><w:noBreakHyphen/><w:t>12 Lock the ac</w:t><w:softHyphen/><w:t>count</w:t></w:r>"
    assert texts(tmp_path, runs) == ["REQ-12 Lock the account"]
    block = {"block_id": 1, "label": "x", "ref": {}, "content": {"text": texts(tmp_path, runs)[0]}}
    found = requirement_trace.trace(
        [({"doc_id": "d", "path": "d"}, [block], False)], "REQ-12", DEFAULT_ID_PATTERN, [], 10,
    )
    assert len(found["definitions"]) + len(found["citations"]) == 1


def test_a_deleted_sign_is_left_out_of_the_text_and_kept_in_the_change(tmp_path):
    runs = (
        '<w:r><w:t xml:space="preserve">at </w:t></w:r>'
        f'<w:del w:id="1" w:author="An"><w:r>{sign("Symbol", "F0A3")}</w:r></w:del>'
        f'<w:ins w:id="2" w:author="An"><w:r>{sign("Symbol", "F0B3")}</w:r></w:ins>'
        "<w:r><w:t>5</w:t></w:r>"
    )
    path = write_docx(tmp_path / "changed.docx", f"<w:p>{runs}</w:p>")
    item = doc_text.docx_items(path)[0]
    assert item["text"] == "at ≥5"
    assert [(change["type"], change["text"]) for change in item["revisions"]] == [("deleted", "≤"), ("inserted", "≥")]
