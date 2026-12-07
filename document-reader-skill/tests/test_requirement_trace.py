import json
import subprocess
import sys
from pathlib import Path

import build_cache
import query_cache
import requirement_trace

SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"

SPEC = """# Checkout
Rules for checkout. Files are UTF-8 and dates ISO-8601.

## Limits
- REQ-1 A cart holds at most 50 items.
- REQ-2 Guests may check out.
  Guests give an email address, as REQ-2 says.
- REQ-10 A cart expires after a day.

## Fees
| ID | Fee |
|----|-----|
| REQ-3 | 2% for cards, see REQ-1 |

## FR-3 Search
Search by name.

## FR-3.1 Search filters
Filters narrow FR-3 results. Out of scope: REQ-9.
"""

TESTS_CSV = "Test,Requirement,Steps\nTC-1,REQ-1,Add 51 items\nTC-2,REQ-9,Pay twice\n"


def _build(tmp_path, manifest_for, id_pattern=None, files=None):
    spec = tmp_path / "spec.md"
    spec.write_text(SPEC, encoding="utf-8")
    tests = tmp_path / "tests.csv"
    tests.write_text(TESTS_CSV, encoding="utf-8")
    cache_dir = tmp_path / ".document-reader"
    manifest = manifest_for(files or [spec, tests], cache_dir)
    build_cache.build(manifest, cache_dir, window=500, id_pattern=id_pattern)
    return cache_dir


def _places(entries):
    return [(entry["doc_id"], entry.get("in_requirement")) for entry in entries]


def test_lookup_returns_the_definition_and_every_citation(tmp_path, manifest_for):
    cache_dir = _build(tmp_path, manifest_for)
    result = requirement_trace.lookup(cache_dir, "REQ-1")
    assert result["source"] == "cache"
    [definition] = result["definitions"]
    assert definition["doc_id"] == "spec-md"
    assert definition["label"] == "Limits"
    assert definition["text"] == "- REQ-1 A cart holds at most 50 items."
    assert definition["block_line"] == 2
    # REQ-10 is another ID, not a citation of REQ-1.
    assert sorted(_places(result["citations"])) == [("spec-md", "REQ-3"), ("tests-csv", "TC-1")]
    csv_citation = next(c for c in result["citations"] if c["doc_id"] == "tests-csv")
    assert csv_citation["cell"] == "B2"
    assert csv_citation["text"] == "TC-1 | REQ-1 | Add 51 items"
    assert result["warnings"] == []


def test_lookup_skips_a_requirement_citing_itself(tmp_path, manifest_for):
    cache_dir = _build(tmp_path, manifest_for)
    result = requirement_trace.lookup(cache_dir, "REQ-2")
    assert len(result["definitions"]) == 1
    assert result["definitions"][0]["text"].endswith("as REQ-2 says.")
    assert result["citations"] == []


def test_lookup_matches_the_whole_id_only(tmp_path, manifest_for):
    cache_dir = _build(tmp_path, manifest_for)
    result = requirement_trace.lookup(cache_dir, "FR-3")
    [definition] = result["definitions"]
    assert definition["text"].startswith("## FR-3 Search")
    # FR-3.1 is its own requirement; only the sentence in it cites FR-3.
    assert _places(result["citations"]) == [("spec-md", "FR-3.1")]
    assert "Filters narrow FR-3 results" in result["citations"][0]["text"]


def test_lookup_of_an_id_defined_nowhere_says_so(tmp_path, manifest_for):
    cache_dir = _build(tmp_path, manifest_for)
    result = requirement_trace.lookup(cache_dir, "req-9")
    assert result["requirement_id"] == "REQ-9"
    assert result["definitions"] == []
    assert sorted(_places(result["citations"])) == [("spec-md", "FR-3.1"), ("tests-csv", "TC-2")]
    assert any("defined in no document" in warning for warning in result["warnings"])


def test_check_lists_cited_ids_that_nothing_defines(tmp_path, manifest_for):
    cache_dir = _build(tmp_path, manifest_for)
    result = requirement_trace.check(cache_dir)
    assert [entry["requirement_id"] for entry in result["undefined"]] == ["REQ-9"]
    assert result["undefined"][0]["citation_count"] == 2
    # UTF-8 and ISO-8601 look like IDs, but no document defines anything of their kind.
    assert result["other_ids"] == {"ISO": ["ISO-8601"], "UTF": ["UTF-8"]}
    assert "uncited" not in result
    assert result["summary"]["undefined"] == 1


def test_check_can_list_ids_defined_but_never_cited(tmp_path, manifest_for):
    cache_dir = _build(tmp_path, manifest_for)
    result = requirement_trace.check(cache_dir, uncited=True)
    uncited = [entry["requirement_id"] for entry in result["uncited"]]
    # TC-1 and TC-2 are defined by their rows; REQ-1, REQ-9 and FR-3 are cited.
    assert uncited == ["REQ-2", "REQ-10", "REQ-3", "FR-3.1", "TC-1", "TC-2"]
    assert result["uncited"][0]["definitions"][0]["doc_id"] == "spec-md"


def test_check_bounds_its_lists(tmp_path, manifest_for):
    cache_dir = _build(tmp_path, manifest_for)
    result = requirement_trace.check(cache_dir, uncited=True, max_results=2)
    assert len(result["undefined"]) + len(result["uncited"]) == 2
    assert result["truncated"] is True


def test_the_id_pattern_given_to_build_cache_is_reused(tmp_path, manifest_for):
    stories = tmp_path / "stories.md"
    stories.write_text("# Stories\nSTORY#7 Users reset a password.\n\nSee STORY#7 and STORY#8.\n", encoding="utf-8")
    cache_dir = tmp_path / ".document-reader"
    build_cache.build(manifest_for([stories], cache_dir), cache_dir, window=500, id_pattern=r"STORY#\d+")
    assert json.loads((cache_dir / "index.json").read_text(encoding="utf-8"))["id_pattern"] == r"STORY#\d+"

    result = requirement_trace.lookup(cache_dir, "STORY#7")
    assert result["definitions"][0]["text"] == "STORY#7 Users reset a password."
    assert len(result["citations"]) == 1
    assert [entry["requirement_id"] for entry in requirement_trace.check(cache_dir)["undefined"]] == ["STORY#8"]


def test_an_id_that_does_not_fit_the_pattern_is_flagged(tmp_path, manifest_for):
    cache_dir = _build(tmp_path, manifest_for)
    result = requirement_trace.lookup(cache_dir, "login rule")
    assert any("does not match" in warning for warning in result["warnings"])


def test_without_a_cache_the_manifest_documents_are_read(tmp_path, manifest_for):
    spec = tmp_path / "spec.md"
    spec.write_text(SPEC, encoding="utf-8")
    tests = tmp_path / "tests.csv"
    tests.write_text(TESTS_CSV, encoding="utf-8")
    cache_dir = tmp_path / ".document-reader"
    manifest_for([spec, tests], cache_dir)
    result = requirement_trace.lookup(cache_dir, "REQ-1")
    assert result["source"] == "documents"
    assert result["definitions"][0]["text"] == "- REQ-1 A cart holds at most 50 items."
    assert len(result["citations"]) == 2


def test_without_cache_or_manifest_it_says_what_to_run(tmp_path):
    result = requirement_trace.lookup(tmp_path / ".document-reader", "REQ-1")
    assert result["definitions"] == [] and result["citations"] == []
    assert any("index_documents.py" in warning for warning in result["warnings"])


def test_a_stale_document_is_flagged_and_its_text_withheld(tmp_path, manifest_for):
    cache_dir = _build(tmp_path, manifest_for)
    (tmp_path / "spec.md").write_text(SPEC.replace("50 items", "60 items"), encoding="utf-8")
    manifest_for([tmp_path / "spec.md", tmp_path / "tests.csv"], cache_dir)
    result = requirement_trace.lookup(cache_dir, "REQ-1")
    [definition] = result["definitions"]
    assert definition["stale"] is True and "text" not in definition
    assert any("stale" in warning for warning in result["warnings"])


def test_the_doc_filter_limits_the_documents_read(tmp_path, manifest_for):
    cache_dir = _build(tmp_path, manifest_for)
    result = requirement_trace.lookup(cache_dir, "REQ-1", doc="tests-csv")
    assert result["definitions"] == []
    assert _places(result["citations"]) == [("tests-csv", "TC-1")]


def test_cli_requirement_and_check(tmp_path, manifest_for):
    cache_dir = _build(tmp_path, manifest_for)
    script = str(SCRIPTS / "query_cache.py")
    done = subprocess.run(
        [sys.executable, script, "--cache-dir", str(cache_dir), "--requirement", "REQ-1"],
        capture_output=True, check=True,
    )
    assert len(json.loads(done.stdout.decode("utf-8"))["definitions"]) == 1
    done = subprocess.run(
        [sys.executable, script, "--cache-dir", str(cache_dir), "--check-requirements", "--uncited"],
        capture_output=True, check=True,
    )
    assert json.loads(done.stdout.decode("utf-8"))["undefined"][0]["requirement_id"] == "REQ-9"
    refused = subprocess.run(
        [sys.executable, script, "login", "--cache-dir", str(cache_dir), "--requirement", "REQ-1"],
        capture_output=True,
    )
    assert refused.returncode == 2
    refused = subprocess.run([sys.executable, script, "--cache-dir", str(cache_dir), "--uncited"], capture_output=True)
    assert refused.returncode == 2


def test_query_cache_still_never_imports_openpyxl():
    assert "openpyxl" not in Path(requirement_trace.__file__).read_text(encoding="utf-8")
    assert "openpyxl" not in Path(query_cache.__file__).read_text(encoding="utf-8")
