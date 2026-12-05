"""Cross-tool tests for ``word_*`` tools (VAL-WORD-075..077).

These tests verify the cross-cutting / consequential behaviors described
in ``validation-contract.md`` that span more than one tool:

* VAL-WORD-075 — consistency rule: ``word_create_*`` refuses to overwrite
  an existing file (``ERR_INVALID_PARAMS``); every other ``word_*`` tool
  requires the file to exist (``ERR_FILE_NOT_FOUND``).
* VAL-WORD-076 — ``word_format_run`` with all-None arguments is a true
  no-op: the file's SHA256 is unchanged.
* VAL-WORD-077 — ``word_find_replace``'s reported ``replacements`` count
  equals the number of ``find`` matches in the document, and the file
  contains zero remaining matches afterwards.
"""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest
from docx import Document

from office_mcp.errors import (
    ERR_FILE_NOT_FOUND,
    ERR_INVALID_PARAMS,
    OfficeMCPError,
)
from server import mcp


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _tool(name: str):
    return mcp._tool_manager._tools[name].fn


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


# ---------------------------------------------------------------------------
# VAL-WORD-075 — create refuses overwrite; modify requires existing
# ---------------------------------------------------------------------------


# Tools whose name starts with `word_create_` (these refuse overwrite)
_CREATE_TOOLS = [
    "word_create_document",
]

# All other 7 core word_* tools (these require the file to exist)
_MODIFY_TOOLS = [
    "word_get_info",
    "word_list_paragraphs",
    "word_read_paragraph",
    "word_add_paragraph",
    "word_add_heading",
    "word_find_replace",
    "word_format_run",
]


@pytest.mark.parametrize("tool_name", _CREATE_TOOLS)
def test_word_create_refuses_overwrite_param(tmp_workdir: Path, tool_name: str) -> None:
    """VAL-WORD-075 part A: ``word_create_*`` raises ERR_INVALID_PARAMS when target exists."""
    out = tmp_workdir / "existing.docx"
    # Make a real file at the path (by creating a doc via the docx lib)
    Document().save(str(out))
    sha_before = _sha256(out)
    mtime_before = out.stat().st_mtime

    fn = _tool(tool_name)
    with pytest.raises(OfficeMCPError) as exc:
        fn(path=str(out), title="dup")
    assert exc.value.code == ERR_INVALID_PARAMS
    # File unchanged
    assert _sha256(out) == sha_before
    assert out.stat().st_mtime == mtime_before


@pytest.mark.parametrize("tool_name", _MODIFY_TOOLS)
def test_word_modify_requires_existing(tmp_workdir: Path, tool_name: str) -> None:
    """VAL-WORD-075 part B: non-create tools raise ERR_FILE_NOT_FOUND when target is missing."""
    out = tmp_workdir / "absent.docx"
    assert not out.exists()
    fn = _tool(tool_name)
    # Each tool has a slightly different signature; build a minimal valid kwargs dict
    if tool_name == "word_get_info":
        args = {"path": str(out)}
    elif tool_name == "word_list_paragraphs":
        args = {"path": str(out)}
    elif tool_name == "word_read_paragraph":
        args = {"path": str(out), "index": 0}
    elif tool_name == "word_add_paragraph":
        args = {"path": str(out), "text": "x"}
    elif tool_name == "word_add_heading":
        args = {"path": str(out), "text": "x"}
    elif tool_name == "word_find_replace":
        args = {"path": str(out), "find": "x", "replace": "y"}
    elif tool_name == "word_format_run":
        args = {"path": str(out), "paragraph_index": 0, "run_index": 0, "bold": True}
    else:
        raise AssertionError(f"unhandled tool: {tool_name}")
    with pytest.raises(OfficeMCPError) as exc:
        fn(**args)
    assert exc.value.code == ERR_FILE_NOT_FOUND
    # File should not have been created
    assert not out.exists()


# ---------------------------------------------------------------------------
# VAL-WORD-076 — format_run all-None is a true no-op (SHA256 unchanged)
# ---------------------------------------------------------------------------


def test_word_format_run_all_none_noop_sha256(tmp_workdir: Path) -> None:
    """VAL-WORD-076: format_run with all-None args leaves the file bytes untouched."""
    out = tmp_workdir / "noop.docx"
    # Seed with a paragraph with a known run
    doc = Document()
    doc.add_paragraph("hello")
    doc.save(str(out))
    sha_before = _sha256(out)

    fn = _tool("word_format_run")
    result = fn(path=str(out), paragraph_index=0, run_index=0)
    assert result == {"ok": True}

    sha_after = _sha256(out)
    assert sha_before == sha_after


# ---------------------------------------------------------------------------
# VAL-WORD-077 — find_replace count matches in-file occurrence count
# ---------------------------------------------------------------------------


def test_word_find_replace_count_matches_in_file(tmp_workdir: Path) -> None:
    """VAL-WORD-077: reported replacements equals actual count of find matches in file."""
    out = tmp_workdir / "fr_count.docx"
    # Build a doc with the pattern "x" distributed across paragraphs and runs.
    # 4 paragraphs, total of 7 occurrences of "x".
    doc = Document()
    p1 = doc.add_paragraph("x x x")  # 3 occurrences (single run)
    p2 = doc.add_paragraph()  # 2 occurrences across two runs
    p2.add_run("x")
    p2.add_run(" x")
    p3 = doc.add_paragraph("xxxx")  # 4 occurrences
    p4 = doc.add_paragraph("y")  # 0 occurrences
    doc.save(str(out))

    expected_count = (
        "x x x".count("x")
        + "x x".count("x")  # "x x" after concatenation of runs
        + "xxxx".count("x")
        + "y".count("x")
    )

    fn = _tool("word_find_replace")
    result = fn(path=str(out), find="x", replace="z", case_sensitive=True)
    assert result["replacements"] == expected_count

    # Reload and confirm zero remaining matches
    doc = Document(out)
    for p in doc.paragraphs:
        assert "x" not in p.text


def test_word_find_replace_count_matches_in_file_case_insensitive(tmp_workdir: Path) -> None:
    """VAL-WORD-077: case-insensitive count matches the case-folded text."""
    out = tmp_workdir / "fr_ci.docx"
    doc = Document()
    doc.add_paragraph("Foo foo FOO")
    doc.add_paragraph("bar")
    doc.save(str(out))

    fn = _tool("word_find_replace")
    result = fn(path=str(out), find="foo", replace="baz", case_sensitive=False)
    # 3 matches (case-insensitive)
    assert result["replacements"] == 3
    doc = Document(out)
    for p in doc.paragraphs:
        assert "foo" not in p.text.lower()
