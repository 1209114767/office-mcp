"""Tests for the 8 core ``word_*`` tools (VAL-WORD-001..VAL-WORD-042).

Each test exercises one assertion ID from
``validation-contract.md`` (Area: Word). The tests invoke the tool
functions directly via the ``.fn`` attribute on the FastMCP-managed
``Tool`` objects, so they exercise the Python entry point without
spinning up the JSON-RPC server.

Conventions:
- The ``tmp_workdir`` fixture (from ``conftest.py``) provides a fresh
  scratch directory per test. All file paths resolve under it.
- Tests open the saved ``.docx`` with ``python-docx`` and inspect the
  in-memory model to verify behavior (this is what the contract calls
  "file state after the call").
- Error cases use ``pytest.raises(OfficeMCPError)`` and assert on the
  numeric ``code`` and the message contents.
"""

from __future__ import annotations

import hashlib
import os
from pathlib import Path

import pytest
from docx import Document

from office_mcp.errors import (
    ERR_FILE_NOT_FOUND,
    ERR_INVALID_PARAMS,
    ERR_UNSUPPORTED_FMT,
    OfficeMCPError,
)
from server import mcp


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _tool(name: str):
    """Return the raw function behind a registered FastMCP tool."""
    return mcp._tool_manager._tools[name].fn


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


# Convenience aliases used throughout the file
word_create_document = _tool("word_create_document")
word_get_info = _tool("word_get_info")
word_list_paragraphs = _tool("word_list_paragraphs")
word_read_paragraph = _tool("word_read_paragraph")
word_add_paragraph = _tool("word_add_paragraph")
word_add_heading = _tool("word_add_heading")
word_find_replace = _tool("word_find_replace")
word_format_run = _tool("word_format_run")


# ---------------------------------------------------------------------------
# VAL-WORD-001..005 — word_create_document
# ---------------------------------------------------------------------------


def test_word_create_document_creates_file(tmp_workdir: Path) -> None:
    """VAL-WORD-001: new .docx at absolute path with title as first paragraph."""
    out = tmp_workdir / "report.docx"
    result = word_create_document(path=str(out), title="Quarterly Report")
    assert out.exists()
    doc = Document(out)
    assert doc.paragraphs[0].text == "Quarterly Report"
    assert len(doc.paragraphs) == 1
    assert result["path"] == str(out)
    assert Path(result["path"]).is_absolute()


def test_word_create_document_no_title(tmp_workdir: Path) -> None:
    """VAL-WORD-002: no title -> single empty paragraph."""
    out = tmp_workdir / "empty.docx"
    result = word_create_document(path=str(out), title=None)
    assert out.exists()
    doc = Document(out)
    assert len(doc.paragraphs) == 1
    assert doc.paragraphs[0].text == ""
    assert result["path"] == str(out)


def test_word_create_document_refuses_overwrite(tmp_workdir: Path) -> None:
    """VAL-WORD-003: existing file -> ERR_INVALID_PARAMS, file unchanged."""
    out = tmp_workdir / "exists.docx"
    word_create_document(path=str(out), title="Original")
    mtime_before = out.stat().st_mtime
    sha_before = _sha256(out)
    with pytest.raises(OfficeMCPError) as exc:
        word_create_document(path=str(out), title="Overwrite attempt")
    assert exc.value.code == ERR_INVALID_PARAMS
    assert "already exists" in exc.value.message.lower()
    # File is unchanged
    assert out.stat().st_mtime == mtime_before
    assert _sha256(out) == sha_before


def test_word_create_document_creates_parents(tmp_workdir: Path) -> None:
    """VAL-WORD-004: nested not-yet-existing directory is created."""
    out = tmp_workdir / "nested" / "inner" / "new.docx"
    assert not out.parent.exists()
    result = word_create_document(path=str(out), title="Inside nested dirs")
    assert out.parent.is_dir()
    assert out.exists()
    doc = Document(out)
    assert doc.paragraphs[0].text == "Inside nested dirs"
    assert result["path"] == str(out)


def test_word_create_document_empty_path(tmp_workdir: Path) -> None:
    """VAL-WORD-005: empty path -> ERR_INVALID_PARAMS, no file created."""
    with pytest.raises(OfficeMCPError) as exc:
        word_create_document(path="", title="x")
    assert exc.value.code == ERR_INVALID_PARAMS
    # No file should appear in tmp_workdir
    assert list(tmp_workdir.iterdir()) == []


# ---------------------------------------------------------------------------
# VAL-WORD-006..010 — word_get_info
# ---------------------------------------------------------------------------


def _seed_docx_with_content(
    path: Path,
    paragraphs: list[str] | None = None,
    table_rows: int = 0,
    table_cols: int = 0,
    title: str | None = None,
    image_path: Path | None = None,
) -> None:
    """Build a .docx on disk with the given content."""
    doc = Document()
    cp = doc.core_properties
    if title:
        cp.title = title
    if paragraphs:
        for text in paragraphs:
            doc.add_paragraph(text)
    if table_rows and table_cols:
        doc.add_table(rows=table_rows, cols=table_cols)
    if image_path and image_path.exists():
        doc.add_picture(str(image_path))
    doc.save(str(path))


def test_word_get_info_counts(tmp_workdir: Path) -> None:
    """VAL-WORD-006: returns paragraphs/sections/tables/images counts + properties."""
    out = tmp_workdir / "info.docx"
    # Build with 3 paragraphs and a 2x2 table
    doc = Document()
    for t in ("alpha", "beta", "gamma"):
        doc.add_paragraph(t)
    doc.add_table(rows=2, cols=2)
    cp = doc.core_properties
    cp.title = "T"
    cp.author = "A"
    doc.save(str(out))

    result = word_get_info(path=str(out))
    assert result["paragraphs"] == 3
    assert result["sections"] == 1
    assert result["tables"] == 1
    assert result["images"] == 0
    assert result["properties"]["title"] == "T"
    assert result["properties"]["author"] == "A"


def test_word_get_info_empty_doc(tmp_workdir: Path) -> None:
    """VAL-WORD-007: empty doc -> paragraphs=1, sections=1, tables/images=0."""
    out = tmp_workdir / "empty.docx"
    word_create_document(path=str(out), title=None)
    result = word_get_info(path=str(out))
    assert result["paragraphs"] == 1
    assert result["sections"] == 1
    assert result["tables"] == 0
    assert result["images"] == 0
    assert isinstance(result["properties"], dict)


def test_word_get_info_missing_file(tmp_workdir: Path) -> None:
    """VAL-WORD-008: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.docx"
    with pytest.raises(OfficeMCPError) as exc:
        word_get_info(path=str(out))
    assert exc.value.code == ERR_FILE_NOT_FOUND
    assert str(out) in exc.value.message


def test_word_get_info_wrong_extension(tmp_workdir: Path) -> None:
    """VAL-WORD-009: non-.docx -> ERR_UNSUPPORTED_FMT."""
    out = tmp_workdir / "notes.txt"
    out.write_text("hello", encoding="utf-8")
    with pytest.raises(OfficeMCPError) as exc:
        word_get_info(path=str(out))
    assert exc.value.code == ERR_UNSUPPORTED_FMT


def test_word_get_info_after_modifications(tmp_workdir: Path) -> None:
    """VAL-WORD-010: counts increment after modifications (add_paragraph + table via python-docx)."""
    out = tmp_workdir / "modified.docx"
    word_create_document(path=str(out), title="initial")
    word_add_paragraph(path=str(out), text="added-1")
    word_add_paragraph(path=str(out), text="added-2")
    # word_add_table is implemented in a later milestone; here we use
    # python-docx directly to seed a table so we exercise
    # ``word_get_info`` re-reading disk state.
    doc = Document(out)
    doc.add_table(rows=2, cols=2)
    doc.save(str(out))
    result = word_get_info(path=str(out))
    assert result["tables"] == 1
    assert result["paragraphs"] >= 3


# ---------------------------------------------------------------------------
# VAL-WORD-011..015 — word_list_paragraphs
# ---------------------------------------------------------------------------


def test_word_list_paragraphs_basic(tmp_workdir: Path) -> None:
    """VAL-WORD-011: lists all paragraphs with index/style/text/runs."""
    out = tmp_workdir / "list.docx"
    doc = Document()
    doc.add_paragraph("Hello")
    doc.add_paragraph("World", style="Heading 1")
    doc.save(str(out))

    result = word_list_paragraphs(path=str(out))
    assert len(result) >= 2
    assert result[0]["index"] == 0
    assert result[0]["text"] == "Hello"
    assert result[0]["style"] == "Normal"
    assert isinstance(result[0]["runs"], list)
    assert result[1]["style"] == "Heading 1"
    assert result[1]["text"] == "World"


def test_word_list_paragraphs_empty(tmp_workdir: Path) -> None:
    """VAL-WORD-012: empty doc -> single empty entry or []."""
    out = tmp_workdir / "empty.docx"
    word_create_document(path=str(out), title=None)
    result = word_list_paragraphs(path=str(out))
    # Either empty list or a single entry with empty text
    if result:
        assert result[0]["text"] == ""


def test_word_list_paragraphs_missing_file(tmp_workdir: Path) -> None:
    """VAL-WORD-013: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.docx"
    with pytest.raises(OfficeMCPError) as exc:
        word_list_paragraphs(path=str(out))
    assert exc.value.code == ERR_FILE_NOT_FOUND


def test_word_list_paragraphs_multiple_runs(tmp_workdir: Path) -> None:
    """VAL-WORD-014: preserves run boundaries within a single paragraph."""
    out = tmp_workdir / "runs.docx"
    doc = Document()
    p = doc.add_paragraph()
    r1 = p.add_run("Hello ")
    r2 = p.add_run("World")
    r2.bold = True
    doc.save(str(out))

    result = word_list_paragraphs(path=str(out))
    assert len(result[0]["runs"]) == 2
    assert result[0]["runs"][1]["bold"] is True
    full = "".join(r["text"] for r in result[0]["runs"])
    assert full == "Hello World"


def test_word_list_paragraphs_wrong_extension(tmp_workdir: Path) -> None:
    """VAL-WORD-015: non-.docx -> ERR_UNSUPPORTED_FMT."""
    out = tmp_workdir / "old.doc"
    out.write_text("dummy", encoding="utf-8")
    with pytest.raises(OfficeMCPError) as exc:
        word_list_paragraphs(path=str(out))
    assert exc.value.code == ERR_UNSUPPORTED_FMT


# ---------------------------------------------------------------------------
# VAL-WORD-016..020 — word_read_paragraph
# ---------------------------------------------------------------------------


def test_word_read_paragraph_first(tmp_workdir: Path) -> None:
    """VAL-WORD-016: index=0 returns the first paragraph."""
    out = tmp_workdir / "first.docx"
    word_create_document(path=str(out), title="First paragraph")
    result = word_read_paragraph(path=str(out), index=0)
    assert result["index"] == 0
    assert result["text"] == "First paragraph"
    assert isinstance(result["style"], str)
    assert isinstance(result["runs"], list)


def test_word_read_paragraph_by_index(tmp_workdir: Path) -> None:
    """VAL-WORD-017: index=2 returns the third paragraph."""
    out = tmp_workdir / "third.docx"
    word_create_document(path=str(out), title="p0")
    word_add_paragraph(path=str(out), text="p1")
    word_add_paragraph(path=str(out), text="p2")
    word_add_paragraph(path=str(out), text="p3")
    result = word_read_paragraph(path=str(out), index=2)
    assert result["index"] == 2
    assert result["text"] == "p2"


def test_word_read_paragraph_out_of_range(tmp_workdir: Path) -> None:
    """VAL-WORD-018: index>=count -> ERR_INVALID_PARAMS."""
    out = tmp_workdir / "short.docx"
    word_create_document(path=str(out), title="only")
    with pytest.raises(OfficeMCPError) as exc:
        word_read_paragraph(path=str(out), index=999)
    assert exc.value.code == ERR_INVALID_PARAMS
    msg = exc.value.message.lower()
    assert "index" in msg or "range" in msg


def test_word_read_paragraph_missing_file(tmp_workdir: Path) -> None:
    """VAL-WORD-019: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.docx"
    with pytest.raises(OfficeMCPError) as exc:
        word_read_paragraph(path=str(out), index=0)
    assert exc.value.code == ERR_FILE_NOT_FOUND


def test_word_read_paragraph_negative_index(tmp_workdir: Path) -> None:
    """VAL-WORD-020: negative index -> ERR_INVALID_PARAMS."""
    out = tmp_workdir / "neg.docx"
    word_create_document(path=str(out), title="x")
    with pytest.raises(OfficeMCPError) as exc:
        word_read_paragraph(path=str(out), index=-1)
    assert exc.value.code == ERR_INVALID_PARAMS


# ---------------------------------------------------------------------------
# VAL-WORD-021..025 — word_add_paragraph
# ---------------------------------------------------------------------------


def test_word_add_paragraph_appends(tmp_workdir: Path) -> None:
    """VAL-WORD-021: appends a paragraph and returns its new index."""
    out = tmp_workdir / "add.docx"
    word_create_document(path=str(out), title="initial")
    pre_count = len(Document(out).paragraphs)
    result = word_add_paragraph(path=str(out), text="Added body")
    assert isinstance(result["index"], int)
    doc = Document(out)
    assert doc.paragraphs[-1].text == "Added body"
    listing = word_list_paragraphs(path=str(out))
    assert listing[-1]["text"] == "Added body"
    # Index is the last position
    assert result["index"] == len(doc.paragraphs) - 1


def test_word_add_paragraph_with_style(tmp_workdir: Path) -> None:
    """VAL-WORD-022: honors a non-default style."""
    out = tmp_workdir / "styled.docx"
    word_create_document(path=str(out), title="start")
    result = word_add_paragraph(path=str(out), text="Quote", style="Intense Quote")
    doc = Document(out)
    assert doc.paragraphs[-1].style.name == "Intense Quote"
    assert isinstance(result["index"], int)


def test_word_add_paragraph_empty_text(tmp_workdir: Path) -> None:
    """VAL-WORD-023: empty text creates an empty paragraph."""
    out = tmp_workdir / "empty_para.docx"
    word_create_document(path=str(out), title="start")
    pre = len(Document(out).paragraphs)
    result = word_add_paragraph(path=str(out), text="")
    doc = Document(out)
    assert isinstance(result["index"], int)
    assert len(doc.paragraphs) == pre + 1
    assert doc.paragraphs[-1].text == ""


def test_word_add_paragraph_missing_file(tmp_workdir: Path) -> None:
    """VAL-WORD-024: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.docx"
    with pytest.raises(OfficeMCPError) as exc:
        word_add_paragraph(path=str(out), text="x")
    assert exc.value.code == ERR_FILE_NOT_FOUND


def test_word_add_paragraph_indexes_monotonic(tmp_workdir: Path) -> None:
    """VAL-WORD-025: three sequential appends -> monotonic indices."""
    out = tmp_workdir / "mono.docx"
    word_create_document(path=str(out), title="seed")
    i1 = word_add_paragraph(path=str(out), text="a")["index"]
    i2 = word_add_paragraph(path=str(out), text="b")["index"]
    i3 = word_add_paragraph(path=str(out), text="c")["index"]
    # Strictly increasing and contiguous
    assert i2 == i1 + 1
    assert i3 == i2 + 1
    doc = Document(out)
    assert doc.paragraphs[i1].text == "a"
    assert doc.paragraphs[i2].text == "b"
    assert doc.paragraphs[i3].text == "c"


# ---------------------------------------------------------------------------
# VAL-WORD-026..030 — word_add_heading
# ---------------------------------------------------------------------------


def test_word_add_heading_default_level(tmp_workdir: Path) -> None:
    """VAL-WORD-026: default level 1 -> Heading 1."""
    out = tmp_workdir / "h1.docx"
    word_create_document(path=str(out), title="start")
    result = word_add_heading(path=str(out), text="Chapter One")
    doc = Document(out)
    assert doc.paragraphs[-1].style.name == "Heading 1"
    assert doc.paragraphs[-1].text == "Chapter One"
    assert isinstance(result["index"], int)


def test_word_add_heading_custom_level(tmp_workdir: Path) -> None:
    """VAL-WORD-027: level=3 -> Heading 3."""
    out = tmp_workdir / "h3.docx"
    word_create_document(path=str(out), title="start")
    result = word_add_heading(path=str(out), text="Sub", level=3)
    doc = Document(out)
    assert doc.paragraphs[-1].style.name == "Heading 3"
    assert isinstance(result["index"], int)


def test_word_add_heading_level_zero(tmp_workdir: Path) -> None:
    """VAL-WORD-028: level=0 -> ERR_INVALID_PARAMS."""
    out = tmp_workdir / "h0.docx"
    word_create_document(path=str(out), title="start")
    pre = len(Document(out).paragraphs)
    with pytest.raises(OfficeMCPError) as exc:
        word_add_heading(path=str(out), text="X", level=0)
    assert exc.value.code == ERR_INVALID_PARAMS
    assert len(Document(out).paragraphs) == pre


def test_word_add_heading_level_too_high(tmp_workdir: Path) -> None:
    """VAL-WORD-029: level=10 -> ERR_INVALID_PARAMS."""
    out = tmp_workdir / "h10.docx"
    word_create_document(path=str(out), title="start")
    with pytest.raises(OfficeMCPError) as exc:
        word_add_heading(path=str(out), text="X", level=10)
    assert exc.value.code == ERR_INVALID_PARAMS


def test_word_add_heading_missing_file(tmp_workdir: Path) -> None:
    """VAL-WORD-030: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.docx"
    with pytest.raises(OfficeMCPError) as exc:
        word_add_heading(path=str(out), text="x")
    assert exc.value.code == ERR_FILE_NOT_FOUND


# ---------------------------------------------------------------------------
# VAL-WORD-031..036 — word_find_replace
# ---------------------------------------------------------------------------


def test_word_find_replace_counts_all_occurrences(tmp_workdir: Path) -> None:
    """VAL-WORD-031: 5 paragraphs each with 'foo' -> replacements=5."""
    out = tmp_workdir / "fr5.docx"
    doc = Document()
    for _ in range(5):
        doc.add_paragraph("foo")
    doc.save(str(out))

    result = word_find_replace(path=str(out), find="foo", replace="bar", case_sensitive=True)
    assert result["replacements"] == 5
    doc = Document(out)
    bar_count = sum(1 for p in doc.paragraphs if "bar" in p.text)
    foo_count = sum(1 for p in doc.paragraphs if "foo" in p.text)
    assert bar_count == 5
    assert foo_count == 0


def test_word_find_replace_case_sensitive(tmp_workdir: Path) -> None:
    """VAL-WORD-032: case_sensitive=True -> only exact-case matches replaced."""
    out = tmp_workdir / "fr_cs.docx"
    doc = Document()
    for t in ("Foo", "FOO", "foo"):
        doc.add_paragraph(t)
    doc.save(str(out))

    result = word_find_replace(path=str(out), find="foo", replace="bar", case_sensitive=True)
    assert result["replacements"] == 1
    doc = Document(out)
    assert doc.paragraphs[0].text == "Foo"  # unchanged
    assert doc.paragraphs[1].text == "FOO"  # unchanged
    assert doc.paragraphs[2].text == "bar"  # replaced


def test_word_find_replace_case_insensitive(tmp_workdir: Path) -> None:
    """VAL-WORD-033: case_sensitive=False -> all casings replaced."""
    out = tmp_workdir / "fr_ci.docx"
    doc = Document()
    for t in ("Foo", "FOO", "foo"):
        doc.add_paragraph(t)
    doc.save(str(out))

    result = word_find_replace(path=str(out), find="foo", replace="bar", case_sensitive=False)
    assert result["replacements"] == 3
    doc = Document(out)
    for p in doc.paragraphs:
        assert p.text == "bar"


def test_word_find_replace_no_match(tmp_workdir: Path) -> None:
    """VAL-WORD-034: no-match -> replacements=0, file unchanged."""
    out = tmp_workdir / "fr_nomatch.docx"
    word_create_document(path=str(out), title="hello world")
    sha_before = _sha256(out)
    result = word_find_replace(path=str(out), find="absent_token_xyz", replace="X")
    assert result["replacements"] == 0
    assert _sha256(out) == sha_before


def test_word_find_replace_missing_file(tmp_workdir: Path) -> None:
    """VAL-WORD-035: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.docx"
    with pytest.raises(OfficeMCPError) as exc:
        word_find_replace(path=str(out), find="x", replace="y")
    assert exc.value.code == ERR_FILE_NOT_FOUND


def test_word_find_replace_empty_find(tmp_workdir: Path) -> None:
    """VAL-WORD-036: empty find -> ERR_INVALID_PARAMS."""
    out = tmp_workdir / "fr_empty.docx"
    word_create_document(path=str(out), title="hello")
    sha_before = _sha256(out)
    with pytest.raises(OfficeMCPError) as exc:
        word_find_replace(path=str(out), find="", replace="X")
    assert exc.value.code == ERR_INVALID_PARAMS
    assert _sha256(out) == sha_before


# ---------------------------------------------------------------------------
# VAL-WORD-037..042 — word_format_run
# ---------------------------------------------------------------------------


def test_word_format_run_bold(tmp_workdir: Path) -> None:
    """VAL-WORD-037: bold=True applied to the targeted run."""
    out = tmp_workdir / "fr_bold.docx"
    doc = Document()
    doc.add_paragraph("hello")
    doc.save(str(out))

    result = word_format_run(path=str(out), paragraph_index=0, run_index=0, bold=True)
    assert result == {"ok": True}
    doc = Document(out)
    run = doc.paragraphs[0].runs[0]
    assert run.bold is True
    assert run.text == "hello"


def test_word_format_run_multi_props(tmp_workdir: Path) -> None:
    """VAL-WORD-038: bold/italic/font_size/font_name/color all applied."""
    out = tmp_workdir / "fr_multi.docx"
    doc = Document()
    doc.add_paragraph("hi")
    doc.save(str(out))

    result = word_format_run(
        path=str(out),
        paragraph_index=0,
        run_index=0,
        bold=True,
        italic=True,
        font_size=14,
        font_name="Arial",
        color="FF0000",
    )
    assert result == {"ok": True}
    doc = Document(out)
    run = doc.paragraphs[0].runs[0]
    assert run.bold is True
    assert run.italic is True
    assert run.font.size.pt == 14
    assert run.font.name == "Arial"
    assert str(run.font.color.rgb) == "FF0000"


def test_word_format_run_noop_when_all_none(tmp_workdir: Path) -> None:
    """VAL-WORD-039: all-None args -> ok=True, run unchanged, file unchanged."""
    out = tmp_workdir / "fr_noop.docx"
    doc = Document()
    doc.add_paragraph("hello")
    doc.save(str(out))
    sha_before = _sha256(out)

    result = word_format_run(path=str(out), paragraph_index=0, run_index=0)
    assert result == {"ok": True}
    doc = Document(out)
    run = doc.paragraphs[0].runs[0]
    assert run.bold is None
    assert run.italic is None
    assert _sha256(out) == sha_before


def test_word_format_run_paragraph_out_of_range(tmp_workdir: Path) -> None:
    """VAL-WORD-040: paragraph_index out of range -> ERR_INVALID_PARAMS, file unchanged."""
    out = tmp_workdir / "fr_oor.docx"
    doc = Document()
    doc.add_paragraph("hello")
    doc.save(str(out))
    sha_before = _sha256(out)
    with pytest.raises(OfficeMCPError) as exc:
        word_format_run(path=str(out), paragraph_index=999, run_index=0, bold=True)
    assert exc.value.code == ERR_INVALID_PARAMS
    assert _sha256(out) == sha_before


def test_word_format_run_run_out_of_range(tmp_workdir: Path) -> None:
    """VAL-WORD-041: run_index out of range -> ERR_INVALID_PARAMS, run unchanged."""
    out = tmp_workdir / "fr_run_oor.docx"
    doc = Document()
    doc.add_paragraph("hello")
    doc.save(str(out))
    sha_before = _sha256(out)
    with pytest.raises(OfficeMCPError) as exc:
        word_format_run(path=str(out), paragraph_index=0, run_index=5, bold=True)
    assert exc.value.code == ERR_INVALID_PARAMS
    assert _sha256(out) == sha_before


def test_word_format_run_missing_file(tmp_workdir: Path) -> None:
    """VAL-WORD-042: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.docx"
    with pytest.raises(OfficeMCPError) as exc:
        word_format_run(path=str(out), paragraph_index=0, run_index=0, bold=True)
    assert exc.value.code == ERR_FILE_NOT_FOUND
