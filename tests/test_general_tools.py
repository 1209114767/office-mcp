"""Tests for the 4 general (cross-format) tools (VAL-GEN-001..025).

These tests cover the four unprefixed tools described in
``architecture.md`` §3.1 and validated by ``validation-contract.md``
(Area: General, ``VAL-GEN-001``..``VAL-GEN-025``):

* ``list_documents``     — ``VAL-GEN-001``..006
* ``get_document_info``  — ``VAL-GEN-007``..010
* ``search_text``        — ``VAL-GEN-011``..017
* ``convert_document``   — ``VAL-GEN-018``..025

Conventions
-----------
* The ``tmp_workdir`` fixture (from ``conftest.py``) provides a fresh
  scratch directory per test. All file paths resolve under it.
* Tests invoke the tool functions directly via the ``.fn`` attribute
  on the FastMCP-managed ``Tool`` objects (same pattern as the
  ``test_<format>_*.py`` files).
* LibreOffice-dependent tests use the ``libreoffice`` fixture, which
  auto-skips when ``soffice`` is not installed.
* Error cases use ``pytest.raises(OfficeMCPError)`` and assert on the
  numeric ``code``.
* For ``search_text`` and ``convert_document`` cross-tool tests, the
  helper ``_create_*`` functions build a real file using the
  appropriate library so the assertions check real file state, not
  just the returned dict.

Search location formats
-----------------------
* ``.docx`` → ``"paragraph:N"``        (0-based body paragraph index)
* ``.xlsx`` → ``"cell:<coord>"``       (e.g. ``"cell:B3"``)
* ``.pptx`` → ``"slide:N:shape:M"``    (0-based slide + 0-based shape)

Convert target formats
----------------------
* ``"pdf"``  — all three Office sources → ``.pdf`` via LibreOffice
* ``"html"`` — all three Office sources → ``.html`` (mammoth for
  ``.docx``, LibreOffice for ``.xlsx``/``.pptx``)
* ``"csv"``  — ``.xlsx`` only (``ERR_UNSUPPORTED_FMT`` otherwise)
"""

from __future__ import annotations

import csv as _csv
from datetime import datetime
from pathlib import Path
from unittest.mock import patch

import openpyxl
import pytest
from docx import Document
from pptx import Presentation

from office_mcp import exporters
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


# Convenience aliases used throughout the file
list_documents = _tool("list_documents")
get_document_info = _tool("get_document_info")
search_text = _tool("search_text")
convert_document = _tool("convert_document")


def _create_docx(
    path: Path,
    paragraphs: list[str] | None = None,
    title: str | None = None,
) -> Path:
    """Write a small ``.docx`` with the given paragraphs and optional title."""
    if paragraphs is None:
        paragraphs = ["First paragraph", "Second paragraph", "Third paragraph"]
    doc = Document()
    if title is not None:
        doc.add_heading(title, level=1)
    for text in paragraphs:
        doc.add_paragraph(text)
    doc.save(str(path))
    return path


def _create_xlsx(
    path: Path,
    grid: list[list[object]] | None = None,
    sheet_name: str = "Sheet1",
) -> Path:
    """Write a small ``.xlsx`` with the given 2-D grid in one sheet."""
    if grid is None:
        grid = [
            ["h1", "h2", "h3"],
            ["a1", "a2", "a3"],
            ["b1", "b2", "b3"],
        ]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    for row_idx, row in enumerate(grid, start=1):
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)
    wb.save(str(path))
    return path


def _create_pptx(
    path: Path,
    slides: list[str] | None = None,
) -> Path:
    """Write a small ``.pptx`` with one text-box per slide title."""
    if slides is None:
        slides = ["Slide One", "Slide Two", "Slide Three"]
    prs = Presentation()
    for title in slides:
        layout = prs.slide_layouts[1]  # Title and Content
        slide = prs.slides.add_slide(layout)
        slide.shapes.title.text = title
    prs.save(str(path))
    return path


# ---------------------------------------------------------------------------
# 1. list_documents — VAL-GEN-001..006
# ---------------------------------------------------------------------------


def test_list_documents_mixed(tmp_workdir: Path) -> None:
    """VAL-GEN-001: one .docx + one .xlsx + one .pptx → three entries, types correct."""
    _create_docx(tmp_workdir / "a.docx", title="A")
    _create_xlsx(tmp_workdir / "b.xlsx")
    _create_pptx(tmp_workdir / "c.pptx", slides=["C"])

    result = list_documents(folder=str(tmp_workdir))

    assert isinstance(result, list)
    assert len(result) == 3
    by_name = {entry["name"]: entry for entry in result}
    assert by_name["a.docx"]["type"] == "word"
    assert by_name["b.xlsx"]["type"] == "excel"
    assert by_name["c.pptx"]["type"] == "pptx"
    # Each entry has a positive size and a non-empty name
    for entry in result:
        assert entry["size_bytes"] > 0
        assert entry["name"]


def test_list_documents_empty(tmp_workdir: Path) -> None:
    """VAL-GEN-002: empty folder → [] (no error)."""
    result = list_documents(folder=str(tmp_workdir))
    assert result == []


def test_list_documents_filters_non_office(tmp_workdir: Path) -> None:
    """VAL-GEN-003: non-Office files are excluded; only Office types remain."""
    _create_docx(tmp_workdir / "doc.docx", title="D")
    (tmp_workdir / "notes.txt").write_text("hello", encoding="utf-8")
    (tmp_workdir / "image.png").write_bytes(b"\x89PNG\r\n\x1a\n")
    (tmp_workdir / "report.pdf").write_bytes(b"%PDF-1.4\n")

    result = list_documents(folder=str(tmp_workdir))

    names = {entry["name"] for entry in result}
    assert names == {"doc.docx"}
    assert all(entry["type"] in {"word", "excel", "pptx"} for entry in result)


def test_list_documents_absolute_paths(tmp_workdir: Path) -> None:
    """VAL-GEN-004: all returned `path` values are absolute."""
    _create_docx(tmp_workdir / "a.docx", title="A")
    _create_xlsx(tmp_workdir / "b.xlsx")
    _create_pptx(tmp_workdir / "c.pptx", slides=["C"])

    result = list_documents(folder=str(tmp_workdir))

    for entry in result:
        assert Path(entry["path"]).is_absolute()
        # Resolved path must equal what we created
        assert Path(entry["path"]).resolve() == Path(entry["path"])


def test_list_documents_non_recursive(tmp_workdir: Path) -> None:
    """VAL-GEN-005: nested subdirectories are not descended."""
    _create_docx(tmp_workdir / "top.docx", title="Top")
    sub = tmp_workdir / "sub"
    sub.mkdir()
    _create_docx(sub / "inner.docx", title="Inner")

    result = list_documents(folder=str(tmp_workdir))

    names = {entry["name"] for entry in result}
    assert names == {"top.docx"}, f"non-recursive scan should not include nested: {names}"


def test_list_documents_modified_field(tmp_workdir: Path) -> None:
    """VAL-GEN-006: every entry has a parseable ISO-8601 `modified` field."""
    _create_docx(tmp_workdir / "a.docx", title="A")
    _create_xlsx(tmp_workdir / "b.xlsx")
    _create_pptx(tmp_workdir / "c.pptx", slides=["C"])

    result = list_documents(folder=str(tmp_workdir))

    for entry in result:
        assert "modified" in entry
        # Must parse as ISO-8601
        datetime.fromisoformat(entry["modified"])


# ---------------------------------------------------------------------------
# 2. get_document_info — VAL-GEN-007..010
# ---------------------------------------------------------------------------


def test_get_document_info_docx(tmp_workdir: Path) -> None:
    """VAL-GEN-007: .docx → type='word', size_bytes>0, plus word_get_info fields."""
    _create_docx(
        tmp_workdir / "d.docx",
        title="TitleX",
        paragraphs=["Body 1", "Body 2"],
    )

    result = get_document_info(path=str(tmp_workdir / "d.docx"))

    assert result["type"] == "word"
    assert result["size_bytes"] > 0
    # word_get_info fields
    assert "paragraphs" in result
    assert "sections" in result
    assert "tables" in result
    assert "images" in result
    assert isinstance(result["paragraphs"], int)
    assert isinstance(result["tables"], int)
    # Cross-check via python-docx
    doc = Document(tmp_workdir / "d.docx")
    assert result["paragraphs"] == len(doc.paragraphs)


def test_get_document_info_xlsx(tmp_workdir: Path) -> None:
    """VAL-GEN-008: .xlsx → type='excel', size_bytes>0, plus sheet/dim fields."""
    _create_xlsx(
        tmp_workdir / "wb.xlsx",
        grid=[["A", "B"], ["1", "2"], ["3", "4"]],
    )

    result = get_document_info(path=str(tmp_workdir / "wb.xlsx"))

    assert result["type"] == "excel"
    assert result["size_bytes"] > 0
    # excel_get_info fields
    assert "sheet_count" in result
    assert result["sheet_count"] == 1
    assert "sheet_names" in result
    assert "Sheet1" in result["sheet_names"]
    assert "dimensions" in result
    # Cross-check via openpyxl
    wb = openpyxl.load_workbook(str(tmp_workdir / "wb.xlsx"))
    assert result["sheet_count"] == len(wb.sheetnames)


def test_get_document_info_pptx(tmp_workdir: Path) -> None:
    """VAL-GEN-009: .pptx → type='pptx', size_bytes>0, plus slide/dim fields."""
    _create_pptx(tmp_workdir / "d.pptx", slides=["S1", "S2", "S3"])

    result = get_document_info(path=str(tmp_workdir / "d.pptx"))

    assert result["type"] == "pptx"
    assert result["size_bytes"] > 0
    # pptx_get_info fields
    assert result["slide_count"] == 3
    assert "layouts" in result
    assert isinstance(result["layouts"], list)
    assert len(result["layouts"]) > 0
    assert "dimensions_inches" in result
    dim = result["dimensions_inches"]
    assert "width_inches" in dim
    assert "height_inches" in dim
    # Cross-check via python-pptx
    prs = Presentation(tmp_workdir / "d.pptx")
    assert result["slide_count"] == len(prs.slides)


def test_get_document_info_missing(tmp_workdir: Path) -> None:
    """VAL-GEN-010: missing path → ERR_FILE_NOT_FOUND."""
    missing = tmp_workdir / "absent.docx"
    assert not missing.exists()
    with pytest.raises(OfficeMCPError) as exc:
        get_document_info(path=str(missing))
    assert exc.value.code == ERR_FILE_NOT_FOUND


# ---------------------------------------------------------------------------
# 3. search_text — VAL-GEN-011..017
# ---------------------------------------------------------------------------


def test_search_text_docx_paragraph(tmp_workdir: Path) -> None:
    """VAL-GEN-011: .docx match → location='paragraph:N' with context."""
    src = tmp_workdir / "doc.docx"
    _create_docx(
        src,
        paragraphs=["alpha", "beta", "TODO item", "delta", "epsilon"],
    )

    result = search_text(path=str(src), query="TODO")

    assert len(result) >= 1
    locations = [entry["location"] for entry in result]
    assert "paragraph:2" in locations
    # Context contains the token plus surrounding text
    match = next(e for e in result if e["location"] == "paragraph:2")
    assert "TODO" in match["context"]


def test_search_text_xlsx_cell(tmp_workdir: Path) -> None:
    """VAL-GEN-012: .xlsx match → location='cell:<coord>'."""
    src = tmp_workdir / "wb.xlsx"
    _create_xlsx(
        src,
        grid=[
            ["h1", "h2"],
            ["x", "Q4-target"],
            ["y", "z"],
        ],
    )

    result = search_text(path=str(src), query="Q4-target")

    assert len(result) >= 1
    locations = [entry["location"] for entry in result]
    assert "cell:B2" in locations
    match = next(e for e in result if e["location"] == "cell:B2")
    assert "Q4-target" in match["context"]


def test_search_text_pptx_shape(tmp_workdir: Path) -> None:
    """VAL-GEN-013: .pptx match → location='slide:N:shape:M'."""
    src = tmp_workdir / "deck.pptx"
    prs = Presentation()
    layout = prs.slide_layouts[1]
    # Slide 0
    s0 = prs.slides.add_slide(layout)
    s0.shapes.title.text = "Intro"
    # Slide 1 with a text box containing the marker
    s1 = prs.slides.add_slide(layout)
    s1.shapes.title.text = "Agenda"
    box = s1.shapes.add_textbox(
        left=914400, top=914400, width=914400 * 3, height=914400
    )
    box.text_frame.text = "Quarterly review"
    prs.save(str(src))

    result = search_text(path=str(src), query="Quarterly")

    assert len(result) >= 1
    # Must match slide:1:shape:<M> where M is the text box index
    matches = [e for e in result if "Quarterly" in e["context"]]
    assert matches, f"no match for Quarterly in: {result}"
    loc = matches[0]["location"]
    assert loc.startswith("slide:1:shape:"), f"expected slide:1:shape:M, got {loc}"


def test_search_text_case_insensitive(tmp_workdir: Path) -> None:
    """VAL-GEN-014: case_sensitive=False matches both casings in one doc."""
    src = tmp_workdir / "doc.docx"
    _create_docx(
        src,
        paragraphs=["TODO alpha", "todo beta", "other"],
    )

    result = search_text(path=str(src), query="todo", case_sensitive=False)

    locations = [entry["location"] for entry in result]
    assert "paragraph:0" in locations
    assert "paragraph:1" in locations
    assert len(result) >= 2


def test_search_text_case_sensitive(tmp_workdir: Path) -> None:
    """VAL-GEN-015: case_sensitive=True (default) only matches exact case."""
    src = tmp_workdir / "doc.docx"
    _create_docx(
        src,
        paragraphs=["TODO upper", "todo lower"],
    )

    result = search_text(path=str(src), query="TODO", case_sensitive=True)

    locations = [entry["location"] for entry in result]
    # Only the uppercase "TODO" line matches
    assert "paragraph:0" in locations
    assert "paragraph:1" not in locations


def test_search_text_no_matches(tmp_workdir: Path) -> None:
    """VAL-GEN-016: no match → [] (no error)."""
    src = tmp_workdir / "doc.docx"
    _create_docx(src, paragraphs=["alpha", "beta", "gamma"])

    result = search_text(path=str(src), query="ZZZ-NEVER-PRESENT")

    assert result == []


def test_search_text_multiple_matches(tmp_workdir: Path) -> None:
    """VAL-GEN-017: same token in N different paragraphs → N entries, distinct locations."""
    src = tmp_workdir / "doc.docx"
    _create_docx(
        src,
        paragraphs=["TODO one", "TODO two", "TODO three", "other"],
    )

    result = search_text(path=str(src), query="TODO")

    locations = [entry["location"] for entry in result]
    assert len(result) == 3
    assert len(set(locations)) == 3  # all distinct
    assert "paragraph:0" in locations
    assert "paragraph:1" in locations
    assert "paragraph:2" in locations


# ---------------------------------------------------------------------------
# 4. convert_document — VAL-GEN-018..025
# ---------------------------------------------------------------------------


def test_convert_document_docx_to_pdf(tmp_workdir: Path, libreoffice: str) -> None:
    """VAL-GEN-018: .docx → .pdf (PDF magic bytes, size>0)."""
    src = tmp_workdir / "src.docx"
    _create_docx(src, title="Convert", paragraphs=["Hello world"])
    out = tmp_workdir / "out.pdf"

    result = convert_document(path=str(src), target_format="pdf", output=str(out))

    out_path = Path(result["output_path"])
    assert out_path.is_absolute()
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    with open(out_path, "rb") as fh:
        assert fh.read(5) == b"%PDF-"
    assert result["format"] == "pdf"


def test_convert_document_xlsx_to_pdf(tmp_workdir: Path, libreoffice: str) -> None:
    """VAL-GEN-019: .xlsx → .pdf (PDF magic bytes, size>0)."""
    src = tmp_workdir / "wb.xlsx"
    _create_xlsx(src, grid=[["A", "B"], ["1", "2"]])
    out = tmp_workdir / "out.pdf"

    result = convert_document(path=str(src), target_format="pdf", output=str(out))

    out_path = Path(result["output_path"])
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    with open(out_path, "rb") as fh:
        assert fh.read(5) == b"%PDF-"
    assert result["format"] == "pdf"


def test_convert_document_pptx_to_pdf(tmp_workdir: Path, libreoffice: str) -> None:
    """VAL-GEN-020: .pptx → .pdf (PDF magic bytes, size>0)."""
    src = tmp_workdir / "deck.pptx"
    _create_pptx(src, slides=["A", "B"])
    out = tmp_workdir / "out.pdf"

    result = convert_document(path=str(src), target_format="pdf", output=str(out))

    out_path = Path(result["output_path"])
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    with open(out_path, "rb") as fh:
        assert fh.read(5) == b"%PDF-"
    assert result["format"] == "pdf"


def test_convert_document_to_html(tmp_workdir: Path) -> None:
    """VAL-GEN-021: target='html' → parseable HTML file with <html/<head/<body."""
    src = tmp_workdir / "src.docx"
    _create_docx(src, title="Hi", paragraphs=["Body text"])
    out = tmp_workdir / "out.html"

    result = convert_document(path=str(src), target_format="html", output=str(out))

    out_path = Path(result["output_path"])
    assert out_path.is_absolute()
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    body = out_path.read_text(encoding="utf-8").lower()
    assert "<html" in body
    assert "<head" in body
    assert "<body" in body


def test_convert_document_xlsx_to_csv(tmp_workdir: Path) -> None:
    """VAL-GEN-022: .xlsx → .csv (parseable by csv.reader, UTF-8)."""
    src = tmp_workdir / "wb.xlsx"
    _create_xlsx(
        src,
        grid=[
            ["h1", "h2", "h3"],
            ["a", "b", "c"],
            ["d", "e", "f"],
        ],
    )
    out = tmp_workdir / "out.csv"

    result = convert_document(path=str(src), target_format="csv", output=str(out))

    out_path = Path(result["output_path"])
    assert out_path.is_absolute()
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    with open(out_path, "r", encoding="utf-8", newline="") as fh:
        rows = list(_csv.reader(fh))
    # Non-empty data: at least the header row
    assert len(rows) >= 1
    assert rows[0] == ["h1", "h2", "h3"]
    # Total rows match the source grid (including header)
    wb = openpyxl.load_workbook(str(src))
    ws = wb.active
    assert len(rows) == ws.max_row


def test_convert_document_csv_unsupported_for_docx(tmp_workdir: Path) -> None:
    """VAL-GEN-023: .docx + target='csv' → ERR_UNSUPPORTED_FMT (CSV is xlsx-only)."""
    src = tmp_workdir / "src.docx"
    _create_docx(src, title="T", paragraphs=["Body"])
    out = tmp_workdir / "out.csv"

    with pytest.raises(OfficeMCPError) as exc:
        convert_document(path=str(src), target_format="csv", output=str(out))
    assert exc.value.code == ERR_UNSUPPORTED_FMT
    # No output produced
    assert not out.exists()


def test_convert_document_csv_unsupported_for_pptx(tmp_workdir: Path) -> None:
    """VAL-GEN-023 (additional): .pptx + target='csv' also rejected."""
    src = tmp_workdir / "deck.pptx"
    _create_pptx(src, slides=["S"])
    out = tmp_workdir / "out.csv"

    with pytest.raises(OfficeMCPError) as exc:
        convert_document(path=str(src), target_format="csv", output=str(out))
    assert exc.value.code == ERR_UNSUPPORTED_FMT
    assert not out.exists()


def test_convert_document_default_output_path(tmp_workdir: Path, libreoffice: str) -> None:
    """VAL-GEN-024: no `output` arg → sibling of input with new extension."""
    src = tmp_workdir / "doc.docx"
    _create_docx(src, title="T", paragraphs=["Body"])

    result = convert_document(path=str(src), target_format="pdf")

    out_path = Path(result["output_path"])
    expected = src.parent / (src.stem + ".pdf")
    assert out_path == expected
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    assert result["format"] == "pdf"


def test_convert_document_custom_output(tmp_workdir: Path, libreoffice: str) -> None:
    """VAL-GEN-025: explicit `output` arg → produced at exactly that path."""
    src = tmp_workdir / "doc.docx"
    _create_docx(src, title="T", paragraphs=["Body"])
    out = tmp_workdir / "subdir" / "custom.pdf"
    # Parent does not exist yet — the tool should create it
    assert not out.parent.exists()

    result = convert_document(
        path=str(src), target_format="pdf", output=str(out)
    )

    out_path = Path(result["output_path"])
    assert out_path == out
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    assert result["format"] == "pdf"


# ---------------------------------------------------------------------------
# Cross-tool / Consequential Behaviors
# ---------------------------------------------------------------------------


def test_convert_document_libreoffice_missing(tmp_workdir: Path) -> None:
    """When ``soffice`` is not on PATH, ``convert_document`` to PDF surfaces the error."""
    src = tmp_workdir / "doc.docx"
    _create_docx(src, title="T", paragraphs=["Body"])
    out = tmp_workdir / "out.pdf"

    with patch.object(exporters, "find_libreoffice", return_value=None):
        with pytest.raises(OfficeMCPError) as exc:
            convert_document(path=str(src), target_format="pdf", output=str(out))
    # The error code is either ERR_LIBREOFFICE_MISSING (-32006) or
    # ERR_EXPORT_FAILED (-32005) depending on the dispatcher's
    # behaviour. We accept both — the contract only requires that
    # some OfficeMCPError is raised and no PDF is produced.
    assert exc.value.code in {-32005, -32006}
    assert not out.exists()


def test_convert_document_docx_to_html_no_libreoffice(tmp_workdir: Path) -> None:
    """docx → html uses mammoth, so it works even without LibreOffice."""
    src = tmp_workdir / "doc.docx"
    _create_docx(src, title="T", paragraphs=["Body"])
    out = tmp_workdir / "out.html"

    with patch.object(exporters, "find_libreoffice", return_value=None):
        result = convert_document(
            path=str(src), target_format="html", output=str(out)
        )

    out_path = Path(result["output_path"])
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    body = out_path.read_text(encoding="utf-8").lower()
    assert "<html" in body
