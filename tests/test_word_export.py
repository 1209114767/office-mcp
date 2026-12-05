"""Tests for the word export tools (VAL-WORD-067..074, 079).

These tests cover the two ``word_export_*`` tools (and the
``office_mcp.exporters`` module that backs them):

* ``word_export_pdf``  — VAL-WORD-067, 068, 069, 070, 079
* ``word_export_html`` — VAL-WORD-071, 072, 073, 074

The tests invoke the tool functions directly via the ``.fn`` attribute
on the FastMCP-managed ``Tool`` objects, so they exercise the Python
entry point without spinning up the JSON-RPC server. LibreOffice is
required for the PDF path; the ``libreoffice`` fixture auto-skips
those tests when ``soffice`` is not installed.

Conventions
-----------
- ``tmp_workdir`` provides a fresh scratch directory per test.
- PDF outputs are validated by checking the magic bytes ``%PDF-`` and
  size > 0; HTML outputs by checking the first 1024 bytes contain
  ``<!doctype`` or ``<html`` (case-insensitive) and size > 0.
- Error cases use ``pytest.raises(OfficeMCPError)`` and assert on
  ``code``.
- The ``-env:UserInstallation`` concurrent-safety test (VAL-WORD-079)
  is the only one that runs ``word_export_pdf`` twice in a single
  test and asserts both succeed.
"""

from __future__ import annotations

from pathlib import Path
from unittest.mock import patch

import pytest
from docx import Document

from office_mcp import exporters
from office_mcp.errors import (
    ERR_FILE_NOT_FOUND,
    ERR_LIBREOFFICE_MISSING,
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


def _create_docx(path: Path, title: str = "Title", body: str = "Body paragraph.") -> Path:
    """Create a small ``.docx`` with one heading and one paragraph."""
    doc = Document()
    doc.add_heading(title, level=1)
    doc.add_paragraph(body)
    doc.save(str(path))
    return path


# Convenience aliases used throughout the file
word_create_document = _tool("word_create_document")
word_export_pdf = _tool("word_export_pdf")
word_export_html = _tool("word_export_html")


# ---------------------------------------------------------------------------
# 14. word_export_pdf — VAL-WORD-067, 068, 069, 070, 079
# ---------------------------------------------------------------------------


def test_word_export_pdf_produces_valid_file(tmp_workdir: Path, libreoffice: str) -> None:
    """VAL-WORD-067: PDF magic bytes ``%PDF-`` and size > 0; tool returns abs path."""
    src = tmp_workdir / "src.docx"
    _create_docx(src, title="Quarterly", body="Revenue up 10%.")
    out = tmp_workdir / "out.pdf"

    result = word_export_pdf(path=str(src), output=str(out))

    assert "output_path" in result
    out_path = Path(result["output_path"])
    assert out_path.is_absolute()
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    # Magic bytes
    with open(out_path, "rb") as fh:
        header = fh.read(5)
    assert header == b"%PDF-"


def test_word_export_pdf_missing_source(tmp_workdir: Path, libreoffice: str) -> None:
    """VAL-WORD-068: missing source -> ERR_FILE_NOT_FOUND, no output produced."""
    src = tmp_workdir / "absent.docx"
    out = tmp_workdir / "out.pdf"
    assert not src.exists()
    with pytest.raises(OfficeMCPError) as exc:
        word_export_pdf(path=str(src), output=str(out))
    assert exc.value.code == ERR_FILE_NOT_FOUND
    assert not out.exists()


def test_word_export_pdf_wrong_extension(tmp_workdir: Path, libreoffice: str) -> None:
    """VAL-WORD-069: non-``.docx`` source -> ERR_UNSUPPORTED_FMT, no PDF created."""
    src = tmp_workdir / "notes.txt"
    src.write_text("hello", encoding="utf-8")
    out = tmp_workdir / "notes.pdf"
    with pytest.raises(OfficeMCPError) as exc:
        word_export_pdf(path=str(src), output=str(out))
    assert exc.value.code == ERR_UNSUPPORTED_FMT
    assert not out.exists()


def test_word_export_pdf_libreoffice_missing(tmp_workdir: Path) -> None:
    """VAL-WORD-070: ``soffice`` not on PATH -> ERR_LIBREOFFICE_MISSING."""
    src = tmp_workdir / "src.docx"
    _create_docx(src)
    out = tmp_workdir / "out.pdf"

    # Monkey-patch the exporter-side find_libreoffice to return None
    with patch.object(exporters, "find_libreoffice", return_value=None):
        with pytest.raises(OfficeMCPError) as exc:
            word_export_pdf(path=str(src), output=str(out))
    assert exc.value.code == ERR_LIBREOFFICE_MISSING
    # The error message must mention LibreOffice so the user can act
    assert "LibreOffice" in str(exc.value.message)
    assert not out.exists()


def test_word_export_pdf_concurrent_safe(tmp_workdir: Path, libreoffice: str) -> None:
    """VAL-WORD-079: two consecutive PDF calls both succeed (unique UserInstallation)."""
    src = tmp_workdir / "src.docx"
    _create_docx(src)

    out_a = tmp_workdir / "first.pdf"
    out_b = tmp_workdir / "second.pdf"

    result_a = word_export_pdf(path=str(src), output=str(out_a))
    result_b = word_export_pdf(path=str(src), output=str(out_b))

    # Both calls produced a real PDF
    for p in (Path(result_a["output_path"]), Path(result_b["output_path"])):
        assert p.exists()
        assert p.stat().st_size > 0
        with open(p, "rb") as fh:
            assert fh.read(5) == b"%PDF-"


# ---------------------------------------------------------------------------
# 15. word_export_html — VAL-WORD-071, 072, 073, 074
# ---------------------------------------------------------------------------


def test_word_export_html_produces_valid_file(tmp_workdir: Path) -> None:
    """VAL-WORD-071: HTML file contains ``<!doctype`` or ``<html`` and size > 0."""
    src = tmp_workdir / "src.docx"
    _create_docx(src, title="Greetings", body="Hello, world.")
    out = tmp_workdir / "out.html"

    result = word_export_html(path=str(src), output=str(out))

    assert "output_path" in result
    out_path = Path(result["output_path"])
    assert out_path.is_absolute()
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    # First 1024 bytes (case-insensitive) must contain one of the
    # recognised HTML markers.
    head = out_path.read_bytes()[:1024].lower()
    assert b"<!doctype" in head or b"<html" in head


def test_word_export_html_no_libreoffice_needed(tmp_workdir: Path) -> None:
    """VAL-WORD-072: ``soffice`` is irrelevant for .docx -> mammoth path always works."""
    src = tmp_workdir / "src.docx"
    _create_docx(src, title="Standalone", body="Pure mammoth.")
    out = tmp_workdir / "out.html"

    # Force find_libreoffice to return None; the .docx -> HTML path
    # should not call LibreOffice at all.
    with patch.object(exporters, "find_libreoffice", return_value=None):
        result = word_export_html(path=str(src), output=str(out))

    out_path = Path(result["output_path"])
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    head = out_path.read_bytes()[:1024].lower()
    assert b"<!doctype" in head or b"<html" in head


def test_word_export_html_missing_source(tmp_workdir: Path) -> None:
    """VAL-WORD-073: missing source -> ERR_FILE_NOT_FOUND, no output produced."""
    src = tmp_workdir / "absent.docx"
    out = tmp_workdir / "out.html"
    with pytest.raises(OfficeMCPError) as exc:
        word_export_html(path=str(src), output=str(out))
    assert exc.value.code == ERR_FILE_NOT_FOUND
    assert not out.exists()


def test_word_export_html_wrong_extension(tmp_workdir: Path) -> None:
    """VAL-WORD-074: non-``.docx`` source -> ERR_UNSUPPORTED_FMT (mammoth is docx-only)."""
    src = tmp_workdir / "notes.txt"
    src.write_text("hello", encoding="utf-8")
    out = tmp_workdir / "notes.html"
    with pytest.raises(OfficeMCPError) as exc:
        word_export_html(path=str(src), output=str(out))
    assert exc.value.code == ERR_UNSUPPORTED_FMT
    assert not out.exists()
