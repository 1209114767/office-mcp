"""Tests for the 5 advanced ``word_*`` tools (VAL-WORD-043..VAL-WORD-066,
plus the cross-tool ``VAL-WORD-078``).

Each test exercises one assertion ID from ``validation-contract.md``
(Area: Word §9-13). The tests invoke the tool functions directly via
the ``.fn`` attribute on the FastMCP-managed ``Tool`` objects, so they
exercise the Python entry point without spinning up the JSON-RPC
server.

Tools under test:
* ``word_add_table``   — VAL-WORD-043..048
* ``word_add_image``   — VAL-WORD-049..054, VAL-WORD-078
* ``word_add_header``  — VAL-WORD-055..058
* ``word_add_footer``  — VAL-WORD-059..062
* ``word_set_section`` — VAL-WORD-063..066

Conventions:
- The ``tmp_workdir`` fixture (from ``conftest.py``) provides a fresh
  scratch directory per test. All file paths resolve under it.
- Tests open the saved ``.docx`` with ``python-docx`` and inspect the
  in-memory model to verify behavior.
- For image-related tests, real PNGs are created with Pillow in
  ``tmp_workdir`` so we can reason about intrinsic dimensions.
- Error cases use ``pytest.raises(OfficeMCPError)`` and assert on the
  numeric ``code`` and the message contents.
"""

from __future__ import annotations

import hashlib
import io
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.shared import Inches
from PIL import Image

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
    """Return the raw function behind a registered FastMCP tool."""
    return mcp._tool_manager._tools[name].fn


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _create_png(path: Path, width_px: int, height_px: int, color: str = "red") -> Path:
    """Write a solid-color PNG of the given pixel dimensions to ``path``."""
    img = Image.new("RGB", (width_px, height_px), color=color)
    img.save(str(path), format="PNG")
    return path


# Convenience aliases used throughout the file
word_create_document = _tool("word_create_document")
word_add_table = _tool("word_add_table")
word_add_image = _tool("word_add_image")
word_add_header = _tool("word_add_header")
word_add_footer = _tool("word_add_footer")
word_set_section = _tool("word_set_section")


# ---------------------------------------------------------------------------
# 9. word_add_table — VAL-WORD-043..048
# ---------------------------------------------------------------------------


def test_word_add_table_empty(tmp_workdir: Path) -> None:
    """VAL-WORD-043: empty table of requested size; returns the table index."""
    out = tmp_workdir / "table.docx"
    word_create_document(path=str(out), title="prelude")
    pre_table_count = len(Document(out).tables)
    result = word_add_table(path=str(out), rows=3, cols=4)
    doc = Document(out)
    assert isinstance(result["index"], int)
    assert result["index"] == len(doc.tables) - 1
    assert len(doc.tables) == pre_table_count + 1
    table = doc.tables[-1]
    assert len(table.rows) == 3
    assert len(table.columns) == 4
    for row in table.rows:
        for cell in row.cells:
            assert cell.text == ""


def test_word_add_table_with_data(tmp_workdir: Path) -> None:
    """VAL-WORD-044: 2D ``data`` list populates cells in row-major order."""
    out = tmp_workdir / "table_data.docx"
    word_create_document(path=str(out), title="prelude")
    result = word_add_table(
        path=str(out),
        rows=2,
        cols=2,
        data=[["A", "B"], ["C", "D"]],
    )
    assert isinstance(result["index"], int)
    doc = Document(out)
    table = doc.tables[-1]
    assert table.cell(0, 0).text == "A"
    assert table.cell(0, 1).text == "B"
    assert table.cell(1, 0).text == "C"
    assert table.cell(1, 1).text == "D"


def test_word_add_table_empty_data(tmp_workdir: Path) -> None:
    """VAL-WORD-045: empty ``data`` list is accepted; table is created empty."""
    out = tmp_workdir / "table_empty.docx"
    word_create_document(path=str(out), title="prelude")
    result = word_add_table(path=str(out), rows=2, cols=2, data=[])
    assert isinstance(result["index"], int)
    doc = Document(out)
    table = doc.tables[-1]
    assert len(table.rows) == 2
    assert len(table.columns) == 2
    for row in table.rows:
        for cell in row.cells:
            assert cell.text == ""


def test_word_add_table_zero_rows_or_cols(tmp_workdir: Path) -> None:
    """VAL-WORD-046: rows=0 or cols=0 -> ERR_INVALID_PARAMS, no table created."""
    out = tmp_workdir / "table_zero.docx"
    word_create_document(path=str(out), title="prelude")
    pre = len(Document(out).tables)
    with pytest.raises(OfficeMCPError) as exc:
        word_add_table(path=str(out), rows=0, cols=2)
    assert exc.value.code == ERR_INVALID_PARAMS
    assert len(Document(out).tables) == pre


def test_word_add_table_missing_file(tmp_workdir: Path) -> None:
    """VAL-WORD-047: missing document -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.docx"
    with pytest.raises(OfficeMCPError) as exc:
        word_add_table(path=str(out), rows=2, cols=2)
    assert exc.value.code == ERR_FILE_NOT_FOUND


def test_word_add_table_with_style(tmp_workdir: Path) -> None:
    """VAL-WORD-048: built-in table style is applied to the new table."""
    out = tmp_workdir / "table_styled.docx"
    word_create_document(path=str(out), title="prelude")
    word_add_table(path=str(out), rows=2, cols=2, style="Light Grid Accent 1")
    doc = Document(out)
    table = doc.tables[-1]
    # Style name is normalised by python-docx; the contract says
    # case-insensitive match. Either the exact name or "Table Grid"
    # (the implicit fallback) is acceptable, but for this test the
    # requested style is what python-docx actually applies.
    assert table.style.name == "Light Grid Accent 1"


# ---------------------------------------------------------------------------
# 10. word_add_image — VAL-WORD-049..054
# ---------------------------------------------------------------------------


def test_word_add_image_no_resize(tmp_workdir: Path) -> None:
    """VAL-WORD-049: PNG is embedded at native size; index is returned."""
    out = tmp_workdir / "with_image.docx"
    word_create_document(path=str(out), title="prelude")
    image_path = _create_png(tmp_workdir / "logo.png", 200, 200)

    pre_count = len(Document(out).inline_shapes)
    result = word_add_image(path=str(out), image_path=str(image_path))
    assert isinstance(result["index"], int)

    doc = Document(out)
    assert len(doc.inline_shapes) == pre_count + 1

    # The image must be present in the saved ZIP
    with zipfile.ZipFile(out) as zf:
        media_files = [n for n in zf.namelist() if n.startswith("word/media/")]
    assert any(n.lower().endswith(".png") for n in media_files)


def test_word_add_image_preserves_aspect_ratio(tmp_workdir: Path) -> None:
    """VAL-WORD-050: with width_inches, height is computed from intrinsic ratio."""
    out = tmp_workdir / "aspect.docx"
    word_create_document(path=str(out), title="prelude")
    # 1000x500 px image; aspect ratio 2:1
    image_path = _create_png(tmp_workdir / "wide.png", 1000, 500)
    word_add_image(path=str(out), image_path=str(image_path), width_inches=4.0)

    doc = Document(out)
    shape = doc.inline_shapes[-1]
    assert shape.width == Inches(4.0)
    # 4.0 in * (500 / 1000) = 2.0 in (within small tolerance)
    assert abs(shape.height - Inches(2.0)) < Inches(0.05)
    # Height must not equal width (i.e. the library did not square it)
    assert shape.height != shape.width


def test_word_add_image_missing_doc(tmp_workdir: Path) -> None:
    """VAL-WORD-051: missing document -> ERR_FILE_NOT_FOUND, image untouched."""
    out = tmp_workdir / "absent.docx"
    image_path = _create_png(tmp_workdir / "logo.png", 100, 100)
    mtime_before = image_path.stat().st_mtime
    with pytest.raises(OfficeMCPError) as exc:
        word_add_image(path=str(out), image_path=str(image_path))
    assert exc.value.code == ERR_FILE_NOT_FOUND
    assert image_path.stat().st_mtime == mtime_before


def test_word_add_image_missing_image(tmp_workdir: Path) -> None:
    """VAL-WORD-052: missing image path -> ERR_FILE_NOT_FOUND or -32004."""
    out = tmp_workdir / "with_image.docx"
    word_create_document(path=str(out), title="prelude")
    sha_before = _sha256(out)
    missing_image = tmp_workdir / "nope.png"
    assert not missing_image.exists()
    with pytest.raises(OfficeMCPError) as exc:
        word_add_image(path=str(out), image_path=str(missing_image))
    assert exc.value.code in {ERR_FILE_NOT_FOUND, ERR_INVALID_PARAMS}
    # Document is not modified
    assert _sha256(out) == sha_before


def test_word_add_image_unsupported_format(tmp_workdir: Path) -> None:
    """VAL-WORD-053: unsupported image format -> ERR_INVALID_PARAMS."""
    out = tmp_workdir / "with_image.docx"
    word_create_document(path=str(out), title="prelude")
    pre = len(Document(out).inline_shapes)
    # TGA is a real image format that python-docx does not accept
    # (it relies on PIL's PNG/JPEG/GIF/BMP/TIFF decoders, not TGA).
    tga_path = tmp_workdir / "picture.tga"
    Image.new("RGB", (50, 50), color="blue").save(str(tga_path), format="TGA")
    with pytest.raises(OfficeMCPError) as exc:
        word_add_image(path=str(out), image_path=str(tga_path))
    assert exc.value.code == ERR_INVALID_PARAMS
    assert len(Document(out).inline_shapes) == pre


def test_word_add_image_invalid_width(tmp_workdir: Path) -> None:
    """VAL-WORD-054: non-positive width_inches -> ERR_INVALID_PARAMS."""
    out = tmp_workdir / "with_image.docx"
    word_create_document(path=str(out), title="prelude")
    image_path = _create_png(tmp_workdir / "logo.png", 100, 100)
    pre = len(Document(out).inline_shapes)
    with pytest.raises(OfficeMCPError) as exc:
        word_add_image(path=str(out), image_path=str(image_path), width_inches=0)
    assert exc.value.code == ERR_INVALID_PARAMS
    assert len(Document(out).inline_shapes) == pre

    with pytest.raises(OfficeMCPError) as exc:
        word_add_image(path=str(out), image_path=str(image_path), width_inches=-1.0)
    assert exc.value.code == ERR_INVALID_PARAMS
    assert len(Document(out).inline_shapes) == pre


# ---------------------------------------------------------------------------
# VAL-WORD-078 — aspect ratio preserved for varied aspect ratios
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    "width_px,height_px,expected_ratio",
    [
        (300, 300, 1.0),   # 1:1 square
        (600, 300, 2.0),   # 2:1 wide
        (200, 600, 1 / 3), # 1:3 tall
    ],
    ids=["1x1", "2x1", "1x3"],
)
def test_word_add_image_aspect_ratio_preserved(
    tmp_workdir: Path, width_px: int, height_px: int, expected_ratio: float
) -> None:
    """VAL-WORD-078: width_inches=3 keeps the intrinsic aspect ratio for varied images."""
    out = tmp_workdir / f"ar_{width_px}x{height_px}.docx"
    word_create_document(path=str(out), title="prelude")
    image_path = _create_png(
        tmp_workdir / f"img_{width_px}x{height_px}.png", width_px, height_px
    )
    word_add_image(path=str(out), image_path=str(image_path), width_inches=3.0)

    doc = Document(out)
    shape = doc.inline_shapes[-1]
    assert shape.width == Inches(3.0)
    # width / height should equal the intrinsic aspect ratio within 1%
    # (this is the strong invariant: the library must not square the
    # image, otherwise all three cases would yield ratio == 1.0).
    actual_ratio = shape.width / shape.height
    assert abs(actual_ratio - expected_ratio) < 0.01
    # And the stored height must not be the same as the stored width
    # unless the intrinsic ratio is exactly 1.0. This is the
    # "library did not square" check from the contract prose.
    if expected_ratio != 1.0:
        assert shape.height != shape.width


# ---------------------------------------------------------------------------
# 11. word_add_header — VAL-WORD-055..058
# ---------------------------------------------------------------------------


def test_word_add_header_first_section(tmp_workdir: Path) -> None:
    """VAL-WORD-055: header text is written to ``sections[0].header``."""
    out = tmp_workdir / "header.docx"
    word_create_document(path=str(out), title="prelude")
    result = word_add_header(path=str(out), text="Confidential")
    assert result == {"ok": True}
    doc = Document(out)
    assert doc.sections[0].header.paragraphs[0].text == "Confidential"


def test_word_add_header_missing_file(tmp_workdir: Path) -> None:
    """VAL-WORD-056: missing document -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.docx"
    with pytest.raises(OfficeMCPError) as exc:
        word_add_header(path=str(out), text="x")
    assert exc.value.code == ERR_FILE_NOT_FOUND


def test_word_add_header_empty_text(tmp_workdir: Path) -> None:
    """VAL-WORD-057: empty text clears the existing header."""
    out = tmp_workdir / "header_clear.docx"
    word_create_document(path=str(out), title="prelude")
    word_add_header(path=str(out), text="Confidential")
    result = word_add_header(path=str(out), text="")
    assert result == {"ok": True}
    doc = Document(out)
    assert doc.sections[0].header.paragraphs[0].text == ""


def test_word_add_header_only_first_section(tmp_workdir: Path) -> None:
    """VAL-WORD-058: only section 0 is touched; section 1 keeps its header."""
    out = tmp_workdir / "header_sections.docx"
    doc = Document()
    section1 = doc.add_section()
    # Unlink section 1's header from section 0 so they are independent
    section1.header.is_linked_to_previous = False
    doc.sections[0].header.paragraphs[0].text = "Existing"
    doc.sections[1].header.paragraphs[0].text = "Existing"
    doc.save(str(out))

    # Now update only the first section's header
    word_add_header(path=str(out), text="New")

    doc = Document(out)
    assert doc.sections[0].header.paragraphs[0].text == "New"
    assert doc.sections[1].header.paragraphs[0].text == "Existing"


# ---------------------------------------------------------------------------
# 12. word_add_footer — VAL-WORD-059..062
# ---------------------------------------------------------------------------


def test_word_add_footer_first_section(tmp_workdir: Path) -> None:
    """VAL-WORD-059: footer text is written to ``sections[0].footer``."""
    out = tmp_workdir / "footer.docx"
    word_create_document(path=str(out), title="prelude")
    result = word_add_footer(path=str(out), text="Page footer")
    assert result == {"ok": True}
    doc = Document(out)
    assert doc.sections[0].footer.paragraphs[0].text == "Page footer"


def test_word_add_footer_missing_file(tmp_workdir: Path) -> None:
    """VAL-WORD-060: missing document -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.docx"
    with pytest.raises(OfficeMCPError) as exc:
        word_add_footer(path=str(out), text="x")
    assert exc.value.code == ERR_FILE_NOT_FOUND


def test_word_add_footer_empty_text(tmp_workdir: Path) -> None:
    """VAL-WORD-061: empty text clears the existing footer."""
    out = tmp_workdir / "footer_clear.docx"
    word_create_document(path=str(out), title="prelude")
    word_add_footer(path=str(out), text="Footer v1")
    result = word_add_footer(path=str(out), text="")
    assert result == {"ok": True}
    doc = Document(out)
    assert doc.sections[0].footer.paragraphs[0].text == ""


def test_word_add_footer_only_first_section(tmp_workdir: Path) -> None:
    """VAL-WORD-062: only section 0 is touched; section 1 keeps its footer."""
    out = tmp_workdir / "footer_sections.docx"
    doc = Document()
    section1 = doc.add_section()
    # Unlink section 1's footer from section 0
    section1.footer.is_linked_to_previous = False
    doc.sections[0].footer.paragraphs[0].text = "Existing"
    doc.sections[1].footer.paragraphs[0].text = "Existing"
    doc.save(str(out))

    # Now update only the first section's footer
    word_add_footer(path=str(out), text="New")

    doc = Document(out)
    assert doc.sections[0].footer.paragraphs[0].text == "New"
    assert doc.sections[1].footer.paragraphs[0].text == "Existing"


# ---------------------------------------------------------------------------
# 13. word_set_section — VAL-WORD-063..066
# ---------------------------------------------------------------------------


def test_word_set_section_portrait_a4(tmp_workdir: Path) -> None:
    """VAL-WORD-063: portrait + A4 -> ok, dimensions match A4 (8.27 x 11.69 in)."""
    out = tmp_workdir / "a4.docx"
    word_create_document(path=str(out), title="prelude")
    result = word_set_section(path=str(out), orientation="portrait", page_size="A4")
    assert result == {"ok": True}
    doc = Document(out)
    section = doc.sections[0]
    assert section.orientation == WD_ORIENT.PORTRAIT
    # Allow small EMU rounding: A4 = 8.27 x 11.69 in
    assert abs(section.page_width - Inches(8.27)) < Inches(0.05)
    assert abs(section.page_height - Inches(11.69)) < Inches(0.05)


def test_word_set_section_landscape_letter(tmp_workdir: Path) -> None:
    """VAL-WORD-064: landscape + Letter -> ok, width > height, dims = 11 x 8.5."""
    out = tmp_workdir / "letter.docx"
    word_create_document(path=str(out), title="prelude")
    result = word_set_section(path=str(out), orientation="landscape", page_size="Letter")
    assert result == {"ok": True}
    doc = Document(out)
    section = doc.sections[0]
    assert section.orientation == WD_ORIENT.LANDSCAPE
    # Landscape Letter: width = 11.0 in, height = 8.5 in
    assert section.page_width > section.page_height
    assert abs(section.page_width - Inches(11.0)) < Inches(0.05)
    assert abs(section.page_height - Inches(8.5)) < Inches(0.05)


def test_word_set_section_invalid_orientation(tmp_workdir: Path) -> None:
    """VAL-WORD-065: unknown orientation -> ERR_INVALID_PARAMS, file unchanged."""
    out = tmp_workdir / "bad_orient.docx"
    word_create_document(path=str(out), title="prelude")
    sha_before = _sha256(out)
    with pytest.raises(OfficeMCPError) as exc:
        word_set_section(path=str(out), orientation="diagonal", page_size="A4")
    assert exc.value.code == ERR_INVALID_PARAMS
    assert _sha256(out) == sha_before


def test_word_set_section_missing_file(tmp_workdir: Path) -> None:
    """VAL-WORD-066: missing document -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.docx"
    with pytest.raises(OfficeMCPError) as exc:
        word_set_section(path=str(out), orientation="portrait", page_size="A4")
    assert exc.value.code == ERR_FILE_NOT_FOUND
