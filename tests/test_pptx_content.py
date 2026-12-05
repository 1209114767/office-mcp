"""Tests for the 7 content/export ``pptx_*`` tools (VAL-PPTX-031..065).

Each test exercises one (or a tightly related pair of) assertion IDs
from ``validation-contract.md`` (Area: PowerPoint §8-14). The tests
invoke the tool functions directly via the ``.fn`` attribute on the
FastMCP-managed ``Tool`` objects, so they exercise the Python entry
point without spinning up the JSON-RPC server.

Tools under test:
* ``pptx_add_text_box``  — VAL-PPTX-031..035
* ``pptx_add_image``     — VAL-PPTX-036..041
* ``pptx_add_shape``     — VAL-PPTX-042..045
* ``pptx_add_table``     — VAL-PPTX-046..050
* ``pptx_add_chart``     — VAL-PPTX-051..055
* ``pptx_export_pdf``    — VAL-PPTX-056..060
* ``pptx_export_html``   — VAL-PPTX-061..065

Conventions:
- The ``tmp_workdir`` fixture (from ``conftest.py``) provides a fresh
  scratch directory per test. All file paths resolve under it.
- Tests open the saved ``.pptx`` with ``python-pptx`` and inspect the
  in-memory model to verify behavior.
- For image-related tests, real PNGs are created with Pillow in
  ``tmp_workdir`` so we can reason about intrinsic dimensions and
  aspect ratio.
- PDF outputs are validated by checking the magic bytes ``%PDF-`` and
  size > 0; HTML outputs by checking the first 200 bytes contain
  ``<!doctype`` or ``<html`` (case-insensitive) and size > 0.
- LibreOffice-dependent tests use the ``libreoffice`` fixture, which
  auto-skips when ``soffice`` is not installed.
- Error cases use ``pytest.raises(OfficeMCPError)`` and assert on the
  numeric ``code`` and the message contents.

Slide indexing
--------------
All slide indices are 0-based, matching ``python-pptx``'s
``Presentation.slides`` iteration. The ``slide`` parameter on every
shape-adding tool is the destination slide index; it defaults to ``0``
(``VAL-PPTX-031``).
"""

from __future__ import annotations

import hashlib
import io
import math
from pathlib import Path
from unittest.mock import patch

import pytest
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Emu, Inches, Pt

from office_mcp import exporters
from office_mcp.errors import (
    ERR_EXPORT_FAILED,
    ERR_FILE_NOT_FOUND,
    ERR_INVALID_PARAMS,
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


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _create_png(path: Path, width_px: int, height_px: int, color: str = "red") -> Path:
    """Write a solid-color PNG of the given pixel dimensions to ``path``."""
    img = Image.new("RGB", (width_px, height_px), color=color)
    img.save(str(path), format="PNG")
    return path


def _make_deck(
    tmp: Path,
    *,
    titles: list[str] | None = None,
    layouts: list[int] | None = None,
    blank: bool = True,
) -> Path:
    """Helper: build a deck with slides whose titles are ``titles``.

    Uses ``pptx_create_presentation`` for slide 0 and ``pptx_add_slide``
    for subsequent slides. ``layouts[i]`` is the layout index for slide
    ``i`` (defaults to ``6`` — "Blank" — when ``blank`` is True so the
    slide has no placeholders; otherwise to ``1`` — "Title and Content").

    Why blank by default?
    The shape-adding tools (text box / image / shape / table / chart)
    are easier to reason about against a slide with zero pre-existing
    placeholders: ``shape_index == 0`` on the first call.
    """
    titles = titles or ["Slide 0"]
    default_layout = 6 if blank else 1
    layouts = layouts or [default_layout] * len(titles)
    assert len(titles) == len(layouts)

    out = tmp / "deck.pptx"
    if not blank:
        # Title-bearing first slide via the public helper.
        pptx_create_presentation(path=str(out), title=titles[0])
        for i in range(1, len(titles)):
            pptx_add_slide(path=str(out), layout_index=layouts[i], title=titles[i])
        return out
    # Blank first slide: python-pptx default layout 0 ("Title Slide")
    # has a body placeholder, so we instead build slide 0 from a
    # blank layout, then add the title via a text box workaround is
    # unnecessary — we just don't put a title on slide 0. The title
    # attribute is ignored in this branch.
    from pptx import Presentation as _Presentation

    prs = _Presentation()
    blank_layout = prs.slide_layouts[6]
    prs.slides.add_slide(blank_layout)
    for _ in range(1, len(titles)):
        prs.slides.add_slide(blank_layout)
    prs.save(str(out))
    return out


# Convenience aliases used throughout the file
pptx_create_presentation = _tool("pptx_create_presentation")
pptx_add_slide = _tool("pptx_add_slide")
pptx_list_slides = _tool("pptx_list_slides")
pptx_add_text_box = _tool("pptx_add_text_box")
pptx_add_image = _tool("pptx_add_image")
pptx_add_shape = _tool("pptx_add_shape")
pptx_add_table = _tool("pptx_add_table")
pptx_add_chart = _tool("pptx_add_chart")
pptx_export_pdf = _tool("pptx_export_pdf")
pptx_export_html = _tool("pptx_export_html")


# ---------------------------------------------------------------------------
# 8. pptx_add_text_box — VAL-PPTX-031..035
# ---------------------------------------------------------------------------


def test_pptx_add_text_box_basic(tmp_workdir: Path) -> None:
    """VAL-PPTX-031: text box added with given text and inch geometry."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    result = pptx_add_text_box(
        path=str(out), slide=0, text="hello", x=1.0, y=2.0, w=3.0, h=0.5
    )
    assert result == {"shape_index": 0}
    prs = Presentation(out)
    assert len(prs.slides[0].shapes) == 1
    tb = prs.slides[0].shapes[0]
    # Position (EMU)
    assert math.isclose(int(tb.left), int(Inches(1.0)), abs_tol=1000)
    assert math.isclose(int(tb.top), int(Inches(2.0)), abs_tol=1000)
    assert math.isclose(int(tb.width), int(Inches(3.0)), abs_tol=1000)
    assert math.isclose(int(tb.height), int(Inches(0.5)), abs_tol=1000)
    # Text content
    assert tb.text_frame.text == "hello"


def test_pptx_add_text_box_font_size_and_bold(tmp_workdir: Path) -> None:
    """VAL-PPTX-032: font_size=18, bold=True applied to first run."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    pptx_add_text_box(
        path=str(out),
        slide=0,
        text="styled",
        x=1.0,
        y=1.0,
        w=3.0,
        h=0.5,
        font_size=18,
        bold=True,
    )
    prs = Presentation(out)
    tb = prs.slides[0].shapes[0]
    run = tb.text_frame.paragraphs[0].runs[0]
    assert run.font.size == Pt(18)
    assert run.font.bold is True


def test_pptx_add_text_box_fractional_inches(tmp_workdir: Path) -> None:
    """VAL-PPTX-033: fractional inches preserved within EMU rounding."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    pptx_add_text_box(
        path=str(out),
        slide=0,
        text="fractional",
        x=1.5,
        y=0.25,
        w=2.75,
        h=0.5,
    )
    prs = Presentation(out)
    tb = prs.slides[0].shapes[0]
    assert math.isclose(int(tb.left), int(Inches(1.5)), abs_tol=1000)
    assert math.isclose(int(tb.top), int(Inches(0.25)), abs_tol=1000)
    assert math.isclose(int(tb.width), int(Inches(2.75)), abs_tol=1000)
    assert math.isclose(int(tb.height), int(Inches(0.5)), abs_tol=1000)


def test_pptx_add_text_box_out_of_range_slide(tmp_workdir: Path) -> None:
    """VAL-PPTX-034: slide=99 on 2-slide deck -> ERR_INVALID_PARAMS."""
    out = _make_deck(tmp_workdir, titles=["A", "B"])
    sha_before = _sha256(out)
    with pytest.raises(OfficeMCPError) as exc:
        pptx_add_text_box(
            path=str(out),
            slide=99,
            text="nope",
            x=1,
            y=1,
            w=2,
            h=0.5,
        )
    assert exc.value.code == ERR_INVALID_PARAMS
    # File unchanged
    assert _sha256(out) == sha_before


def test_pptx_add_text_box_appends_shape_index(tmp_workdir: Path) -> None:
    """VAL-PPTX-035: two successive text boxes on a slide that already has 1 shape
    return shape_index 1 then 2; final shape count is 3.
    """
    out = _make_deck(tmp_workdir, titles=["Deck"])
    # First add a text box so the slide has 1 shape already.
    r0 = pptx_add_text_box(
        path=str(out), slide=0, text="first", x=1, y=1, w=1, h=0.5
    )
    assert r0["shape_index"] == 0
    r1 = pptx_add_text_box(
        path=str(out), slide=0, text="second", x=1, y=2, w=1, h=0.5
    )
    assert r1["shape_index"] == 1
    r2 = pptx_add_text_box(
        path=str(out), slide=0, text="third", x=1, y=3, w=1, h=0.5
    )
    assert r2["shape_index"] == 2
    prs = Presentation(out)
    assert len(prs.slides[0].shapes) == 3


# ---------------------------------------------------------------------------
# 9. pptx_add_image — VAL-PPTX-036..041
# ---------------------------------------------------------------------------


def test_pptx_add_image_explicit_size(tmp_workdir: Path) -> None:
    """VAL-PPTX-036: explicit w/h produce a PICTURE shape with the right EMU size."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    image_path = _create_png(tmp_workdir / "logo.png", 200, 200)
    result = pptx_add_image(
        path=str(out),
        slide=0,
        image_path=str(image_path),
        x=1.0,
        y=1.0,
        w=2.0,
        h=1.0,
    )
    assert result == {"shape_index": 0}
    prs = Presentation(out)
    pic = prs.slides[0].shapes[0]
    assert int(pic.shape_type) == int(MSO_SHAPE_TYPE.PICTURE)
    assert math.isclose(int(pic.width), int(Inches(2.0)), abs_tol=1000)
    assert math.isclose(int(pic.height), int(Inches(1.0)), abs_tol=1000)


def test_pptx_add_image_natural_size(tmp_workdir: Path) -> None:
    """VAL-PPTX-037: neither w nor h -> natural size at 96 DPI."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    image_path = _create_png(tmp_workdir / "natural.png", 192, 96)
    pptx_add_image(
        path=str(out),
        slide=0,
        image_path=str(image_path),
        x=1.0,
        y=1.0,
    )
    prs = Presentation(out)
    pic = prs.slides[0].shapes[0]
    # 96 DPI: 192 px = 2.0 in, 96 px = 1.0 in.
    expected_w = Inches(192 / 96)
    expected_h = Inches(96 / 96)
    assert math.isclose(int(pic.width), int(expected_w), abs_tol=1000)
    assert math.isclose(int(pic.height), int(expected_h), abs_tol=1000)


def test_pptx_add_image_aspect_ratio_only_w(tmp_workdir: Path) -> None:
    """VAL-PPTX-038: only w set preserves aspect ratio for h (within 1%)."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    # 200 x 100 px => 2:1 aspect ratio.
    image_path = _create_png(tmp_workdir / "wide.png", 200, 100)
    pptx_add_image(
        path=str(out),
        slide=0,
        image_path=str(image_path),
        x=1.0,
        y=1.0,
        w=2.0,
    )
    prs = Presentation(out)
    pic = prs.slides[0].shapes[0]
    expected_w = Inches(2.0)
    expected_h = Inches(1.0)  # 2:1 preserved
    assert math.isclose(int(pic.width), int(expected_w), abs_tol=1000)
    assert math.isclose(int(pic.height), int(expected_h), abs_tol=1000)
    # Within 1% tolerance (ratio check)
    ratio = pic.width / pic.height
    assert math.isclose(ratio, 2.0, rel_tol=0.01)


def test_pptx_add_image_aspect_ratio_only_h(tmp_workdir: Path) -> None:
    """VAL-PPTX-039: only h set preserves aspect ratio for w (within 1%)."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    # 300 x 200 px => 3:2 aspect ratio.
    image_path = _create_png(tmp_workdir / "tall.png", 300, 200)
    pptx_add_image(
        path=str(out),
        slide=0,
        image_path=str(image_path),
        x=1.0,
        y=1.0,
        h=1.5,
    )
    prs = Presentation(out)
    pic = prs.slides[0].shapes[0]
    expected_h = Inches(1.5)
    expected_w = Inches(2.25)  # 3:2 preserved
    assert math.isclose(int(pic.height), int(expected_h), abs_tol=1000)
    assert math.isclose(int(pic.width), int(expected_w), abs_tol=1000)


def test_pptx_add_image_missing_file(tmp_workdir: Path) -> None:
    """VAL-PPTX-040: missing image path -> ERR_FILE_NOT_FOUND, deck unchanged."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    sha_before = _sha256(out)
    prs_before = Presentation(out)
    shape_count_before = len(prs_before.slides[0].shapes)
    missing = tmp_workdir / "nope.png"
    with pytest.raises(OfficeMCPError) as exc:
        pptx_add_image(
            path=str(out),
            slide=0,
            image_path=str(missing),
            x=1,
            y=1,
            w=2,
            h=2,
        )
    assert exc.value.code == ERR_FILE_NOT_FOUND
    # File unchanged, shape count unchanged
    assert _sha256(out) == sha_before
    prs_after = Presentation(out)
    assert len(prs_after.slides[0].shapes) == shape_count_before


def test_pptx_add_image_out_of_range_slide(tmp_workdir: Path) -> None:
    """VAL-PPTX-041: slide=99 on 2-slide deck -> ERR_INVALID_PARAMS."""
    out = _make_deck(tmp_workdir, titles=["A", "B"])
    image_path = _create_png(tmp_workdir / "img.png", 100, 100)
    with pytest.raises(OfficeMCPError) as exc:
        pptx_add_image(
            path=str(out),
            slide=99,
            image_path=str(image_path),
            x=1,
            y=1,
            w=2,
            h=2,
        )
    assert exc.value.code == ERR_INVALID_PARAMS


# ---------------------------------------------------------------------------
# 10. pptx_add_shape — VAL-PPTX-042..045
# ---------------------------------------------------------------------------


def test_pptx_add_shape_rectangle_with_text(tmp_workdir: Path) -> None:
    """VAL-PPTX-042: rectangle shape with text added at the given position."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    result = pptx_add_shape(
        path=str(out),
        slide=0,
        shape_type="rectangle",
        x=1,
        y=1,
        w=2,
        h=1,
        text="Box",
    )
    assert result == {"shape_index": 0}
    prs = Presentation(out)
    shape = prs.slides[0].shapes[0]
    # ``auto_shape_type`` returns the specific MSO_SHAPE subtype
    # (RECTANGLE=1). For rectangles the value coincidentally equals
    # the generic AUTO_SHAPE code; for OVAL etc. it differs.
    assert int(shape.auto_shape_type) == int(MSO_SHAPE.RECTANGLE)
    assert shape.text_frame.text == "Box"


def test_pptx_add_shape_oval_and_rounded_rect(tmp_workdir: Path) -> None:
    """VAL-PPTX-043: oval and rounded_rectangle both added; shape_count grows by 2."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    r1 = pptx_add_shape(
        path=str(out),
        slide=0,
        shape_type="oval",
        x=1,
        y=1,
        w=2,
        h=2,
    )
    assert r1["shape_index"] == 0
    r2 = pptx_add_shape(
        path=str(out),
        slide=0,
        shape_type="rounded_rectangle",
        x=4,
        y=1,
        w=2,
        h=2,
    )
    assert r2["shape_index"] == 1
    prs = Presentation(out)
    assert len(prs.slides[0].shapes) == 2
    # ``auto_shape_type`` returns the specific MSO_SHAPE subtype
    # (OVAL=9, ROUNDED_RECTANGLE=5), whereas ``shape_type`` only
    # returns the generic AUTO_SHAPE (1).
    assert int(prs.slides[0].shapes[0].auto_shape_type) == int(MSO_SHAPE.OVAL)
    assert int(prs.slides[0].shapes[1].auto_shape_type) == int(
        MSO_SHAPE.ROUNDED_RECTANGLE
    )


def test_pptx_add_shape_unknown_type(tmp_workdir: Path) -> None:
    """VAL-PPTX-044: unknown shape_type -> ERR_INVALID_PARAMS, slide unchanged."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    sha_before = _sha256(out)
    prs_before = Presentation(out)
    shape_count_before = len(prs_before.slides[0].shapes)
    with pytest.raises(OfficeMCPError) as exc:
        pptx_add_shape(
            path=str(out),
            slide=0,
            shape_type="spaceship",
            x=1,
            y=1,
            w=2,
            h=2,
        )
    assert exc.value.code == ERR_INVALID_PARAMS
    assert "spaceship" in str(exc.value.message).lower()
    # File state unchanged
    assert _sha256(out) == sha_before
    prs_after = Presentation(out)
    assert len(prs_after.slides[0].shapes) == shape_count_before


def test_pptx_add_shape_out_of_range_slide(tmp_workdir: Path) -> None:
    """VAL-PPTX-045: slide=99 on 2-slide deck -> ERR_INVALID_PARAMS."""
    out = _make_deck(tmp_workdir, titles=["A", "B"])
    with pytest.raises(OfficeMCPError) as exc:
        pptx_add_shape(
            path=str(out),
            slide=99,
            shape_type="rectangle",
            x=1,
            y=1,
            w=2,
            h=2,
        )
    assert exc.value.code == ERR_INVALID_PARAMS


# ---------------------------------------------------------------------------
# 11. pptx_add_table — VAL-PPTX-046..050
# ---------------------------------------------------------------------------


def test_pptx_add_table_full_data(tmp_workdir: Path) -> None:
    """VAL-PPTX-046: 2x3 table with full data — every cell matches the data array."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    result = pptx_add_table(
        path=str(out),
        slide=0,
        rows=2,
        cols=3,
        data=[["a", "b", "c"], ["d", "e", "f"]],
        x=1,
        y=1,
        w=4,
        h=2,
    )
    assert result["shape_index"] == 0
    prs = Presentation(out)
    table_shape = prs.slides[0].shapes[0]
    assert table_shape.has_table
    table = table_shape.table
    assert len(table.rows) == 2
    assert len(table.columns) == 3
    assert table.cell(0, 0).text == "a"
    assert table.cell(0, 1).text == "b"
    assert table.cell(0, 2).text == "c"
    assert table.cell(1, 0).text == "d"
    assert table.cell(1, 1).text == "e"
    assert table.cell(1, 2).text == "f"


def test_pptx_add_table_no_data(tmp_workdir: Path) -> None:
    """VAL-PPTX-047: data=None -> empty cells."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    pptx_add_table(
        path=str(out),
        slide=0,
        rows=3,
        cols=2,
        x=1,
        y=1,
        w=4,
        h=2,
    )
    prs = Presentation(out)
    table_shape = prs.slides[0].shapes[0]
    assert table_shape.has_table
    table = table_shape.table
    assert len(table.rows) == 3
    assert len(table.columns) == 2
    for row in table.rows:
        for cell in row.cells:
            assert cell.text == ""


def test_pptx_add_table_short_data_padded(tmp_workdir: Path) -> None:
    """VAL-PPTX-048: short data padded with empty strings (only 'a' at (0,0))."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    pptx_add_table(
        path=str(out),
        slide=0,
        rows=2,
        cols=3,
        data=[["a"]],
        x=1,
        y=1,
        w=4,
        h=2,
    )
    prs = Presentation(out)
    table = prs.slides[0].shapes[0].table
    assert len(table.rows) == 2
    assert len(table.columns) == 3
    assert table.cell(0, 0).text == "a"
    # All other cells padded to "".
    for r in range(2):
        for c in range(3):
            if (r, c) == (0, 0):
                continue
            assert table.cell(r, c).text == ""


def test_pptx_add_table_out_of_range_slide(tmp_workdir: Path) -> None:
    """VAL-PPTX-049: slide=99 on 1-slide deck -> ERR_INVALID_PARAMS."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    with pytest.raises(OfficeMCPError) as exc:
        pptx_add_table(
            path=str(out),
            slide=99,
            rows=2,
            cols=3,
            x=1,
            y=1,
            w=4,
            h=2,
        )
    assert exc.value.code == ERR_INVALID_PARAMS


def test_pptx_add_table_invalid_dims(tmp_workdir: Path) -> None:
    """VAL-PPTX-050: rows=0 or cols=0 -> ERR_INVALID_PARAMS, deck unchanged."""
    # rows=0
    out = tmp_workdir / "t1.pptx"
    _make_deck_at(out, tmp_workdir, titles=["Deck"])
    sha_before = _sha256(out)
    with pytest.raises(OfficeMCPError) as exc:
        pptx_add_table(
            path=str(out),
            slide=0,
            rows=0,
            cols=2,
            x=1,
            y=1,
            w=4,
            h=2,
        )
    assert exc.value.code == ERR_INVALID_PARAMS
    assert _sha256(out) == sha_before

    # cols=0
    out2 = tmp_workdir / "t2.pptx"
    _make_deck_at(out2, tmp_workdir, titles=["Deck2"])
    sha_before2 = _sha256(out2)
    with pytest.raises(OfficeMCPError) as exc:
        pptx_add_table(
            path=str(out2),
            slide=0,
            rows=2,
            cols=0,
            x=1,
            y=1,
            w=4,
            h=2,
        )
    assert exc.value.code == ERR_INVALID_PARAMS
    assert _sha256(out2) == sha_before2


def _make_deck_at(target: Path, tmp: Path, *, titles: list[str]) -> Path:
    """Like :func:`_make_deck` but writes to a specific target path."""
    titles = titles or ["Slide 0"]
    from pptx import Presentation as _Presentation

    prs = _Presentation()
    blank_layout = prs.slide_layouts[6]
    for _ in titles:
        prs.slides.add_slide(blank_layout)
    prs.save(str(target))
    return target


# ---------------------------------------------------------------------------
# 12. pptx_add_chart — VAL-PPTX-051..055
# ---------------------------------------------------------------------------


def _sample_chart_data():
    """Standard chart data fixture used by chart tests."""
    return {
        "categories": ["Q1", "Q2", "Q3", "Q4"],
        "series": [
            {"name": "Revenue", "values": [10, 20, 30, 40]},
        ],
    }


def test_pptx_add_chart_column(tmp_workdir: Path) -> None:
    """VAL-PPTX-051: column chart with one series + four categories."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    result = pptx_add_chart(
        path=str(out),
        slide=0,
        chart_type="column",
        data=_sample_chart_data(),
        x=1,
        y=1,
        w=6,
        h=4,
    )
    assert isinstance(result["shape_index"], int)
    prs = Presentation(out)
    chart_shape = prs.slides[0].shapes[result["shape_index"]]
    assert chart_shape.has_chart
    chart = chart_shape.chart
    series_list = list(chart.series)
    assert len(series_list) == 1
    assert series_list[0].name == "Revenue"
    cats = list(chart.plots[0].categories)
    assert cats == ["Q1", "Q2", "Q3", "Q4"]


def test_pptx_add_chart_line_pie_bar(tmp_workdir: Path) -> None:
    """VAL-PPTX-052: line / pie / bar chart types all work."""
    from pptx.enum.chart import XL_CHART_TYPE

    expected = {
        "line": XL_CHART_TYPE.LINE,
        "pie": XL_CHART_TYPE.PIE,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    }
    for ct, xl_type in expected.items():
        out = _make_deck(tmp_workdir, titles=[f"deck-{ct}"])
        pptx_add_chart(
            path=str(out),
            slide=0,
            chart_type=ct,
            data=_sample_chart_data(),
            x=1,
            y=1,
            w=6,
            h=4,
        )
        prs = Presentation(out)
        chart_shape = prs.slides[0].shapes[0]
        chart = chart_shape.chart
        assert int(chart.chart_type) == int(xl_type), (
            f"chart_type={ct} produced {chart.chart_type}"
        )


def test_pptx_add_chart_unknown_type(tmp_workdir: Path) -> None:
    """VAL-PPTX-053: unknown chart_type -> ERR_INVALID_PARAMS, deck unchanged."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    sha_before = _sha256(out)
    prs_before = Presentation(out)
    shape_count_before = len(prs_before.slides[0].shapes)
    with pytest.raises(OfficeMCPError) as exc:
        pptx_add_chart(
            path=str(out),
            slide=0,
            chart_type="3d_exploding_pie",
            data=_sample_chart_data(),
            x=1,
            y=1,
            w=6,
            h=4,
        )
    assert exc.value.code == ERR_INVALID_PARAMS
    assert _sha256(out) == sha_before
    prs_after = Presentation(out)
    assert len(prs_after.slides[0].shapes) == shape_count_before


def test_pptx_add_chart_empty_series(tmp_workdir: Path) -> None:
    """VAL-PPTX-054: data.series == [] -> ERR_INVALID_PARAMS, deck unchanged."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    sha_before = _sha256(out)
    with pytest.raises(OfficeMCPError) as exc:
        pptx_add_chart(
            path=str(out),
            slide=0,
            chart_type="column",
            data={"categories": ["A", "B"], "series": []},
            x=1,
            y=1,
            w=6,
            h=4,
        )
    assert exc.value.code == ERR_INVALID_PARAMS
    assert _sha256(out) == sha_before


def test_pptx_add_chart_out_of_range_slide(tmp_workdir: Path) -> None:
    """VAL-PPTX-055: slide=99 on 1-slide deck -> ERR_INVALID_PARAMS."""
    out = _make_deck(tmp_workdir, titles=["Deck"])
    with pytest.raises(OfficeMCPError) as exc:
        pptx_add_chart(
            path=str(out),
            slide=99,
            chart_type="column",
            data=_sample_chart_data(),
            x=1,
            y=1,
            w=6,
            h=4,
        )
    assert exc.value.code == ERR_INVALID_PARAMS


# ---------------------------------------------------------------------------
# 13. pptx_export_pdf — VAL-PPTX-056..060
# ---------------------------------------------------------------------------


def test_pptx_export_pdf_produces_valid_file(
    tmp_workdir: Path, libreoffice: str
) -> None:
    """VAL-PPTX-056: PDF starts with b'%PDF-' and is non-empty."""
    src = _make_deck(tmp_workdir, titles=["A", "B"])
    out = tmp_workdir / "out.pdf"
    result = pptx_export_pdf(path=str(src), output=str(out))
    assert "output_path" in result
    out_path = Path(result["output_path"])
    assert out_path.is_absolute()
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    with open(out_path, "rb") as fh:
        assert fh.read(5) == b"%PDF-"


def test_pptx_export_pdf_creates_parent_dir(
    tmp_workdir: Path, libreoffice: str
) -> None:
    """VAL-PPTX-057: parent directory of output path is created on demand."""
    src = _make_deck(tmp_workdir, titles=["Deck"])
    out = tmp_workdir / "nested" / "deeper" / "out.pdf"
    assert not out.parent.exists()
    pptx_export_pdf(path=str(src), output=str(out))
    assert out.parent.is_dir()
    assert out.exists()


def test_pptx_export_pdf_libreoffice_missing(tmp_workdir: Path) -> None:
    """VAL-PPTX-058: LibreOffice missing -> ERR_LIBREOFFICE_MISSING."""
    src = _make_deck(tmp_workdir, titles=["Deck"])
    out = tmp_workdir / "out.pdf"

    with patch.object(exporters, "find_libreoffice", return_value=None):
        with pytest.raises(OfficeMCPError) as exc:
            pptx_export_pdf(path=str(src), output=str(out))
    assert exc.value.code == ERR_LIBREOFFICE_MISSING
    assert not out.exists()


def test_pptx_export_pdf_missing_source(tmp_workdir: Path) -> None:
    """VAL-PPTX-059: missing source -> ERR_FILE_NOT_FOUND."""
    src = tmp_workdir / "absent.pptx"
    out = tmp_workdir / "out.pdf"
    with pytest.raises(OfficeMCPError) as exc:
        pptx_export_pdf(path=str(src), output=str(out))
    assert exc.value.code == ERR_FILE_NOT_FOUND
    assert not out.exists()


def test_pptx_export_pdf_wrong_extension(tmp_workdir: Path) -> None:
    """VAL-PPTX-060: wrong source extension -> ERR_UNSUPPORTED_FMT."""
    src = tmp_workdir / "fake.docx"
    src.write_bytes(b"fake docx content")
    out = tmp_workdir / "out.pdf"
    with pytest.raises(OfficeMCPError) as exc:
        pptx_export_pdf(path=str(src), output=str(out))
    assert exc.value.code == ERR_UNSUPPORTED_FMT
    assert not out.exists()


# ---------------------------------------------------------------------------
# 14. pptx_export_html — VAL-PPTX-061..065
# ---------------------------------------------------------------------------


def test_pptx_export_html_produces_valid_file(
    tmp_workdir: Path, libreoffice: str
) -> None:
    """VAL-PPTX-061: HTML output starts with <!doctype or <html; non-empty."""
    src = _make_deck(tmp_workdir, titles=["Deck"])
    out = tmp_workdir / "out.html"
    result = pptx_export_html(path=str(src), output=str(out))
    assert "output_path" in result
    out_path = Path(result["output_path"])
    assert out_path.is_absolute()
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    head = out_path.read_bytes()[:200].lower()
    assert b"<!doctype" in head or b"<html" in head


def test_pptx_export_html_libreoffice_missing(tmp_workdir: Path) -> None:
    """VAL-PPTX-062: LibreOffice missing -> ERR_LIBREOFFICE_MISSING."""
    src = _make_deck(tmp_workdir, titles=["Deck"])
    out = tmp_workdir / "out.html"
    with patch.object(exporters, "find_libreoffice", return_value=None):
        with pytest.raises(OfficeMCPError) as exc:
            pptx_export_html(path=str(src), output=str(out))
    assert exc.value.code == ERR_LIBREOFFICE_MISSING


def test_pptx_export_html_missing_source(tmp_workdir: Path) -> None:
    """VAL-PPTX-063: missing source -> ERR_FILE_NOT_FOUND."""
    src = tmp_workdir / "absent.pptx"
    out = tmp_workdir / "out.html"
    with pytest.raises(OfficeMCPError) as exc:
        pptx_export_html(path=str(src), output=str(out))
    assert exc.value.code == ERR_FILE_NOT_FOUND
    assert not out.exists()


def test_pptx_export_html_wrong_extension(tmp_workdir: Path) -> None:
    """VAL-PPTX-064: wrong source extension -> ERR_UNSUPPORTED_FMT."""
    src = tmp_workdir / "fake.xlsx"
    src.write_bytes(b"fake xlsx content")
    out = tmp_workdir / "out.html"
    with pytest.raises(OfficeMCPError) as exc:
        pptx_export_html(path=str(src), output=str(out))
    assert exc.value.code == ERR_UNSUPPORTED_FMT
    assert not out.exists()


def test_pptx_export_html_contains_slide_title(
    tmp_workdir: Path, libreoffice: str
) -> None:
    """VAL-PPTX-065: HTML output contains the slide's title text."""
    # Use a non-blank deck so the slide actually has a title.
    src = _make_deck(tmp_workdir, titles=["Q1 Plan"], blank=False)
    out = tmp_workdir / "out.html"
    pptx_export_html(path=str(src), output=str(out))
    text = out.read_text(encoding="utf-8").lower()
    assert "q1 plan" in text


# ---------------------------------------------------------------------------
# Registration sanity
# ---------------------------------------------------------------------------


def test_all_seven_pptx_content_tools_registered() -> None:
    """All 7 pptx content/export tools are registered on the FastMCP singleton."""
    expected = {
        "pptx_add_text_box",
        "pptx_add_image",
        "pptx_add_shape",
        "pptx_add_table",
        "pptx_add_chart",
        "pptx_export_pdf",
        "pptx_export_html",
    }
    registered = set(mcp._tool_manager._tools)
    missing = expected - registered
    assert not missing, f"Missing pptx tools: {missing}"
