"""Tests for the 7 core ``pptx_*`` tools (VAL-PPTX-001..VAL-PPTX-030).

Each test exercises one (or a tightly related pair of) assertion IDs
from ``validation-contract.md`` (Area: PowerPoint §1-7). The tests
invoke the tool functions directly via the ``.fn`` attribute on the
FastMCP-managed ``Tool`` objects, so they exercise the Python entry
point without spinning up the JSON-RPC server.

Conventions:
- The ``tmp_workdir`` fixture (from ``conftest.py``) provides a fresh
  scratch directory per test. All file paths resolve under it.
- Tests open the saved ``.pptx`` with ``python-pptx`` and inspect the
  in-memory model to verify behavior (this is what the contract calls
  "file state after the call").
- Error cases use ``pytest.raises(OfficeMCPError)`` and assert on the
  numeric ``code`` and the message contents.

Slide indexing
--------------
All slide indices are 0-based, matching ``python-pptx``'s
``Presentation.slides`` iteration. ``pptx_add_slide`` appends to the
end (so the new index equals the previous slide count). ``pptx_delete_slide``
shifts subsequent indices down. ``pptx_reorder_slides`` is a *move*
(not a swap): removing the slide from its old position and inserting
it at the new position.
"""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest
from pptx import Presentation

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
pptx_create_presentation = _tool("pptx_create_presentation")
pptx_get_info = _tool("pptx_get_info")
pptx_list_slides = _tool("pptx_list_slides")
pptx_read_slide = _tool("pptx_read_slide")
pptx_add_slide = _tool("pptx_add_slide")
pptx_delete_slide = _tool("pptx_delete_slide")
pptx_reorder_slides = _tool("pptx_reorder_slides")


def _build_3_slide_deck(tmp: Path, titles: list[str]) -> Path:
    """Helper: build a deck with 3 slides whose titles are ``titles``.

    Uses ``pptx_create_presentation`` for slide 0 (so the title is
    actually written into the title placeholder) and ``pptx_add_slide``
    for slides 1 and 2. The default ``layout_index=1`` ("Title and
    Content") is used for the appended slides.
    """
    out = tmp / "deck.pptx"
    pptx_create_presentation(path=str(out), title=titles[0])
    pptx_add_slide(path=str(out), layout_index=1, title=titles[1])
    pptx_add_slide(path=str(out), layout_index=1, title=titles[2])
    return out


# ---------------------------------------------------------------------------
# VAL-PPTX-001..005 — pptx_create_presentation
# ---------------------------------------------------------------------------


def test_pptx_create_presentation_with_title(tmp_workdir: Path) -> None:
    """VAL-PPTX-001: with title, deck has one slide whose title == title."""
    out = tmp_workdir / "create_with_title.pptx"
    result = pptx_create_presentation(path=str(out), title="Quarterly Report")
    assert out.exists()
    prs = Presentation(out)
    assert len(prs.slides) == 1
    assert prs.slides[0].shapes.title.text == "Quarterly Report"
    assert result["path"] == str(out)
    assert Path(result["path"]).is_absolute()


def test_pptx_create_presentation_without_title(tmp_workdir: Path) -> None:
    """VAL-PPTX-002: no title, deck is valid and opens with python-pptx."""
    out = tmp_workdir / "create_no_title.pptx"
    result = pptx_create_presentation(path=str(out))
    assert out.exists()
    prs = Presentation(out)
    # The deck may have 0 or 1 slides; what matters is it opens cleanly
    # and the result dict contains an absolute path.
    assert isinstance(len(prs.slides), int)
    assert result["path"] == str(out)
    assert Path(result["path"]).is_absolute()


def test_pptx_create_presentation_refuses_overwrite(tmp_workdir: Path) -> None:
    """VAL-PPTX-003: existing file -> ERR_INVALID_PARAMS, file unchanged."""
    out = tmp_workdir / "exists.pptx"
    pptx_create_presentation(path=str(out), title="Original")
    sha_before = hashlib.sha256(out.read_bytes()).hexdigest()
    mtime_before = out.stat().st_mtime
    with pytest.raises(OfficeMCPError) as exc:
        pptx_create_presentation(path=str(out), title="Overwrite attempt")
    assert exc.value.code == ERR_INVALID_PARAMS
    assert "already exists" in exc.value.message.lower()
    assert out.stat().st_mtime == mtime_before
    assert hashlib.sha256(out.read_bytes()).hexdigest() == sha_before


def test_pptx_create_presentation_wrong_extension(tmp_workdir: Path) -> None:
    """VAL-PPTX-004: wrong extension -> ERR_UNSUPPORTED_FMT."""
    out = tmp_workdir / "wrong.ppt"
    with pytest.raises(OfficeMCPError) as exc:
        pptx_create_presentation(path=str(out), title="X")
    assert exc.value.code == ERR_UNSUPPORTED_FMT
    assert not out.exists()


def test_pptx_create_presentation_wrong_extension_docx(tmp_workdir: Path) -> None:
    """VAL-PPTX-004 (additional): .docx extension is also rejected."""
    out = tmp_workdir / "wrong.docx"
    with pytest.raises(OfficeMCPError) as exc:
        pptx_create_presentation(path=str(out))
    assert exc.value.code == ERR_UNSUPPORTED_FMT
    assert not out.exists()


def test_pptx_create_presentation_creates_parents(tmp_workdir: Path) -> None:
    """VAL-PPTX-005: nested not-yet-existing directory is created."""
    out = tmp_workdir / "nested" / "deep" / "deck.pptx"
    assert not out.parent.exists()
    result = pptx_create_presentation(path=str(out), title="Hello")
    assert out.parent.is_dir()
    assert out.exists()
    prs = Presentation(out)
    assert prs.slides[0].shapes.title.text == "Hello"
    assert result["path"] == str(out)


# ---------------------------------------------------------------------------
# VAL-PPTX-006..009 — pptx_get_info
# ---------------------------------------------------------------------------


def test_pptx_get_info_returns_counts_layouts_dimensions(tmp_workdir: Path) -> None:
    """VAL-PPTX-006: 3-slide deck -> slide_count, layouts, dimensions."""
    out = _build_3_slide_deck(tmp_workdir, ["A", "B", "C"])
    result = pptx_get_info(path=str(out))
    assert result["path"] == str(out)
    assert Path(result["path"]).is_absolute()
    assert result["slide_count"] == 3
    assert isinstance(result["layouts"], list)
    assert len(result["layouts"]) > 0
    # All entries are non-empty strings
    for layout in result["layouts"]:
        assert isinstance(layout, str)
        assert layout.strip()
    # Dimensions: a dict-like with width_inches and height_inches
    dims = result["dimensions"]
    assert dims is not None
    assert "width_inches" in dims
    assert "height_inches" in dims
    assert dims["width_inches"] > 0
    assert dims["height_inches"] > 0


def test_pptx_get_info_missing_file(tmp_workdir: Path) -> None:
    """VAL-PPTX-007: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.pptx"
    with pytest.raises(OfficeMCPError) as exc:
        pptx_get_info(path=str(out))
    assert exc.value.code == ERR_FILE_NOT_FOUND


def test_pptx_get_info_wrong_extension(tmp_workdir: Path) -> None:
    """VAL-PPTX-008: wrong extension -> ERR_UNSUPPORTED_FMT."""
    out = tmp_workdir / "report.docx"
    out.write_bytes(b"fake docx content")
    with pytest.raises(OfficeMCPError) as exc:
        pptx_get_info(path=str(out))
    assert exc.value.code == ERR_UNSUPPORTED_FMT


def test_pptx_get_info_empty_deck(tmp_workdir: Path) -> None:
    """VAL-PPTX-009: empty deck -> slide_count=0, layouts>0."""
    out = tmp_workdir / "empty.pptx"
    # python-pptx's Presentation() with no slides added and saved
    # yields a deck with 0 slides.
    prs = Presentation()
    prs.save(str(out))
    result = pptx_get_info(path=str(out))
    assert result["slide_count"] == 0
    assert len(result["layouts"]) > 0


# ---------------------------------------------------------------------------
# VAL-PPTX-010..013 — pptx_list_slides
# ---------------------------------------------------------------------------


def test_pptx_list_slides_returns_one_entry_per_slide(tmp_workdir: Path) -> None:
    """VAL-PPTX-010: 3 slides with titles -> 3 entries with index/layout/title/shape_count."""
    out = _build_3_slide_deck(tmp_workdir, ["A", "B", "C"])
    result = pptx_list_slides(path=str(out))
    assert len(result) == 3
    prs = Presentation(out)
    for i, entry in enumerate(result):
        assert entry["index"] == i
        assert isinstance(entry["layout"], str)
        assert entry["layout"].strip()
        assert entry["title"] == ["A", "B", "C"][i]
        assert entry["shape_count"] == len(prs.slides[i].shapes)


def test_pptx_list_slides_empty_deck(tmp_workdir: Path) -> None:
    """VAL-PPTX-011: empty deck -> []."""
    out = tmp_workdir / "empty.pptx"
    prs = Presentation()
    prs.save(str(out))
    result = pptx_list_slides(path=str(out))
    assert result == []


def test_pptx_list_slides_missing_file(tmp_workdir: Path) -> None:
    """VAL-PPTX-012: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.pptx"
    with pytest.raises(OfficeMCPError) as exc:
        pptx_list_slides(path=str(out))
    assert exc.value.code == ERR_FILE_NOT_FOUND


def test_pptx_list_slides_wrong_extension(tmp_workdir: Path) -> None:
    """VAL-PPTX-013: wrong extension -> ERR_UNSUPPORTED_FMT."""
    out = tmp_workdir / "report.xlsx"
    out.write_bytes(b"fake xlsx content")
    with pytest.raises(OfficeMCPError) as exc:
        pptx_list_slides(path=str(out))
    assert exc.value.code == ERR_UNSUPPORTED_FMT


# ---------------------------------------------------------------------------
# VAL-PPTX-014..017 — pptx_read_slide
# ---------------------------------------------------------------------------


def _add_textbox(slide, text: str):
    """Add a plain text box with ``text`` to ``slide`` and return the shape."""
    from pptx.util import Inches

    tb = slide.shapes.add_textbox(
        Inches(1), Inches(1), Inches(2), Inches(0.5)
    )
    tb.text_frame.text = text
    return tb


def test_pptx_read_slide_returns_title_and_shapes(tmp_workdir: Path) -> None:
    """VAL-PPTX-014: slide with title + textbox -> title, shapes list with type/name/text."""
    out = tmp_workdir / "read.pptx"
    pptx_create_presentation(path=str(out), title="Hello")
    # Append a second slide with title "World" and a textbox "extra"
    pptx_add_slide(path=str(out), layout_index=1, title="World")
    prs = Presentation(out)
    _add_textbox(prs.slides[1], "extra")
    prs.save(str(out))

    result = pptx_read_slide(path=str(out), index=1)
    assert result["index"] == 1
    # Layout name matches the one reported by list_slides
    listing = pptx_list_slides(path=str(out))
    assert result["layout"] == listing[1]["layout"]
    assert result["title"] == "World"
    assert isinstance(result["shapes"], list)
    # Find the textbox shape; it has type/name/text fields
    tb_shape = next(
        (s for s in result["shapes"] if s.get("text") == "extra"),
        None,
    )
    assert tb_shape is not None
    assert "type" in tb_shape
    assert "name" in tb_shape
    assert isinstance(tb_shape["name"], str)
    assert tb_shape["name"].strip()


def test_pptx_read_slide_zero_index(tmp_workdir: Path) -> None:
    """VAL-PPTX-015: index=0 returns the first slide."""
    out = _build_3_slide_deck(tmp_workdir, ["A", "B", "C"])
    result = pptx_read_slide(path=str(out), index=0)
    assert result["index"] == 0
    assert result["title"] == "A"


def test_pptx_read_slide_out_of_range(tmp_workdir: Path) -> None:
    """VAL-PPTX-016: index >= slide_count -> ERR_INVALID_PARAMS."""
    out = pptx_create_presentation_helper(tmp_workdir, 1, title="Only")
    with pytest.raises(OfficeMCPError) as exc:
        pptx_read_slide(path=str(out), index=99)
    assert exc.value.code == ERR_INVALID_PARAMS
    # Message references the bad index
    msg = exc.value.message.lower()
    assert "index" in msg or "range" in msg


def test_pptx_read_slide_missing_file(tmp_workdir: Path) -> None:
    """VAL-PPTX-017: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.pptx"
    with pytest.raises(OfficeMCPError) as exc:
        pptx_read_slide(path=str(out), index=0)
    assert exc.value.code == ERR_FILE_NOT_FOUND


# ---------------------------------------------------------------------------
# VAL-PPTX-018..022 — pptx_add_slide
# ---------------------------------------------------------------------------


def pptx_create_presentation_helper(
    tmp: Path, slide_count: int, title: str | None = None
) -> Path:
    """Build a deck with ``slide_count`` slides. Used by helper tests below."""
    if slide_count == 0:
        out = tmp / "helper.pptx"
        prs = Presentation()
        prs.save(str(out))
        return out
    if title is None:
        title = "S0"
    out = tmp / "helper.pptx"
    pptx_create_presentation(path=str(out), title=title)
    for i in range(1, slide_count):
        pptx_add_slide(path=str(out), layout_index=1, title=f"S{i}")
    return out


def test_pptx_add_slide_appends_and_returns_index(tmp_workdir: Path) -> None:
    """VAL-PPTX-018: append to 2-slide deck -> result index=2, count=3."""
    out = tmp_workdir / "append.pptx"
    pptx_create_presentation(path=str(out), title="S0")
    pptx_add_slide(path=str(out), layout_index=1, title="S1")
    result = pptx_add_slide(path=str(out), layout_index=1)
    assert result["index"] == 2
    prs = Presentation(out)
    assert len(prs.slides) == 3


def test_pptx_add_slide_honors_layout_index(tmp_workdir: Path) -> None:
    """VAL-PPTX-019: layout_index=0 -> new slide's layout == 'Title Slide'."""
    out = tmp_workdir / "layout.pptx"
    pptx_create_presentation(path=str(out), title="S0")
    result = pptx_add_slide(path=str(out), layout_index=0, title="S1")
    assert result["index"] == 1
    prs = Presentation(out)
    new_slide = prs.slides[1]
    assert new_slide.slide_layout.name == "Title Slide"
    # Title placeholder holds the supplied title
    assert new_slide.shapes.title.text == "S1"


def test_pptx_add_slide_out_of_range_layout(tmp_workdir: Path) -> None:
    """VAL-PPTX-020: layout_index=999 -> ERR_INVALID_PARAMS, file unchanged."""
    out = pptx_create_presentation_helper(tmp_workdir, 2)
    sha_before = hashlib.sha256(out.read_bytes()).hexdigest()
    with pytest.raises(OfficeMCPError) as exc:
        pptx_add_slide(path=str(out), layout_index=999)
    assert exc.value.code == ERR_INVALID_PARAMS
    # File state pre/post identical
    assert hashlib.sha256(out.read_bytes()).hexdigest() == sha_before
    prs = Presentation(out)
    assert len(prs.slides) == 2


def test_pptx_add_slide_title_populates_placeholder(tmp_workdir: Path) -> None:
    """VAL-PPTX-021: title='Q2 Plan' on layout_index=1 -> shapes.title.text == 'Q2 Plan'."""
    out = tmp_workdir / "title_arg.pptx"
    pptx_create_presentation(path=str(out), title="S0")
    pptx_add_slide(path=str(out), layout_index=1, title="Q2 Plan")
    prs = Presentation(out)
    assert prs.slides[1].shapes.title.text == "Q2 Plan"


def test_pptx_add_slide_missing_file(tmp_workdir: Path) -> None:
    """VAL-PPTX-022: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.pptx"
    with pytest.raises(OfficeMCPError) as exc:
        pptx_add_slide(path=str(out), layout_index=1, title="X")
    assert exc.value.code == ERR_FILE_NOT_FOUND


# ---------------------------------------------------------------------------
# VAL-PPTX-023..026 — pptx_delete_slide
# ---------------------------------------------------------------------------


def test_pptx_delete_slide_middle_shifts(tmp_workdir: Path) -> None:
    """VAL-PPTX-023: delete index=1 on 3-slide deck -> ['A', 'C']."""
    out = _build_3_slide_deck(tmp_workdir, ["A", "B", "C"])
    result = pptx_delete_slide(path=str(out), index=1)
    assert result == {"ok": True}
    listed = pptx_list_slides(path=str(out))
    assert [e["title"] for e in listed] == ["A", "C"]


def test_pptx_delete_slide_refuses_last(tmp_workdir: Path) -> None:
    """VAL-PPTX-024: 1-slide deck -> ERR_INVALID_PARAMS, deck unchanged."""
    out = pptx_create_presentation_helper(tmp_workdir, 1, title="Only")
    with pytest.raises(OfficeMCPError) as exc:
        pptx_delete_slide(path=str(out), index=0)
    assert exc.value.code == ERR_INVALID_PARAMS
    # Deck still has 1 slide
    prs = Presentation(out)
    assert len(prs.slides) == 1
    assert prs.slides[0].shapes.title.text == "Only"


def test_pptx_delete_slide_out_of_range(tmp_workdir: Path) -> None:
    """VAL-PPTX-025: index=99 on 3-slide deck -> ERR_INVALID_PARAMS."""
    out = _build_3_slide_deck(tmp_workdir, ["A", "B", "C"])
    with pytest.raises(OfficeMCPError) as exc:
        pptx_delete_slide(path=str(out), index=99)
    assert exc.value.code == ERR_INVALID_PARAMS
    prs = Presentation(out)
    assert len(prs.slides) == 3


def test_pptx_delete_slide_zero_index(tmp_workdir: Path) -> None:
    """VAL-PPTX-026: delete index=0 on 3-slide deck -> ['B', 'C']."""
    out = _build_3_slide_deck(tmp_workdir, ["A", "B", "C"])
    result = pptx_delete_slide(path=str(out), index=0)
    assert result == {"ok": True}
    prs = Presentation(out)
    assert len(prs.slides) == 2
    # What was at index 1 ("B") is now at index 0
    assert prs.slides[0].shapes.title.text == "B"
    assert prs.slides[1].shapes.title.text == "C"


# ---------------------------------------------------------------------------
# VAL-PPTX-027..030 — pptx_reorder_slides
# ---------------------------------------------------------------------------


def test_pptx_reorder_moves_not_swaps(tmp_workdir: Path) -> None:
    """VAL-PPTX-027: from=0 to=2 on [A,B,C] -> [B,C,A] (move, not swap)."""
    out = _build_3_slide_deck(tmp_workdir, ["A", "B", "C"])
    result = pptx_reorder_slides(path=str(out), from_index=0, to_index=2)
    assert result == {"ok": True}
    listed = pptx_list_slides(path=str(out))
    assert [e["title"] for e in listed] == ["B", "C", "A"]


def test_pptx_reorder_same_index_is_noop(tmp_workdir: Path) -> None:
    """VAL-PPTX-028: from=1 to=1 -> unchanged."""
    out = _build_3_slide_deck(tmp_workdir, ["A", "B", "C"])
    result = pptx_reorder_slides(path=str(out), from_index=1, to_index=1)
    assert result == {"ok": True}
    listed = pptx_list_slides(path=str(out))
    assert [e["title"] for e in listed] == ["A", "B", "C"]


def test_pptx_reorder_out_of_range(tmp_workdir: Path) -> None:
    """VAL-PPTX-029: from=5 on 3-slide deck -> ERR_INVALID_PARAMS, unchanged."""
    out = _build_3_slide_deck(tmp_workdir, ["A", "B", "C"])
    with pytest.raises(OfficeMCPError) as exc:
        pptx_reorder_slides(path=str(out), from_index=5, to_index=0)
    assert exc.value.code == ERR_INVALID_PARAMS
    listed = pptx_list_slides(path=str(out))
    assert [e["title"] for e in listed] == ["A", "B", "C"]


def test_pptx_reorder_to_index_zero(tmp_workdir: Path) -> None:
    """VAL-PPTX-030: from=2 to=0 on [A,B,C] -> [C,A,B]."""
    out = _build_3_slide_deck(tmp_workdir, ["A", "B", "C"])
    result = pptx_reorder_slides(path=str(out), from_index=2, to_index=0)
    assert result == {"ok": True}
    listed = pptx_list_slides(path=str(out))
    assert [e["title"] for e in listed] == ["C", "A", "B"]


# ---------------------------------------------------------------------------
# Cross-tool / registration sanity
# ---------------------------------------------------------------------------


def test_all_seven_pptx_tools_registered() -> None:
    """All 7 pptx_* tools are registered on the FastMCP singleton."""
    expected = {
        "pptx_create_presentation",
        "pptx_get_info",
        "pptx_list_slides",
        "pptx_read_slide",
        "pptx_add_slide",
        "pptx_delete_slide",
        "pptx_reorder_slides",
    }
    registered = set(mcp._tool_manager._tools)
    missing = expected - registered
    assert not missing, f"Missing pptx tools: {missing}"
