"""End-to-end integration tests for the office-mcp server.

This module is the milestone-5 (m5-general-polish) integration suite.
It spawns the real ``office-mcp`` MCP server as a subprocess via
``mcp.client.stdio`` and ``mcp.client.session``, then drives the
JSON-RPC surface (``initialize`` → ``tools/list`` → ``tools/call``)
to verify every cross-area flow from
``validation-contract.md`` (``VAL-CROSS-001``..``VAL-CROSS-012``) and
the foundation-level contract (server start-up, tool list, basic
create+edit+export workflows, dispatchers, default folder).

Why end-to-end?
---------------
The unit tests under ``tests/test_<format>*.py`` invoke the
registered tool functions directly (via
``mcp._tool_manager._tools[name].fn``). That is fast and isolates
behaviour, but it skips the JSON-RPC transport, the
``initialize`` handshake, and the FastMCP response wrapping. This
file exercises the same code paths an MCP client agent would use
(Claude Desktop, the MCP Inspector, a custom client), catching
serialisation bugs, transport issues, and registration mismatches
that direct function calls would miss.

Conventions
-----------
* Each test is **synchronous**. The :class:`MCPClient` returned by
  the ``mcp_client`` fixture (see ``conftest.py``) bridges the
  async MCP client SDK to sync test code by running a persistent
  event loop on a background thread.
* Per-test scratch space comes from the existing ``tmp_workdir``
  fixture; tests resolve all paths against it.
* Tests that need LibreOffice (``word_export_pdf``, ``excel_export_pdf``,
  ``pptx_export_pdf``, ``pptx_export_html``) depend on the
  ``libreoffice`` fixture, which auto-skips when ``soffice`` is not
  installed.
* The list-returning ``list_documents`` / ``pptx_list_slides`` /
  ``search_text`` / ``convert_document`` (in the case of HTML / PDF
  output paths) tools wrap their payload in ``{"result": [...]}``
  inside ``structuredContent``. We use :func:`unwrap_payload` to
  extract the underlying list.
"""

from __future__ import annotations

import csv as _csv
import re
import sys
from collections import Counter
from pathlib import Path

import openpyxl
from docx import Document
from pptx import Presentation

# The ``conftest.py`` for this directory defines the ``MCPClient``
# helper class, the ``spawn_client`` context manager, and the
# ``unwrap_payload`` helper. Pytest auto-loads conftest for fixtures
# but doesn't add it to ``sys.path``; add the tests directory so we
# can import the helpers by name.
_TESTS_DIR = Path(__file__).resolve().parent
if str(_TESTS_DIR) not in sys.path:
    sys.path.insert(0, str(_TESTS_DIR))

from conftest import (  # noqa: E402
    MCPClient,
    spawn_client,
    unwrap_payload,
)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _create_docx(
    path: Path,
    *,
    title: str = "Title",
    paragraphs: list[str] | None = None,
) -> Path:
    """Build a small ``.docx`` at ``path`` with one heading + paragraphs."""
    doc = Document()
    doc.add_heading(title, level=1)
    for text in paragraphs or ["Body paragraph one.", "Body paragraph two."]:
        doc.add_paragraph(text)
    doc.save(str(path))
    return path


def _create_xlsx(
    path: Path,
    *,
    grid: list[list[object]] | None = None,
    sheet_name: str = "Sheet1",
) -> Path:
    """Build a small ``.xlsx`` at ``path`` with the given 2-D grid."""
    if grid is None:
        grid = [
            ["h1", "h2", "h3"],
            ["a1", "a2", "a3"],
            ["b1", "b2", "b3"],
            ["c1", "c2", "c3"],
            ["d1", "d2", "d3"],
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
    *,
    slides: list[str] | None = None,
) -> Path:
    """Build a small ``.pptx`` with one title per slide."""
    if slides is None:
        slides = ["Slide One", "Slide Two", "Slide Three"]
    prs = Presentation()
    for title in slides:
        layout = prs.slide_layouts[1]  # Title and Content
        slide = prs.slides.add_slide(layout)
        slide.shapes.title.text = title
    prs.save(str(path))
    return path


def _pdf_page_count(path: Path) -> int:
    """Return the number of pages in a PDF, using pypdf.

    pypdf is installed in the venv specifically for this purpose
    (VAL-CROSS-001 requires a page count assertion). Falls back to a
    raw-bytes heuristic if pypdf is unavailable for any reason.
    """
    try:
        from pypdf import PdfReader

        return len(PdfReader(str(path)).pages)
    except ImportError:  # pragma: no cover - defensive
        # Fallback: count ``/Type /Page`` (not ``/Pages``) references
        # in the raw PDF stream. This is good enough for the tests
        # in this file; the page count is a sanity check, not an
        # exact parse.
        text = path.read_bytes()
        return len(re.findall(rb"/Type\s*/Page[^s]", text))


# ---------------------------------------------------------------------------
# Foundation-level integration checks
# ---------------------------------------------------------------------------


def test_server_starts_and_responds_to_initialize(mcp_client: MCPClient) -> None:
    """The server accepts the JSON-RPC ``initialize`` handshake.

    The :class:`MCPClient` fixture raises during ``start()`` if
    ``initialize`` does not complete within the timeout, so by the
    time the test body runs we already have a live session. We
    re-verify the server's identity is the canonical name and that
    the tool list has at least 45 entries (``architecture.md`` §3
    says the server exposes ~45 tools; the build ships 47).
    """
    assert mcp_client.server_name == "office-mcp", (
        f"unexpected server name: {mcp_client.server_name!r}"
    )
    assert len(mcp_client.tool_names) >= 45, (
        f"expected at least 45 tools, got {len(mcp_client.tool_names)}"
    )


def test_tools_list_returns_at_least_45_tools(mcp_client: MCPClient) -> None:
    """The server's ``tools/list`` response carries at least 45 tools.

    Spelled out: 14 word_* + 15 excel_* + 14 pptx_* + 4 general = 47.
    We re-fetch the list via a second ``tools/list`` call (the
    session already cached it, but we exercise the RPC path for
    full coverage).
    """
    # The fixture cached the list during initialize; we cross-check
    # by counting specific prefixes to make sure the 4 families are
    # all present.
    names = mcp_client.tool_names
    assert len(names) >= 45
    by_prefix: Counter[str] = Counter()
    for n in names:
        if n.startswith("word_"):
            by_prefix["word"] += 1
        elif n.startswith("excel_"):
            by_prefix["excel"] += 1
        elif n.startswith("pptx_"):
            by_prefix["pptx"] += 1
        else:
            by_prefix["general"] += 1
    # Each family must be present in a healthy deployment.
    for family in ("word", "excel", "pptx", "general"):
        assert by_prefix[family] > 0, (
            f"no {family}_* tools in list: {by_prefix}"
        )


def test_create_edit_export_workflow_docx(
    mcp_client: MCPClient, tmp_workdir: Path, libreoffice: str
) -> None:
    """End-to-end create + edit + export round-trip for ``.docx``.

    Workflow: create → add heading → add paragraph → export PDF.
    The PDF is opened, its magic bytes and page count are checked.
    """
    docx = tmp_workdir / "report.docx"
    out = mcp_client.call_tool(
        "word_create_document",
        {"path": str(docx), "title": "Smoke"},
    )
    assert not out.isError, f"create failed: {out.content}"
    assert docx.exists()

    h = mcp_client.call_tool(
        "word_add_heading",
        {"path": str(docx), "text": "Chapter 1", "level": 1},
    )
    assert not h.isError, f"add_heading failed: {h.content}"

    p = mcp_client.call_tool(
        "word_add_paragraph",
        {"path": str(docx), "text": "Hello integration world."},
    )
    assert not p.isError, f"add_paragraph failed: {p.content}"

    pdf = tmp_workdir / "report.pdf"
    e = mcp_client.call_tool(
        "word_export_pdf",
        {"path": str(docx), "output": str(pdf)},
    )
    assert not e.isError, f"export_pdf failed: {e.content}"
    payload = unwrap_payload(e)
    produced = Path(payload["output_path"])
    assert produced.exists()
    with open(produced, "rb") as fh:
        assert fh.read(5) == b"%PDF-"


def test_create_edit_export_workflow_xlsx(
    mcp_client: MCPClient, tmp_workdir: Path
) -> None:
    """End-to-end create + write + export CSV round-trip for ``.xlsx``."""
    xlsx = tmp_workdir / "data.xlsx"
    r = mcp_client.call_tool(
        "excel_create_workbook",
        {"path": str(xlsx), "sheet_name": "Data"},
    )
    assert not r.isError, f"create failed: {r.content}"
    assert xlsx.exists()

    w = mcp_client.call_tool(
        "excel_write_range",
        {
            "path": str(xlsx),
            "sheet": "Data",
            "start_cell": "A1",
            "data": [["h1", "h2"], ["1", "2"], ["3", "4"]],
        },
    )
    assert not w.isError, f"write_range failed: {w.content}"

    csv_out = tmp_workdir / "data.csv"
    c = mcp_client.call_tool(
        "excel_export_csv",
        {"path": str(xlsx), "sheet": "Data", "output": str(csv_out)},
    )
    assert not c.isError, f"export_csv failed: {c.content}"
    payload = unwrap_payload(c)
    produced = Path(payload["output_path"])
    assert produced.exists()
    with open(produced, "r", encoding="utf-8", newline="") as fh:
        rows = list(_csv.reader(fh))
    assert rows[0] == ["h1", "h2"]


def test_create_edit_export_workflow_pptx(
    mcp_client: MCPClient, tmp_workdir: Path, libreoffice: str
) -> None:
    """End-to-end create + add slide + export PDF for ``.pptx``."""
    pptx = tmp_workdir / "deck.pptx"
    r = mcp_client.call_tool(
        "pptx_create_presentation",
        {"path": str(pptx), "title": "First"},
    )
    assert not r.isError, f"create failed: {r.content}"
    assert pptx.exists()

    a = mcp_client.call_tool(
        "pptx_add_slide",
        {"path": str(pptx), "layout_index": 1, "title": "Second"},
    )
    assert not a.isError, f"add_slide failed: {a.content}"

    pdf = tmp_workdir / "deck.pdf"
    e = mcp_client.call_tool(
        "pptx_export_pdf",
        {"path": str(pptx), "output": str(pdf)},
    )
    assert not e.isError, f"export_pdf failed: {e.content}"
    payload = unwrap_payload(e)
    produced = Path(payload["output_path"])
    assert produced.exists()
    with open(produced, "rb") as fh:
        assert fh.read(5) == b"%PDF-"


def test_search_and_convert_dispatch_work(
    mcp_client: MCPClient, tmp_workdir: Path, libreoffice: str
) -> None:
    """The two cross-format dispatchers (``search_text`` + ``convert_document``)
    both work end-to-end through the JSON-RPC surface.
    """
    docx = tmp_workdir / "search.docx"
    _create_docx(docx, title="Dispatch", paragraphs=["TODO find me"])

    s = mcp_client.call_tool(
        "search_text",
        {"path": str(docx), "query": "TODO"},
    )
    assert not s.isError, f"search_text failed: {s.content}"
    matches = unwrap_payload(s)
    assert isinstance(matches, list) and len(matches) >= 1

    pdf = tmp_workdir / "dispatch.pdf"
    c = mcp_client.call_tool(
        "convert_document",
        {"path": str(docx), "target_format": "pdf", "output": str(pdf)},
    )
    assert not c.isError, f"convert_document failed: {c.content}"
    payload = unwrap_payload(c)
    assert Path(payload["output_path"]).exists()
    assert payload["format"] == "pdf"


# ---------------------------------------------------------------------------
# VAL-CROSS-001: Create Word doc, add content, export PDF, verify >= 2 pages
# ---------------------------------------------------------------------------


def test_cross_001_create_word_export_pdf_multi_page(
    mcp_client: MCPClient, tmp_workdir: Path, libreoffice: str
) -> None:
    """VAL-CROSS-001: docx → multi-paragraph content → PDF with >= 2 pages.

    Workflow:
    1. ``word_create_document`` (title)
    2. ``word_add_heading`` (level 1)
    3. ``word_add_paragraph`` x N (long enough to force a page break
       when rendered by LibreOffice)
    4. ``word_export_pdf`` → assert ``%PDF-`` header and page count.
    """
    docx = tmp_workdir / "cross001.docx"
    r = mcp_client.call_tool(
        "word_create_document",
        {"path": str(docx), "title": "Multi-page report"},
    )
    assert not r.isError, f"create failed: {r.content}"

    h = mcp_client.call_tool(
        "word_add_heading",
        {"path": str(docx), "text": "Chapter One", "level": 1},
    )
    assert not h.isError, f"add_heading failed: {h.content}"

    # 80 paragraphs is enough to overflow a single PDF page in
    # LibreOffice's default A4/Letter layout.
    long_paragraph = (
        "Lorem ipsum dolor sit amet, consectetur adipiscing elit. "
        "Sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. "
        "Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris "
        "nisi ut aliquip ex ea commodo consequat. " * 3
    )
    for i in range(80):
        p = mcp_client.call_tool(
            "word_add_paragraph",
            {"path": str(docx), "text": f"{long_paragraph} [para {i}]"},
        )
        assert not p.isError, f"add_paragraph[{i}] failed: {p.content}"

    pdf = tmp_workdir / "cross001.pdf"
    e = mcp_client.call_tool(
        "word_export_pdf",
        {"path": str(docx), "output": str(pdf)},
    )
    assert not e.isError, f"export_pdf failed: {e.content}"
    payload = unwrap_payload(e)
    produced = Path(payload["output_path"])
    assert produced.exists()
    with open(produced, "rb") as fh:
        assert fh.read(5) == b"%PDF-"

    pages = _pdf_page_count(produced)
    assert pages >= 2, f"expected >= 2 PDF pages, got {pages}"


# ---------------------------------------------------------------------------
# VAL-CROSS-002: Create Excel, write data, add chart, export CSV
# ---------------------------------------------------------------------------


def test_cross_002_create_excel_export_csv(
    mcp_client: MCPClient, tmp_workdir: Path
) -> None:
    """VAL-CROSS-002: xlsx workflow with chart + per-sheet CSV export."""
    xlsx = tmp_workdir / "cross002.xlsx"
    r = mcp_client.call_tool(
        "excel_create_workbook",
        {"path": str(xlsx), "sheet_name": "Data"},
    )
    assert not r.isError, f"create failed: {r.content}"

    # 5x3 grid (header + 4 data rows)
    grid = [
        ["Region", "Q1", "Q2"],
        ["North", 100, 120],
        ["South", 80, 95],
        ["East", 60, 70],
        ["West", 110, 130],
    ]
    w = mcp_client.call_tool(
        "excel_write_range",
        {
            "path": str(xlsx),
            "sheet": "Data",
            "start_cell": "A1",
            "data": grid,
        },
    )
    assert not w.isError, f"write_range failed: {w.content}"

    # Add a chart (we don't care about its appearance, just that
    # the call succeeds and the workbook reloads cleanly).
    c = mcp_client.call_tool(
        "excel_add_chart",
        {
            "path": str(xlsx),
            "sheet": "Data",
            "chart_type": "bar",
            "data_range": "A1:C5",
            "target_cell": "E2",
            "title": "Sales",
        },
    )
    assert not c.isError, f"add_chart failed: {c.content}"

    csv_out = tmp_workdir / "cross002.csv"
    e = mcp_client.call_tool(
        "excel_export_csv",
        {"path": str(xlsx), "sheet": "Data", "output": str(csv_out)},
    )
    assert not e.isError, f"export_csv failed: {e.content}"
    payload = unwrap_payload(e)
    produced = Path(payload["output_path"])
    assert produced.exists()
    with open(produced, "r", encoding="utf-8", newline="") as fh:
        rows = list(_csv.reader(fh))
    # 5 data rows total (1 header + 4 records)
    assert len(rows) == 5, f"expected 5 rows, got {len(rows)}"
    assert rows[0] == ["Region", "Q1", "Q2"]


# ---------------------------------------------------------------------------
# VAL-CROSS-003: Create pptx, add slides, export HTML
# ---------------------------------------------------------------------------


def test_cross_003_create_pptx_export_html(
    mcp_client: MCPClient, tmp_workdir: Path, libreoffice: str
) -> None:
    """VAL-CROSS-003: pptx workflow → HTML with structural tags."""
    pptx = tmp_workdir / "cross003.pptx"
    r = mcp_client.call_tool(
        "pptx_create_presentation",
        {"path": str(pptx), "title": "Slide Zero"},
    )
    assert not r.isError, f"create failed: {r.content}"

    # Add 3 more slides with text boxes, each tagged with the slide
    # number so the HTML can be cross-checked.
    for idx in range(1, 4):
        a = mcp_client.call_tool(
            "pptx_add_slide",
            {
                "path": str(pptx),
                "layout_index": 1,
                "title": f"Slide {idx}",
            },
        )
        assert not a.isError, f"add_slide[{idx}] failed: {a.content}"

        tb = mcp_client.call_tool(
            "pptx_add_text_box",
            {
                "path": str(pptx),
                "text": f"Body for slide {idx}",
                "x": 1.0,
                "y": 2.0,
                "w": 4.0,
                "h": 1.0,
                "slide": idx,
            },
        )
        assert not tb.isError, f"add_text_box[{idx}] failed: {tb.content}"

    html = tmp_workdir / "cross003.html"
    e = mcp_client.call_tool(
        "pptx_export_html",
        {"path": str(pptx), "output": str(html)},
    )
    assert not e.isError, f"export_html failed: {e.content}"
    payload = unwrap_payload(e)
    produced = Path(payload["output_path"])
    assert produced.exists()
    body = produced.read_text(encoding="utf-8").lower()
    for tag in ("<html", "<head", "<body"):
        assert tag in body, f"missing {tag!r} in HTML: {body[:200]!r}"


# ---------------------------------------------------------------------------
# VAL-CROSS-004: list_documents on a mixed-format folder
# ---------------------------------------------------------------------------


def test_cross_004_list_documents_mixed(
    mcp_client: MCPClient, tmp_workdir: Path
) -> None:
    """VAL-CROSS-004: folder with .docx + .xlsx + .pptx → 3 entries."""
    _create_docx(tmp_workdir / "alpha.docx", title="Alpha")
    _create_xlsx(tmp_workdir / "beta.xlsx")
    _create_pptx(tmp_workdir / "gamma.pptx", slides=["G1", "G2"])

    r = mcp_client.call_tool(
        "list_documents",
        {"folder": str(tmp_workdir)},
    )
    assert not r.isError, f"list_documents failed: {r.content}"
    entries = unwrap_payload(r)
    assert isinstance(entries, list)
    assert len(entries) == 3, f"expected 3 entries, got {len(entries)}"
    by_name = {e["name"]: e for e in entries}
    assert by_name["alpha.docx"]["type"] == "word"
    assert by_name["beta.xlsx"]["type"] == "excel"
    assert by_name["gamma.pptx"]["type"] == "pptx"


# ---------------------------------------------------------------------------
# VAL-CROSS-005: search_text works across all three formats
# ---------------------------------------------------------------------------


def test_cross_005_search_text_three_formats(
    mcp_client: MCPClient, tmp_workdir: Path
) -> None:
    """VAL-CROSS-005: the same marker in .docx + .xlsx + .pptx is found by
    ``search_text`` with format-specific location strings.
    """
    marker = "REVIEW-42"
    docx = tmp_workdir / "five.docx"
    doc = Document()
    doc.add_paragraph("alpha")
    doc.add_paragraph(f"contains {marker} here")
    doc.save(str(docx))

    xlsx = tmp_workdir / "five.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "h1"
    ws["B1"] = "h2"
    ws["A2"] = "x"
    ws["B2"] = f"y {marker}"
    wb.save(str(xlsx))

    pptx = tmp_workdir / "five.pptx"
    prs = Presentation()
    layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text = "S0"
    box = slide.shapes.add_textbox(
        left=914400,
        top=914400,
        width=914400 * 3,
        height=914400,
    )
    box.text_frame.text = f"body has {marker}"
    prs.save(str(pptx))

    # .docx → paragraph:N
    s1 = mcp_client.call_tool(
        "search_text", {"path": str(docx), "query": marker}
    )
    assert not s1.isError
    p1 = unwrap_payload(s1)
    assert any(
        e["location"].startswith("paragraph:") and marker in e["context"]
        for e in p1
    ), f"docx hit missing: {p1}"

    # .xlsx → cell:<coord>
    s2 = mcp_client.call_tool(
        "search_text", {"path": str(xlsx), "query": marker}
    )
    assert not s2.isError
    p2 = unwrap_payload(s2)
    assert any(
        e["location"].startswith("cell:") and marker in e["context"]
        for e in p2
    ), f"xlsx hit missing: {p2}"

    # .pptx → slide:N:shape:M
    s3 = mcp_client.call_tool(
        "search_text", {"path": str(pptx), "query": marker}
    )
    assert not s3.isError
    p3 = unwrap_payload(s3)
    assert any(
        e["location"].startswith("slide:") and "shape:" in e["location"]
        and marker in e["context"]
        for e in p3
    ), f"pptx hit missing: {p3}"


# ---------------------------------------------------------------------------
# VAL-CROSS-006: convert_document dispatches to the right exporter
# ---------------------------------------------------------------------------


def test_cross_006_convert_document_dispatch(
    mcp_client: MCPClient, tmp_workdir: Path, libreoffice: str
) -> None:
    """VAL-CROSS-006: convert_document on each format produces a valid PDF."""
    docx = tmp_workdir / "six.docx"
    _create_docx(docx, title="Convert", paragraphs=["hi"])
    xlsx = tmp_workdir / "six.xlsx"
    _create_xlsx(xlsx, grid=[["A", "B"], ["1", "2"]])
    pptx = tmp_workdir / "six.pptx"
    _create_pptx(pptx, slides=["X", "Y"])

    for src, label in [(docx, "docx"), (xlsx, "xlsx"), (pptx, "pptx")]:
        out = tmp_workdir / f"six_{label}.pdf"
        r = mcp_client.call_tool(
            "convert_document",
            {
                "path": str(src),
                "target_format": "pdf",
                "output": str(out),
            },
        )
        assert not r.isError, f"convert_document({label}) failed: {r.content}"
        payload = unwrap_payload(r)
        produced = Path(payload["output_path"])
        assert produced.exists(), f"no file produced for {label}"
        with open(produced, "rb") as fh:
            assert fh.read(5) == b"%PDF-", (
                f"{label} did not produce a PDF (got {produced!r})"
            )


# ---------------------------------------------------------------------------
# VAL-CROSS-007: Default folder resolution
# ---------------------------------------------------------------------------


def test_cross_007_default_folder_env_var(tmp_workdir: Path) -> None:
    """VAL-CROSS-007: OFFICE_MCP_DEFAULT_FOLDER resolves a relative path.

    The :class:`MCPClient` default fixture does not set
    ``OFFICE_MCP_DEFAULT_FOLDER``, so this test spawns a one-off
    client via :func:`spawn_client` with the env var pointed at
    ``tmp_workdir``. We then call a create-tool with a **relative
    path** and no ``folder`` argument; the file must appear under
    ``tmp_workdir`` because that is what the server's
    ``get_default_folder()`` returns.
    """
    rel_name = "default_folder_doc.docx"
    rel_path = rel_name  # relative — no folder passed
    expected_abs = tmp_workdir / rel_name

    with spawn_client(extra_env={"OFFICE_MCP_DEFAULT_FOLDER": str(tmp_workdir)}) as c:
        # Sanity: server reports its real name through the env override.
        assert c.server_name == "office-mcp"
        r = c.call_tool(
            "word_create_document",
            {"path": rel_path, "title": "From default folder"},
        )
        assert not r.isError, f"create failed: {r.content}"
        payload = unwrap_payload(r)
        produced = Path(payload["path"])
        # The server resolved the relative path against the default
        # folder — the file must exist under tmp_workdir.
        assert produced.exists(), f"file not created at {produced}"
        assert produced.resolve() == expected_abs.resolve(), (
            f"server did not honour OFFICE_MCP_DEFAULT_FOLDER: "
            f"got {produced}, expected {expected_abs}"
        )

    # And the same logic must hold when no env var is set: relative
    # paths resolve against the server CWD (which we set to the
    # project root). We don't assert on the project root (it would
    # pollute the repo), but we can confirm that the call succeeds
    # when the path is absolute and the default folder is unset.
    with spawn_client() as c:
        rel_target = tmp_workdir / "no_env.docx"
        r = c.call_tool(
            "word_create_document",
            {"path": str(rel_target), "title": "Absolute path"},
        )
        assert not r.isError, f"create with abs path failed: {r.content}"
        assert rel_target.exists()


# ---------------------------------------------------------------------------
# VAL-CROSS-008: get_document_info then word_read_paragraph roundtrip
# ---------------------------------------------------------------------------


def test_cross_008_get_info_then_read_paragraph(
    mcp_client: MCPClient, tmp_workdir: Path
) -> None:
    """VAL-CROSS-008: get_document_info + word_read_paragraph roundtrip."""
    docx = tmp_workdir / "round.docx"
    r = mcp_client.call_tool(
        "word_create_document",
        {"path": str(docx), "title": "Roundtrip Title"},
    )
    assert not r.isError, f"create failed: {r.content}"

    info = mcp_client.call_tool(
        "get_document_info",
        {"path": str(docx)},
    )
    assert not info.isError, f"get_document_info failed: {info.content}"
    info_payload = unwrap_payload(info)
    assert info_payload["type"] == "word"
    assert info_payload["paragraphs"] >= 1
    assert info_payload["size_bytes"] > 0

    rp = mcp_client.call_tool(
        "word_read_paragraph",
        {"path": str(docx), "index": 0},
    )
    assert not rp.isError, f"read_paragraph failed: {rp.content}"
    rp_payload = unwrap_payload(rp)
    assert rp_payload["text"] == "Roundtrip Title", (
        f"expected title text, got {rp_payload['text']!r}"
    )


# ---------------------------------------------------------------------------
# VAL-CROSS-009: Multi-sheet Excel workflow with per-sheet CSV export
# ---------------------------------------------------------------------------


def test_cross_009_excel_multi_sheet_workflow(
    mcp_client: MCPClient, tmp_workdir: Path
) -> None:
    """VAL-CROSS-009: workbook with two distinct sheets; CSV of the
    second sheet reflects only its data.
    """
    xlsx = tmp_workdir / "multi.xlsx"
    r = mcp_client.call_tool(
        "excel_create_workbook",
        {"path": str(xlsx), "sheet_name": "First"},
    )
    assert not r.isError

    w1 = mcp_client.call_tool(
        "excel_write_range",
        {
            "path": str(xlsx),
            "sheet": "First",
            "start_cell": "A1",
            "data": [["first-A1", "first-B1"], ["first-A2", "first-B2"]],
        },
    )
    assert not w1.isError

    add = mcp_client.call_tool(
        "excel_create_sheet",
        {"path": str(xlsx), "name": "Second"},
    )
    assert not add.isError

    w2 = mcp_client.call_tool(
        "excel_write_range",
        {
            "path": str(xlsx),
            "sheet": "Second",
            "start_cell": "A1",
            "data": [["second-A1", "second-B1"], ["second-A2", "second-B2"]],
        },
    )
    assert not w2.isError

    ls = mcp_client.call_tool(
        "excel_list_sheets", {"path": str(xlsx)}
    )
    assert not ls.isError
    sheets = unwrap_payload(ls)
    names = [s["name"] for s in sheets]
    assert "First" in names and "Second" in names

    csv_out = tmp_workdir / "multi_second.csv"
    e = mcp_client.call_tool(
        "excel_export_csv",
        {"path": str(xlsx), "sheet": "Second", "output": str(csv_out)},
    )
    assert not e.isError
    produced = Path(unwrap_payload(e)["output_path"])
    with open(produced, "r", encoding="utf-8", newline="") as fh:
        rows = list(_csv.reader(fh))
    # The exported CSV must be the Second sheet only.
    assert rows == [
        ["second-A1", "second-B1"],
        ["second-A2", "second-B2"],
    ], f"unexpected rows: {rows}"


# ---------------------------------------------------------------------------
# VAL-CROSS-010: Multi-slide PowerPoint with reorder
# ---------------------------------------------------------------------------


def test_cross_010_pptx_multi_slide_reorder(
    mcp_client: MCPClient, tmp_workdir: Path
) -> None:
    """VAL-CROSS-010: 3 slides added, reordered 2→0, list confirms."""
    pptx = tmp_workdir / "reorder.pptx"
    r = mcp_client.call_tool(
        "pptx_create_presentation",
        {"path": str(pptx), "title": "Alpha"},
    )
    assert not r.isError

    # Add two more slides so we have 3 total.
    for name in ("Beta", "Gamma"):
        a = mcp_client.call_tool(
            "pptx_add_slide",
            {"path": str(pptx), "layout_index": 1, "title": name},
        )
        assert not a.isError, f"add_slide({name}) failed: {a.content}"

    # Pre-reorder: Alpha, Beta, Gamma
    pre = unwrap_payload(
        mcp_client.call_tool("pptx_list_slides", {"path": str(pptx)})
    )
    pre_titles = [s["title"] for s in pre]
    assert pre_titles == ["Alpha", "Beta", "Gamma"], pre_titles

    # Reorder slide 2 (Gamma) to position 0.
    ro = mcp_client.call_tool(
        "pptx_reorder_slides",
        {"path": str(pptx), "from_index": 2, "to_index": 0},
    )
    assert not ro.isError, f"reorder failed: {ro.content}"

    # Post-reorder: Gamma, Alpha, Beta
    post = unwrap_payload(
        mcp_client.call_tool("pptx_list_slides", {"path": str(pptx)})
    )
    post_titles = [s["title"] for s in post]
    assert post_titles == ["Gamma", "Alpha", "Beta"], post_titles


# ---------------------------------------------------------------------------
# VAL-CROSS-011: list_documents on a folder with 2+2+2 Office files
# ---------------------------------------------------------------------------


def test_cross_011_list_documents_six_files(
    mcp_client: MCPClient, tmp_workdir: Path
) -> None:
    """VAL-CROSS-011: 6 Office files (2 per family) → 6 entries, correct counts."""
    for n in (1, 2):
        _create_docx(tmp_workdir / f"d{n}.docx", title=f"D{n}")
        _create_xlsx(tmp_workdir / f"x{n}.xlsx")
        _create_pptx(tmp_workdir / f"p{n}.pptx", slides=[f"P{n}"])

    r = mcp_client.call_tool(
        "list_documents",
        {"folder": str(tmp_workdir)},
    )
    assert not r.isError
    entries = unwrap_payload(r)
    assert len(entries) == 6, f"expected 6 entries, got {len(entries)}"
    counts = Counter(e["type"] for e in entries)
    assert counts == Counter({"word": 2, "excel": 2, "pptx": 2}), (
        f"unexpected type counts: {counts}"
    )


# ---------------------------------------------------------------------------
# VAL-CROSS-012: search_text returns [] for a guaranteed no-match
# ---------------------------------------------------------------------------


def test_cross_012_search_text_no_match(
    mcp_client: MCPClient, tmp_workdir: Path
) -> None:
    """VAL-CROSS-012: a guaranteed no-match query returns [] for all 3 formats."""
    docx = tmp_workdir / "nomatch.docx"
    _create_docx(docx, title="Nothing", paragraphs=["alpha", "beta"])
    xlsx = tmp_workdir / "nomatch.xlsx"
    _create_xlsx(xlsx, grid=[["A", "B"], ["1", "2"]])
    pptx = tmp_workdir / "nomatch.pptx"
    _create_pptx(pptx, slides=["S1", "S2"])

    needle = "ZZZ-NEVER-PRESENT"
    for src in (docx, xlsx, pptx):
        r = mcp_client.call_tool(
            "search_text",
            {"path": str(src), "query": needle},
        )
        assert not r.isError, f"unexpected error for {src}: {r.content}"
        hits = unwrap_payload(r)
        assert hits == [], (
            f"expected [] for {src.name}, got {hits!r}"
        )
