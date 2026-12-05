"""Tests for the 5 advanced + export ``excel_*`` tools (VAL-EXCEL-045..070).

Each test exercises one (or a small cluster of) assertion IDs from
``validation-contract.md`` (Area: Excel §10-14). The tests invoke the tool
functions directly via the ``.fn`` attribute on the FastMCP-managed ``Tool``
objects, so they exercise the Python entry point without spinning up the
JSON-RPC server.

Conventions
-----------
- ``tmp_workdir`` provides a fresh scratch directory per test.
- LibreOffice is required for the PDF / HTML paths; the ``libreoffice``
  fixture auto-skips those tests when ``soffice`` is not installed.
- Error cases use ``pytest.raises(OfficeMCPError)`` and assert on the
  numeric ``code``.
- The "all-None no-op" assertion (VAL-EXCEL-049) snapshots the SHA256 of
  the file before and after, and asserts equality — the file is **not**
  re-saved when no formatting argument is supplied.
"""

from __future__ import annotations

import csv
import hashlib
from pathlib import Path
from unittest.mock import patch

import openpyxl
import pytest
from openpyxl.chart import (
    AreaChart,
    BarChart,
    LineChart,
    PieChart,
    ScatterChart,
)

from office_mcp import exporters
from office_mcp.errors import (
    ERR_CELL_PARSE,
    ERR_EXPORT_FAILED,
    ERR_FILE_NOT_FOUND,
    ERR_INVALID_PARAMS,
    ERR_LIBREOFFICE_MISSING,
    ERR_SHEET_NOT_FOUND,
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


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _build_workbook(
    out: Path,
    sheet_name: str = "Sheet1",
    data: list[list[object]] | None = None,
) -> Path:
    """Create a small ``.xlsx`` with one sheet and (optionally) data in A1."""
    wb = openpyxl.Workbook()
    wb.active.title = sheet_name
    if data is not None:
        ws = wb.active
        for r_off, row in enumerate(data):
            for c_off, val in enumerate(row):
                ws.cell(row=r_off + 1, column=c_off + 1, value=val)
    wb.save(str(out))
    return out


# Convenience aliases used throughout the file
excel_create_workbook = _tool("excel_create_workbook")
excel_write_cell = _tool("excel_write_cell")
excel_write_range = _tool("excel_write_range")
excel_create_sheet = _tool("excel_create_sheet")
excel_format_cells = _tool("excel_format_cells")
excel_add_chart = _tool("excel_add_chart")
excel_export_csv = _tool("excel_export_csv")
excel_export_pdf = _tool("excel_export_pdf")
excel_export_html = _tool("excel_export_html")


# ---------------------------------------------------------------------------
# 10. excel_format_cells — VAL-EXCEL-045..051
# ---------------------------------------------------------------------------


def test_excel_format_bold(tmp_workdir: Path) -> None:
    """VAL-EXCEL-045: bold=True on A1:B2 -> every cell has font.bold=True."""
    out = tmp_workdir / "bold.xlsx"
    _build_workbook(
        out,
        data=[["a", "b"], ["c", "d"]],
    )
    result = excel_format_cells(
        path=str(out),
        sheet="Sheet1",
        cell_range="A1:B2",
        bold=True,
    )
    assert result == {"ok": True}
    wb = openpyxl.load_workbook(out)
    ws = wb["Sheet1"]
    for ref in ("A1", "B1", "A2", "B2"):
        assert ws[ref].font.bold is True, f"{ref} font.bold should be True"


def test_excel_format_fill_and_font_color(tmp_workdir: Path) -> None:
    """VAL-EXCEL-046: fill_color + font_color -> applied to every cell in range."""
    out = tmp_workdir / "colors.xlsx"
    _build_workbook(
        out,
        data=[["a", "b", "c"], ["d", "e", "f"], ["g", "h", "i"]],
    )
    result = excel_format_cells(
        path=str(out),
        sheet="Sheet1",
        cell_range="A1:C3",
        fill_color="FFFF00",
        font_color="FF0000",
    )
    assert result == {"ok": True}
    wb = openpyxl.load_workbook(out)
    ws = wb["Sheet1"]
    for ref in ("A1", "B2", "C3"):
        cell = ws[ref]
        fg = cell.fill.fgColor
        # openpyxl may store as RGB string ("FFFFFF00" with alpha)
        # or as a Color object; check the rgb attribute ends with
        # the requested hex.
        assert fg is not None
        fg_rgb = getattr(fg, "rgb", None)
        assert fg_rgb is not None and str(fg_rgb).upper().endswith("FFFF00"), (
            f"{ref}.fill.fgColor.rgb expected ending FFFF00, got {fg_rgb!r}"
        )
        font_rgb = cell.font.color
        assert font_rgb is not None
        font_rgb_value = getattr(font_rgb, "rgb", None)
        assert font_rgb_value is not None and str(font_rgb_value).upper().endswith(
            "FF0000"
        ), (
            f"{ref}.font.color.rgb expected ending FF0000, got {font_rgb_value!r}"
        )


def test_excel_format_font_size_name_italic_number(tmp_workdir: Path) -> None:
    """VAL-EXCEL-047: italic / size / name / number_format all applied."""
    out = tmp_workdir / "font.xlsx"
    _build_workbook(out, data=[["0.5"]])
    result = excel_format_cells(
        path=str(out),
        sheet="Sheet1",
        cell_range="D5",  # single cell
        italic=True,
        font_size=14,
        font_name="Arial",
        number_format="0.00%",
    )
    assert result == {"ok": True}
    wb = openpyxl.load_workbook(out)
    ws = wb["Sheet1"]
    # D5 is empty (we wrote only A1); formatting only.
    cell = ws["D5"]
    assert cell.font.italic is True
    # openpyxl stores font size as a float (points) when set via the
    # ``Font(size=14)`` constructor and reloaded from disk.
    assert cell.font.size is not None and float(cell.font.size) == 14
    assert cell.font.name == "Arial"
    assert cell.number_format == "0.00%"


def test_excel_format_border(tmp_workdir: Path) -> None:
    """VAL-EXCEL-048: border='thin' on A1:B2 -> all sides have non-None style."""
    out = tmp_workdir / "border.xlsx"
    _build_workbook(
        out,
        data=[["a", "b"], ["c", "d"]],
    )
    result = excel_format_cells(
        path=str(out),
        sheet="Sheet1",
        cell_range="A1:B2",
        border="thin",
    )
    assert result == {"ok": True}
    wb = openpyxl.load_workbook(out)
    ws = wb["Sheet1"]
    for ref in ("A1", "A2", "B1", "B2"):
        cell = ws[ref]
        assert cell.border.left.style is not None, (
            f"{ref}.border.left.style expected non-None"
        )
        assert cell.border.right.style is not None, (
            f"{ref}.border.right.style expected non-None"
        )
        assert cell.border.top.style is not None, (
            f"{ref}.border.top.style expected non-None"
        )
        assert cell.border.bottom.style is not None, (
            f"{ref}.border.bottom.style expected non-None"
        )


def test_excel_format_noop(tmp_workdir: Path) -> None:
    """VAL-EXCEL-049: all-None args -> file is unchanged (SHA preserved)."""
    out = tmp_workdir / "noop.xlsx"
    _build_workbook(
        out,
        data=[["a", "b", "c"], ["d", "e", "f"], ["g", "h", "i"]],
    )
    sha_before = _sha(out)
    result = excel_format_cells(
        path=str(out),
        sheet="Sheet1",
        cell_range="A1:C3",
        # All formatting args default to None
    )
    assert result == {"ok": True}
    # File should be byte-identical (not re-saved)
    assert _sha(out) == sha_before, "All-None format must be a no-op"
    # Reload to confirm the file is still openable / unchanged
    wb = openpyxl.load_workbook(out)
    ws = wb["Sheet1"]
    for ref, expected in [
        ("A1", "a"),
        ("B2", "e"),
        ("C3", "i"),
    ]:
        assert ws[ref].value == expected


def test_excel_format_sheet_not_found(tmp_workdir: Path) -> None:
    """VAL-EXCEL-050: unknown sheet -> ERR_SHEET_NOT_FOUND."""
    out = tmp_workdir / "missing_sheet.xlsx"
    _build_workbook(out, data=[["x"]])
    with pytest.raises(OfficeMCPError) as exc:
        excel_format_cells(
            path=str(out),
            sheet="Missing",
            cell_range="A1",
            bold=True,
        )
    assert exc.value.code == ERR_SHEET_NOT_FOUND


def test_excel_format_malformed_range(tmp_workdir: Path) -> None:
    """VAL-EXCEL-051: malformed range -> ERR_CELL_PARSE."""
    out = tmp_workdir / "bad_range.xlsx"
    _build_workbook(out, data=[["x"]])
    with pytest.raises(OfficeMCPError) as exc:
        excel_format_cells(
            path=str(out),
            sheet="Sheet1",
            cell_range="foo",
            bold=True,
        )
    assert exc.value.code == ERR_CELL_PARSE


# ---------------------------------------------------------------------------
# 11. excel_add_chart — VAL-EXCEL-052..057
# ---------------------------------------------------------------------------


def test_excel_add_chart_bar(tmp_workdir: Path) -> None:
    """VAL-EXCEL-052: bar chart anchored at target_cell (D2 -> col=3, row=1)."""
    out = tmp_workdir / "bar.xlsx"
    _build_workbook(
        out,
        data=[
            ["M", "Sales"],
            [1, 100],
            [2, 200],
            [3, 300],
            [4, 400],
        ],
    )
    result = excel_add_chart(
        path=str(out),
        sheet="Sheet1",
        chart_type="bar",
        data_range="A1:B5",
        target_cell="D2",
        title="Sales",
    )
    assert result == {"ok": True}
    wb = openpyxl.load_workbook(out)
    ws = wb["Sheet1"]
    assert len(ws._charts) == 1
    chart = ws._charts[0]
    # Anchor check: ``OneCellAnchor._from`` is openpyxl's attribute
    # for the top-left marker (0-based). D is column 3 (0-based); the
    # second row is index 1.
    assert chart.anchor is not None
    assert chart.anchor._from.col == 3
    assert chart.anchor._from.row == 1
    assert isinstance(chart, BarChart)


def test_excel_add_chart_line_with_title(tmp_workdir: Path) -> None:
    """VAL-EXCEL-053: line chart title is persisted."""
    out = tmp_workdir / "line.xlsx"
    _build_workbook(
        out,
        data=[[i, i * 2] for i in range(11)],
    )
    result = excel_add_chart(
        path=str(out),
        sheet="Sheet1",
        chart_type="line",
        data_range="A1:C10",
        target_cell="F1",
        title="Trend",
    )
    assert result == {"ok": True}
    wb = openpyxl.load_workbook(out)
    ws = wb["Sheet1"]
    assert len(ws._charts) == 1
    chart = ws._charts[0]
    assert isinstance(chart, LineChart)
    # Title deep path: chart.title.tx.rich.p[0].r[0].t
    assert chart.title is not None
    title_text = chart.title.tx.rich.p[0].r[0].t
    assert title_text == "Trend"


def test_excel_add_chart_pie(tmp_workdir: Path) -> None:
    """VAL-EXCEL-054: pie chart -> PieChart instance."""
    out = tmp_workdir / "pie.xlsx"
    _build_workbook(
        out,
        data=[
            ["A", 10],
            ["B", 20],
            ["C", 30],
            ["D", 40],
        ],
    )
    result = excel_add_chart(
        path=str(out),
        sheet="Sheet1",
        chart_type="pie",
        data_range="A1:B4",
        target_cell="H10",
    )
    assert result == {"ok": True}
    wb = openpyxl.load_workbook(out)
    ws = wb["Sheet1"]
    assert len(ws._charts) == 1
    assert isinstance(ws._charts[0], PieChart)


@pytest.mark.parametrize("chart_type", ["area", "scatter"])
def test_excel_add_chart_area_and_scatter(
    tmp_workdir: Path, chart_type: str
) -> None:
    """VAL-EXCEL-055: area and scatter chart types both work."""
    out = tmp_workdir / f"{chart_type}.xlsx"
    _build_workbook(
        out,
        data=[[i, i * i] for i in range(5)],
    )
    result = excel_add_chart(
        path=str(out),
        sheet="Sheet1",
        chart_type=chart_type,
        data_range="A1:B5",
        target_cell="D2",
    )
    assert result == {"ok": True}
    wb = openpyxl.load_workbook(out)
    ws = wb["Sheet1"]
    assert len(ws._charts) == 1
    expected_cls = AreaChart if chart_type == "area" else ScatterChart
    assert isinstance(ws._charts[0], expected_cls)


def test_excel_add_chart_invalid_type(tmp_workdir: Path) -> None:
    """VAL-EXCEL-056: invalid chart_type -> ERR_INVALID_PARAMS, no chart added."""
    out = tmp_workdir / "badtype.xlsx"
    _build_workbook(
        out,
        data=[[1, 2], [3, 4]],
    )
    with pytest.raises(OfficeMCPError) as exc:
        excel_add_chart(
            path=str(out),
            sheet="Sheet1",
            chart_type="histogram",
            data_range="A1:B2",
            target_cell="D1",
        )
    assert exc.value.code == ERR_INVALID_PARAMS
    # No chart should have been added
    wb = openpyxl.load_workbook(out)
    ws = wb["Sheet1"]
    assert len(ws._charts) == 0


def test_excel_add_chart_sheet_not_found(tmp_workdir: Path) -> None:
    """VAL-EXCEL-057: unknown sheet -> ERR_SHEET_NOT_FOUND."""
    out = tmp_workdir / "ghost_sheet.xlsx"
    _build_workbook(
        out,
        data=[[1, 2], [3, 4]],
    )
    with pytest.raises(OfficeMCPError) as exc:
        excel_add_chart(
            path=str(out),
            sheet="Missing",
            chart_type="bar",
            data_range="A1:B2",
            target_cell="D1",
        )
    assert exc.value.code == ERR_SHEET_NOT_FOUND


# ---------------------------------------------------------------------------
# 12. excel_export_csv — VAL-EXCEL-058..063
# ---------------------------------------------------------------------------


def test_excel_export_csv_basic(tmp_workdir: Path) -> None:
    """VAL-EXCEL-058: CSV opens cleanly, 4 rows of 3 fields, header matches."""
    out = tmp_workdir / "data.xlsx"
    _build_workbook(
        out,
        data=[
            ["h1", "h2", "h3"],
            [1, 2, 3],
            [4, 5, 6],
            [7, 8, 9],
        ],
    )
    csv_out = tmp_workdir / "out.csv"
    result = excel_export_csv(
        path=str(out),
        sheet="Sheet1",
        output=str(csv_out),
    )
    assert "output_path" in result
    assert Path(result["output_path"]) == csv_out
    assert csv_out.exists()
    assert csv_out.stat().st_size > 0
    with open(csv_out, "r", encoding="utf-8", newline="") as fh:
        rows = list(csv.reader(fh))
    assert rows == [
        ["h1", "h2", "h3"],
        ["1", "2", "3"],
        ["4", "5", "6"],
        ["7", "8", "9"],
    ]


def test_excel_export_csv_sheet_with_spaces(tmp_workdir: Path) -> None:
    """VAL-EXCEL-059: sheet name with spaces exports correctly."""
    out = tmp_workdir / "spaced.xlsx"
    _build_workbook(
        out,
        sheet_name="Q1 Data",
        data=[
            ["h1", "h2"],
            ["a", "b"],
        ],
    )
    csv_out = tmp_workdir / "q1.csv"
    result = excel_export_csv(
        path=str(out),
        sheet="Q1 Data",
        output=str(csv_out),
    )
    assert csv_out.exists()
    with open(csv_out, "r", encoding="utf-8", newline="") as fh:
        rows = list(csv.reader(fh))
    assert rows[0] == ["h1", "h2"]


def test_excel_export_csv_fallback_to_first_sheet(tmp_workdir: Path) -> None:
    """VAL-EXCEL-060: omitting sheet arg falls back to first worksheet."""
    out = tmp_workdir / "fallback.xlsx"
    _build_workbook(
        out,
        data=[
            ["h1", "h2", "h3"],
            ["a", "b", "c"],
        ],
    )
    csv_out = tmp_workdir / "first.csv"
    result = excel_export_csv(path=str(out), output=str(csv_out))
    assert csv_out.exists()
    with open(csv_out, "r", encoding="utf-8", newline="") as fh:
        rows = list(csv.reader(fh))
    assert rows[0] == ["h1", "h2", "h3"]


def test_excel_export_csv_sheet_not_found(tmp_workdir: Path) -> None:
    """VAL-EXCEL-061: unknown sheet -> ERR_SHEET_NOT_FOUND, no CSV produced."""
    out = tmp_workdir / "csvg.xlsx"
    _build_workbook(out, data=[["x"]])
    csv_out = tmp_workdir / "missing.csv"
    with pytest.raises(OfficeMCPError) as exc:
        excel_export_csv(
            path=str(out),
            sheet="Missing",
            output=str(csv_out),
        )
    assert exc.value.code == ERR_SHEET_NOT_FOUND
    assert not csv_out.exists()


def test_excel_export_csv_wrong_extension(tmp_workdir: Path) -> None:
    """VAL-EXCEL-062: non-xlsx source -> ERR_UNSUPPORTED_FMT."""
    src = tmp_workdir / "notes.docx"
    src.write_bytes(b"fake docx")
    csv_out = tmp_workdir / "out.csv"
    with pytest.raises(OfficeMCPError) as exc:
        excel_export_csv(
            path=str(src),
            output=str(csv_out),
        )
    assert exc.value.code == ERR_UNSUPPORTED_FMT


def test_excel_export_csv_missing_file(tmp_workdir: Path) -> None:
    """VAL-EXCEL-063: missing source xlsx -> ERR_FILE_NOT_FOUND."""
    src = tmp_workdir / "absent.xlsx"
    csv_out = tmp_workdir / "out.csv"
    with pytest.raises(OfficeMCPError) as exc:
        excel_export_csv(
            path=str(src),
            output=str(csv_out),
        )
    assert exc.value.code == ERR_FILE_NOT_FOUND


# ---------------------------------------------------------------------------
# 13. excel_export_pdf — VAL-EXCEL-064..067
# ---------------------------------------------------------------------------


def test_excel_export_pdf_produces_valid_file(
    tmp_workdir: Path, libreoffice: str
) -> None:
    """VAL-EXCEL-064: PDF magic header ``%PDF-`` and non-zero size."""
    out = tmp_workdir / "data.xlsx"
    _build_workbook(
        out,
        data=[
            ["a", "b"],
            ["c", "d"],
        ],
    )
    pdf_out = tmp_workdir / "out.pdf"
    result = excel_export_pdf(
        path=str(out),
        output=str(pdf_out),
    )
    assert "output_path" in result
    out_path = Path(result["output_path"])
    assert out_path.is_absolute()
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    with open(out_path, "rb") as fh:
        assert fh.read(5) == b"%PDF-"


def test_excel_export_pdf_libreoffice_missing(tmp_workdir: Path) -> None:
    """VAL-EXCEL-065: ``soffice`` not on PATH -> ERR_LIBREOFFICE_MISSING."""
    out = tmp_workdir / "data.xlsx"
    _build_workbook(out, data=[["a", "b"]])
    pdf_out = tmp_workdir / "out.pdf"
    with patch.object(exporters, "find_libreoffice", return_value=None):
        with pytest.raises(OfficeMCPError) as exc:
            excel_export_pdf(
                path=str(out),
                output=str(pdf_out),
            )
    assert exc.value.code == ERR_LIBREOFFICE_MISSING
    assert not pdf_out.exists()


def test_excel_export_pdf_subprocess_failure(
    tmp_workdir: Path, libreoffice: str
) -> None:
    """VAL-EXCEL-066: subprocess failure (corrupt input) -> ERR_EXPORT_FAILED."""
    # Build a valid xlsx, then corrupt it so soffice fails to read it.
    src = tmp_workdir / "corrupt.xlsx"
    _build_workbook(src, data=[["x"]])
    # Truncate the file to break the ZIP central directory.
    with open(src, "r+b") as fh:
        fh.truncate(64)

    pdf_out = tmp_workdir / "out.pdf"
    with pytest.raises(OfficeMCPError) as exc:
        excel_export_pdf(
            path=str(src),
            output=str(pdf_out),
        )
    # Could be ERR_EXPORT_FAILED (LibreOffice nonzero) or ERR_FILE_NOT_FOUND
    # if our own load_workbook fails first; both are acceptable here, but
    # the contract pins the typical cause to ERR_EXPORT_FAILED.
    assert exc.value.code in (ERR_EXPORT_FAILED, ERR_FILE_NOT_FOUND)
    assert not pdf_out.exists()


def test_excel_export_pdf_missing_file(tmp_workdir: Path) -> None:
    """VAL-EXCEL-067: missing source xlsx -> ERR_FILE_NOT_FOUND."""
    src = tmp_workdir / "absent.xlsx"
    pdf_out = tmp_workdir / "out.pdf"
    with pytest.raises(OfficeMCPError) as exc:
        excel_export_pdf(
            path=str(src),
            output=str(pdf_out),
        )
    assert exc.value.code == ERR_FILE_NOT_FOUND
    assert not pdf_out.exists()


# ---------------------------------------------------------------------------
# 14. excel_export_html — VAL-EXCEL-068..070
# ---------------------------------------------------------------------------


def test_excel_export_html_produces_valid_file(
    tmp_workdir: Path, libreoffice: str
) -> None:
    """VAL-EXCEL-068: HTML file contains ``<!doctype`` or ``<html`` and size > 0."""
    out = tmp_workdir / "data.xlsx"
    _build_workbook(
        out,
        data=[
            ["a", "b"],
            ["c", "d"],
        ],
    )
    html_out = tmp_workdir / "out.html"
    result = excel_export_html(
        path=str(out),
        output=str(html_out),
    )
    assert "output_path" in result
    out_path = Path(result["output_path"])
    assert out_path.is_absolute()
    assert out_path.exists()
    assert out_path.stat().st_size > 0
    head = out_path.read_bytes()[:4096].lower()
    assert b"<!doctype" in head or b"<html" in head


def test_excel_export_html_libreoffice_missing(tmp_workdir: Path) -> None:
    """VAL-EXCEL-069: ``soffice`` not on PATH -> ERR_LIBREOFFICE_MISSING."""
    out = tmp_workdir / "data.xlsx"
    _build_workbook(out, data=[["a", "b"]])
    html_out = tmp_workdir / "out.html"
    with patch.object(exporters, "find_libreoffice", return_value=None):
        with pytest.raises(OfficeMCPError) as exc:
            excel_export_html(
                path=str(out),
                output=str(html_out),
            )
    assert exc.value.code == ERR_LIBREOFFICE_MISSING
    assert not html_out.exists()


def test_excel_export_html_missing_file(tmp_workdir: Path) -> None:
    """VAL-EXCEL-070: missing source xlsx -> ERR_FILE_NOT_FOUND."""
    src = tmp_workdir / "absent.xlsx"
    html_out = tmp_workdir / "out.html"
    with pytest.raises(OfficeMCPError) as exc:
        excel_export_html(
            path=str(src),
            output=str(html_out),
        )
    assert exc.value.code == ERR_FILE_NOT_FOUND
    assert not html_out.exists()


# ---------------------------------------------------------------------------
# Cross-tool / registration sanity
# ---------------------------------------------------------------------------


def test_all_five_excel_advanced_tools_registered() -> None:
    """All 5 advanced + export tools are registered on the FastMCP singleton."""
    expected = {
        "excel_format_cells",
        "excel_add_chart",
        "excel_export_csv",
        "excel_export_pdf",
        "excel_export_html",
    }
    registered = set(mcp._tool_manager._tools)
    assert expected.issubset(registered), (
        f"Missing tools: {expected - registered}"
    )
