"""Tests for the 9 core ``excel_*`` tools (VAL-EXCEL-001..VAL-EXCEL-044).

Each test exercises one assertion ID from
``validation-contract.md`` (Area: Excel §1-9). The tests invoke the tool
functions directly via the ``.fn`` attribute on the FastMCP-managed
``Tool`` objects, so they exercise the Python entry point without
spinning up the JSON-RPC server.

Conventions:
- The ``tmp_workdir`` fixture (from ``conftest.py``) provides a fresh
  scratch directory per test. All file paths resolve under it.
- Tests open the saved ``.xlsx`` with ``openpyxl`` and inspect the
  in-memory model to verify behavior (this is what the contract calls
  "file state after the call").
- Error cases use ``pytest.raises(OfficeMCPError)`` and assert on the
  numeric ``code`` and the message contents.
- The cell-reference parser is exercised directly (it is a pure-Python
  helper, not a tool) via the public ``office_mcp.excel_tools``
  module surface.
"""

from __future__ import annotations

from pathlib import Path

import pytest
import openpyxl

from office_mcp.errors import (
    ERR_CELL_PARSE,
    ERR_FILE_NOT_FOUND,
    ERR_INVALID_PARAMS,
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


# Convenience aliases used throughout the file
excel_create_workbook = _tool("excel_create_workbook")
excel_get_info = _tool("excel_get_info")
excel_list_sheets = _tool("excel_list_sheets")
excel_read_sheet = _tool("excel_read_sheet")
excel_write_cell = _tool("excel_write_cell")
excel_write_range = _tool("excel_write_range")
excel_create_sheet = _tool("excel_create_sheet")
excel_delete_sheet = _tool("excel_delete_sheet")
excel_rename_sheet = _tool("excel_rename_sheet")


# ---------------------------------------------------------------------------
# Cell-reference parser (helper) tests
# ---------------------------------------------------------------------------


class TestParseCellRef:
    """The cell-reference parser is exposed from ``office_mcp.excel_tools``.

    It must accept a single cell reference like ``A1`` or ``B2`` and
    return a ``(row, col)`` tuple (1-based, openpyxl convention). Bad
    inputs raise ``OfficeMCPError(ERR_CELL_PARSE, ...)``.
    """

    def test_a1(self) -> None:
        from office_mcp.excel_tools import parse_cell_ref
        assert parse_cell_ref("A1") == (1, 1)

    def test_b2(self) -> None:
        from office_mcp.excel_tools import parse_cell_ref
        assert parse_cell_ref("B2") == (2, 2)

    def test_z10(self) -> None:
        from office_mcp.excel_tools import parse_cell_ref
        assert parse_cell_ref("Z10") == (10, 26)

    def test_aa1(self) -> None:
        from office_mcp.excel_tools import parse_cell_ref
        assert parse_cell_ref("AA1") == (1, 27)

    def test_digits_first_rejected(self) -> None:
        from office_mcp.excel_tools import parse_cell_ref
        with pytest.raises(OfficeMCPError) as exc:
            parse_cell_ref("1A")
        assert exc.value.code == ERR_CELL_PARSE

    def test_row_zero_rejected(self) -> None:
        from office_mcp.excel_tools import parse_cell_ref
        with pytest.raises(OfficeMCPError) as exc:
            parse_cell_ref("A0")
        assert exc.value.code == ERR_CELL_PARSE

    def test_garbage_rejected(self) -> None:
        from office_mcp.excel_tools import parse_cell_ref
        with pytest.raises(OfficeMCPError) as exc:
            parse_cell_ref("foo")
        assert exc.value.code == ERR_CELL_PARSE

    def test_letters_only_rejected(self) -> None:
        from office_mcp.excel_tools import parse_cell_ref
        with pytest.raises(OfficeMCPError) as exc:
            parse_cell_ref("ZZ")
        assert exc.value.code == ERR_CELL_PARSE

    def test_empty_rejected(self) -> None:
        from office_mcp.excel_tools import parse_cell_ref
        with pytest.raises(OfficeMCPError) as exc:
            parse_cell_ref("")
        assert exc.value.code == ERR_CELL_PARSE

    def test_range_rejected_in_single(self) -> None:
        """A range like ``A1:C3`` must not be accepted by the single-cell parser."""
        from office_mcp.excel_tools import parse_cell_ref
        with pytest.raises(OfficeMCPError) as exc:
            parse_cell_ref("A1:C3")
        assert exc.value.code == ERR_CELL_PARSE


class TestParseRangeRef:
    """The range parser handles single cells and ``A1:C3`` style ranges."""

    def test_a1_to_c3(self) -> None:
        from office_mcp.excel_tools import parse_range_ref
        assert parse_range_ref("A1:C3") == (1, 1, 3, 3)

    def test_single_cell(self) -> None:
        from office_mcp.excel_tools import parse_range_ref
        assert parse_range_ref("B2") == (2, 2, 2, 2)

    def test_single_a1(self) -> None:
        from office_mcp.excel_tools import parse_range_ref
        assert parse_range_ref("A1") == (1, 1, 1, 1)

    def test_lowercase_a1(self) -> None:
        from office_mcp.excel_tools import parse_range_ref
        assert parse_range_ref("a1") == (1, 1, 1, 1)

    def test_swapped_range_rejected(self) -> None:
        from office_mcp.excel_tools import parse_range_ref
        with pytest.raises(OfficeMCPError) as exc:
            parse_range_ref("C3:A1")
        assert exc.value.code == ERR_CELL_PARSE

    def test_malformed_rejected(self) -> None:
        from office_mcp.excel_tools import parse_range_ref
        with pytest.raises(OfficeMCPError) as exc:
            parse_range_ref("foo")
        assert exc.value.code == ERR_CELL_PARSE

    def test_row_zero_rejected(self) -> None:
        from office_mcp.excel_tools import parse_range_ref
        with pytest.raises(OfficeMCPError) as exc:
            parse_range_ref("A1:A0")
        assert exc.value.code == ERR_CELL_PARSE


# ---------------------------------------------------------------------------
# VAL-EXCEL-001..005 — excel_create_workbook
# ---------------------------------------------------------------------------


def test_excel_create_workbook_custom_sheet_name(tmp_workdir: Path) -> None:
    """VAL-EXCEL-001: create with custom sheet name 'Sales 2026'."""
    out = tmp_workdir / "sales.xlsx"
    result = excel_create_workbook(path=str(out), sheet_name="Sales 2026")
    assert out.exists()
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Sales 2026"]
    assert result["path"] == str(out)
    assert Path(result["path"]).is_absolute()


def test_excel_create_workbook_default_sheet(tmp_workdir: Path) -> None:
    """VAL-EXCEL-002: no sheet_name -> 'Sheet1'."""
    out = tmp_workdir / "default.xlsx"
    result = excel_create_workbook(path=str(out))
    assert out.exists()
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Sheet1"]
    assert wb.active.title == "Sheet1"
    assert result["path"] == str(out)
    assert Path(result["path"]).is_absolute()


def test_excel_create_workbook_refuses_overwrite(tmp_workdir: Path) -> None:
    """VAL-EXCEL-003: existing file -> ERR_INVALID_PARAMS, file unchanged."""
    out = tmp_workdir / "exists.xlsx"
    excel_create_workbook(path=str(out), sheet_name="Original")
    import hashlib
    sha_before = hashlib.sha256(out.read_bytes()).hexdigest()
    mtime_before = out.stat().st_mtime
    with pytest.raises(OfficeMCPError) as exc:
        excel_create_workbook(path=str(out), sheet_name="Overwrite attempt")
    assert exc.value.code == ERR_INVALID_PARAMS
    assert "already exists" in exc.value.message.lower()
    assert out.stat().st_mtime == mtime_before
    assert hashlib.sha256(out.read_bytes()).hexdigest() == sha_before
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Original"]


def test_excel_create_workbook_wrong_extension(tmp_workdir: Path) -> None:
    """VAL-EXCEL-004: wrong extension -> ERR_UNSUPPORTED_FMT."""
    out = tmp_workdir / "notes.csv"
    with pytest.raises(OfficeMCPError) as exc:
        excel_create_workbook(path=str(out))
    assert exc.value.code == ERR_UNSUPPORTED_FMT
    assert not out.exists()


def test_excel_create_workbook_creates_parents(tmp_workdir: Path) -> None:
    """VAL-EXCEL-005: nested not-yet-existing directory is created."""
    out = tmp_workdir / "nested" / "deep" / "wb.xlsx"
    assert not out.parent.exists()
    result = excel_create_workbook(path=str(out))
    assert out.parent.is_dir()
    assert out.exists()
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Sheet1"]
    assert result["path"] == str(out)


# ---------------------------------------------------------------------------
# VAL-EXCEL-006..009 — excel_get_info
# ---------------------------------------------------------------------------


def test_excel_get_info_single_sheet(tmp_workdir: Path) -> None:
    """VAL-EXCEL-006: single-sheet workbook info."""
    out = tmp_workdir / "info.xlsx"
    excel_create_workbook(path=str(out))
    result = excel_get_info(path=str(out))
    assert result["path"] == str(out)
    assert len(result["sheets"]) == 1
    sheet = result["sheets"][0]
    assert sheet["name"] == "Sheet1"
    assert sheet["index"] == 0
    assert "rows" in sheet and "cols" in sheet


def test_excel_get_info_multi_sheet(tmp_workdir: Path) -> None:
    """VAL-EXCEL-007: multi-sheet workbook info (sizes match max_row/col)."""
    out = tmp_workdir / "multi.xlsx"
    excel_create_workbook(path=str(out), sheet_name="Data")
    excel_create_sheet(path=str(out), name="Summary")
    excel_create_sheet(path=str(out), name="Charts")
    # Populate 'Summary' so it has known dimensions
    excel_write_range(
        path=str(out),
        sheet="Summary",
        start_cell="A1",
        data=[["h1", "h2", "h3"], ["a", "b", "c"]],
    )
    result = excel_get_info(path=str(out))
    assert len(result["sheets"]) == 3
    assert result["sheets"][0]["name"] == "Data"
    assert result["sheets"][0]["index"] == 0
    assert result["sheets"][1]["name"] == "Summary"
    assert result["sheets"][1]["index"] == 1
    assert result["sheets"][2]["name"] == "Charts"
    assert result["sheets"][2]["index"] == 2
    # Verify rows/cols on Summary match openpyxl's view
    wb = openpyxl.load_workbook(out)
    summary = wb["Summary"]
    assert result["sheets"][1]["rows"] == summary.max_row
    assert result["sheets"][1]["cols"] == summary.max_column


def test_excel_get_info_missing_file(tmp_workdir: Path) -> None:
    """VAL-EXCEL-008: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.xlsx"
    with pytest.raises(OfficeMCPError) as exc:
        excel_get_info(path=str(out))
    assert exc.value.code == ERR_FILE_NOT_FOUND
    assert str(out) in exc.value.message


def test_excel_get_info_wrong_extension(tmp_workdir: Path) -> None:
    """VAL-EXCEL-009: wrong extension -> ERR_UNSUPPORTED_FMT."""
    out = tmp_workdir / "report.docx"
    out.write_bytes(b"fake docx content")
    with pytest.raises(OfficeMCPError) as exc:
        excel_get_info(path=str(out))
    assert exc.value.code == ERR_UNSUPPORTED_FMT


# ---------------------------------------------------------------------------
# VAL-EXCEL-010..013 — excel_list_sheets
# ---------------------------------------------------------------------------


def test_excel_list_sheets_empty_workbook(tmp_workdir: Path) -> None:
    """VAL-EXCEL-010: list sheets of fresh workbook -> 1 entry 'Sheet1'."""
    out = tmp_workdir / "list.xlsx"
    excel_create_workbook(path=str(out))
    sheets = excel_list_sheets(path=str(out))
    assert len(sheets) == 1
    only = sheets[0]
    assert only["name"] == "Sheet1"
    assert only["index"] == 0
    assert only["rows"] == 1
    assert only["cols"] == 1


def test_excel_list_sheets_insertion_order(tmp_workdir: Path) -> None:
    """VAL-EXCEL-011: list_sheets preserves insertion order."""
    out = tmp_workdir / "order.xlsx"
    excel_create_workbook(path=str(out))
    excel_create_sheet(path=str(out), name="A")
    excel_create_sheet(path=str(out), name="B")
    excel_create_sheet(path=str(out), name="C")
    sheets = excel_list_sheets(path=str(out))
    assert [s["name"] for s in sheets] == ["Sheet1", "A", "B", "C"]
    assert [s["index"] for s in sheets] == [0, 1, 2, 3]


def test_excel_list_sheets_spaces_in_name(tmp_workdir: Path) -> None:
    """VAL-EXCEL-012: sheet with spaces in name is preserved verbatim."""
    out = tmp_workdir / "spaces.xlsx"
    excel_create_workbook(path=str(out))
    excel_create_sheet(path=str(out), name="Annual Report")
    sheets = excel_list_sheets(path=str(out))
    names = [s["name"] for s in sheets]
    assert "Annual Report" in names
    # And the index of the space-named sheet is non-zero
    idx = next(s["index"] for s in sheets if s["name"] == "Annual Report")
    assert idx != 0


def test_excel_list_sheets_missing_file(tmp_workdir: Path) -> None:
    """VAL-EXCEL-013: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent.xlsx"
    with pytest.raises(OfficeMCPError) as exc:
        excel_list_sheets(path=str(out))
    assert exc.value.code == ERR_FILE_NOT_FOUND


# ---------------------------------------------------------------------------
# VAL-EXCEL-014..019 — excel_read_sheet
# ---------------------------------------------------------------------------


def test_excel_read_sheet_full_used_range(tmp_workdir: Path) -> None:
    """VAL-EXCEL-014: read full used range (no `range` arg)."""
    out = tmp_workdir / "full.xlsx"
    excel_create_workbook(path=str(out))
    excel_write_range(
        path=str(out),
        sheet="Sheet1",
        start_cell="A1",
        data=[["a1", "a2", "a3"], ["b1", "b2", "b3"], ["c1", "c2", "c3"]],
    )
    result = excel_read_sheet(path=str(out), sheet="Sheet1")
    assert result == [
        ["a1", "a2", "a3"],
        ["b1", "b2", "b3"],
        ["c1", "c2", "c3"],
    ]


def test_excel_read_sheet_explicit_range(tmp_workdir: Path) -> None:
    """VAL-EXCEL-015: read explicit range A1:C3."""
    out = tmp_workdir / "range.xlsx"
    excel_create_workbook(path=str(out))
    excel_write_range(
        path=str(out),
        sheet="Sheet1",
        start_cell="A1",
        data=[
            ["A1", "B1", "C1", "D1", "E1"],
            ["A2", "B2", "C2", "D2", "E2"],
            ["A3", "B3", "C3", "D3", "E3"],
            ["A4", "B4", "C4", "D4", "E4"],
            ["A5", "B5", "C5", "D5", "E5"],
        ],
    )
    result = excel_read_sheet(path=str(out), sheet="Sheet1", range="A1:C3")
    assert result == [
        ["A1", "B1", "C1"],
        ["A2", "B2", "C2"],
        ["A3", "B3", "C3"],
    ]


def test_excel_read_sheet_single_cell_range(tmp_workdir: Path) -> None:
    """VAL-EXCEL-016: read single-cell range B2 -> [[value]]."""
    out = tmp_workdir / "single.xlsx"
    excel_create_workbook(path=str(out))
    excel_write_range(
        path=str(out),
        sheet="Sheet1",
        start_cell="A1",
        data=[
            ["a1", "a2", "a3", "a4"],
            ["b1", "TARGET", "b3", "b4"],
            ["c1", "c2", "c3", "c4"],
            ["d1", "d2", "d3", "d4"],
        ],
    )
    result = excel_read_sheet(path=str(out), sheet="Sheet1", range="B2")
    assert result == [["TARGET"]]
    assert len(result) == 1
    assert len(result[0]) == 1


def test_excel_read_sheet_with_spaces_in_name(tmp_workdir: Path) -> None:
    """VAL-EXCEL-017: read sheet whose name has spaces."""
    out = tmp_workdir / "q1.xlsx"
    excel_create_workbook(path=str(out))
    excel_create_sheet(path=str(out), name="Q1 Data")
    excel_write_cell(path=str(out), sheet="Q1 Data", cell="A1", value="alpha")
    excel_write_cell(path=str(out), sheet="Q1 Data", cell="B1", value="beta")
    result = excel_read_sheet(path=str(out), sheet="Q1 Data")
    assert result[0] == ["alpha", "beta"]


def test_excel_read_sheet_not_found(tmp_workdir: Path) -> None:
    """VAL-EXCEL-018: unknown sheet -> ERR_SHEET_NOT_FOUND."""
    out = tmp_workdir / "missing.xlsx"
    excel_create_workbook(path=str(out))
    with pytest.raises(OfficeMCPError) as exc:
        excel_read_sheet(path=str(out), sheet="NonExistent")
    assert exc.value.code == ERR_SHEET_NOT_FOUND


def test_excel_read_sheet_malformed_range(tmp_workdir: Path) -> None:
    """VAL-EXCEL-019: malformed range -> ERR_CELL_PARSE."""
    out = tmp_workdir / "bad_range.xlsx"
    excel_create_workbook(path=str(out))
    for bad in ("1A", "A0"):
        with pytest.raises(OfficeMCPError) as exc:
            excel_read_sheet(path=str(out), sheet="Sheet1", range=bad)
        assert exc.value.code == ERR_CELL_PARSE


# ---------------------------------------------------------------------------
# VAL-EXCEL-020..025 — excel_write_cell
# ---------------------------------------------------------------------------


def test_excel_write_cell_string(tmp_workdir: Path) -> None:
    """VAL-EXCEL-020: write string to A1."""
    out = tmp_workdir / "str.xlsx"
    excel_create_workbook(path=str(out))
    result = excel_write_cell(path=str(out), sheet="Sheet1", cell="A1", value="hello")
    assert result == {"ok": True}
    wb = openpyxl.load_workbook(out)
    assert wb["Sheet1"]["A1"].value == "hello"


def test_excel_write_cell_number(tmp_workdir: Path) -> None:
    """VAL-EXCEL-021: write numeric value to B5 (preserved as int)."""
    out = tmp_workdir / "num.xlsx"
    excel_create_workbook(path=str(out))
    result = excel_write_cell(path=str(out), sheet="Sheet1", cell="B5", value=42)
    assert result == {"ok": True}
    wb = openpyxl.load_workbook(out)
    cell = wb["Sheet1"]["B5"]
    assert cell.value == 42
    # openpyxl will give us either int or float depending on internal
    # normalisation; both are acceptable per the contract.
    assert isinstance(cell.value, (int, float))


def test_excel_write_cell_formula(tmp_workdir: Path) -> None:
    """VAL-EXCEL-022: write formula string starting with '=' is stored as formula."""
    out = tmp_workdir / "formula.xlsx"
    excel_create_workbook(path=str(out))
    excel_write_cell(path=str(out), sheet="Sheet1", cell="A1", value=10)
    excel_write_cell(path=str(out), sheet="Sheet1", cell="B1", value=20)
    result = excel_write_cell(
        path=str(out),
        sheet="Sheet1",
        cell="C1",
        value="=A1+B1",
    )
    assert result == {"ok": True}
    wb = openpyxl.load_workbook(out)
    cell = wb["Sheet1"]["C1"]
    # openpyxl recognises strings starting with '=' as formulas; the
    # ``data_type`` is 'f' (formula) and the value is the formula text.
    assert cell.data_type == "f"
    assert cell.value == "=A1+B1"


def test_excel_write_cell_malformed_cell_ref(tmp_workdir: Path) -> None:
    """VAL-EXCEL-023: bad cell ref -> ERR_CELL_PARSE."""
    out = tmp_workdir / "bad_cell.xlsx"
    excel_create_workbook(path=str(out))
    for bad in ("1A", "A0", "foo", "ZZ"):
        with pytest.raises(OfficeMCPError) as exc:
            excel_write_cell(path=str(out), sheet="Sheet1", cell=bad, value=1)
        assert exc.value.code == ERR_CELL_PARSE


def test_excel_write_cell_sheet_not_found(tmp_workdir: Path) -> None:
    """VAL-EXCEL-024: unknown sheet -> ERR_SHEET_NOT_FOUND."""
    out = tmp_workdir / "missing_sheet.xlsx"
    excel_create_workbook(path=str(out))
    with pytest.raises(OfficeMCPError) as exc:
        excel_write_cell(path=str(out), sheet="Missing", cell="A1", value=1)
    assert exc.value.code == ERR_SHEET_NOT_FOUND


def test_excel_write_cell_missing_file(tmp_workdir: Path) -> None:
    """VAL-EXCEL-025: missing file -> ERR_FILE_NOT_FOUND, no file created."""
    out = tmp_workdir / "absent.xlsx"
    with pytest.raises(OfficeMCPError) as exc:
        excel_write_cell(path=str(out), sheet="Sheet1", cell="A1", value=1)
    assert exc.value.code == ERR_FILE_NOT_FOUND
    assert not out.exists()


# ---------------------------------------------------------------------------
# VAL-EXCEL-026..030 — excel_write_range
# ---------------------------------------------------------------------------


def test_excel_write_range_basic(tmp_workdir: Path) -> None:
    """VAL-EXCEL-026: write 2D list and read back round-trip."""
    out = tmp_workdir / "range_basic.xlsx"
    excel_create_workbook(path=str(out))
    result = excel_write_range(
        path=str(out),
        sheet="Sheet1",
        start_cell="A1",
        data=[[1, 2, 3], [4, 5, 6]],
    )
    assert result == {"ok": True}
    read_back = excel_read_sheet(
        path=str(out),
        sheet="Sheet1",
        range="A1:C2",
    )
    assert read_back == [[1, 2, 3], [4, 5, 6]]


def test_excel_write_range_overflow_extends_used_range(tmp_workdir: Path) -> None:
    """VAL-EXCEL-027: 5x5 write at A1 extends max_row/max_column to 5."""
    out = tmp_workdir / "overflow.xlsx"
    excel_create_workbook(path=str(out))
    # Initial 2x2 to confirm the range starts small.
    excel_write_range(
        path=str(out),
        sheet="Sheet1",
        start_cell="A1",
        data=[[1, 2], [3, 4]],
    )
    wb = openpyxl.load_workbook(out)
    assert wb["Sheet1"].max_row == 2
    assert wb["Sheet1"].max_column == 2
    # Now overflow to 5x5.
    data5 = [[1] * 5 for _ in range(5)]
    excel_write_range(
        path=str(out),
        sheet="Sheet1",
        start_cell="A1",
        data=data5,
    )
    wb = openpyxl.load_workbook(out)
    assert wb["Sheet1"].max_row == 5
    assert wb["Sheet1"].max_column == 5
    assert wb["Sheet1"]["E5"].value == 1


def test_excel_write_range_empty_data(tmp_workdir: Path) -> None:
    """VAL-EXCEL-028: empty data list -> ok=True, workbook still valid."""
    out = tmp_workdir / "empty_data.xlsx"
    excel_create_workbook(path=str(out))
    result = excel_write_range(
        path=str(out),
        sheet="Sheet1",
        start_cell="A1",
        data=[],
    )
    assert result == {"ok": True}
    # Workbook must be reloadable
    wb = openpyxl.load_workbook(out)
    assert "Sheet1" in wb.sheetnames


def test_excel_write_range_malformed_start_cell(tmp_workdir: Path) -> None:
    """VAL-EXCEL-029: bad start_cell -> ERR_CELL_PARSE."""
    out = tmp_workdir / "bad_start.xlsx"
    excel_create_workbook(path=str(out))
    for bad in ("ZZ", "1A", "A0", "foo"):
        with pytest.raises(OfficeMCPError) as exc:
            excel_write_range(
                path=str(out),
                sheet="Sheet1",
                start_cell=bad,
                data=[[1]],
            )
        assert exc.value.code == ERR_CELL_PARSE


def test_excel_write_range_sheet_not_found(tmp_workdir: Path) -> None:
    """VAL-EXCEL-030: unknown sheet -> ERR_SHEET_NOT_FOUND."""
    out = tmp_workdir / "missing_range.xlsx"
    excel_create_workbook(path=str(out))
    with pytest.raises(OfficeMCPError) as exc:
        excel_write_range(
            path=str(out),
            sheet="Missing",
            start_cell="A1",
            data=[[1]],
        )
    assert exc.value.code == ERR_SHEET_NOT_FOUND


# ---------------------------------------------------------------------------
# VAL-EXCEL-031..034 — excel_create_sheet
# ---------------------------------------------------------------------------


def test_excel_create_sheet_appends(tmp_workdir: Path) -> None:
    """VAL-EXCEL-031: append a new sheet 'Data' -> index=1."""
    out = tmp_workdir / "create_sheet.xlsx"
    excel_create_workbook(path=str(out))
    result = excel_create_sheet(path=str(out), name="Data")
    assert result["index"] == 1
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Sheet1", "Data"]


def test_excel_create_sheet_with_spaces(tmp_workdir: Path) -> None:
    """VAL-EXCEL-032: sheet name with spaces is accepted."""
    out = tmp_workdir / "spaces_create.xlsx"
    excel_create_workbook(path=str(out))
    result = excel_create_sheet(path=str(out), name="Annual Report")
    assert isinstance(result["index"], int)
    wb = openpyxl.load_workbook(out)
    assert "Annual Report" in wb.sheetnames


def test_excel_create_sheet_duplicate_rejected(tmp_workdir: Path) -> None:
    """VAL-EXCEL-033: duplicate name -> ERR_INVALID_PARAMS, no change."""
    out = tmp_workdir / "dup.xlsx"
    excel_create_workbook(path=str(out))
    with pytest.raises(OfficeMCPError) as exc:
        excel_create_sheet(path=str(out), name="Sheet1")
    assert exc.value.code == ERR_INVALID_PARAMS
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Sheet1"]


def test_excel_create_sheet_missing_file(tmp_workdir: Path) -> None:
    """VAL-EXCEL-034: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent_create.xlsx"
    with pytest.raises(OfficeMCPError) as exc:
        excel_create_sheet(path=str(out), name="Anything")
    assert exc.value.code == ERR_FILE_NOT_FOUND


# ---------------------------------------------------------------------------
# VAL-EXCEL-035..039 — excel_delete_sheet
# ---------------------------------------------------------------------------


def test_excel_delete_sheet_basic(tmp_workdir: Path) -> None:
    """VAL-EXCEL-035: delete non-last sheet 'Data'."""
    out = tmp_workdir / "delete.xlsx"
    excel_create_workbook(path=str(out))
    excel_create_sheet(path=str(out), name="Data")
    result = excel_delete_sheet(path=str(out), name="Data")
    assert result == {"ok": True}
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Sheet1"]


def test_excel_delete_only_sheet_rejected(tmp_workdir: Path) -> None:
    """VAL-EXCEL-036: refuse to delete the only sheet."""
    out = tmp_workdir / "only.xlsx"
    excel_create_workbook(path=str(out))
    with pytest.raises(OfficeMCPError) as exc:
        excel_delete_sheet(path=str(out), name="Sheet1")
    assert exc.value.code == ERR_INVALID_PARAMS
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Sheet1"]


def test_excel_delete_last_remaining_rejected(tmp_workdir: Path) -> None:
    """VAL-EXCEL-037: refuse to delete the last remaining sheet of a multi-sheet workbook."""
    out = tmp_workdir / "last.xlsx"
    excel_create_workbook(path=str(out), sheet_name="A")
    excel_create_sheet(path=str(out), name="B")
    excel_create_sheet(path=str(out), name="C")
    excel_delete_sheet(path=str(out), name="A")
    excel_delete_sheet(path=str(out), name="B")
    # Now only C remains.
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["C"]
    with pytest.raises(OfficeMCPError) as exc:
        excel_delete_sheet(path=str(out), name="C")
    assert exc.value.code == ERR_INVALID_PARAMS
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["C"]


def test_excel_delete_sheet_not_found(tmp_workdir: Path) -> None:
    """VAL-EXCEL-038: unknown sheet -> ERR_SHEET_NOT_FOUND."""
    out = tmp_workdir / "ghost.xlsx"
    excel_create_workbook(path=str(out))
    excel_create_sheet(path=str(out), name="Data")
    with pytest.raises(OfficeMCPError) as exc:
        excel_delete_sheet(path=str(out), name="Ghost")
    assert exc.value.code == ERR_SHEET_NOT_FOUND
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Sheet1", "Data"]


def test_excel_delete_sheet_missing_file(tmp_workdir: Path) -> None:
    """VAL-EXCEL-039: missing file -> ERR_FILE_NOT_FOUND."""
    out = tmp_workdir / "absent_delete.xlsx"
    with pytest.raises(OfficeMCPError) as exc:
        excel_delete_sheet(path=str(out), name="Sheet1")
    assert exc.value.code == ERR_FILE_NOT_FOUND


# ---------------------------------------------------------------------------
# VAL-EXCEL-040..044 — excel_rename_sheet
# ---------------------------------------------------------------------------


def test_excel_rename_sheet_basic(tmp_workdir: Path) -> None:
    """VAL-EXCEL-040: rename Sheet1 -> Raw."""
    out = tmp_workdir / "rename.xlsx"
    excel_create_workbook(path=str(out))
    result = excel_rename_sheet(path=str(out), old_name="Sheet1", new_name="Raw")
    assert result == {"ok": True}
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Raw"]


def test_excel_rename_sheet_idempotent(tmp_workdir: Path) -> None:
    """VAL-EXCEL-041: renaming to the same name is a no-op."""
    out = tmp_workdir / "idem.xlsx"
    excel_create_workbook(path=str(out))
    excel_create_sheet(path=str(out), name="Data")
    result = excel_rename_sheet(path=str(out), old_name="Data", new_name="Data")
    assert result == {"ok": True}
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Sheet1", "Data"]


def test_excel_rename_sheet_preserves_cells(tmp_workdir: Path) -> None:
    """VAL-EXCEL-042: cell contents are preserved across rename."""
    out = tmp_workdir / "preserve.xlsx"
    excel_create_workbook(path=str(out))
    excel_write_cell(path=str(out), sheet="Sheet1", cell="A1", value="alpha")
    excel_write_cell(path=str(out), sheet="Sheet1", cell="B2", value="beta")
    excel_rename_sheet(path=str(out), old_name="Sheet1", new_name="Raw")
    wb = openpyxl.load_workbook(out)
    assert wb["Raw"]["A1"].value == "alpha"
    assert wb["Raw"]["B2"].value == "beta"


def test_excel_rename_sheet_not_found(tmp_workdir: Path) -> None:
    """VAL-EXCEL-043: unknown old name -> ERR_SHEET_NOT_FOUND."""
    out = tmp_workdir / "missing_old.xlsx"
    excel_create_workbook(path=str(out))
    with pytest.raises(OfficeMCPError) as exc:
        excel_rename_sheet(path=str(out), old_name="Missing", new_name="X")
    assert exc.value.code == ERR_SHEET_NOT_FOUND


def test_excel_rename_sheet_duplicate_target_rejected(tmp_workdir: Path) -> None:
    """VAL-EXCEL-044: renaming to an existing name -> ERR_INVALID_PARAMS, preserved."""
    out = tmp_workdir / "dup_target.xlsx"
    excel_create_workbook(path=str(out))
    excel_create_sheet(path=str(out), name="Sheet2")
    with pytest.raises(OfficeMCPError) as exc:
        excel_rename_sheet(path=str(out), old_name="Sheet1", new_name="Sheet2")
    assert exc.value.code == ERR_INVALID_PARAMS
    wb = openpyxl.load_workbook(out)
    # Both sheets still present, in original order
    assert wb.sheetnames == ["Sheet1", "Sheet2"]


# ---------------------------------------------------------------------------
# Cross-tool / registration sanity
# ---------------------------------------------------------------------------


def test_all_nine_excel_tools_registered() -> None:
    """All 9 tools are registered on the FastMCP singleton."""
    expected = {
        "excel_create_workbook",
        "excel_get_info",
        "excel_list_sheets",
        "excel_read_sheet",
        "excel_write_cell",
        "excel_write_range",
        "excel_create_sheet",
        "excel_delete_sheet",
        "excel_rename_sheet",
    }
    registered = set(mcp._tool_manager._tools)
    assert expected.issubset(registered), (
        f"Missing tools: {expected - registered}"
    )
