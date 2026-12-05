"""Tests for the foundation milestone: config, paths, errors.

These tests exercise the three small infrastructure modules created
in the foundation feature. They verify:

* ``config.get_default_folder`` honours ``OFFICE_MCP_DEFAULT_FOLDER``
  and falls back to the current working directory.
* ``config.find_libreoffice`` returns a string (on this machine) and
  accepts the ``OFFICE_MCP_SOFFICE`` override.
* ``paths.resolve_path`` handles absolute paths, relative paths, and
  the optional ``folder`` argument.
* ``errors.OfficeMCPError`` is raise-able / catchable, carries the
  code/message/details contract, and the ``ERR_*`` constants are
  within the JSON-RPC server-error window.
* The FastMCP singleton from ``server`` is named ``office-mcp`` and
  imports cleanly.
"""

from __future__ import annotations

import importlib
import os
import sys
from pathlib import Path

import pytest

# Make the project root importable so ``import server`` works regardless
# of where pytest is invoked from.
_PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

from office_mcp import config, errors, paths  # noqa: E402
from office_mcp.errors import (  # noqa: E402
    ERR_CELL_PARSE,
    ERR_DISK_FULL,
    ERR_EXPORT_FAILED,
    ERR_FILE_LOCKED,
    ERR_FILE_NOT_FOUND,
    ERR_INVALID_PARAMS,
    ERR_LIBREOFFICE_MISSING,
    ERR_SHEET_NOT_FOUND,
    ERR_UNSUPPORTED_FMT,
    OfficeMCPError,
)


# ---------------------------------------------------------------------------
# config.get_default_folder
# ---------------------------------------------------------------------------


def test_get_default_folder_returns_path(monkeypatch: pytest.MonkeyPatch) -> None:
    """Without an env var, the default folder is the server CWD."""
    monkeypatch.delenv("OFFICE_MCP_DEFAULT_FOLDER", raising=False)
    result = config.get_default_folder()
    assert isinstance(result, Path)
    assert result.is_absolute()


def test_get_default_folder_honours_env_var(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """The env var, when set, wins over the CWD fallback."""
    target = tmp_path / "default-folder"
    monkeypatch.setenv("OFFICE_MCP_DEFAULT_FOLDER", str(target))
    result = config.get_default_folder()
    assert result == target.resolve()
    assert result.is_dir()


def test_get_default_folder_creates_missing_dir(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """A non-existent default folder is created on demand."""
    target = tmp_path / "nested" / "deeper" / "default"
    assert not target.exists()
    monkeypatch.setenv("OFFICE_MCP_DEFAULT_FOLDER", str(target))
    result = config.get_default_folder()
    assert result == target.resolve()
    assert result.is_dir()


# ---------------------------------------------------------------------------
# config.find_libreoffice
# ---------------------------------------------------------------------------


def test_find_libreoffice_returns_string_or_none() -> None:
    """Returns either a ``str`` (absolute path) or ``None``."""
    result = config.find_libreoffice()
    assert result is None or isinstance(result, str)
    if result is not None:
        assert Path(result).is_absolute()


def test_find_libreoffice_honours_env_override(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """``OFFICE_MCP_SOFFICE`` overrides auto-detection when it points to a real file."""
    fake = tmp_path / "fake_soffice.exe"
    fake.write_bytes(b"")
    monkeypatch.setenv("OFFICE_MCP_SOFFICE", str(fake))
    result = config.find_libreoffice()
    assert result == str(fake.resolve())


def test_find_libreoffice_env_override_ignored_if_missing(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """A non-existent override is silently ignored (falls through)."""
    monkeypatch.setenv("OFFICE_MCP_SOFFICE", str(tmp_path / "nope.exe"))
    # Should not raise; should fall through to PATH or candidates.
    result = config.find_libreoffice()
    assert result is None or isinstance(result, str)


# ---------------------------------------------------------------------------
# paths.resolve_path
# ---------------------------------------------------------------------------


def test_resolve_path_absolute_passthrough() -> None:
    """Absolute paths are returned as-is (after ``.resolve()``)."""
    p = Path("C:/Windows" if sys.platform == "win32" else "/tmp").resolve()
    out = paths.resolve_path(str(p))
    assert out.is_absolute()
    assert out == p


def test_resolve_path_relative_uses_default_folder(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Relative paths are joined with the default folder."""
    monkeypatch.setenv("OFFICE_MCP_DEFAULT_FOLDER", str(tmp_path))
    out = paths.resolve_path("subdir/file.docx")
    assert out == (tmp_path / "subdir" / "file.docx").resolve()
    assert out.is_absolute()


def test_resolve_path_relative_with_explicit_folder(tmp_path: Path) -> None:
    """An explicit ``folder`` argument overrides the default folder."""
    base = tmp_path / "alt"
    base.mkdir()
    out = paths.resolve_path("hello.docx", folder=base)
    assert out == (base / "hello.docx").resolve()


def test_resolve_path_empty_string_raises() -> None:
    """An empty / whitespace-only path is rejected."""
    with pytest.raises(ValueError):
        paths.resolve_path("")


def test_resolve_path_pathlib_input() -> None:
    """A ``Path`` is accepted in addition to ``str``."""
    p = Path(__file__).resolve()
    out = paths.resolve_path(p)
    assert out == p


# ---------------------------------------------------------------------------
# errors.OfficeMCPError
# ---------------------------------------------------------------------------


def test_office_mcp_error_raises_and_catches() -> None:
    """OfficeMCPError is a normal Exception subclass."""
    with pytest.raises(OfficeMCPError) as exc:
        raise OfficeMCPError(-32004, "test")
    assert exc.value.code == -32004
    assert exc.value.message == "test"
    assert exc.value.details == {}


def test_office_mcp_error_can_be_caught_as_exception() -> None:
    """OfficeMCPError is also a regular Exception (catchable as ``except Exception``)."""
    with pytest.raises(Exception) as exc:
        raise OfficeMCPError(-32004, "test")
    assert isinstance(exc.value, OfficeMCPError)


def test_office_mcp_error_details_default_to_empty_dict() -> None:
    """``details`` defaults to ``{}`` and is always a dict."""
    err = OfficeMCPError(-32001, "missing")
    assert err.details == {}
    assert isinstance(err.details, dict)


def test_office_mcp_error_details_are_copied() -> None:
    """The ``details`` dict is copied on construction (caller mutations are safe)."""
    original = {"key": "value"}
    err = OfficeMCPError(-32001, "x", original)
    original["key"] = "mutated"
    assert err.details == {"key": "value"}


def test_office_mcp_error_to_dict() -> None:
    """``to_dict`` returns a JSON-serialisable payload."""
    err = OfficeMCPError(-32004, "bad input", {"field": "x"})
    payload = err.to_dict()
    assert payload == {"code": -32004, "message": "bad input", "details": {"field": "x"}}


def test_error_codes_are_in_jsonrpc_server_window() -> None:
    """All ``ERR_*`` codes lie in the JSON-RPC server-error window (``-32099..-32000``)."""
    for code in (
        ERR_FILE_NOT_FOUND,
        ERR_FILE_LOCKED,
        ERR_UNSUPPORTED_FMT,
        ERR_INVALID_PARAMS,
        ERR_EXPORT_FAILED,
        ERR_LIBREOFFICE_MISSING,
        ERR_SHEET_NOT_FOUND,
        ERR_CELL_PARSE,
        ERR_DISK_FULL,
    ):
        assert -32099 <= code <= -32000, f"code {code} outside server-error window"


def test_error_codes_match_contract() -> None:
    """Each ``ERR_*`` constant equals the value documented in validation-contract.md."""
    assert ERR_FILE_NOT_FOUND == -32001
    assert ERR_FILE_LOCKED == -32002
    assert ERR_UNSUPPORTED_FMT == -32003
    assert ERR_INVALID_PARAMS == -32004
    assert ERR_EXPORT_FAILED == -32005
    assert ERR_LIBREOFFICE_MISSING == -32006
    assert ERR_SHEET_NOT_FOUND == -32007
    assert ERR_CELL_PARSE == -32008
    assert ERR_DISK_FULL == -32009


# ---------------------------------------------------------------------------
# Server singleton
# ---------------------------------------------------------------------------


def test_server_module_imports_and_mcp_named() -> None:
    """``from server import mcp`` works and ``mcp.name == 'office-mcp'``."""
    server = importlib.import_module("server")
    assert server.mcp.name == "office-mcp"


def test_tool_modules_importable() -> None:
    """All four tool modules can be imported without error."""
    for mod in (
        "office_mcp.word_tools",
        "office_mcp.excel_tools",
        "office_mcp.pptx_tools",
        "office_mcp.general_tools",
    ):
        importlib.import_module(mod)
