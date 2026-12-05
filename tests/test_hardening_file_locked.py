"""Tests for file-lock hardening (m6-hardening).

These tests verify the ``save_with_lock_check`` helper in
:mod:`office_mcp.paths` and that every save path (Word, Excel,
PowerPoint) routes through it.

Background
----------
When an Office file is open in Word/Excel/PowerPoint (or any other
application holding an exclusive lock), the underlying ``save()``
call fails with a platform-specific error:

* On **Windows**, ``python-docx``, ``openpyxl`` and ``python-pptx``
  typically raise :class:`PermissionError` with ``WinError 32`` ("The
  process cannot access the file because it is being used by another
  process").
* On **POSIX**, the same situation raises :class:`PermissionError`
  with ``errno=13`` (``EACCES``).
* A few library versions wrap the underlying OS error in a bare
  :class:`OSError` with ``errno=13`` instead of :class:`PermissionError`.

The helper catches all three forms and translates them into a
structured :class:`OfficeMCPError` with ``ERR_FILE_LOCKED`` so the
agent gets a clear "close the file and retry" message instead of a
500 from a raw library exception.

What we test
------------
1. The helper itself catches ``PermissionError`` and
   ``OSError(errno=13)`` and re-raises as ``ERR_FILE_LOCKED`` with the
   absolute path in ``details``.
2. The helper is wired into all three save paths:

   * Word → :func:`office_mcp.word_tools.word_create_document`
     (also exercises ``_save_docx``)
   * Excel → :func:`office_mcp.excel_tools.excel_create_workbook`
     (also exercises ``_save_xlsx``)
   * PowerPoint → :func:`office_mcp.pptx_tools.pptx_create_presentation`
     (also exercises ``_save_pptx``)

Each format-level test monkey-patches the library's ``save`` method to
raise :class:`PermissionError` and asserts the tool raises
``OfficeMCPError(ERR_FILE_LOCKED, ...)`` with the absolute path in
``details``.
"""

from __future__ import annotations

import sys
from pathlib import Path

import pytest

# Make the project root importable so ``import server`` works regardless
# of where pytest is invoked from.
_PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

from office_mcp import paths  # noqa: E402
from office_mcp.errors import ERR_FILE_LOCKED, OfficeMCPError  # noqa: E402


# ---------------------------------------------------------------------------
# Direct helper tests (white-box)
# ---------------------------------------------------------------------------


def test_save_with_lock_check_catches_permission_error(tmp_path: Path) -> None:
    """A ``PermissionError`` from ``save_fn`` becomes ``ERR_FILE_LOCKED``."""
    target = tmp_path / "locked.docx"

    def boom() -> None:
        raise PermissionError("[WinError 32] The process cannot access the "
                              "file because it is being used by another process")

    with pytest.raises(OfficeMCPError) as exc_info:
        paths.save_with_lock_check(target, boom)

    err = exc_info.value
    assert err.code == ERR_FILE_LOCKED
    assert "locked" in err.message.lower()
    # The absolute (resolved) path must be in details.
    assert err.details.get("path") == str(target.resolve())


def test_save_with_lock_check_catches_os_error_13(tmp_path: Path) -> None:
    """An ``OSError`` with ``errno=13`` (EACCES) becomes ``ERR_FILE_LOCKED``."""
    target = tmp_path / "locked.xlsx"

    def boom() -> None:
        # A bare OSError wrapping EACCES — some libraries do this instead
        # of raising PermissionError directly.
        raise OSError(13, "Permission denied")

    with pytest.raises(OfficeMCPError) as exc_info:
        paths.save_with_lock_check(target, boom)

    err = exc_info.value
    assert err.code == ERR_FILE_LOCKED
    assert err.details.get("path") == str(target.resolve())


def test_save_with_lock_check_passes_through_other_errors(tmp_path: Path) -> None:
    """Non-lock errors propagate unchanged (the helper does not swallow them)."""
    target = tmp_path / "ok.docx"

    def boom() -> None:
        raise ValueError("some other problem")

    with pytest.raises(ValueError) as exc_info:
        paths.save_with_lock_check(target, boom)
    assert "some other problem" in str(exc_info.value)


def test_save_with_lock_check_returns_save_fn_result(tmp_path: Path) -> None:
    """On success, the helper returns whatever ``save_fn`` returned."""
    target = tmp_path / "ok.docx"

    def save_ok() -> str:
        return "saved"

    result = paths.save_with_lock_check(target, save_ok)
    assert result == "saved"


def test_save_with_lock_check_handles_permission_error_subclass(
    tmp_path: Path,
) -> None:
    """Subclasses of ``PermissionError`` are also caught."""
    target = tmp_path / "locked.pptx"

    class MyPermissionDenied(PermissionError):
        pass

    with pytest.raises(OfficeMCPError) as exc_info:
        paths.save_with_lock_check(target, lambda: (_ for _ in ()).throw(
            MyPermissionDenied("custom permission subclass")
        ))

    assert exc_info.value.code == ERR_FILE_LOCKED


# ---------------------------------------------------------------------------
# Integration tests — one per Office format
# ---------------------------------------------------------------------------


def test_word_create_document_raises_err_file_locked(
    tmp_workdir: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Word: a locked save surfaces as ``ERR_FILE_LOCKED`` with absolute path."""
    from docx import Document
    from docx.document import Document as DocumentObject

    from office_mcp import word_tools

    out = tmp_workdir / "doc.docx"

    # Patch Document.save to simulate a held lock.
    real_save = DocumentObject.save

    def locked_save(self, path):  # type: ignore[override]
        if Path(str(path)).resolve() == out.resolve():
            raise PermissionError(
                "[WinError 32] The process cannot access the file because "
                "it is being used by another process"
            )
        return real_save(self, path)

    monkeypatch.setattr(DocumentObject, "save", locked_save)

    with pytest.raises(OfficeMCPError) as exc_info:
        word_tools.word_create_document(path=str(out))

    err = exc_info.value
    assert err.code == ERR_FILE_LOCKED
    assert "locked" in err.message.lower()
    assert err.details.get("path") == str(out.resolve())
    # File should NOT have been written.
    assert not out.exists() or out.stat().st_size == 0


def test_excel_create_workbook_raises_err_file_locked(
    tmp_workdir: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Excel: a locked save surfaces as ``ERR_FILE_LOCKED`` with absolute path."""
    from openpyxl import Workbook as OpenpyxlWorkbook
    from openpyxl.workbook import Workbook as WorkbookType

    from office_mcp import excel_tools

    out = tmp_workdir / "book.xlsx"

    real_save = WorkbookType.save

    def locked_save(self, path):  # type: ignore[override]
        if Path(str(path)).resolve() == out.resolve():
            raise PermissionError(
                "[WinError 32] The process cannot access the file because "
                "it is being used by another process"
            )
        return real_save(self, path)

    monkeypatch.setattr(WorkbookType, "save", locked_save)

    # excel_create_workbook refuses to overwrite; we are creating fresh.
    with pytest.raises(OfficeMCPError) as exc_info:
        excel_tools.excel_create_workbook(path=str(out))

    err = exc_info.value
    assert err.code == ERR_FILE_LOCKED
    assert "locked" in err.message.lower()
    assert err.details.get("path") == str(out.resolve())


def test_pptx_create_presentation_raises_err_file_locked(
    tmp_workdir: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """PowerPoint: a locked save surfaces as ``ERR_FILE_LOCKED`` with abs path."""
    from pptx import Presentation as PptxPresentation
    from pptx.presentation import Presentation as PresentationType

    from office_mcp import pptx_tools

    out = tmp_workdir / "deck.pptx"

    real_save = PresentationType.save

    def locked_save(self, path):  # type: ignore[override]
        if Path(str(path)).resolve() == out.resolve():
            raise PermissionError(
                "[WinError 32] The process cannot access the file because "
                "it is being used by another process"
            )
        return real_save(self, path)

    monkeypatch.setattr(PresentationType, "save", locked_save)

    with pytest.raises(OfficeMCPError) as exc_info:
        pptx_tools.pptx_create_presentation(path=str(out))

    err = exc_info.value
    assert err.code == ERR_FILE_LOCKED
    assert "locked" in err.message.lower()
    assert err.details.get("path") == str(out.resolve())
