"""Shared pytest fixtures for office-mcp tests.

This conftest provides three fixtures used across the suite:

* ``tmp_workdir`` — a per-test scratch directory yielded as a
  ``pathlib.Path``. Tests resolve all paths against it and never write
  to the project root.
* ``libreoffice`` — a session-scoped guard fixture that skips the
  current test with a clear message when LibreOffice (``soffice``) is
  not available. Export tests depend on this fixture.
* ``mcp_client`` — a function-scoped fixture that spawns the
  ``office-mcp`` MCP server as a subprocess over stdio using the
  :mod:`mcp.client.stdio` and :mod:`mcp.client.session` client SDKs,
  runs the ``initialize`` handshake, and yields a synchronous wrapper
  that lets test functions send ``tools/call`` requests. The
  :func:`spawn_client` context-manager helper is also available for
  tests that need a one-off server with a custom environment
  (e.g. ``OFFICE_MCP_DEFAULT_FOLDER``).
"""

from __future__ import annotations

import asyncio
import concurrent.futures
import os
import sys
import threading
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path
from typing import Any

import pytest
from mcp.client.session import ClientSession
from mcp.client.stdio import StdioServerParameters, stdio_client
from mcp.types import CallToolResult

from office_mcp.config import find_libreoffice

# ---------------------------------------------------------------------------
# Project paths
# ---------------------------------------------------------------------------

#: Absolute path to the project root (parent of the ``tests/`` directory).
PROJECT_ROOT: Path = Path(__file__).resolve().parent.parent

#: Absolute path to the venv Python interpreter.
PYTHON_EXE: Path = Path(sys.executable)


# ---------------------------------------------------------------------------
# Existing fixtures
# ---------------------------------------------------------------------------


@pytest.fixture()
def tmp_workdir(tmp_path: Path) -> Iterator[Path]:
    """Yield a fresh temp directory for the current test.

    ``tmp_path`` is pytest's built-in per-test tempdir, which is
    auto-cleaned at session end. We just re-export it under a more
    intention-revealing name and document the contract.
    """
    workdir = tmp_path
    workdir.mkdir(parents=True, exist_ok=True)
    yield workdir


@pytest.fixture(scope="session")
def libreoffice() -> str:
    """Skip the test if ``soffice`` is not installed.

    Returns the absolute path to ``soffice`` so tests can include it
    in subprocess ``env`` if needed.
    """
    path = find_libreoffice()
    if path is None:
        pytest.skip("LibreOffice (soffice) not available on PATH")
    return path


# ---------------------------------------------------------------------------
# MCP client fixture (spawn server via stdio, expose sync tool-call API)
# ---------------------------------------------------------------------------


def _server_env(extra: dict[str, str] | None = None) -> dict[str, str]:
    """Build the environment passed to the server subprocess.

    Always sets ``PYTHONUTF8=1`` and ``PYTHONIOENCODING=utf-8`` so
    Office library output is decoded correctly. Extra variables are
    merged on top.
    """
    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    if extra:
        env.update(extra)
    return env


def make_server_params(
    extra_env: dict[str, str] | None = None,
    cwd: str | os.PathLike[str] | None = None,
) -> StdioServerParameters:
    """Build the ``StdioServerParameters`` for spawning the office-mcp server.

    Public helper so tests (and the :class:`MCPClient` class) can
    consistently build the parameters in one place.
    """
    if not PYTHON_EXE.is_file():  # pragma: no cover - sanity
        raise RuntimeError(
            f"Python interpreter not found at {PYTHON_EXE!s}. "
            "Run init.sh to create the venv."
        )
    return StdioServerParameters(
        command=str(PYTHON_EXE),
        args=["server.py"],
        env=_server_env(extra_env),
        cwd=str(cwd) if cwd is not None else str(PROJECT_ROOT),
    )


def unwrap_payload(result: CallToolResult) -> Any:
    """Return the inner payload from a ``CallToolResult``.

    FastMCP wraps list-returning tools in ``{"result": [...]}`` inside
    ``structuredContent`` (the standard JSON-RPC framing does not
    permit a top-level array). Dict-returning tools come through
    unmodified. ``None`` is returned when ``structuredContent`` is
    absent.
    """
    payload = result.structuredContent
    if isinstance(payload, dict) and set(payload.keys()) == {"result"}:
        return payload["result"]
    return payload


class MCPClient:
    """Synchronous wrapper around the async MCP client SDK.

    The :mod:`mcp` client SDK is fully asynchronous: spawning the
    server via :func:`mcp.client.stdio.stdio_client` and sending
    ``initialize`` / ``tools/list`` / ``tools/call`` requests all use
    ``async``/``await``. To let integration tests stay synchronous,
    this class runs a **persistent event loop on a background
    daemon thread** and uses
    :func:`asyncio.run_coroutine_threadsafe` to schedule coroutines
    from the test thread.

    Implementation note
    -------------------
    The MCP stdio transport uses an :mod:`anyio` task group, which
    requires ``__aenter__`` and ``__aexit__`` to run in the **same
    task**. To satisfy that constraint, the entire session lifecycle
    (open stdio, ``initialize``, ``list_tools``, all ``call_tool``
    invocations, and teardown) is driven by a single long-running
    worker coroutine on the background loop. ``call_tool`` from the
    test thread schedules the call as an :class:`asyncio.Task` on the
    same loop; the task inherits the worker's anyio task-group
    context, so the cancel scope stays valid.

    Lifecycle
    ---------
    * :meth:`start` (called by :meth:`__enter__` or :func:`spawn_client`)
      spawns the subprocess, opens the stdio transport, runs the
      ``initialize`` handshake, and caches the tool list.
    * :meth:`call_tool` is a blocking call that schedules
      ``ClientSession.call_tool`` on the persistent loop and returns
      the full :class:`mcp.types.CallToolResult`.
    * :meth:`close` (called by :meth:`__exit__` or on garbage
      collection) shuts the session, the stdio transport, the
      event loop, and joins the background thread. The server
      subprocess is terminated deterministically — there are no
      zombie processes after a test run.
    """

    #: Default timeout (seconds) for a single ``tools/call`` round-trip.
    DEFAULT_CALL_TIMEOUT: float = 120.0

    #: Default timeout (seconds) for the initial ``initialize`` handshake.
    DEFAULT_INIT_TIMEOUT: float = 30.0

    def __init__(
        self,
        params: StdioServerParameters,
        *,
        call_timeout: float = DEFAULT_CALL_TIMEOUT,
        init_timeout: float = DEFAULT_INIT_TIMEOUT,
    ) -> None:
        self._params = params
        self._call_timeout = call_timeout
        self._init_timeout = init_timeout

        # Background event loop + thread. The loop is created on the
        # main thread; ``run_forever`` is invoked from the
        # background thread. ``asyncio.run_coroutine_threadsafe`` is
        # the documented cross-thread API for this pattern.
        self._loop: asyncio.AbstractEventLoop = asyncio.new_event_loop()
        self._thread = threading.Thread(
            target=self._run_loop_forever,
            name=f"mcp-client-loop-{id(self)}",
            daemon=True,
        )
        self._started = False
        self._closed = False

        # MCP state populated by the worker coroutine.
        self._server_name: str | None = None
        self._tool_names: list[str] = []
        self._init_error: BaseException | None = None
        self._ready_event = threading.Event()
        self._shutdown_event = threading.Event()

    # -- Thread / loop plumbing -------------------------------------------

    def _run_loop_forever(self) -> None:
        try:
            asyncio.set_event_loop(self._loop)
            # Schedule the worker on the loop. The worker is a single
            # long-running coroutine that owns the entire MCP session
            # lifecycle (so anyio's cancel-scope invariants are
            # respected).
            self._loop.create_task(self._worker())
            self._loop.run_forever()
        except Exception:  # pragma: no cover - shutdown path
            pass
        finally:
            # Cancel any tasks that didn't finish.
            try:
                pending = asyncio.all_tasks(self._loop)
                for task in pending:
                    task.cancel()
            except Exception:  # pragma: no cover
                pass

    def start(self) -> None:
        """Spawn the server, open stdio, run ``initialize``.

        Idempotent — calling ``start`` on an already-started client is
        a no-op. Raises whatever error the worker encountered (or a
        :class:`concurrent.futures.TimeoutError` if the handshake
        didn't complete within :attr:`init_timeout`).
        """
        if self._started:
            return
        self._thread.start()
        if not self._ready_event.wait(timeout=self._init_timeout):
            self._init_error = concurrent.futures.TimeoutError(
                f"MCP initialize handshake did not complete within "
                f"{self._init_timeout}s"
            )
        if self._init_error is not None:
            try:
                self.close()
            except Exception:  # pragma: no cover - cleanup
                pass
            raise self._init_error
        self._started = True

    async def _worker(self) -> None:
        """Long-running coroutine that owns the MCP session.

        Opens the stdio transport, runs ``initialize``, and yields
        via ``await self._shutdown_event.wait()`` (which is an
        :class:`asyncio.Event` polled in a busy-loop) until
        :meth:`close` requests shutdown. ``call_tool`` from the test
        thread schedules a new :class:`asyncio.Task` on this same
        loop; that task runs in the worker's task-group context.

        When shutdown is signaled, the worker performs its teardown
        (closes the session and transport) and then schedules
        ``self._loop.stop()`` so that ``run_forever`` returns on
        the background thread.
        """
        try:
            # The whole lifecycle (open, calls, close) runs inside
            # this single coroutine / task, so anyio's cancel-scope
            # invariants are satisfied.
            self._stdio_cm = stdio_client(self._params)
            read, write = await self._stdio_cm.__aenter__()
            self._session_cm = ClientSession(read, write)
            self._session = await self._session_cm.__aenter__()
            init_result = await self._session.initialize()
            self._server_name = init_result.serverInfo.name
            tools_list = await self._session.list_tools()
            self._tool_names = [t.name for t in tools_list.tools]
            self._ready_event.set()

            # Keep the worker alive until shutdown is requested.
            while not self._shutdown_event.is_set():
                await asyncio.sleep(0.02)
        except BaseException as exc:  # noqa: BLE001
            if not self._ready_event.is_set():
                self._init_error = exc
                self._ready_event.set()
        finally:
            # Teardown: best-effort, never raises.
            try:
                if getattr(self, "_session_cm", None) is not None:
                    await self._session_cm.__aexit__(None, None, None)
            except Exception:  # pragma: no cover
                pass
            try:
                if getattr(self, "_stdio_cm", None) is not None:
                    await self._stdio_cm.__aexit__(None, None, None)
            except Exception:  # pragma: no cover
                pass
            # Schedule loop.stop() so the background thread's
            # ``run_forever`` returns. ``call_soon`` queues the
            # callback; the loop will run it after the worker's
            # teardown ``await``s have completed.
            try:
                self._loop.call_soon(self._loop.stop)
            except Exception:  # pragma: no cover
                pass

    # -- Public sync API --------------------------------------------------

    @property
    def server_name(self) -> str:
        if not self._started:
            raise RuntimeError("MCPClient.start() must be called first")
        return self._server_name or ""

    @property
    def tool_names(self) -> list[str]:
        if not self._started:
            raise RuntimeError("MCPClient.start() must be called first")
        return list(self._tool_names)

    def call_tool(
        self,
        name: str,
        arguments: dict[str, Any] | None = None,
        *,
        timeout: float | None = None,
    ) -> CallToolResult:
        """Send a ``tools/call`` request and block for the response.

        Returns the full :class:`mcp.types.CallToolResult` so the
        caller can inspect ``isError``, ``structuredContent``, and
        ``content`` as needed. Use :func:`unwrap_payload` to extract
        the inner data from ``structuredContent`` (handling the
        list-in-dict wrapping that FastMCP applies).
        """
        if not self._started:
            raise RuntimeError("MCPClient.start() must be called first")
        session = self._session
        coro = session.call_tool(name, arguments or {})
        future = asyncio.run_coroutine_threadsafe(coro, self._loop)
        return future.result(timeout=timeout or self._call_timeout)

    def payload(
        self,
        name: str,
        arguments: dict[str, Any] | None = None,
        *,
        timeout: float | None = None,
    ) -> Any:
        """Convenience: call a tool and return the unwrapped payload.

        Equivalent to ``unwrap_payload(client.call_tool(name, args))``.
        """
        return unwrap_payload(self.call_tool(name, arguments, timeout=timeout))

    # -- Context manager + teardown --------------------------------------

    def __enter__(self) -> "MCPClient":
        self.start()
        return self

    def __exit__(self, *exc: object) -> None:
        self.close()

    def close(self) -> None:
        """Tear down the session, transport, event loop, and thread.

        Safe to call multiple times. The server subprocess is
        deterministically terminated by the stdio transport's
        ``__aexit__`` (which closes the pipes; the server reads EOF
        and exits cleanly).
        """
        if self._closed:
            return
        self._closed = True
        # Signal the worker to shut down. The worker then calls
        # ``self._loop.stop()`` which causes ``run_forever`` to
        # return on the background thread.
        self._shutdown_event.set()
        if not self._thread.is_alive():
            return
        # Wait for the worker to finish its teardown and the loop to
        # stop. The worker exits quickly once ``_shutdown_event`` is
        # set; ``run_forever`` returns on the next loop tick.
        self._thread.join(timeout=10.0)
        if self._thread.is_alive():  # pragma: no cover - shutdown path
            # Force-stop the loop and join.
            try:
                self._loop.call_soon_threadsafe(self._loop.stop)
            except Exception:
                pass
            self._thread.join(timeout=5.0)
        # Final cleanup: cancel anything left and close the loop.
        try:
            if not self._loop.is_closed():
                self._loop.run_until_complete(self._loop.shutdown_asyncgens())
        except Exception:  # pragma: no cover
            pass
        try:
            if not self._loop.is_closed():
                self._loop.close()
        except Exception:  # pragma: no cover
            pass


@contextmanager
def spawn_client(
    extra_env: dict[str, str] | None = None,
    cwd: str | os.PathLike[str] | None = None,
) -> Iterator[MCPClient]:
    """Spawn a one-off MCP server and yield a sync :class:`MCPClient`.

    Use this from a test when the server needs a custom environment
    (e.g. ``OFFICE_MCP_DEFAULT_FOLDER``) or a custom working directory.
    The client is closed automatically on context exit; the
    subprocess is reaped before the test continues.
    """
    params = make_server_params(extra_env=extra_env, cwd=cwd)
    client = MCPClient(params)
    try:
        client.start()
        yield client
    finally:
        client.close()


@pytest.fixture()
def mcp_client() -> Iterator[MCPClient]:
    """Function-scoped MCP client fixture.

    Spawns the ``office-mcp`` server via :mod:`mcp.client.stdio`,
    opens a :class:`mcp.client.session.ClientSession`, runs the
    ``initialize`` handshake, and yields a :class:`MCPClient` whose
    :meth:`MCPClient.call_tool` method sends ``tools/call`` requests
    and returns the full :class:`mcp.types.CallToolResult`.

    On teardown the session, transport, background event loop, and
    server subprocess are all closed deterministically — no zombie
    processes remain after the test run.

    Tests that need to spawn a server with a custom environment
    (e.g. ``OFFICE_MCP_DEFAULT_FOLDER``) should use the
    :func:`spawn_client` context manager instead.
    """
    client = MCPClient(make_server_params())
    try:
        client.start()
        yield client
    finally:
        client.close()
