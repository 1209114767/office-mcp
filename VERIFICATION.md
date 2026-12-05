# Verification (2026-12-05)

- Fresh Python 3.12 environment: dependency installation and non-editable package build/install passed.
- Installed distribution includes the `office-mcp = server:main` entry point and `LICENSE`.
- `python smoke_server.py`: installed executable started in a temporary working directory; MCP initialize, 47-tool listing, and empty-directory `list_documents` call passed.
- `python -m pytest -q`: **299 passed, 22 skipped**, 27.15 seconds.
- Skips are LibreOffice-dependent export/integration checks; LibreOffice was unavailable. PDF and those HTML conversion paths remain unverified in this environment.
- `python -m pyflakes office_mcp server.py smoke_server.py`: passed.
- Release source excludes all original binary examples, environments and generated metadata. Tests generate synthetic temporary files.
- Pattern checks found no source workstation user path, private LAN IP, common API token format, or private-key block in intended source files. This is a bounded scan, not proof of all possible secrets or ownership.
- PyPI CDN timed out during initial installation. Dependencies were subsequently installed from the public Tsinghua PyPI mirror. No application services were contacted.
