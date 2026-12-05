"""Exercise the installed entry point independently of the source directory."""
import asyncio
import os
from pathlib import Path
import sys
import tempfile
from mcp.client.session import ClientSession
from mcp.client.stdio import StdioServerParameters, stdio_client

async def main():
    executable = Path(sys.executable).parent / ('office-mcp.exe' if os.name == 'nt' else 'office-mcp')
    with tempfile.TemporaryDirectory(prefix='office-mcp-smoke-') as folder:
        params = StdioServerParameters(command=str(executable), args=[], cwd=folder,
            env={**os.environ, 'PYTHONUTF8': '1', 'PYTHONIOENCODING': 'utf-8'})
        async with stdio_client(params) as (read, write):
            async with ClientSession(read, write) as session:
                initialized = await session.initialize()
                assert initialized.serverInfo.name == 'office-mcp'
                listed = await session.list_tools()
                assert len(listed.tools) == 47
                result = await session.call_tool('list_documents', {'folder': folder})
                assert not result.isError
                payload = result.structuredContent
                if isinstance(payload, dict):
                    payload = payload.get('result', payload)
                assert payload == []
    print('OK: installed entry point, initialize, 47 tools, list_documents')

if __name__ == '__main__':
    asyncio.run(main())
