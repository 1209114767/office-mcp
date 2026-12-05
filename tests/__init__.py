"""office-mcp test suite.

This ``__init__`` makes ``tests`` an importable package so we can pull
shared helpers from ``conftest.py`` (e.g. in test modules that are
added later). It can also expose pytest markers if we add custom ones.
"""

# Ensure the project root is on sys.path so ``import server`` works
# when pytest is invoked from any working directory.
import sys
from pathlib import Path

_ROOT = Path(__file__).resolve().parent.parent
if str(_ROOT) not in sys.path:
    sys.path.insert(0, str(_ROOT))
