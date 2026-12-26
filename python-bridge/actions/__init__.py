from __future__ import annotations

# Explicit imports guarantee static registration for both runtime and PyInstaller builds.
from actions import excel_actions as _excel_actions  # noqa: F401
from actions import ppt_actions as _ppt_actions      # noqa: F401
from actions import word_actions as _word_actions    # noqa: F401
