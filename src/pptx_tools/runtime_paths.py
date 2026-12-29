"""Rules for local runtime overrides shared by the desktop and CLI."""

from __future__ import annotations

import os
from pathlib import Path


def absolute_env_path(key: str) -> Path | None:
    """Never interpret a relative override against a document's working directory."""
    value = os.environ.get(key, "").strip()
    if not value:
        return None
    try:
        path = Path(value).expanduser()
    except (RuntimeError, ValueError):
        return None
    if not path.is_absolute() or ".." in path.parts:
        return None
    return path


def executable_override(key: str) -> Path | None:
    path = absolute_env_path(key)
    if path is None or not path.is_file() or not os.access(path, os.X_OK):
        return None
    if os.name == "nt" and path.suffix.lower() not in {".exe", ".com"}:
        return None
    return path
