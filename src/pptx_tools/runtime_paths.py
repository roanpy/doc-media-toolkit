"""Rules for local runtime overrides shared by the desktop and CLI."""

from __future__ import annotations

import os
import re
from pathlib import Path, PurePath, PureWindowsPath


def _checked_anchor(raw: PurePath, library: bool) -> Path:
    if not raw.anchor:
        return Path()
    if isinstance(raw, PureWindowsPath):
        drive = re.fullmatch(r"[A-Za-z]:\\", raw.anchor)
        if drive:
            return Path(drive[0])
        if library:
            # UNC requires a normal server and share, never a device namespace.
            share = re.fullmatch(
                r'\\\\[\w-][\w.-]*\\[^\\/:*?"<>|\x00-\x1f]+\\', raw.anchor
            )
            if share and not raw.drive.endswith((" ", ".")):
                return Path(share[0])
    elif raw.anchor == "/":
        return Path("/")
    elif library and raw.anchor == "//":
        return Path("//")
    raise ValueError("Expected a local drive or a valid library share")


def checked_local_path(raw: PurePath, *, library: bool = False) -> Path:
    """Validate the selected path lexically before probing the filesystem."""
    if not library and (not raw.is_absolute() or ".." in raw.parts):
        raise ValueError("Runtime overrides require absolute paths without '..'")
    result = _checked_anchor(raw, library)
    for part in raw.parts[1 if raw.anchor else 0 :]:
        if any(ord(char) < 32 for char in part):
            raise ValueError("Control character in path")
        if (
            isinstance(raw, PureWindowsPath)
            and part != ".."
            and (":" in part or part.endswith((" ", ".")))
        ):
            raise ValueError("Ambiguous Windows path component")
        result /= part
    return result


def absolute_env_path(key: str) -> Path | None:
    """Never interpret a relative override against a document's working directory."""
    value = os.environ.get(key, "").strip()
    try:
        return checked_local_path(PurePath(value))
    except ValueError:
        return None


_TOOL_NAMES = {
    "FFMPEG": {"ffmpeg", "ffmpeg.exe"},
    "FFPROBE": {"ffprobe", "ffprobe.exe"},
    "SOFFICE": {"soffice", "libreoffice", "soffice.com", "soffice.exe"},
    "WPS": {"wps", "wpp", "wps.exe", "wpp.exe", "ksolaunch.exe"},
}


def executable_override(key: str) -> Path | None:
    path = absolute_env_path(key)
    tool = key.rsplit("_", 1)[-1]
    names = _TOOL_NAMES.get("WPS" if tool == "WPP" else tool, ())
    if path is None or path.name.lower() not in names:
        return None
    if not path.is_file() or not os.access(path, os.X_OK):
        return None
    if os.name == "nt" and path.suffix.lower() not in {".exe", ".com"}:
        return None
    return path
