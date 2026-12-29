"""Rules for local runtime overrides shared by the desktop and CLI."""

from __future__ import annotations

import os
import re
from pathlib import Path, PurePath, PureWindowsPath
from string import ascii_letters

_DRIVE_ROOTS = {f"{letter}:\\": f"{letter}:\\" for letter in ascii_letters}


def _checked_anchor(anchor: str, library: bool) -> str:
    if anchor in _DRIVE_ROOTS:
        return _DRIVE_ROOTS[anchor]
    if anchor == "/":
        return "/"
    if library and anchor == "//":
        return "//"
    # UNC requires a normal server and share, never a device namespace.
    if library and re.fullmatch(r'\\\\[\w-][\w.-]*\\[^\\/:*?"<>|\x00-\x1f]+\\', anchor):
        if not anchor[:-1].endswith((" ", ".")):
            return anchor
    raise ValueError("Expected a local drive or a valid library share")


def checked_local_path(raw: PurePath, *, library: bool = False) -> Path:
    """Validate the selected path lexically before probing the filesystem."""
    if not library and (not raw.is_absolute() or ".." in raw.parts):
        raise ValueError("Runtime overrides require absolute paths without '..'")
    components = []
    for index, part in enumerate(raw.parts):
        if index == 0 and raw.anchor:
            components.append(_checked_anchor(part, library))
            continue
        if any(ord(char) < 32 for char in part):
            raise ValueError("Control character in path")
        if (
            isinstance(raw, PureWindowsPath)
            and part != ".."
            and (
                ":" in part
                or part.endswith((" ", "."))
                or re.fullmatch(
                    r"(?i)(?:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\..*)?", part
                )
            )
        ):
            raise ValueError("Ambiguous Windows path component")
        components.append(part)
    return Path(*components)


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
