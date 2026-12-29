from __future__ import annotations

import os
import shutil
import subprocess
import sys
from pathlib import Path

from pptx_tools.runtime_paths import executable_override

from .process_utils import hidden_console_kwargs, run_process, subprocess_text_kwargs


def find_media_binary(
    name: str,
    roots: list[Path],
    override_keys: tuple[str, ...],
    *,
    strict: bool = False,
) -> str | None:
    """Prefer explicit overrides, then bundled tools, then system PATH."""
    for key in override_keys:
        if not os.environ.get(key, "").strip():
            continue
        override = executable_override(key)
        if override is not None:
            return str(override.resolve())
        if strict:
            raise SystemExit(f"{key} must point to an absolute executable file")
        break

    filename = name
    if sys.platform == "win32" and not name.lower().endswith(".exe"):
        filename += ".exe"
    for root in dict.fromkeys(roots):
        for directory in (
            root,
            root / "assets/bin",
            root / "assets/tools",
            root / "tools",
        ):
            candidate = directory / filename
            if candidate.is_file() and os.access(candidate, os.X_OK):
                return str(candidate)
    return shutil.which(filename) or shutil.which(name)


def resolve_binary(name: str) -> str | None:
    roots = [Path(sys.executable).resolve().parent, Path(__file__).resolve().parents[2]]
    if meipass := getattr(sys, "_MEIPASS", None):
        roots.insert(0, Path(meipass))
    return find_media_binary(
        name,
        roots,
        (f"PPTX_TOOLS_{name.upper()}", f"PPTX_OUTPUT_WATERMARK_{name.upper()}"),
    )


def ensure_binary(name: str) -> str:
    resolved = resolve_binary(name)
    if resolved is None:
        raise FileNotFoundError(f"Required binary not found: {name}")
    return resolved


def run_binary(
    cmd: list[str],
    *,
    capture: bool = False,
) -> subprocess.CompletedProcess[str]:
    resolved_cmd = list(cmd)
    if resolved_cmd and resolved_cmd[0] in {"ffmpeg", "ffprobe"}:
        resolved_cmd[0] = ensure_binary(resolved_cmd[0])
    return run_process(
        resolved_cmd,
        check=True,
        stdout=subprocess.PIPE if capture else None,
        stderr=subprocess.PIPE if capture else None,
        **subprocess_text_kwargs(),
        **hidden_console_kwargs(),
    )
