"""Shared image/video library storage. Callers own locking and schema checks."""

from __future__ import annotations

import json
import os
import shutil
import tempfile
from collections.abc import Callable
from contextlib import ExitStack
from pathlib import Path

from .runtime_paths import checked_local_path


def manifest_paths(location: Path, name: str, backup_name: str) -> tuple[Path, Path]:
    # Only expand the current user's home. Resolve the chosen directory,
    # never a manifest link that could redirect recovery to another library.
    location = checked_local_path(location, library=True)
    if location.parts[:1] == ("~",):
        location = Path.home().joinpath(*location.parts[1:])
    if location.name == name and not location.is_dir():
        location = location.parent
    root = Path(os.path.realpath(location, strict=True))
    if not root.is_dir():
        raise NotADirectoryError("Expected a library directory")
    manifest, backup = root / name, root / backup_name
    for path in (manifest, backup):
        if path.is_symlink() or (path.exists() and not path.is_file()):
            raise ValueError(f"Expected an ordinary library manifest: {path.name}")
    return manifest, backup


def publish_manifest(
    path: Path,
    payload: dict,
    validate: Callable[[Path], object],
    *,
    backup: Path | None,
) -> None:
    """Validate before publishing. Only remove files created by this save."""
    with ExitStack() as cleanup:
        with tempfile.NamedTemporaryFile(
            mode="w",
            encoding="utf-8",
            dir=path.parent,
            prefix=f".{path.stem}-",
            suffix=".json",
            delete=False,
        ) as stream:
            staged = Path(stream.name)
            cleanup.callback(staged.unlink, missing_ok=True)
            stream.write(json.dumps(payload, ensure_ascii=False, indent=2))
        validate(staged)
        if backup is not None:
            with (
                path.open("rb") as source,
                tempfile.NamedTemporaryFile(
                    dir=path.parent,
                    prefix=f".{backup.name}-",
                    delete=False,
                ) as previous,
            ):
                saved = Path(previous.name)
                cleanup.callback(saved.unlink, missing_ok=True)
                shutil.copyfileobj(source, previous)
            os.replace(saved, backup)
        os.replace(staged, path)
