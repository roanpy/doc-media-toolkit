"""External file drops stage references; the source must never remove files."""

from collections.abc import Collection
from pathlib import Path

from PySide6.QtCore import QEvent, Qt
from PySide6.QtGui import QDropEvent


def accept_file_drop(event: QDropEvent, suffixes: Collection[str]) -> list[Path]:
    event.ignore()
    if not event.possibleActions() & Qt.DropAction.CopyAction:
        return []
    paths: dict[Path, None] = {}
    for url in event.mimeData().urls():
        if not url.isLocalFile():
            continue
        path = Path(url.toLocalFile())
        if path.suffix.lower() not in suffixes:
            continue
        # Mouse movement must not repeatedly stat cloud-backed files.
        if event.type() != QEvent.Type.Drop:
            paths[path] = None
            break
        try:
            path = path.resolve(strict=True)
            if path.is_file() and path.suffix.lower() in suffixes:
                paths[path] = None
        except (OSError, RuntimeError, ValueError):
            continue
    if paths:
        event.setDropAction(Qt.DropAction.CopyAction)
        event.accept()
    return list(paths)
