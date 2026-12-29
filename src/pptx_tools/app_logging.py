from __future__ import annotations

import logging
import json
import os
import stat
import sys
import threading
from datetime import datetime, timezone
from logging.handlers import RotatingFileHandler
from pathlib import Path
from urllib.parse import urlparse

from .runtime_paths import absolute_env_path


APP_DIR_NAME = "Doc Media Toolkit"
AI_AUDIT_MAX_BYTES = 5 * 1024 * 1024
_AI_AUDIT_LOCK = threading.Lock()
LOGGER_NAMES = (
    "pptx_tools",
    "pptx_output_watermark",
    "pptx_video_compactor",
    "pptx_video_compactor_gui",
    "pptx_quality_audit",
)


def app_dir_name() -> str:
    experimental = os.environ.get("PPTX_TOOLS_EXPERIMENTAL", "").strip().lower() in {
        "1",
        "true",
        "yes",
        "on",
    } or (
        bool(getattr(sys, "frozen", False))
        and "experimental" in Path(sys.executable).stem.lower()
    )
    return f"{APP_DIR_NAME} Experimental" if experimental else APP_DIR_NAME


def log_directory() -> Path:
    if sys.platform == "darwin":
        root = Path.home() / "Library" / "Application Support"
    elif os.name == "nt":
        root = absolute_env_path("LOCALAPPDATA") or Path.home() / "AppData" / "Local"
    else:
        root = absolute_env_path("XDG_STATE_HOME") or Path.home() / ".local" / "state"
    return root / app_dir_name() / "logs"


def application_data_directory() -> Path:
    return log_directory().parent


def prepare_log_directory() -> Path:
    directory = log_directory()
    for folder in (directory.parent, directory):
        folder.mkdir(mode=0o700, parents=True, exist_ok=True)
        info = folder.lstat()
        if not stat.S_ISDIR(info.st_mode) or (
            getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT
        ):
            raise OSError("Log directory must not be a link")
    return directory


def _private_log_fd(path: str, flags: int) -> int:
    flags |= getattr(os, "O_NOFOLLOW", 0) | getattr(os, "O_NONBLOCK", 0)
    if os.path.islink(path):
        raise OSError("Log file must not be a link")
    fd = os.open(path, flags, 0o600)
    try:
        info = os.fstat(fd)
        if not stat.S_ISREG(info.st_mode) or info.st_nlink != 1:
            raise OSError("Log file must be a single regular file")
        return fd
    except OSError:
        os.close(fd)
        raise


class _AppLogHandler(RotatingFileHandler):
    def _open(self):
        return open(self.baseFilename, "a", encoding="utf-8", opener=_private_log_fd)


def configure_app_logging() -> Path:
    log_path = log_directory() / "app.log"
    root = logging.getLogger(LOGGER_NAMES[0])
    handler = next(
        (
            item
            for item in root.handlers
            if isinstance(item, (RotatingFileHandler, logging.StreamHandler))
        ),
        None,
    )
    if handler is None:
        try:
            prepare_log_directory()
            handler = _AppLogHandler(
                log_path, maxBytes=5 * 1024 * 1024, backupCount=3, encoding="utf-8"
            )
        except OSError:
            # Do not fall back to a predictable file in a shared temporary directory.
            handler = logging.StreamHandler(sys.stderr)

        handler.setFormatter(
            logging.Formatter("%(asctime)s %(levelname)s %(name)s %(message)s")
        )

    for name in LOGGER_NAMES:
        logger = logging.getLogger(name)
        if handler not in logger.handlers:
            logger.addHandler(handler)
        logger.setLevel(logging.INFO)
        logger.propagate = False
    return log_path


def write_ai_audit_event(
    *,
    media_kind: str,
    target_id: str,
    provider: str,
    model: str,
    vision_enabled: bool,
    applied_fields: list[str],
    merge_group_count: int,
) -> None:
    try:
        host = urlparse(provider).hostname or "custom"
    except ValueError:
        host = "custom"
    record = {
        "timestamp": datetime.now(timezone.utc).isoformat(),
        "media_kind": media_kind,
        "target_id": target_id,
        "provider": host,
        "model": model,
        "vision_enabled": vision_enabled,
        "applied_fields": applied_fields,
        "merge_group_count": merge_group_count,
    }
    try:
        directory = prepare_log_directory()
        path = directory / "ai-audit.jsonl"
        with _AI_AUDIT_LOCK:
            if path.exists():
                info = path.lstat()
                if not stat.S_ISREG(info.st_mode) or info.st_nlink != 1:
                    raise OSError("Audit log must be a single regular file")
                if info.st_size >= AI_AUDIT_MAX_BYTES:
                    os.replace(path, directory / "ai-audit.jsonl.1")
            with open(path, "a", encoding="utf-8", opener=_private_log_fd) as handle:
                handle.write(json.dumps(record, ensure_ascii=False) + "\n")
    except OSError:
        logging.getLogger("pptx_tools").warning("Unable to write AI audit event")
