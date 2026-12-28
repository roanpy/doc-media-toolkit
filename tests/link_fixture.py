"""Use real broken links, including on Windows accounts without SeCreateSymbolicLink."""

import os
from pathlib import Path


def create_broken_link(link: Path, target: str) -> None:
    try:
        link.symlink_to(target)
    except OSError as exc:
        fixtures = os.environ.get("DMT_TEST_DISPOSABLE_LINKS")
        if getattr(exc, "winerror", None) != 1314 or not fixtures:
            raise
        # A test runner may provision disposable relative links on the same
        # volume. Move only the exact dangling link; never copy its target.
        staged = Path(fixtures) / link.name
        if not staged.is_symlink() or staged.exists() or os.readlink(staged) != target:
            raise
        staged.rename(link)
    if not link.is_symlink() or link.exists():
        raise AssertionError("Expected a dangling symbolic link")
