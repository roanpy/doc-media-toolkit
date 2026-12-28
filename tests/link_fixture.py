"""Use real broken links, including on Windows accounts without SeCreateSymbolicLink."""

import os
import tempfile
from pathlib import Path


def fixture_directory() -> Path:
    return Path(tempfile.gettempdir()).resolve() / "dmt-test-disposable-links"


def create_broken_link(link: Path, target: str) -> None:
    try:
        link.symlink_to(target)
    except OSError as exc:
        if (
            getattr(exc, "winerror", None) != 1314
            or os.environ.get("DMT_TEST_DISPOSABLE_LINKS") != "1"
        ):
            raise
        # A test runner may provision disposable relative links on the same
        # volume. Move only the exact dangling link; never copy its target.
        fixtures = fixture_directory()
        resolved_fixtures = fixtures.resolve()
        staged = fixtures / link.name
        if (
            resolved_fixtures != fixtures
            or not resolved_fixtures.is_dir()
            or fixtures.is_symlink()
            or getattr(fixtures, "is_junction", lambda: False)()
            or not staged.is_symlink()
            or staged.exists()
            or os.readlink(staged) != target
        ):
            raise
        staged.rename(link)
    if not link.is_symlink() or link.exists():
        raise AssertionError("Expected a dangling symbolic link")
