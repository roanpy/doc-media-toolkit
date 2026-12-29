from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from pptx_tools.image_manager import ImageProject
from pptx_tools.project_lock import project_write_lock
from pptx_tools.video_manager import VideoProject


class ProjectManifestTest(unittest.TestCase):
    def test_live_library_lock_never_signals_a_windows_console(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            with project_write_lock(root, ".lock"):
                with patch("os.kill") as send_signal:
                    with self.assertRaises(TimeoutError):
                        with project_write_lock(root, ".lock", timeout_seconds=0):
                            self.fail("a second writer took over a live lock")
                    if os.name == "nt":
                        send_signal.assert_not_called()
                self.assertTrue((root / ".lock" / "owner.json").is_file())
            self.assertFalse((root / ".lock").exists())

    def test_library_directory_named_like_manifest_does_not_open_its_parent(self):
        for project_type in (ImageProject, VideoProject):
            with (
                self.subTest(project=project_type.__name__),
                tempfile.TemporaryDirectory() as tmp,
            ):
                sample = project_type.create(Path(tmp) / "sample")
                name = sample.manifest_path.name
                project = project_type.create(Path(tmp) / name)
                with patch.object(Path, "home", return_value=Path(tmp)):
                    self.assertEqual(
                        project_type.open(Path("~") / name).root, project.root
                    )

    def test_non_file_backup_is_rejected_before_open(self):
        for project_type in (ImageProject, VideoProject):
            with (
                self.subTest(project=project_type.__name__),
                tempfile.TemporaryDirectory() as tmp,
            ):
                project = project_type.create(Path(tmp) / "library")
                project.backup_manifest_path.mkdir()
                with self.assertRaisesRegex(ValueError, "ordinary library manifest"):
                    project_type.open(project.root)

    def test_missing_manifest_path_recovers_from_sibling_backup(self):
        for project_type in (ImageProject, VideoProject):
            with (
                self.subTest(project=project_type.__name__),
                tempfile.TemporaryDirectory() as tmp,
            ):
                project = project_type.create(Path(tmp) / "library")
                project.save()
                backup = project.backup_manifest_path.read_bytes()
                project.manifest_path.unlink()
                restored = project_type.open(project.manifest_path)
                self.assertTrue(restored.recovered_from_backup)
                self.assertEqual(restored.root, project.root)
                self.assertEqual(restored.backup_manifest_path.read_bytes(), backup)
                self.assertEqual(
                    restored.data["project_id"], project.data["project_id"]
                )

    def test_save_does_not_overwrite_unrelated_temporary_files(self):
        for project_type in (ImageProject, VideoProject):
            with (
                self.subTest(project=project_type.__name__),
                tempfile.TemporaryDirectory() as tmp,
            ):
                project = project_type.create(Path(tmp) / "library")
                previous = project.manifest_path.read_bytes()
                unrelated = project.root / f".{project.backup_manifest_path.name}.tmp"
                unrelated.write_bytes(b"other task")
                project.save()
                self.assertEqual(project.backup_manifest_path.read_bytes(), previous)
                self.assertEqual(unrelated.read_bytes(), b"other task")

    def test_backup_failure_leaves_current_revision_and_cleans_only_own_files(self):
        for project_type in (ImageProject, VideoProject):
            with (
                self.subTest(project=project_type.__name__),
                tempfile.TemporaryDirectory() as tmp,
            ):
                project = project_type.create(Path(tmp) / "library")
                previous = project.manifest_path.read_bytes()
                revision = project.data["revision"]
                entries = set(project.root.iterdir())
                with (
                    patch("os.replace", side_effect=PermissionError),
                    self.assertRaises(PermissionError),
                ):
                    project.save()
                self.assertEqual(set(project.root.iterdir()), entries)
                self.assertEqual(project.manifest_path.read_bytes(), previous)
                self.assertEqual(project.data["revision"], revision)
