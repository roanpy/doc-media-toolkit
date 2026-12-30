from __future__ import annotations

import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from scripts.build_standalone import (
    CLI_HIDDEN_IMPORTS,
    add_bundle_license_files,
    add_optional_ffmpeg_binaries,
    experimental_dist_root,
    find_ffmpeg_license_files,
    notarize_macos_dmg,
    runtime_distribution_names,
    verify_pillow_bundle,
    _python_license_file,
)


class StandaloneBuildTests(unittest.TestCase):
    def test_downloads_staging_is_rejected_before_build_or_cleanup(self):
        from scripts import build_standalone as build

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            blocked = root / "下载" / ".hidden"
            for script, argv, env in (
                (blocked / "scripts/build_standalone.py", ["--gui"], {}),
                (
                    root / "scripts/build_standalone.py",
                    ["--dmg", "--dmg-output", str(blocked / "release.dmg")],
                    {},
                ),
                (
                    root / "scripts/build_standalone.py",
                    ["--cli"],
                    {"TMPDIR": str(blocked)},
                ),
            ):
                with (
                    self.subTest(script=script, argv=argv),
                    patch.object(build, "__file__", str(script)),
                    patch.object(build, "require_release_python"),
                    patch.object(build, "host_platform", return_value="macos"),
                    patch.object(sys, "argv", ["build_standalone.py", *argv]),
                    patch.dict(os.environ, env),
                    patch.object(build, "build_package") as package,
                    self.assertRaisesRegex(SystemExit, "download folder"),
                ):
                    build.main()
                package.assert_not_called()
                self.assertFalse(blocked.parent.exists())
                self.assertFalse((root / "build").exists())

    def test_redirected_downloads_and_similar_names(self):
        from scripts import build_standalone as build

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            with patch.object(
                build, "downloads_directory", return_value=root.resolve() / "inbox"
            ):
                build.check_build_paths(root / "download-cache")
                for folder in ("inbox", "DOWNLOAD", "下载", "下载项"):
                    with (
                        self.subTest(folder=folder),
                        self.assertRaisesRegex(SystemExit, "download folder"),
                    ):
                        build.check_build_paths(root / folder / ".release")

    def test_build_rejects_symlink_to_downloads(self):
        from scripts.build_standalone import check_build_paths

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            try:
                (root / "dist").symlink_to(root / "下载", target_is_directory=True)
            except OSError as exc:
                if getattr(exc, "winerror", None) == 1314:
                    self.skipTest("Windows account cannot create symbolic links")
                raise
            with self.assertRaisesRegex(SystemExit, "download folder"):
                check_build_paths(root / "dist" / "release.dmg")

    def test_package_name_cannot_redirect_cleanup(self):
        from scripts import build_standalone as build

        for name in ("", "..", "../outside", r"..\outside", "C:outside"):
            with (
                self.subTest(name=name),
                patch.object(sys, "argv", ["build_standalone.py", "--name", name]),
                self.assertRaisesRegex(SystemExit, "--name"),
            ):
                build.normalize_args(build.parse_args(), Path.cwd())

    def test_build_workspace_removed_after_error(self):
        from scripts import build_standalone as build

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            with (
                patch.object(
                    build, "__file__", str(root / "scripts/build_standalone.py")
                ),
                patch.object(build, "require_release_python"),
                patch.object(sys, "argv", ["build_standalone.py"]),
                patch.object(
                    build, "build_package", side_effect=RuntimeError("failed")
                ) as package,
                self.assertRaisesRegex(RuntimeError, "failed"),
            ):
                build.main()
            workspace = package.call_args.args[3]
            self.assertEqual(workspace.parent, root.resolve() / "build")
            self.assertFalse(workspace.exists())

    def test_failed_dmg_creation_keeps_previous_installer(self):
        from scripts import build_standalone as build

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            app = root / "Demo.app"
            app.mkdir()
            output = root / "Demo.dmg"
            output.write_bytes(b"previous")
            with (
                patch.object(build.os, "symlink"),
                patch.object(build.subprocess, "run", side_effect=OSError("failed")),
                self.assertRaisesRegex(OSError, "failed"),
            ):
                build.create_macos_dmg(app, output, "Demo")
            self.assertEqual(output.read_bytes(), b"previous")
            self.assertCountEqual(root.iterdir(), [app, output])

    def test_defender_search_rejects_relative_roots_and_directories(self):
        from scripts.scan_release_artifact import _find_defender

        with (
            tempfile.TemporaryDirectory() as tmp,
            patch("shutil.which", return_value="untrusted/MpCmdRun.exe"),
            patch(
                "scripts.scan_release_artifact._windows_program_data"
            ) as known_folder,
        ):
            tool = Path(tmp) / "Microsoft/Windows Defender/Platform/1/MpCmdRun.exe"
            tool.parent.mkdir(parents=True)
            tool.touch()
            (tool.parents[1] / "2/MpCmdRun.exe").mkdir(parents=True)
            with patch.dict(os.environ, {"ProgramData": "."}):
                known_folder.return_value = Path(tmp)
                self.assertEqual(_find_defender(), str(tool.resolve()))
                known_folder.return_value = Path(".")
                self.assertIsNone(_find_defender())
                known_folder.return_value = None
                self.assertIsNone(_find_defender())

    def test_gui_and_cli_exclude_unused_pillow_math(self) -> None:
        from scripts import build_standalone as build

        for mode in ("--gui", "--cli"):
            installer = Mock()
            package = Mock(__main__=installer)
            with (
                self.subTest(mode=mode),
                patch.object(sys, "argv", ["build_standalone.py", mode]),
                patch.object(build, "require_release_python"),
                patch.object(build, "add_bundle_license_files"),
                patch.object(build, "remove_conflicting_dist_output"),
                patch.object(build, "verify_pillow_bundle") as verify,
                patch.object(build, "finalize_macos_bundle_metadata"),
                patch.dict(
                    sys.modules,
                    {"PyInstaller": package, "PyInstaller.__main__": installer},
                ),
            ):
                build.main()
                verify.assert_called_once()
                args = installer.run.call_args.args[0]
                for option in ("--workpath", "--specpath"):
                    self.assertFalse(Path(args[args.index(option) + 1]).parent.exists())
                excluded = {
                    b for a, b in zip(args, args[1:]) if a == "--exclude-module"
                }
                self.assertTrue({"PIL.ImageMath", "PIL._imagingmath"} <= excluded)
                self.assertNotIn("PIL", excluded)

    def test_pillow_bundle_checks_embedded_and_external_modules(self) -> None:
        readers = Mock()
        with (
            tempfile.TemporaryDirectory() as tmp,
            patch.dict(sys.modules, {"PyInstaller.archive.readers": readers}),
        ):
            root = Path(tmp)
            exe = root / "tool.exe"
            safe = [
                "PIL.Image",
                "PIL.TiffImagePlugin",
                r"PIL\_imaging.cp312-win_amd64.pyd",
            ]
            readers.pkg_archive_contents.return_value = safe
            verify_pillow_bundle(exe)
            readers.pkg_archive_contents.assert_called_once_with(
                str(exe), recursive=True
            )
            for name in ("PIL.ImageMath", r"PIL\_imagingmath.cp312-win_amd64.pyd"):
                readers.pkg_archive_contents.return_value = [*safe, name]
                with (
                    self.subTest(name=name),
                    self.assertRaisesRegex(SystemExit, "ImageMath"),
                ):
                    verify_pillow_bundle(exe)
            readers.pkg_archive_contents.return_value = []
            with self.assertRaisesRegex(SystemExit, "PIL.Image"):
                verify_pillow_bundle(exe)
            readers.pkg_archive_contents.return_value = safe
            extension = root / "Frameworks/PIL/_imagingmath.cpython-312-darwin.so"
            extension.parent.mkdir(parents=True)
            extension.touch()
            with self.assertRaisesRegex(SystemExit, "ImageMath"):
                verify_pillow_bundle(exe, root)

    def test_ffmpeg_license_lookup_accepts_component_prefixed_names(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            for name in ("FFmpeg-LICENSE.md", "x264-COPYING", "zlib-LICENSE"):
                (root / name).write_text("license", encoding="utf-8")
            with patch.dict(os.environ, {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": temp_dir}):
                found = find_ffmpeg_license_files([root / "bin" / "ffmpeg"])
        self.assertEqual(len(found), 3)

    def test_ffmpeg_license_override_accepts_distribution_licenses_folder(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            runtime = Path(temp_dir)
            licenses = runtime / "licenses"
            licenses.mkdir()
            (licenses / "FFmpeg-LICENSE.md").write_text("license", encoding="utf-8")
            with patch.dict(
                os.environ, {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": str(licenses)}
            ):
                found = find_ffmpeg_license_files([runtime / "bin" / "ffmpeg"])
        self.assertEqual(found, [(licenses / "FFmpeg-LICENSE.md").resolve()])

    def test_ffmpeg_license_override_rejects_unrelated_directory(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            runtime = root / "runtime"
            unrelated = root / "unrelated"
            runtime.mkdir()
            unrelated.mkdir()
            (unrelated / "LICENSE").write_text("unrelated", encoding="utf-8")
            with patch.dict(
                os.environ, {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": str(unrelated)}
            ):
                self.assertEqual(
                    find_ffmpeg_license_files([runtime / "bin" / "ffmpeg"]), []
                )
                (runtime / "bin").mkdir()
                self.assertEqual(
                    find_ffmpeg_license_files([runtime / "bin" / "ffmpeg"]), []
                )
                (runtime / "bin" / "LICENSE").write_text("runtime", encoding="utf-8")
                self.assertEqual(
                    find_ffmpeg_license_files([runtime / "bin" / "ffmpeg"]), []
                )

    def test_ffmpeg_license_lookup_rejects_mixed_distributions(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            first = root / "first"
            second = root / "second"
            for runtime in (first, second):
                (runtime / "bin").mkdir(parents=True)
                (runtime / "LICENSE").write_text("runtime license", encoding="utf-8")
            binaries = [first / "bin" / "ffmpeg", second / "bin" / "ffprobe"]
            with patch.dict(os.environ, {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": str(first)}):
                self.assertEqual(find_ffmpeg_license_files(binaries), [])
            with patch.dict(os.environ, {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": str(second)}):
                self.assertEqual(find_ffmpeg_license_files(binaries), [])
            with patch.dict(os.environ, {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": ""}):
                self.assertEqual(find_ffmpeg_license_files(binaries), [])
                (second / "LICENSE").unlink()
                self.assertEqual(find_ffmpeg_license_files(binaries), [])
            with patch.dict(os.environ, {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": str(first)}):
                self.assertEqual(find_ffmpeg_license_files(binaries), [])

    def test_ffmpeg_license_override_rejects_redirected_license_directory(self) -> None:
        original_resolve = Path.resolve
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            runtime = root / "runtime"
            (runtime / "bin").mkdir(parents=True)
            licenses = runtime / "licenses"
            licenses.mkdir()
            outside = root / "outside"
            outside.mkdir()
            (outside / "LICENSE").write_text("outside", encoding="utf-8")
            canonical_licenses = licenses.resolve()
            canonical_outside = outside.resolve()

            def redirect_licenses(path, *args, **kwargs):
                if path == canonical_licenses:
                    return canonical_outside
                return original_resolve(path, *args, **kwargs)

            with (
                patch.object(Path, "resolve", new=redirect_licenses),
                patch.dict(
                    os.environ, {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": str(licenses)}
                ),
            ):
                self.assertEqual(
                    find_ffmpeg_license_files([runtime / "bin" / "ffmpeg"]), []
                )

    def test_ffmpeg_license_scan_ignores_redirected_license_file(self) -> None:
        original_resolve = Path.resolve
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            runtime = root / "runtime"
            bindir = runtime / "bin"
            bindir.mkdir(parents=True)
            candidate = bindir / "LICENSE"
            candidate.write_text("looks local", encoding="utf-8")
            outside = root / "outside"
            outside.mkdir()
            external = outside / "LICENSE"
            external.write_text("external", encoding="utf-8")
            canonical_candidate = candidate.resolve()
            canonical_external = external.resolve()

            def redirect_file(path, *args, **kwargs):
                if path == canonical_candidate:
                    return canonical_external
                return original_resolve(path, *args, **kwargs)

            with (
                patch.object(Path, "resolve", new=redirect_file),
                patch.dict(os.environ, {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": ""}),
            ):
                self.assertEqual(find_ffmpeg_license_files([bindir / "ffmpeg"]), [])

    def test_python_license_rejects_redirected_license_file(self) -> None:
        original_resolve = Path.resolve
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            runtime = (root / "runtime").resolve()
            runtime.mkdir()
            candidate = runtime / "LICENSE.txt"
            candidate.write_text("looks local", encoding="utf-8")
            outside = (root / "outside").resolve()
            outside.mkdir()
            external = outside / "LICENSE.txt"
            external.write_text("external", encoding="utf-8")

            def redirect_file(path, *args, **kwargs):
                if path == candidate:
                    return external
                return original_resolve(path, *args, **kwargs)

            with (
                patch.object(Path, "resolve", new=redirect_file),
                patch.object(sys, "base_prefix", str(runtime)),
                self.assertRaisesRegex(SystemExit, "Python runtime license"),
            ):
                _python_license_file()

    def test_license_search_does_not_inherit_project_license(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            project = Path(temp)
            (project / "LICENSE").write_text("project only", encoding="utf-8")
            (project / "pyproject.toml").touch()
            tools = project / "tools"
            tools.mkdir()
            with patch.dict(os.environ, {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": ""}):
                self.assertEqual(find_ffmpeg_license_files([tools / "ffmpeg.exe"]), [])
                (project / "bin").mkdir()
                self.assertEqual(
                    find_ffmpeg_license_files([project / "bin/ffmpeg.exe"]), []
                )
                (tools / "NOTICE").write_text("notice", encoding="utf-8")
                (tools / "LICENSE").touch()
                self.assertEqual(find_ffmpeg_license_files([tools / "ffmpeg.exe"]), [])
            runtime = project / "runtime"
            runtime.mkdir()
            with (
                patch.object(
                    sys, "executable", str(project / ".venv/Scripts/python.exe")
                ),
                patch.object(sys, "base_prefix", str(runtime)),
            ):
                with self.assertRaisesRegex(SystemExit, "Python runtime license"):
                    _python_license_file()
                license_file = runtime / "LICENSE.txt"
                license_file.write_text("PSF", encoding="utf-8")
                self.assertEqual(_python_license_file(), license_file.resolve())

    def test_ffmpeg_license_search_keeps_looking_after_notice_only_bin(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            runtime = Path(temp_dir)
            bindir = runtime / "bin"
            bindir.mkdir()
            (bindir / "ffmpeg").write_bytes(b"ffmpeg")
            (bindir / "NOTICE").write_text("notice", encoding="utf-8")
            license_file = runtime / "LICENSE"
            license_file.write_text("license", encoding="utf-8")
            with patch.dict(os.environ, {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": ""}):
                found = find_ffmpeg_license_files([bindir / "ffmpeg"])
        self.assertEqual(
            found,
            sorted([(bindir / "NOTICE").resolve(), license_file.resolve()]),
        )

    def test_python_license_lookup_supports_nested_runtime_docs(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            (root / "LICENSE").write_text("project", encoding="utf-8")
            root = root / "runtime"
            nested = (
                root
                / "share"
                / "doc"
                / f"python{sys.version_info[0]}.{sys.version_info[1]}"
            )
            nested.mkdir(parents=True)
            license_file = nested / "LICENSE.txt"
            license_file.write_text("PSF", encoding="utf-8")
            with (
                patch.object(sys, "executable", str(root / "bin" / "python")),
                patch.object(sys, "base_prefix", str(root)),
            ):
                self.assertEqual(_python_license_file(), license_file.resolve())

    def test_runtime_license_inventory_follows_transitive_dependencies(self) -> None:
        self.assertEqual(
            runtime_distribution_names.__defaults__, ("doc-media-toolkit",)
        )
        names = {name.lower() for name in runtime_distribution_names()}
        self.assertIn("pyside6", names)
        self.assertIn("lxml", names)
        self.assertIn("charset-normalizer", names)
        self.assertNotIn("pyinstaller", names)
        self.assertNotIn("ruff", names)

    def test_bundle_includes_project_runtime_and_dependency_notices(self) -> None:
        project_root = Path(__file__).resolve().parents[1]
        args: list[str] = []
        add_bundle_license_files(args, ":", project_root)
        values = [str(value) for value in args]

        self.assertTrue(any("THIRD_PARTY_NOTICES.md" in value for value in values))
        self.assertTrue(any("LGPL-3.0-only.txt" in value for value in values))
        self.assertTrue(any("pypdfium2" in value for value in values))
        self.assertTrue(any("PyInstaller".lower() in value for value in values))

    def test_cli_bundle_includes_dynamic_subcommands(self) -> None:
        self.assertIn("pptx_tools.video_manager", CLI_HIDDEN_IMPORTS)
        self.assertIn("pptx_tools.image_manager", CLI_HIDDEN_IMPORTS)

    def test_cli_bundle_includes_lazy_document_backends(self) -> None:
        # _compact_document_backend loads these via importlib; PyInstaller
        # cannot discover them statically.
        self.assertIn("docx_image_compactor", CLI_HIDDEN_IMPORTS)
        self.assertIn("pdf_image_compactor", CLI_HIDDEN_IMPORTS)
        self.assertIn("xlsx_image_compactor", CLI_HIDDEN_IMPORTS)
        self.assertIn("pikepdf", CLI_HIDDEN_IMPORTS)

    def test_ffmpeg_bundle_includes_matching_license_files(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir) / "ffmpeg-8.1"
            binary_dir = root / "bin"
            binary_dir.mkdir(parents=True)
            ffmpeg = binary_dir / "ffmpeg"
            ffprobe = binary_dir / "ffprobe"
            ffmpeg.write_bytes(b"ffmpeg")
            ffprobe.write_bytes(b"ffprobe")
            (root / "LICENSE.md").write_text("license", encoding="utf-8")
            (root / "COPYING.GPLv3").write_text("gpl", encoding="utf-8")
            args: list[str] = []

            with (
                patch(
                    "scripts.build_standalone.resolve_binary",
                    side_effect=lambda name: {"ffmpeg": ffmpeg, "ffprobe": ffprobe}[
                        name
                    ],
                ),
                patch.dict(
                    os.environ,
                    {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": ""},
                ),
            ):
                add_optional_ffmpeg_binaries(
                    args,
                    ":",
                    required=True,
                    max_binary_mb=10,
                )

        self.assertEqual(args.count("--add-binary"), 2)
        self.assertEqual(args.count("--add-data"), 2)

    def test_ffmpeg_bundle_refuses_missing_license(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            ffmpeg = root / "ffmpeg"
            ffprobe = root / "ffprobe"
            ffmpeg.write_bytes(b"ffmpeg")
            ffprobe.write_bytes(b"ffprobe")
            with (
                patch(
                    "scripts.build_standalone.resolve_binary",
                    side_effect=lambda name: {
                        "ffmpeg": ffmpeg,
                        "ffprobe": ffprobe,
                    }[name],
                ),
                patch.dict(
                    os.environ,
                    {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": ""},
                ),
                self.assertRaisesRegex(SystemExit, "LICENSE/COPYING"),
            ):
                add_optional_ffmpeg_binaries(
                    [],
                    ":",
                    required=True,
                    max_binary_mb=10,
                )

    def test_ffmpeg_bundle_rejects_colliding_license_filenames(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            bindir = root / "bin"
            bindir.mkdir()
            ffmpeg = bindir / "ffmpeg"
            ffprobe = bindir / "ffprobe"
            ffmpeg.write_bytes(b"ffmpeg")
            ffprobe.write_bytes(b"ffprobe")
            (bindir / "NOTICE").write_text("binary notice", encoding="utf-8")
            (root / "NOTICE").write_text("runtime notice", encoding="utf-8")
            (root / "LICENSE").write_text("runtime license", encoding="utf-8")
            args: list[str] = []
            with (
                patch(
                    "scripts.build_standalone.resolve_binary",
                    side_effect=lambda name: {
                        "ffmpeg": ffmpeg,
                        "ffprobe": ffprobe,
                    }[name],
                ),
                patch.dict(
                    os.environ,
                    {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": ""},
                ),
                self.assertRaisesRegex(SystemExit, "same packaged filename"),
            ):
                add_optional_ffmpeg_binaries(
                    args,
                    ":",
                    required=True,
                    max_binary_mb=10,
                )
            self.assertEqual(args, [])

    def test_ffmpeg_bundle_rejects_mixed_distributions(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            ffmpeg = root / "first" / "bin" / "ffmpeg"
            ffprobe = root / "second" / "bin" / "ffprobe"
            ffmpeg.parent.mkdir(parents=True)
            ffprobe.parent.mkdir(parents=True)
            ffmpeg.write_bytes(b"ffmpeg")
            ffprobe.write_bytes(b"ffprobe")
            (ffmpeg.parents[1] / "LICENSE").write_text("license", encoding="utf-8")
            with (
                patch(
                    "scripts.build_standalone.resolve_binary",
                    side_effect=lambda name: {
                        "ffmpeg": ffmpeg,
                        "ffprobe": ffprobe,
                    }[name],
                ),
                patch.dict(
                    os.environ,
                    {"PPTX_TOOLS_FFMPEG_LICENSE_DIR": ""},
                ),
                self.assertRaisesRegex(SystemExit, "same FFmpeg distribution"),
            ):
                add_optional_ffmpeg_binaries(
                    [],
                    ":",
                    required=True,
                    max_binary_mb=10,
                )

    def test_notarization_is_optional_and_uses_keychain_profile(self) -> None:
        dmg = Path("/tmp/Doc-Media-Toolkit.dmg")
        with patch("scripts.build_standalone.subprocess.run") as run:
            notarize_macos_dmg(dmg, "")
            self.assertEqual(run.call_count, 0)
            notarize_macos_dmg(dmg, "release-profile")
        self.assertEqual(run.call_count, 2)
        self.assertIn("release-profile", run.call_args_list[0].args[0])
        self.assertIn("staple", run.call_args_list[1].args[0])

    def test_experimental_build_uses_branch_and_commit_directory(self) -> None:
        completed = [
            Mock(stdout="agent/smart-target-compression-core\n"),
            Mock(stdout="abc1234\n"),
        ]
        with patch("scripts.build_standalone.subprocess.run", side_effect=completed):
            path = experimental_dist_root(Path("/project"))
        self.assertEqual(
            path,
            Path(
                "/project/dist/experimental/agent_smart-target-compression-core/abc1234"
            ),
        )


if __name__ == "__main__":
    unittest.main()
