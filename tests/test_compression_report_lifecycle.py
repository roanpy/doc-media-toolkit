from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from PySide6.QtWidgets import QApplication
from PySide6.QtCore import QSettings

from pptx_video_compactor import compression_report_path, write_target_skip_report
from pptx_video_compactor_gui import CompressionWorker, MainWindow, STRINGS


class ReportLifecycleTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        settings_dir = tempfile.TemporaryDirectory(prefix="dmt-test-settings-")
        self.addCleanup(settings_dir.cleanup)
        settings = QSettings(
            str(Path(settings_dir.name) / "test.ini"), QSettings.Format.IniFormat
        )
        setting_patch = patch(
            "pptx_video_compactor_gui.app_settings", return_value=settings
        )
        setting_patch.start()
        self.addCleanup(setting_patch.stop)

    def worker(self, sources, **kwargs):
        worker = CompressionWorker(
            sources, 10, "high", "none", "en", STRINGS["en"], **kwargs
        )
        if worker._owned_reports is not None:
            self.addCleanup(worker._owned_reports.cleanup)
        return worker

    def test_all_document_skip_reports_are_isolated(self):
        from pptx_video_compactor import compact_input_path
        from pptx_video_compactor_gui import build_namespace
        from pypdf import PdfWriter

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            for suffix in (".docx", ".docm", ".xlsx", ".xlsm", ".pdf"):
                with self.subTest(suffix=suffix):
                    source = root / f"source{suffix}"
                    if suffix == ".pdf":
                        writer = PdfWriter()
                        writer.add_blank_page(width=100, height=100)
                        writer.write(source)
                    else:
                        with ZipFile(source, "w") as archive:
                            archive.writestr("test.xml", "<test/>")
                    task = root / suffix.lstrip(".")
                    result = compact_input_path(
                        build_namespace(source, 10, "high", "high", report_dir=task),
                        logger=lambda _: None,
                    )
                    self.assertTrue(result["skipped"])
                    self.assertTrue(result["report_path"].is_relative_to(task))
                    self.assertFalse(
                        source.with_name("source.target.report.json").exists()
                    )

    def test_failure_diagnostic_videos_remain_in_task_directory(self):
        from pptx_video_compactor import compact_input_path
        from pptx_video_compactor_gui import build_namespace

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "deck.pptx"
            source.write_bytes(b"test")
            task = root / "private-task"
            args = build_namespace(source, None, "high", "none", report_dir=task)
            with (
                patch(
                    "pptx_video_compactor.parse_pptx_assets",
                    side_effect=RuntimeError("parse failed"),
                ),
                patch("pptx_video_compactor.publish_artifacts") as publish,
            ):
                with self.assertRaisesRegex(RuntimeError, "parse failed"):
                    compact_input_path(args)
            self.assertEqual(publish.call_args.args[1], task / "videos")
            self.assertFalse((root / "deck_compressed_high_videos").exists())

    def test_skip_preserves_existing_reports_and_media_directory(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "deck.pptx"
            source.write_bytes(b"test")
            report = source.with_suffix(".report.json")
            report.write_text("user report")
            media = root / "deck_compressed_high_videos"
            media.mkdir()
            sentinel = media / "user.mp4"
            sentinel.write_bytes(b"user media")
            worker = self.worker([source])
            # Exercise the real target-size short circuit, not a mocked result.
            outcomes = []
            worker.finished.connect(
                lambda results, failures, *_: outcomes.append((results, failures))
            )
            worker.run()
            self.assertFalse(outcomes[0][1])
            self.assertTrue(outcomes[0][0][0][3])
            self.assertEqual(sentinel.read_bytes(), b"user media")
            self.assertEqual(report.read_text(), "user report")
            self.assertFalse((root / "deck.target.report.json").exists())
            self.assertTrue(list(worker.report_root.rglob("*.report.json")))

    def test_batch_reports_never_appear_beside_sources(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            sources = [root / "a.mp4", root / "b.png"]
            for source in sources:
                source.write_bytes(b"small")
            worker = self.worker(sources)
            worker.run()
            self.assertEqual(set(root.iterdir()), set(sources))
            self.assertEqual(
                len(list(worker.report_root.glob("compression_batch_*.md"))), 1
            )
            self.assertEqual(len(list(worker.report_root.rglob("*.report.json"))), 2)

    def test_failure_does_not_touch_existing_artifacts(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "deck.pptx"
            source.write_bytes(b"original")
            report = source.with_suffix(".report.md")
            report.write_text("original report")
            worker = self.worker([source])
            with patch(
                "pptx_video_compactor_gui.compact_input_path",
                side_effect=RuntimeError("failed"),
            ):
                worker.run()
            self.assertEqual(source.read_bytes(), b"original")
            self.assertEqual(report.read_text(), "original report")

    def test_forced_retry_keeps_safe_result_until_job_starts(self):
        window = MainWindow()
        self.addCleanup(window.close)
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp).resolve()
            source, other = root / "deck.pptx", root / "other.pptx"
            safe = root / "deck.safe.pptx"
            for path in (source, other, safe):
                path.touch()
            window.target_input.setText("8")
            window.archive_mode_select.setCurrentIndex(
                window.archive_mode_select.findData("original")
            )
            window.set_files([source, other])
            window.file_statuses[source] = "done"
            window.output_paths[source] = safe
            window._set_forced_candidates([source])
            with (
                patch.object(window, "show_dialog", return_value="forced"),
                patch.object(
                    window, "configured_video_library_root", return_value=None
                ),
                patch.object(
                    window, "choose_archive_library", return_value=None
                ) as choose,
            ):
                window.run_forced_candidates()
                choose.assert_called_once()
            self.assertEqual(window.file_statuses[source], "done")
            self.assertEqual(window.pending_paths(), [other])
            self.assertFalse(window.forced_button.isHidden())
            with patch.object(window, "show_dialog"):
                window.on_finished(
                    [(other, other, 0, True, "already_meets_target")], []
                )
            self.assertEqual(window.forced_candidates, [source])
            self.assertTrue(window.forced_button.isEnabled())
            self.assertEqual(window.output_paths[source], safe)

    def test_overwrite_preserves_audit_snapshot_and_report_until_close(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "deck.pptx"
            source.write_bytes(b"original bytes")
            with patch("pptx_video_compactor_gui.detect_language", return_value="en"):
                window = MainWindow()
            worker = self.worker(
                [source],
                overwrite_original=True,
                report_root=Path(window._report_session.name),
            )
            worker.report_ready.connect(window.on_report_ready)

            def compress(args, **kwargs):
                source.write_bytes(b"compressed bytes")
                report = compression_report_path(source, args.report_dir)
                report.write_text(json.dumps({"output_pptx": str(source)}))
                return {"output_pptx": source, "report_path": report}

            try:
                with patch(
                    "pptx_video_compactor_gui.compact_input_path", side_effect=compress
                ):
                    worker.run()
                report = window.report_for_output(source)
                snapshot = window.audit_sources[source]
                self.assertEqual(snapshot.read_bytes(), b"original bytes")
                self.assertTrue(report.is_file())
                self.assertFalse(source.with_suffix(".report.json").exists())
                self.assertEqual(source.read_bytes(), b"compressed bytes")
                window.input_paths = [source]
                window.file_statuses[source] = "done"
                window.output_paths[source] = source
                window.refresh_file_list()
                window.update_audit_button_state()
                self.assertTrue(window.audit_button.isEnabled())
                with patch.object(window, "_audit_next"):
                    window.run_audit()
                self.assertEqual(window.audit_queue, [source])
                window.audit_sources.clear()
                window.update_audit_button_state()
                self.assertFalse(window.audit_button.isEnabled())
            finally:
                window.close()
            self.assertFalse(report.exists())
            self.assertFalse(snapshot.exists())

    def test_close_never_deletes_legacy_sidecar_or_symlink_target(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            external = root / "deck.report.json"
            external.write_text("user report")
            with patch("pptx_video_compactor_gui.detect_language", return_value="en"):
                window = MainWindow()
            try:
                window.remember_report_path(root / "deck.pptx")
                window.cleanup_report_path(external)
                link = Path(window._report_session.name) / "linked.report.json"
                try:
                    link.symlink_to(external)
                except OSError:
                    pass  # Windows may require elevated symlink permission.
                else:
                    window.cleanup_report_path(link)
                self.assertEqual(external.read_text(), "user report")
            finally:
                window.close()
            self.assertTrue(external.exists())

    def test_cli_report_path_remains_compatible(self):
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "deck.pptx"
            source.write_bytes(b"test")
            self.assertEqual(
                compression_report_path(source), source.with_suffix(".report.json")
            )
            self.assertEqual(
                write_target_skip_report(source, 10, "skip"),
                source.with_name("deck.target.report.json"),
            )

    def test_stale_report_cannot_redirect_optimization_or_assessment(self):
        from argparse import Namespace
        from pptx_quality_audit import QualityAuditWorker
        from pptx_video_compactor import compact_failed_assets_into_output

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source, selected, other = (
                root / name for name in ("src.pptx", "out.pptx", "other.pptx")
            )
            for path in (source, selected, other):
                path.write_bytes(path.name.encode())
            report = root / "report.json"
            report.write_text(json.dumps({"output_pptx": str(other)}))
            with self.assertRaisesRegex(SystemExit, "does not match"):
                compact_failed_assets_into_output(
                    Namespace(input_pptx=source), {"video.mp4"}, selected, report
                )
            worker = QualityAuditWorker(source, selected, report)
            logs = []
            worker.log.connect(logs.append)
            worker.run()
            self.assertIn("Output mismatch", logs[0])
            for path in (source, selected, other):
                self.assertEqual(path.read_bytes(), path.name.encode())

    def test_batch_preset_preserves_target_and_completed_reports_on_cancel_and_start(
        self,
    ):
        window = MainWindow()
        self.addCleanup(window.close)
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp).resolve()
            done, a, b, output = (
                root / name for name in ("done.pdf", "a.pptx", "b.pptx", "out.pdf")
            )
            for path in (done, a, b, output):
                path.touch()
            window.target_input.setText("8")
            window.archive_mode_select.setCurrentIndex(
                window.archive_mode_select.findData("original")
            )
            window.set_files([done, a, b])
            window.file_statuses[done] = "done"
            window.output_paths[done] = output
            report = Path(window._report_session.name) / "keep.report.json"
            report.write_text("{}")
            window.on_report_ready(output, report, done)
            with (
                patch.object(window, "show_dialog", return_value="preset"),
                patch.object(
                    window, "configured_video_library_root", return_value=None
                ),
                patch.object(
                    window, "choose_archive_library", side_effect=[None, root]
                ) as choose,
                patch("pptx_video_compactor_gui.QThread.start") as start,
            ):
                window.start_job()
                self.assertEqual(window.target_input.text(), "8")
                self.assertEqual(window.file_statuses[done], "done")
                self.assertTrue(report.is_file())
                choose.assert_called_once()
                start.assert_not_called()
                window.start_job()
                start.assert_called_once()
                self.assertEqual(window.worker.input_paths, [a, b])
                self.assertIsNone(window.worker.target_size_mb)
                self.assertEqual(window.target_input.text(), "8")
                self.assertEqual(window.output_paths[done], output)
                self.assertEqual(window.report_for_output(output), report)
                self.assertEqual(window.audit_sources[output], done)
                window.on_finished([], [], cancelled=True)
                window.start_job(selected_paths=[])
                start.assert_called_once()

    def test_retry_only_submits_failed_files_and_preserves_other_rows(self):
        from pptx_quality_audit import AuditResult

        window = MainWindow()
        self.addCleanup(window.close)
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp).resolve()
            source, other, output = (
                root / name for name in ("a.pptx", "b.pdf", "out.pptx")
            )
            for path in (source, other, output):
                path.touch()
            window.target_input.setText("8")
            window.profile_select.setCurrentIndex(
                window.profile_select.findData("balanced")
            )
            window.image_profile_select.setCurrentIndex(
                window.image_profile_select.findData("lossless")
            )
            window.archive_mode_select.setCurrentIndex(
                window.archive_mode_select.findData("original")
            )
            window.set_files([source, other])
            window.file_statuses = {source: "done", other: "done"}
            window.output_paths[source] = output
            report = root / "report.json"
            report.write_text(json.dumps({"output_pptx": str(output)}))
            window.report_paths[output] = report
            failed = {
                source: [
                    AuditResult("video.mp4", 0.5, True, "success"),
                    AuditResult("image.png", 0.5, False, "success"),
                ]
            }
            with (
                patch.object(
                    window, "configured_video_library_root", return_value=None
                ),
                patch.object(
                    window, "choose_archive_library", side_effect=[None, root, root]
                ) as choose,
                patch("pptx_video_compactor_gui.QThread.start") as start,
            ):
                window.recompress_incremental(failed)
                choose.assert_called_once()
                start.assert_not_called()
                self.assertEqual(window.target_input.text(), "8")
                self.assertEqual(window.profile_select.currentData(), "balanced")
                self.assertEqual(window.image_profile_select.currentData(), "lossless")
                window.recompress_incremental(failed)
                start.assert_called_once()
                self.assertEqual(window.worker.input_paths, [source])
                self.assertEqual(window.worker.profile, "high")
                self.assertEqual(window.worker.image_profile, "lossless")
                self.assertIsNone(window.worker.target_size_mb)
                self.assertEqual(set(window.worker.incremental_patch_map), {source})
                window.on_file_started(source, 100)
                window.on_finished([], [], cancelled=True, stopped_path=source)
                self.assertEqual(window.file_statuses[source], "done")
                self.assertEqual(window.output_paths[source], output)
                self.assertEqual(window.pending_paths(), [])
                window.start_job(selected_paths=[source])
                self.assertIsNone(window.worker.incremental_patch_map)
                self.assertEqual(window.worker.target_size_mb, 8)
                self.assertEqual(window.worker.profile, "balanced")
                window.on_finished([], [], cancelled=True)
            self.assertEqual(window.input_paths, [source, other])
            self.assertEqual(window.file_statuses[other], "done")
            self.assertFalse(window.incremental_retry_context)

    def test_audit_subset_keeps_unrelated_results_without_auto_retrying_them(self):
        from pptx_quality_audit import AuditResult

        window = MainWindow()
        self.addCleanup(window.close)
        with tempfile.TemporaryDirectory() as tmp:
            a, b = (Path(tmp).resolve() / name for name in ("a.pptx", "b.pptx"))
            for source in (a, b):
                source.touch()
            window.set_files([a, b])
            window.auto_optimize_checkbox.setChecked(True)
            window.file_statuses = {a: "done", b: "done"}
            window.output_paths = {p: p.with_suffix(".out.pptx") for p in (a, b)}
            window.refresh_file_list()
            failed = [AuditResult("v.mp4", 0.45, True, "success")]
            window.failed_audits = {a: failed, b: failed}
            with patch.object(window, "_audit_next"):
                window.run_audit({a})
            self.assertEqual(window.failed_audits, {b: failed})
            window.failed_audits[a] = failed
            window.audit_queue.clear()
            with patch.object(window, "recompress_incremental") as retry:
                window._audit_next()
                retry.assert_called_once_with({a: failed})
            self.assertEqual(window.failed_audits[b], failed)

    def test_missing_retry_report_preserves_user_settings(self):
        from pptx_quality_audit import AuditResult

        window = MainWindow()
        self.addCleanup(window.close)
        window.target_input.setText("8")
        window.profile_select.setCurrentIndex(
            window.profile_select.findData("balanced")
        )
        window.failed_audits = {
            Path("missing.pptx"): [AuditResult("v.mp4", 0.5, True, "success")]
        }
        with patch.object(window, "start_job") as start:
            window.on_optimize_clicked()
            start.assert_not_called()
        self.assertEqual(window.target_input.text(), "8")
        self.assertEqual(window.profile_select.currentData(), "balanced")
        self.assertTrue(window.optimize_button.isEnabled())

    def test_malformed_audit_inputs_finish_once_without_an_exception(self):
        from pptx_quality_audit import QualityAuditWorker

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source, output = root / "a.pptx", root / "b.pptx"
            source.touch()
            output.touch()
            report = root / "report.json"
            for payload in (
                "{",
                json.dumps(
                    {
                        "output_pptx": str(output),
                        "images": [
                            {"media_path": "ppt/media/1.png", "status": "encoded"}
                        ],
                    }
                ),
            ):
                with self.subTest(payload=payload):
                    report.write_text(payload)
                    worker = QualityAuditWorker(source, output, report)
                    finished, logs = [], []
                    worker.finished.connect(finished.append)
                    worker.log.connect(logs.append)
                    worker.run()
                    self.assertEqual(finished, [[]])
                    self.assertTrue(logs)

    def test_large_skipped_batch_and_completed_thread_restore_controls(self):
        from PySide6.QtTest import QTest

        window = MainWindow()
        self.addCleanup(window.close)
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source, output = root / "a.pptx", root / "b.pptx"
            source.touch()
            output.touch()
            report = root / "report.json"
            report.write_text(json.dumps({"output_pptx": str(output)}))
            window.output_paths[source] = output
            window.report_paths[output] = report
            window.audit_queue = [root / "skip.pdf"] * 1500 + [source]
            with patch.object(window, "append_log"):
                window._audit_next()
                for _ in range(100):
                    QTest.qWait(10)
                    if window.audit_thread is None:
                        break
                self.assertIsNone(window.audit_thread)
                self.assertIsNone(window.audit_worker)
                self.assertTrue(window.file_list.isEnabled())
                self.assertEqual(window.progress_bar.value(), 100)

    def test_quality_audit_uses_snapshot_not_overwritten_input(self):
        from pptx_quality_audit import AuditResult, QualityAuditWorker

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            original, current = root / "original.pptx", root / "deck.pptx"
            for deck, payload in ((original, b"original"), (current, b"compressed")):
                with ZipFile(deck, "w") as archive:
                    archive.writestr("ppt/media/video.mp4", payload)
            report = root / "report.json"
            report.write_text(
                json.dumps(
                    {
                        "output_pptx": str(current),
                        "videos": [
                            {"media_path": "ppt/media/video.mp4", "status": "encoded"}
                        ],
                    }
                )
            )
            worker = QualityAuditWorker(
                current, current, report, original_source=original
            )

            def evaluate(asset, original_dir, compressed_dir):
                self.assertEqual(
                    (original_dir / asset["media_path"]).read_bytes(), b"original"
                )
                self.assertEqual(
                    (compressed_dir / asset["media_path"]).read_bytes(), b"compressed"
                )
                return AuditResult(asset["media_path"], 0.96, True, "success")

            results = []
            worker.finished.connect(results.extend)
            with patch.object(worker, "_evaluate_single", side_effect=evaluate):
                worker.run()
            self.assertEqual(len(results), 1)
            self.assertEqual(results[0].status, "success")
            self.assertFalse(worker.used_size_target)
            report.write_text(
                json.dumps({"output_pptx": str(current), "target_size_mb": 8})
            )
            targeted = QualityAuditWorker(
                current, current, report, original_source=original
            )
            targeted.run()
            self.assertTrue(targeted.used_size_target)
