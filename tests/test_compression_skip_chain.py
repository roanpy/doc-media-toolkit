"""End-to-end coverage for the compressed-content skip chain.

Covers: compression history record/lookup, filename tags, PDF XMP marker,
and the library_root=None (image archive disabled) scenario.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from PIL import Image

from pptx_video_compactor import (
    ImageAsset,
    VideoAsset,
    assign_image_plan,
    assign_quality_plan,
    compact_standalone_image,
    compression_history_path,
    is_tagged_compressed,
    lookup_compression_history,
    record_compression,
    tagged_media_path,
    tagged_video_path,
)


def _image_asset(
    root: Path, name: str = "photo.png", color: tuple[int, int, int] = (200, 30, 30)
) -> ImageAsset:
    source = root / name
    Image.new("RGB", (64, 64), color).save(source)
    return ImageAsset(
        media_path=f"ppt/media/{name}",
        zip_size=source.stat().st_size,
        extracted_path=str(source),
        width=64,
        height=64,
    )


def _video_asset(root: Path, name: str = "clip.mp4") -> VideoAsset:
    source = root / name
    source.write_bytes(b"\x00" * 4096)
    return VideoAsset(
        media_path=f"ppt/media/{name}",
        zip_size=source.stat().st_size,
        extracted_path=str(source),
        audio_stream_usable=True,
    )


class CompressionHistoryTest(unittest.TestCase):
    def test_record_then_lookup_by_source_hash(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            library = Path(tmp)
            record_compression(
                library, "abc123", "high", 80, 0.75, 0.99, 1000, 400, "deck.pptx"
            )
            entry = lookup_compression_history(library, "abc123")
            self.assertIsNotNone(entry)
            self.assertEqual(entry["profile"], "high")
            self.assertEqual(entry["quality"], 80)
            self.assertEqual(entry["ratio"], 0.4)
            self.assertTrue(compression_history_path(library).is_file())

    def test_records_source_and_compressed_content_hashes(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            library = Path(tmp) / "library"
            library.mkdir()
            source = Path(tmp) / "source.bin"
            compressed = Path(tmp) / "compressed.bin"
            source.write_bytes(b"source bytes")
            compressed.write_bytes(b"compressed bytes")
            source_hash = hashlib.sha256(source.read_bytes()).hexdigest()
            compressed_hash = hashlib.sha256(compressed.read_bytes()).hexdigest()
            record_compression(
                library,
                source_hash,
                "high",
                80,
                0.75,
                0.99,
                source.stat().st_size,
                compressed.stat().st_size,
                compressed_path=compressed,
            )
            source_entry = lookup_compression_history(library, source_hash)
            compressed_entry = lookup_compression_history(library, compressed_hash)
            self.assertEqual(source_entry["matched_content"], "source")
            self.assertEqual(compressed_entry["matched_content"], "compressed")
            self.assertEqual(source_entry["compressed_sha256"], compressed_hash)
            self.assertEqual(compressed_entry["source_sha256"], source_hash)

    def test_history_survives_corrupt_json(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            library = Path(tmp)
            compression_history_path(library).write_text("not json", encoding="utf-8")
            self.assertIsNone(lookup_compression_history(library, "x"))
            record_compression(library, "x", "high", 80, 1.0, None, 10, 5)
            self.assertIsNotNone(lookup_compression_history(library, "x"))

    def test_history_replaces_valid_non_object_json(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            library = Path(tmp)
            compression_history_path(library).write_text("[]", encoding="utf-8")
            record_compression(library, "x", "high", 80, 1.0, None, 10, 5)
            self.assertIsNotNone(lookup_compression_history(library, "x"))

    def test_legacy_source_only_history_remains_readable_and_is_preserved(
        self,
    ) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            library = Path(tmp)
            legacy_hash = "a" * 64
            legacy_entry = {
                "profile": "high",
                "quality": 80,
                "scale": 0.75,
                "ssim": 0.99,
                "original_bytes": 1000,
                "compressed_bytes": 400,
                "ratio": 0.4,
                "timestamp": "2026-08-15T00:00:00+00:00",
                "source_deck": "legacy.pptx",
            }
            compression_history_path(library).write_text(
                json.dumps({legacy_hash: legacy_entry}), encoding="utf-8"
            )
            self.assertEqual(
                lookup_compression_history(library, legacy_hash), legacy_entry
            )
            record_compression(library, "b" * 64, "high", 75, 0.8, 0.98, 500, 250)
            self.assertEqual(
                lookup_compression_history(library, legacy_hash), legacy_entry
            )

    def test_no_library_root_means_no_history(self) -> None:
        self.assertIsNone(lookup_compression_history(None, "abc"))


class FilenameTagTest(unittest.TestCase):
    def test_image_tag_and_detection(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            asset = _image_asset(Path(tmp))
            asset.status = "encoded"
            asset.quality_status = "passed"
            asset.quality = 80
            asset.scale = 0.75
            tagged = tagged_media_path(asset)
            self.assertIn(".dmt-80-s0_75.", tagged)
            self.assertTrue(is_tagged_compressed(tagged))
            self.assertFalse(is_tagged_compressed(asset.media_path))

    def test_video_tag_and_detection(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            asset = _video_asset(Path(tmp))
            asset.status = "encoded"
            asset.selected_height = 720
            tagged = tagged_video_path(asset)
            self.assertTrue(tagged.endswith(".dmt-720p.mp4"))
            self.assertTrue(is_tagged_compressed(tagged))

    def test_untagged_when_copy_or_failed(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            asset = _image_asset(Path(tmp))
            asset.status = "copied"
            self.assertEqual(tagged_media_path(asset), asset.media_path)
            video = _video_asset(Path(tmp))
            video.status = "copied"
            self.assertEqual(tagged_video_path(video), video.media_path)

    def test_similar_user_filename_is_not_mistaken_for_marker(self) -> None:
        self.assertFalse(is_tagged_compressed("ppt/media/product.dmt-review.png"))
        self.assertFalse(is_tagged_compressed("ppt/media/dmt-720p-reference.mp4"))


class AssignImagePlanSkipTest(unittest.TestCase):
    def test_history_hit_skips_reencode(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            library = root / "lib"
            library.mkdir()
            asset = _image_asset(root)
            digest = hashlib.sha256(Path(asset.extracted_path).read_bytes()).hexdigest()
            record_compression(library, digest, "high", 80, 0.75, 0.99, 100, 40)
            assets = {asset.media_path: asset}
            assign_image_plan(assets, "high", library_root=library)
            self.assertEqual(asset.status, "copy_requested")
            self.assertIn("verified in history", asset.reason)

    def test_tagged_name_skips_without_history(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            asset = _image_asset(root, name="photo.dmt-80-s0_75.png")
            assets = {asset.media_path: asset}
            assign_image_plan(assets, "high")  # no library at all
            self.assertEqual(asset.status, "copy_requested")
            self.assertIn("dmt tag", asset.reason)

    def test_skip_disabled_still_uses_tag_but_not_history(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            library = root / "lib"
            library.mkdir()
            plain = _image_asset(root, name="plain.png")
            tagged = _image_asset(root, name="tagged.dmt-80-s0_75.png")
            digest = hashlib.sha256(Path(plain.extracted_path).read_bytes()).hexdigest()
            record_compression(library, digest, "high", 80, 0.75, 0.99, 100, 40)
            assets = {plain.media_path: plain, tagged.media_path: tagged}
            assign_image_plan(
                assets, "high", library_root=library, skip_compressed=False
            )
            # History lookup disabled: plain asset gets a normal encode plan.
            self.assertNotEqual(plain.status, "copy_requested")
            # Tag still wins: tagged asset still skipped.
            self.assertEqual(tagged.status, "copy_requested")

    def test_no_library_root_no_tag_means_normal_plan(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            asset = _image_asset(root)
            assets = {asset.media_path: asset}
            assign_image_plan(assets, "high")  # library_root=None
            self.assertNotEqual(asset.status, "copy_requested")


class AssignQualityPlanSkipTest(unittest.TestCase):
    def test_history_hit_preserves_video(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            library = root / "lib"
            library.mkdir()
            asset = _video_asset(root)
            digest = hashlib.sha256(Path(asset.extracted_path).read_bytes()).hexdigest()
            record_compression(library, digest, "high", 720, 1.0, 0.96, 4096, 1024)
            assets = {asset.media_path: asset}
            assign_quality_plan(
                assets,
                target_video_bytes=1024,
                min_height=480,
                profile="high",
                config=None,
                skip_compressed=True,
                library_root=library,
            )
            self.assertEqual(asset.status, "copy_requested")

    def test_tagged_video_skips_without_history(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            asset = _video_asset(root, name="clip.dmt-720p.mp4")
            assets = {asset.media_path: asset}
            assign_quality_plan(
                assets,
                target_video_bytes=1024,
                min_height=480,
                profile="high",
                config=None,
                skip_compressed=True,
            )
            self.assertEqual(asset.status, "copy_requested")


class PdfMarkerTest(unittest.TestCase):
    def test_marker_round_trip(self) -> None:
        import json as jsonlib

        import pikepdf

        from pdf_image_compactor import pdf_compression_marker
        from pypdf import PdfWriter

        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "doc.pdf"
            tagged_path = Path(tmp) / "tagged.pdf"
            writer = PdfWriter()
            writer.add_blank_page(width=72, height=72)
            with path.open("wb") as handle:
                writer.write(handle)
            self.assertIsNone(pdf_compression_marker(path))
            with pikepdf.open(path) as pdf:
                with pdf.open_metadata(set_pikepdf_as_editor=False) as meta:
                    meta["dmt:compressed"] = jsonlib.dumps(
                        {"profile": "high", "images": 2}
                    )
                pdf.save(tagged_path)
            marker = pdf_compression_marker(tagged_path)
            self.assertIsNotNone(marker)
            self.assertEqual(marker["profile"], "high")
            self.assertEqual(marker["images"], 2)

    def test_compact_pdf_skips_marked_source(self) -> None:
        import json as jsonlib

        import pikepdf

        from pdf_image_compactor import compact_pdf
        from pypdf import PdfWriter

        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "doc.pdf"
            tagged = Path(tmp) / "tagged.pdf"
            writer = PdfWriter()
            writer.add_blank_page(width=72, height=72)
            with path.open("wb") as handle:
                writer.write(handle)
            with pikepdf.open(path) as pdf:
                with pdf.open_metadata(set_pikepdf_as_editor=False) as meta:
                    meta["dmt:compressed"] = jsonlib.dumps(
                        {"profile": "high", "images": 1}
                    )
                pdf.save(tagged)
            target = 0.0001  # Below the size of even a single blank PDF page.
            result = compact_pdf(tagged, target, logger=lambda _: None)
            self.assertTrue(result["skipped"])
            report = json.loads(result["report_path"].read_text(encoding="utf-8"))
            self.assertGreater(report["target"]["delta_bytes"], 0)
            self.assertEqual(report["target"]["status"], "already_compressed")
            self.assertEqual(result["reason"], "already_compressed")


class StandaloneImageSkipTest(unittest.TestCase):
    def _args(self, source: Path, output: Path | None = None) -> argparse.Namespace:
        return argparse.Namespace(
            input_pptx=source,
            target_size_mb=None,
            output=output,
            image_profile="high",
            image_ssim_threshold=0.99,
            video_ssim_threshold=0.95,
            quality_mode="safe",
            work_dir=None,
            keep_work_dir=False,
        )

    def test_history_recorded_and_second_run_skips(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            library = root / "lib"
            library.mkdir()
            source = root / "photo.png"
            Image.new("RGB", (128, 128), (10, 120, 200)).save(source)
            out1 = root / "out1.png"
            args = self._args(source, out1)
            result = compact_standalone_image(
                args, logger=lambda _: None, library_root=library
            )
            self.assertFalse(result["skipped"])
            digest = hashlib.sha256(source.read_bytes()).hexdigest()
            self.assertIsNotNone(lookup_compression_history(library, digest))
            compressed_hash = hashlib.sha256(out1.read_bytes()).hexdigest()
            self.assertIsNotNone(lookup_compression_history(library, compressed_hash))
            renamed = root / "renamed-output.png"
            shutil.copy2(out1, renamed)
            out2 = root / "out2.png"
            with patch("pptx_video_compactor.encode_image_asset") as encode_mock:
                compact_standalone_image(
                    self._args(renamed, out2),
                    logger=lambda _: None,
                    library_root=library,
                )
            encode_mock.assert_not_called()
            self.assertTrue(out2.is_file())

    def test_no_library_root_still_compresses(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "photo.png"
            Image.new("RGB", (128, 128), (10, 120, 200)).save(source)
            out = root / "out.png"
            result = compact_standalone_image(
                self._args(source, out),
                logger=lambda _: None,
                library_root=None,  # image archive disabled scenario
            )
            self.assertFalse(result["skipped"])
            self.assertTrue(out.is_file())

    def test_failed_run_does_not_record_history(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            library = root / "lib"
            library.mkdir()
            source = root / "photo.png"
            Image.new("RGB", (128, 128), (10, 120, 200)).save(source)
            digest = hashlib.sha256(source.read_bytes()).hexdigest()
            with (
                patch(
                    "pptx_video_compactor.write_standalone_report",
                    side_effect=RuntimeError("report failed"),
                ),
                self.assertRaisesRegex(RuntimeError, "report failed"),
            ):
                compact_standalone_image(
                    self._args(source, root / "out.png"),
                    logger=lambda _: None,
                    library_root=library,
                )
            self.assertIsNone(lookup_compression_history(library, digest))


class DocumentBackendWiringTest(unittest.TestCase):
    def test_docx_xlsx_accept_history_params(self) -> None:
        import inspect

        import docx_image_compactor
        import xlsx_image_compactor

        for func in (
            docx_image_compactor.compact_docx,
            xlsx_image_compactor.compact_xlsx,
        ):
            params = inspect.signature(func).parameters
            self.assertIn("library_root", params)
            self.assertIn("skip_compressed", params)

    def test_pdf_backend_does_not_need_history_params(self) -> None:
        import inspect

        import pdf_image_compactor

        params = inspect.signature(pdf_image_compactor.compact_pdf).parameters
        self.assertNotIn("library_root", params)


if __name__ == "__main__":
    unittest.main()
