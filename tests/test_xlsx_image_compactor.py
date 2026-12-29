from __future__ import annotations

import hashlib
import json
import shutil
import tempfile
import unittest
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from pptx_output_watermark.libreoffice_runner import resolve_soffice_path
from pptx_video_compactor import lookup_compression_history
from xlsx_image_compactor import compact_xlsx

FIXTURE = Path(__file__).parent / "fixtures" / "smart_target_sample.xlsx"


def copy_fixture(root: Path, name: str = "sample.xlsx") -> Path:
    target = root / name
    shutil.copy2(FIXTURE, target)
    return target


class XlsxImageCompactorTest(unittest.TestCase):
    @unittest.skipUnless(shutil.which("ffmpeg"), "requires media tools")
    def test_cancel_after_packaging_removes_only_new_output(self) -> None:
        from pptx_video_compactor import CancelledError

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = copy_fixture(root)
            target = 0.25
            original = source.read_bytes()
            output = root / "result.xlsx"
            with self.assertRaises(CancelledError):
                compact_xlsx(
                    source, target, output=output, cancel_callback=output.exists
                )
            self.assertEqual(source.read_bytes(), original)
            self.assertEqual(list(root.iterdir()), [source])

    def test_compresses_images_and_preserves_workbook_parts(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = copy_fixture(root)
            output = root / "compressed.xlsx"
            library = root / "library"
            library.mkdir()

            result = compact_xlsx(
                source,
                0.25,
                output=output,
                validate_render=False,
                library_root=library,
                logger=lambda _: None,
            )

            self.assertLess(output.stat().st_size, source.stat().st_size)
            with ZipFile(source) as before, ZipFile(output) as after:
                after_names = set(after.namelist())
                tagged = [name for name in after_names if ".dmt-" in name]
                self.assertEqual(len(tagged), 1, after_names)
                self.assertNotIn("xl/media/image.jpg", after_names)
                for name in before.namelist():
                    if not name.startswith("xl/media/"):
                        if name.endswith(".rels"):
                            continue
                        self.assertEqual(before.read(name), after.read(name), name)
                self.assertNotEqual(
                    before.read("xl/media/image.jpg"),
                    after.read(tagged[0]),
                )
                source_hash = hashlib.sha256(
                    before.read("xl/media/image.jpg")
                ).hexdigest()
                compressed_hash = hashlib.sha256(after.read(tagged[0])).hexdigest()
            self.assertEqual(
                lookup_compression_history(library, source_hash)["matched_content"],
                "source",
            )
            self.assertEqual(
                lookup_compression_history(library, compressed_hash)["matched_content"],
                "compressed",
            )
            report = json.loads(result["report_path"].read_text(encoding="utf-8"))
            image = report["images"][0]
            self.assertEqual(image["occurrences"][0]["slide_number"], 2)
            self.assertIn("Summary", image["occurrences"][0]["owner_path"])
            self.assertEqual(
                report["presentation"]["render_validation"]["status"],
                "not_requested",
            )

    @unittest.skipUnless(
        Path(resolve_soffice_path()).is_file(), "LibreOffice is not installed"
    )
    def test_libreoffice_pdf_layout_validation(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = copy_fixture(root)
            output = root / "compressed.xlsx"

            result = compact_xlsx(
                source, 0.25, output=output, validate_render=True, logger=lambda _: None
            )

            report = json.loads(result["report_path"].read_text(encoding="utf-8"))
            validation = report["presentation"]["render_validation"]
            self.assertEqual(validation["status"], "passed")
            self.assertEqual(validation["page_count"], 3)
            self.assertGreaterEqual(validation["minimum_page_ssim"], 0.985)

    def test_xlsm_macro_bytes_are_preserved(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = copy_fixture(root, "sample.xlsm")
            with ZipFile(source, "a", compression=ZIP_DEFLATED) as archive:
                archive.writestr("xl/vbaProject.bin", b"macro-bytes-must-not-change")
            output = root / "compressed.xlsm"

            compact_xlsx(
                source,
                0.25,
                output=output,
                validate_render=False,
                logger=lambda _: None,
            )

            with ZipFile(output) as archive:
                self.assertEqual(
                    archive.read("xl/vbaProject.bin"), b"macro-bytes-must-not-change"
                )

    def test_refuses_signed_invalid_and_legacy_workbooks(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            signed = copy_fixture(root, "signed.xlsx")
            with ZipFile(signed, "a", compression=ZIP_DEFLATED) as archive:
                archive.writestr("_xmlsignatures/sig1.xml", b"<Signature/>")
            with self.assertRaisesRegex(RuntimeError, "Digitally signed"):
                compact_xlsx(signed, 0.25, validate_render=False, logger=lambda _: None)

            invalid = root / "invalid.xlsx"
            invalid.write_bytes(b"not-an-ooxml-package")
            with self.assertRaisesRegex(RuntimeError, "Encrypted or invalid"):
                compact_xlsx(
                    invalid, 0.01, validate_render=False, logger=lambda _: None
                )

            legacy = root / "legacy.xls"
            legacy.write_bytes(b"legacy")
            with self.assertRaisesRegex(ValueError, "XLSX/XLSM"):
                compact_xlsx(legacy, 0.01, validate_render=False, logger=lambda _: None)

    def test_source_under_target_is_skipped_without_duplicate_workbook(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = copy_fixture(Path(temp_dir))
            result = compact_xlsx(
                source,
                source.stat().st_size / 1_000_000 + 0.1,
                validate_render=False,
                logger=lambda _: None,
            )
            self.assertTrue(result["skipped"])
            self.assertEqual(result["output"], source.resolve())
            self.assertTrue(result["report_path"].is_file())

    def test_forced_mode_requires_safe_output_and_confirmation(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = copy_fixture(root)
            with self.assertRaisesRegex(ValueError, "explicit confirmation"):
                compact_xlsx(
                    source,
                    0.25,
                    output=root / "forced.xlsx",
                    forced=True,
                    validate_render=False,
                    logger=lambda _: None,
                )


if __name__ == "__main__":
    unittest.main()
