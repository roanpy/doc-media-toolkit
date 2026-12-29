from __future__ import annotations

import hashlib
import io
import json
import tempfile
import shutil
import unittest
from pathlib import Path
from zipfile import ZIP_STORED, ZipFile

from defusedxml.common import EntitiesForbidden
from PIL import Image

from docx_image_compactor import compact_docx
from pptx_output_watermark.libreoffice_runner import resolve_soffice_path
from pptx_video_compactor import lookup_compression_history


RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def make_docx(
    path: Path,
    *,
    signed: bool = False,
    macro: bool = False,
    unsafe_relationships: bool = False,
) -> None:
    image_bytes = io.BytesIO()
    Image.new("RGB", (900, 900), (40, 100, 180)).save(
        image_bytes, format="PNG", compress_level=0
    )
    signature = (
        f'<Relationship Id="sig" Type="{RELATIONSHIPS}/digital-signature/origin" '
        'Target="_xmlsignatures/origin.sigs"/>'
        if signed
        else ""
    )
    with ZipFile(path, "w", ZIP_STORED) as archive:
        archive.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="png" ContentType="image/png"/>'
            '<Override PartName="/word/document.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            "</Types>",
        )
        archive.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="{RELATIONSHIPS}">'
            f'<Relationship Id="doc" Type="{OFFICE_RELS}/officeDocument" Target="word/document.xml"/>'
            f"{signature}</Relationships>",
        )
        archive.writestr(
            "word/document.xml",
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            f'xmlns:r="{OFFICE_RELS}"><w:body><w:p><w:r><w:drawing/>'
            "</w:r></w:p><w:sectPr/></w:body></w:document>",
        )
        relationships = (
            '<!DOCTYPE Relationships [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>'
            f'<Relationships xmlns="{RELATIONSHIPS}">'
            f'<Relationship Id="image" Type="{OFFICE_RELS}/image" '
            'Target="&xxe;"/></Relationships>'
            if unsafe_relationships
            else f'<Relationships xmlns="{RELATIONSHIPS}">'
            f'<Relationship Id="image" Type="{OFFICE_RELS}/image" '
            'Target="media/image1.png"/></Relationships>'
        )
        archive.writestr("word/_rels/document.xml.rels", relationships)
        archive.writestr("word/media/image1.png", image_bytes.getvalue())
        archive.writestr("word/settings.xml", b"settings-must-not-change")
        if signed:
            archive.writestr("_xmlsignatures/origin.sigs", b"signed")
        if macro:
            archive.writestr("word/vbaProject.bin", b"macro-must-not-change")


class DocxImageCompactorTest(unittest.TestCase):
    @unittest.skipUnless(shutil.which("ffmpeg"), "requires media tools")
    def test_cancel_after_packaging_removes_only_new_output(self) -> None:
        from pptx_video_compactor import CancelledError

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "original.docx"
            make_docx(source)
            target = 0.3
            original = source.read_bytes()
            output = root / "result.docx"
            with self.assertRaises(CancelledError):
                compact_docx(
                    source, target, output=output, cancel_callback=output.exists
                )
            self.assertEqual(source.read_bytes(), original)
            self.assertEqual(list(root.iterdir()), [source])

    def test_structure_validation_rejects_unrelated_relationship_changes(self) -> None:
        from docx_image_compactor import _validate_structure

        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "source.docx"
            changed = root / "changed.docx"
            make_docx(source)
            with ZipFile(source) as original, ZipFile(changed, "w") as candidate:
                for info in original.infolist():
                    data = original.read(info.filename)
                    if info.filename == "word/_rels/document.xml.rels":
                        data = data.replace(b"media/image1.png", b"media/other.png")
                    candidate.writestr(info, data)
            with self.assertRaisesRegex(RuntimeError, "relationships changed"):
                _validate_structure(source, changed, set())
            invalid = root / "invalid-relationship-element.docx"
            with ZipFile(source) as original, ZipFile(invalid, "w") as candidate:
                for info in original.infolist():
                    data = original.read(info.filename)
                    if info.filename == "word/_rels/document.xml.rels":
                        data = data.replace(b"Relationships", b"NotRelationships")
                    candidate.writestr(info, data)
            with self.assertRaisesRegex(RuntimeError, "relationships changed"):
                _validate_structure(source, invalid, set())

    def test_compresses_only_referenced_media_and_preserves_package_parts(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "input.docm"
            output = root / "output.docm"
            library = root / "library"
            library.mkdir()
            make_docx(source, macro=True)

            result = compact_docx(
                source,
                0.3,
                output=output,
                validate_render=False,
                library_root=library,
                logger=lambda _: None,
            )

            self.assertLess(output.stat().st_size, source.stat().st_size)
            self.assertLessEqual(output.stat().st_size, 300_000)
            with ZipFile(source) as before, ZipFile(output) as after:
                after_names = set(after.namelist())
                tagged = [name for name in after_names if ".dmt-" in name]
                self.assertEqual(len(tagged), 1, after_names)
                self.assertNotIn("word/media/image1.png", after_names)
                for name in set(before.namelist()) - {"word/media/image1.png"}:
                    if name.endswith(".rels"):
                        continue
                    self.assertEqual(before.read(name), after.read(name), name)
                self.assertLess(
                    len(after.read(tagged[0])),
                    len(before.read("word/media/image1.png")),
                )
                source_hash = hashlib.sha256(
                    before.read("word/media/image1.png")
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
            self.assertEqual(report["target"]["status"], "met")
            self.assertTrue(report["presentation"]["macro_parts_preserved"])
            self.assertTrue(result["report_path"].with_suffix(".md").is_file())

    def test_refuses_signed_documents(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "signed.docx"
            make_docx(source, signed=True)
            with self.assertRaisesRegex(RuntimeError, "Digitally signed"):
                compact_docx(source, 0.3, logger=lambda _: None)

    def test_rejects_unsafe_xml_entities(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "unsafe.docx"
            make_docx(source, unsafe_relationships=True)
            with self.assertRaises(EntitiesForbidden):
                compact_docx(source, 0.3, logger=lambda _: None)

    def test_refuses_invalid_packages_and_source_overwrite(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            invalid = root / "invalid.docx"
            invalid.write_bytes(b"not a Word package")
            with self.assertRaisesRegex(RuntimeError, "Encrypted or invalid"):
                compact_docx(invalid, 0.001, logger=lambda _: None)

            source = root / "valid.docx"
            make_docx(source)
            with self.assertRaisesRegex(ValueError, "must not overwrite"):
                compact_docx(source, 0.3, output=source, logger=lambda _: None)

    def test_forced_mode_requires_failed_safe_output_and_confirmation(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "valid.docx"
            make_docx(source)
            with self.assertRaisesRegex(ValueError, "explicit confirmation"):
                compact_docx(
                    source,
                    0.3,
                    output=root / "forced.docx",
                    forced=True,
                    logger=lambda _: None,
                )

            safe_output = root / "safe.docx"
            safe_output.write_bytes(b"small")
            with self.assertRaisesRegex(ValueError, "safe output above target"):
                compact_docx(
                    source,
                    0.3,
                    output=root / "forced.docx",
                    forced=True,
                    safe_output=safe_output,
                    confirm_forced=True,
                    logger=lambda _: None,
                )

    def test_source_under_target_is_skipped_without_duplicate_document(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "small.docx"
            make_docx(source)

            result = compact_docx(source, 10, logger=lambda _: None)

            self.assertTrue(result["skipped"])
            self.assertEqual(result["output"], source.resolve())
            report = json.loads(result["report_path"].read_text(encoding="utf-8"))
            self.assertEqual(report["target"]["status"], "source_already_meets")
            self.assertFalse(next(source.parent.glob("*_compressed_*"), None))

    @unittest.skipUnless(Path(resolve_soffice_path()).is_file(), "LibreOffice required")
    def test_real_docx_pdf_layout_validation(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = Path(__file__).parent / "fixtures" / "smart_target_sample.docx"
            output = root / "output.docx"

            result = compact_docx(source, 0.2, output=output, logger=lambda _: None)

            validation = json.loads(result["report_path"].read_text(encoding="utf-8"))[
                "presentation"
            ]["render_validation"]
            self.assertEqual(validation["status"], "passed")
            self.assertGreaterEqual(validation["minimum_page_ssim"], 0.985)


if __name__ == "__main__":
    unittest.main()
