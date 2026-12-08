from __future__ import annotations

import io
import tempfile
import unittest
from pathlib import Path
from zipfile import ZIP_STORED, ZipFile

from PIL import Image, ImageChops

from pptx_output_watermark.docx_image_watermark import watermark_docx_images
from pptx_output_watermark.models import WatermarkOptions


RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _image_bytes(size: tuple[int, int], color: tuple[int, int, int]) -> bytes:
    output = io.BytesIO()
    Image.new("RGB", size, color).save(output, format="PNG")
    return output.getvalue()


def _jpeg_bytes(size: tuple[int, int], color: tuple[int, int, int]) -> bytes:
    output = io.BytesIO()
    Image.new("RGB", size, color).save(output, format="JPEG", quality=90)
    return output.getvalue()


def _animated_gif_bytes(size: tuple[int, int]) -> bytes:
    first = Image.new("RGB", size, (220, 30, 30))
    second = Image.new("RGB", size, (30, 30, 220))
    output = io.BytesIO()
    first.save(
        output,
        format="GIF",
        save_all=True,
        append_images=[second],
        duration=100,
        loop=0,
    )
    return output.getvalue()


def make_docx(
    path: Path,
    *,
    include_animated_gif: bool = False,
    jpeg_second: bool = False,
    signed: bool = False,
) -> None:
    image = _image_bytes((640, 360), (24, 92, 164))
    document_xml = (
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        f'xmlns:r="{OFFICE_RELS}">'
        "<w:body>"
        '<w:p><w:r><w:drawing><w:inline><w:extent cx="3200000" cy="1800000"/>'
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:blipFill><a:blip r:embed="rIdImage1"/></pic:blipFill>'
        "</pic:pic></a:graphicData></a:graphic></w:inline></w:drawing></w:r></w:p>"
        '<w:p><w:r><w:drawing><w:inline><w:extent cx="1600000" cy="900000"/>'
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:blipFill><a:blip r:embed="rIdImage1"/></pic:blipFill>'
        "</pic:pic></a:graphicData></a:graphic></w:inline></w:drawing></w:r></w:p>"
        '<w:p><w:r><w:drawing><w:inline><w:extent cx="2400000" cy="1350000"/>'
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:blipFill><a:blip r:embed="rIdImage2"/></pic:blipFill>'
        "</pic:pic></a:graphicData></a:graphic></w:inline></w:drawing></w:r></w:p>"
        "<w:sectPr/></w:body></w:document>"
    )
    signature = (
        f'<Relationship Id="sig" '
        f'Type="{RELATIONSHIPS}/digital-signature/origin" '
        'Target="_xmlsignatures/origin.sigs"/>'
        if signed
        else ""
    )
    relationships = [
        f'<Relationship Id="rIdImage1" Type="{OFFICE_RELS}/image" '
        'Target="media/image1.png"/>'
    ]
    if include_animated_gif:
        relationships.append(
            f'<Relationship Id="rIdImage2" Type="{OFFICE_RELS}/image" '
            'Target="media/animated.gif"/>'
        )
    elif jpeg_second:
        relationships.append(
            f'<Relationship Id="rIdImage2" Type="{OFFICE_RELS}/image" '
            'Target="media/image2.jpg"/>'
        )
    else:
        relationships.append(
            f'<Relationship Id="rIdImage2" Type="{OFFICE_RELS}/image" '
            'Target="media/image2.png"/>'
        )
    defaults = (
        '<Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        '<Default Extension="gif" ContentType="image/gif"/>'
        '<Default Extension="jpg" ContentType="image/jpeg"/>'
    )
    with ZipFile(path, "w", ZIP_STORED) as archive:
        archive.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            f"{defaults}"
            '<Override PartName="/word/document.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            "</Types>",
        )
        archive.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="{RELATIONSHIPS}">'
            f'<Relationship Id="doc" Type="{OFFICE_RELS}/officeDocument" '
            'Target="word/document.xml"/>'
            f"{signature}</Relationships>",
        )
        archive.writestr("word/document.xml", document_xml)
        archive.writestr(
            "word/_rels/document.xml.rels",
            f'<Relationships xmlns="{RELATIONSHIPS}">'
            + "".join(relationships)
            + "</Relationships>",
        )
        archive.writestr("word/media/image1.png", image)
        if include_animated_gif:
            archive.writestr(
                "word/media/animated.gif",
                _animated_gif_bytes((320, 180)),
            )
        elif jpeg_second:
            archive.writestr(
                "word/media/image2.jpg",
                _jpeg_bytes((320, 180), (180, 84, 48)),
            )
        else:
            archive.writestr(
                "word/media/image2.png",
                _image_bytes((320, 180), (180, 84, 48)),
            )
        archive.writestr("word/media/unreferenced.bin", b"not referenced")
        archive.writestr("word/settings.xml", b"settings-must-not-change")
        if signed:
            archive.writestr("_xmlsignatures/origin.sigs", b"signature")


class DocxImageWatermarkTest(unittest.TestCase):
    def test_watermarks_referenced_images_and_preserves_layout_parts(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "input.docx"
            output = root / "output.docx"
            make_docx(source)
            source_before = source.read_bytes()

            result = watermark_docx_images(
                source,
                output,
                WatermarkOptions(
                    enabled=True,
                    text="CONFIDENTIAL",
                    color="#FFFFFF",
                    opacity=0.8,
                    font_size=28,
                    spacing=96,
                    margin=24,
                    angle=315,
                ),
                logger=lambda _: None,
            )

            self.assertEqual(result["referenced_image_count"], 2)
            self.assertEqual(result["watermarked_image_count"], 2)
            self.assertEqual(result["skipped_image_count"], 0)
            self.assertEqual(source.read_bytes(), source_before)
            with ZipFile(source) as before, ZipFile(output) as after:
                self.assertEqual(set(before.namelist()), set(after.namelist()))
                changed = {"word/media/image1.png", "word/media/image2.png"}
                for name in set(before.namelist()) - changed:
                    self.assertEqual(before.read(name), after.read(name), name)
                with Image.open(
                    io.BytesIO(before.read("word/media/image1.png"))
                ) as original:
                    original.load()
                    with Image.open(
                        io.BytesIO(after.read("word/media/image1.png"))
                    ) as watermarked:
                        watermarked.load()
                        self.assertEqual(original.size, watermarked.size)
                        difference = ImageChops.difference(
                            original.convert("RGB"), watermarked.convert("RGB")
                        )
                        self.assertIsNotNone(difference.getbbox())

    def test_image_watermark_uses_existing_watermark_rendering(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "input.docx"
            output = root / "output.docx"
            logo = root / "logo.png"
            Image.new("RGBA", (40, 20), (255, 255, 255, 220)).save(logo)
            make_docx(source)

            result = watermark_docx_images(
                source,
                output,
                WatermarkOptions(
                    enabled=True,
                    kind="image",
                    image_path=logo,
                    image_width=72,
                    opacity=0.8,
                    spacing=100,
                    margin=20,
                    angle=315,
                ),
                logger=lambda _: None,
            )

            self.assertEqual(result["watermarked_image_count"], 2)
            with ZipFile(source) as before, ZipFile(output) as after:
                self.assertNotEqual(
                    before.read("word/media/image1.png"),
                    after.read("word/media/image1.png"),
                )

    def test_jpeg_without_exif_is_rewritten_as_jpeg(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "input.docx"
            output = root / "output.docx"
            make_docx(source, jpeg_second=True)

            result = watermark_docx_images(
                source,
                output,
                WatermarkOptions(enabled=True, opacity=0.8),
                logger=lambda _: None,
            )

            self.assertEqual(result["watermarked_image_count"], 2)
            with ZipFile(output) as archive:
                with Image.open(
                    io.BytesIO(archive.read("word/media/image2.jpg"))
                ) as image:
                    image.load()
                    self.assertEqual(image.format, "JPEG")
                    self.assertEqual(image.size, (320, 180))

    def test_skips_animated_gif_without_changing_its_bytes(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "input.docx"
            output = root / "output.docx"
            make_docx(source, include_animated_gif=True)
            messages: list[str] = []

            result = watermark_docx_images(
                source,
                output,
                WatermarkOptions(enabled=True, opacity=0.8),
                logger=messages.append,
            )

            self.assertEqual(result["watermarked_image_count"], 1)
            self.assertEqual(result["skipped_image_count"], 1)
            self.assertIn("animated.gif", result["skipped_images"][0]["media_path"])
            self.assertTrue(any("animated.gif" in message for message in messages))
            with ZipFile(source) as before, ZipFile(output) as after:
                self.assertEqual(
                    before.read("word/media/animated.gif"),
                    after.read("word/media/animated.gif"),
                )

    def test_refuses_signed_documents_source_overwrite_and_invalid_packages(
        self,
    ) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            signed = root / "signed.docx"
            make_docx(signed, signed=True)
            with self.assertRaisesRegex(RuntimeError, "Digitally signed"):
                watermark_docx_images(
                    signed,
                    root / "signed-output.docx",
                    WatermarkOptions(enabled=True),
                    logger=lambda _: None,
                )

            source = root / "source.docx"
            make_docx(source)
            with self.assertRaisesRegex(ValueError, "must not overwrite"):
                watermark_docx_images(
                    source,
                    source,
                    WatermarkOptions(enabled=True),
                    logger=lambda _: None,
                )

            invalid = root / "invalid.docx"
            invalid.write_bytes(b"not a zip package")
            with self.assertRaisesRegex(RuntimeError, "Encrypted or invalid"):
                watermark_docx_images(
                    invalid,
                    root / "invalid-output.docx",
                    WatermarkOptions(enabled=True),
                    logger=lambda _: None,
                )

    def test_writes_no_misleading_output_when_no_image_can_be_processed(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "vector-only.docx"
            output = root / "vector-only-output.docx"
            with ZipFile(source, "w", ZIP_STORED) as archive:
                archive.writestr(
                    "[Content_Types].xml",
                    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                    '<Default Extension="rels" '
                    'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                    '<Default Extension="xml" ContentType="application/xml"/>'
                    '<Default Extension="emf" ContentType="image/x-emf"/>'
                    '<Override PartName="/word/document.xml" '
                    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                    "</Types>",
                )
                archive.writestr(
                    "_rels/.rels",
                    f'<Relationships xmlns="{RELATIONSHIPS}">'
                    f'<Relationship Id="doc" Type="{OFFICE_RELS}/officeDocument" '
                    'Target="word/document.xml"/></Relationships>',
                )
                archive.writestr(
                    "word/document.xml",
                    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                    "<w:body><w:sectPr/></w:body></w:document>",
                )
                archive.writestr(
                    "word/_rels/document.xml.rels",
                    f'<Relationships xmlns="{RELATIONSHIPS}">'
                    f'<Relationship Id="image" Type="{OFFICE_RELS}/image" '
                    'Target="media/image1.emf"/></Relationships>',
                )
                archive.writestr("word/media/image1.emf", b"unsupported vector")

            with self.assertRaisesRegex(
                RuntimeError, "No referenced Word raster image could be watermarked"
            ):
                watermark_docx_images(
                    source,
                    output,
                    WatermarkOptions(enabled=True),
                    logger=lambda _: None,
                )
            self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main()
