import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from PIL import Image

from pptx_output_watermark import export_pipeline as pipeline
from pptx_output_watermark.dependencies import _needs_pdf_engine
from pptx_output_watermark.models import ExportOptions


class ExportSafetyTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name).resolve()
        self.source = self.root / "sample.png"
        self.source.write_bytes(b"original")
        self.options = ExportOptions(input_path=self.source)
        self.default = self.root / "sample_watermarked.png"

    def export(self):
        return pipeline.export_document(self.options, logger=lambda _: None)

    def test_actual_image_format_and_alpha(self):
        for suffix, fmt in (
            ("bmp", "BMP"),
            ("gif", "GIF"),
            ("tif", "TIFF"),
            ("tiff", "TIFF"),
            ("webp", "WEBP"),
            ("png", "PNG"),
        ):
            with self.subTest(suffix=suffix):
                source = self.source.with_suffix("." + suffix)
                Image.new("RGBA", (240, 120), (0, 0, 0, 0)).save(source)
                self.options = ExportOptions(input_path=source, output_format=suffix)
                self.options.watermark.enabled = True
                self.options.watermark.text = "Sample"
                with Image.open(self.export()) as output:
                    self.assertEqual(output.format, fmt)
                    self.assertEqual(output.size, (240, 120))
                    if suffix in {"png", "webp", "tif", "tiff"}:
                        self.assertEqual(output.getchannel("A").getextrema()[0], 0)
                self.assertFalse(_needs_pdf_engine(self.options))

    def test_multiframe_input_is_not_flattened(self):
        for suffix in ("gif", "tiff"):
            source = self.source.with_suffix("." + suffix)
            Image.new("RGB", (30, 20), "red").save(
                source,
                save_all=True,
                append_images=[Image.new("RGB", (30, 20), "blue")],
            )
            self.options = ExportOptions(input_path=source)
            self.options.watermark.enabled = True
            with self.assertRaisesRegex(ValueError, "Multi-frame"):
                self.export()
            self.assertFalse(source.with_name("sample_watermarked." + suffix).exists())

    def test_non_link_volume_and_explicit_replacement(self):
        with patch.object(pipeline.os, "link", side_effect=OSError("unsupported")):
            self.assertEqual(self.export(), self.default)
        self.options.output_path = self.default
        self.default.write_bytes(b"old")
        self.assertEqual(self.export().read_bytes(), b"original")

    def test_document_round_trips(self):
        from zipfile import ZipFile

        from pptx import Presentation
        from pypdf import PdfReader
        from reportlab.pdfgen.canvas import Canvas
        from test_docx_image_watermark import make_docx

        deck = Presentation()
        deck.slides.add_slide(deck.slide_layouts[6])
        deck.save(self.root / "sample.pptx")
        make_docx(self.root / "sample.docx")
        pdf = Canvas(str(self.root / "sample.pdf"))
        pdf.drawString(20, 40, "Example")
        pdf.save()
        for fmt in ("pptx", "pdf", "docx"):
            with self.subTest(fmt=fmt):
                source = self.source.with_suffix("." + fmt)
                original = source.read_bytes()
                self.options = ExportOptions(input_path=source, output_format=fmt)
                self.options.watermark.enabled = True
                self.options.watermark.text = "Sample"
                output = self.export()
                self.assertEqual(source.read_bytes(), original)
                if fmt == "pdf":
                    pages = PdfReader(output).pages
                    self.assertEqual(len(pages), 1)
                    self.assertIn("Sample", pages[0].extract_text())
                elif fmt == "pptx":
                    self.assertEqual(len(Presentation(output).slides[0].shapes), 1)
                else:
                    with ZipFile(output) as doc, ZipFile(source) as before:
                        self.assertEqual(
                            doc.read("word/document.xml"),
                            before.read("word/document.xml"),
                        )
                        self.assertNotEqual(output.read_bytes(), original)

    def test_repeat_keeps_existing_results(self):
        self.default.write_bytes(b"previous")
        self.assertEqual(self.export().name, "sample_watermarked_2.png")
        self.assertEqual(self.export().name, "sample_watermarked_3.png")
        self.assertEqual(self.default.read_bytes(), b"previous")

    def test_output_aliases_cannot_replace_input(self):
        alias = self.root / "alias.png"
        alias.hardlink_to(self.source)
        for path in (self.source, self.source.with_suffix(".jpg"), alias):
            with self.subTest(path=path):
                self.options.output_path = path
                with self.assertRaisesRegex(ValueError, "overwrite"):
                    self.export()
                self.assertEqual(self.source.read_bytes(), b"original")

    def test_failure_keeps_explicit_destination(self):
        self.default.write_bytes(b"previous")
        self.options.output_path = self.default

        def fail(source, target, **kwargs):
            target.write_bytes(b"partial")
            raise RuntimeError("interrupted")

        with patch.object(pipeline, "_export_standalone_image", fail):
            with self.assertRaisesRegex(RuntimeError, "interrupted"):
                self.export()
        self.assertEqual(self.default.read_bytes(), b"previous")
        self.assertEqual(set(self.root.iterdir()), {self.source, self.default})

    def test_worker_keeps_requested_format_and_continues_batch(self):
        from pptx_output_watermark.gui import STRINGS, ExportWorker

        first = self.root / "slides.pptx"
        second = self.root / "notes.docx"
        settings = Mock()
        settings.export_options.side_effect = lambda p: ExportOptions(
            input_path=p, output_format="pdf"
        )
        worker = ExportWorker([first, second], settings, STRINGS["en"])
        completed = []
        worker.finished.connect(
            lambda results, errors, stopped: completed.append(
                (results, errors, stopped)
            )
        )
        target = self.root / "notes.pdf"
        target.write_bytes(b"pdf")
        with patch(
            "pptx_output_watermark.gui.export_document",
            side_effect=[RuntimeError("LibreOffice failed"), target],
        ) as export:
            worker.run()
        self.assertEqual(
            [call.args[0].input_path for call in export.call_args_list], [first, second]
        )
        self.assertEqual(
            completed, [([(second, target, 3)], [(first, "LibreOffice failed")], False)]
        )

    def test_destination_appearing_during_export_is_preserved(self):
        def race(source, target, **kwargs):
            self.default.write_bytes(b"concurrent")
            target.write_bytes(b"rendered")
            return target

        with patch.object(pipeline, "_export_standalone_image", race):
            with self.assertRaises(FileExistsError):
                self.export()
        self.assertEqual(self.default.read_bytes(), b"concurrent")

    def test_default_skips_symlink(self):
        try:
            self.default.symlink_to(self.root / "absent.png")
        except OSError as exc:
            self.skipTest(str(exc))
        self.assertEqual(self.export().name, "sample_watermarked_2.png")
        self.assertFalse(self.default.exists())
