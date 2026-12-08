from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from PySide6.QtWidgets import QApplication

from pptx_output_watermark.dependencies import _needs_pdf_engine
from pptx_output_watermark.export_pipeline import (
    default_output_path,
    effective_output_format,
)
from pptx_output_watermark.gui import MainWindow
from pptx_output_watermark.models import ExportOptions


class DocxImageWatermarkIntegrationTest(unittest.TestCase):
    def test_docx_output_is_limited_to_word_and_needs_no_pdf_engine(self) -> None:
        docx = Path("sample.docx")
        self.assertEqual(effective_output_format(docx, "docx"), "docx")
        self.assertEqual(effective_output_format(Path("sample.pdf"), "docx"), "pdf")
        self.assertEqual(effective_output_format(Path("sample.pptx"), "docx"), "pdf")
        self.assertEqual(
            default_output_path(docx, "docx", "editable").name,
            "sample_images_watermarked.docx",
        )
        options = ExportOptions(input_path=docx, output_format="docx")
        self.assertFalse(_needs_pdf_engine(options))

    def test_word_only_queue_can_select_docx_image_watermarking(self) -> None:
        app = QApplication.instance() or QApplication([])
        window = MainWindow()
        try:
            with tempfile.TemporaryDirectory() as temp_dir:
                source = Path(temp_dir) / "sample.docx"
                source.touch()
                window.set_files([source])
                window.output_format_select.setCurrentIndex(
                    window.output_format_select.findData("docx")
                )
                app.processEvents()
                settings = window.current_settings([source.resolve()])
                self.assertEqual(settings.output_format, "docx")
                self.assertEqual(settings.output_mode, "editable")
                self.assertEqual(
                    settings.effective_output_format_for_path(source), "docx"
                )
                self.assertFalse(window.output_mode_select.isEnabled())

                window.output_format_select.setCurrentIndex(
                    window.output_format_select.findData("pdf")
                )
                window.output_mode_select.setCurrentIndex(
                    window.output_mode_select.findData("image")
                )
                app.processEvents()
                self.assertEqual(
                    window.current_settings([source.resolve()]).output_mode, "image"
                )
                window.output_format_select.setCurrentIndex(
                    window.output_format_select.findData("docx")
                )
                app.processEvents()
                self.assertEqual(
                    window.current_settings([source.resolve()]).output_mode,
                    "editable",
                )

                pdf = Path(temp_dir) / "sample.pdf"
                pdf.touch()
                window.set_files([source, pdf])
                app.processEvents()
                mixed_settings = window.current_settings(window.input_paths)
                self.assertEqual(mixed_settings.output_format, "pdf")
        finally:
            window.close()
            app.processEvents()


if __name__ == "__main__":
    unittest.main()
