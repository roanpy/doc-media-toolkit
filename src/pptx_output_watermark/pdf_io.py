from __future__ import annotations

from pathlib import Path
from typing import IO, Any

from pypdf import PdfReader, apply_configuration, get_configuration


# LibreOffice can emit very large page/content streams for image-heavy decks.
# Recent pypdf releases cap declared stream lengths at 75 MB by default, which
# breaks otherwise valid editable-PDF watermark workflows on large presentations.
MAX_PDF_STREAM_LENGTH = 512_000_000
MAX_PDF_PAGE_POINTS = 14_400.0


def configure_pypdf_limits():
    # Scope the larger declared length to this operation. Leave decompression
    # budgets and readers in other workspaces untouched.
    return apply_configuration(
        maximum_declared_stream_length=max(
            get_configuration().maximum_declared_stream_length, MAX_PDF_STREAM_LENGTH
        )
    )


def validate_pdf_page_size(width: float, height: float) -> None:
    if (
        width <= 0
        or height <= 0
        or width > MAX_PDF_PAGE_POINTS
        or height > MAX_PDF_PAGE_POINTS
    ):
        raise ValueError(f"Unsupported PDF page size: {width:g} x {height:g} points")


def open_pdf_reader(stream: str | Path | IO[Any]) -> PdfReader:
    with configure_pypdf_limits():
        return PdfReader(stream, strict=False)
