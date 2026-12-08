from __future__ import annotations

import os
import posixpath
import shutil
import tempfile
import time
from pathlib import Path
from typing import Any, Callable
from zipfile import BadZipFile, ZipFile

from defusedxml import ElementTree as ET
from PIL import Image, UnidentifiedImageError

from pptx_video_compactor import referenced_ooxml_images

from .models import WatermarkOptions
from .watermarking import build_watermark_overlay

Logger = Callable[[str], None]

_RASTER_FORMATS = {"BMP", "GIF", "JPEG", "PNG", "TIFF", "WEBP"}
_RASTER_SUFFIX_FORMATS = {
    ".bmp": "BMP",
    ".gif": "GIF",
    ".jpe": "JPEG",
    ".jpeg": "JPEG",
    ".jpg": "JPEG",
    ".png": "PNG",
    ".tif": "TIFF",
    ".tiff": "TIFF",
    ".webp": "WEBP",
}
_RELATIONSHIPS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


class UnsupportedDocxImage(RuntimeError):
    """An image cannot be safely watermarked without changing its format."""


def _is_digitally_signed(archive: ZipFile) -> bool:
    names = set(archive.namelist())
    if any(name.lower().startswith("_xmlsignatures/") for name in names):
        return True
    for name in names:
        if not name.endswith(".rels"):
            continue
        try:
            root = ET.fromstring(archive.read(name))
        except (ET.ParseError, KeyError):
            continue
        for relationship in root.findall(f"{{{_RELATIONSHIPS_NS}}}Relationship"):
            if "/digital-signature/" in relationship.attrib.get("Type", "").lower():
                return True
    return False


def _save_single_frame(
    output: Path,
    watermark: WatermarkOptions,
    image: Image.Image,
    image_format: str,
) -> None:
    base = image.convert("RGBA")
    overlay = build_watermark_overlay(base.size, watermark)
    combined = Image.alpha_composite(base, overlay)
    info = dict(image.info)
    common = {
        key: value
        for key, value in {
            "icc_profile": info.get("icc_profile"),
            "dpi": info.get("dpi"),
        }.items()
        if value is not None
    }

    if image_format == "JPEG":
        jpeg_options = {
            "quality": 95,
            "optimize": True,
            "progressive": True,
            **common,
        }
        exif = info.get("exif")
        if exif:
            jpeg_options["exif"] = exif
        combined.convert("RGB").save(
            output,
            format="JPEG",
            **jpeg_options,
        )
    elif image_format == "PNG":
        combined.save(output, format="PNG", optimize=True, **common)
    elif image_format == "WEBP":
        combined.save(output, format="WEBP", quality=95, method=6, **common)
    elif image_format == "TIFF":
        combined.save(output, format="TIFF", compression="tiff_lzw", **common)
    elif image_format == "BMP":
        combined.save(output, format="BMP", **common)
    elif image_format == "GIF":
        paletted = combined.convert("RGB").quantize(colors=255)
        alpha = combined.getchannel("A")
        transparent = alpha.point(lambda value: 255 if value < 128 else 0)
        paletted.paste(255, mask=transparent)
        paletted.save(output, format="GIF", transparency=255, **common)
    else:  # pragma: no cover - guarded by _RASTER_FORMATS
        raise UnsupportedDocxImage(f"Unsupported raster format: {image_format}")


def _watermark_image_file(
    source: Path,
    output: Path,
    watermark: WatermarkOptions,
) -> dict[str, Any]:
    expected_format = _RASTER_SUFFIX_FORMATS.get(source.suffix.lower())
    if expected_format is None:
        raise UnsupportedDocxImage(
            f"Raster extension is not supported: {source.suffix or 'unknown'}"
        )
    try:
        with Image.open(source) as image:
            image_format = str(image.format or "").upper()
            if image_format not in _RASTER_FORMATS or image_format != expected_format:
                raise UnsupportedDocxImage(
                    f"Image format {image_format or 'unknown'} does not match "
                    f"the {source.suffix.lower()} media part"
                )
            frame_count = int(getattr(image, "n_frames", 1))
            if frame_count != 1:
                raise UnsupportedDocxImage(
                    f"Animated or multi-frame {image_format} is not supported"
                )
            width, height = image.size
            _save_single_frame(output, watermark, image, image_format)
    except UnsupportedDocxImage:
        raise
    except (UnidentifiedImageError, OSError, ValueError) as exc:
        raise UnsupportedDocxImage(f"Cannot decode raster image: {exc}") from exc

    try:
        with Image.open(output) as result:
            result_format = str(result.format or "").upper()
            if result_format != image_format or result.size != (width, height):
                raise UnsupportedDocxImage(
                    "Watermarked image did not preserve format and pixel dimensions"
                )
    except (UnidentifiedImageError, OSError, ValueError) as exc:
        raise UnsupportedDocxImage(f"Cannot verify watermarked image: {exc}") from exc
    return {
        "format": image_format,
        "width": width,
        "height": height,
    }


def _copy_zip_member(source: ZipFile, info, target: ZipFile) -> None:
    if info.is_dir():
        target.writestr(info, b"")
        return
    with source.open(info, "r") as reader, target.open(info, "w") as writer:
        shutil.copyfileobj(reader, writer, length=1024 * 1024)


def _members_equal(source: ZipFile, candidate: ZipFile, name: str) -> bool:
    source_info = source.getinfo(name)
    candidate_info = candidate.getinfo(name)
    if source_info.file_size != candidate_info.file_size:
        return False
    with (
        source.open(source_info, "r") as left,
        candidate.open(candidate_info, "r") as right,
    ):
        while True:
            left_chunk = left.read(1024 * 1024)
            right_chunk = right.read(1024 * 1024)
            if left_chunk != right_chunk:
                return False
            if not left_chunk:
                return True


def _validate_output(
    source: Path,
    output: Path,
    replaced_media: set[str],
) -> None:
    with ZipFile(source, "r") as original, ZipFile(output, "r") as candidate:
        if original.testzip() is not None:
            raise RuntimeError("Source Word package contains a corrupt member")
        if candidate.testzip() is not None:
            raise RuntimeError("Watermarked Word package contains a corrupt member")
        if set(original.namelist()) != set(candidate.namelist()):
            raise RuntimeError("Word package members changed during watermarking")
        for name in set(original.namelist()) - replaced_media:
            if not _members_equal(original, candidate, name):
                raise RuntimeError(f"Non-image Word part changed: {name}")


def watermark_docx_images(
    source: Path,
    output: Path,
    watermark: WatermarkOptions,
    *,
    logger: Logger = print,
) -> dict[str, Any]:
    """Watermark referenced raster images inside a DOCX without changing layout.

    Only image binaries referenced by a word/*.rels image relationship are
    replaced. Document XML, drawing extents, relationships, and every non-image
    package member remain byte-for-byte unchanged.
    """
    source = source.expanduser().resolve()
    if source.suffix.lower() != ".docx" or not source.is_file():
        raise ValueError(f"Expected an existing DOCX file: {source}")
    output = output.expanduser().resolve()
    if output.suffix.lower() != ".docx":
        raise ValueError("Watermarked Word output must use the .docx extension")
    if output == source:
        raise ValueError("Watermarked Word output must not overwrite the source file")
    if not watermark.enabled:
        raise ValueError("DOCX image watermarking requires an enabled watermark")
    if watermark.kind not in {"text", "image"}:
        raise ValueError("DOCX image watermark kind must be text or image")

    try:
        with ZipFile(source, "r") as archive:
            bad_member = archive.testzip()
            if bad_member is not None:
                raise RuntimeError(f"Corrupt Word package member: {bad_member}")
            if _is_digitally_signed(archive):
                raise RuntimeError(
                    "Digitally signed Word documents are refused because modifying "
                    "the package invalidates the signature"
                )
            references = referenced_ooxml_images(archive, "word/", "word/media/")
    except BadZipFile as exc:
        raise RuntimeError("Encrypted or invalid Word package") from exc

    if not references:
        raise RuntimeError("No referenced Word images were found")

    output.parent.mkdir(parents=True, exist_ok=True)
    temp_output = output.with_name(
        f".{output.stem}.tmp-{os.getpid()}-{int(time.time() * 1000)}.docx"
    )
    replacements: dict[str, Path] = {}
    skipped: list[dict[str, str]] = []
    details: list[dict[str, Any]] = []

    try:
        with tempfile.TemporaryDirectory(prefix="docx_image_watermark_") as temp_dir:
            work_dir = Path(temp_dir)
            with ZipFile(source, "r") as archive:
                for index, media_path in enumerate(sorted(references), start=1):
                    extracted = (
                        work_dir / f"source-{index}{posixpath.splitext(media_path)[1]}"
                    )
                    watermarked = work_dir / f"watermarked-{index}{extracted.suffix}"
                    with (
                        archive.open(media_path, "r") as reader,
                        extracted.open("wb") as writer,
                    ):
                        shutil.copyfileobj(reader, writer, length=1024 * 1024)
                    try:
                        image_details = _watermark_image_file(
                            extracted,
                            watermarked,
                            watermark,
                        )
                    except UnsupportedDocxImage as exc:
                        message = str(exc)
                        skipped.append({"media_path": media_path, "reason": message})
                        logger(f"Skipped {media_path}: {message}")
                        continue
                    replacements[media_path] = watermarked
                    details.append({"media_path": media_path, **image_details})
                    logger(f"Watermarked {media_path}")

            if not replacements:
                reasons = "; ".join(
                    f"{item['media_path']}: {item['reason']}" for item in skipped
                )
                raise RuntimeError(
                    "No referenced Word raster image could be watermarked"
                    + (f": {reasons}" if reasons else "")
                )

            with (
                ZipFile(source, "r") as archive,
                ZipFile(temp_output, "w", allowZip64=True) as target,
            ):
                for info in archive.infolist():
                    replacement = replacements.get(info.filename)
                    if replacement is None:
                        _copy_zip_member(archive, info, target)
                        continue
                    with (
                        replacement.open("rb") as reader,
                        target.open(info, "w") as writer,
                    ):
                        shutil.copyfileobj(reader, writer, length=1024 * 1024)

            _validate_output(source, temp_output, set(replacements))
            temp_output.replace(output)
    finally:
        temp_output.unlink(missing_ok=True)

    result = {
        "input": source,
        "output": output,
        "referenced_image_count": len(references),
        "watermarked_image_count": len(replacements),
        "skipped_image_count": len(skipped),
        "watermarked_images": details,
        "skipped_images": skipped,
    }
    logger(
        f"Watermarked {len(replacements)} of {len(references)} referenced Word images"
    )
    return result
