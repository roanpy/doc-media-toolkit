from __future__ import annotations

import json
import shutil
import tempfile
from defusedxml import ElementTree as ET
from pathlib import Path
from typing import Any, Callable
from zipfile import BadZipFile, ZipFile

import pypdfium2 as pdfium
from PIL import Image, UnidentifiedImageError
from pypdf import PdfReader

from pptx_output_watermark.presentation_rendering import convert_document_to_pdf
from pptx_output_watermark.pdf_rendering import _bounded_render_scale
from pptx_video_compactor import (
    CancelCallback,
    ImageAsset,
    allocate_media_budgets,
    assign_image_plan,
    check_cancelled,
    classify_image_content,
    compression_report_path,
    dynamic_package_reserve_bytes,
    encode_document_images,
    experimental_output_stem,
    file_sha256,
    image_detail_metrics,
    image_report_entry,
    mb_to_bytes,
    media_plan_signature,
    measure_media_ssim,
    next_target_media_budget,
    patch_output_pptx,
    record_compression,
    referenced_ooxml_images,
    resolve_zip_target,
    source_path_from_rels_path,
    unique_tagged_media_path,
    target_report_fields,
    write_markdown_report,
    write_target_skip_report,
    zip_member_size,
)

Logger = Callable[[str], None]
SUPPORTED_SUFFIXES = {".docx", ".docm"}


def _render_pdf_pages(pdf_path: Path, output_dir: Path) -> list[Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    document = pdfium.PdfDocument(str(pdf_path))
    paths: list[Path] = []
    try:
        for index in range(len(document)):
            path = output_dir / f"page-{index + 1}.png"
            page = document[index]
            width, height = page.get_size()
            scale = _bounded_render_scale(
                width,
                height,
                requested_scale=1.5,
                max_edge=4096,
                max_pixels=12_000_000,
            )
            page.render(scale=scale).to_pil().save(path, format="PNG")
            paths.append(path)
    finally:
        document.close()
    return paths


def validate_render_layout(
    source: Path,
    output: Path,
    *,
    logger: Logger = print,
    page_ssim_threshold: float = 0.985,
    cancel_callback: CancelCallback | None = None,
) -> dict[str, Any]:
    source = source.expanduser().resolve()
    output = output.expanduser().resolve()
    rendered: list[Path] = []
    try:
        for path in (source, output):
            check_cancelled(cancel_callback)
            rendered.append(convert_document_to_pdf(path, logger=logger))
        readers = [PdfReader(path) for path in rendered]
        geometries = [
            [
                (
                    round(float(page.mediabox.width), 3),
                    round(float(page.mediabox.height), 3),
                    int(page.rotation or 0) % 360,
                )
                for page in reader.pages
            ]
            for reader in readers
        ]
        texts = [
            [page.extract_text() or "" for page in reader.pages] for reader in readers
        ]
        if not geometries[0] or geometries[0] != geometries[1] or texts[0] != texts[1]:
            raise RuntimeError("Rendered DOCX page geometry or text changed")
        with tempfile.TemporaryDirectory(prefix="docx_render_validation_") as temp_dir:
            root = Path(temp_dir)
            pages = [
                _render_pdf_pages(path, root / str(index))
                for index, path in enumerate(rendered)
            ]
            if len(pages[0]) != len(pages[1]):
                raise RuntimeError("Rendered DOCX page count changed")
            scores: list[float] = []
            for original, candidate in zip(pages[0], pages[1], strict=True):
                check_cancelled(cancel_callback)
                with Image.open(original) as first, Image.open(candidate) as second:
                    if first.size != second.size:
                        raise RuntimeError("Rendered DOCX page dimensions changed")
                    width, height = first.size
                score = measure_media_ssim(
                    original,
                    candidate,
                    is_video=False,
                    width=width,
                    height=height,
                )
                edge_score, _ = image_detail_metrics(original, candidate)
                if score < page_ssim_threshold or edge_score < 0.98:
                    raise RuntimeError(
                        f"Rendered DOCX quality changed: SSIM={score:.4f}, "
                        f"edge={edge_score:.4f}"
                    )
                scores.append(score)
        return {
            "status": "passed",
            "page_count": len(geometries[0]),
            "minimum_page_ssim": round(min(scores), 6),
        }
    finally:
        for pdf in rendered:
            if pdf.parent.name.startswith("pptx_output_watermark_pdf_"):
                shutil.rmtree(pdf.parent, ignore_errors=True)


def _is_signed(archive: ZipFile) -> bool:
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
        if any(
            "/digital-signature/" in relationship.attrib.get("Type", "").lower()
            for relationship in root
        ):
            return True
    return False


def _default_output_path(source: Path, target_size_mb: float, forced: bool) -> Path:
    label = f"{target_size_mb:.6f}".rstrip("0").rstrip(".").replace(".", "_")
    stem = f"{source.stem}_compressed_{label}MB"
    if forced:
        stem += "_forced"
    return source.with_name(f"{experimental_output_stem(stem)}{source.suffix.lower()}")


def default_output_path(
    source: Path, target_size_mb: float, *, forced: bool = False
) -> Path:
    """Public naming helper so the dispatcher can derive safe/forced outputs."""
    return _default_output_path(source, target_size_mb, forced)


def _relationship_fingerprint(
    archive: ZipFile,
    path: str,
    renamed_media: dict[str, str] | None = None,
) -> tuple[str, list[tuple[str, tuple[tuple[str, str], ...], str]]]:
    reverse = {new: old for old, new in (renamed_media or {}).items()}
    root = ET.fromstring(archive.read(path))
    source_xml = source_path_from_rels_path(path)
    result = []
    for relationship in root:
        attributes = dict(relationship.attrib)
        target = attributes.pop("Target", "")
        if attributes.get("TargetMode") == "External" or source_xml is None:
            resolved = target
        else:
            resolved = resolve_zip_target(source_xml, target)
            resolved = reverse.get(resolved, resolved)
        result.append((relationship.tag, tuple(sorted(attributes.items())), resolved))
    return root.tag, sorted(result)


def _validate_structure(
    source: Path,
    output: Path,
    replaced_media: set[str],
    renamed_media: dict[str, str] | None = None,
) -> None:
    renamed_media = renamed_media or {}
    with ZipFile(source) as original, ZipFile(output) as candidate:
        original_names = set(original.namelist())
        candidate_names = set(candidate.namelist())
        expected_names = {renamed_media.get(name, name) for name in original_names}
        if expected_names != candidate_names:
            raise RuntimeError("DOCX package members changed")
        for name in original_names - replaced_media - set(renamed_media):
            candidate_name = renamed_media.get(name, name)
            if name.endswith(".rels"):
                if _relationship_fingerprint(
                    original, name
                ) != _relationship_fingerprint(
                    candidate, candidate_name, renamed_media
                ):
                    raise RuntimeError(
                        f"DOCX relationships changed unexpectedly: {name}"
                    )
                continue
            if original.read(name) != candidate.read(candidate_name):
                raise RuntimeError(f"DOCX non-media part changed: {name}")
        for macro_path in ("word/vbaProject.bin", "word/vbaData.xml"):
            if macro_path in original_names and original.read(
                macro_path
            ) != candidate.read(macro_path):
                raise RuntimeError(f"DOCM macro part changed: {macro_path}")


def _load_assets(
    source: Path, work_dir: Path, cancel_callback: CancelCallback | None = None
) -> tuple[dict[str, ImageAsset], int]:
    assets: dict[str, ImageAsset] = {}
    with ZipFile(source) as archive:
        names = set(archive.namelist())
        if _is_signed(archive):
            raise RuntimeError(
                "Digitally signed Word documents are refused in safe compression"
            )
        referenced = {
            name
            for name in referenced_ooxml_images(archive, "word/", "word/media/")
            if name.startswith("word/media/") and name in names
        }
        media_bytes = 0
        originals = work_dir / "original_images"
        originals.mkdir(parents=True, exist_ok=True)
        for name in sorted(referenced):
            check_cancelled(cancel_callback)
            info = archive.getinfo(name)
            media_bytes += zip_member_size(info)
            extracted = originals / name
            extracted.parent.mkdir(parents=True, exist_ok=True)
            with archive.open(name) as reader, extracted.open("wb") as writer:
                shutil.copyfileobj(reader, writer, length=1024 * 1024)
            asset = ImageAsset(
                media_path=name,
                zip_size=zip_member_size(info),
                extracted_path=str(extracted),
                output_media_path=name,
                max_area_ratio=1.0,
                max_width_ratio=1.0,
                max_height_ratio=1.0,
            )
            try:
                with Image.open(extracted) as image:
                    asset.width = image.width
                    asset.height = image.height
                    asset.display_width_px = image.width
                    asset.display_height_px = image.height
                    asset.image_format = str(image.format or "").upper()
                    asset.mode = image.mode
                    asset.content_type = classify_image_content(image)
            except (UnidentifiedImageError, OSError) as exc:
                asset.status = "unsupported"
                asset.reason = f"Cannot read image: {exc}"
            assets[name] = asset
    return assets, media_bytes


def compact_docx(
    source: Path,
    target_size_mb: float,
    *,
    output: Path | None = None,
    image_profile: str = "high",
    image_ssim_threshold: float = 0.99,
    forced: bool = False,
    safe_output: Path | None = None,
    confirm_forced: bool = False,
    validate_render: bool = True,
    library_root: Path | None = None,
    skip_compressed: bool = True,
    report_dir: Path | None = None,
    cancel_callback: CancelCallback | None = None,
    logger: Logger = print,
) -> dict[str, Any]:
    source = source.expanduser().resolve()
    if source.suffix.lower() not in SUPPORTED_SUFFIXES or not source.is_file():
        raise ValueError(f"Expected an existing DOCX/DOCM file: {source}")
    try:
        with ZipFile(source) as archive:
            bad_member = archive.testzip()
            if bad_member is not None:
                raise RuntimeError(f"Corrupt Word package member: {bad_member}")
    except BadZipFile as exc:
        raise RuntimeError(
            "Encrypted or invalid Word packages are not processed without a safe re-encryption runtime"
        ) from exc

    check_cancelled(cancel_callback)
    target_bytes = mb_to_bytes(target_size_mb)
    if target_bytes >= source.stat().st_size:
        report_path = write_target_skip_report(
            source,
            target_size_mb,
            "Source Word document already meets the target",
            report_dir=report_dir,
        )
        return {
            "input": source,
            "output": source,
            "report_path": report_path,
            "skipped": True,
        }
    output = (
        output.expanduser().resolve()
        if output is not None
        else _default_output_path(source, target_size_mb, forced)
    )
    if output.suffix.lower() != source.suffix.lower():
        raise ValueError("Word output must preserve the source extension")
    if output == source:
        raise ValueError("Word output must not overwrite the source file")
    if output.exists():
        raise FileExistsError(f"Word output already exists: {output}")
    report_path = compression_report_path(output, report_dir)
    report_json_existed = report_path.exists()
    report_markdown_existed = report_path.with_suffix(".md").exists()
    if forced:
        if not confirm_forced or safe_output is None:
            raise ValueError(
                "Forced Word compression requires an explicit confirmation and safe output"
            )
        safe_output = safe_output.expanduser().resolve()
        if not safe_output.is_file() or safe_output.stat().st_size <= target_bytes:
            raise ValueError(
                "Forced Word compression requires a safe output above target"
            )

    work_dir = Path(tempfile.mkdtemp(prefix="docx_compact_experimental_"))
    completed = False
    try:
        assets, media_bytes = _load_assets(source, work_dir, cancel_callback)
        if not assets:
            raise RuntimeError("No safely referenced Word images were found")
        non_media_bytes = source.stat().st_size - media_bytes
        media_budget = (
            target_bytes
            - non_media_bytes
            - dynamic_package_reserve_bytes(target_bytes, non_media_bytes)
        )
        if media_budget <= 0:
            raise RuntimeError("Word non-media content already exceeds the target")

        encoded_dir = work_dir / "encoded_images"
        encoded_dir.mkdir()

        def encode_and_package(budget: int) -> None:
            _, image_budget = allocate_media_budgets(
                0, media_bytes, budget, "none", image_profile
            )
            assign_image_plan(
                assets,
                image_profile,
                max(1, image_budget),
                preserve_quality_fallbacks=True,
                library_root=library_root,
                skip_compressed=skip_compressed,
            )
            encode_document_images(
                assets,
                encoded_dir,
                cancel_callback=cancel_callback,
                image_threshold=image_ssim_threshold,
                forced=forced,
                logger=logger,
            )
            relationship_map: dict[str, str] = {}
            remove_paths: set[str] = set()
            replacements: dict[str, Path] = {}
            with ZipFile(source) as archive:
                reserved_paths = set(archive.namelist())
            for name, asset in assets.items():
                if asset.quality_status == "below_threshold" and asset.extracted_path:
                    asset.output_path = asset.extracted_path
                    asset.output_media_path = asset.media_path
                    asset.target_bytes = asset.zip_size
                    asset.status = "copied"
                out_name = unique_tagged_media_path(
                    asset, reserved_paths | set(replacements)
                )
                asset.output_media_path = out_name
                replacements[out_name] = Path(asset.output_path)
                if out_name != name:
                    relationship_map[name] = out_name
                    remove_paths.add(name)
            patch_output_pptx(
                source,
                output,
                replacements,
                relationship_path_map=relationship_map,
                remove_paths=remove_paths,
            )
            _validate_structure(
                source,
                output,
                set(assets),
                renamed_media={
                    name: asset.output_media_path
                    for name, asset in assets.items()
                    if asset.output_media_path != name
                },
            )

        encode_and_package(media_budget)
        attempts = [
            {
                "kind": "initial",
                "media_budget_bytes": media_budget,
                "actual_bytes": output.stat().st_size,
            }
        ]
        correction_rounds = 0
        giveback_used = False
        while True:
            check_cancelled(cancel_callback)
            next_attempt = next_target_media_budget(
                actual_bytes=output.stat().st_size,
                target_bytes=target_bytes,
                current_media_budget=media_budget,
                maximum_media_budget=media_bytes,
                correction_rounds=correction_rounds,
                giveback_used=giveback_used,
            )
            if next_attempt is None:
                break
            media_budget, kind = next_attempt
            correction_rounds += kind == "correction"
            giveback_used |= kind == "quality_giveback"
            previous_plan = media_plan_signature({}, assets)
            _, image_budget = allocate_media_budgets(
                0, media_bytes, media_budget, "none", image_profile
            )
            assign_image_plan(
                assets,
                image_profile,
                max(1, image_budget),
                preserve_quality_fallbacks=True,
                library_root=library_root,
                skip_compressed=skip_compressed,
            )
            if media_plan_signature({}, assets) == previous_plan:
                logger("Target capacity retry skipped: media plan is unchanged")
                break
            encode_and_package(media_budget)
            attempts.append(
                {
                    "kind": kind,
                    "media_budget_bytes": media_budget,
                    "actual_bytes": output.stat().st_size,
                }
            )

        render_validation = (
            validate_render_layout(
                source, output, logger=logger, cancel_callback=cancel_callback
            )
            if validate_render
            else {"status": "not_requested"}
        )
        check_cancelled(cancel_callback)
        report = {
            "input_kind": "docm" if source.suffix.lower() == ".docm" else "docx",
            "input_pptx": str(source),
            "output_pptx": str(output),
            "target_size_mb": target_size_mb,
            "target": target_report_fields(target_size_mb, output),
            "presentation": {
                "quality_mode": "forced" if forced else "safe",
                "target_capacity_attempts": attempts,
                "non_media_parts_preserved": True,
                "macro_parts_preserved": source.suffix.lower() == ".docm",
                "render_validation": render_validation,
            },
            "videos": [],
            "images": [image_report_entry(asset) for asset in assets.values()],
        }
        report_path.write_text(
            json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        write_markdown_report(report_path, report)
        if library_root is not None:
            for asset in assets.values():
                output_path = Path(asset.output_path)
                if (
                    asset.quality_status == "passed"
                    and asset.status in {"encoded", "reused"}
                    and output_path.is_file()
                ):
                    if not asset.source_sha256:
                        asset.source_sha256 = file_sha256(Path(asset.extracted_path))
                    record_compression(
                        library_root,
                        asset.source_sha256,
                        image_profile,
                        asset.quality,
                        asset.scale,
                        asset.source_ssim,
                        asset.zip_size,
                        output_path.stat().st_size,
                        source_deck=source.name,
                        compressed_path=output_path,
                    )
        completed = True
        return {
            "input": source,
            "output": output,
            "report_path": report_path,
            "skipped": False,
        }
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)
        if not completed:
            output.unlink(missing_ok=True)
            if not report_json_existed:
                report_path.unlink(missing_ok=True)
            if not report_markdown_existed:
                report_path.with_suffix(".md").unlink(missing_ok=True)
