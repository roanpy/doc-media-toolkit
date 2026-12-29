#!/usr/bin/env python3
"""One-shot calibration: sweep JPEG quality levels on real PPTX images and
record SSIM curves, so the hard-coded quality floors can be checked against
real data instead of guesswork.

Read-only on inputs. Writes a markdown table.
"""

from __future__ import annotations

import json
import sys
import tempfile
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from pptx_tools.runtime_paths import checked_local_path  # noqa: E402
from pptx_video_compactor import (  # noqa: E402
    classify_image_content,
    measure_media_ssim,
)
from PIL import Image  # noqa: E402

QUALITIES = (85, 75, 60, 45)
MIN_SIDE = 100  # skip tiny thumbnails, SSIM is meaningless there


def sweep(image_path: Path, work: Path) -> list[dict]:
    rows = []
    with Image.open(image_path) as im:
        width, height = im.size
        if min(width, height) < MIN_SIDE:
            return rows
        content = classify_image_content(im)
        rgb = im.convert("RGB")
        src_bytes = image_path.stat().st_size
        for q in QUALITIES:
            out = work / f"q{q}.jpg"
            rgb.save(out, "JPEG", quality=q, optimize=True)
            ssim = measure_media_ssim(
                image_path, out, is_video=False, width=width, height=height
            )
            rows.append(
                {
                    "quality": q,
                    "ssim": round(ssim, 4),
                    "bytes": out.stat().st_size,
                    "ratio": round(out.stat().st_size / src_bytes, 3)
                    if src_bytes
                    else None,
                }
            )
    return [{"content": content, "w": width, "h": height, "sweeps": rows}]


def main() -> None:
    if len(sys.argv) < 3:
        raise SystemExit(
            "Usage: calibrate_image_quality.py NEW_REPORT.md INPUT.pptx ..."
        )
    try:
        out_md = checked_local_path(Path(sys.argv[1]).absolute())
    except ValueError as exc:
        raise SystemExit("Use a local report path without '..'") from exc
    if out_md.suffix.lower() != ".md":
        raise SystemExit("Choose a new Markdown (.md) report")
    pptx_paths = [Path(p) for p in sys.argv[2:]]
    all_rows: list[dict] = []
    for pptx in pptx_paths:
        with zipfile.ZipFile(pptx) as zf, tempfile.TemporaryDirectory() as td:
            work = Path(td)
            names = [
                n
                for n in zf.namelist()
                if n.startswith("ppt/media/") and n.lower().endswith((".jpg", ".jpeg"))
            ]
            for name in names[:12]:  # cap per deck to keep runtime sane
                # Never use archive member names as local paths or sweep outputs.
                extracted = work / "source.jpg"
                extracted.write_bytes(zf.read(name))
                for item in sweep(extracted, work):
                    item["deck"] = pptx.stem
                    item["image"] = Path(name).name
                    all_rows.append(item)

    lines = [
        "# JPEG quality calibration sweep",
        "",
        "| deck | image | content | px | q | SSIM | size ratio |",
        "|---|---|---|---|---|---|---|",
    ]
    for row in all_rows:
        for s in row["sweeps"]:
            lines.append(
                f"| {row['deck']} | {row['image']} | {row['content']} "
                f"| {row['w']}x{row['h']} | {s['quality']} | {s['ssim']} "
                f"| {s['ratio']} |"
            )
    try:
        with out_md.open("x", encoding="utf-8") as report:
            report.write("\n".join(lines) + "\n")
    except FileExistsError as exc:
        raise SystemExit("Report already exists; choose a new filename") from exc
    print(json.dumps({"images": len(all_rows), "rows": len(all_rows) * len(QUALITIES)}))


if __name__ == "__main__":
    main()
