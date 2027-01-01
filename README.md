<div align="center">
  <img src="assets/app_icon_v2.png" width="88" alt="Doc Media Toolkit icon">
  <h1>Doc Media Toolkit</h1>
  <p><strong>Reduce oversized PPTX files safely and turn document videos and images into reusable, managed assets.</strong></p>

  English · [简体中文](README.zh-CN.md)

  [![Source status: Stable](https://img.shields.io/badge/source-stable-brightgreen.svg)](#project-status)
  [![Binary packages: gated](https://img.shields.io/badge/binaries-signing%20%26%20license%20gated-orange.svg)](docs/INSTALL.md)
  [![Version 0.2.5](https://img.shields.io/badge/version-0.2.5-2563eb.svg)](src/pptx_tools/__init__.py)
  [![Python 3.11–3.13](https://img.shields.io/badge/Python-3.11--3.13-3776AB.svg?logo=python&logoColor=white)](pyproject.toml)
  [![macOS | Windows](https://img.shields.io/badge/platform-macOS%20%7C%20Windows-lightgrey.svg)](#quick-start)
  [![MIT License](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)
</div>

![Doc Media Toolkit English compression workspace using anonymous synthetic test files](docs/images/doc-media-toolkit-compression-en.png)

<p align="center"><sub>Actual UI rendered from the current source tree with isolated settings and anonymous synthetic test files. No real project, path, or business content is shown.</sub></p>

## The problem it solves

Embedded video and high-resolution images can make PPTX files unnecessarily large. Manual compression makes it difficult to balance a target size, playback compatibility, and visual quality. The same media is often duplicated across documents, while the authoritative high-quality source becomes hard to track.

Doc Media Toolkit is built for that workflow:

- Compress PPTX video and images by preset or target size, using display area, reuse, and media characteristics to allocate the budget.
- Audit visual quality after compression and re-encode below-threshold assets at a higher tier instead of optimizing size blindly.
- Archive video and image assets from documents, deduplicate exact content, preserve source/version relationships, and safely restore higher-quality media.
- Optionally use a compatible AI model to organize, rename, classify, and tag video and image assets. Vision-capable models can analyze confirmed previews, while every result remains a reviewable suggestion.
- Create image-based PPTX files with text or image watermarks, watermark and reinsert embedded videos, or watermark Word images in place while preserving the DOCX layout.
- Accept DOCX, PDF, XLSX, standalone images, and standalone videos as supporting formats in the same document-media workflow.

## Key capabilities

| Capability | What it provides |
| --- | --- |
| Size-aware compression | PPTX-first target sizing, independent video/image presets, CPU/GPU strategies, SSIM quality audits, and tiered optimization |
| Video and image libraries | Document media archiving, SHA-256 deduplication, conservative version matching, source tracking, and safe media restoration |
| AI-assisted organization | Optional naming, category, tag, and merge-candidate suggestions; previews are sent only when vision is supported and explicitly enabled |
| Watermark export | Batch PDF/PPTX/DOCX/image/video output, text or image watermarks, layout-preserving Word image watermarks, image-based PPTX, and embedded-video watermark reinsertion |
| Local-first safety | Save-as by default; similarity, AI, merge, and cleanup decisions require review, with recoverable quarantine before deletion |

This is not a general-purpose video or image editor. Its media features exist to reduce document size, preserve playable delivery, and manage document assets.

**Browse media:** Images open in Grid and videos in List. Switch to Gallery for a large preview and a filmstrip. Use the arrow keys to navigate and Space to enlarge an image or play/pause a video. Each library type remembers its last view. In List, use Compact for more rows or Details to reveal extra columns.

## Scope and coverage

| Area | Status | Boundary |
| --- | --- | --- |
| PPTX media compression | Core | Target-size planning, quality protection, and CPU/GPU video paths are the primary workflow. |
| Watermark export | Core | Image-based PPTX plus document, image, and video watermark output; source files stay unchanged by default. |
| Video asset library | Core | Archive, deduplicate, track, and restore document video sources with conservative matching. |
| DOCX / PDF / XLSX media handling | Supporting | Uses format-specific backends and external office/PDF runtimes where required; layout and text are preserved, but this is not full document reflow. |
| Image asset library | Ancillary | Available for common image workflows, with a smaller validated surface than PPTX/video paths. |
| AI organization | Optional | Generates reviewable names, tags, and grouping suggestions only; it does not silently rename, merge, or delete assets. |
| General editing, cloud sync, and OCR | Out of scope | Use a dedicated editor, storage service, or OCR tool for these jobs. |

## Interface preview

### Watermark export

Automatic filenames gain a numeric suffix if already taken. An explicit CLI
output can replace a previous result only after rendering succeeds. A failed PDF
conversion is reported for that file, never replaced by an editable slide deck.
Standalone image watermarking supports single frames only. Animated images
and multi-page TIFFs are rejected rather than reduced to their first frame.

![English watermark export workspace](docs/images/doc-media-toolkit-watermark-en.png)

### AI and library settings

![English AI and library settings using an invalid example endpoint with no API key or local path](docs/images/doc-media-toolkit-settings-en.png)

Every image above is captured from the current source using anonymous synthetic files and invalid example configuration. No real project, API key, local path, or business content is shown.

## Quick start

> [!IMPORTANT]
> The source release is available. Prebuilt macOS and Windows packages are currently
> withheld as release candidates until signing and artifact-level license gates pass.

Python 3.12 and [uv](https://docs.astral.sh/uv/getting-started/installation/) are
required for the locked source setup. FFmpeg, Poppler, and office runtimes depend
on the selected workflow and platform. See the [installation and platform
guide](docs/INSTALL.md) for the tested matrix, external runtimes, safe upgrade
steps, and package trust status.

macOS / Linux:

```bash
git clone https://github.com/roanpy/doc-media-toolkit.git
cd doc-media-toolkit
uv sync --locked --all-extras
.venv/bin/pptx-tools-gui
```

Windows PowerShell:

```powershell
git clone https://github.com/roanpy/doc-media-toolkit.git
cd doc-media-toolkit
uv sync --locked --all-extras --python 3.12
.venv\Scripts\Activate.ps1
pptx-tools-gui
```

The compatibility CLI name remains `pptx-tools`:

```bash
pptx-tools --help
pptx-tools compact --help
pptx-tools watermark --help
pptx-tools videos --help
pptx-tools images --help
```

## Safety and privacy

- Normal processing writes a new file instead of overwriting the source.
- Library removal, merging, and cleanup move managed copies to recoverable quarantine first.
- Filename, folder, duration, or resolution alone never proves that two media files are identical.
- AI organization suggestions are optional. API keys stay in process memory; complete documents, complete videos, and local paths are not sent by default.
- Image and video imports share portable category validation and conservative name cleanup. Exact hashes, image pixels, and video fingerprints remain the identity evidence; AI only reviews code-selected candidates and proposes names, categories, tags, or merges for confirmation.
- Duplicate image imports verify the stored file before reuse. Closing AI review stops the flow; merge suggestions require explicit review and confirmation.
- A public DMG/EXE is not an “MIT-only” artifact. Qt, FFmpeg, PDFium, Python, and platform-native libraries still require artifact-level license review and signing.

See the [dependency rationale](docs/DEPENDENCIES.md), [licensing guide](docs/LICENSING.md), and [security policy](SECURITY.md).

## Project status

The current source version is **0.2.5**. See the [changelog](CHANGELOG.md). PPTX compression, watermarking, the video asset library, and the primary document-compatibility paths have been confirmed. Image asset management is an ancillary capability and has not yet received the same depth of validation as the core workflows. The application shell, all four workspaces, settings, dialogs, and help center support Simplified Chinese and English and follow the system UI language on first launch; set `PPTX_TOOLS_LANG=zh` or `PPTX_TOOLS_LANG=en` before launch to override it.

The public repository and Python distribution are `doc-media-toolkit`; the import package remains `pptx_tools`, and the CLI commands remain `pptx-tools` / `pptx-tools-gui` for compatibility. The distribution rename avoids collision with an unrelated project already published under `pptx-tools`. The 0.2.0 DMG/EXE candidates were withdrawn after artifact review and must never be republished. Any replacement binary release uses 0.2.2 or later and remains blocked by Developer ID/notarization or Authenticode signing, target-host malware-scan evidence, artifact-level SBOM/native inventory, and the Windows Qt redistribution path. The repository includes fail-closed evidence tools and a pinned FFmpeg corresponding-source archive; those tools do not turn an unscanned local candidate into a public package. See the [candidate audit](docs/releases/v0.2.0-candidate-audit.md).

Replacement candidates no longer reuse Homebrew/Gyan FFmpeg binaries: the release build pins FFmpeg 8.1.2, x264, and zlib 1.3.2 source by SHA-256, preserves libx264 plus macOS VideoToolbox/Windows Media Foundation encoding, and emits the matching corresponding-source archive with each platform package.

## Roadmap and participation

Near-term priorities are to maintain bilingual regression coverage; close the remaining owner-certificate and artifact-evidence gates for macOS and Windows packages; continue calibrating target-size and quality protection with anonymous fixtures; and stabilize DOCX/PDF/XLSX support without changing document layout or formatting.

Reproducible [bug reports](https://github.com/roanpy/doc-media-toolkit/issues/new?template=bug_report.yml) and focused [feature requests](https://github.com/roanpy/doc-media-toolkit/issues/new?template=feature_request.yml) are welcome. Remove confidential content, personal information, and local paths from documents, screenshots, and logs. Report security issues privately under the [security policy](SECURITY.md).

## Documentation

- [Installation, platform support, and upgrade safety](docs/INSTALL.md)
- [Complete Chinese user guide](docs/USER_GUIDE.zh-CN.md)
- [Architecture and module boundaries](docs/ARCHITECTURE.md)
- [Smart target-size compression specification](docs/SMART_TARGET_COMPRESSION.md)
- [Quality and release gates](docs/QUALITY_GATES.md)
- [Release and packaging guide](docs/RELEASE.md)
- [0.2.4 release notes](docs/releases/v0.2.4.md) · [0.2.3 release notes](docs/releases/v0.2.3.md) · [withdrawn 0.2.0 candidate audit](docs/releases/v0.2.0-candidate-audit.md)
- [Contributing](CONTRIBUTING.md) · [Code of Conduct](CODE_OF_CONDUCT.md) · [Third-party notices](THIRD_PARTY_NOTICES.md)

## Development and validation

```bash
QT_QPA_PLATFORM=offscreen PYTHONPATH=src:tests .venv/bin/python scripts/run_tests_isolated.py
.venv/bin/ruff check src tests scripts
.venv/bin/python scripts/check_public_safety.py
```

GitHub workflows are manual-only. Local verification is the default quality gate.
For project-specific confidential names, add one literal phrase per line to the
Git-ignored `.public-safety-denylist.local`; matches are reported without echoing
the private text.

## AI-assisted development disclosure

The project is owner-led and developed primarily with assistance from **OpenAI Codex** for design, implementation, testing, review, and documentation. **Google Gemini** and **Anthropic Claude Code** provide additional generation and cross-checking. The project owner reviews and tests all AI-assisted output and remains responsible for maintenance; AI tools are not copyright holders or licensing entities.

## License

The project's own source is released under the [MIT License](LICENSE). Third-party libraries, fonts, icons, and bundled runtimes retain their respective licenses; see [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
