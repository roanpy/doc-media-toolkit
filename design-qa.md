# Desktop UI Design QA

final result: passed

## Current revalidation (2026-12-29)

- Semantic theme refactor (`pptx_tools.appearance.SEMANTIC_PALETTE`) verified in
  both dark (graphite-blue) and light (layered slate-gray) modes across Chinese
  and English UIs at `960x620`, `1024x680`, `1280x720`, `1440x900`, and
  `1920x1080`.
- All canonical foreground/background pairs pass WCAG >= 4.5:1 contrast and
  satisfy `canvas < sidebar < surface` luminance layering.
- Watermark, compression, video library, and image library share the unified
  shell header (`@navigation`), 8 px control radius, 10 px panel/dialog radius,
  `CleanComboBox` chevrons, shared queue/label/spinbox widgets
  (`pptx_tools.ui_widgets`), semantic status delegates, and compact bottom
  status/log shelf.
- Watermark shows two complete 16:9 pages without stretching or cropping and
  keeps the horizontal thumbnail strip below the preview. Theme switching never
  alters rendered preview pixels or explicit preview backgrounds.
- Compression keeps right-aligned numeric columns (original, output, signed change),
  semantic status coloring, opt-in video-library archive flow, quality controls,
  audit actions, and the measured assessment-row layout without overlap.
- Video library distinguishes parent family rows (`@tableGroup`, top divider,
  left accent bar) from indented child version rows (hierarchy guide lines),
  right-aligns numeric columns, remembers column widths, restores
  selection/collapsed state/scroll position on refresh, skips redundant reload
  when the manifest signature is unchanged, wraps English toolbar actions
  cleanly to a second row when measured width exceeds the container, and closes
  the overlay detail drawer via `Esc` or the close button.
- Image library reuses indexed `health_snapshot()` results across search and
  health filtering, caches bounded previews (32 entries, 64 MiB pixel budget), right-aligns
  numeric columns, and supports click-to-zoom aspect-ratio-preserving preview
  (fit / 100%).
- Settings dialog includes a dedicated Appearance & Language section with live
  theme switching and persisted `ui/language` preference (environment override
  still takes precedence). Help dialog updates HTML body styling automatically
  when switching themes.
- File sizes use the shared KB/MB/GB formatter; raw byte counts are not shown
  in the GUI or CLI.

## Verification

- Viewports: `960x620`, `1024x680`, `1280x720`, `1440x900`, `1920x1080`.
- Run the desktop regression module with isolated INI settings. Check compact
  previews against metadata bounds and exercise window shutdown during queued opens.
- Run the DOCX and XLSX rendering checks in a separate temporary directory
  when a previous conversion failure has tripped the local circuit breaker.
- Ruff lint, Ruff format check, `scripts/check_public_safety.py`, and
  `git diff --check` passed.
- Local automated regression captures executed in offscreen Qt on macOS with
  isolated synthetic data and INI settings; Windows physical hardware was not
  tested in this pass.
- Public QA documentation contains no local paths, user libraries, tokens, or
  package fingerprints.
