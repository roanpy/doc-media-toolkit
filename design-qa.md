# Desktop UI Design QA

## Desktop design contract

Applies to all four workspaces, dialogs and future tools. This is the design
source of truth; the dated checks below describe past runs, not a blanket pass.

1. **Orient** — keep one shared header and a stable tool order. Orange marks
   the active workspace and the principal task action. Use blue for opening,
   adding and selection; use a tinted surface for filters. Show status in
   words as well as color. Keep keyboard focus visible.
2. **Work** — put the file or asset name first, metadata second. Prefer
   moving secondary actions or wrapping a toolbar to shrinking all text.
   Keep the 16/12/11 px title, control and metadata hierarchy. Preserve file
   extensions where possible and expose complete names on hover.
3. **Recover** — distinguish no library, empty library, no matches, loading
   and failure. Offer a direct way back from no matches. Explain required
   inputs before submission and keep valid values on retry. Switching tabs,
   resizing or changing theme must not start a job or overwrite a queue.
   Closing a confirmation or pressing Escape cancels. Default Enter must
   never overwrite a file. Keep button order and accent independent of consent.
4. **Verify** — use isolated settings and synthetic data. Check both palettes
   and languages at compact and normal widths, including long names, mixed
   file types, zero results, keyboard focus, disabled actions and recovery.
   Use 4.5:1 for ordinary text and 3:1 for focus indicators as design targets.
   Verify actual renders, not just widget bounds. Record platform gaps.

**Do not** parse state from rendered labels or choose field widths by language.
Measure the controls and leave the list scrollable while details are open.
Do not introduce page-specific palettes, decorative gradients, emoji
controls, nested dashboard cards, or extra button variants to solve spacing.
Never recolor document pixels, change export settings for visual consistency,
or expose private paths in public examples. Do not add a new UI framework
or duplicate a widget shared by two workspaces. Extend `appearance.py`,
`ui_theme.py`, `ui_widgets.py` and `media_manager_ui.py` in `src/pptx_tools/`.

**Rollout order:** resolve misleading controls and clipped content first,
then align repeated interactions across tools. Defer larger layout changes
until a reproducible workflow or timing measurement justifies them.

## Media browser verification

Use the same filtered rows in Grid, List and Gallery. The drawer and filmstrip
must refer to the same selection. Keep technical columns optional, fit rather
than crop previews, and do not start playback on selection.

Checked on macOS with isolated Qt offscreen windows and synthetic images
and video: 960×620 in both languages, 1280×720 in Chinese and 1440×900
in English, across light and dark palettes. Checked keyboard selection,
zero-result recovery, long video names, playback, pause, resume and switching
away from a playing clip. This does not cover Windows rendering, screen readers
or performance on cloud-backed libraries.

## Historical baseline (2026-12-29, before the split video detail view)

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
