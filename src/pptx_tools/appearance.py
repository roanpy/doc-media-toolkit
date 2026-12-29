"""Two desktop palettes with semantic roles.

Never recolor document previews, media pixels, watermark swatches, or exported files.
"""

from __future__ import annotations

import re
from collections.abc import Callable

from PySide6.QtGui import QColor, QIcon, QPainter, QPalette
from PySide6.QtWidgets import QApplication, QWidget

from pptx_output_watermark.font_assets import resource_root

# Canonical semantic roles for both desktop modes. Every foreground/background
# pair in regular UI copy targets >= 4.5:1 WCAG contrast, and surface layers
# strictly satisfy lum(canvas) < lum(sidebar) < lum(surface).
SEMANTIC_PALETTE: dict[str, dict[str, str]] = {
    "light": {
        "window": "#dfe6ef",
        "navigation": "#d3dde9",
        "sidebar": "#e6edf5",
        "canvas": "#ccd7e4",
        "surface": "#f7f9fc",
        "surfaceRaised": "#ffffff",
        "surfaceInset": "#edf2f8",
        "surfaceHover": "#dce6f2",
        "tableHeader": "#d5dfec",
        "tableGroup": "#e7eef7",
        "tableRow": "#fafbfd",
        "tableRowAlternate": "#f1f5fa",
        "border": "#b8c6d6",
        "borderStrong": "#8fa3ba",
        "divider": "#cbd6e4",
        "textPrimary": "#172230",
        "textSecondary": "#334457",
        "textMuted": "#4a5d73",
        "accent": "#c0490b",
        "accentHover": "#a53c07",
        "accentPressed": "#8a3105",
        "accentText": "#9a3808",
        "accentTint": "#ffeadb",
        "accentBorder": "#d9824c",
        "selection": "#1e5a8a",
        "selectionHover": "#266ba3",
        "focus": "#2563eb",
        "success": "#126b3f",
        "successBorder": "#2c8c5b",
        "warning": "#874e05",
        "warningBorder": "#c9841c",
        "danger": "#b42333",
        "dangerBg": "#b42333",
        "dangerHover": "#941b28",
        "dangerBorder": "#d44957",
        "disabledBg": "#e3e9f1",
        "disabledText": "#56677a",
    },
    "dark": {
        "window": "#09131e",
        "navigation": "#0e1c2b",
        "sidebar": "#122335",
        "canvas": "#060e17",
        "surface": "#132334",
        "surfaceRaised": "#192d42",
        "surfaceInset": "#0e1b29",
        "surfaceHover": "#213952",
        "tableHeader": "#1d3349",
        "tableGroup": "#192e44",
        "tableRow": "#101f2f",
        "tableRowAlternate": "#142638",
        "border": "#2c445c",
        "borderStrong": "#3f5d7a",
        "divider": "#23384d",
        "textPrimary": "#edf3f9",
        "textSecondary": "#c9d7e5",
        "textMuted": "#9bb2c9",
        "accent": "#c24908",
        "accentHover": "#a83e06",
        "accentPressed": "#8f3305",
        "accentText": "#ffad75",
        "accentTint": "#3b271e",
        "accentBorder": "#8a5538",
        "selection": "#1d5f8d",
        "selectionHover": "#2472a8",
        "focus": "#7db8f0",
        "success": "#6ed89e",
        "successBorder": "#2e8b5c",
        "warning": "#f0c164",
        "warningBorder": "#b5852a",
        "danger": "#ff8d8a",
        "dangerBg": "#8f222c",
        "dangerHover": "#a82430",
        "dangerBorder": "#d94c57",
        "disabledBg": "#152434",
        "disabledText": "#7f95ab",
    },
}

# Compatibility mapping for legacy literal hex tokens in Qt stylesheets.
# Always resolve from the original source stylesheet, never from a previously
# themed output.
_TONES = (
    # Day, night, original tokens. Keep the same hierarchy in both modes.
    ("#e6edf5", "#122335", "sidebar"),
    ("#ccd7e4", "#060e17", "canvas"),
    ("#dfe6ef", "#09131e", "07101a 0b1017 090f16 0b111a 06090e 0e1622 070b12"),
    (
        "#f7f9fc",
        "#132334",
        "0f1720 0d1926 111827 121a24 0b1723 09131f 0d1620 0d1520",
    ),
    ("#edf2f8", "#0e1b29", "091522 111b28 18212d 17202c 131f2d 111a24 151c27"),
    ("#d5dfec", "#1d3349", "152536 152235 1e293b 1d2939 1d3043 16283a 0f2a44 20364b"),
    ("#dce6f2", "#213952", "122235 202b39 243244 162536 233446 14273a 233c50"),
    ("#b8c6d6", "#2c445c", "273244 294057 27364a 26394d 32475f 425a71"),
    ("#8fa3ba", "#3f5d7a", "334155 35506a 36516a 3b4a5f 30455e"),
    ("#56677a", "#7f95ab", "475569 55718c 3d566e 537795 5b728b 667788"),
    ("#172230", "#edf3f9", "f8fafc f1f5f9 edf6ff"),
    (
        "#334457",
        "#c9d7e5",
        "cbd5e1 dce7f3 dbe4f0 c6d3e2 e2e8f0 b8c4d4 b1c1d2 dbeafe 8a97a3",
    ),
    (
        "#4a5d73",
        "#9bb2c9",
        "94a3b8 8fa4ba 8fa2b8 71849a 63778d 64748b 58748e 8ba0b4",
    ),
    ("#c0490b", "#c24908", "f97316 ff720d"),
    ("#9a3808", "#ffad75", "fb923c ffab63 fed7aa"),
    ("#a53c07", "#a83e06", "ea580c c2410c"),
    ("#ffeadb", "#3b271e", "30251f 7c2d12 fff7ed"),
    ("#d9824c", "#8a5538", "654632"),
    ("#1e5a8a", "#1d5f8d", "12385f 193047"),
    ("#2563eb", "#7db8f0", "75baff 38bdf8 93c5fd 1d4ed8"),
    ("#126b3f", "#6ed89e", "4ade80 22c55e 15803d"),
    ("#b42333", "#ff8d8a", "fca5a5 f87171 fb7185 ef4444 9d6c73"),
    ("#b42333", "#8f222c", "7f1d1d dc2626"),
    ("#941b28", "#a82430", "991b1b b91c1c"),
    ("#874e05", "#f0c164", "fbbf24 facc15 f59e0b"),
)

_LIGHT = {token: day for day, _, tokens in _TONES for token in tokens.split()}
_DARK = {token: night for _, night, tokens in _TONES for token in tokens.split()}
_SEMANTIC_KEYS = sorted(SEMANTIC_PALETTE["dark"].keys(), key=len, reverse=True)
_COLOR = re.compile(r"(?:#([0-9a-fA-F]{6})|@(" + "|".join(_SEMANTIC_KEYS) + r"))\b")
_ICON_CACHE: dict[tuple[str, str], QIcon] = {}


def current_mode() -> str:
    app = QApplication.instance()
    if app is not None and app.property("toolkitAppearance") == "light":
        return "light"
    return "dark"


def is_light() -> bool:
    return current_mode() == "light"


def semantic_hex(role: str, mode: str | None = None) -> str:
    active = mode if mode in SEMANTIC_PALETTE else current_mode()
    return SEMANTIC_PALETTE[active][role]


def semantic_color(role: str, mode: str | None = None) -> QColor:
    return QColor(semantic_hex(role, mode))


def ui_color(value: str) -> QColor:
    if value.startswith("@"):
        return semantic_color(value[1:])
    palette = _LIGHT if is_light() else _DARK
    return QColor(palette.get(value[1:].lower(), value))


def themed_sheet(source: str) -> str:
    mode = current_mode()
    semantic = SEMANTIC_PALETTE[mode]
    legacy = _LIGHT if mode == "light" else _DARK
    source = source.replace("rgba(15, 23, 32, 0.62)", semantic["surfaceInset"]).replace(
        "rgba(59, 74, 95, 0.88)", semantic["borderStrong"]
    )
    return _COLOR.sub(
        lambda m: legacy.get(m[1].lower(), m[0]) if m[1] else semantic.get(m[2], m[0]),
        source,
    )


def apply_sheet(widget: QWidget, source: str) -> None:
    widget.setProperty("toolkitStyleSource", source)
    widget.setStyleSheet(themed_sheet(source))


def source_sheet(widget: QWidget) -> str:
    return widget.property("toolkitStyleSource") or widget.styleSheet()


def register_theme_listener(widget: QWidget, callback: Callable[[], None]) -> None:
    """Register a lightweight visual-only callback invoked after appearance changes."""
    widget._toolkit_theme_callback = callback


def _notify_theme_listeners() -> None:
    for widget in QApplication.allWidgets():
        callback = getattr(widget, "_toolkit_theme_callback", None)
        if callback is not None:
            callback()


def navigation_icon(name: str) -> QIcon:
    mode = current_mode()
    cache_key = (mode, name)
    cached = _ICON_CACHE.get(cache_key)
    if cached is not None and not cached.isNull():
        return cached
    icon = QIcon(str(resource_root() / "assets" / "icons" / f"{name}.svg"))
    if icon.isNull():
        return icon
    pixmap = icon.pixmap(72, 72)
    painter = QPainter(pixmap)
    painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_SourceIn)
    painter.fillRect(pixmap.rect(), semantic_color("textSecondary", mode))
    painter.end()
    result = QIcon(pixmap)
    active = pixmap.copy()
    painter = QPainter(active)
    painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_SourceIn)
    painter.fillRect(active.rect(), QColor("white"))
    painter.end()
    result.addPixmap(active, QIcon.Mode.Normal, QIcon.State.On)
    disabled = pixmap.copy()
    painter = QPainter(disabled)
    painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_SourceIn)
    painter.fillRect(disabled.rect(), semantic_color("disabledText", mode))
    painter.end()
    result.addPixmap(disabled, QIcon.Mode.Disabled, QIcon.State.Off)
    _ICON_CACHE[cache_key] = result
    return result


def clear_icon_cache() -> None:
    _ICON_CACHE.clear()


def set_appearance(mode: str) -> None:
    app = QApplication.instance()
    if app is None:
        return
    mode = "light" if mode == "light" else "dark"
    if app.property("toolkitAppearance") == mode:
        return
    app.setProperty("toolkitAppearance", mode)
    palette = QPalette()
    role_map = {
        QPalette.Window: "window",
        QPalette.WindowText: "textPrimary",
        QPalette.Base: "surface",
        QPalette.AlternateBase: "tableRowAlternate",
        QPalette.Text: "textSecondary",
        QPalette.Button: "surfaceInset",
        QPalette.ButtonText: "textSecondary",
        QPalette.PlaceholderText: "textMuted",
        QPalette.Highlight: "selection",
        QPalette.HighlightedText: "#ffffff",
        QPalette.ToolTipBase: "surfaceRaised",
        QPalette.ToolTipText: "textPrimary",
    }
    for role, token in role_map.items():
        color = QColor(token) if token.startswith("#") else semantic_color(token, mode)
        palette.setColor(role, color)
    disabled = semantic_color("disabledText", mode)
    for role in (QPalette.WindowText, QPalette.Text, QPalette.ButtonText):
        palette.setColor(QPalette.Disabled, role, disabled)
    app.setPalette(palette)
    for widget in app.allWidgets():
        source = widget.property("toolkitStyleSource")
        if source:
            widget.setStyleSheet(themed_sheet(source))
    _notify_theme_listeners()
