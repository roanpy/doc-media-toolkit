"""Two desktop palettes. Never recolor document previews or exported media."""

import re

from PySide6.QtGui import QColor, QIcon, QPainter, QPalette
from PySide6.QtWidgets import QApplication, QWidget

from pptx_output_watermark.font_assets import resource_root


# The existing Qt sheets use literal dark tokens. Resolve them at application
# time from the original sheet, never from the result of a previous switch.
_TONES = (
    # Day, night, original tokens. Keep the same hierarchy in both modes.
    ("#e6edf5", "#152b40", "sidebar"),
    ("#cbd6e3", "#050f1b", "canvas"),
    ("#d7e0eb", "#081522", "07101a 0b1017 090f16 0b111a 06090e 0e1622"),
    (
        "#f9fbfe",
        "#102234",
        "0f1720 0d1926 111827 121a24 0b1723 09131f 0d1620 0d1520",
    ),
    ("#edf2f8", "#1a344c", "091522 111b28 18212d 17202c 131f2d 111a24 151c27"),
    ("#c8d6e6", "#254561", "152536 152235 1e293b 1d2939 1d3043 16283a"),
    ("#d3e1f1", "#2a4d6a", "122235 202b39 243244 162536 233446 14273a 233c50"),
    ("#aebfd2", "#304e66", "273244 294057 27364a 26394d 32475f 425a71"),
    ("#97acc2", "#42647e", "334155 35506a 36516a 3b4a5f"),
    ("#858b96", "#8e95a0", "475569 55718c 3d566e 537795"),
    ("#202328", "#f3f4f6", "f8fafc f1f5f9 edf6ff"),
    ("#373c44", "#d9dce1", "cbd5e1 dce7f3 dbe4f0 c6d3e2 e2e8f0 b8c4d4 b1c1d2 dbeafe"),
    ("#425369", "#b3c9dd", "94a3b8 8fa4ba 8fa2b8 71849a 63778d 64748b 58748e 8ba0b4"),
    ("#bc4800", "#c24a00", "f97316 ff720d"),
    ("#963b0b", "#ffab72", "fb923c ffab63 fed7aa"),
    ("#993d0f", "#a44312", "ea580c"),
    ("#ffeadb", "#493329", "30251f 7c2d12"),
    ("#e0b497", "#885b43", "654632"),
    ("#205883", "#1b618e", "12385f 193047"),
    ("#366ea4", "#94bce5", "75baff 38bdf8"),
    ("#14663e", "#74d5a0", "4ade80 22c55e"),
    ("#af2637", "#ff918d", "fca5a5 f87171 fb7185 ef4444"),
    ("#865409", "#efbf66", "fbbf24 facc15"),
)
_LIGHT = {token: day for day, _, tokens in _TONES for token in tokens.split()}
_DARK = {token: night for _, night, tokens in _TONES for token in tokens.split()}
_COLOR = re.compile(r"(?:#([0-9a-fA-F]{6})|@(sidebar|canvas))\b")


def is_light() -> bool:
    return QApplication.instance().property("toolkitAppearance") == "light"


def ui_color(value: str) -> QColor:
    return QColor((_LIGHT if is_light() else _DARK).get(value[1:].lower(), value))


def themed_sheet(source: str) -> str:
    colors = _LIGHT if is_light() else _DARK
    source = source.replace("rgba(15, 23, 32, 0.62)", "#0f1720").replace(
        "rgba(59, 74, 95, 0.88)", "#334155"
    )
    return _COLOR.sub(lambda m: colors.get((m[1] or m[2]).lower(), m[0]), source)


def apply_sheet(widget: QWidget, source: str) -> None:
    widget.setProperty("toolkitStyleSource", source)
    widget.setStyleSheet(themed_sheet(source))


def source_sheet(widget: QWidget) -> str:
    return widget.property("toolkitStyleSource") or widget.styleSheet()


def navigation_icon(name: str) -> QIcon:
    icon = QIcon(str(resource_root() / "assets" / "icons" / f"{name}.svg"))
    if icon.isNull():
        return icon
    pixmap = icon.pixmap(72, 72)
    painter = QPainter(pixmap)
    painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_SourceIn)
    painter.fillRect(pixmap.rect(), ui_color("#cbd5e1"))
    painter.end()
    result = QIcon(pixmap)
    painter = QPainter(pixmap)
    painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_SourceIn)
    painter.fillRect(pixmap.rect(), QColor("white"))
    painter.end()
    result.addPixmap(pixmap, QIcon.Mode.Normal, QIcon.State.On)
    return result


def set_appearance(mode: str) -> None:
    app = QApplication.instance()
    mode = "light" if mode == "light" else "dark"
    if app.property("toolkitAppearance") == mode:
        return
    app.setProperty("toolkitAppearance", mode)
    palette = QPalette()
    for role, color in {
        QPalette.Window: "#07101a",
        QPalette.WindowText: "#f8fafc",
        QPalette.Base: "#0f1720",
        QPalette.AlternateBase: "#131f2d",
        QPalette.Text: "#dbe4f0",
        QPalette.Button: "#18212d",
        QPalette.ButtonText: "#dce7f3",
        QPalette.PlaceholderText: "#64748b",
        QPalette.Highlight: "#12385f",
        QPalette.HighlightedText: "#ffffff",
        QPalette.ToolTipBase: "#111827",
        QPalette.ToolTipText: "#f8fafc",
    }.items():
        palette.setColor(role, ui_color(color))
    for role in (QPalette.WindowText, QPalette.Text, QPalette.ButtonText):
        palette.setColor(QPalette.Disabled, role, ui_color("#64748b"))
    app.setPalette(palette)
    for widget in app.allWidgets():
        source = widget.property("toolkitStyleSource")
        if source:
            widget.setStyleSheet(themed_sheet(source))
