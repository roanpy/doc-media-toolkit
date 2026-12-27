"""Two desktop palettes. Never recolor document previews or exported media."""

import re

from PySide6.QtGui import QColor, QIcon, QPainter, QPalette
from PySide6.QtWidgets import QApplication, QWidget

from pptx_output_watermark.font_assets import resource_root


# The existing Qt sheets use literal dark tokens. Resolve them at application
# time from the original sheet, never from the result of a previous switch.
_LIGHT = {
    token: light
    for light, tokens in {
        "#f3f5f8": "07101a 0b1017 090f16 0b111a 06090e 0e1622",
        "#ffffff": "0f1720 0d1926 091522 111827 121a24 0b1723 09131f 0d1620 0d1520 111b28",
        "#f7f9fb": "18212d 17202c 131f2d 111a24 151c27",
        "#edf1f5": "152536 152235 1e293b 1d2939 1d3043 16283a",
        "#e5ebf2": "122235 202b39 243244 162536 233446 14273a 233c50",
        "#d2dae3": "273244 294057 27364a 26394d 32475f 425a71",
        "#bac5d1": "334155 35506a 36516a 3b4a5f",
        "#8495a8": "475569 55718c 3d566e 537795",
        "#182433": "f8fafc f1f5f9 edf6ff",
        "#304257": "cbd5e1 dce7f3 dbe4f0 c6d3e2 e2e8f0 b8c4d4 b1c1d2 dbeafe",
        "#536579": "94a3b8 8fa4ba 8fa2b8 71849a 63778d 64748b 58748e 8ba0b4",
        "#aa430c": "f97316 fb923c ff720d ffab63 fed7aa",
        "#893508": "ea580c",
        "#fff1e5": "30251f 7c2d12",
        "#f0c5a6": "654632",
        "#235989": "12385f 193047",
        "#1463a1": "75baff 38bdf8",
        "#14663e": "4ade80 22c55e",
        "#af2637": "fca5a5 f87171 fb7185 ef4444",
        "#865409": "fbbf24 facc15",
    }.items()
    for token in tokens.split()
}
_COLOR = re.compile(r"#([0-9a-fA-F]{6})\b")


def is_light() -> bool:
    return QApplication.instance().property("toolkitAppearance") == "light"


def ui_color(value: str) -> QColor:
    return QColor(_LIGHT.get(value[1:], value) if is_light() else value)


def themed_sheet(source: str) -> str:
    if not is_light():
        return source
    source = source.replace("rgba(15, 23, 32, 0.62)", "#ffffff").replace(
        "rgba(59, 74, 95, 0.88)", "#334155"
    )
    return _COLOR.sub(lambda m: _LIGHT.get(m[1].lower(), m[0]), source)


def apply_sheet(widget: QWidget, source: str) -> None:
    widget.setProperty("toolkitStyleSource", source)
    widget.setStyleSheet(themed_sheet(source))


def source_sheet(widget: QWidget) -> str:
    return widget.property("toolkitStyleSource") or widget.styleSheet()


def navigation_icon(name: str) -> QIcon:
    icon = QIcon(str(resource_root() / "assets" / "icons" / f"{name}.svg"))
    if not is_light() or icon.isNull():
        return icon
    pixmap = icon.pixmap(72, 72)
    painter = QPainter(pixmap)
    painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_SourceIn)
    painter.fillRect(pixmap.rect(), ui_color("#cbd5e1"))
    painter.end()
    return QIcon(pixmap)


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
