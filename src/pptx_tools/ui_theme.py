"""Shared visual contract for repeated desktop controls."""

from PySide6.QtCore import QEvent, QObject, QRect, Qt
from PySide6.QtGui import QFont, QFontDatabase, QPainter, QPen
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QDialog,
    QProxyStyle,
    QPushButton,
    QStyle,
    QWidget,
)

from pptx_output_watermark.font_assets import resource_root
from pptx_tools.appearance import apply_sheet, source_sheet, ui_color
from pptx_tools.manager_i18n import tr

UI_FONT_CANDIDATES = (
    "PingFang SC",
    "Hiragino Sans GB",
    "SF Pro Text",
    "Helvetica Neue",
    "Microsoft YaHei",
    "Segoe UI",
    "Noto Sans CJK SC",
    "Noto Sans SC",
    "Arial",
)


class DialogCenteringFilter(QObject):
    def eventFilter(self, watched, event):  # noqa: N802, ANN001
        if isinstance(watched, QDialog) and event.type() == QEvent.Type.Show:
            apply_shared_dialog_contract(watched)
            self._center(watched)
        return super().eventFilter(watched, event)

    @staticmethod
    def _center(dialog: QDialog) -> None:
        if not dialog.isVisible() or dialog.isMaximized():
            return
        parent = dialog.parentWidget()
        anchor = parent.window() if parent is not None else None
        screen = dialog.screen() or QApplication.primaryScreen()
        if anchor is None and screen is None:
            return
        area = (
            anchor.frameGeometry() if anchor is not None else screen.availableGeometry()
        )
        dialog.move(
            area.x() + (area.width() - dialog.width()) // 2,
            area.y() + (area.height() - dialog.height()) // 2,
        )


class DelayedTooltipStyle(QProxyStyle):
    """Keep incidental pointer movement from opening help immediately."""

    def styleHint(self, hint, option=None, widget=None, returnData=None):  # noqa: N802, ANN001
        if hint == QStyle.StyleHint.SH_ToolTip_WakeUpDelay:
            return 1000
        return super().styleHint(hint, option, widget, returnData)


def configure_tooltip_behavior(app: QApplication) -> None:
    if app.property("_ppt_tools_tooltips_configured"):
        return
    app.setStyle(DelayedTooltipStyle(app.style()))
    center_filter = DialogCenteringFilter(app)
    app.installEventFilter(center_filter)
    app._ppt_tools_dialog_center_filter = center_filter
    app.setProperty("_ppt_tools_tooltips_configured", True)


def configure_ui_font(app: QApplication) -> None:
    """Apply the shared desktop font once for every tool surface."""

    configure_tooltip_behavior(app)
    if app.property("_ppt_tools_ui_font_configured"):
        return
    families = set(QFontDatabase.families())
    for family in UI_FONT_CANDIDATES:
        if family in families:
            font = QFont(app.font())
            font.setFamily(family)
            app.setFont(font)
            break
    app.setProperty("_ppt_tools_ui_font_configured", True)


def install_control_help(root: QWidget) -> None:
    """Fill only missing help; keep purpose-written tooltips intact."""

    for button in root.findChildren(QPushButton):
        text = button.text().strip().replace("&", "")
        if text and not button.toolTip():
            button.setToolTip(tr("点击执行“{}”。").format(text))
    for combo in root.findChildren(QComboBox):
        if combo.toolTip():
            continue

        def update_combo_help(_index: int = -1, control: QComboBox = combo) -> None:
            control.setToolTip(
                tr("当前选择：{}。点击切换其他选项。").format(control.currentText())
            )

        update_combo_help()
        combo.currentIndexChanged.connect(update_combo_help)


def apply_shared_dialog_contract(dialog: QDialog) -> None:
    """Apply the shared dialog baseline once without replacing local styling."""

    if dialog.property("_ppt_tools_shared_dialog"):
        return
    apply_sheet(dialog, f"{source_sheet(dialog)}\n{SHARED_DIALOG_QSS}")
    install_control_help(dialog)
    dialog.setProperty("_ppt_tools_shared_dialog", True)


def format_user_file_size(size_bytes: int) -> str:
    """Return a compact file size without exposing implementation-level bytes."""
    size = max(0, int(size_bytes))
    if size == 0:
        return "0 KB"
    if size < 1024:
        return "< 1 KB"
    if size < 1024**2:
        return f"{size / 1024:.1f} KB"
    if size < 1024**3:
        return f"{size / 1024**2:.2f} MB"
    return f"{size / 1024**3:.2f} GB"


class CleanComboBox(QComboBox):
    def paintEvent(self, event) -> None:  # noqa: N802, ANN001
        super().paintEvent(event)
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        color = ui_color("#cbd5e1" if self.isEnabled() else "#94a3b8")
        pen = QPen(color, 1.6)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        painter.setPen(pen)
        center_x = self.width() - 15
        center_y = self.height() // 2 + 1
        painter.drawLine(center_x - 4, center_y - 3, center_x, center_y + 1)
        painter.drawLine(center_x, center_y + 1, center_x + 4, center_y - 3)


def paint_empty_queue(viewport: QWidget, title: str, hint: str) -> None:
    """Keep the entire file list available as one drop target."""
    rect = viewport.rect().adjusted(10, 6, -10, -6)
    if rect.isEmpty():
        return
    painter = QPainter(viewport)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    flags = Qt.AlignHCenter | Qt.TextWordWrap
    lines = []
    height = 0
    for text, size, bold, color in (
        (title, 13, True, "#cbd5e1"),
        (hint, 11, False, "#64748b"),
    ):
        if not text:
            continue
        font = painter.font()
        font.setPixelSize(size)
        font.setBold(bold)
        painter.setFont(font)
        h = painter.boundingRect(rect, flags, text).height()
        lines.append((font, color, text, h))
        height += h + 6
    icon = rect.height() >= height + 36
    y = rect.top() + max(0, (rect.height() - height - (36 if icon else 0)) // 2)
    if icon:
        x = rect.center().x()
        painter.setPen(QPen(ui_color("#64748b"), 1.6, Qt.SolidLine, Qt.RoundCap))
        painter.drawLine(x, y, x, y + 15)
        for dx in (-1, 1):
            painter.drawLine(x, y, x + dx * 6, y + 6)
            painter.drawLine(x + dx * 11, y + 14, x + dx * 11, y + 21)
        painter.drawLine(x - 11, y + 21, x + 11, y + 21)
        y += 36
    for font, color, text, h in lines:
        painter.setFont(font)
        painter.setPen(ui_color(color))
        painter.drawText(QRect(rect.x(), y, rect.width(), h), flags, text)
        y += h + 6
    painter.end()


SHARED_MAIN_QSS = """
QMainWindow, QWidget#central {
    background: #07101a;
}
QFrame#headerCard, QFrame#sideCard, QFrame#detailsCard, QFrame#workspace {
    background: #0d1926;
    border: 1px solid #294057;
    border-radius: 10px;
}
QFrame#workspace QFrame#leftCard, QFrame#workspace QFrame#queueCard,
QFrame#workspace QFrame#rightCard, QFrame#workspace QFrame#previewCard {
    background: transparent;
    border: 0;
    border-radius: 0;
}
QFrame#workspace QFrame#leftCard, QFrame#workspace QFrame#queueCard {
    background: @sidebar;
    border-top-left-radius: 9px;
    border-bottom-left-radius: 9px;
    border-right: 1px solid #273244;
}
QFrame#workspace QFrame#previewCard, QScrollArea#previewScrollArea,
QScrollArea#previewScrollArea > QWidget > QWidget, QWidget#previewPages {
    background: @canvas;
}
QLabel#previewArea, QListWidget#fileList, QPushButton#logShelf, QLabel#outputHint {
    background: transparent;
    border: 0;
}
QListWidget#fileList::item:selected { background: transparent; }
QWidget#fileItem[selected="true"] {
    background: #30251f;
    border: 1px solid #fb923c;
}
QTreeWidget#resultsTree::item:selected {
    background: #12385f;
    color: #ffffff;
}
QLabel#title, QLabel#pageTitle {
    font-size: 16px;
}
QLabel#sectionTitle {
    font-size: 13px;
}
QPushButton {
    background: #0f1720;
    color: #dce7f3;
    border: 1px solid #334155;
    border-radius: 8px;
    font-size: 13px;
    padding: 0 10px;
}
QPushButton:hover {
    background: #122235;
    border-color: #55718c;
}
QPushButton[entryAction="true"]:enabled {
    background: #12385f;
    color: #ffffff;
    border-color: #12385f;
    font-weight: 600;
}
QPushButton[entryAction="true"]:hover:enabled {
    background: #366ea4;
    border-color: #366ea4;
}
QPushButton[entryAction="true"]:pressed:enabled { background: #30455e; }
QPushButton[entryAction="true"]:focus { border: 2px solid #fb923c; }
QPushButton:disabled, QPushButton#primaryButton:disabled, QPushButton#toggleButton:disabled {
    background: #18212d;
    color: #64748b;
    border-color: transparent;
}
QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox {
    background: #091522;
    color: #dce7f3;
    border: 1px solid #294057;
    border-radius: 8px;
    font-size: 12px;
}
CleanComboBox::drop-down {
    subcontrol-origin: padding;
    subcontrol-position: top right;
    width: 26px;
    border: 0;
    background: transparent;
}
CleanComboBox::down-arrow { image: none; width: 0; height: 0; }
QHeaderView::section {
    background: #152536;
    color: #cbd5e1;
    border: 0;
    border-bottom: 1px solid #294057;
}
QScrollBar:vertical, QScrollBar:horizontal {
    background: transparent;
    border: 0;
}
QScrollBar:vertical { width: 8px; }
QScrollBar:horizontal { height: 8px; }
QScrollBar::handle:vertical, QScrollBar::handle:horizontal {
    background: #3d566e;
    border-radius: 4px;
    min-height: 24px;
    min-width: 24px;
}
QScrollBar::handle:vertical:hover, QScrollBar::handle:horizontal:hover {
    background: #58748e;
}
QScrollBar::add-line, QScrollBar::sub-line,
QScrollBar::add-page, QScrollBar::sub-page {
    background: transparent;
    border: 0;
    width: 0;
    height: 0;
}
QLabel#estimatePill {
    background: transparent;
    color: #64748b;
    border: 0;
    padding: 2px 10px;
    font-size: 12px;
}
QPushButton#helpIconButton {
    border-radius: 15px;
    min-width: 30px;
    max-width: 30px;
    min-height: 30px;
    max-height: 30px;
}
"""
_CHECK_ICON = resource_root() / "assets" / "icons" / "check.svg"
SHARED_MAIN_QSS += f"""
QCheckBox::indicator:checked {{
    image: url("{_CHECK_ICON.as_posix()}");
    background: #f97316;
    border-color: #fb923c;
}}
"""

SHARED_DIALOG_QSS = """
QDialog {
    background: #07101a;
}
QDialog QLabel#dialogTitle {
    font-size: 16px;
}
QDialog QPushButton {
    background: #091522;
    color: #dce7f3;
    border: 1px solid #294057;
    border-radius: 8px;
    font-size: 13px;
    min-height: 30px;
    min-width: 72px;
    padding: 0 18px;
}
QDialog QPushButton:hover {
    background: #122235;
    border-color: #55718c;
}
QDialog QLineEdit, QDialog QComboBox, QDialog QSpinBox,
QDialog QDoubleSpinBox {
    background: #091522;
    color: #dce7f3;
    border: 1px solid #294057;
    border-radius: 8px;
    font-size: 12px;
}
QDialog QHeaderView::section {
    font-size: 11px;
}
"""
