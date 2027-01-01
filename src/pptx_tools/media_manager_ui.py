from __future__ import annotations

import logging
import threading
from collections.abc import Callable
from pathlib import Path
from typing import Any

from PySide6.QtCore import QObject, QSignalBlocker, Qt, QTimer, Signal, Slot
from PySide6.QtWidgets import (
    QComboBox,
    QLabel,
    QLineEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from pptx_tools.manager_i18n import tr
from pptx_tools.ui_theme import SHARED_DIALOG_QSS, SHARED_MAIN_QSS


LOGGER = logging.getLogger("pptx_tools.media_manager_ui")


def library_display_path(root: Path) -> str:
    """Keep the containing folder for context; exact location stays in the tooltip."""
    return f"…/{root.parent.name}/{root.name}" if len(root.parts) > 3 else str(root)


class LibraryEmptyState(QWidget):
    """Keep first use, empty libraries and filtered results visually distinct."""

    def __init__(self, message: str, reset: Callable[[], None]) -> None:
        super().__init__()
        layout = QVBoxLayout(self)
        layout.setAlignment(Qt.AlignVCenter)
        self.message = QLabel()
        self.message.setObjectName("emptyState")
        self.message.setAlignment(Qt.AlignCenter)
        self.message.setWordWrap(True)
        self.reset_button = QPushButton(tr("清除筛选"))
        self.reset_button.clicked.connect(reset)
        layout.addWidget(self.message)
        layout.addWidget(self.reset_button, 0, Qt.AlignHCenter)
        self.setText(message)

    def text(self) -> str:
        return self.message.text()

    def setText(self, text: str, *, filtered: bool = False) -> None:  # noqa: N802
        self.message.setText(text)
        self.reset_button.setVisible(filtered)


def reset_library_filter(field: QLineEdit, combo: QComboBox) -> None:
    """Start a newly opened library unfiltered, without refreshing stale rows."""
    with QSignalBlocker(field), QSignalBlocker(combo):
        field.clear()
        combo.setCurrentIndex(combo.findData("all"))


def connect_library_filter(
    field: QLineEdit, count: Callable[[], int], refresh: Callable[[], None]
) -> None:
    """Coalesce typing in large libraries; clearing or switching is immediate."""
    timer = QTimer(field)
    timer.setSingleShot(True)
    timer.setInterval(100)
    timer.timeout.connect(refresh)

    def changed(text: str) -> None:
        if text and field.hasFocus() and count() >= 200:
            timer.start()
        else:
            timer.stop()
            refresh()

    field.textChanged.connect(changed)


MEDIA_MANAGER_STYLESHEET = (
    SHARED_MAIN_QSS
    + SHARED_DIALOG_QSS
    + """
QMainWindow, QDialog, QMenu {
    background: @window;
}
QWidget {
    color: @textSecondary;
    font-size: 12px;
}
QFrame#headerCard {
    background: @navigation;
    border: 1px solid @border;
    border-radius: 10px;
}
QFrame#projectBar {
    background: @sidebar;
    border: 1px solid @border;
    border-radius: 8px;
}
QFrame#headerCard QLabel, QLabel#pageSubtitle, QLabel#projectPath {
    background: transparent;
}
QLabel#pageTitle {
    color: @textPrimary;
    font-size: 16px;
    font-weight: 600;
}
QLabel#pageSubtitle {
    color: @textMuted;
    font-size: 11px;
}
QLabel#projectPath {
    color: @textSecondary;
    font-size: 11px;
    font-weight: 500;
}
QLabel#statMeta {
    background: transparent;
    color: @textMuted;
    padding: 3px 4px;
    font-size: 11px;
    font-weight: 600;
}
QLabel#inputSummary {
    background: @surface;
    border: 1px solid @border;
    border-radius: 6px;
    padding: 4px 8px;
    color: @textSecondary;
    font-size: 12px;
}
QFrame#workflowFiles {
    background: @surfaceInset;
    border: 1px dashed @borderStrong;
    border-radius: 6px;
}
QFrame#workflowFiles QLabel {
    background: transparent;
    border: 0;
    color: @textSecondary;
    font-size: 12px;
    padding: 3px 6px;
}
QFrame#workflowFiles QPushButton#inputChip {
    background: @surfaceRaised;
    border: 1px solid @borderStrong;
    border-radius: 6px;
    color: @textPrimary;
    padding: 4px 8px;
    font-size: 12px;
    font-weight: 500;
}
QFrame#workflowFiles QPushButton#inputChip:hover {
    background: @surfaceHover;
    border-color: @accentBorder;
}
QFrame#workflowSettings {
    background: @surfaceInset;
    border: 1px solid @divider;
    border-radius: 6px;
}
QFrame#workflowSettings QComboBox, QFrame#workflowSettings QLineEdit {
    min-height: 28px;
}
QLabel#emptyState {
    background: transparent;
    border: 0;
    border-radius: 8px;
    color: @textMuted;
    padding: 6px;
    font-size: 12px;
    font-weight: 500;
}
QFrame#videoDetailDrawer, QFrame#imageDetailDrawer {
    background: @surfaceRaised;
    border: 1px solid @borderStrong;
    border-radius: 10px;
}
QFrame#videoDetailDrawer QLabel, QFrame#imageDetailDrawer QLabel {
    background: transparent;
}
QLabel#detailTitle {
    color: @textPrimary;
    font-size: 15px;
    font-weight: 600;
}
QLabel#detailMeta {
    color: @textSecondary;
    font-size: 12px;
}
QLabel#detailLabel {
    color: @textMuted;
    font-size: 12px;
    font-weight: 600;
}
QLabel#detailValue {
    color: @textSecondary;
    font-size: 12px;
}
QLabel#detailPositionLabel, QLabel#detailDurationLabel {
    color: @textMuted;
    font-size: 11px;
    font-weight: 500;
}
QFrame#detailMetricCard {
    background: @surfaceInset;
    border: 1px solid @divider;
    border-radius: 6px;
}
QFrame#detailMetricCard QLabel {
    border: 0;
}
QLabel#detailMetricLabel {
    color: @textMuted;
    font-size: 11px;
    font-weight: 600;
}
QLabel#detailMetricValue {
    color: @textPrimary;
    font-size: 12px;
    font-weight: 600;
}
QLabel#detailStatus[healthy="true"] {
    color: @success;
    font-weight: 600;
}
QLabel#detailStatus[healthy="false"] {
    color: @danger;
    font-weight: 600;
}
QLabel#detailBadge {
    color: @accentText;
    background: @accentTint;
    border: 1px solid @accentBorder;
    border-radius: 5px;
    padding: 2px 8px;
    font-size: 11px;
    font-weight: 700;
}
QLabel#detailPreview, QLabel#imagePreview {
    background: @canvas;
    border: 1px solid @border;
    border-radius: 8px;
    color: @textMuted;
}
QDialog QLabel#dialogTitle {
    color: @textPrimary;
    font-size: 15px;
    font-weight: 600;
}
QDialog QLabel#dialogSubtitle {
    color: @textMuted;
    font-size: 11px;
}
QDialog QLabel#dialogSummary {
    background: @surface;
    border: 1px solid @border;
    border-radius: 6px;
    color: @textSecondary;
    font-size: 11px;
    padding: 8px 10px;
}
QDialog QLabel#previewHeading {
    color: @textSecondary;
    font-size: 11px;
    font-weight: 600;
}
QDialog QTreeWidget::item {
    min-height: 28px;
}
QDialog QDialogButtonBox QPushButton {
    min-height: 28px;
    min-width: 78px;
    font-size: 11px;
    font-weight: 500;
}
QGroupBox {
    background: @surface;
    border: 1px solid @border;
    border-radius: 8px;
    margin-top: 10px;
    padding-top: 8px;
    font-weight: 600;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 10px;
    padding: 0 5px;
    color: @textPrimary;
    font-size: 12px;
}
QTreeWidget, QPlainTextEdit, QComboBox, QLineEdit {
    background: @surfaceRaised;
    color: @textPrimary;
    border: 1px solid @border;
    border-radius: 6px;
    padding: 4px;
    font-size: 12px;
}
QTreeWidget {
    background: @tableRow;
    alternate-background-color: @tableRowAlternate;
    outline: 0;
}
QTreeWidget:focus, QPlainTextEdit:focus, QComboBox:focus, QLineEdit:focus {
    border: 1px solid @focus;
}
QTreeWidget::item {
    min-height: 28px;
    padding: 2px 4px;
    border-bottom: 1px solid @divider;
}
QTreeWidget::item:hover:!selected {
    background: @surfaceHover;
}
QTreeWidget::item:selected {
    background: @selection;
    color: #ffffff;
}
QGroupBox#libraryPanel, QListView#assetTiles {
    border: none;
    background: @surface;
    color: @textPrimary;
}
QPushButton#browserMode {
    border: 1px solid transparent;
    background: transparent;
    padding: 2px 9px;
    color: @textSecondary;
    min-height: 22px;
}
QPushButton#browserMode:hover { background: @surfaceHover; }
QPushButton#browserMode:checked { background: @selection; color: #ffffff; }
QPushButton#browserMode:focus { border: 1px solid @focus; }
QTreeWidget#imageLibraryTree, QTreeWidget#videoLibraryTree {
    background: @tableRow;
    border: 1px solid transparent;
}
QTreeWidget#imageLibraryTree:focus, QTreeWidget#videoLibraryTree:focus { border-color: @focus; }
QTreeWidget#imageLibraryTree::item, QTreeWidget#videoLibraryTree::item {
    border: none;
    padding: 2px 6px;
}
QTreeWidget#videoLibraryTree QHeaderView::section {
    background: @tableHeader;
    color: @textSecondary;
    border: 0;
    border-right: 1px solid @border;
    border-bottom: 1px solid @borderStrong;
    padding: 7px 6px;
    font-size: 12px;
    font-weight: 600;
}
QTreeWidget#videoLibraryTree QHeaderView::section:last {
    border-right: 0;
}
QTreeWidget#videoLibraryTree::item:hover:!selected {
    background: @surfaceHover;
}
QTreeWidget#videoLibraryTree::item:selected {
    background: @selection;
    color: #ffffff;
}
QMenu {
    background: @surfaceRaised;
    color: @textPrimary;
    border: 1px solid @borderStrong;
    padding: 4px;
    font-size: 12px;
}
QMenu::item {
    border-radius: 5px;
    padding: 5px 22px 5px 8px;
}
QMenu::item:selected {
    background: @surfaceHover;
}
QMenu::item:disabled {
    color: @disabledText;
}
QMenu::separator {
    height: 1px;
    background: @divider;
    margin: 4px 6px;
}
QHeaderView::section {
    background: @tableHeader;
    color: @textSecondary;
    border: 0;
    border-right: 1px solid @border;
    border-bottom: 1px solid @borderStrong;
    padding: 6px 5px;
    font-size: 11px;
    font-weight: 600;
}
QHeaderView::section:last {
    border-right: 0;
}
QPushButton {
    background: @surfaceInset;
    color: @textPrimary;
    border: 1px solid @border;
    border-radius: 6px;
    padding: 5px 12px;
    font-size: 12px;
    font-weight: 500;
    min-width: 0px;
}
QPushButton::menu-indicator {
    image: none;
    width: 0px;
    height: 0px;
    margin: 0px;
    padding: 0px;
}
QPushButton:hover {
    background: @surfaceHover;
    border-color: @borderStrong;
}
QPushButton:pressed {
    background: @tableHeader;
}
QPushButton:focus {
    border: 2px solid @focus;
}
QPushButton:disabled {
    color: @disabledText;
    background: @disabledBg;
    border-color: transparent;
}
QPushButton#primaryAction {
    background: @accent;
    border: 1px solid @accent;
    color: #ffffff;
    padding: 5px 14px;
    font-weight: 600;
}
QPushButton#primaryAction:hover {
    background: @accentHover;
    border-color: @accentHover;
}
QPushButton#primaryAction:pressed {
    background: @accentPressed;
}
QPushButton#primaryAction:disabled {
    background: @disabledBg;
    border-color: transparent;
    color: @disabledText;
}
QPushButton#dangerAction {
    background: @dangerBg;
    border: 1px solid @dangerBorder;
    color: #ffffff;
    font-weight: 600;
}
QPushButton#dangerAction:hover {
    background: @dangerHover;
}
QPushButton#dangerAction:disabled {
    background: @disabledBg;
    border-color: transparent;
    color: @disabledText;
}
QFrame#projectBar QPushButton[entryAction="true"]:focus {
    border: 2px solid @focus;
}
QWidget#libraryActions QPushButton,
QWidget#libraryActions QPushButton#primaryAction,
QWidget#libraryActions QPushButton#statFilter {
    font-size: 12px;
    font-weight: 500;
    padding: 5px 8px;
}
QWidget#libraryActions[compact="true"] QPushButton,
QWidget#libraryActions[compact="true"] QPushButton#statFilter {
    padding: 4px 6px;
}
QPushButton#statFilter {
    background: @surfaceRaised;
    border: 1px solid @border;
    color: @textSecondary;
    padding: 4px 10px;
}
QPushButton#statFilter:hover {
    background: @surfaceHover;
    border-color: @borderStrong;
    color: @textPrimary;
}
QPushButton#statFilter:checked {
    background: @accentTint;
    border-color: @accentBorder;
    color: @accentText;
    font-weight: 600;
}
QPushButton#statFilter:focus, QPushButton#primaryAction:focus {
    border: 2px solid @focus;
}
QPushButton#logShelf {
    background: @navigation;
    color: @textSecondary;
    border: 1px solid @border;
    border-radius: 6px;
    padding: 0 10px;
    text-align: left;
    font-size: 11px;
    font-weight: 500;
}
QPushButton#logShelf:hover {
    background: @surfaceHover;
    color: @textPrimary;
}
QPlainTextEdit#operationLog {
    background: @surfaceRaised;
    color: @textSecondary;
    border: 1px solid @borderStrong;
    border-radius: 8px;
    font-size: 11px;
}
QPushButton#helpIconButton {
    background: @surfaceInset;
    color: @textSecondary;
    border: 1px solid @border;
    border-radius: 15px;
    padding: 0;
    min-width: 30px;
    max-width: 30px;
    min-height: 30px;
    max-height: 30px;
    font-size: 12px;
    font-weight: 700;
}
QPushButton#helpIconButton:hover {
    background: @surfaceHover;
    color: @textPrimary;
}
QProgressBar {
    background: @surfaceInset;
    border: 1px solid @border;
    border-radius: 4px;
    height: 8px;
}
QProgressBar::chunk {
    background: @accent;
    border-radius: 3px;
}
QRadioButton::indicator, QCheckBox::indicator {
    width: 14px;
    height: 14px;
    border: 1px solid @borderStrong;
    background: @surfaceRaised;
}
QRadioButton::indicator {
    border-radius: 7px;
}
QRadioButton::indicator:checked, QCheckBox::indicator:checked {
    background: @accent;
    border-color: @accent;
}
QRadioButton, QCheckBox {
    spacing: 8px;
    color: @textSecondary;
}
QRadioButton:disabled, QCheckBox:disabled {
    color: @disabledText;
}
QWidget#cleanupActionPanel {
    background: @sidebar;
}
QLabel#cleanupActionLabel {
    color: @textPrimary;
    font-weight: 600;
}
QWidget#cleanupForcePanel {
    background: @surfaceInset;
    border-top: 1px solid @divider;
}
QCheckBox#cleanupForceCheck {
    color: @accentText;
    font-weight: 600;
}
QLabel#cleanupForceHint {
    color: @textMuted;
    font-size: 11px;
}
QDialog#libraryHealthDialog QLabel#healthSummary {
    color: @textPrimary;
    font-size: 11px;
    font-weight: 600;
    padding: 3px 0;
}
QDialog#libraryHealthDialog QLabel#healthHint {
    color: @textMuted;
    font-size: 11px;
    padding: 3px 0;
}
QTreeWidget#healthTree {
    font-size: 11px;
}
QTreeWidget#healthTree::item {
    min-height: 26px;
}
"""
)


class OperationWorker(QObject):
    message = Signal(str)
    finished = Signal(object)
    failed = Signal(str)

    def __init__(
        self, operation: Callable[[Callable[[str], None], Callable[[], bool]], Any]
    ) -> None:
        super().__init__()
        self.operation = operation
        self.cancelled = threading.Event()
        self.thread_id: int | None = None

    @Slot()
    def run(self) -> None:
        self.thread_id = threading.get_ident()
        try:
            result = self.operation(self.message.emit, self.cancelled.is_set)
        except Exception as exc:
            LOGGER.exception("Media manager operation failed")
            self.failed.emit(str(exc) or type(exc).__name__)
        else:
            self.finished.emit(result)

    def cancel(self) -> None:
        self.cancelled.set()
