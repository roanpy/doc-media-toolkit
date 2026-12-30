"""Shared reusable desktop widgets for queue, label, and numeric controls."""

from __future__ import annotations

from collections.abc import Callable, Iterable

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import (
    QDragEnterEvent,
    QDragMoveEvent,
    QDropEvent,
    QKeyEvent,
    QPainter,
    QPen,
)
from PySide6.QtWidgets import (
    QDialog,
    QDoubleSpinBox,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QPushButton,
    QSizePolicy,
    QStyle,
    QStyledItemDelegate,
    QVBoxLayout,
    QWidget,
)

from pptx_tools.appearance import semantic_color
from pptx_tools.file_drop import accept_file_drop
from pptx_tools.ui_theme import apply_shared_dialog_contract, paint_empty_queue


class StyledDialog(QDialog):
    def __init__(
        self,
        parent: QWidget,
        title: str,
        message: str,
        buttons: list[tuple[str, str, bool]] | None = None,
    ) -> None:
        super().__init__(parent)
        buttons = buttons or [("OK", "ok", True)]
        # Closing the window must never imply consent, regardless of button order.
        self.result_key = "cancel"
        self.setModal(True)
        self.setWindowTitle(title)
        self.setMinimumWidth(440)
        self.setObjectName("styledDialog")

        layout = QVBoxLayout(self)
        layout.setContentsMargins(24, 20, 24, 20)
        layout.setSpacing(12)

        title_label = QLabel(title)
        title_label.setTextFormat(Qt.PlainText)
        title_label.setWordWrap(True)
        title_label.setObjectName("dialogTitle")
        layout.addWidget(title_label)

        body_label = QLabel(message)
        body_label.setTextFormat(Qt.PlainText)
        body_label.setObjectName("dialogBody")
        body_label.setWordWrap(True)
        layout.addWidget(body_label)

        button_row = QHBoxLayout()
        button_row.setSpacing(8)
        button_row.addStretch(1)
        for label, key, primary in buttons:
            button = QPushButton(label)
            button.setObjectName("dialogPrimaryButton" if primary else "dialogButton")
            button.setFixedHeight(max(40, button.sizeHint().height()))
            button.setAutoDefault(False)
            if key == "cancel" or len(buttons) == 1:
                button.setDefault(True)
                button.setFocus()
            button.clicked.connect(
                lambda _checked=False, value=key: self.accept_result(value)
            )
            button_row.addWidget(button)
        layout.addLayout(button_row)

        apply_shared_dialog_contract(self)

    def accept_result(self, key: str) -> None:
        self.result_key = key
        self.accept()


class FileListWidget(QListWidget):
    """Multi-select file queue with copy-only drop handling and empty-state art."""

    filesDropped = Signal(list)
    deletePressed = Signal()

    def __init__(
        self,
        *,
        can_drop: Callable[[], bool],
        allowed_suffixes: Iterable[str],
    ) -> None:
        super().__init__()
        self.can_drop = can_drop
        self.allowed_suffixes = {suffix.lower() for suffix in allowed_suffixes}
        self._empty_message = ""
        self._empty_hint = ""
        self.setAcceptDrops(True)
        self.setSelectionMode(QListWidget.SelectionMode.ExtendedSelection)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        width = max(1, self.viewport().width() - 16)
        for index in range(self.count()):
            item = self.item(index)
            size = item.sizeHint()
            if size.width() != width:
                size.setWidth(width)
                item.setSizeHint(size)

    def set_empty_state(self, message: str, hint: str = "") -> None:
        self._empty_message = message
        self._empty_hint = hint
        self.viewport().update()

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:  # noqa: N802
        if not self.can_drop():
            event.ignore()
            return
        accept_file_drop(event, self.allowed_suffixes)

    def dragMoveEvent(self, event: QDragMoveEvent) -> None:  # noqa: N802
        self.dragEnterEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:  # noqa: N802
        if not self.can_drop():
            event.ignore()
            return
        paths = accept_file_drop(event, self.allowed_suffixes)
        if paths:
            self.filesDropped.emit(paths)

    def keyPressEvent(self, event: QKeyEvent) -> None:  # noqa: N802
        if event.key() in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace):
            self.deletePressed.emit()
            return
        super().keyPressEvent(event)

    def paintEvent(self, event) -> None:  # noqa: N802, ANN001
        super().paintEvent(event)
        if self.count() != 0 or not self._empty_message:
            return
        paint_empty_queue(self.viewport(), self._empty_message, self._empty_hint)


class ElidedLabel(QLabel):
    """Label that preserves the full text while middle-eliding to fit its width."""

    def __init__(self, text: str = "", parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.setTextFormat(Qt.PlainText)
        self.full_text = text
        QLabel.setText(self, text)

    def setText(self, text: str) -> None:  # noqa: N802
        self.set_full_text(text)

    def set_full_text(self, text: str) -> None:
        self.full_text = text
        self.update_elide()

    def resizeEvent(self, event) -> None:  # noqa: N802, ANN001
        super().resizeEvent(event)
        self.update_elide()

    def update_elide(self) -> None:
        width = self.contentsRect().width()
        if width <= 0 or not self.isVisible():
            QLabel.setText(self, self.full_text)
            return
        QLabel.setText(
            self,
            self.fontMetrics().elidedText(
                self.full_text, Qt.TextElideMode.ElideMiddle, width
            ),
        )

    def showEvent(self, event) -> None:  # noqa: N802
        super().showEvent(event)
        self.update_elide()


class CleanDoubleSpinBox(QDoubleSpinBox):
    """Double spin box with crisp theme-aware up/down chevrons."""

    def paintEvent(self, event) -> None:  # noqa: N802, ANN001
        super().paintEvent(event)
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        color = semantic_color("textMuted" if self.isEnabled() else "disabledText")
        pen = QPen(color, 1.5)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        painter.setPen(pen)
        center_x = self.width() - 11
        upper_y = self.height() // 2 - 6
        lower_y = self.height() // 2 + 7
        painter.drawLine(center_x - 3, upper_y + 2, center_x, upper_y - 1)
        painter.drawLine(center_x, upper_y - 1, center_x + 3, upper_y + 2)
        painter.drawLine(center_x - 3, lower_y - 2, center_x, lower_y + 1)
        painter.drawLine(center_x, lower_y + 1, center_x + 3, lower_y - 2)


class SemanticStatusDelegate(QStyledItemDelegate):
    """Render a status column using a live semantic palette role stored on the item."""

    def __init__(
        self,
        parent: QWidget | None = None,
        *,
        column: int = 5,
        role: int = int(Qt.ItemDataRole.UserRole) + 10,
    ) -> None:
        super().__init__(parent)
        self._column = column
        self._role = role

    def paint(self, painter, option, index):  # noqa: N802
        if index.column() == self._column and not (
            option.state & QStyle.State.State_Selected
        ):
            token = index.data(self._role)
            if isinstance(token, str) and token:
                opt = option.__class__(option)
                opt.palette.setColor(opt.palette.ColorRole.Text, semantic_color(token))
                super().paint(painter, opt, index)
                return
        super().paint(painter, option, index)
