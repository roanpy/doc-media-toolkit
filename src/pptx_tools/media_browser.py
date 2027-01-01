"""Shared library views. The tree remains the sole source of rows and commands."""

from __future__ import annotations

from collections import OrderedDict
from pathlib import Path

from PySide6.QtCore import Qt, QSize, QEvent, QThreadPool, Signal, QRect, QSignalBlocker
from PySide6.QtGui import QImage, QImageReader, QPixmap, QPen
from PySide6.QtWidgets import (
    QWidget,
    QVBoxLayout,
    QHBoxLayout,
    QPushButton,
    QButtonGroup,
    QListView,
    QStyledItemDelegate,
    QStyle,
    QStyleOptionViewItem,
    QSlider,
    QSizePolicy,
    QAbstractItemView,
)
from pptx_output_watermark.ffmpeg_runtime import ensure_binary
from pptx_output_watermark.process_utils import hidden_console_kwargs, run_process
from pptx_tools.appearance import semantic_color
from pptx_tools.manager_i18n import tr
from pptx_tools.preferences import toolkit_settings

COVER_ROLE = int(Qt.ItemDataRole.UserRole) + 4
CAPTION_ROLE = COVER_ROLE + 1
MAX_EDGE = 384


def read_cover(root: str, relative: str, seconds: float | None) -> QImage:
    """Decode one bounded frame off the GUI thread, without writing to the library."""
    try:
        base = Path(root).resolve(strict=True)
        path = (base / relative).resolve(strict=True)
        if not path.is_relative_to(base) or not path.is_file():
            return QImage()
        if seconds is not None:
            result = run_process(
                [
                    ensure_binary("ffmpeg"),
                    "-nostdin",
                    "-v",
                    "error",
                    "-threads",
                    "1",
                    "-protocol_whitelist",
                    "file",
                    "-ss",
                    str(max(0.0, seconds / 2)),
                    "-i",
                    str(path),
                    "-frames:v",
                    "1",
                    "-an",
                    "-sn",
                    "-vf",
                    f"scale={MAX_EDGE}:{MAX_EDGE}:force_original_aspect_ratio=decrease",
                    "-f",
                    "image2pipe",
                    "-c:v",
                    "mjpeg",
                    "pipe:1",
                ],
                timeout=8,
                capture_output=True,
                check=True,
                **hidden_console_kwargs(),
            )
            return QImage.fromData(result.stdout)
        reader = QImageReader(str(path))
        reader.setAutoTransform(True)
        size = reader.size()
        if not size.isValid() or size.width() * size.height() > 90_000_000:
            return QImage()
        if max(size.width(), size.height()) > MAX_EDGE:
            reader.setScaledSize(size.scaled(MAX_EDGE, MAX_EDGE, Qt.KeepAspectRatio))
        return reader.read()
    except Exception:
        return QImage()


def paint_cover(painter, rect, pixmap):
    painter.fillRect(rect, semantic_color("canvas"))
    if pixmap is None:
        return
    if pixmap.isNull():
        painter.setPen(semantic_color("textSecondary"))
        painter.drawText(
            rect, Qt.AlignCenter, "—" if rect.width() < 100 else tr("暂无预览")
        )
        return
    target = QRect(
        rect.topLeft(), pixmap.size().scaled(rect.size(), Qt.KeepAspectRatio)
    )
    target.moveCenter(rect.center())
    painter.setRenderHint(painter.RenderHint.SmoothPixmapTransform)
    painter.drawPixmap(target, pixmap)


class NameDelegate(QStyledItemDelegate):
    def __init__(self, browser):
        super().__init__(browser)
        self.browser = browser

    def sizeHint(self, option, index):
        size = super().sizeHint(option, index)
        if not self.browser.compact:
            size.setHeight(max(50, size.height()))
        return size

    def paint(self, painter, option, index):
        if self.browser.compact or index.parent().isValid():
            return super().paint(painter, option, index)
        opt = QStyleOptionViewItem(option)
        rect = opt.rect.adjusted(4, 5, 0, -5)
        rect.setWidth(min(70 if self.browser.video else 50, rect.width() // 3))
        opt.rect.setLeft(rect.right() + 6)
        super().paint(painter, opt, index)
        painter.save()
        paint_cover(painter, rect, self.browser.cover(index))
        painter.restore()


class Tiles(QStyledItemDelegate):
    def __init__(self, browser):
        super().__init__(browser)
        self.browser = browser

    def sizeHint(self, option, index):
        return self.browser.tiles.gridSize()

    def paint(self, painter, option, index):
        painter.save()
        rect = option.rect.adjusted(4, 4, -4, -4)
        selected = bool(option.state & QStyle.State_Selected)
        if selected or option.state & QStyle.State_MouseOver:
            painter.fillRect(
                rect, semantic_color("selection" if selected else "surfaceHover")
            )
        if option.state & QStyle.State_HasFocus:
            painter.setPen(QPen(semantic_color("focus"), 2))
            painter.drawRect(rect.adjusted(1, 1, -1, -1))
        gallery = self.browser.mode == "gallery"
        frame = rect.adjusted(5, 5, -5, -5 if gallery else -49)
        paint_cover(painter, frame, self.browser.cover(index))
        if not gallery:
            if self.browser.video:
                duration = index.siblingAtColumn(2).data() or ""
                badge = QRect(
                    0, 0, option.fontMetrics.horizontalAdvance(duration) + 10, 19
                )
                badge.moveBottomRight(frame.bottomRight())
                painter.fillRect(badge, Qt.black)
                painter.setPen(Qt.white)
                painter.drawText(badge, Qt.AlignCenter, duration)
            for line, text in enumerate((index.data(), index.data(CAPTION_ROLE))):
                painter.setPen(
                    Qt.white
                    if selected
                    else semantic_color("textMuted" if line else "textPrimary")
                )
                font = option.font
                font.setBold(not line)
                painter.setFont(font)
                label = QRect(
                    frame.left(), frame.bottom() + 4 + line * 20, frame.width(), 20
                )
                painter.drawText(
                    label,
                    Qt.AlignLeft | Qt.AlignVCenter,
                    painter.fontMetrics().elidedText(
                        str(text or ""), Qt.ElideRight, label.width()
                    ),
                )
        painter.restore()


class MediaBrowser(QWidget):
    loaded = Signal(object, QImage)
    modeChanged = Signal(str)
    previewRequested = Signal()

    def __init__(self, tree, *, video=False):
        super().__init__()
        self.tree = tree
        self.video = video
        self.settings = toolkit_settings()
        self.key = ("video" if video else "image") + "_library/view"
        self.cache = OrderedDict()
        self.pending = set()
        self.generation = 0
        self.loaded.connect(self._received, Qt.QueuedConnection)
        self.compact = False
        self.mode = ""
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Ignored)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(4)
        bar = QHBoxLayout()
        bar.setSpacing(2)
        self.buttons = {}
        group = QButtonGroup(self)
        for name, label in (
            ("grid", tr("网格")),
            ("list", tr("列表")),
            ("gallery", tr("画廊")),
        ):
            button = QPushButton(label)
            button.setObjectName("browserMode")
            button.setCheckable(True)
            button.setToolTip(label)
            button.clicked.connect(lambda checked=False, m=name: self.switch(m))
            group.addButton(button)
            bar.addWidget(button)
            self.buttons[name] = button
        bar.addStretch()
        self.columns = QPushButton(tr("详细列"))
        self.columns.setObjectName("browserMode")
        self.columns.setCheckable(True)
        self.columns.toggled.connect(self._columns)
        bar.addWidget(self.columns)
        self.density = QPushButton(tr("紧凑"))
        self.density.setObjectName("browserMode")
        self.density.setCheckable(True)
        self.density.toggled.connect(self._compact)
        bar.addWidget(self.density)
        self.zoom = QSlider(Qt.Horizontal)
        self.zoom.setRange(1, 5)
        self.zoom.setValue(3)
        self.zoom.setAccessibleName(tr("缩略图大小"))
        self.zoom.setToolTip(tr("缩略图大小"))
        self.zoom.setMaximumWidth(104)
        self.zoom.valueChanged.connect(self._resize_tiles)
        bar.addWidget(self.zoom)
        layout.addLayout(bar)
        self.stage = QVBoxLayout()
        self.stage.setContentsMargins(0, 0, 0, 0)
        layout.addLayout(self.stage)
        self.list_panel = QWidget()
        table = QVBoxLayout(self.list_panel)
        table.setContentsMargins(0, 0, 0, 0)
        table.addWidget(tree)
        layout.addWidget(self.list_panel, 1)
        self.tiles = QListView()
        self.tiles.setObjectName("assetTiles")
        self.tiles.setModel(tree.model())
        self.tiles.setViewMode(QListView.IconMode)
        self.tiles.setMovement(QListView.Static)
        self.tiles.setResizeMode(QListView.Adjust)
        self.tiles.setUniformItemSizes(True)
        self.tiles.setMouseTracking(True)
        self.tiles.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.tiles.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.tiles.setItemDelegate(Tiles(self))
        self.tiles.setAccessibleName(tr("媒体浏览"))
        self.tiles.selectionModel().currentChanged.connect(self._select)
        self.tiles.doubleClicked.connect(lambda _: self.previewRequested.emit())
        layout.addWidget(self.tiles, 1)
        tree.setItemDelegateForColumn(0, NameDelegate(self))
        tree.installEventFilter(self)
        self.tiles.installEventFilter(self)
        tree.model().modelReset.connect(self._reset)
        tree.currentItemChanged.connect(self._sync_selection)
        default = "list" if video else "grid"
        initial = self.settings.value(self.key, default, str)
        self.switch(initial if initial in self.buttons else default, save=False)
        self._columns()
        self.setVisible(False)

    def _reset(self):
        self.generation += 1
        self.cache.clear()
        self.hide()

    def cover(self, index):
        descriptor = index.data(COVER_ROLE)
        if not descriptor:
            return None
        key = (self.generation, *descriptor)
        if key in self.cache:
            self.cache.move_to_end(key)
            return self.cache[key]
        # Backpressure: a finished decode repaints only the visible viewport.
        if key not in self.pending and len(self.pending) < (2 if self.video else 4):
            self.pending.add(key)

            def decode():
                image = read_cover(*descriptor)
                try:
                    self.loaded.emit(key, image)
                except RuntimeError:
                    pass  # The library window has already been destroyed.

            QThreadPool.globalInstance().start(decode)
        return None

    def _received(self, key, image):
        self.pending.discard(key)
        if key[0] == self.generation:
            self.cache[key] = QPixmap.fromImage(image)
            # Keep at least one viewport even on large monitors to prevent
            # visible tiles continuously evicting and reloading one another.
            size = self.tiles.gridSize()
            capacity = max(
                96,
                (self.width() // size.width() + 2)
                * (self.height() // size.height() + 2),
            )
            while len(self.cache) > capacity:
                self.cache.popitem(last=False)
        (self.tree if self.mode == "list" else self.tiles).viewport().update()

    def _compact(self, checked):
        self.compact = checked
        self.tree.doItemsLayout()
        self.tree.viewport().update()

    def _columns(self, *_):
        narrow = self.width() < 690
        optional = (3, 4, 6) if self.video else (3, 4, 5, 6)
        for col in range(1, self.tree.columnCount()):
            secondary = (
                col in optional
                or (col == 1 and narrow)
                or (self.video and col == 5 and self.width() < 600)
            )
            hide = not self.columns.isChecked() and secondary
            if self.tree.isColumnHidden(col) != hide:
                self.tree.setColumnHidden(col, hide)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._columns()

    def _resize_tiles(self):
        gallery = self.mode == "gallery"
        w = 112 if gallery else 132 + self.zoom.value() * 32
        h = 80 if gallery else int(w * (0.56 if self.video else 0.72)) + 56
        self.tiles.setGridSize(QSize(w, h))
        self.tiles.setWrapping(not gallery)
        self.tiles.setMaximumHeight(102 if gallery else 16777215)
        self.tiles.setMinimumHeight(80 if gallery else 0)
        self._sync_selection()

    def switch(self, mode, *, save=True):
        if self.mode == mode:
            return
        self.mode = mode
        self.buttons[mode].setChecked(True)
        self.list_panel.setVisible(mode == "list")
        self.tiles.setVisible(mode != "list")
        self.density.setVisible(mode == "list")
        self.columns.setVisible(mode == "list")
        self.zoom.setVisible(mode == "grid")
        self._resize_tiles()
        self.modeChanged.emit(mode)
        if mode == "gallery":
            self._ensure_gallery_selection()
        if save:
            self.settings.setValue(self.key, mode)
            view = self.tree if mode == "list" else self.tiles
            view.setFocus()
            if view.currentIndex().isValid():
                view.scrollTo(view.currentIndex())

    def sync_filter(self, visible):
        self.setVisible(visible)
        if not visible:
            return
        for row in range(self.tree.topLevelItemCount()):
            hidden = self.tree.topLevelItem(row).isHidden()
            if self.tiles.isRowHidden(row) != hidden:
                self.tiles.setRowHidden(row, hidden)
        self._sync_selection()
        self._ensure_gallery_selection()

    def _ensure_gallery_selection(self):
        if self.mode == "gallery" and self.tree.currentItem() is None:
            for row in range(self.tree.topLevelItemCount()):
                item = self.tree.topLevelItem(row)
                if not item.isHidden():
                    self.tree.setCurrentItem(item)
                    break

    def _sync_selection(self, *_):
        index = self.tree.currentIndex()
        if index.parent().isValid():
            index = index.parent()
        elif index.isValid():
            index = index.siblingAtColumn(0)
        with QSignalBlocker(self.tiles.selectionModel()):
            self.tiles.setCurrentIndex(index)
        if index.isValid() and self.mode != "list":
            self.tiles.scrollTo(index)

    def _select(self, index, previous):
        if (
            index.isValid()
            and self.mode != "list"
            and not self.tiles.isRowHidden(index.row())
        ):
            self.tree.setCurrentIndex(index)

    def eventFilter(self, watched, event):
        if (
            event.type() == QEvent.KeyPress
            and event.key() == Qt.Key_Space
            and self.tree.currentItem()
        ):
            if not event.isAutoRepeat():
                self.previewRequested.emit()
            return True
        return super().eventFilter(watched, event)

    def place_preview(self, drawer_layout, *widgets):
        gallery = self.mode == "gallery"
        for position, widget in enumerate(widgets, 1):
            hidden = widget.isHidden()
            if gallery:
                self.stage.addWidget(widget, 1 if position == 1 else 0)
            else:
                drawer_layout.insertWidget(position, widget, 1 if position == 1 else 0)
            widget.setVisible(position == 1 or not hidden)
        self.layout().setStretch(1, 1 if gallery else 0)
        self.layout().setStretch(3, 0 if gallery else 1)
