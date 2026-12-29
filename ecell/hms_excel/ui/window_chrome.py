"""Shared Office-style frameless window caption controls, drag filter, and Win32 resize helper."""

from __future__ import annotations

import ctypes
import ctypes.wintypes as wt
import sys
from typing import Callable

from PySide6.QtCore import QEvent, QObject, QPoint, QRect, QSize, Qt, Signal
from PySide6.QtGui import QColor, QCursor, QIcon, QMouseEvent, QPainter, QPen, QPixmap
from PySide6.QtWidgets import QApplication, QHBoxLayout, QPushButton, QToolButton, QWidget


def make_caption_icon(kind: str, color: str, *, size: int = 12) -> QIcon:
    """Render a crisp 1x/2x HiDPI hairline caption glyph (``min``, ``max``, ``restore``, ``close``)."""
    icon = QIcon()
    fg = QColor(color)
    for dpr in (1, 2):
        pm = QPixmap(size * dpr, size * dpr)
        pm.setDevicePixelRatio(float(dpr))
        pm.fill(Qt.GlobalColor.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, kind == "close")
        pen = QPen(fg, 1.15)
        pen.setCapStyle(Qt.PenCapStyle.FlatCap)
        p.setPen(pen)
        p.setBrush(Qt.BrushStyle.NoBrush)
        if kind == "min":
            y = size * 0.52
            p.drawLine(2, int(round(y)), size - 2, int(round(y)))
        elif kind == "max":
            p.drawRect(2, 2, size - 5, size - 5)
        elif kind == "restore":
            # Back offset top-right square + front bottom-left square
            p.drawLine(4, 2, size - 2, 2)
            p.drawLine(size - 2, 2, size - 2, size - 5)
            p.drawRect(2, 4, size - 6, size - 6)
        else:  # "close"
            m = 2.2
            p.drawLine(int(round(m)), int(round(m)), int(round(size - m)), int(round(size - m)))
            p.drawLine(int(round(size - m)), int(round(m)), int(round(m)), int(round(size - m)))
        p.end()
        icon.addPixmap(pm)
    return icon


class _CloseHoverFilter(QObject):
    """Ensure the close button displays a crisp white ``×`` over the red hover highlight."""

    def __init__(self, btn: QToolButton, normal_icon: Callable[[], QIcon], hover_icon: QIcon) -> None:
        super().__init__(btn)
        self._btn = btn
        self._normal_icon = normal_icon
        self._hover_icon = hover_icon

    def eventFilter(self, obj: object, event: QEvent) -> bool:
        if obj is self._btn:
            if event.type() == QEvent.Type.Enter:
                self._btn.setIcon(self._hover_icon)
            elif event.type() in (QEvent.Type.Leave, QEvent.Type.Hide):
                self._btn.setIcon(self._normal_icon())
        return False


class WindowCaptionButtons(QWidget):
    """Office-style ``Minimize``, ``Maximize/Restore``, and ``Close`` window button cluster."""

    minimize_clicked = Signal()
    maximize_clicked = Signal()
    close_clicked = Signal()

    def __init__(
        self,
        parent: QWidget | None = None,
        *,
        fg_color: str = "#FFFFFF",
        hover_bg: str = "#065F44",
        button_height: int = 32,
        button_width: int = 42,
    ) -> None:
        super().__init__(parent)
        self._fg_color = fg_color
        self._hover_bg = hover_bg
        self._maximized = False
        self._close_normal_icon = make_caption_icon("close", fg_color)
        self._close_hover_icon = make_caption_icon("close", "#FFFFFF")

        self.setStyleSheet("background: transparent;")
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        self.min_btn = QToolButton(self)
        self.min_btn.setObjectName("caption_min_btn")
        self.min_btn.setToolTip("Minimize")

        self.max_btn = QToolButton(self)
        self.max_btn.setObjectName("caption_max_btn")
        self.max_btn.setToolTip("Maximize")

        self.close_btn = QToolButton(self)
        self.close_btn.setObjectName("caption_close_btn")
        self.close_btn.setToolTip("Close")

        for btn in (self.min_btn, self.max_btn, self.close_btn):
            btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            btn.setFixedSize(button_width, button_height)
            btn.setIconSize(QSize(12, 12))
            layout.addWidget(btn)

        self.min_btn.clicked.connect(self.minimize_clicked.emit)
        self.max_btn.clicked.connect(self.maximize_clicked.emit)
        self.close_btn.clicked.connect(self.close_clicked.emit)

        self._close_hover_filter = _CloseHoverFilter(
            self.close_btn, lambda: self._close_normal_icon, self._close_hover_icon
        )
        self.close_btn.installEventFilter(self._close_hover_filter)
        self.apply_colors(fg_color, hover_bg)

    def set_maximized(self, maximized: bool) -> None:
        self._maximized = bool(maximized)
        self.max_btn.setIcon(
            make_caption_icon("restore" if self._maximized else "max", self._fg_color)
        )
        self.max_btn.setToolTip("Restore Down" if self._maximized else "Maximize")

    def apply_colors(self, fg_color: str, hover_bg: str) -> None:
        self._fg_color = fg_color
        self._hover_bg = hover_bg
        std_qss = (
            "QToolButton { background: transparent; border: none; border-radius: 0px; padding: 0px; }"
            f"QToolButton:hover {{ background-color: {hover_bg}; }}"
        )
        close_qss = (
            "QToolButton { background: transparent; border: none; border-radius: 0px; padding: 0px; }"
            "QToolButton:hover { background-color: #E81123; }"
        )
        self.min_btn.setStyleSheet(std_qss)
        self.max_btn.setStyleSheet(std_qss)
        self.close_btn.setStyleSheet(close_qss)
        self.min_btn.setIcon(make_caption_icon("min", fg_color))
        self.max_btn.setIcon(
            make_caption_icon("restore" if self._maximized else "max", fg_color)
        )
        self._close_normal_icon = make_caption_icon("close", fg_color)
        self.close_btn.setIcon(self._close_normal_icon)


class TitleBarDragController(QObject):
    """Enable native drag-to-move and double-click maximize/restore on custom title bars."""

    def __init__(
        self,
        owner: QObject,
        *,
        on_double_click: Callable[[], None],
        drag_widgets: tuple[QWidget, ...] = (),
    ) -> None:
        super().__init__(owner)
        self._on_double_click = on_double_click
        self._drag_origin: QPoint | None = None
        self._win_origin: QPoint | None = None
        for w in drag_widgets:
            self.watch(w)

    def watch(self, widget: QWidget) -> None:
        widget.installEventFilter(self)

    @staticmethod
    def _is_interactive_child(widget: QWidget | None, root: QWidget) -> bool:
        cur = widget
        while cur is not None and cur is not root:
            if isinstance(cur, (QToolButton, QPushButton, WindowCaptionButtons)):
                return True
            cur = cur.parentWidget()
        return False

    def eventFilter(self, obj: object, event: QEvent) -> bool:
        if not isinstance(obj, QWidget) or not isinstance(event, QMouseEvent):
            return False
        win = obj.window()
        if win is None:
            return False
        etype = event.type()
        if etype == QEvent.Type.MouseButtonDblClick and event.button() == Qt.MouseButton.LeftButton:
            child = obj.childAt(event.position().toPoint())
            if not self._is_interactive_child(child, obj):
                self._on_double_click()
                return True
        elif etype == QEvent.Type.MouseButtonPress and event.button() == Qt.MouseButton.LeftButton:
            child = obj.childAt(event.position().toPoint())
            if not self._is_interactive_child(child, obj):
                handle = win.windowHandle()
                if handle is not None and handle.startSystemMove():
                    self._drag_origin = None
                    return True
                self._drag_origin = event.globalPosition().toPoint()
                self._win_origin = win.pos()
                return False
        elif etype == QEvent.Type.MouseMove and self._drag_origin is not None and self._win_origin is not None:
            if event.buttons() & Qt.MouseButton.LeftButton:
                delta = event.globalPosition().toPoint() - self._drag_origin
                win.move(self._win_origin + delta)
                return True
        elif etype == QEvent.Type.MouseButtonRelease:
            self._drag_origin = None
            self._win_origin = None
        return False


def handle_win32_nchittest(
    window: QWidget,
    event_type: bytes | bytearray,
    message: int,
    *,
    border_px: int = 5,
) -> tuple[bool, int]:
    """Return Win32 ``WM_NCHITTEST`` edge resize hit codes for frameless ``window``."""
    if sys.platform != "win32" or window.isMaximized() or event_type != b"windows_generic_MSG":
        return False, 0
    msg = wt.MSG.from_address(int(message))
    if msg.message != 0x0084:  # WM_NCHITTEST
        return False, 0

    local = window.mapFromGlobal(QCursor.pos())
    rect: QRect = window.rect()
    x, y = local.x(), local.y()
    w, h = rect.width(), rect.height()
    on_left = x < border_px
    on_right = x >= w - border_px
    on_top = y < border_px
    on_bottom = y >= h - border_px

    if on_top and on_left:
        return True, 13  # HTTOPLEFT
    if on_top and on_right:
        return True, 14  # HTTOPRIGHT
    if on_bottom and on_left:
        return True, 16  # HTBOTTOMLEFT
    if on_bottom and on_right:
        return True, 17  # HTBOTTOMRIGHT
    if on_left:
        return True, 10  # HTLEFT
    if on_right:
        return True, 11  # HTRIGHT
    if on_top:
        return True, 12  # HTTOP
    if on_bottom:
        return True, 15  # HTBOTTOM
    return False, 0
