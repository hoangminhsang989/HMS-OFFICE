"""Shared Office21 frameless caption buttons, drag/maximize controller & Win32 edge resize."""

from __future__ import annotations

import ctypes
import ctypes.wintypes as wt
import sys
from typing import Callable

from PySide6.QtCore import QEvent, QObject, QPoint, QSize, Qt, Signal
from PySide6.QtGui import QColor, QIcon, QMouseEvent, QPainter, QPen, QPixmap
from PySide6.QtWidgets import QApplication, QHBoxLayout, QToolButton, QWidget


def make_caption_icon(kind: str, color: str, *, size: int = 12) -> QIcon:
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
            y = int(round(size * 0.52))
            p.drawLine(2, y, size - 2, y)
        elif kind == "max":
            p.drawRect(2, 2, size - 5, size - 5)
        elif kind == "restore":
            p.drawLine(4, 2, size - 2, 2)
            p.drawLine(size - 2, 2, size - 2, size - 5)
            p.drawRect(2, 4, size - 6, size - 6)
        else:
            m = 2.2
            p.drawLine(int(round(m)), int(round(m)), int(round(size - m)), int(round(size - m)))
            p.drawLine(int(round(size - m)), int(round(m)), int(round(m)), int(round(size - m)))
        p.end()
        icon.addPixmap(pm)
    return icon


class _CloseHoverFilter(QObject):
    def __init__(self, btn: QToolButton, normal_fn: Callable[[], QIcon], hover_icon: QIcon) -> None:
        super().__init__(btn)
        self._btn = btn
        self._normal_fn = normal_fn
        self._hover_icon = hover_icon

    def eventFilter(self, obj: object, event: QEvent) -> bool:
        if obj is self._btn:
            if event.type() == QEvent.Type.Enter:
                self._btn.setIcon(self._hover_icon)
            elif event.type() in (QEvent.Type.Leave, QEvent.Type.Hide):
                self._btn.setIcon(self._normal_fn())
        return False


class WindowCaptionButtons(QWidget):
    """Office-style Minimize / Maximize-Restore / Close caption button cluster."""

    minimize_clicked = Signal()
    maximize_clicked = Signal()
    close_clicked = Signal()

    def __init__(
        self,
        parent: QWidget | None = None,
        *,
        fg_color: str = "#FFFFFF",
        hover_bg: str = "#103F8A",
        button_height: int = 32,
        button_width: int = 42,
    ) -> None:
        super().__init__(parent)
        self._fg_color = fg_color
        self._hover_bg = hover_bg
        self._maximized = False
        self._close_normal = make_caption_icon("close", fg_color)
        self._close_hover = make_caption_icon("close", "#FFFFFF")

        self.setStyleSheet("background: transparent;")
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        self.min_btn = QToolButton(self)
        self.min_btn.setToolTip("Minimize")
        self.max_btn = QToolButton(self)
        self.max_btn.setToolTip("Maximize")
        self.close_btn = QToolButton(self)
        self.close_btn.setToolTip("Close")

        for btn in (self.min_btn, self.max_btn, self.close_btn):
            btn.setFixedSize(button_width, button_height)
            btn.setIconSize(QSize(12, 12))
            btn.setAutoRaise(True)
            btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            layout.addWidget(btn)

        self._close_filter = _CloseHoverFilter(self.close_btn, lambda: self._close_normal, self._close_hover)
        self.close_btn.installEventFilter(self._close_filter)

        self.min_btn.clicked.connect(self.minimize_clicked)
        self.max_btn.clicked.connect(self.maximize_clicked)
        self.close_btn.clicked.connect(self.close_clicked)
        self.apply_colors(fg_color, hover_bg)

    def set_maximized_state(self, maximized: bool) -> None:
        self._maximized = bool(maximized)
        self.max_btn.setIcon(make_caption_icon("restore" if self._maximized else "max", self._fg_color))
        self.set_language(getattr(self, "_lang", "vi"))

    def set_language(self, lang: str) -> None:
        from hms_office.common.i18n import normalize_language, tr

        self._lang = normalize_language(lang)
        self.min_btn.setToolTip(tr("Thu nhỏ", "Minimize", "최소화", lang=self._lang))
        if self._maximized:
            self.max_btn.setToolTip(tr("Khôi phục kích thước", "Restore Down", "이전 크기로 복원", lang=self._lang))
        else:
            self.max_btn.setToolTip(tr("Phóng to", "Maximize", "최대화", lang=self._lang))
        self.close_btn.setToolTip(tr("Đóng", "Close", "닫기", lang=self._lang))

    def apply_colors(self, fg_color: str, hover_bg: str) -> None:
        self._fg_color = fg_color
        self._hover_bg = hover_bg
        self._close_normal = make_caption_icon("close", fg_color)
        std_css = (
            f"QToolButton {{ border: none; background: transparent; color: {fg_color}; border-radius: 0px; }}"
            f"QToolButton:hover {{ background: {hover_bg}; }}"
        )
        close_css = (
            f"QToolButton {{ border: none; background: transparent; color: {fg_color}; border-radius: 0px; }}"
            "QToolButton:hover { background: #E81123; color: #FFFFFF; }"
        )
        self.min_btn.setStyleSheet(std_css)
        self.max_btn.setStyleSheet(std_css)
        self.close_btn.setStyleSheet(close_css)
        self.min_btn.setIcon(make_caption_icon("min", fg_color))
        self.max_btn.setIcon(make_caption_icon("restore" if self._maximized else "max", fg_color))
        self.close_btn.setIcon(self._close_normal)


class TitleBarDragController(QObject):
    """Enable native drag-move and double-click maximize on custom frameless headers."""

    def __init__(self, target: QWidget, window: QWidget) -> None:
        super().__init__(target)
        self._target = target
        self._win = window
        self._drag_offset: QPoint | None = None
        target.installEventFilter(self)

    def eventFilter(self, obj: object, event: QEvent) -> bool:
        if obj is not self._target or not isinstance(event, QMouseEvent):
            return False
        if event.type() == QEvent.Type.MouseButtonDblClick and event.button() == Qt.MouseButton.LeftButton:
            if not self._on_child_control(event.pos()):
                toggle = getattr(self._win, "toggle_maximize_restore", None)
                if callable(toggle):
                    toggle()
                else:
                    self._win.showNormal() if self._win.isMaximized() else self._win.showMaximized()
                return True
        elif event.type() == QEvent.Type.MouseButtonPress and event.button() == Qt.MouseButton.LeftButton:
            if not self._on_child_control(event.pos()):
                handle = self._win.windowHandle()
                if handle is not None and handle.startSystemMove():
                    return True
                self._drag_offset = event.globalPosition().toPoint() - self._win.frameGeometry().topLeft()
                return True
        elif event.type() == QEvent.Type.MouseMove and self._drag_offset is not None:
            if event.buttons() & Qt.MouseButton.LeftButton:
                self._win.move(event.globalPosition().toPoint() - self._drag_offset)
                return True
        elif event.type() == QEvent.Type.MouseButtonRelease:
            self._drag_offset = None
        return False

    def _on_child_control(self, pos: QPoint) -> bool:
        child = self._target.childAt(pos)
        while child is not None and child is not self._target:
            if child.inherits("QAbstractButton") or child.inherits("QLineEdit") or child.inherits("QComboBox"):
                return True
            child = child.parentWidget()
        return False


def handle_win32_nchittest(window: QWidget, msg_ptr: int, border: int = 5) -> tuple[bool, int]:
    """Return ``(handled, HT_CODE)`` for Win32 edge resize on frameless windows."""
    if sys.platform != "win32" or window.isMaximized():
        return False, 0
    msg = wt.MSG.from_address(int(msg_ptr))
    if msg.message != 0x0084:  # WM_NCHITTEST
        return False, 0
    x = ctypes.c_short(msg.lParam & 0xFFFF).value
    y = ctypes.c_short((msg.lParam >> 16) & 0xFFFF).value
    rect = window.frameGeometry()
    gx, gy, gw, gh = rect.x(), rect.y(), rect.width(), rect.height()
    # Map logical window rect using screen DPR if applicable
    scr = window.screen() or QApplication.primaryScreen()
    dpr = scr.devicePixelRatio() if scr else 1.0
    lx = int(x / dpr)
    ly = int(y / dpr)
    left = abs(lx - gx) <= border
    right = abs(lx - (gx + gw)) <= border
    top = abs(ly - gy) <= border
    bottom = abs(ly - (gy + gh)) <= border
    if top and left:
        return True, 13
    if top and right:
        return True, 14
    if bottom and left:
        return True, 16
    if bottom and right:
        return True, 17
    if left:
        return True, 10
    if right:
        return True, 11
    if top:
        return True, 12
    if bottom:
        return True, 15
    return False, 0
