"""Keeps a window from being changed while it is read-only or somebody else has the turn to write."""

from __future__ import annotations

import re
from typing import TYPE_CHECKING

import shiboken6
from PySide6.QtCore import QEvent, QObject, Qt
from PySide6.QtGui import QAction, QKeyEvent, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QAbstractButton,
    QAbstractItemView,
    QAbstractSlider,
    QAbstractSpinBox,
    QApplication,
    QComboBox,
    QLineEdit,
    QPlainTextEdit,
    QScrollBar,
    QTabBar,
    QTextEdit,
    QWidget,
)

if TYPE_CHECKING:
    from hms_office.common.base_window import OfficeAppMainWindow

_E = QEvent.Type
_KEYS = frozenset({_E.KeyPress, _E.InputMethod})
_MOUSE = frozenset({_E.MouseButtonPress, _E.MouseButtonDblClick, _E.TabletPress, _E.TouchBegin})
_DROPS = frozenset({_E.DragEnter, _E.DragMove, _E.Drop})
_WATCHED = _KEYS | _MOUSE | _DROPS | {_E.Shortcut, _E.ContextMenu, _E.Wheel}

_TEXT = (QTextEdit, QPlainTextEdit, QLineEdit)
_CONTROLS = (QAbstractButton, QComboBox, QAbstractSpinBox, QAbstractSlider)

_READING_KEYS = frozenset(
    {
        Qt.Key.Key_Left, Qt.Key.Key_Right, Qt.Key.Key_Up, Qt.Key.Key_Down, Qt.Key.Key_Home, Qt.Key.Key_End,
        Qt.Key.Key_PageUp, Qt.Key.Key_PageDown, Qt.Key.Key_Escape, Qt.Key.Key_Tab, Qt.Key.Key_Backtab,
        Qt.Key.Key_Shift, Qt.Key.Key_Control, Qt.Key.Key_Alt, Qt.Key.Key_Meta, Qt.Key.Key_CapsLock, Qt.Key.Key_NumLock,
    }
)  # fmt: skip
# Shortcuts the apps add for looking and searching; those of the shared window (save, print, zoom...) always work
_READING_SHORTCUTS = frozenset({"Ctrl+F", "Ctrl+G", "Ctrl+C", "Ctrl+A", "F5", "Shift+F5", "F11", "Esc", "PgUp", "PgDown"})
# Ribbon commands that do not change the document, by the part after the dot
_READING_COMMANDS = re.compile(
    r"save|save_as|open|new|print|copy|find|goto_page|word_count|lan_share|preflight|show_marks|page_stats|full_page|find_tags"
    r"|zoom_\w+|clear_filter|sort_\w+|documenter|integrity|refresh|read_mode|print_layout|web_layout|guides|toggle_(nav|ruler|comments|notes|grid)|export_\w+|play_\w+|view_\w+"
)
# Search boxes and the like inside the document area
_READING_WIDGETS = (
    "find_in", "_find_prev_btn", "_find_next_btn", "find_case_chk", "_find_close_btn", "_read_mode_exit_btn",
    "search_in", "tags_unchecked_chk", "tags_filter_cb", "_tags_refresh_btn",
)  # fmt: skip


class InputLock(QObject):
    """Looks at every key, click and drop on its way to the window, whatever kind of editor the app has.

    Reading goes on: scrolling, selecting and copying text, choosing pages in a list, searching, saving a copy.
    A widget that only looks can say so with ``setProperty("usable_read_only", True)``.
    """

    def __init__(self, window: OfficeAppMainWindow) -> None:
        super().__init__(window)
        self._window = window
        self._engaged = False

    @property
    def engaged(self) -> bool:
        return self._engaged

    def set_engaged(self, engaged: bool) -> None:
        if engaged == self._engaged:
            return
        self._engaged = engaged
        app = QApplication.instance()
        if app is None:
            return
        if engaged:
            app.installEventFilter(self)
        else:
            app.removeEventFilter(self)

    def allows_command(self, cmd_id: str) -> bool:
        return not self._engaged or _READING_COMMANDS.fullmatch(cmd_id.rpartition(".")[2]) is not None

    def eventFilter(self, obj: QObject, event: QEvent) -> bool:
        kind = event.type()
        if kind not in _WATCHED or not self._engaged or not shiboken6.isValid(self._window):
            return False
        if kind == _E.Shortcut:
            blocked = self._blocks_shortcut(obj)
        elif isinstance(obj, QWidget) and obj.window() is self._window:
            blocked = self._blocks(obj, event)
        else:
            blocked = False
        if blocked:
            if kind in _DROPS:
                event.ignore()
            elif kind != _E.Wheel:
                self._window.explain_input_lock()
        return blocked

    def _blocks_shortcut(self, obj: QObject) -> bool:
        if isinstance(obj, QAbstractButton):
            return obj.window() is self._window and self._window.content_host.isAncestorOf(obj)
        if not isinstance(obj, (QShortcut, QAction)):
            return False
        owner = obj.parent()
        while owner is not None and owner is not self._window:
            owner = owner.parent()
        if owner is None or obj in self._window.shared_shortcuts:
            return False
        key = obj.key() if isinstance(obj, QShortcut) else obj.shortcut()
        return key.toString() not in _READING_SHORTCUTS

    def _blocks(self, widget: QWidget, event: QEvent) -> bool:
        window, kind = self._window, event.type()
        if window.ribbon.isAncestorOf(widget):
            return kind not in _DROPS and self._blocks_ribbon(widget)
        if not window.content_host.isAncestorOf(widget):
            return False
        if self._only_looks(widget):
            return False
        if kind in _DROPS or kind == _E.ContextMenu:
            return True
        # Text, lists and scroll areas get the mouse through a "viewport" inside them
        owner = widget
        parent = widget.parentWidget()
        if parent is not None and isinstance(parent, (QTextEdit, QPlainTextEdit, QAbstractItemView)):
            owner = parent
        inside = parent is not None and isinstance(parent, (QAbstractSpinBox, QComboBox))
        if kind == _E.InputMethod:
            return True
        if kind == _E.KeyPress:
            if event.key() == Qt.Key.Key_Tab and isinstance(owner, (QTextEdit, QPlainTextEdit)) and not owner.tabChangesFocus():
                return True  # it would be typed
            return not self._reads(event, isinstance(owner, (*_TEXT, QAbstractItemView, QTabBar)) and not inside)
        if inside or (isinstance(owner, _CONTROLS) and not isinstance(owner, QScrollBar)):
            return True
        if kind == _E.Wheel:
            return False
        if isinstance(owner, QAbstractItemView):
            if kind == _E.MouseButtonDblClick:
                return True
            index = owner.indexAt(event.position().toPoint()) if kind == _E.MouseButtonPress else None
            return index is not None and index.isValid() and bool(index.flags() & Qt.ItemFlag.ItemIsUserCheckable) and index.data(Qt.ItemDataRole.CheckStateRole) is not None
        if isinstance(owner, _TEXT):
            return False
        # Drawing areas and frames of the apps' own; those of Qt are only containers
        return not type(owner).__module__.startswith("PySide6")

    @staticmethod
    def _reads(event: QEvent, moves_a_cursor: bool) -> bool:
        assert isinstance(event, QKeyEvent)
        if event.matches(QKeySequence.StandardKey.Copy) or event.matches(QKeySequence.StandardKey.SelectAll):
            return moves_a_cursor
        if event.key() == Qt.Key.Key_Escape or event.key() in (Qt.Key.Key_Shift, Qt.Key.Key_Control, Qt.Key.Key_Alt):
            return True
        return moves_a_cursor and event.key() in _READING_KEYS

    def _only_looks(self, widget: QWidget) -> bool:
        allowed = [getattr(self._window, name, None) for name in _READING_WIDGETS]
        w: QWidget | None = widget
        while w is not None and w is not self._window.content_host:
            if w.property("usable_read_only") or any(w is a for a in allowed):
                return True
            w = w.parentWidget()
        return False

    def _blocks_ribbon(self, widget: QWidget) -> bool:
        ribbon = self._window.ribbon
        if not (ribbon.body_stack.isAncestorOf(widget) or any(widget is b for b, _cmd in ribbon.qat_buttons())):
            return False
        w: QWidget | None = widget
        while w is not None and w is not ribbon.body_stack and w is not ribbon:
            if w.property("cmd_id"):
                return not self.allows_command(str(w.property("cmd_id")))
            if isinstance(w, (*_CONTROLS, *_TEXT)):
                return not isinstance(w, QScrollBar)
            w = w.parentWidget()
        return False
