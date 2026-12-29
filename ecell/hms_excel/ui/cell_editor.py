"""Inline cell editor widget overlaid on ``GridCanvas``."""

from __future__ import annotations

from typing import Callable

from PySide6.QtCore import QEvent, QRect, QStringListModel, Qt, Signal
from PySide6.QtGui import QFocusEvent, QKeyEvent, QMouseEvent, QMoveEvent, QResizeEvent, QTextCharFormat, QTextCursor
from PySide6.QtWidgets import QApplication, QCompleter, QFrame, QMenu, QPlainTextEdit, QWidget

from hms_excel.ui.formula_editing import (
    FormulaScreenTip,
    close_popup_menu,
    cycle_a1_reference_at_cursor,
    extract_function_prefix,
    load_default_function_names,
    open_paste_name_menu,
)
from hms_excel.ui import rich_text
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    EXCEL_GREEN,
    GRID_BG_COLOR,
    ThemePalette,
    get_palette,
    make_cell_font,
)


class CellEditor(QPlainTextEdit):
    """Inline spreadsheet cell editor supporting Enter/Edit modes, Alt+Enter multiline, and IME."""

    commit_requested = Signal(str, int, int)
    batch_commit_requested = Signal(str)
    array_commit_requested = Signal(str)
    cancel_requested = Signal()
    textEdited = Signal(str)
    content_size_changed = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._row = 0
        self._col = 0
        self._edit_mode = "enter"
        self._zoom = 1.0
        self._cell_font = rich_text.cell_font_run({})
        self._r1c1_mode = False
        self._point_ref_span: tuple[int, int] | None = None
        self._suppress_text_edited = False
        self._completer: QCompleter | None = None
        self._function_names: list[str] | None = None
        self._defined_name_provider: Callable[[], list[tuple[str, str]]] | None = None
        self._paste_name_menu: QMenu | None = None
        self._text_autocomplete_items: list[str] = []
        self._allow_text_autocomplete: bool = False
        self.setAttribute(Qt.WidgetAttribute.WA_InputMethodEnabled, True)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)
        self.setTabChangesFocus(False)
        self.document().setDocumentMargin(0.0)
        self.setViewportMargins(0, 0, 0, 0)
        self.screen_tip = FormulaScreenTip(self)
        self.textChanged.connect(self._on_text_changed)
        self.cursorPositionChanged.connect(self._update_screen_tip)
        self.apply_theme(get_palette())
        self.hide()

    def apply_theme(self, palette: ThemePalette | None = None) -> None:
        pal = palette if palette is not None else get_palette()
        self.setStyleSheet(
            f"CellEditor {{"
            f" background-color: {pal.grid_bg};"
            f" color: {pal.cell_text};"
            f" border: 2px solid {pal.accent};"
            f" padding: 0px 3px;"
            f"}}"
        )

    def set_defined_name_provider(
        self, provider: Callable[[], list[tuple[str, str]]] | None
    ) -> None:
        self._defined_name_provider = provider

    def set_text_autocomplete_items(self, items: list[str] | None) -> None:
        """Provide contiguous column text items for inline Excel-style AutoComplete."""
        self._text_autocomplete_items = list(items) if items else []

    def autocomplete_text_suggestion(self, prefix: str) -> str | None:
        """Return unique case-insensitive match when ``prefix`` disambiguates column text."""
        if not prefix or prefix.startswith("=") or "\n" in prefix or not self._text_autocomplete_items:
            return None
        fold = prefix.casefold()
        matches = [
            it
            for it in self._text_autocomplete_items
            if len(it) > len(prefix) and it.casefold().startswith(fold)
        ]
        if len(matches) == 1:
            return matches[0]
        return None

    def set_function_names(self, names: list[str]) -> None:
        self._function_names = sorted(set(names))
        if self._completer is not None:
            model = self._completer.model()
            if isinstance(model, QStringListModel):
                model.setStringList(self._function_names)
            else:
                self._completer.setModel(QStringListModel(self._function_names, self._completer))

    def _ensure_completer(self) -> QCompleter:
        if self._completer is None:
            if self._function_names is None:
                self._function_names = load_default_function_names()
            comp = QCompleter(self._function_names, self)
            comp.setWidget(self)
            comp.setCompletionMode(QCompleter.CompletionMode.PopupCompletion)
            comp.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
            comp.setFilterMode(Qt.MatchFlag.MatchStartsWith)
            comp.activated[str].connect(self._insert_completion)
            self._completer = comp
        return self._completer

    def completer(self) -> QCompleter:
        return self._ensure_completer()

    def autocomplete_suggestions(self, prefix_or_text: str | None = None) -> list[str]:
        if prefix_or_text is None:
            text = self.text()[: self.cursorPosition()]
        else:
            text = prefix_or_text
        prefix = extract_function_prefix(text)
        if not prefix:
            return []
        if self._function_names is None:
            self._function_names = load_default_function_names()
        return [fn for fn in self._function_names if fn.startswith(prefix)]

    def _current_prefix(self) -> str:
        before = self.text()[: self.cursorPosition()]
        if not before.lstrip().startswith("="):
            return ""
        return extract_function_prefix(before)

    def _update_completer_prefix(self, *, show_popup: bool = True) -> None:
        prefix = self._current_prefix()
        if not prefix:
            if self._completer is not None and self._completer.popup().isVisible():
                self._completer.popup().hide()
            return
        comp = self._ensure_completer()
        comp.setCompletionPrefix(prefix)
        if show_popup and comp.completionCount() > 0 and self.isVisible() and self.hasFocus():
            cr = self.cursorRect()
            cr.setWidth(
                comp.popup().sizeHintForColumn(0)
                + comp.popup().verticalScrollBar().sizeHint().width()
                + 16
            )
            comp.complete(QRect(cr))
        elif comp.popup().isVisible():
            comp.popup().hide()

    def _insert_completion(self, completion: str) -> None:
        self._point_ref_span = None
        prefix = self._current_prefix()
        cursor = self.textCursor()
        if prefix:
            cursor.movePosition(
                QTextCursor.MoveOperation.Left,
                QTextCursor.MoveMode.KeepAnchor,
                len(prefix),
            )
        cursor.insertText(f"{completion}(")
        self.setTextCursor(cursor)

    def open_paste_name_popup(self) -> QMenu | None:
        if self._defined_name_provider is None or not self.text().startswith("="):
            return None
        items = self._defined_name_provider()
        old = self._paste_name_menu
        self._paste_name_menu = None
        if not items:
            close_popup_menu(old)
            return None

        def _insert_name(name: str) -> None:
            self._point_ref_span = None
            cur = self.textCursor()
            cur.insertText(name)
            self.setTextCursor(cur)
            self.setFocus()

        return open_paste_name_menu(
            self,
            self,
            items,
            _insert_name,
            existing_menu=old,
            on_created=lambda m: setattr(self, "_paste_name_menu", m),
            on_clear=lambda m: (
                setattr(self, "_paste_name_menu", None)
                if self._paste_name_menu is m
                else None
            ),
        )

    def _dismiss_popups(self) -> None:
        self.screen_tip.dismiss()
        if self._completer is not None and self._completer.popup().isVisible():
            self._completer.popup().hide()
        close_popup_menu(self._paste_name_menu)
        self._paste_name_menu = None

    def _update_screen_tip(self) -> None:
        if not self.isVisible():
            self.screen_tip.dismiss()
            return
        self.screen_tip.update_for_editor(self, self.text(), self.cursorPosition())

    def hideEvent(self, event) -> None:  # type: ignore[override]
        self._dismiss_popups()
        super().hideEvent(event)

    def changeEvent(self, event: QEvent) -> None:
        et = event.type()
        if et in (QEvent.Type.ParentAboutToChange, QEvent.Type.ParentChange):
            self.screen_tip.release_native_handle()
            if self._completer is not None and self._completer.popup().isVisible():
                self._completer.popup().hide()
            close_popup_menu(self._paste_name_menu)
            self._paste_name_menu = None
        elif et == QEvent.Type.WindowDeactivate:
            self._dismiss_popups()
        super().changeEvent(event)

    def moveEvent(self, event: QMoveEvent) -> None:
        super().moveEvent(event)
        if self.isVisible():
            self._update_screen_tip()

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        if self.isVisible():
            self._update_screen_tip()

    def focusOutEvent(self, event: QFocusEvent) -> None:
        super().focusOutEvent(event)
        fw = QApplication.focusWidget()
        ap = QApplication.activePopupWidget()
        if self._completer is not None and (
            fw is self._completer.popup() or ap is self._completer.popup()
        ):
            return
        if self._paste_name_menu is not None and (
            fw is self._paste_name_menu or ap is self._paste_name_menu
        ):
            return
        if self._completer is not None and self._completer.popup().isVisible():
            self._completer.popup().hide()
        if (
            event.reason() == Qt.FocusReason.ActiveWindowFocusReason
            or (fw is not self and fw is not self.parentWidget())
        ):
            self.screen_tip.dismiss()

    def try_inline_text_autocomplete(self) -> bool:
        """Apply unique column text completion inline if prefix disambiguates candidates."""
        if not self._text_autocomplete_items:
            return False
        cur = self.textCursor()
        txt = self.text()
        if (
            not txt
            or txt.startswith("=")
            or "\n" in txt
            or cur.hasSelection()
            or cur.position() != len(txt)
        ):
            return False
        cand = self.autocomplete_text_suggestion(txt)
        if cand is None:
            return False
        prev = self._suppress_text_edited
        self._suppress_text_edited = True
        try:
            self.setPlainText(cand)
            nc = self.textCursor()
            nc.setPosition(len(txt))
            nc.setPosition(len(cand), QTextCursor.MoveMode.KeepAnchor)
            self.setTextCursor(nc)
        finally:
            self._suppress_text_edited = prev
        return True

    def _on_text_changed(self) -> None:
        allow_inline = self._allow_text_autocomplete and not self._suppress_text_edited
        if allow_inline:
            self.try_inline_text_autocomplete()
        if not self._suppress_text_edited:
            self.textEdited.emit(self.text())
        self.content_size_changed.emit()
        self._update_completer_prefix(show_popup=not self._suppress_text_edited)
        self._update_screen_tip()

    def text(self) -> str:
        return self.toPlainText()

    def setText(self, text: str) -> None:
        prev = self._suppress_text_edited
        self._suppress_text_edited = True
        try:
            self.setPlainText(text)
        finally:
            self._suppress_text_edited = prev

    def clear(self) -> None:
        self.setText("")

    def insert(self, text: str) -> None:
        prev = self._suppress_text_edited
        self._suppress_text_edited = True
        try:
            self.insertPlainText(text)
        finally:
            self._suppress_text_edited = prev

    def cursorPosition(self) -> int:
        return self.textCursor().position()

    def setCursorPosition(self, pos: int) -> None:
        cur = self.textCursor()
        cur.setPosition(max(0, min(pos, len(self.toPlainText()))))
        self.setTextCursor(cur)

    def home(self, mark: bool = False) -> None:
        cur = self.textCursor()
        mode = QTextCursor.MoveMode.KeepAnchor if mark else QTextCursor.MoveMode.MoveAnchor
        cur.movePosition(QTextCursor.MoveOperation.StartOfBlock, mode)
        self.setTextCursor(cur)

    def end(self, mark: bool = False) -> None:
        cur = self.textCursor()
        mode = QTextCursor.MoveMode.KeepAnchor if mark else QTextCursor.MoveMode.MoveAnchor
        cur.movePosition(QTextCursor.MoveOperation.EndOfBlock, mode)
        self.setTextCursor(cur)

    def setFrame(self, frame: bool) -> None:
        self.setFrameShape(QFrame.Shape.Box if frame else QFrame.Shape.NoFrame)

    def start_edit(
        self,
        row: int,
        col: int,
        text: str,
        *,
        mode: str = "enter",
        zoom: float = 1.0,
        cursor_at_end: bool = True,
    ) -> None:
        """Activate inline editing at ``(row, col)`` with initial ``text``."""
        self._row = row
        self._col = col
        self._edit_mode = mode
        self._point_ref_span = None
        self._allow_text_autocomplete = False
        self._zoom = zoom
        self.setFont(make_cell_font(zoom))
        self.setCurrentCharFormat(QTextCharFormat())
        self.setText(text)
        if cursor_at_end:
            self.setCursorPosition(len(text))
        self.show()
        self.raise_()
        self.setFocus(Qt.FocusReason.OtherFocusReason)
        self._update_screen_tip()

    def set_rich_runs(self, runs: list[dict], cell_font: dict) -> None:
        """Shows the text of the cell with the formats its characters have."""
        self._cell_font = rich_text.cell_font_run(cell_font)
        if runs and "".join(str(r["text"]) for r in runs) == self.text():
            prev = self._suppress_text_edited
            self._suppress_text_edited = True
            try:
                rich_text.load_runs(self.document(), runs, self._zoom)
            finally:
                self._suppress_text_edited = prev

    def rich_runs(self) -> list[dict]:
        """Formats of the characters as they are now; empty for a text of one look."""
        return [] if self.text().startswith("=") else rich_text.read_runs(self.document())

    def can_format_characters(self) -> bool:
        """Font commands go to characters while a text (not a formula) is being typed."""
        return bool(self.text()) and not self.text().startswith("=")

    def current_font(self) -> dict:
        """Settings of the selected characters, or of the next one to be typed."""
        cur = self.textCursor()
        if cur.hasSelection():
            return rich_text.format_at(cur, self._cell_font)
        return rich_text.read_format(self.currentCharFormat()) or dict(self._cell_font)

    def apply_font(self, font_patch: dict) -> None:
        """Gives the selected characters, or the ones typed from now on, another look."""
        patch = rich_text.font_patch_to_run(font_patch)
        if not patch:
            return
        prev = self._suppress_text_edited
        self._suppress_text_edited = True
        try:
            cur = self.textCursor()
            if cur.hasSelection():
                rich_text.change_selection(cur, patch, self._cell_font, self._zoom)
            else:
                run = {**self.current_font(), **patch}
                self.setCurrentCharFormat(rich_text.run_format(run, self._zoom))
        finally:
            self._suppress_text_edited = prev
        self.content_size_changed.emit()

    def editing_coord(self) -> tuple[int, int]:
        return self._row, self._col

    def set_r1c1_mode(self, enabled: bool) -> None:
        self._r1c1_mode = bool(enabled)

    def edit_mode(self) -> str:
        return self._edit_mode

    def focusNextPrevChild(self, next_child: bool) -> bool:
        """Keep Tab/Shift+Tab inside the grid editor instead of leaving the widget."""
        return False

    def keyPressEvent(self, event: QKeyEvent) -> None:
        key = event.key()
        mods = event.modifiers()
        shift = bool(mods & Qt.KeyboardModifier.ShiftModifier)
        alt = bool(mods & Qt.KeyboardModifier.AltModifier)
        ctrl = bool(mods & Qt.KeyboardModifier.ControlModifier)

        popup_visible = (
            self._completer is not None and self._completer.popup().isVisible()
        )
        if popup_visible and self._completer is not None and key in (Qt.Key.Key_Up, Qt.Key.Key_Down):
            popup = self._completer.popup()
            model = popup.model()
            count = model.rowCount() if model is not None else 0
            if count > 0 and model is not None:
                cur = popup.currentIndex()
                row = cur.row() if cur.isValid() else -1
                if key == Qt.Key.Key_Down:
                    nxt = (row + 1) % count
                else:
                    nxt = (row - 1) % count if row >= 0 else count - 1
                popup.setCurrentIndex(model.index(nxt, 0))
            event.accept()
            return
        if popup_visible and key in (
            Qt.Key.Key_Return,
            Qt.Key.Key_Enter,
            Qt.Key.Key_Tab,
        ):
            assert self._completer is not None
            popup = self._completer.popup()
            cur_idx = popup.currentIndex()
            comp = str(cur_idx.data() if cur_idx.isValid() else self._completer.currentCompletion())
            popup.hide()
            if comp:
                self._insert_completion(comp)
            event.accept()
            return

        if key == Qt.Key.Key_F3 and not ctrl and not shift and not alt:
            if self.open_paste_name_popup() is not None:
                event.accept()
                return

        if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            if alt and not ctrl:
                self._point_ref_span = None
                self.insertPlainText("\n")
                event.accept()
                return
            self._dismiss_popups()
            if ctrl and not alt:
                (self.array_commit_requested if shift else self.batch_commit_requested).emit(
                    self.text()
                )
                event.accept()
                return
            self.commit_requested.emit(self.text(), -1 if shift else 1, 0)
            event.accept()
            return

        if key == Qt.Key.Key_Tab:
            self._dismiss_popups()
            self.commit_requested.emit(self.text(), 0, -1 if shift else 1)
            event.accept()
            return

        if key == Qt.Key.Key_Backtab:
            self._dismiss_popups()
            self.commit_requested.emit(self.text(), 0, -1)
            event.accept()
            return

        if key == Qt.Key.Key_F4 and not (mods & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier)):
            res = cycle_a1_reference_at_cursor(
                self.text(),
                self.cursorPosition(),
                r1c1=self._r1c1_mode,
                anchor=(self._row, self._col),
            )
            if res is not None:
                new_text, s, e = res
                self._point_ref_span = None
                self.setText(new_text)
                self.setCursorPosition(e)
                self.textEdited.emit(new_text)
                event.accept()
                return

        if key == Qt.Key.Key_F2 and not (mods & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier | Qt.KeyboardModifier.ShiftModifier)):
            self._edit_mode = "edit" if self._edit_mode == "enter" else "enter"
            event.accept()
            return

        if key == Qt.Key.Key_Escape:
            if popup_visible and self._completer is not None:
                self._completer.popup().hide()
            else:
                self.cancel_requested.emit()
            event.accept()
            return

        if self._edit_mode == "enter" and not (
            mods & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier)
        ):
            if key == Qt.Key.Key_Up:
                self._dismiss_popups()
                self.commit_requested.emit(self.text(), -1, 0)
                event.accept()
                return
            if key == Qt.Key.Key_Down:
                self._dismiss_popups()
                self.commit_requested.emit(self.text(), 1, 0)
                event.accept()
                return
            if key == Qt.Key.Key_Left and not shift:
                self._dismiss_popups()
                self.commit_requested.emit(self.text(), 0, -1)
                event.accept()
                return
            if key == Qt.Key.Key_Right and not shift:
                self._dismiss_popups()
                self.commit_requested.emit(self.text(), 0, 1)
                event.accept()
                return

        if key == Qt.Key.Key_Up and self._edit_mode == "edit" and "\n" not in self.text():
            self.home(shift)
            event.accept()
            return
        if key == Qt.Key.Key_Down and self._edit_mode == "edit" and "\n" not in self.text():
            self.end(shift)
            event.accept()
            return

        if key not in (
            Qt.Key.Key_Shift,
            Qt.Key.Key_Control,
            Qt.Key.Key_Alt,
            Qt.Key.Key_Meta,
        ):
            self._point_ref_span = None
        txt = event.text()
        is_text_insert = bool(txt and not ctrl and not alt and txt.isprintable())
        self._allow_text_autocomplete = is_text_insert and key not in (
            Qt.Key.Key_Backspace,
            Qt.Key.Key_Delete,
        )
        try:
            super().keyPressEvent(event)
        finally:
            self._allow_text_autocomplete = False

    def mousePressEvent(self, event: QMouseEvent) -> None:
        self._point_ref_span = None
        super().mousePressEvent(event)
