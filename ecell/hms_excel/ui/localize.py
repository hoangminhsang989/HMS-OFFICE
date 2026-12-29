"""Shows dialogs, context menus and messages in the language of the application.

The texts stand in the code in English; ``phrases.TABLE`` holds the other languages. Windows are
translated when they appear and again whenever a text in them changes.
"""

from __future__ import annotations

import re
from functools import lru_cache

from PySide6.QtCore import QEvent, QSignalBlocker
from PySide6.QtWidgets import (
    QAbstractButton,
    QComboBox,
    QDialog,
    QGroupBox,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QMenu,
    QPlainTextEdit,
    QStyledItemDelegate,
    QTableWidget,
    QTabBar,
    QTextEdit,
    QWidget,
)

from hms_excel.i18n import get_language

#: Put on widgets that show the user's own data, such as column headings: they stay as they are.
OWN_TEXT = "hmsOwnText"
#: Put on lists of fixed choices: only what they show is translated, never the items themselves.
CHOICES = "hmsChoices"
#: Tests look windows up by their English texts and turn this off.
enabled = True


@lru_cache(maxsize=1)
def _tables() -> tuple[dict[str, tuple[str, str]], list[tuple[re.Pattern[str], tuple[str, str]]]]:
    from hms_excel.phrases import TABLE

    exact: dict[str, tuple[str, str]] = {}
    patterns: list[tuple[re.Pattern[str], tuple[str, str]]] = []
    for line in TABLE.replace("\\\\", "\\").splitlines():
        if not line:
            continue
        en, vi, ko = line.split("|")
        if "{}" in en:
            parts = (re.escape(p) for p in en.split("{}"))
            patterns.append((re.compile("(.*?)".join(parts), re.DOTALL), (vi, ko)))
        else:
            exact[en] = (vi, ko)
    return exact, patterns


def say(text: str, lang: str | None = None) -> str:
    """``text`` in the language of the application, or as it is when nobody translated it."""
    lang = lang or get_language()
    if not enabled or lang == "en" or not text or text.isdigit():
        return text
    return _translated(text, 1 if lang == "ko" else 0)


@lru_cache(maxsize=4096)
def _translated(text: str, which: int) -> str:
    exact, patterns = _tables()
    found = exact.get(text)
    if found is not None:
        return found[which]
    if len(text) > 400:
        return text
    for pattern, versions in patterns:
        match = pattern.fullmatch(text)
        if match:
            # A reason inside a message has its own line in the table.
            parts = [exact[g][which] if g in exact and " " in g else g for g in match.groups()]
            return versions[which].format(*parts)
    return text


class _ChoiceDelegate(QStyledItemDelegate):
    def displayText(self, value: object, locale: object) -> str:  # noqa: N802
        return say(str(value))


def follow_event(obj: object, etype: QEvent.Type) -> None:
    """Called for every event of the application: translate a dialog or menu before it is painted."""
    if etype not in (QEvent.Type.Polish, QEvent.Type.Show, QEvent.Type.UpdateRequest):
        return
    if isinstance(obj, QMenu):
        if etype != QEvent.Type.UpdateRequest:
            localize(obj)
    elif isinstance(obj, QDialog) and not obj.property(OWN_TEXT):
        localize(obj)


def localize(window: QWidget) -> None:
    """Translate every text of a dialog or menu."""
    lang = get_language()
    if not enabled or lang == "en":
        return
    if isinstance(window, QMenu):
        for action in window.actions():
            _change(action.text, action.setText, lang)
        return
    _change(window.windowTitle, window.setWindowTitle, lang)
    # The choices of an input box go back to the caller as they are.
    own_choices = isinstance(window, QInputDialog)
    for widget in window.findChildren(QWidget):
        if widget.property(OWN_TEXT):
            continue
        if isinstance(widget, (QLabel, QAbstractButton)):
            _change(widget.text, widget.setText, lang)
        elif isinstance(widget, QGroupBox):
            _change(widget.title, widget.setTitle, lang)
        elif isinstance(widget, (QLineEdit, QPlainTextEdit, QTextEdit)):
            _change(widget.placeholderText, widget.setPlaceholderText, lang)
        elif isinstance(widget, QComboBox) and not widget.isEditable() and not own_choices:
            with QSignalBlocker(widget):
                for i in range(widget.count()):
                    text = widget.itemText(i)
                    if (new := say(text, lang)) != text:
                        widget.setItemText(i, new)
        elif isinstance(widget, QTabBar):
            for i in range(widget.count()):
                text = widget.tabText(i)
                if (new := say(text, lang)) != text:
                    widget.setTabText(i, new)
        elif isinstance(widget, QListWidget):
            if widget.property(CHOICES) and not isinstance(widget.itemDelegate(), _ChoiceDelegate):
                widget.setItemDelegate(_ChoiceDelegate(widget))
        elif isinstance(widget, QTableWidget):
            for i in range(widget.columnCount()):
                item = widget.horizontalHeaderItem(i)
                if item is not None:
                    _change(item.text, item.setText, lang)
        if widget.toolTip():
            _change(widget.toolTip, widget.setToolTip, lang)


def _change(read, write, lang: str) -> None:
    text = read()
    new = say(text, lang)
    if new != text:
        write(new)
