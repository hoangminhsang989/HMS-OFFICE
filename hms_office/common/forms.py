"""Small dialogs with a few named fields, and tables of records that mailings and catalogues take."""

from __future__ import annotations

from collections.abc import Sequence
import csv
from dataclasses import dataclass
import io
from pathlib import Path
from typing import Any

from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFormLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from hms_office.common.i18n import tr
from hms_office.common.text_files import read_text


@dataclass(frozen=True)
class Field:
    """One line of a form.  The kind of box follows from the value, unless ``kind`` says otherwise."""

    key: str
    label: str
    value: Any = ""
    low: float = 0
    high: float = 9999
    unit: str = ""
    options: Sequence[tuple[Any, str]] = ()
    kind: str = ""  # "lines" for a text of several lines, "color" for a colour


class _ColorButton(QPushButton):
    def __init__(self, color: str, parent: QWidget) -> None:
        super().__init__(parent)
        self.color = color
        self.clicked.connect(self._choose)
        self._show()

    def _show(self) -> None:
        self.setText(self.color.upper())
        ink = "#000000" if QColor(self.color).lightnessF() > 0.55 else "#FFFFFF"
        self.setStyleSheet(f"background: {self.color}; color: {ink}; border: 1px solid #94A3B8; padding: 4px 10px;")

    def _choose(self) -> None:
        got = QColorDialog.getColor(QColor(self.color), self)
        if got.isValid():
            self.color = got.name()
            self._show()


class FormDialog(QDialog):
    def __init__(self, parent: QWidget | None, title: str, fields: Sequence[Field], *, lang: str, note: str = "", ok: str = "") -> None:
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setMinimumWidth(400)
        outer = QVBoxLayout(self)
        if note:
            hint = QLabel(note, self)
            hint.setWordWrap(True)
            outer.addWidget(hint)
        form = QFormLayout()
        outer.addLayout(form)
        self.boxes: dict[str, QWidget] = {}
        for f in fields:
            box = self._box(f)
            self.boxes[f.key] = box
            if isinstance(box, QCheckBox):
                form.addRow(box)
            else:
                form.addRow(f.label, box)
        buttons = QDialogButtonBox(self)
        yes = buttons.addButton(ok or tr("Áp dụng", "Apply", "적용", lang=lang), QDialogButtonBox.ButtonRole.AcceptRole)
        yes.setProperty("accent", True)
        yes.setDefault(True)
        buttons.addButton(tr("Hủy", "Cancel", "취소", lang=lang), QDialogButtonBox.ButtonRole.RejectRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        outer.addWidget(buttons)

    def _box(self, f: Field) -> QWidget:
        if f.options:
            combo = QComboBox(self)
            for value, text in f.options:
                combo.addItem(text, value)
            combo.setCurrentIndex(max(0, next((i for i, (v, _t) in enumerate(f.options) if v == f.value), 0)))
            return combo
        if f.kind == "color":
            return _ColorButton(str(f.value) or "#185ABD", self)
        if f.kind == "lines":
            text = QPlainTextEdit(str(f.value), self)
            text.setMinimumHeight(110)
            return text
        if isinstance(f.value, bool):
            check = QCheckBox(f.label, self)
            check.setChecked(f.value)
            return check
        if isinstance(f.value, int):
            spin = QSpinBox(self)
            spin.setRange(int(f.low), int(f.high))
            spin.setValue(f.value)
            spin.setSuffix(f.unit)
            return spin
        if isinstance(f.value, float):
            number = QDoubleSpinBox(self)
            number.setDecimals(1 if f.unit.strip() in ("pt", "mm", "%") else 2)
            number.setRange(f.low, f.high)
            number.setValue(f.value)
            number.setSuffix(f.unit)
            return number
        return QLineEdit(str(f.value), self)

    def values(self) -> dict[str, Any]:
        out: dict[str, Any] = {}
        for key, box in self.boxes.items():
            if isinstance(box, QComboBox):
                out[key] = box.currentData()
            elif isinstance(box, _ColorButton):
                out[key] = box.color
            elif isinstance(box, QCheckBox):
                out[key] = box.isChecked()
            elif isinstance(box, QPlainTextEdit):
                out[key] = box.toPlainText()
            elif isinstance(box, (QSpinBox, QDoubleSpinBox)):
                out[key] = box.value()
            elif isinstance(box, QLineEdit):
                out[key] = box.text().strip()
        return out


def ask_form(parent: QWidget | None, title: str, fields: Sequence[Field], *, lang: str, note: str = "", ok: str = "") -> dict[str, Any] | None:
    """The values the user entered, or None when the dialog was closed."""
    dlg = FormDialog(parent, title, fields, lang=lang, note=note, ok=ok)
    return dlg.values() if dlg.exec() == QDialog.DialogCode.Accepted else None


def read_records(path: Path) -> list[dict[str, str]]:
    """The rows of a .csv or .xlsx table, named by its first row."""
    if path.suffix.lower() == ".csv":
        text, _encoding = read_text(path)
        first = text.split("\n", 1)[0]
        # Excel writes semicolons where the comma is the decimal sign, as in Vietnam
        sep = max(",;\t", key=first.count)
        return [{str(k): str(v or "") for k, v in r.items()} for r in csv.DictReader(io.StringIO(text), delimiter=sep)]
    if path.suffix.lower() != ".xlsx":
        return []
    import openpyxl

    book = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        rows = list(book.active.iter_rows(values_only=True))
    finally:
        book.close()
    if not rows:
        return []
    names = [str(h or f"Col{i + 1}") for i, h in enumerate(rows[0])]
    return [
        {name: str(row[i]) if i < len(row) and row[i] is not None else "" for i, name in enumerate(names)}
        for row in rows[1:]
        if any(v is not None for v in row)
    ]
