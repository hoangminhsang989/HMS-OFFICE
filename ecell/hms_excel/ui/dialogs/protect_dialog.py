"""Protection, Allow Edit Ranges, Workbook Encryption, and Password dialogs."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge, coord_to_a1, parse_a1_or_range
from hms_excel.ui.theme import UI_FONT_FAMILY, UI_FONT_PT


def _parse_sqref_text(raw: str) -> list[tuple[int, int, int, int]]:
    out: list[tuple[int, int, int, int]] = []
    for tok in raw.replace(",", " ").split():
        cleaned = tok.strip()
        if not cleaned:
            continue
        (r0, c0), (r1, c1) = parse_a1_or_range(cleaned)
        out.append((r0, c0, r1, c1))
    if not out:
        raise ValueError("Specify at least one cell or range (e.g. A1:B5).")
    return out


_PERMISSION_DEFS: list[tuple[str, str, bool]] = [
    ("allow_select_locked_cells", "Select locked cells", True),
    ("allow_select_unlocked_cells", "Select unlocked cells", True),
    ("allow_format_cells", "Format cells", False),
    ("allow_format_columns", "Format columns", False),
    ("allow_format_rows", "Format rows", False),
    ("allow_insert_columns", "Insert columns", False),
    ("allow_insert_rows", "Insert rows", False),
    ("allow_insert_hyperlinks", "Insert hyperlinks", False),
    ("allow_delete_columns", "Delete columns", False),
    ("allow_delete_rows", "Delete rows", False),
    ("allow_sort", "Sort", False),
    ("allow_auto_filter", "Use AutoFilter", False),
    ("allow_pivot_tables", "Use PivotTable and PivotChart", False),
]


def _show_warning(parent: QWidget, title: str, message: str) -> None:
    if QApplication.platformName() != "offscreen":
        QMessageBox.warning(parent, title, message)


def _format_sqref(rects: list[tuple[int, int, int, int]]) -> str:
    parts: list[str] = []
    for r0, c0, r1, c1 in rects:
        a = coord_to_a1(r0, c0)
        b = coord_to_a1(r1, c1)
        parts.append(a if a == b else f"{a}:{b}")
    return ", ".join(parts)


class PasswordPromptDialog(QDialog):
    """Modal password entry dialog for encrypted or protected workbooks/sheets."""

    def __init__(
        self,
        title: str = "Password",
        message: str = "Enter password:",
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(340)

        lay = QVBoxLayout(self)
        lay.setSpacing(10)
        self.message_label = QLabel(message, self)
        self.message_label.setWordWrap(True)
        lay.addWidget(self.message_label)

        self.password_edit = QLineEdit(self)
        self.password_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.password_edit.setPlaceholderText("Password")
        lay.addWidget(self.password_edit)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        lay.addWidget(buttons)

    def password(self) -> str:
        return self.password_edit.text()


class ProtectSheetDialog(QDialog):
    """Excel Protect Sheet dialog exposing all 15 sheetProtection permissions."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        parent: QWidget | None = None,
        *,
        sheet: str | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._sheet = sheet or bridge.active_sheet()
        self.setWindowTitle(f"Protect Sheet - {self._sheet}")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.resize(390, 470)

        lay = QVBoxLayout(self)
        lay.setSpacing(8)

        self.protect_contents_chk = QCheckBox(
            "Protect worksheet and contents of locked cells", self
        )
        self.protect_contents_chk.setChecked(True)
        lay.addWidget(self.protect_contents_chk)

        form = QFormLayout()
        self.password_edit = QLineEdit(self)
        self.password_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.confirm_edit = QLineEdit(self)
        self.confirm_edit.setEchoMode(QLineEdit.EchoMode.Password)
        form.addRow("Password to unprotect sheet:", self.password_edit)
        form.addRow("Confirm password:", self.confirm_edit)
        lay.addLayout(form)

        lay.addWidget(QLabel("Allow all users of this worksheet to:", self))

        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        inner = QWidget(scroll)
        inner_lay = QVBoxLayout(inner)
        inner_lay.setSpacing(4)

        self.permission_checks: dict[str, QCheckBox] = {}
        for key, label, default_val in _PERMISSION_DEFS:
            chk = QCheckBox(label, inner)
            chk.setChecked(default_val)
            self.permission_checks[key] = chk
            inner_lay.addWidget(chk)

        self.protect_objects_chk = QCheckBox("Protect objects (shapes & charts)", inner)
        self.protect_objects_chk.setChecked(True)
        self.protect_scenarios_chk = QCheckBox("Protect scenarios", inner)
        self.protect_scenarios_chk.setChecked(True)
        inner_lay.addWidget(self.protect_objects_chk)
        inner_lay.addWidget(self.protect_scenarios_chk)
        inner_lay.addStretch(1)
        scroll.setWidget(inner)
        lay.addWidget(scroll, 1)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        lay.addWidget(buttons)

        self._load_existing()

    def _load_existing(self) -> None:
        status = self._bridge.get_protection_status(self._sheet)
        sp = status.get("sheet_protection")
        if not sp:
            return
        self.protect_contents_chk.setChecked(bool(sp.get("sheet", True)))
        self.protect_objects_chk.setChecked(bool(sp.get("objects", True)))
        self.protect_scenarios_chk.setChecked(bool(sp.get("scenarios", True)))
        for key, chk in self.permission_checks.items():
            if key in sp:
                chk.setChecked(bool(sp[key]))

    def accept(self) -> None:
        pw = self.password_edit.text()
        if pw != self.confirm_edit.text():
            _show_warning(self, "Protect Sheet", "Confirmation password does not match.")
            return
        try:
            self._bridge.protect_sheet(
                sheet=self._sheet,
                password=pw if pw else None,
                protect_contents=self.protect_contents_chk.isChecked(),
                objects=self.protect_objects_chk.isChecked(),
                scenarios=self.protect_scenarios_chk.isChecked(),
                allow_select_locked_cells=self.permission_checks[
                    "allow_select_locked_cells"
                ].isChecked(),
                allow_select_unlocked_cells=self.permission_checks[
                    "allow_select_unlocked_cells"
                ].isChecked(),
                allow_format_cells=self.permission_checks["allow_format_cells"].isChecked(),
                allow_format_columns=self.permission_checks["allow_format_columns"].isChecked(),
                allow_format_rows=self.permission_checks["allow_format_rows"].isChecked(),
                allow_insert_columns=self.permission_checks["allow_insert_columns"].isChecked(),
                allow_insert_rows=self.permission_checks["allow_insert_rows"].isChecked(),
                allow_insert_hyperlinks=self.permission_checks[
                    "allow_insert_hyperlinks"
                ].isChecked(),
                allow_delete_columns=self.permission_checks["allow_delete_columns"].isChecked(),
                allow_delete_rows=self.permission_checks["allow_delete_rows"].isChecked(),
                allow_sort=self.permission_checks["allow_sort"].isChecked(),
                allow_auto_filter=self.permission_checks["allow_auto_filter"].isChecked(),
                allow_pivot_tables=self.permission_checks["allow_pivot_tables"].isChecked(),
            )
        except ValueError as exc:
            _show_warning(self, "Protect Sheet", str(exc))
            return
        super().accept()


class ProtectWorkbookDialog(QDialog):
    """Protect Structure and Windows dialog matching Excel Workbook Protection."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.setWindowTitle("Protect Structure and Windows")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(340)

        lay = QVBoxLayout(self)
        lay.setSpacing(8)
        lay.addWidget(QLabel("Protect workbook for:", self))
        self.lock_structure_chk = QCheckBox("Structure", self)
        self.lock_structure_chk.setChecked(True)
        self.lock_windows_chk = QCheckBox("Windows", self)
        lay.addWidget(self.lock_structure_chk)
        lay.addWidget(self.lock_windows_chk)

        form = QFormLayout()
        self.password_edit = QLineEdit(self)
        self.password_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.confirm_edit = QLineEdit(self)
        self.confirm_edit.setEchoMode(QLineEdit.EchoMode.Password)
        form.addRow("Password (optional):", self.password_edit)
        form.addRow("Confirm password:", self.confirm_edit)
        lay.addLayout(form)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        lay.addWidget(buttons)

        status = self._bridge.get_protection_status()
        wp = status.get("workbook_protection")
        if wp:
            self.lock_structure_chk.setChecked(bool(wp.get("lock_structure", True)))
            self.lock_windows_chk.setChecked(bool(wp.get("lock_windows", False)))

    def accept(self) -> None:
        pw = self.password_edit.text()
        if pw != self.confirm_edit.text():
            _show_warning(self, "Protect Workbook", "Confirmation password does not match.")
            return
        try:
            self._bridge.protect_workbook(
                lock_structure=self.lock_structure_chk.isChecked(),
                lock_windows=self.lock_windows_chk.isChecked(),
                password=pw if pw else None,
            )
        except ValueError as exc:
            _show_warning(self, "Protect Workbook", str(exc))
            return
        super().accept()


class EncryptWorkbookDialog(QDialog):
    """Set or clear AES-256 MS-OFFCRYPTO Agile workbook encryption password."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.setWindowTitle("Encrypt Document")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(360)

        lay = QVBoxLayout(self)
        lay.setSpacing(8)
        info = QLabel(
            "Encrypt the contents of this workbook using AES-256 (MS-OFFCRYPTO Agile). "
            "Leave empty to remove encryption.",
            self,
        )
        info.setWordWrap(True)
        lay.addWidget(info)

        form = QFormLayout()
        self.password_edit = QLineEdit(self)
        self.password_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.confirm_edit = QLineEdit(self)
        self.confirm_edit.setEchoMode(QLineEdit.EchoMode.Password)
        form.addRow("Password:", self.password_edit)
        form.addRow("Reenter password:", self.confirm_edit)
        lay.addLayout(form)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        lay.addWidget(buttons)

    def accept(self) -> None:
        pw = self.password_edit.text()
        if pw != self.confirm_edit.text():
            _show_warning(self, "Encrypt Document", "Passwords do not match.")
            return
        self._bridge.set_encryption_password(pw if pw else None)
        super().accept()


class _EditRangeEntryDialog(QDialog):
    def __init__(
        self,
        title: str = "",
        refers_to: str = "A1",
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Allow Edit Range")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        form = QFormLayout(self)
        self.title_edit = QLineEdit(title, self)
        self.sqref_edit = QLineEdit(refers_to, self)
        self.password_edit = QLineEdit(self)
        self.password_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.password_edit.setPlaceholderText("Optional")
        form.addRow("Title:", self.title_edit)
        form.addRow("Refers to cells:", self.sqref_edit)
        form.addRow("Range password:", self.password_edit)
        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        form.addRow(buttons)


class AllowEditRangesDialog(QDialog):
    """Manage ``<protectedRanges>`` editable exception ranges on protected sheets."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        parent: QWidget | None = None,
        *,
        sheet: str | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._sheet = sheet or bridge.active_sheet()
        self.setWindowTitle(f"Allow Users to Edit Ranges - {self._sheet}")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.resize(480, 320)

        self._items: list[dict[str, Any]] = []

        lay = QVBoxLayout(self)
        lay.setSpacing(8)
        lay.addWidget(QLabel("Ranges unlocked by a password when sheet is protected:", self))

        self.table = QTableWidget(0, 3, self)
        self.table.setHorizontalHeaderLabels(["Title", "Refers to cells", "Password"])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        lay.addWidget(self.table, 1)

        btn_row = QHBoxLayout()
        self.new_btn = QPushButton("New...", self)
        self.modify_btn = QPushButton("Modify...", self)
        self.delete_btn = QPushButton("Delete", self)
        self.new_btn.clicked.connect(self._on_new)
        self.modify_btn.clicked.connect(self._on_modify)
        self.delete_btn.clicked.connect(self._on_delete)
        btn_row.addWidget(self.new_btn)
        btn_row.addWidget(self.modify_btn)
        btn_row.addWidget(self.delete_btn)
        btn_row.addStretch(1)
        lay.addLayout(btn_row)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        lay.addWidget(buttons)

        self.set_ranges(self._bridge.get_protected_ranges(self._sheet))

    def set_ranges(self, entries: list[dict[str, Any]]) -> None:
        normalized: list[dict[str, Any]] = []
        for idx, ent in enumerate(entries, start=1):
            title = str(ent.get("title") or f"Range{idx}")
            raw_sq = ent.get("sqref") or ent.get("rects") or []
            if isinstance(raw_sq, str):
                rects = _parse_sqref_text(raw_sq)
            else:
                rects = [tuple(int(v) for v in rc) for rc in raw_sq]  # type: ignore[misc]
            item: dict[str, Any] = {
                "title": title,
                "previous_title": str(ent.get("previous_title") or title),
                "sqref": rects,
                "has_password": bool(ent.get("has_password") or ent.get("password")),
                "keep_existing_password": bool(
                    ent.get("has_password") and not ent.get("password")
                ),
            }
            if ent.get("password"):
                item["password"] = str(ent["password"])
                item["keep_existing_password"] = False
            if ent.get("password_hash"):
                item["password_hash"] = str(ent["password_hash"])
            normalized.append(item)
        self._items = normalized
        self._sync_table()

    def ranges(self) -> list[dict[str, Any]]:
        out: list[dict[str, Any]] = []
        for ent in self._items:
            row: dict[str, Any] = {
                "title": ent["title"],
                "sqref": ent["sqref"],
            }
            if ent.get("password"):
                row["password"] = ent["password"]
            elif ent.get("keep_existing_password"):
                row["keep_existing_password"] = True
                row["previous_title"] = ent.get("previous_title", ent["title"])
            if ent.get("password_hash"):
                row["password_hash"] = ent["password_hash"]
            out.append(row)
        return out

    def _sync_table(self) -> None:
        self.table.setRowCount(len(self._items))
        for idx, ent in enumerate(self._items):
            self.table.setItem(idx, 0, QTableWidgetItem(ent["title"]))
            self.table.setItem(idx, 1, QTableWidgetItem(_format_sqref(ent["sqref"])))
            self.table.setItem(idx, 2, QTableWidgetItem("Yes" if ent.get("has_password") else "No"))

    def _on_new(self) -> None:
        sel = self._bridge.selection_ranges()
        default_ref = _format_sqref(sel) if sel else "A1"
        dlg = _EditRangeEntryDialog(f"Range{len(self._items) + 1}", default_ref, self)
        if not dlg.exec():
            return
        try:
            rects = _parse_sqref_text(dlg.sqref_edit.text().strip())
        except ValueError as exc:
            QMessageBox.warning(self, "Invalid Range", str(exc))
            return
        title = dlg.title_edit.text().strip() or f"Range{len(self._items) + 1}"
        pw = dlg.password_edit.text()
        entry: dict[str, Any] = {
            "title": title,
            "sqref": rects,
            "has_password": bool(pw),
        }
        if pw:
            entry["password"] = pw
        self._items.append(entry)
        self._sync_table()

    def _on_modify(self) -> None:
        row = self.table.currentRow()
        if row < 0 or row >= len(self._items):
            return
        cur = self._items[row]
        dlg = _EditRangeEntryDialog(cur["title"], _format_sqref(cur["sqref"]), self)
        if not dlg.exec():
            return
        try:
            rects = _parse_sqref_text(dlg.sqref_edit.text().strip())
        except ValueError as exc:
            QMessageBox.warning(self, "Invalid Range", str(exc))
            return
        cur["title"] = dlg.title_edit.text().strip() or cur["title"]
        cur["sqref"] = rects
        pw = dlg.password_edit.text()
        if pw:
            cur["password"] = pw
            cur["has_password"] = True
            cur["keep_existing_password"] = False
        self._sync_table()

    def _on_delete(self) -> None:
        row = self.table.currentRow()
        if 0 <= row < len(self._items):
            self._items.pop(row)
            self._sync_table()

    def accept(self) -> None:
        try:
            self._bridge.set_protected_ranges(self.ranges(), sheet=self._sheet)
        except ValueError as exc:
            _show_warning(self, "Allow Edit Ranges", str(exc))
            return
        super().accept()
