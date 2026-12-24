"""Office16-styled Name Manager dialog (Ctrl+F3) for Defined Names CRUD."""

from __future__ import annotations

from PySide6.QtCore import QSignalBlocker, Qt, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge, coord_to_a1
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    EXCEL_GREEN,
    EXCEL_GREEN_DARK,
    EXCEL_GREEN_TINT,
    GRID_BG_COLOR,
    GRID_LINE_COLOR,
    HEADER_BG_COLOR,
    SUBTLE_TEXT_COLOR,
    UI_FONT_FAMILY,
    UI_FONT_PT,
)


class NameManagerDialog(QDialog):
    """Non-blocking Name Manager dialog for creating, editing, and deleting Defined Names."""

    names_updated = Signal()

    def __init__(
        self,
        bridge: WorkbookBridge,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._entries: list[tuple[str, str | None, str, str]] = []
        self._mode: str = "idle"  # "idle" | "new" | "edit"
        self._editing_original: tuple[str, str | None] | None = None
        self._editor_dirty: bool = False
        self._saving: bool = False

        self.setWindowTitle("Name Manager")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(620)
        self.setMinimumHeight(440)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QLabel {{ color: {CELL_TEXT_COLOR}; }}"
            f"QLineEdit, QComboBox {{ background-color: #FFFFFF; border: 1px solid {GRID_LINE_COLOR}; padding: 4px 6px; border-radius: 2px; }}"
            f"QLineEdit:focus, QComboBox:focus {{ border-color: {EXCEL_GREEN}; }}"
            f"QPushButton {{ background-color: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR}; padding: 5px 12px; border-radius: 2px; }}"
            f"QPushButton:hover:enabled {{ background-color: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; }}"
            f"QPushButton:disabled {{ color: #9A9A9A; }}"
            f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QPushButton#primaryBtn:hover:enabled {{ background-color: {EXCEL_GREEN_DARK}; }}"
            f"QTableWidget {{ gridline-color: {GRID_LINE_COLOR}; border: 1px solid {GRID_LINE_COLOR}; background: #FFFFFF; }}"
            f"QHeaderView::section {{ background: {HEADER_BG_COLOR}; color: {CELL_TEXT_COLOR}; border: none; border-right: 1px solid {GRID_LINE_COLOR}; border-bottom: 1px solid {GRID_LINE_COLOR}; padding: 4px 6px; }}"
            f"QFrame#editorPane {{ background-color: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        # Toolbar: New... / Edit... / Delete
        top_row = QHBoxLayout()
        top_row.setSpacing(6)
        self.new_btn = QPushButton("New...", self)
        self.edit_btn = QPushButton("Edit...", self)
        self.delete_btn = QPushButton("Delete", self)
        top_row.addWidget(self.new_btn)
        top_row.addWidget(self.edit_btn)
        top_row.addWidget(self.delete_btn)
        top_row.addStretch(1)
        root.addLayout(top_row)

        # Defined Names Table
        self.names_table = QTableWidget(0, 5, self)
        self.names_table.setHorizontalHeaderLabels(
            ["Name", "Value", "Refers To", "Scope", "Comment"]
        )
        self.names_table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.names_table.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        self.names_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.names_table.verticalHeader().setVisible(False)
        self.names_table.setMinimumHeight(170)
        header = self.names_table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        root.addWidget(self.names_table, 1)

        # Inline Editor Pane
        self.editor_pane = QFrame(self)
        self.editor_pane.setObjectName("editorPane")
        editor_layout = QVBoxLayout(self.editor_pane)
        editor_layout.setContentsMargins(10, 8, 10, 8)
        editor_layout.setSpacing(6)

        form = QFormLayout()
        form.setContentsMargins(0, 0, 0, 0)
        form.setSpacing(6)

        self.name_edit = QLineEdit(self.editor_pane)
        self.name_edit.setPlaceholderText("e.g. TaxRate or Sales_Total")
        form.addRow("Name:", self.name_edit)

        self.scope_combo = QComboBox(self.editor_pane)
        form.addRow("Scope:", self.scope_combo)

        self.refers_to_edit = QLineEdit(self.editor_pane)
        self.refers_to_edit.setPlaceholderText("e.g. =Sheet1!$A$1 or =0.2")
        form.addRow("Refers to:", self.refers_to_edit)

        self.comment_edit = QLineEdit(self.editor_pane)
        self.comment_edit.setPlaceholderText("Optional note")
        form.addRow("Comment:", self.comment_edit)
        editor_layout.addLayout(form)

        editor_btns = QHBoxLayout()
        editor_btns.setSpacing(6)
        editor_btns.addStretch(1)
        self.save_btn = QPushButton("Save", self.editor_pane)
        self.save_btn.setObjectName("primaryBtn")
        self.cancel_edit_btn = QPushButton("Cancel", self.editor_pane)
        editor_btns.addWidget(self.save_btn)
        editor_btns.addWidget(self.cancel_edit_btn)
        editor_layout.addLayout(editor_btns)
        root.addWidget(self.editor_pane)

        # Footer: inline status + Close
        footer = QHBoxLayout()
        footer.setSpacing(8)
        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        self.close_btn = QPushButton("Close", self)
        footer.addWidget(self.status_label, 1)
        footer.addWidget(self.close_btn)
        root.addLayout(footer)

        self.new_btn.clicked.connect(self.start_new)
        self.edit_btn.clicked.connect(self.start_edit)
        self.delete_btn.clicked.connect(self.delete_selected)
        self.save_btn.clicked.connect(self.save_editor)
        self.cancel_edit_btn.clicked.connect(self._cancel_editor)
        self.close_btn.clicked.connect(self.close)
        self.names_table.itemSelectionChanged.connect(self._on_selection_changed)
        self.names_table.cellDoubleClicked.connect(lambda _r, _c: self.start_edit())
        self.refers_to_edit.returnPressed.connect(self.save_editor)
        self.name_edit.textChanged.connect(self._mark_editor_dirty)
        self.refers_to_edit.textChanged.connect(self._mark_editor_dirty)
        self.comment_edit.textChanged.connect(self._mark_editor_dirty)
        self.scope_combo.currentIndexChanged.connect(self._mark_editor_dirty)

        self._bridge.defined_names_changed.connect(self.refresh)
        self._bridge.sheets_modified.connect(self._reload_scopes)
        self._bridge.workbook_reset.connect(self._on_workbook_reset)

        self._reload_scopes()
        self.refresh()

    def _mark_editor_dirty(self, *_args: object) -> None:
        self._editor_dirty = True

    def _on_workbook_reset(self) -> None:
        self._mode = "idle"
        self._editing_original = None
        self._editor_dirty = False
        self._set_status("")
        self.refresh()

    def _reload_scopes(self) -> None:
        cur_data = self.scope_combo.currentData()
        with QSignalBlocker(self.scope_combo):
            self.scope_combo.clear()
            self.scope_combo.addItem("Workbook", None)
            for sname in self._bridge.sheet_names():
                self.scope_combo.addItem(sname, sname)
            idx = self.scope_combo.findData(cur_data)
            self.scope_combo.setCurrentIndex(idx if idx >= 0 else 0)

    def _set_status(self, message: str, *, error: bool = False) -> None:
        color = "#C42B1C" if error else SUBTLE_TEXT_COLOR
        self.status_label.setStyleSheet(f"color: {color};")
        self.status_label.setText(message)

    def refresh(self) -> None:
        """Reload the defined names table and preserve/update selection cleanly."""
        if self._saving:
            return
        self._reload_scopes()
        preferred_key: tuple[str, str] | None = None
        if self._mode == "edit" and self._editing_original is not None:
            preferred_key = (
                self._editing_original[0].lower(),
                (self._editing_original[1] or "").lower(),
            )
        else:
            prev = self._selected_entry()
            if prev is not None:
                preferred_key = (prev[0].lower(), (prev[1] or "").lower())

        raw = self._bridge.list_defined_names()
        self._entries = sorted(raw, key=lambda e: (e[0].lower(), (e[1] or "").lower()))

        found_preferred = False
        with QSignalBlocker(self.names_table):
            self.names_table.setRowCount(len(self._entries))
            for idx, (name, scope, formula_or_ref, comment) in enumerate(self._entries):
                preview = self._bridge.eval_defined_name_preview(name, scope)
                scope_label = scope if scope is not None else "Workbook"
                self.names_table.setItem(idx, 0, QTableWidgetItem(name))
                self.names_table.setItem(idx, 1, QTableWidgetItem(preview))
                self.names_table.setItem(idx, 2, QTableWidgetItem(formula_or_ref))
                self.names_table.setItem(idx, 3, QTableWidgetItem(scope_label))
                self.names_table.setItem(idx, 4, QTableWidgetItem(comment))

            if self._entries:
                target_row = 0
                if preferred_key is not None:
                    for idx, (name, scope, _ref, _comment) in enumerate(self._entries):
                        if (name.lower(), (scope or "").lower()) == preferred_key:
                            target_row = idx
                            found_preferred = True
                            break
                self.names_table.selectRow(target_row)

        self._sync_action_buttons()
        if self._mode == "new":
            return
        if not self._entries or not found_preferred or self._mode == "idle":
            self._sync_selection_edit_state(populate_editor=True)
        elif self._mode == "edit":
            if not self._editor_dirty:
                self._sync_selection_edit_state(populate_editor=True)
            else:
                entry = self._selected_entry()
                if entry is not None:
                    self._editing_original = (entry[0], entry[1])

    def _selected_entry(self) -> tuple[str, str | None, str, str] | None:
        row = self.names_table.currentRow()
        if 0 <= row < len(self._entries):
            return self._entries[row]
        return None

    def _sync_action_buttons(self) -> None:
        has_sel = self._selected_entry() is not None
        self.edit_btn.setEnabled(has_sel)
        self.delete_btn.setEnabled(has_sel)

    def _sync_selection_edit_state(self, *, populate_editor: bool) -> None:
        if self._mode == "new":
            return
        entry = self._selected_entry()
        if entry is None:
            self._mode = "idle"
            self._editing_original = None
        else:
            self._mode = "edit"
            self._editing_original = (entry[0], entry[1])
        if populate_editor:
            self._populate_editor_from_selection()
        else:
            self._editor_dirty = False

    def _populate_editor_from_selection(self) -> None:
        entry = self._selected_entry()
        with (
            QSignalBlocker(self.name_edit),
            QSignalBlocker(self.refers_to_edit),
            QSignalBlocker(self.comment_edit),
            QSignalBlocker(self.scope_combo),
        ):
            if entry is None:
                self.name_edit.clear()
                self.refers_to_edit.clear()
                self.comment_edit.clear()
                self.scope_combo.setCurrentIndex(0)
            else:
                name, scope, refers_to, comment = entry
                self.name_edit.setText(name)
                self.refers_to_edit.setText(refers_to)
                self.comment_edit.setText(comment)
                idx = self.scope_combo.findData(scope)
                self.scope_combo.setCurrentIndex(idx if idx >= 0 else 0)
        self._editor_dirty = False

    def _on_selection_changed(self) -> None:
        self._sync_action_buttons()
        self._sync_selection_edit_state(populate_editor=True)

    def start_new(self) -> None:
        """Prepare the editor pane for creating a new Defined Name."""
        self._mode = "new"
        self._editing_original = None
        ar, ac = self._bridge.active_cell()
        sheet = self._bridge.active_sheet()
        quoted = (
            f"'{sheet.replace(chr(39), chr(39) * 2)}'"
            if any(not (ch.isalnum() or ch in "_.") for ch in sheet)
            else sheet
        )
        a1 = coord_to_a1(ar, ac)
        col_part = "".join(ch for ch in a1 if ch.isalpha())
        row_part = "".join(ch for ch in a1 if ch.isdigit())
        with (
            QSignalBlocker(self.name_edit),
            QSignalBlocker(self.refers_to_edit),
            QSignalBlocker(self.comment_edit),
            QSignalBlocker(self.scope_combo),
        ):
            self.name_edit.clear()
            self.refers_to_edit.setText(f"={quoted}!${col_part}${row_part}")
            self.comment_edit.clear()
            self.scope_combo.setCurrentIndex(0)
        self._editor_dirty = False
        self._set_status("Enter name and formula/reference, then click Save.")
        self.name_edit.setFocus()

    def start_edit(self) -> None:
        """Load the currently selected Defined Name into the editor pane."""
        entry = self._selected_entry()
        if entry is None:
            self._set_status("Select a defined name to edit.", error=True)
            return
        self._mode = "edit"
        self._editing_original = (entry[0], entry[1])
        self._populate_editor_from_selection()
        self._set_status(f"Editing '{entry[0]}'.")
        self.refers_to_edit.setFocus()
        self.refers_to_edit.selectAll()

    def _cancel_editor(self) -> None:
        self._mode = "idle"
        self._editing_original = None
        self._editor_dirty = False
        self._sync_selection_edit_state(populate_editor=True)
        self._set_status("")

    def save_editor(self) -> bool:
        """Validate and persist the Defined Name from the editor pane."""
        name = self.name_edit.text().strip()
        refers_to = self.refers_to_edit.text().strip()
        scope = self.scope_combo.currentData()
        comment = self.comment_edit.text()

        if not name:
            self._set_status("Name cannot be empty.", error=True)
            return False
        if not refers_to:
            self._set_status("Refers To cannot be empty.", error=True)
            return False

        target_key = (name.lower(), (scope or "").lower())
        orig = self._editing_original if self._mode == "edit" else None
        orig_key = (orig[0].lower(), (orig[1] or "").lower()) if orig is not None else None

        existing_keys = {
            (entry_name.lower(), (entry_scope or "").lower())
            for entry_name, entry_scope, _ref, _comment in self._bridge.list_defined_names()
        }
        if (self._mode == "new" and target_key in existing_keys) or (
            orig_key is not None and target_key != orig_key and target_key in existing_keys
        ):
            self._set_status(f"Defined name '{name}' already exists in this scope.", error=True)
            return False

        self._saving = True
        try:
            if orig is not None and orig_key != target_key:
                orig_hidden = self._bridge.is_defined_name_hidden(orig[0], scope=orig[1])
                with self._bridge.undo_group("Rename Defined Name"):
                    self._bridge.delete_defined_name(orig[0], scope=orig[1])
                    self._bridge.set_defined_name(
                        name,
                        refers_to,
                        scope=scope,
                        comment=comment,
                        hidden=orig_hidden,
                    )
            else:
                self._bridge.set_defined_name(name, refers_to, scope=scope, comment=comment)
        except ValueError as exc:
            self._saving = False
            self.refresh()
            self._set_status(str(exc), error=True)
            return False
        finally:
            self._saving = False

        self._mode = "idle"
        self._editing_original = (name, scope)
        self._editor_dirty = False
        self.refresh()
        for idx, entry in enumerate(self._entries):
            if (entry[0].lower(), (entry[1] or "").lower()) == target_key:
                with QSignalBlocker(self.names_table):
                    self.names_table.selectRow(idx)
                break
        self._sync_selection_edit_state(populate_editor=True)
        self._set_status(f"Saved '{name}'.")
        self.names_updated.emit()
        return True

    def delete_selected(self) -> bool:
        """Delete the currently selected Defined Name via an undoable bridge command."""
        entry = self._selected_entry()
        if entry is None:
            self._set_status("Select a defined name to delete.", error=True)
            return False
        name, scope, _ref, _comment = entry
        try:
            self._bridge.delete_defined_name(name, scope=scope)
        except ValueError as exc:
            self._set_status(str(exc), error=True)
            return False
        self._mode = "idle"
        self._editing_original = None
        self._editor_dirty = False
        self.refresh()
        self._set_status(f"Deleted '{name}'.")
        self.names_updated.emit()
        return True
