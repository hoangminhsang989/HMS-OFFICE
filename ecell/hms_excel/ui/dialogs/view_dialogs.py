"""View dialogs for Custom Views, Watch Window, and Arrange Windows."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QDialog,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
)

from hms_excel.bridge import WorkbookBridge, coord_to_a1, parse_a1_or_range


class CustomViewsDialog(QDialog):
    """Manage named Custom Views (View -> Workbook Views -> Custom Views)."""

    view_applied = Signal(str)

    def __init__(
        self,
        bridge: WorkbookBridge,
        *,
        sheet_ui_meta_provider: Any = None,
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._sheet_ui_meta_provider = sheet_ui_meta_provider
        self.setWindowTitle("Custom Views")
        self.resize(390, 290)

        root = QHBoxLayout(self)
        left_col = QVBoxLayout()
        left_col.addWidget(QLabel("Views:", self))
        self.views_list = QListWidget(self)
        self.views_list.setObjectName("customViewsList")
        self.views_list.itemDoubleClicked.connect(lambda _it: self.show_selected_view())
        left_col.addWidget(self.views_list, 1)

        self.info_label = QLabel("", self)
        self.info_label.setWordWrap(True)
        left_col.addWidget(self.info_label)
        root.addLayout(left_col, 1)

        btn_col = QVBoxLayout()
        self.show_btn = QPushButton("Show", self)
        self.show_btn.setObjectName("customViewShowBtn")
        self.show_btn.clicked.connect(self.show_selected_view)
        self.add_btn = QPushButton("Add...", self)
        self.add_btn.setObjectName("customViewAddBtn")
        self.add_btn.clicked.connect(self.prompt_add_view)
        self.delete_btn = QPushButton("Delete", self)
        self.delete_btn.setObjectName("customViewDeleteBtn")
        self.delete_btn.clicked.connect(self.delete_selected_view)
        self.close_btn = QPushButton("Close", self)
        self.close_btn.clicked.connect(self.accept)

        btn_col.addWidget(self.show_btn)
        btn_col.addWidget(self.add_btn)
        btn_col.addWidget(self.delete_btn)
        btn_col.addStretch(1)
        btn_col.addWidget(self.close_btn)
        root.addLayout(btn_col)

        self.views_list.currentRowChanged.connect(self._update_buttons)
        self._bridge.custom_views_changed.connect(self.refresh)
        self.refresh()

    def refresh(self) -> None:
        cur_name = self.selected_view_name()
        self.views_list.clear()
        for cv in self._bridge.list_custom_views():
            name = str(cv.get("name", ""))
            item = QListWidgetItem(name, self.views_list)
            item.setData(Qt.ItemDataRole.UserRole, cv)
        if cur_name:
            for idx in range(self.views_list.count()):
                if self.views_list.item(idx).text() == cur_name:
                    self.views_list.setCurrentRow(idx)
                    break
        if self.views_list.currentRow() < 0 and self.views_list.count() > 0:
            self.views_list.setCurrentRow(0)
        self._update_buttons()

    def selected_view_name(self) -> str | None:
        item = self.views_list.currentItem()
        return item.text() if item is not None else None

    def _update_buttons(self) -> None:
        item = self.views_list.currentItem()
        has_sel = item is not None
        self.show_btn.setEnabled(has_sel)
        self.delete_btn.setEnabled(has_sel)
        if item is not None:
            cv = item.data(Qt.ItemDataRole.UserRole) or {}
            inc_p = "Yes" if cv.get("include_print_settings", True) else "No"
            inc_h = "Yes" if cv.get("include_hidden_rows_cols_filter", True) else "No"
            self.info_label.setText(
                f"Active Sheet: {cv.get('active_sheet', '')} | Print: {inc_p} | Hidden/Filter: {inc_h}"
            )
        else:
            self.info_label.setText("No custom views saved in this workbook.")

    def add_view(
        self,
        name: str,
        *,
        include_print_settings: bool = True,
        include_hidden_rows_cols_filter: bool = True,
    ) -> bool:
        clean = name.strip()
        if not clean:
            return False
        meta = self._sheet_ui_meta_provider() if callable(self._sheet_ui_meta_provider) else None
        try:
            self._bridge.save_custom_view(
                clean,
                include_print_settings=include_print_settings,
                include_hidden_rows_cols_filter=include_hidden_rows_cols_filter,
                sheet_ui_meta=meta,
            )
            self.refresh()
            return True
        except ValueError as exc:
            QMessageBox.warning(self, "Custom Views", str(exc))
            return False

    def prompt_add_view(self) -> None:
        dlg = QDialog(self)
        dlg.setWindowTitle("Add View")
        v = QVBoxLayout(dlg)
        v.addWidget(QLabel("Name:", dlg))
        name_edit = QLineEdit(dlg)
        name_edit.setObjectName("customViewNameEdit")
        v.addWidget(name_edit)
        chk_print = QCheckBox("Print settings", dlg)
        chk_print.setChecked(True)
        chk_hidden = QCheckBox("Hidden rows, columns and filter settings", dlg)
        chk_hidden.setChecked(True)
        v.addWidget(chk_print)
        v.addWidget(chk_hidden)
        row = QHBoxLayout()
        row.addStretch(1)
        ok_b = QPushButton("OK", dlg)
        ok_b.clicked.connect(dlg.accept)
        cancel_b = QPushButton("Cancel", dlg)
        cancel_b.clicked.connect(dlg.reject)
        row.addWidget(ok_b)
        row.addWidget(cancel_b)
        v.addLayout(row)
        if dlg.exec() == int(QDialog.DialogCode.Accepted):
            self.add_view(
                name_edit.text(),
                include_print_settings=chk_print.isChecked(),
                include_hidden_rows_cols_filter=chk_hidden.isChecked(),
            )

    def show_selected_view(self) -> None:
        name = self.selected_view_name()
        if not name:
            return
        try:
            self._bridge.show_custom_view(name)
            self.view_applied.emit(name)
            self.accept()
        except ValueError as exc:
            QMessageBox.warning(self, "Custom Views", str(exc))

    def delete_selected_view(self) -> None:
        name = self.selected_view_name()
        if not name:
            return
        try:
            self._bridge.delete_custom_view(name)
            self.refresh()
        except ValueError as exc:
            QMessageBox.warning(self, "Custom Views", str(exc))


class WatchWindowDialog(QDialog):
    """Modeless Excel Watch Window monitoring cell values and formulas across sheets."""

    jump_requested = Signal(str, int, int)

    def __init__(self, bridge: WorkbookBridge, parent: Any = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._watches: list[tuple[str, int, int]] = []
        self.setWindowTitle("Watch Window")
        self.setModal(False)
        self.resize(620, 240)

        root = QVBoxLayout(self)
        root.setContentsMargins(8, 8, 8, 8)
        root.setSpacing(6)

        bar = QHBoxLayout()
        self.add_btn = QPushButton("Add Watch...", self)
        self.add_btn.setObjectName("watchAddBtn")
        self.add_btn.clicked.connect(self.prompt_add_watch)
        self.delete_btn = QPushButton("Delete Watch", self)
        self.delete_btn.setObjectName("watchDeleteBtn")
        self.delete_btn.clicked.connect(self.delete_selected_watch)
        bar.addWidget(self.add_btn)
        bar.addWidget(self.delete_btn)
        bar.addStretch(1)
        root.addLayout(bar)

        self.table = QTableWidget(0, 6, self)
        self.table.setObjectName("watchWindowTable")
        self.table.setHorizontalHeaderLabels(["Book", "Sheet", "Name", "Cell", "Value", "Formula"])
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.verticalHeader().setVisible(False)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.cellDoubleClicked.connect(self._on_row_double_clicked)
        root.addWidget(self.table, 1)

        self._bridge_connections: list[tuple[Any, Any]] = []
        pairs = (
            (self._bridge.cells_changed, self._on_bridge_refresh),
            (self._bridge.cell_committed, self._on_bridge_refresh),
            (self._bridge.range_committed, self._on_bridge_refresh),
            (self._bridge.sheet_changed, self._on_bridge_refresh),
            (self._bridge.sheets_modified, self._on_bridge_refresh),
            (self._bridge.sheet_renamed, self._on_sheet_renamed),
            (self._bridge.workbook_reset, self._on_bridge_refresh),
        )
        for sig, slot in pairs:
            sig.connect(slot)
            self._bridge_connections.append((sig, slot))
        self.refresh()

    def _on_bridge_refresh(self, *_args: Any) -> None:
        try:
            self.refresh()
        except RuntimeError:
            self._disconnect_bridge_signals()

    def _disconnect_bridge_signals(self) -> None:
        for sig, slot in self._bridge_connections:
            try:
                sig.disconnect(slot)
            except (RuntimeError, TypeError):
                pass
        self._bridge_connections.clear()

    def closeEvent(self, event: Any) -> None:
        self._disconnect_bridge_signals()
        super().closeEvent(event)

    def _on_sheet_renamed(self, old_name: str, new_name: str) -> None:
        self._watches = [
            (new_name if s.lower() == old_name.lower() else s, r, c)
            for s, r, c in self._watches
        ]
        self.refresh()

    def watch_items(self) -> list[tuple[str, int, int]]:
        return list(self._watches)

    def add_watch(self, ref_or_sheet: str | None = None, row: int | None = None, col: int | None = None) -> int:
        added = 0
        if row is not None and col is not None:
            sheet = ref_or_sheet or self._bridge.active_sheet()
            key = (sheet, int(row), int(col))
            if key not in self._watches:
                self._watches.append(key)
                added = 1
        else:
            if ref_or_sheet:
                ts, _ac, ranges = self._bridge.resolve_reference_targets(ref_or_sheet)
            else:
                ts = self._bridge.active_sheet()
                ranges = self._bridge.selection_ranges()
            for r0, c0, r1, c1 in ranges:
                count = (r1 - r0 + 1) * (c1 - c0 + 1)
                if count > 64:
                    r1 = min(r1, r0 + 7)
                    c1 = min(c1, c0 + 7)
                for r in range(r0, r1 + 1):
                    for c in range(c0, c1 + 1):
                        key = (ts, r, c)
                        if key not in self._watches:
                            self._watches.append(key)
                            added += 1
        self.refresh()
        return added

    def prompt_add_watch(self) -> None:
        sheet = self._bridge.active_sheet()
        r0, c0, r1, c1 = self._bridge.selection_range()
        default_ref = (
            f"{sheet}!{coord_to_a1(r0, c0)}"
            if (r0, c0) == (r1, c1)
            else f"{sheet}!{coord_to_a1(r0, c0)}:{coord_to_a1(r1, c1)}"
        )
        text, ok = QInputDialog.getText(
            self,
            "Add Watch",
            "Select cells to watch:",
            QLineEdit.EchoMode.Normal,
            default_ref,
        )
        if not ok or not text.strip():
            return
        try:
            self.add_watch(text.strip())
        except ValueError as exc:
            QMessageBox.warning(self, "Watch Window", str(exc))

    def delete_selected_watch(self) -> None:
        row_idx = self.table.currentRow()
        if 0 <= row_idx < len(self._watches):
            self._watches.pop(row_idx)
            self.refresh()

    def _cell_defined_name(self, sheet: str, row: int, col: int) -> str:
        target_a1 = coord_to_a1(row, col)
        for nm_name, scope, form_raw, _comment in self._bridge.list_defined_names():
            form = str(form_raw or "").lstrip("=").strip()
            if scope and str(scope).lower() != sheet.lower():
                continue
            ref_sheet = sheet
            coord_part = form
            if "!" in form:
                sp, coord_part = form.split("!", 1)
                sp = sp.strip().strip("'")
                if sp:
                    ref_sheet = sp
            if ref_sheet.lower() != sheet.lower():
                continue
            try:
                r0, c0, r1, c1 = parse_a1_or_range(coord_part.replace("$", ""))
                if r0 == r1 == row and c0 == c1 == col:
                    return str(nm_name or "")
            except ValueError:
                if coord_part.replace("$", "").upper() == target_a1:
                    return str(nm_name or "")
        return ""

    def refresh(self) -> None:
        book_path = self._bridge.current_file_path
        book_name = Path(book_path).name if book_path else "Book1"
        sheets_lower = {s.lower(): s for s in self._bridge.sheet_names()}
        valid_watches: list[tuple[str, int, int]] = []
        for s, r, c in self._watches:
            real_s = sheets_lower.get(s.lower())
            if real_s is not None:
                valid_watches.append((real_s, r, c))
        self._watches = valid_watches

        self.table.setRowCount(len(self._watches))
        for idx, (sheet, r, c) in enumerate(self._watches):
            val_txt = self._bridge.get_cell_display(r, c, sheet=sheet)
            formula_txt = self._bridge.get_cell_formula(r, c, sheet=sheet) or ""
            def_name = self._cell_defined_name(sheet, r, c)
            row_vals = (book_name, sheet, def_name, coord_to_a1(r, c), val_txt, formula_txt)
            for col_i, txt in enumerate(row_vals):
                self.table.setItem(idx, col_i, QTableWidgetItem(txt))
        self.delete_btn.setEnabled(bool(self._watches))

    def _on_row_double_clicked(self, row_idx: int, _col_idx: int) -> None:
        if 0 <= row_idx < len(self._watches):
            sheet, r, c = self._watches[row_idx]
            self.jump_requested.emit(sheet, r, c)


class ArrangeWindowsDialog(QDialog):
    """Modal Arrange Windows dialog (Tiled / Horizontal / Vertical / Cascade)."""

    def __init__(self, parent: Any = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Arrange Windows")
        self.resize(260, 195)

        root = QVBoxLayout(self)
        root.addWidget(QLabel("Arrange:", self))
        self.rb_tiled = QRadioButton("Tiled", self)
        self.rb_horizontal = QRadioButton("Horizontal", self)
        self.rb_vertical = QRadioButton("Vertical", self)
        self.rb_cascade = QRadioButton("Cascade", self)
        self.rb_tiled.setChecked(True)
        for rb in (self.rb_tiled, self.rb_horizontal, self.rb_vertical, self.rb_cascade):
            root.addWidget(rb)

        self.chk_active_wb = QCheckBox("Windows of active workbook", self)
        root.addWidget(self.chk_active_wb)

        row = QHBoxLayout()
        row.addStretch(1)
        ok_b = QPushButton("OK", self)
        ok_b.clicked.connect(self.accept)
        cancel_b = QPushButton("Cancel", self)
        cancel_b.clicked.connect(self.reject)
        row.addWidget(ok_b)
        row.addWidget(cancel_b)
        root.addLayout(row)

    def selected_mode(self) -> str:
        if self.rb_horizontal.isChecked():
            return "horizontal"
        if self.rb_vertical.isChecked():
            return "vertical"
        if self.rb_cascade.isChecked():
            return "cascade"
        return "tiled"

    def active_workbook_only(self) -> bool:
        return self.chk_active_wb.isChecked()
