"""Office16-styled Native XLL Add-In Manager dialog."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtCore import QSignalBlocker, Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge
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


class XllManagerDialog(QDialog):
    """Manager dialog for loading, inspecting, and unloading native Win64 ``.xll`` add-ins."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._addins: list[dict[str, Any]] = []

        self.setWindowTitle("HMS-ECELL XLL Add-Ins Manager")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.resize(800, 520)
        self.setMinimumSize(640, 420)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QLabel {{ color: {CELL_TEXT_COLOR}; }}"
            f"QLineEdit {{ background-color: #FFFFFF; border: 1px solid {GRID_LINE_COLOR}; padding: 4px 6px; border-radius: 2px; }}"
            f"QLineEdit:focus {{ border-color: {EXCEL_GREEN}; }}"
            f"QPushButton {{ background-color: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR}; padding: 5px 12px; border-radius: 2px; }}"
            f"QPushButton:hover:enabled {{ background-color: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; }}"
            f"QPushButton:disabled {{ color: #9A9A9A; }}"
            f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QPushButton#primaryBtn:hover:enabled {{ background-color: {EXCEL_GREEN_DARK}; }}"
            f"QTableWidget {{ gridline-color: {GRID_LINE_COLOR}; border: 1px solid {GRID_LINE_COLOR}; background: #FFFFFF; }}"
            f"QHeaderView::section {{ background: {HEADER_BG_COLOR}; color: {CELL_TEXT_COLOR}; border: none; border-right: 1px solid {GRID_LINE_COLOR}; border-bottom: 1px solid {GRID_LINE_COLOR}; padding: 4px 6px; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        # Load / Browse / Unload bar
        bar = QHBoxLayout()
        bar.setSpacing(6)
        self.path_edit = QLineEdit(self)
        self.path_edit.setPlaceholderText("Path to 64-bit .xll or .dll add-in (x64 PE)...")
        self.browse_btn = QPushButton("Browse...", self)
        self.load_btn = QPushButton("Load .xll / .dll...", self)
        self.load_btn.setObjectName("primaryBtn")
        self.unload_btn = QPushButton("Unload", self)
        bar.addWidget(self.path_edit, 1)
        bar.addWidget(self.browse_btn)
        bar.addWidget(self.load_btn)
        bar.addWidget(self.unload_btn)
        root.addLayout(bar)

        # Inline error banner (hidden until an architecture/export/load error occurs)
        self.error_banner = QLabel("", self)
        self.error_banner.setWordWrap(True)
        self.error_banner.setVisible(False)
        self.error_banner.setStyleSheet(
            "QLabel { background-color: #FDE7E9; color: #A4262C; border: 1px solid #C42B1C; "
            "border-radius: 3px; padding: 6px 10px; font-weight: 500; }"
        )
        root.addWidget(self.error_banner)

        splitter = QSplitter(Qt.Orientation.Vertical, self)

        addins_host = QWidget(splitter)
        addins_lay = QVBoxLayout(addins_host)
        addins_lay.setContentsMargins(0, 0, 0, 0)
        addins_lay.setSpacing(4)
        addins_lay.addWidget(QLabel("Loaded XLL Add-Ins (64-bit Native & 32-bit IPC):", addins_host))
        self.addins_table = QTableWidget(0, 4, addins_host)
        self.addins_table.setHorizontalHeaderLabels(["Add-In Name", "Arch", "UDFs", "Path"])
        self.addins_table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.addins_table.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        self.addins_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.addins_table.verticalHeader().setVisible(False)
        ah = self.addins_table.horizontalHeader()
        ah.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        ah.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        ah.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        ah.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        addins_lay.addWidget(self.addins_table, 1)

        fns_host = QWidget(splitter)
        fns_lay = QVBoxLayout(fns_host)
        fns_lay.setContentsMargins(0, 0, 0, 0)
        fns_lay.setSpacing(4)
        fns_lay.addWidget(QLabel("Registered XLL Worksheet UDFs:", fns_host))
        self.functions_table = QTableWidget(0, 6, fns_host)
        self.functions_table.setHorizontalHeaderLabels(
            ["UDF Name", "Type Text", "Thread-Safe", "Volatile", "Arguments", "Add-In"]
        )
        self.functions_table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.functions_table.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        self.functions_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.functions_table.verticalHeader().setVisible(False)
        fh = self.functions_table.horizontalHeader()
        fh.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        fh.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        fh.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        fh.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        fh.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        fh.setSectionResizeMode(5, QHeaderView.ResizeMode.ResizeToContents)
        fns_lay.addWidget(self.functions_table, 1)

        splitter.setStretchFactor(0, 1)
        splitter.setStretchFactor(1, 2)
        root.addWidget(splitter, 1)

        footer = QHBoxLayout()
        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        self.close_btn = QPushButton("Close", self)
        footer.addWidget(self.status_label, 1)
        footer.addWidget(self.close_btn)
        root.addLayout(footer)

        self.browse_btn.clicked.connect(self._on_browse_clicked)
        self.load_btn.clicked.connect(self._on_load_clicked)
        self.unload_btn.clicked.connect(self.unload_selected)
        self.path_edit.returnPressed.connect(self._on_load_clicked)
        self.addins_table.itemSelectionChanged.connect(self._populate_functions_table)
        self.close_btn.clicked.connect(self.close)
        self._bridge.xll_addins_changed.connect(self.refresh)
        self._bridge.workbook_reset.connect(self.refresh)

        self.refresh()

    def _set_status(self, message: str, *, error: bool = False) -> None:
        color = "#C42B1C" if error else SUBTLE_TEXT_COLOR
        self.status_label.setStyleSheet(f"color: {color};")
        self.status_label.setText(message)

    def _show_error_banner(self, message: str) -> None:
        self.error_banner.setText(message)
        self.error_banner.setVisible(True)
        self._set_status(message, error=True)

    def _clear_error_banner(self) -> None:
        self.error_banner.clear()
        self.error_banner.setVisible(False)

    def _on_browse_clicked(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            "Select XLL Add-In (x64 or x86)",
            self.path_edit.text().strip(),
            "XLL Add-Ins (*.xll *.dll);;All Files (*.*)",
        )
        if chosen:
            self.path_edit.setText(chosen)
            self.load_addin_path(chosen)

    def _on_load_clicked(self) -> None:
        raw_path = self.path_edit.text().strip()
        if raw_path:
            self.load_addin_path(raw_path)
            return
        self._on_browse_clicked()

    def load_addin_path(self, path: str | Path) -> bool:
        """Load an XLL add-in by file path, displaying clean inline diagnostics on rejection."""
        target = str(path).strip()
        if not target:
            self._show_error_banner("Enter or select an .xll / .dll file path.")
            return False
        try:
            info = self._bridge.load_xll_addin(target)
        except (ValueError, OSError) as exc:
            self._show_error_banner(f"Unable to load '{Path(target).name}': {exc}")
            return False
        self._clear_error_banner()
        self.refresh(select_name=str(info.get("name", "")))
        fn_cnt = len(info.get("functions", []))
        self._set_status(f"Loaded {info.get('name', Path(target).name)} ({fn_cnt} registered UDF(s)).")
        return True

    def unload_selected(self) -> bool:
        """Unload the currently selected XLL add-in."""
        row = self.addins_table.currentRow()
        if row < 0 or row >= len(self._addins):
            self._show_error_banner("Select a loaded XLL add-in to unload.")
            return False
        target = str(self._addins[row].get("name") or self._addins[row].get("path") or "")
        try:
            self._bridge.unload_xll_addin(target)
        except (ValueError, OSError) as exc:
            self._show_error_banner(f"Unable to unload '{target}': {exc}")
            return False
        self._clear_error_banner()
        self.refresh()
        self._set_status(f"Unloaded {target}.")
        return True

    def refresh(self, *, select_name: str | None = None) -> None:
        """Reload loaded XLL add-ins and registered UDF metadata."""
        self._addins = self._bridge.list_xll_addins()
        prev_row = self.addins_table.currentRow()
        target_row = 0 if self._addins else -1

        with QSignalBlocker(self.addins_table):
            self.addins_table.setRowCount(len(self._addins))
            for idx, info in enumerate(self._addins):
                name = str(info.get("name", ""))
                arch = str(info.get("arch") or "x64 (Native)")
                path = str(info.get("path", ""))
                fn_cnt = len(info.get("functions", []))
                self.addins_table.setItem(idx, 0, QTableWidgetItem(name))
                self.addins_table.setItem(idx, 1, QTableWidgetItem(arch))
                self.addins_table.setItem(idx, 2, QTableWidgetItem(str(fn_cnt)))
                self.addins_table.setItem(idx, 3, QTableWidgetItem(path))
                if select_name and name.lower() == select_name.lower():
                    target_row = idx
            if not select_name and 0 <= prev_row < len(self._addins):
                target_row = prev_row
            if target_row >= 0:
                self.addins_table.selectRow(target_row)

        self.unload_btn.setEnabled(bool(self._addins))
        self._populate_functions_table()

    def _populate_functions_table(self) -> None:
        row = self.addins_table.currentRow()
        if 0 <= row < len(self._addins):
            source_addins = [self._addins[row]]
        else:
            source_addins = list(self._addins)

        rows: list[tuple[str, dict[str, Any]]] = []
        for addin in source_addins:
            aname = str(addin.get("name", ""))
            for fn in addin.get("functions", []):
                rows.append((aname, fn))

        self.functions_table.setRowCount(len(rows))
        for idx, (aname, fn) in enumerate(rows):
            self.functions_table.setItem(idx, 0, QTableWidgetItem(str(fn.get("name", ""))))
            self.functions_table.setItem(idx, 1, QTableWidgetItem(str(fn.get("type_text", ""))))
            self.functions_table.setItem(
                idx, 2, QTableWidgetItem("Yes" if fn.get("is_thread_safe") else "No")
            )
            self.functions_table.setItem(
                idx, 3, QTableWidgetItem("Yes" if fn.get("is_volatile") else "No")
            )
            self.functions_table.setItem(idx, 4, QTableWidgetItem(str(fn.get("arg_names", ""))))
            self.functions_table.setItem(idx, 5, QTableWidgetItem(aname))
