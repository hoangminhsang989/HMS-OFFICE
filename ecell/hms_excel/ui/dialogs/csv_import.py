"""Office16-styled CSV / TSV Import & Encoding Preview dialog."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import QSignalBlocker, Qt, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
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

_ENCODING_CHOICES: list[tuple[str, str]] = [
    ("Auto-detect", "auto"),
    ("UTF-8", "utf-8"),
    ("UTF-8 with BOM", "utf-8-bom"),
    ("UTF-16 LE", "utf-16le"),
    ("UTF-16 BE", "utf-16be"),
    ("Vietnamese (Windows-1258)", "windows-1258"),
    ("Western European (Windows-1252)", "windows-1252"),
]

_DELIMITER_CHOICES: list[tuple[str, str]] = [
    ("Auto-detect", "auto"),
    ("Comma (,)", ","),
    ("Semicolon (;)", ";"),
    ("Tab (\\t)", "\t"),
    ("Pipe (|)", "|"),
    ("Space ( )", " "),
    ("Custom...", "custom"),
]


class CsvImportDialog(QDialog):
    """Interactive CSV / TSV import dialog with live encoding and delimiter preview."""

    file_imported = Signal(str)

    def __init__(
        self,
        bridge: WorkbookBridge,
        path: str | Path | None = None,
        parent: QWidget | None = None,
        *,
        raw_bytes: bytes | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._file_path: Path | None = Path(path) if path is not None else None
        self._raw_bytes: bytes | None = raw_bytes
        self._preview_rows: list[list[str]] = []
        self._detected_encoding: str = "utf-8"
        self._detected_delimiter: str = ","

        self.setWindowTitle("Import CSV / TSV Data")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(620, 440)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QLabel {{ color: {CELL_TEXT_COLOR}; }}"
            f"QLineEdit, QComboBox {{ background-color: #FFFFFF; border: 1px solid {GRID_LINE_COLOR}; padding: 4px 6px; border-radius: 2px; }}"
            f"QLineEdit:focus, QComboBox:focus {{ border-color: {EXCEL_GREEN}; }}"
            f"QPushButton {{ background-color: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR}; padding: 5px 14px; border-radius: 2px; }}"
            f"QPushButton:hover {{ background-color: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; }}"
            f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QPushButton#primaryBtn:hover {{ background-color: {EXCEL_GREEN_DARK}; }}"
            f"QTableWidget {{ gridline-color: {GRID_LINE_COLOR}; border: 1px solid {GRID_LINE_COLOR}; background: #FFFFFF; }}"
            f"QHeaderView::section {{ background: {HEADER_BG_COLOR}; color: {CELL_TEXT_COLOR}; border: none; border-right: 1px solid {GRID_LINE_COLOR}; border-bottom: 1px solid {GRID_LINE_COLOR}; padding: 3px 6px; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(14, 12, 14, 12)
        root.setSpacing(10)

        file_row = QHBoxLayout()
        file_row.setSpacing(6)
        file_row.addWidget(QLabel("File:", self))
        self.file_path_edit = QLineEdit(self)
        self.file_path_edit.setPlaceholderText("Path to .csv or .tsv file")
        if self._file_path is not None:
            self.file_path_edit.setText(str(self._file_path))
        self.browse_btn = QPushButton("Browse...", self)
        self.browse_btn.clicked.connect(self._on_browse_clicked)
        file_row.addWidget(self.file_path_edit, 1)
        file_row.addWidget(self.browse_btn)
        root.addLayout(file_row)

        opts = QFormLayout()
        opts.setSpacing(8)

        self.encoding_combo = QComboBox(self)
        for label, code in _ENCODING_CHOICES:
            self.encoding_combo.addItem(label, code)
        opts.addRow("File Origin (Encoding):", self.encoding_combo)

        delim_row = QHBoxLayout()
        delim_row.setSpacing(6)
        self.delimiter_combo = QComboBox(self)
        for label, val in _DELIMITER_CHOICES:
            self.delimiter_combo.addItem(label, val)
        self.custom_delimiter_edit = QLineEdit(self)
        self.custom_delimiter_edit.setMaxLength(1)
        self.custom_delimiter_edit.setFixedWidth(48)
        self.custom_delimiter_edit.setPlaceholderText("Char")
        self.custom_delimiter_edit.setEnabled(False)
        delim_row.addWidget(self.delimiter_combo, 1)
        delim_row.addWidget(self.custom_delimiter_edit)
        opts.addRow("Delimiter:", delim_row)
        root.addLayout(opts)

        self.detected_info_label = QLabel("", self)
        self.detected_info_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.detected_info_label)

        self.preview_table = QTableWidget(0, 0, self)
        self.preview_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.preview_table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.preview_table.verticalHeader().setVisible(True)
        self.preview_table.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.Interactive
        )
        root.addWidget(self.preview_table, 1)

        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.status_label)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        self.import_btn = QPushButton("Import", self)
        self.import_btn.setObjectName("primaryBtn")
        self.import_btn.setDefault(True)
        self.cancel_btn = QPushButton("Cancel", self)
        btn_row.addWidget(self.import_btn)
        btn_row.addWidget(self.cancel_btn)
        root.addLayout(btn_row)

        self.file_path_edit.editingFinished.connect(self._on_path_edited)
        self.encoding_combo.currentIndexChanged.connect(self._on_options_changed)
        self.delimiter_combo.currentIndexChanged.connect(self._on_delimiter_combo_changed)
        self.custom_delimiter_edit.textChanged.connect(self._on_options_changed)
        self.import_btn.clicked.connect(self.apply_import)
        self.cancel_btn.clicked.connect(self.reject)

        if self._file_path is not None and self._raw_bytes is None:
            self._load_preview_bytes_from_path(self._file_path)
        self.refresh_preview()

    def _load_preview_bytes_from_path(self, path: Path) -> None:
        try:
            with path.open("rb") as fh:
                self._raw_bytes = fh.read(262_144)
            self.status_label.clear()
        except OSError as exc:
            self._raw_bytes = None
            self.status_label.setText(f"Unable to read file: {exc}")

    def set_file_path(self, path: str | Path) -> None:
        self._file_path = Path(path)
        with QSignalBlocker(self.file_path_edit):
            self.file_path_edit.setText(str(self._file_path))
        self._load_preview_bytes_from_path(self._file_path)
        self.refresh_preview()

    def _on_browse_clicked(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            "Select CSV / TSV File",
            str(self._file_path.parent) if self._file_path else "",
            "CSV / TSV Files (*.csv *.tsv *.txt);;All Files (*.*)",
        )
        if chosen:
            self.set_file_path(chosen)

    def _on_path_edited(self) -> None:
        txt = self.file_path_edit.text().strip()
        if txt:
            p = Path(txt)
            if p != self._file_path:
                self._file_path = p
                self._load_preview_bytes_from_path(p)
                self.refresh_preview()

    def _on_delimiter_combo_changed(self, _idx: int) -> None:
        is_custom = self.delimiter_combo.currentData() == "custom"
        self.custom_delimiter_edit.setEnabled(is_custom)
        self.refresh_preview()

    def _on_options_changed(self, *_args) -> None:
        self.refresh_preview()

    def selected_encoding(self) -> str:
        val = self.encoding_combo.currentData()
        return str(val) if isinstance(val, str) else "auto"

    def selected_delimiter(self) -> str | None:
        val = self.delimiter_combo.currentData()
        if val == "auto":
            return None
        if val == "custom":
            txt = self.custom_delimiter_edit.text()
            return txt[0] if txt else None
        return str(val) if isinstance(val, str) and val else None

    def detected_encoding(self) -> str:
        return self._detected_encoding

    def detected_delimiter(self) -> str:
        return self._detected_delimiter

    def preview_rows(self) -> list[list[str]]:
        return [list(r) for r in self._preview_rows]

    def refresh_preview(self) -> None:
        if self._raw_bytes is None:
            self._preview_rows = []
            self.preview_table.setRowCount(0)
            self.preview_table.setColumnCount(0)
            self.detected_info_label.setText("Select a CSV or TSV file to preview.")
            return

        enc = self.selected_encoding()
        delim = self.selected_delimiter()
        try:
            actual_enc, actual_delim, rows = self._bridge.preview_csv_bytes(
                self._raw_bytes,
                encoding=enc,
                delimiter=delim,
                max_rows=50,
            )
        except ValueError as exc:
            self.status_label.setText(str(exc))
            return

        self._detected_encoding = actual_enc
        self._detected_delimiter = actual_delim
        self._preview_rows = rows
        delim_disp = "\\t" if actual_delim == "\t" else repr(actual_delim)
        self.detected_info_label.setText(
            f"Encoding: {actual_enc} | Delimiter: {delim_disp} | Preview rows: {len(rows)}"
        )

        max_cols = max((len(r) for r in rows), default=0)
        with QSignalBlocker(self.preview_table):
            self.preview_table.setRowCount(len(rows))
            self.preview_table.setColumnCount(max_cols)
            self.preview_table.setHorizontalHeaderLabels(
                [f"Column {i + 1}" for i in range(max_cols)]
            )
            for r_idx, row in enumerate(rows):
                for c_idx in range(max_cols):
                    val = row[c_idx] if c_idx < len(row) else ""
                    self.preview_table.setItem(r_idx, c_idx, QTableWidgetItem(val))
        self.status_label.clear()

    def apply_import(self) -> bool:
        enc = self.selected_encoding()
        delim = self.selected_delimiter()
        try:
            if self._file_path is not None:
                if not self._file_path.is_file():
                    self.status_label.setText(f"File not found: {self._file_path}")
                    return False
                self._bridge.import_csv(
                    self._file_path,
                    encoding=enc,
                    delimiter=delim,
                )
                self.file_imported.emit(str(self._file_path))
            elif self._raw_bytes is not None:
                self._bridge.import_csv_bytes(
                    self._raw_bytes,
                    encoding=enc,
                    delimiter=delim,
                )
                self.file_imported.emit("")
            else:
                self.status_label.setText("No file selected to import.")
                return False
        except (OSError, ValueError) as exc:
            self.status_label.setText(str(exc))
            return False

        self.accept()
        return True
