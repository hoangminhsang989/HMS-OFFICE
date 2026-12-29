"""Office16-styled Help, Keyboard Shortcuts, and About HMS-ECELL dialog."""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont, QIcon
from PySide6.QtWidgets import (
    QAbstractItemView,
    QDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QPushButton,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from hms_excel_core import MAX_COLS, MAX_ROWS
from hms_excel.ui.icon_engine import branding_asset_path, create_hero_banner, render_svg_pixmap
from hms_excel.ui.localize import say
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    EXCEL_GREEN,
    EXCEL_GREEN_DARK,
    GRID_BG_COLOR,
    GRID_LINE_COLOR,
    HEADER_BG_COLOR,
    SUBTLE_TEXT_COLOR,
    UI_FONT_FAMILY,
    UI_FONT_PT,
)

_SHORTCUT_ROWS: tuple[tuple[str, str, str], ...] = (
    ("Help", "F1", "Open HMS-ECELL Help topics"),
    ("Clipboard", "Ctrl+C / Ctrl+X / Ctrl+V", "Copy / Cut / Paste (formulas & formats)"),
    ("Clipboard", "Ctrl+Alt+V", "Paste Special (Values, Formulas, Formats, Transpose, Ops)"),
    ("Navigation", "Arrow keys / Tab / Enter", "Move active cell or commit edit"),
    ("Navigation", "End, Arrow / F8", "End Mode jump / Toggle Extend Selection mode"),
    ("Navigation", "Shift+F8", "Toggle Add or Remove Selection mode"),
    ("Navigation", "Alt+; / Ctrl+Shift+8", "Select Visible Cells Only / Current Region (Ctrl+*)"),
    ("Navigation", "Alt+PageUp / Alt+PageDown", "Scroll left / right one viewport"),
    ("Navigation", "Ctrl+Backspace", "Scroll active cell back into view"),
    ("Navigation", "Ctrl+PageUp / Ctrl+PageDown", "Switch to previous / next worksheet"),
    ("Navigation", "Alt+Down", "Open Data Validation / AutoFilter / Pick From List dropdown"),
    ("Navigation", "Ctrl+G / F5", "Go To / Go To Special"),
    ("Navigation", "Ctrl+Space / Shift+Space", "Select entire column / row"),
    ("Navigation", "Shift+F10", "Open context menu at active cell"),
    ("Editing", "F2", "Edit active cell (or toggle cell edit mode)"),
    ("Editing", "Alt+Enter", "Insert new line inside cell"),
    ("Editing", "Ctrl+Enter", "Fill all selected cells with current entry"),
    ("Editing", "Ctrl+Shift+U", "Expand / collapse Formula Bar"),
    ("Editing", "F4 (in formula)", "Cycle reference style (A1 -> $A$1 -> A$1 -> $A1)"),
    ("Editing", "Ctrl+Y", "Redo last undone action"),
    ("Editing", "Ctrl+; / Ctrl+Shift+;", "Insert current date / current time"),
    ("Editing", "Ctrl+' / Ctrl+Shift+\"", "Copy formula / value from cell above"),
    ("Editing", "Ctrl+K", "Insert or Edit Hyperlink"),
    ("Editing", "Ctrl+D / Ctrl+R", "Fill Down / Fill Right"),
    ("Editing", "Ctrl+E", "Flash Fill"),
    ("Editing", "Double-click fill handle", "Auto-fill down to adjacent data extent"),
    ("Editing", "Alt+=", "AutoSum"),
    ("Navigation", "Alt / F10", "Toggle Ribbon KeyTips badges"),
    ("Editing", "Right-drag border", "Open Move/Copy/Values/Formats/Link menu"),
    ("Sheets", "Ctrl+Drag tab", "Duplicate worksheet to drop position"),
    ("Sheets", "Shift+F11", "Insert new worksheet"),
    ("Formatting", "Ctrl+1", "Open Format Cells dialog"),
    ("Formatting", "Ctrl+Shift+F / Ctrl+Shift+P", "Focus Ribbon Font / Font Size selector"),
    ("Formatting", "Ctrl+B / I / U / 5", "Bold / Italic / Underline / Strikethrough"),
    ("Formatting", "Ctrl+Shift+1 / 4 / 5", "Number (#,##0.00) / Currency / Percentage format"),
    ("Rows & Cols", "Ctrl+9 / Ctrl+Shift+9", "Hide / Unhide selected rows"),
    ("Rows & Cols", "Ctrl+0 / Ctrl+Shift+0", "Hide / Unhide selected columns"),
    ("Formulas", "F3", "Paste Defined Name or Table into formula"),
    ("Formulas", "Shift+F3 / Ctrl+F3", "Insert Function / Name Manager"),
    ("Formulas", "Ctrl+[ / Ctrl+]", "Select Direct Precedents / Direct Dependents"),
    ("Formulas", "Ctrl+` / Ctrl+~ / F9", "Show Formulas / Recalculate Workbook"),
    ("Formulas", "Shift+F9 / Ctrl+Alt+F9", "Calculate Active Sheet / Calculate All Formulas"),
    ("View", "Ctrl+F1", "Collapse or expand the Ribbon toolbar"),
    ("Review", "Shift+F2", "Insert or Edit Cell Comment/Note"),
    ("Developer", "Alt+F8 / Alt+F11", "Automation Console / VBA Inspector"),
    ("File", "Ctrl+N / Ctrl+O / Ctrl+S / F12", "New / Open / Save / Save As"),
)


class HelpDialog(QDialog):
    """Tabbed Help Topics, Searchable Keyboard Shortcuts, and About HMS-ECELL dialog."""

    def __init__(
        self,
        initial_tab: str = "topics",
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("HMS-ECELL Help")
        if parent is not None and not parent.windowIcon().isNull():
            self.setWindowIcon(parent.windowIcon())
        else:
            mark_path = branding_asset_path("hms_ecell_mark.svg")
            if mark_path is not None:
                ico = QIcon()
                ico.addPixmap(render_svg_pixmap(mark_path, 32, 32, dpr=2.0))
                self.setWindowIcon(ico)
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.resize(620, 440)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QTabWidget::pane {{ border: 1px solid {GRID_LINE_COLOR}; background: #FFFFFF; padding: 8px; }}"
            f"QTabBar::tab {{ background: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR}; padding: 6px 14px; margin-right: 2px; }}"
            f"QTabBar::tab:selected {{ background: #FFFFFF; color: {EXCEL_GREEN}; border-bottom: 2px solid {EXCEL_GREEN}; font-weight: 600; }}"
            f"QLineEdit {{ background: #FFFFFF; border: 1px solid {GRID_LINE_COLOR}; padding: 4px 8px; border-radius: 2px; }}"
            f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; border: 1px solid {EXCEL_GREEN_DARK}; padding: 5px 16px; border-radius: 2px; font-weight: 600; }}"
            f"QPushButton#primaryBtn:hover {{ background-color: {EXCEL_GREEN_DARK}; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        self.tabs = QTabWidget(self)

        # Tab 0: Help Topics
        topics_tab = QWidget(self.tabs)
        t_layout = QVBoxLayout(topics_tab)
        t_layout.setSpacing(8)
        heading = QLabel("HMS-ECELL Spreadsheet Engine", topics_tab)
        heading.setFont(QFont(UI_FONT_FAMILY, 12, QFont.Weight.Bold))
        heading.setStyleSheet(f"color: {EXCEL_GREEN};")
        t_layout.addWidget(heading)
        body = QLabel(
            "<ul>"
            "<li><b>Formulas &amp; Recalc:</b> Dynamic arrays, XLOOKUP/LET/LAMBDA, multi-threaded Rust DAG engine, Evaluate Formula step tracer, Goal Seek.</li>"
            "<li><b>Hyperlinks &amp; Navigation:</b> =HYPERLINK(url, [text]), Ctrl+K link editor, Name Box cross-sheet/Table/DefinedName jumps, Ctrl+Click activation.</li>"
            "<li><b>Clipboard &amp; Fill:</b> Rich Copy/Cut marquee with formula shifting, Ctrl+Alt+V Paste Special (Values/Formulas/Formats/Ops/Transpose), Fill Handle &amp; Flash Fill.</li>"
            "<li><b>Data &amp; BI:</b> Tables (Ctrl+T), AutoFilter, Multi-column Sort, Validation, Conditional Formatting, Charts, PivotTables &amp; Slicers.</li>"
            "<li><b>Workbooks &amp; Printing:</b> Lossless OOXML (.xlsx/.xlsm), BIFF8 (.xls), BIFF12 (.xlsb), AES-256 encryption, WYSIWYG Print Engine &amp; Vector PDF.</li>"
            "</ul>",
            topics_tab,
        )
        body.setWordWrap(True)
        body.setTextFormat(Qt.TextFormat.RichText)
        t_layout.addWidget(body)
        t_layout.addStretch(1)
        self.tabs.addTab(topics_tab, "Help Topics")

        # Tab 1: Keyboard Shortcuts
        sc_tab = QWidget(self.tabs)
        sc_layout = QVBoxLayout(sc_tab)
        sc_layout.setSpacing(6)
        self.filter_edit = QLineEdit(sc_tab)
        self.filter_edit.setPlaceholderText("Filter shortcuts (e.g. Ctrl, Paste, Link, Formula)...")
        self.filter_edit.textChanged.connect(self._filter_shortcuts)
        sc_layout.addWidget(self.filter_edit)

        self.shortcut_table = QTableWidget(len(_SHORTCUT_ROWS), 3, sc_tab)
        self.shortcut_table.setHorizontalHeaderLabels(["Category", "Shortcut", "Action"])
        self.shortcut_table.verticalHeader().setVisible(False)
        self.shortcut_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.shortcut_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        header = self.shortcut_table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        for row_idx, (cat, keys, desc) in enumerate(_SHORTCUT_ROWS):
            self.shortcut_table.setItem(row_idx, 0, QTableWidgetItem(say(cat)))
            self.shortcut_table.setItem(row_idx, 1, QTableWidgetItem(keys))
            self.shortcut_table.setItem(row_idx, 2, QTableWidgetItem(say(desc)))
        sc_layout.addWidget(self.shortcut_table)
        self.tabs.addTab(sc_tab, "Keyboard Shortcuts")

        # Tab 2: About
        about_tab = QWidget(self.tabs)
        a_layout = QVBoxLayout(about_tab)
        a_layout.setSpacing(10)

        self.about_hero_banner = create_hero_banner(
            "HMS-ECELL",
            "Desktop Spreadsheet Architecture",
            about_tab,
            width=480,
            height=104,
            object_name="about_hero_banner",
            title_pt=13.0,
        )
        a_layout.addWidget(self.about_hero_banner)

        title_lbl = QLabel("HMS-ECELL Desktop Spreadsheet", about_tab)
        title_lbl.setFont(QFont(UI_FONT_FAMILY, 13, QFont.Weight.Bold))
        title_lbl.setStyleSheet(f"color: {EXCEL_GREEN};")
        a_layout.addWidget(title_lbl)
        sub_lbl = QLabel(
            f"Sparse {MAX_ROWS:,} rows x {MAX_COLS:,} columns Rust + PySide6 Engine",
            about_tab,
        )
        sub_lbl.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        a_layout.addWidget(sub_lbl)

        detail_lbl = QLabel(
            "HMS-ECELL High-Speed Spreadsheet Architecture:\n"
            "- Rust core (hms_excel_core): tile storage, Rayon parallel formula DAG, OOXML/BIFF8/BIFF12/ODS, VBA & XLL host\n"
            "- PySide6 DirectWrite desktop shell: Ribbon, FormulaBar, GridCanvas, WYSIWYG Print/PDF, Win32 COM Automation",
            about_tab,
        )
        detail_lbl.setWordWrap(True)
        a_layout.addWidget(detail_lbl)
        a_layout.addStretch(1)
        self.tabs.addTab(about_tab, "About")

        root.addWidget(self.tabs)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        close_btn = QPushButton("Close", self)
        close_btn.setObjectName("primaryBtn")
        close_btn.clicked.connect(self.accept)
        btn_row.addWidget(close_btn)
        root.addLayout(btn_row)

        tab_map = {"topics": 0, "shortcuts": 1, "about": 2}
        self.tabs.setCurrentIndex(tab_map.get(initial_tab.lower(), 0))

    def _filter_shortcuts(self, query: str) -> None:
        q = query.strip().lower()
        for row_idx, (cat, keys, desc) in enumerate(_SHORTCUT_ROWS):
            match = not q or q in cat.lower() or q in keys.lower() or q in desc.lower()
            self.shortcut_table.setRowHidden(row_idx, not match)
