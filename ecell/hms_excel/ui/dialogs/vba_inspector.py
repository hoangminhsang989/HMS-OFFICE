"""VBA Project Inspector, Syntax-Highlighted Editor, and Step Debugger IDE."""

from __future__ import annotations

import ast
import re
from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QRect, QSignalBlocker, QSize, Qt, Signal
from PySide6.QtGui import (
    QCloseEvent,
    QColor,
    QFont,
    QKeySequence,
    QPainter,
    QPaintEvent,
    QResizeEvent,
    QShortcut,
    QSyntaxHighlighter,
    QTextCharFormat,
    QTextCursor,
    QTextDocument,
    QTextFormat,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPlainTextEdit,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from hms_excel_core import VbaSecurityError

from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.dialogs.vba_userform_designer import VbaUserFormDesignerWidget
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
    get_palette,
)

if TYPE_CHECKING:
    from hms_excel.ui.dialogs.vba_userform_runner import VbaUserFormDialog


_VBA_KEYWORDS: frozenset[str] = frozenset(
    {
        "sub",
        "function",
        "property",
        "get",
        "let",
        "set",
        "end",
        "dim",
        "redim",
        "preserve",
        "const",
        "public",
        "private",
        "friend",
        "static",
        "as",
        "byval",
        "byref",
        "optional",
        "paramarray",
        "if",
        "then",
        "else",
        "elseif",
        "select",
        "case",
        "for",
        "to",
        "step",
        "each",
        "in",
        "next",
        "do",
        "while",
        "loop",
        "until",
        "wend",
        "exit",
        "with",
        "on",
        "error",
        "resume",
        "goto",
        "return",
        "call",
        "new",
        "me",
        "nothing",
        "true",
        "false",
        "null",
        "empty",
        "class",
        "enum",
        "implements",
        "event",
        "raiseevent",
        "withevents",
        "type",
        "option",
        "explicit",
        "unload",
        "load",
        "and",
        "or",
        "not",
        "xor",
        "mod",
        "is",
        "like",
        "debug",
        "print",
        "inputbox",
        "msgbox",
        "doevents",
        "err",
        "raise",
        "clear",
    }
)


class VbaSyntaxHighlighter(QSyntaxHighlighter):
    """Theme-aware VBA syntax highlighter (keywords, strings, comments, numbers)."""

    def __init__(self, document: QTextDocument) -> None:
        super().__init__(document)
        self._kw_fmt = QTextCharFormat()
        self._str_fmt = QTextCharFormat()
        self._cmt_fmt = QTextCharFormat()
        self._num_fmt = QTextCharFormat()
        self._refresh_formats()

    def _refresh_formats(self) -> None:
        pal = get_palette()
        is_dark = pal.is_dark
        self._kw_fmt.setForeground(QColor("#569CD6" if is_dark else "#0000CC"))
        self._kw_fmt.setFontWeight(QFont.Weight.DemiBold)
        self._str_fmt.setForeground(QColor("#CE9178" if is_dark else "#A31515"))
        self._cmt_fmt.setForeground(QColor("#6A9955" if is_dark else "#008000"))
        self._cmt_fmt.setFontItalic(True)
        self._num_fmt.setForeground(QColor("#B5CEA8" if is_dark else "#098658"))

    def highlightBlock(self, text: str) -> None:
        n = len(text)
        i = 0
        line_start_ws = True
        while i < n:
            ch = text[i]
            if ch == "'":
                self.setFormat(i, n - i, self._cmt_fmt)
                return
            if ch == '"':
                start = i
                i += 1
                while i < n:
                    if text[i] == '"':
                        if i + 1 < n and text[i + 1] == '"':
                            i += 2
                            continue
                        i += 1
                        break
                    i += 1
                self.setFormat(start, i - start, self._str_fmt)
                line_start_ws = False
                continue
            if ch.isalpha() or ch == "_":
                start = i
                i += 1
                while i < n and (text[i].isalnum() or text[i] == "_"):
                    i += 1
                word = text[start:i].lower()
                if word == "rem" and line_start_ws and (i == n or text[i].isspace()):
                    self.setFormat(start, n - start, self._cmt_fmt)
                    return
                if word in _VBA_KEYWORDS:
                    self.setFormat(start, i - start, self._kw_fmt)
                line_start_ws = False
                continue
            if ch.isdigit():
                start = i
                i += 1
                while i < n and (text[i].isdigit() or text[i] == "."):
                    i += 1
                self.setFormat(start, i - start, self._num_fmt)
                line_start_ws = False
                continue
            if not ch.isspace():
                line_start_ws = False
            i += 1


class _VbaLineGutter(QWidget):
    """Clickable line-number + red breakpoint gutter alongside ``VbaCodeEditor``."""

    def __init__(self, editor: VbaCodeEditor) -> None:
        super().__init__(editor)
        self._editor = editor

    def sizeHint(self) -> QSize:
        return QSize(self._editor.gutter_width(), 0)

    def paintEvent(self, event: QPaintEvent) -> None:
        self._editor.paint_gutter(event)

    def mousePressEvent(self, event) -> None:  # type: ignore[override]
        line = self._editor.line_at_y(int(event.position().y()))
        if line is not None:
            self._editor.toggle_breakpoint(line)
        super().mousePressEvent(event)


class VbaCodeEditor(QPlainTextEdit):
    """Code editor with clickable breakpoint gutter and yellow active debug line highlight."""

    breakpoints_changed = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._breakpoints: set[int] = set()
        self._current_line: int | None = None
        self._gutter = _VbaLineGutter(self)

        self.blockCountChanged.connect(self._update_gutter_width)
        self.updateRequest.connect(self._update_gutter_area)
        self.cursorPositionChanged.connect(self._refresh_extra_selections)
        self._update_gutter_width(0)

    def gutter_width(self) -> int:
        digits = max(2, len(str(max(1, self.blockCount()))))
        return 22 + self.fontMetrics().horizontalAdvance("9") * digits + 8

    def _update_gutter_width(self, _new_count: int) -> None:
        self.setViewportMargins(self.gutter_width(), 0, 0, 0)

    def _update_gutter_area(self, rect: QRect, dy: int) -> None:
        if dy:
            self._gutter.scroll(0, dy)
        else:
            self._gutter.update(0, rect.y(), self._gutter.width(), rect.height())
        if rect.contains(self.viewport().rect()):
            self._update_gutter_width(0)

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        cr = self.contentsRect()
        self._gutter.setGeometry(QRect(cr.left(), cr.top(), self.gutter_width(), cr.height()))

    def line_at_y(self, y: int) -> int | None:
        block = self.firstVisibleBlock()
        top = int(self.blockBoundingGeometry(block).translated(self.contentOffset()).top())
        while block.isValid():
            bottom = top + int(self.blockBoundingRect(block).height())
            if top <= y < bottom:
                return block.blockNumber() + 1
            block = block.next()
            top = bottom
        return None

    def paint_gutter(self, event: QPaintEvent) -> None:
        pal = get_palette()
        painter = QPainter(self._gutter)
        bg = QColor("#252526" if pal.is_dark else "#F3F3F3")
        painter.fillRect(event.rect(), bg)

        block = self.firstVisibleBlock()
        block_num = block.blockNumber()
        top = int(self.blockBoundingGeometry(block).translated(self.contentOffset()).top())
        bottom = top + int(self.blockBoundingRect(block).height())
        line_num_color = QColor("#858585" if pal.is_dark else "#6E7681")
        active_num_color = QColor("#FFFFFF" if pal.is_dark else "#1F2328")

        while block.isValid() and top <= event.rect().bottom():
            if block.isVisible() and bottom >= event.rect().top():
                line_no = block_num + 1
                row_h = max(14, int(self.blockBoundingRect(block).height()))
                if line_no in self._breakpoints:
                    painter.save()
                    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
                    painter.setPen(Qt.PenStyle.NoPen)
                    painter.setBrush(QColor("#C42B1C"))
                    r = 5
                    cy = top + row_h // 2
                    painter.drawEllipse(6, cy - r, r * 2, r * 2)
                    painter.restore()
                if self._current_line == line_no:
                    painter.save()
                    painter.setPen(Qt.PenStyle.NoPen)
                    painter.setBrush(QColor("#D97706"))
                    cy = top + row_h // 2
                    painter.drawRect(3, cy - 3, 4, 6)
                    painter.restore()
                painter.setPen(
                    active_num_color if self._current_line == line_no else line_num_color
                )
                painter.drawText(
                    18,
                    top,
                    self._gutter.width() - 22,
                    self.fontMetrics().height(),
                    Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter,
                    str(line_no),
                )
            block = block.next()
            top = bottom
            bottom = top + int(self.blockBoundingRect(block).height())
            block_num += 1

    def breakpoints(self) -> set[int]:
        return set(self._breakpoints)

    def set_breakpoints(self, lines: set[int]) -> None:
        self._breakpoints = {int(ln) for ln in lines if int(ln) >= 1}
        self._gutter.update()

    def toggle_breakpoint(self, line: int) -> bool:
        ln = int(line)
        if ln < 1:
            return False
        if ln in self._breakpoints:
            self._breakpoints.remove(ln)
            added = False
        else:
            self._breakpoints.add(ln)
            added = True
        self._gutter.update()
        self.breakpoints_changed.emit()
        return added

    def toggle_breakpoint_at_cursor(self) -> bool:
        line = self.textCursor().blockNumber() + 1
        return self.toggle_breakpoint(line)

    def current_line(self) -> int | None:
        return self._current_line

    def set_current_line(self, line: int | None) -> None:
        self._current_line = int(line) if line is not None and int(line) >= 1 else None
        if self._current_line is not None:
            block = self.document().findBlockByNumber(self._current_line - 1)
            if block.isValid():
                cur = self.textCursor()
                cur.setPosition(block.position())
                self.setTextCursor(cur)
                self.centerCursor()
        self._refresh_extra_selections()
        self._gutter.update()

    def _refresh_extra_selections(self) -> None:
        pal = get_palette()
        extra: list[QTextEdit.ExtraSelection] = []
        if self._current_line is not None:
            block = self.document().findBlockByNumber(self._current_line - 1)
            if block.isValid():
                sel = QTextEdit.ExtraSelection()
                sel.format.setBackground(
                    QColor("#5C4813" if pal.is_dark else "#FFF3A8")
                )
                sel.format.setProperty(QTextFormat.Property.FullWidthSelection, True)
                cur = QTextCursor(block)
                cur.clearSelection()
                sel.cursor = cur
                extra.append(sel)
        self.setExtraSelections(extra)


def _format_vba_signature(proc: dict[str, Any]) -> str:
    vis = "Public " if proc.get("is_public", True) else "Private "
    kind = str(proc.get("kind", "Function"))
    name = str(proc.get("name", ""))
    params = []
    for p in proc.get("params", []):
        prefix = ""
        if p.get("is_optional"):
            prefix += "Optional "
        prefix += "ByVal " if p.get("by_val", True) else "ByRef "
        part = f"{prefix}{p.get('name', '')}"
        if p.get("type_name"):
            part += f" As {p['type_name']}"
        params.append(part)
    sig = f"{vis}{kind} {name}({', '.join(params)})"
    ret_ty = proc.get("return_type")
    if ret_ty:
        sig += f" As {ret_ty}"
    return sig


def _parse_udf_args(raw: str) -> list[Any]:
    text = raw.strip()
    if not text:
        return []
    try:
        parsed = ast.literal_eval(f"[{text}]")
        if isinstance(parsed, list):
            return parsed
    except (SyntaxError, ValueError):
        pass
    out: list[Any] = []
    for tok in text.split(","):
        s = tok.strip()
        if not s:
            continue
        low = s.lower()
        if low == "true":
            out.append(True)
        elif low == "false":
            out.append(False)
        else:
            try:
                out.append(float(s) if "." in s else int(s))
            except ValueError:
                out.append(s.strip('"').strip("'"))
    return out


class VbaInspectorDialog(QDialog):
    """Visual Basic IDE: syntax highlighting, breakpoints, step debugger, Locals/Watch/Immediate."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._modules: list[dict[str, Any]] = []
        self._selected_module: str | None = None
        self._breakpoints_by_module: dict[str, set[int]] = {}
        self._debug_active: bool = False
        self._debug_paused_module: str | None = None
        self._debug_paused_line: int | None = None
        self._watch_exprs: list[str] = []
        self._userform_dialogs: list[VbaUserFormDialog] = []

        self.setWindowTitle("Visual Basic / VBA Project Inspector")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.resize(980, 680)
        self.setMinimumSize(760, 520)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QLabel {{ color: {CELL_TEXT_COLOR}; }}"
            f"QLineEdit, QComboBox, QListWidget, QPlainTextEdit, QTableWidget {{ background-color: #FFFFFF; border: 1px solid {GRID_LINE_COLOR}; padding: 4px 6px; border-radius: 2px; }}"
            f"QLineEdit:focus, QComboBox:focus, QPlainTextEdit:focus {{ border-color: {EXCEL_GREEN}; }}"
            f"QGroupBox {{ border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; margin-top: 8px; padding: 8px; font-weight: 600; }}"
            f"QGroupBox::title {{ subcontrol-origin: margin; left: 8px; padding: 0 4px; }}"
            f"QPushButton {{ background-color: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR}; padding: 5px 10px; border-radius: 2px; }}"
            f"QPushButton:hover:enabled {{ background-color: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; }}"
            f"QPushButton:disabled {{ color: #9A9A9A; }}"
            f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QPushButton#primaryBtn:hover:enabled {{ background-color: {EXCEL_GREEN_DARK}; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        self.project_info_label = QLabel("", self)
        self.project_info_label.setStyleSheet("font-weight: 600;")
        root.addWidget(self.project_info_label)

        splitter = QSplitter(Qt.Orientation.Horizontal, self)

        # Left pane: modules + add/remove controls
        left = QWidget(splitter)
        left_lay = QVBoxLayout(left)
        left_lay.setContentsMargins(0, 0, 0, 0)
        left_lay.setSpacing(6)

        left_lay.addWidget(QLabel("VBA Modules:", left))
        self.module_list = QListWidget(left)
        self.module_list.setMinimumWidth(210)
        left_lay.addWidget(self.module_list, 1)

        add_box = QGroupBox("Manage VBA Module", left)
        add_lay = QVBoxLayout(add_box)
        add_lay.setSpacing(5)
        self.selected_kind_label = QLabel("Selected Kind: -", add_box)
        self.selected_kind_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        self.module_name_edit = QLineEdit(add_box)
        self.module_name_edit.setPlaceholderText("e.g. CustomMod")
        self.module_kind_combo = QComboBox(add_box)
        self.module_kind_combo.addItems(["Standard", "Class", "UserForm"])
        self.module_kind_combo.setCurrentIndex(0)
        add_lay.addWidget(self.selected_kind_label)
        add_lay.addWidget(self.module_name_edit)
        add_lay.addWidget(self.module_kind_combo)

        mod_btns = QHBoxLayout()
        self.add_module_btn = QPushButton("Add Module", add_box)
        self.remove_module_btn = QPushButton("Remove", add_box)
        mod_btns.addWidget(self.add_module_btn)
        mod_btns.addWidget(self.remove_module_btn)
        add_lay.addLayout(mod_btns)
        left_lay.addWidget(add_box)

        # Right pane: metadata/procedures, debug toolbar, code editor, eval bar, bottom tabs
        right = QWidget(splitter)
        right_lay = QVBoxLayout(right)
        right_lay.setContentsMargins(0, 0, 0, 0)
        right_lay.setSpacing(6)

        meta_sig_split = QSplitter(Qt.Orientation.Horizontal, right)
        meta_host = QWidget(meta_sig_split)
        meta_lay = QVBoxLayout(meta_host)
        meta_lay.setContentsMargins(0, 0, 0, 0)
        meta_lay.setSpacing(4)
        mono = QFont("Consolas", 9)
        mono.setStyleHint(QFont.StyleHint.Monospace)
        meta_lay.addWidget(QLabel("Module Attributes / Metadata:", meta_host))
        self.metadata_edit = QPlainTextEdit(meta_host)
        self.metadata_edit.setFont(mono)
        self.metadata_edit.setReadOnly(True)
        self.metadata_edit.setMaximumHeight(96)
        meta_lay.addWidget(self.metadata_edit)

        sig_host = QWidget(meta_sig_split)
        sig_lay = QVBoxLayout(sig_host)
        sig_lay.setContentsMargins(0, 0, 0, 0)
        sig_lay.setSpacing(4)
        sig_lay.addWidget(QLabel("Detected Procedures (Sub / Function / Property):", sig_host))
        self.procedures_list = QListWidget(sig_host)
        self.procedures_list.setMaximumHeight(96)
        sig_lay.addWidget(self.procedures_list)
        right_lay.addWidget(meta_sig_split)

        # Debug & source toolbar
        dbg_bar = QHBoxLayout()
        dbg_bar.setSpacing(4)
        dbg_bar.addWidget(QLabel("Source / Debugger:", right))
        self.debug_start_btn = QPushButton("F5 Continue", right)
        self.debug_step_into_btn = QPushButton("F8 Step Into", right)
        self.debug_step_over_btn = QPushButton("Shift+F8 Step Over", right)
        self.debug_step_out_btn = QPushButton("Ctrl+Shift+F8 Step Out", right)
        self.debug_stop_btn = QPushButton("Stop", right)
        self.debug_stop_btn.setEnabled(False)
        self.toggle_bp_btn = QPushButton("F9 Breakpoint", right)
        self.save_module_btn = QPushButton("Save Module", right)
        for btn in (
            self.debug_start_btn,
            self.debug_step_into_btn,
            self.debug_step_over_btn,
            self.debug_step_out_btn,
            self.debug_stop_btn,
            self.toggle_bp_btn,
        ):
            dbg_bar.addWidget(btn)
        dbg_bar.addStretch(1)
        dbg_bar.addWidget(self.save_module_btn)
        right_lay.addLayout(dbg_bar)

        self._syncing_form_design = False
        editor_split = QSplitter(Qt.Orientation.Vertical, right)
        self.editor_tabs = QTabWidget(editor_split)
        self.source_edit = VbaCodeEditor(self.editor_tabs)
        self.source_edit.setFont(mono)
        self.source_edit.setTabStopDistance(28)
        self._highlighter = VbaSyntaxHighlighter(self.source_edit.document())
        self.designer_widget = VbaUserFormDesignerWidget(self.editor_tabs)
        self.editor_tabs.addTab(self.source_edit, "Code")
        self.editor_tabs.addTab(self.designer_widget, "Design")
        self.editor_tabs.setTabEnabled(1, False)
        self.source_edit.setPlaceholderText(
            "Select an existing module or add a module to edit and debug VBA code.\n"
            "Example:\n"
            "Public Sub WriteHello()\n"
            "    Range(\"A1\").Value = \"Hello from VBA\"\n"
            "End Sub\n\n"
            "Public Function SampleAdd(ByVal a As Double, ByVal b As Double) As Double\n"
            "    SampleAdd = a + b\n"
            "End Function"
        )

        # Eval / Run bar + Bottom IDE tabs container
        lower_host = QWidget(editor_split)
        lower_lay = QVBoxLayout(lower_host)
        lower_lay.setContentsMargins(0, 0, 0, 0)
        lower_lay.setSpacing(6)

        eval_box = QGroupBox("VBA Execution & Debugger Console", lower_host)
        eval_lay = QVBoxLayout(eval_box)
        eval_lay.setSpacing(5)
        eval_form = QFormLayout()
        self.udf_name_edit = QLineEdit(eval_box)
        self.udf_name_edit.setPlaceholderText("Procedure name (Sub or Function)")
        self.udf_args_edit = QLineEdit(eval_box)
        self.udf_args_edit.setPlaceholderText('Optional args, e.g. 2, 3 or "abc", 10')
        eval_action_row = QHBoxLayout()
        self.run_macro_btn = QPushButton("Run Sub / Macro", eval_box)
        self.run_macro_btn.setObjectName("primaryBtn")
        self.eval_udf_btn = QPushButton("Evaluate UDF", eval_box)
        self.preview_form_btn = QPushButton("Preview UserForm", eval_box)
        self.preview_form_btn.setEnabled(False)
        self.udf_result_label = QLabel("", eval_box)
        self.udf_result_label.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse
        )
        eval_action_row.addWidget(self.run_macro_btn)
        eval_action_row.addWidget(self.eval_udf_btn)
        eval_action_row.addWidget(self.preview_form_btn)
        eval_action_row.addWidget(self.udf_result_label, 1)
        eval_form.addRow("Procedure:", self.udf_name_edit)
        eval_form.addRow("Args:", self.udf_args_edit)
        eval_form.addRow("", eval_action_row)
        eval_lay.addLayout(eval_form)

        self.bottom_tabs = QTabWidget(eval_box)

        # Tab 0: Output (keeps macro_output_edit contract)
        out_tab = QWidget(self.bottom_tabs)
        out_lay = QVBoxLayout(out_tab)
        out_lay.setContentsMargins(4, 4, 4, 4)
        self.macro_output_edit = QPlainTextEdit(out_tab)
        self.macro_output_edit.setFont(mono)
        self.macro_output_edit.setReadOnly(True)
        self.macro_output_edit.setPlaceholderText("Debug.Print / MsgBox / Macro output appears here")
        out_lay.addWidget(self.macro_output_edit)
        self.bottom_tabs.addTab(out_tab, "Output")

        # Tab 1: Locals
        locals_tab = QWidget(self.bottom_tabs)
        locals_lay = QVBoxLayout(locals_tab)
        locals_lay.setContentsMargins(4, 4, 4, 4)
        self.locals_table = QTableWidget(0, 3, locals_tab)
        self.locals_table.setHorizontalHeaderLabels(["Name", "Value", "Type"])
        self.locals_table.horizontalHeader().setStretchLastSection(True)
        self.locals_table.horizontalHeader().setSectionResizeMode(
            0, QHeaderView.ResizeMode.ResizeToContents
        )
        self.locals_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        locals_lay.addWidget(self.locals_table)
        self.bottom_tabs.addTab(locals_tab, "Locals")

        # Tab 2: Watch
        watch_tab = QWidget(self.bottom_tabs)
        watch_lay = QVBoxLayout(watch_tab)
        watch_lay.setContentsMargins(4, 4, 4, 4)
        watch_lay.setSpacing(4)
        watch_ctrl = QHBoxLayout()
        self.watch_expr_edit = QLineEdit(watch_tab)
        self.watch_expr_edit.setPlaceholderText("Watch expression (e.g. x * 2, Err.Number)")
        self.add_watch_btn = QPushButton("Add Watch", watch_tab)
        self.remove_watch_btn = QPushButton("Remove Watch", watch_tab)
        watch_ctrl.addWidget(self.watch_expr_edit, 1)
        watch_ctrl.addWidget(self.add_watch_btn)
        watch_ctrl.addWidget(self.remove_watch_btn)
        watch_lay.addLayout(watch_ctrl)
        self.watch_table = QTableWidget(0, 3, watch_tab)
        self.watch_table.setHorizontalHeaderLabels(["Expression", "Value", "Type"])
        self.watch_table.horizontalHeader().setStretchLastSection(True)
        self.watch_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        watch_lay.addWidget(self.watch_table, 1)
        self.bottom_tabs.addTab(watch_tab, "Watch")

        # Tab 3: Call Stack
        stack_tab = QWidget(self.bottom_tabs)
        stack_lay = QVBoxLayout(stack_tab)
        stack_lay.setContentsMargins(4, 4, 4, 4)
        self.call_stack_list = QListWidget(stack_tab)
        self.call_stack_list.setFont(mono)
        stack_lay.addWidget(self.call_stack_list)
        self.bottom_tabs.addTab(stack_tab, "Call Stack")

        # Tab 4: Immediate
        imm_tab = QWidget(self.bottom_tabs)
        imm_lay = QVBoxLayout(imm_tab)
        imm_lay.setContentsMargins(4, 4, 4, 4)
        imm_lay.setSpacing(4)
        self.immediate_history_edit = QPlainTextEdit(imm_tab)
        self.immediate_history_edit.setFont(mono)
        self.immediate_history_edit.setReadOnly(True)
        self.immediate_history_edit.setPlaceholderText(
            "Immediate Window: evaluate `? expr` or mutate state `x = 42` while paused"
        )
        imm_row = QHBoxLayout()
        self.immediate_input_edit = QLineEdit(imm_tab)
        self.immediate_input_edit.setFont(mono)
        self.immediate_input_edit.setPlaceholderText("? x + 1  or  x = 99")
        self.immediate_eval_btn = QPushButton("Eval", imm_tab)
        imm_row.addWidget(self.immediate_input_edit, 1)
        imm_row.addWidget(self.immediate_eval_btn)
        imm_lay.addWidget(self.immediate_history_edit, 1)
        imm_lay.addLayout(imm_row)
        self.bottom_tabs.addTab(imm_tab, "Immediate")

        eval_lay.addWidget(self.bottom_tabs, 1)
        lower_lay.addWidget(eval_box, 1)

        editor_split.setStretchFactor(0, 3)
        editor_split.setStretchFactor(1, 2)
        right_lay.addWidget(editor_split, 1)

        splitter.setStretchFactor(0, 1)
        splitter.setStretchFactor(1, 3)
        root.addWidget(splitter, 1)

        footer = QHBoxLayout()
        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        self.refresh_btn = QPushButton("Refresh", self)
        self.close_btn = QPushButton("Close", self)
        footer.addWidget(self.status_label, 1)
        footer.addWidget(self.refresh_btn)
        footer.addWidget(self.close_btn)
        root.addLayout(footer)

        # Signal connections
        self.module_list.currentRowChanged.connect(self._on_module_selected)
        self.procedures_list.itemClicked.connect(self._on_procedure_clicked)
        self.add_module_btn.clicked.connect(self.add_module)
        self.save_module_btn.clicked.connect(self.save_current_module)
        self.remove_module_btn.clicked.connect(self.remove_selected_module)
        self.run_macro_btn.clicked.connect(self.run_macro)
        self.eval_udf_btn.clicked.connect(self.evaluate_udf)
        self.preview_form_btn.clicked.connect(self.open_selected_userform)
        self.editor_tabs.currentChanged.connect(self._on_editor_tab_changed)
        self.designer_widget.spec_changed.connect(self._on_designer_spec_changed)
        self.designer_widget.edit_code_requested.connect(self._on_designer_edit_code)
        self.refresh_btn.clicked.connect(self.refresh)
        self.close_btn.clicked.connect(self.close)

        # Debugger controls & shortcuts
        self.source_edit.breakpoints_changed.connect(self._on_editor_breakpoints_changed)
        self.debug_start_btn.clicked.connect(self.debug_continue_or_start)
        self.debug_step_into_btn.clicked.connect(self.debug_step_into)
        self.debug_step_over_btn.clicked.connect(self.debug_step_over)
        self.debug_step_out_btn.clicked.connect(self.debug_step_out)
        self.debug_stop_btn.clicked.connect(self.debug_stop)
        self.toggle_bp_btn.clicked.connect(self.toggle_breakpoint)

        self.add_watch_btn.clicked.connect(lambda: self.add_watch())
        self.watch_expr_edit.returnPressed.connect(lambda: self.add_watch())
        self.remove_watch_btn.clicked.connect(self.remove_selected_watch)
        self.immediate_eval_btn.clicked.connect(lambda: self.eval_immediate())
        self.immediate_input_edit.returnPressed.connect(lambda: self.eval_immediate())

        self._save_shortcut = QShortcut(QKeySequence("Ctrl+S"), self)
        self._save_shortcut.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
        self._save_shortcut.activated.connect(self.save_current_module)

        self._dbg_shortcuts: list[QShortcut] = []
        for seq, slot in (
            ("F5", self.debug_continue_or_start),
            ("F8", self.debug_step_into),
            ("Shift+F8", self.debug_step_over),
            ("Ctrl+Shift+F8", self.debug_step_out),
            ("F9", self.toggle_breakpoint),
        ):
            sc = QShortcut(QKeySequence(seq), self)
            sc.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
            sc.activated.connect(slot)
            self._dbg_shortcuts.append(sc)

        self._bridge.vba_changed.connect(self.refresh)
        self._bridge.workbook_reset.connect(self._on_workbook_reset)

        self.refresh()

    def _on_workbook_reset(self) -> None:
        if self._debug_active:
            self.debug_stop()
        self._breakpoints_by_module.clear()
        self.refresh()

    def _set_status(self, message: str, *, error: bool = False) -> None:
        color = "#C42B1C" if error else SUBTLE_TEXT_COLOR
        self.status_label.setStyleSheet(f"color: {color};")
        self.status_label.setText(message)

    def _canonical_module_name(self, name: str) -> str | None:
        low = name.strip().lower()
        for mod in self._modules:
            mname = str(mod.get("name", ""))
            if mname.lower() == low:
                return mname
        return None

    def _all_breakpoints(self) -> list[tuple[str, int]]:
        pairs: list[tuple[str, int]] = []
        for mod_key, lines in self._breakpoints_by_module.items():
            canon = self._canonical_module_name(mod_key) or mod_key
            for ln in sorted(lines):
                pairs.append((canon, int(ln)))
        return pairs

    def _on_editor_breakpoints_changed(self) -> None:
        if self._selected_module:
            key = self._selected_module.lower()
            bps = self.source_edit.breakpoints()
            if bps:
                self._breakpoints_by_module[key] = bps
            else:
                self._breakpoints_by_module.pop(key, None)
        if self._debug_active:
            try:
                self._bridge.vba_debug_set_breakpoints(self._all_breakpoints())
            except ValueError:
                pass

    def toggle_breakpoint(self) -> bool:
        """Toggle breakpoint on the current cursor line (F9)."""
        added = self.source_edit.toggle_breakpoint_at_cursor()
        line = self.source_edit.textCursor().blockNumber() + 1
        state = "Set" if added else "Cleared"
        mod = self._selected_module or "<editor>"
        self._set_status(f"{state} breakpoint at {mod}:{line}.")
        return added

    def refresh(self) -> None:
        """Reload VBA project metadata and module list from ``WorkbookBridge``."""
        info = self._bridge.vba_project_info()
        mods = self._bridge.list_vba_modules()
        self._modules = mods

        if info is None and not mods:
            self.project_info_label.setText(
                "VBA Project: None loaded (open an .xlsm workbook or add a Standard module)"
            )
        elif info is not None:
            proj_name = info.get("project_name") or "VBAProject"
            cp = info.get("codepage", 1252)
            lcid = int(info.get("lcid", 0x0409))
            err = info.get("parse_error")
            suffix = f" | Notice: {err}" if err else ""
            self.project_info_label.setText(
                f"VBA Project: {proj_name}  |  Codepage: {cp}  |  LCID: 0x{lcid:04X}  |  "
                f"Modules: {len(mods)}{suffix}"
            )
        else:
            self.project_info_label.setText(f"VBA Project (Runtime): {len(mods)} module(s)")

        prev_sel = self._selected_module
        target_row = -1
        with QSignalBlocker(self.module_list):
            self.module_list.clear()
            for idx, mod in enumerate(mods):
                mname = str(mod.get("name", ""))
                mkind = str(mod.get("kind", "Standard"))
                item = QListWidgetItem(f"{mname} [{mkind}]")
                item.setData(Qt.ItemDataRole.UserRole, mname)
                self.module_list.addItem(item)
                if prev_sel and mname.lower() == prev_sel.lower():
                    target_row = idx
            if mods and target_row < 0:
                target_row = 0
            if target_row >= 0:
                self.module_list.setCurrentRow(target_row)

        if target_row >= 0:
            self._display_module(target_row)
        else:
            self._selected_module = None
            self.selected_kind_label.setText("Selected Kind: -")
            self.metadata_edit.clear()
            self.source_edit.clear()
            self.source_edit.setReadOnly(False)
            self.source_edit.set_breakpoints(set())
            self.source_edit.set_current_line(None)
            self.procedures_list.clear()
            self.remove_module_btn.setEnabled(False)
            self.save_module_btn.setEnabled(False)
            self.preview_form_btn.setEnabled(False)
            self.editor_tabs.setTabEnabled(1, False)
            self.editor_tabs.setCurrentIndex(0)

    def _on_module_selected(self, row: int) -> None:
        self._display_module(row)

    def _display_module(self, row: int) -> None:
        if row < 0 or row >= len(self._modules):
            return
        mod = self._modules[row]
        name = str(mod.get("name", ""))
        kind = str(mod.get("kind", "Standard"))
        is_standard = kind == "Standard"
        is_class = kind == "Class"
        is_userform = kind == "UserForm"
        editable = is_standard or is_class or is_userform
        self._selected_module = name
        self.selected_kind_label.setText(f"Selected Kind: {kind}")
        self.source_edit.setReadOnly(not editable)
        self.remove_module_btn.setEnabled(editable)
        self.save_module_btn.setEnabled(editable)
        self.preview_form_btn.setEnabled(is_userform)
        self.editor_tabs.setTabEnabled(1, is_userform)
        if not is_userform and self.editor_tabs.currentIndex() == 1:
            self.editor_tabs.setCurrentIndex(0)
        if is_userform and not self._syncing_form_design:
            spec = mod.get("userform_spec")
            self.designer_widget.load_spec(name, spec if isinstance(spec, dict) else None)

        try:
            source = self._bridge.get_vba_module_source(name)
        except ValueError:
            source = str(mod.get("source", ""))
        if self.source_edit.toPlainText() != source:
            self.source_edit.setPlainText(source)

        self.source_edit.set_breakpoints(self._breakpoints_by_module.get(name.lower(), set()))
        if (
            self._debug_active
            and self._debug_paused_module
            and self._debug_paused_module.lower() == name.lower()
        ):
            self.source_edit.set_current_line(self._debug_paused_line)
        else:
            self.source_edit.set_current_line(None)

        meta_lines = [
            f"Name: {name}",
            f"Kind: {kind}",
            f"Stream: {mod.get('stream_name', name)}",
            f"TextOffset: {mod.get('text_offset', 0)}",
        ]
        for attr_k, attr_v in mod.get("attributes", []):
            meta_lines.append(f"Attribute {attr_k} = {attr_v}")
        self.metadata_edit.setPlainText("\n".join(meta_lines))

        self.procedures_list.clear()
        first_fn: str | None = None
        first_proc: str | None = None
        for proc in mod.get("procedures", []):
            sig = _format_vba_signature(proc)
            item = QListWidgetItem(sig)
            item.setData(Qt.ItemDataRole.UserRole, str(proc.get("name", "")))
            self.procedures_list.addItem(item)
            pname = str(proc.get("name", ""))
            if first_proc is None and pname:
                first_proc = pname
            if first_fn is None and str(proc.get("kind", "")).lower() == "function":
                first_fn = pname
        if not self._debug_active and not self.udf_name_edit.text().strip():
            auto_name = first_fn or first_proc
            if auto_name:
                self.udf_name_edit.setText(auto_name)

        if not editable:
            self._set_status(
                f"Module '{name}' ({kind}) is read-only; Standard, Class, and UserForm modules can be edited, saved, and debugged."
            )
        else:
            self._set_status(f"Viewing {kind} module '{name}'.")

    def open_selected_userform(self) -> VbaUserFormDialog | None:
        """Open interactive ``VbaUserFormDialog`` for the currently selected ``UserForm`` module."""
        if not self._selected_module:
            return None
        mod = next(
            (
                m
                for m in self._modules
                if str(m.get("name", "")).lower() == self._selected_module.lower()
            ),
            None,
        )
        if mod is None or str(mod.get("kind", "")) != "UserForm":
            return None
        from hms_excel.ui.dialogs.vba_userform_runner import VbaUserFormDialog

        spec = mod.get("userform_spec")
        dlg = VbaUserFormDialog(
            self._bridge,
            str(mod["name"]),
            spec=spec if isinstance(spec, dict) else None,
            parent=self,
        )
        self._userform_dialogs.append(dlg)
        dlg.finished.connect(
            lambda _r, d=dlg: self._userform_dialogs.remove(d)
            if d in self._userform_dialogs
            else None
        )
        dlg.show()
        return dlg

    def _on_editor_tab_changed(self, index: int) -> None:
        if index == 1 and self._selected_module:
            mod = next(
                (
                    m
                    for m in self._modules
                    if str(m.get("name", "")).lower() == self._selected_module.lower()
                ),
                None,
            )
            if mod is not None and str(mod.get("kind", "")) == "UserForm":
                spec = mod.get("userform_spec")
                self.designer_widget.load_spec(
                    str(mod["name"]), spec if isinstance(spec, dict) else None
                )

    def _on_designer_spec_changed(self, spec: dict[str, Any]) -> None:
        if not self._selected_module or self._syncing_form_design:
            return
        self._syncing_form_design = True
        try:
            self._bridge.set_vba_userform_spec(self._selected_module, spec)
            self._set_status(
                f"Updated UserForm layout for '{self._selected_module}' ({len(spec.get('controls') or [])} control(s))."
            )
        except ValueError as exc:
            self._set_status(f"Failed to update UserForm layout: {exc}", error=True)
        finally:
            self._syncing_form_design = False

    def _on_designer_edit_code(self, ctrl_name: str, ctrl_kind: str) -> None:
        if not self._selected_module:
            return
        del ctrl_kind
        proc_name = "UserForm_Initialize" if ctrl_name.lower() == "userform" else f"{ctrl_name}_Click"
        code = self.source_edit.toPlainText()
        sig_pat = re.compile(
            rf"(?im)^\s*(?:(?:public|private|friend)\s+)?sub\s+{re.escape(proc_name)}\s*\("
        )
        m = sig_pat.search(code)
        if m is None:
            sep = "\n\n" if code.strip() else ""
            stub = f"{sep}Private Sub {proc_name}()\n    \nEnd Sub\n"
            self.source_edit.setPlainText(code.rstrip("\r\n") + stub)
            self.save_current_module()
            m = sig_pat.search(self.source_edit.toPlainText())
        self.editor_tabs.setCurrentIndex(0)
        if m is not None:
            cursor = self.source_edit.textCursor()
            cursor.setPosition(m.start())
            self.source_edit.setTextCursor(cursor)
        self.source_edit.setFocus()

    def _on_procedure_clicked(self, item: QListWidgetItem) -> None:
        proc_name = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(proc_name, str) and proc_name:
            self.udf_name_edit.setText(proc_name)

    def add_module(self) -> bool:
        """Create or initialize a VBA module using ``module_name_edit`` and ``module_kind_combo``."""
        name = self.module_name_edit.text().strip()
        if not name:
            self._set_status("Enter a module name first.", error=True)
            return False
        kind = str(self.module_kind_combo.currentText() or "Standard").strip() or "Standard"
        if kind == "Class":
            starter = (
                "Option Explicit\n\n"
                "Private mValue As Variant\n\n"
                "Private Sub Class_Initialize()\n"
                "    mValue = 0\n"
                "End Sub\n\n"
                "Public Property Get Value() As Variant\n"
                "    Value = mValue\n"
                "End Property\n\n"
                "Public Property Let Value(ByVal v As Variant)\n"
                "    mValue = v\n"
                "End Property\n"
            )
        elif kind == "UserForm":
            starter = (
                "VERSION 5.00\n"
                f"Begin {{C62A69F0-16DC-11CE-9E98-00AA00574A4F}} {name}\n"
                f'   Caption         =   "{name}"\n'
                "   ClientHeight    =   220\n"
                "   ClientWidth     =   320\n"
                "   Begin MSForms.CommandButton btnOk\n"
                '      Caption         =   "OK"\n'
                "      Left            =   120\n"
                "      Top             =   160\n"
                "      Width           =   80\n"
                "      Height          =   28\n"
                "   End\n"
                "End\n"
                "Private Sub UserForm_Initialize()\n"
                "End Sub\n"
            )
        else:
            kind = "Standard"
            starter = (
                f"Public Function {name}Fn(ByVal x As Double) As Double\n"
                f"    {name}Fn = x\n"
                f"End Function\n"
            )
        try:
            self._selected_module = name
            self._bridge.set_vba_source_module(name, kind=kind, source=starter)
        except ValueError as exc:
            self._set_status(f"Failed to add module '{name}': {exc}", error=True)
            return False
        self._set_status(f"Added VBA module '{name}' ({kind}).")
        return True

    def save_current_module(self) -> bool:
        """Persist edited VBA source for the selected editable module via ``WorkbookBridge``."""
        if self.source_edit.isReadOnly():
            self._set_status("Non-Standard .xlsm project modules are read-only.", error=True)
            return False
        name = self._selected_module or self.module_name_edit.text().strip()
        if not name:
            self._set_status("Select or add a module first.", error=True)
            return False
        kind = "Standard"
        if self._selected_module:
            sel = next(
                (
                    m
                    for m in self._modules
                    if str(m.get("name", "")).lower() == self._selected_module.lower()
                ),
                None,
            )
            if sel is not None:
                kind = str(sel.get("kind", "Standard"))
        source = self.source_edit.toPlainText()
        try:
            self._selected_module = name
            self._bridge.set_vba_source_module(name, kind=kind, source=source)
        except ValueError as exc:
            self._set_status(f"Failed to save module '{name}': {exc}", error=True)
            return False
        self._set_status(f"Saved VBA module '{name}' and recalculated dependent formulas.")
        return True

    def remove_selected_module(self) -> bool:
        """Remove the currently selected VBA module."""
        if not self._selected_module:
            self._set_status("Select a module to remove.", error=True)
            return False
        target = self._selected_module
        try:
            self._bridge.remove_vba_module(target)
        except ValueError as exc:
            self._set_status(f"Failed to remove '{target}': {exc}", error=True)
            return False
        self._breakpoints_by_module.pop(target.lower(), None)
        self._selected_module = None
        self._set_status(f"Removed VBA module '{target}'.")
        return True

    def evaluate_udf(self) -> bool:
        """Evaluate ``udf_name_edit`` with ``udf_args_edit`` in the Rust VBA sandbox."""
        fn_name = self.udf_name_edit.text().strip()
        if not fn_name:
            self._set_status("Enter a function name to evaluate.", error=True)
            return False
        if not self.source_edit.isReadOnly() and self._selected_module:
            self.save_current_module()
        args = _parse_udf_args(self.udf_args_edit.text())
        try:
            res = self._bridge.eval_vba_function(fn_name, args)
        except VbaSecurityError as exc:
            self.udf_result_label.setStyleSheet("color: #C42B1C; font-weight: 600;")
            self.udf_result_label.setText(f"Blocked: {exc}")
            self._set_status(f"VBA evaluation blocked: {exc}", error=True)
            return False
        except ValueError as exc:
            self.udf_result_label.setStyleSheet("color: #C42B1C; font-weight: 600;")
            self.udf_result_label.setText(f"Error: {exc}")
            self._set_status(f"VBA evaluation blocked/failed: {exc}", error=True)
            return False
        self.udf_result_label.setStyleSheet(f"color: {EXCEL_GREEN}; font-weight: 600;")
        self.udf_result_label.setText(f"= {res!r}")
        self._set_status(f"Evaluated {fn_name}(...) -> {res!r}")
        return True

    def run_macro(self) -> bool:
        """Save current editable module if modified and run the named `Sub`/`Function` macro."""
        proc_name = self.udf_name_edit.text().strip()
        if not proc_name:
            self._set_status("Enter a Sub/Function procedure name to run.", error=True)
            return False
        if not self.source_edit.isReadOnly() and self._selected_module:
            self.save_current_module()
        args = _parse_udf_args(self.udf_args_edit.text())
        try:
            res = self._bridge.run_vba_macro(proc_name, args, module_name=self._selected_module)
        except VbaSecurityError as exc:
            self.udf_result_label.setStyleSheet("color: #C42B1C; font-weight: 600;")
            self.udf_result_label.setText(f"Blocked: {exc}")
            self._set_status(f"VBA macro blocked: {exc}", error=True)
            return False
        except ValueError as exc:
            self.udf_result_label.setStyleSheet("color: #C42B1C; font-weight: 600;")
            self.udf_result_label.setText(f"Error: {exc}")
            self._set_status(f"VBA macro blocked/failed: {exc}", error=True)
            return False
        logs = [str(x) for x in (res.get("logs") or [])]
        changed = int(res.get("changed_cells") or 0)
        self.macro_output_edit.setPlainText(
            "\n".join(logs) if logs else f"(completed, {changed} cell(s) updated)"
        )
        self.udf_result_label.setStyleSheet(f"color: {EXCEL_GREEN}; font-weight: 600;")
        self.udf_result_label.setText(f"OK ({changed} cells)")
        self._set_status(f"Executed {proc_name} ({changed} cell(s) updated, undoable via Ctrl+Z).")
        return True

    def _resolve_target_proc_for_debug(self) -> str | None:
        proc_name = self.udf_name_edit.text().strip()
        if proc_name:
            return proc_name
        item = self.procedures_list.currentItem()
        if item is None and self.procedures_list.count() > 0:
            item = self.procedures_list.item(0)
        if item is not None:
            pname = item.data(Qt.ItemDataRole.UserRole)
            if isinstance(pname, str) and pname:
                self.udf_name_edit.setText(pname)
                return pname
        return None

    def start_debug_session(self, *, pause_on_entry: bool = True) -> dict[str, Any] | None:
        """Start debugging the selected procedure with current editor breakpoints."""
        proc_name = self._resolve_target_proc_for_debug()
        if not proc_name:
            self._set_status("Select or enter a procedure name to debug.", error=True)
            return None
        if not self.source_edit.isReadOnly() and self._selected_module:
            self.save_current_module()
        args = _parse_udf_args(self.udf_args_edit.text())
        try:
            snap = self._bridge.vba_debug_start(
                proc_name,
                module_name=self._selected_module,
                args=args,
                breakpoints=self._all_breakpoints(),
                pause_on_entry=pause_on_entry,
            )
        except (VbaSecurityError, ValueError) as exc:
            self._debug_active = False
            self.debug_stop_btn.setEnabled(False)
            self._set_status(f"Debug start failed: {exc}", error=True)
            return None
        self._debug_active = True
        self.debug_stop_btn.setEnabled(True)
        self._apply_debug_snapshot(snap)
        return snap

    def debug_continue_or_start(self) -> dict[str, Any] | None:
        """F5: start debugging (stop at breakpoints) or continue active debug session."""
        if not self._debug_active:
            return self.start_debug_session(pause_on_entry=False)
        try:
            self._bridge.vba_debug_set_breakpoints(self._all_breakpoints())
            snap = self._bridge.vba_debug_continue()
        except (VbaSecurityError, ValueError) as exc:
            self._set_status(f"Debug continue failed: {exc}", error=True)
            return None
        self._apply_debug_snapshot(snap)
        return snap

    def debug_step_into(self) -> dict[str, Any] | None:
        """F8: start paused at entry or step into next statement."""
        if not self._debug_active:
            return self.start_debug_session(pause_on_entry=True)
        try:
            snap = self._bridge.vba_debug_step_into()
        except (VbaSecurityError, ValueError) as exc:
            self._set_status(f"Step Into failed: {exc}", error=True)
            return None
        self._apply_debug_snapshot(snap)
        return snap

    def debug_step_over(self) -> dict[str, Any] | None:
        """Shift+F8: step over procedure call (or start paused on entry if idle)."""
        if not self._debug_active:
            return self.start_debug_session(pause_on_entry=True)
        try:
            snap = self._bridge.vba_debug_step_over()
        except (VbaSecurityError, ValueError) as exc:
            self._set_status(f"Step Over failed: {exc}", error=True)
            return None
        self._apply_debug_snapshot(snap)
        return snap

    def debug_step_out(self) -> dict[str, Any] | None:
        """Ctrl+Shift+F8: step out of current procedure."""
        if not self._debug_active:
            return None
        try:
            snap = self._bridge.vba_debug_step_out()
        except (VbaSecurityError, ValueError) as exc:
            self._set_status(f"Step Out failed: {exc}", error=True)
            return None
        self._apply_debug_snapshot(snap)
        return snap

    def debug_stop(self) -> None:
        """Abort the active debug session without committing buffered edits."""
        if self._debug_active:
            try:
                self._bridge.vba_debug_stop()
            except ValueError:
                pass
        self._debug_active = False
        self._debug_paused_module = None
        self._debug_paused_line = None
        self.debug_stop_btn.setEnabled(False)
        self.source_edit.set_current_line(None)
        self.call_stack_list.clear()
        self.locals_table.setRowCount(0)
        self._set_status("Debug session stopped (uncommitted edits discarded).")

    def _populate_debug_panels(self, snap: dict[str, Any]) -> None:
        # Locals table
        locals_rows = list(snap.get("locals") or [])
        self.locals_table.setRowCount(len(locals_rows))
        for idx, item in enumerate(locals_rows):
            self.locals_table.setItem(idx, 0, QTableWidgetItem(str(item.get("name", ""))))
            self.locals_table.setItem(idx, 1, QTableWidgetItem(str(item.get("value", ""))))
            self.locals_table.setItem(idx, 2, QTableWidgetItem(str(item.get("type_name", ""))))

        # Call Stack list
        self.call_stack_list.clear()
        for frame in snap.get("call_stack") or []:
            fm = str(frame.get("module_name", ""))
            fp = str(frame.get("proc_name", ""))
            fl = int(frame.get("line") or 0)
            self.call_stack_list.addItem(f"{fm}.{fp} : line {fl}")

        self._refresh_watch_table()

    def _apply_debug_snapshot(self, snap: dict[str, Any]) -> None:
        logs = [str(x) for x in (snap.get("logs") or [])]
        if logs:
            self.macro_output_edit.setPlainText("\n".join(logs))

        if snap.get("paused") and not snap.get("finished"):
            mod_name = str(snap.get("module_name") or "")
            proc_name = str(snap.get("proc_name") or "")
            line = int(snap.get("line") or 0)
            self._debug_paused_module = mod_name or None
            self._debug_paused_line = line if line >= 1 else None

            if mod_name:
                target_row = next(
                    (
                        i
                        for i, m in enumerate(self._modules)
                        if str(m.get("name", "")).lower() == mod_name.lower()
                    ),
                    -1,
                )
                if target_row >= 0 and self.module_list.currentRow() != target_row:
                    self.module_list.setCurrentRow(target_row)
            self.source_edit.set_current_line(self._debug_paused_line)
            self._populate_debug_panels(snap)
            self._set_status(f"Paused at {mod_name}.{proc_name} line {line}.")
            return

        # Finished or error
        err = snap.get("error")
        self._debug_paused_module = None
        self._debug_paused_line = None
        self.source_edit.set_current_line(None)
        self._populate_debug_panels(snap)
        self._debug_active = False
        self.debug_stop_btn.setEnabled(False)

        if err:
            try:
                self._bridge.vba_debug_stop()
            except ValueError:
                pass
            self.udf_result_label.setStyleSheet("color: #C42B1C; font-weight: 600;")
            self.udf_result_label.setText(f"Error: {err}")
            self._set_status(f"Debug aborted on error: {err}", error=True)
            return

        commit_res = self._bridge.vba_debug_commit()
        changed = int(commit_res.get("changed_cells") or 0)
        final_logs = [str(x) for x in (commit_res.get("logs") or logs)]
        self.macro_output_edit.setPlainText(
            "\n".join(final_logs)
            if final_logs
            else f"(debug finished, {changed} cell(s) updated)"
        )
        self.udf_result_label.setStyleSheet(f"color: {EXCEL_GREEN}; font-weight: 600;")
        self.udf_result_label.setText(f"OK ({changed} cells)")
        self._set_status(f"Debug finished ({changed} cell(s) committed, undoable via Ctrl+Z).")

    def add_watch(self, expr: str | None = None) -> bool:
        """Add an expression to the Watch window and evaluate it if debug session is paused."""
        text = (expr if expr is not None else self.watch_expr_edit.text()).strip()
        if not text:
            return False
        if text not in self._watch_exprs:
            self._watch_exprs.append(text)
        if expr is None:
            self.watch_expr_edit.clear()
        self._refresh_watch_table()
        return True

    def remove_selected_watch(self) -> None:
        row = self.watch_table.currentRow()
        if 0 <= row < len(self._watch_exprs):
            self._watch_exprs.pop(row)
            self._refresh_watch_table()

    def _refresh_watch_table(self) -> None:
        self.watch_table.setRowCount(len(self._watch_exprs))
        if not self._watch_exprs:
            return
        watch_sec_err: str | None = None
        if self._debug_active:
            try:
                results = self._bridge.vba_debug_eval_watches(self._watch_exprs)
            except VbaSecurityError as exc:
                results = []
                watch_sec_err = str(exc)
            except ValueError:
                results = []
        else:
            results = []
        for idx, expr in enumerate(self._watch_exprs):
            item = results[idx] if idx < len(results) else {}
            err = item.get("error") or watch_sec_err
            val_txt = f"<Error: {err}>" if err else str(item.get("value", "<not debugging>"))
            ty_txt = str(item.get("type_name", ""))
            self.watch_table.setItem(idx, 0, QTableWidgetItem(expr))
            self.watch_table.setItem(idx, 1, QTableWidgetItem(val_txt))
            self.watch_table.setItem(idx, 2, QTableWidgetItem(ty_txt))

    def eval_immediate(self, snippet: str | None = None) -> str:
        """Evaluate an Immediate Window expression/statement (`? expr` or assignment)."""
        raw = (snippet if snippet is not None else self.immediate_input_edit.text()).strip()
        if not raw:
            return ""
        if snippet is None:
            self.immediate_input_edit.clear()
        if not self._debug_active:
            msg = "<Immediate evaluation requires a paused debug session>"
            self.immediate_history_edit.appendPlainText(f"> {raw}\n{msg}")
            return msg
        try:
            out = self._bridge.vba_debug_eval_immediate(raw)
        except (VbaSecurityError, ValueError) as exc:
            out = f"<Error: {exc}>"
        self.immediate_history_edit.appendPlainText(f"> {raw}\n{out}")
        try:
            snap = self._bridge.vba_debug_snapshot()
            self._populate_debug_panels(snap)
        except ValueError:
            pass
        return out

    def _close_preview_forms(self) -> None:
        for ud in list(self._userform_dialogs):
            try:
                ud.close()
            except RuntimeError:
                pass

    def closeEvent(self, event: QCloseEvent) -> None:
        if self._debug_active:
            self.debug_stop()
        self._close_preview_forms()
        super().closeEvent(event)

    def reject(self) -> None:
        if self._debug_active:
            self.debug_stop()
        self._close_preview_forms()
        super().reject()
