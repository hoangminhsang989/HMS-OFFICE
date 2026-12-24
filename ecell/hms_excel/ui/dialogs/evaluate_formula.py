"""Office16-styled Evaluate Formula step-by-step auditing dialog."""

from __future__ import annotations

import html
import re

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge, a1_to_coord, coord_to_a1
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

_STEP_IN_REF_RE = re.compile(
    r"^(?:(?:'((?:[^']|'')+)'|((?![0-9])[\w.]+))!)?(\$?[A-Za-z]{1,3}\$?[1-9][0-9]*)$"
)


class EvaluateFormulaDialog(QDialog):
    """Step-by-step AST subexpression evaluator with underlined active expression."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        parent: QWidget | None = None,
        *,
        sheet: str | None = None,
        row: int | None = None,
        col: int | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        target_sheet = sheet if sheet is not None else self._bridge.active_sheet()
        if row is None or col is None:
            r, c = self._bridge.active_cell()
        else:
            r, c = int(row), int(col)

        # Stack frames: [sheet, row, col, steps, step_idx]
        self._stack: list[list[object]] = []
        self._current_html: str = ""

        self.setWindowTitle("Evaluate Formula")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(520)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QLabel {{ color: {CELL_TEXT_COLOR}; }}"
            f"QPushButton {{ background-color: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR}; padding: 5px 12px; border-radius: 2px; }}"
            f"QPushButton:hover:enabled {{ background-color: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; }}"
            f"QPushButton:disabled {{ color: #9A9A9A; }}"
            f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QPushButton#primaryBtn:hover:enabled {{ background-color: {EXCEL_GREEN_DARK}; }}"
            f"QFrame#evalBoxFrame {{ background-color: #FFFFFF; border: 1px solid {GRID_LINE_COLOR}; border-radius: 2px; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        self.reference_label = QLabel("", self)
        root.addWidget(self.reference_label)

        eval_frame = QFrame(self)
        eval_frame.setObjectName("evalBoxFrame")
        frame_layout = QVBoxLayout(eval_frame)
        frame_layout.setContentsMargins(10, 8, 10, 8)
        self.evaluation_box = QLabel("", eval_frame)
        self.evaluation_box.setTextFormat(Qt.TextFormat.RichText)
        self.evaluation_box.setWordWrap(True)
        self.evaluation_box.setMinimumHeight(70)
        self.evaluation_box.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
        mono = QFont("Consolas", 10)
        self.evaluation_box.setFont(mono)
        frame_layout.addWidget(self.evaluation_box)
        root.addWidget(eval_frame)

        self.preview_label = QLabel("", self)
        self.preview_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.preview_label)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(6)
        self.evaluate_btn = QPushButton("Evaluate", self)
        self.evaluate_btn.setObjectName("primaryBtn")
        self.evaluate_btn.setDefault(True)
        self.step_in_btn = QPushButton("Step In", self)
        self.step_out_btn = QPushButton("Step Out", self)
        self.restart_btn = QPushButton("Restart", self)
        self.close_btn = QPushButton("Close", self)
        btn_row.addWidget(self.evaluate_btn)
        btn_row.addWidget(self.step_in_btn)
        btn_row.addWidget(self.step_out_btn)
        btn_row.addWidget(self.restart_btn)
        btn_row.addStretch(1)
        btn_row.addWidget(self.close_btn)
        root.addLayout(btn_row)

        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.status_label)

        self.evaluate_btn.clicked.connect(self.step_evaluate)
        self.step_in_btn.clicked.connect(self.step_in)
        self.step_out_btn.clicked.connect(self.step_out)
        self.restart_btn.clicked.connect(self.restart)
        self.close_btn.clicked.connect(self.close)

        self.load_cell(target_sheet, r, c)

    def load_cell(self, sheet: str, row: int, col: int) -> None:
        """Load formula evaluation steps for ``(sheet, row, col)``."""
        self._hidden_formula = bool(
            self._bridge.is_cell_formula_hidden(row, col, sheet=sheet)
        )
        steps = [] if self._hidden_formula else self._bridge.evaluate_formula_steps(row, col, sheet=sheet)
        self._stack = [[sheet, int(row), int(col), steps, 0]]
        self._render_current()

    def _top_frame(self) -> list[object]:
        return self._stack[-1]

    def current_step_index(self) -> int:
        if not self._stack:
            return 0
        return int(self._top_frame()[4])  # type: ignore[arg-type]

    def step_count(self) -> int:
        if not self._stack:
            return 0
        steps: list[tuple[str, int, int, str]] = self._top_frame()[3]  # type: ignore[assignment]
        return len(steps)

    def current_html(self) -> str:
        return self._current_html

    def current_formula(self) -> str:
        if not self._stack:
            return ""
        steps: list[tuple[str, int, int, str]] = self._top_frame()[3]  # type: ignore[assignment]
        idx = self.current_step_index()
        if 0 <= idx < len(steps):
            return steps[idx][0]
        return ""

    def current_underlined_text(self) -> str:
        if not self._stack:
            return ""
        steps: list[tuple[str, int, int, str]] = self._top_frame()[3]  # type: ignore[assignment]
        idx = self.current_step_index()
        if 0 <= idx < len(steps):
            disp, s, e, _prev = steps[idx]
            return disp[s:e]
        return ""

    def current_preview(self) -> str:
        if not self._stack:
            return ""
        steps: list[tuple[str, int, int, str]] = self._top_frame()[3]  # type: ignore[assignment]
        idx = self.current_step_index()
        if 0 <= idx < len(steps):
            return steps[idx][3]
        return ""

    def _resolve_step_in_target(self) -> tuple[str, int, int] | None:
        mid = self.current_underlined_text().strip()
        if not mid or not self._stack:
            return None
        match = _STEP_IN_REF_RE.match(mid)
        if not match:
            return None
        quoted_s, plain_s, a1 = match.groups()
        cur_sheet = str(self._top_frame()[0])
        target_sheet = (quoted_s.replace("''", "'") if quoted_s else plain_s) or cur_sheet
        try:
            r, c = a1_to_coord(a1)
            if self._bridge.is_cell_formula_hidden(r, c, sheet=target_sheet):
                return None
            formula = self._bridge.get_cell_formula(r, c, sheet=target_sheet)
        except ValueError:
            return None
        if not formula:
            return None
        return target_sheet, r, c

    def _render_current(self) -> None:
        if not self._stack:
            return
        frame = self._top_frame()
        sheet = str(frame[0])
        row = int(frame[1])  # type: ignore[arg-type]
        col = int(frame[2])  # type: ignore[arg-type]
        steps: list[tuple[str, int, int, str]] = frame[3]  # type: ignore[assignment]
        idx = int(frame[4])  # type: ignore[arg-type]

        ref_trail = " -> ".join(
            f"{f[0]}!{coord_to_a1(int(f[1]), int(f[2]))}"  # type: ignore[arg-type]
            for f in self._stack
        )
        self.reference_label.setText(f"Reference: {ref_trail}")

        if getattr(self, "_hidden_formula", False) or self._bridge.is_cell_formula_hidden(row, col, sheet=sheet):
            self._current_html = ""
            self.evaluation_box.setText("")
            self.preview_label.setText("")
            self.status_label.setText("Formula is hidden on protected sheet.")
            self.evaluate_btn.setEnabled(False)
            self.step_in_btn.setEnabled(False)
            self.step_out_btn.setEnabled(len(self._stack) > 1)
            self.restart_btn.setEnabled(False)
            return

        if not steps:
            disp = self._bridge.get_cell_display(row, col, sheet=sheet)
            self._current_html = html.escape(disp or "(empty)")
            self.evaluation_box.setText(self._current_html)
            self.preview_label.setText("")
            self.status_label.setText("Selected cell does not contain a formula.")
            self.evaluate_btn.setEnabled(False)
            self.step_in_btn.setEnabled(False)
            self.step_out_btn.setEnabled(len(self._stack) > 1)
            self.restart_btn.setEnabled(False)
            return

        idx = max(0, min(idx, len(steps) - 1))
        frame[4] = idx
        disp, ul_start, ul_end, preview = steps[idx]

        if ul_end > ul_start:
            before = html.escape(disp[:ul_start])
            mid = html.escape(disp[ul_start:ul_end])
            after = html.escape(disp[ul_end:])
            self._current_html = (
                f"{before}<u><b style='color:#185ABD;'>{mid}</b></u>{after}"
            )
            self.preview_label.setText(f"Next evaluation: {disp[ul_start:ul_end]} -> {preview}")
        else:
            self._current_html = f"<b>{html.escape(disp)}</b>"
            self.preview_label.setText(f"Final result: {preview}")

        self.evaluation_box.setText(self._current_html)
        at_end = idx >= len(steps) - 1
        self.evaluate_btn.setEnabled(not at_end)
        self.step_in_btn.setEnabled(self._resolve_step_in_target() is not None)
        self.step_out_btn.setEnabled(len(self._stack) > 1)
        self.restart_btn.setEnabled(True)
        self.status_label.setText(
            f"Step {idx + 1} of {len(steps)}"
            + (" (Complete)" if at_end else "")
        )

    def step_evaluate(self) -> None:
        """Advance evaluation by one AST subexpression reduction."""
        if not self._stack:
            return
        frame = self._top_frame()
        steps: list[tuple[str, int, int, str]] = frame[3]  # type: ignore[assignment]
        idx = int(frame[4])  # type: ignore[arg-type]
        if idx + 1 < len(steps):
            frame[4] = idx + 1
            self._render_current()

    def step_in(self) -> None:
        """Step into the formula of the currently underlined cell reference."""
        target = self._resolve_step_in_target()
        if target is None:
            return
        t_sheet, tr, tc = target
        steps = self._bridge.evaluate_formula_steps(tr, tc, sheet=t_sheet)
        if steps:
            self._stack.append([t_sheet, tr, tc, steps, 0])
            self._render_current()

    def step_out(self) -> None:
        """Return to the caller formula frame."""
        if len(self._stack) > 1:
            self._stack.pop()
            self._render_current()

    def restart(self) -> None:
        """Restart evaluation from the initial root formula state."""
        if not self._stack:
            return
        self._stack = [self._stack[0]]
        self._stack[0][4] = 0
        self._render_current()
