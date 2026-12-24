"""Office16-styled Automation Script Console and Recalc Diagnostics dialogs."""

from __future__ import annotations

import time
import traceback
from pathlib import Path
from typing import Any

from PySide6.QtCore import QSignalBlocker, Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QPlainTextEdit,
    QPushButton,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from hms_excel.automation import Application, run_automation_script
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

_SAMPLE_SNIPPETS: list[tuple[str, str]] = [
    ("(Sample Macro Snippets...)", ""),
    (
        "Summary Table & AutoSum",
        'ws = app.ActiveSheet\n'
        'ws.Range("A1:C1").Value = ("Category", "Q1", "Q2")\n'
        'ws.Range("A2:C4").Value = (\n'
        '    ("Hardware", 1200, 1450),\n'
        '    ("Software", 2800, 3100),\n'
        '    ("Services", 950, 1100),\n'
        ')\n'
        'ws.Range("A1:C1").Font.Bold = True\n'
        'ws.Range("B5").Formula = "=SUM(B2:B4)"\n'
        'ws.Range("C5").Formula = "=SUM(C2:C4)"\n'
        'ws.Range("B2:C5").NumberFormat = "$#,##0.00"\n'
        'print("Q1 Total:", ws.Range("B5").Value, "Q2 Total:", ws.Range("C5").Value)\n',
    ),
    (
        "Format Active Selection",
        'rng = app.Selection\n'
        'rng.Font.Bold = True\n'
        'rng.Interior.Color = 0x99E6FF\n'
        'rng.Borders(XlBordersIndex.xlEdgeBottom).LineStyle = XlLineStyle.xlContinuous\n'
        'print("Formatted:", rng.Address(False, False))\n',
    ),
    (
        "WorksheetFunction Stats",
        'wf = app.WorksheetFunction\n'
        'vals = [10, 20, 30, 40, 50]\n'
        'total = wf.Sum(vals)\n'
        'avg = wf.Average(vals)\n'
        'stdev = wf.StDev_S(vals)\n'
        'result = {"sum": total, "avg": avg, "stdev": round(stdev, 4)}\n'
        'print("Stats:", result)\n',
    ),
    (
        "Batch Update (ScreenUpdating Off)",
        'app.ScreenUpdating = False\n'
        'try:\n'
        '    ws = app.ActiveSheet\n'
        '    rows = [(f"Item {i}", i * 15, f"=B{i+1}*1.1") for i in range(1, 21)]\n'
        '    ws.Range("A1:C1").Value = ("Item", "Base", "WithTax")\n'
        '    ws.Range("A2:C21").Value = rows\n'
        'finally:\n'
        '    app.ScreenUpdating = True\n'
        'print("Populated 20 rows.")\n',
    ),
]


def _dialog_stylesheet() -> str:
    return (
        f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
        f"QLabel {{ color: {CELL_TEXT_COLOR}; }}"
        f"QComboBox, QPlainTextEdit {{ background-color: #FFFFFF; border: 1px solid {GRID_LINE_COLOR}; padding: 4px 6px; border-radius: 2px; }}"
        f"QComboBox:focus, QPlainTextEdit:focus {{ border-color: {EXCEL_GREEN}; }}"
        f"QGroupBox {{ border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; margin-top: 8px; padding: 8px; font-weight: 600; }}"
        f"QGroupBox::title {{ subcontrol-origin: margin; left: 8px; padding: 0 4px; }}"
        f"QPushButton {{ background-color: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR}; padding: 5px 12px; border-radius: 2px; }}"
        f"QPushButton:hover:enabled {{ background-color: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; }}"
        f"QPushButton:disabled {{ color: #9A9A9A; }}"
        f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
        f"QPushButton#primaryBtn:hover:enabled {{ background-color: {EXCEL_GREEN_DARK}; }}"
    )


class AutomationConsoleDialog(QDialog):
    """Interactive Python Automation Script Console and Macro Recorder editor."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        parent: QWidget | None = None,
        *,
        window: Any = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._window = window if window is not None else (parent if hasattr(parent, "bridge") else None)
        self._current_script_path: str | None = None

        self.setWindowTitle("Macros & Python Automation Console")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.resize(780, 560)
        self.setMinimumSize(640, 440)
        self.setStyleSheet(_dialog_stylesheet())

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        # Toolbar row
        top_row = QHBoxLayout()
        top_row.setSpacing(6)
        self.load_macro_btn = QPushButton("Load Recorded Macro", self)
        self.clear_macro_btn = QPushButton("Clear Macro", self)
        self.open_btn = QPushButton("Open .py...", self)
        self.save_btn = QPushButton("Save .py...", self)
        self.snippet_combo = QComboBox(self)
        self.snippet_combo.setMinimumWidth(185)
        for label, code in _SAMPLE_SNIPPETS:
            self.snippet_combo.addItem(label, code)
        self.run_btn = QPushButton("Run Script", self)
        self.run_btn.setObjectName("primaryBtn")

        top_row.addWidget(self.load_macro_btn)
        top_row.addWidget(self.clear_macro_btn)
        top_row.addWidget(self.open_btn)
        top_row.addWidget(self.save_btn)
        top_row.addWidget(self.snippet_combo, 1)
        top_row.addWidget(self.run_btn)
        root.addLayout(top_row)

        # Split editor + output log
        splitter = QSplitter(Qt.Orientation.Vertical, self)
        mono = QFont("Consolas", 9)

        editor_host = QWidget(splitter)
        editor_layout = QVBoxLayout(editor_host)
        editor_layout.setContentsMargins(0, 0, 0, 0)
        editor_layout.setSpacing(4)
        editor_lbl = QLabel("Automation Script (globals: app, wb, ws, Range, constants, Xl*):", editor_host)
        self.script_edit = QPlainTextEdit(editor_host)
        self.script_edit.setFont(mono)
        self.script_edit.setPlaceholderText(
            "# Write or load a recorded Python macro script using app, wb, ws, Range...\n"
            'ws.Range("A1").Value = "Hello HMS-ECELL"'
        )
        editor_layout.addWidget(editor_lbl)
        editor_layout.addWidget(self.script_edit, 1)

        output_host = QWidget(splitter)
        output_layout = QVBoxLayout(output_host)
        output_layout.setContentsMargins(0, 0, 0, 0)
        output_layout.setSpacing(4)
        output_lbl = QLabel("Execution Output / Log:", output_host)
        self.output_log = QPlainTextEdit(output_host)
        self.output_log.setFont(mono)
        self.output_log.setReadOnly(True)
        output_layout.addWidget(output_lbl)
        output_layout.addWidget(self.output_log, 1)

        splitter.setStretchFactor(0, 3)
        splitter.setStretchFactor(1, 2)
        root.addWidget(splitter, 1)

        # Footer
        footer = QHBoxLayout()
        footer.setSpacing(8)
        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        self.close_btn = QPushButton("Close", self)
        footer.addWidget(self.status_label, 1)
        footer.addWidget(self.close_btn)
        root.addLayout(footer)

        self.load_macro_btn.clicked.connect(self.load_recorded_macro)
        self.clear_macro_btn.clicked.connect(self.clear_macro)
        self.open_btn.clicked.connect(self._on_open_clicked)
        self.save_btn.clicked.connect(self._on_save_clicked)
        self.snippet_combo.currentIndexChanged.connect(self._on_snippet_selected)
        self.run_btn.clicked.connect(self.run_script)
        self.close_btn.clicked.connect(self.close)
        self._bridge.macro_recording_changed.connect(self._on_recording_changed)
        self._bridge.workbook_reset.connect(self._sync_recording_status)

        if self._bridge.recorded_macro_actions():
            self.load_recorded_macro()
        else:
            self._sync_recording_status()

    def _set_status(self, message: str, *, error: bool = False) -> None:
        color = "#C42B1C" if error else SUBTLE_TEXT_COLOR
        self.status_label.setStyleSheet(f"color: {color};")
        self.status_label.setText(message)

    def _on_recording_changed(self, _recording: bool) -> None:
        self._sync_recording_status()

    def _sync_recording_status(self) -> None:
        cnt = len(self._bridge.recorded_macro_actions())
        if self._bridge.is_macro_recording():
            self._set_status(f"Recording active ({cnt} action(s) captured so far).")
        else:
            self._set_status(f"Ready ({cnt} recorded macro action(s) available).")

    def _on_snippet_selected(self, index: int) -> None:
        code = self.snippet_combo.itemData(index)
        if isinstance(code, str) and code:
            self.script_edit.setPlainText(code)
            self._set_status(f"Loaded snippet: {self.snippet_combo.itemText(index)}")

    def load_recorded_macro(self) -> str:
        """Load the recorded macro Python script from ``WorkbookBridge`` into the editor."""
        script = self._bridge.export_recorded_macro_script()
        self.script_edit.setPlainText(script)
        cnt = len(self._bridge.recorded_macro_actions())
        self._set_status(f"Loaded {cnt} recorded macro action(s).")
        return script

    def clear_macro(self) -> None:
        """Clear recorded macro history on the bridge and reset editor/output buffers."""
        self._bridge.clear_recorded_macro()
        self.script_edit.clear()
        self.output_log.clear()
        with QSignalBlocker(self.snippet_combo):
            self.snippet_combo.setCurrentIndex(0)
        self._set_status("Cleared recorded macro.")

    def open_script_file(self, path: str | Path) -> bool:
        """Load a UTF-8 Python automation script from ``path`` into the editor."""
        p = Path(path)
        try:
            content = p.read_text(encoding="utf-8")
        except OSError as exc:
            self._set_status(f"Failed to read {p.name}: {exc}", error=True)
            return False
        self.script_edit.setPlainText(content)
        self._current_script_path = str(p)
        self._set_status(f"Opened {p.name}")
        return True

    def save_script_file(self, path: str | Path) -> bool:
        """Save the current editor contents to ``path`` as UTF-8."""
        p = Path(path)
        try:
            p.write_text(self.script_edit.toPlainText(), encoding="utf-8")
        except OSError as exc:
            self._set_status(f"Failed to save {p.name}: {exc}", error=True)
            return False
        self._current_script_path = str(p)
        self._set_status(f"Saved {p.name}")
        return True

    def _on_open_clicked(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            "Open Automation Script",
            self._current_script_path or "",
            "Python Scripts (*.py);;All Files (*.*)",
        )
        if chosen:
            self.open_script_file(chosen)

    def _on_save_clicked(self) -> None:
        chosen, _ = QFileDialog.getSaveFileName(
            self,
            "Save Automation Script",
            self._current_script_path or "macro_script.py",
            "Python Scripts (*.py);;All Files (*.*)",
        )
        if chosen:
            if not chosen.lower().endswith(".py"):
                chosen = f"{chosen}.py"
            self.save_script_file(chosen)

    def run_script(self) -> bool:
        """Execute the editor script safely against ``Application(bridge, window=window)``."""
        code = self.script_edit.toPlainText()
        if not code.strip():
            self._set_status("Enter or load a Python script before running.", error=True)
            return False

        app = Application(self._bridge, window=self._window)
        t0 = time.perf_counter()
        try:
            outcome = run_automation_script(app, code)
        except Exception as exc:  # noqa: BLE001
            elapsed_ms = (time.perf_counter() - t0) * 1000.0
            tb = traceback.format_exc().strip()
            self.output_log.setPlainText(f"[ERROR after {elapsed_ms:.2f} ms] {exc}\n\n{tb}")
            self._set_status(f"Script error: {exc}", error=True)
            return False
        finally:
            if not app.ScreenUpdating:
                app.ScreenUpdating = True
            if self._window is not None and hasattr(self._window, "grid_canvas"):
                self._window.grid_canvas.update()

        elapsed_ms = (time.perf_counter() - t0) * 1000.0
        parts: list[str] = []
        stdout = str(outcome.get("stdout", ""))
        if stdout:
            parts.append(stdout.rstrip("\n"))
        locs = outcome.get("locals", {})
        if isinstance(locs, dict) and "result" in locs:
            parts.append(f"result = {locs['result']!r}")
        parts.append(f"[OK] Completed in {elapsed_ms:.2f} ms")
        self.output_log.setPlainText("\n".join(parts))
        self._set_status(f"Script completed in {elapsed_ms:.2f} ms")
        return True


class RecalcDiagnosticsDialog(QDialog):
    """Non-blocking recalculation engine performance & Rayon thread diagnostics dialog."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge

        self.setWindowTitle("Recalc Performance & Diagnostics")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(420)
        self.setStyleSheet(_dialog_stylesheet())

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        box = QGroupBox("Calculation Telemetry", self)
        form = QFormLayout(box)
        form.setSpacing(6)

        self.formula_count_label = QLabel("", box)
        self.eval_count_label = QLabel("", box)
        self.recalc_ms_label = QLabel("", box)
        self.threads_label = QLabel("", box)
        self.calc_mode_label = QLabel("", box)
        self.chunks_label = QLabel("", box)

        form.addRow("Formula Cells:", self.formula_count_label)
        form.addRow("Last Evaluated Cells:", self.eval_count_label)
        form.addRow("Last Recalc Duration:", self.recalc_ms_label)
        form.addRow("Worker Threads Used:", self.threads_label)
        form.addRow("Calculation Mode:", self.calc_mode_label)
        form.addRow("Allocated Active Tiles:", self.chunks_label)
        root.addWidget(box)

        self.parallel_chk = QCheckBox("Enable multi-threaded Rayon parallel recalculation", self)
        self.parallel_chk.toggled.connect(self._on_parallel_toggled)
        root.addWidget(self.parallel_chk)

        btn_row = QHBoxLayout()
        self.recalc_btn = QPushButton("Recalculate Now (F9)", self)
        self.recalc_btn.setObjectName("primaryBtn")
        self.refresh_btn = QPushButton("Refresh", self)
        self.close_btn = QPushButton("Close", self)
        btn_row.addWidget(self.recalc_btn)
        btn_row.addWidget(self.refresh_btn)
        btn_row.addStretch(1)
        btn_row.addWidget(self.close_btn)
        root.addLayout(btn_row)

        self.recalc_btn.clicked.connect(self._on_recalc_clicked)
        self.refresh_btn.clicked.connect(self.refresh)
        self.close_btn.clicked.connect(self.close)
        self._bridge.range_committed.connect(lambda _s: self.refresh())
        self._bridge.workbook_reset.connect(self.refresh)

        self.refresh()

    def _on_parallel_toggled(self, checked: bool) -> None:
        self._bridge.set_parallel_recalc(bool(checked))
        self.refresh()

    def _on_recalc_clicked(self) -> None:
        self._bridge.recalculate()
        self.refresh()

    def refresh(self) -> dict[str, Any]:
        """Reload recalculation metrics from ``WorkbookBridge`` and update labels."""
        stats = self._bridge.recalc_stats()
        self.formula_count_label.setText(str(stats.get("formula_cell_count", 0)))
        self.eval_count_label.setText(str(stats.get("last_eval_cell_count", 0)))
        self.recalc_ms_label.setText(f"{float(stats.get('last_recalc_ms', 0.0)):.3f} ms")
        self.threads_label.setText(str(stats.get("last_recalc_threads", 1)))
        self.calc_mode_label.setText(self._bridge.get_calc_mode().title())
        self.chunks_label.setText(str(self._bridge.allocated_chunk_count()))
        with QSignalBlocker(self.parallel_chk):
            self.parallel_chk.setChecked(bool(stats.get("parallel_enabled", True)))
        return stats
