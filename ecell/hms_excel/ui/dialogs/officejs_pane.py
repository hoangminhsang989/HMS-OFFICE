"""Hybrid Edge WebView2 + QJSEngine Office.js Add-in Task Pane dialog."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QSplitter,
    QStackedWidget,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from hms_excel.addins.officejs_runtime import (
    OfficeJsExecutionResult,
    OfficeJsRuntime,
    OfficeJsWebView2Dispatcher,
    OfficeManifestInfo,
    parse_office_manifest,
    wrap_html_for_webview2,
)
from hms_excel.addins.officejs_webview2 import WebView2HostWidget, is_webview2_available
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.theme import EXCEL_GREEN, SUBTLE_TEXT_COLOR

_STARTER_SCRIPT = """Office.onReady((info) => {
  console.log("Office.js Host:", info.host, info.platform);
});

Excel.run(async (context) => {
  const sheet = context.workbook.worksheets.getActiveWorksheet();
  const hdr = sheet.getRange("A1:B1");
  hdr.values = [["Metric", "Value"]];
  hdr.format.font.bold = true;
  hdr.format.fill.color = "#E8F5E9";

  const data = sheet.getRange("A2:B3");
  data.values = [["Revenue", 1200], ["Cost", 450]];

  const total = sheet.getRange("B4");
  total.formulas = [["=B2-B3"]];
  total.load("values");
  await context.sync();
  console.log("Net Profit:", total.values[0][0]);
});
"""


_DEFAULT_HTML = (
    "<html><body style='font-family:Segoe UI, sans-serif; padding:10px; color:#1F1F1F;'>"
    "<h3 style='color:#4338CA;margin-top:0;'>HMS-ECELL Web Add-In Runtime</h3>"
    "<p>Supports <code>Office.onReady</code>, <code>Excel.run(async (context) =&gt; ...)</code>, "
    "<code>context.workbook.worksheets</code>, <code>Range.values/formulas/format</code>, "
    "<code>tables.add</code>, and <code>manifest.xml</code>.</p></body></html>"
)


class OfficeJsTaskPane(QDialog):
    """Office.js Add-in manifest inspector, hybrid WebView2/HTML viewer, and ``Excel.run`` runner."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        parent: QWidget | None = None,
        *,
        user_data_dir: Path | str | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._runtime = OfficeJsRuntime(bridge)
        self._manifest: OfficeManifestInfo | None = None
        self._use_webview2 = is_webview2_available()
        self._webview2_dispatcher: OfficeJsWebView2Dispatcher | None = None

        self.setWindowTitle("HMS-ECELL Web Add-In Task Pane")
        self.resize(840, 560)

        root = QVBoxLayout(self)
        root.setContentsMargins(10, 10, 10, 10)
        root.setSpacing(8)

        manifest_bar = QHBoxLayout()
        manifest_bar.addWidget(QLabel("Manifest XML:", self))
        self.manifest_path_edit = QLineEdit(self)
        self.manifest_path_edit.setPlaceholderText("Select an Add-In manifest.xml (optional)")
        self.browse_manifest_btn = QPushButton("Load Manifest...", self)
        self.run_btn = QPushButton("Run Add-In Script", self)
        self.run_btn.setStyleSheet(
            f"background-color: {EXCEL_GREEN}; color: #FFFFFF; font-weight: 600; padding: 4px 12px;"
        )
        manifest_bar.addWidget(self.manifest_path_edit, 1)
        manifest_bar.addWidget(self.browse_manifest_btn)
        manifest_bar.addWidget(self.run_btn)
        root.addLayout(manifest_bar)

        runtime_label = (
            "Web Add-In Runtime Ready (Edge WebView2 + QJSEngine Fallback)"
            if self._use_webview2
            else "Web Add-In Runtime Ready (PySide6.QtQml QJSEngine)"
        )
        self.manifest_summary_label = QLabel(runtime_label, self)
        self.manifest_summary_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.manifest_summary_label)

        splitter = QSplitter(Qt.Orientation.Horizontal, self)

        left_host = QWidget(splitter)
        left_lay = QVBoxLayout(left_host)
        left_lay.setContentsMargins(0, 0, 0, 0)
        left_lay.setSpacing(4)
        left_lay.addWidget(QLabel("Add-In Task Pane Preview:", left_host))

        self.preview_stack = QStackedWidget(left_host)
        self.pane_browser = QTextBrowser(self.preview_stack)
        self.pane_browser.setOpenExternalLinks(False)
        self.pane_browser.setHtml(_DEFAULT_HTML)
        self.preview_stack.addWidget(self.pane_browser)

        self.webview2_widget: WebView2HostWidget | None = None
        if self._use_webview2:
            self.webview2_widget = WebView2HostWidget(self.preview_stack, user_data_dir=user_data_dir)
            self._webview2_dispatcher = OfficeJsWebView2Dispatcher(
                self._bridge,
                self.webview2_widget.execute_script,
                on_log=self._on_webview2_log,
                on_batch_done=self._on_webview2_batch_done,
            )
            self.webview2_widget.web_message_received.connect(self._webview2_dispatcher.handle_message)
            self.webview2_widget.set_html(wrap_html_for_webview2(_DEFAULT_HTML, strip_scripts=True))
            self.preview_stack.addWidget(self.webview2_widget)
            self.preview_stack.setCurrentWidget(self.webview2_widget)

        left_lay.addWidget(self.preview_stack, 1)

        right_host = QWidget(splitter)
        right_lay = QVBoxLayout(right_host)
        right_lay.setContentsMargins(0, 0, 0, 0)
        right_lay.setSpacing(4)
        right_lay.addWidget(QLabel("Add-In Script:", right_host))
        self.script_edit = QPlainTextEdit(right_host)
        self.script_edit.setFont(QFont("Consolas", 10))
        self.script_edit.setPlainText(_STARTER_SCRIPT)
        right_lay.addWidget(self.script_edit, 3)

        right_lay.addWidget(QLabel("Console Output:", right_host))
        self.output_edit = QPlainTextEdit(right_host)
        self.output_edit.setReadOnly(True)
        self.output_edit.setFont(QFont("Consolas", 9))
        right_lay.addWidget(self.output_edit, 1)

        splitter.setStretchFactor(0, 1)
        splitter.setStretchFactor(1, 2)
        root.addWidget(splitter, 1)

        footer = QHBoxLayout()
        self.status_label = QLabel("Ready.", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        self.close_btn = QPushButton("Close", self)
        footer.addWidget(self.status_label, 1)
        footer.addWidget(self.close_btn)
        root.addLayout(footer)

        self.browse_manifest_btn.clicked.connect(self._on_browse_manifest)
        self.run_btn.clicked.connect(self.run_current_script)
        self.close_btn.clicked.connect(self.close)

    def backend_mode(self) -> str:
        """Return active task-pane engine identifier (``'webview2'`` or ``'qjsengine'``)."""
        if self.webview2_widget is not None and (self.webview2_widget.is_ready() or self._use_webview2):
            return "webview2"
        return "qjsengine"

    def wait_webview2_ready(self, timeout_ms: int = 4000) -> bool:
        """Pump Qt events until Edge WebView2 finishes async initialization (or False)."""
        if self.webview2_widget is None:
            return False
        return self.webview2_widget.wait_ready(timeout_ms=timeout_ms)

    def wait_webview2_navigation(self, timeout_ms: int = 5000) -> bool:
        """Pump Qt events until Edge WebView2 finishes pending ``NavigateToString``."""
        if self.webview2_widget is None:
            return False
        return self.webview2_widget.wait_navigation_completed(timeout_ms=timeout_ms)

    def _on_webview2_log(self, line: str) -> None:
        cur = self.output_edit.toPlainText()
        self.output_edit.setPlainText(f"{cur}\n{line}" if cur else line)

    def _on_webview2_batch_done(self, ok: bool, err: str, batches: int) -> None:
        if ok:
            self.status_label.setStyleSheet(f"color: {EXCEL_GREEN}; font-weight: 600;")
            self.status_label.setText(f"WebView2 DOM synced ({batches} batch(es)).")
        elif err:
            self.status_label.setStyleSheet("color: #C42B1C;")
            self.status_label.setText(f"WebView2 Add-In failed: {err}")

    def load_html_addin(
        self,
        html: str,
        *,
        base_dir: Path | str | None = None,
        execute_scripts: bool = True,
    ) -> None:
        """Load interactive HTML content into the Task Pane viewer and wire WebView2 ``Excel.run``."""
        self.pane_browser.setHtml(html)
        if self.webview2_widget is not None:
            wrapped = wrap_html_for_webview2(
                html,
                manifest_dir=base_dir,
                strip_scripts=not execute_scripts,
            )
            self.webview2_widget.set_html(wrapped, allowed_root=base_dir)
            self.preview_stack.setCurrentWidget(self.webview2_widget)

    def execute_webview2_script(self, js_code: str) -> None:
        """Run arbitrary DOM/JS snippet inside Edge WebView2 (if active)."""
        if self.webview2_widget is not None:
            self.webview2_widget.execute_script(js_code)

    def _on_browse_manifest(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            "Select Add-In Manifest XML",
            self.manifest_path_edit.text().strip(),
            "Manifest XML (*.xml);;All Files (*.*)",
        )
        if chosen:
            self.load_manifest_path(chosen)

    def load_manifest_path(self, path: str | Path) -> OfficeManifestInfo | None:
        """Parse ``manifest.xml``, display task-pane metadata/HTML, and load local JS if present."""
        try:
            info = parse_office_manifest(path)
        except Exception as exc:  # noqa: BLE001
            self.status_label.setStyleSheet("color: #C42B1C;")
            self.status_label.setText(f"Manifest parse failed: {exc}")
            return None
        self._manifest = info
        self.manifest_path_edit.setText(str(path))
        self.manifest_summary_label.setText(
            f"{info.display_name} v{info.version} | ID: {info.addin_id or '-'} | "
            f"Permissions: {info.permissions} | Source: {info.source_location}"
        )
        preview_html = info.local_html or (
            f"<html><body style='font-family:Segoe UI, sans-serif; padding:8px;'>"
            f"<h3 style='color:#4338CA;margin-top:0;'>{info.display_name}</h3>"
            f"<p>{info.description}</p>"
            f"<p><b>Source:</b> {info.source_location}</p></body></html>"
        )
        base_dir = Path(info.source_dir) if info.source_dir else Path(path).resolve().parent
        # Strip auto-running top-level scripts on preview load so script_edit remains explicit-run
        self.load_html_addin(preview_html, base_dir=base_dir, execute_scripts=False)
        if info.local_script.strip():
            self.script_edit.setPlainText(info.local_script)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        self.status_label.setText(f"Loaded manifest '{info.display_name}'.")
        return info

    def run_webview2_script(self, js_code: str, *, timeout_ms: int = 5000) -> OfficeJsExecutionResult:
        """Run Office.js code inside live Edge WebView2 DOM when ready."""
        if self.webview2_widget is None or self._webview2_dispatcher is None:
            return self._runtime.run_script(js_code, timeout_ms=timeout_ms)
        if not self.webview2_widget.is_ready():
            if not self.webview2_widget.wait_ready(timeout_ms=min(timeout_ms, 3000)):
                return self._runtime.run_script(js_code, timeout_ms=timeout_ms)
        self.output_edit.clear()
        return self._webview2_dispatcher.run_script_in_webview(js_code, timeout_ms=timeout_ms)

    def is_webview2_batch_active(self) -> bool:
        """Return whether an interactive WebView2 ``Excel.run`` batch/undo group is still open."""
        return bool(self._webview2_dispatcher is not None and self._webview2_dispatcher.is_batch_active())

    def run_current_script(self, *, backend: str = "auto") -> OfficeJsExecutionResult:
        """Execute the Office.js code editor contents via live WebView2 (if ready) or ``QJSEngine``."""
        code = self.script_edit.toPlainText()
        if (
            backend == "webview2"
            or (backend == "auto" and self.webview2_widget is not None and self.webview2_widget.is_ready())
        ):
            res = self.run_webview2_script(code)
        else:
            res = self._runtime.run_script(code)
        lines = list(res.logs)
        if res.error:
            lines.append(f"ERROR: {res.error}")
            self.status_label.setStyleSheet("color: #C42B1C;")
            self.status_label.setText(f"Web Add-In failed: {res.error}")
        else:
            if not lines:
                lines.append(f"(completed cleanly, {res.synced_batches} sync batch(es))")
            self.status_label.setStyleSheet(f"color: {EXCEL_GREEN}; font-weight: 600;")
            self.status_label.setText(f"Executed Web Add-In ({res.synced_batches} sync batch(es)).")
        self.output_edit.setPlainText("\n".join(lines))
        return res

    def closeEvent(self, event: Any) -> None:  # noqa: N802
        if self._webview2_dispatcher is not None:
            self._webview2_dispatcher.cleanup()
        if self.webview2_widget is not None:
            self.webview2_widget.dispose()
        super().closeEvent(event)
