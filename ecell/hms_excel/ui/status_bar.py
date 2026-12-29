"""Excel bottom Status Bar with mode indicator, live numeric aggregates, and zoom slider."""

from __future__ import annotations

import math
from typing import TYPE_CHECKING

from PySide6.QtCore import QRectF, QSignalBlocker, QSize, Qt, Signal
from PySide6.QtGui import QColor, QContextMenuEvent, QFont, QIcon, QMouseEvent, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QButtonGroup,
    QDialog,
    QDialogButtonBox,
    QHBoxLayout,
    QLabel,
    QMenu,
    QRadioButton,
    QSlider,
    QSpinBox,
    QStatusBar,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge
from hms_excel.i18n import get_language, localized_mode_label, normalize_language, t, tr
from hms_excel.ui.localize import say
from hms_excel.ui.theme import (
    EXCEL_GREEN,
    EXCEL_GREEN_TINT,
    GRID_LINE_COLOR,
    HEADER_BG_COLOR,
    SUBTLE_TEXT_COLOR,
    ThemePalette,
    UI_FONT_FAMILY,
    UI_FONT_PT,
    get_palette,
)

if TYPE_CHECKING:
    from hms_excel.ui.grid_canvas import GridCanvas


def format_stat_number(value: float) -> str:
    """Format numeric aggregate without trailing ``.0`` for exact integers."""
    if value == 0.0:
        return "0"
    if math.isfinite(value) and float(value).is_integer() and abs(value) < 1e15:
        return str(int(round(value)))
    return f"{value:.12g}"


def _make_view_mode_icon(mode_key: str) -> QIcon:
    """Draw vector icon for status-bar view mode buttons (avoids slow Windows font fallback)."""
    size = 14
    pm = QPixmap(size, size)
    pm.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pm)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    fg = QColor("#323130")
    accent = QColor(EXCEL_GREEN)
    painter.setPen(QPen(fg, 1.1))
    if mode_key == "normal":
        painter.drawRect(QRectF(2.0, 2.0, 10.0, 10.0))
        painter.drawLine(2, 6, 12, 6)
        painter.drawLine(2, 9, 12, 9)
        painter.drawLine(7, 2, 7, 12)
    elif mode_key == "page_layout":
        painter.drawRect(QRectF(2.0, 2.0, 10.0, 10.0))
        painter.setPen(QPen(accent, 1.1))
        painter.drawLine(4, 5, 10, 5)
        painter.drawLine(4, 8, 10, 8)
    else:
        painter.drawRect(QRectF(2.0, 2.0, 10.0, 10.0))
        pen_dash = QPen(QColor("#0F6CBD"), 1.2, Qt.PenStyle.DashLine)
        painter.setPen(pen_dash)
        painter.drawLine(7, 2, 7, 12)
        painter.drawLine(2, 7, 12, 7)
    painter.end()
    return QIcon(pm)


def _make_macro_record_icon(recording: bool) -> QIcon:
    """Draw vector record circle or stop square for the status bar macro button."""
    size = 12
    pm = QPixmap(size, size)
    pm.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pm)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setPen(QPen(QColor("#323130"), 1.0))
    painter.setBrush(QColor("#C42B1C"))
    if recording:
        painter.drawRect(QRectF(2.5, 2.5, 7.0, 7.0))
    else:
        painter.drawEllipse(QRectF(2.0, 2.0, 8.0, 8.0))
    painter.end()
    return QIcon(pm)


class _ClickableZoomLabel(QLabel):
    """Status bar zoom percentage readout that requests the Zoom dialog on click."""

    clicked = Signal()

    def __init__(self, text: str, parent: QWidget | None = None) -> None:
        super().__init__(text, parent)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setToolTip(tr("Mức thu phóng (nhấp để chọn)", "Zoom level (click to open Zoom dialog)", "확대/축소 수준 (클릭하여 열기)"))

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit()
            event.accept()
            return
        super().mouseReleaseEvent(event)

    def mouseDoubleClickEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit()
            event.accept()
            return
        super().mouseDoubleClickEvent(event)


class ZoomDialog(QDialog):
    """Excel Zoom picker dialog with preset percentages and custom ``10..400%`` input."""

    def __init__(self, initial_percent: int = 100, parent: QWidget | None = None, *, lang: str | None = None) -> None:
        super().__init__(parent)
        self._lang = normalize_language(lang or get_language())
        self.setWindowTitle(t("zoom.title", lang=self._lang))
        self.setModal(False)

        layout = QVBoxLayout(self)
        self._group = QButtonGroup(self)
        self._radios: dict[int | None, QRadioButton] = {}
        clamped = max(10, min(400, int(initial_percent)))

        for pct in (200, 100, 75, 50, 25):
            rb = QRadioButton(f"{pct}%", self)
            self._group.addButton(rb)
            self._radios[pct] = rb
            layout.addWidget(rb)

        custom_row = QHBoxLayout()
        custom_rb = QRadioButton(t("zoom.custom", lang=self._lang), self)
        self._group.addButton(custom_rb)
        self._radios[None] = custom_rb
        self.custom_spin = QSpinBox(self)
        self.custom_spin.setRange(10, 400)
        self.custom_spin.setSuffix("%")
        self.custom_spin.setValue(clamped)
        custom_row.addWidget(custom_rb)
        custom_row.addWidget(self.custom_spin)
        layout.addLayout(custom_row)

        if clamped in self._radios:
            self._radios[clamped].setChecked(True)
        else:
            custom_rb.setChecked(True)

        self.custom_spin.valueChanged.connect(lambda _v: custom_rb.setChecked(True))
        for pct, rb in self._radios.items():
            if pct is not None:

                def _on_preset_toggled(checked: bool, val: int = pct) -> None:
                    if checked:
                        with QSignalBlocker(self.custom_spin):
                            self.custom_spin.setValue(val)

                rb.toggled.connect(_on_preset_toggled)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            parent=self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def selected_percent(self) -> int:
        for pct, rb in self._radios.items():
            if pct is not None and rb.isChecked():
                return pct
        return int(self.custom_spin.value())


class ExcelStatusBar(QStatusBar):
    """Status bar displaying edit mode, macro recording toggle, live selection stats, view modes, and zoom control."""

    view_mode_selected = Signal(str)
    macro_recording_toggled = Signal(bool)
    zoom_dialog_requested = Signal()
    lan_status_requested = Signal()

    def __init__(
        self,
        bridge: WorkbookBridge | None = None,
        grid_canvas: GridCanvas | None = None,
        parent: QWidget | None = None,
        *,
        lang: str | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge: WorkbookBridge | None = None
        self._grid_canvas: GridCanvas | None = None
        self._bridge_connections: list[tuple[object, object]] = []
        self._grid_connections: list[tuple[object, object]] = []
        self._lang: str = normalize_language(lang or get_language())
        self._raw_mode: str = "Ready"
        self._lan_mode: str = "offline"
        self._last_palette: ThemePalette = get_palette()
        self._enabled_stats: dict[str, bool] = {
            "average": True,
            "count": True,
            "numerical_count": False,
            "min": False,
            "max": False,
            "sum": True,
        }

        self.setSizeGripEnabled(False)
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setFixedHeight(24)
        self.setStyleSheet(
            f"QStatusBar {{ background-color: {HEADER_BG_COLOR}; border-top: 1px solid {GRID_LINE_COLOR}; color: {SUBTLE_TEXT_COLOR}; }}"
            "QStatusBar::item { border: none; }"
        )

        self.mode_label = QLabel(localized_mode_label("Ready", self._lang), self)
        self.mode_label.setContentsMargins(8, 0, 8, 0)
        self.mode_label.setStyleSheet("font-weight: 600; color: #323130;")
        self.addWidget(self.mode_label)

        self._macro_idle_icon = _make_macro_record_icon(False)
        self._macro_active_icon = _make_macro_record_icon(True)
        self.macro_record_btn = QToolButton(self)
        self.macro_record_btn.setObjectName("status_macro_record_btn")
        self.macro_record_btn.setCheckable(True)
        self.macro_record_btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self.macro_record_btn.setIcon(self._macro_idle_icon)
        self.macro_record_btn.setIconSize(QSize(12, 12))
        self.macro_record_btn.setText(t("status.record", lang=self._lang))
        self.macro_record_btn.setToolTip(t("status.record_tip", lang=self._lang))
        self.macro_record_btn.setFixedHeight(18)
        self.macro_record_btn.setStyleSheet(
            "QToolButton { background: transparent; color: #323130; border: 1px solid transparent; border-radius: 2px; padding: 0px 6px; font-size: 8.5pt; }"
            f"QToolButton:hover {{ background: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; }}"
            "QToolButton:checked { background: #FDE7E9; color: #A4262C; border: 1px solid #C42B1C; font-weight: 600; }"
        )
        self.macro_record_btn.clicked.connect(self._on_macro_record_clicked)
        self.addWidget(self.macro_record_btn)

        self.lan_status_btn = QToolButton(self)
        self.lan_status_btn.setObjectName("status_lan_btn")
        self.lan_status_btn.setFixedHeight(18)
        self.lan_status_btn.setToolTip(t("status.lan_tip", lang=self._lang))
        self.lan_status_btn.clicked.connect(self.lan_status_requested.emit)
        self.lan_status_btn.setVisible(False)
        self.addWidget(self.lan_status_btn)

        self.notice_label = QLabel("", self)
        self.notice_label.setContentsMargins(4, 0, 8, 0)
        self.notice_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        self.addWidget(self.notice_label, 1)

        self.aggregate_label = QLabel("", self)
        self.aggregate_label.setContentsMargins(8, 0, 12, 0)
        self.aggregate_label.setStyleSheet("color: #323130;")
        self.addPermanentWidget(self.aggregate_label)

        zoom_btn_style = (
            "QToolButton { background: transparent; color: #323130; border: none; font-weight: 600; padding: 0px 4px; }"
            f"QToolButton:hover {{ background: {EXCEL_GREEN_TINT}; color: {EXCEL_GREEN}; border-radius: 2px; }}"
            f"QToolButton:checked {{ background: {EXCEL_GREEN_TINT}; color: {EXCEL_GREEN}; border: 1px solid {EXCEL_GREEN}; border-radius: 2px; }}"
        )

        self._view_group = QButtonGroup(self)
        self._view_group.setExclusive(True)
        self.view_buttons: dict[str, QToolButton] = {}
        for mode_key in ("normal", "page_layout", "page_break_preview"):
            vbtn = QToolButton(self)
            vbtn.setIcon(_make_view_mode_icon(mode_key))
            vbtn.setIconSize(QSize(14, 14))
            vbtn.setToolTip(t(f"status.view.{mode_key}", lang=self._lang))
            vbtn.setCheckable(True)
            vbtn.setChecked(mode_key == "normal")
            vbtn.setFixedSize(22, 18)
            vbtn.setStyleSheet(zoom_btn_style)
            vbtn.clicked.connect(lambda _=False, m=mode_key: self._on_view_button_clicked(m))
            self._view_group.addButton(vbtn)
            self.view_buttons[mode_key] = vbtn
            self.addPermanentWidget(vbtn)

        self.zoom_out_btn = QToolButton(self)
        self.zoom_out_btn.setText("-")
        self.zoom_out_btn.setToolTip(t("status.zoom_out", lang=self._lang))
        self.zoom_out_btn.setFixedSize(20, 18)
        self.zoom_out_btn.setStyleSheet(zoom_btn_style)
        self.zoom_out_btn.clicked.connect(lambda: self.set_zoom_percent(self.zoom_percent() - 10))
        self.addPermanentWidget(self.zoom_out_btn)

        self.zoom_slider = QSlider(Qt.Orientation.Horizontal, self)
        self.zoom_slider.setRange(10, 400)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setSingleStep(5)
        self.zoom_slider.setPageStep(10)
        self.zoom_slider.setFixedWidth(110)
        self.zoom_slider.setToolTip(t("status.zoom", lang=self._lang))
        self.zoom_slider.setStyleSheet(
            f"QSlider::groove:horizontal {{ height: 3px; background: {GRID_LINE_COLOR}; border-radius: 1px; }}"
            f"QSlider::sub-page:horizontal {{ background: {EXCEL_GREEN}; border-radius: 1px; }}"
            f"QSlider::handle:horizontal {{ background: {EXCEL_GREEN}; width: 10px; height: 10px; margin: -4px 0; border-radius: 5px; }}"
        )
        self.zoom_slider.valueChanged.connect(self._on_slider_value_changed)
        self.addPermanentWidget(self.zoom_slider)

        self.zoom_in_btn = QToolButton(self)
        self.zoom_in_btn.setText("+")
        self.zoom_in_btn.setToolTip(t("status.zoom_in", lang=self._lang))
        self.zoom_in_btn.setFixedSize(20, 18)
        self.zoom_in_btn.setStyleSheet(zoom_btn_style)
        self.zoom_in_btn.clicked.connect(lambda: self.set_zoom_percent(self.zoom_percent() + 10))
        self.addPermanentWidget(self.zoom_in_btn)

        self.zoom_label = _ClickableZoomLabel("100%", self)
        self.zoom_label.setMinimumWidth(42)
        self.zoom_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.zoom_label.setStyleSheet("color: #323130;")
        self.zoom_label.clicked.connect(self.zoom_dialog_requested.emit)
        self.addPermanentWidget(self.zoom_label)

        self.apply_theme(get_palette())
        if bridge is not None or grid_canvas is not None:
            self.bind(bridge, grid_canvas)

    def apply_theme(self, palette: ThemePalette | None = None) -> None:
        """Apply active ``ThemePalette`` colors across the status bar."""
        pal = palette if palette is not None else get_palette()
        self._last_palette = pal
        self.setStyleSheet(
            f"QStatusBar {{ background-color: {pal.header_bg}; border-top: 1px solid {pal.grid_line}; color: {pal.subtle_text}; }}"
            "QStatusBar::item { border: none; }"
        )
        self.mode_label.setStyleSheet(f"font-weight: 600; color: {pal.header_text};")
        self.macro_record_btn.setStyleSheet(
            f"QToolButton {{ background: transparent; color: {pal.header_text}; border: 1px solid transparent; border-radius: 2px; padding: 0px 6px; font-size: 8.5pt; }}"
            f"QToolButton:hover {{ background: {pal.accent_tint}; border-color: {pal.accent}; }}"
            "QToolButton:checked { background: #FDE7E9; color: #A4262C; border: 1px solid #C42B1C; font-weight: 600; }"
        )
        self._apply_lan_status_style(pal)
        self.notice_label.setStyleSheet(f"color: {pal.subtle_text};")
        self.aggregate_label.setStyleSheet(f"color: {pal.header_text};")
        zoom_btn_style = (
            f"QToolButton {{ background: transparent; color: {pal.header_text}; border: none; font-weight: 600; padding: 0px 4px; }}"
            f"QToolButton:hover {{ background: {pal.accent_tint}; color: {pal.header_active_text}; border-radius: 2px; }}"
            f"QToolButton:checked {{ background: {pal.accent_tint}; color: {pal.header_active_text}; border: 1px solid {pal.accent}; border-radius: 2px; }}"
        )
        for vbtn in self.view_buttons.values():
            vbtn.setStyleSheet(zoom_btn_style)
        self.zoom_out_btn.setStyleSheet(zoom_btn_style)
        self.zoom_in_btn.setStyleSheet(zoom_btn_style)
        self.zoom_slider.setStyleSheet(
            f"QSlider::groove:horizontal {{ height: 3px; background: {pal.grid_line}; border-radius: 1px; }}"
            f"QSlider::sub-page:horizontal {{ background: {pal.accent}; border-radius: 1px; }}"
            f"QSlider::handle:horizontal {{ background: {pal.accent}; width: 10px; height: 10px; margin: -4px 0; border-radius: 5px; }}"
        )
        self.zoom_label.setStyleSheet(f"color: {pal.header_text};")

    def bind(
        self,
        bridge: WorkbookBridge | None = None,
        grid_canvas: GridCanvas | None = None,
    ) -> None:
        """Bind ``WorkbookBridge`` and ``GridCanvas`` signals to the status bar."""
        self._disconnect_bound()
        if bridge is None and grid_canvas is not None:
            bridge = grid_canvas.bridge
        self._bridge = bridge
        self._grid_canvas = grid_canvas

        if self._bridge is not None:
            for sig in (
                self._bridge.selection_changed,
                self._bridge.cell_committed,
                self._bridge.range_committed,
                self._bridge.sheet_changed,
                self._bridge.undo_state_changed,
                self._bridge.dimensions_changed,
                self._bridge.workbook_reset,
            ):
                self._connect_managed(self._bridge_connections, sig, self.refresh_aggregates)
            for sig in (
                self._bridge.view_mode_changed,
                self._bridge.sheet_changed,
            ):
                self._connect_managed(self._bridge_connections, sig, self._on_bridge_view_changed)
            self._connect_managed(
                self._bridge_connections,
                self._bridge.workbook_reset,
                self.sync_view_mode,
            )
            self._connect_managed(
                self._bridge_connections,
                self._bridge.macro_recording_changed,
                self.sync_macro_recording,
            )
            self._connect_managed(
                self._bridge_connections,
                self._bridge.workbook_reset,
                self._on_workbook_reset_macro,
            )
            self.sync_view_mode()
            self.sync_macro_recording(self._bridge.is_macro_recording())
        else:
            self.sync_macro_recording(False)

        if self._grid_canvas is not None:
            self._connect_managed(
                self._grid_connections,
                self._grid_canvas.zoom_changed,
                self._on_grid_zoom_changed,
            )
            self._connect_managed(
                self._grid_connections,
                self._grid_canvas.editing_started,
                self._on_editing_started,
            )
            self._connect_managed(
                self._grid_connections,
                self._grid_canvas.editing_finished,
                self._on_editing_finished,
            )
            self._connect_managed(
                self._grid_connections,
                self._grid_canvas.mode_changed,
                self.set_mode,
            )
            self._on_grid_zoom_changed(self._grid_canvas.zoom())

        self.refresh_aggregates()

    def _connect_managed(self, store: list[tuple[object, object]], signal, slot) -> None:
        signal.connect(slot)
        store.append((signal, slot))

    def _disconnect_bound(self) -> None:
        for sig, slot in self._bridge_connections:
            try:
                sig.disconnect(slot)  # type: ignore[attr-defined]
            except (RuntimeError, TypeError):
                pass
        for sig, slot in self._grid_connections:
            try:
                sig.disconnect(slot)  # type: ignore[attr-defined]
            except (RuntimeError, TypeError):
                pass
        self._bridge_connections.clear()
        self._grid_connections.clear()

    def _on_editing_started(self, _row: int, _col: int, _text: str) -> None:
        self.set_mode("Edit")

    def _on_editing_finished(self, _committed: bool) -> None:
        if self._grid_canvas is not None:
            self.set_mode(self._grid_canvas.current_mode_text())
        else:
            self.set_mode("Ready")

    def _on_slider_value_changed(self, value: int) -> None:
        clamped = max(10, min(400, int(value)))
        self.zoom_label.setText(f"{clamped}%")
        if self._grid_canvas is not None:
            self._grid_canvas.set_zoom(clamped / 100.0)

    def _on_grid_zoom_changed(self, factor: float) -> None:
        pct = max(10, min(400, round(float(factor) * 100.0)))
        with QSignalBlocker(self.zoom_slider):
            self.zoom_slider.setValue(pct)
        self.zoom_label.setText(f"{pct}%")

    def enabled_stats(self) -> dict[str, bool]:
        """Return currently enabled status-bar AutoCalculate fields."""
        return dict(self._enabled_stats)

    def set_stat_visible(self, key: str, enabled: bool) -> None:
        """Toggle visibility of an AutoCalculate statistic (``average``..``sum``) cleanly."""
        if key in self._enabled_stats:
            self._enabled_stats[key] = bool(enabled)
            self.refresh_aggregates()

    def build_customize_menu(self) -> QMenu:
        """Build the Office16 Customize Status Bar right-click menu."""
        menu = QMenu(self)
        hdr = menu.addAction(t("status.customize", lang=self._lang))
        hdr.setEnabled(False)
        labels = (
            ("average", t("status.average", lang=self._lang)),
            ("count", t("status.count", lang=self._lang)),
            ("numerical_count", t("status.numerical_count", lang=self._lang)),
            ("min", t("status.min", lang=self._lang)),
            ("max", t("status.max", lang=self._lang)),
            ("sum", t("status.sum", lang=self._lang)),
        )
        for key, label in labels:
            act = menu.addAction(label)
            act.setCheckable(True)
            act.setChecked(bool(self._enabled_stats.get(key, False)))
            act.toggled.connect(lambda checked, k=key: self.set_stat_visible(k, checked))
        return menu

    def contextMenuEvent(self, event: QContextMenuEvent) -> None:
        menu = self.build_customize_menu()
        menu.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        menu.popup(event.globalPos())
        event.accept()

    def refresh_aggregates(self) -> None:
        """Recompute live selection statistics from ``WorkbookBridge``."""
        if self._bridge is None:
            self.aggregate_label.setText("")
            return
        ranges = (
            self._grid_canvas.selection_ranges()
            if self._grid_canvas is not None
            else self._bridge.selection_ranges()
        )
        st = self._bridge.selection_full_stats(ranges)
        count_all = int(st["count_all"])
        num_count = int(st["num_count"])
        single_cell = len(ranges) == 1 and ranges[0][0] == ranges[0][2] and ranges[0][1] == ranges[0][3]
        if count_all == 0 or (num_count == 0 and count_all <= 1 and single_cell):
            self.aggregate_label.setText("")
            return

        parts: list[str] = []
        if self._enabled_stats.get("average") and st["average"] is not None:
            parts.append(f"{t('status.average', lang=self._lang)}: {format_stat_number(float(st['average']))}")
        if self._enabled_stats.get("count") and count_all > 0:
            parts.append(f"{t('status.count', lang=self._lang)}: {count_all}")
        if self._enabled_stats.get("numerical_count") and num_count > 0:
            parts.append(f"{t('status.numerical_count', lang=self._lang)}: {num_count}")
        if self._enabled_stats.get("min") and st["min"] is not None:
            parts.append(f"{t('status.min_short', lang=self._lang)}: {format_stat_number(float(st['min']))}")
        if self._enabled_stats.get("max") and st["max"] is not None:
            parts.append(f"{t('status.max_short', lang=self._lang)}: {format_stat_number(float(st['max']))}")
        if self._enabled_stats.get("sum") and st["sum"] is not None:
            parts.append(f"{t('status.sum', lang=self._lang)}: {format_stat_number(float(st['sum']))}")
        self.aggregate_label.setText("  ".join(parts))

    def aggregate_text(self) -> str:
        """Return the current selection aggregate summary string."""
        return self.aggregate_label.text()

    def mode_text(self) -> str:
        """Return the current status mode text (e.g. ``'Sẵn sàng'``, ``'Ready'``)."""
        return self.mode_label.text()

    def set_mode(self, mode: str) -> None:
        """Set the status bar mode indicator text (translating canonical modes cleanly)."""
        self._raw_mode = str(mode)
        self.mode_label.setText(localized_mode_label(self._raw_mode, self._lang))

    def apply_language(self, lang: str) -> None:
        """Retranslate status bar labels, aggregates, and tooltips live."""
        self._lang = normalize_language(lang)
        self.set_mode(self._raw_mode)
        self.lan_status_btn.setToolTip(t("status.lan_tip", lang=self._lang))
        for mk, vbtn in self.view_buttons.items():
            vbtn.setToolTip(t(f"status.view.{mk}", lang=self._lang))
        self.zoom_out_btn.setToolTip(t("status.zoom_out", lang=self._lang))
        self.zoom_in_btn.setToolTip(t("status.zoom_in", lang=self._lang))
        self.zoom_slider.setToolTip(t("status.zoom", lang=self._lang))
        self.zoom_label.setToolTip(tr("Mức thu phóng (nhấp để chọn)", "Zoom level (click to open Zoom dialog)", "확대/축소 수준 (클릭하여 열기)", lang=self._lang))
        self.sync_macro_recording()
        self.refresh_aggregates()

    def notice_text(self) -> str:
        """Return the current non-modal status notice text."""
        return self.notice_label.text()

    def set_notice(self, text: str) -> None:
        """Update the non-modal status notice text without overwriting mode or aggregates."""
        self.notice_label.setText(say(str(text)))

    def zoom_percent(self) -> int:
        """Return the current zoom percentage (``10..400``)."""
        return int(self.zoom_slider.value())

    def set_zoom_percent(self, pct: int) -> None:
        """Set zoom percentage (clamped ``10..400``) and sync ``GridCanvas``."""
        clamped = max(10, min(400, int(pct)))
        self.zoom_slider.setValue(clamped)

    def _on_view_button_clicked(self, mode: str) -> None:
        self.view_mode_selected.emit(mode)
        if self._bridge is not None:
            self._bridge.set_view_mode(mode)

    def _on_bridge_view_changed(self, _sheet: str) -> None:
        self.sync_view_mode()

    def sync_view_mode(self) -> None:
        mode = "normal"
        if self._bridge is not None:
            mode = self._bridge.get_view_mode()
        for key, btn in self.view_buttons.items():
            with QSignalBlocker(btn):
                btn.setChecked(key == mode)

    def _on_workbook_reset_macro(self) -> None:
        self.sync_macro_recording(
            self._bridge.is_macro_recording() if self._bridge is not None else False
        )

    def _on_macro_record_clicked(self) -> None:
        if self._bridge is not None:
            if self._bridge.is_macro_recording():
                self._bridge.stop_macro_recording()
                active = False
            else:
                self._bridge.start_macro_recording()
                active = True
            self.sync_macro_recording(active)
        else:
            active = bool(self.macro_record_btn.isChecked())
            self.sync_macro_recording(active)
        self.macro_recording_toggled.emit(active)

    def sync_macro_recording(self, recording: bool | None = None) -> None:
        """Synchronize the status bar macro recording button with bridge recording state."""
        active = (
            bool(recording)
            if recording is not None
            else (self._bridge.is_macro_recording() if self._bridge is not None else False)
        )
        with QSignalBlocker(self.macro_record_btn):
            self.macro_record_btn.setChecked(active)
        self.macro_record_btn.setText(t("status.recording" if active else "status.record", lang=self._lang))
        self.macro_record_btn.setIcon(
            self._macro_active_icon if active else self._macro_idle_icon
        )
        self.macro_record_btn.setToolTip(t("status.stop_tip" if active else "status.record_tip", lang=self._lang))

    def _apply_lan_status_style(self, pal: ThemePalette) -> None:
        mode = self._lan_mode
        if mode == "host":
            bg = "#1D462B" if pal.is_dark else "#DFF6DD"
            fg = "#E6F4EA" if pal.is_dark else "#107C10"
            bd = "#2B7A4B" if pal.is_dark else "#8AC98A"
        elif mode == "coedit":
            bg = "#1B3B5A" if pal.is_dark else "#E6F2FB"
            fg = "#D6ECFF" if pal.is_dark else "#0F6CBD"
            bd = "#2C6396" if pal.is_dark else "#93C5F2"
        elif mode in ("pending", "readonly"):
            bg = "#3A2F1B" if pal.is_dark else "#FFF4CE"
            fg = "#FCEBB2" if pal.is_dark else "#7A5B00"
            bd = "#D29200" if pal.is_dark else "#E6C233"
        else:
            bg, fg, bd = "transparent", pal.header_text, "transparent"
        self.lan_status_btn.setStyleSheet(
            f"QToolButton {{ background: {bg}; color: {fg}; border: 1px solid {bd}; border-radius: 2px; padding: 0px 7px; font-size: 8.5pt; font-weight: 600; }}"
            f"QToolButton:hover {{ border-color: {pal.accent}; }}"
        )

    def set_lan_status(self, text: str, mode: str = "offline") -> None:
        """Update the LAN session status pill in the status bar."""
        self._lan_mode = str(mode or "offline").lower()
        clean = str(text or "").strip()
        self.lan_status_btn.setText(clean)
        self.lan_status_btn.setVisible(bool(clean) and self._lan_mode != "offline")
        self._apply_lan_status_style(self._last_palette)
