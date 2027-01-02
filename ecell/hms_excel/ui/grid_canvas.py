"""Virtualized ``QPainter`` Excel grid viewport supporting 1,048,576 x 16,384 cells."""

from __future__ import annotations

import math
import re
import sys
import time
import uuid
import weakref
from typing import TYPE_CHECKING, Any, Callable

from PySide6.QtCore import (
    QBuffer,
    QIODevice,
    QMimeData,
    QPoint,
    QPointF,
    QRect,
    QRectF,
    QSignalBlocker,
    Qt,
    QTimer,
    QUrl,
    Signal,
)
from PySide6.QtGui import (
    QBrush,
    QColor,
    QContextMenuEvent,
    QDesktopServices,
    QFont,
    QFontMetrics,
    QFontMetricsF,
    QImage,
    QInputMethodEvent,
    QKeyEvent,
    QLinearGradient,
    QMouseEvent,
    QPainter,
    QPainterPath,
    QPaintEvent,
    QPen,
    QPixmap,
    QPolygonF,
    QResizeEvent,
    QWheelEvent,
)
from PySide6.QtWidgets import (
    QApplication,
    QDialog,
    QLineEdit,
    QListWidget,
    QMenu,
    QMessageBox,
    QScrollBar,
    QStyle,
    QToolTip,
    QVBoxLayout,
    QWidget,
)

from hms_excel_core import (
    MAX_COLS,
    MAX_ROWS,
    r1c1_formula_to_a1_py,
    shift_formula as core_shift_formula,
)

from hms_excel.bridge import (
    WorkbookBridge,
    coalesce_coords_to_ranges,
    col_to_letters,
    coord_to_a1,
    parse_a1_or_range,
    parse_tsv,
)
from hms_excel.ui.cell_editor import CellEditor
from hms_excel.ui.rich_text import adapt_runs
from hms_excel.ui.accessibility import install_grid_accessibility, notify_grid_accessibility
from hms_excel.ui.cell_render_helpers import (
    FILL_BRUSH_STYLES,
    build_smooth_ink_path,
    draw_border_edge_parity,
    draw_cell_text_with_parity,
    with_line_breaks,
    merge_hover_style_preview,
    paint_camera_picture_range,
    paint_cell_fill_parity,
    paint_cell_image_in_rect,
)
from hms_excel.ui.dml_shape import paint_drawing
from hms_excel.ui.fill_series import resolve_series_fill_values
from hms_excel.ui.formula_editing import (
    close_popup_menu,
    collect_paste_name_items,
    extract_formula_references,
    format_point_ref,
    is_formula_point_position,
    without_array_braces,
)
if TYPE_CHECKING:
    from hms_excel.ui.charts.chart_renderer import ChartHitTarget
from hms_excel.ui import theme as _ui_theme
from hms_excel.ui.user_entry import formula_from_user, is_date_format
from hms_excel.ui.connectors import follow
from hms_excel.ui.dml_edit import xml_of
from hms_excel.ui.object_drag import ObjectDrag
from hms_excel.ui.mini_toolbar import MiniFormattingToolbar
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    COL_HEADER_HEIGHT,
    CORNER_TRIANGLE_COLOR,
    DEFAULT_COL_WIDTH,
    DEFAULT_ROW_HEIGHT,
    FILL_HANDLE_SIZE,
    FILL_PREVIEW_BORDER_COLOR,
    GRID_BG_COLOR,
    GRID_LINE_COLOR,
    HEADER_ACTIVE_BG_COLOR,
    HEADER_ACTIVE_TEXT_COLOR,
    HEADER_BG_COLOR,
    HEADER_BORDER_COLOR,
    HEADER_TEXT_COLOR,
    MAX_ZOOM,
    MIN_COL_WIDTH,
    MIN_ROW_HEIGHT,
    MIN_ZOOM,
    ROW_HEADER_MIN_WIDTH,
    SELECTION_BORDER_COLOR,
    ThemePalette,
    UI_FONT_FAMILY,
    get_palette,
    make_cell_font,
    make_header_font,
    scrollbar_qss,
    selection_fill_qcolor,
)

_FREEZE_DIVIDER_COLOR = "#8A8886"
_GLOBAL_CLIPBOARD_SNAPSHOT: dict[str, Any] | None = None
_GLOBAL_CLIPBOARD_OS_OWNED: bool = True
_SETTING_CLIPBOARD_DEPTH: int = 0
_CANVAS_CLIPBOARD_INSTANCES: weakref.WeakSet[GridCanvas] = weakref.WeakSet()
_HYPERLINK_BLUE_RGB = 0x0563C1

_FILL_BRUSH_STYLES = FILL_BRUSH_STYLES

_PEN_LINE_STYLES: dict[str, Qt.PenStyle] = {
    "continuous": Qt.PenStyle.SolidLine,
    "dash": Qt.PenStyle.DashLine,
    "dot": Qt.PenStyle.DotLine,
    "dash_dot": Qt.PenStyle.DashDotLine,
    "dash_dot_dot": Qt.PenStyle.DashDotDotLine,
    "slant_dash_dot": Qt.PenStyle.DashDotDotLine,
    "double": Qt.PenStyle.SolidLine,
}

_BORDER_WEIGHT_PX: dict[str, float] = {
    "hairline": 0.75,
    "thin": 1.0,
    "medium": 2.0,
    "thick": 3.0,
}


def _clamp(val: int, lo: int, hi: int) -> int:
    return max(lo, min(hi, val))


def _rgb_qcolor(rgb: int) -> QColor:
    return QColor((rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF)


_OBJECT_FORMAT = "application/x-hms-ecell-object"
#: The shape or picture copied last, whole; the clipboard carries its key.
_COPIED_OBJECT: dict[str, Any] | None = None


def _png_of(image: QImage) -> bytes:
    buffer = QBuffer()
    buffer.open(QIODevice.OpenModeFlag.WriteOnly)
    image.save(buffer, "PNG")
    return bytes(buffer.data().data())


def _object_picture(canvas: GridCanvas, drw: dict[str, Any]) -> QImage:
    """An object drawn alone, twice as fine as the screen."""
    _x, _y, w, h = drw["rect"]
    image = QImage(max(1, round(w * 2)), max(1, round(h * 2)), QImage.Format.Format_ARGB32_Premultiplied)
    image.fill(Qt.GlobalColor.transparent)
    painter = QPainter(image)
    painter.scale(2.0 / canvas._zoom, 2.0 / canvas._zoom)
    rect = QRectF(0.0, 0.0, w * canvas._zoom, h * canvas._zoom)
    (canvas._paint_picture_drawing if drw["kind"] == "picture" else canvas._paint_shape_or_textbox)(painter, drw, rect)
    painter.end()
    return image


class GridCanvas(QWidget):
    """High-FPS virtualized spreadsheet viewport backed by ``WorkbookBridge``."""

    editor_text_changed = Signal(str)
    editing_started = Signal(int, int, str)
    editing_finished = Signal(bool)
    zoom_changed = Signal(float)
    format_painter_changed = Signal(str)
    drawing_selection_changed = Signal(object)
    slicer_selection_changed = Signal(object)
    timeline_selection_changed = Signal(object)
    chart_edit_requested = Signal(int)
    shape_edit_requested = Signal(int)
    form_control_edit_requested = Signal(int)
    context_command_requested = Signal(str)
    mini_font_family_requested = Signal(str)
    mini_font_size_requested = Signal(float)
    mini_font_color_requested = Signal(object)
    mini_fill_color_requested = Signal(object)
    mini_border_preset_requested = Signal(str)
    hyperlink_activated = Signal(str)
    status_notice = Signal(str)
    mode_changed = Signal(str)
    formula_bar_focus_requested = Signal()
    selection_dimensions_changed = Signal(str)

    def __init__(
        self,
        bridge: WorkbookBridge | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge if bridge is not None else WorkbookBridge()
        self._zoom = 1.0
        self._show_gridlines = self._bridge.get_show_gridlines()
        self._show_headings = self._bridge.get_show_headings()
        self._right_to_left = bool(self._bridge.get_window_view().get("right_to_left", False))
        self._view_mode = self._bridge.get_view_mode()
        self._drag_break_old_idx: int = -1
        self._drag_break_new_idx: int = -1
        self._drag_break_was_manual: bool = False
        self._top_row = 0
        self._left_col = 0
        self._split_top_row = 0
        self._split_left_col = 0
        self._active_pane: str = self._bridge.get_split_active_pane() or "bottomRight"
        self._prev_split_panes: tuple[int, int] = self._bridge.get_split_panes()
        self._split_drag_preview: tuple[int, int] | None = None
        self._hover_style_preview: dict[str, Any] | None = None
        self._page_layout_margin_drag: tuple[str, float, float] | None = None
        self._pl_hf_editor: QLineEdit | None = None
        self._pl_hf_edit_target: tuple[str, str] | None = None
        self._anchor: tuple[int, int] = self._bridge.active_cell()
        self._lead: tuple[int, int] = self._bridge.active_cell()
        self._current_sheet: str = self._bridge.active_sheet()
        self._sheet_scroll_state: dict[str, tuple[int, int]] = {}

        self._drag_mode: str | None = None
        self._drag_target_index = 0
        self._drag_start_pos = 0.0
        self._drag_start_size = 0.0
        self._drag_preview_size: float | None = None
        self._fill_drag_target: tuple[int, int] | None = None
        self._fill_ctrl_mode: bool = False
        self._end_mode: bool = False
        self._extend_mode: bool = False
        self._add_mode: bool = False
        self._active_scroll_tooltip: str = ""
        self._drag_pre_selection: tuple[tuple[int, int], tuple[int, int], list[tuple[int, int, int, int]]] | None = None
        self._last_drag_pos: QPointF | None = None
        self._auto_scroll_timer = QTimer(self)
        self._auto_scroll_timer.setInterval(55)
        self._auto_scroll_timer.timeout.connect(self._on_auto_scroll_tick)
        self._move_drag_shift: QPointF = QPointF()
        self._move_start_cell: tuple[int, int] | None = None
        self._move_dest_range: tuple[int, int, int, int] | None = None
        self._move_copy_mode: bool = False
        self._move_drag_button: Qt.MouseButton = Qt.MouseButton.NoButton
        self._move_source_range: tuple[int, int, int, int] | None = None
        self._border_drag_menu: QMenu | None = None
        self._suppress_next_context_menu: bool = False
        self._editing_active: bool = False
        self._edit_cell: tuple[int, int] | None = None

        self._style_cache: dict[int, dict[str, Any]] = {}
        self._font_cache: dict[tuple[str, float, bool, bool, bool, bool, float], QFont] = {}

        self._painter_mode: str = "off"  # "off" | "single" | "locked"
        self._painter_styles: list[list[dict[str, Any]]] | None = None
        self._painter_src_range: tuple[int, int, int, int] | None = None
        self._clipboard_marquee: tuple[str, str, tuple[int, int, int, int]] | None = None
        self._clipboard_snapshot: dict[str, Any] | None = None
        self._external_clipboard_dirty: bool = False
        self._setting_clipboard: bool = False
        cb = QApplication.clipboard()
        if cb is not None:
            cb.dataChanged.connect(self._on_os_clipboard_changed)
        _CANVAS_CLIPBOARD_INSTANCES.add(self)
        self._point_anchor: tuple[int, int] = (0, 0)
        self._point_lead: tuple[int, int] = (0, 0)
        self._point_anchor_valid: bool = False
        self._point_axis_mode: str = "cell"
        self._external_point_handler: Callable[[str, int, int, int, int], bool] | None = None
        self._last_validation_alert: dict[str, Any] | None = None
        self._active_validation_alert_box: QMessageBox | None = None
        self._validation_alert_handler: Callable[[dict[str, Any]], str] | None = None
        self._active_filter_popup: Any = None
        self._dv_dropdown_menu: QDialog | None = None
        self._active_context_menu: QMenu | None = None
        self._active_form_combo_menu: QMenu | None = None
        self._mini_toolbar: Any = None
        self._error_action_menu: QMenu | None = None
        self._active_formula_text: str | None = None
        self._rendered_audit_arrows: list[
            tuple[QPointF, QPointF, tuple[int, int], tuple[str, int, int, int, int, bool]]
        ] = []
        self._ignored_error_cells: dict[str, set[tuple[int, int]]] = {}
        self._selected_drawing_id: int | None = None
        self._selected_slicer_id: int | None = None
        self._selected_timeline_id: int | None = None
        self._timeline_drag_select: dict[str, Any] | None = None
        self._timeline_scroll_offsets: dict[int, int] = {}
        self._show_all_comments: bool = False
        self._hovered_comment_cell: tuple[int, int] | None = None
        self._ink_tool_mode: str = "off"
        self._ink_color_rgb: int = 0x1F1F1F
        self._ink_width_px: float = 2.5
        self._ink_opacity: float = 1.0
        self._ink_tool_styles: dict[str, tuple[int, float, float]] = {
            "pen": (0x1F1F1F, 2.5, 1.0),
            "highlighter": (0xFFF100, 12.0, 0.42),
        }
        self._active_ink_points: list[tuple[float, float]] = []
        self._remote_peers: list[dict[str, Any]] = []
        self._hovered_chart_target: tuple[int, ChartHitTarget] | None = None
        self._chart_hit_targets: dict[int, list[ChartHitTarget]] = {}
        self._slicer_item_rects: dict[tuple[int, str], QRectF] = {}
        self._slicer_clear_rects: dict[int, QRectF] = {}
        self._picture_cache: dict[int, QImage] = {}
        self._cell_image_qimage_cache: dict[bytes, QImage] = {}
        self._float_drag_kind: str | None = None
        self._float_drag_id: int | None = None
        self._float_drag_handle: str | None = None
        self._float_drag_origin_pos: QPointF = QPointF()
        self._float_drag_start_rect: tuple[float, float, float, float] = (0.0, 0.0, 100.0, 100.0)
        self._float_drag_preview_rect: tuple[float, float, float, float] | None = None
        self.object_drag = ObjectDrag(self)

        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setMouseTracking(True)
        self.setAttribute(Qt.WidgetAttribute.WA_InputMethodEnabled, True)
        self.setAttribute(Qt.WidgetAttribute.WA_OpaquePaintEvent, True)
        self._theme_palette: ThemePalette = get_palette()
        install_grid_accessibility()

        sb_style = scrollbar_qss(self._theme_palette)

        self.v_scroll = QScrollBar(Qt.Orientation.Vertical, self)
        self.v_scroll.setStyleSheet(sb_style)
        self.v_scroll.setRange(0, MAX_ROWS - 1)
        self.v_scroll.setSingleStep(1)
        self.v_scroll.valueChanged.connect(self._on_v_scroll_changed)
        self.v_scroll.sliderMoved.connect(self._on_v_slider_moved)
        self.v_scroll.sliderReleased.connect(self._clear_scroll_tooltip)

        self.h_scroll = QScrollBar(Qt.Orientation.Horizontal, self)
        self.h_scroll.setStyleSheet(sb_style)
        self.h_scroll.setRange(0, MAX_COLS - 1)
        self.h_scroll.setSingleStep(1)
        self.h_scroll.valueChanged.connect(self._on_h_scroll_changed)
        self.h_scroll.sliderMoved.connect(self._on_h_slider_moved)
        self.h_scroll.sliderReleased.connect(self._clear_scroll_tooltip)

        self.editor = CellEditor(self)
        self.editor.set_defined_name_provider(self._paste_name_items)
        self.editor.commit_requested.connect(self._on_editor_commit)
        self.editor.batch_commit_requested.connect(self._on_editor_batch_commit)
        self.editor.array_commit_requested.connect(self.commit_array_edit)
        self.editor.cancel_requested.connect(self._on_editor_cancel)
        self.editor.textEdited.connect(self._on_editor_text_edited)
        self.editor.content_size_changed.connect(self._on_editor_content_size_changed)

        self._bridge_connections: list[tuple[Any, Any]] = []
        bridge_pairs: tuple[tuple[Any, Any], ...] = (
            (self._bridge.cell_committed, self._on_bridge_cell_committed),
            (self._bridge.range_committed, self._on_bridge_range_committed),
            (self._bridge.selection_changed, self._on_bridge_selection_changed),
            (self._bridge.sheet_changed, self._on_bridge_sheet_changed),
            (self._bridge.sheet_renamed, self._on_bridge_sheet_renamed),
            (self._bridge.undo_state_changed, self._on_bridge_mutated),
            (self._bridge.dimensions_changed, self._on_bridge_dimensions_changed),
            (self._bridge.style_changed, self._on_bridge_style_changed),
            (self._bridge.freeze_panes_changed, self._on_bridge_freeze_changed),
            (self._bridge.split_panes_changed, self._on_bridge_freeze_changed),
            (self._bridge.workbook_reset, self._on_bridge_workbook_reset),
            (self._bridge.show_formulas_changed, self._on_show_formulas_changed),
            (self._bridge.audit_arrows_changed, self._on_audit_arrows_changed),
            (self._bridge.defined_names_changed, self.update),
            (self._bridge.tables_changed, self._on_bridge_update_only),
            (self._bridge.filters_changed, self._on_bridge_dimensions_changed),
            (self._bridge.cf_rules_changed, self._on_bridge_update_only),
            (self._bridge.validation_changed, self._on_bridge_update_only),
            (self._bridge.outline_changed, self._on_bridge_dimensions_changed),
            (self._bridge.circle_invalid_changed, self._on_bridge_update_only),
            (self._bridge.drawings_changed, self._on_bridge_float_update),
            (self._bridge.charts_changed, self._on_bridge_float_update),
            (self._bridge.pivots_changed, self._on_bridge_float_update),
            (self._bridge.comments_changed, self._on_bridge_update_only),
            (self._bridge.ink_changed, self._on_bridge_update_only),
            (self._bridge.hyperlinks_changed, self._on_bridge_update_only),
            (self._bridge.options_changed, self._on_options_changed),
            (self._bridge.sparklines_changed, self._on_bridge_update_only),
            (self._bridge.view_mode_changed, self._on_bridge_view_changed),
            (self._bridge.page_setup_changed, self._on_bridge_page_setup_changed),
        )
        for sig, slot in bridge_pairs:
            sig.connect(slot)
            self._bridge_connections.append((sig, slot))

        self._sync_freeze_scroll_bounds()
        self._layout_scrollbars()

    def _on_bridge_update_only(self, *_args: Any) -> None:
        self.update()

    def _on_bridge_float_update(self, *_args: Any) -> None:
        self._on_float_layer_changed()

    def _disconnect_bridge_signals(self) -> None:
        for sig, slot in self._bridge_connections:
            try:
                sig.disconnect(slot)
            except (RuntimeError, TypeError):
                pass
        self._bridge_connections.clear()

    @property
    def bridge(self) -> WorkbookBridge:
        return self._bridge

    def active_cell(self) -> tuple[int, int]:
        return self._bridge.active_cell()

    def is_editing(self) -> bool:
        return self._editing_active

    def selection_range(self) -> tuple[int, int, int, int]:
        return self._bridge.selection_range()

    def selection_ranges(self) -> list[tuple[int, int, int, int]]:
        return self._bridge.selection_ranges()

    def zoom(self) -> float:
        return self._zoom

    def zoom_percent(self) -> int:
        return int(round(self._zoom * 100.0))

    def set_zoom_percent(self, pct: int) -> None:
        self.set_zoom(float(max(10, min(400, int(pct)))) / 100.0)

    def right_to_left(self) -> bool:
        return self._right_to_left

    def set_hover_style_preview(self, patch: dict[str, Any] | None) -> None:
        """Apply a non-mutating hover style preview over the current selection."""
        self._hover_style_preview = patch
        self.update()

    def clear_hover_style_preview(self) -> None:
        """Clear any active non-mutating hover style preview."""
        if self._hover_style_preview is not None:
            self._hover_style_preview = None
            self.update()

    def split_panes(self) -> tuple[int, int]:
        return self._bridge.get_split_panes()

    def active_pane(self) -> str:
        return self._active_pane

    def set_active_pane(self, pane_key: str) -> None:
        if pane_key in ("topLeft", "topRight", "bottomLeft", "bottomRight"):
            self._active_pane = pane_key
            self._sync_freeze_scroll_bounds()
            self.update()

    def pane_scroll(self, pane_key: str) -> tuple[int, int]:
        fr, fc = self._freeze_panes()
        if fr or fc:
            r = 0 if pane_key in ("topLeft", "topRight") else self._top_row
            c = 0 if pane_key in ("topLeft", "bottomLeft") else self._left_col
            return r, c
        sr, sc = self.split_panes()
        r = self._split_top_row if (sr > 0 and pane_key in ("topLeft", "topRight")) else self._top_row
        c = self._split_left_col if (sc > 0 and pane_key in ("topLeft", "bottomLeft")) else self._left_col
        return r, c

    def set_pane_scroll(self, pane_key: str, top_row: int, left_col: int) -> None:
        fr, fc = self._freeze_panes()
        sr, sc = self.split_panes()
        nr = _clamp(int(top_row), fr, MAX_ROWS - 1)
        nc = _clamp(int(left_col), fc, MAX_COLS - 1)
        if not (fr or fc) and (sr > 0 or sc > 0):
            if sr > 0 and pane_key in ("topLeft", "topRight"):
                self._split_top_row = nr
            else:
                self._top_row = nr
            if sc > 0 and pane_key in ("topLeft", "bottomLeft"):
                self._split_left_col = nc
            else:
                self._left_col = nc
        else:
            self._top_row = nr
            self._left_col = nc
        self._sync_freeze_scroll_bounds()
        self.update()

    def split_divider_rects(self) -> dict[str, QRectF]:
        fr, fc = self._freeze_panes()
        if fr > 0 or fc > 0:
            return {}
        sr, sc = self._split_drag_preview if self._split_drag_preview is not None else self._bridge.get_split_panes()
        if sr <= 0 and sc <= 0:
            return {}
        _fro, _sro, _fco, _sco, rh_w, ch_h, split_h, split_w, vp = self._pane_geometry()
        grid_left, grid_right, _rh_x = self._grid_bounds(vp, rh_w, ch_h)
        out: dict[str, QRectF] = {}
        bar = 4.0
        if sr > 0 and split_h > 0.0:
            y = float(ch_h) + split_h
            out["h"] = QRectF(grid_left, y - 1.0, max(1.0, grid_right - grid_left), bar + 2.0)
        if sc > 0 and split_w > 0.0:
            x = (grid_right - split_w - bar) if self._right_to_left else (grid_left + split_w)
            out["v"] = QRectF(x - 1.0, float(ch_h), bar + 2.0, max(1.0, vp.height() - ch_h))
        if "h" in out and "v" in out:
            out["both"] = out["h"].intersected(out["v"]).adjusted(-2.0, -2.0, 2.0, 2.0)
        return out

    def set_zoom(self, factor: float) -> None:
        clamped = max(MIN_ZOOM, min(MAX_ZOOM, float(factor)))
        if abs(clamped - self._zoom) < 1e-6:
            return
        self._zoom = clamped
        if self._editing_active:
            self._position_editor()
            self.editor.setFont(make_cell_font(self._zoom))
        self._sync_scroll_steps()
        self.zoom_changed.emit(self._zoom)
        self.update()

    def show_gridlines(self) -> bool:
        return self._show_gridlines

    def set_show_gridlines(self, visible: bool) -> None:
        flag = bool(visible)
        if flag == self._show_gridlines:
            return
        self._show_gridlines = flag
        self.update()

    def show_headings(self) -> bool:
        return self._show_headings

    def set_show_headings(self, visible: bool) -> None:
        flag = bool(visible)
        if flag == self._show_headings:
            return
        self._show_headings = flag
        if self._editing_active:
            self._position_editor()
        self._sync_scroll_steps()
        self.update()

    def show_formulas(self) -> bool:
        return self._bridge.show_formulas

    def view_mode(self) -> str:
        return self._view_mode

    def set_view_mode(self, mode: str) -> None:
        self._bridge.set_view_mode(mode)

    def _sync_view_state_from_bridge(self) -> None:
        wv = self._bridge.get_window_view()
        self._view_mode = str(wv.get("view_mode", "normal"))
        self._show_gridlines = bool(wv.get("show_gridlines", True))
        self._show_headings = bool(wv.get("show_headings", True))
        rtl_changed = self._right_to_left != bool(wv.get("right_to_left", False))
        self._right_to_left = bool(wv.get("right_to_left", False))
        if self._view_mode != "page_layout":
            self.commit_page_layout_zone(cancel=True)
        if rtl_changed:
            self._sync_freeze_scroll_bounds()
        if self._editing_active:
            self._position_editor()
        self._sync_scroll_steps()
        self.update()

    def _on_bridge_view_changed(self, sheet: str) -> None:
        if sheet.lower() == self._bridge.active_sheet().lower():
            self._sync_view_state_from_bridge()

    def _on_bridge_page_setup_changed(self, sheet: str) -> None:
        if sheet.lower() == self._bridge.active_sheet().lower() and self._view_mode != "normal":
            self.update()

    def _row_y_for_break_drag(self, row: int) -> float | None:
        frozen_rows, scroll_rows, *_ = self._pane_geometry()
        all_rows = frozen_rows + scroll_rows
        for r, ry, _rh in all_rows:
            if r == row:
                return float(ry)
        if all_rows and all_rows[-1][0] + 1 == row:
            return float(all_rows[-1][1] + all_rows[-1][2])
        return None

    def _col_x_for_break_drag(self, col: int) -> float | None:
        _, _, frozen_cols, scroll_cols, *_ = self._pane_geometry()
        all_cols = frozen_cols + scroll_cols
        rtl = self._right_to_left
        for c, cx, cw in all_cols:
            if c == col:
                return float(cx + cw if rtl else cx)
        if all_cols and all_cols[-1][0] + 1 == col:
            _last_c, last_x, last_w = all_cols[-1]
            return float(last_x if rtl else (last_x + last_w))
        return None

    def _hit_test_page_break(self, pos: QPointF) -> tuple[str, int, bool] | None:
        if self._view_mode != "page_break_preview":
            return None
        _, _, _, _, rh_w, ch_h, _, _, vp = self._pane_geometry()
        grid_left, grid_right, _ = self._grid_bounds(vp, rh_w, ch_h)
        if pos.x() < grid_left or pos.y() < ch_h or pos.x() > grid_right or pos.y() > vp.height():
            return None
        pagination = self._bridge.compute_print_pages()
        manual_rows = [int(v) for v in pagination.get("manual_row_breaks", [])]
        auto_rows = [int(v) for v in pagination.get("auto_row_breaks", [])]
        for idx in manual_rows:
            yb = self._row_y_for_break_drag(idx)
            if yb is not None and abs(pos.y() - yb) <= 5.0:
                return ("row", idx, True)
        for idx in auto_rows:
            if idx in manual_rows:
                continue
            yb = self._row_y_for_break_drag(idx)
            if yb is not None and abs(pos.y() - yb) <= 5.0:
                return ("row", idx, False)
        manual_cols = [int(v) for v in pagination.get("manual_col_breaks", [])]
        auto_cols = [int(v) for v in pagination.get("auto_col_breaks", [])]
        for idx in manual_cols:
            xb = self._col_x_for_break_drag(idx)
            if xb is not None and abs(pos.x() - xb) <= 5.0:
                return ("col", idx, True)
        for idx in auto_cols:
            if idx in manual_cols:
                continue
            xb = self._col_x_for_break_drag(idx)
            if xb is not None and abs(pos.x() - xb) <= 5.0:
                return ("col", idx, False)
        return None

    def _check_cell_editable(self, row: int, col: int) -> bool:
        if self._bridge.is_read_only:
            self.status_notice.emit(
                self._bridge.read_only_reason
                or "Tài liệu đang ở chế độ Chỉ đọc (Read-Only)."
            )
            return False
        if not self._bridge.is_cell_editable(row, col):
            self.status_notice.emit(
                "The cell or chart you're trying to change is on a protected sheet. "
                "To make a change, unprotect the sheet."
            )
            return False
        return True

    def _check_range_editable(self, r0: int, c0: int, r1: int, c1: int) -> bool:
        if self._bridge.is_read_only:
            self.status_notice.emit(
                self._bridge.read_only_reason
                or "Tài liệu đang ở chế độ Chỉ đọc (Read-Only)."
            )
            return False
        if not self._bridge.get_protection_status().get("sheet_protection_active", False):
            return True
        if (r1 - r0 + 1) * (c1 - c0 + 1) <= 10_000:
            for rr in range(r0, r1 + 1):
                for cc in range(c0, c1 + 1):
                    if not self._check_cell_editable(rr, cc):
                        return False
            return True
        return self._check_cell_editable(r0, c0) and self._check_cell_editable(r1, c1)

    def _try_undo_redo(self, *, redo: bool) -> None:
        try:
            if redo:
                self._bridge.redo()
            else:
                self._bridge.undo()
        except ValueError as exc:
            self.status_notice.emit(str(exc))

    def _paint_view_mode_overlay(
        self,
        painter: QPainter,
        all_rows: list[tuple[int, float, float]],
        all_cols: list[tuple[int, float, float]],
        rh_w: int,
        ch_h: int,
        vp: QRect,
        *,
        layer: str = "all",
    ) -> None:
        if self._view_mode == "normal" or not all_rows or not all_cols:
            return
        draw_underlay = layer in ("all", "underlay")
        draw_badge = layer in ("all", "badge")
        pagination = self._bridge.compute_print_pages()
        row_map = {r: (ry, rh) for r, ry, rh in all_rows}
        col_map = {c: (cx, cw) for c, cx, cw in all_cols}
        x_start, x_end, _rh_x = self._grid_bounds(vp, rh_w, ch_h)
        y_start = float(ch_h)
        y_end = min(float(vp.height()), all_rows[-1][1] + all_rows[-1][2])

        painter.save()
        painter.setClipRect(QRectF(x_start, y_start, max(1.0, x_end - x_start), max(1.0, y_end - y_start)))

        if self._view_mode == "page_break_preview":
            if draw_underlay:
                # Shade non-print outside area subtly when print areas/used bounds are narrower
                pages = pagination.get("pages") or []
                vp_grid = QRectF(
                    x_start,
                    y_start,
                    max(0.0, x_end - x_start),
                    max(0.0, float(vp.height()) - y_start),
                )
                page_rects: list[tuple[dict[str, Any], QRectF]] = []
                for pg in pages:
                    r0, r1 = pg["row_range"]
                    c0, c1 = pg["col_range"]
                    xs = [vx for c, (vx, _vw) in col_map.items() if c0 <= c <= c1]
                    xe = [vx + vw for c, (vx, vw) in col_map.items() if c0 <= c <= c1]
                    ys = [vy for r, (vy, _vh) in row_map.items() if r0 <= r <= r1]
                    ye = [vy + vh for r, (vy, vh) in row_map.items() if r0 <= r <= r1]
                    if xs and xe and ys and ye:
                        page_rects.append(
                            (pg, QRectF(min(xs), min(ys), max(xe) - min(xs), max(ye) - min(ys)))
                        )
                if pages:
                    shade_path = QPainterPath()
                    shade_path.addRect(vp_grid)
                    for _pg, prect in page_rects:
                        sub = QPainterPath()
                        sub.addRect(prect)
                        shade_path = shade_path.subtracted(sub)
                    painter.fillPath(shade_path, QColor(15, 23, 42, 38))

                wf = QFont(UI_FONT_FAMILY, max(14, round(24 * self._zoom)))
                wf.setBold(True)
                painter.setFont(wf)
                for pg, rect in page_rects:
                    painter.setPen(QColor(15, 84, 153, 45))
                    painter.drawText(rect, int(Qt.AlignmentFlag.AlignCenter), f"Page {pg['page_number']}")
                    painter.setPen(QPen(QColor("#0F5499"), 1.6, Qt.PenStyle.SolidLine))
                    painter.setBrush(Qt.BrushStyle.NoBrush)
                    painter.drawRect(rect)

                manual_rows = set(int(v) for v in pagination.get("manual_row_breaks", []))
                auto_rows = set(int(v) for v in pagination.get("auto_row_breaks", []))
                for r in auto_rows - manual_rows:
                    yb = self._row_y_for_break_drag(r)
                    if yb is not None:
                        painter.setPen(QPen(QColor("#0F5499"), 1.5, Qt.PenStyle.DashLine))
                        painter.drawLine(QPointF(x_start, yb), QPointF(x_end, yb))
                for r in manual_rows:
                    yb = self._row_y_for_break_drag(r)
                    if yb is not None:
                        painter.setPen(QPen(QColor("#0F5499"), 2.2, Qt.PenStyle.SolidLine))
                        painter.drawLine(QPointF(x_start, yb), QPointF(x_end, yb))

                manual_cols = set(int(v) for v in pagination.get("manual_col_breaks", []))
                auto_cols = set(int(v) for v in pagination.get("auto_col_breaks", []))
                for c in auto_cols - manual_cols:
                    xb = self._col_x_for_break_drag(c)
                    if xb is not None:
                        painter.setPen(QPen(QColor("#0F5499"), 1.5, Qt.PenStyle.DashLine))
                        painter.drawLine(QPointF(xb, y_start), QPointF(xb, y_end))
                for c in manual_cols:
                    xb = self._col_x_for_break_drag(c)
                    if xb is not None:
                        painter.setPen(QPen(QColor("#0F5499"), 2.2, Qt.PenStyle.SolidLine))
                        painter.drawLine(QPointF(xb, y_start), QPointF(xb, y_end))

            if draw_badge:
                if self._drag_mode == "drag_row_break" and self._drag_break_new_idx >= 1:
                    yb = self._row_y_for_break_drag(self._drag_break_new_idx)
                    if yb is not None:
                        painter.setPen(QPen(QColor("#4338CA"), 2.2, Qt.PenStyle.DashLine))
                        painter.drawLine(QPointF(x_start, yb), QPointF(x_end, yb))
                elif self._drag_mode == "drag_col_break" and self._drag_break_new_idx >= 1:
                    xb = self._col_x_for_break_drag(self._drag_break_new_idx)
                    if xb is not None:
                        painter.setPen(QPen(QColor("#4338CA"), 2.2, Qt.PenStyle.DashLine))
                        painter.drawLine(QPointF(xb, y_start), QPointF(xb, y_end))
        elif self._view_mode == "page_layout":
            if draw_underlay:
                # Page boundary chrome and margin gutter separators for Page Layout mode
                all_r_breaks = set(int(v) for v in pagination.get("manual_row_breaks", [])) | set(
                    int(v) for v in pagination.get("auto_row_breaks", [])
                )
                all_c_breaks = set(int(v) for v in pagination.get("manual_col_breaks", [])) | set(
                    int(v) for v in pagination.get("auto_col_breaks", [])
                )
                for r in all_r_breaks:
                    yb = self._row_y_for_break_drag(r)
                    if yb is not None:
                        painter.fillRect(QRectF(x_start, yb - 3.0, x_end - x_start, 6.0), QColor("#D1D5DB"))
                        painter.setPen(QPen(QColor("#6B7280"), 1.0))
                        painter.drawLine(QPointF(x_start, yb - 3.0), QPointF(x_end, yb - 3.0))
                        painter.drawLine(QPointF(x_start, yb + 3.0), QPointF(x_end, yb + 3.0))
                for c in all_c_breaks:
                    xb = self._col_x_for_break_drag(c)
                    if xb is not None:
                        painter.fillRect(QRectF(xb - 3.0, y_start, 6.0, y_end - y_start), QColor("#D1D5DB"))
                        painter.setPen(QPen(QColor("#6B7280"), 1.0))
                        painter.drawLine(QPointF(xb - 3.0, y_start), QPointF(xb - 3.0, y_end))
                        painter.drawLine(QPointF(xb + 3.0, y_start), QPointF(xb + 3.0, y_end))

            if draw_badge:
                ps = self._bridge.get_page_setup()
                badge = f"Page Layout ({ps.get('paper_size', 'letter').upper()}, {ps.get('orientation', 'portrait')})"
                badge_font = QFont(UI_FONT_FAMILY, max(7, round(8.5 * self._zoom)))
                painter.setFont(badge_font)
                fm_badge = QFontMetricsF(badge_font, painter.device())
                badge_w = min(max(130.0, fm_badge.horizontalAdvance(badge) + 16.0), max(60.0, x_end - x_start - 12.0))
                badge_h = max(17.0, fm_badge.height() + 4.0)
                bx = max(x_start + 4.0, x_end - badge_w - 6.0)
                by = y_start + 3.0
                painter.fillRect(QRectF(bx, by, badge_w, badge_h), QColor(243, 244, 246, 220))
                painter.setPen(QPen(QColor("#CBD5E1"), 1.0))
                painter.drawRect(QRectF(bx, by, badge_w, badge_h))
                painter.setPen(QColor("#334155"))
                painter.drawText(QRectF(bx + 6.0, by, badge_w - 12.0, badge_h), int(Qt.AlignmentFlag.AlignCenter), badge)

            if draw_underlay or draw_badge:
                # Interactive Left/Center/Right Header & Footer strips and margin handles
                for band, sec, zrect in self.page_layout_hf_rects():
                    if draw_underlay:
                        painter.fillRect(zrect, QColor(248, 250, 252, 225))
                        painter.setPen(QPen(QColor("#CBD5E1"), 1.0, Qt.PenStyle.DashLine))
                        painter.drawRect(zrect)
                    if draw_badge:
                        ps = self._bridge.get_page_setup()
                        hf = ps.get("header_footer", {})
                        raw_str = str(hf.get("odd_header" if band == "header" else "odd_footer", ""))
                        l_t, c_t, r_t = self._parse_hf_triple(raw_str)
                        zone_txt = {"left": l_t, "center": c_t, "right": r_t}[sec]
                        painter.setFont(QFont(UI_FONT_FAMILY, max(7, round(8.5 * self._zoom))))
                        if zone_txt:
                            painter.setPen(QColor("#0F172A"))
                            al = {
                                "left": Qt.AlignmentFlag.AlignLeft,
                                "center": Qt.AlignmentFlag.AlignHCenter,
                                "right": Qt.AlignmentFlag.AlignRight,
                            }[sec]
                            painter.drawText(
                                zrect.adjusted(4.0, 1.0, -4.0, -1.0),
                                int(al | Qt.AlignmentFlag.AlignVCenter),
                                zone_txt,
                            )
                        else:
                            painter.setPen(QColor("#94A3B8"))
                            lbl = f"Add {band}" if sec == "center" else ""
                            if lbl:
                                painter.drawText(zrect, int(Qt.AlignmentFlag.AlignCenter), lbl)

                for side, _inch, _px, p1, p2 in self.page_layout_margin_guides():
                    active_drag = (
                        self._drag_mode == "pl_margin"
                        and self._page_layout_margin_drag is not None
                        and self._page_layout_margin_drag[0] == side
                    )
                    col = QColor("#4338CA" if active_drag else "#0F5499")
                    painter.setPen(QPen(col, 1.6 if active_drag else 1.0, Qt.PenStyle.DashLine))
                    painter.drawLine(p1, p2)
                    mid = QPointF((p1.x() + p2.x()) * 0.5, (p1.y() + p2.y()) * 0.5)
                    painter.setBrush(col)
                    painter.setPen(Qt.PenStyle.NoPen)
                    painter.drawRect(QRectF(mid.x() - 3.0, mid.y() - 3.0, 6.0, 6.0))

        painter.restore()

    @staticmethod
    def _parse_hf_triple(raw: str) -> tuple[str, str, str]:
        l_buf: list[str] = []
        c_buf: list[str] = []
        r_buf: list[str] = []
        cur = c_buf
        i = 0
        s = raw or ""
        while i < len(s):
            if s[i] == "&" and i + 1 < len(s):
                nxt = s[i + 1].upper()
                if nxt == "L":
                    cur = l_buf
                    i += 2
                    continue
                if nxt == "C":
                    cur = c_buf
                    i += 2
                    continue
                if nxt == "R":
                    cur = r_buf
                    i += 2
                    continue
            cur.append(s[i])
            i += 1
        return "".join(l_buf), "".join(c_buf), "".join(r_buf)

    @staticmethod
    def _compose_hf_triple(left: str, center: str, right: str) -> str:
        parts = []
        if left:
            parts.append(f"&L{left}")
        if center:
            parts.append(f"&C{center}")
        if right:
            parts.append(f"&R{right}")
        return "".join(parts)

    def page_layout_hf_rects(self) -> list[tuple[str, str, QRectF]]:
        if self._view_mode != "page_layout":
            return []
        vp = self._viewport_rect()
        rh_w = self._row_header_width()
        ch_h = self._col_header_height()
        grid_left, grid_right, _ = self._grid_bounds(vp, rh_w, ch_h)
        w = max(90.0, min(680.0, grid_right - grid_left - 24.0))
        x0 = grid_left + 12.0
        zw = w / 3.0
        zh = max(18.0, 22.0 * self._zoom)
        top_y = float(ch_h) + 4.0
        bot_y = max(top_y + zh + 40.0, float(vp.height()) - zh - 8.0)
        zones: list[tuple[str, str, QRectF]] = []
        for idx, sec in enumerate(("left", "center", "right")):
            zones.append(("header", sec, QRectF(x0 + idx * zw, top_y, zw, zh)))
            zones.append(("footer", sec, QRectF(x0 + idx * zw, bot_y, zw, zh)))
        return zones

    def page_layout_margin_guides(self) -> list[tuple[str, float, float, QPointF, QPointF]]:
        if self._view_mode != "page_layout":
            return []
        vp = self._viewport_rect()
        rh_w = self._row_header_width()
        ch_h = self._col_header_height()
        grid_left, grid_right, _ = self._grid_bounds(vp, rh_w, ch_h)
        margins = self._bridge.get_page_setup().get("margins", {})
        dpi = 96.0 * self._zoom

        def val(side: str, default_in: float) -> float:
            if (
                self._drag_mode == "pl_margin"
                and self._page_layout_margin_drag is not None
                and self._page_layout_margin_drag[0] == side
            ):
                return self._page_layout_margin_drag[1]
            return float(margins.get(side, default_in))

        ml = val("left", 0.7)
        mr = val("right", 0.7)
        mt = val("top", 0.75)
        mb = val("bottom", 0.75)
        page_w = min(8.5 * dpi, max(120.0, grid_right - grid_left))
        lx = min(grid_right - 12.0, grid_left + max(6.0, ml * dpi))
        rx = max(lx + 12.0, min(grid_right - 6.0, grid_left + page_w - mr * dpi))
        ty = min(vp.height() - 12.0, float(ch_h) + max(6.0, mt * dpi))
        by = max(ty + 12.0, float(vp.height()) - max(6.0, mb * dpi))
        return [
            ("left", ml, lx, QPointF(lx, float(ch_h)), QPointF(lx, float(vp.height()))),
            ("right", mr, rx, QPointF(rx, float(ch_h)), QPointF(rx, float(vp.height()))),
            ("top", mt, ty, QPointF(grid_left, ty), QPointF(grid_right, ty)),
            ("bottom", mb, by, QPointF(grid_left, by), QPointF(grid_right, by)),
        ]

    def edit_page_layout_zone(self, band: str, section: str) -> QLineEdit:
        """Open inline header/footer zone editor in Page Layout View."""
        self.commit_page_layout_zone(cancel=True)
        rects = self.page_layout_hf_rects()
        zrect = next(
            (r for b, s, r in rects if b == band and s == section),
            QRectF(80.0, 40.0, 160.0, 22.0),
        )
        ps = self._bridge.get_page_setup()
        hf = ps.get("header_footer", {})
        raw = str(hf.get("odd_header" if band == "header" else "odd_footer", ""))
        l_t, c_t, r_t = self._parse_hf_triple(raw)
        initial = {"left": l_t, "center": c_t, "right": r_t}[section]

        class _PageLayoutZoneEdit(QLineEdit):
            def __init__(self_ed, text_val: str, parent_w: GridCanvas) -> None:
                super().__init__(text_val, parent_w)
                self_ed._owner_canvas = parent_w

            def keyPressEvent(self_ed, event: QKeyEvent) -> None:
                if event.key() == Qt.Key.Key_Escape:
                    self_ed._owner_canvas.commit_page_layout_zone(cancel=True)
                    event.accept()
                    return
                super().keyPressEvent(event)

        ed = _PageLayoutZoneEdit(initial, self)
        ed.setGeometry(zrect.toRect())
        ed.setStyleSheet("background:#FFFFFF;color:#111827;border:1.5px solid #0F5499;padding:1px 4px;")
        ed.returnPressed.connect(self.commit_page_layout_zone)
        ed.editingFinished.connect(self.commit_page_layout_zone)
        self._pl_hf_editor = ed
        self._pl_hf_edit_target = (band, section)
        ed.show()
        ed.setFocus(Qt.FocusReason.OtherFocusReason)
        ed.selectAll()
        return ed

    def commit_page_layout_zone(self, text: str | None = None, *, cancel: bool = False) -> None:
        ed = self._pl_hf_editor
        target = self._pl_hf_edit_target
        if ed is None or target is None:
            return
        val = str(text if text is not None else ed.text())
        self._pl_hf_editor = None
        self._pl_hf_edit_target = None
        ed.hide()
        ed.deleteLater()
        if cancel:
            self.update()
            return
        band, section = target
        key = "odd_header" if band == "header" else "odd_footer"
        ps = self._bridge.get_page_setup()
        hf = ps.get("header_footer", {})
        l_t, c_t, r_t = self._parse_hf_triple(str(hf.get(key, "")))
        if section == "left":
            l_t = val
        elif section == "center":
            c_t = val
        else:
            r_t = val
        composed = self._compose_hf_triple(l_t, c_t, r_t)
        self._run_bridge_edit(
            lambda: self._bridge.set_page_setup({"header_footer": {key: composed}})
        )
        self.setFocus(Qt.FocusReason.OtherFocusReason)
        self.update()

    def set_show_formulas(self, visible: bool) -> None:
        self._bridge.set_show_formulas(visible)

    def auditing_arrow_count(self) -> int:
        return len(self._bridge.precedent_arrows()) + len(self._bridge.dependent_arrows())

    def set_active_formula_text(self, text: str | None) -> None:
        """Update formula text used to highlight active-sheet referenced ranges cleanly."""
        nxt = text if (text is not None and text.startswith("=")) else None
        if nxt != self._active_formula_text:
            self._active_formula_text = nxt
            self.update()

    def active_formula_highlights(self) -> list[tuple[tuple[int, int, int, int], int]]:
        txt = self.editor.text() if self._editing_active else self._active_formula_text
        if not txt or not txt.startswith("="):
            return []
        if self._bridge.get_r1c1_mode():
            anchor = (
                self._edit_cell
                if self._editing_active and self._edit_cell is not None
                else self._bridge.active_cell()
            )
            txt = r1c1_formula_to_a1_py(txt, int(anchor[0]), int(anchor[1]))
        return extract_formula_references(txt, self._bridge.active_sheet())

    def _on_editor_text_edited(self, text: str) -> None:
        self.editor_text_changed.emit(text)
        if self._editing_active:
            self.update()

    def _on_audit_arrows_changed(self) -> None:
        self._rendered_audit_arrows.clear()
        self.update()

    def _paste_name_items(self) -> list[tuple[str, str]]:
        return collect_paste_name_items(self._bridge)

    def _ignored_errors_for_sheet(self, sheet: str | None = None) -> set[tuple[int, int]]:
        key = (sheet if sheet is not None else self._bridge.active_sheet()).casefold()
        return self._ignored_error_cells.setdefault(key, set())

    def ignore_cell_error(self, row: int, col: int) -> None:
        """Suppress green error triangle and smart-tag badge for ``(row, col)`` until edited."""
        anchor, _ = self._resolve_merge_span(row, col)
        self._ignored_errors_for_sheet().add(anchor)
        self.update()

    def is_cell_error_flagged(self, row: int, col: int) -> bool:
        anchor, _ = self._resolve_merge_span(row, col)
        if self._bridge.show_formulas:
            return False
        if anchor in self._ignored_errors_for_sheet():
            return False
        if self._bridge.get_cell_formula(*anchor) is None:
            return False
        styled = self._bridge.iter_styled_cells(anchor[0], anchor[1], anchor[0], anchor[1])
        if not styled:
            return False
        _r, _c, disp, _num, _sid, _rgb, vkind = styled[0]
        return vkind == "error" and str(disp).startswith("#")

    def error_badge_rect(self) -> QRectF | None:
        if self._editing_active:
            return None
        ar, ac = self.active_cell()
        anchor, _ = self._resolve_merge_span(ar, ac)
        if not self.is_cell_error_flagged(*anchor):
            return None
        rect = self._merged_or_cell_rect(*anchor)
        if rect is None:
            return None
        sz = 16.0
        rh_w = float(self._row_header_width())
        vp_w = float(self._viewport_rect().width())
        bx = float(rect.left()) - sz - 2.0
        if bx < rh_w:
            bx = float(rect.right()) + 2.0
        if bx + sz > vp_w:
            bx = max(rh_w, vp_w - sz - 2.0)
        return QRectF(bx, float(rect.top()), sz, sz)

    def _paint_error_badge(self, painter: QPainter, badge_rect: QRectF) -> None:
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setBrush(QColor("#FFF4CE"))
        painter.setPen(QPen(QColor("#B45309"), 1.1))
        painter.drawRoundedRect(badge_rect, 2.5, 2.5)
        painter.setPen(QPen(QColor("#B45309"), 1.6, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
        cx = badge_rect.center().x()
        painter.drawLine(QPointF(cx, badge_rect.top() + 3.5), QPointF(cx, badge_rect.bottom() - 6.0))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor("#B45309"))
        painter.drawEllipse(QPointF(cx, badge_rect.bottom() - 3.5), 1.1, 1.1)
        painter.restore()

    def open_error_action_menu(self, global_pos: QPoint | None = None) -> QMenu | None:
        ar, ac = self.active_cell()
        anchor, _ = self._resolve_merge_span(ar, ac)
        if not self.is_cell_error_flagged(*anchor):
            return None
        disp = self._bridge.get_cell_display(*anchor).upper()
        title_map = {
            "#DIV/0!": "Divide by Zero Error",
            "#VALUE!": "Error in Value",
            "#REF!": "Invalid Cell Reference Error",
            "#NAME?": "Invalid Name Error",
            "#N/A": "Value Not Available Error",
            "#NUM!": "Number Error",
            "#SPILL!": "Spill Range Obstructed",
            "#CALC!": "Calculation Error",
            "#NULL!": "Null Intersection Error",
        }
        old = self._error_action_menu
        self._error_action_menu = None
        close_popup_menu(old)
        menu = QMenu(self)
        menu.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        hdr = menu.addAction(title_map.get(disp, f"Formula Error ({disp})"))
        hdr.setEnabled(False)
        menu.addSeparator()
        tr_act = menu.addAction("Trace Error")
        tr_act.triggered.connect(lambda _c=False, cr=anchor[0], cc=anchor[1]: (self._bridge.add_trace_precedents(cr, cc), self.update()))
        ign_act = menu.addAction("Ignore Error")
        ign_act.triggered.connect(lambda _c=False, cr=anchor[0], cc=anchor[1]: self.ignore_cell_error(cr, cc))
        ed_act = menu.addAction("Edit in Formula Bar")
        ed_act.triggered.connect(lambda _c=False: self.formula_bar_focus_requested.emit())
        menu.destroyed.connect(
            lambda _obj=None, m=menu: (
                setattr(self, "_error_action_menu", None)
                if self._error_action_menu is m
                else None
            )
        )
        self._error_action_menu = menu
        if global_pos is None:
            brect = self.error_badge_rect()
            global_pos = self.mapToGlobal(brect.bottomLeft().toPoint()) if brect is not None else self.mapToGlobal(QPoint(40, 40))
        menu.popup(global_pos)
        return menu

    def _jump_to_audit_targets(
        self, targets: list[tuple[str, int, int, int, int, bool]]
    ) -> bool:
        if not targets:
            self.status_notice.emit("No cells were found.")
            return False
        active_sheet = self._bridge.active_sheet()
        local_spans: list[tuple[int, int, int, int]] = []
        ext_target: tuple[str, int, int, int, int] | None = None
        for ts, r0, c0, r1, c1, _err in targets:
            if ts.casefold() == active_sheet.casefold():
                sp = self._expand_range_for_merges(r0, c0, r1, c1)
                if sp not in local_spans:
                    local_spans.append(sp)
            elif ext_target is None:
                ext_target = (ts, r0, c0, r1, c1)

        if local_spans:
            if not all(self._bridge._is_range_selectable(*sp) for sp in local_spans):
                self.status_notice.emit("Selection is restricted on protected sheet.")
                return False
            first = local_spans[0]
            self._anchor = (first[0], first[1])
            self._lead = (first[2], first[3])
            self._bridge.set_selection(self._anchor, local_spans)
            self.ensure_visible(*self._anchor)
            self.update()
            return True

        if ext_target is not None:
            ts, r0, c0, r1, c1 = ext_target
            if self._bridge.get_sheet_visibility(ts) != "visible":
                self.status_notice.emit(f"Target sheet '{ts}' is hidden.")
                return False
            r0, c0, r1, c1 = self._expand_range_for_merges(r0, c0, r1, c1, sheet=ts)
            if not self._bridge._is_range_selectable(r0, c0, r1, c1, sheet=ts):
                self.status_notice.emit("Selection is restricted on protected sheet.")
                return False
            self._bridge.set_active_sheet(ts)
            self._anchor = (r0, c0)
            self._lead = (r1, c1)
            self._bridge.set_selection((r0, c0), [(r0, c0, r1, c1)])
            self.ensure_visible(r0, c0)
            self.update()
            return True
        self.status_notice.emit("No cells were found.")
        return False

    def select_direct_precedents(self) -> bool:
        """Select direct precedent cells/ranges of active cell (`Ctrl+[`)."""
        ar, ac = self.active_cell()
        try:
            targets = self._bridge.trace_precedents(ar, ac)
        except ValueError as exc:
            self.status_notice.emit(str(exc))
            return False
        return self._jump_to_audit_targets(targets)

    def select_direct_dependents(self) -> bool:
        """Select direct dependent cells/ranges of active cell (`Ctrl+]`)."""
        ar, ac = self.active_cell()
        try:
            targets = self._bridge.trace_dependents(ar, ac)
        except ValueError as exc:
            self.status_notice.emit(str(exc))
            return False
        return self._jump_to_audit_targets(targets)

    def _on_show_formulas_changed(self, _enabled: bool) -> None:
        self.update()

    def _on_options_changed(self) -> None:
        self.editor.set_r1c1_mode(self._bridge.get_r1c1_mode())
        self.update()

    def clear_selection(self, mode: str = "contents") -> None:
        """Clear contents, formats, comments, hyperlinks, or all inside the current selection."""
        norm = mode.strip().lower()
        if norm == "contents":
            self._clear_selection_cells()
            return
        ranges = list(self._bridge.selection_ranges())
        for r0, c0, r1, c1 in ranges:
            if not self._check_range_editable(r0, c0, r1, c1):
                return
        try:
            self._bridge.clear_ranges(norm, ranges)
        except ValueError as exc:
            self.status_notice.emit(str(exc))
        self.update()

    def top_row(self) -> int:
        return self._top_row

    def left_col(self) -> int:
        return self._left_col

    # ---- Format Painter ----

    def format_painter_mode(self) -> str:
        return self._painter_mode

    def activate_format_painter(self, *, locked: bool = False) -> None:
        """Capture formatting from the current selection for Format Painter."""
        r0, c0, r1, c1 = self.selection_range()
        rows = r1 - r0 + 1
        cols = c1 - c0 + 1
        if rows * cols > 256:
            ar, ac = self.active_cell()
            r0 = r1 = ar
            c0 = c1 = ac
        matrix: list[list[dict[str, Any]]] = []
        for r in range(r0, r1 + 1):
            row_list: list[dict[str, Any]] = []
            for c in range(c0, c1 + 1):
                st = self._bridge.get_cell_style(r, c)
                row_list.append(
                    {
                        "font": st["font"],
                        "fill": st["fill"],
                        "borders": st["borders"],
                        "alignment": st["alignment"],
                        "num_format": st["num_format"],
                    }
                )
            matrix.append(row_list)
        self._painter_styles = matrix
        self._painter_src_range = (r0, c0, r1, c1)
        self._painter_mode = "locked" if locked else "single"
        self.format_painter_changed.emit(self._painter_mode)
        self.update()

    def cancel_format_painter(self) -> None:
        if self._painter_mode == "off":
            return
        self._painter_mode = "off"
        self._painter_styles = None
        self._painter_src_range = None
        self.format_painter_changed.emit("off")
        self.setCursor(Qt.CursorShape.ArrowCursor)
        self.update()

    def _is_single_painter_style(self) -> bool:
        return (
            self._painter_mode != "off"
            and self._painter_styles is not None
            and len(self._painter_styles) == 1
            and len(self._painter_styles[0]) == 1
        )

    def _apply_format_painter_to(self, tr0: int, tc0: int, tr1: int, tc1: int) -> None:
        if not self._painter_styles:
            return
        src_h = len(self._painter_styles)
        src_w = len(self._painter_styles[0])
        if src_h == 1 and src_w == 1:
            with self._bridge.undo_group("Format Painter"):
                self._bridge.apply_style_range(
                    tr0, tc0, tr1, tc1, self._painter_styles[0][0]
                )
        else:
            if tr0 == tr1 and tc0 == tc1:
                tr1 = min(MAX_ROWS - 1, tr0 + src_h - 1)
                tc1 = min(MAX_COLS - 1, tc0 + src_w - 1)
            with self._bridge.undo_group("Format Painter"):
                for dr in range(tr1 - tr0 + 1):
                    for dc in range(tc1 - tc0 + 1):
                        st = self._painter_styles[dr % src_h][dc % src_w]
                        self._bridge.apply_style_range(
                            tr0 + dr, tc0 + dc, tr0 + dr, tc0 + dc, st
                        )
        if self._painter_mode == "single":
            self.cancel_format_painter()
        else:
            self.update()

    # ---- AutoFit ----

    def autofit_col(self, col: int) -> float:
        """AutoFit column ``col`` width to fit its styled contents."""
        c = _clamp(int(col), 0, MAX_COLS - 1)
        bounds = self._bridge.used_range()
        if bounds is None:
            self._bridge.set_col_width(c, DEFAULT_COL_WIDTH)
            return DEFAULT_COL_WIDTH
        (ur0, _), (ur1, _) = bounds
        merges = self._bridge.merged_ranges()
        button_rows = self._pivot_button_room().get(c, [])
        max_w = 0.0
        for r, _c, display, _num, sid, _color, _kind in self._bridge.iter_shown_cells(ur0, c, ur1, c):
            if not display:
                continue
            in_wide_merge = any(
                mr0 <= r <= mr1 and mc0 <= c <= mc1 and mc1 > mc0
                for mr0, mc0, mr1, mc1 in merges
            )
            if in_wide_merge:
                continue
            style = self._get_style(sid)
            font = self._qfont_for_style(style, zoom=1.0)
            fm = QFontMetricsF(font)
            indent_px = int(style["alignment"].get("indent", 0)) * 8.0
            rot = int(style["alignment"].get("text_rotation", 0))
            if abs(rot) == 90 or rot == 255:
                w = fm.height() + 10.0
            else:
                lines = display.splitlines() or [display]
                w = max(fm.horizontalAdvance(line) for line in lines) + indent_px + 12.0
            if any(a <= r <= b for a, b in button_rows):
                w += 13.0
            if w > max_w:
                max_w = w
        target = DEFAULT_COL_WIDTH if max_w <= 0.0 else max(MIN_COL_WIDTH, min(600.0, math.ceil(max_w)))
        self._bridge.set_col_width(c, target)
        return target

    def autofit_row(self, row: int) -> float:
        """AutoFit row ``row`` height to fit its styled contents."""
        r = _clamp(int(row), 0, MAX_ROWS - 1)
        bounds = self._bridge.used_range()
        if bounds is None:
            self._bridge.set_row_height(r, DEFAULT_ROW_HEIGHT)
            return DEFAULT_ROW_HEIGHT
        (_, uc0), (_, uc1) = bounds
        max_h = 0.0
        for _r, c, display, _num, sid, _color, _kind in self._bridge.iter_shown_cells(r, uc0, r, uc1):
            style = self._get_style(sid)
            font = self._qfont_for_style(style, zoom=1.0)
            fm = QFontMetricsF(font)
            if display and style["alignment"].get("wrap_text", False):
                col_w = max(8.0, self._bridge.get_col_width(c) - 8.0)
                br = fm.boundingRect(
                    QRectF(0.0, 0.0, col_w, 10000.0),
                    Qt.TextFlag.TextWordWrap | Qt.TextFlag.TextWrapAnywhere,
                    with_line_breaks(display),
                )
                h = br.height() + 6.0
            elif display and "\n" in display:
                h = fm.lineSpacing() * max(1, len(display.splitlines())) + 6.0
            else:
                h = fm.height() + 6.0
            if h > max_h:
                max_h = h
        target = DEFAULT_ROW_HEIGHT if max_h <= 0.0 else max(DEFAULT_ROW_HEIGHT, min(409.0, math.ceil(max_h)))
        self._bridge.set_row_height(r, target)
        return target

    def autofit_selected_cols(self) -> None:
        seen: set[int] = set()
        for _r0, c0, _r1, c1 in self._bridge.selection_ranges():
            if c1 - c0 >= 512:
                seen.add(self.active_cell()[1])
            else:
                seen.update(range(c0, c1 + 1))
        if len(seen) <= 1:
            for col in sorted(seen):
                self.autofit_col(col)
        else:
            with self._bridge.undo_group("AutoFit Columns"):
                for col in sorted(seen):
                    self.autofit_col(col)

    def autofit_selected_rows(self) -> None:
        seen: set[int] = set()
        for r0, _c0, r1, _c1 in self._bridge.selection_ranges():
            if r1 - r0 >= 512:
                seen.add(self.active_cell()[0])
            else:
                seen.update(range(r0, r1 + 1))
        if len(seen) <= 1:
            for row in sorted(seen):
                self.autofit_row(row)
        else:
            with self._bridge.undo_group("AutoFit Rows"):
                for row in sorted(seen):
                    self.autofit_row(row)

    # ---- Freeze Panes & Scrolling ----

    def _freeze_panes(self) -> tuple[int, int]:
        fr, fc = self._bridge.get_freeze_panes()
        return _clamp(fr, 0, MAX_ROWS - 1), _clamp(fc, 0, MAX_COLS - 1)

    def _effective_panes(self) -> tuple[int, int, bool]:
        """Return ``(rows, cols, is_split)`` where ``is_split=True`` indicates interactive split panes."""
        fr, fc = self._freeze_panes()
        if fr > 0 or fc > 0:
            return fr, fc, False
        sr, sc = (
            self._split_drag_preview
            if self._split_drag_preview is not None
            else self._bridge.get_split_panes()
        )
        sr_c = _clamp(sr, 0, MAX_ROWS - 1)
        sc_c = _clamp(sc, 0, MAX_COLS - 1)
        return sr_c, sc_c, (sr_c > 0 or sc_c > 0)

    def _grid_bounds(self, vp: QRect, rh_w: int, ch_h: int) -> tuple[float, float, float]:
        """Return ``(grid_left, grid_right, row_header_x)`` accounting for ``DisplayRightToLeft``."""
        del ch_h
        if self._right_to_left:
            grid_right = max(1.0, float(vp.width() - rh_w))
            return 0.0, grid_right, grid_right
        return float(rh_w), float(vp.width()), 0.0

    def _sync_freeze_scroll_bounds(self) -> None:
        fr, fc = self._freeze_panes()
        sr, sc = self._bridge.get_split_panes()
        if fr > 0 or fc > 0:
            min_r, min_c = fr, fc
            cur_v = _clamp(self._top_row, min_r, MAX_ROWS - 1)
            cur_h = _clamp(self._left_col, min_c, MAX_COLS - 1)
            self._top_row, self._left_col = cur_v, cur_h
        elif sr > 0 or sc > 0:
            min_r, min_c = 0, 0
            cur_v = (
                self._split_top_row
                if (sr > 0 and self._active_pane in ("topLeft", "topRight"))
                else self._top_row
            )
            cur_h = (
                self._split_left_col
                if (sc > 0 and self._active_pane in ("topLeft", "bottomLeft"))
                else self._left_col
            )
        else:
            min_r, min_c = 0, 0
            cur_v, cur_h = self._top_row, self._left_col
        with QSignalBlocker(self.v_scroll):
            self.v_scroll.setMinimum(min_r)
            self.v_scroll.setValue(_clamp(cur_v, min_r, MAX_ROWS - 1))
        with QSignalBlocker(self.h_scroll):
            self.h_scroll.setMinimum(min_c)
            self.h_scroll.setInvertedAppearance(self._right_to_left)
            self.h_scroll.setInvertedControls(self._right_to_left)
            self.h_scroll.setValue(_clamp(cur_h, min_c, MAX_COLS - 1))

    def scroll_to(self, row: int, col: int) -> None:
        fr, fc = self._freeze_panes()
        sr, sc = self._bridge.get_split_panes()
        new_top = _clamp(int(row), fr, MAX_ROWS - 1)
        new_left = _clamp(int(col), fc, MAX_COLS - 1)
        if not (fr > 0 or fc > 0) and (sr > 0 or sc > 0):
            top_changed = False
            left_changed = False
            if sr > 0 and self._active_pane in ("topLeft", "topRight"):
                top_changed = new_top != self._split_top_row
                self._split_top_row = new_top
            else:
                top_changed = new_top != self._top_row
                self._top_row = new_top
            if sc > 0 and self._active_pane in ("topLeft", "bottomLeft"):
                left_changed = new_left != self._split_left_col
                self._split_left_col = new_left
            else:
                left_changed = new_left != self._left_col
                self._left_col = new_left
            if not top_changed and not left_changed:
                return
            self._sync_freeze_scroll_bounds()
        else:
            if new_top == self._top_row and new_left == self._left_col:
                return
            self._top_row = new_top
            self._left_col = new_left
            with QSignalBlocker(self.v_scroll):
                self.v_scroll.setValue(self._top_row)
            with QSignalBlocker(self.h_scroll):
                self.h_scroll.setValue(self._left_col)
        if self._editing_active:
            self._position_editor()
        self.update()

    def ensure_visible(self, row: int, col: int) -> None:
        r = _clamp(int(row), 0, MAX_ROWS - 1)
        c = _clamp(int(col), 0, MAX_COLS - 1)
        fr, fc = self._freeze_panes()
        sr, sc = self._bridge.get_split_panes()
        vp = self._viewport_rect()
        frozen_rows, scroll_rows, frozen_cols, scroll_cols, rh_w, ch_h, frozen_h, frozen_w, _vp = (
            self._pane_geometry()
        )
        grid_left, grid_right, _rh_x = self._grid_bounds(vp, rh_w, ch_h)
        is_split = not (fr or fc) and (sr > 0 or sc > 0)
        if is_split:
            pane = self._active_pane
            top_p = sr > 0 and pane in ("topLeft", "topRight")
            left_p = sc > 0 and pane in ("topLeft", "bottomLeft")
            row_list = frozen_rows if top_p else scroll_rows
            col_list = frozen_cols if left_p else scroll_cols
            min_r, min_c = 0, 0
            cur_top = self._split_top_row if top_p else self._top_row
            cur_left = self._split_left_col if left_p else self._left_col
            row_bot = (float(ch_h) + frozen_h) if top_p else float(vp.height())
            avail_h = frozen_h if top_p else max(0.0, vp.height() - (ch_h + frozen_h + (4.0 if sr > 0 else 0.0)))
            if self._right_to_left:
                col_min_x = (grid_right - frozen_w) if left_p else grid_left
                col_max_x = grid_right if left_p else max(grid_left, grid_right - frozen_w - (4.0 if sc > 0 else 0.0))
            else:
                col_min_x = grid_left if left_p else (grid_left + frozen_w + (4.0 if sc > 0 else 0.0))
                col_max_x = (grid_left + frozen_w) if left_p else grid_right
            avail_w = max(0.0, col_max_x - col_min_x)
        else:
            row_list, col_list = scroll_rows, scroll_cols
            min_r, min_c = fr, fc
            cur_top, cur_left = max(fr, self._top_row), max(fc, self._left_col)
            row_bot = float(vp.height())
            avail_h = vp.height() - (ch_h + frozen_h)
            col_min_x = grid_left if self._right_to_left else (grid_left + frozen_w)
            col_max_x = (grid_right - frozen_w) if self._right_to_left else grid_right
            avail_w = max(0.0, col_max_x - col_min_x)

        new_top = cur_top
        if r >= min_r:
            if avail_h <= 0:
                new_top = r
            elif r < new_top:
                new_top = r
            else:
                full_rows = [vr for vr, ry, rh in row_list if ry + rh <= row_bot]
                last_full = full_rows[-1] if full_rows else new_top
                if r > last_full:
                    acc = 0.0
                    cand = r
                    while cand > min_r:
                        if not self._bridge.is_row_hidden(cand):
                            h = self._row_height_px(cand)
                            if acc + h > avail_h and cand < r:
                                cand += 1
                                break
                            acc += h
                            if acc >= avail_h:
                                break
                        cand -= 1
                    new_top = _clamp(cand, min_r, r)

        new_left = cur_left
        if c >= min_c:
            if avail_w <= 0:
                new_left = c
            elif c < new_left:
                new_left = c
            else:
                full_cols = [
                    vc
                    for vc, cx, cw in col_list
                    if (cx >= col_min_x if self._right_to_left else cx + cw <= col_max_x)
                ]
                last_full = full_cols[-1] if full_cols else new_left
                if c > last_full:
                    acc = 0.0
                    cand = c
                    while cand > min_c:
                        if not self._bridge.is_col_hidden(cand):
                            w = self._col_width_px(cand)
                            if acc + w > avail_w and cand < c:
                                cand += 1
                                break
                            acc += w
                            if acc >= avail_w:
                                break
                        cand -= 1
                    new_left = _clamp(cand, min_c, c)

        if is_split:
            self.set_pane_scroll(self._active_pane, new_top, new_left)
        else:
            self.scroll_to(new_top, new_left)

    def _resolve_merge_span(self, row: int, col: int) -> tuple[tuple[int, int], tuple[int, int, int, int]]:
        m = self._bridge.merge_containing(row, col)
        if m is not None:
            return (m[0], m[1]), m
        return (row, col), (row, col, row, col)

    def _expand_range_for_merges(
        self, r0: int, c0: int, r1: int, c1: int, *, sheet: str | None = None
    ) -> tuple[int, int, int, int]:
        merges = self._bridge.merged_ranges(sheet=sheet)
        if not merges:
            return r0, c0, r1, c1
        changed = True
        while changed:
            changed = False
            for mr0, mc0, mr1, mc1 in merges:
                if r0 <= mr1 and r1 >= mr0 and c0 <= mc1 and c1 >= mc0:
                    nr0, nc0 = min(r0, mr0), min(c0, mc0)
                    nr1, nc1 = max(r1, mr1), max(c1, mc1)
                    if (nr0, nc0, nr1, nc1) != (r0, c0, r1, c1):
                        r0, c0, r1, c1 = nr0, nc0, nr1, nc1
                        changed = True
        return r0, c0, r1, c1

    def jump_to_a1(self, a1: str) -> tuple[int, int]:
        target_sheet, (r0, c0), ranges = self._bridge.resolve_reference_targets(a1)
        if self._editing_active:
            self.commit_edit(self.editor.text())
        if target_sheet.lower() != self._bridge.active_sheet().lower():
            self._bridge.set_active_sheet(target_sheet)
        if len(ranges) == 1 and ranges[0][0] == ranges[0][2] and ranges[0][1] == ranges[0][3]:
            anchor, rng = self._resolve_merge_span(r0, c0)
            self._anchor = anchor
            self._lead = (rng[2], rng[3])
            self._bridge.set_selection(anchor, [rng])
            self.ensure_visible(*anchor)
            self.update()
            return anchor
        expanded = [
            self._expand_range_for_merges(rr0, cc0, rr1, cc1)
            for rr0, cc0, rr1, cc1 in ranges
        ]
        anchor, _ = self._resolve_merge_span(expanded[0][0], expanded[0][1])
        self._anchor = anchor
        self._lead = (expanded[-1][2], expanded[-1][3])
        self._bridge.set_selection(anchor, expanded)
        self.ensure_visible(*anchor)
        self.update()
        return anchor

    jump_to_reference = jump_to_a1

    def set_validation_alert_handler(
        self, handler: Callable[[dict[str, Any]], str] | None
    ) -> None:
        """Install custom non-blocking handler returning 'accept' or 'reject' for tests/UI."""
        self._validation_alert_handler = handler

    def last_validation_alert(self) -> dict[str, Any] | None:
        return self._last_validation_alert

    def active_validation_alert_box(self) -> QMessageBox | None:
        return self._active_validation_alert_box

    def active_input_message(self) -> tuple[str, str] | None:
        r, c = self.active_cell()
        rule = self._bridge.get_validation_at(r, c)
        if rule is None or not rule.get("show_input"):
            return None
        title = str(rule.get("input_title", ""))
        msg = str(rule.get("input_message", ""))
        if not title and not msg:
            return None
        return title, msg

    def has_active_dv_dropdown(self) -> bool:
        r, c = self.active_cell()
        rule = self._bridge.get_validation_at(r, c)
        return bool(
            rule is not None
            and rule.get("dv_type") == "list"
            and rule.get("show_dropdown", True)
        )

    def apply_dv_dropdown_choice(self, value: str) -> None:
        """Apply a selected Data Validation dropdown item to the active cell."""
        self.commit_edit(value)

    def _close_dv_popup(self) -> None:
        old = self._dv_dropdown_menu
        self._dv_dropdown_menu = None
        if old is not None:
            try:
                old.close()
                old.deleteLater()
            except RuntimeError:
                pass

    def _open_value_list_popup(
        self,
        r: int,
        c: int,
        items: list[str],
        on_pick: Callable[[str], None],
    ) -> QDialog | None:
        if not items:
            return None
        self._close_dv_popup()
        popup = QDialog(self)
        popup.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        if QApplication.platformName() == "offscreen":
            popup.setWindowFlags(Qt.WindowType.Dialog | Qt.WindowType.FramelessWindowHint)
        else:
            popup.setWindowFlags(Qt.WindowType.Popup | Qt.WindowType.FramelessWindowHint)
        popup.setFont(make_cell_font(1.0))
        popup.setStyleSheet(
            f"QDialog {{ background: {_ui_theme.GRID_BG_COLOR}; border: 1px solid {_ui_theme.HEADER_BORDER_COLOR}; }}"
            f"QListWidget {{ border: none; background: {_ui_theme.GRID_BG_COLOR}; color: {_ui_theme.CELL_TEXT_COLOR}; }}"
            "QListWidget::item { padding: 3px 6px; }"
            f"QListWidget::item:hover, QListWidget::item:selected {{ background: {_ui_theme.EXCEL_GREEN_TINT}; color: {_ui_theme.CELL_TEXT_COLOR}; }}"
        )
        lay = QVBoxLayout(popup)
        lay.setContentsMargins(1, 1, 1, 1)
        lst = QListWidget(popup)
        for text in items:
            lst.addItem(text)
        lay.addWidget(lst)
        rect = self._cell_rect(r, c)
        w = max(110, rect.width() if rect is not None else 110)
        h = min(180, max(28, len(items) * 24 + 6))
        popup.resize(w, h)

        def _pick_item(item) -> None:
            val = item.text()
            popup.close()
            on_pick(val)

        lst.itemClicked.connect(_pick_item)
        lst.itemActivated.connect(_pick_item)
        pos = (
            self.mapToGlobal(QPoint(rect.x(), rect.y() + rect.height()))
            if rect is not None
            else self.mapToGlobal(QPoint(40, 40))
        )
        popup.move(pos)
        popup.destroyed.connect(
            lambda _obj=None, p=popup: (
                setattr(self, "_dv_dropdown_menu", None)
                if self._dv_dropdown_menu is p
                else None
            )
        )
        self._dv_dropdown_menu = popup
        popup.show()
        return popup

    def open_dv_dropdown_popup(self) -> QDialog | None:
        """Open clickable List validation dropdown picker anchored below the active cell."""
        r, c = self.active_cell()
        items = self._bridge.get_validation_dropdown_items(r, c)
        if not items or not self.has_active_dv_dropdown():
            return None
        return self._open_value_list_popup(r, c, items, self.apply_dv_dropdown_choice)

    def _pick_list_items_for(self, r: int, c: int) -> list[str]:
        bounds = self._bridge.used_range()
        if bounds is None:
            return []
        (ur0, _), (ur1, _) = bounds
        q0 = max(ur0, r - 500)
        q1 = min(ur1, r + 500)
        if q0 > q1:
            return []
        entries = self._bridge.iter_non_empty_cells(q0, c, q1, c)
        by_row = {rr: (disp, num) for rr, _cc, disp, num in entries}
        up_rows: list[int] = []
        up = r - 1
        while up >= q0 and up in by_row:
            up_rows.append(up)
            up -= 1
        up_rows.reverse()
        down_rows: list[int] = []
        down = r + 1
        while down <= q1 and down in by_row:
            down_rows.append(down)
            down += 1
        seen: dict[str, str] = {}
        for rr in (*up_rows, *down_rows):
            disp, num = by_row[rr]
            if num is None and disp and not disp.startswith("#"):
                key = disp.casefold()
                seen.setdefault(key, disp)
        return sorted(seen.values(), key=str.casefold)

    def open_pick_from_list_popup(self) -> QDialog | None:
        """Open Excel's 'Pick From Drop-down List' menu of contiguous column text entries."""
        r, c = self.active_cell()
        (r, c), _ = self._resolve_merge_span(r, c)
        if not self._check_cell_editable(r, c):
            return None
        items = self._pick_list_items_for(r, c)
        if not items:
            return None
        return self._open_value_list_popup(r, c, items, self.commit_edit)

    def trigger_cell_dropdown(self) -> Any:
        """Handle Alt+Down: open DV list, AutoFilter popup, or Pick From Drop-down List."""
        ar, ac = self.active_cell()
        if self.has_active_dv_dropdown():
            return self.open_dv_dropdown_popup()
        if (ar, ac) in self._filter_header_cells():
            self.open_auto_filter_popup(ar, ac)
            return self._active_filter_popup
        return self.open_pick_from_list_popup()

    def switch_sheet_by_delta(self, delta: int) -> str | None:
        """Switch active worksheet by ``-1`` (Ctrl+PageUp) or ``+1`` (Ctrl+PageDown)."""
        vis = self._bridge.visible_sheet_names()
        if len(vis) <= 1 or delta == 0:
            return None
        cur = self._bridge.active_sheet().lower()
        idx = next((i for i, s in enumerate(vis) if s.lower() == cur), 0)
        nxt_idx = max(0, min(len(vis) - 1, idx + (1 if delta > 0 else -1)))
        if nxt_idx == idx:
            return None
        target = vis[nxt_idx]
        self._bridge.set_active_sheet(target)
        return target

    def visible_invalid_cells(self) -> list[tuple[int, int]]:
        if not self._bridge.circle_invalid_data:
            return []
        return self._bridge.find_invalid_cells()

    def _validate_before_commit(self, r: int, c: int, text: str) -> bool:
        entry = self._bridge.interpret_user_text(r, c, text)
        res = self._bridge.validate_cell_input(
            r, c, f"'{entry.raw}" if entry.as_text else entry.raw
        )
        if res.get("valid", True) or not res.get("show_error", True):
            return True
        self._last_validation_alert = res
        if self._validation_alert_handler is not None:
            return self._validation_alert_handler(res) == "accept"

        alert_style = str(res.get("alert_style", "stop"))
        title = str(res.get("error_title") or "HMS-ECELL")
        msg_txt = str(
            res.get("error_message")
            or "This value doesn't match the data validation restrictions defined for this cell."
        )
        msg = QMessageBox(self)
        msg.setWindowTitle(title)
        msg.setText(msg_txt)
        if alert_style == "warning":
            msg.setIcon(QMessageBox.Icon.Warning)
            msg.setStandardButtons(
                QMessageBox.StandardButton.Yes
                | QMessageBox.StandardButton.No
                | QMessageBox.StandardButton.Cancel
            )
        elif alert_style == "information":
            msg.setIcon(QMessageBox.Icon.Information)
            msg.setStandardButtons(
                QMessageBox.StandardButton.Ok | QMessageBox.StandardButton.Cancel
            )
        else:
            msg.setIcon(QMessageBox.Icon.Critical)
            msg.setStandardButtons(
                QMessageBox.StandardButton.Retry | QMessageBox.StandardButton.Cancel
            )

        self._active_validation_alert_box = msg
        if QApplication.platformName() == "offscreen":
            msg.show()
            return alert_style == "information"
        choice = msg.exec()
        self._active_validation_alert_box = None
        if alert_style == "warning":
            return choice == int(QMessageBox.StandardButton.Yes)
        if alert_style == "information":
            return choice == int(QMessageBox.StandardButton.Ok)
        return False

    def select_visible_cells(self) -> list[tuple[int, int]]:
        """Select only visible (non-hidden) cells within selection or used range (`Alt+;`)."""
        sel_ranges = list(self._bridge.selection_ranges())
        is_single = (
            len(sel_ranges) == 1
            and sel_ranges[0][0] == sel_ranges[0][2]
            and sel_ranges[0][1] == sel_ranges[0][3]
        )
        scan = None if is_single else sel_ranges
        coords = self._bridge.go_to_special("visible", ranges=scan, select=False)
        if not coords:
            self.status_notice.emit("No visible cells were found.")
            return []
        vis_ranges = coalesce_coords_to_ranges(coords)
        if not all(self._bridge._is_range_selectable(*rng) for rng in vis_ranges):
            self.status_notice.emit("Selection is restricted on protected sheet.")
            return []
        self._anchor = coords[0]
        last_rng = vis_ranges[-1]
        self._lead = (last_rng[2], last_rng[3])
        self._bridge.set_selection(self._anchor, vis_ranges)
        self.ensure_visible(*self._anchor)
        self.update()
        return coords

    def select_current_region(self) -> tuple[int, int, int, int] | None:
        """Select contiguous non-empty block around active cell (`Ctrl+Shift+8` / `Ctrl+*`)."""
        ar, ac = self.active_cell()
        r0, c0, r1, c1 = self._bridge.current_region_range(ar, ac)
        rng = self._expand_range_for_merges(r0, c0, r1, c1)
        if not self._bridge._is_range_selectable(*rng):
            self.status_notice.emit("Selection is restricted on protected sheet.")
            return None
        if not (rng[0] <= ar <= rng[2] and rng[1] <= ac <= rng[3]):
            ar, ac = rng[0], rng[1]
        self._anchor = (ar, ac)
        self._lead = (rng[2], rng[3])
        self._bridge.set_selection(self._anchor, [rng])
        self.ensure_visible(ar, ac)
        self.update()
        return rng

    def end_mode(self) -> bool:
        return self._end_mode

    def extend_mode(self) -> bool:
        return self._extend_mode

    def add_mode(self) -> bool:
        return self._add_mode

    def current_mode_text(self) -> str:
        if self._editing_active:
            return "Edit"
        if self._end_mode:
            return "End Mode"
        if self._extend_mode:
            return "Extend Selection"
        if self._add_mode:
            return "Add or Remove Selection"
        return "Ready"

    def _emit_nav_mode(self) -> None:
        self.mode_changed.emit(self.current_mode_text())

    def _clear_nav_modes(self) -> None:
        if self._end_mode or self._extend_mode or self._add_mode:
            self._end_mode = False
            self._extend_mode = False
            self._add_mode = False
            self._emit_nav_mode()

    def _commit_extend_selection(self, rng: tuple[int, int, int, int]) -> None:
        existing = list(self._bridge.selection_ranges())
        if self._add_mode and len(existing) > 1:
            existing[-1] = rng
            self._bridge.set_selection(self._anchor, existing)
        else:
            self._bridge.set_selection(self._anchor, [rng])

    @staticmethod
    def _append_unique_range(
        ranges: list[tuple[int, int, int, int]],
        span: tuple[int, int, int, int],
    ) -> list[tuple[int, int, int, int]]:
        dedup = [r for r in ranges if r != span]
        dedup.append(span)
        return dedup

    def _select_cell_or_extend(
        self,
        r: int,
        c: int,
        *,
        extend: bool,
        expand_extend_merges: bool = True,
    ) -> None:
        if extend:
            rng = (
                min(self._anchor[0], r),
                min(self._anchor[1], c),
                max(self._anchor[0], r),
                max(self._anchor[1], c),
            )
            if expand_extend_merges:
                rng = self._expand_range_for_merges(*rng)
            if not self._bridge._is_range_selectable(*rng):
                self.status_notice.emit("Selection is restricted on protected sheet.")
                return
            self._lead = (r, c)
            self._commit_extend_selection(rng)
            self.ensure_visible(r, c)
        else:
            anchor, span = self._resolve_merge_span(r, c)
            if not self._bridge._is_range_selectable(*span):
                self.status_notice.emit("Selection is restricted on protected sheet.")
                return
            self._anchor = anchor
            self._lead = (span[2], span[3])
            self._bridge.set_selection(anchor, [span])
            self.ensure_visible(*anchor)
        self.update()

    def _set_cell_user_input(self, r: int, c: int, text: str) -> None:
        with self._bridge.undo_group("Edit Cell"):
            self._bridge.enter_user_texts([(r, c, text)])
            self._widen_for_number(r, c)

    def _widen_for_number(self, r: int, c: int) -> None:
        """Excel widens a column of the standard width when a number typed in it would show ####."""
        shown = self._bridge.get_cell_display(r, c)
        if not shown or shown.strip("#") or self._bridge.get_col_width(c) != DEFAULT_COL_WIDTH:
            return
        if self._bridge.get_cell_value(r, c) == shown:
            return
        try:
            self._bridge.set_col_width(c, 600.0)
        except ValueError:
            return
        font = self._qfont_for_style(self._bridge.get_cell_style(r, c), zoom=1.0)
        width = QFontMetricsF(font).horizontalAdvance(self._bridge.get_cell_display(r, c)) + 12.0
        self._bridge.set_col_width(c, max(DEFAULT_COL_WIDTH, min(600.0, math.ceil(width))))

    def _commit_cell_text(
        self, r: int, c: int, text: str, runs: list[dict[str, Any]] | None = None
    ) -> None:
        """Enters ``text``; ``runs`` are its character formats, None to keep those the cell has."""
        if runs is None:
            old = self._bridge.rich_text_runs(r, c, r, c).get((r, c))
            runs = adapt_runs(old, text) if old else []
        if not runs or text.startswith("="):
            self._commit_plain_text(r, c, text)
            return
        with self._bridge.undo_group("Edit Cell"):
            self._commit_plain_text(r, c, text)
            self._bridge.set_rich_texts([(r, c, runs)])

    def _commit_plain_text(self, r: int, c: int, text: str) -> None:
        if "\n" in text and not text.startswith("="):
            prot = self._bridge.get_protection_status()
            protected = bool(prot.get("sheet_protected", False))
            sp = prot.get("sheet_protection") or {}
            can_fmt_cells = (not protected) or bool(sp.get("allow_format_cells", False))
            can_fmt_rows = (not protected) or bool(sp.get("allow_format_rows", False))
            cur_wrap = bool(
                self._bridge.get_cell_style(r, c).get("alignment", {}).get("wrap_text", False)
            )
            with self._bridge.undo_group("Edit Cell"):
                self._set_cell_user_input(r, c, text)
                if can_fmt_cells and not cur_wrap:
                    self._bridge.apply_style_range(
                        r, c, r, c, {"alignment": {"wrap_text": True}}
                    )
                if can_fmt_rows:
                    self.autofit_row(r)
        else:
            self._set_cell_user_input(r, c, text)

    def commit_edit(self, text: str) -> None:
        """Commit ``text`` to the active cell via ``WorkbookBridge``."""
        self.cancel_clipboard_marquee()
        self._active_formula_text = None
        self.editor._point_ref_span = None
        self._point_anchor_valid = False
        runs = self.editor.rich_runs() if self._editing_active and text == self.editor.text() else None
        if self._editing_active:
            r, c = self._edit_cell if self._edit_cell is not None else self.editor.editing_coord()
            if not self._check_cell_editable(r, c):
                self._editing_active = False
                self._edit_cell = None
                self.editor.hide()
                self.editing_finished.emit(False)
                self.update()
                return
            if not self._validate_before_commit(r, c, text):
                self._editing_active = False
                self._edit_cell = None
                self.editor.hide()
                self.editing_finished.emit(False)
                self.update()
                return
            self._editing_active = False
            self._edit_cell = None
            self.editor.hide()
            self.editing_finished.emit(True)
        else:
            r, c = self.active_cell()
            (r, c), _ = self._resolve_merge_span(r, c)
            if not self._check_cell_editable(r, c):
                self.editing_finished.emit(False)
                self.update()
                return
            if not self._validate_before_commit(r, c, text):
                self.editing_finished.emit(False)
                self.update()
                return
        try:
            self._commit_cell_text(r, c, text, runs)
        except ValueError as exc:
            self.status_notice.emit(str(exc))
        self.update()

    def cancel_edit(self) -> None:
        self._active_formula_text = None
        self.editor._dismiss_popups()
        self.editor._point_ref_span = None
        self._point_anchor_valid = False
        if self._drag_mode in ("formula_point", "formula_point_external"):
            self._cancel_active_drag()
        if self._editing_active:
            self._editing_active = False
            self._edit_cell = None
            self.editor.hide()
            self.editing_finished.emit(False)
            self.setFocus(Qt.FocusReason.OtherFocusReason)
            self.update()
        else:
            self.update()

    def start_inline_edit(
        self,
        initial_text: str | None = None,
        *,
        mode: str = "edit",
    ) -> None:
        ar, ac = self.active_cell()
        (r, c), _ = self._resolve_merge_span(ar, ac)
        if not self._check_cell_editable(r, c):
            return
        self._clear_nav_modes()
        self.ensure_visible(r, c)
        r1c1 = self._bridge.get_r1c1_mode()
        self.editor.set_r1c1_mode(r1c1)
        text = initial_text
        if text is None:
            text = without_array_braces(self._bridge.formula_bar_text(r, c))
        self._editing_active = True
        self._edit_cell = (r, c)
        is_plain_entry = initial_text is None or not initial_text.startswith("=")
        self.editor.set_text_autocomplete_items(
            self._pick_list_items_for(r, c) if is_plain_entry else None
        )
        self.editor.start_edit(r, c, text, mode=mode, zoom=self._zoom)
        self.editor.set_rich_runs(
            self._bridge.rich_text_runs(r, c, r, c).get((r, c), []) if initial_text is None else [],
            self._bridge.get_cell_style(r, c).get("font", {}),
        )
        if mode == "enter" and initial_text and is_plain_entry:
            self.editor.try_inline_text_autocomplete()
        self._position_editor(r, c)
        self.editing_started.emit(r, c, text)
        self.editor_text_changed.emit(self.editor.text())
        self.update()

    def copy_selection_tsv(self) -> str:
        """Return quoted tab/newline-separated display values for the primary selection."""
        return self._bridge.copy_selection_tsv(self.selection_range())

    def _paste_repeat(self, rows: int, cols: int) -> tuple[int, int]:
        """How often a copied block fits ``(down, across)`` in the selection, as Excel fills it."""
        ranges = self._bridge.selection_ranges()
        if len(ranges) != 1:
            return 1, 1
        r0, c0, r1, c1 = self.selection_range()
        n_rows, n_cols = r1 - r0 + 1, c1 - c0 + 1
        if n_rows * n_cols > 200_000 or n_rows % rows or n_cols % cols:
            return 1, 1
        merge = self._bridge.merge_containing(r0, c0)
        if merge is not None and tuple(merge[:4]) == (r0, c0, r1, c1):
            return 1, 1
        return n_rows // rows, n_cols // cols

    def _paste_snapshot(
        self, snap: dict[str, Any], *, transpose: bool = False, **options: Any
    ) -> tuple[int, int, int, int] | None:
        start_r, start_c = self.active_cell()
        repeat = (1, 1)
        if snap.get("mode") != "cut" and "rows" in snap and "cols" in snap:
            rows, cols = int(snap["rows"]), int(snap["cols"])
            repeat = self._paste_repeat(*((cols, rows) if transpose else (rows, cols)))
            if repeat != (1, 1):
                start_r, start_c = self.selection_range()[:2]
        return self._bridge.apply_rich_paste(
            snap, start_r, start_c, transpose=transpose, repeat=repeat, **options
        )

    def paste_tsv(self, text: str) -> None:
        """Paste UTF-8 TSV text starting at ``active_cell()``, clipping at Excel bounds."""
        rows = parse_tsv(text)
        if not rows:
            return

        start_r, start_c = self.active_cell()
        if start_r >= MAX_ROWS or start_c >= MAX_COLS:
            return

        width = max(len(cells) for cells in rows)
        down, across = self._paste_repeat(len(rows), width)
        if (down, across) != (1, 1):
            start_r, start_c = self.selection_range()[:2]
            rows = [(cells + [""] * (width - len(cells))) * across for cells in rows] * down

        max_r = start_r
        max_c = start_c
        edits: list[tuple[int, int, str]] = []

        for dr, cells in enumerate(rows):
            r = start_r + dr
            if r >= MAX_ROWS:
                break
            if down > 1 and self._bridge.is_row_filter_hidden(r):
                continue
            for dc, cell_text in enumerate(cells):
                c = start_c + dc
                if c >= MAX_COLS:
                    break
                edits.append((r, c, cell_text))
                max_r = max(max_r, r)
                max_c = max(max_c, c)

        if edits:
            try:
                self._bridge.enter_user_texts(edits, label="Paste")
            except ValueError as exc:
                self.status_notice.emit(str(exc))
                return
            self._anchor = (start_r, start_c)
            self._lead = (max_r, max_c)
            self._bridge.set_selection((start_r, start_c), [(start_r, start_c, max_r, max_c)])
            self.update()

    def set_external_formula_point_handler(
        self, handler: Callable[[str, int, int, int, int], bool] | None
    ) -> None:
        """Register callback for point-and-click cell selection into FormulaBar."""
        self._external_point_handler = handler

    def clipboard_marquee(self) -> tuple[str, str, tuple[int, int, int, int]] | None:
        """Return active ``(mode, sheet, (r0, c0, r1, c1))`` copy/cut marquee, or ``None``."""
        return self._clipboard_marquee

    def cancel_clipboard_marquee(self) -> None:
        """Dismiss dashed Copy/Cut marquee without modifying clipboard."""
        had_cut = (
            self._clipboard_marquee is not None and self._clipboard_marquee[0] == "cut"
        )
        if self._clipboard_marquee is not None:
            self._clipboard_marquee = None
            if had_cut and self._clipboard_snapshot is not None:
                self._clipboard_snapshot["mode"] = "copy"
            self.update()

    def _on_os_clipboard_changed(self) -> None:
        global _GLOBAL_CLIPBOARD_SNAPSHOT, _GLOBAL_CLIPBOARD_OS_OWNED
        if self._setting_clipboard or _SETTING_CLIPBOARD_DEPTH > 0:
            return
        cb = QApplication.clipboard()
        cur = (cb.text() or "").replace("\x00", "") if cb is not None else ""
        global_tsv = (
            _GLOBAL_CLIPBOARD_SNAPSHOT.get("tsv", "")
            if _GLOBAL_CLIPBOARD_SNAPSHOT is not None
            else None
        )
        if global_tsv is not None and cur == global_tsv:
            self._external_clipboard_dirty = False
            if (
                self._clipboard_snapshot is not None
                and _GLOBAL_CLIPBOARD_SNAPSHOT is not self._clipboard_snapshot
                and self._clipboard_marquee is not None
            ):
                self._clipboard_marquee = None
                self._clipboard_snapshot = None
                self.update()
            return
        if _GLOBAL_CLIPBOARD_SNAPSHOT is not None:
            _GLOBAL_CLIPBOARD_SNAPSHOT = None
            _GLOBAL_CLIPBOARD_OS_OWNED = True
        if self._clipboard_snapshot is not None or self._clipboard_marquee is not None:
            self._external_clipboard_dirty = True
            self._clipboard_snapshot = None
            if self._clipboard_marquee is not None:
                self._clipboard_marquee = None
                self.update()

    def _dismiss_foreign_clipboard_marquee(self) -> None:
        had = self._clipboard_marquee is not None
        self._clipboard_marquee = None
        self._clipboard_snapshot = None
        self._external_clipboard_dirty = False
        if had:
            self.update()

    def copy_selection(self, *, cut: bool = False) -> str:
        """Copy or mark Cut on the current selection, preserving rich cells, styles, and TSV."""
        global _GLOBAL_CLIPBOARD_SNAPSHOT, _GLOBAL_CLIPBOARD_OS_OWNED, _SETTING_CLIPBOARD_DEPTH
        if self._selected_drawing_id is not None and self.copy_object(cut=cut):
            return ""
        snap = self._bridge.copy_rich_snapshot(self.selection_range(), cut=cut)
        self._clipboard_snapshot = snap
        _GLOBAL_CLIPBOARD_SNAPSHOT = snap
        _GLOBAL_CLIPBOARD_OS_OWNED = True
        self._clipboard_marquee = (snap["mode"], snap["sheet"], tuple(snap["range"]))  # type: ignore[assignment]
        self._external_clipboard_dirty = False
        for other in list(_CANVAS_CLIPBOARD_INSTANCES):
            if other is not self:
                other._dismiss_foreign_clipboard_marquee()
        clipboard = QApplication.clipboard()
        if clipboard is not None:
            self._setting_clipboard = True
            _SETTING_CLIPBOARD_DEPTH += 1
            try:
                expected = snap["tsv"]
                clipboard.setText(expected)
                for _attempt in range(3):
                    actual = (clipboard.text() or "").replace("\x00", "")
                    if actual == expected:
                        break
                    time.sleep(0.01)
                    clipboard.setText(expected)
                _GLOBAL_CLIPBOARD_OS_OWNED = (
                    (clipboard.text() or "").replace("\x00", "") == expected
                )
            finally:
                _SETTING_CLIPBOARD_DEPTH = max(0, _SETTING_CLIPBOARD_DEPTH - 1)
                self._setting_clipboard = False
        self.update()
        return snap["tsv"]

    def _resolve_clipboard_snapshot(self) -> tuple[dict[str, Any] | None, str]:
        global _GLOBAL_CLIPBOARD_SNAPSHOT
        clipboard = QApplication.clipboard()
        clip_text = ""
        if clipboard is not None:
            clip_text = (clipboard.text() or "").replace("\x00", "")
        if not self._external_clipboard_dirty:
            for cand in (_GLOBAL_CLIPBOARD_SNAPSHOT, self._clipboard_snapshot):
                if cand is not None and (
                    cand.get("tsv", "") == clip_text or not _GLOBAL_CLIPBOARD_OS_OWNED
                ):
                    return cand, (clip_text or cand.get("tsv", ""))
            if (
                self._clipboard_marquee is not None
                and self._clipboard_snapshot is not None
            ):
                return self._clipboard_snapshot, self._clipboard_snapshot.get("tsv", "")
        return None, clip_text

    def paste_from_clipboard(self, *, clear_marquee: bool | None = None) -> bool:
        """Paste internal rich snapshot (moving on Cut, shifting formulas) or external TSV."""
        global _GLOBAL_CLIPBOARD_SNAPSHOT
        if self._copied_object() is not None:
            return self.paste_object()
        snap, clip_text = self._resolve_clipboard_snapshot()
        if snap is None and not clip_text and self.paste_object():
            return True
        if snap is not None and not snap.get("too_large"):
            try:
                rect = self._paste_snapshot(snap, paste_mode="all")
            except ValueError as exc:
                self.status_notice.emit(str(exc))
                return False
            if rect is not None:
                self._anchor = (rect[0], rect[1])
                self._lead = (rect[2], rect[3])
                self._bridge.set_selection((rect[0], rect[1]), [rect])
            was_cut = snap.get("mode") == "cut"
            same_bridge = snap.get("source_bridge_id") in (None, id(self._bridge))
            if was_cut and same_bridge:
                self._clipboard_marquee = None
                self._clipboard_snapshot = None
                _GLOBAL_CLIPBOARD_SNAPSHOT = None
            elif clear_marquee:
                self._clipboard_marquee = None
            self.update()
            return True
        if clip_text:
            self.paste_tsv(clip_text)
            if clear_marquee:
                self._clipboard_marquee = None
                self.update()
            return True
        return False

    def apply_paste_special(
        self,
        *,
        paste_mode: str = "all",
        operation: str = "none",
        skip_blanks: bool = False,
        transpose: bool = False,
    ) -> bool:
        """Execute Excel Paste Special from internal snapshot or external TSV clipboard."""
        global _GLOBAL_CLIPBOARD_SNAPSHOT
        snap, clip_text = self._resolve_clipboard_snapshot()
        if snap is None or snap.get("too_large"):
            rows = parse_tsv(clip_text)
            if not rows:
                return False
            max_cols = max(len(r) for r in rows)
            cells: dict[tuple[int, int], dict[str, Any]] = {}
            for dr, r_vals in enumerate(rows):
                for dc, txt in enumerate(r_vals):
                    num_v: Any = txt
                    try:
                        num_v = int(txt) if re.fullmatch(r"-?\d+", txt.strip()) else float(txt)
                    except ValueError:
                        num_v = txt
                    cells[(dr, dc)] = {
                        "raw": txt,
                        "value": num_v if txt != "" else None,
                        "display": txt,
                        "kind": "number" if isinstance(num_v, (int, float)) else ("text" if txt else "empty"),
                        "style_id": 0,
                        "spill_child": False,
                        "comment": None,
                        "comment_author": None,
                        "hyperlink": None,
                    }
            snap = {
                "mode": "copy",
                "sheet": self._bridge.active_sheet(),
                "range": (0, 0, len(rows) - 1, max(0, max_cols - 1)),
                "rows": len(rows),
                "cols": max(1, max_cols),
                "tsv": clip_text,
                "styles": {0: self._bridge._wb.get_style_json_by_id(0)},
                "cells": cells,
                "too_large": False,
                "source_bridge_id": -1,
                "external": True,
            }

        try:
            rect = self._paste_snapshot(
                snap,
                paste_mode=paste_mode,
                operation=operation,
                skip_blanks=skip_blanks,
                transpose=transpose,
                clear_cut_source=True,
            )
        except ValueError as exc:
            self.status_notice.emit(str(exc))
            return False
        if rect is not None:
            self._anchor = (rect[0], rect[1])
            self._lead = (rect[2], rect[3])
            self._bridge.set_selection((rect[0], rect[1]), [rect])
        if (
            snap.get("mode") == "cut"
            and snap.get("source_bridge_id") in (None, id(self._bridge))
            and paste_mode == "all"
            and operation == "none"
        ):
            self._clipboard_marquee = None
            self._clipboard_snapshot = None
            _GLOBAL_CLIPBOARD_SNAPSHOT = None
        self.update()
        return True

    def fill_down_drag(
        self,
        target_row: int,
        target_col: int,
        *,
        invert_copy_series: bool = False,
    ) -> None:
        """Auto-fill from current selection to ``(target_row, target_col)``."""
        tr = _clamp(int(target_row), 0, MAX_ROWS - 1)
        tc = _clamp(int(target_col), 0, MAX_COLS - 1)
        r0, c0, r1, c1 = self.selection_range()

        if tr > r1:
            if not self._fill_axis(
                r0, c0, r1, c1, range(r1 + 1, tr + 1), vertical=True, invert_copy_series=invert_copy_series
            ):
                return
            new_range = (r0, c0, tr, c1)
        elif tr < r0:
            if not self._fill_axis(
                r0, c0, r1, c1, range(r0 - 1, tr - 1, -1), vertical=True, invert_copy_series=invert_copy_series
            ):
                return
            new_range = (tr, c0, r1, c1)
        elif tc > c1:
            if not self._fill_axis(
                r0, c0, r1, c1, range(c1 + 1, tc + 1), vertical=False, invert_copy_series=invert_copy_series
            ):
                return
            new_range = (r0, c0, r1, tc)
        elif tc < c0:
            if not self._fill_axis(
                r0, c0, r1, c1, range(c0 - 1, tc - 1, -1), vertical=False, invert_copy_series=invert_copy_series
            ):
                return
            new_range = (r0, tc, r1, c1)
        else:
            return

        self._anchor = (new_range[0], new_range[1])
        self._lead = (new_range[2], new_range[3])
        self._bridge.set_selection(self.active_cell(), [new_range])
        self.update()

    def _fill_axis(
        self,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        dst_indices: range,
        *,
        vertical: bool,
        invert_copy_series: bool = False,
    ) -> bool:
        outer_range = range(c0, c1 + 1) if vertical else range(r0, r1 + 1)
        src_span = (r1 - r0 + 1) if vertical else (c1 - c0 + 1)
        src_start = r0 if vertical else c0
        edits: list[tuple[int, int, str]] = []
        dst_list = list(dst_indices)
        if not dst_list:
            return True
        up = dst_list[0] < src_start
        if vertical:
            dst_list = [r for r in dst_list if not self._bridge.is_row_filter_hidden(r)]
            if not dst_list:
                return True
        dr0, dr1 = (min(dst_list), max(dst_list)) if vertical else (r0, r1)
        dc0, dc1 = (c0, c1) if vertical else (min(dst_list), max(dst_list))
        for mr0, mc0, mr1, mc1 in self._bridge.merged_ranges():
            if not (mr1 < dr0 or mr0 > dr1 or mc1 < dc0 or mc0 > dc1):
                if not (dr0 <= mr0 and mr1 <= dr1 and dc0 <= mc0 and mc1 <= dc1):
                    self.status_notice.emit("Cannot change part of a merged cell.")
                    return False
        src_sids = {
            (sr, sc): int(sid)
            for sr, sc, _d, _n, sid, _clr, _k in self._bridge.iter_styled_cells(r0, c0, r1, c1)
        }
        dst_sids = {
            (dr, dc): int(sid)
            for dr, dc, _d, _n, sid, _clr, _k in self._bridge.iter_styled_cells(dr0, dc0, dr1, dc1)
        }
        style_coords: dict[int, list[tuple[int, int]]] = {}
        dst_offsets = [-i - 1 if up else src_span + i for i in range(len(dst_list))]

        for fixed in outer_range:
            src_coords = (
                [(r, fixed) for r in range(r0, r1 + 1)]
                if vertical
                else [(fixed, c) for c in range(c0, c1 + 1)]
            )
            src_items = [
                (
                    self._bridge.get_cell_display(sr, sc),
                    self._bridge.get_cell_value(sr, sc),
                    self._bridge.get_cell_raw(sr, sc),
                )
                for sr, sc in src_coords
            ]
            if not vertical and self._bridge.is_row_filter_hidden(fixed):
                continue
            first_fmt = str(self._bridge.get_cell_style(*src_coords[0]).get("num_format") or "")
            series_vals = resolve_series_fill_values(
                src_items,
                dst_offsets,
                invert_copy_series=invert_copy_series,
                is_date=is_date_format(first_fmt) and bool(re.search(r"[yd]", first_fmt, re.I)),
            )
            for idx_pos, dst in enumerate(dst_list):
                dst_r, dst_c = (dst, fixed) if vertical else (fixed, dst)
                src_idx = src_start + (dst_offsets[idx_pos] % src_span)
                src_r, src_c = (src_idx, fixed) if vertical else (fixed, src_idx)
                s_sid = src_sids.get((src_r, src_c), 0)
                if s_sid != dst_sids.get((dst_r, dst_c), 0):
                    style_coords.setdefault(s_sid, []).append((dst_r, dst_c))
                if series_vals is not None:
                    edits.append((dst_r, dst_c, series_vals[idx_pos]))
                else:
                    raw = self._bridge.get_cell_raw(src_r, src_c)
                    if raw.startswith("="):
                        shifted = core_shift_formula(raw, dst_r - src_r, dst_c - src_c)
                        edits.append((dst_r, dst_c, shifted))
                    else:
                        edits.append((dst_r, dst_c, raw))

        runs = self._bridge.rich_text_runs(r0, c0, r1, c1)
        rich: list[tuple[int, int, list[dict[str, Any]]]] = []
        if runs:
            for dst_r, dst_c, text in edits:
                along = src_start + ((dst_r if vertical else dst_c) - src_start) % src_span
                src = (along, dst_c) if vertical else (dst_r, along)
                if src in runs and text == self._bridge.get_cell_raw(*src):
                    rich.append((dst_r, dst_c, runs[src]))

        if edits or style_coords:
            try:
                with self._bridge.undo_group("AutoFill"):
                    # Formats first: in cells of the Text format "007" stays as it is.
                    for sid, coords in style_coords.items():
                        self._bridge.apply_style_ranges(
                            coalesce_coords_to_ranges(coords, exact_threshold=0),
                            self._bridge.get_style_by_id(sid),
                        )
                    if edits:
                        self._bridge.set_range_inputs(edits)
                    if rich:
                        self._bridge.set_rich_texts(rich)
            except ValueError as exc:
                self.status_notice.emit(str(exc))
                return False
        return True

    def _fill_selection_direction(self, *, vertical: bool, reverse: bool = False) -> bool:
        """Implement Excel Down/Right/Up/Left fill across the active selection."""
        r0, c0, r1, c1 = self.selection_range()
        used = self._bridge.used_range()
        if vertical:
            if r1 == MAX_ROWS - 1 and used is not None:
                r1 = max(r0, used[1][0])
            elif r1 == MAX_ROWS - 1:
                return False
            if c1 == MAX_COLS - 1 and used is not None:
                c1 = max(c0, used[1][1])
            elif c1 == MAX_COLS - 1:
                c1 = c0
            if r0 == r1:
                if reverse:
                    if r0 >= MAX_ROWS - 1:
                        return False
                    src_fixed = r0 + 1
                else:
                    if r0 == 0:
                        return False
                    src_fixed = r0 - 1
                dst_indices = range(r0, r0 + 1)
            elif reverse:
                src_fixed = r1
                dst_indices = range(r0, r1)
            else:
                src_fixed = r0
                dst_indices = range(r0 + 1, r1 + 1)
            outer_range = range(c0, c1 + 1)
        else:
            if c1 == MAX_COLS - 1 and used is not None:
                c1 = max(c0, used[1][1])
            elif c1 == MAX_COLS - 1:
                return False
            if r1 == MAX_ROWS - 1 and used is not None:
                r1 = max(r0, used[1][0])
            elif r1 == MAX_ROWS - 1:
                r1 = r0
            if c0 == c1:
                if reverse:
                    if c0 >= MAX_COLS - 1:
                        return False
                    src_fixed = c0 + 1
                else:
                    if c0 == 0:
                        return False
                    src_fixed = c0 - 1
                dst_indices = range(c0, c0 + 1)
            elif reverse:
                src_fixed = c1
                dst_indices = range(c0, c1)
            else:
                src_fixed = c0
                dst_indices = range(c0 + 1, c1 + 1)
            outer_range = range(r0, r1 + 1)

        if len(dst_indices) * len(outer_range) > 50_000:
            self.status_notice.emit("Fill selection exceeds 50,000-cell interactive limit")
            return False

        edits: list[tuple[int, int, str]] = []
        # Formats go along with the contents, those of single characters too.
        first, last = outer_range[0], outer_range[-1]
        line = (src_fixed, first, src_fixed, last) if vertical else (first, src_fixed, last, src_fixed)
        styles = {(r, c): int(sid) for r, c, _d, _n, sid, _k, _t in self._bridge.iter_styled_cells(*line)}
        runs = self._bridge.rich_text_runs(*line)
        looks: dict[int, list[tuple[int, int]]] = {}
        rich: list[tuple[int, int, list[dict[str, Any]]]] = []
        for fixed in outer_range:
            src_r, src_c = (src_fixed, fixed) if vertical else (fixed, src_fixed)
            raw = self._bridge.get_cell_raw(src_r, src_c)
            for dst in dst_indices:
                dst_r, dst_c = (dst, fixed) if vertical else (fixed, dst)
                if self._bridge.is_row_filter_hidden(dst_r):
                    continue
                val = (
                    core_shift_formula(raw, dst_r - src_r, dst_c - src_c)
                    if raw.startswith("=")
                    else raw
                )
                edits.append((dst_r, dst_c, val))
                looks.setdefault(styles.get((src_r, src_c), 0), []).append((dst_r, dst_c))
                if (src_r, src_c) in runs:
                    rich.append((dst_r, dst_c, runs[(src_r, src_c)]))

        if not edits:
            return False
        try:
            with self._bridge.undo_group("Fill"):
                for sid, coords in looks.items():
                    self._bridge.apply_style_ranges(
                        coalesce_coords_to_ranges(coords, exact_threshold=0),
                        self._bridge.get_style_by_id(sid),
                    )
                self._bridge.set_range_inputs(edits)
                if rich:
                    self._bridge.set_rich_texts(rich)
            self.update()
            return True
        except ValueError as exc:
            self.status_notice.emit(str(exc))
            return False

    def fill_down_selection(self) -> bool:
        """Copy top row of selection down (or row above into single-row selection) for ``Ctrl+D``."""
        return self._fill_selection_direction(vertical=True)

    def fill_right_selection(self) -> bool:
        """Copy left column of selection right (or col left into single-col selection) for ``Ctrl+R``."""
        return self._fill_selection_direction(vertical=False)

    def fill_up_selection(self) -> bool:
        """Copy bottom row of selection up (or row below into single-row selection)."""
        return self._fill_selection_direction(vertical=True, reverse=True)

    def fill_left_selection(self) -> bool:
        """Copy right column of selection left (or col right into single-col selection)."""
        return self._fill_selection_direction(vertical=False, reverse=True)

    def _remove_hyperlink_at(self, row: int, col: int) -> None:
        try:
            self._bridge.remove_cell_hyperlink(row, col)
        except ValueError as exc:
            self.status_notice.emit(str(exc))

    def open_hyperlink_at(self, row: int, col: int) -> str | None:
        """Activate cell hyperlink at ``(row, col)`` internally or via OS URL handler."""
        anchor, _ = self._resolve_merge_span(row, col)
        target = self._bridge.get_cell_hyperlink(row, col)
        info = self._bridge.get_cell_hyperlink_info(row, col)
        if target is None and anchor != (row, col):
            target = self._bridge.get_cell_hyperlink(*anchor)
            info = self._bridge.get_cell_hyperlink_info(*anchor)
        if not target:
            return None
        self.hyperlink_activated.emit(target)
        stripped = target.strip()
        has_uri_scheme = bool(re.match(r"^[A-Za-z][A-Za-z0-9+.-]*:", stripped))
        is_info_internal = (
            info is not None
            and not str(info.get("target") or "").strip()
            and bool(str(info.get("location") or "").strip())
        )
        is_internal = is_info_internal or (
            (not has_uri_scheme) and (stripped.startswith("#") or "!" in stripped)
        )
        if is_internal:
            try:
                self.jump_to_a1(target)
                self.status_notice.emit(f"Navigated to {target}")
                return target
            except ValueError as exc:
                self.status_notice.emit(f"Invalid link target '{target}': {exc}")
                return target
        self.status_notice.emit(f"Hyperlink: {target}")
        if QApplication.platformName() != "offscreen" and "pytest" not in sys.modules:
            QDesktopServices.openUrl(QUrl.fromUserInput(target))
        return target

    # ---- Style & Font cache helpers ----

    def _get_style(self, style_id: int) -> dict[str, Any]:
        cached = self._style_cache.get(style_id)
        if cached is None:
            cached = self._bridge.get_style_by_id(style_id)
            self._style_cache[style_id] = cached
        return cached

    def _qfont_for_style(self, style: dict[str, Any], *, zoom: float | None = None) -> QFont:
        z = self._zoom if zoom is None else zoom
        f = style["font"]
        fam = str(f.get("name", "Calibri"))
        size = float(f.get("size", 11.0))
        bold = bool(f.get("bold", False))
        italic = bool(f.get("italic", False))
        underline = str(f.get("underline", "none")) != "none"
        strike = bool(f.get("strikethrough", False))
        key = (fam, size, bold, italic, underline, strike, z)
        qfont = self._font_cache.get(key)
        if qfont is None:
            qfont = QFont(fam)
            qfont.setPointSizeF(max(4.0, size * z))
            qfont.setBold(bold)
            qfont.setItalic(italic)
            qfont.setUnderline(underline)
            qfont.setStrikeOut(strike)
            self._font_cache[key] = qfont
        return qfont

    # ---- Layout & geometry helpers ----

    def _scrollbar_extent(self) -> int:
        extent = self.style().pixelMetric(QStyle.PixelMetric.PM_ScrollBarExtent, None, self)
        return _clamp(extent, 14, 20)

    def _viewport_rect(self) -> QRect:
        sb = self._scrollbar_extent()
        return QRect(0, 0, max(1, self.width() - sb), max(1, self.height() - sb))

    def outline_col_margin_height(self) -> int:
        if not self._show_headings:
            return 0
        try:
            info = self._bridge.get_outline_info()
            if int(info.get("max_col_level", 0)) > 0:
                return max(12, round(16 * self._zoom))
        except Exception:  # noqa: BLE001
            pass
        return 0

    def _col_header_height(self) -> int:
        if not self._show_headings:
            return 0
        return max(14, round(COL_HEADER_HEIGHT * self._zoom)) + self.outline_col_margin_height()

    def outline_row_margin_width(self) -> int:
        if not self._show_headings:
            return 0
        try:
            info = self._bridge.get_outline_info()
            if int(info.get("max_row_level", 0)) > 0:
                return max(12, round(16 * self._zoom))
        except Exception:  # noqa: BLE001
            pass
        return 0

    def _row_header_width(self) -> int:
        if not self._show_headings:
            return 0
        vp_h = self._viewport_rect().height()
        est_rows = max(1, int(vp_h / max(6.0, DEFAULT_ROW_HEIGHT * self._zoom)) + 3)
        max_row_label = str(min(MAX_ROWS, self._top_row + est_rows))
        fm = QFontMetrics(make_header_font(self._zoom, bold=True))
        measured = fm.horizontalAdvance(max_row_label) + round(16 * self._zoom)
        return max(round(ROW_HEADER_MIN_WIDTH * self._zoom), measured) + self.outline_row_margin_width()

    def _col_width_px(self, col: int) -> float:
        if (
            self._drag_mode == "resize_col"
            and col == self._drag_target_index
            and self._drag_preview_size is not None
        ):
            return max(4.0, self._drag_preview_size * self._zoom)
        return max(4.0, self._bridge.get_col_width(col) * self._zoom)

    def _row_height_px(self, row: int) -> float:
        if (
            self._drag_mode == "resize_row"
            and row == self._drag_target_index
            and self._drag_preview_size is not None
        ):
            return max(4.0, self._drag_preview_size * self._zoom)
        return max(4.0, self._bridge.get_row_height(row) * self._zoom)

    def _collect_cols_oriented(
        self,
        start_col: int,
        limit_col: int,
        edge_x: float,
        avail_w: float,
    ) -> tuple[list[tuple[int, float, float]], float]:
        cols: list[tuple[int, float, float]] = []
        if avail_w <= 0.0:
            return cols, 0.0
        rtl = self._right_to_left
        cursor = edge_x
        acc = 0.0
        c = start_col
        while c < limit_col and acc < avail_w:
            vis_c = self._bridge.next_visible_col(c, limit_col)
            if vis_c is None:
                break
            c = vis_c
            w = self._col_width_px(c)
            if rtl:
                cursor -= w
                cols.append((c, cursor, w))
            else:
                cols.append((c, cursor, w))
                cursor += w
            acc += w
            c += 1
        return cols, acc

    def _pane_geometry(
        self,
    ) -> tuple[
        list[tuple[int, float, float]],
        list[tuple[int, float, float]],
        list[tuple[int, float, float]],
        list[tuple[int, float, float]],
        int,
        int,
        float,
        float,
        QRect,
    ]:
        vp = self._viewport_rect()
        ch_h = self._col_header_height()
        rh_w = self._row_header_width()
        pr, pc, is_split = self._effective_panes()
        grid_left, grid_right, _rh_x = self._grid_bounds(vp, rh_w, ch_h)
        avail_total_h = max(1.0, float(vp.height() - ch_h))
        avail_total_w = max(1.0, grid_right - grid_left)

        frozen_rows: list[tuple[int, float, float]] = []
        scroll_rows: list[tuple[int, float, float]] = []
        frozen_cols: list[tuple[int, float, float]] = []
        scroll_cols: list[tuple[int, float, float]] = []

        if not is_split:
            fr, fc = pr, pc
            y = float(ch_h)
            r = 0
            while r < fr and y < vp.height():
                vis_r = self._bridge.next_visible_row(r, fr)
                if vis_r is None:
                    break
                r = vis_r
                h = self._row_height_px(r)
                frozen_rows.append((r, y, h))
                y += h
                r += 1
            frozen_h = max(0.0, y - ch_h)

            r = max(fr, self._top_row)
            while y < vp.height() and r < MAX_ROWS:
                vis_r = self._bridge.next_visible_row(r, MAX_ROWS)
                if vis_r is None:
                    break
                r = vis_r
                h = self._row_height_px(r)
                scroll_rows.append((r, y, h))
                y += h
                r += 1

            edge_start = grid_right if self._right_to_left else grid_left
            if fc > 0:
                frozen_cols, frozen_w = self._collect_cols_oriented(0, fc, edge_start, avail_total_w)
            else:
                frozen_w = 0.0
            scroll_start = (
                (grid_right - frozen_w)
                if self._right_to_left
                else (grid_left + frozen_w)
            )
            scroll_cols, _ = self._collect_cols_oriented(
                max(fc, self._left_col), MAX_COLS, scroll_start, max(0.0, avail_total_w - frozen_w)
            )
            return frozen_rows, scroll_rows, frozen_cols, scroll_cols, rh_w, ch_h, frozen_h, frozen_w, vp

        # Interactive 4-quadrant Split Panes (independent top/bottom & left/right scroll)
        sr, sc = pr, pc
        bar = 4.0
        if sr > 0:
            target_h = 0.0
            r = 0
            while r < sr:
                vis_r = self._bridge.next_visible_row(r, sr)
                if vis_r is None:
                    break
                target_h += self._row_height_px(vis_r)
                r = vis_r + 1
            frozen_h = max(24.0, min(max(24.0, avail_total_h - bar - 24.0), target_h))
            y = float(ch_h)
            r = max(0, self._split_top_row)
            top_end = float(ch_h) + frozen_h
            while y < top_end and r < MAX_ROWS:
                vis_r = self._bridge.next_visible_row(r, MAX_ROWS)
                if vis_r is None:
                    break
                r = vis_r
                h = self._row_height_px(r)
                frozen_rows.append((r, y, h))
                y += h
                r += 1
            y_bot = top_end + bar
        else:
            frozen_h = 0.0
            y_bot = float(ch_h)

        r = max(0, self._top_row)
        y = y_bot
        while y < vp.height() and r < MAX_ROWS:
            vis_r = self._bridge.next_visible_row(r, MAX_ROWS)
            if vis_r is None:
                break
            r = vis_r
            h = self._row_height_px(r)
            scroll_rows.append((r, y, h))
            y += h
            r += 1

        edge_start = grid_right if self._right_to_left else grid_left
        if sc > 0:
            target_w = 0.0
            c = 0
            while c < sc:
                vis_c = self._bridge.next_visible_col(c, sc)
                if vis_c is None:
                    break
                target_w += self._col_width_px(vis_c)
                c = vis_c + 1
            frozen_w = max(28.0, min(max(28.0, avail_total_w - bar - 28.0), target_w))
            frozen_cols, _ = self._collect_cols_oriented(
                max(0, self._split_left_col), MAX_COLS, edge_start, frozen_w
            )
            scroll_start = (
                (grid_right - frozen_w - bar)
                if self._right_to_left
                else (grid_left + frozen_w + bar)
            )
            scroll_avail = max(0.0, avail_total_w - frozen_w - bar)
        else:
            frozen_w = 0.0
            scroll_start = edge_start
            scroll_avail = avail_total_w

        scroll_cols, _ = self._collect_cols_oriented(
            max(0, self._left_col), MAX_COLS, scroll_start, scroll_avail
        )
        return frozen_rows, scroll_rows, frozen_cols, scroll_cols, rh_w, ch_h, frozen_h, frozen_w, vp

    def _visible_rows(self) -> list[tuple[int, float, float]]:
        frozen_rows, scroll_rows, *_ = self._pane_geometry()
        return frozen_rows + scroll_rows

    def _visible_cols(self) -> list[tuple[int, float, float]]:
        _, _, frozen_cols, scroll_cols, *_ = self._pane_geometry()
        return frozen_cols + scroll_cols

    def _active_pane_rows_cols(
        self,
    ) -> tuple[list[tuple[int, float, float]], list[tuple[int, float, float]]]:
        frozen_rows, scroll_rows, frozen_cols, scroll_cols, *_ = self._pane_geometry()
        pr, pc, is_split = self._effective_panes()
        if not is_split:
            return (frozen_rows + scroll_rows), (frozen_cols + scroll_cols)
        pane = self._active_pane or "bottomRight"
        if pr > 0 and pc > 0:
            q_rows = frozen_rows if pane in ("topLeft", "topRight") else scroll_rows
            q_cols = frozen_cols if pane in ("topLeft", "bottomLeft") else scroll_cols
        elif pr > 0:
            q_rows = frozen_rows if pane in ("topLeft", "topRight") else scroll_rows
            q_cols = scroll_cols or frozen_cols
        elif pc > 0:
            q_rows = scroll_rows or frozen_rows
            q_cols = frozen_cols if pane in ("topLeft", "bottomLeft") else scroll_cols
        else:
            q_rows = frozen_rows + scroll_rows
            q_cols = frozen_cols + scroll_cols
        return (q_rows or (frozen_rows + scroll_rows)), (q_cols or (frozen_cols + scroll_cols))

    def _cell_rect(self, row: int, col: int) -> QRect | None:
        q_rows, q_cols = self._active_pane_rows_cols()
        y_info = next(((ry, rh) for vr, ry, rh in q_rows if vr == row), None)
        if y_info is None:
            y_info = next(((ry, rh) for vr, ry, rh in self._visible_rows() if vr == row), None)
        x_info = next(((cx, cw) for vc, cx, cw in q_cols if vc == col), None)
        if x_info is None:
            x_info = next(((cx, cw) for vc, cx, cw in self._visible_cols() if vc == col), None)
        if y_info is None or x_info is None:
            return None
        ry, rh = y_info
        cx, cw = x_info
        return QRect(int(round(cx)), int(round(ry)), max(1, int(round(cw))), max(1, int(round(rh))))

    def _merged_or_cell_rect(self, row: int, col: int) -> QRect | None:
        m = self._bridge.merge_containing(row, col)
        if m is None:
            return self._cell_rect(row, col)
        mr0, mc0, mr1, mc1 = m
        q_rows, q_cols = self._active_pane_rows_cols()
        vis_r = {r: (y, h) for r, y, h in q_rows}
        vis_c = {c: (x, w) for c, x, w in q_cols}
        r_hits = [(r, vis_r[r]) for r in range(mr0, mr1 + 1) if r in vis_r]
        if not r_hits:
            all_r = {r: (y, h) for r, y, h in self._visible_rows()}
            r_hits = [(r, all_r[r]) for r in range(mr0, mr1 + 1) if r in all_r]
        c_hits = [(c, vis_c[c]) for c in range(mc0, mc1 + 1) if c in vis_c]
        if not c_hits:
            all_c = {c: (x, w) for c, x, w in self._visible_cols()}
            c_hits = [(c, all_c[c]) for c in range(mc0, mc1 + 1) if c in all_c]
        if not r_hits or not c_hits:
            return None
        y0 = min(y for _r, (y, _h) in r_hits)
        y1 = max(y + h for _r, (y, h) in r_hits)
        x0 = min(x for _c, (x, _w) in c_hits)
        x1 = max(x + w for _c, (x, w) in c_hits)
        return QRect(int(round(x0)), int(round(y0)), max(1, int(round(x1 - x0))), max(1, int(round(y1 - y0))))

    def _on_editor_content_size_changed(self) -> None:
        if self._editing_active:
            self._position_editor()

    def _position_editor(self, row: int | None = None, col: int | None = None) -> None:
        if row is None or col is None:
            if self._edit_cell is not None:
                row, col = self._edit_cell
            else:
                row, col = self.editor.editing_coord()
        rect = self._merged_or_cell_rect(row, col)
        if rect is None:
            self.editor.hide()
            return
        _fr, _sr, _fc, _sc, rh_w, _ch_h, _fh, frozen_w, vp = self._pane_geometry()
        _, fc = self._freeze_panes()
        m = self._bridge.merge_containing(row, col)
        span_end_col = m[3] if m is not None else col
        grid_left, grid_right, _rh_x = self._grid_bounds(vp, rh_w, _ch_h)
        if self._right_to_left:
            pane_left = (
                int(round(grid_right - frozen_w))
                if (fc > 0 and span_end_col < fc)
                else int(round(grid_left))
            )
            max_w = max(rect.width(), rect.right() + 1 - pane_left)
        else:
            if fc > 0 and span_end_col < fc:
                pane_right = int(round(rh_w + frozen_w))
            else:
                pane_right = vp.width()
            max_w = max(rect.width(), pane_right - rect.x())
        desired_w = rect.width()
        lines = self.editor.text().split("\n")
        fm = QFontMetrics(make_cell_font(self._zoom))
        text_w = max((fm.horizontalAdvance(ln) for ln in lines), default=0) + 24
        if text_w > desired_w:
            desired_w = min(max_w, text_w)
        desired_h = rect.height()
        if len(lines) > 1:
            line_h = max(fm.lineSpacing(), int(round(16 * self._zoom)))
            max_h = max(rect.height(), vp.height() - rect.y() - self._scrollbar_extent())
            desired_h = min(max_h, max(rect.height(), len(lines) * line_h + 6))
        ed_x = (rect.right() + 1 - desired_w) if self._right_to_left else rect.x()
        self.editor.setGeometry(ed_x, rect.y(), desired_w, desired_h)
        if self._editing_active:
            was_hidden = self.editor.isHidden()
            self.editor.show()
            self.editor.raise_()
            if was_hidden:
                self.editor.setFocus(Qt.FocusReason.OtherFocusReason)
            self.editor._update_screen_tip()

    def _layout_scrollbars(self) -> None:
        sb = self._scrollbar_extent()
        w = max(sb + 1, self.width())
        h = max(sb + 1, self.height())
        self.v_scroll.setGeometry(w - sb, 0, sb, h - sb)
        self.h_scroll.setGeometry(0, h - sb, w - sb, sb)
        self.v_scroll.raise_()
        self.h_scroll.raise_()
        self._sync_scroll_steps()

    def _sync_scroll_steps(self) -> None:
        _, scroll_rows, _, scroll_cols, *_ = self._pane_geometry()
        vis_r = max(1, len(scroll_rows) - 1)
        vis_c = max(1, len(scroll_cols) - 1)
        self.v_scroll.setPageStep(vis_r)
        self.h_scroll.setPageStep(vis_c)

    # ---- Bridge & scrollbar slots ----

    def _scrollbar_tooltip_text(self, axis: str, value: int) -> str:
        if axis == "v":
            return f"Row: {max(0, int(value)) + 1:,}"
        col = max(0, min(MAX_COLS - 1, int(value)))
        col_label = str(col + 1) if self._bridge.get_r1c1_mode() else col_to_letters(col)
        return f"Column: {col_label}"

    def _on_v_slider_moved(self, value: int) -> None:
        txt = self._scrollbar_tooltip_text("v", value)
        self._active_scroll_tooltip = txt
        mx = max(1, self.v_scroll.maximum())
        y_frac = max(0.0, min(1.0, float(value) / float(mx)))
        local_y = max(4, min(max(4, self.v_scroll.height() - 24), int(y_frac * max(1, self.v_scroll.height() - 24))))
        gpos = self.v_scroll.mapToGlobal(QPoint(-84, local_y))
        QToolTip.showText(gpos, txt, self.v_scroll)

    def _on_h_slider_moved(self, value: int) -> None:
        txt = self._scrollbar_tooltip_text("h", value)
        self._active_scroll_tooltip = txt
        mx = max(1, self.h_scroll.maximum())
        x_frac = max(0.0, min(1.0, float(value) / float(mx)))
        local_x = max(4, min(max(4, self.h_scroll.width() - 80), int(x_frac * max(1, self.h_scroll.width() - 80))))
        gpos = self.h_scroll.mapToGlobal(QPoint(local_x, -26))
        QToolTip.showText(gpos, txt, self.h_scroll)

    def _clear_scroll_tooltip(self) -> None:
        if self._active_scroll_tooltip:
            self._active_scroll_tooltip = ""
            QToolTip.hideText()

    def _on_v_scroll_changed(self, value: int) -> None:
        fr, _ = self._freeze_panes()
        sr, _ = self._bridge.get_split_panes()
        val = _clamp(value, fr, MAX_ROWS - 1)
        if not (fr > 0 or self._freeze_panes()[1] > 0) and sr > 0 and self._active_pane in ("topLeft", "topRight"):
            self._split_top_row = val
        else:
            self._top_row = val
        if self._editing_active:
            self._position_editor()
        self.update()

    def _on_h_scroll_changed(self, value: int) -> None:
        _, fc = self._freeze_panes()
        _, sc = self._bridge.get_split_panes()
        val = _clamp(value, fc, MAX_COLS - 1)
        if not (self._freeze_panes()[0] > 0 or fc > 0) and sc > 0 and self._active_pane in ("topLeft", "bottomLeft"):
            self._split_left_col = val
        else:
            self._left_col = val
        if self._editing_active:
            self._position_editor()
        self.update()

    def _on_bridge_cell_committed(self, sheet: str, row: int, col: int) -> None:
        self._ignored_error_cells.get(sheet.casefold(), set()).discard((int(row), int(col)))
        if sheet.lower() == self._bridge.active_sheet().lower():
            notify_grid_accessibility(self, value_changed=True)
            self.update()

    def _on_bridge_range_committed(self, sheet: str) -> None:
        self._ignored_error_cells.pop(sheet.casefold(), None)
        if sheet.lower() == self._bridge.active_sheet().lower():
            self.update()

    def _on_bridge_style_changed(self, sheet: str) -> None:
        if sheet.lower() == self._bridge.active_sheet().lower():
            if self._editing_active:
                self._position_editor()
            self.update()

    def _on_bridge_freeze_changed(self, sheet: str) -> None:
        if sheet.lower() == self._bridge.active_sheet().lower():
            sr, sc = self._bridge.get_split_panes()
            prev_sr, prev_sc = self._prev_split_panes
            if (sr, sc) != (prev_sr, prev_sc):
                self._prev_split_panes = (sr, sc)
                if sr == 0:
                    self._split_top_row = 0
                    if prev_sr > 0:
                        self._top_row = 0
                elif prev_sr == 0:
                    self._split_top_row = 0
                    self._top_row = max(0, sr)
                if sc == 0:
                    self._split_left_col = 0
                    if prev_sc > 0:
                        self._left_col = 0
                elif prev_sc == 0:
                    self._split_left_col = 0
                    self._left_col = max(0, sc)
                if sr == 0 and sc == 0:
                    self._active_pane = "bottomRight"
                else:
                    self._active_pane = self._bridge.get_split_active_pane() or (
                        "bottomRight" if (sr > 0 and sc > 0) else ("bottomLeft" if sr > 0 else "topRight")
                    )
            self._sync_freeze_scroll_bounds()
            if self._editing_active:
                self._position_editor()
            self._sync_scroll_steps()
            self.update()

    def _on_bridge_selection_changed(self) -> None:
        cell = self._bridge.active_cell()
        rng = self._bridge.selection_range()
        cur_rng = (
            min(self._anchor[0], self._lead[0]),
            min(self._anchor[1], self._lead[1]),
            max(self._anchor[0], self._lead[0]),
            max(self._anchor[1], self._lead[1]),
        )
        in_rng = rng[0] <= cell[0] <= rng[2] and rng[1] <= cell[1] <= rng[3]
        if rng != cur_rng or not in_rng:
            self._anchor = cell
            self._lead = (rng[2], rng[3]) if (rng[0], rng[1]) == cell else (rng[0], rng[1])
        notify_grid_accessibility(self, value_changed=False)
        self.update()

    def _on_bridge_sheet_changed(self, new_sheet: str) -> None:
        if self._editing_active:
            self.cancel_edit()
        self._active_formula_text = None
        self._rendered_audit_arrows.clear()
        self._clear_nav_modes()
        self.cancel_format_painter()
        self._hovered_comment_cell = None
        self._hovered_chart_target = None
        self._clear_float_selection(emit_only_if_changed=True)
        self._sheet_scroll_state[self._current_sheet] = (self._top_row, self._left_col)
        self._current_sheet = new_sheet
        top_r, left_c = self._sheet_scroll_state.get(new_sheet, (0, 0))
        self._split_top_row = 0
        self._split_left_col = 0
        self._prev_split_panes = self._bridge.get_split_panes()
        self._active_pane = self._bridge.get_split_active_pane() or "bottomRight"
        cell = self._bridge.active_cell()
        rng = self._bridge.selection_range()
        self._anchor = cell
        self._lead = (rng[2], rng[3]) if (rng[0], rng[1]) == cell else (rng[0], rng[1])
        self._sync_freeze_scroll_bounds()
        self.scroll_to(top_r, left_c)
        self._sync_view_state_from_bridge()

    def _on_bridge_sheet_renamed(self, old_name: str, new_name: str) -> None:
        if old_name in self._sheet_scroll_state:
            self._sheet_scroll_state[new_name] = self._sheet_scroll_state.pop(old_name)
        old_ignored = self._ignored_error_cells.pop(old_name.casefold(), None)
        if old_ignored:
            self._ignored_error_cells.setdefault(new_name.casefold(), set()).update(old_ignored)
        if self._current_sheet.lower() == old_name.lower():
            self._current_sheet = new_name
        self.update()

    def _on_bridge_workbook_reset(self) -> None:
        if self._editing_active:
            self.cancel_edit()
        preserve_view = bool(getattr(self._bridge, "preserving_view_state", False))
        saved_scroll = (self._top_row, self._left_col) if preserve_view else (0, 0)
        self._active_formula_text = None
        self._rendered_audit_arrows.clear()
        self._ignored_error_cells.clear()
        self._clear_nav_modes()
        self.cancel_format_painter()
        self._style_cache.clear()
        if not preserve_view:
            self._sheet_scroll_state.clear()
        self._picture_cache.clear()
        self._clipboard_marquee = None
        self._hovered_comment_cell = None
        self._hovered_chart_target = None
        self._clear_float_selection(emit_only_if_changed=True)
        self._current_sheet = self._bridge.active_sheet()
        self._sync_view_state_from_bridge()
        cell = self._bridge.active_cell()
        rng = self._bridge.selection_range()
        self._anchor = cell
        self._lead = (rng[2], rng[3]) if (rng[0], rng[1]) == cell else (rng[0], rng[1])
        self._sync_freeze_scroll_bounds()
        self.scroll_to(saved_scroll[0], saved_scroll[1])
        self._sync_scroll_steps()
        self.update()

    def _on_bridge_mutated(self, can_undo: bool, can_redo: bool) -> None:
        self.update()

    def _on_bridge_dimensions_changed(self, sheet: str) -> None:
        if sheet.lower() == self._bridge.active_sheet().lower():
            if self._editing_active:
                self._position_editor()
            self._sync_scroll_steps()
            self.update()

    def _on_editor_commit(self, text: str, dr: int, dc: int) -> None:
        self.cancel_clipboard_marquee()
        self._active_formula_text = None
        self.editor._dismiss_popups()
        self.editor._point_ref_span = None
        self._point_anchor_valid = False
        r, c = self._edit_cell if self._edit_cell is not None else self.editor.editing_coord()
        if not self._check_cell_editable(r, c) or not self._validate_before_commit(r, c, text):
            self._editing_active = False
            self._edit_cell = None
            self.editor.hide()
            self.editing_finished.emit(False)
            self.setFocus(Qt.FocusReason.OtherFocusReason)
            self.update()
            return
        self._editing_active = False
        self._edit_cell = None
        self.editor.hide()
        runs = self.editor.rich_runs() if text == self.editor.text() else None
        try:
            self._commit_cell_text(r, c, text, runs)
        except ValueError as exc:
            self.editing_finished.emit(False)
            self.status_notice.emit(str(exc))
            self.setFocus(Qt.FocusReason.OtherFocusReason)
            self.update()
            return
        self.editing_finished.emit(True)
        self.setFocus(Qt.FocusReason.OtherFocusReason)
        self._advance_after_commit(dr, dc)
        self._emit_nav_mode()
        self.update()

    def commit_array_edit(self, text: str) -> None:
        """Excel's ``Ctrl+Shift+Enter``: one formula for all selected cells."""
        text = without_array_braces(text)
        if not text.startswith("="):
            self.commit_batch_edit(text)
            return
        was_editing = self._editing_active and self._edit_cell is not None
        row, col = self._edit_cell if was_editing else self.active_cell()
        r0, c0, r1, c1 = self.selection_range()
        block = self._bridge.array_block(row, col)
        if block is not None and block[0] <= r0 and block[1] <= c0 and r1 <= block[2] and c1 <= block[3]:
            r0, c0, r1, c1 = block
        elif not (r0 <= row <= r1 and c0 <= col <= c1):
            r0, c0, r1, c1 = row, col, row, col
        self.cancel_clipboard_marquee()
        self._active_formula_text = None
        self.editor._dismiss_popups()
        self.editor._point_ref_span = None
        self._point_anchor_valid = False
        self._editing_active = False
        self._edit_cell = None
        self.editor.hide()
        raw = formula_from_user(text)
        if self._bridge.get_r1c1_mode():
            raw = r1c1_formula_to_a1_py(raw, row, col)
        done = self._check_range_editable(r0, c0, r1, c1)
        if done:
            try:
                self._bridge.set_array_formula(r0, c0, r1, c1, raw)
            except ValueError as exc:
                done = False
                self.status_notice.emit(str(exc))
        self.editing_finished.emit(done)
        self.setFocus(Qt.FocusReason.OtherFocusReason)
        self._emit_nav_mode()
        self.update()

    def commit_batch_edit(self, text: str) -> None:
        """Implement Excel ``Ctrl+Enter``: fill all cells in current selection without moving cursor."""
        self.cancel_clipboard_marquee()
        self._active_formula_text = None
        self.editor._dismiss_popups()
        self.editor._point_ref_span = None
        self._point_anchor_valid = False
        was_editing = self._editing_active
        ar, ac = (
            self._edit_cell
            if (was_editing and self._edit_cell is not None)
            else (self.editor.editing_coord() if was_editing else self.active_cell())
        )
        self._editing_active = False
        self._edit_cell = None
        self.editor.hide()

        ranges = list(self._bridge.selection_ranges())
        if not ranges:
            r0, c0, r1, c1 = self.selection_range()
            ranges = [(r0, c0, r1, c1)]

        total_cells = sum((max(r0, r1) - min(r0, r1) + 1) * (max(c0, c1) - min(c0, c1) + 1) for r0, c0, r1, c1 in ranges)
        if total_cells > 100_000:
            self.editing_finished.emit(False)
            self.status_notice.emit("Selection is too large for Ctrl+Enter fill.")
            self.setFocus(Qt.FocusReason.OtherFocusReason)
            self.update()
            return

        merges = list(self._bridge.merged_ranges())
        targets: list[tuple[int, int]] = []
        seen: set[tuple[int, int]] = set()
        for rng in ranges:
            nr0, nr1 = min(rng[0], rng[2]), max(rng[0], rng[2])
            nc0, nc1 = min(rng[1], rng[3]), max(rng[1], rng[3])
            if not self._check_range_editable(nr0, nc0, nr1, nc1):
                self.editing_finished.emit(False)
                self.setFocus(Qt.FocusReason.OtherFocusReason)
                self.update()
                return
            for mr0, mc0, mr1, mc1 in merges:
                if not (mr1 < nr0 or mr0 > nr1 or mc1 < nc0 or mc0 > nc1):
                    if not (nr0 <= mr0 and mr1 <= nr1 and nc0 <= mc0 and mc1 <= nc1):
                        self.editing_finished.emit(False)
                        self.status_notice.emit("Cannot change part of a merged cell.")
                        self.setFocus(Qt.FocusReason.OtherFocusReason)
                        self.update()
                        return
            for rr in range(nr0, nr1 + 1):
                if (nr0, nc0) != (nr1, nc1) and self._bridge.is_row_filter_hidden(rr):
                    continue
                for cc in range(nc0, nc1 + 1):
                    m = self._bridge.merge_containing(rr, cc)
                    if m is not None and (rr, cc) != (m[0], m[1]):
                        continue
                    if (rr, cc) not in seen:
                        seen.add((rr, cc))
                        targets.append((rr, cc))

        if not targets:
            self.editing_finished.emit(False)
            self.setFocus(Qt.FocusReason.OtherFocusReason)
            return

        if not self._validate_before_commit(ar, ac, text):
            self.editing_finished.emit(False)
            self.setFocus(Qt.FocusReason.OtherFocusReason)
            self.update()
            return

        is_formula = text.startswith("=")
        if is_formula:
            text = formula_from_user(text)
        if is_formula and self._bridge.get_r1c1_mode():
            edits = [
                (rr, cc, r1c1_formula_to_a1_py(text, rr, cc))
                for rr, cc in targets
            ]
        else:
            edits = [
                (rr, cc, core_shift_formula(text, rr - ar, cc - ac) if is_formula else text)
                for rr, cc in targets
            ]
        try:
            with self._bridge.undo_group("Batch Entry"):
                if is_formula:
                    self._bridge.set_range_inputs(edits)
                else:
                    self._bridge.enter_user_texts(edits)
                if "\n" in text and not is_formula:
                    prot = self._bridge.get_protection_status()
                    protected = bool(prot.get("sheet_protected", False))
                    sp = prot.get("sheet_protection") or {}
                    can_fmt_cells = (not protected) or bool(sp.get("allow_format_cells", False))
                    can_fmt_rows = (not protected) or bool(sp.get("allow_format_rows", False))
                    if can_fmt_cells:
                        self._bridge.apply_style_ranges(
                            coalesce_coords_to_ranges(targets, exact_threshold=0),
                            {"alignment": {"wrap_text": True}},
                        )
                    if can_fmt_rows:
                        for ur in sorted({rr for rr, _cc in targets}):
                            self.autofit_row(ur)
        except ValueError as exc:
            self.editing_finished.emit(False)
            self.status_notice.emit(str(exc))
            self.setFocus(Qt.FocusReason.OtherFocusReason)
            self.update()
            return

        self.editing_finished.emit(True)
        self.setFocus(Qt.FocusReason.OtherFocusReason)
        self._emit_nav_mode()
        self.update()

    def _on_editor_batch_commit(self, text: str) -> None:
        self.commit_batch_edit(text)

    def _on_editor_cancel(self) -> None:
        self.cancel_edit()

    # ---- Qt events ----

    def focusNextPrevChild(self, next_child: bool) -> bool:
        return False

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._layout_scrollbars()
        if self._editing_active:
            self._position_editor()

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        try:
            painter.setRenderHint(QPainter.RenderHint.Antialiasing, False)
            (
                frozen_rows,
                scroll_rows,
                frozen_cols,
                scroll_cols,
                rh_w,
                ch_h,
                frozen_h,
                frozen_w,
                vp,
            ) = self._pane_geometry()

            painter.fillRect(self.rect(), QColor(_ui_theme.HEADER_BG_COLOR))
            painter.setClipRect(vp)
            painter.fillRect(vp, QColor(_ui_theme.GRID_BG_COLOR))

            all_rows = frozen_rows + scroll_rows
            all_cols = frozen_cols + scroll_cols
            if not all_rows or not all_cols:
                return

            merges = self._bridge.merged_ranges()
            default_sid, _, _ = self._bridge.get_axis_styles()
            pr, pc, is_split = self._effective_panes()
            fr, fc = (0, 0) if is_split else (pr, pc)
            sr, sc = (pr, pc) if is_split else (0, 0)
            grid_left, grid_right, _rh_x = self._grid_bounds(vp, rh_w, ch_h)
            gap_y = 4.0 if (is_split and sr > 0 and frozen_rows) else 0.0
            gap_x = 4.0 if (is_split and sc > 0 and frozen_cols) else 0.0

            scroll_y0 = float(ch_h) + frozen_h + gap_y
            if self._right_to_left:
                frozen_x0 = grid_right - frozen_w
                scroll_x0 = grid_left
                scroll_w_avail = max(0.0, frozen_x0 - gap_x - grid_left)
                quadrants: list[
                    tuple[list[tuple[int, float, float]], list[tuple[int, float, float]], QRectF]
                ] = [
                    (frozen_rows, frozen_cols, QRectF(frozen_x0, float(ch_h), frozen_w, frozen_h)),
                    (frozen_rows, scroll_cols, QRectF(scroll_x0, float(ch_h), scroll_w_avail, frozen_h)),
                    (scroll_rows, frozen_cols, QRectF(frozen_x0, scroll_y0, frozen_w, max(0.0, vp.height() - scroll_y0))),
                    (scroll_rows, scroll_cols, QRectF(scroll_x0, scroll_y0, scroll_w_avail, max(0.0, vp.height() - scroll_y0))),
                ]
            else:
                scroll_x0 = grid_left + frozen_w + gap_x
                quadrants = [
                    (frozen_rows, frozen_cols, QRectF(grid_left, float(ch_h), frozen_w, frozen_h)),
                    (frozen_rows, scroll_cols, QRectF(scroll_x0, float(ch_h), max(0.0, grid_right - scroll_x0), frozen_h)),
                    (scroll_rows, frozen_cols, QRectF(grid_left, scroll_y0, frozen_w, max(0.0, vp.height() - scroll_y0))),
                    (scroll_rows, scroll_cols, QRectF(scroll_x0, scroll_y0, max(0.0, grid_right - scroll_x0), max(0.0, vp.height() - scroll_y0))),
                ]

            ar, ac = self.active_cell()
            spill_origin = self._bridge.get_spill_origin(ar, ac)
            spill_bounds = (
                self._bridge.get_spill_bounds(spill_origin[0], spill_origin[1])
                if spill_origin is not None
                else None
            )
            show_formulas = self._bridge.show_formulas
            explicit_links = {
                (int(hl["row"]), int(hl["col"])) for hl in self._bridge.list_cell_hyperlinks()
            }
            formula_refs = self.active_formula_highlights()

            for q_rows, q_cols, q_clip in quadrants:
                clipped = q_clip.intersected(QRectF(vp))
                if not q_rows or not q_cols or clipped.isEmpty():
                    continue
                self._paint_quadrant(
                    painter,
                    q_rows,
                    q_cols,
                    clipped,
                    merges,
                    default_sid,
                    spill_bounds=spill_bounds,
                    show_formulas=show_formulas,
                    explicit_links=explicit_links,
                    formula_refs=formula_refs,
                )

            self._paint_auditing_arrows(
                painter,
                frozen_rows,
                scroll_rows,
                frozen_cols,
                scroll_cols,
                rh_w,
                ch_h,
                frozen_h,
                frozen_w,
                vp,
            )

            dv_btn = self.dv_dropdown_button_rect()
            err_badge = self.error_badge_rect()
            if dv_btn is not None or err_badge is not None:
                painter.save()
                painter.setClipRect(
                    QRectF(
                        grid_left,
                        float(ch_h),
                        max(1.0, grid_right - grid_left),
                        max(1.0, float(vp.height() - ch_h)),
                    )
                )
                if dv_btn is not None:
                    self._paint_dv_dropdown_button(painter, dv_btn)
                if err_badge is not None:
                    self._paint_error_badge(painter, err_badge)
                painter.restore()

            self._paint_view_mode_overlay(
                painter, all_rows, all_cols, rh_w, ch_h, vp, layer="underlay"
            )

            self._paint_floating_layer(painter, rh_w, ch_h, vp)
            self._paint_ink_overlay(painter, rh_w, ch_h, vp)
            self._paint_remote_peers(painter, all_rows, all_cols, rh_w, ch_h, vp)

            self._paint_view_mode_overlay(
                painter, all_rows, all_cols, rh_w, ch_h, vp, layer="badge"
            )

            if self._show_headings:
                self._paint_headers(painter, all_rows, all_cols, rh_w, ch_h, vp)

            self._paint_input_message_callout(painter, all_rows, all_cols, vp)
            self._paint_comment_callouts(painter, all_rows, all_cols, vp)

            # Freeze divider lines or interactive 4-quadrant split pane divider bars
            painter.setClipRect(vp)
            if is_split:
                divs = self.split_divider_rects()
                for dkey in ("h", "v"):
                    drect = divs.get(dkey)
                    if drect is None:
                        continue
                    draw_d = drect.adjusted(0.0, 1.0, 0.0, -1.0) if dkey == "h" else drect.adjusted(1.0, 0.0, -1.0, 0.0)
                    painter.fillRect(draw_d, QColor("#E2E8F0"))
                    painter.setPen(QPen(QColor("#94A3B8"), 1.0))
                    painter.drawRect(draw_d)
            else:
                if fr > 0 and frozen_rows:
                    y_line = float(ch_h) + frozen_h
                    painter.setPen(QPen(QColor(_FREEZE_DIVIDER_COLOR), 1.5))
                    painter.drawLine(QPointF(0.0, y_line), QPointF(float(vp.width()), y_line))
                if fc > 0 and frozen_cols:
                    x_line = (grid_right - frozen_w) if self._right_to_left else (grid_left + frozen_w)
                    painter.setPen(QPen(QColor(_FREEZE_DIVIDER_COLOR), 1.5))
                    painter.drawLine(QPointF(x_line, 0.0), QPointF(x_line, float(vp.height())))

            painter.setClipping(False)
            sb = self._scrollbar_extent()
            corner = QRect(vp.width(), vp.height(), sb, sb)
            painter.fillRect(corner, QColor(_ui_theme.HEADER_BG_COLOR))
            painter.setPen(QPen(QColor(_ui_theme.HEADER_BORDER_COLOR), 1.0))
            painter.drawLine(corner.left(), corner.top(), corner.right(), corner.top())
            painter.drawLine(corner.left(), corner.top(), corner.left(), corner.bottom())
        finally:
            if painter.isActive():
                painter.end()

    def _paint_cf_background(
        self,
        painter: QPainter,
        rect: QRectF,
        cf_vis: dict[str, Any] | None,
    ) -> None:
        if cf_vis is None:
            return
        cs_rgb = cf_vis.get("color_scale_rgb")
        if cs_rgb is not None:
            painter.fillRect(rect, _rgb_qcolor(int(cs_rgb)))
        dxf_fg = cf_vis.get("fill_fg_rgb")
        if dxf_fg is not None:
            painter.fillRect(rect, _rgb_qcolor(int(dxf_fg)))
        dbar = cf_vis.get("data_bar")
        if dbar is not None:
            self._paint_data_bar(painter, rect, dbar)

    def _resolve_cell_text_appearance(
        self,
        painter: QPainter,
        rect: QRectF,
        style: dict[str, Any],
        color_rgb: int | None,
        cf_vis: dict[str, Any] | None,
        tv: dict[str, Any] | None,
    ) -> tuple[bool, dict[str, Any], int | None, QRectF]:
        draw_text = True
        eff_style = style
        eff_color = color_rgb
        text_rect = rect
        if cf_vis is not None:
            if cf_vis.get("show_value") is False:
                draw_text = False
            if cf_vis.get("font_color_rgb") is not None:
                eff_color = int(cf_vis["font_color_rgb"])
            if any(
                cf_vis.get(k) is not None
                for k in ("font_bold", "font_italic", "font_underline", "font_strikethrough")
            ):
                eff_font = dict(style["font"])
                if cf_vis.get("font_bold") is not None:
                    eff_font["bold"] = bool(cf_vis["font_bold"])
                if cf_vis.get("font_italic") is not None:
                    eff_font["italic"] = bool(cf_vis["font_italic"])
                if cf_vis.get("font_underline") is not None:
                    eff_font["underline"] = cf_vis["font_underline"]
                if cf_vis.get("font_strikethrough") is not None:
                    eff_font["strikethrough"] = bool(cf_vis["font_strikethrough"])
                eff_style = {**style, "font": eff_font}
            ic = cf_vis.get("icon_set")
            if ic is not None:
                ic_size = min(13.0, max(8.0, rect.height() - 4.0))
                self._paint_icon_set(
                    painter,
                    QRectF(rect.x() + 2.0, rect.y() + (rect.height() - ic_size) * 0.5, ic_size, ic_size),
                    ic,
                )
                text_rect = QRectF(
                    rect.x() + ic_size + 2.0,
                    rect.y(),
                    max(1.0, rect.width() - ic_size - 2.0),
                    rect.height(),
                )
        if tv is not None:
            if eff_color is None and tv.get("font_color_rgb") is not None:
                eff_color = int(tv["font_color_rgb"])
            if tv.get("bold") and eff_style is style and not style["font"].get("bold"):
                eff_font = {**style["font"], "bold": True}
                eff_style = {**style, "font": eff_font}
        if (
            get_palette().is_dark
            and not (eff_color or 0) & 0xFFFFFF
            and (
                cf_vis is None
                or (cf_vis.get("fill_fg_rgb") is None and cf_vis.get("color_scale_rgb") is None)
            )
            and (tv is None or tv.get("fill_rgb") is None)
            and str(style.get("fill", {}).get("pattern", "none")).lower() == "none"
        ):
            # Automatic (black) text on the dark sheet background.
            eff_color = int(get_palette().cell_text.lstrip("#"), 16)
        return draw_text, eff_style, eff_color, text_rect

    @staticmethod
    def _paint_invalid_circle(painter: QPainter, rect: QRectF) -> None:
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setPen(QPen(QColor("#C42B1C"), 1.6))
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.drawEllipse(
            QRectF(
                rect.x() + 1.5,
                rect.y() + 1.5,
                max(4.0, rect.width() - 3.0),
                max(4.0, rect.height() - 3.0),
            )
        )
        painter.restore()

    @staticmethod
    def _apply_hyperlink_visual(
        style: dict[str, Any], eff_color: int | None, is_hyperlink: bool
    ) -> tuple[dict[str, Any], int | None]:
        if not is_hyperlink:
            return style, eff_color
        if eff_color is None and style["font"].get("color_rgb") is None:
            eff_color = _HYPERLINK_BLUE_RGB
        if style["font"].get("underline", "none") == "none":
            style = {**style, "font": {**style["font"], "underline": "single"}}
        return style, eff_color

    def _paint_quadrant(
        self,
        painter: QPainter,
        q_rows: list[tuple[int, float, float]],
        q_cols: list[tuple[int, float, float]],
        q_clip: QRectF,
        merges: list[tuple[int, int, int, int]],
        default_sid: int,
        *,
        spill_bounds: tuple[int, int, int, int] | None = None,
        show_formulas: bool = False,
        explicit_links: set[tuple[int, int]] | None = None,
        formula_refs: list[tuple[tuple[int, int, int, int], int]] | None = None,
    ) -> None:
        vr0, vr1 = q_rows[0][0], q_rows[-1][0]
        vc0, vc1 = q_cols[0][0], q_cols[-1][0]
        row_map = {r: (y, h) for r, y, h in q_rows}
        col_map = {c: (x, w) for c, x, w in q_cols}

        grid_left = max(q_clip.left(), min(c[1] for c in q_cols))
        grid_right = min(q_clip.right(), max(c[1] + c[2] for c in q_cols))
        grid_bottom = min(q_clip.bottom(), q_rows[-1][1] + q_rows[-1][2])
        hover_patch = self._hover_style_preview
        hover_ranges = self._bridge.selection_ranges() if hover_patch else []

        styled_entries = self._bridge.iter_shown_cells(vr0, vc0, vr1, vc1)
        rich_runs = self._bridge.rich_text_runs(vr0, vc0, vr1, vc1)
        styled_map = {
            (r, c): (disp, num_val, sid, color_rgb, kind)
            for r, c, disp, num_val, sid, color_rgb, kind in styled_entries
        }
        row_styles = dict(self._bridge.iter_row_styles(vr0, vr1))
        col_styles = dict(self._bridge.iter_col_styles(vc0, vc1))
        default_overrides = set(self._bridge.iter_default_style_overrides(vr0, vc0, vr1, vc1))
        cf_map = self._bridge.evaluate_cf_viewport(vr0, vc0, vr1, vc1)
        vis_tables = [
            t
            for t in self._bridge.list_tables()
            if not (t["range"][2] < vr0 or t["range"][0] > vr1 or t["range"][3] < vc0 or t["range"][1] > vc1)
        ]
        table_visuals: dict[tuple[int, int], dict[str, Any]] = {}
        if vis_tables:
            for r, _, _ in q_rows:
                for c, _, _ in q_cols:
                    for t in vis_tables:
                        tr0, tc0, tr1, tc1 = t["range"]
                        if tr0 <= r <= tr1 and tc0 <= c <= tc1:
                            tv = self._bridge.get_table_cell_visual(r, c)
                            if tv is not None:
                                table_visuals[(r, c)] = tv
                            break
        filter_headers = self._filter_header_cells()
        pivot_expand_map = self._pivot_expand_button_map()
        beside_buttons = {
            (r, c)
            for c, runs in self._pivot_button_room().items()
            if vc0 <= c <= vc1
            for a, b in runs
            for r in range(max(a, vr0), min(b, vr1) + 1)
        }
        invalid_set = set(self._bridge.find_invalid_cells()) if self._bridge.circle_invalid_data else set()
        if explicit_links is None:
            explicit_links = {
                (int(hl["row"]), int(hl["col"])) for hl in self._bridge.list_cell_hyperlinks()
            }
        dynamic_links = (
            set()
            if show_formulas
            else set(self._bridge.list_viewport_dynamic_hyperlinks(vr0, vc0, vr1, vc1))
        )
        hyperlink_coords = explicit_links | dynamic_links
        merge_cf_extra: dict[tuple[int, int], dict[str, Any] | None] = {}

        def cf_for_cell(r: int, c: int) -> dict[str, Any] | None:
            if (r, c) in cf_map:
                return cf_map[(r, c)]
            if r < vr0 or c < vc0:
                if (r, c) not in merge_cf_extra:
                    extra = self._bridge.evaluate_cf_viewport(r, c, r, c)
                    merge_cf_extra[(r, c)] = extra.get((r, c))
                return merge_cf_extra[(r, c)]
            return None

        def eff_style_id(r: int, c: int) -> int:
            entry = styled_map.get((r, c))
            if entry is not None:
                return entry[2]
            if (r, c) in default_overrides:
                return 0
            rs = row_styles.get(r)
            if rs is not None:
                return rs
            cs = col_styles.get(c)
            if cs is not None:
                return cs
            return default_sid

        def is_hover_target(r: int, c: int) -> bool:
            return bool(hover_ranges) and any(
                hr0 <= r <= hr1 and hc0 <= c <= hc1 for hr0, hc0, hr1, hc1 in hover_ranges
            )

        def maybe_hover_style(r: int, c: int, base_style: dict[str, Any]) -> dict[str, Any]:
            if hover_patch and is_hover_target(r, c):
                return merge_hover_style_preview(base_style, hover_patch)
            return base_style

        def maybe_hover_color(r: int, c: int, base_color: int | None) -> int | None:
            if hover_patch and is_hover_target(r, c):
                fnt = hover_patch.get("font")
                if isinstance(fnt, dict) and "color_rgb" in fnt:
                    return fnt.get("color_rgb")
            return base_color

        vis_merges: list[tuple[int, int, int, int]] = []
        merged_cell_anchors: dict[tuple[int, int], tuple[int, int, int, int]] = {}
        for mr0, mc0, mr1, mc1 in merges:
            if mr1 < vr0 or mr0 > vr1 or mc1 < vc0 or mc0 > vc1:
                continue
            vis_merges.append((mr0, mc0, mr1, mc1))
            for r in range(max(mr0, vr0), min(mr1, vr1) + 1):
                for c in range(max(mc0, vc0), min(mc1, vc1) + 1):
                    merged_cell_anchors[(r, c)] = (mr0, mc0, mr1, mc1)

        def span_rect(mr0: int, mc0: int, mr1: int, mc1: int) -> QRectF:
            return self._compute_quadrant_span_rect(
                q_rows, q_cols, row_map, col_map, mr0, mc0, mr1, mc1
            )

        painter.save()
        painter.setClipRect(q_clip)

        # 1. Gridlines
        if self._show_gridlines:
            painter.setPen(QPen(QColor(_ui_theme.GRID_LINE_COLOR), 1.0))
            for _, y, h in q_rows:
                yb = int(round(y + h))
                painter.drawLine(int(round(grid_left)), yb, int(round(grid_right)), yb)
            for _, x, w in q_cols:
                xr = int(round(x)) if self._right_to_left else int(round(x + w))
                painter.drawLine(xr, int(round(q_clip.top())), xr, int(round(grid_bottom)))

        # 2. Unmerged cell fills (style fill -> Table style fill -> CF ColorScale / DXF fill -> DataBar)
        for r, y, h in q_rows:
            for c, x, w in q_cols:
                if (r, c) in merged_cell_anchors:
                    continue
                cell_rect = QRectF(x, y, w, h)
                sid = eff_style_id(r, c)
                has_explicit_fill = False
                eff_st = maybe_hover_style(r, c, self._get_style(sid)) if (hover_patch or sid != 0) else None
                if eff_st is not None:
                    fill = eff_st["fill"]
                    if fill["pattern"] != "none":
                        self._paint_fill_rect(painter, cell_rect, fill)
                        has_explicit_fill = True
                if not has_explicit_fill:
                    tv = table_visuals.get((r, c))
                    if tv is not None and tv.get("fill_rgb") is not None:
                        painter.fillRect(cell_rect, _rgb_qcolor(int(tv["fill_rgb"])))
                self._paint_cf_background(painter, cell_rect, cf_map.get((r, c)))

        # 3. Merged span fills & internal gridline suppression
        for mr0, mc0, mr1, mc1 in vis_merges:
            mrect = span_rect(mr0, mc0, mr1, mc1)
            anchor_entry = styled_map.get((mr0, mc0))
            anchor_style = (
                self._get_style(anchor_entry[2])
                if anchor_entry is not None
                else self._bridge.get_cell_style(mr0, mc0)
            )
            anchor_style = maybe_hover_style(mr0, mc0, anchor_style)
            fill = anchor_style["fill"]
            if fill["pattern"] != "none":
                self._paint_fill_rect(painter, mrect, fill)
            else:
                painter.fillRect(mrect.adjusted(0.5, 0.5, -0.5, -0.5), QColor(_ui_theme.GRID_BG_COLOR))
                tv = table_visuals.get((mr0, mc0))
                if tv is not None and tv.get("fill_rgb") is not None:
                    painter.fillRect(mrect, _rgb_qcolor(int(tv["fill_rgb"])))
            self._paint_cf_background(painter, mrect, cf_for_cell(mr0, mc0))

        # 4. Selection tints (subtract active cell / active merge so colored fill isn't washed out)
        self._paint_quadrant_selection_fills(painter, q_rows, q_cols, row_map, col_map, span_rect)

        # 4b. In-cell Sparklines (Line / Column / Win-Loss)
        spark_map = self._bridge.evaluate_sparkline_viewport(vr0, vc0, vr1, vc1)
        if spark_map:
            for (sr, sc), s_vis in spark_map.items():
                if sr in row_map and sc in col_map and (sr, sc) not in merged_cell_anchors:
                    ry, rh = row_map[sr]
                    cx, cw = col_map[sc]
                    self._paint_sparkline_cell(painter, QRectF(cx, ry, cw, rh), s_vis)

        image_map = (
            {}
            if show_formulas
            else self._bridge.evaluate_cell_images_viewport(vr0, vc0, vr1, vc1)
        )
        rendered_image_cells: set[tuple[int, int]] = set()
        if image_map:
            for (ir, ic), img_vis in image_map.items():
                if ir in row_map and ic in col_map and (ir, ic) not in merged_cell_anchors:
                    qimg = self._resolve_cell_qimage(img_vis.get("bytes"))
                    if qimg is not None:
                        iy, ih = row_map[ir]
                        ix, iw = col_map[ic]
                        if paint_cell_image_in_rect(
                            painter,
                            QRectF(ix, iy, iw, ih),
                            qimg,
                            sizing=int(img_vis.get("sizing", 0)),
                            custom_width=img_vis.get("width"),
                            custom_height=img_vis.get("height"),
                            scale=float(self._zoom),
                        ):
                            rendered_image_cells.add((ir, ic))

        # 5. Text rendering (unmerged populated cells + merged anchors)
        for (r, c), (display, _num_val, sid, color_rgb, value_kind) in styled_map.items():
            if (
                (r, c) in merged_cell_anchors
                or (r, c) in rendered_image_cells
                or r not in row_map
                or c not in col_map
            ):
                continue
            style = maybe_hover_style(r, c, self._get_style(sid))
            eff_display = display
            eff_color = maybe_hover_color(r, c, color_rgb)
            eff_kind = value_kind
            force_left = False
            if show_formulas:
                if self._bridge.is_cell_formula_hidden(r, c):
                    eff_display = ""
                else:
                    formula = self._bridge.get_cell_formula(r, c)
                    if formula is not None:
                        eff_display = (
                            self._bridge.get_cell_raw_r1c1(r, c)
                            if self._bridge.get_r1c1_mode()
                            else formula
                        )
                        eff_color = style["font"].get("color_rgb")
                        eff_kind = "text"
                        force_left = True
                    else:
                        origin = self._bridge.get_spill_origin(r, c)
                        if origin is not None and origin != (r, c):
                            eff_display = ""
                        else:
                            eff_display = self._bridge.get_cell_display_raw(r, c)
                        eff_color = style["font"].get("color_rgb")
            if not eff_display:
                continue
            style, eff_color = self._apply_hyperlink_visual(
                style,
                eff_color,
                not show_formulas and (r, c) in hyperlink_coords and value_kind != "error",
            )
            y, h = row_map[r]
            x, w = col_map[c]
            cell_box = QRectF(x, y, w, h)
            if (r, c) in filter_headers:
                drop_sz = min(14.0, max(10.0, h - 4.0))
                cell_box = QRectF(x, y, max(4.0, w - max(0.0, drop_sz - 1.0)), h)
            if (r, c) in beside_buttons:
                room = min(min(11.0, max(8.0, h - 6.0)) + 2.0, max(0.0, w - 4.0))
                cell_box = (
                    cell_box.adjusted(0.0, 0.0, -room, 0.0)
                    if self._right_to_left
                    else cell_box.adjusted(room, 0.0, 0.0, 0.0)
                )
            draw_text, eff_style, eff_color, text_rect = self._resolve_cell_text_appearance(
                painter,
                cell_box,
                style,
                eff_color,
                cf_map.get((r, c)),
                table_visuals.get((r, c)),
            )
            if draw_text:
                self._paint_cell_text(
                    painter,
                    text_rect,
                    q_clip,
                    eff_display,
                    eff_style,
                    eff_color,
                    eff_kind,
                    force_left=force_left,
                    runs=rich_runs.get((r, c)),
                )

        for mr0, mc0, mr1, mc1 in vis_merges:
            anchor_entry = styled_map.get((mr0, mc0))
            if anchor_entry is None:
                entries = self._bridge.iter_shown_cells(mr0, mc0, mr0, mc0)
                if not entries:
                    continue
                _, _, display, _num_val, sid, color_rgb, value_kind = entries[0]
            else:
                display, _num_val, sid, color_rgb, value_kind = anchor_entry
            style = maybe_hover_style(mr0, mc0, self._get_style(sid))
            eff_display = display
            eff_color = maybe_hover_color(mr0, mc0, color_rgb)
            eff_kind = value_kind
            force_left = False
            if show_formulas:
                if self._bridge.is_cell_formula_hidden(mr0, mc0):
                    eff_display = ""
                else:
                    formula = self._bridge.get_cell_formula(mr0, mc0)
                    if formula is not None:
                        eff_display = (
                            self._bridge.get_cell_raw_r1c1(mr0, mc0)
                            if self._bridge.get_r1c1_mode()
                            else formula
                        )
                        eff_color = style["font"].get("color_rgb")
                        eff_kind = "text"
                        force_left = True
                    else:
                        origin = self._bridge.get_spill_origin(mr0, mc0)
                        if origin is not None and origin != (mr0, mc0):
                            eff_display = ""
                        else:
                            eff_display = self._bridge.get_cell_display_raw(mr0, mc0)
                        eff_color = style["font"].get("color_rgb")
            if (mr0, mc0) in image_map and not show_formulas:
                img_vis = image_map[(mr0, mc0)]
                qimg = self._resolve_cell_qimage(img_vis.get("bytes"))
                if qimg is not None:
                    mrect = span_rect(mr0, mc0, mr1, mc1)
                    if paint_cell_image_in_rect(
                        painter,
                        mrect,
                        qimg,
                        sizing=int(img_vis.get("sizing", 0)),
                        custom_width=img_vis.get("width"),
                        custom_height=img_vis.get("height"),
                        scale=float(self._zoom),
                    ):
                        rendered_image_cells.add((mr0, mc0))
            if eff_display and (mr0, mc0) not in rendered_image_cells:
                is_hl = not show_formulas and value_kind != "error" and (
                    (mr0, mc0) in hyperlink_coords
                    or (
                        (mr0 < vr0 or mc0 < vc0)
                        and self._bridge.get_cell_hyperlink(mr0, mc0) is not None
                    )
                )
                style, eff_color = self._apply_hyperlink_visual(style, eff_color, is_hl)
                mrect = span_rect(mr0, mc0, mr1, mc1)
                draw_text, eff_style, eff_color, text_rect = self._resolve_cell_text_appearance(
                    painter,
                    mrect,
                    style,
                    eff_color,
                    cf_for_cell(mr0, mc0),
                    table_visuals.get((mr0, mc0)),
                )
                if draw_text:
                    self._paint_cell_text(
                        painter,
                        text_rect,
                        q_clip,
                        eff_display,
                        eff_style,
                        eff_color,
                        eff_kind,
                        force_left=force_left,
                        runs=rich_runs.get((mr0, mc0))
                        or (
                            self._bridge.rich_text_runs(mr0, mc0, mr0, mc0).get((mr0, mc0))
                            if mr0 < vr0 or mc0 < vc0
                            else None
                        ),
                    )

        # 6. Cell & merged borders
        for r, y, h in q_rows:
            for c, x, w in q_cols:
                if (r, c) in merged_cell_anchors:
                    continue
                sid = eff_style_id(r, c)
                if hover_patch or sid != 0:
                    eff_b_st = maybe_hover_style(r, c, self._get_style(sid))
                    if hover_patch or sid != 0:
                        self._paint_cell_borders(painter, QRectF(x, y, w, h), eff_b_st["borders"])
                cf_vis = cf_map.get((r, c))
                if cf_vis is not None and cf_vis.get("borders") is not None:
                    self._paint_dxf_borders(painter, QRectF(x, y, w, h), cf_vis["borders"])
                tv = table_visuals.get((r, c))
                if tv is not None:
                    if tv.get("border_top_rgb") is not None:
                        painter.setPen(QPen(_rgb_qcolor(int(tv["border_top_rgb"])), 1.0))
                        painter.drawLine(QPointF(x, y + 0.5), QPointF(x + w, y + 0.5))
                    if tv.get("border_bottom_double"):
                        b_col = _rgb_qcolor(int(tv.get("border_bottom_rgb") or 0x1F1F1F))
                        painter.setPen(QPen(b_col, 1.0))
                        painter.drawLine(QPointF(x, y + h - 2.5), QPointF(x + w, y + h - 2.5))
                        painter.drawLine(QPointF(x, y + h - 0.5), QPointF(x + w, y + h - 0.5))
                    elif tv.get("border_bottom_rgb") is not None:
                        painter.setPen(QPen(_rgb_qcolor(int(tv["border_bottom_rgb"])), 1.0))
                        painter.drawLine(QPointF(x, y + h - 0.5), QPointF(x + w, y + h - 0.5))
                if (r, c) in filter_headers:
                    has_active, _, _ = filter_headers[(r, c)]
                    self._paint_filter_dropdown_button(painter, QRectF(x, y, w, h), active=has_active)
                if (r, c) in pivot_expand_map:
                    self._paint_pivot_expand_button(
                        painter,
                        QRectF(x, y, w, h),
                        collapsed=bool(pivot_expand_map[(r, c)].get("collapsed", False)),
                    )
                if (r, c) in invalid_set:
                    self._paint_invalid_circle(painter, QRectF(x, y, w, h))

        for mr0, mc0, mr1, mc1 in vis_merges:
            mrect = span_rect(mr0, mc0, mr1, mc1)
            tl_style = maybe_hover_style(mr0, mc0, self._bridge.get_cell_style(mr0, mc0))
            br_style = tl_style if (mr0, mc0) == (mr1, mc1) else maybe_hover_style(
                mr1, mc1, self._bridge.get_cell_style(mr1, mc1)
            )
            tl_b = tl_style["borders"]
            br_b = br_style["borders"]
            combined_borders = {
                "left": tl_b["left"],
                "top": tl_b["top"],
                "right": br_b["right"] if br_b["right"]["line_style"] != "none" else tl_b["right"],
                "bottom": br_b["bottom"] if br_b["bottom"]["line_style"] != "none" else tl_b["bottom"],
                "diagonal_down": tl_b["diagonal_down"],
                "diagonal_up": tl_b["diagonal_up"],
            }
            self._paint_cell_borders(painter, mrect, combined_borders)
            cf_mvis = cf_for_cell(mr0, mc0)
            if cf_mvis is not None and cf_mvis.get("borders") is not None:
                self._paint_dxf_borders(painter, mrect, cf_mvis["borders"])
            if (mr0, mc0) in invalid_set:
                self._paint_invalid_circle(painter, mrect)

        # 6b. Comment top-right indicators (purple for threaded comments, red for legacy notes)
        for tc in self._bridge.list_threaded_comments(sheet=self._bridge.active_sheet()):
            cr, cc = int(tc["row"]), int(tc["col"])
            if cr in row_map and cc in col_map:
                ry, _rh = row_map[cr]
                cx, cw = col_map[cc]
                tri = QPolygonF(
                    [
                        QPointF(cx + cw - 7.0, ry),
                        QPointF(cx + cw, ry),
                        QPointF(cx + cw, ry + 7.0),
                    ]
                )
                painter.setPen(Qt.PenStyle.NoPen)
                painter.setBrush(QColor("#107C10" if tc.get("done") else "#742774"))
                painter.drawPolygon(tri)
                painter.setBrush(Qt.BrushStyle.NoBrush)

        for cm in self._bridge.list_comments():
            cr, cc = int(cm["row"]), int(cm["col"])
            if cr in row_map and cc in col_map:
                ry, _rh = row_map[cr]
                cx, cw = col_map[cc]
                tri = QPolygonF(
                    [
                        QPointF(cx + cw - 7.0, ry),
                        QPointF(cx + cw, ry),
                        QPointF(cx + cw, ry + 7.0),
                    ]
                )
                painter.setPen(Qt.PenStyle.NoPen)
                painter.setBrush(QColor("#C00000"))
                painter.drawPolygon(tri)
                painter.setBrush(Qt.BrushStyle.NoBrush)

        if not show_formulas:
            ignored_set = self._ignored_errors_for_sheet()
            for (er, ec), (disp, _num, _sid, _crgb, vkind) in styled_map.items():
                if vkind != "error" or not disp.startswith("#") or (er, ec) in ignored_set:
                    continue
                if er not in row_map or ec not in col_map:
                    continue
                if (er, ec) in merged_cell_anchors and not any(
                    mr0 == er and mc0 == ec for mr0, mc0, _mr1, _mc1 in vis_merges
                ):
                    continue
                if self._bridge.get_cell_formula(er, ec) is None:
                    continue
                ry, _rh = row_map[er]
                cx, _cw = col_map[ec]
                etri = QPolygonF(
                    [
                        QPointF(cx, ry),
                        QPointF(cx + 6.0, ry),
                        QPointF(cx, ry + 6.0),
                    ]
                )
                painter.setPen(Qt.PenStyle.NoPen)
                painter.setBrush(QColor("#217346"))
                painter.drawPolygon(etri)
                painter.setBrush(Qt.BrushStyle.NoBrush)

        # 6c. Live color-coded formula reference highlights
        if formula_refs:
            for (rr0, rc0, rr1, rc1), rgb in formula_refs:
                if rr1 < vr0 or rr0 > vr1 or rc1 < vc0 or rc0 > vc1:
                    continue
                hit_rs = [r for r, _, _ in q_rows if rr0 <= r <= rr1]
                hit_cs = [c for c, _, _ in q_cols if rc0 <= c <= rc1]
                if not hit_rs or not hit_cs:
                    continue
                rx0 = col_map[hit_cs[0]][0]
                ry0 = row_map[hit_rs[0]][0]
                rx1 = col_map[hit_cs[-1]][0] + col_map[hit_cs[-1]][1]
                ry1 = row_map[hit_rs[-1]][0] + row_map[hit_rs[-1]][1]
                fill_c = _rgb_qcolor(rgb)
                fill_c.setAlpha(26)
                painter.fillRect(QRectF(rx0, ry0, max(1.0, rx1 - rx0), max(1.0, ry1 - ry0)), fill_c)
                painter.setPen(QPen(_rgb_qcolor(rgb), 2.0))
                if hit_cs[0] == rc0:
                    painter.drawLine(QPointF(rx0 + 1.0, ry0), QPointF(rx0 + 1.0, ry1))
                if hit_cs[-1] == rc1:
                    painter.drawLine(QPointF(rx1 - 1.0, ry0), QPointF(rx1 - 1.0, ry1))
                if hit_rs[0] == rr0:
                    painter.drawLine(QPointF(rx0, ry0 + 1.0), QPointF(rx1, ry0 + 1.0))
                if hit_rs[-1] == rr1:
                    painter.drawLine(QPointF(rx0, ry1 - 1.0), QPointF(rx1, ry1 - 1.0))

        # 7. Selection borders, active spill outline, fill handle, and Format Painter marching border
        self._paint_quadrant_selection_borders(
            painter, q_rows, q_cols, row_map, col_map, span_rect, spill_bounds=spill_bounds
        )

        painter.restore()

    def _filter_header_cells(self) -> dict[tuple[int, int], tuple[bool, int, str | None]]:
        """Map header `(row, col) -> (has_active_filter, col_offset, table_name)`."""
        headers: dict[tuple[int, int], tuple[bool, int, str | None]] = {}
        for tbl in self._bridge.list_tables():
            af = tbl.get("auto_filter")
            if af is None or not tbl.get("has_headers", True):
                continue
            r0, c0, _, c1 = tbl["range"]
            cols_map = af.get("columns", {})
            active_cols = (
                {int(k) for k in cols_map.keys()}
                if isinstance(cols_map, dict)
                else {int(fc["col_offset"]) for fc in cols_map}
            )
            for c in range(c0, c1 + 1):
                off = c - c0
                headers[(r0, c)] = (off in active_cols, off, tbl["name"])
        sheet_af = self._bridge.get_auto_filter_info()
        if sheet_af is not None:
            r0, c0, _, c1 = sheet_af["range"]
            cols_map = sheet_af.get("columns", {})
            active_cols = (
                {int(k) for k in cols_map.keys()}
                if isinstance(cols_map, dict)
                else {int(fc["col_offset"]) for fc in cols_map}
            )
            for c in range(c0, c1 + 1):
                off = c - c0
                headers.setdefault((r0, c), (off in active_cols, off, None))
        return headers

    def _active_filtered_row_ranges(self) -> list[tuple[int, int]]:
        ranges: list[tuple[int, int]] = []
        sheet_af = self._bridge.get_auto_filter_info()
        if sheet_af is not None and sheet_af.get("columns"):
            r0, _, r1, _ = sheet_af["range"]
            if r1 > r0:
                ranges.append((r0 + 1, r1))
        for tbl in self._bridge.list_tables():
            af = tbl.get("auto_filter")
            if af is not None and af.get("columns"):
                ar0, _, ar1, _ = af["range"]
                hdr_off = 1 if tbl.get("has_headers", True) else 0
                if ar1 >= ar0 + hdr_off:
                    ranges.append((ar0 + hdr_off, ar1))
        return ranges

    def _has_any_active_filter(self) -> bool:
        return bool(self._active_filtered_row_ranges())

    def open_auto_filter_popup(self, row: int, col: int):
        """Open anchored AutoFilterPopup for header cell `(row, col)` if filterable."""
        from hms_excel.ui.dialogs.auto_filter_popup import AutoFilterPopup

        info = self._filter_header_cells().get((row, col))
        if info is None:
            return None
        _, col_offset, table_name = info
        popup = AutoFilterPopup(
            self._bridge, col_offset, table_name=table_name, parent=self
        )
        rect = self._cell_rect(row, col)
        if rect is not None:
            popup.move(self.mapToGlobal(QPoint(rect.x(), rect.y() + rect.height())))
        popup.filter_applied.connect(self.update)
        self._active_filter_popup = popup
        popup.show()
        return popup

    def _pivot_expand_button_map(self) -> dict[tuple[int, int], dict[str, Any]]:
        """Map ``(row, col)`` of interactive Pivot ``[+]``/``[-]`` cells on active sheet."""
        out: dict[tuple[int, int], dict[str, Any]] = {}
        try:
            pts = self._bridge.list_pivot_tables()
        except Exception:  # noqa: BLE001
            return out
        for pt in pts:
            pid = int(pt["id"])
            for eb in pt.get("expand_buttons") or []:
                coord = (int(eb.get("row", -1)), int(eb.get("col", -1)))
                if coord[0] >= 0 and coord[1] >= 0:
                    entry = dict(eb)
                    entry["pivot_id"] = pid
                    out[coord] = entry
        return out

    def _pivot_button_room(self) -> dict[int, list[tuple[int, int]]]:
        """Rows by column whose names begin to the right of a ``[+]``/``[-]`` button, as in Excel."""
        out: dict[int, list[tuple[int, int]]] = {}
        try:
            pts = self._bridge.list_pivot_tables()
        except Exception:  # noqa: BLE001
            return out
        for pt in pts:
            bounds = pt.get("location_bounds")
            runs = pt.get("beside_buttons") or []
            if bounds and runs:
                out.setdefault(int(bounds[1]), []).extend((int(a), int(b)) for a, b in runs)
            for eb in pt.get("expand_buttons") or []:
                r, c = int(eb.get("row", -1)), int(eb.get("col", -1))
                if r >= 0 and c >= 0:
                    out.setdefault(c, []).append((r, r))
        return out

    def _paint_pivot_expand_button(
        self, painter: QPainter, cell_rect: QRectF, *, collapsed: bool
    ) -> None:
        sz = min(11.0, max(8.0, cell_rect.height() - 6.0))
        btn_x = (cell_rect.right() - sz - 3.0) if self._right_to_left else (cell_rect.left() + 3.0)
        btn_rect = QRectF(
            btn_x,
            cell_rect.center().y() - sz / 2.0,
            sz,
            sz,
        )
        painter.save()
        painter.fillRect(btn_rect, QColor("#FFFFFF"))
        painter.setPen(QPen(QColor("#5C5C5C"), 1.0))
        painter.drawRect(btn_rect)
        cx = btn_rect.center().x()
        cy = btn_rect.center().y()
        painter.setPen(QPen(QColor("#222222"), 1.3))
        painter.drawLine(QPointF(cx - 2.5, cy), QPointF(cx + 2.5, cy))
        if collapsed:
            painter.drawLine(QPointF(cx, cy - 2.5), QPointF(cx, cy + 2.5))
        painter.restore()

    def _paint_filter_dropdown_button(
        self, painter: QPainter, cell_rect: QRectF, *, active: bool
    ) -> None:
        sz = min(14.0, max(10.0, cell_rect.height() - 4.0))
        btn_rect = QRectF(
            cell_rect.right() - sz - 2.0,
            cell_rect.bottom() - sz - 2.0,
            sz,
            sz,
        )
        painter.save()
        painter.fillRect(btn_rect, QColor("#EBF3FA" if active else "#F3F3F3"))
        painter.setPen(QPen(QColor("#185ABD" if active else "#A6A6A6"), 1.0))
        painter.drawRect(btn_rect)
        cx = btn_rect.center().x()
        cy = btn_rect.center().y()
        color = QColor("#185ABD" if active else "#444444")
        painter.setBrush(color)
        painter.setPen(Qt.PenStyle.NoPen)
        tri = QPolygonF(
            [
                QPointF(cx - 3.2, cy - 1.5),
                QPointF(cx + 3.2, cy - 1.5),
                QPointF(cx, cy + 2.5),
            ]
        )
        painter.drawPolygon(tri)
        painter.restore()

    def _dv_dropdown_button_rect(self, cell_rect: QRectF) -> QRectF:
        vp = self._viewport_rect()
        grid_left, grid_right, _ = self._grid_bounds(
            vp, self._row_header_width(), self._col_header_height()
        )
        sz = min(16.0, max(12.0, cell_rect.height() - 2.0))
        h = min(cell_rect.height() - 2.0, sz)
        if self._right_to_left:
            btn_rect = QRectF(cell_rect.left() - sz - 1.0, cell_rect.top() + 1.0, sz, h)
            if btn_rect.left() < grid_left:
                btn_rect = QRectF(cell_rect.left() + 1.0, cell_rect.top() + 1.0, sz, h)
            return btn_rect
        btn_rect = QRectF(cell_rect.right() + 1.0, cell_rect.top() + 1.0, sz, h)
        if btn_rect.right() > grid_right:
            btn_rect = QRectF(cell_rect.right() - sz - 1.0, cell_rect.top() + 1.0, sz, h)
        return btn_rect

    def dv_dropdown_button_rect(self) -> QRectF | None:
        """Return exact screen rectangle of active Data Validation dropdown arrow button."""
        if not self.has_active_dv_dropdown():
            return None
        ar, ac = self.active_cell()
        rect = self._merged_or_cell_rect(ar, ac)
        if rect is None:
            return None
        return self._dv_dropdown_button_rect(QRectF(rect))

    def _paint_dv_dropdown_button(self, painter: QPainter, btn_rect: QRectF) -> None:
        painter.save()
        painter.fillRect(btn_rect, QColor("#F0F0F0"))
        painter.setPen(QPen(QColor("#8C8C8C"), 1.0))
        painter.drawRect(btn_rect)
        cx, cy = btn_rect.center().x(), btn_rect.center().y()
        painter.setBrush(QColor("#333333"))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.drawPolygon(
            QPolygonF([QPointF(cx - 3.0, cy - 1.5), QPointF(cx + 3.0, cy - 1.5), QPointF(cx, cy + 2.5)])
        )
        painter.restore()

    def _paint_data_bar(self, painter: QPainter, cell_rect: QRectF, dbar: dict[str, Any]) -> None:
        ratio = max(0.0, min(1.0, float(dbar.get("ratio", 0.0))))
        axis_ratio = max(0.0, min(1.0, float(dbar.get("axis_ratio", 0.0))))
        is_neg = bool(dbar.get("is_negative", False))
        base_color = _rgb_qcolor(int(dbar.get("color_rgb", 0x638EC6)))
        inner = cell_rect.adjusted(2.0, 2.0, -2.0, -2.0)
        if inner.width() <= 2.0 or inner.height() <= 2.0:
            return
        axis_x = inner.left() + axis_ratio * inner.width()
        if is_neg:
            bar_w = ratio * axis_ratio * inner.width()
            bar_rect = QRectF(axis_x - bar_w, inner.top(), bar_w, inner.height())
        else:
            bar_w = ratio * (1.0 - axis_ratio) * inner.width()
            bar_rect = QRectF(axis_x, inner.top(), bar_w, inner.height())
        painter.save()
        if bar_rect.width() >= 1.0:
            if dbar.get("gradient", True):
                grad = QLinearGradient(bar_rect.topLeft(), bar_rect.topRight())
                light = QColor(base_color)
                light.setAlpha(60)
                if is_neg:
                    grad.setColorAt(0.0, light)
                    grad.setColorAt(1.0, base_color)
                else:
                    grad.setColorAt(0.0, base_color)
                    grad.setColorAt(1.0, light)
                painter.fillRect(bar_rect, QBrush(grad))
            else:
                painter.fillRect(bar_rect, base_color)
            b_rgb = dbar.get("border_color_rgb")
            if b_rgb is not None:
                painter.setPen(QPen(_rgb_qcolor(int(b_rgb)), 1.0))
                painter.drawRect(bar_rect)
        if 0.0 < axis_ratio < 1.0:
            painter.setPen(QPen(QColor("#333333"), 1.0, Qt.PenStyle.DotLine))
            painter.drawLine(QPointF(axis_x, inner.top()), QPointF(axis_x, inner.bottom()))
        painter.restore()

    def _paint_icon_set(self, painter: QPainter, rect: QRectF, ic: dict[str, Any]) -> None:
        idx = int(ic.get("icon_index", 0))
        name = str(ic.get("icon_set", "3Arrows")).lower()
        palette = [QColor("#C42B1C"), QColor("#E2A514"), QColor("#107C10")]
        color = palette[min(len(palette) - 1, idx if idx < 3 else (2 if idx >= 3 else idx))]
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setBrush(color)
        painter.setPen(QPen(color.darker(120), 1.0))
        cx, cy = rect.center().x(), rect.center().y()
        r = min(rect.width(), rect.height()) * 0.42
        if "traffic" in name or "signs" in name or "symbols" in name:
            painter.drawEllipse(QPointF(cx, cy), r, r)
        elif idx >= 2:
            painter.drawPolygon(
                QPolygonF([QPointF(cx, cy - r), QPointF(cx + r, cy + r * 0.7), QPointF(cx - r, cy + r * 0.7)])
            )
        elif idx == 1:
            painter.drawPolygon(
                QPolygonF([QPointF(cx + r, cy), QPointF(cx - r * 0.7, cy - r), QPointF(cx - r * 0.7, cy + r)])
            )
        else:
            painter.drawPolygon(
                QPolygonF([QPointF(cx, cy + r), QPointF(cx + r, cy - r * 0.7), QPointF(cx - r, cy - r * 0.7)])
            )
        painter.restore()

    def _paint_input_message_callout(
        self,
        painter: QPainter,
        all_rows: list[tuple[int, float, float]],
        all_cols: list[tuple[int, float, float]],
        vp: QRect,
    ) -> None:
        msg_pair = self.active_input_message()
        if msg_pair is None or self._editing_active:
            return
        ar, ac = self.active_cell()
        row_info = next(((y, h) for r, y, h in all_rows if r == ar), None)
        col_info = next(((x, w) for c, x, w in all_cols if c == ac), None)
        if row_info is None or col_info is None:
            return
        title, body = msg_pair
        y, h = row_info
        x, _w = col_info
        box_w = min(230.0, max(130.0, float(vp.width()) - x - 8.0))
        box_h = 44.0 if (title and body) else 28.0
        box_y = y + h + 2.0
        if box_y + box_h > vp.height():
            box_y = max(4.0, y - box_h - 2.0)
        box = QRectF(x, box_y, box_w, box_h)
        painter.save()
        painter.setClipRect(vp)
        painter.fillRect(box, QColor("#FFFFE1"))
        painter.setPen(QPen(QColor("#666666"), 1.0))
        painter.drawRect(box)
        pad = box.adjusted(6.0, 4.0, -6.0, -4.0)
        painter.setPen(QColor("#1F1F1F"))
        if title:
            bf = QFont(UI_FONT_FAMILY, 8)
            bf.setBold(True)
            painter.setFont(bf)
            painter.drawText(QRectF(pad.left(), pad.top(), pad.width(), 16.0), Qt.AlignmentFlag.AlignLeft, title)
        if body:
            rf = QFont(UI_FONT_FAMILY, 8)
            painter.setFont(rf)
            painter.drawText(
                QRectF(pad.left(), pad.top() + (16.0 if title else 0.0), pad.width(), pad.height()),
                Qt.AlignmentFlag.AlignLeft | Qt.TextFlag.TextWordWrap,
                body,
            )
        painter.restore()

    def _compute_quadrant_span_rect(
        self,
        q_rows: list[tuple[int, float, float]],
        q_cols: list[tuple[int, float, float]],
        row_map: dict[int, tuple[float, float]],
        col_map: dict[int, tuple[float, float]],
        mr0: int,
        mc0: int,
        mr1: int,
        mc1: int,
    ) -> QRectF:
        vr0, vr1 = q_rows[0][0], q_rows[-1][0]
        vc0, vc1 = q_cols[0][0], q_cols[-1][0]

        x_pairs: list[tuple[float, float]] = []
        for c in range(mc0, min(mc1 + 1, mc0 + 513)):
            if c in col_map:
                x_pairs.append(col_map[c])
            elif c < vc0:
                cw = self._col_width_px(c)
                if self._right_to_left:
                    dx = sum(
                        self._col_width_px(k)
                        for k in range(c, vc0)
                        if not self._bridge.is_col_hidden(k)
                    )
                    cx = q_cols[0][1] + q_cols[0][2] + dx - cw
                else:
                    dx = sum(
                        self._col_width_px(k)
                        for k in range(c, vc0)
                        if not self._bridge.is_col_hidden(k)
                    )
                    cx = q_cols[0][1] - dx
                x_pairs.append((cx, cw))
            else:
                cw = self._col_width_px(c)
                dx = sum(
                    self._col_width_px(k)
                    for k in range(vc1 + 1, c)
                    if not self._bridge.is_col_hidden(k)
                )
                cx = (
                    (q_cols[-1][1] - dx - cw)
                    if self._right_to_left
                    else (q_cols[-1][1] + q_cols[-1][2] + dx)
                )
                x_pairs.append((cx, cw))
        x0 = min(cx for cx, _cw in x_pairs)
        x1 = max(cx + cw for cx, cw in x_pairs)

        if mr0 in row_map:
            y0 = row_map[mr0][0]
        else:
            y0 = q_rows[0][1]
            for r in range(vr0 - 1, max(mr0 - 1, vr0 - 257), -1):
                y0 -= self._row_height_px(r)
        if mr1 in row_map:
            y1 = row_map[mr1][0] + row_map[mr1][1]
        else:
            y1 = q_rows[-1][1] + q_rows[-1][2]
            for r in range(vr1 + 1, min(mr1 + 1, vr1 + 257)):
                y1 += self._row_height_px(r)

        return QRectF(x0, y0, max(1.0, x1 - x0), max(1.0, y1 - y0))

    def _paint_fill_rect(self, painter: QPainter, rect: QRectF, fill: dict[str, Any]) -> None:
        paint_cell_fill_parity(painter, rect, fill)

    def _paint_cell_text(
        self,
        painter: QPainter,
        rect: QRectF,
        q_clip: QRectF,
        display: str,
        style: dict[str, Any],
        color_rgb: int | None,
        value_kind: str,
        *,
        force_left: bool = False,
        runs: list[dict[str, Any]] | None = None,
    ) -> None:
        draw_cell_text_with_parity(
            painter,
            rect,
            q_clip,
            display,
            style,
            color_rgb,
            value_kind,
            self._qfont_for_style(style),
            self._zoom,
            force_left=force_left,
            pad_x=max(2.0, 4.0 * self._zoom),
            pad_y=max(1.0, 1.0 * self._zoom),
            runs=runs,
        )

    def _paint_edge_line(
        self,
        painter: QPainter,
        p1: QPointF,
        p2: QPointF,
        edge: dict[str, Any],
        *,
        is_diagonal: bool = False,
    ) -> None:
        draw_border_edge_parity(
            painter,
            p1,
            p2,
            edge,
            self._zoom,
            is_diagonal=is_diagonal,
            weight_scale_floor=0.75,
        )

    def _paint_cell_borders(
        self,
        painter: QPainter,
        rect: QRectF,
        borders: dict[str, dict[str, Any]],
    ) -> None:
        x0, y0 = rect.left(), rect.top()
        x1, y1 = rect.right(), rect.bottom()
        self._paint_edge_line(painter, QPointF(x0, y0), QPointF(x0, y1), borders["left"])
        self._paint_edge_line(painter, QPointF(x1, y0), QPointF(x1, y1), borders["right"])
        self._paint_edge_line(painter, QPointF(x0, y0), QPointF(x1, y0), borders["top"])
        self._paint_edge_line(painter, QPointF(x0, y1), QPointF(x1, y1), borders["bottom"])
        self._paint_edge_line(
            painter, QPointF(x0, y0), QPointF(x1, y1), borders["diagonal_down"], is_diagonal=True
        )
        self._paint_edge_line(
            painter, QPointF(x0, y1), QPointF(x1, y0), borders["diagonal_up"], is_diagonal=True
        )

    def _paint_dxf_borders(
        self,
        painter: QPainter,
        rect: QRectF,
        borders: dict[str, dict[str, Any] | None],
    ) -> None:
        none_edge = {"line_style": "none", "weight": "thin", "color_rgb": None}
        normalized = {
            k: (borders.get(k) or none_edge)
            for k in ("left", "right", "top", "bottom", "diagonal_down", "diagonal_up")
        }
        self._paint_cell_borders(painter, rect, normalized)

    def _paint_quadrant_selection_fills(
        self,
        painter: QPainter,
        q_rows: list[tuple[int, float, float]],
        q_cols: list[tuple[int, float, float]],
        row_map: dict[int, tuple[float, float]],
        col_map: dict[int, tuple[float, float]],
        span_rect,
    ) -> None:
        vr0, vr1 = q_rows[0][0], q_rows[-1][0]
        vc0, vc1 = q_cols[0][0], q_cols[-1][0]
        fill_color = selection_fill_qcolor(getattr(self, "_theme_palette", None))
        ar, ac = self.active_cell()
        _, (amr0, amc0, amr1, amc1) = self._resolve_merge_span(ar, ac)

        active_rect: QRectF | None = None
        if not (amr1 < vr0 or amr0 > vr1 or amc1 < vc0 or amc0 > vc1):
            active_rect = span_rect(amr0, amc0, amr1, amc1)

        for r0, c0, r1, c1 in self._bridge.selection_ranges():
            if r1 < vr0 or r0 > vr1 or c1 < vc0 or c0 > vc1:
                continue
            if r0 >= amr0 and r1 <= amr1 and c0 >= amc0 and c1 <= amc1:
                continue
            vis_r = [r for r, _, _ in q_rows if r0 <= r <= r1]
            vis_c = [c for c, _, _ in q_cols if c0 <= c <= c1]
            if not vis_r or not vis_c:
                continue
            ir0, ir1 = vis_r[0], vis_r[-1]
            x_start = min(col_map[c][0] for c in vis_c)
            x_end = max(col_map[c][0] + col_map[c][1] for c in vis_c)
            y_start = row_map[ir0][0]
            y_end = row_map[ir1][0] + row_map[ir1][1]

            path = QPainterPath()
            path.addRect(QRectF(x_start, y_start, x_end - x_start, y_end - y_start))
            if active_rect is not None:
                sub = QPainterPath()
                sub.addRect(active_rect)
                path = path.subtracted(sub)
            painter.fillPath(path, fill_color)

    def _paint_quadrant_selection_borders(
        self,
        painter: QPainter,
        q_rows: list[tuple[int, float, float]],
        q_cols: list[tuple[int, float, float]],
        row_map: dict[int, tuple[float, float]],
        col_map: dict[int, tuple[float, float]],
        span_rect,
        *,
        spill_bounds: tuple[int, int, int, int] | None = None,
    ) -> None:
        vr0, vr1 = q_rows[0][0], q_rows[-1][0]
        vc0, vc1 = q_cols[0][0], q_cols[-1][0]

        if spill_bounds is not None:
            sr0, sc0, sr1, sc1 = spill_bounds
            if not (sr1 < vr0 or sr0 > vr1 or sc1 < vc0 or sc0 > vc1):
                vis_sr = [r for r, _, _ in q_rows if sr0 <= r <= sr1]
                vis_sc = [c for c, _, _ in q_cols if sc0 <= c <= sc1]
                if vis_sr and vis_sc:
                    sir0, sir1 = vis_sr[0], vis_sr[-1]
                    s_left = min(col_map[c][0] for c in vis_sc) + (1.0 if sc0 >= vc0 else 0.0)
                    s_right = max(col_map[c][0] + col_map[c][1] for c in vis_sc) - (1.0 if sc1 <= vc1 else 0.0)
                    s_top = row_map[sir0][0] + (1.0 if sr0 >= vr0 else 0.0)
                    s_bottom = row_map[sir1][0] + row_map[sir1][1] - (1.0 if sr1 <= vr1 else 0.0)
                    spill_pen = QPen(QColor("#4F9DF3"), 2.0, Qt.PenStyle.DashLine)
                    spill_pen.setCapStyle(Qt.PenCapStyle.FlatCap)
                    painter.setPen(spill_pen)
                    if sr0 >= vr0:
                        painter.drawLine(QPointF(s_left, s_top), QPointF(s_right, s_top))
                    if sr1 <= vr1:
                        painter.drawLine(QPointF(s_left, s_bottom), QPointF(s_right, s_bottom))
                    s_start_x = s_right if self._right_to_left else s_left
                    s_end_x = s_left if self._right_to_left else s_right
                    if sc0 >= vc0:
                        painter.drawLine(QPointF(s_start_x, s_top), QPointF(s_start_x, s_bottom))
                    if sc1 <= vc1:
                        painter.drawLine(QPointF(s_end_x, s_top), QPointF(s_end_x, s_bottom))

        r0, c0, r1, c1 = self.selection_range()
        if not (r1 < vr0 or r0 > vr1 or c1 < vc0 or c0 > vc1):
            vis_r = [r for r, _, _ in q_rows if r0 <= r <= r1]
            vis_c = [c for c, _, _ in q_cols if c0 <= c <= c1]
            if vis_r and vis_c:
                ir0, ir1 = vis_r[0], vis_r[-1]
                left = min(col_map[c][0] for c in vis_c)
                right = max(col_map[c][0] + col_map[c][1] for c in vis_c)
                top = row_map[ir0][0]
                bottom = row_map[ir1][0] + row_map[ir1][1]

                pen = QPen(QColor(_ui_theme.SELECTION_BORDER_COLOR), 2.0)
                pen.setJoinStyle(Qt.PenJoinStyle.MiterJoin)
                painter.setPen(pen)

                if r0 >= vr0:
                    painter.drawLine(QPointF(left, top), QPointF(right, top))
                if r1 <= vr1:
                    painter.drawLine(QPointF(left, bottom), QPointF(right, bottom))
                start_x = right if self._right_to_left else left
                end_x = left if self._right_to_left else right
                if c0 >= vc0:
                    painter.drawLine(QPointF(start_x, top), QPointF(start_x, bottom))
                if c1 <= vc1:
                    painter.drawLine(QPointF(end_x, top), QPointF(end_x, bottom))

                if r1 in row_map and c1 in col_map:
                    hs = max(4.0, FILL_HANDLE_SIZE * min(1.5, max(0.75, self._zoom)))
                    hx = (left if self._right_to_left else right) - hs / 2.0
                    hy = bottom - hs / 2.0
                    handle_rect = QRectF(hx, hy, hs, hs)
                    painter.fillRect(handle_rect.adjusted(-1, -1, 1, 1), QColor(_ui_theme.GRID_BG_COLOR))
                    painter.fillRect(handle_rect, QColor(_ui_theme.SELECTION_BORDER_COLOR))

        if self._painter_mode != "off" and self._painter_src_range is not None:
            pr0, pc0, pr1, pc1 = self._painter_src_range
            if not (pr1 < vr0 or pr0 > vr1 or pc1 < vc0 or pc0 > vc1):
                ant_rect = span_rect(pr0, pc0, pr1, pc1)
                painter.setPen(QPen(QColor(_ui_theme.SELECTION_BORDER_COLOR), 1.5, Qt.PenStyle.DashLine))
                painter.drawRect(ant_rect)

        if self._clipboard_marquee is not None:
            _cm_mode, cm_sheet, (cr0, cc0, cr1, cc1) = self._clipboard_marquee
            if cm_sheet.lower() == self._bridge.active_sheet().lower() and not (
                cr1 < vr0 or cr0 > vr1 or cc1 < vc0 or cc0 > vc1
            ):
                vis_cr = [r for r, _, _ in q_rows if cr0 <= r <= cr1]
                vis_cc = [c for c, _, _ in q_cols if cc0 <= c <= cc1]
                if vis_cr and vis_cc:
                    cl = min(col_map[c][0] for c in vis_cc)
                    cr = max(col_map[c][0] + col_map[c][1] for c in vis_cc)
                    ct = row_map[vis_cr[0]][0]
                    cb = row_map[vis_cr[-1]][0] + row_map[vis_cr[-1]][1]
                    bg_pen = QPen(QColor(_ui_theme.GRID_BG_COLOR), 2.0)
                    ant_pen = QPen(QColor(_ui_theme.SELECTION_BORDER_COLOR), 2.0, Qt.PenStyle.CustomDashLine)
                    ant_pen.setDashPattern([5.0, 4.0])
                    c_start_x = cr if self._right_to_left else cl
                    c_end_x = cl if self._right_to_left else cr
                    for draw_pen in (bg_pen, ant_pen):
                        painter.setPen(draw_pen)
                        if cr0 >= vr0:
                            painter.drawLine(QPointF(cl, ct), QPointF(cr, ct))
                        if cr1 <= vr1:
                            painter.drawLine(QPointF(cl, cb), QPointF(cr, cb))
                        if cc0 >= vc0:
                            painter.drawLine(QPointF(c_start_x, ct), QPointF(c_start_x, cb))
                        if cc1 <= vc1:
                            painter.drawLine(QPointF(c_end_x, ct), QPointF(c_end_x, cb))

        if self._drag_mode == "fill_handle" and self._fill_drag_target is not None:
            tr, tc = self._fill_drag_target
            pr0, pc0 = min(r0, tr), min(c0, tc)
            pr1, pc1 = max(r1, tr), max(c1, tc)
            if not (pr1 < vr0 or pr0 > vr1 or pc1 < vc0 or pc0 > vc1):
                vis_pr = [r for r, _, _ in q_rows if pr0 <= r <= pr1]
                vis_pc = [c for c, _, _ in q_cols if pc0 <= c <= pc1]
                if vis_pr and vis_pc:
                    pir0, pir1 = vis_pr[0], vis_pr[-1]
                    pleft = min(col_map[c][0] for c in vis_pc)
                    pright = max(col_map[c][0] + col_map[c][1] for c in vis_pc)
                    ptop = row_map[pir0][0]
                    pbottom = row_map[pir1][0] + row_map[pir1][1]
                    dash_pen = QPen(QColor(_ui_theme.FILL_PREVIEW_BORDER_COLOR), 1.5, Qt.PenStyle.DashLine)
                    painter.setPen(dash_pen)
                    painter.drawRect(QRectF(pleft, ptop, pright - pleft, pbottom - ptop))

        if self._drag_mode == "move_cells" and self._move_dest_range is not None:
            mr0, mc0, mr1, mc1 = self._move_dest_range
            if not (mr1 < vr0 or mr0 > vr1 or mc1 < vc0 or mc0 > vc1):
                vis_mr = [r for r, _, _ in q_rows if mr0 <= r <= mr1]
                vis_mc = [c for c, _, _ in q_cols if mc0 <= c <= mc1]
                if vis_mr and vis_mc:
                    mleft = min(col_map[c][0] for c in vis_mc)
                    mright = max(col_map[c][0] + col_map[c][1] for c in vis_mc)
                    mtop = row_map[vis_mr[0]][0]
                    mbottom = row_map[vis_mr[-1]][0] + row_map[vis_mr[-1]][1]
                    move_pen = QPen(
                        QColor(_ui_theme.SELECTION_BORDER_COLOR),
                        1.8,
                        Qt.PenStyle.DotLine if self._move_copy_mode else Qt.PenStyle.DashLine,
                    )
                    painter.setPen(move_pen)
                    painter.setBrush(Qt.BrushStyle.NoBrush)
                    painter.drawRect(QRectF(mleft, mtop, mright - mleft, mbottom - mtop))

    def _paint_auditing_arrows(
        self,
        painter: QPainter,
        frozen_rows: list[tuple[int, float, float]],
        scroll_rows: list[tuple[int, float, float]],
        frozen_cols: list[tuple[int, float, float]],
        scroll_cols: list[tuple[int, float, float]],
        rh_w: int,
        ch_h: int,
        frozen_h: float,
        frozen_w: float,
        vp: QRect,
    ) -> None:
        self._rendered_audit_arrows.clear()
        active_sheet = self._bridge.active_sheet()
        prec_arrows = self._bridge.precedent_arrows(active_sheet)
        dep_arrows = self._bridge.dependent_arrows(active_sheet)
        if not prec_arrows and not dep_arrows:
            return

        grid_clip = QRectF(
            float(rh_w),
            float(ch_h),
            max(0.0, float(vp.width() - rh_w)),
            max(0.0, float(vp.height() - ch_h)),
        )
        if grid_clip.isEmpty():
            return

        row_map = {r: (y, h) for r, y, h in frozen_rows + scroll_rows}
        col_map = {c: (x, w) for c, x, w in frozen_cols + scroll_cols}
        sorted_rows = sorted(row_map)
        sorted_cols = sorted(col_map)
        fr, fc = self._bridge.get_freeze_panes(active_sheet)
        scroll_y0 = float(ch_h) + frozen_h
        scroll_x0 = float(rh_w) + frozen_w
        first_sr = scroll_rows[0][0] if scroll_rows else 0
        first_sc = scroll_cols[0][0] if scroll_cols else 0

        def anchor_pt(r: int, c: int, *, right_side: bool = False) -> QPointF:
            if r in row_map:
                ry, rh = row_map[r]
                py = ry + rh * 0.5
            elif r < first_sr:
                py = scroll_y0 - 2.0 if fr > 0 else scroll_y0 - 16.0
            else:
                py = float(vp.height()) + 16.0

            if c in col_map:
                cx, cw = col_map[c]
                px = cx + (cw * 0.72 if right_side else min(10.0, cw * 0.28))
            elif c < first_sc:
                px = scroll_x0 - 2.0 if fc > 0 else scroll_x0 - 16.0
            else:
                px = float(vp.width()) + 16.0
            return QPointF(px, py)

        def draw_arrow(p0: QPointF, p1: QPointF, color: QColor, *, dashed: bool = False) -> None:
            dx = p1.x() - p0.x()
            dy = p1.y() - p0.y()
            if math.hypot(dx, dy) < 1.5:
                p0 = QPointF(p1.x() - 12.0, p1.y() - 6.0)
                dx = p1.x() - p0.x()
                dy = p1.y() - p0.y()
            pen = QPen(color, 1.5, Qt.PenStyle.DashLine if dashed else Qt.PenStyle.SolidLine)
            painter.setPen(pen)
            painter.drawLine(p0, p1)

            painter.setBrush(color)
            painter.setPen(Qt.PenStyle.NoPen)
            if not dashed:
                painter.drawEllipse(p0, 3.0, 3.0)
            angle = math.atan2(dy, dx)
            head_len = 8.0
            spread = 0.45
            tip = p1
            w1 = QPointF(
                tip.x() - head_len * math.cos(angle - spread),
                tip.y() - head_len * math.sin(angle - spread),
            )
            w2 = QPointF(
                tip.x() - head_len * math.cos(angle + spread),
                tip.y() - head_len * math.sin(angle + spread),
            )
            painter.drawPolygon(QPolygonF([tip, w1, w2]))
            painter.setBrush(Qt.BrushStyle.NoBrush)

        def draw_sheet_badge(pt: QPointF, sheet_label: str, color: QColor) -> None:
            badge_rect = QRectF(pt.x() - 10.0, pt.y() - 8.0, 14.0, 12.0)
            painter.fillRect(badge_rect, QColor("#FFFFFF"))
            painter.setPen(QPen(color, 1.2))
            painter.drawRect(badge_rect)
            painter.drawLine(
                QPointF(badge_rect.left(), badge_rect.top() + 4.0),
                QPointF(badge_rect.right(), badge_rect.top() + 4.0),
            )
            painter.drawLine(
                QPointF(badge_rect.left() + 5.0, badge_rect.top() + 4.0),
                QPointF(badge_rect.left() + 5.0, badge_rect.bottom()),
            )
            badge_font = QFont(UI_FONT_FAMILY, max(6, int(7 * self._zoom)))
            painter.setFont(badge_font)
            painter.drawText(
                QRectF(badge_rect.left() - 28.0, badge_rect.top() - 12.0, 72.0, 12.0),
                Qt.AlignmentFlag.AlignCenter,
                sheet_label[:12],
            )

        painter.save()
        try:
            painter.setClipRect(grid_clip)
            painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)

            for (tr, tc), (src_sheet, r0, c0, r1, c1, has_err) in prec_arrows:
                color = QColor("#C42B1C") if has_err else QColor("#185ABD")
                if src_sheet.lower() == active_sheet.lower():
                    if r0 != r1 or c0 != c1:
                        vis_r_hits = [row_map[r] for r in sorted_rows if r0 <= r <= r1]
                        vis_c_hits = [col_map[c] for c in sorted_cols if c0 <= c <= c1]
                        if vis_r_hits and vis_c_hits:
                            bx0, bx1 = vis_c_hits[0][0], vis_c_hits[-1][0] + vis_c_hits[-1][1]
                            by0, by1 = vis_r_hits[0][0], vis_r_hits[-1][0] + vis_r_hits[-1][1]
                            painter.setPen(QPen(color, 1.4))
                            painter.drawRect(
                                QRectF(
                                    bx0 + 0.5,
                                    by0 + 0.5,
                                    max(1.0, bx1 - bx0 - 1.0),
                                    max(1.0, by1 - by0 - 1.0),
                                )
                            )
                    p_src = anchor_pt(r0, c0, right_side=False)
                    p_dst = anchor_pt(tr, tc, right_side=False)
                    if (r0, c0) == (tr, tc):
                        p_src = QPointF(p_dst.x() - 14.0, p_dst.y() - 8.0)
                    draw_arrow(p_src, p_dst, color, dashed=False)
                    self._rendered_audit_arrows.append(
                        (p_src, p_dst, (tr, tc), (src_sheet, r0, c0, r1, c1, has_err))
                    )
                else:
                    p_dst = anchor_pt(tr, tc, right_side=False)
                    p_src = QPointF(
                        max(grid_clip.left() + 14.0, p_dst.x() - 32.0),
                        max(grid_clip.top() + 14.0, p_dst.y() - 20.0),
                    )
                    draw_arrow(p_src, p_dst, color, dashed=True)
                    draw_sheet_badge(p_src, src_sheet, color)
                    self._rendered_audit_arrows.append(
                        (p_src, p_dst, (tr, tc), (src_sheet, r0, c0, r1, c1, has_err))
                    )

            for (sr, sc), (dep_sheet, r0, c0, r1, c1, has_err) in dep_arrows:
                color = QColor("#C42B1C") if has_err else QColor("#185ABD")
                if dep_sheet.lower() == active_sheet.lower():
                    p_src = anchor_pt(sr, sc, right_side=False)
                    p_dst = anchor_pt(r0, c0, right_side=False)
                    if (sr, sc) == (r0, c0):
                        p_dst = QPointF(p_src.x() + 14.0, p_src.y() + 8.0)
                    draw_arrow(p_src, p_dst, color, dashed=False)
                    self._rendered_audit_arrows.append(
                        (p_src, p_dst, (sr, sc), (dep_sheet, r0, c0, r1, c1, has_err))
                    )
                else:
                    p_src = anchor_pt(sr, sc, right_side=False)
                    p_dst = QPointF(
                        min(grid_clip.right() - 18.0, p_src.x() + 32.0),
                        min(grid_clip.bottom() - 14.0, p_src.y() + 20.0),
                    )
                    draw_arrow(p_src, p_dst, color, dashed=True)
                    draw_sheet_badge(p_dst, dep_sheet, color)
                    self._rendered_audit_arrows.append(
                        (p_src, p_dst, (sr, sc), (dep_sheet, r0, c0, r1, c1, has_err))
                    )
        finally:
            painter.restore()

    def _hit_test_audit_arrow(
        self, pos: QPointF
    ) -> tuple[tuple[int, int], tuple[str, int, int, int, int, bool]] | None:
        _, _, _, _, rh_w, ch_h, _, _, vp = self._pane_geometry()
        px, py = pos.x(), pos.y()
        if px < rh_w or py < ch_h or px > vp.width() or py > vp.height():
            return None
        best: tuple[float, tuple[int, int], tuple[str, int, int, int, int, bool]] | None = None
        for p0, p1, src_coord, target in self._rendered_audit_arrows:
            vx, vy = p1.x() - p0.x(), p1.y() - p0.y()
            wx, wy = px - p0.x(), py - p0.y()
            seg_len2 = vx * vx + vy * vy
            t = max(0.0, min(1.0, (wx * vx + wy * vy) / seg_len2)) if seg_len2 > 1e-6 else 0.0
            nx, ny = p0.x() + t * vx, p0.y() + t * vy
            dist = math.hypot(px - nx, py - ny)
            if dist <= 6.5 and (best is None or dist < best[0]):
                best = (dist, src_coord, target)
        if best is None:
            return None
        return best[1], best[2]

    def _row_outline_fold_buttons(
        self,
        vis_rows: list[tuple[int, float, float]],
        ol_info: dict[str, Any],
        outline_w: int,
    ) -> dict[int, QRectF]:
        if outline_w <= 0:
            return {}
        ol_levels = dict(ol_info.get("row_levels", []))
        ol_collapsed = set(ol_info.get("collapsed_rows", []))
        ol_summary_below = bool(ol_info.get("summary_below", True))
        buttons: dict[int, QRectF] = {}
        for r, y, h in vis_rows:
            cur_lvl = int(ol_levels.get(r, 0))
            adj_r = r - 1 if (ol_summary_below and r > 0) else (r + 1 if not ol_summary_below else r)
            has_children = (
                (ol_summary_below and r > 0 and int(ol_levels.get(adj_r, 0)) > cur_lvl)
                or (not ol_summary_below and int(ol_levels.get(adj_r, 0)) > cur_lvl)
            )
            if has_children or (r in ol_collapsed):
                box_sz = min(10.0, max(7.0, h - 6.0))
                if self._right_to_left:
                    vp = self._viewport_rect()
                    rh_w = self._row_header_width()
                    gutter_x = float(max(0, vp.width() - outline_w))
                    bx = gutter_x + (outline_w - box_sz) * 0.5
                else:
                    bx = (outline_w - box_sz) * 0.5
                by = y + (h - box_sz) * 0.5
                buttons[r] = QRectF(bx, by, box_sz, box_sz)
        return buttons

    def _col_outline_fold_buttons(
        self,
        vis_cols: list[tuple[int, float, float]],
        ol_info: dict[str, Any],
        outline_h: int,
    ) -> dict[int, QRectF]:
        if outline_h <= 0:
            return {}
        ol_levels = dict(ol_info.get("col_levels", []))
        ol_collapsed = set(ol_info.get("collapsed_cols", []))
        ol_summary_right = bool(ol_info.get("summary_right", True))
        buttons: dict[int, QRectF] = {}
        for c, x, w in vis_cols:
            cur_lvl = int(ol_levels.get(c, 0))
            adj_c = c - 1 if (ol_summary_right and c > 0) else (c + 1 if not ol_summary_right else c)
            has_children = (
                (ol_summary_right and c > 0 and int(ol_levels.get(adj_c, 0)) > cur_lvl)
                or (not ol_summary_right and int(ol_levels.get(adj_c, 0)) > cur_lvl)
            )
            if has_children or (c in ol_collapsed):
                box_sz = min(10.0, max(6.0, outline_h - 4.0))
                box_sz = min(box_sz, max(6.0, w - 4.0))
                bx = x + (w - box_sz) * 0.5
                by = (outline_h - box_sz) * 0.5
                buttons[c] = QRectF(bx, by, box_sz, box_sz)
        return buttons

    def row_outline_fold_button_rect(self, row: int) -> QRectF | None:
        """Return exact screen rectangle of row outline `+`/`-` fold button, if visible."""
        outline_w = self.outline_row_margin_width()
        if outline_w <= 0:
            return None
        ol_info = self._bridge.get_outline_info()
        return self._row_outline_fold_buttons(self._visible_rows(), ol_info, outline_w).get(int(row))

    def col_outline_fold_button_rect(self, col: int) -> QRectF | None:
        """Return exact screen rectangle of column outline `+`/`-` fold button, if visible."""
        outline_h = self.outline_col_margin_height()
        if outline_h <= 0:
            return None
        ol_info = self._bridge.get_outline_info()
        return self._col_outline_fold_buttons(self._visible_cols(), ol_info, outline_h).get(int(col))

    def _paint_headers(
        self,
        painter: QPainter,
        vis_rows: list[tuple[int, float, float]],
        vis_cols: list[tuple[int, float, float]],
        rh_w: int,
        ch_h: int,
        vp: QRect,
    ) -> None:
        ranges = self._bridge.selection_ranges()
        selected_cols = [(c0, c1) for _, c0, _, c1 in ranges]
        selected_rows = [(r0, r1) for r0, _, r1, _ in ranges]

        normal_font = make_header_font(self._zoom, bold=False)
        active_font = make_header_font(self._zoom, bold=True)

        outline_w = self.outline_row_margin_width()
        col_outline_h = self.outline_col_margin_height()
        ol_info = self._bridge.get_outline_info() if (outline_w > 0 or col_outline_h > 0) else {}
        grid_left, grid_right, row_hdr_base_x = self._grid_bounds(vp, rh_w, ch_h)

        painter.setClipRect(QRect(int(round(grid_left)), 0, max(1, int(round(grid_right - grid_left))), ch_h))
        col_hdr_y = float(col_outline_h)
        col_hdr_h = max(1.0, float(ch_h - col_outline_h))
        col_levels = dict(ol_info.get("col_levels", [])) if col_outline_h > 0 else {}
        col_collapsed = set(ol_info.get("collapsed_cols", [])) if col_outline_h > 0 else set()
        col_fold_btns = (
            self._col_outline_fold_buttons(vis_cols, ol_info, col_outline_h)
            if col_outline_h > 0
            else {}
        )

        for c, x, w in vis_cols:
            is_sel = any(c0 <= c <= c1 for c0, c1 in selected_cols)
            rect = QRectF(x, col_hdr_y, w, col_hdr_h)
            painter.fillRect(
                rect,
                QColor(_ui_theme.HEADER_ACTIVE_BG_COLOR if is_sel else _ui_theme.HEADER_BG_COLOR),
            )
            painter.setPen(QColor(_ui_theme.HEADER_BORDER_COLOR))
            div_x = x if self._right_to_left else (x + w)
            painter.drawLine(QPointF(div_x, col_hdr_y), QPointF(div_x, float(ch_h)))
            painter.drawLine(QPointF(x, float(ch_h)), QPointF(x + w, float(ch_h)))
            if is_sel:
                painter.setPen(QPen(QColor(_ui_theme.SELECTION_BORDER_COLOR), 2.0))
                painter.drawLine(QPointF(x, float(ch_h) - 1.0), QPointF(x + w, float(ch_h) - 1.0))
            painter.setFont(active_font if is_sel else normal_font)
            painter.setPen(
                QColor(_ui_theme.HEADER_ACTIVE_TEXT_COLOR if is_sel else _ui_theme.HEADER_TEXT_COLOR)
            )
            col_label = str(c + 1) if self._bridge.get_r1c1_mode() else col_to_letters(c)
            painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, col_label)

            if col_outline_h > 0:
                cgutter = QRectF(x, 0.0, w, float(col_outline_h))
                painter.fillRect(cgutter, QColor(_ui_theme.HEADER_BG_COLOR))
                cur_clvl = int(col_levels.get(c, 0))
                if cur_clvl > 0:
                    painter.setPen(QPen(QColor("#666666"), 1.0))
                    painter.drawLine(QPointF(x, col_outline_h * 0.5), QPointF(x + w, col_outline_h * 0.5))
                b_rect = col_fold_btns.get(c)
                if b_rect is not None:
                    painter.fillRect(b_rect, QColor(_ui_theme.GRID_BG_COLOR))
                    painter.setPen(QPen(QColor(_ui_theme.SUBTLE_TEXT_COLOR), 1.0))
                    painter.drawRect(b_rect)
                    cx, cy = b_rect.center().x(), b_rect.center().y()
                    painter.drawLine(QPointF(cx - 2.5, cy), QPointF(cx + 2.5, cy))
                    if c in col_collapsed:
                        painter.drawLine(QPointF(cx, cy - 2.5), QPointF(cx, cy + 2.5))

        painter.setClipRect(QRect(int(round(row_hdr_base_x)), ch_h, rh_w, max(1, vp.height() - ch_h)))
        row_hdr_x = row_hdr_base_x if self._right_to_left else float(outline_w)
        row_hdr_w = max(1.0, float(rh_w - outline_w))
        row_sep_x = row_hdr_base_x if self._right_to_left else float(rh_w)
        row_gutter_x = (row_hdr_base_x + row_hdr_w) if self._right_to_left else 0.0
        filtered_ranges = self._active_filtered_row_ranges()
        ol_levels = dict(ol_info.get("row_levels", [])) if outline_w > 0 else {}
        ol_collapsed = set(ol_info.get("collapsed_rows", [])) if outline_w > 0 else set()
        row_fold_btns = (
            self._row_outline_fold_buttons(vis_rows, ol_info, outline_w)
            if outline_w > 0
            else {}
        )

        for r, y, h in vis_rows:
            is_sel = any(r0 <= r <= r1 for r0, r1 in selected_rows)
            rect = QRectF(row_hdr_x, y, row_hdr_w, h)
            painter.fillRect(
                rect,
                QColor(_ui_theme.HEADER_ACTIVE_BG_COLOR if is_sel else _ui_theme.HEADER_BG_COLOR),
            )
            painter.setPen(QColor(_ui_theme.HEADER_BORDER_COLOR))
            painter.drawLine(QPointF(row_hdr_x, y + h), QPointF(row_hdr_x + row_hdr_w, y + h))
            painter.drawLine(QPointF(row_sep_x, y), QPointF(row_sep_x, y + h))
            if is_sel:
                painter.setPen(QPen(QColor(_ui_theme.SELECTION_BORDER_COLOR), 2.5))
                sel_line_x = (row_sep_x + 1.5) if self._right_to_left else (row_sep_x - 1.5)
                painter.drawLine(QPointF(sel_line_x, y), QPointF(sel_line_x, y + h))
            painter.setFont(active_font if is_sel else normal_font)
            in_filtered_range = any(fr0 <= r <= fr1 for fr0, fr1 in filtered_ranges)
            txt_color = (
                _ui_theme.HEADER_ACTIVE_TEXT_COLOR
                if is_sel
                else ("#185ABD" if in_filtered_range else _ui_theme.HEADER_TEXT_COLOR)
            )
            painter.setPen(QColor(txt_color))
            painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, str(r + 1))

            if outline_w > 0:
                gutter_rect = QRectF(row_gutter_x, y, float(outline_w), h)
                painter.fillRect(gutter_rect, QColor(_ui_theme.HEADER_BG_COLOR))
                cur_lvl = int(ol_levels.get(r, 0))
                if cur_lvl > 0:
                    painter.setPen(QPen(QColor("#666666"), 1.0))
                    painter.drawLine(QPointF(row_gutter_x + outline_w * 0.5, y), QPointF(row_gutter_x + outline_w * 0.5, y + h))
                b_rect = row_fold_btns.get(r)
                if b_rect is not None:
                    painter.fillRect(b_rect, QColor(_ui_theme.GRID_BG_COLOR))
                    painter.setPen(QPen(QColor(_ui_theme.SUBTLE_TEXT_COLOR), 1.0))
                    painter.drawRect(b_rect)
                    cx, cy = b_rect.center().x(), b_rect.center().y()
                    painter.drawLine(QPointF(cx - 2.5, cy), QPointF(cx + 2.5, cy))
                    if r in ol_collapsed:
                        painter.drawLine(QPointF(cx, cy - 2.5), QPointF(cx, cy + 2.5))

        painter.setClipRect(vp)
        full_corner = QRectF(row_hdr_base_x, 0.0, float(rh_w), float(ch_h))
        painter.fillRect(full_corner, QColor(_ui_theme.HEADER_BG_COLOR))
        corner_rect = QRectF(row_hdr_x, col_hdr_y, row_hdr_w, col_hdr_h)
        painter.setPen(QColor(_ui_theme.HEADER_BORDER_COLOR))
        painter.drawRect(corner_rect)
        if self._right_to_left:
            tri = QPolygonF(
                [
                    QPointF(row_hdr_x + 3.5, col_hdr_y + 4.5),
                    QPointF(row_hdr_x + 3.5, ch_h - 3.5),
                    QPointF(row_hdr_x + 14.5, ch_h - 3.5),
                ]
            )
        else:
            tri = QPolygonF(
                [
                    QPointF(rh_w - 3.5, col_hdr_y + 4.5),
                    QPointF(rh_w - 3.5, ch_h - 3.5),
                    QPointF(rh_w - 14.5, ch_h - 3.5),
                ]
            )
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setBrush(QColor(_ui_theme.CORNER_TRIANGLE_COLOR))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.drawPolygon(tri)
        painter.restore()
        painter.setBrush(Qt.BrushStyle.NoBrush)

    # ---- Hit testing & mouse ----

    def _split_quadrant_at_pos(
        self, pos: QPointF
    ) -> tuple[str, list[tuple[int, float, float]], list[tuple[int, float, float]]]:
        frozen_rows, scroll_rows, frozen_cols, scroll_cols, rh_w, ch_h, frozen_h, frozen_w, vp = (
            self._pane_geometry()
        )
        pr, pc, is_split = self._effective_panes()
        grid_left, grid_right, _ = self._grid_bounds(vp, rh_w, ch_h)
        gap_y = 4.0 if (is_split and pr > 0 and frozen_rows) else 0.0
        gap_x = 4.0 if (is_split and pc > 0 and frozen_cols) else 0.0
        in_top = bool(frozen_rows) and (pos.y() < float(ch_h) + frozen_h + gap_y * 0.5)
        if self._right_to_left:
            in_first_col = bool(frozen_cols) and (pos.x() >= (grid_right - frozen_w) - gap_x * 0.5)
        else:
            in_first_col = bool(frozen_cols) and (pos.x() < grid_left + frozen_w + gap_x * 0.5)
        q_rows = frozen_rows if in_top else (scroll_rows or frozen_rows)
        q_cols = frozen_cols if in_first_col else (scroll_cols or frozen_cols)
        if pr > 0 and pc > 0:
            pane_key = (
                "topLeft"
                if (in_top and in_first_col)
                else ("topRight" if in_top else ("bottomLeft" if in_first_col else "bottomRight"))
            )
        elif pr > 0:
            pane_key = "topLeft" if in_top else "bottomLeft"
        elif pc > 0:
            pane_key = "topLeft" if in_first_col else "topRight"
        else:
            pane_key = "bottomRight"
        return pane_key, q_rows, q_cols

    def _split_counts_for_pos(self, pos: QPointF) -> tuple[int, int]:
        vp = self._viewport_rect()
        rh_w = self._row_header_width()
        ch_h = self._col_header_height()
        grid_left, grid_right, _ = self._grid_bounds(vp, rh_w, ch_h)
        dy = pos.y() - float(ch_h)
        if dy <= 10.0:
            new_sr = 0
        else:
            acc_h = 0.0
            new_sr = 0
            r = 0
            while r < 200:
                vis_r = self._bridge.next_visible_row(r, 250)
                if vis_r is None:
                    break
                h = self._row_height_px(vis_r)
                if acc_h + h * 0.5 >= dy:
                    break
                acc_h += h
                new_sr = vis_r + 1
                r = vis_r + 1
            new_sr = max(1, new_sr)

        dx = (grid_right - pos.x()) if self._right_to_left else (pos.x() - grid_left)
        if dx <= 10.0:
            new_sc = 0
        else:
            acc_w = 0.0
            new_sc = 0
            c = 0
            while c < 100:
                vis_c = self._bridge.next_visible_col(c, 150)
                if vis_c is None:
                    break
                w = self._col_width_px(vis_c)
                if acc_w + w * 0.5 >= dx:
                    break
                acc_w += w
                new_sc = vis_c + 1
                c = vis_c + 1
            new_sc = max(1, new_sc)
        return new_sr, new_sc

    def _hit_test(self, pos: QPointF) -> tuple[str, int, int]:
        x, y = pos.x(), pos.y()
        vp = self._viewport_rect()
        rh_w = self._row_header_width()
        ch_h = self._col_header_height()
        grid_left, grid_right, row_hdr_base_x = self._grid_bounds(vp, rh_w, ch_h)
        vis_rows = self._visible_rows()
        vis_cols = self._visible_cols()
        outline_w = self.outline_row_margin_width()
        col_outline_h = self.outline_col_margin_height()

        if row_hdr_base_x <= x < row_hdr_base_x + rh_w and y < ch_h:
            return "corner", 0, 0

        in_grid_area = grid_left <= x < grid_right and y >= ch_h
        if in_grid_area:
            divs = self.split_divider_rects()
            if "both" in divs and divs["both"].contains(pos):
                return "split_both", 0, 0
            if "h" in divs and divs["h"].contains(pos):
                return "split_h", 0, 0
            if "v" in divs and divs["v"].contains(pos):
                return "split_v", 0, 0

            if self._view_mode == "page_layout":
                for band, sec, zrect in self.page_layout_hf_rects():
                    if zrect.contains(pos):
                        return "pl_hf_zone", (0 if band == "header" else 1), ("left", "center", "right").index(sec)
                for side, _inch, _px, p1, p2 in self.page_layout_margin_guides():
                    side_idx = ("left", "right", "top", "bottom").index(side)
                    if side in ("left", "right"):
                        if min(p1.y(), p2.y()) - 4.0 <= y <= max(p1.y(), p2.y()) + 4.0 and abs(x - p1.x()) <= 5.0:
                            return "pl_margin", side_idx, 0
                    else:
                        if min(p1.x(), p2.x()) - 4.0 <= x <= max(p1.x(), p2.x()) + 4.0 and abs(y - p1.y()) <= 5.0:
                            return "pl_margin", side_idx, 0

            dv_btn = self.dv_dropdown_button_rect()
            if dv_btn is not None and dv_btn.contains(pos):
                ar, ac = self.active_cell()
                return "dv_dropdown", ar, ac

            err_badge = self.error_badge_rect()
            if err_badge is not None and err_badge.contains(pos):
                ar, ac = self.active_cell()
                return "error_badge", ar, ac

            r0, c0, r1, c1 = self.selection_range()
            if y >= ch_h and vis_rows and vis_cols:
                _pk_pe, pe_rows, pe_cols = self._split_quadrant_at_pos(pos)
                pe_rows = pe_rows or vis_rows
                pe_cols = pe_cols or vis_cols
                pe_r = pe_rows[-1][0]
                for rr, ry, rh in pe_rows:
                    if ry <= y < ry + rh:
                        pe_r = rr
                        break
                pe_c, pe_cx, pe_cw = pe_cols[-1]
                for cc, cx, cw in pe_cols:
                    if cx <= x < cx + cw:
                        pe_c, pe_cx, pe_cw = cc, cx, cw
                        break
                if (pe_r, pe_c) in self._pivot_expand_button_map():
                    in_btn_x = (
                        (pe_cx + pe_cw - 18.0 <= x <= pe_cx + pe_cw)
                        if self._right_to_left
                        else (pe_cx <= x <= pe_cx + 18.0)
                    )
                    if in_btn_x:
                        return "pivot_expand", pe_r, pe_c

            rect = self._cell_rect(r1, c1)
            if rect is not None:
                hx = float(rect.x()) if self._right_to_left else float(rect.x() + rect.width())
                hy = float(rect.y() + rect.height())
                if abs(x - hx) <= 6.0 and abs(y - hy) <= 6.0:
                    return "fill_handle", r1, c1

            if (r1 - r0 + 1) * (c1 - c0 + 1) <= 100_000:
                sel_rs = [(rr, ry, rh) for rr, ry, rh in vis_rows if r0 <= rr <= r1]
                sel_cs = [(cc, cx, cw) for cc, cx, cw in vis_cols if c0 <= cc <= c1]
                if sel_rs and sel_cs:
                    top_y = sel_rs[0][1]
                    bot_y = sel_rs[-1][1] + sel_rs[-1][2]
                    left_x = min(cx for _, cx, _ in sel_cs)
                    right_x = max(cx + cw for _, cx, cw in sel_cs)
                    tol = min(4.0, max(2.0, min(bot_y - top_y, right_x - left_x) * 0.22))
                    in_h = (left_x - 3.0) <= x <= (right_x + 3.0)
                    in_v = (top_y - 3.0) <= y <= (bot_y + 3.0)
                    on_border = (
                        (sel_rs[0][0] == r0 and abs(y - top_y) <= tol and in_h)
                        or (sel_rs[-1][0] == r1 and abs(y - bot_y) <= tol and in_h)
                        or (sel_cs[0][0] == c0 and abs(x - (right_x if self._right_to_left else left_x)) <= tol and in_v)
                        or (sel_cs[-1][0] == c1 and abs(x - (left_x if self._right_to_left else right_x)) <= tol and in_v)
                    )
                    if on_border:
                        cy = min(max(y, top_y + 1.0), max(top_y + 1.0, bot_y - 1.0))
                        cx = min(max(x, left_x + 1.0), max(left_x + 1.0, right_x - 1.0))
                        hr = next((rr for rr, ry, rh in sel_rs if ry <= cy < ry + rh), sel_rs[-1][0])
                        hc = next((cc for cc, cpx, cw in sel_cs if cpx <= cx < cpx + cw), sel_cs[-1][0])
                        return "move_border", hr, hc

        if y < ch_h and grid_left <= x < grid_right:
            _, _q_rows, q_cols = self._split_quadrant_at_pos(pos)
            hdr_cols = q_cols or vis_cols
            if col_outline_h > 0 and y < col_outline_h:
                ol_info = self._bridge.get_outline_info()
                for c, brect in self._col_outline_fold_buttons(hdr_cols, ol_info, col_outline_h).items():
                    if brect.adjusted(-2.0, -2.0, 2.0, 2.0).contains(pos):
                        return "outline_col_fold", 0, c
                for c, cx, cw in hdr_cols:
                    if cx <= x <= cx + cw:
                        return "outline_gutter", 0, c
                return "outline_gutter", 0, (hdr_cols[-1][0] if hdr_cols else self._left_col)

            for c, cx, cw in hdr_cols:
                edge_x = cx if self._right_to_left else (cx + cw)
                if abs(x - edge_x) <= 4.0:
                    return "col_resize", 0, c
                if cx <= x <= cx + cw:
                    return "col_header", 0, c
            last_c = hdr_cols[-1][0] if hdr_cols else self._left_col
            return "col_header", 0, last_c

        if row_hdr_base_x <= x < row_hdr_base_x + rh_w and y >= ch_h:
            _, q_rows, _q_cols = self._split_quadrant_at_pos(pos)
            hdr_rows = q_rows or vis_rows
            in_row_outline = (
                outline_w > 0
                and (
                    (x >= row_hdr_base_x + rh_w - outline_w)
                    if self._right_to_left
                    else (x < outline_w)
                )
            )
            if in_row_outline:
                ol_info = self._bridge.get_outline_info()
                for r, brect in self._row_outline_fold_buttons(hdr_rows, ol_info, outline_w).items():
                    if brect.adjusted(-2.0, -2.0, 2.0, 2.0).contains(pos):
                        return "outline_fold", r, 0
                for r, ry, rh in hdr_rows:
                    if ry <= y <= ry + rh:
                        return "outline_gutter", r, 0
                return "outline_gutter", (hdr_rows[-1][0] if hdr_rows else self._top_row), 0

            for r, ry, rh in hdr_rows:
                if abs(y - (ry + rh)) <= 4.0:
                    return "row_resize", r, 0
                if ry <= y <= ry + rh:
                    return "row_header", r, 0
            last_r = hdr_rows[-1][0] if hdr_rows else self._top_row
            return "row_header", last_r, 0

        _pane_k, q_rows, q_cols = self._split_quadrant_at_pos(pos)
        hit_r = q_rows[-1][0] if q_rows else self._top_row
        hit_ry, hit_rh = (q_rows[-1][1], q_rows[-1][2]) if q_rows else (0.0, 20.0)
        for r, ry, rh in q_rows:
            if ry <= y < ry + rh:
                hit_r, hit_ry, hit_rh = r, ry, rh
                break
        if q_rows and y < q_rows[0][1]:
            hit_r, hit_ry, hit_rh = q_rows[0]

        hit_c = q_cols[-1][0] if q_cols else self._left_col
        hit_cx, hit_cw = (q_cols[-1][1], q_cols[-1][2]) if q_cols else (0.0, 64.0)
        for c, cx, cw in q_cols:
            if cx <= x < cx + cw:
                hit_c, hit_cx, hit_cw = c, cx, cw
                break
        if q_cols and (x > q_cols[0][1] + q_cols[0][2] if self._right_to_left else x < q_cols[0][1]):
            hit_c, hit_cx, hit_cw = q_cols[0]

        # Check clickable AutoFilter header dropdown button
        if (hit_r, hit_c) in self._filter_header_cells():
            if x >= hit_cx + hit_cw - 18.0 and y >= hit_ry + hit_rh - 18.0:
                return "filter_dropdown", hit_r, hit_c

        # Check clickable PivotTable [+] / [-] expand/collapse button
        if (hit_r, hit_c) in self._pivot_expand_button_map():
            in_btn_x = (hit_cx + hit_cw - 18.0 <= x <= hit_cx + hit_cw) if self._right_to_left else (hit_cx <= x <= hit_cx + 18.0)
            if in_btn_x:
                return "pivot_expand", hit_r, hit_c

        return "cell", hit_r, hit_c

    def _grid_cell_at_pos(self, pos: QPointF) -> tuple[int, int]:
        _pane_k, vis_rows, vis_cols = self._split_quadrant_at_pos(pos)
        hit_r = vis_rows[-1][0] if vis_rows else self._top_row
        for r, ry, rh in vis_rows:
            if ry <= pos.y() < ry + rh:
                hit_r = r
                break
        else:
            if vis_rows and pos.y() < vis_rows[0][1]:
                hit_r = vis_rows[0][0]
        hit_c = vis_cols[-1][0] if vis_cols else self._left_col
        for c, cx, cw in vis_cols:
            if cx <= pos.x() < cx + cw:
                hit_c = c
                break
        else:
            if vis_cols and (
                pos.x() > vis_cols[0][1] + vis_cols[0][2]
                if self._right_to_left
                else pos.x() < vis_cols[0][1]
            ):
                hit_c = vis_cols[0][0]
        return hit_r, hit_c

    def _execute_border_move(
        self,
        dest: tuple[int, int, int, int],
        *,
        copy: bool,
        paste_mode: str = "all",
        src_range: tuple[int, int, int, int] | None = None,
    ) -> None:
        r0, c0, r1, c1 = src_range if src_range is not None else self.selection_range()
        nr0, nc0, nr1, nc1 = dest
        if (nr0, nc0, nr1, nc1) == (r0, c0, r1, c1):
            return
        if not self._check_range_editable(nr0, nc0, nr1, nc1):
            return
        cut_mode = (not copy) and (paste_mode == "all")
        if cut_mode and not self._check_range_editable(r0, c0, r1, c1):
            return

        if paste_mode in ("all", "formats"):
            merges = list(self._bridge.merged_ranges())
            src_merges: list[tuple[int, int, int, int]] = []
            for mr0, mc0, mr1, mc1 in merges:
                if not (mr1 < r0 or mr0 > r1 or mc1 < c0 or mc0 > c1):
                    if not (r0 <= mr0 and mr1 <= r1 and c0 <= mc0 and mc1 <= c1):
                        self.status_notice.emit("Cannot move part of a merged cell.")
                        return
                    src_merges.append((mr0, mc0, mr1, mc1))

            blocking = merges if not cut_mode else [m for m in merges if m not in src_merges]
            dst_contained: list[tuple[int, int, int, int]] = []
            for mr0, mc0, mr1, mc1 in blocking:
                if not (mr1 < nr0 or mr0 > nr1 or mc1 < nc0 or mc0 > nc1):
                    if not (nr0 <= mr0 and mr1 <= nr1 and nc0 <= mc0 and mc1 <= nc1):
                        self.status_notice.emit("Cannot change part of a merged cell.")
                        return
                    dst_contained.append((mr0, mc0, mr1, mc1))

            dr, dc = nr0 - r0, nc0 - c0
            shifted_merges = [
                (mr0 + dr, mc0 + dc, mr1 + dr, mc1 + dc) for mr0, mc0, mr1, mc1 in src_merges
            ]
        else:
            src_merges = []
            dst_contained = []
            shifted_merges = []

        snap = self._bridge.copy_rich_snapshot((r0, c0, r1, c1), cut=cut_mode)
        if snap.get("too_large"):
            self.status_notice.emit("Selection is too large to move.")
            return
        undo_label = (
            "Move Cells"
            if cut_mode
            else ("Link Cells" if paste_mode == "link" else "Copy Cells")
        )
        try:
            with self._bridge.undo_group(undo_label):
                if cut_mode:
                    for mr0, mc0, mr1, mc1 in src_merges:
                        self._bridge.unmerge_cells(mr0, mc0, mr1, mc1)
                if dst_contained:
                    for mr0, mc0, mr1, mc1 in dst_contained:
                        self._bridge.unmerge_cells(mr0, mc0, mr1, mc1)
                rect = self._bridge.apply_rich_paste(
                    snap,
                    nr0,
                    nc0,
                    paste_mode=paste_mode,
                    clear_cut_source=cut_mode,
                )
                for smr0, smc0, smr1, smc1 in shifted_merges:
                    self._bridge.merge_cells(smr0, smc0, smr1, smc1)
        except ValueError as exc:
            self.status_notice.emit(str(exc))
            return
        if rect is not None:
            self._anchor = (rect[0], rect[1])
            self._lead = (rect[2], rect[3])
            self._bridge.set_selection((rect[0], rect[1]), [rect])
            if paste_mode == "link":
                verb = "Linked"
            elif not cut_mode:
                verb = "Copied"
            else:
                verb = "Moved"
            self.status_notice.emit(
                f"{verb} cells to {coord_to_a1(rect[0], rect[1])}"
            )

    def _close_border_drag_menu(self) -> None:
        menu = self._border_drag_menu
        self._border_drag_menu = None
        if menu is not None:
            try:
                menu.close()
                menu.deleteLater()
            except RuntimeError:
                pass

    def _begin_move_border_drag(
        self, pos: QPointF, mods: Qt.KeyboardModifier, button: Qt.MouseButton
    ) -> bool:
        r0, c0, r1, c1 = self.selection_range()
        sel_rs = [(rr, ry, rh) for rr, ry, rh in self._visible_rows() if r0 <= rr <= r1]
        sel_cs = [(cc, cx, cw) for cc, cx, cw in self._visible_cols() if c0 <= cc <= c1]
        if not (sel_rs and sel_cs):
            return False
        left_x, right_x = sel_cs[0][1], sel_cs[-1][1] + sel_cs[-1][2]
        top_y, bot_y = sel_rs[0][1], sel_rs[-1][1] + sel_rs[-1][2]
        inner_x = min(max(pos.x(), left_x + 2.0), max(left_x + 2.0, right_x - 2.0))
        inner_y = min(max(pos.y(), top_y + 2.0), max(top_y + 2.0, bot_y - 2.0))
        sr, sc = self._grid_cell_at_pos(QPointF(inner_x, inner_y))
        self._move_drag_shift = QPointF(inner_x - pos.x(), inner_y - pos.y())
        self._move_start_cell = (sr, sc)
        self._move_source_range = (r0, c0, r1, c1)
        self._move_dest_range = (r0, c0, r1, c1)
        self._move_drag_button = button
        ctrl = bool(mods & Qt.KeyboardModifier.ControlModifier)
        self._move_copy_mode = ctrl if button == Qt.MouseButton.LeftButton else False
        self._drag_mode = "move_cells"
        self.setCursor(
            Qt.CursorShape.DragCopyCursor
            if (button == Qt.MouseButton.LeftButton and ctrl)
            else Qt.CursorShape.SizeAllCursor
        )
        self.update()
        return True

    def _open_border_drag_menu(
        self,
        src_range: tuple[int, int, int, int],
        dest: tuple[int, int, int, int],
        global_pos: QPoint,
    ) -> QMenu:
        """Open Excel's right-drag border menu (Move/Copy/Values/Formats/Values+NumFmt/Link)."""
        self._close_border_drag_menu()
        menu = QMenu(self)
        menu.setObjectName("borderDragContextMenu")
        menu.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        menu.destroyed.connect(
            lambda _obj=None, m=menu: (
                setattr(self, "_border_drag_menu", None)
                if self._border_drag_menu is m
                else None
            )
        )
        self._border_drag_menu = menu

        specs = [
            ("Move Here", False, "all"),
            ("Copy Here", True, "all"),
            ("Copy Here as Values Only", True, "values"),
            ("Copy Here as Formats Only", True, "formats"),
            ("Copy Here as Values && Number Formatting", True, "values_numfmt"),
            ("Link Here", True, "link"),
        ]
        for label, is_copy, mode in specs:
            act = menu.addAction(label)
            act.triggered.connect(
                lambda _c=False, cp=is_copy, pm=mode: self._execute_border_move(
                    dest, copy=cp, paste_mode=pm, src_range=src_range
                )
            )
        menu.addSeparator()
        menu.addAction("Cancel")
        menu.popup(global_pos)
        return menu

    def _apply_inline_point_ref(self, r0: int, c0: int, r1: int, c1: int) -> None:
        anchor = self._edit_cell if self._edit_cell is not None else self.active_cell()
        ref = format_point_ref(
            r0, c0, r1, c1, r1c1=self._bridge.get_r1c1_mode(), anchor=anchor
        )
        cur_txt = self.editor.text()
        span = is_formula_point_position(
            cur_txt, self.editor.cursorPosition(), self.editor._point_ref_span
        )
        if span is None:
            return
        s, e = span
        new_txt = cur_txt[:s] + ref + cur_txt[e:]
        new_end = s + len(ref)
        self.editor._point_ref_span = (s, new_end)
        self.editor.setText(new_txt)
        self.editor.setCursorPosition(new_end)
        self.editor.textEdited.emit(new_txt)

    def mousePressEvent(self, event: QMouseEvent) -> None:
        self.hide_mini_toolbar()
        self._suppress_next_context_menu = False
        if event.button() == Qt.MouseButton.RightButton:
            pos = QPointF(event.position())
            kind, _r, _c = self._hit_test(pos)
            if kind == "move_border" and self._begin_move_border_drag(
                pos, event.modifiers(), Qt.MouseButton.RightButton
            ):
                event.accept()
                return
            super().mousePressEvent(event)
            return
        if event.button() != Qt.MouseButton.LeftButton:
            super().mousePressEvent(event)
            return

        kind, r, c = self._hit_test(event.position())
        mods = event.modifiers()
        ctrl = bool(mods & Qt.KeyboardModifier.ControlModifier)
        shift = bool(mods & Qt.KeyboardModifier.ShiftModifier)

        point_axis = "col" if kind == "col_header" else ("row" if kind == "row_header" else "cell")

        def _point_rect_for_hit(
            hr: int, hc: int, axis_mode: str, extend_existing: bool
        ) -> tuple[int, int, int, int]:
            if axis_mode == "col":
                anchor_c = self._point_anchor[1] if extend_existing else hc
                return (0, min(anchor_c, hc), MAX_ROWS - 1, max(anchor_c, hc))
            if axis_mode == "row":
                anchor_r = self._point_anchor[0] if extend_existing else hr
                return (min(anchor_r, hr), 0, max(anchor_r, hr), MAX_COLS - 1)
            anchor_r, anchor_c = self._point_anchor if extend_existing else (hr, hc)
            return (min(anchor_r, hr), min(anchor_c, hc), max(anchor_r, hr), max(anchor_c, hc))

        if self._editing_active:
            if (
                not ctrl
                and kind in ("cell", "row_header", "col_header")
                and self.editor.text().startswith("=")
                and is_formula_point_position(
                    self.editor.text(),
                    self.editor.cursorPosition(),
                    self.editor._point_ref_span,
                )
                is not None
            ):
                extend = (
                    shift
                    and self._point_anchor_valid
                    and self._point_axis_mode == point_axis
                    and self.editor._point_ref_span is not None
                )
                if not extend:
                    self._point_anchor = (
                        0 if point_axis == "col" else r,
                        0 if point_axis == "row" else c,
                    )
                    self._point_axis_mode = point_axis
                    self._point_anchor_valid = True
                pr0, pc0, pr1, pc1 = _point_rect_for_hit(r, c, self._point_axis_mode, extend)
                self._drag_mode = "formula_point"
                self._point_lead = (r, c)
                self._apply_inline_point_ref(pr0, pc0, pr1, pc1)
                self.editor.setFocus(Qt.FocusReason.OtherFocusReason)
                event.accept()
                return
            self.commit_edit(self.editor.text())
        elif not ctrl and kind in ("cell", "row_header", "col_header") and self._external_point_handler is not None:
            has_ext_span = self._external_point_handler("has_active_span", 0, 0, 0, 0)
            extend_ext = (
                shift
                and self._point_anchor_valid
                and self._point_axis_mode == point_axis
                and has_ext_span
            )
            if not extend_ext:
                self._point_anchor = (
                    0 if point_axis == "col" else r,
                    0 if point_axis == "row" else c,
                )
                self._point_axis_mode = point_axis
            pr0, pc0, pr1, pc1 = _point_rect_for_hit(r, c, self._point_axis_mode, extend_ext)
            if self._external_point_handler("press", pr0, pc0, pr1, pc1):
                self._point_anchor_valid = True
                self._drag_mode = "formula_point_external"
                self._point_lead = (r, c)
                event.accept()
                return
            self._point_anchor_valid = False

        self._point_anchor_valid = False
        if self._end_mode:
            self._end_mode = False
            self._emit_nav_mode()
        self.setFocus(Qt.FocusReason.MouseFocusReason)

        vp = self._viewport_rect()
        rh_w = self._row_header_width()
        ch_h = self._col_header_height()
        grid_left, grid_right, _rh_x = self._grid_bounds(vp, rh_w, ch_h)
        in_grid_pos = grid_left <= event.position().x() < grid_right and event.position().y() >= ch_h

        if kind == "pl_hf_zone":
            band = ("header", "footer")[r]
            sec = ("left", "center", "right")[c]
            self.edit_page_layout_zone(band, sec)
            event.accept()
            return
        if kind == "pl_margin":
            side = ("left", "right", "top", "bottom")[r]
            margins = self._bridge.get_page_setup().get("margins", {})
            cur_in = float(margins.get(side, 0.7 if side in ("left", "right") else 0.75))
            anchor_px = float(event.position().x() if side in ("left", "right") else event.position().y())
            self._drag_mode = "pl_margin"
            self._page_layout_margin_drag = (side, cur_in, anchor_px)
            self.setCursor(Qt.CursorShape.SplitHCursor if side in ("left", "right") else Qt.CursorShape.SplitVCursor)
            event.accept()
            return
        if kind in ("split_h", "split_v", "split_both"):
            sr, sc = self._bridge.get_split_panes()
            self._drag_mode = kind
            self._split_drag_preview = (sr, sc)
            self.setCursor(
                Qt.CursorShape.SizeAllCursor
                if kind == "split_both"
                else (Qt.CursorShape.SplitVCursor if kind == "split_h" else Qt.CursorShape.SplitHCursor)
            )
            event.accept()
            return

        if (
            self._ink_tool_mode != "off"
            and in_grid_pos
        ):
            sx, sy = self._screen_to_sheet_point(event.position())
            if self._ink_tool_mode == "eraser":
                try:
                    self._erase_ink_at_sheet_point(sx, sy)
                except ValueError as exc:
                    self.status_notice.emit(str(exc))
                event.accept()
                return
            self._drag_mode = "ink_stroke"
            self._active_ink_points = [(sx, sy)]
            self.update()
            event.accept()
            return

        if in_grid_pos:
            brk = self._hit_test_page_break(event.position())
            if brk is not None:
                axis, idx, was_manual = brk
                self._drag_mode = "drag_row_break" if axis == "row" else "drag_col_break"
                self._drag_break_old_idx = int(idx)
                self._drag_break_new_idx = int(idx)
                self._drag_break_was_manual = bool(was_manual)
                self.setCursor(
                    Qt.CursorShape.SplitVCursor if axis == "row" else Qt.CursorShape.SplitHCursor
                )
                return
            if self._handle_float_mouse_press(event.position(), ctrl):
                return
            self._clear_float_selection()

        if kind in ("cell", "row_header", "col_header"):
            fr, fc = self._freeze_panes()
            sr, sc = self._bridge.get_split_panes()
            if not (fr or fc) and (sr > 0 or sc > 0):
                p_key, _, _ = self._split_quadrant_at_pos(event.position())
                if p_key != self._active_pane:
                    self._active_pane = p_key
                    self._sync_freeze_scroll_bounds()

        if kind == "corner":
            if not self._bridge._is_range_selectable(0, 0, MAX_ROWS - 1, MAX_COLS - 1):
                self.status_notice.emit("Selection is restricted on protected sheet.")
                return
            self._anchor = (0, 0)
            self._lead = (MAX_ROWS - 1, MAX_COLS - 1)
            self._bridge.set_selection((0, 0), [(0, 0, MAX_ROWS - 1, MAX_COLS - 1)])
            if self._is_single_painter_style():
                self._apply_format_painter_to(0, 0, MAX_ROWS - 1, MAX_COLS - 1)
        elif kind == "col_resize":
            self._drag_mode = "resize_col"
            self._drag_target_index = c
            self._drag_start_pos = event.position().x()
            self._drag_start_size = self._bridge.get_col_width(c)
            self._drag_preview_size = self._drag_start_size
        elif kind == "row_resize":
            self._drag_mode = "resize_row"
            self._drag_target_index = r
            self._drag_start_pos = event.position().y()
            self._drag_start_size = self._bridge.get_row_height(r)
            self._drag_preview_size = self._drag_start_size
        elif kind == "col_header":
            fr, _ = self._freeze_panes()
            active_r = max(fr, self._top_row)
            if not self._bridge._is_range_selectable(0, c, MAX_ROWS - 1, c):
                self.status_notice.emit("Selection is restricted on protected sheet.")
                return
            self._drag_pre_selection = (self._anchor, self._lead, list(self._bridge.selection_ranges()))
            self._drag_mode = "cols"
            self._anchor = (0, c)
            self._lead = (MAX_ROWS - 1, c)
            col_rng = (0, c, MAX_ROWS - 1, c)
            if ctrl or self._add_mode:
                ranges = self._append_unique_range(self._bridge.selection_ranges(), col_rng)
                self._bridge.set_selection((active_r, c), ranges)
            else:
                self._bridge.set_selection((active_r, c), [col_rng])
        elif kind == "row_header":
            _, fc = self._freeze_panes()
            active_c = max(fc, self._left_col)
            if not self._bridge._is_range_selectable(r, 0, r, MAX_COLS - 1):
                self.status_notice.emit("Selection is restricted on protected sheet.")
                return
            self._drag_pre_selection = (self._anchor, self._lead, list(self._bridge.selection_ranges()))
            self._drag_mode = "rows"
            self._anchor = (r, 0)
            self._lead = (r, MAX_COLS - 1)
            row_rng = (r, 0, r, MAX_COLS - 1)
            if ctrl or self._add_mode:
                ranges = self._append_unique_range(self._bridge.selection_ranges(), row_rng)
                self._bridge.set_selection((r, active_c), ranges)
            else:
                self._bridge.set_selection((r, active_c), [row_rng])
        elif kind == "outline_fold":
            ol = self._bridge.get_outline_info()
            collapsed_now = r in set(ol.get("collapsed_rows", []))
            self._run_bridge_edit(
                lambda: self._bridge.toggle_row_outline_group(r, not collapsed_now)
            )
            self.update()
            return
        elif kind == "outline_col_fold":
            ol = self._bridge.get_outline_info()
            collapsed_now = c in set(ol.get("collapsed_cols", []))
            self._run_bridge_edit(
                lambda: self._bridge.toggle_col_outline_group(c, not collapsed_now)
            )
            self.update()
            return
        elif kind == "outline_gutter":
            return
        elif kind == "filter_dropdown":
            self.open_auto_filter_popup(r, c)
            return
        elif kind == "pivot_expand":
            btn = self._pivot_expand_button_map().get((r, c))
            if btn is not None:
                self._run_bridge_edit(
                    lambda b=btn: self._bridge.set_pivot_item_detail(
                        int(b["pivot_id"]),
                        str(b["field_name"]),
                        str(b["item_label"]),
                        show_detail=bool(b.get("collapsed", False)),
                    )
                )
                self.update()
            return
        elif kind == "dv_dropdown":
            self.open_dv_dropdown_popup()
            return
        elif kind == "error_badge":
            self.open_error_action_menu(event.globalPosition().toPoint())
            return
        elif kind == "fill_handle":
            self._drag_mode = "fill_handle"
            self._fill_drag_target = (r, c)
            self._fill_ctrl_mode = ctrl
        elif kind == "move_border":
            self._begin_move_border_drag(event.position(), event.modifiers(), Qt.MouseButton.LeftButton)
            return
        else:
            if not self._bridge._is_coord_selectable(r, c):
                self.status_notice.emit("Selection is restricted on protected sheet.")
                return
            if shift or (self._extend_mode and not ctrl):
                rng = self._expand_range_for_merges(
                    min(self._anchor[0], r),
                    min(self._anchor[1], c),
                    max(self._anchor[0], r),
                    max(self._anchor[1], c),
                )
                if not self._bridge._is_range_selectable(*rng):
                    self.status_notice.emit("Selection is restricted on protected sheet.")
                    return
                self._drag_pre_selection = (self._anchor, self._lead, list(self._bridge.selection_ranges()))
                self._drag_mode = "cells"
                self._lead = (r, c)
                self._commit_extend_selection(rng)
            elif ctrl or self._add_mode:
                anchor, span = self._resolve_merge_span(r, c)
                link_cell = (
                    anchor
                    if self._bridge.get_cell_hyperlink(*anchor) is not None
                    else ((r, c) if self._bridge.get_cell_hyperlink(r, c) is not None else None)
                )
                if ctrl and event.button() == Qt.MouseButton.LeftButton and link_cell is not None:
                    if self._bridge._is_range_selectable(*span):
                        self._anchor = anchor
                        self._lead = (span[2], span[3])
                        self._bridge.set_selection(anchor, [span])
                    self.open_hyperlink_at(*link_cell)
                    self.update()
                    return
                if not self._bridge._is_range_selectable(*span):
                    self.status_notice.emit("Selection is restricted on protected sheet.")
                    return
                self._drag_pre_selection = (self._anchor, self._lead, list(self._bridge.selection_ranges()))
                self._drag_mode = "cells"
                self._anchor = anchor
                self._lead = (span[2], span[3])
                ranges = self._append_unique_range(self._bridge.selection_ranges(), span)
                self._bridge.set_selection(anchor, ranges)
            else:
                anchor, span = self._resolve_merge_span(r, c)
                if not self._bridge._is_range_selectable(*span):
                    self.status_notice.emit("Selection is restricted on protected sheet.")
                    return
                self._drag_pre_selection = (self._anchor, self._lead, list(self._bridge.selection_ranges()))
                self._drag_mode = "cells"
                self._anchor = anchor
                self._lead = (span[2], span[3])
                self._bridge.set_selection(anchor, [span])
        self.update()

    def _stop_auto_scroll(self) -> None:
        self._last_drag_pos = None
        if self._auto_scroll_timer.isActive():
            self._auto_scroll_timer.stop()

    def _auto_scroll_delta_for(self, pos: QPointF) -> tuple[int, int]:
        mode = self._drag_mode
        if mode not in (
            "cells",
            "cols",
            "rows",
            "fill_handle",
            "move_cells",
            "formula_point",
            "formula_point_external",
        ):
            return 0, 0
        fr, fc = self._freeze_panes()
        _, _, _, _, rh_w, ch_h, frozen_h, frozen_w, vp = self._pane_geometry()
        x_min = rh_w + frozen_w
        y_min = ch_h + frozen_h
        x_max = float(vp.x() + vp.width())
        y_max = float(vp.y() + vp.height())

        dr = 0
        dc = 0
        if mode != "cols":
            if pos.y() > y_max and self._top_row < MAX_ROWS - 1:
                dr = 3 if (pos.y() - y_max) >= 32.0 else 1
            elif pos.y() < y_min and self._top_row > fr:
                dr = -3 if (y_min - pos.y()) >= 32.0 else -1
        if mode != "rows":
            if pos.x() > x_max and self._left_col < MAX_COLS - 1:
                dc = 3 if (pos.x() - x_max) >= 32.0 else 1
            elif pos.x() < x_min and self._left_col > fc:
                dc = -3 if (x_min - pos.x()) >= 32.0 else -1
        return dr, dc

    def _update_drag_autoscroll(self, pos: QPointF) -> None:
        self._last_drag_pos = pos
        dr, dc = self._auto_scroll_delta_for(pos)
        if dr != 0 or dc != 0:
            if not self._auto_scroll_timer.isActive():
                self._auto_scroll_timer.start()
        elif self._auto_scroll_timer.isActive():
            self._auto_scroll_timer.stop()

    def _on_auto_scroll_tick(self) -> None:
        if self._drag_mode is None or self._last_drag_pos is None:
            self._stop_auto_scroll()
            return
        dr, dc = self._auto_scroll_delta_for(self._last_drag_pos)
        if dr == 0 and dc == 0:
            self._auto_scroll_timer.stop()
            return
        fr, fc = self._freeze_panes()
        new_top = max(fr, min(MAX_ROWS - 1, self._top_row + dr))
        new_left = max(fc, min(MAX_COLS - 1, self._left_col + dc))
        if new_top == self._top_row and new_left == self._left_col:
            self._auto_scroll_timer.stop()
            return
        self.scroll_to(new_top, new_left)
        self._apply_active_drag_at(self._last_drag_pos, QApplication.keyboardModifiers())

    def _apply_active_drag_at(self, pos: QPointF, mods: Qt.KeyboardModifier) -> bool:
        if self._drag_mode == "formula_point":
            r, c = self._grid_cell_at_pos(pos)
            if (r, c) != self._point_lead:
                self._point_lead = (r, c)
                if self._point_axis_mode == "col":
                    pr0, pc0, pr1, pc1 = (0, min(self._point_anchor[1], c), MAX_ROWS - 1, max(self._point_anchor[1], c))
                elif self._point_axis_mode == "row":
                    pr0, pc0, pr1, pc1 = (min(self._point_anchor[0], r), 0, max(self._point_anchor[0], r), MAX_COLS - 1)
                else:
                    pr0, pr1 = min(self._point_anchor[0], r), max(self._point_anchor[0], r)
                    pc0, pc1 = min(self._point_anchor[1], c), max(self._point_anchor[1], c)
                self._apply_inline_point_ref(pr0, pc0, pr1, pc1)
            return True
        if self._drag_mode == "formula_point_external":
            r, c = self._grid_cell_at_pos(pos)
            if (r, c) != self._point_lead and self._external_point_handler is not None:
                self._point_lead = (r, c)
                if self._point_axis_mode == "col":
                    pr0, pc0, pr1, pc1 = (0, min(self._point_anchor[1], c), MAX_ROWS - 1, max(self._point_anchor[1], c))
                elif self._point_axis_mode == "row":
                    pr0, pc0, pr1, pc1 = (min(self._point_anchor[0], r), 0, max(self._point_anchor[0], r), MAX_COLS - 1)
                else:
                    pr0, pr1 = min(self._point_anchor[0], r), max(self._point_anchor[0], r)
                    pc0, pc1 = min(self._point_anchor[1], c), max(self._point_anchor[1], c)
                self._external_point_handler("drag", pr0, pc0, pr1, pc1)
            return True
        if self._drag_mode == "cells":
            r, c = self._grid_cell_at_pos(pos)
            if (r, c) != self._lead:
                rng = self._expand_range_for_merges(
                    min(self._anchor[0], r),
                    min(self._anchor[1], c),
                    max(self._anchor[0], r),
                    max(self._anchor[1], c),
                )
                if not self._bridge._is_range_selectable(*rng):
                    return True
                self._lead = (r, c)
                self._commit_extend_selection(rng)
                self._emit_selection_dimensions(self.selection_range())
                self.update()
            return True
        if self._drag_mode == "cols":
            _, c = self._grid_cell_at_pos(pos)
            fr, _ = self._freeze_panes()
            active_r = max(fr, self._top_row)
            c0, c1 = min(self._anchor[1], c), max(self._anchor[1], c)
            col_rng = (0, c0, MAX_ROWS - 1, c1)
            if not self._bridge._is_range_selectable(*col_rng):
                return True
            self._lead = (MAX_ROWS - 1, c)
            ranges = self._bridge.selection_ranges()
            if len(ranges) > 1:
                ranges[-1] = col_rng
                self._bridge.set_selection((active_r, self._anchor[1]), ranges)
            else:
                self._bridge.set_selection((active_r, self._anchor[1]), [col_rng])
            self._emit_selection_dimensions(col_rng)
            self.update()
            return True
        if self._drag_mode == "rows":
            r, _ = self._grid_cell_at_pos(pos)
            _, fc = self._freeze_panes()
            active_c = max(fc, self._left_col)
            r0, r1 = min(self._anchor[0], r), max(self._anchor[0], r)
            row_rng = (r0, 0, r1, MAX_COLS - 1)
            if not self._bridge._is_range_selectable(*row_rng):
                return True
            self._lead = (r, MAX_COLS - 1)
            ranges = self._bridge.selection_ranges()
            if len(ranges) > 1:
                ranges[-1] = row_rng
                self._bridge.set_selection((self._anchor[0], active_c), ranges)
            else:
                self._bridge.set_selection((self._anchor[0], active_c), [row_rng])
            self._emit_selection_dimensions(row_rng)
            self.update()
            return True
        if self._drag_mode == "fill_handle":
            r, c = self._grid_cell_at_pos(pos)
            self._fill_drag_target = (r, c)
            self._fill_ctrl_mode = bool(mods & Qt.KeyboardModifier.ControlModifier)
            sr0, sc0, sr1, sc1 = self.selection_range()
            self._emit_selection_dimensions(
                (min(sr0, r), min(sc0, c), max(sr1, r), max(sc1, c))
            )
            self.update()
            return True
        if self._drag_mode == "move_cells":
            if self._move_start_cell is not None:
                r0, c0, r1, c1 = self._move_source_range or self.selection_range()
                cur_r, cur_c = self._grid_cell_at_pos(pos + self._move_drag_shift)
                dr = max(-r0, min((MAX_ROWS - 1) - r1, cur_r - self._move_start_cell[0]))
                dc = max(-c0, min((MAX_COLS - 1) - c1, cur_c - self._move_start_cell[1]))
                self._move_dest_range = (r0 + dr, c0 + dc, r1 + dr, c1 + dc)
                if self._move_drag_button == Qt.MouseButton.RightButton:
                    self._move_copy_mode = False
                    self.setCursor(Qt.CursorShape.SizeAllCursor)
                else:
                    self._move_copy_mode = bool(mods & Qt.KeyboardModifier.ControlModifier)
                    self.setCursor(
                        Qt.CursorShape.DragCopyCursor
                        if self._move_copy_mode
                        else Qt.CursorShape.SizeAllCursor
                    )
                self.update()
            return True
        return False

    def _emit_selection_dimensions(self, rect: tuple[int, int, int, int]) -> None:
        r0, c0, r1, c1 = rect
        rows = max(1, r1 - r0 + 1)
        cols = max(1, c1 - c0 + 1)
        self.selection_dimensions_changed.emit(f"{rows}R x {cols}C")

    def _clear_selection_dimensions(self) -> None:
        self.selection_dimensions_changed.emit("")

    def hideEvent(self, event) -> None:  # type: ignore[override]
        self._suppress_next_context_menu = False
        self._stop_auto_scroll()
        self._clear_scroll_tooltip()
        self._clear_comment_hover()
        self._clear_selection_dimensions()
        self._close_border_drag_menu()
        if self._error_action_menu is not None:
            try:
                self._error_action_menu.close()
            except RuntimeError:
                pass
            self._error_action_menu = None
        super().hideEvent(event)

    def focusOutEvent(self, event) -> None:  # type: ignore[override]
        if self._drag_mode is None:
            self._stop_auto_scroll()
        super().focusOutEvent(event)

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        if self._drag_mode is None and self.object_drag.pending is not None:
            self.setCursor(Qt.CursorShape.CrossCursor)
            return
        pos = event.position()
        if self._drag_mode == "ink_stroke":
            sx, sy = self._screen_to_sheet_point(pos)
            self._active_ink_points.append((sx, sy))
            self.update()
            return
        if self._apply_active_drag_at(pos, event.modifiers()):
            self._update_drag_autoscroll(pos)
            return
        if self._drag_mode == "pl_margin" and self._page_layout_margin_drag is not None:
            side, base_in, anchor_px = self._page_layout_margin_drag
            dpi = 96.0 * max(0.2, self._zoom)
            cur_px = float(pos.x() if side in ("left", "right") else pos.y())
            sign = -1.0 if side in ("right", "bottom") else 1.0
            new_in = max(0.1, min(4.0, base_in + sign * ((cur_px - anchor_px) / dpi)))
            self._page_layout_margin_drag = (side, new_in, cur_px)
            self.update()
            return
        if self._drag_mode in ("split_h", "split_v", "split_both"):
            cur_sr, cur_sc = self._split_drag_preview if self._split_drag_preview is not None else self._bridge.get_split_panes()
            cand_sr, cand_sc = self._split_counts_for_pos(pos)
            new_sr = cand_sr if self._drag_mode in ("split_h", "split_both") else cur_sr
            new_sc = cand_sc if self._drag_mode in ("split_v", "split_both") else cur_sc
            self._split_drag_preview = (new_sr, new_sc)
            self.update()
            return
        if self._drag_mode == "resize_col":
            delta = (
                (self._drag_start_pos - pos.x())
                if self._right_to_left
                else (pos.x() - self._drag_start_pos)
            ) / self._zoom
            self._drag_preview_size = max(MIN_COL_WIDTH, self._drag_start_size + delta)
            self.update()
            return
        if self._drag_mode == "resize_row":
            delta = (pos.y() - self._drag_start_pos) / self._zoom
            self._drag_preview_size = max(MIN_ROW_HEIGHT, self._drag_start_size + delta)
            self.update()
            return
        if self._drag_mode in ("float_move", "float_resize") and self._float_drag_preview_rect is not None:
            self._move_float_drag(pos, event.modifiers())
            self.update()
            return
        if self._drag_mode == "timeline_drag_select" and self._timeline_drag_select is not None:
            rects = self._timeline_drag_select.get("rects") or []
            if rects:
                best_pos = min(
                    range(len(rects)),
                    key=lambda i: max(0.0, rects[i][2].left() - pos.x(), pos.x() - rects[i][2].right()),
                )
                self._timeline_drag_select["cur_idx"] = int(rects[best_pos][0])
                self.update()
            return
        if self._drag_mode == "drag_row_break":
            frozen_rows, scroll_rows, *_ = self._pane_geometry()
            all_rows = frozen_rows + scroll_rows
            if all_rows:
                best_r = min(
                    all_rows,
                    key=lambda item: abs(pos.y() - float(item[1])),
                )[0]
                if all_rows[-1][0] + 1 >= 1 and abs(pos.y() - float(all_rows[-1][1] + all_rows[-1][2])) < abs(pos.y() - float(dict((r, y) for r, y, _ in all_rows)[best_r])):
                    best_r = all_rows[-1][0] + 1
                self._drag_break_new_idx = max(1, int(best_r))
                self.update()
            return
        if self._drag_mode == "drag_col_break":
            _, _, frozen_cols, scroll_cols, *_ = self._pane_geometry()
            all_cols = frozen_cols + scroll_cols
            if all_cols:
                rtl = self._right_to_left
                best_c, best_d = min(
                    (
                        (c, abs(pos.x() - float(cx + cw if rtl else cx)))
                        for c, cx, cw in all_cols
                    ),
                    key=lambda pair: pair[1],
                )
                trail_x = float(all_cols[-1][1] if rtl else (all_cols[-1][1] + all_cols[-1][2]))
                if all_cols[-1][0] + 1 >= 1 and abs(pos.x() - trail_x) < best_d:
                    best_c = all_cols[-1][0] + 1
                self._drag_break_new_idx = max(1, int(best_c))
                self.update()
            return

        if self._update_float_hover(pos):
            return

        brk = self._hit_test_page_break(pos)
        if brk is not None:
            self.setCursor(
                Qt.CursorShape.SplitVCursor if brk[0] == "row" else Qt.CursorShape.SplitHCursor
            )
            return

        kind, hr, hc = self._hit_test(pos)
        if kind == "split_both":
            self.setCursor(Qt.CursorShape.SizeAllCursor)
        elif kind == "split_h":
            self.setCursor(Qt.CursorShape.SplitVCursor)
        elif kind == "split_v":
            self.setCursor(Qt.CursorShape.SplitHCursor)
        elif kind == "pl_hf_zone":
            self.setCursor(Qt.CursorShape.IBeamCursor)
        elif kind == "pl_margin":
            side = ("left", "right", "top", "bottom")[hr]
            self.setCursor(Qt.CursorShape.SplitHCursor if side in ("left", "right") else Qt.CursorShape.SplitVCursor)
        elif kind == "col_resize":
            self.setCursor(Qt.CursorShape.SplitHCursor)
        elif kind == "row_resize":
            self.setCursor(Qt.CursorShape.SplitVCursor)
        elif kind in ("outline_fold", "outline_col_fold", "filter_dropdown", "dv_dropdown", "error_badge", "pivot_expand"):
            self.setCursor(Qt.CursorShape.PointingHandCursor)
        elif kind == "fill_handle":
            self.setCursor(Qt.CursorShape.CrossCursor)
        elif kind == "move_border":
            copy_mod = bool(event.modifiers() & Qt.KeyboardModifier.ControlModifier)
            self.setCursor(
                Qt.CursorShape.DragCopyCursor if copy_mod else Qt.CursorShape.SizeAllCursor
            )
        elif self._painter_mode != "off" and (
            kind == "cell"
            or (self._is_single_painter_style() and kind in ("col_header", "row_header", "corner"))
        ):
            self.setCursor(Qt.CursorShape.PointingHandCursor)
        elif kind == "cell":
            anchor, _ = self._resolve_merge_span(hr, hc)
            link_target = self._bridge.get_cell_hyperlink(*anchor) or self._bridge.get_cell_hyperlink(hr, hc)
            if link_target:
                info = self._bridge.get_cell_hyperlink_info(*anchor) or {}
                tip = str(info.get("tooltip") or f"{link_target}\nCtrl+Click to follow link")
                self.setCursor(Qt.CursorShape.PointingHandCursor)
                self.setToolTip(tip)
            else:
                img_info = self._bridge.get_cell_image_info(*anchor)
                if img_info is not None:
                    tip = str(img_info.get("alt_text") or img_info.get("source") or "").strip()
                    if len(tip) > 160:
                        tip = f"{tip[:157]}..."
                    if bool(img_info.get("blocked", False)):
                        tip = f"{tip}\nExternal image blocked (enable content to display)" if tip else "External image blocked (enable content to display)"
                    self.setToolTip(tip)
                elif self.toolTip():
                    self.setToolTip("")
                self.setCursor(Qt.CursorShape.ArrowCursor)
        else:
            if self.toolTip():
                self.setToolTip("")
            self.setCursor(Qt.CursorShape.ArrowCursor)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        is_right_move = (
            event.button() == Qt.MouseButton.RightButton
            and self._drag_mode == "move_cells"
            and self._move_drag_button == Qt.MouseButton.RightButton
        )
        if (event.button() == Qt.MouseButton.LeftButton or is_right_move) and self._drag_mode is not None:
            mode = self._drag_mode
            self._drag_mode = None
            pre_sel = self._drag_pre_selection
            self._drag_pre_selection = None
            del pre_sel
            self._stop_auto_scroll()
            self._clear_selection_dimensions()
            if mode == "formula_point":
                self.editor.setFocus(Qt.FocusReason.OtherFocusReason)
                return
            if mode == "pl_margin":
                drag_info = self._page_layout_margin_drag
                self._page_layout_margin_drag = None
                if drag_info is not None:
                    side, val_in, _ = drag_info
                    self._run_bridge_edit(
                        lambda s=side, v=val_in: self._bridge.set_page_setup(
                            {"margins": {s: round(float(v), 2)}}
                        )
                    )
                self.setCursor(Qt.CursorShape.ArrowCursor)
                self.update()
                return
            if mode in ("split_h", "split_v", "split_both"):
                preview = self._split_drag_preview
                self._split_drag_preview = None
                if preview is not None:
                    self._run_bridge_edit(
                        lambda pr=preview: self._bridge.set_split_panes(int(pr[0]), int(pr[1]))
                    )
                self.setCursor(Qt.CursorShape.ArrowCursor)
                self.update()
                return
            if mode == "formula_point_external":
                if self._external_point_handler is not None:
                    self._external_point_handler("release", 0, 0, 0, 0)
                return
            if mode == "resize_col" and self._drag_preview_size is not None:
                size = self._drag_preview_size
                self._drag_preview_size = None
                if abs(size - self._drag_start_size) > 1e-6:
                    try:
                        self._bridge.set_col_width(self._drag_target_index, size)
                    except ValueError as exc:
                        self.status_notice.emit(str(exc))
            elif mode == "resize_row" and self._drag_preview_size is not None:
                size = self._drag_preview_size
                self._drag_preview_size = None
                if abs(size - self._drag_start_size) > 1e-6:
                    try:
                        self._bridge.set_row_height(self._drag_target_index, size)
                    except ValueError as exc:
                        self.status_notice.emit(str(exc))
            elif mode == "fill_handle" and self._fill_drag_target is not None:
                tr, tc = self._fill_drag_target
                invert_mode = self._fill_ctrl_mode or bool(
                    event.modifiers() & Qt.KeyboardModifier.ControlModifier
                )
                self._fill_drag_target = None
                self._fill_ctrl_mode = False
                self.fill_down_drag(tr, tc, invert_copy_series=invert_mode)
            elif mode == "move_cells":
                dest = self._move_dest_range
                src_rng = self._move_source_range or self.selection_range()
                drag_btn = self._move_drag_button
                copy_mode = self._move_copy_mode or bool(
                    event.modifiers() & Qt.KeyboardModifier.ControlModifier
                )
                self._move_start_cell = None
                self._move_dest_range = None
                self._move_copy_mode = False
                self._move_drag_button = Qt.MouseButton.NoButton
                self._move_source_range = None
                self.setCursor(Qt.CursorShape.ArrowCursor)
                if drag_btn == Qt.MouseButton.RightButton:
                    if dest is not None and dest != src_rng:
                        self._suppress_next_context_menu = True
                        self._open_border_drag_menu(
                            src_rng, dest, event.globalPosition().toPoint()
                        )
                        self.update()
                        event.accept()
                        return
                elif dest is not None:
                    self._execute_border_move(dest, copy=copy_mode, src_range=src_rng)
            elif mode in ("float_move", "float_resize"):
                self._commit_float_drag(copy=bool(event.modifiers() & Qt.KeyboardModifier.ControlModifier))
            elif mode == "timeline_drag_select":
                drag = self._timeline_drag_select
                self._timeline_drag_select = None
                if drag is not None:
                    rects = drag.get("rects") or []
                    if rects:
                        a = int(drag["anchor_idx"])
                        b = int(drag["cur_idx"])
                        lo = min(a, b)
                        hi = max(a, b)
                        by_orig = {int(orig_i): item for orig_i, item, _br in rects}
                        if lo in by_orig and hi in by_orig:
                            start_d = by_orig[lo].get("start_date")
                            end_d = by_orig[hi].get("end_date")
                            self._run_bridge_edit(
                                lambda: self._bridge.set_timeline_selection(
                                    int(drag["timeline_id"]),
                                    start_date=start_d,
                                    end_date=end_d,
                                )
                            )
                self.update()
            elif mode == "ink_stroke":
                pts = list(self._active_ink_points)
                self._active_ink_points.clear()
                if len(pts) == 1:
                    pts.append((pts[0][0] + 1.5, pts[0][1] + 0.5))
                if len(pts) >= 2:
                    try:
                        self._bridge.add_ink_stroke(
                            pts,
                            pen_kind="highlighter" if self._ink_tool_mode == "highlighter" else "pen",
                            color_rgb=self._ink_color_rgb,
                            width_px=self._ink_width_px,
                            opacity=self._ink_opacity,
                        )
                    except ValueError as exc:
                        self.status_notice.emit(str(exc))
                self.update()
            elif mode in ("drag_row_break", "drag_col_break"):
                axis = "row" if mode == "drag_row_break" else "col"
                old_idx = self._drag_break_old_idx
                new_idx = self._drag_break_new_idx
                was_manual = self._drag_break_was_manual
                self._drag_break_old_idx = -1
                self._drag_break_new_idx = -1
                self._drag_break_was_manual = False
                max_idx = MAX_ROWS if axis == "row" else MAX_COLS
                if 1 <= new_idx < max_idx and new_idx != old_idx:
                    try:
                        with self._bridge.undo_group("Move Page Break"):
                            if was_manual and old_idx >= 1:
                                self._bridge.set_manual_page_break(axis, old_idx, enabled=False)
                            self._bridge.set_manual_page_break(axis, new_idx, enabled=True)
                    except ValueError as exc:
                        self.status_notice.emit(str(exc))
                self.setCursor(Qt.CursorShape.ArrowCursor)
            elif mode == "cells" and self._painter_mode != "off":
                r0, c0, r1, c1 = self.selection_range()
                self._apply_format_painter_to(r0, c0, r1, c1)
            elif mode in ("cols", "rows") and self._is_single_painter_style():
                r0, c0, r1, c1 = self.selection_range()
                self._apply_format_painter_to(r0, c0, r1, c1)
            self.update()
        super().mouseReleaseEvent(event)

    def mouseDoubleClickEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            if self._handle_float_double_click(event.position()):
                event.accept()
                return
            kind, r, c = self._hit_test(event.position())
            if kind in ("split_h", "split_v", "split_both"):
                self._drag_mode = None
                self._split_drag_preview = None
                sr, sc = self._bridge.get_split_panes()
                if kind == "split_both":
                    self._run_bridge_edit(lambda: self._bridge.set_split_panes(0, 0))
                elif kind == "split_h":
                    self._run_bridge_edit(lambda s_c=sc: self._bridge.set_split_panes(0, s_c))
                else:
                    self._run_bridge_edit(lambda s_r=sr: self._bridge.set_split_panes(s_r, 0))
                self.setCursor(Qt.CursorShape.ArrowCursor)
                event.accept()
                return
            if kind == "col_resize":
                self._drag_mode = None
                self._drag_preview_size = None
                ranges = self._bridge.selection_ranges()
                multi_cols = {
                    col
                    for _r0, c0, _r1, c1 in ranges
                    if c1 - c0 < 512
                    for col in range(c0, c1 + 1)
                }
                if c in multi_cols and len(multi_cols) > 1:
                    self._run_bridge_edit(self.autofit_selected_cols)
                else:
                    self._run_bridge_edit(lambda col_=c: self.autofit_col(col_))
                event.accept()
                return
            if kind == "row_resize":
                self._drag_mode = None
                self._drag_preview_size = None
                ranges = self._bridge.selection_ranges()
                multi_rows = {
                    row
                    for r0, _c0, r1, _c1 in ranges
                    if r1 - r0 < 512
                    for row in range(r0, r1 + 1)
                }
                if r in multi_rows and len(multi_rows) > 1:
                    self._run_bridge_edit(self.autofit_selected_rows)
                else:
                    self._run_bridge_edit(lambda row_=r: self.autofit_row(row_))
                event.accept()
                return
            if kind == "fill_handle":
                self._drag_mode = None
                self._fill_drag_target = None
                r0, c0, r1, c1 = self.selection_range()
                end_row = self._bridge.contiguous_fill_end_row(r0, c0, r1, c1)
                if end_row is not None and end_row > r1:
                    self._run_bridge_edit(
                        lambda er=end_row, cc=c1: self.fill_down_drag(er, cc)
                    )
                event.accept()
                return
            arrow_hit = self._hit_test_audit_arrow(event.position())
            if arrow_hit is not None:
                src_coord, target = arrow_hit
                ts, _r0, _c0, _r1, _c1, _err = target
                if ts.casefold() != self._bridge.active_sheet().casefold() or self.active_cell() == src_coord:
                    self._jump_to_audit_targets([target])
                else:
                    self._select_cell_or_extend(*src_coord, extend=False)
                event.accept()
                return
            if kind == "pivot_expand":
                btn = self._pivot_expand_button_map().get((r, c))
                if btn is not None:
                    self._run_bridge_edit(
                        lambda b=btn: self._bridge.set_pivot_item_detail(
                            int(b["pivot_id"]),
                            str(b["field_name"]),
                            str(b["item_label"]),
                            show_detail=bool(b.get("collapsed", False)),
                        )
                    )
                    self.update()
                event.accept()
                return
            if kind == "cell":
                if self._bridge.fire_worksheet_before_double_click(
                    self._bridge.active_sheet(), r, c
                ):
                    self.update()
                    event.accept()
                    return
                btn_map = self._pivot_expand_button_map()
                if (r, c) in btn_map:
                    btn = btn_map[(r, c)]
                    try:
                        self._bridge.set_pivot_item_detail(
                            int(btn["pivot_id"]),
                            str(btn["field_name"]),
                            str(btn["item_label"]),
                            show_detail=bool(btn.get("collapsed", False)),
                        )
                    except ValueError as exc:
                        self.status_notice.emit(str(exc))
                    self.update()
                    event.accept()
                    return
                for pt in self._bridge.list_pivot_tables():
                    fp = pt.get("occupied_bounds") or pt.get("location_bounds") or pt.get("footprint")
                    if fp and len(fp) == 4:
                        pr0, pc0, pr1, pc1 = int(fp[0]), int(fp[1]), int(fp[2]), int(fp[3])
                        if pr0 <= r <= pr1 and pc0 <= c <= pc1:
                            if self._bridge.is_read_only:
                                self.status_notice.emit(
                                    self._bridge.read_only_reason or "Tài liệu đang ở chế độ Chỉ đọc (Read-Only)."
                                )
                            else:
                                try:
                                    self._bridge.drill_down_pivot_cell(int(pt["id"]), (r, c), switch=True)
                                except ValueError:
                                    self.status_notice.emit("Double-click a PivotTable data cell to show details.")
                            event.accept()
                            return
                anchor, span = self._resolve_merge_span(r, c)
                self._anchor = anchor
                self._lead = (span[2], span[3])
                self._bridge.set_selection(anchor, [span])
                self.start_inline_edit(mode="edit")
                return
        super().mouseDoubleClickEvent(event)

    def wheelEvent(self, event: QWheelEvent) -> None:
        if event.modifiers() & Qt.KeyboardModifier.ControlModifier:
            dy = event.angleDelta().y()
            if dy == 0:
                dy = event.pixelDelta().y()
            if dy != 0:
                step = 0.10 if dy > 0 else -0.10
                self.set_zoom(round(self._zoom + step, 2))
            event.accept()
            return
        fr, fc = self._freeze_panes()
        sr, sc = self._bridge.get_split_panes()
        is_split = not (fr or fc) and (sr > 0 or sc > 0)
        delta_y = event.angleDelta().y()
        delta_x = event.angleDelta().x()
        if event.modifiers() & Qt.KeyboardModifier.ShiftModifier and delta_y != 0:
            delta_x = delta_y
            delta_y = 0
        if is_split:
            pane_key, _, _ = self._split_quadrant_at_pos(event.position())
            cur_top, cur_left = self.pane_scroll(pane_key)
            new_top = cur_top + (-3 if delta_y > 0 else 3) if delta_y != 0 else cur_top
            new_left = cur_left + (-2 if delta_x > 0 else 2) if delta_x != 0 else cur_left
            self.set_pane_scroll(pane_key, _clamp(new_top, 0, MAX_ROWS - 1), _clamp(new_left, 0, MAX_COLS - 1))
            event.accept()
            return
        new_top = self._top_row
        new_left = self._left_col
        if delta_y != 0:
            step = -3 if delta_y > 0 else 3
            new_top = _clamp(self._top_row + step, fr, MAX_ROWS - 1)
        if delta_x != 0:
            step = -2 if delta_x > 0 else 2
            new_left = _clamp(self._left_col + step, fc, MAX_COLS - 1)
        self.scroll_to(new_top, new_left)
        event.accept()

    # ---- Keyboard & IME ----

    def inputMethodEvent(self, event: QInputMethodEvent) -> None:
        commit = event.commitString()
        preedit = event.preeditString()
        if (commit or preedit) and not self._editing_active:
            self.start_inline_edit(commit, mode="enter")
            event.accept()
            return
        super().inputMethodEvent(event)

    def _is_cell_non_empty(self, row: int, col: int) -> bool:
        return self._bridge.get_cell_raw(row, col) != ""

    def _ctrl_jump(self, start_r: int, start_c: int, dr: int, dc: int) -> tuple[int, int]:
        is_vertical = dr != 0
        delta = dr if is_vertical else dc
        start_axis = start_r if is_vertical else start_c
        fixed_axis = start_c if is_vertical else start_r
        max_axis = MAX_ROWS if is_vertical else MAX_COLS
        edge = 0 if delta < 0 else max_axis - 1

        def make_coord(axis_val: int) -> tuple[int, int]:
            return (axis_val, fixed_axis) if is_vertical else (fixed_axis, axis_val)

        bounds = self._bridge.used_range()
        if bounds is None:
            return make_coord(edge)

        (ur0, uc0), (ur1, uc1) = bounds
        u_axis0, u_axis1 = (ur0, ur1) if is_vertical else (uc0, uc1)
        u_fixed0, u_fixed1 = (uc0, uc1) if is_vertical else (ur0, ur1)

        if fixed_axis < u_fixed0 or fixed_axis > u_fixed1:
            return make_coord(edge)
        if delta > 0 and start_axis >= u_axis1:
            return make_coord(max_axis - 1)
        if delta < 0 and start_axis <= u_axis0:
            return make_coord(0)

        nxt = start_axis + delta
        if not (0 <= nxt < max_axis):
            return make_coord(start_axis)

        cur_filled = self._is_cell_non_empty(*make_coord(start_axis))
        nxt_filled = self._is_cell_non_empty(*make_coord(nxt))

        def query_ray(q0: int, q1: int) -> list[int]:
            if q0 > q1:
                return []
            if is_vertical:
                entries = self._bridge.iter_non_empty_cells(q0, fixed_axis, q1, fixed_axis)
                return [r for r, _c, _d, _n in entries]
            entries = self._bridge.iter_non_empty_cells(fixed_axis, q0, fixed_axis, q1)
            return [c for _r, c, _d, _n in entries]

        if cur_filled and nxt_filled:
            if delta > 0:
                axis_vals = query_ray(nxt, u_axis1)
                last = nxt
                for val in axis_vals:
                    if val == last:
                        continue
                    if val == last + 1:
                        last = val
                    else:
                        break
                return make_coord(last)
            axis_vals = query_ray(u_axis0, nxt)
            last = nxt
            for val in reversed(axis_vals):
                if val == last:
                    continue
                if val == last - 1:
                    last = val
                else:
                    break
            return make_coord(last)

        if delta > 0:
            axis_vals = query_ray(max(nxt, u_axis0), u_axis1)
            return make_coord(min(axis_vals) if axis_vals else edge)
        axis_vals = query_ray(u_axis0, min(nxt, u_axis1))
        return make_coord(max(axis_vals) if axis_vals else edge)

    def _move_cursor(self, dr: int, dc: int, *, extend: bool = False, ctrl: bool = False) -> None:
        base_r, base_c = self._lead if extend else self._anchor
        if not extend and not ctrl:
            m = self._bridge.merge_containing(base_r, base_c)
            if m is not None:
                mr0, mc0, mr1, mc1 = m
                if dr > 0:
                    base_r = mr1
                elif dr < 0:
                    base_r = mr0
                if dc > 0:
                    base_c = mc1
                elif dc < 0:
                    base_c = mc0

        if ctrl:
            nr, nc = self._ctrl_jump(base_r, base_c, dr, dc)
        else:
            nr = _clamp(base_r + dr, 0, MAX_ROWS - 1)
            nc = _clamp(base_c + dc, 0, MAX_COLS - 1)

        if not self._bridge._is_coord_selectable(nr, nc):
            if extend or ctrl or (dr == 0 and dc == 0):
                return
            sr, sc = nr, nc
            found = False
            for _ in range(512):
                nsr = _clamp(sr + dr, 0, MAX_ROWS - 1)
                nsc = _clamp(sc + dc, 0, MAX_COLS - 1)
                if nsr == sr and nsc == sc:
                    break
                sr, sc = nsr, nsc
                if self._bridge._is_coord_selectable(sr, sc):
                    nr, nc = sr, sc
                    found = True
                    break
            if not found:
                self.status_notice.emit("Selection is restricted on protected sheet.")
                return

        if extend:
            rng = self._expand_range_for_merges(
                min(self._anchor[0], nr),
                min(self._anchor[1], nc),
                max(self._anchor[0], nr),
                max(self._anchor[1], nc),
            )
            if not self._bridge._is_range_selectable(*rng):
                return
            self._lead = (nr, nc)
            self._commit_extend_selection(rng)
            self.ensure_visible(nr, nc)
        else:
            anchor, span = self._resolve_merge_span(nr, nc)
            if not self._bridge._is_range_selectable(*span):
                return
            self._anchor = anchor
            self._lead = (span[2], span[3])
            self._bridge.set_selection(anchor, [span])
            self.ensure_visible(*anchor)
        self.update()

    def _advance_after_commit(self, dr: int, dc: int) -> None:
        ranges = list(self._bridge.selection_ranges())
        if not ranges:
            ranges = [self.selection_range()]
        if len(ranges) == 1:
            r0, c0, r1, c1 = ranges[0]
            m = self._bridge.merge_containing(r0, c0)
            if (r0 == r1 and c0 == c1) or m == (r0, c0, r1, c1):
                self._move_cursor(dr, dc, extend=False, ctrl=False)
                return

        ar, ac = self.active_cell()
        cur_idx = next(
            (i for i, (r0, c0, r1, c1) in enumerate(ranges) if r0 <= ar <= r1 and c0 <= ac <= c1),
            0,
        )
        if dr == 0 and dc == 0:
            return

        def _canonical_in_range(
            rr: int, cc: int, b: tuple[int, int, int, int]
        ) -> tuple[int, int]:
            m = self._bridge.merge_containing(rr, cc)
            if m is None:
                return rr, cc
            br0, bc0, _br1, _bc1 = b
            return max(br0, m[0]), max(bc0, m[1])

        def _step_once(
            idx: int, rr: int, cc: int
        ) -> tuple[int, int, int]:
            br0, bc0, br1, bc1 = ranges[idx]
            cur_m = self._bridge.merge_containing(rr, cc)
            if dr > 0:
                if cur_m is not None and (rr, cc) == (max(br0, cur_m[0]), max(bc0, cur_m[1])):
                    rr = min(br1, cur_m[2])
                nr = rr + 1
                if nr <= br1:
                    return idx, nr, cc
                if cc + 1 <= bc1:
                    return idx, br0, cc + 1
                nxt_i = (idx + 1) % len(ranges)
                return nxt_i, ranges[nxt_i][0], ranges[nxt_i][1]
            if dr < 0:
                nr = rr - 1
                if nr >= br0:
                    return idx, nr, cc
                if cc - 1 >= bc0:
                    return idx, br1, cc - 1
                nxt_i = (idx - 1) % len(ranges)
                return nxt_i, ranges[nxt_i][2], ranges[nxt_i][3]
            if dc > 0:
                if cur_m is not None and (rr, cc) == (max(br0, cur_m[0]), max(bc0, cur_m[1])):
                    cc = min(bc1, cur_m[3])
                nc = cc + 1
                if nc <= bc1:
                    return idx, rr, nc
                if rr + 1 <= br1:
                    return idx, rr + 1, bc0
                nxt_i = (idx + 1) % len(ranges)
                return nxt_i, ranges[nxt_i][0], ranges[nxt_i][1]
            nc = cc - 1
            if nc >= bc0:
                return idx, rr, nc
            if rr - 1 >= br0:
                return idx, rr - 1, bc1
            nxt_i = (idx - 1) % len(ranges)
            return nxt_i, ranges[nxt_i][2], ranges[nxt_i][3]

        idx, nr, nc = cur_idx, ar, ac
        start_canon = _canonical_in_range(ar, ac, ranges[cur_idx])
        visited_guards = 0
        max_steps = sum(
            min(1024, (b[2] - b[0] + 1) + (b[3] - b[1] + 1)) for b in ranges
        ) + len(ranges) + 16
        while visited_guards < max_steps:
            visited_guards += 1
            idx, nr, nc = _step_once(idx, nr, nc)
            canon = _canonical_in_range(nr, nc, ranges[idx])
            if (nr, nc) == canon:
                break
            # If a single merge covers an entire disjoint sub-range, exit when leaving its anchor
            if (idx, canon) == (cur_idx, start_canon):
                continue
            m = self._bridge.merge_containing(nr, nc)
            if m is not None and (dr < 0 or dc < 0):
                br0, bc0, _br1, _bc1 = ranges[idx]
                if canon[0] >= br0 and canon[1] >= bc0:
                    if dr < 0 and nc == canon[1]:
                        nr = canon[0]
                        break
                    if dc < 0 and nr == canon[0]:
                        nc = canon[1]
                        break
            if (dr > 0 or dc > 0) and m is not None:
                br0, bc0, br1, bc1 = ranges[idx]
                if dr > 0:
                    nr = min(br1, m[2])
                elif dc > 0:
                    nc = min(bc1, m[3])
        if (idx, nr, nc) == (cur_idx, ar, ac):
            nxt_Anchor, _ = self._resolve_merge_span(nr, nc)
            nr, nc = nxt_Anchor
        else:
            tgt_anchor, _ = self._resolve_merge_span(nr, nc)
            nr, nc = tgt_anchor
        if not self._bridge._is_coord_selectable(nr, nc):
            self._move_cursor(dr, dc, extend=False, ctrl=False)
            return
        self._bridge.set_selection((nr, nc), ranges)
        self.ensure_visible(nr, nc)

    def _cancel_active_drag(self) -> bool:
        """Cancel any in-progress mouse drag (`Escape`) without committing partial changes."""
        mode = self._drag_mode
        if mode is None and self.object_drag.pending is not None:
            self.object_drag.pending = None
            self.unsetCursor()
            return True
        if mode is None:
            return False
        self._drag_mode = None
        self._stop_auto_scroll()
        pre_sel = self._drag_pre_selection
        self._drag_pre_selection = None
        self._drag_preview_size = None
        self._fill_drag_target = None
        self._fill_ctrl_mode = False
        self._move_start_cell = None
        self._move_dest_range = None
        self._move_copy_mode = False
        self._move_drag_button = Qt.MouseButton.NoButton
        self._move_source_range = None
        self._clear_selection_dimensions()
        self._drag_break_old_idx = -1
        self._drag_break_new_idx = -1
        self._drag_break_was_manual = False
        self._float_drag_kind = None
        self._float_drag_id = None
        self._float_drag_handle = None
        self._float_drag_preview_rect = None
        self.object_drag.end()
        self._timeline_drag_select = None
        if mode in ("formula_point", "formula_point_external"):
            self._point_anchor_valid = False
            self.editor._point_ref_span = None
            if mode == "formula_point_external" and self._external_point_handler is not None:
                self._external_point_handler("release", 0, 0, 0, 0)
        elif pre_sel is not None and mode in ("cells", "cols", "rows"):
            anchor, lead, prev_ranges = pre_sel
            self._anchor = anchor
            self._lead = lead
            if prev_ranges:
                self._bridge.set_selection(anchor, prev_ranges)
        self.setCursor(Qt.CursorShape.ArrowCursor)
        self.update()
        return True

    def _clear_selection_cells(self) -> None:
        bounds = self._bridge.used_range()
        if bounds is None:
            return
        (ur0, uc0), (ur1, uc1) = bounds
        edits: list[tuple[int, int, str]] = []
        seen: set[tuple[int, int]] = set()
        for r0, c0, r1, c1 in self._bridge.selection_ranges():
            ir0, ir1 = max(r0, ur0), min(r1, ur1)
            ic0, ic1 = max(c0, uc0), min(c1, uc1)
            if ir0 > ir1 or ic0 > ic1:
                continue
            for r, c, _disp, _num in self._bridge.iter_non_empty_cells(ir0, ic0, ir1, ic1):
                if (r, c) not in seen:
                    seen.add((r, c))
                    if (r0, c0) != (r1, c1) and self._bridge.is_row_filter_hidden(r):
                        continue
                    edits.append((r, c, ""))
        if edits:
            try:
                self._bridge.set_range_inputs(edits)
            except ValueError as exc:
                self.status_notice.emit(str(exc))
            self.update()

    def keyPressEvent(self, event: QKeyEvent) -> None:
        key = event.key()
        mods = event.modifiers()
        ctrl = bool(mods & Qt.KeyboardModifier.ControlModifier)
        shift = bool(mods & Qt.KeyboardModifier.ShiftModifier)
        alt = bool(mods & Qt.KeyboardModifier.AltModifier)
        meta = bool(mods & Qt.KeyboardModifier.MetaModifier)

        if self._editing_active:
            if key == Qt.Key.Key_Escape:
                self.cancel_edit()
                event.accept()
                return
            if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
                if alt and not ctrl:
                    QApplication.sendEvent(self.editor, event)
                    event.accept()
                    return
                if ctrl and not alt:
                    if shift:
                        self.commit_array_edit(self.editor.text())
                    else:
                        self.commit_batch_edit(self.editor.text())
                    event.accept()
                    return
                self._on_editor_commit(self.editor.text(), -1 if shift else 1, 0)
                event.accept()
                return
            if key == Qt.Key.Key_Tab:
                self._on_editor_commit(self.editor.text(), 0, -1 if shift else 1)
                event.accept()
                return
            if key == Qt.Key.Key_Backtab:
                self._on_editor_commit(self.editor.text(), 0, -1)
                event.accept()
                return
            if key in (Qt.Key.Key_Up, Qt.Key.Key_Down, Qt.Key.Key_Left, Qt.Key.Key_Right):
                if self.editor.edit_mode() == "enter" and not (ctrl or alt):
                    deltas = {
                        Qt.Key.Key_Up: (-1, 0),
                        Qt.Key.Key_Down: (1, 0),
                        Qt.Key.Key_Left: (0, -1),
                        Qt.Key.Key_Right: (0, 1),
                    }
                    dr, dc = deltas[key]
                    if key in (Qt.Key.Key_Up, Qt.Key.Key_Down) or not shift:
                        self._on_editor_commit(self.editor.text(), dr, dc)
                        event.accept()
                        return
                if self._edit_cell is not None:
                    self.ensure_visible(*self._edit_cell)
                QApplication.sendEvent(self.editor, event)
                event.accept()
                return
            txt = event.text()
            if key == Qt.Key.Key_F2 or key == Qt.Key.Key_Backspace or (
                txt and not ctrl and not alt and not meta and txt.isprintable()
            ):
                if self._edit_cell is not None:
                    self.ensure_visible(*self._edit_cell)
                if key != Qt.Key.Key_F2:
                    QApplication.sendEvent(self.editor, event)
                event.accept()
                return
            super().keyPressEvent(event)
            return

        if self._selected_drawing_id is not None and self._object_key(key, ctrl, shift, alt):
            event.accept()
            return

        if (shift and key == Qt.Key.Key_F10 and not ctrl and not alt) or key == Qt.Key.Key_Menu:
            self.open_context_menu_at_active_cell()
            event.accept()
            return

        if ctrl and not alt:
            if key == Qt.Key.Key_Z:
                self._try_undo_redo(redo=shift)
                event.accept()
                return
            if key == Qt.Key.Key_Y:
                self._try_undo_redo(redo=True)
                event.accept()
                return
            if key == Qt.Key.Key_C:
                self.copy_selection(cut=False)
                event.accept()
                return
            if key == Qt.Key.Key_X:
                self.copy_selection(cut=True)
                event.accept()
                return
            if key == Qt.Key.Key_V:
                self.paste_from_clipboard()
                event.accept()
                return
            if key == Qt.Key.Key_A:
                self._anchor = (0, 0)
                self._lead = (MAX_ROWS - 1, MAX_COLS - 1)
                self._bridge.set_selection((0, 0), [(0, 0, MAX_ROWS - 1, MAX_COLS - 1)])
                self.update()
                event.accept()
                return
            if key == Qt.Key.Key_Home:
                fr, fc = self._freeze_panes()
                use_ext = shift or self._extend_mode
                if self._end_mode:
                    self._end_mode = False
                    self._emit_nav_mode()
                self._select_cell_or_extend(fr, fc, extend=use_ext)
                event.accept()
                return
            if key == Qt.Key.Key_End:
                bounds = self._bridge.used_range()
                target = bounds[1] if bounds is not None else (0, 0)
                use_ext = shift or self._extend_mode
                if self._end_mode:
                    self._end_mode = False
                    self._emit_nav_mode()
                self._select_cell_or_extend(*target, extend=use_ext)
                event.accept()
                return
            if key == Qt.Key.Key_D:
                self.fill_down_selection()
                event.accept()
                return
            if key == Qt.Key.Key_R:
                self.fill_right_selection()
                event.accept()
                return
            if key == Qt.Key.Key_Space:
                r0, c0, r1, c1 = self.selection_range()
                rng = (0, c0, MAX_ROWS - 1, c1)
                if not self._bridge._is_range_selectable(*rng):
                    self.status_notice.emit("Selection is restricted on protected sheet.")
                else:
                    self._anchor = (0, c0)
                    self._lead = (MAX_ROWS - 1, c1)
                    self._bridge.set_selection((0, c0), [rng])
                    self.update()
                event.accept()
                return
            if key == Qt.Key.Key_BracketLeft and not shift:
                self.select_direct_precedents()
                event.accept()
                return
            if key == Qt.Key.Key_BracketRight and not shift:
                self.select_direct_dependents()
                event.accept()
                return
            if (shift and key == Qt.Key.Key_8) or key == Qt.Key.Key_Asterisk:
                self.select_current_region()
                event.accept()
                return

        if shift and not ctrl and not alt and key == Qt.Key.Key_Space:
            r0, c0, r1, c1 = self.selection_range()
            rng = (r0, 0, r1, MAX_COLS - 1)
            if not self._bridge._is_range_selectable(*rng):
                self.status_notice.emit("Selection is restricted on protected sheet.")
            else:
                self._anchor = (r0, 0)
                self._lead = (r1, MAX_COLS - 1)
                self._bridge.set_selection((r0, 0), [rng])
                self.update()
            event.accept()
            return

        if key == Qt.Key.Key_F8 and not ctrl and not alt and not shift:
            self._extend_mode = not self._extend_mode
            if self._extend_mode:
                self._add_mode = False
            self._emit_nav_mode()
            event.accept()
            return

        if key == Qt.Key.Key_F8 and shift and not ctrl and not alt:
            self._add_mode = not self._add_mode
            if self._add_mode:
                self._extend_mode = False
            self._emit_nav_mode()
            event.accept()
            return

        if alt and not ctrl and not shift and key == Qt.Key.Key_Semicolon:
            self.select_visible_cells()
            event.accept()
            return

        if key == Qt.Key.Key_End and not ctrl and not alt:
            self._end_mode = not self._end_mode
            self._emit_nav_mode()
            event.accept()
            return

        if key == Qt.Key.Key_Up and not alt:
            use_ctrl = ctrl or self._end_mode
            use_ext = shift or self._extend_mode
            if self._end_mode:
                self._end_mode = False
                self._emit_nav_mode()
            self._move_cursor(-1, 0, extend=use_ext, ctrl=use_ctrl)
            event.accept()
            return
        if key == Qt.Key.Key_Down and not alt:
            use_ctrl = ctrl or self._end_mode
            use_ext = shift or self._extend_mode
            if self._end_mode:
                self._end_mode = False
                self._emit_nav_mode()
            self._move_cursor(1, 0, extend=use_ext, ctrl=use_ctrl)
            event.accept()
            return
        if alt and not ctrl and not shift and key == Qt.Key.Key_Down:
            if self._end_mode:
                self._end_mode = False
                self._emit_nav_mode()
            self.trigger_cell_dropdown()
            event.accept()
            return
        if key == Qt.Key.Key_Left and not alt:
            use_ctrl = ctrl or self._end_mode
            use_ext = shift or self._extend_mode
            if self._end_mode:
                self._end_mode = False
                self._emit_nav_mode()
            self._move_cursor(0, 1 if self._right_to_left else -1, extend=use_ext, ctrl=use_ctrl)
            event.accept()
            return
        if key == Qt.Key.Key_Right and not alt:
            use_ctrl = ctrl or self._end_mode
            use_ext = shift or self._extend_mode
            if self._end_mode:
                self._end_mode = False
                self._emit_nav_mode()
            self._move_cursor(0, -1 if self._right_to_left else 1, extend=use_ext, ctrl=use_ctrl)
            event.accept()
            return

        if key == Qt.Key.Key_Tab:
            if self._end_mode:
                self._end_mode = False
                self._emit_nav_mode()
            self._advance_after_commit(0, -1 if shift else 1)
            event.accept()
            return
        if key == Qt.Key.Key_Backtab:
            if self._end_mode:
                self._end_mode = False
                self._emit_nav_mode()
            self._advance_after_commit(0, -1)
            event.accept()
            return
        if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            if self._end_mode:
                self._end_mode = False
                self._emit_nav_mode()
            if self._clipboard_marquee is not None and self.paste_from_clipboard(clear_marquee=True):
                event.accept()
                return
            self._advance_after_commit(-1 if shift else 1, 0)
            event.accept()
            return

        if key == Qt.Key.Key_Home and not alt:
            use_ext = shift or self._extend_mode
            if self._end_mode:
                self._end_mode = False
                self._emit_nav_mode()
                bounds = self._bridge.used_range()
                target = bounds[1] if bounds is not None else (0, 0)
                self._select_cell_or_extend(*target, extend=use_ext)
                event.accept()
                return
            nr = self._lead[0] if use_ext else self.active_cell()[0]
            self._select_cell_or_extend(nr, 0, extend=use_ext)
            event.accept()
            return
        if key == Qt.Key.Key_PageUp and not ctrl:
            use_ext = shift or self._extend_mode
            if self._end_mode:
                self._end_mode = False
                self._emit_nav_mode()
            if alt:
                _, _, _, scroll_cols, *_ = self._pane_geometry()
                step = max(1, len(scroll_cols) - 1)
                self._move_cursor(0, -step, extend=use_ext, ctrl=False)
            else:
                _, scroll_rows, *_ = self._pane_geometry()
                step = max(1, len(scroll_rows) - 1)
                self._move_cursor(-step, 0, extend=use_ext, ctrl=False)
            event.accept()
            return
        if key == Qt.Key.Key_PageDown and not ctrl:
            use_ext = shift or self._extend_mode
            if self._end_mode:
                self._end_mode = False
                self._emit_nav_mode()
            if alt:
                _, _, _, scroll_cols, *_ = self._pane_geometry()
                step = max(1, len(scroll_cols) - 1)
                self._move_cursor(0, step, extend=use_ext, ctrl=False)
            else:
                _, scroll_rows, *_ = self._pane_geometry()
                step = max(1, len(scroll_rows) - 1)
                self._move_cursor(step, 0, extend=use_ext, ctrl=False)
            event.accept()
            return
        if ctrl and not alt and not shift and key in (Qt.Key.Key_PageUp, Qt.Key.Key_PageDown):
            if self._end_mode:
                self._end_mode = False
                self._emit_nav_mode()
            self.switch_sheet_by_delta(-1 if key == Qt.Key.Key_PageUp else 1)
            event.accept()
            return

        if key == Qt.Key.Key_F2:
            self.start_inline_edit(mode="edit")
            event.accept()
            return

        if key == Qt.Key.Key_Escape:
            self.hide_mini_toolbar()
            if self._cancel_active_drag():
                event.accept()
                return
            self._clear_nav_modes()
            if (
                self._selected_drawing_id is not None
                or self._selected_slicer_id is not None
                or self._selected_timeline_id is not None
            ):
                self._clear_float_selection()
                event.accept()
                return
            if self._painter_mode != "off":
                self.cancel_format_painter()
                event.accept()
                return
            if self._clipboard_marquee is not None:
                self.cancel_clipboard_marquee()
                event.accept()
                return
            ar, ac = self.active_cell()
            anchor, span = self._resolve_merge_span(ar, ac)
            self._anchor = anchor
            self._lead = (span[2], span[3])
            self._bridge.set_selection(anchor, [span])
            self.update()
            event.accept()
            return

        if key == Qt.Key.Key_Delete:
            if self._delete_selected_float():
                event.accept()
                return
            self._clear_selection_cells()
            event.accept()
            return

        if key == Qt.Key.Key_Backspace:
            if ctrl and not alt:
                self.ensure_visible(*self.active_cell())
                event.accept()
                return
            if not ctrl and not alt:
                self.start_inline_edit("", mode="enter")
                event.accept()
                return

        txt = event.text()
        if txt and not ctrl and not alt and not meta and txt.isprintable():
            self.start_inline_edit(txt, mode="enter")
            event.accept()
            return

        super().keyPressEvent(event)

    def _add_context_cmd(self, menu: QMenu, label: str, cmd_id: str) -> None:
        act = menu.addAction(label)
        act.triggered.connect(lambda _checked=False, cid=cmd_id: self.context_command_requested.emit(cid))

    def apply_theme(self, palette: ThemePalette | None = None) -> None:
        """Apply active ``ThemePalette`` to scrollbars, editor, mini toolbar, and repaint grid."""
        pal = palette if palette is not None else get_palette()
        self._theme_palette = pal
        sb_style = scrollbar_qss(pal)
        self.v_scroll.setStyleSheet(sb_style)
        self.h_scroll.setStyleSheet(sb_style)
        if hasattr(self.editor, "apply_theme"):
            self.editor.apply_theme(pal)
        if self._mini_toolbar is not None:
            self._mini_toolbar.apply_theme(pal)
        self.update()

    def mini_toolbar(self) -> MiniFormattingToolbar | None:
        """Return the floating Mini Formatting Toolbar instance if created."""
        return self._mini_toolbar

    def ensure_mini_toolbar(self) -> MiniFormattingToolbar:
        """Lazily construct and wire the right-click Mini Formatting Toolbar."""
        if self._mini_toolbar is None:
            tb = MiniFormattingToolbar(self)
            tb.command_requested.connect(self.context_command_requested.emit)
            tb.font_family_changed.connect(self.mini_font_family_requested.emit)
            tb.font_size_changed.connect(self.mini_font_size_requested.emit)
            tb.font_color_selected.connect(self.mini_font_color_requested.emit)
            tb.fill_color_selected.connect(self.mini_fill_color_requested.emit)
            tb.border_command_requested.connect(self.mini_border_preset_requested.emit)
            self._mini_toolbar = tb
        self._mini_toolbar.apply_theme(getattr(self, "_theme_palette", get_palette()))
        return self._mini_toolbar

    def hide_mini_toolbar(self) -> None:
        if self._mini_toolbar is not None:
            self._mini_toolbar.hide_toolbar()

    def _on_context_menu_about_to_hide(self) -> None:
        tb = self._mini_toolbar
        if tb is None or not tb.isVisible():
            return
        if getattr(tb, "_active_sub_menu", None) is not None:
            return
        from PySide6.QtGui import QCursor

        if tb.frameGeometry().contains(QCursor.pos()):
            return
        tb.hide_toolbar()

    def _show_context_menu(
        self,
        menu: QMenu,
        global_pos: QPoint,
        *,
        show_mini_toolbar: bool = False,
    ) -> None:
        if self._active_context_menu is not None:
            try:
                self._active_context_menu.close()
            except RuntimeError:
                pass
            self._active_context_menu = None
        if show_mini_toolbar:
            tb = self.ensure_mini_toolbar()
            ar, ac = self.active_cell()
            tb.sync_from_style(self._bridge.get_cell_style(ar, ac))
            menu.aboutToHide.connect(self._on_context_menu_about_to_hide)
            menu.destroyed.connect(lambda _o=None: self._on_context_menu_about_to_hide())
            tb.show_near_point(global_pos)
        else:
            self.hide_mini_toolbar()
        menu.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        self._active_context_menu = menu
        menu.destroyed.connect(lambda _obj=None, m=menu: self._clear_context_menu_ref(m))
        menu.popup(global_pos)

    def _clear_context_menu_ref(self, menu: QMenu) -> None:
        if self._active_context_menu is menu:
            self._active_context_menu = None

    def open_form_combo_popup(
        self,
        drw: dict[str, Any],
        global_pos: QPoint,
    ) -> QMenu | None:
        """Open a non-blocking ``QMenu`` item picker for a ``combo_box`` Form Control."""
        did = int(drw["id"])
        items = self._bridge.resolve_form_control_items(drw)
        if not items:
            return None
        if self._active_form_combo_menu is not None:
            try:
                self._active_form_combo_menu.close()
            except RuntimeError:
                pass
            self._active_form_combo_menu = None
        menu = QMenu(self)
        menu.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        cur_val = int(drw.get("value") or 0)
        for idx, txt in enumerate(items, 1):
            act = menu.addAction(txt or f"Item {idx}")
            act.setCheckable(True)
            act.setChecked(idx == cur_val)
            act.triggered.connect(
                lambda _c=False, id_=did, sel=idx: self._run_bridge_edit(
                    lambda: self._bridge.click_form_control(
                        id_,
                        selected_index=sel,
                        default_col_px=DEFAULT_COL_WIDTH,
                        default_row_px=DEFAULT_ROW_HEIGHT,
                    )
                )
            )
        self._active_form_combo_menu = menu
        menu.destroyed.connect(
            lambda _o=None, m=menu: (
                setattr(self, "_active_form_combo_menu", None)
                if self._active_form_combo_menu is m
                else None
            )
        )
        menu.popup(global_pos)
        return menu

    def open_context_menu_at_active_cell(self) -> QMenu | None:
        """Open the right-click cell context menu anchored at the active cell (Shift+F10)."""
        ar, ac = self.active_cell()
        self.ensure_visible(ar, ac)
        if self._bridge.fire_worksheet_before_right_click(
            self._bridge.active_sheet(), ar, ac
        ):
            self.update()
            return None
        menu = self.build_context_menu_for_hit("cell", ar, ac)
        if menu is not None:
            rect = self._cell_rect(ar, ac)
            local_pt = rect.center() if rect is not None else QPoint(24, 24)
            self._show_context_menu(menu, self.mapToGlobal(local_pt), show_mini_toolbar=True)
        return menu

    def build_context_menu_for_hit(self, kind: str, r: int, c: int) -> QMenu | None:
        """Build an Excel cell, row-header, or column-header right-click context menu."""
        ranges = list(self._bridge.selection_ranges())
        if kind == "row_header":
            _, fc = self._freeze_panes()
            active_c = max(fc, self._left_col)
            already = any(r0 <= r <= r1 and c0 == 0 and c1 == MAX_COLS - 1 for r0, c0, r1, c1 in ranges)
            if not already:
                if self._bridge._is_range_selectable(r, 0, r, MAX_COLS - 1):
                    self._anchor = (r, active_c)
                    self._lead = (r, MAX_COLS - 1)
                    self._bridge.set_selection((r, active_c), [(r, 0, r, MAX_COLS - 1)])
                    self.update()
            elif self._bridge._is_range_selectable(r, active_c, r, active_c):
                self._anchor = (r, active_c)
                self._bridge.set_selection((r, active_c), ranges)
                self.update()
            menu = QMenu(self)
            self._add_context_cmd(menu, "Insert Row(s)", "cells.insert_rows")
            self._add_context_cmd(menu, "Delete Row(s)", "cells.delete_rows")
            self._add_context_cmd(menu, "Clear Contents", "edit.clear")
            menu.addSeparator()
            self._add_context_cmd(menu, "Row Height...", "cells.row_height_dialog")
            self._add_context_cmd(menu, "AutoFit Row Height", "cells.autofit_row")
            self._add_context_cmd(menu, "Hide", "cells.hide_rows")
            self._add_context_cmd(menu, "Unhide", "cells.unhide_rows")
            menu.addSeparator()
            self._add_context_cmd(menu, "Format Cells...", "format.dialog")
            return menu

        if kind == "col_header":
            fr, _ = self._freeze_panes()
            active_r = max(fr, self._top_row)
            already = any(c0 <= c <= c1 and r0 == 0 and r1 == MAX_ROWS - 1 for r0, c0, r1, c1 in ranges)
            if not already:
                if self._bridge._is_range_selectable(0, c, MAX_ROWS - 1, c):
                    self._anchor = (active_r, c)
                    self._lead = (MAX_ROWS - 1, c)
                    self._bridge.set_selection((active_r, c), [(0, c, MAX_ROWS - 1, c)])
                    self.update()
            elif self._bridge._is_range_selectable(active_r, c, active_r, c):
                self._anchor = (active_r, c)
                self._bridge.set_selection((active_r, c), ranges)
                self.update()
            menu = QMenu(self)
            self._add_context_cmd(menu, "Insert Column(s)", "cells.insert_cols")
            self._add_context_cmd(menu, "Delete Column(s)", "cells.delete_cols")
            self._add_context_cmd(menu, "Clear Contents", "edit.clear")
            menu.addSeparator()
            self._add_context_cmd(menu, "Column Width...", "cells.col_width_dialog")
            self._add_context_cmd(menu, "AutoFit Column Width", "cells.autofit_col")
            self._add_context_cmd(menu, "Hide", "cells.hide_cols")
            self._add_context_cmd(menu, "Unhide", "cells.unhide_cols")
            menu.addSeparator()
            self._add_context_cmd(menu, "Format Cells...", "format.dialog")
            return menu

        if kind in ("cell", "filter_dropdown"):
            anchor, span = self._resolve_merge_span(r, c)
            in_sel = any(r0 <= r <= r1 and c0 <= c <= c1 for r0, c0, r1, c1 in ranges)
            if not in_sel:
                if self._bridge._is_range_selectable(*span):
                    self._anchor = anchor
                    self._lead = (span[2], span[3])
                    self._bridge.set_selection(anchor, [span])
                    self.update()
            elif self._bridge._is_range_selectable(anchor[0], anchor[1], anchor[0], anchor[1]):
                self._anchor = anchor
                self._bridge.set_selection(anchor, ranges)
                self.update()
            menu = QMenu(self)
            self._add_context_cmd(menu, "Cut", "clipboard.cut")
            self._add_context_cmd(menu, "Copy", "clipboard.copy")
            self._add_context_cmd(menu, "Paste", "clipboard.paste")
            self._add_context_cmd(menu, "Paste Special...", "clipboard.paste_special")
            menu.addSeparator()
            self._add_context_cmd(menu, "Insert...", "cells.insert_cells")
            self._add_context_cmd(menu, "Delete...", "cells.delete_cells")
            self._add_context_cmd(menu, "Insert Row(s)", "cells.insert_rows")
            self._add_context_cmd(menu, "Insert Column(s)", "cells.insert_cols")
            self._add_context_cmd(menu, "Delete Row(s)", "cells.delete_rows")
            self._add_context_cmd(menu, "Delete Column(s)", "cells.delete_cols")
            self._add_context_cmd(menu, "Clear Contents", "edit.clear")
            menu.addSeparator()
            self._add_context_cmd(menu, "Sort A to Z", "data.sort_asc")
            self._add_context_cmd(menu, "Sort Z to A", "data.sort_desc")
            self._add_context_cmd(menu, "Filter", "data.filter")
            menu.addSeparator()
            ar, ac = self.active_cell()
            has_link = self._bridge.get_cell_hyperlink(ar, ac) is not None
            has_ooxml_link = self._bridge.get_cell_hyperlink_info(ar, ac) is not None
            if has_link:
                open_link_act = menu.addAction("Open Hyperlink")
                open_link_act.triggered.connect(
                    lambda _c=False, lr=ar, lc=ac: self.open_hyperlink_at(lr, lc)
                )
                self._add_context_cmd(menu, "Edit Hyperlink...", "insert.link")
                if has_ooxml_link:
                    rm_link_act = menu.addAction("Remove Hyperlink")
                    rm_link_act.triggered.connect(
                        lambda _c=False, lr=ar, lc=ac: self._remove_hyperlink_at(lr, lc)
                    )
            else:
                self._add_context_cmd(menu, "Link...", "insert.link")
            menu.addSeparator()
            if self._bridge.get_cell_comment(ar, ac) is not None:
                self._add_context_cmd(menu, "Edit Comment...", "review.edit_comment")
                self._add_context_cmd(menu, "Delete Comment", "review.delete_comment")
            else:
                self._add_context_cmd(menu, "Insert Comment...", "review.new_comment")
            self._add_context_cmd(menu, "Format Cells...", "format.dialog")
            return menu

        return None

    def contextMenuEvent(self, event: Any) -> None:
        suppressed = self._suppress_next_context_menu
        self._suppress_next_context_menu = False
        if suppressed and getattr(event, "reason", lambda: None)() != QContextMenuEvent.Reason.Keyboard:
            event.accept()
            return
        pos = QPointF(event.pos())
        if pos.x() >= self._row_header_width() and pos.y() >= self._col_header_height():
            timeline = self._hit_test_timelines(pos)
            if timeline is not None:
                tid = int(timeline["id"])
                self.select_timeline(tid)
                menu = QMenu(self)
                act_clear = menu.addAction("Clear Filter")
                act_clear.triggered.connect(
                    lambda _c=False, t=tid: self._run_bridge_edit(
                        lambda: self._bridge.clear_timeline_filter(t)
                    )
                )
                level_menu = menu.addMenu("Time Level")
                for g_key, g_lbl in (
                    ("years", "Years"),
                    ("quarters", "Quarters"),
                    ("months", "Months"),
                    ("days", "Days"),
                ):
                    act_lvl = level_menu.addAction(g_lbl)
                    act_lvl.setCheckable(True)
                    act_lvl.setChecked(str(timeline.get("granularity", "")).lower() == g_key)
                    act_lvl.triggered.connect(
                        lambda _c=False, t=tid, g=g_key, tl=timeline: self._run_bridge_edit(
                            lambda: self._bridge.set_timeline_selection(
                                t,
                                start_date=tl.get("start_date"),
                                end_date=tl.get("end_date"),
                                granularity=g,
                            )
                        )
                    )
                act_del = menu.addAction("Delete Timeline")

                def _del_tl(t: int = tid) -> None:
                    if self._run_bridge_edit(lambda: self._bridge.delete_pivot_timeline(t)):
                        self._clear_float_selection()

                act_del.triggered.connect(lambda _c=False: _del_tl())
                self._show_context_menu(menu, event.globalPos())
                event.accept()
                return

            slicer = self._hit_test_slicers(pos)
            if slicer is not None:
                sid = int(slicer["id"])
                self.select_slicer(sid)
                menu = QMenu(self)
                act_clear = menu.addAction("Clear Filter")
                act_del = menu.addAction("Delete Slicer")
                act_clear.triggered.connect(
                    lambda _c=False, s=sid: self._run_bridge_edit(
                        lambda: self._bridge.clear_slicer_filter(s)
                    )
                )

                def _del_slicer(s: int = sid) -> None:
                    if self._run_bridge_edit(lambda: self._bridge.delete_pivot_slicer(s)):
                        self._clear_float_selection()

                act_del.triggered.connect(lambda _c=False: _del_slicer())
                self._show_context_menu(menu, event.globalPos())
                event.accept()
                return

            drw = self._hit_test_drawings(pos)
            if drw is not None:
                did = int(drw["id"])
                chart_id = drw.get("chart_id")
                is_form = drw.get("kind") == "form_control"
                self.select_drawing(did)
                menu = QMenu(self)
                act_edit = menu.addAction(
                    "Edit Chart..."
                    if chart_id is not None
                    else (
                        "Control Properties / Assign Macro..."
                        if is_form
                        else "Format Object..."
                    )
                )
                menu.addSeparator()
                act_front = menu.addAction("Bring to Front")
                act_fwd = menu.addAction("Bring Forward")
                act_bwd = menu.addAction("Send Backward")
                act_back = menu.addAction("Send to Back")
                menu.addSeparator()
                act_del = menu.addAction("Delete")
                if chart_id is not None:
                    cid = int(chart_id)
                    act_edit.triggered.connect(lambda _c=False, id_=cid: self.chart_edit_requested.emit(id_))
                elif is_form:
                    act_edit.triggered.connect(
                        lambda _c=False, id_=did: self.form_control_edit_requested.emit(id_)
                    )
                else:
                    act_edit.triggered.connect(lambda _c=False, id_=did: self.shape_edit_requested.emit(id_))
                act_front.triggered.connect(lambda _c=False, id_=did: self._run_bridge_edit(lambda: self._bridge.reorder_drawing(id_, "bring_to_front")))
                act_fwd.triggered.connect(lambda _c=False, id_=did: self._run_bridge_edit(lambda: self._bridge.reorder_drawing(id_, "bring_forward")))
                act_bwd.triggered.connect(lambda _c=False, id_=did: self._run_bridge_edit(lambda: self._bridge.reorder_drawing(id_, "send_backward")))
                act_back.triggered.connect(lambda _c=False, id_=did: self._run_bridge_edit(lambda: self._bridge.reorder_drawing(id_, "send_to_back")))

                def _del_drawing(id_: int = did) -> None:
                    if self._run_bridge_edit(lambda: self._bridge.delete_drawing(id_)):
                        self._clear_float_selection()

                act_del.triggered.connect(lambda _c=False: _del_drawing())
                self._show_context_menu(menu, event.globalPos())
                event.accept()
                return

        kind, r, c = self._hit_test(pos)
        if kind == "cell" and self._bridge.fire_worksheet_before_right_click(
            self._bridge.active_sheet(), r, c
        ):
            self.update()
            event.accept()
            return
        menu = self.build_context_menu_for_hit(kind, r, c)
        if menu is not None:
            self._show_context_menu(
                menu,
                event.globalPos(),
                show_mini_toolbar=(kind in ("cell", "filter_dropdown")),
            )
            event.accept()
            return
        super().contextMenuEvent(event)

    # ---- Phase 6: Sparklines, Comments, Drawings, Charts, Slicers ----

    def show_all_comments(self) -> bool:
        return self._show_all_comments

    def set_show_all_comments(self, enabled: bool) -> None:
        flag = bool(enabled)
        if flag == self._show_all_comments:
            return
        self._show_all_comments = flag
        self.update()

    def selected_drawing_id(self) -> int | None:
        return self._selected_drawing_id

    def selected_slicer_id(self) -> int | None:
        return self._selected_slicer_id

    def selected_timeline_id(self) -> int | None:
        return self._selected_timeline_id

    def selected_drawing(self) -> dict[str, Any] | None:
        if self._selected_drawing_id is None:
            return None
        for d in self._bridge.list_drawings(
            default_col_px=DEFAULT_COL_WIDTH, default_row_px=DEFAULT_ROW_HEIGHT
        ):
            if int(d["id"]) == self._selected_drawing_id:
                return d
        return None

    def _find_active_pivot_ctrl(
        self, list_fn: Any, target_id: int | None
    ) -> dict[str, Any] | None:
        if target_id is None:
            return None
        return next(
            (
                item
                for item in list_fn(
                    self._bridge.active_sheet(),
                    default_col_px=DEFAULT_COL_WIDTH,
                    default_row_px=DEFAULT_ROW_HEIGHT,
                )
                if int(item["id"]) == int(target_id)
            ),
            None,
        )

    def select_drawing(self, drawing_id: int | None) -> None:
        if drawing_id is None:
            self._clear_float_selection()
            return
        self._selected_slicer_id = None
        self._selected_timeline_id = None
        if self.object_drag.crop_id != int(drawing_id):
            self.object_drag.crop_id = None
        self._selected_drawing_id = int(drawing_id)
        self.slicer_selection_changed.emit(None)
        self.timeline_selection_changed.emit(None)
        self.drawing_selection_changed.emit(self.selected_drawing())
        self.update()

    def select_slicer(self, slicer_id: int | None) -> None:
        if slicer_id is None:
            self._clear_float_selection()
            return
        self._selected_drawing_id = None
        self._selected_timeline_id = None
        self._selected_slicer_id = int(slicer_id)
        self.drawing_selection_changed.emit(None)
        self.timeline_selection_changed.emit(None)
        sl = self._find_active_pivot_ctrl(
            self._bridge.list_pivot_slicers, self._selected_slicer_id
        )
        self.slicer_selection_changed.emit(sl)
        self.update()

    def select_timeline(self, timeline_id: int | None) -> None:
        if timeline_id is None:
            self._clear_float_selection()
            return
        self._selected_drawing_id = None
        self._selected_slicer_id = None
        self._selected_timeline_id = int(timeline_id)
        self.drawing_selection_changed.emit(None)
        self.slicer_selection_changed.emit(None)
        tl = self._find_active_pivot_ctrl(
            self._bridge.list_pivot_timelines, self._selected_timeline_id
        )
        self.timeline_selection_changed.emit(tl)
        self.update()

    def _clear_float_selection(self, *, emit_only_if_changed: bool = False) -> None:
        had_d = self._selected_drawing_id is not None
        had_s = self._selected_slicer_id is not None
        had_t = self._selected_timeline_id is not None
        self._selected_drawing_id = None
        self._selected_slicer_id = None
        self._selected_timeline_id = None
        if not emit_only_if_changed or had_d:
            self.drawing_selection_changed.emit(None)
        if not emit_only_if_changed or had_s:
            self.slicer_selection_changed.emit(None)
        if not emit_only_if_changed or had_t:
            self.timeline_selection_changed.emit(None)
        if had_d or had_s or had_t:
            self.update()

    def _on_float_layer_changed(self) -> None:
        if self._selected_drawing_id is not None and self.selected_drawing() is None:
            self._selected_drawing_id = None
            self.drawing_selection_changed.emit(None)
        elif self._selected_drawing_id is not None:
            self.drawing_selection_changed.emit(self.selected_drawing())
        if self._selected_slicer_id is not None:
            sl = self._find_active_pivot_ctrl(
                self._bridge.list_pivot_slicers, self._selected_slicer_id
            )
            if sl is None:
                self._selected_slicer_id = None
            self.slicer_selection_changed.emit(sl)
        if self._selected_timeline_id is not None:
            tl = self._find_active_pivot_ctrl(
                self._bridge.list_pivot_timelines, self._selected_timeline_id
            )
            if tl is None:
                self._selected_timeline_id = None
            self.timeline_selection_changed.emit(tl)
        self.update()

    def _sheet_scroll_pixel_offset(self) -> tuple[float, float]:
        return self._bridge.sheet_scroll_offset(
            self._left_col,
            self._top_row,
            default_col_px=DEFAULT_COL_WIDTH,
            default_row_px=DEFAULT_ROW_HEIGHT,
        )

    def _sheet_to_screen_rect(self, sx: float, sy: float, sw: float, sh: float) -> QRectF:
        ox, oy = self._sheet_scroll_pixel_offset()
        rh_w = float(self._row_header_width())
        ch_h = float(self._col_header_height())
        z = self._zoom
        return QRectF(
            rh_w + (sx - ox) * z,
            ch_h + (sy - oy) * z,
            max(4.0, sw * z),
            max(4.0, sh * z),
        )

    def _float_scroll_geometry(self) -> tuple[int, int, float, float, float, float]:
        fr, fc = self._freeze_panes()
        freeze_x, freeze_y, scroll_dx, scroll_dy = self._bridge.sheet_scroll_geometry(
            self._left_col,
            self._top_row,
            default_col_px=DEFAULT_COL_WIDTH,
            default_row_px=DEFAULT_ROW_HEIGHT,
        )
        return fr, fc, freeze_x, freeze_y, scroll_dx, scroll_dy

    @staticmethod
    def _float_anchor_frozen_axes(
        obj: dict[str, Any],
        sx: float,
        sy: float,
        fr: int,
        fc: int,
        freeze_x: float,
        freeze_y: float,
    ) -> tuple[bool, bool]:
        anc = obj.get("anchor")
        if isinstance(anc, dict) and isinstance(anc.get("from"), dict):
            frm = anc["from"]
            frozen_row = fr > 0 and int(frm.get("row", 0)) < fr
            frozen_col = fc > 0 and int(frm.get("col", 0)) < fc
            return frozen_row, frozen_col
        frozen_row = fr > 0 and sy < (freeze_y - 1e-6)
        frozen_col = fc > 0 and sx < (freeze_x - 1e-6)
        return frozen_row, frozen_col

    def _float_screen_rect_and_clip(
        self,
        obj: dict[str, Any],
        sheet_rect: tuple[float, float, float, float],
        *,
        geom: tuple[int, int, float, float, float, float] | None = None,
    ) -> tuple[QRectF, QRectF]:
        fr, fc, freeze_x, freeze_y, scroll_dx, scroll_dy = (
            geom if geom is not None else self._float_scroll_geometry()
        )
        sx, sy, sw, sh = sheet_rect
        frozen_row, frozen_col = self._float_anchor_frozen_axes(
            obj, sx, sy, fr, fc, freeze_x, freeze_y
        )
        ox_eff = 0.0 if frozen_col else scroll_dx
        oy_eff = 0.0 if frozen_row else scroll_dy
        rh_w = float(self._row_header_width())
        ch_h = float(self._col_header_height())
        vp = self._viewport_rect()
        grid_left, grid_right, _ = self._grid_bounds(vp, int(rh_w), int(ch_h))
        z = self._zoom
        fx = (grid_right - (sx - ox_eff + sw) * z) if self._right_to_left else (grid_left + (sx - ox_eff) * z)
        rect = QRectF(
            fx,
            ch_h + (sy - oy_eff) * z,
            max(0.0 if obj.get("kind") == "shape" else 4.0, sw * z),
            max(0.0 if obj.get("kind") == "shape" else 4.0, sh * z),
        )
        if self._right_to_left:
            clip_right = grid_right if frozen_col else (grid_right - freeze_x * z)
            clip_left = grid_left
        else:
            clip_left = grid_left if frozen_col else (grid_left + freeze_x * z)
            clip_right = grid_right
        clip_top = ch_h if frozen_row else (ch_h + freeze_y * z)
        clip_rect = QRectF(
            clip_left,
            clip_top,
            max(0.0, clip_right - clip_left),
            max(0.0, float(vp.height()) - clip_top),
        )
        return rect, clip_rect

    def _effective_drawing_sheet_rect(self, drw: dict[str, Any]) -> tuple[float, float, float, float]:
        did = int(drw["id"])
        if (
            self._float_drag_kind == "drawing"
            and self._float_drag_id == did
            and self._float_drag_preview_rect is not None
        ):
            return self._float_drag_preview_rect
        r = drw["rect"]
        return (float(r[0]), float(r[1]), float(r[2]), float(r[3]))

    def _effective_slicer_sheet_rect(self, sl: dict[str, Any]) -> tuple[float, float, float, float]:
        return self._effective_float_sheet_rect("slicer", sl)

    def _effective_timeline_sheet_rect(self, tl: dict[str, Any]) -> tuple[float, float, float, float]:
        return self._effective_float_sheet_rect("timeline", tl)

    def _effective_float_sheet_rect(
        self, kind: str, obj: dict[str, Any]
    ) -> tuple[float, float, float, float]:
        oid = int(obj["id"])
        if (
            self._float_drag_kind == kind
            and self._float_drag_id == oid
            and self._float_drag_preview_rect is not None
        ):
            return self._float_drag_preview_rect
        r = obj["rect"]
        return (float(r[0]), float(r[1]), float(r[2]), float(r[3]))

    def drawing_screen_rect(self, drawing_id: int) -> QRectF | None:
        for d in self._bridge.list_drawings(
            default_col_px=DEFAULT_COL_WIDTH, default_row_px=DEFAULT_ROW_HEIGHT
        ):
            if int(d["id"]) == int(drawing_id):
                rect, _ = self._float_screen_rect_and_clip(
                    d, self._effective_drawing_sheet_rect(d)
                )
                return rect
        return None

    def slicer_screen_rect(self, slicer_id: int) -> QRectF | None:
        sl = self._find_active_pivot_ctrl(self._bridge.list_pivot_slicers, slicer_id)
        if sl is not None:
            rect, _ = self._float_screen_rect_and_clip(sl, self._effective_timeline_or_slicer_rect("slicer", sl))
            return rect
        return None

    def _effective_timeline_or_slicer_rect(
        self, kind: str, obj: dict[str, Any]
    ) -> tuple[float, float, float, float]:
        return self._effective_float_sheet_rect(kind, obj)

    def timeline_screen_rect(self, timeline_id: int) -> QRectF | None:
        tl = self._find_active_pivot_ctrl(self._bridge.list_pivot_timelines, timeline_id)
        if tl is not None:
            rect, _ = self._float_screen_rect_and_clip(
                tl, self._effective_timeline_sheet_rect(tl)
            )
            return rect
        return None

    @staticmethod
    def _handles_for_rect(rect: QRectF) -> dict[str, QRectF]:
        hs = 8.0
        half = hs / 2.0
        cx, cy = rect.center().x(), rect.center().y()
        pts = {
            "nw": (rect.left(), rect.top()),
            "n": (cx, rect.top()),
            "ne": (rect.right(), rect.top()),
            "e": (rect.right(), cy),
            "se": (rect.right(), rect.bottom()),
            "s": (cx, rect.bottom()),
            "sw": (rect.left(), rect.bottom()),
            "w": (rect.left(), cy),
        }
        return {k: QRectF(px - half, py - half, hs, hs) for k, (px, py) in pts.items()}

    def selected_drawing_handles(self) -> dict[str, QRectF]:
        if self._selected_drawing_id is not None:
            for d in self._bridge.list_drawings(
                default_col_px=DEFAULT_COL_WIDTH, default_row_px=DEFAULT_ROW_HEIGHT
            ):
                if int(d["id"]) == int(self._selected_drawing_id):
                    r, clip_r = self._float_screen_rect_and_clip(
                        d, self._effective_drawing_sheet_rect(d)
                    )
                    return {
                        k: hr
                        for k, hr in self.object_drag.handles(d, r).items()
                        if clip_r.contains(hr.center())
                    }
            return {}
        if self._selected_slicer_id is not None:
            sl = self._find_active_pivot_ctrl(
                self._bridge.list_pivot_slicers, self._selected_slicer_id
            )
            if sl is not None:
                r, clip_r = self._float_screen_rect_and_clip(
                    sl, self._effective_slicer_sheet_rect(sl)
                )
                return {
                    k: hr
                    for k, hr in self._handles_for_rect(r).items()
                    if clip_r.contains(hr.center())
                }
            return {}
        if self._selected_timeline_id is not None:
            tl = self._find_active_pivot_ctrl(
                self._bridge.list_pivot_timelines, self._selected_timeline_id
            )
            if tl is not None:
                r, clip_r = self._float_screen_rect_and_clip(
                    tl, self._effective_timeline_sheet_rect(tl)
                )
                return {
                    k: hr
                    for k, hr in self._handles_for_rect(r).items()
                    if clip_r.contains(hr.center())
                }
            return {}
        return {}

    def _slicer_item_rects_for(
        self, slicer: dict[str, Any], card_rect: QRectF
    ) -> tuple[QRectF, list[tuple[dict[str, Any], QRectF]]]:
        z = self._zoom
        hdr_h = min(card_rect.height() * 0.4, max(18.0, 24.0 * z))
        clear_rect = QRectF(
            max(card_rect.left() + 4.0, card_rect.right() - 28.0 * z),
            card_rect.top() + 3.0,
            min(24.0 * z, max(12.0, card_rect.width() * 0.25)),
            max(12.0, hdr_h - 6.0),
        )
        body_x = card_rect.left() + 5.0
        body_y = card_rect.top() + hdr_h + 5.0
        body_w = max(12.0, card_rect.width() - 10.0)
        cols = max(1, int(slicer.get("column_count") or 1))
        gap = max(2.0, 3.0 * z)
        pill_h = max(16.0, 22.0 * z)
        pill_w = max(14.0, (body_w - gap * (cols - 1)) / cols)
        out: list[tuple[dict[str, Any], QRectF]] = []
        for idx, it in enumerate(slicer.get("items") or []):
            rr, cc = divmod(idx, cols)
            pr = QRectF(
                body_x + cc * (pill_w + gap),
                body_y + rr * (pill_h + gap),
                pill_w,
                pill_h,
            )
            if pr.top() < card_rect.bottom() - 4.0:
                out.append((it, pr))
        return clear_rect, out

    def slicer_item_screen_rect(self, slicer_id: int, item_value: str) -> QRectF | None:
        for sl in self._bridge.list_pivot_slicers(
            self._bridge.active_sheet(),
            default_col_px=DEFAULT_COL_WIDTH,
            default_row_px=DEFAULT_ROW_HEIGHT,
        ):
            if int(sl["id"]) == int(slicer_id):
                card_rect, _ = self._float_screen_rect_and_clip(
                    sl, self._effective_slicer_sheet_rect(sl)
                )
                _, pairs = self._slicer_item_rects_for(sl, card_rect)
                for it, pr in pairs:
                    if str(it.get("value", "")) == str(item_value):
                        return pr
        return None

    def _timeline_layout_rects(
        self, timeline: dict[str, Any], card_rect: QRectF
    ) -> dict[str, Any]:
        z = self._zoom
        hdr_h = min(card_rect.height() * 0.28, max(20.0, 24.0 * z))
        clear_w = min(22.0 * z, max(14.0, card_rect.width() * 0.14))
        clear_rect = QRectF(
            max(card_rect.left() + 4.0, card_rect.right() - clear_w - 4.0),
            card_rect.top() + 3.0,
            clear_w,
            max(12.0, hdr_h - 6.0),
        )
        pill_w = max(16.0, 19.0 * z)
        pill_gap = max(2.0, 2.0 * z)
        grans = [("years", "Y"), ("quarters", "Q"), ("months", "M"), ("days", "D")]
        gran_total_w = len(grans) * pill_w + (len(grans) - 1) * pill_gap
        gran_x0 = max(card_rect.left() + 40.0, clear_rect.left() - gran_total_w - 6.0)
        gran_rects: list[tuple[str, str, QRectF]] = []
        for idx, (g_key, g_lbl) in enumerate(grans):
            gr = QRectF(
                gran_x0 + idx * (pill_w + pill_gap),
                card_rect.top() + 3.0,
                pill_w,
                max(12.0, hdr_h - 6.0),
            )
            if gr.right() <= clear_rect.left() - 2.0:
                gran_rects.append((g_key, g_lbl, gr))

        sub_h = max(14.0, 16.0 * z)
        sub_rect = QRectF(
            card_rect.left() + 8.0,
            card_rect.top() + hdr_h + 2.0,
            max(20.0, card_rect.width() - 16.0),
            sub_h,
        )
        strip_top = sub_rect.bottom() + 4.0
        strip_h = max(18.0, card_rect.bottom() - strip_top - 8.0)
        strip_left = card_rect.left() + 8.0
        strip_w = max(20.0, card_rect.width() - 16.0)
        buckets = timeline.get("buckets") or []
        bucket_rects: list[tuple[int, dict[str, Any], QRectF]] = []
        prev_rect: QRectF | None = None
        next_rect: QRectF | None = None
        vis_count = len(buckets)
        scroll_offset = 0
        if buckets:
            b_gap = max(2.0, 2.5 * z)
            min_bw = max(14.0, 26.0 * z)
            needed_w = len(buckets) * min_bw + b_gap * max(0, len(buckets) - 1)
            if needed_w > strip_w and len(buckets) > 1 and strip_w > 54.0:
                arrow_w = max(14.0, 16.0 * z)
                arrow_gap = max(2.0, 3.0 * z)
                prev_rect = QRectF(strip_left, strip_top, arrow_w, strip_h)
                next_rect = QRectF(strip_left + strip_w - arrow_w, strip_top, arrow_w, strip_h)
                inner_left = prev_rect.right() + arrow_gap
                inner_w = max(16.0, next_rect.left() - arrow_gap - inner_left)
                vis_count = max(1, min(len(buckets), int((inner_w + b_gap) // (min_bw + b_gap))))
                tid_key = int(timeline.get("id", 0))
                max_off = max(0, len(buckets) - vis_count)
                scroll_offset = max(0, min(self._timeline_scroll_offsets.get(tid_key, 0), max_off))
                b_w = max(10.0, (inner_w - b_gap * max(0, vis_count - 1)) / vis_count)
                for rel_i in range(vis_count):
                    orig_idx = scroll_offset + rel_i
                    b = buckets[orig_idx]
                    bx = inner_left + rel_i * (b_w + b_gap)
                    br = QRectF(bx, strip_top, min(b_w, next_rect.left() - arrow_gap - bx), strip_h)
                    bucket_rects.append((orig_idx, b, br))
            else:
                b_w = max(8.0, (strip_w - b_gap * max(0, len(buckets) - 1)) / len(buckets))
                for idx, b in enumerate(buckets):
                    bx = strip_left + idx * (b_w + b_gap)
                    if bx + 2.0 > card_rect.right() - 4.0:
                        break
                    br = QRectF(bx, strip_top, min(b_w, card_rect.right() - 4.0 - bx), strip_h)
                    bucket_rects.append((idx, b, br))
        return {
            "hdr_h": hdr_h,
            "clear_rect": clear_rect,
            "gran_rects": gran_rects,
            "sub_rect": sub_rect,
            "bucket_rects": bucket_rects,
            "prev_rect": prev_rect,
            "next_rect": next_rect,
            "vis_count": vis_count,
            "total_buckets": len(buckets),
            "scroll_offset": scroll_offset,
        }

    def timeline_bucket_screen_rect(
        self, timeline_id: int, label_or_index: str | int
    ) -> QRectF | None:
        tl = self._find_active_pivot_ctrl(self._bridge.list_pivot_timelines, timeline_id)
        if tl is None:
            return None
        card_rect, _ = self._float_screen_rect_and_clip(
            tl, self._effective_timeline_sheet_rect(tl)
        )
        layout = self._timeline_layout_rects(tl, card_rect)
        for idx, b, br in layout["bucket_rects"]:
            if isinstance(label_or_index, int) and idx == label_or_index:
                return br
            if isinstance(label_or_index, str) and (
                str(b.get("label", "")) == label_or_index
                or str(b.get("start_date", "")) == label_or_index
            ):
                return br
        buckets = tl.get("buckets") or []
        target_idx: int | None = None
        if isinstance(label_or_index, int) and 0 <= label_or_index < len(buckets):
            target_idx = label_or_index
        elif isinstance(label_or_index, str):
            for i, b in enumerate(buckets):
                if (
                    str(b.get("label", "")) == label_or_index
                    or str(b.get("start_date", "")) == label_or_index
                ):
                    target_idx = i
                    break
        if target_idx is not None:
            vis_n = max(1, int(layout.get("vis_count", 1)))
            self._timeline_scroll_offsets[int(timeline_id)] = max(
                0, min(target_idx, max(0, len(buckets) - vis_n))
            )
            layout2 = self._timeline_layout_rects(tl, card_rect)
            for idx, _b, br in layout2["bucket_rects"]:
                if idx == target_idx:
                    return br
        return None

    def timeline_granularity_screen_rect(
        self, timeline_id: int, granularity: str
    ) -> QRectF | None:
        tl = self._find_active_pivot_ctrl(self._bridge.list_pivot_timelines, timeline_id)
        if tl is None:
            return None
        card_rect, _ = self._float_screen_rect_and_clip(
            tl, self._effective_timeline_sheet_rect(tl)
        )
        layout = self._timeline_layout_rects(tl, card_rect)
        target = granularity.strip().lower()
        for g_key, _, gr in layout["gran_rects"]:
            if g_key == target:
                return gr
        return None

    def timeline_clear_screen_rect(self, timeline_id: int) -> QRectF | None:
        tl = self._find_active_pivot_ctrl(self._bridge.list_pivot_timelines, timeline_id)
        if tl is None:
            return None
        card_rect, _ = self._float_screen_rect_and_clip(
            tl, self._effective_timeline_sheet_rect(tl)
        )
        return self._timeline_layout_rects(tl, card_rect)["clear_rect"]

    def _paint_timeline_card(
        self,
        painter: QPainter,
        timeline: dict[str, Any],
        card_rect: QRectF,
        *,
        selected: bool,
    ) -> None:
        z = self._zoom
        layout = self._timeline_layout_rects(timeline, card_rect)
        hdr_h = float(layout["hdr_h"])
        clear_rect: QRectF = layout["clear_rect"]
        gran_rects: list[tuple[str, str, QRectF]] = layout["gran_rects"]
        sub_rect: QRectF = layout["sub_rect"]
        bucket_rects: list[tuple[int, dict[str, Any], QRectF]] = layout["bucket_rects"]

        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.fillRect(card_rect, QColor("#FFFFFF"))
        border_color = QColor("#4338CA") if selected else QColor("#B4C0CC")
        painter.setPen(QPen(border_color, 1.5 if selected else 1.0))
        painter.drawRect(card_rect)

        hdr_rect = QRectF(card_rect.left(), card_rect.top(), card_rect.width(), hdr_h)
        painter.fillRect(hdr_rect, QColor("#F3F6FA"))
        caption = str(timeline.get("caption") or timeline.get("field_name") or "Timeline")
        title_right = (
            gran_rects[0][2].left() - 4.0 if gran_rects else clear_rect.left() - 4.0
        )
        title_rect = QRectF(
            card_rect.left() + 8.0,
            card_rect.top() + 2.0,
            max(20.0, title_right - (card_rect.left() + 8.0)),
            hdr_h - 4.0,
        )
        f_hdr = QFont("Calibri", max(8, int(round(10 * z))))
        f_hdr.setBold(True)
        painter.setFont(f_hdr)
        painter.setPen(QColor("#1F2933"))
        painter.drawText(
            title_rect,
            Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
            caption,
        )

        cur_gran = str(timeline.get("granularity") or "months").lower()
        f_pill = QFont("Calibri", max(7, int(round(8.5 * z))))
        painter.setFont(f_pill)
        for g_key, g_lbl, gr in gran_rects:
            is_active = cur_gran == g_key
            painter.fillRect(gr, QColor("#4338CA") if is_active else QColor("#E5ECF3"))
            painter.setPen(QPen(QColor("#3529A0") if is_active else QColor("#C2CDD9"), 0.8))
            painter.drawRect(gr)
            painter.setPen(QColor("#FFFFFF") if is_active else QColor("#334E68"))
            painter.drawText(gr, Qt.AlignmentFlag.AlignCenter, g_lbl)

        filtered = timeline.get("start_date") is not None or timeline.get("end_date") is not None
        painter.fillRect(clear_rect, QColor("#FCEAEA") if filtered else QColor("#EEF2F6"))
        painter.setPen(QPen(QColor("#D64545") if filtered else QColor("#C5CED8"), 0.9))
        painter.drawRect(clear_rect)
        painter.setPen(QColor("#A61B1B") if filtered else QColor("#829AB1"))
        painter.drawText(clear_rect, Qt.AlignmentFlag.AlignCenter, "✕")

        sd = timeline.get("start_date")
        ed = timeline.get("end_date")
        range_lbl = f"{sd} .. {ed}" if sd and ed else (str(sd or ed) if (sd or ed) else "All Periods")
        f_sub = QFont("Calibri", max(7, int(round(9 * z))))
        painter.setFont(f_sub)
        painter.setPen(QColor("#4338CA") if filtered else QColor("#52606D"))
        painter.drawText(
            sub_rect,
            Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
            range_lbl,
        )

        tid = int(timeline["id"])
        drag_info = (
            self._timeline_drag_select
            if self._timeline_drag_select is not None
            and int(self._timeline_drag_select.get("timeline_id", -1)) == tid
            else None
        )
        drag_lo = drag_hi = -1
        if drag_info is not None:
            drag_lo = min(int(drag_info["anchor_idx"]), int(drag_info["cur_idx"]))
            drag_hi = max(int(drag_info["anchor_idx"]), int(drag_info["cur_idx"]))

        f_tile = QFont("Calibri", max(7, int(round(8.5 * z))))
        painter.setFont(f_tile)
        for idx, b, br in bucket_rects:
            is_sel = (drag_lo <= idx <= drag_hi) if drag_info is not None else bool(b.get("selected"))
            has_data = bool(b.get("has_data", True))
            if is_sel:
                bg = QColor("#2B6CB0")
                fg = QColor("#FFFFFF")
                bd = QColor("#1A4F8B")
            elif has_data:
                bg = QColor("#EDF2F7")
                fg = QColor("#1F2933")
                bd = QColor("#CBD5E1")
            else:
                bg = QColor("#F8FAFC")
                fg = QColor("#9AA5B1")
                bd = QColor("#E2E8F0")
            painter.fillRect(br, bg)
            painter.setPen(QPen(bd, 0.9))
            painter.drawRect(br)
            painter.setPen(fg)
            painter.drawText(
                br.adjusted(2.0, 0.0, -2.0, 0.0),
                Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextSingleLine,
                str(b.get("label", "")),
            )
        prev_rect = layout.get("prev_rect")
        next_rect = layout.get("next_rect")
        scroll_off = int(layout.get("scroll_offset", 0))
        vis_n = int(layout.get("vis_count", 0))
        tot_b = int(layout.get("total_buckets", 0))
        if prev_rect is not None and next_rect is not None:
            for ar, sym, enabled in (
                (prev_rect, "<", scroll_off > 0),
                (next_rect, ">", scroll_off + vis_n < tot_b),
            ):
                painter.fillRect(ar, QColor("#EDF2F7" if enabled else "#F8FAFC"))
                painter.setPen(QPen(QColor("#CBD5E1"), 0.9))
                painter.drawRect(ar)
                painter.setPen(QColor("#1F2933" if enabled else "#B0BEC5"))
                painter.drawText(ar, Qt.AlignmentFlag.AlignCenter, sym)
        painter.restore()

    def _paint_sparkline_cell(
        self, painter: QPainter, rect: QRectF, vis: dict[str, Any]
    ) -> None:
        box = rect.adjusted(3.0, 3.0, -3.0, -3.0)
        pts = vis.get("points") or []
        if box.width() < 4.0 or box.height() < 4.0 or not pts:
            return

        painter.save()
        painter.setClipRect(box)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)

        st = str(vis.get("spark_type", "line"))
        y_min = float(vis.get("y_min", 0.0))
        y_max = float(vis.get("y_max", 1.0))
        yspan = max(y_max - y_min, 1e-9)
        rtl = bool(vis.get("right_to_left", False))
        blanks = str(vis.get("display_blanks_as", "zero"))
        colors = vis.get("colors") or {}

        def map_y(v: float) -> float:
            frac = max(0.0, min(1.0, (v - y_min) / yspan))
            return box.bottom() - frac * box.height()

        def point_color(pt: dict[str, Any]) -> QColor:
            if vis.get("show_high") and pt.get("is_high"):
                return _rgb_qcolor(int(colors.get("high_rgb", 0x00B050)))
            if vis.get("show_low") and pt.get("is_low"):
                return _rgb_qcolor(int(colors.get("low_rgb", 0xD00000)))
            if vis.get("show_negative") and pt.get("is_negative"):
                return _rgb_qcolor(int(colors.get("negative_rgb", 0xC00000)))
            if vis.get("show_first") and pt.get("is_first"):
                return _rgb_qcolor(int(colors.get("first_rgb", 0xD00000)))
            if vis.get("show_last") and pt.get("is_last"):
                return _rgb_qcolor(int(colors.get("last_rgb", 0xD00000)))
            return _rgb_qcolor(int(colors.get("series_rgb", 0x376092)))

        if vis.get("display_x_axis") and y_min <= 0.0 <= y_max:
            zy = map_y(0.0)
            painter.setPen(QPen(_rgb_qcolor(int(colors.get("axis_rgb", 0x000000))), 0.9))
            painter.drawLine(QPointF(box.left(), zy), QPointF(box.right(), zy))

        n = len(pts)
        date_xs = [p.get("date_x") for p in pts]
        use_dates = bool(vis.get("date_axis")) and sum(x is not None for x in date_xs) >= 2
        if use_dates:
            valid_d = [float(x) for x in date_xs if x is not None]
            d0, d1 = min(valid_d), max(valid_d)
            dspan = max(d1 - d0, 1e-9)

            def map_x(idx: int) -> float:
                dx = date_xs[idx]
                f = (float(dx) - d0) / dspan if dx is not None else (idx / max(n - 1, 1))
                if rtl:
                    f = 1.0 - f
                return box.left() + f * box.width()
        else:
            def map_x(idx: int) -> float:
                f = (idx + 0.5) / max(n, 1)
                if rtl:
                    f = 1.0 - f
                return box.left() + f * box.width()

        if st in ("column", "stacked"):
            slot_w = box.width() / max(n, 1)
            bar_w = max(1.5, slot_w * 0.72)
            base_v = 0.0 if y_min <= 0.0 <= y_max else (y_min if y_min > 0.0 else y_max)
            base_y = map_y(base_v)
            for i, pt in enumerate(pts):
                raw_v = pt.get("value")
                if raw_v is None:
                    if blanks == "zero":
                        fv = 0.0
                    else:
                        continue
                else:
                    fv = float(raw_v)
                if st == "stacked":
                    fv = 1.0 if fv > 0.0 else (-1.0 if fv < 0.0 else 0.0)
                if abs(fv - base_v) < 1e-12:
                    continue
                tip_y = map_y(fv)
                cx = map_x(i)
                br = QRectF(cx - bar_w / 2.0, min(base_y, tip_y), bar_w, max(1.5, abs(tip_y - base_y)))
                painter.setPen(Qt.PenStyle.NoPen)
                painter.setBrush(point_color(pt))
                painter.drawRect(br)
        else:
            lw = max(0.8, float(vis.get("line_weight_pt", 0.75)) * self._zoom)
            series_col = _rgb_qcolor(int(colors.get("series_rgb", 0x376092)))
            path = QPainterPath()
            started = False
            dots: list[tuple[QPointF, dict[str, Any]]] = []
            for i, pt in enumerate(pts):
                raw_v = pt.get("value")
                if raw_v is None:
                    if blanks == "zero":
                        fv = 0.0
                    elif blanks == "interpolated":
                        continue
                    else:
                        started = False
                        continue
                else:
                    fv = float(raw_v)
                qpt = QPointF(map_x(i), map_y(fv))
                if not started:
                    path.moveTo(qpt)
                    started = True
                else:
                    path.lineTo(qpt)
                dots.append((qpt, pt))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.setPen(QPen(series_col, lw))
            painter.drawPath(path)

            show_markers = bool(vis.get("show_markers"))
            for qpt, pt in dots:
                accent = (
                    (vis.get("show_high") and pt.get("is_high"))
                    or (vis.get("show_low") and pt.get("is_low"))
                    or (vis.get("show_negative") and pt.get("is_negative"))
                    or (vis.get("show_first") and pt.get("is_first"))
                    or (vis.get("show_last") and pt.get("is_last"))
                )
                if show_markers or accent:
                    col = point_color(pt)
                    if not accent and show_markers:
                        col = _rgb_qcolor(int(colors.get("markers_rgb", colors.get("series_rgb", 0x376092))))
                    painter.setPen(Qt.PenStyle.NoPen)
                    painter.setBrush(col)
                    r = 2.4 if accent else 1.8
                    painter.drawEllipse(qpt, r, r)

        painter.restore()

    def _paint_shape_or_textbox(
        self, painter: QPainter, drw: dict[str, Any], rect: QRectF
    ) -> None:
        paint_drawing(
            painter,
            drw,
            rect,
            pt=float(self._zoom) * 96.0 / 72.0,
            image=self._media_image,
            theme_xml=self._bridge.theme_xml(),
        )

    def _media_image(self, media_id: int) -> QImage | None:
        """A picture of the workbook, read once."""
        known = self._picture_cache.get(media_id)
        if known is None:
            raw = self._bridge.get_media_bytes(media_id)
            known = QImage.fromData(raw) if raw else QImage()
            self._picture_cache[media_id] = known
        return None if known.isNull() else known

    def _paint_form_control(
        self, painter: QPainter, drw: dict[str, Any], rect: QRectF
    ) -> None:
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        ck = str(drw.get("control_kind") or "button")
        label = str(drw.get("label") or drw.get("text") or "")
        checked = bool(drw.get("checked"))
        value = int(drw.get("value") or 0)
        font = QFont("Segoe UI", max(7, int(round(9 * self._zoom))))
        painter.setFont(font)

        if ck == "button":
            painter.setBrush(QColor("#F3F4F6"))
            painter.setPen(QPen(QColor("#6B7280"), 1.0))
            painter.drawRoundedRect(rect, 3.0, 3.0)
            painter.setPen(QPen(QColor("#FFFFFF"), 1.0))
            painter.drawLine(
                QPointF(rect.left() + 2.0, rect.top() + 1.5),
                QPointF(rect.right() - 2.0, rect.top() + 1.5),
            )
            painter.setPen(QColor("#111827"))
            painter.drawText(
                rect.adjusted(6.0, 2.0, -6.0, -2.0),
                Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap,
                label,
            )
        elif ck in ("checkbox", "option_button"):
            painter.setBrush(QColor(255, 255, 255, 210))
            painter.setPen(QPen(QColor("#D1D5DB"), 0.75))
            painter.drawRoundedRect(rect, 2.0, 2.0)
            box_sz = max(10.0, min(14.0, rect.height() * 0.58))
            bx = rect.left() + 6.0
            by = rect.center().y() - box_sz / 2.0
            ind = QRectF(bx, by, box_sz, box_sz)
            if ck == "checkbox":
                painter.setBrush(QColor("#4338CA") if checked else QColor("#FFFFFF"))
                painter.setPen(QPen(QColor("#4338CA" if checked else "#4B5563"), 1.25))
                painter.drawRoundedRect(ind, 2.0, 2.0)
                if checked:
                    painter.setPen(QPen(QColor("#FFFFFF"), 1.75, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
                    painter.drawPolyline(
                        QPolygonF(
                            [
                                QPointF(bx + box_sz * 0.22, by + box_sz * 0.52),
                                QPointF(bx + box_sz * 0.44, by + box_sz * 0.76),
                                QPointF(bx + box_sz * 0.80, by + box_sz * 0.26),
                            ]
                        )
                    )
            else:
                painter.setBrush(QColor("#FFFFFF"))
                painter.setPen(QPen(QColor("#4338CA" if checked else "#4B5563"), 1.35))
                painter.drawEllipse(ind)
                if checked:
                    painter.setBrush(QColor("#4338CA"))
                    painter.setPen(Qt.PenStyle.NoPen)
                    inset = box_sz * 0.27
                    painter.drawEllipse(ind.adjusted(inset, inset, -inset, -inset))
            painter.setPen(QColor("#111827"))
            painter.drawText(
                QRectF(bx + box_sz + 6.0, rect.top() + 2.0, max(10.0, rect.right() - bx - box_sz - 10.0), max(10.0, rect.height() - 4.0)),
                Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft | Qt.TextFlag.TextWordWrap,
                label,
            )
        elif ck == "spin_button":
            painter.setBrush(QColor("#F3F4F6"))
            painter.setPen(QPen(QColor("#6B7280"), 1.0))
            painter.drawRoundedRect(rect, 2.0, 2.0)
            mid_y = rect.center().y()
            painter.drawLine(QPointF(rect.left() + 1.0, mid_y), QPointF(rect.right() - 1.0, mid_y))
            cx = rect.center().x()
            tri_w = min(6.0, rect.width() * 0.26)
            tri_h = min(5.0, rect.height() * 0.18)
            top_cy = (rect.top() + mid_y) * 0.5
            bot_cy = (mid_y + rect.bottom()) * 0.5
            painter.setBrush(QColor("#374151"))
            painter.setPen(Qt.PenStyle.NoPen)
            painter.drawPolygon(
                QPolygonF(
                    [
                        QPointF(cx, top_cy - tri_h * 0.6),
                        QPointF(cx + tri_w, top_cy + tri_h * 0.5),
                        QPointF(cx - tri_w, top_cy + tri_h * 0.5),
                    ]
                )
            )
            painter.drawPolygon(
                QPolygonF(
                    [
                        QPointF(cx, bot_cy + tri_h * 0.6),
                        QPointF(cx + tri_w, bot_cy - tri_h * 0.5),
                        QPointF(cx - tri_w, bot_cy - tri_h * 0.5),
                    ]
                )
            )
            if rect.width() >= 48.0:
                painter.setPen(QColor("#4B5563"))
                painter.drawText(
                    rect.adjusted(4.0, 2.0, -4.0, -2.0),
                    Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
                    str(value),
                )
        elif ck == "list_box":
            items = self._bridge.resolve_form_control_items(drw)
            painter.setBrush(QColor("#FFFFFF"))
            painter.setPen(QPen(QColor("#6B7280"), 1.0))
            painter.drawRoundedRect(rect, 2.0, 2.0)
            sb_w = min(14.0, rect.width() * 0.2)
            sb_rect = QRectF(rect.right() - sb_w, rect.top() + 1.0, sb_w - 1.0, max(4.0, rect.height() - 2.0))
            painter.fillRect(sb_rect, QColor("#F3F4F6"))
            painter.setPen(QPen(QColor("#D1D5DB"), 0.8))
            painter.drawLine(QPointF(sb_rect.left(), sb_rect.top()), QPointF(sb_rect.left(), sb_rect.bottom()))
            row_h = max(14.0, 18.0 * self._zoom)
            inner_h = max(4.0, rect.height() - 4.0)
            max_rows = max(1, int(inner_h // row_h))
            text_w = max(8.0, rect.width() - sb_w - 8.0)
            painter.save()
            painter.setClipRect(rect.adjusted(2.0, 2.0, -sb_w - 1.0, -2.0))
            for idx, item_txt in enumerate(items[:max_rows]):
                iy = rect.top() + 2.0 + idx * row_h
                ir = QRectF(rect.left() + 2.0, iy, text_w + 4.0, row_h)
                selected_item = (idx + 1) == value
                if selected_item:
                    painter.fillRect(ir, QColor("#4338CA"))
                    painter.setPen(QColor("#FFFFFF"))
                else:
                    painter.setPen(QColor("#111827"))
                painter.drawText(
                    ir.adjusted(4.0, 0.0, -2.0, 0.0),
                    Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
                    item_txt,
                )
            painter.restore()
            cx = sb_rect.center().x()
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor("#4B5563"))
            painter.drawPolygon(QPolygonF([QPointF(cx, sb_rect.top() + 4.0), QPointF(cx + 3.5, sb_rect.top() + 8.5), QPointF(cx - 3.5, sb_rect.top() + 8.5)]))
            painter.drawPolygon(QPolygonF([QPointF(cx, sb_rect.bottom() - 4.0), QPointF(cx + 3.5, sb_rect.bottom() - 8.5), QPointF(cx - 3.5, sb_rect.bottom() - 8.5)]))
        elif ck == "combo_box":
            items = self._bridge.resolve_form_control_items(drw)
            sel_text = items[value - 1] if 1 <= value <= len(items) else label
            painter.setBrush(QColor("#FFFFFF"))
            painter.setPen(QPen(QColor("#6B7280"), 1.0))
            painter.drawRoundedRect(rect, 2.0, 2.0)
            btn_w = min(20.0, rect.width() * 0.25)
            btn_rect = QRectF(rect.right() - btn_w, rect.top() + 1.0, btn_w - 1.0, max(4.0, rect.height() - 2.0))
            painter.fillRect(btn_rect, QColor("#F3F4F6"))
            painter.setPen(QPen(QColor("#D1D5DB"), 0.8))
            painter.drawLine(QPointF(btn_rect.left(), btn_rect.top()), QPointF(btn_rect.left(), btn_rect.bottom()))
            painter.setPen(QColor("#111827"))
            painter.drawText(
                QRectF(rect.left() + 6.0, rect.top() + 1.0, max(8.0, rect.width() - btn_w - 8.0), max(8.0, rect.height() - 2.0)),
                Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
                sel_text,
            )
            cx = btn_rect.center().x()
            cy = btn_rect.center().y()
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor("#374151"))
            painter.drawPolygon(QPolygonF([QPointF(cx - 4.0, cy - 2.0), QPointF(cx + 4.0, cy - 2.0), QPointF(cx, cy + 3.0)]))
        painter.restore()

    def _paint_picture_drawing(
        self, painter: QPainter, drw: dict[str, Any], rect: QRectF
    ) -> None:
        cam_range = drw.get("camera_range")
        if cam_range:
            if paint_camera_picture_range(
                painter,
                self._bridge,
                str(cam_range),
                rect,
                self._bridge.active_sheet(),
            ):
                return
        self._paint_shape_or_textbox(painter, drw, rect)

    def _resolve_cell_qimage(self, raw: bytes | None) -> QImage | None:
        if not raw:
            return None
        b = bytes(raw)
        cached = self._cell_image_qimage_cache.get(b)
        if cached is not None:
            return None if cached.isNull() else cached
        img = QImage.fromData(b)
        if len(self._cell_image_qimage_cache) >= 128:
            self._cell_image_qimage_cache.clear()
        self._cell_image_qimage_cache[b] = img
        return None if img.isNull() else img

    def _paint_slicer_card(
        self,
        painter: QPainter,
        slicer: dict[str, Any],
        card_rect: QRectF,
        *,
        selected: bool,
    ) -> None:
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        sid = int(slicer["id"])

        painter.setBrush(QColor("#FFFFFF"))
        painter.setPen(QPen(QColor("#4338CA" if selected else "#93A9C8"), 1.5 if selected else 1.0))
        painter.drawRoundedRect(card_rect, 4.0, 4.0)

        clear_rect, item_pairs = self._slicer_item_rects_for(slicer, card_rect)
        self._slicer_clear_rects[sid] = clear_rect

        hdr_h = min(card_rect.height() * 0.4, max(18.0, 24.0 * self._zoom))
        hdr_rect = QRectF(card_rect.left(), card_rect.top(), card_rect.width(), hdr_h)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor("#2F5597"))
        painter.drawRoundedRect(hdr_rect, 3.0, 3.0)

        painter.setFont(QFont("Segoe UI", max(7, int(round(9 * self._zoom))), QFont.Weight.DemiBold))
        painter.setPen(QColor("#FFFFFF"))
        cap = str(slicer.get("caption") or slicer.get("field_name") or "Slicer")
        painter.drawText(
            QRectF(hdr_rect.left() + 6.0, hdr_rect.top(), max(10.0, clear_rect.left() - hdr_rect.left() - 8.0), hdr_h),
            Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
            cap,
        )

        # Clear button
        is_filtered = slicer.get("selected_items") is not None
        painter.setBrush(QColor("#DC2626" if is_filtered else "#475569"))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.drawRoundedRect(clear_rect, 2.0, 2.0)
        painter.setFont(QFont("Segoe UI", max(6, int(round(8 * self._zoom))), QFont.Weight.Bold))
        painter.setPen(QColor("#FFFFFF"))
        painter.drawText(clear_rect, Qt.AlignmentFlag.AlignCenter, "✕")

        # Item pills
        pill_font = QFont("Segoe UI", max(7, int(round(8 * self._zoom))))
        painter.setFont(pill_font)
        for it, pr in item_pairs:
            val = str(it.get("value", ""))
            self._slicer_item_rects[(sid, val)] = pr
            is_sel = bool(it.get("selected", True))
            has_data = bool(it.get("has_data", True))
            if is_sel and has_data:
                bg = QColor("#4472C4")
                fg = QColor("#FFFFFF")
                bdr = QColor("#2F5597")
            elif is_sel:
                bg = QColor("#D9E1F2")
                fg = QColor("#4B5563")
                bdr = QColor("#93A9C8")
            else:
                bg = QColor("#F3F4F6")
                fg = QColor("#6B7280")
                bdr = QColor("#D1D5DB")
            painter.setBrush(bg)
            painter.setPen(QPen(bdr, 1.0))
            painter.drawRoundedRect(pr, 3.0, 3.0)
            painter.setPen(fg)
            painter.drawText(
                pr.adjusted(4.0, 0.0, -4.0, 0.0),
                Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
                val,
            )

        painter.restore()

    def _paint_selection_handles(self, painter: QPainter, rect: QRectF) -> None:
        painter.save()
        painter.setPen(QPen(QColor("#4338CA"), 1.5, Qt.PenStyle.DashLine))
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.drawRect(rect)
        painter.setPen(QPen(QColor("#4338CA"), 1.0))
        painter.setBrush(QColor("#FFFFFF"))
        for hr in self._handles_for_rect(rect).values():
            painter.drawRect(hr)
        painter.restore()

    def _paint_floating_layer(
        self, painter: QPainter, rh_w: int, ch_h: int, vp: QRect
    ) -> None:
        clip = QRectF(
            float(rh_w),
            float(ch_h),
            max(1.0, float(vp.width() - rh_w)),
            max(1.0, float(vp.height() - ch_h)),
        )
        drawings = sorted(
            self._bridge.list_drawings(
                default_col_px=DEFAULT_COL_WIDTH, default_row_px=DEFAULT_ROW_HEIGHT
            ),
            key=lambda d: int(d.get("z_order", 0)),
        )
        slicers = self._bridge.list_pivot_slicers(
            self._bridge.active_sheet(),
            default_col_px=DEFAULT_COL_WIDTH,
            default_row_px=DEFAULT_ROW_HEIGHT,
        )
        timelines = self._bridge.list_pivot_timelines(
            self._bridge.active_sheet(),
            default_col_px=DEFAULT_COL_WIDTH,
            default_row_px=DEFAULT_ROW_HEIGHT,
        )
        self._chart_hit_targets.clear()
        self._slicer_item_rects.clear()
        self._slicer_clear_rects.clear()
        if not drawings and not slicers and not timelines:
            return

        painter.save()
        painter.setClipRect(clip)

        geom = self._float_scroll_geometry()
        for drw in drawings:
            if drw.get("hidden"):
                continue
            did = int(drw["id"])
            rect, obj_clip = self._float_screen_rect_and_clip(
                drw, self._effective_drawing_sheet_rect(drw), geom=geom
            )
            eff_clip = clip.intersected(obj_clip)
            if eff_clip.isEmpty() or not rect.adjusted(-60.0, -60.0, 60.0, 60.0).intersects(eff_clip):
                continue
            is_sel = self._selected_drawing_id == did
            kind = str(drw.get("kind", ""))
            painter.save()
            painter.setClipRect(eff_clip)
            if kind == "chart" and drw.get("chart_id") is not None:
                from hms_excel.ui.charts.chart_renderer import paint_chart

                cid = int(drw["chart_id"])
                try:
                    snap = self._bridge.evaluate_chart_snapshot(cid)
                    hov = (
                        self._hovered_chart_target[1]
                        if self._hovered_chart_target is not None
                        and self._hovered_chart_target[0] == cid
                        else None
                    )
                    self._chart_hit_targets[cid] = paint_chart(
                        painter, rect, snap, hovered_target=hov, selected=is_sel
                    )
                except Exception:
                    pass
            elif kind == "picture":
                self._paint_picture_drawing(painter, self.object_drag.shown(drw), rect)
            elif kind == "form_control":
                self._paint_form_control(painter, drw, rect)
            else:
                self._paint_shape_or_textbox(painter, self.object_drag.shown(drw), rect)

            if is_sel:
                self.object_drag.paint_handles(painter, drw, rect, QColor("#4338CA"))
            painter.restore()

        self.object_drag.paint(painter, clip)

        for sl in slicers:
            sid = int(sl["id"])
            rect, obj_clip = self._float_screen_rect_and_clip(
                sl, self._effective_slicer_sheet_rect(sl), geom=geom
            )
            eff_clip = clip.intersected(obj_clip)
            if eff_clip.isEmpty() or not rect.intersects(eff_clip):
                continue
            is_sel = self._selected_slicer_id == sid
            painter.save()
            painter.setClipRect(eff_clip)
            self._paint_slicer_card(painter, sl, rect, selected=is_sel)
            if is_sel:
                self._paint_selection_handles(painter, rect)
            painter.restore()

        for tl in timelines:
            tid = int(tl["id"])
            rect, obj_clip = self._float_screen_rect_and_clip(
                tl, self._effective_timeline_sheet_rect(tl), geom=geom
            )
            eff_clip = clip.intersected(obj_clip)
            if eff_clip.isEmpty() or not rect.intersects(eff_clip):
                continue
            is_sel = self._selected_timeline_id == tid
            painter.save()
            painter.setClipRect(eff_clip)
            self._paint_timeline_card(painter, tl, rect, selected=is_sel)
            if is_sel:
                self._paint_selection_handles(painter, rect)
            painter.restore()

        painter.restore()

    @staticmethod
    def build_smooth_ink_path(screen_points: list[QPointF] | tuple[QPointF, ...]) -> QPainterPath:
        """Build a quadratic Bézier midpoint-smoothed ``QPainterPath`` from stroke samples."""
        return build_smooth_ink_path(screen_points)

    @staticmethod
    def classify_ink_stroke(
        points: list[Any] | tuple[Any, ...],
    ) -> dict[str, Any] | None:
        """Classify an ink polyline into an OOXML shape preset (ellipse, rect, rightArrow, line)."""
        if len(points) < 2:
            return None
        pts = [(float(p[0]), float(p[1])) for p in points]
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        min_x, max_x = min(xs), max(xs)
        min_y, max_y = min(ys), max(ys)
        w = max_x - min_x
        h = max_y - min_y
        diag = math.hypot(w, h)
        if diag < 14.0:
            return None

        path_len = sum(
            math.hypot(pts[i + 1][0] - pts[i][0], pts[i + 1][1] - pts[i][1])
            for i in range(len(pts) - 1)
        )
        close_dist = math.hypot(pts[-1][0] - pts[0][0], pts[-1][1] - pts[0][1])

        # 1. Closed loop -> ellipse vs rect
        if (
            len(pts) >= 5
            and min(w, h) >= 12.0
            and close_dist <= max(26.0, 0.35 * max(w, h))
            and path_len >= 1.35 * (w + h)
        ):
            cx = 0.5 * (min_x + max_x)
            cy = 0.5 * (min_y + max_y)
            rx = max(0.5 * w, 1.0)
            ry = max(0.5 * h, 1.0)
            ellipse_err = sum(
                abs(math.hypot((x - cx) / rx, (y - cy) / ry) - 1.0) for x, y in pts
            ) / len(pts)
            edge_err = sum(
                min(abs(abs(x - cx) / rx - 1.0), abs(abs(y - cy) / ry - 1.0)) for x, y in pts
            ) / len(pts)
            preset = "ellipse" if ellipse_err <= edge_err else "rect"
            return {"preset": preset, "x": min_x, "y": min_y, "width": w, "height": h}

        # 2. Open stroke with backward arrowhead barb near the tip -> rightArrow
        if len(pts) >= 4:
            tip_idx = max(
                range(1, len(pts) - 1),
                key=lambda idx: math.hypot(pts[idx][0] - pts[0][0], pts[idx][1] - pts[0][1]),
            )
            vx = pts[tip_idx][0] - pts[0][0]
            vy = pts[tip_idx][1] - pts[0][1]
            shaft_len = math.hypot(vx, vy)
            if shaft_len >= 18.0:
                ux, uy = vx / shaft_len, vy / shaft_len
                max_shaft_perp = max(
                    abs((px - pts[0][0]) * uy - (py - pts[0][1]) * ux)
                    for px, py in pts[: tip_idx + 1]
                )
                rx = pts[-1][0] - pts[tip_idx][0]
                ry = pts[-1][1] - pts[tip_idx][1]
                tail_dist = math.hypot(rx, ry)
                backward_dot = (rx * ux + ry * uy) / tail_dist if tail_dist > 1e-6 else 0.0
                if (
                    max_shaft_perp <= max(10.0, 0.2 * shaft_len)
                    and 0.1 * shaft_len <= tail_dist <= 0.65 * shaft_len
                    and backward_dot < -0.2
                ):
                    return {
                        "preset": "rightArrow",
                        "x": min_x,
                        "y": min_y,
                        "width": max(w, 28.0),
                        "height": max(h, 18.0),
                    }

        # 3. Straight open stroke -> line
        if close_dist >= 16.0:
            dx = pts[-1][0] - pts[0][0]
            dy = pts[-1][1] - pts[0][1]
            ux, uy = dx / close_dist, dy / close_dist
            max_perp = max(
                abs((x - pts[0][0]) * uy - (y - pts[0][1]) * ux) for x, y in pts
            )
            if max_perp <= max(10.0, 0.18 * close_dist):
                return {
                    "preset": "line",
                    "x": min_x,
                    "y": min_y,
                    "width": max(w, 4.0),
                    "height": max(h, 4.0),
                }
        return None

    def set_ink_tool(
        self,
        mode: str,
        *,
        color_rgb: int | None = None,
        width_px: float | None = None,
        opacity: float | None = None,
    ) -> None:
        """Activate 'pen', 'highlighter', 'eraser', or disable with 'off'."""
        norm = str(mode).strip().lower()
        if norm not in ("off", "pen", "highlighter", "eraser"):
            raise ValueError(f"Unknown ink tool mode: {mode!r}")
        self._ink_tool_mode = norm
        if norm in ("pen", "highlighter"):
            def_col, def_w, def_op = self._ink_tool_styles[norm]
            eff_col = def_col if color_rgb is None else int(color_rgb) & 0xFFFFFF
            eff_w = def_w if width_px is None else float(width_px)
            eff_op = def_op if opacity is None else float(opacity)
            self._ink_color_rgb = eff_col
            self._ink_width_px = eff_w
            self._ink_opacity = eff_op
            self._ink_tool_styles[norm] = (eff_col, eff_w, eff_op)
        if norm == "off":
            self.setCursor(Qt.CursorShape.ArrowCursor)
        else:
            self.setCursor(Qt.CursorShape.CrossCursor)
        self.update()

    def set_ink_color(self, color_rgb: int, *, mode: str | None = None) -> None:
        """Set stroke color for Pen or Highlighter and ensure the drawing tool is active."""
        target = mode or (
            self._ink_tool_mode if self._ink_tool_mode in ("pen", "highlighter") else "pen"
        )
        _col, w, op = self._ink_tool_styles[target]
        self.set_ink_tool(target, color_rgb=int(color_rgb) & 0xFFFFFF, width_px=w, opacity=op)

    def set_ink_width(self, width_px: float, *, mode: str | None = None) -> None:
        """Set stroke width for Pen or Highlighter and ensure the drawing tool is active."""
        target = mode or (
            self._ink_tool_mode if self._ink_tool_mode in ("pen", "highlighter") else "pen"
        )
        col, _w, op = self._ink_tool_styles[target]
        self.set_ink_tool(target, color_rgb=col, width_px=max(0.5, float(width_px)), opacity=op)

    def ink_style(self, mode: str | None = None) -> tuple[int, float, float]:
        """Return ``(color_rgb, width_px, opacity)`` for the given or active ink mode."""
        target = mode or (
            self._ink_tool_mode if self._ink_tool_mode in ("pen", "highlighter") else "pen"
        )
        return self._ink_tool_styles[target]

    def ink_tool_mode(self) -> str:
        return self._ink_tool_mode

    def convert_ink_to_shapes(self, *, sheet: str | None = None) -> int:
        """Convert recognized geometric ink strokes on ``sheet`` into native vector shapes (undoable)."""
        target_sheet = sheet or self._bridge.active_sheet()
        strokes = self._bridge.list_ink_strokes(sheet=target_sheet)
        matches: list[tuple[dict[str, Any], dict[str, Any]]] = []
        for st in strokes:
            shape_spec = self.classify_ink_stroke(st.get("points") or [])
            if shape_spec is not None:
                matches.append((st, shape_spec))
        if not matches:
            return 0
        with self._bridge.undo_group("Ink to Shape"):
            for st, spec in matches:
                col_rgb = int(st.get("color_rgb", 0x2F5597)) & 0xFFFFFF
                line_w = max(1.0, min(6.0, float(st.get("width_px", 2.0))))
                self._bridge.add_shape(
                    preset=spec["preset"],
                    x=spec["x"],
                    y=spec["y"],
                    width=spec["width"],
                    height=spec["height"],
                    style={
                        "line_rgb": col_rgb,
                        "line_width_pt": line_w,
                        "fill_rgb": None,
                    },
                    sheet=target_sheet,
                )
                self._bridge.remove_ink_stroke(int(st["id"]), sheet=target_sheet)
        self.update()
        return len(matches)

    def set_remote_peers(self, peers: list[dict[str, Any]]) -> None:
        self._remote_peers = [dict(p) for p in peers]
        self.update()

    def _screen_to_sheet_point(self, pos: QPointF) -> tuple[float, float]:
        fr, fc, freeze_x, freeze_y, scroll_dx, scroll_dy = self._float_scroll_geometry()
        rh_w = self._row_header_width()
        ch_h = self._col_header_height()
        grid_left, grid_right, _ = self._grid_bounds(self._viewport_rect(), rh_w, ch_h)
        z = max(0.1, self._zoom)
        lx = ((grid_right - pos.x()) if self._right_to_left else (pos.x() - grid_left)) / z
        ly = (pos.y() - float(ch_h)) / z
        ox_eff = 0.0 if (fc > 0 and lx < freeze_x) else scroll_dx
        oy_eff = 0.0 if (fr > 0 and ly < freeze_y) else scroll_dy
        return (ox_eff + lx, oy_eff + ly)

    def _sheet_to_screen_point(
        self,
        sx: float,
        sy: float,
        ox: float,
        oy: float,
        rh_w: float,
        ch_h: float,
        *,
        grid_left: float | None = None,
        grid_right: float | None = None,
    ) -> QPointF:
        z = max(0.1, self._zoom)
        if grid_left is None or grid_right is None:
            grid_left, grid_right, _ = self._grid_bounds(
                self._viewport_rect(), int(rh_w), int(ch_h)
            )
        px = (grid_right - (sx - ox) * z) if self._right_to_left else (grid_left + (sx - ox) * z)
        return QPointF(px, ch_h + (sy - oy) * z)

    def _erase_ink_at_sheet_point(self, sx: float, sy: float) -> bool:
        tol_sq = (10.0 / max(0.25, self._zoom)) ** 2
        strokes = self._bridge.list_ink_strokes()
        for st in reversed(strokes):
            pts = st.get("points") or []
            for idx in range(len(pts)):
                x0, y0 = float(pts[idx][0]), float(pts[idx][1])
                x1, y1 = (float(pts[idx + 1][0]), float(pts[idx + 1][1])) if idx + 1 < len(pts) else (x0, y0)
                dx, dy = x1 - x0, y1 - y0
                len_sq = dx * dx + dy * dy
                t = max(0.0, min(1.0, ((sx - x0) * dx + (sy - y0) * dy) / len_sq)) if len_sq > 1e-6 else 0.0
                px, py = x0 + t * dx, y0 + t * dy
                if (sx - px) ** 2 + (sy - py) ** 2 <= tol_sq:
                    return self._bridge.remove_ink_stroke(int(st["id"]))
        return False

    def _paint_ink_overlay(self, painter: QPainter, rh_w: int, ch_h: int, vp: QRect) -> None:
        strokes = self._bridge.list_ink_strokes()
        if not strokes and not self._active_ink_points:
            return
        fr, fc, freeze_x, freeze_y, scroll_dx, scroll_dy = self._float_scroll_geometry()
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        z = max(0.1, self._zoom)
        all_strokes = list(strokes)
        if self._active_ink_points:
            all_strokes.append(
                {
                    "color_rgb": self._ink_color_rgb,
                    "width_px": self._ink_width_px,
                    "opacity": self._ink_opacity,
                    "points": self._active_ink_points,
                }
            )
        for st in all_strokes:
            pts = st.get("points") or []
            if len(pts) < 2:
                continue
            sx0, sy0 = float(pts[0][0]), float(pts[0][1])
            frozen_col = fc > 0 and sx0 < (freeze_x - 1e-6)
            frozen_row = fr > 0 and sy0 < (freeze_y - 1e-6)
            ox_eff = 0.0 if frozen_col else scroll_dx
            oy_eff = 0.0 if frozen_row else scroll_dy
            grid_left, grid_right, _ = self._grid_bounds(vp, rh_w, ch_h)
            if self._right_to_left:
                clip_right = grid_right if frozen_col else (grid_right - freeze_x * z)
                clip_left = grid_left
            else:
                clip_left = grid_left if frozen_col else (grid_left + freeze_x * z)
                clip_right = grid_right
            clip_top = float(ch_h) if frozen_row else (float(ch_h) + freeze_y * z)
            clip_rect = QRectF(
                clip_left,
                clip_top,
                max(0.0, clip_right - clip_left),
                max(0.0, float(vp.height()) - clip_top),
            )
            col = _rgb_qcolor(int(st.get("color_rgb", 0)))
            col.setAlphaF(max(0.05, min(1.0, float(st.get("opacity", 1.0)))))
            pen = QPen(col, max(1.0, float(st.get("width_px", 2.5)) * z))
            pen.setCapStyle(Qt.PenCapStyle.RoundCap)
            pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
            painter.save()
            painter.setClipRect(clip_rect)
            painter.setPen(pen)
            screen_pts = [
                self._sheet_to_screen_point(
                    float(x),
                    float(y),
                    ox_eff,
                    oy_eff,
                    float(rh_w),
                    float(ch_h),
                    grid_left=grid_left,
                    grid_right=grid_right,
                )
                for x, y in pts
            ]
            path = self.build_smooth_ink_path(screen_pts)
            painter.drawPath(path)
            painter.restore()
        painter.restore()

    def _paint_remote_peers(
        self,
        painter: QPainter,
        all_rows: list[tuple[int, float, float]],
        all_cols: list[tuple[int, float, float]],
        rh_w: int,
        ch_h: int,
        vp: QRect,
    ) -> None:
        if not self._remote_peers:
            return
        active_sheet = self._bridge.active_sheet().lower()
        grid_left, grid_right, _ = self._grid_bounds(vp, rh_w, ch_h)
        clip = QRectF(
            grid_left,
            float(ch_h),
            max(1.0, grid_right - grid_left),
            max(1.0, float(vp.height() - ch_h)),
        )
        painter.save()
        painter.setClipRect(clip)
        for peer in self._remote_peers:
            if str(peer.get("sheet", "")).lower() != active_sheet:
                continue
            raw_r0 = int(peer.get("r0", 0))
            raw_c0 = int(peer.get("c0", 0))
            raw_r1 = int(peer.get("r1", raw_r0))
            raw_c1 = int(peer.get("c1", raw_c0))
            r0, r1 = min(raw_r0, raw_r1), max(raw_r0, raw_r1)
            c0, c1 = min(raw_c0, raw_c1), max(raw_c0, raw_c1)
            vis_rows = [(ry, rh) for r, ry, rh in all_rows if r0 <= r <= r1]
            vis_cols = [(cx, cw) for c, cx, cw in all_cols if c0 <= c <= c1]
            if not vis_rows or not vis_cols:
                continue
            y0 = min(ry for ry, _ in vis_rows)
            y1 = max(ry + rh for ry, rh in vis_rows)
            x0 = min(cx for cx, _ in vis_cols)
            x1 = max(cx + cw for cx, cw in vis_cols)
            rect = QRectF(x0, y0, max(1.0, x1 - x0), max(1.0, y1 - y0))
            col = QColor(str(peer.get("color") or "#0F6CBD"))
            fill = QColor(col)
            fill.setAlpha(28)
            painter.setPen(QPen(col, 2.0))
            painter.setBrush(fill)
            painter.drawRect(rect)
            name = str(peer.get("display_name") or "Peer")
            badge_w = min(110.0, max(32.0, len(name) * 6.5 + 10.0))
            badge_x = min(max(clip.left(), x0), max(clip.left(), clip.right() - badge_w))
            badge_y = max(float(ch_h), y0 - 15.0)
            badge = QRectF(badge_x, badge_y, badge_w, 15.0)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(col)
            painter.drawRect(badge)
            painter.setPen(QColor("#FFFFFF"))
            painter.setFont(QFont(UI_FONT_FAMILY, 8, QFont.Weight.DemiBold))
            painter.drawText(badge.adjusted(3.0, 0.0, -3.0, 0.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, name)
        painter.restore()

    def _paint_comment_callouts(
        self,
        painter: QPainter,
        all_rows: list[tuple[int, float, float]],
        all_cols: list[tuple[int, float, float]],
        vp: QRect,
    ) -> None:
        comments = self._bridge.list_comments()
        if not comments:
            return
        targets: list[dict[str, Any]] = []
        if self._show_all_comments:
            targets = comments
        elif self._hovered_comment_cell is not None:
            hr, hc = self._hovered_comment_cell
            for cm in comments:
                if int(cm["row"]) == hr and int(cm["col"]) == hc:
                    targets = [cm]
                    break
        if not targets:
            return

        row_map = {r: (y, h) for r, y, h in all_rows}
        col_map = {c: (x, w) for c, x, w in all_cols}
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        for cm in targets:
            r, c = int(cm["row"]), int(cm["col"])
            if r not in row_map or c not in col_map:
                continue
            ry, _rh = row_map[r]
            cx, cw = col_map[c]
            anchor = QPointF(cx + cw, ry)
            box_w, box_h = 170.0, 56.0
            bx = min(float(vp.width()) - box_w - 8.0, anchor.x() + 14.0)
            by = max(float(self._col_header_height()) + 4.0, anchor.y() - 6.0)
            box = QRectF(bx, by, box_w, box_h)

            painter.setPen(QPen(QColor("#B45309"), 1.0, Qt.PenStyle.DashLine))
            painter.drawLine(anchor, QPointF(box.left(), box.top() + 8.0))
            painter.setBrush(QColor("#FFFDE7"))
            painter.setPen(QPen(QColor("#B45309"), 1.0))
            painter.drawRoundedRect(box, 3.0, 3.0)

            auth = str(cm.get("author") or "User")
            txt = str(cm.get("text") or "")
            painter.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
            painter.setPen(QColor("#78350F"))
            painter.drawText(
                QRectF(box.left() + 6.0, box.top() + 4.0, box.width() - 12.0, 14.0),
                Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
                f"{auth}:",
            )
            painter.setFont(QFont("Segoe UI", 8))
            painter.setPen(QColor("#1F2937"))
            painter.drawText(
                QRectF(box.left() + 6.0, box.top() + 18.0, box.width() - 12.0, box.height() - 22.0),
                Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop | Qt.TextFlag.TextWordWrap,
                txt,
            )
        painter.restore()

    def _hit_test_drawings(self, pos: QPointF) -> dict[str, Any] | None:
        geom = self._float_scroll_geometry()
        drawings = sorted(
            self._bridge.list_drawings(
                default_col_px=DEFAULT_COL_WIDTH, default_row_px=DEFAULT_ROW_HEIGHT
            ),
            key=lambda d: int(d.get("z_order", 0)),
        )
        for drw in reversed(drawings):
            if drw.get("hidden"):
                continue
            r, clip_r = self._float_screen_rect_and_clip(
                drw, self._effective_drawing_sheet_rect(drw), geom=geom
            )
            if clip_r.contains(pos) and self.object_drag.hit(drw, r, pos):
                return drw
        return None

    def _hit_test_slicers(self, pos: QPointF) -> dict[str, Any] | None:
        geom = self._float_scroll_geometry()
        slicers = self._bridge.list_pivot_slicers(
            self._bridge.active_sheet(),
            default_col_px=DEFAULT_COL_WIDTH,
            default_row_px=DEFAULT_ROW_HEIGHT,
        )
        for sl in reversed(slicers):
            r, clip_r = self._float_screen_rect_and_clip(
                sl, self._effective_slicer_sheet_rect(sl), geom=geom
            )
            if clip_r.contains(pos) and r.contains(pos):
                return sl
        return None

    def _hit_test_timelines(self, pos: QPointF) -> dict[str, Any] | None:
        geom = self._float_scroll_geometry()
        timelines = self._bridge.list_pivot_timelines(
            self._bridge.active_sheet(),
            default_col_px=DEFAULT_COL_WIDTH,
            default_row_px=DEFAULT_ROW_HEIGHT,
        )
        for tl in reversed(timelines):
            r, clip_r = self._float_screen_rect_and_clip(
                tl, self._effective_timeline_sheet_rect(tl), geom=geom
            )
            if clip_r.contains(pos) and r.contains(pos):
                return tl
        return None

    def draw_shape(self, preset: str) -> None:
        """The next drag on the sheet draws ``preset``; Escape gives it up."""
        self.object_drag.pending = preset
        self.setCursor(Qt.CursorShape.CrossCursor)
        self.setFocus()

    def _sheet_point(self, pos: QPointF) -> tuple[float, float]:
        """The point of the sheet, in pixels at 100 %, under a point of the window."""
        fr, fc, freeze_x, freeze_y, scroll_dx, scroll_dy = self._float_scroll_geometry()
        left, right, _ = self._grid_bounds(self._viewport_rect(), int(self._row_header_width()), int(self._col_header_height()))
        x = (right - pos.x() if self._right_to_left else pos.x() - left) / self._zoom
        y = (pos.y() - self._col_header_height()) / self._zoom
        return x + (scroll_dx if not fc or x >= freeze_x else 0.0), y + (scroll_dy if not fr or y >= freeze_y else 0.0)

    def _copied_object(self) -> dict[str, Any] | None:
        """The shape or picture on the clipboard, if it was copied here."""
        clipboard = QApplication.clipboard()
        data = clipboard.mimeData() if clipboard is not None else None
        if _COPIED_OBJECT is None or data is None or not data.hasFormat(_OBJECT_FORMAT):
            return None
        return _COPIED_OBJECT if bytes(data.data(_OBJECT_FORMAT).data()).decode() == _COPIED_OBJECT["key"] else None

    def copy_object(self, *, cut: bool = False) -> bool:
        """Copies the selected shape or picture; other programs get it as a picture."""
        global _COPIED_OBJECT
        drw = self.selected_drawing()
        if drw is None or drw.get("kind") not in ("shape", "picture") or drw.get("camera_range"):
            return False
        look = _object_picture(self, drw)
        ids = {int(m) for m in (drw.get("source_media") or {}).values()} | ({int(drw["media_id"])} if drw.get("media_id") is not None else set())
        _COPIED_OBJECT = {
            "key": uuid.uuid4().hex,
            "bridge": weakref.ref(self._bridge),
            "sheet": self._bridge.active_sheet(),
            "drawing": dict(drw),
            "media": self._bridge.get_media_bytes(ids.pop()) if len(ids) == 1 else None,
            "many": len(ids) > 1,
            "look": look,
        }
        data = QMimeData()
        data.setImageData(look)
        data.setData(_OBJECT_FORMAT, _COPIED_OBJECT["key"].encode())
        clipboard = QApplication.clipboard()
        if clipboard is not None:
            clipboard.setMimeData(data)
        self._clipboard_marquee = None
        if cut:
            self._delete_selected_float()
        self.update()
        return True

    def paste_object(self) -> bool:
        """Puts the copied object, or a picture of another program, at the active cell."""
        held = self._copied_object()
        bridge = self._bridge
        row, col = bridge.active_cell()
        x, y = bridge.sheet_scroll_offset(col, row)
        if held is None:
            clipboard = QApplication.clipboard()
            data = clipboard.mimeData() if clipboard is not None else None
            image = clipboard.image() if data is not None and data.hasImage() and not data.hasText() else None
            if image is None or image.isNull():
                return False
            return self._run_bridge_edit(
                lambda: self.select_drawing(
                    int(bridge.add_picture(_png_of(image), x=x, y=y, width=float(image.width()), height=float(image.height()))["id"])
                )
            )
        drw = held["drawing"]
        _x, _y, w, h = drw["rect"]

        def put() -> None:
            source = held["bridge"]()
            if source is bridge and any(int(d["id"]) == int(drw["id"]) for d in bridge.list_drawings(held["sheet"])):
                made = bridge.copy_drawing(
                    int(drw["id"]), sheet=held["sheet"], to_sheet=bridge.active_sheet(), dx=x - _x, dy=y - _y
                )
            else:
                with bridge.undo_group("Paste"):
                    xml = xml_of(drw)
                    if held["media"] is not None and not held["many"]:
                        made = bridge.add_picture(held["media"], x=x, y=y, width=w, height=h, rotation_deg=float(drw.get("rotation_deg") or 0.0))
                        xml = re.sub(r'(r:(?:embed|link)=")[^"]+"', r'\1rId1"', xml) if xml and drw["kind"] == "picture" else None
                    elif held["many"]:
                        made = bridge.add_picture(_png_of(held["look"]), x=x, y=y, width=w, height=h)
                        xml = None
                    else:
                        made = bridge.add_shape(
                            preset=str(drw.get("preset") or "rect"), text=str(drw.get("text") or ""), x=x, y=y, width=w, height=h,
                            rotation_deg=float(drw.get("rotation_deg") or 0.0), style=drw.get("style"),
                        )
                    if xml:
                        made = bridge.update_drawing(int(made["id"]), source_xml=xml)
            self.select_drawing(int(made["id"]))

        return self._run_bridge_edit(put)

    def _object_key(self, key: int, ctrl: bool, shift: bool, alt: bool) -> bool:
        """Keys for a selected shape or picture: arrows move, with Shift size and with Alt turn it."""
        drw = self.selected_drawing()
        if drw is None or drw.get("kind") not in ("shape", "picture", "textbox", "chart"):
            return False
        did = int(drw["id"])
        if ctrl and not alt and not shift and key == Qt.Key.Key_D:
            return self._run_bridge_edit(
                lambda: self.select_drawing(int(self._bridge.copy_drawing(did, dx=16.0, dy=16.0)["id"]))
            )
        ways = {Qt.Key.Key_Left: (-1, 0), Qt.Key.Key_Right: (1, 0), Qt.Key.Key_Up: (0, -1), Qt.Key.Key_Down: (0, 1)}
        if key not in ways:
            return False
        dx, dy = ways[key]  # type: ignore[index]
        x, y, w, h = drw["rect"]
        if alt:
            if not dx or drw.get("kind") == "chart":
                return False
            changes: dict[str, Any] = {"rotation_deg": (float(drw.get("rotation_deg") or 0.0) + dx * 15.0) % 360.0}
        elif shift:
            grow = 0.01 if ctrl else 0.1
            changes = {"x": x, "y": y, "width": max(1.0, w * (1 + dx * grow)), "height": max(1.0, h * (1 - dy * grow))}
        else:
            step = 1.0 if ctrl else 5.0
            changes = {"x": max(0.0, x + dx * step), "y": max(0.0, y + dy * step), "width": w, "height": h}

        def write() -> None:
            with self._bridge.undo_group("Object"):
                self._bridge.update_drawing(did, **changes)
                follow(self._bridge, [did])

        return self._run_bridge_edit(write)

    def _handle_float_mouse_press(self, pos: QPointF, ctrl: bool) -> bool:
        if self.object_drag.pending is not None:
            self._clear_float_selection()
            at = self._sheet_point(pos)
            self.object_drag.draw(at)
            self._drag_mode = "float_resize"
            self._float_drag_kind = "drawing"
            self._float_drag_id = -1
            self._float_drag_handle = self.object_drag.handle
            self._float_drag_origin_pos = pos
            self._float_drag_start_rect = self._float_drag_preview_rect = self.object_drag.start
            return True
        # 1. Resize handles on active selection take highest priority
        handles = self.selected_drawing_handles()
        for h_key, h_rect in handles.items():
            if h_rect.adjusted(-2.0, -2.0, 2.0, 2.0).contains(pos):
                self._drag_mode = "float_resize"
                self._float_drag_handle = h_key
                self._float_drag_origin_pos = pos
                if self._selected_drawing_id is not None:
                    d = self.selected_drawing()
                    if d is not None:
                        self._float_drag_kind = "drawing"
                        self._float_drag_id = int(d["id"])
                        sr = self._effective_drawing_sheet_rect(d)
                        self._float_drag_start_rect = sr
                        self._float_drag_preview_rect = sr
                        self._begin_object_drag(d, h_key, sr)
                        return True
                elif self._selected_slicer_id is not None:
                    sl = self._find_active_pivot_ctrl(
                        self._bridge.list_pivot_slicers, self._selected_slicer_id
                    )
                    if sl is not None:
                        self._float_drag_kind = "slicer"
                        self._float_drag_id = int(sl["id"])
                        sr = self._effective_slicer_sheet_rect(sl)
                        self._float_drag_start_rect = sr
                        self._float_drag_preview_rect = sr
                        return True
                elif self._selected_timeline_id is not None:
                    tl = self._find_active_pivot_ctrl(
                        self._bridge.list_pivot_timelines, self._selected_timeline_id
                    )
                    if tl is not None:
                        self._float_drag_kind = "timeline"
                        self._float_drag_id = int(tl["id"])
                        sr = self._effective_timeline_sheet_rect(tl)
                        self._float_drag_start_rect = sr
                        self._float_drag_preview_rect = sr
                        return True

        # 2. Interactive Timeline cards (granularity pills, clear button, period buckets)
        timeline = self._hit_test_timelines(pos)
        if timeline is not None:
            tid = int(timeline["id"])
            self.select_timeline(tid)
            card_rect, _ = self._float_screen_rect_and_clip(
                timeline, self._effective_timeline_sheet_rect(timeline)
            )
            layout = self._timeline_layout_rects(timeline, card_rect)
            if layout["clear_rect"].contains(pos):
                self._run_bridge_edit(lambda: self._bridge.clear_timeline_filter(tid))
                return True
            for g_key, _, gr in layout["gran_rects"]:
                if gr.contains(pos):
                    self._run_bridge_edit(
                        lambda gk=g_key, tl=timeline: self._bridge.set_timeline_selection(
                            tid,
                            start_date=tl.get("start_date"),
                            end_date=tl.get("end_date"),
                            granularity=gk,
                        )
                    )
                    return True
            prev_rect = layout.get("prev_rect")
            next_rect = layout.get("next_rect")
            if prev_rect is not None and prev_rect.contains(pos):
                step = max(1, int(layout.get("vis_count", 2)) // 2)
                self._timeline_scroll_offsets[tid] = max(0, int(layout.get("scroll_offset", 0)) - step)
                self.update()
                return True
            if next_rect is not None and next_rect.contains(pos):
                step = max(1, int(layout.get("vis_count", 2)) // 2)
                max_off = max(0, int(layout.get("total_buckets", 0)) - int(layout.get("vis_count", 1)))
                self._timeline_scroll_offsets[tid] = min(max_off, int(layout.get("scroll_offset", 0)) + step)
                self.update()
                return True
            bucket_rects = layout["bucket_rects"]
            for idx, _, br in bucket_rects:
                if br.contains(pos):
                    self._drag_mode = "timeline_drag_select"
                    self._timeline_drag_select = {
                        "timeline_id": tid,
                        "anchor_idx": idx,
                        "cur_idx": idx,
                        "rects": bucket_rects,
                    }
                    self.update()
                    return True
            self._drag_mode = "float_move"
            self._float_drag_kind = "timeline"
            self._float_drag_id = tid
            self._float_drag_handle = "move"
            self._float_drag_origin_pos = pos
            sr = self._effective_timeline_sheet_rect(timeline)
            self._float_drag_start_rect = sr
            self._float_drag_preview_rect = sr
            return True

        # 2. Interactive Slicer cards & item pills
        slicer = self._hit_test_slicers(pos)
        if slicer is not None:
            sid = int(slicer["id"])
            self.select_slicer(sid)
            card_rect, _ = self._float_screen_rect_and_clip(
                slicer, self._effective_slicer_sheet_rect(slicer)
            )
            clear_rect, item_pairs = self._slicer_item_rects_for(slicer, card_rect)
            if clear_rect.contains(pos):
                self._run_bridge_edit(lambda: self._bridge.clear_slicer_filter(sid))
                return True
            for it, pr in item_pairs:
                if pr.contains(pos):
                    self._run_bridge_edit(
                        lambda item=it: self._bridge.toggle_slicer_selection(
                            sid, str(item.get("value", "")), multi_select=ctrl
                        )
                    )
                    return True
            self._drag_mode = "float_move"
            self._float_drag_kind = "slicer"
            self._float_drag_id = sid
            self._float_drag_handle = "move"
            self._float_drag_origin_pos = pos
            sr = self._effective_slicer_sheet_rect(slicer)
            self._float_drag_start_rect = sr
            self._float_drag_preview_rect = sr
            return True

        # 3. Drawings (Form Controls, Shapes, TextBoxes, Pictures, Charts)
        drw = self._hit_test_drawings(pos)
        if drw is not None:
            did = int(drw["id"])
            self.select_drawing(did)
            if drw.get("kind") == "form_control" and not ctrl:
                ck = str(drw.get("control_kind") or "")
                ctrl_rect, _ = self._float_screen_rect_and_clip(
                    drw, self._effective_drawing_sheet_rect(drw)
                )
                delta = 1
                selected_index: int | None = None
                if ck == "spin_button":
                    delta = 1 if pos.y() <= ctrl_rect.center().y() else -1
                elif ck == "list_box":
                    items = self._bridge.resolve_form_control_items(drw)
                    row_h = max(14.0, 18.0 * self._zoom)
                    idx = int((pos.y() - (ctrl_rect.top() + 2.0)) // row_h) + 1
                    selected_index = max(1, min(idx, len(items))) if items else max(1, idx)
                elif ck == "combo_box":
                    menu = self.open_form_combo_popup(
                        drw, self.mapToGlobal(ctrl_rect.bottomLeft().toPoint())
                    )
                    if menu is not None:
                        return True
                try:
                    res = self._bridge.click_form_control(
                        did,
                        delta=delta,
                        selected_index=selected_index,
                        default_col_px=DEFAULT_COL_WIDTH,
                        default_row_px=DEFAULT_ROW_HEIGHT,
                    )
                    m_res = res.get("macro_result") or {}
                    if m_res.get("logs"):
                        self.status_notice.emit(" | ".join(str(x) for x in m_res["logs"]))
                except Exception as exc:  # noqa: BLE001
                    self.status_notice.emit(f"Form control action failed: {exc}")
                return True
            self._drag_mode = "float_move"
            self._float_drag_kind = "drawing"
            self._float_drag_id = did
            self._float_drag_handle = "move"
            self._float_drag_origin_pos = pos
            sr = self._effective_drawing_sheet_rect(drw)
            self._float_drag_start_rect = sr
            self._float_drag_preview_rect = sr
            self._begin_object_drag(drw, "move", sr)
            return True

        return False

    def _begin_object_drag(self, drw: dict[str, Any], handle: str, rect: tuple[float, float, float, float]) -> None:
        if self._right_to_left and handle in ("e", "w", "ne", "nw", "se", "sw"):
            handle = handle.translate(str.maketrans("ew", "we"))
        self.object_drag.begin(drw, handle, rect)

    def _move_float_drag(self, pos: QPointF, modifiers: Qt.KeyboardModifier) -> None:
        dx = (pos.x() - self._float_drag_origin_pos.x()) / max(self._zoom, 0.1)
        dy = (pos.y() - self._float_drag_origin_pos.y()) / max(self._zoom, 0.1)
        if self._right_to_left:
            dx = -dx
        drag = self.object_drag
        if drag.active:
            if max(abs(dx), abs(dy)) * self._zoom < 2.0 and drag.rect == drag.start:
                return
            self._float_drag_preview_rect = drag.move(
                dx,
                dy,
                shift=bool(modifiers & Qt.KeyboardModifier.ShiftModifier),
                ctrl=bool(modifiers & Qt.KeyboardModifier.ControlModifier),
                alt=bool(modifiers & Qt.KeyboardModifier.AltModifier),
            )
            return
        sx, sy, sw, sh = self._float_drag_start_rect
        handle = self._float_drag_handle or "move"
        if handle == "move":
            self._float_drag_preview_rect = (max(0.0, sx + dx), max(0.0, sy + dy), sw, sh)
            return
        if self._right_to_left:
            handle = handle.translate(str.maketrans("ew", "we"))
        left, top, right, bottom = sx, sy, sx + sw, sy + sh
        if "e" in handle:
            right = max(left + 24.0, right + dx)
        if "s" in handle:
            bottom = max(top + 20.0, bottom + dy)
        if "w" in handle:
            left = max(0.0, min(left + dx, right - 24.0))
        if "n" in handle:
            top = max(0.0, min(top + dy, bottom - 20.0))
        self._float_drag_preview_rect = (left, top, right - left, bottom - top)

    def _commit_float_drag(self, *, copy: bool = False) -> None:
        if self.object_drag.active:
            self._float_drag_kind = None
            self._float_drag_id = None
            self._float_drag_handle = None
            self._float_drag_preview_rect = None
            try:
                now = self.object_drag.commit(copy=copy)
                if now is not None:
                    self.select_drawing(now)
            except ValueError as exc:
                self.status_notice.emit(str(exc))
            finally:
                self.object_drag.end()
            return
        kind = self._float_drag_kind
        fid = self._float_drag_id
        start_r = self._float_drag_start_rect
        end_r = self._float_drag_preview_rect
        self._float_drag_kind = None
        self._float_drag_id = None
        self._float_drag_handle = None
        self._float_drag_preview_rect = None
        self._timeline_drag_select = None
        if kind is None or fid is None or end_r is None:
            return
        if max(abs(a - b) for a, b in zip(start_r, end_r)) <= 0.5:
            return
        x, y, w, h = end_r
        try:
            if kind == "slicer":
                self._bridge.update_pivot_slicer(
                    fid,
                    x=x,
                    y=y,
                    width=w,
                    height=h,
                    default_col_px=DEFAULT_COL_WIDTH,
                    default_row_px=DEFAULT_ROW_HEIGHT,
                )
            elif kind == "timeline":
                self._bridge.update_pivot_timeline(
                    fid,
                    x=x,
                    y=y,
                    width=w,
                    height=h,
                    default_col_px=DEFAULT_COL_WIDTH,
                    default_row_px=DEFAULT_ROW_HEIGHT,
                )
        except ValueError as exc:
            self.status_notice.emit(str(exc))

    def _clear_comment_hover(self) -> None:
        if self._hovered_comment_cell is not None:
            self._hovered_comment_cell = None
            self.update()

    def _clear_chart_hover(self) -> None:
        if self._hovered_chart_target is not None:
            self._hovered_chart_target = None
            QToolTip.hideText()
            self.update()

    def _update_float_hover(self, pos: QPointF) -> bool:
        for h_key, h_rect in self.selected_drawing_handles().items():
            if h_rect.adjusted(-2.0, -2.0, 2.0, 2.0).contains(pos):
                self._clear_comment_hover()
                self._clear_chart_hover()
                drw = self.selected_drawing()
                self.setCursor(self.object_drag.cursor(drw or {"id": -1}, h_key))
                return True

        timeline = self._hit_test_timelines(pos)
        if timeline is not None:
            self._clear_comment_hover()
            self._clear_chart_hover()
            card_rect, _ = self._float_screen_rect_and_clip(
                timeline, self._effective_timeline_sheet_rect(timeline)
            )
            layout = self._timeline_layout_rects(timeline, card_rect)
            on_btn = (
                layout["clear_rect"].contains(pos)
                or any(gr.contains(pos) for _, _, gr in layout["gran_rects"])
                or any(br.contains(pos) for _, _, br in layout["bucket_rects"])
            )
            self.setCursor(
                Qt.CursorShape.PointingHandCursor if on_btn else Qt.CursorShape.SizeAllCursor
            )
            return True

        slicer = self._hit_test_slicers(pos)
        if slicer is not None:
            self._clear_comment_hover()
            self._clear_chart_hover()
            card_rect, _ = self._float_screen_rect_and_clip(
                slicer, self._effective_slicer_sheet_rect(slicer)
            )
            clear_rect, item_pairs = self._slicer_item_rects_for(slicer, card_rect)
            if clear_rect.contains(pos) or any(pr.contains(pos) for _, pr in item_pairs):
                self.setCursor(Qt.CursorShape.PointingHandCursor)
            else:
                self.setCursor(Qt.CursorShape.SizeAllCursor)
            return True

        drw = self._hit_test_drawings(pos)
        if drw is not None:
            self._clear_comment_hover()
            if drw.get("kind") == "chart" and drw.get("chart_id") is not None:
                from hms_excel.ui.charts.chart_renderer import hit_test_chart_targets

                cid = int(drw["chart_id"])
                tgt = hit_test_chart_targets(self._chart_hit_targets.get(cid, []), pos)
                prev_id = (
                    (self._hovered_chart_target[0], self._hovered_chart_target[1].series_index, self._hovered_chart_target[1].point_index)
                    if self._hovered_chart_target is not None
                    else None
                )
                new_id = (cid, tgt.series_index, tgt.point_index) if tgt is not None else None
                if new_id != prev_id:
                    self._hovered_chart_target = (cid, tgt) if tgt is not None else None
                    if tgt is not None:
                        QToolTip.showText(self.mapToGlobal(pos.toPoint()), tgt.tooltip_text, self)
                    else:
                        QToolTip.hideText()
                    self.update()
            else:
                self._clear_chart_hover()
            if drw.get("kind") == "chart":
                self.setCursor(Qt.CursorShape.ArrowCursor)
            elif drw.get("kind") == "form_control":
                self.setCursor(Qt.CursorShape.PointingHandCursor)
            else:
                self.setCursor(Qt.CursorShape.SizeAllCursor)
            return True

        self._clear_chart_hover()

        kind, r, c = self._hit_test(pos)
        if kind == "cell":
            has_cmt = self._bridge.get_cell_comment(r, c) is not None
            new_hov = (r, c) if has_cmt else None
            if new_hov != self._hovered_comment_cell:
                self._hovered_comment_cell = new_hov
                self.update()
        else:
            self._clear_comment_hover()
        return False

    def _handle_float_double_click(self, pos: QPointF) -> bool:
        timeline = self._hit_test_timelines(pos)
        if timeline is not None:
            self.select_timeline(int(timeline["id"]))
            return True
        slicer = self._hit_test_slicers(pos)
        if slicer is not None:
            self.select_slicer(int(slicer["id"]))
            return True
        drw = self._hit_test_drawings(pos)
        if drw is None:
            return False
        self.select_drawing(int(drw["id"]))
        if drw.get("chart_id") is not None:
            self.chart_edit_requested.emit(int(drw["chart_id"]))
        elif drw.get("kind") == "form_control":
            self.form_control_edit_requested.emit(int(drw["id"]))
        else:
            self.shape_edit_requested.emit(int(drw["id"]))
        return True

    def _run_bridge_edit(self, fn: Callable[[], Any]) -> bool:
        try:
            fn()
            return True
        except ValueError as exc:
            self.status_notice.emit(str(exc))
            return False

    def _delete_selected_float(self) -> bool:
        if self._bridge.is_read_only:
            self.status_notice.emit(
                self._bridge.read_only_reason or "Tài liệu đang ở chế độ Chỉ đọc (Read-Only)."
            )
            return False
        if self._selected_drawing_id is not None:
            did = self._selected_drawing_id
            self._clear_float_selection()
            self._bridge.delete_drawing(did)
            return True
        if self._selected_slicer_id is not None:
            sid = self._selected_slicer_id
            self._clear_float_selection()
            self._bridge.delete_pivot_slicer(sid)
            return True
        if self._selected_timeline_id is not None:
            tid = self._selected_timeline_id
            self._clear_float_selection()
            self._bridge.delete_pivot_timeline(tid)
            return True
        return False
