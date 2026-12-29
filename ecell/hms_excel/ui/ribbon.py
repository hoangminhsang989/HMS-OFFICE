"""Data-driven Office16 Excel Ribbon, Quick Access Toolbar, and Title Bar."""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path
import unicodedata

from PySide6.QtCore import QEvent, QObject, QPoint, QPointF, QRectF, QSignalBlocker, QSize, QStringListModel, Qt, Signal
from PySide6.QtGui import (
    QColor,
    QFont,
    QFontMetrics,
    QIcon,
    QMouseEvent,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
    QPolygonF,
)
from PySide6.QtWidgets import (
    QButtonGroup,
    QComboBox,
    QCompleter,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMenu,
    QSizePolicy,
    QStackedWidget,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge
from hms_excel.i18n import (
    SUPPORTED_LANGUAGES,
    get_language,
    localized_cmd_label,
    localized_group_label,
    localized_number_presets,
    localized_tab_label,
    normalize_language,
    t,
    tr,
)
from hms_excel.spec_loader import (
    ExcelUiSpec,
    RibbonCommandSpec,
    RibbonGroupSpec,
    SpecLoader,
    resolve_resource_path,
)
from hms_excel.ui import theme as _ui_theme
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    EXCEL_GREEN,
    EXCEL_GREEN_DARK,
    EXCEL_GREEN_TINT,
    GRID_BG_COLOR,
    GRID_LINE_COLOR,
    HEADER_ACTIVE_BG_COLOR,
    HEADER_BG_COLOR,
    SUBTLE_TEXT_COLOR,
    ThemePalette,
    UI_FONT_FAMILY,
    UI_FONT_PT,
    arrow_qss,
    get_palette,
)
from hms_excel.ui.window_chrome import TitleBarDragController, WindowCaptionButtons

_CHECKABLE_CMD_IDS: frozenset[str] = frozenset(
    {
        "home.format_painter",
        "home.bold",
        "home.italic",
        "home.underline",
        "home.strikethrough",
        "home.align_top",
        "home.align_middle",
        "home.align_bottom",
        "home.align_left",
        "home.align_center",
        "home.align_right",
        "home.wrap_text",
        "home.merge_center",
        "layout.gridlines",
        "layout.gridlines_print",
        "layout.headings",
        "layout.headings_print",
        "layout.rtl",
        "view.gridlines",
        "view.formula_bar",
        "view.headings",
        "view.normal",
        "view.page_break_preview",
        "view.page_layout",
        "view.split",
        "formulas.show_formulas",
        "formulas.calc_options",
        "formulas.watch_window",
        "data.circle_invalid",
        "review.protect_sheet",
        "review.protect_workbook",
        "table.header_row",
        "table.total_row",
        "table.banded_rows",
        "table.first_column",
        "table.last_column",
        "review.show_comments",
        "review.track_changes",
        "review.ink_pen",
        "review.ink_highlighter",
        "review.ink_eraser",
        "chart.toggle_legend",
        "pivot.toggle_row_totals",
        "pivot.toggle_col_totals",
        "pivot.repeat_labels",
        "pivot.blank_rows",
        "developer.record_macro",
    }
)

_NUMBER_PRESETS: list[tuple[str, str]] = [
    ("General", "General"),
    ("Number", "#,##0.00"),
    ("Currency", "$#,##0.00"),
    ("Accounting", '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'),
    ("Short Date", "yyyy-mm-dd"),
    ("Time", "hh:mm:ss"),
    ("Percentage", "0.00%"),
    ("Fraction", "# ?/?"),
    ("Scientific", "0.00E+00"),
    ("Text", "@"),
]


class _RibbonToolButton(QToolButton):
    """Ribbon tool button exposing a ``double_clicked`` signal (used for Format Painter lock)."""

    double_clicked = Signal()

    def mouseDoubleClickEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.double_clicked.emit()
            event.accept()
            return
        super().mouseDoubleClickEvent(event)


def _resolve_spec_relative_path(spec: ExcelUiSpec, rel_path: str) -> Path | None:
    candidates: list[Path] = []
    resolved_spec = spec.spec_dir.resolve()
    if len(resolved_spec.parents) > 1:
        candidates.append(resolved_spec.parents[1] / rel_path)
    candidates.append(resolve_resource_path(rel_path))
    candidates.append(Path(__file__).resolve().parents[2] / rel_path)
    for path in candidates:
        if path.is_file():
            return path
    return None


def resolve_app_icon_path(spec: ExcelUiSpec) -> Path | None:
    """Resolve ``spec.app_icon`` relative to the spec's repository root."""
    return _resolve_spec_relative_path(spec, spec.app_icon)


from hms_excel.ui.icon_engine import clear_icon_cache as _clear_svg_icon_cache
from hms_excel.ui.icon_engine import render_command_icon as _render_svg_command_icon


def _color_icon(cmd_id: str) -> str:
    """Icon of a button that shows the color it gives."""
    return {"object.fill": "shape_fill"}.get(cmd_id, "fill_color" if cmd_id.endswith("fill_color") else "font_color")


def make_command_icon(
    icon_key: str,
    *,
    light: bool = False,
    size: int = 20,
    indicator_rgb: int | None = None,
    theme_name: str | None = None,
) -> QIcon:
    """Generate a crisp multi-DPR Fluent SVG ``QIcon`` for a Ribbon/QAT ``icon_key``."""
    return _render_svg_command_icon(
        icon_key,
        light=light,
        size=size,
        indicator_rgb=indicator_rgb,
        theme_name=theme_name,
    )


# Sizes in pixels at 100 %, measured on Excel with a window of the same size.
TITLE_BAR_H = 36
TAB_STRIP_H = 32
BODY_H = 102
LARGE_BTN_H = 76
LARGE_ICON = QSize(32, 32)
SMALL_ICON = QSize(18, 18)
ROW_ICON = QSize(16, 16)
SMALL_BTN_H = 25
COMBO_H = 26
_ROW_H = {20: 23, 21: 24, 22: 26, 24: 29}  # height asked for by a group -> height of its row


def _set_width(widget: QWidget, narrow: int, wide: int, *, fixed: bool = True) -> None:
    """Give ``widget`` its narrow width and remember the one used when the window has room."""
    widget.setProperty("ribbon_widths", (int(narrow), int(wide), fixed))
    if fixed:
        widget.setFixedWidth(int(narrow))
    else:
        widget.setMinimumWidth(int(narrow))


def _set_row_size(btn: QToolButton, width: int, height: int) -> None:
    btn.setFixedHeight(_ROW_H.get(height, height))
    _set_width(btn, width, width + 8)


def _narrow_width(btn: QToolButton) -> int:
    widths = btn.property("ribbon_widths")
    return int(widths[0]) if widths else btn.minimumWidth()


def _set_large_width(btn: QToolButton, width: int) -> None:
    _set_width(btn, width, width + 10, fixed=False)


class _RibbonStack(QStackedWidget):
    """Pages of the Ribbon; the window may become as narrow as the narrow layout of the pages."""

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self.narrow_widths: dict[int, int] = {}

    def minimumSizeHint(self) -> QSize:  # noqa: N802
        hint = super().minimumSizeHint()
        return QSize(max(self.narrow_widths.values()), hint.height()) if self.narrow_widths else hint

    def sizeHint(self) -> QSize:  # noqa: N802
        return self.minimumSizeHint()


class ExcelRibbon(QWidget):
    """Office16-styled 9-tab Ribbon shell driven by ``ExcelUiSpec``."""

    command_triggered = Signal(str)
    tab_changed = Signal(str)
    file_clicked = Signal()
    font_family_changed = Signal(str)
    font_size_changed = Signal(float)
    font_family_hovered = Signal(str)
    font_size_hovered = Signal(float)
    font_preview_cleared = Signal()
    number_format_changed = Signal(str)
    format_painter_double_clicked = Signal()
    dialog_launcher_requested = Signal(str)
    keytips_visible_changed = Signal(bool)
    language_changed = Signal(str)
    minimize_requested = Signal()
    maximize_toggle_requested = Signal()
    close_requested = Signal()

    def __init__(
        self,
        spec: ExcelUiSpec | None = None,
        bridge: WorkbookBridge | None = None,
        parent: QWidget | None = None,
        *,
        lang: str | None = None,
    ) -> None:
        super().__init__(parent)
        self._spec = spec if spec is not None else SpecLoader.default()
        self._lang: str = normalize_language(lang or get_language())
        self._bridge: WorkbookBridge | None = None
        self._bridge_connections: list[tuple[object, object]] = []
        self._watch_window_open_provider: Callable[[], bool] | None = None
        self._slicer_pivot_resolver: Callable[[], dict | None] | None = None
        self._collapsed = False

        self._tab_labels: list[str] = [
            localized_tab_label(tab.id, tab.label, self._lang) for tab in self._spec.ribbon_tabs
        ]
        self._all_tabs = (*self._spec.ribbon_tabs, *self._spec.contextual_tabs)
        self._all_tab_labels: list[str] = list(self._tab_labels)
        self._tab_buttons: list[QToolButton] = []
        self._contextual_buttons: dict[str, tuple[QToolButton, int, str]] = {}
        self._cmd_tab_index: dict[str, int] = {}
        self._group_meta: list[tuple[str, QLabel, QToolButton | None]] = []
        self._sheet_opt_labels: list[tuple[str, QLabel]] = []
        self._checkbox_cmd_ids: dict[str, str] = {}

        class _LazyButtonMap(dict):
            def __init__(map_self, ribbon: ExcelRibbon) -> None:
                super().__init__()
                map_self._ribbon = ribbon

            def raw_get(map_self, key: str, default: QToolButton | None = None) -> QToolButton | None:
                return super().get(key, default)

            def __contains__(map_self, key: object) -> bool:
                if isinstance(key, str) and not super().__contains__(key):
                    map_self._ribbon._ensure_tab_for_command(key)
                return super().__contains__(key)

            def __getitem__(map_self, key: str) -> QToolButton:
                if isinstance(key, str) and not super().__contains__(key):
                    map_self._ribbon._ensure_tab_for_command(key)
                return super().__getitem__(key)

            def get(map_self, key: str, default: QToolButton | None = None) -> QToolButton | None:
                if isinstance(key, str) and not super().__contains__(key):
                    map_self._ribbon._ensure_tab_for_command(key)
                return super().get(key, default)

            def __iter__(map_self):
                map_self._ribbon.ensure_all_tabs_built()
                return super().__iter__()

            def __len__(map_self) -> int:
                map_self._ribbon.ensure_all_tabs_built()
                return super().__len__()

            def keys(map_self):
                map_self._ribbon.ensure_all_tabs_built()
                return super().keys()

            def values(map_self):
                map_self._ribbon.ensure_all_tabs_built()
                return super().values()

            def items(map_self):
                map_self._ribbon.ensure_all_tabs_built()
                return super().items()

        self._command_buttons: _LazyButtonMap = _LazyButtonMap(self)
        self._cmd_specs_by_id: dict[str, RibbonCommandSpec] = {}
        self._group_frames: list[tuple[QFrame, QLabel, QToolButton | None]] = []
        self._dialog_launchers: dict[str, QToolButton] = {}
        self._theme_palette: ThemePalette = get_palette()
        self._cached_show_formula_bar: bool | None = None
        self._cached_show_comments: bool | None = None
        self._qat_buttons: dict[str, QToolButton] = {}
        self._icon_cache: dict[tuple[str, bool, int, str], QIcon] = {}
        self._menu_builders: dict[str, Callable[[QMenu], None]] = {}
        self._menu_popup_modes: dict[str, QToolButton.ToolButtonPopupMode] = {}
        self._color_indicators: dict[str, int | None] = {
            "home.fill_color": 0xFFE699,
            "home.font_color": 0xC00000,
        }
        self._built_tabs: set[int] = set()
        self._tab_pages: list[tuple[QWidget, QHBoxLayout]] = []
        self._optional_qat_specs: tuple[RibbonCommandSpec, ...] = (
            RibbonCommandSpec("qat.new", "New", "file.new", None, "Ctrl+N", "Create a new workbook (Ctrl+N)", "FileNew", "file_new"),
            RibbonCommandSpec("qat.open", "Open", "file.open", None, "Ctrl+O", "Open an existing workbook (Ctrl+O)", "FileOpen", "file_open"),
            RibbonCommandSpec("qat.quick_print", "Quick Print", "file.quick_print", None, "Ctrl+P", "Open Print preview and printing", "PrintPreview", "quick_print"),
            RibbonCommandSpec("qat.sort_asc", "Sort A to Z", "data.sort_asc", None, "", "Sort ascending (A to Z)", "SortAscending", "sort_asc"),
            RibbonCommandSpec("qat.sort_desc", "Sort Z to A", "data.sort_desc", None, "", "Sort descending (Z to A)", "SortDescending", "sort_desc"),
        )
        self._qat_menu_items: list[RibbonCommandSpec] = []
        for t_idx, tab_spec in enumerate(self._all_tabs):
            for grp_spec in tab_spec.groups:
                for cmd_spec in grp_spec.commands:
                    self._cmd_tab_index.setdefault(cmd_spec.id, t_idx)
        self._cmd_tab_index.setdefault("home.autofit_col", 0)
        self._cmd_tab_index.setdefault("home.autofit_row", 0)

        icon_path = resolve_app_icon_path(self._spec)
        self._app_icon = QIcon(str(icon_path)) if icon_path is not None else make_command_icon("table", light=True)
        self._theme_applied_once: bool = False

        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)

        root_layout = QVBoxLayout(self)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        self._title_bar = self._build_title_bar()
        root_layout.addWidget(self._title_bar)

        self._tab_strip = self._build_tab_strip()
        root_layout.addWidget(self._tab_strip)

        self._page_needs: dict[int, int] = {}
        self._wide_pages: set[int] = set()
        self._body = self._build_ribbon_body()
        root_layout.addWidget(self._body)

        if self._tab_buttons:
            self._tab_buttons[0].setChecked(True)
            self._stack.setCurrentIndex(0)

        self.apply_theme(self._theme_palette)
        self.set_undo_redo_enabled(False, False)
        if bridge is not None:
            self.bind_bridge(bridge)

    def app_icon(self) -> QIcon:
        """Return the loaded Excel application ``QIcon``."""
        return self._app_icon

    def _build_title_bar(self) -> QWidget:
        bar = QWidget(self)
        bar.setFixedHeight(TITLE_BAR_H)
        bar.setStyleSheet(f"background-color: {EXCEL_GREEN}; color: #FFFFFF;")

        layout = QHBoxLayout(bar)
        layout.setContentsMargins(8, 0, 0, 0)
        layout.setSpacing(4)

        icon_label = QLabel(bar)
        icon_label.setObjectName("ribbon_app_icon")
        icon_label.setFixedSize(20, 20)
        icon_label.setPixmap(self._app_icon.pixmap(QSize(18, 18), 2.0))
        layout.addWidget(icon_label)

        qat_style = (
            "QToolButton { background: transparent; border: 1px solid transparent; border-radius: 3px; padding: 2px; }"
            f"QToolButton:hover:enabled {{ background: {EXCEL_GREEN_DARK}; }}"
            "QToolButton:disabled { opacity: 0.45; }"
        )
        qat_light = self._theme_palette.name != "white"
        for cmd in self._spec.qat_commands:
            btn = self._create_command_button(cmd, light=qat_light, tool_only=True)
            btn.setFixedSize(30, 30)
            btn.setIconSize(QSize(20, 20))
            btn.setStyleSheet(qat_style)
            self._qat_buttons[cmd.id] = btn
            self._qat_menu_items.append(cmd)
            layout.addWidget(btn)

        for cmd in self._optional_qat_specs:
            if cmd.id in self._qat_buttons:
                continue
            btn = self._create_command_button(cmd, light=qat_light, tool_only=True)
            btn.setFixedSize(30, 30)
            btn.setIconSize(QSize(20, 20))
            btn.setStyleSheet(qat_style)
            btn.setVisible(False)
            self._qat_buttons[cmd.id] = btn
            self._qat_menu_items.append(cmd)
            layout.addWidget(btn)

        self.qat_customize_btn = QToolButton(bar)
        self.qat_customize_btn.setObjectName("qat_customize_btn")
        self.qat_customize_btn.setIcon(self._make_qat_chevron_icon())
        self.qat_customize_btn.setIconSize(QSize(12, 12))
        self.qat_customize_btn.setFixedSize(20, 28)
        self.qat_customize_btn.setToolTip(t("ribbon.qat_tip", lang=self._lang))
        self.qat_customize_btn.setStyleSheet(qat_style)
        self._attach_menu_to_button(
            "qat.customize",
            self.qat_customize_btn,
            self._build_qat_customize_menu,
            popup_mode=QToolButton.ToolButtonPopupMode.InstantPopup,
            preserve_size=True,
        )
        layout.addWidget(self.qat_customize_btn)

        layout.addSpacing(8)
        self.title_label = QLabel("Book1 - HMS-ECELL", bar)
        title_font = QFont(UI_FONT_FAMILY, UI_FONT_PT)
        title_font.setBold(True)
        self.title_label.setFont(title_font)
        self.title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.title_label, 1)

        self.caption_buttons = WindowCaptionButtons(
            bar,
            fg_color=self._theme_palette.ribbon_header_fg,
            hover_bg=self._theme_palette.ribbon_header_hover,
            button_height=TITLE_BAR_H,
            button_width=42,
        )
        self.caption_buttons.minimize_clicked.connect(self.minimize_requested.emit)
        self.caption_buttons.maximize_clicked.connect(self.maximize_toggle_requested.emit)
        self.caption_buttons.close_clicked.connect(self.close_requested.emit)
        layout.addWidget(self.caption_buttons, 0, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignTop)

        self._title_drag_ctrl = TitleBarDragController(
            self,
            on_double_click=self.maximize_toggle_requested.emit,
            drag_widgets=(bar, self.title_label),
        )
        return bar

    def set_maximized_state(self, maximized: bool) -> None:
        """Synchronize the Maximize/Restore caption glyph on the Ribbon title bar."""
        if hasattr(self, "caption_buttons"):
            self.caption_buttons.set_maximized(maximized)

    def _build_tab_strip(self) -> QWidget:
        strip = QWidget(self)
        strip.setFixedHeight(TAB_STRIP_H)
        strip.setStyleSheet(f"background-color: {EXCEL_GREEN};")

        layout = QHBoxLayout(strip)
        layout.setContentsMargins(8, 2, 8, 0)
        layout.setSpacing(2)

        self.file_button = QToolButton(strip)
        self.file_button.setObjectName("ribbon_file_button")
        self.file_button.setText(t("ribbon.file", lang=self._lang))
        self.file_button.setToolTip(t("ribbon.file_tip", lang=self._lang))
        self.file_button.setStyleSheet(
            "QToolButton {"
            f"  background-color: {EXCEL_GREEN_DARK}; color: #FFFFFF;"
            "  border: none; border-top-left-radius: 3px; border-top-right-radius: 3px;"
            "  padding: 4px 14px; font-weight: 600;"
            "}"
            "QToolButton:hover { background-color: #2A2080; }"
        )
        self.file_button.clicked.connect(self.file_clicked.emit)
        layout.addWidget(self.file_button)

        self._tab_group = QButtonGroup(self)
        self._tab_group.setExclusive(True)

        tab_style = (
            "QToolButton {"
            f"  background-color: {EXCEL_GREEN}; color: #FFFFFF;"
            "  border: none; border-top-left-radius: 3px; border-top-right-radius: 3px;"
            "  padding: 4px 12px; font-weight: 500;"
            "}"
            f"QToolButton:hover {{ background-color: {EXCEL_GREEN_DARK}; }}"
            "QToolButton:checked {"
            f"  background-color: {HEADER_BG_COLOR}; color: {EXCEL_GREEN}; font-weight: 600;"
            "}"
        )

        for idx, tab in enumerate(self._spec.ribbon_tabs):
            btn = QToolButton(strip)
            btn.setText(localized_tab_label(tab.id, tab.label, self._lang))
            btn.setCheckable(True)
            btn.setAutoRaise(False)
            btn.setStyleSheet(tab_style)
            btn.setObjectName(f"ribbon_tab_{tab.id}")
            btn.clicked.connect(lambda _checked, i=idx: self._on_tab_clicked(i))
            self._tab_group.addButton(btn, idx)
            self._tab_buttons.append(btn)
            layout.addWidget(btn)

        ctx_style = (
            "QToolButton {"
            f"  background-color: {EXCEL_GREEN_DARK}; color: #E0E7FF; border: none;"
            "  border-top: 2px solid #A5B4FC; border-top-left-radius: 3px; border-top-right-radius: 3px;"
            "  padding: 4px 12px; font-weight: 600;"
            "}"
            "QToolButton:checked {"
            f"  background-color: {HEADER_BG_COLOR}; color: {EXCEL_GREEN}; font-weight: 600;"
            "}"
        )
        base_idx = len(self._spec.ribbon_tabs)
        for c_off, tab in enumerate(self._spec.contextual_tabs):
            stack_idx = base_idx + c_off
            ctx_lbl = localized_tab_label(tab.id, tab.label, self._lang)
            btn = QToolButton(strip)
            btn.setText(ctx_lbl)
            btn.setCheckable(True)
            btn.setAutoRaise(False)
            btn.setStyleSheet(ctx_style)
            btn.setObjectName(f"ribbon_ctx_tab_{tab.id}")
            btn.setVisible(False)
            btn.clicked.connect(lambda _checked, i=stack_idx: self._on_tab_clicked(i))
            self._tab_group.addButton(btn, stack_idx)
            self._all_tab_labels.append(ctx_lbl)
            self._contextual_buttons[tab.id] = (btn, stack_idx, ctx_lbl)
            layout.addWidget(btn)

        layout.addStretch(1)

        self._tell_me_map: dict[str, tuple[str, int]] = {}
        self._tell_me_haystacks: dict[str, str] = {}
        self._tell_me_model = QStringListModel(self)
        self.tell_me_edit = QLineEdit(strip)
        self.tell_me_edit.setObjectName("ribbon_tell_me")
        self.tell_me_edit.setFixedHeight(25)
        self.tell_me_edit.setMinimumWidth(116)
        self.tell_me_edit.setMaximumWidth(164)
        self.tell_me_edit.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Fixed)
        self.tell_me_edit.setClearButtonEnabled(True)
        self.tell_me_edit.setPlaceholderText(
            tr("Tìm lệnh (Alt+Q)...", "Tell me (Alt+Q)...", "실행할 작업 (Alt+Q)...", lang=self._lang)
        )
        self._tell_me_completer = QCompleter(self._tell_me_model, self.tell_me_edit)
        self._tell_me_completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        self._tell_me_completer.setFilterMode(Qt.MatchFlag.MatchContains)
        self._tell_me_completer.activated.connect(self._on_tell_me_activated)
        self.tell_me_edit.setCompleter(self._tell_me_completer)
        self.tell_me_edit.returnPressed.connect(self._on_tell_me_return)
        self._rebuild_tell_me_index()
        layout.addWidget(self.tell_me_edit)

        self.lang_combo = QComboBox(strip)
        self.lang_combo.setObjectName("ribbon_lang_combo")
        self.lang_combo.setFixedHeight(25)
        self.lang_combo.setMinimumWidth(84)
        self.lang_combo.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.lang_combo.setToolTip(t("ribbon.lang_tip", lang=self._lang))
        for code, label in SUPPORTED_LANGUAGES:
            self.lang_combo.addItem(label, code)
        with QSignalBlocker(self.lang_combo):
            lang_idx = self.lang_combo.findData(self._lang)
            if lang_idx >= 0:
                self.lang_combo.setCurrentIndex(lang_idx)
        self.lang_combo.currentIndexChanged.connect(self._on_lang_combo_changed)
        layout.addWidget(self.lang_combo)

        self.collapse_btn = QToolButton(strip)
        self.collapse_btn.setIcon(self._make_collapse_icon(down=False))
        self.collapse_btn.setIconSize(QSize(12, 12))
        self.collapse_btn.setToolTip(t("ribbon.collapse", lang=self._lang))
        self.collapse_btn.setFixedSize(24, 22)
        self.collapse_btn.setStyleSheet(
            "QToolButton { background: transparent; color: #FFFFFF; border: none; border-radius: 3px; }"
            f"QToolButton:hover {{ background-color: {EXCEL_GREEN_DARK}; }}"
        )
        self.collapse_btn.clicked.connect(lambda: self.set_collapsed(not self._collapsed))
        layout.addWidget(self.collapse_btn)
        return strip

    @staticmethod
    def _build_cmd_btn_style(pal: ThemePalette) -> str:
        return (
            "QToolButton {"
            f"  background: transparent; color: {pal.cell_text}; border: 1px solid transparent;"
            "  border-radius: 3px; padding: 2px 5px;"
            "}"
            "QToolButton[ribbon_compact=\"true\"] { padding: 1px; }"
            "QToolButton[ribbon_stacked=\"true\"] { padding: 0px 5px; }"
            "QToolButton[ribbon_stacked_tight=\"true\"] { padding: 0px 1px; }"
            "QToolButton[ribbon_fn_lib=\"true\"] { padding: 2px 3px; }"
            "QToolButton[ribbon_fn_lib=\"true\"][popupMode=\"2\"]::menu-indicator {"
            "  subcontrol-origin: border; subcontrol-position: top right;"
            "  top: 9px; right: 2px; width: 7px; height: 5px;"
            "}"
            "QToolButton[ribbon_checkbox=\"true\"] {"
            f"  background: transparent; border: 1px solid transparent; padding: 0px 4px; color: {pal.cell_text};"
            "}"
            f"QToolButton[ribbon_checkbox=\"true\"]:hover {{ background: {pal.accent_tint}; border-color: transparent; }}"
            "QToolButton[ribbon_checkbox=\"true\"]:checked,"
            "QToolButton[ribbon_checkbox=\"true\"]:pressed {"
            "  background: transparent; border-color: transparent;"
            "}"
            "QToolButton[popupMode=\"1\"] { padding-right: 11px; }"
            f"QToolButton:hover {{ background: {pal.accent_tint}; border-color: {pal.header_active_bg}; }}"
            f"QToolButton:pressed, QToolButton:checked {{ background: {pal.header_active_bg}; border-color: {pal.accent}; }}"
            "QToolButton::menu-button {"
            "  subcontrol-origin: border; subcontrol-position: top right;"
            "  width: 9px; border-left: 1px solid transparent; border-top-right-radius: 3px; border-bottom-right-radius: 3px;"
            "}"
            f"QToolButton::menu-button:hover {{ border-left: 1px solid {pal.header_active_bg}; background: {pal.accent_tint}; }}"
        )

    def _build_ribbon_body(self) -> QFrame:
        body = QFrame(self)
        body.setFixedHeight(BODY_H)
        body.setStyleSheet(
            f"QFrame#ribbonBody {{ background-color: {HEADER_BG_COLOR}; border-bottom: 1px solid {GRID_LINE_COLOR}; }}"
            f"QComboBox {{ background-color: #FFFFFF; border: 1px solid {GRID_LINE_COLOR}; padding: 1px 4px; border-radius: 2px; font-size: 9pt; }}"
        )
        body.setObjectName("ribbonBody")

        layout = QVBoxLayout(body)
        layout.setContentsMargins(4, 3, 4, 3)
        layout.setSpacing(0)

        self._stack = _RibbonStack(body)
        layout.addWidget(self._stack)

        self._cmd_btn_style = self._build_cmd_btn_style(self._theme_palette)

        for _tab in self._all_tabs:
            page = QWidget(self._stack)
            page_layout = QHBoxLayout(page)
            page_layout.setContentsMargins(0, 0, 0, 0)
            page_layout.setSpacing(6)
            self._tab_pages.append((page, page_layout))
            self._stack.addWidget(page)

        if self._all_tabs:
            self._ensure_tab_built(0)

        return body

    def _ensure_tab_built(self, index: int) -> None:
        """Build deferred Ribbon tab groups once on first selection or command access."""
        if index in self._built_tabs or not (0 <= index < len(self._all_tabs)):
            return
        self._built_tabs.add(index)
        page, page_layout = self._tab_pages[index]
        page_layout.setSpacing(1)
        tab = self._all_tabs[index]
        for grp in tab.groups:
            grp_frame = self._build_group_widget(page, grp)
            page_layout.addWidget(grp_frame)
        page_layout.addStretch(1)
        self._fit_pages()
        if index > 0:
            if self._bridge is not None:
                self.sync_active_cell_state()
            if self._cached_show_formula_bar is not None:
                fb_btn = self._command_buttons.raw_get("view.formula_bar")
                if fb_btn is not None and fb_btn.isCheckable():
                    with QSignalBlocker(fb_btn):
                        fb_btn.setChecked(self._cached_show_formula_bar)
                    if fb_btn.property("ribbon_checkbox"):
                        self._sync_checkbox_btn_icon(fb_btn, self._cached_show_formula_bar)
            if self._cached_show_comments is not None:
                sc_btn = self._command_buttons.raw_get("review.show_comments")
                if sc_btn is not None and sc_btn.isCheckable():
                    with QSignalBlocker(sc_btn):
                        sc_btn.setChecked(self._cached_show_comments)

    def _ensure_tab_for_command(self, cmd_id: str) -> None:
        t_idx = self._cmd_tab_index.get(cmd_id)
        if t_idx is not None:
            self._ensure_tab_built(t_idx)

    def ensure_all_tabs_built(self) -> None:
        """Materialize every Ribbon tab cleanly (e.g., for inspection or layout tests)."""
        for idx in range(len(self._all_tabs)):
            self._ensure_tab_built(idx)

    @staticmethod
    def _make_checkbox_icon(checked: bool, pal: ThemePalette) -> QIcon:
        pm = QPixmap(28, 28)
        pm.fill(Qt.GlobalColor.transparent)
        pm.setDevicePixelRatio(2.0)
        painter = QPainter(pm)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        box_rect = QRectF(1.5, 1.5, 11.0, 11.0)
        if checked:
            painter.setBrush(QColor(pal.accent))
            painter.setPen(QPen(QColor(pal.accent_dark), 1.0))
            painter.drawRoundedRect(box_rect, 2.0, 2.0)
            pen = QPen(QColor("#FFFFFF"), 1.65, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
            painter.setPen(pen)
            painter.drawPolyline(
                QPolygonF([QPointF(3.5, 7.2), QPointF(5.8, 9.6), QPointF(10.5, 4.3)])
            )
        else:
            painter.setBrush(QColor(pal.control_bg))
            painter.setPen(QPen(QColor(pal.subtle_text), 1.15))
            painter.drawRoundedRect(box_rect, 2.0, 2.0)
        painter.end()
        return QIcon(pm)

    def _sync_checkbox_btn_icon(self, btn: QToolButton, checked: bool) -> None:
        pal = getattr(self, "_theme_palette", None) or get_palette()
        btn.setIcon(self._make_checkbox_icon(bool(checked), pal))

    def _make_checkbox_btn(
        self,
        cmd: RibbonCommandSpec,
        *,
        display_text: str | None = None,
        min_width: int = 86,
        height: int = 21,
    ) -> QToolButton:
        b = self._register_cmd_btn(cmd, compact=True)
        b.setCheckable(True)
        b.setProperty("ribbon_stacked", True)
        b.setProperty("ribbon_checkbox", True)
        b.setProperty("ribbon_stacked_min_w", min_width)
        b.setProperty("ribbon_stacked_h", height)
        b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        txt = display_text if display_text is not None else localized_cmd_label(cmd.id, cmd.label, self._lang)
        b.setText(txt)
        b.setIconSize(ROW_ICON)
        b.toggled.connect(lambda ch, _b=b: self._sync_checkbox_btn_icon(_b, ch))
        self._sync_checkbox_btn_icon(b, b.isChecked())
        fm = QFontMetrics(b.font())
        _set_row_size(b, max(min_width, fm.horizontalAdvance(txt) + 32), height)
        return b

    def _make_stacked_btn(
        self,
        cmd: RibbonCommandSpec,
        min_width: int = 92,
        height: int = 21,
    ) -> QToolButton:
        b = self._register_cmd_btn(cmd, compact=True)
        b.setProperty("ribbon_stacked", True)
        b.setProperty("ribbon_stacked_min_w", min_width)
        b.setProperty("ribbon_stacked_h", height)
        b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        b.setText(localized_cmd_label(cmd.id, cmd.label, self._lang))
        b.setIconSize(ROW_ICON)
        _set_row_size(b, max(min_width, b.sizeHint().width() + 4), height)
        return b

    def _register_cmd_btn(
        self,
        cmd: RibbonCommandSpec,
        *,
        compact: bool = False,
    ) -> QToolButton:
        pal = getattr(self, "_theme_palette", None) or get_palette()
        btn = self._create_command_button(cmd, light=pal.is_dark, tool_only=compact)
        btn.setProperty("ribbon_compact", compact)
        if compact:
            btn.setFixedHeight(SMALL_BTN_H)
            _set_width(btn, 24, 28)
            btn.setIconSize(SMALL_ICON)
        btn.setStyleSheet(self._cmd_btn_style)
        self._cmd_specs_by_id[cmd.id] = cmd
        self._command_buttons[cmd.id] = btn
        if cmd.id in self._color_indicators:
            self.set_command_color_indicator(cmd.id, self._color_indicators[cmd.id])
        if cmd.id in self._menu_builders:
            self._attach_menu_to_button(
                cmd.id,
                btn,
                self._menu_builders[cmd.id],
                popup_mode=self._menu_popup_modes.get(
                    cmd.id,
                    QToolButton.ToolButtonPopupMode.MenuButtonPopup,
                ),
            )
        return btn

    def _attach_menu_to_button(
        self,
        cmd_id: str,
        btn: QToolButton,
        builder: Callable[[QMenu], None],
        *,
        popup_mode: QToolButton.ToolButtonPopupMode = QToolButton.ToolButtonPopupMode.MenuButtonPopup,
        preserve_size: bool = False,
    ) -> None:
        menu = btn.menu()
        if menu is None:
            menu = QMenu(btn)
            btn.setMenu(menu)
        else:
            try:
                menu.aboutToShow.disconnect()
            except (RuntimeError, TypeError):
                pass

        def _rebuild(_m=menu, _b=builder) -> None:
            for act in list(_m.actions()):
                sub = act.menu()
                if sub is not None:
                    _m.removeAction(act)
                    sub.setParent(None)
                    sub.deleteLater()
            _m.clear()
            _b(_m)

        menu.aboutToShow.connect(_rebuild)
        btn.setPopupMode(popup_mode)
        btn.setProperty("has_split_menu", True)
        if not preserve_size:
            txt = btn.text()
            fm = btn.fontMetrics()
            if bool(btn.property("ribbon_stacked")):
                min_w = int(btn.property("ribbon_stacked_min_w") or 88)
                cur_h = int(btn.property("ribbon_stacked_h") or 21)
                adv = fm.horizontalAdvance(txt) if txt else 0
                _set_row_size(btn, max(min_w, btn.sizeHint().width() + 14, adv + 48), cur_h)
            elif bool(btn.property("ribbon_compact")):
                btn.setFixedHeight(SMALL_BTN_H)
                _set_width(btn, 30, 36)
            else:
                if txt:
                    max_w = max(fm.horizontalAdvance(part) for part in txt.split("\n"))
                    pad = 24 if popup_mode == QToolButton.ToolButtonPopupMode.InstantPopup else 28
                    _set_large_width(btn, max(_narrow_width(btn), max_w + pad))

    def register_command_menu(
        self,
        cmd_id: str,
        builder: Callable[[QMenu], None],
        *,
        popup_mode: QToolButton.ToolButtonPopupMode = QToolButton.ToolButtonPopupMode.MenuButtonPopup,
    ) -> None:
        """Attach a lazy split-button menu builder without forcing deferred tabs to build."""
        self._menu_builders[cmd_id] = builder
        self._menu_popup_modes[cmd_id] = popup_mode
        btn = self._command_buttons.raw_get(cmd_id)
        if btn is not None:
            self._attach_menu_to_button(cmd_id, btn, builder, popup_mode=popup_mode)
            self._page_needs.clear()  # the button became wider: measure again

    def set_command_color_indicator(self, cmd_id: str, rgb: int | None) -> None:
        """Update bottom color stripe on ``home.fill_color`` / ``home.font_color`` icon."""
        self._color_indicators[cmd_id] = rgb
        btn = self._command_buttons.raw_get(cmd_id)
        if btn is not None:
            pal = getattr(self, "_theme_palette", None) or get_palette()
            icon_key = _color_icon(cmd_id)
            btn.setIcon(make_command_icon(icon_key, light=pal.is_dark, indicator_rgb=rgb, theme_name=pal.name))

    def apply_theme(self, palette: ThemePalette | None = None) -> None:
        """Apply ``ThemePalette`` colors across title bar, tabs, ribbon groups, and icons."""
        pal = palette if palette is not None else get_palette()
        is_initial = not getattr(self, "_theme_applied_once", True) and pal is self._theme_palette
        self._theme_applied_once = True
        self._theme_palette = pal
        if not is_initial:
            self._icon_cache.clear()
            _clear_svg_icon_cache()
        hdr_light_icons = pal.name != "white"

        self._title_bar.setStyleSheet(
            f"background-color: {pal.ribbon_header_bg}; color: {pal.ribbon_header_fg};"
        )
        qat_style = (
            "QToolButton { background: transparent; border: 1px solid transparent; border-radius: 3px; padding: 2px; }"
            f"QToolButton:hover:enabled {{ background: {pal.ribbon_header_hover}; }}"
            "QToolButton:disabled { opacity: 0.45; }"
        )
        qat_specs = {c.id: c for c in self._qat_menu_items}
        for cmd_id, qbtn in self._qat_buttons.items():
            qbtn.setStyleSheet(qat_style)
            if not is_initial:
                spec = qat_specs.get(cmd_id)
                if spec is not None:
                    qbtn.setIcon(self._load_command_icon(spec, light=hdr_light_icons))
        self.qat_customize_btn.setStyleSheet(qat_style)
        self.qat_customize_btn.setIcon(self._make_qat_chevron_icon(pal.ribbon_header_fg))
        self.title_label.setStyleSheet(f"color: {pal.ribbon_header_fg}; background: transparent;")
        if hasattr(self, "caption_buttons"):
            self.caption_buttons.apply_colors(pal.ribbon_header_fg, pal.ribbon_header_hover)

        strip_border = f"border-bottom: 1px solid {pal.grid_line};" if pal.name == "white" else ""
        self._tab_strip.setStyleSheet(f"background-color: {pal.ribbon_header_bg}; {strip_border}")
        self.file_button.setStyleSheet(
            "QToolButton {"
            f"  background-color: {pal.accent_dark}; color: #FFFFFF;"
            "  border: none; border-top-left-radius: 3px; border-top-right-radius: 3px;"
            "  padding: 4px 14px; font-weight: 600;"
            "}"
            f"QToolButton:hover {{ background-color: {pal.accent_hover}; }}"
        )
        tab_style = (
            "QToolButton {"
            f"  background-color: {pal.ribbon_header_bg}; color: {pal.ribbon_header_fg};"
            "  border: none; border-top-left-radius: 3px; border-top-right-radius: 3px;"
            "  padding: 4px 12px; font-weight: 500;"
            "}"
            f"QToolButton:hover {{ background-color: {pal.ribbon_header_hover}; }}"
            "QToolButton:checked {"
            f"  background-color: {pal.ribbon_active_tab_bg}; color: {pal.ribbon_active_tab_fg}; font-weight: 600;"
            "}"
        )
        for tbtn in self._tab_buttons:
            tbtn.setStyleSheet(tab_style)

        ctx_bg = pal.accent_dark if pal.is_dark else pal.ribbon_header_hover
        ctx_fg = "#E0E7FF" if hdr_light_icons else pal.accent
        ctx_style = (
            "QToolButton {"
            f"  background-color: {ctx_bg}; color: {ctx_fg}; border: none;"
            "  border-top: 2px solid #A5B4FC; border-top-left-radius: 3px; border-top-right-radius: 3px;"
            "  padding: 4px 12px; font-weight: 600;"
            "}"
            "QToolButton:checked {"
            f"  background-color: {pal.ribbon_active_tab_bg}; color: {pal.ribbon_active_tab_fg}; font-weight: 600;"
            "}"
        )
        for cbtn, _idx, _lbl in self._contextual_buttons.values():
            cbtn.setStyleSheet(ctx_style)

        self.collapse_btn.setStyleSheet(
            f"QToolButton {{ background: transparent; color: {pal.ribbon_header_fg}; border: none; border-radius: 3px; }}"
            f"QToolButton:hover {{ background-color: {pal.ribbon_header_hover}; }}"
        )
        if hasattr(self, "lang_combo"):
            self.lang_combo.setStyleSheet(
                f"QComboBox {{ background: {pal.ribbon_header_hover}; color: {pal.ribbon_header_fg}; border: 1px solid transparent; border-radius: 3px; padding: 1px 6px; font-size: 8pt; }}"
                f"QComboBox QAbstractItemView {{ background: {pal.grid_bg}; color: {pal.cell_text}; selection-background-color: {pal.accent_tint}; }}"
                + arrow_qss(pal, tone="dark" if pal.name == "white" else "light")
            )
        if hasattr(self, "tell_me_edit"):
            tm_bg = pal.control_bg if pal.name == "white" else pal.ribbon_header_hover
            tm_bdr = pal.control_border if pal.name == "white" else "transparent"
            self.tell_me_edit.setStyleSheet(
                f"QLineEdit#ribbon_tell_me {{ background: {tm_bg}; color: {pal.ribbon_header_fg}; border: 1px solid {tm_bdr}; border-radius: 3px; padding: 1px 6px; font-size: 8pt; }}"
                f"QLineEdit#ribbon_tell_me:focus {{ background: {pal.grid_bg}; color: {pal.cell_text}; border: 1px solid {pal.accent}; }}"
            )
        self.collapse_btn.setIcon(self._make_collapse_icon(down=self._collapsed, color=pal.ribbon_header_fg))
        self._body.setStyleSheet(
            f"QFrame#ribbonBody {{ background-color: {pal.ribbon_body_bg}; border-bottom: 1px solid {pal.grid_line}; }}"
            f"QLabel#ribbonMiniHeader {{ color: {pal.cell_text}; background: transparent; font-size: 8pt; font-weight: 600; border: none; }}"
            f"QComboBox {{ background-color: {pal.control_bg}; color: {pal.cell_text}; border: 1px solid {pal.control_border}; padding: 1px 4px; border-radius: 2px; font-size: 9pt; }}"
            + arrow_qss(pal)
        )
        self._cmd_btn_style = self._build_cmd_btn_style(pal)
        for cmd_id, btn in list(dict.items(self._command_buttons)):
            btn.setStyleSheet(self._cmd_btn_style)
            if is_initial:
                continue
            if btn.property("ribbon_checkbox"):
                self._sync_checkbox_btn_icon(btn, btn.isChecked())
            elif cmd_id in self._color_indicators:
                icon_key = _color_icon(cmd_id)
                btn.setIcon(
                    make_command_icon(
                        icon_key,
                        light=pal.is_dark,
                        indicator_rgb=self._color_indicators[cmd_id],
                        theme_name=pal.name,
                    )
                )
            else:
                spec = self._cmd_specs_by_id.get(cmd_id)
                if spec is not None:
                    btn.setIcon(self._load_command_icon(spec, light=pal.is_dark))
        for grp_frame, grp_label, launcher_btn in self._group_frames:
            grp_frame.setStyleSheet(
                f"QFrame {{ border: none; border-right: 1px solid {pal.grid_line}; padding-right: 2px; }}"
            )
            grp_label.setStyleSheet(f"color: {pal.subtle_text}; font-size: 8pt; border: none;")
            if launcher_btn is not None:
                launcher_btn.setStyleSheet(
                    "QToolButton { background: transparent; border: none; border-radius: 2px; padding: 0px; }"
                    f"QToolButton:hover {{ background-color: {pal.header_active_bg}; }}"
                )
                launcher_btn.setIcon(self._make_dialog_launcher_icon(pal.subtle_text))

    def _build_group_widget(self, parent: QWidget, grp: RibbonGroupSpec) -> QFrame:
        grp_frame = QFrame(parent)
        grp_frame.setStyleSheet(
            f"QFrame {{ border: none; border-right: 1px solid {GRID_LINE_COLOR}; padding-right: 2px; }}"
        )
        grp_layout = QVBoxLayout(grp_frame)
        grp_layout.setContentsMargins(0, 0, 2, 0)
        grp_layout.setSpacing(2)

        cmds_by_id = {c.id: c for c in grp.commands}

        if grp.id == "GroupClipboard" and "home.paste" in cmds_by_id:
            content = QHBoxLayout()
            content.setContentsMargins(0, 0, 0, 0)
            content.setSpacing(3)
            paste_btn = self._register_cmd_btn(cmds_by_id["home.paste"], compact=False)
            content.addWidget(paste_btn)

            col = QVBoxLayout()
            col.setSpacing(1)
            for cid in ("home.cut", "home.copy", "home.format_painter"):
                if cid in cmds_by_id:
                    b = self._register_cmd_btn(cmds_by_id[cid], compact=True)
                    col.addWidget(b)
            content.addLayout(col)
            grp_layout.addLayout(content, 1)

        elif grp.id == "GroupFont":
            grid = QGridLayout()
            grid.setContentsMargins(0, 4, 0, 0)
            grid.setHorizontalSpacing(2)
            grid.setVerticalSpacing(8)

            self.font_family_combo = QComboBox(grp_frame)
            self.font_family_combo.setEditable(True)
            self.font_family_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
            self.font_family_combo.setSizeAdjustPolicy(
                QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon
            )
            self.font_family_combo.setMinimumContentsLength(9)
            _set_width(self.font_family_combo, 98, 124)
            self.font_family_combo.setFixedHeight(COMBO_H)
            for fam in ("Calibri", "Segoe UI", "Arial", "Times New Roman", "Consolas", "Tahoma", "Verdana"):
                self.font_family_combo.addItem(fam)
            self.font_family_combo.currentIndexChanged.connect(
                lambda _i: self.font_family_changed.emit(self.font_family_combo.currentText())
            )
            self._wire_combo_hover_preview(
                self.font_family_combo,
                lambda idx: self.font_family_hovered.emit(self.font_family_combo.itemText(idx)),
            )
            fam_edit = self.font_family_combo.lineEdit()
            if fam_edit is not None:
                fam_edit.returnPressed.connect(
                    lambda: self.font_family_changed.emit(self.font_family_combo.currentText())
                )
            grid.addWidget(self.font_family_combo, 0, 0, 1, 5)

            self.font_size_combo = QComboBox(grp_frame)
            self.font_size_combo.setEditable(True)
            self.font_size_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
            _set_width(self.font_size_combo, 48, 54)
            self.font_size_combo.setFixedHeight(COMBO_H)
            for sz in (8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36):
                self.font_size_combo.addItem(str(sz), float(sz))
            self.font_size_combo.setCurrentText("11")
            self.font_size_combo.currentIndexChanged.connect(self._on_font_size_combo_changed)
            self._wire_combo_hover_preview(self.font_size_combo, self._on_font_size_hovered)
            sz_edit = self.font_size_combo.lineEdit()
            if sz_edit is not None:
                sz_edit.returnPressed.connect(self._on_font_size_entered)
            grid.addWidget(self.font_size_combo, 0, 5, 1, 2)

            for col_idx, cmd in enumerate(grp.commands):
                b = self._register_cmd_btn(cmd, compact=True)
                grid.addWidget(b, 1, col_idx)
            grp_layout.addLayout(grid, 1)

        elif grp.id == "GroupAlignment":
            grid = QGridLayout()
            grid.setContentsMargins(0, 4, 0, 0)
            grid.setHorizontalSpacing(2)
            grid.setVerticalSpacing(8)
            top_ids = ("home.align_top", "home.align_middle", "home.align_bottom", "home.wrap_text", "home.indent_dec", "home.indent_inc")
            bot_ids = ("home.align_left", "home.align_center", "home.align_right", "home.merge_center")
            for idx, cid in enumerate(top_ids):
                if cid in cmds_by_id:
                    grid.addWidget(self._register_cmd_btn(cmds_by_id[cid], compact=True), 0, idx)
            for idx, cid in enumerate(bot_ids):
                if cid in cmds_by_id:
                    grid.addWidget(self._register_cmd_btn(cmds_by_id[cid], compact=True), 1, idx)
            grp_layout.addLayout(grid, 1)

        elif grp.id == "GroupNumber":
            grid = QGridLayout()
            grid.setContentsMargins(0, 4, 0, 0)
            grid.setHorizontalSpacing(2)
            grid.setVerticalSpacing(8)

            self.number_format_combo = QComboBox(grp_frame)
            _set_width(self.number_format_combo, 92, 136)
            self.number_format_combo.setFixedHeight(COMBO_H)
            for label, pat in localized_number_presets(self._lang):
                self.number_format_combo.addItem(label, pat)
            self.number_format_combo.currentIndexChanged.connect(self._on_number_combo_changed)
            grid.addWidget(self.number_format_combo, 0, 0, 1, 4)

            if "home.format_cells" in cmds_by_id:
                b = self._register_cmd_btn(cmds_by_id["home.format_cells"], compact=True)
                grid.addWidget(b, 0, 4)

            row1_ids = ("home.format_currency", "home.format_percent", "home.format_comma", "home.decimal_inc", "home.decimal_dec")
            for idx, cid in enumerate(row1_ids):
                if cid in cmds_by_id:
                    grid.addWidget(self._register_cmd_btn(cmds_by_id[cid], compact=True), 1, idx)
            grp_layout.addLayout(grid, 1)

        elif grp.id == "GroupCells":
            content = QHBoxLayout()
            content.setContentsMargins(0, 0, 0, 0)
            content.setSpacing(2)
            for cid in ("home.insert_cell", "home.delete_cell", "home.format"):
                if cid in cmds_by_id:
                    content.addWidget(self._register_cmd_btn(cmds_by_id[cid], compact=False))
            # Preserve backwards-compatible scriptable AutoFit buttons accessed via command_button(...)
            for alias_id, alias_lbl, alias_act, alias_ico in (
                ("home.autofit_col", "AutoFit Col", "cells.autofit_col", "autofit_col"),
                ("home.autofit_row", "AutoFit Row", "cells.autofit_row", "autofit_row"),
            ):
                if self._command_buttons.raw_get(alias_id) is None:
                    spec_alias = RibbonCommandSpec(
                        alias_id, alias_lbl, alias_act, None, "", alias_lbl, "", alias_ico
                    )
                    ab = self._register_cmd_btn(spec_alias, compact=True)
                    ab.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
                    ab.setText(alias_lbl)
                    fm_ab = QFontMetrics(ab.font())
                    _set_row_size(ab, max(168, fm_ab.horizontalAdvance(alias_lbl) + 32), 21)
                    ab.hide()
            grp_layout.addLayout(content, 1)

        elif grp.id == "GroupEditing":
            content = QHBoxLayout()
            content.setContentsMargins(0, 0, 0, 0)
            content.setSpacing(3)
            col0 = QVBoxLayout()
            col0.setSpacing(1)
            for cid in ("home.autosum", "home.fill", "home.clear"):
                if cid in cmds_by_id:
                    col0.addWidget(self._make_stacked_btn(cmds_by_id[cid], min_width=86, height=21))
            content.addLayout(col0)
            col1 = QVBoxLayout()
            col1.setSpacing(1)
            for cid in ("home.find", "home.replace", "home.goto_special"):
                if cid in cmds_by_id:
                    col1.addWidget(self._make_stacked_btn(cmds_by_id[cid], min_width=104, height=21))
            content.addLayout(col1)
            grp_layout.addLayout(content, 1)

        elif grp.id == "GroupFunctionLibrary":
            btn_row = QHBoxLayout()
            btn_row.setContentsMargins(0, 0, 0, 0)
            btn_row.setSpacing(0)
            for cmd in grp.commands:
                b = self._register_cmd_btn(cmd, compact=False)
                if cmd.id == "formulas.autosum":
                    if b.text():
                        max_lw = max(b.fontMetrics().horizontalAdvance(p) for p in b.text().split("\n"))
                        _set_large_width(b, max(46, max_lw + 22))
                else:
                    b.setProperty("ribbon_fn_lib", True)
                    b.setStyleSheet(self._cmd_btn_style)
                    if b.text():
                        max_lw = max(b.fontMetrics().horizontalAdvance(p) for p in b.text().split("\n"))
                        _set_large_width(b, max(40, max_lw + 8))
                btn_row.addWidget(b)
            grp_layout.addLayout(btn_row, 1)

        elif grp.id == "GroupFormulaAuditing":
            content = QHBoxLayout()
            content.setContentsMargins(0, 0, 0, 0)
            content.setSpacing(2)
            col = QVBoxLayout()
            col.setSpacing(1)
            for cid in ("formulas.trace_precedents", "formulas.trace_dependents", "formulas.remove_arrows"):
                if cid in cmds_by_id:
                    sb = self._make_stacked_btn(cmds_by_id[cid], min_width=102)
                    sb.setProperty("ribbon_stacked_tight", True)
                    sb.setStyleSheet(self._cmd_btn_style)
                    _set_row_size(sb, max(102, sb.fontMetrics().horizontalAdvance(sb.text()) + 29), 21)
                    col.addWidget(sb)
            content.addLayout(col)
            col2 = QVBoxLayout()
            col2.setSpacing(2)
            for cid in ("formulas.show_formulas", "formulas.evaluate_formula"):
                if cid in cmds_by_id:
                    sb = self._make_stacked_btn(cmds_by_id[cid], min_width=96, height=24)
                    sb.setProperty("ribbon_stacked_tight", True)
                    sb.setStyleSheet(self._cmd_btn_style)
                    _set_row_size(sb, max(96, sb.fontMetrics().horizontalAdvance(sb.text()) + 29), 24)
                    col2.addWidget(sb)
            content.addLayout(col2)
            if "formulas.watch_window" in cmds_by_id:
                ww = self._register_cmd_btn(cmds_by_id["formulas.watch_window"], compact=False)
                ww.setProperty("ribbon_fn_lib", True)
                ww.setStyleSheet(self._cmd_btn_style)
                _set_large_width(ww, max(48, max(ww.fontMetrics().horizontalAdvance(p) for p in ww.text().split("\n")) + 10))
                content.addWidget(ww)
            grp_layout.addLayout(content, 1)

        elif grp.id == "GroupCalculation":
            content = QHBoxLayout()
            content.setContentsMargins(0, 0, 0, 0)
            content.setSpacing(2)
            if "formulas.calc_options" in cmds_by_id:
                content.addWidget(self._register_cmd_btn(cmds_by_id["formulas.calc_options"], compact=False))
            col = QVBoxLayout()
            col.setSpacing(2)
            for cid in ("formulas.recalc_now", "formulas.recalc_sheet"):
                if cid in cmds_by_id:
                    sb = self._make_stacked_btn(cmds_by_id[cid], min_width=96, height=24)
                    sb.setProperty("ribbon_stacked_tight", True)
                    sb.setStyleSheet(self._cmd_btn_style)
                    _set_row_size(sb, max(96, sb.fontMetrics().horizontalAdvance(sb.text()) + 29), 24)
                    col.addWidget(sb)
            content.addLayout(col)
            grp_layout.addLayout(content, 1)

        elif grp.id == "GroupGetTransform":
            content = QHBoxLayout()
            content.setContentsMargins(0, 0, 0, 0)
            content.setSpacing(3)
            if "data.get_data" in cmds_by_id:
                content.addWidget(self._register_cmd_btn(cmds_by_id["data.get_data"], compact=False))
            col = QVBoxLayout()
            col.setSpacing(1)
            for cid in ("data.from_csv", "data.from_json_web", "data.queries_pane"):
                if cid in cmds_by_id:
                    col.addWidget(self._make_stacked_btn(cmds_by_id[cid], min_width=102))
            content.addLayout(col)
            if "data.refresh_all" in cmds_by_id:
                content.addWidget(self._register_cmd_btn(cmds_by_id["data.refresh_all"], compact=False))
            grp_layout.addLayout(content, 1)

        elif grp.id == "GroupSortFilter":
            content = QHBoxLayout()
            content.setContentsMargins(0, 0, 0, 0)
            content.setSpacing(2)
            sort_col = QVBoxLayout()
            sort_col.setSpacing(2)
            for cid in ("data.sort_asc", "data.sort_desc"):
                if cid in cmds_by_id:
                    sort_col.addWidget(self._register_cmd_btn(cmds_by_id[cid], compact=True))
            content.addLayout(sort_col)
            for cid in ("data.sort_dialog", "data.filter"):
                if cid in cmds_by_id:
                    content.addWidget(self._register_cmd_btn(cmds_by_id[cid], compact=False))
            flt_col = QVBoxLayout()
            flt_col.setSpacing(2)
            for cid in ("data.filter_clear", "data.filter_reapply"):
                if cid in cmds_by_id:
                    flt_col.addWidget(self._make_stacked_btn(cmds_by_id[cid], min_width=68, height=22))
            content.addLayout(flt_col)
            grp_layout.addLayout(content, 1)

        elif grp.id == "GroupDataTools":
            content = QHBoxLayout()
            content.setContentsMargins(0, 0, 0, 0)
            content.setSpacing(3)
            if "data.text_to_columns" in cmds_by_id:
                content.addWidget(self._register_cmd_btn(cmds_by_id["data.text_to_columns"], compact=False))
            grid = QGridLayout()
            grid.setContentsMargins(0, 0, 0, 0)
            grid.setHorizontalSpacing(4)
            grid.setVerticalSpacing(1)
            rem = [c for c in grp.commands if c.id != "data.text_to_columns"]
            for idx, cmd in enumerate(rem):
                grid.addWidget(self._make_stacked_btn(cmd, min_width=108), idx % 3, idx // 3)
            content.addLayout(grid)
            grp_layout.addLayout(content, 1)

        elif grp.id in ("GroupOutline", "GroupAnalyze"):
            col = QVBoxLayout()
            col.setSpacing(1 if len(grp.commands) >= 3 else 3)
            btn_h = 21 if len(grp.commands) >= 3 else 24
            for cmd in grp.commands:
                col.addWidget(self._make_stacked_btn(cmd, min_width=86, height=btn_h))
            grp_layout.addLayout(col, 1)

        elif grp.id == "GroupScaleToFit":
            col = QVBoxLayout()
            col.setSpacing(1)
            default_labels = {
                "layout.scale_width": tr("Rộng: Tự động", "Width: Automatic", "너비: 자동", lang=self._lang),
                "layout.scale_height": tr("Cao: Tự động", "Height: Automatic", "높이: 자동", lang=self._lang),
                "layout.scale_pct": tr("Tỷ lệ: 100%", "Scale: 100%", "배율: 100%", lang=self._lang),
            }
            for cmd in grp.commands:
                b = self._make_stacked_btn(cmd, min_width=138, height=21)
                init_txt = default_labels.get(cmd.id)
                if init_txt:
                    b.setText(init_txt)
                    _set_row_size(b, max(138, QFontMetrics(b.font()).horizontalAdvance(init_txt) + 34), 21)
                col.addWidget(b)
            grp_layout.addLayout(col, 1)

        elif grp.id in ("GroupComments", "GroupChanges", "GroupInk", "GroupProtect"):
            grid = QGridLayout()
            grid.setContentsMargins(0, 0, 0, 0)
            grid.setHorizontalSpacing(4)
            grid.setVerticalSpacing(2)
            rows_per_col = 3 if len(grp.commands) >= 5 else 2
            btn_h = 21 if rows_per_col == 3 else 24
            for idx, cmd in enumerate(grp.commands):
                grid.addWidget(
                    self._make_stacked_btn(cmd, min_width=88, height=btn_h),
                    idx % rows_per_col,
                    idx // rows_per_col,
                )
            grp_layout.addLayout(grid, 1)

        elif grp.id == "GroupIllustrations":
            content = QHBoxLayout()
            content.setContentsMargins(0, 0, 0, 0)
            content.setSpacing(3)
            if "insert.pictures" in cmds_by_id:
                content.addWidget(self._register_cmd_btn(cmds_by_id["insert.pictures"], compact=False))
            col = QVBoxLayout()
            col.setSpacing(1)
            for cid in ("insert.shapes", "insert.textbox", "insert.camera"):
                if cid in cmds_by_id:
                    col.addWidget(self._make_stacked_btn(cmds_by_id[cid], min_width=82, height=21))
            content.addLayout(col)
            grp_layout.addLayout(content, 1)

        elif grp.id == "GroupSheetOptions":
            grid = QGridLayout()
            grid.setContentsMargins(0, 0, 0, 0)
            grid.setHorizontalSpacing(4)
            grid.setVerticalSpacing(1)
            for col_idx, hdr_key, cids in (
                (0, "ribbon.gridlines_hdr", ("layout.gridlines", "layout.gridlines_print")),
                (1, "ribbon.headings_hdr", ("layout.headings", "layout.headings_print")),
            ):
                hdr_lbl = QLabel(t(hdr_key, lang=self._lang), grp_frame)
                hdr_lbl.setObjectName("ribbonMiniHeader")
                hdr_lbl.setStyleSheet("font-size: 8pt; font-weight: 600; border: none;")
                self._sheet_opt_labels.append((hdr_key, hdr_lbl))
                grid.addWidget(hdr_lbl, 0, col_idx)
                for row_off, (cid, chk_key) in enumerate(zip(cids, ("ribbon.view_chk", "ribbon.print_chk")), start=1):
                    if cid in cmds_by_id:
                        self._checkbox_cmd_ids[cid] = chk_key
                        grid.addWidget(
                            self._make_checkbox_btn(
                                cmds_by_id[cid],
                                display_text=t(chk_key, lang=self._lang),
                                min_width=64,
                                height=20,
                            ),
                            row_off,
                            col_idx,
                        )
            if "layout.rtl" in cmds_by_id:
                grid.addWidget(self._register_cmd_btn(cmds_by_id["layout.rtl"], compact=False), 0, 2, 3, 1)
            grp_layout.addLayout(grid, 1)

        elif grp.id == "GroupShow" and "view.formula_bar" in cmds_by_id:
            col = QVBoxLayout()
            col.setSpacing(1)
            for cid in ("view.gridlines", "view.formula_bar", "view.headings"):
                if cid in cmds_by_id:
                    col.addWidget(self._make_checkbox_btn(cmds_by_id[cid], min_width=92, height=21))
            grp_layout.addLayout(col, 1)

        elif grp.id == "GroupWindow":
            content = QHBoxLayout()
            content.setContentsMargins(0, 0, 0, 0)
            content.setSpacing(2)
            for cid in ("view.new_window", "view.arrange_all", "view.freeze_panes"):
                if cid in cmds_by_id:
                    content.addWidget(self._register_cmd_btn(cmds_by_id[cid], compact=False))
            col = QVBoxLayout()
            col.setSpacing(2)
            for cid in ("view.unfreeze_panes", "view.split"):
                if cid in cmds_by_id:
                    col.addWidget(self._make_stacked_btn(cmds_by_id[cid], min_width=82, height=24))
            content.addLayout(col)
            if "view.switch_windows" in cmds_by_id:
                content.addWidget(self._register_cmd_btn(cmds_by_id["view.switch_windows"], compact=False))
            grp_layout.addLayout(content, 1)

        else:
            btn_row = QHBoxLayout()
            btn_row.setContentsMargins(0, 0, 0, 0)
            btn_row.setSpacing(2)
            for cmd in grp.commands:
                btn_row.addWidget(self._register_cmd_btn(cmd, compact=False))
            grp_layout.addLayout(btn_row, 1)

        _dialog_tabs = {
            "GroupFont": "font",
            "GroupAlignment": "alignment",
            "GroupNumber": "number",
        }
        grp_title = localized_group_label(grp.id, grp.label, self._lang)
        grp_label = QLabel(grp_title, grp_frame)
        grp_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        grp_label.setFixedHeight(16)  # the names of all groups stand on one line
        grp_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR}; font-size: 8pt; border: none;")
        grp_layout.addStretch(0)
        dialog_tab = _dialog_tabs.get(grp.id)
        if dialog_tab is not None:
            footer_row = QHBoxLayout()
            footer_row.setContentsMargins(0, 0, 0, 0)
            footer_row.setSpacing(2)
            footer_row.addWidget(grp_label, 1)
            launcher_btn = QToolButton(grp_frame)
            launcher_btn.setObjectName(f"ribbon_launcher_{dialog_tab}")
            launcher_btn.setFixedSize(13, 12)
            launcher_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            launcher_btn.setIcon(self._make_dialog_launcher_icon())
            launcher_btn.setIconSize(QSize(10, 10))
            launcher_btn.setToolTip(
                tr(f"Định dạng ô: {grp_title} (Ctrl+1)", f"Format Cells: {grp_title} (Ctrl+1)", f"셀 서식: {grp_title} (Ctrl+1)", lang=self._lang)
            )
            launcher_btn.setStyleSheet(
                f"QToolButton {{ background: transparent; border: none; border-radius: 2px; padding: 0px; }}"
                f"QToolButton:hover {{ background-color: {HEADER_ACTIVE_BG_COLOR}; }}"
            )
            launcher_btn.clicked.connect(
                lambda _checked=False, t=dialog_tab: self.dialog_launcher_requested.emit(t)
            )
            if not hasattr(self, "_dialog_launchers"):
                self._dialog_launchers = {}
            self._dialog_launchers[dialog_tab] = launcher_btn
            footer_row.addWidget(launcher_btn, 0, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            grp_layout.addLayout(footer_row)
            self._group_frames.append((grp_frame, grp_label, launcher_btn))
            self._group_meta.append((grp.id, grp_label, launcher_btn))
        else:
            grp_layout.addWidget(grp_label)
            self._group_frames.append((grp_frame, grp_label, None))
            self._group_meta.append((grp.id, grp_label, None))
        return grp_frame

    def _wire_combo_hover_preview(self, combo: QComboBox, emit_cb: Callable[[int], None]) -> None:
        view = combo.view()
        if view is None:
            return
        view.setMouseTracking(True)
        combo.highlighted.connect(lambda idx: emit_cb(idx) if idx >= 0 else None)
        view.entered.connect(lambda midx: emit_cb(midx.row()) if midx.isValid() else None)
        ribbon = self

        class _HidePreviewFilter(QObject):
            def eventFilter(self, obj: object, event: QEvent) -> bool:
                if event.type() in (QEvent.Type.Hide, QEvent.Type.Leave, QEvent.Type.Close):
                    ribbon.font_preview_cleared.emit()
                return False

        filt = _HidePreviewFilter(view)
        view.installEventFilter(filt)

    def _on_font_size_hovered(self, idx: int) -> None:
        val = self.font_size_combo.itemData(idx)
        if val is not None:
            self.font_size_hovered.emit(float(val))

    def _on_font_size_combo_changed(self, _idx: int) -> None:
        val = self.font_size_combo.currentData()
        if val is not None:
            self.font_size_changed.emit(float(val))
        else:
            self._on_font_size_entered()

    def _on_font_size_entered(self) -> None:
        txt = self.font_size_combo.currentText().strip()
        try:
            sz = float(txt)
        except ValueError:
            return
        if 1.0 <= sz <= 409.0:
            self.font_size_changed.emit(sz)

    def _on_number_combo_changed(self, _idx: int) -> None:
        pat = self.number_format_combo.currentData()
        if isinstance(pat, str):
            self.number_format_changed.emit(pat)

    def _create_command_button(
        self,
        cmd: RibbonCommandSpec,
        *,
        light: bool,
        tool_only: bool,
    ) -> QToolButton:
        btn = _RibbonToolButton(self)
        btn.setObjectName(cmd.id)
        btn.setProperty("action", cmd.action)
        btn.setProperty("shortcut_hint", cmd.shortcut)

        if cmd.id in _CHECKABLE_CMD_IDS:
            btn.setCheckable(True)

        icon = self._load_command_icon(cmd, light=light)
        btn.setIcon(icon)
        btn.setIconSize(LARGE_ICON)

        loc_lbl = localized_cmd_label(cmd.id, cmd.label, self._lang)
        tooltip = loc_lbl.replace("\n", " ") if self._lang != "en" else (cmd.tooltip or cmd.label)
        if cmd.shortcut:
            tooltip = f"{tooltip} ({cmd.shortcut})"
        btn.setToolTip(tooltip)

        if not tool_only:
            disp_label = self._format_command_label(cmd.id, loc_lbl)
            btn.setText(disp_label)
            btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
            fm = btn.fontMetrics()
            max_line_w = max(fm.horizontalAdvance(part) for part in disp_label.split("\n"))
            _set_large_width(btn, max(42, max_line_w + 14))
            btn.setFixedHeight(LARGE_BTN_H)

        if cmd.id == "home.format_painter":
            btn.double_clicked.connect(self.format_painter_double_clicked.emit)

        btn.clicked.connect(lambda _checked=False, act=cmd.action: self.command_triggered.emit(act))
        return btn

    @staticmethod
    def _format_command_label(cmd_id: str, raw_label: str) -> str:
        disp_label = raw_label
        if "\n" not in disp_label and " " in disp_label and len(disp_label) >= 14:
            words = disp_label.split(" ")
            if " / " in disp_label:
                disp_label = disp_label.replace(" / ", " /\n", 1)
            elif len(words) >= 3:
                mid = len(disp_label) // 2
                best_idx = min(
                    (i for i, ch in enumerate(disp_label) if ch == " "),
                    key=lambda i: abs(i - mid),
                )
                disp_label = disp_label[:best_idx] + "\n" + disp_label[best_idx + 1 :]
            else:
                disp_label = disp_label.replace(" ", "\n", 1)
        return disp_label

    def _load_command_icon(self, cmd: RibbonCommandSpec, *, light: bool, size: int = 20) -> QIcon:
        pal = getattr(self, "_theme_palette", None) or get_palette()
        cache_key = (cmd.icon or cmd.icon_key or cmd.id, light, size, pal.name)
        cached = self._icon_cache.get(cache_key)
        if cached is not None:
            return cached
        icon: QIcon | None = None
        if cmd.icon:
            candidate = _resolve_spec_relative_path(self._spec, cmd.icon)
            if candidate is not None:
                loaded = QIcon(str(candidate))
                if not loaded.isNull():
                    icon = loaded
        if icon is None:
            icon = make_command_icon(cmd.icon_key or cmd.id, light=light, size=size, theme_name=pal.name)
        self._icon_cache[cache_key] = icon
        return icon

    def set_watch_window_open_provider(self, provider: Callable[[], bool] | None) -> None:
        self._watch_window_open_provider = provider
        self.sync_page_and_protection_state()

    def bind_bridge(self, bridge: WorkbookBridge | None) -> None:
        """Connect QAT Undo/Redo and active cell style sync to ``WorkbookBridge``."""
        for sig, slot in self._bridge_connections:
            try:
                sig.disconnect(slot)  # type: ignore[attr-defined]
            except (RuntimeError, TypeError):
                pass
        self._bridge_connections.clear()

        self._bridge = bridge
        if self._bridge is not None:
            pairs = (
                (self._bridge.undo_state_changed, self.set_undo_redo_enabled),
                (self._bridge.selection_changed, self.sync_active_cell_state),
                (self._bridge.style_changed, lambda _s: self.sync_active_cell_state()),
                (self._bridge.sheet_changed, lambda _s: self.sync_active_cell_state()),
                (self._bridge.options_changed, self.sync_active_cell_state),
                (self._bridge.show_formulas_changed, self.sync_show_formulas),
                (self._bridge.tables_changed, lambda _s: self.sync_active_cell_state()),
                (self._bridge.pivots_changed, lambda _s: self.sync_active_cell_state()),
                (self._bridge.charts_changed, lambda _s: self.sync_active_cell_state()),
                (self._bridge.circle_invalid_changed, lambda _b: self.sync_active_cell_state()),
                (self._bridge.page_setup_changed, lambda _s: self.sync_page_and_protection_state()),
                (self._bridge.view_mode_changed, lambda _s: self.sync_page_and_protection_state()),
                (self._bridge.split_panes_changed, lambda _s: self.sync_page_and_protection_state()),
                (self._bridge.protection_changed, lambda _s: self.sync_page_and_protection_state()),
                (self._bridge.macro_recording_changed, self.sync_macro_recording),
                (self._bridge.track_changes_changed, self.sync_page_and_protection_state),
                (self._bridge.workbook_reset, self.sync_active_cell_state),
            )
            for sig, slot in pairs:
                sig.connect(slot)
                self._bridge_connections.append((sig, slot))
            self.set_undo_redo_enabled(self._bridge.can_undo(), self._bridge.can_redo())
            self.sync_active_cell_state()
            self.sync_macro_recording(self._bridge.is_macro_recording())
        else:
            self.set_undo_redo_enabled(False, False)
            self.sync_macro_recording(False)

    def set_slicer_pivot_resolver(
        self, resolver: Callable[[], dict | None] | None
    ) -> None:
        """Set optional resolver returning the PivotTable targeted by a selected Slicer."""
        self._slicer_pivot_resolver = resolver

    def sync_active_cell_state(self) -> None:
        """Synchronize Home Ribbon controls with the active cell's style."""
        if self._bridge is None:
            return
        r, c = self._bridge.active_cell()
        style = self._bridge.get_cell_style(r, c)
        font = style["font"]
        align = style["alignment"]
        num_fmt = style.get("num_format", "General")

        if hasattr(self, "font_family_combo"):
            with QSignalBlocker(self.font_family_combo):
                fam_name = str(font.get("name", "Calibri"))
                idx = self.font_family_combo.findText(fam_name)
                if idx >= 0:
                    self.font_family_combo.setCurrentIndex(idx)
                else:
                    self.font_family_combo.setCurrentText(fam_name)
        if hasattr(self, "font_size_combo"):
            with QSignalBlocker(self.font_size_combo):
                raw_sz = float(font.get("size", 11.0))
                size_str = str(int(raw_sz)) if raw_sz.is_integer() else f"{raw_sz:g}"
                idx = self.font_size_combo.findText(size_str)
                if idx >= 0:
                    self.font_size_combo.setCurrentIndex(idx)
                else:
                    self.font_size_combo.setCurrentText(size_str)
        if hasattr(self, "number_format_combo"):
            with QSignalBlocker(self.number_format_combo):
                idx = self.number_format_combo.findData(num_fmt)
                if idx >= 0:
                    self.number_format_combo.setCurrentIndex(idx)

        toggle_states = {
            "home.bold": bool(font.get("bold", False)),
            "home.italic": bool(font.get("italic", False)),
            "home.underline": str(font.get("underline", "none")) != "none",
            "home.strikethrough": bool(font.get("strikethrough", False)),
            "home.align_left": align.get("horizontal") == "left",
            "home.align_center": align.get("horizontal") == "center",
            "home.align_right": align.get("horizontal") == "right",
            "home.align_top": align.get("vertical") == "top",
            "home.align_middle": align.get("vertical") == "center",
            "home.align_bottom": align.get("vertical") == "bottom",
            "home.wrap_text": bool(align.get("wrap_text", False)),
            "home.merge_center": self._bridge.merge_containing(r, c) is not None,
            "formulas.show_formulas": bool(self._bridge.show_formulas),
            "formulas.calc_options": self._bridge.get_calc_mode() == "manual",
            "data.circle_invalid": bool(self._bridge.circle_invalid_data),
        }
        active_tbl = self._bridge.get_table_at(r, c)
        if active_tbl is not None:
            toggle_states.update(
                {
                    "table.header_row": bool(active_tbl.get("has_headers", True)),
                    "table.total_row": bool(active_tbl.get("show_totals", False)),
                    "table.banded_rows": bool(active_tbl.get("show_banded_rows", True)),
                    "table.first_column": bool(active_tbl.get("show_first_column", False)),
                    "table.last_column": bool(active_tbl.get("show_last_column", False)),
                }
            )
        active_pt = None
        if self._slicer_pivot_resolver is not None:
            active_pt = self._slicer_pivot_resolver()
        if active_pt is None:
            for pt in self._bridge.list_pivot_tables():
                fp = pt.get("occupied_bounds") or pt.get("location_bounds") or pt.get("footprint")
                if fp and len(fp) == 4 and fp[0] <= r <= fp[2] and fp[1] <= c <= fp[3]:
                    active_pt = pt
                    break
        if active_pt is not None:
            toggle_states.update(
                {
                    "pivot.toggle_row_totals": bool(active_pt.get("row_grand_totals", True)),
                    "pivot.toggle_col_totals": bool(active_pt.get("col_grand_totals", True)),
                    "pivot.repeat_labels": bool(active_pt.get("repeat_all_labels", True)),
                    "pivot.blank_rows": bool(active_pt.get("insert_blank_rows", False)),
                }
            )

        self._set_contextual_tab_visible("TabTableDesign", active_tbl is not None)
        if active_pt is not None:
            self._set_contextual_tab_visible("TabPivotAnalyze", True)
        elif not getattr(self, "_pivot_drawing_selected", False):
            self._set_contextual_tab_visible("TabPivotAnalyze", False)

        for cid, state in toggle_states.items():
            btn = self._command_buttons.raw_get(cid)
            if btn is not None and btn.isCheckable():
                with QSignalBlocker(btn):
                    btn.setChecked(state)
        self.sync_page_and_protection_state()
        self.sync_macro_recording()

    def sync_page_and_protection_state(self) -> None:
        if self._bridge is None:
            return
        ps = self._bridge.get_page_setup()
        opts = ps.get("options", {})
        view_mode = self._bridge.get_view_mode()
        prot = self._bridge.get_protection_status()
        wb_prot = prot.get("workbook_protection") or {}
        sr, sc = self._bridge.get_split_panes()
        states = {
            "layout.gridlines_print": bool(opts.get("gridlines", False)),
            "layout.headings_print": bool(opts.get("headings", False)),
            "layout.gridlines": bool(self._bridge.get_show_gridlines()),
            "view.gridlines": bool(self._bridge.get_show_gridlines()),
            "layout.headings": bool(self._bridge.get_show_headings()),
            "view.headings": bool(self._bridge.get_show_headings()),
            "layout.rtl": bool(self._bridge.get_right_to_left()),
            "view.normal": view_mode == "normal",
            "view.page_break_preview": view_mode == "page_break_preview",
            "view.page_layout": view_mode == "page_layout",
            "view.split": sr > 0 or sc > 0,
            "formulas.watch_window": bool(
                self._watch_window_open_provider()
                if self._watch_window_open_provider is not None
                else False
            ),
            "review.protect_sheet": bool(prot.get("sheet_protected", False)),
            "review.protect_workbook": bool(wb_prot.get("lock_structure", False) or wb_prot.get("lock_windows", False)),
            "review.track_changes": bool(self._bridge.is_change_tracking_enabled()),
        }
        for cid, checked in states.items():
            btn = self._command_buttons.raw_get(cid)
            if btn is not None and btn.isCheckable():
                with QSignalBlocker(btn):
                    btn.setChecked(checked)
                if btn.property("ribbon_checkbox"):
                    self._sync_checkbox_btn_icon(btn, checked)
        fit_page = bool(ps.get("fit_to_page", False))
        fw = int(ps.get("fit_to_width", 0)) if fit_page else 0
        fh = int(ps.get("fit_to_height", 0)) if fit_page else 0
        pct = int(ps.get("scale", 100))
        scale_labels = {
            "layout.scale_width": (
                tr(f"Rộng: {fw} trang", f"Width: {fw} page{'s' if fw > 1 else ''}", f"너비: {fw}페이지", lang=self._lang)
                if fw > 0
                else tr("Rộng: Tự động", "Width: Automatic", "너비: 자동", lang=self._lang)
            ),
            "layout.scale_height": (
                tr(f"Cao: {fh} trang", f"Height: {fh} page{'s' if fh > 1 else ''}", f"높이: {fh}페이지", lang=self._lang)
                if fh > 0
                else tr("Cao: Tự động", "Height: Automatic", "높이: 자동", lang=self._lang)
            ),
            "layout.scale_pct": (
                tr("Tỷ lệ: Vừa", "Scale: Fit", "배율: 맞춤", lang=self._lang)
                if fit_page
                else tr(f"Tỷ lệ: {pct}%", f"Scale: {pct}%", f"배율: {pct}%", lang=self._lang)
            ),
        }
        for sc_id, sc_txt in scale_labels.items():
            sb = self._command_buttons.raw_get(sc_id)
            if sb is not None:
                sb.setText(sc_txt)
                _set_row_size(sb, max(138, QFontMetrics(sb.font()).horizontalAdvance(sc_txt) + 34), 21)
        ps_btn = self._command_buttons.raw_get("review.protect_sheet")
        if ps_btn is not None:
            ps_btn.setText(t("ribbon.unprotect_sheet" if prot.get("sheet_protected") else "ribbon.protect_sheet", lang=self._lang))
            if ps_btn.property("ribbon_stacked"):
                _set_row_size(ps_btn, max(128, ps_btn.sizeHint().width() + 6), int(ps_btn.property("ribbon_stacked_h") or 21))
        self._fit_pages()

    def trigger_command(self, cmd_or_action: str) -> None:
        """Trigger a ribbon or QAT command button by id or action name."""
        self._ensure_tab_for_command(cmd_or_action)
        btn = self._command_buttons.raw_get(cmd_or_action) or self._qat_buttons.get(cmd_or_action)
        if btn is not None:
            btn.click()
            return
        self.command_triggered.emit(cmd_or_action)

    def _set_contextual_tab_visible(self, tab_id: str, visible: bool) -> None:
        meta = self._contextual_buttons.get(tab_id)
        if meta is None:
            return
        t_btn, t_idx, _ = meta
        if visible:
            self._ensure_tab_built(t_idx)
        t_btn.setVisible(bool(visible))
        if not visible and self._stack.currentIndex() == t_idx and self._tab_buttons:
            self._tab_buttons[0].setChecked(True)
            self._stack.setCurrentIndex(0)
        if self.keytips_visible():
            self._position_keytips()

    def set_chart_context(self, visible: bool, *, show_legend: bool = True) -> None:
        """Show or hide the contextual ``TabChartDesign`` ribbon tab."""
        self._set_contextual_tab_visible("TabChartDesign", bool(visible))
        if visible:
            self._ensure_tab_for_command("chart.toggle_legend")
        leg_btn = self._command_buttons.raw_get("chart.toggle_legend")
        if leg_btn is not None and leg_btn.isCheckable():
            with QSignalBlocker(leg_btn):
                leg_btn.setChecked(bool(show_legend))

    def set_object_context(self, kind: str | None) -> None:
        """Show the tab for a selected shape or picture; commands for pictures only work on one."""
        self._set_contextual_tab_visible("TabObjectFormat", kind is not None)
        for cid in ("object.corrections", "object.recolor", "object.transparency", "object.crop", "object.reset"):
            btn = self._command_buttons.raw_get(cid)
            if btn is not None:
                btn.setEnabled(kind == "picture")

    def set_pivot_context(self, visible: bool) -> None:
        """Show or hide the contextual ``TabPivotAnalyze`` ribbon tab (for Slicer/Pivot selection)."""
        self._pivot_drawing_selected = bool(visible)
        if self._bridge is not None:
            r, c = self._bridge.active_cell()
            in_pivot = any(
                fp and len(fp) == 4 and fp[0] <= r <= fp[2] and fp[1] <= c <= fp[3]
                for pt in self._bridge.list_pivot_tables()
                for fp in (pt.get("occupied_bounds") or pt.get("location_bounds") or pt.get("footprint"),)
            )
            self._set_contextual_tab_visible("TabPivotAnalyze", bool(visible or in_pivot))
        else:
            self._set_contextual_tab_visible("TabPivotAnalyze", bool(visible))

    def sync_show_comments(self, enabled: bool) -> None:
        self._cached_show_comments = bool(enabled)
        btn = self._command_buttons.raw_get("review.show_comments")
        if btn is not None and btn.isCheckable():
            with QSignalBlocker(btn):
                btn.setChecked(bool(enabled))

    def sync_review_tools(self, *, track_changes: bool, ink_mode: str) -> None:
        mapping = {
            "review.track_changes": bool(track_changes),
            "review.ink_pen": ink_mode == "pen",
            "review.ink_highlighter": ink_mode == "highlighter",
            "review.ink_eraser": ink_mode == "eraser",
        }
        for cid, checked in mapping.items():
            btn = self._command_buttons.raw_get(cid)
            if btn is not None and btn.isCheckable():
                with QSignalBlocker(btn):
                    btn.setChecked(checked)

    def sync_view_state(
        self,
        *,
        show_gridlines: bool,
        show_headings: bool,
        show_formula_bar: bool,
    ) -> None:
        self._cached_show_formula_bar = bool(show_formula_bar)
        view_states = {
            "view.gridlines": bool(show_gridlines),
            "layout.gridlines": bool(show_gridlines),
            "view.headings": bool(show_headings),
            "layout.headings": bool(show_headings),
            "view.formula_bar": bool(show_formula_bar),
        }
        for cid, state in view_states.items():
            btn = self._command_buttons.raw_get(cid)
            if btn is not None and btn.isCheckable():
                with QSignalBlocker(btn):
                    btn.setChecked(state)
                if btn.property("ribbon_checkbox"):
                    self._sync_checkbox_btn_icon(btn, state)

    def sync_format_painter(self, mode: str) -> None:
        btn = self._command_buttons.raw_get("home.format_painter")
        if btn is not None and btn.isCheckable():
            with QSignalBlocker(btn):
                btn.setChecked(mode != "off")

    def sync_show_formulas(self, enabled: bool) -> None:
        btn = self._command_buttons.raw_get("formulas.show_formulas")
        if btn is not None and btn.isCheckable():
            with QSignalBlocker(btn):
                btn.setChecked(bool(enabled))

    def sync_macro_recording(self, recording: bool | None = None) -> None:
        """Synchronize the Developer ``Record Macro`` toggle button with recording state."""
        active = (
            bool(recording)
            if recording is not None
            else (self._bridge.is_macro_recording() if self._bridge is not None else False)
        )
        btn = self._command_buttons.raw_get("developer.record_macro")
        if btn is not None:
            if btn.isCheckable():
                with QSignalBlocker(btn):
                    btn.setChecked(active)
            btn.setText(t("ribbon.stop_recording" if active else "ribbon.record_macro", lang=self._lang))
            btn.setToolTip(t("ribbon.stop_tip" if active else "ribbon.record_tip", lang=self._lang))

    def set_undo_redo_enabled(self, can_undo: bool, can_redo: bool) -> None:
        """Update enabled state on QAT Undo and Redo buttons."""
        undo_btn = self._qat_buttons.get("qat.undo")
        if undo_btn is not None:
            undo_btn.setEnabled(bool(can_undo))
        redo_btn = self._qat_buttons.get("qat.redo")
        if redo_btn is not None:
            redo_btn.setEnabled(bool(can_redo))

    def is_contextual_tab_visible(self, tab_id: str) -> bool:
        """Return whether the specified contextual tab (e.g. ``TabTableDesign``) is visible."""
        meta = self._contextual_buttons.get(tab_id)
        if meta is None:
            return False
        return bool(meta[0].isVisibleTo(self) if self.isVisible() else not meta[0].isHidden())

    def _on_tab_clicked(self, index: int) -> None:
        if 0 <= index < len(self._all_tab_labels):
            self._ensure_tab_built(index)
            prev_idx = self._stack.currentIndex()
            self._stack.setCurrentIndex(index)
            if index != prev_idx:
                self.tab_changed.emit(self._all_tab_labels[index])

    def tab_labels(self) -> list[str]:
        """Return ordered core Ribbon tab labels."""
        return list(self._tab_labels)

    def current_tab(self) -> str:
        """Return the currently selected Ribbon tab label."""
        idx = self._stack.currentIndex()
        if 0 <= idx < len(self._all_tab_labels):
            return self._all_tab_labels[idx]
        return ""

    def select_tab(self, label: str) -> None:
        """Select a core or visible contextual Ribbon tab by localized label, canonical English label, or tab id."""
        target = label.strip().lower()
        for idx, (tab_spec, tab_label) in enumerate(zip(self._spec.ribbon_tabs, self._tab_labels)):
            if target in (tab_label.lower(), tab_spec.label.lower(), tab_spec.id.lower()):
                self._ensure_tab_built(idx)
                prev_idx = self._stack.currentIndex()
                self._tab_buttons[idx].setChecked(True)
                self._stack.setCurrentIndex(idx)
                if idx != prev_idx:
                    self.tab_changed.emit(tab_label)
                return
        ctx_specs = {t_spec.id: t_spec for t_spec in self._spec.contextual_tabs}
        for tab_id, (t_btn, stack_idx, tab_label) in self._contextual_buttons.items():
            t_spec = ctx_specs.get(tab_id)
            canon = t_spec.label.lower() if t_spec is not None else ""
            if target in (tab_label.lower(), canon, tab_id.lower()) and not t_btn.isHidden():
                self._ensure_tab_built(stack_idx)
                prev_idx = self._stack.currentIndex()
                t_btn.setChecked(True)
                self._stack.setCurrentIndex(stack_idx)
                if stack_idx != prev_idx:
                    self.tab_changed.emit(tab_label)
                return
        raise ValueError(f"Unknown Ribbon tab: {label}")

    def _on_lang_combo_changed(self, _idx: int) -> None:
        code = str(self.lang_combo.currentData() or "vi")
        self.language_changed.emit(code)

    def focus_tell_me(self) -> None:
        """Focus the Office 16 Tell Me command search box (Alt+Q)."""
        if hasattr(self, "tell_me_edit"):
            self.tell_me_edit.setFocus()
            self.tell_me_edit.selectAll()

    @staticmethod
    def _fold_tell_me(text: str) -> str:
        s = text.replace("đ", "d").replace("Đ", "D")
        return "".join(ch for ch in unicodedata.normalize("NFKD", s) if not unicodedata.combining(ch)).lower()

    def _rebuild_tell_me_index(self) -> None:
        self._tell_me_map.clear()
        self._tell_me_haystacks.clear()
        items: list[str] = []
        for tab_idx, tab in enumerate(self._spec.ribbon_tabs):
            tlbl = localized_tab_label(tab.id, tab.label, self._lang)
            for grp in tab.groups:
                for cmd in grp.commands:
                    lbl = localized_cmd_label(cmd.id, cmd.label, self._lang).replace("\n", " ").strip()
                    en_lbl = (cmd.label or "").replace("\n", " ").strip()
                    tip = str(getattr(cmd, "tooltip", "") or "").replace("\n", " ").strip()
                    disp = lbl or en_lbl or tip
                    if not disp:
                        continue
                    entry = f"{disp}  [{tlbl}]"
                    if entry not in self._tell_me_map:
                        self._tell_me_map[entry] = (cmd.id, tab_idx)
                        self._tell_me_haystacks[entry] = self._fold_tell_me(
                            f"{entry} {en_lbl} {tip} {cmd.id.replace('_', ' ')}"
                        )
                        items.append(entry)
        self._tell_me_model.setStringList(items)

    def search_commands(self, query: str) -> list[tuple[str, str]]:
        """Return matching ``(cmd_id, display_label)`` entries for Tell Me command search."""
        q = query.strip().lower()
        if not q:
            return []
        qf = self._fold_tell_me(q)
        return [
            (info[0], lbl)
            for lbl, info in self._tell_me_map.items()
            if q in lbl.lower() or qf in self._tell_me_haystacks.get(lbl, "")
        ]

    def execute_tell_me_query(self, query: str) -> str | None:
        """Execute exact or first matching Excel Ribbon command (localized, accent-folded, or English)."""
        q = query.strip()
        if not q:
            return None
        info = self._tell_me_map.get(q)
        if info is None:
            ql = q.lower()
            qf = self._fold_tell_me(q)
            info = next((v for k, v in self._tell_me_map.items() if ql in k.lower()), None)
            if info is None:
                info = next(
                    (v for k, v in self._tell_me_map.items() if qf in self._tell_me_haystacks.get(k, "")),
                    None,
                )
        if info is None:
            return None
        cmd_id, tab_idx = info
        if 0 <= tab_idx < len(self._tab_buttons):
            self._tab_buttons[tab_idx].setChecked(True)
            self._on_tab_clicked(tab_idx)
        self.trigger_command(cmd_id)
        return cmd_id

    def _on_tell_me_activated(self, text: str) -> None:
        self.execute_tell_me_query(text)
        self.tell_me_edit.clear()

    def _on_tell_me_return(self) -> None:
        if self.execute_tell_me_query(self.tell_me_edit.text()):
            self.tell_me_edit.clear()

    def apply_language(self, lang: str) -> None:
        """Retranslate Ribbon chrome, tabs, groups, presets, and built buttons live."""
        self._lang = normalize_language(lang)
        if hasattr(self, "tell_me_edit"):
            self.tell_me_edit.setPlaceholderText(
                tr("Tìm lệnh (Alt+Q)...", "Tell me (Alt+Q)...", "실행할 작업 (Alt+Q)...", lang=self._lang)
            )
            self._rebuild_tell_me_index()
        if hasattr(self, "lang_combo"):
            with QSignalBlocker(self.lang_combo):
                idx = self.lang_combo.findData(self._lang)
                if idx >= 0:
                    self.lang_combo.setCurrentIndex(idx)
            self.lang_combo.setToolTip(t("ribbon.lang_tip", lang=self._lang))
        self.file_button.setText(t("ribbon.file", lang=self._lang))
        self.file_button.setToolTip(t("ribbon.file_tip", lang=self._lang))
        self.qat_customize_btn.setToolTip(t("ribbon.qat_tip", lang=self._lang))
        self.collapse_btn.setToolTip(
            t("ribbon.expand" if self._collapsed else "ribbon.collapse", lang=self._lang)
        )

        self._tab_labels = [
            localized_tab_label(tab.id, tab.label, self._lang) for tab in self._spec.ribbon_tabs
        ]
        for idx, lbl in enumerate(self._tab_labels):
            if idx < len(self._tab_buttons):
                self._tab_buttons[idx].setText(lbl)
                self._all_tab_labels[idx] = lbl

        base_idx = len(self._spec.ribbon_tabs)
        for c_off, tab in enumerate(self._spec.contextual_tabs):
            ctx_lbl = localized_tab_label(tab.id, tab.label, self._lang)
            stack_idx = base_idx + c_off
            if stack_idx < len(self._all_tab_labels):
                self._all_tab_labels[stack_idx] = ctx_lbl
            if tab.id in self._contextual_buttons:
                btn_c, s_i, _old = self._contextual_buttons[tab.id]
                btn_c.setText(ctx_lbl)
                self._contextual_buttons[tab.id] = (btn_c, s_i, ctx_lbl)

        for grp_id, grp_lbl, launcher in self._group_meta:
            new_grp_txt = localized_group_label(grp_id, grp_lbl.text(), self._lang)
            grp_lbl.setText(new_grp_txt)
            if launcher is not None:
                launcher.setToolTip(
                    tr(f"Định dạng ô: {new_grp_txt} (Ctrl+1)", f"Format Cells: {new_grp_txt} (Ctrl+1)", f"셀 서식: {new_grp_txt} (Ctrl+1)", lang=self._lang)
                )

        for hdr_key, hdr_lbl in self._sheet_opt_labels:
            hdr_lbl.setText(t(hdr_key, lang=self._lang))

        if hasattr(self, "number_format_combo"):
            cur_idx = self.number_format_combo.currentIndex()
            with QSignalBlocker(self.number_format_combo):
                self.number_format_combo.clear()
                for label, pat in localized_number_presets(self._lang):
                    self.number_format_combo.addItem(label, pat)
                if 0 <= cur_idx < self.number_format_combo.count():
                    self.number_format_combo.setCurrentIndex(cur_idx)

        for qbtn_spec in self._qat_menu_items:
            qbtn = self._qat_buttons.get(qbtn_spec.id)
            if qbtn is not None:
                qlbl = localized_cmd_label(qbtn_spec.id, qbtn_spec.label, self._lang).replace("\n", " ")
                qbtn.setToolTip(f"{qlbl} ({qbtn_spec.shortcut})" if qbtn_spec.shortcut else qlbl)

        for cmd_id, btn in list(dict.items(self._command_buttons)):
            spec = self._cmd_specs_by_id.get(cmd_id)
            if spec is None:
                continue
            loc_lbl = localized_cmd_label(cmd_id, spec.label, self._lang)
            tip = loc_lbl.replace("\n", " ") if self._lang != "en" else (spec.tooltip or spec.label)
            if spec.shortcut:
                tip = f"{tip} ({spec.shortcut})"
            btn.setToolTip(tip)

            if cmd_id in self._checkbox_cmd_ids:
                chk_txt = t(self._checkbox_cmd_ids[cmd_id], lang=self._lang)
                btn.setText(chk_txt)
                min_w = int(btn.property("ribbon_stacked_min_w") or 64)
                cur_h = int(btn.property("ribbon_stacked_h") or 20)
                _set_row_size(btn, max(min_w, QFontMetrics(btn.font()).horizontalAdvance(chk_txt) + 30), cur_h)
            elif bool(btn.property("ribbon_checkbox")):
                btn.setText(loc_lbl)
                min_w = int(btn.property("ribbon_stacked_min_w") or 92)
                cur_h = int(btn.property("ribbon_stacked_h") or 21)
                _set_row_size(btn, max(min_w, QFontMetrics(btn.font()).horizontalAdvance(loc_lbl) + 30), cur_h)
            elif bool(btn.property("ribbon_stacked")):
                btn.setText(loc_lbl)
                min_w = int(btn.property("ribbon_stacked_min_w") or 86)
                cur_h = int(btn.property("ribbon_stacked_h") or 21)
                menu_extra = 12 if (bool(btn.property("has_split_menu")) or btn.menu() is not None) else 0
                pad = (29 if bool(btn.property("ribbon_stacked_tight")) else 36) + menu_extra
                _set_row_size(btn, max(min_w, QFontMetrics(btn.font()).horizontalAdvance(loc_lbl) + pad), cur_h)
            elif not bool(btn.property("ribbon_compact")):
                disp = self._format_command_label(cmd_id, loc_lbl)
                btn.setText(disp)
                fm = btn.fontMetrics()
                max_lw = max(fm.horizontalAdvance(part) for part in disp.split("\n"))
                if cmd_id == "formulas.autosum":
                    _set_large_width(btn, max(46, max_lw + 26))
                elif bool(btn.property("ribbon_fn_lib")):
                    _set_large_width(btn, max(40, max_lw + 10))
                else:
                    _set_large_width(btn, max(42, max_lw + 14))
                    if bool(btn.property("has_split_menu")) or btn.menu() is not None:
                        pad = 24 if btn.popupMode() == QToolButton.ToolButtonPopupMode.InstantPopup else 28
                        _set_large_width(btn, max(_narrow_width(btn), max_lw + pad))

        self.sync_page_and_protection_state()
        self._fit_pages()
        self.sync_macro_recording()
        if self.keytips_visible():
            self._position_keytips()

    @staticmethod
    def _use_page_widths(page: QWidget, wide: bool) -> int:
        """Switch every control of ``page`` to its narrow or wide width; returns the width the page needs."""
        for child in page.findChildren(QWidget):
            widths = child.property("ribbon_widths")
            if widths:
                (child.setFixedWidth if widths[2] else child.setMinimumWidth)(widths[1 if wide else 0])
        for frame in page.findChildren(QFrame, options=Qt.FindChildOption.FindDirectChildrenOnly):
            frame.layout().invalidate()
            frame.layout().activate()
        page.layout().invalidate()
        page.layout().activate()
        return page.layout().minimumSize().width()

    def _fit_pages(self, *, measure: bool = True) -> None:
        """Use the wide buttons on every page the window has room for, the narrow ones on the others."""
        room = self.width() - 8  # the margins of the Ribbon body
        for idx in sorted(self._built_tabs):
            page, _layout = self._tab_pages[idx]
            if measure or idx not in self._page_needs:
                narrow = self._use_page_widths(page, False)
                self._stack.narrow_widths[idx] = narrow
                self._page_needs[idx] = self._use_page_widths(page, True)
                self._wide_pages.add(idx)
            wide = room >= self._page_needs[idx]
            if wide != (idx in self._wide_pages):
                self._use_page_widths(page, wide)
                (self._wide_pages.add if wide else self._wide_pages.discard)(idx)
        if measure:
            self._stack.updateGeometry()

    def max_tab_content_width(self) -> int:
        """Build all tabs and return the width the widest tab needs with its narrow buttons."""
        self.ensure_all_tabs_built()
        widths = [self._stack.narrow_widths[i] for i in range(len(self._spec.ribbon_tabs))]
        return max(widths) if widths else 0

    def is_collapsed(self) -> bool:
        """Return whether the Ribbon command toolbar body is collapsed."""
        return self._collapsed

    @staticmethod
    def _make_collapse_icon(down: bool, color: str = "#FFFFFF") -> QIcon:
        pm = QPixmap(24, 24)
        pm.fill(Qt.GlobalColor.transparent)
        pm.setDevicePixelRatio(2.0)
        painter = QPainter(pm)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setPen(QPen(QColor(color), 1.4, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
        if down:
            painter.drawPolyline(QPolygonF([QPointF(2.5, 4.5), QPointF(6.0, 8.2), QPointF(9.5, 4.5)]))
        else:
            painter.drawPolyline(QPolygonF([QPointF(2.5, 8.2), QPointF(6.0, 4.5), QPointF(9.5, 8.2)]))
        painter.end()
        return QIcon(pm)

    def set_collapsed(self, collapsed: bool) -> None:
        """Collapse or expand the Ribbon command toolbar body."""
        target = bool(collapsed)
        if target == self._collapsed:
            return
        self._collapsed = target
        self._body.setVisible(not target)
        pal = getattr(self, "_theme_palette", None) or get_palette()
        self.collapse_btn.setIcon(self._make_collapse_icon(down=target, color=pal.ribbon_header_fg))
        self.collapse_btn.setToolTip(t("ribbon.expand" if target else "ribbon.collapse", lang=self._lang))
        self.adjustSize()
        self.updateGeometry()

    def command_button(self, cmd_id: str) -> QToolButton | None:
        """Return the Ribbon command ``QToolButton`` for ``cmd_id``."""
        self._ensure_tab_for_command(cmd_id)
        return self._command_buttons.get(cmd_id)

    @staticmethod
    def _make_qat_chevron_icon(color: str = "#FFFFFF") -> QIcon:
        pm = QPixmap(24, 24)
        pm.fill(Qt.GlobalColor.transparent)
        pm.setDevicePixelRatio(2.0)
        painter = QPainter(pm)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setPen(QPen(QColor(color), 1.3, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
        painter.drawLine(QPointF(2.5, 3.0), QPointF(9.5, 3.0))
        painter.drawPolyline(QPolygonF([QPointF(3.0, 5.5), QPointF(6.0, 8.8), QPointF(9.0, 5.5)]))
        painter.end()
        return QIcon(pm)

    def set_qat_command_visible(self, cmd_id: str, visible: bool) -> bool:
        """Show or hide an optional or standard QAT button by command id."""
        btn = self._qat_buttons.get(cmd_id)
        if btn is None:
            return False
        btn.setVisible(bool(visible))
        return True

    def qat_command_visible(self, cmd_id: str) -> bool:
        """Return whether QAT command ``cmd_id`` is configured visible."""
        btn = self._qat_buttons.get(cmd_id)
        return bool(btn is not None and not btn.isHidden())

    def _build_qat_customize_menu(self, menu: QMenu) -> None:
        menu.setToolTipsVisible(True)
        for cmd in self._qat_menu_items:
            act = menu.addAction(localized_cmd_label(cmd.id, cmd.label, self._lang).replace("\n", " "))
            act.setCheckable(True)
            act.setChecked(self.qat_command_visible(cmd.id))
            act.triggered.connect(
                lambda checked=False, cid=cmd.id: self.set_qat_command_visible(cid, bool(checked))
            )
        menu.addSeparator()
        collapse_act = menu.addAction(
            t("ribbon.expand_menu" if self._collapsed else "ribbon.collapse_menu", lang=self._lang)
        )
        collapse_act.setCheckable(True)
        collapse_act.setChecked(self._collapsed)
        collapse_act.triggered.connect(lambda checked=False: self.set_collapsed(bool(checked)))

    def qat_button(self, cmd_id: str) -> QToolButton | None:
        """Return the Quick Access Toolbar ``QToolButton`` for ``cmd_id``."""
        return self._qat_buttons.get(cmd_id)

    @staticmethod
    def _make_dialog_launcher_icon(color: str | None = None) -> QIcon:
        pm = QPixmap(20, 20)
        pm.fill(Qt.GlobalColor.transparent)
        pm.setDevicePixelRatio(2.0)
        painter = QPainter(pm)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        pen = QPen(QColor(color or _ui_theme.SUBTLE_TEXT_COLOR), 1.15, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
        painter.setPen(pen)
        painter.drawPolyline(QPolygonF([QPointF(1.5, 6.5), QPointF(1.5, 1.5), QPointF(6.5, 1.5)]))
        painter.drawLine(QPointF(4.0, 4.0), QPointF(8.5, 8.5))
        painter.drawPolyline(QPolygonF([QPointF(5.5, 8.5), QPointF(8.5, 8.5), QPointF(8.5, 5.5)]))
        painter.end()
        return QIcon(pm)

    def dialog_launcher_button(self, dialog_tab: str) -> QToolButton | None:
        """Return the footer ``↘`` dialog launcher button for ``font``, ``alignment``, or ``number``."""
        if self._tab_labels:
            self._ensure_tab_built(0)
        return getattr(self, "_dialog_launchers", {}).get(dialog_tab.lower())

    def _keytip_targets(self) -> dict[str, tuple[QToolButton, Callable[[], None]]]:
        core_keys = {
            "TabHome": "H",
            "TabInsert": "N",
            "TabPageLayout": "P",
            "TabFormulas": "M",
            "TabData": "A",
            "TabReview": "R",
            "TabView": "W",
            "TabDeveloper": "L",
        }
        targets: dict[str, tuple[QToolButton, Callable[[], None]]] = {
            "F": (self.file_button, self.file_clicked.emit)
        }
        for idx, (tab_spec, label) in enumerate(zip(self._spec.ribbon_tabs, self._tab_labels)):
            if idx < len(self._tab_buttons):
                key = core_keys.get(tab_spec.id)
                if key:
                    targets[key] = (
                        self._tab_buttons[idx],
                        lambda lbl=label: self.select_tab(lbl),
                    )
        for _tab_id, (t_btn, _sidx, tab_label) in self._contextual_buttons.items():
            if not t_btn.isHidden() and "J" not in targets:
                targets["J"] = (t_btn, lambda lbl=tab_label: self.select_tab(lbl))
        return targets

    def keytips_visible(self) -> bool:
        """Return whether the Ribbon Alt-KeyTips overlay badges are currently shown."""
        return bool(getattr(self, "_keytips_visible", False))

    def keytip_badges(self) -> dict[str, QLabel]:
        """Return visible KeyTip pill ``QLabel`` widgets keyed by KeyTip character."""
        if not self.keytips_visible():
            return {}
        return dict(getattr(self, "_keytip_badges", {}))

    def _clear_keytip_badges(self) -> None:
        badges = getattr(self, "_keytip_badges", {})
        for badge in badges.values():
            try:
                badge.hide()
                badge.deleteLater()
            except RuntimeError:
                pass
        self._keytip_badges = {}

    def _position_keytips(self) -> None:
        self._clear_keytip_badges()
        if not getattr(self, "_keytips_visible", False):
            return
        strip = self._tab_strip
        if strip.layout() is not None:
            strip.layout().activate()
        badges: dict[str, QLabel] = {}
        for key, (btn, _action) in self._keytip_targets().items():
            badge = QLabel(key, strip)
            badge.setObjectName(f"ribbon_keytip_{key}")
            badge.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
            badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
            badge.setStyleSheet(
                "QLabel { background-color: #262626; color: #FFFFFF; border: 1px solid #595959;"
                " border-radius: 2px; font-size: 7pt; font-weight: 700; padding: 0px 3px; }"
            )
            badge.adjustSize()
            geom = btn.geometry()
            bx = max(0, min(max(0, strip.width() - badge.width()), geom.center().x() - badge.width() // 2))
            by = max(1, geom.bottom() - badge.height() + 2)
            badge.move(bx, by)
            badge.show()
            badge.raise_()
            badges[key] = badge
        self._keytip_badges = badges

    def set_keytips_visible(self, visible: bool) -> None:
        """Show or hide Ribbon KeyTip overlay badges."""
        target = bool(visible)
        prev = self.keytips_visible()
        self._keytips_visible = target
        if target:
            self._position_keytips()
        else:
            self._clear_keytip_badges()
        if target != prev:
            self.keytips_visible_changed.emit(target)

    def toggle_keytips(self) -> None:
        """Toggle visibility of Ribbon KeyTip badges (Alt single-tap / F10)."""
        self.set_keytips_visible(not self.keytips_visible())

    def activate_keytip(self, key_text: str) -> bool:
        """Activate a Ribbon KeyTip character and dismiss KeyTips overlay if matched."""
        key = key_text.strip().upper()
        if not key or not self.keytips_visible():
            return False
        targets = self._keytip_targets()
        entry = targets.get(key)
        if entry is None:
            return False
        self.set_keytips_visible(False)
        entry[1]()
        return True

    def showEvent(self, event) -> None:  # type: ignore[override]
        super().showEvent(event)
        self._fit_pages()

    def resizeEvent(self, event) -> None:  # type: ignore[override]
        super().resizeEvent(event)
        if event.oldSize().width() != event.size().width():
            self._fit_pages(measure=False)
        if self.keytips_visible():
            self._position_keytips()
