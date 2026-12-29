"""Main Excel desktop shell window composing Backstage, Ribbon, FormulaBar, Grid, SheetTabs, and StatusBar."""

from __future__ import annotations

from datetime import date, datetime
import importlib
import json
import math
import os
from pathlib import Path
import re
import socket
import sys
import threading
import time
from typing import TYPE_CHECKING, Any, Callable

from PySide6.QtCore import QEvent, QPoint, QRect, Qt, QTimer
from PySide6.QtGui import QCloseEvent, QColor, QGuiApplication, QKeyEvent, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPushButton,
    QStackedWidget,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel_core import MAX_COLS, MAX_ROWS, PyWorkbook

from hms_excel.bridge import (
    VbaEventCancelledError,
    WorkbookBridge,
    col_to_letters,
    coord_to_a1,
    parse_a1_or_range,
)
from hms_excel.collab.lan_share import (
    canonical_path_key,
    is_lan_shareable_workbook,
    is_lock_alive,
    is_network_path,
    pick_best_connect_url,
    read_sidecar_lock,
)
from hms_excel.spec_loader import ExcelUiSpec, SpecLoader
from hms_excel.format_loss import describe, lost_content
from hms_excel.i18n import get_language, normalize_language, set_language, t, tr
from hms_excel.ui import localize
from hms_excel.ui.accessibility import install_ui_accessibility, notify_ui_accessibility
from hms_excel.ui.object_format import ObjectFormat
from hms_excel.ui.formula_bar import MODERN_FORMULA_FUNCTIONS, FormulaBar
from hms_excel.ui.formula_editing import is_formula_point_position
from hms_excel.ui.grid_canvas import GridCanvas
from hms_excel.ui.ribbon import ExcelRibbon
from hms_excel.ui.rich_text import same_runs
from hms_excel.ui.sheet_tabs import SheetTabBar
from hms_excel.ui.status_bar import ExcelStatusBar, ZoomDialog
from hms_excel.ui.theme import get_palette, normalize_theme_name, set_theme
from hms_excel.ui.user_entry import date_to_serial, entry_locale, format_date, formula_from_user
from hms_excel.ui.window_chrome import handle_win32_nchittest

if TYPE_CHECKING:
    from hms_excel.collab import CoAuthorController
    from hms_excel.runtime_paths import RuntimePaths
    from hms_excel.ui.backstage import BackstageView
    from hms_excel.ui.dialogs import (
        AccessibilityCheckerDialog,
        AllowEditRangesDialog,
        ArrangeWindowsDialog,
        AutomationConsoleDialog,
        ChartDialog,
        CoAuthorTrackChangesDialog,
        CommentDialog,
        ConditionalFormattingDialog,
        ConsolidateDialog,
        CreateTableDialog,
        CsvImportDialog,
        CustomViewsDialog,
        DataAnalysisDialog,
        DataModelDialog,
        DataTableDialog,
        DataValidationDialog,
        DigitalSignaturesDialog,
        DocumentInspectorDialog,
        EditLinksDialog,
        EncryptWorkbookDialog,
        EvaluateFormulaDialog,
        FindReplaceDialog,
        ForecastSheetDialog,
        FormatCellsDialog,
        GoalSeekDialog,
        GoToSpecialDialog,
        HelpDialog,
        HyperlinkDialog,
        InsertFunctionDialog,
        NameManagerDialog,
        OfficeJsTaskPane,
        PageSetupDialog,
        PasswordPromptDialog,
        PasteSpecialDialog,
        PivotBuilderPane,
        PowerQueryDialog,
        PrintPreviewDialog,
        ProtectSheetDialog,
        ProtectWorkbookDialog,
        QueriesConnectionsDialog,
        RecalcDiagnosticsDialog,
        RemoveDuplicatesDialog,
        ScenarioManagerDialog,
        ShapeEditDialog,
        SolverDialog,
        SortDialog,
        SparklineDialog,
        SubtotalDialog,
        TextToColumnsDialog,
        ThreadedCommentsDialog,
        VbaInspectorDialog,
        WatchWindowDialog,
        XllManagerDialog,
    )


def _dialogs() -> Any:
    return importlib.import_module("hms_excel.ui.dialogs")


def _adjust_decimal_places(fmt: str, delta: int) -> str:
    """Increment or decrement decimal places in common numeric Excel formats."""
    if not fmt or fmt == "General":
        return "0.0" if delta > 0 else "0"

    def _bump_zero_run(match: re.Match[str]) -> str:
        zeros = match.group(1)
        new_len = max(0, min(10, len(zeros) + delta))
        return ("." + "0" * new_len) if new_len > 0 else ""

    if "." in fmt:
        updated, count = re.subn(r"\.(0+)", _bump_zero_run, fmt, count=1)
        if count > 0:
            return updated
    if delta > 0:
        if "%" in fmt:
            return fmt.replace("%", ".0%", 1)
        if "0" in fmt:
            return re.sub(r"0", "0.0", fmt, count=1)
    return fmt

WRITABLE_SUFFIXES = (
    ".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb", ".xls", ".ods", ".csv", ".tsv", ".txt",
)


class ExcelMainWindow(QMainWindow):
    """Top-level HMS-ECELL window integrating Backstage, 9-tab Ribbon, Grid, and Dialogs."""

    def __init__(
        self,
        workbook: PyWorkbook | None = None,
        spec: ExcelUiSpec | None = None,
        parent: QWidget | None = None,
        *,
        user_data_dir: Path | str | None = None,
        runtime_paths: RuntimePaths | None = None,
        bridge: WorkbookBridge | None = None,
        window_group: list[ExcelMainWindow] | None = None,
        lang: str | None = None,
    ) -> None:
        super().__init__(parent)
        self.spec = spec if spec is not None else SpecLoader.default()
        self._user_data_dir: Path | None = (
            Path(user_data_dir) if user_data_dir is not None else None
        )
        self._runtime_paths: RuntimePaths | None = runtime_paths
        if runtime_paths is not None:
            mode_tag = "Portable" if runtime_paths.portable else "Installed"
            self._storage_mode_text: str | None = f"{mode_tag} ({runtime_paths.data_dir})"
            self._recovery_dir: Path | None = runtime_paths.recovery_dir
        elif self._user_data_dir is not None:
            ud_resolved = self._user_data_dir
            is_port = ud_resolved.name == "portable_data" or (ud_resolved.parent / ".portable").exists()
            self._storage_mode_text = f"{'Portable' if is_port else 'Custom'} ({ud_resolved})"
            self._recovery_dir = ud_resolved / "recovery"
        else:
            self._storage_mode_text = None
            self._recovery_dir = None
        recent_path = (
            self._user_data_dir / "recent_files.json"
            if self._user_data_dir is not None
            else None
        )
        self._window_group: list[ExcelMainWindow] = (
            window_group if window_group is not None else []
        )
        if self not in self._window_group:
            self._window_group.append(self)
        self.bridge = (
            bridge
            if bridge is not None
            else WorkbookBridge(
                workbook if workbook is not None else PyWorkbook(),
                parent=self,
                recent_files_path=recent_path,
            )
        )
        if bridge is not None and self.bridge.parent() is None:
            self.bridge.setParent(self)
        self.bridge.set_vba_input_box_handler(self._handle_vba_input_box)
        self._vba_input_box_prompt_handler: Callable[[str, str, str], str | None] | None = None
        self._collab_controller: CoAuthorController | None = None
        self._collab_connections: list[tuple[Any, Any]] = []
        self._autorecover_manager: Any = None
        self._autorecover_timer: QTimer | None = None
        install_ui_accessibility()
        prefs = self._load_ui_prefs()
        if lang is not None:
            self._lang: str = normalize_language(lang)
        elif os.environ.get("HMS_ESUITE_LANG") or os.environ.get("HMS_ECELL_LANG"):
            self._lang = get_language(self._runtime_paths)
        elif isinstance(prefs.get("language"), str) and prefs.get("language"):
            self._lang = normalize_language(str(prefs["language"]))
        else:
            self._lang = get_language(self._runtime_paths)
        self._office_theme: str = normalize_theme_name(prefs.get("office_theme"))
        self._autorecover_enabled: bool = bool(prefs.get("autorecover_enabled", True))
        try:
            ar_min = int(prefs.get("autorecover_interval_minutes", 10))
        except (TypeError, ValueError):
            ar_min = 10
        self._autorecover_interval_min: int = max(1, min(120, ar_min))
        set_theme(self._office_theme)

        self.ribbon = ExcelRibbon(spec=self.spec, bridge=self.bridge, parent=self, lang=self._lang)
        self.grid_canvas = GridCanvas(self.bridge, parent=self)
        self.ribbon.set_slicer_pivot_resolver(self._selected_slicer_target_pivot)
        self.formula_bar = FormulaBar(
            parent=self,
            bridge=self.bridge,
            grid_canvas=self.grid_canvas,
            function_names_loader=lambda: sorted(
                set(self.spec.worksheet_function_names()) | set(MODERN_FORMULA_FUNCTIONS)
            ),
            lang=self._lang,
        )
        self.sheet_tabs = SheetTabBar(self.bridge, parent=self, lang=self._lang)
        self.sheet_tabs.before_switch = self._dismiss_inline_editor
        self.status_bar = ExcelStatusBar(
            bridge=self.bridge,
            grid_canvas=self.grid_canvas,
            parent=self,
            lang=self._lang,
        )
        self._backstage: BackstageView | None = None
        self._backstage_placeholder = QWidget(self)

        self._format_dialog: FormatCellsDialog | None = None
        self._find_dialog: FindReplaceDialog | None = None
        self._goto_dialog: GoToSpecialDialog | None = None
        self._csv_dialog: CsvImportDialog | None = None
        self._ttc_dialog: TextToColumnsDialog | None = None
        self._name_manager_dialog: NameManagerDialog | None = None
        self._eval_formula_dialog: EvaluateFormulaDialog | None = None
        self._create_table_dialog: CreateTableDialog | None = None
        self._sort_dialog: SortDialog | None = None
        self._cf_dialog: ConditionalFormattingDialog | None = None
        self._dv_dialog: DataValidationDialog | None = None
        self._goal_seek_dialog: GoalSeekDialog | None = None
        self._data_table_dialog: DataTableDialog | None = None
        self._scenario_dialog: ScenarioManagerDialog | None = None
        self._consolidate_dialog: ConsolidateDialog | None = None
        self._forecast_dialog: ForecastSheetDialog | None = None
        self._edit_links_dialog: EditLinksDialog | None = None
        self._remove_dups_dialog: RemoveDuplicatesDialog | None = None
        self._subtotal_dialog: SubtotalDialog | None = None
        self._pq_dialog: PowerQueryDialog | None = None
        self._queries_dialog: QueriesConnectionsDialog | None = None
        self._solver_dialog: SolverDialog | None = None
        self._toolpak_dialog: DataAnalysisDialog | None = None
        self._automation_console_dialog: AutomationConsoleDialog | None = None
        self._vba_inspector_dialog: VbaInspectorDialog | None = None
        self._xll_manager_dialog: XllManagerDialog | None = None
        self._officejs_pane_dialog: OfficeJsTaskPane | None = None
        self._recalc_diagnostics_dialog: RecalcDiagnosticsDialog | None = None
        self._threaded_comments_dialog: ThreadedCommentsDialog | None = None
        self._coauthor_dialog: CoAuthorTrackChangesDialog | None = None
        self._document_inspector_dialog: DocumentInspectorDialog | None = None
        self._digital_signatures_dialog: DigitalSignaturesDialog | None = None
        self._accessibility_dialog: AccessibilityCheckerDialog | None = None
        self._insert_fn_dialog: InsertFunctionDialog | None = None
        self._table_prompt_dialog: QInputDialog | None = None
        self._dimension_prompt_dialog: QInputDialog | None = None
        self._page_setup_dialog: PageSetupDialog | None = None
        self._print_preview_dialog: PrintPreviewDialog | None = None
        self._protect_sheet_dialog: ProtectSheetDialog | None = None
        self._protect_workbook_dialog: ProtectWorkbookDialog | None = None
        self._encrypt_workbook_dialog: EncryptWorkbookDialog | None = None
        self._allow_edit_ranges_dialog: AllowEditRangesDialog | None = None
        self._zoom_dialog: ZoomDialog | None = None
        self._hyperlink_dialog: HyperlinkDialog | None = None
        self._paste_special_dialog: PasteSpecialDialog | None = None
        self._help_dialog: HelpDialog | None = None
        self._custom_views_dialog: CustomViewsDialog | None = None
        self._watch_window_dialog: WatchWindowDialog | None = None
        self._arrange_windows_dialog: ArrangeWindowsDialog | None = None
        self._cell_styles_menu: QMenu | None = None
        self._cells_insert_menu: QMenu | None = None
        self._cells_delete_menu: QMenu | None = None
        self._password_prompt_handler: Callable[[str, str], str | None] | None = None
        self._unsaved_prompt_handler: Callable[[str], str] | None = None
        self._shared_open_handler: Callable[[Path, Any, bool], str] | None = None
        self._access_approval_handler: Callable[[str, str, str], tuple[str, bool]] | None = None
        self._lan_path_detector: Callable[[Path], bool] | None = None
        self._auto_share_network_files: bool = True
        self._lan_read_only_path: str | None = None
        self._lan_read_only_mtime: float = 0.0
        self._lan_read_only_host_name: str = ""
        self._lan_failover_ready: bool = False
        self._lan_reload_available: bool = False
        self._lan_approval_dialog_open: bool = False
        self._lan_watch_probe_inflight: bool = False
        self._lan_watch_probe_gen: int = 0
        self._lan_guest_save_error: str | None = None
        self._lan_status_text: str = "Cá nhân (Chưa chia sẻ LAN)"
        self._lan_watch_timer = QTimer(self)
        self._lan_watch_timer.setInterval(3000)
        self._lan_watch_timer.timeout.connect(self._on_lan_watch_tick)
        self._bypass_unsaved_prompt: bool = False
        self._format_loss_handler: Callable[[str, list[str]], str] | None = None
        self._accepted_loss: tuple[str, tuple[str, ...]] | None = None
        self._active_fill_rgb: int | None = 0xFFE699
        self._active_font_rgb: int | None = 0xC00000
        self._active_border_preset: str = "all"
        self._last_shape_preset: str = "roundRect"
        self._last_shape_label: str = "Shape"
        self._fill_series_dialog: Any = None

        self.setObjectName("hms_main_window")
        self.setWindowFlags(
            self.windowFlags()
            | Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowSystemMenuHint
            | Qt.WindowType.WindowMinimizeButtonHint
            | Qt.WindowType.WindowMaximizeButtonHint
        )
        self.setWindowTitle("Book1 - HMS-ECELL")
        app_ico = self.ribbon.app_icon()
        self.setWindowIcon(app_ico)
        qapp = QApplication.instance()
        if qapp is not None and not app_ico.isNull():
            qapp.setWindowIcon(app_ico)
        screen = QApplication.primaryScreen()
        free = screen.availableGeometry() if screen is not None else QRect(0, 0, 1280, 800)
        self.resize(min(1200, free.width()), min(760, free.height()))
        self.move(free.x() + (free.width() - self.width()) // 2, free.y() + (free.height() - self.height()) // 2)
        self._sync_window_frame_margins()
        self.setStatusBar(self.status_bar)
        self._alt_tap_armed: bool = False
        self._alt_dismiss_on_release: bool = False

        self._trust_banner_dismissed: bool = False
        self.external_trust_bar = QFrame(self)
        self.external_trust_bar.setObjectName("external_trust_bar")
        tb_layout = QHBoxLayout(self.external_trust_bar)
        tb_layout.setContentsMargins(10, 4, 10, 4)
        tb_layout.setSpacing(8)
        self.external_trust_label = QLabel(
            t("app.trust_msg", lang=self._lang),
            self.external_trust_bar,
        )
        self.external_trust_label.setObjectName("external_trust_label")
        self.external_trust_enable_btn = QPushButton(t("app.trust_enable", lang=self._lang), self.external_trust_bar)
        self.external_trust_enable_btn.setObjectName("external_trust_enable_btn")
        self.external_trust_enable_btn.clicked.connect(self._enable_external_webservice_content)
        self.external_trust_dismiss_btn = QPushButton(t("app.dismiss", lang=self._lang), self.external_trust_bar)
        self.external_trust_dismiss_btn.setObjectName("external_trust_dismiss_btn")
        self.external_trust_dismiss_btn.clicked.connect(self._dismiss_external_trust_bar)
        tb_layout.addWidget(self.external_trust_label)
        tb_layout.addWidget(self.external_trust_enable_btn)
        tb_layout.addStretch(1)
        tb_layout.addWidget(self.external_trust_dismiss_btn)
        self.external_trust_bar.setVisible(False)
        self._apply_trust_bar_theme(get_palette(self._office_theme))

        self.lan_info_bar = QFrame(self)
        self.lan_info_bar.setObjectName("lan_info_bar")
        lan_layout = QHBoxLayout(self.lan_info_bar)
        lan_layout.setContentsMargins(10, 4, 10, 4)
        lan_layout.setSpacing(8)
        self.lan_info_label = QLabel("", self.lan_info_bar)
        self.lan_info_label.setObjectName("lan_info_label")
        self.lan_request_coedit_btn = QPushButton(t("app.lan_req", lang=self._lang), self.lan_info_bar)
        self.lan_request_coedit_btn.setObjectName("lan_primary_btn")
        self.lan_request_coedit_btn.clicked.connect(self._request_coedit_from_info_bar)
        self.lan_reload_btn = QPushButton(t("app.lan_reload", lang=self._lang), self.lan_info_bar)
        self.lan_reload_btn.setObjectName("lan_action_btn")
        self.lan_reload_btn.clicked.connect(self.reload_shared_workbook)
        self.lan_takeover_btn = QPushButton(t("app.lan_takeover", lang=self._lang), self.lan_info_bar)
        self.lan_takeover_btn.setObjectName("lan_primary_btn")
        self.lan_takeover_btn.clicked.connect(lambda: self.takeover_lan_host())
        self.lan_save_copy_btn = QPushButton(t("app.lan_save_copy", lang=self._lang), self.lan_info_bar)
        self.lan_save_copy_btn.setObjectName("lan_action_btn")
        self.lan_save_copy_btn.clicked.connect(self.save_file_as_dialog)
        self.lan_cancel_wait_btn = QPushButton(t("app.lan_keep_ro", lang=self._lang), self.lan_info_bar)
        self.lan_cancel_wait_btn.setObjectName("lan_dismiss_btn")
        self.lan_cancel_wait_btn.clicked.connect(self._cancel_pending_keep_readonly)
        lan_layout.addWidget(self.lan_info_label, 1)
        lan_layout.addWidget(self.lan_request_coedit_btn)
        lan_layout.addWidget(self.lan_reload_btn)
        lan_layout.addWidget(self.lan_takeover_btn)
        lan_layout.addWidget(self.lan_save_copy_btn)
        lan_layout.addWidget(self.lan_cancel_wait_btn)
        self.lan_info_bar.setVisible(False)
        self._apply_lan_bar_theme(get_palette(self._office_theme))

        self.workbook_workspace = QWidget(self)
        ws_layout = QVBoxLayout(self.workbook_workspace)
        ws_layout.setContentsMargins(0, 0, 0, 0)
        ws_layout.setSpacing(0)
        ws_layout.addWidget(self.ribbon)
        ws_layout.addWidget(self.external_trust_bar)
        ws_layout.addWidget(self.lan_info_bar)
        ws_layout.addWidget(self.formula_bar)
        ws_layout.addWidget(self.grid_canvas, 1)
        ws_layout.addWidget(self.sheet_tabs)

        self.workspace_stack = QStackedWidget(self)
        self.workspace_stack.addWidget(self.workbook_workspace)
        self.workspace_stack.addWidget(self._backstage_placeholder)
        self.workspace_stack.setCurrentWidget(self.workbook_workspace)
        self.setCentralWidget(self.workspace_stack)

        self._action_labels = self._index_action_labels()
        self.object_format = ObjectFormat(self)
        self._command_handlers: dict[str, Callable[[], None]] = {
            "file.new": self.new_workbook,
            "file.open": self.open_file_dialog,
            "file.save": self._cmd_save,
            "file.save_as": self.save_file_as_dialog,
            "file.quick_print": lambda: self.open_backstage("Print"),
            "edit.undo": self._cmd_undo,
            "edit.redo": self._cmd_redo,
            "edit.clear": self._cmd_clear,
            "edit.find": lambda: self.open_find_replace_dialog("find"),
            "edit.replace": lambda: self.open_find_replace_dialog("replace"),
            "edit.goto_special": self.open_goto_special_dialog,
            "clipboard.copy": self._cmd_copy,
            "clipboard.cut": self._cmd_cut,
            "clipboard.paste": self._cmd_paste,
            "clipboard.paste_special": self.open_paste_special_dialog,
            "insert.link": self.open_hyperlink_dialog,
            "format.painter": self._cmd_format_painter,
            "format.painter_lock": self._cmd_format_painter_lock,
            "format.bold": self._cmd_toggle_bold,
            "format.italic": self._cmd_toggle_italic,
            "format.underline": self._cmd_toggle_underline,
            "format.strikethrough": self._cmd_toggle_strikethrough,
            "format.borders": self._cmd_toggle_borders,
            "format.fill_color": self._cmd_toggle_fill_color,
            "format.font_color": self._cmd_toggle_font_color,
            "format.align_left": lambda: self._apply_alignment(horizontal="left"),
            "format.align_center": lambda: self._apply_alignment(horizontal="center"),
            "format.align_right": lambda: self._apply_alignment(horizontal="right"),
            "format.align_top": lambda: self._apply_alignment(vertical="top"),
            "format.align_middle": lambda: self._apply_alignment(vertical="center"),
            "format.align_bottom": lambda: self._apply_alignment(vertical="bottom"),
            "format.wrap_text": self._cmd_toggle_wrap_text,
            "format.merge_center": self._cmd_merge_and_center,
            "format.indent_inc": lambda: self._step_indent(1),
            "format.indent_dec": lambda: self._step_indent(-1),
            "format.number_currency": lambda: self._apply_num_format("$#,##0.00"),
            "format.number_percent": lambda: self._apply_num_format("0.00%"),
            "format.number_comma": lambda: self._apply_num_format("#,##0.00"),
            "format.decimal_inc": lambda: self._step_decimals(1),
            "format.decimal_dec": lambda: self._step_decimals(-1),
            "format.dialog": lambda: self.open_format_cells_dialog("number"),
            "style.cell_styles": self._cmd_cell_styles,
            "cells.insert": self._cmd_cells_insert,
            "cells.delete": self._cmd_cells_delete,
            "cells.insert_cells": lambda: self._cmd_shift_cells(insert=True),
            "cells.delete_cells": lambda: self._cmd_shift_cells(insert=False),
            "cells.insert_rows": self._cmd_insert_rows,
            "cells.delete_rows": self._cmd_delete_rows,
            "cells.insert_cols": self._cmd_insert_cols,
            "cells.delete_cols": self._cmd_delete_cols,
            "cells.row_height_dialog": self._cmd_row_height_dialog,
            "cells.col_width_dialog": self._cmd_col_width_dialog,
            "cells.hide_rows": lambda: self._cmd_set_rows_hidden(True),
            "cells.unhide_rows": lambda: self._cmd_set_rows_hidden(False),
            "cells.hide_cols": lambda: self._cmd_set_cols_hidden(True),
            "cells.unhide_cols": lambda: self._cmd_set_cols_hidden(False),
            "cells.autofit_col": self._cmd_autofit_col,
            "cells.autofit_row": self._cmd_autofit_row,
            "cells.format_cells": lambda: self.open_format_cells_dialog("number"),
            "cells.lock_toggle": self._cmd_toggle_cells_locked,
            "cells.rename_sheet": self._cmd_rename_active_sheet_dialog,
            "cells.tab_color_dialog": self._cmd_pick_active_tab_color,
            "editing.fill_down": lambda: self._cmd_fill_direction("down"),
            "editing.fill_right": lambda: self._cmd_fill_direction("right"),
            "editing.fill_up": lambda: self._cmd_fill_direction("up"),
            "editing.fill_left": lambda: self._cmd_fill_direction("left"),
            "editing.fill_series": self.open_fill_series_dialog,
            "formula.insert_dialog": self.open_insert_function_dialog,
            "formula.autosum": self._cmd_autosum,
            "formulas.autosum": self._cmd_autosum,
            "formula.category_mru": lambda: self.open_insert_function_dialog(initial_category="__mru__"),
            "formula.category_financial": lambda: self.open_insert_function_dialog(initial_category="Financial"),
            "formula.category_logical": lambda: self.open_insert_function_dialog(initial_category="Logical"),
            "formula.category_text": lambda: self.open_insert_function_dialog(initial_category="Text"),
            "formula.category_datetime": lambda: self.open_insert_function_dialog(initial_category="Date & Time"),
            "formula.category_lookup": lambda: self.open_insert_function_dialog(initial_category="Lookup & Reference"),
            "formula.category_math": lambda: self.open_insert_function_dialog(initial_category="Math & Trig"),
            "formula.category_more": lambda: self.open_insert_function_dialog(initial_category="Statistical"),
            "formula.name_manager": self.open_name_manager_dialog,
            "formula.trace_precedents": self._cmd_trace_precedents,
            "formula.trace_dependents": self._cmd_trace_dependents,
            "formula.remove_arrows": self._cmd_remove_arrows,
            "formula.show_formulas": self._cmd_toggle_show_formulas,
            "formula.evaluate_formula": self.open_evaluate_formula_dialog,
            "formulas.watch_window": self.open_watch_window_dialog,
            "formula.recalculate": self._cmd_recalculate,
            "formula.recalculate_sheet": self._cmd_recalculate_sheet,
            "formulas.recalculate": self._cmd_recalculate,
            "formula.calc_options": self._cmd_toggle_calc_mode,
            "view.zoom_100": self._cmd_zoom_100,
            "view.toggle_gridlines": self._cmd_toggle_gridlines,
            "view.toggle_formula_bar": self._cmd_toggle_formula_bar,
            "view.toggle_headings": self._cmd_toggle_headings,
            "view.normal": lambda: self._set_view_mode("normal"),
            "view.page_break_preview": lambda: self._set_view_mode("page_break_preview"),
            "view.page_layout": lambda: self._set_view_mode("page_layout"),
            "view.custom_views": self.open_custom_views_dialog,
            "view.new_window": self.open_new_window,
            "view.arrange_all": self.open_arrange_windows_dialog,
            "view.switch_windows": self._cmd_switch_windows,
            "view.freeze_panes": self._cmd_freeze_panes,
            "view.unfreeze_panes": self._cmd_unfreeze_panes,
            "view.split": self._cmd_split_panes,
            "layout.margins": self._cmd_layout_margins,
            "layout.orientation": self._cmd_layout_orientation,
            "layout.size": self._cmd_layout_size,
            "layout.print_area": self._cmd_layout_print_area,
            "layout.breaks": self._cmd_layout_breaks,
            "layout.print_titles": lambda: self.open_page_setup_dialog("sheet"),
            "layout.page_setup": lambda: self.open_page_setup_dialog("page"),
            "layout.scale_width": self._cmd_layout_scale_width,
            "layout.scale_height": self._cmd_layout_scale_height,
            "layout.scale_pct": self._cmd_layout_scale_pct,
            "layout.gridlines_print": self._cmd_toggle_print_gridlines,
            "layout.headings_print": self._cmd_toggle_print_headings,
            "layout.rtl": self._cmd_toggle_rtl,
            "review.protect_sheet": self.open_protect_sheet_dialog,
            "review.protect_workbook": self.open_protect_workbook_dialog,
            "review.allow_edit_ranges": self.open_allow_edit_ranges_dialog,
            "insert.table": self.open_create_table_dialog,
            "style.conditional_formatting": self.open_conditional_formatting_dialog,
            "data.sort_asc": lambda: self._cmd_quick_sort("ascending"),
            "data.sort_desc": lambda: self._cmd_quick_sort("descending"),
            "data.sort_dialog": self.open_sort_dialog,
            "data.filter": self._cmd_toggle_filter,
            "data.filter_clear": self._cmd_clear_filter,
            "data.filter_reapply": self._cmd_reapply_filter,
            "data.text_to_columns": self.open_text_to_columns_dialog,
            "data.flash_fill": self._cmd_flash_fill,
            "data.remove_duplicates": self.open_remove_duplicates_dialog,
            "data.data_validation": self.open_data_validation_dialog,
            "data.circle_invalid": self._cmd_toggle_circle_invalid,
            "data.goal_seek": self.open_goal_seek_dialog,
            "data.data_table": self.open_data_table_dialog,
            "data.scenario_manager": self.open_scenario_manager_dialog,
            "data.consolidate": self.open_consolidate_dialog,
            "data.forecast_sheet": self.open_forecast_sheet_dialog,
            "data.edit_links": self.open_edit_links_dialog,
            "data.group": self._cmd_outline_group,
            "data.ungroup": self._cmd_outline_ungroup,
            "data.subtotal": self.open_subtotal_dialog,
            "data.get_data": lambda: self.open_power_query_dialog("csv"),
            "data.from_csv": lambda: self.open_power_query_dialog("csv"),
            "data.from_json_web": lambda: self.open_power_query_dialog("web"),
            "data.queries_pane": self.open_queries_connections_dialog,
            "data.refresh_all": self._cmd_refresh_all_data,
            "data.solver": self.open_solver_dialog,
            "data.analysis_toolpak": self.open_data_analysis_dialog,
            "data.data_model": self.open_data_model_dialog,
            "data.add_to_model": self._cmd_add_selection_to_model,
            "table.rename": self._cmd_table_rename,
            "table.resize": self._cmd_table_resize,
            "table.convert_to_range": self._cmd_table_convert_to_range,
            "table.toggle_header": lambda: self._cmd_toggle_table_flag("has_headers"),
            "table.toggle_totals": lambda: self._cmd_toggle_table_flag("show_totals"),
            "table.toggle_banded_rows": lambda: self._cmd_toggle_table_flag("show_banded_rows"),
            "table.toggle_first_col": lambda: self._cmd_toggle_table_flag("show_first_column"),
            "table.toggle_last_col": lambda: self._cmd_toggle_table_flag("show_last_column"),
            "table.cycle_style": self._cmd_cycle_table_style,
            "insert.pictures": self._cmd_insert_picture,
            "insert.camera": self._cmd_insert_camera,
            "insert.shapes": lambda: self._cmd_insert_shape(
                preset=self._last_shape_preset,
                text="",
            ),
            "insert.textbox": lambda: self._cmd_insert_shape(preset="textbox", text="Text Box"),
            "insert.chart_column": lambda: self._cmd_quick_chart("column_clustered"),
            "insert.chart_line": lambda: self._cmd_quick_chart("line_markers"),
            "insert.chart_pie": lambda: self._cmd_quick_chart("pie"),
            "insert.chart_bar": lambda: self._cmd_quick_chart("bar_clustered"),
            "insert.chart_area": lambda: self._cmd_quick_chart("area_stacked"),
            "insert.chart_scatter": lambda: self._cmd_quick_chart("xy_scatter_lines"),
            "insert.chart_gallery": self.open_chart_dialog,
            "insert.sparkline_line": lambda: self.open_sparkline_dialog(default_type="line"),
            "insert.sparkline_column": lambda: self.open_sparkline_dialog(default_type="column"),
            "insert.sparkline_winloss": lambda: self.open_sparkline_dialog(default_type="stacked"),
            "insert.pivottable": self.open_pivot_builder,
            "insert.slicer": self._cmd_insert_slicer,
            "insert.timeline": self._cmd_insert_timeline,
            "review.new_comment": self.open_comment_dialog,
            "review.edit_comment": self.open_comment_dialog,
            "review.delete_comment": self._cmd_delete_comment,
            "review.show_comments": self._cmd_toggle_show_comments,
            "review.threaded_comments": self.open_threaded_comments_dialog,
            "review.coauthor": self.open_coauthor_dialog,
            "review.track_changes": self._cmd_toggle_track_changes,
            "review.ink_pen": lambda: self._cmd_toggle_ink_tool("pen"),
            "review.ink_highlighter": lambda: self._cmd_toggle_ink_tool("highlighter"),
            "review.ink_eraser": lambda: self._cmd_toggle_ink_tool("eraser"),
            "review.ink_clear": self._cmd_clear_ink,
            "review.ink_to_shape": self._cmd_ink_to_shape,
            "review.inspect_document": self.open_document_inspector_dialog,
            "review.digital_signatures": self.open_digital_signatures_dialog,
            "review.accessibility_checker": self.open_accessibility_checker_dialog,
            **self.object_format.handlers(),
            "chart.edit_dialog": self._cmd_edit_selected_chart,
            "chart.switch_row_col": self._cmd_switch_chart_row_col,
            "chart.change_type": self._cmd_edit_selected_chart,
            "chart.toggle_legend": self._cmd_toggle_chart_legend,
            "chart.add_trendline": self._cmd_toggle_chart_trendline,
            "chart.bring_front": lambda: self._cmd_reorder_drawing("bring_to_front"),
            "chart.send_back": lambda: self._cmd_reorder_drawing("send_to_back"),
            "chart.delete": self._cmd_delete_selected_float,
            "pivot.builder": self._cmd_open_active_pivot_builder,
            "pivot.refresh": self._cmd_refresh_active_pivot,
            "pivot.refresh_all": self._cmd_refresh_all_pivots,
            "pivot.insert_slicer": self._cmd_insert_slicer,
            "pivot.insert_timeline": self._cmd_insert_timeline,
            "pivot.pivot_chart": self._cmd_insert_pivot_chart,
            "pivot.show_details": self._cmd_pivot_show_details,
            "pivot.report_layout": self._cmd_cycle_pivot_report_layout,
            "pivot.repeat_labels": lambda: self._cmd_toggle_pivot_option("repeat_all_labels"),
            "pivot.blank_rows": lambda: self._cmd_toggle_pivot_option("insert_blank_rows"),
            "pivot.toggle_row_totals": lambda: self._cmd_toggle_pivot_total("row_grand_totals"),
            "pivot.toggle_col_totals": lambda: self._cmd_toggle_pivot_total("col_grand_totals"),
            "pivot.delete": self._cmd_delete_active_pivot,
            "developer.automation": self.open_automation_console_dialog,
            "developer.record_macro": self._cmd_toggle_macro_recording,
            "developer.vba_inspector": self.open_vba_inspector_dialog,
            "developer.insert_control": lambda: self._cmd_insert_form_control("button"),
            "developer.control_properties": self._cmd_edit_selected_form_control,
            "developer.xll_manager": self.open_xll_manager_dialog,
            "developer.officejs_pane": self.open_officejs_pane_dialog,
            "developer.perf_stats": self.open_recalc_diagnostics_dialog,
            "help.open": lambda: self.open_help_dialog("topics"),
            "help.shortcuts": lambda: self.open_help_dialog("shortcuts"),
            "help.about": lambda: self.open_help_dialog("about"),
        }

        self.ribbon.command_triggered.connect(self.execute_command)
        self.ribbon.language_changed.connect(self.apply_language)
        self.ribbon.file_clicked.connect(lambda: self.open_backstage("Info"))
        self.ribbon.font_family_changed.connect(self._on_ribbon_font_family)
        self.ribbon.font_size_changed.connect(self._on_ribbon_font_size)
        self.ribbon.font_family_hovered.connect(
            lambda fam: self.grid_canvas.set_hover_style_preview({"font": {"name": fam}})
        )
        self.ribbon.font_size_hovered.connect(
            lambda sz: self.grid_canvas.set_hover_style_preview({"font": {"size": float(sz)}})
        )
        self.ribbon.font_preview_cleared.connect(self.grid_canvas.clear_hover_style_preview)
        self.ribbon.number_format_changed.connect(self._apply_num_format)
        self.ribbon.format_painter_double_clicked.connect(self._cmd_format_painter_lock)
        self.ribbon.dialog_launcher_requested.connect(self.open_format_cells_dialog)
        self.ribbon.minimize_requested.connect(self.showMinimized)
        self.ribbon.maximize_toggle_requested.connect(self._toggle_maximize_restore)
        self.ribbon.close_requested.connect(self.close)
        self.grid_canvas.format_painter_changed.connect(self.ribbon.sync_format_painter)
        self.grid_canvas.drawing_selection_changed.connect(self._on_drawing_selection_changed)
        self.grid_canvas.slicer_selection_changed.connect(self._on_slicer_selection_changed)
        self.grid_canvas.timeline_selection_changed.connect(self._on_timeline_selection_changed)
        self.grid_canvas.chart_edit_requested.connect(lambda cid: self.open_chart_dialog(chart_id=cid))
        self.grid_canvas.shape_edit_requested.connect(self.open_shape_edit_dialog)
        self.grid_canvas.form_control_edit_requested.connect(self.open_form_control_properties_dialog)
        self.grid_canvas.context_command_requested.connect(self.execute_command)
        self.grid_canvas.mini_font_family_requested.connect(self._on_ribbon_font_family)
        self.grid_canvas.mini_font_size_requested.connect(self._on_ribbon_font_size)
        self.grid_canvas.mini_font_color_requested.connect(self._apply_font_color_choice)
        self.grid_canvas.mini_fill_color_requested.connect(self._apply_fill_color_choice)
        self.grid_canvas.mini_border_preset_requested.connect(self._apply_border_preset)
        self.grid_canvas.status_notice.connect(self.status_bar.set_notice)
        self.grid_canvas.formula_bar_focus_requested.connect(self._focus_formula_bar_editor)
        self.grid_canvas.set_external_formula_point_handler(self._handle_formula_bar_point_selection)
        self.formula_bar.insert_function_requested.connect(self.open_insert_function_dialog)

        self._bridge_connections: list[tuple[Any, Any]] = []
        self._closing = False
        self._connect_bridge(self.bridge.dirty_changed, self._on_bridge_title_sync)
        self._connect_bridge(self.bridge.file_path_changed, self._on_bridge_title_sync)
        self._connect_bridge(self.bridge.read_only_changed, self._on_bridge_read_only_changed)
        self._connect_bridge(self.bridge.workbook_reset, self._update_window_title)
        self._connect_bridge(self.bridge.sheet_group_changed, self._update_window_title)
        self._connect_bridge(self.bridge.sheet_changed, self._on_bridge_sheet_a11y)
        self._connect_bridge(self.bridge.selection_changed, self._on_bridge_sel_a11y)
        self._connect_bridge(self.bridge.view_mode_changed, self._on_bridge_view_or_prot_sync)
        self._connect_bridge(self.bridge.protection_changed, self._on_bridge_view_or_prot_sync)
        self._connect_bridge(self.bridge.page_setup_changed, self._on_bridge_view_or_prot_sync)
        self._connect_bridge(self.bridge.macro_recording_changed, self._on_macro_recording_changed)
        self._connect_bridge(self.bridge.track_changes_changed, self._sync_review_ribbon_tools)
        self._connect_bridge(self.bridge.cells_changed, lambda _s: self._refresh_external_trust_bar())
        self._connect_bridge(self.bridge.external_webservice_changed, lambda _en: self._refresh_external_trust_bar())
        self._connect_bridge(self.bridge.workbook_reset, self._on_workbook_reset_trust_bar)
        self.ribbon.set_watch_window_open_provider(self._is_watch_window_open)
        shared_ctrl = getattr(self.bridge, "_shared_collab_controller", None)
        if shared_ctrl is not None:
            self._attach_shared_collab_controller(shared_ctrl)

        self.sheet_tabs.status_message.connect(self.status_bar.set_notice)
        self.sheet_tabs.protect_sheet_requested.connect(
            lambda _s: self.open_protect_sheet_dialog()
        )
        self.status_bar.zoom_dialog_requested.connect(self.open_zoom_dialog)
        self.status_bar.lan_status_requested.connect(self.open_coauthor_dialog)

        self._shortcuts: list[QShortcut] = []
        self._grid_shortcuts: list[QShortcut] = []
        self._register_ribbon_menus()
        self._register_shortcuts()
        self._sync_view_toggles()
        self._configure_autorecover_timer()
        self._update_window_title()
        self.grid_canvas.setFocus()
        app_inst = QApplication.instance()
        if app_inst is not None:
            app_inst.installEventFilter(self)

    def _register_ribbon_menus(self) -> None:
        self.ribbon.register_command_menu("home.paste", self._build_paste_menu)
        self.ribbon.register_command_menu("home.borders", self._build_borders_menu)
        self.ribbon.register_command_menu("home.format_currency", self._build_currency_menu)
        self.ribbon.register_command_menu("view.switch_windows", self._build_switch_windows_menu)
        self.ribbon.register_command_menu("home.fill_color", self._build_fill_color_menu)
        self.ribbon.register_command_menu("home.font_color", self._build_font_color_menu)
        self.ribbon.register_command_menu("home.merge_center", self._build_merge_menu)
        self.ribbon.register_command_menu("home.clear", self._build_clear_menu)
        self.ribbon.register_command_menu("home.insert_cell", self._build_insert_cell_menu)
        self.ribbon.register_command_menu("home.delete_cell", self._build_delete_cell_menu)
        self.ribbon.register_command_menu(
            "home.format",
            self._build_cells_format_menu,
            popup_mode=QToolButton.ToolButtonPopupMode.InstantPopup,
        )
        self.ribbon.register_command_menu(
            "home.fill",
            self._build_fill_menu,
            popup_mode=QToolButton.ToolButtonPopupMode.InstantPopup,
        )
        self.ribbon.register_command_menu("insert.shapes", self._build_shapes_gallery_menu)
        self.object_format.register_menus()
        self.ribbon.register_command_menu("home.autosum", self._build_autosum_menu)
        self.ribbon.register_command_menu("formulas.autosum", self._build_autosum_menu)
        for cmd_id, cat_key in (
            ("formulas.recent", "__mru__"),
            ("formulas.financial", "Financial"),
            ("formulas.logical", "Logical"),
            ("formulas.text", "Text"),
            ("formulas.datetime", "Date & Time"),
            ("formulas.lookup", "Lookup & Reference"),
            ("formulas.math", "Math & Trig"),
            ("formulas.more", "__more__"),
        ):
            self.ribbon.register_command_menu(
                cmd_id,
                lambda m, ck=cat_key: self._build_fn_category_menu(ck, m),
                popup_mode=QToolButton.ToolButtonPopupMode.InstantPopup,
            )
        self.ribbon.register_command_menu("view.freeze_panes", self._build_freeze_panes_menu)
        self.ribbon.register_command_menu("layout.margins", self._build_margins_menu)
        self.ribbon.register_command_menu("layout.orientation", self._build_orientation_menu)
        self.ribbon.register_command_menu("layout.size", self._build_paper_size_menu)
        self.ribbon.register_command_menu("layout.print_area", self._build_print_area_menu)
        self.ribbon.register_command_menu("layout.breaks", self._build_breaks_menu)
        self.ribbon.register_command_menu("layout.scale_width", self._build_scale_width_menu)
        self.ribbon.register_command_menu("layout.scale_height", self._build_scale_height_menu)
        self.ribbon.register_command_menu("layout.scale_pct", self._build_scale_pct_menu)
        self.ribbon.register_command_menu("table.style_gallery", self._build_table_style_menu)
        self.ribbon.register_command_menu("home.cond_format", self._build_cond_format_menu)
        self.ribbon.register_command_menu("formulas.calc_options", self._build_calc_options_menu)
        self.ribbon.register_command_menu("view.zoom_100", self._build_zoom_menu)
        self.ribbon.register_command_menu("insert.chart_gallery", self._build_chart_gallery_menu)
        self.ribbon.register_command_menu("data.get_data", self._build_get_data_menu)
        self.ribbon.register_command_menu("data.data_model", self._build_data_model_menu)
        self.ribbon.register_command_menu("data.goal_seek", self._build_what_if_menu)
        self.ribbon.register_command_menu("developer.insert_control", self._build_insert_control_menu)
        self.ribbon.register_command_menu("review.ink_pen", self._build_ink_pen_menu)
        self.ribbon.register_command_menu("review.ink_highlighter", self._build_ink_highlighter_menu)

    @staticmethod
    def _populate_menu_items(
        menu: QMenu,
        items: tuple[
            tuple[str, Callable[[], None]]
            | tuple[str, Callable[[], None], Any]
            | None,
            ...,
        ],
    ) -> None:
        for entry in items:
            if entry is None:
                menu.addSeparator()
            elif len(entry) == 3:
                label, handler, icon = entry
                act = menu.addAction(icon, label)
                act.triggered.connect(lambda _checked=False, fn=handler: fn())
            else:
                label, handler = entry
                act = menu.addAction(label)
                act.triggered.connect(lambda _checked=False, fn=handler: fn())

    def _build_paste_menu(self, menu: QMenu) -> None:
        l = self._lang
        self._populate_menu_items(
            menu,
            (
                (tr("Dán", "Paste", "붙여넣기", lang=l), self._cmd_paste),
                (tr("Dán giá trị", "Paste Values", "값 붙여넣기", lang=l), lambda: self._apply_paste_special_mode(paste_mode="values")),
                (
                    tr("Dán giá trị && định dạng số", "Paste Values && Number Formatting", "값 및 숫자 서식", lang=l),
                    lambda: self._apply_paste_special_mode(paste_mode="values_numfmt"),
                ),
                (tr("Dán công thức", "Paste Formulas", "수식 붙여넣기", lang=l), lambda: self._apply_paste_special_mode(paste_mode="formulas")),
                (tr("Dán định dạng", "Paste Formatting", "서식 붙여넣기", lang=l), lambda: self._apply_paste_special_mode(paste_mode="formats")),
                (tr("Dán ghi chú", "Paste Comments", "메모 붙여넣기", lang=l), lambda: self._apply_paste_special_mode(paste_mode="comments")),
                (tr("Dán liên kết", "Paste Link", "연결하여 붙여넣기", lang=l), lambda: self._apply_paste_special_mode(paste_mode="link")),
                (tr("Chuyển dòng ↔ cột", "Transpose", "행/열 바꿈", lang=l), lambda: self._apply_paste_special_mode(paste_mode="all", transpose=True)),
                None,
                (tr("Dán đặc biệt...", "Paste Special...", "선택하여 붙여넣기...", lang=l), self.open_paste_special_dialog),
            ),
        )

    def _apply_paste_special_mode(self, *, paste_mode: str = "all", transpose: bool = False) -> None:
        self._dismiss_inline_editor()
        if self.grid_canvas.apply_paste_special(paste_mode=paste_mode, transpose=transpose):
            self.status_bar.set_notice(f"Pasted ({paste_mode})")

    def _build_borders_menu(self, menu: QMenu) -> None:
        l = self._lang
        presets: tuple[tuple[str, str] | None, ...] = (
            (tr("Viền dưới", "Bottom Border", "아래쪽 테두리", lang=l), "bottom"),
            (tr("Viền trên", "Top Border", "위쪽 테두리", lang=l), "top"),
            (tr("Viền trái", "Left Border", "왼쪽 테두리", lang=l), "left"),
            (tr("Viền phải", "Right Border", "오른쪽 테두리", lang=l), "right"),
            None,
            (tr("Không viền", "No Border", "테두리 없음", lang=l), "none"),
            (tr("Tất cả viền", "All Borders", "모든 테두리", lang=l), "all"),
            (tr("Viền ngoài", "Outside Borders", "바깥쪽 테두리", lang=l), "outside"),
            (tr("Viền ngoài đậm", "Thick Outside Borders", "굵은 바깥쪽 테두리", lang=l), "thick_outside"),
            (tr("Viền trên & dưới", "Top and Bottom Border", "위쪽 및 아래쪽 테두리", lang=l), "top_bottom"),
            (tr("Viền dưới kép", "Bottom Double Border", "아래쪽 이중 테두리", lang=l), "bottom_double"),
            None,
            (tr("Gạch chéo xuống (\\)", "Diagonal Down Border (\\)", "대각선 (\\)", lang=l), "diagonal_down"),
            (tr("Gạch chéo lên (/)", "Diagonal Up Border (/)", "대각선 (/)", lang=l), "diagonal_up"),
        )
        for item in presets:
            if item is None:
                menu.addSeparator()
                continue
            label, key = item
            act = menu.addAction(label)
            act.triggered.connect(lambda _c=False, k=key: self._apply_border_preset(k))
        menu.addSeparator()
        more = menu.addAction(tr("Thêm kiểu viền...", "More Borders...", "다른 테두리...", lang=l))
        more.triggered.connect(lambda _c=False: self.open_format_cells_dialog("border"))

    def _build_currency_menu(self, menu: QMenu) -> None:
        self._populate_menu_items(
            menu,
            (
                (
                    "$ English (United States)",
                    lambda: self._apply_num_format(
                        '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'
                    ),
                ),
                (
                    "£ English (United Kingdom)",
                    lambda: self._apply_num_format(
                        '_([$£-809]* #,##0.00_);_([$£-809]* (#,##0.00);_([$£-809]* "-"??_);_(@_)'
                    ),
                ),
                (
                    "€ Euro",
                    lambda: self._apply_num_format(
                        '_([$€-2]* #,##0.00_);_([$€-2]* (#,##0.00);_([$€-2]* "-"??_);_(@_)'
                    ),
                ),
                (
                    "₫ Vietnamese Dong",
                    lambda: self._apply_num_format(
                        '_(* #,##0" ₫"_);_(* (#,##0)" ₫";_(* "-"??_);_(@_)'
                    ),
                ),
                None,
                ("More Accounting Formats...", lambda: self.open_format_cells_dialog("number")),
            ),
        )

    def _build_fill_color_menu(self, menu: QMenu) -> None:
        from hms_excel.ui.color_gallery import populate_excel_color_menu

        populate_excel_color_menu(
            menu,
            active_rgb=self._active_fill_rgb,
            none_label=tr("Không màu nền", "No Fill", "채우기 없음", lang=self._lang),
            on_pick=self._apply_fill_color_choice,
            dialog_parent=self,
            lang=self._lang,
        )

    def _build_font_color_menu(self, menu: QMenu) -> None:
        from hms_excel.ui.color_gallery import populate_excel_color_menu

        populate_excel_color_menu(
            menu,
            active_rgb=self._active_font_rgb,
            none_label=tr("Tự động", "Automatic", "자동", lang=self._lang),
            on_pick=self._apply_font_color_choice,
            dialog_parent=self,
            lang=self._lang,
        )

    def _build_merge_menu(self, menu: QMenu) -> None:
        l = self._lang
        self._populate_menu_items(
            menu,
            (
                (tr("Gộp && Căn giữa", "Merge & Center", "병합하고 가운데 맞춤", lang=l), lambda: self._apply_merge_mode("center")),
                (tr("Gộp theo hàng ngang", "Merge Across", "전체 병합", lang=l), lambda: self._apply_merge_mode("across")),
                (tr("Gộp các ô", "Merge Cells", "셀 병합", lang=l), lambda: self._apply_merge_mode("cells")),
                (tr("Bỏ gộp ô", "Unmerge Cells", "셀 분할", lang=l), lambda: self._apply_merge_mode("unmerge")),
            ),
        )

    def _build_clear_menu(self, menu: QMenu) -> None:
        l = self._lang
        self._populate_menu_items(
            menu,
            (
                (tr("Xóa tất cả", "Clear All", "모두 지우기", lang=l), lambda: self._cmd_clear("all")),
                (tr("Xóa định dạng", "Clear Formats", "서식 지우기", lang=l), lambda: self._cmd_clear("formats")),
                (tr("Xóa nội dung", "Clear Contents", "내용 지우기", lang=l), lambda: self._cmd_clear("contents")),
                (tr("Xóa bình luận & ghi chú", "Clear Comments & Notes", "메모 지우기", lang=l), lambda: self._cmd_clear("comments")),
                (tr("Xóa siêu liên kết", "Clear Hyperlinks", "하이퍼링크 지우기", lang=l), lambda: self._cmd_clear("hyperlinks")),
            ),
        )

    def _build_insert_cell_menu(self, menu: QMenu) -> None:
        l = self._lang
        self._populate_menu_items(
            menu,
            (
                (tr("Chèn ô…", "Insert Cells…", "셀 삽입…", lang=l), lambda: self._cmd_shift_cells(insert=True)),
                (tr("Chèn hàng trang tính", "Insert Sheet Rows", "시트 행 삽입", lang=l), self._cmd_insert_rows),
                (tr("Chèn cột trang tính", "Insert Sheet Columns", "시트 열 삽입", lang=l), self._cmd_insert_cols),
                None,
                (tr("Chèn trang tính", "Insert Sheet", "시트 삽입", lang=l), lambda: self.sheet_tabs.add_sheet()),
            ),
        )

    def _build_delete_cell_menu(self, menu: QMenu) -> None:
        l = self._lang
        self._populate_menu_items(
            menu,
            (
                (tr("Xóa ô…", "Delete Cells…", "셀 삭제…", lang=l), lambda: self._cmd_shift_cells(insert=False)),
                (tr("Xóa hàng trang tính", "Delete Sheet Rows", "시트 행 삭제", lang=l), self._cmd_delete_rows),
                (tr("Xóa cột trang tính", "Delete Sheet Columns", "시트 열 삭제", lang=l), self._cmd_delete_cols),
                None,
            ),
        )
        act_sheet = menu.addAction(tr("Xóa trang tính", "Delete Sheet", "시트 삭제", lang=l))
        act_sheet.setEnabled(len(self.bridge.sheet_names()) > 1)
        act_sheet.triggered.connect(lambda: self.sheet_tabs.delete_sheet(self.bridge.active_sheet()))

    def _build_cells_format_menu(self, menu: QMenu) -> None:
        l = self._lang
        self._populate_menu_items(
            menu,
            (
                (tr("Chiều cao hàng...", "Row Height...", "행 높이...", lang=l), self._cmd_row_height_dialog),
                (tr("Tự chỉnh chiều cao hàng", "AutoFit Row Height", "행 높이 자동 맞춤", lang=l), self._cmd_autofit_row),
                (tr("Độ rộng cột...", "Column Width...", "열 너비...", lang=l), self._cmd_col_width_dialog),
                (tr("Tự chỉnh độ rộng cột", "AutoFit Column Width", "열 너비 자동 맞춤", lang=l), self._cmd_autofit_col),
                None,
            ),
        )
        hide_sub = menu.addMenu(tr("Ẩn && Hiện", "Hide && Unhide", "숨기기 및 숨기기 취소", lang=l))
        self._populate_menu_items(
            hide_sub,
            (
                (tr("Ẩn hàng", "Hide Rows", "행 숨기기", lang=l), lambda: self._cmd_set_rows_hidden(True)),
                (tr("Ẩn cột", "Hide Columns", "열 숨기기", lang=l), lambda: self._cmd_set_cols_hidden(True)),
                (tr("Ẩn trang tính", "Hide Sheet", "시트 숨기기", lang=l), lambda: self.sheet_tabs.hide_sheet()),
                None,
                (tr("Hiện hàng", "Unhide Rows", "행 숨기기 취소", lang=l), lambda: self._cmd_set_rows_hidden(False)),
                (tr("Hiện cột", "Unhide Columns", "열 숨기기 취소", lang=l), lambda: self._cmd_set_cols_hidden(False)),
                (tr("Hiện trang tính...", "Unhide Sheet...", "시트 숨기기 취소...", lang=l), lambda: self.sheet_tabs.unhide_sheet_dialog()),
            ),
        )
        menu.addSeparator()
        self._populate_menu_items(
            menu,
            (
                (tr("Đổi tên trang tính...", "Rename Sheet...", "시트 이름 바꾸기...", lang=l), self._cmd_rename_active_sheet_dialog),
                (tr("Màu thẻ trang tính...", "Tab Color...", "탭 색...", lang=l), self._cmd_pick_active_tab_color),
                None,
                (tr("Bảo vệ trang tính...", "Protect Sheet...", "시트 보호...", lang=l), self.open_protect_sheet_dialog),
            ),
        )
        r, c = self.bridge.active_cell()
        is_locked = bool(self.bridge.get_cell_protection(r, c).get("locked", True))
        lock_act = menu.addAction(tr("Khóa ô", "Lock Cell", "셀 잠금", lang=l))
        lock_act.setCheckable(True)
        lock_act.setChecked(is_locked)
        lock_act.triggered.connect(self._cmd_toggle_cells_locked)
        menu.addSeparator()
        fmt_act = menu.addAction(tr("Định dạng ô... (Ctrl+1)", "Format Cells... (Ctrl+1)", "셀 서식... (Ctrl+1)", lang=l))
        fmt_act.triggered.connect(lambda _c=False: self.open_format_cells_dialog("number"))

    def _build_fill_menu(self, menu: QMenu) -> None:
        l = self._lang
        self._populate_menu_items(
            menu,
            (
                (tr("Xuống (Ctrl+D)", "Down (Ctrl+D)", "아래쪽 (Ctrl+D)", lang=l), lambda: self._cmd_fill_direction("down")),
                (tr("Sang phải (Ctrl+R)", "Right (Ctrl+R)", "오른쪽 (Ctrl+R)", lang=l), lambda: self._cmd_fill_direction("right")),
                (tr("Lên", "Up", "위쪽", lang=l), lambda: self._cmd_fill_direction("up")),
                (tr("Sang trái", "Left", "왼쪽", lang=l), lambda: self._cmd_fill_direction("left")),
                None,
                (tr("Chuỗi dữ liệu...", "Series...", "계열...", lang=l), self.open_fill_series_dialog),
            ),
        )

    def _build_shapes_gallery_menu(self, menu: QMenu) -> None:
        from hms_excel.ui.dialogs.drawing_tools import populate_shapes_gallery_menu

        def _pick(preset: str, label: str) -> None:
            self._last_shape_preset = preset
            self._last_shape_label = label
            self._dismiss_inline_editor()
            self.grid_canvas.draw_shape(preset)
            self.status_bar.set_notice(
                tr("Kéo chuột trên trang tính để vẽ; giữ Shift để vẽ đều cạnh", "Drag on the sheet to draw; hold Shift for equal sides", "시트에서 끌어 그리세요. Shift를 누르면 변의 길이가 같아집니다", lang=self._lang)
            )

        populate_shapes_gallery_menu(menu, on_pick=_pick)

    def _build_autosum_menu(self, menu: QMenu) -> None:
        l = self._lang
        self._populate_menu_items(
            menu,
            (
                (tr("Tổng (Sum)", "Sum", "합계", lang=l), lambda: self._cmd_auto_agg("SUM")),
                (tr("Trung bình (Average)", "Average", "평균", lang=l), lambda: self._cmd_auto_agg("AVERAGE")),
                (tr("Đếm số (Count)", "Count Numbers", "숫자 개수", lang=l), lambda: self._cmd_auto_agg("COUNT")),
                (tr("Lớn nhất (Max)", "Max", "최대값", lang=l), lambda: self._cmd_auto_agg("MAX")),
                (tr("Nhỏ nhất (Min)", "Min", "최소값", lang=l), lambda: self._cmd_auto_agg("MIN")),
                None,
                (tr("Hàm khác...", "More Functions...", "함수 추가...", lang=l), self.open_insert_function_dialog),
            ),
        )

    def _build_freeze_panes_menu(self, menu: QMenu) -> None:
        l = self._lang
        cur = self.bridge.get_freeze_panes()
        self._populate_menu_items(
            menu,
            (
                (tr("Cố định khung chọn", "Freeze Panes", "틀 고정", lang=l), lambda: self._cmd_freeze_mode("active")),
                (tr("Cố định hàng đầu", "Freeze Top Row", "첫 행 고정", lang=l), lambda: self._cmd_freeze_mode("top_row")),
                (tr("Cố định cột đầu", "Freeze First Column", "첫 열 고정", lang=l), lambda: self._cmd_freeze_mode("first_col")),
                None,
            ),
        )
        unfreeze = menu.addAction(tr("Bỏ cố định khung", "Unfreeze Panes", "틀 고정 취소", lang=l))
        unfreeze.setEnabled(cur != (0, 0))
        unfreeze.triggered.connect(lambda _c=False: self._cmd_freeze_mode("unfreeze"))

    def _build_margins_menu(self, menu: QMenu) -> None:
        l = self._lang
        margin_labels = {
            "Normal": tr("Thông thường", "Normal", "보통", lang=l),
            "Wide": tr("Rộng", "Wide", "넓게", lang=l),
            "Narrow": tr("Hẹp", "Narrow", "좁게", lang=l),
        }
        cur_left = float(self.bridge.get_page_setup()["margins"]["left"])
        for name, vals in self._page_margin_presets():
            disp = margin_labels.get(name, name)
            act = menu.addAction(disp)
            act.setCheckable(True)
            act.setChecked(abs(cur_left - vals["left"]) < 0.05)
            act.triggered.connect(
                lambda _c=False, d=disp, v=vals: self._set_page_setup_and_notify(
                    {"margins": v}, tr(f"Lề trang: {d}", f"Page margins: {d}", f"페이지 여백: {d}", lang=self._lang)
                )
            )
        menu.addSeparator()
        custom = menu.addAction(tr("Lề tùy chỉnh...", "Custom Margins...", "사용자 지정 여백...", lang=l))
        custom.triggered.connect(lambda _c=False: self.open_page_setup_dialog("margins"))

    def _build_orientation_menu(self, menu: QMenu) -> None:
        l = self._lang
        cur = str(self.bridge.get_page_setup().get("orientation", "portrait")).lower()
        orient_labels = {
            "portrait": tr("Dọc", "Portrait", "세로", lang=l),
            "landscape": tr("Ngang", "Landscape", "가로", lang=l),
        }
        for mode in ("portrait", "landscape"):
            disp = orient_labels[mode]
            act = menu.addAction(disp)
            act.setCheckable(True)
            act.setChecked(cur == mode)
            act.triggered.connect(
                lambda _c=False, m=mode, d=disp: self._set_page_setup_and_notify(
                    {"orientation": m}, tr(f"Hướng trang: {d}", f"Page orientation: {d}", f"용지 방향: {d}", lang=self._lang)
                )
            )

    def _build_paper_size_menu(self, menu: QMenu) -> None:
        l = self._lang
        cur = str(self.bridge.get_page_setup().get("paper_size", "letter")).lower()
        for key, label in (("letter", "Letter"), ("a4", "A4"), ("legal", "Legal"), ("a3", "A3"), ("tabloid", "Tabloid")):
            act = menu.addAction(label)
            act.setCheckable(True)
            act.setChecked(cur == key)
            act.triggered.connect(
                lambda _c=False, k=key, lbl=label: self._set_page_setup_and_notify(
                    {"paper_size": k}, tr(f"Khổ giấy: {lbl}", f"Paper size: {lbl}", f"용지 크기: {lbl}", lang=self._lang)
                )
            )
        menu.addSeparator()
        more = menu.addAction(tr("Thêm khổ giấy...", "More Paper Sizes...", "다른 용지 크기...", lang=l))
        more.triggered.connect(lambda _c=False: self.open_page_setup_dialog("page"))

    def _build_print_area_menu(self, menu: QMenu) -> None:
        l = self._lang
        self._populate_menu_items(
            menu,
            (
                (tr("Đặt vùng in", "Set Print Area", "인쇄 영역 설정", lang=l), self._cmd_layout_print_area),
                *(
                    ((tr("Thêm vào vùng in", "Add to Print Area", "인쇄 영역에 추가", lang=l), lambda: self._cmd_layout_print_area(add=True)),)
                    if self.bridge.get_print_area()
                    else ()
                ),
                (tr("Xóa vùng in", "Clear Print Area", "인쇄 영역 지우기", lang=l), self._cmd_clear_print_area),
            ),
        )

    def _build_breaks_menu(self, menu: QMenu) -> None:
        l = self._lang
        self._populate_menu_items(
            menu,
            (
                (tr("Chèn ngắt trang", "Insert Page Break", "페이지 나누기 삽입", lang=l), lambda: self._cmd_set_page_break_enabled(True)),
                (tr("Bỏ ngắt trang", "Remove Page Break", "페이지 나누기 제거", lang=l), lambda: self._cmd_set_page_break_enabled(False)),
                None,
                (tr("Đặt lại tất cả ngắt trang", "Reset All Page Breaks", "모든 페이지 나누기 원래대로", lang=l), self._cmd_reset_all_page_breaks),
            ),
        )

    def _build_scale_width_menu(self, menu: QMenu) -> None:
        l = self._lang
        ps = self.bridge.get_page_setup()
        cur = int(ps.get("fit_to_width", 1)) if ps.get("fit_to_page") else 0
        for pages in (0, 1, 2, 3, 4, 5):
            lbl = (
                tr("Tự động", "Automatic", "자동", lang=l)
                if pages == 0
                else tr(f"{pages} trang", f"{pages} page" + ("s" if pages > 1 else ""), f"{pages}페이지", lang=l)
            )
            act = menu.addAction(lbl)
            act.setCheckable(True)
            act.setChecked(cur == pages)
            act.triggered.connect(lambda _c=False, p=pages: self._apply_scale_fit_width(p))

    def _build_scale_height_menu(self, menu: QMenu) -> None:
        l = self._lang
        ps = self.bridge.get_page_setup()
        cur = int(ps.get("fit_to_height", 1)) if ps.get("fit_to_page") else 0
        for pages in (0, 1, 2, 3, 4, 5):
            lbl = (
                tr("Tự động", "Automatic", "자동", lang=l)
                if pages == 0
                else tr(f"{pages} trang", f"{pages} page" + ("s" if pages > 1 else ""), f"{pages}페이지", lang=l)
            )
            act = menu.addAction(lbl)
            act.setCheckable(True)
            act.setChecked(cur == pages)
            act.triggered.connect(lambda _c=False, p=pages: self._apply_scale_fit_height(p))

    def _build_scale_pct_menu(self, menu: QMenu) -> None:
        l = self._lang
        ps = self.bridge.get_page_setup()
        cur = int(ps.get("scale", 100)) if not ps.get("fit_to_page") else -1
        for pct in (100, 90, 80, 75, 70, 50):
            act = menu.addAction(f"{pct}%")
            act.setCheckable(True)
            act.setChecked(cur == pct)
            act.triggered.connect(
                lambda _c=False, p=pct: self._set_page_setup_and_notify(
                    {"fit_to_page": False, "scale": p},
                    tr(f"Tỷ lệ in: {p}%", f"Print scale: {p}%", f"인쇄 배율: {p}%", lang=self._lang),
                )
            )
        menu.addSeparator()
        custom = menu.addAction(tr("Tỷ lệ tùy chỉnh...", "Custom Scale...", "사용자 지정 배율...", lang=l))
        custom.triggered.connect(lambda _c=False: self.open_page_setup_dialog("page"))

    def _make_table_style_icon(self, style_name: str):
        from PySide6.QtGui import QColor, QIcon, QPainter, QPen, QPixmap

        pal = self.bridge.get_table_style_palette(style_name)
        hdr = pal.get("header_fill_rgb") or 0x4472C4
        stripe = pal.get("first_stripe_rgb") or 0xD9E1F2
        pm = QPixmap(16, 16)
        pm.fill(Qt.GlobalColor.transparent)
        p = QPainter(pm)
        p.fillRect(1, 2, 14, 4, QColor((hdr >> 16) & 0xFF, (hdr >> 8) & 0xFF, hdr & 0xFF))
        p.fillRect(1, 6, 14, 4, QColor((stripe >> 16) & 0xFF, (stripe >> 8) & 0xFF, stripe & 0xFF))
        p.fillRect(1, 10, 14, 4, QColor("#FFFFFF"))
        p.setPen(QPen(QColor("#808080"), 1))
        p.drawRect(1, 2, 13, 12)
        p.end()
        return QIcon(pm)

    def _build_table_style_menu(self, menu: QMenu) -> None:
        tbl = self._active_table()
        cur_style = str(tbl.get("style_name", "")) if tbl is not None else ""
        sections = (
            ("Light", ("TableStyleLight1", "TableStyleLight2", "TableStyleLight9", "TableStyleLight16")),
            ("Medium", ("TableStyleMedium2", "TableStyleMedium4", "TableStyleMedium6", "TableStyleMedium9", "TableStyleMedium11")),
            ("Dark", ("TableStyleDark1", "TableStyleDark2", "TableStyleDark8", "TableStyleDark11")),
        )
        for sec_idx, (sec_name, style_ids) in enumerate(sections):
            if sec_idx > 0:
                menu.addSeparator()
            hdr = menu.addAction(f"{sec_name} Styles")
            hdr.setEnabled(False)
            for sname in style_ids:
                label = sname.replace("TableStyle", "").replace("Light", "Light ").replace("Medium", "Medium ").replace("Dark", "Dark ")
                act = menu.addAction(self._make_table_style_icon(sname), label)
                act.setCheckable(True)
                act.setChecked(sname.lower() == cur_style.lower())
                act.triggered.connect(lambda _c=False, sn=sname: self._apply_table_style(sn))

    def _apply_quick_cf_rule(self, spec: dict[str, Any], notice: str) -> None:
        self._dismiss_inline_editor()
        r0, c0, r1, c1 = self.bridge.selection_range()
        sqref = coord_to_a1(r0, c0) if (r0, c0) == (r1, c1) else f"{coord_to_a1(r0, c0)}:{coord_to_a1(r1, c1)}"
        try:
            self.bridge.add_cf_rule(sqref, spec)
            self.grid_canvas.update()
            self.status_bar.set_notice(notice)
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_clear_cf_rules(self, *, entire_sheet: bool) -> None:
        self._dismiss_inline_editor()
        try:
            if entire_sheet:
                self.bridge.clear_cf_rules()
                self.status_bar.set_notice("Cleared Conditional Formatting rules from entire sheet")
            else:
                r0, c0, r1, c1 = self.bridge.selection_range()
                self.bridge.clear_cf_rules(r0, c0, r1, c1)
                self.status_bar.set_notice("Cleared Conditional Formatting rules from selection")
            self.grid_canvas.update()
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _build_fn_category_menu(self, cat_key: str, menu: QMenu) -> None:
        from hms_excel.ui.dialogs.insert_function import _MOST_RECENTLY_USED

        all_fns = sorted(self.spec.worksheet_functions, key=lambda f: f.name.upper())
        by_name = {f.name.upper(): f for f in all_fns}

        def _fill_cat(target_menu: QMenu, cat: str) -> None:
            if cat == "__mru__":
                picked = [by_name[n] for n in _MOST_RECENTLY_USED if n in by_name]
                more_cat = "__mru__"
                more_lbl = "Insert Function..."
            else:
                picked = [f for f in all_fns if f.category.strip() == cat][:22]
                more_cat = cat
                more_lbl = f"More {cat} Functions..."
            for fn in picked:
                act = target_menu.addAction(fn.name)
                sig = f"{fn.name}({', '.join(fn.params)})"
                act.setToolTip(f"{sig} — {fn.category}" if fn.category else sig)
                act.triggered.connect(
                    lambda _c=False, nm=fn.name, ct=cat: self.open_insert_function_dialog(
                        initial_function=nm,
                        initial_category=ct,
                    )
                )
            target_menu.addSeparator()
            more_act = target_menu.addAction(more_lbl)
            more_act.triggered.connect(
                lambda _c=False, ct=more_cat: self.open_insert_function_dialog(initial_category=ct)
            )

        if cat_key == "__more__":
            for sub_cat in ("Statistical", "Engineering", "Information", "Database", "Web"):
                sub = menu.addMenu(sub_cat)
                _fill_cat(sub, sub_cat)
            menu.addSeparator()
            all_act = menu.addAction("Insert Function (Shift+F3)...")
            all_act.triggered.connect(lambda _c=False: self.open_insert_function_dialog())
        else:
            _fill_cat(menu, cat_key)

    @staticmethod
    def _make_cf_menu_icon(kind: str, colors: tuple[int, ...] = ()):
        from PySide6.QtGui import QColor, QIcon, QLinearGradient, QPainter, QPen, QPolygonF, QPixmap
        from PySide6.QtCore import QPointF

        pm = QPixmap(32, 32)
        pm.fill(Qt.GlobalColor.transparent)
        pm.setDevicePixelRatio(2.0)
        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        if kind == "data_bar":
            bar_c = QColor(f"#{colors[0] & 0xFFFFFF:06X}")
            p.fillRect(1, 2, 14, 12, QColor("#FFFFFF"))
            grad = QLinearGradient(2, 0, 12, 0)
            grad.setColorAt(0.0, bar_c)
            grad.setColorAt(1.0, bar_c.lighter(145))
            p.fillRect(2, 4, 10, 8, grad)
            p.setPen(QPen(QColor("#9CA3AF"), 1.0))
            p.drawRect(1, 2, 13, 11)
        elif kind == "color_scale":
            grad = QLinearGradient(2, 2, 2, 14)
            for idx, col in enumerate(colors):
                grad.setColorAt(idx / max(1, len(colors) - 1), QColor(f"#{col & 0xFFFFFF:06X}"))
            p.fillRect(1, 2, 14, 12, grad)
            p.setPen(QPen(QColor("#9CA3AF"), 1.0))
            p.drawRect(1, 2, 13, 11)
        elif kind == "icon_set":
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor("#107C41"))
            p.drawPolygon(QPolygonF([QPointF(3.5, 4.0), QPointF(1.2, 8.2), QPointF(5.8, 8.2)]))
            p.setBrush(QColor("#F59E0B"))
            p.drawPolygon(QPolygonF([QPointF(10.5, 8.0), QPointF(6.5, 5.8), QPointF(6.5, 10.2)]))
            p.setBrush(QColor("#C42B1C"))
            p.drawPolygon(QPolygonF([QPointF(13.0, 12.2), QPointF(10.7, 8.0), QPointF(15.3, 8.0)]))
        elif kind == "traffic_lights":
            for cx, col in ((3.2, "#107C41"), (8.0, "#F59E0B"), (12.8, "#C42B1C")):
                p.setBrush(QColor(col))
                p.setPen(QPen(QColor("#374151"), 0.8))
                p.drawEllipse(QPointF(cx, 8.0), 2.1, 2.1)
        else:
            fill_c = QColor(f"#{colors[0] & 0xFFFFFF:06X}") if colors else QColor("#FFC7CE")
            txt_c = QColor(f"#{colors[1] & 0xFFFFFF:06X}") if len(colors) > 1 else QColor("#9C0006")
            p.fillRect(1, 2, 14, 12, fill_c)
            p.setPen(QPen(txt_c, 1.4))
            p.drawLine(QPointF(4.0, 6.2), QPointF(11.5, 6.2))
            p.drawLine(QPointF(4.0, 9.6), QPointF(9.5, 9.6))
            p.setPen(QPen(QColor("#9CA3AF"), 1.0))
            p.drawRect(1, 2, 13, 11)
        p.end()
        return QIcon(pm)

    def _build_cond_format_menu(self, menu: QMenu) -> None:
        red_ic = self._make_cf_menu_icon("swatch", (0xFFC7CE, 0x9C0006))
        grn_ic = self._make_cf_menu_icon("swatch", (0xC6EFCE, 0x006100))
        ylw_ic = self._make_cf_menu_icon("swatch", (0xFFEB9C, 0x9C6500))

        l = self._lang
        hl = menu.addMenu(tr("Quy tắc tô sáng ô", "Highlight Cells Rules", "셀 강조 규칙", lang=l))
        hl.setIcon(red_ic)
        self._populate_menu_items(
            hl,
            (
                (tr("Lớn hơn...", "Greater Than...", "보다 큼...", lang=l), self.open_conditional_formatting_dialog, red_ic),
                (tr("Nhỏ hơn...", "Less Than...", "보다 작음...", lang=l), self.open_conditional_formatting_dialog, red_ic),
                (tr("Ở giữa...", "Between...", "해당 범위...", lang=l), self.open_conditional_formatting_dialog, ylw_ic),
                (tr("Văn bản chứa...", "Text That Contains...", "텍스트 포함...", lang=l), self.open_conditional_formatting_dialog, grn_ic),
                (tr("Giá trị trùng lặp", "Duplicate Values", "중복 값", lang=l), lambda: self._apply_quick_cf_rule(
                    {"kind": "unique_duplicate", "unique": False, "dxf": {"fill": {"pattern": "solid", "fg_rgb": 0xFFC7CE}, "font": {"color_rgb": 0x9C0006}}},
                    tr("Đã áp dụng quy tắc Giá trị trùng lặp", "Applied Duplicate Values formatting rule", "중복 값 규칙 적용됨", lang=self._lang),
                ), red_ic),
            ),
        )
        tb = menu.addMenu(tr("Quy tắc Trên/Dưới", "Top/Bottom Rules", "상위/하위 규칙", lang=l))
        tb.setIcon(grn_ic)
        self._populate_menu_items(
            tb,
            (
                (tr("10 mục cao nhất", "Top 10 Items", "상위 10개 항목", lang=l), lambda: self._apply_quick_cf_rule(
                    {"kind": "top_bottom", "rank": 10, "bottom": False, "percent": False, "dxf": {"fill": {"pattern": "solid", "fg_rgb": 0xFFC7CE}, "font": {"color_rgb": 0x9C0006}}},
                    tr("Đã áp dụng quy tắc Top 10", "Applied Top 10 formatting rule", "상위 10 규칙 적용됨", lang=self._lang),
                ), red_ic),
                (tr("Trên trung bình", "Above Average", "평균 초과", lang=l), lambda: self._apply_quick_cf_rule(
                    {"kind": "above_average", "above": True, "equal_average": False, "dxf": {"fill": {"pattern": "solid", "fg_rgb": 0xC6EFCE}, "font": {"color_rgb": 0x006100}}},
                    tr("Đã áp dụng quy tắc Trên trung bình", "Applied Above Average formatting rule", "평균 초과 규칙 적용됨", lang=self._lang),
                ), grn_ic),
            ),
        )
        bars = menu.addMenu(tr("Thanh dữ liệu", "Data Bars", "데이터 막대", lang=l))
        bars.setIcon(self._make_cf_menu_icon("data_bar", (0x638EC6,)))
        self._populate_menu_items(
            bars,
            (
                (tr("Thanh dữ liệu Xanh dương", "Blue Data Bar", "파란색 데이터 막대", lang=l), lambda: self._apply_quick_cf_rule(
                    {"kind": "data_bar", "min_cfvo": {"cfvo_type": "min"}, "max_cfvo": {"cfvo_type": "max"}, "color_rgb": 0x638EC6, "gradient": True, "show_value": True},
                    tr("Đã áp dụng Thanh dữ liệu Xanh dương", "Applied Blue Data Bar", "파란색 데이터 막대 적용됨", lang=self._lang),
                ), self._make_cf_menu_icon("data_bar", (0x638EC6,))),
                (tr("Thanh dữ liệu Xanh lá", "Green Data Bar", "녹색 데이터 막대", lang=l), lambda: self._apply_quick_cf_rule(
                    {"kind": "data_bar", "min_cfvo": {"cfvo_type": "min"}, "max_cfvo": {"cfvo_type": "max"}, "color_rgb": 0x63C384, "gradient": True, "show_value": True},
                    tr("Đã áp dụng Thanh dữ liệu Xanh lá", "Applied Green Data Bar", "녹색 데이터 막대 적용됨", lang=self._lang),
                ), self._make_cf_menu_icon("data_bar", (0x63C384,))),
                (tr("Thanh dữ liệu Đỏ", "Red Data Bar", "빨간색 데이터 막대", lang=l), lambda: self._apply_quick_cf_rule(
                    {"kind": "data_bar", "min_cfvo": {"cfvo_type": "min"}, "max_cfvo": {"cfvo_type": "max"}, "color_rgb": 0xFF555A, "gradient": True, "show_value": True},
                    tr("Đã áp dụng Thanh dữ liệu Đỏ", "Applied Red Data Bar", "빨간색 데이터 막대 적용됨", lang=self._lang),
                ), self._make_cf_menu_icon("data_bar", (0xFF555A,))),
                (tr("Thanh dữ liệu Cam", "Orange Data Bar", "주황색 데이터 막대", lang=l), lambda: self._apply_quick_cf_rule(
                    {"kind": "data_bar", "min_cfvo": {"cfvo_type": "min"}, "max_cfvo": {"cfvo_type": "max"}, "color_rgb": 0xFFB628, "gradient": True, "show_value": True},
                    tr("Đã áp dụng Thanh dữ liệu Cam", "Applied Orange Data Bar", "주황색 데이터 막대 적용됨", lang=self._lang),
                ), self._make_cf_menu_icon("data_bar", (0xFFB628,))),
                (tr("Thanh dữ liệu Tím", "Purple Data Bar", "보라색 데이터 막대", lang=l), lambda: self._apply_quick_cf_rule(
                    {"kind": "data_bar", "min_cfvo": {"cfvo_type": "min"}, "max_cfvo": {"cfvo_type": "max"}, "color_rgb": 0x7030A0, "gradient": True, "show_value": True},
                    tr("Đã áp dụng Thanh dữ liệu Tím", "Applied Purple Data Bar", "보라색 데이터 막대 적용됨", lang=self._lang),
                ), self._make_cf_menu_icon("data_bar", (0x7030A0,))),
            ),
        )
        cs = menu.addAction(
            self._make_cf_menu_icon("color_scale", (0x63BE7B, 0xFFEB84, 0xF8696B)),
            tr("Thang màu (Xanh - Vàng - Đỏ)", "Color Scales (Green - Yellow - Red)", "색조 (녹색 - 노랑 - 빨강)", lang=l),
        )
        cs.triggered.connect(lambda _c=False: self._apply_quick_cf_rule(
            {"kind": "color_scale", "points": [({"cfvo_type": "min"}, 0xF8696B), ({"cfvo_type": "percentile", "val": "50"}, 0xFFEB84), ({"cfvo_type": "max"}, 0x63BE7B)]},
            tr("Đã áp dụng quy tắc Thang màu", "Applied Color Scale rule", "색조 규칙 적용됨", lang=self._lang),
        ))
        cs_ryg = menu.addAction(
            self._make_cf_menu_icon("color_scale", (0xF8696B, 0xFFEB84, 0x63BE7B)),
            tr("Thang màu (Đỏ - Vàng - Xanh)", "Color Scales (Red - Yellow - Green)", "색조 (빨강 - 노랑 - 녹색)", lang=l),
        )
        cs_ryg.triggered.connect(lambda _c=False: self._apply_quick_cf_rule(
            {"kind": "color_scale", "points": [({"cfvo_type": "min"}, 0x63BE7B), ({"cfvo_type": "percentile", "val": "50"}, 0xFFEB84), ({"cfvo_type": "max"}, 0xF8696B)]},
            tr("Đã áp dụng Thang màu Đỏ-Vàng-Xanh", "Applied Red-Yellow-Green Color Scale", "빨강-노랑-녹색 색조 적용됨", lang=self._lang),
        ))
        ic = menu.addAction(
            self._make_cf_menu_icon("icon_set"),
            tr("Bộ biểu tượng (3 mũi tên)", "Icon Sets (3 Arrows)", "아이콘 집합 (화살표 3개)", lang=l),
        )
        ic.triggered.connect(lambda _c=False: self._apply_quick_cf_rule(
            {"kind": "icon_set", "icon_set": "3Arrows", "thresholds": [{"cfvo_type": "percent", "val": "0"}, {"cfvo_type": "percent", "val": "33"}, {"cfvo_type": "percent", "val": "67"}], "reverse": False, "show_value": True},
            tr("Đã áp dụng Bộ 3 mũi tên", "Applied 3 Arrows Icon Set", "화살표 3개 아이콘 집합 적용됨", lang=self._lang),
        ))
        ic_tl = menu.addAction(
            self._make_cf_menu_icon("traffic_lights"),
            tr("Bộ biểu tượng (3 đèn tín hiệu)", "Icon Sets (3 Traffic Lights)", "아이콘 집합 (신호등 3색)", lang=l),
        )
        ic_tl.triggered.connect(lambda _c=False: self._apply_quick_cf_rule(
            {"kind": "icon_set", "icon_set": "3TrafficLights1", "thresholds": [{"cfvo_type": "percent", "val": "0"}, {"cfvo_type": "percent", "val": "33"}, {"cfvo_type": "percent", "val": "67"}], "reverse": False, "show_value": True},
            tr("Đã áp dụng Bộ 3 đèn tín hiệu", "Applied 3 Traffic Lights Icon Set", "신호등 3색 아이콘 집합 적용됨", lang=self._lang),
        ))
        menu.addSeparator()
        clr = menu.addMenu(tr("Xóa quy tắc", "Clear Rules", "규칙 지우기", lang=l))
        self._populate_menu_items(
            clr,
            (
                (tr("Xóa quy tắc khỏi ô đang chọn", "Clear Rules from Selected Cells", "선택한 셀에서 규칙 지우기", lang=l), lambda: self._cmd_clear_cf_rules(entire_sheet=False)),
                (tr("Xóa quy tắc khỏi toàn bộ trang tính", "Clear Rules from Entire Sheet", "시트 전체에서 규칙 지우기", lang=l), lambda: self._cmd_clear_cf_rules(entire_sheet=True)),
            ),
        )
        mng = menu.addAction(tr("Quản lý quy tắc...", "Manage Rules...", "규칙 관리...", lang=l))
        mng.triggered.connect(lambda _c=False: self.open_conditional_formatting_dialog())

    def _set_calc_mode_choice(self, mode: str) -> None:
        self.bridge.set_calc_mode(mode)
        self.grid_canvas.update()
        self.status_bar.set_notice(tr(f"Đã đặt chế độ tính: {mode}", f"Calculation mode set to {mode.title()}", f"계산 옵션: {mode}", lang=self._lang))

    def _build_calc_options_menu(self, menu: QMenu) -> None:
        l = self._lang
        cur = str(self.bridge.get_calc_mode()).lower()
        for key, label in (
            ("auto", tr("Tự động", "Automatic", "자동", lang=l)),
            ("auto_except_tables", tr("Tự động trừ Bảng dữ liệu", "Automatic Except for Data Tables", "데이터 표 제외 자동", lang=l)),
            ("manual", tr("Thủ công", "Manual", "수동", lang=l)),
        ):
            act = menu.addAction(label)
            act.setCheckable(True)
            act.setChecked(cur == key)
            act.triggered.connect(lambda _c=False, m=key: self._set_calc_mode_choice(m))
        menu.addSeparator()
        recalc = menu.addAction(tr("Tính toán ngay (F9)", "Calculate Now (F9)", "지금 계산 (F9)", lang=l))
        recalc.triggered.connect(lambda _c=False: self._cmd_recalculate())
        recalc_sheet = menu.addAction(tr("Tính trang hiện tại (Shift+F9)", "Calculate Sheet (Shift+F9)", "시트 계산 (Shift+F9)", lang=l))
        recalc_sheet.triggered.connect(lambda _c=False: self._cmd_recalculate_sheet())
        recalc_all = menu.addAction(tr("Tính toàn bộ (Ctrl+Alt+F9)", "Calculate All (Ctrl+Alt+F9)", "모두 계산 (Ctrl+Alt+F9)", lang=l))
        recalc_all.triggered.connect(lambda _c=False: self._cmd_recalculate_all())

    def _build_zoom_menu(self, menu: QMenu) -> None:
        l = self._lang
        self._populate_menu_items(
            menu,
            (
                (tr("Phóng to 100%", "Zoom to 100%", "100% 확대/축소", lang=l), self._cmd_zoom_100),
                (tr("Thu phóng tùy chỉnh...", "Custom Zoom...", "사용자 지정 확대/축소...", lang=l), self.open_zoom_dialog),
            ),
        )

    def _build_chart_gallery_menu(self, menu: QMenu) -> None:
        self._populate_menu_items(
            menu,
            (
                ("Chart Builder Dialog...", self.open_chart_dialog),
                ("Combo Chart (Column + Line on 2nd Axis)...", lambda: self.open_chart_dialog(default_chart_type="combo_column_line_secondary")),
                None,
                ("Treemap", lambda: self._cmd_quick_chart("treemap")),
                ("Sunburst", lambda: self._cmd_quick_chart("sunburst")),
                ("Histogram", lambda: self._cmd_quick_chart("histogram")),
                ("Pareto", lambda: self._cmd_quick_chart("pareto")),
                ("Box & Whisker", lambda: self._cmd_quick_chart("box_whisker")),
                ("Waterfall", lambda: self._cmd_quick_chart("waterfall")),
                ("Funnel", lambda: self._cmd_quick_chart("funnel")),
                None,
                ("Bubble", lambda: self._cmd_quick_chart("bubble")),
                ("3D Bubble", lambda: self._cmd_quick_chart("bubble_3d")),
                ("Stock (High-Low-Close)", lambda: self._cmd_quick_chart("stock_hlc")),
                ("Stock (Open-High-Low-Close)", lambda: self._cmd_quick_chart("stock_ohlc")),
                ("Surface (3D Contour)", lambda: self._cmd_quick_chart("surface")),
                ("Surface (2D Heatmap)", lambda: self._cmd_quick_chart("surface_heatmap")),
                ("Surface (Wireframe)", lambda: self._cmd_quick_chart("surface_wireframe")),
                None,
                ("3D Clustered Column", lambda: self._cmd_quick_chart("column_3d_clustered")),
                ("3D Clustered Bar", lambda: self._cmd_quick_chart("bar_3d_clustered")),
                ("3D Pie", lambda: self._cmd_quick_chart("pie_3d")),
                ("3D Exploded Pie", lambda: self._cmd_quick_chart("pie_3d_exploded")),
            ),
        )

    def _build_data_model_menu(self, menu: QMenu) -> None:
        self._populate_menu_items(
            menu,
            (
                ("Manage Data Model & DAX...", self.open_data_model_dialog),
                ("Add Selected Range to Model", self._cmd_add_selection_to_model),
                ("PivotTable from Data Model...", self.open_pivot_builder),
            ),
        )

    def _build_get_data_menu(self, menu: QMenu) -> None:
        self._populate_menu_items(
            menu,
            (
                ("From Spreadsheet / ODS Workbook...", lambda: self.open_power_query_dialog("excel_workbook")),
                ("From Text/CSV...", lambda: self.open_power_query_dialog("csv")),
                ("From JSON Document...", lambda: self.open_power_query_dialog("json")),
                ("From Folder (Combine Files)...", lambda: self.open_power_query_dialog("combine_folder")),
                None,
                ("From ODBC / DSN (SQL Server, PostgreSQL, Access)...", lambda: self.open_power_query_dialog("odbc")),
                ("From SQLite Database...", lambda: self.open_power_query_dialog("sqlite")),
                None,
                ("From REST API (Headers / Auth / Pagination)...", lambda: self.open_power_query_dialog("rest_api")),
                ("From Web Page (HTML/JSON)...", lambda: self.open_power_query_dialog("web")),
                ("From Sheet Table / Range...", lambda: self.open_power_query_dialog("range")),
                None,
                ("Queries && Connections...", self.open_queries_connections_dialog),
                ("Edit Workbook Links...", self.open_edit_links_dialog),
                ("Refresh All Connections (Ctrl+Alt+F5)", self._cmd_refresh_all_data),
            ),
        )

    def _build_what_if_menu(self, menu: QMenu) -> None:
        self._populate_menu_items(
            menu,
            (
                ("Scenario Manager...", self.open_scenario_manager_dialog),
                ("Goal Seek...", self.open_goal_seek_dialog),
                ("Data Table...", self.open_data_table_dialog),
                None,
                ("Consolidate...", self.open_consolidate_dialog),
                ("Forecast Sheet...", self.open_forecast_sheet_dialog),
                None,
                ("Edit Workbook Links...", self.open_edit_links_dialog),
            ),
        )

    def _text_input_has_focus(self) -> bool:
        fw = QApplication.focusWidget()
        return (
            fw is self.grid_canvas.editor
            or fw is self.formula_bar.fx_input
            or fw is self.formula_bar.name_box
        )

    def _register_shortcuts(self) -> None:
        bindings: list[tuple[str, Callable[[], None]]] = [
            ("Ctrl+N", self.new_workbook),
            ("Ctrl+O", self.open_file_dialog),
            ("Ctrl+P", lambda: self.open_backstage("Print")),
            ("Ctrl+F2", lambda: self.open_backstage("Print")),
            ("Ctrl+S", self._cmd_save),
            ("Ctrl+Shift+S", self.save_file_as_dialog),
            ("Ctrl+Shift+U", self.formula_bar.toggle_expanded),
            ("F12", self.save_file_as_dialog),
            ("Ctrl+1", lambda: self.open_format_cells_dialog("number")),
            ("Ctrl+F", lambda: self.open_find_replace_dialog("find")),
            ("Ctrl+H", lambda: self.open_find_replace_dialog("replace")),
            ("Ctrl+G", self.open_goto_special_dialog),
            ("F5", self.open_goto_special_dialog),
            ("F9", self._cmd_recalculate),
            ("Shift+F3", self.open_insert_function_dialog),
            ("Ctrl+F3", self.open_name_manager_dialog),
            ("Ctrl+`", self._cmd_toggle_show_formulas),
            ("Ctrl+~", self._cmd_toggle_show_formulas),
            ("Ctrl+Shift+~", self._cmd_toggle_show_formulas),
            ("Ctrl+B", self._cmd_toggle_bold),
            ("Ctrl+I", self._cmd_toggle_italic),
            ("Ctrl+U", self._cmd_toggle_underline),
            ("Ctrl+5", self._cmd_toggle_strikethrough),
            ("Ctrl+T", self.open_create_table_dialog),
            ("Ctrl+L", self.open_create_table_dialog),
            ("Ctrl+Shift+L", self._cmd_toggle_filter),
            ("Ctrl+E", self._cmd_flash_fill),
            ("Ctrl+K", self.open_hyperlink_dialog),
            ("Ctrl+Alt+V", self.open_paste_special_dialog),
            ("Ctrl+;", self._cmd_insert_current_date),
            ("Ctrl+Shift+;", self._cmd_insert_current_time),
            ("Ctrl+:", self._cmd_insert_current_time),
            ("Ctrl+Shift+!", lambda: self._apply_num_format("#,##0.00")),
            ("Ctrl+!", lambda: self._apply_num_format("#,##0.00")),
            ("Ctrl+Shift+$", lambda: self._apply_num_format("$#,##0.00")),
            ("Ctrl+$", lambda: self._apply_num_format("$#,##0.00")),
            ("Ctrl+Shift+%", lambda: self._apply_num_format("0.00%")),
            ("Ctrl+%", lambda: self._apply_num_format("0.00%")),
            ("Ctrl+9", lambda: None if self.grid_canvas.is_editing() else self._cmd_set_rows_hidden(True)),
            ("Ctrl+Shift+(", lambda: None if self.grid_canvas.is_editing() else self._cmd_set_rows_hidden(False)),
            ("Ctrl+(", lambda: None if self.grid_canvas.is_editing() else self._cmd_set_rows_hidden(False)),
            ("Ctrl+0", lambda: None if self.grid_canvas.is_editing() else self._cmd_set_cols_hidden(True)),
            ("Ctrl+Shift+)", lambda: None if self.grid_canvas.is_editing() else self._cmd_set_cols_hidden(False)),
            ("Ctrl+)", lambda: None if self.grid_canvas.is_editing() else self._cmd_set_cols_hidden(False)),
            ("Ctrl+Shift++", self._cmd_insert_shortcut),
            ("Ctrl++", self._cmd_insert_shortcut),
            ("Ctrl+-", self._cmd_delete_shortcut),
            ("Alt+=", self._cmd_autosum),
            ("Ctrl+'", lambda: None if (self.formula_bar.fx_input.hasFocus() or self.formula_bar.name_box.hasFocus()) else self._cmd_ditto(formula=True)),
            ("Ctrl+Shift+'", lambda: None if (self.formula_bar.fx_input.hasFocus() or self.formula_bar.name_box.hasFocus()) else self._cmd_ditto(formula=False)),
            ('Ctrl+Shift+"', lambda: None if (self.formula_bar.fx_input.hasFocus() or self.formula_bar.name_box.hasFocus()) else self._cmd_ditto(formula=False)),
            ('Ctrl+"', lambda: None if (self.formula_bar.fx_input.hasFocus() or self.formula_bar.name_box.hasFocus()) else self._cmd_ditto(formula=False)),
            ("F1", lambda: self.open_help_dialog("topics")),
            ("Ctrl+F1", lambda: self.ribbon.set_collapsed(not self.ribbon.is_collapsed())),
            ("Alt+Q", self.ribbon.focus_tell_me),
            ("Alt+F8", self.open_automation_console_dialog),
            ("Alt+F11", self.open_vba_inspector_dialog),
            ("Shift+F2", self.open_comment_dialog),
        ]
        for seq, cb in bindings:
            sc = QShortcut(QKeySequence(seq), self)
            sc.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
            sc.activated.connect(lambda fn=cb: None if self.is_backstage_open() else fn())
            self._shortcuts.append(sc)
        for seq, cb in (
            ("Ctrl+Shift+F", self._focus_ribbon_font_family),
            ("Ctrl+Shift+P", self._focus_ribbon_font_size),
        ):
            sc = QShortcut(QKeySequence(seq), self)
            sc.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
            sc.activated.connect(lambda fn=cb: None if self.is_backstage_open() else fn())
            self._shortcuts.append(sc)
        grid_bindings: list[tuple[str, Callable[[], None]]] = [
            ("Ctrl+Y", lambda: None if self.grid_canvas.is_editing() else self._cmd_redo()),
            ("Shift+F10", lambda: None if self.grid_canvas.is_editing() else self.grid_canvas.open_context_menu_at_active_cell()),
            ("Shift+F11", lambda: None if self.grid_canvas.is_editing() else self.sheet_tabs.add_sheet()),
        ]
        for seq, cb in grid_bindings:
            sc = QShortcut(QKeySequence(seq), self.grid_canvas)
            sc.setContext(Qt.ShortcutContext.WidgetShortcut)
            sc.activated.connect(lambda fn=cb: None if self.is_backstage_open() else fn())
            self._grid_shortcuts.append(sc)

    def _index_action_labels(self) -> dict[str, str]:
        labels: dict[str, str] = {}
        for cmd in self.spec.qat_commands:
            labels.setdefault(cmd.action, cmd.label)
        for tab in (*self.spec.ribbon_tabs, *self.spec.contextual_tabs):
            for grp in tab.groups:
                for cmd in grp.commands:
                    labels.setdefault(cmd.action, cmd.label)
        return labels

    def execute_command(self, action: str) -> None:
        """Execute a Ribbon/QAT action or show a clean Phase 3+ notice."""
        handler = self._command_handlers.get(action)
        if handler is not None:
            handler()
            return
        label = self._action_labels.get(action, action)
        self.status_bar.set_notice(f"{label} ({action}) is scheduled for later Phase 3+ implementation")

    # ---- Backstage navigation ----

    @property
    def backstage(self) -> BackstageView:
        if self._backstage is None:
            from hms_excel.ui.backstage import BackstageView

            bs = BackstageView(
                self.bridge,
                parent=self,
                storage_mode_text=self._storage_mode_text,
                lang=self._lang,
            )
            bs.back_requested.connect(self.close_backstage)
            bs.recalculate_requested.connect(self._on_backstage_recalc)
            bs.show_gridlines_toggled.connect(self._set_gridlines_visible)
            bs.show_headings_toggled.connect(self._set_headings_visible)
            bs.show_formula_bar_toggled.connect(self._set_formula_bar_visible)
            bs.office_theme_changed.connect(self.set_office_theme)
            bs.language_changed.connect(self.apply_language)
            bs.autorecover_toggled.connect(lambda en: self.set_autorecover_options(en, None))
            bs.autorecover_interval_changed.connect(
                lambda mins: self.set_autorecover_options(self._autorecover_enabled, mins)
            )
            bs.trusted_macros_toggled.connect(
                lambda en: self.status_bar.set_notice(
                    "VBA document events enabled for current workbook"
                    if en
                    else "VBA document events disabled"
                )
            )
            bs.external_webservice_toggled.connect(
                lambda en: (
                    setattr(self, "_trust_banner_dismissed", False),
                    self._refresh_external_trust_bar(),
                    self.status_bar.set_notice(
                        "External WEBSERVICE connections enabled for current workbook"
                        if en
                        else "External WEBSERVICE connections disabled"
                    ),
                )
            )
            bs.new_workbook_requested.connect(self.new_workbook)
            bs.new_from_template_requested.connect(self._on_backstage_new_from_template)
            bs.open_requested.connect(self.open_file_dialog)
            bs.import_csv_requested.connect(self._open_csv_file_dialog)
            bs.open_file_requested.connect(self._on_backstage_open_recent)
            bs.save_requested.connect(self._on_backstage_save)
            bs.save_as_requested.connect(self.save_file_as_dialog)
            bs.export_csv_requested.connect(self.export_csv_dialog)
            bs.protect_sheet_requested.connect(self.open_protect_sheet_dialog)
            bs.protect_workbook_requested.connect(self.open_protect_workbook_dialog)
            bs.encrypt_workbook_requested.connect(self.open_encrypt_workbook_dialog)
            bs.allow_edit_ranges_requested.connect(self.open_allow_edit_ranges_dialog)
            bs.automation_console_requested.connect(self._open_automation_from_backstage)
            bs.vba_inspector_requested.connect(self._open_vba_from_backstage)
            bs.xll_manager_requested.connect(self._open_xll_from_backstage)
            bs.recalc_diagnostics_requested.connect(self._open_recalc_diag_from_backstage)
            bs.inspect_document_requested.connect(
                lambda: (self.close_backstage(), self.open_document_inspector_dialog())
            )
            bs.digital_signatures_requested.connect(
                lambda: (self.close_backstage(), self.open_digital_signatures_dialog())
            )
            bs.coauthor_requested.connect(
                lambda: (self.close_backstage(), self.open_coauthor_dialog())
            )
            bs.accessibility_requested.connect(
                lambda: (self.close_backstage(), self.open_accessibility_checker_dialog())
            )
            bs.close_requested.connect(self.close)
            bs.window_minimize_requested.connect(self.showMinimized)
            bs.window_maximize_requested.connect(self._toggle_maximize_restore)
            bs.window_close_requested.connect(self.close)
            bs.set_maximized_state(self.isMaximized())

            idx = self.workspace_stack.indexOf(self._backstage_placeholder)
            if idx >= 0:
                self.workspace_stack.removeWidget(self._backstage_placeholder)
                self._backstage_placeholder.deleteLater()
                self.workspace_stack.insertWidget(idx, bs)
            else:
                self.workspace_stack.addWidget(bs)
            self._backstage = bs
            bs.sync_display_flags(
                show_gridlines=self.grid_canvas.show_gridlines(),
                show_headings=self.grid_canvas.show_headings(),
                show_formula_bar=not self.formula_bar.isHidden(),
            )
            bs.set_office_theme(self._office_theme)
            bs.set_autorecover_prefs(self._autorecover_enabled, self._autorecover_interval_min)
            bs.set_lan_status_text(self._lan_status_text)
            bs.apply_theme(get_palette(self._office_theme))
        return self._backstage

    def _ui_prefs_path(self) -> Path | None:
        if self._user_data_dir is None:
            return None
        return self._user_data_dir / "ui_prefs.json"

    def _load_ui_prefs(self) -> dict[str, Any]:
        prefs_path = self._ui_prefs_path()
        if prefs_path is None or not prefs_path.exists():
            return {}
        try:
            loaded = json.loads(prefs_path.read_text(encoding="utf-8"))
            return loaded if isinstance(loaded, dict) else {}
        except Exception:
            return {}

    def _load_saved_office_theme(self) -> str:
        return normalize_theme_name(self._load_ui_prefs().get("office_theme"))

    def _save_ui_prefs(self) -> None:
        prefs_path = self._ui_prefs_path()
        if prefs_path is None:
            return
        try:
            prefs_path.parent.mkdir(parents=True, exist_ok=True)
            data = self._load_ui_prefs()
            data["language"] = self._lang
            data["office_theme"] = self._office_theme
            data["autorecover_enabled"] = self._autorecover_enabled
            data["autorecover_interval_minutes"] = self._autorecover_interval_min
            tmp_path = prefs_path.with_suffix(".tmp")
            tmp_path.write_text(json.dumps(data, indent=2), encoding="utf-8")
            os.replace(tmp_path, prefs_path)
        except Exception:
            pass

    def autorecover_enabled(self) -> bool:
        """Return whether periodic background AutoRecover snapshots are enabled."""
        return self._autorecover_enabled

    def autorecover_interval_minutes(self) -> int:
        """Return configured AutoRecover interval in minutes (1..120)."""
        return self._autorecover_interval_min

    def _configure_autorecover_timer(self) -> None:
        if self._recovery_dir is None:
            if self._autorecover_timer is not None:
                self._autorecover_timer.stop()
            return
        if self._autorecover_timer is None:
            timer = QTimer(self)
            timer.timeout.connect(self._on_autorecover_tick)
            self._autorecover_timer = timer
        if self._autorecover_enabled:
            self._autorecover_timer.start(self._autorecover_interval_min * 60 * 1000)
        else:
            self._autorecover_timer.stop()

    def set_autorecover_options(
        self,
        enabled: bool,
        interval_minutes: int | None = None,
        *,
        persist: bool = True,
    ) -> None:
        """Update AutoRecover interval/toggle and sync Backstage UI + ``ui_prefs.json``."""
        self._autorecover_enabled = bool(enabled)
        if interval_minutes is not None:
            self._autorecover_interval_min = max(1, min(120, int(interval_minutes)))
        if self._backstage is not None:
            self._backstage.set_autorecover_prefs(
                self._autorecover_enabled, self._autorecover_interval_min
            )
        self._configure_autorecover_timer()
        if persist:
            self._save_ui_prefs()

    def _ensure_autorecover_manager(self) -> Any:
        if self._autorecover_manager is None:
            from hms_excel.autorecover import AutoRecoverManager

            self._autorecover_manager = AutoRecoverManager(self._recovery_dir)
        return self._autorecover_manager

    def _clear_active_autorecover(self) -> None:
        if self._autorecover_manager is not None:
            self._autorecover_manager.clear_active_snapshot()

    def _on_autorecover_tick(self) -> None:
        if not self._autorecover_enabled or not self.bridge.is_dirty:
            return
        try:
            self.trigger_autorecover_save()
        except Exception:  # noqa: BLE001
            pass

    def trigger_autorecover_save(self, *, force: bool = False) -> Any:
        """Persist an AutoRecover snapshot if enabled and dirty (or ``force=True``)."""
        if self._recovery_dir is None:
            return None
        if self.bridge.is_read_only:
            return None
        if self._collab_controller is not None and self._collab_controller.is_guest_connected:
            return None
        if not self._autorecover_enabled and not force:
            return None
        if not self.bridge.is_dirty and not force:
            return None
        return self._ensure_autorecover_manager().save_snapshot(self.bridge)

    def list_orphaned_autorecover(self) -> list[Any]:
        """List uncleaned AutoRecover snapshots left behind by dead processes."""
        if self._recovery_dir is None:
            return []
        from hms_excel.autorecover import AutoRecoverManager

        return AutoRecoverManager.find_orphaned_snapshots(self._recovery_dir)

    def recover_autorecover_snapshot(
        self, snapshot: Any, *, password: str | None = None
    ) -> None:
        """Restore a crashed AutoRecover workbook cleanly without mutating MRU or stripping encryption."""
        self._load_with_password_retry(
            snapshot.title,
            lambda pw: self.bridge.load_workbook(
                snapshot.workbook_path,
                password=pw,
                trusted_macros=False,
                record_recent=False,
            ),
            password=password,
        )
        source_target = snapshot.source_path
        active_lan_host_name = ""
        if source_target and is_lan_shareable_workbook(source_target):
            existing_lock = read_sidecar_lock(source_target)
            if existing_lock is not None and is_lock_alive(existing_lock):
                active_lan_host_name = existing_lock.host_name
        if active_lan_host_name:
            self.bridge.mark_recovered_state(None)
        else:
            self.bridge.mark_recovered_state(source_target)
        self._ensure_autorecover_manager().discard_snapshot(snapshot)
        if self._autorecover_enabled and self._recovery_dir is not None:
            try:
                self.trigger_autorecover_save(force=True)
            except Exception:  # noqa: BLE001
                pass
        self._update_window_title()
        if active_lan_host_name:
            self.status_bar.set_notice(
                f"Đã khôi phục bản nháp tách biệt của {snapshot.title} vì '{active_lan_host_name}' đang làm Máy chủ trên file gốc — hãy Lưu bản sao (Save As)."
            )
        else:
            self.status_bar.set_notice(f"Recovered unsaved workbook: {snapshot.title}")

    def dismiss_autorecover_snapshot(self, snapshot: Any) -> None:
        """Discard an orphaned AutoRecover snapshot from disk cleanly."""
        self._ensure_autorecover_manager().discard_snapshot(snapshot)

    def check_and_offer_autorecover(
        self,
        prompt_handler: Callable[[list[Any]], str] | None = None,
        *,
        password: str | None = None,
    ) -> str:
        """Detect orphaned crash snapshots and restore/discard per user choice (returns action)."""
        orphans = self.list_orphaned_autorecover()
        if not orphans:
            return "none"
        latest = orphans[0]
        if prompt_handler is not None:
            choice = str(prompt_handler(orphans)).strip().lower()
        elif "pytest" in sys.modules or QApplication.platformName() == "offscreen":
            return "deferred"
        else:
            msg = QMessageBox(self)
            msg.setWindowTitle(
                tr("Khôi phục tài liệu - HMS-ECELL", "Document Recovery - HMS-ECELL", "문서 복구 - HMS-ECELL", lang=self._lang)
            )
            msg.setIcon(QMessageBox.Icon.Question)
            msg.setText(
                tr(
                    f"HMS-ECELL đã giữ lại {len(orphans)} sổ tính của lần làm việc bị ngắt.\n"
                    f"Mới nhất: {latest.title} ({latest.saved_at_utc}).\nMở lại sổ tính này?",
                    f"HMS-ECELL kept {len(orphans)} workbook(s) from a session that ended unexpectedly.\n"
                    f"Latest: {latest.title} ({latest.saved_at_utc}).\nOpen it again?",
                    f"비정상 종료된 작업에서 통합 문서 {len(orphans)}개를 보관했습니다.\n"
                    f"최신: {latest.title} ({latest.saved_at_utc}).\n다시 여시겠습니까?",
                    lang=self._lang,
                )
            )
            recover_btn = msg.addButton(
                tr("Khôi phục", "Recover", "복구", lang=self._lang), QMessageBox.ButtonRole.AcceptRole
            )
            discard_btn = msg.addButton(
                tr("Xóa tất cả", "Discard all", "모두 삭제", lang=self._lang),
                QMessageBox.ButtonRole.DestructiveRole,
            )
            msg.addButton(tr("Để sau", "Later", "나중에", lang=self._lang), QMessageBox.ButtonRole.RejectRole)
            msg.setDefaultButton(recover_btn)
            msg.exec()
            clicked = msg.clickedButton()
            if clicked is recover_btn:
                choice = "recover"
            elif clicked is discard_btn:
                choice = "discard"
            else:
                choice = "later"

        if choice == "recover":
            try:
                self.recover_autorecover_snapshot(latest, password=password)
            except ValueError as exc:
                self.status_bar.set_notice(f"Recovery deferred: {exc}")
                return "deferred"
            if len(orphans) > 1:
                # The others stay on disk and are offered at the next start.
                self.status_bar.set_notice(
                    tr(
                        f"Còn {len(orphans) - 1} sổ tính khác được giữ lại; HMS-ECELL sẽ hỏi lại ở lần mở sau.",
                        f"{len(orphans) - 1} more recovered workbook(s) kept; HMS-ECELL asks again next time.",
                        f"복구할 통합 문서가 {len(orphans) - 1}개 더 있습니다. 다음 실행 시 다시 묻습니다.",
                        lang=self._lang,
                    )
                )
            return "recovered"
        if choice == "discard":
            for snap in orphans:
                self.dismiss_autorecover_snapshot(snap)
            return "discarded"
        return "deferred"

    def office_theme(self) -> str:
        """Return active Office theme key (``colorful``, ``white``, or ``dark``)."""
        return self._office_theme

    def set_office_theme(self, theme_name: str, *, persist: bool = True) -> str:
        """Switch the runtime Office theme across Ribbon, FormulaBar, Grid, SheetTabs, StatusBar, and Backstage."""
        pal = set_theme(theme_name)
        self._office_theme = pal.name
        self.ribbon.apply_theme(pal)
        self.formula_bar.apply_theme(pal)
        self.grid_canvas.apply_theme(pal)
        self.sheet_tabs.apply_theme(pal)
        self.status_bar.apply_theme(pal)
        self._apply_trust_bar_theme(pal)
        self._apply_lan_bar_theme(pal)
        if self._backstage is not None:
            self._backstage.set_office_theme(pal.name)
            self._backstage.apply_theme(pal)
        self._sync_window_frame_margins()
        if persist:
            self._save_ui_prefs()
        theme_vi = {"colorful": "Màu sắc", "white": "Trắng", "dark": "Tối"}.get(pal.name, pal.label)
        theme_ko = {"colorful": "컬러풀", "white": "화이트", "dark": "다크"}.get(pal.name, pal.label)
        theme_lbl = tr(theme_vi, pal.label, theme_ko, lang=self._lang)
        self.status_bar.set_notice(
            tr(f"Giao diện: {theme_lbl}", f"App Theme: {theme_lbl}", f"테마: {theme_lbl}", lang=self._lang)
        )
        return pal.name

    def apply_language(self, lang: str, *, persist: bool = True) -> str:
        """Switch UI language across Ribbon, Backstage, FormulaBar, SheetTabs, StatusBar & menus live."""
        allow_disk_persist = bool(persist and (self._runtime_paths is not None or self._user_data_dir is None))
        clean = set_language(lang, self._runtime_paths, persist=allow_disk_persist)
        self._lang = clean
        if self._find_dialog is not None:  # it is kept between uses, in the old language
            self._find_dialog.close()
            self._find_dialog.deleteLater()
            self._find_dialog = None
        self.ribbon.apply_language(clean)
        self.formula_bar.apply_language(clean)
        self.sheet_tabs.apply_language(clean)
        self.status_bar.apply_language(clean)
        self.external_trust_label.setText(t("app.trust_msg", lang=clean))
        self.external_trust_enable_btn.setText(t("app.trust_enable", lang=clean))
        self.external_trust_dismiss_btn.setText(t("app.dismiss", lang=clean))
        self.lan_request_coedit_btn.setText(t("app.lan_req", lang=clean))
        self.lan_reload_btn.setText(t("app.lan_reload", lang=clean))
        self.lan_takeover_btn.setText(t("app.lan_takeover", lang=clean))
        self.lan_save_copy_btn.setText(t("app.lan_save_copy", lang=clean))
        self.lan_cancel_wait_btn.setText(t("app.lan_keep_ro", lang=clean))
        if self._backstage is not None:
            self._backstage.apply_language(clean)
        if persist:
            self._save_ui_prefs()
        self._update_window_title()
        self.status_bar.set_notice(
            tr("Ngôn ngữ: Tiếng Việt", "Language: English", "언어: 한국어", lang=clean)
        )
        return clean

    def _apply_trust_bar_theme(self, pal: Any) -> None:
        if pal.is_dark:
            bg, border, fg = "#3A2F1B", "#D29200", "#F3F2F1"
            btn_bg, btn_border = "#5A441E", "#E6B422"
        else:
            bg, border, fg = "#FFF4CE", "#F2C811", "#323130"
            btn_bg, btn_border = "#FFFFFF", "#C8A400"
        self.external_trust_bar.setStyleSheet(
            f"QFrame#external_trust_bar {{ background-color: {bg}; border-top: 1px solid {border}; border-bottom: 1px solid {border}; }}"
            f"QLabel#external_trust_label {{ color: {fg}; font-weight: 600; }}"
            f"QPushButton#external_trust_enable_btn {{ background-color: {btn_bg}; color: {fg}; border: 1px solid {btn_border}; padding: 2px 10px; border-radius: 2px; font-weight: 600; }}"
            f"QPushButton#external_trust_dismiss_btn {{ background: transparent; color: {fg}; border: none; padding: 2px 8px; }}"
        )

    def _apply_lan_bar_theme(self, pal: Any, *, mode: str = "readonly") -> None:
        if mode == "coedit":
            if pal.is_dark:
                bg, border, fg = "#1B3B5A", "#2C6396", "#E5F2FF"
                pri_bg, pri_fg, pri_bd = "#0F6CBD", "#FFFFFF", "#4AA3EB"
                act_bg, act_bd = "#24496E", "#4A7EB0"
            else:
                bg, border, fg = "#E6F2FB", "#93C5F2", "#0C3B5E"
                pri_bg, pri_fg, pri_bd = "#0F6CBD", "#FFFFFF", "#0F6CBD"
                act_bg, act_bd = "#FFFFFF", "#77B5EC"
        else:
            if pal.is_dark:
                bg, border, fg = "#3A2F1B", "#D29200", "#F3F2F1"
                pri_bg, pri_fg, pri_bd = "#B87A00", "#FFFFFF", "#E6B422"
                act_bg, act_bd = "#5A441E", "#E6B422"
            else:
                bg, border, fg = "#FFF4CE", "#F2C811", "#323130"
                pri_bg, pri_fg, pri_bd = "#107C10", "#FFFFFF", "#107C10"
                act_bg, act_bd = "#FFFFFF", "#C8A400"
        self.lan_info_bar.setStyleSheet(
            f"QFrame#lan_info_bar {{ background-color: {bg}; border-top: 1px solid {border}; border-bottom: 1px solid {border}; }}"
            f"QLabel#lan_info_label {{ color: {fg}; font-weight: 600; }}"
            f"QPushButton#lan_primary_btn {{ background-color: {pri_bg}; color: {pri_fg}; border: 1px solid {pri_bd}; padding: 2px 10px; border-radius: 2px; font-weight: 600; }}"
            f"QPushButton#lan_action_btn {{ background-color: {act_bg}; color: {fg}; border: 1px solid {act_bd}; padding: 2px 10px; border-radius: 2px; font-weight: 600; }}"
            f"QPushButton#lan_dismiss_btn {{ background: transparent; color: {fg}; border: 1px solid {act_bd}; padding: 2px 8px; border-radius: 2px; }}"
        )

    def _on_workbook_reset_trust_bar(self) -> None:
        self._trust_banner_dismissed = False
        self._refresh_external_trust_bar()

    def _refresh_external_trust_bar(self) -> None:
        blocked = self.bridge.blocked_webservice_urls()
        should_show = (
            bool(blocked)
            and not self.bridge.external_webservice_enabled
            and not self._trust_banner_dismissed
        )
        if should_show:
            count_note = f" ({len(blocked)} URL blocked)" if len(blocked) == 1 else f" ({len(blocked)} URLs blocked)"
            self.external_trust_label.setText(
                f"SECURITY WARNING: External WEBSERVICE data connections have been disabled{count_note}."
            )
        self.external_trust_bar.setVisible(should_show)

    def _enable_external_webservice_content(self) -> None:
        self._trust_banner_dismissed = False
        self.bridge.set_external_webservice_enabled(True)
        self._refresh_external_trust_bar()
        self.grid_canvas.update()
        self.status_bar.set_notice("External WEBSERVICE connections enabled for current workbook")

    def _dismiss_external_trust_bar(self) -> None:
        self._trust_banner_dismissed = True
        self.external_trust_bar.setVisible(False)

    def is_backstage_open(self) -> bool:
        return self._backstage is not None and self.workspace_stack.currentWidget() is self._backstage

    def open_backstage(self, section: str = "Info") -> None:
        self._dismiss_inline_editor()
        self._alt_tap_armed = False
        self._alt_dismiss_on_release = False
        self.ribbon.set_keytips_visible(False)
        for sc in self._shortcuts:
            sc.setEnabled(False)
        self.backstage.sync_display_flags(
            show_gridlines=self.grid_canvas.show_gridlines(),
            show_headings=self.grid_canvas.show_headings(),
            show_formula_bar=not self.formula_bar.isHidden(),
        )
        self.backstage.set_office_theme(self._office_theme)
        self.backstage.set_autorecover_prefs(
            self._autorecover_enabled, self._autorecover_interval_min
        )
        chart = self._selected_chart()
        self.backstage.offer_print_objects(None if chart is None else int(chart["id"]))
        self.backstage.select_section(section)
        self.workspace_stack.setCurrentWidget(self.backstage)
        self.status_bar.setVisible(False)
        self.backstage.setFocus()

    def close_backstage(self) -> None:
        if not self.is_backstage_open():
            return
        self.workspace_stack.setCurrentWidget(self.workbook_workspace)
        self.status_bar.setVisible(True)
        for sc in self._shortcuts:
            sc.setEnabled(True)
        self._sync_view_toggles()
        self.ribbon.sync_active_cell_state()
        self.grid_canvas.setFocus()

    def _on_backstage_recalc(self) -> None:
        self.grid_canvas.update()
        self.status_bar.set_notice("Workbook recalculated")

    def _on_backstage_open_recent(self, path: str) -> None:
        if not self._confirm_unsaved_changes("open another workbook"):
            return
        try:
            self.open_file(path)
        except (OSError, ValueError) as exc:
            self.status_bar.set_notice(f"Unable to open {path}: {exc}")

    def _on_backstage_new_from_template(self, template: str = "") -> None:
        self.new_from_template(template)

    def new_from_template(self, template: str | Path = "") -> None:
        """Create a fresh unsaved workbook from a built-in template id or ``.xltx``/``.xltm`` file."""
        tpl = str(template).strip()
        if not tpl:
            chosen, _ = QFileDialog.getOpenFileName(
                self,
                localize.say("Open Template"),
                str(Path.cwd()),
                "Spreadsheet Templates (*.xltx *.xltm);;All Files (*)",
            )
            if not chosen:
                return
            tpl = chosen
        if not self._confirm_unsaved_changes("create a workbook from a template"):
            return
        try:
            self.bridge.new_from_template(tpl)
            self._teardown_lan_session_for_replace()
            self._clear_active_autorecover()
            self.close_backstage()
            self._update_window_title()
            label = Path(tpl).name if ("\\" in tpl or "/" in tpl or "." in tpl) else tpl.replace("_", " ").title()
            self.status_bar.set_notice(f"Created workbook from template: {label}")
        except (OSError, ValueError) as exc:
            self.status_bar.set_notice(f"Unable to open template {tpl}: {exc}")

    def _on_backstage_save(self) -> None:
        cur = self.bridge.current_file_path
        if cur is not None:
            try:
                self.save_file()
            except (OSError, ValueError) as exc:
                self.close_backstage()
                self.status_bar.set_notice(f"Save failed: {exc}")
        else:
            self.save_file_as_dialog()

    def _alive_window_group(self) -> list[ExcelMainWindow]:
        alive: list[ExcelMainWindow] = []
        for win in list(self._window_group):
            try:
                _ = win.windowTitle()
                alive.append(win)
            except RuntimeError:
                pass
        self._window_group[:] = alive
        return alive

    def setWindowTitle(self, title: str) -> None:
        super().setWindowTitle(title)
        if hasattr(self, "ribbon") and hasattr(self.ribbon, "title_label"):
            self.ribbon.title_label.setText(title)

    def _toggle_maximize_restore(self) -> None:
        if self.isMaximized():
            self.showNormal()
        else:
            self.showMaximized()

    def _sync_window_frame_margins(self) -> None:
        pal = get_palette(getattr(self, "_office_theme", "colorful"))
        if self.isMaximized():
            self.setContentsMargins(0, 0, 0, 0)
            self.setStyleSheet("")
        else:
            self.setContentsMargins(1, 1, 1, 1)
            self.setStyleSheet(
                f"QMainWindow#hms_main_window {{ background-color: {pal.grid_line}; }}"
            )

    def changeEvent(self, event: Any) -> None:
        super().changeEvent(event)
        if event.type() == QEvent.Type.WindowStateChange:
            maximized = self.isMaximized()
            self.ribbon.set_maximized_state(maximized)
            if self._backstage is not None:
                self._backstage.set_maximized_state(maximized)
            self._sync_window_frame_margins()

    def nativeEvent(self, eventType: Any, message: Any) -> tuple[bool, int]:  # noqa: N802, N803
        hit, code = handle_win32_nchittest(self, bytes(eventType), int(message))
        if hit:
            return True, code
        return super().nativeEvent(eventType, message)

    def _update_window_title(self) -> None:
        path = self.bridge.current_file_path
        name = Path(path).name if path else "Book1"
        group = self._alive_window_group()
        if len(group) > 1 and self in group:
            name = f"{name}:{group.index(self) + 1}"
        ro_tag = f" {t('app.ro_tag', lang=self._lang)}" if self.bridge.is_read_only else ""
        star = "*" if (self.bridge.is_dirty and not self.bridge.is_read_only) else ""
        if len(self.bridge.selected_sheets()) > 1:
            name = f"{name}  [{tr('Nhóm', 'Group', '그룹', lang=self._lang)}]"
        title = f"{name}{ro_tag}{star} - HMS-ECELL"
        self.setWindowTitle(title)

    def _sync_group_titles(self) -> None:
        for win in self._alive_window_group():
            win._update_window_title()

    # ---- File Open / Save / CSV / New Lifecycle ----

    def set_unsaved_prompt_handler(
        self, handler: Callable[[str], str] | None
    ) -> None:
        """Install non-blocking unsaved-changes handler returning 'save', 'discard', or 'cancel'."""
        self._unsaved_prompt_handler = handler

    def _confirm_unsaved_changes(self, action_desc: str = "close") -> bool:
        self._dismiss_inline_editor()
        if self._bypass_unsaved_prompt or not self.bridge.is_dirty:
            return True
        ctrl = self._collab_controller
        is_guest_coedit = bool(
            ctrl is not None and ctrl.is_guest_connected and ctrl.is_approved
        )
        cur_path = self.bridge.current_file_path
        shared_path = ctrl.shared_file_path if ctrl is not None else None
        blocked_guest_target = bool(
            ctrl is not None
            and not ctrl.is_hosting
            and shared_path
            and cur_path
            and canonical_path_key(cur_path) == canonical_path_key(shared_path)
            and not is_guest_coedit
        )
        if self._unsaved_prompt_handler is not None:
            choice = str(self._unsaved_prompt_handler(action_desc)).strip().lower()
        elif "pytest" in sys.modules or QApplication.platformName() == "offscreen":
            return True
        else:
            box = QMessageBox(self)
            box.setWindowTitle("HMS-ECELL")
            box.setIcon(QMessageBox.Icon.Warning)
            if is_guest_coedit and not self.bridge.is_read_only and ctrl is not None:
                hname = ctrl.host_display_name or "Máy chủ"
                box.setText(
                    f"Bạn đang cùng chỉnh sửa qua LAN với Máy chủ '{hname}'.\n"
                    f"Bạn muốn làm gì với các thay đổi chưa lưu trước khi {action_desc}?"
                )
                save_btn = box.addButton(
                    "Lưu vào bản chính (Máy chủ)", QMessageBox.ButtonRole.AcceptRole
                )
                discard_btn = box.addButton(
                    "Bỏ thay đổi của tôi", QMessageBox.ButtonRole.DestructiveRole
                )
            else:
                lang = self._lang
                box.setText(
                    tr(
                        "Bạn có muốn lưu các thay đổi trước khi tiếp tục không?",
                        f"Want to save your changes before you {action_desc}?",
                        "계속하기 전에 변경 내용을 저장하시겠습니까?",
                        lang=lang,
                    )
                )
                save_btn = box.addButton(
                    tr("Lưu", "Save", "저장", lang=lang), QMessageBox.ButtonRole.AcceptRole
                )
                discard_btn = box.addButton(
                    tr("Không lưu", "Don't Save", "저장 안 함", lang=lang),
                    QMessageBox.ButtonRole.DestructiveRole,
                )
            cancel_btn = box.addButton(
                tr("Hủy", "Cancel", "취소", lang=self._lang), QMessageBox.ButtonRole.RejectRole
            )
            box.setDefaultButton(save_btn)
            box.exec()
            clicked = box.clickedButton()
            if clicked is save_btn:
                choice = "save"
            elif clicked is discard_btn:
                choice = "discard"
            elif clicked is cancel_btn or clicked is None:
                choice = "cancel"
            else:
                choice = "cancel"

        if choice == "cancel":
            return False
        if choice == "save":
            if blocked_guest_target:
                self.status_bar.set_notice(
                    "Mất kết nối tới Máy chủ — hãy lưu thành một bản sao (Save As) để giữ thay đổi."
                )
                self.save_file_as_dialog()
                return not self.bridge.is_dirty
            if is_guest_coedit and ctrl is not None:
                self._lan_guest_save_error = None
                try:
                    self.save_file()
                except (OSError, ValueError) as exc:
                    self.status_bar.set_notice(f"Save failed: {exc}")
                    return False
                deadline = time.monotonic() + 3.0
                while (
                    self.bridge.is_dirty
                    and self._lan_guest_save_error is None
                    and time.monotonic() < deadline
                ):
                    ctrl.pump_messages()
                    QApplication.processEvents()
                    time.sleep(0.01)
                if self._lan_guest_save_error is not None:
                    notice = f"Máy chủ không thể lưu thay đổi: {self._lan_guest_save_error}"
                    self.status_bar.set_notice(notice)
                    if not ("pytest" in sys.modules or QApplication.platformName() == "offscreen"):
                        QMessageBox.warning(
                            self,
                            "Lưu bản chính thất bại",
                            f"{notice}\nĐã hủy {action_desc} để tránh mất dữ liệu.",
                        )
                    return False
                if self.bridge.is_dirty:
                    notice = "Máy chủ không phản hồi kịp yêu cầu lưu — hủy để giữ thay đổi của bạn."
                    self.status_bar.set_notice(notice)
                    if not ("pytest" in sys.modules or QApplication.platformName() == "offscreen"):
                        QMessageBox.warning(self, "Quá thời gian chờ Máy chủ", notice)
                    return False
                return True
            if cur_path is not None:
                try:
                    self.save_file()
                except (OSError, ValueError) as exc:
                    self.status_bar.set_notice(f"Save failed: {exc}")
                    return False
            else:
                self.save_file_as_dialog()
            if self.bridge.is_dirty:
                return False
        return True

    def _is_primary_collab_window(self) -> bool:
        group = self._alive_window_group()
        return not group or group[0] is self

    def _is_primary_approval_window(self) -> bool:
        group = self._alive_window_group()
        if not group:
            return True
        for w in group:
            if getattr(w, "_access_approval_handler", None) is not None:
                return w is self
        for w in group:
            try:
                if w.isActiveWindow():
                    return w is self
            except RuntimeError:
                pass
        return group[0] is self

    def _sync_lan_state_to_siblings(self) -> None:
        for sib in self._alive_window_group():
            if sib is self:
                continue
            try:
                sib._lan_read_only_path = self._lan_read_only_path
                sib._lan_read_only_mtime = self._lan_read_only_mtime
                sib._lan_read_only_host_name = self._lan_read_only_host_name
                sib._lan_failover_ready = self._lan_failover_ready
                sib._lan_reload_available = self._lan_reload_available
                sib._refresh_lan_ui()
            except RuntimeError:
                pass

    def _attach_shared_collab_controller(self, ctrl: CoAuthorController) -> None:
        if self._collab_controller is ctrl and self._collab_connections:
            return
        self._disconnect_collab_signals()
        self._collab_controller = ctrl
        for sig, slot in (
            (ctrl.peers_changed, self.grid_canvas.set_remote_peers),
            (ctrl.status_message, self.status_bar.set_notice),
            (ctrl.conflict_detected, self._on_collab_conflict),
            (ctrl.access_requested, self._on_lan_access_requested),
            (ctrl.access_decision_received, self._on_lan_access_decision),
            (ctrl.host_save_requested, self._on_lan_host_save_requested),
            (ctrl.save_committed, self._on_lan_save_committed),
            (ctrl.save_failed_received, self._on_lan_save_failed),
            (ctrl.host_closing_received, self._on_lan_host_closing),
            (ctrl.session_changed, self._on_collab_session_changed),
        ):
            sig.connect(slot)
            self._collab_connections.append((sig, slot))
        self.grid_canvas.set_remote_peers(ctrl.all_peers)
        self._refresh_lan_ui()

    def _disconnect_collab_signals(self) -> None:
        for sig, slot in self._collab_connections:
            try:
                sig.disconnect(slot)
            except (RuntimeError, TypeError):
                pass
        self._collab_connections.clear()

    def _on_collab_conflict(self, _conflict: Any) -> None:
        if self._is_primary_collab_window():
            self.open_coauthor_dialog()

    def _on_collab_session_changed(self) -> None:
        self._refresh_lan_ui()

    @property
    def collab_controller(self) -> CoAuthorController:
        """Lazily initialize the shared Co-Authoring WebSocket/LAN controller per bridge."""
        shared = getattr(self.bridge, "_shared_collab_controller", None)
        if shared is None:
            from hms_excel.collab import CoAuthorController

            shared = CoAuthorController(self.bridge, parent=self.bridge)
            self.bridge._shared_collab_controller = shared
        if self._collab_controller is not shared or not self._collab_connections:
            self._attach_shared_collab_controller(shared)
            for sib in self._alive_window_group():
                if sib is not self and (
                    sib._collab_controller is not shared or not sib._collab_connections
                ):
                    sib._attach_shared_collab_controller(shared)
        return shared

    def _close_child_dialogs(self) -> None:
        for attr in (
            "_custom_views_dialog",
            "_watch_window_dialog",
            "_arrange_windows_dialog",
            "_officejs_pane_dialog",
            "_vba_inspector_dialog",
        ):
            dlg = getattr(self, attr, None)
            if dlg is not None:
                setattr(self, attr, None)
                try:
                    dlg.close()
                except RuntimeError:
                    pass

    def _connect_bridge(self, sig: Any, slot: Any) -> None:
        sig.connect(slot)
        self._bridge_connections.append((sig, slot))

    def _disconnect_bridge_signals(self) -> None:
        for sig, slot in self._bridge_connections:
            try:
                sig.disconnect(slot)
            except (RuntimeError, TypeError):
                pass
        self._bridge_connections.clear()

    def _on_bridge_title_sync(self, *_args: Any) -> None:
        self._update_window_title()

    def _on_bridge_sheet_a11y(self, _sheet: str) -> None:
        notify_ui_accessibility(
            self.sheet_tabs, value=self.bridge.active_sheet(), selection=True
        )

    def _on_bridge_sel_a11y(self, *_args: Any) -> None:
        notify_ui_accessibility(
            self.formula_bar, value=self.formula_bar.fx_input.toPlainText()
        )

    def _on_bridge_view_or_prot_sync(self, *_args: Any) -> None:
        self._on_protection_or_view_changed()

    def _is_watch_window_open(self) -> bool:
        dlg = getattr(self, "_watch_window_dialog", None)
        if dlg is None:
            return False
        try:
            return bool(dlg.isVisible())
        except RuntimeError:
            return False

    def _on_watch_window_destroyed(self, *_args: Any) -> None:
        if getattr(self, "_closing", False):
            return
        try:
            self.ribbon.sync_page_and_protection_state()
        except RuntimeError:
            pass

    def set_vba_input_box_handler(
        self, handler: Callable[[str, str, str], str | None] | None
    ) -> None:
        """Install an optional custom handler for VBA ``InputBox`` prompts."""
        self._vba_input_box_prompt_handler = handler

    def _handle_vba_input_box(
        self, prompt: str, title: str, default: str
    ) -> str | None:
        if self._vba_input_box_prompt_handler is not None:
            return self._vba_input_box_prompt_handler(prompt, title, default)
        text, ok = QInputDialog.getText(
            self,
            title or "HMS-ECELL",
            prompt or "",
            text=default or "",
        )
        return text if ok else None

    def closeEvent(self, event: QCloseEvent) -> None:
        self._dismiss_inline_editor()
        siblings = [w for w in self._alive_window_group() if w is not self]
        is_last = len(siblings) == 0
        if is_last and not self.bridge.fire_workbook_before_close():
            self.status_bar.set_notice("Close cancelled by Workbook_BeforeClose event")
            event.ignore()
            return
        if is_last and not self._confirm_unsaved_changes("close"):
            event.ignore()
            return
        self._closing = True
        self._lan_watch_probe_gen += 1
        if self in self._window_group:
            self._window_group.remove(self)
        if self._autorecover_timer is not None:
            self._autorecover_timer.stop()
        self._lan_watch_timer.stop()
        self._disconnect_collab_signals()
        self._disconnect_bridge_signals()
        self.grid_canvas._disconnect_bridge_signals()
        self.ribbon.set_watch_window_open_provider(None)
        self.ribbon.bind_bridge(None)
        if is_last:
            self._clear_active_autorecover()
            if self._collab_controller is not None:
                self._collab_controller.disconnect_session(
                    announce_close=self._collab_controller.is_hosting,
                    saved=not self.bridge.is_dirty,
                )
            if getattr(self.bridge, "_shared_collab_controller", None) is self._collab_controller:
                self.bridge._shared_collab_controller = None
        else:
            if self.bridge.parent() is self and siblings:
                self.bridge.setParent(siblings[0])
            if siblings and self.bridge.is_read_only and self._lan_read_only_path:
                sib0 = siblings[0]
                if not sib0._lan_read_only_path:
                    sib0._lan_read_only_path = self._lan_read_only_path
                    sib0._lan_read_only_mtime = self._lan_read_only_mtime
                    sib0._lan_read_only_host_name = self._lan_read_only_host_name
                    sib0._lan_failover_ready = self._lan_failover_ready
                    sib0._lan_reload_available = self._lan_reload_available
                sib0._lan_watch_timer.start()
                sib0._refresh_lan_ui()
        self.grid_canvas.hide_mini_toolbar()
        self._close_child_dialogs()
        app_inst = QApplication.instance()
        if app_inst is not None:
            try:
                app_inst.removeEventFilter(self)
            except RuntimeError:
                pass
        for sib in siblings:
            try:
                sib._update_window_title()
            except RuntimeError:
                pass
        super().closeEvent(event)

    def new_workbook(self) -> None:
        self._dismiss_inline_editor()
        if not self._confirm_unsaved_changes("create a new workbook"):
            return
        self._teardown_lan_session_for_replace()
        self.close_backstage()
        self.bridge.new_workbook()
        self._clear_active_autorecover()
        self._refresh_lan_ui()
        self._sync_lan_state_to_siblings()
        self.status_bar.set_notice("Created new workbook")

    def set_password_prompt_handler(
        self, handler: Callable[[str, str], str | None] | None
    ) -> None:
        self._password_prompt_handler = handler

    def _prompt_password(self, title: str, message: str) -> str | None:
        if self._password_prompt_handler is not None:
            return self._password_prompt_handler(title, message)
        dlg = _dialogs().PasswordPromptDialog(title, message, parent=self)
        if dlg.exec():
            return dlg.password()
        return None

    def _load_with_password_retry(
        self,
        label: str,
        loader: Callable[[str | None], None],
        *,
        password: str | None = None,
    ) -> None:
        cur_pw = password
        for attempt in range(3):
            try:
                loader(cur_pw)
                return
            except ValueError as exc:
                low = str(exc).lower()
                is_pw_err = any(k in low for k in ("password", "encrypted", "cipher", "unlock"))
                if not is_pw_err or password is not None:
                    raise
                prompt_msg = (
                    f"Incorrect password. Retry entering password for '{label}':"
                    if attempt > 0
                    else f"'{label}' is password protected.\nEnter password:"
                )
                entered = self._prompt_password("Password", prompt_msg)
                if entered is None:
                    raise ValueError("Password entry cancelled") from exc
                cur_pw = entered

    def set_shared_open_handler(
        self, handler: Callable[[Path, Any, bool], str] | None
    ) -> None:
        """Install optional non-blocking handler for the 2-choice LAN shared open prompt."""
        self._shared_open_handler = handler

    def set_access_approval_handler(
        self, handler: Callable[[str, str, str], tuple[str, bool]] | None
    ) -> None:
        """Install optional non-blocking handler for Host Co-Editing confirmation requests."""
        self._access_approval_handler = handler

    def set_lan_path_detector(
        self, detector: Callable[[Path], bool] | None
    ) -> None:
        """Install optional predicate treated as a network share alongside ``is_network_path``."""
        self._lan_path_detector = detector

    def set_auto_share_network_files(self, enabled: bool) -> None:
        """Enable or disable automatic LAN Host startup on first-open network workbooks."""
        self._auto_share_network_files = bool(enabled)

    @staticmethod
    def _default_lan_display_name() -> str:
        try:
            user = os.environ.get("USERNAME") or os.environ.get("USER") or ""
            host = socket.gethostname() or ""
            if user and host:
                return f"{user}@{host}"
            return user or host or "User"
        except Exception:
            return "User"

    def _should_auto_share_lan_file(self, path: Path) -> bool:
        if not self._auto_share_network_files or not is_lan_shareable_workbook(path):
            return False
        if is_network_path(path):
            return True
        if self._lan_path_detector is not None and bool(self._lan_path_detector(path)):
            return True
        return False

    def _record_lan_watch_path(self, path: str | Path | None, *, host_name: str = "") -> None:
        if not path:
            self._lan_read_only_path = None
            self._lan_read_only_mtime = 0.0
            self._lan_read_only_host_name = ""
            return
        p = Path(path)
        self._lan_read_only_path = str(p)
        try:
            self._lan_read_only_mtime = p.stat().st_mtime
        except OSError:
            self._lan_read_only_mtime = 0.0
        self._lan_read_only_host_name = host_name

    def _teardown_lan_session_for_replace(self) -> None:
        self._lan_watch_timer.stop()
        self._lan_watch_probe_gen += 1
        self._lan_read_only_path = None
        self._lan_read_only_mtime = 0.0
        self._lan_read_only_host_name = ""
        self._lan_failover_ready = False
        self._lan_reload_available = False
        if self._collab_controller is not None and self._collab_controller.is_connected:
            self._collab_controller.disconnect_session(
                announce_close=self._collab_controller.is_hosting,
                saved=not self.bridge.is_dirty,
            )
        if self.bridge.is_read_only:
            self.bridge.set_read_only(False)
        self._refresh_lan_ui()
        self._sync_lan_state_to_siblings()

    def _ensure_host_encryption_password_if_needed(self, path: Path) -> bool:
        """Guarantee Host failover never strips workbook password encryption."""
        ctrl = self._collab_controller
        disk_enc = is_lan_shareable_workbook(path) and WorkbookBridge.looks_encrypted_file(path)
        remote_enc = bool(ctrl is not None and ctrl.is_remote_encrypted)
        if not disk_enc and not remote_enc:
            return True
        if self.bridge.has_encryption_password:
            return True
        if self._password_prompt_handler is None and (
            "pytest" in sys.modules or QApplication.platformName() == "offscreen"
        ):
            self.status_bar.set_notice(
                "File đang được mã hóa — cần mật khẩu để nhận làm Máy chủ."
            )
            return False
        for attempt in range(3):
            msg = (
                f"Mật khẩu chưa đúng. Nhập lại mật khẩu mã hóa cho '{path.name}':"
                if attempt > 0
                else f"'{path.name}' đang được mã hóa bằng mật khẩu.\nNhập mật khẩu để giữ mã hóa khi nhận làm Máy chủ:"
            )
            entered = self._prompt_password("Mật khẩu file", msg)
            if not entered:
                break
            if disk_enc:
                try:
                    probe = WorkbookBridge()
                    probe.load_workbook(path, password=entered, record_recent=False)
                except ValueError:
                    continue
            self.bridge._encryption_password = entered
            return True
        self.status_bar.set_notice(
            "Đã hủy nhận làm Máy chủ để không làm mất mật khẩu bảo vệ file."
        )
        return False

    def _prompt_shared_lan_open(
        self, path: Path, lock: Any, *, host_alive: bool
    ) -> str:
        if self._shared_open_handler is not None:
            choice = str(self._shared_open_handler(path, lock, host_alive)).strip().lower()
            if choice in ("request_coedit", "read_only", "takeover_host", "cancel"):
                return choice
            return "cancel"
        if "pytest" in sys.modules or QApplication.platformName() == "offscreen":
            return "takeover_host" if not host_alive else "read_only"
        dlg = _dialogs().SharedLanOpenDialog(
            path.name,
            host_name=str(getattr(lock, "host_name", "Máy chủ")),
            machine_name=str(getattr(lock, "machine_name", "")),
            peer_count=int(getattr(lock, "peer_count", 1)),
            host_alive=host_alive,
            parent=self,
        )
        dlg.exec()
        return dlg.selected_choice()

    def _start_lan_host_for_file(
        self, path: Path, *, fallback_on_race: bool = True
    ) -> bool:
        try:
            self.collab_controller.start_lan_file_host(
                path,
                display_name=self._default_lan_display_name(),
                tls=True,
                require_approval=True,
                udp_announce=True,
            )
        except RuntimeError:
            if fallback_on_race:
                lock = read_sidecar_lock(path)
                if lock is not None:
                    self._handle_subsequent_lan_open(
                        path,
                        lock,
                        host_alive=is_lock_alive(lock),
                        already_loaded=True,
                    )
                    return False
            self.bridge.set_read_only(
                True,
                "Một máy tính khác vừa nhận làm Máy chủ cho file này. Đã mở ở chế độ Chỉ đọc.",
            )
            self._record_lan_watch_path(path, host_name="Máy chủ")
            self._lan_watch_timer.start()
            self._refresh_lan_ui()
            return False
        self._lan_watch_timer.stop()
        self._lan_watch_probe_gen += 1
        self._lan_failover_ready = False
        self._lan_reload_available = False
        self._lan_read_only_path = None
        self._refresh_lan_ui()
        self._sync_lan_state_to_siblings()
        self.status_bar.set_notice(f"Đã mở {path.name} (Máy chủ LAN — cho phép các máy khác xin vào)")
        return True

    def _handle_subsequent_lan_open(
        self,
        path: Path,
        lock: Any,
        *,
        host_alive: bool,
        already_loaded: bool = False,
        choice: str | None = None,
    ) -> None:
        picked = choice or self._prompt_shared_lan_open(path, lock, host_alive=host_alive)
        if picked == "cancel":
            if already_loaded:
                self.bridge.set_read_only(
                    True,
                    f"Chỉ đọc — máy '{lock.host_name}' đang mở file làm Máy chủ.",
                )
                self._record_lan_watch_path(path, host_name=lock.host_name)
                self._lan_watch_timer.start()
                self._refresh_lan_ui()
                self._sync_lan_state_to_siblings()
            return
        if picked == "takeover_host":
            if not self._ensure_host_encryption_password_if_needed(path):
                self._record_lan_watch_path(path, host_name=lock.host_name)
                self._lan_failover_ready = not host_alive
                self.bridge.set_read_only(
                    True,
                    "Chỉ đọc — cần mật khẩu mã hóa để nhận làm Máy chủ.",
                )
                self._lan_watch_timer.start()
                self._refresh_lan_ui()
                self._sync_lan_state_to_siblings()
                return
            self.bridge.set_read_only(False)
            self._start_lan_host_for_file(path, fallback_on_race=True)
            return
        if picked == "read_only" or not host_alive:
            self._record_lan_watch_path(path, host_name=lock.host_name)
            self._lan_failover_ready = not host_alive
            msg = (
                f"Chỉ đọc — máy '{lock.host_name}' đang mở file làm Máy chủ."
                if host_alive
                else f"Chỉ đọc — dấu khóa cũ từ '{lock.host_name}' không còn phản hồi."
            )
            self.bridge.set_read_only(True, msg)
            self._lan_watch_timer.start()
            self._refresh_lan_ui()
            self._sync_lan_state_to_siblings()
            self.status_bar.set_notice(f"Đã mở {path.name} (Chỉ đọc)")
            return
        # picked == "request_coedit"
        self._record_lan_watch_path(path, host_name=lock.host_name)
        self.bridge.set_read_only(
            True,
            f"Đang chờ Máy chủ '{lock.host_name}' xác nhận quyền cùng chỉnh sửa...",
        )
        best_url = pick_best_connect_url(lock)
        if best_url:
            try:
                self.collab_controller.join_session(
                    best_url,
                    display_name=self._default_lan_display_name(),
                    tls_cert_sha256=getattr(lock, "cert_sha256", "") or None,
                    session_token=lock.session_token,
                    request_approval=True,
                    shared_file_path=str(path),
                    host_name=lock.host_name,
                )
            except Exception as exc:
                self.bridge.set_read_only(
                    True,
                    f"Không kết nối được tới Máy chủ ({exc}). Đang mở Chỉ đọc.",
                )
                self._lan_failover_ready = True
                self._lan_watch_timer.start()
        else:
            self.bridge.set_read_only(
                True,
                f"Không tìm thấy địa chỉ LAN của Máy chủ '{lock.host_name}'. Đang mở Chỉ đọc.",
            )
            self._lan_failover_ready = True
            self._lan_watch_timer.start()
        self._refresh_lan_ui()
        self._sync_lan_state_to_siblings()

    def _on_lan_access_requested(self, req: Any) -> None:
        if self._closing or self._collab_controller is None or not self._collab_controller.is_hosting:
            return
        peer_id = str(getattr(req, "peer_id", ""))
        requester_name = str(getattr(req, "display_name", "User"))
        requester_host = str(
            getattr(req, "machine_name", "") or getattr(req, "peer_ip", "")
        )
        if not peer_id:
            return
        if not self._is_primary_approval_window():
            self._refresh_lan_ui()
            return
        if self._access_approval_handler is not None:
            decision, remember = self._access_approval_handler(
                peer_id, requester_name, requester_host
            )
            self._collab_controller.respond_access_request(
                peer_id, decision, remember_machine=bool(remember)
            )
            return
        if "pytest" in sys.modules or QApplication.platformName() == "offscreen":
            # Leave pending in controller for headless inspection or explicit UI clicks.
            self._refresh_lan_ui()
            return
        if self._lan_approval_dialog_open:
            self._refresh_lan_ui()
            return
        self._drain_lan_approval_dialogs()

    def _drain_lan_approval_dialogs(self) -> None:
        if self._lan_approval_dialog_open:
            return
        self._lan_approval_dialog_open = True
        seen_pids: set[str] = set()
        try:
            while (
                not self._closing
                and self._collab_controller is not None
                and self._collab_controller.is_hosting
            ):
                reqs = self._collab_controller.pending_access_requests
                if not reqs:
                    break
                next_req = reqs[0]
                pid = str(getattr(next_req, "peer_id", ""))
                if not pid or pid in seen_pids:
                    break
                seen_pids.add(pid)
                fname = (
                    Path(self.bridge.current_file_path).name
                    if self.bridge.current_file_path
                    else "Workbook"
                )
                dlg = _dialogs().HostApprovalDialog(
                    file_name=fname,
                    requester_name=str(getattr(next_req, "display_name", "User")),
                    requester_host=str(
                        getattr(next_req, "machine_name", "")
                        or getattr(next_req, "peer_ip", "")
                    ),
                    requester_ip=str(getattr(next_req, "peer_ip", "")),
                    via_udp=bool(getattr(next_req, "via_udp", False)),
                    has_share_token=bool(getattr(next_req, "has_share_token", False)),
                    parent=self,
                )
                dlg.exec()
                if self._collab_controller is None or not self._collab_controller.is_hosting:
                    break
                self._collab_controller.respond_access_request(
                    pid,
                    dlg.decision(),
                    remember_machine=dlg.remember_machine(),
                )
        finally:
            self._lan_approval_dialog_open = False

    def _on_lan_access_decision(self, decision: str, reason: str) -> None:
        if not self._is_primary_collab_window():
            self._refresh_lan_ui()
            return
        if decision == "approve":
            self._lan_watch_timer.stop()
            self._lan_watch_probe_gen += 1
            self._lan_failover_ready = False
            self._lan_reload_available = False
            self.bridge.set_read_only(False)
            self.status_bar.set_notice("Máy chủ đã xác nhận — bạn có thể cùng chỉnh sửa!")
        else:
            if self._collab_controller is not None and not self._collab_controller.is_hosting:
                self._collab_controller.disconnect_session()
            ro_only = decision in ("readonly", "read_only")
            fallback_msg = (
                "Máy chủ chỉ cho phép bạn xem ở chế độ Chỉ đọc (Read-Only)."
                if ro_only
                else "Máy chủ đã từ chối quyền chỉnh sửa (giữ Chỉ đọc)."
            )
            self.bridge.set_read_only(True, reason or fallback_msg)
            if self._lan_read_only_path:
                self._lan_watch_timer.start()
            self.status_bar.set_notice(reason or fallback_msg)
        self._refresh_lan_ui()
        self._sync_lan_state_to_siblings()

    def _on_lan_host_save_requested(self, peer_id: str, requester_name: str) -> None:
        if not self._is_primary_collab_window():
            return
        if self._collab_controller is None or not self._collab_controller.is_hosting:
            return
        target = self._collab_controller.shared_file_path or self.bridge.current_file_path
        if not target:
            self._collab_controller.notify_host_save_failed(
                peer_id, "Máy chủ chưa có đường dẫn file để lưu."
            )
            return
        try:
            self.bridge.save_file_atomic(target)
            self._collab_controller.notify_host_saved(saved_by=requester_name)
            self.status_bar.set_notice(f"Đã lưu bản chính theo yêu cầu của {requester_name}")
        except (OSError, ValueError, VbaEventCancelledError) as exc:
            self._collab_controller.notify_host_save_failed(peer_id, str(exc))
            self.status_bar.set_notice(f"Không thể lưu thay đổi từ {requester_name}: {exc}")

    def _on_lan_save_committed(self, saved_by: str, ts_str: str, _rev: int) -> None:
        self._lan_guest_save_error = None
        suffix = f" lúc {ts_str}" if ts_str else ""
        self.status_bar.set_notice(f"Đã lưu bản chính{suffix} (bởi {saved_by})")
        self._refresh_lan_ui()

    def _on_lan_save_failed(self, reason: str) -> None:
        self._lan_guest_save_error = str(reason or "Máy chủ lưu file thất bại.")
        self.status_bar.set_notice(f"Lưu bản chính thất bại: {self._lan_guest_save_error}")
        self._refresh_lan_ui()

    def _on_lan_host_closing(self, saved: bool, host_name: str) -> None:
        if not self._is_primary_collab_window():
            self._refresh_lan_ui()
            return
        if self._collab_controller is not None and self._collab_controller.is_hosting:
            return
        if self._collab_controller is not None and self._collab_controller.is_connected:
            self._collab_controller.disconnect_session()
        self._lan_failover_ready = True
        msg = (
            f"Máy chủ '{host_name}' đã đóng file (đã lưu). Chuyển sang Chỉ đọc — bạn có thể nhận làm Máy chủ để sửa tiếp."
            if saved
            else f"Mất kết nối với Máy chủ '{host_name}'. Chuyển sang Chỉ đọc để bảo vệ dữ liệu."
        )
        self.bridge.set_read_only(True, msg)
        if self.bridge.current_file_path and not self._lan_read_only_path:
            self._record_lan_watch_path(self.bridge.current_file_path, host_name="")
        if self._lan_read_only_path:
            self._lan_watch_timer.start()
        self._refresh_lan_ui()
        self._sync_lan_state_to_siblings()
        self.status_bar.set_notice(msg)

    def _apply_lan_watch_probe_result(
        self, gen: int, path_str: str, alive: bool, host_name: str, mtime: float | None = None
    ) -> None:
        self._lan_watch_probe_inflight = False
        if (
            self._closing
            or gen != self._lan_watch_probe_gen
            or self._lan_read_only_path != path_str
            or not self.bridge.is_read_only
        ):
            return
        changed = False
        if (
            mtime is not None
            and mtime > self._lan_read_only_mtime + 1e-6
            and not self._lan_reload_available
        ):
            self._lan_reload_available = True
            changed = True
        new_failover = not alive
        new_host = host_name if alive else ""
        if (
            new_failover != self._lan_failover_ready
            or new_host != self._lan_read_only_host_name
        ):
            self._lan_failover_ready = new_failover
            self._lan_read_only_host_name = new_host
            changed = True
        if changed:
            self._refresh_lan_ui()
            self._sync_lan_state_to_siblings()

    def _on_lan_watch_tick(self) -> None:
        if not self._lan_read_only_path or not self.bridge.is_read_only:
            self._lan_watch_timer.stop()
            return
        if self._lan_watch_probe_inflight:
            return
        p = Path(self._lan_read_only_path)
        self._lan_watch_probe_inflight = True
        gen = self._lan_watch_probe_gen
        path_str = str(p)

        def _probe() -> None:
            alive = False
            hname = ""
            mtime: float | None = None
            try:
                try:
                    mtime = p.stat().st_mtime
                except OSError:
                    mtime = None
                lock = read_sidecar_lock(p)
                if lock is not None and is_lock_alive(lock):
                    alive = True
                    hname = lock.host_name
            except Exception:  # noqa: BLE001
                alive = False
            finally:
                if not self._closing:
                    try:
                        QTimer.singleShot(
                            0,
                            self,
                            lambda g=gen, ps=path_str, al=alive, hn=hname, mt=mtime: self._apply_lan_watch_probe_result(
                                g, ps, al, hn, mt
                            ),
                        )
                    except RuntimeError:
                        self._lan_watch_probe_inflight = False
                else:
                    self._lan_watch_probe_inflight = False

        threading.Thread(
            target=_probe, name="hms-lan-watch-probe", daemon=True
        ).start()

    def reload_shared_workbook(self) -> None:
        """Reload the on-disk shared workbook in Read-Only mode."""
        target = self._lan_read_only_path or self.bridge.current_file_path
        if not target:
            return
        if self.bridge.is_dirty and not (
            "pytest" in sys.modules or QApplication.platformName() == "offscreen"
        ):
            ans = QMessageBox.question(
                self,
                "Tải lại bản mới nhất",
                "Bạn đang có thay đổi chưa lưu — tải lại từ đĩa sẽ bỏ các thay đổi này.\nBạn có muốn tiếp tục không?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if ans != QMessageBox.StandardButton.Yes:
                return
        p = Path(target)
        keep_msg = self.bridge.read_only_reason or "Chỉ đọc — bản cập nhật mới nhất từ mạng LAN."
        loader = lambda pw: self.bridge.load_workbook(p, password=pw, record_recent=False)
        try:
            cur_pw = self.bridge._encryption_password
            if cur_pw is not None:
                try:
                    loader(cur_pw)
                except ValueError as exc:
                    low = str(exc).lower()
                    if any(k in low for k in ("password", "encrypted", "cipher", "unlock")):
                        self._load_with_password_retry(p.name, loader, password=None)
                    else:
                        raise
            else:
                self._load_with_password_retry(p.name, loader, password=None)
        except (OSError, ValueError) as exc:
            self.status_bar.set_notice(f"Tải lại thất bại: {exc}")
            return
        lock = read_sidecar_lock(p)
        hname = lock.host_name if lock is not None and is_lock_alive(lock) else ""
        self._record_lan_watch_path(p, host_name=hname)
        self._lan_reload_available = False
        self.bridge.set_read_only(True, keep_msg)
        self._refresh_lan_ui()
        self._sync_lan_state_to_siblings()
        self.status_bar.set_notice(f"Đã tải lại bản mới nhất của {p.name}")

    def _request_coedit_from_info_bar(self) -> None:
        target = self._lan_read_only_path or self.bridge.current_file_path
        if not target:
            return
        p = Path(target)
        lock = read_sidecar_lock(p)
        if lock is not None and is_lock_alive(lock):
            self._record_lan_watch_path(p, host_name=lock.host_name)
            self._lan_failover_ready = False
            self.bridge.set_read_only(
                True,
                f"Đang chờ Máy chủ '{lock.host_name}' xác nhận quyền cùng chỉnh sửa...",
            )
            best_url = pick_best_connect_url(lock)
            if best_url:
                try:
                    self.collab_controller.join_session(
                        best_url,
                        display_name=self._default_lan_display_name(),
                        tls_cert_sha256=getattr(lock, "cert_sha256", "") or None,
                        session_token=lock.session_token,
                        request_approval=True,
                        shared_file_path=str(p),
                        host_name=lock.host_name,
                    )
                    self._lan_watch_timer.stop()
                    self._lan_watch_probe_gen += 1
                except Exception as exc:
                    self.bridge.set_read_only(
                        True,
                        f"Không kết nối được tới Máy chủ ({exc}).",
                    )
                    self._lan_failover_ready = True
            else:
                self.bridge.set_read_only(
                    True,
                    f"Không tìm thấy địa chỉ LAN của Máy chủ '{lock.host_name}'.",
                )
                self._lan_failover_ready = True
        else:
            self._lan_failover_ready = True
            self.status_bar.set_notice(
                "Máy chủ hiện đã đóng file — bạn có thể bấm 'Nhận làm Máy chủ để sửa tiếp'."
            )
        self._refresh_lan_ui()
        self._sync_lan_state_to_siblings()

    def _cancel_pending_keep_readonly(self) -> None:
        if self._collab_controller is not None and not self._collab_controller.is_hosting:
            self._collab_controller.disconnect_session()
        target = self._lan_read_only_path or self.bridge.current_file_path
        lock = read_sidecar_lock(target) if target else None
        hname = lock.host_name if lock is not None and is_lock_alive(lock) else self._lan_read_only_host_name
        msg = (
            f"Chỉ đọc — máy '{hname}' đang mở file làm Máy chủ."
            if hname
            else "Đang mở ở chế độ Chỉ đọc (Read-Only)."
        )
        self.bridge.set_read_only(True, msg)
        if target:
            self._record_lan_watch_path(target, host_name=hname)
            self._lan_watch_timer.start()
        self._refresh_lan_ui()
        self._sync_lan_state_to_siblings()

    def takeover_lan_host(self) -> bool:
        """Promote this Read-Only / Guest window to active LAN Host if no live Host exists."""
        target = self._lan_read_only_path or self.bridge.current_file_path
        if not target:
            return False
        p = Path(target)
        lock = read_sidecar_lock(p)
        if lock is not None and is_lock_alive(lock):
            self._lan_failover_ready = False
            self._lan_read_only_host_name = lock.host_name
            self.status_bar.set_notice(
                f"Máy '{lock.host_name}' đang là Máy chủ. Hãy bấm 'Xin quyền cùng chỉnh sửa'."
            )
            self._refresh_lan_ui()
            self._sync_lan_state_to_siblings()
            return False
        if not self._ensure_host_encryption_password_if_needed(p):
            return False
        self.bridge.set_read_only(False)
        return self._start_lan_host_for_file(p, fallback_on_race=True)

    def _on_bridge_read_only_changed(self, _ro: bool, _reason: str) -> None:
        self._update_window_title()
        self._refresh_lan_ui()

    def _refresh_lan_ui(self, *_args: Any) -> None:
        pal = get_palette(self._office_theme)
        ctrl = self._collab_controller
        ro = self.bridge.is_read_only
        is_host = ctrl is not None and ctrl.is_hosting
        is_pending = ctrl is not None and ctrl.is_pending_approval
        is_coedit = ctrl is not None and ctrl.is_guest_connected and ctrl.is_approved

        if is_host:
            peers_n = len(ctrl.all_peers)
            pend_n = len(ctrl.pending_access_requests)
            pend_note = f" | {pend_n} yêu cầu chờ duyệt" if pend_n else ""
            self.lan_info_bar.setVisible(False)
            self.status_bar.set_lan_status(f"LAN: Máy chủ ({peers_n}){pend_note}", "host")
            bs_text = f"Máy chủ LAN ({peers_n} kết nối{pend_note}) — {', '.join(ctrl.lan_urls)}"
        elif is_pending:
            hname = ctrl.host_display_name or self._lan_read_only_host_name or "Máy chủ"
            self._apply_lan_bar_theme(pal, mode="pending")
            self.lan_info_label.setText(
                f"Đang chờ Máy chủ '{hname}' xác nhận quyền cùng chỉnh sửa..."
            )
            self.lan_request_coedit_btn.setVisible(False)
            self.lan_reload_btn.setVisible(False)
            self.lan_takeover_btn.setVisible(False)
            self.lan_save_copy_btn.setVisible(True)
            self.lan_cancel_wait_btn.setVisible(True)
            self.lan_info_bar.setVisible(True)
            self.status_bar.set_lan_status("LAN: Chờ xác nhận", "pending")
            bs_text = f"Đang chờ '{hname}' xác nhận quyền cùng chỉnh sửa"
        elif ro:
            self._apply_lan_bar_theme(pal, mode="readonly")
            base_msg = self.bridge.read_only_reason or "CHỈ ĐỌC (Read-Only)"
            if self._lan_reload_available:
                base_msg = f"{base_msg}  •  Có bản lưu mới hơn trên đĩa!"
            self.lan_info_label.setText(base_msg)
            self.lan_request_coedit_btn.setVisible(not self._lan_failover_ready)
            self.lan_reload_btn.setVisible(bool(self._lan_read_only_path))
            self.lan_reload_btn.setText(
                "Tải lại ngay (Có bản mới!)" if self._lan_reload_available else "Tải lại bản mới nhất"
            )
            self.lan_takeover_btn.setVisible(self._lan_failover_ready and bool(self.bridge.current_file_path))
            self.lan_save_copy_btn.setVisible(True)
            self.lan_cancel_wait_btn.setVisible(False)
            self.lan_info_bar.setVisible(True)
            self.status_bar.set_lan_status("LAN: Chỉ đọc", "readonly")
            bs_text = base_msg
        elif is_coedit:
            peers_n = len(ctrl.all_peers)
            hname = ctrl.host_display_name or "Máy chủ"
            self._apply_lan_bar_theme(pal, mode="coedit")
            self.lan_info_label.setText(
                f"Đang cùng chỉnh sửa qua LAN với Máy chủ '{hname}' ({peers_n} kết nối) — Nhấn Ctrl+S để lưu bản chính trên Máy chủ."
            )
            self.lan_request_coedit_btn.setVisible(False)
            self.lan_reload_btn.setVisible(False)
            self.lan_takeover_btn.setVisible(False)
            self.lan_save_copy_btn.setVisible(True)
            self.lan_cancel_wait_btn.setVisible(False)
            self.lan_info_bar.setVisible(True)
            self.status_bar.set_lan_status(f"LAN: Cùng sửa ({peers_n})", "coedit")
            bs_text = f"Đang cùng chỉnh sửa qua LAN với '{hname}' ({ctrl.session_url})"
        else:
            self.lan_info_bar.setVisible(False)
            self.status_bar.set_lan_status("", "offline")
            bs_text = "Cá nhân (Chưa chia sẻ LAN)"

        self._lan_status_text = bs_text
        if self._backstage is not None:
            self._backstage.set_lan_status_text(bs_text)

    def open_file(
        self,
        path: str | Path,
        *,
        password: str | None = None,
        encoding: str | None = None,
        delimiter: str | None = None,
    ) -> None:
        self._dismiss_inline_editor()
        p = Path(path)
        existing_lock = read_sidecar_lock(p) if is_lan_shareable_workbook(p) else None
        if existing_lock is not None:
            host_alive = is_lock_alive(existing_lock)
            choice = self._prompt_shared_lan_open(p, existing_lock, host_alive=host_alive)
            if choice == "cancel":
                return
            self._teardown_lan_session_for_replace()
            self._load_with_password_retry(
                p.name,
                lambda pw: self.bridge.open_file(
                    p,
                    password=pw,
                    encoding=encoding,
                    delimiter=delimiter,
                ),
                password=password,
            )
            self._clear_active_autorecover()
            self.close_backstage()
            self._handle_subsequent_lan_open(
                p,
                existing_lock,
                host_alive=host_alive,
                already_loaded=True,
                choice=choice,
            )
            return

        self._teardown_lan_session_for_replace()
        self._load_with_password_retry(
            p.name,
            lambda pw: self.bridge.open_file(
                p,
                password=pw,
                encoding=encoding,
                delimiter=delimiter,
            ),
            password=password,
        )
        self._clear_active_autorecover()
        self.close_backstage()
        if self._should_auto_share_lan_file(p):
            self._start_lan_host_for_file(p, fallback_on_race=True)
            return
        self._refresh_lan_ui()
        self._sync_lan_state_to_siblings()
        self.status_bar.set_notice(f"Opened {p.name}")

    def set_format_loss_handler(self, handler: Callable[[str, list[str]], str] | None) -> None:
        """Install a non-blocking answer to the format question: 'xlsx', 'keep' or 'cancel'."""
        self._format_loss_handler = handler

    def _accept_format_loss(self, target: Path) -> bool:
        """Ask before writing a format that would drop content. False: do not write ``target``."""
        lost = lost_content(self.bridge, target)
        if not lost or self._accepted_loss == (canonical_path_key(target), tuple(lost)):
            return True
        if self._format_loss_handler is not None:
            choice = self._format_loss_handler(str(target), lost)
        elif "pytest" in sys.modules or QApplication.platformName() == "offscreen":
            return True
        else:
            lang = self._lang
            ext = target.suffix.lower()
            names = describe(lost, lang)
            box = QMessageBox(self)
            box.setWindowTitle("HMS-ECELL")
            box.setIcon(QMessageBox.Icon.Warning)
            box.setText(
                tr(
                    f"Lưu dạng {ext} sẽ mất: {names}.\nLưu thành .xlsx để giữ lại nội dung.",
                    f"Saving as {ext} loses: {names}.\nSave as .xlsx to keep this content.",
                    f"{ext} 형식으로 저장하면 다음 내용이 사라집니다: {names}.\n내용을 유지하려면 .xlsx로 저장하세요.",
                    lang=lang,
                )
            )
            xlsx_btn = box.addButton(
                tr("Lưu thành .xlsx", "Save as .xlsx", ".xlsx로 저장", lang=lang),
                QMessageBox.ButtonRole.AcceptRole,
            )
            keep_btn = box.addButton(
                tr(f"Vẫn lưu {ext}", f"Keep {ext}", f"{ext} 유지", lang=lang),
                QMessageBox.ButtonRole.DestructiveRole,
            )
            box.addButton(tr("Hủy", "Cancel", "취소", lang=lang), QMessageBox.ButtonRole.RejectRole)
            box.setDefaultButton(xlsx_btn)
            box.exec()
            clicked = box.clickedButton()
            choice = "xlsx" if clicked is xlsx_btn else "keep" if clicked is keep_btn else "cancel"
        if choice == "keep":
            self._accepted_loss = (canonical_path_key(target), tuple(lost))
            return True
        if choice == "xlsx":
            better = target.with_suffix(".xlsx")
            if better.exists():
                self.save_file_as_dialog(str(better))
            else:
                self.save_file(better)
        return False

    def report_open_error(self, path: str | Path, exc: Exception) -> None:
        """Tell the user why a file did not open; the window stays usable."""
        try:
            from hms_office.common.safe_files import explain_file_error

            reason = explain_file_error(exc, self._lang)
        except ImportError:
            reason = str(exc)
        name = Path(path).name
        text = tr(
            f"Không mở được {name}.", f"Cannot open {name}.", f"{name} 파일을 열 수 없습니다.", lang=self._lang
        )
        self.status_bar.set_notice(f"{text} {reason}")
        if "pytest" not in sys.modules and QApplication.platformName() != "offscreen":
            box = QMessageBox(QMessageBox.Icon.Warning, "HMS-ECELL", f"{text}\n{reason}", parent=self)
            box.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
            box.open()

    def save_file(
        self,
        path: str | Path | None = None,
        *,
        password: str | None = None,
        encoding: str | None = None,
        delimiter: str | None = None,
    ) -> str | None:
        self._dismiss_inline_editor()
        ctrl = self._collab_controller
        is_guest = ctrl is not None and ctrl.is_guest_connected
        cur_path = self.bridge.current_file_path
        shared_path = ctrl.shared_file_path if ctrl is not None else None
        is_host = ctrl is not None and ctrl.is_hosting

        if path is None:
            if is_guest and ctrl is not None and ctrl.is_approved:
                ctrl.request_remote_save()
                self.close_backstage()
                self.status_bar.set_notice("Đã gửi yêu cầu lưu bản chính tới Máy chủ...")
                return cur_path
            if (
                not is_host
                and shared_path
                and cur_path
                and canonical_path_key(cur_path) == canonical_path_key(shared_path)
            ):
                if not self.bridge.is_read_only:
                    self._record_lan_watch_path(cur_path, host_name=self._lan_read_only_host_name)
                    self._lan_failover_ready = True
                    self.bridge.set_read_only(
                        True,
                        "Mất kết nối tới Máy chủ — không thể lưu trực tiếp lên bản chính.",
                    )
                    self._lan_watch_timer.start()
                    self._refresh_lan_ui()
                    self._sync_lan_state_to_siblings()
                self.status_bar.set_notice(
                    "Mất kết nối tới Máy chủ — chọn Lưu bản sao (Save As) hoặc Nhận làm Máy chủ."
                )
                self.save_file_as_dialog()
                return None
            if self.bridge.is_read_only:
                self.status_bar.set_notice("Tài liệu đang ở chế độ Chỉ đọc — chọn Lưu bản sao (Save As).")
                self.save_file_as_dialog()
                return None

        target = str(path) if path is not None else cur_path
        if not target:
            self.open_backstage("Save")
            return None
        p = Path(target)
        save_kwargs: dict[str, Any] = {
            "encoding": encoding,
            "delimiter": delimiter,
        }
        if password is not None:
            save_kwargs["password"] = password

        same_as_current = bool(
            cur_path and canonical_path_key(p) == canonical_path_key(cur_path)
        )
        same_shared = bool(
            shared_path and canonical_path_key(p) == canonical_path_key(shared_path)
        )
        if self.bridge.is_read_only and same_as_current:
            raise ValueError("Tài liệu đang ở chế độ Chỉ đọc. Hãy lưu sang một bản sao khác.")

        if not is_host and same_shared:
            if is_guest and ctrl is not None and ctrl.is_approved:
                ctrl.request_remote_save()
                self.close_backstage()
                self.status_bar.set_notice("Đã gửi yêu cầu lưu bản chính tới Máy chủ...")
                return str(p)
            raise ValueError(
                "Không thể ghi trực tiếp lên file đang chia sẻ khi mất kết nối hoặc chưa được Máy chủ cho phép. Hãy lưu sang một bản sao khác."
            )

        if not (is_host and same_shared) and is_lan_shareable_workbook(p):
            target_lock = read_sidecar_lock(p)
            if target_lock is not None and is_lock_alive(target_lock):
                raise ValueError(
                    f"Không thể ghi đè '{p.name}' vì máy '{target_lock.host_name}' đang mở làm Máy chủ. Hãy chọn tên file khác."
                )

        if not self._accept_format_loss(p):
            return None

        host_save_shared = bool(is_host and (same_shared or path is None))
        try:
            if host_save_shared and p.suffix.lower() not in (".csv", ".tsv", ".txt"):
                self.bridge.save_file_atomic(p, **save_kwargs)
            else:
                self.bridge.save_file(p, **save_kwargs)
        except VbaEventCancelledError as exc:
            self.status_bar.set_notice(str(exc))
            return None

        self._clear_active_autorecover()
        self.close_backstage()

        if host_save_shared and ctrl is not None:
            ctrl.notify_host_saved(saved_by=self._default_lan_display_name())
            self.status_bar.set_notice(f"Đã lưu bản chính {p.name}")
        elif is_host or is_guest or self.bridge.is_read_only:
            # Saved a separate copy (Save As) -> detach from previous session & become writable copy
            self._teardown_lan_session_for_replace()
            if self._should_auto_share_lan_file(p):
                self._start_lan_host_for_file(p, fallback_on_race=True)
            else:
                self._refresh_lan_ui()
                self._sync_lan_state_to_siblings()
                self.status_bar.set_notice(f"Đã lưu bản sao {p.name}")
        else:
            self.status_bar.set_notice(f"Saved {p.name}")
        return str(p)

    def export_csv_file(
        self,
        path: str | Path,
        *,
        encoding: str = "utf-8",
        delimiter: str = ",",
    ) -> str:
        self._dismiss_inline_editor()
        p = Path(path)
        eff_delim = "\t" if p.suffix.lower() == ".tsv" and delimiter == "," else delimiter
        out = self.bridge.export_csv(
            p,
            encoding=encoding,
            delimiter=eff_delim,
            update_path=False,
        )
        self.close_backstage()
        self.status_bar.set_notice(f"Exported {p.name}")
        return out

    def _cmd_save(self) -> None:
        cur = self.bridge.current_file_path
        if cur is not None:
            try:
                self.save_file()
            except (OSError, ValueError) as exc:
                self.status_bar.set_notice(f"Save failed: {exc}")
        else:
            self.open_backstage("Save")

    def open_file_dialog(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            localize.say("Open Workbook"),
            "",
            "Spreadsheets (*.xlsx *.xlsm *.xltx *.xltm *.xlsb *.xls *.ods *.csv *.tsv *.txt);;"
            "HMS-ECELL Workbooks (*.xlsx *.xlsm *.xlsb *.xls);;"
            "Spreadsheet Templates (*.xltx *.xltm);;"
            "OpenDocument Spreadsheet (*.ods);;"
            "CSV / TSV Files (*.csv *.tsv *.txt);;All Files (*.*)",
        )
        if not chosen:
            return
        if not self._confirm_unsaved_changes("open another workbook"):
            return
        p = Path(chosen)
        if p.suffix.lower() in (".csv", ".tsv", ".txt"):
            self.open_csv_import_dialog(p)
            return
        try:
            self.open_file(p)
        except (OSError, ValueError) as exc:
            self.status_bar.set_notice(f"Failed to open {p.name}: {exc}")

    def _open_csv_file_dialog(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            localize.say("Import CSV / TSV File"),
            "",
            "CSV / TSV Files (*.csv *.tsv *.txt);;All Files (*.*)",
        )
        if chosen:
            if not self._confirm_unsaved_changes("import a CSV/TSV file"):
                return
            self.open_csv_import_dialog(chosen)

    def save_file_as_dialog(self, default_path: str | None = None) -> None:
        default_dir = default_path or self.bridge.current_file_path or "Book1.xlsx"
        chosen, picked = QFileDialog.getSaveFileName(
            self,
            localize.say("Save Workbook As"),
            default_dir,
            "HMS-ECELL Workbook (*.xlsx);;Macro-Enabled Workbook (*.xlsm);;"
            "Spreadsheet Template (*.xltx);;Macro-Enabled Template (*.xltm);;"
            "Binary Workbook (*.xlsb);;Legacy 97-2003 Workbook (*.xls);;"
            "OpenDocument Spreadsheet (*.ods);;"
            "CSV UTF-8 (*.csv);;TSV (*.tsv)",
        )
        if not chosen:
            return
        if Path(chosen).suffix.lower() not in WRITABLE_SUFFIXES:
            # "Report 25.12" or "report.pdf": the picked type decides, as in Excel.
            ext = re.search(r"\*(\.\w+)\)", picked or "")
            chosen += ext.group(1) if ext else ".xlsx"
            if Path(chosen).exists():
                self.status_bar.set_notice(
                    tr(
                        f"{Path(chosen).name} đã có sẵn. Hãy chọn tên khác.",
                        f"{Path(chosen).name} already exists. Choose another name.",
                        f"{Path(chosen).name} 파일이 이미 있습니다. 다른 이름을 선택하세요.",
                        lang=self._lang,
                    )
                )
                return
        try:
            self.save_file(chosen)
        except (OSError, ValueError) as exc:
            self.status_bar.set_notice(f"Failed to save: {exc}")

    def export_csv_dialog(self) -> None:
        chosen, _ = QFileDialog.getSaveFileName(
            self,
            localize.say("Export Active Sheet as CSV / TSV"),
            "Sheet1.csv",
            "CSV UTF-8 (*.csv);;Tab-Separated Values (*.tsv);;All Files (*.*)",
        )
        if not chosen:
            return
        try:
            self.export_csv_file(chosen)
        except (OSError, ValueError) as exc:
            self.status_bar.set_notice(f"Failed to export CSV: {exc}")

    # ---- Dialog openers & getters ----

    def format_cells_dialog(self) -> FormatCellsDialog | None:
        return self._format_dialog

    def find_replace_dialog(self) -> FindReplaceDialog | None:
        return self._find_dialog

    def goto_special_dialog(self) -> GoToSpecialDialog | None:
        return self._goto_dialog

    def csv_import_dialog(self) -> CsvImportDialog | None:
        return self._csv_dialog

    def text_to_columns_dialog(self) -> TextToColumnsDialog | None:
        return self._ttc_dialog

    def name_manager_dialog(self) -> NameManagerDialog | None:
        return self._name_manager_dialog

    def evaluate_formula_dialog(self) -> EvaluateFormulaDialog | None:
        return self._eval_formula_dialog

    def create_table_dialog(self) -> CreateTableDialog | None:
        return self._create_table_dialog

    def automation_console_dialog(self) -> AutomationConsoleDialog | None:
        return self._automation_console_dialog

    def vba_inspector_dialog(self) -> VbaInspectorDialog | None:
        return self._vba_inspector_dialog

    def xll_manager_dialog(self) -> XllManagerDialog | None:
        return self._xll_manager_dialog

    def officejs_pane_dialog(self) -> OfficeJsTaskPane | None:
        return self._officejs_pane_dialog

    def recalc_diagnostics_dialog(self) -> RecalcDiagnosticsDialog | None:
        return self._recalc_diagnostics_dialog

    def open_automation_console_dialog(self) -> AutomationConsoleDialog:
        self._dismiss_inline_editor()
        if self._automation_console_dialog is None:
            self._automation_console_dialog = _dialogs().AutomationConsoleDialog(
                self.bridge,
                parent=self,
                window=self,
            )
        else:
            if self.bridge.recorded_macro_actions() and not self._automation_console_dialog.script_edit.toPlainText().strip():
                self._automation_console_dialog.load_recorded_macro()
        self._present_dialog(self._automation_console_dialog)
        return self._automation_console_dialog

    def open_vba_inspector_dialog(self) -> VbaInspectorDialog:
        self._dismiss_inline_editor()
        if self._vba_inspector_dialog is None:
            self._vba_inspector_dialog = _dialogs().VbaInspectorDialog(
                self.bridge,
                parent=self,
            )
        else:
            self._vba_inspector_dialog.refresh()
        self._present_dialog(self._vba_inspector_dialog)
        return self._vba_inspector_dialog

    def open_xll_manager_dialog(self) -> XllManagerDialog:
        self._dismiss_inline_editor()
        if self._xll_manager_dialog is None:
            self._xll_manager_dialog = _dialogs().XllManagerDialog(
                self.bridge,
                parent=self,
            )
        else:
            self._xll_manager_dialog.refresh()
        self._present_dialog(self._xll_manager_dialog)
        return self._xll_manager_dialog

    def open_officejs_pane_dialog(self) -> OfficeJsTaskPane:
        self._dismiss_inline_editor()
        if self._officejs_pane_dialog is None:
            self._officejs_pane_dialog = _dialogs().OfficeJsTaskPane(
                self.bridge,
                parent=self,
            )
        self._present_dialog(self._officejs_pane_dialog)
        return self._officejs_pane_dialog

    def threaded_comments_dialog(self) -> ThreadedCommentsDialog | None:
        return self._threaded_comments_dialog

    def coauthor_dialog(self) -> CoAuthorTrackChangesDialog | None:
        return self._coauthor_dialog

    def document_inspector_dialog(self) -> DocumentInspectorDialog | None:
        return self._document_inspector_dialog

    def digital_signatures_dialog(self) -> DigitalSignaturesDialog | None:
        return self._digital_signatures_dialog

    def accessibility_checker_dialog(self) -> AccessibilityCheckerDialog | None:
        return self._accessibility_dialog

    def open_threaded_comments_dialog(self) -> ThreadedCommentsDialog:
        self._dismiss_inline_editor()
        if self._threaded_comments_dialog is None:
            self._threaded_comments_dialog = _dialogs().ThreadedCommentsDialog(
                self.bridge, parent=self
            )
        else:
            self._threaded_comments_dialog.refresh()
        self._present_dialog(self._threaded_comments_dialog)
        return self._threaded_comments_dialog

    def open_coauthor_dialog(self) -> CoAuthorTrackChangesDialog:
        self._dismiss_inline_editor()
        if self._coauthor_dialog is None:
            self._coauthor_dialog = _dialogs().CoAuthorTrackChangesDialog(
                self.bridge, self.collab_controller, parent=self
            )
        else:
            self._coauthor_dialog.refresh()
        self._present_dialog(self._coauthor_dialog)
        return self._coauthor_dialog

    def open_document_inspector_dialog(self) -> DocumentInspectorDialog:
        self._dismiss_inline_editor()
        if self._document_inspector_dialog is None:
            self._document_inspector_dialog = _dialogs().DocumentInspectorDialog(
                self.bridge, parent=self
            )
        else:
            self._document_inspector_dialog.refresh()
        self._present_dialog(self._document_inspector_dialog)
        return self._document_inspector_dialog

    def open_digital_signatures_dialog(self) -> DigitalSignaturesDialog:
        self._dismiss_inline_editor()
        if self._digital_signatures_dialog is None:
            self._digital_signatures_dialog = _dialogs().DigitalSignaturesDialog(
                self.bridge, parent=self
            )
        else:
            self._digital_signatures_dialog.refresh()
        self._present_dialog(self._digital_signatures_dialog)
        return self._digital_signatures_dialog

    def open_accessibility_checker_dialog(self) -> AccessibilityCheckerDialog:
        self._dismiss_inline_editor()
        if self._accessibility_dialog is None:
            self._accessibility_dialog = _dialogs().AccessibilityCheckerDialog(
                self.bridge, parent=self
            )
        else:
            self._accessibility_dialog.refresh()
        self._present_dialog(self._accessibility_dialog)
        return self._accessibility_dialog

    def _sync_review_ribbon_tools(self) -> None:
        self.ribbon.sync_review_tools(
            track_changes=self.bridge.is_change_tracking_enabled(),
            ink_mode=self.grid_canvas.ink_tool_mode(),
        )

    def _guard_bridge_edit(self, fn: Callable[[], Any]) -> tuple[bool, Any]:
        try:
            return True, fn()
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))
            return False, None

    def _cmd_toggle_track_changes(self) -> None:
        next_state = not self.bridge.is_change_tracking_enabled()
        ok, _ = self._guard_bridge_edit(
            lambda: self.bridge.set_change_tracking_enabled(next_state)
        )
        if not ok:
            return
        self._sync_review_ribbon_tools()
        self.status_bar.set_notice(
            "Track Changes enabled" if next_state else "Track Changes disabled"
        )

    def _cmd_toggle_ink_tool(self, mode: str) -> None:
        cur = self.grid_canvas.ink_tool_mode()
        next_mode = "off" if cur == mode else mode
        self.grid_canvas.set_ink_tool(next_mode)
        self._sync_review_ribbon_tools()
        self.status_bar.set_notice(
            f"Ink tool: {next_mode.title()}" if next_mode != "off" else "Ink tool: Off"
        )

    def _cmd_clear_ink(self) -> None:
        try:
            self.bridge.clear_ink_strokes()
            self.status_bar.set_notice(f"Cleared ink strokes on {self.bridge.active_sheet()}")
        except Exception as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_ink_to_shape(self) -> int:
        try:
            count = self.grid_canvas.convert_ink_to_shapes()
        except Exception as exc:
            self.status_bar.set_notice(str(exc))
            return 0
        if count > 0:
            self.status_bar.set_notice(f"Converted {count} ink stroke(s) into shapes")
        else:
            self.status_bar.set_notice("No geometric ink strokes detected on active sheet")
        return count

    def _apply_ink_preset(self, mode: str, *, color_rgb: int | None = None, width_px: float | None = None) -> None:
        if color_rgb is not None:
            self.grid_canvas.set_ink_color(color_rgb, mode=mode)
        if width_px is not None:
            self.grid_canvas.set_ink_width(width_px, mode=mode)
        self._sync_review_ribbon_tools()
        c_rgb, w_px, _op = self.grid_canvas.ink_style(mode)
        self.status_bar.set_notice(f"{mode.title()}: #{c_rgb:06X} ({w_px:g}px)")

    def _build_ink_pen_menu(self, menu: QMenu) -> None:
        for label, rgb in (
            ("Black Ink (#1F1F1F)", 0x1F1F1F),
            ("Blue Ink (#2563EB)", 0x2563EB),
            ("Red Ink (#DC2626)", 0xDC2626),
            ("Green Ink (#16A34A)", 0x16A34A),
            ("Purple Ink (#7C3AED)", 0x7C3AED),
        ):
            act = menu.addAction(label)
            act.triggered.connect(lambda _c=False, c=rgb: self._apply_ink_preset("pen", color_rgb=c))
        menu.addSeparator()
        for label, w in (("Fine (1.5px)", 1.5), ("Medium (2.5px)", 2.5), ("Thick (4.5px)", 4.5)):
            act = menu.addAction(label)
            act.triggered.connect(lambda _c=False, px=w: self._apply_ink_preset("pen", width_px=px))

    def _build_ink_highlighter_menu(self, menu: QMenu) -> None:
        for label, rgb in (
            ("Yellow Highlight (#FFF100)", 0xFFF100),
            ("Cyan Highlight (#67E8F9)", 0x67E8F9),
            ("Pink Highlight (#F9A8D4)", 0xF9A8D4),
            ("Mint Highlight (#86EFAC)", 0x86EFAC),
        ):
            act = menu.addAction(label)
            act.triggered.connect(lambda _c=False, c=rgb: self._apply_ink_preset("highlighter", color_rgb=c))
        menu.addSeparator()
        for label, w in (("Narrow (8px)", 8.0), ("Standard (12px)", 12.0), ("Wide (18px)", 18.0)):
            act = menu.addAction(label)
            act.triggered.connect(lambda _c=False, px=w: self._apply_ink_preset("highlighter", width_px=px))

    def open_recalc_diagnostics_dialog(self) -> RecalcDiagnosticsDialog:
        self._dismiss_inline_editor()
        if self._recalc_diagnostics_dialog is None:
            self._recalc_diagnostics_dialog = _dialogs().RecalcDiagnosticsDialog(
                self.bridge,
                parent=self,
            )
        stats = self._recalc_diagnostics_dialog.refresh()
        self.status_bar.set_notice(
            f"Recalc: {stats.get('formula_cell_count', 0)} formula(s), "
            f"{stats.get('last_eval_cell_count', 0)} evaluated in "
            f"{float(stats.get('last_recalc_ms', 0.0)):.2f} ms "
            f"({stats.get('last_recalc_threads', 1)} thread(s), "
            f"parallel={'on' if stats.get('parallel_enabled', True) else 'off'})"
        )
        self._present_dialog(self._recalc_diagnostics_dialog)
        return self._recalc_diagnostics_dialog

    def _open_automation_from_backstage(self) -> None:
        self.close_backstage()
        self.open_automation_console_dialog()

    def _open_vba_from_backstage(self) -> None:
        self.close_backstage()
        self.open_vba_inspector_dialog()

    def _open_xll_from_backstage(self) -> None:
        self.close_backstage()
        self.open_xll_manager_dialog()

    def _open_recalc_diag_from_backstage(self) -> None:
        self.close_backstage()
        self.open_recalc_diagnostics_dialog()

    def _cmd_toggle_macro_recording(self) -> None:
        self._dismiss_inline_editor()
        if self.bridge.is_macro_recording():
            self.bridge.stop_macro_recording()
        else:
            self.bridge.start_macro_recording()

    def _on_macro_recording_changed(self, recording: bool) -> None:
        if recording:
            self.status_bar.set_notice("Macro recording started...")
        else:
            cnt = len(self.bridge.recorded_macro_actions())
            self.status_bar.set_notice(f"Macro recording stopped ({cnt} action(s) captured)")

    def open_create_table_dialog(self) -> CreateTableDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_create_table_dialog")
        dlg = _dialogs().CreateTableDialog(self.bridge, parent=self)
        return self._attach_dialog("_create_table_dialog", dlg)

    def open_sort_dialog(self) -> SortDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_sort_dialog")
        dlg = _dialogs().SortDialog(self.bridge, parent=self)
        return self._attach_dialog("_sort_dialog", dlg)

    def open_conditional_formatting_dialog(self) -> ConditionalFormattingDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_cf_dialog")
        dlg = _dialogs().ConditionalFormattingDialog(self.bridge, parent=self)
        return self._attach_dialog("_cf_dialog", dlg)

    def open_data_validation_dialog(self) -> DataValidationDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_dv_dialog")
        dlg = _dialogs().DataValidationDialog(self.bridge, parent=self)
        return self._attach_dialog("_dv_dialog", dlg)

    def open_goal_seek_dialog(self) -> GoalSeekDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_goal_seek_dialog")
        dlg = _dialogs().GoalSeekDialog(self.bridge, parent=self)
        return self._attach_dialog("_goal_seek_dialog", dlg)

    def open_data_table_dialog(self) -> DataTableDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_data_table_dialog")
        dlg = _dialogs().DataTableDialog(self.bridge, parent=self)
        return self._attach_dialog("_data_table_dialog", dlg)

    def open_scenario_manager_dialog(self) -> ScenarioManagerDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_scenario_dialog")
        dlg = _dialogs().ScenarioManagerDialog(self.bridge, parent=self)
        return self._attach_dialog("_scenario_dialog", dlg)

    def open_consolidate_dialog(self) -> ConsolidateDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_consolidate_dialog")
        dlg = _dialogs().ConsolidateDialog(self.bridge, parent=self)
        return self._attach_dialog("_consolidate_dialog", dlg)

    def open_forecast_sheet_dialog(self) -> ForecastSheetDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_forecast_dialog")
        dlg = _dialogs().ForecastSheetDialog(self.bridge, parent=self)
        return self._attach_dialog("_forecast_dialog", dlg)

    def open_edit_links_dialog(self) -> EditLinksDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_edit_links_dialog")
        dlg = _dialogs().EditLinksDialog(self.bridge, parent=self)
        return self._attach_dialog("_edit_links_dialog", dlg)

    def open_remove_duplicates_dialog(self) -> RemoveDuplicatesDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_remove_dups_dialog")
        dlg = _dialogs().RemoveDuplicatesDialog(self.bridge, parent=self)
        return self._attach_dialog("_remove_dups_dialog", dlg)

    def open_subtotal_dialog(self) -> SubtotalDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_subtotal_dialog")
        dlg = _dialogs().SubtotalDialog(self.bridge, parent=self)
        return self._attach_dialog("_subtotal_dialog", dlg)

    def open_power_query_dialog(self, initial_kind: str = "csv") -> PowerQueryDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_pq_dialog")
        dlg = _dialogs().PowerQueryDialog(
            self.bridge,
            initial_kind=initial_kind,
            parent=self,
        )
        return self._attach_dialog("_pq_dialog", dlg)

    def open_queries_connections_dialog(self) -> QueriesConnectionsDialog:
        self._dismiss_inline_editor()
        if self._queries_dialog is None:
            self._queries_dialog = _dialogs().QueriesConnectionsDialog(
                self.bridge,
                parent=self,
            )
        else:
            self._queries_dialog.refresh()
        self._present_dialog(self._queries_dialog)
        return self._queries_dialog

    def _cmd_refresh_all_data(self) -> None:
        self._dismiss_inline_editor()
        try:
            summary = self.bridge.refresh_all_data(
                progress_cb=lambda msg: self.status_bar.set_notice(msg),
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Refresh All Data", f"Refresh failed:\n{exc}")
            return

        self.grid_canvas.update()
        self.status_bar.set_notice(
            f"Refreshed {len(summary['queries'])} query(s), "
            f"{len(summary['model_tables'])} model table(s), "
            f"{len(summary['pivots'])} PivotTable(s), "
            f"{summary['charts']} chart(s)"
        )

    def open_solver_dialog(self) -> SolverDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_solver_dialog")
        dlg = _dialogs().SolverDialog(self.bridge, parent=self)
        return self._attach_dialog("_solver_dialog", dlg)

    def open_data_analysis_dialog(self) -> DataAnalysisDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_toolpak_dialog")
        dlg = _dialogs().DataAnalysisDialog(self.bridge, parent=self)
        return self._attach_dialog("_toolpak_dialog", dlg)

    def open_data_model_dialog(self) -> DataModelDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_data_model_dialog")
        dlg = _dialogs().DataModelDialog(self.bridge, parent=self)
        return self._attach_dialog("_data_model_dialog", dlg)

    def _cmd_add_selection_to_model(self) -> None:
        self._dismiss_inline_editor()
        sheet = self.bridge.active_sheet()
        r0, c0, r1, c1 = self.bridge.effective_data_range()
        base_name = re.sub(r"[^A-Za-z0-9_]", "_", sheet).strip("_") or "Table"
        tbl_name = f"Tbl_{base_name}"
        rng_ref = f"{coord_to_a1(r0, c0)}:{coord_to_a1(r1, c1)}"
        try:
            self.bridge.import_sheet_to_data_model(tbl_name, sheet=sheet, range_ref=rng_ref, has_headers=True)
            self.status_bar.set_notice(f"Added {sheet}!{rng_ref} to Data Model as {tbl_name}")
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(f"Add to Data Model failed: {exc}")

    def _present_dialog(self, dlg: object) -> None:
        dlg.show()  # type: ignore[attr-defined]
        if QApplication.platformName() != "offscreen":
            dlg.raise_()  # type: ignore[attr-defined]
            dlg.activateWindow()  # type: ignore[attr-defined]

    def open_format_cells_dialog(self, initial_tab: str = "number") -> FormatCellsDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_format_dialog")
        dlg = _dialogs().FormatCellsDialog(self.bridge, parent=self, initial_tab=initial_tab)
        dlg.style_applied.connect(self.grid_canvas.update)
        dlg.style_applied.connect(self.ribbon.sync_active_cell_state)
        return self._attach_dialog("_format_dialog", dlg, delete_on_close=False)

    def open_find_replace_dialog(self, mode: str = "find") -> FindReplaceDialog:
        self._dismiss_inline_editor()
        if self._find_dialog is None:
            self._find_dialog = _dialogs().FindReplaceDialog(
                self.bridge,
                parent=self,
                initial_tab=mode,
                grid_canvas=self.grid_canvas,
            )
        else:
            self._find_dialog.set_mode(mode)
        self._present_dialog(self._find_dialog)
        self._find_dialog.find_input.setFocus()
        return self._find_dialog

    def open_goto_special_dialog(self) -> GoToSpecialDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_goto_dialog")
        dlg = _dialogs().GoToSpecialDialog(self.bridge, parent=self, grid_canvas=self.grid_canvas)
        return self._attach_dialog("_goto_dialog", dlg)

    def open_hyperlink_dialog(self) -> HyperlinkDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_hyperlink_dialog")
        r, c = self.bridge.active_cell()
        dlg = _dialogs().HyperlinkDialog(self.bridge, r, c, parent=self)
        dlg.hyperlink_applied.connect(
            lambda hl: (
                self.grid_canvas.update(),
                self.status_bar.set_notice(f"Hyperlink set -> {hl.get('effective_target') or hl.get('location') or hl.get('target')}"),
            )
        )
        dlg.hyperlink_removed.connect(
            lambda _coord: (
                self.grid_canvas.update(),
                self.status_bar.set_notice("Hyperlink removed"),
            )
        )
        return self._attach_dialog("_hyperlink_dialog", dlg)

    def open_paste_special_dialog(self) -> PasteSpecialDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_paste_special_dialog")
        dlg = _dialogs().PasteSpecialDialog(parent=self)

        def _apply() -> None:
            opts = dlg.options()
            if self.grid_canvas.apply_paste_special(
                paste_mode=opts.paste_mode,
                operation=opts.operation,
                skip_blanks=opts.skip_blanks,
                transpose=opts.transpose,
            ):
                self.status_bar.set_notice(f"Paste Special ({opts.paste_mode}) applied")
            else:
                self.status_bar.set_notice("Clipboard has no compatible cells to paste")

        dlg.accepted.connect(_apply)
        return self._attach_dialog("_paste_special_dialog", dlg)

    def open_help_dialog(self, initial_tab: str = "topics") -> HelpDialog:
        self._close_stale_widget("_help_dialog")
        dlg = _dialogs().HelpDialog(initial_tab=initial_tab, parent=self)
        return self._attach_dialog("_help_dialog", dlg)

    def open_csv_import_dialog(
        self,
        path: str | Path | None = None,
        *,
        raw_bytes: bytes | None = None,
    ) -> CsvImportDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_csv_dialog")
        dlg = _dialogs().CsvImportDialog(self.bridge, path=path, parent=self, raw_bytes=raw_bytes)
        dlg.file_imported.connect(lambda _p: (self._clear_active_autorecover(), self.close_backstage()))
        return self._attach_dialog("_csv_dialog", dlg)

    def open_text_to_columns_dialog(self) -> TextToColumnsDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_ttc_dialog")
        dlg = _dialogs().TextToColumnsDialog(self.bridge, parent=self, grid_canvas=self.grid_canvas)
        dlg.applied.connect(self._on_text_to_columns_applied)
        return self._attach_dialog("_ttc_dialog", dlg)

    def open_name_manager_dialog(self) -> NameManagerDialog:
        self._dismiss_inline_editor()
        if self._name_manager_dialog is None:
            self._name_manager_dialog = _dialogs().NameManagerDialog(self.bridge, parent=self)
            self._name_manager_dialog.names_updated.connect(self.grid_canvas.update)
        else:
            self._name_manager_dialog.refresh()
        self._present_dialog(self._name_manager_dialog)
        return self._name_manager_dialog

    def open_evaluate_formula_dialog(self) -> EvaluateFormulaDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_eval_formula_dialog")
        r, c = self.bridge.active_cell()
        dlg = _dialogs().EvaluateFormulaDialog(
            self.bridge,
            parent=self,
            sheet=self.bridge.active_sheet(),
            row=r,
            col=c,
        )
        return self._attach_dialog("_eval_formula_dialog", dlg, delete_on_close=False)

    def _on_text_to_columns_applied(self, bounds: tuple[int, int, int, int]) -> None:
        self.grid_canvas.update()
        self.status_bar.set_notice(
            f"Split text into columns {coord_to_a1(bounds[0], bounds[1])}:{coord_to_a1(bounds[2], bounds[3])}"
        )

    # ---- Phase 5: Tables, Sort/Filter, Data Tools, Outlines ----

    def _active_table(self) -> dict | None:
        r, c = self.bridge.active_cell()
        return self.bridge.get_table_at(r, c)

    def _has_header_row(self, r0: int, c0: int, r1: int, c1: int) -> bool:
        """Guess whether the first row holds titles: a number there is data unless it looks different."""
        info = self.bridge.get_auto_filter_info()
        if (info and info["range"][0] == r0) or self.bridge.get_table_at(r0, c0) is not None:
            return True
        if r1 <= r0:
            return False
        for c in range(c0, c1 + 1):
            if isinstance(self.bridge.get_cell_value(r0, c), (int, float)):
                top, below = (self.bridge.get_cell_style(r, c) for r in (r0, r0 + 1))
                return any(top[k] != below[k] for k in ("font", "fill"))
        return True

    def _cmd_quick_sort(self, order: str) -> None:
        self._dismiss_inline_editor()
        r0, c0, r1, c1 = self.bridge.effective_data_range()
        _ar, ac = self.bridge.active_cell()
        col_off = max(0, min(c1 - c0, ac - c0))
        try:
            self.bridge.sort_range(
                r0, c0, r1, c1, [{"col_offset": col_off, "order": order}],
                has_header=self._has_header_row(r0, c0, r1, c1),
            )
            self.status_bar.set_notice(f"Sorted selection ({order})")
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(str(exc))

    def _cmd_toggle_filter(self) -> None:
        self._dismiss_inline_editor()
        try:
            tbl = self._active_table()
            if tbl is not None:
                self.bridge.toggle_auto_filter(table_name=tbl["name"])
            else:
                self.bridge.toggle_auto_filter()
            self.grid_canvas.update()
            self.status_bar.set_notice("Toggled AutoFilter")
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(str(exc))

    def _cmd_clear_filter(self) -> None:
        self._dismiss_inline_editor()
        try:
            tbl = self._active_table()
            self.bridge.clear_auto_filter(table_name=tbl["name"] if tbl else None)
            self.grid_canvas.update()
            self.status_bar.set_notice("Cleared filters")
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(str(exc))

    def _cmd_reapply_filter(self) -> None:
        self._dismiss_inline_editor()
        try:
            tbl = self._active_table()
            self.bridge.reapply_auto_filter(table_name=tbl["name"] if tbl else None)
            self.grid_canvas.update()
            self.status_bar.set_notice("Reapplied filters")
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(str(exc))

    def _cmd_flash_fill(self) -> None:
        self._dismiss_inline_editor()
        try:
            edits = self.bridge.flash_fill()
            self.grid_canvas.update()
            self.status_bar.set_notice(f"Flash Fill updated {len(edits)} cell(s)")
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(str(exc))

    def _cmd_toggle_circle_invalid(self) -> None:
        self._dismiss_inline_editor()
        state = self.bridge.toggle_circle_invalid_data()
        self.grid_canvas.update()
        self.status_bar.set_notice(
            "Invalid Data circles enabled" if state else "Invalid Data circles cleared"
        )

    def _cmd_outline_group(self) -> None:
        self._dismiss_inline_editor()
        try:
            r0, c0, r1, c1 = self.bridge.selection_range()
            if r0 == 0 and r1 == MAX_ROWS - 1:
                self.bridge.group_cols(c0, c1)
            else:
                self.bridge.group_rows(r0, r1)
            self.grid_canvas.update()
            self.status_bar.set_notice("Grouped outline level")
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(f"Group outline failed: {exc}")

    def _cmd_outline_ungroup(self) -> None:
        self._dismiss_inline_editor()
        try:
            r0, c0, r1, c1 = self.bridge.selection_range()
            if r0 == 0 and r1 == MAX_ROWS - 1:
                self.bridge.ungroup_cols(c0, c1)
            else:
                self.bridge.ungroup_rows(r0, r1)
            self.grid_canvas.update()
            self.status_bar.set_notice("Ungrouped outline level")
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(f"Ungroup outline failed: {exc}")

    def _cmd_toggle_table_flag(self, key: str) -> None:
        tbl = self._active_table()
        if tbl is None:
            return
        cur = bool(tbl.get(key, False))
        try:
            self.bridge.update_table(tbl["name"], **{key: not cur})
            self.ribbon.sync_active_cell_state()
            self.grid_canvas.update()
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(f"Update Table failed: {exc}")

    def _cmd_cycle_table_style(self) -> None:
        tbl = self._active_table()
        if tbl is None:
            return
        presets = (
            "TableStyleMedium2",
            "TableStyleMedium9",
            "TableStyleLight9",
            "TableStyleDark2",
        )
        cur = str(tbl.get("style_name", "TableStyleMedium2"))
        nxt = presets[(presets.index(cur) + 1) % len(presets)] if cur in presets else presets[0]
        self._apply_table_style(nxt)

    def _apply_table_style(self, style_name: str) -> None:
        tbl = self._active_table()
        if tbl is None:
            return
        try:
            self.bridge.update_table(tbl["name"], style_name=style_name)
            self.grid_canvas.update()
            self.status_bar.set_notice(f"Table style: {style_name}")
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(f"Table Style failed: {exc}")

    # ---- Phase 6: Charts, Drawings, Comments, PivotTables, Sparklines ----

    def open_sparkline_dialog(
        self, *, default_type: str = "line", group_id: int | None = None
    ) -> SparklineDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_sparkline_dialog")
        dlg = _dialogs().SparklineDialog(
            self.bridge,
            default_type=default_type,
            group_id=group_id,
            parent=self,
        )
        return self._attach_dialog("_sparkline_dialog", dlg)

    def open_chart_dialog(
        self,
        *,
        chart_id: int | None = None,
        default_chart_type: str = "column_clustered",
        pivot_source: dict[str, Any] | None = None,
    ) -> ChartDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_chart_dialog")
        if pivot_source is None and chart_id is None:
            ap = self._active_pivot()
            if ap is not None:
                pivot_source = {
                    "pivot_table_id": int(ap["id"]),
                    "pivot_name": str(ap.get("name") or f"PivotTable{ap['id']}"),
                    "fmt_id": 0,
                }
        dlg = _dialogs().ChartDialog(
            self.bridge,
            chart_id=chart_id,
            default_chart_type=default_chart_type,
            pivot_source=pivot_source,
            parent=self,
        )
        return self._attach_dialog("_chart_dialog", dlg)

    def open_pivot_builder(self, *, pivot_id: int | None = None) -> PivotBuilderPane:
        self._dismiss_inline_editor()
        self._close_stale_widget("_pivot_builder")
        pane = _dialogs().PivotBuilderPane(self.bridge, pivot_id=pivot_id, parent=self)
        return self._attach_dialog("_pivot_builder", pane)

    def open_comment_dialog(self) -> CommentDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_comment_dialog")
        r, c = self.bridge.active_cell()
        dlg = _dialogs().CommentDialog(self.bridge, r, c, parent=self)
        return self._attach_dialog("_comment_dialog", dlg)

    def open_shape_edit_dialog(self, drawing_id: int) -> ShapeEditDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_shape_edit_dialog")
        dlg = _dialogs().ShapeEditDialog(self.bridge, drawing_id, parent=self)
        return self._attach_dialog("_shape_edit_dialog", dlg)

    def _build_insert_control_menu(self, menu: QMenu) -> None:
        self._populate_menu_items(
            menu,
            (
                ("Button (Form Control)", lambda: self._cmd_insert_form_control("button")),
                ("Check Box (Form Control)", lambda: self._cmd_insert_form_control("checkbox")),
                ("Option Button (Form Control)", lambda: self._cmd_insert_form_control("option_button")),
                ("Spin Button (Form Control)", lambda: self._cmd_insert_form_control("spin_button")),
                ("List Box (Form Control)", lambda: self._cmd_insert_form_control("list_box")),
                ("Combo Box (Form Control)", lambda: self._cmd_insert_form_control("combo_box")),
                None,
                ("Control Properties / Assign Macro...", self._cmd_edit_selected_form_control),
            ),
        )

    def _cmd_insert_form_control(self, control_kind: str = "button") -> None:
        self._dismiss_inline_editor()
        r, c = self.bridge.active_cell()
        x = max(16.0, float(c) * 64.0)
        y = max(16.0, float(r) * 20.0)
        dims = {
            "button": (110.0, 28.0, "Button"),
            "checkbox": (124.0, 24.0, "Check Box"),
            "option_button": (132.0, 24.0, "Option Button"),
            "spin_button": (32.0, 44.0, ""),
            "list_box": (132.0, 84.0, ""),
            "combo_box": (136.0, 24.0, ""),
        }
        w, h, lbl = dims.get(control_kind, (110.0, 28.0, "Button"))
        try:
            drw = self.bridge.add_form_control(
                control_kind=control_kind,
                label=lbl,
                x=x,
                y=y,
                width=w,
                height=h,
            )
            self.grid_canvas.select_drawing(int(drw["id"]))
            self.status_bar.set_notice(f"Inserted Form Control: {drw.get('name', control_kind)}")
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(f"Insert Form Control failed: {exc}")

    def _cmd_edit_selected_form_control(self) -> None:
        drw = self.grid_canvas.selected_drawing()
        if drw is None or drw.get("kind") != "form_control":
            self.status_bar.set_notice("Select a Form Control first to edit its properties.")
            return
        self.open_form_control_properties_dialog(int(drw["id"]))

    def open_form_control_properties_dialog(self, drawing_id: int) -> None:
        from PySide6.QtWidgets import (
            QComboBox,
            QDialog,
            QDialogButtonBox,
            QFormLayout,
            QLineEdit,
            QSpinBox,
        )

        self._dismiss_inline_editor()
        drw = next(
            (d for d in self.bridge.list_drawings() if int(d["id"]) == int(drawing_id)),
            None,
        )
        if drw is None or drw.get("kind") != "form_control":
            self.status_bar.set_notice("Form Control not found.")
            return

        ctrl_kind = str(drw.get("control_kind") or "button")
        dlg = QDialog(self)
        dlg.setWindowTitle(f"Format Control — {drw.get('name', ctrl_kind)}")
        form = QFormLayout(dlg)

        label_edit = QLineEdit(str(drw.get("label") or ""), dlg)
        macro_combo = QComboBox(dlg)
        macro_combo.setEditable(True)
        macro_combo.addItem("")
        for mod in self.bridge.list_vba_modules():
            for proc in mod.get("procedures", []):
                pname = str(proc.get("name", "")).strip()
                if pname:
                    macro_combo.addItem(pname)
        cur_macro = str(drw.get("macro_name") or "")
        macro_combo.setCurrentText(cur_macro)

        link_edit = QLineEdit(str(drw.get("linked_cell") or ""), dlg)
        link_edit.setPlaceholderText("e.g. $B$2 or Sheet1!B2")
        input_range_edit = QLineEdit(str(drw.get("input_range") or ""), dlg)
        input_range_edit.setPlaceholderText("e.g. $A$1:$A$6 or Sheet2!A1:A6")

        form.addRow("Label:", label_edit)
        form.addRow("Assign Macro:", macro_combo)
        form.addRow("Cell link:", link_edit)
        if ctrl_kind in ("list_box", "combo_box"):
            form.addRow("Input range:", input_range_edit)

        min_spin = QSpinBox(dlg)
        max_spin = QSpinBox(dlg)
        step_spin = QSpinBox(dlg)
        val_spin = QSpinBox(dlg)
        for sp_w in (min_spin, max_spin, val_spin):
            sp_w.setRange(-1000000, 1000000)
        step_spin.setRange(1, 100000)
        min_spin.setValue(int(drw.get("min", 0)))
        max_spin.setValue(int(drw.get("max", 100)))
        step_spin.setValue(int(drw.get("step", 1)))
        val_spin.setValue(int(drw.get("value", 0)))
        if ctrl_kind == "spin_button":
            form.addRow("Current value:", val_spin)
            form.addRow("Minimum:", min_spin)
            form.addRow("Maximum:", max_spin)
            form.addRow("Incremental change:", step_spin)
        elif ctrl_kind in ("list_box", "combo_box"):
            val_spin.setRange(0, 1000000)
            form.addRow("Selected index:", val_spin)

        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            parent=dlg,
        )
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        form.addRow(btns)

        if dlg.exec() == QDialog.DialogCode.Accepted:
            kwargs: dict[str, Any] = {
                "label": label_edit.text(),
                "macro_name": macro_combo.currentText().strip(),
                "linked_cell": link_edit.text().strip(),
            }
            if ctrl_kind == "spin_button":
                kwargs.update(
                    value=val_spin.value(),
                    min_val=min_spin.value(),
                    max_val=max_spin.value(),
                    step=step_spin.value(),
                )
            elif ctrl_kind in ("list_box", "combo_box"):
                kwargs.update(
                    input_range=input_range_edit.text().strip(),
                    value=val_spin.value(),
                )
            ok, _ = self._guard_bridge_edit(
                lambda: self.bridge.update_form_control(int(drawing_id), **kwargs)
            )
            if ok:
                self.status_bar.set_notice(f"Updated Form Control '{drw.get('name', drawing_id)}'")

    def _on_drawing_selection_changed(self, drawing: dict | None) -> None:
        kind = drawing.get("kind") if drawing is not None else None
        self.ribbon.set_object_context(str(kind) if kind in ("shape", "picture", "textbox") else None)
        if drawing is not None and drawing.get("chart_id") is not None:
            cid = int(drawing["chart_id"])
            ch = next((c for c in self.bridge.list_charts() if int(c["id"]) == cid), None)
            self.ribbon.set_chart_context(
                True, show_legend=bool(ch.get("show_legend", True)) if ch else True
            )
        else:
            self.ribbon.set_chart_context(False)

    def _on_slicer_selection_changed(self, slicer: dict | None) -> None:
        has_pivot_float = slicer is not None or self.grid_canvas.selected_timeline_id() is not None
        self.ribbon.set_pivot_context(has_pivot_float)
        self.ribbon.sync_active_cell_state()

    def _on_timeline_selection_changed(self, timeline: dict | None) -> None:
        has_pivot_float = timeline is not None or self.grid_canvas.selected_slicer_id() is not None
        self.ribbon.set_pivot_context(has_pivot_float)
        self.ribbon.sync_active_cell_state()

    def _cmd_insert_picture(self) -> None:
        self._dismiss_inline_editor()
        path, _ = QFileDialog.getOpenFileName(
            self,
            localize.say("Insert Picture"),
            "",
            "Images (*.png *.jpg *.jpeg *.gif *.bmp);;All Files (*.*)",
        )
        if not path:
            return
        try:
            raw = Path(path).read_bytes()
            drw = self.bridge.add_picture(raw, x=120.0, y=60.0)
            self.grid_canvas.select_drawing(int(drw["id"]))
            self.status_bar.set_notice(f"Inserted picture: {Path(path).name}")
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(f"Insert Picture failed: {exc}")

    def _cmd_insert_camera(self) -> None:
        self._dismiss_inline_editor()
        r0, c0, r1, c1 = self.bridge.selection_range()
        sheet = self.bridge.active_sheet()
        qsheet = sheet.replace("'", "''")
        if r0 == r1 and c0 == c1:
            ref_str = f"'{qsheet}'!${col_to_letters(c0)}${r0 + 1}"
        else:
            ref_str = (
                f"'{qsheet}'!${col_to_letters(c0)}${r0 + 1}"
                f":${col_to_letters(c1)}${r1 + 1}"
            )
        w = max(64.0, sum(self.bridge.get_col_width(c) for c in range(c0, min(c1 + 1, c0 + 16))))
        h = max(24.0, sum(self.bridge.get_row_height(r) for r in range(r0, min(r1 + 1, r0 + 32))))
        x = sum(self.bridge.get_col_width(c) for c in range(c1 + 1)) + 12.0
        y = sum(self.bridge.get_row_height(r) for r in range(r0))
        try:
            drw = self.bridge.add_camera_picture(
                ref_str,
                x=x,
                y=y,
                width=w,
                height=h,
            )
            self.grid_canvas.select_drawing(int(drw["id"]))
            self.status_bar.set_notice(f"Inserted Camera picture linked to {ref_str}")
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(f"Insert Camera failed: {exc}")

    def _cmd_insert_shape(self, *, preset: str = "roundRect", text: str = "Shape") -> None:
        self._dismiss_inline_editor()
        r, c = self.bridge.active_cell()
        x = max(16.0, float(c) * 64.0)
        y = max(16.0, float(r) * 20.0)
        try:
            drw = self.bridge.insert_shape(preset, text=text, x=x, y=y, width=130.0, height=56.0)
            self.grid_canvas.select_drawing(int(drw["id"]))
            self.status_bar.set_notice(f"Inserted {preset}")
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(f"Insert Shape failed: {exc}")

    def _cmd_quick_chart(self, chart_type: str) -> None:
        self._dismiss_inline_editor()
        ap = self._active_pivot()
        if ap is not None:
            pid = int(ap["id"])
            pname = str(ap.get("name") or f"PivotTable{pid}")
            fp = ap.get("occupied_bounds") or ap.get("location_bounds") or [0, 0, 5, 3]
            try:
                ch = self.bridge.create_chart(
                    chart_type=chart_type,
                    title=f"{pname} Chart",
                    pivot_source={"pivot_table_id": pid, "pivot_name": pname, "fmt_id": 0},
                    x=max(260.0, float(int(fp[3]) + 2) * 64.0),
                    y=max(24.0, float(int(fp[0])) * 20.0),
                    width=360.0,
                    height=220.0,
                    sheet=str(ap.get("sheet") or self.bridge.active_sheet()),
                )
                self.grid_canvas.select_drawing(int(ch["drawing_id"]))
                self.status_bar.set_notice(f"Inserted PivotChart ({chart_type}) for {pname}")
            except Exception as exc:  # noqa: BLE001
                self.status_bar.set_notice(f"Insert PivotChart failed: {exc}")
            return
        r0, c0, r1, c1 = self.bridge.effective_data_range()
        try:
            ch = self.bridge.create_chart_from_selection(
                r0,
                c0,
                r1,
                c1,
                chart_type=chart_type,
                x=max(260.0, float(c1 + 2) * 64.0),
                y=max(24.0, float(r0) * 20.0),
                width=360.0,
                height=220.0,
            )
            self.grid_canvas.select_drawing(int(ch["drawing_id"]))
            self.status_bar.set_notice(f"Inserted {chart_type} chart")
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(f"Insert Chart failed: {exc}")

    def _selected_chart(self) -> dict | None:
        drw = self.grid_canvas.selected_drawing()
        if drw is None or drw.get("chart_id") is None:
            return None
        cid = int(drw["chart_id"])
        return next((c for c in self.bridge.list_charts() if int(c["id"]) == cid), None)

    def _cmd_edit_selected_chart(self) -> None:
        ch = self._selected_chart()
        self.open_chart_dialog(chart_id=int(ch["id"]) if ch is not None else None)

    def _cmd_switch_chart_row_col(self) -> None:
        ch = self._selected_chart()
        if ch is None:
            return
        nxt = "rows" if ch.get("row_col", "columns") == "columns" else "columns"
        self._guard_bridge_edit(lambda: self.bridge.update_chart(int(ch["id"]), row_col=nxt))

    def _cmd_toggle_chart_legend(self) -> None:
        ch = self._selected_chart()
        if ch is None:
            return
        nxt = not bool(ch.get("show_legend", True))
        ok, _ = self._guard_bridge_edit(
            lambda: self.bridge.update_chart(int(ch["id"]), show_legend=nxt)
        )
        if ok:
            self.ribbon.set_chart_context(True, show_legend=nxt)

    def _cmd_toggle_chart_trendline(self) -> None:
        ch = self._selected_chart()
        if ch is None or not ch.get("series"):
            return
        sers = [dict(s) for s in ch["series"]]
        if sers[0].get("trendlines"):
            sers[0]["trendlines"] = []
        else:
            sers[0]["trendlines"] = [
                {"trend_type": "linear", "display_equation": True, "display_r_squared": True}
            ]
        self._guard_bridge_edit(lambda: self.bridge.update_chart(int(ch["id"]), series=sers))

    def _cmd_reorder_drawing(self, op: str) -> None:
        did = self.grid_canvas.selected_drawing_id()
        if did is not None:
            self._guard_bridge_edit(lambda: self.bridge.reorder_drawing(did, op))

    def _cmd_delete_selected_float(self) -> None:
        if not self.grid_canvas._delete_selected_float():
            self.status_bar.set_notice("Select a chart, shape, or slicer first")

    def _selected_slicer_target_pivot(self) -> dict | None:
        sheet = self.bridge.active_sheet()
        ctrl = None
        sid = self.grid_canvas.selected_slicer_id()
        if sid is not None:
            ctrl = next(
                (s for s in self.bridge.list_pivot_slicers(sheet) if int(s["id"]) == int(sid)),
                None,
            )
        elif (tid := self.grid_canvas.selected_timeline_id()) is not None:
            ctrl = next(
                (t for t in self.bridge.list_pivot_timelines(sheet) if int(t["id"]) == int(tid)),
                None,
            )
        if ctrl is None:
            return None
        sheet_pts = self.bridge.list_pivot_tables(sheet)
        target_ids = {int(pid) for pid in (ctrl.get("target_pivot_ids") or [])}
        if target_ids:
            for pt in sheet_pts:
                if int(pt["id"]) in target_ids:
                    return pt
            for pt in self.bridge.list_pivot_tables(all_sheets=True):
                if int(pt["id"]) in target_ids:
                    return pt
        elif ctrl.get("cache_id") is not None:
            scid = int(ctrl["cache_id"])
            for pt in sheet_pts:
                if int(pt.get("cache_id", -1)) == scid:
                    return pt
            for pt in self.bridge.list_pivot_tables(all_sheets=True):
                if int(pt.get("cache_id", -1)) == scid:
                    return pt
        return None

    def _active_pivot(self) -> dict | None:
        slicer_pt = self._selected_slicer_target_pivot()
        if slicer_pt is not None:
            return slicer_pt
        sheet = self.bridge.active_sheet()
        sheet_pts = self.bridge.list_pivot_tables(sheet)
        r, c = self.bridge.active_cell()
        for pt in sheet_pts:
            fp = pt.get("occupied_bounds") or pt.get("location_bounds") or pt.get("footprint")
            if fp and len(fp) == 4 and fp[0] <= r <= fp[2] and fp[1] <= c <= fp[3]:
                return pt
        return sheet_pts[0] if len(sheet_pts) == 1 else None

    def _cmd_open_active_pivot_builder(self) -> None:
        pt = self._active_pivot()
        self.open_pivot_builder(pivot_id=int(pt["id"]) if pt is not None else None)

    def _cmd_refresh_active_pivot(self) -> None:
        pt = self._active_pivot()
        if pt is not None:
            ok, _ = self._guard_bridge_edit(
                lambda: self.bridge.refresh_pivot_table(int(pt["id"]))
            )
            if ok:
                self.status_bar.set_notice(f"Refreshed {pt.get('name', 'PivotTable')}")

    def _cmd_refresh_all_pivots(self) -> None:
        pts = self.bridge.list_pivot_tables(all_sheets=True)
        if not pts:
            self.status_bar.set_notice("No PivotTables to refresh")
            return
        def _do_all() -> None:
            with self.bridge.undo_group("Refresh All PivotTables"):
                for pt in pts:
                    self.bridge.refresh_pivot_table(int(pt["id"]))

        ok, _ = self._guard_bridge_edit(_do_all)
        if ok:
            self.status_bar.set_notice("Refreshed all PivotTables")

    def _cmd_insert_slicer(self) -> None:
        pt = self._active_pivot()
        if pt is None:
            self.status_bar.set_notice("Place cursor inside a PivotTable to insert a Slicer")
            return
        fields = [str(f["name"]) for f in pt.get("fields") or [] if not f.get("is_calculated")]
        if not fields:
            return
        chosen = fields[0]
        if len(fields) > 1:
            picked, ok = QInputDialog.getItem(
                self, "Insert Slicer", "Select field:", fields, 0, False
            )
            if not ok or not picked:
                return
            chosen = picked
        fp = pt.get("occupied_bounds") or pt.get("location_bounds") or pt.get("footprint") or [0, 0, 0, 0]
        ok_ins, sl = self._guard_bridge_edit(
            lambda: self.bridge.create_pivot_slicer(
                field_name=chosen,
                cache_id=int(pt["cache_id"]),
                sheet=pt["sheet"],
                target_pivot_ids=[int(pt["id"])],
                x=max(200.0, float(fp[3] + 2) * 64.0),
                y=max(24.0, float(fp[0]) * 20.0),
                width=160.0,
                height=180.0,
            )
        )
        if ok_ins and sl is not None:
            self.grid_canvas.select_slicer(int(sl["id"]))

    def _cmd_insert_timeline(self) -> None:
        pt = self._active_pivot()
        if pt is None:
            self.status_bar.set_notice("Place cursor inside a PivotTable to insert a Timeline")
            return
        fields = [str(f["name"]) for f in pt.get("fields") or [] if not f.get("is_calculated")]
        if not fields:
            return
        preferred_idx = next(
            (
                i
                for i, fn in enumerate(fields)
                if "date" in fn.lower() or "time" in fn.lower() or "month" in fn.lower() or "year" in fn.lower()
            ),
            0,
        )
        chosen = fields[preferred_idx]
        if len(fields) > 1:
            picked, ok = QInputDialog.getItem(
                self, "Insert Timeline", "Select date field:", fields, preferred_idx, False
            )
            if not ok or not picked:
                return
            chosen = picked
        fp = pt.get("occupied_bounds") or pt.get("location_bounds") or pt.get("footprint") or [0, 0, 0, 0]
        ok_ins, tl = self._guard_bridge_edit(
            lambda: self.bridge.create_pivot_timeline(
                field_name=chosen,
                cache_id=int(pt["cache_id"]),
                sheet=pt["sheet"],
                target_pivot_ids=[int(pt["id"])],
                x=max(200.0, float(fp[3] + 2) * 64.0),
                y=max(24.0, float(fp[0]) * 20.0),
                width=280.0,
                height=130.0,
            )
        )
        if ok_ins and tl is not None:
            self.grid_canvas.select_timeline(int(tl["id"]))

    def _cmd_toggle_pivot_total(self, flag: str) -> None:
        pt = self._active_pivot()
        if pt is None:
            return
        cur = bool(pt.get(flag, True))
        ok, _ = self._guard_bridge_edit(
            lambda: self.bridge.update_pivot_table(int(pt["id"]), **{flag: not cur})
        )
        if ok:
            self.ribbon.sync_active_cell_state()

    def _cmd_toggle_pivot_option(self, flag: str) -> None:
        pt = self._active_pivot()
        if pt is None:
            return
        default = flag == "repeat_all_labels"
        cur = bool(pt.get(flag, default))
        ok, _ = self._guard_bridge_edit(
            lambda: self.bridge.update_pivot_table(int(pt["id"]), **{flag: not cur})
        )
        if ok:
            self.ribbon.sync_active_cell_state()
            self.grid_canvas.update()
            self.status_bar.set_notice(f"Updated Pivot {flag}: {not cur}")

    def _cmd_cycle_pivot_report_layout(self) -> None:
        pt = self._active_pivot()
        if pt is None:
            return
        cur = str(pt.get("report_layout") or ("compact" if pt.get("compact_layout") else "tabular")).lower()
        order = ("compact", "outline", "tabular")
        nxt = order[(order.index(cur) + 1) % len(order)] if cur in order else "outline"
        ok, _ = self._guard_bridge_edit(
            lambda: self.bridge.update_pivot_table(
                int(pt["id"]),
                report_layout=nxt,
                compact_layout=(nxt == "compact"),
            )
        )
        if ok:
            self.ribbon.sync_active_cell_state()
            self.grid_canvas.update()
            self.status_bar.set_notice(f"Pivot Report Layout: {nxt.title()}")

    def _cmd_pivot_show_details(self) -> None:
        pt = self._active_pivot()
        if pt is None:
            return
        r, c = self.bridge.active_cell()
        try:
            res = self.bridge.drill_down_pivot_cell(int(pt["id"]), (r, c))
            self.grid_canvas.update()
            self.ribbon.sync_active_cell_state()
            self.status_bar.set_notice(
                f"Created detail table {res.get('sheet')} ({res.get('record_count', 0)} rows)"
            )
        except Exception as exc:  # noqa: BLE001
            self.status_bar.set_notice(f"Show Details: {exc}")

    def _cmd_insert_pivot_chart(self) -> None:
        pt = self._active_pivot()
        if pt is None:
            self.status_bar.set_notice("Select a PivotTable cell first to create a PivotChart")
            return
        pid = int(pt["id"])
        pname = str(pt.get("name") or f"PivotTable{pid}")
        fp = pt.get("occupied_bounds") or pt.get("location_bounds") or [0, 0, 5, 3]
        px = max(260.0, float(int(fp[3]) + 2) * 64.0)
        py = max(16.0, float(int(fp[0])) * 20.0)
        ok_ins, ch = self._guard_bridge_edit(
            lambda: self.bridge.create_chart(
                chart_type="column_clustered",
                title=f"{pname} Chart",
                pivot_source={"pivot_table_id": pid, "pivot_name": pname, "fmt_id": 0},
                x=px,
                y=py,
                sheet=str(pt.get("sheet") or self.bridge.active_sheet()),
            )
        )
        if ok_ins and ch is not None:
            self.grid_canvas.update()
            self.status_bar.set_notice(f"Created PivotChart linked to {pname} (#{ch.get('id')})")

    def _cmd_delete_active_pivot(self) -> None:
        pt = self._active_pivot()
        if pt is not None:
            ok, _ = self._guard_bridge_edit(
                lambda: self.bridge.delete_pivot_table(int(pt["id"]))
            )
            if ok:
                self.ribbon.sync_active_cell_state()

    def _cmd_delete_comment(self) -> None:
        r, c = self.bridge.active_cell()
        self._guard_bridge_edit(lambda: self.bridge.delete_comment(r, c))

    def _cmd_toggle_show_comments(self) -> None:
        nxt = not self.grid_canvas.show_all_comments()
        self.grid_canvas.set_show_all_comments(nxt)
        self.ribbon.sync_show_comments(nxt)

    def table_prompt_dialog(self) -> QInputDialog | None:
        return self._table_prompt_dialog

    def _cmd_table_rename(self) -> QInputDialog | None:
        tbl = self._active_table()
        if tbl is None:
            return None
        self._dismiss_inline_editor()
        self._close_stale_widget("_table_prompt_dialog")
        dlg = QInputDialog(self)
        dlg.setWindowTitle("Table Name")
        dlg.setLabelText("Table Name:")
        dlg.setInputMode(QInputDialog.InputMode.TextInput)
        dlg.setTextValue(str(tbl["name"]))
        old_name = str(tbl["name"])

        def _apply_rename() -> None:
            new_name = dlg.textValue().strip()
            if not new_name or new_name == old_name:
                return
            try:
                updated = self.bridge.update_table(old_name, new_name=new_name)
                self.ribbon.sync_active_cell_state()
                self.grid_canvas.update()
                self.status_bar.set_notice(f"Renamed table to {updated['name']}")
            except Exception as exc:  # noqa: BLE001
                self.status_bar.set_notice(f"Rename Table failed: {exc}")

        dlg.accepted.connect(_apply_rename)
        return self._attach_dialog("_table_prompt_dialog", dlg)

    def _cmd_table_resize(self) -> QInputDialog | None:
        tbl = self._active_table()
        if tbl is None:
            return None
        self._dismiss_inline_editor()
        r0, c0, r1, c1 = self.bridge.selection_range()
        if (r0, c0) != (r1, c1):
            try:
                self.bridge.resize_table(tbl["name"], r0, c0, r1, c1)
                self.ribbon.sync_active_cell_state()
                self.grid_canvas.update()
                self.status_bar.set_notice(f"Resized {tbl['name']}")
            except Exception as exc:  # noqa: BLE001
                self.status_bar.set_notice(f"Resize Table failed: {exc}")
            return None

        self._close_stale_widget("_table_prompt_dialog")
        tr0, tc0, tr1, tc1 = tbl["range"]
        default_ref = f"{coord_to_a1(tr0, tc0)}:{coord_to_a1(tr1, tc1)}"
        dlg = QInputDialog(self)
        dlg.setWindowTitle("Resize Table")
        dlg.setLabelText("Select the new data range for your table:")
        dlg.setInputMode(QInputDialog.InputMode.TextInput)
        dlg.setTextValue(default_ref)
        tname = str(tbl["name"])

        def _apply_resize() -> None:
            raw = dlg.textValue().strip()
            try:
                (nr0, nc0), (nr1, nc1) = parse_a1_or_range(raw)
                self.bridge.resize_table(tname, nr0, nc0, nr1, nc1)
                self.ribbon.sync_active_cell_state()
                self.grid_canvas.update()
                self.status_bar.set_notice(f"Resized {tname} to {raw}")
            except Exception as exc:  # noqa: BLE001
                self.status_bar.set_notice(f"Resize Table failed: {exc}")

        dlg.accepted.connect(_apply_resize)
        return self._attach_dialog("_table_prompt_dialog", dlg)

    def _cmd_table_convert_to_range(self) -> None:
        tbl = self._active_table()
        if tbl is not None:
            try:
                self.bridge.delete_table(tbl["name"], keep_data=True)
                self.ribbon.sync_active_cell_state()
                self.grid_canvas.update()
                self.status_bar.set_notice(f"Converted {tbl['name']} to range")
            except Exception as exc:  # noqa: BLE001
                self.status_bar.set_notice(f"Convert to Range failed: {exc}")

    # ---- Editing & Clipboard commands ----

    def _dismiss_inline_editor(self) -> None:
        """Enter the text still being typed before a command runs, as Excel does."""
        self.formula_bar.commit_pending()
        grid = self.grid_canvas
        if not grid.is_editing():
            return
        text = grid.editor.text()
        cell = grid._edit_cell if grid._edit_cell is not None else grid.editor.editing_coord()
        unfinished = is_formula_point_position(text, len(text)) is not None
        same = text == self.formula_bar._visible_cell_raw(*cell) and (
            same_runs(
                grid.editor.rich_runs(), self.bridge.rich_text_runs(*cell, *cell).get(cell, [])
            )
        )
        if unfinished or same:
            grid.cancel_edit()
        else:
            grid.commit_edit(text)
            grid.setFocus(Qt.FocusReason.OtherFocusReason)

    def _cmd_undo(self) -> None:
        self._dismiss_inline_editor()
        try:
            if self.bridge.undo():
                self.status_bar.set_notice("Undid last edit")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_redo(self) -> None:
        self._dismiss_inline_editor()
        try:
            if self.bridge.redo():
                self.status_bar.set_notice("Redid edit")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_clear(self, mode: str = "contents") -> None:
        self._dismiss_inline_editor()
        self.grid_canvas.clear_selection(mode)
        self.status_bar.set_notice(
            "Cleared selection" if mode == "contents" else f"Cleared {mode}"
        )

    def _cmd_ditto(self, *, formula: bool = True) -> None:
        if self.grid_canvas.is_editing():
            r, c = self.grid_canvas.editor.editing_coord()
        else:
            r, c = self.bridge.active_cell()
        if r <= 0:
            return
        if not self.bridge.is_cell_editable(r, c):
            self.status_bar.set_notice(
                "The cell or chart you're trying to change is on a protected sheet. "
                "To make a change, unprotect the sheet."
            )
            return
        if formula:
            if self.bridge.is_cell_formula_hidden(r - 1, c):
                self.status_bar.set_notice("Source cell formula is hidden on a protected sheet.")
                return
            text = self.bridge.get_cell_raw(r - 1, c)
        else:
            val = self.bridge.get_cell_value(r - 1, c)
            if val is None:
                text = ""
            elif isinstance(val, bool):
                text = "TRUE" if val else "FALSE"
            elif isinstance(val, float) and math.isfinite(val) and val.is_integer():
                text = str(int(val))
            elif isinstance(val, (int, float)):
                text = repr(val)
            else:
                text = str(val)
            if not self.grid_canvas.is_editing() and text.startswith("="):
                text = f"'{text}"
        if self.grid_canvas.is_editing():
            self.grid_canvas.editor.insert(text)
            self.grid_canvas.editor.textEdited.emit(self.grid_canvas.editor.text())
            return
        try:
            self.bridge.set_cell_input(r, c, text)
            self.grid_canvas.update()
            self.status_bar.set_notice(
                f"Copied {'formula' if formula else 'value'} from {coord_to_a1(r - 1, c)}"
            )
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_copy(self) -> None:
        self._dismiss_inline_editor()
        self.grid_canvas.copy_selection(cut=False)
        self.status_bar.set_notice("Copied selection")

    def _cmd_cut(self) -> None:
        self._dismiss_inline_editor()
        self.grid_canvas.copy_selection(cut=True)
        self.status_bar.set_notice("Cut selection (press Paste or Enter to move)")

    def _cmd_paste(self) -> None:
        self._dismiss_inline_editor()
        if self.grid_canvas.paste_from_clipboard():
            self.status_bar.set_notice("Pasted from clipboard")

    def _cmd_insert_current_date(self) -> None:
        today = date.today()
        loc = entry_locale()
        num_format = loc.date_format if loc.date_order == "dmy" else "yyyy-mm-dd"
        serial = date_to_serial(today, self.bridge.get_date_1904())
        self._insert_date_or_time("Insert Date", format_date(today, loc), str(serial), num_format)

    def _cmd_insert_current_time(self) -> None:
        now = datetime.now()
        seconds = now.hour * 3600 + now.minute * 60 + now.second
        self._insert_date_or_time(
            "Insert Time", now.strftime("%H:%M:%S"), repr(seconds / 86400), "hh:mm:ss"
        )

    def _insert_date_or_time(self, label: str, text: str, raw: str, num_format: str) -> None:
        if self.grid_canvas.is_editing():
            self.grid_canvas.editor.insert(text)
            self.grid_canvas.editor.textEdited.emit(self.grid_canvas.editor.text())
            return
        r, c = self.bridge.active_cell()
        try:
            with self.bridge.undo_group(label):
                self.bridge.set_cell_input(r, c, raw)
                if self.bridge.get_cell_style(r, c).get("num_format", "General") in ("General", ""):
                    self.bridge.apply_style_range(r, c, r, c, {"num_format": num_format})
                self.grid_canvas._widen_for_number(r, c)
            self.grid_canvas.update()
            self.status_bar.set_notice(f"{label}: {text}")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_insert_shortcut(self) -> None:
        ranges = self.bridge.selection_ranges()
        if ranges and all(c0 == 0 and c1 == MAX_COLS - 1 for _r0, c0, _r1, c1 in ranges):
            self._cmd_insert_rows()
        elif ranges and all(r0 == 0 and r1 == MAX_ROWS - 1 for r0, _c0, r1, _c1 in ranges):
            self._cmd_insert_cols()
        else:
            self._cmd_shift_cells(insert=True)

    def _cmd_delete_shortcut(self) -> None:
        ranges = self.bridge.selection_ranges()
        if ranges and all(c0 == 0 and c1 == MAX_COLS - 1 for _r0, c0, _r1, c1 in ranges):
            self._cmd_delete_rows()
        elif ranges and all(r0 == 0 and r1 == MAX_ROWS - 1 for r0, _c0, r1, _c1 in ranges):
            self._cmd_delete_cols()
        else:
            self._cmd_shift_cells(insert=False)

    def _focus_formula_bar_editor(self) -> None:
        if self.formula_bar.isHidden():
            self._set_formula_bar_visible(True)
        fx = self.formula_bar.fx_input
        fx.setFocus(Qt.FocusReason.OtherFocusReason)
        cur = fx.textCursor()
        cur.setPosition(len(fx.toPlainText()))
        fx.setTextCursor(cur)

    def _handle_formula_bar_point_selection(
        self, phase: str, r0: int, c0: int, r1: int, c1: int
    ) -> bool:
        fx = self.formula_bar.fx_input
        if phase == "has_active_span":
            return bool((fx.hasFocus() or fx._formula_edit_active) and fx._point_ref_span is not None)
        if phase == "press" and not (fx.hasFocus() or fx._formula_edit_active):
            return False
        if phase == "release":
            if fx._formula_edit_active:
                fx.setFocus(Qt.FocusReason.OtherFocusReason)
                return True
            return False
        txt = fx.toPlainText()
        if not txt.startswith("="):
            fx._formula_edit_active = False
            fx._point_ref_span = None
            return False
        cur = fx.textCursor()
        span = is_formula_point_position(txt, cur.position(), fx._point_ref_span)
        if span is None:
            fx._formula_edit_active = False
            fx._point_ref_span = None
            self.formula_bar.screen_tip.dismiss()
            return False
        from hms_excel.ui.formula_editing import format_point_ref

        ref = format_point_ref(
            r0, c0, r1, c1, r1c1=self.bridge.get_r1c1_mode(), anchor=self.bridge.active_cell()
        )
        s, e = span
        new_txt = txt[:s] + ref + txt[e:]
        new_end = s + len(ref)
        fx._point_ref_span = (s, new_end)
        fx._formula_edit_active = True
        fx.setPlainText(new_txt)
        fx.document().setModified(True)
        next_cur = fx.textCursor()
        next_cur.setPosition(new_end)
        fx.setTextCursor(next_cur)
        fx.setFocus(Qt.FocusReason.OtherFocusReason)
        return True

    # ---- Formatting commands ----

    def _active_style(self) -> dict:
        r, c = self.bridge.active_cell()
        return self.bridge.get_cell_style(r, c)

    def _active_font(self) -> dict:
        """Font the buttons act on: that of the characters being typed, or that of the cell."""
        grid = self.grid_canvas
        if grid.is_editing() and grid.editor.can_format_characters():
            run = grid.editor.current_font()
            color = run.get("color")
            return {
                "bold": run["bold"],
                "italic": run["italic"],
                "underline": "single" if run["underline"] else "none",
                "strikethrough": run["strike"],
                "color_rgb": None if color is None else int(color[-6:], 16),
            }
        return self._active_style()["font"]

    def _apply_patch(self, patch: dict) -> None:
        grid = self.grid_canvas
        if set(patch) == {"font"} and grid.is_editing() and grid.editor.can_format_characters():
            grid.editor.apply_font(patch["font"])
            grid.editor.setFocus(Qt.FocusReason.OtherFocusReason)
            return
        self._dismiss_inline_editor()
        try:
            self.bridge.apply_style_ranges(self.bridge.selection_ranges(), patch)
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))
            return
        self.grid_canvas.update()

    def _cmd_format_painter(self) -> None:
        self._dismiss_inline_editor()
        if self.grid_canvas.format_painter_mode() != "off":
            self.grid_canvas.cancel_format_painter()
            self.status_bar.set_notice("Format Painter cancelled")
        else:
            self.grid_canvas.activate_format_painter(locked=False)
            self.status_bar.set_notice("Format Painter active (click target cell)")

    def _cmd_format_painter_lock(self) -> None:
        self._dismiss_inline_editor()
        self.grid_canvas.activate_format_painter(locked=True)
        self.status_bar.set_notice("Format Painter locked (Esc to cancel)")

    def _cmd_toggle_bold(self) -> None:
        cur = bool(self._active_font().get("bold", False))
        self._apply_patch({"font": {"bold": not cur}})

    def _cmd_toggle_italic(self) -> None:
        cur = bool(self._active_font().get("italic", False))
        self._apply_patch({"font": {"italic": not cur}})

    def _cmd_toggle_underline(self) -> None:
        cur = str(self._active_font().get("underline", "none"))
        self._apply_patch({"font": {"underline": "none" if cur != "none" else "single"}})

    def _cmd_toggle_strikethrough(self) -> None:
        cur = bool(self._active_font().get("strikethrough", False))
        self._apply_patch({"font": {"strikethrough": not cur}})

    def _apply_border_preset(self, preset: str) -> None:
        self._dismiss_inline_editor()
        self._active_border_preset = preset
        try:
            self.bridge.apply_border_preset(preset)
            self.grid_canvas.update()
            self.status_bar.set_notice(f"Borders: {preset.replace('_', ' ').title()}")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_toggle_borders(self) -> None:
        if self._active_border_preset != "all":
            self._apply_border_preset(self._active_border_preset)
            return
        b = self._active_style()["borders"]
        has_box = all(b[k]["line_style"] != "none" for k in ("left", "right", "top", "bottom"))
        self._apply_border_preset("none" if has_box else "all")

    def _apply_fill_color_choice(self, rgb: int | None) -> None:
        self._active_fill_rgb = rgb
        self.ribbon.set_command_color_indicator("home.fill_color", rgb)
        if rgb is None:
            self._apply_patch({"fill": {"pattern": "none", "fg_rgb": None, "bg_rgb": None}})
        else:
            self._apply_patch({"fill": {"pattern": "solid", "fg_rgb": rgb}})

    def _cmd_toggle_fill_color(self) -> None:
        if self._active_fill_rgb is None:
            self._apply_patch({"fill": {"pattern": "none", "fg_rgb": None, "bg_rgb": None}})
            return
        fill = self._active_style()["fill"]
        if fill.get("pattern") == "solid" and fill.get("fg_rgb") == self._active_fill_rgb:
            self._apply_patch({"fill": {"pattern": "none", "fg_rgb": None, "bg_rgb": None}})
        else:
            self._apply_patch({"fill": {"pattern": "solid", "fg_rgb": self._active_fill_rgb}})

    def _apply_font_color_choice(self, rgb: int | None) -> None:
        self._active_font_rgb = rgb
        self.ribbon.set_command_color_indicator("home.font_color", rgb)
        self._apply_patch({"font": {"color_rgb": rgb}})

    def _cmd_toggle_font_color(self) -> None:
        cur = self._active_font().get("color_rgb")
        target = self._active_font_rgb
        self._apply_patch({"font": {"color_rgb": None if cur == target else target}})

    def _apply_alignment(self, *, horizontal: str | None = None, vertical: str | None = None) -> None:
        align: dict[str, object] = {}
        if horizontal is not None:
            align["horizontal"] = horizontal
        if vertical is not None:
            align["vertical"] = vertical
        if align:
            self._apply_patch({"alignment": align})

    def _cmd_toggle_wrap_text(self) -> None:
        cur = bool(self._active_style()["alignment"].get("wrap_text", False))
        self._apply_patch({"alignment": {"wrap_text": not cur}})

    def _apply_merge_mode(self, mode: str) -> None:
        self._dismiss_inline_editor()
        r0, c0, _r1, _c1 = self.bridge.selection_range()
        try:
            notice = self.bridge.merge_ranges_mode(mode)
            if notice:
                if notice in ("Merged and centered cells", "Merged cells"):
                    self.grid_canvas.jump_to_a1(coord_to_a1(r0, c0))
                self.status_bar.set_notice(notice)
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))
        self.grid_canvas.update()

    def _cmd_merge_and_center(self) -> None:
        self._apply_merge_mode("center")

    def _step_indent(self, delta: int) -> None:
        cur = int(self._active_style()["alignment"].get("indent", 0))
        nxt = max(0, min(15, cur + delta))
        self._apply_patch({"alignment": {"indent": nxt}})

    def _apply_num_format(self, pattern: str) -> None:
        self._apply_patch({"num_format": pattern})

    def _step_decimals(self, delta: int) -> None:
        cur_fmt = str(self._active_style().get("num_format", "General"))
        self._apply_patch({"num_format": _adjust_decimal_places(cur_fmt, delta)})

    def _on_ribbon_font_family(self, family: str) -> None:
        if family.strip():
            self._apply_patch({"font": {"name": family.strip()}})

    def _on_ribbon_font_size(self, size: float) -> None:
        self._apply_patch({"font": {"size": float(size)}})

    def _popup_pos_under_command(self, cmd_id: str) -> QPoint:
        btn = self.ribbon.command_button(cmd_id)
        if btn is not None and btn.isVisible():
            return btn.mapToGlobal(QPoint(0, btn.height()))
        return self.mapToGlobal(QPoint(120, 110))

    @staticmethod
    def _row_px_to_pt(px: float) -> float:
        return 0.0 if px <= 0.0 else px * 72.0 / 96.0

    @staticmethod
    def _row_pt_to_px(pt: float) -> float:
        return 0.0 if pt <= 0.0 else pt * 96.0 / 72.0

    def _col_digit_and_padding(self) -> tuple[float, float]:
        """Pixels of a digit of the Normal font and the room beside the digits of a column."""
        digit = self.bridge.digit_px()
        return digit, 2.0 * math.ceil(digit / 4.0) + 1.0

    def _col_px_to_chars(self, px: float) -> float:
        digit, padding = self._col_digit_and_padding()
        if px <= 0.0:
            return 0.0
        return (px - padding) / digit if px >= digit + padding else px / (digit + padding)

    def _col_chars_to_px(self, chars: float) -> float:
        digit, padding = self._col_digit_and_padding()
        if chars <= 0.0:
            return 0.0
        return float(round(chars * digit + padding if chars >= 1.0 else chars * (digit + padding)))

    def _close_stale_widget(self, attr: str) -> None:
        widget = getattr(self, attr, None)
        if widget is not None:
            setattr(self, attr, None)
            try:
                widget.close()
                widget.deleteLater()
            except RuntimeError:
                pass

    def _selected_axis_spans(self, *, axis: str) -> list[tuple[int, int]]:
        raw_spans: list[tuple[int, int]] = []
        for r0, c0, r1, c1 in self.bridge.selection_ranges():
            lo, hi = (r0, r1) if axis == "row" else (c0, c1)
            raw_spans.append((min(lo, hi), max(lo, hi)))
        if not raw_spans:
            ar, ac = self.bridge.active_cell()
            idx = ar if axis == "row" else ac
            return [(idx, idx)]
        raw_spans.sort()
        merged: list[tuple[int, int]] = [raw_spans[0]]
        for lo, hi in raw_spans[1:]:
            prev_lo, prev_hi = merged[-1]
            if lo <= prev_hi + 1:
                merged[-1] = (prev_lo, max(prev_hi, hi))
            else:
                merged.append((lo, hi))
        return merged

    def open_insert_function_dialog(
        self,
        *_args: object,
        initial_function: str | None = None,
        initial_category: str | None = None,
    ) -> InsertFunctionDialog:
        target_sheet = self.bridge.active_sheet()
        target_r, target_c = self.bridge.active_cell()
        initial = (
            formula_from_user(self.grid_canvas.editor.text())
            if self.grid_canvas.is_editing()
            else self.bridge.get_cell_raw(target_r, target_c, sheet=target_sheet)
        )
        # The function takes the place of what was being typed.
        self.grid_canvas.cancel_edit()
        self._close_stale_widget("_insert_fn_dialog")
        dlg = _dialogs().InsertFunctionDialog(
            self.spec.worksheet_functions,
            initial_formula=initial,
            initial_category=initial_category,
            initial_function=initial_function,
            parent=self,
        )
        dlg.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)

        def _apply_formula(formula: str) -> None:
            try:
                self.bridge.set_cell_input(
                    target_r, target_c, formula, sheet=target_sheet
                )
                self.grid_canvas.update()
                loc = coord_to_a1(target_r, target_c)
                if target_sheet.lower() != self.bridge.active_sheet().lower():
                    loc = f"{target_sheet}!{loc}"
                self.status_bar.set_notice(f"Inserted {formula} in {loc}")
            except ValueError as exc:
                self.status_bar.set_notice(str(exc))

        dlg.formula_submitted.connect(_apply_formula)
        dlg.destroyed.connect(
            lambda _obj=None, d=dlg: (
                setattr(self, "_insert_fn_dialog", None)
                if self._insert_fn_dialog is d
                else None
            )
        )
        self._insert_fn_dialog = dlg
        self._present_dialog(dlg)
        return dlg

    def apply_cell_style_preset(self, preset_name: str) -> None:
        from hms_excel.ui.cell_styles import apply_preset_to_selection

        self.grid_canvas.clear_hover_style_preview()
        self._dismiss_inline_editor()
        try:
            applied = apply_preset_to_selection(self.bridge, preset_name)
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))
            return
        self.grid_canvas.update()
        self.ribbon.sync_active_cell_state()
        self.status_bar.set_notice(f"Applied Cell Style: {applied}")

    def _cmd_cell_styles(self) -> None:
        from hms_excel.ui.cell_styles import build_cell_styles_menu

        self._dismiss_inline_editor()
        self._close_stale_widget("_cell_styles_menu")
        menu = build_cell_styles_menu(
            self,
            self.apply_cell_style_preset,
            on_hover=self.grid_canvas.set_hover_style_preview,
            on_hide=self.grid_canvas.clear_hover_style_preview,
        )
        menu.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        menu.destroyed.connect(
            lambda _obj=None, m=menu: (
                setattr(self, "_cell_styles_menu", None)
                if self._cell_styles_menu is m
                else None
            )
        )
        self._cell_styles_menu = menu
        menu.popup(self._popup_pos_under_command("home.cell_styles"))

    def _cmd_insert_rows(self) -> None:
        self._dismiss_inline_editor()
        spans = self._selected_axis_spans(axis="row")
        total = sum(r1 - r0 + 1 for r0, r1 in spans)
        try:
            if len(spans) == 1:
                r0, r1 = spans[0]
                self.bridge.insert_rows(r0, max(1, r1 - r0 + 1))
            else:
                with self.bridge.undo_group("Insert Rows"):
                    for r0, r1 in reversed(spans):
                        self.bridge.insert_rows(r0, max(1, r1 - r0 + 1))
            self.grid_canvas.update()
            self.status_bar.set_notice(f"Inserted {total} row(s) at row {spans[0][0] + 1}")
        except ValueError as exc:
            self.status_bar.set_notice(f"Insert rows failed: {exc}")

    def _cmd_delete_rows(self) -> None:
        self._dismiss_inline_editor()
        spans = self._selected_axis_spans(axis="row")
        total = sum(r1 - r0 + 1 for r0, r1 in spans)
        try:
            if len(spans) == 1:
                r0, r1 = spans[0]
                self.bridge.delete_rows(r0, max(1, r1 - r0 + 1))
            else:
                with self.bridge.undo_group("Delete Rows"):
                    for r0, r1 in reversed(spans):
                        self.bridge.delete_rows(r0, max(1, r1 - r0 + 1))
            self.grid_canvas.update()
            self.status_bar.set_notice(f"Deleted {total} row(s) at row {spans[0][0] + 1}")
        except ValueError as exc:
            self.status_bar.set_notice(f"Delete rows failed: {exc}")

    def _cmd_insert_cols(self) -> None:
        self._dismiss_inline_editor()
        spans = self._selected_axis_spans(axis="col")
        total = sum(c1 - c0 + 1 for c0, c1 in spans)
        try:
            if len(spans) == 1:
                c0, c1 = spans[0]
                self.bridge.insert_cols(c0, max(1, c1 - c0 + 1))
            else:
                with self.bridge.undo_group("Insert Columns"):
                    for c0, c1 in reversed(spans):
                        self.bridge.insert_cols(c0, max(1, c1 - c0 + 1))
            self.grid_canvas.update()
            self.status_bar.set_notice(f"Inserted {total} column(s)")
        except ValueError as exc:
            self.status_bar.set_notice(f"Insert columns failed: {exc}")

    def _cmd_delete_cols(self) -> None:
        self._dismiss_inline_editor()
        spans = self._selected_axis_spans(axis="col")
        total = sum(c1 - c0 + 1 for c0, c1 in spans)
        try:
            if len(spans) == 1:
                c0, c1 = spans[0]
                self.bridge.delete_cols(c0, max(1, c1 - c0 + 1))
            else:
                with self.bridge.undo_group("Delete Columns"):
                    for c0, c1 in reversed(spans):
                        self.bridge.delete_cols(c0, max(1, c1 - c0 + 1))
            self.grid_canvas.update()
            self.status_bar.set_notice(f"Deleted {total} column(s)")
        except ValueError as exc:
            self.status_bar.set_notice(f"Delete columns failed: {exc}")

    def _cmd_shift_cells(self, *, insert: bool) -> None:
        """Insert or delete the selected cells; Excel's question says where the others go."""
        from hms_excel.ui.dialogs.shift_cells_dialog import SIDEWAYS, UP_DOWN, ShiftCellsDialog

        self._dismiss_inline_editor()
        l = self._lang
        ranges = self.bridge.selection_ranges()
        r0, c0, r1, c1 = ranges[0]
        if len(ranges) > 1:
            self.status_bar.set_notice(
                tr(
                    "Chỉ chèn, xóa được một vùng ô mỗi lần",
                    "This works on one block of cells at a time",
                    "한 번에 한 범위에서만 사용할 수 있습니다",
                    lang=l,
                )
            )
            return
        # Excel marks the direction in which fewer cells move.
        default = SIDEWAYS if r1 - r0 > c1 - c0 else UP_DOWN
        dialog = ShiftCellsDialog(insert=insert, default=default, lang=l, parent=self)
        if dialog.exec() != dialog.DialogCode.Accepted:
            return
        choice = dialog.choice()
        if choice in (SIDEWAYS, UP_DOWN):
            self.shift_cells(insert=insert, down=choice == UP_DOWN)
        elif choice == "rows":
            (self._cmd_insert_rows if insert else self._cmd_delete_rows)()
        else:
            (self._cmd_insert_cols if insert else self._cmd_delete_cols)()

    def shift_cells(self, *, insert: bool, down: bool) -> bool:
        """Insert or delete the selected cells without asking."""
        l = self._lang
        r0, c0, r1, c1 = self.bridge.selection_ranges()[0]
        try:
            self.bridge.shift_cells(r0, c0, r1, c1, insert=insert, down=down)
        except ValueError as exc:
            QMessageBox.warning(self, "HMS-ECELL", self._shift_cells_problem(str(exc)))
            return False
        self.grid_canvas.update()
        n = (r1 - r0 + 1) * (c1 - c0 + 1)
        self.status_bar.set_notice(
            tr(f"Đã chèn {n} ô", f"Inserted {n} cell(s)", f"셀 {n}개 삽입됨", lang=l)
            if insert
            else tr(f"Đã xóa {n} ô", f"Deleted {n} cell(s)", f"셀 {n}개 삭제됨", lang=l)
        )
        return True

    def _shift_cells_problem(self, message: str) -> str:
        l = self._lang
        if "in a table" in message:
            return tr(
                "Không làm được vì thao tác này sẽ đẩy lệch một phần của bảng trong trang tính.",
                "This operation is not allowed. It would shift cells in a table on your worksheet.",
                "이 작업은 워크시트에 있는 표의 셀을 이동시키므로 사용할 수 없습니다.",
                lang=l,
            )
        if "PivotTable" in message:
            return tr(
                "Không làm được vì thao tác này sẽ đẩy lệch một phần của PivotTable.",
                "We can't make this change because it would move part of a PivotTable.",
                "피벗 테이블의 일부가 이동되므로 변경할 수 없습니다.",
                lang=l,
            )
        if "array" in message.lower():
            return tr(
                "Không thể thay đổi một phần của mảng.",
                "You can't change part of an array.",
                "배열의 일부를 변경할 수 없습니다.",
                lang=l,
            )
        return message

    def _cmd_cells_insert(self) -> None:
        l = self._lang
        self._dismiss_inline_editor()
        self._close_stale_widget("_cells_insert_menu")
        menu = QMenu(tr("Chèn", "Insert", "삽입", lang=l), self)
        menu.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        act_cells = menu.addAction(tr("Chèn ô…", "Insert Cells…", "셀 삽입…", lang=l))
        act_cells.triggered.connect(lambda: self._cmd_shift_cells(insert=True))
        act_rows = menu.addAction(tr("Chèn hàng trang tính", "Insert Sheet Rows", "시트 행 삽입", lang=l))
        act_rows.triggered.connect(self._cmd_insert_rows)
        act_cols = menu.addAction(tr("Chèn cột trang tính", "Insert Sheet Columns", "시트 열 삽입", lang=l))
        act_cols.triggered.connect(self._cmd_insert_cols)
        menu.addSeparator()
        act_sheet = menu.addAction(tr("Chèn trang tính", "Insert Sheet", "시트 삽입", lang=l))
        act_sheet.triggered.connect(lambda: self.sheet_tabs.add_sheet())
        menu.destroyed.connect(
            lambda _obj=None, m=menu: (
                setattr(self, "_cells_insert_menu", None)
                if self._cells_insert_menu is m
                else None
            )
        )
        self._cells_insert_menu = menu
        menu.popup(self._popup_pos_under_command("home.insert_cell"))

    def _cmd_cells_delete(self) -> None:
        l = self._lang
        self._dismiss_inline_editor()
        self._close_stale_widget("_cells_delete_menu")
        menu = QMenu(tr("Xóa", "Delete", "삭제", lang=l), self)
        menu.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        act_cells = menu.addAction(tr("Xóa ô…", "Delete Cells…", "셀 삭제…", lang=l))
        act_cells.triggered.connect(lambda: self._cmd_shift_cells(insert=False))
        act_rows = menu.addAction(tr("Xóa hàng trang tính", "Delete Sheet Rows", "시트 행 삭제", lang=l))
        act_rows.triggered.connect(self._cmd_delete_rows)
        act_cols = menu.addAction(tr("Xóa cột trang tính", "Delete Sheet Columns", "시트 열 삭제", lang=l))
        act_cols.triggered.connect(self._cmd_delete_cols)
        menu.addSeparator()
        act_sheet = menu.addAction(tr("Xóa trang tính", "Delete Sheet", "시트 삭제", lang=l))
        act_sheet.setEnabled(len(self.bridge.sheet_names()) > 1)
        act_sheet.triggered.connect(lambda: self.sheet_tabs.delete_sheet(self.bridge.active_sheet()))
        menu.destroyed.connect(
            lambda _obj=None, m=menu: (
                setattr(self, "_cells_delete_menu", None)
                if self._cells_delete_menu is m
                else None
            )
        )
        self._cells_delete_menu = menu
        menu.popup(self._popup_pos_under_command("home.delete_cell"))

    def _cmd_row_height_dialog(self) -> QInputDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_dimension_prompt_dialog")
        spans = self._selected_axis_spans(axis="row")
        uniforms = [self.bridge.get_uniform_row_height(r0, r1) for r0, r1 in spans]
        if all(u is not None for u in uniforms) and len({round(float(u), 3) for u in uniforms}) == 1:
            cur_px = float(uniforms[0])  # type: ignore[arg-type]
        else:
            cur_px = self.bridge.get_row_height(spans[0][0])
        cur_pt = min(409.0, max(0.0, self._row_px_to_pt(cur_px)))

        dlg = QInputDialog(self)
        dlg.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        dlg.setWindowTitle("Row Height")
        dlg.setLabelText("Row height (points):")
        dlg.setInputMode(QInputDialog.InputMode.DoubleInput)
        dlg.setDoubleRange(0.0, 409.0)
        dlg.setDoubleDecimals(2)
        dlg.setDoubleValue(round(cur_pt, 2))

        def _apply() -> None:
            try:
                pt = dlg.doubleValue()
                px = self._row_pt_to_px(pt)
                if len(spans) == 1:
                    self.bridge.set_row_heights_range(spans[0][0], spans[0][1], px)
                else:
                    with self.bridge.undo_group("Row Height"):
                        for r0, r1 in spans:
                            self.bridge.set_row_heights_range(r0, r1, px)
                self.grid_canvas.update()
                self.status_bar.set_notice(f"Row height set to {pt:.2f} pt")
            except ValueError as exc:
                self.status_bar.set_notice(str(exc))

        dlg.accepted.connect(_apply)
        dlg.destroyed.connect(
            lambda _obj=None, d=dlg: (
                setattr(self, "_dimension_prompt_dialog", None)
                if self._dimension_prompt_dialog is d
                else None
            )
        )
        self._dimension_prompt_dialog = dlg
        self._present_dialog(dlg)
        return dlg

    def _cmd_col_width_dialog(self) -> QInputDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_dimension_prompt_dialog")
        spans = self._selected_axis_spans(axis="col")
        uniforms = [self.bridge.get_uniform_col_width(c0, c1) for c0, c1 in spans]
        if all(u is not None for u in uniforms) and len({round(float(u), 3) for u in uniforms}) == 1:
            cur_px = float(uniforms[0])  # type: ignore[arg-type]
        else:
            cur_px = self.bridge.get_col_width(spans[0][0])
        cur_chars = min(255.0, max(0.0, self._col_px_to_chars(cur_px)))

        dlg = QInputDialog(self)
        dlg.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        dlg.setWindowTitle("Column Width")
        dlg.setLabelText("Column width (characters):")
        dlg.setInputMode(QInputDialog.InputMode.DoubleInput)
        dlg.setDoubleRange(0.0, 255.0)
        dlg.setDoubleDecimals(2)
        dlg.setDoubleValue(round(cur_chars, 2))

        def _apply() -> None:
            try:
                chars = dlg.doubleValue()
                px = self._col_chars_to_px(chars)
                if len(spans) == 1:
                    self.bridge.set_col_widths_range(spans[0][0], spans[0][1], px)
                else:
                    with self.bridge.undo_group("Column Width"):
                        for c0, c1 in spans:
                            self.bridge.set_col_widths_range(c0, c1, px)
                self.grid_canvas.update()
                self.status_bar.set_notice(f"Column width set to {chars:.2f}")
            except ValueError as exc:
                self.status_bar.set_notice(str(exc))

        dlg.accepted.connect(_apply)
        dlg.destroyed.connect(
            lambda _obj=None, d=dlg: (
                setattr(self, "_dimension_prompt_dialog", None)
                if self._dimension_prompt_dialog is d
                else None
            )
        )
        self._dimension_prompt_dialog = dlg
        self._present_dialog(dlg)
        return dlg

    def _cmd_set_rows_hidden(self, hidden: bool) -> None:
        self._dismiss_inline_editor()
        spans = self._selected_axis_spans(axis="row")
        try:
            for r0, r1 in spans:
                self.bridge.set_rows_hidden_range(r0, r1, hidden)
            self.grid_canvas.update()
            self.status_bar.set_notice("Hid selected row(s)" if hidden else "Unhid selected row(s)")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_set_cols_hidden(self, hidden: bool) -> None:
        self._dismiss_inline_editor()
        spans = self._selected_axis_spans(axis="col")
        try:
            for c0, c1 in spans:
                self.bridge.set_cols_hidden_range(c0, c1, hidden)
            self.grid_canvas.update()
            self.status_bar.set_notice("Hid selected column(s)" if hidden else "Unhid selected column(s)")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    # ---- AutoFit & View / Calculation commands ----

    def _cmd_autofit_col(self) -> None:
        self._dismiss_inline_editor()
        try:
            self.grid_canvas.autofit_selected_cols()
            self.status_bar.set_notice("AutoFit column width applied")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_autofit_row(self) -> None:
        self._dismiss_inline_editor()
        try:
            self.grid_canvas.autofit_selected_rows()
            self.status_bar.set_notice("AutoFit row height applied")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_toggle_cells_locked(self) -> None:
        self._dismiss_inline_editor()
        r, c = self.bridge.active_cell()
        cur_locked = bool(self.bridge.get_cell_protection(r, c).get("locked", True))
        target_locked = not cur_locked
        try:
            self.bridge.apply_style_ranges(
                list(self.bridge.selection_ranges()),
                {"protection": {"locked": target_locked}},
            )
            self.grid_canvas.update()
            self.status_bar.set_notice("Cells locked" if target_locked else "Cells unlocked")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_rename_active_sheet_dialog(self) -> None:
        cur = self.bridge.active_sheet()
        self._close_stale_widget("_dimension_prompt_dialog")
        dlg = QInputDialog(self)
        dlg.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        dlg.setWindowTitle("Rename Sheet")
        dlg.setLabelText("New worksheet name:")
        dlg.setTextValue(cur)
        dlg.accepted.connect(lambda: self.sheet_tabs.rename_sheet(cur, dlg.textValue().strip()))
        dlg.destroyed.connect(
            lambda _obj=None, d=dlg: (
                setattr(self, "_dimension_prompt_dialog", None)
                if self._dimension_prompt_dialog is d
                else None
            )
        )
        self._dimension_prompt_dialog = dlg
        self._present_dialog(dlg)

    def _cmd_pick_active_tab_color(self) -> None:
        from PySide6.QtWidgets import QColorDialog

        sheet = self.bridge.active_sheet()
        cur_rgb = self.bridge.get_tab_color(sheet)
        init = QColor(f"#{cur_rgb:06X}") if cur_rgb is not None else QColor("#107C41")
        col = QColorDialog.getColor(init, self, f"Tab Color - {sheet}")
        if col.isValid():
            self.sheet_tabs.set_tab_color(col.rgb() & 0xFFFFFF, sheet)

    def _cmd_fill_direction(self, direction: str) -> None:
        self._dismiss_inline_editor()
        fn_map = {
            "down": self.grid_canvas.fill_down_selection,
            "right": self.grid_canvas.fill_right_selection,
            "up": self.grid_canvas.fill_up_selection,
            "left": self.grid_canvas.fill_left_selection,
        }
        fn = fn_map.get(direction)
        if fn is not None and fn():
            self.status_bar.set_notice(f"Filled selection {direction}")

    def open_fill_series_dialog(self) -> None:
        from hms_excel.ui.dialogs.data_tools_dialogs import FillSeriesDialog

        self._dismiss_inline_editor()
        self._close_stale_widget("_fill_series_dialog")
        dlg = FillSeriesDialog(self.bridge, parent=self)
        dlg.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        dlg.accepted.connect(self.grid_canvas.update)
        dlg.destroyed.connect(
            lambda _obj=None, d=dlg: (
                setattr(self, "_fill_series_dialog", None)
                if self._fill_series_dialog is d
                else None
            )
        )
        self._fill_series_dialog = dlg
        self._present_dialog(dlg)

    def _cmd_recalculate(self) -> None:
        self.bridge.recalculate()
        self.grid_canvas.update()
        self.status_bar.set_notice("Workbook recalculated")

    def _cmd_recalculate_sheet(self) -> None:
        sheet = self.bridge.recalculate_sheet()
        self.grid_canvas.update()
        self.status_bar.set_notice(f"Sheet '{sheet}' recalculated")

    def _cmd_recalculate_all(self) -> None:
        self.bridge.recalculate()
        self.grid_canvas.update()
        self.status_bar.set_notice("All workbook formulas recalculated")

    def _cmd_toggle_calc_mode(self) -> None:
        cur = self.bridge.get_calc_mode()
        nxt = "manual" if cur == "auto" else "auto"
        self.bridge.set_calc_mode(nxt)
        self.grid_canvas.update()
        self.status_bar.set_notice(f"Calculation mode set to {nxt.title()}")

    def _cmd_toggle_show_formulas(self) -> None:
        self._dismiss_inline_editor()
        nxt = not self.bridge.show_formulas
        self.bridge.set_show_formulas(nxt)
        self.ribbon.sync_show_formulas(nxt)
        self.grid_canvas.update()
        self.status_bar.set_notice("Show Formulas enabled" if nxt else "Show Formulas disabled")

    def _cmd_trace_precedents(self) -> None:
        self._dismiss_inline_editor()
        r, c = self.bridge.active_cell()
        rects = self.bridge.add_trace_precedents(r, c)
        self.grid_canvas.update()
        if rects:
            self.status_bar.set_notice(
                f"Tracing {len(rects)} precedent(s) for {coord_to_a1(r, c)}"
            )
        else:
            self.status_bar.set_notice(f"No precedents found for {coord_to_a1(r, c)}")

    def _cmd_trace_dependents(self) -> None:
        self._dismiss_inline_editor()
        r, c = self.bridge.active_cell()
        rects = self.bridge.add_trace_dependents(r, c)
        self.grid_canvas.update()
        if rects:
            self.status_bar.set_notice(
                f"Tracing {len(rects)} dependent(s) for {coord_to_a1(r, c)}"
            )
        else:
            self.status_bar.set_notice(f"No dependents found for {coord_to_a1(r, c)}")

    def _cmd_remove_arrows(self) -> None:
        self.bridge.remove_audit_arrows()
        self.grid_canvas.update()
        self.status_bar.set_notice("Removed formula auditing arrows")

    def _cmd_zoom_100(self) -> None:
        self.status_bar.set_zoom_percent(100)
        self.status_bar.set_notice("Zoom reset to 100%")

    def _sync_view_toggles(self) -> None:
        self.ribbon.sync_view_state(
            show_gridlines=self.grid_canvas.show_gridlines(),
            show_headings=self.grid_canvas.show_headings(),
            show_formula_bar=not self.formula_bar.isHidden(),
        )
        self.ribbon.sync_page_and_protection_state()
        if self._backstage is not None:
            self._backstage.sync_display_flags(
                show_gridlines=self.grid_canvas.show_gridlines(),
                show_headings=self.grid_canvas.show_headings(),
                show_formula_bar=not self.formula_bar.isHidden(),
            )
        self.status_bar.sync_view_mode()

    def _on_protection_or_view_changed(self) -> None:
        self._sync_view_toggles()
        if self.is_backstage_open():
            self.backstage.refresh()

    def _set_gridlines_visible(self, visible: bool) -> None:
        ok, _ = self._guard_bridge_edit(lambda: self.bridge.set_show_gridlines(visible))
        if not ok:
            return
        self.grid_canvas.set_show_gridlines(visible)
        self._sync_view_toggles()
        self.status_bar.set_notice("Gridlines shown" if visible else "Gridlines hidden")

    def _set_headings_visible(self, visible: bool) -> None:
        ok, _ = self._guard_bridge_edit(lambda: self.bridge.set_show_headings(visible))
        if not ok:
            return
        self.grid_canvas.set_show_headings(visible)
        self._sync_view_toggles()
        self.status_bar.set_notice("Headings shown" if visible else "Headings hidden")

    def _set_view_mode(self, mode: str) -> None:
        self._dismiss_inline_editor()
        ok, _ = self._guard_bridge_edit(lambda: self.bridge.set_view_mode(mode))
        if not ok:
            return
        self._sync_view_toggles()
        self.status_bar.set_notice(f"View mode: {mode.replace('_', ' ').title()}")

    def _cmd_toggle_rtl(self) -> None:
        self._dismiss_inline_editor()
        new_rtl = not bool(self.bridge.get_right_to_left())
        ok, _ = self._guard_bridge_edit(lambda: self.bridge.set_right_to_left(new_rtl))
        if not ok:
            return
        self._sync_view_toggles()
        self.status_bar.set_notice(
            "Sheet Right-to-Left enabled" if new_rtl else "Sheet Left-to-Right restored"
        )

    def _collect_sheet_ui_meta(self) -> dict[str, dict[str, Any]]:
        cur = self.bridge.active_sheet()
        ar, ac = self.bridge.active_cell()
        return {
            cur: {
                "scale": int(self.grid_canvas.zoom_percent()),
                "top_left_cell": (int(self.grid_canvas._top_row), int(self.grid_canvas._left_col)),
                "selection": (int(ar), int(ac)),
            }
        }

    def _on_custom_view_applied(self, name: str) -> None:
        self.grid_canvas._sync_view_state_from_bridge()
        cur = self.bridge.active_sheet()
        for cv in self.bridge.list_custom_views():
            if str(cv.get("name", "")).lower() == name.lower():
                sheets_dict = cv.get("sheets") or {}
                sv = next(
                    (v for k, v in sheets_dict.items() if str(k).lower() == cur.lower()),
                    None,
                )
                if isinstance(sv, dict):
                    scale = int(sv.get("scale") or 100)
                    self.grid_canvas.set_zoom_percent(scale)
                    tl = sv.get("top_left_cell")
                    if isinstance(tl, (list, tuple)) and len(tl) == 2:
                        self.grid_canvas.scroll_to(int(tl[0]), int(tl[1]))
                break
        self._sync_view_toggles()
        self.status_bar.set_notice(f"Applied Custom View: {name}")

    def open_custom_views_dialog(self) -> CustomViewsDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_custom_views_dialog")
        dlg = _dialogs().CustomViewsDialog(
            self.bridge,
            sheet_ui_meta_provider=self._collect_sheet_ui_meta,
            parent=self,
        )
        dlg.view_applied.connect(self._on_custom_view_applied)
        return self._attach_dialog("_custom_views_dialog", dlg)

    def open_watch_window_dialog(self) -> WatchWindowDialog:
        self._dismiss_inline_editor()
        existing = self._watch_window_dialog
        if existing is not None:
            try:
                existing.show()
                existing.raise_()
                existing.activateWindow()
                self.ribbon.sync_page_and_protection_state()
                return existing
            except RuntimeError:
                self._watch_window_dialog = None
        dlg = _dialogs().WatchWindowDialog(self.bridge, parent=self)
        dlg.jump_requested.connect(self._jump_to_watch_cell)
        app_inst = QApplication.instance()
        if app_inst is not None:
            dlg.installEventFilter(self)
        self._attach_dialog("_watch_window_dialog", dlg)
        dlg.destroyed.connect(self._on_watch_window_destroyed)
        self.ribbon.sync_page_and_protection_state()
        return dlg

    def _jump_to_watch_cell(self, sheet: str, row: int, col: int) -> None:
        if sheet.lower() != self.bridge.active_sheet().lower():
            self.bridge.set_active_sheet(sheet)
        self.grid_canvas.jump_to_a1(coord_to_a1(row, col))
        self.grid_canvas.setFocus()

    def _all_open_excel_windows(self, *, active_workbook_only: bool = False) -> list[ExcelMainWindow]:
        if active_workbook_only:
            return self._alive_window_group() or [self]
        seen: list[ExcelMainWindow] = list(self._alive_window_group())
        for w in QApplication.topLevelWidgets():
            if isinstance(w, ExcelMainWindow) and w not in seen:
                seen.append(w)
        return seen or [self]

    def open_new_window(self) -> ExcelMainWindow:
        self._dismiss_inline_editor()
        self._alive_window_group()
        win = ExcelMainWindow(
            spec=self.spec,
            parent=None,
            user_data_dir=self._user_data_dir,
            runtime_paths=self._runtime_paths,
            bridge=self.bridge,
            window_group=self._window_group,
        )
        win._lan_read_only_path = self._lan_read_only_path
        win._lan_read_only_mtime = self._lan_read_only_mtime
        win._lan_read_only_host_name = self._lan_read_only_host_name
        win._lan_failover_ready = self._lan_failover_ready
        win._lan_reload_available = self._lan_reload_available
        if self._collab_controller is not None:
            win._attach_shared_collab_controller(self._collab_controller)
        else:
            win._refresh_lan_ui()
        if win._lan_read_only_path and win.bridge.is_read_only:
            win._lan_watch_timer.start()
        g = self.geometry()
        win.setGeometry(g.x() + 28, g.y() + 28, g.width(), g.height())
        if self.isVisible():
            win.show()
        self._sync_group_titles()
        self.status_bar.set_notice(f"Opened {win.windowTitle()}")
        return win

    def arrange_windows(self, mode: str = "tiled", *, active_workbook_only: bool = False) -> None:
        wins = [w for w in self._all_open_excel_windows(active_workbook_only=active_workbook_only)]
        if not wins:
            return
        screen = QGuiApplication.primaryScreen()
        avail = screen.availableGeometry() if screen is not None else QRect(0, 0, 1280, 800)
        gx, gy, gw, gh = avail.x(), avail.y(), max(320, avail.width()), max(240, avail.height())
        n = len(wins)
        key = mode.strip().lower()
        if key == "horizontal":
            h_each = max(120, gh // n)
            for idx, w in enumerate(wins):
                w.setGeometry(gx, gy + idx * h_each, gw, h_each if idx + 1 < n else (gh - idx * h_each))
        elif key == "vertical":
            w_each = max(200, gw // n)
            for idx, w in enumerate(wins):
                w.setGeometry(gx + idx * w_each, gy, w_each if idx + 1 < n else (gw - idx * w_each), gh)
        elif key == "cascade":
            cw = max(360, int(gw * 0.72))
            ch = max(260, int(gh * 0.72))
            for idx, w in enumerate(wins):
                off = (idx * 28) % max(28, min(gw - cw, gh - ch, 280) + 1)
                w.setGeometry(gx + off, gy + off, cw, ch)
        else:
            cols = max(1, math.ceil(math.sqrt(n)))
            rows = max(1, math.ceil(n / cols))
            cw = max(200, gw // cols)
            ch = max(140, gh // rows)
            for idx, w in enumerate(wins):
                r_i, c_i = divmod(idx, cols)
                w.setGeometry(gx + c_i * cw, gy + r_i * ch, cw, ch)
        self.status_bar.set_notice(f"Arranged {n} window(s): {key.title()}")

    def open_arrange_windows_dialog(self) -> ArrangeWindowsDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_arrange_windows_dialog")
        dlg = _dialogs().ArrangeWindowsDialog(parent=self)
        dlg.accepted.connect(
            lambda: self.arrange_windows(
                dlg.selected_mode(), active_workbook_only=dlg.active_workbook_only()
            )
        )
        return self._attach_dialog("_arrange_windows_dialog", dlg)

    def _build_switch_windows_menu(self, menu: QMenu) -> None:
        wins = self._all_open_excel_windows(active_workbook_only=False)
        for idx, w in enumerate(wins, start=1):
            title = w.windowTitle().replace(" - HMS-ECELL", "")
            act = menu.addAction(f"&{idx} {title}")
            act.setCheckable(True)
            act.setChecked(w is self)
            act.triggered.connect(lambda _c=False, target=w: (target.show(), target.raise_(), target.activateWindow()))

    def _cmd_switch_windows(self) -> None:
        wins = self._all_open_excel_windows(active_workbook_only=False)
        if len(wins) > 1:
            nxt = wins[(wins.index(self) + 1) % len(wins)] if self in wins else wins[0]
            nxt.show()
            nxt.raise_()
            nxt.activateWindow()
        else:
            btn = self.ribbon.command_button("view.switch_windows")
            if btn is not None and btn.menu() is not None:
                btn.showMenu()

    def _split_quadrant_order(self) -> list[str]:
        sr, sc = self.bridge.get_split_panes()
        if sr > 0 and sc > 0:
            return ["topLeft", "topRight", "bottomLeft", "bottomRight"]
        if sr > 0:
            return ["topLeft", "bottomLeft"]
        if sc > 0:
            return ["topLeft", "topRight"]
        return []

    def cycle_pane_focus(self, *, reverse: bool = False) -> str:
        """Cycle focus across Split quadrants, Watch Window, Sheet Tabs, Ribbon, and Formula Bar (`F6`/`Shift+F6`)."""
        quads = self._split_quadrant_order()
        fw = QApplication.focusWidget()
        watch_open = (
            self._watch_window_dialog is not None
            and not self._watch_window_dialog.isHidden()
        )
        in_watch = watch_open and (
            fw is self._watch_window_dialog
            or (fw is not None and self._watch_window_dialog.isAncestorOf(fw))
        )
        in_tabs = fw is not None and (fw is self.sheet_tabs or self.sheet_tabs.isAncestorOf(fw))
        in_ribbon = fw is not None and (fw is self.ribbon or self.ribbon.isAncestorOf(fw))
        in_fbar = fw is not None and (fw is self.formula_bar or self.formula_bar.isAncestorOf(fw))
        in_grid = fw is self.grid_canvas or (fw is not None and self.grid_canvas.isAncestorOf(fw))

        panes: list[str] = ["grid"]
        if watch_open:
            panes.append("watch")
        if not self.sheet_tabs.isHidden():
            panes.append("sheet_tabs")
        if not self.ribbon.isHidden():
            panes.append("ribbon")
        if not self.formula_bar.isHidden():
            panes.append("formula_bar")

        if in_watch:
            cur_pane = "watch"
        elif in_tabs:
            cur_pane = "sheet_tabs"
        elif in_ribbon:
            cur_pane = "ribbon"
        elif in_fbar:
            cur_pane = "formula_bar"
        elif in_grid:
            cur_pane = "grid"
        else:
            last = getattr(self, "_last_f6_pane", "grid")
            cur_pane = last if last in panes else "grid"

        if cur_pane == "grid" and len(quads) > 1:
            cur_q = self.grid_canvas.active_pane()
            if cur_q in quads:
                q_idx = quads.index(cur_q)
                if not reverse and q_idx + 1 < len(quads):
                    nxt_q = quads[q_idx + 1]
                    self.grid_canvas.set_active_pane(nxt_q)
                    self.raise_()
                    self.activateWindow()
                    self.grid_canvas.setFocus()
                    self._last_f6_pane = "grid"
                    return f"grid:{nxt_q}"
                if reverse and q_idx > 0:
                    prv_q = quads[q_idx - 1]
                    self.grid_canvas.set_active_pane(prv_q)
                    self.raise_()
                    self.activateWindow()
                    self.grid_canvas.setFocus()
                    self._last_f6_pane = "grid"
                    return f"grid:{prv_q}"

        idx = panes.index(cur_pane) if cur_pane in panes else 0
        nxt_pane = panes[(idx + (-1 if reverse else 1)) % len(panes)]
        self._last_f6_pane = nxt_pane
        if nxt_pane == "watch" and self._watch_window_dialog is not None:
            self._watch_window_dialog.raise_()
            self._watch_window_dialog.activateWindow()
            self._watch_window_dialog.table.setFocus(Qt.FocusReason.TabFocusReason)
        elif nxt_pane == "sheet_tabs":
            self.raise_()
            self.activateWindow()
            if self.sheet_tabs.focusPolicy() == Qt.FocusPolicy.NoFocus:
                self.sheet_tabs.setFocusPolicy(Qt.FocusPolicy.TabFocus)
            self.sheet_tabs.setFocus(Qt.FocusReason.TabFocusReason)
        elif nxt_pane == "ribbon":
            self.raise_()
            self.activateWindow()
            tab_btns = getattr(self.ribbon, "_tab_buttons", [])
            if tab_btns:
                if tab_btns[0].focusPolicy() == Qt.FocusPolicy.NoFocus:
                    for tb in tab_btns:
                        tb.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
                active_tb = next((tb for tb in tab_btns if tb.isChecked() and not tb.isHidden()), tab_btns[0])
                active_tb.setFocus(Qt.FocusReason.TabFocusReason)
            else:
                self.ribbon.setFocus(Qt.FocusReason.TabFocusReason)
        elif nxt_pane == "formula_bar":
            self.raise_()
            self.activateWindow()
            self.formula_bar.fx_input.setFocus(Qt.FocusReason.TabFocusReason)
        else:
            self.raise_()
            self.activateWindow()
            if len(quads) > 1:
                self.grid_canvas.set_active_pane(quads[-1] if reverse else quads[0])
            self.grid_canvas.setFocus(Qt.FocusReason.TabFocusReason)
        return nxt_pane

    # ---- Page Setup, Print Preview, Vector PDF, and Protection ----

    def _attach_dialog(
        self, attr: str, dlg: Any, *, delete_on_close: bool = True
    ) -> Any:
        if delete_on_close:
            dlg.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        dlg.destroyed.connect(
            lambda _obj=None, a=attr, d=dlg: (
                setattr(self, a, None) if getattr(self, a, None) is d else None
            )
        )
        setattr(self, attr, dlg)
        self._present_dialog(dlg)
        return dlg

    def open_zoom_dialog(self) -> ZoomDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_zoom_dialog")
        dlg = ZoomDialog(self.status_bar.zoom_percent(), parent=self, lang=self._lang)
        dlg.accepted.connect(lambda: self.status_bar.set_zoom_percent(dlg.selected_percent()))
        return self._attach_dialog("_zoom_dialog", dlg)

    def open_page_setup_dialog(self, initial_tab: str = "page") -> PageSetupDialog | None:
        self._dismiss_inline_editor()
        self._close_stale_widget("_page_setup_dialog")
        dlg = _dialogs().PageSetupDialog(self.bridge, parent=self, lang=self._lang)
        tab_map = {"page": 0, "margins": 1, "header": 2, "sheet": 3}
        dlg.tabs.setCurrentIndex(tab_map.get(initial_tab.lower(), 0))
        dlg.print_preview_requested.connect(self.open_print_preview_dialog)
        dlg.print_requested.connect(lambda: self.open_backstage("Print"))
        dlg.accepted.connect(lambda: self.status_bar.set_notice("Updated page setup"))
        return self._attach_dialog("_page_setup_dialog", dlg)

    def open_print_preview_dialog(self) -> PrintPreviewDialog:
        self._dismiss_inline_editor()
        self._close_stale_widget("_print_preview_dialog")
        dlg = _dialogs().PrintPreviewDialog(self.bridge, parent=self, lang=self._lang)
        return self._attach_dialog("_print_preview_dialog", dlg)

    def export_pdf_file(self, path: str | Path, *, all_sheets: bool = False) -> int:
        from hms_excel.ui.print_engine import export_workbook_pdf

        self._dismiss_inline_editor()
        sheets = (
            (self.bridge.visible_sheet_names() or [self.bridge.active_sheet()])
            if all_sheets
            else [self.bridge.active_sheet()]
        )
        pages = export_workbook_pdf(self.bridge, path, sheets=sheets)
        self.status_bar.set_notice(f"Exported {pages} page(s) to {Path(path).name}")
        return pages

    def export_pdf_dialog(self) -> None:
        default_name = f"{Path(self.bridge.current_file_path or 'Book1').stem}.pdf"
        chosen, _ = QFileDialog.getSaveFileName(
            self,
            localize.say("Export as Vector PDF"),
            default_name,
            "PDF Files (*.pdf)",
        )
        if not chosen:
            return
        if not chosen.lower().endswith(".pdf"):
            chosen = f"{chosen}.pdf"
        self.export_pdf_file(chosen)

    def _set_page_setup_and_notify(self, patch: dict[str, Any], notice: str) -> None:
        try:
            self.bridge.set_page_setup(patch)
            self.ribbon.sync_page_and_protection_state()
            self.status_bar.set_notice(notice)
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    @staticmethod
    def _page_margin_presets() -> tuple[tuple[str, dict[str, float]], ...]:
        from hms_excel.ui.print_engine import PAGE_MARGIN_PRESETS

        return PAGE_MARGIN_PRESETS

    def _cmd_layout_margins(self) -> None:
        ps = self.bridge.get_page_setup()
        cur_left = float(ps["margins"]["left"])
        presets = self._page_margin_presets()
        idx = 0
        for i, (_name, vals) in enumerate(presets):
            if abs(cur_left - vals["left"]) < 0.05:
                idx = (i + 1) % len(presets)
                break
        name, next_vals = presets[idx]
        self._set_page_setup_and_notify({"margins": next_vals}, f"Page margins: {name}")

    def _cmd_layout_orientation(self) -> None:
        cur = self.bridge.get_page_setup().get("orientation", "portrait")
        nxt = "landscape" if cur == "portrait" else "portrait"
        self._set_page_setup_and_notify({"orientation": nxt}, f"Page orientation: {nxt.title()}")

    def _cmd_layout_size(self) -> None:
        order = ["letter", "a4", "legal", "a3", "tabloid"]
        cur = str(self.bridge.get_page_setup().get("paper_size", "letter")).lower()
        nxt = order[(order.index(cur) + 1) % len(order)] if cur in order else "a4"
        self._set_page_setup_and_notify({"paper_size": nxt}, f"Paper size: {nxt.upper()}")

    def _cmd_layout_print_area(self, *, add: bool = False) -> None:
        """Print what is selected, with ``add`` besides the areas that are printed already."""
        areas = list(self.bridge.get_print_area()) if add else []
        areas += [tuple(sel) for sel in self.bridge.selection_ranges() if tuple(sel) not in areas]
        a1 = ", ".join(
            coord_to_a1(r0, c0) if (r0, c0) == (r1, c1) else f"{coord_to_a1(r0, c0)}:{coord_to_a1(r1, c1)}"
            for r0, c0, r1, c1 in areas
        )
        try:
            self.bridge.set_print_area(areas)
            self.status_bar.set_notice(f"Print Area set to {a1}")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_clear_print_area(self) -> None:
        try:
            self.bridge.set_print_area(None)
            self.grid_canvas.update()
            self.status_bar.set_notice("Print Area cleared")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_set_page_break_enabled(self, enabled: bool) -> None:
        r, c = self.bridge.active_cell()
        changed = False
        try:
            with self.bridge.undo_group("Page Breaks"):
                if r >= 1:
                    self.bridge.set_manual_page_break("row", r, enabled=enabled)
                    changed = True
                if c >= 1:
                    self.bridge.set_manual_page_break("col", c, enabled=enabled)
                    changed = True
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))
            return
        if not changed:
            self.status_bar.set_notice("Move active cell below row 1 or right of column A to edit page breaks")
            return
        self.grid_canvas.update()
        verb = "Inserted" if enabled else "Removed"
        self.status_bar.set_notice(f"{verb} page break at {coord_to_a1(r, c)}")

    def _cmd_reset_all_page_breaks(self) -> None:
        breaks = self.bridge.get_page_breaks()
        try:
            with self.bridge.undo_group("Reset Page Breaks"):
                for rr in list(breaks["manual_rows"]):
                    self.bridge.set_manual_page_break("row", int(rr), enabled=False)
                for cc in list(breaks["manual_cols"]):
                    self.bridge.set_manual_page_break("col", int(cc), enabled=False)
            self.grid_canvas.update()
            self.status_bar.set_notice("Reset all manual page breaks")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_layout_breaks(self) -> None:
        r, c = self.bridge.active_cell()
        breaks = self.bridge.get_page_breaks()
        changed = False
        try:
            if r >= 1:
                enabled = r not in breaks["manual_rows"]
                self.bridge.set_manual_page_break("row", r, enabled=enabled)
                changed = True
            if c >= 1:
                enabled = c not in breaks["manual_cols"]
                self.bridge.set_manual_page_break("col", c, enabled=enabled)
                changed = True
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))
            return
        if not changed:
            self.status_bar.set_notice("Move active cell below row 1 or right of column A to insert a page break")
            return
        self.grid_canvas.update()
        self.status_bar.set_notice(f"Toggled page break at {coord_to_a1(r, c)}")

    def _apply_scale_fit_width(self, pages: int) -> None:
        ps = self.bridge.get_page_setup()
        h = int(ps.get("fit_to_height", 0)) if ps.get("fit_to_page") else 0
        if pages == 0 and h == 0:
            self._set_page_setup_and_notify({"fit_to_page": False, "fit_to_width": 0}, "Fit Width: Automatic")
        else:
            self._set_page_setup_and_notify(
                {"fit_to_page": True, "fit_to_width": int(pages), "fit_to_height": h},
                "Fit Width: Automatic" if pages == 0 else f"Fit Width: {pages} page(s)",
            )

    def _apply_scale_fit_height(self, pages: int) -> None:
        ps = self.bridge.get_page_setup()
        w = int(ps.get("fit_to_width", 0)) if ps.get("fit_to_page") else 0
        if pages == 0 and w == 0:
            self._set_page_setup_and_notify({"fit_to_page": False, "fit_to_height": 0}, "Fit Height: Automatic")
        else:
            self._set_page_setup_and_notify(
                {"fit_to_page": True, "fit_to_width": w, "fit_to_height": int(pages)},
                "Fit Height: Automatic" if pages == 0 else f"Fit Height: {pages} page(s)",
            )

    def _cmd_layout_scale_width(self) -> None:
        ps = self.bridge.get_page_setup()
        cur = int(ps.get("fit_to_width", 0)) if ps.get("fit_to_page") else 0
        self._apply_scale_fit_width(1 if cur == 0 else 0)

    def _cmd_layout_scale_height(self) -> None:
        ps = self.bridge.get_page_setup()
        cur = int(ps.get("fit_to_height", 0)) if ps.get("fit_to_page") else 0
        self._apply_scale_fit_height(1 if cur == 0 else 0)

    def _cmd_layout_scale_pct(self) -> None:
        order = (100, 90, 80, 75, 70, 50)
        ps = self.bridge.get_page_setup()
        cur = int(ps.get("scale", 100)) if not ps.get("fit_to_page") else 100
        nxt = order[(order.index(cur) + 1) % len(order)] if cur in order else 100
        self._set_page_setup_and_notify({"fit_to_page": False, "scale": nxt}, f"Print scale: {nxt}%")

    def _cmd_toggle_print_gridlines(self) -> None:
        ps = self.bridge.get_page_setup()
        nxt = not bool(ps["options"].get("gridlines", False))
        self._set_page_setup_and_notify(
            {"options": {"gridlines": nxt}},
            "Print Gridlines enabled" if nxt else "Print Gridlines disabled",
        )

    def _cmd_toggle_print_headings(self) -> None:
        ps = self.bridge.get_page_setup()
        nxt = not bool(ps["options"].get("headings", False))
        self._set_page_setup_and_notify(
            {"options": {"headings": nxt}},
            "Print Headings enabled" if nxt else "Print Headings disabled",
        )

    def open_protect_sheet_dialog(self) -> None:
        self._dismiss_inline_editor()
        status = self.bridge.get_protection_status()
        if status.get("sheet_protected") or status.get("sheet_protection_active"):
            pw: str | None = None
            if status.get("has_sheet_password"):
                pw = self._prompt_password(
                    "Unprotect Sheet",
                    f"Enter password to unprotect '{self.bridge.active_sheet()}':",
                )
                if pw is None:
                    return
            try:
                self.bridge.unprotect_sheet(password=pw)
                self.status_bar.set_notice(f"Unprotected sheet '{self.bridge.active_sheet()}'")
            except ValueError as exc:
                self.status_bar.set_notice(f"Unprotect Sheet failed: {exc}")
            return
        self._close_stale_widget("_protect_sheet_dialog")
        dlg = _dialogs().ProtectSheetDialog(self.bridge, parent=self)
        dlg.accepted.connect(
            lambda: self.status_bar.set_notice(f"Protected sheet '{self.bridge.active_sheet()}'")
        )
        self._attach_dialog("_protect_sheet_dialog", dlg)

    def open_protect_workbook_dialog(self) -> None:
        self._dismiss_inline_editor()
        status = self.bridge.get_protection_status()
        wb_p = status.get("workbook_protection") or {}
        if status.get("workbook_protected"):
            pw: str | None = None
            if wb_p.get("has_password"):
                pw = self._prompt_password(
                    "Unprotect Workbook",
                    "Enter password to unprotect workbook structure:",
                )
                if pw is None:
                    return
            try:
                self.bridge.unprotect_workbook(password=pw)
                self.status_bar.set_notice("Workbook structure unprotected")
            except ValueError as exc:
                self.status_bar.set_notice(f"Unprotect Workbook failed: {exc}")
            return
        self._close_stale_widget("_protect_workbook_dialog")
        dlg = _dialogs().ProtectWorkbookDialog(self.bridge, parent=self)
        dlg.accepted.connect(lambda: self.status_bar.set_notice("Workbook structure protected"))
        self._attach_dialog("_protect_workbook_dialog", dlg)

    def open_encrypt_workbook_dialog(self) -> None:
        self._dismiss_inline_editor()
        self._close_stale_widget("_encrypt_workbook_dialog")
        dlg = _dialogs().EncryptWorkbookDialog(self.bridge, parent=self)
        dlg.accepted.connect(
            lambda: self.status_bar.set_notice(
                "Workbook encryption password set (AES-256 on save)"
                if self.bridge.has_encryption_password
                else "Workbook encryption removed"
            )
        )
        self._attach_dialog("_encrypt_workbook_dialog", dlg)

    def open_allow_edit_ranges_dialog(self) -> None:
        self._dismiss_inline_editor()
        self._close_stale_widget("_allow_edit_ranges_dialog")
        dlg = _dialogs().AllowEditRangesDialog(self.bridge, parent=self)
        dlg.accepted.connect(
            lambda: self.status_bar.set_notice(
                f"Saved {len(self.bridge.get_protected_ranges())} editable range rule(s)"
            )
        )
        self._attach_dialog("_allow_edit_ranges_dialog", dlg)

    def _set_formula_bar_visible(self, visible: bool) -> None:
        self.formula_bar.setVisible(visible)
        self._sync_view_toggles()
        self.status_bar.set_notice("Formula Bar shown" if visible else "Formula Bar hidden")

    def _cmd_toggle_gridlines(self) -> None:
        self._set_gridlines_visible(not self.grid_canvas.show_gridlines())

    def _cmd_toggle_formula_bar(self) -> None:
        self._set_formula_bar_visible(not self.formula_bar.isVisible())

    def _cmd_toggle_headings(self) -> None:
        self._set_headings_visible(not self.grid_canvas.show_headings())

    def _cmd_freeze_mode(self, mode: str) -> None:
        self._dismiss_inline_editor()
        r, c = self.bridge.active_cell()
        try:
            if mode == "top_row":
                self.bridge.set_freeze_panes(1, 0)
                self.status_bar.set_notice("Frozen top row")
            elif mode == "first_col":
                self.bridge.set_freeze_panes(0, 1)
                self.status_bar.set_notice("Frozen first column")
            elif mode == "unfreeze":
                self.bridge.set_freeze_panes(0, 0)
                self.status_bar.set_notice("Panes unfrozen")
            else:
                target = (r, c) if (r > 0 or c > 0) else (1, 0)
                self.bridge.set_freeze_panes(*target)
                self.status_bar.set_notice(f"Frozen panes at {coord_to_a1(*target)}")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_freeze_panes(self) -> None:
        self._dismiss_inline_editor()
        r, c = self.bridge.active_cell()
        cur = self.bridge.get_freeze_panes()
        try:
            if cur != (0, 0) and (r, c) == cur:
                self.bridge.set_freeze_panes(0, 0)
                self.status_bar.set_notice("Panes unfrozen")
                return
            if r == 0 and c == 0:
                self.bridge.set_freeze_panes(1, 0)
                self.status_bar.set_notice("Frozen top row")
            else:
                self.bridge.set_freeze_panes(r, c)
                self.status_bar.set_notice(f"Frozen panes at {coord_to_a1(r, c)}")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_unfreeze_panes(self) -> None:
        self._dismiss_inline_editor()
        try:
            self.bridge.set_freeze_panes(0, 0)
            self.status_bar.set_notice("Panes unfrozen")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _cmd_split_panes(self) -> None:
        self._dismiss_inline_editor()
        cur_split = self.bridge.get_split_panes()
        try:
            if cur_split != (0, 0):
                self.bridge.set_split_panes(0, 0)
                self.status_bar.set_notice("Split removed")
            else:
                r, c = self.bridge.active_cell()
                target = (r, c) if (r > 0 or c > 0) else (2, 2)
                self.bridge.set_split_panes(*target)
                self.status_bar.set_notice(f"Window split at {coord_to_a1(*target)}")
            self.ribbon.sync_page_and_protection_state()
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    def _is_numeric_cell(self, row: int, col: int) -> bool:
        val = self.bridge.get_cell_value(row, col)
        return isinstance(val, (int, float)) and not isinstance(val, bool) and math.isfinite(float(val))

    def _cmd_autosum(self) -> None:
        self._cmd_auto_agg("SUM")

    def _cmd_auto_agg(self, func_name: str = "SUM") -> None:
        fn = func_name.strip().upper() or "SUM"
        label = "AutoSum" if fn == "SUM" else f"Auto {fn.title()}"
        self._dismiss_inline_editor()
        r0, c0, r1, c1 = self.grid_canvas.selection_range()

        try:
            if r0 == r1 and c0 == c1:
                r, c = r0, c0
                if not self.bridge.is_cell_editable(r, c):
                    self.status_bar.set_notice(
                        "The cell or chart you're trying to change is on a protected sheet. "
                        "To make a change, unprotect the sheet."
                    )
                    return
                if r > 0 and self._is_numeric_cell(r - 1, c):
                    top = r - 1
                    while top > 0 and self._is_numeric_cell(top - 1, c):
                        top -= 1
                    formula = f"={fn}({coord_to_a1(top, c)}:{coord_to_a1(r - 1, c)})"
                    self.bridge.set_cell_input(r, c, formula)
                    self.grid_canvas.jump_to_a1(coord_to_a1(r, c))
                    self.status_bar.set_notice(f"{label} inserted {formula}")
                    return

                if c > 0 and self._is_numeric_cell(r, c - 1):
                    left = c - 1
                    while left > 0 and self._is_numeric_cell(r, left - 1):
                        left -= 1
                    formula = f"={fn}({coord_to_a1(r, left)}:{coord_to_a1(r, c - 1)})"
                    self.bridge.set_cell_input(r, c, formula)
                    self.grid_canvas.jump_to_a1(coord_to_a1(r, c))
                    self.status_bar.set_notice(f"{label} inserted {formula}")
                    return

                self.grid_canvas.start_inline_edit(f"={fn}(", mode="edit")
                self.status_bar.set_notice(f"{label} ready for range input")
                return

            if c0 == c1:
                if r1 > r0 and self.bridge.get_cell_raw(r1, c0) == "":
                    target_r, end_r = r1, r1 - 1
                elif r1 + 1 < MAX_ROWS:
                    target_r, end_r = r1 + 1, r1
                else:
                    return
                formula = f"={fn}({coord_to_a1(r0, c0)}:{coord_to_a1(end_r, c0)})"
                self.bridge.set_cell_input(target_r, c0, formula)
                self.grid_canvas.jump_to_a1(coord_to_a1(target_r, c0))
                self.status_bar.set_notice(f"{label} inserted {formula}")
                return

            if r0 == r1:
                if c1 > c0 and self.bridge.get_cell_raw(r0, c1) == "":
                    target_c, end_c = c1, c1 - 1
                elif c1 + 1 < MAX_COLS:
                    target_c, end_c = c1 + 1, c1
                else:
                    return
                formula = f"={fn}({coord_to_a1(r0, c0)}:{coord_to_a1(r0, end_c)})"
                self.bridge.set_cell_input(r0, target_c, formula)
                self.grid_canvas.jump_to_a1(coord_to_a1(r0, target_c))
                self.status_bar.set_notice(f"{label} inserted {formula}")
                return

            if r1 + 1 < MAX_ROWS:
                edits = [
                    (r1 + 1, c, f"={fn}({coord_to_a1(r0, c)}:{coord_to_a1(r1, c)})")
                    for c in range(c0, c1 + 1)
                ]
                self.bridge.set_range_inputs(edits)
                self.grid_canvas.jump_to_a1(f"{coord_to_a1(r1 + 1, c0)}:{coord_to_a1(r1 + 1, c1)}")
                self.status_bar.set_notice(f"{label} inserted column formulas")
        except ValueError as exc:
            self.status_bar.set_notice(str(exc))

    # ---- Keyboard shortcut fallback for offscreen/bubbled events ----

    def _focus_ribbon_font_family(self) -> None:
        if self.ribbon.is_collapsed():
            self.ribbon.set_collapsed(False)
        self.ribbon.select_tab("Home")
        self.activateWindow()
        self.ribbon.font_family_combo.setFocus()
        le = self.ribbon.font_family_combo.lineEdit()
        if le is not None:
            le.selectAll()

    def _focus_ribbon_font_size(self) -> None:
        if self.ribbon.is_collapsed():
            self.ribbon.set_collapsed(False)
        self.ribbon.select_tab("Home")
        self.activateWindow()
        self.ribbon.font_size_combo.setFocus()
        le = self.ribbon.font_size_combo.lineEdit()
        if le is not None:
            le.selectAll()

    def _keytips_context_blocked(self) -> bool:
        if self.is_backstage_open() or self.grid_canvas.is_editing():
            return True
        if self._text_input_has_focus() or self.sheet_tabs._rename_edit.hasFocus():
            return True
        fw = QApplication.focusWidget()
        return fw is not None and (
            fw is self.ribbon.font_family_combo.lineEdit()
            or fw is self.ribbon.font_size_combo.lineEdit()
        )

    def eventFilter(self, obj: object, event: QEvent) -> bool:
        if not isinstance(obj, QWidget):
            return super().eventFilter(obj, event)  # type: ignore[arg-type]
        localize.follow_event(obj, event.type())
        win = obj.window()
        in_watch_dlg = self._watch_window_dialog is not None and win is self._watch_window_dialog
        if win is not self and not in_watch_dlg:
            return super().eventFilter(obj, event)  # type: ignore[arg-type]
        if (
            event.type() == QEvent.Type.KeyPress
            and isinstance(event, QKeyEvent)
            and event.key() == Qt.Key.Key_F6
            and not (event.modifiers() & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier | Qt.KeyboardModifier.MetaModifier))
            and not self.is_backstage_open()
        ):
            self.cycle_pane_focus(reverse=bool(event.modifiers() & Qt.KeyboardModifier.ShiftModifier))
            return True
        if in_watch_dlg:
            return super().eventFilter(obj, event)  # type: ignore[arg-type]
        etype = event.type()
        if etype == QEvent.Type.WindowDeactivate:
            self._alt_tap_armed = False
            self._alt_dismiss_on_release = False
            return False
        if etype == QEvent.Type.Shortcut:
            self._alt_tap_armed = False
            self._alt_dismiss_on_release = False
            return False
        if etype == QEvent.Type.ShortcutOverride and isinstance(event, QKeyEvent):
            if event.key() not in (Qt.Key.Key_Alt, Qt.Key.Key_AltGr):
                self._alt_tap_armed = False
                self._alt_dismiss_on_release = False
            return False
        if etype == QEvent.Type.MouseButtonPress:
            self._alt_tap_armed = False
            self._alt_dismiss_on_release = False
            if self.ribbon.keytips_visible():
                self.ribbon.set_keytips_visible(False)
            return False
        if self.is_backstage_open():
            self._alt_tap_armed = False
            self._alt_dismiss_on_release = False
            if self.ribbon.keytips_visible():
                self.ribbon.set_keytips_visible(False)
            return False
        if etype == QEvent.Type.KeyPress and isinstance(event, QKeyEvent):
            if event.isAutoRepeat():
                return False
            key = event.key()
            mods = event.modifiers()
            ctrl_or_meta = bool(mods & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.MetaModifier))
            shift = bool(mods & Qt.KeyboardModifier.ShiftModifier)
            alt = bool(mods & Qt.KeyboardModifier.AltModifier)
            if self.ribbon.keytips_visible():
                if self._keytips_context_blocked():
                    self._alt_tap_armed = False
                    self._alt_dismiss_on_release = False
                    self.ribbon.set_keytips_visible(False)
                    return False
                if key == Qt.Key.Key_Escape:
                    self._alt_tap_armed = False
                    self._alt_dismiss_on_release = False
                    self.ribbon.set_keytips_visible(False)
                    return True
                if key in (Qt.Key.Key_Alt, Qt.Key.Key_AltGr) and not ctrl_or_meta and not shift:
                    self._alt_dismiss_on_release = True
                    return True
                if key == Qt.Key.Key_F10 and not ctrl_or_meta and not shift and not alt:
                    self._alt_tap_armed = False
                    self.ribbon.set_keytips_visible(False)
                    return True
                if not ctrl_or_meta and not alt:
                    txt = event.text().strip().upper()
                    if not txt and Qt.Key.Key_A <= key <= Qt.Key.Key_Z:
                        txt = chr(key)
                    if txt and self.ribbon.activate_keytip(txt):
                        self._alt_tap_armed = False
                        return True
            else:
                if (
                    key in (Qt.Key.Key_Alt, Qt.Key.Key_AltGr)
                    and not ctrl_or_meta
                    and not shift
                    and not self._keytips_context_blocked()
                ):
                    self._alt_tap_armed = True
                    return False
                if (
                    key == Qt.Key.Key_F10
                    and not ctrl_or_meta
                    and not shift
                    and not alt
                    and not self._keytips_context_blocked()
                ):
                    self._alt_tap_armed = False
                    self.ribbon.toggle_keytips()
                    return True
                self._alt_tap_armed = False
        elif etype == QEvent.Type.KeyRelease and isinstance(event, QKeyEvent):
            if event.key() in (Qt.Key.Key_Alt, Qt.Key.Key_AltGr):
                if self._alt_dismiss_on_release:
                    self._alt_dismiss_on_release = False
                    self.ribbon.set_keytips_visible(False)
                    return True
                if self._alt_tap_armed:
                    self._alt_tap_armed = False
                    if not self._keytips_context_blocked():
                        self.ribbon.toggle_keytips()
                    return True
        return super().eventFilter(obj, event)  # type: ignore[arg-type]

    def keyPressEvent(self, event: QKeyEvent) -> None:
        key = event.key()
        mods = event.modifiers()
        ctrl = bool(mods & Qt.KeyboardModifier.ControlModifier)
        alt = bool(mods & Qt.KeyboardModifier.AltModifier)
        shift = bool(mods & Qt.KeyboardModifier.ShiftModifier)

        if self.is_backstage_open():
            if key == Qt.Key.Key_Escape:
                self.close_backstage()
                event.accept()
                return
            super().keyPressEvent(event)
            return

        if key == Qt.Key.Key_F1 and not ctrl and not alt and not shift:
            self.open_help_dialog("topics")
            event.accept()
            return
        if key == Qt.Key.Key_F12 and not ctrl and not alt:
            self.save_file_as_dialog()
            event.accept()
            return
        if key == Qt.Key.Key_F9 and not ctrl and not alt and not shift:
            self._cmd_recalculate()
            event.accept()
            return
        if key == Qt.Key.Key_F9 and shift and not ctrl and not alt:
            self._cmd_recalculate_sheet()
            event.accept()
            return
        if key == Qt.Key.Key_F9 and ctrl and alt and not shift:
            self._cmd_recalculate_all()
            event.accept()
            return
        if alt and not ctrl and not shift and key == Qt.Key.Key_Semicolon:
            if not self.grid_canvas.is_editing() and not self._text_input_has_focus():
                self.grid_canvas.select_visible_cells()
                event.accept()
                return
        if ctrl and not alt and ((shift and key == Qt.Key.Key_8) or key == Qt.Key.Key_Asterisk):
            if not self.grid_canvas.is_editing() and not self._text_input_has_focus():
                self.grid_canvas.select_current_region()
                event.accept()
                return
        if key == Qt.Key.Key_F5 and not ctrl and not alt:
            self.open_goto_special_dialog()
            event.accept()
            return
        if alt and not ctrl and key == Qt.Key.Key_Equal:
            self._cmd_autosum()
            event.accept()
            return
        if shift and not ctrl and not alt and key == Qt.Key.Key_F3:
            self.open_insert_function_dialog()
            event.accept()
            return
        if (shift and not ctrl and not alt and key == Qt.Key.Key_F10) or key == Qt.Key.Key_Menu:
            if not self.grid_canvas.is_editing() and not self._text_input_has_focus():
                self.grid_canvas.open_context_menu_at_active_cell()
                event.accept()
                return
        if shift and not ctrl and not alt and key == Qt.Key.Key_F11:
            if not self.grid_canvas.is_editing() and not self._text_input_has_focus():
                self.sheet_tabs.add_sheet()
                event.accept()
                return
        if alt and not ctrl and not shift and key == Qt.Key.Key_F8:
            self.open_automation_console_dialog()
            event.accept()
            return
        if alt and not ctrl and not shift and key == Qt.Key.Key_F11:
            self.open_vba_inspector_dialog()
            event.accept()
            return
        if ctrl and shift and not alt and key == Qt.Key.Key_S:
            self.save_file_as_dialog()
            event.accept()
            return
        if ctrl and shift and not alt and key == Qt.Key.Key_U:
            self.formula_bar.toggle_expanded()
            event.accept()
            return
        if ctrl and shift and not alt and key == Qt.Key.Key_L:
            self._cmd_toggle_filter()
            event.accept()
            return
        if ctrl and not alt and key in (Qt.Key.Key_QuoteLeft, Qt.Key.Key_AsciiTilde):
            self._cmd_toggle_show_formulas()
            event.accept()
            return
        if ctrl and alt and not shift and key == Qt.Key.Key_V:
            self.open_paste_special_dialog()
            event.accept()
            return
        if ctrl and alt and not shift and key == Qt.Key.Key_F5:
            self._cmd_refresh_all_data()
            event.accept()
            return
        if ctrl and shift and not alt:
            if key in (Qt.Key.Key_Semicolon, Qt.Key.Key_Colon):
                self._cmd_insert_current_time()
                event.accept()
                return
            if key in (Qt.Key.Key_Exclam, Qt.Key.Key_1):
                self._apply_num_format("#,##0.00")
                event.accept()
                return
            if key in (Qt.Key.Key_Dollar, Qt.Key.Key_4):
                self._apply_num_format("$#,##0.00")
                event.accept()
                return
            if key in (Qt.Key.Key_Percent, Qt.Key.Key_5):
                self._apply_num_format("0.00%")
                event.accept()
                return
            if key in (Qt.Key.Key_ParenLeft, Qt.Key.Key_9):
                self._cmd_set_rows_hidden(False)
                event.accept()
                return
            if key in (Qt.Key.Key_ParenRight, Qt.Key.Key_0):
                self._cmd_set_cols_hidden(False)
                event.accept()
                return
            if key in (Qt.Key.Key_Plus, Qt.Key.Key_Equal):
                self._cmd_insert_shortcut()
                event.accept()
                return
            if key in (Qt.Key.Key_Apostrophe, Qt.Key.Key_QuoteDbl):
                if not (self.formula_bar.fx_input.hasFocus() or self.formula_bar.name_box.hasFocus()):
                    self._cmd_ditto(formula=False)
                    event.accept()
                    return
        if ctrl and not alt and not shift:
            if key == Qt.Key.Key_Y:
                if not self.grid_canvas.is_editing() and not self._text_input_has_focus():
                    self._cmd_redo()
                    event.accept()
                    return
            if key == Qt.Key.Key_Apostrophe:
                if not (self.formula_bar.fx_input.hasFocus() or self.formula_bar.name_box.hasFocus()):
                    self._cmd_ditto(formula=True)
                    event.accept()
                    return
            if key == Qt.Key.Key_QuoteDbl:
                if not (self.formula_bar.fx_input.hasFocus() or self.formula_bar.name_box.hasFocus()):
                    self._cmd_ditto(formula=False)
                    event.accept()
                    return
            if key == Qt.Key.Key_K:
                self.open_hyperlink_dialog()
                event.accept()
                return
            if key == Qt.Key.Key_Semicolon:
                self._cmd_insert_current_date()
                event.accept()
                return
            if key == Qt.Key.Key_F1:
                self.ribbon.set_collapsed(not self.ribbon.is_collapsed())
                event.accept()
                return
            if key in (Qt.Key.Key_PageUp, Qt.Key.Key_PageDown):
                self.sheet_tabs.switch_sheet_by_delta(-1 if key == Qt.Key.Key_PageUp else 1)
                event.accept()
                return
            if key == Qt.Key.Key_9:
                self._cmd_set_rows_hidden(True)
                event.accept()
                return
            if key == Qt.Key.Key_0:
                self._cmd_set_cols_hidden(True)
                event.accept()
                return
            if key == Qt.Key.Key_Minus:
                self._cmd_delete_shortcut()
                event.accept()
                return
            if key in (Qt.Key.Key_T, Qt.Key.Key_L):
                self.open_create_table_dialog()
                event.accept()
                return
            if key == Qt.Key.Key_E:
                self._cmd_flash_fill()
                event.accept()
                return
            if key == Qt.Key.Key_F3:
                self.open_name_manager_dialog()
                event.accept()
                return
            if key == Qt.Key.Key_N:
                self.new_workbook()
                event.accept()
                return
            if key == Qt.Key.Key_O:
                self.open_file_dialog()
                event.accept()
                return
            if key == Qt.Key.Key_S:
                self._cmd_save()
                event.accept()
                return
            if key == Qt.Key.Key_1:
                self.open_format_cells_dialog("number")
                event.accept()
                return
            if key == Qt.Key.Key_F:
                self.open_find_replace_dialog("find")
                event.accept()
                return
            if key == Qt.Key.Key_H:
                self.open_find_replace_dialog("replace")
                event.accept()
                return
            if key == Qt.Key.Key_G:
                self.open_goto_special_dialog()
                event.accept()
                return
            if key == Qt.Key.Key_B:
                self._cmd_toggle_bold()
                event.accept()
                return
            if key == Qt.Key.Key_I:
                self._cmd_toggle_italic()
                event.accept()
                return
            if key == Qt.Key.Key_U:
                self._cmd_toggle_underline()
                event.accept()
                return
            if key == Qt.Key.Key_5:
                self._cmd_toggle_strikethrough()
                event.accept()
                return

        super().keyPressEvent(event)
