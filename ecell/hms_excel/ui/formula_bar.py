"""Excel Name Box + expandable multiline Formula Bar with function autocomplete."""

from __future__ import annotations

from collections.abc import Callable
from typing import TYPE_CHECKING

from PySide6.QtCore import QEvent, QPoint, QPointF, QRect, QSignalBlocker, QSize, QStringListModel, Qt, Signal
from PySide6.QtGui import (
    QColor,
    QFocusEvent,
    QFont,
    QIcon,
    QKeyEvent,
    QMouseEvent,
    QPainter,
    QPen,
    QPixmap,
    QPolygonF,
    QTextCursor,
)
from PySide6.QtWidgets import (
    QApplication,
    QCompleter,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMenu,
    QPlainTextEdit,
    QSizePolicy,
    QToolButton,
    QWidget,
)

from hms_excel.bridge import (
    WorkbookBridge,
    coord_to_a1,
    coord_to_r1c1,
    is_valid_defined_name,
    parse_a1_or_range,
)
from hms_excel.i18n import get_language, normalize_language, t
from hms_excel.ui.formula_editing import (
    MODERN_FORMULA_FUNCTIONS,
    FormulaScreenTip,
    close_popup_menu,
    collect_paste_name_items,
    cycle_a1_reference_at_cursor,
    extract_function_prefix,
    is_formula_point_position,
    load_default_function_names,
    without_array_braces,
    open_paste_name_menu,
)
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    EXCEL_GREEN,
    FORMULA_BAR_BG,
    FORMULA_BAR_BORDER,
    HEADER_BG_COLOR,
    SUBTLE_TEXT_COLOR,
    ThemePalette,
    UI_FONT_FAMILY,
    UI_FONT_PT,
    get_palette,
)

if TYPE_CHECKING:
    from hms_excel.ui.grid_canvas import GridCanvas

_SINGLE_LINE_HEIGHT = 24
_MULTI_LINE_HEIGHT = 72
_load_default_function_names = load_default_function_names


class NameBoxEdit(QLineEdit):
    """Address box that selects all on focus and reverts on Escape."""

    cancel_requested = Signal()

    def focusInEvent(self, event) -> None:  # type: ignore[override]
        super().focusInEvent(event)
        self.selectAll()

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.key() == Qt.Key.Key_Escape:
            self.cancel_requested.emit()
            event.accept()
            return
        super().keyPressEvent(event)


def _make_fb_icon(kind: str) -> QIcon:
    """Draw vector icon for formula-bar buttons (avoids slow Windows font fallback)."""
    size = 14
    pm = QPixmap(size, size)
    pm.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pm)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    color = QColor(SUBTLE_TEXT_COLOR)
    painter.setPen(QPen(color, 1.5))
    if kind == "cancel":
        painter.drawLine(QPointF(3.5, 3.5), QPointF(10.5, 10.5))
        painter.drawLine(QPointF(10.5, 3.5), QPointF(3.5, 10.5))
    elif kind == "commit":
        painter.setPen(QPen(QColor(EXCEL_GREEN), 1.6))
        painter.drawPolyline(
            QPolygonF([QPointF(2.5, 7.2), QPointF(5.6, 10.4), QPointF(11.5, 3.6)])
        )
    elif kind == "up":
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(color)
        painter.drawPolygon(
            QPolygonF([QPointF(3.0, 9.5), QPointF(11.0, 9.5), QPointF(7.0, 4.5)])
        )
    else:
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(color)
        painter.drawPolygon(
            QPolygonF([QPointF(3.0, 4.5), QPointF(11.0, 4.5), QPointF(7.0, 9.5)])
        )
    painter.end()
    return QIcon(pm)


class FormulaTextEdit(QPlainTextEdit):
    """Single/multi-line formula input with Enter-to-commit and QCompleter support."""

    commit_requested = Signal()
    batch_commit_requested = Signal()
    array_commit_requested = Signal()
    cancel_requested = Signal()
    expand_requested = Signal()
    focus_lost = Signal(object)
    focus_gained = Signal()
    paste_name_requested = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._completer: QCompleter | None = None
        self._point_ref_span: tuple[int, int] | None = None
        self._formula_edit_active: bool = False
        self._r1c1_provider: Callable[[], bool] | None = None
        self._anchor_provider: Callable[[], tuple[int, int]] | None = None
        self.setTabChangesFocus(False)
        self.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setFixedHeight(_SINGLE_LINE_HEIGHT)

    def set_completer(self, completer: QCompleter) -> None:
        self._completer = completer

    def focusInEvent(self, event: QFocusEvent) -> None:
        self._formula_edit_active = True
        text = self.toPlainText()
        if (plain := without_array_braces(text)) != text:
            # Excel takes the braces away while an array formula is edited.
            self.setPlainText(plain)
            self.document().setModified(False)
        super().focusInEvent(event)
        self.focus_gained.emit()

    def focusOutEvent(self, event: QFocusEvent) -> None:
        super().focusOutEvent(event)
        self.focus_lost.emit(event.reason())

    def mousePressEvent(self, event: QMouseEvent) -> None:
        self._point_ref_span = None
        super().mousePressEvent(event)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        popup_visible = (
            self._completer is not None and self._completer.popup().isVisible()
        )
        key = event.key()
        mods = event.modifiers()

        if popup_visible and key in (
            Qt.Key.Key_Return,
            Qt.Key.Key_Enter,
            Qt.Key.Key_Tab,
        ):
            event.ignore()
            return

        if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            if (mods & Qt.KeyboardModifier.AltModifier) and not (
                mods & Qt.KeyboardModifier.ControlModifier
            ):
                self.expand_requested.emit()
                self.insertPlainText("\n")
            elif (mods & Qt.KeyboardModifier.ControlModifier) and not (
                mods & Qt.KeyboardModifier.AltModifier
            ):
                if mods & Qt.KeyboardModifier.ShiftModifier:
                    self.array_commit_requested.emit()
                else:
                    self.batch_commit_requested.emit()
            else:
                self.commit_requested.emit()
            event.accept()
            return

        if key == Qt.Key.Key_F3 and not (
            mods & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier | Qt.KeyboardModifier.AltModifier)
        ):
            if self.toPlainText().startswith("="):
                self.paste_name_requested.emit()
                event.accept()
                return

        if key == Qt.Key.Key_F4 and not (mods & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier)):
            self._point_ref_span = None
            cur = self.textCursor()
            is_r1c1 = self._r1c1_provider() if self._r1c1_provider is not None else False
            anc = self._anchor_provider() if self._anchor_provider is not None else (0, 0)
            res = cycle_a1_reference_at_cursor(
                self.toPlainText(), cur.position(), r1c1=is_r1c1, anchor=anc
            )
            if res is not None:
                new_text, _s, e = res
                self.setPlainText(new_text)
                self.document().setModified(True)
                next_cur = self.textCursor()
                next_cur.setPosition(min(e, len(new_text)))
                self.setTextCursor(next_cur)
                event.accept()
                return

        if key == Qt.Key.Key_Escape:
            if popup_visible and self._completer is not None:
                self._completer.popup().hide()
            else:
                self.cancel_requested.emit()
            event.accept()
            return

        if key not in (
            Qt.Key.Key_Shift,
            Qt.Key.Key_Control,
            Qt.Key.Key_Alt,
            Qt.Key.Key_Meta,
        ):
            self._point_ref_span = None
            self._formula_edit_active = True
        super().keyPressEvent(event)


class FormulaBar(QWidget):
    """Excel Name Box + ``fx`` controls + expandable Formula Bar with autocomplete."""

    address_submitted = Signal(str)
    formula_committed = Signal(str)
    batch_formula_committed = Signal(str)
    edit_cancelled = Signal()
    insert_function_requested = Signal()

    def __init__(
        self,
        parent: QWidget | None = None,
        *,
        bridge: WorkbookBridge | None = None,
        grid_canvas: GridCanvas | None = None,
        function_names: list[str] | None = None,
        function_names_loader: Callable[[], list[str]] | None = None,
        lang: str | None = None,
    ) -> None:
        super().__init__(parent)
        self._lang: str = normalize_language(lang or get_language())
        self._bridge: WorkbookBridge | None = None
        self._grid_canvas: GridCanvas | None = None
        self._bridge_connections: list[tuple[object, object]] = []
        self._grid_connections: list[tuple[object, object]] = []
        self._expanded = False
        self._active_drag_dimensions = ""
        self._name_box_menu: QMenu | None = None
        self._paste_name_menu: QMenu | None = None
        self._defined_name_provider: Callable[[], list[tuple[str, str]]] | None = None

        self._function_names_loader = function_names_loader
        self._function_names_loaded = function_names is not None or function_names_loader is None
        self._function_names: list[str] = (
            sorted(set(function_names))
            if function_names is not None
            else ([] if function_names_loader is not None else _load_default_function_names())
        )

        ui_font = QFont(UI_FONT_FAMILY, UI_FONT_PT)
        self.setFont(ui_font)
        self.setStyleSheet(
            f"FormulaBar {{ background-color: {HEADER_BG_COLOR}; border-bottom: 1px solid {FORMULA_BAR_BORDER}; }}"
        )

        layout = QHBoxLayout(self)
        layout.setContentsMargins(6, 4, 6, 4)
        layout.setSpacing(4)

        self.name_box = NameBoxEdit(self)
        self.name_box.setText("A1")
        self.name_box.setFixedWidth(90)
        self.name_box.setFixedHeight(_SINGLE_LINE_HEIGHT)
        self.name_box.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.name_box.setStyleSheet(
            f"QLineEdit {{ background: {FORMULA_BAR_BG}; color: {CELL_TEXT_COLOR};"
            f" border: 1px solid {FORMULA_BAR_BORDER}; padding: 0px 4px; }}"
            f"QLineEdit:focus {{ border: 1px solid {EXCEL_GREEN}; }}"
        )
        self.name_box.returnPressed.connect(self._on_name_box_submitted)
        self.name_box.cancel_requested.connect(self._on_name_box_cancelled)
        self.name_box_wrap = QWidget(self)
        self.name_box_wrap.setFixedWidth(108)
        self.name_box_wrap.setFixedHeight(_SINGLE_LINE_HEIGHT)
        nb_layout = QHBoxLayout(self.name_box_wrap)
        nb_layout.setContentsMargins(0, 0, 0, 0)
        nb_layout.setSpacing(0)
        nb_layout.addWidget(self.name_box)
        self.name_box_dropdown_btn = QToolButton(self.name_box_wrap)
        self.name_box_dropdown_btn.setObjectName("nameBoxDropdownButton")
        self.name_box_dropdown_btn.setArrowType(Qt.ArrowType.DownArrow)
        self.name_box_dropdown_btn.setFixedWidth(18)
        self.name_box_dropdown_btn.setFixedHeight(_SINGLE_LINE_HEIGHT)
        self.name_box_dropdown_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.name_box_dropdown_btn.setToolTip(t("fb.name_tip", lang=self._lang))
        self.name_box_dropdown_btn.setStyleSheet(
            f"QToolButton {{ background: {FORMULA_BAR_BG}; color: {SUBTLE_TEXT_COLOR};"
            f" border: 1px solid {FORMULA_BAR_BORDER}; border-left: none; padding: 0px; }}"
            f"QToolButton:hover {{ border-color: {EXCEL_GREEN}; color: {EXCEL_GREEN}; }}"
        )
        self.name_box_dropdown_btn.clicked.connect(self.open_name_box_dropdown)
        nb_layout.addWidget(self.name_box_dropdown_btn)
        layout.addWidget(self.name_box_wrap)

        btn_style = (
            f"QToolButton {{ background: {FORMULA_BAR_BG}; color: {SUBTLE_TEXT_COLOR};"
            f" border: 1px solid {FORMULA_BAR_BORDER}; min-width: 22px; min-height: 22px; }}"
            f"QToolButton:hover {{ border-color: {EXCEL_GREEN}; color: {EXCEL_GREEN}; }}"
        )

        self.cancel_btn = QToolButton(self)
        self.cancel_btn.setIcon(_make_fb_icon("cancel"))
        self.cancel_btn.setIconSize(QSize(14, 14))
        self.cancel_btn.setToolTip(t("fb.cancel_tip", lang=self._lang))
        self.cancel_btn.setFixedSize(24, _SINGLE_LINE_HEIGHT)
        self.cancel_btn.setStyleSheet(btn_style)
        self.cancel_btn.clicked.connect(self._on_cancel_clicked)
        layout.addWidget(self.cancel_btn)

        self.commit_btn = QToolButton(self)
        self.commit_btn.setIcon(_make_fb_icon("commit"))
        self.commit_btn.setIconSize(QSize(14, 14))
        self.commit_btn.setToolTip(t("fb.enter_tip", lang=self._lang))
        self.commit_btn.setFixedSize(24, _SINGLE_LINE_HEIGHT)
        self.commit_btn.setStyleSheet(btn_style)
        self.commit_btn.clicked.connect(self._on_commit_clicked)
        layout.addWidget(self.commit_btn)

        self.fx_btn = QToolButton(self)
        fx_font = QFont(UI_FONT_FAMILY, UI_FONT_PT)
        fx_font.setItalic(True)
        fx_font.setBold(True)
        self.fx_btn.setText("fx")
        self.fx_btn.setFont(fx_font)
        self.fx_btn.setFixedSize(24, _SINGLE_LINE_HEIGHT)
        self.fx_btn.setToolTip(t("fb.fn_tip", lang=self._lang))
        self.fx_btn.setStyleSheet(btn_style)
        self.fx_btn.clicked.connect(self.insert_function_requested.emit)
        self.fx_label = self.fx_btn
        layout.addWidget(self.fx_btn)

        self.fx_input = FormulaTextEdit(self)
        self.fx_input._r1c1_provider = lambda: bool(
            self._bridge is not None and self._bridge.get_r1c1_mode()
        )
        self.fx_input._anchor_provider = lambda: (
            self._bridge.active_cell() if self._bridge is not None else (0, 0)
        )
        self.fx_input.setSizePolicy(
            QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed
        )
        self.fx_input.setStyleSheet(
            f"QPlainTextEdit {{ background: {FORMULA_BAR_BG}; color: {CELL_TEXT_COLOR};"
            f" border: 1px solid {FORMULA_BAR_BORDER}; padding: 2px 6px; }}"
            f"QPlainTextEdit:focus {{ border: 1px solid {EXCEL_GREEN}; }}"
        )
        self.fx_input.commit_requested.connect(self._on_commit_clicked)
        self.fx_input.batch_commit_requested.connect(self._on_batch_commit_clicked)
        self.fx_input.array_commit_requested.connect(self._on_array_commit)
        self.fx_input.cancel_requested.connect(self._on_cancel_clicked)
        self.fx_input.expand_requested.connect(self._ensure_expanded)
        self.fx_input.textChanged.connect(self._on_fx_text_changed)
        self.fx_input.cursorPositionChanged.connect(self._update_screen_tip)
        self.fx_input.focus_lost.connect(self._on_fx_focus_lost)
        self.fx_input.focus_gained.connect(self._sync_grid_highlights)
        self.fx_input.paste_name_requested.connect(self.open_paste_name_popup)
        layout.addWidget(self.fx_input, 1)

        self.screen_tip = FormulaScreenTip(self)

        self.expand_btn = QToolButton(self)
        self.expand_btn.setIcon(_make_fb_icon("down"))
        self.expand_btn.setIconSize(QSize(12, 12))
        self.expand_btn.setToolTip(t("fb.expand_tip", lang=self._lang))
        self.expand_btn.setFixedSize(22, _SINGLE_LINE_HEIGHT)
        self.expand_btn.setStyleSheet(btn_style)
        self.expand_btn.clicked.connect(self.toggle_expanded)
        layout.addWidget(self.expand_btn)

        self.completer = QCompleter(self._function_names, self)
        self.completer.setWidget(self.fx_input)
        self.completer.setCompletionMode(QCompleter.CompletionMode.PopupCompletion)
        self.completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        self.completer.setFilterMode(Qt.MatchFlag.MatchStartsWith)
        self.completer.activated[str].connect(self._insert_completion)
        self.fx_input.set_completer(self.completer)
        self.apply_theme(get_palette())

        if bridge is not None or grid_canvas is not None:
            self.bind(bridge, grid_canvas)

    def apply_language(self, lang: str) -> None:
        """Retranslate FormulaBar control tooltips cleanly."""
        self._lang = normalize_language(lang)
        self.name_box_dropdown_btn.setToolTip(t("fb.name_tip", lang=self._lang))
        self.cancel_btn.setToolTip(t("fb.cancel_tip", lang=self._lang))
        self.commit_btn.setToolTip(t("fb.enter_tip", lang=self._lang))
        self.fx_btn.setToolTip(t("fb.fn_tip", lang=self._lang))
        self.expand_btn.setToolTip(t("fb.expand_tip", lang=self._lang))

    def apply_theme(self, palette: ThemePalette | None = None) -> None:
        """Re-skin FormulaBar container, Name Box, buttons, and input editor for active Office theme."""
        pal = palette if palette is not None else get_palette()
        self.setStyleSheet(
            f"FormulaBar {{ background-color: {pal.header_bg}; border-bottom: 1px solid {pal.formula_border}; }}"
        )
        self.name_box.setStyleSheet(
            f"QLineEdit {{ background: {pal.formula_bg}; color: {pal.cell_text};"
            f" border: 1px solid {pal.formula_border}; padding: 0px 4px; }}"
            f"QLineEdit:focus {{ border: 1px solid {pal.accent}; }}"
        )
        self.name_box_dropdown_btn.setStyleSheet(
            f"QToolButton {{ background: {pal.formula_bg}; color: {pal.subtle_text};"
            f" border: 1px solid {pal.formula_border}; border-left: none; padding: 0px; }}"
            f"QToolButton:hover {{ border-color: {pal.accent}; color: {pal.accent}; }}"
        )
        btn_style = (
            f"QToolButton {{ background: {pal.formula_bg}; color: {pal.subtle_text};"
            f" border: 1px solid {pal.formula_border}; min-width: 22px; min-height: 22px; }}"
            f"QToolButton:hover {{ border-color: {pal.accent}; color: {pal.accent}; }}"
        )
        for btn in (self.cancel_btn, self.commit_btn, self.fx_btn, self.expand_btn):
            btn.setStyleSheet(btn_style)
        self.fx_input.setStyleSheet(
            f"QPlainTextEdit {{ background: {pal.formula_bg}; color: {pal.cell_text};"
            f" border: 1px solid {pal.formula_border}; padding: 2px 6px; }}"
            f"QPlainTextEdit:focus {{ border: 1px solid {pal.accent}; }}"
        )

    def _ensure_function_names(self) -> list[str]:
        if not self._function_names_loaded:
            self._function_names_loaded = True
            names = self._function_names_loader() if self._function_names_loader is not None else _load_default_function_names()
            self._function_names = sorted(set(names))
            model = self.completer.model()
            if isinstance(model, QStringListModel):
                model.setStringList(self._function_names)
            else:
                self.completer.setModel(QStringListModel(self._function_names, self.completer))
        return self._function_names

    def set_function_names(self, names: list[str]) -> None:
        self._function_names_loaded = True
        self._function_names = sorted(set(names))
        model = self.completer.model()
        if isinstance(model, QStringListModel):
            model.setStringList(self._function_names)
        else:
            self.completer.setModel(QStringListModel(self._function_names, self.completer))

    def bind(
        self,
        bridge: WorkbookBridge | None = None,
        grid_canvas: GridCanvas | None = None,
    ) -> None:
        """Bind ``WorkbookBridge`` and optional ``GridCanvas`` for bidirectional sync."""
        self._disconnect_bound()
        if bridge is None and grid_canvas is not None:
            bridge = grid_canvas.bridge
        self._bridge = bridge
        self._grid_canvas = grid_canvas

        if self._bridge is not None:
            self._connect_managed(
                self._bridge_connections,
                self._bridge.selection_changed,
                self._sync_from_bridge,
            )
            self._connect_managed(
                self._bridge_connections,
                self._bridge.sheet_changed,
                self._on_sheet_changed,
            )
            self._connect_managed(
                self._bridge_connections,
                self._bridge.cell_committed,
                self._on_cell_committed,
            )
            self._connect_managed(
                self._bridge_connections,
                self._bridge.range_committed,
                self._on_range_committed,
            )
            self._connect_managed(
                self._bridge_connections,
                self._bridge.undo_state_changed,
                self._on_undo_state_changed,
            )
            self._connect_managed(
                self._bridge_connections,
                self._bridge.workbook_reset,
                self._sync_from_bridge,
            )
            self._connect_managed(
                self._bridge_connections,
                self._bridge.protection_changed,
                lambda _s: self._sync_from_bridge(),
            )
            self._connect_managed(
                self._bridge_connections,
                self._bridge.defined_names_changed,
                self._sync_address_from_bridge,
            )
            self._connect_managed(
                self._bridge_connections,
                self._bridge.tables_changed,
                lambda _s: self._sync_address_from_bridge(),
            )
            self._connect_managed(
                self._bridge_connections,
                self._bridge.options_changed,
                self._sync_from_bridge,
            )
            self._sync_from_bridge()

        if self._grid_canvas is not None:
            self._connect_managed(
                self._grid_connections,
                self._grid_canvas.editor_text_changed,
                self.set_formula_text,
            )
            self._connect_managed(
                self._grid_connections,
                self._grid_canvas.editing_finished,
                self._on_grid_editing_finished,
            )
            if hasattr(self._grid_canvas, "selection_dimensions_changed"):
                self._connect_managed(
                    self._grid_connections,
                    self._grid_canvas.selection_dimensions_changed,
                    self.set_drag_dimensions,
                )

    def _connect_managed(self, store: list[tuple[object, object]], signal, slot) -> None:
        signal.connect(slot)
        store.append((signal, slot))

    def _disconnect_bound(self) -> None:
        close_popup_menu(self._name_box_menu)
        self._name_box_menu = None
        close_popup_menu(self._paste_name_menu)
        self._paste_name_menu = None
        self._active_drag_dimensions = ""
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

    def set_address(self, a1: str) -> None:
        with QSignalBlocker(self.name_box):
            self.name_box.setText(a1)

    def set_drag_dimensions(self, dimensions_text: str) -> None:
        """Display live ``3R x 2C`` drag dimensions or restore selection address when cleared."""
        self._active_drag_dimensions = dimensions_text
        if dimensions_text:
            self.set_address(dimensions_text)
        else:
            self._sync_address_from_bridge()

    def _select_name_box_item(self, name: str) -> None:
        if self._grid_canvas is not None:
            try:
                self._grid_canvas.jump_to_a1(name)
            except ValueError:
                self._sync_from_bridge()
                return
            self._sync_from_bridge()
            self._grid_canvas.setFocus()

    def open_name_box_dropdown(self) -> QMenu | None:
        """Open Name Box dropdown listing in-scope Defined Names and Tables."""
        old = self._name_box_menu
        self._name_box_menu = None
        items = self._paste_name_items()
        if not items:
            close_popup_menu(old)
            menu = QMenu(self)
            menu.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
            empty_act = menu.addAction("(No named ranges or tables)")
            empty_act.setEnabled(False)
            menu.destroyed.connect(
                lambda _obj=None, m=menu: (
                    setattr(self, "_name_box_menu", None)
                    if self._name_box_menu is m
                    else None
                )
            )
            self._name_box_menu = menu
            anchor = getattr(self, "name_box_wrap", self.name_box)
            gpos = (
                anchor.mapToGlobal(QPoint(0, anchor.height() + 1))
                if anchor.isVisible()
                else QPoint(40, 40)
            )
            menu.popup(gpos)
            return menu
        return open_paste_name_menu(
            self,
            getattr(self, "name_box_wrap", self.name_box),
            items,
            self._select_name_box_item,
            existing_menu=old,
            on_created=lambda m: setattr(self, "_name_box_menu", m),
            on_clear=lambda m: (
                setattr(self, "_name_box_menu", None)
                if self._name_box_menu is m
                else None
            ),
        )

    def _paste_name_items(self) -> list[tuple[str, str]]:
        if self._defined_name_provider is not None:
            return self._defined_name_provider()
        return collect_paste_name_items(self._bridge)

    def open_paste_name_popup(self) -> QMenu | None:
        if not self.fx_input.toPlainText().startswith("="):
            return None
        items = self._paste_name_items()
        old = self._paste_name_menu
        self._paste_name_menu = None
        if not items:
            close_popup_menu(old)
            return None

        def _insert(name: str) -> None:
            self.fx_input._point_ref_span = None
            cur = self.fx_input.textCursor()
            cur.insertText(name)
            self.fx_input.setTextCursor(cur)
            self.fx_input.setFocus()

        return open_paste_name_menu(
            self,
            self.fx_input,
            items,
            _insert,
            existing_menu=old,
            on_created=lambda m: setattr(self, "_paste_name_menu", m),
            on_clear=lambda m: (
                setattr(self, "_paste_name_menu", None)
                if self._paste_name_menu is m
                else None
            ),
        )

    def _sync_grid_highlights(self) -> None:
        if self._grid_canvas is None:
            return
        if self.fx_input.hasFocus() or self.fx_input._formula_edit_active:
            txt = self.fx_input.toPlainText()
            self._grid_canvas.set_active_formula_text(txt if txt.startswith("=") else None)
        elif not self._grid_canvas.is_editing():
            self._grid_canvas.set_active_formula_text(None)

    def set_formula_text(self, raw: str) -> None:
        self.fx_input._point_ref_span = None
        self.fx_input._formula_edit_active = False
        with QSignalBlocker(self.fx_input):
            self.fx_input.setPlainText(raw)
        self._update_completer_prefix(show_popup=False)
        self.screen_tip.dismiss()
        if self._grid_canvas is not None and not self._grid_canvas.is_editing():
            self._grid_canvas.set_active_formula_text(
                raw if (self.fx_input.hasFocus() and raw.startswith("=")) else None
            )

    def _on_fx_focus_lost(self, reason: object) -> None:
        if reason != Qt.FocusReason.ActiveWindowFocusReason:
            fw = QApplication.focusWidget()
            ap = QApplication.activePopupWidget()
            comp_popup = self.completer.popup()
            if fw is comp_popup or ap is comp_popup:
                return
            if self._paste_name_menu is not None and (
                fw is self._paste_name_menu or ap is self._paste_name_menu
            ):
                return
            if self._grid_canvas is not None and fw is self._grid_canvas:
                if (
                    is_formula_point_position(
                        self.fx_input.toPlainText(),
                        self.fx_input.textCursor().position(),
                        self.fx_input._point_ref_span,
                    )
                    is not None
                ):
                    return
            if fw is self._grid_canvas or fw is self.name_box:
                self.commit_pending()
        elif self.fx_input.document().isModified():
            return  # only another program was brought to the front
        self.fx_input._formula_edit_active = False
        self.screen_tip.dismiss()
        if self._grid_canvas is not None and not self._grid_canvas.is_editing():
            self._grid_canvas.set_active_formula_text(None)

    def _update_screen_tip(self) -> None:
        if not (self.isVisible() and self.fx_input.isVisible() and (self.fx_input.hasFocus() or self.fx_input._formula_edit_active)):
            self.screen_tip.dismiss()
            return
        cur = self.fx_input.textCursor()
        self.screen_tip.update_for_editor(
            self.fx_input,
            self.fx_input.toPlainText(),
            cur.position(),
        )

    def _close_paste_name_menu(self) -> None:
        close_popup_menu(self._paste_name_menu)
        self._paste_name_menu = None

    def hideEvent(self, event) -> None:  # type: ignore[override]
        self.screen_tip.dismiss()
        self._close_paste_name_menu()
        super().hideEvent(event)

    def changeEvent(self, event: QEvent) -> None:
        et = event.type()
        if et in (QEvent.Type.ParentAboutToChange, QEvent.Type.ParentChange):
            self.screen_tip.release_native_handle()
            self._close_paste_name_menu()
        elif et == QEvent.Type.WindowDeactivate:
            self.screen_tip.dismiss()
            self._close_paste_name_menu()
        super().changeEvent(event)

    def is_expanded(self) -> bool:
        return self._expanded

    def set_expanded(self, expanded: bool) -> None:
        self._expanded = bool(expanded)
        if self._expanded:
            self.fx_input.setFixedHeight(_MULTI_LINE_HEIGHT)
            self.fx_input.setLineWrapMode(QPlainTextEdit.LineWrapMode.WidgetWidth)
            self.fx_input.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
            self.expand_btn.setIcon(_make_fb_icon("up"))
        else:
            self.fx_input.setFixedHeight(_SINGLE_LINE_HEIGHT)
            self.fx_input.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)
            self.fx_input.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
            self.expand_btn.setIcon(_make_fb_icon("down"))

    def toggle_expanded(self) -> None:
        self.set_expanded(not self._expanded)

    def _ensure_expanded(self) -> None:
        if not self._expanded:
            self.set_expanded(True)

    def autocomplete_suggestions(self, prefix_or_text: str | None = None) -> list[str]:
        """Return matching worksheet function names for ``prefix_or_text`` (or current cursor)."""
        if prefix_or_text is None:
            cursor = self.fx_input.textCursor()
            text = self.fx_input.toPlainText()[: cursor.position()]
        else:
            text = prefix_or_text
        prefix = extract_function_prefix(text)
        if not prefix:
            return []
        return [fn for fn in self._ensure_function_names() if fn.startswith(prefix)]

    def _current_prefix(self) -> str:
        cursor = self.fx_input.textCursor()
        before = self.fx_input.toPlainText()[: cursor.position()]
        if not before.lstrip().startswith("="):
            return ""
        return extract_function_prefix(before)

    def _update_completer_prefix(self, *, show_popup: bool = True) -> None:
        prefix = self._current_prefix()
        if prefix:
            self._ensure_function_names()
        self.completer.setCompletionPrefix(prefix)
        if (
            show_popup
            and prefix
            and self.completer.completionCount() > 0
            and self.fx_input.isVisible()
            and self.fx_input.hasFocus()
        ):
            cr = self.fx_input.cursorRect()
            cr.setWidth(
                self.completer.popup().sizeHintForColumn(0)
                + self.completer.popup().verticalScrollBar().sizeHint().width()
                + 16
            )
            self.completer.complete(QRect(cr))
        elif self.completer.popup().isVisible():
            self.completer.popup().hide()

    def _on_fx_text_changed(self) -> None:
        if self.fx_input.toPlainText().startswith("="):
            self.fx_input._formula_edit_active = True
        self._update_completer_prefix(show_popup=True)
        self._update_screen_tip()
        self._sync_grid_highlights()

    def _insert_completion(self, completion: str) -> None:
        self.fx_input._point_ref_span = None
        prefix = self._current_prefix()
        cursor = self.fx_input.textCursor()
        if prefix:
            cursor.movePosition(
                QTextCursor.MoveOperation.Left,
                QTextCursor.MoveMode.KeepAnchor,
                len(prefix),
            )
        cursor.insertText(f"{completion}(")
        self.fx_input.setTextCursor(cursor)

    def _visible_cell_raw(self, row: int, col: int) -> str:
        if self._bridge is None:
            return ""
        if self._bridge.is_cell_formula_hidden(row, col):
            return ""
        return self._bridge.formula_bar_text(row, col)

    def _sync_address_from_bridge(self) -> None:
        if self._bridge is None or self._active_drag_dimensions:
            return
        label = self._bridge.matching_name_for_selection()
        if not label:
            r, c = self._bridge.active_cell()
            label = (
                coord_to_r1c1(r, c)
                if self._bridge.get_r1c1_mode()
                else coord_to_a1(r, c)
            )
        self.set_address(label)

    def _sync_from_bridge(self) -> None:
        if self._bridge is None:
            return
        self._sync_address_from_bridge()
        r, c = self._bridge.active_cell()
        self.set_formula_text(self._visible_cell_raw(r, c))

    def _on_sheet_changed(self, _sheet: str) -> None:
        self.fx_input._formula_edit_active = False
        self.fx_input._point_ref_span = None
        self._sync_from_bridge()

    def _on_cell_committed(self, sheet: str, row: int, col: int) -> None:
        if self._bridge is None:
            return
        if (
            sheet.lower() == self._bridge.active_sheet().lower()
            and (row, col) == self._bridge.active_cell()
        ):
            self.set_formula_text(self._visible_cell_raw(row, col))

    def _on_range_committed(self, sheet: str) -> None:
        if self._bridge is None:
            return
        if sheet.lower() == self._bridge.active_sheet().lower():
            r, c = self._bridge.active_cell()
            self.set_formula_text(self._visible_cell_raw(r, c))

    def _on_undo_state_changed(self, _can_undo: bool, _can_redo: bool) -> None:
        self._sync_from_bridge()

    def _on_grid_editing_finished(self, committed: bool) -> None:
        if not committed:
            self._sync_from_bridge()

    def _on_name_box_submitted(self) -> None:
        addr = self.name_box.text().strip()
        self.address_submitted.emit(addr)
        if not addr:
            self._sync_from_bridge()
            return
        if self._grid_canvas is not None:
            try:
                self._grid_canvas.jump_to_a1(addr)
            except ValueError:
                if self._bridge is not None and is_valid_defined_name(addr):
                    try:
                        self._bridge.set_defined_name(
                            addr, self._bridge.format_selection_reference()
                        )
                    except ValueError:
                        self._sync_from_bridge()
                        return
                    self._sync_from_bridge()
                    self._grid_canvas.setFocus()
                    return
                self._sync_from_bridge()
                return
            self._sync_from_bridge()
            self._grid_canvas.setFocus()
            if self._grid_canvas.isVisible():
                self._grid_canvas.setFocus(Qt.FocusReason.OtherFocusReason)
        elif self._bridge is not None:
            try:
                target_sheet, anchor, rngs = self._bridge.resolve_reference_targets(addr)
                if target_sheet.lower() != self._bridge.active_sheet().lower():
                    self._bridge.set_active_sheet(target_sheet)
                self._bridge.set_selection(anchor, rngs)
            except ValueError:
                self._sync_from_bridge()

    def _on_name_box_cancelled(self) -> None:
        self._sync_from_bridge()
        if self._grid_canvas is not None and self._grid_canvas.isVisible():
            self._grid_canvas.setFocus(Qt.FocusReason.OtherFocusReason)

    def _on_commit_clicked(self) -> None:
        self.fx_input.document().setModified(False)
        self.fx_input._formula_edit_active = False
        self.fx_input._point_ref_span = None
        self.screen_tip.dismiss()
        if self._grid_canvas is not None:
            self._grid_canvas.set_active_formula_text(None)
        text = without_array_braces(self.fx_input.toPlainText())
        self.formula_committed.emit(text)
        if self._grid_canvas is not None:
            self._grid_canvas.commit_edit(text)
            if self._grid_canvas.isVisible():
                self._grid_canvas.setFocus(Qt.FocusReason.OtherFocusReason)
        elif self._bridge is not None:
            r, c = self._bridge.active_cell()
            if self._bridge.is_cell_editable(r, c):
                self._bridge.enter_user_texts([(r, c, text)])
            else:
                self._sync_from_bridge()

    def commit_pending(self) -> None:
        """Enter what was typed here but not yet confirmed, as Excel does on any other command."""
        if self.fx_input._formula_edit_active and self.fx_input.document().isModified():
            self._on_commit_clicked()

    def _on_array_commit(self) -> None:
        self._on_batch_commit_clicked(array=True)

    def _on_batch_commit_clicked(self, *, array: bool = False) -> None:
        self.fx_input._formula_edit_active = False
        self.fx_input._point_ref_span = None
        self.screen_tip.dismiss()
        if self._grid_canvas is not None:
            self._grid_canvas.set_active_formula_text(None)
        self.fx_input.document().setModified(False)
        text = without_array_braces(self.fx_input.toPlainText())
        self.batch_formula_committed.emit(text)
        if self._grid_canvas is not None:
            if array:
                self._grid_canvas.commit_array_edit(text)
            else:
                self._grid_canvas.commit_batch_edit(text)
            if self._grid_canvas.isVisible():
                self._grid_canvas.setFocus(Qt.FocusReason.OtherFocusReason)
        elif self._bridge is not None:
            self._on_commit_clicked()

    def _on_cancel_clicked(self) -> None:
        self._sync_from_bridge()
        self.fx_input._formula_edit_active = False
        self.fx_input._point_ref_span = None
        self.screen_tip.dismiss()
        if self._grid_canvas is not None:
            self._grid_canvas.set_active_formula_text(None)
        self.edit_cancelled.emit()
        if self._grid_canvas is not None:
            self._grid_canvas.cancel_edit()
            if self._grid_canvas.isVisible():
                self._grid_canvas.setFocus(Qt.FocusReason.OtherFocusReason)
