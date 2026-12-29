"""Excel bottom worksheet tab strip with add, switch, rename, and delete."""

from __future__ import annotations

from collections.abc import Callable

from PySide6.QtCore import QPoint, QPointF, Qt, Signal
from PySide6.QtGui import (
    QAction,
    QColor,
    QFont,
    QIcon,
    QKeyEvent,
    QMouseEvent,
    QPainter,
    QPen,
    QPixmap,
    QPolygonF,
)
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLineEdit,
    QMenu,
    QScrollArea,
    QSizePolicy,
    QToolButton,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge
from hms_excel.i18n import get_language, normalize_language, t, tr
from hms_excel.ui.theme import (
    EXCEL_GREEN,
    EXCEL_GREEN_TINT,
    GRID_BG_COLOR,
    GRID_LINE_COLOR,
    HEADER_BG_COLOR,
    HEADER_TEXT_COLOR,
    ThemePalette,
    UI_FONT_FAMILY,
    UI_FONT_PT,
    get_palette,
)


class _SheetTabButton(QToolButton):
    """Worksheet tab button supporting double-click rename and horizontal drag-to-reorder."""

    rename_requested = Signal(str)
    tab_drag_moved = Signal(str, float, bool)
    tab_drag_finished = Signal(str, float, bool)

    def __init__(self, sheet_name: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._sheet_name = sheet_name
        self._drag_press_x: float | None = None
        self._dragging_tab = False
        self.setText(sheet_name)
        self.setCheckable(True)
        self.setAutoRaise(False)
        self.setFixedHeight(26)

    def sheet_name(self) -> str:
        return self._sheet_name

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self._drag_press_x = float(event.globalPosition().x())
            self._dragging_tab = False
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        if (
            event.buttons() & Qt.MouseButton.LeftButton
            and self._drag_press_x is not None
        ):
            gx = float(event.globalPosition().x())
            copy = bool(event.modifiers() & Qt.KeyboardModifier.ControlModifier)
            if not self._dragging_tab and abs(gx - self._drag_press_x) >= 8.0:
                self._dragging_tab = True
                self.setCursor(
                    Qt.CursorShape.DragCopyCursor if copy else Qt.CursorShape.SizeHorCursor
                )
            if self._dragging_tab:
                self.setCursor(
                    Qt.CursorShape.DragCopyCursor if copy else Qt.CursorShape.SizeHorCursor
                )
                self.tab_drag_moved.emit(self._sheet_name, gx, copy)
                event.accept()
                return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        self._drag_press_x = None
        if event.button() == Qt.MouseButton.LeftButton and self._dragging_tab:
            self._dragging_tab = False
            copy = bool(event.modifiers() & Qt.KeyboardModifier.ControlModifier)
            self.unsetCursor()
            self.setDown(False)
            self.tab_drag_finished.emit(self._sheet_name, float(event.globalPosition().x()), copy)
            event.accept()
            return
        super().mouseReleaseEvent(event)

    def mouseDoubleClickEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.rename_requested.emit(self._sheet_name)
            event.accept()
            return
        super().mouseDoubleClickEvent(event)


class _TabRenameEdit(QLineEdit):
    """Inline editor for renaming a worksheet tab."""

    commit_rename = Signal(str)
    cancel_rename = Signal()

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self.commit_rename.emit(self.text())
            event.accept()
            return
        if event.key() == Qt.Key.Key_Escape:
            self.cancel_rename.emit()
            event.accept()
            return
        super().keyPressEvent(event)

    def focusOutEvent(self, event) -> None:  # type: ignore[override]
        super().focusOutEvent(event)
        if self.isVisible():
            self.commit_rename.emit(self.text())


_TAB_COLOR_PRESETS: tuple[tuple[str, int], ...] = (
    ("Red", 0xC00000),
    ("Orange", 0xED7D31),
    ("Yellow", 0xFFC000),
    ("Green", 0x70AD47),
    ("Teal", 0x217346),
    ("Blue", 0x4472C4),
    ("Navy", 0x1F4E78),
    ("Purple", 0x7030A0),
    ("Gray", 0x7F7F7F),
)


def _make_swatch_action(parent: QMenu, label: str, rgb: int) -> QAction:
    pm = QPixmap(14, 14)
    pm.fill(QColor((rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF))
    act = QAction(label, parent)
    act.setIcon(pm)
    return act


def _make_tab_nav_icon(direction: str) -> QIcon:
    """Draw a vector triangle arrow for the sheet tab bar scroll buttons."""
    pm = QPixmap(10, 10)
    pm.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pm)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor("#484644"))
    if direction == "prev":
        painter.drawPolygon(QPolygonF([QPointF(7.0, 2.0), QPointF(7.0, 8.0), QPointF(2.5, 5.0)]))
    else:
        painter.drawPolygon(QPolygonF([QPointF(3.0, 2.0), QPointF(3.0, 8.0), QPointF(7.5, 5.0)]))
    painter.end()
    return QIcon(pm)


class SheetTabBar(QWidget):
    """Bottom Excel worksheet tab bar synchronized with ``WorkbookBridge``."""

    status_message = Signal(str)
    protect_sheet_requested = Signal(str)

    def __init__(
        self,
        bridge: WorkbookBridge | None = None,
        parent: QWidget | None = None,
        *,
        lang: str | None = None,
    ) -> None:
        super().__init__(parent)
        self.before_switch: Callable[[], None] | None = None
        self._lang = normalize_language(lang or get_language())
        self._bridge = bridge if bridge is not None else WorkbookBridge()
        self._tab_buttons: dict[str, _SheetTabButton] = {}
        self._tab_group = QButtonGroup(self)
        self._tab_group.setExclusive(True)
        self._renaming_target: str | None = None
        self._context_menu: QMenu | None = None
        self._unhide_dialog: QInputDialog | None = None
        self._drag_insert_x: int | None = None

        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setFixedHeight(28)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.setStyleSheet(
            f"SheetTabBar {{ background-color: {HEADER_BG_COLOR}; border-top: 1px solid {GRID_LINE_COLOR}; }}"
        )

        outer = QHBoxLayout(self)
        outer.setContentsMargins(4, 0, 6, 0)
        outer.setSpacing(2)

        nav_style = (
            "QToolButton { background: transparent; border: none; border-radius: 2px; padding: 2px; }"
            f"QToolButton:hover {{ background: {EXCEL_GREEN_TINT}; }}"
        )
        self.scroll_prev_btn = QToolButton(self)
        self.scroll_prev_btn.setObjectName("tab_scroll_prev_btn")
        self.scroll_prev_btn.setIcon(_make_tab_nav_icon("prev"))
        self.scroll_prev_btn.setFixedSize(18, 24)
        self.scroll_prev_btn.setStyleSheet(nav_style)
        self.scroll_prev_btn.setToolTip(t("tabs.prev_tip", lang=self._lang))
        self.scroll_prev_btn.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.scroll_prev_btn.clicked.connect(lambda: self._on_nav_btn_clicked(-1))
        self.scroll_prev_btn.customContextMenuRequested.connect(
            lambda pos: self.open_activate_sheet_menu(self.scroll_prev_btn.mapToGlobal(pos))
        )
        outer.addWidget(self.scroll_prev_btn)

        self.scroll_next_btn = QToolButton(self)
        self.scroll_next_btn.setObjectName("tab_scroll_next_btn")
        self.scroll_next_btn.setIcon(_make_tab_nav_icon("next"))
        self.scroll_next_btn.setFixedSize(18, 24)
        self.scroll_next_btn.setStyleSheet(nav_style)
        self.scroll_next_btn.setToolTip(t("tabs.next_tip", lang=self._lang))
        self.scroll_next_btn.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.scroll_next_btn.clicked.connect(lambda: self._on_nav_btn_clicked(1))
        self.scroll_next_btn.customContextMenuRequested.connect(
            lambda pos: self.open_activate_sheet_menu(self.scroll_next_btn.mapToGlobal(pos))
        )
        outer.addWidget(self.scroll_next_btn)

        self._scroll = QScrollArea(self)
        self._scroll.setWidgetResizable(True)
        self._scroll.setFrameShape(QFrame.Shape.NoFrame)
        self._scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self._scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self._scroll.setStyleSheet("QScrollArea { background: transparent; }")

        self._strip = QWidget(self._scroll)
        self._strip.setStyleSheet("background: transparent;")
        self._strip_layout = QHBoxLayout(self._strip)
        self._strip_layout.setContentsMargins(0, 0, 0, 0)
        self._strip_layout.setSpacing(0)

        self.add_sheet_button = QToolButton(self._strip)
        self.add_sheet_button.setObjectName("add_sheet_button")
        self.add_sheet_button.setText("+")
        self.add_sheet_button.setToolTip(t("tabs.add_tip", lang=self._lang))
        self.add_sheet_button.setFixedSize(26, 24)
        self.add_sheet_button.setStyleSheet(
            "QToolButton { background: transparent; color: #323130; border: none; font-weight: 700; font-size: 11pt; }"
            f"QToolButton:hover {{ background: {EXCEL_GREEN_TINT}; color: {EXCEL_GREEN}; border-radius: 3px; }}"
        )
        self.add_sheet_button.clicked.connect(lambda: self.add_sheet())

        self._strip_layout.addWidget(self.add_sheet_button)
        self._strip_layout.addStretch(1)
        self._scroll.setWidget(self._strip)
        outer.addWidget(self._scroll, 1)

        self._rename_edit = _TabRenameEdit(self._strip)
        self._rename_edit.hide()
        self._rename_edit.commit_rename.connect(self._on_inline_rename_commit)
        self._rename_edit.cancel_rename.connect(self._on_inline_rename_cancel)

        self._bridge.sheet_changed.connect(self._on_sheet_changed)
        self._bridge.sheet_group_changed.connect(self._sync_group)
        self._bridge.sheets_modified.connect(self._rebuild_tabs)

        self._theme_palette: ThemePalette = get_palette()
        self.apply_theme(self._theme_palette)
        self._rebuild_tabs()

    @property
    def bridge(self) -> WorkbookBridge:
        return self._bridge

    def apply_theme(self, palette: ThemePalette | None = None) -> None:
        """Apply active ``ThemePalette`` colors to the tab bar chrome and sheet tabs."""
        pal = palette if palette is not None else get_palette()
        self._theme_palette = pal
        self.setStyleSheet(
            f"SheetTabBar {{ background-color: {pal.header_bg}; border-top: 1px solid {pal.grid_line}; }}"
        )
        nav_style = (
            f"QToolButton {{ background: transparent; color: {pal.header_text}; border: none; border-radius: 2px; padding: 2px; }}"
            f"QToolButton:hover {{ background: {pal.accent_tint}; }}"
        )
        self.scroll_prev_btn.setStyleSheet(nav_style)
        self.scroll_next_btn.setStyleSheet(nav_style)
        self.add_sheet_button.setStyleSheet(
            f"QToolButton {{ background: transparent; color: {pal.header_text}; border: none; font-weight: 700; font-size: 11pt; }}"
            f"QToolButton:hover {{ background: {pal.accent_tint}; color: {pal.accent}; border-radius: 3px; }}"
        )
        for name, btn in self._tab_buttons.items():
            btn.setStyleSheet(self._tab_stylesheet(self._bridge.get_tab_color(name)))

    def _tab_stylesheet(self, tab_color_rgb: int | None = None) -> str:
        pal = getattr(self, "_theme_palette", None) or get_palette()
        if tab_color_rgb is None:
            return (
                "QToolButton {"
                f"  background-color: {pal.header_bg}; color: {pal.header_text};"
                f"  border: none; border-right: 1px solid {pal.grid_line};"
                "  padding: 2px 14px;"
                "}"
                f"QToolButton:hover {{ background-color: {pal.accent_tint}; }}"
                f'QToolButton[grouped="true"] {{ background-color: {pal.accent_tint}; border-bottom: 3px solid {pal.accent}; }}'
                "QToolButton:checked {"
                f"  background-color: {pal.grid_bg}; color: {pal.header_active_text};"
                f"  font-weight: 600; border-bottom: 3px solid {pal.accent};"
                "}"
            )
        r = (int(tab_color_rgb) >> 16) & 0xFF
        g = (int(tab_color_rgb) >> 8) & 0xFF
        b = int(tab_color_rgb) & 0xFF
        hex_c = f"#{r:02X}{g:02X}{b:02X}"
        luma = 0.299 * r + 0.587 * g + 0.114 * b
        idle_fg = "#FFFFFF" if luma < 145 else "#1F1F1F"
        active_fg = hex_c if luma < 185 else ("#F3F2F1" if pal.is_dark else "#1F1F1F")
        return (
            "QToolButton {"
            f"  background-color: {hex_c}; color: {idle_fg};"
            f"  border: none; border-right: 1px solid {pal.grid_line};"
            "  padding: 2px 14px;"
            "}"
            f'QToolButton[grouped="true"] {{ border-bottom: 3px solid {pal.accent}; font-weight: 600; }}'
            "QToolButton:checked {"
            f"  background-color: {pal.grid_bg}; color: {active_fg};"
            f"  font-weight: 600; border-bottom: 3px solid {hex_c};"
            "}"
        )

    def _rebuild_tabs(self) -> None:
        self._cancel_inline_rename()
        for btn in self._tab_buttons.values():
            btn.hide()
            self._tab_group.removeButton(btn)
            self._strip_layout.removeWidget(btn)
            btn.deleteLater()
        self._tab_buttons.clear()

        names = self._bridge.visible_sheet_names()
        active = self._bridge.active_sheet().lower()

        for idx, name in enumerate(names):
            btn = _SheetTabButton(name, self._strip)
            btn.setStyleSheet(self._tab_stylesheet(self._bridge.get_tab_color(name)))
            btn.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
            self._tab_group.addButton(btn, idx)
            btn.setChecked(name.lower() == active)
            btn.clicked.connect(lambda _checked=False, n=name: self._on_tab_clicked(n))
            btn.rename_requested.connect(self._begin_inline_rename)
            btn.tab_drag_moved.connect(self._on_tab_drag_moved)
            btn.tab_drag_finished.connect(self._on_tab_drag_finished)
            btn.customContextMenuRequested.connect(
                lambda pos, n=name, b=btn: self._show_context_menu(n, b.mapToGlobal(pos))
            )
            self._strip_layout.insertWidget(idx, btn)
            btn.show()
            self._tab_buttons[name] = btn
        self._strip_layout.invalidate()
        self._strip_layout.activate()
        self._strip.setMinimumWidth(max(1, self._strip_layout.sizeHint().width()))
        self._sync_group()

    def _on_tab_clicked(self, name: str) -> None:
        """Ctrl adds a sheet to those chosen or takes it out, Shift chooses all up to it, as in Excel."""
        keys = QApplication.keyboardModifiers()
        chosen, active = self._bridge.selected_sheets(), self._bridge.active_sheet()
        if keys & Qt.KeyboardModifier.ShiftModifier:
            names = self._bridge.visible_sheet_names()
            a, b = sorted((names.index(active), names.index(name)))
            self._bridge.select_sheets(names[a : b + 1])
        elif keys & Qt.KeyboardModifier.ControlModifier:
            if name not in chosen:
                self._bridge.select_sheets([*chosen, name])
            elif len(chosen) > 1:
                rest = [n for n in chosen if n != name]
                if name == active:
                    self.select_sheet(rest[0])
                self._bridge.select_sheets(rest if len(rest) > 1 else [])
        else:
            if len(chosen) == len(self._bridge.visible_sheet_names()):
                self._bridge.select_sheets([])
            self.select_sheet(name)
        self._on_sheet_changed(self._bridge.active_sheet())

    def _sync_group(self) -> None:
        """Mark the tabs of the sheets that are chosen together."""
        chosen = self._bridge.selected_sheets()
        for name, btn in self._tab_buttons.items():
            grouped = len(chosen) > 1 and name in chosen
            if bool(btn.property("grouped")) != grouped:
                btn.setProperty("grouped", grouped)
                btn.style().unpolish(btn)
                btn.style().polish(btn)

    def _on_nav_btn_clicked(self, direction: int) -> None:
        ctrl = bool(QApplication.keyboardModifiers() & Qt.KeyboardModifier.ControlModifier)
        if ctrl:
            self.scroll_tabs(0, edge="first" if direction < 0 else "last")
        else:
            self.scroll_tabs(direction)

    def scroll_tabs(self, delta: int, *, edge: str | None = None) -> int:
        """Scroll the worksheet tab strip horizontally (``edge='first'|'last'`` jumps to ends)."""
        bar = self._scroll.horizontalScrollBar()
        if edge == "first":
            bar.setValue(bar.minimum())
        elif edge == "last":
            bar.setValue(bar.maximum())
        elif delta != 0:
            step = max(60, int(self._scroll.viewport().width() * 0.4))
            bar.setValue(bar.value() + (step if delta > 0 else -step))
        return int(bar.value())

    def wheelEvent(self, event) -> None:  # type: ignore[override]
        delta_px = event.angleDelta()
        delta = delta_px.x() if delta_px.x() != 0 else delta_px.y()
        if delta != 0:
            self.scroll_tabs(-1 if delta > 0 else 1)
            event.accept()
            return
        super().wheelEvent(event)

    def open_activate_sheet_menu(self, global_pos: QPoint | None = None) -> QMenu:
        """Open Excel's 'Activate Sheet' menu listing all visible worksheets."""
        self._close_context_menu()
        menu = QMenu(self)
        menu.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        menu.destroyed.connect(
            lambda _obj=None, m=menu: (
                setattr(self, "_context_menu", None)
                if self._context_menu is m
                else None
            )
        )
        self._context_menu = menu
        active = self._bridge.active_sheet().lower()
        for name in self._bridge.visible_sheet_names():
            act = QAction(name, menu)
            act.setCheckable(True)
            act.setChecked(name.lower() == active)
            act.triggered.connect(lambda _c=False, s=name: self.select_sheet(s))
            menu.addAction(act)
        pos = global_pos if global_pos is not None else self.scroll_prev_btn.mapToGlobal(QPoint(0, 0))
        menu.popup(pos)
        return menu

    def switch_sheet_by_delta(self, delta: int) -> str | None:
        """Switch to previous (``delta=-1``) or next (``delta=1``) visible worksheet."""
        vis = self._bridge.visible_sheet_names()
        if len(vis) <= 1 or delta == 0:
            return None
        cur = self._bridge.active_sheet().lower()
        idx = next((i for i, s in enumerate(vis) if s.lower() == cur), 0)
        nxt_idx = max(0, min(len(vis) - 1, idx + (1 if delta > 0 else -1)))
        if nxt_idx == idx:
            return None
        target = vis[nxt_idx]
        self.select_sheet(target)
        return target

    def _compute_drag_insert_slot(self, global_x: float) -> tuple[int, int]:
        strip_x = self._strip.mapFromGlobal(QPoint(int(round(global_x)), 0)).x()
        vis = [s for s in self._bridge.visible_sheet_names() if s in self._tab_buttons]
        slot = len(vis)
        for i, name in enumerate(vis):
            geom = self._tab_buttons[name].geometry()
            if strip_x < geom.center().x():
                slot = i
                break
        if not vis:
            marker_x = self._scroll.x()
        elif slot < len(vis):
            marker_x = self._tab_buttons[vis[slot]].mapTo(self, QPoint(0, 0)).x()
        else:
            last_btn = self._tab_buttons[vis[-1]]
            marker_x = last_btn.mapTo(self, QPoint(last_btn.width(), 0)).x()
        clamped_x = max(self._scroll.x(), min(self._scroll.x() + self._scroll.width() - 2, marker_x))
        return slot, clamped_x

    def _on_tab_drag_moved(self, _sheet_name: str, global_x: float, copy: bool = False) -> None:
        _, marker_x = self._compute_drag_insert_slot(global_x)
        if self._drag_insert_x != marker_x:
            self._drag_insert_x = marker_x
            self.update()
        _ = copy

    def _on_tab_drag_finished(self, sheet_name: str, global_x: float, copy: bool = False) -> None:
        slot, _ = self._compute_drag_insert_slot(global_x)
        if self._drag_insert_x is not None:
            self._drag_insert_x = None
            self.update()
        if copy:
            self.duplicate_sheet_to_visible_slot(sheet_name, slot)
        else:
            self.move_sheet_to_visible_slot(sheet_name, slot)

    def duplicate_sheet_to_visible_slot(self, sheet_name: str, insert_slot: int) -> str:
        """Duplicate ``sheet_name`` and place the clone at visible slot ``0..=len(vis)``."""
        vis_before = self._bridge.visible_sheet_names()
        slot = max(0, min(len(vis_before), int(insert_slot)))
        try:
            cloned = self._bridge.duplicate_sheet(sheet_name, switch=True)
        except ValueError as exc:
            self.status_message.emit(str(exc))
            return ""
        all_after = self._bridge.sheet_names()
        rem_all = [s for s in all_after if s.lower() != cloned.lower()]
        vis_other = [s for s in vis_before if s.lower() != cloned.lower()]
        if slot >= len(vis_other):
            anchor = vis_other[-1] if vis_other else ""
            target_all_idx = (
                next((i for i, s in enumerate(rem_all) if s.lower() == anchor.lower()), len(rem_all) - 1) + 1
                if anchor
                else len(rem_all)
            )
        else:
            anchor = vis_other[slot]
            target_all_idx = next((i for i, s in enumerate(rem_all) if s.lower() == anchor.lower()), 0)
        try:
            self._bridge.move_sheet(target_all_idx, sheet=cloned)
        except ValueError as exc:
            self.status_message.emit(str(exc))
        return cloned

    def move_sheet_to_visible_slot(self, sheet_name: str, insert_slot: int) -> bool:
        """Reorder ``sheet_name`` to visible insertion index ``0..=len(vis)``."""
        vis = self._bridge.visible_sheet_names()
        all_sheets = self._bridge.sheet_names()
        old_vis_idx = next((i for i, s in enumerate(vis) if s.lower() == sheet_name.lower()), -1)
        if old_vis_idx < 0:
            return False
        slot = max(0, min(len(vis), int(insert_slot)))
        if slot == old_vis_idx or slot == old_vis_idx + 1:
            return False
        dest_vis_idx = slot if slot < old_vis_idx else slot - 1
        other_vis = [s for s in vis if s.lower() != sheet_name.lower()]
        rem_all = [s for s in all_sheets if s.lower() != sheet_name.lower()]
        if not rem_all or not other_vis:
            return False
        if dest_vis_idx >= len(other_vis):
            anchor = other_vis[-1]
            target_all_idx = next((i for i, s in enumerate(rem_all) if s.lower() == anchor.lower()), len(rem_all) - 1) + 1
        else:
            anchor = other_vis[dest_vis_idx]
            target_all_idx = next((i for i, s in enumerate(rem_all) if s.lower() == anchor.lower()), 0)
        try:
            self._bridge.move_sheet(target_all_idx, sheet=sheet_name)
        except ValueError as exc:
            self.status_message.emit(str(exc))
            return False
        return True

    def paintEvent(self, event) -> None:  # type: ignore[override]
        super().paintEvent(event)
        if self._drag_insert_x is None:
            return
        painter = QPainter(self)
        try:
            painter.setPen(QPen(QColor(EXCEL_GREEN), 2.0))
            painter.drawLine(self._drag_insert_x, 2, self._drag_insert_x, self.height() - 2)
        finally:
            painter.end()

    def _on_sheet_changed(self, active_name: str) -> None:
        target = active_name.lower()
        for name, btn in self._tab_buttons.items():
            is_active = name.lower() == target
            btn.setChecked(is_active)
            if is_active:
                self._scroll.ensureWidgetVisible(btn)

    def _on_sheet_renamed(self, _old_name: str, _new_name: str) -> None:
        self._rebuild_tabs()

    def _close_context_menu(self) -> None:
        menu = self._context_menu
        self._context_menu = None
        if menu is not None:
            try:
                menu.close()
                menu.deleteLater()
            except RuntimeError:
                pass

    def _show_context_menu(self, sheet_name: str, global_pos) -> QMenu:
        self._close_context_menu()
        menu = QMenu(self)
        menu.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        menu.destroyed.connect(
            lambda _obj=None, m=menu: (
                setattr(self, "_context_menu", None)
                if self._context_menu is m
                else None
            )
        )
        self._context_menu = menu

        all_sheets = self._bridge.sheet_names()
        vis_sheets = self._bridge.visible_sheet_names()
        vis_idx = next(
            (i for i, s in enumerate(vis_sheets) if s.lower() == sheet_name.lower()),
            -1,
        )
        hidden_sheets = [
            s for s in all_sheets if self._bridge.get_sheet_visibility(s) == "hidden"
        ]

        insert_act = QAction(t("tabs.insert", lang=self._lang), menu)
        insert_act.triggered.connect(lambda: self.add_sheet())
        menu.addAction(insert_act)

        delete_act = QAction(t("tabs.delete", lang=self._lang), menu)
        delete_act.setEnabled(len(all_sheets) > 1)
        delete_act.triggered.connect(lambda: self.delete_sheet(sheet_name))
        menu.addAction(delete_act)

        rename_act = QAction(t("tabs.rename", lang=self._lang), menu)
        rename_act.triggered.connect(lambda: self._begin_inline_rename(sheet_name))
        menu.addAction(rename_act)

        dup_act = QAction(t("tabs.move_copy", lang=self._lang), menu)
        dup_act.triggered.connect(lambda: self.duplicate_sheet(sheet_name))
        menu.addAction(dup_act)

        menu.addSeparator()

        move_left_act = QAction("←", menu)
        move_left_act.setText(f"← {t('tabs.rename', lang=self._lang)}" if False else menu.title())
        move_left_act.setText("← " + ("Chuyển sang trái" if self._lang == "vi" else ("왼쪽으로 이동" if self._lang == "ko" else "Move Left")))
        move_left_act.setEnabled(vis_idx > 0)
        move_left_act.triggered.connect(lambda: self.move_sheet_left(sheet_name))
        menu.addAction(move_left_act)

        move_right_act = QAction(
            "→ " + ("Chuyển sang phải" if self._lang == "vi" else ("오른쪽으로 이동" if self._lang == "ko" else "Move Right")),
            menu,
        )
        move_right_act.setEnabled(0 <= vis_idx < len(vis_sheets) - 1)
        move_right_act.triggered.connect(lambda: self.move_sheet_right(sheet_name))
        menu.addAction(move_right_act)

        color_menu = menu.addMenu(t("tabs.tab_color", lang=self._lang))
        for label, rgb in _TAB_COLOR_PRESETS:
            swatch_act = _make_swatch_action(color_menu, label, rgb)
            swatch_act.triggered.connect(
                lambda _c=False, v=rgb: self.set_tab_color(v, sheet_name)
            )
            color_menu.addAction(swatch_act)
        color_menu.addSeparator()
        no_color_act = QAction(t("tabs.no_color", lang=self._lang), color_menu)
        no_color_act.triggered.connect(lambda: self.set_tab_color(None, sheet_name))
        color_menu.addAction(no_color_act)

        menu.addSeparator()

        hide_act = QAction(t("tabs.hide", lang=self._lang), menu)
        hide_act.setEnabled(len(vis_sheets) > 1)
        hide_act.triggered.connect(lambda: self.hide_sheet(sheet_name))
        menu.addAction(hide_act)

        unhide_act = QAction(t("tabs.unhide", lang=self._lang), menu)
        unhide_act.setEnabled(bool(hidden_sheets))
        unhide_act.triggered.connect(lambda: self.unhide_sheet_dialog(hidden_sheets))
        menu.addAction(unhide_act)

        menu.addSeparator()

        chosen = self._bridge.selected_sheets()
        group_act = QAction(
            tr("Chọn mọi trang tính để in", "Select All Sheets to Print", "인쇄할 시트 모두 선택", lang=self._lang)
            if len(chosen) < 2
            else tr("Bỏ chọn nhiều trang tính", "Ungroup Sheets", "시트 그룹 해제", lang=self._lang),
            menu,
        )
        group_act.setEnabled(len(vis_sheets) > 1)
        group_act.triggered.connect(lambda: self._bridge.select_sheets(vis_sheets if len(chosen) < 2 else []))
        menu.addAction(group_act)

        protect_act = QAction(t("ribbon.protect_sheet", lang=self._lang) + "...", menu)
        protect_act.triggered.connect(lambda: self._request_protect_sheet(sheet_name))
        menu.addAction(protect_act)

        menu.popup(global_pos)
        return menu

    def _request_protect_sheet(self, sheet_name: str) -> None:
        if self._bridge.active_sheet().lower() != sheet_name.lower():
            self.select_sheet(sheet_name)
        self.protect_sheet_requested.emit(self._bridge.active_sheet())

    def _begin_inline_rename(self, sheet_name: str) -> None:
        btn = self.tab_button(sheet_name)
        if btn is None:
            return
        self._renaming_target = btn.sheet_name()
        self._rename_edit.setGeometry(btn.geometry())
        self._rename_edit.setText(self._renaming_target)
        self._rename_edit.show()
        self._rename_edit.raise_()
        self._rename_edit.selectAll()
        self._rename_edit.setFocus()

    def _cancel_inline_rename(self) -> None:
        self._renaming_target = None
        if self._rename_edit.isVisible():
            self._rename_edit.hide()

    def _on_inline_rename_commit(self, new_name: str) -> None:
        old_name = self._renaming_target
        self._cancel_inline_rename()
        if old_name is None:
            return
        cleaned = new_name.strip()
        if cleaned and cleaned != old_name:
            self.rename_sheet(old_name, cleaned)

    def _on_inline_rename_cancel(self) -> None:
        self._cancel_inline_rename()

    def sheet_names(self) -> list[str]:
        """Return ordered sheet names from ``WorkbookBridge``."""
        return self._bridge.sheet_names()

    def visible_sheet_names(self) -> list[str]:
        """Return visible worksheet names displayed on the tab strip."""
        return self._bridge.visible_sheet_names()

    def active_sheet(self) -> str:
        """Return the active sheet name."""
        return self._bridge.active_sheet()

    def tab_color(self, name: str | None = None) -> int | None:
        """Return RGB integer tab color for ``name`` (or active sheet), or ``None``."""
        return self._bridge.get_tab_color(name)

    def add_sheet(self, name: str | None = None) -> str:
        """Add a new worksheet (defaulting to next ``SheetN``) and make it active."""
        if self.before_switch is not None:
            self.before_switch()
        try:
            return self._bridge.add_sheet(name, switch=True)
        except ValueError as exc:
            self.status_message.emit(str(exc))
            return ""

    def select_sheet(self, name: str) -> None:
        """Switch the active worksheet to ``name``."""
        if self.before_switch is not None:
            self.before_switch()
        self._bridge.set_active_sheet(name)
        self._on_sheet_changed(self._bridge.active_sheet())

    def rename_sheet(self, old: str, new: str) -> bool:
        """Rename sheet ``old`` to ``new`` via ``WorkbookBridge``."""
        try:
            self._bridge.rename_sheet(old, new)
        except ValueError as exc:
            self.status_message.emit(str(exc))
            return False
        return True

    def delete_sheet(self, name: str) -> bool:
        """Delete ``name`` via ``WorkbookBridge``, respecting the last-sheet guard."""
        try:
            self._bridge.delete_sheet(name)
        except ValueError as exc:
            self.status_message.emit(str(exc))
            return False
        return True

    def duplicate_sheet(self, name: str | None = None) -> str:
        """Duplicate ``name`` (or active sheet) and switch to the clone."""
        try:
            return self._bridge.duplicate_sheet(name, switch=True)
        except ValueError as exc:
            self.status_message.emit(str(exc))
            return ""

    def _move_sheet_relative(self, name: str | None, delta: int) -> bool:
        target = name if name is not None else self._bridge.active_sheet()
        vis = self._bridge.visible_sheet_names()
        all_sheets = self._bridge.sheet_names()
        vis_idx = next((i for i, s in enumerate(vis) if s.lower() == target.lower()), -1)
        if vis_idx < 0:
            return False
        neighbor_idx = vis_idx + delta
        if neighbor_idx < 0 or neighbor_idx >= len(vis):
            return False
        neighbor = vis[neighbor_idx]
        target_all_idx = next(
            (i for i, s in enumerate(all_sheets) if s.lower() == neighbor.lower()),
            -1,
        )
        if target_all_idx < 0:
            return False
        try:
            self._bridge.move_sheet(target_all_idx, sheet=target)
        except ValueError as exc:
            self.status_message.emit(str(exc))
            return False
        return True

    def move_sheet_left(self, name: str | None = None) -> bool:
        """Move worksheet one visible tab position left."""
        return self._move_sheet_relative(name, -1)

    def move_sheet_right(self, name: str | None = None) -> bool:
        """Move worksheet one visible tab position right."""
        return self._move_sheet_relative(name, 1)

    def set_tab_color(self, color_rgb: int | None, name: str | None = None) -> bool:
        """Set or clear custom tab color on ``name`` (or active sheet)."""
        target = name if name is not None else self._bridge.active_sheet()
        try:
            self._bridge.set_tab_color(color_rgb, sheet=target)
        except ValueError as exc:
            self.status_message.emit(str(exc))
            return False
        return True

    def hide_sheet(self, name: str | None = None) -> bool:
        """Hide ``name`` (or active sheet) via ``WorkbookBridge``."""
        target = name if name is not None else self._bridge.active_sheet()
        try:
            self._bridge.set_sheet_visibility("hidden", sheet=target)
        except ValueError as exc:
            self.status_message.emit(str(exc))
            return False
        return True

    def unhide_sheet(self, name: str) -> bool:
        """Unhide ``name`` and make it the active worksheet."""
        try:
            self._bridge.set_sheet_visibility("visible", sheet=name)
            self._bridge.set_active_sheet(name)
        except ValueError as exc:
            self.status_message.emit(str(exc))
            return False
        return True

    def unhide_sheet_dialog(
        self, hidden_sheets: list[str] | None = None
    ) -> QInputDialog | None:
        """Open a non-blocking picker dialog to unhide a hidden worksheet."""
        candidates = (
            list(hidden_sheets)
            if hidden_sheets is not None
            else [
                s
                for s in self._bridge.sheet_names()
                if self._bridge.get_sheet_visibility(s) == "hidden"
            ]
        )
        if not candidates:
            return None
        stale = self._unhide_dialog
        self._unhide_dialog = None
        if stale is not None:
            try:
                stale.close()
                stale.deleteLater()
            except RuntimeError:
                pass
        dlg = QInputDialog(self)
        dlg.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        dlg.setWindowTitle(t("tabs.unhide_title", lang=self._lang))
        dlg.setLabelText(t("tabs.unhide_prompt", lang=self._lang))
        dlg.setComboBoxItems(candidates)
        dlg.setComboBoxEditable(False)
        dlg.accepted.connect(lambda: self.unhide_sheet(dlg.textValue()))
        dlg.destroyed.connect(
            lambda _obj=None, d=dlg: (
                setattr(self, "_unhide_dialog", None)
                if self._unhide_dialog is d
                else None
            )
        )
        self._unhide_dialog = dlg
        dlg.show()
        return dlg

    def apply_language(self, lang: str) -> None:
        """Retranslate SheetTabBar button tooltips cleanly."""
        self._lang = normalize_language(lang)
        self.scroll_prev_btn.setToolTip(t("tabs.prev_tip", lang=self._lang))
        self.scroll_next_btn.setToolTip(t("tabs.next_tip", lang=self._lang))
        self.add_sheet_button.setToolTip(t("tabs.add_tip", lang=self._lang))

    def tab_button(self, name: str) -> QToolButton | None:
        """Return the ``QToolButton`` corresponding to ``name`` (case-insensitive)."""
        target = name.lower()
        for key, btn in self._tab_buttons.items():
            if key.lower() == target:
                return btn
        return None
