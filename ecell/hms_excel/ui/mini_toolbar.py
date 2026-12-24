"""Excel-style floating Mini Formatting Toolbar displayed above cell right-click menus."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import QPoint, QRect, QSignalBlocker, QSize, Qt, Signal
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QFrame,
    QHBoxLayout,
    QMenu,
    QToolButton,
    QWidget,
)

from hms_excel.ui.color_gallery import populate_excel_color_menu
from hms_excel.ui.theme import ThemePalette, get_palette


class MiniFormattingToolbar(QFrame):
    """Compact two-row floating formatting strip anchored above the cell context menu."""

    command_requested = Signal(str)
    font_family_changed = Signal(str)
    font_size_changed = Signal(float)
    font_color_selected = Signal(object)
    fill_color_selected = Signal(object)
    border_command_requested = Signal(str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(
            parent,
            Qt.WindowType.Tool | Qt.WindowType.FramelessWindowHint | Qt.WindowType.WindowDoesNotAcceptFocus,
        )
        self.setObjectName("mini_formatting_toolbar")
        self.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating, True)
        self._palette: ThemePalette = get_palette()
        self._active_sub_menu: QMenu | None = None
        self._current_font_color: int | None = None
        self._current_fill_color: int | None = None

        root = QHBoxLayout(self)
        root.setContentsMargins(6, 4, 6, 4)
        root.setSpacing(3)

        self.font_family_combo = QComboBox(self)
        self.font_family_combo.setObjectName("mini_tb_font_family")
        self.font_family_combo.setFixedWidth(96)
        self.font_family_combo.setFixedHeight(22)
        for fam in ("Calibri", "Segoe UI", "Arial", "Times New Roman", "Consolas", "Tahoma", "Verdana"):
            self.font_family_combo.addItem(fam)
        self.font_family_combo.currentTextChanged.connect(self.font_family_changed.emit)
        root.addWidget(self.font_family_combo)

        self.font_size_combo = QComboBox(self)
        self.font_size_combo.setObjectName("mini_tb_font_size")
        self.font_size_combo.setFixedWidth(48)
        self.font_size_combo.setFixedHeight(22)
        for sz in (8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36):
            self.font_size_combo.addItem(str(sz), float(sz))
        self.font_size_combo.currentIndexChanged.connect(self._on_size_changed)
        root.addWidget(self.font_size_combo)

        self.bold_btn = self._make_btn("B", "Bold (Ctrl+B)", "format.bold", checkable=True, bold=True)
        self.italic_btn = self._make_btn("I", "Italic (Ctrl+I)", "format.italic", checkable=True, italic=True)
        self.underline_btn = self._make_btn(
            "U", "Underline (Ctrl+U)", "format.underline", checkable=True, underline=True
        )
        root.addWidget(self.bold_btn)
        root.addWidget(self.italic_btn)
        root.addWidget(self.underline_btn)

        self.borders_btn = self._make_btn("⊞", "Borders", "", checkable=False)
        self.borders_btn.setObjectName("mini_tb_borders")
        self.borders_btn.clicked.connect(self._open_borders_menu)
        root.addWidget(self.borders_btn)

        self.fill_color_btn = self._make_btn("Fill", "Fill Color", "", checkable=False)
        self.fill_color_btn.setObjectName("mini_tb_fill_color")
        self.fill_color_btn.setFixedWidth(34)
        self.fill_color_btn.clicked.connect(self._open_fill_color_menu)
        root.addWidget(self.fill_color_btn)

        self.font_color_btn = self._make_btn("A", "Font Color", "", checkable=False, bold=True)
        self.font_color_btn.setObjectName("mini_tb_font_color")
        self.font_color_btn.clicked.connect(self._open_font_color_menu)
        root.addWidget(self.font_color_btn)

        self.merge_btn = self._make_btn("Merge", "Merge & Center", "format.merge_center")
        self.merge_btn.setFixedWidth(44)
        self.percent_btn = self._make_btn("%", "Percent Style", "format.number_percent")
        self.format_painter_btn = self._make_btn("🖌", "Format Painter", "format.painter", checkable=True)
        root.addWidget(self.merge_btn)
        root.addWidget(self.percent_btn)
        root.addWidget(self.format_painter_btn)

        self.apply_theme(self._palette)
        self.adjustSize()

    def _make_btn(
        self,
        text: str,
        tooltip: str,
        cmd_id: str,
        *,
        checkable: bool = False,
        bold: bool = False,
        italic: bool = False,
        underline: bool = False,
    ) -> QToolButton:
        btn = QToolButton(self)
        btn.setText(text)
        btn.setToolTip(tooltip)
        btn.setCheckable(checkable)
        btn.setFixedSize(24, 22)
        btn.setIconSize(QSize(14, 14))
        btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        f = btn.font()
        f.setBold(bold)
        f.setItalic(italic)
        f.setUnderline(underline)
        btn.setFont(f)
        if cmd_id:
            btn.setObjectName("mini_tb_" + cmd_id.replace(".", "_"))
            btn.clicked.connect(lambda _c=False, cid=cmd_id: self.command_requested.emit(cid))
        return btn

    def _on_size_changed(self, idx: int) -> None:
        val = self.font_size_combo.itemData(idx)
        if val is not None:
            self.font_size_changed.emit(float(val))

    def _popup_sub_menu(self, menu: QMenu, anchor: QToolButton) -> None:
        if self._active_sub_menu is not None:
            try:
                self._active_sub_menu.close()
            except RuntimeError:
                pass
        menu.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        self._active_sub_menu = menu
        menu.destroyed.connect(lambda _o=None, m=menu: self._clear_sub_menu(m))
        menu.popup(anchor.mapToGlobal(QPoint(0, anchor.height())))

    def _clear_sub_menu(self, menu: QMenu) -> None:
        if self._active_sub_menu is menu:
            self._active_sub_menu = None

    def _open_borders_menu(self) -> None:
        menu = QMenu(self)
        for label, preset in (
            ("All Borders", "all"),
            ("Outside Borders", "outside"),
            ("Bottom Border", "bottom"),
            ("Top and Bottom Border", "top_bottom"),
            ("No Border", "none"),
        ):
            act = menu.addAction(label)
            act.triggered.connect(lambda _c=False, p=preset: self.border_command_requested.emit(p))
        self._popup_sub_menu(menu, self.borders_btn)

    def _open_fill_color_menu(self) -> None:
        menu = QMenu(self)
        populate_excel_color_menu(
            menu,
            active_rgb=self._current_fill_color,
            none_label="No Fill",
            on_pick=lambda rgb: self.fill_color_selected.emit(rgb),
            dialog_parent=self,
        )
        self._popup_sub_menu(menu, self.fill_color_btn)

    def _open_font_color_menu(self) -> None:
        menu = QMenu(self)
        populate_excel_color_menu(
            menu,
            active_rgb=self._current_font_color,
            none_label="Automatic",
            on_pick=lambda rgb: self.font_color_selected.emit(rgb),
            dialog_parent=self,
        )
        self._popup_sub_menu(menu, self.font_color_btn)

    def sync_from_style(self, style: dict[str, Any]) -> None:
        """Reflect active cell font/fill/alignment flags without emitting signals."""
        font_blk = style.get("font") if isinstance(style.get("font"), dict) else style
        fill_blk = style.get("fill") if isinstance(style.get("fill"), dict) else style
        font_name = str(font_blk.get("name") or style.get("font_name") or "Calibri")
        font_size = float(font_blk.get("size") or style.get("font_size") or 11.0)
        with QSignalBlocker(self.font_family_combo):
            idx = self.font_family_combo.findText(font_name, Qt.MatchFlag.MatchFixedString)
            if idx < 0:
                self.font_family_combo.addItem(font_name)
                idx = self.font_family_combo.count() - 1
            self.font_family_combo.setCurrentIndex(idx)
        with QSignalBlocker(self.font_size_combo):
            best = 0
            best_diff = 1e9
            for i in range(self.font_size_combo.count()):
                val = self.font_size_combo.itemData(i)
                if val is not None and abs(float(val) - font_size) < best_diff:
                    best_diff = abs(float(val) - font_size)
                    best = i
            self.font_size_combo.setCurrentIndex(best)
        underline_val = font_blk.get("underline", style.get("underline", "none"))
        is_underline = bool(underline_val) and str(underline_val).lower() != "none"
        for btn, checked in (
            (self.bold_btn, bool(font_blk.get("bold", style.get("bold", False)))),
            (self.italic_btn, bool(font_blk.get("italic", style.get("italic", False)))),
            (self.underline_btn, is_underline),
        ):
            with QSignalBlocker(btn):
                btn.setChecked(checked)
        self._current_font_color = font_blk.get("color_rgb", style.get("font_color"))
        pat = str(fill_blk.get("pattern", "solid")).lower()
        self._current_fill_color = (
            fill_blk.get("fg_rgb", style.get("fill_color")) if pat != "none" else None
        )

    def show_near_point(self, global_pos: QPoint, *, avoid_rect: QRect | None = None) -> None:
        """Position toolbar cleanly above ``global_pos`` (clamped to screen bounds)."""
        self.adjustSize()
        x = global_pos.x()
        y = global_pos.y() - self.height() - 8
        screen = QApplication.screenAt(global_pos) or QApplication.primaryScreen()
        if screen is not None:
            avail = screen.availableGeometry()
            if y < avail.top():
                y = (avoid_rect.bottom() + 6) if avoid_rect is not None else (global_pos.y() + 8)
            x = max(avail.left(), min(avail.right() - self.width(), x))
            y = max(avail.top(), min(avail.bottom() - self.height(), y))
        self.move(x, y)
        self.show()
        self.raise_()

    def hide_toolbar(self) -> None:
        if self._active_sub_menu is not None:
            try:
                self._active_sub_menu.close()
            except RuntimeError:
                pass
            self._active_sub_menu = None
        self.hide()

    def apply_theme(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.setStyleSheet(
            f"QFrame#mini_formatting_toolbar {{ background-color: {palette.mini_toolbar_bg};"
            f" border: 1px solid {palette.mini_toolbar_border}; border-radius: 4px; }}"
            f"QComboBox {{ background-color: {palette.control_bg}; color: {palette.cell_text};"
            f" border: 1px solid {palette.control_border}; border-radius: 2px; padding: 1px 4px; font-size: 8.5pt; }}"
            f"QToolButton {{ background: transparent; color: {palette.cell_text};"
            " border: 1px solid transparent; border-radius: 2px; padding: 1px; }"
            f"QToolButton:hover {{ background-color: {palette.accent_tint}; border-color: {palette.header_active_bg}; }}"
            f"QToolButton:checked, QToolButton:pressed {{ background-color: {palette.header_active_bg}; border-color: {palette.accent}; }}"
        )
