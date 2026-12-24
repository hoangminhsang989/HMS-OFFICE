"""Office16-styled Excel Theme & Standard Color picker gallery for Ribbon split menus."""

from __future__ import annotations

from collections.abc import Callable

from PySide6.QtCore import QSize, Qt
from PySide6.QtGui import QColor, QIcon, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QColorDialog,
    QGridLayout,
    QLabel,
    QMenu,
    QToolButton,
    QVBoxLayout,
    QWidget,
    QWidgetAction,
)

from hms_excel.i18n import get_language, tr
from hms_excel.ui import theme as _ui_theme
from hms_excel.ui.theme import CELL_TEXT_COLOR, GRID_LINE_COLOR, HEADER_BG_COLOR

_THEME_ROWS: tuple[tuple[tuple[str, int], ...], ...] = (
    (
        ("White", 0xFFFFFF),
        ("Black", 0x000000),
        ("Light Gray", 0xE7E6E6),
        ("Dark Blue-Gray", 0x44546A),
        ("Blue", 0x4472C4),
        ("Orange", 0xED7D31),
        ("Gray", 0xA5A5A5),
        ("Gold", 0xFFC000),
        ("Sky Blue", 0x5B9BD5),
        ("Green", 0x70AD47),
    ),
    (
        ("White -5%", 0xF2F2F2),
        ("Black +50%", 0x7F7F7F),
        ("Gray -10%", 0xD0CECE),
        ("Blue-Gray +80%", 0xD6DCE4),
        ("Blue +80%", 0xD9E1F2),
        ("Orange +80%", 0xFCE4D6),
        ("Gray +80%", 0xEDEDED),
        ("Gold +80%", 0xFFF2CC),
        ("Sky Blue +80%", 0xDDEBF7),
        ("Green +80%", 0xE2EFDA),
    ),
    (
        ("White -15%", 0xD9D9D9),
        ("Black +35%", 0x595959),
        ("Gray -25%", 0xAEAAAA),
        ("Blue-Gray +60%", 0xACB9CA),
        ("Blue +60%", 0xB4C6E7),
        ("Orange +60%", 0xF8CBAD),
        ("Gray +60%", 0xDBDBDB),
        ("Gold +60%", 0xFFE699),
        ("Sky Blue +60%", 0xBDD7EE),
        ("Green +60%", 0xC6E0B4),
    ),
    (
        ("White -25%", 0xBFBFBF),
        ("Black +25%", 0x3F3F3F),
        ("Gray -50%", 0x757171),
        ("Blue-Gray +40%", 0x8497B0),
        ("Blue +40%", 0x8EA9DB),
        ("Orange +40%", 0xF4B084),
        ("Gray +40%", 0xC9C9C9),
        ("Gold +40%", 0xFFD966),
        ("Sky Blue +40%", 0x9BC2E6),
        ("Green +40%", 0xA9D08E),
    ),
    (
        ("White -35%", 0xA6A6A6),
        ("Black +15%", 0x262626),
        ("Gray -75%", 0x3A3838),
        ("Blue-Gray -25%", 0x333F4F),
        ("Blue -25%", 0x305496),
        ("Orange -25%", 0xC65911),
        ("Gray -25%", 0x7B7B7B),
        ("Gold -25%", 0xBF8F00),
        ("Sky Blue -25%", 0x2F75B5),
        ("Green -25%", 0x548235),
    ),
    (
        ("White -50%", 0x808080),
        ("Black +5%", 0x0D0D0D),
        ("Gray -90%", 0x161616),
        ("Blue-Gray -50%", 0x222B35),
        ("Blue -50%", 0x203764),
        ("Orange -50%", 0x833C0C),
        ("Gray -50%", 0x525252),
        ("Gold -50%", 0x806000),
        ("Sky Blue -50%", 0x1F4E78),
        ("Green -50%", 0x375623),
    ),
)

_STANDARD_SWATCHES: tuple[tuple[str, int], ...] = (
    ("Dark Red", 0xC00000),
    ("Red", 0xFF0000),
    ("Orange", 0xFFC000),
    ("Yellow", 0xFFFF00),
    ("Light Green", 0x92D050),
    ("Green", 0x00B050),
    ("Light Blue", 0x00B0F0),
    ("Blue", 0x0070C0),
    ("Dark Blue", 0x002060),
    ("Purple", 0x7030A0),
)


def _swatch_icon(rgb: int, selected: bool) -> QIcon:
    pix = QPixmap(16, 16)
    pix.fill(Qt.GlobalColor.transparent)
    p = QPainter(pix)
    try:
        col = QColor((rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF)
        p.fillRect(1, 1, 14, 14, col)
        border = QColor("#217346") if selected else QColor("#B4B4B4")
        p.setPen(QPen(border, 2.0 if selected else 1.0))
        p.drawRect(1, 1, 13, 13)
    finally:
        p.end()
    return QIcon(pix)


def populate_excel_color_menu(
    menu: QMenu,
    *,
    active_rgb: int | None,
    none_label: str,
    on_pick: Callable[[int | None], None],
    dialog_parent: QWidget | None = None,
    lang: str | None = None,
) -> None:
    """Populate ``menu`` with Excel Theme/Standard swatch grid, reset action, and custom color picker."""
    eff_lang = lang or get_language()
    container = QWidget(menu)
    root = QVBoxLayout(container)
    root.setContentsMargins(6, 5, 6, 4)
    root.setSpacing(4)

    def _add_hdr(text: str) -> None:
        lbl = QLabel(text, container)
        lbl.setStyleSheet(
            f"background: {_ui_theme.HEADER_BG_COLOR}; color: {_ui_theme.CELL_TEXT_COLOR};"
            " font-weight: 600; font-size: 8.5pt; padding: 2px 4px;"
        )
        root.addWidget(lbl)

    def _add_grid(rows: tuple[tuple[tuple[str, int], ...], ...]) -> None:
        grid = QGridLayout()
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setHorizontalSpacing(2)
        grid.setVerticalSpacing(2)
        for r_idx, row in enumerate(rows):
            for c_idx, (name, rgb) in enumerate(row):
                btn = QToolButton(container)
                btn.setFixedSize(18, 18)
                btn.setIconSize(QSize(16, 16))
                btn.setIcon(_swatch_icon(rgb, selected=(active_rgb == rgb)))
                btn.setToolTip(f"{name} (#{rgb:06X})")
                btn.setStyleSheet(
                    "QToolButton { border: none; padding: 0px; background: transparent; }"
                    f"QToolButton:hover {{ border: 1px solid {_ui_theme.GRID_LINE_COLOR}; }}"
                )
                btn.clicked.connect(
                    lambda _c=False, cval=rgb, m=menu: (m.close(), on_pick(cval))
                )
                grid.addWidget(btn, r_idx, c_idx)
        root.addLayout(grid)

    _add_hdr(tr("Màu chủ đề", "Theme Colors", "테마 색", lang=eff_lang))
    _add_grid(_THEME_ROWS)
    _add_hdr(tr("Màu chuẩn", "Standard Colors", "표준 색", lang=eff_lang))
    _add_grid((_STANDARD_SWATCHES,))

    wa = QWidgetAction(menu)
    wa.setDefaultWidget(container)
    menu.addAction(wa)
    menu.addSeparator()

    none_act = menu.addAction(none_label)
    none_act.setCheckable(True)
    none_act.setChecked(active_rgb is None)
    none_act.triggered.connect(lambda: on_pick(None))

    def _pick_custom() -> None:
        init_rgb = active_rgb if active_rgb is not None else 0x217346
        init_color = QColor((init_rgb >> 16) & 0xFF, (init_rgb >> 8) & 0xFF, init_rgb & 0xFF)
        chosen = QColorDialog.getColor(
            init_color, dialog_parent, tr("Màu tùy chọn", "Custom Color", "사용자 지정 색", lang=eff_lang)
        )
        if chosen.isValid():
            val = (chosen.red() << 16) | (chosen.green() << 8) | chosen.blue()
            on_pick(val)

    more_act = menu.addAction(tr("Thêm màu...", "More Colors...", "다른 색...", lang=eff_lang))
    more_act.triggered.connect(_pick_custom)
