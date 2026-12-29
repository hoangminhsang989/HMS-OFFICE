"""Built-in Excel Cell Styles presets and popup menu builder."""

from __future__ import annotations

from collections.abc import Callable
from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QAction, QColor, QIcon, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QGridLayout,
    QLabel,
    QMenu,
    QToolButton,
    QVBoxLayout,
    QWidget,
    QWidgetAction,
)

from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.theme import HEADER_BG_COLOR, SUBTLE_TEXT_COLOR

# Subset of core built-in Excel Cell Style presets (Home -> Styles -> Cell Styles)
CELL_STYLE_PRESETS: dict[str, dict[str, Any]] = {
    "Normal": {
        "font": {
            "name": "Calibri",
            "size": 11.0,
            "bold": False,
            "italic": False,
            "underline": "none",
            "color_rgb": None,
        },
        "fill": {"pattern": "none", "fg_rgb": None, "bg_rgb": None},
        "borders": {
            "top": {"line_style": "none", "weight": "thin", "color_rgb": None},
            "bottom": {"line_style": "none", "weight": "thin", "color_rgb": None},
            "left": {"line_style": "none", "weight": "thin", "color_rgb": None},
            "right": {"line_style": "none", "weight": "thin", "color_rgb": None},
        },
        "num_format": "General",
    },
    "Good": {
        "fill": {"pattern": "solid", "fg_rgb": 0xC6EFCE, "bg_rgb": None},
        "font": {"color_rgb": 0x006100, "bold": False, "italic": False},
    },
    "Bad": {
        "fill": {"pattern": "solid", "fg_rgb": 0xFFC7CE, "bg_rgb": None},
        "font": {"color_rgb": 0x9C0006, "bold": False, "italic": False},
    },
    "Neutral": {
        "fill": {"pattern": "solid", "fg_rgb": 0xFFEB9C, "bg_rgb": None},
        "font": {"color_rgb": 0x9C6500, "bold": False, "italic": False},
    },
    "Calculation": {
        "fill": {"pattern": "solid", "fg_rgb": 0xF2F2F2, "bg_rgb": None},
        "font": {"color_rgb": 0xFA7D00, "bold": True},
        "borders": {
            "top": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x7F7F7F},
            "bottom": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x7F7F7F},
            "left": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x7F7F7F},
            "right": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x7F7F7F},
        },
    },
    "Note": {
        "fill": {"pattern": "solid", "fg_rgb": 0xFFFFCC, "bg_rgb": None},
        "font": {"color_rgb": 0x000000},
        "borders": {
            "top": {"line_style": "continuous", "weight": "thin", "color_rgb": 0xB2B2B2},
            "bottom": {"line_style": "continuous", "weight": "thin", "color_rgb": 0xB2B2B2},
            "left": {"line_style": "continuous", "weight": "thin", "color_rgb": 0xB2B2B2},
            "right": {"line_style": "continuous", "weight": "thin", "color_rgb": 0xB2B2B2},
        },
    },
    "Warning Text": {
        "font": {"color_rgb": 0xFF0000, "bold": False},
    },
    "Explanatory Text": {
        "font": {"color_rgb": 0x7F7F7F, "italic": True},
    },
    "Title": {
        "font": {"size": 18.0, "bold": True, "color_rgb": 0x44546A},
    },
    "Heading 1": {
        "font": {"size": 15.0, "bold": True, "color_rgb": 0x44546A},
        "borders": {
            "bottom": {"line_style": "continuous", "weight": "thick", "color_rgb": 0x4472C4},
        },
    },
    "Heading 2": {
        "font": {"size": 13.0, "bold": True, "color_rgb": 0x44546A},
        "borders": {
            "bottom": {"line_style": "continuous", "weight": "thick", "color_rgb": 0xA5A5A5},
        },
    },
    "Heading 3": {
        "font": {"size": 11.0, "bold": True, "color_rgb": 0x44546A},
        "borders": {
            "bottom": {"line_style": "continuous", "weight": "thin", "color_rgb": 0xB4C6E7},
        },
    },
    "Heading 4": {
        "font": {"size": 11.0, "bold": True, "color_rgb": 0x44546A},
    },
    "Input": {
        "fill": {"pattern": "solid", "fg_rgb": 0xFFCC99, "bg_rgb": None},
        "font": {"color_rgb": 0x3F3F76},
        "borders": {
            "top": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x7F7F7F},
            "bottom": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x7F7F7F},
            "left": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x7F7F7F},
            "right": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x7F7F7F},
        },
    },
    "Output": {
        "fill": {"pattern": "solid", "fg_rgb": 0xF2F2F2, "bg_rgb": None},
        "font": {"color_rgb": 0x3F3F3F, "bold": True},
        "borders": {
            "top": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x3F3F3F},
            "bottom": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x3F3F3F},
            "left": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x3F3F3F},
            "right": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x3F3F3F},
        },
    },
    "Check Cell": {
        "fill": {"pattern": "solid", "fg_rgb": 0xA5A5A5, "bg_rgb": None},
        "font": {"color_rgb": 0xFFFFFF, "bold": True},
        "borders": {
            "top": {"line_style": "double", "weight": "thin", "color_rgb": 0x3F3F3F},
            "bottom": {"line_style": "double", "weight": "thin", "color_rgb": 0x3F3F3F},
            "left": {"line_style": "double", "weight": "thin", "color_rgb": 0x3F3F3F},
            "right": {"line_style": "double", "weight": "thin", "color_rgb": 0x3F3F3F},
        },
    },
    "Total": {
        "font": {"bold": True, "color_rgb": 0x000000},
        "borders": {
            "top": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x4472C4},
            "bottom": {"line_style": "double", "weight": "thin", "color_rgb": 0x4472C4},
        },
    },
    "20% - Accent1": {
        "fill": {"pattern": "solid", "fg_rgb": 0xD9E1F2, "bg_rgb": None},
        "font": {"color_rgb": 0x000000},
    },
    "20% - Accent2": {
        "fill": {"pattern": "solid", "fg_rgb": 0xFCE4D6, "bg_rgb": None},
        "font": {"color_rgb": 0x000000},
    },
    "Accent1": {
        "fill": {"pattern": "solid", "fg_rgb": 0x4472C4, "bg_rgb": None},
        "font": {"color_rgb": 0xFFFFFF},
    },
    "Accent2": {
        "fill": {"pattern": "solid", "fg_rgb": 0xED7D31, "bg_rgb": None},
        "font": {"color_rgb": 0xFFFFFF},
    },
    "Accent3": {
        "fill": {"pattern": "solid", "fg_rgb": 0xA5A5A5, "bg_rgb": None},
        "font": {"color_rgb": 0xFFFFFF},
    },
    "Accent4": {
        "fill": {"pattern": "solid", "fg_rgb": 0xFFC000, "bg_rgb": None},
        "font": {"color_rgb": 0x000000},
    },
    "Accent5": {
        "fill": {"pattern": "solid", "fg_rgb": 0x5B9BD5, "bg_rgb": None},
        "font": {"color_rgb": 0xFFFFFF},
    },
    "Accent6": {
        "fill": {"pattern": "solid", "fg_rgb": 0x70AD47, "bg_rgb": None},
        "font": {"color_rgb": 0xFFFFFF},
    },
    "Currency": {
        "num_format": "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)",
    },
    "Comma": {
        "num_format": "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)",
    },
    "Percent": {
        "num_format": "0%",
    },
}

_GALLERY_SECTIONS: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("Good, Bad and Neutral", ("Normal", "Bad", "Good", "Neutral")),
    (
        "Data and Model",
        ("Calculation", "Check Cell", "Explanatory Text", "Input", "Note", "Output", "Warning Text"),
    ),
    ("Titles and Headings", ("Heading 1", "Heading 2", "Heading 3", "Heading 4", "Title", "Total")),
    (
        "Themed Cell Styles",
        ("20% - Accent1", "20% - Accent2", "Accent1", "Accent2", "Accent3", "Accent4", "Accent5", "Accent6"),
    ),
    ("Number Format", ("Comma", "Currency", "Percent")),
)


def _tile_stylesheet(name: str, patch: dict[str, Any]) -> str:
    fill_rgb = patch.get("fill", {}).get("fg_rgb")
    bg_hex = f"#{(fill_rgb & 0xFFFFFF):06X}" if isinstance(fill_rgb, int) else "#FFFFFF"
    font_cfg = patch.get("font", {})
    fg_rgb = font_cfg.get("color_rgb")
    fg_hex = f"#{(fg_rgb & 0xFFFFFF):06X}" if isinstance(fg_rgb, int) else "#1F1F1F"
    weight = "bold" if font_cfg.get("bold") else "normal"
    fstyle = "italic" if font_cfg.get("italic") else "normal"
    b_cfg = patch.get("borders", {})
    top_cfg = b_cfg.get("top")
    bot_cfg = b_cfg.get("bottom")
    left_cfg = b_cfg.get("left")
    border_top = (
        f"border-top: 1px solid #{int(top_cfg.get('color_rgb') or 0x9CA3AF) & 0xFFFFFF:06X};"
        if top_cfg and top_cfg.get("line_style") != "none"
        else ""
    )
    if bot_cfg and bot_cfg.get("line_style") != "none":
        b_col = f"#{int(bot_cfg.get('color_rgb') or 0x4472C4) & 0xFFFFFF:06X}"
        bw = "3px double" if bot_cfg.get("line_style") == "double" else "2px solid"
        border_bot = f"border-bottom: {bw} {b_col};"
    else:
        border_bot = ""
    has_box = bool(left_cfg and left_cfg.get("line_style") != "none")
    base_b = "1px solid #CBD5E1" if has_box else "1px solid #E5E7EB"
    return (
        f"QToolButton {{ background-color: {bg_hex}; color: {fg_hex}; font-weight: {weight};"
        f"  font-style: {fstyle}; font-size: 8.5pt; border: {base_b}; border-radius: 2px;"
        f"  {border_top} {border_bot} padding: 3px 6px; text-align: left; }}"
        "QToolButton:hover { border: 2px solid #087F5B; }"
    )


def _make_swatch_icon(patch: dict[str, Any]) -> QIcon:
    pm = QPixmap(14, 14)
    pm.fill(QColor("#FFFFFF"))
    painter = QPainter(pm)
    fill_rgb = patch.get("fill", {}).get("fg_rgb")
    if isinstance(fill_rgb, int):
        painter.fillRect(1, 1, 12, 12, QColor((fill_rgb >> 16) & 0xFF, (fill_rgb >> 8) & 0xFF, fill_rgb & 0xFF))
    painter.setPen(QPen(QColor("#CBD5E1"), 1))
    painter.drawRect(0, 0, 13, 13)
    font_rgb = patch.get("font", {}).get("color_rgb")
    if isinstance(font_rgb, int):
        painter.setPen(QColor((font_rgb >> 16) & 0xFF, (font_rgb >> 8) & 0xFF, font_rgb & 0xFF))
        painter.drawText(pm.rect(), 0x84, "A")
    painter.end()
    return QIcon(pm)


def build_cell_styles_menu(
    parent: QWidget,
    on_select: Callable[[str], None],
    on_hover: Callable[[dict[str, Any]], None] | None = None,
    on_hide: Callable[[], None] | None = None,
) -> QMenu:
    """Create the Home -> Cell Styles 4-column visual tile gallery with live hover preview."""
    menu = QMenu("Cell Styles", parent)
    menu.setObjectName("cell_styles_gallery_menu")

    container = QWidget(menu)
    root = QVBoxLayout(container)
    root.setContentsMargins(8, 6, 8, 8)
    root.setSpacing(6)

    for sec_title, names in _GALLERY_SECTIONS:
        hdr = QLabel(sec_title, container)
        hdr.setStyleSheet(
            f"background-color: {HEADER_BG_COLOR}; color: {SUBTLE_TEXT_COLOR};"
            " font-weight: 600; font-size: 8.5pt; padding: 3px 6px; border-radius: 2px;"
        )
        root.addWidget(hdr)
        grid = QGridLayout()
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setSpacing(4)
        for idx, name in enumerate(names):
            patch = CELL_STYLE_PRESETS[name]
            btn = QToolButton(container)
            btn.setText(name)
            btn.setToolTip(name)
            btn.setFixedSize(112, 27)
            btn.setStyleSheet(_tile_stylesheet(name, patch))
            btn.clicked.connect(lambda _c=False, n=name, _m=menu: (_m.close(), on_select(n)))
            if on_hover is not None:
                orig_enter = btn.enterEvent

                def _enter(ev, p=patch, orig=orig_enter) -> None:
                    on_hover(p)
                    orig(ev)

                btn.enterEvent = _enter  # type: ignore[method-assign]
            grid.addWidget(btn, idx // 4, idx % 4)
        root.addLayout(grid)

    wa = QWidgetAction(menu)
    wa.setDefaultWidget(container)
    menu.addAction(wa)

    # Preserve named QActions silently for script/test action-list lookups
    for name, patch in CELL_STYLE_PRESETS.items():
        act = QAction(_make_swatch_icon(patch), name, menu)
        act.setVisible(False)
        act.triggered.connect(lambda _checked=False, n=name: on_select(n))
        if on_hover is not None:
            act.hovered.connect(lambda p=patch: on_hover(p))
        menu.addAction(act)

    if on_hide is not None:
        menu.aboutToHide.connect(on_hide)
    return menu


def apply_preset_to_selection(bridge: WorkbookBridge, preset_name: str) -> str:
    """Apply a built-in Excel Cell Style preset to the current selection."""
    patch = CELL_STYLE_PRESETS.get(preset_name)
    if patch is None:
        raise ValueError(f"Unknown cell style preset: {preset_name}")
    bridge.apply_style_ranges(bridge.selection_ranges(), patch)
    return preset_name
