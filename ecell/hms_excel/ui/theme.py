"""Excel Office16 theme tokens and runtime palette switcher for HMS-ECELL UI widgets."""

from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtGui import QColor, QFont


@dataclass(frozen=True, slots=True)
class ThemePalette:
    """Complete Office theme palette for Ribbon, Grid, Tabs, Formula Bar, Status Bar, Backstage."""

    name: str
    label: str
    accent: str
    accent_dark: str
    accent_hover: str
    accent_tint: str
    ribbon_header_bg: str
    ribbon_header_hover: str
    ribbon_header_fg: str
    ribbon_active_tab_bg: str
    ribbon_active_tab_fg: str
    ribbon_body_bg: str
    control_bg: str
    control_border: str
    grid_bg: str
    grid_line: str
    header_bg: str
    header_border: str
    header_text: str
    header_active_bg: str
    header_active_text: str
    corner_triangle: str
    selection_border: str
    selection_fill_rgba: tuple[int, int, int, int]
    fill_preview_border: str
    cell_text: str
    formula_bg: str
    formula_border: str
    subtle_text: str
    scrollbar_handle: str
    scrollbar_handle_hover: str
    scrollbar_handle_pressed: str
    mini_toolbar_bg: str
    mini_toolbar_border: str
    is_dark: bool = False


THEME_PALETTES: dict[str, ThemePalette] = {
    "colorful": ThemePalette(
        name="colorful",
        label="Colorful",
        accent="#087F5B",
        accent_dark="#065F44",
        accent_hover="#0A9A6E",
        accent_tint="#E0F3EC",
        ribbon_header_bg="#087F5B",
        ribbon_header_hover="#065F44",
        ribbon_header_fg="#FFFFFF",
        ribbon_active_tab_bg="#F3F2F1",
        ribbon_active_tab_fg="#087F5B",
        ribbon_body_bg="#F3F2F1",
        control_bg="#FFFFFF",
        control_border="#D4D4D4",
        grid_bg="#FFFFFF",
        grid_line="#D4D4D4",
        header_bg="#F3F2F1",
        header_border="#D4D4D4",
        header_text="#323130",
        header_active_bg="#BFE5D8",
        header_active_text="#087F5B",
        corner_triangle="#8A8A8A",
        selection_border="#087F5B",
        selection_fill_rgba=(8, 127, 91, 28),
        fill_preview_border="#087F5B",
        cell_text="#1F1F1F",
        formula_bg="#FFFFFF",
        formula_border="#D1D1D1",
        subtle_text="#605E5C",
        scrollbar_handle="#C1C0BF",
        scrollbar_handle_hover="#8E8D8B",
        scrollbar_handle_pressed="#605E5C",
        mini_toolbar_bg="#FFFFFF",
        mini_toolbar_border="#C8C6C4",
        is_dark=False,
    ),
    "white": ThemePalette(
        name="white",
        label="White",
        accent="#087F5B",
        accent_dark="#065F44",
        accent_hover="#0A9A6E",
        accent_tint="#E0F3EC",
        ribbon_header_bg="#FFFFFF",
        ribbon_header_hover="#E0F3EC",
        ribbon_header_fg="#087F5B",
        ribbon_active_tab_bg="#F8F8F8",
        ribbon_active_tab_fg="#087F5B",
        ribbon_body_bg="#F8F8F8",
        control_bg="#FFFFFF",
        control_border="#D4D4D4",
        grid_bg="#FFFFFF",
        grid_line="#E1DFDD",
        header_bg="#FAFAFA",
        header_border="#D4D4D4",
        header_text="#323130",
        header_active_bg="#BFE5D8",
        header_active_text="#087F5B",
        corner_triangle="#8A8A8A",
        selection_border="#087F5B",
        selection_fill_rgba=(8, 127, 91, 24),
        fill_preview_border="#087F5B",
        cell_text="#1F1F1F",
        formula_bg="#FFFFFF",
        formula_border="#D1D1D1",
        subtle_text="#605E5C",
        scrollbar_handle="#C1C0BF",
        scrollbar_handle_hover="#8E8D8B",
        scrollbar_handle_pressed="#605E5C",
        mini_toolbar_bg="#FFFFFF",
        mini_toolbar_border="#C8C6C4",
        is_dark=False,
    ),
    "dark": ThemePalette(
        name="dark",
        label="Dark",
        accent="#087F5B",
        accent_dark="#065F44",
        accent_hover="#2D8A56",
        accent_tint="#263B2F",
        ribbon_header_bg="#1F1F1F",
        ribbon_header_hover="#333333",
        ribbon_header_fg="#F3F2F1",
        ribbon_active_tab_bg="#2B2B2B",
        ribbon_active_tab_fg="#4ADE80",
        ribbon_body_bg="#2B2B2B",
        control_bg="#323232",
        control_border="#484848",
        grid_bg="#1E1E1E",
        grid_line="#3A3A3A",
        header_bg="#252526",
        header_border="#3E3E42",
        header_text="#E1E1E1",
        header_active_bg="#264D38",
        header_active_text="#6EE7B7",
        corner_triangle="#9A9A9A",
        selection_border="#21A366",
        selection_fill_rgba=(33, 163, 102, 48),
        fill_preview_border="#21A366",
        cell_text="#F3F2F1",
        formula_bg="#252526",
        formula_border="#454545",
        subtle_text="#B3B0AD",
        scrollbar_handle="#5A5A5A",
        scrollbar_handle_hover="#757575",
        scrollbar_handle_pressed="#9A9A9A",
        mini_toolbar_bg="#2D2D30",
        mini_toolbar_border="#484848",
        is_dark=True,
    ),
}

_ACTIVE_THEME_NAME: str = "colorful"

EXCEL_GREEN = "#087F5B"
EXCEL_GREEN_DARK = "#065F44"
EXCEL_GREEN_HOVER = "#0A9A6E"
EXCEL_GREEN_TINT = "#E0F3EC"

GRID_BG_COLOR = "#FFFFFF"
GRID_LINE_COLOR = "#D4D4D4"

HEADER_BG_COLOR = "#F3F2F1"
HEADER_BORDER_COLOR = "#D4D4D4"
HEADER_TEXT_COLOR = "#323130"
HEADER_ACTIVE_BG_COLOR = "#CFE8DF"
HEADER_ACTIVE_TEXT_COLOR = "#087F5B"
CORNER_TRIANGLE_COLOR = "#8A8A8A"

SELECTION_BORDER_COLOR = "#087F5B"
SELECTION_FILL_RGBA = (8, 127, 91, 28)
FILL_PREVIEW_BORDER_COLOR = "#087F5B"

CELL_TEXT_COLOR = "#1F1F1F"
FORMULA_BAR_BG = "#FFFFFF"
FORMULA_BAR_BORDER = "#D1D1D1"
SUBTLE_TEXT_COLOR = "#605E5C"


def normalize_theme_name(name: str | None) -> str:
    """Normalize user theme input to one of ``colorful``, ``white``, or ``dark``."""
    key = (name or "").strip().lower()
    if key in THEME_PALETTES:
        return key
    if key in ("dark gray", "black", "dark mode"):
        return "dark"
    return "colorful"


def get_theme_name() -> str:
    """Return the active Office theme key."""
    return _ACTIVE_THEME_NAME


def get_palette(name: str | None = None) -> ThemePalette:
    """Return the active or requested ``ThemePalette``."""
    key = normalize_theme_name(name) if name is not None else _ACTIVE_THEME_NAME
    return THEME_PALETTES[key]


def set_theme(name: str) -> ThemePalette:
    """Switch the active Office theme and update module-level theme tokens."""
    global _ACTIVE_THEME_NAME
    global EXCEL_GREEN, EXCEL_GREEN_DARK, EXCEL_GREEN_HOVER, EXCEL_GREEN_TINT
    global GRID_BG_COLOR, GRID_LINE_COLOR
    global HEADER_BG_COLOR, HEADER_BORDER_COLOR, HEADER_TEXT_COLOR
    global HEADER_ACTIVE_BG_COLOR, HEADER_ACTIVE_TEXT_COLOR, CORNER_TRIANGLE_COLOR
    global SELECTION_BORDER_COLOR, SELECTION_FILL_RGBA, FILL_PREVIEW_BORDER_COLOR
    global CELL_TEXT_COLOR, FORMULA_BAR_BG, FORMULA_BAR_BORDER, SUBTLE_TEXT_COLOR

    key = normalize_theme_name(name)
    _ACTIVE_THEME_NAME = key
    pal = THEME_PALETTES[key]
    EXCEL_GREEN = pal.accent
    EXCEL_GREEN_DARK = pal.accent_dark
    EXCEL_GREEN_HOVER = pal.accent_hover
    EXCEL_GREEN_TINT = pal.accent_tint
    GRID_BG_COLOR = pal.grid_bg
    GRID_LINE_COLOR = pal.grid_line
    HEADER_BG_COLOR = pal.header_bg
    HEADER_BORDER_COLOR = pal.header_border
    HEADER_TEXT_COLOR = pal.header_text
    HEADER_ACTIVE_BG_COLOR = pal.header_active_bg
    HEADER_ACTIVE_TEXT_COLOR = pal.header_active_text
    CORNER_TRIANGLE_COLOR = pal.corner_triangle
    SELECTION_BORDER_COLOR = pal.selection_border
    SELECTION_FILL_RGBA = pal.selection_fill_rgba
    FILL_PREVIEW_BORDER_COLOR = pal.fill_preview_border
    CELL_TEXT_COLOR = pal.cell_text
    FORMULA_BAR_BG = pal.formula_bg
    FORMULA_BAR_BORDER = pal.formula_border
    SUBTLE_TEXT_COLOR = pal.subtle_text
    return pal

DEFAULT_COL_WIDTH = 64.0
DEFAULT_ROW_HEIGHT = 20.0
MIN_COL_WIDTH = 14.0
MIN_ROW_HEIGHT = 12.0

ROW_HEADER_MIN_WIDTH = 46
COL_HEADER_HEIGHT = 22
FILL_HANDLE_SIZE = 6

MIN_ZOOM = 0.10
MAX_ZOOM = 4.00

CELL_FONT_FAMILY = "Calibri"
CELL_FONT_PT = 11
UI_FONT_FAMILY = "Segoe UI"
UI_FONT_PT = 9


def make_cell_font(zoom: float = 1.0) -> QFont:
    """Return scaled cell display/editor font."""
    font = QFont(CELL_FONT_FAMILY)
    font.setPointSizeF(max(5.0, CELL_FONT_PT * zoom))
    return font


def make_header_font(zoom: float = 1.0, *, bold: bool = False) -> QFont:
    """Return scaled row/column header font."""
    font = QFont(UI_FONT_FAMILY)
    font.setPointSizeF(max(5.0, UI_FONT_PT * zoom))
    font.setBold(bold)
    return font


def selection_fill_qcolor(palette: ThemePalette | None = None) -> QColor:
    """Return translucent Excel selection tint."""
    pal = palette if palette is not None else get_palette()
    return QColor(*pal.selection_fill_rgba)


def arrow_qss(pal: ThemePalette, *, tone: str = "") -> str:
    """Flat arrows for lists and number boxes, in place of the bevelled ones that a styled box gets from Windows."""
    from hms_excel.spec_loader import resolve_resource_path

    tone = tone or ("light" if pal.name == "dark" else "dark")
    down, up = (resolve_resource_path(f"resources/icons/ui/arrow_{way}_{tone}.png") for way in ("down", "up"))
    if down is None or up is None:
        return ""
    return (
        "QComboBox::drop-down, QDateTimeEdit::drop-down { subcontrol-origin: padding; subcontrol-position: center right; width: 16px; border: none; background: transparent; }"
        f'QComboBox::down-arrow, QDateTimeEdit::down-arrow {{ image: url("{down.as_posix()}"); width: 10px; height: 10px; }}'
        "QAbstractSpinBox::up-button { subcontrol-origin: border; subcontrol-position: top right; width: 16px; border: none; background: transparent; }"
        "QAbstractSpinBox::down-button { subcontrol-origin: border; subcontrol-position: bottom right; width: 16px; border: none; background: transparent; }"
        f"QAbstractSpinBox::up-button:hover, QAbstractSpinBox::down-button:hover {{ background: {pal.accent_tint}; }}"
        f'QAbstractSpinBox::up-arrow {{ image: url("{up.as_posix()}"); width: 10px; height: 10px; }}'
        f'QAbstractSpinBox::down-arrow {{ image: url("{down.as_posix()}"); width: 10px; height: 10px; }}'
    )



def scrollbar_qss(palette: ThemePalette | None = None) -> str:
    """Return Excel-16 QScrollBar stylesheet with visible handles for huge sparse ranges."""
    pal = palette if palette is not None else get_palette()
    return (
        f"QScrollBar:vertical {{ background: {pal.header_bg}; width: 14px; margin: 0; border-left: 1px solid {pal.header_border}; }}"
        f"QScrollBar::handle:vertical {{ background: {pal.scrollbar_handle}; min-height: 36px; margin: 2px 3px; border-radius: 4px; }}"
        f"QScrollBar::handle:vertical:hover {{ background: {pal.scrollbar_handle_hover}; }}"
        f"QScrollBar::handle:vertical:pressed {{ background: {pal.scrollbar_handle_pressed}; }}"
        "QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0px; width: 0px; }"
        "QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical { background: transparent; }"
        f"QScrollBar:horizontal {{ background: {pal.header_bg}; height: 14px; margin: 0; border-top: 1px solid {pal.header_border}; }}"
        f"QScrollBar::handle:horizontal {{ background: {pal.scrollbar_handle}; min-width: 36px; margin: 3px 2px; border-radius: 4px; }}"
        f"QScrollBar::handle:horizontal:hover {{ background: {pal.scrollbar_handle_hover}; }}"
        f"QScrollBar::handle:horizontal:pressed {{ background: {pal.scrollbar_handle_pressed}; }}"
        "QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal { height: 0px; width: 0px; }"
        "QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal { background: transparent; }"
    )

