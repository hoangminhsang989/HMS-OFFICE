"""Multi-app Office21 theme tokens (colorful, white, dark) parameterized per HMS-OFICE brand."""

from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtGui import QColor, QFont

from hms_office.branding import AppBrandSpec, get_app_spec
from hms_office.common.runtime_paths import resolve_resource_path

UI_FONT_FAMILY = "Segoe UI"
UI_FONT_PT = 9
MONO_FONT_FAMILY = "Consolas"


@dataclass(frozen=True, slots=True)
class OfficeThemePalette:
    """Complete palette tokens for Ribbon, Backstage, Canvas, Toolbars, StatusBar & Caption."""

    app_key: str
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
    canvas_bg: str
    page_bg: str
    page_border: str
    text_primary: str
    text_subtle: str
    scrollbar_handle: str
    scrollbar_hover: str
    is_dark: bool = False


def build_palette(app_key: str = "esuite", theme_name: str = "colorful") -> OfficeThemePalette:
    """Build an ``OfficeThemePalette`` tailored to ``app_key`` and ``theme_name``."""
    spec: AppBrandSpec = get_app_spec(app_key)
    mode = (theme_name or "colorful").strip().lower()
    if mode == "dark":
        return OfficeThemePalette(
            app_key=spec.key,
            name="dark",
            label="Dark Gray",
            accent=spec.accent,
            accent_dark=spec.accent_dark,
            accent_hover=spec.accent_hover,
            accent_tint="#2D333B",
            ribbon_header_bg="#202124",
            ribbon_header_hover="#323438",
            ribbon_header_fg="#F3F4F6",
            ribbon_active_tab_bg="#2B2D31",
            ribbon_active_tab_fg="#FFFFFF",
            ribbon_body_bg="#2B2D31",
            control_bg="#36393F",
            control_border="#4B4E56",
            canvas_bg="#1E2024",
            page_bg="#26282C",
            page_border="#3E4149",
            text_primary="#F1F5F9",
            text_subtle="#A3ACB9",
            scrollbar_handle="#555A64",
            scrollbar_hover="#737985",
            is_dark=True,
        )
    if mode == "white":
        return OfficeThemePalette(
            app_key=spec.key,
            name="white",
            label="White",
            accent=spec.accent,
            accent_dark=spec.accent_dark,
            accent_hover=spec.accent_hover,
            accent_tint=spec.accent_tint,
            ribbon_header_bg="#FFFFFF",
            ribbon_header_hover=spec.accent_tint,
            ribbon_header_fg=spec.accent,
            ribbon_active_tab_bg="#F8F8F8",
            ribbon_active_tab_fg=spec.accent,
            ribbon_body_bg="#F8F8F8",
            control_bg="#FFFFFF",
            control_border="#D4D4D4",
            canvas_bg="#F0F0F0",
            page_bg="#FFFFFF",
            page_border="#D1D1D1",
            text_primary="#1F1F1F",
            text_subtle="#605E5C",
            scrollbar_handle="#C1C0BF",
            scrollbar_hover="#8E8D8B",
            is_dark=False,
        )
    # Default: "colorful"
    return OfficeThemePalette(
        app_key=spec.key,
        name="colorful",
        label="Colorful",
        accent=spec.accent,
        accent_dark=spec.accent_dark,
        accent_hover=spec.accent_hover,
        accent_tint=spec.accent_tint,
        ribbon_header_bg=spec.accent,
        ribbon_header_hover=spec.accent_dark,
        ribbon_header_fg="#FFFFFF",
        ribbon_active_tab_bg="#F3F2F1",
        ribbon_active_tab_fg=spec.accent,
        ribbon_body_bg="#F3F2F1",
        control_bg="#FFFFFF",
        control_border="#D4D4D4",
        canvas_bg="#E8E8E8",
        page_bg="#FFFFFF",
        page_border="#CCCCCC",
        text_primary="#1F1F1F",
        text_subtle="#605E5C",
        scrollbar_handle="#C1C0BF",
        scrollbar_hover="#8E8D8B",
        is_dark=False,
    )


def ui_font(pt: int = UI_FONT_PT, bold: bool = False) -> QFont:
    f = QFont(UI_FONT_FAMILY, pt)
    f.setBold(bold)
    return f



def arrow_qss(pal: OfficeThemePalette, *, tone: str = "") -> str:
    """Flat arrows for lists and number boxes, in place of the bevelled ones that a styled box gets from Windows."""
    tone = tone or ("light" if pal.is_dark else "dark")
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


def menu_button_qss(pal: OfficeThemePalette, *, tone: str = "") -> str:
    """The part of a button that opens its list: a flat arrow, set off by a line only under the mouse."""
    down = resolve_resource_path(f"resources/icons/ui/arrow_down_{tone or ('light' if pal.is_dark else 'dark')}.png")
    if down is None:
        return ""
    return (
        'QToolButton[popupMode="1"] { padding-right: 14px; }'
        "QToolButton::menu-button { width: 13px; border: none; border-left: 1px solid transparent; background: transparent; }"
        f"QToolButton::menu-button:hover {{ border-left-color: {pal.accent}; }}"
        f'QToolButton::menu-arrow {{ image: url("{down.as_posix()}"); width: 9px; height: 9px; }}'
    )


def build_global_qss(pal: OfficeThemePalette) -> str:
    """Return clean global stylesheet matching ``pal``."""
    status_checked_fg = pal.text_primary if pal.is_dark else pal.accent
    return f"""
        QMainWindow, QDialog {{
            background-color: {pal.ribbon_body_bg};
            color: {pal.text_primary};
            font-family: "{UI_FONT_FAMILY}";
            font-size: {UI_FONT_PT}pt;
        }}
        QWidget#SuiteStatusBar {{
            background-color: {pal.ribbon_body_bg};
            border-top: 1px solid {pal.control_border};
            color: {pal.text_subtle};
        }}
        QWidget#SuiteStatusBar QLabel {{
            color: {pal.text_subtle};
            background: transparent;
        }}
        QWidget#SuiteStatusBar QToolButton {{
            background: transparent;
            border: 1px solid transparent;
            border-radius: 2px;
            padding: 1px 4px;
            color: {pal.text_subtle};
        }}
        QWidget#SuiteStatusBar QToolButton:hover {{
            background-color: {pal.accent_tint};
            border-color: {pal.accent};
            color: {pal.text_primary};
        }}
        QWidget#SuiteStatusBar QToolButton:checked {{
            background-color: {pal.accent_tint};
            border-color: {pal.accent};
            color: {status_checked_fg};
            font-weight: 600;
        }}
        QLabel {{
            color: {pal.text_primary};
        }}
        QCheckBox, QRadioButton {{
            color: {pal.text_primary};
        }}
        QListWidget, QTreeWidget, QTableWidget, QTextBrowser {{
            background-color: {pal.page_bg};
            color: {pal.text_primary};
            border: 1px solid {pal.control_border};
            selection-background-color: {pal.accent_tint};
            selection-color: {pal.text_primary};
        }}
        QHeaderView {{
            background-color: {pal.ribbon_body_bg};
            border: none;
        }}
        QHeaderView::section {{
            background-color: {pal.ribbon_body_bg};
            color: {pal.text_primary};
            border: 1px solid {pal.control_border};
            padding: 4px 6px;
            font-weight: 600;
        }}
        QTableCornerButton::section {{
            background-color: {pal.ribbon_body_bg};
            border: 1px solid {pal.control_border};
        }}
        QComboBox QAbstractItemView {{
            background-color: {pal.page_bg};
            color: {pal.text_primary};
            selection-background-color: {pal.accent_tint};
            selection-color: {pal.text_primary};
        }}
        QSplitter::handle {{
            background-color: {pal.control_border};
        }}
        QSlider::groove:horizontal {{
            height: 3px;
            background: {pal.control_border};
            border-radius: 1px;
        }}
        QSlider::handle:horizontal {{
            background: {pal.text_subtle if pal.is_dark else pal.accent};
            width: 10px;
            height: 10px;
            margin: -4px 0;
            border-radius: 5px;
        }}
        QLineEdit, QComboBox, QAbstractSpinBox, QPlainTextEdit, QTextEdit {{
            background-color: {pal.control_bg};
            color: {pal.text_primary};
            border: 1px solid {pal.control_border};
            border-radius: 3px;
            padding: 2px 6px;
        }}
        QLineEdit:focus, QComboBox:focus, QAbstractSpinBox:focus {{
            border: 1px solid {pal.accent};
        }}
        QPushButton {{
            background-color: {pal.control_bg};
            color: {pal.text_primary};
            border: 1px solid {pal.control_border};
            border-radius: 3px;
            padding: 4px 12px;
        }}
        QPushButton:hover {{
            background-color: {pal.accent_tint};
            border-color: {pal.accent};
        }}
        QPushButton[accent="true"] {{
            background-color: {pal.accent};
            color: #FFFFFF;
            border-color: {pal.accent_dark};
            font-weight: 600;
        }}
        QPushButton[accent="true"]:hover {{
            background-color: {pal.accent_dark};
        }}
        QMenu {{
            background-color: {pal.control_bg};
            color: {pal.text_primary};
            border: 1px solid {pal.control_border};
            padding: 4px;
        }}
        QMenu::item {{
            padding: 5px 22px 5px 10px;
            border-radius: 2px;
        }}
        QMenu::item:selected {{
            background-color: {pal.accent_tint};
            color: {pal.text_primary};
        }}
        QScrollBar:vertical {{
            width: 11px;
            background: transparent;
        }}
        QScrollBar::handle:vertical {{
            background: {pal.scrollbar_handle};
            border-radius: 5px;
            min-height: 24px;
            margin: 2px;
        }}
        QScrollBar::handle:vertical:hover {{
            background: {pal.scrollbar_hover};
        }}
        QScrollBar:horizontal {{
            height: 11px;
            background: transparent;
        }}
        QScrollBar::handle:horizontal {{
            background: {pal.scrollbar_handle};
            border-radius: 5px;
            min-width: 24px;
            margin: 2px;
        }}
        QScrollBar::handle:horizontal:hover {{
            background: {pal.scrollbar_hover};
        }}
        QScrollBar::add-line, QScrollBar::sub-line {{
            width: 0px;
            height: 0px;
        }}
    """ + arrow_qss(pal)


def qcolor(hex_str: str) -> QColor:
    return QColor(hex_str)
