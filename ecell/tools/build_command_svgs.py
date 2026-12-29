"""Author and emit 164+ Modern Fluent Vector SVG icons under resources/icons/commands/."""

from __future__ import annotations

import json
import xml.etree.ElementTree as ET
from pathlib import Path


def _wrap(body: str) -> str:
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">\n{body}\n</svg>\n'


_FILE_CLIPBOARD: dict[str, str] = {
    "_fallback": _wrap(
        '<rect x="3" y="3" width="18" height="18" rx="4" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
        '<path d="M8 9 H16 M8 12.5 H16 M8 16 H12.5" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round"/>'
    ),
    "save": _wrap(
        '<path d="M4.5 3.5 H16.5 L20 7 V19.5 A1.5 1.5 0 0 1 18.5 21 H4.5 A1.5 1.5 0 0 1 3 19.5 V5 A1.5 1.5 0 0 1 4.5 3.5 Z" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.6" stroke-linejoin="round"/>'
        '<rect x="7" y="3.5" width="7.5" height="5" rx="1" fill="{{SURFACE}}" stroke="{{BLUE}}" stroke-width="1.3"/>'
        '<rect x="6.5" y="13" width="10.5" height="8" rx="1.2" fill="{{SURFACE}}" stroke="{{ACCENT}}" stroke-width="1.4"/>'
        '<line x1="9" y1="16.5" x2="14.5" y2="16.5" stroke="{{ACCENT}}" stroke-width="1.4" stroke-linecap="round"/>'
    ),
    "undo": _wrap(
        '<path d="M8.5 7 L4 11.5 L8.5 16" fill="none" stroke="{{BLUE}}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M4.5 11.5 H14 A5 5 0 0 1 19 16.5 A5 5 0 0 1 14 21.5 H11" fill="none" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>'
    ),
    "redo": _wrap(
        '<path d="M15.5 7 L20 11.5 L15.5 16" fill="none" stroke="{{BLUE}}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M19.5 11.5 H10 A5 5 0 0 0 5 16.5 A5 5 0 0 0 10 21.5 H13" fill="none" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>'
    ),
    "file_new": _wrap(
        '<path d="M5.5 2.5 H13.5 L18 7 V20.5 A1.5 1.5 0 0 1 16.5 22 H5.5 A1.5 1.5 0 0 1 4 20.5 V4 A1.5 1.5 0 0 1 5.5 2.5 Z" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5" stroke-linejoin="round"/>'
        '<path d="M13.5 2.5 V7 H18" fill="none" stroke="{{FG}}" stroke-width="1.4" stroke-linejoin="round"/>'
        '<circle cx="17" cy="17.5" r="4.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.4"/>'
        '<path d="M17 15.3 V19.7 M14.8 17.5 H19.2" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "file_open": _wrap(
        '<path d="M2.5 6.5 A1.5 1.5 0 0 1 4 5 H9 L11 7.5 H19.5 A1.5 1.5 0 0 1 21 9 V18.5 A1.5 1.5 0 0 1 19.5 20 H4 A1.5 1.5 0 0 1 2.5 18.5 Z" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.6" stroke-linejoin="round"/>'
        '<path d="M5 12 H21.5 L19.5 19.5 A1.2 1.2 0 0 1 18.3 20 H4 Z" fill="{{SURFACE}}" fill-opacity="0.7" stroke="{{GOLD}}" stroke-width="1.4" stroke-linejoin="round"/>'
    ),
    "quick_print": _wrap(
        '<rect x="6.5" y="2.5" width="11" height="5" rx="1" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="3" y="7.5" width="18" height="9" rx="2" fill="{{BLUE_TINT}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="6.5" y="13.5" width="11" height="8" rx="1" fill="{{SURFACE}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<circle cx="17.5" cy="10.5" r="1.2" fill="{{ACCENT}}"/>'
    ),
    "paste": _wrap(
        '<rect x="3.5" y="4.5" width="13" height="16.5" rx="2.2" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.6"/>'
        '<rect x="7" y="2.5" width="6" height="3.5" rx="1.2" fill="{{GOLD}}" stroke="{{GOLD}}" stroke-width="1"/>'
        '<rect x="9.5" y="8.5" width="11" height="13" rx="2" fill="{{SURFACE}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
        '<path d="M12.5 12.5 H17.5 M12.5 15.5 H17.5 M12.5 18.5 H15.5" stroke="{{FG}}" stroke-width="1.5" stroke-linecap="round"/>'
    ),
    "cut": _wrap(
        '<circle cx="6.5" cy="18" r="3" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.6"/>'
        '<circle cx="17.5" cy="18" r="3" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.6"/>'
        '<path d="M8.5 15.8 L17.5 4.5 M15.5 15.8 L6.5 4.5" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "copy": _wrap(
        '<rect x="3.5" y="2.5" width="11" height="14" rx="2" fill="{{SURFACE}}" stroke="{{MUTED}}" stroke-width="1.5"/>'
        '<rect x="9" y="7.5" width="11.5" height="14" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
        '<path d="M12 11.5 H17.5 M12 14.5 H17.5 M12 17.5 H15.5" stroke="{{FG}}" stroke-width="1.4" stroke-linecap="round"/>'
    ),
    "format_painter": _wrap(
        '<rect x="5" y="3" width="14" height="6.5" rx="1.6" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.6"/>'
        '<path d="M9 3 V6 M12 3 V5.5 M15 3 V6" stroke="{{GOLD}}" stroke-width="1.3" stroke-linecap="round"/>'
        '<path d="M7 9.5 L10.5 12.5 H13.5 L17 9.5" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4" stroke-linejoin="round"/>'
        '<rect x="10.5" y="12.5" width="3" height="8.5" rx="1.4" fill="{{BLUE_TINT}}" stroke="{{FG}}" stroke-width="1.4"/>'
    ),
    "find": _wrap(
        '<circle cx="10.5" cy="10.5" r="6.5" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.8"/>'
        '<path d="M15.4 15.4 L20.5 20.5" stroke="{{FG}}" stroke-width="2.2" stroke-linecap="round"/>'
        '<path d="M7.5 8.5 A4 4 0 0 1 11.5 6.8" fill="none" stroke="{{SURFACE}}" stroke-width="1.3" stroke-linecap="round"/>'
    ),
    "replace": _wrap(
        '<path d="M3.5 11.5 L6.2 4.5 L8.9 11.5 M4.3 9.5 H8.1" fill="none" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M10.5 12 H15.5 M13.5 10 L15.5 12 L13.5 14" fill="none" stroke="{{BLUE}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M16 12 H19 A1.8 1.8 0 0 1 19 15.5 H16 V19.5 H19.2 A1.8 1.8 0 0 0 19.2 15.5" fill="none" stroke="{{ACCENT}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "goto_special": _wrap(
        '<circle cx="12" cy="12" r="7.5" fill="none" stroke="{{BLUE}}" stroke-width="1.6"/>'
        '<path d="M12 2.5 V6 M12 18 V21.5 M2.5 12 H6 M18 12 H21.5" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round"/>'
        '<circle cx="12" cy="12" r="2.6" fill="{{ACCENT}}"/>'
    ),
    "clear": _wrap(
        '<path d="M13 4 L20.5 11.5 L12.5 19.5 H6.5 L3.5 16.5 Z" fill="{{DANGER_TINT}}" stroke="{{DANGER}}" stroke-width="1.6" stroke-linejoin="round"/>'
        '<line x1="8.5" y1="8.5" x2="16" y2="16" stroke="{{FG}}" stroke-width="1.5"/>'
        '<line x1="5" y1="20.5" x2="20" y2="20.5" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round"/>'
    ),
    "properties": _wrap(
        '<rect x="4" y="3" width="16" height="18" rx="2.5" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<circle cx="8" cy="8.5" r="1.4" fill="{{BLUE}}"/>'
        '<line x1="11.5" y1="8.5" x2="17" y2="8.5" stroke="{{BLUE}}" stroke-width="1.6" stroke-linecap="round"/>'
        '<line x1="7" y1="13" x2="17" y2="13" stroke="{{FG}}" stroke-width="1.5" stroke-linecap="round"/>'
        '<line x1="7" y1="16.8" x2="14" y2="16.8" stroke="{{ACCENT}}" stroke-width="1.5" stroke-linecap="round"/>'
    ),
    "perf_stats": _wrap(
        '<line x1="3" y1="20" x2="21" y2="20" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round"/>'
        '<rect x="4.5" y="13" width="3.8" height="7" rx="1" fill="{{BLUE}}"/>'
        '<rect x="10" y="7.5" width="3.8" height="12.5" rx="1" fill="{{ACCENT}}"/>'
        '<rect x="15.5" y="4" width="3.8" height="16" rx="1" fill="{{GOLD}}"/>'
    ),
}

_FONT_ALIGN_NUMBER: dict[str, str] = {
    "bold": _wrap(
        '<path d="M7.5 4.5 V19.5 H13.5 A3.8 3.8 0 0 0 13.5 11.8 H7.5 M7.5 11.8 H12.8 A3.6 3.6 0 0 0 12.8 4.5 H7.5" fill="none" stroke="{{FG}}" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "italic": _wrap(
        '<path d="M10.5 4.5 H17 M7 19.5 H13.5 M13.8 4.5 L10.2 19.5" fill="none" stroke="{{FG}}" stroke-width="2.1" stroke-linecap="round"/>'
    ),
    "underline": _wrap(
        '<path d="M7 4.5 V11.5 A5 5 0 0 0 17 11.5 V4.5" fill="none" stroke="{{FG}}" stroke-width="2.0" stroke-linecap="round"/>'
        '<line x1="5.5" y1="19.5" x2="18.5" y2="19.5" stroke="{{ACCENT}}" stroke-width="2.1" stroke-linecap="round"/>'
    ),
    "strikethrough": _wrap(
        '<path d="M16 6.8 C15 4.5 8 4.5 8 8.2 C8 12 16.5 11.5 16.5 15.8 C16.5 19.5 8.5 19.5 7.5 16.8" fill="none" stroke="{{FG}}" stroke-width="1.9" stroke-linecap="round"/>'
        '<line x1="4" y1="12" x2="20" y2="12" stroke="{{DANGER}}" stroke-width="1.9" stroke-linecap="round"/>'
    ),
    "font_color": _wrap(
        '<path d="M7 15.5 L12 3.5 L17 15.5 M8.8 11.8 H15.2" fill="none" stroke="{{FG}}" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"/>'
        '<rect x="3.5" y="18" width="17" height="3.8" rx="1" fill="{{INDICATOR}}"/>'
    ),
    "fill_color": _wrap(
        '<path d="M5.5 10.5 L11.5 4.5 L16.5 9.5 L10.5 15.5 Z" fill="{{TINT}}" stroke="{{FG}}" stroke-width="1.6" stroke-linejoin="round"/>'
        '<path d="M9.5 3.5 L12.5 6.5" stroke="{{FG}}" stroke-width="1.5" stroke-linecap="round"/>'
        '<path d="M18 11.5 C19.8 13.5 19.8 15.8 18 15.8 C16.2 15.8 16.2 13.5 18 11.5 Z" fill="{{BLUE}}"/>'
        '<rect x="3.5" y="17.8" width="17" height="3.8" rx="0.8" fill="{{INDICATOR}}"/>'
    ),
    "borders": _wrap(
        '<rect x="4" y="4" width="16" height="16" rx="1.5" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.8"/>'
        '<path d="M12 4.5 V19.5 M4.5 12 H19.5" stroke="{{BLUE}}" stroke-width="1.3" stroke-dasharray="2.2 2"/>'
    ),
    "format_cells": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="3.5" y="4" width="17" height="5" rx="1.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.4"/>'
        '<path d="M11.5 9 V20 M3.5 14.5 H20.5" stroke="{{MUTED}}" stroke-width="1.2"/>'
        '<circle cx="17.5" cy="17.5" r="3.5" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.4"/>'
    ),
    "align_top": _wrap(
        '<path d="M4 4.5 H20" stroke="{{ACCENT}}" stroke-width="2.0" stroke-linecap="round"/>'
        '<path d="M5.5 8.5 H18.5 M8 12.5 H16 M6.5 16.5 H17.5" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "align_middle": _wrap(
        '<path d="M6.5 6.5 H17.5 M4.5 12 H19.5 M8 17.5 H16" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>'
        '<path d="M3 12 H6 M18 12 H21" stroke="{{ACCENT}}" stroke-width="2.0" stroke-linecap="round"/>'
    ),
    "align_bottom": _wrap(
        '<path d="M5.5 7.5 H18.5 M8 11.5 H16 M6.5 15.5 H17.5" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
        '<path d="M4 19.5 H20" stroke="{{ACCENT}}" stroke-width="2.0" stroke-linecap="round"/>'
    ),
    "align_left": _wrap(
        '<path d="M4 5.5 H19 M4 9.8 H14 M4 14.2 H18 M4 18.5 H12.5" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>'
        '<line x1="4" y1="5.5" x2="4" y2="18.5" stroke="{{ACCENT}}" stroke-width="2.0" stroke-linecap="round"/>'
    ),
    "align_center": _wrap(
        '<path d="M4.5 5.5 H19.5 M7 9.8 H17 M5 14.2 H19 M8 18.5 H16" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>'
        '<line x1="12" y1="3.5" x2="12" y2="20.5" stroke="{{ACCENT}}" stroke-width="1.0" stroke-opacity="0.5"/>'
    ),
    "align_right": _wrap(
        '<path d="M5 5.5 H20 M10 9.8 H20 M6 14.2 H20 M11.5 18.5 H20" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>'
        '<line x1="20" y1="5.5" x2="20" y2="18.5" stroke="{{ACCENT}}" stroke-width="2.0" stroke-linecap="round"/>'
    ),
    "indent_inc": _wrap(
        '<path d="M4 9 L7.5 12 L4 15" fill="none" stroke="{{BLUE}}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M10.5 6 H20 M10.5 10 H20 M10.5 14 H20 M10.5 18 H18" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "indent_dec": _wrap(
        '<path d="M7.5 9 L4 12 L7.5 15" fill="none" stroke="{{BLUE}}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M10.5 6 H20 M10.5 10 H20 M10.5 14 H20 M10.5 18 H18" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "wrap_text": _wrap(
        '<path d="M4 6 H20 M4 10.5 H17 A3 3 0 0 1 17 16.5 H12" fill="none" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>'
        '<path d="M14.2 14.2 L11.5 16.5 L14.2 18.8" fill="none" stroke="{{ACCENT}}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>'
        '<line x1="4" y1="16.5" x2="8.5" y2="16.5" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>'
    ),
    "merge_center": _wrap(
        '<rect x="3" y="4.5" width="18" height="15" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
        '<path d="M6 12 H10 M8.2 9.8 L10.2 12 L8.2 14.2 M18 12 H14 M15.8 9.8 L13.8 12 L15.8 14.2" fill="none" stroke="{{BLUE}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "currency": _wrap(
        '<circle cx="12" cy="12" r="8.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
        '<path d="M12 6.5 V17.5 M14.8 8.8 C14 7.5 9.2 7.5 9.2 9.8 C9.2 12 14.8 11.8 14.8 14.2 C14.8 16.5 9.5 16.5 9 15" fill="none" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "percent": _wrap(
        '<circle cx="7.5" cy="7.5" r="2.6" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.7"/>'
        '<circle cx="16.5" cy="16.5" r="2.6" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.7"/>'
        '<line x1="17.5" y1="6.5" x2="6.5" y2="17.5" stroke="{{FG}}" stroke-width="1.9" stroke-linecap="round"/>'
    ),
    "comma": _wrap(
        '<rect x="4" y="4" width="16" height="16" rx="4" fill="{{SURFACE}}" stroke="{{MUTED}}" stroke-width="1.4"/>'
        '<circle cx="12.2" cy="10.2" r="2.4" fill="{{FG}}"/>'
        '<path d="M14.2 10.2 C14.6 14 12.2 16.5 9.5 17.5" fill="none" stroke="{{ACCENT}}" stroke-width="2.2" stroke-linecap="round"/>'
    ),
    "decimal_inc": _wrap(
        '<circle cx="5.2" cy="13.5" r="1.2" fill="{{FG}}"/>'
        '<ellipse cx="9.8" cy="10.5" rx="2.3" ry="3.6" fill="none" stroke="{{FG}}" stroke-width="1.6"/>'
        '<ellipse cx="16.2" cy="10.5" rx="2.3" ry="3.6" fill="none" stroke="{{BLUE}}" stroke-width="1.6"/>'
        '<path d="M6 18.5 H18 M15.5 16.2 L18 18.5 L15.5 20.8" fill="none" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "decimal_dec": _wrap(
        '<circle cx="5.2" cy="13.5" r="1.2" fill="{{FG}}"/>'
        '<ellipse cx="9.8" cy="10.5" rx="2.3" ry="3.6" fill="none" stroke="{{FG}}" stroke-width="1.6"/>'
        '<ellipse cx="16.2" cy="10.5" rx="2.3" ry="3.6" fill="none" stroke="{{MUTED}}" stroke-width="1.4" stroke-dasharray="2 1.5"/>'
        '<path d="M18 18.5 H6 M8.5 16.2 L6 18.5 L8.5 20.8" fill="none" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
}

_CELLS_STYLES_TABLES: dict[str, str] = {
    "conditional_formatting": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="6" y="6.8" width="12" height="2.6" rx="1" fill="{{DANGER}}"/>'
        '<rect x="6" y="10.7" width="8.5" height="2.6" rx="1" fill="{{GOLD}}"/>'
        '<rect x="6" y="14.6" width="5.5" height="2.6" rx="1" fill="{{ACCENT}}"/>'
    ),
    "cell_styles": _wrap(
        '<rect x="3" y="4" width="12" height="12" rx="2" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.5"/>'
        '<rect x="6.5" y="7" width="12" height="12" rx="2" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5"/>'
        '<rect x="10" y="10" width="11" height="10" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
        '<path d="M13 15 H18" stroke="{{ACCENT}}" stroke-width="1.6" stroke-linecap="round"/>'
    ),
    "table": _wrap(
        '<rect x="3" y="4" width="18" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="3" y="4" width="18" height="4.8" rx="1.5" fill="{{ACCENT}}"/>'
        '<rect x="3.8" y="13" width="16.4" height="3.2" fill="{{BLUE_TINT}}"/>'
        '<path d="M9.5 8.8 V20 M15 8.8 V20 M3.5 12.8 H20.5 M3.5 16.5 H20.5" stroke="{{MUTED}}" stroke-width="1.1"/>'
    ),
    "table_style": _wrap(
        '<rect x="3" y="4" width="15" height="14" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="3" y="4" width="15" height="4.5" rx="1.5" fill="{{BLUE}}"/>'
        '<rect x="3.6" y="11" width="13.8" height="3.2" fill="{{TINT}}"/>'
        '<circle cx="17.5" cy="17.5" r="4" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.5"/>'
        '<circle cx="17.5" cy="17.5" r="1.4" fill="{{GOLD}}"/>'
    ),
    "table_resize": _wrap(
        '<rect x="3.5" y="4" width="14" height="12" rx="1.8" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<path d="M13 13 L20.5 20.5 M16.5 20.5 H20.5 V16.5 M13 16.8 V13 H16.8" fill="none" stroke="{{BLUE}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "table_header": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{MUTED}}" stroke-width="1.4"/>'
        '<rect x="3.5" y="4" width="17" height="5.5" rx="1.5" fill="{{ACCENT}}"/>'
        '<path d="M9.5 9.5 V20 M14.8 9.5 V20 M4 14.5 H20" stroke="{{MUTED}}" stroke-width="1.1"/>'
    ),
    "table_total_row": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{MUTED}}" stroke-width="1.4"/>'
        '<rect x="3.5" y="14.5" width="17" height="5.5" rx="1.5" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5"/>'
        '<path d="M9.5 4 V14.5 M14.8 4 V14.5 M4 9.5 H20" stroke="{{MUTED}}" stroke-width="1.1"/>'
    ),
    "table_banded_rows": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="4" y="4.5" width="16" height="3.5" fill="{{TINT}}"/>'
        '<rect x="4" y="11.8" width="16" height="3.5" fill="{{BLUE_TINT}}"/>'
        '<path d="M4 8 H20 M4 11.8 H20 M4 15.5 H20" stroke="{{MUTED}}" stroke-width="1"/>'
    ),
    "table_first_col": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{MUTED}}" stroke-width="1.4"/>'
        '<rect x="3.5" y="4" width="5.5" height="16" rx="1.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<path d="M9 10 H20 M9 14.8 H20 M14.8 4.5 V19.5" stroke="{{MUTED}}" stroke-width="1.1"/>'
    ),
    "table_last_col": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{MUTED}}" stroke-width="1.4"/>'
        '<rect x="15" y="4" width="5.5" height="16" rx="1.5" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5"/>'
        '<path d="M4 10 H15 M4 14.8 H15 M9.5 4.5 V19.5" stroke="{{MUTED}}" stroke-width="1.1"/>'
    ),
    "convert_to_range": _wrap(
        '<rect x="3" y="4" width="12" height="10" rx="1.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.4"/>'
        '<path d="M12.5 14 L18.5 19.5 M15 19.5 H19 V15.5" fill="none" stroke="{{BLUE}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
        '<rect x="11.5" y="11.5" width="9.5" height="9" rx="1" fill="none" stroke="{{FG}}" stroke-width="1.3" stroke-dasharray="2.5 2"/>'
    ),
    "insert_cells": _wrap(
        '<rect x="3" y="4" width="15" height="14" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="3.5" y="9" width="14" height="4" fill="{{TINT}}"/>'
        '<circle cx="17.5" cy="17.5" r="4.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<path d="M17.5 15.3 V19.7 M15.3 17.5 H19.7" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "delete_cells": _wrap(
        '<rect x="3" y="4" width="15" height="14" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="3.5" y="9" width="14" height="4" fill="{{DANGER_TINT}}"/>'
        '<circle cx="17.5" cy="17.5" r="4.5" fill="{{DANGER_TINT}}" stroke="{{DANGER}}" stroke-width="1.5"/>'
        '<path d="M15.7 15.7 L19.3 19.3 M19.3 15.7 L15.7 19.3" stroke="{{DANGER}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "autofit_row": _wrap(
        '<path d="M4 5 H20 M4 19 H20" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
        '<path d="M12 7.5 V16.5 M9.5 10 L12 7.5 L14.5 10 M9.5 14 L12 16.5 L14.5 14" fill="none" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "autofit_col": _wrap(
        '<path d="M5 4 V20 M19 4 V20" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
        '<path d="M7.5 12 H16.5 M10 9.5 L7.5 12 L10 14.5 M14 9.5 L16.5 12 L14 14.5" fill="none" stroke="{{BLUE}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "cells_format": _wrap(
        '<rect x="3" y="3.5" width="13.5" height="14" rx="1.8" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="3.5" y="4" width="12.5" height="4" rx="1" fill="{{TINT}}"/>'
        '<path d="M3.5 8 H16 M3.5 12.5 H16 M9.5 4 V17" stroke="{{MUTED}}" stroke-width="1.2"/>'
        '<rect x="12.5" y="11" width="8.5" height="9.5" rx="1.6" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5"/>'
        '<path d="M14.8 14.2 H18.8 M14.8 17.2 H17.5" stroke="{{BLUE}}" stroke-width="1.5" stroke-linecap="round"/>'
    ),
    "fill_series": _wrap(
        '<rect x="4" y="3.5" width="10" height="5" rx="1.2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<rect x="4" y="10" width="10" height="5" rx="1.2" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.4"/>'
        '<rect x="4" y="16.5" width="10" height="4" rx="1.1" fill="{{SURFACE}}" stroke="{{MUTED}}" stroke-width="1.3"/>'
        '<path d="M18 5.5 V18.5 M15.3 15.8 L18 18.7 L20.7 15.8" fill="none" stroke="{{ACCENT}}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "col_totals": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="3.5" y="14.5" width="17" height="5.5" rx="1.2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<path d="M9 4.5 V14.5 M15 4.5 V14.5 M4 9.5 H20" stroke="{{MUTED}}" stroke-width="1.1"/>'
    ),
    "row_totals": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="14.5" y="4" width="6" height="16" rx="1.2" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5"/>'
        '<path d="M9.5 4.5 V19.5 M4 9.5 H14.5 M4 14.5 H14.5" stroke="{{MUTED}}" stroke-width="1.1"/>'
    ),
}

_INSERT_CHARTS: dict[str, str] = {
    "pivot_table": _wrap(
        '<rect x="3.5" y="3.5" width="17" height="17" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="8.5" y="3.5" width="12" height="4.8" rx="1" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.3"/>'
        '<rect x="3.5" y="8.3" width="5" height="12.2" rx="1" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.3"/>'
        '<path d="M12.5 17.5 C16.5 17.5 17.5 15 17.5 11.5 M15.5 13 L17.5 11 L19.5 13" fill="none" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "slicer": _wrap(
        '<rect x="3" y="4" width="11" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="5" y="6.8" width="7" height="2.4" rx="1" fill="{{ACCENT}}"/>'
        '<rect x="5" y="10.8" width="7" height="2.4" rx="1" fill="{{BLUE}}"/>'
        '<rect x="5" y="14.8" width="7" height="2.4" rx="1" fill="{{MUTED}}"/>'
        '<path d="M14.5 9.5 H22 L19 13.5 V18 L17.5 19 V13.5 Z" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.4" stroke-linejoin="round"/>'
    ),
    "timeline": _wrap(
        '<rect x="2.5" y="5" width="19" height="14" rx="2.5" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="2.5" y="5" width="19" height="4.2" rx="1.5" fill="{{BLUE}}"/>'
        '<line x1="6" y1="14.5" x2="18" y2="14.5" stroke="{{MUTED}}" stroke-width="1.4" stroke-linecap="round"/>'
        '<rect x="7.5" y="12.3" width="8.5" height="4.4" rx="1.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
    ),
    "pictures": _wrap(
        '<rect x="3" y="4" width="18" height="16" rx="2.5" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.6"/>'
        '<circle cx="8.2" cy="8.8" r="2" fill="{{GOLD}}"/>'
        '<path d="M3.8 18 L9.5 12.2 L13.8 16 L16.8 13 L20.4 18 Z" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5" stroke-linejoin="round"/>'
    ),
    "shapes": _wrap(
        '<circle cx="8.5" cy="8.8" r="5" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5"/>'
        '<rect x="11" y="10.5" width="9.5" height="9.5" rx="1.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<polygon points="8.5,10 3.5,19.5 13.5,19.5" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.5" stroke-linejoin="round"/>'
    ),
    "textbox": _wrap(
        '<rect x="3.5" y="4.5" width="17" height="15" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5" stroke-dasharray="3 1.8"/>'
        '<path d="M8.8 15.5 L12 8 L15.2 15.5 M9.8 13 H14.2" fill="none" stroke="{{ACCENT}}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "chart_column": _wrap(
        '<path d="M3.5 4 V19.5 H20.5" fill="none" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
        '<rect x="6" y="12" width="3.2" height="7" rx="0.8" fill="{{BLUE}}"/>'
        '<rect x="10.8" y="7" width="3.2" height="12" rx="0.8" fill="{{ACCENT}}"/>'
        '<rect x="15.6" y="9.5" width="3.2" height="9.5" rx="0.8" fill="{{GOLD}}"/>'
    ),
    "chart_bar": _wrap(
        '<path d="M4.5 3.5 V20 H20.5" fill="none" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
        '<rect x="5" y="5.5" width="10" height="3.2" rx="0.8" fill="{{BLUE}}"/>'
        '<rect x="5" y="10.2" width="14" height="3.2" rx="0.8" fill="{{ACCENT}}"/>'
        '<rect x="5" y="15" width="7.5" height="3.2" rx="0.8" fill="{{GOLD}}"/>'
    ),
    "chart_line": _wrap(
        '<path d="M3.5 4 V19.5 H20.5" fill="none" stroke="{{FG}}" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>'
        '<polyline points="5.5,15.5 9.5,10.5 14,13.2 19,6.5" fill="none" stroke="{{ACCENT}}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/>'
        '<circle cx="9.5" cy="10.5" r="1.6" fill="{{BLUE}}"/>'
        '<circle cx="14" cy="13.2" r="1.6" fill="{{BLUE}}"/>'
        '<circle cx="19" cy="6.5" r="1.6" fill="{{ACCENT}}"/>'
    ),
    "chart_pie": _wrap(
        '<circle cx="11.5" cy="12.5" r="8" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.6"/>'
        '<path d="M11.5 12.5 V4.5 A8 8 0 0 1 19.5 12.5 Z" fill="{{ACCENT}}" stroke="{{SURFACE}}" stroke-width="1.3"/>'
        '<path d="M13 11 V3.5 A8 8 0 0 1 20.5 11 Z" fill="{{GOLD}}" stroke="{{SURFACE}}" stroke-width="1.2"/>'
    ),
    "chart_scatter": _wrap(
        '<path d="M3.5 4 V19.5 H20.5" fill="none" stroke="{{FG}}" stroke-width="1.5" stroke-linecap="round"/>'
        '<circle cx="7.5" cy="15" r="1.8" fill="{{BLUE}}"/>'
        '<circle cx="10.5" cy="10.5" r="1.8" fill="{{ACCENT}}"/>'
        '<circle cx="14.5" cy="13.5" r="1.8" fill="{{GOLD}}"/>'
        '<circle cx="17.5" cy="7" r="1.8" fill="{{ACCENT}}"/>'
        '<circle cx="12" cy="6.5" r="1.5" fill="{{BLUE}}"/>'
    ),
    "chart_gallery": _wrap(
        '<rect x="3" y="4" width="18" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="5.5" y="11.5" width="3" height="6" rx="0.8" fill="{{BLUE}}"/>'
        '<rect x="10.5" y="7.5" width="3" height="10" rx="0.8" fill="{{ACCENT}}"/>'
        '<polyline points="5.5,10 11,7 17.5,9" fill="none" stroke="{{GOLD}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "chart_area": _wrap(
        '<path d="M3.5 4 V19.5 H20.5" fill="none" stroke="{{FG}}" stroke-width="1.5" stroke-linecap="round"/>'
        '<polygon points="4.5,19 4.5,14 9.5,9.5 14,12.5 19.5,6.5 19.5,19" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6" stroke-linejoin="round"/>'
    ),
    "chart_legend": _wrap(
        '<rect x="3" y="4.5" width="12" height="15" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="5.2" y="11" width="2.8" height="6" rx="0.6" fill="{{BLUE}}"/>'
        '<rect x="9.5" y="7.5" width="2.8" height="9.5" rx="0.6" fill="{{ACCENT}}"/>'
        '<rect x="16.5" y="7" width="4.5" height="3.5" rx="0.8" fill="{{BLUE}}"/>'
        '<rect x="16.5" y="12.5" width="4.5" height="3.5" rx="0.8" fill="{{ACCENT}}"/>'
    ),
    "chart_trendline": _wrap(
        '<path d="M3.5 4 V19.5 H20.5" fill="none" stroke="{{FG}}" stroke-width="1.5" stroke-linecap="round"/>'
        '<circle cx="7" cy="16" r="1.6" fill="{{BLUE}}"/>'
        '<circle cx="11.5" cy="11" r="1.6" fill="{{BLUE}}"/>'
        '<circle cx="14.5" cy="12" r="1.6" fill="{{BLUE}}"/>'
        '<circle cx="18.5" cy="6.5" r="1.6" fill="{{BLUE}}"/>'
        '<line x1="5.5" y1="16.8" x2="19.5" y2="6.2" stroke="{{DANGER}}" stroke-width="1.7" stroke-dasharray="3 2" stroke-linecap="round"/>'
    ),
    "switch_row_col": _wrap(
        '<rect x="3.5" y="4.5" width="11" height="11" rx="1.6" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="4" y="4.8" width="10" height="3.4" fill="{{BLUE}}"/>'
        '<rect x="4" y="8.2" width="3.5" height="7" fill="{{ACCENT}}"/>'
        '<path d="M16 14 C19.5 14 20.5 16.5 20.5 19.5 M14.2 12 L16.2 14 L14.2 16" fill="none" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "sparkline_line": _wrap(
        '<rect x="3" y="5.5" width="18" height="13" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<polyline points="5,14.5 9,10 13,13.5 18.5,8" fill="none" stroke="{{BLUE}}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "sparkline_column": _wrap(
        '<rect x="3" y="5.5" width="18" height="13" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="5.5" y="12.5" width="2.6" height="4" fill="{{ACCENT}}"/>'
        '<rect x="9.3" y="9" width="2.6" height="7.5" fill="{{ACCENT}}"/>'
        '<rect x="13.1" y="11" width="2.6" height="5.5" fill="{{BLUE}}"/>'
        '<rect x="16.9" y="8" width="2.6" height="8.5" fill="{{ACCENT}}"/>'
    ),
    "sparkline_winloss": _wrap(
        '<rect x="3" y="5.5" width="18" height="13" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<line x1="4.5" y1="12" x2="19.5" y2="12" stroke="{{MUTED}}" stroke-width="1"/>'
        '<rect x="5.5" y="8" width="2.6" height="3.8" fill="{{ACCENT}}"/>'
        '<rect x="9.3" y="12.2" width="2.6" height="3.8" fill="{{DANGER}}"/>'
        '<rect x="13.1" y="8" width="2.6" height="3.8" fill="{{ACCENT}}"/>'
        '<rect x="16.9" y="8" width="2.6" height="3.8" fill="{{ACCENT}}"/>'
    ),
    "shape_fill": _wrap(
        '<path d="M5 11.5 L12 4.5 L18.5 11 L11.5 18 Z" fill="{{TINT}}" stroke="{{FG}}" stroke-width="1.5" stroke-linejoin="round"/>'
        '<path d="M6 11.5 L17.8 11.5 L11.5 17.3 Z" fill="{{ACCENT}}"/>'
        '<path d="M20 14 C21.6 16.4 21.6 18.6 20 18.6 C18.4 18.6 18.4 16.4 20 14 Z" fill="{{BLUE}}"/>'
        '<rect x="3" y="20" width="18" height="2.6" rx="0.6" fill="{{ACCENT}}"/>'
    ),
    "shape_outline": _wrap(
        '<rect x="3.5" y="6" width="12" height="11" rx="1.6" fill="{{SURFACE}}" stroke="{{ACCENT}}" stroke-width="2.2"/>'
        '<path d="M11.5 14.5 L18.8 4.6 L21.4 6.6 L14 16.2 L10.9 17.2 Z" fill="{{GOLD}}" stroke="{{FG}}" stroke-width="1.2" stroke-linejoin="round"/>'
        '<rect x="3" y="20" width="18" height="2.6" rx="0.6" fill="{{ACCENT}}"/>'
    ),
    "shape_effects": _wrap(
        '<rect x="7.5" y="8" width="13" height="12" rx="2.4" fill="{{MUTED}}" opacity="0.45"/>'
        '<rect x="4" y="4.5" width="13" height="12" rx="2.4" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
        '<path d="M10.5 7 L11.6 9.6 L14.2 10.5 L11.6 11.4 L10.5 14 L9.4 11.4 L6.8 10.5 L9.4 9.6 Z" fill="{{GOLD}}"/>'
    ),
    "pic_corrections": _wrap(
        '<circle cx="12" cy="12" r="4.6" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M12 7.4 A4.6 4.6 0 0 1 12 16.6 Z" fill="{{ACCENT}}"/>'
        '<path d="M12 2.5 V5 M12 19 V21.5 M2.5 12 H5 M19 12 H21.5 M5.3 5.3 L7 7 M17 17 L18.7 18.7 M18.7 5.3 L17 7 M7 17 L5.3 18.7" stroke="{{GOLD}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "pic_recolor": _wrap(
        '<rect x="3" y="5" width="18" height="14" rx="1.8" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<path d="M4 17.5 L9 11 L12 14.4 V17.5 Z" fill="{{MUTED}}"/>'
        '<path d="M12 14.4 L12.5 15 L15 12.5 L20 17.5 H12 Z" fill="{{ACCENT}}"/>'
        '<circle cx="16.5" cy="8.8" r="1.7" fill="{{GOLD}}"/>'
        '<line x1="12" y1="5" x2="12" y2="19" stroke="{{DANGER}}" stroke-width="1.4"/>'
    ),
    "pic_transparency": _wrap(
        '<rect x="3" y="5" width="18" height="14" rx="1.8" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<path d="M4 6 H8 V10 H4 Z M12 6 H16 V10 H12 Z M8 10 H12 V14 H8 Z M16 10 H20 V14 H16 Z M4 14 H8 V18 H4 Z M12 14 H16 V18 H12 Z" fill="{{MUTED}}" opacity="0.6"/>'
        '<path d="M4 18 L20 6 V18 Z" fill="{{ACCENT}}" opacity="0.75"/>'
    ),
    "pic_crop": _wrap(
        '<path d="M7 2.5 V17 H21.5" fill="none" stroke="{{FG}}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M2.5 7 H17 V21.5" fill="none" stroke="{{ACCENT}}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M8.5 15.5 L11.5 11.5 L13.5 13.5 L15.5 11.8 V15.5 Z" fill="{{BLUE}}"/>'
    ),
    "pic_reset": _wrap(
        '<rect x="3" y="5" width="18" height="14" rx="1.8" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<path d="M4 17.5 L9 11 L12.5 15 L15 12.5 L20 17.5 Z" fill="{{ACCENT}}"/>'
        '<circle cx="17.5" cy="17.5" r="5" fill="{{SURFACE}}" stroke="{{BLUE}}" stroke-width="1.3"/>'
        '<path d="M15.2 17.8 A2.4 2.4 0 1 0 16.2 15.6 M16.6 14 L15.7 15.9 L17.6 16.7" fill="none" stroke="{{BLUE}}" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "rotate_obj": _wrap(
        '<rect x="3.5" y="11" width="11" height="9.5" rx="1.6" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
        '<path d="M8 6.5 C13 3 19.5 5.5 19.5 13" fill="none" stroke="{{BLUE}}" stroke-width="1.8" stroke-linecap="round"/>'
        '<path d="M16.8 11.5 L19.5 14.6 L22 11.5" fill="none" stroke="{{BLUE}}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "snap_obj": _wrap(
        '<line x1="5" y1="2.5" x2="5" y2="21.5" stroke="{{DANGER}}" stroke-width="1.5" stroke-dasharray="2.6 1.8"/>'
        '<rect x="5" y="4" width="9" height="6" rx="1" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="5" y="14" width="14.5" height="6" rx="1" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
        '<circle cx="14" cy="7" r="1.8" fill="{{BLUE}}"/>'
        '<circle cx="19.5" cy="17" r="1.8" fill="{{BLUE}}"/>'
    ),
    "format_obj": _wrap(
        '<rect x="6.5" y="6.5" width="14" height="11" rx="1.6" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
        '<path d="M6.5 3 H20.5 M6.5 1.8 V4.2 M20.5 1.8 V4.2 M3 6.5 V17.5 M1.8 6.5 H4.2 M1.8 17.5 H4.2" fill="none" stroke="{{BLUE}}" stroke-width="1.4" stroke-linecap="round"/>'
        '<path d="M10 14.5 L13.5 9 L17 14.5 M11.2 12.8 H15.8" fill="none" stroke="{{FG}}" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "bring_front": _wrap(
        '<rect x="9.5" y="9.5" width="11" height="11" rx="2" fill="{{SURFACE}}" stroke="{{MUTED}}" stroke-width="1.4"/>'
        '<rect x="3.5" y="3.5" width="12.5" height="12.5" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.7"/>'
    ),
    "send_back": _wrap(
        '<rect x="9.5" y="9.5" width="11" height="11" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<rect x="3.5" y="3.5" width="11.5" height="11.5" rx="2" fill="{{SURFACE}}" stroke="{{BLUE}}" stroke-width="1.6"/>'
    ),
    "delete_obj": _wrap(
        '<rect x="3.5" y="4.5" width="14" height="14" rx="2.5" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<circle cx="17.5" cy="17.5" r="4.5" fill="{{DANGER_TINT}}" stroke="{{DANGER}}" stroke-width="1.5"/>'
        '<path d="M15.7 15.7 L19.3 19.3 M19.3 15.7 L15.7 19.3" stroke="{{DANGER}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
}

_PAGE_FORMULAS: dict[str, str] = {
    "margins": _wrap(
        '<rect x="4.5" y="3" width="15" height="18" rx="1.8" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="7.5" y="6" width="9" height="12" fill="none" stroke="{{BLUE}}" stroke-width="1.3" stroke-dasharray="2.2 1.8"/>'
        '<path d="M4.5 6 H7.5 M16.5 6 H19.5 M4.5 18 H7.5 M16.5 18 H19.5" stroke="{{ACCENT}}" stroke-width="1.2"/>'
    ),
    "orientation": _wrap(
        '<rect x="4" y="3" width="11" height="14" rx="1.6" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="8.5" y="9" width="12.5" height="10" rx="1.6" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<path d="M17.5 4 A4.5 4.5 0 0 1 20 8 M17 5.5 L17.5 3.5 L19.5 4" fill="none" stroke="{{BLUE}}" stroke-width="1.4" stroke-linecap="round"/>'
    ),
    "paper_size": _wrap(
        '<rect x="5" y="3.5" width="13.5" height="17" rx="1.8" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M21 5 V19 M19.5 6.5 L21 4.5 L22.5 6.5 M19.5 17.5 L21 19.5 L22.5 17.5" fill="none" stroke="{{BLUE}}" stroke-width="1.3" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M7.5 9 H15.5 M7.5 13 H13.5" stroke="{{MUTED}}" stroke-width="1.4" stroke-linecap="round"/>'
    ),
    "print_area": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="5.5" y="6" width="11" height="10" rx="1" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5" stroke-dasharray="2.5 1.5"/>'
    ),
    "print_titles": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="3.5" y="4" width="17" height="4.5" rx="1" fill="{{ACCENT}}"/>'
        '<rect x="3.5" y="8.5" width="4.5" height="11.5" rx="1" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.2"/>'
    ),
    "breaks": _wrap(
        '<rect x="4.5" y="3" width="15" height="6.8" rx="1.4" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<line x1="2.5" y1="12" x2="21.5" y2="12" stroke="{{BLUE}}" stroke-width="1.8" stroke-dasharray="3 2" stroke-linecap="round"/>'
        '<rect x="4.5" y="14.2" width="15" height="6.8" rx="1.4" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
    ),
    "gridlines": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M9.2 4.5 V19.5 M14.8 4.5 V19.5 M4 9.5 H20 M4 14.5 H20" stroke="{{ACCENT}}" stroke-width="1.3"/>'
    ),
    "headings": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="3.5" y="4" width="17" height="4.5" rx="1" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.3"/>'
        '<rect x="3.5" y="8.5" width="4.8" height="11.5" rx="1" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.3"/>'
    ),
    "rtl": _wrap(
        '<rect x="3" y="4" width="18" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="16.2" y="4.5" width="4.3" height="15" fill="{{BLUE_TINT}}"/>'
        '<path d="M14.5 12 H6.5 M9.5 9 L6.5 12 L9.5 15" fill="none" stroke="{{BLUE}}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "scale_width": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<path d="M6.5 12 H17.5 M9 9.5 L6.5 12 L9 14.5 M15 9.5 L17.5 12 L15 14.5" fill="none" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "scale_height": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<path d="M12 6.5 V17.5 M9.5 9 L12 6.5 L14.5 9 M9.5 15 L12 17.5 L14.5 15" fill="none" stroke="{{BLUE}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "scale_pct": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<circle cx="8.5" cy="9" r="1.8" fill="none" stroke="{{FG}}" stroke-width="1.5"/>'
        '<circle cx="15.5" cy="15" r="1.8" fill="none" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M16 8 L8 16" stroke="{{BLUE}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "autosum": _wrap(
        '<path d="M18 5.5 H6.5 L13.5 12 L6.5 18.5 H18" fill="none" stroke="{{ACCENT}}" stroke-width="2.3" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "insert_function": _wrap(
        '<path d="M11 5.5 C9 5.5 8 7 8 10 V19 M5.5 11.5 H11" fill="none" stroke="{{ACCENT}}" stroke-width="2.0" stroke-linecap="round"/>'
        '<path d="M13.5 12 L19 18.5 M19 12 L13.5 18.5" fill="none" stroke="{{BLUE}}" stroke-width="1.9" stroke-linecap="round"/>'
    ),
    "name_manager": _wrap(
        '<path d="M3.5 5 H12.5 L20.5 13 L13 20.5 L3.5 11 Z" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.6" stroke-linejoin="round"/>'
        '<circle cx="8" cy="9.5" r="1.6" fill="{{FG}}"/>'
    ),
    "trace_precedents": _wrap(
        '<circle cx="6" cy="7" r="2.2" fill="{{BLUE}}"/>'
        '<circle cx="6" cy="16.5" r="2.2" fill="{{BLUE}}"/>'
        '<rect x="14.5" y="9" width="6.5" height="6" rx="1.2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<path d="M8.5 8 L14 11 M8.5 16 L14 13" stroke="{{BLUE}}" stroke-width="1.6" stroke-linecap="round"/>'
    ),
    "trace_dependents": _wrap(
        '<rect x="3" y="9" width="6.5" height="6" rx="1.2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<circle cx="18" cy="7" r="2.2" fill="{{BLUE}}"/>'
        '<circle cx="18" cy="16.5" r="2.2" fill="{{BLUE}}"/>'
        '<path d="M9.8 11 L15.5 8 M9.8 13 L15.5 16" stroke="{{BLUE}}" stroke-width="1.6" stroke-linecap="round"/>'
    ),
    "remove_arrows": _wrap(
        '<path d="M4.5 12 H16 M13 9 L16 12 L13 15" fill="none" stroke="{{BLUE}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
        '<circle cx="17.5" cy="17.5" r="4.2" fill="{{DANGER_TINT}}" stroke="{{DANGER}}" stroke-width="1.4"/>'
        '<path d="M15.8 15.8 L19.2 19.2 M19.2 15.8 L15.8 19.2" stroke="{{DANGER}}" stroke-width="1.6" stroke-linecap="round"/>'
    ),
    "show_formulas": _wrap(
        '<rect x="3" y="4.5" width="18" height="15" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M6 10 H10.5 M6 13.8 H10.5 M14.5 8.2 C13.2 8.2 12.8 9.2 12.8 11.2 V16.5 M11.5 12 H15" fill="none" stroke="{{ACCENT}}" stroke-width="1.6" stroke-linecap="round"/>'
    ),
    "evaluate_formula": _wrap(
        '<circle cx="10.5" cy="10.5" r="6.5" fill="{{GOLD_TINT}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M11 7.2 C9.5 7.2 9 8.5 9 10.5 V14 M7.8 10.5 H11.5" fill="none" stroke="{{ACCENT}}" stroke-width="1.5" stroke-linecap="round"/>'
        '<path d="M15.5 15.5 L20.5 20.5" stroke="{{BLUE}}" stroke-width="2.1" stroke-linecap="round"/>'
    ),
    "watch_window": _wrap(
        '<rect x="2.5" y="4.5" width="19" height="15" rx="2.2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M5 12 C7.5 8.5 16.5 8.5 19 12 C16.5 15.5 7.5 15.5 5 12 Z" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5" stroke-linejoin="round"/>'
        '<circle cx="12" cy="12" r="2.2" fill="{{ACCENT}}"/>'
    ),
    "calc_options": _wrap(
        '<circle cx="12" cy="12" r="3.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
        '<path d="M12 3.5 V6 M12 18 V20.5 M3.5 12 H6 M18 12 H20.5 M6 6 L7.8 7.8 M16.2 16.2 L18 18 M18 6 L16.2 7.8 M7.8 16.2 L6 18" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>'
    ),
    "recalculate": _wrap(
        '<path d="M19.5 11 A7.5 7.5 0 0 0 6.8 6.8 M4.5 13 A7.5 7.5 0 0 0 17.2 17.2" fill="none" stroke="{{ACCENT}}" stroke-width="1.8" stroke-linecap="round"/>'
        '<path d="M5.5 4.2 V7.5 H8.8 M18.5 19.8 V16.5 H15.2" fill="none" stroke="{{BLUE}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
        '<polygon points="12.8,7.5 9.8,12.5 12,12.5 11,16.5 14.5,11.5 12.2,11.5" fill="{{GOLD}}"/>'
    ),
    "recalc_sheet": _wrap(
        '<rect x="3.5" y="3.5" width="14" height="16" rx="1.8" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<path d="M4 8.5 H17 M9.5 4 V19" stroke="{{MUTED}}" stroke-width="1.1"/>'
        '<path d="M20.5 13.5 A4.2 4.2 0 1 0 20.5 18.5" fill="none" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round"/>'
        '<path d="M20.5 11.2 V14.2 H17.5" fill="none" stroke="{{ACCENT}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "fn_recent": _wrap(
        '<circle cx="12" cy="12" r="8.2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.6"/>'
        '<path d="M12 7.5 V12.2 L15.5 14" fill="none" stroke="{{BLUE}}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M4.5 8.5 C6 5.2 9 3.8 12 3.8" fill="none" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "fn_financial": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2.2" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.5"/>'
        '<path d="M12 7 V17 M14.8 9 C14.8 7.8 9.2 7.8 9.2 9.8 C9.2 11.8 14.8 11.8 14.8 14 C14.8 15.8 9.2 15.8 9.2 14.5" fill="none" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "fn_logical": _wrap(
        '<circle cx="6.2" cy="7.5" r="2.6" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<circle cx="6.2" cy="16.5" r="2.6" fill="{{DANGER_TINT}}" stroke="{{DANGER}}" stroke-width="1.5"/>'
        '<rect x="14.5" y="9" width="6.5" height="6" rx="1.4" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5"/>'
        '<path d="M8.8 8 L14.5 11.2 M8.8 16 L14.5 12.8" stroke="{{FG}}" stroke-width="1.5" stroke-linecap="round"/>'
    ),
    "fn_text": _wrap(
        '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M7.5 8.2 H16.5 M12 8.2 V16.2" fill="none" stroke="{{BLUE}}" stroke-width="2.0" stroke-linecap="round"/>'
        '<path d="M7 16.2 H10.5" stroke="{{ACCENT}}" stroke-width="1.5" stroke-linecap="round"/>'
    ),
    "fn_datetime": _wrap(
        '<rect x="3.5" y="5" width="17" height="15" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="3.5" y="5" width="17" height="4.2" rx="1.2" fill="{{ACCENT}}"/>'
        '<path d="M8 3.2 V6.2 M16 3.2 V6.2" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round"/>'
        '<circle cx="12" cy="14.2" r="3.4" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.3"/>'
        '<path d="M12 12.4 V14.2 L13.4 15" fill="none" stroke="{{FG}}" stroke-width="1.3" stroke-linecap="round"/>'
    ),
    "fn_lookup": _wrap(
        '<rect x="3.5" y="4" width="13.5" height="13.5" rx="1.8" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<path d="M3.5 8.8 H17 M9.5 4 V17.5" stroke="{{MUTED}}" stroke-width="1.2"/>'
        '<circle cx="15.5" cy="15.5" r="4.2" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5"/>'
        '<path d="M18.6 18.6 L21.2 21.2" stroke="{{BLUE}}" stroke-width="1.9" stroke-linecap="round"/>'
    ),
    "fn_math": _wrap(
        '<polygon points="4.5,19.5 18.5,19.5 18.5,5.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6" stroke-linejoin="round"/>'
        '<path d="M9.5 19.5 A5 5 0 0 0 13.5 15" fill="none" stroke="{{BLUE}}" stroke-width="1.5" stroke-linecap="round"/>'
        '<path d="M6.5 6.5 H11.5 M9 4 V9" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "fn_more": _wrap(
        '<rect x="3.5" y="4.5" width="7" height="7" rx="1.4" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.4"/>'
        '<rect x="13" y="4.5" width="7" height="7" rx="1.4" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.4"/>'
        '<rect x="3.5" y="13.5" width="7" height="7" rx="1.4" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.4"/>'
        '<path d="M16.5 14 V20 M13.5 17 H19.5" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>'
    ),
}

_DATA_BI: dict[str, str] = {
    "import_csv": _wrap(
        '<rect x="7" y="3.5" width="13.5" height="17" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M10.5 8 H17.5 M10.5 11.5 H17.5 M10.5 15 H17.5" stroke="{{MUTED}}" stroke-width="1.4" stroke-linecap="round"/>'
        '<path d="M2.5 12 H10 M7.5 9.2 L10.2 12 L7.5 14.8" fill="none" stroke="{{ACCENT}}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "power_query": _wrap(
        '<rect x="3" y="4" width="18" height="16" rx="2.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
        '<path d="M7.5 15 V9.2 H10.2 A2.2 2.2 0 0 1 10.2 13 H7.5" fill="none" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
        '<circle cx="15.2" cy="12" r="2.8" fill="none" stroke="{{BLUE}}" stroke-width="1.7"/>'
        '<path d="M16.6 13.4 L18.5 15.5" stroke="{{BLUE}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "queries_pane": _wrap(
        '<rect x="3" y="4" width="18" height="16" rx="2.2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="13" y="4.5" width="7.5" height="15" rx="1" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.2"/>'
        '<path d="M6 9 H10.5 M6 12.5 H10.5 M6 16 H9.5" stroke="{{MUTED}}" stroke-width="1.3" stroke-linecap="round"/>'
    ),
    "refresh_all": _wrap(
        '<path d="M19.5 11 A7.5 7.5 0 0 0 6.5 6.8 M4.5 13 A7.5 7.5 0 0 0 17.5 17.2" fill="none" stroke="{{ACCENT}}" stroke-width="1.9" stroke-linecap="round"/>'
        '<path d="M5.5 4.2 V7.5 H8.8 M18.5 19.8 V16.5 H15.2" fill="none" stroke="{{BLUE}}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "data_model": _wrap(
        '<rect x="3" y="3.5" width="8.5" height="6.5" rx="1.4" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<rect x="12.5" y="14" width="8.5" height="6.5" rx="1.4" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5"/>'
        '<path d="M11.5 6.8 H16.8 V14" fill="none" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "add_to_model": _wrap(
        '<rect x="3" y="4" width="12" height="11" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="3" y="4" width="12" height="3.8" rx="1.2" fill="{{BLUE}}"/>'
        '<circle cx="17.5" cy="17.5" r="4.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<path d="M17.5 15.3 V19.7 M15.3 17.5 H19.7" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "sort_asc": _wrap(
        '<path d="M5.5 10.5 L8 4.5 L10.5 10.5 M6.3 8.8 H9.7" fill="none" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M5.5 14 H10.5 L5.5 19.5 H10.5" fill="none" stroke="{{BLUE}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M16.5 5 V19 M13.8 16.2 L16.5 19.2 L19.2 16.2" fill="none" stroke="{{ACCENT}}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "sort_desc": _wrap(
        '<path d="M5.5 4.5 H10.5 L5.5 10 H10.5" fill="none" stroke="{{BLUE}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M5.5 19.5 L8 13.5 L10.5 19.5 M6.3 17.8 H9.7" fill="none" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M16.5 19 V5 M13.8 7.8 L16.5 4.8 L19.2 7.8" fill="none" stroke="{{ACCENT}}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "sort_dialog": _wrap(
        '<rect x="3" y="4" width="18" height="16" rx="2.2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M6.5 8.5 H12 M6.5 12.5 H12 M6.5 16.5 H12" stroke="{{FG}}" stroke-width="1.5" stroke-linecap="round"/>'
        '<path d="M16.5 7.5 V17 M14.5 15 L16.5 17.2 L18.5 15" fill="none" stroke="{{ACCENT}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "filter": _wrap(
        '<polygon points="3.5,5 20.5,5 14,13 14,19.5 10,17.5 10,13" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.6" stroke-linejoin="round"/>'
    ),
    "filter_clear": _wrap(
        '<polygon points="3,5 18,5 12.2,12 12.2,18 8.8,16.5 8.8,12" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5" stroke-linejoin="round"/>'
        '<circle cx="17.5" cy="17.5" r="4.2" fill="{{DANGER_TINT}}" stroke="{{DANGER}}" stroke-width="1.4"/>'
        '<path d="M15.8 15.8 L19.2 19.2 M19.2 15.8 L15.8 19.2" stroke="{{DANGER}}" stroke-width="1.6" stroke-linecap="round"/>'
    ),
    "filter_reapply": _wrap(
        '<polygon points="3,5 18,5 12.2,12 12.2,18 8.8,16.5 8.8,12" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5" stroke-linejoin="round"/>'
        '<path d="M15 17 A3.5 3.5 0 1 1 18.5 20.5 M18.5 15 V17.5 H16" fill="none" stroke="{{BLUE}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "text_to_columns": _wrap(
        '<rect x="3.5" y="4" width="17" height="4.5" rx="1.2" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.4"/>'
        '<path d="M12 8.8 V12.5 M7 11 H17 M7 11 V13.5 M17 11 V13.5" fill="none" stroke="{{FG}}" stroke-width="1.4" stroke-linecap="round"/>'
        '<rect x="3.5" y="14" width="5" height="6" rx="1" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.3"/>'
        '<rect x="9.5" y="14" width="5" height="6" rx="1" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.3"/>'
        '<rect x="15.5" y="14" width="5" height="6" rx="1" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.3"/>'
    ),
    "flash_fill": _wrap(
        '<rect x="3.5" y="4" width="11" height="16" rx="1.8" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<path d="M3.5 9.5 H14.5 M3.5 14.5 H14.5" stroke="{{MUTED}}" stroke-width="1.2"/>'
        '<polygon points="17.5,3.5 12,12 16,12 14,20.5 21,10.5 17,10.5" fill="{{GOLD}}" stroke="{{GOLD}}" stroke-width="0.8" stroke-linejoin="round"/>'
    ),
    "remove_duplicates": _wrap(
        '<rect x="3" y="4" width="12" height="3.2" rx="1" fill="{{BLUE}}"/>'
        '<rect x="3" y="9" width="12" height="3.2" rx="1" fill="{{DANGER}}"/>'
        '<rect x="3" y="14" width="12" height="3.2" rx="1" fill="{{ACCENT}}"/>'
        '<circle cx="17.5" cy="17.5" r="4.2" fill="{{DANGER_TINT}}" stroke="{{DANGER}}" stroke-width="1.4"/>'
        '<path d="M15.8 17.5 H19.2" stroke="{{DANGER}}" stroke-width="1.8" stroke-linecap="round"/>'
    ),
    "data_validation": _wrap(
        '<rect x="3.5" y="4.5" width="12" height="6" rx="1.4" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.4"/>'
        '<path d="M6.5 7.5 L8.2 9.2 L12 5.8" fill="none" stroke="{{ACCENT}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
        '<rect x="3.5" y="13.5" width="12" height="6" rx="1.4" fill="{{DANGER_TINT}}" stroke="{{DANGER}}" stroke-width="1.4"/>'
        '<circle cx="18.2" cy="16.5" r="3.2" fill="none" stroke="{{DANGER}}" stroke-width="1.5"/>'
        '<line x1="16" y1="14.3" x2="20.4" y2="18.7" stroke="{{DANGER}}" stroke-width="1.5"/>'
    ),
    "circle_invalid": _wrap(
        '<rect x="4" y="6" width="16" height="12" rx="1.6" fill="{{SURFACE}}" stroke="{{MUTED}}" stroke-width="1.3"/>'
        '<ellipse cx="12" cy="12" rx="9" ry="5.5" fill="none" stroke="{{DANGER}}" stroke-width="2.0"/>'
    ),
    "subtotal": _wrap(
        '<path d="M6 4 V20 M6 6 H9 M6 18 H9" fill="none" stroke="{{BLUE}}" stroke-width="1.6" stroke-linecap="round"/>'
        '<path d="M11 6.5 H20 M11 11 H20" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round"/>'
        '<rect x="10.5" y="15" width="10" height="4.2" rx="1" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.4"/>'
    ),
    "group": _wrap(
        '<rect x="4" y="5" width="6.5" height="6.5" rx="1.2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.4"/>'
        '<path d="M7.2 6.8 V9.8 M5.7 8.3 H8.7" stroke="{{ACCENT}}" stroke-width="1.4" stroke-linecap="round"/>'
        '<path d="M12.5 7 H20 M12.5 11.5 H20 M12.5 16 H20 M7.2 11.5 V16 H10.5" fill="none" stroke="{{FG}}" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "ungroup": _wrap(
        '<rect x="4" y="5" width="6.5" height="6.5" rx="1.2" fill="{{DANGER_TINT}}" stroke="{{DANGER}}" stroke-width="1.4"/>'
        '<path d="M5.7 8.3 H8.7" stroke="{{DANGER}}" stroke-width="1.4" stroke-linecap="round"/>'
        '<path d="M12.5 7 H20 M12.5 11.5 H20 M12.5 16 H20 M7.2 11.5 V16 H10.5" fill="none" stroke="{{FG}}" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "goal_seek": _wrap(
        '<circle cx="11.5" cy="12.5" r="8" fill="none" stroke="{{BLUE}}" stroke-width="1.6"/>'
        '<circle cx="11.5" cy="12.5" r="4.5" fill="{{DANGER_TINT}}" stroke="{{DANGER}}" stroke-width="1.5"/>'
        '<circle cx="11.5" cy="12.5" r="1.6" fill="{{DANGER}}"/>'
        '<path d="M20 4 L12.5 11.5" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>'
    ),
    "solver": _wrap(
        '<line x1="5" y1="6.5" x2="19" y2="6.5" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
        '<circle cx="9.5" cy="6.5" r="2.2" fill="{{BLUE}}"/>'
        '<line x1="5" y1="12" x2="19" y2="12" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
        '<circle cx="15" cy="12" r="2.2" fill="{{ACCENT}}"/>'
        '<line x1="5" y1="17.5" x2="19" y2="17.5" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
        '<circle cx="8" cy="17.5" r="2.2" fill="{{GOLD}}"/>'
    ),
    "data_analysis": _wrap(
        '<path d="M3.5 18 C6.5 18 8 6 12 6 C16 6 17.5 18 20.5 18" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.8" stroke-linecap="round"/>'
        '<line x1="3" y1="19" x2="21" y2="19" stroke="{{FG}}" stroke-width="1.5" stroke-linecap="round"/>'
        '<line x1="12" y1="6.5" x2="12" y2="19" stroke="{{BLUE}}" stroke-width="1.2" stroke-dasharray="2 2"/>'
    ),
}

_REVIEW_VIEW_DEV: dict[str, str] = {
    "new_comment": _wrap(
        '<path d="M4 5.5 A2 2 0 0 1 6 3.5 H18 A2 2 0 0 1 20 5.5 V14.5 A2 2 0 0 1 18 16.5 H9.5 L5.5 20 V16.5 H6 A2 2 0 0 1 4 14.5 Z" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.6" stroke-linejoin="round"/>'
        '<path d="M12 7 V13 M9 10 H15" stroke="{{ACCENT}}" stroke-width="1.8" stroke-linecap="round"/>'
    ),
    "edit_comment": _wrap(
        '<path d="M3.5 5 A2 2 0 0 1 5.5 3 H16.5 A2 2 0 0 1 18.5 5 V13 A2 2 0 0 1 16.5 15 H8.5 L5 18.5 V15 H5.5 A2 2 0 0 1 3.5 13 Z" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.5" stroke-linejoin="round"/>'
        '<path d="M13 19 L19.5 12.5 L21.5 14.5 L15 21 H13 Z" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.4" stroke-linejoin="round"/>'
    ),
    "delete_comment": _wrap(
        '<path d="M3.5 5 A2 2 0 0 1 5.5 3 H16.5 A2 2 0 0 1 18.5 5 V13 A2 2 0 0 1 16.5 15 H8.5 L5 18.5 V15 H5.5 A2 2 0 0 1 3.5 13 Z" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5" stroke-linejoin="round"/>'
        '<circle cx="17.5" cy="17.5" r="4.2" fill="{{DANGER_TINT}}" stroke="{{DANGER}}" stroke-width="1.4"/>'
        '<path d="M15.8 15.8 L19.2 19.2 M19.2 15.8 L15.8 19.2" stroke="{{DANGER}}" stroke-width="1.6" stroke-linecap="round"/>'
    ),
    "show_comments": _wrap(
        '<rect x="6" y="3.5" width="14.5" height="10" rx="2" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.4"/>'
        '<path d="M3.5 8 A1.8 1.8 0 0 1 5.3 6.2 H15.2 A1.8 1.8 0 0 1 17 8 V15 A1.8 1.8 0 0 1 15.2 16.8 H8.5 L5 20 V16.8 H5.3 A1.8 1.8 0 0 1 3.5 15 Z" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.5" stroke-linejoin="round"/>'
    ),
    "threaded_comments": _wrap(
        '<path d="M3.5 4.5 A1.8 1.8 0 0 1 5.3 2.7 H17.7 A1.8 1.8 0 0 1 19.5 4.5 V12.5 A1.8 1.8 0 0 1 17.7 14.3 H9 L5.5 17.8 V14.3 H5.3 A1.8 1.8 0 0 1 3.5 12.5 Z" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5" stroke-linejoin="round"/>'
        '<path d="M9.5 17 H19 V20.5 L15.5 18 H9.5" fill="none" stroke="{{ACCENT}}" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "protect_sheet": _wrap(
        '<rect x="3" y="4" width="14" height="14" rx="1.8" fill="{{SURFACE}}" stroke="{{MUTED}}" stroke-width="1.4"/>'
        '<path d="M12.5 11.5 V9.5 A2.5 2.5 0 0 1 17.5 9.5 V11.5" fill="none" stroke="{{FG}}" stroke-width="1.6"/>'
        '<rect x="11" y="11.5" width="8" height="7" rx="1.4" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.5"/>'
    ),
    "protect_workbook": _wrap(
        '<path d="M12 3 L19.5 6 V11.5 C19.5 16.5 16 19.5 12 21 C8 19.5 4.5 16.5 4.5 11.5 V6 Z" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6" stroke-linejoin="round"/>'
        '<path d="M9.8 11 V9.8 A2.2 2.2 0 0 1 14.2 9.8 V11" fill="none" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="9" y="11" width="6" height="5" rx="1" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.4"/>'
    ),
    "allow_edit_ranges": _wrap(
        '<rect x="3.5" y="4.5" width="14" height="14" rx="1.8" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="5.5" y="6.5" width="6" height="5" rx="1" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.4"/>'
        '<path d="M15.5 12 V10 A2 2 0 0 1 19 8.8" fill="none" stroke="{{BLUE}}" stroke-width="1.5" stroke-linecap="round"/>'
        '<rect x="13" y="12.5" width="7.5" height="6.5" rx="1.2" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.4"/>'
    ),
    "inspect_document": _wrap(
        '<path d="M5 3 H13.5 L17.5 7 V20 H5 Z" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5" stroke-linejoin="round"/>'
        '<circle cx="14.5" cy="14.5" r="4.2" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5"/>'
        '<path d="M17.6 17.6 L20.8 20.8" stroke="{{FG}}" stroke-width="1.9" stroke-linecap="round"/>'
    ),
    "digital_signatures": _wrap(
        '<circle cx="12" cy="9.5" r="5.5" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.6"/>'
        '<path d="M9.5 14.5 L8.5 21 L12 18.8 L15.5 21 L14.5 14.5" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.4" stroke-linejoin="round"/>'
        '<path d="M9.8 9.5 L11.4 11 L14.5 8" fill="none" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "coauthor": _wrap(
        '<circle cx="8.5" cy="8.5" r="3" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<path d="M3.5 19 C3.5 15.5 13.5 15.5 13.5 19" fill="none" stroke="{{ACCENT}}" stroke-width="1.6" stroke-linecap="round"/>'
        '<circle cx="16" cy="8.5" r="2.6" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.4"/>'
        '<path d="M14 18.5 C14.5 15.5 20.5 15.5 20.5 18.5" fill="none" stroke="{{BLUE}}" stroke-width="1.5" stroke-linecap="round"/>'
    ),
    "track_changes": _wrap(
        '<rect x="4" y="3.5" width="16" height="17" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M7.5 8 H16.5 M7.5 12 H16.5 M7.5 16 H13" stroke="{{MUTED}}" stroke-width="1.4" stroke-linecap="round"/>'
        '<line x1="7.5" y1="12" x2="14" y2="12" stroke="{{DANGER}}" stroke-width="1.7" stroke-linecap="round"/>'
        '<circle cx="16.8" cy="16.2" r="2.5" fill="{{ACCENT}}"/>'
    ),
    "accessibility": _wrap(
        '<circle cx="12" cy="12" r="8.5" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.6"/>'
        '<circle cx="12" cy="7.5" r="1.5" fill="{{FG}}"/>'
        '<path d="M7.5 10.8 H16.5 M12 10.8 V14.5 L9.8 18 M12 14.5 L14.2 18" fill="none" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "ink_pen": _wrap(
        '<path d="M16.5 3.5 L20.5 7.5 L9 19 L4 20 L5 15 Z" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.6" stroke-linejoin="round"/>'
        '<line x1="14" y1="6" x2="18" y2="10" stroke="{{FG}}" stroke-width="1.4"/>'
    ),
    "ink_highlighter": _wrap(
        '<path d="M15.5 3.5 L20.5 8.5 L10 19 H5 V14 Z" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.6" stroke-linejoin="round"/>'
        '<line x1="4" y1="20.5" x2="19" y2="20.5" stroke="{{GOLD}}" stroke-width="2.2" stroke-linecap="round"/>'
    ),
    "ink_eraser": _wrap(
        '<path d="M14 4 L20.5 10.5 L12.5 18.5 H6.5 L3.5 15.5 Z" fill="{{DANGER_TINT}}" stroke="{{DANGER}}" stroke-width="1.6" stroke-linejoin="round"/>'
        '<line x1="8.5" y1="9" x2="15.5" y2="16" stroke="{{FG}}" stroke-width="1.5"/>'
    ),
    "ink_to_shape": _wrap(
        '<path d="M3.5 17 C5 12 7 15 9 11" fill="none" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
        '<polygon points="15.5,5 10.5,17 20.5,17" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6" stroke-linejoin="round"/>'
    ),
    "ink_clear": _wrap(
        '<path d="M4 14 C6.5 9 9 16 12 11" fill="none" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
        '<circle cx="17" cy="16.5" r="4.2" fill="{{DANGER_TINT}}" stroke="{{DANGER}}" stroke-width="1.4"/>'
        '<path d="M15.3 14.8 L18.7 18.2 M18.7 14.8 L15.3 18.2" stroke="{{DANGER}}" stroke-width="1.6" stroke-linecap="round"/>'
    ),
    "view_normal": _wrap(
        '<rect x="3" y="4" width="18" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M9 4.5 V19.5 M15 4.5 V19.5 M3.5 9.5 H20.5 M3.5 14.5 H20.5" stroke="{{ACCENT}}" stroke-width="1.2"/>'
    ),
    "view_page_layout": _wrap(
        '<rect x="4" y="3" width="16" height="18" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="6" y="5" width="12" height="3" rx="0.8" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.1"/>'
        '<path d="M6.5 11 H17.5 M6.5 14.5 H17.5 M6.5 18 H13.5" stroke="{{MUTED}}" stroke-width="1.3" stroke-linecap="round"/>'
    ),
    "view_page_break": _wrap(
        '<rect x="3" y="4" width="18" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M3.5 12 H20.5 M12 4.5 V19.5" stroke="{{BLUE}}" stroke-width="1.6" stroke-dasharray="2.5 2"/>'
    ),
    "custom_views": _wrap(
        '<rect x="3" y="3.5" width="13" height="11" rx="1.6" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="7.5" y="8" width="13.5" height="11.5" rx="1.6" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5"/>'
    ),
    "formula_bar": _wrap(
        '<rect x="2.5" y="7" width="19" height="10" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="4" y="9" width="4.5" height="6" rx="1" fill="{{TINT}}"/>'
        '<line x1="10.5" y1="12" x2="19" y2="12" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "zoom_100": _wrap(
        '<circle cx="10.5" cy="10.5" r="6.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
        '<path d="M8.5 8.5 V12.5 M12.5 8.5 V12.5 M10.5 9.8 V9.9 M10.5 11.4 V11.5" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>'
        '<path d="M15.4 15.4 L20.5 20.5" stroke="{{FG}}" stroke-width="2.1" stroke-linecap="round"/>'
    ),
    "freeze_panes": _wrap(
        '<rect x="3" y="4" width="18" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="3.5" y="4.5" width="17" height="4.8" fill="{{BLUE_TINT}}"/>'
        '<rect x="3.5" y="4.5" width="5" height="15" fill="{{BLUE_TINT}}"/>'
        '<path d="M3.5 9.5 H20.5 M8.8 4.5 V19.5" stroke="{{BLUE}}" stroke-width="1.7"/>'
    ),
    "unfreeze_panes": _wrap(
        '<rect x="3" y="4" width="18" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<path d="M3.5 9.5 H20.5 M8.8 4.5 V19.5" stroke="{{MUTED}}" stroke-width="1.3" stroke-dasharray="2.2 2"/>'
        '<circle cx="17.5" cy="17.5" r="4" fill="{{DANGER_TINT}}" stroke="{{DANGER}}" stroke-width="1.3"/>'
        '<path d="M15.8 15.8 L19.2 19.2 M19.2 15.8 L15.8 19.2" stroke="{{DANGER}}" stroke-width="1.4" stroke-linecap="round"/>'
    ),
    "split": _wrap(
        '<rect x="3" y="4" width="18" height="16" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M12 4.5 V19.5 M3.5 12 H20.5" stroke="{{BLUE}}" stroke-width="2.0"/>'
    ),
    "new_window": _wrap(
        '<rect x="3" y="3.5" width="13" height="11" rx="1.8" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="8" y="8.5" width="13" height="11.5" rx="1.8" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<path d="M14.5 12 V16.5 M12.2 14.2 H16.8" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round"/>'
    ),
    "arrange_all": _wrap(
        '<rect x="3" y="3.5" width="8" height="7.5" rx="1.4" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.4"/>'
        '<rect x="13" y="3.5" width="8" height="7.5" rx="1.4" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.4"/>'
        '<rect x="3" y="13" width="8" height="7.5" rx="1.4" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.4"/>'
        '<rect x="13" y="13" width="8" height="7.5" rx="1.4" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
    ),
    "switch_windows": _wrap(
        '<rect x="3" y="4" width="12.5" height="10.5" rx="1.6" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.4"/>'
        '<rect x="8.5" y="9" width="12.5" height="10.5" rx="1.6" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<path d="M16.5 4.5 H20 V8 M17 7 L20 4.5" fill="none" stroke="{{BLUE}}" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "camera": _wrap(
        '<rect x="3" y="6.5" width="18" height="13" rx="2.4" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M8.5 6.5 L10 4 H14 L15.5 6.5" fill="none" stroke="{{FG}}" stroke-width="1.5" stroke-linejoin="round"/>'
        '<circle cx="12" cy="13" r="3.6" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.6"/>'
    ),
    "vba_inspector": _wrap(
        '<rect x="3" y="4" width="18" height="16" rx="2.4" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M9 8.5 L5.8 12 L9 15.5 M15 8.5 L18.2 12 L15 15.5 M13 7.5 L11 16.5" fill="none" stroke="{{BLUE}}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "record_macro": _wrap(
        '<circle cx="12" cy="12" r="8.5" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.6"/>'
        '<circle cx="12" cy="12" r="4.8" fill="{{DANGER}}"/>'
    ),
    "macro_console": _wrap(
        '<rect x="3" y="4" width="18" height="16" rx="2.2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M6.5 9.5 L9.8 12 L6.5 14.5 M11.5 14.5 H15.5" fill="none" stroke="{{ACCENT}}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>'
    ),
    "form_controls": _wrap(
        '<rect x="3" y="4" width="18" height="7" rx="1.8" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5"/>'
        '<rect x="4" y="14" width="6" height="6" rx="1.2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.5"/>'
        '<path d="M5.4 17 L6.7 18.4 L8.8 15.6" fill="none" stroke="{{ACCENT}}" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>'
        '<line x1="12.5" y1="17" x2="20" y2="17" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round"/>'
    ),
    "xll_manager": _wrap(
        '<path d="M5 7 H9.5 A2 2 0 1 1 13.5 7 H18 V11.5 A2 2 0 1 1 18 15.5 V20 H5 Z" fill="{{GOLD_TINT}}" stroke="{{GOLD}}" stroke-width="1.6" stroke-linejoin="round"/>'
    ),
    "officejs": _wrap(
        '<polygon points="12,3 20,7.5 20,16.5 12,21 4,16.5 4,7.5" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.6" stroke-linejoin="round"/>'
        '<path d="M9.5 8.8 C8 8.8 8 11.2 7 12 C8 12.8 8 15.2 9.5 15.2 M14.5 8.8 C16 8.8 16 11.2 17 12 C16 12.8 16 15.2 14.5 15.2" fill="none" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round"/>'
    ),
    "help": _wrap(
        '<circle cx="12" cy="12" r="8.5" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.6"/>'
        '<path d="M9.5 9.2 A2.6 2.6 0 1 1 13.8 11.4 C12.8 12.2 12 12.8 12 14.2" fill="none" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>'
        '<circle cx="12" cy="17.2" r="1.1" fill="{{FG}}"/>'
    ),
    "shortcuts": _wrap(
        '<rect x="2.5" y="5.5" width="19" height="13" rx="2.2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<rect x="5" y="8.5" width="3" height="2.6" rx="0.6" fill="{{BLUE}}"/>'
        '<rect x="9.5" y="8.5" width="3" height="2.6" rx="0.6" fill="{{FG}}"/>'
        '<rect x="14" y="8.5" width="4.5" height="2.6" rx="0.6" fill="{{ACCENT}}"/>'
        '<rect x="6" y="13" width="12" height="2.6" rx="0.6" fill="{{MUTED}}"/>'
    ),
    "about": _wrap(
        '<circle cx="12" cy="12" r="8.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
        '<circle cx="12" cy="7.8" r="1.2" fill="{{ACCENT}}"/>'
        '<line x1="12" y1="11" x2="12" y2="17" stroke="{{FG}}" stroke-width="2.0" stroke-linecap="round"/>'
    ),
}

# Reconcile aliases cleanly onto the dedicated icon map
_REMAINING: dict[str, str] = {
    "refresh_pivot": _DATA_BI["refresh_all"],
    "page_setup": _wrap(
        '<rect x="4" y="3" width="13.5" height="17" rx="1.8" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>'
        '<path d="M7 7.5 H14 M7 11 H12" stroke="{{MUTED}}" stroke-width="1.4" stroke-linecap="round"/>'
        '<circle cx="17.2" cy="17.2" r="3.6" fill="{{BLUE_TINT}}" stroke="{{BLUE}}" stroke-width="1.5"/>'
        '<circle cx="17.2" cy="17.2" r="1.2" fill="{{BLUE}}"/>'
    ),
}

ALL_COMMAND_SVGS: dict[str, str] = {
    **_FILE_CLIPBOARD,
    **_FONT_ALIGN_NUMBER,
    **_CELLS_STYLES_TABLES,
    **_INSERT_CHARTS,
    **_PAGE_FORMULAS,
    **_DATA_BI,
    **_REVIEW_VIEW_DEV,
    **_REMAINING,
}


def build_command_svgs(repo_root: Path | None = None) -> list[Path]:
    root = repo_root or Path(__file__).resolve().parents[1]
    spec_path = root / "data" / "excel_spec" / "ribbon_commands.json"
    rc = json.loads(spec_path.read_text(encoding="utf-8"))

    expected_keys: set[str] = {"file_new", "file_open", "quick_print", "_fallback"}

    def _walk(node: object) -> None:
        if isinstance(node, dict):
            ik = node.get("icon_key")
            if isinstance(ik, str) and ik.strip():
                expected_keys.add(ik.strip())
            for v in node.values():
                _walk(v)
        elif isinstance(node, list):
            for v in node:
                _walk(v)

    _walk(rc)
    missing = sorted(expected_keys - set(ALL_COMMAND_SVGS.keys()))
    if missing:
        raise RuntimeError(f"Missing SVG definitions for command icon keys: {missing}")

    out_dir = root / "resources" / "icons" / "commands"
    out_dir.mkdir(parents=True, exist_ok=True)
    written: list[Path] = []
    for key, svg_txt in sorted(ALL_COMMAND_SVGS.items()):
        assert "<text" not in svg_txt.lower(), key
        ET.fromstring(svg_txt)
        p = out_dir / f"{key}.svg"
        p.write_text(svg_txt, encoding="utf-8", newline="\n")
        written.append(p)
    return written


if __name__ == "__main__":
    paths = build_command_svgs()
    print(f"GENERATED_COMMAND_SVGS={len(paths)}")
