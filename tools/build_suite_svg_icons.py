"""Draws the command icons of all HMS-ESUITE programs but HMS-ECELL (SVG, 24 x 24, no <text> tags).

The icons have the same hand as those of HMS-ECELL: lines of 1.5 to 1.7, a light fill, one colour that carries the
meaning and a small round badge for "new" and "remove".  Icons that mean the same in both are copied from there.
"""

from __future__ import annotations

from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = REPO_ROOT / "resources" / "icons" / "commands"
ECELL_DIR = REPO_ROOT / "ecell" / "resources" / "icons" / "commands"

# name here -> name in HMS-ECELL
_FROM_ECELL: dict[str, str] = {
    "save": "save", "open": "file_open", "new_doc": "file_new", "print": "quick_print", "undo": "undo", "redo": "redo",
    "cut": "cut", "copy": "copy", "paste": "paste", "find": "find", "replace": "replace", "format_painter": "format_painter",
    "bold": "bold", "italic": "italic", "underline": "underline", "strikethrough": "strikethrough", "font_color": "font_color",
    "fill_color": "fill_color", "highlight": "ink_highlighter", "indent_inc": "indent_inc", "indent_dec": "indent_dec",
    "insert_image": "pictures", "insert_shape": "shapes", "insert_table": "table", "insert_textbox": "textbox",
    "insert_chart": "chart_column", "comment": "new_comment", "show_comments": "show_comments", "track_changes": "track_changes",
    "margins": "margins", "orientation": "orientation", "paper_size": "paper_size", "bring_front": "bring_front",
    "send_back": "send_back", "ink_pen": "ink_pen", "ink_eraser": "ink_eraser", "sort_az": "sort_asc", "sort_za": "sort_desc",
    "filter_clear": "filter_clear", "totals_sigma": "autosum", "zoom_100": "zoom_100", "properties": "properties",
    "sync_mail": "refresh_all", "pivot": "pivot_table", "db_relation": "data_model", "protect": "protect_sheet",
    "calendar": "fn_datetime", "contacts": "coauthor", "recover": "fn_recent",
}  # fmt: skip


def P(d: str, stroke: str = "FG", w: float = 1.6, fill: str = "", dash: str = "") -> str:
    """A path; colours are names of theme colours or #RRGGBB."""
    s = f'<path d="{d}" fill="{_c(fill) if fill else "none"}"'
    if stroke:
        s += f' stroke="{_c(stroke)}" stroke-width="{w}" stroke-linecap="round" stroke-linejoin="round"'
    return s + (f' stroke-dasharray="{dash}"' if dash else "") + "/>"


def R(x: float, y: float, w: float, h: float, rx: float = 1.5, fill: str = "SURFACE", stroke: str = "FG", sw: float = 1.5, dash: str = "") -> str:
    s = f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{rx}" fill="{_c(fill) if fill else "none"}"'
    if stroke:
        s += f' stroke="{_c(stroke)}" stroke-width="{sw}"'
    return s + (f' stroke-dasharray="{dash}"' if dash else "") + "/>"


def C(cx: float, cy: float, r: float, fill: str = "SURFACE", stroke: str = "FG", sw: float = 1.5) -> str:
    s = f'<circle cx="{cx}" cy="{cy}" r="{r}" fill="{_c(fill) if fill else "none"}"'
    return s + (f' stroke="{_c(stroke)}" stroke-width="{sw}"/>' if stroke else "/>")


def _c(name: str) -> str:
    return name if name.startswith("#") else "{{" + name + "}}"


def new(cx: float = 18.0, cy: float = 18.0) -> str:
    return C(cx, cy, 4.2, "TINT", "ACCENT", 1.4) + P(f"M{cx} {cy - 2} V{cy + 2} M{cx - 2} {cy} H{cx + 2}", "ACCENT", 1.5)


def no(cx: float = 18.0, cy: float = 18.0) -> str:
    return C(cx, cy, 4.2, "DANGER_TINT", "DANGER", 1.4) + P(f"M{cx - 1.6} {cy - 1.6} L{cx + 1.6} {cy + 1.6} M{cx + 1.6} {cy - 1.6} L{cx - 1.6} {cy + 1.6}", "DANGER", 1.5)


def ok(cx: float = 18.0, cy: float = 18.0) -> str:
    return C(cx, cy, 4.2, "TINT", "ACCENT", 1.4) + P(f"M{cx - 2} {cy + 0.1} L{cx - 0.5} {cy + 1.6} L{cx + 2} {cy - 1.5}", "ACCENT", 1.5)


def page(x: float = 5, y: float = 3, w: float = 14, h: float = 18, fill: str = "SURFACE", stroke: str = "FG") -> str:
    """A sheet with its corner folded."""
    return P(f"M{x} {y} H{x + w - 4.5} L{x + w} {y + 4.5} V{y + h} H{x} Z", stroke, 1.5, fill) + P(f"M{x + w - 4.5} {y} V{y + 4.5} H{x + w}", stroke, 1.4)


def lines(x: float, y: float, widths: tuple[float, ...], gap: float = 3.0, stroke: str = "MUTED", w: float = 1.4) -> str:
    return P(" ".join(f"M{x} {y + i * gap:g} H{x + width:g}" for i, width in enumerate(widths)), stroke, w)


def slide(fill: str = "SURFACE", stroke: str = "FG") -> str:
    return R(3, 5, 18, 14, 2, fill, stroke)


def lens(sign: str) -> str:
    return C(10, 10, 6.2, "BLUE_TINT", "BLUE", 1.7) + P("M14.8 14.8 L20.3 20.3", "FG", 2.3) + P(sign, "BLUE", 1.7)


def envelope(x: float = 3, y: float = 5.5, w: float = 18, h: float = 13, fill: str = "TINT") -> str:
    return R(x, y, w, h, 2, fill, "ACCENT") + P(f"M{x + 1} {y + 1.6} L{x + w / 2} {y + h * 0.58:g} L{x + w - 1} {y + 1.6}", "ACCENT", 1.5)


def drum(cx: float = 10) -> str:
    x0, x1 = cx - 6.5, cx + 6.5
    return (
        P(f"M{x0} 6 V17 C{x0} 20.6 {x1} 20.6 {x1} 17 V6", "FG", 1.5, "SURFACE")
        + f'<ellipse cx="{cx}" cy="6" rx="6.5" ry="2.7" fill="{_c("TINT")}" stroke="{_c("ACCENT")}" stroke-width="1.5"/>'
        + P(f"M{x0} 11.5 C{x0} 15 {x1} 15 {x1} 11.5", "FG", 1.4)
    )


def padlock(cx: float, cy: float, open_: bool = False) -> str:
    bow = f"M{cx - 2.4} {cy} V{cy - 2.6} C{cx - 2.4} {cy - 5.4} {cx + 2.4} {cy - 5.4} {cx + 2.4} {cy - 2.6}" + ("" if open_ else f" V{cy}")
    return P(bow, "FG", 1.5) + R(cx - 4, cy, 8, 6, 1.2, "GOLD_TINT", "GOLD") + C(cx, cy + 3, 0.9, "GOLD", "", 0)


def arrow(x0: float, y0: float, x1: float, y1: float, stroke: str = "ACCENT", w: float = 1.7, head: float = 2.4) -> str:
    """A straight arrow along one axis."""
    if y0 == y1:
        s = head if x1 > x0 else -head
        return P(f"M{x0} {y0} H{x1} M{x1 - s:g} {y1 - head} L{x1} {y1} L{x1 - s:g} {y1 + head}", stroke, w)
    s = head if y1 > y0 else -head
    return P(f"M{x0} {y0} V{y1} M{x1 - head} {y1 - s:g} L{x1} {y1} L{x1 + head} {y1 - s:g}", stroke, w)


def pen(colour: str, tint: str = "SURFACE") -> str:
    return P("M15 3.5 L19.5 8 L9.5 18 L4.5 19 L5.5 14 Z", "FG", 1.5, tint) + P("M5.5 14 L9.5 18 L4.5 19 Z", colour, 1.3, colour) + P("M13 21 H20.5", colour, 2.2) + P("M12.5 6 L17 10.5", "FG", 1.4)


def style(mark: str, bar: str = "ACCENT") -> str:
    """A paragraph style: its letter above lines of text."""
    return P(mark, bar, 1.8) + lines(4, 17, (16, 11), 3.4)


def frame_text(x: float = 3.5, y: float = 4, w: float = 17, h: float = 16) -> str:
    return R(x, y, w, h, 1.5, "SURFACE", "ACCENT") + P(f"M{x + 3} {y + 6} V{y + 4} H{x + 8} V{y + 6} M{x + 5.5} {y + 4} V{y + 9.5}", "FG", 1.5) + lines(x + 10, y + 4.5, (4, 4), 3) + lines(x + 3, y + 12.4, (11,))


_H = "M4.5 4.5 V12.5 M10.5 4.5 V12.5 M4.5 8.5 H10.5 "
_STAR = "M12 3.4 L14.6 8.9 L20.6 9.7 L16.2 13.9 L17.3 19.9 L12 17 L6.7 19.9 L7.8 13.9 L3.4 9.7 L9.4 8.9 Z"
_CLOCKWISE = "M18.6 8.2 A7.4 7.4 0 1 0 19.4 12.6 M19 3.8 V8.4 H14.4"
_ANTICLOCKWISE = "M5.4 8.2 A7.4 7.4 0 1 1 4.6 12.6 M5 3.8 V8.4 H9.6"

_ICONS: dict[str, str] = {
    # Text
    "subscript": P("M4 6 L11.5 16 M11.5 6 L4 16", "FG", 1.9) + P("M15 15.6 C15.4 13.4 19.4 13.6 19 16 C18.7 17.8 15.4 18.6 15 20.4 H19.4", "BLUE", 1.6),
    "superscript": P("M4 8.5 L11.5 18.5 M11.5 8.5 L4 18.5", "FG", 1.9) + P("M15 5.4 C15.4 3.2 19.4 3.4 19 5.8 C18.7 7.6 15.4 8.4 15 10.2 H19.4", "BLUE", 1.6),
    "change_case": P("M2.8 17.5 L7.2 6 L11.6 17.5 M4.3 13.8 H10.1", "FG", 1.8) + C(17, 14.4, 3.2, "", "ACCENT", 1.7) + P("M20.2 11 V17.6", "ACCENT", 1.7),
    "clear_format": P("M3.5 15.5 L8.2 4.5 L12.9 15.5 M5.2 11.8 H11.2", "FG", 1.8) + P("M16.6 10.6 L21 15 L15.6 20.4 H12.8 L11 18.6 Z", "DANGER", 1.4, "DANGER_TINT") + P("M13.7 13.6 L18.2 18", "DANGER", 1.3) + P("M3.5 20.4 H9", "MUTED", 1.5),
    "align_left": lines(4, 5.5, (16, 10, 16, 8), 4.3, "FG", 1.7),
    "align_center": P("M4 5.5 H20 M7 9.8 H17 M4 14.1 H20 M8 18.4 H16", "FG", 1.7),
    "align_right": P("M4 5.5 H20 M10 9.8 H20 M4 14.1 H20 M12 18.4 H20", "FG", 1.7),
    "align_justify": lines(4, 5.5, (16, 16, 16, 16), 4.3, "FG", 1.7),
    "line_spacing": P("M11 6 H20.5 M11 12 H20.5 M11 18 H20.5", "FG", 1.7) + P("M5.5 4.5 V19.5 M3 7 L5.5 4.5 L8 7 M3 17 L5.5 19.5 L8 17", "ACCENT", 1.7),
    "bullets": "".join(C(4.8, y, 1.6, "ACCENT", "", 0) for y in (6, 12, 18)) + P("M9.5 6 H20.5 M9.5 12 H20.5 M9.5 18 H20.5", "FG", 1.7),
    "numbering": P("M3.6 4.4 L5 3.6 V8 M3.4 10.6 C3.6 9.4 6.4 9.5 6.2 11 C6 12.2 3.6 12.8 3.4 14 H6.4 M3.5 16.6 H6.2 L4.8 18.2 C6.8 18.2 6.6 20.8 4.7 20.8 C4 20.8 3.6 20.6 3.3 20.2", "ACCENT", 1.3) + P("M9.5 6 H20.5 M9.5 12 H20.5 M9.5 18 H20.5", "FG", 1.7),
    "page_number": page() + P("M10.4 12 L9.2 18 M14.2 12 L13 18 M8.6 13.8 H15 M8.2 16.2 H14.6", "ACCENT", 1.4),
    "list_level_inc": C(4.6, 6, 1.4, "ACCENT", "", 0) + P("M8.5 6 H20.5", "FG", 1.6) + C(9.2, 12, 1.4, "BLUE", "", 0) + P("M13 12 H20.5", "FG", 1.6) + C(9.2, 18, 1.4, "BLUE", "", 0) + P("M13 18 H20.5", "FG", 1.6) + arrow(2.8, 15, 6.4, 15, "ACCENT", 1.5, 1.8),
    "list_level_dec": C(4.6, 6, 1.4, "ACCENT", "", 0) + P("M8.5 6 H20.5", "FG", 1.6) + C(9.2, 12, 1.4, "BLUE", "", 0) + P("M13 12 H20.5", "FG", 1.6) + C(9.2, 18, 1.4, "BLUE", "", 0) + P("M13 18 H20.5", "FG", 1.6) + arrow(6.4, 15, 2.8, 15, "ACCENT", 1.5, 1.8),
    "pilcrow": P("M11.5 4.5 H18.5 M12.5 4.5 V20 M16.5 4.5 V20", "FG", 1.7) + P("M12.5 4.5 H10 A4 4 0 0 0 10 12.5 H12.5 Z", "ACCENT", 1.6, "TINT"),
    "para_shading": R(3, 4, 18, 16, 1.5, "GOLD_TINT", "GOLD", 1.4) + lines(6, 8, (12, 12, 8), 4, "FG", 1.6),
    "first_line_indent": arrow(3, 6, 8.2, 6, "ACCENT", 1.6, 2.2) + P("M11 6 H20.5 M3.5 11 H20.5 M3.5 15.5 H20.5 M3.5 20 H14", "FG", 1.6),
    "hanging_indent": P("M3.5 5 H20.5 M11 10 H20.5 M11 15 H20.5 M11 20 H17", "FG", 1.6) + arrow(3, 12.5, 8.2, 12.5, "ACCENT", 1.6, 2.2),
    "right_indent": P("M3.5 5 H20.5 M3.5 10 H13 M3.5 15 H13 M3.5 20 H10", "FG", 1.6) + arrow(21, 12.5, 15.8, 12.5, "ACCENT", 1.6, 2.2),
    "keep_with_next": R(4, 3.5, 16, 6, 1.2, "TINT", "ACCENT", 1.4) + R(4, 14.5, 16, 6, 1.2, "SURFACE", "FG", 1.4) + P("M9.5 9.5 V14.5 M14.5 9.5 V14.5", "ACCENT", 1.7),
    "keep_lines": R(4, 5.5, 16, 13, 1.5, "TINT", "ACCENT", 1.4) + lines(7, 9, (10, 10, 6), 3, "FG", 1.5) + P("M2.5 2.8 H21.5 M2.5 21.2 H21.5", "MUTED", 1.3, dash="2.4 2.2"),
    "widow_control": page() + lines(8, 11, (8, 8), 3, "FG", 1.5) + P("M8 17 H11", "DANGER", 1.8) + P("M14.8 15.4 L16.6 17.2 M16.6 15.4 L14.8 17.2", "DANGER", 1.4),
    "drop_cap": P("M4 14 L8 4 L12 14 M5.4 10.6 H10.6", "ACCENT", 2) + P("M15 5 H20.5 M15 9 H20.5 M15 13 H20.5 M4 17.5 H20.5 M4 21 H14", "FG", 1.5),
    "all_caps": P("M2.8 17.5 L7 6.5 L11.2 17.5 M4.3 13.8 H9.7 M13 17.5 L17 6.5 L21 17.5 M14.4 13.8 H19.6", "FG", 1.8) + P("M3 21 H21", "ACCENT", 1.7),
    "text_shadow": P("M7 18.5 L12.8 4.5 L18.6 18.5 M9.1 13.6 H16.5", "MUTED", 1.7) + P("M4.5 17 L10.3 3 L16.1 17 M6.6 12.1 H14", "ACCENT", 1.9),
    "symbol": P("M4.5 19.5 H9.2 V17.2 C6.4 15.6 5 13.4 5 10.8 C5 6.8 8 4 12 4 C16 4 19 6.8 19 10.8 C19 13.4 17.6 15.6 14.8 17.2 V19.5 H19.5", "ACCENT", 1.9),
    "equation": P("M19 5 H7 L13 12 L7 19 H19 V16.6 M19 5 V7.4", "ACCENT", 1.8) + P("M2.8 9 H4.6 M2.8 15 H4.6", "MUTED", 1.4),
    "style_normal": style("M8.5 4.5 H15.5 M12 4.5 V13", "FG"),
    "style_title": R(3, 3.5, 18, 10.5, 1.5, "TINT", "") + P("M7.5 6 H16.5 M12 6 V12", "ACCENT", 2.4) + lines(6, 18, (12, 8), 3),
    "style_h1": style(_H + "M14.2 6.6 L16.4 4.8 V12.5"),
    "style_h2": style(_H + "M14 6.6 C14.4 3.8 19 4 18.7 7 C18.4 9.2 14.4 10.4 14 12.5 H18.9"),
    "style_h3": style(_H + "M14 4.8 H18.6 L16.2 7.6 C19.8 7.6 19.4 12.6 16.2 12.6 C15 12.6 14.2 12.2 13.8 11.4"),
    "style_quote": P("M9 5 C6 6 4.6 8 4.6 11 M17 5 C14 6 12.6 8 12.6 11", "GOLD", 1.6) + C(6.6, 11.2, 2.3, "GOLD_TINT", "GOLD", 1.5) + C(14.6, 11.2, 2.3, "GOLD_TINT", "GOLD", 1.5) + lines(4, 17, (16, 11), 3.4),
    "go_to_page": page(3.5, 3, 13, 17) + lines(6.5, 10, (6, 4)) + arrow(10, 17, 20.6, 17, "ACCENT", 1.9, 3),
    # Insert
    "page_break": P("M5 3 V8.5 H19 V3 M5 21 V15.5 H19 V21", "FG", 1.6, "SURFACE") + P("M2.5 12 H21.5", "ACCENT", 1.8, dash="3 2.4"),
    "hyperlink": P("M10.2 13.8 L13.8 10.2", "BLUE", 1.9) + P("M11.6 7.4 L13.9 5.1 A3.6 3.6 0 0 1 18.9 10.1 L16.6 12.4", "ACCENT", 1.9) + P("M12.4 16.6 L10.1 18.9 A3.6 3.6 0 0 1 5.1 13.9 L7.4 11.6", "ACCENT", 1.9),
    "bookmark": P("M6.5 3.5 H17.5 V20.5 L12 16 L6.5 20.5 Z", "ACCENT", 1.6, "TINT") + P("M9.5 8 H14.5", "ACCENT", 1.6),
    "bookmark_auto": P("M4 3.5 H13 V18.5 L8.5 15 L4 18.5 Z", "ACCENT", 1.5, "TINT") + P("M18 9 L19.2 11.8 L22 13 L19.2 14.2 L18 17 L16.8 14.2 L14 13 L16.8 11.8 Z", "GOLD", 1.3, "GOLD_TINT") + P("M16 4 V7 M14.5 5.5 H17.5", "GOLD", 1.4),
    "header_footer": page() + R(5, 3, 9.3, 4.6, 0.8, "TINT", "ACCENT", 1.4) + R(5, 16.6, 14, 4.4, 0.8, "TINT", "ACCENT", 1.4) + lines(8, 11, (8, 5)),
    "cross_ref": page(3, 3, 11, 14) + lines(5.6, 10, (5, 3)) + P("M11 20.5 H20.5 V10.5", "ACCENT", 1.7) + P("M17.9 13 L20.5 10.4 L23 13", "ACCENT", 1.7) + C(9.6, 20.4, 1.5, "ACCENT", "", 0),
    "toc": lines(4, 5, (9, 7, 9, 6), 4.7, "FG", 1.6) + P("M15 5 H16 M13 9.7 H14 M16.2 9.7 H16.4 M15 14.4 H16 M12 19.1 H13 M15.4 19.1 H15.8", "MUTED", 1.5) + P("M19 5 H20.5 M19 9.7 H20.5 M19 14.4 H20.5 M19 19.1 H20.5", "ACCENT", 2),
    "footnote": page() + lines(8, 9, (5, 8), 3, "FG", 1.4) + P("M5 15 H19", "MUTED", 1.2) + P("M8 18 H16", "ACCENT", 1.7) + P("M15.4 8.4 L16.4 7.8 V10.4", "ACCENT", 1.3),
    "endnote": page(3, 3, 12, 15) + lines(6, 9, (6, 6), 3) + page(9.5, 8, 11.5, 13, "TINT", "ACCENT") + P("M12.4 14.5 H18 M12.4 17.6 H16", "ACCENT", 1.5),
    "caption": R(4, 3, 16, 11, 1.5, "BLUE_TINT", "BLUE", 1.5) + P("M6 12 L10 7.8 L13 11 L15 9 L18 12", "BLUE", 1.5) + P("M4 18 H8", "GOLD", 2.1) + P("M11 18 H20 M7 21.2 H17", "FG", 1.5),
    "watermark": page() + P("M7.6 17.8 L16.4 9.6", "BLUE", 3.2) + P("M7.6 13.2 L11 10 M13 18.4 L16.4 15.2", "MUTED", 1.3),
    "paper_white": page() + lines(8, 11, (8, 8, 5)),
    "paper_cream": page(5, 3, 14, 18, "#FEF3C7") + lines(8, 11, (8, 8, 5)),
    "paper_blue": page(5, 3, 14, 18, "#DBEAFE") + lines(8, 11, (8, 8, 5)),
    "paper_color": page(3, 3, 13, 17, "TINT") + C(16.5, 16, 5, "SURFACE", "FG", 1.4) + C(14.9, 14.2, 1.1, "DANGER", "", 0) + C(18.2, 14.2, 1.1, "GOLD", "", 0) + C(16.5, 17.8, 1.1, "BLUE", "", 0),
    "page_border": page() + P("M7.6 5.6 H12.4 M16.4 10 V18.4 H7.6 V5.6", "ACCENT", 1.7),
    "margins_narrow": R(5, 3, 14, 18, 1.5) + R(6.9, 4.9, 10.2, 14.2, 0.5, "TINT", "ACCENT", 1.2, "2 1.6"),
    "columns": page() + P("M8 10.5 H11 M8 13.5 H11 M8 16.5 H11 M13.5 10.5 H16.5 M13.5 13.5 H16.5 M13.5 16.5 H16.5", "ACCENT", 1.6),
    "line_numbers": P("M4 4 L5 3.4 V7 M3.8 11 C4.2 9.6 6.4 10 6 11.6 L3.8 14 H6.2 M3.8 17.6 H6 L4.8 19 C6.6 19 6.2 21.4 4.6 21.2 L3.8 20.8", "ACCENT", 1.3) + P("M9 3.5 V20.5", "MUTED", 1.2) + P("M12 5.5 H20.5 M12 12 H20.5 M12 18.5 H18", "FG", 1.7),
    "hyphenation": P("M3 14 L6 5.5 L9 14 M4 11.2 H8", "FG", 1.7) + P("M11.5 10.5 H15.5", "ACCENT", 2.2) + P("M3.5 19.5 H20.5 M18 7 V14", "FG", 1.7) + C(19.4, 11.8, 0, "", "FG", 0.1),
    "gutter": R(5, 3, 14, 18, 1.5) + R(5, 3, 4, 18, 1, "TINT", "ACCENT", 1.4) + "".join(C(7, y, 0.9, "ACCENT", "", 0) for y in (7, 12, 17)) + lines(11.6, 9, (4.6, 4.6, 3)),
    # Mail merge, review
    "merge_data": R(3, 4, 12, 13, 1.5) + P("M3 8.4 H15 M3 12.7 H15 M7.5 4 V17", "MUTED", 1.2) + R(3, 4, 12, 4.4, 1.2, "ACCENT", "") + envelope(10.5, 12.5, 11, 8),
    "merge_field": P("M8 6 L3.5 12 L8 18 M16 6 L20.5 12 L16 18", "ACCENT", 1.9) + P("M9.5 12 H14.5", "FG", 1.8) + P("M10 8.6 H14 M10 15.4 H14", "MUTED", 1.3),
    "merge_run": page(3, 3, 9, 12) + page(6.5, 6, 9, 12) + arrow(12, 18, 21, 18, "ACCENT", 2, 3) + lines(8.8, 12, (4,)),
    "word_count": page() + P("M8 10.6 H10.4 M8 13.6 H13 M8 16.6 H11", "MUTED", 1.4) + P("M14.6 12.4 L13.9 18.4 M17 12.4 L16.3 18.4 M13 14.4 H18 M12.8 16.6 H17.6", "ACCENT", 1.3),
    "accept": page(3.5, 3, 13, 17) + lines(6.5, 10, (6, 7, 4)) + ok(17.2, 17),
    "reject": page(3.5, 3, 13, 17) + lines(6.5, 10, (6, 7, 4)) + no(17.2, 17),
    "delete_comment": P("M3.5 4.5 H20 V15 H10 L6 19 V15 H3.5 Z", "GOLD", 1.5, "GOLD_TINT") + no(18, 17.4),
    "restrict_edit": page(3, 3, 13, 17) + lines(6, 10, (6, 6, 4)) + padlock(17, 14.5),
    "lan_share": R(8.5, 3, 7, 5.4, 1.2, "TINT", "ACCENT", 1.5) + R(2.5, 15, 7, 5.4, 1.2, "BLUE_TINT", "BLUE", 1.5) + R(14.5, 15, 7, 5.4, 1.2, "GOLD_TINT", "GOLD", 1.5) + P("M12 8.4 V11.8 M6 15 V11.8 H18 V15", "FG", 1.5),
    # Views
    "read_mode": P("M12 6 C9.6 4.4 6.4 4.2 3 5 V18.4 C6.4 17.6 9.6 17.8 12 19.4 C14.4 17.8 17.6 17.6 21 18.4 V5 C17.6 4.2 14.4 4.4 12 6 Z", "FG", 1.5, "SURFACE") + P("M12 6 V19.2", "ACCENT", 1.6) + P("M5.6 9 C7 8.7 8.2 8.8 9.4 9.3 M5.6 12.4 C7 12.1 8.2 12.2 9.4 12.7 M18.4 9 C17 8.7 15.8 8.8 14.6 9.3 M18.4 12.4 C17 12.1 15.8 12.2 14.6 12.7", "MUTED", 1.3),
    "print_layout": R(3, 3, 18, 18, 2, "TINT", "") + R(6, 5, 12, 16, 1, "SURFACE", "ACCENT", 1.5) + lines(8.6, 9, (6.8, 6.8, 6.8, 4), 2.9, "FG", 1.3),
    "web_layout": R(3, 4, 18, 16, 2) + P("M3 8.4 H21", "FG", 1.4) + C(5.6, 6.2, 0.8, "DANGER", "", 0) + C(8, 6.2, 0.8, "GOLD", "", 0) + C(12, 14.2, 4, "BLUE_TINT", "BLUE", 1.4) + P("M8 14.2 H16 M12 10.2 C10 12.4 10 16 12 18.2 C14 16 14 12.4 12 10.2", "BLUE", 1.2),
    "nav_pane": R(3, 4, 18, 16, 2) + P("M3 6 A2 2 0 0 1 5 4 H10 V20 H5 A2 2 0 0 1 3 18 Z", "ACCENT", 1.4, "TINT") + P("M5.4 8 H7.8 M5.4 11.4 H7.8 M5.4 14.8 H7.8", "ACCENT", 1.5) + lines(12.8, 8, (5.4, 5.4, 3.4), 3.4),
    "ruler": R(2.5, 8, 19, 8, 1.5, "GOLD_TINT", "GOLD", 1.5) + P("M6 8.4 V11.6 M9 8.4 V10.6 M12 8.4 V12.4 M15 8.4 V10.6 M18 8.4 V11.6", "FG", 1.4),
    "zoom_in": lens("M10 7 V13 M7 10 H13"),
    "zoom_out": lens("M7 10 H13"),
    "fit_width": page(6, 3, 12, 18, "SURFACE", "MUTED") + P("M2.5 13 H21.5 M5 10.5 L2.5 13 L5 15.5 M19 10.5 L21.5 13 L19 15.5", "ACCENT", 1.8),
    "fit_page": P("M3 8 V3 H8 M16 3 H21 V8 M21 16 V21 H16 M8 21 H3 V16", "ACCENT", 1.8) + R(7.5, 6.5, 9, 11, 1, "SURFACE", "FG", 1.4) + lines(9.8, 10, (4.4, 4.4)),
    "full_screen": R(3, 5, 18, 14, 2, "TINT", "") + P("M9 9.5 L4 4.5 M4 8.5 V4.5 H8 M15 14.5 L20 19.5 M20 15.5 V19.5 H16 M15 9.5 L20 4.5 M16 4.5 H20 V8.5 M9 14.5 L4 19.5 M8 19.5 H4 V15.5", "ACCENT", 1.7),
    "guides": R(3.5, 3.5, 17, 17, 1.5) + P("M9 1.8 V22.2 M1.8 9 H22.2", "BLUE", 1.5, dash="3 2") + R(11.4, 11.4, 6.2, 6.2, 0.8, "TINT", "ACCENT", 1.3),
    "grid_lines": R(3.5, 3.5, 17, 17, 1.5) + P("M7.75 3.5 V20.5 M12 3.5 V20.5 M16.25 3.5 V20.5 M3.5 7.75 H20.5 M3.5 12 H20.5 M3.5 16.25 H20.5", "ACCENT", 1.1),
    "snap_grid": "".join(C(x, y, 1, "MUTED", "", 0) for x in (4, 9, 14) for y in (4, 9, 14)) + P("M10.5 13.5 V17 A4.6 4.6 0 0 0 19.7 17 V13.5 H16.6 V17 A1.5 1.5 0 0 1 13.6 17 V13.5 Z", "DANGER", 1.4, "DANGER_TINT") + P("M10.6 15.2 H13.6 M16.6 15.2 H19.6", "DANGER", 1.3),
    "night_mode": page(3, 3, 13, 17) + P("M20.6 16.4 A6 6 0 1 1 13.6 9.6 A4.9 4.9 0 0 0 20.6 16.4 Z", "GOLD", 1.5, "GOLD_TINT"),
    "facing_pages": R(2.5, 4.5, 9.5, 15, 1) + R(12, 4.5, 9.5, 15, 1, "TINT", "ACCENT") + lines(5, 9, (4.5, 4.5, 3)) + lines(14.5, 9, (4.5, 4.5, 3), 3, "ACCENT"),
    "page_prev": page() + arrow(12, 18, 12, 10.6, "ACCENT", 1.9, 2.8),
    "page_next": page() + arrow(12, 10.6, 12, 18, "ACCENT", 1.9, 2.8),
    # Slides
    "new_slide": R(3, 4, 17, 13, 1.8) + R(5.6, 6.8, 7, 2.6, 0.6, "TINT", "ACCENT", 1.2) + lines(5.8, 12.4, (8,)) + new(18, 17),
    "slide_layout": slide() + R(5.8, 7.6, 12.4, 2.8, 0.6, "TINT", "ACCENT", 1.2) + R(5.8, 12.4, 5.4, 4, 0.6, "BLUE_TINT", "BLUE", 1.2) + R(12.8, 12.4, 5.4, 4, 0.6, "BLUE_TINT", "BLUE", 1.2),
    "duplicate_slide": R(6.5, 3.5, 14.5, 11, 1.5, "SURFACE", "MUTED") + R(3, 8, 14.5, 11, 1.5, "TINT", "ACCENT") + P("M6 11.5 H12 M6 14.6 H14.4", "ACCENT", 1.4),
    "delete_slide": R(3, 4, 17, 13, 1.8) + lines(6, 8, (10, 7), 3.4) + no(18, 17),
    "hide_slide": slide() + P("M6 12 C8.6 7.6 15.4 7.6 18 12 C15.4 16.4 8.6 16.4 6 12 Z", "MUTED", 1.4) + C(12, 12, 1.9, "ACCENT", "", 0) + P("M5 20.8 L19 3.2", "DANGER", 1.8),
    "slide_up": R(3, 3, 12, 8, 1.3, "TINT", "ACCENT") + R(3, 13.5, 12, 8, 1.3, "SURFACE", "MUTED") + arrow(19.5, 18, 19.5, 6, "ACCENT", 1.9, 2.4),
    "slide_down": R(3, 3, 12, 8, 1.3, "SURFACE", "MUTED") + R(3, 13.5, 12, 8, 1.3, "TINT", "ACCENT") + arrow(19.5, 6, 19.5, 18, "ACCENT", 1.9, 2.4),
    "slide_section": P("M3 6 H8.5 L10.5 8 H21 V19 H3 Z", "GOLD", 1.5, "GOLD_TINT") + P("M6.5 12 H17.5 M6.5 15.4 H13", "FG", 1.4),
    "slide_show": R(3, 4, 18, 12, 1.5, "TINT", "ACCENT") + P("M10 7.2 L15.2 10 L10 12.8 Z", "ACCENT", 1.4, "ACCENT") + P("M12 16 V18.4 M8 21 L12 18.2 L16 21", "FG", 1.6),
    "play_current": R(3, 4, 13, 10, 1.4, "SURFACE", "MUTED") + P("M6 7.6 H12 M6 10.6 H10", "MUTED", 1.3) + C(16, 15.4, 5.6, "TINT", "ACCENT", 1.6) + P("M14.4 12.8 L18.8 15.4 L14.4 18 Z", "ACCENT", 1.2, "ACCENT"),
    "slide_loop": R(6.5, 8, 11, 8, 1.2, "TINT", "ACCENT", 1.4) + P("M4 12 A8 8 0 0 1 17.6 6.2 M20 12 A8 8 0 0 1 6.4 17.8 M18.2 2.8 V6.6 H14.4 M5.8 21.2 V17.4 H9.6", "FG", 1.6),
    "slide_timer": R(3, 4, 14, 11, 1.4) + lines(6, 8, (6, 4)) + C(16, 15.6, 5.4, "GOLD_TINT", "GOLD", 1.5) + P("M16 12.6 V15.8 L18.2 17", "FG", 1.5),
    "click_advance": R(3, 4, 15, 11, 1.4) + lines(6, 8, (6, 4)) + P("M12 10.5 L19.5 14.2 L16.3 15.4 L18.4 19.2 L16.4 20.3 L14.4 16.5 L12.2 19 Z", "ACCENT", 1.4, "TINT"),
    "slide_handout": page() + R(7.6, 8, 5.4, 3.6, 0.5, "TINT", "ACCENT", 1.2) + R(7.6, 14, 5.4, 3.6, 0.5, "TINT", "ACCENT", 1.2) + P("M14.6 9 H16.4 M14.6 11 H16.4 M14.6 15 H16.4 M14.6 17 H16.4", "MUTED", 1.2),
    "slide_normal": R(3, 4, 18, 16, 2) + R(5, 6.4, 3.6, 3, 0.5, "TINT", "ACCENT", 1.2) + R(5, 11.4, 3.6, 3, 0.5, "SURFACE", "MUTED", 1.2) + R(10.8, 6.4, 8, 6.6, 0.6, "TINT", "ACCENT", 1.3) + P("M10.8 16.4 H18.6", "MUTED", 1.4),
    "slide_sorter": "".join(R(x, y, 7.4, 5.6, 0.9, "TINT" if (x, y) == (3.2, 5) else "SURFACE", "ACCENT" if (x, y) == (3.2, 5) else "FG", 1.4) for x in (3.2, 13.4) for y in (5, 13.4)),
    "speaker_notes": R(3, 3.5, 18, 10, 1.5, "TINT", "ACCENT") + lines(4.5, 17, (15, 10), 3.4, "FG", 1.5),
    "theme_light": slide() + C(12, 12, 2.7, "GOLD_TINT", "GOLD", 1.5) + P("M12 7 V7.6 M12 16.4 V17 M7 12 H7.6 M16.4 12 H17 M8.5 8.5 L8.9 8.9 M15.1 15.1 L15.5 15.5 M15.5 8.5 L15.1 8.9 M8.9 15.1 L8.5 15.5", "GOLD", 1.5),
    "theme_dark": slide("#1F2937") + P("M15.4 13.8 A4.4 4.4 0 1 1 10.6 8 A3.7 3.7 0 0 0 15.4 13.8 Z", "#FBBF24", 1.3, "#FBBF24"),
    "slide_background": slide("TINT", "ACCENT") + P("M3.6 17 L10 11 L14 14.6 L16.6 12.4 L20.4 16", "ACCENT", 1.4) + C(8, 9, 1.5, "GOLD", "", 0),
    "gradient": '<defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="' + _c("ACCENT") + '"/><stop offset="1" stop-color="' + _c("SURFACE") + '"/></linearGradient></defs><rect x="3" y="5" width="18" height="14" rx="2" fill="url(#g)" stroke="' + _c("FG") + '" stroke-width="1.5"/>',
    "apply_all": R(7.5, 3, 13.5, 9.5, 1.2, "TINT", "ACCENT", 1.4) + R(5, 6, 13.5, 9.5, 1.2, "TINT", "ACCENT", 1.4) + R(2.5, 9, 13.5, 9.5, 1.2, "TINT", "ACCENT", 1.4) + ok(17.4, 18),
    "slide_size": R(2.5, 6.5, 19, 11, 1.4, "TINT", "ACCENT", 1.5) + R(6.6, 6.5, 10.8, 11, 0, "SURFACE", "FG", 1.4, "2.4 1.8"),
    "trans_none": slide("SURFACE", "MUTED") + C(12, 12, 4, "", "DANGER", 1.7) + P("M9.2 14.8 L14.8 9.2", "DANGER", 1.7),
    "trans_fade": R(3, 5, 18, 14, 2, "SURFACE", "FG") + R(4.6, 6.6, 3, 10.8, 0.4, "ACCENT", "") + "".join(f'<rect x="{x}" y="6.6" width="3" height="10.8" fill="{_c("ACCENT")}" fill-opacity="{o}"/>' for x, o in ((7.6, 0.7), (10.6, 0.45), (13.6, 0.22), (16.4, 0.08))),
    "trans_push": R(2.5, 6, 8, 12, 1.2, "SURFACE", "MUTED") + R(13.5, 6, 8, 12, 1.2, "TINT", "ACCENT") + arrow(18.6, 12, 6, 12, "ACCENT", 1.9, 2.8),
    "trans_wipe": slide() + P("M5 5 H13 V19 H5 A2 2 0 0 1 3 17 V7 A2 2 0 0 1 5 5 Z", "ACCENT", 1.4, "TINT") + P("M13 3 V21", "ACCENT", 1.9) + arrow(15, 12, 19.2, 12, "FG", 1.5, 2),
    "anim_none": P(_STAR, "MUTED", 1.5) + P("M4.5 20 L19.5 4", "DANGER", 1.8),
    "anim_fade": P(_STAR, "GOLD", 1.5, "GOLD_TINT") + P("M12 3.4 L14.6 8.9 L20.6 9.7 L16.2 13.9 L17.3 19.9 L12 17 Z", "", 0, "GOLD"),
    "anim_fly": P("M15 5 L16.9 9 L21.2 9.6 L18.1 12.6 L18.9 17 L15 14.9 L11.1 17 L11.9 12.6 L8.8 9.6 L13.1 9 Z", "GOLD", 1.5, "GOLD_TINT") + P("M2.5 8 H6 M2.5 12 H8 M2.5 16 H7", "ACCENT", 1.7),
    "anim_zoom": P("M12 7.6 L13.4 10.6 L16.6 11 L14.2 13.2 L14.8 16.4 L12 14.8 L9.2 16.4 L9.8 13.2 L7.4 11 L10.6 10.6 Z", "GOLD", 1.4, "GOLD_TINT") + P("M7 3 H3 V7 M3 3 L6.4 6.4 M17 3 H21 V7 M21 3 L17.6 6.4 M7 21 H3 V17 M3 21 L6.4 17.6 M17 21 H21 V17 M21 21 L17.6 17.6", "ACCENT", 1.5),
    "org_chart": R(8.5, 3, 7, 5, 1, "TINT", "ACCENT", 1.5) + "".join(R(x, 16, 5.6, 5, 1, "BLUE_TINT", "BLUE", 1.4) for x in (2, 9.2, 16.4)) + P("M12 8 V16 M4.8 16 V12 H19.2 V16", "FG", 1.4),
    "process": P("M2.5 7.5 H7 L9.8 12 L7 16.5 H2.5 L5 12 Z", "ACCENT", 1.4, "TINT") + P("M8.8 7.5 H13.3 L16.1 12 L13.3 16.5 H8.8 L11.6 12 Z", "BLUE", 1.4, "BLUE_TINT") + P("M15.1 7.5 H18.8 L21.6 12 L18.8 16.5 H15.1 L17.9 12 Z", "GOLD", 1.4, "GOLD_TINT"),
    # Shapes
    "shape_rect": R(3, 6, 18, 12, 0.6, "TINT", "ACCENT", 1.7),
    "shape_round": R(3, 6, 18, 12, 4.4, "TINT", "ACCENT", 1.7),
    "shape_ellipse": C(12, 12, 8.4, "TINT", "ACCENT", 1.7),
    "shape_triangle": P("M12 4 L21 19.5 H3 Z", "ACCENT", 1.7, "TINT"),
    "shape_arrow": P("M3 9 H12.5 V5 L21 12 L12.5 19 V15 H3 Z", "ACCENT", 1.7, "TINT"),
    "shape_star": P(_STAR, "ACCENT", 1.7, "TINT"),
    "shape_line": P("M4.5 19.5 L19.5 4.5", "ACCENT", 2) + C(4.5, 19.5, 1.9, "SURFACE", "FG", 1.4) + C(19.5, 4.5, 1.9, "SURFACE", "FG", 1.4),
    "stroke_color": P("M14.5 3 L19 7.5 L10 16.5 L5 17 L5.5 12 Z", "FG", 1.5, "SURFACE") + P("M12.4 5.2 L16.8 9.6", "FG", 1.3) + R(4, 19, 16, 2.8, 0.8, "ACCENT", ""),
    "obj_left": P("M3.5 3 V21", "ACCENT", 1.9) + R(6, 5, 14, 5, 0.8, "TINT", "FG", 1.4) + R(6, 14, 8.5, 5, 0.8, "TINT", "FG", 1.4),
    "obj_hcenter": P("M12 2.5 V21.5", "ACCENT", 1.9) + R(4, 5, 16, 5, 0.8, "TINT", "FG", 1.4) + R(7.5, 14, 9, 5, 0.8, "TINT", "FG", 1.4),
    "obj_right": P("M20.5 3 V21", "ACCENT", 1.9) + R(4, 5, 14, 5, 0.8, "TINT", "FG", 1.4) + R(9.5, 14, 8.5, 5, 0.8, "TINT", "FG", 1.4),
    "obj_top": P("M3 3.5 H21", "ACCENT", 1.9) + R(5, 6, 5, 14, 0.8, "TINT", "FG", 1.4) + R(14, 6, 5, 8.5, 0.8, "TINT", "FG", 1.4),
    "obj_vcenter": P("M2.5 12 H21.5", "ACCENT", 1.9) + R(5, 4, 5, 16, 0.8, "TINT", "FG", 1.4) + R(14, 7.5, 5, 9, 0.8, "TINT", "FG", 1.4),
    "obj_bottom": P("M3 20.5 H21", "ACCENT", 1.9) + R(5, 4, 5, 14, 0.8, "TINT", "FG", 1.4) + R(14, 9.5, 5, 8.5, 0.8, "TINT", "FG", 1.4),
    "flip_h": P("M10 5 V19 H2.8 Z", "ACCENT", 1.5, "TINT") + P("M14 5 V19 H21.2 Z", "FG", 1.5, "SURFACE") + P("M12 2.5 V21.5", "MUTED", 1.3, dash="2.4 2"),
    "flip_v": P("M5 10 H19 V2.8 Z", "ACCENT", 1.5, "TINT") + P("M5 14 H19 V21.2 Z", "FG", 1.5, "SURFACE") + P("M2.5 12 H21.5", "MUTED", 1.3, dash="2.4 2"),
    "duplicate": R(8, 8, 12.5, 12.5, 1.8, "TINT", "ACCENT") + P("M5 16 H4.5 A1 1 0 0 1 3.5 15 V4.5 A1 1 0 0 1 4.5 3.5 H15 A1 1 0 0 1 16 4.5 V5", "MUTED", 1.5) + P("M14.25 11.4 V17.1 M11.4 14.25 H17.1", "ACCENT", 1.7),
    "delete": P("M4 6.5 H20 M9 6.5 V4 H15 V6.5", "DANGER", 1.6) + P("M6 6.5 L7 20.5 H17 L18 6.5", "DANGER", 1.6, "DANGER_TINT") + P("M10.2 10.4 V16.8 M13.8 10.4 V16.8", "DANGER", 1.5),
    # Text in frames, shapes and publications
    "letter_spacing": P("M3 13 L6 4.5 L9 13 M4.1 10.2 H7.9 M15 4.5 L18 13 L21 4.5", "FG", 1.7) + arrow(12, 18.5, 4, 18.5, "ACCENT", 1.6, 2.2) + arrow(12, 18.5, 20, 18.5, "ACCENT", 1.6, 2.2),
    "char_scale": P("M7 13 L12 4 L17 13 M8.8 10 H15.2", "FG", 1.8) + arrow(12, 18.5, 3.5, 18.5, "ACCENT", 1.6, 2.2) + arrow(12, 18.5, 20.5, 18.5, "ACCENT", 1.6, 2.2) + P("M3 15.8 V21.2 M21 15.8 V21.2", "MUTED", 1.4),
    "hidden_text": P("M4 5.5 H20 M4 18.5 H20", "MUTED", 1.6) + P("M3.5 12 C7 7.6 17 7.6 20.5 12 C17 16.4 7 16.4 3.5 12 Z", "ACCENT", 1.5, "TINT") + C(12, 12, 1.9, "ACCENT", "", 0) + P("M5.5 19.5 L18.5 4.5", "DANGER", 1.7),
    "tab_stops": P("M3 5 H21 M3 5 V8 M9 5 V7 M15 5 V7 M21 5 V8", "MUTED", 1.4) + P("M8 10.5 V14 H12", "ACCENT", 2) + P("M4 18.5 H8", "FG", 1.6) + P("M10 18.5 H16", "ACCENT", 1.6, dash="0.1 2.6") + P("M18 18.5 H20.5", "FG", 1.6),
    "border_style": P("M4 5.5 H20", "FG", 1.6) + P("M4 10 H20", "FG", 1.6, dash="3 2.4") + P("M4 14.2 H20", "FG", 1.8, dash="0.1 3") + P("M4 18.2 H20 M4 20.8 H20", "ACCENT", 1.4),
    "text_direction": R(3, 3.5, 18, 17, 1.5, "SURFACE", "ACCENT") + P("M8 16.5 V9.5 H11.5 M8 13 H10.6", "FG", 1.7) + arrow(16, 7, 16, 17, "ACCENT", 1.7, 2.4),
    "arch_text": P("M3.5 17 C5 5.5 19 5.5 20.5 17", "MUTED", 1.3, dash="2.4 2") + P("M5 12.4 L8.2 11.4 M6.6 11.9 L7.9 15.6", "ACCENT", 1.8) + P("M10.4 13 L12 8.4 L13.6 13 M11 11.4 H13", "ACCENT", 1.7) + P("M15.8 11.4 L19 12.4 M17.4 11.9 L16.1 15.6", "ACCENT", 1.8),
    "line_arrow": P("M4 19.5 L18.6 5.4 M11.6 5 H19 V12.4", "ACCENT", 2.1),
    "callout": P("M5 4 H19 A2 2 0 0 1 21 6 V13 A2 2 0 0 1 19 15 H11.5 L7 20.5 V15 H5 A2 2 0 0 1 3 13 V6 A2 2 0 0 1 5 4 Z", "ACCENT", 1.6, "TINT") + lines(7, 8, (10, 7), 3.4, "FG"),
    "cloud_callout": P("M7.4 15 C3.4 15.4 2 11 5 9.4 C4.6 5.6 9 4 11 6 C13.4 3 18.4 4.4 18 8 C21.8 8.6 21.4 14 17.6 14.4 C15.8 16.6 9.6 16.8 7.4 15 Z", "ACCENT", 1.6, "TINT") + C(7, 18.6, 1.5, "TINT", "ACCENT", 1.3) + C(4.2, 21, 0.9, "TINT", "ACCENT", 1.1),
    "banner": P("M2 8 H7 V18 H2 L4.4 13 Z M22 8 H17 V18 H22 L19.6 13 Z", "FG", 1.4, "SURFACE") + P("M5.5 5 H18.5 V15 H5.5 Z", "ACCENT", 1.6, "TINT") + P("M9 10 H15", "ACCENT", 1.7),
    "action_button": R(3, 6, 18, 12, 2.4, "TINT", "ACCENT", 1.6) + P("M10 9 L15 12 L10 15 Z", "ACCENT", 1.3, "ACCENT") + P("M5 20.6 H19", "MUTED", 1.5),
    "opacity": R(3, 4, 11, 11, 1.4, "ACCENT", "") + f'<rect x="10" y="9" width="11" height="11" rx="1.4" fill="{_c("SURFACE")}" fill-opacity="0.62" stroke="{_c("FG")}" stroke-width="1.5"/>',
    "pattern_fill": R(3, 4, 18, 16, 1.6, "TINT", "FG") + P("M4 12 L11.4 4.7 M4 19 L18.4 4.7 M9.6 19.4 L20.4 8.6 M16 19.4 L20.4 15", "ACCENT", 1.5),
    "outline_style": R(4, 4.5, 16, 15, 1, "TINT", "ACCENT", 2.2, "4 2.6"),
    "glow": f'<circle cx="12" cy="12" r="9.6" fill="{_c("GOLD")}" fill-opacity="0.2"/><circle cx="12" cy="12" r="7.6" fill="{_c("GOLD")}" fill-opacity="0.4"/>' + R(7.4, 7.4, 9.2, 9.2, 1.4, "SURFACE", "ACCENT", 1.6),
    "soft_edges": "".join(f'<rect x="{3 + d}" y="{4 + d}" width="{18 - 2 * d}" height="{16 - 2 * d}" rx="{4.5 - d}" fill="{_c("ACCENT")}" fill-opacity="{o}"/>' for d, o in ((0, 0.16), (1.6, 0.26), (3.2, 0.45), (4.4, 0.8))),
    "reflection": R(5, 3, 14, 8.6, 1.2, "TINT", "ACCENT", 1.6) + f'<rect x="5" y="14" width="14" height="3.4" fill="{_c("ACCENT")}" fill-opacity="0.45"/><rect x="5" y="17.4" width="14" height="3.4" fill="{_c("ACCENT")}" fill-opacity="0.16"/>' + P("M3 12.8 H21", "MUTED", 1.3),
    "shadow": f'<rect x="7" y="7.6" width="14" height="13" rx="2" fill="{_c("FG")}" fill-opacity="0.32"/>' + R(3.4, 3.8, 14, 13, 1.6, "TINT", "ACCENT", 1.6),
    "inner_shadow": R(3.4, 4, 17.2, 16, 1.8, "TINT", "ACCENT", 1.6) + f'<path d="M4.4 19 V5 H19.6 V8 H7.6 V19 Z" fill="{_c("FG")}" fill-opacity="0.32"/>',
    "bevel": R(3, 4, 18, 16, 1, "SURFACE", "FG", 1.5) + R(7, 8, 10, 8, 0.6, "TINT", "ACCENT", 1.5) + P("M3.4 4.4 L7 8 M20.6 4.4 L17 8 M3.4 19.6 L7 16 M20.6 19.6 L17 16", "ACCENT", 1.4),
    "remove_bg_color": R(3, 5, 18, 14, 1.6, "SURFACE", "FG", 1.5, "2.4 2") + P("M5 17.6 L9.6 11 L12.8 14.4 L15 12.4 L19 17.6 Z", "ACCENT", 1.4, "TINT") + C(15.8, 8.8, 1.5, "GOLD", "", 0),
    "pic_recolor": R(3, 4, 18, 14, 1.6) + P("M4 16 L9 10 L12.4 13.4 L15 11.2 L20 16 V17.2 H4 Z", "ACCENT", 1.3, "ACCENT") + C(8, 20.4, 1.7, "GOLD", "", 0) + C(12, 20.4, 1.7, "DANGER", "", 0) + C(16, 20.4, 1.7, "ACCENT", "", 0),
    "pic_transparency": R(3, 4, 18, 16, 1.6) + P("M4 17 L9 10.6 L12 14", "ACCENT", 1.5, "TINT") + "".join(f'<rect x="{x}" y="{y}" width="2.6" height="2.6" fill="{_c("MUTED")}" fill-opacity="0.7"/>' for x, y in ((12.4, 5.4), (17.6, 5.4), (15, 8), (12.4, 10.6), (17.6, 10.6), (15, 13.2), (12.4, 15.8), (17.6, 15.8))),
    "pic_reset": R(3, 6, 15, 12.6, 1.5) + P("M4 17 L8 11.6 L11 14.6 L13 13 L17 17", "ACCENT", 1.5) + P("M20.6 11 A5 5 0 1 0 17 4.2 M17.4 1.8 L16.6 4.6 L19.4 5.2", "ACCENT", 1.7),
    "rotate_obj": R(4, 9, 11, 11, 1.2, "TINT", "ACCENT", 1.6) + P("M10 4.4 A9.4 9.4 0 0 1 19.6 14 M16.8 11.6 L19.6 14.6 L22 11.4", "FG", 1.7),
    "connect_elbow": R(2.6, 3.4, 7, 6, 1, "TINT", "ACCENT", 1.5) + R(14.4, 14.6, 7, 6, 1, "TINT", "ACCENT", 1.5) + P("M9.6 6.4 H18 V12.8 M15.6 10.8 L18 13.6 L20.4 10.8", "FG", 1.7),
    "connect_curve": R(2.6, 3.4, 7, 6, 1, "TINT", "ACCENT", 1.5) + R(14.4, 14.6, 7, 6, 1, "TINT", "ACCENT", 1.5) + P("M9.6 6.4 C17 6.4 18 9 18 12.8 M15.6 10.8 L18 13.6 L20.4 10.8", "FG", 1.7),
    "alt_text": R(3, 4, 18, 11, 1.6) + P("M5 13 L9 8.6 L12 11.6 L14.6 9.4 L18.6 13", "ACCENT", 1.5) + C(15.6, 7.2, 1.1, "GOLD", "", 0) + P("M4 18.6 H20 M4 21.6 H13", "FG", 1.5),
    "brightness": C(12, 12, 4.4, "GOLD_TINT", "GOLD", 1.7) + P("M12 7.6 A4.4 4.4 0 0 1 12 16.4 Z", "", 0, "GOLD") + P("M12 2.6 V4.6 M12 19.4 V21.4 M2.6 12 H4.6 M19.4 12 H21.4 M5.4 5.4 L6.8 6.8 M17.2 17.2 L18.6 18.6 M18.6 5.4 L17.2 6.8 M6.8 17.2 L5.4 18.6", "GOLD", 1.7),
    "grayscale": R(3, 5, 18, 14, 1.6, "SURFACE", "FG") + P("M3.8 16.6 L9 10.6 L12.4 14 L15 11.8 L20.2 16.6 V18.2 H3.8 Z", "MUTED", 1.3, "MUTED") + C(15.8, 8.6, 1.5, "MUTED", "", 0),
    "table_style": R(3, 4, 18, 16, 1.5) + R(3, 4, 18, 4.4, 1.5, "ACCENT", "") + R(3.7, 12.2, 16.6, 3.6, 0, "TINT", "") + P("M3 12.2 H21 M3 15.8 H21 M9 8.4 V20 M15 8.4 V20", "MUTED", 1.1),
    "chart_axis": P("M4.5 3 V19.5 H21", "FG", 1.8) + P("M2.8 6 H4.5 M2.8 10.5 H4.5 M2.8 15 H4.5", "ACCENT", 1.6) + P("M7.5 16 L11.5 10.5 L14.8 13 L20 6.4", "ACCENT", 1.8),
    "custom_show": R(2.5, 4, 12, 8.6, 1.3) + R(5, 8, 12, 8.6, 1.3, "TINT", "ACCENT") + C(17, 17, 4.9, "TINT", "ACCENT", 1.5) + P("M15.5 14.7 L19.4 17 L15.5 19.3 Z", "ACCENT", 1.1, "ACCENT"),
    "summary_slide": slide() + "".join(C(7, y, 1.1, "ACCENT", "", 0) for y in (9, 12.2, 15.4)) + P("M9.8 9 H17.5 M9.8 12.2 H17.5 M9.8 15.4 H14.6", "FG", 1.5),
    "labels": "".join(R(x, y, 7.6, 4.6, 1, "TINT" if (x, y) == (3.4, 4) else "SURFACE", "ACCENT" if (x, y) == (3.4, 4) else "FG", 1.4) for x in (3.4, 13) for y in (4, 10, 16)),
    "tickets": P("M3 7 H21 V10.4 A1.8 1.8 0 0 0 21 14 V17.4 H3 V14 A1.8 1.8 0 0 0 3 10.4 Z", "ACCENT", 1.6, "TINT") + P("M15 7.6 V17", "ACCENT", 1.4, dash="1.8 1.8") + lines(6.4, 10.6, (5.6, 4), 3.2, "FG"),
    "part_insert": R(3, 3.5, 7, 7, 1.2, "TINT", "ACCENT") + R(3, 13.5, 7, 7, 1.2) + R(13.5, 3.5, 7, 7, 1.2) + new(17.4, 17.4),
    "part_save": R(3, 3.5, 7, 7, 1.2, "TINT", "ACCENT") + R(3, 13.5, 7, 7, 1.2) + R(13.5, 3.5, 7, 7, 1.2) + ok(17.4, 17.4),
    "invoice": page() + lines(8, 9.4, (8, 8), 2.8) + P("M8 17.8 H11", "MUTED", 1.4) + P("M12.6 17.8 H16.4 M12.6 15.6 H16.4", "ACCENT", 1.7),
    "design_check": page(3.5, 3, 13, 17) + lines(6, 8.6, (7, 7, 4), 3) + C(16.4, 15.4, 4, "BLUE_TINT", "BLUE", 1.5) + P("M19.4 18.4 L21.8 20.8", "FG", 2) + P("M14.6 15.4 L16 16.8 L18.2 14", "BLUE", 1.4),
    "booklet": P("M12 5.4 C9.4 3.6 6 3.6 3 4.6 V19 C6 18 9.4 18 12 19.8 Z", "ACCENT", 1.5, "TINT") + P("M12 5.4 C14.6 3.6 18 3.6 21 4.6 V19 C18 18 14.6 18 12 19.8 Z", "FG", 1.5, "SURFACE") + P("M12 8 V10 M12 14 V16", "DANGER", 1.8),
    "package": P("M12 3 L20.5 7.2 V16.8 L12 21 L3.5 16.8 V7.2 Z", "GOLD", 1.6, "GOLD_TINT") + P("M3.5 7.2 L12 11.4 L20.5 7.2 M12 11.4 V21", "GOLD", 1.5) + P("M7.6 5.2 L16.2 9.4 V12.4", "FG", 1.4),
    # Documents and notebooks
    "row_height": R(9, 4, 12, 16, 1.4) + P("M9 9.4 H21 M9 14.8 H21", "MUTED", 1.2) + R(9.7, 9.9, 10.6, 4.4, 0, "TINT", "") + P("M4.5 4.5 V19.5 M2.4 7 L4.5 4.5 L6.6 7 M2.4 17 L4.5 19.5 L6.6 17", "ACCENT", 1.6),
    "cell_margins": R(3, 5, 18, 14, 1.5) + R(6.4, 8.2, 11.2, 7.6, 0.4, "TINT", "ACCENT", 1.2, "2 1.6") + P("M9 11 H15 M9 13.4 H13", "FG", 1.4),
    "page_vcenter": page() + arrow(12, 4.8, 12, 9, "ACCENT", 1.5, 1.8) + arrow(12, 19.4, 12, 15.2, "ACCENT", 1.5, 1.8) + P("M8 12.1 H16", "FG", 1.8),
    "recent": C(12, 12.4, 8.2, "TINT", "ACCENT", 1.6) + P("M12 7.6 V12.6 L15.4 14.6", "FG", 1.7) + P("M3 4.4 V8.6 H7.2", "ACCENT", 1.7),
    "daily_journal": R(4, 3.5, 16, 17.5, 1.8) + P("M4 5.3 A1.8 1.8 0 0 1 5.8 3.5 H18.2 A1.8 1.8 0 0 1 20 5.3 V8 H4 Z", "ACCENT", 1.2, "ACCENT") + lines(7, 11.4, (10, 10, 6), 3.2, "FG"),
    "cornell": R(4, 3, 16, 18, 1.5) + P("M9.4 3 V15.6 M4 15.6 H20", "ACCENT", 1.6) + lines(11.6, 7, (6, 6, 4), 3) + P("M6.4 18.4 H17", "MUTED", 1.4),
    "kanban": "".join(R(x, 4, 5.4, h, 1, f, s, 1.4) for x, h, f, s in ((2.6, 16, "TINT", "ACCENT"), (9.3, 11, "GOLD_TINT", "GOLD"), (16, 7, "BLUE_TINT", "BLUE"))),
    "backlinks": page(9, 3, 12, 16) + P("M12 9 H17.6 M12 12 H17.6", "MUTED", 1.4) + P("M12.6 15.6 H4.4 A2 2 0 0 0 2.6 17.6 V20.4 M9 12 L12.8 15.6 L9 19.2", "ACCENT", 1.7),
    "merge_sections": R(3, 3.5, 7, 6, 1.2, "TINT", "ACCENT") + R(14, 3.5, 7, 6, 1.2, "BLUE_TINT", "BLUE") + R(6.5, 15, 11, 6, 1.2) + P("M6.5 9.5 V12 H17.5 V9.5 M12 12 V14.6 M10.2 13 L12 14.8 L13.8 13", "FG", 1.5),
    "file_epub": page() + P("M12 9 L16.4 13.4 L12 17.8 L7.6 13.4 Z M12 13.4 L14.2 11.2 M12 13.4 L9.8 15.6", "ACCENT", 1.6),
    # Mail and data
    "out_of_office": envelope(2.5, 4, 15.5, 11.5) + C(17, 16.4, 4.8, "GOLD_TINT", "GOLD", 1.5) + P("M17 13.6 V16.6 L19 17.8", "FG", 1.5),
    "save_attachments": P("M12.6 6.4 L6.4 12.6 A2.4 2.4 0 0 0 9.8 16 L16.4 9.4 A4 4 0 0 0 10.8 3.8 L4.2 10.4 A5.6 5.6 0 0 0 9.6 19.6", "FG", 1.6) + arrow(18, 12.5, 18, 19, "ACCENT", 1.8, 2.5) + P("M13 21.4 H22", "ACCENT", 1.8),
    "conversation": envelope(2.5, 3.5, 13, 9) + P("M5.5 14.5 V18.5 H8", "MUTED", 1.5) + envelope(9.5, 13, 12, 8, "SURFACE"),
    "find_duplicates": R(3, 4, 11, 4.4, 1, "GOLD_TINT", "GOLD", 1.4) + R(3, 10, 11, 4.4, 1, "GOLD_TINT", "GOLD", 1.4) + R(3, 16, 8, 4.4, 1, "SURFACE", "MUTED", 1.4) + C(16.6, 15, 3.8, "BLUE_TINT", "BLUE", 1.5) + P("M19.4 17.8 L22 20.4", "FG", 2),
    "find_unmatched": R(3, 4, 7, 4.2, 0.9, "TINT", "ACCENT", 1.4) + R(14, 4, 7, 4.2, 0.9, "TINT", "ACCENT", 1.4) + P("M10 6.1 H14", "ACCENT", 1.6) + R(3, 13, 7, 4.2, 0.9, "DANGER_TINT", "DANGER", 1.4) + P("M10.6 15.1 H12.6", "DANGER", 1.6) + P("M15 12.6 L20 17.6 M20 12.6 L15 17.6", "DANGER", 1.8),
    # Mail
    "new_mail": envelope(2.5, 4.5, 17, 12.5) + new(18, 17),
    "mail": envelope(),
    "mail_unread": envelope(3, 6.5, 17, 12.5) + C(19, 6.5, 3.2, "DANGER", "SURFACE", 1.2),
    "mail_read": P("M3 10 L12 3.6 L21 10 V20 H3 Z", "ACCENT", 1.5, "TINT") + P("M3.6 10.6 L12 16 L20.4 10.6", "ACCENT", 1.5) + P("M7.5 9.4 H16.5", "MUTED", 1.3),
    "mail_older": envelope(2.5, 4, 16, 11.5) + arrow(18.5, 11.5, 18.5, 21, "FG", 1.8, 2.8),
    "reply": P("M9.5 6 L4 11.5 L9.5 17 M4.4 11.5 H14 C18 11.5 20 13.8 20 18.5", "ACCENT", 1.9),
    "reply_all": P("M7.5 6 L2.5 11.5 L7.5 17", "BLUE", 1.7) + P("M12 6 L7 11.5 L12 17 M7.4 11.5 H15.5 C19 11.5 21 13.8 21 18.5", "ACCENT", 1.8),
    "forward": P("M14.5 6 L20 11.5 L14.5 17 M19.6 11.5 H10 C6 11.5 4 13.8 4 18.5", "BLUE", 1.9),
    "flag": P("M6 21 V3.5", "FG", 1.8) + P("M6 4.2 C9 2.8 11.6 6 18.8 4.4 V13 C11.6 14.6 9 11.4 6 12.8 Z", "DANGER", 1.5, "DANGER_TINT"),
    "important": P("M3.5 8 H11 M3.5 12 H9", "MUTED", 1.3) + C(12, 12, 8.6, "DANGER_TINT", "DANGER", 1.6) + P("M12 7.2 V13", "DANGER", 2.2) + C(12, 16.4, 1.2, "DANGER", "", 0),
    "mail_rule": envelope(2.5, 3.5, 14, 10) + P("M10 12.5 H21.5 L17.4 17 V21 L14.2 19.4 V17 Z", "GOLD", 1.4, "GOLD_TINT"),
    "inbox": P("M5.5 4 H18.5 L21 13 V20 H3 V13 Z", "ACCENT", 1.5, "SURFACE") + P("M3 13 H8 L9.6 15.8 H14.4 L16 13 H21 V20 H3 Z", "ACCENT", 1.5, "TINT") + arrow(12, 5.6, 12, 12, "FG", 1.6, 2.2),
    "archive": R(3, 4, 18, 5, 1.2, "TINT", "ACCENT") + P("M4.5 9 V20 H19.5 V9", "FG", 1.5, "SURFACE") + P("M9.5 12.8 H14.5", "ACCENT", 1.9),
    "new_folder": P("M3 6 H8.5 L10.5 8 H19 V17 H3 Z", "GOLD", 1.5, "GOLD_TINT") + new(18, 17.4),
    "empty_trash": P("M4 6.5 H20 M9 6.5 V4 H15 V6.5", "FG", 1.6) + P("M6 6.5 L7 20.5 H17 L18 6.5", "FG", 1.6, "SURFACE") + P("M9.6 10.6 L14.4 16.4 M14.4 10.6 L9.6 16.4", "DANGER", 1.7),
    "mail_open_file": P("M3 18.5 V5 H8.5 L10.5 7 H18 V10", "GOLD", 1.5, "GOLD_TINT") + envelope(7.5, 10.5, 14, 10),
    "mail_save_file": envelope(2.5, 3.5, 15, 11) + arrow(17.5, 11, 17.5, 18, "FG", 1.8, 2.6) + P("M12.5 18.5 V21 H22 V18.5", "FG", 1.6),
    "account": C(10, 8, 4, "TINT", "ACCENT", 1.6) + P("M2.8 20 C3.4 13.4 16.6 13.4 17.2 20", "ACCENT", 1.6, "TINT") + C(18.6, 8.4, 2.1, "", "FG", 1.4) + P("M18.6 4.8 V6 M18.6 10.8 V12 M15 8.4 H16.2 M21 8.4 H22.2 M16.1 5.9 L16.9 6.7 M20.3 10.1 L21.1 10.9 M21.1 5.9 L20.3 6.7 M16.9 10.1 L16.1 10.9", "FG", 1.3),
    "address_book": R(5, 3, 14.5, 18, 2, "TINT", "ACCENT") + P("M3 7 H6.4 M3 12 H6.4 M3 17 H6.4", "FG", 1.6) + C(12.6, 9.6, 2.4, "SURFACE", "ACCENT", 1.4) + P("M8.8 16.6 C9.2 13 16 13 16.4 16.6", "ACCENT", 1.5),
    "tasks": P("M3.6 6.6 L5.4 8.4 L8.6 4.6 M3.6 13 L5.4 14.8 L8.6 11", "ACCENT", 1.8) + P("M11.6 6.8 H20.5 M11.6 13.2 H20.5 M11.6 19.4 H20.5", "FG", 1.7) + R(4, 17.2, 4.4, 4.2, 0.8, "SURFACE", "MUTED", 1.3),
    "todo": R(3.5, 3.5, 17, 17, 2.4, "TINT", "ACCENT", 1.6) + P("M7.4 12.2 L10.6 15.4 L16.8 8.6", "ACCENT", 2.2),
    "new_event": R(3, 5, 15.5, 14, 1.8) + P("M3 6.8 A1.8 1.8 0 0 1 4.8 5 H16.7 A1.8 1.8 0 0 1 18.5 6.8 V9 H3 Z", "BLUE", 1.3, "BLUE") + P("M7 3.4 V6 M14.5 3.4 V6", "FG", 1.6) + new(18, 17.4),
    "new_contact": C(9.6, 8, 4, "TINT", "ACCENT", 1.6) + P("M2.6 19.6 C3.2 13 13 13 15 16", "ACCENT", 1.6) + new(18, 17.4),
    "new_task": R(3, 3.5, 14, 14, 2, "TINT", "ACCENT") + P("M6.4 10.4 L9 13 L13.8 7.6", "ACCENT", 1.9) + new(18, 17.4),
    "mail_find": envelope(2.5, 4, 15, 11) + C(16, 15, 3.8, "BLUE_TINT", "BLUE", 1.5) + P("M18.8 17.8 L21.6 20.6", "FG", 2),
    "reading_pane": R(3, 4, 18, 16, 2) + P("M11 4 V20", "FG", 1.4) + P("M11 4.7 H19 A1.3 1.3 0 0 1 20.3 6 V18 A1.3 1.3 0 0 1 19 19.3 H11 Z", "", 0, "TINT") + P("M5.4 8 H8.6 M5.4 11.4 H8.6 M5.4 14.8 H8.6", "MUTED", 1.4) + P("M13.4 8 H18 M13.4 11.4 H18 M13.4 14.8 H16.4", "ACCENT", 1.5),
    # Databases
    "db_table": R(3, 4, 18, 16, 1.8) + P("M3 5.8 A1.8 1.8 0 0 1 4.8 4 H19.2 A1.8 1.8 0 0 1 21 5.8 V8.6 H3 Z", "ACCENT", 1.3, "ACCENT") + P("M3 12.4 H21 M3 16.2 H21 M9 8.6 V20 M15 8.6 V20", "MUTED", 1.2),
    "new_table": R(3, 3.5, 15.5, 14, 1.6) + P("M3 5.1 A1.6 1.6 0 0 1 4.6 3.5 H16.9 A1.6 1.6 0 0 1 18.5 5.1 V7.6 H3 Z", "ACCENT", 1.2, "ACCENT") + P("M3 12.4 H18.5 M8.2 7.6 V17.5 M13.4 7.6 V17.5", "MUTED", 1.2) + new(18, 17.4),
    "design_layout": R(3, 4, 14, 16, 1.6) + P("M3 8.4 H17 M3 12.4 H17 M3 16.4 H17 M8 8.4 V20", "MUTED", 1.2) + P("M3 5.6 A1.6 1.6 0 0 1 4.6 4 H15.4 A1.6 1.6 0 0 1 17 5.6 V8.4 H3 Z", "ACCENT", 1.2, "TINT") + P("M19 7.6 L22 10.6 L14.6 18 L11 18.8 L11.8 15.2 Z", "FG", 1.4, "GOLD_TINT"),
    "db_query": R(3, 3.5, 13, 12, 1.5) + P("M3 7.4 H16 M3 11.4 H16 M8.4 3.5 V15.5", "MUTED", 1.2) + C(14.6, 14, 4.4, "TINT", "ACCENT", 1.6) + P("M17.8 17.2 L21.4 20.8", "FG", 2.2),
    "run_sql": drum(9.5) + C(17, 16.6, 5, "TINT", "ACCENT", 1.5) + P("M15.4 14 L19.6 16.6 L15.4 19.2 Z", "ACCENT", 1.1, "ACCENT"),
    "db_form": R(3, 3.5, 18, 17, 1.8) + P("M5.6 7.4 H9 M5.6 12 H9", "MUTED", 1.5) + R(11, 5.6, 7.6, 3.6, 0.7, "TINT", "ACCENT", 1.2) + R(11, 10.4, 7.6, 3.6, 0.7, "TINT", "ACCENT", 1.2) + R(12.6, 16, 6, 2.6, 0.7, "ACCENT", ""),
    "db_report": page() + P("M8 17.6 V14.6 M11 17.6 V12 M14 17.6 V13.4", "ACCENT", 2) + P("M7.6 7 H11.6 M7.6 9.6 H10.4", "MUTED", 1.4),
    "add_row": R(3, 3.5, 17, 5, 1, "SURFACE", "MUTED", 1.4) + R(3, 11, 17, 5, 1, "TINT", "ACCENT", 1.5) + new(18, 18),
    "duplicate_row": R(3, 4, 15, 5, 1, "SURFACE", "FG", 1.4) + R(3, 14, 15, 5, 1, "TINT", "ACCENT", 1.5) + P("M21 6.5 V16.5 M19.2 14.6 L21 16.6 L22.8 14.6", "ACCENT", 1.5),
    "compact_db": drum(9.5) + P("M21 9 L17.4 12.6 M17.2 9.2 V12.8 H20.8 M21 21 L17.4 17.4 M17.2 20.8 V17.2 H20.8", "ACCENT", 1.6),
    "db_check": drum(9.5) + ok(17.4, 16.8),
    "db_documenter": page(3, 3, 12, 15) + lines(6, 9.6, (6, 4)) + P("M12 12.4 V18.6 C12 21.2 21 21.2 21 18.6 V12.4", "ACCENT", 1.4, "SURFACE") + f'<ellipse cx="16.5" cy="12.4" rx="4.5" ry="1.8" fill="{_c("TINT")}" stroke="{_c("ACCENT")}" stroke-width="1.4"/>',
    "import_table": R(9, 4, 12, 16, 1.5) + P("M9 8.4 H21 M9 14 H21 M15 8.4 V20", "MUTED", 1.2) + P("M9 5.5 A1.5 1.5 0 0 1 10.5 4 H19.5 A1.5 1.5 0 0 1 21 5.5 V8.4 H9 Z", "ACCENT", 1.2, "TINT") + arrow(2.5, 14, 12, 14, "ACCENT", 2, 3),
    "export_table": R(3, 4, 12, 16, 1.5) + P("M3 8.4 H15 M3 14 H15 M9 8.4 V20", "MUTED", 1.2) + P("M3 5.5 A1.5 1.5 0 0 1 4.5 4 H13.5 A1.5 1.5 0 0 1 15 5.5 V8.4 H3 Z", "ACCENT", 1.2, "TINT") + arrow(12, 14, 21.5, 14, "BLUE", 2, 3),
    "file_json": page() + P("M10 10.4 C8.6 10.4 9.6 13.6 8 13.9 C9.6 14.2 8.6 17.4 10 17.4 M14 10.4 C15.4 10.4 14.4 13.6 16 13.9 C14.4 14.2 15.4 17.4 14 17.4", "ACCENT", 1.5),
    "file_sql": page() + '<ellipse cx="12" cy="11.2" rx="3.8" ry="1.5" fill="' + _c("TINT") + '" stroke="' + _c("ACCENT") + '" stroke-width="1.4"/>' + P("M8.2 11.2 V16.4 C8.2 18.4 15.8 18.4 15.8 16.4 V11.2 M8.2 13.9 C8.2 15.8 15.8 15.8 15.8 13.9", "ACCENT", 1.4),
    "file_csv": page() + P("M8 11 H9.6 M8 14 H9.6 M8 17 H9.6 M14.4 11 H16 M14.4 14 H16 M14.4 17 H16", "FG", 1.5) + P("M12 11 L11.6 12 M12 14 L11.6 15 M12 17 L11.6 18", "ACCENT", 1.7),
    # Files of other kinds
    "export_pdf": page(5, 3, 14, 18, "SURFACE", "DANGER") + P("M8.2 17.4 C11.4 15.4 12.2 12.6 11.8 10.4 C11.4 8.8 10.2 10 11 11.8 C12 14.2 13.6 15.6 15.8 15.8 C17 15.6 15.4 14.4 13.4 14.8 C11.2 15.2 9.6 15.8 8.4 17 C7.6 17.8 7.8 18 8.2 17.4", "DANGER", 1.2),
    "file_word": page() + P("M8 11 L9.4 17 L12 12.2 L14.6 17 L16 11", "BLUE", 1.6),
    "file_html": page() + P("M10 11.4 L7.8 14 L10 16.6 M14 11.4 L16.2 14 L14 16.6 M12.8 10.8 L11.2 17.2", "ACCENT", 1.5),
    "file_markdown": page() + P("M7.8 17 V11.6 L10 14.2 L12.2 11.6 V17 M15 11.6 V16.6 M13.6 15.2 L15 16.8 L16.4 15.2", "ACCENT", 1.4),
    "file_image": page() + C(9.6, 11.4, 1.3, "GOLD", "", 0) + P("M7.4 18 L10.6 14.4 L12.6 16.4 L14.2 14.8 L16.6 18 Z", "ACCENT", 1.3, "TINT"),
    "file_text": page() + lines(8, 10.6, (8, 8, 8, 5), 2.6, "FG", 1.4),
    "file_vector": page() + P("M8.4 17 C8.4 11.6 15.6 16.4 15.6 11", "ACCENT", 1.6) + R(7.3, 15.9, 2.2, 2.2, 0.2, "SURFACE", "FG", 1.2) + R(14.5, 9.9, 2.2, 2.2, 0.2, "SURFACE", "FG", 1.2),
    "save_as": P("M4 4 H15 L18 7 V11 M4 4 V18 H10 M7 4 V8.4 H13.6 V4", "BLUE", 1.5) + P("M19.6 11.4 L22.2 14 L15.4 20.8 L12.2 21.4 L12.8 18.2 Z", "FG", 1.4, "GOLD_TINT"),
    # Publications
    "text_frame": frame_text(),
    "link_text": R(2.5, 3.5, 9, 7.5, 1, "TINT", "ACCENT", 1.4) + R(12.5, 13, 9, 7.5, 1, "TINT", "ACCENT", 1.4) + lines(5, 6, (4, 4), 2.6) + P("M7 11 V16.8 H12 M10 14.6 L12.2 16.8 L10 19", "FG", 1.6),
    "master_page": R(7, 3, 13.5, 14, 1.2, "SURFACE", "MUTED") + R(3.5, 7, 13.5, 14, 1.2, "TINT", "ACCENT") + P("M6.6 17.6 V11 L10.2 15 L13.8 11 V17.6", "ACCENT", 1.7),
    "pin": P("M9 3.5 H15 L14.2 9.6 L17.6 13 V14.6 H6.4 V13 L9.8 9.6 Z", "ACCENT", 1.5, "TINT") + P("M12 14.6 V21", "FG", 1.8),
    "lock": P("M8 10.5 V7.6 C8 2.8 16 2.8 16 7.6 V10.5", "FG", 1.7) + R(5, 10.5, 14, 10, 1.8, "GOLD_TINT", "GOLD", 1.6) + C(12, 14.6, 1.5, "GOLD", "", 0) + P("M12 15 V17.6", "GOLD", 1.7),
    "bleed_marks": R(6.5, 6.5, 11, 11, 0.5, "TINT", "ACCENT", 1.5) + P("M2 6.5 H4.6 M6.5 2 V4.6 M17.5 2 V4.6 M19.4 6.5 H22 M2 17.5 H4.6 M6.5 19.4 V22 M17.5 19.4 V22 M19.4 17.5 H22", "DANGER", 1.6),
    "paper_a4": R(5, 3, 14, 18, 1) + P("M7.4 15.4 L9.6 9 L11.8 15.4 M8.2 13.4 H11 M15.6 15.4 V9 L13 13.4 H16.8", "ACCENT", 1.4),
    "paper_a5": R(3, 5.5, 18, 13, 1) + P("M6 15.2 L8.6 8.8 L11.2 15.2 M7 13 H10.2 M17.6 8.8 H14 L13.8 11.6 C17.8 10.4 18.6 15.2 15.4 15.2 C14.4 15.2 13.8 14.8 13.4 14.2", "ACCENT", 1.5),
    "business_card": R(2.5, 6, 19, 12, 1.5) + C(7.6, 10.6, 1.9, "TINT", "ACCENT", 1.4) + P("M4.8 15.4 C5 12.8 10.2 12.8 10.4 15.4", "ACCENT", 1.4) + lines(13, 10, (5.6, 5.6, 3.4), 2.6),
    "preflight": page(3.5, 3, 13, 17) + P("M6.4 10 L7.4 11 L9 9 M6.4 14.4 L7.4 15.4 L9 13.4", "ACCENT", 1.4) + P("M11 10.2 H13.4", "MUTED", 1.4) + C(16, 15.4, 3.6, "BLUE_TINT", "BLUE", 1.5) + P("M18.6 18 L21.4 20.8", "FG", 2),
    "qr_code": "".join(R(x, y, 6, 6, 0.8, "SURFACE", "FG", 1.6) + R(x + 2, y + 2, 2, 2, 0.2, "ACCENT", "") for x, y in ((3.5, 3.5), (14.5, 3.5), (3.5, 14.5))) + "".join(R(x, y, 2.2, 2.2, 0.2, "FG", "") for x, y in ((13.6, 13.6), (18.4, 13.6), (16, 16), (13.6, 18.4), (18.4, 18.4))),
    "barcode": P("M4 5 V19 M9.4 5 V16.4 M15 5 V16.4 M20 5 V19", "FG", 1.4) + P("M6.6 5 V16.4 M12.4 5 V16.4 M17.6 5 V16.4", "FG", 2.4) + P("M7 20 H17", "ACCENT", 1.5),
    "guide_v": page(4, 3, 16, 18, "SURFACE", "MUTED") + P("M11 1.8 V22.2", "BLUE", 1.9, dash="3.4 2.2") + new(18.4, 18),
    "guide_h": page(4, 3, 16, 18, "SURFACE", "MUTED") + P("M1.8 12 H22.2", "BLUE", 1.9, dash="3.4 2.2") + new(18.4, 18),
    "guides_clear": R(3.5, 3.5, 15, 15, 1.5, "SURFACE", "MUTED") + P("M8 2 V20 M2 8 H20", "BLUE", 1.4, dash="3 2") + no(18, 18),
    "print_ready": page(3.5, 3, 13, 17, "SURFACE", "DANGER") + P("M6.6 10.6 H12 M6.6 13.6 H11", "DANGER", 1.5) + R(12, 14.6, 9.5, 5, 1, "TINT", "FG", 1.4) + P("M14 14.6 V12.4 H19.5 V14.6 M14.4 18 H19", "FG", 1.3),
    # Notebooks
    "new_section": P("M3 5 H12 V20 H4.5 A1.5 1.5 0 0 1 3 18.5 Z", "ACCENT", 1.5, "TINT") + P("M12 5 H16.4 A1 1 0 0 1 17.4 6 V9 A1 1 0 0 1 16.4 10 H12", "GOLD", 1.5, "GOLD_TINT") + P("M6 9 H9 M6 12.4 H9", "ACCENT", 1.4) + new(17.4, 17.4),
    "new_page": page(4, 3, 13, 17) + lines(7, 10, (7, 5)) + new(17.4, 17.4),
    "new_subpage": page(3, 3, 9, 11.5) + P("M6 14.5 V18 H9.6", "MUTED", 1.6) + page(10, 9.5, 10.5, 11.5, "TINT", "ACCENT") + P("M15.2 14.4 V18.8 M13 16.6 H17.4", "ACCENT", 1.6),
    "delete_page": page(4, 3, 13, 17) + lines(7, 10, (7, 5)) + no(17.4, 17.4),
    "duplicate_page": page(8.5, 3, 12, 14.5, "SURFACE", "MUTED") + page(3.5, 7, 12, 14.5, "TINT", "ACCENT") + P("M6.6 14 H12.4 M6.6 17.4 H10.4", "ACCENT", 1.4),
    "page_template": page() + R(7.6, 9.8, 8.8, 2.4, 0.4, "ACCENT", "") + R(7.6, 14, 3.8, 4, 0.4, "TINT", "ACCENT", 1.1) + R(12.6, 14, 3.8, 4, 0.4, "TINT", "ACCENT", 1.1),
    "note_block": P("M4 3.5 H20 V14.5 L14 20.5 H4 Z", "GOLD", 1.5, "GOLD_TINT") + P("M20 14.5 H14 V20.5", "GOLD", 1.5) + lines(7, 8, (10, 7), 3.4, "FG", 1.5),
    "tag_star": P(_STAR, "GOLD", 1.6, "GOLD_TINT"),
    "find_tags": P("M3 4 H10.6 L18 11.4 L11.4 18 L3 9.6 Z", "GOLD", 1.5, "GOLD_TINT") + C(7, 8, 1.3, "FG", "", 0) + C(16, 15.6, 3.5, "BLUE_TINT", "BLUE", 1.5) + P("M18.6 18.2 L21.4 21", "FG", 2),
    "clear_ink": P("M3 8 C6 3 8 12 11 7 C13 4 15 8 17 6", "ACCENT", 1.8) + P("M14.6 10.6 L20 16 L15.4 20.6 H11.6 L9.2 18.2 Z", "DANGER", 1.5, "DANGER_TINT") + P("M11.9 13.4 L17.2 18.8", "DANGER", 1.4),
    "pen_purple": pen("#7C3AED"), "pen_blue": pen("#2563EB"), "pen_red": pen("#DC2626"),
    "pen_size": P("M4 6 H20", "FG", 1.2) + P("M4 11.5 H20", "FG", 2.6) + P("M5 18.4 H19", "ACCENT", 4.6),
    "rule_lines": R(4, 3, 16, 18, 1.5) + P("M4.6 8 H19.4 M4.6 12 H19.4 M4.6 16 H19.4", "BLUE", 1.3) + P("M8 3.6 V20.4", "DANGER", 1.2),
    "attach_file": P("M18.4 11 L11.4 18 A4.3 4.3 0 0 1 5.3 11.9 L12.9 4.3 A2.9 2.9 0 0 1 17 8.4 L9.7 15.7 A1.4 1.4 0 0 1 7.7 13.7 L14 7.4", "FG", 1.6),
    "page_versions": page(3, 3, 12, 15) + lines(6, 9.6, (6, 4)) + C(16, 15.6, 5.2, "TINT", "ACCENT", 1.5) + P("M16 12.8 V15.8 L18 17", "ACCENT", 1.5),
    # PDF
    "select_text": P("M4 3.5 L15.5 8.6 L10.8 10.4 L14.8 16.6 L12.4 18.2 L8.4 12 L4.8 15.4 Z", "FG", 1.5, "SURFACE") + P("M16.6 12 H20.6 M18.6 12 V20.6 M16.6 20.6 H20.6", "ACCENT", 1.6),
    "sticky_note": P("M4 4 H20 V15 H12 L7.5 19.6 V15 H4 Z", "GOLD", 1.5, "GOLD_TINT") + lines(7.4, 8, (9, 6), 3.2, "FG", 1.5),
    "ink_draw": P("M3 17.6 C6 11 8.6 20.4 11.6 15.4", "ACCENT", 1.9) + P("M17.4 3.6 L20.6 6.8 L13.4 14 L10 14.6 L10.6 11.2 Z", "FG", 1.5, "TINT"),
    "pdf_sign": P("M3 15.6 C5.4 8 8 8.6 7 13 C6.2 16.6 9 16 10.6 13 C11.4 16 13 15.6 14.6 14", "BLUE", 1.8) + P("M3 20 H15", "FG", 1.5) + P("M19 4 L21.6 6.6 L16.4 11.8 L13.4 12.4 L14 9.4 Z", "FG", 1.4, "GOLD_TINT") + P("M17.4 17 L18.8 18.4 L21.4 15.4", "ACCENT", 1.7),
    "comments_export": P("M3 4 H17 V13 H9 L5.4 16.6 V13 H3 Z", "GOLD", 1.5, "GOLD_TINT") + P("M6.4 8.4 H13.6", "FG", 1.4) + arrow(12, 18.4, 21, 18.4, "ACCENT", 1.9, 2.8),
    "compare": page(2.5, 3, 8.5, 13, "SURFACE", "FG") + page(13, 8, 8.5, 13, "TINT", "ACCENT") + P("M13.6 4.6 H18.4 M16.6 2.8 L18.6 4.6 L16.6 6.4 M10.4 19.4 H5.6 M7.4 17.6 L5.4 19.4 L7.4 21.2", "FG", 1.5),
    "rotate_left": P(_ANTICLOCKWISE, "ACCENT", 1.9) + R(9, 9.6, 6, 6.6, 0.8, "TINT", "FG", 1.4),
    "rotate_right": P(_CLOCKWISE, "ACCENT", 1.9) + R(9, 9.6, 6, 6.6, 0.8, "TINT", "FG", 1.4),
    "page_up": page(3, 3, 12, 17) + arrow(19, 18, 19, 7, "ACCENT", 2, 2.6),
    "page_down": page(3, 3, 12, 17) + arrow(19, 7, 19, 18, "ACCENT", 2, 2.6),
    "image_page": page(4, 3, 13, 17) + C(8.4, 10, 1.3, "GOLD", "", 0) + P("M6 16.6 L9.4 12.8 L11.6 15 L13 13.6 L14.6 15.4", "ACCENT", 1.4) + new(17.4, 17.4),
    "pdf_merge": page(2.5, 3, 8, 10) + page(13.5, 3, 8, 10) + P("M6.5 14.4 V17 H17.5 V14.4 M12 17 V21 M9.8 19 L12 21.2 L14.2 19", "ACCENT", 1.7),
    "pdf_extract": R(3, 4, 11, 16, 1.2, "SURFACE", "MUTED") + page(9, 7, 9, 11, "TINT", "ACCENT") + arrow(13.4, 13.4, 22, 13.4, "ACCENT", 1.9, 2.6),
    "pdf_split": page(2.5, 5, 8, 14) + page(13.5, 5, 8, 14, "TINT", "ACCENT") + P("M12 2.5 V21.5", "DANGER", 1.6, dash="2.8 2.2"),
    "crop": P("M6.5 2 V17.5 H22 M2 6.5 H17.5 V22", "ACCENT", 1.9) + P("M9 9 H15 V15 H9 Z", "MUTED", 1.2, "TINT", "2 1.6"),
    "bates": page() + P("M8.4 11.4 L9.4 10.8 V14 M12 10.9 A0.9 1.5 0 1 0 12.1 10.9 M15.4 11.4 L16.2 10.8 V14", "FG", 1.2) + R(7.4, 16, 9.2, 2.8, 0.5, "TINT", "ACCENT", 1.2),
    "compress": page(6, 3, 12, 18, "SURFACE", "MUTED") + arrow(12, 1.6, 12, 9.4, "ACCENT", 1.9, 2.6) + arrow(12, 22.4, 12, 14.6, "ACCENT", 1.9, 2.6) + P("M7.6 12 H16.4", "FG", 1.6),
    "flatten": P("M12 3 L20.5 7 L12 11 L3.5 7 Z", "MUTED", 1.4, "SURFACE") + arrow(12, 8, 12, 15, "ACCENT", 1.8, 2.6) + P("M3.5 17 L12 13.6 L20.5 17 L12 21 Z", "ACCENT", 1.5, "TINT") + P("M12 13 V15", "ACCENT", 1.8),
    "layers": P("M12 3 L21 7.6 L12 12.2 L3 7.6 Z", "ACCENT", 1.5, "TINT") + P("M3.4 12 L12 16.4 L20.6 12 M3.4 16.2 L12 20.6 L20.6 16.2", "FG", 1.6),
    "sanitize": page(3, 3, 12.5, 17) + lines(6, 10, (5, 3)) + P("M19.4 8.6 L15 15", "FG", 1.8) + P("M13.4 13.6 L17.6 16.6 L15.6 21 H9.6 Z", "GOLD", 1.4, "GOLD_TINT"),
    "pdf_redact": page() + R(7.4, 10, 9.2, 2.8, 0.3, "FG", "") + R(7.4, 14.8, 5.8, 2.8, 0.3, "DANGER", ""),
    "search_redact": page(3, 3, 13, 17) + R(5.6, 9.6, 7.8, 2.6, 0.3, "FG", "") + C(15.6, 15.2, 3.7, "BLUE_TINT", "BLUE", 1.5) + P("M18.4 18 L21.4 21", "FG", 2),
    "pdf_lock": page(3, 3, 13, 17, "SURFACE", "DANGER") + padlock(16.6, 14.4),
    "pdf_unlock": page(3, 3, 13, 17, "SURFACE", "DANGER") + padlock(16.6, 14.4, True),
    "form_fields": page() + R(7.4, 9, 9.2, 3, 0.6, "TINT", "ACCENT", 1.2) + R(7.4, 14.4, 3.2, 3.2, 0.5, "TINT", "ACCENT", 1.2) + P("M8.2 16 L8.9 16.7 L10 15.2", "ACCENT", 1) + P("M12.6 16 H16.4", "MUTED", 1.4),
    "certificate": R(3, 3.5, 18, 12, 1.5) + lines(6, 7.4, (8, 5), 3.2) + C(16, 14.4, 3.2, "GOLD_TINT", "GOLD", 1.5) + P("M14.2 17 L13.4 21.6 L16 20 L18.6 21.6 L17.8 17", "GOLD", 1.4, "GOLD_TINT"),
    "verify": P("M12 2.8 L20 5.6 V11.4 C20 16.4 16.6 19.8 12 21.4 C7.4 19.8 4 16.4 4 11.4 V5.6 Z", "ACCENT", 1.6, "TINT") + P("M8.2 11.8 L11 14.6 L16 9", "ACCENT", 2.1),
    "extract_images": R(3, 3.5, 13, 11, 1.4, "BLUE_TINT", "BLUE") + C(6.8, 7, 1.3, "GOLD", "", 0) + P("M4.6 12.6 L8.4 9.2 L11 11.6 L12.6 10.2 L14.6 12", "FG", 1.3) + arrow(17.6, 9, 17.6, 18, "ACCENT", 1.9, 2.8) + P("M12.6 18.6 V21 H22 V18.6", "ACCENT", 1.6),
    "extract_table": R(3, 3.5, 13, 11, 1.4) + P("M3 7.2 H16 M3 10.9 H16 M9.5 3.5 V14.5", "MUTED", 1.2) + arrow(17.6, 9, 17.6, 18, "ACCENT", 1.9, 2.8) + P("M12.6 18.6 V21 H22 V18.6", "ACCENT", 1.6),
    "images_to_pdf": R(2.5, 4, 9.5, 8, 1.2, "BLUE_TINT", "BLUE", 1.4) + P("M3.8 10.6 L6.4 8 L8.2 9.8 L9.4 8.8 L11 10.4", "BLUE", 1.3) + page(12, 8, 9.5, 13, "SURFACE", "DANGER") + P("M14.6 14.6 H19 M14.6 17.4 H18", "DANGER", 1.4) + P("M5 15 V18.4 H9.4 M7.6 16.4 L9.6 18.4 L7.6 20.4", "FG", 1.6),
    "ocr": P("M3 8 V3.5 H7.5 M16.5 3.5 H21 V8 M21 16 V20.5 H16.5 M7.5 20.5 H3 V16", "FG", 1.7) + P("M8 16 L12 7 L16 16 M9.4 13 H14.6", "ACCENT", 1.9) + P("M2 18.4 H22", "DANGER", 1.3),
    "nup": R(3, 4, 18, 16, 1.4) + "".join(R(x, y, 6, 4.8, 0.5, "TINT", "ACCENT", 1.2) for x in (5.2, 12.8) for y in (6, 13)),
}  # fmt: skip


def _wrap(body: str) -> str:
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">{body}</svg>\n'


def build_all(out_dir: Path = OUT_DIR) -> int:
    """Write every icon and remove those that no command has any more."""
    out_dir.mkdir(parents=True, exist_ok=True)
    made = {name: _wrap(body) for name, body in _ICONS.items()}
    for name, source in _FROM_ECELL.items():
        made[name] = (ECELL_DIR / f"{source}.svg").read_text(encoding="utf-8")
    for old in out_dir.glob("*.svg"):
        if old.stem not in made:
            old.unlink()
    for name, svg in made.items():
        (out_dir / f"{name}.svg").write_text(svg, encoding="utf-8", newline="\n")
    return len(made)


def build_arrows() -> int:
    """The small arrows of lists and number boxes: style sheets can only take them from picture files."""
    from PySide6.QtCore import QByteArray
    from PySide6.QtGui import QImage, QPainter
    from PySide6.QtSvg import QSvgRenderer

    count = 0
    for name, d in (("down", "M2 3.5 L5 6.5 L8 3.5"), ("up", "M2 6.5 L5 3.5 L8 6.5")):
        for tone, colour in (("dark", "#475569"), ("light", "#E2E8F0")):
            svg = f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"><path d="{d}" fill="none" stroke="{colour}" stroke-width="1.3" stroke-linecap="round" stroke-linejoin="round"/></svg>'
            for scale, suffix in ((1, ""), (2, "@2x"), (3, "@3x")):
                img = QImage(10 * scale, 10 * scale, QImage.Format.Format_ARGB32)
                img.fill(0)
                painter = QPainter(img)
                painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
                QSvgRenderer(QByteArray(svg.encode())).render(painter)
                painter.end()
                for base in (OUT_DIR, ECELL_DIR):
                    folder = base.parent / "ui"
                    folder.mkdir(parents=True, exist_ok=True)
                    img.save(str(folder / f"arrow_{name}_{tone}{suffix}.png"))
                count += 1
    return count


if __name__ == "__main__":
    build_arrows()
    print(f"Generated {build_all()} SVGs in {OUT_DIR}")
