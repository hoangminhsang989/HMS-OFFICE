"""Shared QPainter rendering helpers for GridCanvas & PrintEngine parity."""

from __future__ import annotations

import math
import re
from typing import Any

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import (
    QBrush,
    QColor,
    QFont,
    QFontMetricsF,
    QImage,
    QLinearGradient,
    QPainter,
    QPainterPath,
    QPen,
    QPolygonF,
    QRadialGradient,
    QTextCharFormat,
    QTextLayout,
    QTextOption,
)

from hms_excel.bridge import WorkbookBridge, parse_a1_or_range
from hms_excel.ui.theme import CELL_TEXT_COLOR, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, UI_FONT_FAMILY

_BORDER_WEIGHT_PX: dict[str, float] = {
    "hairline": 0.75,
    "hair": 0.75,
    "thin": 1.0,
    "medium": 2.0,
    "thick": 3.0,
}

_PEN_LINE_STYLES: dict[str, Qt.PenStyle] = {
    "continuous": Qt.PenStyle.SolidLine,
    "solid": Qt.PenStyle.SolidLine,
    "thin": Qt.PenStyle.SolidLine,
    "medium": Qt.PenStyle.SolidLine,
    "thick": Qt.PenStyle.SolidLine,
    "double": Qt.PenStyle.SolidLine,
    "dash": Qt.PenStyle.DashLine,
    "dashed": Qt.PenStyle.DashLine,
    "medium_dashed": Qt.PenStyle.DashLine,
    "dot": Qt.PenStyle.DotLine,
    "dotted": Qt.PenStyle.DotLine,
    "hair": Qt.PenStyle.DotLine,
    "hairline": Qt.PenStyle.DotLine,
    "dash_dot": Qt.PenStyle.DashDotLine,
    "medium_dash_dot": Qt.PenStyle.DashDotLine,
    "slant_dash_dot": Qt.PenStyle.DashDotDotLine,
    "dash_dot_dot": Qt.PenStyle.DashDotDotLine,
    "medium_dash_dot_dot": Qt.PenStyle.DashDotDotLine,
}

FILL_BRUSH_STYLES: dict[str, Qt.BrushStyle] = {
    "solid": Qt.BrushStyle.SolidPattern,
    "automatic": Qt.BrushStyle.SolidPattern,
    "gray75": Qt.BrushStyle.Dense2Pattern,
    "gray50": Qt.BrushStyle.Dense4Pattern,
    "semi_gray75": Qt.BrushStyle.Dense4Pattern,
    "gray25": Qt.BrushStyle.Dense5Pattern,
    "gray16": Qt.BrushStyle.Dense6Pattern,
    "gray8": Qt.BrushStyle.Dense7Pattern,
    "horizontal": Qt.BrushStyle.HorPattern,
    "light_horizontal": Qt.BrushStyle.HorPattern,
    "vertical": Qt.BrushStyle.VerPattern,
    "light_vertical": Qt.BrushStyle.VerPattern,
    "down": Qt.BrushStyle.FDiagPattern,
    "light_down": Qt.BrushStyle.FDiagPattern,
    "up": Qt.BrushStyle.BDiagPattern,
    "light_up": Qt.BrushStyle.BDiagPattern,
    "checker": Qt.BrushStyle.Dense4Pattern,
    "grid": Qt.BrushStyle.CrossPattern,
    "criss_cross": Qt.BrushStyle.DiagCrossPattern,
}

_ACCOUNTING_SPLIT_RE = re.compile(r"^\s*([^\d\s,\.\-\(\)]{1,6})\s{2,}(.+?)\s*$")


def _rgb_to_qcolor(rgb: int | None, *, bw: bool = False, default: str = CELL_TEXT_COLOR) -> QColor:
    if rgb is None:
        col = QColor(default)
    else:
        v = int(rgb) & 0xFFFFFF
        col = QColor((v >> 16) & 0xFF, (v >> 8) & 0xFF, v & 0xFF)
    if bw:
        luma = int(round(0.299 * col.red() + 0.587 * col.green() + 0.114 * col.blue()))
        return QColor(0, 0, 0) if luma < 128 else QColor(255, 255, 255)
    return col


def split_accounting_display(display: str, num_format: str, value_kind: str) -> tuple[str, str] | None:
    """Split a formatted Accounting cell string into `(symbol, number_text)` for proportional layout."""
    if value_kind != "number" or not display or "*" not in (num_format or ""):
        return None
    m = _ACCOUNTING_SPLIT_RE.match(display)
    if m:
        return m.group(1), m.group(2)
    return None


def draw_underline_parity(
    painter: QPainter,
    underline_kind: str,
    text_rect: QRectF,
    pen_color: QColor,
    font: QFont,
    display: str,
    h_flag: Qt.AlignmentFlag,
    v_flag: Qt.AlignmentFlag,
    scale: float,
) -> None:
    """Render `double`, `single_accounting`, or `double_accounting` underline decorations."""
    kind = str(underline_kind or "none").lower()
    if kind not in ("double", "single_accounting", "double_accounting"):
        return
    dev = painter.device()
    fm = QFontMetricsF(font, dev) if dev is not None else QFontMetricsF(font)
    line_w = max(0.6, 0.8 * scale)
    painter.save()
    painter.setPen(QPen(pen_color, line_w))

    if v_flag == Qt.AlignmentFlag.AlignTop:
        y_base = text_rect.top() + fm.ascent() + 1.5 * scale
    elif v_flag == Qt.AlignmentFlag.AlignVCenter:
        y_base = text_rect.center().y() + (fm.ascent() - fm.descent()) * 0.5 + 1.5 * scale
    else:
        y_base = text_rect.bottom() - fm.descent() + 1.5 * scale
    y_base = min(text_rect.bottom() - 0.5, y_base)

    if kind in ("single_accounting", "double_accounting"):
        x0 = text_rect.left()
        x1 = text_rect.right()
        y_acc = min(text_rect.bottom() - 0.5, y_base + 0.5 * scale)
        painter.drawLine(QPointF(x0, y_acc), QPointF(x1, y_acc))
        if kind == "double_accounting":
            gap = max(1.6, 2.0 * scale)
            painter.drawLine(QPointF(x0, y_acc - gap), QPointF(x1, y_acc - gap))
        painter.restore()
        return

    # "double" underline follows rendered text width
    tw = min(text_rect.width(), fm.horizontalAdvance(display))
    if h_flag == Qt.AlignmentFlag.AlignRight:
        x1 = text_rect.right()
        x0 = max(text_rect.left(), x1 - tw)
    elif h_flag == Qt.AlignmentFlag.AlignHCenter:
        cx = text_rect.center().x()
        x0 = max(text_rect.left(), cx - tw * 0.5)
        x1 = min(text_rect.right(), cx + tw * 0.5)
    else:
        x0 = text_rect.left()
        x1 = min(text_rect.right(), x0 + tw)
    gap = max(1.6, 2.0 * scale)
    painter.drawLine(QPointF(x0, y_base - gap), QPointF(x1, y_base - gap))
    painter.drawLine(QPointF(x0, y_base), QPointF(x1, y_base))
    painter.restore()


def shrink_font_to_width(font: QFont, text: str, max_width: float, device: Any = None, min_pt: float = 4.0) -> QFont:
    """Scale down a font point size proportionally until `text` fits inside `max_width`."""
    if max_width <= 4.0 or not text:
        return font
    fm = QFontMetricsF(font, device) if device is not None else QFontMetricsF(font)
    tw = fm.horizontalAdvance(text)
    if tw <= max_width or tw <= 0.0:
        return font
    shrunk = QFont(font)
    ratio = max(0.25, max_width / tw)
    # Painters of printers use a fraction of a point per unit, so the floor follows the font.
    shrunk.setPointSizeF(max(min(min_pt, font.pointSizeF() * 0.25), font.pointSizeF() * ratio))
    # Letters do not shrink evenly: go on until the text really fits.
    for _step in range(20):
        fm = QFontMetricsF(shrunk, device) if device is not None else QFontMetricsF(shrunk)
        if fm.horizontalAdvance(text) <= max_width * 0.98:
            break
        shrunk.setPointSizeF(shrunk.pointSizeF() * 0.97)
    return shrunk


def draw_border_edge_parity(
    painter: QPainter,
    p1: QPointF,
    p2: QPointF,
    edge: dict[str, Any],
    scale: float,
    *,
    bw: bool = False,
    is_diagonal: bool = False,
    weight_scale_floor: float = 0.5,
) -> None:
    """Paint any border line style (including double, dashed, dotted, diagonal) for screen or print."""
    ls = str(edge.get("line_style") or "none")
    if ls == "none":
        return
    weight = str(edge.get("weight") or "thin")
    color = _rgb_to_qcolor(edge.get("color_rgb"), bw=bw, default="#000000")
    width = _BORDER_WEIGHT_PX.get(weight, 1.0) * max(weight_scale_floor, min(1.5, scale))
    pen_style = _PEN_LINE_STYLES.get(ls, Qt.PenStyle.SolidLine)

    if ls == "double" and not is_diagonal:
        gap = max(0.8, 1.0 * min(1.25, max(0.65, scale)))
        pen = QPen(color, max(0.5, 0.85 * min(1.25, max(0.65, scale))), Qt.PenStyle.SolidLine)
        painter.setPen(pen)
        if abs(p1.y() - p2.y()) < 0.5:
            painter.drawLine(QPointF(p1.x(), p1.y() - gap), QPointF(p2.x(), p2.y() - gap))
            painter.drawLine(QPointF(p1.x(), p1.y() + gap), QPointF(p2.x(), p2.y() + gap))
        else:
            painter.drawLine(QPointF(p1.x() - gap, p1.y()), QPointF(p2.x() - gap, p2.y()))
            painter.drawLine(QPointF(p1.x() + gap, p1.y()), QPointF(p2.x() + gap, p2.y()))
        return

    pen = QPen(color, width, pen_style)
    pen.setCapStyle(Qt.PenCapStyle.FlatCap)
    painter.setPen(pen)
    if is_diagonal:
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.drawLine(p1, p2)
        painter.restore()
    else:
        painter.drawLine(p1, p2)


_HYPHEN_BEFORE_DIGIT = re.compile(r"(?<=[^\W_]-)(?=\d)|(?<=--)(?=\d)")


def with_line_breaks(text: str) -> str:
    """Text to be wrapped as Excel does it: a line may also end at a hyphen before a digit."""
    return _HYPHEN_BEFORE_DIGIT.sub("\u200b", text) if "-" in text else text


def draw_rich_text(
    painter: QPainter,
    rect: QRectF,
    display: str,
    runs: list[dict[str, Any]],
    base_font: QFont,
    h_flag: Qt.AlignmentFlag,
    v_flag: Qt.AlignmentFlag,
    *,
    cell_size: float = 11.0,
    wrap: bool = False,
    bw: bool = False,
    line_factor: float = 1.0,
) -> bool:
    """Draw a cell text whose characters have formats of their own; False when the runs are stale."""
    if "".join(str(run.get("text") or "") for run in runs) != display:
        return False
    # Runs give their size in points; the base font already carries the zoom of the painter.
    base_pt = max(0.01, base_font.pointSizeF())
    option = QTextOption()
    option.setAlignment(h_flag)
    option.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere if wrap else QTextOption.WrapMode.NoWrap)
    formats: list[QTextLayout.FormatRange] = []
    if wrap:
        runs = [{**run, "text": with_line_breaks(str(run.get("text") or ""))} for run in runs]
        display = "".join(run["text"] for run in runs)
    pos = 0
    for run in runs:
        text = str(run.get("text") or "")
        span = QTextLayout.FormatRange()
        span.start = pos
        span.length = len(text.encode("utf-16-le")) // 2
        pos += span.length
        plain = not any(
            run.get(k) for k in ("bold", "italic", "underline", "strike", "font_name", "font_size", "color")
        ) and str(run.get("vert_align") or "none") == "none"
        if plain:
            continue
        font = QFont(base_font)
        if run.get("font_name"):
            font.setFamily(str(run["font_name"]))
        if run.get("font_size"):
            font.setPointSizeF(base_pt * float(run["font_size"]) / cell_size)
        font.setBold(bool(run.get("bold")))
        font.setItalic(bool(run.get("italic")))
        font.setUnderline(bool(run.get("underline")))
        font.setStrikeOut(bool(run.get("strike")))
        fmt = QTextCharFormat()
        fmt.setFont(font)
        shift = str(run.get("vert_align") or "none")
        if shift == "superscript":
            fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSuperScript)
        elif shift == "subscript":
            fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSubScript)
        color = str(run.get("color") or "")
        if len(color) >= 6:
            fmt.setForeground(_rgb_to_qcolor(int(color[-6:], 16), bw=bw))
        span.format = fmt
        formats.append(span)

    layout = QTextLayout(display.replace("\n", "\u2028"), base_font, painter.device())
    layout.setTextOption(option)
    layout.setFormats(formats)
    base = QFontMetricsF(base_font, painter.device())
    same_size = not any(r.get("font_size") and abs(float(r["font_size"]) - cell_size) > 0.05 for r in runs)
    layout.beginLayout()
    height = 0.0
    while True:
        line = layout.createLine()
        if not line.isValid():
            break
        line.setLineWidth(max(1.0, rect.width()))
        # Raised and lowered characters do not push the lines apart.
        ascent, descent = (base.ascent(), base.descent()) if same_size else (line.ascent(), line.descent())
        step = (ascent + descent) * line_factor
        line.setPosition(QPointF(0.0, height + step - descent - line.ascent()))
        height += step
    layout.endLayout()
    if v_flag == Qt.AlignmentFlag.AlignTop:
        top = rect.top()
    elif v_flag == Qt.AlignmentFlag.AlignVCenter:
        top = rect.top() + (rect.height() - height) * 0.5
    else:
        top = rect.bottom() - height
    layout.draw(painter, QPointF(rect.left(), top))
    return True


def draw_cell_text_with_parity(
    painter: QPainter,
    rect: QRectF,
    clip_rect: QRectF,
    display: str,
    style: dict[str, Any],
    color_rgb: int | None,
    value_kind: str,
    font: QFont,
    scale: float,
    *,
    force_left: bool = False,
    bw: bool = False,
    pad_x: float | None = None,
    pad_y: float | None = None,
    allow_clip_overflow: bool = False,
    runs: list[dict[str, Any]] | None = None,
    line_factor: float = 1.0,
) -> None:
    """Shared screen/print cell text renderer supporting ShrinkToFit, Accounting, & Double/Accounting underlines."""
    eff_clip = clip_rect if allow_clip_overflow else rect.adjusted(0.5, 0.5, -0.5, -0.5).intersected(clip_rect)
    if eff_clip.isEmpty():
        return

    align_cfg = style.get("alignment", {})
    h_name = str(align_cfg.get("horizontal", "general"))
    v_name = str(align_cfg.get("vertical", "bottom"))
    # Excel wraps text only, never numbers.
    wrap_text = bool(align_cfg.get("wrap_text", False)) and value_kind != "number"
    shrink = bool(align_cfg.get("shrink_to_fit", False))
    indent = int(align_cfg.get("indent", 0) or 0)
    rot = int(align_cfg.get("text_rotation", 0) or 0)

    if force_left:
        h_flag = Qt.AlignmentFlag.AlignLeft
    elif h_name == "general":
        if value_kind == "number":
            h_flag = Qt.AlignmentFlag.AlignRight
        elif value_kind in ("bool", "error"):
            h_flag = Qt.AlignmentFlag.AlignHCenter
        else:
            h_flag = Qt.AlignmentFlag.AlignLeft
    elif h_name in ("center", "center_across_selection", "distributed"):
        h_flag = Qt.AlignmentFlag.AlignHCenter
    elif h_name == "right":
        h_flag = Qt.AlignmentFlag.AlignRight
    elif h_name == "justify":
        h_flag = Qt.AlignmentFlag.AlignJustify
    else:
        h_flag = Qt.AlignmentFlag.AlignLeft

    if v_name == "top":
        v_flag = Qt.AlignmentFlag.AlignTop
    elif v_name in ("center", "justify", "distributed"):
        v_flag = Qt.AlignmentFlag.AlignVCenter
    else:
        v_flag = Qt.AlignmentFlag.AlignBottom

    pen_color = _rgb_to_qcolor(color_rgb, bw=bw, default=CELL_TEXT_COLOR)
    px_pad = max(1.5, 4.0 * scale) if pad_x is None else pad_x
    py_pad = max(0.5, 1.0 * scale) if pad_y is None else pad_y
    indent_px = indent * max(4.0, 8.0 * scale)
    left_pad = px_pad + (indent_px if h_flag == Qt.AlignmentFlag.AlignLeft else 0.0)
    right_pad = px_pad + (indent_px if h_flag == Qt.AlignmentFlag.AlignRight else 0.0)
    text_rect = QRectF(
        rect.x() + left_pad,
        rect.y() + py_pad,
        max(1.0, rect.width() - left_pad - right_pad),
        max(1.0, rect.height() - 2.0 * py_pad),
    )

    underline_kind = str(style.get("font", {}).get("underline", "none") or "none").lower()
    vert_align = str(style.get("font", {}).get("vert_align", "none") or "none").lower()
    use_qt_single_underline = underline_kind == "single"
    eff_font = QFont(font)
    eff_font.setUnderline(use_qt_single_underline)
    if vert_align in ("superscript", "subscript"):
        base_dev = painter.device()
        base_fm = QFontMetricsF(eff_font, base_dev) if base_dev is not None else QFontMetricsF(eff_font)
        eff_font.setPointSizeF(max(min(3.5, eff_font.pointSizeF()), eff_font.pointSizeF() * 0.65))
        sub_fm = QFontMetricsF(eff_font, base_dev) if base_dev is not None else QFontMetricsF(eff_font)
        sup_raise = max(2.5, base_fm.ascent() * 0.34)
        sub_drop = max(2.0, base_fm.ascent() * 0.18)
        draw_rect = QRectF(text_rect)
        if vert_align == "superscript":
            if v_flag == Qt.AlignmentFlag.AlignBottom:
                draw_rect.setBottom(max(draw_rect.top() + sub_fm.height(), draw_rect.bottom() - sup_raise))
            elif v_flag == Qt.AlignmentFlag.AlignVCenter:
                draw_rect.translate(0.0, -sup_raise)
        else:
            if v_flag == Qt.AlignmentFlag.AlignTop:
                draw_rect.setTop(min(draw_rect.bottom() - sub_fm.height(), draw_rect.top() + sup_raise))
            elif v_flag == Qt.AlignmentFlag.AlignVCenter:
                draw_rect.translate(0.0, sub_drop)
            else:
                draw_rect.translate(0.0, max(1.0, base_fm.descent() * 0.40))
    else:
        draw_rect = text_rect

    painter.save()
    painter.setClipRect(eff_clip)
    painter.setPen(pen_color)

    if rot != 0:
        painter.setFont(eff_font)
        if rot == 255:
            stacked = "\n".join(ch for ch in display if ch != "\n")
            painter.drawText(draw_rect, int(Qt.AlignmentFlag.AlignCenter), stacked)
        else:
            dev = painter.device()
            fm = QFontMetricsF(eff_font, dev) if dev is not None else QFontMetricsF(eff_font)
            rows = display.split("\n")
            text_w = max(fm.horizontalAdvance(row) for row in rows)
            text_h = fm.height() * len(rows)
            angle = math.radians(float(rot))
            # Room the turned text takes; Excel lines that box up with the edges of the cell.
            box_w = text_w * abs(math.cos(angle)) + text_h * abs(math.sin(angle))
            box_h = text_w * abs(math.sin(angle)) + text_h * abs(math.cos(angle))
            side = h_flag
            if h_name == "general" and not force_left and value_kind not in ("bool", "error"):
                # Text that climbs ends at the right edge, text that falls starts at the left one.
                side = Qt.AlignmentFlag.AlignRight if rot > 0 else Qt.AlignmentFlag.AlignLeft
            if side == Qt.AlignmentFlag.AlignRight:
                cx = draw_rect.right() - box_w * 0.5
            elif side == Qt.AlignmentFlag.AlignLeft:
                cx = draw_rect.left() + box_w * 0.5
            else:
                cx = draw_rect.center().x()
            if v_flag == Qt.AlignmentFlag.AlignTop:
                cy = draw_rect.top() + box_h * 0.5
            elif v_flag == Qt.AlignmentFlag.AlignVCenter:
                cy = draw_rect.center().y()
            else:
                cy = draw_rect.bottom() - box_h * 0.5
            painter.translate(cx, cy)
            painter.rotate(-float(rot))
            rot_box = QRectF(-text_w / 2.0, -text_h / 2.0, text_w, text_h)
            painter.drawText(
                rot_box,
                int(Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextDontClip),
                display,
            )
        painter.restore()
        return

    if shrink and not wrap_text:
        eff_font = shrink_font_to_width(
            eff_font,
            display,
            draw_rect.width(),
            device=painter.device(),
            min_pt=max(3.5, 4.0 * min(1.0, scale)),
        )

    if not runs and wrap_text and line_factor != 1.0:
        runs = [{"text": display}]
    if runs and draw_rich_text(
        painter,
        draw_rect,
        display,
        runs,
        eff_font,
        h_flag,
        v_flag,
        cell_size=max(1.0, float(style.get("font", {}).get("size") or 11.0)),
        wrap=wrap_text,
        bw=bw,
        line_factor=line_factor,
    ):
        painter.restore()
        return

    painter.setFont(eff_font)
    num_fmt = str(style.get("num_format", "General") or "General")
    acc_split = None if (wrap_text or "\n" in display or force_left) else split_accounting_display(display, num_fmt, value_kind)
    if acc_split is not None and draw_rect.width() > 8.0:
        sym, num_txt = acc_split
        painter.drawText(draw_rect, int(Qt.AlignmentFlag.AlignLeft | v_flag | Qt.TextFlag.TextSingleLine), sym)
        painter.drawText(draw_rect, int(Qt.AlignmentFlag.AlignRight | v_flag | Qt.TextFlag.TextSingleLine), num_txt)
    else:
        if wrap_text or "\n" in display:
            line_flag = Qt.TextFlag.TextWordWrap | Qt.TextFlag.TextWrapAnywhere
            painter.drawText(draw_rect, int(h_flag | v_flag | line_flag), with_line_breaks(display))
        else:
            painter.drawText(draw_rect, int(h_flag | v_flag | Qt.TextFlag.TextSingleLine), display)

    if underline_kind in ("double", "single_accounting", "double_accounting"):
        draw_underline_parity(
            painter,
            underline_kind,
            draw_rect,
            pen_color,
            eff_font,
            display,
            h_flag,
            v_flag,
            scale,
        )
    painter.restore()


def merge_hover_style_preview(style: dict[str, Any], patch: dict[str, Any] | None) -> dict[str, Any]:
    """Non-mutating merge of a ribbon/menu hover preview patch onto a cell style dict."""
    if not patch:
        return style
    out = {
        **style,
        "font": dict(style.get("font", {})),
        "fill": dict(style.get("fill", {})),
        "borders": dict(style.get("borders", {})),
        "alignment": dict(style.get("alignment", {})),
    }
    if "num_format" in patch:
        out["num_format"] = patch["num_format"]
    for sect in ("font", "fill", "alignment"):
        if isinstance(patch.get(sect), dict):
            out[sect].update(patch[sect])
    if isinstance(patch.get("borders"), dict):
        for side, spec in patch["borders"].items():
            if isinstance(spec, dict):
                cur = dict(out["borders"].get(side, {}))
                cur.update(spec)
                out["borders"][side] = cur
    return out


def parse_camera_target_range(
    bridge: WorkbookBridge, formula: str, default_sheet: str
) -> tuple[str, int, int, int, int] | None:
    """Resolve a Camera picture formula like `Sheet1!$A$1:$C$3` or `$B$2:$D$5` into coords."""
    raw = str(formula or "").strip()
    if not raw:
        return None
    if raw.startswith("="):
        raw = raw[1:].strip()
    target_sheet = default_sheet
    ref_part = raw
    if "!" in raw:
        sp, ref_part = raw.split("!", 1)
        sp = sp.strip()
        if sp.startswith("'") and sp.endswith("'") and len(sp) >= 2:
            sp = sp[1:-1].replace("''", "'")
        if sp:
            target_sheet = sp
    try:
        r0, c0, r1, c1 = parse_a1_or_range(ref_part)
        return target_sheet, r0, c0, r1, c1
    except Exception:  # noqa: BLE001
        return None


def paint_camera_picture_range(
    painter: QPainter,
    bridge: WorkbookBridge,
    cell_range_formula: str,
    target_rect: QRectF,
    active_sheet: str,
    *,
    bw: bool = False,
) -> bool:
    """Render live linked cells of a Camera picture directly into ``target_rect``."""
    parsed = parse_camera_target_range(bridge, cell_range_formula, active_sheet)
    if parsed is None or target_rect.width() <= 1.0 or target_rect.height() <= 1.0:
        return False
    target_sheet, r0, c0, r1, c1 = parsed
    try:
        if target_sheet not in bridge.sheet_names():
            matched = next(
                (s for s in bridge.sheet_names() if s.lower() == target_sheet.lower()),
                None,
            )
            if matched is None:
                return False
            target_sheet = matched
    except Exception:  # noqa: BLE001
        return False

    rows = [r for r in range(r0, min(r1 + 1, r0 + 256)) if not bridge.is_row_hidden(r, sheet=target_sheet)]
    cols = [c for c in range(c0, min(c1 + 1, c0 + 128)) if not bridge.is_col_hidden(c, sheet=target_sheet)]
    if not rows or not cols:
        return False

    src_row_h = {r: max(4.0, bridge.get_row_height(r, sheet=target_sheet)) for r in rows}
    src_col_w = {c: max(4.0, bridge.get_col_width(c, sheet=target_sheet)) for c in cols}
    tot_w = max(1.0, sum(src_col_w.values()))
    tot_h = max(1.0, sum(src_row_h.values()))
    sx = target_rect.width() / tot_w
    sy = target_rect.height() / tot_h
    eff_scale = min(sx, sy)

    painter.save()
    painter.setClipRect(target_rect)
    painter.fillRect(target_rect, QColor("#FFFFFF"))

    y_acc = target_rect.top()
    row_coords: dict[int, tuple[float, float]] = {}
    for r in rows:
        rh = src_row_h[r] * sy
        row_coords[r] = (y_acc, rh)
        y_acc += rh

    rtl = bool(bridge.get_right_to_left(target_sheet))
    col_coords: dict[int, tuple[float, float]] = {}
    if rtl:
        x_acc = target_rect.right()
        for c in cols:
            cw = src_col_w[c] * sx
            x_acc -= cw
            col_coords[c] = (x_acc, cw)
    else:
        x_acc = target_rect.left()
        for c in cols:
            cw = src_col_w[c] * sx
            col_coords[c] = (x_acc, cw)
            x_acc += cw

    show_grid = bridge.get_show_gridlines(target_sheet)
    if show_grid:
        painter.setPen(QPen(QColor("#D0D7DE" if not bw else "#AAAAAA"), 0.7))
        for _r, (ry, rh) in row_coords.items():
            painter.drawLine(QPointF(target_rect.left(), ry + rh), QPointF(target_rect.right(), ry + rh))
        for _c, (cx, cw) in col_coords.items():
            gx = cx if rtl else (cx + cw)
            painter.drawLine(QPointF(gx, target_rect.top()), QPointF(gx, target_rect.bottom()))

    styled_map = {
        (int(r), int(c)): (disp, num_v, int(sid), crgb, vkind)
        for r, c, disp, num_v, sid, crgb, vkind in bridge.iter_styled_cells(
            r0, c0, rows[-1], cols[-1], sheet=target_sheet
        )
    }
    default_sid, rs_list, cs_list = bridge.get_axis_styles(sheet=target_sheet)
    row_styles = dict(rs_list)
    col_styles = dict(cs_list)
    style_cache: dict[int, dict[str, Any]] = {}

    def get_st(sid: int) -> dict[str, Any]:
        st = style_cache.get(sid)
        if st is None:
            st = bridge.get_style_by_id(sid)
            style_cache[sid] = st
        return st

    def eff_sid(r: int, c: int) -> int:
        ent = styled_map.get((r, c))
        if ent is not None:
            return ent[2]
        if r in row_styles:
            return row_styles[r]
        if c in col_styles:
            return col_styles[c]
        return default_sid

    for r in rows:
        ry, rh = row_coords[r]
        for c in cols:
            cx, cw = col_coords[c]
            crect = QRectF(cx, ry, cw, rh)
            st = get_st(eff_sid(r, c))
            fill = st.get("fill", {})
            if fill.get("pattern", "none") != "none" and fill.get("fg_rgb") is not None:
                painter.fillRect(crect, _rgb_to_qcolor(fill.get("fg_rgb"), bw=bw))
            ent = styled_map.get((r, c))
            if ent is not None and ent[0]:
                disp, _nv, _sid, crgb, vkind = ent
                fs = st.get("font", {})
                qf = QFont(str(fs.get("name") or UI_FONT_FAMILY))
                qf.setPointSizeF(max(3.5, float(fs.get("size") or 11.0) * eff_scale))
                qf.setBold(bool(fs.get("bold", False)))
                qf.setItalic(bool(fs.get("italic", False)))
                qf.setStrikeOut(bool(fs.get("strikethrough", False)))
                col_val = crgb if crgb is not None else fs.get("color_rgb")
                draw_cell_text_with_parity(
                    painter,
                    crect,
                    target_rect,
                    str(disp),
                    st,
                    col_val,
                    str(vkind),
                    qf,
                    eff_scale,
                    bw=bw,
                )
            borders = st.get("borders", {})
            for side, p1, p2, is_diag in (
                ("left", QPointF(cx, ry), QPointF(cx, ry + rh), False),
                ("right", QPointF(cx + cw, ry), QPointF(cx + cw, ry + rh), False),
                ("top", QPointF(cx, ry), QPointF(cx + cw, ry), False),
                ("bottom", QPointF(cx, ry + rh), QPointF(cx + cw, ry + rh), False),
                ("diagonal_down", QPointF(cx, ry), QPointF(cx + cw, ry + rh), True),
                ("diagonal_up", QPointF(cx, ry + rh), QPointF(cx + cw, ry), True),
            ):
                draw_border_edge_parity(
                    painter, p1, p2, borders.get(side, {}), eff_scale, bw=bw, is_diagonal=is_diag
                )

    painter.setPen(QPen(QColor("#6B7280" if not bw else "#333333"), 0.8))
    painter.setBrush(Qt.BrushStyle.NoBrush)
    painter.drawRect(target_rect.adjusted(0.4, 0.4, -0.4, -0.4))
    painter.restore()
    return True


def image_to_grayscale_bw(image: QImage) -> QImage:
    """Flatten transparency against white and convert a raster image to grayscale."""
    if image.hasAlphaChannel():
        comp = QImage(image.size(), QImage.Format.Format_ARGB32_Premultiplied)
        comp.fill(Qt.GlobalColor.white)
        cp = QPainter(comp)
        try:
            cp.drawImage(0, 0, image)
        finally:
            cp.end()
        return comp.convertToFormat(QImage.Format.Format_Grayscale8)
    return image.convertToFormat(QImage.Format.Format_Grayscale8)


def paint_cell_fill_parity(
    painter: QPainter,
    rect: QRectF,
    fill: dict[str, Any] | None,
    *,
    bw: bool = False,
) -> bool:
    """Paint an OOXML cell fill (`solid`, pattern brush, `gradientFill`, and `bg_rgb`) for screen or print."""
    if not fill:
        return False
    pat = str(fill.get("pattern") or "none").lower()
    fg = fill.get("fg_rgb")
    bg = fill.get("bg_rgb")
    if pat in ("linear_gradient", "rectangular_gradient"):
        c0 = _rgb_to_qcolor(int(fg), bw=bw) if fg is not None else _rgb_to_qcolor(0xFFFFFF, bw=bw)
        c1 = _rgb_to_qcolor(int(bg), bw=bw) if bg is not None else _rgb_to_qcolor(0xD9E1F2, bw=bw)
        if pat == "rectangular_gradient":
            rad = max(rect.width(), rect.height()) * 0.72
            grad = QRadialGradient(rect.center(), max(1.0, rad))
            grad.setColorAt(0.0, c0)
            grad.setColorAt(1.0, c1)
        else:
            deg = float(int(fill.get("gradient_degree", 0) or 0) % 360)
            rad = math.radians(deg)
            dx = math.cos(rad)
            dy = math.sin(rad)
            half_w = rect.width() * 0.5
            half_h = rect.height() * 0.5
            extent_x = abs(dx) * half_w
            extent_y = abs(dy) * half_h
            # Project direction vector onto cell rectangle half-extents for full edge-to-edge sweep.
            sx = extent_x if dx >= 0 else -extent_x
            sy = extent_y if dy >= 0 else -extent_y
            cx, cy = rect.center().x(), rect.center().y()
            grad = QLinearGradient(QPointF(cx - sx, cy - sy), QPointF(cx + sx, cy + sy))
            grad.setColorAt(0.0, c0)
            grad.setColorAt(1.0, c1)
        painter.fillRect(rect, QBrush(grad))
        return True
    painted = False
    if bg is not None:
        painter.fillRect(rect, _rgb_to_qcolor(int(bg), bw=bw))
        painted = True
    if pat == "none":
        return painted
    brush_style = FILL_BRUSH_STYLES.get(pat, Qt.BrushStyle.SolidPattern)
    fg_color = _rgb_to_qcolor(int(fg), bw=bw) if fg is not None else _rgb_to_qcolor(0x000000, bw=bw)
    if brush_style == Qt.BrushStyle.SolidPattern:
        painter.fillRect(rect, fg_color)
    else:
        painter.fillRect(rect, QBrush(fg_color, brush_style))
    return True


def build_smooth_ink_path(screen_points: list[QPointF] | tuple[QPointF, ...]) -> QPainterPath:
    """Build a quadratic Bézier midpoint-smoothed ``QPainterPath`` from stroke samples."""
    path = QPainterPath()
    if not screen_points:
        return path
    path.moveTo(screen_points[0])
    if len(screen_points) == 2:
        path.lineTo(screen_points[1])
        return path
    for idx in range(1, len(screen_points) - 1):
        p_cur = screen_points[idx]
        p_nxt = screen_points[idx + 1]
        mid = QPointF(0.5 * (p_cur.x() + p_nxt.x()), 0.5 * (p_cur.y() + p_nxt.y()))
        path.quadTo(p_cur, mid)
    path.lineTo(screen_points[-1])
    return path


def paint_shape_or_textbox_parity(
    painter: QPainter,
    drw: dict[str, Any],
    rect: QRectF,
    *,
    text_font: QFont | None = None,
    scale: float = 1.0,
    bw: bool = False,
) -> None:
    """Paint any preset shape or textbox (`ellipse`, `roundrect`, `triangle`, etc.) identically."""
    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    rot = float(drw.get("rotation_deg") or 0.0)
    if abs(rot) > 1e-6:
        center = rect.center()
        painter.translate(center)
        painter.rotate(rot)
        rect = QRectF(-rect.width() / 2.0, -rect.height() / 2.0, rect.width(), rect.height())

    style = drw.get("style") or {}
    fill_rgb = style.get("fill_rgb")
    line_rgb = style.get("line_rgb")
    if line_rgb is None:
        line_rgb = style.get("stroke_rgb")
    font_rgb = style.get("font_rgb")
    raw_lw = style.get("line_width_pt")
    if raw_lw is None:
        raw_lw = style.get("stroke_width_pt")
    line_w = max(0.5, float(raw_lw or 1.25) * max(0.35, float(scale)))
    preset = str(drw.get("preset") or "rect").lower().replace("_", "")
    is_tb = drw.get("kind") == "textbox" or preset in ("textbox", "text_box")

    if fill_rgb is not None:
        painter.setBrush(_rgb_to_qcolor(int(fill_rgb), bw=bw))
    elif is_tb:
        painter.setBrush(QColor("#FFFFFF"))
    else:
        painter.setBrush(QColor("#EFEFEF" if bw else "#D9E1F2"))

    pen_col = _rgb_to_qcolor(int(line_rgb), bw=bw) if line_rgb is not None else _rgb_to_qcolor(0x2F5597, bw=bw)
    painter.setPen(QPen(pen_col, line_w))

    if preset == "ellipse":
        painter.drawEllipse(rect)
    elif preset in ("roundrect", "roundedrectangle"):
        rad = max(2.0, 8.0 * max(0.35, float(scale)))
        painter.drawRoundedRect(rect, rad, rad)
    elif preset == "line":
        painter.drawLine(rect.topLeft(), rect.bottomRight())
    elif preset == "triangle":
        painter.drawPolygon(
            QPolygonF([QPointF(rect.center().x(), rect.top()), rect.bottomRight(), rect.bottomLeft()])
        )
    elif preset == "diamond":
        painter.drawPolygon(
            QPolygonF(
                [
                    QPointF(rect.center().x(), rect.top()),
                    QPointF(rect.right(), rect.center().y()),
                    QPointF(rect.center().x(), rect.bottom()),
                    QPointF(rect.left(), rect.center().y()),
                ]
            )
        )
    elif preset in ("rightarrow", "arrowright"):
        y0 = rect.top() + rect.height() * 0.25
        y1 = rect.bottom() - rect.height() * 0.25
        x_head = rect.left() + rect.width() * 0.65
        painter.drawPolygon(
            QPolygonF(
                [
                    QPointF(rect.left(), y0),
                    QPointF(x_head, y0),
                    QPointF(x_head, rect.top()),
                    QPointF(rect.right(), rect.center().y()),
                    QPointF(x_head, rect.bottom()),
                    QPointF(x_head, y1),
                    QPointF(rect.left(), y1),
                ]
            )
        )
    elif preset in ("leftarrow", "arrowleft"):
        y0 = rect.top() + rect.height() * 0.25
        y1 = rect.bottom() - rect.height() * 0.25
        x_head = rect.left() + rect.width() * 0.35
        painter.drawPolygon(
            QPolygonF(
                [
                    QPointF(rect.left(), rect.center().y()),
                    QPointF(x_head, rect.top()),
                    QPointF(x_head, y0),
                    QPointF(rect.right(), y0),
                    QPointF(rect.right(), y1),
                    QPointF(x_head, y1),
                    QPointF(x_head, rect.bottom()),
                ]
            )
        )
    elif preset in ("uparrow", "arrowup"):
        x0 = rect.left() + rect.width() * 0.28
        x1 = rect.right() - rect.width() * 0.28
        y_head = rect.top() + rect.height() * 0.38
        painter.drawPolygon(
            QPolygonF(
                [
                    QPointF(rect.center().x(), rect.top()),
                    QPointF(rect.right(), y_head),
                    QPointF(x1, y_head),
                    QPointF(x1, rect.bottom()),
                    QPointF(x0, rect.bottom()),
                    QPointF(x0, y_head),
                    QPointF(rect.left(), y_head),
                ]
            )
        )
    elif preset in ("downarrow", "arrowdown"):
        x0 = rect.left() + rect.width() * 0.28
        x1 = rect.right() - rect.width() * 0.28
        y_head = rect.top() + rect.height() * 0.62
        painter.drawPolygon(
            QPolygonF(
                [
                    QPointF(x0, rect.top()),
                    QPointF(x1, rect.top()),
                    QPointF(x1, y_head),
                    QPointF(rect.right(), y_head),
                    QPointF(rect.center().x(), rect.bottom()),
                    QPointF(rect.left(), y_head),
                    QPointF(x0, y_head),
                ]
            )
        )
    elif preset in ("pentagon", "homeplate"):
        x_tip = rect.left() + rect.width() * 0.72
        painter.drawPolygon(
            QPolygonF(
                [
                    QPointF(rect.left(), rect.top()),
                    QPointF(x_tip, rect.top()),
                    QPointF(rect.right(), rect.center().y()),
                    QPointF(x_tip, rect.bottom()),
                    QPointF(rect.left(), rect.bottom()),
                ]
            )
        )
    elif preset == "hexagon":
        dx = rect.width() * 0.22
        painter.drawPolygon(
            QPolygonF(
                [
                    QPointF(rect.left() + dx, rect.top()),
                    QPointF(rect.right() - dx, rect.top()),
                    QPointF(rect.right(), rect.center().y()),
                    QPointF(rect.right() - dx, rect.bottom()),
                    QPointF(rect.left() + dx, rect.bottom()),
                    QPointF(rect.left(), rect.center().y()),
                ]
            )
        )
    elif preset == "star5":
        cx, cy = rect.center().x(), rect.center().y()
        rx, ry = rect.width() * 0.5, rect.height() * 0.5
        pts = []
        for idx in range(10):
            ang = math.radians(-90.0 + idx * 36.0)
            factor = 1.0 if idx % 2 == 0 else 0.42
            pts.append(QPointF(cx + math.cos(ang) * rx * factor, cy + math.sin(ang) * ry * factor))
        painter.drawPolygon(QPolygonF(pts))
    elif preset in ("plus", "mathplus"):
        x0 = rect.left() + rect.width() * 0.32
        x1 = rect.right() - rect.width() * 0.32
        y0 = rect.top() + rect.height() * 0.32
        y1 = rect.bottom() - rect.height() * 0.32
        painter.drawPolygon(
            QPolygonF(
                [
                    QPointF(x0, rect.top()),
                    QPointF(x1, rect.top()),
                    QPointF(x1, y0),
                    QPointF(rect.right(), y0),
                    QPointF(rect.right(), y1),
                    QPointF(x1, y1),
                    QPointF(x1, rect.bottom()),
                    QPointF(x0, rect.bottom()),
                    QPointF(x0, y1),
                    QPointF(rect.left(), y1),
                    QPointF(rect.left(), y0),
                    QPointF(x0, y0),
                ]
            )
        )
    elif preset in ("calloutrect", "wedgerectcallout", "rectcallout", "callout"):
        body_b = rect.top() + rect.height() * 0.78
        painter.drawPolygon(
            QPolygonF(
                [
                    rect.topLeft(),
                    QPointF(rect.right(), rect.top()),
                    QPointF(rect.right(), body_b),
                    QPointF(rect.left() + rect.width() * 0.42, body_b),
                    QPointF(rect.left() + rect.width() * 0.20, rect.bottom()),
                    QPointF(rect.left() + rect.width() * 0.25, body_b),
                    QPointF(rect.left(), body_b),
                ]
            )
        )
    else:
        painter.drawRect(rect)

    txt = drw.get("text") or ""
    if txt:
        if text_font is None:
            text_font = QFont(UI_FONT_FAMILY, max(5, int(round(9.0 * max(0.4, float(scale))))))
            text_font.setBold(bool(style.get("bold", False)))
        painter.setFont(text_font)
        fg = _rgb_to_qcolor(int(font_rgb), bw=bw) if font_rgb is not None else _rgb_to_qcolor(0x1F1F1F, bw=bw)
        painter.setPen(fg)
        pad_x = max(2.0, 6.0 * max(0.35, float(scale)))
        pad_y = max(1.5, 4.0 * max(0.35, float(scale)))
        painter.drawText(
            rect.adjusted(pad_x, pad_y, -pad_x, -pad_y),
            int(
                {
                    "center": Qt.AlignmentFlag.AlignHCenter,
                    "right": Qt.AlignmentFlag.AlignRight,
                    "justify": Qt.AlignmentFlag.AlignJustify,
                }.get(str(style.get("h_align") or "left"), Qt.AlignmentFlag.AlignLeft)
                | {
                    "center": Qt.AlignmentFlag.AlignVCenter,
                    "bottom": Qt.AlignmentFlag.AlignBottom,
                }.get(str(style.get("v_align") or "top"), Qt.AlignmentFlag.AlignTop)
                | Qt.TextFlag.TextWordWrap
            ),
            str(txt),
        )
    painter.restore()


def paint_cell_image_in_rect(
    painter: QPainter,
    rect: QRectF,
    image: QImage,
    *,
    sizing: int = 0,
    custom_width: float | None = None,
    custom_height: float | None = None,
    scale: float = 1.0,
    bw: bool = False,
) -> bool:
    """Render an in-cell ``=IMAGE()`` raster image across Excel sizing modes 0..3."""
    if image.isNull() or rect.width() < 2.0 or rect.height() < 2.0:
        return False
    img_w = float(image.width())
    img_h = float(image.height())
    if img_w <= 0.0 or img_h <= 0.0:
        return False
    pad = min(1.0 * max(0.25, scale), min(rect.width(), rect.height()) * 0.25)
    inner = rect.adjusted(pad, pad, -pad, -pad)
    if inner.width() <= 0.5 or inner.height() <= 0.5:
        inner = rect
    eff_img = image_to_grayscale_bw(image) if bw else image
    mode = int(sizing)
    if mode == 1:
        factor = max(inner.width() / img_w, inner.height() / img_h)
        dw = img_w * factor
        dh = img_h * factor
        dx = inner.left() + (inner.width() - dw) * 0.5
        dy = inner.top() + (inner.height() - dh) * 0.5
    elif mode == 2:
        dw = img_w * scale
        dh = img_h * scale
        dx = inner.left()
        dy = inner.top()
    elif (
        mode == 3
        and custom_width is not None
        and custom_height is not None
        and custom_width > 0.0
        and custom_height > 0.0
    ):
        dw = float(custom_width) * scale
        dh = float(custom_height) * scale
        dx = inner.left() + (inner.width() - dw) * 0.5
        dy = inner.top() + (inner.height() - dh) * 0.5
    else:
        factor = min(inner.width() / img_w, inner.height() / img_h)
        dw = img_w * factor
        dh = img_h * factor
        dx = inner.left() + (inner.width() - dw) * 0.5
        dy = inner.top() + (inner.height() - dh) * 0.5

    painter.save()
    painter.setClipRect(inner)
    painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
    painter.drawImage(QRectF(dx, dy, dw, dh), eff_img, QRectF(0.0, 0.0, img_w, img_h))
    painter.restore()
    return True
