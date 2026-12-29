"""WYSIWYG paginated QPainter print engine and vector PDF exporter for HMS-ECELL."""

from __future__ import annotations

import math
from collections.abc import Callable
from datetime import datetime
from pathlib import Path
from typing import Any

from PySide6.QtCore import QMarginsF, QPointF, QRectF, QSizeF, Qt
from PySide6.QtGui import (
    QBrush,
    QColor,
    QFont,
    QFontMetricsF,
    QImage,
    QLinearGradient,
    QPageLayout,
    QPageSize,
    QPainter,
    QPalette,
    QPdfWriter,
    QPen,
    QPixmap,
    QPolygonF,
    QTextLayout,
)

from hms_excel.bridge import WorkbookBridge, col_to_letters
from hms_excel.i18n import tr
from hms_excel.ui.cell_render_helpers import (
    build_smooth_ink_path,
    draw_border_edge_parity,
    draw_cell_text_with_parity,
    image_to_grayscale_bw,
    paint_camera_picture_range,
    paint_cell_fill_parity,
    paint_cell_image_in_rect,
    paint_shape_or_textbox_parity,
)
from hms_excel.ui.charts.chart_renderer import DEFAULT_SERIES_PALETTE, paint_chart
from hms_excel.ui.theme import (
    DEFAULT_COL_WIDTH,
    DEFAULT_ROW_HEIGHT,
    UI_FONT_FAMILY,
)

_PT_PER_IN = 72.0
_PX_PER_IN = 96.0
_PX_TO_PT = _PT_PER_IN / _PX_PER_IN
_PT_PER_DOT = _PT_PER_IN / 600.0
# Lines of a wrapped cell are a little further apart in Excel than the font asks for.
_PAPER_LINE_FACTOR = 1.083

PAGE_MARGIN_PRESETS: tuple[tuple[str, dict[str, float]], ...] = (
    ("Normal", {"top": 0.75, "bottom": 0.75, "left": 0.70, "right": 0.70, "header": 0.30, "footer": 0.30}),
    ("Wide", {"top": 1.00, "bottom": 1.00, "left": 1.00, "right": 1.00, "header": 0.50, "footer": 0.50}),
    ("Narrow", {"top": 0.75, "bottom": 0.75, "left": 0.25, "right": 0.25, "header": 0.30, "footer": 0.30}),
)


def _bw_color(color: QColor, black_and_white: bool) -> QColor:
    if not black_and_white:
        return color
    luma = int(round(0.299 * color.red() + 0.587 * color.green() + 0.114 * color.blue()))
    return QColor(0, 0, 0) if luma < 128 else QColor(255, 255, 255)


def _rgb_color(rgb: int | None, *, bw: bool = False, default: str = "#000000") -> QColor:
    if rgb is None:
        return _bw_color(QColor(default), bw)
    val = int(rgb) & 0xFFFFFF
    return _bw_color(QColor((val >> 16) & 0xFF, (val >> 8) & 0xFF, val & 0xFF), bw)


def _effective_scale(page_info: dict[str, Any], pagination: dict[str, Any]) -> float:
    raw = float(page_info.get("effective_scale", pagination.get("effective_scale", 1.0)))
    return max(0.05, min(5.0, raw))


def _paper_size(px: float, factor: float, scale: float) -> float:
    """Points a column or row takes on paper: whole printer dots, as ``scaled_to_dots`` counts them."""
    dots = math.floor(max(1.0, px * _PX_TO_PT * float(factor)) / _PT_PER_DOT + 0.5)
    return math.floor(dots * scale + 0.5) * _PT_PER_DOT


def _print_qfont(
    painter: QPainter,
    family: str,
    point_size: float,
    *,
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
    strikeout: bool = False,
) -> QFont:
    """Create a ``QFont`` whose glyph height matches ``point_size`` in 72-DPI painter coordinates."""
    dev = painter.device()
    dev_dpi_y = float(dev.logicalDpiY() or _PT_PER_IN) if dev is not None else _PT_PER_IN
    logical_pt = max(1.0, float(point_size))
    f = QFont(family)
    f.setPointSizeF(max(0.1, logical_pt * (_PT_PER_IN / dev_dpi_y)))
    # Without this the letters are placed on whole units of the painter, which is far too coarse
    # for a printer: words get gaps and numbers no longer fit their cells.
    f.setHintingPreference(QFont.HintingPreference.PreferNoHinting)
    f.setBold(bold)
    f.setItalic(italic)
    f.setUnderline(underline)
    f.setStrikeOut(strikeout)
    return f


def _format_cell_display_for_print(raw_display: str, value_kind: str, errors_mode: str) -> str:
    if value_kind != "error":
        return raw_display
    if errors_mode == "blank":
        return ""
    if errors_mode == "dash":
        return "--"
    if errors_mode == "na":
        return "#N/A"
    return raw_display


def _fit_number_on_paper(
    painter: QPainter, font: QFont, shown: str, width: float, unfitted: Callable[[], str]
) -> str:
    """The number as it fits a printed cell: columns are not as wide on paper as on the screen."""
    device = painter.device()
    metrics = QFontMetricsF(font, device) if device is not None else QFontMetricsF(font)
    text = unfitted() if shown and not shown.strip("#") else shown
    if not text or metrics.horizontalAdvance(text) <= width + 0.5:
        return text
    return "#" * max(1, int(width / max(0.01, metrics.horizontalAdvance("#"))))


def _expand_axis_with_repeats(
    repeat_span: tuple[int, int] | None,
    body_span: tuple[int, int],
    is_hidden_fn,
) -> list[int]:
    cols_or_rows: list[int] = []
    seen: set[int] = set()
    if repeat_span is not None:
        a0, a1 = int(repeat_span[0]), int(repeat_span[1])
        b0 = int(body_span[0])
        for idx in range(a0, min(a1 + 1, b0)):
            if not is_hidden_fn(idx) and idx not in seen:
                seen.add(idx)
                cols_or_rows.append(idx)
    b0, b1 = int(body_span[0]), int(body_span[1])
    for idx in range(b0, b1 + 1):
        if not is_hidden_fn(idx) and idx not in seen:
            seen.add(idx)
            cols_or_rows.append(idx)
    return cols_or_rows


def _split_hf_run_lines(
    runs: list[dict[str, Any]],
    plain_text: str,
) -> list[list[dict[str, Any]]]:
    """Split styled header/footer runs into logical visual lines on ``\\n``."""
    if not runs:
        raw_lines = plain_text.replace("\r\n", "\n").split("\n")
        return [[{"text": ln}] if ln else [] for ln in raw_lines]

    lines: list[list[dict[str, Any]]] = [[]]
    for run in runs:
        txt = str(run.get("text", "")).replace("\r\n", "\n")
        if not txt:
            continue
        parts = txt.split("\n")
        for idx, part in enumerate(parts):
            if idx > 0:
                lines.append([])
            if part:
                lines[-1].append({**run, "text": part})
    return lines


#: Stands for the picture of a section in the text of its runs (see ``&G``)
_HF_PICTURE_MARK = "\ufffc"


def _hf_picture(bridge: WorkbookBridge, sheet: str, slot: str, bw: bool) -> tuple[QImage, float, float] | None:
    pic = bridge.get_header_footer_picture(slot, sheet=sheet)
    if pic is None:
        return None
    img = QImage.fromData(pic["bytes"])
    if img.isNull():
        return None
    return (image_to_grayscale_bw(img) if bw else img), float(pic["width_pt"]), float(pic["height_pt"])


def _draw_hf_runs(
    painter: QPainter,
    rect: QRectF,
    runs: list[dict[str, Any]],
    plain_text: str,
    align: Qt.AlignmentFlag,
    scale_factor: float,
    bw: bool,
    *,
    v_align: Qt.AlignmentFlag = Qt.AlignmentFlag.AlignVCenter,
    normal_font: tuple[str, float] = (UI_FONT_FAMILY, 11.0),
    picture: tuple[QImage, float, float] | None = None,
) -> None:
    """Draw one section of a header or footer; ``picture`` (image, width, height in pt) stands where ``&G`` is."""
    if not plain_text and not runs:
        return
    if not runs and "\n" not in plain_text and "\r" not in plain_text:
        f = _print_qfont(painter, normal_font[0], normal_font[1] * scale_factor)
        painter.setFont(f)
        painter.setPen(QColor("#000000"))
        painter.drawText(rect, int(align | v_align), plain_text)
        return

    dev = painter.device()
    logical_lines = _split_hf_run_lines(runs, plain_text)
    prepared_lines: list[tuple[float, float, list[tuple[str, QFont | None, QColor, float, float, float]]]] = []
    for line_runs in logical_lines:
        chunks: list[tuple[str, QFont | None, QColor, float, float, float]] = []
        total_w = 0.0
        line_h = max(8.0, 10.5 * scale_factor)
        for r in line_runs:
            txt = str(r.get("text", ""))
            if not txt:
                continue
            full_pt = float(r.get("font_size_pt") or normal_font[1])
            raised = 1 if r.get("superscript") else (-1 if r.get("subscript") else 0)
            default_pt = full_pt * (0.65 if raised else 1.0)
            f = _print_qfont(
                painter,
                str(r.get("font_name") or normal_font[0]),
                default_pt * scale_factor,
                bold=bool(r.get("bold", False)),
                italic=bool(r.get("italic", False)),
                underline=bool(r.get("underline", False) or r.get("double_underline", False)),
                strikeout=bool(r.get("strikethrough", False)),
            )
            col = QColor("#000000") if r.get("color_rgb") is None else _rgb_color(r["color_rgb"], bw=bw)
            fm = QFontMetricsF(f, dev) if dev is not None else QFontMetricsF(f)
            text_h = full_pt * scale_factor * 1.3
            for n, piece in enumerate(txt.split(_HF_PICTURE_MARK)):
                if n and picture is not None:
                    pic_w, pic_h = picture[1] * scale_factor, picture[2] * scale_factor
                    chunks.append(("", None, col, pic_w, pic_h, 0.0))
                    total_w += pic_w
                    line_h = max(line_h, pic_h)
                if piece:
                    w = fm.horizontalAdvance(piece)
                    line_h = max(line_h, text_h)
                    total_w += w
                    chunks.append((piece, f, col, w, text_h, raised * full_pt * scale_factor * 0.3))
        prepared_lines.append((total_w, line_h, chunks))

    if not any(ch for _w, _h, ch in prepared_lines):
        return

    total_block_h = sum(h for _w, h, _ch in prepared_lines)
    if v_align == Qt.AlignmentFlag.AlignTop:
        y = rect.top()
    elif v_align == Qt.AlignmentFlag.AlignBottom:
        y = rect.bottom() - total_block_h
    else:
        y = rect.top() + (rect.height() - total_block_h) * 0.5

    for total_w, line_h, chunks in prepared_lines:
        if chunks:
            if align == Qt.AlignmentFlag.AlignLeft:
                x = rect.left()
            elif align == Qt.AlignmentFlag.AlignRight:
                x = max(rect.left(), rect.right() - total_w)
            else:
                x = rect.center().x() - total_w / 2.0
            for txt, f, col, w, h, rise in chunks:
                if f is None:
                    assert picture is not None
                    painter.drawImage(QRectF(x, y + line_h - h, w, h), picture[0])
                    x += w
                    continue
                painter.setFont(f)
                painter.setPen(col)
                seg = QRectF(x, y + line_h - h - rise, max(w + 2.0, 4.0), h)
                painter.drawText(seg, int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter), txt)
                x += w
        y += line_h


def _paint_border_edge(painter: QPainter, x1: float, y1: float, x2: float, y2: float, edge: dict[str, Any], bw: bool, *, is_diagonal: bool = False, scale: float = 0.75) -> None:
    draw_border_edge_parity(
        painter,
        QPointF(x1, y1),
        QPointF(x2, y2),
        edge,
        scale,
        bw=bw,
        is_diagonal=is_diagonal,
        weight_scale_floor=0.5,
    )


def _paint_print_data_bar(painter: QPainter, cell_rect: QRectF, dbar: dict[str, Any], bw: bool) -> None:
    ratio = max(0.0, min(1.0, float(dbar.get("ratio", 0.0))))
    axis_ratio = max(0.0, min(1.0, float(dbar.get("axis_ratio", 0.0))))
    is_neg = bool(dbar.get("is_negative", False))
    base_color = _rgb_color(int(dbar.get("color_rgb", 0x638EC6)), bw=bw, default="#638EC6")
    inner = cell_rect.adjusted(1.5, 1.5, -1.5, -1.5)
    if inner.width() <= 1.5 or inner.height() <= 1.5:
        return
    axis_x = inner.left() + axis_ratio * inner.width()
    if is_neg:
        bar_w = ratio * axis_ratio * inner.width()
        bar_rect = QRectF(axis_x - bar_w, inner.top(), bar_w, inner.height())
    else:
        bar_w = ratio * (1.0 - axis_ratio) * inner.width()
        bar_rect = QRectF(axis_x, inner.top(), bar_w, inner.height())
    painter.save()
    if bar_rect.width() >= 0.8:
        if dbar.get("gradient", True) and not bw:
            grad = QLinearGradient(bar_rect.topLeft(), bar_rect.topRight())
            light = QColor(base_color)
            # Mixed with the white of the paper: printers and PDF drop the opacity of gradients.
            light = QColor(*(int(c + (255 - c) * 0.88) for c in light.getRgb()[:3]))
            if is_neg:
                grad.setColorAt(0.0, light)
                grad.setColorAt(1.0, base_color)
            else:
                grad.setColorAt(0.0, base_color)
                grad.setColorAt(1.0, light)
            painter.fillRect(bar_rect, QBrush(grad))
        else:
            painter.fillRect(bar_rect, QColor("#A0A0A0") if bw else base_color)
        b_rgb = dbar.get("border_color_rgb")
        if b_rgb is not None:
            painter.setPen(QPen(_rgb_color(int(b_rgb), bw=bw), 0.75))
            painter.drawRect(bar_rect)
    if 0.0 < axis_ratio < 1.0:
        painter.setPen(QPen(QColor("#333333"), 0.75, Qt.PenStyle.DotLine))
        painter.drawLine(QPointF(axis_x, inner.top()), QPointF(axis_x, inner.bottom()))
    painter.restore()


def _paint_print_icon_set(painter: QPainter, rect: QRectF, ic: dict[str, Any], bw: bool) -> None:
    idx = int(ic.get("icon_index", 0))
    name = str(ic.get("icon_set", "3Arrows")).lower()
    palette = (
        [QColor("#222222"), QColor("#666666"), QColor("#AAAAAA")]
        if bw
        else [QColor("#C42B1C"), QColor("#E2A514"), QColor("#107C10")]
    )
    color = palette[min(len(palette) - 1, idx if idx < 3 else 2)]
    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setBrush(color)
    painter.setPen(QPen(color.darker(120), 0.7))
    cx, cy = rect.center().x(), rect.center().y()
    r = min(rect.width(), rect.height()) * 0.42
    if "traffic" in name or "signs" in name or "symbols" in name:
        painter.drawEllipse(QPointF(cx, cy), r, r)
    elif idx >= 2:
        painter.drawPolygon(
            QPolygonF([QPointF(cx, cy - r), QPointF(cx + r, cy + r * 0.7), QPointF(cx - r, cy + r * 0.7)])
        )
    elif idx == 1:
        painter.drawPolygon(
            QPolygonF([QPointF(cx + r, cy), QPointF(cx - r * 0.7, cy - r), QPointF(cx - r * 0.7, cy + r)])
        )
    else:
        painter.drawPolygon(
            QPolygonF([QPointF(cx, cy + r), QPointF(cx + r, cy - r * 0.7), QPointF(cx - r, cy - r * 0.7)])
        )
    painter.restore()


def _paint_sparkline_in_rect(painter: QPainter, rect: QRectF, vis: dict[str, Any], bw: bool) -> None:
    pts = vis.get("points") or []
    if not pts or rect.width() < 6.0 or rect.height() < 6.0:
        return
    inner = rect.adjusted(2.0, 2.0, -2.0, -2.0)
    raw_nums = [pt.get("value") for pt in pts if pt.get("value") is not None]
    y_min = float(vis.get("y_min", min(raw_nums) if raw_nums else 0.0))
    y_max = float(vis.get("y_max", max(raw_nums) if raw_nums else 1.0))
    if y_max <= y_min:
        y_max = y_min + 1.0
    yspan = max(y_max - y_min, 1e-9)

    colors = vis.get("colors") or {}
    col_main = _rgb_color(colors.get("series_rgb", 0x376092), bw=bw, default="#376092")
    stype = str(vis.get("spark_type", "line"))
    rtl = bool(vis.get("right_to_left", False))
    blanks = str(vis.get("display_blanks_as", "zero"))

    def map_y(v: float) -> float:
        frac = max(0.0, min(1.0, (v - y_min) / yspan))
        return inner.bottom() - frac * inner.height()

    def point_color(pt: dict[str, Any]) -> QColor:
        if vis.get("show_high") and pt.get("is_high"):
            return _rgb_color(colors.get("high_rgb", 0x00B050), bw=bw, default="#00B050")
        if vis.get("show_low") and pt.get("is_low"):
            return _rgb_color(colors.get("low_rgb", 0xD00000), bw=bw, default="#D00000")
        if vis.get("show_negative") and pt.get("is_negative"):
            return _rgb_color(colors.get("negative_rgb", 0xC00000), bw=bw, default="#C00000")
        if vis.get("show_first") and pt.get("is_first"):
            return _rgb_color(colors.get("first_rgb", 0xD00000), bw=bw, default="#D00000")
        if vis.get("show_last") and pt.get("is_last"):
            return _rgb_color(colors.get("last_rgb", 0xD00000), bw=bw, default="#D00000")
        return col_main

    painter.save()
    painter.setClipRect(inner)

    if vis.get("display_x_axis") and y_min <= 0.0 <= y_max:
        zy = map_y(0.0)
        painter.setPen(QPen(_rgb_color(colors.get("axis_rgb", 0x000000), bw=bw, default="#000000"), 0.75))
        painter.drawLine(QPointF(inner.left(), zy), QPointF(inner.right(), zy))

    n = len(pts)
    date_xs = [p.get("date_x") for p in pts]
    use_dates = bool(vis.get("date_axis")) and sum(x is not None for x in date_xs) >= 2
    if use_dates:
        valid_d = [float(x) for x in date_xs if x is not None]
        d0, d1 = min(valid_d), max(valid_d)
        dspan = max(d1 - d0, 1e-9)

        def map_x(idx: int) -> float:
            dx = date_xs[idx]
            f = (float(dx) - d0) / dspan if dx is not None else (idx / max(n - 1, 1))
            if rtl:
                f = 1.0 - f
            return inner.left() + f * inner.width()
    else:
        def map_x(idx: int) -> float:
            slot = (n - 1 - idx) if rtl else idx
            return inner.left() + ((slot + 0.5) / max(n, 1)) * inner.width()

    if stype in ("column", "stacked", "win_loss"):
        bar_w = max(1.5, inner.width() / max(n, 1) * 0.72)
        y_zero = map_y(max(y_min, min(y_max, 0.0)))
        painter.setPen(Qt.PenStyle.NoPen)
        for idx, pt in enumerate(pts):
            raw_v = pt.get("value")
            if raw_v is None:
                if blanks == "zero":
                    v = 0.0
                else:
                    continue
            else:
                v = float(raw_v)
            cx = map_x(idx)
            bx = cx - bar_w * 0.5
            painter.setBrush(point_color(pt))
            if stype in ("stacked", "win_loss"):
                h = inner.height() * 0.42
                by = inner.center().y() - h if v >= 0.0 else inner.center().y()
                painter.drawRect(QRectF(bx, by, bar_w, h))
            else:
                vy = map_y(v)
                top = min(vy, y_zero)
                h = max(1.0, abs(y_zero - vy))
                painter.drawRect(QRectF(bx, top, bar_w, h))
    else:
        lw = max(0.75, float(vis.get("line_weight", 1.0)))
        painter.setPen(QPen(col_main, lw))
        prev_pt: QPointF | None = None
        coords: list[tuple[QPointF, dict[str, Any]]] = []
        for idx, pt in enumerate(pts):
            raw_v = pt.get("value")
            if raw_v is None:
                if blanks == "zero":
                    v = 0.0
                else:
                    if blanks == "gap":
                        prev_pt = None
                    continue
            else:
                v = float(raw_v)
            cur = QPointF(map_x(idx), map_y(v))
            if prev_pt is not None:
                painter.drawLine(prev_pt, cur)
            prev_pt = cur
            coords.append((cur, pt))
        show_markers = bool(vis.get("show_markers", False))
        for cur, pt in coords:
            special = (
                (vis.get("show_high") and pt.get("is_high"))
                or (vis.get("show_low") and pt.get("is_low"))
                or (vis.get("show_negative") and pt.get("is_negative"))
                or (vis.get("show_first") and pt.get("is_first"))
                or (vis.get("show_last") and pt.get("is_last"))
            )
            if show_markers or special:
                mc = point_color(pt) if special else _rgb_color(colors.get("markers_rgb", colors.get("series_rgb", 0x376092)), bw=bw, default="#376092")
                painter.setPen(Qt.PenStyle.NoPen)
                painter.setBrush(mc)
                painter.drawEllipse(cur, 1.8, 1.8)

    painter.restore()


def render_print_page_to_painter(
    painter: QPainter,
    target_rect_pt: QRectF,
    bridge: WorkbookBridge,
    sheet: str,
    page_info: dict[str, Any],
    pagination: dict[str, Any],
    *,
    now_tuple: tuple[int, int, int, int, int, int] | None = None,
    page_sequence: int | None = None,
) -> None:
    """Render one paginated worksheet page in points inside ``target_rect_pt``."""
    ps = bridge.get_page_setup(sheet)
    w_in = float(ps.get("paper_width_in", 8.5))
    h_in = float(ps.get("paper_height_in", 11.0))
    page_w_pt = max(72.0, w_in * _PT_PER_IN)
    page_h_pt = max(72.0, h_in * _PT_PER_IN)

    painter.save()
    painter.translate(target_rect_pt.topLeft())
    sx = target_rect_pt.width() / page_w_pt
    sy = target_rect_pt.height() / page_h_pt
    fit_s = min(sx, sy)
    off_x = (target_rect_pt.width() - page_w_pt * fit_s) * 0.5
    off_y = (target_rect_pt.height() - page_h_pt * fit_s) * 0.5
    painter.translate(off_x, off_y)
    painter.scale(fit_s, fit_s)

    painter.fillRect(QRectF(0.0, 0.0, page_w_pt, page_h_pt), Qt.GlobalColor.white)

    margins = ps.get("margins", {})
    m_left = float(margins.get("left", 0.7)) * _PT_PER_IN
    m_right = float(margins.get("right", 0.7)) * _PT_PER_IN
    m_top = float(margins.get("top", 0.75)) * _PT_PER_IN
    m_bottom = float(margins.get("bottom", 0.75)) * _PT_PER_IN
    m_header = float(margins.get("header", 0.3)) * _PT_PER_IN
    m_footer = float(margins.get("footer", 0.3)) * _PT_PER_IN

    options = ps.get("options", {})
    print_gridlines = bool(options.get("gridlines", False))
    print_headings = bool(options.get("headings", False))
    center_h = bool(options.get("horizontal_centered", False))
    center_v = bool(options.get("vertical_centered", False))
    bw = bool(ps.get("black_and_white", False))
    draft = bool(ps.get("draft", False))
    errors_mode = str(ps.get("print_errors", "displayed"))
    hf_spec = ps.get("header_footer", {})

    page_num = int(page_info.get("page_number", 1))
    eff_seq = int(page_sequence) if page_sequence is not None else int(page_info.get("page_sequence", page_num))
    total_pages = max(1, int(pagination.get("total_pages", 1)))
    if now_tuple is None:
        dt = datetime.now()
        now_tuple = (dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second)

    hf_scale = (
        _effective_scale(page_info, pagination)
        if hf_spec.get("scale_with_doc", True)
        else 1.0
    )
    hf_data = bridge.format_header_footer(
        page_num, total_pages, now=now_tuple, page_sequence=eff_seq, sheet=sheet
    )
    hf_left = m_left if hf_spec.get("align_with_margins", True) else 18.0
    hf_right = m_right if hf_spec.get("align_with_margins", True) else 18.0
    hf_width = max(36.0, page_w_pt - hf_left - hf_right)

    # Excel hangs the header from its margin and stands the footer on its margin.
    hdr_rect = QRectF(hf_left, m_header, hf_width, max(14.0, m_top - m_header))
    ftr_bottom = page_h_pt - m_footer
    ftr_top = min(page_h_pt - m_bottom, ftr_bottom - 14.0)
    ftr_rect = QRectF(hf_left, ftr_top, hf_width, ftr_bottom - ftr_top)

    h_sec = hf_data.get("header", {})
    f_sec = hf_data.get("footer", {})
    normal_font = bridge.normal_font(sheet)
    for band, rect, sections, v_align in (
        ("H", hdr_rect, h_sec, Qt.AlignmentFlag.AlignTop),
        ("F", ftr_rect, f_sec, Qt.AlignmentFlag.AlignBottom),
    ):
        for side, align in (
            ("left", Qt.AlignmentFlag.AlignLeft),
            ("center", Qt.AlignmentFlag.AlignHCenter),
            ("right", Qt.AlignmentFlag.AlignRight),
        ):
            runs = sections.get(f"{side}_runs", [])
            marked = any(_HF_PICTURE_MARK in str(r.get("text", "")) for r in runs)
            _draw_hf_runs(
                painter,
                rect,
                runs,
                sections.get(side, ""),
                align,
                hf_scale,
                bw,
                v_align=v_align,
                normal_font=normal_font,
                picture=_hf_picture(bridge, sheet, side[0].upper() + band, bw) if marked and not draft else None,
            )

    body_clip = QRectF(
        m_left,
        m_top,
        max(18.0, page_w_pt - m_left - m_right),
        max(18.0, page_h_pt - m_top - m_bottom),
    )

    row_span = tuple(page_info.get("row_range", (0, 0)))
    col_span = tuple(page_info.get("col_range", (0, 0)))
    repeat_rows = page_info.get("repeat_rows")
    repeat_cols = page_info.get("repeat_cols")

    rows = _expand_axis_with_repeats(
        tuple(repeat_rows) if repeat_rows else None,
        (row_span[0], row_span[1]),
        lambda r: bridge.is_row_hidden(r, sheet=sheet),
    )
    cols = _expand_axis_with_repeats(
        tuple(repeat_cols) if repeat_cols else None,
        (col_span[0], col_span[1]),
        lambda c: bridge.is_col_hidden(c, sheet=sheet),
    )
    if not rows or not cols:
        painter.restore()
        return

    scale = _effective_scale(page_info, pagination)
    # Cells have other proportions on paper than on the screen (see ``paper_cell_factors``).
    px_x = _PX_TO_PT * float(pagination.get("col_factor", 1.0)) * scale
    px_y = _PX_TO_PT * float(pagination.get("row_factor", 1.0)) * scale
    heading_w, heading_h = pagination.get("heading_size_pt", (0.0, 0.0))
    rh_header_pt = heading_w * scale if print_headings else 0.0
    ch_header_pt = heading_h * scale if print_headings else 0.0
    rtl = bool(bridge.get_window_view(sheet=sheet).get("right_to_left", False))

    row_layout: list[tuple[int, float, float]] = []
    cur_y = ch_header_pt
    for r in rows:
        h_pt = _paper_size(bridge.get_row_height(r, sheet=sheet), pagination.get("row_factor", 1.0), scale)
        row_layout.append((r, cur_y, h_pt))
        cur_y += h_pt

    col_widths = [_paper_size(bridge.get_col_width(c, sheet=sheet), pagination.get("col_factor", 1.0), scale) for c in cols]
    cols_total_w = sum(col_widths)
    total_w = cols_total_w + rh_header_pt
    col_layout: list[tuple[int, float, float]] = []
    if rtl:
        cur_x_rtl = cols_total_w
        for c, w_pt in zip(cols, col_widths):
            cur_x_rtl -= w_pt
            col_layout.append((c, cur_x_rtl, w_pt))
        cur_x = total_w
    else:
        cur_x = rh_header_pt
        for c, w_pt in zip(cols, col_widths):
            col_layout.append((c, cur_x, w_pt))
            cur_x += w_pt

    spare_x = max(0.0, body_clip.width() - cur_x)
    # Sheets written from right to left start at the right margin.
    origin_x = body_clip.left() + (spare_x * 0.5 if center_h else spare_x if rtl else 0.0)
    origin_y = body_clip.top() + (max(0.0, (body_clip.height() - cur_y) * 0.5) if center_v else 0.0)

    row_map = {r: (origin_y + y, h) for r, y, h in row_layout}
    col_map = {c: (origin_x + x, w) for c, x, w in col_layout}

    r_min, r_max = min(rows), max(rows)
    c_min, c_max = min(cols), max(cols)
    styled_entries = bridge.iter_shown_cells(r_min, c_min, r_max, c_max, sheet=sheet)
    styled_map = {
        (int(r), int(c)): (disp, num_v, int(sid), crgb, vkind)
        for r, c, disp, num_v, sid, crgb, vkind in styled_entries
    }
    row_styles_map = dict(bridge.iter_row_styles(r_min, r_max, sheet=sheet))
    col_styles_map = dict(bridge.iter_col_styles(c_min, c_max, sheet=sheet))
    default_overrides = set(bridge.iter_default_style_overrides(r_min, c_min, r_max, c_max, sheet=sheet))
    vis_row_keys = set(row_map.keys())
    vis_col_keys = set(col_map.keys())
    merges = [
        (mr0, mc0, mr1, mc1)
        for mr0, mc0, mr1, mc1 in bridge.merged_ranges(sheet=sheet)
        if any(mr0 <= r <= mr1 for r in vis_row_keys) and any(mc0 <= c <= mc1 for c in vis_col_keys)
    ]
    merged_slaves: set[tuple[int, int]] = set()
    merged_cells: set[tuple[int, int]] = set()
    merge_by_anchor: dict[tuple[int, int], tuple[int, int, int, int]] = {}
    for mr0, mc0, mr1, mc1 in merges:
        merge_by_anchor[(mr0, mc0)] = (mr0, mc0, mr1, mc1)
        for mr in vis_row_keys:
            if not (mr0 <= mr <= mr1):
                continue
            for mc in vis_col_keys:
                if mc0 <= mc <= mc1:
                    merged_cells.add((mr, mc))
                    if (mr, mc) != (mr0, mc0):
                        merged_slaves.add((mr, mc))

    default_sid, _, _ = bridge.get_axis_styles(sheet=sheet)
    style_cache: dict[int, dict[str, Any]] = {}

    def get_style(sid: int) -> dict[str, Any]:
        if sid not in style_cache:
            style_cache[sid] = bridge.get_style_by_id(sid)
        return style_cache[sid]

    def eff_sid(r: int, c: int) -> int:
        ent = styled_map.get((r, c))
        if ent is not None:
            return ent[2]
        if (r, c) in default_overrides:
            return 0
        rs = row_styles_map.get(r)
        if rs is not None:
            return rs
        cs = col_styles_map.get(c)
        if cs is not None:
            return cs
        return default_sid

    painter.save()
    painter.setClipRect(body_clip)

    rich_runs = bridge.rich_text_runs(r_min, c_min, r_max, c_max, sheet=sheet)

    # Headings background & labels
    if print_headings:
        hdr_bg = QColor("#FFFFFF")
        hdr_bd = hdr_fg = QColor("#000000")
        hdr_pen = QPen(hdr_bd, 0.96)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.setFont(_print_qfont(painter, normal_font[0], normal_font[1] * scale))
        for c, cx, cw in col_layout:
            rect = QRectF(origin_x + cx, origin_y, cw, ch_header_pt)
            painter.fillRect(rect, hdr_bg)
            painter.setPen(hdr_pen)
            painter.drawRect(rect)
            painter.setPen(hdr_fg)
            painter.drawText(rect, int(Qt.AlignmentFlag.AlignCenter), col_to_letters(c))
        row_hdr_left = origin_x + cols_total_w if rtl else origin_x
        for r, ry, rh in row_layout:
            rect = QRectF(row_hdr_left, origin_y + ry, rh_header_pt, rh)
            painter.fillRect(rect, hdr_bg)
            painter.setPen(hdr_pen)
            painter.drawRect(rect)
            painter.setPen(hdr_fg)
            painter.drawText(rect, int(Qt.AlignmentFlag.AlignCenter), str(r + 1))
        corner = QRectF(row_hdr_left, origin_y, rh_header_pt, ch_header_pt)
        painter.fillRect(corner, hdr_bg)
        painter.setPen(hdr_pen)
        painter.drawRect(corner)

    # Gridlines
    if print_gridlines:
        painter.setPen(QPen(QColor("#000000"), 0.12))
        gx0 = origin_x if rtl else origin_x + rh_header_pt
        gy0 = origin_y + ch_header_pt
        gx1 = origin_x + cols_total_w if rtl else origin_x + cur_x
        gy1 = origin_y + cur_y
        for _r, ry, rh in row_layout:
            painter.drawLine(QPointF(gx0, origin_y + ry), QPointF(gx1, origin_y + ry))
            painter.drawLine(QPointF(gx0, origin_y + ry + rh), QPointF(gx1, origin_y + ry + rh))
        for _c, cx, cw in col_layout:
            painter.drawLine(QPointF(origin_x + cx, gy0), QPointF(origin_x + cx, gy1))
            painter.drawLine(QPointF(origin_x + cx + cw, gy0), QPointF(origin_x + cx + cw, gy1))

    # Cell fills + Table style fills + CF fills (skip draft graphics-heavy background fills only if needed, keep clean)
    cf_map = {} if draft else bridge.evaluate_cf_viewport(r_min, c_min, r_max, c_max, sheet=sheet)
    cell_images = (
        {}
        if draft
        else bridge.evaluate_cell_images_viewport(r_min, c_min, r_max, c_max, sheet=sheet)
    )
    rendered_image_cells: set[tuple[int, int]] = set()
    table_visuals: dict[tuple[int, int], dict[str, Any]] = {}
    vis_tables = (
        [
            t
            for t in bridge.list_tables(sheet=sheet)
            if not (t["range"][2] < r_min or t["range"][0] > r_max or t["range"][3] < c_min or t["range"][1] > c_max)
        ]
        if not draft
        else []
    )
    if vis_tables:
        for r, _, _ in row_layout:
            for c, _, _ in col_layout:
                for t in vis_tables:
                    tr0, tc0, tr1, tc1 = t["range"]
                    if tr0 <= r <= tr1 and tc0 <= c <= tc1:
                        tv = bridge.get_table_cell_visual(r, c, sheet=sheet)
                        if tv is not None:
                            table_visuals[(r, c)] = tv
                        break

    def _resolved_cell_rect(r: int, c: int, base_rect: QRectF) -> QRectF:
        merge_span = merge_by_anchor.get((r, c))
        if merge_span is not None:
            mr0, mc0, mr1, mc1 = merge_span
            xs = [vx for mc, (vx, _vw) in col_map.items() if mc0 <= mc <= mc1]
            xe = [vx + vw for mc, (vx, vw) in col_map.items() if mc0 <= mc <= mc1]
            ys = [vy for mr, (vy, _vh) in row_map.items() if mr0 <= mr <= mr1]
            ye = [vy + vh for mr, (vy, vh) in row_map.items() if mr0 <= mr <= mr1]
            if xs and xe and ys and ye:
                return QRectF(min(xs), min(ys), max(xe) - min(xs), max(ye) - min(ys))
        return base_rect

    for r, ry, h in row_layout:
        for c, cx, w in col_layout:
            if (r, c) in merged_slaves:
                continue
            cell_rect = _resolved_cell_rect(r, c, QRectF(origin_x + cx, origin_y + ry, w, h))
            sid = eff_sid(r, c)
            st = get_style(sid)
            if not draft:
                fill = st.get("fill", {})
                has_explicit_fill = paint_cell_fill_parity(painter, cell_rect, fill, bw=bw)
                if not has_explicit_fill:
                    tv = table_visuals.get((r, c))
                    if tv is not None and tv.get("fill_rgb") is not None:
                        painter.fillRect(cell_rect, _rgb_color(tv.get("fill_rgb"), bw=bw))
                cf = cf_map.get((r, c))
                if cf is not None:
                    cs_rgb = cf.get("color_scale_rgb")
                    if cs_rgb is not None:
                        painter.fillRect(cell_rect, _rgb_color(cs_rgb, bw=bw))
                    dxf_fg = cf.get("fill_fg_rgb")
                    if dxf_fg is not None:
                        painter.fillRect(cell_rect, _rgb_color(dxf_fg, bw=bw))
                    dbar = cf.get("data_bar")
                    if dbar is not None:
                        _paint_print_data_bar(painter, cell_rect, dbar, bw)

    # Sparklines
    sparks: dict[tuple[int, int], Any] = {}
    if not draft:
        sparks = bridge.evaluate_sparkline_viewport(r_min, c_min, r_max, c_max, sheet=sheet)
        for (sr, sc), vis in sparks.items():
            if sr in row_map and sc in col_map and (sr, sc) not in merged_slaves:
                ry, rh = row_map[sr]
                cx, cw = col_map[sc]
                _paint_sparkline_in_rect(painter, QRectF(cx, ry, cw, rh), vis, bw)

    # Cell text & borders
    for r, ry, h in row_layout:
        for c_pos, (c, cx, w) in enumerate(col_layout):
            if (r, c) in merged_slaves:
                continue
            cell_rect = _resolved_cell_rect(r, c, QRectF(origin_x + cx, origin_y + ry, w, h))
            span_rows = (r, r)
            end_col = c
            merge_span = merge_by_anchor.get((r, c))
            if merge_span is not None:
                mr0, _mc0, mr1, mc1 = merge_span
                span_rows = (max(r_min, mr0), min(r_max, mr1))
                end_col = mc1

            sid = eff_sid(r, c)
            st = get_style(sid)
            cf_vis = cf_map.get((r, c))
            tv = table_visuals.get((r, c))
            ent = styled_map.get((r, c))
            if ent is not None:
                disp_raw, _num_v, _sid, crgb, vkind = ent
                disp = _format_cell_display_for_print(str(disp_raw), str(vkind), errors_mode)
                draw_text = bool(disp)
                text_area_rect = cell_rect
                eff_font_spec = dict(st.get("font", {}))
                eff_color_rgb = crgb if crgb is not None else eff_font_spec.get("color_rgb")
                if draw_text and cf_vis is not None:
                    if cf_vis.get("show_value") is False:
                        draw_text = False
                    if cf_vis.get("font_color_rgb") is not None:
                        eff_color_rgb = int(cf_vis["font_color_rgb"])
                    for key_dst, key_src in (
                        ("bold", "font_bold"),
                        ("italic", "font_italic"),
                        ("underline", "font_underline"),
                        ("strikethrough", "font_strikethrough"),
                    ):
                        if cf_vis.get(key_src) is not None:
                            eff_font_spec[key_dst] = cf_vis[key_src]
                    ic = cf_vis.get("icon_set")
                    if ic is not None and not draft:
                        ic_size = min(12.0 * scale, max(6.0, cell_rect.height() - 3.0))
                        _paint_print_icon_set(
                            painter,
                            QRectF(
                                cell_rect.left() + 1.5,
                                cell_rect.top() + (cell_rect.height() - ic_size) * 0.5,
                                ic_size,
                                ic_size,
                            ),
                            ic,
                            bw,
                        )
                        text_area_rect = QRectF(
                            cell_rect.left() + ic_size + 2.0,
                            cell_rect.top(),
                            max(1.0, cell_rect.width() - ic_size - 2.0),
                            cell_rect.height(),
                        )
                img_vis = cell_images.get((r, c)) if not draft else None
                if img_vis is not None and img_vis.get("bytes"):
                    qimg = QImage.fromData(img_vis["bytes"])
                    if not qimg.isNull() and paint_cell_image_in_rect(
                        painter,
                        cell_rect,
                        qimg,
                        sizing=int(img_vis.get("sizing", 0)),
                        custom_width=img_vis.get("width"),
                        custom_height=img_vis.get("height"),
                        scale=_PX_TO_PT * scale,
                        bw=bw,
                    ):
                        rendered_image_cells.add((r, c))
                        draw_text = False
                if draw_text and tv is not None:
                    if eff_color_rgb is None and tv.get("font_color_rgb") is not None:
                        eff_color_rgb = int(tv["font_color_rgb"])
                    if tv.get("bold") and (cf_vis is None or cf_vis.get("font_bold") is None) and not eff_font_spec.get("bold"):
                        eff_font_spec["bold"] = True
                if draw_text:
                    f = _print_qfont(
                        painter,
                        str(eff_font_spec.get("name") or UI_FONT_FAMILY),
                        float(eff_font_spec.get("size") or 11.0) * scale,
                        bold=bool(eff_font_spec.get("bold", False)),
                        italic=bool(eff_font_spec.get("italic", False)),
                        underline=str(eff_font_spec.get("underline", "none")) == "single",
                        strikeout=bool(eff_font_spec.get("strikethrough", False)),
                    )
                    align = st.get("alignment", {})
                    shrink = bool(align.get("shrink_to_fit", False))
                    ha = str(align.get("horizontal", "general"))
                    rot = int(align.get("text_rotation", 0) or 0)
                    wrap_text = bool(align.get("wrap_text", False))
                    clip_rect = cell_rect
                    draw_rect = text_area_rect
                    if (not rtl) and rot == 0 and not wrap_text and not shrink and "\n" not in disp and (ha == "left" or (ha == "general" and vkind not in ("number", "bool", "error"))):
                        ext_right = cell_rect.right()
                        for nc, _nx, _nw in col_layout[c_pos + 1 :]:
                            if nc <= end_col:
                                continue
                            blocked = False
                            for mr in range(span_rows[0], span_rows[1] + 1):
                                if mr not in row_map:
                                    continue
                                if (mr, nc) in merged_cells or (mr, nc) in sparks or (mr, nc) in rendered_image_cells:
                                    blocked = True
                                    break
                                nent = styled_map.get((mr, nc))
                                if nent is not None and str(nent[0]):
                                    blocked = True
                                    break
                            if blocked:
                                break
                            nx_abs, nw_abs = col_map[nc]
                            ext_right = max(ext_right, nx_abs + nw_abs)
                        if ext_right > cell_rect.right():
                            clip_rect = QRectF(cell_rect.left(), cell_rect.top(), ext_right - cell_rect.left(), cell_rect.height())
                            draw_rect = QRectF(text_area_rect.left(), text_area_rect.top(), ext_right - text_area_rect.left(), text_area_rect.height())
                    pad_x = 2.0 * scale
                    pad_y = 0.4 * scale
                    if vkind == "number" and rot == 0 and not shrink:
                        disp = _fit_number_on_paper(
                            painter,
                            f,
                            disp,
                            text_area_rect.width() - pad_x,
                            lambda r=r, c=c: bridge.cell_text_unfitted(r, c, sheet=sheet),
                        )
                    eff_st = {**st, "font": eff_font_spec}
                    draw_cell_text_with_parity(
                        painter,
                        draw_rect,
                        clip_rect,
                        disp,
                        eff_st,
                        0 if eff_color_rgb is None else eff_color_rgb,
                        str(vkind),
                        f,
                        scale,
                        bw=bw,
                        pad_x=pad_x,
                        pad_y=pad_y,
                        allow_clip_overflow=True,
                        runs=rich_runs.get((r, c)),
                        line_factor=_PAPER_LINE_FACTOR,
                    )

            borders = st.get("borders", {})
            _paint_border_edge(painter, cell_rect.left(), cell_rect.top(), cell_rect.left(), cell_rect.bottom(), borders.get("left", {}), bw, scale=scale)
            _paint_border_edge(painter, cell_rect.right(), cell_rect.top(), cell_rect.right(), cell_rect.bottom(), borders.get("right", {}), bw, scale=scale)
            _paint_border_edge(painter, cell_rect.left(), cell_rect.top(), cell_rect.right(), cell_rect.top(), borders.get("top", {}), bw, scale=scale)
            _paint_border_edge(painter, cell_rect.left(), cell_rect.bottom(), cell_rect.right(), cell_rect.bottom(), borders.get("bottom", {}), bw, scale=scale)
            _paint_border_edge(painter, cell_rect.left(), cell_rect.top(), cell_rect.right(), cell_rect.bottom(), borders.get("diagonal_down", {}), bw, is_diagonal=True, scale=scale)
            _paint_border_edge(painter, cell_rect.left(), cell_rect.bottom(), cell_rect.right(), cell_rect.top(), borders.get("diagonal_up", {}), bw, is_diagonal=True, scale=scale)
            if cf_vis is not None and cf_vis.get("borders") is not None:
                cb = cf_vis["borders"]
                for side_name, coords, is_diag in (
                    ("left", (cell_rect.left(), cell_rect.top(), cell_rect.left(), cell_rect.bottom()), False),
                    ("right", (cell_rect.right(), cell_rect.top(), cell_rect.right(), cell_rect.bottom()), False),
                    ("top", (cell_rect.left(), cell_rect.top(), cell_rect.right(), cell_rect.top()), False),
                    ("bottom", (cell_rect.left(), cell_rect.bottom(), cell_rect.right(), cell_rect.bottom()), False),
                    ("diagonal_down", (cell_rect.left(), cell_rect.top(), cell_rect.right(), cell_rect.bottom()), True),
                    ("diagonal_up", (cell_rect.left(), cell_rect.bottom(), cell_rect.right(), cell_rect.top()), True),
                ):
                    edge = cb.get(side_name)
                    if edge:
                        _paint_border_edge(painter, *coords, edge, bw, is_diagonal=is_diag, scale=scale)
            if tv is not None:
                if tv.get("border_top_rgb") is not None:
                    painter.setPen(QPen(_rgb_color(int(tv["border_top_rgb"]), bw=bw), 0.75))
                    painter.drawLine(QPointF(cell_rect.left(), cell_rect.top()), QPointF(cell_rect.right(), cell_rect.top()))
                if tv.get("border_bottom_double"):
                    b_col = _rgb_color(int(tv.get("border_bottom_rgb") or 0x1F1F1F), bw=bw)
                    painter.setPen(QPen(b_col, 0.7))
                    painter.drawLine(QPointF(cell_rect.left(), cell_rect.bottom() - 1.8), QPointF(cell_rect.right(), cell_rect.bottom() - 1.8))
                    painter.drawLine(QPointF(cell_rect.left(), cell_rect.bottom()), QPointF(cell_rect.right(), cell_rect.bottom()))
                elif tv.get("border_bottom_rgb") is not None:
                    painter.setPen(QPen(_rgb_color(int(tv["border_bottom_rgb"]), bw=bw), 0.75))
                    painter.drawLine(QPointF(cell_rect.left(), cell_rect.bottom()), QPointF(cell_rect.right(), cell_rect.bottom()))

    # Floating objects (charts/pictures/shapes) anchored to the body start cell below repeat headers
    body_row_start = next((r for r, _y, _h in row_layout if row_span[0] <= r <= row_span[1]), row_layout[0][0])
    body_col_start = next((c for c, _x, _w in col_layout if col_span[0] <= c <= col_span[1]), col_layout[0][0])
    body_cols_present = [col_map[c] for c, _x, _w in col_layout if col_span[0] <= c <= col_span[1]]
    if not body_cols_present:
        body_cols_present = list(col_map.values())
    body_left = min(bx for bx, _bw in body_cols_present)
    body_right = max(bx + bw for bx, bw in body_cols_present)
    body_origin_x = body_left
    body_origin_y = row_map[body_row_start][0]
    body_draw_clip = QRectF(
        body_left,
        body_origin_y,
        max(1.0, body_right - body_left),
        max(1.0, origin_y + cur_y - body_origin_y),
    )

    if not draft:
        base_x_px, base_y_px = bridge.sheet_scroll_offset(
            body_col_start,
            body_row_start,
            default_col_px=DEFAULT_COL_WIDTH,
            default_row_px=DEFAULT_ROW_HEIGHT,
            sheet=sheet,
        )
        painter.save()
        painter.setClipRect(body_draw_clip)
        for drw in bridge.list_drawings(
            default_col_px=DEFAULT_COL_WIDTH,
            default_row_px=DEFAULT_ROW_HEIGHT,
            sheet=sheet,
        ):
            if drw.get("hidden"):
                continue
            dx, dy, dw, dh = drw.get("rect", (0.0, 0.0, 0.0, 0.0))
            pw = max(1.0, dw * px_x)
            ph = max(1.0, dh * px_y)
            px = (
                (body_right - (dx - base_x_px) * px_x - pw)
                if rtl
                else (body_origin_x + (dx - base_x_px) * px_x)
            )
            py = body_origin_y + (dy - base_y_px) * px_y
            drect = QRectF(px, py, pw, ph)
            if not drect.intersects(body_draw_clip):
                continue
            kind = str(drw.get("kind", ""))
            if kind == "chart" and drw.get("chart_id") is not None:
                snap = bridge.evaluate_chart_snapshot(int(drw["chart_id"]))
                if bw:
                    snap = _bw_chart_snapshot(snap)
                dev = painter.device()
                dev_dpi_y = float(dev.logicalDpiY() or _PT_PER_IN) if dev is not None else _PX_PER_IN
                # The paper makes columns wider than the screen does; the chart gets that room, its text no stretching.
                unit = _PX_TO_PT * scale
                chart_w = max(24.0, pw / unit)
                chart_h = max(24.0, ph / unit)
                painter.save()
                painter.translate(px, py)
                painter.scale(unit, unit)
                paint_chart(
                    painter,
                    QRectF(0.0, 0.0, chart_w, chart_h),
                    snap,
                    font_scale=_PX_PER_IN / dev_dpi_y,
                )
                painter.restore()
            elif kind == "picture" and drw.get("camera_range"):
                paint_camera_picture_range(
                    painter,
                    bridge,
                    str(drw["camera_range"]),
                    drect,
                    sheet,
                    bw=bw,
                )
            elif kind == "picture" and drw.get("media_id") is not None:
                raw_img = bridge.get_media_bytes(int(drw["media_id"]))
                if raw_img:
                    qimg = QImage.fromData(raw_img)
                    if not qimg.isNull():
                        if bw:
                            qimg = image_to_grayscale_bw(qimg)
                        painter.save()
                        painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
                        painter.drawImage(
                            drect,
                            qimg,
                            QRectF(0.0, 0.0, float(qimg.width()), float(qimg.height())),
                        )
                        painter.restore()
            elif kind in ("shape", "textbox"):
                style = drw.get("style", {})
                sf = _print_qfont(
                    painter,
                    normal_font[0],
                    float(style.get("font_size_pt", 11.0)) * scale,
                    bold=bool(style.get("bold", False)),
                )
                paint_shape_or_textbox_parity(
                    painter,
                    drw,
                    drect,
                    text_font=sf,
                    scale=scale,
                    bw=bw,
                )
        for ink in bridge.list_ink_strokes(sheet=sheet):
            pts = ink.get("points") or []
            if len(pts) < 2:
                continue
            pt_coords: list[QPointF] = []
            for sx_raw, sy_raw in pts:
                sx = float(sx_raw)
                sy = float(sy_raw)
                ix = (
                    (body_right - (sx - base_x_px) * px_x)
                    if rtl
                    else (body_origin_x + (sx - base_x_px) * px_x)
                )
                iy = body_origin_y + (sy - base_y_px) * px_y
                pt_coords.append(QPointF(ix, iy))
            ink_path = build_smooth_ink_path(pt_coords)
            if not ink_path.boundingRect().intersects(body_draw_clip):
                continue
            icol = _rgb_color(int(ink.get("color_rgb", 0)), bw=bw, default="#000000")
            icol.setAlphaF(max(0.05, min(1.0, float(ink.get("opacity", 1.0)))))
            ipen = QPen(icol, max(0.5, float(ink.get("width_px", 2.5)) * _PX_TO_PT * scale))
            ipen.setCapStyle(Qt.PenCapStyle.RoundCap)
            ipen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
            painter.save()
            painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            painter.setPen(ipen)
            painter.drawPath(ink_path)
            painter.restore()
        painter.restore()

    if not draft and str(ps.get("print_comments", "none")).lower() == "in_place":
        comments = bridge.list_comments(sheet=sheet)
        if comments:
            painter.save()
            painter.setClipRect(body_clip)
            painter.setFont(_print_qfont(painter, UI_FONT_FAMILY, 9.0 * scale))
            for cm in comments:
                cr = int(cm.get("row", -1))
                cc = int(cm.get("col", -1))
                if cr not in row_map or cc not in col_map:
                    continue
                cy, _ch = row_map[cr]
                cx, cw = col_map[cc]
                tri_x = cx + cw
                tri = [
                    QPointF(tri_x - 4.0, cy),
                    QPointF(tri_x, cy),
                    QPointF(tri_x, cy + 4.0),
                ]
                painter.setPen(Qt.PenStyle.NoPen)
                painter.setBrush(_rgb_color(0xC00000, bw=bw))
                painter.drawPolygon(tri)
                # Excel's default note: two columns wide, four rows high, beside the cell above.
                box_w = min(128.0 * px_x, body_clip.width())
                box_h = min(86.0 * px_y, body_clip.height())
                box_x = min(cx + cw + 15.0 * px_x, body_clip.right() - box_w)
                box_y = min(cy - 10.0 * px_y, body_clip.bottom() - box_h)
                cbox = QRectF(max(body_clip.left(), box_x), max(body_clip.top(), box_y), box_w, box_h)
                painter.setPen(QPen(_rgb_color(0x555555, bw=bw), 0.7))
                painter.setBrush(QColor("#FFFFFF" if bw else "#FFFFE1"))
                painter.drawRect(cbox)
                label = str(cm.get("text", "")).strip()
                painter.setPen(_rgb_color(0x111111, bw=bw))
                painter.drawText(cbox.adjusted(3.0, 2.0, -3.0, -2.0), int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop | Qt.TextFlag.TextWordWrap), label)
            painter.restore()

    painter.restore()
    painter.restore()


_NOTE_LINE_PT = 14.5


def _setup_with_font(bridge: WorkbookBridge, sheet: str) -> dict[str, Any]:
    return {**bridge.get_page_setup(sheet), "normal_font": bridge.normal_font(sheet)[0]}


def _note_text_layout(ps: dict[str, Any]) -> tuple[QFont, float, float, list[str]]:
    """Font (in points), label width, text width and labels of the pages with the notes."""
    font = QFont(str(ps.get("normal_font") or UI_FONT_FAMILY))
    font.setHintingPreference(QFont.HintingPreference.PreferNoHinting)
    font.setPixelSize(11)
    bold = QFont(font)
    bold.setBold(True)
    labels = [tr("Ô:", "Cell:", "셀:"), tr("Chú thích:", "Comment:", "메모:")]
    label_w = max(QFontMetricsF(bold).horizontalAdvance(s) for s in labels) + 1.0
    margins = ps.get("margins", {})
    page_w = max(72.0, float(ps.get("paper_width_in", 8.5)) * _PT_PER_IN)
    side = (float(margins.get("left", 0.7)) + float(margins.get("right", 0.7))) * _PT_PER_IN
    return font, label_w, max(36.0, page_w - side - label_w - 2.5), labels


def _note_lines(ps: dict[str, Any], comment: dict[str, Any]) -> list[str]:
    """Text of a note broken into the lines it takes on paper."""
    font, _label_w, width, _labels = _note_text_layout(ps)
    lines: list[str] = []
    for paragraph in str(comment.get("text", "")).strip().splitlines() or [""]:
        layout = QTextLayout(paragraph, font)
        layout.beginLayout()
        while (line := layout.createLine()).isValid():
            line.setLineWidth(width)
            lines.append(paragraph[line.textStart() : line.textStart() + line.textLength()].rstrip())
        layout.endLayout()
        if not paragraph:
            lines.append("")
    return lines


def comments_end_page_chunks(
    ps: dict[str, Any], comments: list[dict[str, Any]]
) -> list[list[dict[str, Any]]]:
    """Split comments into ``at_end`` printable chunks matching ``ps`` page dimensions."""
    if not comments or str(ps.get("print_comments", "none")).lower() != "at_end":
        return []
    page_h_pt = max(72.0, float(ps.get("paper_height_in", 11.0)) * _PT_PER_IN)
    margins = ps.get("margins", {})
    m_top = float(margins.get("top", 0.75)) * _PT_PER_IN
    m_bottom = float(margins.get("bottom", 0.75)) * _PT_PER_IN
    room = max(3, int((page_h_pt - m_top - m_bottom) // _NOTE_LINE_PT))
    chunks: list[list[dict[str, Any]]] = [[]]
    used = 0
    for comment in comments:
        lines = _note_lines(ps, comment)
        # A note longer than a page goes on over the next pages.
        while lines:
            free = room - used - 1
            if chunks[-1] and len(lines) > free:
                chunks.append([])
                used = 0
                continue
            part, lines = lines[:free], lines[free:]
            chunks[-1].append({**comment, "lines": part})
            used += len(part) + 2
    return chunks


def _bw_rgb_int(rgb: int) -> int:
    val = int(rgb) & 0xFFFFFF
    r = (val >> 16) & 0xFF
    g = (val >> 8) & 0xFF
    b = val & 0xFF
    luma = int(round(0.299 * r + 0.587 * g + 0.114 * b))
    return (luma << 16) | (luma << 8) | luma


def _bw_chart_snapshot(snap: dict[str, Any]) -> dict[str, Any]:
    """Convert chart snapshot palette colors to vector grayscale for Black-and-White print."""
    out = dict(snap)
    bw_series: list[dict[str, Any]] = []
    for idx, ser in enumerate(snap.get("series") or ()):
        s_copy = dict(ser)
        raw_rgb = s_copy.get("color_rgb")
        base_rgb = (
            int(raw_rgb)
            if raw_rgb is not None
            else DEFAULT_SERIES_PALETTE[idx % len(DEFAULT_SERIES_PALETTE)]
        )
        s_copy["color_rgb"] = _bw_rgb_int(base_rgb)
        if s_copy.get("point_colors"):
            s_copy["point_colors"] = [
                _bw_rgb_int(int(c)) if c is not None else None for c in s_copy["point_colors"]
            ]
        bw_series.append(s_copy)
    out["series"] = bw_series
    return out


def page_layout_for_setup(ps: dict[str, Any]) -> QPageLayout:
    """Build a zero-margin ``QPageLayout`` matching worksheet paper size and orientation."""
    pw = max(1.0, float(ps.get("paper_width_in", 8.5)))
    ph = max(1.0, float(ps.get("paper_height_in", 11.0)))
    portrait_sz = QPageSize(QSizeF(min(pw, ph), max(pw, ph)), QPageSize.Unit.Inch)
    orient = (
        QPageLayout.Orientation.Landscape
        if pw > ph or (pw == ph and ps.get("orientation") == "landscape")
        else QPageLayout.Orientation.Portrait
    )
    return QPageLayout(portrait_sz, orient, QMarginsF(0.0, 0.0, 0.0, 0.0), QPageLayout.Unit.Point)


def resolve_printable_sheets(
    bridge: WorkbookBridge,
    *,
    print_what: str = "active",
    sheets: list[str] | None = None,
) -> list[str]:
    """Resolve sheet list for ``active``, ``selection``, or visible-only ``workbook`` print jobs."""
    if sheets is not None:
        return list(sheets) or [bridge.active_sheet()]
    scope = str(print_what or "active").strip().lower()
    if scope == "workbook":
        vis = bridge.visible_sheet_names()
        return vis or [bridge.active_sheet()]
    if scope == "active":
        return bridge.selected_sheets()
    return [bridge.active_sheet()]


def _whole_sheet_area(bridge: WorkbookBridge, sheet: str) -> list[tuple[int, int, int, int]] | None:
    """What is printed of ``sheet`` when its print area is passed over; None where it has none."""
    if not bridge.get_print_area(sheet):
        return None
    _start, (r1, c1) = bridge.used_range(sheet) or ((0, 0), (0, 0))
    for drw in bridge.list_drawings(sheet):
        corner = (drw.get("anchor") or {}).get("to") or {}
        r1, c1 = max(r1, int(corner.get("row", 0))), max(c1, int(corner.get("col", 0)))
    return [(0, 0, r1, c1)]


def _chart_page(bridge: WorkbookBridge, chart_id: int) -> dict[str, Any]:
    """The job entry of a chart printed alone: it fills a sheet laid on its side, as in Excel."""
    sheet = next((str(c["sheet"]) for c in bridge.list_charts() if int(c["id"]) == chart_id), bridge.active_sheet())
    setup = dict(bridge.get_page_setup(sheet))
    w, h = float(setup.get("paper_width_in", 8.5)), float(setup.get("paper_height_in", 11.0))
    setup |= {"orientation": "landscape", "paper_width_in": max(w, h), "paper_height_in": min(w, h)}
    return {
        "sheet": sheet,
        "page_info": {"kind": "chart", "chart_id": chart_id, "page_number": 1},
        "pagination": {"total_pages": 1, "has_content": True},
        "sheet_page_sequence": 1,
        "setup": setup,
        "global_page": 1,
        "global_total": 1,
    }


def _entry_setup(bridge: WorkbookBridge, entry: dict[str, Any]) -> dict[str, Any]:
    """Page setup that ``entry`` is printed with."""
    return entry.get("setup") or bridge.get_page_setup(str(entry["sheet"]))


def _number_pages(bridge: WorkbookBridge, entries: list[dict[str, Any]]) -> None:
    """Let ``&P`` run on from sheet to sheet and ``&N`` count the whole job, as Excel does."""
    sheet, number = None, 0
    for ent in entries:
        number += 1
        if ent["sheet"] != sheet:
            sheet = ent["sheet"]
            first = bridge.get_page_setup(sheet).get("first_page_number")
            number = number if first is None else int(first)
        ent["page_info"] = {**ent["page_info"], "page_number": number}
        ent["pagination"] = {**ent["pagination"], "total_pages": len(entries)}


def get_effective_print_pages(
    bridge: WorkbookBridge,
    sheet: str,
    *,
    print_areas: list[tuple[int, int, int, int]] | None = None,
    empty_fallback: bool = True,
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """Return ``(pagination_dict, effective_pages)`` including ``at_end`` comment pages."""
    ps = bridge.get_page_setup(sheet)
    raw_pag = dict(bridge.compute_print_pages(sheet=sheet, print_areas=print_areas))
    raw_grid = list(raw_pag.get("pages") or [])
    raw_pag["has_content"] = bool(raw_grid)
    if raw_grid:
        grid_pages = raw_grid
    elif empty_fallback:
        grid_pages = [
            {
                "page_number": 1,
                "row_range": (0, 0),
                "col_range": (0, 0),
                "effective_scale": raw_pag.get("effective_scale", 1.0),
                "is_empty_fallback": True,
            }
        ]
    else:
        grid_pages = []

    chunks = (
        comments_end_page_chunks(_setup_with_font(bridge, sheet), bridge.list_comments(sheet=sheet))
        if (print_areas is None or raw_grid)
        else []
    )
    if chunks:
        last_num = (
            int(grid_pages[-1].get("page_number", len(grid_pages)))
            if grid_pages
            else 0
        )
        seq = len(grid_pages)
        eff_s = raw_pag.get("effective_scale", 1.0)
        for offset, chunk in enumerate(chunks, start=1):
            grid_pages.append(
                {
                    "kind": "comments_end",
                    "comments": chunk,
                    "page_number": last_num + offset,
                    "page_sequence": seq + offset,
                    "effective_scale": eff_s,
                }
            )
    raw_pag["pages"] = grid_pages
    raw_pag["total_pages"] = len(grid_pages)
    return raw_pag, grid_pages


def build_print_job_pages(
    bridge: WorkbookBridge,
    *,
    print_what: str = "active",
    selection_ranges: list[tuple[int, int, int, int]] | None = None,
    sheets: list[str] | None = None,
    from_page: int | None = None,
    to_page: int | None = None,
    ignore_print_area: bool = False,
    chart_id: int | None = None,
) -> list[dict[str, Any]]:
    """Build flattened multi-sheet/selection print job entries filtered by optional 1-based page bounds.

    ``print_what``: ``active`` (the selected sheets), ``workbook``, ``selection``, ``table`` (the table with
    the active cell) or ``chart`` (``chart_id`` alone on a sheet).
    """
    scope = str(print_what or "active").strip().lower()
    if scope == "chart" and chart_id is not None:
        return [_chart_page(bridge, int(chart_id))]
    if scope == "table":
        table = bridge.get_table_at(*bridge.active_cell())
        if table is not None:
            scope, selection_ranges, sheets = "selection", [tuple(table["range"])], None
    target_sheets = resolve_printable_sheets(bridge, print_what=scope, sheets=sheets)
    sel_areas = (
        (list(selection_ranges) if selection_ranges is not None else list(bridge.selection_ranges()))
        if scope == "selection"
        else None
    )

    multi = len(target_sheets) > 1
    entries: list[dict[str, Any]] = []
    for sh in target_sheets:
        pag, pages = get_effective_print_pages(
            bridge,
            sh,
            print_areas=(
                sel_areas
                if sel_areas is not None and sh == target_sheets[0]
                else (_whole_sheet_area(bridge, sh) if ignore_print_area else None)
            ),
            empty_fallback=not multi,
        )
        for p_idx, page_info in enumerate(pages):
            entries.append(
                {
                    "sheet": sh,
                    "page_info": page_info,
                    "pagination": pag,
                    "sheet_page_sequence": p_idx + 1,
                }
            )

    if not entries and target_sheets:
        sh0 = target_sheets[0]
        pag, pages = get_effective_print_pages(bridge, sh0, print_areas=sel_areas, empty_fallback=True)
        for p_idx, page_info in enumerate(pages):
            entries.append(
                {
                    "sheet": sh0,
                    "page_info": page_info,
                    "pagination": pag,
                    "sheet_page_sequence": p_idx + 1,
                }
            )

    if multi:
        _number_pages(bridge, entries)
    for g_idx, ent in enumerate(entries, start=1):
        ent["global_page"] = g_idx
        ent["global_total"] = len(entries)

    if from_page is not None or to_page is not None:
        lo = max(1, int(from_page)) if from_page is not None else 1
        hi = max(lo, int(to_page)) if to_page is not None else len(entries)
        entries = [e for e in entries if lo <= int(e["global_page"]) <= hi]
    return entries


def render_comments_end_page_to_painter(
    painter: QPainter,
    target_rect_pt: QRectF,
    ps: dict[str, Any],
    sheet: str,
    comments: list[dict[str, Any]],
) -> None:
    """Render one ``at_end`` comment table chunk inside ``target_rect_pt``."""
    w_in = max(1.0, float(ps.get("paper_width_in", 8.5)))
    h_in = max(1.0, float(ps.get("paper_height_in", 11.0)))
    page_w_pt = max(72.0, w_in * _PT_PER_IN)
    page_h_pt = max(72.0, h_in * _PT_PER_IN)
    margins = ps.get("margins", {})
    m_left = float(margins.get("left", 0.7)) * _PT_PER_IN
    m_top = float(margins.get("top", 0.75)) * _PT_PER_IN

    painter.save()
    painter.translate(target_rect_pt.topLeft())
    sx = target_rect_pt.width() / page_w_pt
    sy = target_rect_pt.height() / page_h_pt
    s = min(sx, sy)
    painter.translate(
        (target_rect_pt.width() - page_w_pt * s) * 0.5,
        (target_rect_pt.height() - page_h_pt * s) * 0.5,
    )
    painter.scale(s, s)
    painter.fillRect(QRectF(0.0, 0.0, page_w_pt, page_h_pt), Qt.GlobalColor.white)
    painter.setPen(QColor("#000000"))
    family = str(ps.get("normal_font") or UI_FONT_FAMILY)
    _font, label_w, text_w, (cell_label, note_label) = _note_text_layout(ps)
    bold = _print_qfont(painter, family, 11.0, bold=True)
    normal = _print_qfont(painter, family, 11.0)
    right = int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter | Qt.TextFlag.TextDontClip)
    left = int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter | Qt.TextFlag.TextDontClip)
    y = m_top
    for cm in comments:
        ref = f"{col_to_letters(int(cm.get('col', 0)))}{int(cm.get('row', 0)) + 1}"
        lines = cm.get("lines")
        rows = [(cell_label, ref)]
        rows += [("", s) for s in (_note_lines(ps, cm) if lines is None else lines)]
        if len(rows) > 1:
            rows[1] = (note_label, rows[1][1])
        for label, text in rows:
            if label:
                painter.setFont(bold)
                painter.drawText(QRectF(m_left, y, label_w, _NOTE_LINE_PT), right, label)
            painter.setFont(normal)
            painter.drawText(QRectF(m_left + label_w + 2.5, y, text_w, _NOTE_LINE_PT), left, text)
            y += _NOTE_LINE_PT
        y += _NOTE_LINE_PT
    painter.restore()


def _render_chart_page_to_painter(
    painter: QPainter, target_rect: QRectF, bridge: WorkbookBridge, sheet: str, chart_id: int
) -> None:
    """Draw one chart as large as the margins of a sheet laid on its side allow."""
    ps = bridge.get_page_setup(sheet)
    unit = target_rect.width() / (max(float(ps.get("paper_width_in", 8.5)), float(ps.get("paper_height_in", 11.0))) * _PX_PER_IN)
    margins = {side: float(ps.get("margins", {}).get(side, 0.7)) * _PX_PER_IN for side in ("left", "top", "right", "bottom")}
    width = max(24.0, target_rect.width() / unit - margins["left"] - margins["right"])
    height = max(24.0, target_rect.height() / unit - margins["top"] - margins["bottom"])
    snap = bridge.evaluate_chart_snapshot(chart_id)
    dev = painter.device()
    dpi = float(dev.logicalDpiY() or _PT_PER_IN) if dev is not None else _PX_PER_IN
    painter.save()
    painter.translate(target_rect.topLeft())
    painter.scale(unit, unit)
    painter.translate(margins["left"], margins["top"])
    paint_chart(
        painter,
        QRectF(0.0, 0.0, width, height),
        _bw_chart_snapshot(snap) if ps.get("black_and_white") else snap,
        font_scale=_PX_PER_IN / dpi,
    )
    painter.restore()


def render_effective_page_to_painter(
    painter: QPainter,
    target_rect_pt: QRectF,
    bridge: WorkbookBridge,
    sheet: str,
    page_info: dict[str, Any],
    pagination: dict[str, Any],
    *,
    now_tuple: tuple[int, int, int, int, int, int] | None = None,
    page_sequence: int | None = None,
) -> None:
    """Render either a normal grid page or an ``at_end`` comments page inside ``target_rect_pt``."""
    if page_info.get("kind") == "chart":
        _render_chart_page_to_painter(painter, target_rect_pt, bridge, sheet, int(page_info["chart_id"]))
        return
    if page_info.get("kind") == "comments_end":
        render_comments_end_page_to_painter(
            painter,
            target_rect_pt,
            _setup_with_font(bridge, sheet),
            sheet,
            list(page_info.get("comments") or []),
        )
        return
    render_print_page_to_painter(
        painter,
        target_rect_pt,
        bridge,
        sheet,
        page_info,
        pagination,
        now_tuple=now_tuple,
        page_sequence=page_sequence,
    )


def render_print_page_image(
    bridge: WorkbookBridge,
    sheet: str,
    page_index: int,
    width_px: int = 800,
    *,
    print_areas: list[tuple[int, int, int, int]] | None = None,
    page_entry: dict[str, Any] | None = None,
    dpr: float = 1.0,
) -> QImage:
    """Render a 1-based print page onto a ``QImage`` for Print Preview & Backstage."""
    eff_sheet = str(page_entry["sheet"]) if page_entry is not None else sheet
    ps = _entry_setup(bridge, page_entry) if page_entry is not None else bridge.get_page_setup(eff_sheet)
    w_in = max(1.0, float(ps.get("paper_width_in", 8.5)))
    h_in = max(1.0, float(ps.get("paper_height_in", 11.0)))
    scale_dpr = max(1.0, float(dpr))
    css_w = max(120, int(width_px))
    dev_w = max(120, int(round(css_w * scale_dpr)))
    dev_h = max(120, int(round(dev_w * (h_in / w_in))))

    img = QImage(dev_w, dev_h, QImage.Format.Format_ARGB32_Premultiplied)
    img.fill(Qt.GlobalColor.white)
    if page_entry is not None:
        pagination = page_entry["pagination"]
        pg_info = page_entry["page_info"]
        pg_seq = int(page_entry.get("sheet_page_sequence", 1))
    else:
        pagination, pages = get_effective_print_pages(bridge, eff_sheet, print_areas=print_areas)
        idx = max(0, min(len(pages) - 1, int(page_index) - 1))
        pg_info = pages[idx]
        pg_seq = idx + 1

    painter = QPainter(img)
    try:
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
        painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
        render_effective_page_to_painter(
            painter,
            QRectF(0.0, 0.0, float(dev_w), float(dev_h)),
            bridge,
            eff_sheet,
            pg_info,
            pagination,
            page_sequence=pg_seq,
        )
    finally:
        if painter.isActive():
            painter.end()
    if scale_dpr > 1.0:
        img.setDevicePixelRatio(scale_dpr)
    return img


def export_workbook_pdf(
    bridge: WorkbookBridge,
    output_path: str | Path,
    *,
    sheets: list[str] | None = None,
    resolution_dpi: int = 150,
    print_what: str = "active",
    selection_ranges: list[tuple[int, int, int, int]] | None = None,
    from_page: int | None = None,
    to_page: int | None = None,
    ignore_print_area: bool = False,
    chart_id: int | None = None,
) -> int:
    """Export worksheet(s) or selection as a multi-page vector PDF via ``QPdfWriter``.

    Returns the total number of PDF pages written.
    """
    job_pages = build_print_job_pages(
        bridge,
        print_what=print_what,
        selection_ranges=selection_ranges,
        sheets=sheets,
        from_page=from_page,
        to_page=to_page,
        ignore_print_area=ignore_print_area,
        chart_id=chart_id,
    )
    if not job_pages:
        return 0

    out_path = Path(output_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    first_ps = _entry_setup(bridge, job_pages[0])
    writer = QPdfWriter(str(out_path))
    writer.setResolution(int(resolution_dpi))
    writer.setTitle(Path(bridge.current_file_path).name if bridge.current_file_path else "Book1.xlsx")
    writer.setPageLayout(page_layout_for_setup(first_ps))

    dt = datetime.now()
    now_tuple = (dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second)

    painter = QPainter(writer)
    total_written = 0
    try:
        for entry in job_pages:
            sh = str(entry["sheet"])
            ps = _entry_setup(bridge, entry)
            if total_written > 0:
                writer.setPageLayout(page_layout_for_setup(ps))
                writer.newPage()
            rect_px = painter.viewport()
            render_effective_page_to_painter(
                painter,
                QRectF(0.0, 0.0, float(rect_px.width()), float(rect_px.height())),
                bridge,
                sh,
                entry["page_info"],
                entry["pagination"],
                now_tuple=now_tuple,
                page_sequence=int(entry["sheet_page_sequence"]),
            )
            total_written += 1
    finally:
        if painter.isActive():
            painter.end()

    return total_written


def render_print_job_to_printer(
    printer: Any,
    bridge: WorkbookBridge,
    *,
    print_what: str = "active",
    selection_ranges: list[tuple[int, int, int, int]] | None = None,
    sheets: list[str] | None = None,
    from_page: int | None = None,
    to_page: int | None = None,
    respect_printer_layout: bool = False,
    ignore_print_area: bool = False,
    chart_id: int | None = None,
    progress: Callable[[int, int], bool] | None = None,
) -> int:
    """Render a print job onto a ``QPrinter`` with ``fullPage=True``, ``PageRange``, and ``Copies`` support.

    ``progress(page, pages)`` is asked before every page; the job is called off when it answers False.
    """
    from PySide6.QtPrintSupport import QPrinter

    eff_from = from_page
    eff_to = to_page
    if printer.printRange() == QPrinter.PrintRange.PageRange:
        dlg_from = int(printer.fromPage() or 0)
        dlg_to = int(printer.toPage() or 0)
        if dlg_from > 0:
            eff_from = max(eff_from or 1, dlg_from)
        if dlg_to > 0:
            eff_to = min(eff_to, dlg_to) if eff_to is not None else dlg_to

    job_pages = build_print_job_pages(
        bridge,
        print_what=print_what,
        selection_ranges=selection_ranges,
        sheets=sheets,
        from_page=eff_from,
        to_page=eff_to,
        ignore_print_area=ignore_print_area,
        chart_id=chart_id,
    )
    if not job_pages:
        return 0

    printer.setFullPage(True)
    if not respect_printer_layout:
        printer.setPageLayout(page_layout_for_setup(_entry_setup(bridge, job_pages[0])))
        printer.setFullPage(True)

    is_pdf_backend = printer.outputFormat() == QPrinter.OutputFormat.PdfFormat
    copies = max(1, int(printer.copyCount() or 1)) if is_pdf_backend else 1
    collate = bool(printer.collateCopies())

    if copies == 1:
        sequence = list(job_pages)
    elif collate:
        sequence = list(job_pages) * copies
    else:
        sequence = [entry for entry in job_pages for _ in range(copies)]

    dt = datetime.now()
    now_tuple = (dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second)

    painter = QPainter()
    if not painter.begin(printer):
        raise OSError("The printer did not accept the print job.")
    written = 0
    try:
        for entry in sequence:
            if progress is not None and not progress(written + 1, len(sequence)):
                printer.abort()
                break
            sh = str(entry["sheet"])
            wanted = printer.pageLayout()
            if not respect_printer_layout:
                ps = _entry_setup(bridge, entry)
                if written > 0:
                    wanted = page_layout_for_setup(ps)
                    printer.setPageLayout(wanted)
                    printer.setFullPage(True)
                    printer.newPage()
            elif written > 0:
                printer.newPage()

            full_rect = printer.pageLayout().fullRectPixels(printer.resolution())
            vp = painter.viewport()
            target_w = float(full_rect.width() if full_rect.width() > 0 else vp.width())
            target_h = float(full_rect.height() if full_rect.height() > 0 else vp.height())
            painter.save()
            if wanted.orientation() != printer.pageLayout().orientation():
                # Windows keeps the direction of the first page for the whole job: turn the drawing instead
                painter.translate(target_w, 0.0)
                painter.rotate(90.0)
                target_w, target_h = target_h, target_w
            render_effective_page_to_painter(
                painter,
                QRectF(0.0, 0.0, target_w, target_h),
                bridge,
                sh,
                entry["page_info"],
                entry["pagination"],
                now_tuple=now_tuple,
                page_sequence=int(entry["sheet_page_sequence"]),
            )
            painter.restore()
            written += 1
    finally:
        if painter.isActive():
            painter.end()

    return written
