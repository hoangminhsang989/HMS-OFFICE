from __future__ import annotations

from dataclasses import dataclass
import math
import re
from typing import Any

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import (
    QColor,
    QFont,
    QFontMetricsF,
    QImage,
    QPainter,
    QPainterPath,
    QPen,
    QPolygonF,
)

DEFAULT_SERIES_PALETTE = (
    0x4472C4,
    0xED7D31,
    0xA5A5A5,
    0xFFC000,
    0x5B9BD5,
    0x70AD47,
    0x264478,
    0x9E480E,
    0x636363,
    0x997300,
)

WATERFALL_INC_COLOR = 0x4472C4
WATERFALL_DEC_COLOR = 0xED7D31
WATERFALL_TOT_COLOR = 0x70AD47


@dataclass(slots=True)
class ChartHitTarget:
    series_index: int
    point_index: int
    series_name: str
    category: str
    value: float | None
    bounds: QRectF | None
    center: QPointF | None
    radius: float = 8.0
    tooltip_text: str = ""
    # Optional polar wedge metadata for Pie/Doughnut exact hit-testing
    polar_origin: QPointF | None = None
    inner_radius: float = 0.0
    outer_radius: float = 0.0
    start_deg: float = 0.0
    span_deg: float = 0.0
    y_scale: float = 1.0


def _rgb_to_qcolor(rgb: int | None, fallback_idx: int = 0, alpha: int = 255) -> QColor:
    if rgb is None:
        rgb = DEFAULT_SERIES_PALETTE[fallback_idx % len(DEFAULT_SERIES_PALETTE)]
    r = (int(rgb) >> 16) & 0xFF
    g = (int(rgb) >> 8) & 0xFF
    b = int(rgb) & 0xFF
    return QColor(r, g, b, alpha)


def _point_color(ser: dict[str, Any], idx: int) -> QColor | None:
    """Colour given to one point (a slice or a column) in the file."""
    rgb = (ser.get("point_colors") or {}).get(idx)
    return None if rgb is None else _rgb_to_qcolor(rgb)


def _chart_font(
    point_size: float,
    font_scale: float = 1.0,
    *,
    bold: bool = False,
    demibold: bool = False,
) -> QFont:
    f = QFont("Calibri")
    f.setPointSizeF(max(0.1, float(point_size) * float(font_scale)))
    if bold:
        f.setWeight(QFont.Weight.Bold)
    elif demibold:
        f.setWeight(QFont.Weight.DemiBold)
    return f


def _finite_float(val: Any) -> float | None:
    if val is None or isinstance(val, bool):
        return None
    try:
        fv = float(val)
    except (TypeError, ValueError, OverflowError):
        return None
    return fv if math.isfinite(fv) else None


def _format_num(val: float, *, as_percent: bool = False) -> str:
    fv = _finite_float(val)
    if fv is None:
        return "0"
    val = fv
    if as_percent:
        return f"{val * 100.0:.0f}%" if abs(val * 100.0 - round(val * 100.0)) < 0.05 else f"{val * 100.0:.1f}%"
    if abs(val) < 1e-12:
        return "0"
    av = abs(val)
    if av >= 1_000_000:
        return f"{val / 1_000_000:,.6g}M"
    if av >= 1000 and abs(val - round(val)) < 1e-6:
        return f"{round(val):,}"
    if abs(val - round(val)) < 1e-6:
        return str(int(round(val)))
    if av < 1.0:
        return f"{val:.2f}".rstrip("0").rstrip(".")
    return f"{val:.1f}".rstrip("0").rstrip(".")


def _format_axis_tick(
    val: float,
    ax_snapshot: dict[str, Any] | None,
    *,
    as_percent: bool = False,
) -> str:
    src = ax_snapshot.get("spec") if isinstance(ax_snapshot, dict) and isinstance(ax_snapshot.get("spec"), dict) else ax_snapshot
    nf = str(src.get("num_format") or "") if isinstance(src, dict) else ""
    if "%" in nf:
        fv = _finite_float(val)
        if fv is None:
            return "0%"
        m = re.search(r"\.(0+)", nf)
        dec = len(m.group(1)) if m else 0
        return f"{fv * 100.0:.{dec}f}%"
    base = _format_num(val, as_percent=as_percent)
    if nf and not base.endswith(("M", "%")):
        for cur in ("$", "€", "£"):
            if cur in nf:
                return f"-{cur}{base[1:]}" if base.startswith("-") else f"{cur}{base}"
    return base


def _nice_axis_bounds(
    ax_spec: dict[str, Any] | None,
    vals: list[float],
    *,
    force_zero: bool = True,
    as_percent: bool = False,
) -> tuple[float, float, float]:
    spec = ax_spec or {}
    inner = spec.get("spec") if isinstance(spec.get("spec"), dict) else spec
    auto_min = _finite_float(spec.get("auto_min"))
    auto_max = _finite_float(spec.get("auto_max"))
    auto_major = _finite_float(spec.get("auto_major_unit"))
    # Honor authoritative Rust `office_chart_engine` bounds/unit (CHART.DLL:0x1012e930 / 0x104990b7)
    if (
        auto_min is not None
        and auto_max is not None
        and auto_major is not None
        and auto_major > 0.0
        and auto_max > auto_min
    ):
        return auto_min, auto_max, auto_major

    raw_min = _finite_float(inner.get("min"))
    raw_max = _finite_float(inner.get("max"))
    if as_percent and raw_min is None and raw_max is None:
        return 0.0, 1.0, 0.1
    finite_vals = [fv for v in vals if (fv := _finite_float(v)) is not None]

    dmin = min(finite_vals) if finite_vals else (auto_min if auto_min is not None else 0.0)
    dmax = max(finite_vals) if finite_vals else (auto_max if auto_max is not None else 1.0)
    if force_zero:
        if dmin > 0.0:
            dmin = 0.0
        if dmax < 0.0:
            dmax = 0.0

    vmin = raw_min if raw_min is not None else dmin
    vmax = raw_max if raw_max is not None else dmax
    if vmin > vmax:
        vmin, vmax = vmax, vmin
    if abs(vmax - vmin) <= 1e-12:
        pad = max(1.0, abs(vmin) * 0.2)
        if vmin >= 0.0 and force_zero:
            vmin, vmax = 0.0, max(1.0, vmax + pad)
        else:
            vmin, vmax = vmin - pad, vmax + pad

    span = vmax - vmin
    if not math.isfinite(span) or span <= 0.0:
        return 0.0, 1.0, 0.1
    raw_unit = _finite_float(inner.get("major_unit"))
    if raw_unit is not None and raw_unit > 0.0:
        step = raw_unit
    else:
        rough = span / 5.0
        mag = 10.0 ** math.floor(math.log10(max(rough, 1e-12)))
        norm = rough / mag
        if norm <= 1.0:
            nice = 1.0
        elif norm <= 2.0:
            nice = 2.0
        elif norm <= 5.0:
            nice = 5.0
        else:
            nice = 10.0
        step = nice * mag

    if not math.isfinite(step) or step <= 0.0:
        step = max(span / 5.0, 0.1)
    if raw_min is None:
        vmin = math.floor(vmin / step) * step
    if raw_max is None:
        vmax = math.ceil(vmax / step) * step
    if abs(vmax - vmin) <= 1e-12 or not (math.isfinite(vmin) and math.isfinite(vmax)):
        if not (math.isfinite(vmin) and math.isfinite(vmax)):
            return 0.0, 1.0, 0.1
        vmax = vmin + step
    return vmin, vmax, step


def _compute_ticks(vmin: float, vmax: float, step: float) -> list[float]:
    if (
        not math.isfinite(vmin)
        or not math.isfinite(vmax)
        or not math.isfinite(step)
        or step <= 0.0
    ):
        return [0.0, 1.0]
    ticks: list[float] = []
    cur = vmin
    limit = 24
    while cur <= vmax + step * 1e-6 and len(ticks) < limit:
        ticks.append(0.0 if abs(cur) < step * 1e-9 else cur)
        cur += step
    if not ticks:
        ticks = [vmin, vmax]
    return ticks


def _is_horizontal_bar(chart_type: str) -> bool:
    return chart_type.startswith("bar_") and chart_type != "bar_of_pie"


def _is_stacked(chart_type: str) -> bool:
    return "stacked" in chart_type


def _is_stacked_100(chart_type: str) -> bool:
    return chart_type.endswith("_100")


def _is_pie_or_doughnut(chart_type: str) -> bool:
    return (
        chart_type.startswith("pie")
        or chart_type.startswith("doughnut")
        or chart_type == "bar_of_pie"
    )


def _is_radar(chart_type: str) -> bool:
    return chart_type.startswith("radar")


def _is_scatter(chart_type: str) -> bool:
    return chart_type.startswith("xy_scatter")


def _is_bubble(chart_type: str) -> bool:
    return chart_type in ("bubble", "bubble_3d")


def _is_stock(chart_type: str) -> bool:
    return chart_type in ("stock_hlc", "stock_ohlc")


def _is_surface(chart_type: str) -> bool:
    return chart_type in ("surface", "surface_heatmap", "surface_wireframe")


def _series_y_extents(ser: dict[str, Any]) -> list[float]:
    vals: list[float] = []
    deltas = ser.get("error_deltas") or []
    centers = ser.get("error_centers") or []
    minus_ends = ser.get("error_minus_ends") or []
    plus_ends = ser.get("error_plus_ends") or []
    eb = ser.get("error_bars")
    for idx, v in enumerate(ser.get("values") or []):
        fv = _finite_float(v)
        if fv is None:
            continue
        vals.append(fv)
        if isinstance(eb, dict):
            lo_end = _finite_float(minus_ends[idx]) if idx < len(minus_ends) else None
            hi_end = _finite_float(plus_ends[idx]) if idx < len(plus_ends) else None
            if lo_end is not None and hi_end is not None:
                # Exact signed (minus_end, plus_end) from CHART.DLL:0x104a3835
                vals.append(lo_end)
                vals.append(hi_end)
            elif idx < len(deltas):
                dv = _finite_float(deltas[idx])
                if dv is not None and dv > 0.0:
                    center = _finite_float(centers[idx]) if idx < len(centers) else None
                    base = center if center is not None else fv
                    direction = str(eb.get("direction") or "both").lower()
                    if direction in ("both", "plus"):
                        vals.append(base + dv)
                    if direction in ("both", "minus"):
                        vals.append(base - dv)
    return vals


def _draw_error_bars_for_point(
    painter: QPainter,
    cx: float,
    cy: float,
    fv: float,
    ser: dict[str, Any],
    idx: int,
    val_to_pos: Any,
    is_sec: bool,
    col: QColor,
    *,
    horiz: bool = False,
) -> None:
    eb = ser.get("error_bars")
    deltas = ser.get("error_deltas") or []
    centers = ser.get("error_centers") or []
    minus_ends = ser.get("error_minus_ends") or []
    plus_ends = ser.get("error_plus_ends") or []
    if not isinstance(eb, dict):
        return
    direction = str(eb.get("direction") or "both").lower()
    no_cap = bool(eb.get("no_end_cap", False))
    lo_end = _finite_float(minus_ends[idx]) if idx < len(minus_ends) else None
    hi_end = _finite_float(plus_ends[idx]) if idx < len(plus_ends) else None
    if lo_end is not None and hi_end is not None:
        if abs(hi_end - lo_end) <= 1e-15:
            return
        p_hi = float(val_to_pos(hi_end, is_sec))
        p_lo = float(val_to_pos(lo_end, is_sec))
    else:
        if idx >= len(deltas):
            return
        delta = _finite_float(deltas[idx])
        if delta is None or delta <= 0.0:
            return
        center_opt = _finite_float(centers[idx]) if idx < len(centers) else None
        base_val = center_opt if center_opt is not None else fv
        pos_plus = float(val_to_pos(base_val + delta, is_sec))
        pos_minus = float(val_to_pos(base_val - delta, is_sec))
        base_pos = float(val_to_pos(base_val, is_sec))
        p_hi = pos_plus if direction in ("both", "plus") else base_pos
        p_lo = pos_minus if direction in ("both", "minus") else base_pos
    painter.save()
    painter.setPen(QPen(col.darker(145), 1.3))
    cap = 0.0 if no_cap else 3.5
    if horiz:
        painter.drawLine(QPointF(p_lo, cy), QPointF(p_hi, cy))
        if cap > 0.0:
            if direction in ("both", "plus"):
                painter.drawLine(QPointF(p_hi, cy - cap), QPointF(p_hi, cy + cap))
            if direction in ("both", "minus"):
                painter.drawLine(QPointF(p_lo, cy - cap), QPointF(p_lo, cy + cap))
    else:
        painter.drawLine(QPointF(cx, p_lo), QPointF(cx, p_hi))
        if cap > 0.0:
            if direction in ("both", "plus"):
                painter.drawLine(QPointF(cx - cap, p_hi), QPointF(cx + cap, p_hi))
            if direction in ("both", "minus"):
                painter.drawLine(QPointF(cx - cap, p_lo), QPointF(cx + cap, p_lo))
    painter.restore()


def _draw_positioned_label(
    painter: QPainter,
    cx: float,
    cy: float,
    txt: str,
    ser: dict[str, Any],
    *,
    bar_rect: QRectF | None = None,
) -> None:
    if not txt:
        return
    dl = ser.get("data_labels") or {}
    pos = str(dl.get("position") or "").lower()
    painter.save()
    painter.setPen(QColor("#222222"))
    if bar_rect is not None:
        if pos in ("ctr", "center"):
            painter.setPen(QColor("#FFFFFF") if bar_rect.height() >= 14.0 else QColor("#222222"))
            painter.drawText(bar_rect, Qt.AlignmentFlag.AlignCenter, txt)
        elif pos == "inend":
            painter.setPen(QColor("#FFFFFF") if bar_rect.height() >= 14.0 else QColor("#222222"))
            painter.drawText(QRectF(bar_rect.left() - 6.0, bar_rect.top() + 2.0, bar_rect.width() + 12.0, 14.0), Qt.AlignmentFlag.AlignCenter, txt)
        elif pos in ("b", "bottom", "inbase"):
            painter.drawText(QRectF(bar_rect.left() - 10.0, bar_rect.bottom() - 15.0, bar_rect.width() + 20.0, 14.0), Qt.AlignmentFlag.AlignCenter, txt)
        else:
            painter.drawText(QRectF(bar_rect.left() - 10.0, bar_rect.top() - 16.0, bar_rect.width() + 20.0, 14.0), Qt.AlignmentFlag.AlignCenter, txt)
    else:
        if pos in ("b", "bottom"):
            rect = QRectF(cx - 28.0, cy + 5.0, 56.0, 14.0)
        elif pos in ("l", "left"):
            rect = QRectF(cx - 60.0, cy - 7.0, 54.0, 14.0)
        elif pos in ("r", "right"):
            rect = QRectF(cx + 6.0, cy - 7.0, 54.0, 14.0)
        elif pos in ("ctr", "center"):
            rect = QRectF(cx - 28.0, cy - 7.0, 56.0, 14.0)
        else:
            rect = QRectF(cx - 28.0, cy - 18.0, 56.0, 14.0)
        painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, txt)
    painter.restore()


def _data_label_text(ser: dict[str, Any], idx: int, val: float | None, pct: float | None = None) -> str:
    dl = ser.get("data_labels")
    if not isinstance(dl, dict):
        return ""
    parts: list[str] = []
    if dl.get("show_series_name"):
        parts.append(str(ser.get("name", "")))
    if dl.get("show_category"):
        cats = ser.get("categories") or []
        if 0 <= idx < len(cats):
            parts.append(str(cats[idx]))
    if dl.get("show_value") and val is not None:
        parts.append(_format_num(float(val)))
    if dl.get("show_percent") and pct is not None:
        parts.append(_format_num(float(pct), as_percent=True))
    return " · ".join(p for p in parts if p)


def _legend_entries(snapshot: dict[str, Any]) -> list[tuple[str, QColor, bool]]:
    """What the legend names: the slices of a pie or doughnut, the series of every other chart."""
    series = snapshot.get("series") or []
    base = str(snapshot.get("chart_type", "column_clustered"))
    if _is_pie_or_doughnut(base) or base in ("pie_3d", "pie_3d_exploded"):
        ser = series[0]
        cats = ser.get("categories") or []
        return [
            (str(cats[i]) if i < len(cats) else str(i + 1), _point_color(ser, i) or _rgb_to_qcolor(None, i), False)
            for i in range(len(ser.get("values") or []))
        ]
    entries = [
        (
            str(ser.get("name", f"Series {i + 1}")),
            _rgb_to_qcolor(ser.get("color_rgb"), i),
            str(ser.get("chart_type") or base).startswith("line"),
        )
        for i, ser in enumerate(series)
    ]
    # Beside lying bars and stacked columns the names run the way the bars do.
    lying = _is_horizontal_bar(base) and not _is_stacked(base)
    return entries[::-1] if lying and not (snapshot.get("x_axis") or {}).get("reversed") else entries


def _draw_legend(
    painter: QPainter,
    rect: QRectF,
    entries: list[tuple[str, QColor, bool]],
    pos: str,
    font: QFont,
) -> QRectF:
    """Draw the legend; ``entries`` are name, colour and whether the sign is a piece of a line."""
    if not entries or pos == "none":
        return rect
    painter.save()
    painter.setFont(font)
    dev = painter.device()
    fm = QFontMetricsF(font, dev) if dev is not None else QFontMetricsF(font)
    swatch = 27.0 if any(line for _t, _c, line in entries) else 6.0
    gap = 3.0
    item_gap = 9.0

    def sign(x: float, y: float, col: QColor, line: bool) -> None:
        if line:
            painter.setPen(QPen(col, 2.5, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
            painter.drawLine(QPointF(x + 1.5, y), QPointF(x + swatch - 1.5, y))
            return
        painter.fillRect(QRectF(x + (swatch - 6.0) / 2.0, y - 3.0, 6.0, 6.0), col)

    if pos in ("left", "right"):
        max_w = min(rect.width() * 0.30, max((fm.horizontalAdvance(t) + swatch + gap + 8.0 for t, _c, _l in entries), default=60.0))
        row_h = max(fm.height() + 4.0, 14.0)
        total_h = len(entries) * row_h
        y0 = rect.center().y() - total_h / 2.0
        x0 = rect.left() + 6.0 if pos == "left" else rect.right() - max_w + 4.0
        for i, (label, col, line) in enumerate(entries):
            iy = y0 + i * row_h
            sign(x0, iy + row_h / 2.0, col, line)
            painter.setPen(QColor("#595959"))
            elided = fm.elidedText(label, Qt.TextElideMode.ElideRight, max(20.0, max_w - swatch - gap - 4.0))
            painter.drawText(QRectF(x0 + swatch + gap, iy, max_w - swatch - gap, row_h), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, elided)
        painter.restore()
        if pos == "left":
            return rect.adjusted(max_w + 6.0, 0.0, 0.0, 0.0)
        return rect.adjusted(0.0, 0.0, -(max_w + 6.0), 0.0)

    # Top, TopRight, or Bottom: horizontal wrapping flow
    row_h = max(fm.height() + 4.0, 15.0)
    widths = [swatch + gap + fm.horizontalAdvance(t) for t, _c, _l in entries]
    total_w = sum(widths) + item_gap * max(0, len(entries) - 1)
    avail_w = max(40.0, rect.width() - 16.0)
    rows_count = max(1, math.ceil(total_w / avail_w)) if pos != "top_right" else len(entries)
    legend_h = row_h * min(rows_count, 3) + 4.0
    ly = rect.top() + 2.0 if pos in ("top", "top_right") else rect.bottom() - legend_h
    cx = max(rect.left() + 8.0, rect.center().x() - min(total_w, avail_w) / 2.0)
    if pos == "top_right":
        cx = rect.right() - min(total_w, avail_w) - 8.0
    cy = ly
    for idx, (label, col, line) in enumerate(entries):
        iw = widths[idx]
        if cx + iw > rect.right() - 6.0 and cx > rect.left() + 10.0:
            cx = rect.left() + 8.0
            cy += row_h
        if cy + row_h > ly + legend_h + 2.0:
            break
        sign(cx, cy + row_h / 2.0, col, line)
        painter.setPen(QColor("#595959"))
        painter.drawText(
            QRectF(cx + swatch + gap, cy, iw - swatch - gap + 2.0, row_h),
            Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
            label,
        )
        cx += iw + item_gap
    painter.restore()
    if pos in ("top", "top_right"):
        return rect.adjusted(0.0, legend_h + 4.0, 0.0, 0.0)
    return rect.adjusted(0.0, 0.0, 0.0, -(legend_h + 4.0))


def _paint_pie_or_doughnut(
    painter: QPainter,
    plot_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    targets: list[ChartHitTarget] = []
    series = snapshot.get("series") or []
    if not series:
        return targets
    ser = series[0]
    cats = ser.get("categories") or []
    raw_vals = ser.get("values") or []
    pts: list[tuple[int, str, float]] = []
    for i, v in enumerate(raw_vals):
        fv_raw = _finite_float(v)
        if fv_raw is None:
            continue
        fv = abs(fv_raw)
        if fv > 0.0:
            cat = str(cats[i]) if i < len(cats) else str(i + 1)
            pts.append((i, cat, fv))
    total = sum(v for _, _, v in pts)
    if total <= 0.0:
        return targets

    ct = str(snapshot.get("chart_type", "pie"))
    if ct in ("pie_of_pie", "bar_of_pie") and len(pts) >= 2:
        # Office 16 OfPie two-plot split & layout (CHART.DLL:0x1016162b, 0x1016172e, 0x101549e4)
        sec_idx_raw = snapshot.get("of_pie_secondary_indices")
        if isinstance(sec_idx_raw, list):
            sec_set = {int(i) for i in sec_idx_raw}
        else:
            auto_k = (len(pts) - 1) // 3 + 1
            sec_set = {pt_idx for pt_idx, _, _ in pts[max(0, len(pts) - auto_k) :]}
        primary_pts = [p for p in pts if p[0] not in sec_set]
        secondary_pts = [p for p in pts if p[0] in sec_set]
        sec_total = sum(v for _, _, v in secondary_pts)
        if secondary_pts and sec_total > 0.0:
            is_bar = ct == "bar_of_pie"
            gap_pct = float(snapshot.get("gap_width_pct") or 150.0)
            sec_pct = float(snapshot.get("of_pie_second_size_pct") or 75.0)
            gap_factor = (gap_pct / 100.0) * (0.5 if is_bar else 1.0)
            sec_ratio = sec_pct / 100.0
            sec_w_factor = sec_ratio if is_bar else 2.0 * sec_ratio
            avail_w = max(40.0, plot_rect.width() - 16.0)
            avail_h = max(32.0, plot_rect.height() - 16.0)
            half_h = avail_h * 0.5
            r1 = min(avail_w / (sec_w_factor + gap_factor + 2.0), half_h)
            gap_px = float(int(gap_factor * r1))
            r2 = float(int(sec_ratio * r1))
            if is_bar and r2 > half_h:
                r1 = half_h * 0.5
                gap_px = float(int(gap_factor * r1))
                r2 = float(int(half_h))
            sec_w = r2 if is_bar else 2.0 * r2
            total_w = 2.0 * r1 + gap_px + sec_w
            left_x = plot_rect.center().x() - total_w * 0.5
            cy = plot_rect.center().y()
            p1_center = QPointF(left_x + r1, cy)
            p2_left = left_x + 2.0 * r1 + gap_px
            p2_center = QPointF(p2_left + sec_w * 0.5, cy)

            painter.save()
            painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            painter.setFont(_chart_font(9.0, font_scale))
            ser_name = str(ser.get("name") or "Series 1")

            # Primary pie with combined "Other" slice centered on 3 o'clock (0 deg)
            other_frac = sec_total / total
            other_span = -360.0 * other_frac
            cur_deg = -other_span * 0.5
            prim_slices = [(-1, "Other", sec_total)] + primary_pts
            p1_box = QRectF(p1_center.x() - r1, p1_center.y() - r1, r1 * 2.0, r1 * 2.0)

            # Tangent connector lines from primary "Other" slice to secondary plot
            painter.setPen(QPen(QColor("#8C8C8C"), 1.0))
            top_deg = math.radians(cur_deg)
            bot_deg = math.radians(cur_deg + other_span)
            sec_top_x = p2_left if is_bar else p2_center.x()
            painter.drawLine(
                QPointF(p1_center.x() + r1 * math.cos(top_deg), p1_center.y() - r1 * math.sin(top_deg)),
                QPointF(sec_top_x, cy - r2),
            )
            painter.drawLine(
                QPointF(p1_center.x() + r1 * math.cos(bot_deg), p1_center.y() - r1 * math.sin(bot_deg)),
                QPointF(sec_top_x, cy + r2),
            )

            for s_idx, (pt_idx, cat, val) in enumerate(prim_slices):
                frac = val / total
                span_deg = -360.0 * frac
                path = QPainterPath()
                path.moveTo(p1_center)
                path.arcTo(p1_box, cur_deg, span_deg)
                path.closeSubpath()
                col_idx = len(pts) if pt_idx < 0 else pt_idx
                fill_col = _rgb_to_qcolor(None, col_idx)
                painter.setBrush(fill_col)
                painter.setPen(QPen(QColor("#FFFFFF"), 1.4))
                painter.drawPath(path)
                if pt_idx >= 0:
                    mid_rad = math.radians(cur_deg + span_deg * 0.5)
                    hit_pt = QPointF(
                        p1_center.x() + r1 * 0.55 * math.cos(mid_rad),
                        p1_center.y() - r1 * 0.55 * math.sin(mid_rad),
                    )
                    targets.append(
                        ChartHitTarget(
                            series_index=0,
                            point_index=pt_idx,
                            series_name=ser_name,
                            category=cat,
                            value=val,
                            bounds=path.boundingRect(),
                            center=hit_pt,
                            radius=max(8.0, r1 * 0.3),
                            tooltip_text=f"{ser_name} ({cat}): {_format_num(val)} ({_format_num(frac, as_percent=True)})",
                            polar_origin=p1_center,
                            inner_radius=0.0,
                            outer_radius=r1,
                            start_deg=cur_deg,
                            span_deg=span_deg,
                        )
                    )
                cur_deg += span_deg

            # Secondary plot: Pie (pie_of_pie) or stacked vertical bar (bar_of_pie)
            if is_bar:
                bar_top = cy - r2
                bar_h = max(4.0, r2 * 2.0)
                bar_w = max(8.0, sec_w)
                cur_y = bar_top
                for pt_idx, cat, val in secondary_pts:
                    seg_h = bar_h * (val / sec_total)
                    rect = QRectF(p2_left, cur_y, bar_w, seg_h)
                    painter.setBrush(_rgb_to_qcolor(None, pt_idx))
                    painter.setPen(QPen(QColor("#FFFFFF"), 1.2))
                    painter.drawRect(rect)
                    targets.append(
                        ChartHitTarget(
                            series_index=0,
                            point_index=pt_idx,
                            series_name=ser_name,
                            category=cat,
                            value=val,
                            bounds=rect,
                            center=rect.center(),
                            radius=max(6.0, min(bar_w, seg_h) * 0.4),
                            tooltip_text=f"{ser_name} ({cat}): {_format_num(val)} ({_format_num(val / total, as_percent=True)})",
                        )
                    )
                    cur_y += seg_h
            else:
                p2_box = QRectF(p2_center.x() - r2, p2_center.y() - r2, r2 * 2.0, r2 * 2.0)
                sec_deg = 90.0
                for pt_idx, cat, val in secondary_pts:
                    s_frac = val / sec_total
                    span_deg = -360.0 * s_frac
                    path = QPainterPath()
                    path.moveTo(p2_center)
                    path.arcTo(p2_box, sec_deg, span_deg)
                    path.closeSubpath()
                    painter.setBrush(_rgb_to_qcolor(None, pt_idx))
                    painter.setPen(QPen(QColor("#FFFFFF"), 1.2))
                    painter.drawPath(path)
                    mid_rad = math.radians(sec_deg + span_deg * 0.5)
                    hit_pt = QPointF(
                        p2_center.x() + r2 * 0.55 * math.cos(mid_rad),
                        p2_center.y() - r2 * 0.55 * math.sin(mid_rad),
                    )
                    targets.append(
                        ChartHitTarget(
                            series_index=0,
                            point_index=pt_idx,
                            series_name=ser_name,
                            category=cat,
                            value=val,
                            bounds=path.boundingRect(),
                            center=hit_pt,
                            radius=max(6.0, r2 * 0.3),
                            tooltip_text=f"{ser_name} ({cat}): {_format_num(val)} ({_format_num(val / total, as_percent=True)})",
                            polar_origin=p2_center,
                            inner_radius=0.0,
                            outer_radius=r2,
                            start_deg=sec_deg,
                            span_deg=span_deg,
                        )
                    )
                    sec_deg += span_deg
            painter.restore()
            return targets

    is_donut = ct.startswith("doughnut")
    hole_pct = float(snapshot.get("hole_size_pct") or 0)
    if is_donut and hole_pct <= 0:
        hole_pct = 50.0
    hole_ratio = max(0.0, min(0.85, hole_pct / 100.0)) if is_donut else 0.0

    explode_default = 14 if "exploded" in ct else 0
    ser_explode = float(ser.get("explosion_pct") or explode_default)
    explode_ratio = max(0.0, min(0.35, ser_explode / 100.0))

    side = max(24.0, min(plot_rect.width(), plot_rect.height()) * (1.0 - explode_ratio * 0.65) - 16.0)
    outer_r = side / 2.0
    inner_r = outer_r * hole_ratio
    origin = plot_rect.center()

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    cur_deg = 90.0  # Start from 12 o'clock and sweep clockwise (negative Qt angle span)
    ser_name = str(ser.get("name") or "Series 1")
    lbl_font = _chart_font(9.0, font_scale)
    painter.setFont(lbl_font)

    for pt_idx, cat, val in pts:
        frac = val / total
        span_deg = -360.0 * frac
        mid_deg = cur_deg + span_deg / 2.0
        mid_rad = math.radians(mid_deg)
        offset = outer_r * explode_ratio
        slice_origin = QPointF(
            origin.x() + offset * math.cos(mid_rad),
            origin.y() - offset * math.sin(mid_rad),
        )
        outer_box = QRectF(
            slice_origin.x() - outer_r,
            slice_origin.y() - outer_r,
            outer_r * 2.0,
            outer_r * 2.0,
        )

        path = QPainterPath()
        if inner_r > 1.0:
            inner_box = QRectF(
                slice_origin.x() - inner_r,
                slice_origin.y() - inner_r,
                inner_r * 2.0,
                inner_r * 2.0,
            )
            start_rad = math.radians(cur_deg)
            end_rad = math.radians(cur_deg + span_deg)
            path.moveTo(
                slice_origin.x() + outer_r * math.cos(start_rad),
                slice_origin.y() - outer_r * math.sin(start_rad),
            )
            path.arcTo(outer_box, cur_deg, span_deg)
            path.lineTo(
                slice_origin.x() + inner_r * math.cos(end_rad),
                slice_origin.y() - inner_r * math.sin(end_rad),
            )
            path.arcTo(inner_box, cur_deg + span_deg, -span_deg)
            path.closeSubpath()
        else:
            path.moveTo(slice_origin)
            path.arcTo(outer_box, cur_deg, span_deg)
            path.closeSubpath()

        base_col = _point_color(ser, pt_idx) or _rgb_to_qcolor(
            None if len(pts) > 1 else ser.get("color_rgb"), pt_idx
        )
        is_hov = (
            hovered is not None
            and hovered.series_index == 0
            and hovered.point_index == pt_idx
        )
        fill_col = base_col.lighter(115) if is_hov else base_col
        painter.setBrush(fill_col)
        painter.setPen(QPen(QColor("#FFFFFF"), 1.6))
        painter.drawPath(path)

        mid_r = (outer_r + inner_r) * 0.52
        hit_pt = QPointF(
            slice_origin.x() + mid_r * math.cos(mid_rad),
            slice_origin.y() - mid_r * math.sin(mid_rad),
        )
        dl_txt = _data_label_text(ser, pt_idx, val, frac)
        if dl_txt:
            painter.setPen(QColor("#1F1F1F"))
            painter.drawText(
                QRectF(hit_pt.x() - 36.0, hit_pt.y() - 10.0, 72.0, 20.0),
                Qt.AlignmentFlag.AlignCenter,
                dl_txt,
            )

        targets.append(
            ChartHitTarget(
                series_index=0,
                point_index=pt_idx,
                series_name=ser_name,
                category=cat,
                value=val,
                bounds=path.boundingRect(),
                center=hit_pt,
                radius=max(10.0, (outer_r - inner_r) * 0.35),
                tooltip_text=f"{ser_name} ({cat}): {_format_num(val)} ({_format_num(frac, as_percent=True)})",
                polar_origin=slice_origin,
                inner_radius=inner_r,
                outer_radius=outer_r,
                start_deg=cur_deg,
                span_deg=span_deg,
            )
        )
        cur_deg += span_deg

    painter.restore()
    return targets


def _paint_radar(
    painter: QPainter,
    plot_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    targets: list[ChartHitTarget] = []
    series = snapshot.get("series") or []
    if not series:
        return targets
    n_cats = max((len(s.get("values") or []) for s in series), default=0)
    if n_cats < 3:
        n_cats = max(n_cats, 3)
    cats = (series[0].get("categories") or [])

    all_vals = [fv for s in series for v in (s.get("values") or []) if (fv := _finite_float(v)) is not None]
    vmin, vmax, step = _nice_axis_bounds(snapshot.get("y_axis"), all_vals, force_zero=True)
    span = max(vmax - vmin, 1e-9)

    radius = max(18.0, min(plot_rect.width(), plot_rect.height()) * 0.38)
    origin = plot_rect.center()
    ct = str(snapshot.get("chart_type", "radar"))
    is_filled = ct == "radar_filled"
    has_markers = ct == "radar_markers" or is_filled

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    ticks = _compute_ticks(vmin, vmax, step)

    # Grid rings
    grid_pen = QPen(QColor("#D9D9D9"), 1.0)
    painter.setPen(grid_pen)
    for t in ticks:
        frac = (t - vmin) / span
        r = radius * max(0.0, min(1.0, frac))
        if r <= 0.5:
            continue
        poly = QPainterPath()
        for k in range(n_cats):
            ang = math.radians(90.0 - (360.0 * k / n_cats))
            px = origin.x() + r * math.cos(ang)
            py = origin.y() - r * math.sin(ang)
            if k == 0:
                poly.moveTo(px, py)
            else:
                poly.lineTo(px, py)
        poly.closeSubpath()
        painter.drawPath(poly)

    # Spokes + labels
    lbl_font = _chart_font(9.0, font_scale)
    painter.setFont(lbl_font)
    for k in range(n_cats):
        ang = math.radians(90.0 - (360.0 * k / n_cats))
        ex = origin.x() + radius * math.cos(ang)
        ey = origin.y() - radius * math.sin(ang)
        painter.setPen(grid_pen)
        painter.drawLine(origin, QPointF(ex, ey))
        cat_txt = str(cats[k]) if k < len(cats) else str(k + 1)
        lx = origin.x() + (radius + 14.0) * math.cos(ang)
        ly = origin.y() - (radius + 14.0) * math.sin(ang)
        painter.setPen(QColor("#404040"))
        painter.drawText(QRectF(lx - 26.0, ly - 9.0, 52.0, 18.0), Qt.AlignmentFlag.AlignCenter, cat_txt)

    # Series polygons
    for s_idx, ser in enumerate(series):
        vals = ser.get("values") or []
        ser_cats = ser.get("categories") or cats
        ser_name = str(ser.get("name") or f"Series {s_idx+1}")
        col = _rgb_to_qcolor(ser.get("color_rgb"), s_idx)
        path = QPainterPath()
        pts_xy: list[tuple[int, str, float, QPointF]] = []
        for k in range(len(vals)):
            fv = _finite_float(vals[k])
            if fv is None:
                continue
            frac = max(0.0, min(1.0, (fv - vmin) / span))
            ang = math.radians(90.0 - (360.0 * k / n_cats))
            pt = QPointF(origin.x() + radius * frac * math.cos(ang), origin.y() - radius * frac * math.sin(ang))
            if not pts_xy:
                path.moveTo(pt)
            else:
                path.lineTo(pt)
            cat_txt = str(ser_cats[k]) if k < len(ser_cats) else str(k + 1)
            pts_xy.append((k, cat_txt, fv, pt))
        if len(pts_xy) >= 3:
            path.closeSubpath()
        if is_filled:
            painter.setBrush(_rgb_to_qcolor(ser.get("color_rgb"), s_idx, alpha=70))
        else:
            painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.setPen(QPen(col, 2.0))
        painter.drawPath(path)

        for k, cat_txt, fv, pt in pts_xy:
            is_hov = hovered is not None and hovered.series_index == s_idx and hovered.point_index == k
            if has_markers or is_hov:
                painter.setBrush(col.lighter(120) if is_hov else col)
                painter.setPen(QPen(QColor("#FFFFFF"), 1.0))
                r_dot = 4.5 if is_hov else 3.2
                painter.drawEllipse(pt, r_dot, r_dot)
            targets.append(
                ChartHitTarget(
                    series_index=s_idx,
                    point_index=k,
                    series_name=ser_name,
                    category=cat_txt,
                    value=fv,
                    bounds=QRectF(pt.x() - 6.0, pt.y() - 6.0, 12.0, 12.0),
                    center=pt,
                    radius=8.0,
                    tooltip_text=f"{ser_name} ({cat_txt}): {_format_num(fv)}",
                )
            )

    painter.restore()
    return targets


def _draw_trendlines(
    painter: QPainter,
    series_list: list[dict[str, Any]],
    map_point: Any,
    text_rect: QRectF,
    *,
    font_scale: float = 1.0,
) -> None:
    painter.save()
    eq_y = text_rect.top() + 4.0
    tl_font = _chart_font(9.0, font_scale)
    dev = painter.device()
    fm = QFontMetricsF(tl_font, dev) if dev is not None else QFontMetricsF(tl_font)
    for s_idx, ser in enumerate(series_list):
        is_sec = ser.get("axis_group") == "secondary"
        for tl in ser.get("trendlines") or []:
            pts = tl.get("points") or []
            if len(pts) < 2:
                continue
            col = _rgb_to_qcolor(tl.get("color_rgb") or ser.get("color_rgb"), s_idx)
            pen = QPen(col.darker(115), 1.5, Qt.PenStyle.DashLine)
            painter.setPen(pen)
            path = QPainterPath()
            started = False
            for x_val, y_val in pts:
                fx = _finite_float(x_val)
                fy = _finite_float(y_val)
                if fx is None or fy is None:
                    continue
                qpt = map_point(fx, fy, is_sec)
                if not started:
                    path.moveTo(qpt)
                    started = True
                else:
                    path.lineTo(qpt)
            if started:
                painter.setBrush(Qt.BrushStyle.NoBrush)
                painter.drawPath(path)

            lbl_parts: list[str] = []
            if tl.get("display_equation") and tl.get("equation"):
                lbl_parts.append(str(tl["equation"]))
            if tl.get("display_r_squared"):
                r2_txt = tl.get("r_squared_text")
                if r2_txt:
                    lbl_parts.append(str(r2_txt))
                else:
                    r2_val = _finite_float(tl.get("r_squared"))
                    lbl_parts.append(f"R² = {r2_val:.4f}" if r2_val is not None else "R² = #N/A")
            if lbl_parts:
                badge_txt = "  |  ".join(lbl_parts)
                painter.setFont(tl_font)
                bw = fm.horizontalAdvance(badge_txt) + 10.0
                bh = fm.height() + 4.0
                box = QRectF(max(text_rect.left() + 4.0, text_rect.right() - bw - 6.0), eq_y, bw, bh)
                painter.setBrush(QColor(255, 255, 255, 225))
                painter.setPen(QPen(col, 1.0))
                painter.drawRoundedRect(box, 3.0, 3.0)
                painter.setPen(QColor("#222222"))
                painter.drawText(box, Qt.AlignmentFlag.AlignCenter, badge_txt)
                eq_y += bh + 3.0
    painter.restore()


def _paint_scatter(
    painter: QPainter,
    area_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    targets: list[ChartHitTarget] = []
    series = snapshot.get("series") or []
    def _effective_xs(ser: dict[str, Any]) -> list[float | None]:
        xs = ser.get("x_values") or []
        ys = ser.get("values") or []
        if any(_finite_float(x) is not None for x in xs):
            return [_finite_float(x) for x in xs]
        return [float(i + 1) for i in range(len(ys))]

    x_vals_all = [
        fx
        for s in series
        for x, y in zip(_effective_xs(s), s.get("values") or [])
        if (fx := _finite_float(x)) is not None and _finite_float(y) is not None
    ]
    prim_y_vals = [
        y
        for s in series
        if s.get("axis_group") != "secondary"
        for y in _series_y_extents(s)
    ]
    sec_y_vals = [
        y
        for s in series
        if s.get("axis_group") == "secondary"
        for y in _series_y_extents(s)
    ]
    has_sec = bool(sec_y_vals) and (
        bool(snapshot.get("has_secondary_axis"))
        or any(s.get("axis_group") == "secondary" for s in series)
    )

    xmin, xmax, xstep = _nice_axis_bounds(snapshot.get("x_axis"), x_vals_all, force_zero=False)
    ymin, ymax, ystep = _nice_axis_bounds(snapshot.get("y_axis"), prim_y_vals, force_zero=False)
    s_ymin, s_ymax, s_ystep = (
        _nice_axis_bounds(snapshot.get("secondary_y_axis"), sec_y_vals, force_zero=False)
        if has_sec
        else (0.0, 1.0, 0.2)
    )

    left_m = 46.0
    right_m = 46.0 if has_sec else 14.0
    top_m = 10.0
    bot_m = 28.0
    plot = area_rect.adjusted(left_m, top_m, -right_m, -bot_m)
    if plot.width() < 20.0 or plot.height() < 20.0:
        return targets

    xspan = max(xmax - xmin, 1e-9)
    yspan = max(ymax - ymin, 1e-9)
    syspan = max(s_ymax - s_ymin, 1e-9)

    def to_px(x_val: float, y_val: float, secondary: bool = False) -> QPointF:
        px = plot.left() + ((x_val - xmin) / xspan) * plot.width()
        lo, sp = (s_ymin, syspan) if (secondary and has_sec) else (ymin, yspan)
        py = plot.bottom() - ((y_val - lo) / sp) * plot.height()
        return QPointF(px, py)

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    tick_font = _chart_font(9.0, font_scale)
    painter.setFont(tick_font)

    # Gridlines + Primary Y ticks
    for yt in _compute_ticks(ymin, ymax, ystep):
        py = plot.bottom() - ((yt - ymin) / yspan) * plot.height()
        painter.setPen(QPen(QColor("#D9D9D9"), 1.0))
        painter.drawLine(QPointF(plot.left(), py), QPointF(plot.right(), py))
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(area_rect.left() + 2.0, py - 9.0, left_m - 6.0, 18.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, _format_num(yt))

    # X ticks
    for xt in _compute_ticks(xmin, xmax, xstep):
        px = plot.left() + ((xt - xmin) / xspan) * plot.width()
        painter.setPen(QPen(QColor("#F0F0F0"), 1.0))
        painter.drawLine(QPointF(px, plot.top()), QPointF(px, plot.bottom()))
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(px - 24.0, plot.bottom() + 4.0, 48.0, 18.0), Qt.AlignmentFlag.AlignCenter, _format_num(xt))

    if has_sec:
        for syt in _compute_ticks(s_ymin, s_ymax, s_ystep):
            py = plot.bottom() - ((syt - s_ymin) / syspan) * plot.height()
            painter.setPen(QColor("#595959"))
            painter.drawText(QRectF(plot.right() + 4.0, py - 9.0, right_m - 6.0, 18.0), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, _format_num(syt))

    painter.setPen(QPen(QColor("#8C8C8C"), 1.0))
    painter.drawLine(QPointF(plot.left(), plot.top()), QPointF(plot.left(), plot.bottom()))
    painter.drawLine(QPointF(plot.left(), plot.bottom()), QPointF(plot.right(), plot.bottom()))
    if has_sec:
        painter.drawLine(QPointF(plot.right(), plot.top()), QPointF(plot.right(), plot.bottom()))

    ct = str(snapshot.get("chart_type", "xy_scatter"))
    for s_idx, ser in enumerate(series):
        sct = str(ser.get("chart_type") or ct)
        is_sec = ser.get("axis_group") == "secondary"
        col = _rgb_to_qcolor(ser.get("color_rgb"), s_idx)
        ser_name = str(ser.get("name") or f"Series {s_idx+1}")
        draw_line = ("lines" in sct) or ("smooth" in sct)
        is_smooth = bool(ser.get("smooth")) or ("smooth" in sct)
        draw_markers = "no_markers" not in sct

        xs = _effective_xs(ser)
        ys = ser.get("values") or []
        cats_list = ser.get("categories") or []
        pts: list[tuple[int, float, float, QPointF]] = []
        for idx, (xv, yv) in enumerate(zip(xs, ys)):
            fx = _finite_float(xv)
            fy = _finite_float(yv)
            if fx is None or fy is None:
                continue
            pts.append((idx, fx, fy, to_px(fx, fy, is_sec)))

        if draw_line and len(pts) >= 2:
            path = QPainterPath(pts[0][3])
            if is_smooth and len(pts) >= 3:
                for i in range(len(pts) - 1):
                    p0 = pts[max(0, i - 1)][3]
                    p1 = pts[i][3]
                    p2 = pts[i + 1][3]
                    p3 = pts[min(len(pts) - 1, i + 2)][3]
                    c1 = QPointF(p1.x() + (p2.x() - p0.x()) / 6.0, p1.y() + (p2.y() - p0.y()) / 6.0)
                    c2 = QPointF(p2.x() - (p3.x() - p1.x()) / 6.0, p2.y() - (p3.y() - p1.y()) / 6.0)
                    path.cubicTo(c1, c2, p2)
            else:
                for _, _, _, qpt in pts[1:]:
                    path.lineTo(qpt)
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.setPen(QPen(col, 2.0))
            painter.drawPath(path)

        for idx, fx, fy, qpt in pts:
            _draw_error_bars_for_point(
                painter,
                qpt.x(),
                qpt.y(),
                fy,
                ser,
                idx,
                lambda v, sec=is_sec: to_px(fx, v, sec).y(),
                is_sec,
                col,
                horiz=False,
            )
            is_hov = hovered is not None and hovered.series_index == s_idx and hovered.point_index == idx
            if draw_markers or is_hov:
                painter.setBrush(col.lighter(120) if is_hov else col)
                painter.setPen(QPen(QColor("#FFFFFF"), 1.0))
                r = 4.5 if is_hov else 3.3
                painter.drawEllipse(qpt, r, r)
            dl_txt = _data_label_text(ser, idx, fy)
            if dl_txt:
                _draw_positioned_label(painter, qpt.x(), qpt.y(), dl_txt, ser)
            targets.append(
                ChartHitTarget(
                    series_index=s_idx,
                    point_index=idx,
                    series_name=ser_name,
                    category=_format_num(fx),
                    value=fy,
                    bounds=QRectF(qpt.x() - 6.0, qpt.y() - 6.0, 12.0, 12.0),
                    center=qpt,
                    radius=8.0,
                    tooltip_text=f"{ser_name} ({_format_num(fx)}, {_format_num(fy)})",
                )
            )

    _draw_trendlines(painter, series, lambda x, y, is_sec=False: to_px(x, y, is_sec), plot, font_scale=font_scale)
    painter.restore()
    return targets


def _paint_waterfall(
    painter: QPainter,
    area_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    targets: list[ChartHitTarget] = []
    series = snapshot.get("series") or []
    if not series:
        return targets
    ser = series[0]
    steps = ser.get("waterfall_steps") or []
    if not steps:
        return _paint_cartesian(painter, area_rect, snapshot, hovered=hovered, font_scale=font_scale)

    vals = [
        fv
        for st in steps
        for key in ("start", "end")
        if (fv := _finite_float(st.get(key, 0.0))) is not None
    ]
    ymin, ymax, ystep = _nice_axis_bounds(snapshot.get("y_axis"), vals, force_zero=True)
    left_m, right_m, top_m, bot_m = 46.0, 14.0, 10.0, 28.0
    plot = area_rect.adjusted(left_m, top_m, -right_m, -bot_m)
    if plot.width() < 20.0 or plot.height() < 20.0:
        return targets
    yspan = max(ymax - ymin, 1e-9)

    def y_to_px(v: float) -> float:
        return plot.bottom() - ((v - ymin) / yspan) * plot.height()

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setFont(_chart_font(9.0, font_scale))

    for yt in _compute_ticks(ymin, ymax, ystep):
        py = y_to_px(yt)
        painter.setPen(QPen(QColor("#D9D9D9"), 1.0))
        painter.drawLine(QPointF(plot.left(), py), QPointF(plot.right(), py))
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(area_rect.left() + 2.0, py - 9.0, left_m - 6.0, 18.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, _format_num(yt))

    zero_y = y_to_px(0.0) if ymin <= 0.0 <= ymax else plot.bottom()
    painter.setPen(QPen(QColor("#8C8C8C"), 1.0))
    painter.drawLine(QPointF(plot.left(), plot.top()), QPointF(plot.left(), plot.bottom()))
    painter.drawLine(QPointF(plot.left(), zero_y), QPointF(plot.right(), zero_y))

    n = len(steps)
    slot_w = plot.width() / max(n, 1)
    bar_w = max(6.0, slot_w * 0.58)
    ser_name = str(ser.get("name") or "Waterfall")
    prev_end_px: float | None = None
    prev_right_x: float | None = None

    for idx, st in enumerate(steps):
        start_v = _finite_float(st.get("start", 0.0))
        end_v = _finite_float(st.get("end", 0.0))
        if start_v is None:
            start_v = 0.0
        if end_v is None:
            end_v = 0.0
        raw_v = _finite_float(st.get("value", end_v))
        if raw_v is None:
            raw_v = end_v
        cat = str(st.get("category", idx + 1))
        kind = str(st.get("kind", "increase"))
        is_total = bool(st.get("is_total")) or kind == "total"

        bx = plot.left() + idx * slot_w + (slot_w - bar_w) / 2.0
        y_a = y_to_px(0.0 if is_total else start_v)
        y_b = y_to_px(end_v)
        top_y = min(y_a, y_b)
        h = max(2.0, abs(y_b - y_a))
        bar_rect = QRectF(bx, top_y, bar_w, h)

        if is_total:
            col = _rgb_to_qcolor(WATERFALL_TOT_COLOR)
        elif kind == "decrease" or end_v < start_v:
            col = _rgb_to_qcolor(WATERFALL_DEC_COLOR)
        else:
            col = _rgb_to_qcolor(WATERFALL_INC_COLOR)

        if prev_end_px is not None and prev_right_x is not None:
            painter.setPen(QPen(QColor("#8C8C8C"), 1.0, Qt.PenStyle.DotLine))
            conn_y = y_to_px(start_v) if not is_total else prev_end_px
            painter.drawLine(QPointF(prev_right_x, prev_end_px), QPointF(bx, conn_y))

        is_hov = hovered is not None and hovered.series_index == 0 and hovered.point_index == idx
        painter.setBrush(col.lighter(115) if is_hov else col)
        painter.setPen(QPen(col.darker(115), 1.0))
        painter.drawRect(bar_rect)

        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(plot.left() + idx * slot_w, plot.bottom() + 4.0, slot_w, 18.0), Qt.AlignmentFlag.AlignCenter, cat)

        dl_txt = _data_label_text(ser, idx, raw_v)
        if dl_txt:
            painter.setPen(QColor("#222222"))
            painter.drawText(QRectF(bx - 12.0, top_y - 16.0, bar_w + 24.0, 14.0), Qt.AlignmentFlag.AlignCenter, dl_txt)

        targets.append(
            ChartHitTarget(
                series_index=0,
                point_index=idx,
                series_name=ser_name,
                category=cat,
                value=raw_v,
                bounds=bar_rect,
                center=bar_rect.center(),
                radius=max(6.0, bar_w / 2.0),
                tooltip_text=f"{cat}: {_format_num(raw_v)} (Total: {_format_num(end_v)})",
            )
        )
        prev_end_px = y_b
        prev_right_x = bx + bar_w

    painter.restore()
    return targets


def _paint_cartesian(
    painter: QPainter,
    area_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    targets: list[ChartHitTarget] = []
    series = snapshot.get("series") or []
    if not series:
        return targets

    base_ct = str(snapshot.get("chart_type", "column_clustered"))
    horiz = _is_horizontal_bar(base_ct)
    n_cats = max((len(s.get("values") or []) for s in series), default=0)
    if n_cats == 0:
        return targets
    cats = (series[0].get("categories") or [])

    def val_series_domain(axis_group: str) -> tuple[list[float], bool]:
        matching = [
            (i, s)
            for i, s in enumerate(series)
            if (s.get("axis_group") or "primary") == axis_group
        ]
        if not matching:
            return [], False
        stacked_100 = any(_is_stacked_100(str(s.get("chart_type") or base_ct)) for _, s in matching)
        if stacked_100:
            return [0.0, 1.0], True
        vals: list[float] = []
        stacked_series = [(i, s) for i, s in matching if _is_stacked(str(s.get("chart_type") or base_ct))]
        if stacked_series:
            for c_idx in range(n_cats):
                pos_sum = 0.0
                neg_sum = 0.0
                for _, s in stacked_series:
                    raw = s.get("values") or []
                    if c_idx < len(raw):
                        v = _finite_float(raw[c_idx])
                        if v is not None:
                            if v >= 0.0:
                                pos_sum += v
                            else:
                                neg_sum += v
                vals.extend([pos_sum, neg_sum])
        for _, s in matching:
            if not _is_stacked(str(s.get("chart_type") or base_ct)):
                vals.extend(_series_y_extents(s))
        return vals, False

    prim_vals, prim_pct = val_series_domain("primary")
    sec_vals, sec_pct = val_series_domain("secondary")
    has_sec = bool(sec_vals) and not horiz
    ymin, ymax, ystep = _nice_axis_bounds(snapshot.get("y_axis"), prim_vals, force_zero=True, as_percent=prim_pct)
    s_ymin, s_ymax, s_ystep = (
        _nice_axis_bounds(snapshot.get("secondary_y_axis"), sec_vals, force_zero=True, as_percent=sec_pct)
        if has_sec
        else (0.0, 1.0, 0.2)
    )

    y_title = str((snapshot.get("y_axis") or {}).get("title") or "").strip()
    x_title = str((snapshot.get("x_axis") or {}).get("title") or "").strip()
    sec_y_title = str((snapshot.get("secondary_y_axis") or {}).get("title") or "").strip()

    # The labels beside the plot take the width that they need, up to a third of the chart.
    fm_labels = QFontMetricsF(_chart_font(9.0, font_scale), painter.device())
    beside = (
        [str(c) for c in cats]
        if horiz
        else [_format_axis_tick(v, snapshot.get("y_axis"), as_percent=prim_pct) for v in _compute_ticks(ymin, ymax, ystep)]
    )
    label_w = min(area_rect.width() / 3.0, max((fm_labels.horizontalAdvance(t) for t in beside), default=20.0) + 14.0)
    left_m = label_w + (14.0 if y_title else 0.0)
    right_m = (46.0 if has_sec else 6.0) + (14.0 if (has_sec and sec_y_title) else 0.0)
    top_m = 10.0
    bot_m = 28.0 + (14.0 if x_title else 0.0)
    plot = area_rect.adjusted(left_m, top_m, -right_m, -bot_m)
    if plot.width() < 20.0 or plot.height() < 20.0:
        return targets

    yspan = max(ymax - ymin, 1e-9)
    syspan = max(s_ymax - s_ymin, 1e-9)

    def val_to_pos(v: float, secondary: bool = False) -> float:
        if horiz:
            return plot.left() + ((v - ymin) / yspan) * plot.width()
        lo, sp = (s_ymin, syspan) if (secondary and has_sec) else (ymin, yspan)
        return plot.bottom() - ((v - lo) / sp) * plot.height()

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setFont(_chart_font(9.0, font_scale))

    y_ax_snap = snapshot.get("y_axis")
    sec_y_ax_snap = snapshot.get("secondary_y_axis")
    x_tick_pad = 14.0 if x_title else 0.0

    # Gridlines & Value Axis Ticks
    y_spec, x_spec = snapshot.get("y_axis") or {}, snapshot.get("x_axis") or {}
    lined, labelled = y_spec.get("major_gridlines") is not False, y_spec.get("visible") is not False
    ticks = _compute_ticks(ymin, ymax, ystep)
    for vt in ticks:
        if horiz:
            px = val_to_pos(vt)
            painter.setPen(QPen(QColor("#D9D9D9"), 1.0))
            if lined:
                painter.drawLine(QPointF(px, plot.top()), QPointF(px, plot.bottom()))
            painter.setPen(QColor("#595959"))
            if labelled:
                painter.drawText(QRectF(px - 22.0, plot.bottom() + 4.0, 44.0, 18.0), Qt.AlignmentFlag.AlignCenter, _format_axis_tick(vt, y_ax_snap, as_percent=prim_pct))
        else:
            py = val_to_pos(vt, False)
            painter.setPen(QPen(QColor("#D9D9D9"), 1.0))
            if lined:
                painter.drawLine(QPointF(plot.left(), py), QPointF(plot.right(), py))
            painter.setPen(QColor("#595959"))
            lbl_left = area_rect.left() + (16.0 if y_title else 2.0)
            lbl_w = max(20.0, plot.left() - lbl_left - 8.0)
            if labelled:
                painter.drawText(QRectF(lbl_left, py - 9.0, lbl_w, 18.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, _format_axis_tick(vt, y_ax_snap, as_percent=prim_pct))

    if has_sec:
        sec_lbl_w = max(20.0, area_rect.right() - (16.0 if sec_y_title else 2.0) - (plot.right() + 4.0))
        for svt in _compute_ticks(s_ymin, s_ymax, s_ystep):
            py = val_to_pos(svt, True)
            painter.setPen(QColor("#595959"))
            painter.drawText(QRectF(plot.right() + 4.0, py - 9.0, sec_lbl_w, 18.0), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, _format_axis_tick(svt, sec_y_ax_snap, as_percent=sec_pct))

    if x_title:
        painter.setFont(_chart_font(10.0, font_scale))
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(plot.left(), area_rect.bottom() - 16.0, plot.width(), 14.0), Qt.AlignmentFlag.AlignCenter, x_title)
        painter.setFont(_chart_font(9.0, font_scale))
    if y_title:
        painter.save()
        painter.setFont(_chart_font(10.0, font_scale))
        painter.setPen(QColor("#595959"))
        painter.translate(area_rect.left() + 10.0, plot.center().y())
        painter.rotate(-90.0)
        painter.drawText(QRectF(-plot.height() / 2.0, -8.0, plot.height(), 16.0), Qt.AlignmentFlag.AlignCenter, y_title)
        painter.restore()
    if has_sec and sec_y_title:
        painter.save()
        painter.setFont(_chart_font(10.0, font_scale))
        painter.setPen(QColor("#595959"))
        painter.translate(area_rect.right() - 8.0, plot.center().y())
        painter.rotate(-90.0)
        painter.drawText(QRectF(-plot.height() / 2.0, -8.0, plot.height(), 16.0), Qt.AlignmentFlag.AlignCenter, sec_y_title)
        painter.restore()
    del x_tick_pad

    # Category labels
    slot = (plot.height() if horiz else plot.width()) / max(n_cats, 1)
    # Excel stacks the categories of lying bars from the bottom up; a reversed axis turns either way round.
    turned = bool((snapshot.get("x_axis") or {}).get("reversed")) != horiz

    def place(idx: int) -> int:
        """Slot of a category, counted from the left or from the top."""
        return n_cats - 1 - idx if turned else idx

    for c_idx in range(n_cats if x_spec.get("visible") is not False else 0):
        cat_txt = str(cats[c_idx]) if c_idx < len(cats) else str(c_idx + 1)
        painter.setPen(QColor("#595959"))
        if horiz:
            cy = plot.top() + place(c_idx) * slot
            cat_w = label_w - 10.0
            painter.drawText(
                QRectF(plot.left() - label_w + 2.0, cy, cat_w, slot),
                Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter,
                fm_labels.elidedText(cat_txt, Qt.TextElideMode.ElideRight, cat_w),
            )
        else:
            cx = plot.left() + place(c_idx) * slot
            painter.drawText(QRectF(cx, plot.bottom() + 4.0, slot, 18.0), Qt.AlignmentFlag.AlignCenter, cat_txt)

    # Only the category axis has a line of its own
    painter.setPen(QPen(QColor("#D9D9D9"), 1.0))
    if horiz:
        zx = val_to_pos(0.0) if ymin <= 0.0 <= ymax else plot.left()
        painter.drawLine(QPointF(zx, plot.top()), QPointF(zx, plot.bottom()))
    else:
        zy = val_to_pos(0.0, False) if ymin <= 0.0 <= ymax else plot.bottom()
        painter.drawLine(QPointF(plot.left(), zy), QPointF(plot.right(), zy))

    # Group bars vs areas vs lines
    clustered_bar_series = [
        (i, s)
        for i, s in enumerate(series)
        if (str(s.get("chart_type") or base_ct).startswith("column_") or str(s.get("chart_type") or base_ct).startswith("bar_"))
        and not _is_stacked(str(s.get("chart_type") or base_ct))
    ]
    stacked_bar_series = [
        (i, s)
        for i, s in enumerate(series)
        if (str(s.get("chart_type") or base_ct).startswith("column_") or str(s.get("chart_type") or base_ct).startswith("bar_"))
        and _is_stacked(str(s.get("chart_type") or base_ct))
    ]
    area_series = [
        (i, s) for i, s in enumerate(series) if str(s.get("chart_type") or base_ct).startswith("area")
    ]
    line_series = [
        (i, s) for i, s in enumerate(series) if str(s.get("chart_type") or base_ct).startswith("line")
    ]

    # 1. Area series (drawn first underneath bars/lines)
    stack_pos_area = [0.0] * n_cats
    stack_neg_area = [0.0] * n_cats
    for s_idx, ser in area_series:
        sct = str(ser.get("chart_type") or base_ct)
        is_sec = ser.get("axis_group") == "secondary"
        col = _rgb_to_qcolor(ser.get("color_rgb"), s_idx)
        fill_col = _rgb_to_qcolor(ser.get("color_rgb"), s_idx, alpha=135)
        ser_name = str(ser.get("name") or f"Series {s_idx+1}")
        ser_cats = ser.get("categories") or cats
        use_pct = _is_stacked_100(sct)
        arr = (ser.get("pct_values") if use_pct else ser.get("values")) or []
        raw_arr = ser.get("values") or []
        stacked = _is_stacked(sct)

        top_pts: list[tuple[int, str, float, QPointF, float]] = []
        base_pts: list[QPointF] = []
        for c_idx in range(min(n_cats, len(arr))):
            fv = _finite_float(arr[c_idx])
            if fv is None:
                continue
            if use_pct:
                fv = fv / 100.0
            cx = plot.left() + (place(c_idx) + 0.5) * slot
            if stacked:
                base_v = stack_pos_area[c_idx] if fv >= 0.0 else stack_neg_area[c_idx]
                top_v = base_v + fv
                if fv >= 0.0:
                    stack_pos_area[c_idx] = top_v
                else:
                    stack_neg_area[c_idx] = top_v
            else:
                base_v = 0.0 if ymin <= 0.0 <= ymax else ymin
                top_v = fv
            raw_disp = _finite_float(raw_arr[c_idx]) if c_idx < len(raw_arr) else None
            disp_v = raw_disp if raw_disp is not None else fv
            top_pts.append((c_idx, str(ser_cats[c_idx]) if c_idx < len(ser_cats) else str(c_idx + 1), disp_v, QPointF(cx, val_to_pos(top_v, is_sec)), fv))
            base_pts.append(QPointF(cx, val_to_pos(base_v, is_sec)))

        if top_pts:
            poly = QPainterPath(top_pts[0][3])
            for _, _, _, pt, _ in top_pts[1:]:
                poly.lineTo(pt)
            for bpt in reversed(base_pts):
                poly.lineTo(bpt)
            poly.closeSubpath()
            painter.setBrush(fill_col)
            painter.setPen(QPen(col, 1.5))
            painter.drawPath(poly)
            for c_idx, cat_txt, disp_v, pt, pct_v in top_pts:
                targets.append(
                    ChartHitTarget(
                        series_index=s_idx,
                        point_index=c_idx,
                        series_name=ser_name,
                        category=cat_txt,
                        value=disp_v,
                        bounds=QRectF(pt.x() - 6.0, pt.y() - 6.0, 12.0, 12.0),
                        center=pt,
                        radius=8.0,
                        tooltip_text=f"{ser_name} ({cat_txt}): {_format_num(disp_v)}",
                    )
                )

    # Space between the categories, as a part of the width of one column.
    raw_gap = snapshot.get("gap_width_pct")
    gap = max(0.0, min(5.0, float(150.0 if raw_gap is None else raw_gap) / 100.0))

    # 2. Stacked Column / Bar series
    if stacked_bar_series:
        bar_th = max(2.0, slot / (1.0 + gap))
        for group_key in ("primary", "secondary"):
            g_list = [(i, s) for i, s in stacked_bar_series if (s.get("axis_group") or "primary") == group_key]
            if not g_list:
                continue
            is_sec = group_key == "secondary"
            s_pos = [0.0] * n_cats
            s_neg = [0.0] * n_cats
            for s_idx, ser in g_list:
                sct = str(ser.get("chart_type") or base_ct)
                use_pct = _is_stacked_100(sct)
                arr = (ser.get("pct_values") if use_pct else ser.get("values")) or []
                raw_arr = ser.get("values") or []
                col = _rgb_to_qcolor(ser.get("color_rgb"), s_idx)
                ser_name = str(ser.get("name") or f"Series {s_idx+1}")
                ser_cats = ser.get("categories") or cats
                for c_idx in range(min(n_cats, len(arr))):
                    fv = _finite_float(arr[c_idx])
                    if fv is None:
                        continue
                    if use_pct:
                        fv = fv / 100.0
                    b_v = s_pos[c_idx] if fv >= 0.0 else s_neg[c_idx]
                    e_v = b_v + fv
                    if fv >= 0.0:
                        s_pos[c_idx] = e_v
                    else:
                        s_neg[c_idx] = e_v
                    p0 = val_to_pos(b_v, is_sec)
                    p1 = val_to_pos(e_v, is_sec)
                    if horiz:
                        rect_b = QRectF(min(p0, p1), plot.top() + place(c_idx) * slot + (slot - bar_th) / 2.0, max(2.0, abs(p1 - p0)), bar_th)
                    else:
                        rect_b = QRectF(plot.left() + place(c_idx) * slot + (slot - bar_th) / 2.0, min(p0, p1), bar_th, max(2.0, abs(p1 - p0)))
                    is_hov = hovered is not None and hovered.series_index == s_idx and hovered.point_index == c_idx
                    bar_col = _point_color(ser, c_idx) or col
                    painter.setBrush(bar_col.lighter(115) if is_hov else bar_col)
                    painter.setPen(Qt.PenStyle.NoPen)
                    painter.drawRect(rect_b)
                    raw_disp = _finite_float(raw_arr[c_idx]) if c_idx < len(raw_arr) else None
                    disp_v = raw_disp if raw_disp is not None else fv
                    cat_txt = str(ser_cats[c_idx]) if c_idx < len(ser_cats) else str(c_idx + 1)
                    dl_txt = _data_label_text(ser, c_idx, disp_v, fv if use_pct else None)
                    if dl_txt:
                        painter.setPen(QColor("#FFFFFF") if rect_b.height() >= 14.0 else QColor("#222222"))
                        painter.drawText(rect_b, Qt.AlignmentFlag.AlignCenter, dl_txt)
                    targets.append(
                        ChartHitTarget(
                            series_index=s_idx,
                            point_index=c_idx,
                            series_name=ser_name,
                            category=cat_txt,
                            value=disp_v,
                            bounds=rect_b,
                            center=rect_b.center(),
                            radius=max(6.0, min(rect_b.width(), rect_b.height()) / 2.0),
                            tooltip_text=f"{ser_name} ({cat_txt}): {_format_num(disp_v)}",
                        )
                    )

    # 3. Clustered Column / Bar series
    n_cl = len(clustered_bar_series)
    if n_cl > 0:
        # Overlapping columns share a part of their width; negative values keep them apart.
        shared = max(-1.0, min(1.0, float(snapshot.get("overlap_pct") or 0.0) / 100.0))
        bar_th = slot / (n_cl - (n_cl - 1) * shared + gap)
        inner_pad = bar_th * gap * 0.5
        each_th = bar_th * (1.0 - shared)
        bar_th = max(2.0, bar_th - (0.0 if shared > 0.0 else 1.0))
        for cl_pos, (s_idx, ser) in enumerate(clustered_bar_series):
            is_sec = ser.get("axis_group") == "secondary"
            col = _rgb_to_qcolor(ser.get("color_rgb"), s_idx)
            ser_name = str(ser.get("name") or f"Series {s_idx+1}")
            ser_cats = ser.get("categories") or cats
            vals = ser.get("values") or []
            for c_idx in range(min(n_cats, len(vals))):
                fv = _finite_float(vals[c_idx])
                if fv is None:
                    continue
                base_pos = val_to_pos(0.0, is_sec)
                tip_pos = val_to_pos(fv, is_sec)
                if horiz:
                    by = plot.top() + place(c_idx) * slot + inner_pad + (n_cl - 1 - cl_pos if turned else cl_pos) * each_th
                    rect_b = QRectF(min(base_pos, tip_pos), by, max(2.0, abs(tip_pos - base_pos)), bar_th)
                else:
                    bx = plot.left() + place(c_idx) * slot + inner_pad + (n_cl - 1 - cl_pos if turned else cl_pos) * each_th
                    rect_b = QRectF(bx, min(base_pos, tip_pos), bar_th, max(2.0, abs(tip_pos - base_pos)))
                is_hov = hovered is not None and hovered.series_index == s_idx and hovered.point_index == c_idx
                bar_col = _point_color(ser, c_idx) or col
                painter.setBrush(bar_col.lighter(115) if is_hov else bar_col)
                painter.setPen(Qt.PenStyle.NoPen)
                painter.drawRect(rect_b)
                _draw_error_bars_for_point(
                    painter,
                    rect_b.center().x(),
                    rect_b.center().y(),
                    fv,
                    ser,
                    c_idx,
                    val_to_pos,
                    is_sec,
                    col,
                    horiz=horiz,
                )
                cat_txt = str(ser_cats[c_idx]) if c_idx < len(ser_cats) else str(c_idx + 1)
                dl_txt = _data_label_text(ser, c_idx, fv)
                if dl_txt:
                    _draw_positioned_label(painter, rect_b.center().x(), rect_b.top(), dl_txt, ser, bar_rect=rect_b)
                targets.append(
                    ChartHitTarget(
                        series_index=s_idx,
                        point_index=c_idx,
                        series_name=ser_name,
                        category=cat_txt,
                        value=fv,
                        bounds=rect_b,
                        center=rect_b.center(),
                        radius=max(6.0, min(rect_b.width(), rect_b.height()) / 2.0),
                        tooltip_text=f"{ser_name} ({cat_txt}): {_format_num(fv)}",
                    )
                )

    # 4. Line series (drawn last so Combo line sits cleanly atop columns)
    stack_pos_line = [0.0] * n_cats
    stack_neg_line = [0.0] * n_cats
    for s_idx, ser in line_series:
        sct = str(ser.get("chart_type") or base_ct)
        is_sec = ser.get("axis_group") == "secondary"
        col = _rgb_to_qcolor(ser.get("color_rgb"), s_idx)
        ser_name = str(ser.get("name") or f"Series {s_idx+1}")
        ser_cats = ser.get("categories") or cats
        use_pct = _is_stacked_100(sct)
        arr = (ser.get("pct_values") if use_pct else ser.get("values")) or []
        raw_arr = ser.get("values") or []
        stacked = _is_stacked(sct)
        has_markers = ("markers" in sct) or (str(ser.get("marker_style") or "none") != "none")
        interp = str(snapshot.get("display_blanks_as", "not_plotted")) == "interpolated"

        path = QPainterPath()
        started = False
        pts_info: list[tuple[int, str, float, QPointF]] = []
        for c_idx in range(min(n_cats, len(arr))):
            fv = _finite_float(arr[c_idx])
            if fv is None:
                if not interp:
                    started = False
                continue
            if use_pct:
                fv = fv / 100.0
            plot_v = fv
            if stacked:
                b_v = stack_pos_line[c_idx] if fv >= 0.0 else stack_neg_line[c_idx]
                plot_v = b_v + fv
                if fv >= 0.0:
                    stack_pos_line[c_idx] = plot_v
                else:
                    stack_neg_line[c_idx] = plot_v
            if horiz:
                qpt = QPointF(val_to_pos(plot_v, is_sec), plot.top() + (place(c_idx) + 0.5) * slot)
            else:
                qpt = QPointF(plot.left() + (place(c_idx) + 0.5) * slot, val_to_pos(plot_v, is_sec))
            if not started:
                path.moveTo(qpt)
                started = True
            else:
                path.lineTo(qpt)
            raw_fv = _finite_float(raw_arr[c_idx]) if c_idx < len(raw_arr) else None
            disp_v = raw_fv if raw_fv is not None else fv
            cat_txt = str(ser_cats[c_idx]) if c_idx < len(ser_cats) else str(c_idx + 1)
            pts_info.append((c_idx, cat_txt, disp_v, qpt))

        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.setPen(QPen(col, 3.0, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
        painter.drawPath(path)

        for c_idx, cat_txt, disp_v, qpt in pts_info:
            _draw_error_bars_for_point(
                painter,
                qpt.x(),
                qpt.y(),
                disp_v,
                ser,
                c_idx,
                val_to_pos,
                is_sec,
                col,
                horiz=horiz,
            )
            is_hov = hovered is not None and hovered.series_index == s_idx and hovered.point_index == c_idx
            if has_markers or is_hov:
                painter.setBrush(col.lighter(120) if is_hov else col)
                painter.setPen(QPen(QColor("#FFFFFF"), 1.0))
                r = 4.8 if is_hov else 3.5
                painter.drawEllipse(qpt, r, r)
            dl_txt = _data_label_text(ser, c_idx, disp_v)
            if dl_txt:
                _draw_positioned_label(painter, qpt.x(), qpt.y(), dl_txt, ser)
            targets.append(
                ChartHitTarget(
                    series_index=s_idx,
                    point_index=c_idx,
                    series_name=ser_name,
                    category=cat_txt,
                    value=disp_v,
                    bounds=QRectF(qpt.x() - 6.0, qpt.y() - 6.0, 12.0, 12.0),
                    center=qpt,
                    radius=8.0,
                    tooltip_text=f"{ser_name} ({cat_txt}): {_format_num(disp_v)}",
                )
            )

    # Trendlines (1-based category X indices)
    def cat_trend_map(xv: float, yv: float, is_sec: bool = False) -> QPointF:
        if turned:
            xv = n_cats + 1 - xv
        if horiz:
            return QPointF(val_to_pos(yv, is_sec), plot.top() + (xv - 0.5) * slot)
        return QPointF(plot.left() + (xv - 0.5) * slot, val_to_pos(yv, is_sec))

    _draw_trendlines(painter, series, cat_trend_map, plot, font_scale=font_scale)
    painter.restore()
    return targets


def _paint_treemap(
    painter: QPainter,
    area_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    targets: list[ChartHitTarget] = []
    series = snapshot.get("series") or []
    if not series:
        return targets
    ser = series[0]
    ser_name = str(ser.get("name") or "Series 1")
    cats = ser.get("categories") or []
    vals = ser.get("values") or []
    items: list[tuple[int, str, float]] = []
    for idx, v in enumerate(vals):
        fv = _finite_float(v)
        if fv is None or fv <= 0.0:
            continue
        cat = str(cats[idx]) if idx < len(cats) and cats[idx] else f"Item {idx + 1}"
        items.append((idx, cat, fv))
    if not items:
        return targets

    items.sort(key=lambda it: it[2], reverse=True)
    total = sum(it[2] for it in items)
    bounds = area_rect.adjusted(6.0, 6.0, -6.0, -6.0)
    if bounds.width() < 16.0 or bounds.height() < 16.0:
        return targets

    rects_out: list[tuple[int, str, float, QRectF]] = []

    def _split_recursive(chunk: list[tuple[int, str, float]], rect: QRectF) -> None:
        if not chunk:
            return
        if len(chunk) == 1:
            rects_out.append((chunk[0][0], chunk[0][1], chunk[0][2], rect))
            return
        chunk_sum = sum(c[2] for c in chunk)
        if chunk_sum <= 0.0:
            return
        half = chunk_sum * 0.5
        acc = 0.0
        cut = 1
        for i, item in enumerate(chunk[:-1]):
            acc += item[2]
            if acc >= half:
                cut = i + 1
                break
            cut = i + 1
        left_part = chunk[:cut]
        right_part = chunk[cut:]
        ratio = max(0.05, min(0.95, sum(c[2] for c in left_part) / chunk_sum))
        if rect.width() >= rect.height():
            lw = rect.width() * ratio
            _split_recursive(left_part, QRectF(rect.left(), rect.top(), lw, rect.height()))
            _split_recursive(right_part, QRectF(rect.left() + lw, rect.top(), rect.width() - lw, rect.height()))
        else:
            lh = rect.height() * ratio
            _split_recursive(left_part, QRectF(rect.left(), rect.top(), rect.width(), lh))
            _split_recursive(right_part, QRectF(rect.left(), rect.top() + lh, rect.width(), rect.height() - lh))

    _split_recursive(items, bounds)
    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setFont(_chart_font(9.0, font_scale))
    for order_idx, (pt_idx, cat, val, r) in enumerate(rects_out):
        col = _rgb_to_qcolor(None, order_idx)
        is_hov = hovered is not None and hovered.series_index == 0 and hovered.point_index == pt_idx
        painter.setBrush(col.lighter(115) if is_hov else col)
        painter.setPen(QPen(QColor("#4338CA" if is_hov else "#FFFFFF"), 2.0 if is_hov else 1.5))
        draw_r = r.adjusted(1.0, 1.0, -1.0, -1.0)
        painter.drawRect(draw_r)
        pct = (val / total * 100.0) if total > 0 else 0.0
        if draw_r.width() >= 42.0 and draw_r.height() >= 22.0:
            painter.setPen(QColor("#FFFFFF"))
            lbl = f"{cat}\n{_format_num(val)}" if draw_r.height() >= 34.0 else cat
            painter.drawText(draw_r.adjusted(4.0, 2.0, -4.0, -2.0), Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, lbl)
        targets.append(
            ChartHitTarget(
                series_index=0,
                point_index=pt_idx,
                series_name=ser_name,
                category=cat,
                value=val,
                bounds=draw_r,
                center=draw_r.center(),
                radius=max(6.0, min(draw_r.width(), draw_r.height()) / 2.0),
                tooltip_text=f"{cat}: {_format_num(val)} ({pct:.1f}%)",
            )
        )
    painter.restore()
    return targets


def _paint_sunburst(
    painter: QPainter,
    area_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    targets: list[ChartHitTarget] = []
    series = snapshot.get("series") or []
    if not series:
        return targets
    ser = series[0]
    ser_name = str(ser.get("name") or "Series 1")
    cats = ser.get("categories") or []
    vals = ser.get("values") or []

    leaves: list[tuple[int, str, str, float]] = []
    for idx, v in enumerate(vals):
        fv = _finite_float(v)
        if fv is None or fv <= 0.0:
            continue
        raw_cat = str(cats[idx]) if idx < len(cats) and cats[idx] else f"Item {idx + 1}"
        if "/" in raw_cat or "|" in raw_cat:
            sep = "/" if "/" in raw_cat else "|"
            parent, child = (p.strip() for p in raw_cat.split(sep, 1))
        else:
            parent, child = raw_cat, raw_cat
        leaves.append((idx, parent or raw_cat, child or raw_cat, fv))

    total = sum(it[3] for it in leaves)
    if total <= 0.0:
        return targets

    side = min(area_rect.width(), area_rect.height()) - 14.0
    if side < 28.0:
        return targets
    cx, cy = area_rect.center().x(), area_rect.center().y()
    has_hierarchy = any(p != ch for _, p, ch, _ in leaves)

    parent_order: list[str] = []
    by_parent: dict[str, list[tuple[int, str, float]]] = {}
    for pt_idx, par, child, val in leaves:
        if par not in by_parent:
            parent_order.append(par)
            by_parent[par] = []
        by_parent[par].append((pt_idx, child, val))

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setFont(_chart_font(9.0, font_scale))

    def _draw_ring_arc(r_in: float, r_out: float, start_deg: float, span_deg: float, fill: QColor, hl: bool) -> QPainterPath:
        outer_r = QRectF(cx - r_out, cy - r_out, 2 * r_out, 2 * r_out)
        inner_r = QRectF(cx - r_in, cy - r_in, 2 * r_in, 2 * r_in)
        path = QPainterPath()
        rad0 = math.radians(start_deg)
        path.moveTo(cx + r_out * math.cos(rad0), cy - r_out * math.sin(rad0))
        path.arcTo(outer_r, start_deg, -span_deg)
        rad1 = math.radians(start_deg - span_deg)
        path.lineTo(cx + r_in * math.cos(rad1), cy - r_in * math.sin(rad1))
        path.arcTo(inner_r, start_deg - span_deg, span_deg)
        path.closeSubpath()
        painter.setBrush(fill.lighter(115) if hl else fill)
        painter.setPen(QPen(QColor("#4338CA" if hl else "#FFFFFF"), 1.6 if hl else 1.2))
        painter.drawPath(path)
        return path

    r0 = side * 0.14
    r1 = side * (0.31 if has_hierarchy else 0.48)
    r2 = side * 0.48

    angle = 90.0
    for p_idx, par in enumerate(parent_order):
        children = by_parent[par]
        par_sum = sum(c[2] for c in children)
        par_span = (par_sum / total) * 360.0
        base_col = _rgb_to_qcolor(None, p_idx)
        if has_hierarchy:
            _draw_ring_arc(r0, r1, angle, par_span, base_col, False)
            if par_span >= 20.0:
                mid = math.radians(angle - par_span * 0.5)
                rm = (r0 + r1) * 0.5
                painter.setPen(QColor("#FFFFFF"))
                painter.drawText(QRectF(cx + rm * math.cos(mid) - 24, cy - rm * math.sin(mid) - 9, 48, 18), Qt.AlignmentFlag.AlignCenter, par[:10])

        c_ang = angle
        for c_sub_idx, (pt_idx, child_lbl, cval) in enumerate(children):
            cspan = (cval / total) * 360.0
            c_col = base_col.lighter(108 + (c_sub_idx % 3) * 10) if has_hierarchy else _rgb_to_qcolor(None, pt_idx)
            is_hov = hovered is not None and hovered.series_index == 0 and hovered.point_index == pt_idx
            target_r_in, target_r_out = (r1, r2) if has_hierarchy else (r0, r1)
            arc_path = _draw_ring_arc(target_r_in, target_r_out, c_ang, cspan, c_col, is_hov)
            mid_rad = math.radians(c_ang - cspan * 0.5)
            rm = (target_r_in + target_r_out) * 0.5
            center_pt = QPointF(cx + rm * math.cos(mid_rad), cy - rm * math.sin(mid_rad))
            if cspan >= 18.0:
                painter.setPen(QColor("#222222") if c_col.lightness() > 165 else QColor("#FFFFFF"))
                painter.drawText(QRectF(center_pt.x() - 22, center_pt.y() - 9, 44, 18), Qt.AlignmentFlag.AlignCenter, child_lbl[:9])
            pct = (cval / total) * 100.0
            targets.append(
                ChartHitTarget(
                    series_index=0,
                    point_index=pt_idx,
                    series_name=ser_name,
                    category=f"{par}/{child_lbl}" if has_hierarchy else child_lbl,
                    value=cval,
                    bounds=arc_path.boundingRect(),
                    center=center_pt,
                    radius=max(6.0, (target_r_out - target_r_in) * 0.5),
                    tooltip_text=f"{child_lbl}: {_format_num(cval)} ({pct:.1f}%)",
                    polar_origin=QPointF(cx, cy),
                    inner_radius=target_r_in,
                    outer_radius=target_r_out,
                    start_deg=c_ang,
                    span_deg=-cspan,
                )
            )
            c_ang -= cspan
        angle -= par_span

    painter.restore()
    return targets


def _paint_histogram(
    painter: QPainter,
    area_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    targets: list[ChartHitTarget] = []
    series = snapshot.get("series") or []
    if not series:
        return targets
    ser = series[0]
    bins = ser.get("histogram_bins") or []
    if not bins:
        return _paint_cartesian(painter, area_rect, snapshot, hovered=hovered, font_scale=font_scale)

    counts = [float(b.get("count", 0)) for b in bins]
    ymin, ymax, ystep = _nice_axis_bounds(snapshot.get("y_axis"), counts, force_zero=True)
    left_m, right_m, top_m, bot_m = 44.0, 14.0, 10.0, 28.0
    plot = area_rect.adjusted(left_m, top_m, -right_m, -bot_m)
    if plot.width() < 20.0 or plot.height() < 20.0:
        return targets

    yspan = max(ymax - ymin, 1e-9)
    y_px = lambda v: plot.bottom() - ((v - ymin) / yspan) * plot.height()

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setFont(_chart_font(9.0, font_scale))
    for yt in _compute_ticks(ymin, ymax, ystep):
        py = y_px(yt)
        painter.setPen(QPen(QColor("#D9D9D9"), 1.0))
        painter.drawLine(QPointF(plot.left(), py), QPointF(plot.right(), py))
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(area_rect.left() + 2, py - 9, left_m - 6, 18), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, _format_num(yt))

    painter.setPen(QPen(QColor("#8C8C8C"), 1.0))
    painter.drawLine(QPointF(plot.left(), plot.top()), QPointF(plot.left(), plot.bottom()))
    painter.drawLine(QPointF(plot.left(), plot.bottom()), QPointF(plot.right(), plot.bottom()))

    n = len(bins)
    bar_w = plot.width() / max(n, 1)
    base_col = _rgb_to_qcolor(ser.get("color_rgb"), 0)
    ser_name = str(ser.get("name") or "Frequency")
    base_y = y_px(0.0)
    for idx, b in enumerate(bins):
        cnt = float(b.get("count", 0))
        lbl = str(b.get("label", idx + 1))
        top_y = y_px(cnt)
        rect_b = QRectF(plot.left() + idx * bar_w, min(base_y, top_y), max(2.0, bar_w), max(2.0, abs(base_y - top_y)))
        is_hov = hovered is not None and hovered.series_index == 0 and hovered.point_index == idx
        painter.setBrush(base_col.lighter(115) if is_hov else base_col)
        painter.setPen(QPen(QColor("#FFFFFF"), 1.0))
        painter.drawRect(rect_b)
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(rect_b.left(), plot.bottom() + 4, rect_b.width(), 18), Qt.AlignmentFlag.AlignCenter, lbl[:11])
        targets.append(
            ChartHitTarget(
                series_index=0,
                point_index=idx,
                series_name=ser_name,
                category=lbl,
                value=cnt,
                bounds=rect_b,
                center=rect_b.center(),
                radius=max(6.0, bar_w * 0.45),
                tooltip_text=f"{lbl}: {int(cnt)}",
            )
        )
    painter.restore()
    return targets


def _paint_pareto(
    painter: QPainter,
    area_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    targets: list[ChartHitTarget] = []
    series = snapshot.get("series") or []
    if not series:
        return targets
    ser = series[0]
    pts = ser.get("pareto_points") or []
    if not pts:
        return _paint_cartesian(painter, area_rect, snapshot, hovered=hovered, font_scale=font_scale)

    vals = [float(p.get("value", 0.0)) for p in pts]
    ymin, ymax, ystep = _nice_axis_bounds(snapshot.get("y_axis"), vals, force_zero=True)
    left_m, right_m, top_m, bot_m = 46.0, 40.0, 10.0, 28.0
    plot = area_rect.adjusted(left_m, top_m, -right_m, -bot_m)
    if plot.width() < 20.0 or plot.height() < 20.0:
        return targets

    yspan = max(ymax - ymin, 1e-9)
    y_px = lambda v: plot.bottom() - ((v - ymin) / yspan) * plot.height()
    pct_px = lambda p: plot.bottom() - (max(0.0, min(100.0, p)) / 100.0) * plot.height()

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setFont(_chart_font(9.0, font_scale))
    for yt in _compute_ticks(ymin, ymax, ystep):
        py = y_px(yt)
        painter.setPen(QPen(QColor("#D9D9D9"), 1.0))
        painter.drawLine(QPointF(plot.left(), py), QPointF(plot.right(), py))
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(area_rect.left() + 2, py - 9, left_m - 6, 18), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, _format_num(yt))
    for pct_t in (0.0, 25.0, 50.0, 75.0, 100.0):
        py = pct_px(pct_t)
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(plot.right() + 4, py - 9, right_m - 6, 18), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, f"{int(pct_t)}%")

    painter.setPen(QPen(QColor("#8C8C8C"), 1.0))
    painter.drawLine(QPointF(plot.left(), plot.top()), QPointF(plot.left(), plot.bottom()))
    painter.drawLine(QPointF(plot.left(), plot.bottom()), QPointF(plot.right(), plot.bottom()))
    painter.drawLine(QPointF(plot.right(), plot.top()), QPointF(plot.right(), plot.bottom()))

    n = len(pts)
    slot = plot.width() / max(n, 1)
    bar_w = max(6.0, slot * 0.62)
    bar_col = _rgb_to_qcolor(ser.get("color_rgb"), 0)
    line_col = QColor("#ED7D31")
    ser_name = str(ser.get("name") or "Pareto")
    base_y = y_px(0.0)

    cum_qpts: list[QPointF] = []
    for idx, p in enumerate(pts):
        val = float(p.get("value", 0.0))
        cum = float(p.get("cumulative_pct", 0.0))
        cat = str(p.get("category", idx + 1))
        bx = plot.left() + idx * slot + (slot - bar_w) * 0.5
        top_y = y_px(val)
        rect_b = QRectF(bx, min(base_y, top_y), bar_w, max(2.0, abs(base_y - top_y)))
        is_hov = hovered is not None and hovered.series_index == 0 and hovered.point_index == idx
        painter.setBrush(bar_col.lighter(115) if is_hov else bar_col)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.drawRect(rect_b)
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(plot.left() + idx * slot, plot.bottom() + 4, slot, 18), Qt.AlignmentFlag.AlignCenter, cat[:10])
        cum_qpts.append(QPointF(plot.left() + (idx + 0.5) * slot, pct_px(cum)))
        targets.append(
            ChartHitTarget(
                series_index=0,
                point_index=idx,
                series_name=ser_name,
                category=cat,
                value=val,
                bounds=rect_b,
                center=rect_b.center(),
                radius=max(6.0, bar_w * 0.5),
                tooltip_text=f"{cat}: {_format_num(val)} (Cum: {cum:.1f}%)",
            )
        )

    if cum_qpts:
        path = QPainterPath(cum_qpts[0])
        for q in cum_qpts[1:]:
            path.lineTo(q)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.setPen(QPen(line_col, 2.2))
        painter.drawPath(path)
        for q in cum_qpts:
            painter.setBrush(line_col)
            painter.setPen(QPen(QColor("#FFFFFF"), 1.0))
            painter.drawEllipse(q, 3.5, 3.5)

    painter.restore()
    return targets


def _paint_box_whisker(
    painter: QPainter,
    area_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    targets: list[ChartHitTarget] = []
    series = snapshot.get("series") or []
    if not series:
        return targets
    ser = series[0]
    groups = ser.get("box_groups") or []
    if not groups:
        return _paint_cartesian(painter, area_rect, snapshot, hovered=hovered, font_scale=font_scale)

    vals = [v for g in groups for v in (g.get("min"), g.get("max")) if _finite_float(v) is not None]
    ymin, ymax, ystep = _nice_axis_bounds(snapshot.get("y_axis"), vals, force_zero=False)
    left_m, right_m, top_m, bot_m = 46.0, 14.0, 10.0, 28.0
    plot = area_rect.adjusted(left_m, top_m, -right_m, -bot_m)
    if plot.width() < 20.0 or plot.height() < 20.0:
        return targets

    yspan = max(ymax - ymin, 1e-9)
    y_px = lambda v: plot.bottom() - ((float(v) - ymin) / yspan) * plot.height()

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setFont(_chart_font(9.0, font_scale))
    for yt in _compute_ticks(ymin, ymax, ystep):
        py = y_px(yt)
        painter.setPen(QPen(QColor("#D9D9D9"), 1.0))
        painter.drawLine(QPointF(plot.left(), py), QPointF(plot.right(), py))
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(area_rect.left() + 2, py - 9, left_m - 6, 18), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, _format_num(yt))

    painter.setPen(QPen(QColor("#8C8C8C"), 1.0))
    painter.drawLine(QPointF(plot.left(), plot.top()), QPointF(plot.left(), plot.bottom()))
    painter.drawLine(QPointF(plot.left(), plot.bottom()), QPointF(plot.right(), plot.bottom()))

    n = len(groups)
    slot = plot.width() / max(n, 1)
    box_w = max(10.0, min(52.0, slot * 0.46))
    cap_w = box_w * 0.55
    col = _rgb_to_qcolor(ser.get("color_rgb"), 0)
    ser_name = str(ser.get("name") or "Distribution")

    for idx, g in enumerate(groups):
        cx = plot.left() + (idx + 0.5) * slot
        wl, q1, med, mean, q3, wh = (
            float(g["whisker_low"]),
            float(g["q1"]),
            float(g["median"]),
            float(g["mean"]),
            float(g["q3"]),
            float(g["whisker_high"]),
        )
        y_wl, y_q1, y_med, y_mean, y_q3, y_wh = map(y_px, (wl, q1, med, mean, q3, wh))
        painter.setPen(QPen(col.darker(130), 1.4))
        painter.drawLine(QPointF(cx, y_wh), QPointF(cx, y_q3))
        painter.drawLine(QPointF(cx, y_q1), QPointF(cx, y_wl))
        painter.drawLine(QPointF(cx - cap_w * 0.5, y_wh), QPointF(cx + cap_w * 0.5, y_wh))
        painter.drawLine(QPointF(cx - cap_w * 0.5, y_wl), QPointF(cx + cap_w * 0.5, y_wl))

        box_rect = QRectF(cx - box_w * 0.5, min(y_q3, y_q1), box_w, max(3.0, abs(y_q1 - y_q3)))
        is_hov = hovered is not None and hovered.series_index == 0 and hovered.point_index == idx
        painter.setBrush(col.lighter(120) if is_hov else col.lighter(108))
        painter.setPen(QPen(col.darker(130), 1.4))
        painter.drawRect(box_rect)
        painter.setPen(QPen(QColor("#FFFFFF"), 2.0))
        painter.drawLine(QPointF(box_rect.left() + 1, y_med), QPointF(box_rect.right() - 1, y_med))

        painter.setPen(QPen(QColor("#222222"), 1.4))
        painter.drawLine(QPointF(cx - 3.5, y_mean - 3.5), QPointF(cx + 3.5, y_mean + 3.5))
        painter.drawLine(QPointF(cx - 3.5, y_mean + 3.5), QPointF(cx + 3.5, y_mean - 3.5))

        for out_v in g.get("outliers") or []:
            oy = y_px(float(out_v))
            painter.setBrush(col.lighter(140))
            painter.setPen(QPen(col.darker(120), 1.1))
            painter.drawEllipse(QPointF(cx, oy), 3.0, 3.0)

        lbl = str(g.get("label") or f"Group {idx + 1}")
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(plot.left() + idx * slot, plot.bottom() + 4, slot, 18), Qt.AlignmentFlag.AlignCenter, lbl[:12])
        targets.append(
            ChartHitTarget(
                series_index=0,
                point_index=idx,
                series_name=ser_name,
                category=lbl,
                value=med,
                bounds=box_rect,
                center=box_rect.center(),
                radius=max(6.0, box_w * 0.5),
                tooltip_text=f"{lbl}: Med={_format_num(med)}, Q1={_format_num(q1)}, Q3={_format_num(q3)}",
            )
        )
    painter.restore()
    return targets


def _paint_funnel(
    painter: QPainter,
    area_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    targets: list[ChartHitTarget] = []
    series = snapshot.get("series") or []
    if not series:
        return targets
    ser = series[0]
    ser_name = str(ser.get("name") or "Funnel")
    cats = ser.get("categories") or []
    vals = ser.get("values") or []
    items: list[tuple[int, str, float]] = []
    for idx, v in enumerate(vals):
        fv = _finite_float(v)
        if fv is None:
            continue
        cat = str(cats[idx]) if idx < len(cats) and cats[idx] else f"Stage {idx + 1}"
        items.append((idx, cat, max(0.0, fv)))
    if not items:
        return targets

    max_v = max((it[2] for it in items), default=1.0)
    if max_v <= 0.0:
        max_v = 1.0

    work = area_rect.adjusted(18.0, 10.0, -18.0, -10.0)
    if work.width() < 30.0 or work.height() < 24.0:
        return targets
    n = len(items)
    stage_h = work.height() / n
    cx = work.center().x()
    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setFont(_chart_font(9.0, font_scale))

    for i, (pt_idx, cat, val) in enumerate(items):
        top_w = max(24.0, work.width() * (val / max_v))
        next_val = items[i + 1][2] if i + 1 < n else val * 0.72
        bot_w = max(18.0, work.width() * (next_val / max_v))
        y0 = work.top() + i * stage_h + 1.5
        y1 = work.top() + (i + 1) * stage_h - 1.5
        poly = QPolygonF([
            QPointF(cx - top_w * 0.5, y0),
            QPointF(cx + top_w * 0.5, y0),
            QPointF(cx + bot_w * 0.5, y1),
            QPointF(cx - bot_w * 0.5, y1),
        ])
        col = _rgb_to_qcolor(None, i)
        is_hov = hovered is not None and hovered.series_index == 0 and hovered.point_index == pt_idx
        painter.setBrush(col.lighter(115) if is_hov else col)
        painter.setPen(QPen(QColor("#4338CA" if is_hov else "#FFFFFF"), 1.5))
        painter.drawPolygon(poly)
        brect = poly.boundingRect()
        painter.setPen(QColor("#FFFFFF") if brect.width() >= 70.0 else QColor("#222222"))
        painter.drawText(brect, Qt.AlignmentFlag.AlignCenter, f"{cat}: {_format_num(val)}")
        targets.append(
            ChartHitTarget(
                series_index=0,
                point_index=pt_idx,
                series_name=ser_name,
                category=cat,
                value=val,
                bounds=brect,
                center=brect.center(),
                radius=max(6.0, stage_h * 0.4),
                tooltip_text=f"{cat}: {_format_num(val)} ({val / max_v * 100.0:.1f}%)",
            )
        )
    painter.restore()
    return targets


def _paint_bubble(
    painter: QPainter,
    area_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    targets: list[ChartHitTarget] = []
    series = snapshot.get("series") or []
    if not series:
        return targets

    def _effective_xs(ser: dict[str, Any]) -> list[float | None]:
        xs = ser.get("x_values") or []
        ys = ser.get("values") or []
        if any(_finite_float(x) is not None for x in xs):
            return [_finite_float(x) for x in xs]
        return [float(i + 1) for i in range(len(ys))]

    x_vals_all = [
        fx
        for s in series
        for x, y in zip(_effective_xs(s), s.get("values") or [])
        if (fx := _finite_float(x)) is not None and _finite_float(y) is not None
    ]
    prim_y_vals = [
        y
        for s in series
        if s.get("axis_group") != "secondary"
        for y in _series_y_extents(s)
    ]
    sec_y_vals = [
        y
        for s in series
        if s.get("axis_group") == "secondary"
        for y in _series_y_extents(s)
    ]
    has_sec = bool(sec_y_vals) and (
        bool(snapshot.get("has_secondary_axis"))
        or any(s.get("axis_group") == "secondary" for s in series)
    )
    all_sizes = [
        abs(fz)
        for s in series
        for sz in (s.get("bubble_sizes") or [])
        if (fz := _finite_float(sz)) is not None and fz != 0.0
    ]
    max_sz = max(all_sizes) if all_sizes else 1.0

    xmin, xmax, xstep = _nice_axis_bounds(snapshot.get("x_axis"), x_vals_all, force_zero=False)
    ymin, ymax, ystep = _nice_axis_bounds(snapshot.get("y_axis"), prim_y_vals, force_zero=False)
    s_ymin, s_ymax, s_ystep = (
        _nice_axis_bounds(snapshot.get("secondary_y_axis"), sec_y_vals, force_zero=False)
        if has_sec
        else (0.0, 1.0, 0.2)
    )

    left_m = 46.0
    right_m = 46.0 if has_sec else 14.0
    top_m = 10.0
    bot_m = 28.0
    plot = area_rect.adjusted(left_m, top_m, -right_m, -bot_m)
    if plot.width() < 20.0 or plot.height() < 20.0:
        return targets

    xspan = max(xmax - xmin, 1e-9)
    yspan = max(ymax - ymin, 1e-9)
    syspan = max(s_ymax - s_ymin, 1e-9)

    def to_px(x_val: float, y_val: float, secondary: bool = False) -> QPointF:
        px = plot.left() + ((x_val - xmin) / xspan) * plot.width()
        lo, sp = (s_ymin, syspan) if (secondary and has_sec) else (ymin, yspan)
        py = plot.bottom() - ((y_val - lo) / sp) * plot.height()
        return QPointF(px, py)

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setFont(_chart_font(9.0, font_scale))

    for yt in _compute_ticks(ymin, ymax, ystep):
        py = plot.bottom() - ((yt - ymin) / yspan) * plot.height()
        painter.setPen(QPen(QColor("#D9D9D9"), 1.0))
        painter.drawLine(QPointF(plot.left(), py), QPointF(plot.right(), py))
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(area_rect.left() + 2.0, py - 9.0, left_m - 6.0, 18.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, _format_num(yt))

    for xt in _compute_ticks(xmin, xmax, xstep):
        px = plot.left() + ((xt - xmin) / xspan) * plot.width()
        painter.setPen(QPen(QColor("#F0F0F0"), 1.0))
        painter.drawLine(QPointF(px, plot.top()), QPointF(px, plot.bottom()))
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(px - 24.0, plot.bottom() + 4.0, 48.0, 18.0), Qt.AlignmentFlag.AlignCenter, _format_num(xt))

    if has_sec:
        for syt in _compute_ticks(s_ymin, s_ymax, s_ystep):
            py = plot.bottom() - ((syt - s_ymin) / syspan) * plot.height()
            painter.setPen(QColor("#595959"))
            painter.drawText(QRectF(plot.right() + 4.0, py - 9.0, right_m - 6.0, 18.0), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, _format_num(syt))

    painter.setPen(QPen(QColor("#8C8C8C"), 1.0))
    painter.drawLine(QPointF(plot.left(), plot.top()), QPointF(plot.left(), plot.bottom()))
    painter.drawLine(QPointF(plot.left(), plot.bottom()), QPointF(plot.right(), plot.bottom()))
    if has_sec:
        painter.drawLine(QPointF(plot.right(), plot.top()), QPointF(plot.right(), plot.bottom()))

    is_3d = str(snapshot.get("chart_type") or "") == "bubble_3d"
    max_r = min(24.0, min(plot.width(), plot.height()) * 0.14)
    min_r = 5.0
    for s_idx, ser in enumerate(series):
        is_sec = ser.get("axis_group") == "secondary"
        col = _rgb_to_qcolor(ser.get("color_rgb"), s_idx)
        ser_name = str(ser.get("name") or f"Series {s_idx+1}")
        xs = _effective_xs(ser)
        ys = ser.get("values") or []
        bszs = ser.get("bubble_sizes") or []
        for idx, (xv, yv) in enumerate(zip(xs, ys)):
            fx = _finite_float(xv)
            fy = _finite_float(yv)
            if fx is None or fy is None:
                continue
            qpt = to_px(fx, fy, is_sec)
            sz_raw = _finite_float(bszs[idx]) if idx < len(bszs) else None
            sz_eff = abs(sz_raw) if sz_raw is not None else 1.0
            frac = math.sqrt(max(0.0, sz_eff) / max(max_sz, 1e-9)) if all_sizes else 0.5
            r = min_r + (max_r - min_r) * min(1.0, frac)
            is_hov = hovered is not None and hovered.series_index == s_idx and hovered.point_index == idx
            if is_hov:
                r += 2.0
            _draw_error_bars_for_point(
                painter,
                qpt.x(),
                qpt.y(),
                fy,
                ser,
                idx,
                lambda v, sec=is_sec: to_px(fx, v, sec).y(),
                is_sec,
                col,
                horiz=False,
            )
            fill_col = _rgb_to_qcolor(ser.get("color_rgb"), s_idx, alpha=165 if is_hov else 135)
            painter.setBrush(fill_col)
            painter.setPen(QPen(col.darker(130), 1.8 if is_hov else 1.2))
            painter.drawEllipse(qpt, r, r)
            if is_3d and r >= 6.0:
                painter.setPen(Qt.PenStyle.NoPen)
                painter.setBrush(QColor(255, 255, 255, 115))
                painter.drawEllipse(QPointF(qpt.x() - r * 0.28, qpt.y() - r * 0.28), r * 0.34, r * 0.24)
            dl_txt = _data_label_text(ser, idx, fy)
            if dl_txt:
                _draw_positioned_label(painter, qpt.x(), qpt.y(), dl_txt, ser)
            sz_lbl = _format_num(sz_raw) if sz_raw is not None else "1"
            targets.append(
                ChartHitTarget(
                    series_index=s_idx,
                    point_index=idx,
                    series_name=ser_name,
                    category=_format_num(fx),
                    value=fy,
                    bounds=QRectF(qpt.x() - r, qpt.y() - r, 2.0 * r, 2.0 * r),
                    center=qpt,
                    radius=max(r, 6.0),
                    tooltip_text=f"{ser_name} ({_format_num(fx)}, {_format_num(fy)}, size={sz_lbl})",
                )
            )

    _draw_trendlines(painter, series, lambda x, y, is_sec=False: to_px(x, y, is_sec), plot, font_scale=font_scale)
    painter.restore()
    return targets


def _paint_stock(
    painter: QPainter,
    area_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    targets: list[ChartHitTarget] = []
    series = snapshot.get("series") or []
    if not series:
        return targets

    ct = str(snapshot.get("chart_type") or "stock_hlc")
    is_ohlc = ct == "stock_ohlc" or len(series) >= 4
    n_cats = max((len(s.get("values") or []) for s in series), default=0)
    if n_cats == 0:
        return targets
    cats = series[0].get("categories") or [str(i + 1) for i in range(n_cats)]

    all_y: list[float] = [
        fv for s in series for v in (s.get("values") or []) if (fv := _finite_float(v)) is not None
    ]
    ymin, ymax, ystep = _nice_axis_bounds(snapshot.get("y_axis"), all_y, force_zero=False)
    left_m = 48.0
    plot = area_rect.adjusted(left_m, 10.0, -14.0, -28.0)
    if plot.width() < 20.0 or plot.height() < 20.0:
        return targets

    yspan = max(ymax - ymin, 1e-9)

    def y_to_px(v: float) -> float:
        return plot.bottom() - ((v - ymin) / yspan) * plot.height()

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setFont(_chart_font(9.0, font_scale))

    for yt in _compute_ticks(ymin, ymax, ystep):
        py = y_to_px(yt)
        painter.setPen(QPen(QColor("#D9D9D9"), 1.0))
        painter.drawLine(QPointF(plot.left(), py), QPointF(plot.right(), py))
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(area_rect.left() + 2.0, py - 9.0, left_m - 6.0, 18.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, _format_num(yt))

    painter.setPen(QPen(QColor("#8C8C8C"), 1.0))
    painter.drawLine(QPointF(plot.left(), plot.top()), QPointF(plot.left(), plot.bottom()))
    painter.drawLine(QPointF(plot.left(), plot.bottom()), QPointF(plot.right(), plot.bottom()))

    slot = plot.width() / max(1, n_cats)
    candle_w = max(4.0, min(22.0, slot * 0.45))

    def _val_at(s_idx: int, c_idx: int) -> float | None:
        if s_idx >= len(series):
            return None
        vals = series[s_idx].get("values") or []
        return _finite_float(vals[c_idx]) if c_idx < len(vals) else None

    for c_idx in range(n_cats):
        cx = plot.left() + (c_idx + 0.5) * slot
        cat_txt = str(cats[c_idx]) if c_idx < len(cats) else str(c_idx + 1)
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(cx - slot / 2.0, plot.bottom() + 4.0, slot, 18.0), Qt.AlignmentFlag.AlignCenter, cat_txt)

        if is_ohlc and len(series) >= 4:
            op = _val_at(0, c_idx)
            hi = _val_at(1, c_idx)
            lo = _val_at(2, c_idx)
            cl = _val_at(3, c_idx)
        elif len(series) >= 3:
            op = None
            hi = _val_at(0, c_idx)
            lo = _val_at(1, c_idx)
            cl = _val_at(2, c_idx)
        elif len(series) == 2:
            op = None
            hi = _val_at(0, c_idx)
            lo = _val_at(1, c_idx)
            cl = _val_at(1, c_idx)
        else:
            op = None
            hi = _val_at(0, c_idx)
            lo = hi
            cl = hi

        vals_present = [v for v in (op, hi, lo, cl) if v is not None]
        if not vals_present:
            continue
        hi_v = max(hi if hi is not None else max(vals_present), lo if lo is not None else max(vals_present))
        lo_v = min(lo if lo is not None else min(vals_present), hi if hi is not None else min(vals_present))
        cl_v = cl if cl is not None else vals_present[-1]

        py_hi = y_to_px(hi_v)
        py_lo = y_to_px(lo_v)
        py_cl = y_to_px(cl_v)
        is_hov = hovered is not None and hovered.point_index == c_idx

        painter.setPen(QPen(QColor("#1F2937"), 2.0 if is_hov else 1.5))
        painter.drawLine(QPointF(cx, py_hi), QPointF(cx, py_lo))

        if op is not None:
            py_op = y_to_px(op)
            bullish = cl_v >= op
            fill = QColor("#2E8B57" if bullish else "#C0392B")
            if is_hov:
                fill = fill.lighter(115)
            body = QRectF(cx - candle_w / 2.0, min(py_op, py_cl), candle_w, max(2.0, abs(py_cl - py_op)))
            painter.setBrush(fill)
            painter.setPen(QPen(fill.darker(125), 1.0))
            painter.drawRect(body)
            hit_rect = QRectF(cx - max(candle_w / 2.0, 5.0), min(py_hi, body.top()), max(candle_w, 10.0), max(4.0, py_lo - py_hi))
            tip = f"{cat_txt}: O={_format_num(op)} H={_format_num(hi_v)} L={_format_num(lo_v)} C={_format_num(cl_v)}"
        else:
            tick_w = max(5.0, candle_w * 0.65)
            painter.setPen(QPen(QColor("#2563EB"), 2.4 if is_hov else 1.8))
            painter.drawLine(QPointF(cx, py_cl), QPointF(cx + tick_w, py_cl))
            hit_rect = QRectF(cx - 6.0, py_hi - 3.0, tick_w + 10.0, max(6.0, py_lo - py_hi + 6.0))
            tip = f"{cat_txt}: H={_format_num(hi_v)} L={_format_num(lo_v)} C={_format_num(cl_v)}"

        cl_ser = series[-1]
        dl_txt = _data_label_text(cl_ser, c_idx, cl_v)
        if dl_txt:
            _draw_positioned_label(painter, cx, py_hi, dl_txt, cl_ser)

        targets.append(
            ChartHitTarget(
                series_index=len(series) - 1,
                point_index=c_idx,
                series_name=str(cl_ser.get("name") or "Close"),
                category=cat_txt,
                value=cl_v,
                bounds=hit_rect,
                center=QPointF(cx, py_cl),
                radius=max(7.0, candle_w / 2.0),
                tooltip_text=tip,
            )
        )

    painter.restore()
    return targets


def _heatmap_color(t: float) -> QColor:
    stops = (
        (0.00, (31, 78, 121)),
        (0.25, (43, 140, 190)),
        (0.50, (102, 194, 165)),
        (0.75, (253, 174, 97)),
        (1.00, (213, 62, 79)),
    )
    clamped = max(0.0, min(1.0, t))
    for i in range(len(stops) - 1):
        t0, c0 = stops[i]
        t1, c1 = stops[i + 1]
        if clamped <= t1:
            u = (clamped - t0) / max(1e-9, t1 - t0)
            r = int(round(c0[0] + (c1[0] - c0[0]) * u))
            g = int(round(c0[1] + (c1[1] - c0[1]) * u))
            b = int(round(c0[2] + (c1[2] - c0[2]) * u))
            return QColor(r, g, b)
    return QColor(*stops[-1][1])


def _paint_surface(
    painter: QPainter,
    area_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    targets: list[ChartHitTarget] = []
    series = snapshot.get("series") or []
    if not series:
        return targets

    ct = str(snapshot.get("chart_type") or "surface")
    is_wireframe = ct == "surface_wireframe"
    n_rows = len(series)
    n_cols = max((len(s.get("values") or []) for s in series), default=0)
    if n_cols == 0:
        return targets
    cats = series[0].get("categories") or [str(i + 1) for i in range(n_cols)]

    z_vals = [
        fv for s in series for v in (s.get("values") or []) if (fv := _finite_float(v)) is not None
    ]
    z_min = min(z_vals) if z_vals else 0.0
    z_max = max(z_vals) if z_vals else 1.0
    z_span = max(z_max - z_min, 1e-9)

    left_m = 64.0
    right_m = 44.0
    plot = area_rect.adjusted(left_m, 10.0, -right_m, -26.0)
    if plot.width() < 24.0 or plot.height() < 24.0:
        return targets

    cell_w = plot.width() / n_cols
    cell_h = plot.height() / n_rows

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setFont(_chart_font(9.0, font_scale))

    for r_idx, ser in enumerate(series):
        ser_name = str(ser.get("name") or f"Series {r_idx+1}")
        vals = ser.get("values") or []
        y0 = plot.top() + r_idx * cell_h
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(area_rect.left() + 2.0, y0, left_m - 6.0, cell_h), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, ser_name)
        for c_idx in range(n_cols):
            x0 = plot.left() + c_idx * cell_w
            rect_c = QRectF(x0, y0, cell_w, cell_h)
            fv = _finite_float(vals[c_idx]) if c_idx < len(vals) else None
            if fv is None:
                painter.setBrush(QColor("#F3F4F6"))
                painter.setPen(QPen(QColor("#D1D5DB"), 0.8))
                painter.drawRect(rect_c)
                continue
            t = (fv - z_min) / z_span if z_max > z_min else 0.5
            fill = _heatmap_color(t)
            is_hov = hovered is not None and hovered.series_index == r_idx and hovered.point_index == c_idx
            if is_wireframe:
                painter.setBrush(QColor(fill.red(), fill.green(), fill.blue(), 42 if is_hov else 24))
                painter.setPen(QPen(fill.darker(120), 2.0 if is_hov else 1.2))
            else:
                painter.setBrush(fill.lighter(112) if is_hov else fill)
                painter.setPen(QPen(QColor("#FFFFFF") if not is_hov else QColor("#111111"), 1.0 if not is_hov else 1.8))
            painter.drawRect(rect_c)
            if cell_w >= 28.0 and cell_h >= 16.0:
                dl_txt = _data_label_text(ser, c_idx, fv) or _format_num(fv)
                painter.setPen(QColor("#111827") if (is_wireframe or 0.28 <= t <= 0.80) else QColor("#FFFFFF"))
                painter.drawText(rect_c, Qt.AlignmentFlag.AlignCenter, dl_txt)
            cat_txt = str(cats[c_idx]) if c_idx < len(cats) else str(c_idx + 1)
            targets.append(
                ChartHitTarget(
                    series_index=r_idx,
                    point_index=c_idx,
                    series_name=ser_name,
                    category=cat_txt,
                    value=fv,
                    bounds=rect_c,
                    center=rect_c.center(),
                    radius=max(6.0, min(cell_w, cell_h) / 2.0),
                    tooltip_text=f"{ser_name} / {cat_txt}: {_format_num(fv)}",
                )
            )

    for c_idx in range(n_cols):
        cat_txt = str(cats[c_idx]) if c_idx < len(cats) else str(c_idx + 1)
        painter.setPen(QColor("#595959"))
        painter.drawText(QRectF(plot.left() + c_idx * cell_w, plot.bottom() + 4.0, cell_w, 18.0), Qt.AlignmentFlag.AlignCenter, cat_txt)

    # Vertical Z elevation scale bar
    cb_x = plot.right() + 8.0
    cb_w = 10.0
    steps = 16
    sh = plot.height() / steps
    painter.setPen(Qt.PenStyle.NoPen)
    for k in range(steps):
        frac = 1.0 - (k + 0.5) / steps
        painter.setBrush(_heatmap_color(frac))
        painter.drawRect(QRectF(cb_x, plot.top() + k * sh, cb_w, sh + 0.6))
    painter.setPen(QPen(QColor("#9CA3AF"), 0.8))
    painter.setBrush(Qt.BrushStyle.NoBrush)
    painter.drawRect(QRectF(cb_x, plot.top(), cb_w, plot.height()))
    painter.setPen(QColor("#595959"))
    painter.drawText(QRectF(cb_x + cb_w + 3.0, plot.top() - 4.0, 26.0, 14.0), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, _format_num(z_max))
    painter.drawText(QRectF(cb_x + cb_w + 3.0, plot.bottom() - 10.0, 26.0, 14.0), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, _format_num(z_min))

    painter.restore()
    return targets


def _paint_3d_cartesian(
    painter: QPainter,
    area_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    dx, dy = 10.0, -7.0
    front_area = area_rect.adjusted(0.0, 8.0, -12.0, 0.0)
    painter.save()
    targets = _paint_cartesian(painter, front_area, snapshot, hovered=hovered, font_scale=font_scale)
    series = snapshot.get("series") or []
    base_ct = str(snapshot.get("chart_type") or "")
    for t in targets:
        r = t.bounds
        if r is None or r.width() < 2.0 or r.height() < 2.0:
            continue
        ser = series[t.series_index] if 0 <= t.series_index < len(series) else {}
        ser_ct = str(ser.get("chart_type") or base_ct).lower()
        if "line" in ser_ct:
            continue
        ser_rgb = ser.get("color_rgb")
        col = _rgb_to_qcolor(ser_rgb, t.series_index)
        top_poly = QPolygonF([
            r.topLeft(),
            QPointF(r.left() + dx, r.top() + dy),
            QPointF(r.right() + dx, r.top() + dy),
            r.topRight(),
        ])
        side_poly = QPolygonF([
            r.topRight(),
            QPointF(r.right() + dx, r.top() + dy),
            QPointF(r.right() + dx, r.bottom() + dy),
            r.bottomRight(),
        ])
        painter.setPen(QPen(col.darker(130), 0.9))
        painter.setBrush(col.lighter(120))
        painter.drawPolygon(top_poly)
        painter.setBrush(col.darker(125))
        painter.drawPolygon(side_poly)
    painter.restore()
    return targets


def _paint_3d_pie(
    painter: QPainter,
    plot_rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered: ChartHitTarget | None,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    y_scale = 0.72
    painter.save()
    cx, cy = plot_rect.center().x(), plot_rect.center().y()
    painter.translate(cx, cy)
    painter.scale(1.0, y_scale)
    painter.translate(-cx, -cy)
    painter.save()
    painter.translate(0.0, 14.0)
    painter.setOpacity(0.55)
    _paint_pie_or_doughnut(painter, plot_rect, snapshot, hovered=None, font_scale=font_scale)
    painter.restore()
    raw_targets = _paint_pie_or_doughnut(painter, plot_rect, snapshot, hovered=hovered, font_scale=font_scale)
    painter.restore()
    out_targets: list[ChartHitTarget] = []
    for t in raw_targets:
        new_bounds = None
        if t.bounds is not None:
            b = t.bounds
            new_bounds = QRectF(
                b.left(),
                cy + (b.top() - cy) * y_scale,
                b.width(),
                b.height() * y_scale,
            )
        new_center = (
            QPointF(t.center.x(), cy + (t.center.y() - cy) * y_scale)
            if t.center is not None
            else None
        )
        new_polar = (
            QPointF(t.polar_origin.x(), cy + (t.polar_origin.y() - cy) * y_scale)
            if t.polar_origin is not None
            else None
        )
        out_targets.append(
            ChartHitTarget(
                series_index=t.series_index,
                point_index=t.point_index,
                series_name=t.series_name,
                category=t.category,
                value=t.value,
                bounds=new_bounds,
                center=new_center,
                radius=t.radius * y_scale,
                tooltip_text=t.tooltip_text,
                polar_origin=new_polar,
                inner_radius=t.inner_radius,
                outer_radius=t.outer_radius,
                start_deg=t.start_deg,
                span_deg=t.span_deg,
                y_scale=y_scale,
            )
        )
    return out_targets


def paint_chart(
    painter: QPainter,
    rect: QRectF,
    snapshot: dict[str, Any],
    *,
    hovered_target: ChartHitTarget | None = None,
    selected: bool = False,
    font_scale: float = 1.0,
) -> list[ChartHitTarget]:
    """Render a complete evaluated ChartSnapshot into `rect` via `QPainter` and return hit targets."""
    if rect.width() < 24.0 or rect.height() < 24.0:
        return []

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setBrush(QColor("#FFFFFF"))
    border_pen = QPen(QColor("#4338CA" if selected else "#D4D4D4"), 1.5 if selected else 1.0)
    painter.setPen(border_pen)
    painter.drawRect(rect)

    dev = painter.device()
    work = rect.adjusted(6.0, 6.0, -6.0, -6.0)
    title = snapshot.get("title")
    if title:
        title_font = _chart_font(14.0, font_scale)
        painter.setFont(title_font)
        painter.setPen(QColor("#595959"))
        fm = QFontMetricsF(title_font, dev) if dev is not None else QFontMetricsF(title_font)
        th = max(18.0, fm.height() + 4.0)
        painter.drawText(
            QRectF(work.left(), work.top(), work.width(), th),
            Qt.AlignmentFlag.AlignCenter,
            str(title),
        )
        work = work.adjusted(0.0, th + 2.0, 0.0, 0.0)

    series = snapshot.get("series") or []
    if snapshot.get("show_legend", True) and series:
        legend_pos = str(snapshot.get("legend_pos") or "bottom")
        work = _draw_legend(painter, work, _legend_entries(snapshot), legend_pos, _chart_font(9.0, font_scale))

    ct = str(snapshot.get("chart_type", "column_clustered"))
    if ct in ("pie_3d", "pie_3d_exploded"):
        targets = _paint_3d_pie(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    elif _is_pie_or_doughnut(ct):
        targets = _paint_pie_or_doughnut(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    elif _is_radar(ct):
        targets = _paint_radar(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    elif _is_scatter(ct):
        targets = _paint_scatter(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    elif ct == "waterfall":
        targets = _paint_waterfall(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    elif ct == "treemap":
        targets = _paint_treemap(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    elif ct == "sunburst":
        targets = _paint_sunburst(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    elif ct == "histogram":
        targets = _paint_histogram(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    elif ct == "pareto":
        targets = _paint_pareto(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    elif ct == "box_whisker":
        targets = _paint_box_whisker(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    elif ct == "funnel":
        targets = _paint_funnel(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    elif _is_bubble(ct):
        targets = _paint_bubble(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    elif _is_stock(ct):
        targets = _paint_stock(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    elif _is_surface(ct):
        targets = _paint_surface(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    elif "_3d" in ct:
        targets = _paint_3d_cartesian(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)
    else:
        targets = _paint_cartesian(painter, work, snapshot, hovered=hovered_target, font_scale=font_scale)

    painter.restore()
    return targets


def hit_test_chart_targets(
    targets: list[ChartHitTarget],
    pos: QPointF,
) -> ChartHitTarget | None:
    """Return the front-most matching chart element under `pos`, or None."""
    for tgt in reversed(targets):
        if tgt.polar_origin is not None and tgt.outer_radius > 0.0:
            ys = tgt.y_scale if abs(tgt.y_scale) > 1e-6 else 1.0
            dx = pos.x() - tgt.polar_origin.x()
            dy = (tgt.polar_origin.y() - pos.y()) / ys
            dist = math.hypot(dx, dy)
            if tgt.inner_radius <= dist <= tgt.outer_radius:
                ang = math.degrees(math.atan2(dy, dx)) % 360.0
                rel = (tgt.start_deg - ang) % 360.0
                if rel <= abs(tgt.span_deg) + 0.5:
                    return tgt
            continue
        if tgt.bounds is not None and tgt.bounds.contains(pos):
            return tgt
        if tgt.center is not None:
            if math.hypot(pos.x() - tgt.center.x(), pos.y() - tgt.center.y()) <= tgt.radius:
                return tgt
    return None


def render_chart_to_image(
    snapshot: dict[str, Any],
    width: int,
    height: int,
    *,
    hovered_target: ChartHitTarget | None = None,
) -> tuple[QImage, list[ChartHitTarget]]:
    """Render `snapshot` offscreen into a crisp white-backed ARGB32 QImage."""
    w = max(1, int(width))
    h = max(1, int(height))
    img = QImage(w, h, QImage.Format.Format_ARGB32)
    img.fill(QColor("#FFFFFF"))
    painter = QPainter(img)
    targets: list[ChartHitTarget] = []
    try:
        targets = paint_chart(
            painter,
            QRectF(0.0, 0.0, float(w), float(h)),
            snapshot,
            hovered_target=hovered_target,
        )
    finally:
        painter.end()
    return img, targets
