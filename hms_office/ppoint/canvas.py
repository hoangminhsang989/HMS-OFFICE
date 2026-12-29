"""Vector slide painter, interactive drag/resize SlideCanvasWidget & SlideShowWindow."""

from __future__ import annotations

import base64
import json
import math
from math import cos, pi, sin
import re
import time
from collections.abc import Sequence
from typing import Any

from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QLocale, QPointF, QRectF, QSize, Qt, QTimer, QUrl, Signal
from PySide6.QtGui import (
    QPageLayout,
    QColor,
    QDesktopServices,
    QFont,
    QFontMetricsF,
    QImage,
    QKeyEvent,
    QLinearGradient,
    QMouseEvent,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
    QPolygonF,
    QRadialGradient,
)
from PySide6.QtWidgets import (
    QApplication,
    QDialog,
    QDialogButtonBox,
    QHBoxLayout,
    QInputDialog,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

import hms_office_core
from hms_office.common.i18n import get_suite_language, tr
from hms_office.common.printing import DrawnPages, PrintJob, PrintPages, inside_margins
from hms_office.ppoint.slide_look import (
    Paragraph,
    Run,
    bullet_sign,
    custom_path,
    fill_brush,
    list_numbers,
    own_paint,
    paint_backdrop,
    plain_sign,
    rich_text,
    sign_width,
    slide_look,
    tinted_picture,
    wrap_paragraphs,
)


def takes_text(el: dict[str, Any] | None) -> bool:
    """Whether the text of an element can be edited as one text."""
    kind = str((el or {}).get("kind") or "")
    return bool(el) and kind not in ("image", "line", "object", "table", "chart", "audio", "video") and "connector" not in kind


def number_text(value: float, point: str = ".") -> str:
    value = float(value)
    return str(int(value)) if value.is_integer() and abs(value) < 1e15 else repr(value).replace(".", point)


def read_number(text: str, point: str = ".") -> float:
    """A number as people type it, such as ``1.234.567,5``; ``point`` is the decimal mark of the computer.

    Raises ValueError for other text.
    """
    s = "".join(text.split())
    if not s:
        return 0.0
    marks = [c for c in s if c in ".,"]
    if len(set(marks)) == 2:
        s = s.replace(marks[0], "")
    elif marks and (len(marks) > 1 or marks[0] != point) and re.fullmatch(r"[-+]?\d{1,3}([.,]\d{3})+", s):
        s = s.replace(marks[0], "")
    value = float(s.replace(",", "."))
    if not math.isfinite(value):
        raise ValueError(text)
    return value


_HANDLE_NAMES = ("tl", "t", "tr", "r", "br", "b", "bl", "l")


def _element_handle_points(x: float, y: float, w: float, h: float) -> dict[str, QPointF]:
    mx = x + w * 0.5
    my = y + h * 0.5
    return {
        "tl": QPointF(x, y),
        "t": QPointF(mx, y),
        "tr": QPointF(x + w, y),
        "r": QPointF(x + w, my),
        "br": QPointF(x + w, y + h),
        "b": QPointF(mx, y + h),
        "bl": QPointF(x, y + h),
        "l": QPointF(x, my),
    }


def _int_to_roman(n: int) -> str:
    n = max(1, min(3999, int(n)))
    vals = [
        (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"),
        (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
        (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I"),
    ]
    out: list[str] = []
    for v, sym in vals:
        while n >= v:
            out.append(sym)
            n -= v
    return "".join(out)


def _int_to_alpha(n: int) -> str:
    n = max(1, int(n))
    chars: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        chars.append(chr(ord("A") + rem))
    return "".join(reversed(chars))


def _format_auto_num_prefix(seq_n: int, num_type: str) -> str:
    nt = str(num_type or "").strip()
    if nt == "arabicPlain":
        return str(seq_n)
    if nt in ("alphaLcParenBoth", "alphaUcParenBoth", "romanLcParenBoth", "romanUcParenBoth"):
        text = _int_to_alpha(seq_n) if nt.startswith("alpha") else _int_to_roman(seq_n)
        return f"({text.lower() if 'Lc' in nt else text})"
    if nt == "arabicParenR":
        return f"{seq_n})"
    if nt == "arabicParenBoth":
        return f"({seq_n})"
    if nt == "romanUcPeriod":
        return f"{_int_to_roman(seq_n)}."
    if nt == "romanLcPeriod":
        return f"{_int_to_roman(seq_n).lower()}."
    if nt == "romanUcParenR":
        return f"{_int_to_roman(seq_n)})"
    if nt == "romanLcParenR":
        return f"{_int_to_roman(seq_n).lower()})"
    if nt == "alphaUcPeriod":
        return f"{_int_to_alpha(seq_n)}."
    if nt == "alphaLcPeriod":
        return f"{_int_to_alpha(seq_n).lower()}."
    if nt == "alphaUcParenR":
        return f"{_int_to_alpha(seq_n)})"
    if nt == "alphaLcParenR":
        return f"{_int_to_alpha(seq_n).lower()})"
    return f"{seq_n}."


def _box_blur_rgba(buf: bytearray, w: int, h: int, radius: int) -> bytearray:
    """Fast 2-pass separable box blur for PowerPoint 16 <a:blur rad='...'/> artistic blur."""
    if radius <= 0 or w < 3 or h < 3:
        return buf
    r = min(radius, max(1, min(w, h) // 4))
    tmp = bytearray(len(buf))
    out = bytearray(len(buf))
    win = 2 * r + 1
    for y in range(h):
        row_off = y * w * 4
        for c in range(4):
            acc = 0
            for dx in range(-r, r + 1):
                sx = max(0, min(w - 1, dx))
                acc += buf[row_off + sx * 4 + c]
            for x in range(w):
                tmp[row_off + x * 4 + c] = acc // win
                x_out = max(0, x - r)
                x_in = min(w - 1, x + r + 1)
                acc += buf[row_off + x_in * 4 + c] - buf[row_off + x_out * 4 + c]
    for x in range(w):
        col_off = x * 4
        for c in range(4):
            acc = 0
            for dy in range(-r, r + 1):
                sy = max(0, min(h - 1, dy))
                acc += tmp[sy * w * 4 + col_off + c]
            for y in range(h):
                out[y * w * 4 + col_off + c] = acc // win
                y_out = max(0, y - r)
                y_in = min(h - 1, y + r + 1)
                acc += tmp[y_in * w * 4 + col_off + c] - tmp[y_out * w * 4 + col_off + c]
    return out


def _apply_image_color_effects(im: QImage, el: dict[str, Any]) -> QImage:
    """Apply PowerPoint 16 DrawingML blip effects (<a:alphaModFix>, <a:clrChange>, <a:duotone>, <a:blur>, <a:grayscl>, <a:biLevel>, <a:lum>)."""
    gray = bool(el.get("img_grayscale", False))
    bilevel = max(0, min(100, int(el.get("img_bilevel_thresh") or 0)))
    bright = max(-100, min(100, int(el.get("img_brightness_pct") or 0)))
    contrast = max(-100, min(100, int(el.get("img_contrast_pct") or 0)))
    blur_pt = max(0.0, float(el.get("img_blur_pt", 0.0) or 0.0))
    alpha_pct = float(el.get("img_alpha_pct", 0.0) or 0.0)
    has_alpha = 0.5 <= alpha_pct < 99.95
    tc_raw = str(el.get("img_transparent_color") or "").strip()
    tc_rgb: tuple[int, int, int] | None = None
    if tc_raw:
        tc_c = QColor(tc_raw if tc_raw.startswith("#") else f"#{tc_raw}")
        if tc_c.isValid():
            tc_rgb = (tc_c.red(), tc_c.green(), tc_c.blue())
    cr_from_s = str(el.get("img_clr_repl_from") or "").strip()
    cr_to_s = str(el.get("img_clr_repl_to") or "").strip()
    cr_pair: tuple[tuple[int, int, int], tuple[int, int, int]] | None = None
    if cr_from_s and cr_to_s:
        c_fr = QColor(cr_from_s if cr_from_s.startswith("#") else f"#{cr_from_s}")
        c_to = QColor(cr_to_s if cr_to_s.startswith("#") else f"#{cr_to_s}")
        if c_fr.isValid() and c_to.isValid():
            cr_pair = ((c_fr.red(), c_fr.green(), c_fr.blue()), (c_to.red(), c_to.green(), c_to.blue()))
    dt_dark_s = str(el.get("img_duotone_dark") or "").strip()
    dt_light_s = str(el.get("img_duotone_light") or "").strip()
    dt_pair: tuple[tuple[int, int, int], tuple[int, int, int]] | None = None
    if dt_dark_s and dt_light_s:
        c_dk = QColor(dt_dark_s if dt_dark_s.startswith("#") else f"#{dt_dark_s}")
        c_lt = QColor(dt_light_s if dt_light_s.startswith("#") else f"#{dt_light_s}")
        if c_dk.isValid() and c_lt.isValid():
            dt_pair = ((c_dk.red(), c_dk.green(), c_dk.blue()), (c_lt.red(), c_lt.green(), c_lt.blue()))
    if not (gray or bilevel > 0 or bright != 0 or contrast != 0 or tc_rgb is not None or cr_pair is not None or dt_pair is not None or blur_pt > 0.05 or has_alpha):
        return im
    rgba = im.convertToFormat(QImage.Format.Format_RGBA8888)
    w_im, h_im = rgba.width(), rgba.height()
    if w_im <= 0 or h_im <= 0:
        return im
    ptr = rgba.constBits()
    nbytes = w_im * h_im * 4
    buf = bytearray(ptr[:nbytes])
    b_off = bright * 2.55
    c_fac = max(0.05, 1.0 + contrast / 100.0)
    lut = [max(0, min(255, int(round((v - 128.0) * c_fac + 128.0 + b_off)))) for v in range(256)]
    thr = int(round(bilevel * 2.55))
    has_lum = bright != 0 or contrast != 0
    alpha_scale = max(0.01, min(1.0, alpha_pct / 100.0)) if has_alpha else 1.0
    for idx in range(0, nbytes, 4):
        r0, g0, b0 = buf[idx], buf[idx + 1], buf[idx + 2]
        if tc_rgb is not None and abs(r0 - tc_rgb[0]) <= 24 and abs(g0 - tc_rgb[1]) <= 24 and abs(b0 - tc_rgb[2]) <= 24:
            buf[idx + 3] = 0
            continue
        r, g, b = r0, g0, b0
        if cr_pair is not None:
            fr_c, to_c = cr_pair
            if abs(r - fr_c[0]) <= 28 and abs(g - fr_c[1]) <= 28 and abs(b - fr_c[2]) <= 28:
                r, g, b = to_c
        if has_lum:
            r, g, b = lut[r], lut[g], lut[b]
        if dt_pair is not None:
            lum = (77 * r + 150 * g + 29 * b) >> 8
            t = lum / 255.0
            dk, lt = dt_pair
            buf[idx] = max(0, min(255, int(round(dk[0] + (lt[0] - dk[0]) * t))))
            buf[idx + 1] = max(0, min(255, int(round(dk[1] + (lt[1] - dk[1]) * t))))
            buf[idx + 2] = max(0, min(255, int(round(dk[2] + (lt[2] - dk[2]) * t))))
        elif gray or bilevel > 0:
            lum = (77 * r + 150 * g + 29 * b) >> 8
            if bilevel > 0:
                lum = 255 if lum >= thr else 0
            buf[idx] = buf[idx + 1] = buf[idx + 2] = lum
        else:
            buf[idx], buf[idx + 1], buf[idx + 2] = r, g, b
        if has_alpha:
            buf[idx + 3] = max(0, min(255, int(round(buf[idx + 3] * alpha_scale))))
    if blur_pt > 0.05:
        rad_px = max(1, min(6, int(round(blur_pt * 0.65))))
        buf = _box_blur_rgba(buf, w_im, h_im, rad_px)
    return QImage(bytes(buf), w_im, h_im, w_im * 4, QImage.Format.Format_RGBA8888).copy()


def _make_stroke_pen(
    stroke: str,
    stroke_pt: float,
    pen_style: Qt.PenStyle,
    cap_str: str = "",
    join_str: str = "",
    custom_dash: list[Any] | None = None,
) -> QPen:
    pen = QPen(QColor(stroke), stroke_pt, pen_style)
    if custom_dash:
        pattern: list[float] = []
        for pair in custom_dash:
            if isinstance(pair, (list, tuple)) and len(pair) >= 2:
                d_val = max(0.5, float(pair[0] or 100) / 100.0)
                sp_val = max(0.5, float(pair[1] or 100) / 100.0)
                pattern.extend([d_val, sp_val])
        if len(pattern) >= 2:
            pen.setDashPattern(pattern)
    cap_norm = str(cap_str or "").strip().lower()
    if cap_norm == "rnd":
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
    elif cap_norm == "sq":
        pen.setCapStyle(Qt.PenCapStyle.SquareCap)
    elif cap_norm == "flat":
        pen.setCapStyle(Qt.PenCapStyle.FlatCap)
    join_norm = str(join_str or "").strip().lower()
    if join_norm == "round":
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
    elif join_norm == "bevel":
        pen.setJoinStyle(Qt.PenJoinStyle.BevelJoin)
    elif join_norm == "miter":
        pen.setJoinStyle(Qt.PenJoinStyle.MiterJoin)
        pen.setMiterLimit(8.0)
    return pen


def _build_shape_clip_path(kind: str, rect: QRectF, el: dict[str, Any]) -> QPainterPath:
    """Build exact QPainterPath for a PowerPoint shape for clipped pattern fills & inner shadows."""
    path = QPainterPath()
    x, y, w, h = rect.left(), rect.top(), rect.width(), rect.height()
    if el.get("custom_path"):
        path = custom_path(el["custom_path"], rect)
    elif kind == "roundRect":
        cr_pct = float(el.get("corner_radius_pct", 0.0) or 0.0)
        cr_rad = (min(w, h) * max(0.0, min(50.0, cr_pct)) / 100.0) if cr_pct > 0.05 else 12.0
        path.addRoundedRect(rect, cr_rad, cr_rad)
    elif kind == "ellipse":
        path.addEllipse(rect)
    elif kind == "triangle":
        path.addPolygon(QPolygonF([QPointF(x + w * 0.5, y), QPointF(x + w, y + h), QPointF(x, y + h)]))
        path.closeSubpath()
    elif kind == "diamond":
        path.addPolygon(
            QPolygonF([QPointF(x + w * 0.5, y), QPointF(x + w, y + h * 0.5), QPointF(x + w * 0.5, y + h), QPointF(x, y + h * 0.5)])
        )
        path.closeSubpath()
    elif kind == "rightArrow":
        path.addPolygon(
            QPolygonF([
                QPointF(x, y + h * 0.25), QPointF(x + w * 0.65, y + h * 0.25),
                QPointF(x + w * 0.65, y), QPointF(x + w, y + h * 0.5),
                QPointF(x + w * 0.65, y + h), QPointF(x + w * 0.65, y + h * 0.75),
                QPointF(x, y + h * 0.75),
            ])
        )
        path.closeSubpath()
    elif kind == "star5":
        pts = []
        cx, cy = x + w * 0.5, y + h * 0.5
        r_out, r_in = min(w, h) * 0.5, min(w, h) * 0.22
        for k in range(10):
            ang = -pi / 2 + k * pi / 5
            rad = r_out if k % 2 == 0 else r_in
            pts.append(QPointF(cx + rad * cos(ang), cy + rad * sin(ang)))
        path.addPolygon(QPolygonF(pts))
        path.closeSubpath()
    else:
        path.addRect(rect)
    return path


def _paint_shape_picture_fill(
    p: QPainter,
    kind: str,
    rect: QRectF,
    el: dict[str, Any],
    img_name: str,
    media: dict[str, str],
    tile: bool = False,
) -> bool:
    """Paint PowerPoint 16 DrawingML <a:blipFill> clipped inside a vector shape (stretch or tile)."""
    b64 = media.get(img_name, "")
    if not b64:
        return False
    exact = own_paint(el) or {}
    im = tinted_picture(b64, tuple(exact.get("duotone") or ()))
    if im.isNull():
        return False
    clip_path = _build_shape_clip_path(kind, rect, el)
    p.save()
    try:
        p.setClipPath(clip_path, Qt.ClipOperation.IntersectClip)
        if not float(el.get("img_alpha_pct") or 0.0):
            p.setOpacity(p.opacity() * float(exact.get("image_alpha", 1.0)))
        if tile:
            tw = max(24.0, min(72.0, float(im.width())))
            th = max(24.0, min(72.0, float(im.height())))
            scaled = im.scaled(int(round(tw)), int(round(th)), Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.SmoothTransformation)
            yy = rect.top()
            while yy < rect.bottom():
                xx = rect.left()
                while xx < rect.right():
                    p.drawImage(QRectF(xx, yy, tw, th), scaled)
                    xx += tw
                yy += th
        else:
            p.drawImage(rect, im)
    finally:
        p.restore()
    return True


def _paint_shape_pattern_fill(
    p: QPainter,
    kind: str,
    rect: QRectF,
    el: dict[str, Any],
    pat_prst: str,
    fg_hex: str,
    bg_hex: str,
) -> None:
    """Paint PowerPoint 16 DrawingML <a:pattFill> clipped inside a shape."""
    clip_path = _build_shape_clip_path(kind, rect, el)
    pfg = QColor(fg_hex if fg_hex.startswith("#") else f"#{fg_hex}")
    pbg = QColor(bg_hex if bg_hex.startswith("#") else f"#{bg_hex}")
    p.save()
    p.setClipPath(clip_path, Qt.ClipOperation.IntersectClip)
    p.fillRect(rect, pbg)
    pl = pat_prst.lower()
    pen_w = 2.6 if pl.startswith("wd") else (1.7 if "dk" in pl else 1.2)
    pen_col = QColor(pfg)
    pen_col.setAlpha(190 if pl.startswith("wd") else 145)
    p.setPen(QPen(pen_col, pen_w))
    step = 13.0 if "lg" in pl else (10.5 if pl.startswith("wd") else 8.5)
    x, y, w, h = rect.left(), rect.top(), rect.width(), rect.height()
    if "dndiag" in pl or "diagcross" in pl:
        x0 = x - h
        while x0 < x + w + h:
            p.drawLine(QPointF(x0, y), QPointF(x0 + h, y + h))
            x0 += step
    if "updiag" in pl or "diagcross" in pl:
        x0 = x - h
        while x0 < x + w + h:
            p.drawLine(QPointF(x0, y + h), QPointF(x0 + h, y))
            x0 += step
    if "grid" in pl or "cross" in pl or "horz" in pl or "vert" in pl or "plaid" in pl:
        if "diag" not in pl:
            if "vert" not in pl:
                y0 = y
                while y0 <= y + h:
                    p.drawLine(QPointF(x, y0), QPointF(x + w, y0))
                    y0 += step
            if "horz" not in pl:
                x0 = x
                while x0 <= x + w:
                    p.drawLine(QPointF(x0, y), QPointF(x0, y + h))
                    x0 += step
    if "pct" in pl or "dot" in pl or "sphere" in pl or (
        not any(k in pl for k in ("diag", "grid", "cross", "horz", "vert", "plaid"))
    ):
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(pen_col)
        rad_dot = 2.0 if ("50" in pl or "75" in pl or "90" in pl) else 1.3
        y0 = y + step * 0.5
        while y0 < y + h:
            x0 = x + step * 0.5
            while x0 < x + w:
                p.drawEllipse(QPointF(x0, y0), rad_dot, rad_dot)
                x0 += step
            y0 += step
    p.restore()


def _paint_shape_inner_shadow(p: QPainter, kind: str, rect: QRectF, el: dict[str, Any]) -> None:
    """Paint PowerPoint 16 DrawingML <a:innerShdw> soft top-left interior shadow inside shape."""
    clip_path = _build_shape_clip_path(kind, rect, el)
    p.save()
    p.setClipPath(clip_path, Qt.ClipOperation.IntersectClip)
    p.setBrush(Qt.BrushStyle.NoBrush)
    for step_idx, alpha in ((1, 68), (2, 46), (3, 28), (4, 14)):
        p.save()
        p.translate(step_idx * 1.4, step_idx * 1.6)
        p.setPen(QPen(QColor(15, 23, 42, alpha), step_idx * 2.2))
        p.drawPath(clip_path)
        p.restore()
    p.restore()


def _draw_compound_shape_border(
    p: QPainter,
    kind: str,
    rect: QRectF,
    stroke: str,
    stroke_pt: float,
    pen_style: Qt.PenStyle,
    cmpd: str,
    cap_str: str,
    cr_rad: float = 12.0,
    join_str: str = "",
    custom_dash: list[Any] | None = None,
) -> None:
    """Render PowerPoint 16 compound stroke (<a:ln cmpd='dbl|thickThin|thinThick|tri'>)."""
    lw = max(1.8, float(stroke_pt))
    if cmpd == "dbl":
        specs = ((-0.32 * lw, 0.36 * lw), (0.32 * lw, 0.36 * lw))
    elif cmpd == "thickThin":
        specs = ((-0.26 * lw, 0.50 * lw), (0.34 * lw, 0.24 * lw))
    elif cmpd == "thinThick":
        specs = ((-0.34 * lw, 0.24 * lw), (0.26 * lw, 0.50 * lw))
    elif cmpd == "tri":
        specs = ((-0.38 * lw, 0.22 * lw), (0.0, 0.22 * lw), (0.38 * lw, 0.22 * lw))
    else:
        return
    p.save()
    p.setBrush(Qt.BrushStyle.NoBrush)
    for off, sub_w in specs:
        p.setPen(_make_stroke_pen(stroke, max(0.8, sub_w), pen_style, cap_str, join_str, custom_dash))
        r_sub = rect.adjusted(off, off, -off, -off)
        if r_sub.width() <= 2.0 or r_sub.height() <= 2.0:
            continue
        if kind == "ellipse":
            p.drawEllipse(r_sub)
        elif kind == "roundRect":
            p.drawRoundedRect(r_sub, max(1.0, cr_rad - off), max(1.0, cr_rad - off))
        else:
            p.drawRect(r_sub)
    p.restore()


def _slide_font(p: QPainter, family: str, size_pt: float) -> QFont:
    """A font of ``size_pt`` points of the slide, for a painter whose unit is one such point.

    Qt turns points into pixels of the device (96 per inch on screen, 1200 on a printer), and the
    painter then scales these to the slide a second time.
    """
    device = p.device()
    font = QFont(QFont(family), device)
    font.setPointSizeF(max(0.01, size_pt * 72.0 / max(1, device.logicalDpiY())))
    return font


def _rich_run(p: QPainter, run: dict[str, Any], el: dict[str, Any], fonts: Sequence[str], share: float) -> Run:
    """A run of the file, with letters of ``share`` times their size. ``fonts`` are those of the theme."""
    size = (run["size"] or float(el.get("font_size_pt", 18.0) or 18.0)) * share
    raised = run["raised"] / 100.0
    family = run["font"]
    if family.startswith("+"):
        family, own = fonts[0 if family.startswith("+mj") else 1], fonts[2 if family.startswith("+mj") else 3]
        if own and run["lang"].lower().startswith("vi"):
            family = own
    font = _slide_font(p, family or str(el.get("font_family") or "Calibri"), size * (0.68 if raised else 1.0))
    font.setBold(run["bold"])
    font.setItalic(run["italic"])
    font.setUnderline(run["underline"] == "sng")
    font.setStrikeOut(run["strike"] == "sngStrike")
    if run["caps"]:
        small = run["caps"] == "small"
        font.setCapitalization(QFont.Capitalization.SmallCaps if small else QFont.Capitalization.AllUppercase)
    if run["spacing"]:
        font.setLetterSpacing(QFont.SpacingType.AbsoluteSpacing, max(-20.0, min(100.0, run["spacing"])))
    color = QColor(run["color"]) if run["color"] else None
    if color is not None:
        color.setAlphaF(max(0.0, min(1.0, run["opacity"])))
    return Run(
        run["text"].replace("\t", "    ").replace("\n", "\u2028"),
        font,
        size,
        color,
        QColor(run["highlight"]) if run["highlight"] else None,
        "" if run["underline"] == "sng" else run["underline"],
        run["strike"] == "dblStrike",
        raised * size,
    )


def paint_slide(
    p: QPainter,
    target_rect: QRectF,
    slide: dict[str, Any],
    slide_w: float,
    slide_h: float,
    media: dict[str, str],
    *,
    selected_id: str | None = None,
    show_grid: bool = False,
    anim_states: dict[str, tuple[float, float, float]] | None = None,
    slide_number: int = 1,
    guides: list[dict[str, Any]] | None = None,
    elements_only: bool = False,
    looks: dict[str, Any] | None = None,
    show_comments: bool = False,
    marks: bool = False,
) -> None:
    """Render a slide into ``target_rect`` with HiDPI vector precision.

    ``looks`` are those of the presentation, with what the design puts below the slides.
    ``show_comments`` marks the comments, which only the person who edits should see.
    """
    p.save()
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    p.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
    p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)

    sx = target_rect.width() / max(1.0, slide_w)
    sy = target_rect.height() / max(1.0, slide_h)
    p.translate(target_rect.left(), target_rect.top())
    p.scale(sx, sy)

    def ui_font(family: str, size: float, weight: QFont.Weight = QFont.Weight.Normal) -> QFont:
        """Labels that the editor draws itself: sizes are for a screen of 96 dots per inch."""
        f = _slide_font(p, family, size * 96.0 / 72.0)
        f.setWeight(weight)
        return f

    p.setFont(ui_font("Segoe UI", 9))

    bg_picture = QImage()
    if slide.get("bg_image_name"):
        bg_picture = tinted_picture(media.get(str(slide["bg_image_name"]), ""), ())
    bg = QColor(str(slide.get("bg_color") or "#FFFFFF"))
    bg_pat = str(slide.get("bg_pattern") or "").strip()
    bg_end_s = str(slide.get("bg_gradient_end") or "").strip()
    look = slide_look(slide, looks)
    theme_fonts = (look or {}).get("fonts") or [""] * 4
    if elements_only:
        look = None
    if elements_only or paint_backdrop(p, slide, look, slide_w, slide_h, media):
        pass
    elif not bg_picture.isNull():
        p.drawImage(QRectF(0, 0, slide_w, slide_h), bg_picture)
    elif bg_pat:
        pfg = QColor(str(slide.get("bg_pattern_fg") or "#185ABD"))
        pbg = QColor(str(slide.get("bg_pattern_bg") or slide.get("bg_color") or "#EFF6FF"))
        p.fillRect(QRectF(0, 0, slide_w, slide_h), pbg)
        p.save()
        p.setClipRect(QRectF(0, 0, slide_w, slide_h))
        pen_col = QColor(pfg)
        pen_col.setAlpha(95 if bg_pat.startswith("lt") else 135)
        p.setPen(QPen(pen_col, 1.35))
        step = 16.0 if "lg" in bg_pat.lower() else 12.0
        pl = bg_pat.lower()
        if "dndiag" in pl or "diagcross" in pl:
            x0 = -slide_h
            while x0 < slide_w + slide_h:
                p.drawLine(QPointF(x0, 0.0), QPointF(x0 + slide_h, slide_h))
                x0 += step
        if "updiag" in pl or "diagcross" in pl:
            x0 = -slide_h
            while x0 < slide_w + slide_h:
                p.drawLine(QPointF(x0, slide_h), QPointF(x0 + slide_h, 0.0))
                x0 += step
        if "grid" in pl or "cross" in pl or "horz" in pl or "plaid" in pl:
            if "diag" not in pl:
                if "vert" not in pl:
                    y0 = 0.0
                    while y0 <= slide_h:
                        p.drawLine(QPointF(0.0, y0), QPointF(slide_w, y0))
                        y0 += step
                if "horz" not in pl:
                    x0 = 0.0
                    while x0 <= slide_w:
                        p.drawLine(QPointF(x0, 0.0), QPointF(x0, slide_h))
                        x0 += step
        if "pct" in pl or "dot" in pl or "sphere" in pl or (
            not any(k in pl for k in ("diag", "grid", "cross", "horz", "vert", "plaid"))
        ):
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(pen_col)
            rad_dot = 2.0 if "90" in pl or "50" in pl else 1.4
            y0 = step * 0.5
            while y0 < slide_h:
                x0 = step * 0.5
                while x0 < slide_w:
                    p.drawEllipse(QPointF(x0, y0), rad_dot, rad_dot)
                    x0 += step
                y0 += step
        p.restore()
    elif bg_end_s and bg_end_s.lower() != bg.name().lower():
        ang_deg = float(slide.get("bg_gradient_angle_deg", 90.0) if slide.get("bg_gradient_angle_deg") is not None else 90.0)
        rad = ang_deg * pi / 180.0
        dx = cos(rad) * slide_w * 0.5
        dy = sin(rad) * slide_h * 0.5
        cx_s, cy_s = slide_w * 0.5, slide_h * 0.5
        grad = QLinearGradient(cx_s - dx, cy_s - dy, cx_s + dx, cy_s + dy)
        grad.setColorAt(0.0, bg)
        grad.setColorAt(1.0, QColor(bg_end_s))
        p.fillRect(QRectF(0, 0, slide_w, slide_h), grad)
    else:
        p.fillRect(QRectF(0, 0, slide_w, slide_h), bg)

    if look and not slide.get("hide_master_shapes"):
        for part in ((looks or {}).get(look.get("under") or ""), look):
            if part and part.get("elements"):
                paint_slide(p, QRectF(0, 0, slide_w, slide_h), part, slide_w, slide_h, media, elements_only=True)

    if show_grid:
        p.setPen(QPen(QColor(148, 163, 184, 90), 0.7, Qt.PenStyle.DotLine))
        gx = 48.0
        while gx < slide_w:
            p.drawLine(QPointF(gx, 0.0), QPointF(gx, slide_h))
            gx += 48.0
        gy = 48.0
        while gy < slide_h:
            p.drawLine(QPointF(0.0, gy), QPointF(slide_w, gy))
            gy += 48.0
        p.setPen(QPen(QColor(196, 62, 28, 125), 0.9, Qt.PenStyle.DashLine))
        p.drawLine(QPointF(slide_w * 0.5, 0.0), QPointF(slide_w * 0.5, slide_h))
        p.drawLine(QPointF(0.0, slide_h * 0.5), QPointF(slide_w, slide_h * 0.5))

    for el in slide.get("elements") or []:
        if bool(el.get("hidden", False)):
            continue
        x = float(el.get("x_pt", 0.0))
        y = float(el.get("y_pt", 0.0))
        w = max(0.1, float(el.get("w_pt", 100.0)))
        h = max(0.1, float(el.get("h_pt", 50.0)))
        rect = QRectF(x, y, w, h)
        kind = str(el.get("kind") or "textbox")
        rot_deg = float(el.get("rotation_deg", 0.0) or 0.0)
        el_id = str(el.get("id") or "")
        anim_op, anim_dy, anim_sc = (anim_states or {}).get(el_id, (1.0, 0.0, 1.0))
        if anim_op <= 0.01:
            continue

        p.save()
        if anim_op < 0.999:
            p.setOpacity(p.opacity() * max(0.0, min(1.0, anim_op)))
        cx_el, cy_el = x + w * 0.5, y + h * 0.5
        if abs(anim_dy) > 0.01:
            p.translate(0.0, anim_dy)
        if abs(rot_deg) > 0.01 or abs(anim_sc - 1.0) > 0.005:
            p.translate(cx_el, cy_el)
            if abs(rot_deg) > 0.01:
                p.rotate(rot_deg)
            if abs(anim_sc - 1.0) > 0.005:
                p.scale(anim_sc, anim_sc)
            p.translate(-cx_el, -cy_el)

        fill = str(el.get("fill_color") or "")
        stroke = str(el.get("stroke_color") or "")
        stroke_pt = float(el.get("stroke_pt", 1.2))
        flip_h = bool(el.get("flip_h", False))
        flip_v = bool(el.get("flip_v", False))
        dash_str = str(el.get("stroke_dash") or "").strip().lower()
        pen_style = (
            Qt.PenStyle.DashLine
            if dash_str == "dash"
            else (Qt.PenStyle.DotLine if dash_str == "dot" else Qt.PenStyle.SolidLine)
        )
        has_shadow = bool(el.get("shadow", False))
        prst_shdw = str(el.get("preset_shadow") or "").strip()
        prst_shdw_col = str(el.get("preset_shadow_color") or "").strip()
        glow_col_s = str(el.get("glow_color") or "").strip()
        glow_rad_pt = float(el.get("glow_radius_pt", 0.0) or 0.0)
        soft_edge_pt = float(el.get("soft_edge_pt", 0.0) or 0.0)
        has_reflection = bool(el.get("reflection", False))
        if (flip_h or flip_v) and kind not in ("table", "chart"):
            p.save()
            p.translate(cx_el, cy_el)
            p.scale(-1.0 if flip_h else 1.0, -1.0 if flip_v else 1.0)
            p.translate(-cx_el, -cy_el)
        if glow_col_s and glow_rad_pt > 0.2 and kind not in ("image", "table", "line", "chart"):
            gc_base = QColor(glow_col_s)
            if gc_base.isValid():
                p.setPen(Qt.PenStyle.NoPen)
                for step in (3, 2, 1):
                    pad = glow_rad_pt * (step / 2.2)
                    grect = rect.adjusted(-pad, -pad, pad, pad)
                    gc = QColor(gc_base)
                    gc.setAlpha(int(26 * (4 - step)))
                    p.setBrush(gc)
                    if kind == "ellipse":
                        p.drawEllipse(grect)
                    elif kind == "roundRect":
                        cr_pct = float(el.get("corner_radius_pct", 0.0) or 0.0)
                        cr_rad = (min(w, h) * max(0.0, min(50.0, cr_pct)) / 100.0) if cr_pct > 0.05 else 12.0
                        p.drawRoundedRect(grect, cr_rad + pad * 0.5, cr_rad + pad * 0.5)
                    else:
                        p.drawRect(grect)
        if has_reflection and kind not in ("image", "table", "line", "chart") and fill:
            rf_h = min(h * 0.42, 46.0)
            rgrad = QLinearGradient(x, y + h + 2.0, x, y + h + 2.0 + rf_h)
            rc0 = QColor(fill)
            rc0.setAlpha(82)
            rc1 = QColor(fill)
            rc1.setAlpha(0)
            rgrad.setColorAt(0.0, rc0)
            rgrad.setColorAt(1.0, rc1)
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(rgrad)
            rf_rect = QRectF(x, y + h + 2.0, w, rf_h)
            if kind == "roundRect":
                p.drawRoundedRect(rf_rect, 10.0, 10.0)
            elif kind == "ellipse":
                p.drawEllipse(rf_rect)
            else:
                p.drawRect(rf_rect)
        if soft_edge_pt > 0.2 and kind not in ("image", "table", "line", "chart") and fill:
            sc_base = QColor(fill)
            if sc_base.isValid():
                p.setPen(Qt.PenStyle.NoPen)
                for step in (3, 2, 1):
                    pad = soft_edge_pt * (step / 2.5)
                    srect_se = rect.adjusted(-pad, -pad, pad, pad)
                    sc = QColor(sc_base)
                    sc.setAlpha(int(28 * (4 - step)))
                    p.setBrush(sc)
                    if kind == "ellipse":
                        p.drawEllipse(srect_se)
                    elif kind == "roundRect":
                        p.drawRoundedRect(srect_se, 12.0 + pad * 0.4, 12.0 + pad * 0.4)
                    else:
                        p.drawRect(srect_se)
        if (has_shadow or prst_shdw) and kind not in ("image", "table", "line") and (fill or stroke):
            if prst_shdw:
                dx_sh, dy_sh, alpha_sh = (7.0, 8.0, 88) if prst_shdw in ("shdw14", "shdw13", "shdw19", "shdw20") else (5.0, 6.0, 72)
                srect = rect.translated(dx_sh, dy_sh)
                sc_p = QColor(prst_shdw_col) if (prst_shdw_col and QColor(prst_shdw_col).isValid()) else QColor(15, 23, 42)
                sc_p.setAlpha(alpha_sh)
                p.setPen(Qt.PenStyle.NoPen)
                p.setBrush(sc_p)
            else:
                srect = rect.translated(4.0, 5.0)
                p.setPen(Qt.PenStyle.NoPen)
                p.setBrush(QColor(15, 23, 42, 62))
            if kind == "roundRect":
                cr_pct = float(el.get("corner_radius_pct", 0.0) or 0.0)
                cr_rad = (min(w, h) * max(0.0, min(50.0, cr_pct)) / 100.0) if cr_pct > 0.05 else 12.0
                p.drawRoundedRect(srect, cr_rad, cr_rad)
            elif kind == "ellipse":
                p.drawEllipse(srect)
            elif kind == "triangle":
                p.drawPolygon(QPolygonF([QPointF(srect.left() + w * 0.5, srect.top()), QPointF(srect.right(), srect.bottom()), QPointF(srect.left(), srect.bottom())]))
            elif kind == "diamond":
                p.drawPolygon(QPolygonF([QPointF(srect.left() + w * 0.5, srect.top()), QPointF(srect.right(), srect.top() + h * 0.5), QPointF(srect.left() + w * 0.5, srect.bottom()), QPointF(srect.left(), srect.top() + h * 0.5)]))
            elif kind == "rightArrow":
                sx0, sy0 = srect.left(), srect.top()
                p.drawPolygon(QPolygonF([
                    QPointF(sx0, sy0 + h * 0.25), QPointF(sx0 + w * 0.65, sy0 + h * 0.25),
                    QPointF(sx0 + w * 0.65, sy0), QPointF(sx0 + w, sy0 + h * 0.5),
                    QPointF(sx0 + w * 0.65, sy0 + h), QPointF(sx0 + w * 0.65, sy0 + h * 0.75),
                    QPointF(sx0, sy0 + h * 0.75),
                ]))
            elif kind == "freeform" or bool(el.get("custom_path")):
                cpath_cmds = el.get("custom_path") or []
                if cpath_cmds:
                    sx0, sy0 = srect.left(), srect.top()
                    ff_sh = QPainterPath()
                    started_sh = False
                    for cmd in cpath_cmds:
                        if not isinstance(cmd, dict):
                            continue
                        op = str(cmd.get("op") or "L").strip().upper()
                        raw_pts = cmd.get("pts") or []
                        if op == "Z":
                            ff_sh.closeSubpath()
                            continue
                        if op == "C" and len(raw_pts) >= 3:
                            c1x = sx0 + max(0.0, min(1.0, float(raw_pts[0][0]))) * w
                            c1y = sy0 + max(0.0, min(1.0, float(raw_pts[0][1]))) * h
                            c2x = sx0 + max(0.0, min(1.0, float(raw_pts[1][0]))) * w
                            c2y = sy0 + max(0.0, min(1.0, float(raw_pts[1][1]))) * h
                            px_c = sx0 + max(0.0, min(1.0, float(raw_pts[2][0]))) * w
                            py_c = sy0 + max(0.0, min(1.0, float(raw_pts[2][1]))) * h
                            if not started_sh:
                                ff_sh.moveTo(c1x, c1y)
                                started_sh = True
                            ff_sh.cubicTo(c1x, c1y, c2x, c2y, px_c, py_c)
                        elif op == "Q" and len(raw_pts) >= 2:
                            qx = sx0 + max(0.0, min(1.0, float(raw_pts[0][0]))) * w
                            qy = sy0 + max(0.0, min(1.0, float(raw_pts[0][1]))) * h
                            px_c = sx0 + max(0.0, min(1.0, float(raw_pts[1][0]))) * w
                            py_c = sy0 + max(0.0, min(1.0, float(raw_pts[1][1]))) * h
                            if not started_sh:
                                ff_sh.moveTo(qx, qy)
                                started_sh = True
                            ff_sh.quadTo(qx, qy, px_c, py_c)
                        elif op == "A" and len(raw_pts) >= 2:
                            arx = max(1.0, abs(float(raw_pts[0][0])) * w)
                            ary = max(1.0, abs(float(raw_pts[0][1])) * h)
                            st_deg = float(raw_pts[1][0])
                            sw_deg = float(raw_pts[1][1])
                            cur_pt = ff_sh.currentPosition() if started_sh else QPointF(sx0 + w * 0.5, sy0 + h * 0.5)
                            if not started_sh:
                                ff_sh.moveTo(cur_pt)
                                started_sh = True
                            st_rad = st_deg * pi / 180.0
                            acx = cur_pt.x() - arx * cos(st_rad)
                            acy = cur_pt.y() - ary * sin(st_rad)
                            ff_sh.arcTo(QRectF(acx - arx, acy - ary, 2.0 * arx, 2.0 * ary), -st_deg, -sw_deg)
                        elif len(raw_pts) >= 1:
                            px_c = sx0 + max(0.0, min(1.0, float(raw_pts[0][0]))) * w
                            py_c = sy0 + max(0.0, min(1.0, float(raw_pts[0][1]))) * h
                            if op == "M" or not started_sh:
                                ff_sh.moveTo(px_c, py_c)
                                started_sh = True
                            else:
                                ff_sh.lineTo(px_c, py_c)
                    p.drawPath(ff_sh)
                else:
                    p.drawRect(srect)
            elif kind == "star5":
                spts = []
                scx, scy = srect.left() + w * 0.5, srect.top() + h * 0.5
                r_out, r_in = min(w, h) * 0.5, min(w, h) * 0.22
                for k in range(10):
                    ang = -pi / 2 + k * pi / 5
                    rad = r_out if k % 2 == 0 else r_in
                    spts.append(QPointF(scx + rad * cos(ang), scy + rad * sin(ang)))
                p.drawPolygon(QPolygonF(spts))
            else:
                p.drawRect(srect)
        exact = own_paint(el)
        if fill:
            fcol = QColor(fill)
            fop = max(0.05, min(1.0, float(el.get("fill_opacity", 1.0) or 1.0)))
            f_end_s = str(el.get("fill_gradient_end") or "").strip()
            f_mid_s = str(el.get("fill_gradient_mid_color") or "").strip()
            f_gtype = str(el.get("fill_gradient_type") or "").strip().lower()
            if exact and exact.get("stops"):
                p.setBrush(fill_brush(exact, rect))
            elif (f_end_s and f_end_s.lower() != fcol.name().lower()) or f_mid_s:
                c0 = QColor(fcol)
                c1 = QColor(f_end_s if f_end_s else fcol.name())
                c_mid = QColor(f_mid_s) if f_mid_s else QColor()
                if fop < 0.999:
                    c0.setAlphaF(fop)
                    c1.setAlphaF(fop)
                    if c_mid.isValid():
                        c_mid.setAlphaF(fop)
                if f_gtype in ("circle", "rect", "shape"):
                    fgrad = QRadialGradient(QPointF(cx_el, cy_el), max(w, h) * 0.56)
                else:
                    fg_ang = float(el.get("fill_gradient_angle_deg", 90.0) if el.get("fill_gradient_angle_deg") is not None else 90.0)
                    frad = fg_ang * pi / 180.0
                    fdx = cos(frad) * w * 0.5
                    fdy = sin(frad) * h * 0.5
                    fgrad = QLinearGradient(cx_el - fdx, cy_el - fdy, cx_el + fdx, cy_el + fdy)
                fgrad.setColorAt(0.0, c0)
                if c_mid.isValid():
                    mid_pos = max(0.02, min(0.98, float(el.get("fill_gradient_mid_pos") or 0.5)))
                    fgrad.setColorAt(mid_pos, c_mid)
                fgrad.setColorAt(1.0, c1)
                p.setBrush(fgrad)
            else:
                if fop < 0.999:
                    fcol.setAlphaF(fop)
                p.setBrush(fcol)
        else:
            p.setBrush(Qt.BrushStyle.NoBrush)
        stroke_cmpd = str(el.get("stroke_compound") or "").strip()
        stroke_cap = str(el.get("stroke_cap") or "").strip()
        stroke_join = str(el.get("stroke_join") or "").strip()
        stroke_cdash = list(el.get("stroke_custom_dash") or [])
        sp_pattern = str(el.get("fill_pattern") or "").strip()
        sp_img = str(el.get("fill_image_name") or "").strip()
        has_sp_img = bool(sp_img and sp_img in media and kind not in ("image", "table", "chart", "line"))
        is_compound_border = bool(stroke) and stroke_cmpd in ("dbl", "thickThin", "thinThick", "tri")
        if (sp_pattern or has_sp_img) and kind not in ("image", "table", "chart", "line"):
            p.setBrush(Qt.BrushStyle.NoBrush)
        if stroke and not (is_compound_border and kind in ("rect", "roundRect", "ellipse", "textbox")):
            p.setPen(_make_stroke_pen(stroke, stroke_pt, pen_style, stroke_cap, stroke_join, stroke_cdash))
        else:
            p.setPen(Qt.PenStyle.NoPen)

        if kind == "image":
            b64 = media.get(str(el.get("image_name") or ""), "")
            if b64:
                try:
                    im = tinted_picture(b64, ())
                    if not im.isNull():
                        im = _apply_image_color_effects(im, el)
                        cl = max(0.0, min(0.49, float(el.get("crop_left", 0.0) or 0.0)))
                        ct = max(0.0, min(0.49, float(el.get("crop_top", 0.0) or 0.0)))
                        cr = max(0.0, min(0.49, float(el.get("crop_right", 0.0) or 0.0)))
                        cb = max(0.0, min(0.49, float(el.get("crop_bottom", 0.0) or 0.0)))
                        if bool(el.get("shadow", False)):
                            p.save()
                            p.setPen(Qt.PenStyle.NoPen)
                            p.setBrush(QColor(15, 23, 42, 58))
                            p.drawRoundedRect(rect.translated(4.5, 5.5), 2.0, 2.0)
                            p.restore()
                        if cl > 0.0005 or ct > 0.0005 or cr > 0.0005 or cb > 0.0005:
                            iw, ih = float(im.width()), float(im.height())
                            src_r = QRectF(
                                iw * cl,
                                ih * ct,
                                max(1.0, iw * max(0.02, 1.0 - cl - cr)),
                                max(1.0, ih * max(0.02, 1.0 - ct - cb)),
                            )
                            p.drawImage(rect, im, src_r)
                        else:
                            p.drawImage(rect, im)
                        if stroke:
                            p.save()
                            try:
                                p.setPen(_make_stroke_pen(stroke, max(0.75, stroke_pt), pen_style, stroke_cap, stroke_join, stroke_cdash))
                                p.setBrush(Qt.BrushStyle.NoBrush)
                                p.drawRect(rect)
                            finally:
                                p.restore()
                except Exception:
                    pass
            else:
                p.setPen(QPen(QColor("#94A3B8"), 1.2, Qt.PenStyle.DashLine))
                p.drawRect(rect)
        elif kind == "object":
            obj = el.get("object") or {}
            pw, ph = obj.get("preview_size") or (w, h)
            if obj.get("preview"):
                paint_slide(p, rect, {"elements": obj["preview"]}, pw, ph, media, elements_only=True)
            else:
                p.setPen(QPen(QColor("#94A3B8"), 1.2, Qt.PenStyle.DashLine))
                p.drawRect(rect)
                p.setPen(QColor("#475569"))
                p.drawText(rect, Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, str(el.get("name") or ""))
        elif kind == "audio":
            p.save()
            try:
                p.setPen(Qt.PenStyle.NoPen)
                p.setBrush(QColor(15, 23, 42, 26))
                p.drawRoundedRect(rect.translated(2.5, 3.5), 10.0, 10.0)
                p.setBrush(QColor("#FFFFFF"))
                p.setPen(QPen(QColor("#0F6CBD"), 1.6))
                p.drawRoundedRect(rect, 10.0, 10.0)
                # Left accent badge with speaker glyph
                icon_w = min(62.0, max(36.0, h * 0.68))
                icon_r = QRectF(x + 12.0, y + (h - icon_w) * 0.5, icon_w, icon_w)
                p.setPen(Qt.PenStyle.NoPen)
                p.setBrush(QColor("#EFF6FF"))
                p.drawEllipse(icon_r)
                # Vector speaker cone
                icx, icy = icon_r.center().x(), icon_r.center().y()
                sr = icon_w * 0.28
                spk_poly = QPolygonF([
                    QPointF(icx - sr * 0.95, icy - sr * 0.42),
                    QPointF(icx - sr * 0.35, icy - sr * 0.42),
                    QPointF(icx + sr * 0.25, icy - sr * 0.95),
                    QPointF(icx + sr * 0.25, icy + sr * 0.95),
                    QPointF(icx - sr * 0.35, icy + sr * 0.42),
                    QPointF(icx - sr * 0.95, icy + sr * 0.42),
                ])
                p.setBrush(QColor("#0F6CBD"))
                p.drawPolygon(spk_poly)
                p.setBrush(Qt.BrushStyle.NoBrush)
                p.setPen(QPen(QColor("#0F6CBD"), 1.7, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
                for arc_scale in (0.65, 1.05):
                    ar = sr * arc_scale
                    p.drawArc(QRectF(icx + sr * 0.05 - ar * 0.35, icy - ar, ar * 1.4, ar * 2.0), -42 * 16, 84 * 16)
                # Title + volume badge + waveform track
                tx_l = icon_r.right() + 14.0
                play_d = min(38.0, max(26.0, h * 0.40))
                play_r = QRectF(rect.right() - play_d - 14.0, y + (h - play_d) * 0.5, play_d, play_d)
                tx_w = max(60.0, play_r.left() - tx_l - 12.0)
                aname = str(el.get("audio_name") or "Embedded Audio.wav")
                vol_pct = max(0, min(100, int(el.get("audio_volume_pct") or 80)))
                auto_lbl = "Auto-Play" if bool(el.get("audio_auto_play", False)) else "Click to Play"
                af = ui_font("Segoe UI", 11)
                af.setBold(True)
                p.setFont(af)
                p.setPen(QColor("#0F172A"))
                p.drawText(QRectF(tx_l, y + 12.0, tx_w, 20.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, aname)
                sf = ui_font("Segoe UI", 8.5)
                p.setFont(sf)
                p.setPen(QColor("#475569"))
                p.drawText(
                    QRectF(tx_l, y + 32.0, tx_w, 16.0),
                    Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
                    f"Embedded Audio  |  Vol {vol_pct}%  |  {auto_lbl}",
                )
                # Decorative vector waveform bars
                wf_top = y + 54.0
                wf_h = max(14.0, h - 66.0)
                bars = (0.35, 0.72, 0.95, 0.55, 0.84, 1.0, 0.62, 0.44, 0.88, 0.68, 0.40, 0.76, 0.52, 0.30, 0.64, 0.46)
                n_bars = len(bars)
                bw = max(3.0, min(8.0, (tx_w - (n_bars - 1) * 4.0) / n_bars))
                p.setPen(Qt.PenStyle.NoPen)
                for bi, frac in enumerate(bars):
                    bh = max(4.0, wf_h * frac)
                    bx = tx_l + bi * (bw + 4.0)
                    if bx + bw > tx_l + tx_w:
                        break
                    by = wf_top + (wf_h - bh) * 0.5
                    p.setBrush(QColor("#0F6CBD") if bi < int(n_bars * vol_pct / 100.0) else QColor("#CBD5E1"))
                    p.drawRoundedRect(QRectF(bx, by, bw, bh), bw * 0.45, bw * 0.45)
                # Circular Play button
                p.setBrush(QColor("#0F6CBD"))
                p.drawEllipse(play_r)
                pcx, pcy = play_r.center().x(), play_r.center().y()
                pr = play_d * 0.24
                p.setBrush(QColor("#FFFFFF"))
                p.drawPolygon(QPolygonF([
                    QPointF(pcx - pr * 0.55, pcy - pr),
                    QPointF(pcx + pr * 1.15, pcy),
                    QPointF(pcx - pr * 0.55, pcy + pr),
                ]))
            finally:
                p.restore()
        elif kind == "table":
            rows = el.get("table_rows") or []
            if rows:
                nr = len(rows)
                nc = max(len(r) for r in rows) or 1
                cw = w / nc
                rh = h / nr
                tbl_last_row = bool(el.get("table_last_row", False))
                tbl_first_col = bool(el.get("table_first_col", False))
                tbl_last_col = bool(el.get("table_last_col", False))
                tbl_band_col = bool(el.get("table_band_col", False))
                tbl_sid = str(el.get("table_style_id") or "").strip().upper()
                _style_accents = {
                    "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}": ("#185ABD", "#DBEAFE", "#EFF6FF"),
                    "{D7AC3CCA-C797-4891-BE02-D94E43425B78}": ("#0F766E", "#CCFBF1", "#F0FDFA"),
                    "{93296810-A885-4BE3-A3E7-6D5BEEA58F35}": ("#7C3AED", "#EDE9FE", "#F5F3FF"),
                    "{2D5ABB26-0587-4C30-8999-92F81FD0307C}": ("#334155", "#E2E8F0", "#F8FAFC"),
                }
                hdr_acc, last_acc, band_acc = _style_accents.get(tbl_sid, ("#C43E1C", "#FDE7DF", "#F8FAFC"))
                merge_map: dict[tuple[int, int], tuple[int, int]] = {}
                covered_cells: set[tuple[int, int]] = set()
                for m in el.get("table_merges") or []:
                    if not isinstance(m, dict):
                        continue
                    mr = int(m.get("row", 0))
                    mc = int(m.get("col", 0))
                    rs = max(1, min(int(m.get("row_span", 1)), nr - mr))
                    cs = max(1, min(int(m.get("col_span", 1)), nc - mc))
                    if 0 <= mr < nr and 0 <= mc < nc and (rs > 1 or cs > 1):
                        merge_map[(mr, mc)] = (rs, cs)
                        for rr in range(mr, mr + rs):
                            for cc in range(mc, mc + cs):
                                if (rr, cc) != (mr, mc):
                                    covered_cells.add((rr, cc))
                cstyle_map: dict[tuple[int, int], dict[str, Any]] = {}
                for cs_item in el.get("table_cell_styles") or []:
                    if isinstance(cs_item, dict):
                        cstyle_map[(int(cs_item.get("row", -1)), int(cs_item.get("col", -1)))] = cs_item
                for ri, row in enumerate(rows):
                    is_hdr = ri == 0
                    is_last_r = tbl_last_row and nr > 1 and ri == nr - 1
                    for ci in range(nc):
                        if (ri, ci) in covered_cells:
                            continue
                        rs, cs = merge_map.get((ri, ci), (1, 1))
                        is_first_c = tbl_first_col and ci == 0 and not is_hdr
                        is_last_c = tbl_last_col and nc > 1 and (ci + cs - 1) == nc - 1 and not is_hdr
                        cr = QRectF(x + ci * cw, y + ri * rh, cw * cs, rh * rs)
                        st = cstyle_map.get((ri, ci)) or {}
                        custom_bg = str(st.get("fill_color") or "").strip()
                        if custom_bg and QColor(custom_bg).isValid():
                            bg_hex = custom_bg
                        elif is_hdr:
                            bg_hex = hdr_acc
                        elif is_last_r:
                            bg_hex = last_acc
                        elif is_first_c or is_last_c:
                            bg_hex = "#EEF2F7" if ri % 2 else "#E2E8F0"
                        elif tbl_band_col and ci % 2 == 1:
                            bg_hex = band_acc if ri % 2 == 0 else "#E8F1FD"
                        else:
                            bg_hex = band_acc if ri % 2 else "#FFFFFF"
                        p.fillRect(cr, QColor(bg_hex))
                        p.setPen(QPen(QColor("#CBD5E1"), 1.0))
                        p.drawRect(cr)
                        diag_down = str(st.get("diag_down_color") or "").strip()
                        diag_up = str(st.get("diag_up_color") or "").strip()
                        diag_w = max(1.0, float(st.get("diag_width_pt") or 1.6))
                        if diag_down and QColor(diag_down).isValid():
                            p.setPen(QPen(QColor(diag_down), diag_w))
                            p.drawLine(cr.topLeft(), cr.bottomRight())
                        if diag_up and QColor(diag_up).isValid():
                            p.setPen(QPen(QColor(diag_up), diag_w))
                            p.drawLine(cr.bottomLeft(), cr.topRight())
                        if is_last_r:
                            p.setPen(QPen(QColor(hdr_acc), 1.8))
                            p.drawLine(cr.topLeft(), cr.topRight())
                        custom_tc = str(st.get("text_color") or "").strip()
                        txt_col = QColor(custom_tc) if (custom_tc and QColor(custom_tc).isValid()) else QColor("#FFFFFF" if is_hdr else "#1F1F1F")
                        p.setPen(txt_col)
                        cell_pt = float(st.get("font_size_pt") or 0.0) or (18.0 if el.get("table_look_from_style") else 14.0)
                        f = _slide_font(p, "Calibri", cell_pt)
                        if st.get("bold") is not None:
                            f.setBold(bool(st.get("bold")))
                        else:
                            f.setBold(is_hdr or is_last_r or is_first_c or is_last_c)
                        p.setFont(f)
                        al_s = str(st.get("align") or "").strip().lower()
                        if al_s in ("center", "ctr"):
                            al_flag = Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignHCenter
                        elif al_s in ("right", "r"):
                            al_flag = Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignRight
                        else:
                            al_flag = Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft
                        txt = str(row[ci] if ci < len(row) else "")
                        p.drawText(cr.adjusted(6, 2, -6, -2), al_flag, txt)
        elif kind == "chart":
            cdata = el.get("chart") or {}
            palette = ("#C43E1C", "#185ABD", "#0F766E", "#D97706", "#7C3AED", "#2563EB")
            ctype = str(cdata.get("chart_type") or "bar").strip().lower()
            ctitle = str(cdata.get("title") or "").strip()
            cat_ax_title = str(cdata.get("cat_axis_title") or "").strip()
            val_ax_title = str(cdata.get("val_axis_title") or "").strip()
            show_labels = bool(cdata.get("show_data_labels", False))
            leg_pos = str(cdata.get("legend_pos") or "b").strip().lower()
            trendline_type = str(cdata.get("trendline_type") or "").strip().lower()
            show_data_table = bool(cdata.get("show_data_table", False))
            minor_gridlines = bool(cdata.get("minor_gridlines", False))
            cats = [str(c) for c in (cdata.get("categories") or [])]
            series = list(cdata.get("series") or [])
            # Card backdrop
            p.setPen(QPen(QColor("#CBD5E1"), 1.2))
            p.setBrush(QColor(fill or "#FFFFFF"))
            p.drawRoundedRect(rect, 6.0, 6.0)
            title_h = 26.0 if ctitle else 8.0
            if ctitle:
                p.setPen(QColor("#0F172A"))
                tf = _slide_font(p, "Calibri", 14.0)
                tf.setBold(True)
                p.setFont(tf)
                p.drawText(QRectF(x + 8.0, y + 4.0, w - 16.0, 22.0), Qt.AlignmentFlag.AlignCenter, ctitle)
            use_dtable = show_data_table and bool(series) and ctype not in ("pie", "pie_3d", "pie_of_pie", "bar_of_pie", "doughnut", "radar", "scatter", "bubble")
            has_sec_axis = (
                bool(series)
                and ctype not in ("pie", "pie_3d", "pie_of_pie", "bar_of_pie", "doughnut", "radar", "scatter", "bubble", "bar_h", "bar_h_stacked", "bar_h_percent", "bar_stacked", "bar_percent", "area_stacked", "area_percent")
                and any(bool(s.get("secondary_axis", False)) for s in series)
            )
            sec_val_ax_title = str(cdata.get("secondary_val_axis_title") or "").strip() if has_sec_axis else ""
            dtable_rows_n = min(len(series), 3) + 1 if use_dtable else 0
            dtable_h = float(dtable_rows_n * 14 + 6) if use_dtable else 0.0
            has_leg = bool(series) and leg_pos != "none" and not use_dtable
            leg_top = 18.0 if (has_leg and leg_pos in ("t", "top")) else 0.0
            cat_ax_h = 14.0 if (cat_ax_title and not use_dtable and ctype not in ("pie", "pie_3d", "pie_of_pie", "bar_of_pie", "doughnut", "radar")) else 0.0
            leg_bot = (
                dtable_h
                if use_dtable
                else ((24.0 if (has_leg and leg_pos not in ("t", "top", "r", "right", "l", "left")) else 8.0) + cat_ax_h)
            )
            leg_right = 66.0 if (has_leg and leg_pos in ("r", "right")) else 18.0
            if has_sec_axis:
                leg_right = max(leg_right, 52.0 + (16.0 if sec_val_ax_title else 0.0))
            left_pad = 64.0 if (use_dtable or ctype in ("bar_h", "bar_h_stacked", "bar_h_percent")) else 42.0
            if val_ax_title and ctype not in ("pie", "pie_3d", "pie_of_pie", "bar_of_pie", "doughnut", "radar"):
                left_pad += 16.0
            if has_leg and leg_pos in ("l", "left"):
                left_pad += 54.0
            plot_r = QRectF(
                x + left_pad,
                y + title_h + leg_top + 6.0,
                max(40.0, w - left_pad - leg_right),
                max(36.0, h - title_h - leg_top - leg_bot - (12.0 if use_dtable else 26.0)),
            )
            if sec_val_ax_title:
                p.save()
                p.setPen(QColor("#C43E1C"))
                af_s = ui_font("Calibri", 9)
                af_s.setBold(True)
                p.setFont(af_s)
                p.translate(x + w - 11.0, plot_r.center().y())
                p.rotate(90.0)
                p.drawText(QRectF(-plot_r.height() * 0.5, -8.0, plot_r.height(), 16.0), Qt.AlignmentFlag.AlignCenter, sec_val_ax_title[:28])
                p.restore()
            if cat_ax_title and not use_dtable and ctype not in ("pie", "pie_3d", "doughnut", "radar"):
                p.setPen(QColor("#475569"))
                af = ui_font("Calibri", 9)
                af.setBold(True)
                p.setFont(af)
                p.drawText(QRectF(plot_r.left(), plot_r.bottom() + 17.0, plot_r.width(), 14.0), Qt.AlignmentFlag.AlignCenter, cat_ax_title[:28])
            if val_ax_title and ctype not in ("pie", "pie_3d", "doughnut", "radar"):
                p.save()
                p.setPen(QColor("#475569"))
                af = ui_font("Calibri", 9)
                af.setBold(True)
                p.setFont(af)
                p.translate(x + 12.0, plot_r.center().y())
                p.rotate(-90.0)
                p.drawText(QRectF(-plot_r.height() * 0.5, -8.0, plot_r.height(), 16.0), Qt.AlignmentFlag.AlignCenter, val_ax_title[:28])
                p.restore()
            if ctype in ("surface3d", "surface3d_wireframe", "surface", "surface_wireframe") and series:
                is_wire = ctype in ("surface3d_wireframe", "surface_wireframe")
                is_3d_surf = ctype in ("surface3d", "surface3d_wireframe")
                n_ser_s = max(2, len(series))
                n_cat_s = max(2, len(cats), max((len(s.get("values") or []) for s in series), default=2))
                z_grid: list[list[float]] = []
                all_z: list[float] = []
                for si in range(n_ser_s):
                    ser_obj = series[si] if si < len(series) else series[-1]
                    svals = [float(v or 0.0) for v in (ser_obj.get("values") or [])]
                    row_z = [svals[ci] if ci < len(svals) else (svals[-1] if svals else 0.0) for ci in range(n_cat_s)]
                    z_grid.append(row_z)
                    all_z.extend(row_z)
                z_lo = min(all_z) if all_z else 0.0
                z_hi = max(all_z) if all_z else 100.0
                if z_hi - z_lo < 1e-6:
                    z_hi = z_lo + 1.0
                z_span = z_hi - z_lo
                band_colors = ("#1E3A8A", "#2563EB", "#0D9488", "#F59E0B", "#DC2626")
                sf_plot = QRectF(plot_r.left() + 6.0, plot_r.top() + 8.0, max(60.0, plot_r.width() - 28.0), max(56.0, plot_r.height() - 18.0))
                if is_3d_surf:
                    dx_depth = sf_plot.width() * 0.24
                    dy_depth = sf_plot.height() * 0.24
                    front_w = sf_plot.width() - dx_depth
                    elev_h = sf_plot.height() - dy_depth - 14.0
                    base_x = sf_plot.left()
                    base_y = sf_plot.bottom() - 4.0

                    def _proj3d(ci_f: float, si_f: float, z_v: float) -> QPointF:
                        u_x = ci_f / max(1.0, float(n_cat_s - 1))
                        u_s = si_f / max(1.0, float(n_ser_s - 1))
                        u_z = max(0.0, min(1.0, (z_v - z_lo) / z_span))
                        px_3 = base_x + u_x * front_w + u_s * dx_depth
                        py_3 = base_y - u_s * dy_depth - u_z * elev_h
                        return QPointF(px_3, py_3)

                    # Subtle 3D floor, back wall and side wall
                    p.setPen(QPen(QColor("#CBD5E1"), 0.9))
                    p.setBrush(QColor("#F8FAFC"))
                    p.drawPolygon(QPolygonF([
                        _proj3d(0, 0, z_lo),
                        _proj3d(n_cat_s - 1, 0, z_lo),
                        _proj3d(n_cat_s - 1, n_ser_s - 1, z_lo),
                        _proj3d(0, n_ser_s - 1, z_lo),
                    ]))
                    p.setBrush(QColor("#F1F5F9"))
                    p.drawPolygon(QPolygonF([
                        _proj3d(0, n_ser_s - 1, z_lo),
                        _proj3d(n_cat_s - 1, n_ser_s - 1, z_lo),
                        _proj3d(n_cat_s - 1, n_ser_s - 1, z_hi),
                        _proj3d(0, n_ser_s - 1, z_hi),
                    ]))
                    # Elevation gridlines on back wall + Y ticks
                    p.setFont(ui_font("Calibri", 8))
                    for gi in range(5):
                        frac_g = gi / 4.0
                        gv = z_lo + frac_g * z_span
                        p0_g = _proj3d(0, n_ser_s - 1, gv)
                        p1_g = _proj3d(n_cat_s - 1, n_ser_s - 1, gv)
                        p_fr = _proj3d(0, 0, gv)
                        p.setPen(QPen(QColor("#CBD5E1"), 0.7, Qt.PenStyle.DashLine))
                        p.drawLine(p0_g, p1_g)
                        p.drawLine(p_fr, p0_g)
                        p.setPen(QColor("#475569"))
                        p.drawText(QRectF(x + 2.0, p_fr.y() - 7.0, max(26.0, base_x - x - 6.0), 14.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, f"{gv:.0f}")
                    # Render 3D surface mesh quads back-to-front (painter's algorithm)
                    for si in range(n_ser_s - 2, -1, -1):
                        for ci in range(n_cat_s - 1):
                            z00 = z_grid[si][ci]
                            z10 = z_grid[si][ci + 1]
                            z11 = z_grid[si + 1][ci + 1]
                            z01 = z_grid[si + 1][ci]
                            z_avg = (z00 + z10 + z11 + z01) * 0.25
                            b_idx = min(len(band_colors) - 1, max(0, int(((z_avg - z_lo) / z_span) * len(band_colors))))
                            bcol = QColor(band_colors[b_idx])
                            poly_q = QPolygonF([
                                _proj3d(ci, si, z00),
                                _proj3d(ci + 1, si, z10),
                                _proj3d(ci + 1, si + 1, z11),
                                _proj3d(ci, si + 1, z01),
                            ])
                            if is_wire:
                                p.setBrush(Qt.BrushStyle.NoBrush)
                                p.setPen(QPen(bcol, 1.5))
                            else:
                                p.setBrush(bcol)
                                p.setPen(QPen(bcol.darker(135), 0.9))
                            p.drawPolygon(poly_q)
                    # Category labels along front edge & series labels along right slanted depth edge
                    p.setPen(QColor("#334155"))
                    p.setFont(ui_font("Calibri", 8))
                    for ci in range(n_cat_s):
                        pt_c = _proj3d(ci, 0, z_lo)
                        clbl = cats[ci] if ci < len(cats) else f"X{ci + 1}"
                        p.drawText(QRectF(pt_c.x() - 22.0, pt_c.y() + 2.0, 44.0, 14.0), Qt.AlignmentFlag.AlignCenter, clbl[:8])
                    for si in range(n_ser_s):
                        pt_s = _proj3d(n_cat_s - 1, si, z_lo)
                        slbl = str(series[si].get("name") or f"S{si + 1}") if si < len(series) else f"S{si + 1}"
                        p.drawText(QRectF(pt_s.x() + 12.0, pt_s.y() - 7.0, 48.0, 14.0), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, slbl[:8])
                else:
                    # 2D Contour surface heatmap grid
                    cw_c = sf_plot.width() / max(1, n_cat_s - 1)
                    ch_c = sf_plot.height() / max(1, n_ser_s - 1)
                    for si in range(n_ser_s - 1):
                        for ci in range(n_cat_s - 1):
                            z_avg = (z_grid[si][ci] + z_grid[si][ci + 1] + z_grid[si + 1][ci + 1] + z_grid[si + 1][ci]) * 0.25
                            b_idx = min(len(band_colors) - 1, max(0, int(((z_avg - z_lo) / z_span) * len(band_colors))))
                            bcol = QColor(band_colors[b_idx])
                            cell_r = QRectF(sf_plot.left() + ci * cw_c, sf_plot.top() + si * ch_c, cw_c, ch_c)
                            p.setBrush(Qt.BrushStyle.NoBrush if is_wire else bcol)
                            p.setPen(QPen(bcol if is_wire else bcol.darker(130), 1.1))
                            p.drawRect(cell_r)
                # Elevation Band Legend at bottom (<c:bandFmts>)
                p.setFont(ui_font("Calibri", 8))
                n_b = len(band_colors)
                leg_bw = max(52.0, min(74.0, (w - 20.0) / n_b))
                lx_s = x + max(10.0, (w - leg_bw * n_b) * 0.5)
                ly_s = y + h - 17.0
                for bi, bhex in enumerate(band_colors):
                    b_lo = z_lo + (z_span * bi / n_b)
                    b_hi = z_lo + (z_span * (bi + 1) / n_b)
                    p.fillRect(QRectF(lx_s, ly_s + 2.0, 9.0, 9.0), QColor(bhex))
                    p.setPen(QColor("#334155"))
                    p.drawText(QRectF(lx_s + 11.0, ly_s - 1.0, leg_bw - 12.0, 15.0), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, f"{b_lo:.0f}-{b_hi:.0f}")
                    lx_s += leg_bw
            elif ctype in ("stock_ohlc", "stock_hlc") and series:
                is_ohlc = ctype == "stock_ohlc" and len(series) >= 4
                if is_ohlc:
                    o_vals = [float(v or 0.0) for v in (series[0].get("values") or [])]
                    h_vals = [float(v or 0.0) for v in (series[1].get("values") or [])]
                    l_vals = [float(v or 0.0) for v in (series[2].get("values") or [])]
                    c_vals = [float(v or 0.0) for v in (series[3].get("values") or [])]
                elif len(series) >= 3:
                    h_vals = [float(v or 0.0) for v in (series[0].get("values") or [])]
                    l_vals = [float(v or 0.0) for v in (series[1].get("values") or [])]
                    c_vals = [float(v or 0.0) for v in (series[2].get("values") or [])]
                    o_vals = list(c_vals)
                else:
                    c_vals = [float(v or 0.0) for v in (series[0].get("values") or [])]
                    o_vals = list(c_vals)
                    h_vals = [v * 1.05 for v in c_vals]
                    l_vals = [v * 0.95 for v in c_vals]
                n_pts = min(len(h_vals), len(l_vals), len(c_vals), len(o_vals)) if c_vals else 0
                if n_pts > 0:
                    all_stock = o_vals[:n_pts] + h_vals[:n_pts] + l_vals[:n_pts] + c_vals[:n_pts]
                    s_lo = min(all_stock)
                    s_hi = max(all_stock)
                    s_pad = max(1.0, (s_hi - s_lo) * 0.12)
                    s_min = s_lo - s_pad
                    s_max = s_hi + s_pad
                    s_span = max(1e-6, s_max - s_min)
                    st_plot = QRectF(plot_r.left() + 8.0, plot_r.top() + 4.0, max(40.0, plot_r.width() - 16.0), max(40.0, plot_r.height() - 12.0))
                    # Horizontal price gridlines + Y labels
                    p.setFont(ui_font("Calibri", 8))
                    for gi in range(5):
                        frac = gi / 4.0
                        gy = st_plot.bottom() - frac * st_plot.height()
                        gval = s_min + frac * s_span
                        p.setPen(QPen(QColor("#E2E8F0"), 0.9))
                        p.drawLine(QPointF(st_plot.left(), gy), QPointF(st_plot.right(), gy))
                        p.setPen(QColor("#64748B"))
                        p.drawText(QRectF(x + 4.0, gy - 7.0, max(24.0, st_plot.left() - x - 8.0), 14.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, f"{gval:.0f}")
                    p.setPen(QPen(QColor("#94A3B8"), 1.2))
                    p.drawLine(QPointF(st_plot.left(), st_plot.bottom()), QPointF(st_plot.right(), st_plot.bottom()))
                    step_x = st_plot.width() / max(1, n_pts)
                    body_w = max(8.0, min(26.0, step_x * 0.42))
                    for idx_s in range(n_pts):
                        cx_s = st_plot.left() + (idx_s + 0.5) * step_x
                        yh = st_plot.bottom() - ((h_vals[idx_s] - s_min) / s_span) * st_plot.height()
                        yl = st_plot.bottom() - ((l_vals[idx_s] - s_min) / s_span) * st_plot.height()
                        yo = st_plot.bottom() - ((o_vals[idx_s] - s_min) / s_span) * st_plot.height()
                        yc = st_plot.bottom() - ((c_vals[idx_s] - s_min) / s_span) * st_plot.height()
                        # High-Low vertical wick (<c:hiLowLines/>)
                        p.setPen(QPen(QColor("#334155"), 1.8))
                        p.drawLine(QPointF(cx_s, yh), QPointF(cx_s, yl))
                        if is_ohlc:
                            bullish = c_vals[idx_s] >= o_vals[idx_s]
                            fill_c = QColor("#10B981") if bullish else QColor("#EF4444")
                            edge_c = QColor("#047857") if bullish else QColor("#B91C1C")
                            top_y = min(yo, yc)
                            body_h = max(3.0, abs(yc - yo))
                            p.setPen(QPen(edge_c, 1.3))
                            p.setBrush(fill_c)
                            p.drawRect(QRectF(cx_s - body_w * 0.5, top_y, body_w, body_h))
                        else:
                            p.setPen(QPen(QColor("#185ABD"), 2.4))
                            p.drawLine(QPointF(cx_s, yc), QPointF(cx_s + body_w * 0.45, yc))
                        cat_lbl = str(cats[idx_s]) if idx_s < len(cats) else f"D{idx_s + 1}"
                        p.setPen(QColor("#334155"))
                        p.setFont(ui_font("Calibri", 8.5))
                        p.drawText(QRectF(cx_s - step_x * 0.48, st_plot.bottom() + 3.0, step_x * 0.96, 15.0), Qt.AlignmentFlag.AlignCenter, cat_lbl[:10])
                    # Stock legend strip
                    ly_s = y + h - 18.0
                    p.setFont(ui_font("Calibri", 8.5))
                    if is_ohlc:
                        p.fillRect(QRectF(x + 28.0, ly_s + 2.0, 9.0, 9.0), QColor("#10B981"))
                        p.setPen(QColor("#334155"))
                        p.drawText(QRectF(x + 41.0, ly_s - 1.0, 96.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, "Bullish (Up)")
                        p.fillRect(QRectF(x + 144.0, ly_s + 2.0, 9.0, 9.0), QColor("#EF4444"))
                        p.drawText(QRectF(x + 157.0, ly_s - 1.0, 102.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, "Bearish (Down)")
                        p.setPen(QPen(QColor("#334155"), 1.8))
                        p.drawLine(QPointF(x + 266.0, ly_s + 6.5), QPointF(x + 278.0, ly_s + 6.5))
                        p.drawText(QRectF(x + 284.0, ly_s - 1.0, 100.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, "High-Low Wick")
                    else:
                        p.setPen(QPen(QColor("#334155"), 1.8))
                        p.drawLine(QPointF(x + 32.0, ly_s + 6.5), QPointF(x + 46.0, ly_s + 6.5))
                        p.drawText(QRectF(x + 52.0, ly_s - 1.0, 110.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, "High-Low Range")
                        p.setPen(QPen(QColor("#185ABD"), 2.4))
                        p.drawLine(QPointF(x + 170.0, ly_s + 6.5), QPointF(x + 184.0, ly_s + 6.5))
                        p.setPen(QColor("#334155"))
                        p.drawText(QRectF(x + 190.0, ly_s - 1.0, 80.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, "Close")
            elif ctype in ("pie_of_pie", "bar_of_pie") and series:
                vals = [max(0.0, float(v or 0.0)) for v in (series[0].get("values") or [])]
                tot = sum(vals) or 1.0
                ch_op = el.get("chart") or {}
                split_type = str(ch_op.get("of_pie_split_type") or "pos").strip().lower()
                split_pos = float(ch_op.get("of_pie_split_pos") or 2.0)
                sec_pct = max(25, min(150, int(ch_op.get("of_pie_second_size") or 75))) / 100.0
                dp_map_op: dict[int, dict[str, Any]] = {}
                for dp in series[0].get("data_points") or []:
                    if isinstance(dp, dict) and "idx" in dp:
                        dp_map_op[int(dp["idx"])] = dp
                # Partition slices into primary and secondary breakdown group
                sec_indices: list[int] = []
                raw_cust_pts = ch_op.get("of_pie_custom_split_pts") or []
                cust_pts = sorted({int(i) for i in raw_cust_pts if 0 <= int(i) < len(vals)})
                if cust_pts:
                    sec_indices = cust_pts
                elif split_type == "val":
                    sec_indices = [i for i, v in enumerate(vals) if v < split_pos]
                elif split_type == "percent":
                    sec_indices = [i for i, v in enumerate(vals) if (v / tot * 100.0) < split_pos]
                else:
                    k_tail = max(1, min(max(1, len(vals) - 1), int(round(split_pos))))
                    sec_indices = list(range(max(0, len(vals) - k_tail), len(vals)))
                if not sec_indices and len(vals) >= 2:
                    sec_indices = [len(vals) - 1]
                sec_set = set(sec_indices)
                prim_items = [(i, vals[i]) for i in range(len(vals)) if i not in sec_set]
                sec_items = [(i, vals[i]) for i in sec_indices]
                other_sum = sum(v for _, v in sec_items)

                avail_w = max(80.0, w - 36.0)
                avail_h = max(60.0, h - title_h - 44.0)
                r1 = max(28.0, min(avail_h * 0.44, avail_w * 0.27))
                r2 = max(18.0, min(avail_h * 0.40, r1 * min(0.88, max(0.50, sec_pct))))
                gap_px = max(28.0, min(avail_w - 2.0 * r1 - 2.0 * r2 - 20.0, avail_w * 0.16))
                total_span_w = 2.0 * r1 + gap_px + (2.0 * r2 if ctype == "pie_of_pie" else r2 * 1.15)
                cx1 = x + (w - total_span_w) * 0.5 + r1
                cy_mid = y + title_h + avail_h * 0.50 + 4.0
                cx2 = cx1 + r1 + gap_px + (r2 if ctype == "pie_of_pie" else r2 * 0.55)
                r1_rect = QRectF(cx1 - r1, cy_mid - r1, 2.0 * r1, 2.0 * r1)

                # Primary pie slices centered so "Other" callout wedge faces right (angle 0 deg)
                other_span = (other_sum / tot) * 360.0 if tot > 0 else 0.0
                other_half = other_span * 0.5
                p_cur = other_half
                for orig_i, val in prim_items:
                    span_d = (val / tot) * 360.0
                    dp_c = dp_map_op.get(orig_i) or {}
                    c_h = str(dp_c.get("fill_color") or "").strip()
                    scol = QColor(c_h) if (c_h and QColor(c_h).isValid()) else QColor(palette[orig_i % len(palette)])
                    p.setPen(QPen(QColor("#FFFFFF"), 1.5))
                    p.setBrush(scol)
                    p.drawPie(r1_rect, int(round(p_cur * 16)), int(round(span_d * 16)))
                    if show_labels and val > 0:
                        mid_r = (p_cur + span_d * 0.5) * pi / 180.0
                        lx_p = cx1 + cos(mid_r) * (r1 * 0.60)
                        ly_p = cy_mid - sin(mid_r) * (r1 * 0.60)
                        p.setPen(QColor("#FFFFFF"))
                        p.setFont(ui_font("Calibri", 8, QFont.Weight.Bold))
                        pct_i = int(round(val / tot * 100.0))
                        p.drawText(QRectF(lx_p - 22.0, ly_p - 7.0, 44.0, 14.0), Qt.AlignmentFlag.AlignCenter, f"{pct_i}%")
                    p_cur += span_d

                # Draw "Other" combined callout wedge centered at 0 deg (3 o'clock)
                other_col = QColor("#64748B")
                p.setPen(QPen(QColor("#FFFFFF"), 1.5))
                p.setBrush(other_col)
                p.drawPie(r1_rect, int(round((-other_half) * 16)), int(round(other_span * 16)))
                if other_span >= 14.0:
                    p.setPen(QColor("#FFFFFF"))
                    p.setFont(ui_font("Calibri", 8, QFont.Weight.Bold))
                    p.drawText(QRectF(cx1 + r1 * 0.25, cy_mid - 8.0, r1 * 0.62, 16.0), Qt.AlignmentFlag.AlignCenter, "Other")

                # Tangent connector lines (<c:serLines/>) from "Other" wedge edges to secondary plot
                top_rad = min(75.0, max(12.0, other_half)) * pi / 180.0
                p1_top = QPointF(cx1 + cos(top_rad) * r1, cy_mid - sin(top_rad) * r1)
                p1_bot = QPointF(cx1 + cos(top_rad) * r1, cy_mid + sin(top_rad) * r1)
                p.setPen(QPen(QColor("#64748B"), 1.1, Qt.PenStyle.DashLine))
                if ctype == "bar_of_pie":
                    bar_w2 = max(32.0, r2 * 1.10)
                    bar_h2 = max(48.0, r2 * 1.90)
                    bx2 = cx2 - bar_w2 * 0.5
                    by2 = cy_mid - bar_h2 * 0.5
                    p.drawLine(p1_top, QPointF(bx2, by2))
                    p.drawLine(p1_bot, QPointF(bx2, by2 + bar_h2))
                    cur_by = by2
                    sec_tot = other_sum or 1.0
                    for orig_i, val in sec_items:
                        sh_i = max(4.0, (val / sec_tot) * bar_h2)
                        dp_c = dp_map_op.get(orig_i) or {}
                        c_h = str(dp_c.get("fill_color") or "").strip()
                        scol = QColor(c_h) if (c_h and QColor(c_h).isValid()) else QColor(palette[orig_i % len(palette)])
                        p.setPen(QPen(QColor("#FFFFFF"), 1.2))
                        p.setBrush(scol)
                        sr_b = QRectF(bx2, cur_by, bar_w2, sh_i)
                        p.drawRect(sr_b)
                        if show_labels and sh_i >= 12.0:
                            p.setPen(QColor("#FFFFFF"))
                            p.setFont(ui_font("Calibri", 8, QFont.Weight.Bold))
                            pct_i = int(round(val / tot * 100.0))
                            p.drawText(sr_b, Qt.AlignmentFlag.AlignCenter, f"{pct_i}%")
                        cur_by += sh_i
                else:
                    r2_rect = QRectF(cx2 - r2, cy_mid - r2, 2.0 * r2, 2.0 * r2)
                    p.drawLine(p1_top, QPointF(cx2, cy_mid - r2))
                    p.drawLine(p1_bot, QPointF(cx2, cy_mid + r2))
                    s_cur = 90.0
                    sec_tot = other_sum or 1.0
                    for orig_i, val in sec_items:
                        span_s = -(val / sec_tot) * 360.0
                        dp_c = dp_map_op.get(orig_i) or {}
                        c_h = str(dp_c.get("fill_color") or "").strip()
                        scol = QColor(c_h) if (c_h and QColor(c_h).isValid()) else QColor(palette[orig_i % len(palette)])
                        p.setPen(QPen(QColor("#FFFFFF"), 1.3))
                        p.setBrush(scol)
                        p.drawPie(r2_rect, int(round(s_cur * 16)), int(round(span_s * 16)))
                        if show_labels and val > 0:
                            mid_s = (s_cur + span_s * 0.5) * pi / 180.0
                            lx_s = cx2 + cos(mid_s) * (r2 * 0.56)
                            ly_s = cy_mid - sin(mid_s) * (r2 * 0.56)
                            p.setPen(QColor("#FFFFFF"))
                            p.setFont(ui_font("Calibri", 8, QFont.Weight.Bold))
                            pct_i = int(round(val / tot * 100.0))
                            p.drawText(QRectF(lx_s - 18.0, ly_s - 6.0, 36.0, 12.0), Qt.AlignmentFlag.AlignCenter, f"{pct_i}%")
                        s_cur += span_s

                # Legend row at bottom
                p.setFont(ui_font("Calibri", 8.5))
                n_leg_op = min(len(cats), 6)
                leg_item_w = max(56.0, min(88.0, (w - 24.0) / max(1, n_leg_op)))
                lx_op = x + max(12.0, (w - leg_item_w * n_leg_op) * 0.5)
                ly_op = y + h - 18.0
                for ci, cname in enumerate(cats[:6]):
                    dp_c = dp_map_op.get(ci) or {}
                    c_h = str(dp_c.get("fill_color") or "").strip()
                    lcol = QColor(c_h) if (c_h and QColor(c_h).isValid()) else QColor(palette[ci % len(palette)])
                    p.fillRect(QRectF(lx_op, ly_op + 2.0, 8.5, 8.5), lcol)
                    p.setPen(QColor("#334155"))
                    p.drawText(QRectF(lx_op + 11.0, ly_op - 1.0, leg_item_w - 13.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, cname[:12])
                    lx_op += leg_item_w
            elif ctype in ("pie", "pie_3d", "doughnut") and series:
                vals = [max(0.0, float(v or 0.0)) for v in (series[0].get("values") or [])]
                tot = sum(vals) or 1.0
                ch_pie = el.get("chart") or {}
                pie_expl = max(0, min(60, int(ch_pie.get("pie_explosion") or 0))) if ctype in ("pie", "pie_3d") else 0
                dp_map: dict[int, dict[str, Any]] = {}
                for dp in series[0].get("data_points") or []:
                    if isinstance(dp, dict) and "idx" in dp:
                        dp_map[int(dp["idx"])] = dp
                max_dp_expl = max([pie_expl] + [max(0, min(60, int(dp.get("explosion") or 0))) for dp in dp_map.values()])
                hole_pct = int(ch_pie.get("doughnut_hole_size") or 0)
                hole_frac = (max(10, min(90, hole_pct)) / 100.0) if hole_pct > 0 else 0.48
                first_ang_deg = int(ch_pie.get("pie_first_slice_ang") or 0) % 360
                dl_cat = bool(ch_pie.get("data_label_show_cat_name", False))
                dl_ser = bool(ch_pie.get("data_label_show_ser_name", False))
                dl_pct = bool(ch_pie.get("data_label_show_percent", False))
                dl_ldr = bool(ch_pie.get("data_label_show_leader_lines", False))
                dl_pos = str(ch_pie.get("data_label_pos") or "").strip()
                has_any_dl = show_labels or dl_cat or dl_ser or dl_pct
                use_outer_dl = has_any_dl and (dl_pos == "outEnd" or dl_ldr or dl_cat)
                expl_pad = (max_dp_expl / 100.0) * 26.0
                outer_pad = 30.0 if use_outer_dl else 6.0
                is_pie_3d = ctype == "pie_3d"
                diam = max(36.0, min(plot_r.width() - outer_pad * 2.4, plot_r.height() - outer_pad * 1.4) - expl_pad * 2.0)
                aspect_y = 0.64 if is_pie_3d else 1.0
                ext_depth = max(14.0, diam * 0.14) if is_pie_3d else 0.0
                pie_h = diam * aspect_y
                pie_cx = x + w * 0.5
                pie_cy = plot_r.center().y() - ext_depth * 0.35
                pie_r = QRectF(pie_cx - diam * 0.5, pie_cy - pie_h * 0.5, diam, pie_h)
                ser0_name = str(series[0].get("name") or "").strip()
                ang_deg = 90.0 - float(first_ang_deg)
                slice_specs: list[tuple[int, float, float, float, QRectF, QColor, float]] = []
                for vi, v in enumerate(vals):
                    span_deg = -(v / tot) * 360.0
                    mid_rad = (ang_deg + span_deg * 0.5) * pi / 180.0
                    dp = dp_map.get(vi) or {}
                    sl_expl = max(0, min(60, int(dp.get("explosion") or 0))) or pie_expl
                    shift_px = (diam * 0.28) * (sl_expl / 100.0) if sl_expl > 0 else 0.0
                    dx_p = cos(mid_rad) * shift_px
                    dy_p = -sin(mid_rad) * shift_px * aspect_y
                    slice_r = pie_r.translated(dx_p, dy_p)
                    c_hex = str(dp.get("fill_color") or "").strip()
                    scol = QColor(c_hex) if (c_hex and QColor(c_hex).isValid()) else QColor(palette[vi % len(palette)])
                    slice_specs.append((vi, v, ang_deg, span_deg, slice_r, scol, mid_rad))
                    ang_deg += span_deg
                if is_pie_3d:
                    # Extruded 3D side skirt rendered back-to-front
                    depth_steps = max(8, int(round(ext_depth)))
                    for step in range(depth_steps, 0, -1):
                        dy_s = float(step)
                        for _vi, _v, a0, sp, sr, scol, _mr in slice_specs:
                            p.setPen(Qt.PenStyle.NoPen)
                            p.setBrush(scol.darker(132 + int(18 * (step / depth_steps))))
                            p.drawPie(sr.translated(0.0, dy_s), int(round(a0 * 16)), int(round(sp * 16)))
                outer_labels: list[tuple[float, float, float, float, str, float]] = []
                for vi, v, a0, sp, slice_r, scol, mid_rad in slice_specs:
                    p.setPen(QPen(QColor("#FFFFFF"), 1.5))
                    p.setBrush(scol)
                    p.drawPie(slice_r, int(round(a0 * 16)), int(round(sp * 16)))
                    if has_any_dl and v > 0:
                        parts_l: list[str] = []
                        if dl_ser and ser0_name:
                            parts_l.append(ser0_name[:10])
                        if dl_cat and vi < len(cats) and cats[vi]:
                            parts_l.append(cats[vi][:10])
                        pct_i = int(round((v / tot) * 100.0))
                        if dl_pct and (not show_labels or abs(v - float(pct_i)) < 0.05):
                            parts_l.append(f"{pct_i}%")
                        else:
                            if show_labels or not (dl_cat or dl_pct or dl_ser):
                                parts_l.append(f"{int(round(v))}" if abs(v - round(v)) < 0.05 else f"{v:.1f}")
                            if dl_pct:
                                parts_l.append(f"({pct_i}%)")
                        vlbl = " ".join(parts_l)
                        if use_outer_dl:
                            rim_x = slice_r.center().x() + cos(mid_rad) * (diam * 0.50)
                            rim_y = slice_r.center().y() - sin(mid_rad) * (pie_h * 0.50)
                            lbl_x = slice_r.center().x() + cos(mid_rad) * (diam * 0.50 + 15.0)
                            lbl_y = slice_r.center().y() - sin(mid_rad) * (pie_h * 0.50 + 13.0)
                            outer_labels.append((rim_x, rim_y, lbl_x, lbl_y, vlbl, cos(mid_rad)))
                        else:
                            rad_x = diam * (0.25 + hole_frac * 0.25) if ctype == "doughnut" else diam * 0.30
                            rad_y = pie_h * (0.25 + hole_frac * 0.25) if ctype == "doughnut" else pie_h * 0.30
                            lx_c = slice_r.center().x() + cos(mid_rad) * rad_x
                            ly_c = slice_r.center().y() - sin(mid_rad) * rad_y
                            p.setPen(QColor("#FFFFFF"))
                            lf = ui_font("Calibri", 8)
                            lf.setBold(True)
                            p.setFont(lf)
                            p.drawText(QRectF(lx_c - 28.0, ly_c - 7.0, 56.0, 14.0), Qt.AlignmentFlag.AlignCenter, vlbl)
                if ctype == "doughnut":
                    hole = diam * hole_frac
                    hole_r = QRectF(pie_r.center().x() - hole * 0.5, pie_r.center().y() - hole * 0.5, hole, hole)
                    p.setPen(QPen(QColor("#E2E8F0"), 1.0))
                    p.setBrush(QColor(fill or "#FFFFFF"))
                    p.drawEllipse(hole_r)
                if outer_labels:
                    lf_out = ui_font("Calibri", 8)
                    lf_out.setBold(True)
                    p.setFont(lf_out)
                    for rim_x, rim_y, lbl_x, lbl_y, vlbl, cos_a in outer_labels:
                        if dl_ldr:
                            p.setPen(QPen(QColor("#64748B"), 1.0))
                            p.drawLine(QPointF(rim_x, rim_y), QPointF(lbl_x, lbl_y))
                        p.setPen(QColor("#0F172A"))
                        if cos_a >= 0.12:
                            p.drawText(QRectF(lbl_x + 3.0, lbl_y - 8.0, 86.0, 16.0), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, vlbl)
                        elif cos_a <= -0.12:
                            p.drawText(QRectF(lbl_x - 89.0, lbl_y - 8.0, 86.0, 16.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, vlbl)
                        else:
                            p.drawText(QRectF(lbl_x - 42.0, lbl_y - 8.0, 84.0, 16.0), Qt.AlignmentFlag.AlignCenter, vlbl)
                # Pie / Pie3D / Doughnut legend using per-slice custom colors when configured
                p.setFont(ui_font("Calibri", 9))
                n_leg_c = min(len(cats), 6)
                leg_item_w = max(58.0, min(86.0, (w - 24.0) / max(1, n_leg_c)))
                lx = x + max(12.0, (w - leg_item_w * n_leg_c) * 0.5)
                ly = y + h - 18.0
                for ci, cname in enumerate(cats[:6]):
                    dp_c = dp_map.get(ci) or {}
                    c_h = str(dp_c.get("fill_color") or "").strip()
                    lcol = QColor(c_h) if (c_h and QColor(c_h).isValid()) else QColor(palette[ci % len(palette)])
                    p.fillRect(QRectF(lx, ly + 2.0, 9.0, 9.0), lcol)
                    p.setPen(QColor("#334155"))
                    p.drawText(QRectF(lx + 12.0, ly - 1.0, leg_item_w - 14.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, cname[:12])
                    lx += leg_item_w
            elif ctype == "bar_h" and series:
                prim_series = [s for s in series if not bool(s.get("secondary_axis", False))] if has_sec_axis else series
                sec_series = [s for s in series if bool(s.get("secondary_axis", False))] if has_sec_axis else []
                if not prim_series:
                    prim_series = series
                    sec_series = []
                    has_sec_axis = False
                all_vals = [float(v or 0.0) for s in prim_series for v in (s.get("values") or [])] or [1.0]
                vmax = max(max(all_vals), 1.0)
                n_cats = max(len(cats), max((len(s.get("values") or []) for s in series), default=1), 1)
                p.setFont(ui_font("Calibri", 9))
                # Vertical gridlines + X value ticks along bottom
                for gi in range(5):
                    gx = plot_r.left() + (plot_r.width() * gi / 4.0)
                    p.setPen(QPen(QColor("#E2E8F0"), 1.0))
                    p.drawLine(QPointF(gx, plot_r.top()), QPointF(gx, plot_r.bottom()))
                    p.setPen(QColor("#64748B"))
                    tick_v = vmax * gi / 4.0
                    lbl_t = f"{int(round(tick_v))}" if vmax >= 10.0 else f"{tick_v:.1f}"
                    p.drawText(QRectF(gx - 20.0, plot_r.bottom() + 2.0, 40.0, 14.0), Qt.AlignmentFlag.AlignCenter, lbl_t)
                p.setPen(QPen(QColor("#94A3B8"), 1.2))
                p.drawLine(plot_r.bottomLeft(), plot_r.bottomRight())
                p.drawLine(plot_r.topLeft(), plot_r.bottomLeft())
                cat_step = plot_r.height() / n_cats
                n_ser = max(1, len(series))
                grp_h = cat_step * 0.72
                bar_h = max(4.0, grp_h / n_ser - 2.0)
                for si, ser in enumerate(series):
                    scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                    svals = [float(v or 0.0) for v in (ser.get("values") or [])]
                    for ci, v in enumerate(svals):
                        bw = max(2.0, (max(0.0, v) / vmax) * (plot_r.width() - (26.0 if show_labels else 4.0)))
                        by = plot_r.top() + ci * cat_step + (cat_step - grp_h) * 0.5 + si * (bar_h + 2.0)
                        p.setPen(Qt.PenStyle.NoPen)
                        p.setBrush(scol)
                        p.drawRect(QRectF(plot_r.left(), by, bw, bar_h))
                        if show_labels:
                            p.setPen(QColor("#0F172A"))
                            vlbl = f"{int(round(v))}" if abs(v - round(v)) < 0.05 else f"{v:.1f}"
                            p.drawText(QRectF(plot_r.left() + bw + 3.0, by - 1.0, 30.0, bar_h + 2.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, vlbl)
                p.setPen(QColor("#334155"))
                for ci in range(n_cats):
                    clbl = cats[ci] if ci < len(cats) else f"#{ci + 1}"
                    p.drawText(QRectF(x + 4.0, plot_r.top() + ci * cat_step, left_pad - 8.0, cat_step), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, clbl[:10])
                lx = plot_r.left()
                ly = y + h - 18.0
                for si, ser in enumerate(series[:5]):
                    scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                    p.fillRect(QRectF(lx, ly + 2.0, 9.0, 9.0), scol)
                    p.setPen(QColor("#334155"))
                    p.drawText(QRectF(lx + 12.0, ly - 1.0, 92.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, str(ser.get("name") or f"S{si+1}")[:14])
                    lx += 98.0
            elif series and ctype == "radar":
                n_axes = max(3, len(cats), max((len(s.get("values") or []) for s in series), default=3))
                all_vals = [max(0.0, float(v or 0.0)) for s in series for v in (s.get("values") or [])] or [1.0]
                vmax = max(max(all_vals), 1.0)
                rcx = x + w * 0.5
                rcy = plot_r.center().y()
                rad_max = max(24.0, min(plot_r.width() - 36.0, plot_r.height() - 12.0) * 0.44)
                p.setFont(ui_font("Calibri", 8))
                for ring in range(1, 5):
                    rr = rad_max * (ring / 4.0)
                    rpts = [
                        QPointF(rcx + rr * cos(-pi / 2 + k * 2 * pi / n_axes), rcy + rr * sin(-pi / 2 + k * 2 * pi / n_axes))
                        for k in range(n_axes)
                    ]
                    p.setPen(QPen(QColor("#CBD5E1"), 0.8))
                    p.setBrush(Qt.BrushStyle.NoBrush)
                    p.drawPolygon(QPolygonF(rpts))
                for k in range(n_axes):
                    ang = -pi / 2 + k * 2 * pi / n_axes
                    ca, sa = cos(ang), sin(ang)
                    sp_end = QPointF(rcx + rad_max * ca, rcy + rad_max * sa)
                    p.setPen(QPen(QColor("#CBD5E1"), 0.8))
                    p.drawLine(QPointF(rcx, rcy), sp_end)
                    lbl = cats[k] if k < len(cats) else f"A{k + 1}"
                    p.setPen(QColor("#334155"))
                    if ca > 0.25:
                        p.drawText(QRectF(sp_end.x() + 6.0, sp_end.y() - 7.0, 58.0, 14.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, lbl[:10])
                    elif ca < -0.25:
                        p.drawText(QRectF(sp_end.x() - 64.0, sp_end.y() - 7.0, 58.0, 14.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignRight, lbl[:10])
                    else:
                        ly_a = sp_end.y() + (6.0 if sa >= 0 else -18.0)
                        p.drawText(QRectF(sp_end.x() - 32.0, ly_a, 64.0, 14.0), Qt.AlignmentFlag.AlignCenter, lbl[:10])
                for si, ser in enumerate(series):
                    scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                    svals = [max(0.0, float(v or 0.0)) for v in (ser.get("values") or [])]
                    pts = []
                    for k in range(n_axes):
                        val = svals[k] if k < len(svals) else 0.0
                        rr = rad_max * (val / vmax)
                        ang = -pi / 2 + k * 2 * pi / n_axes
                        pts.append(QPointF(rcx + rr * cos(ang), rcy + rr * sin(ang)))
                    fcol_r = QColor(scol)
                    fcol_r.setAlpha(55)
                    p.setBrush(fcol_r)
                    p.setPen(QPen(scol, 2.0))
                    p.drawPolygon(QPolygonF(pts))
                    p.setBrush(scol)
                    for pt in pts:
                        p.drawEllipse(pt, 3.0, 3.0)
                if has_leg:
                    ly_l = (y + title_h + 2.0) if leg_pos in ("t", "top") else (y + h - 18.0)
                    lx_l = x + 16.0
                    p.setFont(ui_font("Calibri", 9))
                    for si, ser in enumerate(series[:4]):
                        scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                        p.fillRect(QRectF(lx_l, ly_l + 2.0, 9.0, 9.0), scol)
                        p.setPen(QColor("#334155"))
                        p.drawText(QRectF(lx_l + 12.0, ly_l - 1.0, 82.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, str(ser.get("name") or f"S{si+1}")[:12])
                        lx_l += 88.0
            elif series and ctype in ("bar_h_stacked", "bar_h_percent"):
                n_cats = max(len(cats), max((len(s.get("values") or []) for s in series), default=1), 1)
                cat_totals = [
                    sum(max(0.0, float((s.get("values") or [])[ci])) for s in series if ci < len(s.get("values") or []))
                    for ci in range(n_cats)
                ]
                is_pct = ctype == "bar_h_percent"
                vmax = 100.0 if is_pct else max(max(cat_totals or [1.0]), 1.0)
                p.setFont(ui_font("Calibri", 9))
                for gi in range(5):
                    gx = plot_r.left() + (plot_r.width() * gi / 4.0)
                    p.setPen(QPen(QColor("#E2E8F0"), 1.0))
                    p.drawLine(QPointF(gx, plot_r.top()), QPointF(gx, plot_r.bottom()))
                    p.setPen(QColor("#64748B"))
                    tick_v = vmax * gi / 4.0
                    lbl_t = f"{int(round(tick_v))}%" if is_pct else f"{int(round(tick_v))}"
                    p.drawText(QRectF(gx - 20.0, plot_r.bottom() + 2.0, 40.0, 14.0), Qt.AlignmentFlag.AlignCenter, lbl_t)
                p.setPen(QPen(QColor("#94A3B8"), 1.2))
                p.drawLine(plot_r.bottomLeft(), plot_r.bottomRight())
                p.drawLine(plot_r.topLeft(), plot_r.bottomLeft())
                cat_step = plot_r.height() / n_cats
                bar_h = max(8.0, cat_step * 0.58)
                for ci in range(n_cats):
                    tot = max(cat_totals[ci], 1e-6)
                    by = plot_r.top() + ci * cat_step + (cat_step - bar_h) * 0.5
                    cur_x = plot_r.left()
                    for si, ser in enumerate(series):
                        svals = ser.get("values") or []
                        v = max(0.0, float(svals[ci])) if ci < len(svals) else 0.0
                        if v <= 0.0:
                            continue
                        frac = (v / tot) if is_pct else (v / vmax)
                        seg_w = max(1.0, frac * plot_r.width())
                        scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                        p.setPen(Qt.PenStyle.NoPen)
                        p.setBrush(scol)
                        seg_r = QRectF(cur_x, by, seg_w, bar_h)
                        p.drawRect(seg_r)
                        if show_labels and seg_w >= 18.0:
                            p.setPen(QColor("#FFFFFF"))
                            vlbl = f"{int(round(v / tot * 100))}%" if is_pct else f"{int(round(v))}"
                            p.drawText(seg_r, Qt.AlignmentFlag.AlignCenter, vlbl)
                        cur_x += seg_w
                p.setPen(QColor("#334155"))
                for ci in range(n_cats):
                    clbl = cats[ci] if ci < len(cats) else f"#{ci + 1}"
                    p.drawText(QRectF(x + 4.0, plot_r.top() + ci * cat_step, left_pad - 8.0, cat_step), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, clbl[:10])
                if has_leg:
                    if leg_pos in ("r", "right"):
                        lx_r = plot_r.right() + 6.0
                        ly_r = plot_r.top() + 4.0
                        for si, ser in enumerate(series[:5]):
                            scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                            p.fillRect(QRectF(lx_r, ly_r + 2.0, 8.0, 8.0), scol)
                            p.setPen(QColor("#334155"))
                            p.drawText(QRectF(lx_r + 11.0, ly_r - 1.0, 48.0, 14.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, str(ser.get("name") or f"S{si+1}")[:9])
                            ly_r += 16.0
                    else:
                        lx_b = plot_r.left()
                        ly_b = (y + title_h + 2.0) if leg_pos in ("t", "top") else (y + h - 18.0)
                        for si, ser in enumerate(series[:5]):
                            scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                            p.fillRect(QRectF(lx_b, ly_b + 2.0, 9.0, 9.0), scol)
                            p.setPen(QColor("#334155"))
                            p.drawText(QRectF(lx_b + 12.0, ly_b - 1.0, 82.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, str(ser.get("name") or f"S{si+1}")[:12])
                            lx_b += 88.0
            elif series and ctype == "bubble":
                import math as _mb

                all_x_b: list[float] = []
                all_y_b: list[float] = []
                all_sz_b: list[float] = []
                for s in series:
                    ys = [float(v or 0.0) for v in (s.get("values") or [])]
                    xs_raw = s.get("x_values") or []
                    xs = [float(xs_raw[i]) for i in range(len(ys))] if len(xs_raw) >= len(ys) else [float(i + 1) for i in range(len(ys))]
                    sz_raw = s.get("bubble_sizes") or []
                    szs = [float(sz_raw[i]) for i in range(len(ys))] if len(sz_raw) >= len(ys) else [max(1.0, abs(v)) for v in ys]
                    all_x_b.extend(xs)
                    all_y_b.extend(ys)
                    all_sz_b.extend(abs(sv) for sv in szs)
                if not all_x_b:
                    all_x_b = [1.0, 2.0]
                if not all_y_b:
                    all_y_b = [1.0, 2.0]
                xmin_b = min(0.0, min(all_x_b))
                xmax_b = max(all_x_b) * 1.12 if max(all_x_b) > 0 else 1.0
                if xmax_b - xmin_b < 1e-6:
                    xmax_b = xmin_b + 1.0
                ymin_b = min(0.0, min(all_y_b))
                ymax_b = max(all_y_b) * 1.15 if max(all_y_b) > 0 else 1.0
                if ymax_b - ymin_b < 1e-6:
                    ymax_b = ymin_b + 1.0
                max_sz_b = max(all_sz_b) if all_sz_b else 1.0
                if max_sz_b < 1e-6:
                    max_sz_b = 1.0
                b_scale = max(25, min(200, int(cdata.get("bubble_scale") or 100))) / 100.0
                b_rep = str(cdata.get("bubble_size_represents") or "area").strip().lower()
                b_neg = bool(cdata.get("show_neg_bubbles", False))
                b_3d = bool(cdata.get("bubble_3d", False))
                max_rad = max(10.0, min(plot_r.width(), plot_r.height()) * 0.14 * b_scale)
                pad_b = max_rad + 6.0
                inner_w = max(24.0, plot_r.width() - pad_b * 2.0)
                inner_h = max(24.0, plot_r.height() - pad_b * 1.4)
                p.setFont(ui_font("Calibri", 9))
                for gi in range(5):
                    gy = plot_r.bottom() - (plot_r.height() * gi / 4.0)
                    p.setPen(QPen(QColor("#E2E8F0"), 1.0))
                    p.drawLine(QPointF(plot_r.left(), gy), QPointF(plot_r.right(), gy))
                    p.setPen(QColor("#64748B"))
                    tv = ymin_b + (ymax_b - ymin_b) * (gi / 4.0)
                    lbl_t = f"{int(round(tv))}" if (ymax_b - ymin_b) >= 10.0 else f"{tv:.1f}"
                    p.drawText(QRectF(plot_r.left() - 40.0, gy - 7.0, 36.0, 14.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, lbl_t)
                for gi in range(5):
                    gx = plot_r.left() + pad_b + (inner_w * gi / 4.0)
                    p.setPen(QPen(QColor("#F1F5F9"), 0.9))
                    p.drawLine(QPointF(gx, plot_r.top()), QPointF(gx, plot_r.bottom()))
                    p.setPen(QColor("#64748B"))
                    xv = xmin_b + (xmax_b - xmin_b) * (gi / 4.0)
                    xlbl = f"{int(round(xv))}" if (xmax_b - xmin_b) >= 10.0 else f"{xv:.1f}"
                    p.drawText(QRectF(gx - 20.0, plot_r.bottom() + 2.0, 40.0, 15.0), Qt.AlignmentFlag.AlignCenter, xlbl)
                p.setPen(QPen(QColor("#94A3B8"), 1.2))
                p.drawLine(plot_r.bottomLeft(), plot_r.bottomRight())
                p.drawLine(plot_r.topLeft(), plot_r.bottomLeft())
                for si, ser in enumerate(series):
                    scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                    ys = [float(v or 0.0) for v in (ser.get("values") or [])]
                    xs_raw = ser.get("x_values") or []
                    xs = [float(xs_raw[i]) for i in range(len(ys))] if len(xs_raw) >= len(ys) else [float(i + 1) for i in range(len(ys))]
                    sz_raw = ser.get("bubble_sizes") or []
                    szs = [float(sz_raw[i]) for i in range(len(ys))] if len(sz_raw) >= len(ys) else [max(1.0, abs(v)) for v in ys]
                    for ci, (xv, yv, sv) in enumerate(zip(xs, ys, szs)):
                        if sv < 0.0 and not b_neg:
                            continue
                        px = plot_r.left() + pad_b + ((xv - xmin_b) / (xmax_b - xmin_b)) * inner_w
                        py = plot_r.bottom() - (pad_b * 0.4) - ((yv - ymin_b) / (ymax_b - ymin_b)) * inner_h
                        ratio = abs(sv) / max_sz_b
                        rad = max(5.0, max_rad * (ratio if b_rep == "w" else _mb.sqrt(max(0.04, ratio))))
                        if sv < 0.0:
                            p.setBrush(QColor(255, 255, 255, 190))
                            p.setPen(QPen(scol, 1.8, Qt.PenStyle.DashLine))
                            p.drawEllipse(QPointF(px, py), rad, rad)
                        elif b_3d:
                            rgrad = QRadialGradient(QPointF(px - rad * 0.30, py - rad * 0.30), rad * 1.25)
                            c_hi = QColor(scol).lighter(165)
                            c_hi.setAlpha(235)
                            c_mid = QColor(scol)
                            c_mid.setAlpha(205)
                            c_dk = QColor(scol).darker(145)
                            c_dk.setAlpha(220)
                            rgrad.setColorAt(0.0, c_hi)
                            rgrad.setColorAt(0.55, c_mid)
                            rgrad.setColorAt(1.0, c_dk)
                            p.setBrush(rgrad)
                            p.setPen(QPen(scol.darker(130), 1.1))
                            p.drawEllipse(QPointF(px, py), rad, rad)
                        else:
                            bcol = QColor(scol)
                            bcol.setAlpha(155)
                            p.setBrush(bcol)
                            p.setPen(QPen(scol.darker(115), 1.4))
                            p.drawEllipse(QPointF(px, py), rad, rad)
                        if show_labels:
                            p.setPen(QColor("#0F172A"))
                            p.setFont(ui_font("Calibri", 8, QFont.Weight.Bold))
                            lbl_s = f"{int(round(sv))}" if abs(sv - round(sv)) < 0.05 else f"{sv:.1f}"
                            p.drawText(QRectF(px - 22.0, py - rad - 13.0, 44.0, 12.0), Qt.AlignmentFlag.AlignCenter, lbl_s)
                if has_leg:
                    lx_b = plot_r.left()
                    ly_b = y + h - 18.0
                    p.setFont(ui_font("Calibri", 9))
                    for si, ser in enumerate(series[:4]):
                        scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                        p.setBrush(scol)
                        p.setPen(Qt.PenStyle.NoPen)
                        p.drawEllipse(QPointF(lx_b + 5.0, ly_b + 6.5), 4.5, 4.5)
                        p.setPen(QColor("#334155"))
                        p.drawText(QRectF(lx_b + 13.0, ly_b - 1.0, 108.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, str(ser.get("name") or f"Bubble {si+1}")[:16])
                        lx_b += 116.0
            elif series and ctype == "scatter":
                n_pts = max(len(cats), max((len(s.get("values") or []) for s in series), default=1), 1)
                x_vals: list[float] = []
                for xi in range(n_pts):
                    try:
                        x_vals.append(float(cats[xi]))
                    except Exception:
                        x_vals.append(float(xi + 1))
                all_y = [float(v or 0.0) for s in series for v in (s.get("values") or [])] or [1.0]
                xmin = min(x_vals) if x_vals else 0.0
                xmax = max(x_vals) if x_vals else 1.0
                if xmax - xmin < 1e-6:
                    xmin, xmax = xmin - 1.0, xmax + 1.0
                ymax = max(max(all_y), 1.0)
                usable_h = max(16.0, plot_r.height() - (12.0 if show_labels else 0.0))
                p.setFont(ui_font("Calibri", 9))
                for gi in range(5):
                    gy = plot_r.bottom() - (usable_h * gi / 4.0)
                    p.setPen(QPen(QColor("#E2E8F0"), 1.0))
                    p.drawLine(QPointF(plot_r.left(), gy), QPointF(plot_r.right(), gy))
                    p.setPen(QColor("#64748B"))
                    tick_v = ymax * gi / 4.0
                    lbl_t = f"{int(round(tick_v))}" if ymax >= 10.0 else f"{tick_v:.1f}"
                    p.drawText(QRectF(plot_r.left() - 38.0, gy - 7.0, 34.0, 14.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, lbl_t)
                p.setPen(QPen(QColor("#94A3B8"), 1.2))
                p.drawLine(plot_r.bottomLeft(), plot_r.bottomRight())
                p.drawLine(plot_r.topLeft(), plot_r.bottomLeft())
                pad_x = 12.0
                usable_w = max(20.0, plot_r.width() - pad_x * 2.0)
                for si, ser in enumerate(series):
                    scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                    svals = [float(v or 0.0) for v in (ser.get("values") or [])]
                    pts = [
                        QPointF(
                            plot_r.left() + pad_x + ((x_vals[ci] - xmin) / (xmax - xmin)) * usable_w,
                            plot_r.bottom() - (max(0.0, v) / ymax) * usable_h,
                        )
                        for ci, v in enumerate(svals)
                        if ci < len(x_vals)
                    ]
                    p.setPen(QPen(scol, 2.2))
                    for pi_i in range(len(pts) - 1):
                        p.drawLine(pts[pi_i], pts[pi_i + 1])
                    p.setBrush(scol)
                    for ci, pt in enumerate(pts):
                        p.drawEllipse(pt, 4.0, 4.0)
                        if show_labels and ci < len(svals):
                            p.setPen(QColor("#0F172A"))
                            v = svals[ci]
                            vlbl = f"{int(round(v))}" if abs(v - round(v)) < 0.05 else f"{v:.1f}"
                            p.drawText(QRectF(pt.x() - 18.0, pt.y() - 15.0, 36.0, 12.0), Qt.AlignmentFlag.AlignCenter, vlbl)
                            p.setPen(QPen(scol, 2.2))
                p.setPen(QColor("#334155"))
                for xi in range(min(n_pts, 6)):
                    px = plot_r.left() + pad_x + ((x_vals[xi] - xmin) / (xmax - xmin)) * usable_w
                    xlbl = f"{int(round(x_vals[xi]))}" if abs(x_vals[xi] - round(x_vals[xi])) < 0.05 else f"{x_vals[xi]:.1f}"
                    p.drawText(QRectF(px - 18.0, plot_r.bottom() + 2.0, 36.0, 16.0), Qt.AlignmentFlag.AlignCenter, xlbl)
                lx = plot_r.left()
                ly = y + h - 18.0
                for si, ser in enumerate(series[:5]):
                    scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                    p.fillRect(QRectF(lx, ly + 2.0, 9.0, 9.0), scol)
                    p.setPen(QColor("#334155"))
                    p.drawText(QRectF(lx + 12.0, ly - 1.0, 92.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, str(ser.get("name") or f"S{si+1}")[:14])
                    lx += 98.0
            elif series and ctype in ("bar_stacked", "bar_percent"):
                n_cats = max(len(cats), max((len(s.get("values") or []) for s in series), default=1), 1)
                cat_totals = [
                    sum(max(0.0, float((s.get("values") or [])[ci])) for s in series if ci < len(s.get("values") or []))
                    for ci in range(n_cats)
                ]
                is_pct = ctype == "bar_percent"
                vmax = 100.0 if is_pct else max(max(cat_totals or [1.0]), 1.0)
                usable_h = max(16.0, plot_r.height() - (12.0 if show_labels and not is_pct else 0.0))
                p.setFont(ui_font("Calibri", 9))
                for gi in range(5):
                    gy = plot_r.bottom() - (usable_h * gi / 4.0)
                    p.setPen(QPen(QColor("#E2E8F0"), 1.0))
                    p.drawLine(QPointF(plot_r.left(), gy), QPointF(plot_r.right(), gy))
                    p.setPen(QColor("#64748B"))
                    tick_v = vmax * gi / 4.0
                    lbl_t = f"{int(round(tick_v))}%" if is_pct else (f"{int(round(tick_v))}" if vmax >= 10.0 else f"{tick_v:.1f}")
                    p.drawText(QRectF(plot_r.left() - 40.0, gy - 7.0, 36.0, 14.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, lbl_t)
                p.setPen(QPen(QColor("#94A3B8"), 1.2))
                p.drawLine(plot_r.bottomLeft(), plot_r.bottomRight())
                p.drawLine(plot_r.topLeft(), plot_r.bottomLeft())
                cat_step = plot_r.width() / n_cats
                bar_w = max(10.0, cat_step * 0.56)
                show_ser_lines = bool(cdata.get("series_lines", False))
                bar_xs: list[float] = []
                seg_tops: list[list[float]] = [[] for _ in range(len(series))]
                for ci in range(n_cats):
                    tot = max(cat_totals[ci], 1e-6)
                    bx = plot_r.left() + ci * cat_step + (cat_step - bar_w) * 0.5
                    bar_xs.append(bx)
                    cur_top = plot_r.bottom()
                    for si, ser in enumerate(series):
                        svals = ser.get("values") or []
                        v = max(0.0, float(svals[ci])) if ci < len(svals) else 0.0
                        if v <= 0.0:
                            seg_tops[si].append(cur_top)
                            continue
                        frac = (v / tot) if is_pct else (v / vmax)
                        seg_h = max(1.0, frac * usable_h)
                        scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                        p.setPen(Qt.PenStyle.NoPen)
                        p.setBrush(scol)
                        seg_rect = QRectF(bx, cur_top - seg_h, bar_w, seg_h)
                        p.drawRect(seg_rect)
                        if show_labels and seg_h >= 12.0:
                            p.setPen(QColor("#FFFFFF"))
                            vlbl = f"{int(round(v / tot * 100))}%" if is_pct else (f"{int(round(v))}" if abs(v - round(v)) < 0.05 else f"{v:.1f}")
                            p.drawText(seg_rect, Qt.AlignmentFlag.AlignCenter, vlbl)
                        cur_top -= seg_h
                        seg_tops[si].append(cur_top)
                if show_ser_lines and n_cats >= 2:
                    p.setPen(QPen(QColor("#475569"), 1.0, Qt.PenStyle.DashLine))
                    for si in range(len(series)):
                        for ci in range(n_cats - 1):
                            p.drawLine(
                                QPointF(bar_xs[ci] + bar_w, seg_tops[si][ci]),
                                QPointF(bar_xs[ci + 1], seg_tops[si][ci + 1]),
                            )
                p.setPen(QColor("#334155"))
                for ci in range(n_cats):
                    clbl = cats[ci] if ci < len(cats) else f"#{ci + 1}"
                    p.drawText(QRectF(plot_r.left() + ci * cat_step, plot_r.bottom() + 2.0, cat_step, 16.0), Qt.AlignmentFlag.AlignCenter, clbl[:10])
                lx = plot_r.left()
                ly = y + h - 18.0
                for si, ser in enumerate(series[:5]):
                    scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                    p.fillRect(QRectF(lx, ly + 2.0, 9.0, 9.0), scol)
                    p.setPen(QColor("#334155"))
                    p.drawText(QRectF(lx + 12.0, ly - 1.0, 92.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, str(ser.get("name") or f"S{si+1}")[:14])
                    lx += 98.0
            elif series and ctype in ("area_stacked", "area_percent"):
                n_cats = max(len(cats), max((len(s.get("values") or []) for s in series), default=1), 1)
                cat_totals = [
                    sum(max(0.0, float((s.get("values") or [])[ci])) for s in series if ci < len(s.get("values") or []))
                    for ci in range(n_cats)
                ]
                is_pct = ctype == "area_percent"
                vmax = 100.0 if is_pct else max(max(cat_totals or [1.0]), 1.0)
                usable_h = max(16.0, plot_r.height() - (12.0 if show_labels else 0.0))
                p.setFont(ui_font("Calibri", 9))
                for gi in range(5):
                    gy = plot_r.bottom() - (usable_h * gi / 4.0)
                    p.setPen(QPen(QColor("#E2E8F0"), 1.0))
                    p.drawLine(QPointF(plot_r.left(), gy), QPointF(plot_r.right(), gy))
                    p.setPen(QColor("#64748B"))
                    tick_v = vmax * gi / 4.0
                    lbl_t = f"{int(round(tick_v))}%" if is_pct else f"{int(round(tick_v))}"
                    p.drawText(QRectF(plot_r.left() - 38.0, gy - 7.0, 34.0, 14.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, lbl_t)
                p.setPen(QPen(QColor("#94A3B8"), 1.2))
                p.drawLine(plot_r.bottomLeft(), plot_r.bottomRight())
                p.drawLine(plot_r.topLeft(), plot_r.bottomLeft())
                cat_step = plot_r.width() / n_cats
                cum_prev = [0.0] * n_cats
                for si, ser in enumerate(series):
                    scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                    svals = [max(0.0, float((ser.get("values") or [])[ci])) if ci < len(ser.get("values") or []) else 0.0 for ci in range(n_cats)]
                    cum_next: list[float] = []
                    for ci in range(n_cats):
                        tot = max(cat_totals[ci], 1e-6)
                        delta = (svals[ci] / tot * 100.0) if is_pct else svals[ci]
                        cum_next.append(cum_prev[ci] + delta)
                    top_pts = [QPointF(plot_r.left() + (ci + 0.5) * cat_step, plot_r.bottom() - (cum_next[ci] / vmax) * usable_h) for ci in range(n_cats)]
                    bot_pts = [QPointF(plot_r.left() + (ci + 0.5) * cat_step, plot_r.bottom() - (cum_prev[ci] / vmax) * usable_h) for ci in range(n_cats - 1, -1, -1)]
                    if len(top_pts) >= 2:
                        acol = QColor(scol)
                        acol.setAlpha(150)
                        p.setPen(QPen(scol, 1.6))
                        p.setBrush(acol)
                        p.drawPolygon(QPolygonF(top_pts + bot_pts))
                    cum_prev = cum_next
                p.setPen(QColor("#334155"))
                for ci in range(n_cats):
                    clbl = cats[ci] if ci < len(cats) else f"#{ci + 1}"
                    p.drawText(QRectF(plot_r.left() + ci * cat_step, plot_r.bottom() + 2.0, cat_step, 15.0), Qt.AlignmentFlag.AlignCenter, clbl[:10])
                if has_leg:
                    ly_l = (y + title_h + 2.0) if leg_pos in ("t", "top") else (y + h - 18.0)
                    lx_l = plot_r.left()
                    for si, ser in enumerate(series[:4]):
                        scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                        p.fillRect(QRectF(lx_l, ly_l + 2.0, 9.0, 9.0), scol)
                        p.setPen(QColor("#334155"))
                        p.drawText(QRectF(lx_l + 12.0, ly_l - 1.0, 82.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, str(ser.get("name") or f"S{si+1}")[:12])
                        lx_l += 88.0
            elif series:
                import math as _m

                prim_series = [s for s in series if not bool(s.get("secondary_axis", False))] if has_sec_axis else series
                sec_series = [s for s in series if bool(s.get("secondary_axis", False))] if has_sec_axis else []
                if not prim_series:
                    prim_series = series
                    sec_series = []
                    has_sec_axis = False
                all_vals = [float(v or 0.0) for s in prim_series for v in (s.get("values") or [])] or [1.0]
                ch_ax = el.get("chart") or {}
                raw_vmin = ch_ax.get("val_min")
                raw_vmax = ch_ax.get("val_max")
                raw_mu = ch_ax.get("val_major_unit")
                val_fmt = str(ch_ax.get("val_num_fmt") or "").strip()
                raw_log = ch_ax.get("val_log_base")
                log_base = float(raw_log) if (raw_log is not None and 2.0 <= float(raw_log) <= 1000.0) else None
                rev_axis = bool(ch_ax.get("val_reverse_order", False))
                err_type = str(ch_ax.get("err_bar_type") or "").strip()
                err_vtype = str(ch_ax.get("err_bar_val_type") or "fixedVal").strip()
                err_val = float(ch_ax.get("err_bar_val") or 0.0)

                if log_base is not None:
                    pos_vals = [v for v in all_vals if v > 0.0] or [1.0]
                    lo_exp = int(_m.floor(_m.log(min(pos_vals), log_base)))
                    hi_exp = int(_m.ceil(_m.log(max(pos_vals), log_base)))
                    if hi_exp <= lo_exp:
                        hi_exp = lo_exp + 1
                    vmin = float(raw_vmin) if (raw_vmin is not None and float(raw_vmin) > 0.0) else (log_base ** lo_exp)
                    vmax = float(raw_vmax) if (raw_vmax is not None and float(raw_vmax) > vmin) else (log_base ** hi_exp)
                    log_min = _m.log(max(1e-9, vmin), log_base)
                    log_max = _m.log(max(vmin * 1.001, vmax), log_base)
                    log_span = max(1e-6, log_max - log_min)
                    n_steps = max(2, min(8, hi_exp - lo_exp))
                else:
                    vmin = float(raw_vmin) if raw_vmin is not None else 0.0
                    vmax = float(raw_vmax) if (raw_vmax is not None and float(raw_vmax) > vmin) else max(max(all_vals), vmin + 1.0)
                    vspan = max(1e-6, vmax - vmin)
                    n_steps = 4
                    if raw_mu is not None and float(raw_mu) > 0.0:
                        est = int(round(vspan / float(raw_mu)))
                        if 2 <= est <= 12:
                            n_steps = est

                def _norm_y(val: float) -> float:
                    if log_base is not None:
                        lv = _m.log(max(1e-9, val), log_base)
                        f = max(0.0, min(1.0, (lv - log_min) / log_span))
                    else:
                        f = max(0.0, min(1.0, (val - vmin) / vspan))
                    return (1.0 - f) if rev_axis else f

                n_cats = max(len(cats), max((len(s.get("values") or []) for s in series), default=1), 1)
                _du_key = str(ch_ax.get("display_units") or "").strip()
                _du_map = {
                    "hundreds": (100.0, "Hundreds"),
                    "thousands": (1000.0, "Thousands"),
                    "tenThousands": (10000.0, "10 Thousands"),
                    "hundredThousands": (100000.0, "100 Thousands"),
                    "millions": (1000000.0, "Millions"),
                    "billions": (1000000000.0, "Billions"),
                    "trillions": (1000000000000.0, "Trillions"),
                }
                du_div, du_lbl = _du_map.get(_du_key, (1.0, ""))
                # Horizontal gridlines + Y tick labels (+ optional minor gridlines & displayUnits)
                p.setFont(ui_font("Calibri", 9))
                if du_lbl:
                    p.setPen(QColor("#475569"))
                    du_x = max(x + 10.0, plot_r.left() - 34.0)
                    du_y = max(y + 8.0, plot_r.top() - 25.0)
                    p.drawText(QRectF(du_x, du_y, 92.0, 14.0), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, f"({du_lbl})")
                if minor_gridlines:
                    p.setPen(QPen(QColor("#F1F5F9"), 0.8, Qt.PenStyle.DotLine))
                    for mgi in range(n_steps):
                        mgy = plot_r.bottom() - (plot_r.height() * (mgi + 0.5) / float(n_steps))
                        p.drawLine(QPointF(plot_r.left(), mgy), QPointF(plot_r.right(), mgy))
                for gi in range(n_steps + 1):
                    frac_t = gi / float(n_steps)
                    gy = (plot_r.top() + plot_r.height() * frac_t) if rev_axis else (plot_r.bottom() - plot_r.height() * frac_t)
                    p.setPen(QPen(QColor("#E2E8F0"), 1.0))
                    p.drawLine(QPointF(plot_r.left(), gy), QPointF(plot_r.right(), gy))
                    p.setPen(QColor("#64748B"))
                    if log_base is not None:
                        tick_v = log_base ** (log_min + log_span * frac_t)
                    else:
                        tick_v = vmin + vspan * frac_t
                    disp_v = tick_v / du_div
                    if "%" in val_fmt:
                        lbl_t = f"{int(round(disp_v * 100))}%"
                    elif "," in val_fmt:
                        pref = "$" if "$" in val_fmt else ""
                        lbl_t = f"{pref}{int(round(disp_v)):,}"
                    else:
                        lbl_t = f"{int(round(disp_v)):,}" if disp_v >= 1000.0 else (f"{int(round(disp_v))}" if (vmax / du_div) >= 10.0 else f"{disp_v:.1f}")
                    p.drawText(QRectF(plot_r.left() - 44.0, gy - 7.0, 40.0, 14.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, lbl_t)
                p.setPen(QPen(QColor("#94A3B8"), 1.2))
                p.drawLine(plot_r.bottomLeft(), plot_r.bottomRight())
                p.drawLine(plot_r.topLeft(), plot_r.bottomLeft())
                # PowerPoint 16 Major / Minor Axis Tick Marks (<c:majorTickMark>, <c:minorTickMark>)
                maj_tick = str(cdata.get("major_tick_mark") or "").strip().lower()
                min_tick = str(cdata.get("minor_tick_mark") or "").strip().lower()
                if maj_tick in ("in", "out", "cross"):
                    p.setPen(QPen(QColor("#475569"), 1.2))
                    for gi in range(n_steps + 1):
                        frac_t = gi / float(n_steps)
                        gy = (plot_r.top() + plot_r.height() * frac_t) if rev_axis else (plot_r.bottom() - plot_r.height() * frac_t)
                        x_l = plot_r.left() - (4.5 if maj_tick in ("out", "cross") else 0.0)
                        x_r = plot_r.left() + (4.5 if maj_tick in ("in", "cross") else 0.0)
                        p.drawLine(QPointF(x_l, gy), QPointF(x_r, gy))
                if min_tick in ("in", "out", "cross"):
                    p.setPen(QPen(QColor("#94A3B8"), 0.9))
                    for mgi in range(n_steps):
                        mgy = plot_r.bottom() - (plot_r.height() * (mgi + 0.5) / float(n_steps))
                        x_l = plot_r.left() - (2.8 if min_tick in ("out", "cross") else 0.0)
                        x_r = plot_r.left() + (2.8 if min_tick in ("in", "cross") else 0.0)
                        p.drawLine(QPointF(x_l, mgy), QPointF(x_r, mgy))
                cat_step = plot_r.width() / n_cats
                if maj_tick in ("in", "out", "cross"):
                    p.setPen(QPen(QColor("#475569"), 1.2))
                    for ci in range(n_cats):
                        tx_c = plot_r.left() + (ci + 0.5) * cat_step
                        y_t = plot_r.bottom() - (4.0 if maj_tick in ("in", "cross") else 0.0)
                        y_b = plot_r.bottom() + (4.0 if maj_tick in ("out", "cross") else 0.0)
                        p.drawLine(QPointF(tx_c, y_t), QPointF(tx_c, y_b))
                if ctype in ("line", "line_markers", "area"):
                    usable_h = plot_r.height() if (log_base is not None or rev_axis or err_type in ("both", "plus", "minus")) else max(16.0, plot_r.height() - (12.0 if show_labels else 0.0))
                    show_drop = bool(cdata.get("drop_lines", False))
                    show_hilow = bool(cdata.get("hi_low_lines", False))
                    show_updown = bool(cdata.get("up_down_bars", False))
                    ud_gap = max(20, min(500, int(cdata.get("up_down_gap_width") or 150)))
                    all_series_pts: list[list[QPointF]] = []
                    for ser in series:
                        sv_pre = [float(v or 0.0) for v in (ser.get("values") or [])]
                        all_series_pts.append([
                            QPointF(plot_r.left() + (ci + 0.5) * cat_step, plot_r.bottom() - _norm_y(v) * usable_h)
                            for ci, v in enumerate(sv_pre)
                        ])
                    # Drop lines (vertical dotted guides from each point down to X-axis)
                    if show_drop and all_series_pts:
                        p.setPen(QPen(QColor("#94A3B8"), 1.0, Qt.PenStyle.DotLine))
                        for spts in all_series_pts:
                            for pt in spts:
                                p.drawLine(pt, QPointF(pt.x(), plot_r.bottom()))
                    # Hi-Low lines (vertical min-to-max connector across series at each category)
                    if show_hilow and len(all_series_pts) >= 2:
                        p.setPen(QPen(QColor("#334155"), 1.4))
                        for ci in range(n_cats):
                            ys_c = [spts[ci].y() for spts in all_series_pts if ci < len(spts)]
                            if len(ys_c) >= 2:
                                cx_c = plot_r.left() + (ci + 0.5) * cat_step
                                p.drawLine(QPointF(cx_c, min(ys_c)), QPointF(cx_c, max(ys_c)))
                    # Up/Down bars (candlestick body between first and last series)
                    if show_updown and len(all_series_pts) >= 2:
                        bar_w_ud = max(8.0, min(cat_step * 0.52, cat_step / (1.0 + ud_gap / 100.0)))
                        first_pts = all_series_pts[0]
                        last_pts = all_series_pts[-1]
                        for ci in range(min(len(first_pts), len(last_pts))):
                            y_open = first_pts[ci].y()
                            y_close = last_pts[ci].y()
                            cx_c = first_pts[ci].x()
                            is_up = y_close <= y_open  # smaller Y = higher value
                            top_y = min(y_open, y_close)
                            bh_ud = max(3.0, abs(y_close - y_open))
                            p.setPen(QPen(QColor("#047857" if is_up else "#B91C1C"), 1.2))
                            p.setBrush(QColor("#10B981" if is_up else "#EF4444"))
                            p.drawRect(QRectF(cx_c - bar_w_ud * 0.5, top_y, bar_w_ud, bh_ud))
                    for si, ser in enumerate(series):
                        scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                        svals = [float(v or 0.0) for v in (ser.get("values") or [])]
                        pts = [
                            QPointF(plot_r.left() + (ci + 0.5) * cat_step, plot_r.bottom() - _norm_y(v) * usable_h)
                            for ci, v in enumerate(svals)
                        ]
                        is_smooth = bool(ser.get("smooth", False)) and len(pts) >= 3
                        if is_smooth:
                            curve_path = QPainterPath(pts[0])
                            for pi_i in range(len(pts) - 1):
                                p0 = pts[pi_i - 1] if pi_i > 0 else pts[pi_i]
                                p1 = pts[pi_i]
                                p2 = pts[pi_i + 1]
                                p3 = pts[pi_i + 2] if (pi_i + 2) < len(pts) else pts[pi_i + 1]
                                c1 = QPointF(p1.x() + (p2.x() - p0.x()) / 6.0, p1.y() + (p2.y() - p0.y()) / 6.0)
                                c2 = QPointF(p2.x() - (p3.x() - p1.x()) / 6.0, p2.y() - (p3.y() - p1.y()) / 6.0)
                                curve_path.cubicTo(c1, c2, p2)
                            if ctype == "area":
                                acol = QColor(scol)
                                acol.setAlpha(72)
                                fill_path = QPainterPath(curve_path)
                                fill_path.lineTo(pts[-1].x(), plot_r.bottom())
                                fill_path.lineTo(pts[0].x(), plot_r.bottom())
                                fill_path.closeSubpath()
                                p.setPen(Qt.PenStyle.NoPen)
                                p.setBrush(acol)
                                p.drawPath(fill_path)
                            p.setBrush(Qt.BrushStyle.NoBrush)
                            p.setPen(QPen(scol, 2.4))
                            p.drawPath(curve_path)
                        else:
                            if ctype == "area" and len(pts) >= 2:
                                acol = QColor(scol)
                                acol.setAlpha(72)
                                poly_pts = [QPointF(pts[0].x(), plot_r.bottom()), *pts, QPointF(pts[-1].x(), plot_r.bottom())]
                                p.setPen(Qt.PenStyle.NoPen)
                                p.setBrush(acol)
                                p.drawPolygon(QPolygonF(poly_pts))
                            p.setPen(QPen(scol, 2.4))
                            for pi_i in range(len(pts) - 1):
                                p.drawLine(pts[pi_i], pts[pi_i + 1])
                        # PowerPoint 16 Error Bars whiskers on primary series
                        if si == 0 and err_type in ("both", "plus", "minus") and svals:
                            mean_v = sum(svals) / max(1, len(svals))
                            stdev_v = (_m.sqrt(sum((x - mean_v) ** 2 for x in svals) / max(1, len(svals)))) if len(svals) > 1 else 0.0
                            p.setPen(QPen(QColor("#334155"), 1.2))
                            for ci, (pt, v) in enumerate(zip(pts, svals)):
                                if err_vtype == "percentage":
                                    dv = abs(v) * (max(0.0, err_val) / 100.0)
                                elif err_vtype == "stdDev":
                                    dv = stdev_v * max(0.5, err_val or 1.0)
                                elif err_vtype == "stdErr":
                                    dv = stdev_v / max(1.0, _m.sqrt(len(svals)))
                                else:
                                    dv = max(0.0, err_val)
                                y_hi = plot_r.bottom() - _norm_y(v + dv) * usable_h
                                y_lo = plot_r.bottom() - _norm_y(max(1e-6 if log_base else vmin, v - dv)) * usable_h
                                y_top_e = y_hi if err_type in ("both", "plus") else pt.y()
                                y_bot_e = y_lo if err_type in ("both", "minus") else pt.y()
                                p.drawLine(QPointF(pt.x(), y_top_e), QPointF(pt.x(), y_bot_e))
                                if err_type in ("both", "plus"):
                                    p.drawLine(QPointF(pt.x() - 4.0, y_top_e), QPointF(pt.x() + 4.0, y_top_e))
                                if err_type in ("both", "minus"):
                                    p.drawLine(QPointF(pt.x() - 4.0, y_bot_e), QPointF(pt.x() + 4.0, y_bot_e))
                        m_rad = 4.6 if ctype == "line_markers" else 3.2
                        for ci, pt in enumerate(pts):
                            if ctype == "line_markers":
                                p.setPen(QPen(scol, 1.8))
                                p.setBrush(QColor("#FFFFFF"))
                                p.drawEllipse(pt, m_rad, m_rad)
                            else:
                                p.setBrush(scol)
                                p.drawEllipse(pt, m_rad, m_rad)
                            if show_labels and ci < len(svals):
                                p.setPen(QColor("#0F172A"))
                                v = svals[ci]
                                vlbl = f"{int(round(v))}" if abs(v - round(v)) < 0.05 else f"{v:.1f}"
                                if si == 0 and err_type in ("both", "plus", "minus"):
                                    if pt.x() + 52.0 <= plot_r.right():
                                        p.drawText(QRectF(pt.x() + 8.0, pt.y() - 7.0, 44.0, 14.0), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, vlbl)
                                    else:
                                        p.drawText(QRectF(pt.x() - 52.0, pt.y() - 7.0, 44.0, 14.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, vlbl)
                                else:
                                    # When Up/Down bars are visible, place the lower point's label below its marker so it never overlaps the bar body
                                    below_lbl = False
                                    if show_updown and len(all_series_pts) >= 2 and ci < len(all_series_pts[0]) and ci < len(all_series_pts[-1]):
                                        other_y = all_series_pts[-1][ci].y() if si == 0 else all_series_pts[0][ci].y()
                                        if pt.y() > other_y + 2.0:
                                            below_lbl = True
                                    lbl_y = (pt.y() + 6.0) if below_lbl else (pt.y() - 16.0)
                                    p.drawText(QRectF(pt.x() - 18.0, lbl_y, 36.0, 12.0), Qt.AlignmentFlag.AlignCenter, vlbl)
                                p.setPen(QPen(scol, 2.4))
                else:
                    bar_series = prim_series if has_sec_axis else series
                    n_ser = max(1, len(bar_series))
                    ch_d = el.get("chart") or {}
                    raw_gw = int(ch_d.get("gap_width") or 0)
                    gw_pct = max(20, min(500, raw_gw)) if raw_gw > 0 else 150
                    raw_ov = ch_d.get("overlap")
                    ov_pct = max(-100, min(100, int(raw_ov))) if raw_ov is not None else 0
                    ov_frac = ov_pct / 100.0
                    # PowerPoint bar geometry: total cluster width scales inversely with gapWidth
                    eff_bars = max(0.8, n_ser - (n_ser - 1) * ov_frac)
                    denom_units = eff_bars + (gw_pct / 100.0)
                    bar_w = max(4.0, (cat_step / max(1.0, denom_units)) * 0.96)
                    step_x = bar_w * (1.0 - ov_frac)
                    cluster_w = bar_w + max(0, n_ser - 1) * step_x
                    is_3d = bool(ch_d.get("view_3d", False)) and not has_sec_axis
                    bar_shape_3d = str(ch_d.get("bar_shape") or "box").strip().lower()
                    dx3 = max(5.0, min(14.0, bar_w * 0.32)) if is_3d else 0.0
                    dy3 = max(4.0, min(11.0, dx3 * 0.72)) if is_3d else 0.0
                    if is_3d:
                        floor_poly = QPolygonF([
                            QPointF(plot_r.left(), plot_r.bottom()),
                            QPointF(plot_r.left() + dx3, plot_r.bottom() - dy3),
                            QPointF(plot_r.right() + dx3 * 0.5, plot_r.bottom() - dy3),
                            QPointF(plot_r.right() - dx3 * 0.5, plot_r.bottom()),
                        ])
                        p.setPen(QPen(QColor("#CBD5E1"), 0.8))
                        p.setBrush(QColor("#F1F5F9"))
                        p.drawPolygon(floor_poly)
                    for si, ser in enumerate(bar_series):
                        scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                        svals = [float(v or 0.0) for v in (ser.get("values") or [])]
                        for ci, v in enumerate(svals):
                            bh = max(2.0, _norm_y(v) * (plot_r.height() - (16.0 if (show_labels or is_3d) else 0.0)))
                            bx = plot_r.left() + ci * cat_step + (cat_step - cluster_w) * 0.5 + si * step_x
                            by_top = plot_r.bottom() - bh
                            if is_3d and bar_shape_3d == "cylinder":
                                cap_h = max(6.0, min(14.0, bar_w * 0.34))
                                cyl_grad = QLinearGradient(bx, 0.0, bx + bar_w, 0.0)
                                cyl_grad.setColorAt(0.0, scol.darker(122))
                                cyl_grad.setColorAt(0.32, scol.lighter(128))
                                cyl_grad.setColorAt(0.72, scol)
                                cyl_grad.setColorAt(1.0, scol.darker(138))
                                p.setPen(QPen(scol.darker(145), 0.75))
                                p.setBrush(cyl_grad)
                                body_path = QPainterPath()
                                body_path.moveTo(bx, by_top)
                                body_path.lineTo(bx, plot_r.bottom() - cap_h * 0.35)
                                body_path.arcTo(QRectF(bx, plot_r.bottom() - cap_h * 0.85, bar_w, cap_h), 180.0, 180.0)
                                body_path.lineTo(bx + bar_w, by_top)
                                body_path.closeSubpath()
                                p.drawPath(body_path)
                                p.setBrush(scol.lighter(132))
                                p.drawEllipse(QRectF(bx, by_top - cap_h * 0.5, bar_w, cap_h))
                            elif is_3d and bar_shape_3d in ("cone", "conetomax"):
                                cap_h = max(6.0, min(13.0, bar_w * 0.32))
                                cone_grad = QLinearGradient(bx, 0.0, bx + bar_w, 0.0)
                                cone_grad.setColorAt(0.0, scol.darker(120))
                                cone_grad.setColorAt(0.36, scol.lighter(128))
                                cone_grad.setColorAt(1.0, scol.darker(140))
                                p.setPen(QPen(scol.darker(145), 0.75))
                                p.setBrush(cone_grad)
                                apex = QPointF(bx + bar_w * 0.5, by_top)
                                cone_path = QPainterPath()
                                cone_path.moveTo(apex)
                                cone_path.lineTo(bx, plot_r.bottom() - cap_h * 0.35)
                                cone_path.arcTo(QRectF(bx, plot_r.bottom() - cap_h * 0.85, bar_w, cap_h), 180.0, 180.0)
                                cone_path.closeSubpath()
                                p.drawPath(cone_path)
                            elif is_3d and bar_shape_3d in ("pyramid", "pyramidtomax"):
                                apex = QPointF(bx + bar_w * 0.5 + dx3 * 0.4, by_top - dy3 * 0.4)
                                left_f = QPolygonF([apex, QPointF(bx, plot_r.bottom()), QPointF(bx + bar_w, plot_r.bottom())])
                                right_f = QPolygonF([apex, QPointF(bx + bar_w, plot_r.bottom()), QPointF(bx + bar_w + dx3, plot_r.bottom() - dy3)])
                                p.setPen(QPen(scol.darker(140), 0.75))
                                p.setBrush(scol.lighter(108))
                                p.drawPolygon(left_f)
                                p.setBrush(scol.darker(132))
                                p.drawPolygon(right_f)
                            else:
                                if is_3d:
                                    top_face = QPolygonF([
                                        QPointF(bx, by_top),
                                        QPointF(bx + dx3, by_top - dy3),
                                        QPointF(bx + bar_w + dx3, by_top - dy3),
                                        QPointF(bx + bar_w, by_top),
                                    ])
                                    side_face = QPolygonF([
                                        QPointF(bx + bar_w, by_top),
                                        QPointF(bx + bar_w + dx3, by_top - dy3),
                                        QPointF(bx + bar_w + dx3, plot_r.bottom() - dy3),
                                        QPointF(bx + bar_w, plot_r.bottom()),
                                    ])
                                    p.setPen(QPen(scol.darker(140), 0.7))
                                    p.setBrush(scol.lighter(122))
                                    p.drawPolygon(top_face)
                                    p.setBrush(scol.darker(126))
                                    p.drawPolygon(side_face)
                                p.setPen(QPen(scol.darker(135), 0.7) if is_3d else Qt.PenStyle.NoPen)
                                p.setBrush(scol)
                                p.drawRect(QRectF(bx, by_top, bar_w, bh))
                            if show_labels:
                                dv_l = v / du_div
                                vlbl = f"{int(round(dv_l))}" if abs(dv_l - round(dv_l)) < 0.05 else f"{dv_l:.1f}"
                                if has_sec_axis and bh >= 24.0:
                                    p.setPen(QColor("#FFFFFF"))
                                    p.setFont(ui_font("Calibri", 8, QFont.Weight.Bold))
                                    p.drawText(QRectF(bx, plot_r.bottom() - 20.0, bar_w, 14.0), Qt.AlignmentFlag.AlignCenter, vlbl)
                                else:
                                    p.setPen(QColor("#0F172A"))
                                    lbl_x = bx + (dx3 * 0.5 if is_3d else 0.0) - 6.0
                                    lbl_y = by_top - dy3 - (15.0 if is_3d else 13.0)
                                    p.drawText(QRectF(lbl_x, lbl_y, bar_w + 12.0, 13.0), Qt.AlignmentFlag.AlignCenter, vlbl)
                    # PowerPoint 16 Combo Chart Secondary Value Axis + Line/Marker Series Overlay
                    if has_sec_axis and sec_series:
                        sec_vals_all = [float(v or 0.0) for s in sec_series for v in (s.get("values") or [])] or [1.0]
                        sv_min = min(0.0, min(sec_vals_all))
                        sv_max = max(max(sec_vals_all), sv_min + 1.0)
                        sv_span = max(1e-6, sv_max - sv_min)
                        sec_usable_h = max(16.0, plot_r.height() - (22.0 if show_labels else 4.0))
                        # Right secondary Y axis line + ticks + labels
                        p.setPen(QPen(QColor("#C43E1C"), 1.3))
                        p.drawLine(plot_r.topRight(), plot_r.bottomRight())
                        p.setFont(ui_font("Calibri", 9))
                        for gi in range(n_steps + 1):
                            frac_s = gi / float(n_steps)
                            gy_s = plot_r.bottom() - plot_r.height() * frac_s
                            p.setPen(QPen(QColor("#C43E1C"), 1.0))
                            p.drawLine(QPointF(plot_r.right(), gy_s), QPointF(plot_r.right() + 4.0, gy_s))
                            stv = sv_min + sv_span * frac_s
                            slbl = f"{int(round(stv))}%" if sv_max <= 100.0 and "%" in sec_val_ax_title else (f"{int(round(stv))}" if sv_max >= 10.0 else f"{stv:.1f}")
                            p.drawText(QRectF(plot_r.right() + 5.0, gy_s - 7.0, 38.0, 14.0), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, slbl)
                        for s_off, ser in enumerate(sec_series):
                            scol = QColor(str(ser.get("color") or palette[(len(bar_series) + s_off) % len(palette)]))
                            svals = [float(v or 0.0) for v in (ser.get("values") or [])]
                            spts = [
                                QPointF(
                                    plot_r.left() + (ci + 0.5) * cat_step,
                                    plot_r.bottom() - max(0.0, min(1.0, (v - sv_min) / sv_span)) * sec_usable_h,
                                )
                                for ci, v in enumerate(svals)
                            ]
                            p.setPen(QPen(scol, 2.5))
                            for pi_i in range(len(spts) - 1):
                                p.drawLine(spts[pi_i], spts[pi_i + 1])
                            for ci, pt in enumerate(spts):
                                p.setPen(QPen(scol, 2.0))
                                p.setBrush(QColor("#FFFFFF"))
                                p.drawEllipse(pt, 4.5, 4.5)
                                if show_labels and ci < len(svals):
                                    p.setPen(scol.darker(120))
                                    p.setFont(ui_font("Calibri", 8, QFont.Weight.Bold))
                                    vv = svals[ci]
                                    vlbl = f"{int(round(vv))}%" if "%" in sec_val_ax_title else (f"{int(round(vv))}" if abs(vv - round(vv)) < 0.05 else f"{vv:.1f}")
                                    p.drawText(QRectF(pt.x() - 20.0, pt.y() - 18.0, 40.0, 13.0), Qt.AlignmentFlag.AlignCenter, vlbl)
                # Optional regression / movingAvg trendline with PowerPoint 16 forward/backward forecast & intercept
                if trendline_type and series:
                    t_vals = [float(v or 0.0) for v in (series[0].get("values") or [])]
                    if len(t_vals) >= 2:
                        tn = len(t_vals)
                        usable_th = max(16.0, plot_r.height() - (12.0 if show_labels else 0.0))
                        t_fwd = max(0.0, float(cdata.get("trendline_forward") or 0.0))
                        t_bwd = max(0.0, float(cdata.get("trendline_backward") or 0.0))
                        t_icpt = cdata.get("trendline_intercept")
                        t_period = max(2, int(cdata.get("trendline_period") or 2))
                        if trendline_type == "movingavg" and tn >= t_period:
                            ma_pts: list[QPointF] = []
                            for ci in range(t_period - 1, tn):
                                avg_v = sum(t_vals[ci - t_period + 1 : ci + 1]) / float(t_period)
                                ma_pts.append(
                                    QPointF(
                                        plot_r.left() + (ci + 0.5) * cat_step,
                                        plot_r.bottom() - max(0.0, min(1.0, (avg_v - vmin) / vspan)) * usable_th,
                                    )
                                )
                            p.setPen(QPen(QColor("#0F172A"), 1.8, Qt.PenStyle.DashLine))
                            for mi in range(len(ma_pts) - 1):
                                p.drawLine(ma_pts[mi], ma_pts[mi + 1])
                        else:
                            if t_icpt is not None:
                                intercept = float(t_icpt)
                                denom_i = sum((i + 1) ** 2 for i in range(tn)) or 1.0
                                slope = sum((i + 1) * (t_vals[i] - intercept) for i in range(tn)) / denom_i
                                x_start_u = 1.0 - t_bwd
                                x_end_u = float(tn) + t_fwd
                                y0_v = max(vmin, min(vmax, intercept + slope * 1.0))
                                y1_v = max(vmin, min(vmax, intercept + slope * float(tn)))
                                yf_v = max(vmin, min(vmax, intercept + slope * x_end_u))
                                yb_v = max(vmin, min(vmax, intercept + slope * x_start_u))
                            else:
                                xm = (tn - 1) * 0.5
                                ym = sum(t_vals) / tn
                                denom = sum((i - xm) ** 2 for i in range(tn)) or 1.0
                                slope = sum((i - xm) * (t_vals[i] - ym) for i in range(tn)) / denom
                                intercept = ym - slope * xm
                                y0_v = max(vmin, min(vmax, intercept))
                                y1_v = max(vmin, min(vmax, intercept + slope * (tn - 1)))
                                yf_v = max(vmin, min(vmax, intercept + slope * ((tn - 1) + t_fwd)))
                                yb_v = max(vmin, min(vmax, intercept + slope * (-t_bwd)))
                            tp0 = QPointF(plot_r.left() + 0.5 * cat_step, plot_r.bottom() - ((y0_v - vmin) / vspan) * usable_th)
                            tp1 = QPointF(plot_r.left() + (tn - 0.5) * cat_step, plot_r.bottom() - ((y1_v - vmin) / vspan) * usable_th)
                            p.setPen(QPen(QColor("#0F172A"), 1.8, Qt.PenStyle.DashLine))
                            p.drawLine(tp0, tp1)
                            if t_fwd > 0.05:
                                fx_end = min(plot_r.right() - 2.0, plot_r.left() + (tn - 0.5 + min(t_fwd, 0.48)) * cat_step)
                                tpf = QPointF(fx_end, plot_r.bottom() - ((yf_v - vmin) / vspan) * usable_th)
                                p.setPen(QPen(QColor("#D97706"), 1.8, Qt.PenStyle.DotLine))
                                p.drawLine(tp1, tpf)
                                p.setPen(QPen(QColor("#D97706"), 1.5))
                                p.setBrush(QColor("#FFFBEB"))
                                p.drawEllipse(tpf, 3.6, 3.6)
                            if t_bwd > 0.05:
                                bx_start = max(plot_r.left() + 2.0, plot_r.left() + (0.5 - min(t_bwd, 0.45)) * cat_step)
                                tpb = QPointF(bx_start, plot_r.bottom() - ((yb_v - vmin) / vspan) * usable_th)
                                p.setPen(QPen(QColor("#D97706"), 1.5, Qt.PenStyle.DotLine))
                                p.drawLine(tpb, tp0)
                if use_dtable:
                    # PowerPoint 16 compact Chart Data Table beneath plot area (replaces bottom X labels + legend cleanly)
                    row_h = 14.0
                    dt_top = plot_r.bottom() + 2.0
                    p.setFont(ui_font("Calibri", 8))
                    # Category header row
                    hdr_r = QRectF(plot_r.left(), dt_top, plot_r.width(), row_h)
                    p.fillRect(hdr_r, QColor("#F1F5F9"))
                    p.setBrush(Qt.BrushStyle.NoBrush)
                    p.setPen(QPen(QColor("#CBD5E1"), 0.8))
                    p.drawRect(hdr_r)
                    for ci in range(n_cats):
                        cx_cell = QRectF(plot_r.left() + ci * cat_step, dt_top, cat_step, row_h)
                        if ci > 0:
                            p.setPen(QPen(QColor("#CBD5E1"), 0.7))
                            p.drawLine(QPointF(cx_cell.left(), dt_top), QPointF(cx_cell.left(), dt_top + row_h * dtable_rows_n))
                        p.setPen(QColor("#334155"))
                        clbl = cats[ci] if ci < len(cats) else f"#{ci + 1}"
                        p.drawText(cx_cell, Qt.AlignmentFlag.AlignCenter, clbl[:9])
                    # Series rows
                    for si, ser in enumerate(series[:3]):
                        ry = dt_top + (si + 1) * row_h
                        scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                        lbl_box = QRectF(x + 6.0, ry, max(20.0, plot_r.left() - x - 8.0), row_h)
                        p.fillRect(QRectF(lbl_box.left() + 2.0, ry + 3.0, 7.0, 7.0), scol)
                        p.setPen(QColor("#334155"))
                        p.drawText(lbl_box.adjusted(12.0, 0.0, 0.0, 0.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, str(ser.get("name") or f"S{si+1}")[:9])
                        row_box = QRectF(plot_r.left(), ry, plot_r.width(), row_h)
                        p.setPen(QPen(QColor("#CBD5E1"), 0.8))
                        p.setBrush(Qt.BrushStyle.NoBrush)
                        p.drawRect(row_box)
                        svals = ser.get("values") or []
                        p.setPen(QColor("#0F172A"))
                        for ci in range(n_cats):
                            if ci < len(svals):
                                vv = float(svals[ci] or 0.0)
                                vtxt = f"{int(round(vv))}" if abs(vv - round(vv)) < 0.05 else f"{vv:.1f}"
                                p.drawText(QRectF(plot_r.left() + ci * cat_step, ry, cat_step, row_h), Qt.AlignmentFlag.AlignCenter, vtxt)
                else:
                    # Category X labels
                    p.setPen(QColor("#334155"))
                    for ci in range(n_cats):
                        clbl = cats[ci] if ci < len(cats) else f"#{ci + 1}"
                        cx_r = QRectF(plot_r.left() + ci * cat_step, plot_r.bottom() + 2.0, cat_step, 16.0)
                        p.drawText(cx_r, Qt.AlignmentFlag.AlignCenter, clbl[:10])
                    # Series legend
                    if has_leg:
                        lx = plot_r.left()
                        ly = y + h - 18.0
                        for si, ser in enumerate(series[:5]):
                            scol = QColor(str(ser.get("color") or palette[si % len(palette)]))
                            p.fillRect(QRectF(lx, ly + 2.0, 9.0, 9.0), scol)
                            p.setPen(QColor("#334155"))
                            p.drawText(QRectF(lx + 12.0, ly - 1.0, 92.0, 16.0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, str(ser.get("name") or f"S{si+1}")[:14])
                            lx += 98.0
        else:
            if has_sp_img:
                img_alpha = float(el.get("img_alpha_pct") or 0.0)
                opacity = p.opacity()
                if 0.0 < img_alpha < 100.0:
                    p.setOpacity(opacity * img_alpha / 100.0)
                _paint_shape_picture_fill(
                    p,
                    kind,
                    rect,
                    el,
                    sp_img,
                    media,
                    tile=bool(el.get("fill_image_tile", False)),
                )
                p.setOpacity(opacity)
            elif sp_pattern and kind != "line":
                _paint_shape_pattern_fill(
                    p,
                    kind,
                    rect,
                    el,
                    sp_pattern,
                    str(el.get("fill_pattern_fg") or fill or "#185ABD"),
                    str(el.get("fill_pattern_bg") or "#FFFFFF"),
                )
            if kind == "roundRect":
                cr_pct = float(el.get("corner_radius_pct", 0.0) or 0.0)
                cr_rad = (min(w, h) * max(0.0, min(50.0, cr_pct)) / 100.0) if cr_pct > 0.05 else 12.0
                ext_pt_rr = float(el.get("extrusion_pt", 0.0) or 0.0)
                cnt_pt_rr = float(el.get("contour_pt", 0.0) or 0.0)
                ext_col_rr = str(el.get("extrusion_color") or "").strip()
                cnt_col_rr = str(el.get("contour_color") or "").strip()
                if ext_pt_rr > 0.1:
                    dx3 = max(3.0, min(28.0, ext_pt_rr * 0.55))
                    dy3 = max(2.5, min(22.0, ext_pt_rr * 0.42))
                    ec_rr = QColor(ext_col_rr) if (ext_col_rr and QColor(ext_col_rr).isValid()) else QColor(fill or "#2266BB").darker(145)
                    p.save()
                    p.setPen(Qt.PenStyle.NoPen)
                    steps_3d = max(4, int(max(dx3, dy3)))
                    for s_i in range(steps_3d, 0, -1):
                        frac_3d = s_i / float(steps_3d)
                        step_col = ec_rr.darker(100 + int(25 * frac_3d))
                        p.setBrush(step_col)
                        p.drawRoundedRect(rect.translated(dx3 * frac_3d, dy3 * frac_3d), cr_rad, cr_rad)
                    p.restore()
                p.drawRoundedRect(rect, cr_rad, cr_rad)
                if cnt_pt_rr > 0.1:
                    cc_rr = QColor(cnt_col_rr) if (cnt_col_rr and QColor(cnt_col_rr).isValid()) else QColor("#1E293B")
                    p.save()
                    p.setBrush(Qt.BrushStyle.NoBrush)
                    p.setPen(QPen(cc_rr, max(1.0, min(6.0, cnt_pt_rr))))
                    p.drawRoundedRect(rect, cr_rad, cr_rad)
                    p.restore()
                if is_compound_border:
                    _draw_compound_shape_border(p, kind, rect, stroke, stroke_pt, pen_style, stroke_cmpd, stroke_cap, cr_rad, stroke_join, stroke_cdash)
            elif kind == "ellipse":
                ext_pt_el = float(el.get("extrusion_pt", 0.0) or 0.0)
                cnt_pt_el = float(el.get("contour_pt", 0.0) or 0.0)
                ext_col_el = str(el.get("extrusion_color") or "").strip()
                cnt_col_el = str(el.get("contour_color") or "").strip()
                if ext_pt_el > 0.1:
                    dx3 = max(3.0, min(28.0, ext_pt_el * 0.55))
                    dy3 = max(2.5, min(22.0, ext_pt_el * 0.42))
                    ec_el = QColor(ext_col_el) if (ext_col_el and QColor(ext_col_el).isValid()) else QColor(fill or "#2266BB").darker(145)
                    p.save()
                    p.setPen(Qt.PenStyle.NoPen)
                    steps_3d = max(4, int(max(dx3, dy3)))
                    for s_i in range(steps_3d, 0, -1):
                        frac_3d = s_i / float(steps_3d)
                        p.setBrush(ec_el.darker(100 + int(25 * frac_3d)))
                        p.drawEllipse(rect.translated(dx3 * frac_3d, dy3 * frac_3d))
                    p.restore()
                p.drawEllipse(rect)
                if cnt_pt_el > 0.1:
                    cc_el = QColor(cnt_col_el) if (cnt_col_el and QColor(cnt_col_el).isValid()) else QColor("#1E293B")
                    p.save()
                    p.setBrush(Qt.BrushStyle.NoBrush)
                    p.setPen(QPen(cc_el, max(1.0, min(6.0, cnt_pt_el))))
                    p.drawEllipse(rect)
                    p.restore()
                if is_compound_border:
                    _draw_compound_shape_border(p, kind, rect, stroke, stroke_pt, pen_style, stroke_cmpd, stroke_cap, 12.0, stroke_join, stroke_cdash)
            elif kind == "triangle":
                poly = QPolygonF([QPointF(x + w * 0.5, y), QPointF(x + w, y + h), QPointF(x, y + h)])
                p.drawPolygon(poly)
            elif kind == "diamond":
                poly = QPolygonF([QPointF(x + w * 0.5, y), QPointF(x + w, y + h * 0.5), QPointF(x + w * 0.5, y + h), QPointF(x, y + h * 0.5)])
                p.drawPolygon(poly)
            elif kind == "rightArrow":
                poly = QPolygonF([
                    QPointF(x, y + h * 0.25), QPointF(x + w * 0.65, y + h * 0.25),
                    QPointF(x + w * 0.65, y), QPointF(x + w, y + h * 0.5),
                    QPointF(x + w * 0.65, y + h), QPointF(x + w * 0.65, y + h * 0.75),
                    QPointF(x, y + h * 0.75),
                ])
                p.drawPolygon(poly)
            elif kind == "freeform" or bool(el.get("custom_path")):
                cpath_cmds = el.get("custom_path") or []
                if cpath_cmds:
                    ff_path = QPainterPath()
                    started = False
                    for cmd in cpath_cmds:
                        if not isinstance(cmd, dict):
                            continue
                        op = str(cmd.get("op") or "L").strip().upper()
                        raw_pts = cmd.get("pts") or []
                        if op == "Z":
                            ff_path.closeSubpath()
                            continue
                        if op == "C":
                            if len(raw_pts) >= 3:
                                c1x = x + max(0.0, min(1.0, float(raw_pts[0][0]))) * w
                                c1y = y + max(0.0, min(1.0, float(raw_pts[0][1]))) * h
                                c2x = x + max(0.0, min(1.0, float(raw_pts[1][0]))) * w
                                c2y = y + max(0.0, min(1.0, float(raw_pts[1][1]))) * h
                                px_c = x + max(0.0, min(1.0, float(raw_pts[2][0]))) * w
                                py_c = y + max(0.0, min(1.0, float(raw_pts[2][1]))) * h
                            else:
                                c1x = x + max(0.0, min(1.0, float(cmd.get("x1") or 0.0))) * w
                                c1y = y + max(0.0, min(1.0, float(cmd.get("y1") or 0.0))) * h
                                c2x = x + max(0.0, min(1.0, float(cmd.get("x2") or 0.0))) * w
                                c2y = y + max(0.0, min(1.0, float(cmd.get("y2") or 0.0))) * h
                                px_c = x + max(0.0, min(1.0, float(cmd.get("x") or 0.0))) * w
                                py_c = y + max(0.0, min(1.0, float(cmd.get("y") or 0.0))) * h
                            if not started:
                                ff_path.moveTo(c1x, c1y)
                                started = True
                            ff_path.cubicTo(c1x, c1y, c2x, c2y, px_c, py_c)
                        elif op == "Q" and len(raw_pts) >= 2:
                            qx = x + max(0.0, min(1.0, float(raw_pts[0][0]))) * w
                            qy = y + max(0.0, min(1.0, float(raw_pts[0][1]))) * h
                            px_c = x + max(0.0, min(1.0, float(raw_pts[1][0]))) * w
                            py_c = y + max(0.0, min(1.0, float(raw_pts[1][1]))) * h
                            if not started:
                                ff_path.moveTo(qx, qy)
                                started = True
                            ff_path.quadTo(qx, qy, px_c, py_c)
                        elif op == "A" and len(raw_pts) >= 2:
                            arx = max(1.0, abs(float(raw_pts[0][0])) * w)
                            ary = max(1.0, abs(float(raw_pts[0][1])) * h)
                            st_deg = float(raw_pts[1][0])
                            sw_deg = float(raw_pts[1][1])
                            cur_pt = ff_path.currentPosition() if started else QPointF(x + w * 0.5, y + h * 0.5)
                            if not started:
                                ff_path.moveTo(cur_pt)
                                started = True
                            st_rad = st_deg * pi / 180.0
                            acx = cur_pt.x() - arx * cos(st_rad)
                            acy = cur_pt.y() - ary * sin(st_rad)
                            ff_path.arcTo(QRectF(acx - arx, acy - ary, 2.0 * arx, 2.0 * ary), -st_deg, -sw_deg)
                        else:
                            if len(raw_pts) >= 1:
                                px_c = x + max(0.0, min(1.0, float(raw_pts[0][0]))) * w
                                py_c = y + max(0.0, min(1.0, float(raw_pts[0][1]))) * h
                            else:
                                px_c = x + max(0.0, min(1.0, float(cmd.get("x") or 0.0))) * w
                                py_c = y + max(0.0, min(1.0, float(cmd.get("y") or 0.0))) * h
                            if op == "M" or not started:
                                ff_path.moveTo(px_c, py_c)
                                started = True
                            else:
                                ff_path.lineTo(px_c, py_c)
                    p.drawPath(ff_path)
                else:
                    p.drawRect(rect)
            elif kind == "star5":
                pts = []
                cx, cy = x + w * 0.5, y + h * 0.5
                r_out, r_in = min(w, h) * 0.5, min(w, h) * 0.22
                for k in range(10):
                    ang = -pi / 2 + k * pi / 5
                    rad = r_out if k % 2 == 0 else r_in
                    pts.append(QPointF(cx + rad * cos(ang), cy + rad * sin(ang)))
                p.drawPolygon(QPolygonF(pts))
            elif kind in ("wedgeRoundRectCallout", "wedgeRectCallout", "wedgeEllipseCallout"):
                bh_body = h * 0.76
                rad_c = min(w, bh_body) * 0.16 if kind == "wedgeRoundRectCallout" else 0.0
                cp = QPainterPath()
                if kind == "wedgeEllipseCallout":
                    cp.addEllipse(QRectF(x, y, w, bh_body))
                else:
                    cp.addRoundedRect(QRectF(x, y, w, bh_body), rad_c, rad_c)
                tail = QPainterPath()
                tail.moveTo(QPointF(x + w * 0.24, y + bh_body - 2.0))
                tail.lineTo(QPointF(x + w * 0.14, y + h))
                tail.lineTo(QPointF(x + w * 0.40, y + bh_body - 2.0))
                tail.closeSubpath()
                p.drawPath(cp.united(tail))
            elif kind == "cloudCallout":
                bh_body = h * 0.80
                cp = QPainterPath()
                blobs = [
                    (0.10, 0.18, 0.36, 0.58),
                    (0.28, 0.04, 0.44, 0.68),
                    (0.54, 0.12, 0.38, 0.62),
                    (0.64, 0.34, 0.34, 0.52),
                    (0.04, 0.34, 0.34, 0.52),
                    (0.20, 0.38, 0.58, 0.54),
                ]
                for bx_f, by_f, bw_f, bh_f in blobs:
                    sub = QPainterPath()
                    sub.addEllipse(QRectF(x + w * bx_f, y + bh_body * by_f, w * bw_f, bh_body * bh_f))
                    cp = cp.united(sub)
                p.drawPath(cp)
                p.drawEllipse(QRectF(x + w * 0.22, y + bh_body + h * 0.02, min(w, h) * 0.12, min(w, h) * 0.10))
                p.drawEllipse(QRectF(x + w * 0.14, y + bh_body + h * 0.12, min(w, h) * 0.075, min(w, h) * 0.065))
            elif kind in (
                "actionButtonForwardNext",
                "actionButtonBackPrevious",
                "actionButtonHome",
                "actionButtonInformation",
                "actionButtonBeginning",
                "actionButtonEnd",
                "actionButtonReturn",
                "actionButtonSound",
            ):
                p.drawRoundedRect(rect, 6.0, 6.0)
                # Subtle 3D bevel highlight along top/left edges
                p.save()
                p.setPen(QPen(QColor(255, 255, 255, 130), 1.4))
                p.drawLine(QPointF(x + 4.0, y + 2.5), QPointF(x + w - 4.0, y + 2.5))
                p.setPen(QPen(QColor(15, 23, 42, 70), 1.4))
                p.drawLine(QPointF(x + 4.0, y + h - 2.0), QPointF(x + w - 4.0, y + h - 2.0))
                # Draw crisp vector action glyph on left or center when text is empty
                glyph_col = QColor(str(el.get("text_color") or "#FFFFFF"))
                has_txt = bool(str(el.get("text") or "").strip())
                gcx = x + (min(w * 0.24, 20.0) if has_txt else w * 0.5)
                gcy = y + h * 0.5
                gs = max(6.0, min(w * 0.18, h * 0.30, 13.0))
                p.setPen(Qt.PenStyle.NoPen)
                p.setBrush(glyph_col)
                if kind in ("actionButtonForwardNext", "actionButtonEnd"):
                    p.drawPolygon(QPolygonF([
                        QPointF(gcx - gs * 0.65, gcy - gs * 0.72),
                        QPointF(gcx + gs * 0.70, gcy),
                        QPointF(gcx - gs * 0.65, gcy + gs * 0.72),
                    ]))
                elif kind in ("actionButtonBackPrevious", "actionButtonBeginning"):
                    p.drawPolygon(QPolygonF([
                        QPointF(gcx + gs * 0.65, gcy - gs * 0.72),
                        QPointF(gcx - gs * 0.70, gcy),
                        QPointF(gcx + gs * 0.65, gcy + gs * 0.72),
                    ]))
                elif kind == "actionButtonHome":
                    p.drawPolygon(QPolygonF([
                        QPointF(gcx, gcy - gs * 0.75),
                        QPointF(gcx + gs * 0.85, gcy),
                        QPointF(gcx + gs * 0.55, gcy),
                        QPointF(gcx + gs * 0.55, gcy + gs * 0.75),
                        QPointF(gcx - gs * 0.55, gcy + gs * 0.75),
                        QPointF(gcx - gs * 0.55, gcy),
                        QPointF(gcx - gs * 0.85, gcy),
                    ]))
                else:
                    p.setPen(QPen(glyph_col, 1.5))
                    p.setBrush(Qt.BrushStyle.NoBrush)
                    p.drawEllipse(QPointF(gcx, gcy), gs * 0.72, gs * 0.72)
                    p.setFont(ui_font("Calibri", max(8, int(gs)), QFont.Weight.Bold))
                    p.drawText(QRectF(gcx - gs, gcy - gs, gs * 2, gs * 2), Qt.AlignmentFlag.AlignCenter, "i")
                p.restore()
            elif kind in ("connector_elbow", "bentConnector3", "connector_curved", "curvedConnector3", "connector_straight", "straightConnector1"):
                lcol = QColor(stroke or "#185ABD")
                lw = max(1.8, stroke_pt)
                p.setBrush(Qt.BrushStyle.NoBrush)
                p.setPen(_make_stroke_pen(lcol.name(), lw, pen_style, stroke_cap or "rnd", stroke_join or "round", stroke_cdash))
                p0 = QPointF(x, y)
                p1 = QPointF(x + w, y + h)
                path_cx = QPainterPath(p0)
                if kind in ("connector_elbow", "bentConnector3"):
                    mx = x + w * 0.5
                    path_cx.lineTo(QPointF(mx, y))
                    path_cx.lineTo(QPointF(mx, y + h))
                    path_cx.lineTo(p1)
                    end_ang = 0.0
                    start_ang = pi
                elif kind in ("connector_curved", "curvedConnector3"):
                    path_cx.cubicTo(QPointF(x + w * 0.58, y), QPointF(x + w * 0.42, y + h), p1)
                    end_ang = 0.0
                    start_ang = pi
                else:
                    path_cx.lineTo(p1)
                    from math import atan2 as _atan2
                    end_ang = _atan2(h, w if abs(w) > 1e-3 else 1.0)
                    start_ang = end_ang + pi
                p.drawPath(path_cx)
                has_sa = bool(el.get("start_arrow", False)) or bool(str(el.get("start_arrow_type") or "").strip())
                has_ea = bool(el.get("end_arrow", False)) or bool(str(el.get("end_arrow_type") or "").strip())
                asz = max(8.5, min(15.0, lw * 3.8 + 4.0))
                awid = asz * 0.56

                def _draw_rot_arrow(tip: QPointF, ang: float) -> None:
                    ca, sa = cos(ang), sin(ang)
                    bx = tip.x() - ca * asz
                    by = tip.y() - sa * asz
                    px_n, py_n = -sa * awid, ca * awid
                    p.setPen(Qt.PenStyle.NoPen)
                    p.setBrush(lcol)
                    p.drawPolygon(QPolygonF([tip, QPointF(bx + px_n, by + py_n), QPointF(bx - px_n, by - py_n)]))

                if has_sa:
                    _draw_rot_arrow(p0, start_ang)
                if has_ea:
                    _draw_rot_arrow(p1, end_ang)
                if str(el.get("start_conn_id") or "").strip():
                    p.setPen(QPen(QColor("#FFFFFF"), 1.0))
                    p.setBrush(QColor("#10B981"))
                    p.drawEllipse(p0, 3.6, 3.6)
                if str(el.get("end_conn_id") or "").strip():
                    p.setPen(QPen(QColor("#FFFFFF"), 1.0))
                    p.setBrush(QColor("#10B981"))
                    p.drawEllipse(p1, 3.6, 3.6)
            elif kind == "line":
                lcol = QColor(stroke or "#C43E1C")
                lw = max(0.25, stroke_pt)
                # Along the diagonal of the box, drawn as a level line in a turned painter
                l_dx, l_dy = float(el.get("w_pt", 100.0)), float(el.get("h_pt", 0.0))
                p.save()
                p.translate(x, y)
                p.rotate(math.degrees(math.atan2(l_dy, l_dx)))
                l_len, ly = math.hypot(l_dx, l_dy), 0.0
                s_type = str(el.get("start_arrow_type") or "").strip()
                e_type = str(el.get("end_arrow_type") or "").strip()
                has_start_arrow = bool(el.get("start_arrow", False)) or bool(s_type)
                has_end_arrow = bool(el.get("end_arrow", False)) or bool(e_type)
                s_type = s_type or "triangle"
                e_type = e_type or "triangle"
                _sz_mul = {"sm": 0.72, "med": 1.0, "lg": 1.42}
                base_asz = max(8.0, min(18.0, lw * 3.6 + 5.0))
                s_len = base_asz * _sz_mul.get(str(el.get("start_arrow_len") or "med").strip(), 1.0)
                s_wid = base_asz * 0.58 * _sz_mul.get(str(el.get("start_arrow_w") or "med").strip(), 1.0)
                e_len = base_asz * _sz_mul.get(str(el.get("end_arrow_len") or "med").strip(), 1.0)
                e_wid = base_asz * 0.58 * _sz_mul.get(str(el.get("end_arrow_w") or "med").strip(), 1.0)
                start_x = s_len * 0.78 if has_start_arrow and l_len > s_len + 12.0 else 0.0
                end_x = l_len - (e_len * 0.78 if has_end_arrow and l_len > e_len + 12.0 else 0.0)
                if is_compound_border:
                    if stroke_cmpd == "dbl":
                        ln_specs = ((-0.32 * lw, 0.36 * lw), (0.32 * lw, 0.36 * lw))
                    elif stroke_cmpd == "thickThin":
                        ln_specs = ((-0.26 * lw, 0.50 * lw), (0.34 * lw, 0.24 * lw))
                    elif stroke_cmpd == "thinThick":
                        ln_specs = ((-0.34 * lw, 0.24 * lw), (0.26 * lw, 0.50 * lw))
                    else:
                        ln_specs = ((-0.38 * lw, 0.22 * lw), (0.0, 0.22 * lw), (0.38 * lw, 0.22 * lw))
                    for dy_c, sw_c in ln_specs:
                        p.setPen(_make_stroke_pen(lcol.name(), max(0.8, sw_c), pen_style, stroke_cap, stroke_join, stroke_cdash))
                        p.drawLine(QPointF(start_x, ly + dy_c), QPointF(end_x, ly + dy_c))
                else:
                    p.setPen(_make_stroke_pen(lcol.name(), lw, pen_style, stroke_cap, stroke_join, stroke_cdash))
                    p.drawLine(QPointF(start_x, ly), QPointF(end_x, ly))
                if has_start_arrow or has_end_arrow:
                    def _draw_arrowhead(tip_x: float, direction: float, atype: str, alen: float, awid: float) -> None:
                        # direction = +1 for start (points left, extends right), -1 for end (points right, extends left)
                        if atype == "diamond":
                            p.setPen(Qt.PenStyle.NoPen)
                            p.setBrush(lcol)
                            p.drawPolygon(QPolygonF([
                                QPointF(tip_x, ly),
                                QPointF(tip_x + direction * alen * 0.5, ly - awid),
                                QPointF(tip_x + direction * alen, ly),
                                QPointF(tip_x + direction * alen * 0.5, ly + awid),
                            ]))
                        elif atype == "oval":
                            p.setPen(Qt.PenStyle.NoPen)
                            p.setBrush(lcol)
                            cx_o = tip_x + direction * alen * 0.5
                            p.drawEllipse(QPointF(cx_o, ly), alen * 0.5, awid * 0.9)
                        elif atype == "stealth":
                            p.setPen(Qt.PenStyle.NoPen)
                            p.setBrush(lcol)
                            p.drawPolygon(QPolygonF([
                                QPointF(tip_x, ly),
                                QPointF(tip_x + direction * alen, ly - awid),
                                QPointF(tip_x + direction * alen * 0.68, ly),
                                QPointF(tip_x + direction * alen, ly + awid),
                            ]))
                        elif atype == "arrow":
                            p.setPen(QPen(lcol, max(1.6, lw * 0.9), Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
                            p.setBrush(Qt.BrushStyle.NoBrush)
                            p.drawPolyline(QPolygonF([
                                QPointF(tip_x + direction * alen, ly - awid),
                                QPointF(tip_x, ly),
                                QPointF(tip_x + direction * alen, ly + awid),
                            ]))
                        else:
                            p.setPen(Qt.PenStyle.NoPen)
                            p.setBrush(lcol)
                            p.drawPolygon(QPolygonF([
                                QPointF(tip_x, ly),
                                QPointF(tip_x + direction * alen, ly - awid),
                                QPointF(tip_x + direction * alen, ly + awid),
                            ]))
                    if has_start_arrow:
                        _draw_arrowhead(0.0, 1.0, s_type, s_len, s_wid)
                    if has_end_arrow:
                        _draw_arrowhead(l_len, -1.0, e_type, e_len, e_wid)
                p.restore()
            elif fill or stroke or sp_pattern or has_sp_img:
                ext_pt = float(el.get("extrusion_pt", 0.0) or 0.0)
                cnt_pt = float(el.get("contour_pt", 0.0) or 0.0)
                ext_col_s = str(el.get("extrusion_color") or "").strip()
                cnt_col_s = str(el.get("contour_color") or "").strip()
                mat_p = str(el.get("material_preset") or "").strip().lower()
                if ext_pt > 0.1:
                    dx3 = max(3.0, min(28.0, ext_pt * 0.55))
                    dy3 = max(2.5, min(22.0, ext_pt * 0.42))
                    if ext_col_s and QColor(ext_col_s).isValid():
                        side_c = QColor(ext_col_s)
                        bot_c = side_c.darker(130)
                    else:
                        base_c = QColor(fill or "#2266BB")
                        side_c = base_c.darker(150 if "metal" in mat_p else (130 if "matte" in mat_p else 140))
                        bot_c = base_c.darker(180 if "metal" in mat_p else 160)
                    p.save()
                    p.setPen(QPen(side_c.darker(120), max(0.8, cnt_pt * 0.6)) if cnt_pt > 0.1 else Qt.PenStyle.NoPen)
                    p.setBrush(side_c)
                    p.drawPolygon(QPolygonF([
                        rect.topRight(),
                        QPointF(rect.right() + dx3, rect.top() + dy3),
                        QPointF(rect.right() + dx3, rect.bottom() + dy3),
                        rect.bottomRight(),
                    ]))
                    p.setBrush(bot_c)
                    p.drawPolygon(QPolygonF([
                        rect.bottomLeft(),
                        rect.bottomRight(),
                        QPointF(rect.right() + dx3, rect.bottom() + dy3),
                        QPointF(rect.left() + dx3, rect.bottom() + dy3),
                    ]))
                    p.restore()
                else:
                    cam_lat_bg = float(el.get("camera_rot_lat_deg", 0.0) or 0.0)
                    cam_lon_bg = float(el.get("camera_rot_lon_deg", 0.0) or 0.0)
                    cam_rev_bg = float(el.get("camera_rot_rev_deg", 0.0) or 0.0)
                    if abs(cam_lat_bg) > 0.01 or abs(cam_lon_bg) > 0.01 or abs(cam_rev_bg) > 0.01:
                        dx_c = max(-8.0, min(8.0, math.sin(math.radians(cam_lat_bg)) * 7.0))
                        dy_c = max(-8.0, min(8.0, math.sin(math.radians(cam_lon_bg)) * 7.0))
                        if abs(dx_c) < 1.5:
                            dx_c = 4.5
                        if abs(dy_c) < 1.5:
                            dy_c = 4.0
                        p.save()
                        p.setPen(Qt.PenStyle.NoPen)
                        p.setBrush(QColor(15, 23, 42, 65))
                        p.drawRect(rect.translated(dx_c, dy_c))
                        p.restore()
                p.drawRect(rect)
                if cnt_pt > 0.1:
                    p.save()
                    p.setBrush(Qt.BrushStyle.NoBrush)
                    cnt_c = QColor(cnt_col_s) if (cnt_col_s and QColor(cnt_col_s).isValid()) else QColor("#0F172A" if "dkedge" in mat_p else "#1E293B")
                    p.setPen(QPen(cnt_c, max(1.0, min(6.0, cnt_pt))))
                    p.drawRect(rect)
                    p.restore()
                if "metal" in mat_p or "plastic" in mat_p:
                    p.save()
                    sheen = QLinearGradient(rect.topLeft(), rect.bottomRight())
                    sheen.setColorAt(0.0, QColor(255, 255, 255, 85 if "metal" in mat_p else 55))
                    sheen.setColorAt(0.45, QColor(255, 255, 255, 0))
                    sheen.setColorAt(1.0, QColor(0, 0, 0, 45 if "metal" in mat_p else 25))
                    p.setPen(Qt.PenStyle.NoPen)
                    p.setBrush(sheen)
                    p.drawRect(rect)
                    p.restore()
                if is_compound_border:
                    _draw_compound_shape_border(p, "rect", rect, stroke, stroke_pt, pen_style, stroke_cmpd, stroke_cap, 12.0, stroke_join, stroke_cdash)

            if bool(el.get("inner_shadow", False)) and kind != "line" and (fill or sp_pattern or stroke):
                _paint_shape_inner_shadow(p, kind, rect, el)

            bevel_p = str(el.get("bevel_preset") or "").strip()
            if bevel_p and kind in ("rect", "roundRect", "ellipse", "textbox"):
                bw = max(1.8, min(10.0, float(el.get("bevel_width_pt", 6.0) or 6.0) * 0.6))
                inset = max(1.5, bw * 0.5)
                inner_r = rect.adjusted(inset, inset, -inset, -inset)
                if inner_r.width() > 6.0 and inner_r.height() > 6.0:
                    p.save()
                    p.setBrush(Qt.BrushStyle.NoBrush)
                    if kind == "ellipse":
                        p.setPen(QPen(QColor(255, 255, 255, 130), max(1.4, bw * 0.45)))
                        p.drawArc(inner_r, 45 * 16, 180 * 16)
                        p.setPen(QPen(QColor(15, 23, 42, 95), max(1.4, bw * 0.45)))
                        p.drawArc(inner_r, 225 * 16, 180 * 16)
                    else:
                        if kind == "roundRect":
                            cr_pct_b = float(el.get("corner_radius_pct", 0.0) or 0.0)
                            cr_b = (min(w, h) * max(0.0, min(50.0, cr_pct_b)) / 100.0) if cr_pct_b > 0.05 else 12.0
                            clip_p = QPainterPath()
                            clip_p.addRoundedRect(rect.adjusted(0.8, 0.8, -0.8, -0.8), max(1.0, cr_b - 0.8), max(1.0, cr_b - 0.8))
                            p.setClipPath(clip_p)
                            p.setPen(QPen(QColor(255, 255, 255, 140), max(1.4, bw * 0.45)))
                            p.drawRoundedRect(inner_r, max(1.0, cr_b - inset), max(1.0, cr_b - inset))
                            p.setPen(QPen(QColor(15, 23, 42, 85), max(1.2, bw * 0.4)))
                            p.drawRoundedRect(inner_r.translated(0.8, 0.8), max(1.0, cr_b - inset), max(1.0, cr_b - inset))
                        else:
                            p.setPen(QPen(QColor(255, 255, 255, 135), max(1.4, bw * 0.45)))
                            p.drawLine(inner_r.bottomLeft(), inner_r.topLeft())
                            p.drawLine(inner_r.topLeft(), inner_r.topRight())
                            p.setPen(QPen(QColor(15, 23, 42, 95), max(1.4, bw * 0.45)))
                            p.drawLine(inner_r.topRight(), inner_r.bottomRight())
                            p.drawLine(inner_r.bottomRight(), inner_r.bottomLeft())
                    p.restore()

            cam_lat = float(el.get("camera_rot_lat_deg", 0.0) or 0.0)
            cam_lon = float(el.get("camera_rot_lon_deg", 0.0) or 0.0)
            cam_rev = float(el.get("camera_rot_rev_deg", 0.0) or 0.0)
            light_rig = str(el.get("light_rig") or "").strip()
            light_dir = str(el.get("light_dir") or "t").strip().lower()
            has_cam_tilt = abs(cam_lat) > 0.01 or abs(cam_lon) > 0.01 or abs(cam_rev) > 0.01
            if (has_cam_tilt or light_rig) and kind in ("rect", "roundRect", "ellipse", "textbox"):
                p.save()
                dir_pts = {
                    "tl": (rect.topLeft(), rect.bottomRight()),
                    "t": (QPointF(rect.center().x(), rect.top()), QPointF(rect.center().x(), rect.bottom())),
                    "tr": (rect.topRight(), rect.bottomLeft()),
                    "l": (QPointF(rect.left(), rect.center().y()), QPointF(rect.right(), rect.center().y())),
                    "r": (QPointF(rect.right(), rect.center().y()), QPointF(rect.left(), rect.center().y())),
                    "bl": (rect.bottomLeft(), rect.topRight()),
                    "b": (QPointF(rect.center().x(), rect.bottom()), QPointF(rect.center().x(), rect.top())),
                    "br": (rect.bottomRight(), rect.topLeft()),
                }
                g_start, g_end = dir_pts.get(light_dir, dir_pts["t"])
                lit_grad = QLinearGradient(g_start, g_end)
                lit_grad.setColorAt(0.0, QColor(255, 255, 255, 72))
                lit_grad.setColorAt(0.5, QColor(255, 255, 255, 0))
                lit_grad.setColorAt(1.0, QColor(15, 23, 42, 62))
                p.setPen(Qt.PenStyle.NoPen)
                p.setBrush(lit_grad)
                if kind == "ellipse":
                    p.drawEllipse(rect)
                else:
                    p.drawRect(rect)
                p.restore()

            bevel_b_p = str(el.get("bevel_bottom_preset") or "").strip()
            if bevel_b_p and kind in ("rect", "roundRect", "ellipse", "textbox"):
                bbw = max(1.6, min(9.0, float(el.get("bevel_bottom_width_pt", 5.0) or 5.0) * 0.55))
                outer_r = rect.adjusted(-bbw * 0.45, -bbw * 0.45, bbw * 0.45, bbw * 0.45)
                p.save()
                p.setBrush(Qt.BrushStyle.NoBrush)
                p.setPen(QPen(QColor(15, 23, 42, 115), max(1.4, bbw * 0.5)))
                if kind == "ellipse":
                    p.drawArc(outer_r, 210 * 16, 150 * 16)
                else:
                    p.drawLine(outer_r.bottomLeft(), outer_r.bottomRight())
                    p.drawLine(outer_r.topRight(), outer_r.bottomRight())
                p.restore()

        if (flip_h or flip_v) and kind not in ("table", "chart"):
            p.restore()

        if kind not in ("image", "table"):
            txt = str(el.get("text") or "")
            if txt:
                base_font_pt = float(el.get("font_size_pt", 20.0) or 20.0)
                af_scale_pct = float(el.get("autofit_font_scale_pct", 0.0) or 0.0)
                if 10.0 <= af_scale_pct <= 100.0 and af_scale_pct < 99.9:
                    base_font_pt = max(6.0, base_font_pt * (af_scale_pct / 100.0))
                t_baseline_pct = max(-100, min(100, int(el.get("text_baseline_pct") or 0)))
                eff_font_pt = max(6.0, base_font_pt * 0.68) if t_baseline_pct != 0 else base_font_pt
                font = _slide_font(p, str(el.get("font_family") or "Calibri"), eff_font_pt)
                if float(el.get("kern_pt", 0.0) or 0.0) > 0.05:
                    font.setKerning(True)
                font.setBold(bool(el.get("bold", False)))
                font.setItalic(bool(el.get("italic", False)))
                u_style = str(el.get("underline_style") or "").strip()
                is_custom_u = bool(u_style and u_style != "sng")
                is_dbl_strike = bool(el.get("double_strike", False))
                font.setUnderline(bool(el.get("underline", False)) and not is_custom_u)
                font.setStrikeOut(bool(el.get("strike", False)) and not is_dbl_strike)
                if bool(el.get("all_caps", False)):
                    font.setCapitalization(QFont.Capitalization.AllUppercase)
                elif bool(el.get("small_caps", False)):
                    font.setCapitalization(QFont.Capitalization.SmallCaps)
                char_sp = float(el.get("char_spacing_pt", 0.0) or 0.0)
                if abs(char_sp) > 0.02:
                    font.setLetterSpacing(QFont.SpacingType.AbsoluteSpacing, max(-20.0, min(100.0, char_sp)))
                p.setFont(font)
                t_highlight = str(el.get("text_highlight") or "").strip()
                t_no_wrap = bool(el.get("text_no_wrap", False))
                wrap_flag = Qt.TextFlag.TextSingleLine if t_no_wrap else Qt.TextFlag.TextWordWrap
                list_kind = str(el.get("list_kind") or "").strip().lower()
                bu_start_at = max(1, int(el.get("bullet_start_at") or 1))
                bu_num_type = str(el.get("bullet_num_type") or "").strip()
                bu_custom_char = str(el.get("bullet_char") or "").strip()
                bu_img_name = str(el.get("bullet_image_name") or "").strip()
                bu_pixmap: QPixmap | None = None
                if bu_img_name:
                    _bu_b64 = media.get(bu_img_name, "")
                    if _bu_b64:
                        try:
                            _bu_pm = QPixmap()
                            if _bu_pm.loadFromData(base64.b64decode(_bu_b64)) and not _bu_pm.isNull():
                                bu_pixmap = _bu_pm
                        except Exception:
                            bu_pixmap = None
                t_outline_hex = str(el.get("text_outline_color") or "").strip()
                t_outline_pt = float(el.get("text_outline_pt", 0.0) or 0.0)
                t_glow_hex = str(el.get("text_glow_color") or "").strip()
                t_glow_rad = float(el.get("text_glow_radius_pt", 0.0) or 0.0)
                p_lvl = max(0, min(8, int(el.get("para_indent_level") or 0)))
                p_mar_l = max(0.0, float(el.get("para_left_indent_pt", 0.0) or 0.0)) or p_lvl * 18.0
                rich = rich_text(el) if txt.strip() else None
                p_mar_r = 0.0 if rich else max(0.0, float(el.get("para_right_indent_pt", 0.0) or 0.0))
                p_first_ind = float(el.get("para_first_line_indent_pt", 0.0) or 0.0)
                t_upright = bool(el.get("text_upright", False))
                out_col = QColor(t_outline_hex if t_outline_hex.startswith("#") else f"#{t_outline_hex}") if t_outline_hex else QColor()
                glow_col = QColor(t_glow_hex if t_glow_hex.startswith("#") else f"#{t_glow_hex}") if (t_glow_hex and t_glow_rad > 0.05) else QColor()
                has_t_outline = out_col.isValid()
                has_t_glow = glow_col.isValid() and t_glow_rad > 0.05
                display_txt = txt
                if list_kind == "numbered":
                    out_lines: list[str] = []
                    seq_n = bu_start_at
                    for ln in txt.split("\n"):
                        if ln.strip():
                            clean_ln = ln[2:] if ln.startswith("• ") else ln
                            prefix = _format_auto_num_prefix(seq_n, bu_num_type)
                            out_lines.append(f"{prefix} {clean_ln}")
                            seq_n += 1
                        else:
                            out_lines.append("")
                    display_txt = "\n".join(out_lines)
                elif (list_kind == "bullet" or bu_custom_char) and not bu_img_name:
                    glyph = plain_sign(bu_custom_char, str(el.get("bullet_font") or "")) or "•"
                    out_b: list[str] = []
                    for ln in txt.split("\n"):
                        if not ln.strip():
                            out_b.append("")
                        elif ln.startswith(f"{glyph} "):
                            out_b.append(ln)
                        elif ln.startswith("• "):
                            out_b.append(f"{glyph} {ln[2:]}")
                        else:
                            out_b.append(f"{glyph} {ln}")
                    display_txt = "\n".join(out_b)
                tcol = QColor(str(el.get("text_color") or "#1F1F1F"))
                t_op = max(0.05, min(1.0, float(el.get("text_opacity", 1.0) or 1.0)))
                if abs(t_op - 1.0) > 0.005:
                    tcol.setAlphaF(t_op)
                p.setPen(tcol)
                al_str = str(el.get("align") or "left")
                is_rtl = bool(el.get("rtl", False))
                if bool(el.get("text_anchor_ctr", False)) and al_str in ("", "left"):
                    al = Qt.AlignmentFlag.AlignHCenter
                elif is_rtl and al_str in ("", "left"):
                    al = Qt.AlignmentFlag.AlignRight
                else:
                    al = Qt.AlignmentFlag.AlignHCenter if al_str == "center" else (Qt.AlignmentFlag.AlignRight if al_str == "right" else Qt.AlignmentFlag.AlignLeft)
                if is_rtl and not display_txt.startswith("\u200f"):
                    display_txt = "\u200f" + display_txt
                va_str = str(el.get("vertical_align") or "").strip().lower()
                if not va_str:
                    va_str = "top" if kind == "textbox" else "middle"
                val = (
                    Qt.AlignmentFlag.AlignVCenter
                    if va_str == "middle"
                    else (Qt.AlignmentFlag.AlignBottom if va_str == "bottom" else Qt.AlignmentFlag.AlignTop)
                )
                ml = float(el.get("margin_left_pt", 0.0) or 0.0)
                mr = float(el.get("margin_right_pt", 0.0) or 0.0)
                mt = float(el.get("margin_top_pt", 0.0) or 0.0)
                mb = float(el.get("margin_bottom_pt", 0.0) or 0.0)
                extra_inset = (stroke_pt * 0.65) if is_compound_border else 0.0
                pad_l = (ml if ml > 0.05 else 8.0) + extra_inset
                pad_r = (mr if mr > 0.05 else 8.0) + extra_inset + p_mar_r
                pad_t = (mt if mt > 0.05 else 6.0) + extra_inset
                pad_b = (mb if mb > 0.05 else 6.0) + extra_inset
                if rich:
                    pad_l, pad_t, pad_r, pad_b = (margin + extra_inset for margin in rich["margins"])
                text_rect = rect.adjusted(pad_l, pad_t, -pad_r, -pad_b)
                if kind == "cloudCallout":
                    text_rect = QRectF(x + w * 0.14, y + h * 0.12, max(12.0, w * 0.72), max(12.0, h * 0.56))
                elif kind in ("wedgeRoundRectCallout", "wedgeRectCallout", "wedgeEllipseCallout"):
                    text_rect = QRectF(x + pad_l, y + pad_t, max(12.0, w - pad_l - pad_r), max(12.0, h * 0.76 - pad_t - pad_b))
                elif kind.startswith("actionButton"):
                    text_rect = rect.adjusted(max(pad_l, 26.0), pad_t, -pad_r, -pad_b)
                if text_rect.width() < 8.0 or text_rect.height() < 8.0:
                    text_rect = rect.adjusted(2, 2, -2, -2)
                line_sp = float(el.get("line_spacing", 1.0) or 1.0)
                spc_bef = max(0.0, min(72.0, float(el.get("space_before_pt", 0.0) or 0.0)))
                spc_aft = max(0.0, min(72.0, float(el.get("space_after_pt", 0.0) or 0.0)))
                t_shadow = bool(el.get("text_shadow", False))
                t_cols = max(1, min(3, int(el.get("text_columns", 1) or 1)))
                t_autofit = str(el.get("text_autofit") or "").strip().lower()
                t_vert = str(el.get("text_vertical") or "").strip()
                t_warp = str(el.get("text_warp") or "").strip()
                bu_col_s = str(el.get("bullet_color") or "").strip()
                bu_sz_pct = max(0, min(400, int(el.get("bullet_size_pct") or 0)))
                bu_sz_pt = max(0.0, min(400.0, float(el.get("bullet_size_pt") or 0.0)))
                pt_unit = font.pointSizeF() / eff_font_pt
                line_share = 1.0 - max(0.0, min(90.0, float(el.get("autofit_ln_spc_reduction_pct", 0.0) or 0.0))) / 100.0
                paragraphs = txt.replace("\t", "    ").split("\n")
                bullets: list[str] = [""] * len(paragraphs)
                is_list = bool(list_kind in ("bullet", "numbered") or bu_custom_char or bu_img_name)
                if is_list:
                    # Lists that say nothing about it hang by a quarter of an inch, as in the file
                    p_mar_l = p_mar_l or 18.0
                    p_first_ind = p_first_ind or -18.0
                    seq_n = bu_start_at
                    for bi, ln in enumerate(paragraphs):
                        if not ln.strip():
                            continue
                        paragraphs[bi] = ln[2:] if ln.startswith("• ") else ln
                        if list_kind == "numbered":
                            bullets[bi] = _format_auto_num_prefix(seq_n, bu_num_type)
                            seq_n += 1
                        else:
                            bullets[bi] = str(el.get("bullet_char") or "•")

                def one_format(share: float) -> tuple[list[Paragraph], list[tuple[str, QFont, QColor]]]:
                    """All paragraphs in the format of the element, with their bullets."""
                    t_font = QFont(font)
                    t_font.setPointSizeF(max(0.01, eff_font_pt * share * pt_unit))
                    size = bu_sz_pct / 100.0 if bu_sz_pct else 1.0
                    if bu_sz_pt > 0.5:
                        size = bu_sz_pt / eff_font_pt
                    b_font = QFont(t_font)
                    b_font.setPointSizeF(max(0.01, t_font.pointSizeF() * size))
                    shown = list(bullets)
                    if list_kind != "numbered" and not bu_img_name:
                        sign, b_font = bullet_sign(next(filter(None, shown), ""), str(el.get("bullet_font") or ""), b_font)
                        shown = [sign if b else "" for b in shown]
                    b_col = QColor(bu_col_s if bu_col_s.startswith("#") else f"#{bu_col_s}") if bu_col_s else tcol
                    run = Run("", t_font, eff_font_pt * share, None, hl_col, u_style if is_custom_u else "", is_dbl_strike)
                    side = QFontMetricsF(b_font).ascent()
                    out = [
                        Paragraph(
                            [run._replace(text=ln)],
                            p_mar_l,
                            p_first_ind,
                            sign=0.0 if not b else side if bu_img_name else sign_width(b, b_font),
                            spacing=max(0.3, min(4.0, line_sp * line_share)),
                            before=spc_bef,
                            after=spc_aft,
                            align=al_str,
                            rtl=is_rtl,
                        )
                        for ln, b in zip(paragraphs, shown, strict=True)
                    ]
                    return out, [(b, b_font, b_col if b_col.isValid() else tcol) for b in shown]

                def own_formats(share: float) -> tuple[list[Paragraph], list[tuple[str, QFont, QColor]]]:
                    """Each paragraph and run in the format that it has in the file, with the bullets."""
                    out: list[Paragraph] = []
                    signs: list[tuple[str, QFont, QColor]] = []
                    paras = rich["paragraphs"] if rich else []
                    for para, number in zip(paras, list_numbers(paras), strict=True):
                        runs = [_rich_run(p, r, el, theme_fonts, share) for r in para["runs"]]
                        head = next((r for r in runs if r.text.strip()), runs[0])
                        head_pt = para["runs"][runs.index(head)]["size"] * share
                        b_font = _slide_font(p, head.font.family(), head_pt * para["bullet_size"])
                        if para["bullet_size_pt"]:
                            b_font = _slide_font(p, head.font.family(), para["bullet_size_pt"] * share)
                        b_font.setBold(head.font.bold())
                        b_font.setItalic(head.font.italic())
                        sign = ""
                        if number:
                            sign = _format_auto_num_prefix(number, para["number"])
                            if para["bullet_font"] and not para["bullet_font"].startswith("+"):
                                b_font.setFamily(para["bullet_font"])
                        elif para["bullet"] and head.text.strip():
                            sign, b_font = bullet_sign(para["bullet"], para["bullet_font"], b_font)
                        line_pt = max(0.1, head_pt * 1.2)
                        out.append(
                            Paragraph(
                                runs,
                                para["left"],
                                para["first"],
                                para["right"],
                                sign_width(sign, b_font),
                                max(0.1, min(10.0, para["line_pt"] / line_pt if para["line_pt"] else para["line"] * line_share)),
                                para["before_pt"] or para["before"] * line_pt,
                                para["after_pt"] or para["after"] * line_pt,
                                para["align"] or "left",
                                para["rtl"],
                            )
                        )
                        signs.append((sign, b_font, QColor(para["bullet_color"]) if para["bullet_color"] else head.color or tcol))
                    return out, signs

                hl_col = QColor(t_highlight if t_highlight.startswith("#") else f"#{t_highlight}") if t_highlight else QColor()
                compose = own_formats if rich else one_format
                full_pt = base_font_pt if rich else eff_font_pt
                share = 1.0
                if rich and 10.0 <= af_scale_pct < 99.9:
                    share = af_scale_pct / 100.0
                # Text as in the file has the size that PowerPoint found for it
                if t_autofit == "shrink" and (rich is None or rich["edited"]):
                    cur_pt = full_pt
                    whole = share
                    fit_w = text_rect.height() if t_vert in ("vert", "vert270") else text_rect.width()
                    fit_h = text_rect.width() if t_vert in ("vert", "vert270") else text_rect.height()
                    while cur_pt > 7.5:
                        share = whole * cur_pt / full_pt
                        if wrap_paragraphs(compose(share)[0], max(12.0, fit_w), wrap=not t_no_wrap)[1] <= max(12.0, fit_h):
                            break
                        cur_pt = max(7.5, cur_pt - 1.0)
                    font.setPointSizeF(max(0.01, eff_font_pt * cur_pt / full_pt * pt_unit))
                    p.setFont(font)
                if t_warp and t_warp != "textNoShape":
                    p.save()
                    p.setClipRect(text_rect)
                    fm = QFontMetricsF(font)
                    flat_txt = " ".join(display_txt.splitlines())
                    advs = [max(2.0, fm.horizontalAdvance(ch)) for ch in flat_txt]
                    tot_w = max(1.0, sum(advs))
                    scale_x = min(1.0, (text_rect.width() * 0.92) / tot_w)
                    start_x = text_rect.center().x() - (tot_w * scale_x) * 0.5
                    base_y = text_rect.center().y() + fm.ascent() * 0.35
                    amp = max(6.0, min(text_rect.height() * 0.28, 28.0))
                    wl = t_warp.lower()
                    cur_x = 0.0
                    for idx_c, ch in enumerate(flat_txt):
                        cw_c = advs[idx_c] * scale_x
                        cx_c = start_x + cur_x + cw_c * 0.5
                        t_norm = (cur_x + cw_c * 0.5) / max(1.0, tot_w * scale_x)
                        u = (t_norm - 0.5) * 2.0  # -1..+1
                        dy_c = 0.0
                        rot_c = 0.0
                        sy_c = 1.0
                        if "archdown" in wl:
                            dy_c = amp * (1.0 - u * u) - amp * 0.45
                            rot_c = -u * 18.0
                        elif "arch" in wl or "circle" in wl:
                            dy_c = -amp * (1.0 - u * u) + amp * 0.45
                            rot_c = u * 18.0
                        elif "wave" in wl:
                            dy_c = amp * 0.65 * sin(t_norm * 2.0 * pi)
                            rot_c = 12.0 * cos(t_norm * 2.0 * pi)
                        elif "inflate" in wl:
                            sy_c = 1.0 + 0.32 * (1.0 - u * u)
                        elif "deflate" in wl:
                            sy_c = 1.0 - 0.24 * (1.0 - u * u)
                        elif "slant" in wl:
                            dy_c = (-u if "up" in wl else u) * amp * 0.55
                            rot_c = -10.0 if "up" in wl else 10.0
                        p.save()
                        p.translate(cx_c, base_y + dy_c)
                        if abs(rot_c) > 0.1:
                            p.rotate(rot_c)
                        if abs(scale_x - 1.0) > 0.01 or abs(sy_c - 1.0) > 0.01:
                            p.scale(scale_x, sy_c)
                        if t_shadow:
                            p.setPen(QColor(0, 0, 0, 115))
                            p.drawText(QPointF(-advs[idx_c] * 0.5 + 1.5, 1.5), ch)
                            p.setPen(tcol)
                        p.drawText(QPointF(-advs[idx_c] * 0.5, 0.0), ch)
                        p.restore()
                        cur_x += cw_c
                    p.restore()
                elif t_vert in ("vert", "vert270"):
                    p.save()
                    p.setClipRect(text_rect)
                    p.translate(text_rect.center())
                    p.rotate(90.0 if t_vert == "vert" else -90.0)
                    rot_r = QRectF(-text_rect.height() * 0.5, -text_rect.width() * 0.5, text_rect.height(), text_rect.width())
                    if t_shadow:
                        p.setPen(QColor(0, 0, 0, 115))
                        p.drawText(rot_r.translated(1.4, 1.4), int(al | val | Qt.TextFlag.TextWordWrap), display_txt)
                        p.setPen(tcol)
                    p.drawText(rot_r, int(al | val | Qt.TextFlag.TextWordWrap), display_txt)
                    p.restore()
                elif t_cols > 1:
                    raw_lines = display_txt.split("\n")
                    if len(raw_lines) < t_cols:
                        words = display_txt.split()
                        per = max(1, (len(words) + t_cols - 1) // t_cols)
                        col_chunks = [" ".join(words[ci * per : (ci + 1) * per]) for ci in range(t_cols)]
                    else:
                        per = max(1, (len(raw_lines) + t_cols - 1) // t_cols)
                        col_chunks = ["\n".join(raw_lines[ci * per : (ci + 1) * per]) for ci in range(t_cols)]
                    gap = 12.0
                    cw_col = max(12.0, (text_rect.width() - gap * (t_cols - 1)) / t_cols)
                    p.save()
                    p.setClipRect(text_rect)
                    for ci, chunk in enumerate(col_chunks):
                        if not chunk.strip():
                            continue
                        crect = QRectF(text_rect.left() + ci * (cw_col + gap), text_rect.top(), cw_col, text_rect.height())
                        if t_shadow:
                            p.setPen(QColor(0, 0, 0, 115))
                            p.drawText(crect.translated(1.6, 1.8), int(al | val | Qt.TextFlag.TextWordWrap), chunk)
                            p.setPen(tcol)
                        p.drawText(crect, int(al | val | Qt.TextFlag.TextWordWrap), chunk)
                    p.restore()
                else:
                    draw_rect = text_rect
                    if t_baseline_pct != 0 and not rich:
                        shift_y = -(t_baseline_pct / 100.0) * base_font_pt * 0.72
                        draw_rect = text_rect.translated(0.0, shift_y)
                    # Each line on its own, for all that Qt cannot draw in one go
                    laid_out, bullet_signs = compose(share)
                    visual_lines, tot_h_r = wrap_paragraphs(laid_out, draw_rect.width(), wrap=not t_no_wrap)
                    if va_str == "middle":
                        y0_r = draw_rect.top() + (draw_rect.height() - tot_h_r) * 0.5
                    elif va_str == "bottom":
                        y0_r = draw_rect.bottom() - tot_h_r
                    else:
                        y0_r = draw_rect.top()
                    p.save()
                    try:
                        if t_upright and abs(rot_deg) > 0.01:
                            p.translate(cx_el, cy_el)
                            p.rotate(-rot_deg)
                            p.translate(-cx_el, -cy_el)
                        t_body_rot = float(el.get("text_body_rot_deg", 0.0) or 0.0)
                        if abs(t_body_rot) > 0.05:
                            p.translate(draw_rect.center())
                            p.rotate(t_body_rot)
                            p.translate(-draw_rect.center())
                        for line in visual_lines:
                            para = laid_out[line.number]
                            lw_r, ind_off = line.width, line.indent
                            if para.align == "center" or (bool(el.get("text_anchor_ctr", False)) and para.align in ("", "left")):
                                lx_r = draw_rect.left() + ind_off + (draw_rect.width() - ind_off - para.right - lw_r) * 0.5
                            elif para.align == "right" or para.rtl:
                                lx_r = draw_rect.right() - para.right - lw_r - (ind_off if para.rtl else 0.0)
                            else:
                                lx_r = draw_rect.left() + ind_off
                            ly_r = y0_r + line.top
                            base_y = ly_r + line.base
                            for piece in line.pieces:
                                hl = piece.run.highlight
                                if hl is not None and hl.isValid() and piece.width > 0.5:
                                    p.setPen(Qt.PenStyle.NoPen)
                                    p.setBrush(hl)
                                    pad = 0.0 if len(line.pieces) > 1 else 3.0
                                    p.drawRoundedRect(
                                        QRectF(lx_r + piece.x - pad, ly_r + 1.0, piece.width + 2 * pad, line.height - 1.5), 2.0, 2.0
                                    )
                            if line.opening and para.sign:
                                bu_w = para.sign
                                bu_sign, bu_font, bu_col = bullet_signs[line.number]
                                bu_gap = max(bu_w, ind_off - max(0.0, para.left + para.first))
                                bu_x = lx_r + lw_r + bu_gap - bu_w if para.rtl else lx_r - bu_gap
                                if bu_img_name and not rich:
                                    if bu_pixmap is not None:
                                        p.drawPixmap(QRectF(bu_x, base_y - bu_w, bu_w, bu_w), bu_pixmap, QRectF(bu_pixmap.rect()))
                                    else:
                                        p.fillRect(QRectF(bu_x, base_y - bu_w, bu_w, bu_w), QColor("#185ABD"))
                                else:
                                    p.setPen(bu_col)
                                    p.setFont(bu_font)
                                    p.drawText(QPointF(bu_x, base_y), bu_sign)
                            for piece in line.pieces:
                                run = piece.run
                                r_col = run.color or tcol
                                r_x, r_y = lx_r + piece.x, base_y - run.raised
                                p.setFont(run.font)
                                if has_t_glow or has_t_outline:
                                    tpath = QPainterPath()
                                    tpath.addText(QPointF(r_x, r_y), run.font, piece.text)
                                    if has_t_glow:
                                        g_rad = max(1.5, min(18.0, t_glow_rad))
                                        for mult, alpha in ((1.15, 32), (0.72, 58), (0.38, 92)):
                                            gc = QColor(glow_col)
                                            gc.setAlpha(alpha)
                                            p.strokePath(
                                                tpath,
                                                QPen(gc, max(1.2, g_rad * mult), Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin),
                                            )
                                    if t_shadow:
                                        sp = QPainterPath(tpath)
                                        sp.translate(1.6, 1.8)
                                        p.fillPath(sp, QColor(0, 0, 0, 115))
                                    if has_t_outline:
                                        ow = max(0.8, min(10.0, (t_outline_pt if t_outline_pt > 0.05 else 1.2) * 1.45))
                                        p.strokePath(
                                            tpath,
                                            QPen(out_col, ow, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin),
                                        )
                                    p.fillPath(tpath, r_col)
                                else:
                                    if t_shadow:
                                        p.setPen(QColor(0, 0, 0, 115))
                                        p.drawText(QPointF(r_x + 1.6, r_y + 1.8), piece.text)
                                    p.setPen(r_col)
                                    p.drawText(QPointF(r_x, r_y), piece.text)
                                r_end = r_x + piece.width
                                if run.double_strike:
                                    mid_y = r_y - line.base * 0.38
                                    p.setPen(QPen(r_col, max(0.9, run.size * 0.055)))
                                    p.drawLine(QPointF(r_x, mid_y - 1.6), QPointF(r_end, mid_y - 1.6))
                                    p.drawLine(QPointF(r_x, mid_y + 1.6), QPointF(r_end, mid_y + 1.6))
                                if run.underline:
                                    uy = r_y + max(1.8, run.size * 0.10)
                                    lw_u = max(1.0, run.size * 0.06)
                                    if run.underline == "dbl":
                                        p.setPen(QPen(r_col, lw_u))
                                        p.drawLine(QPointF(r_x, uy), QPointF(r_end, uy))
                                        p.drawLine(QPointF(r_x, uy + 2.4), QPointF(r_end, uy + 2.4))
                                    elif run.underline in ("wavy", "wavyHeavy", "wavyDbl"):
                                        p.setPen(QPen(r_col, lw_u * (1.5 if "Heavy" in run.underline else 1.0)))
                                        p.setBrush(Qt.BrushStyle.NoBrush)
                                        wp = QPainterPath()
                                        steps = max(4, int(piece.width / 3.0))
                                        for si in range(steps + 1):
                                            wx = r_x + (piece.width * si / steps)
                                            wy = uy + 1.6 * sin(si * pi)
                                            if si == 0:
                                                wp.moveTo(wx, wy)
                                            else:
                                                wp.lineTo(wx, wy)
                                        p.drawPath(wp)
                                    else:
                                        ps_u = Qt.PenStyle.DotLine if "dot" in run.underline else Qt.PenStyle.DashLine
                                        p.setPen(QPen(r_col, lw_u * (1.5 if "Heavy" in run.underline else 1.0), ps_u))
                                        p.drawLine(QPointF(r_x, uy), QPointF(r_end, uy))
                    finally:
                        p.restore()

        if selected_id and str(el.get("id")) == selected_id:
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.setPen(QPen(QColor("#CC4410"), 1.6, Qt.PenStyle.DashLine))
            p.drawRect(rect.adjusted(-2, -2, 2, 2))
            p.setBrush(QColor("#FFFFFF"))
            p.setPen(QPen(QColor("#CC4410"), 1.5))
            for pt_h in _element_handle_points(x, y, w, h).values():
                p.drawRect(QRectF(pt_h.x() - 4.5, pt_h.y() - 4.5, 9.0, 9.0))
        # Signs that tell the author of links and animations; the audience and the paper do not get them.
        if marks and str(el.get("hyperlink") or "").strip():
            badge = QRectF(x + w - 20.0, y + 4.0, 16.0, 14.0)
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor(15, 108, 189, 210))
            p.drawRoundedRect(badge, 3.0, 3.0)
            p.setPen(QColor("#FFFFFF"))
            p.setFont(ui_font("Segoe UI", 8, QFont.Weight.Bold))
            p.drawText(badge, Qt.AlignmentFlag.AlignCenter, "↗")
        elif marks and str(el.get("click_action") or "").strip():
            badge = QRectF(x + w - 20.0, y + 4.0, 16.0, 14.0)
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor(15, 118, 110, 215))
            p.drawRoundedRect(badge, 3.0, 3.0)
            p.setPen(QColor("#FFFFFF"))
            p.setFont(ui_font("Segoe UI", 8, QFont.Weight.Bold))
            p.drawText(badge, Qt.AlignmentFlag.AlignCenter, "▶")
        anim_kind_p = str(el.get("animation") or "").strip().lower() if marks else ""
        if anim_kind_p == "motion":
            # PowerPoint 16 <p:animMotion> dashed motion trajectory overlay
            mp_str = str(el.get("animation_motion_path") or "M 0 0 L 0.25 0 E").strip()
            tokens_m = mp_str.replace(",", " ").split()
            pts_m: list[QPointF] = []
            idx_m = 0
            while idx_m < len(tokens_m):
                tok = tokens_m[idx_m].upper()
                if tok in ("M", "L") and idx_m + 2 < len(tokens_m):
                    try:
                        dx_m = float(tokens_m[idx_m + 1]) * slide_w
                        dy_m = float(tokens_m[idx_m + 2]) * slide_h
                        pts_m.append(QPointF(cx_el + dx_m, cy_el + dy_m))
                    except ValueError:
                        pass
                    idx_m += 3
                elif tok == "C" and idx_m + 6 < len(tokens_m):
                    try:
                        dx_m = float(tokens_m[idx_m + 5]) * slide_w
                        dy_m = float(tokens_m[idx_m + 6]) * slide_h
                        pts_m.append(QPointF(cx_el + dx_m, cy_el + dy_m))
                    except ValueError:
                        pass
                    idx_m += 7
                else:
                    idx_m += 1
            if len(pts_m) >= 2:
                # Offset trajectory gently to lower band of card so it never obscures centered text
                y_shift_m = h * 0.30
                adj_pts = [QPointF(pt.x(), pt.y() + y_shift_m) for pt in pts_m]
                p.save()
                p.setPen(QPen(QColor("#EA580C"), 1.8, Qt.PenStyle.DashLine))
                for mi_i in range(len(adj_pts) - 1):
                    p.drawLine(adj_pts[mi_i], adj_pts[mi_i + 1])
                p.setPen(QPen(QColor("#FFFFFF"), 1.0))
                p.setBrush(QColor("#16A34A"))
                p.drawEllipse(adj_pts[0], 4.0, 4.0)
                p.setBrush(QColor("#DC2626"))
                p.drawEllipse(adj_pts[-1], 4.5, 4.5)
                p.restore()
        if anim_kind_p in ("motion", "spin", "grow_shrink", "fill_color"):
            lbl_map = {
                "motion": "Motion",
                "spin": f"Spin {int(round(float(el.get('animation_spin_deg') or 360.0)))}°",
                "grow_shrink": f"Scale {int(round(float(el.get('animation_scale_pct') or 150.0)))}%",
                "fill_color": "FillClr",
            }
            anim_lbl = lbl_map[anim_kind_p]
            p.save()
            badge_a = QRectF(x + 4.0, y + 4.0, max(44.0, len(anim_lbl) * 6.2 + 10.0), 15.0)
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor(234, 88, 12, 220))
            p.drawRoundedRect(badge_a, 3.0, 3.0)
            p.setPen(QColor("#FFFFFF"))
            p.setFont(ui_font("Segoe UI", 7, QFont.Weight.Bold))
            p.drawText(badge_a, Qt.AlignmentFlag.AlignCenter, anim_lbl)
            p.restore()
        p.restore()

    footer_txt = str(slide.get("footer_text") or "").strip()
    date_txt = str(slide.get("date_text") or "").strip()
    show_num = bool(slide.get("show_slide_number", False))
    if footer_txt or date_txt or show_num:
        is_dark_bg = bg.lightness() < 128
        hf_col = QColor("#CBD5E1" if is_dark_bg else "#605E5C")
        p.setPen(hf_col)
        p.setFont(_slide_font(p, "Calibri", 12.0))
        hf_y = max(0.0, slide_h - 34.0)
        if date_txt:
            p.drawText(QRectF(28.0, hf_y, slide_w * 0.22, 22.0), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, date_txt)
        if footer_txt:
            p.drawText(QRectF(slide_w * 0.24, hf_y, slide_w * 0.52, 22.0), Qt.AlignmentFlag.AlignCenter, footer_txt)
        if show_num:
            p.drawText(QRectF(slide_w - 96.0, hf_y, 72.0, 22.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, str(slide_number))

    for cm in (slide.get("comments") or []) if show_comments else []:
        cx_cm = max(8.0, min(slide_w - 30.0, float(cm.get("x_pt", 100.0) or 100.0)))
        cy_cm = max(8.0, min(slide_h - 30.0, float(cm.get("y_pt", 80.0) or 80.0)))
        pin = QRectF(cx_cm, cy_cm, 24.0, 20.0)
        p.setPen(QPen(QColor("#FFFFFF"), 1.2))
        p.setBrush(QColor("#EA580C"))
        p.drawRoundedRect(pin, 5.0, 5.0)
        init = str(cm.get("initials") or "").strip()[:2].upper()
        if not init:
            an = str(cm.get("author") or "R").strip()
            init = "".join(w[0] for w in an.split() if w)[:2].upper() or "CM"
        p.setPen(QColor("#FFFFFF"))
        p.setFont(ui_font("Segoe UI", 8, QFont.Weight.Bold))
        p.drawText(pin, Qt.AlignmentFlag.AlignCenter, init)

    if guides:
        p.save()
        try:
            g_font = ui_font("Segoe UI", 7)
            g_font.setBold(True)
            p.setFont(g_font)
            for g in guides:
                if not isinstance(g, dict):
                    continue
                orient = str(g.get("orient") or "vert").strip().lower()
                pos_pt = float(g.get("pos_pt") or 0.0)
                col_s = str(g.get("color") or "#699605").strip()
                gcol = QColor(col_s) if QColor(col_s).isValid() else QColor("#699605")
                line_col = QColor(gcol)
                line_col.setAlpha(185)
                p.setPen(QPen(line_col, 1.15, Qt.PenStyle.DashLine))
                if orient in ("horz", "horizontal") and 0.0 < pos_pt < slide_h:
                    p.drawLine(QPointF(0.0, pos_pt), QPointF(slide_w, pos_pt))
                    badge_r = QRectF(slide_w - 64.0, max(4.0, pos_pt - 16.0), 58.0, 14.0)
                    p.setPen(Qt.PenStyle.NoPen)
                    p.setBrush(gcol)
                    p.drawRoundedRect(badge_r, 3.0, 3.0)
                    p.setPen(QColor("#FFFFFF"))
                    p.drawText(badge_r, Qt.AlignmentFlag.AlignCenter, f"H {int(round(pos_pt))}pt")
                elif 0.0 < pos_pt < slide_w:
                    p.drawLine(QPointF(pos_pt, 0.0), QPointF(pos_pt, slide_h))
                    badge_r = QRectF(min(slide_w - 62.0, pos_pt + 4.0), 4.0, 56.0, 14.0)
                    p.setPen(Qt.PenStyle.NoPen)
                    p.setBrush(gcol)
                    p.drawRoundedRect(badge_r, 3.0, 3.0)
                    p.setPen(QColor("#FFFFFF"))
                    p.drawText(badge_r, Qt.AlignmentFlag.AlignCenter, f"V {int(round(pos_pt))}pt")
        finally:
            p.restore()

    p.restore()


def render_slide_thumbnail_b64(deck: dict[str, Any], width: int = 320, height: int = 180) -> str:
    """Render slide 1 into a base64 JPEG suitable for PowerPoint 16 docProps/thumbnail.jpeg."""
    slides = deck.get("slides") or []
    if not slides:
        return ""
    img = QImage(max(64, int(width)), max(48, int(height)), QImage.Format.Format_RGB32)
    img.fill(QColor("#FFFFFF"))
    p = QPainter(img)
    paint_slide(
        p,
        QRectF(0.0, 0.0, float(img.width()), float(img.height())),
        slides[0],
        float(deck.get("slide_width_pt", 960.0)),
        float(deck.get("slide_height_pt", 540.0)),
        deck.get("media") or {},
        slide_number=1,
        looks=deck.get("looks"),
    )
    p.end()
    ba = QByteArray()
    qbuf = QBuffer(ba)
    qbuf.open(QIODevice.OpenModeFlag.WriteOnly)
    ok = img.save(qbuf, "JPEG", 82)
    qbuf.close()
    if not ok or ba.isEmpty():
        return ""
    return base64.b64encode(bytes(ba)).decode("ascii")


def slide_pages(layout: QPageLayout, deck: dict[str, Any]) -> PrintPages:
    """Every slide on a page of its own, as large as the margins allow and in its own proportions."""
    sw = max(1.0, float(deck.get("slide_width_pt", 960.0) or 960.0))
    sh = max(1.0, float(deck.get("slide_height_pt", 540.0) or 540.0))
    slides = deck.get("slides") or []

    def draw(p: QPainter, idx: int, sheet: QRectF) -> None:
        area = inside_margins(layout, sheet)
        scale = min(area.width() / sw, area.height() / sh)
        target = QRectF(0, 0, sw * scale, sh * scale)
        target.moveCenter(area.center())
        paint_slide(p, target, slides[idx], sw, sh, deck.get("media") or {}, slide_number=idx + 1, looks=deck.get("looks"))

    return DrawnPages(layout, len(slides), draw)


def print_slides(printer: Any, deck: dict[str, Any]) -> None:
    PrintJob(slide_pages(printer.pageLayout(), deck)).send(printer)


class SlideCanvasWidget(QWidget):
    """Interactive vector slide editor supporting click selection, drag move & corner resize."""

    element_selected = Signal(object)
    slide_mutated = Signal()
    mutation_starting = Signal()
    delete_requested = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._slide: dict[str, Any] = {"bg_color": "#FFFFFF", "elements": []}
        self._slide_w = 960.0
        self._slide_h = 540.0
        self._slide_number = 1
        self._zoom_factor = 1.0
        self._media: dict[str, str] = {}
        self._looks: dict[str, Any] | None = None
        self._guides: list[dict[str, Any]] = []
        self._selected_id: str | None = None
        self._drag_mode: str = ""
        self._drag_origin = QPointF()
        self._dragged = False
        self._orig_geom = (0.0, 0.0, 0.0, 0.0)
        self.surround_bg = QColor("#E2E8F0")
        self.frame_border = QColor("#CBD5E1")
        self.show_grid = False
        self.read_only = False
        self.setFocusPolicy(Qt.FocusPolicy.ClickFocus)
        self.setMinimumSize(480, 300)

    def set_show_grid(self, enabled: bool) -> None:
        self.show_grid = bool(enabled)
        self.update()

    def set_zoom_percent(self, pct: int) -> None:
        self._zoom_factor = max(0.5, min(2.0, pct / 100.0))
        self.update()

    def set_surround_palette(self, bg_hex: str, border_hex: str) -> None:
        self.surround_bg = QColor(bg_hex)
        self.frame_border = QColor(border_hex)
        self.update()

    def set_slide(
        self,
        slide: dict[str, Any],
        slide_w: float,
        slide_h: float,
        media: dict[str, str],
        selected_id: str | None = None,
        slide_number: int = 1,
        guides: list[dict[str, Any]] | None = None,
        looks: dict[str, Any] | None = None,
    ) -> None:
        self._slide = slide
        self._slide_w = slide_w
        self._slide_h = slide_h
        self._media = media
        self._looks = looks
        self._guides = list(guides or [])
        self._selected_id = selected_id
        self._slide_number = max(1, int(slide_number))
        self.update()

    def _canvas_rect(self) -> QRectF:
        pad = 22.0
        avail_w = max(100.0, self.width() - pad * 2)
        avail_h = max(80.0, self.height() - pad * 2)
        scale = min(avail_w / self._slide_w, avail_h / self._slide_h) * self._zoom_factor
        w = self._slide_w * scale
        h = self._slide_h * scale
        return QRectF((self.width() - w) * 0.5, (self.height() - h) * 0.5, w, h)

    def _to_slide_pt(self, pos: QPointF) -> QPointF:
        cr = self._canvas_rect()
        sx = self._slide_w / max(1.0, cr.width())
        sy = self._slide_h / max(1.0, cr.height())
        return QPointF((pos.x() - cr.left()) * sx, (pos.y() - cr.top()) * sy)

    def paintEvent(self, event: object) -> None:
        p = QPainter(self)
        p.fillRect(self.rect(), self.surround_bg)
        cr = self._canvas_rect()
        p.fillRect(cr.adjusted(4, 4, 4, 4), QColor(0, 0, 0, 32))
        paint_slide(
            p,
            cr,
            self._slide,
            self._slide_w,
            self._slide_h,
            self._media,
            selected_id=self._selected_id,
            show_grid=self.show_grid,
            slide_number=self._slide_number,
            guides=self._guides,
            looks=self._looks,
            show_comments=True,
            marks=True,
        )
        p.setPen(QPen(self.frame_border, 1.0))
        p.drawRect(cr)
        p.end()

    def _find_el(self, el_id: str | None) -> dict[str, Any] | None:
        if not el_id:
            return None
        for el in self._slide.get("elements") or []:
            if el.get("id") == el_id:
                return el
        return None

    def _hit_handle(self, pt: QPointF, el: dict[str, Any]) -> str:
        pts = _element_handle_points(float(el["x_pt"]), float(el["y_pt"]), float(el["w_pt"]), float(el["h_pt"]))
        for name, hpt in pts.items():
            if abs(pt.x() - hpt.x()) <= 10.0 and abs(pt.y() - hpt.y()) <= 10.0:
                return name
        return ""

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if event.button() not in (Qt.MouseButton.LeftButton, Qt.MouseButton.RightButton):
            return
        pt = self._to_slide_pt(event.position())
        sel = self._find_el(self._selected_id)
        if event.button() == Qt.MouseButton.LeftButton and not self.read_only and sel is not None:
            handle = self._hit_handle(pt, sel)
            if handle:
                self._dragged = False
                self._drag_mode = f"resize:{handle}"
                self._drag_origin = pt
                self._orig_geom = (float(sel["x_pt"]), float(sel["y_pt"]), float(sel["w_pt"]), float(sel["h_pt"]))
                return

        hit: dict[str, Any] | None = None
        for el in reversed(self._slide.get("elements") or []):
            r = QRectF(float(el["x_pt"]), float(el["y_pt"]), float(el["w_pt"]), float(el["h_pt"]))
            if r.contains(pt):
                hit = el
                break
        self._selected_id = str(hit["id"]) if hit is not None else None
        self.element_selected.emit(hit)
        if event.button() == Qt.MouseButton.LeftButton and hit is not None and not self.read_only:
            self._dragged = False
            self._drag_mode = "move"
            self._drag_origin = pt
            self._orig_geom = (float(hit["x_pt"]), float(hit["y_pt"]), float(hit["w_pt"]), float(hit["h_pt"]))
        self.update()

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if self.read_only or self._selected_id is None:
            super().keyPressEvent(event)
            return
        k = event.key()
        if k in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace):
            self.delete_requested.emit()
            return
        step = 1.0 if (event.modifiers() & Qt.KeyboardModifier.ShiftModifier) else 5.0
        el = self._find_el(self._selected_id)
        if el is None:
            return
        if k == Qt.Key.Key_Left:
            self.mutation_starting.emit()
            el["x_pt"] = round(max(0.0, float(el["x_pt"]) - step), 1)
            self.slide_mutated.emit()
        elif k == Qt.Key.Key_Right:
            self.mutation_starting.emit()
            el["x_pt"] = round(min(self._slide_w - 20.0, float(el["x_pt"]) + step), 1)
            self.slide_mutated.emit()
        elif k == Qt.Key.Key_Up:
            self.mutation_starting.emit()
            el["y_pt"] = round(max(0.0, float(el["y_pt"]) - step), 1)
            self.slide_mutated.emit()
        elif k == Qt.Key.Key_Down:
            self.mutation_starting.emit()
            el["y_pt"] = round(min(self._slide_h - 20.0, float(el["y_pt"]) + step), 1)
            self.slide_mutated.emit()
        else:
            super().keyPressEvent(event)

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        if self.read_only or not self._drag_mode or self._selected_id is None:
            return
        el = self._find_el(self._selected_id)
        if el is None:
            return
        pt = self._to_slide_pt(event.position())
        dx = pt.x() - self._drag_origin.x()
        dy = pt.y() - self._drag_origin.y()
        if not self._dragged:
            # A click often moves the mouse a little
            scale = self._canvas_rect().width() / max(1.0, self._slide_w)
            if math.hypot(dx, dy) * scale < 3.0:
                return
            self._dragged = True
            self.mutation_starting.emit()
        ox, oy, ow, oh = self._orig_geom
        if self._drag_mode == "move":
            nx = max(0.0, min(self._slide_w - 20.0, ox + dx))
            ny = max(0.0, min(self._slide_h - 20.0, oy + dy))
            if self.show_grid:
                if abs((nx + ow * 0.5) - self._slide_w * 0.5) <= 8.0:
                    nx = self._slide_w * 0.5 - ow * 0.5
                if abs((ny + oh * 0.5) - self._slide_h * 0.5) <= 8.0:
                    ny = self._slide_h * 0.5 - oh * 0.5
            el["x_pt"] = round(nx, 1)
            el["y_pt"] = round(ny, 1)
        elif self._drag_mode.startswith("resize"):
            handle = self._drag_mode.split(":", 1)[1] if ":" in self._drag_mode else "br"
            nx, ny, nw, nh = ox, oy, ow, oh
            if "r" in handle:
                nw = max(24.0, ow + dx)
            if "b" in handle:
                nh = max(20.0, oh + dy)
            if "l" in handle:
                delta_l = min(dx, ow - 24.0)
                nx = max(0.0, ox + delta_l)
                nw = max(24.0, ow - (nx - ox))
            if "t" in handle:
                delta_t = min(dy, oh - 20.0)
                ny = max(0.0, oy + delta_t)
                nh = max(20.0, oh - (ny - oy))
            el["x_pt"] = round(nx, 1)
            el["y_pt"] = round(ny, 1)
            el["w_pt"] = round(nw, 1)
            el["h_pt"] = round(nh, 1)
        self.update()

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if self._drag_mode:
            self._drag_mode = ""
            if self._dragged:
                self._dragged = False
                self.slide_mutated.emit()

    def edit_table_dialog(self, el: dict[str, Any]) -> bool:
        """Open an interactive table editor dialog for a PowerPoint table element."""
        lang = getattr(self.window(), "_lang", None) or get_suite_language()
        rows = [list(r) for r in (el.get("table_rows") or [["Cột 1", "Cột 2"], ["", ""]])]
        ncols = max((len(r) for r in rows), default=2)
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Chỉnh sửa Bảng Slide", "Edit Slide Table", "슬라이드 표 편집", lang=lang))
        dlg.resize(520, 320)
        vl = QVBoxLayout(dlg)
        tbl = QTableWidget(len(rows), ncols, dlg)
        for ri, row in enumerate(rows):
            for ci in range(ncols):
                tbl.setItem(ri, ci, QTableWidgetItem(str(row[ci] if ci < len(row) else "")))
        vl.addWidget(tbl, 1)
        # The old place of each row and column, or None for a new one
        old_rows: list[int | None] = list(range(len(rows)))
        old_cols: list[int | None] = list(range(ncols))

        def add_row() -> None:
            tbl.insertRow(tbl.rowCount())
            old_rows.append(None)

        def add_col() -> None:
            tbl.insertColumn(tbl.columnCount())
            old_cols.append(None)

        def del_row() -> None:
            if tbl.rowCount() > 1:
                at = tbl.currentRow() if tbl.currentRow() >= 0 else tbl.rowCount() - 1
                del old_rows[at]
                tbl.removeRow(at)

        def del_col() -> None:
            if tbl.columnCount() > 1:
                at = tbl.currentColumn() if tbl.currentColumn() >= 0 else tbl.columnCount() - 1
                del old_cols[at]
                tbl.removeColumn(at)

        ctrl = QHBoxLayout()
        b_add_r = QPushButton(tr("+ Hàng", "+ Row", "+ 행", lang=lang), dlg)
        b_add_r.clicked.connect(add_row)
        b_del_r = QPushButton(tr("- Hàng", "- Row", "- 행", lang=lang), dlg)
        b_del_r.clicked.connect(del_row)
        b_add_c = QPushButton(tr("+ Cột", "+ Col", "+ 열", lang=lang), dlg)
        b_add_c.clicked.connect(add_col)
        b_del_c = QPushButton(tr("- Cột", "- Col", "- 열", lang=lang), dlg)
        b_del_c.clicked.connect(del_col)
        for b in (b_add_r, b_del_r, b_add_c, b_del_c):
            ctrl.addWidget(b)
        ctrl.addStretch(1)
        vl.addLayout(ctrl)
        btns = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, dlg)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        vl.addWidget(btns)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            new_rows: list[list[str]] = []
            for ri in range(tbl.rowCount()):
                new_rows.append([tbl.item(ri, ci).text() if tbl.item(ri, ci) else "" for ci in range(tbl.columnCount())])
            if new_rows == rows and old_rows == list(range(len(rows))):
                return False
            self.mutation_starting.emit()
            # The formats and merged cells move with their rows and columns
            after = json.loads(hms_office_core.ppt_edit_table_json(json.dumps(el), old_rows, old_cols, new_rows))
            el["table_rows"] = new_rows
            el["h_pt"] = after["h_pt"]
            for name in ("table_cell_styles", "table_merges", "table_col_widths_pt", "source_frame"):
                if after.get(name):
                    el[name] = after[name]
                else:
                    el.pop(name, None)
            self.slide_mutated.emit()
            self.update()
            return True
        return False

    def edit_chart_dialog(self, el: dict[str, Any]) -> bool:
        """Edit the title, categories, series names and numbers of a chart, laid out as in a worksheet."""
        lang = getattr(self.window(), "_lang", None) or get_suite_language()
        chart = el.get("chart") or {}
        series = list(chart.get("series") or [])
        cats = [str(c) for c in chart.get("categories") or []]
        point = QLocale.system().decimalPoint()
        n_rows = max([1, len(cats), *(len(s.get("values") or []) for s in series)])
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Dữ liệu biểu đồ", "Chart Data", "차트 데이터", lang=lang))
        dlg.resize(560, 380)
        vl = QVBoxLayout(dlg)
        title = QLineEdit(str(chart.get("title") or ""), dlg)
        title.setPlaceholderText(tr("Tiêu đề biểu đồ", "Chart title", "차트 제목", lang=lang))
        vl.addWidget(title)
        tbl = QTableWidget(n_rows + 1, len(series) + 1, dlg)
        corner = QTableWidgetItem("")
        corner.setFlags(Qt.ItemFlag.NoItemFlags)
        tbl.setItem(0, 0, corner)
        for r, cat in enumerate(cats, start=1):
            tbl.setItem(r, 0, QTableWidgetItem(cat))
        for c, ser in enumerate(series, start=1):
            tbl.setItem(0, c, QTableWidgetItem(str(ser.get("name") or "")))
            for r, value in enumerate(ser.get("values") or [], start=1):
                tbl.setItem(r, c, QTableWidgetItem(number_text(value, point)))
        vl.addWidget(tbl, 1)
        old_series: list[int | None] = list(range(len(series)))

        def add_series() -> None:
            tbl.insertColumn(tbl.columnCount())
            old_series.append(None)

        def del_series() -> None:
            if tbl.columnCount() > 2:
                at = tbl.currentColumn() if tbl.currentColumn() > 0 else tbl.columnCount() - 1
                del old_series[at - 1]
                tbl.removeColumn(at)

        def del_row() -> None:
            if tbl.rowCount() > 2:
                tbl.removeRow(tbl.currentRow() if tbl.currentRow() > 0 else tbl.rowCount() - 1)

        ctrl = QHBoxLayout()
        for text, act in (
            (tr("+ Hàng", "+ Row", "+ 행", lang=lang), lambda: tbl.insertRow(tbl.rowCount())),
            (tr("- Hàng", "- Row", "- 행", lang=lang), del_row),
            (tr("+ Chuỗi số liệu", "+ Series", "+ 계열", lang=lang), add_series),
            (tr("- Chuỗi số liệu", "- Series", "- 계열", lang=lang), del_series),
        ):
            button = QPushButton(text, dlg)
            button.setAutoDefault(False)
            button.clicked.connect(act)
            ctrl.addWidget(button)
        ctrl.addStretch(1)
        vl.addLayout(ctrl)
        btns = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, dlg)
        vl.addWidget(btns)

        def cell(r: int, c: int) -> str:
            item = tbl.item(r, c)
            return item.text() if item else ""

        new: dict[str, Any] = {}

        def accept() -> None:
            rows = range(1, tbl.rowCount())
            new["title"] = title.text().strip()
            new["categories"] = [cell(r, 0) for r in rows]
            new["series"] = []
            for c, old in enumerate(old_series, start=1):
                ser = dict(series[old]) if old is not None else {}
                ser["name"] = cell(0, c)
                ser["values"] = []
                # Some programs leave the numbers out of the chart; without an entry they stay as they are
                blank = not any(cell(r, c).strip() for r in rows) and old is not None and not series[old].get("values")
                for r in [] if blank else rows:
                    try:
                        ser["values"].append(read_number(cell(r, c), point))
                    except ValueError:
                        tbl.setCurrentCell(r, c)
                        QMessageBox.warning(
                            dlg,
                            dlg.windowTitle(),
                            tr(f"“{cell(r, c)}” không phải là số.", f"“{cell(r, c)}” is not a number.", f"“{cell(r, c)}”은(는) 숫자가 아닙니다.", lang=lang),
                        )
                        return
                if ser.get("x_values"):
                    try:
                        ser["x_values"] = [read_number(v, point) for v in new["categories"]]
                    except ValueError:
                        ser["x_values"] = [float(i) for i in rows]
                if ser.get("bubble_sizes"):
                    ser["bubble_sizes"] = (list(ser["bubble_sizes"]) + [1.0] * len(rows))[: len(rows)]
                new["series"].append(ser)
            dlg.accept()

        btns.accepted.connect(accept)
        btns.rejected.connect(dlg.reject)
        if dlg.exec() != QDialog.DialogCode.Accepted or not new:
            return False
        if not any(new["categories"]) and not cats:
            new["categories"] = []
        if all(new[k] == (chart.get(k) or type(new[k])()) for k in new):
            return False
        self.mutation_starting.emit()
        el["chart"] = {**chart, **new}
        self.slide_mutated.emit()
        self.update()
        return True

    def mouseDoubleClickEvent(self, event: QMouseEvent) -> None:
        if self.read_only or self._selected_id is None:
            return
        el = self._find_el(self._selected_id)
        # The second click opens a dialog, so nothing is dragged
        self._drag_mode = ""
        if el is not None and el.get("kind") == "table":
            self.edit_table_dialog(el)
            return
        if el is not None and el.get("kind") == "chart":
            self.edit_chart_dialog(el)
            return
        if not takes_text(el):
            return
        lang = getattr(self.window(), "_lang", None) or get_suite_language()
        txt, ok = QInputDialog.getMultiLineText(
            self,
            tr("Sửa nội dung khối", "Edit Shape Text", "도형 텍스트 편집", lang=lang),
            tr("Văn bản:", "Text:", "텍스트:", lang=lang),
            str(el.get("text") or ""),
        )
        if ok:
            self.mutation_starting.emit()
            el["text"] = txt
            self.slide_mutated.emit()
            self.update()


class SlideShowWindow(QWidget):
    """Fullscreen slide presenter with PowerPoint 16 keyboard controls, curtains & transitions."""

    def __init__(self, deck: dict[str, Any], start_index: int = 0, parent: QWidget | None = None, *, order: Sequence[int] | None = None) -> None:
        """``order`` plays only these slides, in this order, as a custom show does."""
        super().__init__(parent)
        slides = deck.get("slides") or []
        self._numbers = [i for i in order if 0 <= i < len(slides)] if order is not None else list(range(len(slides)))
        if order is not None:
            deck = {**deck, "slides": [slides[i] for i in self._numbers]}
        self._deck = deck
        self._seen_before: int | None = None
        slides = deck.get("slides") or []
        self._idx = max(0, min(start_index, len(slides) - 1)) if slides else 0
        if slides and slides[self._idx].get("hidden"):
            vis = self._find_visible_index(self._idx, 1)
            if vis is None:
                vis = self._find_visible_index(0, 1)
            if vis is not None:
                self._idx = vis
        self._prev_idx: int | None = None
        self._trans_kind: str = ""
        self._trans_progress: float = 1.0
        self._trans_step: float = 0.08
        self._trans_timer = QTimer(self)
        self._trans_timer.setInterval(16)
        self._trans_timer.timeout.connect(self._tick_transition)
        self._anim_progress: float = 1.0
        self._anim_timer = QTimer(self)
        self._anim_timer.setInterval(16)
        self._anim_timer.timeout.connect(self._tick_animations)
        self._curtain: str = ""  # "", "black", "white"
        self._pen_strokes: list[list[QPointF]] = []
        self._drawing = False
        self._show_notes_hud = False
        self._laser_mode = False
        self._laser_pos: QPointF | None = None
        self.last_opened_url: str = ""
        self._notice = ""
        self._started_ts = time.monotonic()
        self._clock_timer = QTimer(self)
        self._clock_timer.setInterval(1000)
        self._clock_timer.timeout.connect(self.update)
        self._clock_timer.start()
        self._advance_timer = QTimer(self)
        self._advance_timer.setSingleShot(True)
        self._advance_timer.timeout.connect(self._on_auto_advance)
        self.setMouseTracking(True)
        self.setWindowTitle("HMS-ESHOW Slide Show")
        self.setWindowFlags(Qt.WindowType.Window)
        self._begin_slide_animations()
        self._schedule_auto_advance()

    def _schedule_auto_advance(self) -> None:
        self._advance_timer.stop()
        if self._curtain:
            return
        slides = self._deck.get("slides") or []
        if 0 <= self._idx < len(slides):
            adv_ms = int(slides[self._idx].get("advance_after_ms") or 0)
            if adv_ms > 0:
                self._advance_timer.start(adv_ms)

    def _on_auto_advance(self) -> None:
        if not self._curtain:
            self.next_slide()

    def _tick_animations(self) -> None:
        self._anim_progress = min(1.0, self._anim_progress + 0.06)
        if self._anim_progress >= 1.0:
            self._anim_timer.stop()
        self.update()

    def _begin_slide_animations(self) -> None:
        slides = self._deck.get("slides") or []
        if 0 <= self._idx < len(slides):
            has_anim = any(str(el.get("animation") or "") in ("fade", "fly", "zoom") for el in (slides[self._idx].get("elements") or []))
            if has_anim:
                self._anim_progress = 0.0
                self._anim_timer.start()
                return
        self._anim_progress = 1.0
        self._anim_timer.stop()

    def _current_anim_states(self, slide: dict[str, Any]) -> dict[str, tuple[float, float, float]] | None:
        if self._anim_progress >= 1.0:
            return None
        states: dict[str, tuple[float, float, float]] = {}
        t = self._anim_progress
        ease = 1.0 - (1.0 - t) ** 3
        for el in slide.get("elements") or []:
            anim = str(el.get("animation") or "")
            el_id = str(el.get("id") or "")
            if anim == "fade":
                states[el_id] = (ease, 0.0, 1.0)
            elif anim == "fly":
                states[el_id] = (min(1.0, ease * 1.25), 72.0 * (1.0 - ease), 1.0)
            elif anim == "zoom":
                states[el_id] = (ease, 0.0, 0.35 + 0.65 * ease)
        return states or None

    def _tick_transition(self) -> None:
        self._trans_progress = min(1.0, self._trans_progress + self._trans_step)
        if self._trans_progress >= 1.0:
            self._trans_timer.stop()
            self._prev_idx = None
        self.update()

    def _begin_transition(self, old_idx: int, new_idx: int) -> None:
        slides = self._deck.get("slides") or []
        kind = str(slides[new_idx].get("transition") or "") if 0 <= new_idx < len(slides) else ""
        if kind in ("fade", "push", "wipe") and old_idx != new_idx:
            ms = max(150.0, float(slides[new_idx].get("transition_ms") or 500.0))
            self._trans_step = min(0.25, max(0.015, 16.0 / ms))
            self._prev_idx = old_idx
            self._trans_kind = kind
            self._trans_progress = 0.0
            self._trans_timer.start()
        else:
            self._prev_idx = None
            self._trans_kind = ""
            self._trans_progress = 1.0

    def paintEvent(self, event: object) -> None:
        p = QPainter(self)
        lang = getattr(self.parent(), "_lang", None) or get_suite_language()
        if self._curtain == "black":
            p.fillRect(self.rect(), Qt.GlobalColor.black)
            p.setPen(QColor(255, 255, 255, 130))
            p.setFont(QFont("Segoe UI", 9))
            p.drawText(16, self.height() - 14, tr("Màn hình đen [B để quay lại slide | ESC thoát]", "Black screen [Press B to resume | ESC exit]", "검은 화면 [B로 복귀 | ESC 종료]", lang=lang))
            p.end()
            return
        if self._curtain == "white":
            p.fillRect(self.rect(), Qt.GlobalColor.white)
            p.setPen(QColor(30, 41, 59, 150))
            p.setFont(QFont("Segoe UI", 9))
            p.drawText(16, self.height() - 14, tr("Màn hình trắng [W để quay lại slide | ESC thoát]", "White screen [Press W to resume | ESC exit]", "흰색 화면 [W로 복귀 | ESC 종료]", lang=lang))
            p.end()
            return

        p.fillRect(self.rect(), Qt.GlobalColor.black)
        slides = self._deck.get("slides") or []
        if 0 <= self._idx < len(slides):
            sw = float(self._deck.get("slide_width_pt", 960.0))
            sh = float(self._deck.get("slide_height_pt", 540.0))
            scale = min(self.width() / sw, self.height() / sh)
            w, h = sw * scale, sh * scale
            target = QRectF((self.width() - w) * 0.5, (self.height() - h) * 0.5, w, h)
            media = self._deck.get("media") or {}
            looks = self._deck.get("looks")
            if self._trans_progress < 1.0 and self._prev_idx is not None and 0 <= self._prev_idx < len(slides):
                t = self._trans_progress
                if self._trans_kind == "fade":
                    paint_slide(p, target, slides[self._prev_idx], sw, sh, media, slide_number=self._numbers[self._prev_idx] + 1, looks=looks)
                    p.save()
                    p.setOpacity(t)
                    paint_slide(p, target, slides[self._idx], sw, sh, media, slide_number=self._numbers[self._idx] + 1, looks=looks)
                    p.restore()
                elif self._trans_kind == "push":
                    p.save()
                    p.setClipRect(target)
                    paint_slide(p, target.translated(-w * t, 0), slides[self._prev_idx], sw, sh, media, slide_number=self._numbers[self._prev_idx] + 1, looks=looks)
                    paint_slide(p, target.translated(w * (1.0 - t), 0), slides[self._idx], sw, sh, media, slide_number=self._numbers[self._idx] + 1, looks=looks)
                    p.restore()
                elif self._trans_kind == "wipe":
                    paint_slide(p, target, slides[self._prev_idx], sw, sh, media, slide_number=self._numbers[self._prev_idx] + 1, looks=looks)
                    p.save()
                    p.setClipRect(QRectF(target.left(), target.top(), w * t, h))
                    paint_slide(p, target, slides[self._idx], sw, sh, media, slide_number=self._numbers[self._idx] + 1, looks=looks)
                    p.restore()
                else:
                    paint_slide(p, target, slides[self._idx], sw, sh, media, slide_number=self._numbers[self._idx] + 1, looks=looks)
            else:
                paint_slide(
                    p,
                    target,
                    slides[self._idx],
                    sw,
                    sh,
                    media,
                    anim_states=self._current_anim_states(slides[self._idx]),
                    slide_number=self._numbers[self._idx] + 1,
                    looks=looks,
                )
        p.setPen(QPen(QColor("#EF4444"), 3.0))
        for stroke in self._pen_strokes:
            if len(stroke) >= 2:
                path = QPainterPath(stroke[0])
                for pt in stroke[1:]:
                    path.lineTo(pt)
                p.drawPath(path)
        if self._laser_mode and self._laser_pos is not None:
            grad = QRadialGradient(self._laser_pos, 11.0)
            grad.setColorAt(0.0, QColor(255, 60, 60, 240))
            grad.setColorAt(0.45, QColor(239, 68, 68, 175))
            grad.setColorAt(1.0, QColor(239, 68, 68, 0))
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(grad)
            p.drawEllipse(self._laser_pos, 11.0, 11.0)
        if self._show_notes_hud and 0 <= self._idx < len(slides):
            notes_txt = str(slides[self._idx].get("notes") or "").strip() or tr(
                "(Không có ghi chú diễn giả cho slide này)", "(No speaker notes for this slide)", "(이 슬라이드에 발표자 노트가 없습니다)", lang=lang
            )
            box = QRectF(16, self.height() - 112, min(680.0, self.width() - 32.0), 76.0)
            p.setPen(QPen(QColor(251, 146, 60, 200), 1.2))
            p.setBrush(QColor(15, 23, 42, 215))
            p.drawRoundedRect(box, 6.0, 6.0)
            p.setPen(QColor("#F8FAFC"))
            p.setFont(QFont("Segoe UI", 10))
            p.drawText(box.adjusted(10, 6, -10, -6), int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop | Qt.TextFlag.TextWordWrap), notes_txt)
        elapsed = max(0, int(time.monotonic() - self._started_ts))
        mm, ss = divmod(elapsed, 60)
        p.setPen(QColor(255, 255, 255, 175))
        p.setFont(QFont("Segoe UI", 9))
        hint = tr(
            f"Slide {self._idx + 1}/{max(1, len(slides))}  •  {mm:02d}:{ss:02d}   [←/→/N/P chuyển | B đen | W trắng | S ghi chú | L laser | E xóa | ESC thoát]",
            f"Slide {self._idx + 1}/{max(1, len(slides))}  •  {mm:02d}:{ss:02d}   [←/→/N/P nav | B black | W white | S notes | L laser | E erase | ESC exit]",
            f"슬라이드 {self._idx + 1}/{max(1, len(slides))}  •  {mm:02d}:{ss:02d}   [←/→/N/P 이동 | B 검정 | W 흰색 | S 노트 | L 레이저 | E 지우기 | ESC 종료]",
            lang=lang,
        )
        p.drawText(16, self.height() - 14, self._notice or hint)
        p.end()

    def goto_slide(self, new_idx: int) -> None:
        slides = self._deck.get("slides") or []
        if not slides:
            return
        clamped = max(0, min(new_idx, len(slides) - 1))
        if clamped != self._idx:
            old = self._idx
            self._seen_before = old
            self._idx = clamped
            self._notice = ""
            self._curtain = ""
            self._pen_strokes.clear()
            self._begin_transition(old, clamped)
            self._begin_slide_animations()
            self._schedule_auto_advance()
            self.update()

    def _find_visible_index(self, start: int, step: int) -> int | None:
        slides = self._deck.get("slides") or []
        i = start
        while 0 <= i < len(slides):
            if not slides[i].get("hidden"):
                return i
            i += step
        return None

    def next_slide(self) -> None:
        nxt = self._find_visible_index(self._idx + 1, 1)
        if nxt is not None:
            self.goto_slide(nxt)
        else:
            self.close()

    def prev_slide(self) -> None:
        prv = self._find_visible_index(self._idx - 1, -1)
        if prv is not None:
            self.goto_slide(prv)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        k = event.key()
        if k in (Qt.Key.Key_Right, Qt.Key.Key_Down, Qt.Key.Key_Space, Qt.Key.Key_Return, Qt.Key.Key_PageDown, Qt.Key.Key_N):
            self.next_slide()
        elif k in (Qt.Key.Key_Left, Qt.Key.Key_Up, Qt.Key.Key_Backspace, Qt.Key.Key_PageUp, Qt.Key.Key_P):
            self.prev_slide()
        elif k in (Qt.Key.Key_Home, Qt.Key.Key_End):
            last = len(self._deck.get("slides") or []) - 1
            found = self._find_visible_index(0, 1) if k == Qt.Key.Key_Home else self._find_visible_index(last, -1)
            if found is not None:
                self.goto_slide(found)
        elif k in (Qt.Key.Key_B, Qt.Key.Key_Period):
            self._curtain = "" if self._curtain == "black" else "black"
            self._schedule_auto_advance()
            self.update()
        elif k in (Qt.Key.Key_W, Qt.Key.Key_Comma):
            self._curtain = "" if self._curtain == "white" else "white"
            self._schedule_auto_advance()
            self.update()
        elif k == Qt.Key.Key_E:
            self._pen_strokes.clear()
            self.update()
        elif k == Qt.Key.Key_S:
            self._show_notes_hud = not self._show_notes_hud
            self.update()
        elif k == Qt.Key.Key_L:
            self._laser_mode = not self._laser_mode
            self.update()
        elif k == Qt.Key.Key_Escape:
            self.close()

    def closeEvent(self, event: object) -> None:
        self._trans_timer.stop()
        self._anim_timer.stop()
        self._clock_timer.stop()
        self._advance_timer.stop()
        super().closeEvent(event)  # type: ignore[misc]

    def _slide_target_rect(self) -> QRectF:
        sw = float(self._deck.get("slide_width_pt", 960.0))
        sh = float(self._deck.get("slide_height_pt", 540.0))
        scale = min(max(1.0, self.width()) / sw, max(1.0, self.height()) / sh)
        w, h = sw * scale, sh * scale
        return QRectF((self.width() - w) * 0.5, (self.height() - h) * 0.5, w, h)

    def _element_at(self, pos: QPointF, wanted: str) -> str:
        """What the uppermost element under the pointer has as its ``wanted``."""
        slides = self._deck.get("slides") or []
        if not (0 <= self._idx < len(slides)):
            return ""
        tr_rect = self._slide_target_rect()
        if not tr_rect.contains(pos):
            return ""
        sw = float(self._deck.get("slide_width_pt", 960.0))
        sh = float(self._deck.get("slide_height_pt", 540.0))
        pt = QPointF(
            (pos.x() - tr_rect.left()) * (sw / max(1.0, tr_rect.width())),
            (pos.y() - tr_rect.top()) * (sh / max(1.0, tr_rect.height())),
        )
        for el in reversed(slides[self._idx].get("elements") or []):
            found = str(el.get(wanted) or "").strip()
            if found and QRectF(float(el.get("x_pt", 0)), float(el.get("y_pt", 0)), float(el.get("w_pt", 0)), float(el.get("h_pt", 0))).contains(pt):
                return found
        return ""

    def _hit_hyperlink_at(self, pos: QPointF) -> str:
        return self._element_at(pos, "hyperlink")

    def _run_action(self, action: str) -> bool:
        """Do what a PowerPoint action button asks for."""
        jump = action.lower().rsplit("jump=", 1)[-1]
        last = len(self._deck.get("slides") or []) - 1
        if jump == "nextslide":
            self.next_slide()
        elif jump == "previousslide":
            self.prev_slide()
        elif jump in ("firstslide", "lastslide"):
            found = self._find_visible_index(0, 1) if jump == "firstslide" else self._find_visible_index(last, -1)
            if found is not None:
                self.goto_slide(found)
        elif jump == "lastslideviewed":
            if self._seen_before is not None:
                self.goto_slide(self._seen_before)
        elif jump == "endshow":
            self.close()
        else:
            return False
        return True

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            url = self._hit_hyperlink_at(event.position())
            if url:
                low = url.strip().lower()
                slide_num: int | None = None
                if low.startswith("slide:"):
                    try:
                        slide_num = int(low.split(":", 1)[1].strip())
                    except ValueError:
                        slide_num = None
                elif low.startswith("slide") and low.endswith(".xml"):
                    try:
                        slide_num = int(low[5:-4])
                    except ValueError:
                        slide_num = None
                if slide_num is not None and slide_num >= 1:
                    self.last_opened_url = url
                    if slide_num - 1 in self._numbers:  # a custom show may leave the slide out
                        self.goto_slide(self._numbers.index(slide_num - 1))
                elif QUrl(url).scheme().lower() in ("http", "https", "mailto"):
                    self.last_opened_url = url
                    QDesktopServices.openUrl(QUrl(url))
                else:
                    # A link to a file can start a program, and anyone can have made the presentation
                    lang = getattr(self.parent(), "_lang", None) or get_suite_language()
                    self._notice = tr(
                        f"Không mở liên kết này vì không phải trang web hay email: {url}",
                        f"This link is not opened because it is not a web page or email: {url}",
                        f"웹 페이지나 이메일이 아니어서 이 링크를 열지 않습니다: {url}",
                        lang=lang,
                    )
                    self.update()
                return
            action = self._element_at(event.position(), "click_action")
            if not (action and self._run_action(action)):
                self.next_slide()
        elif event.button() == Qt.MouseButton.RightButton:
            self._drawing = True
            self._pen_strokes.append([event.position()])

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        if self._laser_mode:
            self._laser_pos = event.position()
            self.update()
        if self._drawing and self._pen_strokes:
            self._pen_strokes[-1].append(event.position())
            self.update()
        elif not self._curtain:
            if self._hit_hyperlink_at(event.position()) or self._element_at(event.position(), "click_action"):
                self.setCursor(Qt.CursorShape.PointingHandCursor)
            else:
                self.unsetCursor()

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        self._drawing = False
