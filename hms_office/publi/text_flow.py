"""Breaks the text of frames into lines: the same ones on the screen, on paper, in linked frames and in the check before printing."""

from __future__ import annotations

from collections.abc import Iterable
from dataclasses import dataclass, field
from typing import Any

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QFont, QFontMetricsF, QPainter, QTextLayout, QTextLine, QTextOption

UNITS = 4  # per millimetre: fonts have whole units, which would be too coarse in millimetres
PT_TO_MM = 0.352778
_NORMAL_LINE_HEIGHT = 1.35  # this value of a frame means the line spacing of the font itself
_GAP = 8.0  # between text and the object it runs around
_ALIGN = {"center": Qt.AlignmentFlag.AlignHCenter, "right": Qt.AlignmentFlag.AlignRight}
_NO_TEXT_FLOW = ("text", "table", "qrcode", "barcode")

Frame = dict[str, Any]


def frame_font(f: Frame) -> QFont:
    font = QFont(str(f.get("font_family") or "Segoe UI"))
    font.setPixelSize(max(2, int(round(float(f.get("font_size_pt", 12.0)) * PT_TO_MM * UNITS))))
    font.setHintingPreference(QFont.HintingPreference.PreferNoHinting)  # or lines would break elsewhere on paper
    font.setBold(bool(f.get("bold", False)))
    font.setItalic(bool(f.get("italic", False)))
    font.setUnderline(bool(f.get("underline", False)))
    font.setStrikeOut(bool(f.get("strike", False)))
    if bool(f.get("all_caps", False)):
        font.setCapitalization(QFont.Capitalization.AllUppercase)
    spacing = float(f.get("letter_spacing_pt", 0.0) or 0.0)
    if abs(spacing) > 0.05:
        font.setLetterSpacing(QFont.SpacingType.AbsoluteSpacing, spacing * PT_TO_MM * UNITS)
    return font


def text_rect(f: Frame) -> QRectF:
    pad = 1.5 if f.get("padding_mm") is None else max(0.0, min(20.0, float(f["padding_mm"])))
    w, h = max(4.0, float(f.get("w_mm", 40.0))), max(4.0, float(f.get("h_mm", 20.0)))
    return QRectF(
        (float(f.get("x_mm", 10.0)) + pad) * UNITS,
        (float(f.get("y_mm", 10.0)) + pad) * UNITS,
        max(4.0, (w - pad * 2) * UNITS),
        max(4.0, (h - pad * 2) * UNITS),
    )


@dataclass
class Flow:
    """Laid out text, in units of the page."""

    clip: QRectF
    lines: list[tuple[QTextLayout, QTextLine]] = field(default_factory=list)  # a line lives as long as its layout
    used: int = 0  # characters that found room
    fits: bool = True
    shift: float = 0.0
    big_letter: tuple[str, QFont, QPointF] | None = None

    def draw(self, p: QPainter, font: QFont) -> None:
        p.save()
        p.setClipRect(self.clip, Qt.ClipOperation.IntersectClip)
        if self.big_letter is not None:
            letter, big, pos = self.big_letter
            p.setFont(big)
            p.drawText(pos, letter)
        p.setFont(font)
        for i, (_layout, line) in enumerate(self.lines):
            if i and line.y() + line.ascent() + line.descent() > self.clip.bottom():
                break  # SVG files know no clipping
            line.draw(p, QPointF(0.0, self.shift))
        p.restore()


def _obstacles_of(f: Frame, obstacles: Iterable[Frame]) -> list[tuple[QRectF, bool]]:
    if str(f.get("kind") or "text") != "text":
        return []
    box = QRectF(*(float(f.get(k, 0.0)) * UNITS for k in ("x_mm", "y_mm", "w_mm", "h_mm")))
    found = []
    for ob in obstacles:
        rect = QRectF(*(float(ob.get(k, 0.0)) * UNITS for k in ("x_mm", "y_mm", "w_mm", "h_mm")))
        if ob is not f and ob.get("id") != f.get("id") and rect.intersects(box):
            found.append((rect, str(ob.get("text_wrap") or "").strip() == "top_bottom"))
    return found


def _free_span(y: float, line_h: float, x0: float, x1: float, obstacles: list[tuple[QRectF, bool]]) -> tuple[float, float, float]:
    """Where a line at ``y`` or below can stand beside the obstacles: (y, left, right)."""
    while True:
        left, right, next_y = x0, x1, 0.0
        for rect, whole_width in obstacles:
            if y + line_h <= rect.top() or y >= rect.bottom() + _GAP / 2:
                continue
            below = rect.bottom() + _GAP / 2
            next_y = below if not next_y else min(next_y, below)
            if whole_width:
                right = left
            elif rect.left() - left >= right - rect.right():
                right = min(right, rect.left() - _GAP)
            else:
                left = max(left, rect.right() + _GAP)
        if not next_y or right - left >= max(40.0, line_h * 2):
            return y, left, right
        y = next_y


def lay_out(f: Frame, text: str, obstacles: Iterable[Frame] = (), *, only_fitting: bool = False) -> Flow:
    """Lines of ``text`` in the frame. ``only_fitting`` ends where the frame is full, for a linked frame to go on."""
    font, rect = frame_font(f), text_rect(f)
    metrics = QFontMetricsF(font)
    line_h = metrics.ascent() + metrics.descent()
    step = metrics.lineSpacing() * max(0.8, min(3.0, float(f.get("line_height", 1.35) or 1.35))) / _NORMAL_LINE_HEIGHT
    align = str(f.get("align") or "left").lower()
    around = _obstacles_of(f, obstacles)
    columns = max(1, min(3, int(f.get("text_columns", 1) or 1)))
    # A few hundredths of a line too low is not worth a warning, and still visible
    clip = rect.adjusted(-2.0, 0.0, 2.0, metrics.descent() / 2)

    skip, big_letter, beside, below = 0, None, 0.0, 0.0
    big_lines = int(f.get("drop_cap_lines", 0) or 0)
    if big_lines >= 2 and align == "left" and len(text) >= 2 and not text[0].isspace():
        big = QFont(font)
        big.setPixelSize(max(8, int(round(font.pixelSize() * min(4, big_lines) * 0.95))))
        big.setBold(True)
        bm = QFontMetricsF(big)
        big_letter = (text[0], big, QPointF(rect.left(), rect.top() + bm.ascent()))
        # Only the lines beside the letter make room for it
        beside, below = max(big.pixelSize() * 0.62, bm.horizontalAdvance(text[0]) + 2.5) + 1.5, rect.top() + bm.ascent()
        skip = 1

    gutter = max(4.0, min(80.0, float(f.get("text_gutter_mm", 4.0) or 4.0) * UNITS))
    col_w = max(12.0, (rect.width() - gutter * (columns - 1)) / columns)
    option = QTextOption(_ALIGN.get(align, Qt.AlignmentFlag.AlignLeft))
    option.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
    option.setUseDesignMetrics(True)

    def fill(bottom: float, stop: bool) -> tuple[Flow, float]:
        flow = Flow(clip, big_letter=big_letter)
        column, y, lowest, start = 0, rect.top(), rect.top(), skip
        for paragraph in text[skip:].split("\n"):
            layout = QTextLayout(paragraph, font)
            layout.setTextOption(option)
            layout.beginLayout()
            while (line := layout.createLine()).isValid():
                while True:
                    left = rect.left() + column * (col_w + gutter)
                    room = min(beside, col_w - 8.0) if column == 0 and y + line_h * 0.25 < below else 0.0
                    at, x0, x1 = _free_span(y, line_h, left + room, left + col_w, around)
                    if at + line_h <= bottom or column + 1 >= columns:
                        break
                    column, y = column + 1, rect.top()
                if at + line_h > bottom:
                    flow.fits = False
                    if stop:
                        flow.used = start + line.textStart()
                        layout.endLayout()
                        return flow, lowest
                line.setLineWidth(max(1.0, x1 - x0))
                line.setPosition(QPointF(x0, at))
                flow.lines.append((layout, line))
                y, lowest = at + step, max(lowest, at + line_h)
            layout.endLayout()
            start += len(paragraph) + 1
        flow.used = len(text)
        return flow, lowest

    bottom = clip.bottom()
    if columns > 1:  # as even as possible, not one full column beside an empty one
        total = max(1, len(fill(float("inf"), False)[0].lines))
        rows = (total + columns - 1) // columns
        while rect.top() + (rows - 1) * step + line_h < bottom:
            flow, lowest = fill(rect.top() + (rows - 1) * step + line_h + 0.01, True)
            if flow.fits:
                break
            rows += 1
        else:
            flow, lowest = fill(bottom, only_fitting)
    else:
        flow, lowest = fill(bottom, only_fitting)
    room = rect.bottom() - lowest
    if room > 0 and not around and big_letter is None:
        flow.shift = {"middle": room * 0.5, "bottom": room}.get(str(f.get("vertical_align") or "top").lower(), 0.0)
    return flow


def flow_texts(frames: list[Frame], obstacles: Iterable[Frame] = ()) -> tuple[dict[str, str], set[str]]:
    """What every frame shows after text has run on into linked frames, and the frames with text that is not seen."""
    obstacles = list(obstacles)
    text_frames = {str(f.get("id") or ""): f for f in frames if f.get("kind") == "text"}
    targeted = {str(f.get("linked_next_id") or "") for f in text_frames.values()}
    resolved: dict[str, str] = {}
    overflowed: set[str] = set()
    # Beginnings of chains first, then those that run in a circle
    for head in [i for i in text_frames if i not in targeted] + [i for i in text_frames if i in targeted]:
        cur, carry = head, ""
        while cur in text_frames and cur not in resolved:
            f = text_frames[cur]
            own = str(f.get("text") or "")
            carry = f"{carry}\n{own}" if carry and own else carry or own
            following = str(f.get("linked_next_id") or "")
            if following not in text_frames or following in resolved or following == cur:
                resolved[cur] = carry
                if carry and not lay_out(f, carry, obstacles).fits:
                    overflowed.add(cur)
                break
            used = lay_out(f, carry, obstacles, only_fitting=True).used
            resolved[cur], carry = carry[:used].rstrip(), carry[used:].lstrip(" ")
            cur = following
    for f in frames:
        text = str(f.get("text") or "")
        if text and f.get("kind") not in _NO_TEXT_FLOW and not lay_out(f, text).fits:
            overflowed.add(str(f.get("id") or ""))
    return resolved, overflowed
