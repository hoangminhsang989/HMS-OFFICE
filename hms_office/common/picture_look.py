"""Colours of a picture as the ``img_...`` settings ask for: light, recolour, transparency, blur."""

from __future__ import annotations

from collections import OrderedDict
from typing import Any

from PySide6.QtGui import QColor, QImage

from hms_office.common.soft_effects import blurred

_KEYS = (
    "img_grayscale", "img_bilevel_thresh", "img_brightness_pct", "img_contrast_pct", "img_blur_pt", "img_alpha_pct",
    "img_transparent_color", "img_clr_repl_from", "img_clr_repl_to", "img_duotone_dark", "img_duotone_light",
)
_CACHE_BYTES = 128 * 1024 * 1024
_done: OrderedDict[tuple[Any, ...], QImage] = OrderedDict()


def _color(value: Any) -> tuple[int, int, int] | None:
    text = str(value or "").strip()
    if not text:
        return None
    color = QColor(text if text.startswith("#") else f"#{text}")
    return (color.red(), color.green(), color.blue()) if color.isValid() else None


def _table(value) -> bytes:
    return bytes(max(0, min(255, round(value(v)))) for v in range(256))


def _where(planes: list[bytes], color: tuple[int, int, int], near: int) -> int:
    """All bits set where the three colours are close to ``color``."""
    mask = -1
    for plane, c in zip(planes, color):
        mask &= int.from_bytes(plane.translate(bytes(255 if abs(v - c) <= near else 0 for v in range(256))), "little")
    return mask


def _put(plane: bytes, mask: int, value: int) -> bytes:
    n = len(plane)
    full = int.from_bytes(b"\xff" * n, "little")
    old = int.from_bytes(plane, "little") & (full ^ mask)
    return (old | (int.from_bytes(bytes([value]) * n, "little") & mask)).to_bytes(n, "little")


def with_look(image: QImage, el: dict[str, Any], shown_pt: float = 0.0) -> QImage:
    """``image`` as ``el`` wants it; ``shown_pt`` is the width it has on the page, for the blur."""
    look = tuple(el.get(k) or 0 for k in _KEYS)
    if not any(look) or image.isNull():
        return image
    key = (image.cacheKey(), look, round(shown_pt))
    if key in _done:
        _done.move_to_end(key)
        return _done[key]
    out = _done[key] = _painted(image, el, shown_pt)
    while len(_done) > 1 and sum(i.sizeInBytes() for i in _done.values()) > _CACHE_BYTES:
        _done.popitem(last=False)
    return out


def _painted(image: QImage, el: dict[str, Any], shown_pt: float) -> QImage:
    rgba = image.convertToFormat(QImage.Format.Format_RGBA8888)
    w, h = rgba.width(), rgba.height()
    data = bytes(rgba.constBits())
    planes, alpha = [data[i::4] for i in range(3)], data[3::4]

    key_color = _color(el.get("img_transparent_color"))
    if key_color:
        alpha = _put(alpha, _where(planes, key_color, 24), 0)
    old, new = _color(el.get("img_clr_repl_from")), _color(el.get("img_clr_repl_to"))
    if old and new:
        mask = _where(planes, old, 28)
        planes = [_put(plane, mask, c) for plane, c in zip(planes, new)]

    bright = max(-100, min(100, int(el.get("img_brightness_pct") or 0)))
    contrast = max(-100, min(100, int(el.get("img_contrast_pct") or 0)))
    if bright or contrast:
        table = _table(lambda v: (v - 128.0) * max(0.05, 1.0 + contrast / 100.0) + 128.0 + bright * 2.55)
        planes = [plane.translate(table) for plane in planes]
    dark, light = _color(el.get("img_duotone_dark")), _color(el.get("img_duotone_light"))
    level = max(0, min(100, int(el.get("img_bilevel_thresh") or 0)))
    if (dark and light) or level or el.get("img_grayscale"):
        gray = _gray(planes, w, h)
        if level:
            gray = gray.translate(bytes(255 if v >= round(level * 2.55) else 0 for v in range(256)))
        if dark and light:
            planes = [gray.translate(_table(lambda v, a=a, b=b: a + (b - a) * v / 255.0)) for a, b in zip(dark, light)]
        else:
            planes = [gray] * 3
    shown = float(el.get("img_alpha_pct") or 0.0)
    if 0.5 <= shown < 99.95:
        alpha = alpha.translate(_table(lambda v: v * shown / 100.0))

    out = _joined([*planes, alpha], w, h)
    blur = float(el.get("img_blur_pt") or 0.0)
    if blur > 0.05:
        out = blurred(out.convertToFormat(QImage.Format.Format_ARGB32_Premultiplied), max(1.0, blur * (w / shown_pt if shown_pt > 0 else 1.0)))
    return out


def _joined(planes: list[bytes], w: int, h: int) -> QImage:
    data = bytearray(w * h * 4)
    for i, plane in enumerate(planes):
        data[i::4] = plane
    return QImage(bytes(data), w, h, w * 4, QImage.Format.Format_RGBA8888).copy()


def _gray(planes: list[bytes], w: int, h: int) -> bytes:
    gray = _joined([*planes, b"\xff" * (w * h)], w, h).convertToFormat(QImage.Format.Format_Grayscale8)
    data, step = bytes(gray.constBits()), gray.bytesPerLine()
    return data if step == w else b"".join(data[y * step : y * step + w] for y in range(h))


def cut(image: QImage, el: dict[str, Any]) -> QImage:
    """What the ``crop_...`` shares leave of the picture."""
    left, top, right, bottom = (max(0.0, min(0.99, float(el.get(f"crop_{side}") or 0.0))) for side in ("left", "top", "right", "bottom"))
    if left + top + right + bottom < 0.001 or left + right >= 1.0 or top + bottom >= 1.0:
        return image
    w, h = image.width(), image.height()
    return image.copy(round(w * left), round(h * top), max(1, round(w * (1.0 - left - right))), max(1, round(h * (1.0 - top - bottom))))


__all__ = ["cut", "with_look"]
