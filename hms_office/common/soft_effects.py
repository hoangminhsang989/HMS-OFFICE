"""Shadow, glow, reflection and soft edges of anything that can be drawn."""

from __future__ import annotations

import math
from collections.abc import Callable
from dataclasses import dataclass, replace
from typing import Any

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QImage, QLinearGradient, QPainter

Draw = Callable[[QPainter], None]


@dataclass(frozen=True)
class Effects:
    """Lengths in points, as the drawing is."""

    shadow: QColor | None = None
    shadow_blur: float = 5.0
    shadow_move: tuple[float, float] = (2.08, 2.08)
    glow: QColor | None = None
    glow_size: float = 0.0
    reflection: float = 0.0  # opacity at the foot of the object
    reflection_part: float = 0.35  # of the height that is mirrored
    soft: float = 0.0

    def __bool__(self) -> bool:
        return bool(self.shadow or (self.glow and self.glow_size > 0.05) or self.reflection or self.soft > 0.05)


def blurred(image: QImage, radius: float) -> QImage:
    """A soft copy of ``image``: made small and large again, which is quick for any radius."""
    if radius < 0.75:
        return image
    out = image
    for part in (0.5, 0.4, 0.3):
        step = max(1.0, radius * part)
        small = out.scaled(max(1, round(image.width() / step)), max(1, round(image.height() / step)), Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.SmoothTransformation)
        out = small.scaled(image.size(), Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.SmoothTransformation)
    return out


def layer(box: QRectF, draw: Draw, density: float) -> tuple[QImage, float]:
    """What ``draw`` paints within ``box``, as a picture of ``density`` dots per unit."""
    density = min(density, 2400.0 / max(box.width(), box.height(), 1e-6))
    image = QImage(max(1, math.ceil(box.width() * density)), max(1, math.ceil(box.height() * density)), QImage.Format.Format_ARGB32_Premultiplied)
    image.fill(0)
    p = QPainter(image)
    p.setRenderHints(QPainter.RenderHint.Antialiasing | QPainter.RenderHint.SmoothPixmapTransform, True)
    p.scale(density, density)
    p.translate(-box.x(), -box.y())
    draw(p)
    p.end()
    return image, density


def density_for(painter: QPainter, point: float = 1.0) -> float:
    """Dots of the device in a unit of ``1 / point`` points; paper gets 200 to 300 per inch."""
    t = painter.deviceTransform()
    screen = max(1e-6, math.hypot(t.m11(), t.m12()))
    dev = painter.device()
    if dev is not None and dev.devType() in (1, 2, 3):  # widget, pixmap, image
        return screen
    return max(200.0 / 72.0 / point, min(screen, 300.0 / 72.0 / point))


def _tinted(image: QImage, color: QColor) -> QImage:
    out = image.copy()
    p = QPainter(out)
    p.setCompositionMode(QPainter.CompositionMode.CompositionMode_SourceIn)
    p.fillRect(out.rect(), color)
    p.end()
    return out


def _with_alpha(image: QImage, table: bytes) -> QImage:
    """The transparency of ``image`` as a picture of its own, each value changed by ``table``."""
    alpha = image.convertToFormat(QImage.Format.Format_Alpha8)
    data = bytes(alpha.constBits()).translate(table)
    return QImage(data, alpha.width(), alpha.height(), alpha.bytesPerLine(), QImage.Format.Format_Alpha8).copy()


_OPPOSITE = bytes(255 - v for v in range(256))


def _spread(image: QImage, by: float) -> QImage:
    """``image`` made larger by ``by`` dots on all sides."""
    out = image.copy()
    p = QPainter(out)
    for i in range(16):
        p.drawImage(QPointF(by * math.cos(math.pi * i / 8), by * math.sin(math.pi * i / 8)), image)
    p.end()
    return out


def _masked(image: QImage, mask: QImage) -> QImage:
    out = image.copy()
    p = QPainter(out)
    p.setCompositionMode(QPainter.CompositionMode.CompositionMode_DestinationIn)
    p.drawImage(0, 0, mask)
    p.end()
    return out


def paint_effects(painter: QPainter, rect: QRectF, draw: Draw, effects: Effects, point: float = 1.0) -> bool:
    """Paints what lies behind the object; True when it also painted the object itself.

    ``point`` is the length of a point in the units of the painter.
    """
    if point != 1.0:
        effects = replace(
            effects, shadow_blur=effects.shadow_blur * point, shadow_move=(effects.shadow_move[0] * point, effects.shadow_move[1] * point),
            glow_size=effects.glow_size * point, soft=effects.soft * point,
        )
    density = density_for(painter, 1.0 / point)
    margin = max(effects.shadow_blur * 2.0 + math.hypot(*effects.shadow_move) if effects.shadow else 0.0, effects.glow_size * 2.0, effects.soft * 2.0) + 4.0 * point
    area = rect.adjusted(-margin, -margin, margin, margin)
    body, d = layer(area, draw, density)
    if effects.soft > 0.05 * point:
        around = _with_alpha(body, _OPPOSITE).convertToFormat(QImage.Format.Format_ARGB32_Premultiplied)
        around = blurred(_spread(around, effects.soft * 0.76 * d), effects.soft * 0.9 * d)
        body = _masked(body, _with_alpha(around, _OPPOSITE))
    painter.save()
    painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
    if effects.shadow is not None:
        shade = blurred(_tinted(body, effects.shadow), effects.shadow_blur * 1.2 * d)
        painter.drawImage(area.translated(*effects.shadow_move), shade)
    if effects.glow is not None and effects.glow_size > 0.05 * point:
        halo = blurred(_spread(body, effects.glow_size * 0.52 * d), effects.glow_size * 0.55 * d)
        painter.drawImage(area, _tinted(halo, effects.glow))
    if effects.reflection:
        mirror = body.flipped(Qt.Orientation.Vertical) if hasattr(body, "flipped") else body.mirrored(False, True)
        fade = QImage(mirror.size(), QImage.Format.Format_ARGB32_Premultiplied)
        fade.fill(0)
        p = QPainter(fade)
        top = margin * d
        run = QLinearGradient(QPointF(0, top), QPointF(0, top + max(1.0, rect.height() * effects.reflection_part * d)))
        run.setColorAt(0.0, QColor(0, 0, 0, round(255 * effects.reflection)))
        run.setColorAt(1.0, QColor(0, 0, 0, 0))
        p.fillRect(QRectF(0, top, fade.width(), max(1.0, rect.height() * effects.reflection_part * d)), run)
        p.end()
        painter.drawImage(area.translated(0.0, rect.height()), _masked(mirror, fade))
    if effects.soft > 0.05 * point:
        painter.drawImage(area, body)
    painter.restore()
    return effects.soft > 0.05 * point


def effects_of(el: dict[str, Any], turn: float) -> Effects:
    """The effects as they are written to the file, so that PowerPoint shows the same."""
    shadow, move = None, (0.0, 0.0)
    if el.get("shadow"):
        shadow, move = QColor(0, 0, 0, 97), (2.08, 2.08)
    elif str(el.get("preset_shadow") or "").strip():
        shadow, move = QColor(str(el.get("preset_shadow_color") or "") or "#000000"), (2.12, 2.12)
        shadow = shadow if shadow.isValid() else QColor("#000000")
        shadow.setAlpha(115)
    glow = QColor(str(el.get("glow_color") or "")) if str(el.get("glow_color") or "").strip() else None
    if glow is not None and glow.isValid():
        glow.setAlpha(153)
    else:
        glow = None
    # PowerPoint gives words without a box a shadow, but no glow, mirror or soft edge
    solid = bool(el.get("fill_color") or el.get("stroke_color") or el.get("fill_pattern") or el.get("fill_image_name") or el.get("kind") == "image")
    a = math.radians(-turn)  # the light keeps its side when the object turns
    return Effects(
        shadow=shadow,
        shadow_blur=5.0 if el.get("shadow") else 0.0,
        shadow_move=(move[0] * math.cos(a) - move[1] * math.sin(a), move[0] * math.sin(a) + move[1] * math.cos(a)),
        glow=glow,
        glow_size=float(el.get("glow_radius_pt", 0.0) or 0.0) if glow is not None and solid else 0.0,
        reflection=0.52 if el.get("reflection") and solid else 0.0,
        soft=float(el.get("soft_edge_pt", 0.0) or 0.0) if solid else 0.0,
    )
