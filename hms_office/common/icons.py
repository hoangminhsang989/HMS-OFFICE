"""Theme-aware HiDPI vector SVG icon engine and brand icon loader for HMS-OFICE."""

from __future__ import annotations

from collections import OrderedDict
from functools import lru_cache
import math
from pathlib import Path
import re

from PySide6.QtCore import QByteArray, QRectF, Qt
from PySide6.QtGui import QColor, QGuiApplication, QIcon, QPainter, QPixmap
from PySide6.QtSvg import QSvgRenderer

from hms_office.branding import get_app_spec
from hms_office.common.runtime_paths import resolve_resource_path
from hms_office.common.theme import OfficeThemePalette, build_palette

_SAFE_KEY_RE = re.compile(r"^[a-z0-9_]+$")
_ICON_CACHE: OrderedDict[tuple[str, str, str, bool, int], QIcon] = OrderedDict()
_MAX_CACHE = 2048

_FALLBACK_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">'
    '<rect x="3" y="3" width="18" height="18" rx="4" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
    '<path d="M8 8.5 H16 M8 12 H16 M8 15.5 H13" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round"/>'
    "</svg>"
)


@lru_cache(maxsize=1)
def _commands_dir() -> Path:
    found = resolve_resource_path("resources/icons/commands")
    if found is not None and found.is_dir():
        return found
    return Path(__file__).resolve().parents[2] / "resources" / "icons" / "commands"


@lru_cache(maxsize=256)
def _read_svg(path_str: str) -> str:
    return Path(path_str).read_text(encoding="utf-8")


def clear_icon_cache() -> None:
    _ICON_CACHE.clear()
    _read_svg.cache_clear()
    _commands_dir.cache_clear()


def _resolve_tokens(pal: OfficeThemePalette) -> dict[str, str]:
    if pal.is_dark:
        return {
            "{{FG}}": "#F1F5F9",
            "{{MUTED}}": "#94A3B8",
            "{{ACCENT}}": QColor(pal.accent_hover).lighter(125).name(),
            "{{BLUE}}": "#60A5FA",
            "{{GOLD}}": "#FBBF24",
            "{{DANGER}}": "#F87171",
            "{{SURFACE}}": "#2B2D31",
            "{{TINT}}": pal.accent_tint,
            "{{BLUE_TINT}}": "#1E3A5F",
            "{{GOLD_TINT}}": "#4A3A12",
            "{{DANGER_TINT}}": "#4C2226",
        }
    return {
        "{{FG}}": "#24292F",
        "{{MUTED}}": "#64748B",
        "{{ACCENT}}": pal.accent,
        "{{BLUE}}": "#185ABD",
        "{{GOLD}}": "#D97706",
        "{{DANGER}}": "#C42B1C",
        "{{SURFACE}}": "#FFFFFF",
        "{{TINT}}": pal.accent_tint,
        "{{BLUE_TINT}}": "#DBEAFE",
        "{{GOLD_TINT}}": "#FEF3C7",
        "{{DANGER_TINT}}": "#FEE2E2",
    }


def screen_scales() -> tuple[float, ...]:
    """1 and 2, and the scale of every screen; a picture drawn for another scale is blurred."""
    found = {1.0, 2.0}
    if QGuiApplication.instance() is not None:
        found.update(round(s.devicePixelRatio(), 4) for s in QGuiApplication.screens())
    return tuple(sorted(found))


def render_svg_pixmap(svg_text: str, width: int, height: int | None = None, dpr: float = 1) -> QPixmap:
    h = height or width
    pm = QPixmap(math.ceil(width * dpr), math.ceil(h * dpr))
    pm.setDevicePixelRatio(float(dpr))
    pm.fill(Qt.GlobalColor.transparent)
    renderer = QSvgRenderer(QByteArray(svg_text.encode("utf-8")))
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    renderer.render(p, QRectF(0, 0, width, h))
    p.end()
    return pm


def render_command_icon(
    icon_key: str,
    palette: OfficeThemePalette | None = None,
    *,
    size: int = 20,
    on_header: bool = False,
) -> QIcon:
    if icon_key.startswith("app:"):
        return load_app_icon(icon_key[4:])
    pal = palette or build_palette("esuite", "colorful")
    key = icon_key.strip().lower()
    cache_key = (key, pal.app_key, pal.name, on_header, size)
    cached = _ICON_CACHE.get(cache_key)
    if cached is not None:
        _ICON_CACHE.move_to_end(cache_key)
        return cached

    svg_text = _FALLBACK_SVG
    if key and _SAFE_KEY_RE.fullmatch(key):
        cand = _commands_dir() / f"{key}.svg"
        if cand.is_file():
            svg_text = _read_svg(str(cand))

    tokens = _resolve_tokens(pal)
    if on_header and pal.name == "colorful":
        tokens["{{FG}}"] = "#FFFFFF"
        tokens["{{ACCENT}}"] = "#FFFFFF"
        tokens["{{MUTED}}"] = "#E2E8F0"
        tokens["{{BLUE}}"] = "#DBEAFE"
        tokens["{{GOLD}}"] = "#FDE68A"
        tokens["{{DANGER}}"] = "#FFFFFF"
        tokens["{{SURFACE}}"] = pal.accent_dark
        for tint in ("{{TINT}}", "{{BLUE_TINT}}", "{{GOLD_TINT}}", "{{DANGER_TINT}}"):
            tokens[tint] = pal.accent_dark

    for k, v in tokens.items():
        svg_text = svg_text.replace(k, v)

    icon = QIcon()
    for dpr in screen_scales():
        icon.addPixmap(render_svg_pixmap(svg_text, size, size, dpr=dpr))

    _ICON_CACHE[cache_key] = icon
    if len(_ICON_CACHE) > _MAX_CACHE:
        _ICON_CACHE.popitem(last=False)
    return icon


def load_app_icon(app_key: str) -> QIcon:
    spec = get_app_spec(app_key)
    ico = resolve_resource_path(f"resources/icons/{spec.icon_filename}")
    if ico is not None and ico.is_file():
        return QIcon(str(ico))
    svg = resolve_resource_path(f"resources/branding/{spec.key}.svg")
    if svg is not None and svg.is_file():
        icon = QIcon()
        txt = _read_svg(str(svg))
        for sz in (16, 24, 32, 48):
            icon.addPixmap(render_svg_pixmap(txt, sz, sz, dpr=1))
        return icon
    return render_command_icon("new_doc", build_palette(app_key, "colorful"), size=24)


def load_branding_pixmap(filename: str, width: int, height: int | None = None) -> QPixmap | None:
    clean = filename.strip().lstrip("/\\")
    if not clean or ".." in clean:
        return None
    cand = resolve_resource_path(f"resources/branding/{clean}")
    if cand is None or not cand.is_file():
        return None
    if cand.suffix.lower() == ".svg":
        return render_svg_pixmap(_read_svg(str(cand)), width, height or width, dpr=2)
    pm = QPixmap(str(cand))
    if pm.isNull():
        return None
    return pm.scaled(width, height or width, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
