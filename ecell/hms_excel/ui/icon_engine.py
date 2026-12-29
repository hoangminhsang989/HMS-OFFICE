"""Theme-aware HiDPI Vector SVG icon loader and renderer for HMS-ECELL UI."""

from __future__ import annotations

from collections import OrderedDict
from functools import lru_cache
from pathlib import Path
import re
from typing import TYPE_CHECKING

from PySide6.QtCore import QByteArray, QRectF, Qt
from PySide6.QtGui import QIcon, QPainter, QPixmap

from hms_excel.spec_loader import resolve_resource_path

if TYPE_CHECKING:  # pragma: no cover
    from PySide6.QtWidgets import QLabel, QWidget

_COMMANDS_REL_DIR = "resources/icons/commands"
_BRANDING_REL_DIR = "resources/branding"
_SAFE_KEY_RE = re.compile(r"^[a-z0-9_]+$")

_INLINE_FALLBACK_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">'
    '<rect x="3" y="3" width="18" height="18" rx="4" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/>'
    '<path d="M8 8.5 H16 M8 12 H16 M8 15.5 H13" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round"/>'
    "</svg>"
)

_ICON_CACHE: OrderedDict[tuple[str, bool, int, int | None, str], QIcon] = OrderedDict()
_MAX_ICON_CACHE = 2048


@lru_cache(maxsize=1)
def _commands_dir() -> Path:
    found = resolve_resource_path(_COMMANDS_REL_DIR)
    if found is not None and found.is_dir():
        return found
    return Path(__file__).resolve().parents[2] / "resources" / "icons" / "commands"


@lru_cache(maxsize=1)
def _command_svg_map() -> dict[str, Path]:
    cdir = _commands_dir()
    if not cdir.is_dir():
        return {}
    return {p.stem.lower(): p for p in cdir.glob("*.svg")}


def branding_asset_path(filename: str) -> Path | None:
    """Resolve an asset file under ``resources/branding/`` (frozen or source tree)."""
    clean = filename.strip().lstrip("/\\")
    if not clean or ".." in clean or "/" in clean or "\\" in clean:
        return None
    found = resolve_resource_path(f"{_BRANDING_REL_DIR}/{clean}")
    if found is not None and found.is_file():
        return found
    local = Path(__file__).resolve().parents[2] / "resources" / "branding" / clean
    return local if local.is_file() else None


def svg_path_for_key(icon_key: str) -> Path | None:
    """Return the dedicated SVG file path for ``icon_key`` if present and safe."""
    key = icon_key.strip().lower()
    if not key or not _SAFE_KEY_RE.fullmatch(key):
        return None
    return _command_svg_map().get(key)


@lru_cache(maxsize=512)
def _read_svg_text(path_str: str) -> str:
    return Path(path_str).read_text(encoding="utf-8")


def clear_icon_cache() -> None:
    """Clear rendered ``QIcon`` and cached SVG text entries (e.g. on theme change)."""
    _ICON_CACHE.clear()
    _read_svg_text.cache_clear()
    _command_svg_map.cache_clear()
    _commands_dir.cache_clear()


def _resolve_tokens(
    *,
    light: bool,
    theme_name: str | None,
    indicator_rgb: int | None,
    icon_key: str,
) -> dict[str, str]:
    tname = (theme_name or "").strip().lower()
    if light and tname == "dark":
        tokens = {
            "{{FG}}": "#F1F5F9",
            "{{MUTED}}": "#94A3B8",
            "{{ACCENT}}": "#A5B4FC",
            "{{BLUE}}": "#60A5FA",
            "{{GOLD}}": "#FBBF24",
            "{{DANGER}}": "#F87171",
            "{{SURFACE}}": "#1E293B",
            "{{TINT}}": "#312E81",
            "{{BLUE_TINT}}": "#1E3A8A",
            "{{GOLD_TINT}}": "#78350F",
            "{{DANGER_TINT}}": "#7F1D1D",
        }
    elif light:
        tokens = {
            "{{FG}}": "#FFFFFF",
            "{{MUTED}}": "#E2E8F0",
            "{{ACCENT}}": "#C7D2FE",
            "{{BLUE}}": "#BAE6FD",
            "{{GOLD}}": "#FDE68A",
            "{{DANGER}}": "#FECACA",
            "{{SURFACE}}": "#3529A0",
            "{{TINT}}": "#4338CA",
            "{{BLUE_TINT}}": "#1D4ED8",
            "{{GOLD_TINT}}": "#B45309",
            "{{DANGER_TINT}}": "#B91C1C",
        }
    else:
        tokens = {
            "{{FG}}": "#24292F",
            "{{MUTED}}": "#64748B",
            "{{ACCENT}}": "#4338CA",
            "{{BLUE}}": "#185ABD",
            "{{GOLD}}": "#D97706",
            "{{DANGER}}": "#C42B1C",
            "{{SURFACE}}": "#FFFFFF",
            "{{TINT}}": "#E0E7FF",
            "{{BLUE_TINT}}": "#DBEAFE",
            "{{GOLD_TINT}}": "#FEF3C7",
            "{{DANGER_TINT}}": "#FEE2E2",
        }

    if indicator_rgb is not None:
        rgb = int(indicator_rgb) & 0xFFFFFF
        ind_hex = f"#{rgb:06X}"
    elif "fill_color" in icon_key.lower():
        ind_hex = "#FFE699"
    else:
        ind_hex = tokens["{{DANGER}}"]
    tokens["{{INDICATOR}}"] = ind_hex
    return tokens


def _substitute_tokens(svg_text: str, tokens: dict[str, str] | None) -> str:
    if not tokens:
        return svg_text
    out = svg_text
    for placeholder, val in tokens.items():
        if placeholder in out:
            out = out.replace(placeholder, val)
    return out


def _screen_scales() -> tuple[float, ...]:
    """1 and 2, and the scale of every screen; a picture drawn for another scale is blurred."""
    from PySide6.QtGui import QGuiApplication

    found = {1.0, 2.0}
    if QGuiApplication.instance() is not None:
        found.update(round(s.devicePixelRatio(), 4) for s in QGuiApplication.screens())
    return tuple(sorted(found))


def _render_renderer_pixmap(renderer: object, width: int, height: int, *, dpr: float) -> QPixmap:
    px_w = max(1, int(round(width * dpr)))
    px_h = max(1, int(round(height * dpr)))
    pm = QPixmap(px_w, px_h)
    pm.fill(Qt.GlobalColor.transparent)
    if dpr != 1.0:
        pm.setDevicePixelRatio(dpr)

    if renderer.isValid():  # type: ignore[attr-defined]
        painter = QPainter(pm)
        try:
            painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
            renderer.render(painter, QRectF(0.0, 0.0, float(width), float(height)))  # type: ignore[attr-defined]
        finally:
            if painter.isActive():
                painter.end()
    return pm


def render_svg_pixmap(
    svg_source: Path | str,
    width: int,
    height: int,
    *,
    dpr: float = 1.0,
    tokens: dict[str, str] | None = None,
) -> QPixmap:
    """Render an SVG file or raw SVG XML string cleanly at exact DPI scale."""
    from PySide6.QtSvg import QSvgRenderer

    raw_xml = _read_svg_text(str(svg_source)) if isinstance(svg_source, Path) else svg_source
    themed_xml = _substitute_tokens(raw_xml, tokens)
    renderer = QSvgRenderer(QByteArray(themed_xml.encode("utf-8")))
    return _render_renderer_pixmap(renderer, width, height, dpr=dpr)


def render_command_icon(
    icon_key: str,
    *,
    light: bool = False,
    size: int = 20,
    indicator_rgb: int | None = None,
    theme_name: str | None = None,
) -> QIcon:
    """Render a multi-DPR HiDPI Fluent SVG ``QIcon`` for ``icon_key``."""
    from PySide6.QtSvg import QSvgRenderer

    norm_key = (icon_key or "").strip().lower()
    norm_theme = (theme_name or "colorful").strip().lower()
    ind_norm = (int(indicator_rgb) & 0xFFFFFF) if indicator_rgb is not None else None
    cache_key = (norm_key, bool(light), int(size), ind_norm, norm_theme)
    cached = _ICON_CACHE.get(cache_key)
    if cached is not None:
        _ICON_CACHE.move_to_end(cache_key)
        return cached

    svg_path = svg_path_for_key(norm_key)
    if svg_path is None:
        fb_path = _commands_dir() / "_fallback.svg"
        svg_source: Path | str = fb_path if fb_path.is_file() else _INLINE_FALLBACK_SVG
    else:
        svg_source = svg_path

    tokens = _resolve_tokens(
        light=bool(light),
        theme_name=norm_theme,
        indicator_rgb=ind_norm,
        icon_key=norm_key,
    )
    raw_xml = _read_svg_text(str(svg_source)) if isinstance(svg_source, Path) else svg_source
    renderer = QSvgRenderer(QByteArray(_substitute_tokens(raw_xml, tokens).encode("utf-8")))

    icon = QIcon()
    # The Ribbon shows one picture at several sizes; drawing each size keeps the lines sharp.
    for px in (16, 18, 20, 32) if size == 20 else (size,):
        for dpr in _screen_scales():
            icon.addPixmap(_render_renderer_pixmap(renderer, px, px, dpr=dpr))

    while len(_ICON_CACHE) >= _MAX_ICON_CACHE:
        _ICON_CACHE.popitem(last=False)
    _ICON_CACHE[cache_key] = icon
    return icon


def create_hero_banner(
    title: str,
    subtitle: str,
    parent: QWidget,
    *,
    width: int = 480,
    height: int = 104,
    object_name: str = "hero_banner",
    title_pt: float = 11.5,
    right_margin: int = 136,
    render_pixmap: bool = True,
) -> QLabel:
    """Create a uniform-aspect HiDPI HMS-ECELL hero banner with crisp DirectWrite text overlay."""
    from PySide6.QtWidgets import QHBoxLayout, QLabel, QVBoxLayout

    banner = QLabel(parent)
    banner.setObjectName(object_name)
    banner.setFixedSize(width, height)
    if render_pixmap:
        hero_path = branding_asset_path("hms_ecell_hero.svg")
        if hero_path is not None:
            banner.setPixmap(render_svg_pixmap(hero_path, width, height, dpr=2.0))

    overlay = QHBoxLayout(banner)
    overlay.setContentsMargins(104, 16, right_margin, 16)
    txt_col = QVBoxLayout()
    txt_col.setSpacing(2)
    t_lbl = QLabel(title, banner)
    t_lbl.setStyleSheet(
        f"color: #FFFFFF; font-size: {title_pt:g}pt; font-weight: 700; background: transparent;"
    )
    s_lbl = QLabel(subtitle, banner)
    s_lbl.setStyleSheet("color: #C7D2FE; font-size: 8.5pt; background: transparent;")
    txt_col.addWidget(t_lbl)
    txt_col.addWidget(s_lbl)
    overlay.addLayout(txt_col, 1)
    return banner
