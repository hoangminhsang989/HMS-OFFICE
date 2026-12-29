"""Offline generator producing multi-resolution .ico, branding SVGs & Inno Setup BMPs for HMS-OFICE."""

from __future__ import annotations

import io
import os
from pathlib import Path
import struct
import sys

from PIL import Image
from PySide6.QtCore import QByteArray, QRectF, Qt
from PySide6.QtGui import QGuiApplication, QImage, QPainter
from PySide6.QtSvg import QSvgRenderer

REPO_ROOT = Path(__file__).resolve().parents[1]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from hms_office.branding import APP_SPECS, AppBrandSpec  # noqa: E402

APP_ICO_SIZES: tuple[int, ...] = (16, 20, 24, 32, 40, 48, 64, 128, 256)
FILETYPE_ICO_SIZES: tuple[int, ...] = (16, 24, 32, 48, 64, 128, 256)

# Pure geometric path strokes inside 0..10 x 0..14 viewBox (zero <text> dependency)
_GLYPHS: dict[str, str] = {
    "H": '<path d="M1.8 1.5 V12.5 M8.2 1.5 V12.5 M1.8 7.0 H8.2" fill="none" stroke="#FFFFFF" stroke-width="2.2" stroke-linecap="round"/>',
    "W": '<path d="M1.2 1.5 L3.1 12.5 L5.0 5.5 L6.9 12.5 L8.8 1.5" fill="none" stroke="#FFFFFF" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/>',
    "E": '<path d="M8.0 1.8 H2.2 V12.2 H8.0 M2.2 7.0 H6.8" fill="none" stroke="#FFFFFF" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"/>',
    "P": '<path d="M2.2 12.5 V1.8 H6.4 C8.6 1.8 8.6 7.2 6.4 7.2 H2.2" fill="none" stroke="#FFFFFF" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"/>',
    "O": '<rect x="1.8" y="1.8" width="6.4" height="10.4" rx="3.2" fill="none" stroke="#FFFFFF" stroke-width="2.1"/>',
    "A": '<path d="M1.5 12.5 L5.0 1.5 L8.5 12.5 M2.6 8.8 H7.4" fill="none" stroke="#FFFFFF" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"/>',
    "B": '<path d="M2.0 1.5 V12.5 H6.2 C8.5 12.5 8.5 7.0 6.0 7.0 H2.0 M6.0 7.0 C8.2 7.0 8.2 1.5 6.0 1.5 H2.0" fill="none" stroke="#FFFFFF" stroke-width="2.0" stroke-linecap="round" stroke-linejoin="round"/>',
    "N": '<path d="M2.0 12.5 V1.5 L8.0 12.5 V1.5" fill="none" stroke="#FFFFFF" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"/>',
    "D": '<path d="M2.0 1.5 V12.5 H5.0 C8.4 12.5 8.4 1.5 5.0 1.5 Z" fill="none" stroke="#FFFFFF" stroke-width="2.0" stroke-linejoin="round"/>',
    "X": '<path d="M1.5 1.5 L8.5 12.5 M8.5 1.5 L1.5 12.5" fill="none" stroke="#FFFFFF" stroke-width="2.1" stroke-linecap="round"/>',
    "T": '<path d="M1.2 1.8 H8.8 M5.0 1.8 V12.5" fill="none" stroke="#FFFFFF" stroke-width="2.1" stroke-linecap="round"/>',
    "C": '<path d="M8.2 3.2 C7.2 1.4 2.0 1.4 2.0 7.0 C2.0 12.6 7.2 12.6 8.2 10.8" fill="none" stroke="#FFFFFF" stroke-width="2.1" stroke-linecap="round"/>',
    "R": '<path d="M2.0 12.5 V1.8 H6.2 C8.4 1.8 8.4 7.0 6.0 7.0 H2.0 M5.2 7.0 L8.4 12.5" fill="none" stroke="#FFFFFF" stroke-width="2.0" stroke-linecap="round" stroke-linejoin="round"/>',
    "F": '<path d="M8.0 1.8 H2.2 V12.5 M2.2 7.0 H6.8" fill="none" stroke="#FFFFFF" stroke-width="2.1" stroke-linecap="round"/>',
    "S": '<path d="M8.0 3.2 C7.6 1.5 2.0 1.5 2.0 4.2 C2.0 6.8 8.0 6.8 8.0 9.8 C8.0 12.5 2.0 12.5 1.8 10.6" fill="none" stroke="#FFFFFF" stroke-width="2.0" stroke-linecap="round"/>',
    "I": '<path d="M2.6 1.8 H7.4 M5.0 1.8 V12.2 M2.6 12.2 H7.4" fill="none" stroke="#FFFFFF" stroke-width="2.0" stroke-linecap="round"/>',
    "M": '<path d="M1.5 12.5 V1.5 L5.0 8.0 L8.5 1.5 V12.5" fill="none" stroke="#FFFFFF" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/>',
    "L": '<path d="M2.2 1.5 V12.5 H8.2" fill="none" stroke="#FFFFFF" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"/>',
    "V": '<path d="M1.5 1.5 L5.0 12.5 L8.5 1.5" fill="none" stroke="#FFFFFF" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"/>',
    "K": '<path d="M2.0 1.5 V12.5 M8.2 1.5 L2.4 7.0 L8.4 12.5" fill="none" stroke="#FFFFFF" stroke-width="2.0" stroke-linecap="round" stroke-linejoin="round"/>',
    "G": '<path d="M8.2 3.4 C7.0 1.4 2.0 1.6 2.0 7.0 C2.0 12.5 8.2 12.6 8.2 8.2 V7.0 H5.2" fill="none" stroke="#FFFFFF" stroke-width="2.0" stroke-linecap="round" stroke-linejoin="round"/>',
    "Q": '<rect x="1.8" y="1.8" width="6.4" height="10.0" rx="3.2" fill="none" stroke="#FFFFFF" stroke-width="2.0"/><path d="M5.8 9.2 L8.6 12.6" stroke="#FFFFFF" stroke-width="2.0" stroke-linecap="round"/>',
    "U": '<path d="M2.0 1.5 V9.0 C2.0 12.8 8.0 12.8 8.0 9.0 V1.5" fill="none" stroke="#FFFFFF" stroke-width="2.0" stroke-linecap="round"/>',
}


def _motif_svg(app_key: str, accent: str, dark: str, tint: str) -> str:
    if app_key == "esuite":
        return (
            '<rect x="76" y="42" width="144" height="172" rx="18" fill="#1F2937"/>'
            '<rect x="92" y="58" width="52" height="52" rx="10" fill="#0F766E"/>'
            '<rect x="152" y="58" width="52" height="52" rx="10" fill="#4338CA"/>'
            '<rect x="92" y="118" width="52" height="52" rx="10" fill="#D6246E"/>'
            '<rect x="152" y="118" width="52" height="52" rx="10" fill="#C8480A"/>'
            '<rect x="92" y="178" width="112" height="20" rx="6" fill="#4D7C0F"/>'
        )
    if app_key == "edoc":
        return (
            f'<rect x="74" y="34" width="148" height="188" rx="14" fill="{tint}" stroke="{accent}" stroke-width="6"/>'
            f'<path d="M104 72 H194 M104 102 H194 M104 132 H194 M104 162 H174 M104 192 H158" stroke="{accent}" stroke-width="10" stroke-linecap="round"/>'
        )
    if app_key == "ecell":
        return (
            f'<rect x="74" y="34" width="148" height="188" rx="14" fill="{tint}" stroke="{accent}" stroke-width="6"/>'
            f'<line x1="74" y1="88" x2="222" y2="88" stroke="{accent}" stroke-width="6"/>'
            f'<line x1="74" y1="136" x2="222" y2="136" stroke="{accent}" stroke-width="6"/>'
            f'<line x1="138" y1="34" x2="138" y2="222" stroke="{accent}" stroke-width="6"/>'
        )
    if app_key == "eshow":
        return (
            f'<circle cx="152" cy="128" r="78" fill="{tint}" stroke="{accent}" stroke-width="8"/>'
            f'<path d="M152 128 L152 50 A78 78 0 0 1 230 128 Z" fill="{accent}"/>'
            f'<path d="M152 128 L230 128 A78 78 0 0 1 180 201 Z" fill="{dark}"/>'
        )
    if app_key == "email":
        return (
            f'<rect x="70" y="64" width="156" height="128" rx="14" fill="{tint}" stroke="{accent}" stroke-width="7"/>'
            f'<path d="M76 74 L148 134 L220 74" fill="none" stroke="{accent}" stroke-width="8" stroke-linejoin="round"/>'
        )
    if app_key == "edata":
        return (
            f'<path d="M88 64 C88 46 212 46 212 64 V192 C212 210 88 210 88 192 Z" fill="{tint}" stroke="{accent}" stroke-width="7"/>'
            f'<ellipse cx="150" cy="64" rx="62" ry="18" fill="{accent}"/>'
            f'<path d="M88 112 C88 128 212 128 212 112 M88 152 C88 168 212 168 212 152" fill="none" stroke="{accent}" stroke-width="6"/>'
        )
    if app_key == "eprint":
        return (
            f'<rect x="86" y="42" width="136" height="172" rx="10" fill="{tint}" stroke="{accent}" stroke-width="7"/>'
            f'<rect x="108" y="66" width="92" height="58" rx="6" fill="{accent}"/>'
            f'<path d="M108 148 H200 M108 176 H176" stroke="{dark}" stroke-width="10" stroke-linecap="round"/>'
        )
    if app_key == "epdf":
        return (
            f'<path d="M80 34 H176 L220 78 V212 C220 218 215 222 208 222 H80 C74 222 70 218 70 212 V44 C70 38 74 34 80 34 Z" fill="{tint}" stroke="{accent}" stroke-width="7"/>'
            f'<path d="M176 34 V78 H220" fill="none" stroke="{accent}" stroke-width="7" stroke-linejoin="round"/>'
            f'<path d="M110 158 C126 112 150 96 172 122 C188 140 162 166 130 164 C112 162 104 178 118 190" fill="none" stroke="{dark}" stroke-width="10" stroke-linecap="round"/>'
        )
    # enote
    return (
        f'<rect x="78" y="36" width="142" height="184" rx="14" fill="{tint}" stroke="{accent}" stroke-width="7"/>'
        f'<rect x="200" y="54" width="26" height="34" rx="5" fill="{accent}"/>'
        f'<rect x="200" y="102" width="26" height="34" rx="5" fill="{dark}"/>'
        f'<rect x="200" y="150" width="26" height="34" rx="5" fill="{accent}"/>'
        f'<path d="M104 82 H182 M104 118 H182 M104 154 H166" stroke="{accent}" stroke-width="9" stroke-linecap="round"/>'
    )


def app_logo_svg(spec: AppBrandSpec) -> str:
    motif = _motif_svg(spec.key, spec.accent, spec.accent_dark, spec.accent_tint)
    if len(spec.monogram) >= 2:
        badge_glyph = _vector_label_svg(spec.monogram, 76.0, 124.0, scale=3.1)
    else:
        glyph = _GLYPHS.get(spec.monogram.upper(), _GLYPHS["H"])
        badge_glyph = f'<g transform="translate(46,84) scale(5.8,5.8)">{glyph}</g>'
    return (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 256 256">'
        '<defs><linearGradient id="bgGrad" x1="0" y1="0" x2="1" y2="1">'
        f'<stop offset="0%" stop-color="{spec.accent}"/>'
        f'<stop offset="100%" stop-color="{spec.accent_dark}"/>'
        "</linearGradient></defs>"
        f"{motif}"
        '<rect x="20" y="68" width="112" height="112" rx="22" fill="url(#bgGrad)" stroke="#FFFFFF" stroke-width="4"/>'
        f"{badge_glyph}"
        "</svg>"
    )


def _vector_label_svg(label: str, cx: float, cy: float, scale: float = 1.45) -> str:
    step = 13.0 * scale
    total_w = max(0, len(label) - 1) * step + 10.0 * scale
    sx = cx - total_w * 0.5
    ty = cy - 7.0 * scale
    parts = []
    for idx, ch in enumerate(label.upper()):
        g = _GLYPHS.get(ch, _GLYPHS["D"])
        parts.append(f'<g transform="translate({sx + idx * step:.1f},{ty:.1f}) scale({scale:.2f})">{g}</g>')
    return "".join(parts)


def filetype_svg(ext_label: str, primary: str, badge: str) -> str:
    label_svg = _vector_label_svg(ext_label[:4], 128.0, 74.0, scale=1.55)
    return (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 256 256">'
        '<path d="M44 18 H164 L212 66 V232 C212 238 207 242 200 242 H44 C37 242 32 238 32 232 V30 C32 23 37 18 44 18 Z" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="5"/>'
        '<path d="M164 18 V58 C164 63 168 66 174 66 H212 Z" fill="#E2E8F0"/>'
        f'<rect x="46" y="44" width="136" height="58" rx="12" fill="{primary}"/>'
        f"{label_svg}"
        f'<path d="M62 134 H194 M62 162 H194 M62 190 H164" stroke="{badge}" stroke-width="10" stroke-linecap="round" stroke-opacity="0.78"/>'
        "</svg>"
    )


def render_svg_to_image(svg_text: str, size: int) -> Image.Image:
    renderer = QSvgRenderer(QByteArray(svg_text.encode("utf-8")))
    qimg = QImage(size, size, QImage.Format.Format_RGBA8888)
    qimg.fill(Qt.GlobalColor.transparent)
    painter = QPainter(qimg)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    renderer.render(painter, QRectF(0, 0, size, size))
    painter.end()
    raw = bytes(qimg.bits())
    return Image.frombuffer("RGBA", (size, size), raw, "raw", "RGBA", 0, 1).copy()


def write_ico(svg_text: str, dest: Path, sizes: tuple[int, ...]) -> None:
    dest.parent.mkdir(parents=True, exist_ok=True)
    imgs = [render_svg_to_image(svg_text, s) for s in sizes]
    entries: list[tuple[int, int, bytes]] = []
    for im, s in zip(imgs, sizes):
        buf = io.BytesIO()
        im.save(buf, format="PNG")
        entries.append((s, s, buf.getvalue()))
    header = struct.pack("<HHH", 0, 1, len(entries))
    offset = 6 + 16 * len(entries)
    dir_bytes = bytearray()
    payload = bytearray()
    for w, h, png_bytes in entries:
        bw = 0 if w >= 256 else w
        bh = 0 if h >= 256 else h
        dir_bytes.extend(struct.pack("<BBBBHHII", bw, bh, 0, 0, 1, 32, len(png_bytes), offset))
        payload.extend(png_bytes)
        offset += len(png_bytes)
    dest.write_bytes(header + bytes(dir_bytes) + bytes(payload))


def hero_banner_svg() -> str:
    tiles = []
    n = max(1, len(APP_SPECS))
    tile_w = 42 if n >= 9 else 46
    step = 50 if n >= 9 else 56
    total_w = (n - 1) * step + tile_w
    start_x = max(10, (480 - total_w) // 2)
    ty = (96 - tile_w) // 2
    for idx, spec in enumerate(APP_SPECS):
        x = start_x + idx * step
        cx = x + tile_w * 0.5
        cy = ty + tile_w * 0.5
        if len(spec.monogram) >= 2:
            glyph_svg = _vector_label_svg(spec.monogram, cx, cy, scale=1.25 if n >= 9 else 1.4)
        else:
            glyph = _GLYPHS.get(spec.monogram.upper(), _GLYPHS["H"])
            glyph_svg = f'<g transform="translate({x + 11},{ty + 8}) scale(2.0,2.0)">{glyph}</g>'
        tiles.append(
            f'<rect x="{x}" y="{ty}" width="{tile_w}" height="{tile_w}" rx="9" fill="{spec.accent}" stroke="#FFFFFF" stroke-width="2" stroke-opacity="0.85"/>'
            f"{glyph_svg}"
        )
    return (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 480 96">'
        '<defs><linearGradient id="suiteHero" x1="0" y1="0" x2="1" y2="1">'
        '<stop offset="0%" stop-color="#111827"/>'
        '<stop offset="50%" stop-color="#1F2937"/>'
        '<stop offset="100%" stop-color="#374151"/>'
        "</linearGradient></defs>"
        '<rect x="0" y="0" width="480" height="96" rx="10" fill="url(#suiteHero)"/>'
        + "".join(tiles)
        + "</svg>"
    )


def write_wizard_bmps(out_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    # 164x314 sidebar BMP
    sidebar = Image.new("RGB", (164, 314), (31, 41, 55))
    for y in range(314):
        r = int(55 - 38 * (y / 314))
        g = int(24 + 41 * (1 - y / 314))
        b = int(39 + 42 * (1 - y / 314))
        for x in range(164):
            sidebar.putpixel((x, y), (r, g, b))
    logo = render_svg_to_image(app_logo_svg(APP_SPECS[0]), 96)
    sidebar.paste(logo, (34, 48), logo.convert("RGBA"))
    sidebar.save(out_dir / "wizard_sidebar.bmp", format="BMP")

    # 55x55 small wizard icon BMP
    small_logo = render_svg_to_image(app_logo_svg(APP_SPECS[0]), 55).convert("RGBA")
    small = Image.new("RGB", (55, 55), (255, 255, 255))
    small.paste(small_logo, (0, 0), small_logo)
    small.save(out_dir / "wizard_small.bmp", format="BMP")


def build_all(root: Path = REPO_ROOT) -> dict[str, int]:
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    _app = QGuiApplication.instance() or QGuiApplication([])
    icons_dir = root / "resources" / "icons"
    ft_dir = icons_dir / "filetypes"
    brand_dir = root / "resources" / "branding"
    icons_dir.mkdir(parents=True, exist_ok=True)
    ft_dir.mkdir(parents=True, exist_ok=True)
    brand_dir.mkdir(parents=True, exist_ok=True)

    for stale in ("hms_ofice.ico", "hms_werd.ico", "hms_ppoint.ico", "hms_outlok.ico", "hms_axess.ico", "hms_publi.ico", "hms_onote.ico"):
        (icons_dir / stale).unlink(missing_ok=True)
    for stale_svg in ("ofice.svg", "werd.svg", "ppoint.svg", "outlok.svg", "axess.svg", "publi.svg", "onote.svg", "hms_ofice_hero.svg"):
        (brand_dir / stale_svg).unlink(missing_ok=True)

    app_count = 0
    ft_count = 0
    for spec in APP_SPECS:
        svg = app_logo_svg(spec)
        (brand_dir / f"{spec.key}.svg").write_text(svg, encoding="utf-8")
        write_ico(svg, icons_dir / spec.icon_filename, APP_ICO_SIZES)
        app_count += 1
        for ext in spec.extensions:
            clean = ext.lstrip(".").upper()
            write_ico(filetype_svg(clean, spec.accent, spec.accent_dark), ft_dir / f"hms_{clean.lower()}.ico", FILETYPE_ICO_SIZES)
            ft_count += 1

    ecell_orig_ico = Path(__file__).resolve().parents[1] / "ecell" / "resources" / "icons" / "hms_ecell.ico"
    if ecell_orig_ico.is_file():
        (icons_dir / "hms_ecell.ico").write_bytes(ecell_orig_ico.read_bytes())

    (brand_dir / "hms_esuite_hero.svg").write_text(hero_banner_svg(), encoding="utf-8")
    write_wizard_bmps(brand_dir)
    return {"app_icons": app_count, "filetype_icons": ft_count}


if __name__ == "__main__":
    print(build_all())
