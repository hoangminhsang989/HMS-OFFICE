"""Offline generator compiling HMS-ECELL brand SVGs into .ico and Inno Setup .bmp files."""

from __future__ import annotations

import io
import struct
import sys
from pathlib import Path

from PIL import Image
from PySide6.QtCore import QByteArray, QRectF, Qt
from PySide6.QtGui import QGuiApplication, QImage, QPainter
from PySide6.QtSvg import QSvgRenderer

APP_ICO_SIZES: tuple[int, ...] = (16, 20, 24, 32, 40, 48, 64, 128, 256)
FILETYPE_ICO_SIZES: tuple[int, ...] = (16, 24, 32, 48, 64, 128, 256)

FILETYPE_SPECS: tuple[tuple[str, str, str, str, str], ...] = (
    ("hms_xlsx.ico", "XLSX", "#107C41", "#0B5E31", "grid"),
    ("hms_xlsm.ico", "XLSM", "#107C41", "#D97706", "macro"),
    ("hms_xltx.ico", "XLTX", "#0F766E", "#14B8A6", "template"),
    ("hms_xltm.ico", "XLTM", "#0F766E", "#D97706", "template_macro"),
    ("hms_xlsb.ico", "XLSB", "#065F46", "#059669", "binary"),
    ("hms_xls.ico", "XLS", "#2E6F4E", "#1F5137", "legacy"),
    ("hms_ods.ico", "ODS", "#185ABD", "#0E4296", "grid"),
    ("hms_csv.ico", "CSV", "#475569", "#107C41", "csv"),
)

# Normalized 10x14 geometric vector strokes (pure path glyphs, zero system font dependency)
_GLYPH_PATHS: dict[str, str] = {
    "X": '<path d="M1.5 1.5 L8.5 12.5 M8.5 1.5 L1.5 12.5" stroke="#FFFFFF" stroke-width="2.2" stroke-linecap="round"/>',
    "L": '<path d="M2 1.5 V12.5 H8.5" fill="none" stroke="#FFFFFF" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/>',
    "S": '<path d="M8.2 3.2 C7.8 1.5 2.0 1.3 2.0 4.2 C2.0 6.8 8.2 6.6 8.2 9.8 C8.2 12.7 2.0 12.7 1.8 10.8" fill="none" stroke="#FFFFFF" stroke-width="2.1" stroke-linecap="round"/>',
    "M": '<path d="M1.5 12.5 V1.5 L5.0 8.2 L8.5 1.5 V12.5" fill="none" stroke="#FFFFFF" stroke-width="2.0" stroke-linecap="round" stroke-linejoin="round"/>',
    "T": '<path d="M1.2 1.8 H8.8 M5.0 1.8 V12.5" fill="none" stroke="#FFFFFF" stroke-width="2.2" stroke-linecap="round"/>',
    "B": '<path d="M2 1.5 V12.5 H6.4 C8.6 12.5 8.6 7.0 6.2 7.0 H2 M6.0 7.0 C8.4 7.0 8.4 1.5 6.0 1.5 H2" fill="none" stroke="#FFFFFF" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"/>',
    "O": '<rect x="1.8" y="1.7" width="6.4" height="10.6" rx="3.2" fill="none" stroke="#FFFFFF" stroke-width="2.1"/>',
    "D": '<path d="M2 1.5 V12.5 H5.2 C8.5 12.5 8.5 1.5 5.2 1.5 Z" fill="none" stroke="#FFFFFF" stroke-width="2.1" stroke-linejoin="round"/>',
    "C": '<path d="M8.2 3.2 C7.2 1.4 2.0 1.4 2.0 7.0 C2.0 12.6 7.2 12.6 8.2 10.8" fill="none" stroke="#FFFFFF" stroke-width="2.2" stroke-linecap="round"/>',
    "V": '<path d="M1.5 1.5 L5.0 12.5 L8.5 1.5" fill="none" stroke="#FFFFFF" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/>',
}


def _vector_label_svg(label: str, cx: float, cy: float, scale: float = 1.48) -> str:
    step = 13.2 * scale
    total_w = (len(label) - 1) * step + 10.0 * scale
    start_x = cx - total_w * 0.5
    top_y = cy - 7.0 * scale
    parts = []
    for idx, ch in enumerate(label):
        glyph = _GLYPH_PATHS.get(ch, "")
        gx = start_x + idx * step
        parts.append(f'<g transform="translate({gx:.1f},{top_y:.1f}) scale({scale:.2f})">{glyph}</g>')
    return "".join(parts)


def _filetype_svg(ext_label: str, primary: str, badge_bg: str, motif: str) -> str:
    motif_svg = ""
    if motif in ("grid", "legacy"):
        motif_svg = (
            f'<rect x="74" y="138" width="108" height="62" rx="6" fill="{primary}" fill-opacity="0.12" stroke="{primary}" stroke-width="5"/>'
            f'<line x1="110" y1="138" x2="110" y2="200" stroke="{primary}" stroke-width="4"/>'
            f'<line x1="146" y1="138" x2="146" y2="200" stroke="{primary}" stroke-width="4"/>'
            f'<line x1="74" y1="168" x2="182" y2="168" stroke="{primary}" stroke-width="4"/>'
        )
    elif motif in ("macro", "template_macro"):
        motif_svg = (
            f'<rect x="74" y="140" width="66" height="58" rx="6" fill="{primary}" fill-opacity="0.12" stroke="{primary}" stroke-width="5"/>'
            f'<line x1="107" y1="140" x2="107" y2="198" stroke="{primary}" stroke-width="4"/>'
            f'<line x1="74" y1="169" x2="140" y2="169" stroke="{primary}" stroke-width="4"/>'
            f'<polygon points="168,132 146,168 164,168 154,204 186,160 166,160" fill="{badge_bg}"/>'
        )
    elif motif == "template":
        motif_svg = (
            f'<rect x="74" y="138" width="108" height="62" rx="6" fill="{primary}" fill-opacity="0.12" stroke="{primary}" stroke-width="5"/>'
            f'<rect x="74" y="138" width="108" height="18" rx="4" fill="{primary}" fill-opacity="0.28"/>'
            f'<line x1="128" y1="156" x2="128" y2="200" stroke="{primary}" stroke-width="4"/>'
        )
    elif motif == "binary":
        motif_svg = (
            f'<rect x="76" y="142" width="28" height="22" rx="4" fill="{primary}"/>'
            f'<rect x="114" y="142" width="28" height="22" rx="4" fill="{badge_bg}" fill-opacity="0.78"/>'
            f'<rect x="152" y="142" width="28" height="22" rx="4" fill="{primary}" fill-opacity="0.35"/>'
            f'<rect x="76" y="174" width="28" height="22" rx="4" fill="{primary}" fill-opacity="0.35"/>'
            f'<rect x="114" y="174" width="28" height="22" rx="4" fill="{primary}"/>'
            f'<rect x="152" y="174" width="28" height="22" rx="4" fill="{badge_bg}"/>'
        )
    elif motif == "csv":
        motif_svg = (
            f'<rect x="74" y="140" width="28" height="10" rx="4" fill="{primary}"/>'
            f'<rect x="112" y="140" width="28" height="10" rx="4" fill="{badge_bg}"/>'
            f'<rect x="150" y="140" width="28" height="10" rx="4" fill="{primary}" fill-opacity="0.6"/>'
            f'<rect x="74" y="162" width="28" height="10" rx="4" fill="{primary}" fill-opacity="0.6"/>'
            f'<rect x="112" y="162" width="28" height="10" rx="4" fill="{primary}"/>'
            f'<rect x="150" y="162" width="28" height="10" rx="4" fill="{badge_bg}"/>'
            f'<circle cx="90" cy="190" r="6" fill="{badge_bg}"/>'
            f'<path d="M94 190 Q96 202 84 206" fill="none" stroke="{badge_bg}" stroke-width="5" stroke-linecap="round"/>'
            f'<rect x="112" y="184" width="66" height="10" rx="4" fill="{primary}" fill-opacity="0.4"/>'
        )

    top_strip = (
        f'<rect x="44" y="18" width="136" height="14" rx="4" fill="{primary}" fill-opacity="0.18"/>'
        if "template" in motif
        else ""
    )
    label_paths = _vector_label_svg(ext_label, cx=122.0, cy=95.0, scale=1.52)

    return f'''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 256 256" width="256" height="256">
  <defs>
    <linearGradient id="ribbon" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="{primary}"/>
      <stop offset="100%" stop-color="{badge_bg}"/>
    </linearGradient>
  </defs>
  <!-- Document base shadow & folded page -->
  <rect x="48" y="24" width="168" height="214" rx="18" fill="#0F172A" fill-opacity="0.12"/>
  <path d="M44 18 H168 L212 62 V216 A18 18 0 0 1 194 234 H62 A18 18 0 0 1 44 216 Z" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="5"/>
  {top_strip}
  <!-- Folded corner triangle -->
  <path d="M168 18 V50 A12 12 0 0 0 180 62 H212 Z" fill="#E2E8F0"/>
  <path d="M168 18 V50 A12 12 0 0 0 180 62 H212" fill="none" stroke="#94A3B8" stroke-width="3"/>

  <!-- Colored HMS-ECELL extension banner -->
  <rect x="26" y="72" width="156" height="46" rx="10" fill="url(#ribbon)"/>
  <!-- Mini stylized H badge inside banner -->
  <rect x="36" y="81" width="28" height="28" rx="6" fill="#FFFFFF" fill-opacity="0.22"/>
  <path fill="#FFFFFF" d="M43 86 H47.5 V93 H52.5 V86 H57 V104 H52.5 V97 H47.5 V104 H43 Z"/>
  <!-- Pure vector extension characters -->
  {label_paths}

  <!-- Format-specific inner grid/motif -->
  {motif_svg}
</svg>'''


def _ensure_qt() -> QGuiApplication:
    app = QGuiApplication.instance()
    if isinstance(app, QGuiApplication):
        return app
    return QGuiApplication(sys.argv or ["build_brand_assets"])


def _render_svg_bytes_to_pil(svg_bytes: bytes, width: int, height: int, *, scale: int = 4) -> Image.Image:
    _ensure_qt()
    renderer = QSvgRenderer(QByteArray(svg_bytes))
    if not renderer.isValid():
        raise RuntimeError("Invalid SVG passed to _render_svg_bytes_to_pil")
    hi_w, hi_h = width * scale, height * scale
    qimg = QImage(hi_w, hi_h, QImage.Format.Format_RGBA8888)
    qimg.fill(Qt.GlobalColor.transparent)
    painter = QPainter(qimg)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
    renderer.render(painter, QRectF(0.0, 0.0, float(hi_w), float(hi_h)))
    painter.end()
    raw = bytes(qimg.constBits())
    im = Image.frombuffer("RGBA", (hi_w, hi_h), raw, "raw", "RGBA", 0, 1).copy()
    if scale != 1:
        im = im.resize((width, height), Image.Resampling.LANCZOS)
    return im


def _write_multi_size_ico(svg_bytes: bytes, sizes: tuple[int, ...], out_path: Path) -> None:
    frames: list[tuple[int, bytes]] = []
    for sz in sizes:
        im = _render_svg_bytes_to_pil(svg_bytes, sz, sz, scale=4 if sz <= 64 else 2)
        buf = io.BytesIO()
        im.save(buf, format="PNG", optimize=True)
        frames.append((sz, buf.getvalue()))

    header = struct.pack("<HHH", 0, 1, len(frames))
    offset = 6 + 16 * len(frames)
    entries = bytearray()
    payload = bytearray()
    for sz, png_bytes in frames:
        w_byte = 0 if sz >= 256 else sz
        h_byte = 0 if sz >= 256 else sz
        entries.extend(struct.pack("<BBBBHHII", w_byte, h_byte, 0, 0, 1, 32, len(png_bytes), offset))
        payload.extend(png_bytes)
        offset += len(png_bytes)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_bytes(header + bytes(entries) + bytes(payload))


def build_all_brand_assets(repo_root: Path | None = None) -> dict[str, Path]:
    root = repo_root or Path(__file__).resolve().parents[1]
    branding = root / "resources" / "branding"
    icons = root / "resources" / "icons"
    filetypes = icons / "filetypes"
    out: dict[str, Path] = {}

    mark_svg = (branding / "hms_ecell_mark.svg").read_bytes()
    app_ico = icons / "hms_ecell.ico"
    _write_multi_size_ico(mark_svg, APP_ICO_SIZES, app_ico)
    out["app_ico"] = app_ico

    for fname, label, primary, badge_bg, motif in FILETYPE_SPECS:
        ft_svg = _filetype_svg(label, primary, badge_bg, motif).encode("utf-8")
        ft_path = filetypes / fname
        _write_multi_size_ico(ft_svg, FILETYPE_ICO_SIZES, ft_path)
        out[fname] = ft_path

    side_im = _render_svg_bytes_to_pil((branding / "wizard_sidebar.svg").read_bytes(), 164, 314, scale=2)
    side_bmp = branding / "wizard_sidebar.bmp"
    side_im.convert("RGB").save(side_bmp, format="BMP")
    out["wizard_sidebar.bmp"] = side_bmp

    small_im = _render_svg_bytes_to_pil((branding / "wizard_small.svg").read_bytes(), 55, 55, scale=4)
    small_bmp = branding / "wizard_small.bmp"
    small_im.convert("RGB").save(small_bmp, format="BMP")
    out["wizard_small.bmp"] = small_bmp

    return out


if __name__ == "__main__":
    import os

    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    built = build_all_brand_assets()
    for k, p in built.items():
        print(f"BUILT {k}: {p} ({p.stat().st_size} B)")
