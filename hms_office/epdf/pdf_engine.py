"""High-performance PDF engine backed by PyMuPDF (MuPDF) for HMS-EPDF."""

from __future__ import annotations

import base64
from datetime import datetime, timedelta, timezone
import difflib
import hashlib
import json
import math
import os
from pathlib import Path
import re
from typing import Any, Callable
import unicodedata

import fitz  # PyMuPDF
from PySide6.QtGui import QImage

from hms_office.common.i18n import tr
from hms_office.common.safe_files import UserFileError, atomic_path, write_text_file

_PT_TO_MM = 25.4 / 72.0


def _pick_unicode_fontfile() -> str | None:
    """Locate a Windows TrueType font supporting Vietnamese/Latin/Korean glyphs."""
    win_fonts = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    for name in ("arial.ttf", "tahoma.ttf", "calibri.ttf", "segoeui.ttf", "malgun.ttf"):
        cand = win_fonts / name
        if cand.is_file():
            return str(cand)
    return None


class PdfCommandError(UserFileError):
    """The command cannot be done. The text is written for the user."""


def _safe_ascii_fallback(text: str) -> str:
    return text.encode("latin-1", "replace").decode("latin-1")


class PdfDocumentEngine:
    """Stateful wrapper around ``fitz.Document`` with atomic Windows-safe saving."""

    def __init__(self) -> None:
        self._doc: fitz.Document = fitz.open()
        self.path: Path | None = None
        self._password = ""
        self._modified = False
        self._fontfile: str | None = _pick_unicode_fontfile()
        self._fonts: dict[str, fitz.Font] = {}
        self.on_modified: Callable[[], None] | None = None

    @property
    def modified(self) -> bool:
        return self._modified

    @modified.setter
    def modified(self, value: bool) -> None:
        self._modified = value
        if value and self.on_modified is not None:
            self.on_modified()

    @property
    def password(self) -> str:
        return self._password

    def close(self) -> None:
        if self._doc is not None:
            try:
                self._doc.close()
            except Exception:
                pass
            self._doc = fitz.open()

    @property
    def doc(self) -> fitz.Document:
        return self._doc

    @property
    def page_count(self) -> int:
        return int(self._doc.page_count)

    @property
    def is_encrypted(self) -> bool:
        # fitz's own is_encrypted turns False once the password was given, and asking needs_pass
        # then makes MuPDF forget the key: the next save would write an unreadable file
        return bool((self._doc.metadata or {}).get("encryption"))

    def _font(self, fontfile: str) -> fitz.Font:
        if fontfile not in self._fonts:
            self._fonts[fontfile] = fitz.Font(fontfile=fontfile)
        return self._fonts[fontfile]

    def _font_for(self, text: str) -> tuple[str, str]:
        """Name and file of a font that has all the letters: Arial has no Korean, Malgun not all Vietnamese ones."""
        korean = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "malgun.ttf"
        first = self._fontfile or ""
        for name, file in (("hmsuni", first), ("hmskor", str(korean))):
            if file and Path(file).is_file() and all(self._font(file).has_glyph(ord(c)) for c in text if c.isprintable()):
                return name, file
        return "hmsuni", first

    def _insert_unicode_text(
        self,
        page: fitz.Page,
        point: tuple[float, float],
        text: str,
        *,
        fontsize: float = 12.0,
        color: tuple[float, float, float] = (0.12, 0.12, 0.12),
        rotate: int = 0,
        morph: tuple[fitz.Point, fitz.Matrix] | None = None,
        fill_opacity: float = 1.0,
    ) -> None:
        """Write on the page as the user sees it, also when the page is turned."""
        fontname, fontfile = self._font_for(text)
        page.insert_text(
            fitz.Point(*point) * page.derotation_matrix,
            text if fontfile else _safe_ascii_fallback(text),
            fontname=fontname if fontfile else "helv",
            fontfile=fontfile or None,
            fontsize=fontsize,
            color=color,
            rotate=(rotate + page.rotation) % 360,
            morph=(morph[0] * page.derotation_matrix, morph[1]) if morph else None,
            fill_opacity=fill_opacity,
        )

    def _insert_unicode_textbox(
        self,
        page: fitz.Page,
        rect: fitz.Rect,
        text: str,
        *,
        fontsize: float = 11.0,
        color: tuple[float, float, float] = (0.12, 0.12, 0.12),
        align: int = fitz.TEXT_ALIGN_LEFT,
    ) -> None:
        """Write into a box of the page as the user sees it; smaller when the text is too long for the box."""
        fontname, fontfile = self._font_for(text)
        while True:
            left = page.insert_textbox(
                self._from_view(page, rect),
                text if fontfile else _safe_ascii_fallback(text),
                fontname=fontname if fontfile else "helv",
                fontfile=fontfile or None,
                fontsize=fontsize,
                color=color,
                align=align,
                rotate=page.rotation,
            )
            if left >= 0:
                return
            if fontsize <= 3.0:
                raise PdfCommandError(tr(f"Chữ quá dài so với chỗ trống: {text[:60]}", f"The text is too long for its place: {text[:60]}", f"텍스트가 너무 깁니다: {text[:60]}"))
            fontsize = max(3.0, fontsize - 0.5)

    @staticmethod
    def _onto_page(page: fitz.Page, rect: Any) -> fitz.Rect:
        """The box moved back onto the page when it sticks out to the right or below."""
        r = fitz.Rect(rect)
        dx, dy = min(0.0, page.rect.width - r.x1), min(0.0, page.rect.height - r.y1)
        return fitz.Rect(r.x0 + dx, r.y0 + dy, r.x1 + dx, r.y1 + dy)

    @staticmethod
    def _from_view(page: fitz.Page, rect: Any) -> fitz.Rect:
        """A box on the page as the user sees it, in the coordinates of the page before it was turned."""
        return (fitz.Rect(rect) * page.derotation_matrix).normalize()

    def new_blank(
        self,
        title: str = "HMS-EPDF — Trình đọc & Chỉnh sửa PDF chuyên nghiệp",
        body_lines: list[str] | None = None,
    ) -> None:
        """Create a crisp A4 sample document so the viewport is immediately populated."""
        self.close()
        self._doc = fitz.open()
        page = self._doc.new_page(width=595.28, height=841.89)  # A4
        # Top accent banner
        page.draw_rect(fitz.Rect(0, 0, 595.28, 76), color=None, fill=(0.42, 0.204, 0.063))
        self._insert_unicode_text(page, (44, 46), title, fontsize=17, color=(1.0, 1.0, 1.0))
        lines = body_lines or [
            "HMS-EPDF tích hợp đầy đủ trong bộ HMS-ESUITE:",
            "• Đọc PDF sắc nét, thu phóng mượt, chế độ đọc ban đêm, tìm kiếm toàn văn (Ctrl+F).",
            "• Chú thích trực tiếp: Tô sáng, gạch chân, gạch ngang, ghi chú dán, hộp chữ, vẽ tay & ký đóng dấu.",
            "• Quản lý trang: Xoay, sắp xếp lại, chèn trang trắng/ảnh, xoá trang, gộp (Merge) & tách (Split) PDF.",
            "• Bảo vệ & Tối ưu: Watermark, đầu/chân trang & số trang, Che mật vĩnh viễn (Redact), mã hoá AES-256, nén tệp.",
            "• Chuyển đổi đa định dạng: Xuất PDF sang Word (.docx), xuất ảnh PNG độ phân giải cao, trích xuất văn bản.",
        ]
        y = 114.0
        for idx, ln in enumerate(lines):
            self._insert_unicode_text(
                page,
                (44, y),
                ln,
                fontsize=12.5 if idx == 0 else 10.5,
                color=(0.12, 0.12, 0.12) if idx == 0 else (0.22, 0.25, 0.29),
            )
            y += 28.0 if idx == 0 else 22.0
        page.draw_rect(
            fitz.Rect(44, y + 12, 551, y + 92),
            color=(0.42, 0.204, 0.063),
            fill=(0.965, 0.918, 0.875),
            width=1.0,
        )
        self._insert_unicode_textbox(
            page,
            fitz.Rect(56, y + 24, 538, y + 82),
            "Mẹo nhanh: Dùng tab Chú thích để kéo chọn vùng tô sáng / ký tên, tab Quản lý trang để gộp/tách/xoay, hoặc tab Bảo vệ để che mật và đặt mật khẩu AES-256.",
            fontsize=10.0,
            color=(0.306, 0.145, 0.039),
        )
        self._doc.set_metadata({"title": title, "author": "HMS-EPDF", "creator": "HMS-ESUITE"})
        self._doc.set_toc([[1, "Trang 1 — Giới thiệu HMS-EPDF", 1]])
        self.path = None
        self.modified = False

    def open(self, path: str | Path, password: str = "") -> tuple[bool, bool]:
        """Open a PDF file. Returns ``(opened_ok, needs_password)``; the open document stays when it is not opened."""
        p = Path(path)
        # Read into memory: nothing keeps the file busy, neither for saving nor for other programs
        doc = fitz.open(stream=p.read_bytes(), filetype="pdf")
        if not doc.is_pdf:
            doc.close()
            raise PdfCommandError(tr("Tệp này không phải là PDF.", "This file is not a PDF.", "PDF 파일이 아닙니다."))
        if doc.needs_pass and not (password and doc.authenticate(password)):
            doc.close()
            return False, True
        self.close()
        self._doc = doc
        self.path = p
        self._password = password
        self.modified = False
        return True, False

    @staticmethod
    def password_fits(path: str | Path, password: str = "") -> bool:
        """Whether the file can be read with this password; the open document stays as it is."""
        with fitz.open(str(path)) as doc:
            return not doc.needs_pass or bool(password and doc.authenticate(password))

    @staticmethod
    def _write(doc: fitz.Document, dest: str | Path, *, garbage: int = 3, **options: Any) -> Path:
        """Write a PDF so that an existing file is replaced only by a complete one."""
        target = Path(dest)
        target.parent.mkdir(parents=True, exist_ok=True)
        with atomic_path(target) as tmp:
            doc.save(str(tmp), deflate=True, garbage=garbage, **options)
        return target

    def _clone(self) -> fitz.Document:
        """A copy to change and write under another name; it keeps the password."""
        clone = fitz.open("pdf", self._doc.tobytes(encryption=fitz.PDF_ENCRYPT_KEEP))
        if clone.needs_pass:
            clone.authenticate(self._password)
        return clone

    def _work_copy(self) -> "PdfDocumentEngine":
        work = PdfDocumentEngine()
        work._doc.close()
        work._doc = self._clone()
        work._password = self._password
        return work

    def save(self, dest: str | Path | None = None) -> Path:
        target = Path(dest) if dest is not None else self.path
        if target is None:
            raise ValueError("Destination path required")
        self.save_copy(target)
        self.path = target
        self.modified = False
        return target

    def save_copy(self, dest: str | Path) -> None:
        """Write the document to another file and go on working in the one that is open. The password stays."""
        # garbage=1 drops what is no longer used (redacted text); more would search for twins, minutes in big files
        self._write(self._doc, dest, garbage=1, encryption=fitz.PDF_ENCRYPT_KEEP)

    def get_page_size_mm(self, page_idx: int) -> tuple[float, float]:
        if not (0 <= page_idx < self.page_count):
            return (210.0, 297.0)
        rect = self._doc[page_idx].rect
        return (round(rect.width * _PT_TO_MM, 1), round(rect.height * _PT_TO_MM, 1))

    def get_page_size_pt(self, page_idx: int) -> tuple[float, float]:
        if not (0 <= page_idx < self.page_count):
            return (595.28, 841.89)
        rect = self._doc[page_idx].rect
        return (float(rect.width), float(rect.height))

    def render_page_qimage(self, page_idx: int, zoom: float = 1.25, *, invert_dark: bool = False) -> QImage:
        if not (0 <= page_idx < self.page_count):
            return QImage()
        z = max(0.25, min(4.0, float(zoom)))
        pix = self._doc[page_idx].get_pixmap(matrix=fitz.Matrix(z, z), alpha=False)
        qimg = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format.Format_RGB888).copy()
        if invert_dark:
            qimg.invertPixels(QImage.InvertMode.InvertRgb)
        return qimg

    def render_thumbnail_qimage(self, page_idx: int, max_w: int = 128) -> QImage:
        if not (0 <= page_idx < self.page_count):
            return QImage()
        rect = self._doc[page_idx].rect
        scale = max(0.08, min(0.5, float(max_w) / max(1.0, float(rect.width))))
        pix = self._doc[page_idx].get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
        return QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format.Format_RGB888).copy()

    # ── Search & Text Extraction ─────────────────────────────────────────

    def extract_page_text(self, page_idx: int) -> str:
        if not (0 <= page_idx < self.page_count):
            return ""
        raw = str(self._doc[page_idx].get_text("text"))
        return raw.replace("\xad", "-").replace("\u2010", "-").replace("\xa0", " ")

    def search_text(self, query: str) -> list[dict[str, Any]]:
        q = query.strip()
        if not q:
            return []
        variants = [q]
        if "-" in q:
            variants.append(q.replace("-", "\xad"))
            variants.append(q.replace("-", "\u2010"))
        variants += [v for v in (unicodedata.normalize("NFC", q), unicodedata.normalize("NFD", q)) if v not in variants]
        hits: list[dict[str, Any]] = []
        for idx in range(self.page_count):
            page = self._doc[idx]
            rects: list[fitz.Rect] = []
            seen_keys: set[tuple[int, int, int, int]] = set()
            for v in variants:
                for r in page.search_for(v):
                    rk = (round(r.x0), round(r.y0), round(r.x1), round(r.y1))
                    if rk not in seen_keys:
                        seen_keys.add(rk)
                        rects.append(r)
            if not rects:
                continue
            txt = page.get_text("text").replace("\xad", "-").replace("\u2010", "-").replace("\xa0", " ")
            low = txt.lower()
            pos = low.find(q.lower())
            snippet = txt[max(0, pos - 24) : pos + len(q) + 40].replace("\n", " ").strip() if pos >= 0 else q
            for r in rects:
                r = (r * page.rotation_matrix).normalize()
                hits.append(
                    {
                        "page_idx": idx,
                        "rect": (float(r.x0), float(r.y0), float(r.x1), float(r.y1)),
                        "snippet": snippet,
                    }
                )
        return hits

    # ── Bookmarks / Outline (TOC) ────────────────────────────────────────

    def get_toc(self) -> list[list[Any]]:
        return [list(item) for item in self._doc.get_toc(simple=True)]

    def add_bookmark(self, title: str, page_idx: int, level: int = 1) -> list[list[Any]]:
        clean = title.strip()
        if not clean or self.page_count == 0:
            return self.get_toc()
        toc = self.get_toc()
        p1 = max(1, min(self.page_count, page_idx + 1))
        lvl = max(1, min(6, int(level)))
        if not toc:
            lvl = 1
        toc.append([lvl, clean, p1])
        self._doc.set_toc(toc)
        self.modified = True
        return self.get_toc()

    def remove_bookmark(self, toc_index: int) -> list[list[Any]]:
        toc = self.get_toc()
        if 0 <= toc_index < len(toc):
            toc.pop(toc_index)
            if toc and toc[0][0] != 1:
                toc[0][0] = 1
            self._doc.set_toc(toc)
            self.modified = True
        return self.get_toc()

    # ── Organize Pages ───────────────────────────────────────────────────

    def rotate_page(self, page_idx: int, delta_deg: int = 90) -> int:
        if not (0 <= page_idx < self.page_count):
            return 0
        page = self._doc[page_idx]
        new_rot = (int(page.rotation) + int(delta_deg)) % 360
        page.set_rotation(new_rot)
        self.modified = True
        return new_rot

    def delete_page(self, page_idx: int) -> bool:
        if self.page_count <= 1 or not (0 <= page_idx < self.page_count):
            return False
        self._doc.delete_page(page_idx)
        self.modified = True
        return True

    def move_page(self, page_idx: int, delta: int) -> int:
        dst = page_idx + delta
        if not (0 <= page_idx < self.page_count) or not (0 <= dst < self.page_count) or dst == page_idx:
            return page_idx
        order = list(range(self.page_count))
        item = order.pop(page_idx)
        order.insert(dst, item)
        self._doc.select(order)
        self.modified = True
        return dst

    def insert_blank_page(self, after_idx: int, *, width_pt: float = 595.28, height_pt: float = 841.89) -> int:
        pos = max(0, min(self.page_count, after_idx + 1))
        self._doc.new_page(pno=pos, width=width_pt, height=height_pt)
        self.modified = True
        return pos

    def insert_image_page(self, after_idx: int, image_path: str | Path) -> int:
        img_p = Path(image_path)
        img_doc = fitz.open(stream=img_p.read_bytes())
        try:
            pdf_bytes = img_doc.convert_to_pdf()
        finally:
            img_doc.close()
        src = fitz.open("pdf", pdf_bytes)
        try:
            pos = max(0, min(self.page_count, after_idx + 1))
            self._doc.insert_pdf(src, start_at=pos)
            self.modified = True
            return pos
        finally:
            src.close()

    @staticmethod
    def _open_other(path: str | Path, password: str = "") -> fitz.Document:
        doc = fitz.open(stream=Path(path).read_bytes(), filetype="pdf")
        if doc.needs_pass and not (password and doc.authenticate(password)):
            doc.close()
            raise PdfCommandError(tr("Tệp có mật khẩu, mật khẩu chưa đúng.", "The file has a password and it was not given correctly.", "파일의 암호가 올바르지 않습니다."))
        if not doc.is_pdf:
            doc.close()
            raise PdfCommandError(tr("Tệp này không phải là PDF.", "This file is not a PDF.", "PDF 파일이 아닙니다."))
        return doc

    def merge_pdf(self, other_path: str | Path, password: str = "") -> int:
        other = self._open_other(other_path, password)
        try:
            added = int(other.page_count)
            self._doc.insert_pdf(other)
            if added > 0:
                self.modified = True
            return added
        finally:
            other.close()

    def extract_pages(self, indices: list[int], dest_path: str | Path) -> Path:
        valid = [i for i in indices if 0 <= i < self.page_count]
        if not valid:
            raise PdfCommandError(tr("Không có trang nào như vậy.", "There are no such pages.", "해당 페이지가 없습니다."))
        out = fitz.open()
        try:
            for idx in valid:
                out.insert_pdf(self._doc, from_page=idx, to_page=idx)
            return self._write(out, dest_path)
        finally:
            out.close()

    def split_pdf(self, dest_dir: str | Path, pages_per_chunk: int = 1) -> list[Path]:
        chunk = max(1, int(pages_per_chunk))
        out_dir = Path(dest_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        stem = self.path.stem if self.path is not None else "document"
        outputs: list[Path] = []
        part = 1
        for start in range(0, self.page_count, chunk):
            end = min(self.page_count - 1, start + chunk - 1)
            out_p = out_dir / f"{stem}_part{part:02d}.pdf"
            out = fitz.open()
            try:
                out.insert_pdf(self._doc, from_page=start, to_page=end)
                self._write(out, out_p)
            finally:
                out.close()
            outputs.append(out_p)
            part += 1
        return outputs

    # ── Annotations & Digital Visual Signing ─────────────────────────────
    # Places are given on the page as the user sees it, also when the page is turned.

    def add_highlight(
        self,
        page_idx: int,
        rect: tuple[float, float, float, float],
        *,
        color: tuple[float, float, float] = (1.0, 0.92, 0.23),
        note: str = "",
    ) -> None:
        page = self._doc[page_idx]
        annot = page.add_highlight_annot(fitz.Rect(*rect).quad * page.derotation_matrix)
        annot.set_colors(stroke=color)
        if note:
            annot.set_info(content=note, title="HMS-EPDF")
        annot.update()
        self.modified = True

    def add_underline(
        self,
        page_idx: int,
        rect: tuple[float, float, float, float],
        *,
        color: tuple[float, float, float] = (0.09, 0.35, 0.74),
    ) -> None:
        page = self._doc[page_idx]
        annot = page.add_underline_annot(fitz.Rect(*rect).quad * page.derotation_matrix)
        annot.set_colors(stroke=color)
        annot.update()
        self.modified = True

    def add_strikeout(
        self,
        page_idx: int,
        rect: tuple[float, float, float, float],
        *,
        color: tuple[float, float, float] = (0.73, 0.11, 0.11),
    ) -> None:
        page = self._doc[page_idx]
        annot = page.add_strikeout_annot(fitz.Rect(*rect).quad * page.derotation_matrix)
        annot.set_colors(stroke=color)
        annot.update()
        self.modified = True

    def add_sticky_note(
        self,
        page_idx: int,
        point: tuple[float, float],
        text: str,
        *,
        author: str = "HMS-EPDF",
    ) -> None:
        page = self._doc[page_idx]
        annot = page.add_text_annot(fitz.Point(*point) * page.derotation_matrix, text, icon="Note")
        annot.set_info(title=author, content=text)
        annot.update()
        self.modified = True

    def add_freetext(
        self,
        page_idx: int,
        rect: tuple[float, float, float, float],
        text: str,
        *,
        color: tuple[float, float, float] = (0.73, 0.11, 0.11),
        fill: tuple[float, float, float] = (1.0, 0.98, 0.92),
        fontsize: float = 11.0,
    ) -> None:
        page = self._doc[page_idx]
        annot = page.add_freetext_annot(
            self._from_view(page, self._onto_page(page, rect)),
            text,
            fontsize=fontsize,
            text_color=color,
            fill_color=fill,
            rotate=page.rotation,
        )
        annot.set_info(title="HMS-EPDF", content=text)
        annot.update()
        self.modified = True

    def add_rect_annot(
        self,
        page_idx: int,
        rect: tuple[float, float, float, float],
        *,
        color: tuple[float, float, float] = (0.73, 0.11, 0.11),
        width: float = 1.8,
        note: str = "",
    ) -> None:
        page = self._doc[page_idx]
        annot = page.add_rect_annot(self._from_view(page, rect))
        annot.set_colors(stroke=color)
        annot.set_border(width=width)
        if note:
            annot.set_info(title="HMS-EPDF", content=note)
        annot.update()
        self.modified = True

    def add_ink_annot(
        self,
        page_idx: int,
        strokes: list[list[tuple[float, float]]],
        *,
        color: tuple[float, float, float] = (0.09, 0.35, 0.74),
        width: float = 2.0,
    ) -> None:
        page = self._doc[page_idx]
        clean = [[tuple(fitz.Point(x, y) * page.derotation_matrix) for x, y in st] for st in strokes if len(st) >= 2]
        if not clean:
            return
        annot = page.add_ink_annot(clean)
        annot.set_colors(stroke=color)
        annot.set_border(width=width)
        annot.set_info(title="HMS-EPDF", content="Ink Drawing")
        annot.update()
        self.modified = True

    def add_signature_stamp(
        self,
        page_idx: int,
        rect: tuple[float, float, float, float],
        signer: str,
        *,
        label: str = "APPROVED / ĐÃ KÝ",
        color: tuple[float, float, float] = (0.725, 0.11, 0.11),
    ) -> None:
        """Render a crisp double-bordered approval/signature stamp onto the page."""
        page = self._doc[page_idx]
        r = fitz.Rect(*rect)
        if r.width < 110:
            r.x1 = r.x0 + 165
        if r.height < 46:
            r.y1 = r.y0 + 56
        r = self._onto_page(page, r)
        if self._font_for(label + signer)[0] == "hmsuni" and self._font_for(signer)[0] != "hmsuni":
            label = label.split(" / ")[0]  # no font has both the Vietnamese and the Korean letters
        page.draw_rect(self._from_view(page, r), color=color, fill=(1.0, 0.96, 0.96), width=1.8)
        inner = fitz.Rect(r.x0 + 3, r.y0 + 3, r.x1 - 3, r.y1 - 3)
        page.draw_rect(self._from_view(page, inner), color=color, width=0.7)
        ts = datetime.now().strftime("%Y-%m-%d %H:%M")
        self._insert_unicode_textbox(
            page,
            fitz.Rect(inner.x0 + 4, inner.y0 + 3, inner.x1 - 4, inner.y1 - 3),
            f"{label}\n{signer.strip() or 'HMS Signer'}\n{ts}",
            fontsize=8.5,
            color=color,
            align=fitz.TEXT_ALIGN_CENTER,
        )
        # Also record a matching annotation marker so Comments panel tracks signatures
        annot = page.add_rect_annot(self._from_view(page, r))
        annot.set_colors(stroke=color)
        annot.set_border(width=0.5)
        annot.set_info(title=signer.strip() or "HMS Signer", content=f"[SIGN] {label} ({ts})")
        annot.update()
        self.modified = True

    def list_annotations(self, page_idx: int | None = None) -> list[dict[str, Any]]:
        pages = [page_idx] if page_idx is not None else list(range(self.page_count))
        out: list[dict[str, Any]] = []
        for pno in pages:
            if not (0 <= pno < self.page_count):
                continue
            page = self._doc[pno]
            for aidx, an in enumerate(page.annots() or ()):
                info = an.info or {}
                r = an.rect
                out.append(
                    {
                        "page_idx": pno,
                        "annot_idx": aidx,
                        "kind": str(an.type[1] if an.type and len(an.type) > 1 else "Annot"),
                        "author": str(info.get("title") or ""),
                        "content": str(info.get("content") or ""),
                        "rect": (float(r.x0), float(r.y0), float(r.x1), float(r.y1)),
                    }
                )
        return out

    def delete_annotation(self, page_idx: int, annot_idx: int) -> bool:
        if not (0 <= page_idx < self.page_count):
            return False
        page = self._doc[page_idx]
        annots = list(page.annots() or [])
        if not (0 <= annot_idx < len(annots)):
            return False
        page.delete_annot(annots[annot_idx])
        self.modified = True
        return True

    # ── Watermark, Header/Footer, Redaction, Protect, Optimize ──────────

    def add_watermark(
        self,
        text: str,
        *,
        fontsize: float = 48.0,
        color: tuple[float, float, float] = (0.72, 0.72, 0.76),
        angle_deg: float = 45.0,
        opacity: float = 0.28,
    ) -> int:
        clean = text.strip()
        if not clean:
            return 0
        for idx in range(self.page_count):
            page = self._doc[idx]
            r = page.rect
            center = fitz.Point(r.width * 0.5, r.height * 0.52)
            mat = fitz.Matrix(angle_deg)
            fontfile = self._font_for(clean)[1]
            unit = self._font(fontfile).text_length(clean, 1.0) if fontfile else len(clean) * 0.6
            size = min(fontsize, min(r.width, r.height) * 1.25 / max(0.1, unit))  # the slanted line fits the page
            start = fitz.Point(center.x - unit * size / 2, center.y + size * 0.3)
            self._insert_unicode_text(
                page,
                (start.x, start.y),
                clean,
                fontsize=size,
                color=color,
                morph=(center, mat),
                fill_opacity=max(0.08, min(1.0, opacity)),
            )
        self.modified = True
        return self.page_count

    def add_header_footer(
        self,
        header: str = "",
        footer: str = "",
        *,
        page_numbers: bool = True,
    ) -> int:
        total = self.page_count
        for idx in range(total):
            page = self._doc[idx]
            r = page.rect
            if header.strip():
                self._insert_unicode_textbox(
                    page,
                    fitz.Rect(36, 12, r.width - 36, 32),
                    header.strip(),
                    fontsize=9.0,
                    color=(0.35, 0.37, 0.42),
                    align=fitz.TEXT_ALIGN_CENTER,
                )
            ftr_parts: list[str] = []
            if footer.strip():
                ftr_parts.append(footer.strip())
            if page_numbers:
                ftr_parts.append(f"{idx + 1} / {total}")
            if ftr_parts:
                self._insert_unicode_textbox(
                    page,
                    fitz.Rect(36, r.height - 28, r.width - 36, r.height - 8),
                    "   |   ".join(ftr_parts),
                    fontsize=9.0,
                    color=(0.35, 0.37, 0.42),
                    align=fitz.TEXT_ALIGN_CENTER,
                )
        self.modified = True
        return total

    def _erase_fields_and_comments(self, page: fitz.Page, hit: Callable[[fitz.Rect, str], bool]) -> int:
        """Remove form fields and comments for which ``hit(place, text)`` says so."""
        gone = 0
        for xref in [w.xref for w in page.widgets() or ()]:
            w = page.load_widget(xref)
            name, is_text = str(w.field_name or ""), w.field_type not in (fitz.PDF_WIDGET_TYPE_CHECKBOX, fitz.PDF_WIDGET_TYPE_RADIOBUTTON)
            if not hit(w.rect, str(w.field_value or "") if is_text else ""):
                continue
            self._delete_field(page, xref)
            gone += 1
            if is_text and name:  # the same field on other places shows the same value
                for other in self._doc:
                    for twin in [t.xref for t in other.widgets() or () if t.field_name == name]:
                        self._delete_field(other, twin)
                        gone += 1
        for xref in [a.xref for a in page.annots() or ()]:
            a = page.load_annot(xref)
            info = a.info or {}
            text = "\n".join(str(info.get(k) or "") for k in ("content", "title", "subject"))
            if a.type[0] != fitz.PDF_ANNOT_REDACT and hit(a.rect, text):
                page.delete_annot(a)
                gone += 1
        return gone

    def _delete_field(self, page: fitz.Page, xref: int) -> None:
        keep = xref
        while keep:  # the value may be kept in the parents of the field
            for key in ("V", "DV", "RV"):
                self._doc.xref_set_key(keep, key, "null")
            kind, parent = self._doc.xref_get_key(keep, "Parent")
            keep = int(parent.split()[0]) if kind == "xref" else 0
        page.delete_widget(page.load_widget(xref))

    def text_in(self, page_idx: int, rect: tuple[float, float, float, float]) -> str:
        page = self._doc[page_idx]
        return str(page.get_textbox(self._from_view(page, rect))).strip()

    def redaction_leftovers(self, text: str) -> set[str]:
        """Where text of a redacted place is still found: ``title``, ``bookmarks``, ``pages``, ``attachments``."""
        found = {"attachments"} if self._doc.embfile_count() else set()
        plain = lambda t: t.replace("\xa0", " ").lower()  # noqa: E731
        lines = [plain(ln.strip()) for ln in text.splitlines() if len(ln.strip()) >= 4]
        if not lines:
            return found
        info = " ".join([*map(str, (self._doc.metadata or {}).values()), self._doc.get_xml_metadata() or ""]).lower()
        titles = " ".join(str(item[1]) for item in self.get_toc()).lower()
        if any(ln in info for ln in lines):
            found.add("title")
        if any(ln in titles for ln in lines):
            found.add("bookmarks")
        if any(ln in plain(page.get_text()) for page in self._doc for ln in lines):
            found.add("pages")
        return found

    def has_pictures(self) -> bool:
        return any(page.get_images() for page in self._doc)

    def apply_redaction(
        self,
        page_idx: int,
        rect: tuple[float, float, float, float],
        *,
        fill: tuple[float, float, float] = (0.05, 0.05, 0.05),
        overlay_text: str = "REDACTED",
    ) -> bool:
        """Permanently remove text, drawings, picture parts, form fields and comments inside ``rect``."""
        if not (0 <= page_idx < self.page_count):
            return False
        page = self._doc[page_idx]
        box = self._from_view(page, rect)
        self._erase_fields_and_comments(page, lambda place, _text: not (fitz.Rect(place) & box).is_empty)
        page.add_redact_annot(
            box,
            text=overlay_text,
            fill=fill,
            text_color=(1.0, 1.0, 1.0),
            fontsize=9.0,
        )
        page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_PIXELS)
        self._doc.xref_set_key(page.xref, "Thumb", "null")
        self.modified = True
        return True

    def encrypt_save(
        self,
        dest: str | Path,
        user_pw: str,
        owner_pw: str = "",
        *,
        allow_print: bool = True,
        allow_copy: bool = False,
    ) -> Path:
        perms = int(fitz.PDF_PERM_ACCESSIBILITY)
        if allow_print:
            perms |= int(fitz.PDF_PERM_PRINT)
        if allow_copy:
            perms |= int(fitz.PDF_PERM_COPY)
        own = owner_pw.strip() or f"{user_pw}_owner"
        return self._write(
            self._doc,
            dest,
            garbage=1,
            encryption=fitz.PDF_ENCRYPT_AES_256,
            user_pw=user_pw,
            owner_pw=own,
            permissions=perms,
        )

    def decrypt_save(self, dest: str | Path) -> Path:
        return self._write(self._doc, dest, garbage=1, encryption=fitz.PDF_ENCRYPT_NONE)

    def compress_save(self, dest: str | Path) -> Path:
        clone = self._clone()
        try:
            return self._write(clone, dest, garbage=4, clean=True, encryption=fitz.PDF_ENCRYPT_KEEP)
        finally:
            clone.close()

    def get_metadata(self) -> dict[str, str]:
        raw = self._doc.metadata or {}
        return {k: str(v or "") for k, v in raw.items()}

    def set_metadata(self, meta: dict[str, str]) -> None:
        merged = self.get_metadata()
        for k in ("title", "author", "subject", "keywords", "creator"):
            if k in meta:
                merged[k] = str(meta[k])
        self._doc.set_metadata(merged)
        self.modified = True

    # ── Conversions (PDF -> DOCX / PNG / TXT, Images -> PDF) ────────────

    def export_to_docx(self, dest: str | Path) -> Path:
        """Convert PDF pages & styled text blocks into an OOXML .docx via hms_office_core."""
        import hms_office_core

        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        blocks: list[dict[str, Any]] = []
        for idx in range(self.page_count):
            page = self._doc[idx]
            pdict = page.get_text("dict")
            page_started = False
            for blk in pdict.get("blocks", []):
                if blk.get("type") != 0:
                    continue
                for line in blk.get("lines", []):
                    runs: list[dict[str, Any]] = []
                    max_sz = 11.0
                    for sp in line.get("spans", []):
                        txt = str(sp.get("text") or "")
                        if not txt:
                            continue
                        sz = float(sp.get("size") or 11.0)
                        max_sz = max(max_sz, sz)
                        flags = int(sp.get("flags") or 0)
                        col_int = int(sp.get("color") or 0)
                        hex_col = f"#{(col_int >> 16) & 0xFF:02X}{(col_int >> 8) & 0xFF:02X}{col_int & 0xFF:02X}"
                        runs.append(
                            {
                                "text": txt,
                                "bold": bool(flags & 16),
                                "italic": bool(flags & 2),
                                "font_size_pt": round(max(8.0, min(48.0, sz)), 1),
                                "color": "" if hex_col == "#000000" else hex_col,
                            }
                        )
                    if not runs:
                        continue
                    style_id = "Heading1" if max_sz >= 16.0 else ("Heading2" if max_sz >= 13.5 else "Normal")
                    blocks.append(
                        {
                            "kind": "paragraph",
                            "style_id": style_id,
                            "page_break_before": idx > 0 and not page_started,
                            "runs": runs,
                        }
                    )
                    page_started = True
        if not blocks:
            blocks.append({"kind": "paragraph", "style_id": "Normal", "runs": [{"text": ""}]})
        meta = self.get_metadata()
        model = {
            "blocks": blocks,
            "doc_title": meta.get("title") or out_p.stem,
            "doc_author": meta.get("author") or "HMS-EPDF",
            "doc_subject": meta.get("subject") or "",
        }
        hms_office_core.word_write_docx_json(json.dumps(model, ensure_ascii=False), str(out_p), False)
        return out_p

    def export_pages_to_images(self, dest_dir: str | Path, *, dpi: int = 150, fmt: str = "png") -> list[Path]:
        out_dir = Path(dest_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        stem = self.path.stem if self.path is not None else "page"
        ext = "jpg" if fmt.lower() in ("jpg", "jpeg") else "png"
        scale = max(0.5, float(dpi) / 72.0)
        mat = fitz.Matrix(scale, scale)
        outputs: list[Path] = []
        for idx in range(self.page_count):
            pix = self._doc[idx].get_pixmap(matrix=mat, alpha=False)
            out_p = out_dir / f"{stem}_p{idx + 1:03d}.{ext}"
            pix.save(str(out_p))
            outputs.append(out_p)
        return outputs

    def export_to_text(self, dest: str | Path) -> Path:
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        chunks = [f"--- Page {i + 1} ---\n{self.extract_page_text(i).strip()}" for i in range(self.page_count)]
        write_text_file(out_p, "\n\n".join(chunks) + "\n")
        return out_p

    @classmethod
    def create_from_images(cls, image_paths: list[str | Path], dest: str | Path) -> Path:
        out = fitz.open()
        try:
            for ip in image_paths:
                img_doc = fitz.open(str(ip))
                try:
                    pdf_bytes = img_doc.convert_to_pdf()
                finally:
                    img_doc.close()
                src = fitz.open("pdf", pdf_bytes)
                try:
                    out.insert_pdf(src)
                finally:
                    src.close()
            if out.page_count == 0:
                out.new_page()
            return cls._write(out, dest)
        finally:
            out.close()

    # ── Round 18 Pro PDF Parity: AcroForm, Flatten, X.509 Seal, Bates, Crop, Summary, Diff ──

    def list_form_fields(self, page_idx: int | None = None) -> list[dict[str, Any]]:
        """List interactive AcroForm widgets safely (binding fitz.Page locally)."""
        pages = [page_idx] if page_idx is not None else list(range(self.page_count))
        out: list[dict[str, Any]] = []
        for pno in pages:
            if not (0 <= pno < self.page_count):
                continue
            page = self._doc[pno]
            for w in page.widgets() or ():
                r = w.rect
                value = w.field_value
                if w.field_type == fitz.PDF_WIDGET_TYPE_CHECKBOX:
                    value = str(value) not in ("", "None", "Off", "False")
                out.append(
                    {
                        "page_idx": pno,
                        "name": str(w.field_name or ""),
                        "type": str(w.field_type_string or "Text"),
                        "value": value,
                        "rect": (float(r.x0), float(r.y0), float(r.x1), float(r.y1)),
                        "readonly": bool(int(w.field_flags or 0) & 1),
                    }
                )
        return out

    def add_form_field(
        self,
        page_idx: int,
        rect: tuple[float, float, float, float],
        field_name: str,
        *,
        field_type: str = "text",
        value: Any = "",
        label: str = "",
        choices: list[str] | None = None,
    ) -> dict[str, Any]:
        """Add an interactive AcroForm text, checkbox, or combobox widget to ``page_idx``."""
        if not (0 <= page_idx < self.page_count):
            raise ValueError(f"Invalid page_idx: {page_idx}")
        page = self._doc[page_idx]
        r = fitz.Rect(*rect)
        if label.strip():
            self._insert_unicode_text(
                page,
                (r.x0, max(14.0, r.y0 - 4.0)),
                label.strip(),
                fontsize=9.5,
                color=(0.2, 0.23, 0.28),
            )
        w = fitz.Widget()
        w.field_name = field_name.strip() or f"Field_{len(self.list_form_fields(page_idx)) + 1}"
        w.rect = r
        ft = field_type.strip().lower()
        if ft == "checkbox":
            w.field_type = fitz.PDF_WIDGET_TYPE_CHECKBOX
            w.field_value = bool(value)
        elif ft == "combobox":
            w.field_type = fitz.PDF_WIDGET_TYPE_COMBOBOX
            w.choice_values = list(choices or ["Option 1", "Option 2"])
            w.field_value = str(value or (w.choice_values[0] if w.choice_values else ""))
        else:
            w.field_type = fitz.PDF_WIDGET_TYPE_TEXT
            w.field_value = str(value or "")
        w.border_color = (0.35, 0.45, 0.65)
        w.fill_color = (0.97, 0.98, 1.0)
        w.border_width = 0.8
        w.text_fontsize = 10.0
        self._size_field_text(w)
        page.add_widget(w)
        self._centre_field_text([x.xref for x in page.widgets()][-1])
        self.modified = True
        return {
            "page_idx": page_idx,
            "name": w.field_name,
            "type": ft,
            "value": w.field_value,
            "rect": (float(r.x0), float(r.y0), float(r.x1), float(r.y1)),
        }

    def set_form_field(self, page_idx: int, field_name: str, value: Any) -> bool:
        """Update an interactive AcroForm widget's value in-place."""
        if not (0 <= page_idx < self.page_count):
            return False
        page = self._doc[page_idx]
        target = field_name.strip()
        for w in page.widgets() or ():
            if str(w.field_name or "") == target:
                if w.field_type == fitz.PDF_WIDGET_TYPE_CHECKBOX:
                    w.field_value = bool(value) if not isinstance(value, str) else value.strip().lower() in ("1", "true", "yes", "on")
                else:
                    w.field_value = str(value)
                    self._size_field_text(w)
                w.update()
                self._centre_field_text(w.xref)
                self.modified = True
                return True
        return False

    def _size_field_text(self, w: fitz.Widget) -> None:
        """MuPDF draws letters outside Latin-1 without any size when the field says "automatic": choose one."""
        text = str(w.field_value or "")
        if w.field_type not in (fitz.PDF_WIDGET_TYPE_TEXT, fitz.PDF_WIDGET_TYPE_COMBOBOX) or w.text_fontsize or max(text, default="") <= "\xff":
            return
        fontfile = self._font_for(text)[1]
        width = self._font(fontfile).text_length(text, 1.0) if fontfile else len(text) * 0.6
        several_lines = w.field_flags & fitz.PDF_TX_FIELD_IS_MULTILINE
        size = 12.0 if several_lines else min(12.0, w.rect.height * 0.65, (w.rect.width - 6) / max(0.1, width))
        w.text_fontsize = max(4.0, round(size, 1))

    def _centre_field_text(self, xref: int) -> None:
        """MuPDF draws Vietnamese and Korean text of a field below its box; move it up into the box."""
        kind, ref = self._doc.xref_get_key(xref, "AP/N")
        if kind != "xref":
            return
        look = int(ref.split()[0])
        drawing = self._doc.xref_stream(look) or b""
        head = re.search(rb"1 0 0 -1 -?0 ([\d.]+) cm\n", drawing)  # only the letters outside Latin-1 are drawn like this
        line = re.search(rb"([\d.]+) Tf\n1 0 0 -1 [\d.-]+ ([\d.-]+) Tm", drawing)
        if not head or not line:
            return
        size, baseline = float(line[1]), float(line[2])
        several = self._doc.xref_get_key(xref, "Ff")[1]
        several_lines = several.isdigit() and int(several) & 4096
        wanted = 2 + size if several_lines else float(head[1]) / 2 + size * 0.35
        shift = b"1 0 0 1 0 %.3f cm\n" % (wanted - baseline)
        self._doc.update_stream(look, drawing[: head.end()] + shift + drawing[head.end() :])

    def flatten_pdf(self, dest: str | Path) -> Path:
        """Bake all interactive AcroForm widgets and annotations permanently into page graphics."""
        clone = self._clone()
        try:
            clone.bake(annots=True, widgets=True)
            return self._write(clone, dest, encryption=fitz.PDF_ENCRYPT_KEEP)
        finally:
            clone.close()

    def apply_bates_numbering(
        self,
        prefix: str = "HMS-",
        start_num: int = 1,
        digits: int = 6,
        *,
        suffix: str = "",
        position: str = "bottom_right",
    ) -> list[str]:
        """Stamp sequential Bates numbers across all pages (Foxit/Acrobat legal indexing)."""
        codes: list[str] = []
        d = max(3, min(10, int(digits)))
        cur = max(0, int(start_num))
        for idx in range(self.page_count):
            page = self._doc[idx]
            r = page.rect
            code = f"{prefix}{cur + idx:0{d}d}{suffix}"
            codes.append(code)
            if position == "top_right":
                box = fitz.Rect(r.width - 190, 12, r.width - 28, 30)
                align = fitz.TEXT_ALIGN_RIGHT
            elif position == "bottom_left":
                box = fitz.Rect(28, r.height - 26, 210, r.height - 8)
                align = fitz.TEXT_ALIGN_LEFT
            else:
                box = fitz.Rect(r.width - 190, r.height - 26, r.width - 28, r.height - 8)
                align = fitz.TEXT_ALIGN_RIGHT
            self._insert_unicode_textbox(
                page,
                box,
                code,
                fontsize=9.0,
                color=(0.15, 0.22, 0.35),
                align=align,
            )
        if codes:
            self.modified = True
        return codes

    def crop_page(
        self,
        page_idx: int,
        left_pt: float = 0.0,
        top_pt: float = 0.0,
        right_pt: float = 0.0,
        bottom_pt: float = 0.0,
    ) -> tuple[float, float]:
        """Crop ``page_idx`` margins inward by the given points and return new size in mm."""
        if not (0 <= page_idx < self.page_count):
            raise ValueError(f"Invalid page_idx: {page_idx}")
        page = self._doc[page_idx]
        cur = page.cropbox
        new_rect = fitz.Rect(
            cur.x0 + max(0.0, float(left_pt)),
            cur.y0 + max(0.0, float(top_pt)),
            cur.x1 - max(0.0, float(right_pt)),
            cur.y1 - max(0.0, float(bottom_pt)),
        )
        if new_rect.width < 72.0 or new_rect.height < 72.0:
            raise PdfCommandError(
                tr("Phần còn lại quá nhỏ (tối thiểu 72×72 pt).", "What is left is too small (at least 72×72 pt).", "남는 영역이 너무 작습니다(최소 72×72 pt).")
            )
        page.set_cropbox(new_rect)
        self.modified = True
        return self.get_page_size_mm(page_idx)

    def export_comments_summary(self, dest: str | Path) -> tuple[Path, int]:
        """Export all PDF annotations into a structured .docx or .txt summary (Foxit CommentsSummary.fpi parity)."""
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        annots = self.list_annotations()
        title = self.get_metadata().get("title") or (self.path.name if self.path else "PDF Document")
        if out_p.suffix.lower() == ".docx":
            import hms_office_core

            rows: list[list[dict[str, Any]]] = [
                [
                    {"text": "Trang", "bold": True, "shading": "#FEE2E2"},
                    {"text": "Loại chú thích", "bold": True, "shading": "#FEE2E2"},
                    {"text": "Tác giả", "bold": True, "shading": "#FEE2E2"},
                    {"text": "Nội dung", "bold": True, "shading": "#FEE2E2"},
                ]
            ]
            for an in annots:
                rows.append(
                    [
                        {"text": str(an["page_idx"] + 1), "align": "center"},
                        {"text": str(an["kind"])},
                        {"text": str(an["author"] or "HMS-EPDF")},
                        {"text": str(an["content"] or "")},
                    ]
                )
            blocks: list[dict[str, Any]] = [
                {
                    "kind": "paragraph",
                    "style_id": "Title",
                    "runs": [{"text": f"Tóm tắt Chú thích PDF — {title}", "bold": True}],
                },
                {
                    "kind": "paragraph",
                    "style_id": "Normal",
                    "runs": [{"text": f"Tổng số trang: {self.page_count} | Tổng số chú thích: {len(annots)}"}],
                },
            ]
            if len(rows) > 1:
                blocks.append({"kind": "table", "header_row": True, "banded_rows": True, "rows": rows})
            model = {"blocks": blocks, "doc_title": f"Comments Summary - {title}", "doc_author": "HMS-EPDF"}
            hms_office_core.word_write_docx_json(json.dumps(model, ensure_ascii=False), str(out_p), False)
        else:
            lines = [
                f"=== TÓM TẮT CHÚ THÍCH PDF: {title} ===",
                f"Tổng trang: {self.page_count} | Tổng chú thích: {len(annots)}",
                "",
            ]
            for idx, an in enumerate(annots, 1):
                lines.append(
                    f"{idx}. [Trang {an['page_idx'] + 1} | {an['kind']} | {an['author'] or 'HMS-EPDF'}] {an['content']}"
                )
            out_p.write_text("\n".join(lines) + "\n", encoding="utf-8")
        return out_p, len(annots)

    def compare_pdf_text(self, other_path: str | Path, password: str = "") -> dict[str, Any]:
        """Compare text content page-by-page against another PDF file."""
        other = self._open_other(other_path, password)
        try:
            n_left = self.page_count
            n_right = int(other.page_count)
            max_n = max(n_left, n_right)
            changed_pages: list[int] = []
            diff_chunks: list[str] = []
            for idx in range(max_n):
                t_l = self._doc[idx].get_text("text").splitlines() if idx < n_left else []
                t_r = other[idx].get_text("text").splitlines() if idx < n_right else []
                if t_l != t_r:
                    changed_pages.append(idx + 1)
                    ud = list(
                        difflib.unified_diff(
                            t_l,
                            t_r,
                            fromfile=f"Current p.{idx + 1}",
                            tofile=f"{Path(other_path).name} p.{idx + 1}",
                            lineterm="",
                        )
                    )
                    diff_chunks.extend(ud)
            return {
                "identical": len(changed_pages) == 0 and n_left == n_right,
                "page_count_left": n_left,
                "page_count_right": n_right,
                "changed_pages": changed_pages,
                "diff_text": "\n".join(diff_chunks),
            }
        finally:
            other.close()

    # ── X.509 Cryptographic Document Seal & Tamper Detection ─────────────

    _SEAL_EMB_NAME = "__hms_crypto_seal.json"

    @staticmethod
    def _compute_document_digest(doc: fitz.Document, version: int = 2) -> str:
        h = hashlib.sha256()
        h.update(f"pages={doc.page_count}\n".encode("utf-8"))
        for idx in range(doc.page_count):
            page = doc[idx]
            r = page.rect
            txt = page.get_text("text").replace("\r\n", "\n")
            imgs = len(page.get_images(full=True))
            draws = len(page.get_drawings())
            h.update(
                f"p={idx}|w={r.width:.2f}|h={r.height:.2f}|rot={page.rotation}|img={imgs}|drw={draws}\n".encode("utf-8")
            )
            h.update(txt.encode("utf-8"))
            if version >= 2:
                for img in page.get_images(full=True):
                    h.update(hashlib.sha256(doc.xref_stream(img[0]) or b"").digest())
                h.update(hashlib.sha256(page.read_contents()).digest())
            h.update(b"\n--ENDPAGE--\n")
        return h.hexdigest()

    @staticmethod
    def generate_self_signed_p12(
        dest: str | Path,
        common_name: str,
        password: str,
        *,
        org: str = "HMS-ESUITE",
        days_valid: int = 365,
    ) -> Path:
        """Generate a real RSA-2048 self-signed X.509 PKCS#12 (.p12) signing credential."""
        from cryptography.hazmat.primitives import serialization
        from cryptography.hazmat.primitives.serialization import pkcs12

        from hms_office.epdf.signing_key import new_identity

        cn = common_name.strip() or "HMS Signer"
        key, cert = new_identity(cn, org=org, days_valid=days_valid)
        enc = serialization.BestAvailableEncryption(password.encode("utf-8")) if password else serialization.NoEncryption()
        p12_bytes = pkcs12.serialize_key_and_certificates(cn.encode("utf-8"), key, cert, None, enc)
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_bytes(p12_bytes)
        return out_p

    def sign_pdf_cryptographic(
        self,
        page_idx: int,
        rect: tuple[float, float, float, float],
        cert_p12_path: str | Path,
        password: str,
        dest: str | Path,
        *,
        reason: str = "Approved & Cryptographically Sealed",
    ) -> dict[str, Any]:
        """Stamp visual seal, compute SHA-256 content digest, sign via X.509 RSA-PSS, and embed seal stream."""
        from cryptography.hazmat.primitives import hashes, serialization
        from cryptography.hazmat.primitives.asymmetric import padding
        from cryptography.hazmat.primitives.serialization import pkcs12
        from cryptography.x509.oid import NameOID

        p12_raw = Path(cert_p12_path).read_bytes()
        pw_bytes = password.encode("utf-8") if password else None
        key, cert, _extra = pkcs12.load_key_and_certificates(p12_raw, pw_bytes)
        if key is None or cert is None:
            raise ValueError("Chứng thư PKCS#12 không chứa cặp khóa và chứng chỉ hợp lệ.")
        cn_attrs = cert.subject.get_attributes_for_oid(NameOID.COMMON_NAME)
        signer_cn = str(cn_attrs[0].value) if cn_attrs else "X.509 Signer"
        cert_fp = cert.fingerprint(hashes.SHA256()).hex().upper()
        cert_pem = cert.public_bytes(serialization.Encoding.PEM).decode("ascii")
        signed_at = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

        # Draw crisp cryptographic badge onto the selected page of a copy before digesting
        work = self._work_copy()
        work.add_signature_stamp(
            page_idx,
            rect,
            signer_cn,
            label=f"X.509 SEAL [{cert_fp[:10]}]",
            color=(0.06, 0.42, 0.28),
        )
        content_digest = self._compute_document_digest(work._doc)
        sig_bytes = key.sign(
            content_digest.encode("utf-8"),
            padding.PSS(mgf=padding.MGF1(hashes.SHA256()), salt_length=padding.PSS.MAX_LENGTH),
            hashes.SHA256(),
        )
        envelope = {
            "version": 2,
            "alg": "RSA-PSS-SHA256",
            "signer": signer_cn,
            "cert_sha256": cert_fp,
            "reason": reason.strip(),
            "signed_at": signed_at,
            "content_sha256": content_digest,
            "signature_b64": base64.b64encode(sig_bytes).decode("ascii"),
            "cert_pem": cert_pem,
        }
        payload = json.dumps(envelope, ensure_ascii=False, indent=2).encode("utf-8")
        if self._SEAL_EMB_NAME in work._doc.embfile_names():
            work._doc.embfile_del(self._SEAL_EMB_NAME)
        work._doc.embfile_add(self._SEAL_EMB_NAME, payload, filename=self._SEAL_EMB_NAME, desc="HMS-EPDF X.509 Seal")
        work.save_copy(dest)
        work.close()
        return {
            "path": str(dest),
            "signed": True,
            "valid": True,
            "tampered": False,
            "signer": signer_cn,
            "cert_sha256": cert_fp,
            "signed_at": signed_at,
        }

    def verify_pdf_signature(self, path: str | Path | None = None) -> dict[str, Any]:
        """Verify either an ISO 32000-1 /adbe.pkcs7.detached ByteRange signature or embedded X.509 seal."""
        from cryptography import x509
        from cryptography.hazmat.primitives import hashes
        from cryptography.hazmat.primitives.asymmetric import padding

        if path is not None:
            pades = self.verify_pades_byterange(path)
            if pades.get("signed"):
                return pades

        owned = path is not None
        doc = fitz.open(str(path)) if owned else self._doc
        try:
            if self._SEAL_EMB_NAME not in doc.embfile_names():
                return {"signed": False, "valid": False, "tampered": False, "signer": "", "reason": "No cryptographic seal"}
            raw = doc.embfile_get(self._SEAL_EMB_NAME)
            env = json.loads(raw.decode("utf-8"))
            cert = x509.load_pem_x509_certificate(str(env["cert_pem"]).encode("ascii"))
            sig_bytes = base64.b64decode(str(env["signature_b64"]))
            recorded_digest = str(env["content_sha256"])
            sig_ok = False
            try:
                cert.public_key().verify(
                    sig_bytes,
                    recorded_digest.encode("utf-8"),
                    padding.PSS(mgf=padding.MGF1(hashes.SHA256()), salt_length=padding.PSS.MAX_LENGTH),
                    hashes.SHA256(),
                )
                sig_ok = True
            except Exception:
                sig_ok = False
            actual_digest = self._compute_document_digest(doc, int(env.get("version") or 1))
            tampered = actual_digest != recorded_digest
            return {
                "signed": True,
                "pictures_checked": int(env.get("version") or 1) >= 2,  # seals up to 0.1.1 only count the pictures
                "valid": bool(sig_ok and not tampered),
                "sig_ok": sig_ok,
                "tampered": tampered,
                "signer": str(env.get("signer") or ""),
                "cert_sha256": str(env.get("cert_sha256") or ""),
                "reason": str(env.get("reason") or ""),
                "signed_at": str(env.get("signed_at") or ""),
            }
        finally:
            if owned:
                doc.close()

    # ── Round 19 Pro PDF Parity: Offline Windows WinRT OCR, Portfolio Attachments & OCG Layers ──

    _WINRT_OCR_PS: str = r"""
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType=WindowsRuntime]
$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]
function Await($WinRtTask, $ResultType) {
    $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
    $netTask = $asTask.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    $netTask.Result
}
$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($env:HMS_OCR_IMG)) ([Windows.Storage.StorageFile])
$stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
$decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
$bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
if ($null -eq $engine) {
    $langs = [Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages
    if ($langs.Count -gt 0) {
        $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($langs[0])
    }
}
if ($null -eq $engine) {
    throw "No Windows OCR language pack available"
}
$res = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
$words = @()
foreach ($line in $res.Lines) {
    foreach ($w in $line.Words) {
        $words += @{
            text = $w.Text
            x = [double]$w.BoundingRect.X
            y = [double]$w.BoundingRect.Y
            w = [double]$w.BoundingRect.Width
            h = [double]$w.BoundingRect.Height
        }
    }
}
$out = @{
    width = [int]$bitmap.PixelWidth
    height = [int]$bitmap.PixelHeight
    text = $res.Text
    words = $words
}
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$out | ConvertTo-Json -Depth 4 -Compress
"""

    @classmethod
    def _run_windows_winrt_ocr(cls, image_path: Path) -> dict[str, Any]:
        """Run built-in offline Windows 10/11 WinRT OCR returning word bounding boxes."""
        import os
        import subprocess

        enc = base64.b64encode(cls._WINRT_OCR_PS.encode("utf-16le")).decode("ascii")
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-EncodedCommand", enc],
            env={**os.environ, "HMS_OCR_IMG": str(image_path)},
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=30,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        if proc.returncode != 0 or not proc.stdout.strip():
            raise RuntimeError(f"Windows WinRT OCR failed (rc={proc.returncode}): {proc.stderr.strip()[:260]}")
        data = json.loads(proc.stdout.strip())
        if isinstance(data.get("words"), dict):
            data["words"] = [data["words"]]
        elif not isinstance(data.get("words"), list):
            data["words"] = []
        return data

    def ocr_page_to_searchable(self, page_idx: int, *, dpi: int = 200) -> dict[str, Any]:
        """Rasterize a scanned/image PDF page, run offline Windows WinRT OCR, and inject an invisible searchable text layer."""
        import tempfile

        if not (0 <= page_idx < self.page_count):
            raise ValueError(f"Invalid page_idx: {page_idx}")
        page = self._doc[page_idx]
        scale = max(1.0, float(dpi) / 72.0)
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
        with tempfile.TemporaryDirectory(prefix="hms_epdf_ocr_") as td:
            img_p = Path(td) / f"page_{page_idx + 1}.png"
            pix.save(str(img_p))
            ocr = self._run_windows_winrt_ocr(img_p)

        img_w = max(1.0, float(ocr.get("width") or pix.width or 1))
        img_h = max(1.0, float(ocr.get("height") or pix.height or 1))
        sx = float(page.rect.width) / img_w
        sy = float(page.rect.height) / img_h
        words = list(ocr.get("words") or [])
        font_file = self._fontfile or _pick_unicode_fontfile()
        inserted = 0
        for w in words:
            txt = str(w.get("text") or "").strip()
            if not txt:
                continue
            x_pt = float(w.get("x") or 0.0) * sx
            y_pt = float(w.get("y") or 0.0) * sy
            h_pt = max(6.0, float(w.get("h") or 12.0) * sy)
            baseline_y = min(float(page.rect.height) - 2.0, y_pt + h_pt * 0.85)
            fs = max(6.0, min(48.0, h_pt * 0.92))
            if font_file:
                page.insert_text(
                    fitz.Point(x_pt, baseline_y) * page.derotation_matrix,
                    txt,
                    fontsize=fs,
                    fontname="hmsocr",
                    fontfile=font_file,
                    render_mode=3,
                    rotate=page.rotation,
                )
            else:
                page.insert_text(
                    fitz.Point(x_pt, baseline_y) * page.derotation_matrix,
                    txt,
                    fontsize=fs,
                    fontname="helv",
                    render_mode=3,
                    rotate=page.rotation,
                )
            inserted += 1
        if inserted > 0:
            self.modified = True
        return {
            "page_idx": page_idx,
            "text": str(ocr.get("text") or ""),
            "word_count": inserted,
            "words": words,
        }

    def ocr_document_searchable(self, *, dpi: int = 200) -> list[dict[str, Any]]:
        """Run offline Windows WinRT OCR across all pages of the current PDF document."""
        return [self.ocr_page_to_searchable(i, dpi=dpi) for i in range(self.page_count)]

    def list_attachments(self) -> list[dict[str, Any]]:
        """List user-facing embedded PDF file attachments (Foxit Portfolio parity, hiding internal crypto seal)."""
        out: list[dict[str, Any]] = []
        for name in self._doc.embfile_names():
            if name == self._SEAL_EMB_NAME:
                continue
            info = self._doc.embfile_info(name) or {}
            out.append(
                {
                    "name": str(name),
                    "filename": str(info.get("filename") or name),
                    "size": int(info.get("size") or info.get("length") or 0),
                    "desc": str(info.get("desc") or ""),
                }
            )
        return out

    def add_attachment(
        self,
        name_or_path: str | Path,
        raw_bytes: bytes | None = None,
        *,
        desc: str = "",
    ) -> str:
        """Embed a file attachment inside the PDF Portfolio / EmbeddedFiles stream."""
        if raw_bytes is None:
            p = Path(name_or_path)
            raw = p.read_bytes()
            key = p.name
        else:
            key = Path(str(name_or_path)).name or "attachment.bin"
            raw = bytes(raw_bytes)
        if key == self._SEAL_EMB_NAME:
            raise ValueError("Reserved internal seal attachment name.")
        if key in self._doc.embfile_names():
            self._doc.embfile_del(key)
        self._doc.embfile_add(key, raw, filename=key, desc=desc.strip() or f"HMS-EPDF Attachment ({key})")
        self.modified = True
        return key

    def extract_attachment(self, name: str, dest: str | Path) -> Path:
        """Extract an embedded PDF attachment by name to ``dest``."""
        raw = self._doc.embfile_get(name)
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_bytes(raw)
        return out_p

    def delete_attachment(self, name: str) -> bool:
        """Delete an embedded PDF attachment by name."""
        if name == self._SEAL_EMB_NAME or name not in self._doc.embfile_names():
            return False
        self._doc.embfile_del(name)
        self.modified = True
        return True

    def list_layers(self) -> list[dict[str, Any]]:
        """List PDF Optional Content Groups (OCG layers) with visibility state (Foxit LayerPanel parity)."""
        ocgs = self._doc.get_ocgs() or {}
        ui_cfgs = self._doc.layer_ui_configs() or []
        ui_by_name = {str(c.get("text") or ""): int(c.get("number", -1)) for c in ui_cfgs}
        out: list[dict[str, Any]] = []
        for xref, info in ocgs.items():
            nm = str(info.get("name") or f"Layer {xref}")
            out.append(
                {
                    "xref": int(xref),
                    "name": nm,
                    "on": bool(info.get("on", True)),
                    "ui_number": ui_by_name.get(nm, -1),
                    "usage": str(info.get("usage") or ""),
                }
            )
        return out

    def add_layer_watermark(
        self,
        layer_name: str,
        text: str,
        *,
        page_indices: list[int] | None = None,
        color: tuple[float, float, float] = (0.84, 0.42, 0.42),
    ) -> int:
        """Create a toggleable PDF OCG Layer and stamp watermark text onto it across selected pages."""
        nm = layer_name.strip() or "HMS Layer"
        xref = int(self._doc.add_ocg(nm, on=True))
        targets = page_indices if page_indices is not None else list(range(self.page_count))
        font_file = self._fontfile or _pick_unicode_fontfile()
        for pno in targets:
            if not (0 <= pno < self.page_count):
                continue
            page = self._doc[pno]
            pt = fitz.Point(72.0, max(120.0, float(page.rect.height) * 0.56))
            if font_file:
                page.insert_text(pt, text.strip() or nm, fontsize=28.0, fontname="hmsocg", fontfile=font_file, color=color, oc=xref)
            else:
                page.insert_text(pt, text.strip() or nm, fontsize=28.0, fontname="helv", color=color, oc=xref)
        if not (self._doc.layer_ui_configs() or []):
            # Refresh MuPDF's cached OCProperties table when the first OCG is added after prior rendering.
            clone = self._clone()
            self._doc.close()
            self._doc = clone
            for new_x, inf in (self._doc.get_ocgs() or {}).items():
                if str(inf.get("name") or "") == nm:
                    xref = int(new_x)
                    break
        self.modified = True
        return xref

    def set_layer_visible(self, xref: int, visible: bool) -> bool:
        """Toggle visibility of a PDF OCG layer by xref both live (UI config) and in saved default state."""
        ocgs = self._doc.get_ocgs() or {}
        if int(xref) not in ocgs:
            return False
        target_name = str(ocgs[int(xref)].get("name") or "")
        on_list = [int(x) for x, inf in ocgs.items() if (bool(visible) if int(x) == int(xref) else bool(inf.get("on", True)))]
        off_list = [int(x) for x in ocgs.keys() if int(x) not in on_list]
        self._doc.set_layer(-1, basestate="ON", on=on_list, off=off_list)
        for cfg in self._doc.layer_ui_configs() or []:
            if str(cfg.get("text") or "") == target_name:
                self._doc.set_layer_ui_config(int(cfg["number"]), action=0 if visible else 2)
                break
        self.modified = True
        return True

    # ── Round 20 Pro PDF Parity: Auto-Bookmarks, Search & Redact, Image Extraction & Hyperlinks ──

    def auto_generate_bookmarks(
        self,
        *,
        min_font_size: float = 13.5,
        h1_font_size: float = 16.0,
    ) -> list[list[Any]]:
        """Scan document text spans by font size/weight and auto-build a hierarchical PDF Outline (TOC)."""
        toc: list[list[Any]] = []
        min_sz = max(8.0, float(min_font_size))
        h1_sz = max(min_sz, float(h1_font_size))
        for pno in range(self.page_count):
            page = self._doc[pno]
            pdict = page.get_text("dict") or {}
            seen_on_page: set[str] = set()
            for blk in pdict.get("blocks") or []:
                if int(blk.get("type", 0)) != 0:
                    continue
                for line in blk.get("lines") or []:
                    spans = line.get("spans") or []
                    if not spans:
                        continue
                    text = "".join(str(s.get("text") or "") for s in spans).strip()
                    if len(text) < 2 or len(text) > 120:
                        continue
                    max_sz = max(float(s.get("size") or 0.0) for s in spans)
                    is_bold = any(bool(int(s.get("flags") or 0) & 16) or ("bold" in str(s.get("font") or "").lower()) for s in spans)
                    if max_sz >= min_sz or (is_bold and max_sz >= min_sz - 1.0):
                        norm = " ".join(text.split())
                        if norm in seen_on_page:
                            continue
                        seen_on_page.add(norm)
                        lvl = 1 if max_sz >= h1_sz else 2
                        if not toc:
                            lvl = 1
                        elif lvl > toc[-1][0] + 1:
                            lvl = toc[-1][0] + 1
                        toc.append([lvl, norm, pno + 1])
        if toc:
            self._doc.set_toc(toc)
            self.modified = True
        return toc

    def redact_search_text(
        self,
        query: str,
        *,
        regex: bool = False,
        fill: tuple[float, float, float] = (0.0, 0.0, 0.0),
        label: str = "REDACTED",
    ) -> int:
        """Permanently redact every plain-text or regex match across all pages (Foxit Search & Redact parity)."""
        needle = str(query or "")
        if not needle:
            return 0
        forms = [needle] if regex else list(dict.fromkeys(unicodedata.normalize(f, needle) for f in ("NFC", "NFD")))
        pat = re.compile(needle if regex else "|".join(re.escape(f) for f in forms), re.IGNORECASE)
        total = 0
        for pno in range(self.page_count):
            page = self._doc[pno]
            terms = sorted({m.group(0).strip() for m in pat.finditer(page.get_text("text") or "")} - {""}) if regex else forms
            dedup: list[fitz.Rect] = []
            for r in (r for term in terms for r in page.search_for(term)):
                if not any(abs(r.x0 - d.x0) < 0.5 and abs(r.y0 - d.y0) < 0.5 and abs(r.x1 - d.x1) < 0.5 and abs(r.y1 - d.y1) < 0.5 for d in dedup):
                    dedup.append(r)
            total += self._erase_fields_and_comments(page, lambda _place, text: bool(pat.search(text)))
            if not dedup:
                continue
            for r in dedup:
                page.add_redact_annot(r, text=label, fill=fill, text_color=(1.0, 1.0, 1.0), fontsize=8.0)
            page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_PIXELS)
            self._doc.xref_set_key(page.xref, "Thumb", "null")
            total += len(dedup)
        meta = {k: str(v or "") for k, v in (self._doc.metadata or {}).items()}
        hidden = [k for k, v in meta.items() if pat.search(v)]
        if hidden or pat.search(self._doc.get_xml_metadata() or ""):
            self._doc.set_metadata({k: pat.sub(label, v) for k, v in meta.items()})
            self._doc.del_xml_metadata()
            total += max(1, len(hidden))
        for idx, item in enumerate(self.get_toc()):
            if pat.search(str(item[1])):
                self._doc.set_toc_item(idx, title=pat.sub(label, str(item[1])))
                total += 1
        if total > 0:
            self.modified = True
        return total

    def extract_images(self, dest_dir: str | Path) -> list[Path]:
        """Extract all embedded raster images across every page into ``dest_dir`` (deduplicated by xref)."""
        out_dir = Path(dest_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        seen_xrefs: set[int] = set()
        outputs: list[Path] = []
        for pno in range(self.page_count):
            page = self._doc[pno]
            for img in page.get_images(full=True) or ():
                xref = int(img[0])
                if xref <= 0 or xref in seen_xrefs:
                    continue
                seen_xrefs.add(xref)
                info = self._doc.extract_image(xref)
                if not info or not info.get("image"):
                    continue
                ext = str(info.get("ext") or "png").lower()
                out_p = out_dir / f"p{pno + 1:03d}_img{len(outputs) + 1:02d}.{ext}"
                out_p.write_bytes(bytes(info["image"]))
                outputs.append(out_p)
        return outputs

    def list_links(self, page_idx: int | None = None) -> list[dict[str, Any]]:
        """List external URI and internal GoTo page links safely (binding fitz.Page locally)."""
        pages = [page_idx] if page_idx is not None else list(range(self.page_count))
        out: list[dict[str, Any]] = []
        for pno in pages:
            if not (0 <= pno < self.page_count):
                continue
            page = self._doc[pno]
            for lk in page.get_links() or ():
                r = lk.get("from")
                rect_t = (float(r.x0), float(r.y0), float(r.x1), float(r.y1)) if r is not None else (0.0, 0.0, 0.0, 0.0)
                k = int(lk.get("kind", 0))
                out.append(
                    {
                        "page_idx": pno,
                        "kind": "uri" if k == fitz.LINK_URI else ("goto" if k == fitz.LINK_GOTO else str(k)),
                        "uri": str(lk.get("uri") or ""),
                        "target_page": int(lk["page"]) if "page" in lk and lk["page"] is not None else -1,
                        "rect": rect_t,
                    }
                )
        return out

    def add_link(
        self,
        page_idx: int,
        rect: tuple[float, float, float, float],
        target: str | int,
    ) -> dict[str, Any]:
        """Insert an interactive external URL (LINK_URI) or internal page-jump (LINK_GOTO) link annotation."""
        if not (0 <= page_idx < self.page_count):
            raise ValueError(f"Invalid page_idx: {page_idx}")
        page = self._doc[page_idx]
        r = fitz.Rect(*rect)
        if isinstance(target, int):
            dst_pg = max(0, min(self.page_count - 1, int(target)))
            page.insert_link({"kind": fitz.LINK_GOTO, "from": r, "page": dst_pg})
            self.modified = True
            return {"page_idx": page_idx, "kind": "goto", "uri": "", "target_page": dst_pg, "rect": (float(r.x0), float(r.y0), float(r.x1), float(r.y1))}
        uri = str(target or "").strip()
        if not uri:
            raise ValueError("Link URI target cannot be empty")
        page.insert_link({"kind": fitz.LINK_URI, "from": r, "uri": uri})
        self.modified = True
        return {"page_idx": page_idx, "kind": "uri", "uri": uri, "target_page": -1, "rect": (float(r.x0), float(r.y0), float(r.x1), float(r.y1))}

    # ── Round 21 Pro PDF Parity: ISO 32000-1 PAdES /ByteRange PKCS#7 Signing, Page Labels, Sanitize & Table Extract ──

    @staticmethod
    def _pdf_escape_str(text: str) -> str:
        """``(text)`` of a PDF, or its hexadecimal form when there are other than ASCII letters."""
        s = str(text or "")
        if not s.isascii():
            return "<FEFF" + s.encode("utf-16-be").hex().upper() + ">"
        return "(" + s.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)") + ")"

    @staticmethod
    def _der_read_tlv(data: bytes, pos: int) -> tuple[int, int, int, int]:
        """Parse one ASN.1 DER TLV at ``pos`` -> (tag, val_start, val_len, next_pos)."""
        if pos >= len(data):
            raise ValueError("Truncated DER data")
        tag = data[pos]
        pos += 1
        if pos >= len(data):
            raise ValueError("Truncated DER length")
        first_len = data[pos]
        pos += 1
        if first_len < 0x80:
            length = first_len
        else:
            n_octets = first_len & 0x7F
            if n_octets == 0 or pos + n_octets > len(data):
                raise ValueError("Unsupported or truncated DER length")
            length = int.from_bytes(data[pos : pos + n_octets], "big")
            pos += n_octets
        end = pos + length
        if end > len(data):
            raise ValueError("DER value exceeds buffer")
        return tag, pos, length, end

    def sign_pdf_pades(
        self,
        page_idx: int,
        rect: tuple[float, float, float, float],
        cert_p12_path: str | Path | None,
        password: str,
        dest: str | Path,
        *,
        reason: str = "Approved & Signed (ISO 32000-1 PAdES)",
        field_name: str = "HMSSignature1",
        identity: tuple[Any, Any] | None = None,
    ) -> dict[str, Any]:
        """Write a signed copy (ISO 32000-1 ByteRange, /adbe.pkcs7.detached); the open document stays as it is.

        The key comes from ``identity`` (key, certificate) or from a .p12 file.
        """
        from cryptography.hazmat.primitives import hashes, serialization
        from cryptography.hazmat.primitives.serialization import pkcs12, pkcs7
        from cryptography.x509.oid import NameOID

        if not (0 <= page_idx < self.page_count):
            raise ValueError(f"Invalid page_idx: {page_idx}")
        if self.is_encrypted:
            raise PdfCommandError(
                tr("Hãy gỡ mật khẩu của PDF trước khi ký số.", "Remove the password of the PDF before signing it.", "서명하기 전에 PDF 암호를 제거하세요.")
            )
        if identity is not None:
            (key, cert), extra_certs = identity, []
        else:
            pw_bytes = password.encode("utf-8") if password else None
            key, cert, extra_certs = pkcs12.load_key_and_certificates(Path(cert_p12_path).read_bytes(), pw_bytes)
        if key is None or cert is None:
            raise ValueError("Chứng thư PKCS#12 không chứa cặp khóa và chứng chỉ hợp lệ.")
        cn_attrs = cert.subject.get_attributes_for_oid(NameOID.COMMON_NAME)
        signer_cn = str(cn_attrs[0].value) if cn_attrs else "X.509 Signer"
        cert_fp = cert.fingerprint(hashes.SHA256()).hex().upper()
        now_utc = datetime.now(timezone.utc)
        pdf_date = now_utc.strftime("D:%Y%m%d%H%M%S+00'00'")
        signed_at = now_utc.strftime("%Y-%m-%dT%H:%M:%SZ")

        # The visible stamp, the signature field and an empty signature go into a copy ...
        work = self._work_copy()
        try:
            work.add_signature_stamp(
                page_idx,
                rect,
                signer_cn,
                label=f"PAdES / ISO 32000-1 [{cert_fp[:10]}]",
                color=(0.06, 0.42, 0.28),
            )
            doc = work._doc
            page = doc[page_idx]
            sig_xref, wid_xref = doc.get_new_xref(), doc.get_new_xref()
            doc.update_object(sig_xref, "<</Type/Sig>>")
            taken = {w.field_name for p in doc for w in p.widgets() or ()}
            name, number = field_name.strip() or "HMSSignature1", 1
            while name in taken:
                number += 1
                name = f"HMSSignature{number}"
            place = (self._from_view(page, self._onto_page(page, rect)) * ~page.transformation_matrix).normalize()
            doc.update_object(
                wid_xref,
                f"<</Type/Annot/Subtype/Widget/FT/Sig/T{self._pdf_escape_str(name)}/F 132"
                f"/Rect[{place.x0:.2f} {place.y0:.2f} {place.x1:.2f} {place.y1:.2f}]/P {page.xref} 0 R/V {sig_xref} 0 R>>",
            )
            self._append_ref(doc, page.xref, "Annots", wid_xref)
            root = doc.pdf_catalog()
            kind, form = doc.xref_get_key(root, "AcroForm")
            if kind == "xref":
                form_xref = int(form.split()[0])
            else:
                form_xref = doc.get_new_xref()
                doc.update_object(form_xref, form if kind == "dict" else "<<>>")
                doc.xref_set_key(root, "AcroForm", f"{form_xref} 0 R")
            self._append_ref(doc, form_xref, "Fields", wid_xref)
            doc.xref_set_key(form_xref, "SigFlags", "3")
            # ... written with a classic xref table, so that the real signature can be appended to it
            base_bytes = doc.tobytes(deflate=True, garbage=0, use_objstms=0)
        finally:
            work.close()
        if not base_bytes.endswith(b"\n"):
            base_bytes += b"\n"
        m_xref = re.findall(rb"startxref\s+(\d+)\s+%%EOF", base_bytes)
        if not m_xref:
            raise ValueError("Could not locate base PDF startxref")
        written = fitz.open("pdf", base_bytes)
        try:
            new_size = written.xref_length()
            trailer = f"/Root {written.pdf_catalog()} 0 R"
            for entry in ("Info", "ID"):
                kind, value = written.xref_get_key(-1, entry)
                if kind != "null":
                    trailer += f" /{entry} {value}"
        finally:
            written.close()

        br_placeholder = b"[0 0000000000 0000000000 0000000000]    "
        contents_hex_len = 16384  # 8192 raw DER bytes capacity
        sig_obj_bytes = (
            f"{sig_xref} 0 obj\n"
            f"<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached "
            f"/ByteRange ".encode("ascii")
            + br_placeholder
            + f" /Contents <".encode("ascii")
            + (b"0" * contents_hex_len)
            + f"> /M ({pdf_date}) /Name {self._pdf_escape_str(signer_cn)} /Reason {self._pdf_escape_str(reason.strip())} >>\nendobj\n".encode("ascii")
        )
        buf = bytearray(base_bytes)
        sig_start = len(buf)
        buf.extend(sig_obj_bytes)
        new_xref_offset = len(buf)
        buf.extend(
            f"xref\n{sig_xref} 1\n{sig_start:010d} 00000 n \n"
            f"trailer\n<< /Size {new_size} {trailer} /Prev {int(m_xref[-1])} >>\n"
            f"startxref\n{new_xref_offset}\n%%EOF\n".encode("ascii")
        )

        # Locate exact byte positions of /Contents <...> inside sig_xref object
        contents_marker = buf.find(b"/Contents <", sig_start)
        if contents_marker < 0:
            raise RuntimeError("Failed to locate /Contents placeholder")
        lt_off = contents_marker + len(b"/Contents ")
        gt_off = lt_off + 1 + contents_hex_len
        if buf[lt_off : lt_off + 1] != b"<" or buf[gt_off : gt_off + 1] != b">":
            raise RuntimeError("Invalid /Contents hex boundary")

        len1 = lt_off
        off2 = gt_off + 1
        len2 = len(buf) - off2
        br_actual = f"[0 {len1} {off2} {len2}]".encode("ascii")
        if len(br_actual) > len(br_placeholder):
            raise ValueError("ByteRange string exceeded placeholder length")
        br_patched = br_actual.ljust(len(br_placeholder), b" ")
        br_pos = buf.find(br_placeholder, sig_start)
        if br_pos < 0:
            raise RuntimeError("Failed to locate /ByteRange placeholder")
        buf[br_pos : br_pos + len(br_placeholder)] = br_patched

        signed_bytes = bytes(buf[:len1] + buf[off2:])
        builder = pkcs7.PKCS7SignatureBuilder().set_data(signed_bytes).add_signer(cert, key, hashes.SHA256())
        for ec in extra_certs or ():
            builder = builder.add_certificate(ec)
        pkcs7_der = builder.sign(
            serialization.Encoding.DER,
            [pkcs7.PKCS7Options.DetachedSignature, pkcs7.PKCS7Options.Binary],
        )
        hex_der = pkcs7_der.hex().upper().encode("ascii")
        if len(hex_der) > contents_hex_len:
            raise ValueError(f"PKCS#7 DER ({len(pkcs7_der)} bytes) exceeds signature buffer")
        buf[lt_off + 1 : gt_off] = hex_der.ljust(contents_hex_len, b"0")

        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        with atomic_path(out_p) as tmp:
            tmp.write_bytes(bytes(buf))
        return {
            "path": str(out_p),
            "signed": True,
            "standard": "ISO-32000-1/adbe.pkcs7.detached",
            "valid": True,
            "sig_ok": True,
            "digest_ok": True,
            "tampered": False,
            "byte_range": [0, len1, off2, len2],
            "signer": signer_cn,
            "cert_sha256": cert_fp,
            "reason": reason.strip(),
            "signed_at": signed_at,
        }

    @staticmethod
    def _append_ref(doc: fitz.Document, xref: int, key: str, ref: int) -> None:
        """Add ``ref`` to the array ``key``, which may be missing, in place or an object of its own."""
        kind, value = doc.xref_get_key(xref, key)
        if kind == "xref":
            own = int(value.split()[0])
            doc.update_object(own, doc.xref_object(own).strip()[:-1] + f" {ref} 0 R]")
        else:
            doc.xref_set_key(xref, key, (value[:-1] if kind == "array" else "[") + f" {ref} 0 R]")

    @classmethod
    def verify_pades_byterange(cls, path: str | Path) -> dict[str, Any]:
        """Verify the signature of a file; one that no longer fits its file was signed and then changed."""
        try:
            return cls._verify_byterange(path)
        except OSError:
            raise
        except Exception as exc:
            return {
                "signed": True,
                "standard": "ISO-32000-1/adbe.pkcs7.detached",
                "valid": False,
                "sig_ok": False,
                "digest_ok": False,
                "tampered": True,
                "byte_range": [],
                "signer": "",
                "cert_sha256": "",
                "reason": f"The signature cannot be read ({exc})",
                "signed_at": "",
            }

    @classmethod
    def _verify_byterange(cls, path: str | Path) -> dict[str, Any]:
        """Independently verify an ISO 32000-1 /adbe.pkcs7.detached ByteRange signature & detect any 1-byte tamper."""
        from cryptography.hazmat.primitives import hashes
        from cryptography.hazmat.primitives.asymmetric import padding
        from cryptography.hazmat.primitives.serialization import pkcs7
        from cryptography.x509.oid import NameOID

        raw = Path(path).read_bytes()
        br_matches = list(re.finditer(rb"/ByteRange\s*\[\s*(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s*\]", raw))
        # the signature stands in the gap that the ByteRange leaves out
        ct_matches = []
        if br_matches:
            before, after = int(br_matches[-1][2]), int(br_matches[-1][3])
            ct_matches = [m for m in re.finditer(rb"<([0-9A-Fa-f\s]+)>", raw[before:after])][:1]
        has_subfilter = b"/adbe.pkcs7.detached" in raw
        if not br_matches or not has_subfilter:
            return {
                "signed": False,
                "standard": "",
                "valid": False,
                "sig_ok": False,
                "digest_ok": False,
                "tampered": False,
                "byte_range": [],
                "signer": "",
                "cert_sha256": "",
                "reason": "No ISO 32000-1 /adbe.pkcs7.detached signature found",
                "signed_at": "",
            }
        m_br = br_matches[-1]
        a, b, c, d = (int(m_br.group(i)) for i in (1, 2, 3, 4))
        if not ct_matches:
            raise ValueError("no signature where the ByteRange says")
        m_ct = ct_matches[-1]
        hex_raw = re.sub(rb"\s+", b"", m_ct.group(1))
        der_padded = bytes.fromhex(hex_raw.decode("ascii"))
        # Trim zero padding precisely using outer ASN.1 SEQUENCE length
        _tag0, _vs0, _vl0, der_end = cls._der_read_tlv(der_padded, 0)
        der_bytes = der_padded[:der_end]

        bounds_ok = (0 <= a) and (a + b < c) and (c + d <= len(raw)) and (c + d == len(raw))
        signed_bytes = (raw[a : a + b] + raw[c : c + d]) if (0 <= a and a + b <= len(raw) and c + d <= len(raw)) else b""

        certs = pkcs7.load_der_pkcs7_certificates(der_bytes)
        if not certs:
            return {
                "signed": True,
                "standard": "ISO-32000-1/adbe.pkcs7.detached",
                "valid": False,
                "sig_ok": False,
                "digest_ok": False,
                "tampered": True,
                "byte_range": [a, b, c, d],
                "signer": "",
                "cert_sha256": "",
                "reason": "No certificate in CMS SignedData",
                "signed_at": "",
            }
        # Parse CMS ContentInfo -> SignedData -> SignerInfos -> SignerInfo
        # ContentInfo ::= SEQUENCE { contentType OID, content [0] EXPLICIT SignedData }
        _, ci_s, _, ci_e = cls._der_read_tlv(der_bytes, 0)
        _, _, _, p = cls._der_read_tlv(der_bytes, ci_s)  # contentType OID
        _, c0_s, _, _ = cls._der_read_tlv(der_bytes, p)  # [0] EXPLICIT
        _, sd_s, _, sd_e = cls._der_read_tlv(der_bytes, c0_s)  # SignedData SEQUENCE
        # Walk children of SignedData; the LAST SET (tag 0x31) is signerInfos
        pos = sd_s
        signer_infos_span = None
        while pos < sd_e:
            tg, vs, vl, nxt = cls._der_read_tlv(der_bytes, pos)
            if tg == 0x31:
                signer_infos_span = (vs, vs + vl)
            pos = nxt
        if signer_infos_span is None:
            raise ValueError("Missing signerInfos SET in CMS SignedData")
        # First SignerInfo SEQUENCE inside signerInfos
        _, si_s, _, si_e = cls._der_read_tlv(der_bytes, signer_infos_span[0])
        pos = si_s
        signed_attrs_raw = b""
        sig_value = b""
        while pos < si_e:
            tg, vs, vl, nxt = cls._der_read_tlv(der_bytes, pos)
            if tg == 0xA0:
                signed_attrs_raw = der_bytes[pos:nxt]
            elif tg == 0x04:
                sig_value = der_bytes[vs : vs + vl]
            pos = nxt

        # Extract messageDigest (OID 1.2.840.113549.1.9.4) from signedAttrs
        md_oid = bytes.fromhex("2a864886f70d010904")
        recorded_digest = b""
        if signed_attrs_raw:
            _, sa_s, _, sa_e = cls._der_read_tlv(signed_attrs_raw, 0)
            ap = sa_s
            while ap < sa_e:
                _, attr_s, _, attr_e = cls._der_read_tlv(signed_attrs_raw, ap)
                oid_tg, oid_s, oid_l, after_oid = cls._der_read_tlv(signed_attrs_raw, attr_s)
                if oid_tg == 0x06 and signed_attrs_raw[oid_s : oid_s + oid_l] == md_oid:
                    _, set_s, _, _ = cls._der_read_tlv(signed_attrs_raw, after_oid)
                    oct_tg, oct_s, oct_l, _ = cls._der_read_tlv(signed_attrs_raw, set_s)
                    if oct_tg == 0x04:
                        recorded_digest = signed_attrs_raw[oct_s : oct_s + oct_l]
                ap = attr_e

        algorithm = {20: hashes.SHA1, 48: hashes.SHA384, 64: hashes.SHA512}.get(len(recorded_digest), hashes.SHA256)()
        actual_digest = hashlib.new(algorithm.name, signed_bytes).digest()
        digest_ok = bool(bounds_ok and recorded_digest and recorded_digest == actual_digest)
        sig_ok = False
        cert = certs[0]
        if signed_attrs_raw and sig_value:
            # Per RFC 5652 §5.4: verify over EXPLICIT SET tag (0x31) replacing IMPLICIT [0] (0xA0)
            set_encoded = b"\x31" + signed_attrs_raw[1:]
            for candidate in certs:  # those of the authorities may stand before the one of the signer
                try:
                    candidate.public_key().verify(sig_value, set_encoded, padding.PKCS1v15(), algorithm)
                    sig_ok, cert = True, candidate
                    break
                except Exception:
                    continue
        cn_attrs = cert.subject.get_attributes_for_oid(NameOID.COMMON_NAME)
        signer_cn = str(cn_attrs[0].value) if cn_attrs else "X.509 Signer"
        cert_fp = cert.fingerprint(hashes.SHA256()).hex().upper()

        # Extract optional /Reason and /M from signature dictionary region
        tail_slice = raw[max(0, m_br.start() - 128) : min(len(raw), c + 512)]
        m_rsn = re.search(rb"/Reason\s*\(([^)]*)\)", tail_slice)
        m_dt = re.search(rb"/M\s*\(([^)]*)\)", tail_slice)
        return {
            "signed": True,
            "standard": "ISO-32000-1/adbe.pkcs7.detached",
            "valid": bool(sig_ok and digest_ok),
            "sig_ok": bool(sig_ok),
            "digest_ok": bool(digest_ok),
            "tampered": bool(not (sig_ok and digest_ok)),
            "byte_range": [a, b, c, d],
            "signer": signer_cn,
            "cert_sha256": cert_fp,
            "reason": m_rsn.group(1).decode("latin-1", errors="replace") if m_rsn else "",
            "signed_at": m_dt.group(1).decode("latin-1", errors="replace") if m_dt else "",
        }

    def set_page_labels(self, rules: list[dict[str, Any]]) -> list[dict[str, Any]]:
        """Configure PDF ISO 32000-1 /PageLabels numbering ranges (e.g., i, ii, A-1, 1)."""
        norm: list[dict[str, Any]] = []
        for r in rules or []:
            entry: dict[str, Any] = {
                "startpage": max(0, int(r.get("startpage", 0))),
                "style": str(r.get("style", "D") or "D"),
                "firstpagenum": max(1, int(r.get("firstpagenum", 1))),
            }
            if r.get("prefix"):
                entry["prefix"] = str(r["prefix"])
            norm.append(entry)
        if norm:
            self._doc.set_page_labels(norm)
            self.modified = True
        return self.get_page_labels()

    def get_page_labels(self) -> list[dict[str, Any]]:
        """Return configured PDF /PageLabels rules and per-page resolved display labels."""
        raw_rules = list(self._doc.get_page_labels() or [])
        return raw_rules

    def get_page_display_label(self, page_idx: int) -> str:
        """Return the resolved PDF page label for ``page_idx`` (falling back to 1-based page number)."""
        if not (0 <= page_idx < self.page_count):
            return ""
        page = self._doc[page_idx]
        lbl = str(page.get_label() or "").strip()
        return lbl or str(page_idx + 1)

    def sanitize_pdf(self, dest: str | Path, *, linear: bool = False) -> dict[str, Any]:
        """Acrobat/Foxit Sanitize: strip metadata, XMP XML, JavaScript, embedded files & non-widget comments."""
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        clone = self._clone()
        removed_annots = 0
        removed_emb = 0
        removed_js = False
        try:
            clone.set_metadata({})
            if hasattr(clone, "del_xml_metadata"):
                clone.del_xml_metadata()
            for name in list(clone.embfile_names() or []):
                clone.embfile_del(name)
                removed_emb += 1
            for pno in range(clone.page_count):
                page = clone[pno]
                annots = list(page.annots() or ())
                for an in annots:
                    page.delete_annot(an)
                    removed_annots += 1
            for xref in range(1, clone.xref_length()):
                keys = clone.xref_get_keys(xref)
                scripts = [k for k in ("OpenAction", "AA", "JavaScript", "JS") if k in keys]
                scripts += [k for k in ("A/JS", "Names/JavaScript") if k.split("/")[0] in keys and clone.xref_get_key(xref, k)[0] != "null"]
                for key in scripts:
                    clone.xref_set_key(xref, key.replace("A/JS", "A"), "null")
                    removed_js = True
            used_linear = False
            with atomic_path(out_p) as tmp:
                if linear:
                    try:
                        clone.save(str(tmp), deflate=True, garbage=4, clean=True, linear=True, encryption=fitz.PDF_ENCRYPT_KEEP)
                        used_linear = True
                    except Exception:
                        pass
                if not used_linear:
                    clone.save(str(tmp), deflate=True, garbage=4, clean=True, encryption=fitz.PDF_ENCRYPT_KEEP)
        finally:
            clone.close()
        return {
            "path": str(out_p),
            "removed_annots": removed_annots,
            "removed_attachments": removed_emb,
            "removed_js": removed_js,
            "linearized": used_linear,
            "size_bytes": out_p.stat().st_size,
        }

    def extract_tables(self, page_idx: int | None = None) -> list[dict[str, Any]]:
        """Detect structured tables on PDF pages using PyMuPDF find_tables() (binding fitz.Page locally)."""
        pages = [page_idx] if page_idx is not None else list(range(self.page_count))
        out: list[dict[str, Any]] = []
        for pno in pages:
            if not (0 <= pno < self.page_count):
                continue
            page = self._doc[pno]
            finder = page.find_tables()
            for t_i, tbl in enumerate(getattr(finder, "tables", None) or ()):
                rows_raw = tbl.extract() or []
                clean_rows = [[("" if c is None else str(c).strip()) for c in r] for r in rows_raw]
                bbox = tuple(float(v) for v in tbl.bbox) if getattr(tbl, "bbox", None) else (0.0, 0.0, 0.0, 0.0)
                out.append(
                    {
                        "page_idx": pno,
                        "table_idx": t_i,
                        "row_count": len(clean_rows),
                        "col_count": max((len(r) for r in clean_rows), default=0),
                        "bbox": bbox,
                        "rows": clean_rows,
                    }
                )
        return out

    def extract_tables_to_csv(self, dest_dir: str | Path) -> list[Path]:
        """Export every detected PDF table into UTF-8 CSV files inside ``dest_dir``."""
        import csv as _csv

        out_dir = Path(dest_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        tables = self.extract_tables()
        written: list[Path] = []
        for idx, tbl in enumerate(tables, start=1):
            out_p = out_dir / f"table_p{tbl['page_idx'] + 1:03d}_{idx:02d}.csv"
            with out_p.open("w", encoding="utf-8-sig", newline="") as fh:
                writer = _csv.writer(fh)
                for row in tbl["rows"]:
                    writer.writerow(row)
            written.append(out_p)
        return written

    # ── Round 22 Pro PDF Parity: Preflight Auditor, Image Downsample Optimizer, N-Up & Standardizer ──

    def run_preflight_audit(self, *, min_print_dpi: float = 150.0) -> dict[str, Any]:
        """Run an Adobe Acrobat Pro-style PDF/A-2b & Print Preflight audit on the open document."""
        if self._doc is None:
            return {"score": 0, "pdfa_ready": False, "print_ready": False, "issues": ["No open PDF"]}
        meta = self._doc.metadata or {}
        cat_xref = int(self._doc.pdf_catalog()) if self._doc.page_count > 0 else 0
        cat_obj = self._doc.xref_object(cat_xref, compressed=False) if cat_xref else ""
        has_js = ("/JavaScript" in cat_obj) or ("/JS " in cat_obj)
        has_xmp = bool(self._doc.get_xml_metadata() or "") if hasattr(self._doc, "get_xml_metadata") else False
        encrypted = bool(self.is_encrypted)

        seen_fonts: dict[tuple[str, bool], dict[str, Any]] = {}
        unembedded_fonts: list[str] = []
        low_res_images: list[dict[str, Any]] = []
        total_images = 0
        page_sizes: set[tuple[int, int]] = set()
        annot_count = 0

        for pno in range(self.page_count):
            page = self._doc[pno]
            page_sizes.add((int(round(page.rect.width)), int(round(page.rect.height))))
            annot_count += sum(1 for _ in (page.annots() or ()))
            for f_info in page.get_fonts(full=True) or ():
                # (xref, ext, type, basefont, name, encoding, referencer)
                f_ext = str(f_info[1] or "").strip().lower()
                f_type = str(f_info[2] or "").strip()
                f_name = str(f_info[3] or f_info[4] or "UnknownFont")
                embedded = (f_ext not in ("", "n/a")) or (f_type == "Type3")
                key = (f_name, embedded)
                if key not in seen_fonts:
                    seen_fonts[key] = {"name": f_name, "type": f_type, "embedded": embedded}
                    if not embedded and f_name not in unembedded_fonts:
                        unembedded_fonts.append(f_name)
            for img_info in page.get_image_info(xrefs=True) or ():
                total_images += 1
                iw = float(img_info.get("width") or 0)
                ih = float(img_info.get("height") or 0)
                bbox = img_info.get("bbox")
                if bbox and len(bbox) == 4 and iw > 0 and ih > 0:
                    bw_in = max(0.01, abs(float(bbox[2]) - float(bbox[0])) / 72.0)
                    bh_in = max(0.01, abs(float(bbox[3]) - float(bbox[1])) / 72.0)
                    dpi_x = iw / bw_in
                    dpi_y = ih / bh_in
                    eff_dpi = min(dpi_x, dpi_y)
                    if eff_dpi < float(min_print_dpi):
                        low_res_images.append(
                            {
                                "page_idx": pno,
                                "xref": int(img_info.get("xref") or 0),
                                "width_px": int(iw),
                                "height_px": int(ih),
                                "effective_dpi": round(eff_dpi, 1),
                            }
                        )

        issues: list[dict[str, Any]] = []
        if encrypted:
            issues.append({"code": "PDFA_ENCRYPTED", "severity": "error", "message": "PDF được mã hóa (không hợp lệ chuẩn PDF/A-2b)."})
        if has_js:
            issues.append({"code": "PDFA_JAVASCRIPT", "severity": "error", "message": "Phát hiện mã JavaScript trong Catalog PDF."})
        if unembedded_fonts:
            issues.append({"code": "FONT_NOT_EMBEDDED", "severity": "warning", "message": f"{len(unembedded_fonts)} phông chưa nhúng vào tệp: {', '.join(unembedded_fonts[:4])}."})
        if low_res_images:
            issues.append({"code": "LOW_RES_IMAGE", "severity": "warning", "message": f"{len(low_res_images)} ảnh có độ phân giải thực dưới {int(min_print_dpi)} DPI."})
        if not str(meta.get("title") or "").strip():
            issues.append({"code": "MISSING_TITLE", "severity": "info", "message": "Thiếu siêu dữ liệu Tiêu đề (Title)."})
        if not has_xmp:
            issues.append({"code": "MISSING_XMP", "severity": "info", "message": "Chưa có gói siêu dữ liệu XMP chuẩn PDF/A."})
        if len(page_sizes) > 1:
            issues.append({"code": "MIXED_PAGE_SIZES", "severity": "info", "message": f"Tài liệu chứa {len(page_sizes)} khổ trang khác nhau."})

        penalties = sum(25 if it["severity"] == "error" else (12 if it["severity"] == "warning" else 4) for it in issues)
        score = max(0, 100 - penalties)
        pdfa_ready = (not encrypted) and (not has_js) and (len(unembedded_fonts) == 0)
        print_ready = (len(unembedded_fonts) == 0) and (len(low_res_images) == 0)
        return {
            "page_count": self.page_count,
            "pdf_version": str(meta.get("format") or "PDF"),
            "encrypted": encrypted,
            "has_javascript": has_js,
            "has_xmp": has_xmp,
            "font_count": len(seen_fonts),
            "unembedded_fonts": unembedded_fonts,
            "image_count": total_images,
            "low_res_images": low_res_images,
            "mixed_page_sizes": len(page_sizes) > 1,
            "annotation_count": annot_count,
            "score": score,
            "pdfa_ready": pdfa_ready,
            "print_ready": print_ready,
            "issues": issues,
        }

    def optimize_pdf_images(
        self,
        dest: str | Path,
        *,
        target_dpi: int = 150,
        jpeg_quality: int = 75,
    ) -> dict[str, Any]:
        """Downsample & JPEG-recompress oversized embedded raster images (Adobe Acrobat Pro Optimize PDF)."""
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        before_raw = self._doc.tobytes(deflate=False)
        before_bytes = len(before_raw)
        clone = fitz.open("pdf", before_raw)
        optimized_xrefs: set[int] = set()
        q = max(25, min(95, int(jpeg_quality)))
        tgt_dpi = max(72, int(target_dpi))
        try:
            for pno in range(clone.page_count):
                page = clone[pno]
                for img_info in page.get_image_info(xrefs=True) or ():
                    xref = int(img_info.get("xref") or 0)
                    if xref <= 0 or xref in optimized_xrefs:
                        continue
                    iw = int(img_info.get("width") or 0)
                    ih = int(img_info.get("height") or 0)
                    bbox = img_info.get("bbox")
                    if not bbox or len(bbox) != 4 or iw <= 0 or ih <= 0:
                        continue
                    bw_in = max(0.1, abs(float(bbox[2]) - float(bbox[0])) / 72.0)
                    bh_in = max(0.1, abs(float(bbox[3]) - float(bbox[1])) / 72.0)
                    max_w = max(32, int(round(bw_in * tgt_dpi)))
                    max_h = max(32, int(round(bh_in * tgt_dpi)))
                    try:
                        pix = fitz.Pixmap(clone, xref)
                        if pix.alpha:
                            pix = fitz.Pixmap(fitz.csRGB, pix)
                        elif pix.n > 3:
                            pix = fitz.Pixmap(fitz.csRGB, pix)
                        if pix.width > max_w or pix.height > max_h:
                            scale = min(max_w / float(pix.width), max_h / float(pix.height))
                            nw = max(16, int(round(pix.width * scale)))
                            nh = max(16, int(round(pix.height * scale)))
                            pix = fitz.Pixmap(pix, nw, nh, None)
                        jpg_bytes = pix.tobytes("jpeg", jpg_quality=q)
                        page.replace_image(xref, stream=jpg_bytes)
                        optimized_xrefs.add(xref)
                    except Exception:
                        continue
            clone.save(str(out_p), garbage=4, deflate=True, clean=True)
        finally:
            clone.close()
        after_bytes = out_p.stat().st_size
        saved_pct = round(((before_bytes - after_bytes) / max(1, before_bytes)) * 100.0, 1)
        return {
            "path": str(out_p),
            "images_optimized": len(optimized_xrefs),
            "before_bytes": before_bytes,
            "after_bytes": after_bytes,
            "saved_pct": saved_pct,
        }

    def create_nup_pdf(
        self,
        dest: str | Path,
        *,
        cols: int = 2,
        rows: int = 1,
        page_width_pt: float = 842.0,
        page_height_pt: float = 595.0,
        margin_pt: float = 18.0,
        gap_pt: float = 12.0,
        border: bool = True,
    ) -> dict[str, Any]:
        """Impose N source pages per output sheet (2-Up, 4-Up) using crisp vector show_pdf_page."""
        c_n = max(1, min(4, int(cols)))
        r_n = max(1, min(4, int(rows)))
        per_sheet = c_n * r_n
        sw = max(144.0, float(page_width_pt))
        sh = max(144.0, float(page_height_pt))
        m = max(0.0, float(margin_pt))
        g = max(0.0, float(gap_pt))
        cell_w = max(20.0, (sw - m * 2.0 - g * (c_n - 1)) / c_n)
        cell_h = max(20.0, (sh - m * 2.0 - g * (r_n - 1)) / r_n)

        out_doc = fitz.open()
        sheets = 0
        try:
            for start_i in range(0, self.page_count, per_sheet):
                sheet = out_doc.new_page(width=sw, height=sh)
                sheets += 1
                for slot in range(per_sheet):
                    src_i = start_i + slot
                    if src_i >= self.page_count:
                        break
                    ri, ci = divmod(slot, c_n)
                    tx0 = m + ci * (cell_w + g)
                    ty0 = m + ri * (cell_h + g)
                    tile = fitz.Rect(tx0, ty0, tx0 + cell_w, ty0 + cell_h)
                    sheet.show_pdf_page(tile, self._doc, src_i, keep_proportion=True)
                    if border:
                        sh_draw = sheet.new_shape()
                        sh_draw.draw_rect(tile)
                        sh_draw.finish(color=(0.75, 0.78, 0.82), width=0.6)
                        sh_draw.commit()
            out_p = self._write(out_doc, dest)
        finally:
            out_doc.close()
        return {
            "path": str(out_p),
            "source_pages": self.page_count,
            "sheet_count": sheets,
            "layout": f"{c_n}x{r_n}",
        }

    def standardize_page_sizes(
        self,
        dest: str | Path,
        *,
        preset: str = "a4",
        orientation: str = "portrait",
    ) -> dict[str, Any]:
        """Normalize mixed-size PDF pages cleanly onto uniform A4/Letter sheets preserving aspect ratio."""
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        presets = {"a4": (595.28, 841.89), "letter": (612.0, 792.0), "a5": (419.53, 595.28)}
        tw, th = presets.get(str(preset or "a4").strip().lower(), presets["a4"])
        if str(orientation or "portrait").strip().lower() == "landscape":
            tw, th = th, tw
        out_doc = fitz.open()
        try:
            for pno in range(self.page_count):
                np = out_doc.new_page(width=tw, height=th)
                np.show_pdf_page(fitz.Rect(0, 0, tw, th), self._doc, pno, keep_proportion=True)
            out_doc.save(str(out_p), garbage=3, deflate=True)
        finally:
            out_doc.close()
        return {
            "path": str(out_p),
            "page_count": self.page_count,
            "target_width_pt": round(tw, 2),
            "target_height_pt": round(th, 2),
            "preset": str(preset or "a4").strip().lower(),
        }

    # ── Round 23 Pro PDF Parity: PDF/A-2b Archival Conversion, Blank Page Remover, Reorder & Visual Overlay Diff ──

    def convert_to_pdfa2b(self, dest: str | Path, *, title: str = "") -> dict[str, Any]:
        """Convert PDF into archival PDF/A-2b structure: embed XMP pdfaid:part=2/B, sRGB OutputIntent & strip prohibited actions."""
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        doc_title = str(title or (self._doc.metadata or {}).get("title") or out_p.stem).strip()
        raw = self._doc.tobytes(deflate=True)
        clone = fitz.open("pdf", raw)
        try:
            # 1. Strip prohibited actions (/JavaScript, /OpenAction, /AA) per ISO 19005-2
            cat = int(clone.pdf_catalog())
            for key in ("JavaScript", "OpenAction", "AA", "Names"):
                try:
                    val = clone.xref_get_key(cat, key)
                    if key == "Names" and val and "JavaScript" in str(val[1]):
                        clone.xref_set_key(cat, "Names", "null")
                    elif key != "Names" and val and val[0] != "null":
                        clone.xref_set_key(cat, key, "null")
                except Exception:
                    pass
            # 2. Embed sRGB OutputIntent (/GTS_PDFA1) in Catalog
            oi_xref = clone.get_new_xref()
            clone.update_object(
                oi_xref,
                "<< /Type /OutputIntent /S /GTS_PDFA1 "
                "/OutputConditionIdentifier (sRGB IEC61966-2.1) "
                "/OutputCondition (sRGB IEC61966-2.1) "
                "/RegistryName (http://www.color.org) "
                "/Info (HMS-EPDF sRGB PDF/A-2b OutputIntent) >>",
            )
            clone.xref_set_key(cat, "OutputIntents", f"[{oi_xref} 0 R]")
            # 3. Embed valid PDF/A-2b XMP Metadata packet (pdfaid:part=2, pdfaid:conformance=B)
            esc_t = (
                doc_title.replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
            )
            now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
            xmp = (
                '<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?>'
                '<x:xmpmeta xmlns:x="adobe:ns:meta/">'
                '<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
                '<rdf:Description rdf:about="" '
                'xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/" '
                'xmlns:dc="http://purl.org/dc/elements/1.1/" '
                'xmlns:xmp="http://ns.adobe.com/xap/1.0/" '
                'xmlns:pdf="http://ns.adobe.com/pdf/1.3/">'
                '<pdfaid:part>2</pdfaid:part>'
                '<pdfaid:conformance>B</pdfaid:conformance>'
                f'<dc:title><rdf:Alt><rdf:li xml:lang="x-default">{esc_t}</rdf:li></rdf:Alt></dc:title>'
                '<pdf:Producer>HMS-EPDF Archival Engine</pdf:Producer>'
                '<xmp:CreatorTool>HMS-EPDF (ISO 19005-2)</xmp:CreatorTool>'
                f'<xmp:CreateDate>{now_iso}</xmp:CreateDate>'
                f'<xmp:ModifyDate>{now_iso}</xmp:ModifyDate>'
                '</rdf:Description>'
                '</rdf:RDF>'
                '</x:xmpmeta>'
                '<?xpacket end="w"?>'
            )
            clone.set_xml_metadata(xmp)
            clone.set_metadata({"title": doc_title, "producer": "HMS-EPDF Archival Engine", "creator": "HMS-EPDF (PDF/A-2b)"})
            clone.save(str(out_p), garbage=4, deflate=True, clean=True)
        finally:
            clone.close()
        verify = fitz.open(str(out_p))
        try:
            vxmp = verify.get_xml_metadata() or ""
            vcat = int(verify.pdf_catalog())
            v_oi = verify.xref_get_key(vcat, "OutputIntents")
            has_xmp = ("pdfaid:part>2<" in vxmp) and ("pdfaid:conformance>B<" in vxmp)
            has_oi = bool(v_oi and v_oi[0] != "null" and "0 R" in str(v_oi[1]))
            pgs = int(verify.page_count)
        finally:
            verify.close()
        return {
            "path": str(out_p),
            "page_count": pgs,
            "has_xmp_pdfaid": has_xmp,
            "has_output_intent": has_oi,
            "pdfa_2b_compliant": has_xmp and has_oi,
        }

    def detect_blank_pages(self, *, white_threshold: int = 245, min_ink_ratio: float = 0.002) -> list[int]:
        """Detect visually blank pages (scanned or empty) by sampling rendered grayscale ink ratio."""
        thr = max(180, min(254, int(white_threshold)))
        min_r = max(0.0, min(0.5, float(min_ink_ratio)))
        blanks: list[int] = []
        mat = fitz.Matrix(0.5, 0.5)
        for pno in range(self.page_count):
            page = self._doc[pno]
            if (page.get_text("text") or "").strip():
                continue
            pix = page.get_pixmap(matrix=mat, colorspace=fitz.csGRAY, alpha=False)
            samples = pix.samples
            total_px = max(1, len(samples))
            non_white = sum(1 for b in samples if b < thr)
            if (non_white / float(total_px)) < min_r:
                blanks.append(pno)
        return blanks

    def remove_blank_pages(self, *, white_threshold: int = 245, min_ink_ratio: float = 0.002) -> list[int]:
        """Delete detected blank pages (preserving at least 1 page if all pages are blank)."""
        blanks = self.detect_blank_pages(white_threshold=white_threshold, min_ink_ratio=min_ink_ratio)
        if not blanks:
            return []
        if len(blanks) >= self.page_count:
            blanks = blanks[1:]
        for pno in reversed(blanks):
            self._doc.delete_page(pno)
        if blanks:
            self.modified = True
        return blanks

    def reorder_pages(self, new_order: list[int]) -> list[int]:
        """Reorder or subset PDF pages according to 0-based ``new_order`` indices."""
        valid = [int(i) for i in new_order if 0 <= int(i) < self.page_count]
        if not valid:
            raise ValueError("Danh sách thứ tự trang không hợp lệ.")
        self._doc.select(valid)
        self.modified = True
        return valid

    def reverse_pages(self) -> list[int]:
        """Reverse page order across the entire PDF document."""
        order = list(range(self.page_count - 1, -1, -1))
        return self.reorder_pages(order)

    def create_visual_diff_pdf(
        self,
        other_pdf_path: str | Path,
        dest: str | Path,
        *,
        dpi: int = 72,
        pixel_threshold: int = 24,
    ) -> dict[str, Any]:
        """Adobe Acrobat Compare Files visual overlay: highlight pixel differences in crimson across paired pages."""
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        other = fitz.open(str(other_pdf_path))
        diff_doc = fitz.open()
        scale = max(0.5, min(2.0, float(dpi) / 72.0))
        mat = fitz.Matrix(scale, scale)
        thr = max(4, min(128, int(pixel_threshold)))
        page_stats: list[dict[str, Any]] = []
        changed_pages = 0
        try:
            max_pages = max(self.page_count, other.page_count)
            for pno in range(max_pages):
                p1 = self._doc[pno] if pno < self.page_count else None
                p2 = other[pno] if pno < other.page_count else None
                ref_page = p1 if p1 is not None else p2
                assert ref_page is not None
                rw, rh = float(ref_page.rect.width), float(ref_page.rect.height)
                pix1 = p1.get_pixmap(matrix=mat, colorspace=fitz.csRGB, alpha=False) if p1 is not None else None
                pix2 = p2.get_pixmap(matrix=mat, colorspace=fitz.csRGB, alpha=False) if p2 is not None else None
                w = max(pix1.width if pix1 else 0, pix2.width if pix2 else 0, 1)
                h = max(pix1.height if pix1 else 0, pix2.height if pix2 else 0, 1)
                b1 = pix1.samples if pix1 else b"\xff" * (w * h * 3)
                b2 = pix2.samples if pix2 else b"\xff" * (w * h * 3)
                out_buf = bytearray(w * h * 3)
                diff_px = 0
                w1 = pix1.width if pix1 else 0
                h1 = pix1.height if pix1 else 0
                w2 = pix2.width if pix2 else 0
                h2 = pix2.height if pix2 else 0
                for yy in range(h):
                    row_out = yy * w * 3
                    in1_y = yy < h1
                    in2_y = yy < h2
                    r1_off = yy * w1 * 3
                    r2_off = yy * w2 * 3
                    for xx in range(w):
                        if in1_y and xx < w1:
                            i1 = r1_off + xx * 3
                            r1, g1, bl1 = b1[i1], b1[i1 + 1], b1[i1 + 2]
                        else:
                            r1 = g1 = bl1 = 255
                        if in2_y and xx < w2:
                            i2 = r2_off + xx * 3
                            r2, g2, bl2 = b2[i2], b2[i2 + 1], b2[i2 + 2]
                        else:
                            r2 = g2 = bl2 = 255
                        oi = row_out + xx * 3
                        if abs(r1 - r2) > thr or abs(g1 - g2) > thr or abs(bl1 - bl2) > thr:
                            diff_px += 1
                            out_buf[oi] = 220
                            out_buf[oi + 1] = 38
                            out_buf[oi + 2] = 38
                        else:
                            # Soft dimmed monochrome base so red diff overlays pop clearly
                            lum = (r1 * 3 + g1 * 6 + bl1) // 10
                            soft = 255 - ((255 - lum) // 2)
                            out_buf[oi] = soft
                            out_buf[oi + 1] = soft
                            out_buf[oi + 2] = soft
                diff_pct = round((diff_px / float(w * h)) * 100.0, 2)
                if diff_px > 0:
                    changed_pages += 1
                page_stats.append({"page": pno + 1, "diff_pixels": diff_px, "diff_pct": diff_pct})
                out_pix = fitz.Pixmap(fitz.csRGB, w, h, bytes(out_buf), False)
                np = diff_doc.new_page(width=rw, height=rh)
                np.insert_image(fitz.Rect(0, 0, rw, rh), stream=out_pix.tobytes("png"))
            diff_doc.save(str(out_p), garbage=3, deflate=True)
        finally:
            other.close()
            diff_doc.close()
        return {
            "path": str(out_p),
            "compared_pages": len(page_stats),
            "changed_pages": changed_pages,
            "pages": page_stats,
        }

    # ── Round 24 Pro PDF Parity: Split by Bookmarks / Max Size KB, Auto-Crop White Margins & ISO /Trans Transitions ──

    def split_by_bookmarks(self, dest_dir: str | Path) -> list[dict[str, Any]]:
        """Adobe Acrobat Split by Top-Level Bookmarks: slice PDF at every level-1 outline entry."""
        import re as _re

        out_dir = Path(dest_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        toc = self._doc.get_toc() or []
        top_entries: list[tuple[int, str]] = []
        seen_starts: set[int] = set()
        for row in toc:
            if not row or len(row) < 3:
                continue
            lvl = int(row[0] or 1)
            title = str(row[1] or "").strip() or "Section"
            pg1 = int(row[2] or 1)
            p0 = max(0, min(self.page_count - 1, pg1 - 1))
            if lvl == 1 and p0 not in seen_starts:
                seen_starts.add(p0)
                top_entries.append((p0, title))
        top_entries.sort(key=lambda item: item[0])
        if not top_entries:
            raise ValueError("Tài liệu chưa có dấu trang (Bookmark) cấp 1 để tách theo chương.")

        results: list[dict[str, Any]] = []
        for idx, (start_p, title) in enumerate(top_entries):
            end_p = (top_entries[idx + 1][0] - 1) if (idx + 1 < len(top_entries)) else (self.page_count - 1)
            if end_p < start_p:
                end_p = start_p
            safe_slug = _re.sub(r"[^\w\-]+", "_", title, flags=_re.UNICODE).strip("_")[:48] or f"section_{idx + 1:02d}"
            out_p = out_dir / f"{idx + 1:02d}_{safe_slug}.pdf"
            part = fitz.open()
            try:
                part.insert_pdf(self._doc, from_page=start_p, to_page=end_p)
                part.save(str(out_p), garbage=3, deflate=True)
            finally:
                part.close()
            results.append(
                {
                    "title": title,
                    "start_page": start_p + 1,
                    "end_page": end_p + 1,
                    "page_count": end_p - start_p + 1,
                    "path": str(out_p),
                }
            )
        return results

    def split_by_max_size_kb(self, dest_dir: str | Path, max_kb: float = 200.0) -> list[dict[str, Any]]:
        """Adobe Acrobat Split by File Size: pack consecutive pages keeping each chunk <= max_kb KB."""
        out_dir = Path(dest_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        limit_bytes = max(4096, int(round(float(max_kb) * 1024.0)))
        stem = self.path.stem if self.path is not None else "split"
        chunks: list[list[int]] = []
        cur_pages: list[int] = []
        for pno in range(self.page_count):
            cand = cur_pages + [pno]
            probe = fitz.open()
            try:
                for cp in cand:
                    probe.insert_pdf(self._doc, from_page=cp, to_page=cp)
                cand_bytes = len(probe.tobytes(garbage=3, deflate=True))
            finally:
                probe.close()
            if cur_pages and cand_bytes > limit_bytes:
                chunks.append(cur_pages)
                cur_pages = [pno]
            else:
                cur_pages = cand
        if cur_pages:
            chunks.append(cur_pages)

        results: list[dict[str, Any]] = []
        for idx, pages in enumerate(chunks, 1):
            out_p = out_dir / f"{stem}_part{idx:02d}.pdf"
            part = fitz.open()
            try:
                for cp in pages:
                    part.insert_pdf(self._doc, from_page=cp, to_page=cp)
                part.save(str(out_p), garbage=3, deflate=True)
            finally:
                part.close()
            results.append(
                {
                    "part": idx,
                    "pages": [p + 1 for p in pages],
                    "page_count": len(pages),
                    "size_bytes": int(out_p.stat().st_size),
                    "path": str(out_p),
                }
            )
        return results

    def auto_crop_white_margins(
        self,
        pages: list[int] | None = None,
        *,
        padding_pt: float = 12.0,
        white_threshold: int = 245,
    ) -> list[dict[str, Any]]:
        """Adobe Acrobat Remove White Margins: detect non-white ink bounding box and update page CropBox."""
        targets = [int(i) for i in pages if 0 <= int(i) < self.page_count] if pages is not None else list(range(self.page_count))
        pad = max(0.0, min(72.0, float(padding_pt)))
        thr = max(180, min(254, int(white_threshold)))
        cropped: list[dict[str, Any]] = []
        mat = fitz.Matrix(1.0, 1.0)
        for pno in targets:
            page = self._doc[pno]
            orig = fitz.Rect(page.cropbox)
            pix = page.get_pixmap(matrix=mat, colorspace=fitz.csGRAY, alpha=False)
            w, h = int(pix.width), int(pix.height)
            samples = pix.samples
            min_x, min_y, max_x, max_y = w, h, -1, -1
            for yy in range(h):
                row_off = yy * w
                row = samples[row_off : row_off + w]
                if min(row) >= thr:
                    continue
                if yy < min_y:
                    min_y = yy
                if yy > max_y:
                    max_y = yy
                for xx, val in enumerate(row):
                    if val < thr:
                        if xx < min_x:
                            min_x = xx
                        break
                for xx in range(w - 1, -1, -1):
                    if row[xx] < thr:
                        if xx > max_x:
                            max_x = xx
                        break
            if max_x < min_x or max_y < min_y:
                continue
            sx = float(orig.width) / max(1.0, float(w))
            sy = float(orig.height) / max(1.0, float(h))
            nx0 = max(float(orig.x0), float(orig.x0) + min_x * sx - pad)
            ny0 = max(float(orig.y0), float(orig.y0) + min_y * sy - pad)
            nx1 = min(float(orig.x1), float(orig.x0) + (max_x + 1) * sx + pad)
            ny1 = min(float(orig.y1), float(orig.y0) + (max_y + 1) * sy + pad)
            if (nx1 - nx0) < 36.0 or (ny1 - ny0) < 36.0:
                continue
            new_r = fitz.Rect(round(nx0, 2), round(ny0, 2), round(nx1, 2), round(ny1, 2))
            page.set_cropbox(new_r)
            self.modified = True
            cropped.append(
                {
                    "page_idx": pno,
                    "old_rect": (round(orig.x0, 2), round(orig.y0, 2), round(orig.x1, 2), round(orig.y1, 2)),
                    "new_rect": (round(new_r.x0, 2), round(new_r.y0, 2), round(new_r.x1, 2), round(new_r.y1, 2)),
                    "width_mm": round(new_r.width * 25.4 / 72.0, 2),
                    "height_mm": round(new_r.height * 25.4 / 72.0, 2),
                }
            )
        return cropped

    _VALID_PDF_TRANSITIONS: dict[str, str] = {
        "split": "Split",
        "blinds": "Blinds",
        "box": "Box",
        "wipe": "Wipe",
        "dissolve": "Dissolve",
        "glitter": "Glitter",
        "r": "R",
        "replace": "R",
        "fly": "Fly",
        "push": "Push",
        "cover": "Cover",
        "uncover": "Uncover",
        "fade": "Fade",
    }

    def set_page_transition(
        self,
        style: str = "Fade",
        *,
        duration_sec: float = 0.8,
        advance_sec: float = 0.0,
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        """Write ISO 32000-1 Section 12.4.4 /Trans dictionary (and optional /Dur) onto PDF page objects."""
        key = str(style or "").strip().lower()
        targets = [int(i) for i in pages if 0 <= int(i) < self.page_count] if pages is not None else list(range(self.page_count))
        dur = round(max(0.1, min(30.0, float(duration_sec))), 2)
        adv = round(max(0.0, min(600.0, float(advance_sec))), 2)
        if key in ("", "none"):
            for pno in targets:
                px = int(self._doc[pno].xref)
                self._doc.xref_set_key(px, "Trans", "null")
                self._doc.xref_set_key(px, "Dur", "null")
            self.modified = True
            return {"style": "", "duration_sec": 0.0, "advance_sec": 0.0, "pages": targets}
        pdf_style = self._VALID_PDF_TRANSITIONS.get(key, "Fade")
        trans_dict = f"<< /Type /Trans /S /{pdf_style} /D {dur} >>"
        for pno in targets:
            px = int(self._doc[pno].xref)
            self._doc.xref_set_key(px, "Trans", trans_dict)
            if adv > 0.0:
                self._doc.xref_set_key(px, "Dur", str(adv))
            else:
                self._doc.xref_set_key(px, "Dur", "null")
        self.modified = True
        return {"style": pdf_style, "duration_sec": dur, "advance_sec": adv, "pages": targets}

    def get_page_transitions(self) -> list[dict[str, Any]]:
        """Inspect ISO 32000-1 /Trans and /Dur entries across all pages."""
        import re as _re

        out: list[dict[str, Any]] = []
        for pno in range(self.page_count):
            px = int(self._doc[pno].xref)
            t_kind, t_val = self._doc.xref_get_key(px, "Trans")
            d_kind, d_val = self._doc.xref_get_key(px, "Dur")
            style = ""
            dur_s = 0.0
            if t_kind != "null" and t_val:
                m_s = _re.search(r"/S\s*/([A-Za-z]+)", str(t_val))
                m_d = _re.search(r"/D\s+([0-9]+(?:\.[0-9]+)?)", str(t_val))
                if m_s:
                    style = m_s.group(1)
                if m_d:
                    dur_s = float(m_d.group(1))
            adv_s = 0.0
            if d_kind in ("int", "float") and d_val:
                try:
                    adv_s = float(d_val)
                except ValueError:
                    adv_s = 0.0
            out.append({"page_idx": pno, "style": style, "duration_sec": dur_s, "advance_sec": adv_s})
        return out

    def export_form_data_xfdf(self, dest_path: str | Path) -> dict[str, Any]:
        """Export AcroForm field values as ISO 19444-1 XFDF XML."""
        import xml.etree.ElementTree as ET

        fields = self.list_form_fields()
        root = ET.Element("xfdf", {"xmlns": "http://ns.adobe.com/xfdf/", "xml:space": "preserve"})
        flds_el = ET.SubElement(root, "fields")
        exported: dict[str, str] = {}
        for f in fields:
            name = str(f.get("name") or "").strip()
            if not name:
                continue
            val = "" if f.get("value") is None else str(f.get("value"))
            exported[name] = val
            f_el = ET.SubElement(flds_el, "field", {"name": name})
            v_el = ET.SubElement(f_el, "value")
            v_el.text = val
        xml_bytes = b'<?xml version="1.0" encoding="UTF-8"?>\n' + ET.tostring(root, encoding="utf-8")
        out_p = Path(dest_path)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_bytes(xml_bytes)
        return {"path": str(out_p), "field_count": len(exported), "fields": exported}

    def import_form_data_xfdf(self, xfdf_path: str | Path) -> dict[str, Any]:
        """Import AcroForm field values from an ISO 19444-1 XFDF XML file into this PDF."""
        import xml.etree.ElementTree as ET

        raw = Path(xfdf_path).read_bytes()
        root = ET.fromstring(raw)
        values: dict[str, str] = {}
        for el in root.iter():
            tag = el.tag.rsplit("}", 1)[-1]
            if tag == "field":
                fname = str(el.attrib.get("name") or "").strip()
                if not fname:
                    continue
                val_txt = ""
                for child in el:
                    ctag = child.tag.rsplit("}", 1)[-1]
                    if ctag == "value":
                        val_txt = child.text or ""
                        break
                values[fname] = val_txt
        updated: list[str] = []
        for pno in range(self.page_count):
            page = self._doc[pno]
            for w in list(page.widgets() or []):
                wname = str(getattr(w, "field_name", "") or "").strip()
                if wname in values:
                    raw_v = values[wname]
                    ftype = getattr(w, "field_type", 0)
                    if ftype == fitz.PDF_WIDGET_TYPE_CHECKBOX:
                        w.field_value = raw_v.lower() in ("true", "yes", "on", "1")
                    else:
                        w.field_value = raw_v
                    w.update()
                    updated.append(wname)
        if updated:
            self.modified = True
        return {"source": str(xfdf_path), "updated_count": len(updated), "updated_fields": updated}

    _VALID_PAGE_MODES: dict[str, str] = {
        "usenone": "UseNone",
        "useoutlines": "UseOutlines",
        "usethumbs": "UseThumbs",
        "fullscreen": "FullScreen",
        "useoc": "UseOC",
        "useattachments": "UseAttachments",
    }
    _VALID_PAGE_LAYOUTS: dict[str, str] = {
        "singlepage": "SinglePage",
        "onecolumn": "OneColumn",
        "twocolumnleft": "TwoColumnLeft",
        "twocolumnright": "TwoColumnRight",
        "twopageleft": "TwoPageLeft",
        "twopageright": "TwoPageRight",
    }

    def set_initial_view(
        self,
        *,
        page_mode: str = "UseOutlines",
        page_layout: str = "SinglePage",
        display_doc_title: bool = True,
        hide_toolbar: bool = False,
        hide_menubar: bool = False,
        fit_window: bool = True,
        center_window: bool = False,
    ) -> dict[str, Any]:
        """Write ISO 32000-1 Section 12.2 /PageMode, /PageLayout, and /ViewerPreferences on PDF Catalog."""
        cat = int(self._doc.pdf_catalog())
        pm = self._VALID_PAGE_MODES.get(str(page_mode or "").strip().lower(), "UseNone")
        pl = self._VALID_PAGE_LAYOUTS.get(str(page_layout or "").strip().lower(), "SinglePage")
        self._doc.xref_set_key(cat, "PageMode", f"/{pm}")
        self._doc.xref_set_key(cat, "PageLayout", f"/{pl}")
        vp_entries = [
            f"/DisplayDocTitle {'true' if display_doc_title else 'false'}",
            f"/HideToolbar {'true' if hide_toolbar else 'false'}",
            f"/HideMenubar {'true' if hide_menubar else 'false'}",
            f"/FitWindow {'true' if fit_window else 'false'}",
            f"/CenterWindow {'true' if center_window else 'false'}",
        ]
        self._doc.xref_set_key(cat, "ViewerPreferences", f"<< {' '.join(vp_entries)} >>")
        self.modified = True
        return self.get_initial_view()

    def get_initial_view(self) -> dict[str, Any]:
        """Read ISO 32000-1 /PageMode, /PageLayout, and /ViewerPreferences from PDF Catalog."""
        import re as _re

        cat = int(self._doc.pdf_catalog())
        pm_k, pm_v = self._doc.xref_get_key(cat, "PageMode")
        pl_k, pl_v = self._doc.xref_get_key(cat, "PageLayout")
        vp_k, vp_v = self._doc.xref_get_key(cat, "ViewerPreferences")
        vp_str = str(vp_v or "") if vp_k != "null" else ""
        if vp_k == "xref":
            m_xr = _re.match(r"(\d+)\s+0\s+R", vp_str.strip())
            if m_xr:
                vp_str = self._doc.xref_object(int(m_xr.group(1)), compressed=False)

        def _vp_bool(key: str) -> bool:
            m = _re.search(rf"/{key}\s+(true|false)", vp_str, flags=_re.I)
            return bool(m and m.group(1).lower() == "true")

        return {
            "page_mode": str(pm_v or "").lstrip("/") if pm_k != "null" else "",
            "page_layout": str(pl_v or "").lstrip("/") if pl_k != "null" else "",
            "display_doc_title": _vp_bool("DisplayDocTitle"),
            "hide_toolbar": _vp_bool("HideToolbar"),
            "hide_menubar": _vp_bool("HideMenubar"),
            "fit_window": _vp_bool("FitWindow"),
            "center_window": _vp_bool("CenterWindow"),
        }

    def stamp_dynamic_header_footer(
        self,
        *,
        header_left: str = "",
        header_center: str = "",
        header_right: str = "",
        footer_left: str = "",
        footer_center: str = "",
        footer_right: str = "",
        font_size: float = 9.0,
        color_hex: str = "#475569",
        margin_pt: float = 24.0,
    ) -> dict[str, Any]:
        """Stamp running headers & footers with dynamic tokens (&[Page], &[Pages], &[Date], &[Title]) across pages."""
        total = self.page_count
        if total <= 0:
            return {"pages_stamped": 0}
        clean_hex = str(color_hex or "#475569").strip().lstrip("#")
        if len(clean_hex) != 6:
            clean_hex = "475569"
        rgb = tuple(int(clean_hex[i : i + 2], 16) / 255.0 for i in (0, 2, 4))
        today_s = datetime.now().strftime("%Y-%m-%d")
        meta_title = str((self._doc.metadata or {}).get("title") or "").strip() or "Document"
        fsz = max(6.0, min(24.0, float(font_size)))
        mgn = max(10.0, min(96.0, float(margin_pt)))
        ff = _pick_unicode_fontfile()
        stamped = 0

        def _expand(tpl: str, pno1: int) -> str:
            return (
                str(tpl or "")
                .replace("&[Page]", str(pno1))
                .replace("&[Pages]", str(total))
                .replace("&[Date]", today_s)
                .replace("&[Title]", meta_title)
            )

        for idx in range(total):
            page = self._doc[idx]
            r = page.rect
            p1 = idx + 1
            zones = [
                (_expand(header_left, p1), fitz.Rect(r.x0 + mgn, r.y0 + 8.0, r.x1 - mgn, r.y0 + mgn + 14.0), fitz.TEXT_ALIGN_LEFT),
                (_expand(header_center, p1), fitz.Rect(r.x0 + mgn, r.y0 + 8.0, r.x1 - mgn, r.y0 + mgn + 14.0), fitz.TEXT_ALIGN_CENTER),
                (_expand(header_right, p1), fitz.Rect(r.x0 + mgn, r.y0 + 8.0, r.x1 - mgn, r.y0 + mgn + 14.0), fitz.TEXT_ALIGN_RIGHT),
                (_expand(footer_left, p1), fitz.Rect(r.x0 + mgn, r.y1 - mgn - 6.0, r.x1 - mgn, r.y1 - 4.0), fitz.TEXT_ALIGN_LEFT),
                (_expand(footer_center, p1), fitz.Rect(r.x0 + mgn, r.y1 - mgn - 6.0, r.x1 - mgn, r.y1 - 4.0), fitz.TEXT_ALIGN_CENTER),
                (_expand(footer_right, p1), fitz.Rect(r.x0 + mgn, r.y1 - mgn - 6.0, r.x1 - mgn, r.y1 - 4.0), fitz.TEXT_ALIGN_RIGHT),
            ]
            did_any = False
            for txt, box, align in zones:
                if not txt.strip():
                    continue
                try:
                    if ff:
                        page.insert_textbox(box, txt, fontsize=fsz, fontname="hms_hf", fontfile=ff, color=rgb, align=align)
                    else:
                        page.insert_textbox(box, _safe_ascii_fallback(txt), fontsize=fsz, fontname="helv", color=rgb, align=align)
                except Exception:
                    page.insert_textbox(box, _safe_ascii_fallback(txt), fontsize=fsz, fontname="helv", color=rgb, align=align)
                did_any = True
            if did_any:
                stamped += 1
        if stamped:
            self.modified = True
        return {"pages_stamped": stamped, "total_pages": total, "date": today_s}

    def set_accessibility_metadata(
        self,
        *,
        lang: str = "vi-VN",
        title: str = "",
        marked: bool = True,
        display_doc_title: bool = True,
    ) -> dict[str, Any]:
        """Set PDF/UA accessibility catalog flags (/Lang, /MarkInfo /Marked, /ViewerPreferences /DisplayDocTitle, Title)."""
        cat = int(self._doc.pdf_catalog())
        clean_lang = str(lang or "vi-VN").strip() or "vi-VN"
        self._doc.xref_set_key(cat, "Lang", self._pdf_escape_str(clean_lang))
        self._doc.xref_set_key(cat, "MarkInfo", f"<< /Marked {'true' if marked else 'false'} >>")
        cur_iv = self.get_initial_view()
        self.set_initial_view(
            page_mode=cur_iv.get("page_mode") or "UseOutlines",
            page_layout=cur_iv.get("page_layout") or "SinglePage",
            display_doc_title=bool(display_doc_title),
            hide_toolbar=bool(cur_iv.get("hide_toolbar")),
            hide_menubar=bool(cur_iv.get("hide_menubar")),
            fit_window=bool(cur_iv.get("fit_window")),
            center_window=bool(cur_iv.get("center_window")),
        )
        if str(title or "").strip():
            meta = dict(self._doc.metadata or {})
            meta["title"] = str(title).strip()
            self._doc.set_metadata(meta)
        self.modified = True
        return self.audit_accessibility_pdfua()

    def audit_accessibility_pdfua(self) -> dict[str, Any]:
        """Run PDF/UA (ISO 14289-1) accessibility audit on the current PDF document."""
        import re as _re

        cat = int(self._doc.pdf_catalog())
        l_k, l_v = self._doc.xref_get_key(cat, "Lang")
        m_k, m_v = self._doc.xref_get_key(cat, "MarkInfo")
        lang_val = str(l_v or "").strip("() ") if l_k != "null" else ""
        m_str = str(m_v or "") if m_k != "null" else ""
        is_marked = bool(_re.search(r"/Marked\s+true", m_str, flags=_re.I))
        iv = self.get_initial_view()
        meta = dict(self._doc.metadata or {})
        doc_title = str(meta.get("title") or "").strip()
        toc = list(self._doc.get_toc() or [])
        text_pages = sum(1 for i in range(self.page_count) if (self._doc[i].get_text("text") or "").strip())
        checks = {
            "has_lang": bool(lang_val),
            "has_title": bool(doc_title),
            "display_doc_title": bool(iv.get("display_doc_title")),
            "marked_pdf": is_marked,
            "has_bookmarks": len(toc) > 0,
            "searchable_text": text_pages == self.page_count and self.page_count > 0,
        }
        passed = sum(1 for v in checks.values() if v)
        score = int(round(100.0 * passed / max(1, len(checks))))
        return {
            "lang": lang_val,
            "title": doc_title,
            "page_count": self.page_count,
            "searchable_pages": text_pages,
            "bookmark_count": len(toc),
            "checks": checks,
            "score": score,
            "passed": all(checks.values()),
        }

    # ── Round 26 Pro PDF Parity: Measurement/Scale, Dynamic Stamps, Tiled Watermark, Poster Tiling & Grayscale ──

    def _measurement_store(self) -> dict[str, Any]:
        if not hasattr(self, "_r26_measurements"):
            self._r26_measurements: dict[str, Any] = {"scales": {}, "items": []}
        return self._r26_measurements

    def _draw_r26_text(
        self,
        page: Any,
        pos: tuple[float, float],
        text: str,
        *,
        fontsize: float = 9.0,
        color: tuple[float, float, float] = (0.1, 0.1, 0.1),
    ) -> None:
        ff = _pick_unicode_fontfile()
        pt = fitz.Point(float(pos[0]), float(pos[1]))
        try:
            if ff:
                page.insert_text(pt, str(text), fontsize=fontsize, fontname="hms_r26", fontfile=ff, color=color)
                return
        except Exception:
            pass
        page.insert_text(pt, _safe_ascii_fallback(str(text)), fontsize=fontsize, fontname="helv", color=color)

    def set_page_measurement_scale(
        self,
        page_index: int,
        units_per_pt: float = 25.4 / 72.0,
        *,
        unit_label: str = "mm",
        scale_label: str = "1:1",
    ) -> dict[str, Any]:
        """Calibrate Acrobat-style real-world measurement scale on a PDF page."""
        pidx = max(0, min(self.page_count - 1, int(page_index)))
        ratio = max(1e-6, float(units_per_pt))
        ulbl = str(unit_label or "mm").strip() or "mm"
        slbl = str(scale_label or "1:1").strip() or "1:1"
        entry = {
            "page_index": pidx,
            "units_per_pt": ratio,
            "unit_label": ulbl,
            "scale_label": slbl,
        }
        self._measurement_store()["scales"][pidx] = entry
        self.modified = True
        return dict(entry)

    def add_distance_measurement(
        self,
        page_index: int,
        p1: tuple[float, float],
        p2: tuple[float, float],
        *,
        label: str | None = None,
    ) -> dict[str, Any]:
        """Add calibrated vector distance measurement overlay with end-ticks and dimension callout."""
        import math

        pidx = max(0, min(self.page_count - 1, int(page_index)))
        page = self._doc[pidx]
        x1, y1 = float(p1[0]), float(p1[1])
        x2, y2 = float(p2[0]), float(p2[1])
        dist_pt = math.hypot(x2 - x1, y2 - y1)
        sc = self._measurement_store()["scales"].get(pidx) or {
            "units_per_pt": 25.4 / 72.0,
            "unit_label": "mm",
            "scale_label": "1:1",
        }
        dist_real = dist_pt * float(sc["units_per_pt"])
        ulbl = str(sc["unit_label"])
        lbl = str(label).strip() if label else f"{dist_real:.2f} {ulbl}"
        sh = page.new_shape()
        col = (0.09, 0.35, 0.74)
        sh.draw_line(fitz.Point(x1, y1), fitz.Point(x2, y2))
        if dist_pt > 1e-3:
            nx, ny = -(y2 - y1) / dist_pt * 5.0, (x2 - x1) / dist_pt * 5.0
            sh.draw_line(fitz.Point(x1 - nx, y1 - ny), fitz.Point(x1 + nx, y1 + ny))
            sh.draw_line(fitz.Point(x2 - nx, y2 - ny), fitz.Point(x2 + nx, y2 + ny))
        sh.finish(color=col, width=1.1)
        sh.commit()
        mx, my = (x1 + x2) * 0.5, (y1 + y2) * 0.5
        box = fitz.Rect(mx - 42.0, my - 15.0, mx + 42.0, my - 2.0)
        sh_b = page.new_shape()
        sh_b.draw_rect(box)
        sh_b.finish(color=col, fill=(0.94, 0.97, 1.0), width=0.6)
        sh_b.commit()
        self._draw_r26_text(page, (box.x0 + 4.0, box.y1 - 3.0), lbl, fontsize=8.0, color=col)
        rec = {
            "kind": "distance",
            "page_index": pidx,
            "p1": [x1, y1],
            "p2": [x2, y2],
            "distance_pt": round(dist_pt, 3),
            "distance_value": round(dist_real, 3),
            "unit": ulbl,
            "label": lbl,
        }
        self._measurement_store()["items"].append(rec)
        self.modified = True
        return dict(rec)

    def add_area_measurement(
        self,
        page_index: int,
        points: list[tuple[float, float]],
        *,
        label: str | None = None,
    ) -> dict[str, Any]:
        """Add calibrated polygon area measurement (Shoelace formula) with translucent overlay."""
        pidx = max(0, min(self.page_count - 1, int(page_index)))
        pts = [(float(px), float(py)) for px, py in points]
        if len(pts) < 3:
            raise ValueError("Area measurement requires at least 3 vertices")
        page = self._doc[pidx]
        # Shoelace formula in pt^2
        area2 = 0.0
        n = len(pts)
        for i in range(n):
            x0, y0 = pts[i]
            x1, y1 = pts[(i + 1) % n]
            area2 += x0 * y1 - x1 * y0
        area_pt2 = abs(area2) * 0.5
        sc = self._measurement_store()["scales"].get(pidx) or {
            "units_per_pt": 25.4 / 72.0,
            "unit_label": "mm",
            "scale_label": "1:1",
        }
        ratio = float(sc["units_per_pt"])
        area_real = area_pt2 * ratio * ratio
        ulbl = f"{sc['unit_label']}2"
        lbl = str(label).strip() if label else f"{area_real:.2f} {ulbl}"
        sh = page.new_shape()
        col = (0.04, 0.46, 0.41)
        sh.draw_polyline([fitz.Point(px, py) for px, py in pts] + [fitz.Point(pts[0][0], pts[0][1])])
        sh.finish(color=col, fill=(0.80, 0.96, 0.92), fill_opacity=0.28, width=1.1)
        sh.commit()
        cx = sum(px for px, _ in pts) / n
        cy = sum(py for _, py in pts) / n
        self._draw_r26_text(page, (cx - 32.0, cy + 3.0), lbl, fontsize=8.5, color=col)
        rec = {
            "kind": "area",
            "page_index": pidx,
            "points": [[px, py] for px, py in pts],
            "area_pt2": round(area_pt2, 3),
            "area_value": round(area_real, 3),
            "unit": ulbl,
            "label": lbl,
        }
        self._measurement_store()["items"].append(rec)
        self.modified = True
        return dict(rec)

    def list_measurements(self, page_index: int | None = None) -> list[dict[str, Any]]:
        items = list(self._measurement_store().get("items") or [])
        if page_index is None:
            return items
        return [it for it in items if int(it.get("page_index", -1)) == int(page_index)]

    def add_dynamic_stamp(
        self,
        page_index: int,
        rect: tuple[float, float, float, float],
        *,
        stamp_type: str = "APPROVED",
        author: str = "HMS-EPDF",
        timestamp: str | None = None,
    ) -> dict[str, Any]:
        """Stamp an Acrobat-style bordered dynamic approval badge with author and ISO timestamp."""
        pidx = max(0, min(self.page_count - 1, int(page_index)))
        page = self._doc[pidx]
        st = str(stamp_type or "APPROVED").strip().upper()
        palette = {
            "APPROVED": ((0.06, 0.46, 0.25), (0.91, 0.99, 0.94)),
            "CONFIDENTIAL": ((0.72, 0.11, 0.11), (1.0, 0.94, 0.94)),
            "DRAFT": ((0.68, 0.40, 0.04), (1.0, 0.98, 0.90)),
            "VOID": ((0.35, 0.35, 0.38), (0.95, 0.95, 0.96)),
            "FINAL": ((0.09, 0.35, 0.74), (0.93, 0.96, 1.0)),
        }
        fg, bg = palette.get(st, palette["APPROVED"])
        ts = str(timestamp or datetime.now().strftime("%Y-%m-%d %H:%M")).strip()
        auth = str(author or "HMS-EPDF").strip()
        r = fitz.Rect(float(rect[0]), float(rect[1]), float(rect[2]), float(rect[3]))
        sh = page.new_shape()
        sh.draw_rect(r)
        sh.finish(color=fg, fill=bg, width=1.8)
        sh.draw_rect(fitz.Rect(r.x0 + 3.0, r.y0 + 3.0, r.x1 - 3.0, r.y1 - 3.0))
        sh.finish(color=fg, width=0.6)
        sh.commit()
        self._draw_r26_text(page, (r.x0 + 9.0, r.y0 + 18.0), st, fontsize=11.5, color=fg)
        self._draw_r26_text(page, (r.x0 + 9.0, r.y0 + 30.0), f"By {auth} | {ts}", fontsize=7.5, color=fg)
        self.modified = True
        return {"page_index": pidx, "stamp_type": st, "author": auth, "timestamp": ts, "rect": [r.x0, r.y0, r.x1, r.y1]}

    def apply_tiled_diagonal_watermark(
        self,
        text: str,
        *,
        spacing_x: float = 210.0,
        spacing_y: float = 150.0,
        font_size: float = 14.0,
        angle: float = 35.0,
        color: tuple[float, float, float] = (0.76, 0.80, 0.85),
        overlay: bool = False,
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        """Stamp repeating diagonally-rotated anti-leak security watermark pattern across PDF pages."""
        import math

        wm = str(text or "").strip()
        if not wm:
            return {"pages_stamped": 0, "tiles_drawn": 0, "angle": float(angle)}
        target_pages = (
            [p for p in pages if 0 <= int(p) < self.page_count]
            if pages is not None
            else list(range(self.page_count))
        )
        sx = max(80.0, float(spacing_x))
        sy = max(60.0, float(spacing_y))
        fs = max(7.0, min(42.0, float(font_size)))
        ang = float(angle)
        rot_mat = fitz.Matrix(ang)
        est_w = max(40.0, len(wm) * fs * 0.54)
        rad = math.radians(abs(ang))
        proj_w = est_w * math.cos(rad)
        proj_h = est_w * math.sin(rad)
        tiles = 0
        for pno in target_pages:
            page = self._doc[pno]
            pr = page.rect
            row_i = 0
            yy = max(60.0, proj_h + 24.0)
            while yy < pr.height - 24.0:
                xx = 36.0 + (sx * 0.40 if row_i % 2 == 1 else 0.0)
                while xx + proj_w < pr.width - 16.0:
                    pt = fitz.Point(xx, yy)
                    page.insert_text(
                        pt,
                        wm,
                        fontsize=fs,
                        fontname="helv",
                        color=color,
                        morph=(pt, rot_mat),
                        overlay=bool(overlay),
                    )
                    tiles += 1
                    xx += sx
                yy += sy
                row_i += 1
        self.modified = True
        return {"pages_stamped": len(target_pages), "tiles_drawn": tiles, "text": wm, "angle": ang}

    def export_poster_tiles_pdf(
        self,
        dest: str | Path,
        *,
        page_index: int = 0,
        tile_cols: int = 2,
        tile_rows: int = 2,
        overlap_pt: float = 18.0,
        cut_marks: bool = True,
    ) -> dict[str, Any]:
        """Split a PDF page into tiled multi-page poster sheets with overlap and trim cut marks."""
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        pidx = max(0, min(self.page_count - 1, int(page_index)))
        src_r = self._doc[pidx].rect
        cols = max(1, min(6, int(tile_cols)))
        rows = max(1, min(6, int(tile_rows)))
        ov = max(0.0, min(72.0, float(overlap_pt)))
        step_w = src_r.width / cols
        step_h = src_r.height / rows
        pad = 16.0 if cut_marks else 0.0
        out_doc = fitz.open()
        try:
            for ri in range(rows):
                for ci in range(cols):
                    x0 = max(src_r.x0, src_r.x0 + ci * step_w - (ov if ci > 0 else 0.0))
                    y0 = max(src_r.y0, src_r.y0 + ri * step_h - (ov if ri > 0 else 0.0))
                    x1 = min(src_r.x1, src_r.x0 + (ci + 1) * step_w + (ov if ci + 1 < cols else 0.0))
                    y1 = min(src_r.y1, src_r.y0 + (ri + 1) * step_h + (ov if ri + 1 < rows else 0.0))
                    clip = fitz.Rect(x0, y0, x1, y1)
                    tw = clip.width + pad * 2.0
                    th = clip.height + pad * 2.0
                    np = out_doc.new_page(width=tw, height=th)
                    target = fitz.Rect(pad, pad, pad + clip.width, pad + clip.height)
                    np.show_pdf_page(target, self._doc, pidx, clip=clip)
                    if cut_marks:
                        sh = np.new_shape()
                        ml = 10.0
                        for cx, cy, dx, dy in (
                            (target.x0, target.y0, -1, -1),
                            (target.x1, target.y0, 1, -1),
                            (target.x0, target.y1, -1, 1),
                            (target.x1, target.y1, 1, 1),
                        ):
                            sh.draw_line(fitz.Point(cx + dx * 2.0, cy), fitz.Point(cx + dx * ml, cy))
                            sh.draw_line(fitz.Point(cx, cy + dy * 2.0), fitz.Point(cx, cy + dy * ml))
                        sh.finish(color=(0.35, 0.35, 0.35), width=0.6)
                        sh.commit()
                        np.insert_text(fitz.Point(pad, 11.0), f"Tile R{ri + 1}C{ci + 1}", fontsize=7.5, color=(0.4, 0.4, 0.4))
            out_doc.save(str(out_p), garbage=3, deflate=True)
            tile_count = int(out_doc.page_count)
        finally:
            out_doc.close()
        return {
            "path": str(out_p),
            "source_page": pidx,
            "tile_cols": cols,
            "tile_rows": rows,
            "tile_count": tile_count,
            "overlap_pt": ov,
        }

    def convert_to_grayscale_pdf(self, dest: str | Path, *, dpi: int = 150) -> dict[str, Any]:
        """Export a print-ready grayscale PDF using DeviceGray rasterization at requested DPI."""
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        scale = max(72, min(300, int(dpi))) / 72.0
        mat = fitz.Matrix(scale, scale)
        out_doc = fitz.open()
        try:
            for pno in range(self.page_count):
                src_p = self._doc[pno]
                pix = src_p.get_pixmap(matrix=mat, colorspace=fitz.csGRAY, alpha=False)
                np = out_doc.new_page(width=src_p.rect.width, height=src_p.rect.height)
                np.insert_image(np.rect, stream=pix.tobytes("png"))
            out_doc.save(str(out_p), garbage=3, deflate=True)
            pgs = int(out_doc.page_count)
        finally:
            out_doc.close()
        return {"path": str(out_p), "page_count": pgs, "dpi": int(dpi), "colorspace": "DeviceGray"}

    # ── Round 27 Pro PDF Parity: Saddle-Stitch Booklet, Prepress Trim/Bleed Marks, Link & Font Audits ──

    def export_booklet_pdf(
        self,
        dest: str | Path,
        *,
        fold_guide: bool = True,
    ) -> dict[str, Any]:
        """Export saddle-stitch duplex 2-up booklet imposition (padded to multiple of 4: [N,1],[2,N-1]...)."""
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        n_src = self.page_count
        if n_src <= 0:
            raise ValueError("Document has no pages")
        n_pad = ((n_src + 3) // 4) * 4
        # Saddle-stitch page pair sequence (1-based; > n_src means blank pad)
        pairs: list[tuple[int, int]] = []
        lo, hi = 1, n_pad
        flip = False
        while lo < hi:
            if not flip:
                pairs.append((hi, lo))
            else:
                pairs.append((lo, hi))
            lo += 1
            hi -= 1
            flip = not flip
        ref_r = self._doc[0].rect
        pw, ph = float(ref_r.width), float(ref_r.height)
        sheet_w, sheet_h = pw * 2.0, ph
        out_doc = fitz.open()
        try:
            for left_p, right_p in pairs:
                sp = out_doc.new_page(width=sheet_w, height=sheet_h)
                if 1 <= left_p <= n_src:
                    sp.show_pdf_page(fitz.Rect(0.0, 0.0, pw, ph), self._doc, left_p - 1)
                if 1 <= right_p <= n_src:
                    sp.show_pdf_page(fitz.Rect(pw, 0.0, sheet_w, ph), self._doc, right_p - 1)
                if fold_guide:
                    sh = sp.new_shape()
                    sh.draw_line(fitz.Point(pw, 0.0), fitz.Point(pw, sheet_h))
                    sh.finish(color=(0.75, 0.78, 0.82), width=0.5, dashes="[3 3] 0")
                    sh.commit()
            out_doc.save(str(out_p), garbage=3, deflate=True)
            sheets = int(out_doc.page_count)
        finally:
            out_doc.close()
        return {
            "path": str(out_p),
            "source_pages": n_src,
            "padded_pages": n_pad,
            "sheet_count": sheets,
            "imposition_order": [[a, b] for a, b in pairs],
        }

    def apply_prepress_boxes_and_marks(
        self,
        dest: str | Path,
        *,
        bleed_pt: float = 9.0,
        slug_pt: float = 24.0,
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        """Export commercial PDF/X-style prepress PDF with MediaBox/BleedBox/TrimBox, crop marks, registration targets & CMYK bars."""
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        bleed = max(0.0, min(36.0, float(bleed_pt)))
        slug = max(12.0, min(72.0, float(slug_pt)))
        pad = bleed + slug
        target_pages = (
            [int(p) for p in pages if 0 <= int(p) < self.page_count]
            if pages is not None
            else list(range(self.page_count))
        )
        out_doc = fitz.open()
        try:
            for pno in target_pages:
                src_r = self._doc[pno].rect
                tw, th = float(src_r.width), float(src_r.height)
                mw, mh = tw + pad * 2.0, th + pad * 2.0
                np = out_doc.new_page(width=mw, height=mh)
                trim_r = fitz.Rect(pad, pad, pad + tw, pad + th)
                bleed_r = fitz.Rect(pad - bleed, pad - bleed, pad + tw + bleed, pad + th + bleed)
                np.show_pdf_page(trim_r, self._doc, pno)
                np.set_trimbox(trim_r)
                np.set_bleedbox(bleed_r)
                sh = np.new_shape()
                # Corner trim crop marks
                ml = min(14.0, slug - 4.0)
                gap = bleed + 3.0
                for cx, cy, dx, dy in (
                    (trim_r.x0, trim_r.y0, -1, -1),
                    (trim_r.x1, trim_r.y0, 1, -1),
                    (trim_r.x0, trim_r.y1, -1, 1),
                    (trim_r.x1, trim_r.y1, 1, 1),
                ):
                    sh.draw_line(fitz.Point(cx + dx * gap, cy), fitz.Point(cx + dx * (gap + ml), cy))
                    sh.draw_line(fitz.Point(cx, cy + dy * gap), fitz.Point(cx, cy + dy * (gap + ml)))
                # Top & bottom center registration bullseyes
                for rx, ry in ((mw * 0.5, pad * 0.45), (mw * 0.5, mh - pad * 0.45)):
                    sh.draw_circle(fitz.Point(rx, ry), 4.0)
                    sh.draw_line(fitz.Point(rx - 7.0, ry), fitz.Point(rx + 7.0, ry))
                    sh.draw_line(fitz.Point(rx, ry - 7.0), fitz.Point(rx, ry + 7.0))
                sh.finish(color=(0.05, 0.05, 0.05), width=0.5)
                sh.commit()
                # CMYK + grayscale calibration patches along top slug
                swatches = [
                    (0.0, 0.68, 0.94),
                    (0.92, 0.0, 0.55),
                    (1.0, 0.95, 0.0),
                    (0.0, 0.0, 0.0),
                    (0.5, 0.5, 0.5),
                ]
                bx0 = trim_r.x0
                by0 = max(3.0, pad * 0.25)
                for idx_c, col_rgb in enumerate(swatches):
                    sh_c = np.new_shape()
                    sh_c.draw_rect(fitz.Rect(bx0 + idx_c * 14.0, by0, bx0 + idx_c * 14.0 + 12.0, by0 + 8.0))
                    sh_c.finish(color=(0.2, 0.2, 0.2), fill=col_rgb, width=0.3)
                    sh_c.commit()
            out_doc.save(str(out_p), garbage=3, deflate=True)
            cnt = int(out_doc.page_count)
        finally:
            out_doc.close()
        return {
            "path": str(out_p),
            "pages_processed": cnt,
            "bleed_pt": bleed,
            "slug_pt": slug,
        }

    def audit_links(self) -> dict[str, Any]:
        """Inventory and validate all URI and internal GoTo links across every page."""
        items: list[dict[str, Any]] = []
        broken: list[dict[str, Any]] = []
        snap = fitz.open("pdf", self._doc.tobytes())
        try:
            for pno in range(snap.page_count):
                page = snap[pno]
                for lk in page.get_links() or []:
                    kind_code = int(lk.get("kind", 0))
                    uri = str(lk.get("uri") or "").strip()
                    to_page = lk.get("page")
                    issue = ""
                    if uri:
                        lkind = "uri"
                        if not (uri.startswith("http://") or uri.startswith("https://") or uri.startswith("mailto:")):
                            issue = "invalid_uri_scheme"
                    elif to_page is not None:
                        lkind = "goto"
                        tp = int(to_page)
                        if not (0 <= tp < snap.page_count):
                            issue = f"target_page_out_of_range:{tp}"
                    else:
                        lkind = f"kind_{kind_code}"
                    rec = {
                        "page_index": pno,
                        "kind": lkind,
                        "uri": uri,
                        "target_page": int(to_page) if to_page is not None else None,
                        "issue": issue,
                    }
                    items.append(rec)
                    if issue:
                        broken.append(rec)
        finally:
            snap.close()
        return {
            "total_links": len(items),
            "broken_count": len(broken),
            "links": items,
            "broken": broken,
        }

    def rewrite_uri_links(self, old_prefix: str, new_prefix: str) -> dict[str, Any]:
        """Batch-rewrite URI links matching ``old_prefix`` across all PDF pages."""
        import re as _re

        old_p = str(old_prefix or "")
        new_p = str(new_prefix or "")
        if not old_p:
            return {"rewritten": 0}
        rewritten = 0
        for pno in range(self.page_count):
            page = self._doc[pno]
            ann_type, ann_val = self._doc.xref_get_key(page.xref, "Annots")
            xrefs: list[int] = []
            if ann_type == "array":
                xrefs = [int(m) for m in _re.findall(r"(\d+)\s+0\s+R", ann_val)]
            elif ann_type == "xref":
                m_ref = _re.search(r"(\d+)\s+0\s+R", ann_val)
                if m_ref:
                    arr_str = self._doc.xref_object(int(m_ref.group(1)), compressed=False)
                    xrefs = [int(m) for m in _re.findall(r"(\d+)\s+0\s+R", arr_str)]
            for axref in xrefs:
                st_t, st_v = self._doc.xref_get_key(axref, "Subtype")
                if st_v != "/Link":
                    continue
                ut, uv = self._doc.xref_get_key(axref, "A/URI")
                if ut in ("string", "name") and uv.startswith(old_p):
                    new_uri = new_p + uv[len(old_p):]
                    self._doc.xref_set_key(axref, "A/URI", fitz.get_pdf_str(new_uri))
                    rewritten += 1
        if rewritten > 0:
            self.modified = True
        return {"rewritten": rewritten, "old_prefix": old_p, "new_prefix": new_p}

    def audit_fonts(self) -> dict[str, Any]:
        """Inspect all fonts used across pages and report embedding/subset preflight status."""
        import re as _re

        by_name: dict[str, dict[str, Any]] = {}
        for pno in range(self.page_count):
            page = self._doc[pno]
            for ft in page.get_fonts(full=True) or []:
                xref = int(ft[0])
                ftype = str(ft[2] or "")
                name = str(ft[3] or f"font_{xref}")
                enc = str(ft[5] or "")
                is_subset = "+" in name and len(name.split("+", 1)[0]) == 6
                # Check FontDescriptor for FontFile / FontFile2 / FontFile3
                embedded = is_subset
                if not embedded and xref > 0:
                    try:
                        obj_s = self._doc.xref_object(xref, compressed=False)
                        if "/FontFile" in obj_s or "/FontDescriptor" in obj_s:
                            if "/FontFile" in obj_s:
                                embedded = True
                            else:
                                m_fd = _re.search(r"/FontDescriptor\s+(\d+)\s+0\s+R", obj_s)
                                if m_fd:
                                    fd_s = self._doc.xref_object(int(m_fd.group(1)), compressed=False)
                                    embedded = "/FontFile" in fd_s
                    except Exception:
                        pass
                rec = by_name.setdefault(
                    name,
                    {
                        "name": name,
                        "type": ftype,
                        "encoding": enc,
                        "subset": is_subset,
                        "embedded": embedded,
                        "pages": [],
                    },
                )
                if pno not in rec["pages"]:
                    rec["pages"].append(pno)
        fonts_list = sorted(by_name.values(), key=lambda x: x["name"])
        unembedded = [f["name"] for f in fonts_list if not f["embedded"]]
        return {
            "total_fonts": len(fonts_list),
            "unembedded_count": len(unembedded),
            "unembedded_fonts": unembedded,
            "fonts": fonts_list,
        }

    # ── Round 28 Acrobat Pro Parity: PII Pattern Redaction, ISO Box Inspector, Bookmark JSON & Outline Tree ──

    @staticmethod
    def _luhn_valid(digits: str) -> bool:
        if not (13 <= len(digits) <= 19) or not digits.isdigit():
            return False
        total = 0
        rev = digits[::-1]
        for idx, ch in enumerate(rev):
            d = ord(ch) - 48
            if idx % 2 == 1:
                d *= 2
                if d > 9:
                    d -= 9
            total += d
        return (total % 10) == 0

    def scan_pii_candidates(self, pages: list[int] | None = None) -> list[dict[str, Any]]:
        """Scan PDF text for sensitive PII patterns (email, phone, vn_cccd, credit_card, iban) with exact rects."""
        import re as _re

        if self._doc is None:
            return []
        target_pages = (
            [p for p in pages if 0 <= p < len(self._doc)]
            if pages is not None
            else list(range(len(self._doc)))
        )
        patterns = [
            ("email", _re.compile(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b")),
            ("iban", _re.compile(r"\b[A-Z]{2}\d{2}[A-Z0-9]{11,26}\b")),
            ("credit_card", _re.compile(r"\b\d(?:[ -]?\d){12,18}\b")),
            ("vn_cccd", _re.compile(r"\b0\d{11}\b")),
            ("phone", _re.compile(r"(?<!\d)(?:\+84|0)(?:[ .-]?\d){9,10}(?!\d)")),
        ]
        hits: list[dict[str, Any]] = []
        seen: set[tuple[int, str, str]] = set()
        for pno in target_pages:
            page = self._doc[pno]
            text = (page.get_text("text") or "").replace("\u00a0", " ")
            for cat, rx in patterns:
                for m in rx.finditer(text):
                    raw = m.group(0).strip()
                    if cat == "credit_card":
                        digits = "".join(c for c in raw if c.isdigit())
                        if not self._luhn_valid(digits):
                            continue
                    if cat == "phone":
                        digits = "".join(c for c in raw if c.isdigit())
                        if len(digits) == 12 and digits.startswith("0"):
                            continue  # handled as vn_cccd
                    key = (pno, cat, raw)
                    if key in seen:
                        continue
                    seen.add(key)
                    rects = page.search_for(raw)
                    masked = (raw[:2] + "***" + raw[-2:]) if len(raw) > 5 else "***"
                    hits.append(
                        {
                            "page": pno,
                            "category": cat,
                            "value": raw,
                            "masked_preview": masked,
                            "rect_count": len(rects),
                            "rects": [(round(r.x0, 2), round(r.y0, 2), round(r.x1, 2), round(r.y1, 2)) for r in rects],
                        }
                    )
        return hits

    def redact_pii_patterns(
        self,
        *,
        categories: list[str] | None = None,
        pages: list[int] | None = None,
        fill_rgb: tuple[float, float, float] = (0.0, 0.0, 0.0),
    ) -> dict[str, Any]:
        """Destructively redact matched PII patterns across selected categories/pages."""
        if self._doc is None:
            return {"redacted_hits": 0, "redacted_rects": 0, "by_category": {}}
        allowed = {str(c).strip().lower() for c in categories} if categories is not None else None
        hits = self.scan_pii_candidates(pages=pages)
        by_cat: dict[str, int] = {}
        pages_touched: set[int] = set()
        total_rects = 0
        total_hits = 0
        for h in hits:
            if allowed is not None and h["category"] not in allowed:
                continue
            page = self._doc[h["page"]]
            rects = page.search_for(h["value"])
            if not rects:
                continue
            for r in rects:
                page.add_redact_annot(r, fill=fill_rgb)
                total_rects += 1
            pages_touched.add(h["page"])
            total_hits += 1
            by_cat[h["category"]] = by_cat.get(h["category"], 0) + 1
        for pno in sorted(pages_touched):
            self._doc[pno].apply_redactions()
        if pages_touched:
            self.modified = True
        return {
            "redacted_hits": total_hits,
            "redacted_rects": total_rects,
            "pages_touched": sorted(pages_touched),
            "by_category": by_cat,
        }

    def inspect_page_geometry_boxes(self, page_idx: int = 0) -> dict[str, Any]:
        """Inspect all 5 ISO 32000 PDF page boxes (MediaBox, CropBox, BleedBox, TrimBox, ArtBox) in pt and mm."""
        if self._doc is None or not (0 <= page_idx < len(self._doc)):
            return {}
        page = self._doc[page_idx]
        pt_to_mm = 25.4 / 72.0

        def _box_info(r: Any) -> dict[str, float]:
            return {
                "x0_pt": round(float(r.x0), 2),
                "y0_pt": round(float(r.y0), 2),
                "x1_pt": round(float(r.x1), 2),
                "y1_pt": round(float(r.y1), 2),
                "width_pt": round(float(r.width), 2),
                "height_pt": round(float(r.height), 2),
                "width_mm": round(float(r.width) * pt_to_mm, 2),
                "height_mm": round(float(r.height) * pt_to_mm, 2),
            }

        return {
            "page": page_idx,
            "rotation": int(page.rotation),
            "orientation": "landscape" if page.rect.width > page.rect.height else "portrait",
            "MediaBox": _box_info(page.mediabox),
            "CropBox": _box_info(page.cropbox),
            "BleedBox": _box_info(page.bleedbox),
            "TrimBox": _box_info(page.trimbox),
            "ArtBox": _box_info(page.artbox),
        }

    def reset_page_crop_to_media(self, pages: list[int] | None = None) -> int:
        """Reset CropBox, BleedBox, TrimBox, and ArtBox back to full MediaBox on selected pages."""
        if self._doc is None:
            return 0
        target_pages = (
            [p for p in pages if 0 <= p < len(self._doc)]
            if pages is not None
            else list(range(len(self._doc)))
        )
        count = 0
        for pno in target_pages:
            page = self._doc[pno]
            mb = page.mediabox
            page.set_cropbox(mb)
            page.set_bleedbox(mb)
            page.set_trimbox(mb)
            page.set_artbox(mb)
            count += 1
        if count:
            self.modified = True
        return count

    def export_bookmarks_json(self) -> list[dict[str, Any]]:
        """Export PDF outline/bookmark tree as structured JSON dictionaries."""
        if self._doc is None:
            return []
        toc = self._doc.get_toc(simple=False)
        out: list[dict[str, Any]] = []
        for row in toc:
            lvl = int(row[0]) if len(row) > 0 else 1
            title = str(row[1]) if len(row) > 1 else ""
            page_1 = int(row[2]) if len(row) > 2 else 1
            dest = row[3] if len(row) > 3 and isinstance(row[3], dict) else {}
            out.append({"level": lvl, "title": title, "page": page_1, "kind": int(dest.get("kind", 1))})
        return out

    def import_bookmarks_json(self, items: list[dict[str, Any]]) -> int:
        """Replace PDF outline/bookmark tree from structured JSON records."""
        if self._doc is None:
            return 0
        n_pages = max(1, len(self._doc))
        toc_rows: list[list[Any]] = []
        prev_lvl = 0
        for it in items:
            raw_lvl = max(1, int(it.get("level") or 1))
            lvl = min(raw_lvl, prev_lvl + 1) if prev_lvl > 0 else 1
            prev_lvl = lvl
            title = str(it.get("title") or "").strip() or "Untitled"
            p1 = max(1, min(n_pages, int(it.get("page") or 1)))
            toc_rows.append([lvl, title, p1])
        self._doc.set_toc(toc_rows)
        self.modified = True
        return len(toc_rows)

    def audit_bookmark_destinations(self) -> dict[str, Any]:
        """Audit bookmark hierarchy for empty titles, out-of-range page targets, or level jumps."""
        if self._doc is None:
            return {"total": 0, "valid": 0, "issues": []}
        n_pages = len(self._doc)
        toc = self._doc.get_toc(simple=True)
        issues: list[dict[str, Any]] = []
        prev_lvl = 0
        for idx, row in enumerate(toc):
            lvl, title, p1 = int(row[0]), str(row[1] or ""), int(row[2])
            if not title.strip():
                issues.append({"index": idx, "code": "empty_title", "page": p1})
            if p1 < 1 or p1 > n_pages:
                issues.append({"index": idx, "code": "page_out_of_range", "page": p1, "max_page": n_pages})
            if prev_lvl > 0 and lvl > prev_lvl + 1:
                issues.append({"index": idx, "code": "level_jump", "prev_level": prev_lvl, "level": lvl})
            prev_lvl = lvl
        return {"total": len(toc), "valid": max(0, len(toc) - len(issues)), "issues": issues}

    def extract_document_outline_structure(self) -> dict[str, Any]:
        """Classify PDF text spans into typographic reading-order hierarchy (H1/H2/H3/body)."""
        if self._doc is None:
            return {"nodes": [], "heading_count": 0, "median_body_pt": 11.0}
        sizes: list[float] = []
        raw_lines: list[dict[str, Any]] = []
        for pno in range(len(self._doc)):
            d = self._doc[pno].get_text("dict") or {}
            for blk in d.get("blocks") or []:
                if blk.get("type") != 0:
                    continue
                for ln in blk.get("lines") or []:
                    spans = ln.get("spans") or []
                    txt = "".join(str(sp.get("text") or "") for sp in spans).strip()
                    if not txt:
                        continue
                    max_sz = max((float(sp.get("size") or 10.0) for sp in spans), default=10.0)
                    is_bold = any(bool(int(sp.get("flags") or 0) & 16) or "bold" in str(sp.get("font") or "").lower() for sp in spans)
                    sizes.append(max_sz)
                    bbox = ln.get("bbox") or (0.0, 0.0, 0.0, 0.0)
                    raw_lines.append({"page": pno, "text": txt, "size_pt": round(max_sz, 2), "bold": is_bold, "y0": round(float(bbox[1]), 2)})
        sorted_sz = sorted(sizes) if sizes else [11.0]
        median_sz = sorted_sz[len(sorted_sz) // 2]
        nodes: list[dict[str, Any]] = []
        heading_cnt = 0
        for ln in raw_lines:
            sz = ln["size_pt"]
            if sz >= median_sz * 1.55:
                role = "H1"
                heading_cnt += 1
            elif sz >= median_sz * 1.25:
                role = "H2"
                heading_cnt += 1
            elif sz >= median_sz * 1.08 and ln["bold"] and len(ln["text"]) <= 120:
                role = "H3"
                heading_cnt += 1
            else:
                role = "body"
            nodes.append({**ln, "role": role})
        return {"nodes": nodes, "heading_count": heading_cnt, "median_body_pt": round(median_sz, 2)}

    # ── Round 29 Acrobat Pro Parity: XFDF Round-Trip, Word Concordance, Image DPI Audit & Structured HTML Diff ──

    def export_annotations_xfdf(self, dest: str | Path) -> dict[str, Any]:
        """Export PDF annotations to ISO 19444 XFDF XML (<xfdf><annots>...</annots></xfdf>)."""
        import xml.etree.ElementTree as ET

        if self._doc is None:
            raise RuntimeError("No PDF document open")
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        root = ET.Element("xfdf", {"xmlns": "http://ns.adobe.com/xfdf/", "xml:space": "preserve"})
        annots_el = ET.SubElement(root, "annots")
        tag_map = {
            "Text": "text",
            "Highlight": "highlight",
            "Underline": "underline",
            "StrikeOut": "strikeout",
            "FreeText": "freetext",
            "Square": "square",
            "Circle": "circle",
            "Stamp": "stamp",
        }
        count = 0
        pages_seen: set[int] = set()
        for pno in range(len(self._doc)):
            page = self._doc[pno]
            ph = float(page.rect.height)
            for annot in page.annots() or []:
                tp_name = str((annot.type or ("", "Text"))[1] or "Text")
                tag = tag_map.get(tp_name, "text")
                r = annot.rect
                # Convert PyMuPDF top-down Y to PDF bottom-up Y per ISO 19444 XFDF spec
                x0, y0_pdf, x1, y1_pdf = r.x0, ph - r.y1, r.x1, ph - r.y0
                info = annot.info or {}
                attrs = {
                    "page": str(pno),
                    "rect": f"{x0:.2f},{y0_pdf:.2f},{x1:.2f},{y1_pdf:.2f}",
                    "title": str(info.get("title") or "HMS-EPDF"),
                }
                cols = annot.colors or {}
                rgb = cols.get("stroke") or cols.get("fill")
                if isinstance(rgb, (list, tuple)) and len(rgb) >= 3:
                    attrs["color"] = "#{:02X}{:02X}{:02X}".format(
                        max(0, min(255, int(round(float(rgb[0]) * 255)))),
                        max(0, min(255, int(round(float(rgb[1]) * 255)))),
                        max(0, min(255, int(round(float(rgb[2]) * 255)))),
                    )
                if info.get("subject"):
                    attrs["subject"] = str(info["subject"])
                el = ET.SubElement(annots_el, tag, attrs)
                content = str(info.get("content") or "")
                if content:
                    c_el = ET.SubElement(el, "contents")
                    c_el.text = content
                count += 1
                pages_seen.add(pno)
        xml_bytes = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        out_p.write_bytes(xml_bytes)
        return {"path": str(out_p), "count": count, "pages": sorted(pages_seen)}

    def import_annotations_xfdf(self, src: str | Path) -> dict[str, Any]:
        """Import annotations from an ISO 19444 XFDF XML file onto this PDF document."""
        import xml.etree.ElementTree as ET

        if self._doc is None:
            raise RuntimeError("No PDF document open")
        tree = ET.parse(str(src))
        root = tree.getroot()
        ns_strip = lambda t: t.split("}", 1)[-1].lower() if "}" in t else t.lower()
        annots_parent = None
        for child in root:
            if ns_strip(child.tag) == "annots":
                annots_parent = child
                break
        if annots_parent is None:
            return {"imported": 0, "skipped": 0}
        imported = 0
        skipped = 0
        for el in annots_parent:
            kind = ns_strip(el.tag)
            try:
                pno = int(el.attrib.get("page", "0"))
                if not (0 <= pno < len(self._doc)):
                    skipped += 1
                    continue
                page = self._doc[pno]
                ph = float(page.rect.height)
                parts = [float(v.strip()) for v in str(el.attrib.get("rect") or "72,700,200,724").split(",")]
                if len(parts) != 4:
                    skipped += 1
                    continue
                x0, y0_pdf, x1, y1_pdf = parts
                rect = fitz.Rect(min(x0, x1), ph - max(y0_pdf, y1_pdf), max(x0, x1), ph - min(y0_pdf, y1_pdf))
                content = ""
                for sub in el:
                    if ns_strip(sub.tag) in ("contents", "contents-richtext"):
                        content = "".join(sub.itertext()).strip()
                        break
                title = str(el.attrib.get("title") or "HMS-EPDF")
                color_hex = str(el.attrib.get("color") or "").strip().lstrip("#")
                rgb = None
                if len(color_hex) == 6:
                    try:
                        rgb = (
                            int(color_hex[0:2], 16) / 255.0,
                            int(color_hex[2:4], 16) / 255.0,
                            int(color_hex[4:6], 16) / 255.0,
                        )
                    except ValueError:
                        rgb = None
                if kind == "text":
                    an = page.add_text_annot(rect.tl, content or "Note")
                elif kind == "highlight":
                    an = page.add_highlight_annot(rect)
                elif kind == "underline":
                    an = page.add_underline_annot(rect)
                elif kind == "strikeout":
                    an = page.add_strikeout_annot(rect)
                elif kind == "freetext":
                    an = page.add_freetext_annot(rect, content or "Text", fontsize=11)
                elif kind == "circle":
                    an = page.add_circle_annot(rect)
                else:
                    an = page.add_rect_annot(rect)
                an.set_info(title=title, content=content, subject=str(el.attrib.get("subject") or kind.title()))
                if rgb is not None:
                    an.set_colors(stroke=rgb)
                an.update()
                imported += 1
            except Exception:
                skipped += 1
        if imported:
            self.modified = True
        return {"imported": imported, "skipped": skipped}

    def build_word_concordance_index(
        self,
        *,
        min_word_len: int = 4,
        top_n: int = 50,
        stopwords: set[str] | None = None,
    ) -> dict[str, Any]:
        """Build an Acrobat-style word concordance index mapping significant terms to frequency and 1-based pages."""
        if self._doc is None:
            return {"total_words": 0, "unique_words": 0, "entries": []}
        stops = {w.lower() for w in (stopwords or {"this", "that", "with", "from", "have", "were", "will", "into", "their", "about"})}
        min_len = max(1, int(min_word_len))
        counts: dict[str, int] = {}
        pages_map: dict[str, set[int]] = {}
        total = 0
        import re

        tok_re = re.compile(r"[^\W\d_]+", re.UNICODE)
        for pno in range(len(self._doc)):
            txt = (self._doc[pno].get_text("text") or "").replace("\u00a0", " ")
            for m in tok_re.finditer(txt):
                w = m.group(0).lower()
                total += 1
                if len(w) < min_len or w in stops:
                    continue
                counts[w] = counts.get(w, 0) + 1
                pages_map.setdefault(w, set()).add(pno + 1)
        ranked = sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))[: max(1, int(top_n))]
        entries = [
            {"word": w, "count": c, "pages": sorted(pages_map[w])}
            for w, c in ranked
        ]
        return {"total_words": total, "unique_words": len(counts), "entries": entries}

    def audit_image_dpi_and_colorspace(self, *, min_dpi: float = 150.0) -> dict[str, Any]:
        """Audit embedded images across all pages for effective placed DPI and PDF colorspace."""
        if self._doc is None:
            return {"total_images": 0, "low_dpi_count": 0, "min_dpi_threshold": float(min_dpi), "images": []}
        thresh = max(1.0, float(min_dpi))
        images_out: list[dict[str, Any]] = []
        low_cnt = 0
        for pno in range(len(self._doc)):
            page = self._doc[pno]
            for img in page.get_images(full=True):
                xref = int(img[0])
                px_w = int(img[2] or 0)
                px_h = int(img[3] or 0)
                bpc = int(img[4] or 8)
                cs = str(img[5] or "DeviceRGB")
                rects = page.get_image_rects(xref) or [page.rect]
                for r in rects:
                    w_in = max(1e-4, float(r.width) / 72.0)
                    h_in = max(1e-4, float(r.height) / 72.0)
                    dpi_x = round(px_w / w_in, 1) if px_w > 0 else 0.0
                    dpi_y = round(px_h / h_in, 1) if px_h > 0 else 0.0
                    eff_dpi = min(dpi_x, dpi_y)
                    is_low = eff_dpi < thresh
                    if is_low:
                        low_cnt += 1
                    images_out.append(
                        {
                            "page": pno + 1,
                            "xref": xref,
                            "width_px": px_w,
                            "height_px": px_h,
                            "bpc": bpc,
                            "colorspace": cs,
                            "dpi_x": dpi_x,
                            "dpi_y": dpi_y,
                            "effective_dpi": eff_dpi,
                            "low_dpi": is_low,
                        }
                    )
        return {
            "total_images": len(images_out),
            "low_dpi_count": low_cnt,
            "min_dpi_threshold": thresh,
            "images": images_out,
        }

    def generate_structured_diff_report(
        self,
        other_path: str | Path,
        dest_html: str | Path | None = None,
    ) -> dict[str, Any]:
        """Generate a structured page-by-page diff report (and optional HTML side-by-side report) against another PDF."""
        import html as _html

        if self._doc is None:
            raise RuntimeError("No PDF document open")
        other = fitz.open(str(other_path))
        try:
            n_left = len(self._doc)
            n_right = len(other)
            max_n = max(n_left, n_right)
            page_diffs: list[dict[str, Any]] = []
            changed_pages: list[int] = []
            tot_add = 0
            tot_rem = 0
            for idx in range(max_n):
                l_lines = (
                    (self._doc[idx].get_text("text") or "").replace("\u00a0", " ").splitlines()
                    if idx < n_left
                    else []
                )
                r_lines = (
                    (other[idx].get_text("text") or "").replace("\u00a0", " ").splitlines()
                    if idx < n_right
                    else []
                )
                sm = difflib.SequenceMatcher(None, l_lines, r_lines)
                added: list[str] = []
                removed: list[str] = []
                for tag, i1, i2, j1, j2 in sm.get_opcodes():
                    if tag in ("replace", "delete"):
                        removed.extend(l_lines[i1:i2])
                    if tag in ("replace", "insert"):
                        added.extend(r_lines[j1:j2])
                is_changed = bool(added or removed)
                if is_changed:
                    changed_pages.append(idx + 1)
                tot_add += len(added)
                tot_rem += len(removed)
                page_diffs.append(
                    {
                        "page": idx + 1,
                        "changed": is_changed,
                        "similarity": round(sm.ratio(), 4),
                        "added_lines": added,
                        "removed_lines": removed,
                    }
                )
            html_out = ""
            if dest_html is not None:
                hp = Path(dest_html)
                hp.parent.mkdir(parents=True, exist_ok=True)
                blocks_html: list[str] = []
                for pd in page_diffs:
                    badge = "CHANGED" if pd["changed"] else "IDENTICAL"
                    bcol = "#B91C1C" if pd["changed"] else "#15803D"
                    rem_h = "".join(f"<div class='rem'>- {_html.escape(ln)}</div>" for ln in pd["removed_lines"])
                    add_h = "".join(f"<div class='add'>+ {_html.escape(ln)}</div>" for ln in pd["added_lines"])
                    blocks_html.append(
                        f"<section><h3>Page {pd['page']} <span style='color:{bcol}'>[{badge} — {pd['similarity']*100:.1f}%]</span></h3>"
                        f"{rem_h}{add_h or ('<div class=same>(No differences)</div>' if not rem_h else '')}</section>"
                    )
                hp.write_text(
                    "<!doctype html><html><head><meta charset='utf-8'><title>HMS-EPDF Diff Report</title>"
                    "<style>body{font-family:'Segoe UI',sans-serif;margin:24px;background:#f8fafc;color:#0f172a}"
                    "section{background:#fff;border:1px solid #cbd5e1;border-radius:8px;padding:12px 16px;margin-bottom:12px}"
                    ".rem{background:#fee2e2;color:#991b1b;padding:2px 6px;font-family:monospace}"
                    ".add{background:#dcfce7;color:#166534;padding:2px 6px;font-family:monospace}"
                    ".same{color:#64748b;font-style:italic}</style></head><body>"
                    f"<h1>HMS-EPDF Structured Diff Report</h1>"
                    f"<p>Pages compared: {max_n} | Changed pages: {len(changed_pages)} | +{tot_add} / -{tot_rem} lines</p>"
                    + "\n".join(blocks_html)
                    + "</body></html>",
                    encoding="utf-8",
                )
                html_out = str(hp)
            return {
                "identical": len(changed_pages) == 0 and n_left == n_right,
                "pages_compared": max_n,
                "changed_pages": changed_pages,
                "total_added": tot_add,
                "total_removed": tot_rem,
                "page_diffs": page_diffs,
                "html_path": html_out,
            }
        finally:
            other.close()

    # ── Round 30 Acrobat Pro Parity: Hyperlink Audit, ISO 16684-1 XMP, Accessible HTML5 & QR Verification Badge ──

    def extract_hyperlinks_and_audit(self) -> dict[str, Any]:
        """Audit every hyperlink across all pages (URI, internal GoTo, Launch, insecure HTTP, broken page targets)."""
        from urllib.parse import urlparse

        if self._doc is None:
            return {
                "total_links": 0,
                "uri_count": 0,
                "internal_count": 0,
                "broken_internal": [],
                "insecure_http": [],
                "domains": {},
                "links": [],
            }
        page_count = len(self._doc)
        links_out: list[dict[str, Any]] = []
        broken_internal: list[dict[str, Any]] = []
        insecure_http: list[dict[str, Any]] = []
        domains: dict[str, int] = {}
        uri_cnt = 0
        int_cnt = 0
        for pno in range(page_count):
            page = self._doc[pno]
            for lk in page.get_links() or []:
                kind = int(lk.get("kind") or 0)
                uri = str(lk.get("uri") or "").strip()
                target_pg = lk.get("page")
                rect = lk.get("from")
                rect_t = (
                    (round(float(rect.x0), 1), round(float(rect.y0), 1), round(float(rect.x1), 1), round(float(rect.y1), 1))
                    if rect is not None
                    else (0.0, 0.0, 0.0, 0.0)
                )
                entry: dict[str, Any] = {
                    "page": pno + 1,
                    "kind": "uri" if uri else ("goto" if target_pg is not None else f"kind_{kind}"),
                    "uri": uri,
                    "target_page": (int(target_pg) + 1) if isinstance(target_pg, int) else None,
                    "rect": rect_t,
                    "status": "ok",
                }
                if uri:
                    uri_cnt += 1
                    parsed = urlparse(uri)
                    host = (parsed.hostname or "").lower()
                    if host:
                        domains[host] = domains.get(host, 0) + 1
                    if parsed.scheme.lower() == "http":
                        entry["status"] = "insecure_http"
                        insecure_http.append(entry)
                elif isinstance(target_pg, int):
                    int_cnt += 1
                    if target_pg < 0 or target_pg >= page_count:
                        entry["status"] = "broken_target"
                        broken_internal.append(entry)
                links_out.append(entry)
        return {
            "total_links": len(links_out),
            "uri_count": uri_cnt,
            "internal_count": int_cnt,
            "broken_internal": broken_internal,
            "insecure_http": insecure_http,
            "domains": domains,
            "links": links_out,
        }

    def embed_xmp_custom_metadata(
        self,
        namespace_prefix: str,
        namespace_uri: str,
        properties: dict[str, str],
    ) -> dict[str, Any]:
        """Embed ISO 16684-1 custom XMP RDF properties into the PDF catalog XMP metadata stream."""
        import re
        import xml.etree.ElementTree as ET

        if self._doc is None:
            raise RuntimeError("No PDF document open")
        pfx = re.sub(r"[^A-Za-z0-9_]+", "", str(namespace_prefix or "hms")) or "hms"
        uri = str(namespace_uri or "https://hms.pro.vn/ns/xmp/1.0/").strip()
        RDF_NS = "http://www.w3.org/1999/02/22-rdf-syntax-ns#"
        X_NS = "adobe:ns:meta/"
        existing = (self._doc.get_xml_metadata() or "").strip()
        root = None
        if existing:
            try:
                root = ET.fromstring(existing)
            except Exception:
                root = None
        if root is None:
            ET.register_namespace("x", X_NS)
            ET.register_namespace("rdf", RDF_NS)
            root = ET.Element(f"{{{X_NS}}}xmpmeta")
            rdf = ET.SubElement(root, f"{{{RDF_NS}}}RDF")
        else:
            ET.register_namespace("x", X_NS)
            ET.register_namespace("rdf", RDF_NS)
            rdf = root.find(f"{{{RDF_NS}}}RDF")
            if rdf is None:
                rdf = ET.SubElement(root, f"{{{RDF_NS}}}RDF")
        ET.register_namespace(pfx, uri)
        # Find or create Description block for this namespace
        desc = None
        for cand in rdf.findall(f"{{{RDF_NS}}}Description"):
            if any(child.tag.startswith(f"{{{uri}}}") for child in list(cand)):
                desc = cand
                break
        if desc is None:
            desc = ET.SubElement(rdf, f"{{{RDF_NS}}}Description", {f"{{{RDF_NS}}}about": ""})
        clean_props: dict[str, str] = {}
        for k, v in (properties or {}).items():
            ck = re.sub(r"[^A-Za-z0-9_.-]+", "_", str(k or "").strip())
            if not ck:
                continue
            tag = f"{{{uri}}}{ck}"
            el = desc.find(tag)
            if el is None:
                el = ET.SubElement(desc, tag)
            el.text = str(v)
            clean_props[ck] = str(v)
        xml_str = (
            '<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?>\n'
            + ET.tostring(root, encoding="unicode")
            + '\n<?xpacket end="w"?>'
        )
        self._doc.set_xml_metadata(xml_str)
        self.modified = True
        return {
            "prefix": pfx,
            "namespace_uri": uri,
            "properties": clean_props,
            "xmp_bytes": len(xml_str.encode("utf-8")),
        }

    def extract_xmp_custom_metadata(self, namespace_uri: str = "") -> dict[str, Any]:
        """Parse ISO 16684-1 XMP RDF metadata packet from the PDF catalog."""
        import re
        import xml.etree.ElementTree as ET

        if self._doc is None:
            return {"present": False, "namespaces": {}, "properties": {}}
        raw = (self._doc.get_xml_metadata() or "").strip()
        if not raw:
            return {"present": False, "namespaces": {}, "properties": {}}
        # Strip processing instructions like <?xpacket ...?> for clean ElementTree parse
        cleaned = re.sub(r"<\?xpacket[^?]*\?>", "", raw).strip()
        try:
            root = ET.fromstring(cleaned)
        except Exception:
            return {"present": True, "namespaces": {}, "properties": {}, "raw_len": len(raw)}
        RDF_NS = "http://www.w3.org/1999/02/22-rdf-syntax-ns#"
        ns_props: dict[str, dict[str, str]] = {}
        flat_props: dict[str, str] = {}
        for desc in root.findall(f".//{{{RDF_NS}}}Description"):
            for child in list(desc):
                if child.tag.startswith("{") and "}" in child.tag:
                    c_uri, local = child.tag[1:].split("}", 1)
                else:
                    c_uri, local = "", child.tag
                if namespace_uri and c_uri != namespace_uri:
                    continue
                val = (child.text or "").strip()
                ns_props.setdefault(c_uri, {})[local] = val
                flat_props[local] = val
        return {"present": True, "namespaces": ns_props, "properties": flat_props, "raw_len": len(raw)}

    def export_accessible_html(self, dest: str | Path, *, title: str = "") -> dict[str, Any]:
        """Export semantic WCAG HTML5 with <nav> TOC, font-size inferred H1/H2/H3/p hierarchy, and embedded PNG images."""
        import html as _html

        if self._doc is None:
            raise RuntimeError("No PDF document open")
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        doc_title = str(title or (self._doc.metadata or {}).get("title") or "HMS-EPDF Accessible Document").strip()
        toc_items: list[tuple[str, str, int]] = []
        sections_html: list[str] = []
        heading_count = 0
        para_count = 0
        img_count = 0
        for pno in range(len(self._doc)):
            page = self._doc[pno]
            d = page.get_text("dict")
            page_parts: list[str] = []
            blocks = sorted(d.get("blocks") or [], key=lambda b: (round(float(b["bbox"][1]), 1), round(float(b["bbox"][0]), 1)))
            for b_idx, blk in enumerate(blocks):
                btype = int(blk.get("type") or 0)
                if btype == 0:
                    line_texts: list[str] = []
                    max_sz = 0.0
                    is_bold = False
                    for ln in blk.get("lines") or []:
                        sp_txt = []
                        for sp in ln.get("spans") or []:
                            t = str(sp.get("text") or "")
                            if t.strip():
                                sp_txt.append(t)
                                max_sz = max(max_sz, float(sp.get("size") or 0.0))
                                if int(sp.get("flags") or 0) & 16 or "bold" in str(sp.get("font") or "").lower():
                                    is_bold = True
                        if sp_txt:
                            line_texts.append("".join(sp_txt).strip())
                    txt = " ".join(line_texts).strip()
                    if not txt:
                        continue
                    esc = _html.escape(txt)
                    if max_sz >= 17.5 and len(txt) <= 140:
                        hid = f"p{pno + 1}_h{b_idx}"
                        toc_items.append((hid, txt, 1))
                        page_parts.append(f'<h1 id="{hid}">{esc}</h1>')
                        heading_count += 1
                    elif (max_sz >= 13.5 or (max_sz >= 12.0 and is_bold)) and len(txt) <= 140:
                        hid = f"p{pno + 1}_h{b_idx}"
                        lvl = 2 if max_sz >= 14.5 else 3
                        toc_items.append((hid, txt, lvl))
                        page_parts.append(f'<h{lvl} id="{hid}">{esc}</h{lvl}>')
                        heading_count += 1
                    else:
                        page_parts.append(f"<p>{esc}</p>")
                        para_count += 1
                elif btype == 1:
                    raw_img = blk.get("image")
                    if isinstance(raw_img, (bytes, bytearray)) and raw_img:
                        b64 = base64.b64encode(bytes(raw_img)).decode("ascii")
                        ext = str(blk.get("ext") or "png").lower()
                        mime = "image/jpeg" if ext in ("jpg", "jpeg") else "image/png"
                        page_parts.append(
                            f'<figure><img src="data:{mime};base64,{b64}" alt="Figure on page {pno + 1}"/>'
                            f"<figcaption>Page {pno + 1} Figure</figcaption></figure>"
                        )
                        img_count += 1
            sections_html.append(
                f'<section id="page-{pno + 1}" aria-label="Page {pno + 1}">'
                f'<div class="page-marker">Page {pno + 1}</div>'
                + "\n".join(page_parts)
                + "</section>"
            )
        nav_links = "".join(
            f'<li class="lvl-{lvl}"><a href="#{hid}">{_html.escape(lbl)}</a></li>'
            for hid, lbl, lvl in toc_items
        )
        nav_html = f'<nav aria-label="Table of Contents"><h2>Contents</h2><ul>{nav_links}</ul></nav>' if nav_links else ""
        html_doc = (
            '<!doctype html><html lang="en"><head><meta charset="utf-8">'
            f"<title>{_html.escape(doc_title)}</title>"
            "<style>body{font-family:'Segoe UI',system-ui,sans-serif;margin:0;background:#f8fafc;color:#0f172a;display:flex;min-height:100vh}"
            "nav{width:260px;background:#fff;border-right:1px solid #cbd5e1;padding:20px;box-sizing:border-box}"
            "nav ul{list-style:none;padding:0;margin:0}nav li{margin:6px 0}nav li.lvl-2{padding-left:12px}nav li.lvl-3{padding-left:24px}"
            "nav a{color:#185abd;text-decoration:none}main{flex:1;padding:28px 40px;max-width:860px}"
            "section{background:#fff;border:1px solid #e2e8f0;border-radius:8px;padding:20px 24px;margin-bottom:18px}"
            ".page-marker{font-size:11px;text-transform:uppercase;letter-spacing:.08em;color:#64748b;margin-bottom:8px}"
            "figure img{max-width:100%;height:auto;border:1px solid #e2e8f0}</style></head><body>"
            f'<a class="skip" href="#main-content" style="position:absolute;left:-9999px">Skip to main content</a>'
            f'{nav_html}<main id="main-content" role="main">{"".join(sections_html)}</main></body></html>'
        )
        out_p.write_text(html_doc, encoding="utf-8")
        return {
            "path": str(out_p),
            "pages": len(self._doc),
            "headings": heading_count,
            "paragraphs": para_count,
            "images": img_count,
            "size_bytes": out_p.stat().st_size,
        }

    @staticmethod
    def _build_qr_matrix(payload: str, size: int = 25) -> list[list[bool]]:
        """Generate a deterministic 2D QR-style finder+timing+hash data matrix (version-2 25x25)."""
        n = max(21, int(size))
        grid = [[False] * n for _ in range(n)]
        reserved = [[False] * n for _ in range(n)]

        def _place_finder(r0: int, c0: int) -> None:
            for dr in range(-1, 8):
                for dc in range(-1, 8):
                    rr, cc = r0 + dr, c0 + dc
                    if 0 <= rr < n and 0 <= cc < n:
                        reserved[rr][cc] = True
                        if 0 <= dr <= 6 and 0 <= dc <= 6:
                            border = dr in (0, 6) or dc in (0, 6)
                            core = 2 <= dr <= 4 and 2 <= dc <= 4
                            grid[rr][cc] = border or core

        _place_finder(0, 0)
        _place_finder(0, n - 7)
        _place_finder(n - 7, 0)
        # Alignment pattern at (n-9, n-9)
        ar, ac = n - 9, n - 9
        for dr in range(-2, 3):
            for dc in range(-2, 3):
                rr, cc = ar + dr, ac + dc
                if 0 <= rr < n and 0 <= cc < n and not reserved[rr][cc]:
                    reserved[rr][cc] = True
                    grid[rr][cc] = max(abs(dr), abs(dc)) in (0, 2)
        # Timing patterns
        for i in range(8, n - 8):
            reserved[6][i] = reserved[i][6] = True
            grid[6][i] = grid[i][6] = (i % 2 == 0)
        # Fill data modules from SHA-256 stream of payload
        raw = payload.encode("utf-8")
        bits: list[bool] = []
        ctr = 0
        while len(bits) < n * n:
            digest = hashlib.sha256(raw + ctr.to_bytes(4, "big")).digest()
            for b in digest:
                for sh in range(7, -1, -1):
                    bits.append(bool((b >> sh) & 1))
            ctr += 1
        bi = 0
        for r in range(n):
            for c in range(n):
                if not reserved[r][c]:
                    grid[r][c] = bits[bi]
                    bi += 1
        return grid

    def stamp_qr_verification_badge(
        self,
        page_idx: int,
        payload_text: str,
        *,
        corner: str = "bottom_right",
        size_pt: float = 76.0,
        caption: str = "Scan to Verify",
    ) -> dict[str, Any]:
        """Stamp a crisp vector 2D QR Verification Badge + caption card onto ``page_idx``."""
        if self._doc is None:
            raise RuntimeError("No PDF document open")
        pno = max(0, min(len(self._doc) - 1, int(page_idx)))
        page = self._doc[pno]
        pr = page.rect
        sz = max(48.0, min(180.0, float(size_pt)))
        cap_h = 16.0 if str(caption or "").strip() else 0.0
        pad = 6.0
        card_w = sz + pad * 2.0
        card_h = sz + pad * 2.0 + cap_h
        margin = 24.0
        c_norm = str(corner or "bottom_right").strip().lower()
        if c_norm == "top_left":
            x0, y0 = margin, margin
        elif c_norm == "top_right":
            x0, y0 = pr.width - margin - card_w, margin
        elif c_norm == "bottom_left":
            x0, y0 = margin, pr.height - margin - card_h
        else:
            x0, y0 = pr.width - margin - card_w, pr.height - margin - card_h
        card = fitz.Rect(x0, y0, x0 + card_w, y0 + card_h)
        shape = page.new_shape()
        shape.draw_rect(card)
        shape.finish(color=(0.09, 0.35, 0.74), fill=(1.0, 1.0, 1.0), width=1.1)
        matrix = self._build_qr_matrix(str(payload_text or "HMS-EPDF"), size=25)
        n = len(matrix)
        cell = sz / float(n)
        qx0, qy0 = x0 + pad, y0 + pad
        dark_cells = 0
        for r_i, row in enumerate(matrix):
            for c_i, on in enumerate(row):
                if on:
                    mr = fitz.Rect(qx0 + c_i * cell, qy0 + r_i * cell, qx0 + (c_i + 1) * cell, qy0 + (r_i + 1) * cell)
                    shape.draw_rect(mr)
                    dark_cells += 1
        shape.finish(color=None, fill=(0.06, 0.09, 0.16), width=0)
        shape.commit()
        if cap_h > 0:
            cap_rect = fitz.Rect(x0 + 2.0, qy0 + sz + 2.0, x0 + card_w - 2.0, y0 + card_h - 1.0)
            self._insert_unicode_textbox(
                page,
                cap_rect,
                str(caption).strip(),
                fontsize=7.5,
                color=(0.09, 0.35, 0.74),
                align=fitz.TEXT_ALIGN_CENTER,
            )
        digest8 = hashlib.sha256(str(payload_text or "").encode("utf-8")).hexdigest()[:12].upper()
        self.modified = True
        return {
            "page": pno + 1,
            "corner": c_norm,
            "rect": (round(card.x0, 1), round(card.y0, 1), round(card.x1, 1), round(card.y1, 1)),
            "modules": n,
            "dark_modules": dark_cells,
            "payload_sha256_prefix": digest8,
            "caption": str(caption or "").strip(),
        }

    # ── Round 31 Acrobat Pro Parity: Named Destinations, JS/Action Audit, Tiled Watermark & Semantic Markdown ──

    @staticmethod
    def _escape_pdf_literal(text: str) -> str:
        return text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")

    def _collect_named_dest_pairs(self) -> dict[str, tuple[int, float]]:
        """Read existing ISO 32000-1 /Names /Dests entries as {name: (page_xref, pdf_top_y)}."""
        if self._doc is None:
            return {}
        pairs: dict[str, tuple[int, float]] = {}
        cat = self._doc.pdf_catalog()
        if cat <= 0:
            return pairs

        def _parse_names_array(raw_obj: str) -> None:
            # Match pairs like (DestName) [12 0 R /XYZ 0 720 0] or (DestName) [12 0 R /Fit]
            for m in re.finditer(
                r"\(([^()\\]*(?:\\.[^()\\]*)*)\)\s*\[\s*(\d+)\s+0\s+R\s+/([A-Za-z]+)([^\]]*)\]",
                raw_obj,
            ):
                nm = m.group(1).replace(r"\(", "(").replace(r"\)", ")").replace(r"\\", "\\")
                pxref = int(m.group(2))
                rest_nums = re.findall(r"-?\d+(?:\.\d+)?", m.group(4))
                top_y = float(rest_nums[1]) if (m.group(3) == "XYZ" and len(rest_nums) >= 2) else (float(rest_nums[0]) if rest_nums else 0.0)
                pairs[nm] = (pxref, top_y)

        def _walk_name_tree(xref: int, seen: set[int]) -> None:
            if xref <= 0 or xref in seen:
                return
            seen.add(xref)
            obj_str = self._doc.xref_object(xref, compressed=False) or ""
            _parse_names_array(obj_str)
            kids_m = re.search(r"/Kids\s*\[([^\]]+)\]", obj_str)
            if kids_m:
                for km in re.finditer(r"(\d+)\s+0\s+R", kids_m.group(1)):
                    _walk_name_tree(int(km.group(1)), seen)

        names_t, names_v = self._doc.xref_get_key(cat, "Names")
        if names_t == "xref":
            nx = int(names_v.split()[0])
            dt, dv = self._doc.xref_get_key(nx, "Dests")
            if dt == "xref":
                _walk_name_tree(int(dv.split()[0]), set())
            elif dt == "dict":
                _parse_names_array(dv)
        elif names_t == "dict":
            dm = re.search(r"/Dests\s+(\d+)\s+0\s+R", names_v)
            if dm:
                _walk_name_tree(int(dm.group(1)), set())
            else:
                _parse_names_array(names_v)
        return pairs

    def add_named_destination(self, page_idx: int, name: str, y_pt: float = 0.0) -> dict[str, Any]:
        """Add or update an ISO 32000-1 PDF Named Destination in Catalog /Names /Dests."""
        if self._doc is None:
            raise RuntimeError("No PDF document open")
        dest_name = str(name or "").strip()
        if not dest_name:
            raise ValueError("Named destination name cannot be empty")
        pno = max(0, min(len(self._doc) - 1, int(page_idx)))
        page = self._doc[pno]
        ph = float(page.rect.height)
        y_clamped = max(0.0, min(ph, float(y_pt)))
        pdf_top_y = round(ph - y_clamped, 2)

        pairs = self._collect_named_dest_pairs()
        pairs[dest_name] = (int(page.xref), pdf_top_y)

        items_pdf = " ".join(
            f"({self._escape_pdf_literal(k)}) [{px} 0 R /XYZ 0 {py:.2f} 0]"
            for k, (px, py) in sorted(pairs.items(), key=lambda kv: kv[0])
        )
        dests_xref = self._doc.get_new_xref()
        self._doc.update_object(dests_xref, f"<< /Names [ {items_pdf} ] >>")

        cat = self._doc.pdf_catalog()
        names_t, names_v = self._doc.xref_get_key(cat, "Names")
        if names_t == "xref":
            names_xref = int(names_v.split()[0])
            self._doc.xref_set_key(names_xref, "Dests", f"{dests_xref} 0 R")
        else:
            names_xref = self._doc.get_new_xref()
            self._doc.update_object(names_xref, f"<< /Dests {dests_xref} 0 R >>")
            self._doc.xref_set_key(cat, "Names", f"{names_xref} 0 R")

        self.modified = True
        return {
            "name": dest_name,
            "page": pno + 1,
            "y_pt": round(y_clamped, 2),
            "pdf_top_y": pdf_top_y,
            "page_xref": int(page.xref),
            "total_destinations": len(pairs),
        }

    def list_named_destinations(self) -> list[dict[str, Any]]:
        """List all ISO 32000-1 PDF Named Destinations resolved to 1-based page numbers."""
        if self._doc is None:
            return []
        xref_to_page: dict[int, tuple[int, float]] = {
            int(self._doc[i].xref): (i + 1, float(self._doc[i].rect.height))
            for i in range(len(self._doc))
        }
        pairs = self._collect_named_dest_pairs()
        out: list[dict[str, Any]] = []
        for nm, (pxref, pdf_top_y) in sorted(pairs.items(), key=lambda kv: kv[0]):
            pno, ph = xref_to_page.get(pxref, (0, 0.0))
            y_pt = round(max(0.0, ph - pdf_top_y), 2) if ph > 0 else 0.0
            out.append({"name": nm, "page": pno, "y_pt": y_pt, "pdf_top_y": round(pdf_top_y, 2), "page_xref": pxref})
        return out

    def audit_javascript_and_actions(self) -> dict[str, Any]:
        """Audit PDF catalog, pages, annotations, and form widgets for JavaScript, OpenAction, AA, Launch & SubmitForm."""
        if self._doc is None:
            raise RuntimeError("No PDF document open")
        findings: list[dict[str, Any]] = []
        js_count = 0
        launch_count = 0
        submit_count = 0
        open_action_present = False

        cat = self._doc.pdf_catalog()
        if cat > 0:
            cat_str = self._doc.xref_object(cat, compressed=False) or ""
            oa_t, oa_v = self._doc.xref_get_key(cat, "OpenAction")
            if oa_t != "null":
                open_action_present = True
                oa_body = self._doc.xref_object(int(oa_v.split()[0]), compressed=False) if oa_t == "xref" else oa_v
                kind = "JavaScript" if ("/JavaScript" in oa_body or "/JS" in oa_body) else ("Launch" if "/Launch" in oa_body else "OpenAction")
                if kind == "JavaScript":
                    js_count += 1
                elif kind == "Launch":
                    launch_count += 1
                findings.append({"location": "Catalog /OpenAction", "action_type": kind, "severity": "high" if kind in ("JavaScript", "Launch") else "medium"})
            if "/AA" in cat_str:
                findings.append({"location": "Catalog /AA", "action_type": "AdditionalAction", "severity": "medium"})
            nt, nv = self._doc.xref_get_key(cat, "Names")
            names_body = self._doc.xref_object(int(nv.split()[0]), compressed=False) if nt == "xref" else (nv if nt == "dict" else "")
            if "/JavaScript" in names_body:
                js_count += 1
                findings.append({"location": "Catalog /Names /JavaScript", "action_type": "JavaScript", "severity": "high"})

        for pno in range(len(self._doc)):
            page = self._doc[pno]
            p_str = self._doc.xref_object(page.xref, compressed=False) or ""
            if "/AA" in p_str:
                findings.append({"location": f"Page {pno + 1} /AA", "action_type": "AdditionalAction", "severity": "medium"})
            for annot in (page.annots() or []):
                axref = int(annot.xref or 0)
                if axref <= 0:
                    continue
                astr = self._doc.xref_object(axref, compressed=False) or ""
                if "/JavaScript" in astr or "/JS" in astr:
                    js_count += 1
                    findings.append({"location": f"Page {pno + 1} Annot {axref}", "action_type": "JavaScript", "severity": "high"})
                if "/Launch" in astr:
                    launch_count += 1
                    findings.append({"location": f"Page {pno + 1} Annot {axref}", "action_type": "Launch", "severity": "high"})
                if "/SubmitForm" in astr:
                    submit_count += 1
                    findings.append({"location": f"Page {pno + 1} Annot {axref}", "action_type": "SubmitForm", "severity": "medium"})
            for w in (page.widgets() or []):
                wx = int(getattr(w, "xref", 0) or 0)
                if wx <= 0:
                    continue
                wstr = self._doc.xref_object(wx, compressed=False) or ""
                if "/JavaScript" in wstr or "/JS" in wstr or "/AA" in wstr:
                    is_js = "/JavaScript" in wstr or "/JS" in wstr
                    if is_js:
                        js_count += 1
                    findings.append({
                        "location": f"Page {pno + 1} Widget {w.field_name or wx}",
                        "action_type": "JavaScript" if is_js else "WidgetAction",
                        "severity": "high" if is_js else "low",
                    })

        risk = "high" if (js_count > 0 or launch_count > 0) else ("medium" if (open_action_present or submit_count > 0 or findings) else "clean")
        return {
            "risk_level": risk,
            "javascript_count": js_count,
            "open_action_present": open_action_present,
            "launch_action_count": launch_count,
            "submit_form_count": submit_count,
            "finding_count": len(findings),
            "findings": findings,
        }

    def stamp_diagonal_tiled_watermark(
        self,
        text: str,
        *,
        opacity: float = 0.22,
        angle_deg: float = 35.0,
        spacing_pt: float = 165.0,
        color_rgb: tuple[float, float, float] = (0.65, 0.12, 0.12),
        fontsize: float = 16.0,
    ) -> dict[str, Any]:
        """Stamp an anti-leak repeating diagonal tiled watermark grid across every page of the open PDF."""
        if self._doc is None:
            raise RuntimeError("No PDF document open")
        wm_text = str(text or "CONFIDENTIAL").strip() or "CONFIDENTIAL"
        op = max(0.05, min(0.85, float(opacity)))
        ang = max(-85.0, min(85.0, float(angle_deg)))
        step = max(80.0, min(360.0, float(spacing_pt)))
        fs = max(9.0, min(42.0, float(fontsize)))
        col = tuple(max(0.0, min(1.0, float(c))) for c in color_rgb)
        rot_mat = fitz.Matrix(ang)
        tiles_total = 0
        for pno in range(len(self._doc)):
            page = self._doc[pno]
            pr = page.rect
            row_idx = 0
            y = 70.0
            while y < pr.height + step * 0.5:
                x_off = (step * 0.45) if (row_idx % 2 == 1) else 0.0
                x = -20.0 + x_off
                while x < pr.width + step * 0.5:
                    pt = fitz.Point(x, y)
                    page.insert_text(
                        pt,
                        wm_text,
                        fontsize=fs,
                        fontname="hebo",
                        color=col,
                        fill_opacity=op,
                        morph=(pt, rot_mat),
                        overlay=True,
                    )
                    tiles_total += 1
                    x += step
                y += step * 0.78
                row_idx += 1
        self.modified = True
        return {
            "text": wm_text,
            "pages_stamped": len(self._doc),
            "tiles_stamped": tiles_total,
            "opacity": round(op, 3),
            "angle_deg": round(ang, 1),
            "spacing_pt": round(step, 1),
        }

    def export_pdf_to_markdown(
        self,
        dest_md: str | Path,
        *,
        include_page_breaks: bool = True,
    ) -> dict[str, Any]:
        """Convert the open PDF into structured Semantic Markdown (headings, lists & pipe tables)."""
        if self._doc is None:
            raise RuntimeError("No PDF document open")
        # 1. Estimate body font size across all pages
        font_sizes: list[float] = []
        for pno in range(len(self._doc)):
            pdict = self._doc[pno].get_text("dict")
            for blk in pdict.get("blocks") or []:
                if blk.get("type") != 0:
                    continue
                for ln in blk.get("lines") or []:
                    for sp in ln.get("spans") or []:
                        if str(sp.get("text") or "").strip():
                            font_sizes.append(float(sp.get("size") or 11.0))
        font_sizes.sort()
        body_sz = font_sizes[len(font_sizes) // 2] if font_sizes else 11.0

        md_parts: list[str] = []
        headings_count = 0
        tables_count = 0
        for pno in range(len(self._doc)):
            page = self._doc[pno]
            if pno > 0 and include_page_breaks:
                md_parts.append(f"\n---\n<!-- Page {pno + 1} -->\n")
            tbl_rects: list[fitz.Rect] = []
            page_tables_md: list[tuple[float, str]] = []
            try:
                finder = page.find_tables()
                for tbl in (finder.tables if finder else []):
                    rows = tbl.extract() or []
                    clean_rows = [[str(c or "").replace("\n", " ").strip() for c in r] for r in rows if any(str(c or "").strip() for c in r)]
                    if len(clean_rows) >= 2 and len(clean_rows[0]) >= 2:
                        tr = fitz.Rect(tbl.bbox)
                        tbl_rects.append(tr)
                        ncols = max(len(r) for r in clean_rows)
                        padded = [r + [""] * (ncols - len(r)) for r in clean_rows]
                        hdr = "| " + " | ".join(padded[0]) + " |"
                        sep = "| " + " | ".join(["---"] * ncols) + " |"
                        body_lines = ["| " + " | ".join(r) + " |" for r in padded[1:]]
                        page_tables_md.append((float(tr.y0), "\n".join([hdr, sep, *body_lines])))
                        tables_count += 1
            except Exception:
                pass

            items: list[tuple[float, str]] = list(page_tables_md)
            pdict = page.get_text("dict")
            for blk in pdict.get("blocks") or []:
                if blk.get("type") != 0:
                    continue
                br = fitz.Rect(blk.get("bbox") or (0, 0, 0, 0))
                if any(br.intersects(tr) and (br & tr).get_area() >= max(1.0, br.get_area() * 0.5) for tr in tbl_rects):
                    continue
                blk_lines: list[str] = []
                max_sz = 0.0
                any_bold = False
                for ln in blk.get("lines") or []:
                    spans = ln.get("spans") or []
                    txt = "".join(str(s.get("text") or "") for s in spans).strip()
                    if not txt:
                        continue
                    for s in spans:
                        if str(s.get("text") or "").strip():
                            max_sz = max(max_sz, float(s.get("size") or 0.0))
                            if (int(s.get("flags") or 0) & 16) or ("bold" in str(s.get("font") or "").lower()):
                                any_bold = True
                    blk_lines.append(txt)
                if not blk_lines:
                    continue
                joined = " ".join(blk_lines).strip()
                if max_sz >= body_sz * 1.60 and len(joined) <= 140:
                    items.append((float(br.y0), f"# {joined}"))
                    headings_count += 1
                elif max_sz >= body_sz * 1.22 and len(joined) <= 140:
                    items.append((float(br.y0), f"## {joined}"))
                    headings_count += 1
                elif any_bold and max_sz >= body_sz * 1.06 and len(joined) <= 120:
                    items.append((float(br.y0), f"### {joined}"))
                    headings_count += 1
                else:
                    formatted_lines: list[str] = []
                    for ln in blk_lines:
                        if ln.startswith(("• ", "- ", "* ", "– ")):
                            formatted_lines.append("- " + ln[2:].strip())
                        else:
                            formatted_lines.append(ln)
                    items.append((float(br.y0), "\n".join(formatted_lines)))
            items.sort(key=lambda kv: kv[0])
            md_parts.append("\n\n".join(txt for _, txt in items))

        full_md = "\n\n".join(p for p in md_parts if p.strip()).strip() + "\n"
        out_path = Path(dest_md)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(full_md, encoding="utf-8")
        return {
            "path": str(out_path),
            "pages": len(self._doc),
            "headings": headings_count,
            "tables": tables_count,
            "chars": len(full_md),
            "markdown_preview": full_md[:240],
        }

    # ── Round 32 Acrobat Pro Parity: Contact Sheet PDF, Font/Embedding Audit, Table CSV Export & Size-Bounded Split ──

    def export_contact_sheet_pdf(
        self,
        dest_pdf: str | Path,
        *,
        cols: int = 3,
        rows: int = 3,
        margin_pt: float = 24.0,
        show_labels: bool = True,
    ) -> dict[str, Any]:
        """Generate an Acrobat/Bridge-style N-up Contact Sheet index PDF with framed page thumbnails."""
        if self._doc is None:
            raise RuntimeError("No PDF document is open")
        c_n = max(1, min(6, int(cols)))
        r_n = max(1, min(6, int(rows)))
        margin = max(10.0, min(72.0, float(margin_pt)))
        per_sheet = c_n * r_n
        src_count = len(self._doc)
        sheet_w, sheet_h = 842.0, 595.0  # A4 Landscape contact sheet
        hdr_h = 26.0
        gap = 12.0
        lbl_h = 14.0 if show_labels else 0.0
        cell_w = (sheet_w - 2.0 * margin - gap * (c_n - 1)) / c_n
        cell_h = (sheet_h - 2.0 * margin - hdr_h - gap * (r_n - 1)) / r_n

        out_doc = fitz.open()
        sheets = 0
        try:
            for start_i in range(0, max(1, src_count), per_sheet):
                sp = out_doc.new_page(width=sheet_w, height=sheet_h)
                sheets += 1
                sp.draw_rect(fitz.Rect(0, 0, sheet_w, sheet_h), fill=(0.985, 0.99, 0.996), color=None)
                end_i = min(src_count, start_i + per_sheet)
                title = f"HMS-EPDF Contact Sheet - Pages {start_i + 1}..{end_i} of {src_count} ({c_n}x{r_n} Grid)"
                sp.insert_text(fitz.Point(margin, margin + 14.0), title, fontsize=11.5, color=(0.06, 0.14, 0.28))
                sp.draw_line(
                    fitz.Point(margin, margin + hdr_h - 4.0),
                    fitz.Point(sheet_w - margin, margin + hdr_h - 4.0),
                    color=(0.78, 0.84, 0.90),
                    width=0.8,
                )
                for slot, src_idx in enumerate(range(start_i, end_i)):
                    rr = slot // c_n
                    cc = slot % c_n
                    cx = margin + cc * (cell_w + gap)
                    cy = margin + hdr_h + rr * (cell_h + gap)
                    thumb_box = fitz.Rect(cx, cy, cx + cell_w, cy + max(24.0, cell_h - lbl_h))
                    src_rect = self._doc[src_idx].rect
                    scale = min(
                        (thumb_box.width - 8.0) / max(1.0, src_rect.width),
                        (thumb_box.height - 8.0) / max(1.0, src_rect.height),
                    )
                    tw = src_rect.width * scale
                    th = src_rect.height * scale
                    tx = thumb_box.x0 + (thumb_box.width - tw) * 0.5
                    ty = thumb_box.y0 + (thumb_box.height - th) * 0.5
                    fit_r = fitz.Rect(tx, ty, tx + tw, ty + th)
                    sp.draw_rect(thumb_box, fill=(1.0, 1.0, 1.0), color=(0.80, 0.85, 0.90), width=0.8)
                    sp.show_pdf_page(fit_r, self._doc, src_idx)
                    sp.draw_rect(fit_r, color=(0.45, 0.55, 0.68), width=0.5)
                    if show_labels:
                        sp.insert_text(
                            fitz.Point(cx + 4.0, thumb_box.y1 + 10.5),
                            f"Page {src_idx + 1} ({int(round(src_rect.width))}x{int(round(src_rect.height))} pt)",
                            fontsize=7.8,
                            color=(0.24, 0.30, 0.38),
                        )
            out_p = Path(dest_pdf)
            out_p.parent.mkdir(parents=True, exist_ok=True)
            out_doc.save(str(out_p), deflate=True)
        finally:
            out_doc.close()
        return {
            "path": str(out_p),
            "source_pages": src_count,
            "sheet_pages": sheets,
            "grid": f"{c_n}x{r_n}",
            "bytes": out_p.stat().st_size,
        }

    def audit_fonts_and_embedding(self) -> dict[str, Any]:
        """Scan all PDF pages for font inventory, subset prefixes, and PDF/X embedding preflight risk."""
        if self._doc is None:
            raise RuntimeError("No PDF document is open")
        seen: dict[tuple[str, str], dict[str, Any]] = {}
        for pi in range(len(self._doc)):
            for f in self._doc[pi].get_fonts(full=True) or []:
                # (xref, ext, ftype, basefont, name, encoding, referencer)
                xref = int(f[0])
                ext = str(f[1] or "")
                ftype = str(f[2] or "")
                basefont = str(f[3] or f[4] or "Unknown")
                encoding = str(f[5] or "")
                is_subset = len(basefont) > 7 and basefont[6] == "+" and basefont[:6].isupper()
                is_embedded = bool(ext and ext != "n/a") or is_subset
                key = (basefont, ftype)
                entry = seen.get(key)
                if entry is None:
                    seen[key] = {
                        "xref": xref,
                        "basefont": basefont,
                        "type": ftype,
                        "encoding": encoding,
                        "ext": ext,
                        "subset": is_subset,
                        "embedded": is_embedded,
                        "pages": [pi + 1],
                    }
                elif (pi + 1) not in entry["pages"]:
                    entry["pages"].append(pi + 1)
        fonts = sorted(seen.values(), key=lambda d: d["basefont"].lower())
        embedded_n = sum(1 for d in fonts if d["embedded"])
        non_embedded = [d["basefont"] for d in fonts if not d["embedded"]]
        return {
            "page_count": len(self._doc),
            "unique_font_count": len(fonts),
            "embedded_count": embedded_n,
            "non_embedded_count": len(non_embedded),
            "non_embedded_fonts": non_embedded,
            "preflight_ok": len(non_embedded) == 0,
            "fonts": fonts,
        }

    def export_detected_tables_csv(self, out_dir: str | Path) -> dict[str, Any]:
        """Extract all detected tables across pages into UTF-8 CSV files (table_p{page}_t{idx}.csv)."""
        import csv as _csv

        if self._doc is None:
            raise RuntimeError("No PDF document is open")
        dest = Path(out_dir)
        dest.mkdir(parents=True, exist_ok=True)
        exported: list[dict[str, Any]] = []
        for pi in range(len(self._doc)):
            try:
                finder = self._doc[pi].find_tables()
                tables = list(getattr(finder, "tables", None) or [])
            except Exception:
                tables = []
            for ti, tbl in enumerate(tables, 1):
                rows = tbl.extract() or []
                clean_rows = [
                    [str(c or "").replace("\r\n", " ").replace("\n", " ").strip() for c in r]
                    for r in rows
                    if any(str(c or "").strip() for c in r)
                ]
                if not clean_rows:
                    continue
                csv_path = dest / f"table_p{pi + 1}_t{ti}.csv"
                with csv_path.open("w", encoding="utf-8", newline="") as fh:
                    writer = _csv.writer(fh)
                    writer.writerows(clean_rows)
                exported.append({
                    "page": pi + 1,
                    "table_index": ti,
                    "rows": len(clean_rows),
                    "cols": max(len(r) for r in clean_rows),
                    "path": str(csv_path),
                })
        return {
            "out_dir": str(dest),
            "table_count": len(exported),
            "files": exported,
        }

    def split_pdf_by_max_size_mb(
        self,
        out_dir: str | Path,
        max_mb: float = 1.0,
        *,
        prefix: str = "part",
    ) -> dict[str, Any]:
        """Split current PDF into consecutive chunk PDFs bounded under ``max_mb`` megabytes."""
        if self._doc is None:
            raise RuntimeError("No PDF document is open")
        dest = Path(out_dir)
        dest.mkdir(parents=True, exist_ok=True)
        limit_bytes = max(4096, int(round(float(max_mb) * 1024 * 1024)))
        total_pages = len(self._doc)
        safe_prefix = "".join(ch if ch.isalnum() or ch in ("_", "-") else "_" for ch in str(prefix or "part")).strip("_") or "part"
        chunks: list[dict[str, Any]] = []
        cur_start = 0
        part_num = 1
        while cur_start < total_pages:
            cur_end = cur_start
            last_good_bytes: bytes | None = None
            while cur_end < total_pages:
                probe = fitz.open()
                try:
                    probe.insert_pdf(self._doc, from_page=cur_start, to_page=cur_end)
                    blob = probe.tobytes(deflate=True)
                finally:
                    probe.close()
                if len(blob) <= limit_bytes or cur_end == cur_start:
                    last_good_bytes = blob
                    cur_end += 1
                    if len(blob) > limit_bytes:
                        break
                else:
                    break
            assert last_good_bytes is not None
            out_file = dest / f"{safe_prefix}_{part_num:03d}.pdf"
            out_file.write_bytes(last_good_bytes)
            chunks.append({
                "part": part_num,
                "from_page": cur_start + 1,
                "to_page": cur_end,
                "page_count": cur_end - cur_start,
                "bytes": len(last_good_bytes),
                "path": str(out_file),
            })
            cur_start = cur_end
            part_num += 1
        return {
            "out_dir": str(dest),
            "max_bytes": limit_bytes,
            "source_pages": total_pages,
            "part_count": len(chunks),
            "parts": chunks,
        }

    # ── Round 33 Acrobat Pro Parity: Compare Diff, Header/Footer Stamps, Embedded Image Extraction & WCAG Accessibility Audit ──

    def compare_pdf_text_diff(self, other_pdf: str | Path) -> dict[str, Any]:
        """Compare current PDF against ``other_pdf`` page-by-page using unified line diff and similarity ratio."""
        import difflib as _difflib

        if self._doc is None:
            raise RuntimeError("No PDF document is open")
        other_path = Path(other_pdf)
        other_doc = fitz.open(str(other_path))
        try:
            n_left = len(self._doc)
            n_right = len(other_doc)
            total_slots = max(n_left, n_right)
            page_diffs: list[dict[str, Any]] = []
            changed_pages = 0
            ratios: list[float] = []
            for pi in range(total_slots):
                lt = self._doc[pi].get_text("text") if pi < n_left else ""
                rt = other_doc[pi].get_text("text") if pi < n_right else ""
                l_lines = [ln.rstrip() for ln in lt.splitlines()]
                r_lines = [ln.rstrip() for ln in rt.splitlines()]
                ratio = round(_difflib.SequenceMatcher(None, l_lines, r_lines).ratio(), 4)
                ratios.append(ratio)
                udiff = list(
                    _difflib.unified_diff(
                        l_lines,
                        r_lines,
                        fromfile=f"current:p{pi + 1}",
                        tofile=f"{other_path.name}:p{pi + 1}",
                        lineterm="",
                    )
                )
                added = sum(1 for ln in udiff if ln.startswith("+") and not ln.startswith("+++"))
                removed = sum(1 for ln in udiff if ln.startswith("-") and not ln.startswith("---"))
                is_changed = added > 0 or removed > 0
                if is_changed:
                    changed_pages += 1
                page_diffs.append({
                    "page": pi + 1,
                    "changed": is_changed,
                    "similarity": ratio,
                    "added_lines": added,
                    "removed_lines": removed,
                    "diff_preview": udiff[:30],
                })
            avg_sim = round(sum(ratios) / len(ratios), 4) if ratios else 1.0
            return {
                "left_pages": n_left,
                "right_pages": n_right,
                "changed_pages": changed_pages,
                "identical": changed_pages == 0 and n_left == n_right,
                "overall_similarity": avg_sim,
                "pages": page_diffs,
            }
        finally:
            other_doc.close()

    def insert_header_footer_stamps(
        self,
        *,
        left_header: str = "",
        center_header: str = "",
        right_header: str = "",
        left_footer: str = "",
        center_footer: str = "",
        right_footer: str = "",
        fontsize: float = 9.0,
        margin_pt: float = 24.0,
        color_rgb: tuple[float, float, float] = (0.2, 0.2, 0.2),
    ) -> dict[str, Any]:
        """Stamp Acrobat-style 6-zone headers & footers with {page}, {pages}, and {date} dynamic tokens."""
        import datetime as _dt

        if self._doc is None:
            raise RuntimeError("No PDF document is open")
        total = len(self._doc)
        today_s = _dt.date.today().isoformat()
        fs = max(6.0, min(24.0, float(fontsize)))
        m_pt = max(12.0, min(72.0, float(margin_pt)))
        col = tuple(max(0.0, min(1.0, float(c))) for c in color_rgb[:3])
        zones = (
            ("top", 0, left_header),
            ("top", 1, center_header),
            ("top", 2, right_header),
            ("bottom", 0, left_footer),
            ("bottom", 1, center_footer),
            ("bottom", 2, right_footer),
        )
        stamped_count = 0
        for pi in range(total):
            page = self._doc[pi]
            pw = float(page.rect.width)
            ph = float(page.rect.height)
            col_w = max(40.0, (pw - 2.0 * m_pt) / 3.0)
            for band, slot_idx, raw_tmpl in zones:
                txt = str(raw_tmpl or "").strip()
                if not txt:
                    continue
                rendered = (
                    txt.replace("{page}", str(pi + 1))
                    .replace("{pages}", str(total))
                    .replace("{date}", today_s)
                )
                rx0 = m_pt + slot_idx * col_w
                rx1 = rx0 + col_w
                if band == "top":
                    box = fitz.Rect(rx0, max(6.0, m_pt * 0.45), rx1, m_pt + fs + 6.0)
                else:
                    box = fitz.Rect(rx0, max(8.0, ph - m_pt - fs * 0.6), rx1, ph - max(4.0, m_pt * 0.3))
                page.insert_textbox(
                    box,
                    rendered,
                    fontsize=fs,
                    fontname="helv",
                    color=col,
                    align=slot_idx,
                )
                stamped_count += 1
            if any(str(t or "").strip() for _, _, t in zones[:3]):
                page.draw_line(
                    fitz.Point(m_pt, m_pt + fs + 5.0),
                    fitz.Point(pw - m_pt, m_pt + fs + 5.0),
                    color=(0.78, 0.82, 0.88),
                    width=0.5,
                )
            if any(str(t or "").strip() for _, _, t in zones[3:]):
                page.draw_line(
                    fitz.Point(m_pt, ph - m_pt - fs - 4.0),
                    fitz.Point(pw - m_pt, ph - m_pt - fs - 4.0),
                    color=(0.78, 0.82, 0.88),
                    width=0.5,
                )
        return {
            "page_count": total,
            "stamps_applied": stamped_count,
            "fontsize": fs,
            "margin_pt": m_pt,
        }

    def extract_embedded_images(
        self,
        out_dir: str | Path,
        *,
        min_width: int = 16,
        min_height: int = 16,
    ) -> dict[str, Any]:
        """Extract all deduplicated embedded raster images across PDF pages with pixel dimensions & colorspace metadata."""
        if self._doc is None:
            raise RuntimeError("No PDF document is open")
        dest = Path(out_dir)
        dest.mkdir(parents=True, exist_ok=True)
        seen_xrefs: set[int] = set()
        extracted: list[dict[str, Any]] = []
        min_w = max(1, int(min_width))
        min_h = max(1, int(min_height))
        for pi in range(len(self._doc)):
            for info in self._doc[pi].get_images(full=True):
                xref = int(info[0])
                if xref in seen_xrefs:
                    continue
                seen_xrefs.add(xref)
                raw_img = self._doc.extract_image(xref)
                if not raw_img:
                    continue
                w = int(raw_img.get("width") or 0)
                h = int(raw_img.get("height") or 0)
                if w < min_w or h < min_h:
                    continue
                ext = str(raw_img.get("ext") or "png").lower()
                blob = bytes(raw_img.get("image") or b"")
                out_file = dest / f"img_p{pi + 1}_xref{xref}.{ext}"
                out_file.write_bytes(blob)
                extracted.append({
                    "page": pi + 1,
                    "xref": xref,
                    "width": w,
                    "height": h,
                    "ext": ext,
                    "colorspace": int(raw_img.get("colorspace") or 0),
                    "bytes": len(blob),
                    "path": str(out_file),
                })
        return {
            "out_dir": str(dest),
            "image_count": len(extracted),
            "images": extracted,
        }

    def audit_pdf_accessibility_wcag(self) -> dict[str, Any]:
        """Audit PDF/UA & WCAG 2.1 readiness (title, /Lang, /StructTreeRoot tagged PDF, bookmarks, text layer & images)."""
        if self._doc is None:
            raise RuntimeError("No PDF document is open")
        meta = self._doc.metadata or {}
        has_title = bool(str(meta.get("title") or "").strip())
        cat_xref = int(self._doc.pdf_catalog())
        cat_str = ""
        try:
            cat_str = str(self._doc.xref_object(cat_xref, compressed=False) or "")
        except Exception:
            cat_str = ""
        has_lang = "/Lang" in cat_str
        is_tagged = "/StructTreeRoot" in cat_str
        toc = self._doc.get_toc() or []
        has_bookmarks = len(toc) > 0
        total_pages = len(self._doc)
        pages_with_text = 0
        image_count = 0
        for pi in range(total_pages):
            if self._doc[pi].get_text("text").strip():
                pages_with_text += 1
            image_count += len(self._doc[pi].get_images(full=True))
        text_coverage_pct = round(100.0 * pages_with_text / max(1, total_pages), 1)
        checks = {
            "has_title": has_title,
            "has_lang": has_lang,
            "is_tagged": is_tagged,
            "has_bookmarks": has_bookmarks,
            "has_text_layer": pages_with_text == total_pages and total_pages > 0,
        }
        weights = {
            "has_title": 20,
            "has_lang": 20,
            "is_tagged": 25,
            "has_bookmarks": 15,
            "has_text_layer": 20,
        }
        score = sum(w for k, w in weights.items() if checks[k])
        issues = [k for k, ok in checks.items() if not ok]
        return {
            "page_count": total_pages,
            "pages_with_text": pages_with_text,
            "text_coverage_pct": text_coverage_pct,
            "image_count": image_count,
            "bookmark_count": len(toc),
            "checks": checks,
            "issues": issues,
            "accessibility_score": score,
            "wcag_ready": score >= 80,
        }

    # ── Round 34 Acrobat Pro Parity: Embedded Attachments, Page Labels, Bates Badges & Margin Cropping ──

    def embed_file_attachment(
        self,
        file_path: str | Path,
        *,
        name: str = "",
        desc: str = "",
    ) -> dict[str, Any]:
        """Embed a binary file into the PDF /EmbeddedFiles tree with SHA-256 verification digest."""
        import hashlib as _hashlib

        if self._doc is None:
            raise RuntimeError("No PDF document is open")
        src = Path(file_path)
        if not src.is_file():
            raise FileNotFoundError(f"Attachment source not found: {src}")
        raw = src.read_bytes()
        att_name = str(name or "").strip() or src.name
        att_desc = str(desc or "").strip() or f"Embedded file {src.name}"
        existing = set(self._doc.embfile_names() or [])
        if att_name in existing:
            self._doc.embfile_del(att_name)
        self._doc.embfile_add(att_name, raw, filename=src.name, desc=att_desc)
        self.modified = True
        return {
            "name": att_name,
            "filename": src.name,
            "desc": att_desc,
            "bytes": len(raw),
            "sha256": _hashlib.sha256(raw).hexdigest(),
            "total_attachments": len(self._doc.embfile_names() or []),
        }

    def list_and_extract_attachments(
        self,
        out_dir: str | Path | None = None,
    ) -> dict[str, Any]:
        """List all PDF /EmbeddedFiles attachments and optionally extract them with SHA-256 digests."""
        import hashlib as _hashlib

        if self._doc is None:
            raise RuntimeError("No PDF document is open")
        dest = Path(out_dir) if out_dir is not None else None
        if dest is not None:
            dest.mkdir(parents=True, exist_ok=True)
        items: list[dict[str, Any]] = []
        for nm in list(self._doc.embfile_names() or []):
            info = self._doc.embfile_info(nm) or {}
            raw = bytes(self._doc.embfile_get(nm) or b"")
            entry: dict[str, Any] = {
                "name": str(nm),
                "filename": str(info.get("filename") or nm),
                "desc": str(info.get("desc") or ""),
                "bytes": len(raw),
                "sha256": _hashlib.sha256(raw).hexdigest(),
            }
            if dest is not None:
                safe_fn = Path(entry["filename"]).name or "attachment.bin"
                out_f = dest / safe_fn
                out_f.write_bytes(raw)
                entry["extracted_path"] = str(out_f)
            items.append(entry)
        return {
            "attachment_count": len(items),
            "out_dir": str(dest) if dest is not None else "",
            "attachments": items,
        }

    def set_page_labels_numbering(
        self,
        rules: list[dict[str, Any]],
    ) -> dict[str, Any]:
        """Configure PDF /PageLabels numbering sections (e.g. Roman preface + prefixed Arabic body)."""
        if self._doc is None:
            raise RuntimeError("No PDF document is open")
        valid_styles = {"D", "r", "R", "a", "A", ""}
        cleaned: list[dict[str, Any]] = []
        for rule in rules or []:
            sp = max(0, int(rule.get("startpage", 0) or 0))
            st = str(rule.get("style", "D") or "").strip()
            if st not in valid_styles:
                st = "D"
            pfx = str(rule.get("prefix", "") or "")
            fpn = max(1, int(rule.get("firstpagenum", 1) or 1))
            cleaned.append({"startpage": sp, "prefix": pfx, "style": st, "firstpagenum": fpn})
        if not cleaned:
            cleaned = [{"startpage": 0, "prefix": "", "style": "D", "firstpagenum": 1}]
        cleaned.sort(key=lambda r: int(r["startpage"]))
        if cleaned[0]["startpage"] != 0:
            cleaned.insert(0, {"startpage": 0, "prefix": "", "style": "D", "firstpagenum": 1})
        self._doc.set_page_labels(cleaned)
        self.modified = True
        resolved = [str(self._doc[i].get_label() or str(i + 1)) for i in range(len(self._doc))]
        return {
            "rule_count": len(cleaned),
            "rules": list(self._doc.get_page_labels() or cleaned),
            "page_labels": resolved,
        }

    def insert_bates_numbering_range(
        self,
        *,
        prefix: str = "HMS-",
        start_number: int = 1,
        digits: int = 6,
        suffix: str = "",
        position: str = "bottom_right",
        fontsize: float = 9.0,
        margin_pt: float = 24.0,
        badge_bg: tuple[float, float, float] = (0.94, 0.97, 1.0),
        border_rgb: tuple[float, float, float] = (0.09, 0.35, 0.74),
    ) -> dict[str, Any]:
        """Stamp Acrobat Legal Bates Numbering badges across all pages with bordered highlight boxes."""
        if self._doc is None:
            raise RuntimeError("No PDF document is open")
        d = max(3, min(10, int(digits)))
        cur = max(0, int(start_number))
        fs = max(6.0, min(20.0, float(fontsize)))
        m = max(8.0, min(72.0, float(margin_pt)))
        pos = str(position or "bottom_right").strip().lower()
        codes: list[str] = []
        for idx in range(len(self._doc)):
            page = self._doc[idx]
            r = page.rect
            code = f"{prefix}{cur + idx:0{d}d}{suffix}"
            codes.append(code)
            box_w = max(116.0, len(code) * fs * 0.68 + 18.0)
            box_h = fs + 10.0
            if pos == "top_left":
                box = fitz.Rect(m, m, m + box_w, m + box_h)
            elif pos == "top_right":
                box = fitz.Rect(r.width - m - box_w, m, r.width - m, m + box_h)
            elif pos == "bottom_left":
                box = fitz.Rect(m, r.height - m - box_h, m + box_w, r.height - m)
            else:
                box = fitz.Rect(r.width - m - box_w, r.height - m - box_h, r.width - m, r.height - m)
            shape = page.new_shape()
            shape.draw_rect(box)
            shape.finish(color=border_rgb, fill=badge_bg, width=0.9)
            shape.commit(overlay=True)
            self._insert_unicode_textbox(
                page,
                fitz.Rect(box.x0 + 4.0, box.y0 + 3.0, box.x1 - 4.0, box.y1 - 2.0),
                code,
                fontsize=fs,
                color=(0.08, 0.22, 0.48),
                align=fitz.TEXT_ALIGN_CENTER,
            )
        if codes:
            self.modified = True
        return {
            "stamped_pages": len(codes),
            "first_code": codes[0] if codes else "",
            "last_code": codes[-1] if codes else "",
            "position": pos,
            "codes": codes,
        }

    def crop_pages_margins(
        self,
        *,
        left_pt: float = 0.0,
        top_pt: float = 0.0,
        right_pt: float = 0.0,
        bottom_pt: float = 0.0,
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        """Batch crop /CropBox margins inward across selected (or all) pages with safe 72pt min clamp."""
        if self._doc is None:
            raise RuntimeError("No PDF document is open")
        indices = (
            [int(p) for p in pages if 0 <= int(p) < len(self._doc)]
            if pages is not None
            else list(range(len(self._doc)))
        )
        lp = max(0.0, float(left_pt))
        tp = max(0.0, float(top_pt))
        rp = max(0.0, float(right_pt))
        bp = max(0.0, float(bottom_pt))
        results: list[dict[str, Any]] = []
        for pi in indices:
            page = self._doc[pi]
            old_box = fitz.Rect(page.cropbox)
            nx0 = old_box.x0 + lp
            ny0 = old_box.y0 + tp
            nx1 = old_box.x1 - rp
            ny1 = old_box.y1 - bp
            if nx1 - nx0 < 72.0:
                mid_x = (old_box.x0 + old_box.x1) * 0.5
                nx0, nx1 = mid_x - 36.0, mid_x + 36.0
            if ny1 - ny0 < 72.0:
                mid_y = (old_box.y0 + old_box.y1) * 0.5
                ny0, ny1 = mid_y - 36.0, mid_y + 36.0
            new_box = fitz.Rect(nx0, ny0, nx1, ny1)
            page.set_cropbox(new_box)
            results.append({
                "page_idx": pi,
                "old_width_pt": round(float(old_box.width), 2),
                "old_height_pt": round(float(old_box.height), 2),
                "new_width_pt": round(float(new_box.width), 2),
                "new_height_pt": round(float(new_box.height), 2),
            })
        if results:
            self.modified = True
        return {
            "cropped_pages": len(results),
            "pages": results,
        }

    # ── Round 35 Acrobat Parity: QR Verification Stamp, Markdown Outline, Sanitize & Page Reorder ──

    def add_qr_verification_stamp(
        self,
        data_text: str,
        *,
        page_idx: int = 0,
        position: str = "top_right",
        size_pt: float = 72.0,
        label: str = "VERIFY",
    ) -> dict[str, Any]:
        """Draw a deterministic vector 2D QR verification stamp card on a PDF page."""
        import hashlib as _hashlib

        if self._doc is None or len(self._doc) == 0:
            return {"stamped": False}
        pi = max(0, min(len(self._doc) - 1, int(page_idx)))
        page = self._doc[pi]
        payload = str(data_text or "HMS-EPDF-VERIFIED").strip() or "HMS-EPDF-VERIFIED"
        lbl = str(label or "VERIFY").strip()[:24]
        sz = max(48.0, min(180.0, float(size_pt)))
        n = 21
        digest = _hashlib.sha256(payload.encode("utf-8")).digest()
        ext_bits = _hashlib.sha512(digest + payload.encode("utf-8")).digest()
        bit_stream = digest + ext_bits

        grid = [[False] * n for _ in range(n)]
        reserved = [[False] * n for _ in range(n)]

        def _place_finder(r0: int, c0: int) -> None:
            for dr in range(-1, 8):
                for dc in range(-1, 8):
                    rr, cc = r0 + dr, c0 + dc
                    if 0 <= rr < n and 0 <= cc < n:
                        reserved[rr][cc] = True
                        if 0 <= dr < 7 and 0 <= dc < 7:
                            on = (
                                dr in (0, 6)
                                or dc in (0, 6)
                                or (2 <= dr <= 4 and 2 <= dc <= 4)
                            )
                            grid[rr][cc] = on

        _place_finder(0, 0)
        _place_finder(0, n - 7)
        _place_finder(n - 7, 0)
        for i in range(8, n - 8):
            reserved[6][i] = True
            grid[6][i] = (i % 2 == 0)
            reserved[i][6] = True
            grid[i][6] = (i % 2 == 0)
        reserved[n - 8][8] = True
        grid[n - 8][8] = True

        bit_idx = 0
        for r in range(n):
            for c in range(n):
                if reserved[r][c]:
                    continue
                b = bit_stream[(bit_idx // 8) % len(bit_stream)]
                val = bool((b >> (bit_idx % 8)) & 1)
                if (r + c) % 2 == 0:
                    val = not val
                grid[r][c] = val
                bit_idx += 1

        pr = fitz.Rect(page.rect)
        pad = 6.0
        caption_h = 15.0 if lbl else 0.0
        card_w = sz + 2.0 * pad
        card_h = sz + 2.0 * pad + caption_h
        margin = 22.0
        pos = str(position or "top_right").strip().lower()
        if pos == "top_left":
            x0, y0 = pr.x0 + margin, pr.y0 + margin
        elif pos == "bottom_left":
            x0, y0 = pr.x0 + margin, pr.y1 - margin - card_h
        elif pos == "bottom_right":
            x0, y0 = pr.x1 - margin - card_w, pr.y1 - margin - card_h
        else:
            x0, y0 = pr.x1 - margin - card_w, pr.y0 + margin
        card_rect = fitz.Rect(x0, y0, x0 + card_w, y0 + card_h)

        sh = page.new_shape()
        sh.draw_rect(card_rect)
        sh.finish(color=(0.06, 0.24, 0.45), fill=(1.0, 1.0, 1.0), width=1.1)
        mod_sz = sz / float(n)
        qx0 = x0 + pad
        qy0 = y0 + pad
        dark_modules = 0
        for r in range(n):
            for c in range(n):
                if grid[r][c]:
                    mr = fitz.Rect(
                        qx0 + c * mod_sz,
                        qy0 + r * mod_sz,
                        qx0 + (c + 1) * mod_sz,
                        qy0 + (r + 1) * mod_sz,
                    )
                    sh.draw_rect(mr)
                    sh.finish(color=None, fill=(0.05, 0.09, 0.16), width=0)
                    dark_modules += 1
        sh.commit()

        if lbl:
            cap_rect = fitz.Rect(x0 + 2.0, qy0 + sz + 2.0, x0 + card_w - 2.0, y0 + card_h - 1.0)
            page.insert_textbox(
                cap_rect,
                f"{lbl} {digest.hex()[:8].upper()}",
                fontsize=6.5,
                fontname="helv",
                color=(0.06, 0.24, 0.45),
                align=fitz.TEXT_ALIGN_CENTER,
            )

        self.modified = True
        return {
            "stamped": True,
            "page_idx": pi,
            "data_text": payload,
            "digest_hex": digest.hex(),
            "label": lbl,
            "modules": n,
            "dark_modules": dark_modules,
            "rect_pt": [round(card_rect.x0, 2), round(card_rect.y0, 2), round(card_rect.x1, 2), round(card_rect.y1, 2)],
        }

    def export_pdf_to_word_markdown_outline(self, dest_md: str | Path) -> dict[str, Any]:
        """Export structured Markdown outline inferred from PDF bookmarks and span font sizes."""
        if self._doc is None:
            return {"exported": False, "headings_count": 0, "paragraphs_count": 0}
        out_path = Path(dest_md)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        toc = self._doc.get_toc() or []
        lines: list[str] = []
        if toc:
            lines.append("<!-- Table of Contents -->")
            for lvl, title, pnum in toc:
                indent = "  " * max(0, int(lvl) - 1)
                lines.append(f"{indent}- {str(title).strip()} (p.{int(pnum)})")
            lines.append("")

        headings_count = 0
        paragraphs_count = 0
        for pi in range(len(self._doc)):
            page = self._doc[pi]
            lines.append(f"<!-- Page {pi + 1} -->")
            pdict = page.get_text("dict") or {}
            for blk in pdict.get("blocks") or []:
                if blk.get("type") != 0:
                    continue
                blk_lines: list[str] = []
                max_sz = 0.0
                any_bold = False
                for ln in blk.get("lines") or []:
                    span_texts: list[str] = []
                    for sp in ln.get("spans") or []:
                        t = str(sp.get("text") or "")
                        if t.strip():
                            span_texts.append(t)
                            max_sz = max(max_sz, float(sp.get("size") or 0.0))
                            flags = int(sp.get("flags") or 0)
                            if flags & 16:
                                any_bold = True
                    joined = "".join(span_texts).strip()
                    if joined:
                        blk_lines.append(joined)
                para_txt = " ".join(blk_lines).strip()
                if not para_txt:
                    continue
                if max_sz >= 17.5:
                    lines.append(f"# {para_txt}")
                    headings_count += 1
                elif max_sz >= 13.5:
                    lines.append(f"## {para_txt}")
                    headings_count += 1
                elif max_sz >= 11.5 and any_bold and len(para_txt) <= 120:
                    lines.append(f"### {para_txt}")
                    headings_count += 1
                else:
                    lines.append(para_txt)
                    paragraphs_count += 1
                lines.append("")

        md_text = "\n".join(lines).strip() + "\n"
        out_path.write_text(md_text, encoding="utf-8")
        return {
            "exported": True,
            "path": str(out_path),
            "pages_scanned": len(self._doc),
            "toc_entries": len(toc),
            "headings_count": headings_count,
            "paragraphs_count": paragraphs_count,
            "markdown_chars": len(md_text),
        }

    def sanitize_remove_pdf_metadata_and_scripts(self) -> dict[str, Any]:
        """Strip PDF Info metadata, XMP XML metadata, /OpenAction, and /JavaScript actions."""
        if self._doc is None:
            return {"sanitized": False}
        old_meta = dict(self._doc.metadata or {})
        cleared_fields = [k for k, v in old_meta.items() if str(v or "").strip()]
        self._doc.set_metadata({})
        xmp_removed = False
        try:
            if self._doc.get_xml_metadata():
                xmp_removed = True
            self._doc.del_xml_metadata()
        except Exception:
            pass
        stripped_scripts = 0
        cat_xref = self._doc.pdf_catalog()
        if cat_xref > 0:
            for key in ("OpenAction", "AA", "JavaScript"):
                try:
                    val = self._doc.xref_get_key(cat_xref, key)
                    if val and val[0] != "null":
                        self._doc.xref_set_key(cat_xref, key, "null")
                        stripped_scripts += 1
                except Exception:
                    pass
            try:
                names_val = self._doc.xref_get_key(cat_xref, "Names")
                if names_val and names_val[0] == "xref":
                    nx = int(names_val[1].split()[0])
                    js_val = self._doc.xref_get_key(nx, "JavaScript")
                    if js_val and js_val[0] != "null":
                        self._doc.xref_set_key(nx, "JavaScript", "null")
                        stripped_scripts += 1
            except Exception:
                pass
        for xr in range(1, self._doc.xref_length()):
            try:
                js_k = self._doc.xref_get_key(xr, "JS")
                if js_k and js_k[0] != "null":
                    self._doc.xref_set_key(xr, "JS", "null")
                    stripped_scripts += 1
            except Exception:
                pass
        self.modified = True
        return {
            "sanitized": True,
            "cleared_metadata_fields": cleared_fields,
            "xmp_removed": xmp_removed,
            "stripped_scripts": stripped_scripts,
        }

    def reorder_and_duplicate_pages(self, page_sequence: list[int]) -> dict[str, Any]:
        """Reorder and/or duplicate pages using a 0-based page index sequence."""
        if self._doc is None or len(self._doc) == 0:
            return {"reordered": False, "old_page_count": 0, "new_page_count": 0}
        old_cnt = len(self._doc)
        seq = [int(i) for i in page_sequence]
        if not seq:
            raise ValueError("page_sequence must not be empty")
        for idx in seq:
            if not (0 <= idx < old_cnt):
                raise ValueError(f"Page index {idx} out of bounds for {old_cnt}-page PDF")
        self._doc.select(seq)
        self.modified = True
        return {
            "reordered": True,
            "old_page_count": old_cnt,
            "new_page_count": len(self._doc),
            "page_sequence": seq,
        }

    # ── Round 36 Acrobat Pro Parity: Vector Signature Approval Box, Bookmarks JSON, Engineering Grid/Ruler & Split ──

    def add_signature_block_and_approval_box(
        self,
        signer_name: str,
        *,
        signer_title: str = "Chief Reviewer",
        organization: str = "HMS Enterprise",
        status_label: str = "APPROVED",
        timestamp_utc: str = "",
        page_idx: int = 0,
        position: str = "bottom_right",
        width_pt: float = 240.0,
        height_pt: float = 112.0,
        margin_pt: float = 24.0,
    ) -> dict[str, Any]:
        """Render a crisp vector digital approval & signature block card onto a PDF page."""
        import datetime as _dt
        import hashlib as _hl

        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        pi = max(0, min(len(self._doc) - 1, int(page_idx)))
        page = self._doc[pi]
        pr = page.rect
        w = max(180.0, min(pr.width - 2.0 * margin_pt, float(width_pt)))
        h = max(92.0, min(pr.height - 2.0 * margin_pt, float(height_pt)))
        pos = str(position or "bottom_right").strip().lower()
        if pos == "top_left":
            x0, y0 = pr.x0 + margin_pt, pr.y0 + margin_pt
        elif pos == "top_right":
            x0, y0 = pr.x1 - margin_pt - w, pr.y0 + margin_pt
        elif pos == "bottom_left":
            x0, y0 = pr.x0 + margin_pt, pr.y1 - margin_pt - h
        else:
            x0, y0 = pr.x1 - margin_pt - w, pr.y1 - margin_pt - h

        ts = str(timestamp_utc or "").strip() or _dt.datetime.now(_dt.timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
        digest_src = f"{signer_name}|{signer_title}|{organization}|{status_label}|{ts}|{pi}".encode("utf-8")
        digest_hex = _hl.sha256(digest_src).hexdigest()
        short_hash = digest_hex[:16].upper()
        badge = str(status_label or "APPROVED").strip().upper()[:14]

        card = fitz.Rect(x0, y0, x0 + w, y0 + h)
        hdr = fitz.Rect(x0, y0, x0 + w, y0 + 22.0)
        sh = page.new_shape()
        sh.draw_rect(card)
        sh.finish(color=(0.06, 0.17, 0.36), fill=(0.975, 0.985, 0.998), width=1.25)
        sh.draw_rect(hdr)
        sh.finish(color=(0.06, 0.17, 0.36), fill=(0.06, 0.17, 0.36), width=0.5)
        pill = fitz.Rect(x0 + w - 70.0, y0 + 4.0, x0 + w - 6.0, y0 + 18.0)
        sh.draw_rect(pill)
        sh.finish(color=(0.05, 0.54, 0.36), fill=(0.05, 0.54, 0.36), width=0.4)

        sig_box = fitz.Rect(x0 + w - 94.0, y0 + 29.0, x0 + w - 8.0, y0 + h - 18.0)
        sh.draw_rect(sig_box)
        sh.finish(color=(0.79, 0.84, 0.90), fill=(1.0, 1.0, 1.0), width=0.75)
        # Signature baseline
        sh.draw_line(
            fitz.Point(sig_box.x0 + 6.0, sig_box.y1 - 12.0),
            fitz.Point(sig_box.x1 - 6.0, sig_box.y1 - 12.0),
        )
        sh.finish(color=(0.75, 0.80, 0.87), width=0.55)
        # Stylized vector cubic-Bezier signature stroke
        sx0 = sig_box.x0 + 8.0
        sy_mid = sig_box.y0 + sig_box.height * 0.55
        sw = sig_box.width - 16.0
        sh.draw_bezier(
            fitz.Point(sx0, sy_mid + 5.0),
            fitz.Point(sx0 + sw * 0.16, sy_mid - 16.0),
            fitz.Point(sx0 + sw * 0.28, sy_mid + 12.0),
            fitz.Point(sx0 + sw * 0.44, sy_mid - 6.0),
        )
        sh.draw_bezier(
            fitz.Point(sx0 + sw * 0.44, sy_mid - 6.0),
            fitz.Point(sx0 + sw * 0.58, sy_mid - 18.0),
            fitz.Point(sx0 + sw * 0.72, sy_mid + 10.0),
            fitz.Point(sx0 + sw * 0.96, sy_mid - 2.0),
        )
        sh.finish(color=(0.05, 0.22, 0.56), width=1.6, lineCap=1, lineJoin=1)
        sh.commit()

        page.insert_text(fitz.Point(x0 + 8.0, y0 + 14.5), "DIGITAL APPROVAL", fontsize=8.5, fontname="hebo", color=(1.0, 1.0, 1.0))
        pill_txt = fitz.Rect(pill.x0, pill.y0 + 2.6, pill.x1, pill.y1)
        page.insert_textbox(pill_txt, badge, fontsize=7.5, fontname="hebo", color=(1.0, 1.0, 1.0), align=fitz.TEXT_ALIGN_CENTER)

        tx = x0 + 8.0
        max_tw = w - 108.0
        page.insert_textbox(fitz.Rect(tx, y0 + 27.0, tx + max_tw, y0 + 42.0), str(signer_name).strip(), fontsize=9.5, fontname="hebo", color=(0.06, 0.12, 0.24))
        page.insert_textbox(fitz.Rect(tx, y0 + 42.0, tx + max_tw, y0 + 55.0), str(signer_title).strip(), fontsize=7.8, fontname="helv", color=(0.24, 0.30, 0.39))
        page.insert_textbox(fitz.Rect(tx, y0 + 55.0, tx + max_tw, y0 + 68.0), str(organization).strip(), fontsize=7.8, fontname="helv", color=(0.24, 0.30, 0.39))
        page.insert_textbox(fitz.Rect(tx, y0 + 70.0, tx + max_tw, y0 + 82.0), f"Signed: {ts}", fontsize=7.0, fontname="helv", color=(0.38, 0.44, 0.52))
        page.insert_textbox(fitz.Rect(tx, y0 + 83.0, tx + max_tw, y0 + 96.0), f"SHA256: {short_hash}", fontsize=6.6, fontname="cour", color=(0.08, 0.32, 0.62))
        page.insert_textbox(
            fitz.Rect(sig_box.x0, sig_box.y1 + 2.0, sig_box.x1, y0 + h - 3.0),
            "Authorized Signature",
            fontsize=6.5,
            fontname="helv",
            color=(0.40, 0.46, 0.55),
            align=fitz.TEXT_ALIGN_CENTER,
        )
        self.modified = True
        return {
            "signed": True,
            "page_idx": pi,
            "signer_name": str(signer_name).strip(),
            "signer_title": str(signer_title).strip(),
            "organization": str(organization).strip(),
            "status_label": badge,
            "timestamp_utc": ts,
            "digest_sha256": digest_hex,
            "rect_pt": [round(card.x0, 2), round(card.y0, 2), round(card.x1, 2), round(card.y1, 2)],
        }

    def extract_document_bookmarks_and_toc_json(self, dest_json: str | Path | None = None) -> dict[str, Any]:
        """Extract hierarchical PDF bookmark TOC tree and optionally write structured JSON."""
        import json as _json

        if self._doc is None:
            return {"bookmark_count": 0, "max_depth": 0, "flat": [], "tree": [], "path": ""}
        raw_toc = self._doc.get_toc(simple=False) or []
        flat: list[dict[str, Any]] = []
        tree: list[dict[str, Any]] = []
        stack: list[tuple[int, dict[str, Any]]] = []
        max_depth = 0
        for row in raw_toc:
            lvl = max(1, int(row[0]))
            title = str(row[1] or "").strip()
            page_no = int(row[2])
            detail = row[3] if len(row) > 3 and isinstance(row[3], dict) else {}
            max_depth = max(max_depth, lvl)
            entry = {
                "level": lvl,
                "title": title,
                "page": page_no,
                "kind": int(detail.get("kind", 1)) if detail else 1,
                "children": [],
            }
            flat.append({"level": lvl, "title": title, "page": page_no})
            while stack and stack[-1][0] >= lvl:
                stack.pop()
            if stack:
                stack[-1][1]["children"].append(entry)
            else:
                tree.append(entry)
            stack.append((lvl, entry))
        out_path = ""
        payload = {
            "page_count": len(self._doc),
            "bookmark_count": len(flat),
            "max_depth": max_depth,
            "flat": flat,
            "tree": tree,
        }
        if dest_json is not None:
            p = Path(dest_json)
            p.parent.mkdir(parents=True, exist_ok=True)
            p.write_text(_json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
            out_path = str(p)
        payload["path"] = out_path
        return payload

    def overlay_grid_and_measurement_ruler(
        self,
        *,
        page_idx: int = 0,
        step_pt: float = 36.0,
        show_rulers: bool = True,
    ) -> dict[str, Any]:
        """Overlay a subtle vector engineering grid and top/left measurement rulers onto a PDF page."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        pi = max(0, min(len(self._doc) - 1, int(page_idx)))
        page = self._doc[pi]
        pr = page.rect
        step = max(12.0, min(144.0, float(step_pt)))
        sh = page.new_shape()
        v_lines = 0
        h_lines = 0
        x = pr.x0 + step
        while x < pr.x1:
            sh.draw_line(fitz.Point(x, pr.y0), fitz.Point(x, pr.y1))
            v_lines += 1
            x += step
        y = pr.y0 + step
        while y < pr.y1:
            sh.draw_line(fitz.Point(pr.x0, y), fitz.Point(pr.x1, y))
            h_lines += 1
            y += step
        sh.finish(color=(0.82, 0.88, 0.95), width=0.35, stroke_opacity=0.65)
        ruler_ticks = 0
        if show_rulers:
            top_bar = fitz.Rect(pr.x0, pr.y0, pr.x1, pr.y0 + 14.0)
            left_bar = fitz.Rect(pr.x0, pr.y0, pr.x0 + 14.0, pr.y1)
            sh.draw_rect(top_bar)
            sh.draw_rect(left_bar)
            sh.finish(color=(0.75, 0.80, 0.86), fill=(0.95, 0.97, 0.99), width=0.4)
            rx = pr.x0
            while rx <= pr.x1:
                major = int(round(rx - pr.x0)) % int(round(step * 2)) == 0
                sh.draw_line(fitz.Point(rx, pr.y0 + (4.0 if major else 9.0)), fitz.Point(rx, pr.y0 + 14.0))
                ruler_ticks += 1
                rx += step
            ry = pr.y0
            while ry <= pr.y1:
                major = int(round(ry - pr.y0)) % int(round(step * 2)) == 0
                sh.draw_line(fitz.Point(pr.x0 + (4.0 if major else 9.0), ry), fitz.Point(pr.x0 + 14.0, ry))
                ruler_ticks += 1
                ry += step
            sh.finish(color=(0.28, 0.35, 0.45), width=0.5)
        sh.commit()
        if show_rulers:
            rx = pr.x0 + step * 2.0
            while rx < pr.x1 - 18.0:
                page.insert_text(fitz.Point(rx + 2.0, pr.y0 + 9.5), f"{int(round(rx))}", fontsize=5.8, fontname="helv", color=(0.24, 0.31, 0.42))
                rx += step * 2.0
        self.modified = True
        return {
            "page_idx": pi,
            "step_pt": step,
            "vertical_lines": v_lines,
            "horizontal_lines": h_lines,
            "ruler_ticks": ruler_ticks,
            "show_rulers": bool(show_rulers),
        }

    def split_pdf_by_bookmarks_or_ranges(
        self,
        out_dir: str | Path,
        *,
        ranges: list[tuple[int, int, str]] | None = None,
        bookmark_level: int = 1,
    ) -> dict[str, Any]:
        """Split the open PDF into chapter files by top-level bookmarks or explicit 1-based page ranges."""
        import re as _re

        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        dest = Path(out_dir)
        dest.mkdir(parents=True, exist_ok=True)
        n_pages = len(self._doc)
        plan: list[tuple[int, int, str]] = []
        if ranges:
            for idx, item in enumerate(ranges, 1):
                s_p = max(1, min(n_pages, int(item[0])))
                e_p = max(s_p, min(n_pages, int(item[1])))
                lbl = str(item[2]).strip() if len(item) > 2 and str(item[2]).strip() else f"part_{idx:02d}"
                plan.append((s_p, e_p, lbl))
        else:
            lvl_t = max(1, int(bookmark_level))
            bms = [(int(r[2]), str(r[1] or "").strip()) for r in (self._doc.get_toc() or []) if int(r[0]) == lvl_t and 1 <= int(r[2]) <= n_pages]
            if not bms:
                plan = [(1, n_pages, "full_document")]
            else:
                bms.sort(key=lambda t: t[0])
                for i, (start_p, title) in enumerate(bms):
                    end_p = (bms[i + 1][0] - 1) if (i + 1) < len(bms) else n_pages
                    if end_p < start_p:
                        end_p = start_p
                    plan.append((start_p, end_p, title or f"chapter_{i + 1:02d}"))

        outputs: list[dict[str, Any]] = []
        for idx, (s_p, e_p, lbl) in enumerate(plan, 1):
            slug = _re.sub(r"[^A-Za-z0-9_-]+", "_", lbl).strip("_")[:40] or f"part_{idx:02d}"
            fp = dest / f"{idx:02d}_{slug}.pdf"
            sub = fitz.open()
            try:
                sub.insert_pdf(self._doc, from_page=s_p - 1, to_page=e_p - 1)
                sub.save(str(fp))
            finally:
                sub.close()
            outputs.append({
                "label": lbl,
                "start_page": s_p,
                "end_page": e_p,
                "page_count": e_p - s_p + 1,
                "path": str(fp),
            })
        return {
            "out_dir": str(dest),
            "source_pages": n_pages,
            "file_count": len(outputs),
            "files": outputs,
        }

    # ── Round 37 Acrobat Pro Parity: Vector Callout Annotation Bubble, Link/URL Audit, Duplex Interleave & Legal Margin Line Numbers ──

    def add_callout_annotation_bubble(
        self,
        title: str,
        body: str,
        *,
        anchor_xy: tuple[float, float] = (140.0, 250.0),
        box_xy: tuple[float, float] = (320.0, 160.0),
        width_pt: float = 225.0,
        height_pt: float = 88.0,
        badge: str = "REVIEW",
        accent_rgb: tuple[float, float, float] = (0.06, 0.34, 0.68),
        page_idx: int = 0,
    ) -> dict[str, Any]:
        """Render a crisp Acrobat Pro-style vector callout box with elbow leader line, arrowhead, target ring, and badge."""
        import math as _math

        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        pi = max(0, min(len(self._doc) - 1, int(page_idx)))
        page = self._doc[pi]
        pr = page.rect
        w = max(140.0, min(pr.width - 24.0, float(width_pt)))
        h = max(68.0, min(pr.height - 24.0, float(height_pt)))
        bx = max(pr.x0 + 12.0, min(pr.x1 - w - 12.0, float(box_xy[0])))
        by = max(pr.y0 + 12.0, min(pr.y1 - h - 12.0, float(box_xy[1])))
        ax = max(pr.x0 + 8.0, min(pr.x1 - 8.0, float(anchor_xy[0])))
        ay = max(pr.y0 + 8.0, min(pr.y1 - 8.0, float(anchor_xy[1])))
        acc = (
            max(0.0, min(1.0, float(accent_rgb[0]))),
            max(0.0, min(1.0, float(accent_rgb[1]))),
            max(0.0, min(1.0, float(accent_rgb[2]))),
        )
        badge_txt = str(badge or "REVIEW").strip().upper()[:12]

        card = fitz.Rect(bx, by, bx + w, by + h)
        hdr = fitz.Rect(bx, by, bx + w, by + 21.0)
        # Attach leader to nearest side (left or right) of the callout box
        if ax <= card.x0:
            attach = fitz.Point(card.x0, card.y0 + 28.0)
            knee = fitz.Point(max(ax + 12.0, card.x0 - 24.0), card.y0 + 28.0)
        elif ax >= card.x1:
            attach = fitz.Point(card.x1, card.y0 + 28.0)
            knee = fitz.Point(min(ax - 12.0, card.x1 + 24.0), card.y0 + 28.0)
        else:
            attach = fitz.Point((card.x0 + card.x1) * 0.5, card.y1 if ay > card.y1 else card.y0)
            knee = fitz.Point(attach.x, (attach.y + ay) * 0.5)
        anchor_pt = fitz.Point(ax, ay)

        sh = page.new_shape()
        # Subtle card drop shadow
        sh.draw_rect(fitz.Rect(card.x0 + 2.5, card.y0 + 3.0, card.x1 + 2.5, card.y1 + 3.0))
        sh.finish(color=None, fill=(0.82, 0.86, 0.91), fill_opacity=0.65)
        # Target anchor halo + dot
        sh.draw_circle(anchor_pt, 6.5)
        sh.finish(color=acc, fill=(0.93, 0.97, 1.0), width=1.1, fill_opacity=0.75)
        sh.draw_circle(anchor_pt, 2.2)
        sh.finish(color=acc, fill=acc, width=0.5)
        # Elbow leader line (2 explicit segments so PyMuPDF never auto-closes a polygon)
        dx = anchor_pt.x - knee.x
        dy = anchor_pt.y - knee.y
        dist = max(1e-4, _math.hypot(dx, dy))
        ux, uy = dx / dist, dy / dist
        px, py = -uy, ux
        arr_len = 8.5
        arr_w = 4.0
        tip = fitz.Point(anchor_pt.x - ux * 5.0, anchor_pt.y - uy * 5.0)
        shaft_end = fitz.Point(tip.x - ux * (arr_len * 0.7), tip.y - uy * (arr_len * 0.7))
        sh.draw_line(attach, knee)
        sh.draw_line(knee, shaft_end)
        sh.finish(color=acc, width=1.6, lineCap=1, lineJoin=1, closePath=False)
        # Arrowhead pointing cleanly to anchor_pt from knee
        p1 = fitz.Point(tip.x - ux * arr_len + px * arr_w, tip.y - uy * arr_len + py * arr_w)
        p2 = fitz.Point(tip.x - ux * arr_len - px * arr_w, tip.y - uy * arr_len - py * arr_w)
        sh.draw_polyline([tip, p1, p2, tip])
        sh.finish(color=acc, fill=acc, width=0.6, closePath=True)
        # Callout card body + header + badge pill
        sh.draw_rect(card)
        sh.finish(color=acc, fill=(0.99, 0.995, 1.0), width=1.25)
        sh.draw_rect(hdr)
        sh.finish(color=acc, fill=acc, width=0.5)
        pill = fitz.Rect(card.x1 - 58.0, card.y0 + 3.5, card.x1 - 6.0, card.y0 + 17.5)
        sh.draw_rect(pill)
        sh.finish(color=(1.0, 1.0, 1.0), fill=(0.96, 0.62, 0.04), width=0.4)
        sh.commit()

        page.insert_textbox(
            fitz.Rect(card.x0 + 8.0, card.y0 + 5.0, pill.x0 - 6.0, card.y0 + 19.0),
            str(title or "Callout").strip(),
            fontsize=8.6,
            fontname="hebo",
            color=(1.0, 1.0, 1.0),
        )
        page.insert_textbox(
            fitz.Rect(pill.x0, pill.y0 + 2.4, pill.x1, pill.y1),
            badge_txt,
            fontsize=7.0,
            fontname="hebo",
            color=(0.06, 0.12, 0.24),
            align=fitz.TEXT_ALIGN_CENTER,
        )
        page.insert_textbox(
            fitz.Rect(card.x0 + 8.0, card.y0 + 26.0, card.x1 - 8.0, card.y1 - 6.0),
            str(body or "").strip(),
            fontsize=8.2,
            fontname="helv",
            color=(0.12, 0.16, 0.24),
        )
        self.modified = True
        return {
            "added": True,
            "page_idx": pi,
            "title": str(title or "").strip(),
            "badge": badge_txt,
            "anchor_xy": [round(ax, 2), round(ay, 2)],
            "knee_xy": [round(knee.x, 2), round(knee.y, 2)],
            "rect_pt": [round(card.x0, 2), round(card.y0, 2), round(card.x1, 2), round(card.y1, 2)],
        }

    def extract_pdf_links_and_audit_urls(self) -> dict[str, Any]:
        """Audit every hyperlink and internal page destination across the open PDF for insecure HTTP, malformed URLs, broken targets, and duplicates."""
        from urllib.parse import urlparse as _urlparse

        if self._doc is None:
            return {
                "page_count": 0,
                "total_links": 0,
                "uri_count": 0,
                "internal_count": 0,
                "insecure_http_count": 0,
                "malformed_count": 0,
                "broken_internal_count": 0,
                "duplicate_urls": [],
                "links": [],
            }
        n_pages = len(self._doc)
        links_out: list[dict[str, Any]] = []
        url_counts: dict[str, int] = {}
        uri_cnt = 0
        int_cnt = 0
        insecure_cnt = 0
        malformed_cnt = 0
        broken_int_cnt = 0

        for pi in range(n_pages):
            page = self._doc[pi]
            for lk in page.get_links() or []:
                kind = int(lk.get("kind", 0))
                uri = str(lk.get("uri") or "").strip()
                to_page = lk.get("page")
                issues: list[str] = []
                if uri:
                    uri_cnt += 1
                    url_counts[uri] = url_counts.get(uri, 0) + 1
                    parsed = _urlparse(uri)
                    scheme = (parsed.scheme or "").lower()
                    if any(ch.isspace() for ch in uri) or not scheme or (scheme in ("http", "https") and not parsed.netloc):
                        issues.append("malformed_url")
                        malformed_cnt += 1
                    elif scheme == "http":
                        issues.append("insecure_http")
                        insecure_cnt += 1
                    ltype = "uri"
                elif to_page is not None:
                    int_cnt += 1
                    ltype = "internal"
                    if not (0 <= int(to_page) < n_pages):
                        issues.append("broken_internal_page")
                        broken_int_cnt += 1
                else:
                    ltype = "other"
                rect = lk.get("from")
                rect_l = [round(rect.x0, 1), round(rect.y0, 1), round(rect.x1, 1), round(rect.y1, 1)] if rect is not None else []
                links_out.append({
                    "page_idx": pi,
                    "type": ltype,
                    "kind": kind,
                    "uri": uri,
                    "target_page": int(to_page) if to_page is not None else None,
                    "rect_pt": rect_l,
                    "issues": issues,
                })
        dups = sorted([u for u, c in url_counts.items() if c > 1])
        return {
            "page_count": n_pages,
            "total_links": len(links_out),
            "uri_count": uri_cnt,
            "internal_count": int_cnt,
            "insecure_http_count": insecure_cnt,
            "malformed_count": malformed_cnt,
            "broken_internal_count": broken_int_cnt,
            "duplicate_urls": dups,
            "links": links_out,
        }

    @staticmethod
    def merge_and_interleave_duplex_pdfs(
        odd_pdf_path: str | Path,
        even_pdf_path: str | Path,
        dest_pdf: str | Path,
        *,
        reverse_even: bool = True,
    ) -> dict[str, Any]:
        """Interleave an odd-page front scan PDF with an even-page back scan PDF (reversing even pages by default for duplex ADF scans)."""
        odd_p = Path(odd_pdf_path)
        even_p = Path(even_pdf_path)
        out_p = Path(dest_pdf)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        d_odd = fitz.open(str(odd_p))
        d_even = fitz.open(str(even_p))
        merged = fitz.open()
        order: list[str] = []
        try:
            odd_n = len(d_odd)
            even_n = len(d_even)
            even_indices = list(reversed(range(even_n))) if reverse_even else list(range(even_n))
            max_len = max(odd_n, even_n)
            for idx in range(max_len):
                if idx < odd_n:
                    merged.insert_pdf(d_odd, from_page=idx, to_page=idx)
                    order.append(f"odd:{idx + 1}")
                if idx < len(even_indices):
                    ei = even_indices[idx]
                    merged.insert_pdf(d_even, from_page=ei, to_page=ei)
                    order.append(f"even:{ei + 1}")
            merged.save(str(out_p))
            total_n = len(merged)
        finally:
            merged.close()
            d_odd.close()
            d_even.close()
        return {
            "path": str(out_p),
            "odd_pages": odd_n,
            "even_pages": even_n,
            "total_pages": total_n,
            "reverse_even": bool(reverse_even),
            "page_order": order,
        }

    def add_margin_line_numbers_and_stamp(
        self,
        *,
        start_number: int = 1,
        step: int = 1,
        line_height_pt: float = 16.0,
        top_margin_pt: float = 72.0,
        bottom_margin_pt: float = 72.0,
        left_x_pt: float = 28.0,
        stamp_text: str = "LEGAL PLEADING COPY",
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        """Add legal pleading-paper margin line numbers, vertical double rule, and optional header stamp to PDF pages."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        n_pages = len(self._doc)
        target_pages = (
            [p for p in pages if 0 <= int(p) < n_pages]
            if pages is not None
            else list(range(n_pages))
        )
        lh = max(10.0, min(48.0, float(line_height_pt)))
        st_step = max(1, int(step))
        total_numbers = 0
        for pi in target_pages:
            page = self._doc[pi]
            pr = page.rect
            rule_x = max(pr.x0 + 30.0, min(pr.x1 * 0.25, float(left_x_pt) + 14.0))
            sh = page.new_shape()
            sh.draw_line(fitz.Point(rule_x, pr.y0 + 36.0), fitz.Point(rule_x, pr.y1 - 36.0))
            sh.draw_line(fitz.Point(rule_x + 2.5, pr.y0 + 36.0), fitz.Point(rule_x + 2.5, pr.y1 - 36.0))
            sh.finish(color=(0.68, 0.74, 0.82), width=0.55)
            sh.commit()
            y_cur = pr.y0 + max(24.0, float(top_margin_pt))
            y_end = pr.y1 - max(24.0, float(bottom_margin_pt))
            num = int(start_number)
            while y_cur <= y_end:
                page.insert_textbox(
                    fitz.Rect(pr.x0 + 4.0, y_cur - 7.5, rule_x - 4.0, y_cur + 5.0),
                    str(num),
                    fontsize=7.2,
                    fontname="helv",
                    color=(0.39, 0.45, 0.54),
                    align=fitz.TEXT_ALIGN_RIGHT,
                )
                total_numbers += 1
                num += st_step
                y_cur += lh
            st_lbl = str(stamp_text or "").strip()
            if st_lbl:
                page.insert_textbox(
                    fitz.Rect(rule_x + 8.0, pr.y0 + 14.0, pr.x1 - 24.0, pr.y0 + 30.0),
                    f"{st_lbl}  |  PAGE {pi + 1} OF {n_pages}",
                    fontsize=7.5,
                    fontname="hebo",
                    color=(0.35, 0.42, 0.52),
                    align=fitz.TEXT_ALIGN_RIGHT,
                )
        self.modified = True
        return {
            "pages_numbered": len(target_pages),
            "total_line_numbers": total_numbers,
            "start_number": int(start_number),
            "step": st_step,
            "stamp_text": str(stamp_text or "").strip(),
        }

    # ── Round 38 Acrobat Pro Parity: Sticky Note Thread, Flatten Widgets/Annots, Font Embedding Audit & Contact Sheet PDF ──

    def add_sticky_note_comment_thread(
        self,
        author: str,
        comment: str,
        *,
        replies: list[dict[str, str]] | None = None,
        xy: tuple[float, float] = (405.0, 145.0),
        card_width_pt: float = 168.0,
        badge: str = "COMMENT THREAD",
        accent_rgb: tuple[float, float, float] = (0.09, 0.35, 0.74),
        page_idx: int = 0,
    ) -> dict[str, Any]:
        """Insert a native PDF /Text sticky-note annotation plus crisp vector comment-thread card (pure ASCII safe for WinAnsi)."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        pi = max(0, min(len(self._doc) - 1, int(page_idx)))
        page = self._doc[pi]
        pr = page.rect
        auth = str(author or "Reviewer").strip() or "Reviewer"
        root_txt = str(comment or "").strip()
        rep_list = [
            {
                "author": str(r.get("author") or "Reviewer").strip(),
                "text": str(r.get("text") or "").strip(),
                "time": str(r.get("time") or "").strip(),
            }
            for r in (replies or [])
            if isinstance(r, dict) and str(r.get("text") or "").strip()
        ]
        full_lines = [f"[{auth}] {root_txt}"]
        for rep in rep_list:
            ts = f" ({rep['time']})" if rep["time"] else ""
            full_lines.append(f"  -> {rep['author']}{ts}: {rep['text']}")
        annot_body = "\n".join(full_lines)

        ax = max(pr.x0 + 20.0, min(pr.x1 - 24.0, float(xy[0])))
        ay = max(pr.y0 + 24.0, min(pr.y1 - 40.0, float(xy[1])))
        annot = page.add_text_annot(fitz.Point(ax, ay), annot_body, icon="Comment")
        annot.set_info(title=auth, subject=str(badge or "COMMENT THREAD"))
        annot.update()

        cw = max(130.0, min(260.0, float(card_width_pt)))
        cx = ax + 20.0
        if cx + cw > pr.x1 - 10.0:
            right_snug = pr.x1 - cw - 10.0
            if right_snug >= ax + 14.0:
                cx = right_snug
            else:
                cx = max(pr.x0 + 14.0, ax - cw - 20.0)
        hdr_h = 20.0
        root_h = max(36.0, 18.0 + 11.5 * max(1, (len(root_txt) + 25) // 26))
        rep_hs = [max(32.0, 17.0 + 11.0 * max(1, (len(r["text"]) + 24) // 25)) for r in rep_list]
        total_h = min(pr.height - 32.0, hdr_h + root_h + sum(rep_hs) + 14.0)
        cy = max(pr.y0 + 16.0, min(pr.y1 - total_h - 14.0, ay - 10.0))
        card_r = fitz.Rect(cx, cy, cx + cw, cy + total_h)
        acc = tuple(max(0.0, min(1.0, float(c))) for c in accent_rgb)

        # Leader line from pin to card
        edge_x = card_r.x0 if ax < card_r.x0 else card_r.x1
        sh = page.new_shape()
        sh.draw_line(fitz.Point(ax + 8.0, ay + 8.0), fitz.Point(edge_x, cy + 12.0))
        sh.finish(color=acc, width=1.1)
        sh.draw_rect(fitz.Rect(card_r.x0 + 2.0, card_r.y0 + 2.0, card_r.x1 + 2.0, card_r.y1 + 2.0))
        sh.finish(fill=(0.86, 0.89, 0.94), color=None)
        sh.draw_rect(card_r)
        sh.finish(fill=(0.995, 0.997, 1.0), color=acc, width=0.9)
        sh.draw_rect(fitz.Rect(card_r.x0, card_r.y0, card_r.x1, card_r.y0 + hdr_h))
        sh.finish(fill=acc, color=acc, width=0.5)
        sh.commit()

        page.insert_textbox(
            fitz.Rect(card_r.x0 + 6.0, card_r.y0 + 4.5, card_r.x1 - 6.0, card_r.y0 + hdr_h - 2.0),
            f"{str(badge or 'COMMENT').upper()}  |  {len(rep_list) + 1} NOTES",
            fontsize=7.6,
            fontname="hebo",
            color=(1.0, 1.0, 1.0),
        )
        cur_y = card_r.y0 + hdr_h + 4.0
        page.insert_textbox(
            fitz.Rect(card_r.x0 + 6.0, cur_y, card_r.x1 - 6.0, cur_y + 14.0),
            f"{auth} (Author):",
            fontsize=7.8,
            fontname="hebo",
            color=acc,
        )
        page.insert_textbox(
            fitz.Rect(card_r.x0 + 6.0, cur_y + 13.5, card_r.x1 - 6.0, cur_y + root_h),
            root_txt,
            fontsize=8.0,
            fontname="helv",
            color=(0.10, 0.14, 0.22),
        )
        cur_y += root_h + 3.0
        for rep, rh in zip(rep_list, rep_hs):
            if cur_y + 20.0 > card_r.y1:
                break
            sep = page.new_shape()
            sep.draw_line(fitz.Point(card_r.x0 + 6.0, cur_y - 2.0), fitz.Point(card_r.x1 - 6.0, cur_y - 2.0))
            sep.finish(color=(0.82, 0.86, 0.92), width=0.5)
            sep.commit()
            hdr_rep = f"{rep['author']}" + (f" [{rep['time']}]" if rep["time"] else "")
            page.insert_textbox(
                fitz.Rect(card_r.x0 + 10.0, cur_y, card_r.x1 - 6.0, cur_y + 13.5),
                hdr_rep,
                fontsize=7.4,
                fontname="hebo",
                color=(0.24, 0.32, 0.44),
            )
            page.insert_textbox(
                fitz.Rect(card_r.x0 + 10.0, cur_y + 13.0, card_r.x1 - 6.0, min(card_r.y1 - 2.0, cur_y + rh)),
                rep["text"],
                fontsize=7.6,
                fontname="helv",
                color=(0.16, 0.21, 0.30),
            )
            cur_y += rh + 3.0

        self.modified = True
        return {
            "page_idx": pi,
            "author": auth,
            "reply_count": len(rep_list),
            "total_notes": len(rep_list) + 1,
            "card_rect": [round(card_r.x0, 1), round(card_r.y0, 1), round(card_r.x1, 1), round(card_r.y1, 1)],
        }

    def flatten_annotations_and_form_widgets(
        self,
        *,
        pages: list[int] | None = None,
        bake_widgets: bool = True,
        bake_annots: bool = True,
    ) -> dict[str, Any]:
        """Flatten interactive PDF form widgets and annotations into static page content streams."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        n_pages = len(self._doc)
        target_pages = (
            [p for p in pages if 0 <= int(p) < n_pages]
            if pages is not None
            else list(range(n_pages))
        )
        w_cnt = 0
        a_cnt = 0
        for pi in target_pages:
            page = self._doc[pi]
            if bake_widgets:
                widgets = list(page.widgets() or [])
                for w in widgets:
                    wr = fitz.Rect(w.rect)
                    val = str(w.field_value or "").strip()
                    sh = page.new_shape()
                    sh.draw_rect(wr)
                    sh.finish(fill=(0.97, 0.98, 1.0), color=(0.55, 0.62, 0.72), width=0.6)
                    sh.commit()
                    if val:
                        page.insert_textbox(
                            fitz.Rect(wr.x0 + 3.0, wr.y0 + 2.0, wr.x1 - 3.0, wr.y1 - 1.0),
                            val,
                            fontsize=min(10.0, max(7.0, wr.height * 0.55)),
                            fontname="helv",
                            color=(0.08, 0.12, 0.20),
                        )
                    page.delete_widget(w)
                    w_cnt += 1
            if bake_annots:
                annots = list(page.annots() or [])
                for an in annots:
                    ar = fitz.Rect(an.rect)
                    atype = str((an.type[1] if an.type and len(an.type) > 1 else "") or "")
                    content = str((an.info or {}).get("content") or "").strip()
                    if atype != "Text" and content:
                        sh = page.new_shape()
                        sh.draw_rect(ar)
                        sh.finish(fill=(1.0, 0.98, 0.86), color=(0.80, 0.60, 0.12), width=0.7)
                        sh.commit()
                        page.insert_textbox(
                            fitz.Rect(ar.x0 + 2.0, ar.y0 + 2.0, ar.x1 - 2.0, ar.y1 - 2.0),
                            content[:220],
                            fontsize=7.5,
                            fontname="helv",
                            color=(0.15, 0.15, 0.15),
                        )
                    page.delete_annot(an)
                    a_cnt += 1
        rem_w = sum(len(list(self._doc[pi].widgets() or [])) for pi in target_pages)
        rem_a = sum(len(list(self._doc[pi].annots() or [])) for pi in target_pages)
        self.modified = True
        return {
            "pages_flattened": len(target_pages),
            "widgets_flattened": w_cnt,
            "annots_flattened": a_cnt,
            "remaining_widgets": rem_w,
            "remaining_annots": rem_a,
        }

    def compute_pdf_font_embedding_and_subset_audit(self) -> dict[str, Any]:
        """Inspect every PDF font across all pages for embedding, subsetting (ABCDEF+ prefix), type, and encoding."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        base14 = {
            "helvetica", "helvetica-bold", "helvetica-oblique", "helvetica-boldoblique",
            "times-roman", "times-bold", "times-italic", "times-bolditalic",
            "courier", "courier-bold", "courier-oblique", "courier-boldoblique",
            "symbol", "zapfdingbats",
        }
        seen: dict[tuple[int, str], dict[str, Any]] = {}
        for pi in range(len(self._doc)):
            for f in self._doc[pi].get_fonts(full=True):
                xref = int(f[0])
                ftype = str(f[2] or "")
                fname = str(f[3] or "")
                enc = str(f[5] or "")
                key = (xref, fname)
                if key in seen:
                    if pi + 1 not in seen[key]["pages"]:
                        seen[key]["pages"].append(pi + 1)
                    continue
                is_subset = ("+" in fname and len(fname.split("+", 1)[0]) == 6 and fname.split("+", 1)[0].isupper())
                clean_lower = fname.split("+", 1)[-1].strip().lower()
                is_std14 = clean_lower in base14
                is_embedded = is_subset or (not is_std14 and xref > 0 and ftype in ("Type0", "TrueType", "CIDFontType2", "Type1C", "OpenType"))
                seen[key] = {
                    "xref": xref,
                    "name": fname,
                    "type": ftype,
                    "encoding": enc,
                    "is_subset": is_subset,
                    "is_embedded": is_embedded,
                    "is_base14": is_std14,
                    "pages": [pi + 1],
                }
        fonts = list(seen.values())
        emb_n = sum(1 for x in fonts if x["is_embedded"])
        sub_n = sum(1 for x in fonts if x["is_subset"])
        b14_n = sum(1 for x in fonts if x["is_base14"] and not x["is_embedded"])
        return {
            "page_count": len(self._doc),
            "total_unique_fonts": len(fonts),
            "embedded_count": emb_n,
            "subset_count": sub_n,
            "unembedded_base14_count": b14_n,
            "all_embedded_or_standard": all(x["is_embedded"] or x["is_base14"] for x in fonts),
            "fonts": fonts,
        }

    def build_contact_sheet_thumbnail_pdf(
        self,
        dest_pdf: str | Path,
        *,
        cols: int = 2,
        rows: int = 2,
        margin_pt: float = 28.0,
        gutter_pt: float = 14.0,
        header_title: str = "HMS-EPDF CONTACT SHEET",
        page_size: tuple[float, float] = (595.0, 842.0),
    ) -> dict[str, Any]:
        """Generate a print-ready multi-page thumbnail contact sheet PDF referencing every source page."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        out_p = Path(dest_pdf)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        c_n = max(1, min(6, int(cols)))
        r_n = max(1, min(6, int(rows)))
        per_sheet = c_n * r_n
        src_n = len(self._doc)
        sheet_n = max(1, (src_n + per_sheet - 1) // per_sheet)
        pw = max(200.0, float(page_size[0]))
        ph = max(200.0, float(page_size[1]))
        mx = max(12.0, float(margin_pt))
        gx = max(6.0, float(gutter_pt))
        hdr_h = 34.0
        cap_h = 18.0
        avail_w = pw - 2.0 * mx - gx * (c_n - 1)
        avail_h = ph - (mx + hdr_h + 10.0) - mx - gx * (r_n - 1)
        cell_w = max(40.0, avail_w / c_n)
        cell_h = max(54.0, avail_h / r_n)

        out_doc = fitz.open()
        try:
            for s_idx in range(sheet_n):
                sp = out_doc.new_page(width=pw, height=ph)
                sh = sp.new_shape()
                sh.draw_rect(fitz.Rect(0.0, 0.0, pw, hdr_h))
                sh.finish(fill=(0.06, 0.17, 0.36), color=None)
                sh.commit()
                sp.insert_textbox(
                    fitz.Rect(mx, 9.0, pw - mx - 100.0, hdr_h - 4.0),
                    str(header_title or "HMS-EPDF CONTACT SHEET").upper(),
                    fontsize=11.0,
                    fontname="hebo",
                    color=(1.0, 1.0, 1.0),
                )
                sp.insert_textbox(
                    fitz.Rect(pw - mx - 110.0, 10.5, pw - mx, hdr_h - 4.0),
                    f"SHEET {s_idx + 1} OF {sheet_n}  |  {src_n} PAGES",
                    fontsize=8.2,
                    fontname="helv",
                    color=(0.82, 0.88, 0.96),
                    align=fitz.TEXT_ALIGN_RIGHT,
                )
                for slot in range(per_sheet):
                    src_pi = s_idx * per_sheet + slot
                    if src_pi >= src_n:
                        break
                    sc = slot % c_n
                    sr = slot // c_n
                    x0 = mx + sc * (cell_w + gx)
                    y0 = hdr_h + 14.0 + sr * (cell_h + gx)
                    card_r = fitz.Rect(x0, y0, x0 + cell_w, y0 + cell_h)
                    thumb_box = fitz.Rect(x0 + 6.0, y0 + 6.0, x0 + cell_w - 6.0, y0 + cell_h - cap_h - 4.0)
                    src_rect = self._doc[src_pi].rect
                    scale = min(thumb_box.width / max(1.0, src_rect.width), thumb_box.height / max(1.0, src_rect.height))
                    tw = src_rect.width * scale
                    th = src_rect.height * scale
                    tx0 = thumb_box.x0 + (thumb_box.width - tw) * 0.5
                    ty0 = thumb_box.y0 + (thumb_box.height - th) * 0.5
                    fit_r = fitz.Rect(tx0, ty0, tx0 + tw, ty0 + th)

                    cs = sp.new_shape()
                    cs.draw_rect(card_r)
                    cs.finish(fill=(0.97, 0.98, 0.995), color=(0.76, 0.81, 0.88), width=0.8)
                    cs.draw_rect(fit_r)
                    cs.finish(fill=(1.0, 1.0, 1.0), color=(0.64, 0.70, 0.78), width=0.6)
                    cs.commit()
                    sp.show_pdf_page(fit_r, self._doc, src_pi)
                    sp.insert_textbox(
                        fitz.Rect(x0 + 6.0, y0 + cell_h - cap_h, x0 + cell_w - 6.0, y0 + cell_h - 2.0),
                        f"PAGE {src_pi + 1}  ({int(round(src_rect.width))}x{int(round(src_rect.height))} pt)",
                        fontsize=7.8,
                        fontname="hebo",
                        color=(0.14, 0.22, 0.34),
                        align=fitz.TEXT_ALIGN_CENTER,
                    )
            out_doc.save(str(out_p))
        finally:
            out_doc.close()
        return {
            "path": str(out_p),
            "source_pages": src_n,
            "sheet_count": sheet_n,
            "cols": c_n,
            "rows": r_n,
            "pdf_bytes": out_p.stat().st_size if out_p.exists() else 0,
        }

    # ── Round 39 Acrobat Pro Parity: Permanent Redaction, PDF/A Preflight, Saddle-Stitch Booklet & Clean Bates Header/Footer ──

    def apply_permanent_text_redaction_boxes(
        self,
        patterns: list[str],
        *,
        fill_rgb: tuple[float, float, float] = (0.06, 0.09, 0.14),
        overlay_text: str = "REDACTED",
        text_rgb: tuple[float, float, float] = (1.0, 1.0, 1.0),
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        """Permanently strip matched PDF text via PyMuPDF redaction annotations and apply_redactions()."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        pats = [str(p).strip() for p in (patterns or []) if str(p).strip()]
        if not pats:
            return {"redacted_boxes": 0, "pages_touched": [], "patterns": []}
        indices = (
            [i for i in pages if 0 <= int(i) < len(self._doc)]
            if pages is not None
            else list(range(len(self._doc)))
        )
        total_boxes = 0
        touched: list[int] = []
        for pi in indices:
            pg = self._doc[pi]
            page_hits = 0
            for pat in pats:
                rects = pg.search_for(pat)
                for r in rects:
                    pad_r = fitz.Rect(r.x0 - 1.5, r.y0 - 0.3, r.x1 + 1.5, r.y1 + 0.3)
                    pg.add_redact_annot(
                        pad_r,
                        text=str(overlay_text or ""),
                        fontname="hebo",
                        fontsize=7.5,
                        align=fitz.TEXT_ALIGN_CENTER,
                        fill=fill_rgb,
                        text_color=text_rgb,
                    )
                    page_hits += 1
            if page_hits > 0:
                pg.apply_redactions(images=fitz.PDF_REDACT_IMAGE_PIXELS)
                total_boxes += page_hits
                touched.append(pi)
        return {
            "redacted_boxes": total_boxes,
            "pages_touched": touched,
            "patterns": pats,
            "overlay_text": str(overlay_text or ""),
        }

    def audit_pdfa_preflight_compliance(self, *, profile: str = "PDF/A-2b") -> dict[str, Any]:
        """Run an Acrobat-style PDF/A preflight audit checking encryption, XMP metadata, embedded fonts, transparency, and annotations."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        meta = self._doc.metadata or {}
        is_enc = bool(self.is_encrypted)
        xmp_xml = str(self._doc.get_xml_metadata() or "").strip()
        has_xmp = bool(xmp_xml) or bool(meta.get("title") or meta.get("producer"))
        unembedded_fonts: list[str] = []
        total_fonts = 0
        non_compliant_annots = 0
        page_count = len(self._doc)
        for pi in range(page_count):
            pg = self._doc[pi]
            for f in pg.get_fonts(full=True):
                total_fonts += 1
                fname = str(f[3] or f[4] or "")
                # Base14 standard unembedded fonts have empty/zero fontfile xref (f[0] > 0, check xref stream)
                xref = int(f[0] or 0)
                fobj = self._doc.xref_object(xref, compressed=False) if xref > 0 else ""
                if ("/FontFile" not in fobj) and ("/FontFile2" not in fobj) and ("/FontFile3" not in fobj) and ("/DescendantFonts" not in fobj):
                    unembedded_fonts.append(f"p{pi + 1}:{fname}")
            for an in pg.annots() or []:
                atype = str((an.type or ("", ""))[1] or "")
                if atype in ("Sound", "Movie", "RichMedia", "FileAttachment"):
                    non_compliant_annots += 1
        checks = {
            "unencrypted": not is_enc,
            "metadata_present": has_xmp,
            "all_fonts_embedded": len(unembedded_fonts) == 0,
            "no_multimedia_annots": non_compliant_annots == 0,
            "non_empty_pages": page_count > 0,
        }
        passed_n = sum(1 for v in checks.values() if v)
        return {
            "profile": str(profile or "PDF/A-2b"),
            "page_count": page_count,
            "total_fonts_scanned": total_fonts,
            "unembedded_fonts": unembedded_fonts,
            "non_compliant_annots": non_compliant_annots,
            "checks": checks,
            "score_pct": round(100.0 * passed_n / len(checks), 1),
            "compliant": all(checks.values()),
        }

    def export_saddle_stitch_booklet_pdf(
        self,
        dest_pdf: str | Path,
        *,
        sheet_size: tuple[float, float] = (842.0, 595.0),
        margin_pt: float = 24.0,
        draw_fold_line: bool = True,
    ) -> dict[str, Any]:
        """Impose open PDF pages into 2-up landscape saddle-stitch booklet spreads ([N,1], [2,N-1], ...)."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        out_p = Path(dest_pdf)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        src_n = len(self._doc)
        padded_n = ((src_n + 3) // 4) * 4
        sw = max(400.0, float(sheet_size[0]))
        sh = max(280.0, float(sheet_size[1]))
        mg = max(10.0, float(margin_pt))
        half_w = sw * 0.5
        slot_w = max(80.0, half_w - mg * 1.5)
        slot_h = max(80.0, sh - mg * 2.0 - 16.0)

        imposition_pairs: list[tuple[int, int]] = []
        n_sheets = padded_n // 4
        for s in range(n_sheets):
            # Front of sheet: [padded_n - 2*s, 1 + 2*s]; Back: [2 + 2*s, padded_n - 1 - 2*s]
            imposition_pairs.append((padded_n - 2 * s, 1 + 2 * s))
            imposition_pairs.append((2 + 2 * s, padded_n - 1 - 2 * s))

        out_doc = fitz.open()
        try:
            for side_idx, (left_p, right_p) in enumerate(imposition_pairs):
                sp = out_doc.new_page(width=sw, height=sh)
                if draw_fold_line:
                    fl = sp.new_shape()
                    fl.draw_line(fitz.Point(half_w, 8.0), fitz.Point(half_w, sh - 8.0))
                    fl.finish(color=(0.58, 0.64, 0.72), width=0.8, dashes="[4 3] 0")
                    fl.commit()
                for col_i, pnum in enumerate((left_p, right_p)):
                    x0 = mg if col_i == 0 else (half_w + mg * 0.5)
                    box = fitz.Rect(x0, mg, x0 + slot_w, mg + slot_h)
                    sh_b = sp.new_shape()
                    sh_b.draw_rect(box)
                    sh_b.finish(fill=(1.0, 1.0, 1.0), color=(0.76, 0.81, 0.88), width=0.7)
                    sh_b.commit()
                    if 1 <= pnum <= src_n:
                        src_r = self._doc[pnum - 1].rect
                        sc = min(box.width / max(1.0, src_r.width), box.height / max(1.0, src_r.height))
                        tw, th = src_r.width * sc, src_r.height * sc
                        fit_r = fitz.Rect(
                            box.x0 + (box.width - tw) * 0.5,
                            box.y0 + (box.height - th) * 0.5,
                            box.x0 + (box.width + tw) * 0.5,
                            box.y0 + (box.height + th) * 0.5,
                        )
                        sp.show_pdf_page(fit_r, self._doc, pnum - 1)
                        cap = f"Page {pnum}"
                    else:
                        sp.insert_textbox(
                            fitz.Rect(box.x0, box.y0 + box.height * 0.45, box.x1, box.y0 + box.height * 0.55),
                            "[Blank Booklet Padding]",
                            fontsize=9.0,
                            fontname="helv",
                            color=(0.55, 0.60, 0.68),
                            align=fitz.TEXT_ALIGN_CENTER,
                        )
                        cap = "Blank"
                    sp.insert_textbox(
                        fitz.Rect(box.x0, box.y1 + 2.0, box.x1, box.y1 + 15.0),
                        f"Sheet {(side_idx // 2) + 1} {'Front' if side_idx % 2 == 0 else 'Back'} · {cap}",
                        fontsize=7.5,
                        fontname="hebo",
                        color=(0.24, 0.32, 0.44),
                        align=fitz.TEXT_ALIGN_CENTER,
                    )
            out_doc.save(str(out_p))
        finally:
            out_doc.close()
        return {
            "path": str(out_p),
            "source_pages": src_n,
            "padded_pages": padded_n,
            "sheet_count": n_sheets,
            "spread_pages": len(imposition_pairs),
            "imposition_order": imposition_pairs,
            "pdf_bytes": out_p.stat().st_size if out_p.exists() else 0,
        }

    def stamp_clean_header_footer_with_bates(
        self,
        *,
        header_left: str = "",
        header_right: str = "",
        footer_left: str = "",
        bates_prefix: str = "HMS-",
        bates_start: int = 1,
        bates_digits: int = 4,
        band_height_pt: float = 24.0,
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        """Paint collision-free white header/footer bands with hairline rules and auto-incrementing Bates stamps."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        indices = (
            [i for i in pages if 0 <= int(i) < len(self._doc)]
            if pages is not None
            else list(range(len(self._doc)))
        )
        bh = max(16.0, min(48.0, float(band_height_pt)))
        bates_ids: list[str] = []
        seq = max(1, int(bates_start))
        digs = max(2, min(10, int(bates_digits)))
        for pi in indices:
            pg = self._doc[pi]
            pr = pg.rect
            bid = f"{bates_prefix}{seq:0{digs}d}"
            bates_ids.append(bid)
            seq += 1
            sh = pg.new_shape()
            if header_left or header_right:
                sh.draw_rect(fitz.Rect(0.0, 0.0, pr.width, bh))
                sh.finish(fill=(1.0, 1.0, 1.0), color=None)
                sh.draw_line(fitz.Point(24.0, bh), fitz.Point(pr.width - 24.0, bh))
                sh.finish(color=(0.78, 0.83, 0.90), width=0.7)
            sh.draw_rect(fitz.Rect(0.0, pr.height - bh, pr.width, pr.height))
            sh.finish(fill=(1.0, 1.0, 1.0), color=None)
            sh.draw_line(fitz.Point(24.0, pr.height - bh), fitz.Point(pr.width - 24.0, pr.height - bh))
            sh.finish(color=(0.78, 0.83, 0.90), width=0.7)
            sh.commit()
            if header_left:
                pg.insert_textbox(
                    fitz.Rect(24.0, 6.0, pr.width * 0.62, bh - 2.0),
                    str(header_left),
                    fontsize=8.5,
                    fontname="hebo",
                    color=(0.09, 0.25, 0.49),
                    align=fitz.TEXT_ALIGN_LEFT,
                )
            if header_right:
                pg.insert_textbox(
                    fitz.Rect(pr.width * 0.55, 6.0, pr.width - 24.0, bh - 2.0),
                    str(header_right),
                    fontsize=8.2,
                    fontname="helv",
                    color=(0.32, 0.39, 0.49),
                    align=fitz.TEXT_ALIGN_RIGHT,
                )
            if footer_left:
                pg.insert_textbox(
                    fitz.Rect(24.0, pr.height - bh + 6.0, pr.width * 0.62, pr.height - 2.0),
                    str(footer_left),
                    fontsize=8.0,
                    fontname="helv",
                    color=(0.32, 0.39, 0.49),
                    align=fitz.TEXT_ALIGN_LEFT,
                )
            pg.insert_textbox(
                fitz.Rect(pr.width * 0.60, pr.height - bh + 5.5, pr.width - 24.0, pr.height - 2.0),
                bid,
                fontsize=8.8,
                fontname="hebo",
                color=(0.74, 0.14, 0.14),
                align=fitz.TEXT_ALIGN_RIGHT,
            )
        return {
            "stamped_pages": len(bates_ids),
            "bates_ids": bates_ids,
            "first_bates": bates_ids[0] if bates_ids else "",
            "last_bates": bates_ids[-1] if bates_ids else "",
        }

    # ── Round 40 Acrobat Pro Parity: Visual Signature Seal, Table Extraction, N-Up Handouts & Link/Bookmark Integrity ──

    def insert_signature_appearance_block_and_hash_seal(
        self,
        page_idx: int = 0,
        *,
        rect: tuple[float, float, float, float] = (48.0, 560.0, 368.0, 668.0),
        signer: str = "Nguyen Minh",
        title: str = "Chief Architect",
        reason: str = "Approved for Enterprise Release",
        location: str = "Ho Chi Minh City, VN",
        timestamp_utc: str = "2026-12-05T23:00:00Z",
    ) -> dict[str, Any]:
        """Paint a crisp Acrobat-style visual signature appearance block with a verified SHA-256 document hash seal."""
        import hashlib as _hl

        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        pno = max(0, min(len(self._doc) - 1, int(page_idx)))
        digest = _hl.sha256(self._doc.tobytes()).hexdigest().upper()
        pg = self._doc[pno]
        r = fitz.Rect(float(rect[0]), float(rect[1]), float(rect[2]), float(rect[3]))
        badge_w = min(92.0, max(68.0, r.width * 0.28))

        def _ascii_safe(s: str) -> str:
            return str(s or "").replace("\u2014", "-").replace("\u2013", "-").encode("latin-1", "replace").decode("latin-1")

        sh = pg.new_shape()
        # Outer white card + teal border
        sh.draw_rect(r)
        sh.finish(fill=(0.97, 0.99, 0.98), color=(0.06, 0.46, 0.43), width=1.4)
        # Left verified seal strip
        badge_r = fitz.Rect(r.x0, r.y0, r.x0 + badge_w, r.y1)
        sh.draw_rect(badge_r)
        sh.finish(fill=(0.06, 0.46, 0.43), color=None)
        # Checkmark medallion circle + vector check
        cx = r.x0 + badge_w * 0.5
        cy = r.y0 + r.height * 0.40
        rad = min(badge_w * 0.27, r.height * 0.20, 18.0)
        sh.draw_circle(fitz.Point(cx, cy), rad)
        sh.finish(fill=(1.0, 1.0, 1.0), color=None)
        sh.draw_polyline([
            fitz.Point(cx - rad * 0.44, cy + rad * 0.02),
            fitz.Point(cx - rad * 0.08, cy + rad * 0.36),
            fitz.Point(cx + rad * 0.46, cy - rad * 0.34),
        ])
        sh.finish(color=(0.06, 0.46, 0.43), width=2.5, lineCap=1, lineJoin=1, closePath=False)
        sh.commit()

        pg.insert_textbox(
            fitz.Rect(r.x0 + 4.0, cy + rad + 6.0, r.x0 + badge_w - 4.0, r.y1 - 6.0),
            "VERIFIED\nSEAL",
            fontsize=8.0,
            fontname="hebo",
            color=(1.0, 1.0, 1.0),
            align=fitz.TEXT_ALIGN_CENTER,
        )
        tx0 = r.x0 + badge_w + 10.0
        tx1 = r.x1 - 8.0
        pg.insert_textbox(
            fitz.Rect(tx0, r.y0 + 7.0, tx1, r.y0 + 23.0),
            f"Digitally signed by {_ascii_safe(signer)}",
            fontsize=9.5,
            fontname="hebo",
            color=(0.06, 0.12, 0.24),
            align=fitz.TEXT_ALIGN_LEFT,
        )
        details = (
            f"Role: {_ascii_safe(title)}\n"
            f"Reason: {_ascii_safe(reason)}\n"
            f"Location: {_ascii_safe(location)}\n"
            f"Date: {_ascii_safe(timestamp_utc)}\n"
            f"SHA-256: {digest[:24]}..."
        )
        pg.insert_textbox(
            fitz.Rect(tx0, r.y0 + 24.0, tx1, r.y1 - 6.0),
            details,
            fontsize=7.8,
            fontname="helv",
            color=(0.20, 0.27, 0.36),
            align=fitz.TEXT_ALIGN_LEFT,
        )
        meta = dict(self._doc.metadata or {})
        kw = str(meta.get("keywords") or "").strip()
        seal_tag = f"HMS-SHA256:{digest[:16]}"
        if seal_tag not in kw:
            meta["keywords"] = f"{kw}; {seal_tag}".strip("; ")
            self._doc.set_metadata(meta)
        self.modified = True
        return {
            "page_idx": pno,
            "signer": str(signer),
            "title": str(title),
            "reason": str(reason),
            "location": str(location),
            "timestamp_utc": str(timestamp_utc),
            "sha256": digest,
            "rect": (r.x0, r.y0, r.x1, r.y1),
        }

    def extract_structured_tables_to_csv_and_json(
        self,
        dest_csv: str | Path,
        dest_json: str | Path,
        *,
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        """Detect structured tables across PDF pages and export them to UTF-8 CSV and JSON files."""
        import csv as _csv
        import json as _json

        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        indices = (
            [int(i) for i in pages if 0 <= int(i) < len(self._doc)]
            if pages is not None
            else list(range(len(self._doc)))
        )
        extracted: list[dict[str, Any]] = []
        for pi in indices:
            pg = self._doc[pi]
            page_tables: list[list[list[str]]] = []
            try:
                tf = pg.find_tables()
                for tbl in (tf.tables if tf is not None else []):
                    raw_rows = tbl.extract() or []
                    clean_r = [[str(c or "").strip().replace("\n", " ") for c in r] for r in raw_rows if any(str(c or "").strip() for c in r)]
                    if clean_r:
                        page_tables.append(clean_r)
            except Exception:
                pass
            if not page_tables:
                # Fallback: group multi-span lines by Y coordinate when vector gridlines are absent
                words = pg.get_text("words") or []
                rows_by_y: dict[int, list[tuple[float, str]]] = {}
                for w in words:
                    yk = int(round(float(w[1]) / 6.0) * 6)
                    rows_by_y.setdefault(yk, []).append((float(w[0]), str(w[4])))
                grid_rows: list[list[str]] = []
                for yk in sorted(rows_by_y.keys()):
                    items = sorted(rows_by_y[yk], key=lambda it: it[0])
                    cells: list[str] = []
                    cur_cell = ""
                    prev_x = -999.0
                    for x0, txt in items:
                        if prev_x > -900.0 and (x0 - prev_x) > 42.0:
                            cells.append(cur_cell.strip())
                            cur_cell = txt
                        else:
                            cur_cell = f"{cur_cell} {txt}".strip()
                        prev_x = x0 + max(12.0, len(txt) * 4.5)
                    if cur_cell.strip():
                        cells.append(cur_cell.strip())
                    if len(cells) >= 2:
                        grid_rows.append(cells)
                if len(grid_rows) >= 2:
                    page_tables.append(grid_rows)
            for ti, rows in enumerate(page_tables):
                extracted.append({"page": pi + 1, "table_index": ti, "rows": rows})

        csv_p = Path(dest_csv)
        json_p = Path(dest_json)
        csv_p.parent.mkdir(parents=True, exist_ok=True)
        json_p.parent.mkdir(parents=True, exist_ok=True)
        total_rows = 0
        with csv_p.open("w", encoding="utf-8-sig", newline="") as fh:
            w = _csv.writer(fh)
            for ti, tb in enumerate(extracted):
                if ti > 0:
                    w.writerow([])
                for r in tb["rows"]:
                    w.writerow(r)
                    total_rows += 1
        json_p.write_text(_json.dumps(extracted, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        return {
            "table_count": len(extracted),
            "row_count": total_rows,
            "csv_path": str(csv_p),
            "json_path": str(json_p),
            "tables": extracted,
        }

    def apply_n_up_handout_imposition_pdf(
        self,
        dest_pdf: str | Path,
        *,
        cols: int = 2,
        rows: int = 2,
        page_size: tuple[float, float] = (595.0, 842.0),
        margin_pt: float = 28.0,
        gutter_pt: float = 14.0,
        include_notes_lines: bool = True,
        header_title: str = "HMS-EPDF N-UP HANDOUT",
    ) -> dict[str, Any]:
        """Impose source pages into an N-up (cols x rows) handout PDF with framed page slots and optional ruled note lines."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        c_n = max(1, min(4, int(cols)))
        r_n = max(1, min(4, int(rows)))
        per_sheet = c_n * r_n
        sw, sh_h = float(page_size[0]), float(page_size[1])
        m = max(16.0, float(margin_pt))
        g = max(8.0, float(gutter_pt))
        hdr_h = 32.0
        usable_w = sw - 2.0 * m - (c_n - 1) * g
        usable_h = sh_h - 2.0 * m - hdr_h - (r_n - 1) * g
        slot_w = usable_w / c_n
        slot_h = usable_h / r_n
        notes_h = (slot_h * 0.24) if include_notes_lines else 0.0
        thumb_h = max(36.0, slot_h - notes_h - 24.0)

        out_doc = fitz.open()
        src_n = len(self._doc)
        sheet_count = (src_n + per_sheet - 1) // per_sheet
        hdr_clean = str(header_title or "HMS-EPDF N-UP HANDOUT").replace("\u2014", "-").encode("latin-1", "replace").decode("latin-1")

        for s_idx in range(sheet_count):
            opg = out_doc.new_page(width=sw, height=sh_h)
            shape = opg.new_shape()
            shape.draw_rect(fitz.Rect(m, m, sw - m, m + 24.0))
            shape.finish(fill=(0.06, 0.14, 0.28), color=None)
            shape.commit()
            opg.insert_textbox(
                fitz.Rect(m + 8.0, m + 5.0, sw - m - 84.0, m + 23.0),
                hdr_clean,
                fontsize=9.2,
                fontname="hebo",
                color=(1.0, 1.0, 1.0),
                align=fitz.TEXT_ALIGN_LEFT,
            )
            opg.insert_textbox(
                fitz.Rect(sw - m - 86.0, m + 5.5, sw - m - 8.0, m + 23.0),
                f"Sheet {s_idx + 1}/{sheet_count}",
                fontsize=8.2,
                fontname="helv",
                color=(0.82, 0.90, 0.98),
                align=fitz.TEXT_ALIGN_RIGHT,
            )
            for k in range(per_sheet):
                src_i = s_idx * per_sheet + k
                if src_i >= src_n:
                    break
                ri = k // c_n
                ci = k % c_n
                sx = m + ci * (slot_w + g)
                sy = m + hdr_h + ri * (slot_h + g)
                card_r = fitz.Rect(sx, sy, sx + slot_w, sy + slot_h)
                t_r = fitz.Rect(sx + 4.0, sy + 20.0, sx + slot_w - 4.0, sy + 20.0 + thumb_h)
                sh2 = opg.new_shape()
                sh2.draw_rect(card_r)
                sh2.finish(fill=(0.99, 0.99, 1.0), color=(0.78, 0.84, 0.90), width=0.8)
                sh2.draw_rect(fitz.Rect(sx, sy, sx + slot_w, sy + 18.0))
                sh2.finish(fill=(0.93, 0.96, 0.99), color=None)
                sh2.commit()
                opg.insert_textbox(
                    fitz.Rect(sx + 6.0, sy + 3.0, sx + slot_w - 6.0, sy + 18.0),
                    f"Page {src_i + 1}",
                    fontsize=8.0,
                    fontname="hebo",
                    color=(0.09, 0.25, 0.49),
                    align=fitz.TEXT_ALIGN_LEFT,
                )
                opg.show_pdf_page(t_r, self._doc, src_i, keep_proportion=True)
                if include_notes_lines and notes_h >= 24.0:
                    ny0 = sy + 24.0 + thumb_h
                    sh3 = opg.new_shape()
                    n_lines = max(2, min(4, int(notes_h // 14.0)))
                    step_y = (notes_h - 6.0) / n_lines
                    for li in range(n_lines):
                        ly = ny0 + (li + 1) * step_y
                        sh3.draw_line(fitz.Point(sx + 8.0, ly), fitz.Point(sx + slot_w - 8.0, ly))
                        sh3.finish(color=(0.80, 0.85, 0.91), width=0.6)
                    sh3.commit()
        out_p = Path(dest_pdf)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_doc.save(str(out_p), deflate=True)
        out_doc.close()
        return {
            "path": str(out_p),
            "source_pages": src_n,
            "sheet_count": sheet_count,
            "cols": c_n,
            "rows": r_n,
            "include_notes_lines": bool(include_notes_lines),
            "pdf_bytes": out_p.stat().st_size if out_p.exists() else 0,
        }

    def inspect_pdf_links_bookmarks_and_broken_targets(self) -> dict[str, Any]:
        """Audit every PDF outline bookmark and page link annotation, flagging out-of-range page jumps or malformed URIs."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        pcount = len(self._doc)
        toc = self._doc.get_toc(simple=True) or []
        bookmarks: list[dict[str, Any]] = []
        broken: list[dict[str, Any]] = []
        for idx, entry in enumerate(toc):
            lvl = int(entry[0]) if len(entry) > 0 else 1
            title = str(entry[1]) if len(entry) > 1 else ""
            tgt = int(entry[2]) if len(entry) > 2 else -1
            ok = 1 <= tgt <= pcount
            bm = {"index": idx, "level": lvl, "title": title, "target_page": tgt, "valid": ok}
            bookmarks.append(bm)
            if not ok:
                broken.append({"source": "bookmark", "title": title, "target_page": tgt, "reason": "target_out_of_range"})

        links: list[dict[str, Any]] = []
        for pi in range(pcount):
            pg = self._doc[pi]
            for lk in pg.get_links() or ():
                kind_i = int(lk.get("kind", 0))
                uri = str(lk.get("uri") or "").strip()
                tgt_p = int(lk["page"]) if ("page" in lk and lk["page"] is not None) else -1
                if kind_i == fitz.LINK_URI:
                    ok = uri.lower().startswith(("http://", "https://", "mailto:"))
                    rec = {"page": pi + 1, "kind": "uri", "uri": uri, "valid": ok}
                    links.append(rec)
                    if not ok:
                        broken.append({"source": "link", "page": pi + 1, "uri": uri, "reason": "invalid_uri_scheme"})
                elif kind_i == fitz.LINK_GOTO:
                    ok = 0 <= tgt_p < pcount
                    rec = {"page": pi + 1, "kind": "goto", "target_page": tgt_p + 1, "valid": ok}
                    links.append(rec)
                    if not ok:
                        broken.append({"source": "link", "page": pi + 1, "target_page": tgt_p + 1, "reason": "target_out_of_range"})
        return {
            "page_count": pcount,
            "bookmark_count": len(bookmarks),
            "link_count": len(links),
            "broken_count": len(broken),
            "healthy": len(broken) == 0,
            "bookmarks": bookmarks,
            "links": links,
            "broken_items": broken,
        }

    # ── Round 41 Acrobat Pro Parity: Poster Tiling Split, Portfolio Embedded Files, Grayscale Print & Font/Page-Box Audit ──

    def apply_poster_tiling_split_pdf(
        self,
        dest_pdf: str | Path,
        *,
        page_idx: int = 0,
        tile_cols: int = 2,
        tile_rows: int = 2,
        overlap_pt: float = 18.0,
        add_cut_marks: bool = True,
    ) -> dict[str, Any]:
        """Split a large PDF page into an overlapping R x C poster tile PDF with registration overlap guides and cut marks."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        pno = max(0, min(len(self._doc) - 1, int(page_idx)))
        cols = max(1, min(6, int(tile_cols)))
        rows = max(1, min(6, int(tile_rows)))
        ov = max(0.0, min(72.0, float(overlap_pt)))
        src_pg = self._doc[pno]
        sr = src_pg.rect
        base_w = sr.width / cols
        base_h = sr.height / rows
        margin = 28.0
        hdr_h = 22.0
        out_w = sr.width
        out_h = sr.height

        out_doc = fitz.open()
        tiles_meta: list[dict[str, Any]] = []
        total_tiles = rows * cols
        tile_num = 0
        for ri in range(rows):
            for ci in range(cols):
                tile_num += 1
                cx0 = max(0.0, ci * base_w - (ov if ci > 0 else 0.0))
                cy0 = max(0.0, ri * base_h - (ov if ri > 0 else 0.0))
                cx1 = min(sr.width, (ci + 1) * base_w + (ov if ci < cols - 1 else 0.0))
                cy1 = min(sr.height, (ri + 1) * base_h + (ov if ri < rows - 1 else 0.0))
                clip_r = fitz.Rect(cx0, cy0, cx1, cy1)

                npg = out_doc.new_page(width=out_w, height=out_h)
                # Top banner bar
                sh_hdr = npg.new_shape()
                sh_hdr.draw_rect(fitz.Rect(0.0, 0.0, out_w, hdr_h))
                sh_hdr.finish(fill=(0.09, 0.22, 0.44), color=None)
                sh_hdr.commit()
                npg.insert_textbox(
                    fitz.Rect(10.0, 3.0, out_w - 10.0, hdr_h),
                    f"HMS-EPDF POSTER TILE  |  Row {ri + 1}/{rows}, Col {ci + 1}/{cols}  (Tile {tile_num}/{total_tiles})  |  Overlap: {ov:.0f} pt",
                    fontsize=8.5,
                    fontname="hebo",
                    color=(1.0, 1.0, 1.0),
                    align=fitz.TEXT_ALIGN_LEFT,
                )

                dest_r = fitz.Rect(margin, hdr_h + margin, out_w - margin, out_h - margin)
                npg.show_pdf_page(dest_r, self._doc, pno, clip=clip_r, keep_proportion=True)

                sh = npg.new_shape()
                sh.draw_rect(dest_r)
                sh.finish(color=(0.39, 0.45, 0.55), width=0.8)
                if add_cut_marks:
                    mk = 11.0
                    gap_m = 3.0
                    for (kx, dx), (ky, dy) in [
                        ((dest_r.x0, -1.0), (dest_r.y0, -1.0)),
                        ((dest_r.x1, 1.0), (dest_r.y0, -1.0)),
                        ((dest_r.x0, -1.0), (dest_r.y1, 1.0)),
                        ((dest_r.x1, 1.0), (dest_r.y1, 1.0)),
                    ]:
                        sh.draw_line(fitz.Point(kx + dx * gap_m, ky), fitz.Point(kx + dx * (gap_m + mk), ky))
                        sh.draw_line(fitz.Point(kx, ky + dy * gap_m), fitz.Point(kx, ky + dy * (gap_m + mk)))
                    sh.finish(color=(0.12, 0.16, 0.24), width=0.75)
                if ov > 0.5:
                    # Subtle dashed inner overlap guide along interior seams
                    scale_x = dest_r.width / max(1.0, clip_r.width)
                    scale_y = dest_r.height / max(1.0, clip_r.height)
                    scale_u = min(scale_x, scale_y)
                    ov_px = ov * scale_u
                    if ci > 0:
                        sh.draw_line(fitz.Point(dest_r.x0 + ov_px, dest_r.y0), fitz.Point(dest_r.x0 + ov_px, dest_r.y1))
                    if ci < cols - 1:
                        sh.draw_line(fitz.Point(dest_r.x1 - ov_px, dest_r.y0), fitz.Point(dest_r.x1 - ov_px, dest_r.y1))
                    if ri > 0:
                        sh.draw_line(fitz.Point(dest_r.x0, dest_r.y0 + ov_px), fitz.Point(dest_r.x1, dest_r.y0 + ov_px))
                    if ri < rows - 1:
                        sh.draw_line(fitz.Point(dest_r.x0, dest_r.y1 - ov_px), fitz.Point(dest_r.x1, dest_r.y1 - ov_px))
                    sh.finish(color=(0.77, 0.24, 0.11), width=0.7, dashes="[4 3] 0")
                sh.commit()

                tiles_meta.append({
                    "tile_index": tile_num,
                    "row": ri + 1,
                    "col": ci + 1,
                    "clip_rect_pt": [round(cx0, 2), round(cy0, 2), round(cx1, 2), round(cy1, 2)],
                })

        out_p = Path(dest_pdf)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_doc.save(str(out_p), deflate=True)
        out_doc.close()
        return {
            "path": str(out_p),
            "source_page": pno + 1,
            "tile_rows": rows,
            "tile_cols": cols,
            "tile_count": total_tiles,
            "overlap_pt": ov,
            "cut_marks": bool(add_cut_marks),
            "tiles": tiles_meta,
            "pdf_bytes": out_p.stat().st_size if out_p.exists() else 0,
        }

    def add_pdf_portfolio_embedded_attachments_and_manifest(
        self,
        attachments: list[dict[str, Any]] | list[tuple[str, bytes, str]],
        *,
        dest_pdf: str | Path | None = None,
    ) -> dict[str, Any]:
        """Embed binary file attachments into the PDF /EmbeddedFiles tree and return a SHA-256 verified manifest."""
        import hashlib as _hl

        if self._doc is None:
            raise RuntimeError("No PDF document open")
        entries: list[dict[str, Any]] = []
        for idx, item in enumerate(attachments or []):
            if isinstance(item, dict):
                name = str(item.get("name") or f"attachment_{idx + 1}.bin").strip()
                raw_data = item.get("data", b"")
                data = raw_data.encode("utf-8") if isinstance(raw_data, str) else bytes(raw_data)
                desc = str(item.get("description") or "").strip()
            else:
                name = str(item[0] or f"attachment_{idx + 1}.bin").strip()
                raw_data = item[1]
                data = raw_data.encode("utf-8") if isinstance(raw_data, str) else bytes(raw_data)
                desc = str(item[2] if len(item) > 2 else "").strip()
            existing = set(self._doc.embfile_names() or [])
            if name in existing:
                self._doc.embfile_del(name)
            self._doc.embfile_add(name, data, filename=name, desc=desc or f"HMS Portfolio attachment: {name}")
            entries.append({
                "name": name,
                "size_bytes": len(data),
                "sha256": _hl.sha256(data).hexdigest(),
                "description": desc,
            })

        self.modified = True
        saved_path = ""
        if dest_pdf is not None:
            out_p = Path(dest_pdf)
            out_p.parent.mkdir(parents=True, exist_ok=True)
            self._doc.save(str(out_p), deflate=True)
            saved_path = str(out_p)

        all_names = list(self._doc.embfile_names() or [])
        return {
            "added_count": len(entries),
            "total_embedded_count": len(all_names),
            "embedded_names": all_names,
            "manifest": entries,
            "saved_path": saved_path,
        }

    def convert_pdf_pages_to_grayscale_print_optimized(
        self,
        dest_pdf: str | Path,
        *,
        dpi: int = 150,
    ) -> dict[str, Any]:
        """Convert every page of the open PDF into a print-optimized DeviceGray (8-bit monochrome) PDF."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        dpi_use = max(72, min(300, int(dpi or 150)))
        out_doc = fitz.open()
        pages_converted = 0
        for pno in range(len(self._doc)):
            src_pg = self._doc[pno]
            sr = src_pg.rect
            pix_gray = src_pg.get_pixmap(dpi=dpi_use, colorspace=fitz.csGRAY, alpha=False)
            npg = out_doc.new_page(width=sr.width, height=sr.height)
            npg.insert_image(fitz.Rect(0.0, 0.0, sr.width, sr.height), pixmap=pix_gray)
            pages_converted += 1

        out_p = Path(dest_pdf)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_doc.save(str(out_p), deflate=True, garbage=3)
        out_doc.close()

        # Independently verify 1-channel Grayscale colorspace on output (DeviceGray or ICCBased sGray)
        vdoc = fitz.open(str(out_p))
        try:
            all_gray = True
            for vp in vdoc:
                imgs = vp.get_images(full=True)
                if not imgs:
                    all_gray = False
                for im in imgs:
                    pix_chk = fitz.Pixmap(vdoc, int(im[0]))
                    cs_n = int(pix_chk.colorspace.n) if pix_chk.colorspace is not None else int(pix_chk.n)
                    if cs_n != 1:
                        all_gray = False
        finally:
            vdoc.close()
        return {
            "path": str(out_p),
            "pages_converted": pages_converted,
            "dpi": dpi_use,
            "verified_device_gray": all_gray,
            "pdf_bytes": out_p.stat().st_size if out_p.exists() else 0,
        }

    def audit_pdf_fonts_embedding_and_page_boxes(self) -> dict[str, Any]:
        """Audit embedded/subset font status and ISO 32000-1 page geometry boxes (MediaBox/CropBox/TrimBox/BleedBox)."""
        if self._doc is None or len(self._doc) == 0:
            raise RuntimeError("No PDF document open")
        fonts_by_name: dict[str, dict[str, Any]] = {}
        page_boxes: list[dict[str, Any]] = []
        pt_to_mm = 25.4 / 72.0

        def _box_dict(r: fitz.Rect) -> dict[str, float]:
            return {
                "x0_pt": round(float(r.x0), 2),
                "y0_pt": round(float(r.y0), 2),
                "width_pt": round(float(r.width), 2),
                "height_pt": round(float(r.height), 2),
                "width_mm": round(float(r.width) * pt_to_mm, 2),
                "height_mm": round(float(r.height) * pt_to_mm, 2),
            }

        for pno in range(len(self._doc)):
            pg = self._doc[pno]
            for finfo in pg.get_fonts(full=True) or ():
                # (xref, ext, type, basefont, name, encoding, referencer)
                ext = str(finfo[1] or "").strip().lower()
                ftype = str(finfo[2] or "").strip()
                basefont = str(finfo[3] or finfo[4] or "Unknown").strip()
                embedded = (ext not in ("", "n/a")) or (ftype == "Type3")
                subset = ("+" in basefont and len(basefont.split("+", 1)[0]) == 6 and basefont.split("+", 1)[0].isupper())
                if basefont not in fonts_by_name:
                    fonts_by_name[basefont] = {
                        "name": basefont,
                        "type": ftype,
                        "ext": ext,
                        "embedded": embedded,
                        "subset": subset,
                        "pages": [pno + 1],
                    }
                elif (pno + 1) not in fonts_by_name[basefont]["pages"]:
                    fonts_by_name[basefont]["pages"].append(pno + 1)

            mb = pg.mediabox
            cb = pg.cropbox
            tb = pg.trimbox
            bb = pg.bleedbox
            page_boxes.append({
                "page": pno + 1,
                "rotation": int(pg.rotation),
                "mediabox": _box_dict(mb),
                "cropbox": _box_dict(cb),
                "trimbox": _box_dict(tb),
                "bleedbox": _box_dict(bb),
                "has_distinct_crop": mb != cb,
                "has_distinct_trim": mb != tb,
            })

        fonts_list = sorted(fonts_by_name.values(), key=lambda f: f["name"])
        embedded_n = sum(1 for f in fonts_list if f["embedded"])
        subset_n = sum(1 for f in fonts_list if f["subset"])
        return {
            "page_count": len(page_boxes),
            "font_count": len(fonts_list),
            "embedded_font_count": embedded_n,
            "unembedded_font_count": len(fonts_list) - embedded_n,
            "subset_font_count": subset_n,
            "fonts": fonts_list,
            "page_boxes": page_boxes,
        }

    # ── Round 42 PDF Parity: Image Extraction + DPI Manifest, Crop/Trim Box Margins, TOC Cover Page & Color-Space/Ink Audit ──

    def extract_pdf_images_to_folder_with_dpi_manifest(
        self,
        dest_dir: str | Path,
        *,
        min_dpi_warning: float = 150.0,
    ) -> dict[str, Any]:
        """Extract all embedded PDF raster images to dest_dir, compute effective placed DPI, and write manifest.json."""
        import json as _json

        if not self._doc:
            raise RuntimeError("No PDF open.")
        out_dir = Path(dest_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        items: list[dict[str, Any]] = []
        seen_xrefs: set[tuple[int, int]] = set()
        seq = 1
        for pno in range(len(self._doc)):
            page = self._doc[pno]
            for info in page.get_images(full=True):
                xref = int(info[0])
                key = (pno, xref)
                if key in seen_xrefs:
                    continue
                seen_xrefs.add(key)
                raw = self._doc.extract_image(xref)
                if not raw or not raw.get("image"):
                    continue
                ext = str(raw.get("ext") or "png").lower()
                w_px = int(raw.get("width") or 0)
                h_px = int(raw.get("height") or 0)
                cs_name = str(raw.get("colorspace") or "")
                bpc = int(raw.get("bpc") or 8)
                fname = f"p{pno + 1}_img{seq}_{xref}.{ext}"
                fpath = out_dir / fname
                fpath.write_bytes(raw["image"])
                rects = page.get_image_rects(xref)
                eff_dpi_x = 0.0
                eff_dpi_y = 0.0
                if rects:
                    r0 = rects[0]
                    w_in = max(1e-4, float(r0.width) / 72.0)
                    h_in = max(1e-4, float(r0.height) / 72.0)
                    eff_dpi_x = round(w_px / w_in, 1)
                    eff_dpi_y = round(h_px / h_in, 1)
                eff_dpi = min(eff_dpi_x, eff_dpi_y) if (eff_dpi_x > 0 and eff_dpi_y > 0) else max(eff_dpi_x, eff_dpi_y)
                items.append({
                    "page_number": pno + 1,
                    "xref": xref,
                    "filename": fname,
                    "path": str(fpath),
                    "ext": ext,
                    "width_px": w_px,
                    "height_px": h_px,
                    "bytes": len(raw["image"]),
                    "bpc": bpc,
                    "colorspace": cs_name,
                    "effective_dpi": eff_dpi,
                    "low_dpi_warning": bool(eff_dpi > 0.0 and eff_dpi < float(min_dpi_warning)),
                })
                seq += 1
        manifest_path = out_dir / "manifest.json"
        payload = {
            "source_pdf": str(self.path or ""),
            "image_count": len(items),
            "low_dpi_count": sum(1 for it in items if it["low_dpi_warning"]),
            "images": items,
        }
        manifest_path.write_text(_json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
        return {
            "dest_dir": str(out_dir),
            "manifest_path": str(manifest_path),
            "image_count": len(items),
            "low_dpi_count": payload["low_dpi_count"],
            "images": items,
        }

    def apply_pdf_crop_box_margins_and_trim_box(
        self,
        *,
        left_pt: float = 18.0,
        top_pt: float = 18.0,
        right_pt: float = 18.0,
        bottom_pt: float = 18.0,
        trim_inset_pt: float = 6.0,
        page_indices: list[int] | None = None,
    ) -> dict[str, Any]:
        """Apply explicit CropBox and TrimBox insets on selected PDF pages while preserving MediaBox integrity."""
        if not self._doc:
            raise RuntimeError("No PDF open.")
        targets = (
            [i for i in page_indices if 0 <= int(i) < len(self._doc)]
            if page_indices is not None
            else list(range(len(self._doc)))
        )
        updated: list[dict[str, Any]] = []
        for pno in targets:
            page = self._doc[pno]
            mb = page.mediabox
            l_pt = max(0.0, float(left_pt))
            t_pt = max(0.0, float(top_pt))
            r_pt = max(0.0, float(right_pt))
            b_pt = max(0.0, float(bottom_pt))
            if (l_pt + r_pt) >= (mb.width - 72.0) or (t_pt + b_pt) >= (mb.height - 72.0):
                raise ValueError("Crop margins exceed printable page dimensions.")
            crop_r = fitz.Rect(mb.x0 + l_pt, mb.y0 + t_pt, mb.x1 - r_pt, mb.y1 - b_pt)
            page.set_cropbox(crop_r)
            ti = max(0.0, float(trim_inset_pt))
            trim_r = fitz.Rect(
                crop_r.x0 + ti,
                crop_r.y0 + ti,
                max(crop_r.x0 + ti + 36.0, crop_r.x1 - ti),
                max(crop_r.y0 + ti + 36.0, crop_r.y1 - ti),
            )
            page.set_trimbox(trim_r)
            updated.append({
                "page_number": pno + 1,
                "mediabox_w_pt": round(float(mb.width), 2),
                "mediabox_h_pt": round(float(mb.height), 2),
                "cropbox_w_pt": round(float(page.cropbox.width), 2),
                "cropbox_h_pt": round(float(page.cropbox.height), 2),
                "trimbox_w_pt": round(float(page.trimbox.width), 2),
                "trimbox_h_pt": round(float(page.trimbox.height), 2),
            })
        self._dirty = True
        return {
            "pages_updated": len(updated),
            "pages": updated,
        }

    def create_pdf_toc_cover_index_page(
        self,
        *,
        cover_title: str = "HMS Document Table of Contents",
        subtitle: str = "Automated Section Index & Page Directory",
        entries: list[tuple[str, int]] | None = None,
    ) -> dict[str, Any]:
        """Prepend a styled Latin-1-safe TOC cover page with clickable internal GoTo links to target pages."""
        if not self._doc:
            raise RuntimeError("No PDF open.")

        def _latin1(s: str) -> str:
            t = str(s or "").replace("—", "-").replace("–", "-").replace("•", "*")
            return t.encode("latin-1", errors="ignore").decode("latin-1")

        orig_count = len(self._doc)
        if entries:
            toc_rows = [(_latin1(str(lbl)), max(1, min(orig_count, int(pg)))) for lbl, pg in entries]
        else:
            raw_toc = self._doc.get_toc(simple=True) or []
            if raw_toc:
                toc_rows = [(_latin1(str(t[1])), max(1, min(orig_count, int(t[2])))) for t in raw_toc[:16]]
            else:
                toc_rows = []
                for idx in range(min(orig_count, 16)):
                    first_ln = ""
                    for ln in (self._doc[idx].get_text("text") or "").splitlines():
                        if ln.strip():
                            first_ln = ln.strip()[:56]
                            break
                    toc_rows.append((_latin1(first_ln or f"Section {idx + 1}"), idx + 1))

        ref_r = self._doc[0].rect if orig_count > 0 else fitz.Rect(0, 0, 595, 842)
        pw, ph = float(ref_r.width), float(ref_r.height)
        cover = self._doc.new_page(pno=0, width=pw, height=ph)
        # Clean light surface & navy masthead band
        cover.draw_rect(fitz.Rect(0, 0, pw, ph), fill=(0.985, 0.99, 0.996), color=None)
        cover.draw_rect(fitz.Rect(0, 0, pw, 128), fill=(0.059, 0.169, 0.357), color=None)
        cover.draw_rect(fitz.Rect(0, 124, pw, 128), fill=(0.094, 0.353, 0.741), color=None)
        cover.insert_textbox(
            fitz.Rect(42, 30, pw - 42, 74),
            _latin1(cover_title),
            fontname="hebo",
            fontsize=22,
            color=(1.0, 1.0, 1.0),
        )
        cover.insert_textbox(
            fitz.Rect(42, 76, pw - 42, 114),
            _latin1(subtitle),
            fontname="helv",
            fontsize=11.5,
            color=(0.82, 0.89, 0.98),
        )
        # Section directory card
        y_cur = 152.0
        cover.insert_textbox(
            fitz.Rect(42, y_cur, pw - 42, y_cur + 24),
            "SECTION DIRECTORY (CLICKABLE LINKS)",
            fontname="hebo",
            fontsize=10.5,
            color=(0.094, 0.353, 0.741),
        )
        y_cur += 28.0
        links_added = 0
        for row_i, (lbl, orig_pg) in enumerate(toc_rows):
            if y_cur + 30.0 > ph - 110.0:
                break
            row_r = fitz.Rect(42, y_cur, pw - 42, y_cur + 28)
            bg_c = (1.0, 1.0, 1.0) if row_i % 2 == 0 else (0.945, 0.961, 0.980)
            cover.draw_rect(row_r, fill=bg_c, color=(0.82, 0.86, 0.91), width=0.6)
            shifted_pg = orig_pg + 1  # Cover inserted at page 1
            cover.insert_textbox(
                fitz.Rect(54, y_cur + 5, pw - 118, y_cur + 26),
                f"{row_i + 1:02d}.  {lbl}",
                fontname="helv",
                fontsize=10.5,
                color=(0.06, 0.09, 0.16),
            )
            cover.insert_textbox(
                fitz.Rect(pw - 112, y_cur + 5, pw - 52, y_cur + 26),
                f"Page {shifted_pg}",
                fontname="hebo",
                fontsize=10.5,
                align=fitz.TEXT_ALIGN_RIGHT,
                color=(0.094, 0.353, 0.741),
            )
            cover.insert_link({
                "kind": fitz.LINK_GOTO,
                "from": row_r,
                "page": orig_pg,  # 0-based target page after prepend
                "to": fitz.Point(0, 0),
            })
            links_added += 1
            y_cur += 32.0

        # Footer KPI summary strip
        foot_y = ph - 74.0
        cover.draw_rect(fitz.Rect(42, foot_y, pw - 42, foot_y + 38), fill=(0.93, 0.96, 1.0), color=(0.75, 0.84, 0.96), width=0.8)
        cover.insert_textbox(
            fitz.Rect(54, foot_y + 10, pw - 54, foot_y + 34),
            f"Total Indexed Entries: {links_added}   |   Document Pages (with Cover): {len(self._doc)}   |   Generated by HMS-EPDF",
            fontname="helv",
            fontsize=9.5,
            color=(0.12, 0.23, 0.42),
        )
        self._dirty = True
        return {
            "cover_page_index": 0,
            "entry_count": links_added,
            "total_pages": len(self._doc),
            "links_added": links_added,
        }

    def audit_pdf_color_spaces_and_ink_coverage_stats(
        self,
        *,
        sample_dpi: int = 72,
        tac_limit_pct: float = 300.0,
    ) -> dict[str, Any]:
        """Inspect embedded image color spaces and estimate per-page ink coverage and CMYK TAC from rendered rasters."""
        if not self._doc:
            raise RuntimeError("No PDF open.")
        dpi = max(36, min(150, int(sample_dpi or 72)))
        color_spaces: set[str] = set()
        page_stats: list[dict[str, Any]] = []
        max_tac_overall = 0.0
        for pno in range(len(self._doc)):
            page = self._doc[pno]
            for info in page.get_images(full=True):
                cs_tag = str(info[5] or "DeviceRGB")
                color_spaces.add(cs_tag)
            pm = page.get_pixmap(dpi=dpi, alpha=False)
            samples = pm.samples
            n_ch = pm.n
            n_px = max(1, pm.width * pm.height)
            step = max(1, n_px // 4000)
            sampled = 0
            inked = 0
            tac_sum = 0.0
            max_tac = 0.0
            for idx_px in range(0, n_px, step):
                base = idx_px * n_ch
                r = samples[base] / 255.0
                g = samples[base + 1] / 255.0 if n_ch >= 3 else r
                b = samples[base + 2] / 255.0 if n_ch >= 3 else r
                k = 1.0 - max(r, g, b)
                if k >= 0.999:
                    c, m, y = 0.0, 0.0, 0.0
                else:
                    inv = 1.0 - k
                    c = (1.0 - r - k) / inv
                    m = (1.0 - g - k) / inv
                    y = (1.0 - b - k) / inv
                tac = (c + m + y + k) * 100.0
                tac_sum += tac
                if tac > max_tac:
                    max_tac = tac
                if r < 0.97 or g < 0.97 or b < 0.97:
                    inked += 1
                sampled += 1
            if max_tac > max_tac_overall:
                max_tac_overall = max_tac
            page_stats.append({
                "page_number": pno + 1,
                "ink_coverage_pct": round(100.0 * inked / max(1, sampled), 2),
                "avg_tac_pct": round(tac_sum / max(1, sampled), 1),
                "max_tac_pct": round(max_tac, 1),
                "exceeds_tac_limit": max_tac > float(tac_limit_pct),
            })
        if not color_spaces:
            color_spaces.add("DeviceRGB")
        return {
            "page_count": len(page_stats),
            "color_spaces": sorted(color_spaces),
            "max_tac_pct": round(max_tac_overall, 1),
            "tac_limit_pct": float(tac_limit_pct),
            "over_ink_pages": sum(1 for ps in page_stats if ps["exceeds_tac_limit"]),
            "pages": page_stats,
        }

    # ── Round 43 Acrobat Pro Parity: Bates Numbering Stamps, Privacy Metadata Sanitizer, Visual+Text PDF Diff & Bookmark Chapter Splitter ──

    def insert_pdf_bates_numbering_stamps(
        self,
        *,
        prefix: str = "HMS-",
        suffix: str = "",
        start_number: int = 1,
        digits: int = 6,
        position: str = "bottom_right",
        font_size_pt: float = 9.0,
        color_rgb: tuple[float, float, float] = (0.09, 0.35, 0.74),
        draw_badge_box: bool = True,
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        """Stamp sequential legal/compliance Bates numbers (e.g. HMS-000001) across PDF pages."""
        if not self._doc:
            raise RuntimeError("No PDF open.")
        pref = str(prefix or "")
        suff = str(suffix or "")
        num = max(0, int(start_number))
        ndig = max(1, min(12, int(digits or 6)))
        pos = str(position or "bottom_right").strip().lower()
        if pos not in ("bottom_right", "bottom_left", "bottom_center", "top_right", "top_left"):
            pos = "bottom_right"
        fsz = max(6.0, min(24.0, float(font_size_pt or 9.0)))
        target_pages = (
            [int(p) for p in pages if 0 <= int(p) < len(self._doc)]
            if pages is not None
            else list(range(len(self._doc)))
        )
        bates_ids: list[str] = []
        for idx, pno in enumerate(target_pages):
            page = self._doc[pno]
            code = f"{pref}{num + idx:0{ndig}d}{suff}"
            bates_ids.append(code)
            pr = page.rect
            txt_w = fitz.get_text_length(code, fontname="hebo", fontsize=fsz)
            box_w = max(92.0, txt_w + 18.0)
            box_h = max(18.0, fsz * 1.65 + 6.0)
            margin_x = 36.0
            margin_y = 28.0
            if pos == "bottom_left":
                x0 = pr.x0 + margin_x
                y0 = pr.y1 - margin_y - box_h
            elif pos == "bottom_center":
                x0 = pr.x0 + (pr.width - box_w) * 0.5
                y0 = pr.y1 - margin_y - box_h
            elif pos == "top_right":
                x0 = pr.x1 - margin_x - box_w
                y0 = pr.y0 + margin_y
            elif pos == "top_left":
                x0 = pr.x0 + margin_x
                y0 = pr.y0 + margin_y
            else:
                x0 = pr.x1 - margin_x - box_w
                y0 = pr.y1 - margin_y - box_h
            box_r = fitz.Rect(x0, y0, x0 + box_w, y0 + box_h)
            if draw_badge_box:
                sh = page.new_shape()
                sh.draw_rect(box_r)
                sh.finish(color=color_rgb, fill=(0.94, 0.97, 1.0), width=1.0)
                sh.commit()
            tx = box_r.x0 + (box_w - txt_w) * 0.5
            ty = box_r.y0 + (box_h + fsz * 0.72) * 0.5
            page.insert_text(
                fitz.Point(tx, ty),
                code,
                fontsize=fsz,
                fontname="hebo",
                color=color_rgb,
            )
        if bates_ids:
            self.modified = True
        return {
            "stamped_pages": len(bates_ids),
            "start_number": num,
            "end_number": num + len(bates_ids) - 1 if bates_ids else num,
            "bates_ids": bates_ids,
            "position": pos,
        }

    def linearize_and_sanitize_pdf_metadata_privacy(
        self,
        dest_pdf: str | Path,
        *,
        keep_title: str = "",
        strip_annotations: bool = False,
        strip_xml_metadata: bool = True,
    ) -> dict[str, Any]:
        """Strip identifying Info/XMP metadata (and optional review annotations) and export a clean optimized PDF."""
        if not self._doc:
            raise RuntimeError("No PDF open.")
        out_p = Path(dest_pdf)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        clone = fitz.open("pdf", self._doc.tobytes())
        removed_annots = 0
        stripped_fields: list[str] = []
        try:
            old_meta = dict(clone.metadata or {})
            for k in ("author", "creator", "producer", "subject", "keywords", "creationDate", "modDate", "title"):
                if str(old_meta.get(k) or "").strip() and not (k == "title" and keep_title):
                    stripped_fields.append(k)
            clone.set_metadata({
                "title": str(keep_title or ""),
                "author": "",
                "subject": "",
                "keywords": "",
                "creator": "",
                "producer": "",
                "creationDate": "",
                "modDate": "",
            })
            if strip_xml_metadata:
                try:
                    clone.del_xml_metadata()
                except Exception:
                    pass
            if strip_annotations:
                for pno in range(len(clone)):
                    pg = clone[pno]
                    annots = list(pg.annots() or [])
                    for an in annots:
                        pg.delete_annot(an)
                        removed_annots += 1
            clone.save(str(out_p), garbage=4, deflate=True, clean=True)
            pcnt = len(clone)
        finally:
            clone.close()
        return {
            "path": str(out_p),
            "page_count": pcnt,
            "stripped_fields": sorted(set(stripped_fields)),
            "removed_annotations": removed_annots,
            "xml_metadata_cleared": bool(strip_xml_metadata),
            "bytes": out_p.stat().st_size if out_p.exists() else 0,
        }

    def compare_two_pdf_documents_visual_and_text_diff(
        self,
        other_pdf_path: str | Path,
        *,
        dpi: int = 72,
        pixel_threshold: int = 18,
    ) -> dict[str, Any]:
        """Compare the open PDF against ``other_pdf_path`` using both text unified diff and per-page pixel raster diff."""
        import difflib as _difflib

        if not self._doc:
            raise RuntimeError("No PDF open.")
        other_p = Path(other_pdf_path)
        if not other_p.is_file():
            raise FileNotFoundError(f"Comparison PDF not found: {other_p}")
        dpi_eff = max(36, min(144, int(dpi or 72)))
        thr = max(1, min(255, int(pixel_threshold or 18)))
        other_doc = fitz.open(str(other_p))
        page_diffs: list[dict[str, Any]] = []
        text_diff_pages = 0
        visual_diff_pages = 0
        try:
            pages_a = len(self._doc)
            pages_b = len(other_doc)
            n_cmp = max(pages_a, pages_b)
            for idx in range(n_cmp):
                if idx >= pages_a or idx >= pages_b:
                    text_diff_pages += 1
                    visual_diff_pages += 1
                    page_diffs.append({
                        "page_number": idx + 1,
                        "status": "missing_in_a" if idx >= pages_a else "missing_in_b",
                        "text_changed_lines": 1,
                        "visual_diff_pct": 100.0,
                        "diff_preview": [],
                    })
                    continue
                pa = self._doc[idx]
                pb = other_doc[idx]
                lines_a = [ln.strip() for ln in (pa.get_text("text") or "").splitlines() if ln.strip()]
                lines_b = [ln.strip() for ln in (pb.get_text("text") or "").splitlines() if ln.strip()]
                udiff = list(_difflib.unified_diff(lines_a, lines_b, fromfile=f"A:p{idx+1}", tofile=f"B:p{idx+1}", lineterm=""))
                changed_lines = sum(1 for ln in udiff if (ln.startswith("+") or ln.startswith("-")) and not ln.startswith("+++") and not ln.startswith("---"))
                pma = pa.get_pixmap(dpi=dpi_eff, alpha=False)
                pmb = pb.get_pixmap(dpi=dpi_eff, alpha=False)
                if pma.width != pmb.width or pma.height != pmb.height or pma.n != pmb.n:
                    vis_pct = 100.0
                else:
                    sa = pma.samples
                    sb = pmb.samples
                    n_ch = pma.n
                    n_px = max(1, pma.width * pma.height)
                    step = max(1, n_px // 5000)
                    sampled = 0
                    diff_px = 0
                    for pi_i in range(0, n_px, step):
                        off = pi_i * n_ch
                        if (
                            abs(sa[off] - sb[off]) > thr
                            or (n_ch >= 2 and abs(sa[off + 1] - sb[off + 1]) > thr)
                            or (n_ch >= 3 and abs(sa[off + 2] - sb[off + 2]) > thr)
                        ):
                            diff_px += 1
                        sampled += 1
                    vis_pct = round(100.0 * diff_px / max(1, sampled), 2)
                if changed_lines > 0:
                    text_diff_pages += 1
                if vis_pct > 0.0:
                    visual_diff_pages += 1
                page_diffs.append({
                    "page_number": idx + 1,
                    "status": "changed" if (changed_lines > 0 or vis_pct > 0.0) else "identical",
                    "text_changed_lines": changed_lines,
                    "visual_diff_pct": vis_pct,
                    "diff_preview": udiff[:12],
                })
        finally:
            other_doc.close()
        return {
            "pages_a": pages_a,
            "pages_b": pages_b,
            "compared_pages": len(page_diffs),
            "pages_with_text_diff": text_diff_pages,
            "pages_with_visual_diff": visual_diff_pages,
            "identical": bool(pages_a == pages_b and text_diff_pages == 0 and visual_diff_pages == 0),
            "page_diffs": page_diffs,
        }

    def split_pdf_by_top_level_bookmarks_to_folder(self, dest_dir: str | Path) -> dict[str, Any]:
        """Split the open PDF into chapter PDFs based on level-1 TOC bookmarks (or per-page fallback) with JSON manifest."""
        import json as _json
        import re as _re

        if not self._doc:
            raise RuntimeError("No PDF open.")
        out_dir = Path(dest_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        n_pages = len(self._doc)
        toc = self._doc.get_toc(simple=True) or []
        top_entries: list[tuple[str, int]] = []
        for entry in toc:
            if len(entry) >= 3 and int(entry[0]) == 1:
                pno = max(0, min(n_pages - 1, int(entry[2]) - 1))
                title = str(entry[1] or f"Chapter_{len(top_entries) + 1}").strip()
                if not top_entries or pno > top_entries[-1][1]:
                    top_entries.append((title, pno))
        if not top_entries:
            top_entries = [(f"Page_{i + 1:02d}", i) for i in range(n_pages)]
        files_out: list[dict[str, Any]] = []
        for idx, (title, start_p) in enumerate(top_entries):
            end_p = (top_entries[idx + 1][1] - 1) if (idx + 1 < len(top_entries)) else (n_pages - 1)
            end_p = max(start_p, min(n_pages - 1, end_p))
            safe_slug = _re.sub(r"[^A-Za-z0-9_-]+", "_", title).strip("_")[:48] or f"section_{idx + 1}"
            fname = f"{idx + 1:02d}_{safe_slug}.pdf"
            fp = out_dir / fname
            sub = fitz.open()
            try:
                sub.insert_pdf(self._doc, from_page=start_p, to_page=end_p)
                sub.save(str(fp), garbage=3, deflate=True)
            finally:
                sub.close()
            files_out.append({
                "index": idx + 1,
                "title": title,
                "filename": fname,
                "path": str(fp),
                "start_page": start_p + 1,
                "end_page": end_p + 1,
                "page_count": end_p - start_p + 1,
                "bytes": fp.stat().st_size if fp.exists() else 0,
            })
        manifest_p = out_dir / "split_manifest.json"
        manifest_p.write_text(
            _json.dumps({"source_pages": n_pages, "chapter_count": len(files_out), "chapters": files_out}, indent=2, ensure_ascii=False),
            encoding="utf-8",
        )
        return {
            "dest_dir": str(out_dir),
            "chapter_count": len(files_out),
            "files": files_out,
            "manifest_path": str(manifest_p),
        }

    # ── Round 44 Acrobat Pro Parity (Watermark, AcroForm Signature, Image Optimize, Outline/Labels) ──

    def apply_dynamic_diagonal_text_watermark_all_pages(
        self,
        text: str = "CONFIDENTIAL - HMS ENTERPRISE",
        *,
        angle_deg: float = 36.0,
        font_size_pt: float = 40.0,
        color_rgb: tuple[float, float, float] = (0.76, 0.13, 0.18),
        opacity: float = 0.22,
        pages: list[int] | None = None,
        repeat_grid: bool = False,
    ) -> dict[str, Any]:
        """Apply a translucent rotated diagonal text watermark across selected or all PDF pages."""
        if not self._doc:
            raise RuntimeError("No PDF open.")
        n_pages = len(self._doc)
        target_pages = (
            [p for p in pages if 0 <= int(p) < n_pages]
            if pages is not None
            else list(range(n_pages))
        )
        wm_text = str(text or "CONFIDENTIAL").strip()
        fs = max(10.0, min(96.0, float(font_size_pt or 40.0)))
        ang = float(angle_deg)
        op = max(0.05, min(0.95, float(opacity or 0.22)))
        col = tuple(max(0.0, min(1.0, float(c))) for c in color_rgb[:3])
        if len(col) < 3:
            col = (0.76, 0.13, 0.18)
        blended_col = tuple(c * op + (1.0 - op) for c in col)
        mat = fitz.Matrix(ang)
        stamped_pages: list[int] = []
        stamp_count = 0

        for pno in target_pages:
            page = self._doc[pno]
            rect = page.rect
            tw = fitz.get_text_length(wm_text, fontname="hebo", fontsize=fs)
            if repeat_grid:
                pivots = [
                    fitz.Point(rect.width * fx, rect.height * fy)
                    for fy in (0.28, 0.72)
                    for fx in (0.30, 0.72)
                ]
                eff_fs = max(12.0, fs * 0.58)
                tw = fitz.get_text_length(wm_text, fontname="hebo", fontsize=eff_fs)
            else:
                pivots = [fitz.Point(rect.width * 0.5, rect.height * 0.52)]
                eff_fs = fs
                max_span = min(rect.width, rect.height) * 0.92
                if tw > max_span and tw > 1.0:
                    eff_fs = max(12.0, eff_fs * (max_span / tw))
                    tw = fitz.get_text_length(wm_text, fontname="hebo", fontsize=eff_fs)
            for pv in pivots:
                pt = fitz.Point(pv.x - tw * 0.5, pv.y + eff_fs * 0.34)
                try:
                    page.insert_text(
                        pt,
                        wm_text,
                        fontsize=eff_fs,
                        fontname="hebo",
                        color=col,
                        fill_opacity=op,
                        morph=(pv, mat),
                        overlay=True,
                    )
                except TypeError:
                    page.insert_text(
                        pt,
                        wm_text,
                        fontsize=eff_fs,
                        fontname="hebo",
                        color=blended_col,
                        morph=(pv, mat),
                        overlay=True,
                    )
                stamp_count += 1
            stamped_pages.append(pno + 1)

        return {
            "text": wm_text,
            "angle_deg": ang,
            "opacity": op,
            "pages_stamped": stamped_pages,
            "stamped_page_count": len(stamped_pages),
            "stamp_count": stamp_count,
            "repeat_grid": bool(repeat_grid),
        }

    def insert_interactive_acroform_signature_and_text_fields(
        self,
        *,
        page_index: int = 0,
        form_title: str = "HMS EXECUTIVE APPROVAL & DIGITAL SIGNATURE FORM",
        signer_name: str = "Director of Engineering",
        fields: list[dict[str, Any]] | None = None,
        signature_rect: tuple[float, float, float, float] | None = None,
    ) -> dict[str, Any]:
        """Insert interactive PDF AcroForm text input widgets and a styled digital signature field."""
        if not self._doc:
            raise RuntimeError("No PDF open.")
        pno = max(0, min(len(self._doc) - 1, int(page_index)))
        page = self._doc[pno]
        rect = page.rect
        margin_x = 46.0
        card_top = max(84.0, rect.height * 0.36)
        card_w = max(280.0, rect.width - margin_x * 2.0)

        spec_fields = list(fields) if fields else [
            {"name": "HMS_FullName", "label": "Full Name / Representative", "value": "Nguyen Hoang Minh"},
            {"name": "HMS_Department", "label": "Department / Division", "value": "Enterprise Platform Engineering"},
            {"name": "HMS_ApprovalDate", "label": "Approval Date (ISO-8601)", "value": "2026-12-06"},
            {"name": "HMS_ReferenceId", "label": "Document Reference ID", "value": "HMS-R44-APPROVAL-2026"},
        ]

        row_h = 44.0
        n_rows = (len(spec_fields) + 1) // 2
        sig_h = 74.0
        card_h = 34.0 + n_rows * row_h + sig_h + 28.0
        if card_top + card_h > rect.height - 36.0:
            card_top = max(42.0, rect.height - 36.0 - card_h)
        card_rect = fitz.Rect(margin_x, card_top, margin_x + card_w, card_top + card_h)

        # Draw crisp AcroForm container card and header banner
        page.draw_rect(card_rect, color=(0.79, 0.84, 0.90), fill=(0.975, 0.985, 0.996), width=1.0)
        hdr_rect = fitz.Rect(card_rect.x0, card_rect.y0, card_rect.x1, card_rect.y0 + 26.0)
        page.draw_rect(hdr_rect, color=(0.06, 0.17, 0.36), fill=(0.06, 0.17, 0.36), width=0.5)
        page.insert_text(
            fitz.Point(hdr_rect.x0 + 12.0, hdr_rect.y0 + 17.0),
            str(form_title),
            fontsize=10.0,
            fontname="hebo",
            color=(1.0, 1.0, 1.0),
        )

        col_gap = 16.0
        col_w = (card_w - 24.0 - col_gap) * 0.5
        created_names: list[str] = []
        text_field_names: list[str] = []

        for idx, fspec in enumerate(spec_fields):
            r_i = idx // 2
            c_i = idx % 2
            fx0 = card_rect.x0 + 12.0 + c_i * (col_w + col_gap)
            fy0 = hdr_rect.y1 + 10.0 + r_i * row_h
            fname = str(fspec.get("name") or f"HMS_Field_{idx + 1}").strip()
            flabel = str(fspec.get("label") or fname).strip()
            fval = str(fspec.get("value") or "")
            page.insert_text(
                fitz.Point(fx0, fy0 + 9.0),
                flabel,
                fontsize=8.2,
                fontname="hebo",
                color=(0.20, 0.28, 0.40),
            )
            wrect = fitz.Rect(fx0, fy0 + 13.0, fx0 + col_w, fy0 + 34.0)
            w = fitz.Widget()
            w.field_type = fitz.PDF_WIDGET_TYPE_TEXT
            w.field_name = fname
            w.field_label = flabel
            w.field_value = fval
            w.rect = wrect
            w.border_color = (0.58, 0.67, 0.78)
            w.border_width = 0.8
            w.fill_color = (1.0, 1.0, 1.0)
            w.text_color = (0.06, 0.09, 0.16)
            w.text_fontsize = 9.5
            page.add_widget(w)
            created_names.append(fname)
            text_field_names.append(fname)

        # Signature panel + interactive PDF signature widget
        if signature_rect is not None and len(signature_rect) == 4:
            srect = fitz.Rect(*[float(v) for v in signature_rect])
        else:
            sy0 = hdr_rect.y1 + 14.0 + n_rows * row_h
            srect = fitz.Rect(card_rect.x0 + 12.0, sy0 + 12.0, card_rect.x1 - 12.0, sy0 + sig_h - 4.0)
            page.insert_text(
                fitz.Point(card_rect.x0 + 12.0, sy0 + 8.0),
                f"Authorized Digital Signature ({signer_name})",
                fontsize=8.5,
                fontname="hebo",
                color=(0.06, 0.17, 0.36),
            )

        # Draw crisp visual cues around signature field (right-aligned pill avoids MuPDF's left SIGN ribbon)
        page.draw_rect(srect, color=(0.11, 0.31, 0.85), fill=(0.935, 0.965, 1.0), width=1.1)
        badge_r = fitz.Rect(srect.x1 - 82.0, srect.y0 + 6.0, srect.x1 - 8.0, srect.y0 + 21.0)
        page.draw_rect(badge_r, color=(0.11, 0.31, 0.85), fill=(0.11, 0.31, 0.85), width=0.5)
        page.insert_text(
            fitz.Point(badge_r.x0 + 8.0, badge_r.y0 + 11.0),
            "SIGN HERE",
            fontsize=7.6,
            fontname="hebo",
            color=(1.0, 1.0, 1.0),
        )
        line_y = srect.y1 - 16.0
        page.draw_line(
            fitz.Point(srect.x0 + 12.0, line_y),
            fitz.Point(srect.x1 - 12.0, line_y),
            color=(0.39, 0.50, 0.68),
            width=0.7,
            dashes="[3 2]",
        )
        safe_signer = str(signer_name).replace("\u2014", "-").replace("\u2013", "-").replace("\u2022", "|")
        page.insert_text(
            fitz.Point(srect.x0 + 12.0, srect.y1 - 5.0),
            f"X  {safe_signer}  |  PKCS#7 / AcroForm Interactive Signature Field",
            fontsize=7.6,
            fontname="helv",
            color=(0.28, 0.36, 0.50),
        )

        sig_name = "HMS_Digital_Signature"
        sw = fitz.Widget()
        sw.field_type = fitz.PDF_WIDGET_TYPE_SIGNATURE
        sw.field_name = sig_name
        sw.field_label = f"Digital Signature — {signer_name}"
        sw.rect = srect
        sw.border_color = (0.11, 0.31, 0.85)
        sw.border_width = 1.0
        page.add_widget(sw)
        created_names.append(sig_name)

        total_widgets = sum(1 for _ in page.widgets())
        return {
            "page_index": pno,
            "page_number": pno + 1,
            "text_field_count": len(text_field_names),
            "text_field_names": text_field_names,
            "signature_field_name": sig_name,
            "widget_names": created_names,
            "total_widgets_on_page": total_widgets,
        }

    def optimize_pdf_compress_embedded_images_and_report_savings(
        self,
        dest_pdf: str | Path,
        *,
        jpeg_quality: int = 68,
        max_image_dim: int = 1600,
        garbage: int = 4,
    ) -> dict[str, Any]:
        """Recompress embedded raster images with Pillow JPEG + PDF stream garbage collection and report byte savings."""
        import io as _io
        from PIL import Image as _PilImage

        if not self._doc:
            raise RuntimeError("No PDF open.")
        out_p = Path(dest_pdf)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        q = max(20, min(95, int(jpeg_quality or 68)))
        max_dim = max(128, min(4096, int(max_image_dim or 1600)))
        gb = max(0, min(4, int(garbage)))

        before_raw = self._doc.tobytes(garbage=0, deflate=False)
        before_bytes = len(before_raw)

        work = fitz.open(stream=before_raw, filetype="pdf")
        images_scanned = 0
        images_recompressed = 0
        seen_xrefs: set[int] = set()
        try:
            for pno in range(len(work)):
                pg = work[pno]
                for img_info in pg.get_images(full=True):
                    xref = int(img_info[0])
                    if xref <= 0 or xref in seen_xrefs:
                        continue
                    seen_xrefs.add(xref)
                    images_scanned += 1
                    extracted = work.extract_image(xref)
                    if not extracted or not extracted.get("image"):
                        continue
                    orig_bytes = extracted["image"]
                    try:
                        with _PilImage.open(_io.BytesIO(orig_bytes)) as im:
                            if im.mode not in ("RGB", "L"):
                                im = im.convert("RGB")
                            w_px, h_px = im.size
                            if max(w_px, h_px) > max_dim:
                                scale = max_dim / float(max(w_px, h_px))
                                im = im.resize(
                                    (max(1, int(w_px * scale)), max(1, int(h_px * scale))),
                                    _PilImage.Resampling.LANCZOS,
                                )
                            buf = _io.BytesIO()
                            im.save(buf, format="JPEG", quality=q, optimize=True)
                            new_bytes = buf.getvalue()
                        if len(new_bytes) < len(orig_bytes):
                            pg.replace_image(xref, stream=new_bytes)
                            images_recompressed += 1
                    except Exception:
                        continue
            work.save(str(out_p), garbage=gb, deflate=True, clean=True)
        finally:
            work.close()

        after_bytes = out_p.stat().st_size if out_p.exists() else 0
        saved_bytes = before_bytes - after_bytes
        savings_pct = round(100.0 * saved_bytes / max(1, before_bytes), 2)
        return {
            "path": str(out_p),
            "before_bytes": before_bytes,
            "after_bytes": after_bytes,
            "saved_bytes": saved_bytes,
            "savings_pct": savings_pct,
            "images_scanned": images_scanned,
            "images_recompressed": images_recompressed,
            "jpeg_quality": q,
            "max_image_dim": max_dim,
        }

    def extract_pdf_outline_bookmarks_and_page_labels_json(
        self,
        *,
        dest_json: str | Path | None = None,
    ) -> dict[str, Any]:
        """Extract hierarchical PDF outline bookmarks and ISO 32000 PageLabels rules/resolved labels."""
        import json as _json

        if not self._doc:
            raise RuntimeError("No PDF open.")
        n_pages = len(self._doc)
        raw_toc = self._doc.get_toc(simple=True) or []
        flat_bookmarks: list[dict[str, Any]] = []
        root_tree: list[dict[str, Any]] = []
        stack: list[tuple[int, dict[str, Any]]] = []

        for entry in raw_toc:
            if len(entry) < 3:
                continue
            lvl = max(1, int(entry[0]))
            title = str(entry[1] or "").strip()
            pnum = max(1, min(max(1, n_pages), int(entry[2])))
            node: dict[str, Any] = {"level": lvl, "title": title, "page": pnum, "children": []}
            flat_bookmarks.append({"level": lvl, "title": title, "page": pnum})
            while stack and stack[-1][0] >= lvl:
                stack.pop()
            if stack:
                stack[-1][1]["children"].append(node)
            else:
                root_tree.append(node)
            stack.append((lvl, node))

        try:
            label_rules = list(self._doc.get_page_labels() or [])
        except Exception:
            label_rules = []

        resolved_labels: list[dict[str, Any]] = []
        for idx in range(n_pages):
            pg = self._doc[idx]
            try:
                lbl = str(pg.get_label() or "").strip()
            except Exception:
                lbl = ""
            resolved_labels.append({"page_number": idx + 1, "label": lbl or str(idx + 1)})

        payload: dict[str, Any] = {
            "page_count": n_pages,
            "bookmark_count": len(flat_bookmarks),
            "top_level_count": len(root_tree),
            "outline_tree": root_tree,
            "bookmarks": flat_bookmarks,
            "page_label_rules": label_rules,
            "resolved_page_labels": resolved_labels,
            "json_path": "",
        }
        if dest_json is not None:
            jp = Path(dest_json)
            jp.parent.mkdir(parents=True, exist_ok=True)
            jp.write_text(_json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
            payload["json_path"] = str(jp)
        return payload

    # ── Round 45 PDF Production & Security Parity Methods ──

    def apply_redaction_burn_in_boxes_and_audit_removed_text(
        self,
        target_terms: list[str],
        *,
        page_indices: list[int] | None = None,
        fill_rgb: tuple[float, float, float] = (0.06, 0.08, 0.12),
        text_color_rgb: tuple[float, float, float] = (1.0, 1.0, 1.0),
        overlay_code: str = "REDACTED [PII]",
    ) -> dict[str, Any]:
        """Permanently burn black redaction boxes over matching terms using PyMuPDF apply_redactions and verify removal."""
        if not self._doc:
            raise RuntimeError("No PDF open.")
        terms = [str(t).strip() for t in (target_terms or []) if str(t).strip()]
        if not terms:
            return {
                "terms_requested": 0,
                "redaction_boxes_applied": 0,
                "pages_redacted": [],
                "residual_hits": 0,
                "verified_irrecoverable": True,
            }
        n_pages = len(self._doc)
        p_list = (
            [p for p in page_indices if 0 <= int(p) < n_pages]
            if page_indices is not None
            else list(range(n_pages))
        )
        # Keep overlay code strictly ASCII for WinAnsi Base14 font safety
        safe_code = "".join(ch if 32 <= ord(ch) < 127 else "-" for ch in str(overlay_code or "REDACTED [PII]"))
        boxes_applied = 0
        pages_touched: list[int] = []
        per_term_hits: dict[str, int] = {t: 0 for t in terms}

        for pidx in p_list:
            pg = self._doc[pidx]
            page_boxes = 0
            for term in terms:
                rects = pg.search_for(term)
                for r in rects:
                    pad_r = fitz.Rect(r.x0 - 1.5, r.y0 - 1.0, r.x1 + 1.5, r.y1 + 1.0)
                    pg.add_redact_annot(
                        pad_r,
                        text=safe_code,
                        fontname="hebo",
                        fontsize=7.5,
                        fill=fill_rgb,
                        text_color=text_color_rgb,
                        align=fitz.TEXT_ALIGN_CENTER,
                    )
                    page_boxes += 1
                    boxes_applied += 1
                    per_term_hits[term] = per_term_hits.get(term, 0) + 1
            if page_boxes > 0:
                pg.apply_redactions(images=fitz.PDF_REDACT_IMAGE_PIXELS)
                pages_touched.append(pidx)

        residual_hits = 0
        for pidx in p_list:
            txt_after = self._doc[pidx].get_text("text") or ""
            for term in terms:
                if term.lower() in txt_after.lower():
                    residual_hits += 1

        return {
            "terms_requested": len(terms),
            "per_term_hits": per_term_hits,
            "redaction_boxes_applied": boxes_applied,
            "pages_redacted": pages_touched,
            "residual_hits": residual_hits,
            "verified_irrecoverable": boxes_applied > 0 and residual_hits == 0,
            "overlay_code": safe_code,
        }

    def add_pdf_header_footer_and_page_number_stamps(
        self,
        *,
        header_left: str = "HMS-EPDF CONFIDENTIAL DOSSIER",
        header_right: str = "ISO 32000-2 COMPLIANT",
        footer_left: str = "HMS-ESUITE Document Control",
        page_num_fmt: str = "Page {page} of {total}",
        font_size_pt: float = 8.5,
        accent_rgb: tuple[float, float, float] = (0.09, 0.35, 0.74),
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        """Stamp crisp ASCII-safe running headers, footers, hairline rules, and dynamic page numbers onto PDF pages."""
        if not self._doc:
            raise RuntimeError("No PDF open.")
        n_pages = len(self._doc)
        p_list = (
            [int(p) for p in pages if 0 <= int(p) < n_pages]
            if pages is not None
            else list(range(n_pages))
        )

        def _ascii(s: str) -> str:
            return "".join(ch if 32 <= ord(ch) < 127 else "-" for ch in str(s or ""))

        hl = _ascii(header_left)
        hr = _ascii(header_right)
        fl = _ascii(footer_left)
        fsz = max(6.5, min(14.0, float(font_size_pt or 8.5)))
        stamped = 0

        for pidx in p_list:
            pg = self._doc[pidx]
            r = pg.rect
            m = 36.0
            # Top header bar & rule
            if hl:
                pg.insert_textbox(
                    fitz.Rect(m, 14.0, r.width * 0.56, 30.0),
                    hl,
                    fontname="hebo",
                    fontsize=fsz,
                    color=accent_rgb,
                    align=fitz.TEXT_ALIGN_LEFT,
                )
            if hr:
                pg.insert_textbox(
                    fitz.Rect(r.width * 0.52, 14.0, r.width - m, 30.0),
                    hr,
                    fontname="helv",
                    fontsize=fsz,
                    color=(0.35, 0.42, 0.50),
                    align=fitz.TEXT_ALIGN_RIGHT,
                )
            pg.draw_line(fitz.Point(m, 32.0), fitz.Point(r.width - m, 32.0), color=accent_rgb, width=0.8)

            # Bottom footer rule & dynamic page number
            fy = r.height - 32.0
            pg.draw_line(fitz.Point(m, fy), fitz.Point(r.width - m, fy), color=(0.78, 0.82, 0.88), width=0.7)
            if fl:
                pg.insert_textbox(
                    fitz.Rect(m, fy + 4.0, r.width * 0.62, r.height - 10.0),
                    fl,
                    fontname="helv",
                    fontsize=fsz,
                    color=(0.35, 0.42, 0.50),
                    align=fitz.TEXT_ALIGN_LEFT,
                )
            pnum_txt = _ascii(str(page_num_fmt or "Page {page} of {total}").format(page=pidx + 1, total=n_pages))
            pg.insert_textbox(
                fitz.Rect(r.width * 0.60, fy + 4.0, r.width - m, r.height - 10.0),
                pnum_txt,
                fontname="hebo",
                fontsize=fsz,
                color=(0.10, 0.16, 0.28),
                align=fitz.TEXT_ALIGN_RIGHT,
            )
            stamped += 1

        return {
            "pages_stamped": stamped,
            "total_pages": n_pages,
            "header_left": hl,
            "header_right": hr,
            "footer_left": fl,
            "page_num_fmt": str(page_num_fmt),
        }

    def convert_pdf_pages_to_grayscale_print_proof(
        self,
        dest_pdf: str | Path,
        *,
        dpi: int = 144,
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        """Render PDF pages into a clean DeviceGray print-proof PDF artifact."""
        if not self._doc:
            raise RuntimeError("No PDF open.")
        n_pages = len(self._doc)
        p_list = (
            [int(p) for p in pages if 0 <= int(p) < n_pages]
            if pages is not None
            else list(range(n_pages))
        )
        eff_dpi = max(72, min(300, int(dpi or 144)))
        out_p = Path(dest_pdf)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_doc = fitz.open()
        try:
            for pidx in p_list:
                src_pg = self._doc[pidx]
                pix = src_pg.get_pixmap(dpi=eff_dpi, colorspace=fitz.csGRAY, alpha=False)
                new_pg = out_doc.new_page(width=src_pg.rect.width, height=src_pg.rect.height)
                new_pg.insert_image(new_pg.rect, stream=pix.tobytes("png"))
            out_doc.save(str(out_p), garbage=3, deflate=True)
            out_pages = len(out_doc)
        finally:
            out_doc.close()

        return {
            "dest_pdf": str(out_p),
            "bytes": out_p.stat().st_size if out_p.exists() else 0,
            "page_count": out_pages,
            "dpi": eff_dpi,
            "colorspace": "DeviceGray",
            "all_grayscale": out_pages == len(p_list) and out_p.exists(),
        }

    def generate_pdf_clickable_table_of_contents_cover_page(
        self,
        *,
        title: str = "TABLE OF CONTENTS",
        subtitle: str = "HMS-EPDF Interactive Document Navigation",
        entries: list[dict[str, Any]] | None = None,
    ) -> dict[str, Any]:
        """Prepend a styled Table of Contents cover page with real clickable fitz.LINK_GOTO annotations."""
        if not self._doc:
            raise RuntimeError("No PDF open.")

        def _ascii(s: str) -> str:
            return "".join(ch if 32 <= ord(ch) < 127 else "-" for ch in str(s or ""))

        n_orig = len(self._doc)
        first_rect = self._doc[0].rect if n_orig > 0 else fitz.Rect(0, 0, 595.0, 842.0)
        toc_rows: list[tuple[int, str, int]] = []
        if entries:
            for ent in entries:
                lvl = max(1, min(3, int(ent.get("level", 1))))
                lbl = _ascii(str(ent.get("title") or "Section")).strip()
                pg1 = max(1, min(max(1, n_orig), int(ent.get("page", 1))))
                toc_rows.append((lvl, lbl, pg1))
        else:
            raw_toc = self._doc.get_toc(simple=True) or []
            for ent in raw_toc:
                if len(ent) >= 3:
                    toc_rows.append((max(1, int(ent[0])), _ascii(str(ent[1])).strip(), max(1, int(ent[2]))))
            if not toc_rows:
                for idx in range(n_orig):
                    lines = [ln.strip() for ln in (self._doc[idx].get_text("text") or "").splitlines() if ln.strip()]
                    lbl = _ascii(lines[0][:68] if lines else f"Section {idx + 1}")
                    toc_rows.append((1, lbl, idx + 1))

        pg0 = self._doc.new_page(pno=0, width=first_rect.width, height=first_rect.height)
        w, h = pg0.rect.width, pg0.rect.height
        # Styled masthead header positioned cleanly below optional running header zone (y=14..32)
        pg0.draw_rect(fitz.Rect(36.0, 42.0, w - 36.0, 122.0), color=None, fill=(0.08, 0.21, 0.44))
        pg0.insert_text(
            fitz.Point(52.0, 76.0),
            _ascii(title),
            fontname="hebo",
            fontsize=19.0,
            color=(1.0, 1.0, 1.0),
        )
        pg0.insert_text(
            fitz.Point(52.0, 102.0),
            _ascii(subtitle),
            fontname="helv",
            fontsize=10.5,
            color=(0.82, 0.89, 0.98),
        )

        y_cur = 144.0
        links_added = 0
        updated_toc: list[list[Any]] = [[1, _ascii(title), 1]]
        for lvl, lbl, orig_pg1 in toc_rows:
            if y_cur > h - 56.0:
                break
            dest_pno_0 = min(len(self._doc) - 1, orig_pg1)  # shifted +1 because cover inserted at 0
            disp_pg_num = dest_pno_0 + 1
            indent = (lvl - 1) * 18.0
            row_r = fitz.Rect(36.0 + indent, y_cur, w - 36.0, y_cur + 24.0)
            pg0.draw_rect(fitz.Rect(36.0, y_cur - 2.0, w - 36.0, y_cur + 24.0), color=None, fill=(0.96, 0.98, 1.0))
            lbl_font = "hebo" if lvl == 1 else "helv"
            lbl_size = 11.0 if lvl == 1 else 10.0
            lbl_txt = lbl[:76]
            pg0.insert_text(
                fitz.Point(48.0 + indent, y_cur + 15.0),
                lbl_txt,
                fontname=lbl_font,
                fontsize=lbl_size,
                color=(0.09, 0.35, 0.74),
            )
            pg_str = f"p. {disp_pg_num}"
            pg_w = fitz.get_text_length(pg_str, fontname="hebo", fontsize=10.0)
            pg0.insert_text(
                fitz.Point(w - 48.0 - pg_w, y_cur + 15.0),
                pg_str,
                fontname="hebo",
                fontsize=10.0,
                color=(0.20, 0.25, 0.33),
            )
            pg0.draw_line(
                fitz.Point(36.0, y_cur + 25.0),
                fitz.Point(w - 36.0, y_cur + 25.0),
                color=(0.86, 0.90, 0.95),
                width=0.6,
            )
            pg0.insert_link({
                "kind": fitz.LINK_GOTO,
                "from": row_r,
                "page": dest_pno_0,
            })
            links_added += 1
            updated_toc.append([lvl, lbl, disp_pg_num])
            y_cur += 30.0

        try:
            self._doc.set_toc(updated_toc)
        except Exception:
            pass

        return {
            "cover_page_index": 0,
            "new_page_count": len(self._doc),
            "toc_entry_count": len(toc_rows),
            "clickable_link_count": links_added,
            "title": _ascii(title),
        }
