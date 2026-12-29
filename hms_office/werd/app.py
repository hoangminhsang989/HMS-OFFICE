"""HMS-WERD desktop word processor (Microsoft Word replacement)."""

from __future__ import annotations

from bisect import bisect_right
import datetime as _dt
import html
from html import unescape
import json
import os
from collections.abc import Callable
from pathlib import Path
import re
from typing import Any
from urllib.parse import unquote

from PySide6.QtCore import QBuffer, QByteArray, QEvent, QIODevice, QMimeData, QPoint, QRectF, Qt, QTimer, QUrl
from PySide6.QtGui import (
    QPageLayout,
    QColor,
    QDesktopServices,
    QDropEvent,
    QFont,
    QImage,
    QKeySequence,
    QPainter,
    QPageSize,
    QPen,
    QPixmap,
    QShortcut,
    QTextBlock,
    QTextBlockFormat,
    QTextCharFormat,
    QTextCursor,
    QTextDocument,
    QTextDocumentFragment,
    QTextFrameFormat,
    QTextImageFormat,
    QTextListFormat,
    QTextOption,
    QTextTable,
    QTextTableCellFormat,
    QTextTableFormat,
)
from PySide6.QtPrintSupport import QPrinter
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QSplitter,
    QTextEdit,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

import hms_office_core
from hms_office.common.backstage import BackstageTemplateDef
from hms_office.common.base_window import OfficeAppMainWindow
from hms_office.common.i18n import get_suite_language, tr
from hms_office.common.printing import PrintPages
from hms_office.common.ribbon import RibbonCommandDef, RibbonGroupDef, RibbonTabDef
from hms_office.common.ribbon_helpers import mount_group_top_combos
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.common.safe_files import UserFileError, write_text_file
from hms_office.common.theme import ui_font
from hms_office.werd import extras, marks
from hms_office.werd.doc_bridge import (
    COMMENT_IDS,
    ENDNOTE_REF,
    FOOTNOTE_REF,
    REVISION_LOOK,
    STYLE_FONT_PT,
    all_paragraphs,
    blocks_text,
    model_to_qtextdocument,
    note_marker,
    qtextdocument_to_model,
)
from hms_office.werd.extras import WerdExtras
from hms_office.werd.losses import LOSSES, rtf_file_losses, rtf_losses
from hms_office.werd.printing import DocumentPages, PageCount, Pages
from hms_office.common.forms import read_records
from hms_office.common.text_files import read_text, write_text
from hms_office.werd.rulers import WerdHorizontalRuler, WerdVerticalRuler


class _WatermarkPaperFrame(QFrame):
    """Paginated paper sheet that optionally paints a diagonal Word-style watermark."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.watermark_text: str = ""

    def paintEvent(self, event: object) -> None:
        super().paintEvent(event)  # type: ignore[misc]
        if not self.watermark_text:
            return
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.setPen(QColor(148, 163, 184, 72))
        f = QFont("Segoe UI", 48, QFont.Weight.Bold)
        p.setFont(f)
        p.translate(self.width() * 0.5, self.height() * 0.48)
        p.rotate(-35.0)
        p.drawText(QRectF(-340, -60, 680, 120), Qt.AlignmentFlag.AlignCenter, self.watermark_text)
        p.end()


WORD_FILES = (".docx", ".dotx", ".docm", ".dotm")
DEFAULT_PAGE_SETUP: dict[str, Any] = {
    "width_twips": 11906,
    "height_twips": 16838,
    "margin_top_twips": 1440,
    "margin_bottom_twips": 1440,
    "margin_left_twips": 1440,
    "margin_right_twips": 1440,
    "landscape": False,
    "columns": 1,
    "column_line_between": False,
    "page_border_color": "",
    "page_border_sz": 12,
    "page_number_start": 0,
    "gutter_twips": 0,
    "line_numbering": False,
    "line_num_count_by": 1,
    "line_num_restart": "newPage",
}

PICTURE_FILES = {".png", ".jpg", ".jpeg", ".bmp", ".gif"}
# Paragraph properties that belong to one place of the text and not to a paragraph that is split off:
# bookmark, drop cap, caption, equation, section break with its page size, comments
ONE_PLACE = (4, 16, 22, 34, 145, 146, 147, 148, 149, 191, 193)


def fill_text(text: str, record: dict[str, str]) -> str:
    for name, value in record.items():
        text = text.replace(f"{{{{{name}}}}}", value)
    return text


def fill_runs(runs: list[dict[str, Any]], record: dict[str, str]) -> None:
    """Put the values of ``record`` into the fields {{Name}} of a paragraph, also of fields cut in several runs."""
    for name, value in record.items():
        field = f"{{{{{name}}}}}"
        while (at := "".join(str(r.get("text") or "") for r in runs).find(field)) >= 0:
            end, pos, new = at + len(field), 0, value
            for run in runs:
                text = str(run.get("text") or "")
                a, b = max(at - pos, 0), min(end - pos, len(text))
                pos += len(text)
                if a < b:
                    run["text"], new = text[:a] + new + text[b:], ""
            if field in value:
                break


def all_tables(blocks: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Return the tables of a model, inner ones first."""
    out: list[dict[str, Any]] = []
    for blk in blocks:
        if blk.get("kind") == "table":
            for cell in (cell for row in blk.get("rows") or [] for cell in row):
                out += all_tables(cell.get("blocks") or [])
            out.append(blk)
    return out


def _drop_props(bf: QTextBlockFormat, numbers: tuple[int, ...]) -> None:
    for n in numbers:
        bf.clearProperty(0x100000 + n)


def _add_picture(doc: QTextDocument, img: QImage, name: str) -> str:
    """Add ``img`` to ``doc`` under a name that no other picture of the document has."""
    stem, suffix = Path(name).stem or "image", Path(name).suffix or ".png"
    # Also not one that Undo can bring back
    n, fname = 1, f"{stem}{suffix}"
    while doc.resource(QTextDocument.ResourceType.ImageResource, QUrl(f"media/{fname}")) is not None:
        n += 1
        fname = f"{stem}_{n}{suffix}"
    doc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(f"media/{fname}"), img)
    return fname


def _adopt_pictures(doc: QTextDocument, start: int, end: int) -> None:
    """Pictures that came with pasted text or a web page become pictures of the document."""
    found = []
    block = doc.findBlock(start)
    while block.isValid() and block.position() <= end:
        it = block.begin()
        while not it.atEnd():
            part = it.fragment()
            fmt = part.charFormat()
            if fmt.isImageFormat() and start <= part.position() < end and not fmt.toImageFormat().name().startswith("media/"):
                found.append((part.position(), part.length(), fmt.toImageFormat()))
            it += 1
        block = block.next()
    for position, length, fmt in found:
        url = QUrl(fmt.name())
        img = doc.resource(QTextDocument.ResourceType.ImageResource, url if url.scheme() else doc.baseUrl().resolved(url))
        if isinstance(img, (QByteArray, bytes)):
            img = QImage.fromData(img)
        elif isinstance(img, QPixmap):
            img = img.toImage()
        if not isinstance(img, QImage) or img.isNull():
            continue
        fmt.setName(f"media/{_add_picture(doc, img, 'image.png')}")
        if fmt.width() <= 0:
            width = min(480.0, float(img.width()))
            fmt.setWidth(width)
            fmt.setHeight(width * img.height() / max(1, img.width()))
        cur = QTextCursor(doc)
        cur.setPosition(position)
        cur.setPosition(position + length, QTextCursor.MoveMode.KeepAnchor)
        cur.setCharFormat(fmt)


class _WerdTextEdit(QTextEdit):
    """QTextEdit subclass painting Word 16 paragraph borders, bookmarks, line numbers, Drop Cap & TOC markers."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.line_numbering: bool = False
        self.line_num_count_by: int = 1

    def canInsertFromMimeData(self, source: QMimeData) -> bool:
        return source.hasImage() or super().canInsertFromMimeData(source)

    def insertFromMimeData(self, source: QMimeData) -> None:
        if self.isReadOnly():
            return
        pictures = [Path(u.toLocalFile()) for u in source.urls() if Path(u.toLocalFile()).suffix.lower() in PICTURE_FILES]
        if pictures:
            for path in pictures:
                self.insert_picture(QImage(str(path)), path.name)
        elif source.hasImage() and not source.hasText() and not source.hasHtml():
            self.insert_picture(QImage(source.imageData()), "image.png")
        else:
            start = self.textCursor().selectionStart()
            super().insertFromMimeData(source)
            _adopt_pictures(self.document(), start, self.textCursor().position())

    def createMimeDataFromSelection(self) -> QMimeData:
        mime = super().createMimeDataFromSelection()
        html = self.with_pictures(mime.html())
        if html == mime.html():
            return mime
        copied = QMimeData()
        copied.setText(mime.text())
        copied.setHtml(html)
        return copied

    def with_pictures(self, html: str) -> str:
        """Put the pictures of the document into the HTML text itself."""

        def embed(found: re.Match[str]) -> str:
            name = unquote(unescape(found.group(1)))
            img = self.document().resource(QTextDocument.ResourceType.ImageResource, QUrl(name))
            data = QByteArray()
            buffer = QBuffer(data)
            buffer.open(QIODevice.OpenModeFlag.WriteOnly)
            if not isinstance(img, QImage) or not img.save(buffer, "PNG"):
                return found.group()
            return f'src="data:image/png;base64,{bytes(data.toBase64()).decode("ascii")}"'

        return re.sub(r'src="(media/[^"]*)"', embed, html)

    def _is_for_window(self, event: QDropEvent) -> bool:
        """A document that is dropped here is opened by the window."""
        files = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        return bool(files) and Path(files[0]).suffix.lower() not in PICTURE_FILES

    def dragEnterEvent(self, event: QDropEvent) -> None:
        event.ignore() if self._is_for_window(event) else super().dragEnterEvent(event)

    def dragMoveEvent(self, event: QDropEvent) -> None:
        event.ignore() if self._is_for_window(event) else super().dragMoveEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        event.ignore() if self._is_for_window(event) else super().dropEvent(event)

    def insert_picture(self, img: QImage, name: str) -> str:
        """Insert ``img`` at the cursor under a name that no other picture of the document has."""
        if img.isNull():
            return ""
        fname = _add_picture(self.document(), img, name)
        width = min(480.0, float(img.width()))
        fmt = QTextImageFormat()
        fmt.setName(f"media/{fname}")
        fmt.setWidth(width)
        fmt.setHeight(width * (img.height() / max(1, img.width())))
        self.textCursor().insertImage(fmt)
        return fname

    def paintEvent(self, event: object) -> None:
        super().paintEvent(event)  # type: ignore[misc]
        doc = self.document()
        layout = doc.documentLayout()
        if layout is None:
            return
        vp = self.viewport()
        off_x = self.horizontalScrollBar().value()
        off_y = self.verticalScrollBar().value()
        p = QPainter(vp)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        blk = doc.begin()
        line_no = 0
        count_by = max(1, int(self.line_num_count_by or 1))
        while blk.isValid():
            # Never draw margin line numbers inside table cells (matches Microsoft Word 16)
            if QTextCursor(blk).currentTable() is not None:
                blk = blk.next()
                continue
            bf = blk.blockFormat()
            bm = str(bf.property(0x100000 + 4) or "").strip()
            dc_lines = int(bf.property(0x100000 + 16) or 0)
            is_toc = bool(bf.property(0x100000 + 18))
            show_ln = self.line_numbering and not bf.property(0x100000 + 46)
            if bm or dc_lines >= 2 or is_toc or show_ln:
                br = layout.blockBoundingRect(blk).translated(-off_x, -off_y)
                if br.bottom() >= 0 and br.top() <= vp.height():
                    if show_ln:
                        p.setPen(QColor("#94A3B8"))
                        p.setFont(QFont("Segoe UI", 8))
                        for at, line in enumerate(marks.text_lines(blk), line_no + 1):
                            if at % count_by == 0:
                                row = QRectF(0.0, br.top() + line.y(), max(20.0, br.left() - 8.0), line.height())
                                p.drawText(row, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, str(at))
                    if is_toc:
                        p.setPen(QPen(QColor("#185ABD"), 2.0))
                        tx_bar = max(2.0, br.left() - 5.0)
                        p.drawLine(QPoint(int(tx_bar), int(br.top() + 2)), QPoint(int(tx_bar), int(br.bottom() - 2)))
                    if dc_lines >= 2 and blk.text().strip():
                        # Non-overlapping Drop Cap pill at right margin edge
                        pill = QRectF(max(br.left() + 40.0, vp.width() - 46.0), br.top() + 2.0, 40.0, 17.0)
                        p.setPen(QPen(QColor("#185ABD"), 1.0))
                        p.setBrush(QColor("#EFF6FF"))
                        p.drawRoundedRect(pill, 3.0, 3.0)
                        p.setPen(QColor("#185ABD"))
                        p.setFont(QFont("Segoe UI", 7, QFont.Weight.Bold))
                        p.drawText(pill, Qt.AlignmentFlag.AlignCenter, f"DC·{dc_lines}")
                    if bm:
                        # Authentic Word 16 bookmark left-edge bracket marker (never overlaps paragraph text)
                        p.setPen(QPen(QColor("#185ABD"), 2.0))
                        bx = max(1.0, br.left() - 6.0)
                        top_y, bot_y = br.top() + 2.0, min(br.bottom() - 2.0, br.top() + 20.0)
                        p.drawLine(QPoint(int(bx + 4), int(top_y)), QPoint(int(bx), int(top_y)))
                        p.drawLine(QPoint(int(bx), int(top_y)), QPoint(int(bx), int(bot_y)))
                        p.drawLine(QPoint(int(bx), int(bot_y)), QPoint(int(bx + 4), int(bot_y)))
            if show_ln:
                line_no += max(1, blk.layout().lineCount())
            blk = blk.next()
        p.translate(-off_x, -off_y)
        seen = QRectF(vp.rect()).translated(off_x, off_y)
        found = marks.Marked(doc)
        marks.paint_leaders(p, doc, found, seen)
        marks.paint_borders(p, doc, found, seen)
        marks.paint_hidden(p, doc, self.cursorForPosition(QPoint(0, 0)).block(), seen)
        p.end()


class WerdMainWindow(WerdExtras, OfficeAppMainWindow):
    """HMS-EDOC main window with paginated editor, styles, tables, mail merge & LAN co-edit."""

    def __init__(self, runtime_paths: SuiteRuntimePaths | None = None) -> None:
        lang = get_suite_language(runtime_paths)
        tabs, qat = self.build_ribbon_defs(lang)
        super().__init__(
            "edoc",
            tabs,
            qat_commands=qat,
            templates=self.build_templates(lang),
            runtime_paths=runtime_paths,
        )

        self._page_setup: dict[str, Any] = dict(DEFAULT_PAGE_SETUP)
        self._different_first_page = False
        self._first_header_text = ""
        self._first_footer_text = ""
        self._different_odd_even = False
        self._even_header_text = ""
        self._even_footer_text = ""
        self._comments: list[dict[str, Any]] = []
        self._footnotes: list[dict[str, Any]] = []
        self._endnotes: list[dict[str, Any]] = []
        # The Word file that was opened and the model that the editor made of it. When it is saved, all that
        # did not change is taken from the file, because the editor does not know everything in it.
        self._original: bytes | None = None
        self._original_model: dict[str, Any] = {}
        self._text_encoding = "utf-8"
        self._footnote_num_fmt: str = ""
        self._doc_props: dict[str, str] = {
            "doc_title": "",
            "doc_author": "",
            "doc_subject": "",
            "doc_keywords": "",
        }
        self._custom_props: dict[str, str] = {}
        self._track_changes = False
        self._read_only_protection = False
        self._mirror_margins = False
        self._auto_hyphenation = False
        self._hyphenation_zone_twips = 0
        self._default_tab_stop_twips = 0
        self._print_layout = True
        self._read_mode = False
        self._show_marks = False
        self._show_rulers = True
        self._highlight_color = "#FEF08A"
        self._page_tint = "#FFFFFF"
        self._page_border_accent = False
        self._watermark_idx = 0
        self._format_painter_fmt: QTextCharFormat | None = None
        self._case_cycle = 0
        self._line_spacing_idx = 0
        self._suppress_change_signal = False
        self._merge_rows: list[dict[str, str]] = []
        self._merge_fields: list[str] = []
        self._lan_broadcast_timer_pending = False

        self._cur_style = "Normal"
        self._stats_timer = QTimer(self)
        self._stats_timer.setSingleShot(True)
        self._stats_timer.setInterval(300)
        self._stats_timer.timeout.connect(self._refresh_stats)
        # Where the pages start, or nothing while that is not known
        self._page_starts: list[int] = []
        self._page_count: PageCount | None = None
        self._pages_timer = QTimer(self)
        self._pages_timer.setSingleShot(True)
        self._pages_timer.timeout.connect(self._count_pages_aside)
        # What a file cannot keep is said once for each document
        self._loss_accepted = False
        self._save_elsewhere = False
        self._writing_recovery = False
        self._rtf_losses: list[str] = []
        self._build_workspace()
        self.backstage.print_page.set_choices(own_margins=True)
        self._install_werd_shortcuts()
        self.ribbon.command_triggered.connect(self._on_command)
        self.ribbon.command_toggled.connect(self._on_toggled)
        self.status_metrics_clicked.connect(lambda: self._on_command("werd.word_count"))
        self._mount_ribbon_font_controls()
        self._install_status_views(lang)
        self.apply_office_theme(self._theme_name)
        self._refresh_stats()

    def build_templates(self, lang: str) -> tuple[BackstageTemplateDef, ...]:
        return (
            BackstageTemplateDef("blank", tr("Văn bản trống", "Blank Document", "빈 문서", lang=lang), tr("Trang trắng A4 tiêu chuẩn", "Standard A4 white page", "표준 A4 빈 페이지", lang=lang)),
            BackstageTemplateDef("report", tr("Báo cáo công việc", "Work Report", "업무 보고서", lang=lang), tr("Có sẵn Tiêu đề, Mục 1-2 và Bảng tóm tắt", "Pre-styled headings and summary table", "제목, 섹션 및 요약 표 포함", lang=lang)),
            BackstageTemplateDef("letter", tr("Công văn / Thư mời", "Official Letter", "공문 / 초대장", lang=lang), tr("Định dạng quốc hiệu, tiêu ngữ và phần ký tên", "Formal header and signature block", "공식 헤더 및 서명 블록", lang=lang)),
        )

    def build_ribbon_defs(self, lang: str) -> tuple[tuple[RibbonTabDef, ...], tuple[RibbonCommandDef, ...]]:
        tabs = (
            RibbonTabDef(
                "home",
                tr("Trang chủ", "Home", "홈", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Bảng tạm", "Clipboard", "클립보드", lang=lang),
                        (
                            RibbonCommandDef("werd.paste", tr("Dán", "Paste", "붙여넣기", lang=lang), "paste", large=True),
                            RibbonCommandDef("werd.cut", tr("Cắt", "Cut", "잘라내기", lang=lang), "cut"),
                            RibbonCommandDef("werd.copy", tr("Sao chép", "Copy", "복사", lang=lang), "copy"),
                            RibbonCommandDef("werd.format_painter", tr("Chép ĐD", "Painter", "서식 복사", lang=lang), "format_painter", tooltip=tr("Sao chép định dạng", "Format Painter", "서식 복사", lang=lang), checkable=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Phông chữ", "Font", "글꼴", lang=lang),
                        (
                            RibbonCommandDef("werd.bold", "", "bold", tooltip=tr("Đậm (Ctrl+B)", "Bold (Ctrl+B)", "굵게 (Ctrl+B)", lang=lang), checkable=True),
                            RibbonCommandDef("werd.italic", "", "italic", tooltip=tr("Nghiêng (Ctrl+I)", "Italic (Ctrl+I)", "기울임꼴 (Ctrl+I)", lang=lang), checkable=True),
                            RibbonCommandDef("werd.underline", "", "underline", tooltip=tr("Gạch chân (Ctrl+U)", "Underline (Ctrl+U)", "밑줄 (Ctrl+U)", lang=lang), checkable=True),
                            RibbonCommandDef("werd.strike", "", "strikethrough", tooltip=tr("Gạch ngang", "Strikethrough", "취소선", lang=lang), checkable=True),
                            RibbonCommandDef("werd.sub", "", "subscript", tooltip=tr("Chỉ số dưới", "Subscript", "아래 첨자", lang=lang), checkable=True),
                            RibbonCommandDef("werd.sup", "", "superscript", tooltip=tr("Chỉ số trên", "Superscript", "위 첨자", lang=lang), checkable=True),
                            RibbonCommandDef("werd.change_case", "", "change_case", tooltip=tr("Đổi HOA/thường", "Change Case", "대/소문자 변경", lang=lang)),
                            RibbonCommandDef("werd.clear_fmt", "", "clear_format", tooltip=tr("Xóa định dạng (Ctrl+Space)", "Clear Formatting (Ctrl+Space)", "서식 지우기 (Ctrl+Space)", lang=lang)),
                            RibbonCommandDef("werd.font_color", "", "font_color", tooltip=tr("Màu chữ", "Font Color", "글꼴 색", lang=lang)),
                            RibbonCommandDef("werd.highlight", "", "highlight", tooltip=tr("Tô sáng", "Text Highlight", "텍스트 강조 색", lang=lang)),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Đoạn văn", "Paragraph", "단락", lang=lang),
                        (
                            RibbonCommandDef("werd.bullets", "", "bullets", tooltip=tr("Danh sách hoa thị", "Bullets", "글머리 기호", lang=lang)),
                            RibbonCommandDef("werd.numbering", "", "numbering", tooltip=tr("Danh sách đánh số", "Numbering", "번호 매기기", lang=lang)),
                            RibbonCommandDef("werd.indent_dec", "", "indent_dec", tooltip=tr("Giảm thụt lề", "Decrease Indent", "내어쓰기", lang=lang)),
                            RibbonCommandDef("werd.indent_inc", "", "indent_inc", tooltip=tr("Tăng thụt lề", "Increase Indent", "들여쓰기 늘림", lang=lang)),
                            RibbonCommandDef("werd.sort_paras", "", "sort_az", tooltip=tr("Sắp xếp đoạn (A→Z)", "Sort Paragraphs (A→Z)", "단락 정렬 (A→Z)", lang=lang)),
                            RibbonCommandDef("werd.show_marks", "", "pilcrow", tooltip=tr("Hiện/Ẩn ký tự định dạng (Ctrl+Shift+8)", "Show/Hide Formatting Marks (Ctrl+Shift+8)", "편집 기호 표시/숨기기 (Ctrl+Shift+8)", lang=lang), checkable=True),
                            RibbonCommandDef("werd.align_left", "", "align_left", tooltip=tr("Căn trái (Ctrl+L)", "Align Left (Ctrl+L)", "왼쪽 맞춤 (Ctrl+L)", lang=lang)),
                            RibbonCommandDef("werd.align_center", "", "align_center", tooltip=tr("Căn giữa (Ctrl+E)", "Center (Ctrl+E)", "가운데 맞춤 (Ctrl+E)", lang=lang)),
                            RibbonCommandDef("werd.align_right", "", "align_right", tooltip=tr("Căn phải (Ctrl+R)", "Align Right (Ctrl+R)", "오른쪽 맞춤 (Ctrl+R)", lang=lang)),
                            RibbonCommandDef("werd.align_justify", "", "align_justify", tooltip=tr("Căn đều (Ctrl+J)", "Justify (Ctrl+J)", "양쪽 맞춤 (Ctrl+J)", lang=lang)),
                            RibbonCommandDef("werd.line_spacing", "", "line_spacing", tooltip=tr("Giãn dòng 1.0–2.0x", "Line Spacing 1.0–2.0x", "줄 간격 1.0–2.0x", lang=lang)),
                            RibbonCommandDef("werd.para_shading", "", "para_shading", tooltip=tr("Tô nền đoạn", "Paragraph Shading", "단락 음영", lang=lang)),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Kiểu chữ", "Styles", "스타일", lang=lang),
                        (
                            RibbonCommandDef("werd.style_normal", tr("Thường", "Normal", "표준", lang=lang), "style_normal"),
                            RibbonCommandDef("werd.style_title", tr("Tiêu đề", "Title", "제목", lang=lang), "style_title"),
                            RibbonCommandDef("werd.style_h1", tr("Đầu mục 1", "Heading 1", "제목 1", lang=lang), "style_h1"),
                            RibbonCommandDef("werd.style_h2", tr("Đầu mục 2", "Heading 2", "제목 2", lang=lang), "style_h2"),
                            RibbonCommandDef("werd.style_h3", tr("Đầu mục 3", "Heading 3", "제목 3", lang=lang), "style_h3"),
                            RibbonCommandDef("werd.style_quote", tr("Trích dẫn", "Quote", "인용", lang=lang), "style_quote"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Chỉnh sửa", "Editing", "편집", lang=lang),
                        (
                            RibbonCommandDef("werd.find", tr("Tìm kiếm", "Find", "찾기", lang=lang), "find", tooltip=tr("Tìm kiếm (Ctrl+F)", "Find (Ctrl+F)", "찾기 (Ctrl+F)", lang=lang)),
                            RibbonCommandDef("werd.replace", tr("Thay thế", "Replace", "바꾸기", lang=lang), "replace", tooltip=tr("Thay thế (Ctrl+H)", "Replace (Ctrl+H)", "바꾸기 (Ctrl+H)", lang=lang)),
                            RibbonCommandDef("werd.goto_page", tr("Đi tới", "Go To", "이동", lang=lang), "go_to_page", tooltip=tr("Đi tới trang (Ctrl+G)", "Go To Page (Ctrl+G)", "페이지 이동 (Ctrl+G)", lang=lang)),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "insert",
                tr("Chèn", "Insert", "삽입", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Trang", "Pages", "페이지", lang=lang),
                        (
                            RibbonCommandDef("werd.page_break", tr("Ngắt trang", "Page Break", "페이지 나누기", lang=lang), "page_break", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Bảng & Ảnh", "Tables & Pictures", "표 및 그림", lang=lang),
                        (
                            RibbonCommandDef("werd.insert_table", tr("Chèn Bảng", "Insert Table", "표 삽입", lang=lang), "insert_table", large=True),
                            RibbonCommandDef("werd.insert_image", tr("Chèn Ảnh", "Picture", "그림", lang=lang), "insert_image", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Liên kết", "Links", "링크", lang=lang),
                        (
                            RibbonCommandDef("werd.hyperlink", tr("Liên kết", "Link", "링크", lang=lang), "hyperlink"),
                            RibbonCommandDef("werd.bookmark", tr("Đánh dấu", "Bookmark", "책갈피", lang=lang), "bookmark"),
                            RibbonCommandDef("werd.cross_ref", tr("Tham chiếu chéo", "Cross-reference", "상호 참조", lang=lang), "cross_ref"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Nhận xét", "Comments", "메모", lang=lang),
                        (
                            RibbonCommandDef("werd.add_comment", tr("Bình luận", "Comment", "메모", lang=lang), "comment", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Đầu trang & Chân trang", "Header & Footer", "머리글 및 바닥글", lang=lang),
                        (
                            RibbonCommandDef("werd.edit_hf", tr("Đầu / Chân trang", "Header / Footer", "머리글/바닥글", lang=lang), "header_footer", large=True),
                            RibbonCommandDef("werd.page_number", tr("Số trang", "Page Number", "페이지 번호", lang=lang), "page_number", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Văn bản", "Text", "텍스트", lang=lang),
                        (
                            RibbonCommandDef("werd.drop_cap", tr("Chữ cái lớn", "Drop Cap", "첫 문자 장식", lang=lang), "drop_cap", tooltip=tr("Chữ cái đầu đoạn cao 3 dòng; bấm lại để bỏ", "Makes the first letter 3 lines tall; press again to remove", "단락 첫 글자를 3줄 높이로; 다시 누르면 해제", lang=lang)),
                            RibbonCommandDef("werd.insert_date", tr("Ngày giờ", "Date/Time", "날짜/시간", lang=lang), "calendar"),
                        ),
                    ),
                    extras.form_group(lang),
                    RibbonGroupDef(
                        tr("Ký hiệu", "Symbols", "기호", lang=lang),
                        (
                            RibbonCommandDef("werd.equation", tr("Công thức", "Equation", "수식", lang=lang), "equation", large=True),
                            RibbonCommandDef("werd.insert_symbol", tr("Ký hiệu", "Symbol", "기호", lang=lang), "symbol", large=True),
                        ),
                    ),
                ),
            ),
            extras.table_tab(lang),
            RibbonTabDef(
                "design",
                tr("Thiết kế", "Design", "디자인", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Nền trang", "Page Background", "페이지 배경", lang=lang),
                        (
                            RibbonCommandDef("werd.watermark", tr("Hình mờ", "Watermark", "워터마크", lang=lang), "watermark", large=True),
                            RibbonCommandDef("werd.page_border", tr("Viền trang", "Page Borders", "페이지 테두리", lang=lang), "page_border", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Màu giấy", "Page Color", "페이지 색", lang=lang),
                        (
                            RibbonCommandDef("werd.page_white", tr("Giấy Trắng", "White Page", "흰색 용지", lang=lang), "paper_white"),
                            RibbonCommandDef("werd.page_cream", tr("Giấy Kem", "Warm Cream", "크림색", lang=lang), "paper_cream"),
                            RibbonCommandDef("werd.page_tint", tr("Xanh dịu", "Soft Tint", "연한 파랑", lang=lang), "paper_blue"),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "layout",
                tr("Bố cục", "Layout", "레이아웃", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Thiết lập trang", "Page Setup", "페이지 설정", lang=lang),
                        (
                            RibbonCommandDef("werd.margin_normal", tr("Lề Chuẩn", "Normal Margins", "보통 여백", lang=lang), "margins", large=True),
                            RibbonCommandDef("werd.margin_narrow", tr("Lề Hẹp", "Narrow Margins", "좁은 여백", lang=lang), "margins_narrow", large=True),
                            RibbonCommandDef("werd.toggle_orient", tr("Xoay Khổ", "Orientation", "용지 방향", lang=lang), "orientation", large=True),
                            RibbonCommandDef("werd.toggle_size", "A4 / Letter", "paper_size", large=True),
                            RibbonCommandDef("werd.columns", tr("Chia 1/2 Cột", "Columns 1/2", "1/2단 나누기", lang=lang), "columns", large=True),
                            RibbonCommandDef("werd.line_numbers", tr("Số dòng", "Line Numbers", "줄 번호", lang=lang), "line_numbers", tooltip=tr("Hiện số thứ tự dòng bên lề", "Number the lines in the margin", "여백에 줄 번호 표시", lang=lang)),
                            RibbonCommandDef("werd.hyphenation", tr("Gạch nối từ", "Hyphenation", "하이픈 넣기", lang=lang), "hyphenation", tooltip=tr("Tự ngắt từ dài ở cuối dòng khi mở bằng Word", "Long words are split at line ends when opened in Word", "Word에서 열 때 줄 끝의 긴 단어를 나눔", lang=lang)),
                            RibbonCommandDef("werd.gutter", tr("Lề đóng gáy", "Gutter", "제본용 여백", lang=lang), "gutter", tooltip=tr("Chừa thêm 1,27 cm để đóng gáy", "Leaves 1.27 cm for the binding", "제본용으로 1.27cm 추가", lang=lang)),
                        ),
                    ),
                    extras.page_group(lang),
                    RibbonGroupDef(
                        tr("Thụt lề", "Indent", "들여쓰기", lang=lang),
                        (
                            RibbonCommandDef("werd.first_line", tr("Dòng đầu", "First Line", "첫 줄", lang=lang), "first_line_indent", tooltip=tr("Thụt dòng đầu đoạn 1,27 cm", "Indent the first line by 1.27 cm", "첫 줄 1.27cm 들여쓰기", lang=lang)),
                            RibbonCommandDef("werd.hanging", tr("Treo", "Hanging", "내어쓰기", lang=lang), "hanging_indent", tooltip=tr("Thụt các dòng sau dòng đầu", "Indent all lines but the first", "첫 줄 외 들여쓰기", lang=lang)),
                            RibbonCommandDef("werd.right_indent", tr("Lề phải", "Right", "오른쪽", lang=lang), "right_indent", tooltip=tr("Thụt lề phải 1,27 cm", "Indent the right side by 1.27 cm", "오른쪽 1.27cm 들여쓰기", lang=lang)),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Ngắt trang của đoạn", "Paragraph Paging", "단락 페이지 나누기", lang=lang),
                        (
                            RibbonCommandDef("werd.keep_next", tr("Đi cùng đoạn sau", "Keep with Next", "다음 단락과 함께", lang=lang), "keep_with_next"),
                            RibbonCommandDef("werd.keep_lines", tr("Không tách đoạn", "Keep Lines", "단락 유지", lang=lang), "keep_lines"),
                            RibbonCommandDef("werd.widow", tr("Tránh dòng lẻ", "Widow Control", "과부 줄 방지", lang=lang), "widow_control"),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "references",
                tr("Tham chiếu", "References", "참조", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Mục lục", "Table of Contents", "목차", lang=lang),
                        (
                            RibbonCommandDef("werd.toc_insert", tr("Chèn Mục lục", "Table of Contents", "목차 삽입", lang=lang), "toc", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Chú thích", "Footnotes", "각주", lang=lang),
                        (
                            RibbonCommandDef("werd.footnote", tr("Chèn Chú thích", "Insert Footnote", "각주 삽입", lang=lang), "footnote", large=True),
                            RibbonCommandDef("werd.endnote", tr("Chú thích cuối", "Endnote", "미주", lang=lang), "endnote", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Tên hình & Tham chiếu", "Captions", "캡션", lang=lang),
                        (
                            RibbonCommandDef("werd.caption", tr("Tên hình / bảng", "Caption", "캡션", lang=lang), "caption", large=True),
                            RibbonCommandDef("werd.cross_ref", tr("Tham chiếu chéo", "Cross-reference", "상호 참조", lang=lang), "cross_ref", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "mailings",
                tr("Trộn thư", "Mailings", "메일 병합", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Trộn thư (HMS-ECELL)", "Mail Merge (HMS-ECELL)", "메일 병합 (HMS-ECELL)", lang=lang),
                        (
                            RibbonCommandDef("werd.merge_load", tr("Nạp Excel/CSV", "Load Data", "데이터 로드", lang=lang), "merge_data", large=True),
                            RibbonCommandDef("werd.merge_insert_field", tr("Chèn Trường", "Insert Field", "필드 삽입", lang=lang), "merge_field", large=True),
                            RibbonCommandDef("werd.merge_export", tr("Xuất Trộn Thư", "Export Merged", "병합 내보내기", lang=lang), "merge_run", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "review",
                tr("Xem lại", "Review", "검토", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Kiểm tra", "Proofing", "교정", lang=lang),
                        (
                            RibbonCommandDef("werd.word_count", tr("Đếm từ", "Word Count", "단어 수", lang=lang), "word_count", large=True),
                            RibbonCommandDef("werd.doc_props", tr("Thuộc tính", "Properties", "속성", lang=lang), "properties", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Nhận xét", "Comments", "메모", lang=lang),
                        (
                            RibbonCommandDef("werd.add_comment", tr("Nhận xét mới", "New Comment", "새 메모", lang=lang), "comment", large=True),
                            RibbonCommandDef("werd.toggle_comments", tr("Khung Bình luận", "Comments Pane", "메모 창", lang=lang), "show_comments", large=True, checkable=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Theo dõi sửa đổi", "Tracking", "변경 내용 추적", lang=lang),
                        (
                            RibbonCommandDef("werd.track_changes", tr("Theo dõi sửa", "Track Changes", "변경 내용 추적", lang=lang), "track_changes", large=True, checkable=True),
                            RibbonCommandDef("werd.accept_revs", tr("Chấp nhận", "Accept", "적용", lang=lang), "accept"),
                            RibbonCommandDef("werd.reject_revs", tr("Từ chối sửa", "Reject", "거부", lang=lang), "reject"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Bảo vệ & Chia sẻ", "Protect & Share", "보호 및 공유", lang=lang),
                        (
                            RibbonCommandDef("werd.restrict_edit", tr("Khóa sửa", "Restrict Editing", "편집 제한", lang=lang), "restrict_edit", tooltip=tr("Chỉ cho đọc tài liệu; bấm lại để mở khóa", "Makes the document read-only; press again to unlock", "문서를 읽기 전용으로; 다시 누르면 해제", lang=lang), large=True),
                            RibbonCommandDef("werd.lan_share", tr("Chia sẻ LAN", "LAN Share", "LAN 공유", lang=lang), "lan_share", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "view",
                tr("Hiển thị", "View", "보기", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Chế độ xem", "Views", "보기", lang=lang),
                        (
                            RibbonCommandDef("werd.read_mode", tr("Chế độ đọc", "Read Mode", "읽기 모드", lang=lang), "read_mode", large=True, checkable=True),
                            RibbonCommandDef("werd.print_layout", tr("Bố cục in", "Print Layout", "인쇄 모양", lang=lang), "print_layout", large=True, checkable=True),
                            RibbonCommandDef("werd.web_layout", tr("Bố cục web", "Web Layout", "웹 모양", lang=lang), "web_layout", large=True, checkable=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Hiện / Ẩn", "Show", "표시", lang=lang),
                        (
                            RibbonCommandDef("werd.toggle_nav", tr("Mục lục", "Outline", "목차 창", lang=lang), "nav_pane", large=True, checkable=True),
                            RibbonCommandDef("werd.toggle_ruler", tr("Thước kẻ", "Ruler", "눈금자", lang=lang), "ruler", large=True, checkable=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Thu phóng", "Zoom", "확대/축소", lang=lang),
                        (
                            RibbonCommandDef("werd.zoom_in", tr("Phóng to", "Zoom In", "확대", lang=lang), "zoom_in"),
                            RibbonCommandDef("werd.zoom_out", tr("Thu nhỏ", "Zoom Out", "축소", lang=lang), "zoom_out"),
                            RibbonCommandDef("werd.zoom_100", tr("100 %", "100 %", "100 %", lang=lang), "zoom_100"),
                        ),
                    ),
                ),
            ),
        )
        qat = (
            RibbonCommandDef("werd.save", tr("Lưu (Ctrl+S)", "Save (Ctrl+S)", "저장 (Ctrl+S)", lang=lang), "save"),
            RibbonCommandDef("werd.undo", tr("Hoàn tác", "Undo", "실행 취소", lang=lang), "undo"),
            RibbonCommandDef("werd.redo", tr("Làm lại", "Redo", "다시 실행", lang=lang), "redo"),
            RibbonCommandDef("werd.export_pdf", tr("Xuất PDF", "Export PDF", "PDF 내보내기", lang=lang), "export_pdf"),
        )
        return tabs, qat

    def apply_language(self, lang: str, *, persist: bool = True) -> None:
        for w in (getattr(self, "font_combo", None), getattr(self, "size_combo", None)):
            if w is not None:
                w.setParent(self.content_host)
                w.hide()
        super().apply_language(lang, persist=persist)

    def _mount_ribbon_font_controls(self) -> None:
        if hasattr(self, "font_combo") and hasattr(self, "size_combo"):
            mount_group_top_combos(self.ribbon, 0, 1, (self.font_combo, self.size_combo))
        if rb := self.ribbon.button("werd.toggle_ruler"):
            rb.setChecked(self._show_rulers)
        if rm := self.ribbon.button("werd.read_mode"):
            rm.setChecked(self._read_mode)
        if pb := self.ribbon.button("werd.print_layout"):
            pb.setChecked(self._print_layout and not self._read_mode)
        if wb := self.ribbon.button("werd.web_layout"):
            wb.setChecked(not self._print_layout and not self._read_mode)
        if sm := self.ribbon.button("werd.show_marks"):
            sm.setChecked(self._show_marks)
        if hb := self.ribbon.button("werd.highlight"):
            l = self._lang
            hmenu = QMenu(hb)
            for label, hx in (
                (tr("Vàng", "Yellow", "노랑", lang=l), "#FEF08A"),
                (tr("Xanh lá", "Green", "초록", lang=l), "#BBF7D0"),
                (tr("Xanh lam", "Cyan", "하늘", lang=l), "#BAE6FD"),
                (tr("Hồng", "Pink", "분홍", lang=l), "#FBCFE8"),
                (tr("Đỏ nhạt", "Red", "연빨강", lang=l), "#FECACA"),
                (tr("Xóa tô sáng", "No Color", "색 없음", lang=l), ""),
            ):
                act = hmenu.addAction(label)
                act.triggered.connect(lambda _c=False, c=hx: self.apply_highlight_color(c))
            hb.setMenu(hmenu)
            hb.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        if lb := self.ribbon.button("werd.line_spacing"):
            l = self._lang
            lmenu = QMenu(lb)
            for lbl, pct in (("1.0x", 100.0), ("1.15x", 115.0), ("1.5x", 150.0), ("2.0x", 200.0)):
                act = lmenu.addAction(tr(f"Giãn dòng {lbl}", f"Line Spacing {lbl}", f"줄 간격 {lbl}", lang=l))
                act.triggered.connect(lambda _c=False, v=pct: self.apply_line_spacing(v))
            lmenu.addSeparator()
            for pt in (0.0, 6.0, 12.0):
                act = lmenu.addAction(tr(f"Cách trước đoạn {int(pt)}pt", f"Space Before {int(pt)}pt", f"단락 앞 간격 {int(pt)}pt", lang=l))
                act.triggered.connect(lambda _c=False, v=pt: self.apply_space_before_pt(v))
            lmenu.addSeparator()
            for pt in (0.0, 6.0, 12.0):
                act = lmenu.addAction(tr(f"Cách sau đoạn {int(pt)}pt", f"Space After {int(pt)}pt", f"단락 뒤 간격 {int(pt)}pt", lang=l))
                act.triggered.connect(lambda _c=False, v=pt: self.apply_space_after_pt(v))
            lmenu.addSeparator()
            act_fl = lmenu.addAction(tr("Thụt đầu dòng 0.5\" (First-Line)", "First-Line Indent 0.5\"", "첫 줄 들여쓰기 0.5\"", lang=l))
            act_fl.triggered.connect(lambda _c=False: self.toggle_first_line_indent())
            act_hg = lmenu.addAction(tr("Thụt treo 0.5\" (Hanging Indent)", "Hanging Indent 0.5\"", "내어쓰기 0.5\"", lang=l))
            act_hg.triggered.connect(lambda _c=False: self.toggle_hanging_indent())
            act_kn = lmenu.addAction(tr("Giữ cùng đoạn tiếp theo (Keep with Next)", "Keep with Next Paragraph", "다음 단락과 함께 유지", lang=l))
            act_kn.triggered.connect(lambda _c=False: self.toggle_keep_with_next())
            act_kl = lmenu.addAction(tr("Giữ trọn đoạn trên 1 trang (Keep Lines)", "Keep Lines Together", "단락 내 줄 분리 방지", lang=l))
            act_kl.triggered.connect(lambda _c=False: self.toggle_keep_lines_together())
            act_tab = lmenu.addAction(tr("Điểm dừng Tab phải chấm dẫn (6.25\")", "Right Dot-Leader Tab Stop (6.25\")", "오른쪽 점선 탭 정지 (6.25\")", lang=l))
            act_tab.triggered.connect(lambda _c=False: self.toggle_right_dot_tab(9000))
            act_rind = lmenu.addAction(tr("Thụt lề phải 0.5\" (Right Indent)", "Toggle Right Indent 0.5\"", "오른쪽 들여쓰기 0.5\" 전환", lang=l))
            act_rind.triggered.connect(lambda _c=False: self.toggle_right_indent(720))
            lmenu.addSeparator()
            act_wc = lmenu.addAction(tr("Chống mồ côi dòng (Widow/Orphan Control)", "Widow/Orphan Control (<w:widowControl/>)", "단락 첫/마지막 줄 분리 방지", lang=l))
            act_wc.triggered.connect(lambda _c=False: self.toggle_widow_control())
            act_dc3 = lmenu.addAction(tr("Chữ cái đầu lớn 3 dòng (Drop Cap 3 lines)", "Drop Cap (3 lines)", "첫 문자 장식 (3줄)", lang=l))
            act_dc3.triggered.connect(lambda _c=False: self.set_drop_cap(3))
            act_dc0 = lmenu.addAction(tr("Tắt chữ cái đầu lớn (No Drop Cap)", "Remove Drop Cap", "첫 문자 장식 제거", lang=l))
            act_dc0.triggered.connect(lambda _c=False: self.set_drop_cap(0))
            lb.setMenu(lmenu)
            lb.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        if col_btn := self.ribbon.button("werd.columns"):
            l = self._lang
            col_menu = QMenu(col_btn)
            for lbl, cnt, sep in (
                (tr("1 cột (Mặc định)", "1 Column (Default)", "1단 (기본값)", lang=l), 1, False),
                (tr("2 cột", "2 Columns", "2단", lang=l), 2, False),
                (tr("2 cột + Đường kẻ giữa (<w:cols w:sep=\"1\"/>)", "2 Columns + Line Between", "2단 + 구분선", lang=l), 2, True),
                (tr("3 cột + Đường kẻ giữa", "3 Columns + Line Between", "3단 + 구분선", lang=l), 3, True),
            ):
                act = col_menu.addAction(lbl)
                act.triggered.connect(lambda _c=False, n=cnt, s=sep: self.set_columns_layout(n, line_between=s))
            col_menu.addSeparator()
            act_ln = col_menu.addAction(tr("Bật/Tắt Đánh số dòng (Line Numbers)", "Toggle Line Numbering", "줄 번호 켜기/끄기", lang=l))
            act_ln.triggered.connect(lambda _c=False: self.set_line_numbering(not bool(self._page_setup.get("line_numbering", False))))
            act_gut = col_menu.addAction(tr("Đặt lề đóng gáy (Gutter 0.5\")", "Toggle Binding Gutter (0.5\")", "제본 여백 (0.5\") 전환", lang=l))
            act_gut.triggered.connect(lambda _c=False: self.set_gutter_twips(0 if int(self._page_setup.get("gutter_twips") or 0) > 0 else 720))
            col_btn.setMenu(col_menu)
            col_btn.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        if hf_btn := self.ribbon.button("werd.edit_hf"):
            l = self._lang
            hf_menu = QMenu(hf_btn)
            act_hf = hf_menu.addAction(tr("Sửa Đầu/Chân trang thường", "Edit Default Header/Footer", "기본 머리글/바닥글 편집", lang=l))
            act_hf.triggered.connect(lambda _c=False: self.header_edit.setFocus())
            act_fp = hf_menu.addAction(tr("Đầu/Chân trang khác trang đầu (Different First Page)...", "Different First Page Header/Footer...", "첫 페이지 다르게 지정...", lang=l))
            act_fp.triggered.connect(lambda _c=False: self._first_page_hf_dialog())
            act_oe = hf_menu.addAction(tr("Chẵn / Lẻ khác nhau (Odd & Even Pages)...", "Different Odd & Even Pages...", "짝수/홀수 페이지 다르게...", lang=l))
            act_oe.triggered.connect(lambda _c=False: self._odd_even_hf_dialog())
            act_ps = hf_menu.addAction(tr("Số trang bắt đầu từ (<w:pgNumType>)...", "Page Number Start At...", "시작 페이지 번호...", lang=l))
            act_ps.triggered.connect(lambda _c=False: self._page_number_start_dialog())
            act_pn = hf_menu.addAction(tr("Chèn Trang {PAGE} / {NUMPAGES} vào Chân trang", "Insert {PAGE} / {NUMPAGES} into Footer", "바닥글에 {PAGE}/{NUMPAGES} 삽입", lang=l))
            act_pn.triggered.connect(lambda _c=False: self.footer_edit.setText("Trang {PAGE} / {NUMPAGES}"))
            hf_btn.setMenu(hf_menu)
            hf_btn.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        if ul_btn := self.ribbon.button("werd.underline"):
            l = self._lang
            umenu = QMenu(ul_btn)
            for lbl, st in (
                (tr("Gạch chân đơn (Single)", "Single Underline", "단일 밑줄", lang=l), "single"),
                (tr("Gạch chân đôi (Double)", "Double Underline", "이중 밑줄", lang=l), "double"),
                (tr("Gạch chân chấm (Dotted)", "Dotted Underline", "점선 밑줄", lang=l), "dotted"),
                (tr("Gạch chân nét đứt (Dashed)", "Dashed Underline", "파선 밑줄", lang=l), "dashed"),
                (tr("Gạch chân sóng (Wave)", "Wavy Underline", "물결 밑줄", lang=l), "wave"),
                (tr("Tắt gạch chân", "No Underline", "밑줄 없음", lang=l), "none"),
            ):
                act = umenu.addAction(lbl)
                act.triggered.connect(lambda _c=False, s=st: self.set_underline_style(s))
            ul_btn.setMenu(umenu)
            ul_btn.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        if fn_btn := self.ribbon.button("werd.footnote"):
            l = self._lang
            fmenu = QMenu(fn_btn)
            act_fn = fmenu.addAction(tr("Chèn Chú thích chân trang (Footnote)...", "Insert Footnote...", "각주 삽입...", lang=l))
            act_fn.triggered.connect(lambda _c=False: self._insert_footnote_prompt())
            act_en = fmenu.addAction(tr("Chèn Chú thích cuối tài liệu (Endnote)...", "Insert Endnote...", "미주 삽입...", lang=l))
            act_en.triggered.connect(lambda _c=False: self._insert_endnote_prompt())
            fmenu.addSeparator()
            act_cap = fmenu.addAction(tr("Chèn Nhãn Hình/Bảng (SEQ Caption)...", "Insert Caption (SEQ Figure/Table)...", "캡션 삽입 (SEQ)...", lang=l))
            act_cap.triggered.connect(lambda _c=False: self._insert_caption_prompt())
            act_xref = fmenu.addAction(tr("Chèn Tham chiếu chéo (Cross-Reference)...", "Insert Cross-Reference (REF)...", "상호 참조 삽입 (REF)...", lang=l))
            act_xref.triggered.connect(lambda _c=False: self._insert_cross_ref_prompt())
            fmenu.addSeparator()
            act_linc = fmenu.addAction(tr("Tăng cấp danh sách (List Level +)", "Increase List Level (w:ilvl+)", "목록 수준 늘리기", lang=l))
            act_linc.triggered.connect(lambda _c=False: self.set_list_level(1))
            act_ldec = fmenu.addAction(tr("Giảm cấp danh sách (List Level -)", "Decrease List Level (w:ilvl-)", "목록 수준 줄이기", lang=l))
            act_ldec.triggered.connect(lambda _c=False: self.set_list_level(-1))
            fmenu.addSeparator()
            act_pdf = fmenu.addAction(tr("Nhập từ tệp PDF sang văn bản...", "Import PDF as Editable Doc...", "PDF 문서 가져오기...", lang=l))
            act_pdf.triggered.connect(lambda _c=False: self._import_pdf_prompt())
            fn_btn.setMenu(fmenu)
            fn_btn.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        if cb := self.ribbon.button("werd.change_case"):
            l = self._lang
            cmenu = QMenu(cb)
            act_caps = cmenu.addAction(tr("CHỮ HOA không phá gốc (All Caps)", "All Caps (Non-destructive)", "모두 대문자 (All Caps)", lang=l))
            act_caps.triggered.connect(lambda _c=False: self.toggle_all_caps())
            act_scaps = cmenu.addAction(tr("Chữ HOA nhỏ (Small Caps)", "Small Caps (<w:smallCaps/>)", "작은 대문자 (Small Caps)", lang=l))
            act_scaps.triggered.connect(lambda _c=False: self.toggle_small_caps())
            act_cs = cmenu.addAction(tr("Giãn khoảng cách chữ (+2pt Tracking)", "Expanded Tracking (+2pt)", "글자 간격 넓게 (+2pt)", lang=l))
            act_cs.triggered.connect(lambda _c=False: self.toggle_char_spacing(40))
            act_ds = cmenu.addAction(tr("Gạch ngang đôi (Double Strike)", "Double Strikethrough (<w:dstrike/>)", "이중 취소선", lang=l))
            act_ds.triggered.connect(lambda _c=False: self.toggle_double_strike())
            cmenu.addSeparator()
            act_cyc = cmenu.addAction(tr("Chuyển HOA / thường / Title Case", "Cycle UPPER / lower / Title", "대/소문자 순환", lang=l))
            act_cyc.triggered.connect(lambda _c=False: self._cycle_selection_case())
            cb.setMenu(cmenu)
            cb.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        if sb := self.ribbon.button("werd.para_shading"):
            l = self._lang
            smenu = QMenu(sb)
            for label, hx in (
                (tr("Xanh nhạt", "Soft Blue", "연한 파랑", lang=l), "#EFF6FF"),
                (tr("Vàng kem", "Warm Cream", "크림 옐로우", lang=l), "#FEF9C3"),
                (tr("Xanh lá nhạt", "Soft Green", "연한 초록", lang=l), "#DCFCE7"),
                (tr("Hồng nhạt", "Soft Rose", "연한 핑크", lang=l), "#FFE4E6"),
                (tr("Xám nhạt", "Light Gray", "연한 회색", lang=l), "#F1F5F9"),
                (tr("Xóa tô nền đoạn", "No Shading", "음영 없음", lang=l), ""),
            ):
                act = smenu.addAction(label)
                act.triggered.connect(lambda _c=False, c=hx: self.apply_paragraph_shading(c))
            smenu.addSeparator()
            for label, bx in (
                (tr("Khung viền đoạn: Xanh Word", "Paragraph Border: Word Blue", "단락 테두리: 파랑", lang=l), "#185ABD"),
                (tr("Khung viền đoạn: Xám đậm", "Paragraph Border: Slate", "단락 테두리: 회색", lang=l), "#475569"),
                (tr("Khung viền đoạn: Cam nhấn", "Paragraph Border: Coral", "단락 테두리: 주황", lang=l), "#C43E1C"),
                (tr("Xóa khung viền đoạn", "No Paragraph Border", "단락 테두리 없음", lang=l), ""),
            ):
                act = smenu.addAction(label)
                act.triggered.connect(lambda _c=False, c=bx: self.apply_paragraph_border(c))
            act_bot = smenu.addAction(tr("Đường kẻ ngang đáy đoạn (Bottom Rule)", "Bottom Divider Border", "단락 아래쪽 테두리", lang=l))
            act_bot.triggered.connect(lambda _c=False: self.apply_paragraph_bottom_border("#185ABD"))
            sb.setMenu(smenu)
            sb.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)

    def _install_status_views(self, lang: str) -> None:
        active = "read" if self._read_mode else ("print" if self._print_layout else "web")
        self.set_status_view_buttons(
            (
                ("read", "read_mode", tr("Chế độ đọc (Esc thoát)", "Read Mode (Esc to exit)", "읽기 모드 (Esc 종료)", lang=lang)),
                ("print", "new_doc", tr("Bố cục in", "Print Layout", "인쇄 모양", lang=lang)),
                ("web", "text_frame", tr("Bố cục web", "Web Layout", "웹 모양", lang=lang)),
                ("nav", "align_left", tr("Mục lục", "Navigation Pane", "탐색 창", lang=lang)),
            ),
            active,
            self._on_status_view_pick,
        )

    def _on_status_view_pick(self, key: str) -> None:
        if key == "read":
            self._set_read_mode(not self._read_mode)
        elif key == "print":
            self._set_read_mode(False)
            self._on_toggled("werd.print_layout", True)
        elif key == "web":
            self._set_read_mode(False)
            self._on_toggled("werd.web_layout", True)
        elif key == "nav":
            self._on_toggled("werd.toggle_nav", not self.nav_pane.isVisible())

    def retranslate_workspace(self, lang: str) -> None:
        self._mount_ribbon_font_controls()
        self._install_status_views(lang)
        self.style_lbl.setText(tr(f"Kiểu: {self._cur_style}", f"Style: {self._cur_style}", f"스타일: {self._cur_style}", lang=lang))
        self._nav_hdr.setText(tr("<b>Mục lục tài liệu</b>", "<b>Document Outline</b>", "<b>문서 목차</b>", lang=lang))
        self.header_edit.setPlaceholderText(tr("Đầu trang (Header)...", "Header...", "머리글...", lang=lang))
        self.footer_edit.setPlaceholderText(tr("Chân trang (Footer)...", "Footer...", "바닥글...", lang=lang))
        self._comments_hdr.setText(tr("<b>Bình luận & Sửa đổi</b>", "<b>Comments & Revisions</b>", "<b>메모 및 수정</b>", lang=lang))
        self._del_comment_btn.setText(tr("Xóa bình luận chọn", "Delete Comment", "선택 메모 삭제", lang=lang))
        if hasattr(self, "_footnotes_hdr"):
            self._footnotes_hdr.setText(tr("<b>Chú thích chân trang</b>", "<b>Footnotes</b>", "<b>각주</b>", lang=lang))
            self._edit_fn_btn.setText(tr("Sửa chú thích", "Edit Footnote", "각주 편집", lang=lang))
            self._del_fn_btn.setText(tr("Xóa chú thích", "Delete Footnote", "각주 삭제", lang=lang))
        if hasattr(self, "find_in"):
            self.find_in.setPlaceholderText(tr("Tìm trong tài liệu...", "Find in document...", "문서에서 찾기...", lang=lang))
            self.replace_in.setPlaceholderText(tr("Thay bằng...", "Replace with...", "바꿀 내용...", lang=lang))
            self._rep_one_btn.setText(tr("Thay", "Replace", "바꾸기", lang=lang))
            self._rep_all_btn.setText(tr("Thay hết", "Replace All", "모두 바꾸기", lang=lang))
        if hasattr(self, "_read_mode_lbl"):
            self._read_mode_lbl.setText(tr("Chế độ đọc — Nhấn Esc để quay lại chỉnh sửa", "Read Mode — Press Esc to return to editing", "읽기 모드 — Esc 키를 눌러 편집으로 돌아가기", lang=lang))
            self._read_mode_exit_btn.setText(tr("Thoát chế độ đọc", "Exit Read Mode", "읽기 모드 종료", lang=lang))
        self._refresh_stats()

    def _build_workspace(self) -> None:
        # Persistent inline Font/Size controls mounted inside Ribbon 'Phông chữ' group
        self.font_combo = QComboBox(self.content_host)
        self.font_combo.addItems(["Calibri", "Times New Roman", "Arial", "Segoe UI", "Cambria", "Consolas"])
        self.font_combo.setEditable(True)
        self.font_combo.setFixedSize(118, 22)
        self.font_combo.currentTextChanged.connect(self._apply_font_family)
        self.size_combo = QComboBox(self.content_host)
        self.size_combo.addItems(["9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "36"])
        self.size_combo.setCurrentText("11")
        self.size_combo.setEditable(True)
        self.size_combo.setFixedSize(62, 22)
        self.size_combo.currentTextChanged.connect(self._apply_font_size)
        self.style_lbl = QLabel(tr("Kiểu: Normal", "Style: Normal", "스타일: Normal", lang=self._lang), self.status_bar_widget)
        self.style_lbl.setFont(ui_font(8))
        self.status_bar_widget.layout().insertWidget(2, self.style_lbl)

        self.splitter = QSplitter(Qt.Orientation.Horizontal, self.content_host)

        # Left Navigation Outline Pane
        self.nav_pane = QFrame(self.splitter)
        self.nav_pane.setFixedWidth(220)
        nl = QVBoxLayout(self.nav_pane)
        nl.setContentsMargins(8, 8, 8, 8)
        self._nav_hdr = QLabel(tr("<b>Mục lục tài liệu</b>", "<b>Document Outline</b>", "<b>문서 목차</b>", lang=self._lang), self.nav_pane)
        nl.addWidget(self._nav_hdr)
        self.nav_list = QListWidget(self.nav_pane)
        self.nav_list.setWordWrap(True)
        self.nav_list.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.nav_list.itemClicked.connect(self._jump_to_nav_item)
        nl.addWidget(self.nav_list)
        self.nav_pane.setVisible(False)

        # Center paginated paper + Read Mode exit bar + docked Find/Replace bar + rulers
        center_doc = QWidget(self.splitter)
        cdl = QVBoxLayout(center_doc)
        cdl.setContentsMargins(0, 0, 0, 0)
        cdl.setSpacing(0)

        self.read_mode_bar = QFrame(center_doc)
        rml = QHBoxLayout(self.read_mode_bar)
        rml.setContentsMargins(12, 4, 12, 4)
        self._read_mode_lbl = QLabel(
            tr("Chế độ đọc — Nhấn Esc để quay lại chỉnh sửa", "Read Mode — Press Esc to return to editing", "읽기 모드 — Esc 키를 눌러 편집으로 돌아가기", lang=self._lang),
            self.read_mode_bar,
        )
        rml.addWidget(self._read_mode_lbl, 1)
        self._read_mode_exit_btn = QPushButton(tr("Thoát chế độ đọc", "Exit Read Mode", "읽기 모드 종료", lang=self._lang), self.read_mode_bar)
        self._read_mode_exit_btn.setProperty("accent", True)
        self._read_mode_exit_btn.clicked.connect(lambda: self._set_read_mode(False))
        rml.addWidget(self._read_mode_exit_btn)
        self.read_mode_bar.setVisible(False)
        cdl.addWidget(self.read_mode_bar)

        self.find_bar = QFrame(center_doc)
        fbl = QHBoxLayout(self.find_bar)
        fbl.setContentsMargins(8, 4, 8, 4)
        fbl.setSpacing(6)
        self.find_in = QLineEdit(self.find_bar)
        self.find_in.setPlaceholderText(tr("Tìm trong tài liệu...", "Find in document...", "문서에서 찾기...", lang=self._lang))
        self.find_in.setFixedWidth(200)
        self.find_in.textChanged.connect(self._update_find_matches)
        self.find_in.returnPressed.connect(lambda: self._step_find(1))
        self.find_count_lbl = QLabel("0/0", self.find_bar)
        self.find_count_lbl.setFixedWidth(48)
        self._find_prev_btn = QPushButton("▲", self.find_bar)
        self._find_prev_btn.setFixedSize(26, 24)
        self._find_prev_btn.setStyleSheet("QPushButton { padding: 0px; }")
        self._find_prev_btn.clicked.connect(lambda: self._step_find(-1))
        self._find_next_btn = QPushButton("▼", self.find_bar)
        self._find_next_btn.setFixedSize(26, 24)
        self._find_next_btn.setStyleSheet("QPushButton { padding: 0px; }")
        self._find_next_btn.clicked.connect(lambda: self._step_find(1))
        self.find_case_chk = QCheckBox("Aa", self.find_bar)
        self.find_case_chk.toggled.connect(lambda _c: self._update_find_matches())
        self.replace_in = QLineEdit(self.find_bar)
        self.replace_in.setPlaceholderText(tr("Thay bằng...", "Replace with...", "바꿀 내용...", lang=self._lang))
        self.replace_in.setFixedWidth(160)
        self._rep_one_btn = QPushButton(tr("Thay", "Replace", "바꾸기", lang=self._lang), self.find_bar)
        self._rep_one_btn.clicked.connect(self._do_replace_one)
        self._rep_all_btn = QPushButton(tr("Thay hết", "Replace All", "모두 바꾸기", lang=self._lang), self.find_bar)
        self._rep_all_btn.clicked.connect(self._do_replace_all)
        self._find_close_btn = QPushButton("×", self.find_bar)
        self._find_close_btn.setFixedSize(26, 24)
        self._find_close_btn.setStyleSheet("QPushButton { padding: 0px; font-weight: 700; }")
        self._find_close_btn.clicked.connect(self._close_find_bar)
        self._find_positions: list[tuple[int, int]] = []
        self._find_cursor_idx: int = -1
        for w in (
            self.find_in,
            self.find_count_lbl,
            self._find_prev_btn,
            self._find_next_btn,
            self.find_case_chk,
            self.replace_in,
            self._rep_one_btn,
            self._rep_all_btn,
        ):
            fbl.addWidget(w)
        fbl.addStretch(1)
        fbl.addWidget(self._find_close_btn)
        self.find_bar.setVisible(False)
        cdl.addWidget(self.find_bar)

        self.h_ruler = WerdHorizontalRuler(center_doc)
        cdl.addWidget(self.h_ruler)

        doc_row = QHBoxLayout()
        doc_row.setContentsMargins(0, 0, 0, 0)
        doc_row.setSpacing(0)
        self.v_ruler = WerdVerticalRuler(center_doc)
        doc_row.addWidget(self.v_ruler)

        self.page_scroll = QScrollArea(center_doc)
        self.page_scroll.setWidgetResizable(True)
        self.page_scroll.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        self.canvas_wrap = QWidget()
        cwl = QVBoxLayout(self.canvas_wrap)
        cwl.setContentsMargins(24, 18, 24, 24)
        cwl.setAlignment(Qt.AlignmentFlag.AlignHCenter)

        self.paper_frame = _WatermarkPaperFrame(self.canvas_wrap)
        self.paper_frame.setFixedWidth(794)
        self.paper_frame.setStyleSheet("QFrame { background: #FFFFFF; border: 1px solid #C8C6C4; }")
        pl = QVBoxLayout(self.paper_frame)
        pl.setContentsMargins(56, 36, 56, 36)
        pl.setSpacing(8)

        self.header_edit = QLineEdit(self.paper_frame)
        self.header_edit.setPlaceholderText(tr("Đầu trang (Header)...", "Header...", "머리글...", lang=self._lang))
        self.header_edit.setStyleSheet("QLineEdit { border: none; border-bottom: 1px dashed #E1DFDD; color: #605E5C; background: transparent; }")
        self.header_edit.textChanged.connect(self._on_doc_modified)
        pl.addWidget(self.header_edit)

        self.editor = _WerdTextEdit(self.paper_frame)
        self.editor.setMinimumHeight(880)
        self.editor.setFrameShape(QFrame.Shape.NoFrame)
        self.editor.setFont(QFont("Calibri", 11))
        self.editor.setStyleSheet("QTextEdit { background: transparent; color: #1F1F1F; border: none; }")
        self.editor.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.editor.customContextMenuRequested.connect(self._show_editor_context_menu)
        self.editor.textChanged.connect(self._on_doc_modified)
        self.editor.cursorPositionChanged.connect(self._sync_toolbar_to_cursor)
        self.editor.cursorPositionChanged.connect(self._stats_timer.start)
        self.editor.selectionChanged.connect(self._maybe_apply_format_painter)
        self.editor.viewport().setMouseTracking(True)
        self.editor.viewport().installEventFilter(self)
        self.editor.installEventFilter(self)
        pl.addWidget(self.editor, 1)

        self.footer_edit = QLineEdit(self.paper_frame)
        self.footer_edit.setPlaceholderText(tr("Chân trang (Footer)...", "Footer...", "바닥글...", lang=self._lang))
        self.footer_edit.setStyleSheet("QLineEdit { border: none; border-top: 1px dashed #E1DFDD; color: #605E5C; background: transparent; }")
        self.footer_edit.textChanged.connect(self._on_doc_modified)
        pl.addWidget(self.footer_edit)

        cwl.addWidget(self.paper_frame)
        self.page_scroll.setWidget(self.canvas_wrap)
        doc_row.addWidget(self.page_scroll, 1)
        cdl.addLayout(doc_row, 1)

        # Right Comments / Track Changes pane
        self.comments_pane = QFrame(self.splitter)
        self.comments_pane.setFixedWidth(250)
        cl = QVBoxLayout(self.comments_pane)
        cl.setContentsMargins(8, 8, 8, 8)
        self._comments_hdr = QLabel(tr("<b>Bình luận & Sửa đổi</b>", "<b>Comments & Revisions</b>", "<b>메모 및 수정</b>", lang=self._lang), self.comments_pane)
        cl.addWidget(self._comments_hdr)
        self.comments_list = QListWidget(self.comments_pane)
        self.comments_list.setWordWrap(True)
        self.comments_list.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        cl.addWidget(self.comments_list)
        self._del_comment_btn = QPushButton(tr("Xóa bình luận chọn", "Delete Comment", "선택 메모 삭제", lang=self._lang), self.comments_pane)
        self._del_comment_btn.clicked.connect(self._delete_selected_comment)
        cl.addWidget(self._del_comment_btn)

        self._footnotes_hdr = QLabel(tr("<b>Chú thích chân trang</b>", "<b>Footnotes</b>", "<b>각주</b>", lang=self._lang), self.comments_pane)
        cl.addWidget(self._footnotes_hdr)
        self.footnotes_list = QListWidget(self.comments_pane)
        self.footnotes_list.setWordWrap(True)
        self.footnotes_list.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.footnotes_list.itemClicked.connect(self._jump_to_footnote)
        self.footnotes_list.itemDoubleClicked.connect(lambda _it: self._edit_selected_footnote())
        cl.addWidget(self.footnotes_list)
        fn_row = QHBoxLayout()
        self._edit_fn_btn = QPushButton(tr("Sửa chú thích", "Edit Footnote", "각주 편집", lang=self._lang), self.comments_pane)
        self._edit_fn_btn.clicked.connect(self._edit_selected_footnote)
        self._del_fn_btn = QPushButton(tr("Xóa chú thích", "Delete Footnote", "각주 삭제", lang=self._lang), self.comments_pane)
        self._del_fn_btn.clicked.connect(self._delete_selected_footnote)
        fn_row.addWidget(self._edit_fn_btn, 1)
        fn_row.addWidget(self._del_fn_btn, 1)
        cl.addLayout(fn_row)

        self._endnotes_hdr = QLabel(tr("<b>Chú thích cuối tài liệu (Endnotes)</b>", "<b>Endnotes</b>", "<b>미주</b>", lang=self._lang), self.comments_pane)
        cl.addWidget(self._endnotes_hdr)
        self.endnotes_list = QListWidget(self.comments_pane)
        self.endnotes_list.setWordWrap(True)
        self.endnotes_list.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.endnotes_list.itemClicked.connect(self._jump_to_endnote)
        self.endnotes_list.itemDoubleClicked.connect(lambda _it: self._edit_selected_endnote())
        cl.addWidget(self.endnotes_list)
        en_row = QHBoxLayout()
        self._edit_en_btn = QPushButton(tr("Sửa cuối trang", "Edit Endnote", "미주 편집", lang=self._lang), self.comments_pane)
        self._edit_en_btn.clicked.connect(self._edit_selected_endnote)
        self._del_en_btn = QPushButton(tr("Xóa cuối trang", "Delete Endnote", "미주 삭제", lang=self._lang), self.comments_pane)
        self._del_en_btn.clicked.connect(self._delete_selected_endnote)
        en_row.addWidget(self._edit_en_btn, 1)
        en_row.addWidget(self._del_en_btn, 1)
        cl.addLayout(en_row)
        self.comments_pane.setVisible(False)

        self.content_layout.addWidget(self.splitter, 1)

    def hyperlink_at_pos(self, pos: QPoint) -> str:
        """Return anchor href under ``pos`` in ``editor`` viewport, or empty string."""
        href = str(self.editor.anchorAt(pos) or "").strip()
        if href:
            return href
        cur = self.editor.cursorForPosition(pos)
        cf = cur.charFormat()
        return str(cf.anchorHref() or "").strip() if cf.isAnchor() else ""

    def track_insert_text(self, text: str) -> None:
        """Insert ``text`` at cursor with Word 16 Track Changes insertion markup when enabled."""
        if self._read_only or not text:
            return
        cur = self.editor.textCursor()
        if self._track_changes and cur.hasSelection():
            self.track_delete_selection()
            cur = self.editor.textCursor()
        cf = QTextCharFormat(cur.charFormat())
        for prop in (COMMENT_IDS, FOOTNOTE_REF, ENDNOTE_REF):
            cf.clearProperty(prop)
        if self._track_changes:
            self._mark_revision(cf, "ins")
        cur.insertText(text, cf)
        self.editor.setTextCursor(cur)

    @staticmethod
    def _mark_revision(cf: QTextCharFormat, kind: str) -> None:
        """Give ``cf`` the look of an insertion or deletion and remember its own look."""
        if not cf.property(0x100000 + 2):
            color = cf.foreground().color().name() if cf.foreground().style() != Qt.BrushStyle.NoBrush else ""
            cf.setProperty(REVISION_LOOK, json.dumps([color, cf.fontUnderline(), cf.fontStrikeOut()]))
        cf.setProperty(0x100000 + 2, kind)
        cf.setProperty(0x100000 + 141, os.environ.get("USERNAME", "User"))
        cf.setProperty(0x100000 + 142, _dt.datetime.now(_dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"))
        cf.setForeground(QColor("#185ABD" if kind == "ins" else "#C4314B"))
        cf.setFontUnderline(kind == "ins")
        cf.setFontStrikeOut(kind == "del")

    def _selected_formats(self, cur: QTextCursor) -> list[tuple[int, int, QTextCharFormat]]:
        """Return start, end and format of each piece of text in the selection of ``cur``."""
        out = []
        first, last = cur.selectionStart(), cur.selectionEnd()
        blk = self.editor.document().findBlock(first)
        while blk.isValid() and blk.position() < last:
            it = blk.begin()
            while not it.atEnd():
                frag = it.fragment()
                start, end = max(first, frag.position()), min(last, frag.position() + frag.length())
                if start < end:
                    out.append((start, end, frag.charFormat()))
                it += 1
            blk = blk.next()
        return out

    def track_delete_selection(self, *, backward: bool = True) -> bool:
        """Mark selection (or adjacent char) as Word 16 Track Changes deletion instead of erasing."""
        if self._read_only or not self._track_changes:
            return False
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            move_op = (
                QTextCursor.MoveOperation.PreviousCharacter
                if backward
                else QTextCursor.MoveOperation.NextCharacter
            )
            if not cur.movePosition(move_op, QTextCursor.MoveMode.KeepAnchor):
                return True
        if not cur.hasSelection():
            return True
        cur.beginEditBlock()
        for start, end, cf in reversed(self._selected_formats(cur)):
            part = QTextCursor(cur)
            part.setPosition(start)
            part.setPosition(end, QTextCursor.MoveMode.KeepAnchor)
            rev = str(cf.property(0x100000 + 2) or "")
            if rev == "ins" and str(cf.property(0x100000 + 141) or "") in ("", os.environ.get("USERNAME", "User")):
                part.removeSelectedText()  # what the same person inserted is just taken back
            elif rev not in ("del", "moveFrom"):
                self._mark_revision(cf, "del")
                part.setCharFormat(cf)
        cur.endEditBlock()
        end_pos = cur.selectionStart() if backward else cur.selectionEnd()
        cur.setPosition(end_pos)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return True

    def eventFilter(self, obj: object, event: QEvent) -> bool:
        if hasattr(self, "editor") and obj is self.editor and event.type() == QEvent.Type.KeyPress:
            k = event.key()  # type: ignore[attr-defined]
            mods = event.modifiers()  # type: ignore[attr-defined]
            if k in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and not self.editor.isReadOnly():
                if not mods & ~Qt.KeyboardModifier.KeypadModifier:
                    return self._new_paragraph()
            if self._track_changes and not self._read_only:
                if k == Qt.Key.Key_Backspace:
                    return self.track_delete_selection(backward=True)
                if k == Qt.Key.Key_Delete:
                    return self.track_delete_selection(backward=False)
                txt = str(event.text() or "")  # type: ignore[attr-defined]
                if (
                    txt
                    and txt.isprintable()
                    and not (mods & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier | Qt.KeyboardModifier.MetaModifier))
                ):
                    self.track_insert_text(txt)
                    return True
        if hasattr(self, "editor") and obj is self.editor.viewport():
            et = event.type()
            if et == QEvent.Type.MouseMove:
                pos = event.position().toPoint() if hasattr(event, "position") else event.pos()
                href = self.hyperlink_at_pos(pos)
                if href:
                    self.editor.viewport().setCursor(Qt.CursorShape.PointingHandCursor)
                    self.editor.viewport().setToolTip(f"Ctrl+Click: {href}")
                else:
                    self.editor.viewport().setCursor(Qt.CursorShape.IBeamCursor)
                    self.editor.viewport().setToolTip("")
            elif et == QEvent.Type.MouseButtonRelease:
                if hasattr(event, "modifiers") and (event.modifiers() & Qt.KeyboardModifier.ControlModifier):
                    pos = event.position().toPoint() if hasattr(event, "position") else event.pos()
                    href = self.hyperlink_at_pos(pos)
                    if href:
                        QDesktopServices.openUrl(QUrl(href))
                        return True
        return super().eventFilter(obj, event)

    def _new_paragraph(self) -> bool:
        """Handle Enter. False leaves it to the editor, which copies the whole format of the paragraph."""
        cur = self.editor.textCursor()
        if cur.hasSelection() and self._track_changes:
            self.track_delete_selection()
            cur = self.editor.textCursor()
            cur.clearSelection()
        blk = cur.block()
        if cur.currentList() is not None and not blk.text():
            return False
        cur.beginEditBlock()
        cur.removeSelectedText()
        at_start, at_end = cur.atBlockStart(), cur.atBlockEnd()
        old = QTextBlockFormat(cur.blockFormat())
        new = QTextBlockFormat(old)
        cf = QTextCharFormat(cur.charFormat())
        for prop in (COMMENT_IDS, FOOTNOTE_REF, ENDNOTE_REF):
            cf.clearProperty(prop)
        new.setPageBreakPolicy(QTextBlockFormat.PageBreakFlag.PageBreak_Auto)
        heading = str(old.property(0x100000 + 1) or "").startswith(("Heading", "Title", "Subtitle"))
        if at_start and not at_end:
            # The text goes down and takes with it what belongs to it
            first = QTextBlockFormat(old)
            _drop_props(first, (*ONE_PLACE, 196, *((1, 5, 38) if heading else ())))
            cur.insertBlock(new, cf)
            above = QTextCursor(cur)
            above.movePosition(QTextCursor.MoveOperation.PreviousBlock)
            above.setBlockFormat(first)
        else:
            # A section ends with the last of its paragraphs
            stays = QTextBlockFormat(old)
            _drop_props(stays, (145, 146, 147, 148, 149, 191))
            _drop_props(new, (4, 16, 22, 34, 193))
            cur.setBlockFormat(stays)
            if heading and at_end:
                new, cf = self._body_format()
                for n in (145, 146, 147, 148, 149, 191):
                    if old.hasProperty(0x100000 + n):
                        new.setProperty(0x100000 + n, old.property(0x100000 + n))
            cur.insertBlock(new, cf)
        cur.endEditBlock()
        self.editor.setTextCursor(cur)
        self.editor.setCurrentCharFormat(cf)
        self.editor.ensureCursorVisible()
        return True

    def _body_format(self) -> tuple[QTextBlockFormat, QTextCharFormat]:
        """The format of the body text next to the cursor, for text that follows a heading."""
        here = self.editor.textCursor().block()
        for step in ("next", "previous"):
            blk = getattr(here, step)()
            while blk.isValid():
                style = str(blk.blockFormat().property(0x100000 + 1) or "")
                if style in ("", "Normal", "BodyText") and blk.text().strip() and blk.textList() is None:
                    if QTextCursor(blk).currentTable() is None:
                        bf = QTextBlockFormat(blk.blockFormat())
                        _drop_props(bf, (*ONE_PLACE, 196, 18, 49))
                        bf.setPageBreakPolicy(QTextBlockFormat.PageBreakFlag.PageBreak_Auto)
                        cf = QTextCharFormat(blk.begin().fragment().charFormat())
                        if cf.isImageFormat() or cf.property(0x100000 + 2):
                            break
                        for prop in (COMMENT_IDS, FOOTNOTE_REF, ENDNOTE_REF, 0x100000 + 132):
                            cf.clearProperty(prop)
                        cf.setAnchor(False)
                        cf.setAnchorHref("")
                        cf.setFontWeight(QFont.Weight.Normal)
                        cf.setFontItalic(False)
                        cf.setFontUnderline(False)
                        return bf, cf
                blk = getattr(blk, step)()
        cf = QTextCharFormat()
        cf.setFontFamilies(["Calibri"])
        cf.setFontPointSize(11.0)
        return QTextBlockFormat(), cf

    def set_dirty(self, dirty: bool = True) -> None:
        super().set_dirty(dirty)
        if dirty:
            self._pages_changed()

    def _on_doc_modified(self) -> None:
        if self._suppress_change_signal:
            return
        self.set_dirty(True)
        self._stats_timer.start()
        self._refresh_nav_outline()
        if (self._lan_hub is not None or self._lan_client is not None) and not self._read_only:
            self.broadcast_lan_change({"type": "full_sync", "model": self.to_document_model()})

    def _refresh_stats(self) -> None:
        text = self.editor.toPlainText()
        words = len(text.split())
        chars = len(text)
        at, pages = "…", ""
        if self._page_starts:
            at, pages = str(self._page_at_cursor()), f"/{len(self._page_starts)}"
        self.status_metrics.setText(
            tr(
                f"Trang {at}{pages}  |  {words} từ  |  {chars} ký tự",
                f"Page {at}{pages}  |  {words} words  |  {chars} chars",
                f"페이지 {at}{pages}  |  {words}단어  |  {chars}자",
                lang=self._lang,
            )
        )

    def _page_at_cursor(self) -> int:
        return max(1, bisect_right(self._page_starts, self.editor.textCursor().position()))

    def _pages_changed(self) -> None:
        """The page numbers are not true any more. They are counted again when the user pauses."""
        known = bool(self._page_starts)
        self._page_starts = []
        if self._page_count is not None:
            self._page_count.stop()
        if known:
            self._stats_timer.start()
        self._pages_timer.start(1200)

    def _count_pages_aside(self) -> None:
        if self._page_count is None:
            self._page_count = PageCount(self.editor.document(), self._model_parts(), self._original, self._original_model)
        if not self._page_count.ready():
            self._pages_timer.start(100)
            return
        count, self._page_count = self._page_count, None
        if count.stopped:
            self._pages_timer.start(1200)
            return
        self._page_starts = count.starts
        self._refresh_stats()

    def count_pages(self) -> int:
        """The number of pages, counted now if it is not known."""
        if not self._page_starts:
            self._pages_timer.stop()
            if self._page_count is not None:
                self._page_count.stop(wait=True)
                self._page_count = None
            QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
            try:
                self._page_starts = self._pages().starts(self.editor.document())
            finally:
                QApplication.restoreOverrideCursor()
            self._refresh_stats()
        return len(self._page_starts)

    def on_window_closed(self) -> None:
        super().on_window_closed()
        self._pages_timer.stop()
        if self._page_count is not None:
            self._page_count.stop(wait=True)
            self._page_count = None

    def _refresh_nav_outline(self) -> None:
        self.nav_list.clear()
        blk = self.editor.document().begin()
        while blk.isValid():
            bf = blk.blockFormat()
            sid = str(bf.property(0x100000 + 1) or "")
            bm = str(bf.property(0x100000 + 4) or "").strip()
            if sid in ("Title", "Heading1", "Heading2", "Heading3"):
                txt = blk.text().strip() or tr("(Trống)", "(Untitled)", "(제목 없음)", lang=self._lang)
                indent = "  " * (0 if sid in ("Title", "Heading1") else 1 if sid == "Heading2" else 2)
                bm_tag = f"  🔖 {bm}" if bm else ""
                item = QListWidgetItem(f"{indent}{txt}{bm_tag}")
                item.setData(Qt.ItemDataRole.UserRole, blk.position())
                self.nav_list.addItem(item)
            elif bm:
                snippet = blk.text().strip()[:28]
                lbl = f"🔖 {bm} — {snippet}" if snippet else f"🔖 {bm}"
                item = QListWidgetItem(lbl)
                item.setData(Qt.ItemDataRole.UserRole, blk.position())
                self.nav_list.addItem(item)
            blk = blk.next()

    def _jump_to_nav_item(self, item: QListWidgetItem) -> None:
        pos = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(pos, int):
            cur = self.editor.textCursor()
            cur.setPosition(pos)
            self.editor.setTextCursor(cur)
            self.editor.setFocus()

    def _sync_toolbar_to_cursor(self) -> None:
        if self._suppress_change_signal:
            return
        cf = self.editor.textCursor().charFormat()
        bf = self.editor.textCursor().blockFormat()
        b = cf.fontWeight() >= QFont.Weight.Bold
        if btn := self.ribbon.button("werd.bold"):
            btn.blockSignals(True)
            btn.setChecked(b)
            btn.blockSignals(False)
        if btn := self.ribbon.button("werd.italic"):
            btn.blockSignals(True)
            btn.setChecked(cf.fontItalic())
            btn.blockSignals(False)
        if btn := self.ribbon.button("werd.underline"):
            btn.blockSignals(True)
            btn.setChecked(cf.fontUnderline())
            btn.blockSignals(False)
        if btn := self.ribbon.button("werd.strike"):
            btn.blockSignals(True)
            btn.setChecked(cf.fontStrikeOut())
            btn.blockSignals(False)
        va = cf.verticalAlignment()
        if btn := self.ribbon.button("werd.sub"):
            btn.blockSignals(True)
            btn.setChecked(va == QTextCharFormat.VerticalAlignment.AlignSubScript)
            btn.blockSignals(False)
        if btn := self.ribbon.button("werd.sup"):
            btn.blockSignals(True)
            btn.setChecked(va == QTextCharFormat.VerticalAlignment.AlignSuperScript)
            btn.blockSignals(False)
        sid = str(bf.property(0x100000 + 1) or "Normal")
        self._cur_style = sid
        self.style_lbl.setText(tr(f"Kiểu: {sid}", f"Style: {sid}", f"스타일: {sid}", lang=self._lang))
        families = cf.fontFamilies() or [self.editor.font().family()]
        for combo, text in ((self.font_combo, families[0]), (self.size_combo, f"{cf.fontPointSize() or 11.0:g}")):
            combo.blockSignals(True)
            combo.setCurrentText(text)
            combo.blockSignals(False)

    def _toggle_fmt_btn(self, cmd_id: str) -> None:
        btn = self.ribbon.button(cmd_id)
        if btn is not None and btn.isCheckable():
            btn.setChecked(not btn.isChecked())

    def _install_werd_shortcuts(self) -> None:
        self._werd_shortcuts: list[QShortcut] = []

        def _sc(seq: str, cb) -> None:
            s = QShortcut(QKeySequence(seq), self)
            s.activated.connect(cb)
            self._werd_shortcuts.append(s)

        _sc("Ctrl+B", lambda: self._toggle_fmt_btn("werd.bold"))
        _sc("Ctrl+I", lambda: self._toggle_fmt_btn("werd.italic"))
        _sc("Ctrl+U", lambda: self._toggle_fmt_btn("werd.underline"))
        _sc("Ctrl+L", lambda: self._on_command("werd.align_left"))
        _sc("Ctrl+E", lambda: self._on_command("werd.align_center"))
        _sc("Ctrl+R", lambda: self._on_command("werd.align_right"))
        _sc("Ctrl+J", lambda: self._on_command("werd.align_justify"))
        _sc("Ctrl+K", lambda: self._on_command("werd.hyperlink"))
        _sc("Ctrl+F", lambda: self._open_find_bar(show_replace=False))
        _sc("Ctrl+H", lambda: self._open_find_bar(show_replace=True))
        _sc("Ctrl+Return", lambda: self._on_command("werd.page_break"))
        _sc("Ctrl+Space", self._clear_selection_formatting)
        _sc("Ctrl+Alt+1", lambda: self._apply_paragraph_style("Heading1"))
        _sc("Ctrl+Alt+2", lambda: self._apply_paragraph_style("Heading2"))
        _sc("Ctrl+Alt+3", lambda: self._apply_paragraph_style("Heading3"))
        _sc("Ctrl+Shift+N", lambda: self._apply_paragraph_style("Normal"))
        _sc("Ctrl+Shift+G", lambda: self._on_command("werd.word_count"))
        _sc("Ctrl+G", lambda: self._on_command("werd.goto_page"))
        _sc("Ctrl+Shift+8", lambda: self._toggle_fmt_btn("werd.show_marks"))

    def _on_escape_key(self) -> None:
        if self._read_mode:
            self._set_read_mode(False)
            return
        if hasattr(self, "find_bar") and self.find_bar.isVisible():
            self._close_find_bar()
            return
        if self._format_painter_fmt is not None:
            if btn := self.ribbon.button("werd.format_painter"):
                btn.setChecked(False)
            self._format_painter_fmt = None
            self.status_left.setText(tr("Sẵn sàng", "Ready", "준비", lang=self._lang))
            return
        super()._on_escape_key()

    def _set_read_mode(self, enabled: bool) -> None:
        self._read_mode = bool(enabled)
        self.ribbon.setVisible(not self._read_mode)
        self.read_mode_bar.setVisible(self._read_mode)
        if self._read_mode:
            self.h_ruler.setVisible(False)
            self.v_ruler.setVisible(False)
            self.nav_pane.setVisible(False)
            self.comments_pane.setVisible(False)
            self.find_bar.setVisible(False)
            self.editor.setReadOnly(True)
            self.paper_frame.setFixedWidth(760)
            self.set_active_status_view("read")
        else:
            self.editor.setReadOnly(self._read_only)
            if self._print_layout:
                self.paper_frame.setFixedWidth(1040 if self._page_setup.get("landscape") else 794)
                self.h_ruler.setVisible(self._show_rulers)
                self.v_ruler.setVisible(self._show_rulers)
                self.set_active_status_view("print")
            else:
                self.paper_frame.setMaximumWidth(16777215)
                self.paper_frame.setMinimumWidth(680)
                self.set_active_status_view("web")
            self._sync_rulers()
        if rm := self.ribbon.button("werd.read_mode"):
            rm.blockSignals(True)
            rm.setChecked(self._read_mode)
            rm.blockSignals(False)

    def _set_show_formatting_marks(self, show: bool) -> None:
        self._show_marks = bool(show)
        opt = self.editor.document().defaultTextOption()
        flags = opt.flags()
        mark_flags = QTextOption.Flag.ShowTabsAndSpaces | QTextOption.Flag.ShowLineAndParagraphSeparators
        if self._show_marks:
            opt.setFlags(flags | mark_flags)
        else:
            opt.setFlags(flags & ~mark_flags)
        self.editor.document().setDefaultTextOption(opt)
        if sm := self.ribbon.button("werd.show_marks"):
            sm.blockSignals(True)
            sm.setChecked(self._show_marks)
            sm.blockSignals(False)

    def apply_highlight_color(self, hex_color: str) -> None:
        if hex_color:
            self._highlight_color = hex_color
            self._apply_char_fmt(lambda f: f.setBackground(QColor(hex_color)))
        else:
            self._apply_char_fmt(lambda f: f.clearBackground())

    def apply_paragraph_shading(self, hex_color: str) -> None:
        """Apply or clear Word 16-compatible paragraph background shading (<w:shd>)."""
        if self._read_only:
            return
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        if hex_color.strip():
            bf.setBackground(QColor(hex_color.strip()))
        else:
            bf.clearBackground()
        cur.mergeBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()

    def apply_paragraph_border(self, hex_color: str, *, bottom_only: bool = False) -> None:
        """Apply or clear Word 16-compatible paragraph border (<w:pBdr>)."""
        if self._read_only:
            return
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        clean = hex_color.strip()
        bf.setProperty(0x100000 + 3, clean)
        bf.setProperty(0x100000 + 8, bool(bottom_only and clean))
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self.editor.viewport().update()
        self._on_doc_modified()

    def apply_paragraph_bottom_border(self, hex_color: str = "#185ABD") -> None:
        """Apply a Word 16 bottom divider border (<w:pBdr><w:bottom .../></w:pBdr>) on active paragraph."""
        self.apply_paragraph_border(hex_color, bottom_only=True)
        self.status_left.setText(
            tr(
                "Đã thêm đường kẻ ngang đáy đoạn",
                "Applied paragraph bottom border",
                "단락 아래쪽 테두리 적용됨",
                lang=self._lang,
            )
        )

    def apply_line_spacing(self, pct: float) -> None:
        """Set proportional line spacing on the active paragraph (<w:spacing w:line>)."""
        if self._read_only:
            return
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setLineHeight(float(pct), 1)
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self.status_left.setText(tr(f"Giãn dòng: {pct / 100:.2f}x", f"Line spacing: {pct / 100:.2f}x", f"줄 간격: {pct / 100:.2f}x", lang=self._lang))
        self._on_doc_modified()

    def apply_space_before_pt(self, pt: float) -> None:
        """Set paragraph space-before in points (<w:spacing w:before>)."""
        if self._read_only:
            return
        val = max(0.0, float(pt))
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setTopMargin(val)
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self.status_left.setText(tr(f"Cách trước đoạn: {int(round(val))}pt", f"Space before: {int(round(val))}pt", f"단락 앞 간격: {int(round(val))}pt", lang=self._lang))
        self._on_doc_modified()

    def apply_space_after_pt(self, pt: float) -> None:
        """Set paragraph space-after in points (<w:spacing w:after>)."""
        if self._read_only:
            return
        val = max(0.0, float(pt))
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setBottomMargin(val)
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self.status_left.setText(tr(f"Cách sau đoạn: {int(round(val))}pt", f"Space after: {int(round(val))}pt", f"단락 뒤 간격: {int(round(val))}pt", lang=self._lang))
        self._on_doc_modified()

    def toggle_keep_with_next(self) -> bool:
        """Toggle Word 16 <w:keepNext/> on active paragraph so headings stay attached to following text."""
        if self._read_only:
            return False
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        nxt = not bool(bf.property(0x100000 + 5))
        bf.setProperty(0x100000 + 5, nxt)
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self.status_left.setText(
            tr(
                "Đã bật giữ cùng đoạn tiếp theo (Keep with Next)" if nxt else "Đã tắt giữ cùng đoạn tiếp theo",
                "Keep with Next: ON" if nxt else "Keep with Next: OFF",
                "다음 단락과 함께 유지: 켜짐" if nxt else "다음 단락과 함께 유지: 꺼짐",
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return nxt

    def toggle_keep_lines_together(self) -> bool:
        """Toggle Word 16 <w:keepLines/> on active paragraph so its lines never split across pages."""
        if self._read_only:
            return False
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        nxt = not bool(bf.property(0x100000 + 7))
        bf.setProperty(0x100000 + 7, nxt)
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self.status_left.setText(
            tr(
                "Đã bật giữ trọn đoạn trên 1 trang (Keep Lines)" if nxt else "Đã tắt giữ trọn đoạn trên 1 trang",
                "Keep Lines Together: ON" if nxt else "Keep Lines Together: OFF",
                "단락 내 줄 분리 방지: 켜짐" if nxt else "단락 내 줄 분리 방지: 꺼짐",
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return nxt

    def toggle_all_caps(self) -> bool:
        """Toggle Word 16 non-destructive All Caps (<w:caps/>) on selection or current word."""
        if self._read_only:
            return False
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.WordUnderCursor)
        is_caps = cur.charFormat().fontCapitalization() == QFont.Capitalization.AllUppercase
        nxt = not is_caps
        cf = QTextCharFormat()
        cf.setFontCapitalization(
            QFont.Capitalization.AllUppercase if nxt else QFont.Capitalization.MixedCase
        )
        cur.mergeCharFormat(cf)
        self.editor.mergeCurrentCharFormat(cf)
        self.status_left.setText(
            tr(
                "Đã bật CHỮ HOA không phá gốc (All Caps)" if nxt else "Đã tắt All Caps",
                "All Caps: ON" if nxt else "All Caps: OFF",
                "모두 대문자: 켜짐" if nxt else "모두 대문자: 꺼짐",
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return nxt

    def toggle_small_caps(self) -> bool:
        """Toggle Word 16 non-destructive Small Caps (<w:smallCaps/>) on selection or current word."""
        if self._read_only:
            return False
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.WordUnderCursor)
        is_sc = cur.charFormat().fontCapitalization() == QFont.Capitalization.SmallCaps
        nxt = not is_sc
        cf = QTextCharFormat()
        cf.setFontCapitalization(QFont.Capitalization.SmallCaps if nxt else QFont.Capitalization.MixedCase)
        cur.mergeCharFormat(cf)
        self.editor.mergeCurrentCharFormat(cf)
        self.status_left.setText(
            tr("Đã bật Chữ HOA nhỏ (Small Caps)" if nxt else "Đã tắt Small Caps", "Small Caps: ON" if nxt else "Small Caps: OFF", "작은 대문자: 켜짐" if nxt else "작은 대문자: 꺼짐", lang=self._lang)
        )
        self._on_doc_modified()
        return nxt

    def toggle_double_strike(self) -> bool:
        """Toggle Word 16 Double Strikethrough (<w:dstrike/>) on selection or current word."""
        if self._read_only:
            return False
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.WordUnderCursor)
        is_ds = bool(cur.charFormat().property(0x100000 + 9))
        nxt = not is_ds
        cf = QTextCharFormat()
        cf.setProperty(0x100000 + 9, nxt)
        cf.setFontStrikeOut(nxt)
        cur.mergeCharFormat(cf)
        self.editor.mergeCurrentCharFormat(cf)
        self.status_left.setText(
            tr("Đã bật Gạch ngang đôi (<w:dstrike/>)" if nxt else "Đã tắt Gạch ngang đôi", "Double Strikethrough: ON" if nxt else "Double Strikethrough: OFF", "이중 취소선: 켜짐" if nxt else "이중 취소선: 꺼짐", lang=self._lang)
        )
        self._on_doc_modified()
        return nxt

    def toggle_char_spacing(self, twips: int = 40) -> int:
        """Toggle Word 16 expanded character spacing (<w:spacing w:val='...'/> in <w:rPr>)."""
        if self._read_only:
            return 0
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.WordUnderCursor)
        cur_cf = cur.charFormat()
        has_sp = cur_cf.fontLetterSpacingType() == QFont.SpacingType.AbsoluteSpacing and abs(float(cur_cf.fontLetterSpacing())) > 0.05
        new_tw = 0 if has_sp else int(twips)
        cf = QTextCharFormat()
        if new_tw != 0:
            cf.setFontLetterSpacingType(QFont.SpacingType.AbsoluteSpacing)
            cf.setFontLetterSpacing(new_tw / 20.0)
        else:
            cf.setFontLetterSpacingType(QFont.SpacingType.PercentageSpacing)
            cf.setFontLetterSpacing(100.0)
        cur.mergeCharFormat(cf)
        self.editor.mergeCurrentCharFormat(cf)
        self.status_left.setText(
            tr(f"Giãn chữ: +{new_tw / 20:.1f}pt" if new_tw else "Giãn chữ: Mặc định", f"Tracking: +{new_tw / 20:.1f}pt" if new_tw else "Tracking: Normal", f"자간: +{new_tw / 20:.1f}pt" if new_tw else "자간: 보통", lang=self._lang)
        )
        self._on_doc_modified()
        return new_tw

    def toggle_right_dot_tab(self, pos_twips: int = 9000, leader: str = "dot") -> int:
        """Toggle Word 16 right-aligned dot-leader tab stop (<w:tabs><w:tab w:val='right' w:leader='dot'/>)."""
        if self._read_only:
            return 0
        from PySide6.QtGui import QTextOption

        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        cur_pos = int(bf.property(0x100000 + 10) or 0)
        new_pos = 0 if cur_pos > 0 else max(720, int(pos_twips))
        bf.setProperty(0x100000 + 10, new_pos)
        bf.setProperty(0x100000 + 11, leader if new_pos > 0 else "")
        if new_pos > 0:
            tab_px = max(80.0, min(620.0, (new_pos / 20.0) * (96.0 / 72.0)))
            bf.setTabPositions([QTextOption.Tab(tab_px, QTextOption.TabType.RightTab)])
        else:
            bf.setTabPositions([])
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self.editor.viewport().update()
        self.status_left.setText(
            tr("Đã bật Tab phải chấm dẫn 6.25\"" if new_pos else "Đã tắt Tab phải chấm dẫn", "Right dot-leader tab ON" if new_pos else "Right dot-leader tab OFF", "오른쪽 점선 탭 켜짐" if new_pos else "오른쪽 점선 탭 꺼짐", lang=self._lang)
        )
        self._on_doc_modified()
        return new_pos

    def toggle_right_indent(self, twips: int = 720) -> int:
        """Toggle Word 16 right paragraph indent (<w:ind w:right='...'/>) and return twips."""
        if self._read_only:
            return 0
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        cur_tw = int(round(max(0.0, float(bf.rightMargin())) * 20.0))
        new_tw = 0 if cur_tw > 10 else max(0, int(twips))
        bf.setRightMargin(new_tw / 20.0)
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self.status_left.setText(
            tr(
                f"Thụt lề phải: {new_tw / 1440:.2f}\"" if new_tw else "Đã tắt thụt lề phải",
                f"Right indent: {new_tw / 1440:.2f}\"" if new_tw else "Right indent OFF",
                f"오른쪽 들여쓰기: {new_tw / 1440:.2f}\"" if new_tw else "오른쪽 들여쓰기 꺼짐",
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return new_tw

    def set_columns_layout(self, columns: int, *, line_between: bool = False) -> tuple[int, bool]:
        """Configure Word 16 multi-column count and optional separator line (<w:cols w:sep='1'/>)."""
        cols = max(1, min(4, int(columns)))
        sep = bool(line_between) and cols > 1
        self._page_setup["columns"] = cols
        self._page_setup["column_line_between"] = sep
        self.status_left.setText(
            tr(
                f"Chia cột: {cols} cột" + (" (có đường kẻ giữa)" if sep else ""),
                f"Columns: {cols}" + (" (line between)" if sep else ""),
                f"단 나누기: {cols}단" + (" (구분선)" if sep else ""),
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return cols, sep

    def set_different_first_page(self, enabled: bool, first_header: str = "", first_footer: str = "") -> bool:
        """Configure Word 16 Different First Page header/footer (<w:titlePg/> + header2/footer2)."""
        self._different_first_page = bool(enabled)
        if self._different_first_page:
            self._first_header_text = str(first_header)
            self._first_footer_text = str(first_footer)
        self.status_left.setText(
            tr(
                "Đã bật Khác trang đầu (<w:titlePg/>)" if self._different_first_page else "Đã tắt Khác trang đầu",
                "Different First Page: ON" if self._different_first_page else "Different First Page: OFF",
                "첫 페이지 다르게 지정: 켜짐" if self._different_first_page else "첫 페이지 다르게 지정: 꺼짐",
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return self._different_first_page

    def _first_page_hf_dialog(self) -> None:
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Đầu / Chân trang khác trang đầu", "Different First Page Header/Footer", "첫 페이지 머리글/바닥글", lang=l))
        dlg.resize(420, 175)
        fl = QFormLayout(dlg)
        chk = QCheckBox(tr("Khác trang đầu (Different First Page / <w:titlePg/>)", "Different First Page (<w:titlePg/>)", "첫 페이지 다르게 지정", lang=l), dlg)
        chk.setChecked(self._different_first_page)
        ed_fh = QLineEdit(self._first_header_text, dlg)
        ed_ff = QLineEdit(self._first_footer_text, dlg)
        fl.addRow(chk)
        fl.addRow(tr("Đầu trang 1:", "First-page header:", "첫 페이지 머리글:", lang=l), ed_fh)
        fl.addRow(tr("Chân trang 1:", "First-page footer:", "첫 페이지 바닥글:", lang=l), ed_ff)
        ok_btn = QPushButton(tr("Áp dụng", "Apply", "적용", lang=l), dlg)
        ok_btn.setProperty("accent", True)
        ok_btn.clicked.connect(dlg.accept)
        fl.addRow(ok_btn)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.set_different_first_page(chk.isChecked(), ed_fh.text(), ed_ff.text())

    def set_underline_style(self, style: str) -> str:
        """Apply Word 16 underline style ('single', 'double', 'dotted', 'dashed', 'wave', or 'none')."""
        if self._read_only:
            return ""
        clean = str(style or "").strip().lower()
        if clean not in ("single", "double", "dotted", "dashed", "wave", "none"):
            clean = "single"
        qt_map = {
            "single": QTextCharFormat.UnderlineStyle.SingleUnderline,
            "double": QTextCharFormat.UnderlineStyle.SingleUnderline,
            "dotted": QTextCharFormat.UnderlineStyle.DotLine,
            "dashed": QTextCharFormat.UnderlineStyle.DashUnderline,
            "wave": QTextCharFormat.UnderlineStyle.WaveUnderline,
            "none": QTextCharFormat.UnderlineStyle.NoUnderline,
        }

        def _apply(f: QTextCharFormat) -> None:
            if clean == "none":
                f.setFontUnderline(False)
                f.setUnderlineStyle(QTextCharFormat.UnderlineStyle.NoUnderline)
                f.setProperty(0x100000 + 13, "")
            else:
                f.setFontUnderline(True)
                f.setUnderlineStyle(qt_map[clean])
                f.setProperty(0x100000 + 13, clean)

        self._apply_char_fmt(_apply)
        self.status_left.setText(
            tr(f"Kiểu gạch chân: {clean}", f"Underline style: {clean}", f"밑줄 스타일: {clean}", lang=self._lang)
        )
        return clean

    def set_different_odd_even(self, enabled: bool, even_header: str = "", even_footer: str = "") -> bool:
        """Configure Word 16 Different Odd & Even Pages (<w:evenAndOddHeaders/> + header3/footer3)."""
        self._different_odd_even = bool(enabled)
        if self._different_odd_even:
            self._even_header_text = str(even_header)
            self._even_footer_text = str(even_footer)
        self.status_left.setText(
            tr(
                "Đã bật Đầu/Chân trang Chẵn/Lẻ khác nhau (<w:evenAndOddHeaders/>)" if self._different_odd_even else "Đã tắt Chẵn/Lẻ khác nhau",
                "Different Odd & Even Pages: ON" if self._different_odd_even else "Different Odd & Even Pages: OFF",
                "짝수/홀수 페이지 다르게: 켜짐" if self._different_odd_even else "짝수/홀수 페이지 다르게: 꺼짐",
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return self._different_odd_even

    def _odd_even_hf_dialog(self) -> None:
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Đầu / Chân trang Chẵn & Lẻ", "Different Odd & Even Headers/Footers", "짝수/홀수 머리글/바닥글", lang=l))
        dlg.resize(420, 175)
        fl = QFormLayout(dlg)
        chk = QCheckBox(tr("Chẵn / Lẻ khác nhau (<w:evenAndOddHeaders/>)", "Different Odd & Even Pages", "짝수/홀수 페이지 다르게", lang=l), dlg)
        chk.setChecked(self._different_odd_even)
        ed_eh = QLineEdit(self._even_header_text, dlg)
        ed_ef = QLineEdit(self._even_footer_text, dlg)
        fl.addRow(chk)
        fl.addRow(tr("Đầu trang chẵn:", "Even-page header:", "짝수 페이지 머리글:", lang=l), ed_eh)
        fl.addRow(tr("Chân trang chẵn:", "Even-page footer:", "짝수 페이지 바닥글:", lang=l), ed_ef)
        ok_btn = QPushButton(tr("Áp dụng", "Apply", "적용", lang=l), dlg)
        ok_btn.setProperty("accent", True)
        ok_btn.clicked.connect(dlg.accept)
        fl.addRow(ok_btn)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.set_different_odd_even(chk.isChecked(), ed_eh.text(), ed_ef.text())

    def set_page_number_start(self, start: int) -> int:
        """Set Word 16 section starting page number (<w:pgNumType w:start='N'/>; 0 = auto)."""
        clean = max(0, min(9999, int(start)))
        self._page_setup["page_number_start"] = clean
        self.status_left.setText(
            tr(
                f"Số trang bắt đầu từ: {clean}" if clean > 0 else "Số trang: Tự động (1)",
                f"Page numbering starts at: {clean}" if clean > 0 else "Page numbering: Auto (1)",
                f"시작 페이지 번호: {clean}" if clean > 0 else "페이지 번호: 자동 (1)",
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return clean

    def _page_number_start_dialog(self) -> None:
        cur = int(self._page_setup.get("page_number_start") or 0)
        val, ok = QInputDialog.getInt(
            self,
            tr("Định dạng Số trang", "Page Number Format", "페이지 번호 서식", lang=self._lang),
            tr("Bắt đầu đánh số trang từ (0 = tự động):", "Start page numbering at (0 = auto):", "시작 페이지 번호 (0 = 자동):", lang=self._lang),
            cur,
            0,
            9999,
            1,
        )
        if ok:
            self.set_page_number_start(val)

    def set_drop_cap(self, lines: int) -> int:
        """Apply Word 16 Drop Cap (<w:framePr w:dropCap='drop' w:lines='N'/>; 0=off, 2..6=lines) to current paragraph."""
        if self._read_only:
            return 0
        clean = 0 if int(lines) < 2 else max(2, min(6, int(lines)))
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setProperty(0x100000 + 16, clean)
        cur.setBlockFormat(bf)
        self.editor.viewport().update()
        self.status_left.setText(
            tr(
                f"Drop Cap: {clean} dòng" if clean >= 2 else "Drop Cap: Tắt",
                f"Drop Cap: {clean} lines" if clean >= 2 else "Drop Cap: Off",
                f"첫 문자 장식: {clean}줄" if clean >= 2 else "첫 문자 장식: 꺼짐",
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return clean

    def set_list_level(self, delta: int) -> int:
        """Adjust Word 16 multi-level list nesting (0..3 -> <w:ilvl w:val='N'/>) on current paragraph."""
        if self._read_only:
            return 0
        cur = self.editor.textCursor()
        blk = cur.block()
        bf = QTextBlockFormat(blk.blockFormat())
        tl = blk.textList()
        if tl is None:
            lf = QTextListFormat()
            lf.setStyle(QTextListFormat.Style.ListDisc)
            lf.setIndent(1)
            tl = cur.createList(lf)
        cur_lvl = int(bf.property(0x100000 + 21) if bf.property(0x100000 + 21) is not None else max(0, tl.format().indent() - 1))
        nxt = max(0, min(3, cur_lvl + int(delta)))
        bf.setProperty(0x100000 + 21, nxt)
        cur.setBlockFormat(bf)
        is_num = tl.format().style() in (
            QTextListFormat.Style.ListDecimal,
            QTextListFormat.Style.ListLowerAlpha,
            QTextListFormat.Style.ListLowerRoman,
        )
        lf2 = QTextListFormat(tl.format())
        lf2.setIndent(nxt + 1)
        if is_num:
            lf2.setStyle((QTextListFormat.Style.ListDecimal, QTextListFormat.Style.ListLowerAlpha, QTextListFormat.Style.ListLowerRoman, QTextListFormat.Style.ListDecimal)[nxt])
        else:
            lf2.setStyle((QTextListFormat.Style.ListDisc, QTextListFormat.Style.ListCircle, QTextListFormat.Style.ListSquare, QTextListFormat.Style.ListDisc)[nxt])
        cur.createList(lf2)
        self.status_left.setText(f"List Level: {nxt}")
        self._on_doc_modified()
        return nxt

    def insert_caption(self, kind: str = "Figure", description: str = "") -> str:
        """Insert a Word 16 auto-numbered Caption paragraph backed by OOXML SEQ field."""
        if self._read_only:
            return ""
        clean_k = kind.strip() or "Figure"
        existing = 0
        blk = self.editor.document().begin()
        while blk.isValid():
            if str(blk.blockFormat().property(0x100000 + 22) or "").strip().lower() == clean_k.lower():
                existing += 1
            blk = blk.next()
        seq_num = existing + 1
        label = f"{clean_k} {seq_num}" + (f": {description.strip()}" if description.strip() else "")
        cur = self.editor.textCursor()
        if cur.hasSelection():
            cur.setPosition(cur.selectionEnd())
        if not cur.atBlockStart():
            cur.movePosition(QTextCursor.MoveOperation.EndOfBlock)
            cur.insertBlock()
        bf = QTextBlockFormat()
        bf.setProperty(0x100000 + 22, clean_k)
        bf.setTopMargin(4.0)
        bf.setBottomMargin(6.0)
        cur.setBlockFormat(bf)
        cf = QTextCharFormat()
        cf.setFontItalic(True)
        cf.setFontPointSize(9.5)
        cf.setForeground(QColor("#475569"))
        cur.insertText(label, cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return label

    def _insert_caption_prompt(self) -> None:
        kind, ok1 = QInputDialog.getItem(self, "Caption", tr("Loại nhãn:", "Caption label:", "캡션 레이블:", lang=self._lang), ["Figure", "Table", "Equation"], 0, False)
        if not ok1:
            return
        desc, ok2 = QInputDialog.getText(self, "Caption", tr("Mô tả chú thích:", "Caption text:", "캡션 설명:", lang=self._lang))
        if ok2:
            self.insert_caption(kind, desc)

    def insert_cross_reference(self, bookmark_name: str, display_text: str = "") -> bool:
        """Insert a Word 16 Cross-Reference (`REF <bookmark> \\h`) linking internally to `#bookmark`."""
        if self._read_only:
            return False
        bm = bookmark_name.strip().lstrip("#")
        if not bm:
            return False
        shown = display_text.strip()
        if not shown:
            blk = self.editor.document().begin()
            while blk.isValid():
                if str(blk.blockFormat().property(0x100000 + 4) or "").strip() == bm:
                    shown = blk.text().strip() or bm
                    break
                blk = blk.next()
            if not shown:
                shown = bm
        cur = self.editor.textCursor()
        cf = QTextCharFormat()
        cf.setAnchor(True)
        cf.setAnchorHref(f"#{bm}")
        cf.setProperty(0x100000 + 23, bm)
        cf.setForeground(QColor("#0F6CBD"))
        cf.setFontUnderline(True)
        cur.insertText(shown, cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return True

    def _insert_cross_ref_prompt(self) -> None:
        bms: list[str] = []
        blk = self.editor.document().begin()
        while blk.isValid():
            nm = str(blk.blockFormat().property(0x100000 + 4) or "").strip()
            if nm and nm not in bms:
                bms.append(nm)
            blk = blk.next()
        if not bms:
            bm, ok = QInputDialog.getText(self, "Cross-Reference", tr("Tên Bookmark mục tiêu:", "Target bookmark name:", "대상 책갈피 이름:", lang=self._lang))
            if ok and bm.strip():
                self.insert_cross_reference(bm.strip())
            return
        bm, ok = QInputDialog.getItem(self, "Cross-Reference", tr("Chọn Bookmark tham chiếu:", "Select target bookmark:", "참조할 책갈피 선택:", lang=self._lang), bms, 0, True)
        if ok and bm.strip():
            self.insert_cross_reference(bm.strip())

    def import_pdf_to_doc(self, pdf_path: str | Path) -> bool:
        """Import a PDF file into HMS-EDOC as an editable Word document via PyMuPDF + Rust OOXML."""
        import tempfile
        from hms_office.epdf.pdf_engine import PdfDocumentEngine

        eng = PdfDocumentEngine()
        try:
            ok, _need = eng.open(pdf_path)
            if not ok:
                return False
            with tempfile.TemporaryDirectory() as td:
                tmp_docx = Path(td) / "pdf_imported.docx"
                eng.export_to_docx(tmp_docx)
                raw = hms_office_core.word_read_docx_json(str(tmp_docx))
            self.load_document_model(json.loads(raw))
            self.status_left.setText(f"Imported PDF: {Path(pdf_path).name}")
            return True
        finally:
            eng.close()

    def _import_pdf_prompt(self) -> None:
        p, _ = QFileDialog.getOpenFileName(self, "Import PDF", "", "PDF Files (*.pdf)")
        if p:
            self.import_pdf_to_doc(p)

    def toggle_widow_control(self, enabled: bool | None = None) -> bool:
        """Toggle Word 16 paragraph Widow/Orphan Control (<w:widowControl/>)."""
        if self._read_only:
            return False
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        nxt = (not bool(bf.property(0x100000 + 17))) if enabled is None else bool(enabled)
        bf.setProperty(0x100000 + 17, nxt)
        cur.setBlockFormat(bf)
        self.status_left.setText(
            tr(
                "Chống mồ côi dòng: Bật" if nxt else "Chống mồ côi dòng: Tắt",
                "Widow/Orphan Control: ON" if nxt else "Widow/Orphan Control: OFF",
                "단락 줄 분리 방지: 켜짐" if nxt else "단락 줄 분리 방지: 꺼짐",
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return nxt

    def set_gutter_twips(self, twips: int) -> int:
        """Set Word 16 binding gutter margin in twips (<w:pgMar w:gutter='...'>)."""
        clean = max(0, min(2880, int(twips)))
        self._page_setup["gutter_twips"] = clean
        self.status_left.setText(
            tr(
                f"Lề đóng gáy (Gutter): {clean / 1440.0:.2f}\"",
                f"Binding Gutter: {clean / 1440.0:.2f}\"",
                f"제본 여백: {clean / 1440.0:.2f}\"",
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return clean

    def set_line_numbering(self, enabled: bool, count_by: int = 1, restart: str = "newPage") -> dict[str, Any]:
        """Configure Word 16 margin line numbering (<w:lnNumType/>)."""
        on = bool(enabled)
        cb = max(1, min(100, int(count_by)))
        rst = restart if restart in ("newPage", "newSection", "continuous") else "newPage"
        self._page_setup["line_numbering"] = on
        self._page_setup["line_num_count_by"] = cb
        self._page_setup["line_num_restart"] = rst
        self.editor.line_numbering = on
        self.editor.line_num_count_by = cb
        self.editor.document().setDocumentMargin(32.0 if on else 4.0)
        self.editor.viewport().update()
        self.status_left.setText(
            tr(
                f"Đánh số dòng: Bật (bước {cb})" if on else "Đánh số dòng: Tắt",
                f"Line Numbering: ON (by {cb})" if on else "Line Numbering: OFF",
                f"줄 번호: 켜짐 ({cb}단위)" if on else "줄 번호: 꺼짐",
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return {
            "line_numbering": on,
            "line_num_count_by": cb,
            "line_num_restart": rst,
        }

    def set_table_banding(self, enabled: bool = True, border_color: str = "") -> bool:
        """Apply Word 16 alternating row banding (<w:tblLook w:noHBand='0'/>) & optional custom border color."""
        if self._read_only:
            return False
        cur = self.editor.textCursor()
        tbl = cur.currentTable()
        if tbl is None:
            return False
        on = bool(enabled)
        bcol = str(border_color or "").strip()
        tfmt = QTextTableFormat(tbl.format())
        tfmt.setProperty(0x100000 + 19, on)
        if bcol:
            tfmt.setProperty(0x100000 + 20, bcol)
            tfmt.setBorderBrush(QColor(bcol))
        tbl.setFormat(tfmt)
        for r_i in range(1, tbl.rows()):
            for c_i in range(tbl.columns()):
                cell = tbl.cellAt(r_i, c_i)
                if cell.row() == r_i and cell.column() == c_i:
                    cf = QTextTableCellFormat(cell.format().toTableCellFormat())
                    if on and r_i % 2 == 1:
                        cf.setBackground(QColor("#F1F5F9"))
                    elif not on and cf.background().color().name().lower() == "#f1f5f9":
                        cf.clearBackground()
                    cell.setFormat(cf)
        self.status_left.setText(
            tr(
                "Đã bật dòng xen kẽ cho bảng (Banded Rows)" if on else "Đã tắt dòng xen kẽ cho bảng",
                "Table Banded Rows: ON" if on else "Table Banded Rows: OFF",
                "표 줄무늬 행: 켜짐" if on else "표 줄무늬 행: 꺼짐",
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return True

    def set_table_row_height_and_padding(self, row_height_twips: int = 0, cell_margin_twips: int = 0) -> bool:
        """Set Word 16 table minimum row height (<w:trHeight>) and cell padding (<w:tblCellMar>) on current table."""
        if self._read_only:
            return False
        cur = self.editor.textCursor()
        tbl = cur.currentTable()
        if tbl is None:
            return False
        rh = max(0, min(14400, int(row_height_twips)))
        cm = max(0, min(1440, int(cell_margin_twips)))
        tfmt = QTextTableFormat(tbl.format())
        tfmt.setProperty(0x100000 + 24, rh)
        tfmt.setProperty(0x100000 + 25, cm)
        if cm > 0:
            tfmt.setCellPadding(max(2.0, cm / 20.0))
        tbl.setFormat(tfmt)
        self._on_doc_modified()
        self.status_left.setText(
            tr(
                f"Đã cập nhật bảng: cao hàng {rh} twips, đệm ô {cm} twips",
                f"Table updated: row height {rh} twips, cell padding {cm} twips",
                f"표 업데이트: 행 높이 {rh} twips, 셀 여백 {cm} twips",
                lang=self._lang,
            )
        )
        return True

    def set_footnote_num_fmt(self, fmt: str) -> str:
        """Set Word 16 footnote numbering format ('decimal', 'lowerRoman', 'upperRoman', 'lowerLetter', 'upperLetter')."""
        clean = str(fmt or "").strip()
        allowed = {"", "decimal", "lowerRoman", "upperRoman", "lowerLetter", "upperLetter"}
        if clean not in allowed:
            clean = "decimal"
        self._footnote_num_fmt = clean
        self._on_doc_modified()
        return self._footnote_num_fmt

    # ── Round 19 Word 16 Parity: Restrict Editing, Mirror Margins, Header/Footer Dist, Border Style & Run Shading ──

    def set_restrict_editing(self, enabled: bool) -> bool:
        """Toggle Word 16 Restrict Editing read-only lock (<w:documentProtection w:edit='readOnly' w:enforcement='1'/>)."""
        self._read_only_protection = bool(enabled)
        self.editor.setReadOnly(self._read_only or self._read_only_protection)
        self._on_doc_modified()
        self.status_left.setText(
            tr("Đã khóa chỉ đọc (Restrict Editing)", "Restrict Editing: Read-Only ON", "편집 제한: 읽기 전용 켜짐", lang=self._lang)
            if self._read_only_protection
            else tr("Đã mở khóa chỉnh sửa", "Restrict Editing OFF", "편집 제한 해제", lang=self._lang)
        )
        return self._read_only_protection

    def set_mirror_margins(self, enabled: bool) -> bool:
        """Toggle Word 16 Mirror Margins for duplex/booklet printing (<w:mirrorMargins/>)."""
        self._mirror_margins = bool(enabled)
        self._on_doc_modified()
        return self._mirror_margins

    def set_header_footer_distance(self, header_twips: int, footer_twips: int) -> tuple[int, int]:
        """Set Word 16 header/footer distance from page edge in twips (<w:pgMar w:header/w:footer>)."""
        hd = max(144, min(4320, int(header_twips)))
        fd = max(144, min(4320, int(footer_twips)))
        self._page_setup["header_dist_twips"] = hd
        self._page_setup["footer_dist_twips"] = fd
        self._on_doc_modified()
        return (hd, fd)

    def set_paragraph_border_style(
        self,
        style: str = "double",
        color: str = "#185ABD",
        *,
        bottom_only: bool = True,
    ) -> bool:
        """Apply Word 16 paragraph border style ('single', 'double', 'dashed', 'dotted') to current paragraph."""
        if self._read_only or self._read_only_protection:
            return False
        norm = str(style or "single").strip().lower()
        if norm not in ("single", "double", "dashed", "dotted"):
            norm = "single"
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setProperty(0x100000 + 3, color if color.startswith("#") else f"#{color}")
        bf.setProperty(0x100000 + 27, norm)
        bf.setProperty(0x100000 + 8, bool(bottom_only))
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return True

    def set_run_shading(self, hex_color: str) -> bool:
        """Apply arbitrary RGB character background shading (<w:shd w:fill='...'/> inside <w:rPr>)."""
        if self._read_only or self._read_only_protection:
            return False
        clean = str(hex_color or "").strip()
        if not clean:
            return False
        if not clean.startswith("#"):
            clean = f"#{clean}"
        cur = self.editor.textCursor()
        fmt = QTextCharFormat()
        fmt.setBackground(QColor(clean))
        cur.mergeCharFormat(fmt)
        self.editor.mergeCurrentCharFormat(fmt)
        self._on_doc_modified()
        return True

    def insert_hyperlink(self, url: str, label: str = "", tooltip: str = "") -> bool:
        """Insert a Word 16 external URL or #Bookmark hyperlink with optional ScreenTip (w:tooltip)."""
        clean_url = str(url or "").strip()
        if self._read_only or not clean_url:
            return False
        cur = self.editor.textCursor()
        disp = str(label or "").strip() or cur.selectedText() or clean_url
        fmt = QTextCharFormat()
        fmt.setAnchor(True)
        fmt.setAnchorHref(clean_url)
        clean_tip = str(tooltip or "").strip()
        if clean_tip:
            fmt.setToolTip(clean_tip)
            fmt.setProperty(0x100000 + 26, clean_tip)
        fmt.setForeground(QColor("#0F6CBD"))
        fmt.setFontUnderline(True)
        cur.insertText(disp, fmt)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return True

    def export_comments_summary(self, dest: str | Path) -> tuple[Path, int]:
        """Export all Word review comments, footnotes, and endnotes to a structured UTF-8 report."""
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        title = self._doc_props.get("doc_title") or (self._current_path.name if self._current_path else "Document")
        lines = [f"# TÓM TẮT NHẬN XÉT & CHÚ THÍCH — {title}", ""]
        lines.append(f"## Nhận xét ({len(self._comments)})")
        for c in self._comments:
            lines.append(f"- [#{c.get('id', '')} | {c.get('author', 'HMS')} | {c.get('date', '')}] {c.get('text', '')}")
        lines.append("")
        lines.append(f"## Chú thích chân trang — Footnotes ({len(self._footnotes)}, fmt={self._footnote_num_fmt or 'decimal'})")
        for f in self._footnotes:
            lines.append(f"- [{f.get('id', '')}] {f.get('text', '')}")
        lines.append("")
        lines.append(f"## Chú thích cuối tài liệu — Endnotes ({len(self._endnotes)})")
        for en in self._endnotes:
            lines.append(f"- [{en.get('id', '')}] {en.get('text', '')}")
        out_p.write_text("\n".join(lines) + "\n", encoding="utf-8")
        total = len(self._comments) + len(self._footnotes) + len(self._endnotes)
        return out_p, total

    def set_doc_properties(
        self,
        *,
        title: str | None = None,
        author: str | None = None,
        subject: str | None = None,
        keywords: str | None = None,
    ) -> dict[str, str]:
        """Update Word 16 core document properties (<cp:coreProperties>)."""
        if title is not None:
            self._doc_props["doc_title"] = title.strip()
        if author is not None:
            self._doc_props["doc_author"] = author.strip()
        if subject is not None:
            self._doc_props["doc_subject"] = subject.strip()
        if keywords is not None:
            self._doc_props["doc_keywords"] = keywords.strip()
        self._on_doc_modified()
        return dict(self._doc_props)

    def _doc_props_dialog(self) -> None:
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Thuộc tính Tài liệu — HMS-EDOC", "Document Properties — HMS-EDOC", "문서 속성 — HMS-EDOC", lang=l))
        dlg.resize(420, 210)
        fl = QFormLayout(dlg)
        ed_title = QLineEdit(self._doc_props.get("doc_title", ""), dlg)
        ed_author = QLineEdit(self._doc_props.get("doc_author", ""), dlg)
        ed_subject = QLineEdit(self._doc_props.get("doc_subject", ""), dlg)
        ed_kw = QLineEdit(self._doc_props.get("doc_keywords", ""), dlg)
        fl.addRow(tr("Tiêu đề (Title):", "Title:", "제목:", lang=l), ed_title)
        fl.addRow(tr("Tác giả (Author):", "Author:", "만든 이:", lang=l), ed_author)
        fl.addRow(tr("Chủ đề (Subject):", "Subject:", "주제:", lang=l), ed_subject)
        fl.addRow(tr("Từ khóa (Keywords):", "Keywords:", "키워드:", lang=l), ed_kw)
        ok_btn = QPushButton(tr("Lưu thuộc tính", "Save Properties", "속성 저장", lang=l), dlg)
        ok_btn.setProperty("accent", True)
        ok_btn.clicked.connect(dlg.accept)
        fl.addRow(ok_btn)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.set_doc_properties(
                title=ed_title.text(),
                author=ed_author.text(),
                subject=ed_subject.text(),
                keywords=ed_kw.text(),
            )
            self.status_left.setText(tr("Đã cập nhật thuộc tính tài liệu", "Document properties updated", "문서 속성이 업데이트됨", lang=l))

    def toggle_first_line_indent(self, twips: int = 720) -> int:
        """Toggle Word 16 first-line paragraph indent (<w:ind w:firstLine>) and return twips."""
        if self._read_only:
            return 0
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        new_twips = 0 if float(bf.textIndent()) > 1.0 else max(0, int(twips))
        bf.setProperty(0x100000 + 6, 0)
        bf.setLeftMargin(0.0)
        bf.setTextIndent(new_twips / 20.0)
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self.status_left.setText(
            tr(
                "Đã bật thụt đầu dòng 0.5\"" if new_twips else "Đã tắt thụt đầu dòng",
                "First-line indent 0.5\" ON" if new_twips else "First-line indent OFF",
                "첫 줄 들여쓰기 0.5\" 켜짐" if new_twips else "첫 줄 들여쓰기 꺼짐",
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return new_twips

    def toggle_hanging_indent(self, twips: int = 720) -> int:
        """Toggle Word 16 hanging indent (<w:ind w:left='720' w:hanging='720'/>) and return twips."""
        if self._read_only:
            return 0
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        cur_hg = int(bf.property(0x100000 + 6) or 0)
        new_twips = 0 if cur_hg > 0 else max(0, int(twips))
        bf.setProperty(0x100000 + 6, new_twips)
        bf.setLeftMargin(new_twips / 20.0 if new_twips else 0.0)
        bf.setTextIndent(-new_twips / 20.0 if new_twips else 0.0)
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self.status_left.setText(
            tr(
                "Đã bật thụt treo 0.5\" (Hanging Indent)" if new_twips else "Đã tắt thụt treo",
                "Hanging indent 0.5\" ON" if new_twips else "Hanging indent OFF",
                "내어쓰기 0.5\" 켜짐" if new_twips else "내어쓰기 꺼짐",
                lang=self._lang,
            )
        )
        self._on_doc_modified()
        return new_twips

    def set_paragraph_bookmark(self, name: str) -> str:
        """Attach or clear a Word 16 bookmark (<w:bookmarkStart>/<w:bookmarkEnd>) on active paragraph."""
        if self._read_only:
            return ""
        raw = name.strip()
        clean = re.sub(r"[^A-Za-z0-9_]+", "_", raw).strip("_")
        if clean and clean[0].isdigit():
            clean = f"BM_{clean}"
        clean = clean[:40]
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setProperty(0x100000 + 4, clean)
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self.editor.viewport().update()
        self._refresh_nav_outline()
        if clean:
            self.nav_pane.setVisible(True)
            self.status_left.setText(tr(f"Đã đặt đánh dấu: {clean}", f"Bookmark set: {clean}", f"책갈피 설정됨: {clean}", lang=self._lang))
        self._on_doc_modified()
        return clean

    def go_to_page(self, page_num: int) -> int:
        target_page = max(1, min(self.count_pages(), int(page_num)))
        cur = self.editor.textCursor()
        cur.setPosition(self._page_starts[target_page - 1])
        self.editor.setTextCursor(cur)
        self.editor.ensureCursorVisible()
        self._refresh_stats()
        return target_page

    def _go_to_page_prompt(self) -> None:
        pages = self.count_pages()
        p, ok = QInputDialog.getInt(
            self,
            tr("Đi tới trang", "Go To Page", "페이지 이동", lang=self._lang),
            tr(f"Số trang (1–{pages}):", f"Page number (1–{pages}):", f"페이지 번호 (1–{pages}):", lang=self._lang),
            self._page_at_cursor(),
            1,
            pages,
        )
        if ok:
            self.go_to_page(p)

    def sort_selected_paragraphs(self, *, descending: bool = False) -> int:
        """Sort selected paragraphs (or full document lines if none selected) A→Z or Z→A."""
        if self._read_only:
            return 0
        doc = self.editor.document()
        cur = self.editor.textCursor()
        frame = cur.currentFrame()
        first, last = cur.selectionStart(), cur.selectionEnd()
        whole = not cur.hasSelection()
        if whole:
            first, last = 0, doc.characterCount()
            frame = doc.rootFrame()
        # Paragraphs change places only with others of the same run of text: a table stays where it is
        groups: list[list[QTextBlock]] = [[]]
        blk = doc.findBlock(first)
        while blk.isValid() and blk.position() <= last:
            if QTextCursor(blk).currentFrame() == frame:
                groups[-1].append(blk)
            elif groups[-1]:
                groups.append([])
            blk = blk.next()
        count = 0
        cur = QTextCursor(doc)
        cur.beginEditBlock()
        for group in reversed([g for g in groups if len(g) > 1]):
            order = sorted((b for b in group if b.text().strip()), key=lambda b: b.text().casefold(), reverse=descending)
            order += [b for b in group if not b.text().strip()]
            count += sum(1 for b in group if b.text().strip())
            if order == group:
                continue
            parts = []
            for b in order:
                cur.setPosition(b.position())
                cur.movePosition(QTextCursor.MoveOperation.EndOfBlock, QTextCursor.MoveMode.KeepAnchor)
                parts.append((QTextBlockFormat(b.blockFormat()), QTextDocumentFragment(cur)))
            starts = [b.position() for b in group]
            for start, (bf, content) in reversed(list(zip(starts, parts))):
                cur.setPosition(start)
                cur.movePosition(QTextCursor.MoveOperation.EndOfBlock, QTextCursor.MoveMode.KeepAnchor)
                cur.removeSelectedText()
                cur.insertFragment(content)
                cur.setBlockFormat(bf)
        cur.endEditBlock()
        if count:
            self._on_doc_modified()
        return count

    def _table_edit_action(self, op: str, shade_hex: str = "") -> bool:
        if self._read_only:
            return False
        cur = self.editor.textCursor()
        tbl = cur.currentTable()
        if tbl is None:
            return False
        cell = tbl.cellAt(cur)
        r, c = cell.row(), cell.column()
        if op == "insert_row_below":
            tbl.insertRows(r + 1, 1)
        elif op == "insert_col_right":
            tbl.insertColumns(c + 1, 1)
        elif op == "delete_row" and tbl.rows() > 1:
            tbl.removeRows(r, 1)
            self.editor.setTextCursor(tbl.cellAt(min(r, tbl.rows() - 1), min(c, tbl.columns() - 1)).firstCursorPosition())
        elif op == "delete_col" and tbl.columns() > 1:
            tbl.removeColumns(c, 1)
            self.editor.setTextCursor(tbl.cellAt(min(r, tbl.rows() - 1), min(c, tbl.columns() - 1)).firstCursorPosition())
        elif op == "shade_cell" and shade_hex:
            cf = QTextTableCellFormat(cell.format().toTableCellFormat())
            cf.setBackground(QColor(shade_hex))
            cell.setFormat(cf)
        elif op == "toggle_header_row":
            tfmt = QTextTableFormat(tbl.format())
            new_cnt = 0 if tfmt.headerRowCount() > 0 else 1
            tfmt.setHeaderRowCount(new_cnt)
            tbl.setFormat(tfmt)
            self.status_left.setText(
                tr(
                    "Đã bật lặp dòng tiêu đề bảng (<w:tblHeader/>)" if new_cnt else "Đã tắt lặp dòng tiêu đề bảng",
                    "Repeat Header Row: ON" if new_cnt else "Repeat Header Row: OFF",
                    "머리글 행 반복: 켜짐" if new_cnt else "머리글 행 반복: 꺼짐",
                    lang=self._lang,
                )
            )
        elif op == "merge_cell_right":
            cur_span = max(1, int(cell.columnSpan()))
            if c + cur_span >= tbl.columns():
                return False
            tbl.mergeCells(r, c, max(1, int(cell.rowSpan())), cur_span + 1)
            self.status_left.setText(tr("Đã gộp ô bảng sang phải (<w:gridSpan/>)", "Merged table cell right (<w:gridSpan/>)", "오른쪽 셀 병합됨", lang=self._lang))
        elif op == "merge_cell_down":
            cur_rspan = max(1, int(cell.rowSpan()))
            if r + cur_rspan >= tbl.rows():
                return False
            tbl.mergeCells(r, c, cur_rspan + 1, max(1, int(cell.columnSpan())))
            self.status_left.setText(tr("Đã gộp ô bảng xuống dưới (<w:vMerge/>)", "Merged table cell down (<w:vMerge/>)", "아래 셀 병합됨", lang=self._lang))
        elif op in ("valign_top", "valign_center", "valign_bottom"):
            va_map = {
                "valign_top": ("top", QTextCharFormat.VerticalAlignment.AlignTop),
                "valign_center": ("center", QTextCharFormat.VerticalAlignment.AlignMiddle),
                "valign_bottom": ("bottom", QTextCharFormat.VerticalAlignment.AlignBottom),
            }
            va_name, qt_va = va_map[op]
            cf = QTextTableCellFormat(cell.format().toTableCellFormat())
            cf.setVerticalAlignment(qt_va)
            cf.setProperty(0x100000 + 12, va_name)
            cell.setFormat(cf)
            self.status_left.setText(tr(f"Căn dọc ô: {va_name}", f"Cell vertical align: {va_name}", f"셀 세로 맞춤: {va_name}", lang=self._lang))
        elif op in ("align_left", "align_center", "align_right"):
            al_map = {
                "align_left": Qt.AlignmentFlag.AlignLeft,
                "align_center": Qt.AlignmentFlag.AlignHCenter,
                "align_right": Qt.AlignmentFlag.AlignRight,
            }
            cc = cell.firstCursorPosition()
            cbf = QTextBlockFormat(cc.blockFormat())
            cbf.setAlignment(al_map[op])
            cc.setBlockFormat(cbf)
        elif op in ("table_align_left", "table_align_center", "table_align_right"):
            ta_map = {
                "table_align_left": ("left", Qt.AlignmentFlag.AlignLeft),
                "table_align_center": ("center", Qt.AlignmentFlag.AlignHCenter),
                "table_align_right": ("right", Qt.AlignmentFlag.AlignRight),
            }
            ta_name, qt_ta = ta_map[op]
            tfmt = QTextTableFormat(tbl.format())
            tfmt.setAlignment(qt_ta)
            tfmt.setProperty(0x100000 + 14, ta_name)
            tbl.setFormat(tfmt)
            self.status_left.setText(tr(f"Căn lề bảng: {ta_name}", f"Table alignment: {ta_name}", f"표 맞춤: {ta_name}", lang=self._lang))
        else:
            return False
        self._on_doc_modified()
        return True

    def set_table_col_widths(self, widths_twips: list[int]) -> list[int]:
        """Assign explicit Word 16 column widths in twips (<w:tblGrid><w:gridCol>) to active table."""
        if self._read_only:
            return []
        cur = self.editor.textCursor()
        tbl = cur.currentTable()
        if tbl is None or not widths_twips:
            return []
        clean = [max(360, int(w)) for w in widths_twips[: tbl.columns()]]
        tfmt = QTextTableFormat(tbl.format())
        tfmt.setProperty(0x100000 + 15, ",".join(str(v) for v in clean))
        from PySide6.QtGui import QTextLength

        constraints = [
            QTextLength(QTextLength.Type.FixedLength, (clean[ci] if ci < len(clean) else clean[-1]) / 20.0 * (96.0 / 72.0))
            for ci in range(tbl.columns())
        ]
        tfmt.setColumnWidthConstraints(constraints)
        tbl.setFormat(tfmt)
        self._on_doc_modified()
        return clean

    def _open_find_bar(self, show_replace: bool) -> None:
        self.find_bar.setVisible(True)
        for w in (self.replace_in, self._rep_one_btn, self._rep_all_btn):
            w.setVisible(show_replace)
        sel = self.editor.textCursor().selectedText().replace("\u2029", "\n")
        if sel and "\n" not in sel and len(sel) <= 80:
            self.find_in.setText(sel)
        self.find_in.setFocus()
        self.find_in.selectAll()
        self._update_find_matches()

    def _close_find_bar(self) -> None:
        self.find_bar.setVisible(False)
        self._find_positions = []
        self._find_cursor_idx = -1
        self.editor.setExtraSelections([])
        self.editor.setFocus()

    def _find_flags(self) -> QTextDocument.FindFlag:
        if self.find_case_chk.isChecked():
            return QTextDocument.FindFlag.FindCaseSensitively
        return QTextDocument.FindFlag(0)

    def _update_find_matches(self) -> None:
        needle = self.find_in.text()
        self._find_positions = []
        self._find_cursor_idx = -1
        if not needle:
            self.editor.setExtraSelections([])
            self.find_count_lbl.setText("0/0")
            return
        doc = self.editor.document()
        flags = self._find_flags()
        extras: list[QTextEdit.ExtraSelection] = []
        hi_fmt = QTextCharFormat()
        hi_fmt.setBackground(QColor("#FDE68A"))
        hi_fmt.setForeground(QColor("#1F1F1F"))
        pos = 0
        while True:
            cur = doc.find(needle, pos, flags)
            if cur.isNull():
                break
            self._find_positions.append((cur.selectionStart(), cur.selectionEnd()))
            es = QTextEdit.ExtraSelection()
            es.cursor = cur
            es.format = hi_fmt
            extras.append(es)
            pos = max(cur.selectionEnd(), pos + 1)
        self.editor.setExtraSelections(extras)
        if self._find_positions:
            self._find_cursor_idx = 0
            self.find_count_lbl.setText(f"1/{len(self._find_positions)}")
        else:
            self.find_count_lbl.setText("0/0")

    def _step_find(self, delta: int) -> None:
        if not self._find_positions:
            self._update_find_matches()
        if not self._find_positions:
            return
        n = len(self._find_positions)
        # From where the cursor is; a match that is already selected is left behind
        cur = self.editor.textCursor()
        here = (cur.selectionStart(), cur.selectionEnd())
        if here in self._find_positions:
            self._find_cursor_idx = (self._find_positions.index(here) + delta) % n
        elif delta < 0:
            before = [i for i, p in enumerate(self._find_positions) if p[0] < here[0]]
            self._find_cursor_idx = before[-1] if before else n - 1
        else:
            self._find_cursor_idx = next((i for i, p in enumerate(self._find_positions) if p[0] >= here[0]), 0)
        start, end = self._find_positions[self._find_cursor_idx]
        cur = self.editor.textCursor()
        cur.setPosition(start)
        cur.setPosition(end, QTextCursor.MoveMode.KeepAnchor)
        self.editor.setTextCursor(cur)
        self.editor.ensureCursorVisible()
        self.find_count_lbl.setText(f"{self._find_cursor_idx + 1}/{n}")

    def _do_replace_one(self) -> None:
        if self._read_only:
            return
        needle = self.find_in.text()
        if not needle:
            return
        cur = self.editor.textCursor()
        sel = cur.selectedText()
        case_sens = self.find_case_chk.isChecked()
        matches_sel = (sel == needle) if case_sens else (sel.lower() == needle.lower())
        if not matches_sel:
            self._step_find(1)
            cur = self.editor.textCursor()
            sel = cur.selectedText()
            matches_sel = (sel == needle) if case_sens else (sel.lower() == needle.lower())
        if matches_sel:
            cur.insertText(self.replace_in.text())
            self._update_find_matches()
            if self._find_positions:
                self._step_find(0)

    def _do_replace_all(self) -> None:
        if self._read_only:
            return
        needle = self.find_in.text()
        if not needle:
            return
        repl = self.replace_in.text()
        doc = self.editor.document()
        flags = self._find_flags()
        cnt = 0
        edit_cur = QTextCursor(doc)
        edit_cur.beginEditBlock()
        pos = 0
        while True:
            found = doc.find(needle, pos, flags)
            if found.isNull():
                break
            found.insertText(repl)
            cnt += 1
            pos = found.position()
        edit_cur.endEditBlock()
        self._update_find_matches()
        self.status_left.setText(
            tr(
                f"Đã thay thế {cnt} kết quả.",
                f"Replaced {cnt} occurrence(s).",
                f"{cnt}개 항목을 바꾸었습니다.",
                lang=self._lang,
            )
        )

    def _maybe_apply_format_painter(self) -> None:
        if self._format_painter_fmt is None or self._read_only:
            return
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            return
        fmt = QTextCharFormat(self._format_painter_fmt)
        self._format_painter_fmt = None
        cur.setCharFormat(fmt)
        if btn := self.ribbon.button("werd.format_painter"):
            btn.blockSignals(True)
            btn.setChecked(False)
            btn.blockSignals(False)
        self.status_left.setText(tr("Đã dán định dạng", "Formatting applied", "서식 적용됨", lang=self._lang))
        self._sync_toolbar_to_cursor()
        self._on_doc_modified()

    def _clear_selection_formatting(self) -> None:
        if self._read_only:
            return
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.WordUnderCursor)
        cf = QTextCharFormat()
        cf.setFontFamilies(["Calibri"])
        cf.setFontPointSize(11.0)
        cf.setFontWeight(QFont.Weight.Normal)
        cf.setFontItalic(False)
        cf.setFontUnderline(False)
        cf.setFontStrikeOut(False)
        cf.setProperty(0x100000 + 9, False)
        cf.setFontLetterSpacingType(QFont.SpacingType.PercentageSpacing)
        cf.setFontLetterSpacing(100.0)
        cf.setFontCapitalization(QFont.Capitalization.MixedCase)
        cf.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignNormal)
        cf.setForeground(QColor("#1F1F1F"))
        cf.clearBackground()
        cur.setCharFormat(cf)
        self.editor.setCurrentCharFormat(cf)
        self._sync_toolbar_to_cursor()
        self._on_doc_modified()

    def _cycle_selection_case(self) -> None:
        if self._read_only:
            return
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.WordUnderCursor)
        txt = cur.selectedText()
        if not txt:
            return
        modes = (
            txt.upper(),
            txt.lower(),
            txt.title(),
            txt[:1].upper() + txt[1:].lower(),
        )
        new_txt = modes[self._case_cycle % len(modes)]
        self._case_cycle += 1
        start = cur.selectionStart()
        cur.insertText(new_txt)
        cur.setPosition(start)
        cur.setPosition(start + len(new_txt), QTextCursor.MoveMode.KeepAnchor)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()

    def _show_editor_context_menu(self, pos: QPoint) -> None:
        l = self._lang
        menu = QMenu(self)
        act_cut = menu.addAction(tr("Cắt (Ctrl+X)", "Cut (Ctrl+X)", "잘라내기 (Ctrl+X)", lang=l))
        act_copy = menu.addAction(tr("Sao chép (Ctrl+C)", "Copy (Ctrl+C)", "복사 (Ctrl+C)", lang=l))
        act_paste = menu.addAction(tr("Dán (Ctrl+V)", "Paste (Ctrl+V)", "붙여넣기 (Ctrl+V)", lang=l))
        menu.addSeparator()
        act_bold = menu.addAction(tr("Đậm (Ctrl+B)", "Bold (Ctrl+B)", "굵게 (Ctrl+B)", lang=l))
        act_italic = menu.addAction(tr("Nghiêng (Ctrl+I)", "Italic (Ctrl+I)", "기울임꼴 (Ctrl+I)", lang=l))
        act_under = menu.addAction(tr("Gạch chân (Ctrl+U)", "Underline (Ctrl+U)", "밑줄 (Ctrl+U)", lang=l))
        act_case = menu.addAction(tr("Đổi HOA/thường", "Change Case", "대/소문자 변경", lang=l))
        act_caps = menu.addAction(tr("CHỮ HOA không phá gốc (All Caps)", "All Caps", "모두 대문자", lang=l))
        act_scaps = menu.addAction(tr("Chữ HOA nhỏ (Small Caps)", "Small Caps", "작은 대문자", lang=l))
        act_ds = menu.addAction(tr("Gạch ngang đôi (Double Strike)", "Double Strike", "이중 취소선", lang=l))
        act_clear = menu.addAction(tr("Xóa định dạng (Ctrl+Space)", "Clear Formatting (Ctrl+Space)", "서식 지우기 (Ctrl+Space)", lang=l))
        act_paint = menu.addAction(tr("Sao chép định dạng", "Format Painter", "서식 복사", lang=l))
        menu.addSeparator()
        act_link = menu.addAction(tr("Chèn liên kết (Ctrl+K)", "Insert Link (Ctrl+K)", "링크 삽입 (Ctrl+K)", lang=l))
        act_bm = menu.addAction(tr("Đặt đánh dấu (Bookmark)...", "Set Bookmark...", "책갈피 설정...", lang=l))
        act_pbdr = menu.addAction(tr("Khung viền đoạn...", "Paragraph Border...", "단락 테두리...", lang=l))
        act_bbdr = menu.addAction(tr("Đường kẻ ngang đáy đoạn", "Bottom Divider Border", "단락 아래쪽 테두리", lang=l))
        act_fl = menu.addAction(tr("Thụt đầu dòng 0.5\"", "Toggle First-Line Indent", "첫 줄 들여쓰기 전환", lang=l))
        act_hg = menu.addAction(tr("Thụt treo 0.5\" (Hanging)", "Toggle Hanging Indent", "내어쓰기 전환", lang=l))
        act_comment = menu.addAction(tr("Thêm bình luận", "Add Comment", "메모 추가", lang=l))
        act_wc = menu.addAction(tr("Đếm từ (Ctrl+Shift+G)", "Word Count (Ctrl+Shift+G)", "단어 수 (Ctrl+Shift+G)", lang=l))
        tbl_acts: dict[object, str] = {}
        tbl = self.editor.textCursor().currentTable()
        if tbl is not None:
            menu.addSeparator()
            tmenu = menu.addMenu(tr("Bảng (Table)", "Table", "표", lang=l))
            tbl_acts[tmenu.addAction(tr("Chèn hàng bên dưới", "Insert Row Below", "아래에 행 삽입", lang=l))] = "insert_row_below"
            tbl_acts[tmenu.addAction(tr("Chèn cột bên phải", "Insert Column Right", "오른쪽에 열 삽입", lang=l))] = "insert_col_right"
            tbl_acts[tmenu.addAction(tr("Xóa hàng hiện tại", "Delete Row", "행 삭제", lang=l))] = "delete_row"
            tbl_acts[tmenu.addAction(tr("Xóa cột hiện tại", "Delete Column", "열 삭제", lang=l))] = "delete_col"
            tbl_acts[tmenu.addAction(tr("Tô nền ô...", "Shade Cell...", "셀 음영...", lang=l))] = "shade_cell"
            tbl_acts[tmenu.addAction(tr("Gộp ô sang phải (Merge Right)", "Merge Cell Right", "오른쪽 셀 병합", lang=l))] = "merge_cell_right"
            tbl_acts[tmenu.addAction(tr("Gộp ô xuống dưới (Merge Down)", "Merge Cell Down", "아래 셀 병합", lang=l))] = "merge_cell_down"
            tbl_acts[tmenu.addAction(tr("Căn trái ô", "Align Cell Left", "셀 왼쪽 맞춤", lang=l))] = "align_left"
            tbl_acts[tmenu.addAction(tr("Căn giữa ô", "Align Cell Center", "셀 가운데 맞춤", lang=l))] = "align_center"
            tbl_acts[tmenu.addAction(tr("Căn phải ô", "Align Cell Right", "셀 오른쪽 맞춤", lang=l))] = "align_right"
            tbl_acts[tmenu.addAction(tr("Căn dọc ô: Trên", "Vertical Align: Top", "세로 맞춤: 위쪽", lang=l))] = "valign_top"
            tbl_acts[tmenu.addAction(tr("Căn dọc ô: Giữa", "Vertical Align: Center", "세로 맞춤: 가운데", lang=l))] = "valign_center"
            tbl_acts[tmenu.addAction(tr("Căn dọc ô: Dưới", "Vertical Align: Bottom", "세로 맞춤: 아래쪽", lang=l))] = "valign_bottom"
            tbl_acts[tmenu.addAction(tr("Căn trái bảng", "Align Table Left", "표 왼쪽 맞춤", lang=l))] = "table_align_left"
            tbl_acts[tmenu.addAction(tr("Căn giữa bảng (<w:jc center>)", "Center Table", "표 가운데 맞춤", lang=l))] = "table_align_center"
            tbl_acts[tmenu.addAction(tr("Căn phải bảng", "Align Table Right", "표 오른쪽 맞춤", lang=l))] = "table_align_right"
            tbl_acts[tmenu.addAction(tr("Lặp dòng tiêu đề bảng (Header Row)", "Repeat Header Row", "머리글 행 반복", lang=l))] = "toggle_header_row"
            tbl_acts[tmenu.addAction(tr("Bật/Tắt Dòng xen kẽ bảng (Banded Rows)", "Toggle Banded Rows", "줄무늬 행 전환", lang=l))] = "toggle_banded_rows"
            tbl_acts[tmenu.addAction(tr("Đổi màu viền bảng...", "Table Border Color...", "표 테두리 색...", lang=l))] = "table_border_color"
        chosen = menu.exec(self.editor.mapToGlobal(pos))
        if chosen in tbl_acts:
            op = tbl_acts[chosen]
            if op == "shade_cell":
                col = QColorDialog.getColor(QColor("#D9E1F2"), self, tr("Màu nền ô", "Cell Shading", "셀 음영", lang=l))
                if col.isValid():
                    self._table_edit_action("shade_cell", col.name())
            elif op == "toggle_banded_rows":
                cur_b = bool(tbl.format().property(0x100000 + 19)) if tbl is not None else False
                self.set_table_banding(not cur_b)
            elif op == "table_border_color":
                col = QColorDialog.getColor(QColor("#185ABD"), self, tr("Màu viền bảng", "Table Border Color", "표 테두리 색", lang=l))
                if col.isValid():
                    cur_b = bool(tbl.format().property(0x100000 + 19)) if tbl is not None else False
                    self.set_table_banding(cur_b, border_color=col.name())
            else:
                self._table_edit_action(op)
            return
        if chosen is act_cut:
            self.editor.cut()
        elif chosen is act_copy:
            self.editor.copy()
        elif chosen is act_paste:
            self.editor.paste()
        elif chosen is act_bold:
            self._toggle_fmt_btn("werd.bold")
        elif chosen is act_italic:
            self._toggle_fmt_btn("werd.italic")
        elif chosen is act_under:
            self._toggle_fmt_btn("werd.underline")
        elif chosen is act_case:
            self._cycle_selection_case()
        elif chosen is act_caps:
            self.toggle_all_caps()
        elif chosen is act_scaps:
            self.toggle_small_caps()
        elif chosen is act_ds:
            self.toggle_double_strike()
        elif chosen is act_clear:
            self._clear_selection_formatting()
        elif chosen is act_paint:
            self._toggle_fmt_btn("werd.format_painter")
        elif chosen is act_link:
            self._on_command("werd.hyperlink")
        elif chosen is act_bm:
            self._on_command("werd.bookmark")
        elif chosen is act_pbdr:
            col = QColorDialog.getColor(QColor("#185ABD"), self, tr("Màu khung viền đoạn", "Paragraph Border Color", "단락 테두리 색", lang=l))
            if col.isValid():
                self.apply_paragraph_border(col.name())
        elif chosen is act_bbdr:
            self.apply_paragraph_bottom_border("#185ABD")
        elif chosen is act_fl:
            self.toggle_first_line_indent()
        elif chosen is act_hg:
            self.toggle_hanging_indent()
        elif chosen is act_comment:
            self._on_command("werd.add_comment")
        elif chosen is act_wc:
            self._on_command("werd.word_count")

    def _apply_char_fmt(self, fn) -> None:
        if self._read_only:
            return
        cur = self.editor.textCursor()
        fmt = QTextCharFormat()
        fn(fmt)
        cur.mergeCharFormat(fmt)
        self.editor.mergeCurrentCharFormat(fmt)
        self.editor.setFocus()

    def _apply_font_family(self, family: str) -> None:
        if family.strip():
            self._apply_char_fmt(lambda f: f.setFontFamilies([family.strip()]))

    def _apply_font_size(self, pt_text: str) -> None:
        try:
            pt = float(pt_text)
        except ValueError:
            return
        if 6.0 <= pt <= 96.0:
            self._apply_char_fmt(lambda f: f.setFontPointSize(pt))

    def _apply_paragraph_style(self, style_id: str) -> None:
        if self._read_only:
            return
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setProperty(0x100000 + 1, style_id)
        bf.setProperty(0x100000 + 5, style_id in ("Heading1", "Heading2", "Heading3"))
        cur.setBlockFormat(bf)
        if style_id in STYLE_FONT_PT:
            pt, is_bold, hex_col = STYLE_FONT_PT[style_id]
            cf = QTextCharFormat()
            cf.setFontPointSize(pt)
            cf.setFontWeight(QFont.Weight.Bold if is_bold else QFont.Weight.Normal)
            cf.setForeground(QColor(hex_col))
            if not cur.hasSelection():
                cur.select(QTextCursor.SelectionType.BlockUnderCursor)
            cur.mergeCharFormat(cf)
        else:
            cf = QTextCharFormat()
            cf.setFontPointSize(11.0)
            cf.setFontWeight(QFont.Weight.Normal)
            cf.setForeground(QColor("#1F1F1F"))
            if not cur.hasSelection():
                cur.select(QTextCursor.SelectionType.BlockUnderCursor)
            cur.mergeCharFormat(cf)
        if not cur.block().text():
            self.editor.mergeCurrentCharFormat(cf)
        self._refresh_nav_outline()

    def _toggle_list(self, numbered: bool) -> None:
        if self._read_only:
            return
        cur = self.editor.textCursor()
        style = QTextListFormat.Style.ListDecimal if numbered else QTextListFormat.Style.ListDisc
        found = cur.currentList()
        bullets = (QTextListFormat.Style.ListDisc, QTextListFormat.Style.ListCircle, QTextListFormat.Style.ListSquare)
        if found is not None and (found.format().style() in bullets) == numbered:
            # The other kind of list
            lf = QTextListFormat()
            lf.setStyle(style)
            lf.setIndent(found.format().indent())
            cur.createList(lf)
        elif found is not None:
            cur.beginEditBlock()
            blk = self.editor.document().findBlock(cur.selectionStart())
            while blk.isValid() and blk.position() <= cur.selectionEnd():
                if blk.textList() is not None:
                    blk.textList().remove(blk)
                    bf = QTextBlockFormat()
                    bf.setIndent(0)
                    QTextCursor(blk).mergeBlockFormat(bf)
                blk = blk.next()
            cur.endEditBlock()
        else:
            lf = QTextListFormat()
            lf.setStyle(style)
            cur.createList(lf)

    def _change_indent(self, fn: Callable[[int], int]) -> None:
        cur = self.editor.textCursor()
        blk = self.editor.document().findBlock(cur.selectionStart())
        end = cur.selectionEnd()
        cur.beginEditBlock()
        while blk.isValid() and blk.position() <= end:
            bf = QTextBlockFormat()
            bf.setIndent(fn(blk.blockFormat().indent()))
            QTextCursor(blk).mergeBlockFormat(bf)
            blk = blk.next()
        cur.endEditBlock()
        self._on_doc_modified()

    def _insert_table_prompt(self) -> None:
        if self._read_only:
            return
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Chèn Bảng", "Insert Table", "표 삽입", lang=l))
        fl = QFormLayout(dlg)
        rspin = QSpinBox(dlg)
        rspin.setRange(1, 50)
        rspin.setValue(3)
        cspin = QSpinBox(dlg)
        cspin.setRange(1, 20)
        cspin.setValue(4)
        fl.addRow(tr("Số hàng:", "Rows:", "행 수:", lang=l), rspin)
        fl.addRow(tr("Số cột:", "Columns:", "열 수:", lang=l), cspin)
        ok = QPushButton(tr("Chèn bảng", "Insert Table", "표 삽입", lang=l), dlg)
        ok.setProperty("accent", True)
        ok.clicked.connect(dlg.accept)
        fl.addRow(ok)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            tf = QTextTableFormat()
            tf.setBorder(1.0)
            tf.setBorderStyle(QTextFrameFormat.BorderStyle.BorderStyle_Solid)
            tf.setBorderBrush(QColor("#94A3B8"))
            tf.setCellPadding(5.0)
            tf.setCellSpacing(0.0)
            tf.setHeaderRowCount(1)
            tbl = self.editor.textCursor().insertTable(rspin.value(), cspin.value(), tf)
            if tbl is not None:
                self.editor.setTextCursor(tbl.cellAt(0, 0).firstCursorPosition())

    def _insert_image_prompt(self) -> None:
        if self._read_only:
            return
        p, _ = QFileDialog.getOpenFileName(
            self,
            tr("Chèn hình ảnh", "Insert Image", "이미지 삽입", lang=self._lang),
            "",
            tr("Ảnh (*.png *.jpg *.jpeg *.bmp)", "Images (*.png *.jpg *.jpeg *.bmp)", "이미지 (*.png *.jpg *.jpeg *.bmp)", lang=self._lang),
        )
        if not p:
            return
        self.editor.insert_picture(QImage(p), Path(p).name)

    def _find_replace_dialog(self, show_replace: bool) -> None:
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(
            tr("Tìm và Thay thế", "Find and Replace", "찾기 및 바꾸기", lang=l)
            if show_replace
            else tr("Tìm kiếm", "Find", "찾기", lang=l)
        )
        fl = QFormLayout(dlg)
        find_in = QLineEdit(dlg)
        rep_in = QLineEdit(dlg)
        fl.addRow(tr("Tìm:", "Find:", "찾기:", lang=l), find_in)
        if show_replace:
            fl.addRow(tr("Thay bằng:", "Replace with:", "바꿀 내용:", lang=l), rep_in)
        row = QHBoxLayout()
        fn_btn = QPushButton(tr("Tìm tiếp", "Find Next", "다음 찾기", lang=l), dlg)
        fn_btn.clicked.connect(lambda: self.editor.find(find_in.text()))
        row.addWidget(fn_btn)
        if show_replace:
            ra_btn = QPushButton(tr("Thay tất cả", "Replace All", "모두 바꾸기", lang=l), dlg)
            ra_btn.setProperty("accent", True)

            def _rep_all() -> None:
                needle = find_in.text()
                if not needle or self._read_only:
                    return
                txt = self.editor.toPlainText()
                cnt = txt.count(needle)
                if cnt > 0:
                    cur = QTextCursor(self.editor.document())
                    cur.beginEditBlock()
                    pos = 0
                    while True:
                        found = self.editor.document().find(needle, pos)
                        if found.isNull():
                            break
                        found.insertText(rep_in.text())
                        pos = found.position()
                    cur.endEditBlock()
                QMessageBox.information(
                    dlg,
                    "HMS-EDOC",
                    tr(f"Đã thay thế {cnt} kết quả.", f"Replaced {cnt} occurrence(s).", f"{cnt}개 항목을 바꾸었습니다.", lang=self._lang),
                )

            ra_btn.clicked.connect(_rep_all)
            row.addWidget(ra_btn)
        fl.addRow(row)
        dlg.exec()

    def _add_comment_prompt(self) -> None:
        txt, ok = QInputDialog.getText(
            self,
            tr("Thêm bình luận", "Add Comment", "메모 추가", lang=self._lang),
            tr("Nội dung bình luận:", "Comment text:", "메모 내용:", lang=self._lang),
        )
        if not ok or not txt.strip():
            return
        cid = max(self._new_note_id("comments"), 1)
        self._comments.append(
            {
                "id": cid,
                "anchored": self._mark_comment(cid),
                "author": os.environ.get("USERNAME", "User"),
                "date": _dt.datetime.now(_dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
                "text": txt.strip(),
                "block_index": 0,
            }
        )
        self._refresh_comments_list()
        self.comments_pane.setVisible(True)
        self._on_doc_modified()

    def _new_note_id(self, kind: str) -> int:
        """Return a number that no comment or note has, not even a deleted one whose mark is still in the text."""
        prop = {"comments": COMMENT_IDS, "footnotes": FOOTNOTE_REF, "endnotes": ENDNOTE_REF}[kind]
        used = [int(n.get("id") or 0) for n in getattr(self, f"_{kind}")]
        whole = QTextCursor(self.editor.document())
        whole.select(QTextCursor.SelectionType.Document)
        for _start, _end, cf in self._selected_formats(whole):
            used += [int(v) for v in str(cf.property(prop) or "").split(",") if v]
        return max(used, default=-1 if kind == "comments" else 0) + 1

    def _mark_comment(self, cid: int, like: int | None = None, block: int | None = None) -> bool:
        """Tie comment ``cid`` to the text of comment ``like``, of a block, or to the selection or paragraph."""
        cur = self.editor.textCursor()
        if like is not None:
            cur.select(QTextCursor.SelectionType.Document)
        elif block is not None or not cur.hasSelection():
            blk = self.editor.document().findBlockByNumber(block) if block is not None else cur.block()
            if not blk.isValid():
                return False
            cur.setPosition(blk.position())
            cur.movePosition(QTextCursor.MoveOperation.EndOfBlock, QTextCursor.MoveMode.KeepAnchor)
            if not blk.text():
                bf = QTextBlockFormat()
                ids = str(blk.blockFormat().property(COMMENT_IDS) or "")
                bf.setProperty(COMMENT_IDS, f"{ids},{cid}".strip(","))
                cur.mergeBlockFormat(bf)
                return True
        marked = False
        for start, end, cf in self._selected_formats(cur):
            ids = str(cf.property(COMMENT_IDS) or "")
            if like is not None and str(like) not in ids.split(","):
                continue
            part = QTextCursor(cur)
            part.setPosition(start)
            part.setPosition(end, QTextCursor.MoveMode.KeepAnchor)
            mark = QTextCharFormat()
            mark.setProperty(COMMENT_IDS, f"{ids},{cid}".strip(","))
            part.mergeCharFormat(mark)
            marked = True
        return marked

    def _remove_note_marker(self, prop: int, note_id: int) -> None:
        whole = QTextCursor(self.editor.document())
        whole.select(QTextCursor.SelectionType.Document)
        marker = note_marker(prop, note_id)
        for start, end, cf in reversed(self._selected_formats(whole)):
            if int(cf.property(prop) or 0) != note_id:
                continue
            whole.setPosition(start)
            whole.setPosition(end, QTextCursor.MoveMode.KeepAnchor)
            at = whole.selectedText().find(marker)
            if at >= 0:
                whole.setPosition(start + at)
                whole.setPosition(start + at + len(marker), QTextCursor.MoveMode.KeepAnchor)
                whole.removeSelectedText()

    def _refresh_comments_list(self) -> None:
        self.comments_list.clear()
        for c in self._comments:
            self.comments_list.addItem(f"#{c['id']} ({c['author']}): {c['text']}")

    def _delete_selected_comment(self) -> None:
        row = self.comments_list.currentRow()
        if 0 <= row < len(self._comments):
            self._comments.pop(row)
            self._refresh_comments_list()
            self._on_doc_modified()

    def _refresh_footnotes_list(self) -> None:
        if not hasattr(self, "footnotes_list"):
            return
        self.footnotes_list.clear()
        for f in self._footnotes:
            it = QListWidgetItem(f"[{f.get('id', 1)}] {f.get('text', '')}")
            it.setData(Qt.ItemDataRole.UserRole, int(f.get("block_index", 0)))
            self.footnotes_list.addItem(it)

    def _jump_to_footnote(self, item: QListWidgetItem) -> None:
        self._jump_to_note(self.footnotes_list.row(item), self._footnotes, FOOTNOTE_REF)

    def _jump_to_note(self, row: int, notes: list[dict[str, Any]], prop: int) -> None:
        note_id = int(notes[row].get("id") or 0) if 0 <= row < len(notes) else 0
        cur = QTextCursor(self.editor.document())
        cur.select(QTextCursor.SelectionType.Document)
        for start, _end, cf in self._selected_formats(cur):
            if note_id and int(cf.property(prop) or 0) == note_id:
                cur.setPosition(start)
                self.editor.setTextCursor(cur)
                self.editor.ensureCursorVisible()
                return

    def _edit_selected_footnote(self) -> None:
        if self._read_only or not hasattr(self, "footnotes_list"):
            return
        row = self.footnotes_list.currentRow()
        if not (0 <= row < len(self._footnotes)):
            return
        cur_txt = str(self._footnotes[row].get("text") or "")
        new_txt, ok = QInputDialog.getText(
            self,
            tr("Sửa chú thích chân trang", "Edit Footnote", "각주 편집", lang=self._lang),
            tr("Nội dung chú thích:", "Footnote text:", "각주 내용:", lang=self._lang),
            text=cur_txt,
        )
        if ok and new_txt.strip():
            self._footnotes[row]["text"] = new_txt.strip()
            self._refresh_footnotes_list()
            self._on_doc_modified()

    def delete_footnote(self, idx: int) -> bool:
        """Delete footnote at list index ``idx`` and refresh the Footnotes list."""
        if self._read_only or not (0 <= idx < len(self._footnotes)):
            return False
        self._remove_note_marker(FOOTNOTE_REF, int(self._footnotes.pop(idx).get("id") or 0))
        self._refresh_footnotes_list()
        self._on_doc_modified()
        return True

    def _delete_selected_footnote(self) -> None:
        if hasattr(self, "footnotes_list"):
            self.delete_footnote(self.footnotes_list.currentRow())

    def _refresh_endnotes_list(self) -> None:
        if not hasattr(self, "endnotes_list"):
            return
        self.endnotes_list.clear()
        for en in self._endnotes:
            it = QListWidgetItem(f"[e{en.get('id', 1)}] {en.get('text', '')}")
            it.setData(Qt.ItemDataRole.UserRole, int(en.get("block_index", 0)))
            self.endnotes_list.addItem(it)

    def _jump_to_endnote(self, item: QListWidgetItem) -> None:
        self._jump_to_note(self.endnotes_list.row(item), self._endnotes, ENDNOTE_REF)

    def _edit_selected_endnote(self) -> None:
        if self._read_only or not hasattr(self, "endnotes_list"):
            return
        row = self.endnotes_list.currentRow()
        if not (0 <= row < len(self._endnotes)):
            return
        cur_txt = str(self._endnotes[row].get("text") or "")
        new_txt, ok = QInputDialog.getText(
            self,
            tr("Sửa chú thích cuối tài liệu", "Edit Endnote", "미주 편집", lang=self._lang),
            tr("Nội dung chú thích cuối tài liệu:", "Endnote text:", "미주 내용:", lang=self._lang),
            text=cur_txt,
        )
        if ok and new_txt.strip():
            self._endnotes[row]["text"] = new_txt.strip()
            self._refresh_endnotes_list()
            self._on_doc_modified()

    def delete_endnote(self, idx: int) -> bool:
        """Delete endnote at list index ``idx`` and refresh the Endnotes list."""
        if self._read_only or not (0 <= idx < len(self._endnotes)):
            return False
        self._remove_note_marker(ENDNOTE_REF, int(self._endnotes.pop(idx).get("id") or 0))
        self._refresh_endnotes_list()
        self._on_doc_modified()
        return True

    def _delete_selected_endnote(self) -> None:
        if hasattr(self, "endnotes_list"):
            self.delete_endnote(self.endnotes_list.currentRow())

    def add_endnote(self, text: str) -> dict[str, Any]:
        """Insert a Word 16 endnote (<w:endnoteReference> + word/endnotes.xml) at the current paragraph."""
        if self._read_only or not text.strip():
            return {}
        cur = self.editor.textCursor()
        blk_idx = max(0, cur.blockNumber())
        en_id = self._new_note_id("endnotes")
        own = QTextCharFormat(cur.charFormat())
        sup = QTextCharFormat(own)
        sup.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSuperScript)
        sup.setForeground(QColor("#7C3AED"))
        sup.setProperty(ENDNOTE_REF, en_id)
        cur.insertText(f"[e{en_id}]", sup)
        norm = own
        cur.setCharFormat(norm)
        self.editor.setTextCursor(cur)
        entry = {"id": en_id, "text": text.strip(), "block_index": blk_idx, "anchored": True}
        self._endnotes.append(entry)
        self._refresh_endnotes_list()
        self.comments_pane.setVisible(True)
        self._on_doc_modified()
        self.status_left.setText(
            tr(f"Đã chèn chú thích cuối tài liệu [e{en_id}]", f"Inserted endnote [e{en_id}]", f"미주 [e{en_id}] 삽입됨", lang=self._lang)
        )
        return entry

    def _insert_endnote_prompt(self) -> None:
        if self._read_only:
            return
        txt, ok = QInputDialog.getText(
            self,
            tr("Chèn Chú thích cuối tài liệu (Endnote)", "Insert Endnote", "미주 삽입", lang=self._lang),
            tr("Nội dung chú thích cuối tài liệu:", "Endnote text:", "미주 내용:", lang=self._lang),
        )
        if ok and txt.strip():
            self.add_endnote(txt.strip())

    def _mail_merge_load(self) -> None:
        p, _ = QFileDialog.getOpenFileName(
            self,
            tr("Chọn bảng nguồn dữ liệu (HMS-ECELL / CSV)", "Select Data Source Workbook (HMS-ECELL / CSV)", "데이터 원본 통합 문서 선택 (HMS-ECELL / CSV)", lang=self._lang),
            "",
            tr("Bảng tính (*.csv *.xlsx);;Tất cả (*.*)", "Spreadsheets (*.csv *.xlsx);;All Files (*.*)", "스프레드시트 (*.csv *.xlsx);;모든 파일 (*.*)", lang=self._lang),
        )
        if not p:
            return
        try:
            rows = read_records(Path(p))
        except Exception as exc:
            QMessageBox.warning(
                self,
                "HMS-EDOC",
                tr(f"Không đọc được tệp dữ liệu: {exc}", f"Failed to read the data file: {exc}", f"데이터 파일을 읽을 수 없습니다: {exc}", lang=self._lang),
            )
            return
        if not rows:
            QMessageBox.information(self, "HMS-EDOC", tr("Không có dòng dữ liệu nào để trộn.", "No data rows found to merge.", "병합할 데이터 행이 없습니다.", lang=self._lang))
            return
        self._merge_rows = rows
        self._merge_fields = list(rows[0].keys())
        self.status_left.setText(
            tr(
                f"Đã nạp Mail Merge: {len(rows)} bản ghi ({', '.join(self._merge_fields[:5])})",
                f"Mail Merge loaded: {len(rows)} record(s) ({', '.join(self._merge_fields[:5])})",
                f"메일 병합 로드됨: {len(rows)}건 ({', '.join(self._merge_fields[:5])})",
                lang=self._lang,
            )
        )

    def _mail_merge_insert_field(self) -> None:
        if not self._merge_fields:
            QMessageBox.information(
                self,
                "HMS-EDOC",
                tr("Vui lòng nhấn 'Nạp Excel/CSV' trước.", "Please load an Excel/CSV data source first.", "먼저 Excel/CSV 원본을 불러오세요.", lang=self._lang),
            )
            return
        field, ok = QInputDialog.getItem(
            self,
            tr("Chèn trường Mail Merge", "Insert Mail Merge Field", "메일 병합 필드 삽입", lang=self._lang),
            tr("Chọn cột:", "Select column:", "열 선택:", lang=self._lang),
            self._merge_fields,
            0,
            False,
        )
        if ok and field:
            self.editor.textCursor().insertText(f"{{{{{field}}}}}")

    def _mail_merge_export(self) -> None:
        if not self._merge_rows:
            QMessageBox.information(
                self,
                "HMS-EDOC",
                tr("Chưa có dữ liệu nguồn Mail Merge.", "No Mail Merge data source loaded.", "로드된 메일 병합 데이터가 없습니다.", lang=self._lang),
            )
            return
        out_dir = QFileDialog.getExistingDirectory(
            self,
            tr("Chọn thư mục lưu các file sau trộn thư", "Select Folder for Merged Documents", "병합된 문서를 저장할 폴더 선택", lang=self._lang),
        )
        if not out_dir:
            return
        base_model = self.to_document_model()
        dest_root = Path(out_dir)
        for idx, rec in enumerate(self._merge_rows, start=1):
            m = json.loads(json.dumps(base_model))
            for para in all_paragraphs(m["blocks"]):
                fill_runs(para.get("runs") or [], rec)
            for table in all_tables(m["blocks"]):
                for cell in (cell for row in table["rows"] for cell in row):
                    cell["text"] = blocks_text(cell.get("blocks") or [])
            for key, value in m.items():
                if key.endswith(("header_text", "footer_text")):
                    m[key] = fill_text(value, rec)
            out_file = dest_root / f"Merged_{idx:03d}.docx"
            self._write_docx(m, out_file)
        QMessageBox.information(
            self,
            "HMS-EDOC",
            tr(
                f"Đã xuất {len(self._merge_rows)} tệp .docx vào:\n{dest_root}",
                f"Exported {len(self._merge_rows)} .docx file(s) to:\n{dest_root}",
                f"{len(self._merge_rows)}개의 .docx 파일을 내보냈습니다:\n{dest_root}",
                lang=self._lang,
            ),
        )

    def _ribbon_actions(self) -> dict[str, Callable[[], object]]:
        """Buttons that call one function each; the longer ones are in the command function below."""
        return {
            **self._extra_actions(),
            "werd.cross_ref": self._insert_cross_ref_prompt,
            "werd.drop_cap": self._toggle_drop_cap,
            "werd.equation": self._insert_equation_prompt,
            "werd.line_numbers": lambda: self.set_line_numbering(not bool(self._page_setup.get("line_numbering"))),
            "werd.hyphenation": self._toggle_hyphenation,
            "werd.gutter": lambda: self.set_gutter_twips(0 if int(self._page_setup.get("gutter_twips") or 0) > 0 else 720),
            "werd.first_line": self.toggle_first_line_indent,
            "werd.hanging": self.toggle_hanging_indent,
            "werd.right_indent": self.toggle_right_indent,
            "werd.keep_next": self.toggle_keep_with_next,
            "werd.keep_lines": self.toggle_keep_lines_together,
            "werd.widow": self.toggle_widow_control,
            "werd.endnote": self._insert_endnote_prompt,
            "werd.caption": self._insert_caption_prompt,
            "werd.restrict_edit": lambda: self.set_restrict_editing(not self._read_only_protection),
            "werd.zoom_in": lambda: self.zoom_slider.setValue(self.zoom_slider.value() + 10),
            "werd.zoom_out": lambda: self.zoom_slider.setValue(self.zoom_slider.value() - 10),
            "werd.zoom_100": lambda: self.zoom_slider.setValue(100),
        }

    def _toggle_drop_cap(self) -> None:
        self.set_drop_cap(0 if int(self.editor.textCursor().blockFormat().property(0x100000 + 16) or 0) else 3)

    def _toggle_hyphenation(self) -> None:
        on = bool(self.set_hyphenation_and_tabs(auto_hyphenation=not self._auto_hyphenation)["auto_hyphenation"])
        self.status_left.setText(
            tr("Gạch nối từ: Bật", "Hyphenation: ON", "하이픈 넣기: 켜짐", lang=self._lang)
            if on
            else tr("Gạch nối từ: Tắt", "Hyphenation: OFF", "하이픈 넣기: 꺼짐", lang=self._lang)
        )

    def _insert_equation_prompt(self) -> None:
        if self._read_only:
            return
        txt, ok = QInputDialog.getText(
            self,
            tr("Chèn công thức", "Insert Equation", "수식 삽입", lang=self._lang),
            tr("Công thức (ví dụ: a^2 + b^2 = c^2):", "Equation (for example: a^2 + b^2 = c^2):", "수식 (예: a^2 + b^2 = c^2):", lang=self._lang),
        )
        if ok and txt.strip():
            self.insert_equation(txt.strip())

    def _on_command(self, cmd_id: str) -> None:
        if (action := self._ribbon_actions().get(cmd_id)) is not None:
            action()
            return
        if cmd_id == "werd.save":
            self.save_document()
        elif cmd_id == "werd.undo":
            self.editor.undo()
        elif cmd_id == "werd.redo":
            self.editor.redo()
        elif cmd_id == "werd.export_pdf":
            self.export_pdf_dialog()
        elif cmd_id == "werd.paste":
            self.editor.paste()
        elif cmd_id == "werd.cut":
            self.editor.cut()
        elif cmd_id == "werd.copy":
            self.editor.copy()
        elif cmd_id == "werd.font_color":
            c = QColorDialog.getColor(QColor("#1F1F1F"), self, "Chọn màu chữ")
            if c.isValid():
                self._apply_char_fmt(lambda f: f.setForeground(c))
        elif cmd_id == "werd.highlight":
            self.apply_highlight_color(self._highlight_color)
        elif cmd_id == "werd.align_left":
            self.editor.setAlignment(Qt.AlignmentFlag.AlignLeft)
        elif cmd_id == "werd.align_center":
            self.editor.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        elif cmd_id == "werd.align_right":
            self.editor.setAlignment(Qt.AlignmentFlag.AlignRight)
        elif cmd_id == "werd.align_justify":
            self.editor.setAlignment(Qt.AlignmentFlag.AlignJustify)
        elif cmd_id == "werd.bullets":
            self._toggle_list(False)
        elif cmd_id == "werd.numbering":
            self._toggle_list(True)
        elif cmd_id == "werd.style_normal":
            self._apply_paragraph_style("Normal")
        elif cmd_id == "werd.style_title":
            self._apply_paragraph_style("Title")
        elif cmd_id == "werd.style_h1":
            self._apply_paragraph_style("Heading1")
        elif cmd_id == "werd.style_h2":
            self._apply_paragraph_style("Heading2")
        elif cmd_id == "werd.style_h3":
            self._apply_paragraph_style("Heading3")
        elif cmd_id == "werd.style_quote":
            self._apply_paragraph_style("Quote")
        elif cmd_id == "werd.goto_page":
            self._go_to_page_prompt()
        elif cmd_id == "werd.sort_paras":
            n = self.sort_selected_paragraphs(descending=False)
            self.status_left.setText(tr(f"Đã sắp xếp {n} đoạn A→Z", f"Sorted {n} paragraph(s) A→Z", f"{n}개 단락 A→Z 정렬 완료", lang=self._lang))
        elif cmd_id == "werd.para_shading":
            c = QColorDialog.getColor(QColor("#EFF6FF"), self, tr("Màu tô nền đoạn", "Paragraph Shading Color", "단락 음영 색", lang=self._lang))
            if c.isValid():
                self.apply_paragraph_shading(c.name())
        elif cmd_id == "werd.find":
            self._open_find_bar(show_replace=False)
        elif cmd_id == "werd.replace":
            self._open_find_bar(show_replace=True)
        elif cmd_id == "werd.clear_fmt":
            self._clear_selection_formatting()
        elif cmd_id == "werd.change_case":
            self._cycle_selection_case()
        elif cmd_id == "werd.indent_dec":
            self._change_indent(lambda n: max(0, n - 1))
        elif cmd_id == "werd.page_number":
            self.footer_edit.setText(tr("Trang {PAGE}", "Page {PAGE}", "{PAGE} 페이지", lang=self._lang))
            self._on_doc_modified()
        elif cmd_id == "werd.insert_symbol":
            syms = ["©", "®", "™", "°", "±", "×", "÷", "≤", "≥", "≠", "→", "←", "✓", "₫", "€", "£", "§", "•", "…"]
            sym, ok = QInputDialog.getItem(
                self,
                tr("Chèn Ký hiệu", "Insert Symbol", "기호 삽입", lang=self._lang),
                tr("Chọn ký hiệu:", "Choose symbol:", "기호 선택:", lang=self._lang),
                syms,
                0,
                False,
            )
            if ok and sym:
                self.editor.textCursor().insertText(sym)
                self._on_doc_modified()
        elif cmd_id == "werd.watermark":
            marks = ("", tr("BẢN NHÁP", "DRAFT", "초안", lang=self._lang), tr("BẢO MẬT", "CONFIDENTIAL", "대외비", lang=self._lang), tr("BẢN MẪU", "SAMPLE", "샘플", lang=self._lang))
            self._watermark_idx = (self._watermark_idx + 1) % len(marks)
            self.paper_frame.watermark_text = marks[self._watermark_idx]
            self.paper_frame.update()
            lbl = marks[self._watermark_idx] or tr("Tắt", "Off", "꺼짐", lang=self._lang)
            self.status_left.setText(tr(f"Hình mờ: {lbl}", f"Watermark: {lbl}", f"워터마크: {lbl}", lang=self._lang))
            self._on_doc_modified()
        elif cmd_id == "werd.page_break":
            bf = QTextBlockFormat(self.editor.textCursor().blockFormat())
            _drop_props(bf, (*ONE_PLACE, 196))
            bf.setPageBreakPolicy(QTextBlockFormat.PageBreakFlag.PageBreak_AlwaysBefore)
            self.editor.textCursor().insertBlock(bf)
        elif cmd_id == "werd.insert_table":
            self._insert_table_prompt()
        elif cmd_id == "werd.insert_image":
            self._insert_image_prompt()
        elif cmd_id == "werd.edit_hf":
            self.header_edit.setFocus()
        elif cmd_id == "werd.insert_date":
            self.editor.textCursor().insertText(_dt.datetime.now().strftime("%d/%m/%Y %H:%M"))
        elif cmd_id == "werd.add_comment":
            self._add_comment_prompt()
        elif cmd_id == "werd.margin_normal":
            self._set_margins_twips(1440)
        elif cmd_id == "werd.margin_narrow":
            self._set_margins_twips(720)
        elif cmd_id == "werd.toggle_orient":
            self._page_setup["landscape"] = not self._page_setup.get("landscape", False)
            w, h = self._page_setup["width_twips"], self._page_setup["height_twips"]
            self._page_setup["width_twips"], self._page_setup["height_twips"] = h, w
            pw = 1040 if self._page_setup["landscape"] else 794
            self.paper_frame.setFixedWidth(pw)
            self._sync_rulers()
            self._on_doc_modified()
        elif cmd_id == "werd.toggle_size":
            if self._page_setup["width_twips"] == 11906:
                self._page_setup["width_twips"], self._page_setup["height_twips"] = 12240, 15840
                self.status_left.setText(tr("Khổ giấy: Letter", "Paper: Letter", "용지: Letter", lang=self._lang))
            else:
                self._page_setup["width_twips"], self._page_setup["height_twips"] = 11906, 16838
                self.status_left.setText(tr("Khổ giấy: A4", "Paper: A4", "용지: A4", lang=self._lang))
            self._sync_rulers()
            self._on_doc_modified()
        elif cmd_id == "werd.line_spacing":
            spacings = (100.0, 115.0, 150.0, 200.0)
            self._line_spacing_idx = (self._line_spacing_idx + 1) % len(spacings)
            self.apply_line_spacing(spacings[self._line_spacing_idx])
        elif cmd_id == "werd.bookmark":
            cur_bm = str(self.editor.textCursor().blockFormat().property(0x100000 + 4) or "")
            name, ok = QInputDialog.getText(
                self,
                tr("Đặt đánh dấu đoạn (Bookmark)", "Set Paragraph Bookmark", "단락 책갈피 설정", lang=self._lang),
                tr("Tên đánh dấu (không dấu cách, để trống để xóa):", "Bookmark name (alphanumeric/underscore, blank to remove):", "책갈피 이름 (공백 불가, 비우면 제거):", lang=self._lang),
                text=cur_bm,
            )
            if ok:
                self.set_paragraph_bookmark(name)
        elif cmd_id == "werd.indent_inc":
            self._change_indent(lambda n: (n + 1) % 5)
        elif cmd_id == "werd.hyperlink":
            dlg = QDialog(self)
            dlg.setWindowTitle(tr("Chèn liên kết (Hyperlink)", "Insert Hyperlink", "하이퍼링크 삽입", lang=self._lang))
            fl = QFormLayout(dlg)
            ed_url = QLineEdit("https://", dlg)
            ed_lbl = QLineEdit(self.editor.textCursor().selectedText(), dlg)
            ed_tip = QLineEdit("", dlg)
            fl.addRow("URL / #Bookmark:", ed_url)
            fl.addRow(tr("Chữ hiển thị:", "Display text:", "표시 텍스트:", lang=self._lang), ed_lbl)
            fl.addRow(tr("Ghi chú hiển thị (ScreenTip):", "ScreenTip:", "화면 설명:", lang=self._lang), ed_tip)
            ok_b = QPushButton(tr("Chèn", "Insert", "삽입", lang=self._lang), dlg)
            ok_b.setProperty("accent", True)
            ok_b.clicked.connect(dlg.accept)
            fl.addRow(ok_b)
            if dlg.exec() == QDialog.DialogCode.Accepted and ed_url.text().strip():
                self.insert_hyperlink(ed_url.text(), ed_lbl.text(), ed_tip.text())
        elif cmd_id == "werd.page_white":
            self._page_tint = "#FFFFFF"
            self._apply_paper_style()
            self._on_doc_modified()
        elif cmd_id == "werd.page_cream":
            self._page_tint = "#FEF9EE"
            self._apply_paper_style()
            self._on_doc_modified()
        elif cmd_id == "werd.page_tint":
            self._page_tint = "#F0F6FF"
            self._apply_paper_style()
            self._on_doc_modified()
        elif cmd_id == "werd.page_border":
            self._page_border_accent = not self._page_border_accent
            self._page_setup["page_border_color"] = "#185ABD" if self._page_border_accent else ""
            self._page_setup["page_border_sz"] = 12
            self._apply_paper_style()
            self._on_doc_modified()
        elif cmd_id == "werd.columns":
            self._page_setup["columns"] = 2 if int(self._page_setup.get("columns", 1)) == 1 else 1
            c_n = self._page_setup["columns"]
            self.status_left.setText(tr(f"Chia cột: {c_n} cột", f"Columns: {c_n}", f"단 나누기: {c_n}단", lang=self._lang))
            self._on_doc_modified()
        elif cmd_id == "werd.toc_insert":
            headings: list[str] = []
            blk = self.editor.document().begin()
            while blk.isValid():
                sid = str(blk.blockFormat().property(0x100000 + 1) or "")
                if sid in ("Title", "Heading1", "Heading2", "Heading3") and blk.text().strip():
                    prefix = "    • " if sid == "Heading3" else ("  • " if sid == "Heading2" else "• ")
                    headings.append(f"{prefix}{blk.text().strip()}")
                blk = blk.next()
            toc_hdr = tr("MỤC LỤC TÀI LIỆU", "TABLE OF CONTENTS", "문서 목차", lang=self._lang)
            body_lines = headings or [tr("(Chưa có tiêu đề — hãy áp dụng Heading 1 / Heading 2)", "(No headings yet — apply Heading 1 / Heading 2)", "(제목 없음 — Heading 1 / 2 적용)", lang=self._lang)]
            cur = self.editor.textCursor()
            cur.beginEditBlock()
            hdr_bf = QTextBlockFormat()
            cur.setBlockFormat(hdr_bf)
            cur.insertText(toc_hdr)
            for hl in body_lines:
                cur.insertBlock()
                tbf = QTextBlockFormat()
                tbf.setProperty(0x100000 + 18, True)
                tbf.setProperty(0x100000 + 10, 9000)
                tbf.setProperty(0x100000 + 11, "dot")
                cur.setBlockFormat(tbf)
                cur.insertText(f"{hl}\t1")
            cur.insertBlock()
            cur.setBlockFormat(QTextBlockFormat())
            cur.endEditBlock()
            self._on_doc_modified()
        elif cmd_id == "werd.footnote":
            self._insert_footnote_prompt()
        elif cmd_id == "werd.merge_load":
            self._mail_merge_load()
        elif cmd_id == "werd.merge_insert_field":
            self._mail_merge_insert_field()
        elif cmd_id == "werd.merge_export":
            self._mail_merge_export()
        elif cmd_id == "werd.word_count":
            text = self.editor.toPlainText()
            QMessageBox.information(
                self,
                tr("Thống kê văn bản", "Word Count", "단어 수 통계", lang=self._lang),
                tr(
                    f"Số từ: {len(text.split())}\nKý tự (có khoảng trắng): {len(text)}\nSố đoạn: {self.editor.document().blockCount()}\nBình luận: {len(self._comments)}\nChú thích chân trang: {len(self._footnotes)}",
                    f"Words: {len(text.split())}\nCharacters (with spaces): {len(text)}\nParagraphs: {self.editor.document().blockCount()}\nComments: {len(self._comments)}\nFootnotes: {len(self._footnotes)}",
                    f"단어: {len(text.split())}\n문자 (공백 포함): {len(text)}\n단락: {self.editor.document().blockCount()}\n메모: {len(self._comments)}\n각주: {len(self._footnotes)}",
                    lang=self._lang,
                ),
            )
        elif cmd_id == "werd.accept_revs":
            self._clear_revisions(accept=True)
        elif cmd_id == "werd.reject_revs":
            self._clear_revisions(accept=False)
        elif cmd_id == "werd.doc_props":
            self._doc_props_dialog()
        elif cmd_id == "werd.lan_share":
            if self._current_path is None:
                if not self.save_document_as():
                    return
            assert self._current_path is not None
            self._teardown_lan()
            self._attach_lan_session(self._current_path)

    def _on_toggled(self, cmd_id: str, checked: bool) -> None:
        if cmd_id == "werd.bold":
            self._apply_char_fmt(lambda f: f.setFontWeight(QFont.Weight.Bold if checked else QFont.Weight.Normal))
        elif cmd_id == "werd.italic":
            self._apply_char_fmt(lambda f: f.setFontItalic(checked))
        elif cmd_id == "werd.underline":
            self._apply_char_fmt(lambda f: f.setFontUnderline(checked))
        elif cmd_id == "werd.strike":
            self._apply_char_fmt(lambda f: f.setFontStrikeOut(checked))
        elif cmd_id == "werd.sup":
            self._apply_char_fmt(
                lambda f: f.setVerticalAlignment(
                    QTextCharFormat.VerticalAlignment.AlignSuperScript
                    if checked
                    else QTextCharFormat.VerticalAlignment.AlignNormal
                )
            )
        elif cmd_id == "werd.sub":
            self._apply_char_fmt(
                lambda f: f.setVerticalAlignment(
                    QTextCharFormat.VerticalAlignment.AlignSubScript
                    if checked
                    else QTextCharFormat.VerticalAlignment.AlignNormal
                )
            )
        elif cmd_id == "werd.format_painter":
            if checked:
                self._format_painter_fmt = QTextCharFormat(self.editor.textCursor().charFormat())
                self.status_left.setText(tr("Chép định dạng: chọn đoạn chữ để dán", "Format Painter: select text to apply", "서식 복사: 적용할 텍스트 선택", lang=self._lang))
            else:
                self._format_painter_fmt = None
                self.status_left.setText(tr("Sẵn sàng", "Ready", "준비", lang=self._lang))
        elif cmd_id == "werd.track_changes":
            self._track_changes = checked
            self.status_left.setText("Track Changes: Đang bật" if checked else "Track Changes: Đã tắt")
        elif cmd_id == "werd.toggle_comments":
            self.comments_pane.setVisible(checked)
        elif cmd_id == "werd.toggle_nav":
            self.nav_pane.setVisible(checked)
            self._refresh_nav_outline()
        elif cmd_id == "werd.toggle_ruler":
            self._show_rulers = checked
            self.h_ruler.setVisible(checked)
            self.v_ruler.setVisible(checked)
        elif cmd_id == "werd.show_marks":
            self._set_show_formatting_marks(checked)
        elif cmd_id == "werd.read_mode":
            self._set_read_mode(checked)
        elif cmd_id == "werd.print_layout":
            self._set_read_mode(False)
            self._print_layout = True
            self.paper_frame.setFixedWidth(1040 if self._page_setup.get("landscape") else 794)
            self.set_active_status_view("print")
            self.h_ruler.setVisible(self._show_rulers)
            self.v_ruler.setVisible(self._show_rulers)
            self._sync_rulers()
        elif cmd_id == "werd.web_layout":
            self._set_read_mode(False)
            self._print_layout = False
            self.paper_frame.setMaximumWidth(16777215)
            self.paper_frame.setMinimumWidth(680)
            self.set_active_status_view("web")
            self.h_ruler.setVisible(False)
            self.v_ruler.setVisible(False)

    def _apply_paper_style(self) -> None:
        bcol = "#185ABD" if self._page_border_accent else "#C8C6C4"
        bw = "2px" if self._page_border_accent else "1px"
        self.paper_frame.setStyleSheet(f"QFrame {{ background: {self._page_tint}; border: {bw} solid {bcol}; }}")

    def _sync_rulers(self) -> None:
        if hasattr(self, "h_ruler"):
            px = 28 if int(self._page_setup.get("margin_left_twips", 1440)) <= 720 else 56
            self.h_ruler.set_metrics(self.paper_frame.width(), px)
            self.v_ruler.set_metrics(32)

    def _set_margins_twips(self, twips: int) -> None:
        for k in ("margin_top_twips", "margin_bottom_twips", "margin_left_twips", "margin_right_twips"):
            self._page_setup[k] = twips
        px = 28 if twips <= 720 else 56
        self.paper_frame.layout().setContentsMargins(px, 32, px, 32)
        self._sync_rulers()
        self._on_doc_modified()

    def _clear_revisions(self, *, accept: bool) -> None:
        m = self.to_document_model()
        gone = ("del", "moveFrom") if accept else ("ins", "moveTo")
        for para in all_paragraphs(m["blocks"]):
            runs = [r for r in para.get("runs") or [] if r.get("revision", "") not in gone]
            for r in runs:
                for key in ("revision", "revision_author", "revision_date", "move_group_name", "rpr_change_author", "rpr_change_date"):
                    if key in r:
                        r[key] = ""
            para["runs"] = runs or [{"text": ""}]
        for table in all_tables(m["blocks"]):
            rows = {r["row_index"] for r in table.get("row_revisions") or [] if r.get("kind") in gone}
            if len(rows) < len(table["rows"]):
                table["rows"] = [row for i, row in enumerate(table["rows"]) if i not in rows]
            table["row_revisions"] = []
            for cell in (cell for row in table["rows"] for cell in row):
                cell["text"] = blocks_text(cell.get("blocks") or [])
        self.load_document_model(m)
        self._on_doc_modified()

    def add_footnote(self, text: str) -> dict[str, Any]:
        """Insert a sequential superscript footnote marker and register a real OOXML footnote."""
        cur = self.editor.textCursor()
        fn_id = self._new_note_id("footnotes")
        blk_idx = max(0, cur.blockNumber())
        own = QTextCharFormat(cur.charFormat())
        sup = QTextCharFormat(own)
        sup.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSuperScript)
        sup.setForeground(QColor("#185ABD"))
        sup.setProperty(FOOTNOTE_REF, fn_id)
        cur.insertText(f"[{fn_id}]", sup)
        norm = own
        cur.setCharFormat(norm)
        self.editor.setTextCursor(cur)
        entry = {"id": fn_id, "text": text.strip(), "block_index": blk_idx, "anchored": True}
        self._footnotes.append(entry)
        self._refresh_footnotes_list()
        self.comments_pane.setVisible(True)
        self._on_doc_modified()
        self.status_left.setText(
            tr(f"Đã chèn chú thích [{fn_id}]", f"Inserted footnote [{fn_id}]", f"각주 [{fn_id}] 삽입됨", lang=self._lang)
        )
        return entry

    def _insert_footnote_prompt(self) -> None:
        if self._read_only:
            return
        txt, ok = QInputDialog.getText(
            self,
            tr("Chèn Chú thích chân trang", "Insert Footnote", "각주 삽입", lang=self._lang),
            tr("Nội dung chú thích:", "Footnote text:", "각주 내용:", lang=self._lang),
        )
        if ok and txt.strip():
            self.add_footnote(txt.strip())

    def to_document_model(self) -> dict[str, Any]:
        return qtextdocument_to_model(self.editor.document(), **self._model_parts())

    def _model_parts(self) -> dict[str, Any]:
        """What the model has besides the text."""
        return dict(
            header_text=self.header_edit.text(),
            footer_text=self.footer_edit.text(),
            different_first_page=self._different_first_page,
            first_header_text=self._first_header_text,
            first_footer_text=self._first_footer_text,
            different_odd_even=self._different_odd_even,
            even_header_text=self._even_header_text,
            even_footer_text=self._even_footer_text,
            comments=self._comments,
            footnotes=self._footnotes,
            endnotes=self._endnotes,
            footnote_num_fmt=self._footnote_num_fmt,
            page_setup=self._page_setup,
            track_changes=self._track_changes,
            read_only_protection=self._read_only_protection,
            mirror_margins=self._mirror_margins,
            auto_hyphenation=self._auto_hyphenation,
            hyphenation_zone_twips=self._hyphenation_zone_twips,
            default_tab_stop_twips=self._default_tab_stop_twips,
            page_color=self._page_tint,
            watermark=self.paper_frame.watermark_text,
            doc_title=self._doc_props.get("doc_title", ""),
            doc_author=self._doc_props.get("doc_author", ""),
            doc_subject=self._doc_props.get("doc_subject", ""),
            doc_keywords=self._doc_props.get("doc_keywords", ""),
            doc_category=self._doc_props.get("doc_category", ""),
            doc_description=self._doc_props.get("doc_description", ""),
            doc_status=self._doc_props.get("doc_status", ""),
            custom_props=self._custom_props,
            text_boxes=getattr(self, "_text_boxes", []),
            read_only_recommended=bool(getattr(self, "_read_only_recommended", False)),
            book_fold_printing=bool(getattr(self, "_book_fold_printing", False)),
            book_fold_sheets=int(getattr(self, "_book_fold_sheets", 0) or 0),
            gutter_at_top=bool(getattr(self, "_gutter_at_top", False)),
            consecutive_hyphen_limit=int(getattr(self, "_consecutive_hyphen_limit", 0) or 0),
            do_not_hyphenate_caps=bool(getattr(self, "_do_not_hyphenate_caps", False)),
            update_fields_on_open=bool(getattr(self, "_update_fields_on_open", False)),
            hide_spelling_errors=bool(getattr(self, "_hide_spelling_errors", False)),
            hide_grammar_errors=bool(getattr(self, "_hide_grammar_errors", False)),
            custom_xml_parts=list(getattr(self, "_custom_xml_parts", [])),
            glossary_entries=list(getattr(self, "_glossary_entries", [])),
            view_mode=str(getattr(self, "_view_mode", "") or ""),
            zoom_percent=int(getattr(self, "_zoom_percent", 0) or 0),
            zoom_fit=str(getattr(self, "_zoom_fit", "") or ""),
            do_not_track_moves=bool(getattr(self, "_do_not_track_moves", False)),
            do_not_track_formatting=bool(getattr(self, "_do_not_track_formatting", False)),
            no_punctuation_kerning=bool(getattr(self, "_no_punctuation_kerning", False)),
            char_spacing_control=str(getattr(self, "_char_spacing_control", "") or ""),
            do_not_display_page_boundaries=bool(getattr(self, "_do_not_display_page_boundaries", False)),
            embed_truetype_fonts=bool(getattr(self, "_embed_truetype_fonts", False)),
            save_subset_fonts=bool(getattr(self, "_save_subset_fonts", False)),
            borders_do_not_surround_header=bool(getattr(self, "_borders_do_not_surround_header", False)),
            borders_do_not_surround_footer=bool(getattr(self, "_borders_do_not_surround_footer", False)),
            rev_view_hide_ins_del=bool(getattr(self, "_rev_view_hide_ins_del", False)),
            rev_view_hide_formatting=bool(getattr(self, "_rev_view_hide_formatting", False)),
            rev_view_hide_comments=bool(getattr(self, "_rev_view_hide_comments", False)),
            decimal_symbol=str(getattr(self, "_decimal_symbol", "") or ""),
            list_separator=str(getattr(self, "_list_separator", "") or ""),
            remove_personal_information=bool(getattr(self, "_remove_personal_information", False)),
            remove_date_and_time=bool(getattr(self, "_remove_date_and_time", False)),
            print_postscript_over_text=bool(getattr(self, "_print_postscript_over_text", False)),
            print_forms_data=bool(getattr(self, "_print_forms_data", False)),
            do_not_auto_compress_pictures=bool(getattr(self, "_do_not_auto_compress_pictures", False)),
            link_styles=bool(getattr(self, "_link_styles", False)),
            print_two_on_one=bool(getattr(self, "_print_two_on_one", False)),
            proof_spelling_clean=bool(getattr(self, "_proof_spelling_clean", False)),
            proof_grammar_clean=bool(getattr(self, "_proof_grammar_clean", False)),
            drawing_grid_h_twips=int(getattr(self, "_drawing_grid_h_twips", 0) or 0),
            drawing_grid_v_twips=int(getattr(self, "_drawing_grid_v_twips", 0) or 0),
            display_grid_h_every=int(getattr(self, "_display_grid_h_every", 0) or 0),
            display_grid_v_every=int(getattr(self, "_display_grid_v_every", 0) or 0),
            grid_origin_not_margin=bool(getattr(self, "_grid_origin_not_margin", False)),
            embed_system_fonts=bool(getattr(self, "_embed_system_fonts", False)),
            book_fold_rev_printing=bool(getattr(self, "_book_fold_rev_printing", False)),
            drawing_grid_h_origin_twips=int(getattr(self, "_drawing_grid_h_origin_twips", 0) or 0),
            drawing_grid_v_origin_twips=int(getattr(self, "_drawing_grid_v_origin_twips", 0) or 0),
            no_line_breaks_before=str(getattr(self, "_no_line_breaks_before", "") or ""),
            no_line_breaks_after=str(getattr(self, "_no_line_breaks_after", "") or ""),
            strict_first_and_last_chars=bool(getattr(self, "_strict_first_and_last_chars", False)),
            do_not_shade_form_data=bool(getattr(self, "_do_not_shade_form_data", False)),
            save_forms_data=bool(getattr(self, "_save_forms_data", False)),
            footnote_pos=str(getattr(self, "_footnote_pos", "") or ""),
            footnote_num_start=int(getattr(self, "_footnote_num_start", 0) or 0),
            footnote_num_restart=str(getattr(self, "_footnote_num_restart", "") or ""),
            endnote_pos=str(getattr(self, "_endnote_pos", "") or ""),
            endnote_num_fmt=str(getattr(self, "_endnote_num_fmt", "") or ""),
            endnote_num_start=int(getattr(self, "_endnote_num_start", 0) or 0),
            endnote_num_restart=str(getattr(self, "_endnote_num_restart", "") or ""),
            theme_font_lang_latin=str(getattr(self, "_theme_font_lang_latin", "") or ""),
            theme_font_lang_ea=str(getattr(self, "_theme_font_lang_ea", "") or ""),
            theme_font_lang_bidi=str(getattr(self, "_theme_font_lang_bidi", "") or ""),
            style_lock_theme=bool(getattr(self, "_style_lock_theme", False)),
            style_lock_qf_set=bool(getattr(self, "_style_lock_qf_set", False)),
            do_not_include_subdocs_in_stats=bool(getattr(self, "_do_not_include_subdocs_in_stats", False)),
            doc_company=str(self._doc_props.get("doc_company", "") or ""),
            doc_manager=str(self._doc_props.get("doc_manager", "") or ""),
            doc_hyperlink_base=str(self._doc_props.get("doc_hyperlink_base", "") or ""),
            compat_mode=int(getattr(self, "_compat_mode", 0) or 0),
            forms_design=bool(getattr(self, "_forms_design", False)),
            align_borders_and_edges=bool(getattr(self, "_align_borders_and_edges", False)),
            always_show_placeholder_text=bool(getattr(self, "_always_show_placeholder_text", False)),
            click_and_type_style=str(getattr(self, "_click_and_type_style", "") or ""),
            default_table_style=str(getattr(self, "_default_table_style", "") or ""),
            document_protection_edit=str(getattr(self, "_document_protection_edit", "") or ""),
            doc_last_modified_by=str(self._doc_props.get("doc_last_modified_by", "") or ""),
            doc_revision=str(self._doc_props.get("doc_revision", "") or ""),
            doc_created_utc=str(self._doc_props.get("doc_created_utc", "") or ""),
            doc_modified_utc=str(self._doc_props.get("doc_modified_utc", "") or ""),
            doc_language=str(self._doc_props.get("doc_language", "") or ""),
            doc_vars=list(getattr(self, "_doc_vars", [])),
            document_type=str(getattr(self, "_document_type", "") or ""),
            save_preview_picture=bool(getattr(self, "_save_preview_picture", False)),
            auto_format_override=bool(getattr(self, "_auto_format_override", False)),
            summary_length=int(getattr(self, "_summary_length", 0) or 0),
            do_not_validate_against_schema=bool(getattr(self, "_do_not_validate_against_schema", False)),
            save_xml_data_only=bool(getattr(self, "_save_xml_data_only", False)),
            attached_template=str(getattr(self, "_attached_template", "") or ""),
            rsid_root=str(getattr(self, "_rsid_root", "") or ""),
            rsids=list(getattr(self, "_rsids", [])),
            active_writing_style_lang=str(getattr(self, "_active_writing_style_lang", "") or ""),
            mail_merge_doc_type=str(getattr(self, "_mail_merge_doc_type", "") or ""),
            mail_merge_data_type=str(getattr(self, "_mail_merge_data_type", "") or ""),
            mail_merge_query=str(getattr(self, "_mail_merge_query", "") or ""),
            mail_merge_data_source=str(getattr(self, "_mail_merge_data_source", "") or ""),
        )

    # ── Round 20 Word 16 Parity: Table cantSplit/Caption, Exact Line Spacing & Custom Properties ──

    def _resolve_active_table(self) -> QTextTable | None:
        tbl = self.editor.textCursor().currentTable()
        if tbl is not None:
            return tbl
        it = self.editor.document().rootFrame().begin()
        while not it.atEnd():
            fr = it.currentFrame()
            if isinstance(fr, QTextTable):
                return fr
            it += 1
        return None

    def set_table_cant_split(self, enabled: bool = True) -> bool:
        """Prevent table rows from splitting across page breaks (<w:trPr><w:cantSplit/>)."""
        if self._read_only:
            return False
        tbl = self._resolve_active_table()
        if tbl is None:
            return False
        tf = QTextTableFormat(tbl.format())
        tf.setProperty(0x100000 + 28, bool(enabled))
        tbl.setFormat(tf)
        self._on_doc_modified()
        return bool(enabled)

    def set_table_caption(self, caption: str) -> str:
        """Set Word 16 table accessibility caption (<w:tblPr><w:tblCaption w:val='...'/>)."""
        if self._read_only:
            return ""
        tbl = self._resolve_active_table()
        if tbl is None:
            return ""
        clean = str(caption or "").strip()
        tf = QTextTableFormat(tbl.format())
        tf.setProperty(0x100000 + 29, clean)
        tbl.setFormat(tf)
        self._on_doc_modified()
        return clean

    def set_exact_line_spacing_pt(self, pt: float) -> int:
        """Apply Word 16 Exact line spacing (<w:spacing w:line='...' w:lineRule='exact'/>) in points."""
        if self._read_only:
            return 0
        twips = max(0, int(round(max(0.0, float(pt)) * 20.0)))
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setProperty(0x100000 + 30, twips)
        if twips > 0:
            bf.setLineHeight((twips / 20.0) * (96.0 / 72.0), 2)
        else:
            bf.setLineHeight(0.0, 0)
        cur.mergeBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return twips

    def set_custom_property(self, key: str, value: str) -> dict[str, str]:
        """Set or remove a Word 16 Custom Document Property serialized into docProps/custom.xml."""
        if self._read_only:
            return dict(self._custom_props)
        k = str(key or "").strip()
        if not k:
            return dict(self._custom_props)
        v = str(value or "").strip()
        if v:
            self._custom_props[k] = v
        else:
            self._custom_props.pop(k, None)
        self._on_doc_modified()
        return dict(self._custom_props)

    def get_custom_properties(self) -> dict[str, str]:
        return dict(self._custom_props)

    # ── Round 21 Word 16 Parity: Native OMML Equation, AtLeast Spacing, Hidden Text, Run Language & Core Category ──

    def insert_equation(self, expr: str) -> str:
        """Insert a native Word 16 OMML equation paragraph (<m:oMathPara><m:oMath>...</m:oMath></m:oMathPara>)."""
        clean = str(expr or "").strip()
        if self._read_only or not clean:
            return ""
        cur = self.editor.textCursor()
        if cur.hasSelection():
            cur.setPosition(cur.selectionEnd())
        if not cur.atBlockStart():
            cur.movePosition(QTextCursor.MoveOperation.EndOfBlock)
            cur.insertBlock()
        bf = QTextBlockFormat()
        bf.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        bf.setTopMargin(6.0)
        bf.setBottomMargin(6.0)
        bf.setProperty(0x100000 + 34, clean)
        cur.setBlockFormat(bf)
        cf = QTextCharFormat()
        cf.setFontFamilies(["Cambria Math"])
        cf.setFontPointSize(13.0)
        cf.setFontItalic(True)
        cf.setForeground(QColor("#1E3A8A"))
        cur.insertText(f"ƒ(x)  {clean}", cf)
        cur.insertBlock()
        nbf = QTextBlockFormat()
        nbf.setAlignment(Qt.AlignmentFlag.AlignLeft)
        cur.setBlockFormat(nbf)
        ncf = QTextCharFormat()
        ncf.setFontFamilies(["Calibri"])
        ncf.setFontPointSize(11.0)
        cur.setCharFormat(ncf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        self.status_left.setText(f"OMML Equation: {clean}")
        return clean

    def set_at_least_line_spacing_pt(self, pt: float) -> int:
        """Apply Word 16 AtLeast minimum line spacing (<w:spacing w:line='...' w:lineRule='atLeast'/>)."""
        if self._read_only:
            return 0
        twips = max(0, int(round(max(0.0, float(pt)) * 20.0)))
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setProperty(0x100000 + 30, 0)
        bf.setProperty(0x100000 + 33, twips)
        if twips > 0:
            bf.setLineHeight((twips / 20.0) * (96.0 / 72.0), 3)
        else:
            bf.setLineHeight(0.0, 0)
        cur.mergeBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return twips

    def set_run_hidden(self, hidden: bool = True) -> bool:
        """Apply or clear Word 16 Hidden Text (<w:rPr><w:vanish/>) on the selected run."""
        if self._read_only:
            return False
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.WordUnderCursor)
        cf = QTextCharFormat()
        cf.setProperty(0x100000 + 31, bool(hidden))
        cur.mergeCharFormat(cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return bool(hidden)

    def set_run_language(self, lang_tag: str = "vi-VN") -> str:
        """Apply Word 16 Run Proofing Language (<w:rPr><w:lang w:val='...'/>) on the selected run."""
        if self._read_only:
            return ""
        clean = str(lang_tag or "").strip()
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        cf = QTextCharFormat()
        cf.setProperty(0x100000 + 32, clean)
        cur.mergeCharFormat(cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return clean

    def set_doc_category(self, category: str) -> str:
        """Set Word 16 Core Property Category (<cp:category> in docProps/core.xml)."""
        clean = str(category or "").strip()
        if not self._read_only:
            self._doc_props["doc_category"] = clean
            self._on_doc_modified()
        return str(self._doc_props.get("doc_category") or "")

    # ── Round 22 Word 16 Parity: Outline Level, Text Effects, Vertical Page Align, PgNum Fmt, Cell Direction & Core Status ──

    def set_paragraph_outline_level(self, level: int) -> int:
        """Set Word 16 Paragraph Outline Level 1..9 (0 = Body Text; emits <w:outlineLvl w:val='level-1'/>)."""
        if self._read_only:
            return 0
        lvl = max(0, min(9, int(level)))
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setProperty(0x100000 + 38, lvl)
        cur.mergeBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return lvl

    def set_run_text_effects(
        self,
        *,
        shadow: bool | None = None,
        outline: bool | None = None,
        position_pt: float | None = None,
    ) -> dict[str, Any]:
        """Apply Word 16 Font Shadow (<w:shadow/>), Outline (<w:outline/>), and Raised/Lowered Position (<w:position/>)."""
        if self._read_only:
            return {}
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.WordUnderCursor)
        cf = QTextCharFormat()
        out: dict[str, Any] = {}
        if shadow is not None:
            cf.setProperty(0x100000 + 35, bool(shadow))
            out["shadow"] = bool(shadow)
        if outline is not None:
            cf.setProperty(0x100000 + 36, bool(outline))
            out["outline"] = bool(outline)
        if position_pt is not None:
            hp = int(round(float(position_pt) * 2.0))
            cf.setProperty(0x100000 + 37, hp)
            out["position_half_pt"] = hp
        cur.mergeCharFormat(cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return out

    def set_page_vertical_alignment(self, align: str = "center") -> str:
        """Set Word 16 Section Vertical Page Alignment ('top', 'center', 'both', 'bottom' -> <w:sectPr><w:vAlign/>)."""
        norm = str(align or "top").strip().lower()
        if norm not in ("top", "center", "both", "bottom"):
            norm = "top"
        if not self._read_only:
            self._page_setup["vertical_align"] = norm
            self._on_doc_modified()
        return str(self._page_setup.get("vertical_align") or "")

    def set_page_number_format(self, fmt: str = "lowerRoman", *, start: int | None = None) -> dict[str, Any]:
        """Set Word 16 Page Numbering Format (<w:pgNumType w:fmt='...' w:start='...'/>)."""
        allowed = {"decimal", "lowerRoman", "upperRoman", "lowerLetter", "upperLetter"}
        clean = str(fmt or "").strip()
        if clean not in allowed:
            clean = "decimal"
        if not self._read_only:
            self._page_setup["page_number_fmt"] = clean
            if start is not None:
                self._page_setup["page_number_start"] = max(0, int(start))
            self._on_doc_modified()
        return {
            "page_number_fmt": str(self._page_setup.get("page_number_fmt") or ""),
            "page_number_start": int(self._page_setup.get("page_number_start") or 0),
        }

    def set_table_cell_text_direction(self, direction: str = "tbRl", row: int = 0, col: int = 0) -> str:
        """Set Word 16 Table Cell Text Direction ('tbRl', 'btLr', or '' -> <w:tcPr><w:textDirection/>)."""
        if self._read_only:
            return ""
        tbl = self._resolve_active_table()
        if tbl is None or not (0 <= row < tbl.rows()) or not (0 <= col < tbl.columns()):
            return ""
        clean = str(direction or "").strip()
        if clean not in ("", "tbRl", "btLr", "lrTb"):
            clean = ""
        cell = tbl.cellAt(row, col)
        cf = QTextTableCellFormat(cell.format().toTableCellFormat())
        cf.setProperty(0x100000 + 39, clean)
        cell.setFormat(cf)
        self._on_doc_modified()
        return clean

    def set_doc_description_and_status(
        self,
        *,
        description: str | None = None,
        status: str | None = None,
    ) -> dict[str, str]:
        """Set Word 16 Core Properties Description (<dc:description>) and Content Status (<cp:contentStatus>)."""
        if not self._read_only:
            if description is not None:
                self._doc_props["doc_description"] = str(description).strip()
            if status is not None:
                self._doc_props["doc_status"] = str(status).strip()
            self._on_doc_modified()
        return {
            "doc_description": str(self._doc_props.get("doc_description") or ""),
            "doc_status": str(self._doc_props.get("doc_status") or ""),
        }

    # ── Round 23 Word 16 Parity: Scale %, Emboss/Imprint, RTL, Cell Diagonal Borders, Hyphenation & Tab Stop ──

    def set_run_scale_and_relief(
        self,
        *,
        scale_pct: int | None = None,
        emboss: bool | None = None,
        imprint: bool | None = None,
    ) -> dict[str, Any]:
        """Set Word 16 Character Width Scaling (<w:w/>) and Emboss/Imprint (<w:emboss/>, <w:imprint/>) on selection."""
        if self._read_only:
            return {}
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        cf = QTextCharFormat()
        out: dict[str, Any] = {}
        if scale_pct is not None:
            sc = max(50, min(200, int(scale_pct)))
            cf.setProperty(0x100000 + 40, sc)
            cf.setFontStretch(sc)
            out["scale_pct"] = sc
        if emboss is not None:
            cf.setProperty(0x100000 + 41, bool(emboss))
            out["emboss"] = bool(emboss)
        if imprint is not None:
            cf.setProperty(0x100000 + 42, bool(imprint))
            out["imprint"] = bool(imprint)
        cur.mergeCharFormat(cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return out

    def set_paragraph_rtl(self, rtl: bool = True) -> bool:
        """Set Word 16 Paragraph Bidirectional Right-to-Left direction (<w:bidi/>)."""
        if self._read_only:
            return False
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        flag = bool(rtl)
        bf.setProperty(0x100000 + 43, flag)
        bf.setLayoutDirection(Qt.LayoutDirection.RightToLeft if flag else Qt.LayoutDirection.LeftToRight)
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return flag

    def set_table_cell_diagonal_border(self, kind: str = "tl2br", row: int = 0, col: int = 0) -> str:
        """Set Word 16 Table Cell Diagonal Border ('tl2br', 'tr2bl', or '' -> <w:tcBorders><w:tl2br/>)."""
        if self._read_only:
            return ""
        tbl = self._resolve_active_table()
        if tbl is None or not (0 <= row < tbl.rows()) or not (0 <= col < tbl.columns()):
            return ""
        clean = str(kind or "").strip()
        if clean not in ("", "tl2br", "tr2bl"):
            clean = ""
        cell = tbl.cellAt(row, col)
        cf = QTextTableCellFormat(cell.format().toTableCellFormat())
        cf.setProperty(0x100000 + 44, clean)
        cell.setFormat(cf)
        self._on_doc_modified()
        return clean

    def set_hyphenation_and_tabs(
        self,
        *,
        auto_hyphenation: bool | None = None,
        hyphenation_zone_twips: int | None = None,
        default_tab_stop_twips: int | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 settings.xml Auto-Hyphenation, Hyphenation Zone & Default Tab Stop."""
        if not self._read_only:
            if auto_hyphenation is not None:
                self._auto_hyphenation = bool(auto_hyphenation)
            if hyphenation_zone_twips is not None:
                self._hyphenation_zone_twips = max(0, int(hyphenation_zone_twips))
            if default_tab_stop_twips is not None:
                self._default_tab_stop_twips = max(0, int(default_tab_stop_twips))
            self._on_doc_modified()
        return {
            "auto_hyphenation": self._auto_hyphenation,
            "hyphenation_zone_twips": self._hyphenation_zone_twips,
            "default_tab_stop_twips": self._default_tab_stop_twips,
        }

    def set_column_spacing(self, space_twips: int = 480) -> int:
        """Set Word 16 Multi-Column Spacing (<w:cols w:space='...'/>)."""
        val = max(120, min(2880, int(space_twips)))
        if not self._read_only:
            self._page_setup["column_space_twips"] = val
            self._on_doc_modified()
        return int(self._page_setup.get("column_space_twips") or 0)

    # ── Round 24 Word 16 Parity: Content Controls (<w:sdt>), Kerning, Paragraph Layout Flags & Table Cell Spacing ──

    def insert_content_control(
        self,
        kind: str = "text",
        alias: str = "Field",
        tag: str = "",
        value: str = "",
        *,
        items: list[str] | None = None,
        date_format: str = "yyyy-MM-dd",
    ) -> dict[str, Any]:
        """Insert a Word 16 Structured Document Tag Content Control (<w:sdt>: text, dropdown, or date)."""
        if self._read_only or self._read_only_protection:
            return {}
        clean_k = str(kind or "text").strip().lower()
        if clean_k not in ("text", "dropdown", "date"):
            clean_k = "text"
        clean_alias = str(alias or "Content Control").strip()
        clean_tag = str(tag or clean_alias).strip()
        clean_items = [str(it).strip() for it in (items or []) if str(it).strip()]
        clean_dfmt = str(date_format or "yyyy-MM-dd").strip() if clean_k == "date" else ""
        disp_val = str(value or "").strip()
        if not disp_val:
            if clean_k == "dropdown" and clean_items:
                disp_val = clean_items[0]
            elif clean_k == "date":
                disp_val = _dt.datetime.now().strftime("%Y-%m-%d")
            else:
                disp_val = f"[{clean_alias}]"

        cur = self.editor.textCursor()
        if cur.hasSelection():
            cur.setPosition(cur.selectionEnd())
        if not cur.atBlockStart():
            cur.movePosition(QTextCursor.MoveOperation.EndOfBlock)
            cur.insertBlock()
        bf = QTextBlockFormat()
        bf.setProperty(0x100000 + 49, clean_k)
        bf.setProperty(0x100000 + 50, clean_alias)
        bf.setProperty(0x100000 + 51, clean_tag)
        if clean_items:
            bf.setProperty(0x100000 + 52, json.dumps(clean_items, ensure_ascii=False))
        if clean_dfmt:
            bf.setProperty(0x100000 + 53, clean_dfmt)
        bf.setBackground(QColor("#F0F9FF"))
        bf.setTopMargin(3.0)
        bf.setBottomMargin(3.0)
        cur.setBlockFormat(bf)

        cf = QTextCharFormat()
        cf.setFontFamilies(["Calibri"])
        cf.setFontPointSize(11.0)
        cf.setForeground(QColor("#0C4A6E"))
        cur.insertText(disp_val, cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        self.status_left.setText(f"Content Control ({clean_k}): {clean_alias}")
        return {
            "kind": clean_k,
            "alias": clean_alias,
            "tag": clean_tag,
            "value": disp_val,
            "items": clean_items,
            "date_format": clean_dfmt,
        }

    def list_content_controls(self) -> list[dict[str, Any]]:
        """List all Word 16 Content Controls (<w:sdt>) present in the current document."""
        out: list[dict[str, Any]] = []
        blk = self.editor.document().begin()
        idx = 0
        while blk.isValid():
            bf = blk.blockFormat()
            k = str(bf.property(0x100000 + 49) or "").strip()
            if k and blk.text().strip():
                raw_it = bf.property(0x100000 + 52)
                it_list: list[str] = []
                if isinstance(raw_it, str) and raw_it.strip():
                    try:
                        it_list = [str(v) for v in json.loads(raw_it)]
                    except Exception:
                        it_list = []
                out.append(
                    {
                        "block_index": idx,
                        "kind": k,
                        "alias": str(bf.property(0x100000 + 50) or ""),
                        "tag": str(bf.property(0x100000 + 51) or ""),
                        "value": blk.text(),
                        "items": it_list,
                        "date_format": str(bf.property(0x100000 + 53) or ""),
                    }
                )
            blk = blk.next()
            idx += 1
        return out

    def set_run_kerning(self, min_pt: float = 12.0) -> int:
        """Set Word 16 Font Kerning minimum threshold in points (<w:kern w:val='24'/> = 12pt) on selection."""
        if self._read_only or self._read_only_protection:
            return 0
        kern_hp = max(0, min(3276, int(round(float(min_pt) * 2.0))))
        cur = self.editor.textCursor()
        had_sel = cur.hasSelection()
        if not had_sel:
            cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        cf = QTextCharFormat()
        cf.setProperty(0x100000 + 45, kern_hp)
        cf.setFontKerning(kern_hp > 0)
        cur.mergeCharFormat(cf)
        if not had_sel:
            cur.clearSelection()
            cur.movePosition(QTextCursor.MoveOperation.EndOfBlock)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return kern_hp

    def set_paragraph_layout_flags(
        self,
        *,
        suppress_line_numbers: bool | None = None,
        suppress_auto_hyphens: bool | None = None,
        mirror_indents: bool | None = None,
    ) -> dict[str, bool]:
        """Set Word 16 paragraph layout flags (<w:suppressLineNumbers/>, <w:suppressAutoHyphens/>, <w:mirrorIndents/>)."""
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        if not (self._read_only or self._read_only_protection):
            if suppress_line_numbers is not None:
                bf.setProperty(0x100000 + 46, bool(suppress_line_numbers))
            if suppress_auto_hyphens is not None:
                bf.setProperty(0x100000 + 47, bool(suppress_auto_hyphens))
            if mirror_indents is not None:
                bf.setProperty(0x100000 + 48, bool(mirror_indents))
            cur.setBlockFormat(bf)
            self.editor.setTextCursor(cur)
            self._on_doc_modified()
        return {
            "suppress_line_numbers": bool(bf.property(0x100000 + 46)),
            "suppress_auto_hyphens": bool(bf.property(0x100000 + 47)),
            "mirror_indents": bool(bf.property(0x100000 + 48)),
        }

    def set_table_cell_spacing(self, spacing_pt: float = 3.0) -> int:
        """Set Word 16 Table Cell Spacing in points (<w:tblCellSpacing w:w='30' w:type='dxa'/> for 3.0pt)."""
        if self._read_only or self._read_only_protection:
            return 0
        tbl = self._resolve_active_table()
        if tbl is None:
            return 0
        half_gap_dxa = max(0, min(1440, int(round(float(spacing_pt) * 10.0))))
        tfmt = QTextTableFormat(tbl.format())
        tfmt.setProperty(0x100000 + 54, half_gap_dxa)
        tfmt.setCellSpacing(half_gap_dxa / 10.0)
        tbl.setFormat(tfmt)
        self._on_doc_modified()
        return half_gap_dxa

    def set_run_emphasis_and_border(
        self,
        *,
        emphasis_mark: str | None = None,
        border_color: str | None = None,
        border_style: str = "single",
        border_sz: int = 6,
    ) -> dict[str, Any]:
        """Apply Word 16 Run Emphasis Mark (<w:em>) and/or Character Border (<w:bdr>) to selection/current block."""
        if self._read_only or self._read_only_protection:
            return {}
        cur = self.editor.textCursor()
        had_sel = cur.hasSelection()
        if not had_sel:
            cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        cf = QTextCharFormat()
        em_clean = ""
        if emphasis_mark is not None:
            em_raw = str(emphasis_mark).strip()
            em_clean = em_raw if em_raw in ("dot", "comma", "circle", "underDot") else ""
            cf.setProperty(0x100000 + 55, em_clean)
        cb_col = ""
        cb_st = ""
        cb_sz_out = 0
        if border_color is not None:
            cb_col = str(border_color).strip()
            if cb_col:
                if not cb_col.startswith("#"):
                    cb_col = f"#{cb_col}"
                cb_st = border_style if border_style in ("single", "double", "dashed", "dotted") else "single"
                cb_sz_out = max(2, min(96, int(border_sz)))
                cf.setProperty(0x100000 + 56, cb_col)
                cf.setProperty(0x100000 + 57, cb_st)
                cf.setProperty(0x100000 + 58, cb_sz_out)
            else:
                cf.setProperty(0x100000 + 56, "")
                cf.setProperty(0x100000 + 57, "")
                cf.setProperty(0x100000 + 58, 0)
        cur.mergeCharFormat(cf)
        if not had_sel:
            cur.clearSelection()
            cur.movePosition(QTextCursor.MoveOperation.EndOfBlock)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return {
            "emphasis_mark": em_clean,
            "char_border_color": cb_col,
            "char_border_style": cb_st,
            "char_border_sz": cb_sz_out,
        }

    def set_run_rtl(self, enabled: bool = True) -> bool:
        """Set Word 16 Run-level BiDi/RTL flag (<w:rtl/>) on selection or current block."""
        if self._read_only or self._read_only_protection:
            return False
        cur = self.editor.textCursor()
        had_sel = cur.hasSelection()
        if not had_sel:
            cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        cf = QTextCharFormat()
        cf.setProperty(0x100000 + 59, bool(enabled))
        cur.mergeCharFormat(cf)
        if not had_sel:
            cur.clearSelection()
            cur.movePosition(QTextCursor.MoveOperation.EndOfBlock)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return bool(enabled)

    def insert_pageref_field(self, target_bookmark: str, display_page: str = "1") -> dict[str, str]:
        """Insert a Word 16 PAGEREF cross-reference field (`PAGEREF <target> \\h`) at cursor."""
        if self._read_only or self._read_only_protection:
            return {}
        tgt = str(target_bookmark or "").strip()
        if not tgt:
            return {}
        cur = self.editor.textCursor()
        if cur.hasSelection():
            cur.setPosition(cur.selectionEnd())
        cf = QTextCharFormat()
        cf.setProperty(0x100000 + 60, tgt)
        cf.setForeground(QColor("#0F6CBD"))
        cur.insertText(str(display_page or "1"), cf)
        # Reset char format for subsequent typing so PAGEREF does not bleed into following runs
        reset_cf = QTextCharFormat()
        reset_cf.setProperty(0x100000 + 60, "")
        cur.setCharFormat(reset_cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return {"pageref_target": tgt, "display_page": str(display_page or "1")}

    def set_table_look_flags(
        self,
        *,
        header_row: bool | None = None,
        last_row: bool | None = None,
        first_column: bool | None = None,
        last_column: bool | None = None,
        banded_rows: bool | None = None,
        banded_columns: bool | None = None,
    ) -> dict[str, bool]:
        """Configure Word 16 <w:tblLook> conditional formatting flags on the active table."""
        if self._read_only or self._read_only_protection:
            return {}
        tbl = self._resolve_active_table()
        if tbl is None:
            return {}
        tfmt = QTextTableFormat(tbl.format())
        if header_row is not None:
            tfmt.setHeaderRowCount(1 if header_row else 0)
        if banded_rows is not None:
            tfmt.setProperty(0x100000 + 19, bool(banded_rows))
        if last_row is not None:
            tfmt.setProperty(0x100000 + 61, bool(last_row))
        if first_column is not None:
            tfmt.setProperty(0x100000 + 62, bool(first_column))
        if last_column is not None:
            tfmt.setProperty(0x100000 + 63, bool(last_column))
        if banded_columns is not None:
            tfmt.setProperty(0x100000 + 64, bool(banded_columns))
        tbl.setFormat(tfmt)
        self._on_doc_modified()
        return {
            "header_row": bool(tfmt.headerRowCount() > 0),
            "last_row": bool(tfmt.property(0x100000 + 61)),
            "first_column": bool(tfmt.property(0x100000 + 62)),
            "last_column": bool(tfmt.property(0x100000 + 63)),
            "banded_rows": bool(tfmt.property(0x100000 + 19)),
            "banded_columns": bool(tfmt.property(0x100000 + 64)),
        }

    def add_threaded_comment(
        self,
        text: str,
        *,
        author: str = "HMS Reviewer",
        block_index: int | None = None,
        parent_comment_id: int | None = None,
        done: bool = False,
    ) -> dict[str, Any]:
        """Add a Word 16 comment or threaded reply linked via word/commentsExtended.xml & word/people.xml."""
        if self._read_only or self._read_only_protection:
            return {}
        body = str(text or "").strip()
        if not body:
            return {}
        from datetime import datetime, timezone

        next_id = self._new_note_id("comments")
        para_id = f"55F9{next_id + 1:04X}"
        parent_pid = ""
        target_block = int(block_index) if block_index is not None else self.editor.textCursor().blockNumber()
        if parent_comment_id is not None:
            for existing in self._comments:
                if int(existing.get("id", -1)) == int(parent_comment_id):
                    if not str(existing.get("para_id") or "").strip():
                        existing["para_id"] = f"55F9{int(existing.get('id', 0)) + 1:04X}"
                    parent_pid = str(existing["para_id"])
                    target_block = int(existing.get("block_index", target_block))
                    break
        entry: dict[str, Any] = {
            "id": next_id,
            "anchored": self._mark_comment(next_id, parent_comment_id, block_index),
            "author": str(author or "HMS Reviewer").strip() or "HMS Reviewer",
            "date": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "text": body,
            "block_index": max(0, target_block),
            "para_id": para_id,
            "parent_para_id": parent_pid,
            "done": bool(done),
            "durable_id": f"7A1C{next_id + 1:04X}",
        }
        self._comments.append(entry)
        self._refresh_comments_list()
        self._on_doc_modified()
        return dict(entry)

    def resolve_comment_thread(self, comment_id: int, done: bool = True) -> dict[str, Any]:
        """Mark a Word 16 comment thread and all its replies as resolved/unresolved (w15:done)."""
        if self._read_only or self._read_only_protection:
            return {}
        root = None
        for c in self._comments:
            if int(c.get("id", -1)) == int(comment_id):
                root = c
                break
        if root is None:
            return {}
        if not str(root.get("para_id") or "").strip():
            root["para_id"] = f"55F9{int(root.get('id', 0)) + 1:04X}"
        root_pid = str(root["para_id"])
        updated = 0
        for c in self._comments:
            if c is root or str(c.get("parent_para_id") or "") == root_pid:
                c["done"] = bool(done)
                updated += 1
        self._refresh_comments_list()
        self._on_doc_modified()
        return {"comment_id": int(comment_id), "para_id": root_pid, "done": bool(done), "updated_count": updated}

    def set_section_unequal_columns(
        self,
        widths_twips: list[int],
        *,
        space_twips: int = 720,
        line_between: bool = False,
    ) -> dict[str, Any]:
        """Configure Word 16 unequal multi-column layout (<w:cols w:equalWidth='0'><w:col .../></w:cols>)."""
        if self._read_only or self._read_only_protection:
            return {}
        clean_w = [max(720, int(w)) for w in widths_twips if int(w or 0) > 0]
        if len(clean_w) < 2:
            return {}
        sp = max(0, int(space_twips))
        self._page_setup["columns"] = len(clean_w)
        self._page_setup["column_widths_twips"] = clean_w
        self._page_setup["column_space_twips"] = sp
        self._page_setup["column_line_between"] = bool(line_between)
        self._on_doc_modified()
        return {
            "columns": len(clean_w),
            "column_widths_twips": list(clean_w),
            "column_space_twips": sp,
            "column_line_between": bool(line_between),
        }

    def set_table_accessibility_meta(self, caption: str = "", description: str = "") -> dict[str, str]:
        """Set Word 16 Table Alt-Text Title (<w:tblCaption>) and Description (<w:tblDescription>)."""
        if self._read_only or self._read_only_protection:
            return {}
        tbl = self._resolve_active_table()
        if tbl is None:
            return {}
        tfmt = QTextTableFormat(tbl.format())
        cap = str(caption or "").strip()
        desc = str(description or "").strip()
        tfmt.setProperty(0x100000 + 29, cap)
        tfmt.setProperty(0x100000 + 65, desc)
        tbl.setFormat(tfmt)
        self._on_doc_modified()
        return {"caption": cap, "description": desc}

    def insert_document_field(self, kind: str = "NUMWORDS", cached_value: str | None = None) -> dict[str, str]:
        """Insert a Word 16 dynamic document field (<w:fldSimple>: NUMWORDS, NUMCHARS, AUTHOR, TITLE)."""
        if self._read_only or self._read_only_protection:
            return {}
        k = str(kind or "NUMWORDS").strip().upper()
        if k not in ("NUMWORDS", "NUMCHARS", "AUTHOR", "TITLE"):
            return {}
        if cached_value is None:
            plain = self.editor.toPlainText()
            if k == "NUMWORDS":
                val = str(len(plain.split()))
            elif k == "NUMCHARS":
                val = str(len(plain))
            elif k == "AUTHOR":
                val = str(self._doc_props.get("doc_author") or "HMS-EDOC")
            else:
                val = str(self._doc_props.get("doc_title") or "Untitled")
        else:
            val = str(cached_value)
        cur = self.editor.textCursor()
        if cur.hasSelection():
            cur.setPosition(cur.selectionEnd())
        cf = QTextCharFormat()
        cf.setProperty(0x100000 + 66, k)
        cur.insertText(val, cf)
        reset_cf = QTextCharFormat()
        reset_cf.setProperty(0x100000 + 66, "")
        cur.setCharFormat(reset_cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return {"doc_field": k, "cached_value": val}

    # ── Round 27 Word 16 Parity: Disable Grid Snap, Fixed Table Layout & Floating WPS Text Boxes ──

    def set_paragraph_disable_grid_snap(self, enabled: bool = True) -> bool:
        """Toggle Word 16 Paragraph DisableLineHeightGrid (<w:snapToGrid w:val='0'/>) on current paragraph."""
        if self._read_only or self._read_only_protection:
            return False
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setProperty(0x100000 + 68, bool(enabled))
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return bool(enabled)

    def set_table_layout_fixed(self, fixed: bool = True) -> bool:
        """Toggle Word 16 Table Fixed Layout (<w:tblLayout w:type='fixed'/>; AllowAutoFit=False)."""
        if self._read_only or self._read_only_protection:
            return False
        tbl = self._resolve_active_table()
        if tbl is None:
            return False
        tfmt = QTextTableFormat(tbl.format())
        tfmt.setProperty(0x100000 + 67, bool(fixed))
        tbl.setFormat(tfmt)
        self._on_doc_modified()
        return bool(fixed)

    def insert_floating_textbox(
        self,
        text: str,
        *,
        x_pt: float = 72.0,
        y_pt: float = 180.0,
        w_pt: float = 220.0,
        h_pt: float = 72.0,
        fill_color: str = "#EFF6FF",
        border_color: str = "#185ABD",
        name: str = "",
        block_index: int = 0,
    ) -> dict[str, Any]:
        """Insert a Word 16 DrawingML Floating Text Box (<wps:wsp txBox='1'> / <w:txbxContent>)."""
        if self._read_only or self._read_only_protection:
            return {}
        if not hasattr(self, "_text_boxes"):
            self._text_boxes: list[dict[str, Any]] = []
        next_id = max((int(tb.get("id", 0)) for tb in self._text_boxes), default=0) + 1
        rec: dict[str, Any] = {
            "id": next_id,
            "name": str(name or f"Text Box {next_id}").strip(),
            "text": str(text or ""),
            "x_pt": max(0.0, float(x_pt)),
            "y_pt": max(0.0, float(y_pt)),
            "w_pt": max(36.0, float(w_pt)),
            "h_pt": max(24.0, float(h_pt)),
            "fill_color": str(fill_color or "").strip(),
            "border_color": str(border_color or "").strip(),
            "block_index": max(0, int(block_index)),
        }
        self._text_boxes.append(rec)
        self._on_doc_modified()
        return dict(rec)

    def list_floating_textboxes(self) -> list[dict[str, Any]]:
        return [dict(tb) for tb in getattr(self, "_text_boxes", [])]

    # ── Round 28 Word 16 Parity: Contextual Spacing, Checkbox SDT, Word 16 Settings & Custom XML Store ──

    def set_paragraph_contextual_spacing(self, enabled: bool = True) -> bool:
        """Toggle Word 16 Don't add space between paragraphs of same style (<w:contextualSpacing/>)."""
        if self._read_only or self._read_only_protection:
            return False
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setProperty(0x100000 + 69, bool(enabled))
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return bool(enabled)

    def insert_checkbox_content_control(
        self,
        *,
        alias: str = "Checkbox",
        tag: str = "",
        checked: bool = False,
        label: str = "",
    ) -> dict[str, Any]:
        """Insert a Word 16 interactive Checkbox Content Control (<w:sdt><w14:checkbox>)."""
        if self._read_only or self._read_only_protection:
            return {}
        cur = self.editor.textCursor()
        if cur.block().text().strip():
            cur.movePosition(QTextCursor.MoveOperation.EndOfBlock)
            cur.insertBlock()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setProperty(0x100000 + 49, "checkbox")
        bf.setProperty(0x100000 + 50, str(alias or "Checkbox").strip())
        bf.setProperty(0x100000 + 51, str(tag or "").strip())
        bf.setProperty(0x100000 + 70, bool(checked))
        cur.setBlockFormat(bf)
        glyph = "☒" if checked else "☐"
        cf = QTextCharFormat(cur.charFormat())
        cf.setFontFamilies(["MS Gothic"])
        plain = QTextCharFormat(cur.charFormat())
        cur.insertText(glyph, cf)
        if str(label or "").strip():
            cur.insertText(f" {label.strip()}", plain)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return {"sdt_kind": "checkbox", "sdt_alias": str(alias or "Checkbox").strip(), "sdt_tag": str(tag or "").strip(), "sdt_checked": bool(checked)}

    def set_document_word16_settings(
        self,
        *,
        read_only_recommended: bool | None = None,
        book_fold_printing: bool | None = None,
        book_fold_sheets: int | None = None,
        gutter_at_top: bool | None = None,
        consecutive_hyphen_limit: int | None = None,
        do_not_hyphenate_caps: bool | None = None,
        update_fields_on_open: bool | None = None,
        hide_spelling_errors: bool | None = None,
        hide_grammar_errors: bool | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 word/settings.xml publishing & review flags."""
        if read_only_recommended is not None:
            self._read_only_recommended = bool(read_only_recommended)
        if book_fold_printing is not None:
            self._book_fold_printing = bool(book_fold_printing)
        if book_fold_sheets is not None:
            self._book_fold_sheets = max(0, min(400, int(book_fold_sheets)))
        if gutter_at_top is not None:
            self._gutter_at_top = bool(gutter_at_top)
        if consecutive_hyphen_limit is not None:
            self._consecutive_hyphen_limit = max(0, min(99, int(consecutive_hyphen_limit)))
        if do_not_hyphenate_caps is not None:
            self._do_not_hyphenate_caps = bool(do_not_hyphenate_caps)
        if update_fields_on_open is not None:
            self._update_fields_on_open = bool(update_fields_on_open)
        if hide_spelling_errors is not None:
            self._hide_spelling_errors = bool(hide_spelling_errors)
        if hide_grammar_errors is not None:
            self._hide_grammar_errors = bool(hide_grammar_errors)
        self._on_doc_modified()
        return self.get_document_word16_settings()

    def get_document_word16_settings(self) -> dict[str, Any]:
        return {
            "read_only_recommended": bool(getattr(self, "_read_only_recommended", False)),
            "book_fold_printing": bool(getattr(self, "_book_fold_printing", False)),
            "book_fold_sheets": int(getattr(self, "_book_fold_sheets", 0) or 0),
            "gutter_at_top": bool(getattr(self, "_gutter_at_top", False)),
            "consecutive_hyphen_limit": int(getattr(self, "_consecutive_hyphen_limit", 0) or 0),
            "do_not_hyphenate_caps": bool(getattr(self, "_do_not_hyphenate_caps", False)),
            "update_fields_on_open": bool(getattr(self, "_update_fields_on_open", False)),
            "hide_spelling_errors": bool(getattr(self, "_hide_spelling_errors", False)),
            "hide_grammar_errors": bool(getattr(self, "_hide_grammar_errors", False)),
        }

    def add_custom_xml_part(self, xml: str, *, schema_uri: str = "", item_id: str = "") -> dict[str, Any]:
        """Attach a Word 16 Custom XML Data Store part (customXml/item{N}.xml)."""
        if not hasattr(self, "_custom_xml_parts"):
            self._custom_xml_parts: list[dict[str, Any]] = []
        raw_xml = str(xml or "").strip()
        if not raw_xml:
            raise ValueError("Custom XML body cannot be empty")
        idx = len(self._custom_xml_parts) + 1
        rec = {
            "item_id": str(item_id or f"{{7111E11F-BCD3-40EE-9CED-F00F3E1E{0x1400 + idx:04X}}}").strip(),
            "schema_uri": str(schema_uri or "").strip(),
            "xml": raw_xml,
        }
        self._custom_xml_parts.append(rec)
        self._on_doc_modified()
        return dict(rec)

    def list_custom_xml_parts(self) -> list[dict[str, Any]]:
        return [dict(p) for p in getattr(self, "_custom_xml_parts", [])]

    # ── Round 29 Word 16 Parity: View/Zoom, Track/Spacing Options, Section Break, Asian Typography, FitText & Floating Table ──

    def set_document_view_and_zoom(
        self,
        *,
        view_mode: str | None = None,
        zoom_percent: int | None = None,
        zoom_fit: str | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 word/settings.xml <w:view> and <w:zoom>."""
        if view_mode is not None:
            raw = str(view_mode or "").strip()
            norm = "normal" if raw == "draft" else raw
            self._view_mode = norm if norm in ("print", "web", "outline", "normal", "masterPages") else ""
        if zoom_percent is not None:
            zp = int(zoom_percent)
            self._zoom_percent = max(10, min(500, zp)) if zp > 0 else 0
            if self._zoom_percent > 0:
                self.on_zoom_changed(self._zoom_percent)
        if zoom_fit is not None:
            zf = str(zoom_fit or "").strip()
            self._zoom_fit = zf if zf in ("bestFit", "fullPage", "textFit") else ""
        self._on_doc_modified()
        return self.get_document_view_and_zoom()

    def get_document_view_and_zoom(self) -> dict[str, Any]:
        return {
            "view_mode": str(getattr(self, "_view_mode", "") or ""),
            "zoom_percent": int(getattr(self, "_zoom_percent", 0) or 0),
            "zoom_fit": str(getattr(self, "_zoom_fit", "") or ""),
        }

    def set_tracking_and_spacing_options(
        self,
        *,
        do_not_track_moves: bool | None = None,
        do_not_track_formatting: bool | None = None,
        no_punctuation_kerning: bool | None = None,
        char_spacing_control: str | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 word/settings.xml tracking and character spacing control flags."""
        if do_not_track_moves is not None:
            self._do_not_track_moves = bool(do_not_track_moves)
        if do_not_track_formatting is not None:
            self._do_not_track_formatting = bool(do_not_track_formatting)
        if no_punctuation_kerning is not None:
            self._no_punctuation_kerning = bool(no_punctuation_kerning)
        if char_spacing_control is not None:
            csc = str(char_spacing_control or "").strip()
            self._char_spacing_control = (
                csc
                if csc in ("doNotCompress", "compressPunctuation", "compressPunctuationAndJapaneseKana")
                else ""
            )
        self._on_doc_modified()
        return self.get_tracking_and_spacing_options()

    def get_tracking_and_spacing_options(self) -> dict[str, Any]:
        return {
            "do_not_track_moves": bool(getattr(self, "_do_not_track_moves", False)),
            "do_not_track_formatting": bool(getattr(self, "_do_not_track_formatting", False)),
            "no_punctuation_kerning": bool(getattr(self, "_no_punctuation_kerning", False)),
            "char_spacing_control": str(getattr(self, "_char_spacing_control", "") or ""),
        }

    def set_section_break_type(self, section_start_type: str) -> str:
        """Set Word 16 section break start type (<w:sectPr><w:type w:val='nextPage|continuous|evenPage|oddPage'/>)."""
        clean = str(section_start_type or "").strip()
        valid = clean if clean in ("nextPage", "continuous", "evenPage", "oddPage") else ""
        self._page_setup["section_start_type"] = valid
        self._on_doc_modified()
        return valid

    def set_paragraph_asian_typography(
        self,
        *,
        text_alignment: str | None = None,
        disable_kinsoku: bool | None = None,
        disable_overflow_punct: bool | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 paragraph <w:textAlignment>, <w:kinsoku w:val='0'/>, <w:overflowPunct w:val='0'/>."""
        if self._read_only or self._read_only_protection:
            return {}
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        if text_alignment is not None:
            ta = str(text_alignment or "").strip()
            bf.setProperty(0x100000 + 74, ta if ta in ("top", "center", "baseline", "bottom", "auto") else "")
        if disable_kinsoku is not None:
            bf.setProperty(0x100000 + 75, bool(disable_kinsoku))
        if disable_overflow_punct is not None:
            bf.setProperty(0x100000 + 76, bool(disable_overflow_punct))
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return {
            "text_alignment": str(bf.property(0x100000 + 74) or ""),
            "disable_kinsoku": bool(bf.property(0x100000 + 75)),
            "disable_overflow_punct": bool(bf.property(0x100000 + 76)),
        }

    def set_run_fit_text_and_web_hidden(
        self,
        *,
        fit_text_twips: int | None = None,
        web_hidden: bool | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 run <w:fitText w:val='...'/> and <w:webHidden/> on current selection or block."""
        if self._read_only or self._read_only_protection:
            return {}
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        cf = QTextCharFormat()
        if fit_text_twips is not None:
            ft = max(0, min(31680, int(fit_text_twips)))
            cf.setProperty(0x100000 + 77, ft)
        if web_hidden is not None:
            cf.setProperty(0x100000 + 78, bool(web_hidden))
        cur.mergeCharFormat(cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return {
            "fit_text_twips": int(fit_text_twips) if fit_text_twips is not None else 0,
            "web_hidden": bool(web_hidden) if web_hidden is not None else False,
        }

    def set_table_floating_wrap(
        self,
        enabled: bool = True,
        *,
        float_h_align: str = "center",
        float_v_offset_twips: int = 1,
    ) -> dict[str, Any]:
        """Configure Word 16 Around-Text floating table (<w:tblpPr> + <w:tblOverlap w:val='never'/>)."""
        if self._read_only or self._read_only_protection:
            return {}
        tbl = self._resolve_active_table()
        if tbl is None:
            return {}
        tf = QTextTableFormat(tbl.format())
        ha = str(float_h_align or "left").strip()
        if ha not in ("left", "center", "right", "inside", "outside"):
            ha = "left"
        vo = int(float_v_offset_twips)
        tf.setProperty(0x100000 + 71, bool(enabled))
        tf.setProperty(0x100000 + 72, ha if enabled else "")
        tf.setProperty(0x100000 + 73, vo if enabled else 0)
        tbl.setFormat(tf)
        self._on_doc_modified()
        return {
            "wrap_around_text": bool(enabled),
            "float_h_align": ha if enabled else "",
            "float_v_offset_twips": vo if enabled else 0,
        }

    # ── Round 30 Word 16 Parity: Publishing Settings, Revision View Filters, Table Indent/BiDi & Run NoProof/Combine ──

    def set_document_publishing_options(
        self,
        *,
        do_not_display_page_boundaries: bool | None = None,
        embed_truetype_fonts: bool | None = None,
        save_subset_fonts: bool | None = None,
        borders_do_not_surround_header: bool | None = None,
        borders_do_not_surround_footer: bool | None = None,
        decimal_symbol: str | None = None,
        list_separator: str | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 publishing & locale settings in word/settings.xml."""
        if do_not_display_page_boundaries is not None:
            self._do_not_display_page_boundaries = bool(do_not_display_page_boundaries)
        if embed_truetype_fonts is not None:
            self._embed_truetype_fonts = bool(embed_truetype_fonts)
        if save_subset_fonts is not None:
            self._save_subset_fonts = bool(save_subset_fonts)
        if borders_do_not_surround_header is not None:
            self._borders_do_not_surround_header = bool(borders_do_not_surround_header)
        if borders_do_not_surround_footer is not None:
            self._borders_do_not_surround_footer = bool(borders_do_not_surround_footer)
        if decimal_symbol is not None:
            self._decimal_symbol = str(decimal_symbol)[:4]
        if list_separator is not None:
            self._list_separator = str(list_separator)[:4]
        self._on_doc_modified()
        return self.get_document_publishing_options()

    def get_document_publishing_options(self) -> dict[str, Any]:
        return {
            "do_not_display_page_boundaries": bool(getattr(self, "_do_not_display_page_boundaries", False)),
            "embed_truetype_fonts": bool(getattr(self, "_embed_truetype_fonts", False)),
            "save_subset_fonts": bool(getattr(self, "_save_subset_fonts", False)),
            "borders_do_not_surround_header": bool(getattr(self, "_borders_do_not_surround_header", False)),
            "borders_do_not_surround_footer": bool(getattr(self, "_borders_do_not_surround_footer", False)),
            "decimal_symbol": str(getattr(self, "_decimal_symbol", "") or ""),
            "list_separator": str(getattr(self, "_list_separator", "") or ""),
        }

    def set_revision_view_filters(
        self,
        *,
        hide_ins_del: bool | None = None,
        hide_formatting: bool | None = None,
        hide_comments: bool | None = None,
    ) -> dict[str, bool]:
        """Configure Word 16 Show Markup filters (<w:revisionView>) in word/settings.xml."""
        if hide_ins_del is not None:
            self._rev_view_hide_ins_del = bool(hide_ins_del)
        if hide_formatting is not None:
            self._rev_view_hide_formatting = bool(hide_formatting)
        if hide_comments is not None:
            self._rev_view_hide_comments = bool(hide_comments)
        self._on_doc_modified()
        return self.get_revision_view_filters()

    def get_revision_view_filters(self) -> dict[str, bool]:
        return {
            "hide_ins_del": bool(getattr(self, "_rev_view_hide_ins_del", False)),
            "hide_formatting": bool(getattr(self, "_rev_view_hide_formatting", False)),
            "hide_comments": bool(getattr(self, "_rev_view_hide_comments", False)),
        }

    def set_table_indent_and_bidi(
        self,
        *,
        indent_twips: int | None = None,
        bidi_visual: bool | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 Table Left Indent (<w:tblInd>) and Right-to-Left column order (<w:bidiVisual/>)."""
        if self._read_only or self._read_only_protection:
            return {}
        tbl = self._resolve_active_table()
        if tbl is None:
            return {}
        tf = QTextTableFormat(tbl.format())
        if indent_twips is not None:
            ind = int(indent_twips)
            tf.setProperty(0x100000 + 79, ind)
            tf.setLeftMargin(max(0.0, ind / 20.0))
        if bidi_visual is not None:
            tf.setProperty(0x100000 + 80, bool(bidi_visual))
        tbl.setFormat(tf)
        self._on_doc_modified()
        return {
            "indent_twips": int(tf.property(0x100000 + 79) or 0),
            "bidi_visual": bool(tf.property(0x100000 + 80)),
        }

    def set_run_no_proof_and_combine(
        self,
        *,
        no_proof: bool | None = None,
        combine_brackets: str | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 Run Do-Not-Check-Spelling (<w:noProof/>) and Combine Characters (<w:eastAsianLayout>)."""
        if self._read_only or self._read_only_protection:
            return {}
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        cf = QTextCharFormat()
        if no_proof is not None:
            cf.setProperty(0x100000 + 81, bool(no_proof))
        if combine_brackets is not None:
            cb = str(combine_brackets or "").strip()
            valid = ("", "none", "round", "square", "angle", "curly")
            cf.setProperty(0x100000 + 82, cb if cb in valid else "")
        cur.mergeCharFormat(cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return {
            "no_proof": bool(no_proof) if no_proof is not None else bool(cur.charFormat().property(0x100000 + 81)),
            "combine_brackets": (
                str(combine_brackets or "").strip()
                if combine_brackets is not None
                else str(cur.charFormat().property(0x100000 + 82) or "")
            ),
        }

    # ── Round 31 Word 16 Parity: Privacy/Print Settings, Section Protection/Endnotes/BiDi, CJK Wrap & Cell Fit ──

    def set_document_privacy_and_print_options(
        self,
        *,
        remove_personal_information: bool | None = None,
        remove_date_and_time: bool | None = None,
        print_postscript_over_text: bool | None = None,
        print_forms_data: bool | None = None,
        do_not_auto_compress_pictures: bool | None = None,
    ) -> dict[str, bool]:
        """Configure Word 16 privacy & print settings in word/settings.xml."""
        if remove_personal_information is not None:
            self._remove_personal_information = bool(remove_personal_information)
        if remove_date_and_time is not None:
            self._remove_date_and_time = bool(remove_date_and_time)
        if print_postscript_over_text is not None:
            self._print_postscript_over_text = bool(print_postscript_over_text)
        if print_forms_data is not None:
            self._print_forms_data = bool(print_forms_data)
        if do_not_auto_compress_pictures is not None:
            self._do_not_auto_compress_pictures = bool(do_not_auto_compress_pictures)
        self._on_doc_modified()
        return self.get_document_privacy_and_print_options()

    def get_document_privacy_and_print_options(self) -> dict[str, bool]:
        return {
            "remove_personal_information": bool(getattr(self, "_remove_personal_information", False)),
            "remove_date_and_time": bool(getattr(self, "_remove_date_and_time", False)),
            "print_postscript_over_text": bool(getattr(self, "_print_postscript_over_text", False)),
            "print_forms_data": bool(getattr(self, "_print_forms_data", False)),
            "do_not_auto_compress_pictures": bool(getattr(self, "_do_not_auto_compress_pictures", False)),
        }

    def set_section_protection_and_endnotes(
        self,
        *,
        section_form_prot: bool | None = None,
        suppress_endnotes: bool | None = None,
        section_bidi: bool | None = None,
    ) -> dict[str, bool]:
        """Configure Word 16 section <w:formProt/>, <w:noEndnote/>, and <w:bidi/> inside <w:sectPr>."""
        if section_form_prot is not None:
            self._page_setup["section_form_prot"] = bool(section_form_prot)
        if suppress_endnotes is not None:
            self._page_setup["suppress_endnotes"] = bool(suppress_endnotes)
        if section_bidi is not None:
            self._page_setup["section_bidi"] = bool(section_bidi)
        self._on_doc_modified()
        return self.get_section_protection_and_endnotes()

    def get_section_protection_and_endnotes(self) -> dict[str, bool]:
        return {
            "section_form_prot": bool(self._page_setup.get("section_form_prot", False)),
            "suppress_endnotes": bool(self._page_setup.get("suppress_endnotes", False)),
            "section_bidi": bool(self._page_setup.get("section_bidi", False)),
        }

    def set_paragraph_cjk_spacing_and_wrap(
        self,
        *,
        disable_word_wrap: bool | None = None,
        disable_auto_space_de: bool | None = None,
        disable_auto_space_dn: bool | None = None,
    ) -> dict[str, bool]:
        """Configure Word 16 paragraph <w:wordWrap w:val='0'/>, <w:autoSpaceDE w:val='0'/>, <w:autoSpaceDN w:val='0'/>."""
        if self._read_only or self._read_only_protection:
            return {}
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        if disable_word_wrap is not None:
            bf.setProperty(0x100000 + 83, bool(disable_word_wrap))
        if disable_auto_space_de is not None:
            bf.setProperty(0x100000 + 84, bool(disable_auto_space_de))
        if disable_auto_space_dn is not None:
            bf.setProperty(0x100000 + 85, bool(disable_auto_space_dn))
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return {
            "disable_word_wrap": bool(bf.property(0x100000 + 83)),
            "disable_auto_space_de": bool(bf.property(0x100000 + 84)),
            "disable_auto_space_dn": bool(bf.property(0x100000 + 85)),
        }

    # ── Round 32 Word 16 Parity: Drawing Grid, Link Styles, Two-On-One, Proof State, RTL Gutter & DocGrid ──

    def set_document_grid_and_style_links(
        self,
        *,
        link_styles: bool | None = None,
        print_two_on_one: bool | None = None,
        proof_spelling_clean: bool | None = None,
        proof_grammar_clean: bool | None = None,
        drawing_grid_h_twips: int | None = None,
        drawing_grid_v_twips: int | None = None,
        display_grid_h_every: int | None = None,
        display_grid_v_every: int | None = None,
        grid_origin_not_margin: bool | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 drawing grid, linkStyles, printTwoOnOne, and proofState in word/settings.xml."""
        if link_styles is not None:
            self._link_styles = bool(link_styles)
        if print_two_on_one is not None:
            self._print_two_on_one = bool(print_two_on_one)
        if proof_spelling_clean is not None:
            self._proof_spelling_clean = bool(proof_spelling_clean)
        if proof_grammar_clean is not None:
            self._proof_grammar_clean = bool(proof_grammar_clean)
        if drawing_grid_h_twips is not None:
            self._drawing_grid_h_twips = max(0, int(drawing_grid_h_twips))
        if drawing_grid_v_twips is not None:
            self._drawing_grid_v_twips = max(0, int(drawing_grid_v_twips))
        if display_grid_h_every is not None:
            self._display_grid_h_every = max(0, int(display_grid_h_every))
        if display_grid_v_every is not None:
            self._display_grid_v_every = max(0, int(display_grid_v_every))
        if grid_origin_not_margin is not None:
            self._grid_origin_not_margin = bool(grid_origin_not_margin)
        self._on_doc_modified()
        return self.get_document_grid_and_style_links()

    def get_document_grid_and_style_links(self) -> dict[str, Any]:
        return {
            "link_styles": bool(getattr(self, "_link_styles", False)),
            "print_two_on_one": bool(getattr(self, "_print_two_on_one", False)),
            "proof_spelling_clean": bool(getattr(self, "_proof_spelling_clean", False)),
            "proof_grammar_clean": bool(getattr(self, "_proof_grammar_clean", False)),
            "drawing_grid_h_twips": int(getattr(self, "_drawing_grid_h_twips", 0) or 0),
            "drawing_grid_v_twips": int(getattr(self, "_drawing_grid_v_twips", 0) or 0),
            "display_grid_h_every": int(getattr(self, "_display_grid_h_every", 0) or 0),
            "display_grid_v_every": int(getattr(self, "_display_grid_v_every", 0) or 0),
            "grid_origin_not_margin": bool(getattr(self, "_grid_origin_not_margin", False)),
        }

    def set_section_doc_grid_and_rtl_gutter(
        self,
        *,
        rtl_gutter: bool | None = None,
        doc_grid_type: str | None = None,
        doc_grid_line_pitch: int | None = None,
        doc_grid_char_space: int | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 section <w:rtlGutter/> and <w:docGrid/> inside <w:sectPr>."""
        if rtl_gutter is not None:
            self._page_setup["rtl_gutter"] = bool(rtl_gutter)
        if doc_grid_type is not None:
            clean = str(doc_grid_type or "").strip()
            self._page_setup["doc_grid_type"] = clean if clean in ("default", "lines", "linesAndChars", "snapToChars") else ""
        if doc_grid_line_pitch is not None:
            self._page_setup["doc_grid_line_pitch"] = max(0, int(doc_grid_line_pitch))
        if doc_grid_char_space is not None:
            self._page_setup["doc_grid_char_space"] = int(doc_grid_char_space)
        self._on_doc_modified()
        return self.get_section_doc_grid_and_rtl_gutter()

    def get_section_doc_grid_and_rtl_gutter(self) -> dict[str, Any]:
        return {
            "rtl_gutter": bool(self._page_setup.get("rtl_gutter", False)),
            "doc_grid_type": str(self._page_setup.get("doc_grid_type") or ""),
            "doc_grid_line_pitch": int(self._page_setup.get("doc_grid_line_pitch") or 0),
            "doc_grid_char_space": int(self._page_setup.get("doc_grid_char_space") or 0),
        }

    def set_paragraph_right_ind_and_top_punct(
        self,
        *,
        disable_adjust_right_ind: bool | None = None,
        top_line_punct: bool | None = None,
    ) -> dict[str, bool]:
        """Configure Word 16 paragraph <w:adjustRightInd w:val='0'/> and <w:topLinePunct/>."""
        if self._read_only or self._read_only_protection:
            return {}
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        if disable_adjust_right_ind is not None:
            bf.setProperty(0x100000 + 88, bool(disable_adjust_right_ind))
        if top_line_punct is not None:
            bf.setProperty(0x100000 + 89, bool(top_line_punct))
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return {
            "disable_adjust_right_ind": bool(bf.property(0x100000 + 88)),
            "top_line_punct": bool(bf.property(0x100000 + 89)),
        }

    def set_table_cell_wrap_and_fit(
        self,
        row: int,
        col: int,
        *,
        no_wrap: bool | None = None,
        fit_text: bool | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 table cell <w:noWrap/> and <w:tcFitText/> on cell (row, col)."""
        if self._read_only or self._read_only_protection:
            return {}
        tbl = self._resolve_active_table()
        if tbl is None or row < 0 or col < 0 or row >= tbl.rows() or col >= tbl.columns():
            return {}
        cell = tbl.cellAt(int(row), int(col))
        cf = QTextTableCellFormat(cell.format().toTableCellFormat())
        if no_wrap is not None:
            cf.setProperty(0x100000 + 86, bool(no_wrap))
        if fit_text is not None:
            cf.setProperty(0x100000 + 87, bool(fit_text))
        cell.setFormat(cf)
        self._on_doc_modified()
        return {
            "row": int(row),
            "col": int(col),
            "no_wrap": bool(cf.property(0x100000 + 86)),
            "fit_text": bool(cf.property(0x100000 + 87)),
        }

    # ── Round 33 Word 16 Parity: Underline Color, AutoSpacing, Reverse Book Fold, Embed System Fonts, Grid Origin & Kinsoku ──

    def set_document_bookfold_rev_embed_sys_and_grid_origin(
        self,
        *,
        embed_system_fonts: bool | None = None,
        book_fold_rev_printing: bool | None = None,
        drawing_grid_h_origin_twips: int | None = None,
        drawing_grid_v_origin_twips: int | None = None,
        no_line_breaks_before: str | None = None,
        no_line_breaks_after: str | None = None,
        strict_first_and_last_chars: bool | None = None,
        do_not_shade_form_data: bool | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 embedSystemFonts, bookFoldRevPrinting, drawingGrid origin, Kinsoku, and doNotShadeFormData."""
        if embed_system_fonts is not None:
            self._embed_system_fonts = bool(embed_system_fonts)
        if book_fold_rev_printing is not None:
            self._book_fold_rev_printing = bool(book_fold_rev_printing)
        if drawing_grid_h_origin_twips is not None:
            self._drawing_grid_h_origin_twips = max(0, int(drawing_grid_h_origin_twips))
        if drawing_grid_v_origin_twips is not None:
            self._drawing_grid_v_origin_twips = max(0, int(drawing_grid_v_origin_twips))
        if no_line_breaks_before is not None:
            self._no_line_breaks_before = str(no_line_breaks_before)
        if no_line_breaks_after is not None:
            self._no_line_breaks_after = str(no_line_breaks_after)
        if strict_first_and_last_chars is not None:
            self._strict_first_and_last_chars = bool(strict_first_and_last_chars)
        if do_not_shade_form_data is not None:
            self._do_not_shade_form_data = bool(do_not_shade_form_data)
        self._on_doc_modified()
        return self.get_document_bookfold_rev_embed_sys_and_grid_origin()

    def get_document_bookfold_rev_embed_sys_and_grid_origin(self) -> dict[str, Any]:
        return {
            "embed_system_fonts": bool(getattr(self, "_embed_system_fonts", False)),
            "book_fold_rev_printing": bool(getattr(self, "_book_fold_rev_printing", False)),
            "drawing_grid_h_origin_twips": int(getattr(self, "_drawing_grid_h_origin_twips", 0) or 0),
            "drawing_grid_v_origin_twips": int(getattr(self, "_drawing_grid_v_origin_twips", 0) or 0),
            "no_line_breaks_before": str(getattr(self, "_no_line_breaks_before", "") or ""),
            "no_line_breaks_after": str(getattr(self, "_no_line_breaks_after", "") or ""),
            "strict_first_and_last_chars": bool(getattr(self, "_strict_first_and_last_chars", False)),
            "do_not_shade_form_data": bool(getattr(self, "_do_not_shade_form_data", False)),
        }

    def set_paragraph_auto_spacing(
        self,
        *,
        space_before_auto: bool | None = None,
        space_after_auto: bool | None = None,
    ) -> dict[str, bool]:
        """Configure Word 16 paragraph <w:spacing w:beforeAutospacing='1' w:afterAutospacing='1'/>."""
        if self._read_only or self._read_only_protection:
            return {}
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        if space_before_auto is not None:
            bf.setProperty(0x100000 + 90, bool(space_before_auto))
        if space_after_auto is not None:
            bf.setProperty(0x100000 + 91, bool(space_after_auto))
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return {
            "space_before_auto": bool(bf.property(0x100000 + 90)),
            "space_after_auto": bool(bf.property(0x100000 + 91)),
        }

    def set_selection_underline_color(self, color_hex: str, *, underline_style: str = "") -> dict[str, Any]:
        """Apply Word 16 colored underline (<w:u w:val='...' w:color='RRGGBB'/>) to current selection or block."""
        if self._read_only or self._read_only_protection:
            return {}
        clean = str(color_hex or "").strip().lstrip("#")
        norm = f"#{clean.upper()}" if len(clean) == 6 and all(c in "0123456789abcdefABCDEF" for c in clean) else ""
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        cf = QTextCharFormat()
        cf.setProperty(0x100000 + 92, norm)
        if norm:
            cf.setFontUnderline(True)
            cf.setUnderlineColor(QColor(norm))
        st = str(underline_style or "").strip().lower()
        if st:
            cf.setProperty(0x100000 + 13, st)
            cf.setFontUnderline(st != "none")
        cur.mergeCharFormat(cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return {"underline_color": norm, "underline_style": st or "single"}

    # ── Round 34 Word 16 Parity: Notes Options, Paper Trays, Theme Lang, Style Locks & Run Effects ──

    def set_document_notes_options_and_forms_save(
        self,
        *,
        save_forms_data: bool | None = None,
        footnote_pos: str | None = None,
        footnote_num_fmt: str | None = None,
        footnote_num_start: int | None = None,
        footnote_num_restart: str | None = None,
        endnote_pos: str | None = None,
        endnote_num_fmt: str | None = None,
        endnote_num_start: int | None = None,
        endnote_num_restart: str | None = None,
        theme_font_lang_latin: str | None = None,
        theme_font_lang_ea: str | None = None,
        theme_font_lang_bidi: str | None = None,
        style_lock_theme: bool | None = None,
        style_lock_qf_set: bool | None = None,
        do_not_include_subdocs_in_stats: bool | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 footnotePr/endnotePr, saveFormsData, themeFontLang & style lock flags."""
        if save_forms_data is not None:
            self._save_forms_data = bool(save_forms_data)
        if footnote_pos is not None:
            v = str(footnote_pos).strip()
            self._footnote_pos = v if v in ("pageBottom", "beneathText", "sectEnd", "docEnd") else ""
        if footnote_num_fmt is not None:
            self._footnote_num_fmt = str(footnote_num_fmt).strip()
        if footnote_num_start is not None:
            self._footnote_num_start = max(0, min(16383, int(footnote_num_start)))
        if footnote_num_restart is not None:
            v = str(footnote_num_restart).strip()
            self._footnote_num_restart = v if v in ("continuous", "eachSect", "eachPage") else ""
        if endnote_pos is not None:
            v = str(endnote_pos).strip()
            self._endnote_pos = v if v in ("sectEnd", "docEnd") else ""
        if endnote_num_fmt is not None:
            self._endnote_num_fmt = str(endnote_num_fmt).strip()
        if endnote_num_start is not None:
            self._endnote_num_start = max(0, min(16383, int(endnote_num_start)))
        if endnote_num_restart is not None:
            v = str(endnote_num_restart).strip()
            self._endnote_num_restart = v if v in ("continuous", "eachSect") else ""
        if theme_font_lang_latin is not None:
            self._theme_font_lang_latin = str(theme_font_lang_latin).strip()
        if theme_font_lang_ea is not None:
            self._theme_font_lang_ea = str(theme_font_lang_ea).strip()
        if theme_font_lang_bidi is not None:
            self._theme_font_lang_bidi = str(theme_font_lang_bidi).strip()
        if style_lock_theme is not None:
            self._style_lock_theme = bool(style_lock_theme)
        if style_lock_qf_set is not None:
            self._style_lock_qf_set = bool(style_lock_qf_set)
        if do_not_include_subdocs_in_stats is not None:
            self._do_not_include_subdocs_in_stats = bool(do_not_include_subdocs_in_stats)
        self._on_doc_modified()
        return self.get_document_notes_options_and_forms_save()

    def get_document_notes_options_and_forms_save(self) -> dict[str, Any]:
        return {
            "save_forms_data": bool(getattr(self, "_save_forms_data", False)),
            "footnote_pos": str(getattr(self, "_footnote_pos", "") or ""),
            "footnote_num_fmt": str(getattr(self, "_footnote_num_fmt", "") or ""),
            "footnote_num_start": int(getattr(self, "_footnote_num_start", 0) or 0),
            "footnote_num_restart": str(getattr(self, "_footnote_num_restart", "") or ""),
            "endnote_pos": str(getattr(self, "_endnote_pos", "") or ""),
            "endnote_num_fmt": str(getattr(self, "_endnote_num_fmt", "") or ""),
            "endnote_num_start": int(getattr(self, "_endnote_num_start", 0) or 0),
            "endnote_num_restart": str(getattr(self, "_endnote_num_restart", "") or ""),
            "theme_font_lang_latin": str(getattr(self, "_theme_font_lang_latin", "") or ""),
            "theme_font_lang_ea": str(getattr(self, "_theme_font_lang_ea", "") or ""),
            "theme_font_lang_bidi": str(getattr(self, "_theme_font_lang_bidi", "") or ""),
            "style_lock_theme": bool(getattr(self, "_style_lock_theme", False)),
            "style_lock_qf_set": bool(getattr(self, "_style_lock_qf_set", False)),
            "do_not_include_subdocs_in_stats": bool(getattr(self, "_do_not_include_subdocs_in_stats", False)),
        }

    def set_section_paper_source_trays(
        self,
        *,
        first_page_tray: int | None = None,
        other_pages_tray: int | None = None,
    ) -> dict[str, int]:
        """Configure Word 16 section <w:paperSrc w:first='...' w:other='...'/> printer paper trays."""
        if first_page_tray is not None:
            self._page_setup["paper_src_first_tray"] = max(0, int(first_page_tray))
        if other_pages_tray is not None:
            self._page_setup["paper_src_other_tray"] = max(0, int(other_pages_tray))
        self._on_doc_modified()
        return self.get_section_paper_source_trays()

    def get_section_paper_source_trays(self) -> dict[str, int]:
        return {
            "first_page_tray": int(self._page_setup.get("paper_src_first_tray", 0) or 0),
            "other_pages_tray": int(self._page_setup.get("paper_src_other_tray", 0) or 0),
        }

    def set_selection_spec_vanish_and_effect(
        self,
        *,
        spec_vanish: bool | None = None,
        text_anim_effect: str | None = None,
    ) -> dict[str, Any]:
        """Apply Word 16 <w:specVanish/> and <w:effect w:val='...'/> to current selection or block."""
        if self._read_only or self._read_only_protection:
            return {}
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        cf = QTextCharFormat()
        if spec_vanish is not None:
            cf.setProperty(0x100000 + 93, bool(spec_vanish))
        valid_eff = ("shimmer", "sparkleText", "blinkBackground", "antsRed", "lasVegasLights", "marchingBlackAnts")
        norm_eff = ""
        if text_anim_effect is not None:
            v = str(text_anim_effect).strip()
            norm_eff = v if v in valid_eff else ""
            cf.setProperty(0x100000 + 94, norm_eff)
        cur.mergeCharFormat(cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return {
            "spec_vanish": bool(spec_vanish) if spec_vanish is not None else bool(cf.property(0x100000 + 93)),
            "text_anim_effect": norm_eff,
        }

    # ── Round 35 Word 16 Parity: App Props, CompatMode, FormsDesign, PgBorders & LineNum Options ──

    def set_document_extended_props_and_compat(
        self,
        *,
        doc_company: str | None = None,
        doc_manager: str | None = None,
        doc_hyperlink_base: str | None = None,
        compat_mode: int | None = None,
        forms_design: bool | None = None,
        align_borders_and_edges: bool | None = None,
        always_show_placeholder_text: bool | None = None,
        click_and_type_style: str | None = None,
        default_table_style: str | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 docProps/app.xml (Company/Manager/HyperlinkBase) and settings.xml compat/design flags."""
        if doc_company is not None:
            self._doc_props["doc_company"] = str(doc_company).strip()
        if doc_manager is not None:
            self._doc_props["doc_manager"] = str(doc_manager).strip()
        if doc_hyperlink_base is not None:
            self._doc_props["doc_hyperlink_base"] = str(doc_hyperlink_base).strip()
        if compat_mode is not None:
            cm = int(compat_mode)
            self._compat_mode = cm if 11 <= cm <= 16 else 0
        if forms_design is not None:
            self._forms_design = bool(forms_design)
        if align_borders_and_edges is not None:
            self._align_borders_and_edges = bool(align_borders_and_edges)
        if always_show_placeholder_text is not None:
            self._always_show_placeholder_text = bool(always_show_placeholder_text)
        if click_and_type_style is not None:
            self._click_and_type_style = str(click_and_type_style).strip()
        if default_table_style is not None:
            self._default_table_style = str(default_table_style).strip()
        self._on_doc_modified()
        return self.get_document_extended_props_and_compat()

    def get_document_extended_props_and_compat(self) -> dict[str, Any]:
        return {
            "doc_company": str(self._doc_props.get("doc_company", "") or ""),
            "doc_manager": str(self._doc_props.get("doc_manager", "") or ""),
            "doc_hyperlink_base": str(self._doc_props.get("doc_hyperlink_base", "") or ""),
            "compat_mode": int(getattr(self, "_compat_mode", 0) or 0),
            "forms_design": bool(getattr(self, "_forms_design", False)),
            "align_borders_and_edges": bool(getattr(self, "_align_borders_and_edges", False)),
            "always_show_placeholder_text": bool(getattr(self, "_always_show_placeholder_text", False)),
            "click_and_type_style": str(getattr(self, "_click_and_type_style", "") or ""),
            "default_table_style": str(getattr(self, "_default_table_style", "") or ""),
        }

    def set_section_border_display_and_line_num_options(
        self,
        *,
        page_border_color: str | None = None,
        page_border_sz: int | None = None,
        page_border_offset_from: str | None = None,
        page_border_z_order: str | None = None,
        page_border_display: str | None = None,
        line_numbering: bool | None = None,
        line_num_count_by: int | None = None,
        line_num_start: int | None = None,
        line_num_distance_twips: int | None = None,
        line_num_restart: str | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 <w:pgBorders offsetFrom/zOrder/display> and <w:lnNumType start/distance>."""
        if page_border_color is not None:
            self._page_setup["page_border_color"] = str(page_border_color).strip()
            self._page_border_accent = bool(self._page_setup["page_border_color"])
        if page_border_sz is not None:
            self._page_setup["page_border_sz"] = max(2, min(96, int(page_border_sz)))
        if page_border_offset_from is not None:
            v = str(page_border_offset_from).strip()
            self._page_setup["page_border_offset_from"] = v if v in ("page", "text") else ""
        if page_border_z_order is not None:
            v = str(page_border_z_order).strip()
            self._page_setup["page_border_z_order"] = v if v in ("front", "back") else ""
        if page_border_display is not None:
            v = str(page_border_display).strip()
            self._page_setup["page_border_display"] = v if v in ("allPages", "firstPage", "notFirstPage") else ""
        if line_numbering is not None:
            self._page_setup["line_numbering"] = bool(line_numbering)
            self.editor.line_numbering = bool(line_numbering)
            self.editor.document().setDocumentMargin(32.0 if self.editor.line_numbering else 4.0)
        if line_num_count_by is not None:
            cb = max(1, min(100, int(line_num_count_by)))
            self._page_setup["line_num_count_by"] = cb
            self.editor.line_num_count_by = cb
        if line_num_start is not None:
            self._page_setup["line_num_start"] = max(0, min(32767, int(line_num_start)))
        if line_num_distance_twips is not None:
            self._page_setup["line_num_distance_twips"] = max(0, min(14400, int(line_num_distance_twips)))
        if line_num_restart is not None:
            v = str(line_num_restart).strip()
            self._page_setup["line_num_restart"] = v if v in ("newPage", "newSection", "continuous") else "newPage"
        self._on_doc_modified()
        return self.get_section_border_display_and_line_num_options()

    def get_section_border_display_and_line_num_options(self) -> dict[str, Any]:
        return {
            "page_border_color": str(self._page_setup.get("page_border_color", "") or ""),
            "page_border_sz": int(self._page_setup.get("page_border_sz", 12) or 12),
            "page_border_offset_from": str(self._page_setup.get("page_border_offset_from", "") or ""),
            "page_border_z_order": str(self._page_setup.get("page_border_z_order", "") or ""),
            "page_border_display": str(self._page_setup.get("page_border_display", "") or ""),
            "line_numbering": bool(self._page_setup.get("line_numbering", False)),
            "line_num_count_by": int(self._page_setup.get("line_num_count_by", 1) or 1),
            "line_num_start": int(self._page_setup.get("line_num_start", 0) or 0),
            "line_num_distance_twips": int(self._page_setup.get("line_num_distance_twips", 0) or 0),
            "line_num_restart": str(self._page_setup.get("line_num_restart", "") or ""),
        }

    # ── Round 36 Word 16 Parity: Core Timestamps/Lang, Multi-Mode Protection, Multi-Tabs, OpenType & PageBorder/ChapSep ──

    def set_document_core_timestamps_and_protection(
        self,
        *,
        document_protection_edit: str | None = None,
        doc_last_modified_by: str | None = None,
        doc_revision: str | None = None,
        doc_created_utc: str | None = None,
        doc_modified_utc: str | None = None,
        doc_language: str | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 <w:documentProtection w:edit='readOnly|comments|trackedChanges|forms'/> and core.xml timestamps/lang."""
        if document_protection_edit is not None:
            mode = str(document_protection_edit).strip()
            valid = ("", "readOnly", "comments", "trackedChanges", "forms")
            self._document_protection_edit = mode if mode in valid else ""
            if self._document_protection_edit == "readOnly":
                self._read_only_protection = True
            elif self._document_protection_edit in ("", "comments", "trackedChanges", "forms"):
                self._read_only_protection = False
            self.editor.setReadOnly(self._read_only or self._read_only_protection)
        if doc_last_modified_by is not None:
            self._doc_props["doc_last_modified_by"] = str(doc_last_modified_by).strip()
        if doc_revision is not None:
            self._doc_props["doc_revision"] = str(doc_revision).strip()
        if doc_created_utc is not None:
            self._doc_props["doc_created_utc"] = str(doc_created_utc).strip()
        if doc_modified_utc is not None:
            self._doc_props["doc_modified_utc"] = str(doc_modified_utc).strip()
        if doc_language is not None:
            self._doc_props["doc_language"] = str(doc_language).strip()
        self._on_doc_modified()
        return self.get_document_core_timestamps_and_protection()

    def get_document_core_timestamps_and_protection(self) -> dict[str, Any]:
        return {
            "document_protection_edit": str(getattr(self, "_document_protection_edit", "") or ("readOnly" if self._read_only_protection else "")),
            "doc_last_modified_by": str(self._doc_props.get("doc_last_modified_by", "") or ""),
            "doc_revision": str(self._doc_props.get("doc_revision", "") or ""),
            "doc_created_utc": str(self._doc_props.get("doc_created_utc", "") or ""),
            "doc_modified_utc": str(self._doc_props.get("doc_modified_utc", "") or ""),
            "doc_language": str(self._doc_props.get("doc_language", "") or ""),
        }

    def set_paragraph_multi_tab_stops(self, tab_stops: list[dict[str, Any]]) -> list[dict[str, Any]]:
        """Configure Word 16 multi-tab stops (<w:tabs><w:tab w:val='left|center|right|decimal|bar' w:leader='...' w:pos='N'/>)."""
        if self._read_only:
            return []
        valid_align = ("left", "center", "right", "decimal", "bar")
        valid_leader = ("", "none", "dot", "hyphen", "underscore", "heavy", "middleDot")
        clean: list[dict[str, Any]] = []
        for entry in tab_stops or []:
            if not isinstance(entry, dict):
                continue
            pos = max(0, min(31680, int(entry.get("pos_twips") or 0)))
            if pos <= 0:
                continue
            al = str(entry.get("align") or "left").strip()
            ldr = str(entry.get("leader") or "").strip()
            clean.append(
                {
                    "pos_twips": pos,
                    "align": al if al in valid_align else "left",
                    "leader": ldr if ldr in valid_leader else "",
                }
            )
        clean.sort(key=lambda d: d["pos_twips"])
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setProperty(0x100000 + 95, json.dumps(clean, ensure_ascii=False))
        qt_tabs: list[QTextOption.Tab] = []
        for entry in clean:
            pos_px = max(24.0, min(680.0, (entry["pos_twips"] / 20.0) * (96.0 / 72.0)))
            al_t = entry["align"]
            if al_t == "center":
                qt_tabs.append(QTextOption.Tab(pos_px, QTextOption.TabType.CenterTab))
            elif al_t == "right":
                qt_tabs.append(QTextOption.Tab(pos_px, QTextOption.TabType.RightTab))
            elif al_t == "decimal":
                qt_tabs.append(QTextOption.Tab(pos_px, QTextOption.TabType.DelimiterTab, "."))
            else:
                qt_tabs.append(QTextOption.Tab(pos_px, QTextOption.TabType.LeftTab))
        bf.setTabPositions(qt_tabs)
        cur.setBlockFormat(bf)
        self._on_doc_modified()
        return clean

    def get_paragraph_multi_tab_stops(self) -> list[dict[str, Any]]:
        raw = self.editor.textCursor().blockFormat().property(0x100000 + 95)
        if isinstance(raw, str) and raw.strip():
            try:
                parsed = json.loads(raw)
                if isinstance(parsed, list):
                    return [d for d in parsed if isinstance(d, dict)]
            except Exception:
                return []
        return []

    def set_selection_opentype_typography(
        self,
        *,
        ligatures: str | None = None,
        num_form: str | None = None,
        num_spacing: str | None = None,
        stylistic_set: int | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 OpenType run typography (<w14:ligatures>, <w14:numForm>, <w14:numSpacing>, <w14:stylisticSets>)."""
        if self._read_only:
            return {}
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        cf = QTextCharFormat()
        if ligatures is not None:
            v = str(ligatures).strip()
            valid_lig = (
                "",
                "none",
                "standard",
                "contextual",
                "historical",
                "discretional",
                "standardContextual",
                "standardHistorical",
                "contextualHistorical",
                "standardDiscretional",
                "contextualDiscretional",
                "historicalDiscretional",
                "standardContextualHistorical",
                "standardContextualDiscretional",
                "standardHistoricalDiscretional",
                "contextualHistoricalDiscretional",
                "all",
            )
            cf.setProperty(0x100000 + 96, v if v in valid_lig else "")
        if num_form is not None:
            v = str(num_form).strip()
            cf.setProperty(0x100000 + 97, v if v in ("", "default", "lining", "oldStyle") else "")
        if num_spacing is not None:
            v = str(num_spacing).strip()
            cf.setProperty(0x100000 + 98, v if v in ("", "default", "proportional", "tabular") else "")
        if stylistic_set is not None:
            cf.setProperty(0x100000 + 99, max(0, min(20, int(stylistic_set))))
        cur.mergeCharFormat(cf)
        self.editor.mergeCurrentCharFormat(cf)
        self._on_doc_modified()
        return self.get_selection_opentype_typography()

    def get_selection_opentype_typography(self) -> dict[str, Any]:
        cf = self.editor.textCursor().charFormat()
        return {
            "ligatures": str(cf.property(0x100000 + 96) or "").strip(),
            "num_form": str(cf.property(0x100000 + 97) or "").strip(),
            "num_spacing": str(cf.property(0x100000 + 98) or "").strip(),
            "stylistic_set": max(0, min(20, int(cf.property(0x100000 + 99) or 0))),
        }

    def set_section_border_style_and_chapter_numbering(
        self,
        *,
        page_border_color: str | None = None,
        page_border_style: str | None = None,
        page_border_sz: int | None = None,
        page_border_space_top: int | None = None,
        page_border_space_bottom: int | None = None,
        page_border_space_left: int | None = None,
        page_border_space_right: int | None = None,
        page_number_chap_style: int | None = None,
        page_number_chap_sep: str | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 <w:pgBorders> line style + per-side spacing and <w:pgNumType chapStyle/chapSep>."""
        if page_border_color is not None:
            self._page_setup["page_border_color"] = str(page_border_color).strip()
            self._page_border_accent = bool(self._page_setup["page_border_color"])
        if page_border_style is not None:
            v = str(page_border_style).strip()
            valid_st = ("", "single", "double", "triple", "dashed", "dotted", "dotDash", "thickThinSmallGap", "thinThickSmallGap", "wave", "doubleWave", "threeDEmboss")
            self._page_setup["page_border_style"] = v if v in valid_st else "single"
        if page_border_sz is not None:
            self._page_setup["page_border_sz"] = max(2, min(96, int(page_border_sz)))
        if page_border_space_top is not None:
            self._page_setup["page_border_space_top"] = max(0, min(31, int(page_border_space_top)))
        if page_border_space_bottom is not None:
            self._page_setup["page_border_space_bottom"] = max(0, min(31, int(page_border_space_bottom)))
        if page_border_space_left is not None:
            self._page_setup["page_border_space_left"] = max(0, min(31, int(page_border_space_left)))
        if page_border_space_right is not None:
            self._page_setup["page_border_space_right"] = max(0, min(31, int(page_border_space_right)))
        if page_number_chap_style is not None:
            self._page_setup["page_number_chap_style"] = max(0, min(9, int(page_number_chap_style)))
        if page_number_chap_sep is not None:
            v = str(page_number_chap_sep).strip()
            self._page_setup["page_number_chap_sep"] = v if v in ("", "hyphen", "period", "colon", "emDash", "enDash") else ""
        self._on_doc_modified()
        return self.get_section_border_style_and_chapter_numbering()

    def get_section_border_style_and_chapter_numbering(self) -> dict[str, Any]:
        return {
            "page_border_color": str(self._page_setup.get("page_border_color", "") or ""),
            "page_border_style": str(self._page_setup.get("page_border_style", "") or ""),
            "page_border_sz": int(self._page_setup.get("page_border_sz", 12) or 12),
            "page_border_space_top": int(self._page_setup.get("page_border_space_top", 0) or 0),
            "page_border_space_bottom": int(self._page_setup.get("page_border_space_bottom", 0) or 0),
            "page_border_space_left": int(self._page_setup.get("page_border_space_left", 0) or 0),
            "page_border_space_right": int(self._page_setup.get("page_border_space_right", 0) or 0),
            "page_number_chap_style": int(self._page_setup.get("page_number_chap_style", 0) or 0),
            "page_number_chap_sep": str(self._page_setup.get("page_number_chap_sep", "") or ""),
        }

    # ── Round 37 Word 16 Parity: DocVars, DocumentType, Cell Margins (tcMar), Paragraph Pattern Shading/Borders, w14 Effects & Complex-Script ──

    def set_document_vars_and_type_settings(
        self,
        *,
        doc_vars: dict[str, str] | list[tuple[str, str]] | list[list[str]] | None = None,
        document_type: str | None = None,
        save_preview_picture: bool | None = None,
        auto_format_override: bool | None = None,
        summary_length: int | None = None,
        do_not_validate_against_schema: bool | None = None,
        save_xml_data_only: bool | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 settings.xml <w:docVars>, <w:documentType>, <w:savePreviewPicture>, <w:autoFormatOverride>, <w:summaryLength>, XML validation flags."""
        if self._read_only:
            return self.get_document_vars_and_type_settings()
        if doc_vars is not None:
            if isinstance(doc_vars, dict):
                self._doc_vars = [[str(k).strip(), str(v)] for k, v in doc_vars.items() if str(k).strip()]
            else:
                self._doc_vars = [
                    [str(pair[0]).strip(), str(pair[1])]
                    for pair in doc_vars
                    if len(pair) >= 2 and str(pair[0]).strip()
                ]
        if document_type is not None:
            dt = str(document_type).strip()
            self._document_type = dt if dt in ("", "notSpecified", "letter", "eMail") else ""
        if save_preview_picture is not None:
            self._save_preview_picture = bool(save_preview_picture)
        if auto_format_override is not None:
            self._auto_format_override = bool(auto_format_override)
        if summary_length is not None:
            self._summary_length = max(0, min(100, int(summary_length)))
        if do_not_validate_against_schema is not None:
            self._do_not_validate_against_schema = bool(do_not_validate_against_schema)
        if save_xml_data_only is not None:
            self._save_xml_data_only = bool(save_xml_data_only)
        self._on_doc_modified()
        return self.get_document_vars_and_type_settings()

    def get_document_vars_and_type_settings(self) -> dict[str, Any]:
        return {
            "doc_vars": [list(pair) for pair in getattr(self, "_doc_vars", [])],
            "document_type": str(getattr(self, "_document_type", "") or ""),
            "save_preview_picture": bool(getattr(self, "_save_preview_picture", False)),
            "auto_format_override": bool(getattr(self, "_auto_format_override", False)),
            "summary_length": int(getattr(self, "_summary_length", 0) or 0),
            "do_not_validate_against_schema": bool(getattr(self, "_do_not_validate_against_schema", False)),
            "save_xml_data_only": bool(getattr(self, "_save_xml_data_only", False)),
        }

    def set_table_cell_margins(
        self,
        row: int,
        col: int,
        *,
        top_twips: int = 0,
        bottom_twips: int = 0,
        left_twips: int = 0,
        right_twips: int = 0,
    ) -> dict[str, int]:
        """Set Word 16 per-cell margins (<w:tcPr><w:tcMar><w:top/bottom/left/right/>) on active table cell."""
        if self._read_only:
            return {}
        tbl = self._resolve_active_table()
        if tbl is None or not (0 <= row < tbl.rows() and 0 <= col < tbl.columns()):
            return {}
        tcell = tbl.cellAt(int(row), int(col))
        cf = QTextTableCellFormat(tcell.format().toTableCellFormat())
        mt = max(0, min(2880, int(top_twips)))
        mb = max(0, min(2880, int(bottom_twips)))
        ml = max(0, min(2880, int(left_twips)))
        mr = max(0, min(2880, int(right_twips)))
        cf.setProperty(0x100000 + 100, mt)
        cf.setProperty(0x100000 + 101, mb)
        cf.setProperty(0x100000 + 102, ml)
        cf.setProperty(0x100000 + 103, mr)
        if mt > 0:
            cf.setTopPadding(mt / 20.0)
        if mb > 0:
            cf.setBottomPadding(mb / 20.0)
        if ml > 0:
            cf.setLeftPadding(ml / 20.0)
        if mr > 0:
            cf.setRightPadding(mr / 20.0)
        tcell.setFormat(cf)
        self._on_doc_modified()
        return {
            "row": int(row),
            "col": int(col),
            "margin_top_twips": mt,
            "margin_bottom_twips": mb,
            "margin_left_twips": ml,
            "margin_right_twips": mr,
        }

    def set_paragraph_pattern_shading_and_borders(
        self,
        *,
        shading_fill: str | None = None,
        shading_pattern: str | None = None,
        shading_pattern_color: str | None = None,
        border_color: str | None = None,
        border_style: str | None = None,
        border_between: bool | None = None,
        border_bar: bool | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 paragraph <w:shd w:val='pct20|diagStripe|...' w:color='...' w:fill='...'/> and <w:pBdr><w:between/><w:bar/>."""
        if self._read_only:
            return {}
        cur = self.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        if shading_fill is not None:
            sf = str(shading_fill).strip()
            if sf and QColor(sf if sf.startswith("#") else f"#{sf}").isValid():
                bf.setBackground(QColor(sf if sf.startswith("#") else f"#{sf}"))
        if shading_pattern is not None:
            bf.setProperty(0x100000 + 106, str(shading_pattern).strip())
        if shading_pattern_color is not None:
            pc = str(shading_pattern_color).strip().lstrip("#")
            bf.setProperty(0x100000 + 107, f"#{pc.upper()}" if len(pc) == 6 else "")
        if border_color is not None:
            bc = str(border_color).strip().lstrip("#")
            bf.setProperty(0x100000 + 3, f"#{bc.upper()}" if len(bc) == 6 else "")
        if border_style is not None:
            bf.setProperty(0x100000 + 27, str(border_style).strip())
        if border_between is not None:
            bf.setProperty(0x100000 + 104, bool(border_between))
        if border_bar is not None:
            bf.setProperty(0x100000 + 105, bool(border_bar))
        cur.setBlockFormat(bf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return {
            "shading_pattern": str(bf.property(0x100000 + 106) or ""),
            "shading_pattern_color": str(bf.property(0x100000 + 107) or ""),
            "border_color": str(bf.property(0x100000 + 3) or ""),
            "border_style": str(bf.property(0x100000 + 27) or ""),
            "border_between": bool(bf.property(0x100000 + 104)),
            "border_bar": bool(bf.property(0x100000 + 105)),
        }

    def set_selection_w14_glow_outline_and_cs_font(
        self,
        *,
        glow_color: str | None = None,
        glow_radius_pt: float | None = None,
        text_outline_color: str | None = None,
        text_outline_pt: float | None = None,
        text_shadow_w14: bool | None = None,
        font_cs: str | None = None,
        bold_cs: bool | None = None,
        italic_cs: bool | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 Office 2010+ w14 text effects (<w14:glow>, <w14:shadow>, <w14:textOutline>) and Complex Script font/weight (<w:rFonts w:cs>, <w:bCs/>, <w:iCs/>)."""
        if self._read_only:
            return {}
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        cf = QTextCharFormat()
        if glow_color is not None:
            gc = str(glow_color).strip().lstrip("#")
            cf.setProperty(0x100000 + 108, f"#{gc.upper()}" if len(gc) == 6 else "")
        if glow_radius_pt is not None:
            cf.setProperty(0x100000 + 109, round(max(0.0, min(72.0, float(glow_radius_pt))), 2))
        if text_outline_color is not None:
            oc = str(text_outline_color).strip().lstrip("#")
            cf.setProperty(0x100000 + 110, f"#{oc.upper()}" if len(oc) == 6 else "")
        if text_outline_pt is not None:
            cf.setProperty(0x100000 + 111, round(max(0.0, min(24.0, float(text_outline_pt))), 2))
        if text_shadow_w14 is not None:
            cf.setProperty(0x100000 + 112, bool(text_shadow_w14))
        if font_cs is not None:
            cf.setProperty(0x100000 + 113, str(font_cs).strip())
        if bold_cs is not None:
            cf.setProperty(0x100000 + 114, bool(bold_cs))
        if italic_cs is not None:
            cf.setProperty(0x100000 + 115, bool(italic_cs))
        cur.mergeCharFormat(cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        rcf = cur.charFormat()
        return {
            "glow_color": str(rcf.property(0x100000 + 108) or ""),
            "glow_radius_pt": float(rcf.property(0x100000 + 109) or 0.0),
            "text_outline_color": str(rcf.property(0x100000 + 110) or ""),
            "text_outline_pt": float(rcf.property(0x100000 + 111) or 0.0),
            "text_shadow_w14": bool(rcf.property(0x100000 + 112)),
            "font_cs": str(rcf.property(0x100000 + 113) or ""),
            "bold_cs": bool(rcf.property(0x100000 + 114)),
            "italic_cs": bool(rcf.property(0x100000 + 115)),
        }

    # ── Round 38 Word 16 Parity: Attached Template, RSIDs, WritingStyle, Table Band/CNF/Hidden, PageBorder Shadow/Frame, w14 Reflection/TextFill/CntxtAlts & EastAsian ──

    def set_document_template_rsids_and_writing_style(
        self,
        *,
        attached_template: str | None = None,
        rsid_root: str | None = None,
        rsids: list[str] | None = None,
        active_writing_style_lang: str | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 settings.xml <w:attachedTemplate>, <w:rsids>, and <w:activeWritingStyle>."""
        if self._read_only:
            return {
                "attached_template": str(getattr(self, "_attached_template", "") or ""),
                "rsid_root": str(getattr(self, "_rsid_root", "") or ""),
                "rsids": list(getattr(self, "_rsids", [])),
                "active_writing_style_lang": str(getattr(self, "_active_writing_style_lang", "") or ""),
            }
        if attached_template is not None:
            self._attached_template = str(attached_template).strip()
        if rsid_root is not None:
            clean_root = str(rsid_root).strip().upper()
            self._rsid_root = clean_root if len(clean_root) == 8 else ""
        if rsids is not None:
            self._rsids = [str(r).strip().upper() for r in rsids if len(str(r).strip()) == 8]
        if active_writing_style_lang is not None:
            self._active_writing_style_lang = str(active_writing_style_lang).strip()
        self._on_doc_modified()
        return {
            "attached_template": str(getattr(self, "_attached_template", "") or ""),
            "rsid_root": str(getattr(self, "_rsid_root", "") or ""),
            "rsids": list(getattr(self, "_rsids", [])),
            "active_writing_style_lang": str(getattr(self, "_active_writing_style_lang", "") or ""),
        }

    def set_table_band_sizes_and_row_cell_flags(
        self,
        *,
        style_row_band_size: int | None = None,
        style_col_band_size: int | None = None,
        hidden_rows: list[int] | None = None,
        row_cnf_styles: list[str] | None = None,
        cell_row: int = 0,
        cell_col: int = 0,
        cell_hide_mark: bool | None = None,
        cell_cnf_style: str | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 <w:tblStyleRowBandSize>/<w:tblStyleColBandSize>, row <w:hidden>/<w:cnfStyle>, and cell <w:hideMark>/<w:cnfStyle>."""
        if self._read_only:
            return {}
        tbl = self._resolve_active_table()
        if tbl is None:
            return {}
        tf = QTextTableFormat(tbl.format())
        if style_row_band_size is not None:
            tf.setProperty(0x100000 + 118, max(0, min(16, int(style_row_band_size))))
        if style_col_band_size is not None:
            tf.setProperty(0x100000 + 119, max(0, min(16, int(style_col_band_size))))
        if hidden_rows is not None:
            clean_hr = sorted({int(r) for r in hidden_rows if 0 <= int(r) < tbl.rows()})
            tf.setProperty(0x100000 + 120, json.dumps(clean_hr))
        if row_cnf_styles is not None:
            tf.setProperty(0x100000 + 121, json.dumps([str(s).strip() for s in row_cnf_styles]))
        tbl.setFormat(tf)
        if 0 <= int(cell_row) < tbl.rows() and 0 <= int(cell_col) < tbl.columns():
            tcell = tbl.cellAt(int(cell_row), int(cell_col))
            cf = QTextTableCellFormat(tcell.format().toTableCellFormat())
            if cell_hide_mark is not None:
                cf.setProperty(0x100000 + 116, bool(cell_hide_mark))
            if cell_cnf_style is not None:
                cf.setProperty(0x100000 + 117, str(cell_cnf_style).strip())
            tcell.setFormat(cf)
        self._on_doc_modified()
        return {
            "style_row_band_size": int(tf.property(0x100000 + 118) or 0),
            "style_col_band_size": int(tf.property(0x100000 + 119) or 0),
            "hidden_rows": json.loads(str(tf.property(0x100000 + 120) or "[]")),
            "row_cnf_styles": json.loads(str(tf.property(0x100000 + 121) or "[]")),
        }

    def set_section_page_border_shadow_frame(
        self,
        *,
        color: str | None = None,
        shadow: bool | None = None,
        frame: bool | None = None,
        size_eighths_pt: int | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 <w:pgBorders> edge attributes w:shadow='1' and w:frame='1'."""
        if self._read_only:
            return {}
        if color is not None:
            c = str(color).strip().lstrip("#")
            self._page_setup["page_border_color"] = f"#{c.upper()}" if len(c) == 6 else ""
            self._page_border_accent = bool(self._page_setup["page_border_color"])
        if size_eighths_pt is not None:
            self._page_setup["page_border_sz"] = max(2, min(96, int(size_eighths_pt)))
        if shadow is not None:
            self._page_setup["page_border_shadow"] = bool(shadow)
        if frame is not None:
            self._page_setup["page_border_frame"] = bool(frame)
        self._apply_paper_style()
        self._on_doc_modified()
        return {
            "page_border_color": str(self._page_setup.get("page_border_color") or ""),
            "page_border_sz": int(self._page_setup.get("page_border_sz") or 12),
            "page_border_shadow": bool(self._page_setup.get("page_border_shadow", False)),
            "page_border_frame": bool(self._page_setup.get("page_border_frame", False)),
        }

    def set_selection_w14_reflection_textfill_cntxtalts_and_ea_layout(
        self,
        *,
        reflection: bool | None = None,
        reflection_blur_pt: float | None = None,
        reflection_distance_pt: float | None = None,
        reflection_alpha_pct: int | None = None,
        text_fill_gradient_start: str | None = None,
        text_fill_gradient_end: str | None = None,
        text_fill_gradient_angle_deg: float | None = None,
        contextual_alternates: bool | None = None,
        east_asian_vert: bool | None = None,
        east_asian_combine: bool | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 <w14:reflection>, <w14:textFill>, <w14:cntxtAlts/> and <w:eastAsianLayout w:vert/w:combine>."""
        if self._read_only:
            return {}
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        cf = QTextCharFormat()
        if reflection is not None:
            cf.setProperty(0x100000 + 122, bool(reflection))
        if reflection_blur_pt is not None:
            cf.setProperty(0x100000 + 123, round(max(0.0, min(50.0, float(reflection_blur_pt))), 2))
        if reflection_distance_pt is not None:
            cf.setProperty(0x100000 + 124, round(max(0.0, min(50.0, float(reflection_distance_pt))), 2))
        if reflection_alpha_pct is not None:
            cf.setProperty(0x100000 + 125, max(1, min(100, int(reflection_alpha_pct))))
        if text_fill_gradient_start is not None:
            c1 = str(text_fill_gradient_start).strip().lstrip("#")
            cf.setProperty(0x100000 + 126, f"#{c1.upper()}" if len(c1) == 6 else "")
        if text_fill_gradient_end is not None:
            c2 = str(text_fill_gradient_end).strip().lstrip("#")
            cf.setProperty(0x100000 + 127, f"#{c2.upper()}" if len(c2) == 6 else "")
        if text_fill_gradient_angle_deg is not None:
            cf.setProperty(0x100000 + 128, round(float(text_fill_gradient_angle_deg) % 360.0, 2))
        if contextual_alternates is not None:
            cf.setProperty(0x100000 + 129, bool(contextual_alternates))
        if east_asian_vert is not None:
            cf.setProperty(0x100000 + 130, bool(east_asian_vert))
        if east_asian_combine is not None:
            cf.setProperty(0x100000 + 131, bool(east_asian_combine))
        cur.mergeCharFormat(cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        rcf = cur.charFormat()
        return {
            "reflection": bool(rcf.property(0x100000 + 122)),
            "reflection_blur_pt": float(rcf.property(0x100000 + 123) or 0.0),
            "reflection_distance_pt": float(rcf.property(0x100000 + 124) or 0.0),
            "reflection_alpha_pct": int(rcf.property(0x100000 + 125) or 0),
            "text_fill_gradient_start": str(rcf.property(0x100000 + 126) or ""),
            "text_fill_gradient_end": str(rcf.property(0x100000 + 127) or ""),
            "text_fill_gradient_angle_deg": float(rcf.property(0x100000 + 128) or 0.0),
            "contextual_alternates": bool(rcf.property(0x100000 + 129)),
            "east_asian_vert": bool(rcf.property(0x100000 + 130)),
            "east_asian_combine": bool(rcf.property(0x100000 + 131)),
        }

    # ── Round 39 Word 16 OOXML Parity: tblStylePr, Mail Merge Settings, Ruby/Permissions & Font Table Audit ──

    def configure_table_conditional_style_banding(
        self,
        *,
        header_fill_hex: str | None = None,
        band_fill_hex: str | None = None,
        last_row_fill_hex: str | None = None,
        first_col_bold: bool | None = None,
        banded_rows: bool | None = None,
        header_row: bool | None = None,
        last_row: bool | None = None,
        first_column: bool | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 conditional table style rules (<w:tblStylePr w:type="firstRow|band1Horz|lastRow|firstCol">) on the active table."""
        if self._read_only:
            return {}
        tbl = self._resolve_active_table()
        if tbl is None:
            return {}
        tf = QTextTableFormat(tbl.format())

        def _norm_hex(v: str | None) -> str:
            c = str(v or "").strip().lstrip("#")
            return f"#{c.upper()}" if len(c) == 6 else ""

        if header_fill_hex is not None:
            tf.setProperty(0x100000 + 137, _norm_hex(header_fill_hex))
        if band_fill_hex is not None:
            tf.setProperty(0x100000 + 138, _norm_hex(band_fill_hex))
        if last_row_fill_hex is not None:
            tf.setProperty(0x100000 + 139, _norm_hex(last_row_fill_hex))
        if first_col_bold is not None:
            tf.setProperty(0x100000 + 140, bool(first_col_bold))
        if banded_rows is not None:
            tf.setProperty(0x100000 + 19, bool(banded_rows))
        if header_row is not None:
            tf.setHeaderRowCount(1 if header_row else 0)
        if last_row is not None:
            tf.setProperty(0x100000 + 61, bool(last_row))
        if first_column is not None:
            tf.setProperty(0x100000 + 62, bool(first_column))
        tbl.setFormat(tf)
        self._on_doc_modified()
        return {
            "style_header_fill_hex": str(tf.property(0x100000 + 137) or ""),
            "style_band_fill_hex": str(tf.property(0x100000 + 138) or ""),
            "style_last_row_fill_hex": str(tf.property(0x100000 + 139) or ""),
            "style_first_col_bold": bool(tf.property(0x100000 + 140)),
            "header_row": bool(tf.headerRowCount() > 0),
            "banded_rows": bool(tf.property(0x100000 + 19)),
            "last_row": bool(tf.property(0x100000 + 61)),
            "first_column": bool(tf.property(0x100000 + 62)),
        }

    def configure_word16_mail_merge_settings(
        self,
        *,
        doc_type: str | None = None,
        data_type: str | None = None,
        query: str | None = None,
        data_source: str | None = None,
    ) -> dict[str, Any]:
        """Configure Word 16 <w:mailMerge> in word/settings.xml and mailMergeSource rel in settings.xml.rels."""
        if self._read_only:
            return {
                "mail_merge_doc_type": str(getattr(self, "_mail_merge_doc_type", "") or ""),
                "mail_merge_data_type": str(getattr(self, "_mail_merge_data_type", "") or ""),
                "mail_merge_query": str(getattr(self, "_mail_merge_query", "") or ""),
                "mail_merge_data_source": str(getattr(self, "_mail_merge_data_source", "") or ""),
            }
        valid_doc = ("", "formLetters", "mailingLabels", "envelopes", "catalog")
        valid_data = ("", "textFile", "spreadsheet", "database", "native", "odbc")
        if doc_type is not None:
            dt = str(doc_type).strip()
            self._mail_merge_doc_type = dt if dt in valid_doc else "formLetters"
        if data_type is not None:
            dd = str(data_type).strip()
            self._mail_merge_data_type = dd if dd in valid_data else "textFile"
        if query is not None:
            self._mail_merge_query = str(query).strip()
        if data_source is not None:
            self._mail_merge_data_source = str(data_source).strip()
        self._on_doc_modified()
        return {
            "mail_merge_doc_type": str(getattr(self, "_mail_merge_doc_type", "") or ""),
            "mail_merge_data_type": str(getattr(self, "_mail_merge_data_type", "") or ""),
            "mail_merge_query": str(getattr(self, "_mail_merge_query", "") or ""),
            "mail_merge_data_source": str(getattr(self, "_mail_merge_data_source", "") or ""),
        }

    def insert_phonetic_ruby_and_range_permission(
        self,
        base_text: str,
        *,
        ruby_text: str = "",
        ruby_align: str = "center",
        ruby_hps: int = 10,
        char_style_id: str = "",
        editable_region_group: str = "",
    ) -> dict[str, Any]:
        """Insert a run with Word 16 Phonetic Guide (<w:ruby>), character style (<w:rStyle>), and optional paragraph <w:permStart>/<w:permEnd>."""
        if self._read_only:
            return {}
        cur = self.editor.textCursor()
        if not cur.atBlockStart():
            cur.insertBlock()
        ed_grp = str(editable_region_group or "").strip()
        valid_grps = ("everyone", "editors", "contributors", "owners", "current")
        if ed_grp:
            ed_grp = ed_grp if ed_grp in valid_grps else "everyone"
            bf = QTextBlockFormat(cur.blockFormat())
            bf.setProperty(0x100000 + 136, ed_grp)
            cur.setBlockFormat(bf)
        cf = QTextCharFormat()
        cf.setFontFamilies(["Calibri"])
        cf.setFontPointSize(11.0)
        c_sid = str(char_style_id or "").strip()
        if c_sid:
            cf.setProperty(0x100000 + 132, c_sid)
            if c_sid in ("Strong", "IntenseEmphasis"):
                cf.setFontWeight(QFont.Weight.Bold)
            if c_sid in ("Emphasis", "IntenseEmphasis"):
                cf.setFontItalic(True)
            if c_sid == "IntenseEmphasis":
                cf.setForeground(QColor("#185ABD"))
        r_txt = str(ruby_text or "").strip()
        valid_raln = ("center", "distributeLetter", "distributeSpace", "left", "right")
        r_aln = str(ruby_align or "center").strip()
        if r_aln not in valid_raln:
            r_aln = "center"
        r_hps_val = max(6, min(36, int(ruby_hps or 10)))
        if r_txt:
            cf.setProperty(0x100000 + 133, r_txt)
            cf.setProperty(0x100000 + 134, r_aln)
            cf.setProperty(0x100000 + 135, r_hps_val)
        cur.insertText(str(base_text or ""), cf)
        self.editor.setTextCursor(cur)
        self._on_doc_modified()
        return {
            "base_text": str(base_text or ""),
            "ruby_text": r_txt,
            "ruby_align": r_aln if r_txt else "",
            "ruby_hps": r_hps_val if r_txt else 0,
            "char_style_id": c_sid,
            "editable_region_group": ed_grp,
        }

    def audit_word16_font_table_and_style_parity(self, docx_path: str | Path) -> dict[str, Any]:
        """Audit a generated .docx package for Word 16 fontTable PANOSE/sig, conditional tblStylePr, character styles, ruby, permStart, and mailMerge."""
        import zipfile as _zf

        p = Path(docx_path)
        if not p.is_file():
            raise FileNotFoundError(f"DOCX not found: {p}")
        with _zf.ZipFile(p, "r") as zf:
            names = set(zf.namelist())
            font_xml = zf.read("word/fontTable.xml").decode("utf-8", errors="replace") if "word/fontTable.xml" in names else ""
            styles_xml = zf.read("word/styles.xml").decode("utf-8", errors="replace") if "word/styles.xml" in names else ""
            settings_xml = zf.read("word/settings.xml").decode("utf-8", errors="replace") if "word/settings.xml" in names else ""
            doc_xml = zf.read("word/document.xml").decode("utf-8", errors="replace") if "word/document.xml" in names else ""
            set_rels = zf.read("word/_rels/settings.xml.rels").decode("utf-8", errors="replace") if "word/_rels/settings.xml.rels" in names else ""
        checks = {
            "font_table_panose1": "<w:panose1 " in font_xml,
            "font_table_sig": "<w:sig " in font_xml,
            "styles_tbl_style_pr": "<w:tblStylePr " in styles_xml,
            "styles_char_styles": ('w:styleId="Strong"' in styles_xml and 'w:styleId="Emphasis"' in styles_xml),
            "document_ruby": "<w:ruby>" in doc_xml,
            "document_perm_start": "<w:permStart " in doc_xml and "<w:permEnd " in doc_xml,
            "document_rstyle": "<w:rStyle " in doc_xml,
            "settings_mail_merge": "<w:mailMerge>" in settings_xml,
            "settings_mail_merge_rel": "relationships/mailMergeSource" in set_rels,
        }
        return {
            "path": str(p),
            "checks": checks,
            "passed_count": sum(1 for v in checks.values() if v),
            "total_checks": len(checks),
            "all_core_font_and_style_ready": bool(checks["font_table_panose1"] and checks["font_table_sig"] and checks["styles_char_styles"]),
        }

    def load_document_model(self, model: dict[str, Any]) -> None:
        self._suppress_change_signal = True
        try:
            self.header_edit.setText(str(model.get("header_text") or ""))
            self.footer_edit.setText(str(model.get("footer_text") or ""))
            self._different_first_page = bool(model.get("different_first_page", False))
            self._first_header_text = str(model.get("first_header_text") or "")
            self._first_footer_text = str(model.get("first_footer_text") or "")
            self._different_odd_even = bool(model.get("different_odd_even", False))
            self._even_header_text = str(model.get("even_header_text") or "")
            self._even_footer_text = str(model.get("even_footer_text") or "")
            self._comments = list(model.get("comments") or [])
            self._text_boxes = list(model.get("text_boxes") or [])
            self._custom_xml_parts = list(model.get("custom_xml_parts") or [])
            self._glossary_entries = list(model.get("glossary_entries") or [])
            self._read_only_recommended = bool(model.get("read_only_recommended", False))
            self._book_fold_printing = bool(model.get("book_fold_printing", False))
            self._book_fold_sheets = max(0, int(model.get("book_fold_sheets") or 0))
            self._gutter_at_top = bool(model.get("gutter_at_top", False))
            self._consecutive_hyphen_limit = max(0, int(model.get("consecutive_hyphen_limit") or 0))
            self._do_not_hyphenate_caps = bool(model.get("do_not_hyphenate_caps", False))
            self._update_fields_on_open = bool(model.get("update_fields_on_open", False))
            self._hide_spelling_errors = bool(model.get("hide_spelling_errors", False))
            self._hide_grammar_errors = bool(model.get("hide_grammar_errors", False))
            self._view_mode = str(model.get("view_mode") or "").strip()
            self._zoom_percent = max(0, int(model.get("zoom_percent") or 0))
            self._zoom_fit = str(model.get("zoom_fit") or "").strip()
            self._do_not_track_moves = bool(model.get("do_not_track_moves", False))
            self._do_not_track_formatting = bool(model.get("do_not_track_formatting", False))
            self._no_punctuation_kerning = bool(model.get("no_punctuation_kerning", False))
            self._char_spacing_control = str(model.get("char_spacing_control") or "").strip()
            self._do_not_display_page_boundaries = bool(model.get("do_not_display_page_boundaries", False))
            self._embed_truetype_fonts = bool(model.get("embed_truetype_fonts", False))
            self._save_subset_fonts = bool(model.get("save_subset_fonts", False))
            self._borders_do_not_surround_header = bool(model.get("borders_do_not_surround_header", False))
            self._borders_do_not_surround_footer = bool(model.get("borders_do_not_surround_footer", False))
            self._rev_view_hide_ins_del = bool(model.get("rev_view_hide_ins_del", False))
            self._rev_view_hide_formatting = bool(model.get("rev_view_hide_formatting", False))
            self._rev_view_hide_comments = bool(model.get("rev_view_hide_comments", False))
            self._decimal_symbol = str(model.get("decimal_symbol") or "")
            self._list_separator = str(model.get("list_separator") or "")
            self._remove_personal_information = bool(model.get("remove_personal_information", False))
            self._remove_date_and_time = bool(model.get("remove_date_and_time", False))
            self._print_postscript_over_text = bool(model.get("print_postscript_over_text", False))
            self._print_forms_data = bool(model.get("print_forms_data", False))
            self._do_not_auto_compress_pictures = bool(model.get("do_not_auto_compress_pictures", False))
            self._link_styles = bool(model.get("link_styles", False))
            self._print_two_on_one = bool(model.get("print_two_on_one", False))
            self._proof_spelling_clean = bool(model.get("proof_spelling_clean", False))
            self._proof_grammar_clean = bool(model.get("proof_grammar_clean", False))
            self._drawing_grid_h_twips = max(0, int(model.get("drawing_grid_h_twips") or 0))
            self._drawing_grid_v_twips = max(0, int(model.get("drawing_grid_v_twips") or 0))
            self._display_grid_h_every = max(0, int(model.get("display_grid_h_every") or 0))
            self._display_grid_v_every = max(0, int(model.get("display_grid_v_every") or 0))
            self._grid_origin_not_margin = bool(model.get("grid_origin_not_margin", False))
            self._embed_system_fonts = bool(model.get("embed_system_fonts", False))
            self._book_fold_rev_printing = bool(model.get("book_fold_rev_printing", False))
            self._drawing_grid_h_origin_twips = max(0, int(model.get("drawing_grid_h_origin_twips") or 0))
            self._drawing_grid_v_origin_twips = max(0, int(model.get("drawing_grid_v_origin_twips") or 0))
            self._no_line_breaks_before = str(model.get("no_line_breaks_before") or "")
            self._no_line_breaks_after = str(model.get("no_line_breaks_after") or "")
            self._strict_first_and_last_chars = bool(model.get("strict_first_and_last_chars", False))
            self._do_not_shade_form_data = bool(model.get("do_not_shade_form_data", False))
            self._save_forms_data = bool(model.get("save_forms_data", False))
            self._footnote_pos = str(model.get("footnote_pos") or "").strip()
            self._footnote_num_start = max(0, int(model.get("footnote_num_start") or 0))
            self._footnote_num_restart = str(model.get("footnote_num_restart") or "").strip()
            self._endnote_pos = str(model.get("endnote_pos") or "").strip()
            self._endnote_num_fmt = str(model.get("endnote_num_fmt") or "").strip()
            self._endnote_num_start = max(0, int(model.get("endnote_num_start") or 0))
            self._endnote_num_restart = str(model.get("endnote_num_restart") or "").strip()
            self._theme_font_lang_latin = str(model.get("theme_font_lang_latin") or "").strip()
            self._theme_font_lang_ea = str(model.get("theme_font_lang_ea") or "").strip()
            self._theme_font_lang_bidi = str(model.get("theme_font_lang_bidi") or "").strip()
            self._style_lock_theme = bool(model.get("style_lock_theme", False))
            self._style_lock_qf_set = bool(model.get("style_lock_qf_set", False))
            self._do_not_include_subdocs_in_stats = bool(model.get("do_not_include_subdocs_in_stats", False))
            self._compat_mode = max(0, int(model.get("compat_mode") or 0))
            self._forms_design = bool(model.get("forms_design", False))
            self._align_borders_and_edges = bool(model.get("align_borders_and_edges", False))
            self._always_show_placeholder_text = bool(model.get("always_show_placeholder_text", False))
            self._click_and_type_style = str(model.get("click_and_type_style") or "").strip()
            self._default_table_style = str(model.get("default_table_style") or "").strip()
            self._document_protection_edit = str(model.get("document_protection_edit") or "").strip()
            raw_dv = model.get("doc_vars") or []
            if isinstance(raw_dv, dict):
                self._doc_vars = [[str(k).strip(), str(v)] for k, v in raw_dv.items() if str(k).strip()]
            else:
                self._doc_vars = [
                    [str(pair[0]).strip(), str(pair[1])]
                    for pair in raw_dv
                    if isinstance(pair, (list, tuple)) and len(pair) >= 2 and str(pair[0]).strip()
                ]
            self._document_type = str(model.get("document_type") or "").strip()
            self._save_preview_picture = bool(model.get("save_preview_picture", False))
            self._auto_format_override = bool(model.get("auto_format_override", False))
            self._summary_length = max(0, min(100, int(model.get("summary_length") or 0)))
            self._do_not_validate_against_schema = bool(model.get("do_not_validate_against_schema", False))
            self._save_xml_data_only = bool(model.get("save_xml_data_only", False))
            self._attached_template = str(model.get("attached_template") or "").strip()
            self._rsid_root = str(model.get("rsid_root") or "").strip().upper()
            self._rsids = [str(r).strip().upper() for r in (model.get("rsids") or []) if str(r).strip()]
            self._active_writing_style_lang = str(model.get("active_writing_style_lang") or "").strip()
            self._mail_merge_doc_type = str(model.get("mail_merge_doc_type") or "").strip()
            self._mail_merge_data_type = str(model.get("mail_merge_data_type") or "").strip()
            self._mail_merge_query = str(model.get("mail_merge_query") or "").strip()
            self._mail_merge_data_source = str(model.get("mail_merge_data_source") or "").strip()
            self._footnotes = list(model.get("footnotes") or [])
            self._endnotes = list(model.get("endnotes") or [])
            self._footnote_num_fmt = str(model.get("footnote_num_fmt") or "").strip()
            self._doc_props = {
                "doc_title": str(model.get("doc_title") or ""),
                "doc_author": str(model.get("doc_author") or ""),
                "doc_subject": str(model.get("doc_subject") or ""),
                "doc_keywords": str(model.get("doc_keywords") or ""),
                "doc_category": str(model.get("doc_category") or ""),
                "doc_description": str(model.get("doc_description") or ""),
                "doc_status": str(model.get("doc_status") or ""),
                "doc_company": str(model.get("doc_company") or ""),
                "doc_manager": str(model.get("doc_manager") or ""),
                "doc_hyperlink_base": str(model.get("doc_hyperlink_base") or ""),
                "doc_last_modified_by": str(model.get("doc_last_modified_by") or ""),
                "doc_revision": str(model.get("doc_revision") or ""),
                "doc_created_utc": str(model.get("doc_created_utc") or ""),
                "doc_modified_utc": str(model.get("doc_modified_utc") or ""),
                "doc_language": str(model.get("doc_language") or ""),
            }
            raw_cp = model.get("custom_props") or {}
            self._custom_props = {str(k): str(v) for k, v in raw_cp.items() if str(k).strip()} if isinstance(raw_cp, dict) else {}
            self._page_setup.clear()
            self._page_setup.update({**DEFAULT_PAGE_SETUP, **(model.get("page_setup") or {})})
            self.editor.line_numbering = bool(self._page_setup.get("line_numbering", False))
            self.editor.line_num_count_by = max(1, int(self._page_setup.get("line_num_count_by") or 1))
            self.editor.document().setDocumentMargin(32.0 if self.editor.line_numbering else 4.0)
            self._page_border_accent = bool(str(self._page_setup.get("page_border_color") or "").strip())
            self._track_changes = bool(model.get("track_changes", False))
            self._read_only_protection = bool(model.get("read_only_protection", False))
            self._mirror_margins = bool(model.get("mirror_margins", False))
            self._auto_hyphenation = bool(model.get("auto_hyphenation", False))
            self._hyphenation_zone_twips = max(0, int(model.get("hyphenation_zone_twips") or 0))
            self._default_tab_stop_twips = max(0, int(model.get("default_tab_stop_twips") or 0))
            self.editor.setReadOnly(self._read_only or self._read_only_protection or self._document_protection_edit == "readOnly")
            if btn_tc := self.ribbon.button("werd.track_changes"):
                btn_tc.blockSignals(True)
                btn_tc.setChecked(self._track_changes)
                btn_tc.blockSignals(False)
            pc = str(model.get("page_color") or "").strip()
            self._page_tint = pc if pc.startswith("#") else "#FFFFFF"
            self._apply_paper_style()
            self.paper_frame.watermark_text = str(model.get("watermark") or "")
            self.paper_frame.update()
            model_to_qtextdocument(model, self.editor.document())
            self._pages_changed()
            self._refresh_comments_list()
            self._refresh_footnotes_list()
            self._refresh_endnotes_list()
            self._refresh_nav_outline()
            self._refresh_stats()
        finally:
            self._suppress_change_signal = False
        self._sync_toolbar_to_cursor()

    def serialize_lan_snapshot(self) -> dict[str, Any]:
        return self.to_document_model()

    def apply_lan_snapshot(self, payload: dict[str, Any]) -> None:
        # It is the file this window has opened, changed by somebody else: what only the file itself holds
        # (formulas, shapes, styles, macros) is still taken from ``_original`` when saving.
        if payload:
            self.load_document_model(payload)

    def apply_lan_delta(self, payload: dict[str, Any]) -> None:
        if payload.get("type") == "full_sync" and isinstance(payload.get("model"), dict):
            self.load_document_model(payload["model"])

    def on_new_template(self, template_id: str) -> None:
        self._original = None
        self._rtf_losses, self._loss_accepted = [], False
        if template_id == "report":
            model = {
                "header_text": "Báo cáo nội bộ — HMS-EDOC",
                "footer_text": "Tài liệu lưu hành nội bộ",
                "blocks": [
                    {"kind": "paragraph", "style_id": "Title", "align": "center", "runs": [{"text": "BÁO CÁO TIẾN ĐỘ CÔNG VIỆC", "bold": True, "font_size_pt": 22.0, "color": "#185ABD"}]},
                    {"kind": "paragraph", "style_id": "Heading1", "runs": [{"text": "1. Tóm tắt kết quả", "bold": True, "font_size_pt": 15.0, "color": "#185ABD"}]},
                    {"kind": "paragraph", "style_id": "Normal", "runs": [{"text": "Nhập nội dung tổng hợp tại đây..."}]},
                    {"kind": "table", "header_row": True, "rows": [[{"text": "Hạng mục", "bold": True, "shading": "#D9E1F2"}, {"text": "Trạng thái", "bold": True, "shading": "#D9E1F2"}], [{"text": "Công việc 1"}, {"text": "Hoàn thành"}]]},
                ],
            }
            self.load_document_model(model)
        elif template_id == "letter":
            model = {
                "blocks": [
                    {"kind": "paragraph", "align": "center", "runs": [{"text": "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc", "bold": True, "font_size_pt": 12.0}]},
                    {"kind": "paragraph", "style_id": "Heading1", "align": "center", "runs": [{"text": "GIẤY MỜI / CÔNG VĂN", "bold": True, "font_size_pt": 16.0}]},
                    {"kind": "paragraph", "runs": [{"text": "Kính gửi: ..."}]},
                ]
            }
            self.load_document_model(model)
        else:
            self.load_document_model({"blocks": [{"kind": "paragraph", "runs": [{"text": ""}]}]})

    def on_load_file(self, path: Path) -> None:
        loaded = self._load_file(path)
        self._loss_accepted = False
        return loaded

    def _load_file(self, path: Path) -> None:
        ext = path.suffix.lower()
        data = path.read_bytes()
        original = None
        encoding = "utf-8"
        # Files often have the name of another Word format
        if ext in (*WORD_FILES, ".doc", ".rtf"):
            for start, kind in ((b"PK\x03\x04", ".docx"), (b"{\\rtf", ".rtf"), (b"\xd0\xcf\x11\xe0", ".doc")):
                if data.startswith(start) and not (kind == ".docx" and ext in WORD_FILES):
                    ext = kind
        if ext in WORD_FILES:
            model = json.loads(hms_office_core.word_read_docx_bytes_json(data))
            original = data
        elif ext == ".rtf":
            model = json.loads(hms_office_core.word_read_rtf_bytes_json(data))
        elif ext == ".doc":
            model = json.loads(hms_office_core.word_read_legacy_doc_json(str(path)))
        elif ext == ".pdf":
            if not self.import_pdf_to_doc(path):
                raise ValueError(f"cannot read {path.name}")
            self._original = None
            self._rtf_losses, self._loss_accepted = [], False
            return
        else:
            text, encoding = read_text(path)
            if ext in (".html", ".htm"):
                shown = QTextDocument()
                shown.setBaseUrl(QUrl.fromLocalFile(str(path)))
                shown.setHtml(text)
                _adopt_pictures(shown, 0, shown.characterCount())
                shown.setBaseUrl(QUrl())
                model = qtextdocument_to_model(shown)
            else:
                model = {"blocks": [{"kind": "paragraph", "runs": [{"text": line}]} for line in text.split("\n")]}
        self.load_document_model(model)
        self.editor.moveCursor(QTextCursor.MoveOperation.Start)
        self._text_encoding = encoding
        self._original = original
        self._rtf_losses = rtf_file_losses(data) if ext == ".rtf" else []
        if original is not None:
            self._original_model = self.to_document_model()

    def _write_docx(self, model: dict[str, Any], path: Path, *, anew: bool = False) -> None:
        is_template = path.suffix.lower() in (".dotx", ".dotm")
        if self._original is None:
            hms_office_core.word_write_docx_json(json.dumps(model, ensure_ascii=False), str(path), is_template)
            return
        # Only pictures that are new have to go to the core
        before = self._original_model
        media = {name: data for name, data in model["media"].items() if before["media"].get(name) != data}
        changed = {name: f"changed_{name}" for name in media if name in before["media"]}
        for para in all_paragraphs(model["blocks"]) if changed else ():
            for run in para["runs"]:
                run["image_name"] = changed.get(run.get("image_name") or "", run.get("image_name") or "")
        kept = {name: before["media"][name] for name in model["media"] if name in before["media"] and name not in media}
        new = {**model, "media": {**kept, **{changed.get(name, name): data for name, data in media.items()}}}
        hms_office_core.word_write_docx_keeping(
            json.dumps(new, ensure_ascii=False),
            json.dumps({**before, "media": {}}, ensure_ascii=False),
            self._original,
            str(path),
            is_template,
            anew,
        )

    def _may_lose(self, path: Path, what: list[str]) -> bool:
        """Ask once for each document before ``what`` is lost. ``False``: do not write this file."""
        if self._loss_accepted or self._writing_recovery:
            return True
        l = self._lang
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Warning)
        box.setWindowTitle(self._spec.name)
        box.setText(tr(f"Lưu tệp này sẽ làm MẤT một phần nội dung:\n{path}", f"Saving this file will LOSE some of its content:\n{path}", f"이 파일을 저장하면 일부 내용이 손실됩니다:\n{path}", lang=l))
        box.setInformativeText(
            "\n".join(f"• {w}" for w in what)
            + "\n\n"
            + tr("Hãy lưu với tên khác để giữ nguyên tệp cũ.", "Save under another name to keep the old file as it is.", "기존 파일을 그대로 유지하려면 다른 이름으로 저장하세요.", lang=l)
        )
        other = box.addButton(tr("Lưu tên khác...", "Save under another name...", "다른 이름으로 저장...", lang=l), QMessageBox.ButtonRole.AcceptRole)
        write = box.addButton(tr("Vẫn lưu", "Save anyway", "그래도 저장", lang=l), QMessageBox.ButtonRole.DestructiveRole)
        cancel = box.addButton(tr("Hủy", "Cancel", "취소", lang=l), QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(other)
        box.setEscapeButton(cancel)
        box.exec()
        pressed = box.clickedButton()
        self._save_elsewhere = pressed is other
        self._loss_accepted = pressed in (other, write)
        return pressed is write

    def _or_elsewhere(self, saved: bool) -> bool:
        if not self._save_elsewhere:
            return saved
        self._save_elsewhere = False
        saved = self.save_document_as()
        # Without a new name the old file is still in danger
        self._loss_accepted = saved
        return saved

    def save_document(self) -> bool:
        self._save_elsewhere = False
        return self._or_elsewhere(super().save_document())

    def save_document_as(self) -> bool:
        self._save_elsewhere = False
        return self._or_elsewhere(super().save_document_as())

    def write_recovery_copy(self, path: Path) -> None:
        # A copy that lacks something is better than none, and nobody is asked
        self._writing_recovery = True
        try:
            super().write_recovery_copy(path)
        finally:
            self._writing_recovery = False

    def on_save_file(self, path: Path) -> bool | None:
        ext = path.suffix.lower()
        if ext == ".rtf":
            what = self._rtf_losses + [w for w in rtf_losses(self.to_document_model(), self._original) if w not in self._rtf_losses]
            if what and self._is_interactive() and not self._may_lose(path, [LOSSES[w](self._lang) for w in what]):
                return False
            hms_office_core.word_write_rtf_json(json.dumps(self.to_document_model(), ensure_ascii=False), str(path))
        elif ext in (".html", ".htm"):
            write_text_file(path, self.editor.with_pictures(self.editor.toHtml()), "utf-8")
        elif ext == ".pdf":
            self.on_export_pdf(path)
        elif ext in WORD_FILES:
            model = self.to_document_model()
            try:
                self._write_docx(model, path, anew=self._loss_accepted or self._writing_recovery)
            except ValueError as exc:
                if not str(exc).startswith("cannot keep"):
                    raise
                what = tr("Những phần HMS-EDOC không hiển thị được: kiểu, phông chủ đề, hình vẽ, công thức, thiết kế đầu trang...", "Parts that HMS-EDOC cannot show: styles, theme, drawings, formulas, header design...", "HMS-EDOC에서 표시할 수 없는 부분: 스타일, 테마, 도형, 수식, 머리글 디자인 등", lang=self._lang)
                if not self._is_interactive():
                    raise UserFileError(what) from exc
                if not self._may_lose(path, [what]):
                    return False
                self._write_docx(model, path, anew=True)
        else:
            self._text_encoding = write_text(path, self.editor.toPlainText(), self._text_encoding)

    def _pages(self, **changes: Any) -> Pages:
        return Pages(self.to_document_model(), self._original, self._original_model, **changes)

    def on_export_pdf(self, path: Path) -> None:
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
        printer.setOutputFileName(str(path))
        self._pages().print_to(printer)

    def print_pages(self, layout: QPageLayout, settings: dict[str, Any]) -> PrintPages:
        # Direction and margins that the user chose on the print page win over those of the document
        width, height = int(self._page_setup["width_twips"]), int(self._page_setup["height_twips"])
        turn = (layout.orientation() == QPageLayout.Orientation.Landscape) != (width > height)
        margin = {"narrow": 48.0, "wide": 120.0}.get(str(settings.get("margins")), 0.0)
        paper = layout.pageSize().size(QPageSize.Unit.Point)
        same = [abs(a - b / 20) < 6 for a, b in zip(sorted((paper.width(), paper.height())), sorted((width, height)))]
        return DocumentPages(self._pages(turn=turn, margin=margin), None if all(same) else layout)

    def on_zoom_changed(self, pct: int) -> None:
        base_w = 1040 if self._page_setup.get("landscape") else 794
        if self._print_layout:
            self.paper_frame.setFixedWidth(max(420, int(base_w * (pct / 100.0))))
        f = self.editor.font()
        f.setPointSizeF(11.0 * (pct / 100.0))
        self.editor.setFont(f)
        self._sync_rulers()

    def apply_office_theme(self, theme_name: str) -> None:
        super().apply_office_theme(theme_name)
        if hasattr(self, "page_scroll"):
            self.page_scroll.setStyleSheet(f"QScrollArea {{ background: {self._palette.canvas_bg}; border: none; }}")
        if hasattr(self, "find_bar"):
            self.find_bar.setStyleSheet(
                f"QFrame {{ background: {self._palette.ribbon_body_bg}; border-bottom: 1px solid {self._palette.control_border}; }}"
            )
        if hasattr(self, "read_mode_bar"):
            self.read_mode_bar.setStyleSheet(
                f"QFrame {{ background: {self._palette.accent_tint}; border-bottom: 1px solid {self._palette.accent}; }}"
            )
        if hasattr(self, "h_ruler"):
            self.h_ruler.set_palette_colors(self._palette.ribbon_body_bg, self._palette.text_subtle, self._palette.accent)
            self.v_ruler.set_palette_colors(self._palette.ribbon_body_bg, self._palette.text_subtle)
            self._sync_rulers()

    # ── Round 40 Word 16 OOXML Parity: Mid-Doc Section Breaks, XE/INDEX Fields & Attributed Revisions ──

    def insert_section_break_with_orientation(
        self,
        break_type: str = "nextPage",
        *,
        prev_section_landscape: bool = False,
        next_section_landscape: bool = True,
        prev_section_columns: int = 1,
        next_section_columns: int = 1,
        section1_text: str = "",
        section2_text: str = "",
    ) -> dict[str, Any]:
        """Insert a Word 16 mid-document section break (<w:pPr><w:sectPr>) with independent section orientation and columns."""
        bt = str(break_type or "nextPage").strip()
        if bt not in ("nextPage", "continuous", "evenPage", "oddPage"):
            bt = "nextPage"
        p_cols = max(1, min(4, int(prev_section_columns or 1)))
        n_cols = max(1, min(4, int(next_section_columns or 1)))
        p_w, p_h = (15840, 12240) if prev_section_landscape else (12240, 15840)
        n_w, n_h = (15840, 12240) if next_section_landscape else (12240, 15840)

        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if section1_text:
            if self.editor.document().characterCount() > 1:
                cur.insertBlock()
            cur.insertText(str(section1_text))
        bf = cur.blockFormat()
        bf.setProperty(0x100000 + 145, bt)
        bf.setProperty(0x100000 + 146, bool(prev_section_landscape))
        bf.setProperty(0x100000 + 147, p_cols)
        bf.setProperty(0x100000 + 148, p_w)
        bf.setProperty(0x100000 + 149, p_h)
        cur.setBlockFormat(bf)

        # Start Section 2 paragraph with fresh block format (clearing section break flags)
        bf2 = QTextBlockFormat()
        cur.insertBlock(bf2)
        if section2_text:
            cur.insertText(str(section2_text))
        self.editor.setTextCursor(cur)

        self._page_setup["landscape"] = bool(next_section_landscape)
        self._page_setup["width_twips"] = n_w
        self._page_setup["height_twips"] = n_h
        self._page_setup["columns"] = n_cols
        self._page_setup["section_start_type"] = bt
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "break_type": bt,
            "prev_section_landscape": bool(prev_section_landscape),
            "next_section_landscape": bool(next_section_landscape),
            "prev_section_columns": p_cols,
            "next_section_columns": n_cols,
            "prev_size_twips": (p_w, p_h),
            "next_size_twips": (n_w, n_h),
        }

    def insert_index_entry_xe_and_index_field(
        self,
        entry_text: str,
        *,
        display_text: str = "",
        insert_index_table: bool = True,
        index_preview_text: str = "",
    ) -> dict[str, Any]:
        """Insert a Word 16 Index Entry field (XE "Main:Sub") on a run and optionally append an INDEX table field."""
        xe = str(entry_text or "").strip()
        if not xe:
            raise ValueError("entry_text is required for XE index field")
        vis = str(display_text or xe.split(":")[0]).strip()
        cur = self.editor.textCursor()
        cf = QTextCharFormat()
        cf.setFontFamilies(["Calibri"])
        cf.setFontPointSize(11.0)
        cf.setProperty(0x100000 + 143, xe)
        cur.insertText(vis, cf)
        index_inserted = False
        if insert_index_table:
            bf = QTextBlockFormat()
            bf.setProperty(0x100000 + 144, True)
            cur.insertBlock(bf)
            idx_cf = QTextCharFormat()
            idx_cf.setFontFamilies(["Calibri"])
            idx_cf.setFontPointSize(10.5)
            idx_cf.setForeground(QColor("#1E293B"))
            cur.insertText(str(index_preview_text or f"{xe.replace(':', ', ')}, 1"), idx_cf)
            index_inserted = True
        self.editor.setTextCursor(cur)
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "entry_text": xe,
            "display_text": vis,
            "index_table_inserted": index_inserted,
        }

    def insert_attributed_tracked_revision(
        self,
        text: str,
        *,
        kind: str = "ins",
        author: str = "HMS Reviewer",
        date_utc: str = "2026-12-05T22:50:00Z",
    ) -> dict[str, Any]:
        """Insert a Word 16 Track Changes run (<w:ins>/<w:del>) with explicit w:author and w:date attribution."""
        rev_k = "del" if str(kind or "ins").strip().lower() == "del" else "ins"
        auth = str(author or "HMS Reviewer").strip()
        dt_s = str(date_utc or "2026-12-05T22:50:00Z").strip()
        cur = self.editor.textCursor()
        cf = QTextCharFormat()
        cf.setFontFamilies(["Calibri"])
        cf.setFontPointSize(11.0)
        cf.setProperty(0x100000 + 2, rev_k)
        cf.setProperty(0x100000 + 141, auth)
        cf.setProperty(0x100000 + 142, dt_s)
        if rev_k == "ins":
            cf.setForeground(QColor("#185ABD"))
            cf.setFontUnderline(True)
        else:
            cf.setForeground(QColor("#C4314B"))
            cf.setFontStrikeOut(True)
        cur.insertText(str(text), cf)
        self.editor.setTextCursor(cur)
        self._track_changes = True
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "kind": rev_k,
            "author": auth,
            "date_utc": dt_s,
            "text": str(text),
        }

    def audit_word16_sections_revisions_and_index_parity(self) -> dict[str, Any]:
        """Audit mid-document sections, XE/INDEX fields, and attributed Track Changes in the active WordDocumentModel."""
        model = self.to_document_model()
        sec_breaks: list[dict[str, Any]] = []
        xe_entries: list[str] = []
        revisions: list[dict[str, Any]] = []
        index_fields = 0
        for bidx, blk in enumerate(model.get("blocks") or []):
            if blk.get("kind") != "paragraph":
                continue
            sb = str(blk.get("section_break") or "").strip()
            if sb:
                sec_breaks.append({
                    "block_index": bidx,
                    "break_type": sb,
                    "landscape": bool(blk.get("section_landscape", False)),
                    "columns": int(blk.get("section_columns") or 1),
                    "width_twips": int(blk.get("section_width_twips") or 0),
                    "height_twips": int(blk.get("section_height_twips") or 0),
                })
            if blk.get("is_index"):
                index_fields += 1
            for r in blk.get("runs") or []:
                xe = str(r.get("index_entry_xe") or "").strip()
                if xe:
                    xe_entries.append(xe)
                rv = str(r.get("revision") or "").strip()
                if rv in ("ins", "del"):
                    revisions.append({
                        "block_index": bidx,
                        "kind": rv,
                        "author": str(r.get("revision_author") or ""),
                        "date": str(r.get("revision_date") or ""),
                        "text": str(r.get("text") or ""),
                    })
        ps = model.get("page_setup") or {}
        return {
            "section_count": len(sec_breaks) + 1,
            "section_breaks": sec_breaks,
            "final_section_landscape": bool(ps.get("landscape", False)),
            "xe_entries": xe_entries,
            "index_field_count": index_fields,
            "revisions": revisions,
            "parity_ok": bool(sec_breaks and xe_entries and revisions),
        }

    # ── Round 41 Word 16 OOXML Parity: <w:sym>, Tracked <w:moveFrom>/<w:moveTo>, <w:ptab> & <w:noBreakHyphen> ──

    def insert_symbol_glyph_run(
        self,
        font_name: str = "Wingdings",
        char_hex: str = "F0FC",
        *,
        label_prefix: str = "",
    ) -> dict[str, Any]:
        """Insert a Word 16 native symbol glyph run (<w:sym w:font='...' w:char='...'/>)."""
        f_name = str(font_name or "Wingdings").strip() or "Wingdings"
        c_hex = str(char_hex or "F0FC").strip().upper().lstrip("0X")
        if not c_hex:
            c_hex = "F0FC"
        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if self.editor.document().characterCount() > 1:
            cur.insertBlock()
        if label_prefix:
            p_cf = QTextCharFormat()
            p_cf.setFontFamilies(["Calibri"])
            p_cf.setFontPointSize(11.0)
            cur.insertText(str(label_prefix), p_cf)
        s_cf = QTextCharFormat()
        s_cf.setFontFamilies(["Calibri"])
        s_cf.setFontPointSize(12.0)
        s_cf.setForeground(QColor("#0F766E"))
        s_cf.setProperty(0x100000 + 150, f_name)
        s_cf.setProperty(0x100000 + 151, c_hex)
        _sym_glyphs = {"F0FC": "✓", "F0FB": "✗", "F0AB": "★", "F06C": "●", "F076": "❖", "F0E0": "➔"}
        cur.insertText(_sym_glyphs.get(c_hex, "❖"), s_cf)
        self.editor.setTextCursor(cur)
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "symbol_font": f_name,
            "symbol_char": c_hex,
            "label_prefix": str(label_prefix),
        }

    def insert_tracked_move_from_to_pair(
        self,
        moved_text: str,
        *,
        group_name: str = "move_r41_clause",
        author: str = "Nguyen Minh",
        date_utc: str = "2026-12-06T00:15:00Z",
        dest_heading: str = "Executive Appendix:",
    ) -> dict[str, Any]:
        """Insert a paired Word 16 Track Changes move (<w:moveFrom> + <w:moveTo> + range start/end markers)."""
        txt = str(moved_text or "").strip()
        if not txt:
            raise ValueError("moved_text is required for tracked move pair")
        grp = str(group_name or "move_r41_clause").strip()
        auth = str(author or "Nguyen Minh").strip()
        dt_s = str(date_utc or "2026-12-06T00:15:00Z").strip()

        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if self.editor.document().characterCount() > 1:
            cur.insertBlock()

        cf_from = QTextCharFormat()
        cf_from.setFontFamilies(["Calibri"])
        cf_from.setFontPointSize(11.0)
        cf_from.setForeground(QColor("#0F766E"))
        cf_from.setFontStrikeOut(True)
        cf_from.setProperty(0x100000 + 2, "moveFrom")
        cf_from.setProperty(0x100000 + 141, auth)
        cf_from.setProperty(0x100000 + 142, dt_s)
        cf_from.setProperty(0x100000 + 152, grp)
        cur.insertText(txt, cf_from)

        cur.insertBlock(QTextBlockFormat())
        if dest_heading:
            cf_hdr = QTextCharFormat()
            cf_hdr.setFontFamilies(["Calibri"])
            cf_hdr.setFontPointSize(11.0)
            cf_hdr.setFontWeight(QFont.Weight.Bold)
            cur.insertText(f"{str(dest_heading).strip()} ", cf_hdr)

        cf_to = QTextCharFormat()
        cf_to.setFontFamilies(["Calibri"])
        cf_to.setFontPointSize(11.0)
        cf_to.setForeground(QColor("#0F766E"))
        cf_to.setFontUnderline(True)
        cf_to.setProperty(0x100000 + 2, "moveTo")
        cf_to.setProperty(0x100000 + 141, auth)
        cf_to.setProperty(0x100000 + 142, dt_s)
        cf_to.setProperty(0x100000 + 152, grp)
        cur.insertText(txt, cf_to)

        self.editor.setTextCursor(cur)
        self._track_changes = True
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "moved_text": txt,
            "group_name": grp,
            "author": auth,
            "date_utc": dt_s,
            "dest_heading": str(dest_heading),
        }

    def insert_positional_alignment_tab_line(
        self,
        left_text: str,
        right_text: str,
        *,
        alignment: str = "right",
        relative_to: str = "margin",
        leader: str = "dot",
        use_nonbreaking_hyphen: bool = True,
    ) -> dict[str, Any]:
        """Insert a Word 16 positional alignment tab line (<w:ptab>) with optional <w:noBreakHyphen/> run."""
        al = str(alignment or "right").strip().lower()
        if al not in ("left", "center", "right"):
            al = "right"
        rel = str(relative_to or "margin").strip().lower()
        if rel not in ("margin", "indent"):
            rel = "margin"
        ldr = str(leader or "dot").strip().lower()
        if ldr not in ("none", "dot", "hyphen", "underscore", "middleDot"):
            ldr = "dot"

        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if self.editor.document().characterCount() > 1:
            cur.insertBlock(QTextBlockFormat())

        l_str = str(left_text or "")
        nb_used = False
        if use_nonbreaking_hyphen and "-" in l_str:
            prefix, suffix = l_str.split("-", 1)
            cf_pre = QTextCharFormat()
            cf_pre.setFontFamilies(["Calibri"])
            cf_pre.setFontPointSize(11.0)
            cur.insertText(prefix, cf_pre)

            cf_nb = QTextCharFormat()
            cf_nb.setFontFamilies(["Calibri"])
            cf_nb.setFontPointSize(11.0)
            cf_nb.setProperty(0x100000 + 156, True)
            cur.insertText(suffix if suffix else "\u2011", cf_nb)
            nb_used = True
        else:
            cf_l = QTextCharFormat()
            cf_l.setFontFamilies(["Calibri"])
            cf_l.setFontPointSize(11.0)
            cur.insertText(l_str, cf_l)

        cf_ptab = QTextCharFormat()
        cf_ptab.setFontFamilies(["Calibri"])
        cf_ptab.setFontPointSize(11.0)
        cf_ptab.setProperty(0x100000 + 153, al)
        cf_ptab.setProperty(0x100000 + 154, rel)
        cf_ptab.setProperty(0x100000 + 155, ldr)
        r_str = str(right_text or "")
        cur.insertText(r_str if r_str else "\t", cf_ptab)

        self.editor.setTextCursor(cur)
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "left_text": l_str,
            "right_text": r_str,
            "alignment": al,
            "relative_to": rel,
            "leader": ldr,
            "no_break_hyphen_used": nb_used,
        }

    def audit_word16_symbols_moves_and_ptabs_parity(self) -> dict[str, Any]:
        """Audit <w:sym>, tracked <w:moveFrom>/<w:moveTo> pairs, <w:ptab>, and <w:noBreakHyphen> runs in the active model."""
        model = self.to_document_model()
        symbols: list[dict[str, Any]] = []
        move_from: list[dict[str, Any]] = []
        move_to: list[dict[str, Any]] = []
        ptabs: list[dict[str, Any]] = []
        no_break_hyphens = 0
        for bidx, blk in enumerate(model.get("blocks") or []):
            if blk.get("kind") != "paragraph":
                continue
            for r in blk.get("runs") or []:
                sc = str(r.get("symbol_char") or "").strip()
                if sc:
                    symbols.append({
                        "block_index": bidx,
                        "font": str(r.get("symbol_font") or ""),
                        "char": sc,
                    })
                rv = str(r.get("revision") or "").strip()
                if rv == "moveFrom":
                    move_from.append({
                        "block_index": bidx,
                        "group": str(r.get("move_group_name") or ""),
                        "author": str(r.get("revision_author") or ""),
                        "text": str(r.get("text") or ""),
                    })
                elif rv == "moveTo":
                    move_to.append({
                        "block_index": bidx,
                        "group": str(r.get("move_group_name") or ""),
                        "author": str(r.get("revision_author") or ""),
                        "text": str(r.get("text") or ""),
                    })
                pa = str(r.get("ptab_alignment") or "").strip()
                if pa:
                    ptabs.append({
                        "block_index": bidx,
                        "alignment": pa,
                        "relative_to": str(r.get("ptab_relative_to") or "margin"),
                        "leader": str(r.get("ptab_leader") or "none"),
                        "text": str(r.get("text") or ""),
                    })
                if bool(r.get("no_break_hyphen", False)) or "\u2011" in str(r.get("text") or ""):
                    no_break_hyphens += 1
        from_groups = {m["group"] for m in move_from if m["group"]}
        to_groups = {m["group"] for m in move_to if m["group"]}
        paired_groups = sorted(from_groups & to_groups)
        return {
            "symbol_count": len(symbols),
            "symbols": symbols,
            "move_from_count": len(move_from),
            "move_to_count": len(move_to),
            "paired_move_groups": paired_groups,
            "ptab_count": len(ptabs),
            "ptabs": ptabs,
            "no_break_hyphen_count": no_break_hyphens,
            "parity_ok": bool(symbols and paired_groups and ptabs and no_break_hyphens > 0),
        }

    # ── Round 42 Word 16 OOXML Parity: Legacy Form Fields (<w:ffData>), Column/Clear Breaks, Soft Hyphen & <w:rPrChange> ──

    def insert_word16_legacy_form_field(
        self,
        field_type: str = "text",
        *,
        name: str = "ApplicantName",
        label_prefix: str = "",
        default_value: str = "",
        checked: bool = False,
        options: list[str] | None = None,
        selected_index: int = 0,
    ) -> dict[str, Any]:
        """Insert a native Word 16 legacy form field (<w:fldChar><w:ffData>) of kind text, checkbox, or dropdown."""
        kind = str(field_type or "text").strip().lower()
        if kind not in ("text", "checkbox", "dropdown"):
            kind = "text"
        clean_name = re.sub(r"[^A-Za-z0-9_]", "_", str(name or "FormField1").strip()) or "FormField1"
        opts = [str(o).strip() for o in (options or []) if str(o).strip()]
        if kind == "dropdown" and not opts:
            opts = ["Engineering", "Finance", "Operations"]
        sel_idx = max(0, min(max(0, len(opts) - 1), int(selected_index or 0))) if opts else 0

        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if not cur.atBlockStart():
            cur.insertBlock()
        if label_prefix:
            cf_lbl = QTextCharFormat()
            cf_lbl.setFontFamilies(["Calibri"])
            cf_lbl.setFontPointSize(11.0)
            cur.insertText(str(label_prefix), cf_lbl)

        cf_ff = QTextCharFormat()
        cf_ff.setFontFamilies(["Calibri"])
        cf_ff.setFontPointSize(11.0)
        cf_ff.setBackground(QColor("#EFF6FF"))
        cf_ff.setForeground(QColor("#1E3A8A"))
        cf_ff.setProperty(0x100000 + 157, kind)
        cf_ff.setProperty(0x100000 + 158, clean_name)
        if kind == "text":
            val_str = str(default_value or "Sample Value")
            cf_ff.setProperty(0x100000 + 159, val_str)
            cur.insertText(val_str, cf_ff)
            stored_default = val_str
        elif kind == "checkbox":
            is_chk = bool(checked)
            cf_ff.setProperty(0x100000 + 160, is_chk)
            cur.insertText("☑" if is_chk else "☐", cf_ff)
            stored_default = "1" if is_chk else "0"
        else:
            cf_ff.setProperty(0x100000 + 159, str(sel_idx))
            cf_ff.setProperty(0x100000 + 161, json.dumps(opts, ensure_ascii=False))
            cur.insertText(opts[sel_idx], cf_ff)
            stored_default = str(sel_idx)

        self.editor.setTextCursor(cur)
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "field_type": kind,
            "name": clean_name,
            "default_value": stored_default,
            "checked": bool(checked) if kind == "checkbox" else False,
            "options": opts if kind == "dropdown" else [],
        }

    def insert_column_break_and_soft_hyphen_run(
        self,
        *,
        word_prefix: str = "Inter",
        word_suffix: str = "nationalization standard.",
        break_type: str = "column",
        after_break_text: str = "Second column starts here.",
    ) -> dict[str, Any]:
        """Insert a run with native Word 16 <w:softHyphen/> followed by a <w:br w:type='column'|'textWrapping' w:clear='all'/> break."""
        btype = str(break_type or "column").strip()
        if btype not in ("column", "textWrapping_all"):
            btype = "column"
        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if not cur.atBlockStart():
            cur.insertBlock()

        cf_base = QTextCharFormat()
        cf_base.setFontFamilies(["Calibri"])
        cf_base.setFontPointSize(11.0)
        if word_prefix:
            cur.insertText(str(word_prefix), cf_base)

        cf_sh = QTextCharFormat()
        cf_sh.setFontFamilies(["Calibri"])
        cf_sh.setFontPointSize(11.0)
        cf_sh.setProperty(0x100000 + 163, True)
        cur.insertText(str(word_suffix) if word_suffix else "\u00AD", cf_sh)

        cf_br = QTextCharFormat()
        cf_br.setFontFamilies(["Calibri"])
        cf_br.setFontPointSize(11.0)
        cf_br.setProperty(0x100000 + 162, btype)
        cur.insertText("\u200B", cf_br)

        if after_break_text:
            cur.insertText(str(after_break_text), cf_base)

        self.editor.setTextCursor(cur)
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "word_prefix": str(word_prefix),
            "word_suffix": str(word_suffix),
            "soft_hyphen": True,
            "break_type": btype,
            "after_break_text": str(after_break_text),
        }

    def insert_tracked_formatting_change_run(
        self,
        text: str = "Formatted Clause",
        *,
        bold: bool = True,
        italic: bool = True,
        color: str = "#185ABD",
        author: str = "HMS Reviewer",
        date_iso: str = "2026-12-06T01:20:00Z",
    ) -> dict[str, Any]:
        """Insert a run carrying native Word 16 tracked formatting revision metadata (<w:rPrChange>)."""
        auth = str(author or "HMS Reviewer").strip()
        dt = str(date_iso or "2026-12-06T01:20:00Z").strip()
        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if not cur.atBlockStart():
            cur.insertBlock()

        cf = QTextCharFormat()
        cf.setFontFamilies(["Calibri"])
        cf.setFontPointSize(11.0)
        cf.setFontWeight(QFont.Weight.Bold if bold else QFont.Weight.Normal)
        cf.setFontItalic(bool(italic))
        if color and QColor(color).isValid():
            cf.setForeground(QColor(color))
        cf.setProperty(0x100000 + 164, auth)
        cf.setProperty(0x100000 + 165, dt)
        cur.insertText(str(text or "Formatted Clause"), cf)

        self.editor.setTextCursor(cur)
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "text": str(text or "Formatted Clause"),
            "bold": bool(bold),
            "italic": bool(italic),
            "author": auth,
            "date": dt,
        }

    def audit_word16_form_fields_breaks_and_fmt_revisions(self) -> dict[str, Any]:
        """Audit legacy <w:ffData> form fields, <w:softHyphen/>, <w:br w:type='column'|'textWrapping'>, and <w:rPrChange> runs."""
        model = self.to_document_model()
        form_fields: list[dict[str, Any]] = []
        breaks: list[dict[str, Any]] = []
        soft_hyphens = 0
        fmt_revisions: list[dict[str, Any]] = []
        for bidx, blk in enumerate(model.get("blocks") or []):
            if blk.get("kind") != "paragraph":
                continue
            for r in blk.get("runs") or []:
                fft = str(r.get("form_field_type") or "").strip().lower()
                if fft:
                    form_fields.append({
                        "block_index": bidx,
                        "type": fft,
                        "name": str(r.get("form_field_name") or ""),
                        "default": str(r.get("form_field_default") or ""),
                        "checked": bool(r.get("form_field_checked", False)),
                        "options": list(r.get("form_field_options") or []),
                    })
                bt = str(r.get("break_type") or "").strip()
                if bt:
                    breaks.append({"block_index": bidx, "break_type": bt})
                if bool(r.get("soft_hyphen", False)) or "\u00AD" in str(r.get("text") or ""):
                    soft_hyphens += 1
                ra = str(r.get("rpr_change_author") or "").strip()
                if ra:
                    fmt_revisions.append({
                        "block_index": bidx,
                        "author": ra,
                        "date": str(r.get("rpr_change_date") or ""),
                        "text": str(r.get("text") or ""),
                    })
        return {
            "form_field_count": len(form_fields),
            "form_fields": form_fields,
            "break_count": len(breaks),
            "breaks": breaks,
            "soft_hyphen_count": soft_hyphens,
            "fmt_revision_count": len(fmt_revisions),
            "fmt_revisions": fmt_revisions,
            "parity_ok": bool(form_fields and breaks and soft_hyphens > 0 and fmt_revisions),
        }

    # ── Round 43 Word 16 OOXML Parity: ComboBox SDT (<w:comboBox>), XML Data Binding (<w:dataBinding>), Property Revisions (<w:pPrChange>/<w:tblPrChange>/<w:tcPrChange>/<w:sectPrChange>) ──

    def insert_word16_combobox_content_control(
        self,
        *,
        alias: str = "Department Selector",
        tag: str = "dept_combo",
        items: list[str] | None = None,
        selected_value: str = "",
    ) -> dict[str, Any]:
        """Insert a Word 16 editable ComboBox Content Control (<w:sdt><w:sdtPr><w:comboBox>)."""
        clean_items = [str(v).strip() for v in (items or ["Engineering", "Finance", "Operations", "Legal"]) if str(v).strip()]
        if not clean_items:
            clean_items = ["Option A", "Option B"]
        chosen = str(selected_value or clean_items[0]).strip()
        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if not cur.atBlockStart():
            cur.insertBlock()
        bf = QTextBlockFormat()
        bf.setProperty(0x100000 + 49, "combobox")
        bf.setProperty(0x100000 + 50, str(alias or "ComboBox").strip())
        bf.setProperty(0x100000 + 51, str(tag or "combo_tag").strip())
        bf.setProperty(0x100000 + 52, json.dumps(clean_items, ensure_ascii=False))
        bf.setBackground(QColor("#F0F9FF"))
        cur.setBlockFormat(bf)
        cf = QTextCharFormat()
        cf.setFontFamilies(["Calibri"])
        cf.setFontPointSize(11.0)
        cf.setForeground(QColor("#0F172A"))
        cur.insertText(chosen, cf)
        self.editor.setTextCursor(cur)
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "sdt_kind": "combobox",
            "alias": str(alias or "ComboBox").strip(),
            "tag": str(tag or "combo_tag").strip(),
            "items": clean_items,
            "selected_value": chosen,
        }

    def bind_custom_xml_part_and_content_control(
        self,
        *,
        xml_payload: str = '<hmsOrder xmlns="urn:hms:r43"><client>HMS Enterprise</client><tier>Platinum</tier></hmsOrder>',
        schema_uri: str = "urn:hms:r43",
        xpath: str = "/ns0:hmsOrder[1]/ns0:client[1]",
        prefix_mappings: str = "xmlns:ns0='urn:hms:r43'",
        alias: str = "Bound Client Field",
        tag: str = "client_binding",
        display_text: str = "HMS Enterprise",
        store_item_id: str = "",
    ) -> dict[str, Any]:
        """Register a Word 16 Custom XML Part and insert a <w:sdt> Content Control bound via <w:dataBinding>."""
        part = self.add_custom_xml_part(xml_payload, schema_uri=schema_uri, item_id=store_item_id)
        sid = str(part.get("item_id") or "").strip()
        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if not cur.atBlockStart():
            cur.insertBlock()
        bf = QTextBlockFormat()
        bf.setProperty(0x100000 + 49, "text")
        bf.setProperty(0x100000 + 50, str(alias or "Bound Field").strip())
        bf.setProperty(0x100000 + 51, str(tag or "xml_bound").strip())
        bf.setProperty(0x100000 + 166, str(xpath or "").strip())
        bf.setProperty(0x100000 + 167, str(prefix_mappings or "").strip())
        bf.setProperty(0x100000 + 168, sid)
        bf.setBackground(QColor("#EFF6FF"))
        cur.setBlockFormat(bf)
        cf = QTextCharFormat()
        cf.setFontFamilies(["Calibri"])
        cf.setFontPointSize(11.0)
        cf.setFontWeight(QFont.Weight.Bold)
        cf.setForeground(QColor("#185ABD"))
        cur.insertText(str(display_text or "Bound Value"), cf)
        self.editor.setTextCursor(cur)
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "store_item_id": sid,
            "schema_uri": str(schema_uri or "").strip(),
            "xpath": str(xpath or "").strip(),
            "prefix_mappings": str(prefix_mappings or "").strip(),
            "alias": str(alias or "Bound Field").strip(),
            "display_text": str(display_text or "Bound Value"),
            "custom_xml_part_count": len(getattr(self, "_custom_xml_parts", [])),
        }

    def insert_tracked_property_revisions_demo(
        self,
        *,
        author: str = "HMS Auditor",
        date_iso: str = "2026-12-06T02:30:00Z",
        paragraph_text: str = "Paragraph with tracked Word 16 pPrChange formatting revision.",
    ) -> dict[str, Any]:
        """Insert tracked property revisions across paragraph (<w:pPrChange>), table (<w:tblPrChange>), cell (<w:tcPrChange>) & section (<w:sectPrChange>)."""
        auth = str(author or "HMS Auditor").strip()
        dt = str(date_iso or "2026-12-06T02:30:00Z").strip()
        self._track_changes = True
        self._page_setup["sect_pr_change_author"] = auth
        self._page_setup["sect_pr_change_date"] = dt

        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if not cur.atBlockStart():
            cur.insertBlock()
        bf = QTextBlockFormat()
        bf.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        bf.setProperty(0x100000 + 169, auth)
        bf.setProperty(0x100000 + 170, dt)
        cur.setBlockFormat(bf)
        cf = QTextCharFormat()
        cf.setFontFamilies(["Calibri"])
        cf.setFontPointSize(11.0)
        cur.insertText(str(paragraph_text), cf)

        cur.insertBlock()
        tfmt = QTextTableFormat()
        tfmt.setBorder(1.0)
        tfmt.setCellPadding(5.0)
        tfmt.setHeaderRowCount(1)
        tfmt.setProperty(0x100000 + 171, auth)
        tfmt.setProperty(0x100000 + 172, dt)
        tbl = cur.insertTable(2, 2, tfmt)
        cell_vals = [
            ("Revision Target", "Tracked Author"),
            ("Table & Cell Props", auth),
        ]
        for r_i in range(2):
            for c_i in range(2):
                cell = tbl.cellAt(r_i, c_i)
                c_fmt = QTextTableCellFormat(cell.format().toTableCellFormat())
                if r_i == 0:
                    c_fmt.setBackground(QColor("#E2E8F0"))
                if r_i == 1 and c_i == 0:
                    c_fmt.setBackground(QColor("#FEF3C7"))
                    c_fmt.setProperty(0x100000 + 173, auth)
                    c_fmt.setProperty(0x100000 + 174, dt)
                cell.setFormat(c_fmt)
                ccur = cell.firstCursorPosition()
                ccur.insertText(cell_vals[r_i][c_i])
        cur.movePosition(QTextCursor.MoveOperation.End)
        self.editor.setTextCursor(cur)
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "author": auth,
            "date": dt,
            "has_ppr_change": True,
            "has_tbl_pr_change": True,
            "has_tc_pr_change": True,
            "has_sect_pr_change": True,
        }

    def audit_word16_prop_revisions_combobox_and_xml_bindings(self) -> dict[str, Any]:
        """Audit <w:comboBox> SDTs, <w:dataBinding> XML bindings, and <w:pPrChange>/<w:tblPrChange>/<w:tcPrChange>/<w:sectPrChange>."""
        model = self.to_document_model()
        comboboxes: list[dict[str, Any]] = []
        xml_bindings: list[dict[str, Any]] = []
        ppr_changes: list[dict[str, Any]] = []
        tbl_pr_changes: list[dict[str, Any]] = []
        tc_pr_changes: list[dict[str, Any]] = []
        for bidx, blk in enumerate(model.get("blocks") or []):
            kind = str(blk.get("kind") or "")
            if kind == "paragraph":
                if str(blk.get("sdt_kind") or "").strip().lower() == "combobox":
                    comboboxes.append({
                        "block_index": bidx,
                        "alias": str(blk.get("sdt_alias") or ""),
                        "tag": str(blk.get("sdt_tag") or ""),
                        "items": list(blk.get("sdt_items") or []),
                    })
                bx = str(blk.get("sdt_binding_xpath") or "").strip()
                if bx:
                    xml_bindings.append({
                        "block_index": bidx,
                        "xpath": bx,
                        "prefix_mappings": str(blk.get("sdt_binding_prefix") or ""),
                        "store_item_id": str(blk.get("sdt_binding_store_id") or ""),
                    })
                pa = str(blk.get("ppr_change_author") or "").strip()
                if pa:
                    ppr_changes.append({
                        "block_index": bidx,
                        "author": pa,
                        "date": str(blk.get("ppr_change_date") or ""),
                    })
            elif kind == "table":
                ta = str(blk.get("tbl_pr_change_author") or "").strip()
                if ta:
                    tbl_pr_changes.append({
                        "block_index": bidx,
                        "author": ta,
                        "date": str(blk.get("tbl_pr_change_date") or ""),
                    })
                for r_i, row in enumerate(blk.get("rows") or []):
                    for c_i, cell in enumerate(row):
                        ca = str(cell.get("tc_pr_change_author") or "").strip()
                        if ca:
                            tc_pr_changes.append({
                                "block_index": bidx,
                                "row": r_i,
                                "col": c_i,
                                "author": ca,
                                "date": str(cell.get("tc_pr_change_date") or ""),
                            })
        ps = model.get("page_setup") or {}
        sect_auth = str(ps.get("sect_pr_change_author") or "").strip()
        sect_dt = str(ps.get("sect_pr_change_date") or "").strip()
        return {
            "combobox_count": len(comboboxes),
            "comboboxes": comboboxes,
            "xml_binding_count": len(xml_bindings),
            "xml_bindings": xml_bindings,
            "custom_xml_part_count": len(model.get("custom_xml_parts") or []),
            "ppr_change_count": len(ppr_changes),
            "tbl_pr_change_count": len(tbl_pr_changes),
            "tc_pr_change_count": len(tc_pr_changes),
            "sect_pr_change_author": sect_auth,
            "sect_pr_change_date": sect_dt,
            "parity_ok": bool(comboboxes and xml_bindings and ppr_changes and tbl_pr_changes and tc_pr_changes and sect_auth),
        }

    # ── Round 44 Word 16 OOXML Parity: Locked Placeholder SDT, Tracked Row/Grid Revisions & Glossary Document ──

    def register_glossary_building_block_entry(
        self,
        *,
        name: str = "ExecSummaryPlcHdr",
        text: str = "Type executive summary here...",
        category: str = "General",
        gallery: str = "placeholder",
        guid: str = "",
    ) -> dict[str, Any]:
        """Register a native Word 16 Glossary Document Building Block entry (word/glossary/document.xml <w:docPart>)."""
        if not hasattr(self, "_glossary_entries"):
            self._glossary_entries: list[dict[str, Any]] = []
        clean_name = str(name or "BuildingBlock1").strip() or "BuildingBlock1"
        clean_gal = str(gallery or "placeholder").strip()
        if clean_gal not in ("placeholder", "autoTxt", "custom1", "headers", "footers", "coverPg", "tbls", "txtBox", "watermarks"):
            clean_gal = "placeholder"
        clean_guid = str(guid or "").strip() or f"{{2581FC18-8698-4632-9000-F1633415{len(self._glossary_entries) + 1:04X}}}"
        entry = {
            "name": clean_name,
            "category": str(category or "General").strip() or "General",
            "gallery": clean_gal,
            "text": str(text or ""),
            "guid": clean_guid,
        }
        self._glossary_entries = [e for e in self._glossary_entries if str(e.get("name") or "").strip() != clean_name]
        self._glossary_entries.append(entry)
        self.set_dirty(True)
        return dict(entry)

    def insert_locked_placeholder_content_control(
        self,
        *,
        alias: str = "Executive Summary Box",
        tag: str = "exec_summary_locked",
        placeholder_text: str = "Type executive summary here...",
        placeholder_doc_part: str = "ExecSummaryPlcHdr",
        lock_mode: str = "sdtContentLocked",
        color_hex: str = "#185ABD",
        appearance: str = "tags",
    ) -> dict[str, Any]:
        """Insert a Word 16 locked RichText SDT (<w:lock>, <w:placeholder><w:docPart>, <w:showingPlcHdr/>, <w15:color>, <w15:appearance>)."""
        lm = str(lock_mode or "sdtContentLocked").strip()
        if lm not in ("sdtLocked", "contentLocked", "sdtContentLocked", "unlocked"):
            lm = "sdtContentLocked"
        app_mode = str(appearance or "tags").strip()
        if app_mode not in ("boundingBox", "tags", "hidden"):
            app_mode = "tags"
        col = "#" + str(color_hex or "#185ABD").strip().lstrip("#").upper()
        if len(col) != 7:
            col = "#185ABD"
        dp_name = str(placeholder_doc_part or "ExecSummaryPlcHdr").strip() or "ExecSummaryPlcHdr"
        plc_txt = str(placeholder_text or "Type executive summary here...")

        self.register_glossary_building_block_entry(
            name=dp_name,
            text=plc_txt,
            category="General",
            gallery="placeholder",
        )

        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if not cur.atBlockStart():
            cur.insertBlock()
        bf = QTextBlockFormat()
        bf.setProperty(0x100000 + 49, "richtext")
        bf.setProperty(0x100000 + 50, str(alias or "Content Control").strip())
        bf.setProperty(0x100000 + 51, str(tag or "locked_sdt").strip())
        bf.setProperty(0x100000 + 175, lm)
        bf.setProperty(0x100000 + 176, dp_name)
        bf.setProperty(0x100000 + 177, True)
        bf.setProperty(0x100000 + 178, col)
        bf.setProperty(0x100000 + 179, app_mode)
        bf.setBackground(QColor("#EFF6FF"))
        cur.setBlockFormat(bf)

        cf = QTextCharFormat()
        cf.setFontFamilies(["Calibri"])
        cf.setFontPointSize(11.0)
        cf.setFontItalic(True)
        cf.setForeground(QColor("#64748B"))
        cur.insertText(plc_txt, cf)
        self.editor.setTextCursor(cur)
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "sdt_kind": "richtext",
            "alias": str(alias or "Content Control").strip(),
            "tag": str(tag or "locked_sdt").strip(),
            "sdt_lock": lm,
            "sdt_placeholder_doc_part": dp_name,
            "sdt_showing_placeholder": True,
            "sdt_color": col,
            "sdt_appearance": app_mode,
            "placeholder_text": plc_txt,
        }

    def insert_tracked_row_and_grid_revisions_table(
        self,
        *,
        author: str = "HMS Table Auditor",
        date_iso: str = "2026-12-06T07:00:00Z",
        col_widths_twips: list[int] | None = None,
        prev_grid_widths_twips: list[int] | None = None,
    ) -> dict[str, Any]:
        """Insert a Word 16 table with tracked grid revision (<w:tblGridChange>) and row revisions (<w:trPr><w:ins/>/<w:trPrChange/>)."""
        auth = str(author or "HMS Table Auditor").strip()
        dt = str(date_iso or "2026-12-06T07:00:00Z").strip()
        cur_w = [max(720, int(v)) for v in (col_widths_twips or [3600, 4680])]
        prev_w = [max(720, int(v)) for v in (prev_grid_widths_twips or [4140, 4140])]
        row_revs = [
            {"row_index": 0, "kind": "trPrChange", "author": auth, "date": dt},
            {"row_index": 2, "kind": "ins", "author": auth, "date": dt},
        ]

        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if not cur.atBlockStart():
            cur.insertBlock()
        tfmt = QTextTableFormat()
        tfmt.setBorder(1.0)
        tfmt.setCellPadding(5.0)
        tfmt.setHeaderRowCount(1)
        tfmt.setProperty(0x100000 + 15, ",".join(str(v) for v in cur_w))
        tfmt.setProperty(0x100000 + 171, auth)
        tfmt.setProperty(0x100000 + 172, dt)
        tfmt.setProperty(0x100000 + 180, json.dumps(row_revs, ensure_ascii=False))
        tfmt.setProperty(0x100000 + 181, json.dumps(prev_w))
        tbl = cur.insertTable(3, len(cur_w), tfmt)
        rows_txt = [
            ("Metric", "Value"),
            ("Latency", "12ms"),
            ("Throughput", "98k/s"),
        ]
        for r_i, r_vals in enumerate(rows_txt):
            for c_i in range(len(cur_w)):
                cell = tbl.cellAt(r_i, c_i)
                c_fmt = QTextTableCellFormat(cell.format().toTableCellFormat())
                if r_i == 0:
                    c_fmt.setBackground(QColor("#E2E8F0"))
                elif r_i == 2:
                    c_fmt.setBackground(QColor("#DCFCE7"))
                cell.setFormat(c_fmt)
                ccur = cell.firstCursorPosition()
                ccur.insertText(r_vals[c_i] if c_i < len(r_vals) else "")
        cur.movePosition(QTextCursor.MoveOperation.End)
        self.editor.setTextCursor(cur)
        self._track_changes = True
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "author": auth,
            "date": dt,
            "col_widths_twips": cur_w,
            "prev_grid_widths_twips": prev_w,
            "row_revisions": row_revs,
        }

    def audit_word16_sdt_locks_row_revisions_and_glossary(self) -> dict[str, Any]:
        """Audit locked placeholder SDTs, tracked table row/grid revisions, and word/glossary entries in the active model."""
        model = self.to_document_model()
        locked_sdts: list[dict[str, Any]] = []
        row_rev_tables: list[dict[str, Any]] = []
        grid_change_tables = 0
        for bidx, blk in enumerate(model.get("blocks") or []):
            k = str(blk.get("kind") or "")
            if k == "paragraph":
                sl = str(blk.get("sdt_lock") or "").strip()
                sp = str(blk.get("sdt_placeholder_doc_part") or "").strip()
                if sl or sp or bool(blk.get("sdt_showing_placeholder", False)):
                    locked_sdts.append({
                        "block_index": bidx,
                        "sdt_kind": str(blk.get("sdt_kind") or ""),
                        "sdt_lock": sl,
                        "sdt_placeholder_doc_part": sp,
                        "sdt_showing_placeholder": bool(blk.get("sdt_showing_placeholder", False)),
                        "sdt_color": str(blk.get("sdt_color") or ""),
                        "sdt_appearance": str(blk.get("sdt_appearance") or ""),
                    })
            elif k == "table":
                rr = list(blk.get("row_revisions") or [])
                tgc = list(blk.get("tbl_grid_change_widths_twips") or [])
                if tgc:
                    grid_change_tables += 1
                if rr or tgc:
                    row_rev_tables.append({
                        "block_index": bidx,
                        "row_revisions": rr,
                        "tbl_grid_change_widths_twips": tgc,
                    })
        glossary = list(model.get("glossary_entries") or [])
        return {
            "locked_sdt_count": len(locked_sdts),
            "locked_sdts": locked_sdts,
            "row_revision_table_count": len(row_rev_tables),
            "row_revision_tables": row_rev_tables,
            "grid_change_table_count": grid_change_tables,
            "glossary_entry_count": len(glossary),
            "glossary_entries": glossary,
            "parity_ok": bool(locked_sdts and row_rev_tables and grid_change_tables > 0 and glossary),
        }

    # ── Round 45 Word 16 OOXML Parity Methods ──

    def insert_repeating_section_content_control(
        self,
        *,
        alias: str = "Project Milestones",
        tag: str = "milestones_rep",
        section_title: str = "Milestone Item",
        items: list[str] | None = None,
        disallow_insert_delete: bool = True,
        accent_color: str = "#185ABD",
    ) -> dict[str, Any]:
        """Insert a Word 16 Repeating Section Content Control (<w15:repeatingSection> + nested <w15:repeatingSectionItem>)."""
        rep_items = [str(v).strip() for v in (items or ["Phase 1: Design Sign-off", "Phase 2: Beta Validation", "Phase 3: Release"]) if str(v).strip()]
        if not rep_items:
            rep_items = ["Milestone Item 1"]
        col_hex = str(accent_color or "#185ABD").strip()
        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if not cur.atBlockStart():
            cur.insertBlock()
        bf = QTextBlockFormat()
        bf.setProperty(0x100000 + 49, "repeating_section")
        bf.setProperty(0x100000 + 50, str(alias or "Repeating Section").strip())
        bf.setProperty(0x100000 + 51, str(tag or "repeating_section").strip())
        bf.setProperty(0x100000 + 178, col_hex)
        bf.setProperty(0x100000 + 183, str(section_title or "Section Item").strip())
        if disallow_insert_delete:
            bf.setProperty(0x100000 + 184, True)
        bf.setProperty(0x100000 + 185, json.dumps(rep_items, ensure_ascii=False))
        bf.setBackground(QColor("#F0F9FF"))
        cur.setBlockFormat(bf)
        cf = QTextCharFormat()
        cf.setFontFamilies(["Calibri"])
        cf.setFontPointSize(11.0)
        cf.setForeground(QColor("#0F172A"))
        cur.insertText(rep_items[0], cf)
        self.editor.setTextCursor(cur)
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "sdt_kind": "repeating_section",
            "alias": str(alias).strip(),
            "tag": str(tag).strip(),
            "section_title": str(section_title).strip(),
            "disallow_insert_delete": bool(disallow_insert_delete),
            "item_count": len(rep_items),
            "items": rep_items,
            "accent_color": col_hex,
        }

    def insert_collapsible_heading_and_picture_sdt(
        self,
        *,
        heading_text: str = "1. Collapsible Executive Overview",
        body_text: str = "Executive details folded beneath a Heading 1 with <w15:collapsed/>.",
        picture_alias: str = "Architecture Diagram",
        picture_tag: str = "arch_pic_sdt",
        picture_png_bytes: bytes | None = None,
        picture_width_px: int = 120,
        picture_height_px: int = 72,
    ) -> dict[str, Any]:
        """Insert a Word 16 Heading1 collapsed-by-default (<w15:collapsed/>) plus a Picture SDT (<w:picture/>)."""
        from PySide6.QtCore import QUrl
        from PySide6.QtGui import QImage, QPainter, QTextDocument, QTextImageFormat
        import uuid as _uuid

        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if not cur.atBlockStart():
            cur.insertBlock()

        h_bf = QTextBlockFormat()
        h_bf.setProperty(0x100000 + 1, "Heading1")
        h_bf.setHeadingLevel(1)
        h_bf.setProperty(0x100000 + 182, True)
        cur.setBlockFormat(h_bf)
        h_cf = QTextCharFormat()
        h_cf.setFontFamilies(["Calibri"])
        h_cf.setFontPointSize(16.0)
        h_cf.setFontWeight(QFont.Weight.Bold)
        h_cf.setForeground(QColor("#185ABD"))
        cur.insertText(str(heading_text), h_cf)

        cur.insertBlock()
        b_bf = QTextBlockFormat()
        cur.setBlockFormat(b_bf)
        b_cf = QTextCharFormat()
        b_cf.setFontFamilies(["Calibri"])
        b_cf.setFontPointSize(11.0)
        cur.insertText(str(body_text), b_cf)

        # Build crisp inline PNG if caller did not supply custom bytes
        w_px = max(48, int(picture_width_px or 120))
        h_px = max(48, int(picture_height_px or 72))
        qimg = QImage()
        if picture_png_bytes:
            qimg.loadFromData(picture_png_bytes)
        if qimg.isNull():
            qimg = QImage(w_px, h_px, QImage.Format.Format_ARGB32)
            qimg.fill(QColor("#EFF6FF"))
            qp = QPainter(qimg)
            qp.setPen(QColor("#185ABD"))
            qp.drawRect(2, 2, w_px - 5, h_px - 5)
            qp.drawText(6, 6, w_px - 12, h_px - 12, int(Qt.AlignmentFlag.AlignCenter), "HMS Picture SDT")
            qp.end()
        img_fname = f"r45_pic_{_uuid.uuid4().hex[:6]}.png"
        self.editor.document().addResource(
            QTextDocument.ResourceType.ImageResource,
            QUrl(f"media/{img_fname}"),
            qimg,
        )

        cur.insertBlock()
        p_bf = QTextBlockFormat()
        p_bf.setProperty(0x100000 + 49, "picture")
        p_bf.setProperty(0x100000 + 50, str(picture_alias).strip())
        p_bf.setProperty(0x100000 + 51, str(picture_tag).strip())
        p_bf.setBackground(QColor("#F8FAFC"))
        cur.setBlockFormat(p_bf)
        ifmt = QTextImageFormat()
        ifmt.setName(f"media/{img_fname}")
        ifmt.setWidth(float(w_px))
        ifmt.setHeight(float(h_px))
        cur.insertImage(ifmt)

        self.editor.setTextCursor(cur)
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "heading_text": str(heading_text),
            "collapsed": True,
            "picture_sdt_alias": str(picture_alias).strip(),
            "picture_sdt_tag": str(picture_tag).strip(),
            "image_name": img_fname,
            "size_px": [w_px, h_px],
        }

    def insert_citation_bibliography_and_numbering_change_demo(
        self,
        *,
        citation_text: str = "(HMS Engineering, 2026)",
        bibliography_text: str = "HMS Engineering (2026). Office 16 OOXML Interoperability Reference.",
        list_item_text: str = "Renumbered ISO compliance verification step",
        author: str = "HMS Numbering Auditor",
        date_iso: str = "2026-12-06T09:30:00Z",
        original_num: str = "%1:1:0:.",
    ) -> dict[str, Any]:
        """Insert Word 16 Citation SDT (<w:citation/>), Bibliography SDT (<w:bibliography/>), and Tracked Numbering Change (<w:numberingChange>)."""
        from PySide6.QtGui import QTextListFormat

        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        if not cur.atBlockStart():
            cur.insertBlock()

        c_bf = QTextBlockFormat()
        c_bf.setProperty(0x100000 + 49, "citation")
        c_bf.setProperty(0x100000 + 50, "Inline Citation")
        c_bf.setProperty(0x100000 + 51, "hms_citation_sdt")
        c_bf.setBackground(QColor("#F0F9FF"))
        cur.setBlockFormat(c_bf)
        cf = QTextCharFormat()
        cf.setFontFamilies(["Calibri"])
        cf.setFontPointSize(11.0)
        cur.insertText(str(citation_text), cf)

        cur.insertBlock()
        b_bf = QTextBlockFormat()
        b_bf.setProperty(0x100000 + 49, "bibliography")
        b_bf.setProperty(0x100000 + 50, "Bibliography")
        b_bf.setProperty(0x100000 + 51, "hms_bibliography_sdt")
        b_bf.setBackground(QColor("#F8FAFC"))
        cur.setBlockFormat(b_bf)
        cur.insertText(str(bibliography_text), cf)

        cur.insertBlock()
        n_bf = QTextBlockFormat()
        n_bf.setProperty(0x100000 + 21, 0)
        n_bf.setProperty(0x100000 + 186, str(author).strip())
        n_bf.setProperty(0x100000 + 187, str(date_iso).strip())
        n_bf.setProperty(0x100000 + 188, str(original_num).strip())
        cur.setBlockFormat(n_bf)
        lf = QTextListFormat()
        lf.setStyle(QTextListFormat.Style.ListDecimal)
        lf.setIndent(1)
        cur.createList(lf)
        cur.insertText(str(list_item_text), cf)

        self.editor.setTextCursor(cur)
        self._track_changes = True
        self.set_dirty(True)
        self._refresh_stats()
        return {
            "citation_text": str(citation_text),
            "bibliography_text": str(bibliography_text),
            "list_item_text": str(list_item_text),
            "numbering_change_author": str(author).strip(),
            "numbering_change_date": str(date_iso).strip(),
            "numbering_change_original": str(original_num).strip(),
        }

    def audit_word16_repeating_section_collapsed_and_picture_sdt(self) -> dict[str, Any]:
        """Audit Repeating Section SDTs, Collapsed Headings, Picture/Citation/Bibliography SDTs, and Numbering Changes."""
        model = self.to_document_model()
        repeating_sections: list[dict[str, Any]] = []
        collapsed_headings: list[dict[str, Any]] = []
        picture_sdts: list[dict[str, Any]] = []
        citation_sdts: list[dict[str, Any]] = []
        bibliography_sdts: list[dict[str, Any]] = []
        numbering_changes: list[dict[str, Any]] = []

        for bidx, blk in enumerate(model.get("blocks") or []):
            if str(blk.get("kind") or "") != "paragraph":
                continue
            sk = str(blk.get("sdt_kind") or "").strip().lower()
            if sk == "repeating_section":
                repeating_sections.append({
                    "block_index": bidx,
                    "alias": str(blk.get("sdt_alias") or ""),
                    "section_title": str(blk.get("sdt_repeating_section_title") or ""),
                    "disallow_insert_delete": bool(blk.get("sdt_repeating_disallow_insert_delete", False)),
                    "items": list(blk.get("sdt_repeating_items") or []),
                })
            elif sk == "picture":
                picture_sdts.append({
                    "block_index": bidx,
                    "alias": str(blk.get("sdt_alias") or ""),
                    "images": [str(r.get("image_name") or "") for r in (blk.get("runs") or []) if r.get("image_name")],
                })
            elif sk == "citation":
                citation_sdts.append({"block_index": bidx, "alias": str(blk.get("sdt_alias") or "")})
            elif sk == "bibliography":
                bibliography_sdts.append({"block_index": bidx, "alias": str(blk.get("sdt_alias") or "")})
            if bool(blk.get("collapsed", False)):
                txt = "".join(str(r.get("text") or "") for r in (blk.get("runs") or []))
                collapsed_headings.append({
                    "block_index": bidx,
                    "style_id": str(blk.get("style_id") or ""),
                    "text": txt,
                })
            nca = str(blk.get("numbering_change_author") or "").strip()
            if nca:
                numbering_changes.append({
                    "block_index": bidx,
                    "author": nca,
                    "date": str(blk.get("numbering_change_date") or ""),
                    "original": str(blk.get("numbering_change_original") or ""),
                })
        return {
            "repeating_section_count": len(repeating_sections),
            "repeating_sections": repeating_sections,
            "collapsed_heading_count": len(collapsed_headings),
            "collapsed_headings": collapsed_headings,
            "picture_sdt_count": len(picture_sdts),
            "picture_sdts": picture_sdts,
            "citation_sdt_count": len(citation_sdts),
            "bibliography_sdt_count": len(bibliography_sdts),
            "numbering_change_count": len(numbering_changes),
            "numbering_changes": numbering_changes,
            "parity_ok": bool(
                repeating_sections
                and collapsed_headings
                and picture_sdts
                and citation_sdts
                and bibliography_sdts
                and numbering_changes
            ),
        }
