"""HMS-EPDF — Ribbon-based PDF Reader, Annotator, Organizer, Protector & Converter."""

from __future__ import annotations

import datetime as _dt
from pathlib import Path
from typing import Any, Callable

from PySide6.QtCore import QPointF, QRect, QRectF, QSize, Qt, QTimer, Signal
from PySide6.QtGui import (
    QPageLayout,
    QColor,
    QIcon,
    QImage,
    QKeySequence,
    QMouseEvent,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
    QShortcut,
    QTransform,
    QWheelEvent,
)
from PySide6.QtPrintSupport import QPrinter
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QProgressDialog,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QSplitter,
    QTabWidget,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from hms_office.branding import record_suite_recent_file
from hms_office.common.base_window import OfficeAppMainWindow
from hms_office.common.i18n import get_suite_language, tr
from hms_office.common.printing import PrintJob, PrintOptions, PrintPages, without_margins
from hms_office.common.ribbon import RibbonCommandDef, RibbonGroupDef, RibbonTabDef
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.common.safe_files import explain_file_error
from hms_office.common.theme import ui_font
from hms_office.epdf.pdf_engine import PdfCommandError, PdfDocumentEngine
from hms_office.epdf.signing_key import load_identity


class _PdfPageCanvas(QWidget):
    """Interactive HiDPI PDF page renderer supporting search highlights, rect markup & freehand ink."""

    # The number says on which of the shown pages: 0, or 1 for the right one when two are shown
    rect_drawn = Signal(tuple, int)   # (x0_pt, y0_pt, x1_pt, y1_pt)
    point_clicked = Signal(tuple, int)  # (x_pt, y_pt)
    ink_drawn = Signal(list, int)     # list[list[(x_pt, y_pt)]]
    zoom_step = Signal(int)      # +1 or -1

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._image: QImage = QImage()
        self._image2: QImage = QImage()
        self._facing_gap: int = 16
        self._zoom: float = 1.25
        self._tool_mode: str = "select"
        self._search_rects: list[tuple[float, float, float, float]] = []
        self._active_hit_idx: int = -1
        self._drag_start: QPointF | None = None
        self._drag_cur: QPointF | None = None
        self._ink_points: list[QPointF] = []
        self._page_margin: int = 18
        self.setMouseTracking(True)

    def set_page_image(
        self,
        qimg: QImage,
        zoom: float,
        *,
        search_rects: list[tuple[float, float, float, float]] | None = None,
        active_hit_idx: int = -1,
        qimg2: QImage | None = None,
    ) -> None:
        self._image = qimg
        self._image2 = qimg2 if qimg2 is not None and not qimg2.isNull() else QImage()
        self._zoom = max(0.25, float(zoom))
        self._search_rects = list(search_rects or [])
        self._active_hit_idx = active_hit_idx
        total_w = qimg.width() + (self._facing_gap + self._image2.width() if not self._image2.isNull() else 0)
        total_h = max(qimg.height(), self._image2.height() if not self._image2.isNull() else 0)
        w = max(240, total_w + self._page_margin * 2)
        h = max(320, total_h + self._page_margin * 2)
        self.setFixedSize(w, h)
        self.update()

    def set_tool_mode(self, mode: str) -> None:
        self._tool_mode = mode
        if mode in ("highlight", "underline", "strikeout", "rect", "freetext", "redact", "sign", "ink"):
            self.setCursor(Qt.CursorShape.CrossCursor)
        elif mode == "note":
            self.setCursor(Qt.CursorShape.PointingHandCursor)
        else:
            self.setCursor(Qt.CursorShape.ArrowCursor)

    def _page_rects(self) -> list[QRect]:
        """Where the shown pages are drawn."""
        images = [self._image] if self._image2.isNull() else [self._image, self._image2]
        x = (self.width() - sum(i.width() for i in images) - self._facing_gap * (len(images) - 1)) // 2
        rects = []
        for image in images:
            rects.append(QRect(x, self._page_margin, image.width(), image.height()))
            x += image.width() + self._facing_gap
        return rects

    def _side_at(self, pos: QPointF) -> int:
        rects = self._page_rects()
        return int(len(rects) == 2 and pos.x() > rects[1].left() - self._facing_gap / 2)

    def _to_pdf_pt(self, pos: QPointF, side: int = 0) -> tuple[float, float]:
        page = self._page_rects()[side]
        x = min(max(0.0, pos.x() - page.left()), page.width()) / self._zoom
        y = min(max(0.0, pos.y() - page.top()), page.height()) / self._zoom
        return (x, y)

    def scroll_target(self) -> QPointF | None:
        """The middle of the active search hit."""
        if not 0 <= self._active_hit_idx < len(self._search_rects):
            return None
        x0, y0, x1, y1 = self._search_rects[self._active_hit_idx]
        page = self._page_rects()[0]
        return QPointF(page.left() + (x0 + x1) / 2 * self._zoom, page.top() + (y0 + y1) / 2 * self._zoom)

    def wheelEvent(self, event: QWheelEvent) -> None:
        if event.modifiers() & Qt.KeyboardModifier.ControlModifier:
            delta = event.angleDelta().y()
            if delta != 0:
                self.zoom_step.emit(1 if delta > 0 else -1)
                event.accept()
                return
        super().wheelEvent(event)

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if event.button() != Qt.MouseButton.LeftButton or self._image.isNull():
            super().mousePressEvent(event)
            return
        pos = event.position()
        if self._tool_mode == "note":
            side = self._side_at(pos)
            self.point_clicked.emit(self._to_pdf_pt(pos, side), side)
            return
        if self._tool_mode == "ink":
            self._ink_points = [pos]
            self.update()
            return
        if self._tool_mode in ("highlight", "underline", "strikeout", "rect", "freetext", "redact", "sign"):
            self._drag_start = pos
            self._drag_cur = pos
            self.update()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        if self._tool_mode == "ink" and self._ink_points:
            self._ink_points.append(event.position())
            self.update()
            return
        if self._drag_start is not None:
            self._drag_cur = event.position()
            self.update()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if event.button() != Qt.MouseButton.LeftButton:
            super().mouseReleaseEvent(event)
            return
        if self._tool_mode == "ink" and len(self._ink_points) >= 2:
            side = self._side_at(self._ink_points[0])
            pts = [self._to_pdf_pt(p, side) for p in self._ink_points]
            self._ink_points = []
            self.update()
            self.ink_drawn.emit([pts], side)
            return
        if self._drag_start is not None and self._drag_cur is not None:
            side = self._side_at(self._drag_start)
            p1 = self._to_pdf_pt(self._drag_start, side)
            p2 = self._to_pdf_pt(self._drag_cur, side)
            self._drag_start = None
            self._drag_cur = None
            self.update()
            x0, x1 = min(p1[0], p2[0]), max(p1[0], p2[0])
            y0, y1 = min(p1[1], p2[1]), max(p1[1], p2[1])
            if (x1 - x0) >= 4.0 and (y1 - y0) >= 4.0:
                self.rect_drawn.emit((x0, y0, x1, y1), side)
            elif self._tool_mode in ("sign", "freetext"):
                self.rect_drawn.emit((x0, y0, x0 + 165.0, y0 + 56.0), side)
            return
        super().mouseReleaseEvent(event)

    def paintEvent(self, _event: Any) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
        if self._image.isNull():
            p.end()
            return
        rects = self._page_rects()
        ox, oy = rects[0].left(), rects[0].top()
        for page_rect, image in zip(rects, (self._image, self._image2)):
            # Subtle drop shadow
            p.fillRect(page_rect.translated(3, 4), QColor(15, 23, 42, 48))
            p.drawImage(page_rect.topLeft(), image)
            p.setPen(QPen(QColor("#94A3B8"), 1.0))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRect(page_rect)

        # Search hit overlays
        for idx, (x0, y0, x1, y1) in enumerate(self._search_rects):
            rx = ox + x0 * self._zoom
            ry = oy + y0 * self._zoom
            rw = max(4.0, (x1 - x0) * self._zoom)
            rh = max(4.0, (y1 - y0) * self._zoom)
            r = QRectF(rx, ry, rw, rh)
            if idx == self._active_hit_idx:
                p.fillRect(r, QColor(249, 115, 22, 110))
                p.setPen(QPen(QColor("#EA580C"), 1.8))
                p.drawRect(r)
            else:
                p.fillRect(r, QColor(250, 204, 21, 105))

        # Active drag selection rectangle
        if self._drag_start is not None and self._drag_cur is not None:
            dr = QRectF(self._drag_start, self._drag_cur).normalized()
            col = QColor("#111827") if self._tool_mode == "redact" else QColor("#B91C1C")
            p.fillRect(dr, QColor(col.red(), col.green(), col.blue(), 45))
            p.setPen(QPen(col, 1.6, Qt.PenStyle.DashLine))
            p.drawRect(dr)

        # Live freehand ink preview
        if len(self._ink_points) >= 2:
            path = QPainterPath(self._ink_points[0])
            for pt in self._ink_points[1:]:
                path.lineTo(pt)
            p.setPen(QPen(QColor("#185ABD"), 2.4, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
            p.drawPath(path)
        p.end()


def parse_page_list(spec: str, page_count: int) -> list[int]:
    """``1,3-5`` as page indices; anything else is refused instead of being left out."""
    pages: list[int] = []
    for part in spec.replace(";", ",").replace("–", "-").split(","):
        first, dash, last = (x.strip() for x in part.partition("-"))
        last = last if dash else first
        if not (first.isdecimal() and last.isdecimal() and 1 <= min(int(first), int(last)) and max(int(first), int(last)) <= page_count):
            raise PdfCommandError(
                tr(
                    f"Không hiểu số trang '{part.strip()}'. Tài liệu có {page_count} trang; ví dụ đúng: 1,3-5",
                    f"The pages '{part.strip()}' are not understood. The document has {page_count} pages; example: 1,3-5",
                    f"페이지 '{part.strip()}'을(를) 이해할 수 없습니다. 문서는 {page_count}쪽입니다. 예: 1,3-5",
                )
            )
        step = 1 if int(last) >= int(first) else -1
        pages += [p - 1 for p in range(int(first), int(last) + step, step)]
    return pages


class PdfPages(PrintPages):
    """The pages of a PDF file, turned when they lie the other way than the paper.

    With ``upright`` the paper is turned instead, for each page.
    """

    def __init__(self, engine: PdfDocumentEngine, layout: QPageLayout, *, real_size: bool = False, upright: bool = False) -> None:
        super().__init__(without_margins(layout), engine.page_count)
        self._engine = engine
        self._real_size = real_size
        self._upright = upright

    def layout(self, index: int) -> QPageLayout:
        page = self._engine.doc[index].rect
        if not self._upright or page.width == page.height:
            return self._layout
        turned = QPageLayout(self._layout)
        turned.setOrientation(QPageLayout.Orientation.Landscape if page.width > page.height else QPageLayout.Orientation.Portrait)
        return turned

    def paint(self, painter: QPainter, index: int, sheet: QRectF) -> None:
        page = self._engine.doc[index].rect
        dots = sheet.width() / self.layout(index).fullRect(QPageLayout.Unit.Point).width()  # to the point
        area = sheet
        if not self._real_size and isinstance(painter.device(), QPrinter):
            # As large as the paper that the printer can reach
            edge = painter.device().pageLayout().minimumMargins()
            area = sheet.adjusted(edge.left() * dots, edge.top() * dots, -edge.right() * dots, -edge.bottom() * dots)
        # 288 dots to the inch are enough for paper; a large drawing would not fit in memory with more
        most = 4.0 if not isinstance(painter.device(), QImage) else max(0.1, min(4.0, dots * 1.5 * max(1.0, sheet.width() / max(1.0, page.width * dots))))
        picture = self._engine.render_page_qimage(index, min(most, (60e6 / max(1.0, page.width * page.height)) ** 0.5))
        width, height = page.width, page.height
        if width != height and (width > height) != (area.width() > area.height()):
            picture = picture.transformed(QTransform().rotate(90))
            width, height = height, width
        scale = dots if self._real_size else min(area.width() / max(1.0, width), area.height() / max(1.0, height))
        target = QRectF(0, 0, width * scale, height * scale)
        target.moveCenter(area.center())
        painter.drawImage(target, picture)


def print_pdf(printer: QPrinter, engine: PdfDocumentEngine) -> None:
    """Print each page as large as the paper allows, turned when the page lies the other way."""
    pages = f"{printer.fromPage()}-{printer.toPage() or ''}" if printer.fromPage() else ""
    PrintJob(PdfPages(engine, printer.pageLayout()), PrintOptions(pages=pages)).send(printer)


class EPdfMainWindow(OfficeAppMainWindow):
    """HMS-EPDF main window with 5-tab Foxit/Office Ribbon and interactive PyMuPDF canvas."""

    def __init__(self, runtime_paths: SuiteRuntimePaths | None = None) -> None:
        self._paths_pre = runtime_paths
        lang = get_suite_language(runtime_paths)
        tabs, qat = self.build_ribbon_defs(lang)
        super().__init__("epdf", tabs, qat_commands=qat, runtime_paths=runtime_paths, support_lan=False)
        self.engine = PdfDocumentEngine()
        self.current_page: int = 0
        self.zoom: float = 1.0
        self.dark_reading: bool = False
        self.facing_view: bool = False
        self.tool_mode: str = "select"
        self._search_hits: list[dict[str, Any]] = []
        self._search_hit_index: int = -1
        self._thumbs_drawn: set[int] = set()
        self.engine.on_modified = lambda: self.set_dirty(True)

        self.ribbon.command_triggered.connect(self._on_ribbon_cmd)
        self._build_workspace()
        self.backstage.print_page.set_choices(margins=False, scaling=True)
        self._bind_shortcuts()
        self.new_document()

    def build_ribbon_defs(self, lang: str) -> tuple[tuple[RibbonTabDef, ...], tuple[RibbonCommandDef, ...]]:
        qat = (
            RibbonCommandDef("epdf.open", tr("Mở", "Open", "열기", lang=lang), "open"),
            RibbonCommandDef("epdf.save", tr("Lưu", "Save", "저장", lang=lang), "save"),
            RibbonCommandDef("epdf.find", tr("Tìm", "Find", "찾기", lang=lang), "find"),
            RibbonCommandDef("epdf.print", tr("In", "Print", "인쇄", lang=lang), "print"),
        )
        tabs = (
            RibbonTabDef(
                "home",
                tr("Trang chủ", "Home", "홈", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Tệp PDF", "PDF File", "PDF 파일", lang=lang),
                        (
                            RibbonCommandDef("epdf.open", tr("Mở", "Open", "열기", lang=lang), "open", large=True),
                            RibbonCommandDef("epdf.new", tr("Tạo mới", "New", "새로 만들기", lang=lang), "new_doc"),
                            RibbonCommandDef("epdf.save", tr("Lưu", "Save", "저장", lang=lang), "save"),
                            RibbonCommandDef("epdf.save_as", tr("Lưu thành", "Save As", "다른 이름", lang=lang), "save_as"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Công cụ", "Tools", "도구", lang=lang),
                        (
                            RibbonCommandDef("epdf.tool_select", tr("Con trỏ", "Select", "선택", lang=lang), "select_text", large=True),
                            RibbonCommandDef("epdf.find", tr("Tìm", "Find", "찾기", lang=lang), "find", large=True),
                            RibbonCommandDef("epdf.print", tr("In", "Print", "인쇄", lang=lang), "print", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Thu phóng", "Zoom", "확대/축소", lang=lang),
                        (
                            RibbonCommandDef("epdf.fit_width", tr("Vừa rộng", "Fit Width", "너비 맞춤", lang=lang), "fit_width", large=True),
                            RibbonCommandDef("epdf.fit_page", tr("Vừa trang", "Fit Page", "페이지 맞춤", lang=lang), "fit_page", large=True),
                            RibbonCommandDef("epdf.zoom_in", tr("Phóng to", "Zoom In", "확대", lang=lang), "zoom_in"),
                            RibbonCommandDef("epdf.zoom_out", tr("Thu nhỏ", "Zoom Out", "축소", lang=lang), "zoom_out"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Điều hướng", "Navigate", "탐색", lang=lang),
                        (
                            RibbonCommandDef("epdf.prev_page", tr("Trang trước", "Prev Page", "이전 페이지", lang=lang), "page_prev", large=True),
                            RibbonCommandDef("epdf.next_page", tr("Trang sau", "Next Page", "다음 페이지", lang=lang), "page_next", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Chế độ đọc", "Reading", "읽기", lang=lang),
                        (
                            RibbonCommandDef("epdf.facing_view", tr("Xem 2 trang", "Facing", "두 페이지", lang=lang), "facing_pages"),
                            RibbonCommandDef("epdf.dark_read", tr("Đọc đêm", "Dark Read", "야간 읽기", lang=lang), "night_mode"),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "comment",
                tr("Chú thích", "Comment", "주석", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Đánh dấu văn bản", "Text Markup", "텍스트 표시", lang=lang),
                        (
                            RibbonCommandDef("epdf.tool_highlight", tr("Tô sáng", "Highlight", "강조", lang=lang), "highlight", large=True),
                            RibbonCommandDef("epdf.tool_underline", tr("Gạch chân", "Underline", "밑줄", lang=lang), "underline"),
                            RibbonCommandDef("epdf.tool_strike", tr("Gạch ngang", "Strikeout", "취소선", lang=lang), "strikethrough"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Ghi chú & Vẽ", "Notes & Draw", "메모 및 그리기", lang=lang),
                        (
                            RibbonCommandDef("epdf.tool_note", tr("Ghi chú dán", "Sticky Note", "스티커 메모", lang=lang), "sticky_note", large=True),
                            RibbonCommandDef("epdf.tool_freetext", tr("Hộp chữ", "Text Box", "텍스트 상자", lang=lang), "insert_textbox", large=True),
                            RibbonCommandDef("epdf.tool_rect", tr("Khung hình", "Rectangle", "사각형", lang=lang), "shape_rect"),
                            RibbonCommandDef("epdf.tool_ink", tr("Vẽ mực", "Ink Pen", "잉크 펜", lang=lang), "ink_draw"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Ký duyệt", "Sign", "서명", lang=lang),
                        (
                            RibbonCommandDef("epdf.tool_sign", tr("Ký / Đóng dấu", "Sign / Stamp", "서명 / 도장", lang=lang), "pdf_sign", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Quản lý chú thích", "Manage", "관리", lang=lang),
                        (
                            RibbonCommandDef("epdf.del_annot", tr("Xoá chú thích", "Delete Note", "주석 삭제", lang=lang), "delete_comment", large=True),
                            RibbonCommandDef("epdf.export_comments", tr("Xuất ghi chú", "Summary", "주석 요약", lang=lang), "comments_export"),
                            RibbonCommandDef("epdf.compare_pdf", tr("So sánh PDF", "Compare", "PDF 비교", lang=lang), "compare"),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "organize",
                tr("Quản lý trang", "Organize", "페이지 관리", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Xoay & Thứ tự", "Rotate & Order", "회전 및 순서", lang=lang),
                        (
                            RibbonCommandDef("epdf.rot_ccw", tr("Xoay trái", "Rotate Left", "왼쪽 회전", lang=lang), "rotate_left", large=True),
                            RibbonCommandDef("epdf.rot_cw", tr("Xoay phải", "Rotate Right", "오른쪽 회전", lang=lang), "rotate_right", large=True),
                            RibbonCommandDef("epdf.page_up", tr("Đưa lên", "Move Up", "위로 이동", lang=lang), "page_up"),
                            RibbonCommandDef("epdf.page_down", tr("Đưa xuống", "Move Down", "아래로 이동", lang=lang), "page_down"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Chèn & Xoá", "Insert & Remove", "삽입 및 삭제", lang=lang),
                        (
                            RibbonCommandDef("epdf.add_blank", tr("Trang trắng", "Blank Page", "빈 페이지", lang=lang), "new_page", large=True),
                            RibbonCommandDef("epdf.add_img_page", tr("Chèn ảnh", "Image Page", "이미지 페이지", lang=lang), "image_page", large=True),
                            RibbonCommandDef("epdf.del_page", tr("Xoá trang", "Delete Page", "페이지 삭제", lang=lang), "delete_page", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Gộp & Tách", "Merge & Split", "병합 및 분할", lang=lang),
                        (
                            RibbonCommandDef("epdf.merge", tr("Gộp PDF", "Merge PDF", "PDF 병합", lang=lang), "pdf_merge", large=True),
                            RibbonCommandDef("epdf.extract", tr("Trích trang", "Extract", "페이지 추출", lang=lang), "pdf_extract", large=True),
                            RibbonCommandDef("epdf.split", tr("Tách PDF", "Split PDF", "PDF 분할", lang=lang), "pdf_split", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Dấu trang", "Bookmarks", "책갈피", lang=lang),
                        (
                            RibbonCommandDef("epdf.add_bookmark", tr("Đánh dấu mục", "Add Bookmark", "책갈피 추가", lang=lang), "bookmark"),
                            RibbonCommandDef("epdf.auto_bookmarks", tr("Tự tạo mục lục", "Auto Outline", "자동 책갈피", lang=lang), "bookmark_auto"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Khổ & Số trang", "Crop & Number", "자르기 및 번호", lang=lang),
                        (
                            RibbonCommandDef("epdf.crop_page", tr("Cắt lề trang", "Crop Page", "페이지 자르기", lang=lang), "crop"),
                            RibbonCommandDef("epdf.bates", tr("Đánh số Bates", "Bates No.", "베이츠 번호", lang=lang), "bates"),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "protect",
                tr("Bảo vệ", "Protect", "보안", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Mã hoá", "Encrypt", "암호화", lang=lang),
                        (
                            RibbonCommandDef("epdf.encrypt", tr("Đặt mật khẩu", "Encrypt AES", "암호 설정", lang=lang), "pdf_lock", large=True),
                            RibbonCommandDef("epdf.decrypt", tr("Gỡ mật khẩu", "Unlock PDF", "암호 해제", lang=lang), "pdf_unlock", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Che mật", "Redact", "교정", lang=lang),
                        (
                            RibbonCommandDef("epdf.tool_redact", tr("Che mật", "Redact Area", "영역 교정", lang=lang), "pdf_redact", large=True),
                            RibbonCommandDef("epdf.search_redact", tr("Tìm / Che mật", "Search Redact", "검색 교정", lang=lang), "search_redact"),
                            RibbonCommandDef("epdf.sanitize", tr("Làm sạch PDF", "Sanitize", "문서 정리", lang=lang), "sanitize"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Dấu trên trang", "Page Marks", "페이지 표시", lang=lang),
                        (
                            RibbonCommandDef("epdf.watermark", tr("Dấu nền", "Watermark", "워터마크", lang=lang), "watermark", large=True),
                            RibbonCommandDef("epdf.header_footer", tr("Đầu/Chân trang", "Header/Footer", "머리글/바닥글", lang=lang), "header_footer", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Biểu mẫu & Ký số", "Forms & X.509", "양식 및 서명", lang=lang),
                        (
                            RibbonCommandDef("epdf.form_fields", tr("Biểu mẫu", "Form Fields", "양식 필드", lang=lang), "form_fields", large=True),
                            RibbonCommandDef("epdf.crypto_sign", tr("Ký số X.509", "X.509 Seal", "X.509 서명", lang=lang), "certificate", large=True),
                            RibbonCommandDef("epdf.sign_pfx", tr("Ký bằng tệp .pfx", "Sign with .pfx", ".pfx로 서명", lang=lang), "pdf_sign", large=True, tooltip=tr("Ký bằng chứng thư của bạn (.pfx, .p12)", "Sign with your own certificate (.pfx, .p12)", "본인 인증서(.pfx, .p12)로 서명", lang=lang)),
                            RibbonCommandDef("epdf.verify_sig", tr("Kiểm tra ký", "Verify Seal", "서명 검증", lang=lang), "verify", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Tài liệu", "Document", "문서", lang=lang),
                        (
                            RibbonCommandDef("epdf.meta", tr("Thuộc tính", "Properties", "문서 속성", lang=lang), "properties"),
                            RibbonCommandDef("epdf.compress", tr("Nén tối ưu", "Optimize", "파일 압축", lang=lang), "compress"),
                            RibbonCommandDef("epdf.flatten", tr("Phẳng hoá", "Flatten", "병합 고정", lang=lang), "flatten"),
                            RibbonCommandDef("epdf.preflight", tr("Kiểm lỗi in", "Preflight", "인쇄 검사", lang=lang), "preflight"),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "convert",
                tr("Chuyển đổi", "Convert", "변환", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Xuất định dạng", "Export To", "내보내기", lang=lang),
                        (
                            RibbonCommandDef("epdf.to_docx", tr("Sang Word", "To Word", "Word로 변환", lang=lang), "file_word", large=True),
                            RibbonCommandDef("epdf.to_png", tr("Sang Ảnh PNG", "To PNG Images", "PNG 이미지", lang=lang), "file_image", large=True),
                            RibbonCommandDef("epdf.to_txt", tr("Sang Văn bản", "To Plain Text", "텍스트 추출", lang=lang), "file_text", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Trích ra", "Extract", "추출", lang=lang),
                        (
                            RibbonCommandDef("epdf.extract_images", tr("Trích ảnh", "Extract Images", "이미지 추출", lang=lang), "extract_images"),
                            RibbonCommandDef("epdf.extract_tables", tr("Trích bảng CSV", "Extract Tables", "표 CSV 추출", lang=lang), "extract_table"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Tạo PDF", "Create PDF", "PDF 만들기", lang=lang),
                        (
                            RibbonCommandDef("epdf.from_images", tr("Ảnh sang PDF", "Images to PDF", "이미지 → PDF", lang=lang), "images_to_pdf", large=True),
                            RibbonCommandDef("epdf.ocr_page", tr("OCR Quét", "OCR Scan", "OCR 스캔", lang=lang), "ocr", large=True),
                            RibbonCommandDef("epdf.ocr_all", tr("OCR cả tài liệu", "OCR All Pages", "전체 OCR", lang=lang), "ocr", large=True),
                            RibbonCommandDef("epdf.nup", tr("Ghép N-Up", "N-Up Sheet", "모아찍기", lang=lang), "nup", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Nội dung kèm", "Contents", "포함 내용", lang=lang),
                        (
                            RibbonCommandDef("epdf.attachments", tr("Đính kèm", "Attach", "첨부 파일", lang=lang), "attach_file"),
                            RibbonCommandDef("epdf.layers", tr("Lớp OCG", "Layers", "레이어", lang=lang), "layers"),
                        ),
                    ),
                ),
            ),
        )
        return tabs, qat

    def _build_workspace(self) -> None:
        l = self._lang
        splitter = QSplitter(Qt.Orientation.Horizontal, self.content_host)
        self._splitter = splitter

        # Left navigation pane (Thumbnails / Bookmarks / Comments)
        self.nav_tabs = QTabWidget(splitter)
        self.nav_tabs.setMinimumWidth(205)
        self.nav_tabs.setMaximumWidth(280)

        self.thumb_list = QListWidget(self.nav_tabs)
        self.thumb_list.setIconSize(QSize(118, 162))
        self.thumb_list.setSpacing(6)
        self.thumb_list.currentRowChanged.connect(self._on_thumb_selected)
        self._thumb_timer = QTimer(self)
        self._thumb_timer.setSingleShot(True)
        self._thumb_timer.setInterval(30)
        self._thumb_timer.timeout.connect(self._draw_visible_thumbnails)
        self.thumb_list.verticalScrollBar().valueChanged.connect(lambda _v: self._thumb_timer.start())
        self.thumb_list.verticalScrollBar().rangeChanged.connect(lambda _a, _b: self._thumb_timer.start())
        self.nav_tabs.addTab(self.thumb_list, tr("Trang", "Pages", "페이지", lang=l))

        bm_wrap = QWidget(self.nav_tabs)
        bm_lay = QVBoxLayout(bm_wrap)
        bm_lay.setContentsMargins(6, 6, 6, 6)
        bm_lay.setSpacing(6)
        bm_bar = QHBoxLayout()
        self._btn_bm_add = QPushButton(tr("+ Mục lục", "+ Bookmark", "+ 책갈피", lang=l))
        self._btn_bm_add.clicked.connect(self._prompt_add_bookmark)
        self._btn_bm_del = QPushButton(tr("Xoá", "Remove", "삭제", lang=l))
        self._btn_bm_del.clicked.connect(self._remove_selected_bookmark)
        bm_bar.addWidget(self._btn_bm_add)
        bm_bar.addWidget(self._btn_bm_del)
        bm_lay.addLayout(bm_bar)
        self.bookmark_tree = QTreeWidget(bm_wrap)
        self.bookmark_tree.setHeaderHidden(True)
        self.bookmark_tree.itemClicked.connect(self._on_bookmark_clicked)
        bm_lay.addWidget(self.bookmark_tree, 1)
        self.nav_tabs.addTab(self.bookmark_tree.parentWidget(), tr("Mục lục", "Outline", "책갈피", lang=l))

        cm_wrap = QWidget(self.nav_tabs)
        cm_lay = QVBoxLayout(cm_wrap)
        cm_lay.setContentsMargins(6, 6, 6, 6)
        cm_lay.setSpacing(6)
        self._btn_cm_del = QPushButton(tr("Xoá chú thích đã chọn", "Delete Selected Comment", "선택 주석 삭제", lang=l))
        self._btn_cm_del.clicked.connect(self._delete_selected_annotation)
        cm_lay.addWidget(self._btn_cm_del)
        self.comments_list = QListWidget(cm_wrap)
        self.comments_list.setWordWrap(True)
        self.comments_list.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.comments_list.itemClicked.connect(self._on_comment_clicked)
        cm_lay.addWidget(self.comments_list, 1)
        self.nav_tabs.addTab(cm_wrap, tr("Chú thích", "Comments", "주석", lang=l))

        # Center viewport (Find Bar + Scrollable Interactive PDF Canvas)
        center = QWidget(splitter)
        c_lay = QVBoxLayout(center)
        c_lay.setContentsMargins(0, 0, 0, 0)
        c_lay.setSpacing(0)

        self.search_bar = QFrame(center)
        self.search_bar.setObjectName("PdfSearchBar")
        sb_lay = QHBoxLayout(self.search_bar)
        sb_lay.setContentsMargins(10, 5, 10, 5)
        sb_lay.setSpacing(6)
        self._search_lbl = QLabel(tr("Tìm trong PDF:", "Find in PDF:", "PDF 검색:", lang=l))
        self.search_edit = QLineEdit(self.search_bar)
        self.search_edit.setPlaceholderText(tr("Nhập từ khoá rồi nhấn Enter...", "Type keyword and press Enter...", "검색어 입력 후 Enter...", lang=l))
        self.search_edit.returnPressed.connect(lambda: self.run_search(self.search_edit.text()))
        self._btn_find_prev = QPushButton("▲")
        self._btn_find_prev.setFixedSize(30, 26)
        self._btn_find_prev.setStyleSheet("QPushButton { padding: 0px; font-weight: 700; }")
        self._btn_find_prev.clicked.connect(self.prev_search_hit)
        self._btn_find_next = QPushButton("▼")
        self._btn_find_next.setFixedSize(30, 26)
        self._btn_find_next.setStyleSheet("QPushButton { padding: 0px; font-weight: 700; }")
        self._btn_find_next.clicked.connect(self.next_search_hit)
        self.search_count_lbl = QLabel("0 / 0")
        self.search_count_lbl.setMinimumWidth(52)
        self._btn_find_close = QPushButton("✕")
        self._btn_find_close.setFixedSize(28, 26)
        self._btn_find_close.setStyleSheet("QPushButton { padding: 0px; font-weight: 700; }")
        self._btn_find_close.clicked.connect(self._hide_search_bar)
        sb_lay.addWidget(self._search_lbl)
        sb_lay.addWidget(self.search_edit, 1)
        sb_lay.addWidget(self._btn_find_prev)
        sb_lay.addWidget(self._btn_find_next)
        sb_lay.addWidget(self.search_count_lbl)
        sb_lay.addWidget(self._btn_find_close)
        self.search_bar.setVisible(False)
        c_lay.addWidget(self.search_bar)

        self.scroll_area = QScrollArea(center)
        self.scroll_area.setObjectName("PdfViewportScroll")
        self.scroll_area.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.scroll_area.setWidgetResizable(False)
        self.canvas = _PdfPageCanvas(self.scroll_area)
        self.canvas.rect_drawn.connect(lambda rect, side: self._run(self._on_canvas_rect_drawn, rect, side))
        self.canvas.point_clicked.connect(lambda pt, side: self._run(self._on_canvas_point_clicked, pt, side))
        self.canvas.ink_drawn.connect(lambda strokes, side: self._run(self._on_canvas_ink_drawn, strokes, side))
        self.canvas.zoom_step.connect(lambda d: self.set_zoom(self.zoom + (0.15 if d > 0 else -0.15)))
        self.scroll_area.setWidget(self.canvas)
        c_lay.addWidget(self.scroll_area, 1)

        # Bottom quick page/zoom strip inside viewport
        self._footer_bar = QFrame(center)
        self._footer_bar.setObjectName("PdfFooterBar")
        fb = QHBoxLayout(self._footer_bar)
        fb.setContentsMargins(10, 4, 10, 4)
        fb.setSpacing(8)
        self._page_spin = QSpinBox(self._footer_bar)
        self._page_spin.setMinimum(1)
        self._page_spin.setMaximum(1)
        self._page_spin.setFixedWidth(64)
        self._page_spin.valueChanged.connect(self._on_page_spin_changed)
        self._page_total_lbl = QLabel("/ 1")
        self._page_dim_lbl = QLabel("210.0 × 297.0 mm")
        self._tool_badge_lbl = QLabel("")
        self._tool_badge_lbl.setFont(ui_font(9, bold=True))
        self._zoom_lbl = QLabel("100%")
        fb.addWidget(QLabel(tr("Trang:", "Page:", "페이지:", lang=l)))
        fb.addWidget(self._page_spin)
        fb.addWidget(self._page_total_lbl)
        fb.addSpacing(12)
        fb.addWidget(self._page_dim_lbl)
        fb.addStretch(1)
        fb.addWidget(self._tool_badge_lbl)
        fb.addSpacing(12)
        fb.addWidget(self._zoom_lbl)
        c_lay.addWidget(self._footer_bar)

        splitter.addWidget(self.nav_tabs)
        splitter.addWidget(center)
        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([220, 980])
        self.content_layout.addWidget(splitter, 1)
        self._apply_pdf_theme()

    def _bind_shortcuts(self) -> None:
        QShortcut(QKeySequence("Ctrl+F"), self).activated.connect(self._show_search_bar)
        QShortcut(QKeySequence("Page Down"), self).activated.connect(lambda: self.go_to_page(self.current_page + 1))
        QShortcut(QKeySequence("Page Up"), self).activated.connect(lambda: self.go_to_page(self.current_page - 1))

    def _apply_pdf_theme(self) -> None:
        pal = self._palette
        vp_bg = "#1E2126" if pal.is_dark else "#E5E7EB"
        bar_bg = pal.page_bg if pal.is_dark else "#F8FAFC"
        self.scroll_area.setStyleSheet(f"QScrollArea#PdfViewportScroll {{ background: {vp_bg}; border: none; }}")
        self.search_bar.setStyleSheet(
            f"QFrame#PdfSearchBar {{ background: {bar_bg}; border-bottom: 1px solid {pal.control_border}; }}"
        )
        self._footer_bar.setStyleSheet(
            f"QFrame#PdfFooterBar {{ background: {bar_bg}; border-top: 1px solid {pal.control_border}; }}"
        )

    def apply_office_theme(self, theme_name: str) -> None:
        super().apply_office_theme(theme_name)
        if hasattr(self, "scroll_area"):
            self._apply_pdf_theme()

    def retranslate_workspace(self, lang: str) -> None:
        if hasattr(self, "nav_tabs"):
            self.nav_tabs.setTabText(0, tr("Trang", "Pages", "페이지", lang=lang))
            self.nav_tabs.setTabText(1, tr("Mục lục", "Outline", "책갈피", lang=lang))
            self.nav_tabs.setTabText(2, tr("Chú thích", "Comments", "주석", lang=lang))
            self._btn_bm_add.setText(tr("+ Mục lục", "+ Bookmark", "+ 책갈피", lang=lang))
            self._btn_bm_del.setText(tr("Xoá", "Remove", "삭제", lang=lang))
            self._btn_cm_del.setText(tr("Xoá chú thích đã chọn", "Delete Selected Comment", "선택 주석 삭제", lang=lang))
            self._search_lbl.setText(tr("Tìm trong PDF:", "Find in PDF:", "PDF 검색:", lang=lang))
            self._update_tool_badge()
            self._update_status_metrics()

    def on_new_template(self, template_id: str) -> None:
        _ = template_id
        self.new_document()

    def on_load_file(self, path: Path) -> bool:
        return self.open_path(path)

    def on_save_file(self, path: Path) -> None:
        self.engine.save(path)

    def write_recovery_copy(self, path: Path) -> None:
        self.engine.save_copy(path)

    def on_export_pdf(self, path: Path) -> None:
        if self.engine.path is not None and path.resolve() == self.engine.path.resolve():
            self.save_document(path)
            return
        self.engine.save_copy(path)

    def document_paper_mm(self) -> tuple[float, float] | None:
        if not self.engine.page_count:
            return None
        page = self.engine.doc[0].rect
        return page.width * 25.4 / 72, page.height * 25.4 / 72

    def print_pages(self, layout: QPageLayout, settings: dict[str, Any]) -> PrintPages:
        first = self.engine.doc[0].rect
        as_in_file = (layout.orientation() == QPageLayout.Orientation.Landscape) == (first.width > first.height)
        return PdfPages(self.engine, layout, real_size=settings.get("scaling") == "real", upright=as_in_file)

    def on_zoom_changed(self, pct: int) -> None:
        self.set_zoom(max(35, min(350, int(pct))) / 100.0)

    def _update_status_metrics(self) -> None:
        l = self._lang
        n_pages = self.engine.page_count
        n_notes = self.comments_list.count() if hasattr(self, "comments_list") else 0
        self.status_metrics.setText(
            tr(
                f"Trang {self.current_page + 1}/{n_pages} ({n_pages} trang)  |  {n_notes} chú thích",
                f"Page {self.current_page + 1}/{n_pages} ({n_pages} pages)  |  {n_notes} notes",
                f"{self.current_page + 1}/{n_pages} 페이지  |  주석 {n_notes}개",
                lang=l,
            )
        )

    # ── Document Lifecycle ───────────────────────────────────────────────

    def new_document(self) -> None:
        self.engine.new_blank()
        self.current_page = 0
        self._current_path = None
        self._dirty = False
        self._refresh_title()
        self._refresh_all()

    def _ask_password(self, path: Path) -> str | None:
        """The password of a file, "" when it needs none, None when the user gives up."""
        password, wrong = "", ""
        for _ in range(4):
            if self.engine.password_fits(path, password):
                return password
            password, accepted = QInputDialog.getText(
                self,
                tr("PDF được bảo vệ mật khẩu", "Password Protected PDF", "암호로 보호된 PDF", lang=self._lang),
                wrong + tr(f"Nhập mật khẩu của {path.name}:", f"Enter the password of {path.name}:", f"{path.name}의 암호 입력:", lang=self._lang),
                QLineEdit.EchoMode.Password,
            )
            if not accepted:
                return None
            wrong = tr("Mật khẩu không đúng.", "Wrong password.", "암호가 올바르지 않습니다.", lang=self._lang) + "\n"
        self.status_left.setText(wrong.strip())
        return None

    def open_path(self, path: str | Path, password: str | None = None) -> bool:
        p = Path(path)
        try:
            if password is None:
                password = self._ask_password(p)
            if password is None or not self.engine.open(p, password=password)[0]:
                return False
        except Exception as exc:
            QMessageBox.warning(
                self,
                "HMS-EPDF",
                tr("Không mở được tệp:", "Cannot open the file:", "파일을 열 수 없습니다:", lang=self._lang) + f"\n{p}\n\n{self._explain(exc)}",
            )
            return False
        self.current_page = 0
        self._current_path = p
        self._dirty = False
        self._refresh_title()
        self._refresh_all()
        self.status_left.setText(tr(f"Đã mở {p.name}", f"Opened {p.name}", f"{p.name} 열림", lang=self._lang))
        return True

    def offer_recovery(self, only_for: Path | None = None) -> bool:
        restored = super().offer_recovery(only_for)
        if restored:
            self.engine.path = None  # the copy it was read from is gone
        return restored

    def save_document(self, dest: str | Path | None = None) -> Path | bool | None:
        """Save as the shared window does, or to ``dest``. False or None means: not saved."""
        if dest is None:
            return super().save_document()
        target = Path(dest)
        if not self._write_document(target):
            return None
        self._current_path = target
        self._recovery.clear()
        record_suite_recent_file("epdf", target, target.name)
        self.set_dirty(False)
        self.status_left.setText(tr(f"Đã lưu {target.name}", f"Saved {target.name}", f"{target.name} 저장됨", lang=self._lang))
        return target

    def _open_dialog(self) -> None:
        self.prompt_open_file()

    def _explain(self, exc: Exception) -> str:
        return str(exc) if isinstance(exc, PdfCommandError) else explain_file_error(exc, self._lang)

    def _run(self, command: Callable[..., Any], *args: Any) -> None:
        """Run a command of the user and say so when it could not be done."""
        try:
            command(*args)
        except Exception as exc:
            if not self._is_interactive():
                raise
            QMessageBox.warning(
                self,
                "HMS-EPDF",
                tr("Lệnh chưa thực hiện được.", "The command could not be done.", "명령을 실행하지 못했습니다.", lang=self._lang) + f"\n\n{self._explain(exc)}",
            )

    def _is_open_file(self, path: str | Path) -> bool:
        here = self._current_path
        return here is not None and Path(path).resolve() == here.resolve()

    def _ask_new_file(self, title: str, name: str, flt: str = "PDF Files (*.pdf)") -> str:
        """Where to write a file that is something else than the open document."""
        dest, _ = QFileDialog.getSaveFileName(self, title, name, flt)
        if dest and self._is_open_file(dest):
            raise PdfCommandError(
                tr(
                    "Đây là tệp đang mở và sẽ bị ghi đè. Hãy chọn tên khác.",
                    "This is the open file and it would be overwritten. Choose another name.",
                    "현재 열려 있는 파일이며 덮어쓰게 됩니다. 다른 이름을 선택하세요.",
                    lang=self._lang,
                )
            )
        return dest

    def _ask_and_write(self, title: str, name: str, write: Callable[[str], Any], *, password: str | None = None) -> str:
        """Write a changed form of the document. Over the open file, that form is what is open afterwards."""
        dest, _ = QFileDialog.getSaveFileName(self, title, name, "PDF Files (*.pdf)")
        if not dest:
            return ""
        write(dest)
        if self._is_open_file(dest):
            page = self.current_page
            if self.open_path(dest, self.engine.password if password is None else password):
                self._recovery.clear()
                self.go_to_page(page)
        return dest

    # ── Rendering & Sidebar Sync ─────────────────────────────────────────

    def _refresh_all(self) -> None:
        if self.engine.page_count == 0:
            self.engine.new_blank()
        self.current_page = max(0, min(self.engine.page_count - 1, self.current_page))
        self._search_hits.clear()  # they may be on other pages now, or gone
        self._search_hit_index = -1
        self.search_count_lbl.setText("0 / 0")
        self._refresh_thumbnails()
        self._refresh_bookmarks()
        self._refresh_comments()
        self._render_current_page()

    def _refresh_thumbnails(self) -> None:
        """All pages may look different: list them again and draw those that can be seen."""
        blank = QPixmap(118, 162)
        blank.fill(QColor("#F1F5F9"))
        icon = QIcon(blank)
        place = self.thumb_list.verticalScrollBar().value()
        self.thumb_list.blockSignals(True)
        while self.thumb_list.count() > self.engine.page_count:
            self.thumb_list.takeItem(self.thumb_list.count() - 1)
        while self.thumb_list.count() < self.engine.page_count:
            self.thumb_list.addItem(QListWidgetItem(icon, f"{self.thumb_list.count() + 1}"))
        if 0 <= self.current_page < self.thumb_list.count():
            self.thumb_list.setCurrentRow(self.current_page)
        self.thumb_list.blockSignals(False)
        self.thumb_list.verticalScrollBar().setValue(place)
        self._thumbs_drawn.clear()
        self._draw_visible_thumbnails()

    def _draw_visible_thumbnails(self) -> None:
        seen = self.thumb_list.viewport().rect()
        for idx in range(self.thumb_list.count()):
            item = self.thumb_list.item(idx)
            place = self.thumb_list.visualItemRect(item)
            if place.top() > seen.bottom():
                break
            if place.bottom() >= seen.top() and idx not in self._thumbs_drawn:
                self._draw_thumbnail(idx)

    def _draw_thumbnail(self, idx: int) -> None:
        self._thumbs_drawn.add(idx)
        self.thumb_list.item(idx).setIcon(QIcon(QPixmap.fromImage(self.engine.render_thumbnail_qimage(idx, max_w=114))))

    def _show_page_changed(self, page_idx: int) -> None:
        self._refresh_comments()
        if page_idx < self.thumb_list.count():
            self._draw_thumbnail(page_idx)
        self._render_current_page()

    def _refresh_bookmarks(self) -> None:
        self.bookmark_tree.clear()
        for idx, entry in enumerate(self.engine.get_toc()):
            lvl, title, p1 = entry[0], str(entry[1]), int(entry[2])
            indent = "  " * max(0, int(lvl) - 1)
            item = QTreeWidgetItem([f"{indent}{title}  (p.{p1})"])
            item.setData(0, Qt.ItemDataRole.UserRole, max(0, p1 - 1))
            item.setData(0, Qt.ItemDataRole.UserRole + 1, idx)
            self.bookmark_tree.addTopLevelItem(item)

    def _refresh_comments(self) -> None:
        self.comments_list.clear()
        for an in self.engine.list_annotations():
            p1 = an["page_idx"] + 1
            kind = an["kind"]
            txt = an["content"].strip() or an["author"] or kind
            it = QListWidgetItem(f"[p.{p1} • {kind}] {txt[:48]}")
            it.setData(Qt.ItemDataRole.UserRole, (an["page_idx"], an["annot_idx"]))
            self.comments_list.addItem(it)

    def _render_current_page(self) -> None:
        qimg = self.engine.render_page_qimage(self.current_page, self.zoom, invert_dark=self.dark_reading)
        qimg2: QImage | None = None
        if self.facing_view and self.current_page + 1 < self.engine.page_count:
            qimg2 = self.engine.render_page_qimage(self.current_page + 1, self.zoom, invert_dark=self.dark_reading)
        page_hits: list[tuple[float, float, float, float]] = []
        active_local = -1
        for g_idx, h in enumerate(self._search_hits):
            if h["page_idx"] == self.current_page:
                if g_idx == self._search_hit_index:
                    active_local = len(page_hits)
                page_hits.append(h["rect"])
        self.canvas.set_page_image(qimg, self.zoom, search_rects=page_hits, active_hit_idx=active_local, qimg2=qimg2)

        self._page_spin.blockSignals(True)
        self._page_spin.setMaximum(max(1, self.engine.page_count))
        self._page_spin.setValue(self.current_page + 1)
        self._page_spin.blockSignals(False)
        self._page_total_lbl.setText(f"/ {self.engine.page_count}")
        w_mm, h_mm = self.engine.get_page_size_mm(self.current_page)
        enc_flag = " • 🔒" if self.engine.is_encrypted else ""
        self._page_dim_lbl.setText(f"{w_mm:.1f} × {h_mm:.1f} mm{enc_flag}")
        self._zoom_lbl.setText(f"{int(round(self.zoom * 100))}%")
        self._update_tool_badge()
        self._update_status_metrics()

    def _update_tool_badge(self) -> None:
        l = self._lang
        labels = {
            "select": tr("Chế độ: Con trỏ", "Tool: Select", "도구: 선택", lang=l),
            "highlight": tr("Chế độ: Kéo để Tô sáng", "Tool: Drag to Highlight", "도구: 드래그 강조", lang=l),
            "underline": tr("Chế độ: Kéo Gạch chân", "Tool: Drag to Underline", "도구: 밑줄", lang=l),
            "strikeout": tr("Chế độ: Kéo Gạch ngang", "Tool: Drag to Strikeout", "도구: 취소선", lang=l),
            "note": tr("Chế độ: Bấm gắn Ghi chú", "Tool: Click for Note", "도구: 메모 배치", lang=l),
            "freetext": tr("Chế độ: Kéo tạo Hộp chữ", "Tool: Drag Text Box", "도구: 텍스트 상자", lang=l),
            "rect": tr("Chế độ: Kéo vẽ Khung", "Tool: Drag Rectangle", "도구: 사각형", lang=l),
            "ink": tr("Chế độ: Vẽ mực tay", "Tool: Freehand Ink", "도구: 자유 잉크", lang=l),
            "sign": tr("Chế độ: Kéo đóng Dấu/Ký", "Tool: Place Signature", "도구: 서명 배치", lang=l),
            "redact": tr("Chế độ: Kéo Che mật", "Tool: Drag to Redact", "도구: 영역 교정", lang=l),
        }
        self._tool_badge_lbl.setText(labels.get(self.tool_mode, ""))

    # ── Navigation, View & Search ────────────────────────────────────────

    def go_to_page(self, idx: int) -> None:
        clamped = max(0, min(self.engine.page_count - 1, int(idx)))
        if clamped != self.current_page:
            self.current_page = clamped
            self.thumb_list.blockSignals(True)
            if 0 <= clamped < self.thumb_list.count():
                self.thumb_list.setCurrentRow(clamped)
            self.thumb_list.blockSignals(False)
            self._render_current_page()

    def _on_thumb_selected(self, row: int) -> None:
        if row >= 0:
            self.go_to_page(row)

    def _on_page_spin_changed(self, val: int) -> None:
        self.go_to_page(val - 1)

    def _on_bookmark_clicked(self, item: QTreeWidgetItem, _col: int) -> None:
        pidx = item.data(0, Qt.ItemDataRole.UserRole)
        if isinstance(pidx, int):
            self.go_to_page(pidx)

    def _on_comment_clicked(self, item: QListWidgetItem) -> None:
        data = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(data, tuple) and len(data) == 2:
            self.go_to_page(int(data[0]))

    def set_zoom(self, zoom: float) -> None:
        self.zoom = max(0.35, min(3.5, round(float(zoom), 2)))
        if hasattr(self, "zoom_slider"):
            pct = max(self.zoom_slider.minimum(), min(self.zoom_slider.maximum(), int(round(self.zoom * 100))))
            self.zoom_slider.blockSignals(True)
            self.zoom_slider.setValue(pct)
            self.zoom_slider.blockSignals(False)
            if hasattr(self, "zoom_label"):
                self.zoom_label.setText(f"{int(round(self.zoom * 100))}%")
        self._render_current_page()

    def fit_width(self) -> None:
        w_pt, _ = self.engine.get_page_size_pt(self.current_page)
        vp_w = max(320, self.scroll_area.viewport().width() - 48)
        self.set_zoom(vp_w / max(1.0, w_pt))

    def fit_page(self) -> None:
        w_pt, h_pt = self.engine.get_page_size_pt(self.current_page)
        vp = self.scroll_area.viewport().size()
        zx = max(240, vp.width() - 48) / max(1.0, w_pt)
        zy = max(240, vp.height() - 48) / max(1.0, h_pt)
        self.set_zoom(min(zx, zy))

    def toggle_dark_reading(self) -> None:
        self.dark_reading = not self.dark_reading
        self._render_current_page()

    def set_tool_mode(self, mode: str) -> None:
        self.tool_mode = mode
        self.canvas.set_tool_mode(mode)
        self._update_tool_badge()

    def _show_search_bar(self) -> None:
        self.search_bar.setVisible(True)
        self.search_edit.setFocus()
        self.search_edit.selectAll()

    def _hide_search_bar(self) -> None:
        self.search_bar.setVisible(False)
        self._search_hits.clear()
        self._search_hit_index = -1
        self.search_count_lbl.setText("0 / 0")
        self._render_current_page()

    def run_search(self, query: str) -> list[dict[str, Any]]:
        self._search_hits = self.engine.search_text(query)
        if self._search_hits:
            self._search_hit_index = 0
            self.current_page = self._search_hits[0]["page_idx"]
            self.search_count_lbl.setText(f"1 / {len(self._search_hits)}")
        else:
            self._search_hit_index = -1
            self.search_count_lbl.setText("0 / 0")
        self._render_current_page()
        self._scroll_to_hit()
        return list(self._search_hits)

    def _scroll_to_hit(self) -> None:
        spot = self.canvas.scroll_target()
        if spot is not None:
            view = self.scroll_area.viewport()
            self.scroll_area.ensureVisible(int(spot.x()), int(spot.y()), view.width() // 4, view.height() // 4)

    def next_search_hit(self) -> None:
        if not self._search_hits:
            return
        self._search_hit_index = (self._search_hit_index + 1) % len(self._search_hits)
        self.current_page = self._search_hits[self._search_hit_index]["page_idx"]
        self.search_count_lbl.setText(f"{self._search_hit_index + 1} / {len(self._search_hits)}")
        self._render_current_page()
        self._scroll_to_hit()

    def prev_search_hit(self) -> None:
        if not self._search_hits:
            return
        self._search_hit_index = (self._search_hit_index - 1) % len(self._search_hits)
        self.current_page = self._search_hits[self._search_hit_index]["page_idx"]
        self.search_count_lbl.setText(f"{self._search_hit_index + 1} / {len(self._search_hits)}")
        self._render_current_page()
        self._scroll_to_hit()

    # ── Canvas Annotation / Redact / Sign Handlers ───────────────────────

    def _on_canvas_rect_drawn(self, rect: tuple[float, float, float, float], side: int = 0) -> None:
        mode = self.tool_mode
        page = self.current_page + side
        if mode == "highlight":
            self.engine.add_highlight(page, rect, note="Highlight")
        elif mode == "underline":
            self.engine.add_underline(page, rect)
        elif mode == "strikeout":
            self.engine.add_strikeout(page, rect)
        elif mode == "rect":
            self.engine.add_rect_annot(page, rect, note="Rectangle")
        elif mode == "freetext":
            txt, ok = QInputDialog.getText(self, "Text Box", tr("Nội dung hộp chữ:", "Text box content:", "텍스트 내용:", lang=self._lang))
            if not ok or not txt.strip():
                return
            self.engine.add_freetext(page, rect, txt.strip())
        elif mode == "sign":
            signer, ok = QInputDialog.getText(self, "Sign / Stamp", tr("Tên người ký / chức danh:", "Signer name:", "서명자 이름:", lang=self._lang), text="HMS Engineering")
            if not ok or not signer.strip():
                return
            self.apply_signature_rect(rect, signer.strip(), page_idx=page)
            return
        elif mode == "redact":
            self._redact_and_tell(rect, page)
            return
        else:
            return
        self._show_page_changed(page)

    def _on_canvas_point_clicked(self, pt: tuple[float, float], side: int = 0) -> None:
        if self.tool_mode != "note":
            return
        txt, ok = QInputDialog.getText(self, "Sticky Note", tr("Nội dung ghi chú:", "Note text:", "메모 내용:", lang=self._lang))
        if ok and txt.strip():
            self.engine.add_sticky_note(self.current_page + side, pt, txt.strip())
            self._show_page_changed(self.current_page + side)

    def _on_canvas_ink_drawn(self, strokes: list[list[tuple[float, float]]], side: int = 0) -> None:
        self.engine.add_ink_annot(self.current_page + side, strokes)
        self._show_page_changed(self.current_page + side)

    def apply_signature_rect(
        self,
        rect: tuple[float, float, float, float],
        signer: str,
        label: str = "APPROVED / ĐÃ KÝ",
        page_idx: int | None = None,
    ) -> None:
        page = self.current_page if page_idx is None else page_idx
        self.engine.add_signature_stamp(page, rect, signer, label=label)
        self._show_page_changed(page)

    def apply_redaction_rect(
        self, rect: tuple[float, float, float, float], overlay_text: str = "REDACTED", page_idx: int | None = None
    ) -> bool:
        page = self.current_page if page_idx is None else page_idx
        ok = self.engine.apply_redaction(page, rect, overlay_text=overlay_text)
        self._refresh_comments()
        self._refresh_thumbnails()  # a form field may have been on other pages too
        self._render_current_page()
        return ok

    def _redact_and_tell(self, rect: tuple[float, float, float, float], page: int) -> None:
        """Black out a box, then say where the same words can still be read."""
        text = self.engine.text_in(page, rect)
        self.apply_redaction_rect(rect, page_idx=page)
        found = self.engine.redaction_leftovers(text)
        l = self._lang
        places = [
            words
            for key, words in (
                ("title", tr("thuộc tính tài liệu (tiêu đề, tác giả...)", "the document properties (title, author...)", "문서 속성(제목, 작성자 등)", lang=l)),
                ("bookmarks", tr("mục lục", "the bookmarks", "책갈피", lang=l)),
                ("pages", tr("chỗ khác trên các trang", "other places on the pages", "페이지의 다른 위치", lang=l)),
            )
            if key in found
        ]
        lines = []
        if places:
            lines.append(tr("Chữ vừa che vẫn còn trong: ", "The same words are still in: ", "같은 텍스트가 남아 있는 곳: ", lang=l) + ", ".join(places) + ".")
            lines.append(tr("Dùng 'Tìm & Che mật' để xoá hết.", "Use 'Search & Redact' to remove them all.", "'검색 및 교정'으로 모두 제거하세요.", lang=l))
        if "attachments" in found:
            lines.append(self._attachments_warning())
        if lines:
            QMessageBox.warning(self, tr("Che mật", "Redaction", "교정", lang=l), "\n".join(lines))
        else:
            self.status_left.setText(tr("Đã xoá hẳn nội dung trong vùng che", "The content of the box was removed for good", "영역의 내용이 영구 삭제되었습니다", lang=l))

    def _attachments_warning(self) -> str:
        return tr(
            "PDF có tệp đính kèm; nội dung bên trong các tệp đó chưa được kiểm tra.",
            "The PDF has attached files; what is inside them was not checked.",
            "PDF에 첨부 파일이 있으며 그 내용은 확인하지 않았습니다.",
            lang=self._lang,
        )

    def _delete_selected_annotation(self) -> None:
        it = self.comments_list.currentItem()
        if it is None:
            return
        data = it.data(Qt.ItemDataRole.UserRole)
        if isinstance(data, tuple) and len(data) == 2:
            if self.engine.delete_annotation(int(data[0]), int(data[1])):
                self._show_page_changed(int(data[0]))

    # ── Bookmarks & Organize Pages ───────────────────────────────────────

    def add_bookmark_current(self, title: str) -> None:
        self.engine.add_bookmark(title, self.current_page)
        self._refresh_bookmarks()

    def _prompt_add_bookmark(self) -> None:
        txt, ok = QInputDialog.getText(
            self,
            tr("Thêm mục lục", "Add Bookmark", "책갈피 추가", lang=self._lang),
            tr("Tiêu đề mục lục cho trang hiện tại:", "Bookmark title for current page:", "현재 페이지 책갈피 제목:", lang=self._lang),
            text=f"Trang {self.current_page + 1}",
        )
        if ok and txt.strip():
            self.add_bookmark_current(txt.strip())

    def _remove_selected_bookmark(self) -> None:
        it = self.bookmark_tree.currentItem()
        if it is None:
            return
        idx = it.data(0, Qt.ItemDataRole.UserRole + 1)
        if isinstance(idx, int):
            self.engine.remove_bookmark(idx)
            self._refresh_bookmarks()

    def rotate_current_page(self, delta_deg: int) -> int:
        rot = self.engine.rotate_page(self.current_page, delta_deg)
        self._refresh_thumbnails()
        self._render_current_page()
        return rot

    def move_current_page(self, delta: int) -> int:
        self.current_page = self.engine.move_page(self.current_page, delta)
        self._refresh_all()
        return self.current_page

    def insert_blank_after_current(self) -> int:
        self.current_page = self.engine.insert_blank_page(self.current_page)
        self._refresh_all()
        return self.current_page

    def delete_current_page(self) -> bool:
        if not self.engine.delete_page(self.current_page):
            return False
        self.current_page = max(0, min(self.engine.page_count - 1, self.current_page))
        self._refresh_all()
        return True

    def merge_from_path(self, other_path: str | Path, password: str = "") -> int:
        added = self.engine.merge_pdf(other_path, password)
        self._refresh_all()
        return added

    def _prompt_insert_image_page(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(self, "Insert Image Page", "", "Images (*.png *.jpg *.jpeg *.bmp)")
        if chosen:
            self.current_page = self.engine.insert_image_page(self.current_page, chosen)
            self._refresh_all()

    def _prompt_merge_pdf(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(self, "Merge PDF", "", "PDF Files (*.pdf)")
        password = self._ask_password(Path(chosen)) if chosen else None
        if password is not None:
            added = self.merge_from_path(chosen, password)
            self.status_left.setText(f"Merged +{added} pages")

    def _prompt_extract_pages(self) -> None:
        spec, ok = QInputDialog.getText(
            self,
            tr("Trích trang PDF", "Extract Pages", "페이지 추출", lang=self._lang),
            tr("Nhập số trang (vd: 1,3-5):", "Page range (e.g. 1,3-5):", "페이지 범위 (예: 1,3-5):", lang=self._lang),
            text=str(self.current_page + 1),
        )
        if not ok or not spec.strip():
            return
        indices = parse_page_list(spec, self.engine.page_count)
        dest = self._ask_new_file("Save Extracted PDF", "extracted.pdf")
        if dest:
            self.engine.extract_pages(indices, dest)
            self.status_left.setText(f"Extracted {len(indices)} pages -> {Path(dest).name}")

    def _prompt_split_pdf(self) -> None:
        out_dir = QFileDialog.getExistingDirectory(self, "Select Output Folder for Split PDFs")
        if not out_dir:
            return
        chunk, ok = QInputDialog.getInt(self, "Split PDF", tr("Số trang mỗi tệp:", "Pages per split file:", "파일당 페이지 수:", lang=self._lang), 1, 1, max(1, self.engine.page_count))
        if ok:
            files = self.engine.split_pdf(out_dir, chunk)
            self.status_left.setText(f"Split into {len(files)} files")

    # ── Protect, Marks, Convert & Print ──────────────────────────────────

    def apply_watermark(self, text: str) -> int:
        n = self.engine.add_watermark(text)
        self._refresh_thumbnails()
        self._render_current_page()
        return n

    def apply_header_footer(self, header: str, footer: str, *, page_numbers: bool = True) -> int:
        n = self.engine.add_header_footer(header, footer, page_numbers=page_numbers)
        self._refresh_thumbnails()
        self._render_current_page()
        return n

    def _prompt_watermark(self) -> None:
        txt, ok = QInputDialog.getText(self, "Watermark", tr("Chữ dấu nền (Watermark):", "Watermark text:", "워터마크 텍스트:", lang=self._lang), text="CONFIDENTIAL")
        if ok and txt.strip():
            self.apply_watermark(txt.strip())

    def _prompt_header_footer(self) -> None:
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Đầu trang / Chân trang & Số trang", "Header / Footer & Page Numbers", "머리글 / 바닥글", lang=self._lang))
        form = QFormLayout(dlg)
        ed_h = QLineEdit(dlg)
        ed_f = QLineEdit(dlg)
        chk_num = QCheckBox(tr("Tự đánh số trang (1 / N)", "Include page numbers (1 / N)", "페이지 번호 포함", lang=self._lang), dlg)
        chk_num.setChecked(True)
        form.addRow(tr("Đầu trang:", "Header:", "머리글:", lang=self._lang), ed_h)
        form.addRow(tr("Chân trang:", "Footer:", "바닥글:", lang=self._lang), ed_f)
        form.addRow("", chk_num)
        btns = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, dlg)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        form.addRow(btns)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.apply_header_footer(ed_h.text(), ed_f.text(), page_numbers=chk_num.isChecked())

    def _prompt_metadata(self) -> None:
        meta = self.engine.get_metadata()
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Thuộc tính tài liệu PDF", "PDF Document Properties", "PDF 문서 속성", lang=self._lang))
        form = QFormLayout(dlg)
        fields: dict[str, QLineEdit] = {}
        for k, lbl in (("title", "Title"), ("author", "Author"), ("subject", "Subject"), ("keywords", "Keywords")):
            ed = QLineEdit(meta.get(k, ""), dlg)
            fields[k] = ed
            form.addRow(lbl + ":", ed)
        btns = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, dlg)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        form.addRow(btns)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.engine.set_metadata({k: ed.text() for k, ed in fields.items()})

    def encrypt_to_path(self, dest: str | Path, user_pw: str, *, allow_print: bool = True, allow_copy: bool = False) -> Path:
        return self.engine.encrypt_save(dest, user_pw, allow_print=allow_print, allow_copy=allow_copy)

    def _prompt_encrypt(self) -> None:
        pw, ok = QInputDialog.getText(
            self,
            tr("Mã hoá AES-256", "AES-256 Encryption", "AES-256 암호화", lang=self._lang),
            tr("Đặt mật khẩu mở tệp PDF:", "Set user password:", "열기 암호 설정:", lang=self._lang),
            QLineEdit.EchoMode.Password,
        )
        if not ok or not pw:
            return
        dest = self._ask_and_write("Save Encrypted PDF", "protected.pdf", lambda to: self.encrypt_to_path(to, pw), password=pw)
        if dest:
            self.status_left.setText(f"Encrypted AES-256 -> {Path(dest).name}")

    def _prompt_decrypt(self) -> None:
        dest = self._ask_and_write("Save Unlocked PDF", "unlocked.pdf", self.engine.decrypt_save, password="")
        if dest:
            self.status_left.setText(f"Unlocked -> {Path(dest).name}")

    def compress_to_path(self, dest: str | Path) -> Path:
        return self.engine.compress_save(dest)

    def _prompt_compress(self) -> None:
        dest = self._ask_and_write("Save Compressed PDF", "optimized.pdf", self.compress_to_path)
        if dest:
            self.status_left.setText(f"Optimized PDF -> {Path(dest).name}")

    # ── Round 18 Pro PDF Actions (Forms, Flatten, X.509 Seal, Bates, Crop, Summary, Diff) ──

    def fill_form_field(self, field_name: str, value: Any, page_idx: int | None = None) -> bool:
        pno = self.current_page if page_idx is None else int(page_idx)
        ok = self.engine.set_form_field(pno, field_name, value)
        if ok:
            self._refresh_thumbnails()
            self._render_current_page()
        return ok

    def add_form_field_current(
        self,
        rect: tuple[float, float, float, float],
        field_name: str,
        *,
        field_type: str = "text",
        value: Any = "",
        label: str = "",
    ) -> dict[str, Any]:
        info = self.engine.add_form_field(
            self.current_page, rect, field_name, field_type=field_type, value=value, label=label
        )
        self._refresh_thumbnails()
        self._render_current_page()
        return info

    def _prompt_form_fields(self) -> None:
        fields = self.engine.list_form_fields()
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Biểu mẫu AcroForm — HMS-EPDF", "AcroForm Fields — HMS-EPDF", "양식 필드 — HMS-EPDF", lang=self._lang))
        form = QFormLayout(dlg)
        editors: list[tuple[int, str, Any]] = []
        if not fields:
            form.addRow(
                QLabel(
                    tr(
                        "Tài liệu chưa có trường biểu mẫu. Nhập tên trường mới để chèn vào trang hiện tại:",
                        "No form fields yet. Enter a new field name to insert on current page:",
                        "양식 필드가 없습니다. 현재 페이지에 추가할 필드 이름을 입력하세요:",
                        lang=self._lang,
                    ),
                    dlg,
                )
            )
            ed_new = QLineEdit("HoTen", dlg)
            ed_val = QLineEdit("", dlg)
            form.addRow(tr("Tên trường:", "Field Name:", "필드 이름:", lang=self._lang), ed_new)
            form.addRow(tr("Giá trị:", "Value:", "값:", lang=self._lang), ed_val)
            btns = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, dlg)
            btns.accepted.connect(dlg.accept)
            btns.rejected.connect(dlg.reject)
            form.addRow(btns)
            if dlg.exec() == QDialog.DialogCode.Accepted and ed_new.text().strip():
                self.add_form_field_current((60, 220, 300, 244), ed_new.text().strip(), value=ed_val.text(), label=ed_new.text().strip())
            return
        box = QWidget(dlg)
        rows = QFormLayout(box)
        for f in fields:
            kind = str(f["type"]).lower()
            if kind == "checkbox":
                ed: QWidget = QCheckBox(box)
                ed.setChecked(bool(f["value"]))
            else:
                ed = QLineEdit(str(f["value"] or ""), box)
            ed.setEnabled(not f["readonly"] and kind in ("checkbox", "text", "combobox"))
            rows.addRow(f"[p.{f['page_idx'] + 1}] {f['name']}:", ed)
            editors.append((int(f["page_idx"]), str(f["name"]), ed))
        area = QScrollArea(dlg)
        area.setWidgetResizable(True)
        area.setMinimumWidth(420)
        area.setWidget(box)
        form.addRow(area)
        btns = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, dlg)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        form.addRow(btns)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            for f, (pno, fname, wdg) in zip(fields, editors):
                val = wdg.isChecked() if isinstance(wdg, QCheckBox) else wdg.text()
                if val != (bool(f["value"]) if isinstance(wdg, QCheckBox) else str(f["value"] or "")):
                    self.engine.set_form_field(pno, fname, val)
            self._refresh_thumbnails()
            self._render_current_page()

    def flatten_to_path(self, dest: str | Path) -> Path:
        return self.engine.flatten_pdf(dest)

    def _prompt_flatten_pdf(self) -> None:
        dest = self._ask_and_write("Save Flattened PDF", "flattened.pdf", self.flatten_to_path)
        if dest:
            self.status_left.setText(f"Flattened PDF -> {Path(dest).name}")

    def apply_bates(self, prefix: str = "HMS-", start_num: int = 1, digits: int = 6) -> list[str]:
        codes = self.engine.apply_bates_numbering(prefix, start_num, digits)
        self._refresh_thumbnails()
        self._render_current_page()
        return codes

    def _prompt_bates(self) -> None:
        pfx, ok = QInputDialog.getText(
            self,
            tr("Đánh số Bates", "Bates Numbering", "베イツ 번호", lang=self._lang),
            tr("Tiền tố Bates (vd: HMS-):", "Bates prefix (e.g. HMS-):", "접두사 (예: HMS-):", lang=self._lang),
            text="HMS-",
        )
        if ok and pfx.strip():
            codes = self.apply_bates(pfx.strip(), 1, 6)
            self.status_left.setText(f"Bates: {codes[0]} .. {codes[-1]}" if codes else "Bates done")

    def crop_current_page(self, left_pt: float, top_pt: float, right_pt: float, bottom_pt: float) -> tuple[float, float]:
        sz = self.engine.crop_page(self.current_page, left_pt, top_pt, right_pt, bottom_pt)
        self._refresh_thumbnails()
        self._render_current_page()
        return sz

    def _prompt_crop_page(self) -> None:
        margin, ok = QInputDialog.getInt(
            self,
            tr("Cắt lề trang PDF", "Crop Page Margins", "페이지 여백 자르기", lang=self._lang),
            tr("Cắt đều 4 cạnh vào trong (pt):", "Trim all 4 margins inward (pt):", "4면 여백 자르기 (pt):", lang=self._lang),
            24,
            0,
            180,
        )
        if ok and margin > 0:
            w_mm, h_mm = self.crop_current_page(margin, margin, margin, margin)
            self.status_left.setText(f"Cropped p.{self.current_page + 1}: {w_mm:.1f}×{h_mm:.1f} mm")

    def export_comments_summary(self, dest: str | Path) -> tuple[Path, int]:
        return self.engine.export_comments_summary(dest)

    def _prompt_export_comments(self) -> None:
        dest, _ = QFileDialog.getSaveFileName(
            self, "Export Comments Summary", "comments_summary.docx", "Word Document (*.docx);;Text File (*.txt)"
        )
        if dest:
            out, cnt = self.export_comments_summary(dest)
            self.status_left.setText(f"Exported {cnt} comments -> {out.name}")

    def compare_with_pdf(self, other_path: str | Path, password: str = "") -> dict[str, Any]:
        return self.engine.compare_pdf_text(other_path, password)

    def _prompt_compare_pdf(self) -> None:
        other, _ = QFileDialog.getOpenFileName(self, "Select PDF to Compare", "", "PDF Files (*.pdf)")
        password = self._ask_password(Path(other)) if other else None
        if password is None:
            return
        res = self.compare_with_pdf(other, password)
        if res["identical"]:
            msg = tr("Hai tệp PDF có nội dung văn bản giống hệt nhau.", "Both PDFs have identical text content.", "두 PDF의 텍스트 내용이 동일합니다.", lang=self._lang)
        else:
            msg = f"Changed pages: {res['changed_pages']}\n\n{res['diff_text'][:1800]}"
        QMessageBox.information(self, tr("So sánh PDF", "Compare PDFs", "PDF 비교", lang=self._lang), msg)

    def sign_cryptographic_to_path(
        self,
        cert_p12_path: str | Path,
        password: str,
        dest: str | Path,
        *,
        rect: tuple[float, float, float, float] = (360.0, 720.0, 550.0, 784.0),
        reason: str = "Approved & Cryptographically Sealed",
    ) -> dict[str, Any]:
        return self.engine.sign_pdf_cryptographic(self.current_page, rect, cert_p12_path, password, dest, reason=reason)

    def verify_signature(self, path: str | Path | None = None) -> dict[str, Any]:
        return self.engine.verify_pdf_signature(path)

    def _prompt_crypto_sign(self) -> None:
        signer, ok = QInputDialog.getText(
            self,
            tr("Ký số X.509 (Tạo & Niêm phong)", "X.509 Cryptographic Seal", "X.509 전자 서명", lang=self._lang),
            tr("Tên người ký (CN trong chứng thư X.509):", "Signer Common Name (CN):", "서명자 이름 (CN):", lang=self._lang),
            text="HMS Engineering",
        )
        if not ok or not signer.strip():
            return
        w_pt, h_pt = self.engine.get_page_size_pt(self.current_page)
        rect = (max(0.0, w_pt - 235), max(0.0, h_pt - 122), w_pt - 45, h_pt - 58)

        def sign(dest: str) -> None:
            identity = load_identity(self._paths.data_dir / "signing", signer.strip())
            info = self.engine.sign_pdf_pades(self.current_page, rect, None, "", dest, identity=identity)
            self.status_left.setText(
                tr("Đã ký số", "Signed", "서명됨", lang=self._lang) + f": {info['signer']} [{info['cert_sha256'][:10]}] -> {Path(dest).name}"
            )

        self._ask_and_write("Save Signed PDF", "signed_x509.pdf", sign)

    def _prompt_sign_pfx(self) -> None:
        """Sign with a certificate file that the user got from an authority."""
        l = self._lang
        cert, _ = QFileDialog.getOpenFileName(self, tr("Chọn tệp chứng thư", "Choose the Certificate File", "인증서 파일 선택", lang=l), "", "PKCS#12 (*.pfx *.p12)")
        if not cert:
            return
        word, ok = QInputDialog.getText(
            self, "HMS-EPDF", tr("Mật khẩu của tệp chứng thư:", "Password of the certificate file:", "인증서 파일 암호:", lang=l), QLineEdit.EchoMode.Password
        )
        if not ok:
            return
        w_pt, h_pt = self.engine.get_page_size_pt(self.current_page)
        rect = (max(0.0, w_pt - 235), max(0.0, h_pt - 122), w_pt - 45, h_pt - 58)
        try:
            from cryptography.hazmat.primitives.serialization import pkcs12

            key, holder, _more = pkcs12.load_key_and_certificates(Path(cert).read_bytes(), word.encode("utf-8") or None)
        except (ValueError, OSError):
            QMessageBox.warning(self, "HMS-EPDF", tr("Sai mật khẩu, hoặc tệp không phải là chứng thư .pfx / .p12.", "Wrong password, or not a .pfx / .p12 certificate.", "암호가 틀렸거나 .pfx / .p12 인증서가 아닙니다.", lang=l))
            return
        if key is None or holder is None:
            QMessageBox.warning(self, "HMS-EPDF", tr("Tệp này không có khóa ký.", "The file holds no key to sign with.", "서명 키가 없는 파일입니다.", lang=l))
            return
        if not holder.not_valid_before_utc <= _dt.datetime.now(_dt.UTC) <= holder.not_valid_after_utc:
            QMessageBox.warning(
                self,
                "HMS-EPDF",
                tr(f"Chứng thư chỉ có hạn đến {holder.not_valid_after_utc:%d/%m/%Y}, nên chưa ký.", f"The certificate is not valid now (it ends on {holder.not_valid_after_utc:%Y-%m-%d}); nothing was signed.", f"인증서 유효 기간이 아닙니다 ({holder.not_valid_after_utc:%Y-%m-%d}까지).", lang=l),
            )
            return

        def sign(dest: str) -> None:
            info = self.engine.sign_pdf_pades(self.current_page, rect, cert, word, dest)
            self.status_left.setText(tr("Đã ký số", "Signed", "서명됨", lang=l) + f": {info['signer']} [{info['cert_sha256'][:10]}] -> {Path(dest).name}")

        self._ask_and_write("Save Signed PDF", "signed.pdf", sign)

    def _prompt_verify_sig(self) -> None:
        l = self._lang
        # A signature covers the bytes of the file, so the file is checked and not what is on the screen
        on_disk = self.engine.path if self.engine.path is not None and self.engine.path.is_file() else None
        res = self.verify_pades_byterange(on_disk) if on_disk is not None else {"signed": False}
        if not res["signed"]:
            res = self.verify_signature()
        if not res["signed"]:
            msg = tr(
                "Không tìm thấy chữ ký số nào mà chương trình này kiểm tra được.",
                "No digital signature that this program can check was found.",
                "이 프로그램이 확인할 수 있는 전자 서명이 없습니다.",
                lang=l,
            )
        elif res["valid"]:
            msg = tr(
                "HỢP LỆ: tệp không thay đổi từ khi ký.\nTên người ký do người ký tự ghi, chưa có cơ quan chứng thực nào xác nhận ở đây.",
                "VALID: the file has not changed since it was signed.\nThe signer's name was written by the signer; no authority was asked to confirm it.",
                "유효함: 서명 이후 파일이 변경되지 않았습니다.\n서명자 이름은 서명자가 직접 입력한 것이며 인증 기관의 확인을 거치지 않았습니다.",
                lang=l,
            )
            if not res.get("pictures_checked", True):
                msg += "\n" + tr(
                    "Con dấu kiểu cũ này không kiểm tra nội dung hình ảnh.",
                    "This old kind of seal does not check what the pictures show.",
                    "이 이전 방식의 서명은 그림 내용을 확인하지 않습니다.",
                    lang=l,
                )
            if self._dirty:
                msg += "\n" + tr("Các thay đổi chưa lưu không nằm trong chữ ký.", "Your unsaved changes are not covered.", "저장하지 않은 변경 내용은 포함되지 않습니다.", lang=l)
        elif res.get("digest_ok") or (not res["tampered"]):
            msg = tr("KHÔNG XÁC NHẬN ĐƯỢC chữ ký.", "The signature CANNOT BE CONFIRMED.", "서명을 확인할 수 없습니다.", lang=l)
        else:
            msg = tr("CẢNH BÁO: tệp ĐÃ BỊ THAY ĐỔI sau khi ký.", "WARNING: the file WAS CHANGED after it was signed.", "경고: 서명 후 파일이 변경되었습니다.", lang=l)
        if res["signed"] and res["signer"]:
            msg += f"\n\n{tr('Người ký', 'Signer', '서명자', lang=l)}: {res['signer']}\nSHA-256: {res['cert_sha256'][:24]}..."
        QMessageBox.information(self, tr("Kiểm tra Chữ ký số X.509", "Verify X.509 Seal", "X.509 서명 검증", lang=l), msg)

    def export_to_docx(self, dest: str | Path) -> Path:
        return self.engine.export_to_docx(dest)

    # ── Round 19 Pro PDF: Facing View, Offline WinRT OCR, Portfolio Attachments & OCG Layers ──

    def set_facing_view(self, enabled: bool) -> bool:
        """Toggle two-page side-by-side facing spread reading mode."""
        self.facing_view = bool(enabled)
        self._render_current_page()
        self.status_left.setText(
            tr("Đã bật chế độ xem 2 trang", "Two-page facing view ON", "두 페이지 보기 켜짐", lang=self._lang)
            if self.facing_view
            else tr("Đã chuyển về chế độ 1 trang", "Single-page view", "단일 페이지 보기", lang=self._lang)
        )
        return self.facing_view

    def toggle_facing_view(self) -> bool:
        return self.set_facing_view(not self.facing_view)

    def ocr_current_page(self, *, dpi: int = 200) -> dict[str, Any]:
        """Run offline Windows WinRT OCR on the current PDF page to inject a searchable text layer."""
        res = self.engine.ocr_page_to_searchable(self.current_page, dpi=dpi)
        self.set_dirty(True)
        self._render_current_page()
        self.status_left.setText(
            tr(
                f"OCR xong trang {self.current_page + 1}: nhận diện {res['word_count']} từ",
                f"OCR page {self.current_page + 1}: {res['word_count']} word(s)",
                f"OCR 완료({self.current_page + 1}쪽): {res['word_count']}개 단어",
                lang=self._lang,
            )
        )
        return res

    def _ocr_all_pages(self) -> None:
        """Make every scanned page searchable; pages that already have text are left alone."""
        l = self._lang
        scans = [i for i in range(self.engine.page_count) if not self.engine.extract_page_text(i).strip()]
        if not scans:
            QMessageBox.information(self, "HMS-EPDF OCR", tr("Mọi trang đều đã có chữ tìm kiếm được.", "All pages already have text that can be searched.", "모든 페이지에 이미 검색 가능한 텍스트가 있습니다.", lang=l))
            return
        box = QProgressDialog(tr("Đang nhận diện chữ…", "Recognizing text…", "텍스트 인식 중…", lang=l), tr("Dừng", "Stop", "중지", lang=l), 0, len(scans), self)
        box.setWindowModality(Qt.WindowModality.WindowModal)
        box.setMinimumDuration(0)
        words = done = 0
        problem = ""
        for n, page in enumerate(scans):
            box.setValue(n)
            QApplication.processEvents()
            if box.wasCanceled():
                break
            try:
                words += int(self.engine.ocr_page_to_searchable(page)["word_count"])
                done += 1
            except Exception as exc:  # the recognizer of Windows is missing, or the page is empty
                problem = str(exc)
                break
        box.close()
        if done:
            self.set_dirty(True)
            self._render_current_page()
        text = tr(f"Đã nhận diện {words} từ trên {done}/{len(scans)} trang quét.", f"{words} word(s) recognized on {done} of {len(scans)} scanned page(s).", f"스캔 {len(scans)}쪽 중 {done}쪽에서 {words}개 단어 인식.", lang=l)
        QMessageBox.information(self, "HMS-EPDF OCR", f"{text}\n\n{problem}".strip())

    def _prompt_ocr_page(self) -> None:
        try:
            res = self.ocr_current_page()
            QMessageBox.information(
                self,
                "HMS-EPDF OCR",
                tr(
                    f"Đã tạo lớp chữ tìm kiếm được trên trang {self.current_page + 1} ({res['word_count']} từ).\n\nVăn bản nhận diện:\n{res['text'][:400]}",
                    f"Searchable text layer added on page {self.current_page + 1} ({res['word_count']} words).\n\nRecognized text:\n{res['text'][:400]}",
                    f"검색 가능한 텍스트 레이어가 추가되었습니다 ({res['word_count']}단어).\n\n인식 텍스트:\n{res['text'][:400]}",
                    lang=self._lang,
                ),
            )
        except Exception as exc:
            QMessageBox.warning(self, "HMS-EPDF OCR", str(exc))

    def list_attachments(self) -> list[dict[str, Any]]:
        return self.engine.list_attachments()

    def add_attachment(self, name_or_path: str | Path, raw_bytes: bytes | None = None, *, desc: str = "") -> str:
        key = self.engine.add_attachment(name_or_path, raw_bytes, desc=desc)
        self.set_dirty(True)
        self.status_left.setText(f"Attached -> {key}")
        return key

    def extract_attachment(self, name: str, dest: str | Path) -> Path:
        return self.engine.extract_attachment(name, dest)

    def delete_attachment(self, name: str) -> bool:
        ok = self.engine.delete_attachment(name)
        if ok:
            self.set_dirty(True)
        return ok

    def _prompt_attachments(self) -> None:
        src, _ = QFileDialog.getOpenFileName(self, tr("Chọn tệp đính kèm vào PDF", "Attach File to PDF", "PDF에 파일 첨부", lang=self._lang))
        if src:
            key = self.add_attachment(src)
            QMessageBox.information(self, "HMS-EPDF", tr(f"Đã đính kèm '{key}' vào PDF.", f"Attached '{key}' into PDF.", f"'{key}' 첨부 완료.", lang=self._lang))

    def list_layers(self) -> list[dict[str, Any]]:
        return self.engine.list_layers()

    def add_layer_watermark(self, layer_name: str, text: str, *, page_indices: list[int] | None = None) -> int:
        xref = self.engine.add_layer_watermark(layer_name, text, page_indices=page_indices)
        self.set_dirty(True)
        self._render_current_page()
        return xref

    def set_layer_visible(self, xref: int, visible: bool) -> bool:
        ok = self.engine.set_layer_visible(xref, visible)
        if ok:
            self.set_dirty(True)
            self._render_current_page()
        return ok

    def _prompt_layers(self) -> None:
        layers = self.list_layers()
        if not layers:
            txt, ok = QInputDialog.getText(self, "PDF OCG Layers", tr("Nhập tên/nội dung Lớp OCG mới:", "New OCG Layer watermark text:", "새 OCG 레이어 텍스트:", lang=self._lang), text="CONFIDENTIAL")
            if ok and txt.strip():
                self.add_layer_watermark("Watermark", txt.strip())
            return
        labels = [f"{ly['name']} ({'ON' if ly['on'] else 'OFF'})" for ly in layers]
        choice, ok = QInputDialog.getItem(self, "PDF OCG Layers", tr("Chọn lớp để Bật/Tắt hiển thị:", "Select layer to toggle:", "토글할 레이어 선택:", lang=self._lang), labels, 0, False)
        if ok and choice in labels:
            ly = layers[labels.index(choice)]
            self.set_layer_visible(int(ly["xref"]), not bool(ly["on"]))

    # ── Round 20 Pro PDF: Auto-Bookmarks, Search & Redact, Image Extraction & Hyperlinks ──

    def auto_generate_bookmarks(self, *, min_font_size: float = 13.5, h1_font_size: float = 16.0) -> list[list[Any]]:
        """Auto-detect headings across all pages and build a clickable PDF Outline (TOC)."""
        toc = self.engine.auto_generate_bookmarks(min_font_size=min_font_size, h1_font_size=h1_font_size)
        if toc:
            self.set_dirty(True)
        self._refresh_bookmarks()
        self.status_left.setText(
            tr(f"Đã tự động tạo {len(toc)} mục lục", f"Auto-generated {len(toc)} outline item(s)", f"목차 {len(toc)}개 자동 생성됨", lang=self._lang)
        )
        return toc

    def redact_search_text(self, query: str, *, regex: bool = False, label: str = "REDACTED") -> int:
        """Permanently redact all plain-text or regex matches across every page."""
        cnt = self.engine.redact_search_text(query, regex=regex, label=label)
        if cnt > 0:
            self._refresh_all()
        self.status_left.setText(
            tr(f"Đã che mật vĩnh viễn {cnt} vị trí khớp '{query}'", f"Permanently redacted {cnt} match(es) for '{query}'", f"'{query}' {cnt}건 영구 교정됨", lang=self._lang)
        )
        return cnt

    def _prompt_search_redact(self) -> None:
        txt, ok = QInputDialog.getText(
            self,
            tr("Tìm & Che mật toàn tài liệu", "Search & Redact All Pages", "전체 검색 및 교정", lang=self._lang),
            tr("Nhập từ khoá cần che mật vĩnh viễn:", "Enter text to permanently redact across all pages:", "영구 교정할 텍스트 입력:", lang=self._lang),
        )
        if ok and txt.strip():
            cnt = self.redact_search_text(txt.strip())
            l = self._lang
            lines = [
                tr(
                    f"Đã xoá hẳn {cnt} chỗ (trang, ô biểu mẫu, chú thích, thuộc tính, mục lục).",
                    f"{cnt} place(s) removed for good (pages, form fields, comments, properties, bookmarks).",
                    f"{cnt}곳을 영구 삭제했습니다(페이지, 양식, 주석, 속성, 책갈피).",
                    lang=l,
                )
                if cnt
                else tr("Không tìm thấy từ khoá này.", "These words were not found.", "해당 텍스트를 찾을 수 없습니다.", lang=l)
            ]
            if self.engine.has_pictures():
                lines.append(
                    tr(
                        "Chữ nằm trong hình ảnh (trang quét) không tìm được nếu chưa chạy OCR; hãy xem lại và che bằng chuột.",
                        "Words inside pictures (scanned pages) are not found without OCR; look at them and redact them with the mouse.",
                        "그림(스캔 페이지) 속 글자는 OCR 없이는 찾을 수 없습니다. 직접 확인하고 마우스로 교정하세요.",
                        lang=l,
                    )
                )
            if self.engine.list_attachments():
                lines.append(self._attachments_warning())
            QMessageBox.information(self, tr("Tìm & Che mật toàn tài liệu", "Search & Redact All Pages", "전체 검색 및 교정", lang=l), "\n\n".join(lines))

    def extract_images_to(self, dest_dir: str | Path) -> list[Path]:
        outs = self.engine.extract_images(dest_dir)
        self.status_left.setText(
            tr(f"Đã trích xuất {len(outs)} ảnh gốc", f"Extracted {len(outs)} embedded image(s)", f"이미지 {len(outs)}개 추출됨", lang=self._lang)
        )
        return outs

    def _prompt_extract_images(self) -> None:
        out_dir = QFileDialog.getExistingDirectory(self, tr("Chọn thư mục lưu ảnh trích xuất", "Select Folder for Extracted Images", "이미지 추출 폴더 선택", lang=self._lang))
        if out_dir:
            self.extract_images_to(out_dir)

    def list_links(self, page_idx: int | None = None) -> list[dict[str, Any]]:
        return self.engine.list_links(page_idx=page_idx)

    def add_link(self, page_idx: int, rect: tuple[float, float, float, float], target: str | int) -> dict[str, Any]:
        info = self.engine.add_link(page_idx, rect, target)
        self.set_dirty(True)
        self._render_current_page()
        return info

    # ── Round 21 Pro PDF: ISO 32000-1 PAdES /ByteRange Signing, Page Labels, Sanitize & Table Extract ──

    def sign_pdf_pades(
        self,
        cert_p12_path: str | Path,
        password: str,
        dest: str | Path,
        *,
        rect: tuple[float, float, float, float] = (340.0, 680.0, 548.0, 748.0),
        reason: str = "Approved & Signed (ISO 32000-1 PAdES)",
    ) -> dict[str, Any]:
        """Sign current PDF using real ISO 32000-1 /adbe.pkcs7.detached /ByteRange CMS signature."""
        res = self.engine.sign_pdf_pades(self.current_page, rect, cert_p12_path, password, dest, reason=reason)
        self._refresh_thumbnails()
        self._render_current_page()
        self.status_left.setText(
            tr(
                f"Đã ký số PAdES /ByteRange: {res['signer']} -> {Path(dest).name}",
                f"Signed PAdES /ByteRange: {res['signer']} -> {Path(dest).name}",
                f"PAdES 서명 완료: {res['signer']} -> {Path(dest).name}",
                lang=self._lang,
            )
        )
        return res

    def verify_pades_byterange(self, path: str | Path) -> dict[str, Any]:
        return self.engine.verify_pades_byterange(path)

    def set_page_labels(self, rules: list[dict[str, Any]]) -> list[dict[str, Any]]:
        out = self.engine.set_page_labels(rules)
        self.set_dirty(True)
        self._render_current_page()
        return out

    def get_page_labels(self) -> list[dict[str, Any]]:
        return self.engine.get_page_labels()

    def sanitize_pdf(self, dest: str | Path, *, linear: bool = False) -> dict[str, Any]:
        res = self.engine.sanitize_pdf(dest, linear=linear)
        self.status_left.setText(
            tr(
                f"Đã làm sạch PDF (xoá {res['removed_annots']} chú thích, {res['removed_attachments']} đính kèm) -> {Path(dest).name}",
                f"Sanitized PDF ({res['removed_annots']} annots, {res['removed_attachments']} attachments removed) -> {Path(dest).name}",
                f"PDF 정리 완료 -> {Path(dest).name}",
                lang=self._lang,
            )
        )
        return res

    def _prompt_sanitize_pdf(self) -> None:
        self._ask_and_write("Save Sanitized PDF", "sanitized.pdf", self.sanitize_pdf)

    def extract_tables(self, page_idx: int | None = None) -> list[dict[str, Any]]:
        return self.engine.extract_tables(page_idx=page_idx)

    def extract_tables_to_csv(self, dest_dir: str | Path) -> list[Path]:
        outs = self.engine.extract_tables_to_csv(dest_dir)
        self.status_left.setText(
            tr(f"Đã trích xuất {len(outs)} bảng sang CSV", f"Extracted {len(outs)} table(s) to CSV", f"표 {len(outs)}개 CSV 추출됨", lang=self._lang)
        )
        return outs

    def _prompt_extract_tables(self) -> None:
        out_dir = QFileDialog.getExistingDirectory(self, tr("Chọn thư mục lưu bảng CSV", "Select Folder for Extracted CSV Tables", "표 CSV 저장 폴더 선택", lang=self._lang))
        if out_dir:
            self.extract_tables_to_csv(out_dir)

    def _prompt_export_docx(self) -> None:
        dest, _ = QFileDialog.getSaveFileName(self, "Export PDF to Word (.docx)", "converted.docx", "Word Document (*.docx)")
        if dest:
            out = self.export_to_docx(dest)
            self.status_left.setText(f"Exported Word -> {out.name}")

    def _prompt_export_png(self) -> None:
        out_dir = QFileDialog.getExistingDirectory(self, "Export PDF Pages as PNG")
        if out_dir:
            outs = self.engine.export_pages_to_images(out_dir, dpi=150, fmt="png")
            self.status_left.setText(f"Exported {len(outs)} PNGs")

    def _prompt_export_txt(self) -> None:
        dest, _ = QFileDialog.getSaveFileName(self, "Export Text", "extracted.txt", "Text Files (*.txt)")
        if dest:
            out = self.engine.export_to_text(dest)
            self.status_left.setText(f"Exported TXT -> {out.name}")

    def _prompt_from_images(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(self, "Select Images to Combine as PDF", "", "Images (*.png *.jpg *.jpeg *.bmp)")
        if not files:
            return
        dest = self._ask_new_file("Save PDF from Images", "images.pdf")
        if dest:
            PdfDocumentEngine.create_from_images(files, dest)
            self.open_document_path(dest)

    # ── Round 22 Pro PDF Wrappers ────────────────────────────────────────

    def run_preflight_audit(self, *, min_print_dpi: float = 150.0) -> dict[str, Any]:
        """Run PDF/A-2b & Print Preflight audit on the open PDF document."""
        res = self.engine.run_preflight_audit(min_print_dpi=min_print_dpi)
        self.status_left.setText(f"Preflight score: {res.get('score', 0)}/100 ({len(res.get('issues') or [])} issue(s))")
        return res

    def _prompt_preflight(self) -> None:
        res = self.run_preflight_audit()
        lines = [
            f"Điểm chuẩn Preflight: {res['score']}/100",
            f"PDF/A-2b Ready: {'Có' if res['pdfa_ready'] else 'Chưa'} | Print Ready: {'Có' if res['print_ready'] else 'Chưa'}",
            f"Phông chữ: {res['font_count']} (chưa nhúng: {len(res['unembedded_fonts'])}) | Ảnh: {res['image_count']} (<150 DPI: {len(res['low_res_images'])})",
        ]
        for it in res.get("issues") or []:
            lines.append(f"- [{it['severity'].upper()}] {it['message']}")
        QMessageBox.information(self, "PDF Preflight — HMS-EPDF", "\n".join(lines))

    def optimize_pdf_images(self, dest: str | Path, *, target_dpi: int = 150, jpeg_quality: int = 75) -> dict[str, Any]:
        """Optimize & downsample embedded PDF raster images."""
        res = self.engine.optimize_pdf_images(dest, target_dpi=target_dpi, jpeg_quality=jpeg_quality)
        self.status_left.setText(f"Optimized {res['images_optimized']} image(s), saved {res['saved_pct']}%")
        return res

    def create_nup_pdf(self, dest: str | Path, *, cols: int = 2, rows: int = 1) -> dict[str, Any]:
        """Generate an N-Up multi-page-per-sheet PDF imposition."""
        res = self.engine.create_nup_pdf(dest, cols=cols, rows=rows)
        self.status_left.setText(f"Created {res['layout']} N-Up PDF ({res['sheet_count']} sheet(s))")
        return res

    def _prompt_nup_pdf(self) -> None:
        dest = self._ask_new_file("Lưu PDF ghép 2-Up", "nup_2x1.pdf")
        if dest:
            self.create_nup_pdf(dest, cols=2, rows=1)

    def standardize_page_sizes(self, dest: str | Path, *, preset: str = "a4", orientation: str = "portrait") -> dict[str, Any]:
        """Normalize all PDF pages to uniform A4/Letter/A5 dimensions."""
        res = self.engine.standardize_page_sizes(dest, preset=preset, orientation=orientation)
        self.status_left.setText(f"Standardized {res['page_count']} page(s) to {res['preset'].upper()}")
        return res

    # ── Round 23 Pro PDF Wrappers ────────────────────────────────────────

    def convert_to_pdfa2b(self, dest: str | Path, *, title: str = "") -> dict[str, Any]:
        """Export PDF/A-2b archival PDF with XMP pdfaid:part=2/B and sRGB OutputIntent."""
        res = self.engine.convert_to_pdfa2b(dest, title=title)
        self.status_left.setText(f"PDF/A-2b export: compliant={res['pdfa_2b_compliant']}")
        return res

    def detect_blank_pages(self, *, white_threshold: int = 245, min_ink_ratio: float = 0.002) -> list[int]:
        return self.engine.detect_blank_pages(white_threshold=white_threshold, min_ink_ratio=min_ink_ratio)

    def remove_blank_pages(self, *, white_threshold: int = 245, min_ink_ratio: float = 0.002) -> list[int]:
        removed = self.engine.remove_blank_pages(white_threshold=white_threshold, min_ink_ratio=min_ink_ratio)
        if removed:
            self.current_page = min(self.current_page, max(0, self.engine.page_count - 1))
            self._refresh_all()
            self.status_left.setText(f"Removed {len(removed)} blank page(s)")
        return removed

    def reorder_pages(self, new_order: list[int]) -> list[int]:
        res = self.engine.reorder_pages(new_order)
        self.current_page = 0
        self._refresh_all()
        return res

    def reverse_pages(self) -> list[int]:
        res = self.engine.reverse_pages()
        self.current_page = 0
        self._refresh_all()
        return res

    def create_visual_diff_pdf(
        self,
        other_pdf_path: str | Path,
        dest: str | Path,
        *,
        dpi: int = 72,
    ) -> dict[str, Any]:
        """Generate pixel-overlay visual comparison PDF against ``other_pdf_path``."""
        res = self.engine.create_visual_diff_pdf(other_pdf_path, dest, dpi=dpi)
        self.status_left.setText(f"Visual Diff: {res['changed_pages']}/{res['compared_pages']} page(s) changed")
        return res

    # ── Round 24 Pro PDF Wrappers ────────────────────────────────────────

    def split_by_bookmarks(self, dest_dir: str | Path) -> list[dict[str, Any]]:
        """Split current PDF at top-level (level-1) bookmarks into separate chapter PDFs."""
        res = self.engine.split_by_bookmarks(dest_dir)
        self.status_left.setText(f"Split by bookmarks -> {len(res)} file(s)")
        return res

    def split_by_max_size_kb(self, dest_dir: str | Path, max_kb: float = 200.0) -> list[dict[str, Any]]:
        """Split current PDF into chunks each capped at ``max_kb`` kilobytes."""
        res = self.engine.split_by_max_size_kb(dest_dir, max_kb=max_kb)
        self.status_left.setText(f"Split by size <= {max_kb:g} KB -> {len(res)} part(s)")
        return res

    def auto_crop_white_margins(
        self,
        pages: list[int] | None = None,
        *,
        padding_pt: float = 12.0,
    ) -> list[dict[str, Any]]:
        """Automatically detect ink bounds and crop white page margins across selected/all pages."""
        res = self.engine.auto_crop_white_margins(pages=pages, padding_pt=padding_pt)
        if res:
            self.set_dirty(True)
            self._refresh_thumbnails()
            self._render_current_page()
            self.status_left.setText(f"Auto-cropped white margins on {len(res)} page(s)")
        return res

    def set_page_transition(
        self,
        style: str = "Fade",
        *,
        duration_sec: float = 0.8,
        advance_sec: float = 0.0,
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        """Apply ISO 32000-1 /Trans full-screen presentation transition to PDF pages."""
        res = self.engine.set_page_transition(style, duration_sec=duration_sec, advance_sec=advance_sec, pages=pages)
        self.set_dirty(True)
        self.status_left.setText(f"PDF Transition: {res['style'] or 'None'} ({res['duration_sec']}s)")
        return res

    def get_page_transitions(self) -> list[dict[str, Any]]:
        return self.engine.get_page_transitions()

    def export_form_data_xfdf(self, dest_path: str | Path) -> dict[str, Any]:
        res = self.engine.export_form_data_xfdf(dest_path)
        self.status_left.setText(f"Exported XFDF form data ({res['field_count']} field(s))")
        return res

    def import_form_data_xfdf(self, xfdf_path: str | Path) -> dict[str, Any]:
        res = self.engine.import_form_data_xfdf(xfdf_path)
        if res.get("updated_count"):
            self.set_dirty(True)
            self._render_current_page()
        self.status_left.setText(f"Imported XFDF ({res['updated_count']} field(s) updated)")
        return res

    def set_initial_view(self, **kwargs: Any) -> dict[str, Any]:
        res = self.engine.set_initial_view(**kwargs)
        self.set_dirty(True)
        self.status_left.setText(f"Initial View: {res['page_mode']} / {res['page_layout']}")
        return res

    def get_initial_view(self) -> dict[str, Any]:
        return self.engine.get_initial_view()

    def stamp_dynamic_header_footer(self, **kwargs: Any) -> dict[str, Any]:
        res = self.engine.stamp_dynamic_header_footer(**kwargs)
        if res.get("pages_stamped"):
            self.set_dirty(True)
            self._refresh_thumbnails()
            self._render_current_page()
            self.status_left.setText(f"Stamped Header/Footer on {res['pages_stamped']} page(s)")
        return res

    def set_accessibility_metadata(self, **kwargs: Any) -> dict[str, Any]:
        res = self.engine.set_accessibility_metadata(**kwargs)
        self.set_dirty(True)
        self.status_left.setText(f"PDF/UA Accessibility Score: {res['score']}%")
        return res

    def audit_accessibility_pdfua(self) -> dict[str, Any]:
        return self.engine.audit_accessibility_pdfua()

    # ── Round 26 Pro PDF Wrappers ────────────────────────────────────────

    def set_page_measurement_scale(self, page_index: int = 0, units_per_pt: float = 25.4 / 72.0, **kwargs: Any) -> dict[str, Any]:
        res = self.engine.set_page_measurement_scale(page_index, units_per_pt, **kwargs)
        self.set_dirty(True)
        self.status_left.setText(f"Scale: {res['scale_label']} ({res['unit_label']})")
        return res

    def add_distance_measurement(self, page_index: int, p1: tuple[float, float], p2: tuple[float, float], **kwargs: Any) -> dict[str, Any]:
        res = self.engine.add_distance_measurement(page_index, p1, p2, **kwargs)
        self.set_dirty(True)
        self._render_current_page()
        self.status_left.setText(f"Measured Distance: {res['label']}")
        return res

    def add_area_measurement(self, page_index: int, points: list[tuple[float, float]], **kwargs: Any) -> dict[str, Any]:
        res = self.engine.add_area_measurement(page_index, points, **kwargs)
        self.set_dirty(True)
        self._render_current_page()
        self.status_left.setText(f"Measured Area: {res['label']}")
        return res

    def list_measurements(self, page_index: int | None = None) -> list[dict[str, Any]]:
        return self.engine.list_measurements(page_index=page_index)

    def add_dynamic_stamp(self, page_index: int, rect: tuple[float, float, float, float], **kwargs: Any) -> dict[str, Any]:
        res = self.engine.add_dynamic_stamp(page_index, rect, **kwargs)
        self.set_dirty(True)
        self._refresh_thumbnails()
        self._render_current_page()
        self.status_left.setText(f"Dynamic Stamp: {res['stamp_type']}")
        return res

    def apply_tiled_diagonal_watermark(self, text: str, **kwargs: Any) -> dict[str, Any]:
        res = self.engine.apply_tiled_diagonal_watermark(text, **kwargs)
        if res.get("pages_stamped"):
            self.set_dirty(True)
            self._refresh_thumbnails()
            self._render_current_page()
            self.status_left.setText(f"Tiled watermark ({res['tiles_drawn']} tiles)")
        return res

    def export_poster_tiles_pdf(self, dest: str | Path, **kwargs: Any) -> dict[str, Any]:
        res = self.engine.export_poster_tiles_pdf(dest, **kwargs)
        self.status_left.setText(f"Poster PDF exported ({res['tile_count']} tiles)")
        return res

    def convert_to_grayscale_pdf(self, dest: str | Path, **kwargs: Any) -> dict[str, Any]:
        res = self.engine.convert_to_grayscale_pdf(dest, **kwargs)
        self.status_left.setText(f"Grayscale PDF exported ({res['page_count']} pages)")
        return res

    # ── Round 27 Pro PDF Wrappers ────────────────────────────────────────

    def export_booklet_pdf(self, dest: str | Path, **kwargs: Any) -> dict[str, Any]:
        res = self.engine.export_booklet_pdf(dest, **kwargs)
        self.status_left.setText(f"Booklet PDF exported ({res['sheet_count']} sheets)")
        return res

    def apply_prepress_boxes_and_marks(self, dest: str | Path, **kwargs: Any) -> dict[str, Any]:
        res = self.engine.apply_prepress_boxes_and_marks(dest, **kwargs)
        self.status_left.setText(f"Prepress PDF exported ({res['pages_processed']} pages)")
        return res

    def audit_links(self) -> dict[str, Any]:
        return self.engine.audit_links()

    def rewrite_uri_links(self, old_prefix: str, new_prefix: str) -> dict[str, Any]:
        res = self.engine.rewrite_uri_links(old_prefix, new_prefix)
        if res.get("rewritten"):
            self.set_dirty(True)
            self.status_left.setText(f"Rewrote {res['rewritten']} URI link(s)")
        return res

    def audit_fonts(self) -> dict[str, Any]:
        return self.engine.audit_fonts()

    # ── Ribbon Command Dispatch ──────────────────────────────────────────

    def _on_ribbon_cmd(self, cmd_id: str) -> None:
        dispatch = {
            "epdf.new": lambda: self._handle_new_template("blank"),
            "epdf.open": self._open_dialog,
            "epdf.save": lambda: self.save_document(),
            "epdf.save_as": self.save_document_as,
            "epdf.fit_width": self.fit_width,
            "epdf.fit_page": self.fit_page,
            "epdf.zoom_in": lambda: self.set_zoom(self.zoom + 0.15),
            "epdf.zoom_out": lambda: self.set_zoom(self.zoom - 0.15),
            "epdf.dark_read": self.toggle_dark_reading,
            "epdf.find": self._show_search_bar,
            "epdf.prev_page": lambda: self.go_to_page(self.current_page - 1),
            "epdf.next_page": lambda: self.go_to_page(self.current_page + 1),
            "epdf.facing_view": self.toggle_facing_view,
            "epdf.tool_select": lambda: self.set_tool_mode("select"),
            "epdf.tool_highlight": lambda: self.set_tool_mode("highlight"),
            "epdf.tool_underline": lambda: self.set_tool_mode("underline"),
            "epdf.tool_strike": lambda: self.set_tool_mode("strikeout"),
            "epdf.tool_note": lambda: self.set_tool_mode("note"),
            "epdf.tool_freetext": lambda: self.set_tool_mode("freetext"),
            "epdf.tool_rect": lambda: self.set_tool_mode("rect"),
            "epdf.tool_ink": lambda: self.set_tool_mode("ink"),
            "epdf.tool_sign": lambda: self.set_tool_mode("sign"),
            "epdf.del_annot": self._delete_selected_annotation,
            "epdf.export_comments": self._prompt_export_comments,
            "epdf.compare_pdf": self._prompt_compare_pdf,
            "epdf.rot_ccw": lambda: self.rotate_current_page(-90),
            "epdf.rot_cw": lambda: self.rotate_current_page(90),
            "epdf.page_up": lambda: self.move_current_page(-1),
            "epdf.page_down": lambda: self.move_current_page(1),
            "epdf.add_blank": self.insert_blank_after_current,
            "epdf.add_img_page": self._prompt_insert_image_page,
            "epdf.del_page": self.delete_current_page,
            "epdf.add_bookmark": self._prompt_add_bookmark,
            "epdf.auto_bookmarks": self.auto_generate_bookmarks,
            "epdf.merge": self._prompt_merge_pdf,
            "epdf.extract": self._prompt_extract_pages,
            "epdf.split": self._prompt_split_pdf,
            "epdf.crop_page": self._prompt_crop_page,
            "epdf.bates": self._prompt_bates,
            "epdf.watermark": self._prompt_watermark,
            "epdf.header_footer": self._prompt_header_footer,
            "epdf.meta": self._prompt_metadata,
            "epdf.tool_redact": lambda: self.set_tool_mode("redact"),
            "epdf.encrypt": self._prompt_encrypt,
            "epdf.decrypt": self._prompt_decrypt,
            "epdf.flatten": self._prompt_flatten_pdf,
            "epdf.search_redact": self._prompt_search_redact,
            "epdf.form_fields": self._prompt_form_fields,
            "epdf.crypto_sign": self._prompt_crypto_sign,
            "epdf.verify_sig": self._prompt_verify_sig,
            "epdf.compress": self._prompt_compress,
            "epdf.sanitize": self._prompt_sanitize_pdf,
            "epdf.preflight": self._prompt_preflight,
            "epdf.to_docx": self._prompt_export_docx,
            "epdf.to_png": self._prompt_export_png,
            "epdf.to_txt": self._prompt_export_txt,
            "epdf.extract_images": self._prompt_extract_images,
            "epdf.extract_tables": self._prompt_extract_tables,
            "epdf.from_images": self._prompt_from_images,
            "epdf.ocr_page": self._prompt_ocr_page,
            "epdf.ocr_all": self._ocr_all_pages,
            "epdf.sign_pfx": self._prompt_sign_pfx,
            "epdf.attachments": self._prompt_attachments,
            "epdf.layers": self._prompt_layers,
            "epdf.nup": self._prompt_nup_pdf,
            "epdf.print": self.print_document,
        }
        fn = dispatch.get(cmd_id)
        if fn is not None:
            self._run(fn)

    # ── Round 28 Acrobat Pro Parity Wrappers ──

    def scan_pii_candidates(self, pages: list[int] | None = None) -> list[dict[str, Any]]:
        return self.engine.scan_pii_candidates(pages=pages)

    def redact_pii_patterns(
        self,
        *,
        categories: list[str] | None = None,
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        res = self.engine.redact_pii_patterns(categories=categories, pages=pages)
        if res.get("redacted_hits"):
            self.set_dirty(True)
            self._refresh_all()
        return res

    def inspect_page_geometry_boxes(self, page_idx: int | None = None) -> dict[str, Any]:
        idx = self.current_page if page_idx is None else int(page_idx)
        return self.engine.inspect_page_geometry_boxes(idx)

    def reset_page_crop_to_media(self, pages: list[int] | None = None) -> int:
        cnt = self.engine.reset_page_crop_to_media(pages=pages)
        if cnt:
            self.set_dirty(True)
            self._refresh_all()
        return cnt

    def export_bookmarks_json(self) -> list[dict[str, Any]]:
        return self.engine.export_bookmarks_json()

    def import_bookmarks_json(self, items: list[dict[str, Any]]) -> int:
        cnt = self.engine.import_bookmarks_json(items)
        if cnt:
            self.set_dirty(True)
            self._refresh_bookmarks()
        return cnt

    def audit_bookmark_destinations(self) -> dict[str, Any]:
        return self.engine.audit_bookmark_destinations()

    def extract_document_outline_structure(self) -> dict[str, Any]:
        return self.engine.extract_document_outline_structure()

    # ── Round 29 Acrobat Pro Parity Wrappers ──

    def export_annotations_xfdf(self, dest: str | Path) -> dict[str, Any]:
        return self.engine.export_annotations_xfdf(dest)

    def import_annotations_xfdf(self, src: str | Path) -> dict[str, Any]:
        res = self.engine.import_annotations_xfdf(src)
        if res.get("imported"):
            self.set_dirty(True)
            self._refresh_all()
        return res

    def build_word_concordance_index(
        self,
        *,
        min_word_len: int = 4,
        top_n: int = 50,
        stopwords: set[str] | None = None,
    ) -> dict[str, Any]:
        return self.engine.build_word_concordance_index(min_word_len=min_word_len, top_n=top_n, stopwords=stopwords)

    def audit_image_dpi_and_colorspace(self, *, min_dpi: float = 150.0) -> dict[str, Any]:
        return self.engine.audit_image_dpi_and_colorspace(min_dpi=min_dpi)

    def generate_structured_diff_report(
        self,
        other_path: str | Path,
        dest_html: str | Path | None = None,
    ) -> dict[str, Any]:
        return self.engine.generate_structured_diff_report(other_path, dest_html=dest_html)

    # ── Round 30 Acrobat Pro Parity Wrappers ──

    def extract_hyperlinks_and_audit(self) -> dict[str, Any]:
        return self.engine.extract_hyperlinks_and_audit()

    def embed_xmp_custom_metadata(
        self,
        namespace_prefix: str,
        namespace_uri: str,
        properties: dict[str, str],
    ) -> dict[str, Any]:
        res = self.engine.embed_xmp_custom_metadata(namespace_prefix, namespace_uri, properties)
        self.set_dirty(True)
        return res

    def extract_xmp_custom_metadata(self, namespace_uri: str = "") -> dict[str, Any]:
        return self.engine.extract_xmp_custom_metadata(namespace_uri=namespace_uri)

    def export_accessible_html(self, dest: str | Path, *, title: str = "") -> dict[str, Any]:
        return self.engine.export_accessible_html(dest, title=title)

    def stamp_qr_verification_badge(
        self,
        page_idx: int,
        payload_text: str,
        *,
        corner: str = "bottom_right",
        size_pt: float = 76.0,
        caption: str = "Scan to Verify",
    ) -> dict[str, Any]:
        res = self.engine.stamp_qr_verification_badge(
            page_idx,
            payload_text,
            corner=corner,
            size_pt=size_pt,
            caption=caption,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    # ── Round 31 Acrobat Pro Parity Wrappers ──

    def add_named_destination(self, page_idx: int, name: str, y_pt: float = 0.0) -> dict[str, Any]:
        res = self.engine.add_named_destination(page_idx, name, y_pt=y_pt)
        self.set_dirty(True)
        return res

    def list_named_destinations(self) -> list[dict[str, Any]]:
        return self.engine.list_named_destinations()

    def audit_javascript_and_actions(self) -> dict[str, Any]:
        return self.engine.audit_javascript_and_actions()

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
        res = self.engine.stamp_diagonal_tiled_watermark(
            text,
            opacity=opacity,
            angle_deg=angle_deg,
            spacing_pt=spacing_pt,
            color_rgb=color_rgb,
            fontsize=fontsize,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    def export_pdf_to_markdown(self, dest_md: str | Path, *, include_page_breaks: bool = True) -> dict[str, Any]:
        return self.engine.export_pdf_to_markdown(dest_md, include_page_breaks=include_page_breaks)

    # ── Round 32 Acrobat Pro Parity Wrappers ──

    def export_contact_sheet_pdf(
        self,
        dest_pdf: str | Path,
        *,
        cols: int = 3,
        rows: int = 3,
        margin_pt: float = 24.0,
        show_labels: bool = True,
    ) -> dict[str, Any]:
        return self.engine.export_contact_sheet_pdf(
            dest_pdf, cols=cols, rows=rows, margin_pt=margin_pt, show_labels=show_labels
        )

    def audit_fonts_and_embedding(self) -> dict[str, Any]:
        return self.engine.audit_fonts_and_embedding()

    def export_detected_tables_csv(self, out_dir: str | Path) -> dict[str, Any]:
        return self.engine.export_detected_tables_csv(out_dir)

    def split_pdf_by_max_size_mb(
        self,
        out_dir: str | Path,
        max_mb: float = 1.0,
        *,
        prefix: str = "part",
    ) -> dict[str, Any]:
        return self.engine.split_pdf_by_max_size_mb(out_dir, max_mb=max_mb, prefix=prefix)

    # ── Round 33 Acrobat Pro Parity Wrappers ──

    def compare_pdf_text_diff(self, other_pdf: str | Path) -> dict[str, Any]:
        return self.engine.compare_pdf_text_diff(other_pdf)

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
        res = self.engine.insert_header_footer_stamps(
            left_header=left_header,
            center_header=center_header,
            right_header=right_header,
            left_footer=left_footer,
            center_footer=center_footer,
            right_footer=right_footer,
            fontsize=fontsize,
            margin_pt=margin_pt,
            color_rgb=color_rgb,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    def extract_embedded_images(
        self,
        out_dir: str | Path,
        *,
        min_width: int = 16,
        min_height: int = 16,
    ) -> dict[str, Any]:
        return self.engine.extract_embedded_images(out_dir, min_width=min_width, min_height=min_height)

    def audit_pdf_accessibility_wcag(self) -> dict[str, Any]:
        return self.engine.audit_pdf_accessibility_wcag()

    # ── Round 34 Acrobat Pro Parity Wrappers ──

    def embed_file_attachment(
        self,
        file_path: str | Path,
        *,
        name: str = "",
        desc: str = "",
    ) -> dict[str, Any]:
        res = self.engine.embed_file_attachment(file_path, name=name, desc=desc)
        self.set_dirty(True)
        self._refresh_all()
        return res

    def list_and_extract_attachments(
        self,
        out_dir: str | Path | None = None,
    ) -> dict[str, Any]:
        return self.engine.list_and_extract_attachments(out_dir=out_dir)

    def set_page_labels_numbering(self, rules: list[dict[str, Any]]) -> dict[str, Any]:
        res = self.engine.set_page_labels_numbering(rules)
        self.set_dirty(True)
        self._refresh_all()
        return res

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
    ) -> dict[str, Any]:
        res = self.engine.insert_bates_numbering_range(
            prefix=prefix,
            start_number=start_number,
            digits=digits,
            suffix=suffix,
            position=position,
            fontsize=fontsize,
            margin_pt=margin_pt,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    def crop_pages_margins(
        self,
        *,
        left_pt: float = 0.0,
        top_pt: float = 0.0,
        right_pt: float = 0.0,
        bottom_pt: float = 0.0,
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        res = self.engine.crop_pages_margins(
            left_pt=left_pt,
            top_pt=top_pt,
            right_pt=right_pt,
            bottom_pt=bottom_pt,
            pages=pages,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    # ── Round 35 Acrobat Parity Wrappers ──

    def add_qr_verification_stamp(
        self,
        data_text: str,
        *,
        page_idx: int = 0,
        position: str = "top_right",
        size_pt: float = 72.0,
        label: str = "VERIFY",
    ) -> dict[str, Any]:
        res = self.engine.add_qr_verification_stamp(
            data_text,
            page_idx=page_idx,
            position=position,
            size_pt=size_pt,
            label=label,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    def export_pdf_to_word_markdown_outline(self, dest_md: str | Path) -> dict[str, Any]:
        return self.engine.export_pdf_to_word_markdown_outline(dest_md)

    def sanitize_remove_pdf_metadata_and_scripts(self) -> dict[str, Any]:
        res = self.engine.sanitize_remove_pdf_metadata_and_scripts()
        self.set_dirty(True)
        self._refresh_all()
        return res

    def reorder_and_duplicate_pages(self, page_sequence: list[int]) -> dict[str, Any]:
        res = self.engine.reorder_and_duplicate_pages(page_sequence)
        self.set_dirty(True)
        self._refresh_all()
        return res

    # ── Round 36 Acrobat Pro Parity Wrappers ──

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
        res = self.engine.add_signature_block_and_approval_box(
            signer_name,
            signer_title=signer_title,
            organization=organization,
            status_label=status_label,
            timestamp_utc=timestamp_utc,
            page_idx=page_idx,
            position=position,
            width_pt=width_pt,
            height_pt=height_pt,
            margin_pt=margin_pt,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    def extract_document_bookmarks_and_toc_json(self, dest_json: str | Path | None = None) -> dict[str, Any]:
        return self.engine.extract_document_bookmarks_and_toc_json(dest_json=dest_json)

    def overlay_grid_and_measurement_ruler(
        self,
        *,
        page_idx: int = 0,
        step_pt: float = 36.0,
        show_rulers: bool = True,
    ) -> dict[str, Any]:
        res = self.engine.overlay_grid_and_measurement_ruler(
            page_idx=page_idx,
            step_pt=step_pt,
            show_rulers=show_rulers,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    def split_pdf_by_bookmarks_or_ranges(
        self,
        out_dir: str | Path,
        *,
        ranges: list[tuple[int, int, str]] | None = None,
        bookmark_level: int = 1,
    ) -> dict[str, Any]:
        return self.engine.split_pdf_by_bookmarks_or_ranges(
            out_dir,
            ranges=ranges,
            bookmark_level=bookmark_level,
        )

    # ── Round 37 Acrobat Pro Parity Wrappers ──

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
        res = self.engine.add_callout_annotation_bubble(
            title,
            body,
            anchor_xy=anchor_xy,
            box_xy=box_xy,
            width_pt=width_pt,
            height_pt=height_pt,
            badge=badge,
            accent_rgb=accent_rgb,
            page_idx=page_idx,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    def extract_pdf_links_and_audit_urls(self) -> dict[str, Any]:
        return self.engine.extract_pdf_links_and_audit_urls()

    def merge_and_interleave_duplex_pdfs(
        self,
        odd_pdf_path: str | Path,
        even_pdf_path: str | Path,
        dest_pdf: str | Path,
        *,
        reverse_even: bool = True,
    ) -> dict[str, Any]:
        return self.engine.merge_and_interleave_duplex_pdfs(
            odd_pdf_path,
            even_pdf_path,
            dest_pdf,
            reverse_even=reverse_even,
        )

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
        res = self.engine.add_margin_line_numbers_and_stamp(
            start_number=start_number,
            step=step,
            line_height_pt=line_height_pt,
            top_margin_pt=top_margin_pt,
            bottom_margin_pt=bottom_margin_pt,
            left_x_pt=left_x_pt,
            stamp_text=stamp_text,
            pages=pages,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    # ── Round 38 Acrobat Pro Parity Wrappers ──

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
        res = self.engine.add_sticky_note_comment_thread(
            author,
            comment,
            replies=replies,
            xy=xy,
            card_width_pt=card_width_pt,
            badge=badge,
            accent_rgb=accent_rgb,
            page_idx=page_idx,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    def flatten_annotations_and_form_widgets(
        self,
        *,
        pages: list[int] | None = None,
        bake_widgets: bool = True,
        bake_annots: bool = True,
    ) -> dict[str, Any]:
        res = self.engine.flatten_annotations_and_form_widgets(
            pages=pages,
            bake_widgets=bake_widgets,
            bake_annots=bake_annots,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    def compute_pdf_font_embedding_and_subset_audit(self) -> dict[str, Any]:
        return self.engine.compute_pdf_font_embedding_and_subset_audit()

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
        return self.engine.build_contact_sheet_thumbnail_pdf(
            dest_pdf,
            cols=cols,
            rows=rows,
            margin_pt=margin_pt,
            gutter_pt=gutter_pt,
            header_title=header_title,
            page_size=page_size,
        )

    # ── Round 39 Acrobat Pro Parity Wrappers ──

    def apply_permanent_text_redaction_boxes(
        self,
        patterns: list[str],
        *,
        fill_rgb: tuple[float, float, float] = (0.06, 0.09, 0.14),
        overlay_text: str = "REDACTED",
        text_rgb: tuple[float, float, float] = (1.0, 1.0, 1.0),
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        res = self.engine.apply_permanent_text_redaction_boxes(
            patterns,
            fill_rgb=fill_rgb,
            overlay_text=overlay_text,
            text_rgb=text_rgb,
            pages=pages,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    def audit_pdfa_preflight_compliance(self, *, profile: str = "PDF/A-2b") -> dict[str, Any]:
        return self.engine.audit_pdfa_preflight_compliance(profile=profile)

    def export_saddle_stitch_booklet_pdf(
        self,
        dest_pdf: str | Path,
        *,
        sheet_size: tuple[float, float] = (842.0, 595.0),
        margin_pt: float = 24.0,
        draw_fold_line: bool = True,
    ) -> dict[str, Any]:
        return self.engine.export_saddle_stitch_booklet_pdf(
            dest_pdf,
            sheet_size=sheet_size,
            margin_pt=margin_pt,
            draw_fold_line=draw_fold_line,
        )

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
        res = self.engine.stamp_clean_header_footer_with_bates(
            header_left=header_left,
            header_right=header_right,
            footer_left=footer_left,
            bates_prefix=bates_prefix,
            bates_start=bates_start,
            bates_digits=bates_digits,
            band_height_pt=band_height_pt,
            pages=pages,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    # ── Round 40 Acrobat Pro Parity Wrappers ──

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
        res = self.engine.insert_signature_appearance_block_and_hash_seal(
            page_idx=page_idx,
            rect=rect,
            signer=signer,
            title=title,
            reason=reason,
            location=location,
            timestamp_utc=timestamp_utc,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    def extract_structured_tables_to_csv_and_json(
        self,
        dest_csv: str | Path,
        dest_json: str | Path,
        *,
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        return self.engine.extract_structured_tables_to_csv_and_json(dest_csv, dest_json, pages=pages)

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
        return self.engine.apply_n_up_handout_imposition_pdf(
            dest_pdf,
            cols=cols,
            rows=rows,
            page_size=page_size,
            margin_pt=margin_pt,
            gutter_pt=gutter_pt,
            include_notes_lines=include_notes_lines,
            header_title=header_title,
        )

    def inspect_pdf_links_bookmarks_and_broken_targets(self) -> dict[str, Any]:
        return self.engine.inspect_pdf_links_bookmarks_and_broken_targets()

    # ── Round 41 Acrobat Pro Parity Wrappers ──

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
        return self.engine.apply_poster_tiling_split_pdf(
            dest_pdf,
            page_idx=page_idx,
            tile_cols=tile_cols,
            tile_rows=tile_rows,
            overlap_pt=overlap_pt,
            add_cut_marks=add_cut_marks,
        )

    def add_pdf_portfolio_embedded_attachments_and_manifest(
        self,
        attachments: list[dict[str, Any]] | list[tuple[str, bytes, str]],
        *,
        dest_pdf: str | Path | None = None,
    ) -> dict[str, Any]:
        res = self.engine.add_pdf_portfolio_embedded_attachments_and_manifest(
            attachments,
            dest_pdf=dest_pdf,
        )
        self.set_dirty(True)
        self._refresh_all()
        return res

    def convert_pdf_pages_to_grayscale_print_optimized(
        self,
        dest_pdf: str | Path,
        *,
        dpi: int = 150,
    ) -> dict[str, Any]:
        return self.engine.convert_pdf_pages_to_grayscale_print_optimized(dest_pdf, dpi=dpi)

    def audit_pdf_fonts_embedding_and_page_boxes(self) -> dict[str, Any]:
        return self.engine.audit_pdf_fonts_embedding_and_page_boxes()

    def extract_pdf_images_to_folder_with_dpi_manifest(
        self,
        dest_dir: str | Path,
        *,
        min_dpi_warning: float = 150.0,
    ) -> dict[str, Any]:
        return self.engine.extract_pdf_images_to_folder_with_dpi_manifest(
            dest_dir,
            min_dpi_warning=min_dpi_warning,
        )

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
        res = self.engine.apply_pdf_crop_box_margins_and_trim_box(
            left_pt=left_pt,
            top_pt=top_pt,
            right_pt=right_pt,
            bottom_pt=bottom_pt,
            trim_inset_pt=trim_inset_pt,
            page_indices=page_indices,
        )
        self._render_current_page()
        self.set_dirty(True)
        return res

    def create_pdf_toc_cover_index_page(
        self,
        *,
        cover_title: str = "HMS Document Table of Contents",
        subtitle: str = "Automated Section Index & Page Directory",
        entries: list[tuple[str, int]] | None = None,
    ) -> dict[str, Any]:
        res = self.engine.create_pdf_toc_cover_index_page(
            cover_title=cover_title,
            subtitle=subtitle,
            entries=entries,
        )
        self._page_idx = 0
        self._refresh_thumbnails()
        self._render_current_page()
        self.set_dirty(True)
        return res

    def audit_pdf_color_spaces_and_ink_coverage_stats(
        self,
        *,
        sample_dpi: int = 72,
        tac_limit_pct: float = 300.0,
    ) -> dict[str, Any]:
        return self.engine.audit_pdf_color_spaces_and_ink_coverage_stats(
            sample_dpi=sample_dpi,
            tac_limit_pct=tac_limit_pct,
        )

    # ── Round 43 Acrobat Pro Parity Wrappers ──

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
        res = self.engine.insert_pdf_bates_numbering_stamps(
            prefix=prefix,
            suffix=suffix,
            start_number=start_number,
            digits=digits,
            position=position,
            font_size_pt=font_size_pt,
            color_rgb=color_rgb,
            draw_badge_box=draw_badge_box,
            pages=pages,
        )
        self._refresh_thumbnails()
        self._render_current_page()
        self.set_dirty(True)
        return res

    def linearize_and_sanitize_pdf_metadata_privacy(
        self,
        dest_pdf: str | Path,
        *,
        keep_title: str = "",
        strip_annotations: bool = False,
        strip_xml_metadata: bool = True,
    ) -> dict[str, Any]:
        return self.engine.linearize_and_sanitize_pdf_metadata_privacy(
            dest_pdf,
            keep_title=keep_title,
            strip_annotations=strip_annotations,
            strip_xml_metadata=strip_xml_metadata,
        )

    def compare_two_pdf_documents_visual_and_text_diff(
        self,
        other_pdf_path: str | Path,
        *,
        dpi: int = 72,
        pixel_threshold: int = 18,
    ) -> dict[str, Any]:
        return self.engine.compare_two_pdf_documents_visual_and_text_diff(
            other_pdf_path,
            dpi=dpi,
            pixel_threshold=pixel_threshold,
        )

    def split_pdf_by_top_level_bookmarks_to_folder(self, dest_dir: str | Path) -> dict[str, Any]:
        return self.engine.split_pdf_by_top_level_bookmarks_to_folder(dest_dir)

    # ── Round 44 Acrobat Pro Parity Wrappers ──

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
        res = self.engine.apply_dynamic_diagonal_text_watermark_all_pages(
            text,
            angle_deg=angle_deg,
            font_size_pt=font_size_pt,
            color_rgb=color_rgb,
            opacity=opacity,
            pages=pages,
            repeat_grid=repeat_grid,
        )
        self._refresh_thumbnails()
        self._render_current_page()
        self.set_dirty(True)
        return res

    def insert_interactive_acroform_signature_and_text_fields(
        self,
        *,
        page_index: int = 0,
        form_title: str = "HMS EXECUTIVE APPROVAL & DIGITAL SIGNATURE FORM",
        signer_name: str = "Director of Engineering",
        fields: list[dict[str, Any]] | None = None,
        signature_rect: tuple[float, float, float, float] | None = None,
    ) -> dict[str, Any]:
        res = self.engine.insert_interactive_acroform_signature_and_text_fields(
            page_index=page_index,
            form_title=form_title,
            signer_name=signer_name,
            fields=fields,
            signature_rect=signature_rect,
        )
        self._page_idx = int(res.get("page_index", 0))
        self._refresh_thumbnails()
        self._render_current_page()
        self.set_dirty(True)
        return res

    def optimize_pdf_compress_embedded_images_and_report_savings(
        self,
        dest_pdf: str | Path,
        *,
        jpeg_quality: int = 68,
        max_image_dim: int = 1600,
        garbage: int = 4,
    ) -> dict[str, Any]:
        return self.engine.optimize_pdf_compress_embedded_images_and_report_savings(
            dest_pdf,
            jpeg_quality=jpeg_quality,
            max_image_dim=max_image_dim,
            garbage=garbage,
        )

    def extract_pdf_outline_bookmarks_and_page_labels_json(
        self,
        *,
        dest_json: str | Path | None = None,
    ) -> dict[str, Any]:
        return self.engine.extract_pdf_outline_bookmarks_and_page_labels_json(dest_json=dest_json)

    # ── Round 45 PDF Production & Security Wrappers ──

    def apply_redaction_burn_in_boxes_and_audit_removed_text(
        self,
        target_terms: list[str],
        *,
        page_indices: list[int] | None = None,
        fill_rgb: tuple[float, float, float] = (0.06, 0.08, 0.12),
        text_color_rgb: tuple[float, float, float] = (1.0, 1.0, 1.0),
        overlay_code: str = "REDACTED [PII]",
    ) -> dict[str, Any]:
        res = self.engine.apply_redaction_burn_in_boxes_and_audit_removed_text(
            target_terms,
            page_indices=page_indices,
            fill_rgb=fill_rgb,
            text_color_rgb=text_color_rgb,
            overlay_code=overlay_code,
        )
        self._refresh_thumbnails()
        self._render_current_page()
        self.set_dirty(True)
        return res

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
        res = self.engine.add_pdf_header_footer_and_page_number_stamps(
            header_left=header_left,
            header_right=header_right,
            footer_left=footer_left,
            page_num_fmt=page_num_fmt,
            font_size_pt=font_size_pt,
            accent_rgb=accent_rgb,
            pages=pages,
        )
        self._refresh_thumbnails()
        self._render_current_page()
        self.set_dirty(True)
        return res

    def convert_pdf_pages_to_grayscale_print_proof(
        self,
        dest_pdf: str | Path,
        *,
        dpi: int = 144,
        pages: list[int] | None = None,
    ) -> dict[str, Any]:
        return self.engine.convert_pdf_pages_to_grayscale_print_proof(
            dest_pdf,
            dpi=dpi,
            pages=pages,
        )

    def generate_pdf_clickable_table_of_contents_cover_page(
        self,
        *,
        title: str = "TABLE OF CONTENTS",
        subtitle: str = "HMS-EPDF Interactive Document Navigation",
        entries: list[dict[str, Any]] | None = None,
    ) -> dict[str, Any]:
        res = self.engine.generate_pdf_clickable_table_of_contents_cover_page(
            title=title,
            subtitle=subtitle,
            entries=entries,
        )
        self._page_idx = 0
        self._refresh_thumbnails()
        self._render_current_page()
        self.set_dirty(True)
        return res

    def on_window_closed(self) -> None:
        self.engine.close()
