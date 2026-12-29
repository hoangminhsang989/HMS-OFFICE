"""HMS-PPOINT main application (Microsoft PowerPoint replacement)."""

from __future__ import annotations

import base64
import copy
import json
from pathlib import Path
import time
from collections.abc import Callable
from typing import Any
import uuid

from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QPoint, QRectF, QSize, Qt, Signal
from PySide6.QtGui import QColor, QFont, QIcon, QImage, QKeyEvent, QKeySequence, QPainter, QPageLayout, QPageSize, QPen, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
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
    QPlainTextEdit,
    QPushButton,
    QSpinBox,
    QSplitter,
    QStackedWidget,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

import hms_office_core
from hms_office.common.backstage import BackstageTemplateDef
from hms_office.common.base_window import OfficeAppMainWindow, scroll_side_panel
from hms_office.common.i18n import get_suite_language, tr
from hms_office.common.printing import DrawnPages, PrintPages, sheet_layout, without_margins
from hms_office.common.ribbon import RibbonCommandDef, RibbonGroupDef, RibbonTabDef
from hms_office.common.ribbon_helpers import mount_group_top_combos
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.common.safe_files import atomic_path
from hms_office.common.theme import ui_font
from hms_office.ppoint import extras
from hms_office.ppoint.canvas import SlideCanvasWidget, SlideShowWindow, paint_slide, render_slide_thumbnail_b64, slide_pages, takes_text
from hms_office.ppoint.extras import PPointExtras
from hms_office.ppoint.slide_look import share_looks


def _luminance(color: str) -> float:
    c = QColor(color)
    parts = (v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4 for v in (c.redF(), c.greenF(), c.blueF()))
    return sum(w * v for w, v in zip((0.2126, 0.7152, 0.0722), parts))


def _is_dark(bg_color: str) -> bool:
    """Whether white text is easier to read on it than black text."""
    return QColor(bg_color).isValid() and _luminance(bg_color) < 0.179


def _text_color(bg_color: str) -> str:
    return "#F8FAFC" if _is_dark(bg_color) else "#1F1F1F"


def _keep_text_readable(slide: dict[str, Any]) -> None:
    """Give text without a fill of its own another colour if it can hardly be seen on the new background."""
    bg = str(slide.get("bg_color") or "#FFFFFF")
    for el in slide.get("elements") or []:
        if not takes_text(el) or el.get("fill_color") or el.get("fill_image_name") or el.get("fill_pattern"):
            continue
        now = str(el.get("text_color") or "#1F1F1F")
        light, dark = sorted((_luminance(now), _luminance(bg)), reverse=True)
        if (light + 0.05) / (dark + 0.05) < 2.5:
            el["text_color"] = _text_color(bg)


class _DeckTextEdit(QPlainTextEdit):
    """Text that belongs to the presentation: undo is that of the presentation, not one of its own."""

    undo_requested = Signal()
    redo_requested = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setUndoRedoEnabled(False)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.matches(QKeySequence.StandardKey.Undo):
            self.undo_requested.emit()
        elif event.matches(QKeySequence.StandardKey.Redo):
            self.redo_requested.emit()
        else:
            super().keyPressEvent(event)


def _new_slide(layout: str = "content", bg_color: str = "#FFFFFF") -> dict[str, Any]:
    fg = _text_color(bg_color)
    accent = "#FB923C" if _is_dark(bg_color) else "#C43E1C"
    if layout == "title":
        return {
            "bg_color": bg_color,
            "layout_type": "title",
            "transition": "",
            "transition_ms": 500,
            "notes": "",
            "elements": [
                {
                    "id": f"el_{uuid.uuid4().hex[:6]}",
                    "kind": "textbox",
                    "x_pt": 70.0,
                    "y_pt": 150.0,
                    "w_pt": 820.0,
                    "h_pt": 95.0,
                    "text": "Tiêu đề Bài Thuyết Trình",
                    "font_family": "Calibri",
                    "font_size_pt": 38.0,
                    "bold": True,
                    "italic": False,
                    "text_color": accent,
                    "align": "center",
                    "fill_color": "",
                    "stroke_color": "",
                    "stroke_pt": 1.2,
                },
                {
                    "id": f"el_{uuid.uuid4().hex[:6]}",
                    "kind": "textbox",
                    "x_pt": 130.0,
                    "y_pt": 265.0,
                    "w_pt": 700.0,
                    "h_pt": 60.0,
                    "text": "Tạo bằng HMS-ESHOW",
                    "font_family": "Calibri",
                    "font_size_pt": 20.0,
                    "bold": False,
                    "italic": False,
                    "text_color": fg,
                    "align": "center",
                    "fill_color": "",
                    "stroke_color": "",
                    "stroke_pt": 1.2,
                },
            ],
        }
    if layout == "blank":
        return {"bg_color": bg_color, "layout_type": "blank", "transition": "", "transition_ms": 500, "notes": "", "elements": []}
    if layout == "section":
        return {
            "bg_color": bg_color,
            "layout_type": "section",
            "transition": "",
            "transition_ms": 500,
            "notes": "",
            "elements": [
                {
                    "id": f"el_{uuid.uuid4().hex[:6]}",
                    "kind": "textbox",
                    "x_pt": 70.0,
                    "y_pt": 180.0,
                    "w_pt": 820.0,
                    "h_pt": 90.0,
                    "text": "Đầu trang Phần mới",
                    "font_family": "Calibri",
                    "font_size_pt": 36.0,
                    "bold": True,
                    "italic": False,
                    "text_color": accent,
                    "align": "left",
                    "fill_color": "",
                    "stroke_color": "",
                    "stroke_pt": 1.2,
                },
            ],
        }
    if layout == "title_only":
        return {
            "bg_color": bg_color,
            "layout_type": "title_only",
            "transition": "",
            "transition_ms": 500,
            "notes": "",
            "elements": [
                {
                    "id": f"el_{uuid.uuid4().hex[:6]}",
                    "kind": "textbox",
                    "x_pt": 56.0,
                    "y_pt": 36.0,
                    "w_pt": 848.0,
                    "h_pt": 70.0,
                    "text": "Tiêu đề Trang chiếu",
                    "font_family": "Calibri",
                    "font_size_pt": 30.0,
                    "bold": True,
                    "italic": False,
                    "text_color": accent,
                    "align": "left",
                    "fill_color": "",
                    "stroke_color": "",
                    "stroke_pt": 1.2,
                },
            ],
        }
    if layout == "two_col":
        return {
            "bg_color": bg_color,
            "layout_type": "two_col",
            "transition": "",
            "transition_ms": 500,
            "notes": "",
            "elements": [
                {
                    "id": f"el_{uuid.uuid4().hex[:6]}",
                    "kind": "textbox",
                    "x_pt": 55.0,
                    "y_pt": 36.0,
                    "w_pt": 850.0,
                    "h_pt": 68.0,
                    "text": "So sánh Hai Cột Nội Dung",
                    "font_family": "Calibri",
                    "font_size_pt": 28.0,
                    "bold": True,
                    "italic": False,
                    "text_color": accent,
                    "align": "left",
                    "fill_color": "",
                    "stroke_color": "",
                    "stroke_pt": 1.2,
                },
                {
                    "id": f"el_{uuid.uuid4().hex[:6]}",
                    "kind": "textbox",
                    "x_pt": 55.0,
                    "y_pt": 122.0,
                    "w_pt": 405.0,
                    "h_pt": 360.0,
                    "text": "• Cột trái: Điểm mạnh\n• Số liệu thực tế\n• Lộ trình triển khai",
                    "font_family": "Calibri",
                    "font_size_pt": 18.0,
                    "bold": False,
                    "italic": False,
                    "text_color": fg,
                    "align": "left",
                    "fill_color": "",
                    "stroke_color": "",
                    "stroke_pt": 1.2,
                },
                {
                    "id": f"el_{uuid.uuid4().hex[:6]}",
                    "kind": "textbox",
                    "x_pt": 495.0,
                    "y_pt": 122.0,
                    "w_pt": 405.0,
                    "h_pt": 360.0,
                    "text": "• Cột phải: Kết quả\n• Chỉ tiêu hoàn thành\n• Đề xuất tiếp theo",
                    "font_family": "Calibri",
                    "font_size_pt": 18.0,
                    "bold": False,
                    "italic": False,
                    "text_color": fg,
                    "align": "left",
                    "fill_color": "",
                    "stroke_color": "",
                    "stroke_pt": 1.2,
                },
            ],
        }
    return {
        "bg_color": bg_color,
        "layout_type": "content",
        "transition": "",
        "transition_ms": 500,
        "notes": "",
        "elements": [
            {
                "id": f"el_{uuid.uuid4().hex[:6]}",
                "kind": "textbox",
                "x_pt": 56.0,
                "y_pt": 36.0,
                "w_pt": 848.0,
                "h_pt": 65.0,
                "text": "Tiêu đề Slide",
                "font_family": "Calibri",
                "font_size_pt": 28.0,
                "bold": True,
                "italic": False,
                "text_color": accent,
                "align": "left",
                "fill_color": "",
                "stroke_color": "",
                "stroke_pt": 1.2,
            },
            {
                "id": f"el_{uuid.uuid4().hex[:6]}",
                "kind": "textbox",
                "x_pt": 56.0,
                "y_pt": 118.0,
                "w_pt": 848.0,
                "h_pt": 360.0,
                "text": "• Ý chính thứ nhất\n• Ý chính thứ hai\n• Ý chính thứ ba",
                "font_family": "Calibri",
                "font_size_pt": 20.0,
                "bold": False,
                "italic": False,
                "text_color": fg,
                "align": "left",
                "fill_color": "",
                "stroke_color": "",
                "stroke_pt": 1.2,
            },
        ],
    }


class PPointMainWindow(PPointExtras, OfficeAppMainWindow):
    """HMS-ESHOW slide designer, PDF/PPTX engine, Presenter View & LAN Co-Authoring."""

    def __init__(self, runtime_paths: SuiteRuntimePaths | None = None) -> None:
        lang = get_suite_language(runtime_paths)
        tabs, qat = self.build_ribbon_defs(lang)
        super().__init__("eshow", tabs, qat_commands=qat, templates=self.build_templates(lang), runtime_paths=runtime_paths)

        self._deck: dict[str, Any] = {"slide_width_pt": 960.0, "slide_height_pt": 540.0, "slides": [_new_slide("title")], "media": {}}
        self._cur_idx = 0
        self._selected_el: dict[str, Any] | None = None
        self._show_win: SlideShowWindow | None = None
        self._suppress = False
        self._undo_stack: list[tuple[dict[str, Any], int]] = []
        self._redo_stack: list[tuple[dict[str, Any], int]] = []
        self._typing: tuple[tuple[str, Any], float] | None = None
        self._panel_el: dict[str, Any] | None = None  # shown in the panel on the right
        self._thumbs: dict[tuple[int, int, int], QIcon] = {}
        self._show_grid = False

        self._build_workspace()
        self.backstage.print_page.set_choices(
            scopes=(("slides", ("Trang chiếu", "Slides", "슬라이드")), ("notes", ("Trang chiếu và ghi chú", "Slides with notes", "슬라이드와 노트")))
        )
        self._install_ppoint_shortcuts()
        self.ribbon.command_triggered.connect(self._on_command)
        self.ribbon.command_toggled.connect(self._on_toggled)
        self._refresh_all()

    def build_templates(self, lang: str) -> tuple[BackstageTemplateDef, ...]:
        return (
            BackstageTemplateDef("blank", tr("Bài thuyết trình trống", "Blank Presentation", "빈 프레젠테이션", lang=lang), tr("Khổ chuẩn 16:9 nền trắng", "Standard 16:9 white slide", "표준 16:9 흰색 슬라이드", lang=lang)),
            BackstageTemplateDef("pitch", tr("Giới thiệu dự án", "Project Pitch", "프로젝트 제안서", lang=lang), tr("3 slide mẫu kèm tiêu đề, nội dung và bảng số liệu", "3 sample slides with content and data table", "제목, 내용, 표가 포함된 3장 샘플", lang=lang)),
            BackstageTemplateDef("dark_deck", tr("Chủ đề Tối Hiện đại", "Modern Dark Theme", "모던 다크 테마", lang=lang), tr("Nền tối chữ trắng nổi bật", "Dark background with high contrast", "어두운 배경과 선명한 텍스트", lang=lang)),
        )

    def build_ribbon_defs(self, lang: str) -> tuple[tuple[RibbonTabDef, ...], tuple[RibbonCommandDef, ...]]:
        tabs = (
            RibbonTabDef(
                "home",
                tr("Trang chủ", "Home", "홈", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Trang chiếu", "Slides", "슬라이드", lang=lang),
                        (
                            RibbonCommandDef("ppt.new_slide", tr("Slide mới", "New Slide", "새 슬라이드", lang=lang), "new_slide", large=True),
                            RibbonCommandDef("ppt.cycle_layout", tr("Bố cục", "Layout", "레이아웃", lang=lang), "slide_layout"),
                            RibbonCommandDef("ppt.dup_slide", tr("Nhân đôi", "Duplicate", "복제", lang=lang), "duplicate_slide"),
                            RibbonCommandDef("ppt.del_slide", tr("Xóa Slide", "Delete", "삭제", lang=lang), "delete_slide"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Phông chữ", "Font", "글꼴", lang=lang),
                        (
                            RibbonCommandDef("ppt.bold", "", "bold", tooltip=tr("Đậm (Ctrl+B)", "Bold (Ctrl+B)", "굵게 (Ctrl+B)", lang=lang)),
                            RibbonCommandDef("ppt.italic", "", "italic", tooltip=tr("Nghiêng (Ctrl+I)", "Italic (Ctrl+I)", "기울임 (Ctrl+I)", lang=lang)),
                            RibbonCommandDef("ppt.underline", "", "underline", tooltip=tr("Gạch chân (Ctrl+U)", "Underline (Ctrl+U)", "밑줄 (Ctrl+U)", lang=lang)),
                            RibbonCommandDef("ppt.strike", "", "strikethrough", tooltip=tr("Gạch ngang", "Strikethrough", "취소선", lang=lang)),
                            RibbonCommandDef("ppt.text_shadow", "", "text_shadow", tooltip=tr("Bóng chữ", "Text Shadow", "텍스트 그림자", lang=lang)),
                            RibbonCommandDef("ppt.text_color", "", "font_color", tooltip=tr("Màu chữ", "Color", "글자색", lang=lang)),
                            RibbonCommandDef("ppt.fill_color", "", "fill_color", tooltip=tr("Tô nền", "Fill", "채우기", lang=lang)),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Đoạn văn", "Paragraph", "단락", lang=lang),
                        (
                            RibbonCommandDef("ppt.bullets", "", "bullets", tooltip=tr("Hoa thị", "Bullets", "글머리", lang=lang)),
                            RibbonCommandDef("ppt.numbering", "", "numbering", tooltip=tr("Đánh số", "Numbering", "번호 매기기", lang=lang)),
                            RibbonCommandDef("ppt.line_spacing", "", "line_spacing", tooltip=tr("Giãn dòng 1 → 1,5 → 2", "Line spacing 1 → 1.5 → 2", "줄 간격 1 → 1.5 → 2", lang=lang)),
                            RibbonCommandDef("ppt.align_left", "", "align_left", tooltip=tr("Trái", "Left", "왼쪽", lang=lang)),
                            RibbonCommandDef("ppt.align_center", "", "align_center", tooltip=tr("Giữa", "Center", "가운데", lang=lang)),
                            RibbonCommandDef("ppt.align_right", "", "align_right", tooltip=tr("Phải", "Right", "오른쪽", lang=lang)),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Vẽ", "Drawing", "그리기", lang=lang),
                        (
                            RibbonCommandDef("ppt.add_textbox", tr("Văn bản", "Text Box", "텍스트", lang=lang), "insert_textbox", large=True),
                            RibbonCommandDef("ppt.shape_rect", tr("Chữ nhật", "Rect", "사각형", lang=lang), "shape_rect"),
                            RibbonCommandDef("ppt.shape_ellipse", tr("Tròn", "Oval", "원형", lang=lang), "shape_ellipse"),
                            RibbonCommandDef("ppt.shape_rightArrow", tr("Mũi tên", "Arrow", "화살표", lang=lang), "shape_arrow"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Sắp xếp", "Arrange", "정렬", lang=lang),
                        (
                            RibbonCommandDef("ppt.bring_front", tr("Đẩy lên", "Front", "앞으로", lang=lang), "bring_front"),
                            RibbonCommandDef("ppt.send_back", tr("Ra sau", "Back", "뒤로", lang=lang), "send_back"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Chỉnh sửa", "Edit", "편집", lang=lang),
                        (
                            RibbonCommandDef("ppt.find_replace", tr("Tìm/Thay", "Find/Repl", "찾기/바꾸기", lang=lang), "replace", tooltip=tr("Tìm & Thay thế toàn bài (Ctrl+F / Ctrl+H)", "Find & Replace across slides (Ctrl+F / Ctrl+H)", "전체 슬라이드 찾기/바꾸기 (Ctrl+F / Ctrl+H)", lang=lang)),
                            RibbonCommandDef("ppt.dup_el", tr("Nhân bản", "Duplicate", "복제", lang=lang), "duplicate"),
                            RibbonCommandDef("ppt.del_el", tr("Xóa khối", "Remove", "삭제", lang=lang), "delete"),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "insert",
                tr("Chèn", "Insert", "삽입", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Bảng & Ảnh", "Tables & Pictures", "표 및 그림", lang=lang),
                        (
                            RibbonCommandDef("ppt.add_table", tr("Chèn Bảng", "Table", "표", lang=lang), "insert_table", large=True),
                            RibbonCommandDef("ppt.add_image", tr("Chèn Ảnh", "Picture", "그림", lang=lang), "insert_image", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Hình khối", "Shapes", "도형", lang=lang),
                        (
                            RibbonCommandDef("ppt.shape_rect", tr("Chữ nhật", "Rect", "사각형", lang=lang), "shape_rect"),
                            RibbonCommandDef("ppt.shape_roundRect", tr("Bo góc", "Rounded", "모서리 둥근", lang=lang), "shape_round"),
                            RibbonCommandDef("ppt.shape_ellipse", tr("Tròn", "Oval", "원형", lang=lang), "shape_ellipse"),
                            RibbonCommandDef("ppt.shape_triangle", tr("Tam giác", "Triangle", "삼각형", lang=lang), "shape_triangle"),
                            RibbonCommandDef("ppt.shape_rightArrow", tr("Mũi tên", "Arrow", "화살표", lang=lang), "shape_arrow"),
                            RibbonCommandDef("ppt.shape_star5", tr("Ngôi sao", "Star", "별", lang=lang), "shape_star"),
                        ),
                    ),
                    extras.callout_group(lang),
                    RibbonGroupDef(
                        tr("Biểu đồ & Sơ đồ", "Charts & Diagrams", "차트 및 다이어그램", lang=lang),
                        (
                            RibbonCommandDef("ppt.add_chart", tr("Biểu đồ", "Chart", "차트", lang=lang), "insert_chart", large=True),
                            RibbonCommandDef("ppt.org_chart", tr("Sơ đồ tổ chức", "Org Chart", "조직도", lang=lang), "org_chart", large=True),
                            RibbonCommandDef("ppt.process", tr("Quy trình", "Process", "프로세스", lang=lang), "process", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Văn bản & Liên kết", "Text & Links", "텍스트 및 링크", lang=lang),
                        (
                            RibbonCommandDef("ppt.add_textbox", tr("Văn bản", "Text Box", "텍스트", lang=lang), "insert_textbox", large=True),
                            RibbonCommandDef("ppt.header_footer", tr("Chân trang", "Header/Footer", "머리글/바닥글", lang=lang), "header_footer", large=True),
                            RibbonCommandDef("ppt.hyperlink", tr("Liên kết", "Link", "링크", lang=lang), "hyperlink", large=True),
                        ),
                    ),
                ),
            ),
            extras.text_tab(lang),
            RibbonTabDef(
                "design",
                tr("Thiết kế", "Design", "디자인", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Chủ đề", "Themes", "테마", lang=lang),
                        (
                            RibbonCommandDef("ppt.theme_light", tr("Chủ đề Sáng", "Light Theme", "밝은 테마", lang=lang), "theme_light", large=True),
                            RibbonCommandDef("ppt.theme_dark", tr("Chủ đề Tối", "Dark Theme", "어두운 테마", lang=lang), "theme_dark", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Nền trang chiếu", "Background", "배경", lang=lang),
                        (
                            RibbonCommandDef("ppt.slide_bg", tr("Màu nền Slide", "Background", "배경 색", lang=lang), "slide_background", large=True),
                            RibbonCommandDef("ppt.slide_gradient", tr("Nền chuyển sắc", "Gradient BG", "그라데이션", lang=lang), "gradient", large=True),
                            extras.pattern_command(lang),
                            RibbonCommandDef("ppt.apply_all_bg", tr("Áp nền tất cả", "Apply to All", "모두 적용", lang=lang), "apply_all", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Khổ trang chiếu", "Slide Size", "슬라이드 크기", lang=lang),
                        (
                            RibbonCommandDef("ppt.ratio_toggle", "16:9 / 4:3", "slide_size", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "transitions",
                tr("Chuyển cảnh", "Transitions", "전환", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Hiệu ứng chuyển", "Transition", "전환 효과", lang=lang),
                        (
                            RibbonCommandDef("ppt.trans_none", tr("Không", "None", "없음", lang=lang), "trans_none", large=True),
                            RibbonCommandDef("ppt.trans_fade", tr("Mờ dần (Fade)", "Fade", "페이드", lang=lang), "trans_fade", large=True),
                            RibbonCommandDef("ppt.trans_push", tr("Đẩy (Push)", "Push", "밀기", lang=lang), "trans_push", large=True),
                            RibbonCommandDef("ppt.trans_wipe", tr("Quét (Wipe)", "Wipe", "닦아내기", lang=lang), "trans_wipe", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Thời gian", "Timing", "타이밍", lang=lang),
                        (
                            RibbonCommandDef("ppt.advance_click", tr("Khi bấm chuột", "On Mouse Click", "클릭할 때", lang=lang), "click_advance", tooltip=tr("Bật hoặc tắt việc bấm chuột để sang trang", "Turns moving on by a click on or off", "클릭 시 다음 슬라이드 켜기/끄기", lang=lang), large=True),
                            RibbonCommandDef("ppt.advance_after", tr("Tự chuyển sau...", "Advance After...", "자동 전환...", lang=lang), "slide_timer", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "animations",
                tr("Hoạt hình", "Animations", "애니메이션", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Hiệu ứng khối chọn", "Object Animation", "개체 애니메이션", lang=lang),
                        (
                            RibbonCommandDef("ppt.anim_none", tr("Không", "None", "없음", lang=lang), "anim_none", large=True),
                            RibbonCommandDef("ppt.anim_fade", tr("Rõ dần (Fade)", "Appear / Fade", "나타내기", lang=lang), "anim_fade", large=True),
                            RibbonCommandDef("ppt.anim_fly", tr("Trượt vào (Fly)", "Fly In", "날아오기", lang=lang), "anim_fly", large=True),
                            RibbonCommandDef("ppt.anim_zoom", tr("Phóng to (Zoom)", "Zoom In", "확대", lang=lang), "anim_zoom", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "slideshow",
                tr("Trình chiếu", "Slide Show", "슬라이드 쇼", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Bắt đầu trình chiếu", "Start Slide Show", "쇼 시작", lang=lang),
                        (
                            RibbonCommandDef("ppt.play_start", tr("Trình chiếu F5", "Play F5", "발표 F5", lang=lang), "slide_show", large=True),
                            RibbonCommandDef("ppt.play_cur", tr("Từ Slide này", "From Current", "현재부터", lang=lang), "play_current", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Thiết lập", "Set Up", "설정", lang=lang),
                        (
                            RibbonCommandDef("ppt.hide_slide", tr("Ẩn Slide", "Hide Slide", "슬라이드 숨기기", lang=lang), "hide_slide", large=True),
                            RibbonCommandDef("ppt.loop", tr("Chiếu lặp lại", "Loop", "반복 재생", lang=lang), "slide_loop", tooltip=tr("Hết trang cuối thì chiếu lại từ đầu", "Starts again after the last slide", "마지막 슬라이드 후 다시 시작", lang=lang), large=True),
                        ),
                    ),
                    extras.shows_group(lang),
                    RibbonGroupDef(
                        tr("Xuất", "Export", "내보내기", lang=lang),
                        (
                            RibbonCommandDef("ppt.export_png", tr("Xuất ảnh PNG", "Export PNG", "PNG 내보내기", lang=lang), "file_image", large=True),
                            RibbonCommandDef("ppt.export_handout", tr("Bản phát tay", "Handouts", "유인물", lang=lang), "slide_handout", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "format",
                tr("Định dạng", "Shape Format", "도형 서식", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Tô & Viền", "Fill & Outline", "채우기 및 윤곽선", lang=lang),
                        (
                            RibbonCommandDef("ppt.fill_color", tr("Màu nền", "Fill", "채우기", lang=lang), "fill_color", tooltip=tr("Tô nền", "Fill", "채우기", lang=lang), large=True),
                            RibbonCommandDef("ppt.stroke_color", tr("Màu viền", "Outline", "윤곽선", lang=lang), "stroke_color", large=True),
                            RibbonCommandDef("ppt.text_color", tr("Màu chữ", "Text Color", "글자색", lang=lang), "font_color", tooltip=tr("Màu chữ", "Color", "글자색", lang=lang), large=True),
                        ),
                    ),
                    extras.effects_group(lang),
                    RibbonGroupDef(
                        tr("Thứ tự lớp", "Order", "순서", lang=lang),
                        (
                            RibbonCommandDef("ppt.bring_front", tr("Đẩy lên", "Front", "앞으로", lang=lang), "bring_front", large=True),
                            RibbonCommandDef("ppt.send_back", tr("Ra sau", "Back", "뒤로", lang=lang), "send_back", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Căn trên trang chiếu", "Align to Slide", "슬라이드에 맞춤", lang=lang),
                        (
                            RibbonCommandDef("ppt.el_align_left", tr("Sát trái", "Align Left", "왼쪽 맞춤", lang=lang), "obj_left"),
                            RibbonCommandDef("ppt.el_align_hcenter", tr("Giữa ngang", "Align Center", "가로 가운데", lang=lang), "obj_hcenter"),
                            RibbonCommandDef("ppt.el_align_right", tr("Sát phải", "Align Right", "오른쪽 맞춤", lang=lang), "obj_right"),
                            RibbonCommandDef("ppt.el_align_top", tr("Sát trên", "Align Top", "위쪽 맞춤", lang=lang), "obj_top"),
                            RibbonCommandDef("ppt.el_align_vcenter", tr("Giữa dọc", "Align Middle", "세로 가운데", lang=lang), "obj_vcenter"),
                            RibbonCommandDef("ppt.el_align_bottom", tr("Sát dưới", "Align Bottom", "아래쪽 맞춤", lang=lang), "obj_bottom"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Lật", "Flip", "대칭", lang=lang),
                        (
                            RibbonCommandDef("ppt.flip_h", tr("Lật ngang", "Flip Horizontal", "좌우 대칭", lang=lang), "flip_h"),
                            RibbonCommandDef("ppt.flip_v", tr("Lật dọc", "Flip Vertical", "상하 대칭", lang=lang), "flip_v"),
                        ),
                    ),
                ),
            ),
            extras.objects_tab(lang),
            RibbonTabDef(
                "review",
                tr("Xem lại", "Review", "검토", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Nhận xét", "Comments", "메모", lang=lang),
                        (
                            RibbonCommandDef("ppt.add_comment", tr("Nhận xét mới", "New Comment", "새 메모", lang=lang), "comment", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Tài liệu", "Document", "문서", lang=lang),
                        (
                            RibbonCommandDef("ppt.doc_props", tr("Thuộc tính", "Properties", "속성", lang=lang), "properties", large=True),
                            RibbonCommandDef("ppt.lan_share", tr("Chia sẻ LAN", "LAN Share", "LAN 공유", lang=lang), "lan_share", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "view",
                tr("Hiển thị", "View", "보기", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Chế độ xem", "Presentation Views", "프레젠테이션 보기", lang=lang),
                        (
                            RibbonCommandDef("ppt.view_normal", tr("Bình thường", "Normal", "기본", lang=lang), "slide_normal", large=True),
                            RibbonCommandDef("ppt.view_sorter", tr("Sắp xếp Slide", "Slide Sorter", "여러 슬라이드", lang=lang), "slide_sorter", large=True),
                            RibbonCommandDef("ppt.toggle_notes", tr("Ghi chú diễn giả", "Speaker Notes", "발표자 노트", lang=lang), "speaker_notes", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Hiện / Ẩn", "Show", "표시", lang=lang),
                        (
                            RibbonCommandDef("ppt.toggle_grid", tr("Lưới / Dẫn hướng", "Grid / Guides", "눈금 및 안내선", lang=lang), "guides", large=True, checkable=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Thu phóng", "Zoom", "확대/축소", lang=lang),
                        (
                            RibbonCommandDef("ppt.zoom_in", tr("Phóng to", "Zoom In", "확대", lang=lang), "zoom_in"),
                            RibbonCommandDef("ppt.zoom_out", tr("Thu nhỏ", "Zoom Out", "축소", lang=lang), "zoom_out"),
                            RibbonCommandDef("ppt.zoom_100", tr("100 %", "100 %", "100 %", lang=lang), "zoom_100"),
                        ),
                    ),
                ),
            ),
        )
        qat = (
            RibbonCommandDef("ppt.save", tr("Lưu (Ctrl+S)", "Save (Ctrl+S)", "저장 (Ctrl+S)", lang=lang), "save"),
            RibbonCommandDef("ppt.undo", tr("Hoàn tác (Ctrl+Z)", "Undo (Ctrl+Z)", "실행 취소 (Ctrl+Z)", lang=lang), "undo"),
            RibbonCommandDef("ppt.redo", tr("Làm lại (Ctrl+Y)", "Redo (Ctrl+Y)", "다시 실행 (Ctrl+Y)", lang=lang), "redo"),
            RibbonCommandDef("ppt.play_start", tr("Trình chiếu F5", "Play F5", "발표 F5", lang=lang), "slide_show"),
            RibbonCommandDef("ppt.export_pdf", tr("Xuất PDF", "Export PDF", "PDF 내보내기", lang=lang), "export_pdf"),
        )
        return tabs, qat

    def apply_language(self, lang: str, *, persist: bool = True) -> None:
        for w in (getattr(self, "ribbon_font_combo", None), getattr(self, "ribbon_size_combo", None)):
            if w is not None:
                w.setParent(self.content_host)
                w.hide()
        super().apply_language(lang, persist=persist)

    def _mount_ribbon_font_controls(self) -> None:
        if hasattr(self, "ribbon_font_combo") and hasattr(self, "ribbon_size_combo"):
            mount_group_top_combos(self.ribbon, 0, 1, (self.ribbon_font_combo, self.ribbon_size_combo))
        if gb := self.ribbon.button("ppt.toggle_grid"):
            gb.blockSignals(True)
            gb.setChecked(self._show_grid)
            gb.blockSignals(False)
        if lb := self.ribbon.button("ppt.cycle_layout"):
            l = self._lang
            lmenu = QMenu(lb)
            for lid, lbl in (
                ("title", tr("Slide Tiêu đề", "Title Slide", "제목 슬라이드", lang=l)),
                ("content", tr("Tiêu đề & Nội dung", "Title & Content", "제목 및 내용", lang=l)),
                ("section", tr("Đầu trang Phần", "Section Header", "구역 머리글", lang=l)),
                ("two_col", tr("Hai Cột nội dung", "Two Content", "두 개의 콘텐츠", lang=l)),
                ("title_only", tr("Chỉ Tiêu đề", "Title Only", "제목만", lang=l)),
                ("blank", tr("Slide Trống", "Blank Slide", "빈 화면", lang=l)),
            ):
                act = lmenu.addAction(lbl)
                act.triggered.connect(lambda _c=False, k=lid: self.apply_slide_layout(k))
            lb.setMenu(lmenu)
            lb.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        if pdf_btn := self.ribbon.button("ppt.export_pdf"):
            l = self._lang
            pmenu = QMenu(pdf_btn)
            a_std = pmenu.addAction(tr("Xuất PDF Slide ngang...", "Export Slides PDF...", "슬라이드 PDF 내보내기...", lang=l))
            a_std.triggered.connect(lambda _c=False: self.export_pdf_dialog())
            a_hnd = pmenu.addAction(tr("Xuất PDF Handout kèm Ghi chú (Notes Pages)...", "Export Handout / Notes PDF...", "발표자 노트 PDF 내보내기...", lang=l))
            a_hnd.triggered.connect(lambda _c=False: self._export_handout_pdf_dialog())
            pdf_btn.setMenu(pmenu)
            pdf_btn.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)

    def set_slide_layout_type(self, layout_type: str) -> str:
        """Update OOXML PowerPoint 16 slideLayout mapping without clearing slide elements."""
        clean = layout_type.strip().lower() or "blank"
        self._cur_slide()["layout_type"] = clean
        self._on_mutated()
        return clean

    def apply_slide_layout(self, layout_id: str) -> None:
        if self._read_only:
            return
        self._push_undo_snapshot()
        self._set_layout(self._cur_slide(), layout_id)
        self._on_mutated()

    @staticmethod
    def _set_layout(slide: dict[str, Any], layout: str) -> None:
        """Give a slide another layout. Everything that the user made stays; only sample texts are replaced."""
        bg = str(slide.get("bg_color") or "#FFFFFF")
        geometry = ("x_pt", "y_pt", "w_pt", "h_pt")
        old = _new_slide(str(slide.get("layout_type") or "content"), bg)["elements"]
        new = _new_slide(layout, bg)["elements"]
        samples = {el["text"] for kind in ("title", "content", "section", "two_col", "title_only") for el in _new_slide(kind)["elements"]}

        def slot_of(el: dict[str, Any]) -> int | None:
            for i, slot in enumerate(old):
                if el.get("kind") == "textbox" and all(abs(float(el.get(k) or 0.0) - slot[k]) < 0.5 for k in geometry):
                    return i
            return None

        kept: list[dict[str, Any]] = []
        used: set[int] = set()
        follows = not slide.get("elements")
        for el in slide.get("elements") or []:
            slot = slot_of(el)
            follows = follows or slot is not None
            if slot is not None and str(el.get("text") or "") in samples:
                continue
            kept.append(el)
            if slot is not None and slot < len(new) and slot not in used:
                used.add(slot)
                for name in geometry:
                    el[name] = new[slot][name]
                for name in ("font_size_pt", "align"):
                    if el.get(name) == old[slot][name]:
                        el[name] = new[slot][name]
        empty = [el for i, el in enumerate(new) if i not in used] if follows else []
        slide["elements"] = empty + kept
        slide["layout_type"] = layout

    def _on_toggled(self, cmd_id: str, checked: bool) -> None:
        if cmd_id == "ppt.toggle_grid":
            self._show_grid = bool(checked)
            self.canvas.set_show_grid(self._show_grid)

    def _install_status_views(self, lang: str) -> None:
        idx = self.center_stack.currentIndex() if hasattr(self, "center_stack") else 0
        self.set_status_view_buttons(
            (
                ("normal", "new_slide", tr("Bình thường", "Normal", "기본", lang=lang)),
                ("sorter", "insert_table", tr("Sắp xếp Slide", "Slide Sorter", "여러 슬라이드", lang=lang)),
                ("show", "slide_show", tr("Trình chiếu", "Slide Show", "슬라이드 쇼", lang=lang)),
            ),
            "sorter" if idx == 1 else "normal",
            self._on_status_view_pick,
        )

    def _on_status_view_pick(self, key: str) -> None:
        if key == "normal":
            self.center_stack.setCurrentIndex(0)
            self.set_active_status_view("normal")
        elif key == "sorter":
            self.center_stack.setCurrentIndex(1)
            self.set_active_status_view("sorter")
        elif key == "show":
            self.set_active_status_view("normal")
            self._start_slideshow(self._cur_idx)

    def _build_workspace(self) -> None:
        # Persistent Font/Size controls mounted inside Ribbon 'Phông chữ' group
        self.ribbon_font_combo = QComboBox(self.content_host)
        self.ribbon_font_combo.addItems(["Calibri", "Segoe UI", "Arial", "Times New Roman", "Cambria"])
        self.ribbon_font_combo.setEditable(True)
        self.ribbon_font_combo.setFixedSize(112, 22)
        self.ribbon_font_combo.currentTextChanged.connect(self._apply_ribbon_font_family)
        self.ribbon_size_combo = QComboBox(self.content_host)
        self.ribbon_size_combo.addItems(["12", "14", "16", "18", "20", "24", "28", "32", "38", "44", "54"])
        self.ribbon_size_combo.setCurrentText("20")
        self.ribbon_size_combo.setEditable(True)
        self.ribbon_size_combo.setFixedSize(62, 22)
        self.ribbon_size_combo.currentTextChanged.connect(self._apply_ribbon_font_pt)

        self.splitter = QSplitter(Qt.Orientation.Horizontal, self.content_host)

        # Left slide thumbnail strip (rendered live 142x80 slide previews)
        self.slide_list = QListWidget(self.splitter)
        self.slide_list.setFixedWidth(226)
        self.slide_list.setIconSize(QSize(142, 80))
        self.slide_list.setSpacing(4)
        self.slide_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.slide_list.customContextMenuRequested.connect(self._show_slide_context_menu)
        self.slide_list.currentRowChanged.connect(self._on_slide_row_changed)

        # Center stack: 0 = Normal (Canvas + Notes), 1 = Slide Sorter grid
        self.center_stack = QStackedWidget(self.splitter)
        center_split = QSplitter(Qt.Orientation.Vertical, self.center_stack)
        self.canvas = SlideCanvasWidget(center_split)
        self.canvas.element_selected.connect(self._on_el_selected)
        self.canvas.mutation_starting.connect(self._push_undo_snapshot)
        self.canvas.slide_mutated.connect(self._on_mutated)
        self.canvas.delete_requested.connect(lambda: self._on_command("ppt.del_el"))
        self.canvas.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.canvas.customContextMenuRequested.connect(self._show_canvas_context_menu)

        self.notes_wrap = QFrame(center_split)
        nwl = QVBoxLayout(self.notes_wrap)
        nwl.setContentsMargins(8, 4, 8, 6)
        self._notes_hdr = QLabel(tr("<b>Ghi chú diễn giả (Speaker Notes)</b>", "<b>Speaker Notes</b>", "<b>발표자 노트</b>", lang=self._lang), self.notes_wrap)
        nwl.addWidget(self._notes_hdr)
        self.notes_edit = _DeckTextEdit(self.notes_wrap)
        self.notes_edit.undo_requested.connect(self._undo)
        self.notes_edit.redo_requested.connect(self._redo)
        self.notes_edit.setFixedHeight(80)
        self.notes_edit.textChanged.connect(self._on_notes_changed)
        nwl.addWidget(self.notes_edit)
        center_split.setSizes([560, 105])
        self.center_stack.addWidget(center_split)

        self.sorter_list = QListWidget(self.center_stack)
        self.sorter_list.setViewMode(QListWidget.ViewMode.IconMode)
        self.sorter_list.setMovement(QListWidget.Movement.Static)
        self.sorter_list.setResizeMode(QListWidget.ResizeMode.Adjust)
        self.sorter_list.setIconSize(QSize(220, 124))
        self.sorter_list.setGridSize(QSize(244, 162))
        self.sorter_list.setSpacing(12)
        self.sorter_list.itemDoubleClicked.connect(self._on_sorter_pick)
        self.center_stack.addWidget(self.sorter_list)
        self.center_stack.currentChanged.connect(lambda _idx: self._refresh_slide_lists())

        # Right element inspector
        insp = QFrame(self.splitter)
        self._insp_pane = insp
        insp.setFixedWidth(272)
        il = QVBoxLayout(insp)
        il.setContentsMargins(10, 8, 10, 8)
        il.setSpacing(5)
        self._insp_hdr = QLabel(tr("<b>Thuộc tính khối chọn</b>", "<b>Selection Properties</b>", "<b>선택 속성</b>", lang=self._lang), insp)
        il.addWidget(self._insp_hdr)
        form = QFormLayout()
        form.setVerticalSpacing(5)
        self.prop_text = _DeckTextEdit(insp)
        self.prop_text.undo_requested.connect(self._undo)
        self.prop_text.redo_requested.connect(self._redo)
        self.prop_text.setFixedHeight(58)
        self.prop_text.textChanged.connect(self._apply_prop_text)
        sz_row = QHBoxLayout()
        sz_row.setSpacing(3)
        self.prop_size = QSpinBox(insp)
        self.prop_size.setRange(8, 120)
        self.prop_size.setValue(20)
        self.prop_size.setMinimumWidth(60)
        self.prop_size.valueChanged.connect(self._apply_prop_size)
        self.prop_bold_btn = QPushButton("B", insp)
        self.prop_bold_btn.setCheckable(True)
        self.prop_bold_btn.setFixedWidth(22)
        self.prop_bold_btn.setStyleSheet("QPushButton { font-weight: 700; padding: 0px; }")
        self.prop_bold_btn.toggled.connect(self._apply_prop_bold)
        self.prop_under_btn = QPushButton("U", insp)
        self.prop_under_btn.setCheckable(True)
        self.prop_under_btn.setFixedWidth(22)
        self.prop_under_btn.setStyleSheet("QPushButton { text-decoration: underline; font-weight: 600; padding: 0px; }")
        self.prop_under_btn.toggled.connect(self._apply_prop_underline)
        self.prop_strike_btn = QPushButton("S", insp)
        self.prop_strike_btn.setCheckable(True)
        self.prop_strike_btn.setFixedWidth(22)
        self.prop_strike_btn.setStyleSheet("QPushButton { text-decoration: line-through; font-weight: 600; padding: 0px; }")
        self.prop_strike_btn.toggled.connect(self._apply_prop_strike)
        self.prop_all_caps_btn = QPushButton("AA", insp)
        self.prop_all_caps_btn.setCheckable(True)
        self.prop_all_caps_btn.setFixedWidth(26)
        self.prop_all_caps_btn.setToolTip(tr("CHỮ HOA không phá gốc (<a:rPr cap='all'>)", "All Caps (<a:rPr cap='all'>)", "모두 대문자 (<a:rPr cap='all'>)", lang=self._lang))
        self.prop_all_caps_btn.setStyleSheet("QPushButton { font-weight: 700; font-size: 8pt; padding: 0px; }")
        self.prop_all_caps_btn.toggled.connect(self._apply_prop_all_caps)
        sz_row.addWidget(self.prop_size, 1)
        sz_row.addWidget(self.prop_bold_btn)
        sz_row.addWidget(self.prop_under_btn)
        sz_row.addWidget(self.prop_strike_btn)
        sz_row.addWidget(self.prop_all_caps_btn)

        trans_row = QHBoxLayout()
        trans_row.setSpacing(4)
        self.prop_trans_combo = QComboBox(insp)
        self.prop_trans_combo.addItem(tr("Không", "None", "없음", lang=self._lang), "")
        self.prop_trans_combo.addItem("Fade", "fade")
        self.prop_trans_combo.addItem("Push", "push")
        self.prop_trans_combo.addItem("Wipe", "wipe")
        self.prop_trans_combo.currentIndexChanged.connect(self._apply_prop_trans)
        self.prop_trans_spd = QComboBox(insp)
        self.prop_trans_spd.addItem(tr("Chậm", "Slow", "느리게", lang=self._lang), 1000)
        self.prop_trans_spd.addItem(tr("Vừa", "Med", "보통", lang=self._lang), 500)
        self.prop_trans_spd.addItem(tr("Nhanh", "Fast", "빠르게", lang=self._lang), 250)
        self.prop_trans_spd.setCurrentIndex(1)
        self.prop_trans_spd.setFixedWidth(56)
        self.prop_trans_spd.currentIndexChanged.connect(self._apply_prop_trans_spd)
        self.prop_trans_dir = QComboBox(insp)
        self.prop_trans_dir.addItem("•", "")
        self.prop_trans_dir.addItem("←", "l")
        self.prop_trans_dir.addItem("→", "r")
        self.prop_trans_dir.addItem("↑", "u")
        self.prop_trans_dir.addItem("↓", "d")
        self.prop_trans_dir.setFixedWidth(42)
        self.prop_trans_dir.setToolTip(tr("Hướng chuyển cảnh (Push/Wipe: trái/phải/lên/xuống)", "Transition direction (l/r/u/d)", "전환 방향 (l/r/u/d)", lang=self._lang))
        self.prop_trans_dir.currentIndexChanged.connect(self._apply_prop_trans_dir)
        trans_row.addWidget(self.prop_trans_combo, 1)
        trans_row.addWidget(self.prop_trans_spd)
        trans_row.addWidget(self.prop_trans_dir)

        self.prop_anim_combo = QComboBox(insp)
        self.prop_anim_combo.addItem(tr("Không", "None", "없음", lang=self._lang), "")
        self.prop_anim_combo.addItem("Fade", "fade")
        self.prop_anim_combo.addItem("Fly", "fly")
        self.prop_anim_combo.addItem("Zoom", "zoom")
        self.prop_anim_combo.currentIndexChanged.connect(self._apply_prop_anim)

        rot_row = QHBoxLayout()
        rot_row.setSpacing(4)
        self.prop_rot = QSpinBox(insp)
        self.prop_rot.setRange(-180, 180)
        self.prop_rot.setSingleStep(5)
        self.prop_rot.setSuffix("°")
        self.prop_rot.setFixedWidth(72)
        self.prop_rot.valueChanged.connect(self._apply_prop_rot)
        self.prop_line_sp = QDoubleSpinBox(insp)
        self.prop_line_sp.setDecimals(2)
        self.prop_line_sp.setSingleStep(0.1)
        self.prop_line_sp.setRange(0.8, 3.0)
        self.prop_line_sp.setValue(1.0)
        self.prop_line_sp.setSuffix("x")
        self.prop_line_sp.setMinimumWidth(78)
        self.prop_line_sp.setToolTip(tr("Giãn dòng chữ trong khối (<a:lnSpc>)", "Paragraph line spacing (<a:lnSpc>)", "단락 줄 간격 (<a:lnSpc>)", lang=self._lang))
        self.prop_line_sp.valueChanged.connect(self._apply_prop_line_sp)
        rot_row.addWidget(self.prop_rot)
        rot_row.addWidget(self.prop_line_sp, 1)

        self.prop_adv_sec = QSpinBox(insp)
        self.prop_adv_sec.setRange(0, 60)
        self.prop_adv_sec.setSuffix("s")
        self.prop_adv_sec.setSpecialValueText(tr("Thủ công", "Manual", "수동", lang=self._lang))
        self.prop_adv_sec.setToolTip(tr("Tự động chuyển sang slide tiếp theo sau N giây (<p:transition advTm>)", "Auto-advance slide after N seconds (<p:transition advTm>)", "N초 후 자동 슬라이드 전환 (<p:transition advTm>)", lang=self._lang))
        self.prop_adv_sec.valueChanged.connect(self._apply_prop_adv_sec)

        spc_row = QHBoxLayout()
        spc_row.setSpacing(4)
        self.prop_spc_bef = QSpinBox(insp)
        self.prop_spc_bef.setRange(0, 48)
        self.prop_spc_bef.setSuffix("pt")
        self.prop_spc_bef.setMinimumWidth(74)
        self.prop_spc_bef.setToolTip(tr("Khoảng cách trước đoạn (<a:spcBef>)", "Paragraph space before (<a:spcBef>)", "단락 앞 간격 (<a:spcBef>)", lang=self._lang))
        self.prop_spc_bef.valueChanged.connect(self._apply_prop_spc_bef)
        self.prop_spc_aft = QSpinBox(insp)
        self.prop_spc_aft.setRange(0, 48)
        self.prop_spc_aft.setSuffix("pt")
        self.prop_spc_aft.setMinimumWidth(74)
        self.prop_spc_aft.setToolTip(tr("Khoảng cách sau đoạn (<a:spcAft>)", "Paragraph space after (<a:spcAft>)", "단락 뒤 간격 (<a:spcAft>)", lang=self._lang))
        self.prop_spc_aft.valueChanged.connect(self._apply_prop_spc_aft)
        spc_row.addWidget(self.prop_spc_bef, 1)
        spc_row.addWidget(self.prop_spc_aft, 1)

        track_row = QHBoxLayout()
        track_row.setSpacing(4)
        self.prop_char_sp = QDoubleSpinBox(insp)
        self.prop_char_sp.setDecimals(1)
        self.prop_char_sp.setSingleStep(0.5)
        self.prop_char_sp.setRange(-5.0, 20.0)
        self.prop_char_sp.setValue(0.0)
        self.prop_char_sp.setSuffix("pt")
        self.prop_char_sp.setMinimumWidth(74)
        self.prop_char_sp.setToolTip(tr("Giãn khoảng cách chữ (<a:rPr spc>)", "Character spacing (<a:rPr spc>)", "문자 간격 (<a:rPr spc>)", lang=self._lang))
        self.prop_char_sp.valueChanged.connect(self._apply_prop_char_sp)
        self.prop_list_combo = QComboBox(insp)
        self.prop_list_combo.addItem(tr("Thường", "Plain", "일반", lang=self._lang), "")
        self.prop_list_combo.addItem(tr("• Chấm", "• Bullet", "• 글머리", lang=self._lang), "bullet")
        self.prop_list_combo.addItem(tr("1. Số", "1. Num", "1. 번호", lang=self._lang), "numbered")
        self.prop_list_combo.setMinimumWidth(74)
        self.prop_list_combo.setToolTip(tr("Kiểu danh sách đoạn (<a:buChar>/<a:buAutoNum>)", "List style (<a:buChar>/<a:buAutoNum>)", "목록 스타일", lang=self._lang))
        self.prop_list_combo.currentIndexChanged.connect(self._apply_prop_list_kind)
        track_row.addWidget(self.prop_char_sp, 1)
        track_row.addWidget(self.prop_list_combo, 1)

        self.prop_dash_combo = QComboBox(insp)
        self.prop_dash_combo.addItem(tr("Nét liền", "Solid", "실선", lang=self._lang), "")
        self.prop_dash_combo.addItem(tr("Nét đứt", "Dashed", "파선", lang=self._lang), "dash")
        self.prop_dash_combo.addItem(tr("Nét chấm", "Dotted", "점선", lang=self._lang), "dot")
        self.prop_dash_combo.currentIndexChanged.connect(self._apply_prop_dash)

        va_row = QHBoxLayout()
        va_row.setSpacing(4)
        self.prop_valign_combo = QComboBox(insp)
        self.prop_valign_combo.addItem(tr("Trên", "Top", "위쪽", lang=self._lang), "top")
        self.prop_valign_combo.addItem(tr("Giữa", "Mid", "가운데", lang=self._lang), "middle")
        self.prop_valign_combo.addItem(tr("Dưới", "Bot", "아래쪽", lang=self._lang), "bottom")
        self.prop_valign_combo.setFixedWidth(66)
        self.prop_valign_combo.currentIndexChanged.connect(self._apply_prop_valign)
        self.prop_fill_op = QSpinBox(insp)
        self.prop_fill_op.setRange(10, 100)
        self.prop_fill_op.setSingleStep(5)
        self.prop_fill_op.setValue(100)
        self.prop_fill_op.setSuffix("%")
        self.prop_fill_op.setMinimumWidth(84)
        self.prop_fill_op.valueChanged.connect(self._apply_prop_fill_op)
        va_row.addWidget(self.prop_valign_combo)
        va_row.addWidget(self.prop_fill_op, 1)

        fx_chk_row = QHBoxLayout()
        fx_chk_row.setSpacing(6)
        self.prop_shadow_chk = QCheckBox(tr("Bóng", "Shadow", "그림자", lang=self._lang), insp)
        self.prop_shadow_chk.toggled.connect(self._apply_prop_shadow)
        self.prop_flip_h = QCheckBox(tr("Lật H", "Flip H", "좌우", lang=self._lang), insp)
        self.prop_flip_h.toggled.connect(self._apply_prop_flip_h)
        self.prop_flip_v = QCheckBox(tr("Lật V", "Flip V", "상하", lang=self._lang), insp)
        self.prop_flip_v.toggled.connect(self._apply_prop_flip_v)
        fx_chk_row.addWidget(self.prop_shadow_chk)
        fx_chk_row.addWidget(self.prop_flip_h)
        fx_chk_row.addWidget(self.prop_flip_v)
        fx_chk_row.addStretch(1)

        fx2_row = QHBoxLayout()
        fx2_row.setSpacing(4)
        self.prop_tshadow_chk = QCheckBox(tr("Bóng chữ", "T-Shd", "글그림자", lang=self._lang), insp)
        self.prop_tshadow_chk.setToolTip(tr("Đổ bóng chữ (<a:rPr><a:effectLst><a:outerShdw>)", "Text shadow (<a:rPr><a:effectLst>)", "텍스트 그림자", lang=self._lang))
        self.prop_tshadow_chk.toggled.connect(self._apply_prop_tshadow)
        self.prop_arrow_chk = QCheckBox(tr("Mũi tên", "Arrow", "화살표", lang=self._lang), insp)
        self.prop_arrow_chk.setToolTip(tr("Đầu mũi tên cuối đoạn thẳng (<a:tailEnd>)", "Line end arrowhead (<a:tailEnd>)", "선 끝 화살표", lang=self._lang))
        self.prop_arrow_chk.toggled.connect(self._apply_prop_arrow)
        self.prop_cols_combo = QComboBox(insp)
        self.prop_cols_combo.addItem(tr("1 cột", "1 col", "1단", lang=self._lang), 1)
        self.prop_cols_combo.addItem(tr("2 cột", "2 cols", "2단", lang=self._lang), 2)
        self.prop_cols_combo.addItem(tr("3 cột", "3 cols", "3단", lang=self._lang), 3)
        self.prop_cols_combo.setFixedWidth(64)
        self.prop_cols_combo.setToolTip(tr("Số cột chữ trong khung (<a:bodyPr numCol>)", "Text columns (<a:bodyPr numCol>)", "텍스트 단 수", lang=self._lang))
        self.prop_cols_combo.currentIndexChanged.connect(self._apply_prop_cols)
        fx2_row.addWidget(self.prop_tshadow_chk)
        fx2_row.addWidget(self.prop_arrow_chk)
        fx2_row.addWidget(self.prop_cols_combo)
        fx2_row.addStretch(1)

        fx3_row = QHBoxLayout()
        fx3_row.setSpacing(4)
        self.prop_start_arrow_chk = QCheckBox(tr("←", "←", "←", lang=self._lang), insp)
        self.prop_start_arrow_chk.setToolTip(tr("Mũi tên đầu đường kẻ (<a:headEnd/>)", "Line Start Arrowhead", "선 시작 화살표", lang=self._lang))
        self.prop_start_arrow_chk.toggled.connect(self._apply_prop_start_arrow)
        self.prop_corner_pct = QSpinBox(insp)
        self.prop_corner_pct.setRange(0, 50)
        self.prop_corner_pct.setSuffix("%")
        self.prop_corner_pct.setPrefix("R ")
        self.prop_corner_pct.setMinimumWidth(82)
        self.prop_corner_pct.setToolTip(tr("Độ bo góc hình chữ nhật tròn (0-50%)", "Rounded rectangle corner radius (%)", "둥근 사각형 모서리 반경(%)", lang=self._lang))
        self.prop_corner_pct.valueChanged.connect(self._apply_prop_corner_pct)
        self.prop_margin_pt = QSpinBox(insp)
        self.prop_margin_pt.setRange(0, 48)
        self.prop_margin_pt.setSuffix("pt")
        self.prop_margin_pt.setPrefix("P ")
        self.prop_margin_pt.setMinimumWidth(84)
        self.prop_margin_pt.setToolTip(tr("Lề trong khối văn bản (<a:bodyPr lIns/tIns/rIns/bIns>)", "Text box inner margin (pt)", "텍스트 상자 내부 여백(pt)", lang=self._lang))
        self.prop_margin_pt.valueChanged.connect(self._apply_prop_margin_pt)
        fx3_row.addWidget(self.prop_start_arrow_chk)
        fx3_row.addWidget(self.prop_corner_pct, 1)
        fx3_row.addWidget(self.prop_margin_pt, 1)

        self.prop_trans = QLabel(tr("Hiệu ứng: Không", "Transition: None", "전환: 없음", lang=self._lang), insp)
        self.prop_anim = QLabel(tr("Hoạt hình: Không", "Animation: None", "애니메이션: 없음", lang=self._lang), insp)
        self._prop_text_lbl = QLabel(tr("Nội dung:", "Content:", "내용:", lang=self._lang))
        self._prop_size_lbl = QLabel(tr("Cỡ chữ:", "Font Size:", "글꼴 크기:", lang=self._lang))
        self._prop_trans_lbl = QLabel(tr("Chuyển slide:", "Transition:", "화면 전환:", lang=self._lang))
        self._prop_adv_lbl = QLabel(tr("Tự chuyển:", "Auto Adv:", "자동 전환:", lang=self._lang))
        self._prop_spc_aft_lbl = QLabel(tr("Trước / Sau:", "Bef / Aft:", "앞/뒤 간격:", lang=self._lang))
        self._prop_track_lbl = QLabel(tr("Chữ / DS:", "Track / List:", "자간/목록:", lang=self._lang))
        self._prop_anim_lbl = QLabel(tr("Hoạt hình:", "Animation:", "애니메이션:", lang=self._lang))
        self._prop_rot_lbl = QLabel(tr("Xoay / Giãn:", "Rot / Line:", "회전/줄간:", lang=self._lang))
        self._prop_dash_lbl = QLabel(tr("Kiểu viền:", "Outline:", "윤곽선:", lang=self._lang))
        self._prop_valign_lbl = QLabel(tr("Dọc / Mờ:", "V-Align / %:", "세로/투명:", lang=self._lang))
        form.addRow(self._prop_text_lbl, self.prop_text)
        form.addRow(self._prop_size_lbl, sz_row)
        form.addRow(self._prop_trans_lbl, trans_row)
        form.addRow(self._prop_adv_lbl, self.prop_adv_sec)
        form.addRow(self._prop_spc_aft_lbl, spc_row)
        form.addRow(self._prop_track_lbl, track_row)
        form.addRow(self._prop_anim_lbl, self.prop_anim_combo)
        form.addRow(self._prop_rot_lbl, rot_row)
        form.addRow(self._prop_dash_lbl, self.prop_dash_combo)
        form.addRow(self._prop_valign_lbl, va_row)
        il.addLayout(form)
        il.addLayout(fx_chk_row)
        il.addLayout(fx2_row)
        il.addLayout(fx3_row)
        il.addWidget(self.prop_trans)
        il.addWidget(self.prop_anim)
        self.prop_link_lbl = QLabel("", insp)
        self.prop_link_lbl.setWordWrap(True)
        self.prop_link_lbl.setStyleSheet("color: #0F6CBD; font-size: 8.5pt;")
        self.prop_link_lbl.setVisible(False)
        il.addWidget(self.prop_link_lbl)
        zrow = QHBoxLayout()
        self._btn_front = QPushButton(tr("Lên trước", "Front", "앞으로", lang=self._lang), insp)
        self._btn_front.clicked.connect(lambda: self._on_command("ppt.bring_front"))
        self._btn_back = QPushButton(tr("Ra sau", "Back", "뒤로", lang=self._lang), insp)
        self._btn_back.clicked.connect(lambda: self._on_command("ppt.send_back"))
        zrow.addWidget(self._btn_front, 1)
        zrow.addWidget(self._btn_back, 1)
        il.addLayout(zrow)
        crow = QHBoxLayout()
        self._btn_txt_col = QPushButton(tr("Màu chữ", "Text", "글자색", lang=self._lang), insp)
        self._btn_txt_col.clicked.connect(lambda: self._on_command("ppt.text_color"))
        self._btn_fill_col = QPushButton(tr("Tô nền", "Fill", "채우기", lang=self._lang), insp)
        self._btn_fill_col.clicked.connect(lambda: self._on_command("ppt.fill_color"))
        self._btn_stroke_col = QPushButton(tr("Viền", "Border", "테두리", lang=self._lang), insp)
        self._btn_stroke_col.clicked.connect(lambda: self._on_command("ppt.stroke_color"))
        crow.addWidget(self._btn_txt_col, 1)
        crow.addWidget(self._btn_fill_col, 1)
        crow.addWidget(self._btn_stroke_col, 1)
        il.addLayout(crow)
        grow = QHBoxLayout()
        self._btn_el_grad = QPushButton(tr("Chuyển màu khối...", "Shape Gradient...", "도형 그라데이션...", lang=self._lang), insp)
        self._btn_el_grad.clicked.connect(self._shape_gradient_dialog)
        grow.addWidget(self._btn_el_grad, 1)
        il.addLayout(grow)
        cm_hdr_row = QHBoxLayout()
        cm_hdr_row.setSpacing(4)
        self._slide_cm_hdr = QLabel(tr("<b>Nhận xét Slide</b>", "<b>Slide Comments</b>", "<b>슬라이드 메모</b>", lang=self._lang), insp)
        self._btn_cm_add = QPushButton("+", insp)
        self._btn_cm_add.setFixedSize(24, 22)
        self._btn_cm_add.setStyleSheet("QPushButton { padding: 0px; font-weight: 700; }")
        self._btn_cm_add.setToolTip(tr("Thêm nhận xét slide (OOXML)", "Add slide comment", "슬라이드 메모 추가", lang=self._lang))
        self._btn_cm_add.clicked.connect(self._add_slide_comment_prompt)
        self._btn_cm_del = QPushButton("−", insp)
        self._btn_cm_del.setFixedSize(24, 22)
        self._btn_cm_del.setStyleSheet("QPushButton { padding: 0px; font-weight: 700; }")
        self._btn_cm_del.setToolTip(tr("Xoá nhận xét đã chọn", "Delete selected comment", "선택 메모 삭제", lang=self._lang))
        self._btn_cm_del.clicked.connect(self._delete_selected_slide_comment)
        cm_hdr_row.addWidget(self._slide_cm_hdr, 1)
        cm_hdr_row.addWidget(self._btn_cm_add)
        cm_hdr_row.addWidget(self._btn_cm_del)
        il.addLayout(cm_hdr_row)
        self.slide_comments_list = QListWidget(insp)
        self.slide_comments_list.setFixedHeight(64)
        il.addWidget(self.slide_comments_list)
        il.addStretch(1)

        scroll_side_panel(insp, self.splitter)
        self.splitter.setSizes([220, 746, 272])
        self.content_layout.addWidget(self.splitter, 1)

        # Iconic PowerPoint 16 "Notes" toggle button on Status Bar
        self.status_notes_btn = QToolButton(self.status_bar_widget)
        self.status_notes_btn.setText(tr("Ghi chú", "Notes", "노트", lang=self._lang))
        self.status_notes_btn.setCheckable(True)
        self.status_notes_btn.setChecked(True)
        self.status_notes_btn.setFixedHeight(20)
        self.status_notes_btn.setFont(ui_font(8))
        self.status_notes_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.status_notes_btn.clicked.connect(lambda c: self.notes_wrap.setVisible(bool(c)))
        sb_lay = self.status_bar_widget.layout()
        if sb_lay is not None:
            idx_v = sb_lay.indexOf(self.status_view_host)
            sb_lay.insertWidget(max(0, idx_v), self.status_notes_btn)

        self._mount_ribbon_font_controls()
        self._install_status_views(self._lang)
        self._apply_ppoint_styles()

    def _apply_ppoint_styles(self) -> None:
        pal = self._palette
        if not hasattr(self, "slide_list"):
            return
        strip_bg = pal.ribbon_body_bg if pal.is_dark else "#F3F2F1"
        card_bg = pal.page_bg if pal.is_dark else "#FFFFFF"
        sel_bg = "#3D2620" if pal.is_dark else "#FFF5F2"
        sel_bdr = "#FB923C" if pal.is_dark else "#C43E1C"
        self.slide_list.setStyleSheet(
            f"QListWidget {{ background: {strip_bg}; border-right: 1px solid {pal.control_border}; padding: 6px; }}"
            f"QListWidget::item {{ background: {card_bg}; border: 1px solid {pal.control_border}; border-radius: 4px; padding: 5px; margin-bottom: 4px; color: {pal.text_primary}; }}"
            f"QListWidget::item:selected {{ border: 2px solid {sel_bdr}; background: {sel_bg}; font-weight: 600; color: {pal.text_primary}; }}"
        )
        self.sorter_list.setStyleSheet(
            f"QListWidget {{ background: {pal.canvas_bg}; border: none; padding: 10px; }}"
            f"QListWidget::item {{ background: {card_bg}; border: 1px solid {pal.control_border}; border-radius: 4px; padding: 6px; color: {pal.text_primary}; }}"
            f"QListWidget::item:selected {{ border: 2px solid {sel_bdr}; background: {sel_bg}; font-weight: 600; }}"
        )
        self.notes_wrap.setStyleSheet(f"QFrame {{ background: {pal.ribbon_body_bg}; border-top: 1px solid {pal.control_border}; }}")
        self._insp_pane.setStyleSheet(f"QFrame {{ background: {pal.ribbon_body_bg}; border-left: 1px solid {pal.control_border}; }}")
        self.canvas.set_surround_palette(pal.canvas_bg if pal.is_dark else "#E2E8F0", pal.control_border)

    def apply_office_theme(self, theme_name: str) -> None:
        super().apply_office_theme(theme_name)
        self._apply_ppoint_styles()

    def retranslate_workspace(self, lang: str) -> None:
        self._mount_ribbon_font_controls()
        self._install_status_views(lang)
        self._notes_hdr.setText(tr("<b>Ghi chú diễn giả (Speaker Notes)</b>", "<b>Speaker Notes</b>", "<b>발표자 노트</b>", lang=lang))
        self._insp_hdr.setText(tr("<b>Thuộc tính khối chọn</b>", "<b>Selection Properties</b>", "<b>선택 속성</b>", lang=lang))
        self._prop_text_lbl.setText(tr("Nội dung:", "Content:", "내용:", lang=lang))
        self._prop_size_lbl.setText(tr("Cỡ chữ:", "Font Size:", "글꼴 크기:", lang=lang))
        if hasattr(self, "_prop_trans_lbl"):
            self._prop_trans_lbl.setText(tr("Chuyển slide:", "Transition:", "화면 전환:", lang=lang))
            self._prop_anim_lbl.setText(tr("Hoạt hình:", "Animation:", "애니메이션:", lang=lang))
            self._prop_rot_lbl.setText(tr("Xoay / Giãn:", "Rot / Line:", "회전/줄간:", lang=lang))
            self.prop_trans_combo.setItemText(0, tr("Không", "None", "없음", lang=lang))
            self.prop_anim_combo.setItemText(0, tr("Không", "None", "없음", lang=lang))
        if hasattr(self, "_prop_adv_lbl"):
            self._prop_adv_lbl.setText(tr("Tự chuyển:", "Auto Adv:", "자동 전환:", lang=lang))
            self.prop_adv_sec.setSpecialValueText(tr("Thủ công", "Manual", "수동", lang=lang))
        if hasattr(self, "_prop_spc_aft_lbl"):
            self._prop_spc_aft_lbl.setText(tr("Trước / Sau:", "Bef / Aft:", "앞/뒤 간격:", lang=lang))
        if hasattr(self, "_prop_track_lbl"):
            self._prop_track_lbl.setText(tr("Chữ / DS:", "Track / List:", "자간/목록:", lang=lang))
            self.prop_list_combo.setItemText(0, tr("Thường", "Plain", "일반", lang=lang))
            self.prop_list_combo.setItemText(1, tr("• Chấm", "• Bullet", "• 글머리", lang=lang))
            self.prop_list_combo.setItemText(2, tr("1. Số", "1. Num", "1. 번호", lang=lang))
        if hasattr(self, "_prop_dash_lbl"):
            self._prop_dash_lbl.setText(tr("Kiểu viền:", "Outline:", "윤곽선:", lang=lang))
            self.prop_dash_combo.setItemText(0, tr("Nét liền", "Solid", "실선", lang=lang))
            self.prop_dash_combo.setItemText(1, tr("Nét đứt", "Dashed", "파선", lang=lang))
            self.prop_dash_combo.setItemText(2, tr("Nét chấm", "Dotted", "점선", lang=lang))
            self.prop_shadow_chk.setText(tr("Bóng", "Shadow", "그림자", lang=lang))
        if hasattr(self, "prop_flip_h"):
            self.prop_flip_h.setText(tr("Lật H", "Flip H", "좌우", lang=lang))
        if hasattr(self, "prop_flip_v"):
            self.prop_flip_v.setText(tr("Lật V", "Flip V", "상하", lang=lang))
        if hasattr(self, "prop_trans_spd"):
            self.prop_trans_spd.setItemText(0, tr("Chậm", "Slow", "느리게", lang=lang))
            self.prop_trans_spd.setItemText(1, tr("Vừa", "Med", "보통", lang=lang))
            self.prop_trans_spd.setItemText(2, tr("Nhanh", "Fast", "빠르게", lang=lang))
        if hasattr(self, "_prop_valign_lbl"):
            self._prop_valign_lbl.setText(tr("Dọc / Mờ:", "V-Align / %:", "세로/투명:", lang=lang))
            self.prop_valign_combo.setItemText(0, tr("Trên", "Top", "위쪽", lang=lang))
            self.prop_valign_combo.setItemText(1, tr("Giữa", "Mid", "가운데", lang=lang))
            self.prop_valign_combo.setItemText(2, tr("Dưới", "Bot", "아래쪽", lang=lang))
        self._btn_front.setText(tr("Lên trước", "Front", "앞으로", lang=lang))
        self._btn_back.setText(tr("Ra sau", "Back", "뒤로", lang=lang))
        if hasattr(self, "_btn_txt_col"):
            self._btn_txt_col.setText(tr("Màu chữ", "Text", "글자색", lang=lang))
            self._btn_fill_col.setText(tr("Tô nền", "Fill", "채우기", lang=lang))
            self._btn_stroke_col.setText(tr("Viền", "Border", "테두리", lang=lang))
        if hasattr(self, "status_notes_btn"):
            self.status_notes_btn.setText(tr("Ghi chú", "Notes", "노트", lang=lang))
        self._refresh_all()

    def _cur_slide(self) -> dict[str, Any]:
        slides = self._deck["slides"]
        if not slides:
            slides.append(_new_slide("title"))
        self._cur_idx = max(0, min(self._cur_idx, len(slides) - 1))
        return slides[self._cur_idx]

    def _render_slide_thumb_icon(self, sl: dict[str, Any], w_px: int, h_px: int) -> QIcon:
        pm = QPixmap(w_px, h_px)
        pm.fill(QColor("#FFFFFF"))
        p = QPainter(pm)
        paint_slide(
            p,
            QRectF(0, 0, w_px, h_px),
            sl,
            float(self._deck.get("slide_width_pt", 960.0)),
            float(self._deck.get("slide_height_pt", 540.0)),
            self._deck.get("media") or {},
            looks=self._deck.get("looks"),
        )
        p.setPen(QColor("#CBD5E1"))
        p.drawRect(0, 0, w_px - 1, h_px - 1)
        p.end()
        return QIcon(pm)

    def _on_sorter_pick(self, item: QListWidgetItem) -> None:
        row = self.sorter_list.row(item)
        if row >= 0:
            self._show_slide(row)
            self.center_stack.setCurrentIndex(0)
            self.set_active_status_view("normal")

    def _show_slide(self, idx: int) -> None:
        """Go to another slide. What was selected belongs to the old one."""
        self._cur_idx = idx
        self._selected_el = None
        self._refresh_all()

    def _check_selection(self) -> None:
        """Only an element of the current slide can be selected. After undo it is a copy with the same ID."""
        now = self._selected_el
        if now is not None:
            own = self._cur_slide().get("elements") or []
            same = [el for el in own if el is now] or [el for el in own if el.get("id") == now.get("id")]
            now = same[0] if same else None
        if now is not self._selected_el or now is not self._panel_el:
            self._on_el_selected(now)

    def _slide_state(self, sl: dict[str, Any]) -> int:
        """Changes when the slide looks different."""
        elements = []
        for el in sl.get("elements") or []:
            seen = {k: v for k, v in el.items() if k not in ("source_frame", "object")}
            if el.get("object"):
                seen["object"] = hash(el["object"].get("xml"))
            elements.append(seen)
        text = json.dumps({**sl, "elements": elements, "notes": "", "comments": []}, ensure_ascii=False, default=str)
        # Strings remember their hash, so this does not read the pictures again
        media = tuple(hash(data) for name, data in (self._deck.get("media") or {}).items() if name in text)
        size = (self._deck.get("slide_width_pt"), self._deck.get("slide_height_pt"), id(self._deck.get("looks")))
        return hash((text, media, size))

    def _refresh_slide_lists(self) -> None:
        """Show the slides in the strip, and in the sorter if it is open. Only changed slides are drawn again."""
        slides = self._deck["slides"]
        states = [self._slide_state(sl) for sl in slides]
        sorter = self.center_stack.currentWidget() is self.sorter_list
        old, self._thumbs = self._thumbs, {}

        def icon(idx: int, w: int, h: int) -> QIcon:
            key = (states[idx], w, h)
            if key not in self._thumbs:
                self._thumbs[key] = old.get(key) or self._render_slide_thumb_icon(slides[idx], w, h)
            return self._thumbs[key]

        suppressed, self._suppress = self._suppress, True
        try:
            for lst in (self.slide_list, self.sorter_list):
                while lst.count() > len(slides):
                    lst.takeItem(lst.count() - 1)
                while lst.count() < len(slides):
                    lst.addItem(QListWidgetItem())
            prev_sec = ""
            for idx, sl in enumerate(slides):
                trans_tag = f"\n✦ {sl['transition']}" if sl.get("transition") else ""
                hid_tag = " ⊘" if sl.get("hidden") else ""
                sec_raw = str(sl.get("section_title") or "").strip()
                sec_short = (sec_raw[:7] + "…") if len(sec_raw) > 8 else sec_raw
                sec_tag = f"▸{sec_short}\n" if sec_raw and sec_raw != prev_sec else ""
                if sec_raw:
                    prev_sec = sec_raw
                item, s_item = self.slide_list.item(idx), self.sorter_list.item(idx)
                item.setIcon(icon(idx, 142, 80))
                item.setText(f"{sec_tag}{idx + 1}{hid_tag}{trans_tag}")
                item.setToolTip(f"{sec_raw} — Slide {idx + 1}" if sec_raw else "")
                first_txt = next((str(e["text"]).strip().splitlines()[0][:18] for e in (sl.get("elements") or []) if str(e.get("text") or "").strip()), "")
                s_item.setText(f"{idx + 1}{hid_tag}. {first_txt or 'Slide'}")
                if sorter:
                    s_item.setIcon(icon(idx, 220, 124))
                for it in (item, s_item):
                    it.setData(Qt.ItemDataRole.ForegroundRole, QColor("#94A3B8") if sl.get("hidden") else None)
        finally:
            self._suppress = suppressed

    def _refresh_all(self) -> None:
        self._cur_slide()
        self._check_selection()
        self._suppress = True
        try:
            self._refresh_slide_lists()
            self.slide_list.setCurrentRow(self._cur_idx)
            sl = self._cur_slide()
            notes = str(sl.get("notes") or "")
            if self.notes_edit.toPlainText() != notes:
                self.notes_edit.setPlainText(notes)
            tr_raw = str(sl.get("transition") or "")
            tr_val = tr_raw or tr("Không", "None", "없음", lang=self._lang)
            self.prop_trans.setText(tr(f"Hiệu ứng: {tr_val}", f"Transition: {tr_val}", f"전환: {tr_val}", lang=self._lang))
            an_raw = str((self._selected_el or {}).get("animation") or "")
            an_val = an_raw or tr("Không", "None", "없음", lang=self._lang)
            self.prop_anim.setText(tr(f"Hoạt hình: {an_val}", f"Animation: {an_val}", f"애니메이션: {an_val}", lang=self._lang))
            if hasattr(self, "prop_trans_combo"):
                ti = max(0, self.prop_trans_combo.findData(tr_raw))
                self.prop_trans_combo.setCurrentIndex(ti)
                ai = max(0, self.prop_anim_combo.findData(an_raw))
                self.prop_anim_combo.setCurrentIndex(ai)
            if hasattr(self, "prop_trans_spd"):
                tms = int(sl.get("transition_ms") or 500)
                spd_idx = 0 if tms >= 800 else (2 if tms <= 350 else 1)
                self.prop_trans_spd.setCurrentIndex(spd_idx)
            if hasattr(self, "prop_trans_dir"):
                tdir = str(sl.get("transition_dir") or "").strip()
                self.prop_trans_dir.setCurrentIndex(max(0, self.prop_trans_dir.findData(tdir)))
            if hasattr(self, "slide_comments_list"):
                self.slide_comments_list.clear()
                for cm in sl.get("comments") or []:
                    au = str(cm.get("author") or "Reviewer")
                    tx = str(cm.get("text") or "").strip()
                    self.slide_comments_list.addItem(f"[{au}] {tx[:42]}")
            if hasattr(self, "prop_adv_sec"):
                adv_ms = int(sl.get("advance_after_ms") or 0)
                self.prop_adv_sec.setValue(max(0, min(60, int(round(adv_ms / 1000.0)))))
            sel_id = self._selected_el["id"] if self._selected_el else None
            self.canvas.read_only = self._read_only
            self.canvas.set_slide(
                sl,
                self._deck["slide_width_pt"],
                self._deck["slide_height_pt"],
                self._deck.get("media") or {},
                sel_id,
                slide_number=self._cur_idx + 1,
                guides=self._deck.get("guides") or [],
                looks=self._deck.get("looks"),
            )
            self.status_metrics.setText(
                tr(
                    f"Trang chiếu {self._cur_idx + 1} / {len(self._deck['slides'])}  |  {int(self._deck['slide_width_pt'])}x{int(self._deck['slide_height_pt'])} pt",
                    f"Slide {self._cur_idx + 1} / {len(self._deck['slides'])}  |  {int(self._deck['slide_width_pt'])}x{int(self._deck['slide_height_pt'])} pt",
                    f"슬라이드 {self._cur_idx + 1} / {len(self._deck['slides'])}  |  {int(self._deck['slide_width_pt'])}x{int(self._deck['slide_height_pt'])} pt",
                    lang=self._lang,
                )
            )
        finally:
            self._suppress = False

    def _apply_ribbon_font_family(self, fam: str) -> None:
        if self._suppress or self._read_only or self._selected_el is None or not fam.strip():
            return
        self._push_undo_snapshot()
        self._selected_el["font_family"] = fam.strip()
        self._on_mutated()

    def _apply_ribbon_font_pt(self, pt_txt: str) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        try:
            val = max(6.0, min(144.0, float(pt_txt)))
            self._push_undo_snapshot()
            self._selected_el["font_size_pt"] = val
            self._on_mutated()
        except ValueError:
            pass

    def _on_slide_row_changed(self, row: int) -> None:
        if self._suppress or row < 0:
            return
        self._show_slide(row)

    def _on_el_selected(self, el: Any) -> None:
        self._selected_el = el if isinstance(el, dict) else None
        self._panel_el = self._selected_el
        self._suppress = True
        try:
            self.prop_text.setReadOnly(not takes_text(self._selected_el))
            if self._selected_el is not None:
                self.prop_text.setPlainText(str(self._selected_el.get("text") or ""))
                pt_i = int(round(float(self._selected_el.get("font_size_pt", 20.0))))
                self.prop_size.setValue(pt_i)
                if hasattr(self, "prop_bold_btn"):
                    self.prop_bold_btn.setChecked(bool(self._selected_el.get("bold", False)))
                if hasattr(self, "prop_under_btn"):
                    self.prop_under_btn.setChecked(bool(self._selected_el.get("underline", False)))
                if hasattr(self, "prop_strike_btn"):
                    self.prop_strike_btn.setChecked(bool(self._selected_el.get("strike", False)))
                if hasattr(self, "prop_all_caps_btn"):
                    self.prop_all_caps_btn.setChecked(bool(self._selected_el.get("all_caps", False)))
                if hasattr(self, "prop_spc_bef"):
                    self.prop_spc_bef.setValue(max(0, min(48, int(round(float(self._selected_el.get("space_before_pt", 0.0) or 0.0))))))
                if hasattr(self, "prop_spc_aft"):
                    self.prop_spc_aft.setValue(max(0, min(48, int(round(float(self._selected_el.get("space_after_pt", 0.0) or 0.0))))))
                if hasattr(self, "prop_char_sp"):
                    self.prop_char_sp.setValue(max(-5.0, min(20.0, float(self._selected_el.get("char_spacing_pt", 0.0) or 0.0))))
                if hasattr(self, "prop_list_combo"):
                    lk = str(self._selected_el.get("list_kind") or "")
                    self.prop_list_combo.setCurrentIndex(max(0, self.prop_list_combo.findData(lk)))
                if hasattr(self, "prop_valign_combo"):
                    va = str(self._selected_el.get("vertical_align") or "").strip().lower()
                    if not va:
                        va = "top" if self._selected_el.get("kind") == "textbox" else "middle"
                    self.prop_valign_combo.setCurrentIndex(max(0, self.prop_valign_combo.findData(va)))
                if hasattr(self, "prop_fill_op"):
                    fop = float(self._selected_el.get("fill_opacity", 1.0) or 1.0)
                    self.prop_fill_op.setValue(int(round(max(0.1, min(1.0, fop)) * 100)))
                if hasattr(self, "prop_shadow_chk"):
                    self.prop_shadow_chk.setChecked(bool(self._selected_el.get("shadow", False)))
                if hasattr(self, "prop_dash_combo"):
                    ds = str(self._selected_el.get("stroke_dash") or "")
                    self.prop_dash_combo.setCurrentIndex(max(0, self.prop_dash_combo.findData(ds)))
                if hasattr(self, "ribbon_font_combo") and self.ribbon_font_combo is not None:
                    fam = str(self._selected_el.get("font_family") or "Calibri")
                    fi = self.ribbon_font_combo.findText(fam)
                    if fi >= 0:
                        self.ribbon_font_combo.setCurrentIndex(fi)
                if hasattr(self, "ribbon_size_combo") and self.ribbon_size_combo is not None:
                    self.ribbon_size_combo.setCurrentText(str(pt_i))
                if hasattr(self, "prop_anim_combo"):
                    an_raw = str(self._selected_el.get("animation") or "")
                    self.prop_anim_combo.setCurrentIndex(max(0, self.prop_anim_combo.findData(an_raw)))
                    an_val = an_raw or tr("Không", "None", "없음", lang=self._lang)
                    self.prop_anim.setText(tr(f"Hoạt hình: {an_val}", f"Animation: {an_val}", f"애니메이션: {an_val}", lang=self._lang))
                if hasattr(self, "prop_rot"):
                    self.prop_rot.setValue(int(round(float(self._selected_el.get("rotation_deg", 0.0) or 0.0))))
                if hasattr(self, "prop_line_sp"):
                    self.prop_line_sp.setValue(max(0.8, min(3.0, float(self._selected_el.get("line_spacing", 1.0) or 1.0))))
                if hasattr(self, "prop_flip_h"):
                    self.prop_flip_h.setChecked(bool(self._selected_el.get("flip_h", False)))
                if hasattr(self, "prop_flip_v"):
                    self.prop_flip_v.setChecked(bool(self._selected_el.get("flip_v", False)))
                if hasattr(self, "prop_tshadow_chk"):
                    self.prop_tshadow_chk.setChecked(bool(self._selected_el.get("text_shadow", False)))
                if hasattr(self, "prop_arrow_chk"):
                    self.prop_arrow_chk.setChecked(bool(self._selected_el.get("end_arrow", False)))
                if hasattr(self, "prop_start_arrow_chk"):
                    self.prop_start_arrow_chk.setChecked(bool(self._selected_el.get("start_arrow", False)))
                if hasattr(self, "prop_corner_pct"):
                    self.prop_corner_pct.setValue(int(round(max(0.0, min(50.0, float(self._selected_el.get("corner_radius_pct", 0.0) or 0.0))))))
                if hasattr(self, "prop_margin_pt"):
                    self.prop_margin_pt.setValue(int(round(max(0.0, min(48.0, float(self._selected_el.get("margin_left_pt", 0.0) or 0.0))))))
                if hasattr(self, "prop_cols_combo"):
                    tc = max(1, min(3, int(self._selected_el.get("text_columns", 1) or 1)))
                    self.prop_cols_combo.setCurrentIndex(max(0, self.prop_cols_combo.findData(tc)))
                if hasattr(self, "prop_link_lbl"):
                    hl = str(self._selected_el.get("hyperlink") or "").strip()
                    self.prop_link_lbl.setText(f"🔗 {hl}" if hl else "")
                    self.prop_link_lbl.setVisible(bool(hl))
            else:
                self.prop_text.clear()
                if hasattr(self, "prop_bold_btn"):
                    self.prop_bold_btn.setChecked(False)
                if hasattr(self, "prop_under_btn"):
                    self.prop_under_btn.setChecked(False)
                if hasattr(self, "prop_strike_btn"):
                    self.prop_strike_btn.setChecked(False)
                if hasattr(self, "prop_all_caps_btn"):
                    self.prop_all_caps_btn.setChecked(False)
                if hasattr(self, "prop_spc_aft"):
                    self.prop_spc_aft.setValue(0)
                if hasattr(self, "prop_valign_combo"):
                    self.prop_valign_combo.setCurrentIndex(0)
                if hasattr(self, "prop_fill_op"):
                    self.prop_fill_op.setValue(100)
                if hasattr(self, "prop_shadow_chk"):
                    self.prop_shadow_chk.setChecked(False)
                if hasattr(self, "prop_flip_h"):
                    self.prop_flip_h.setChecked(False)
                if hasattr(self, "prop_flip_v"):
                    self.prop_flip_v.setChecked(False)
                if hasattr(self, "prop_dash_combo"):
                    self.prop_dash_combo.setCurrentIndex(0)
                if hasattr(self, "prop_rot"):
                    self.prop_rot.setValue(0)
                if hasattr(self, "prop_line_sp"):
                    self.prop_line_sp.setValue(1.0)
                if hasattr(self, "prop_link_lbl"):
                    self.prop_link_lbl.setVisible(False)
        finally:
            self._suppress = False

    def _apply_prop_text(self) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        if not takes_text(self._selected_el):
            return
        self._push_typing_snapshot(("text", self._selected_el.get("id")))
        self._selected_el["text"] = self.prop_text.toPlainText()
        self._on_mutated()

    def _apply_prop_size(self, sz: int) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["font_size_pt"] = float(sz)
        self._on_mutated()

    def _apply_prop_bold(self, checked: bool) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["bold"] = bool(checked)
        self._on_mutated()

    def _apply_prop_underline(self, checked: bool) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["underline"] = bool(checked)
        self._on_mutated()

    def _apply_prop_strike(self, checked: bool) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["strike"] = bool(checked)
        self._on_mutated()

    def _apply_prop_valign(self, _idx: int) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["vertical_align"] = str(self.prop_valign_combo.currentData() or "top")
        self._on_mutated()

    def _apply_prop_fill_op(self, pct: int) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["fill_opacity"] = round(max(0.1, min(1.0, float(pct) / 100.0)), 2)
        self._on_mutated()

    def _apply_prop_trans_spd(self, _idx: int) -> None:
        if self._suppress or self._read_only:
            return
        self._push_undo_snapshot()
        self._cur_slide()["transition_ms"] = int(self.prop_trans_spd.currentData() or 500)
        self._on_mutated()

    def set_doc_properties(
        self,
        *,
        title: str | None = None,
        author: str | None = None,
        subject: str | None = None,
    ) -> dict[str, str]:
        """Update PowerPoint 16 core deck metadata (<cp:coreProperties>)."""
        self._push_undo_snapshot()
        if title is not None:
            self._deck["doc_title"] = title.strip()
        if author is not None:
            self._deck["doc_author"] = author.strip()
        if subject is not None:
            self._deck["doc_subject"] = subject.strip()
        self._on_mutated()
        return {
            "doc_title": str(self._deck.get("doc_title") or ""),
            "doc_author": str(self._deck.get("doc_author") or ""),
            "doc_subject": str(self._deck.get("doc_subject") or ""),
        }

    def _doc_props_dialog(self) -> None:
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Thuộc tính Bài thuyết trình — HMS-ESHOW", "Presentation Properties — HMS-ESHOW", "프레젠테이션 속성 — HMS-ESHOW", lang=l))
        dlg.resize(400, 180)
        fl = QFormLayout(dlg)
        ed_title = QLineEdit(str(self._deck.get("doc_title") or ""), dlg)
        ed_author = QLineEdit(str(self._deck.get("doc_author") or ""), dlg)
        ed_subj = QLineEdit(str(self._deck.get("doc_subject") or ""), dlg)
        fl.addRow(tr("Tiêu đề (Title):", "Title:", "제목:", lang=l), ed_title)
        fl.addRow(tr("Tác giả (Author):", "Author:", "만든 이:", lang=l), ed_author)
        fl.addRow(tr("Chủ đề (Subject):", "Subject:", "주제:", lang=l), ed_subj)
        ok_b = QPushButton(tr("Lưu thuộc tính", "Save Properties", "속성 저장", lang=l), dlg)
        ok_b.setProperty("accent", True)
        ok_b.clicked.connect(dlg.accept)
        fl.addRow(ok_b)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.set_doc_properties(title=ed_title.text(), author=ed_author.text(), subject=ed_subj.text())
            self.status_left.setText(tr("Đã cập nhật thuộc tính bài thuyết trình", "Presentation properties updated", "프레젠테이션 속성이 업데이트됨", lang=l))

    def _apply_prop_shadow(self, checked: bool) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["shadow"] = bool(checked)
        self._on_mutated()

    def _apply_prop_dash(self, _idx: int) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        dash = str(self.prop_dash_combo.currentData() or "")
        self._push_undo_snapshot()
        self._selected_el["stroke_dash"] = dash
        if dash and not str(self._selected_el.get("stroke_color") or "").strip():
            self._selected_el["stroke_color"] = "#C43E1C"
        self._on_mutated()

    def find_and_replace_all(self, needle: str, repl: str, *, case_sensitive: bool = False) -> int:
        """Replace ``needle`` with ``repl`` across all slides (shapes, tables, speaker notes)."""
        if self._read_only or not needle:
            return 0
        import re as _re

        flags = 0 if case_sensitive else _re.IGNORECASE
        pat = _re.compile(_re.escape(needle), flags)
        total = 0
        # First count to avoid polluting undo stack when 0 matches
        for sl in self._deck.get("slides") or []:
            total += len(pat.findall(str(sl.get("notes") or "")))
            for el in sl.get("elements") or []:
                total += len(pat.findall(str(el.get("text") or "")))
                for row in el.get("table_rows") or []:
                    for cell in row:
                        total += len(pat.findall(str(cell or "")))
        if total <= 0:
            return 0
        self._push_undo_snapshot()
        for sl in self._deck.get("slides") or []:
            if sl.get("notes"):
                sl["notes"] = pat.sub(lambda _m: repl, str(sl["notes"]))
            for el in sl.get("elements") or []:
                if el.get("text"):
                    el["text"] = pat.sub(lambda _m: repl, str(el["text"]))
                if el.get("table_rows"):
                    el["table_rows"] = [
                        [pat.sub(lambda _m: repl, str(c or "")) for c in row]
                        for row in el["table_rows"]
                    ]
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        self.status_left.setText(
            tr(
                f"Đã thay thế {total} vị trí trên toàn bài thuyết trình.",
                f"Replaced {total} match(es) across presentation.",
                f"프레젠테이션 전체에서 {total}개 항목을 바꾸었습니다.",
                lang=self._lang,
            )
        )
        return total

    def _find_replace_dialog(self) -> None:
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Tìm & Thay thế toàn bài — HMS-ESHOW", "Find & Replace — HMS-ESHOW", "찾기 및 바꾸기 — HMS-ESHOW", lang=l))
        fl = QFormLayout(dlg)
        find_in = QLineEdit(dlg)
        rep_in = QLineEdit(dlg)
        chk_case = QCheckBox(tr("Phân biệt HOA/thường", "Match case", "대/소문자 구분", lang=l), dlg)
        fl.addRow(tr("Tìm:", "Find:", "찾기:", lang=l), find_in)
        fl.addRow(tr("Thay bằng:", "Replace with:", "바꿀 내용:", lang=l), rep_in)
        fl.addRow("", chk_case)
        row = QHBoxLayout()
        btn_go = QPushButton(tr("Thay tất cả", "Replace All", "모두 바꾸기", lang=l), dlg)
        btn_go.setProperty("accent", True)
        btn_close = QPushButton(tr("Đóng", "Close", "닫기", lang=l), dlg)
        btn_close.clicked.connect(dlg.reject)

        def _do_rep() -> None:
            cnt = self.find_and_replace_all(find_in.text(), rep_in.text(), case_sensitive=chk_case.isChecked())
            QMessageBox.information(
                dlg,
                "HMS-ESHOW",
                tr(f"Đã thay thế {cnt} kết quả.", f"Replaced {cnt} occurrence(s).", f"{cnt}개 항목을 바꾸었습니다.", lang=l),
            )

        btn_go.clicked.connect(_do_rep)
        row.addWidget(btn_go)
        row.addWidget(btn_close)
        fl.addRow(row)
        dlg.exec()

    def _apply_prop_trans(self, _idx: int) -> None:
        if self._suppress or self._read_only:
            return
        self._push_undo_snapshot()
        self._cur_slide()["transition"] = str(self.prop_trans_combo.currentData() or "")
        self._on_mutated()

    def _apply_prop_trans_dir(self, _idx: int) -> None:
        if self._suppress or self._read_only:
            return
        self._push_undo_snapshot()
        self._cur_slide()["transition_dir"] = str(self.prop_trans_dir.currentData() or "")
        self._on_mutated()

    def set_slide_transition_dir(self, direction: str) -> str:
        """Set PowerPoint 16 transition direction ('', 'l', 'r', 'u', 'd') on current slide."""
        if self._read_only:
            return ""
        clean = direction.strip().lower() if direction.strip().lower() in ("l", "r", "u", "d") else ""
        self._push_undo_snapshot()
        self._cur_slide()["transition_dir"] = clean
        self._on_mutated()
        return clean

    def list_slide_comments(self) -> list[dict[str, Any]]:
        return list(self._cur_slide().get("comments") or [])

    def add_slide_comment(
        self,
        text: str,
        author: str = "HMS Reviewer",
        x_pt: float = 120.0,
        y_pt: float = 90.0,
    ) -> dict[str, Any]:
        """Add an OOXML PowerPoint 16 slide review comment to the active slide."""
        from datetime import datetime as _dt

        clean = text.strip()
        if not clean or self._read_only:
            return {}
        au = author.strip() or "HMS Reviewer"
        initials = "".join(w[0] for w in au.split() if w)[:2].upper() or "HR"
        entry = {
            "author": au,
            "initials": initials,
            "text": clean,
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "date": _dt.now().strftime("%Y-%m-%dT%H:%M:%S.000"),
        }
        self._push_undo_snapshot()
        sl = self._cur_slide()
        sl.setdefault("comments", []).append(entry)
        self._on_mutated()
        return entry

    def delete_slide_comment(self, idx: int) -> bool:
        if self._read_only:
            return False
        cms = self._cur_slide().get("comments") or []
        if not (0 <= int(idx) < len(cms)):
            return False
        self._push_undo_snapshot()
        cms.pop(int(idx))
        self._on_mutated()
        return True

    def _add_slide_comment_prompt(self) -> None:
        if self._read_only:
            return
        txt, ok = QInputDialog.getText(
            self,
            tr("Thêm nhận xét Slide", "Add Slide Comment", "슬라이드 메모 추가", lang=self._lang),
            tr("Nội dung góp ý cho trang chiếu:", "Comment text:", "메모 내용:", lang=self._lang),
        )
        if ok and txt.strip():
            self.add_slide_comment(txt.strip())

    def _delete_selected_slide_comment(self) -> None:
        if hasattr(self, "slide_comments_list"):
            self.delete_slide_comment(self.slide_comments_list.currentRow())

    # ── Round 19 PowerPoint 16 Native OOXML Charts, Theme Accent & Aspect Ratio ──

    def insert_chart(
        self,
        chart_type: str = "bar",
        title: str = "Biểu đồ doanh thu",
        categories: list[str] | None = None,
        series: list[dict[str, Any]] | None = None,
        *,
        x_pt: float = 80.0,
        y_pt: float = 120.0,
        w_pt: float = 460.0,
        h_pt: float = 300.0,
        show_data_labels: bool = False,
        alt_text: str = "",
        legend_pos: str = "",
        cat_axis_title: str = "",
        val_axis_title: str = "",
    ) -> dict[str, Any]:
        """Insert a native PowerPoint 16 OOXML chart (including area_stacked, area_percent, line_markers) with axis titles & legend."""
        if self._read_only:
            return {}
        ctype = str(chart_type or "bar").strip().lower()
        allowed_charts = (
            "bar", "bar_h", "bar_stacked", "bar_percent", "bar_h_stacked", "bar_h_percent",
            "line", "line_markers", "area", "area_stacked", "area_percent",
            "scatter", "radar", "pie", "doughnut",
        )
        if ctype not in allowed_charts:
            ctype = "bar"
        cats = list(categories or ["Q1", "Q2", "Q3", "Q4"])
        ser_list = list(
            series
            or [
                {"name": "Kế hoạch", "values": [120.0, 150.0, 180.0, 210.0], "color": "#185ABD"},
                {"name": "Thực tế", "values": [135.0, 165.0, 195.0, 240.0], "color": "#C43E1C"},
            ]
        )
        el: dict[str, Any] = {
            "id": f"cht_{uuid.uuid4().hex[:6]}",
            "kind": "chart",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "text": "",
            "fill_color": "#FFFFFF",
            "stroke_color": "#CBD5E1",
            "stroke_pt": 1.0,
            "alt_text": str(alt_text or "").strip(),
            "chart": {
                "chart_type": ctype,
                "title": str(title or "").strip(),
                "categories": cats,
                "series": ser_list,
                "show_data_labels": bool(show_data_labels),
                "legend_pos": str(legend_pos or "").strip().lower(),
                "cat_axis_title": str(cat_axis_title or "").strip(),
                "val_axis_title": str(val_axis_title or "").strip(),
            },
        }
        self._push_undo_snapshot()
        self._cur_slide().setdefault("elements", []).append(el)
        self._selected_el = el
        self._on_mutated()
        return el

    def _add_chart_prompt(self) -> None:
        if self._read_only:
            return
        choice, ok = QInputDialog.getItem(
            self,
            tr("Chèn Biểu đồ PowerPoint", "Insert PowerPoint Chart", "차트 삽입", lang=self._lang),
            tr("Chọn loại biểu đồ:", "Select chart type:", "차트 유형 선택:", lang=self._lang),
            ["bar", "bar_h", "bar_stacked", "bar_percent", "bar_h_stacked", "bar_h_percent", "line", "line_markers", "area", "area_stacked", "area_percent", "scatter", "radar", "pie", "doughnut"],
            0,
            False,
        )
        if ok:
            el = self.insert_chart(chart_type=choice, show_data_labels=True)
            if el:
                self.canvas.edit_chart_dialog(el)

    # ── Round 20 PowerPoint 16 Parity: Accessibility Alt-Text & Summary Zoom TOC Slide ──

    def set_element_alt_text(self, text: str) -> str:
        """Set PowerPoint 16 Shape/Chart Accessibility Alt-Text (<p:cNvPr descr='...'>) on selected element."""
        if self._read_only or self._selected_el is None:
            return ""
        clean = str(text or "").strip()
        self._push_undo_snapshot()
        self._selected_el["alt_text"] = clean
        self._on_mutated()
        return clean

    def create_summary_zoom_slide(self, title: str = "Tổng quan nội dung (Summary Zoom)") -> dict[str, Any]:
        """Insert a PowerPoint 16 Summary Zoom navigation slide at index 0 with clickable slide:N cards."""
        if self._read_only:
            return {}
        orig_slides = list(self._deck.get("slides") or [])
        sw = float(self._deck.get("slide_width_pt", 960.0))
        sh = float(self._deck.get("slide_height_pt", 540.0))
        elements: list[dict[str, Any]] = [
            {
                "id": f"sz_hdr_{uuid.uuid4().hex[:5]}",
                "kind": "textbox",
                "x_pt": 48.0,
                "y_pt": 28.0,
                "w_pt": sw - 96.0,
                "h_pt": 52.0,
                "text": str(title or "Summary Zoom").strip(),
                "font_family": "Calibri",
                "font_size_pt": 28.0,
                "bold": True,
                "text_color": "#0F172A",
                "align": "left",
            }
        ]
        n_cards = min(6, len(orig_slides))
        cols = 3 if n_cards >= 3 else max(1, n_cards)
        rows = max(1, (n_cards + cols - 1) // cols)
        gap_x, gap_y = 20.0, 20.0
        grid_x, grid_y = 48.0, 102.0
        grid_w = sw - 96.0
        grid_h = sh - 150.0
        card_w = (grid_w - gap_x * (cols - 1)) / cols
        card_h = min(176.0, (grid_h - gap_y * (rows - 1)) / rows)
        accents = ("#C43E1C", "#185ABD", "#0F766E", "#7C3AED", "#D97706", "#2563EB")
        for idx, sl in enumerate(orig_slides[:n_cards]):
            r_i, c_i = divmod(idx, cols)
            cx = grid_x + c_i * (card_w + gap_x)
            cy = grid_y + r_i * (card_h + gap_y)
            slide_lbl = ""
            for cand in sl.get("elements") or []:
                t = str(cand.get("text") or "").strip()
                if t:
                    slide_lbl = t.splitlines()[0][:44]
                    break
            if not slide_lbl:
                slide_lbl = f"Slide {idx + 2}"
            elements.append(
                {
                    "id": f"sz_card_{idx + 1}_{uuid.uuid4().hex[:4]}",
                    "kind": "roundRect",
                    "x_pt": round(cx, 1),
                    "y_pt": round(cy, 1),
                    "w_pt": round(card_w, 1),
                    "h_pt": round(card_h, 1),
                    "text": f"{idx + 1:02d}  |  {slide_lbl}",
                    "font_family": "Calibri",
                    "font_size_pt": 15.0,
                    "bold": True,
                    "text_color": "#0F172A",
                    "fill_color": "#F8FAFC",
                    "stroke_color": accents[idx % len(accents)],
                    "stroke_pt": 2.0,
                    "corner_radius_pct": 12.0,
                    "shadow": True,
                    "align": "center",
                    "vertical_align": "middle",
                    "hyperlink": f"slide:{idx + 2}",
                    "alt_text": f"Jump to Slide {idx + 2}: {slide_lbl}",
                }
            )
        zoom_slide: dict[str, Any] = {
            "id": f"sl_zoom_{uuid.uuid4().hex[:6]}",
            "bg_color": "#FFFFFF",
            "transition": "fade",
            "notes": "",
            "layout_type": "titleOnly",
            "elements": elements,
        }
        self._push_undo_snapshot()
        self._deck.setdefault("slides", []).insert(0, zoom_slide)
        self._cur_idx = 0
        self._selected_el = elements[1] if len(elements) > 1 else elements[0]
        self._on_mutated()
        return zoom_slide

    # ── Round 21 PowerPoint 16 Parity: Kiosk Loop, Core Category & SmartArt Process Diagram ──

    def set_slideshow_loop(self, enabled: bool = True) -> bool:
        """Enable or disable PowerPoint 16 Slide Show 'Loop continuously until Esc' (<p:showPr loop='1'/>)."""
        if not self._read_only:
            self._push_undo_snapshot()
            self._deck["slideshow_loop"] = bool(enabled)
            self._on_mutated()
        return bool(self._deck.get("slideshow_loop", False))

    def set_doc_category(self, category: str) -> str:
        """Set PowerPoint 16 Core Property Category (<cp:category> in docProps/core.xml)."""
        clean = str(category or "").strip()
        if not self._read_only:
            self._push_undo_snapshot()
            self._deck["doc_category"] = clean
            self._on_mutated()
        return str(self._deck.get("doc_category") or "")

    # ── Round 22 PowerPoint 16 Parity: First Slide Number, AdvanceOnClick, Shape Glow & Org Chart SmartArt ──

    def set_first_slide_number(self, num: int) -> int:
        """Set PowerPoint 16 starting slide number (<p:presentation firstSlideNum='N'/>)."""
        val = max(1, int(num))
        if not self._read_only:
            self._push_undo_snapshot()
            self._deck["first_slide_num"] = val
            self._on_mutated()
        return int(self._deck.get("first_slide_num") or 1)

    def set_slide_advance_on_click(self, enabled: bool) -> bool:
        """Enable or disable advance-on-click (<p:transition advClick='0'/> when False)."""
        if not self._read_only:
            self._push_undo_snapshot()
            self._cur_slide()["disable_advance_on_click"] = not bool(enabled)
            self._on_mutated()
        return not bool(self._cur_slide().get("disable_advance_on_click", False))

    def set_element_glow(self, color_hex: str, radius_pt: float = 8.0, *, element: dict[str, Any] | None = None) -> dict[str, Any]:
        """Apply PowerPoint 16 Shape Glow effect (<a:effectLst><a:glow rad='...'><a:srgbClr .../></a:glow>)."""
        target = element or self._selected_el
        if self._read_only or target is None:
            return {}
        clean = str(color_hex or "").strip()
        if clean and not clean.startswith("#"):
            clean = f"#{clean}"
        rad = max(0.0, min(64.0, float(radius_pt)))
        self._push_undo_snapshot()
        target["glow_color"] = clean if rad > 0.0 else ""
        target["glow_radius_pt"] = rad if clean else 0.0
        self._on_mutated()
        return {"glow_color": target["glow_color"], "glow_radius_pt": target["glow_radius_pt"]}

    def insert_org_chart_diagram(
        self,
        root_label: str,
        children: list[str],
        *,
        title: str = "",
        y_pt: float = 340.0,
    ) -> list[dict[str, Any]]:
        """Insert a PowerPoint 16 SmartArt-style Organization / Hierarchy Chart (root + child nodes + connectors)."""
        clean_kids = [str(c or "").strip() for c in (children or []) if str(c or "").strip()][:5]
        if self._read_only or not str(root_label or "").strip() or not clean_kids:
            return []
        sw = float(self._deck.get("slide_width_pt", 960.0))
        created: list[dict[str, Any]] = []
        top_y = float(y_pt)
        if title.strip():
            created.append(
                {
                    "id": f"org_hdr_{uuid.uuid4().hex[:5]}",
                    "kind": "textbox",
                    "x_pt": 36.0,
                    "y_pt": max(16.0, top_y - 34.0),
                    "w_pt": sw - 72.0,
                    "h_pt": 32.0,
                    "text": title.strip(),
                    "font_family": "Calibri",
                    "font_size_pt": 15.0,
                    "bold": True,
                    "text_color": "#0F172A",
                    "align": "left",
                    "vertical_align": "middle",
                }
            )
        root_w, root_h = 240.0, 44.0
        root_x = (sw - root_w) * 0.5
        created.append(
            {
                "id": f"org_root_{uuid.uuid4().hex[:5]}",
                "kind": "roundRect",
                "x_pt": round(root_x, 1),
                "y_pt": round(top_y, 1),
                "w_pt": root_w,
                "h_pt": root_h,
                "text": str(root_label).strip(),
                "font_family": "Calibri",
                "font_size_pt": 13.0,
                "bold": True,
                "text_color": "#FFFFFF",
                "fill_color": "#185ABD",
                "stroke_color": "#0F3D82",
                "stroke_pt": 1.4,
                "corner_radius_pct": 16.0,
                "shadow": True,
                "align": "center",
                "vertical_align": "middle",
            }
        )
        n = len(clean_kids)
        gap = 16.0
        margin_x = 40.0
        kid_w = max(100.0, (sw - margin_x * 2.0 - gap * (n - 1)) / n)
        kid_h = 46.0
        kid_y = top_y + root_h + 36.0
        bar_y = top_y + root_h + 18.0
        first_cx = margin_x + kid_w * 0.5
        last_cx = margin_x + (n - 1) * (kid_w + gap) + kid_w * 0.5
        if n > 1:
            created.append(
                {
                    "id": f"org_bar_{uuid.uuid4().hex[:5]}",
                    "kind": "line",
                    "x_pt": round(first_cx, 1),
                    "y_pt": round(bar_y, 1),
                    "w_pt": round(max(10.0, last_cx - first_cx), 1),
                    "h_pt": 2.0,
                    "stroke_color": "#64748B",
                    "stroke_pt": 1.6,
                }
            )
        palette = ("#0F766E", "#C43E1C", "#7C3AED", "#D97706", "#2563EB")
        for idx, k_txt in enumerate(clean_kids):
            kx = margin_x + idx * (kid_w + gap)
            created.append(
                {
                    "id": f"org_k{idx + 1}_{uuid.uuid4().hex[:5]}",
                    "kind": "roundRect",
                    "x_pt": round(kx, 1),
                    "y_pt": round(kid_y, 1),
                    "w_pt": round(kid_w, 1),
                    "h_pt": kid_h,
                    "text": k_txt,
                    "font_family": "Calibri",
                    "font_size_pt": 11.5,
                    "bold": True,
                    "text_color": "#0F172A",
                    "fill_color": "#F8FAFC",
                    "stroke_color": palette[idx % len(palette)],
                    "stroke_pt": 1.8,
                    "corner_radius_pct": 14.0,
                    "shadow": True,
                    "align": "center",
                    "vertical_align": "middle",
                }
            )
        self._push_undo_snapshot()
        self._cur_slide().setdefault("elements", []).extend(created)
        self._selected_el = created[1] if title.strip() and len(created) > 1 else created[0]
        self._on_mutated()
        return created

    def insert_process_diagram(
        self,
        steps: list[str],
        *,
        title: str = "",
        y_pt: float = 345.0,
        h_pt: float = 110.0,
    ) -> list[dict[str, Any]]:
        """Insert a PowerPoint 16 SmartArt-style horizontal process diagram (numbered cards + connector arrows)."""
        clean_steps = [str(s or "").strip() for s in (steps or []) if str(s or "").strip()][:6]
        if self._read_only or not clean_steps:
            return []
        sw = float(self._deck.get("slide_width_pt", 960.0))
        margin_x = 36.0
        n = len(clean_steps)
        arrow_w = 24.0 if n > 1 else 0.0
        gap = 8.0
        total_w = sw - margin_x * 2.0
        card_w = max(90.0, (total_w - (n - 1) * (arrow_w + gap * 2.0)) / n)
        palette = ("#185ABD", "#0F766E", "#C43E1C", "#7C3AED", "#D97706", "#2563EB")
        created: list[dict[str, Any]] = []
        if title.strip():
            created.append(
                {
                    "id": f"proc_hdr_{uuid.uuid4().hex[:5]}",
                    "kind": "textbox",
                    "x_pt": margin_x,
                    "y_pt": max(16.0, float(y_pt) - 36.0),
                    "w_pt": total_w,
                    "h_pt": 34.0,
                    "text": title.strip(),
                    "font_family": "Calibri",
                    "font_size_pt": 15.0,
                    "bold": True,
                    "text_color": "#0F172A",
                    "align": "left",
                    "vertical_align": "middle",
                    "margin_top_pt": 2.0,
                    "margin_bottom_pt": 2.0,
                }
            )
        for idx, step_txt in enumerate(clean_steps):
            cx = margin_x + idx * (card_w + arrow_w + gap * 2.0)
            col = palette[idx % len(palette)]
            created.append(
                {
                    "id": f"proc_step_{idx + 1}_{uuid.uuid4().hex[:4]}",
                    "kind": "roundRect",
                    "x_pt": round(cx, 1),
                    "y_pt": round(float(y_pt), 1),
                    "w_pt": round(card_w, 1),
                    "h_pt": round(float(h_pt), 1),
                    "text": f"0{idx + 1}\n{step_txt}",
                    "font_family": "Calibri",
                    "font_size_pt": 13.0,
                    "bold": True,
                    "text_color": "#FFFFFF",
                    "fill_color": col,
                    "stroke_color": col,
                    "stroke_pt": 1.0,
                    "corner_radius_pct": 14.0,
                    "shadow": True,
                    "align": "center",
                    "vertical_align": "middle",
                    "alt_text": f"Process Step {idx + 1}: {step_txt}",
                }
            )
            if idx + 1 < n:
                ax = cx + card_w + gap
                ay = float(y_pt) + float(h_pt) * 0.5 - 12.0
                created.append(
                    {
                        "id": f"proc_arr_{idx + 1}_{uuid.uuid4().hex[:4]}",
                        "kind": "rightArrow",
                        "x_pt": round(ax, 1),
                        "y_pt": round(ay, 1),
                        "w_pt": arrow_w,
                        "h_pt": 24.0,
                        "text": "",
                        "fill_color": "#64748B",
                        "stroke_color": "#475569",
                        "stroke_pt": 0.8,
                    }
                )
        self._push_undo_snapshot()
        self._cur_slide().setdefault("elements", []).extend(created)
        self._selected_el = created[1] if (title.strip() and len(created) > 1) else created[0]
        self._on_mutated()
        return created

    def set_theme_accent(self, hex_color: str) -> str:
        """Set custom accent1 hex color emitted into ppt/theme/theme1.xml."""
        clean = str(hex_color or "").strip()
        if clean and not clean.startswith("#"):
            clean = f"#{clean}"
        if not self._read_only:
            self._push_undo_snapshot()
            self._deck["theme_accent"] = clean
            self._on_mutated()
        return str(self._deck.get("theme_accent") or "")

    def set_aspect_ratio(self, ratio: str) -> tuple[float, float]:
        """Set explicit presentation slide dimensions: '16:9' (960x540 pt) or '4:3' (720x540 pt)."""
        if not self._read_only:
            self._push_undo_snapshot()
            if str(ratio).strip() == "4:3":
                self._deck["slide_width_pt"], self._deck["slide_height_pt"] = 720.0, 540.0
            else:
                self._deck["slide_width_pt"], self._deck["slide_height_pt"] = 960.0, 540.0
            self._on_mutated()
        return (float(self._deck["slide_width_pt"]), float(self._deck["slide_height_pt"]))

    def _apply_prop_anim(self, _idx: int) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["animation"] = str(self.prop_anim_combo.currentData() or "")
        self._on_mutated()

    def _apply_prop_rot(self, deg: int) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["rotation_deg"] = float(deg)
        self._on_mutated()

    def set_element_line_spacing(self, mult: float) -> bool:
        """Set PowerPoint 16 paragraph line spacing multiplier (<a:lnSpc><a:spcPct>) on selected shape."""
        if self._read_only or self._selected_el is None:
            return False
        self._push_undo_snapshot()
        self._selected_el["line_spacing"] = round(max(0.5, min(4.0, float(mult))), 2)
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return True

    def _apply_prop_line_sp(self, val: float) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["line_spacing"] = round(max(0.5, min(4.0, float(val))), 2)
        self._on_mutated()

    def toggle_flip_horizontal(self) -> bool:
        """Toggle PowerPoint 16 horizontal flip (<a:xfrm flipH='1'>) on selected shape."""
        if self._read_only or self._selected_el is None:
            return False
        self._push_undo_snapshot()
        nxt = not bool(self._selected_el.get("flip_h", False))
        self._selected_el["flip_h"] = nxt
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return nxt

    def _apply_prop_flip_h(self, checked: bool) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["flip_h"] = bool(checked)
        self._on_mutated()

    def toggle_flip_vertical(self) -> bool:
        """Toggle PowerPoint 16 vertical flip (<a:xfrm flipV='1'>) on selected shape."""
        if self._read_only or self._selected_el is None:
            return False
        self._push_undo_snapshot()
        nxt = not bool(self._selected_el.get("flip_v", False))
        self._selected_el["flip_v"] = nxt
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return nxt

    def _apply_prop_flip_v(self, checked: bool) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["flip_v"] = bool(checked)
        self._on_mutated()

    def toggle_element_all_caps(self) -> bool:
        """Toggle PowerPoint 16 All Caps (<a:rPr cap='all'>) on selected shape."""
        if self._read_only or self._selected_el is None:
            return False
        self._push_undo_snapshot()
        nxt = not bool(self._selected_el.get("all_caps", False))
        self._selected_el["all_caps"] = nxt
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return nxt

    def _apply_prop_all_caps(self, checked: bool) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["all_caps"] = bool(checked)
        self._on_mutated()

    def set_element_space_after_pt(self, pt: float) -> float:
        """Set PowerPoint 16 paragraph space after (<a:spcAft><a:spcPts>) in pt on selected shape."""
        if self._read_only or self._selected_el is None:
            return 0.0
        val = round(max(0.0, min(72.0, float(pt))), 1)
        self._push_undo_snapshot()
        self._selected_el["space_after_pt"] = val
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return val

    def _apply_prop_spc_aft(self, pt: int) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["space_after_pt"] = float(max(0, min(72, int(pt))))
        self._on_mutated()

    def set_element_space_before_pt(self, pt: float) -> float:
        """Set PowerPoint 16 paragraph space before (<a:spcBef><a:spcPts>) in pt on selected shape."""
        if self._read_only or self._selected_el is None:
            return 0.0
        val = round(max(0.0, min(72.0, float(pt))), 1)
        self._push_undo_snapshot()
        self._selected_el["space_before_pt"] = val
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return val

    def _apply_prop_spc_bef(self, pt: int) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["space_before_pt"] = float(max(0, min(72, int(pt))))
        self._on_mutated()

    def set_element_char_spacing_pt(self, pt: float) -> float:
        """Set PowerPoint 16 character spacing (<a:rPr spc='...'>) in pt on selected shape."""
        if self._read_only or self._selected_el is None:
            return 0.0
        val = round(max(-20.0, min(100.0, float(pt))), 1)
        self._push_undo_snapshot()
        self._selected_el["char_spacing_pt"] = val
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return val

    def _apply_prop_char_sp(self, val: float) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["char_spacing_pt"] = round(max(-20.0, min(100.0, float(val))), 1)
        self._on_mutated()

    def set_element_list_kind(self, kind: str) -> str:
        """Set PowerPoint 16 paragraph list mode ('', 'bullet', or 'numbered' -> <a:buAutoNum>)."""
        if self._read_only or self._selected_el is None:
            return ""
        clean = kind if kind in ("", "bullet", "numbered") else ""
        self._push_undo_snapshot()
        self._selected_el["list_kind"] = clean
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return clean

    def _apply_prop_list_kind(self, _idx: int) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["list_kind"] = str(self.prop_list_combo.currentData() or "")
        self._on_mutated()

    def set_element_fill_gradient(self, end_hex: str, angle_deg: float = 90.0) -> str:
        """Configure PowerPoint 16 two-stop gradient fill (<a:gradFill>) on the selected shape."""
        if self._read_only or self._selected_el is None:
            return ""
        clean = str(end_hex or "").strip()
        self._push_undo_snapshot()
        if clean and not str(self._selected_el.get("fill_color") or "").strip():
            self._selected_el["fill_color"] = "#1144AA"
        self._selected_el["fill_gradient_end"] = clean
        self._selected_el["fill_gradient_angle_deg"] = float(angle_deg) % 360.0
        self._on_mutated()
        return clean

    def _shape_gradient_dialog(self) -> None:
        if self._read_only or self._selected_el is None:
            return
        col = QColorDialog.getColor(
            QColor(str(self._selected_el.get("fill_gradient_end") or "#CCEEFF")),
            self,
            tr("Chọn màu kết thúc chuyển màu khối", "Pick Shape Gradient End Color", "도형 그라데이션 끝 색", lang=self._lang),
        )
        if col.isValid():
            self.set_element_fill_gradient(col.name(), angle_deg=45.0)

    def toggle_element_text_shadow(self, enabled: bool | None = None) -> bool:
        """Toggle PowerPoint 16 text shadow (<a:rPr><a:effectLst><a:outerShdw>) on selected element."""
        if self._read_only or self._selected_el is None:
            return False
        nxt = (not bool(self._selected_el.get("text_shadow", False))) if enabled is None else bool(enabled)
        self._push_undo_snapshot()
        self._selected_el["text_shadow"] = nxt
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return nxt

    def _apply_prop_tshadow(self, checked: bool) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["text_shadow"] = bool(checked)
        self._on_mutated()

    def set_element_text_columns(self, cols: int) -> int:
        """Set PowerPoint 16 multi-column text box layout (1..3 -> <a:bodyPr numCol>)."""
        if self._read_only or self._selected_el is None:
            return 1
        clean = max(1, min(3, int(cols)))
        self._push_undo_snapshot()
        self._selected_el["text_columns"] = clean
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return clean

    def _apply_prop_cols(self, _idx: int) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["text_columns"] = max(1, min(3, int(self.prop_cols_combo.currentData() or 1)))
        self._on_mutated()

    def toggle_line_end_arrow(self, enabled: bool | None = None) -> bool:
        """Toggle PowerPoint 16 line connector end arrowhead (<a:tailEnd type='triangle'/>)."""
        if self._read_only or self._selected_el is None:
            return False
        nxt = (not bool(self._selected_el.get("end_arrow", False))) if enabled is None else bool(enabled)
        self._push_undo_snapshot()
        self._selected_el["end_arrow"] = nxt
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return nxt

    def _apply_prop_arrow(self, checked: bool) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["end_arrow"] = bool(checked)
        self._on_mutated()

    def toggle_line_start_arrow(self, enabled: bool | None = None) -> bool:
        """Toggle PowerPoint 16 line connector start arrowhead (<a:headEnd type='triangle'/>)."""
        if self._read_only or self._selected_el is None:
            return False
        nxt = (not bool(self._selected_el.get("start_arrow", False))) if enabled is None else bool(enabled)
        self._push_undo_snapshot()
        self._selected_el["start_arrow"] = nxt
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return nxt

    def _apply_prop_start_arrow(self, checked: bool) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["start_arrow"] = bool(checked)
        self._on_mutated()

    def set_corner_radius_pct(self, pct: float) -> float:
        """Set PowerPoint 16 roundRect corner adjustment (<a:gd name='adj' fmla='val ...'/>; 0..50%)."""
        if self._read_only or self._selected_el is None:
            return 0.0
        clean = round(max(0.0, min(50.0, float(pct))), 1)
        self._push_undo_snapshot()
        self._selected_el["corner_radius_pct"] = clean
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return clean

    def _apply_prop_corner_pct(self, val: int) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        self._push_undo_snapshot()
        self._selected_el["corner_radius_pct"] = float(max(0, min(50, int(val))))
        self._on_mutated()

    def set_text_margins_pt(self, left: float, top: float | None = None, right: float | None = None, bottom: float | None = None) -> tuple[float, float, float, float]:
        """Set PowerPoint 16 text box inner margins (<a:bodyPr lIns/tIns/rIns/bIns>)."""
        if self._read_only or self._selected_el is None:
            return (0.0, 0.0, 0.0, 0.0)
        ml = round(max(0.0, min(72.0, float(left))), 1)
        mt = round(max(0.0, min(72.0, float(ml if top is None else top))), 1)
        mr = round(max(0.0, min(72.0, float(ml if right is None else right))), 1)
        mb = round(max(0.0, min(72.0, float(mt if bottom is None else bottom))), 1)
        self._push_undo_snapshot()
        self._selected_el["margin_left_pt"] = ml
        self._selected_el["margin_top_pt"] = mt
        self._selected_el["margin_right_pt"] = mr
        self._selected_el["margin_bottom_pt"] = mb
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return (ml, mt, mr, mb)

    def _apply_prop_margin_pt(self, val: int) -> None:
        if self._suppress or self._read_only or self._selected_el is None:
            return
        v = float(max(0, min(48, int(val))))
        self._push_undo_snapshot()
        self._selected_el["margin_left_pt"] = v
        self._selected_el["margin_right_pt"] = v
        self._selected_el["margin_top_pt"] = round(v * 0.67, 1) if v > 0 else 0.0
        self._selected_el["margin_bottom_pt"] = round(v * 0.67, 1) if v > 0 else 0.0
        self._on_mutated()

    def set_slide_section(self, title: str) -> str:
        """Assign PowerPoint 16 slide section title (<p14:sectionLst>) starting at current slide."""
        if self._read_only:
            return ""
        clean = str(title or "").strip()
        self._push_undo_snapshot()
        self._cur_slide()["section_title"] = clean
        self._on_mutated()
        return clean

    def set_slide_advance_after_ms(self, ms: int) -> int:
        """Configure PowerPoint 16 auto-advance slide timer (<p:transition advTm='...'>)."""
        if self._read_only:
            return 0
        clean = max(0, min(600000, int(ms)))
        self._push_undo_snapshot()
        self._cur_slide()["advance_after_ms"] = clean
        self._on_mutated()
        return clean

    def _apply_prop_adv_sec(self, sec: int) -> None:
        if self._suppress or self._read_only:
            return
        self._push_undo_snapshot()
        self._cur_slide()["advance_after_ms"] = max(0, int(sec)) * 1000
        self._on_mutated()

    def _push_undo_snapshot(self) -> None:
        if self._read_only:
            return
        self._undo_stack.append((copy.deepcopy(self._deck), self._cur_idx))
        if len(self._undo_stack) > 50:
            self._undo_stack = self._undo_stack[-50:]
        self._redo_stack.clear()
        self._typing = None

    def _push_typing_snapshot(self, what: tuple[str, Any]) -> None:
        """One undo step for the letters typed into one text without a longer pause."""
        now = time.monotonic()
        if self._typing is None or self._typing[0] != what or now - self._typing[1] > 2.0:
            self._push_undo_snapshot()
        self._typing = (what, now)

    def _undo(self) -> None:
        if self._read_only or not self._undo_stack:
            return
        self._redo_stack.append((copy.deepcopy(self._deck), self._cur_idx))
        deck, idx = self._undo_stack.pop()
        self._deck = deck
        self._cur_idx = max(0, min(idx, len(self._deck["slides"]) - 1))
        self._typing = None
        self._on_mutated()

    def _redo(self) -> None:
        if self._read_only or not self._redo_stack:
            return
        self._undo_stack.append((copy.deepcopy(self._deck), self._cur_idx))
        deck, idx = self._redo_stack.pop()
        self._deck = deck
        self._cur_idx = max(0, min(idx, len(self._deck["slides"]) - 1))
        self._typing = None
        self._on_mutated()

    def _install_ppoint_shortcuts(self) -> None:
        self._ppt_shortcuts: list[QShortcut] = []

        def _sc(seq: str, cb) -> None:
            s = QShortcut(QKeySequence(seq), self)
            s.activated.connect(cb)
            self._ppt_shortcuts.append(s)

        _sc("F5", lambda: self._start_slideshow(0))
        _sc("Shift+F5", lambda: self._start_slideshow(self._cur_idx))
        _sc("Ctrl+M", lambda: self._on_command("ppt.new_slide"))
        _sc("Ctrl+D", self._duplicate_selected_or_slide)
        _sc("Ctrl+Z", self._undo)
        _sc("Ctrl+Y", self._redo)
        _sc("Ctrl+B", lambda: self._on_command("ppt.bold"))
        _sc("Ctrl+I", lambda: self._on_command("ppt.italic"))
        _sc("Ctrl+U", lambda: self._on_command("ppt.underline"))
        _sc("Ctrl+K", lambda: self._on_command("ppt.hyperlink"))
        _sc("Ctrl+F", lambda: self._on_command("ppt.find_replace"))
        _sc("Ctrl+H", lambda: self._on_command("ppt.find_replace"))

    def _duplicate_selected_or_slide(self) -> None:
        if self._read_only:
            return
        if self._selected_el is not None:
            self._on_command("ppt.dup_el")
        else:
            self._on_command("ppt.dup_slide")

    def _move_slide(self, delta: int) -> None:
        if self._read_only:
            return
        slides = self._deck["slides"]
        nxt = self._cur_idx + delta
        if 0 <= nxt < len(slides):
            self._push_undo_snapshot()
            slides[self._cur_idx], slides[nxt] = slides[nxt], slides[self._cur_idx]
            self._cur_idx = nxt
            self._on_mutated()

    def _show_slide_context_menu(self, pos: QPoint) -> None:
        l = self._lang
        menu = QMenu(self)
        act_new = menu.addAction(tr("Slide mới (Ctrl+M)", "New Slide (Ctrl+M)", "새 슬라이드 (Ctrl+M)", lang=l))
        act_dup = menu.addAction(tr("Nhân đôi Slide", "Duplicate Slide", "슬라이드 복제", lang=l))
        menu.addSeparator()
        act_up = menu.addAction(tr("Chuyển lên trên", "Move Slide Up", "위로 이동", lang=l))
        act_dn = menu.addAction(tr("Chuyển xuống dưới", "Move Slide Down", "아래로 이동", lang=l))
        act_up.setEnabled(self._cur_idx > 0)
        act_dn.setEnabled(self._cur_idx + 1 < len(self._deck["slides"]))
        is_hid = bool(self._cur_slide().get("hidden"))
        act_hide = menu.addAction(
            tr("Hiện lại Slide", "Unhide Slide", "슬라이드 숨기기 해제", lang=l)
            if is_hid
            else tr("Ẩn Slide khi trình chiếu", "Hide Slide", "슬라이드 숨기기", lang=l)
        )
        act_sec = menu.addAction(tr("Đặt Phân mục Slide (Section)...", "Set Slide Section...", "슬라이드 구역 설정...", lang=l))
        menu.addSeparator()
        act_del = menu.addAction(tr("Xóa Slide", "Delete Slide", "슬라이드 삭제", lang=l))
        act_del.setEnabled(len(self._deck["slides"]) > 1)
        chosen = menu.exec(self.slide_list.mapToGlobal(pos))
        if chosen is act_new:
            self._on_command("ppt.new_slide")
        elif chosen is act_dup:
            self._on_command("ppt.dup_slide")
        elif chosen is act_up:
            self._move_slide(-1)
        elif chosen is act_dn:
            self._move_slide(1)
        elif chosen is act_hide:
            self.toggle_hide_slide()
        elif chosen is act_sec:
            cur_sec = str(self._cur_slide().get("section_title") or "")
            name, ok = QInputDialog.getText(
                self,
                tr("Phân mục Slide (Section)", "Slide Section", "슬라이드 구역", lang=l),
                tr("Tên phân mục (để trống để bỏ):", "Section name (empty to clear):", "구역 이름:", lang=l),
                text=cur_sec,
            )
            if ok:
                self.set_slide_section(name)
        elif chosen is act_del:
            self._on_command("ppt.del_slide")

    def _show_canvas_context_menu(self, pos: QPoint) -> None:
        l = self._lang
        menu = QMenu(self)
        if self._selected_el is not None:
            act_dup = menu.addAction(tr("Nhân bản khối (Ctrl+D)", "Duplicate Shape (Ctrl+D)", "도형 복제 (Ctrl+D)", lang=l))
            act_front = menu.addAction(tr("Đưa lên trên cùng", "Bring to Front", "맨 앞으로 가져오기", lang=l))
            act_back = menu.addAction(tr("Đưa ra sau cùng", "Send to Back", "맨 뒤로 보내기", lang=l))
            act_flip = menu.addAction(tr("Lật ngang khối (Flip H)", "Flip Horizontal", "좌우 대칭", lang=l))
            act_flip_v = menu.addAction(tr("Lật dọc khối (Flip V)", "Flip Vertical", "상하 대칭", lang=l))
            amenu = menu.addMenu(tr("Căn chỉnh trên Slide", "Align on Slide", "슬라이드에 맞춤", lang=l))
            a_left = amenu.addAction(tr("Sát trái", "Align Left", "왼쪽 맞춤", lang=l))
            a_hc = amenu.addAction(tr("Giữa ngang", "Align Center", "가로 가운데", lang=l))
            a_right = amenu.addAction(tr("Sát phải", "Align Right", "오른쪽 맞춤", lang=l))
            a_top = amenu.addAction(tr("Sát trên", "Align Top", "위쪽 맞춤", lang=l))
            a_vc = amenu.addAction(tr("Giữa dọc", "Align Middle", "세로 가운데", lang=l))
            a_bot = amenu.addAction(tr("Sát dưới", "Align Bottom", "아래쪽 맞춤", lang=l))
            act_edit_tbl = None
            if self._selected_el.get("kind") == "table":
                act_edit_tbl = menu.addAction(tr("Chỉnh sửa Bảng...", "Edit Table...", "표 편집...", lang=l))
            act_edit_chart = None
            if self._selected_el.get("kind") == "chart":
                act_edit_chart = menu.addAction(tr("Sửa dữ liệu biểu đồ...", "Edit Chart Data...", "차트 데이터 편집...", lang=l))
            menu.addSeparator()
            act_link = menu.addAction(tr("Liên kết khối (Ctrl+K)...", "Shape Hyperlink (Ctrl+K)...", "도형 링크 (Ctrl+K)...", lang=l))
            act_fill = menu.addAction(tr("Màu nền khối...", "Shape Fill...", "도형 채우기...", lang=l))
            act_txt = menu.addAction(tr("Màu chữ...", "Text Color...", "텍스트 색...", lang=l))
            menu.addSeparator()
            act_del = menu.addAction(tr("Xóa khối (Del)", "Delete Shape (Del)", "도형 삭제 (Del)", lang=l))
            chosen = menu.exec(self.canvas.mapToGlobal(pos))
            if chosen is act_dup:
                self._on_command("ppt.dup_el")
            elif chosen is act_front:
                self._on_command("ppt.bring_front")
            elif chosen is act_back:
                self._on_command("ppt.send_back")
            elif chosen is act_flip:
                self.toggle_flip_horizontal()
            elif chosen is act_flip_v:
                self.toggle_flip_vertical()
            elif chosen is a_left:
                self._on_command("ppt.el_align_left")
            elif chosen is a_hc:
                self._on_command("ppt.el_align_hcenter")
            elif chosen is a_right:
                self._on_command("ppt.el_align_right")
            elif chosen is a_top:
                self._on_command("ppt.el_align_top")
            elif chosen is a_vc:
                self._on_command("ppt.el_align_vcenter")
            elif chosen is a_bot:
                self._on_command("ppt.el_align_bottom")
            elif act_edit_tbl is not None and chosen is act_edit_tbl:
                self.canvas.edit_table_dialog(self._selected_el)
            elif act_edit_chart is not None and chosen is act_edit_chart:
                self.canvas.edit_chart_dialog(self._selected_el)
            elif chosen is act_link:
                self._on_command("ppt.hyperlink")
            elif chosen is act_fill:
                self._on_command("ppt.fill_color")
            elif chosen is act_txt:
                self._on_command("ppt.text_color")
            elif chosen is act_del:
                self._on_command("ppt.del_el")
        else:
            act_tb = menu.addAction(tr("Chèn hộp văn bản", "Insert Text Box", "텍스트 상자 삽입", lang=l))
            act_ns = menu.addAction(tr("Slide mới (Ctrl+M)", "New Slide (Ctrl+M)", "새 슬라이드 (Ctrl+M)", lang=l))
            act_bg = menu.addAction(tr("Màu nền Slide...", "Slide Background...", "슬라이드 배경색...", lang=l))
            menu.addSeparator()
            act_play = menu.addAction(tr("Trình chiếu từ Slide này (Shift+F5)", "Play from Current (Shift+F5)", "현재 슬라이드부터 (Shift+F5)", lang=l))
            chosen = menu.exec(self.canvas.mapToGlobal(pos))
            if chosen is act_tb:
                self._add_shape("textbox")
            elif chosen is act_ns:
                self._on_command("ppt.new_slide")
            elif chosen is act_bg:
                self._on_command("ppt.slide_bg")
            elif chosen is act_play:
                self._start_slideshow(self._cur_idx)

    def on_zoom_changed(self, pct: int) -> None:
        if hasattr(self, "canvas"):
            self.canvas.set_zoom_percent(pct)

    def _on_notes_changed(self) -> None:
        if self._suppress or self._read_only:
            return
        self._push_typing_snapshot(("notes", self._cur_idx))
        self._cur_slide()["notes"] = self.notes_edit.toPlainText()
        self.set_dirty(True)

    def _on_mutated(self) -> None:
        self.set_dirty(True)
        self._refresh_all()
        if (self._lan_hub is not None or self._lan_client is not None) and not self._read_only:
            self.broadcast_lan_change({"type": "deck_sync", "deck": self._deck})

    def _add_shape(self, kind: str) -> None:
        if self._read_only:
            return
        self._push_undo_snapshot()
        el = {
            "id": f"el_{uuid.uuid4().hex[:6]}",
            "kind": kind,
            "x_pt": 180.0,
            "y_pt": 170.0,
            "w_pt": 240.0,
            "h_pt": 110.0,
            "text": "Văn bản" if kind == "textbox" else "Khối mới",
            "font_family": "Calibri",
            "font_size_pt": 18.0,
            "bold": False,
            "italic": False,
            "strike": False,
            "text_color": _text_color(str(self._cur_slide().get("bg_color") or "#FFFFFF")) if kind == "textbox" else "#1F1F1F",
            "align": "center",
            "vertical_align": "top" if kind == "textbox" else "middle",
            "fill_color": "" if kind == "textbox" else "#FCECE7",
            "fill_opacity": 1.0,
            "stroke_color": "" if kind == "textbox" else "#C43E1C",
            "stroke_pt": 1.6,
        }
        self._cur_slide()["elements"].append(el)
        self._selected_el = el
        self._on_mutated()

    def set_shape_hyperlink(self, url: str) -> bool:
        """Attach or clear a PowerPoint 16 external hyperlink (<a:hlinkClick>) on the selected shape."""
        if self._read_only or self._selected_el is None:
            return False
        self._push_undo_snapshot()
        self._selected_el["hyperlink"] = url.strip()
        self._on_el_selected(self._selected_el)
        self._on_mutated()
        return True

    def set_slide_gradient(
        self,
        start_hex: str,
        end_hex: str,
        *,
        apply_all: bool = False,
        angle_deg: float = 90.0,
    ) -> None:
        """Apply a 2-stop PowerPoint 16 gradient slide background (<a:gradFill>) with angle."""
        if self._read_only:
            return
        self._push_undo_snapshot()
        clean_ang = float(angle_deg) % 360.0
        targets = self._deck["slides"] if apply_all else [self._cur_slide()]
        for sl in targets:
            sl["bg_color"] = start_hex.strip() or "#FFFFFF"
            sl["bg_gradient_end"] = end_hex.strip()
            sl["bg_image_name"] = ""
            sl["bg_gradient_angle_deg"] = clean_ang
        self._on_mutated()

    def _slide_gradient_dialog(self) -> None:
        l = self._lang
        presets = [
            (tr("Tím phấn → Kem ấm (Dọc 90°)", "Soft Lavender → Warm Cream (90°)", "라벤더 → 크림 (90°)", lang=l), "#F8F2FD", "#F0E8E2", 90.0),
            (tr("Xanh da trời → Trắng (Chéo 135°)", "Sky Blue → White (Diagonal 135°)", "하늘 → 흰색 (135°)", lang=l), "#DBEAFE", "#FFFFFF", 135.0),
            (tr("Cam HMS → Vàng nhạt (Ngang 0°)", "HMS Coral → Soft Gold (Horiz 0°)", "코랄 → 연노랑 (0°)", lang=l), "#FFE4D6", "#FEF9C3", 0.0),
            (tr("Đêm Navy → Xám đá (Chéo 45°)", "Midnight Navy → Slate (45°)", "네이비 → 슬레이트 (45°)", lang=l), "#0F172A", "#334155", 45.0),
            (tr("Tùy chọn 2 màu...", "Custom 2 Colors...", "사용자 지정 2색...", lang=l), "", "", 90.0),
            (tr("Tắt nền chuyển sắc (Màu đơn)", "Clear Gradient (Solid Fill)", "그라데이션 해제", lang=l), "CLEAR", "", 90.0),
        ]
        labels = [p[0] for p in presets]
        choice, ok = QInputDialog.getItem(
            self,
            tr("Nền chuyển sắc Slide — HMS-ESHOW", "Gradient Slide Background — HMS-ESHOW", "슬라이드 그라데이션 배경", lang=l),
            tr("Chọn kiểu chuyển sắc:", "Choose gradient preset:", "그라데이션 선택:", lang=l),
            labels,
            0,
            False,
        )
        if not ok or choice not in labels:
            return
        _lbl, c1, c2, ang = presets[labels.index(choice)]
        if c1 == "CLEAR":
            self.set_slide_gradient(str(self._cur_slide().get("bg_color") or "#FFFFFF"), "")
            return
        if not c1:
            col1 = QColorDialog.getColor(QColor(str(self._cur_slide().get("bg_color") or "#F8F2FD")), self, tr("Màu bắt đầu (Trên)", "Start Color (Top)", "시작 색", lang=l))
            if not col1.isValid():
                return
            col2 = QColorDialog.getColor(QColor(str(self._cur_slide().get("bg_gradient_end") or "#F0E8E2")), self, tr("Màu kết thúc (Dưới)", "End Color (Bottom)", "끝 색", lang=l))
            if not col2.isValid():
                return
            c1, c2 = col1.name(), col2.name()
        self.set_slide_gradient(c1, c2, angle_deg=ang)

    def toggle_hide_slide(self) -> bool:
        """Toggle PowerPoint 16 Hide Slide flag (<p:sld show=\"0\">) on the active slide."""
        if self._read_only:
            return False
        self._push_undo_snapshot()
        sl = self._cur_slide()
        sl["hidden"] = not bool(sl.get("hidden", False))
        self._on_mutated()
        return bool(sl["hidden"])

    def set_slide_header_footer(
        self,
        *,
        footer_text: str,
        show_slide_number: bool,
        date_text: str | None = None,
        apply_all: bool = False,
    ) -> None:
        """Configure PowerPoint 16-compatible slide date, footer, and slide number placeholders."""
        if self._read_only:
            return
        self._push_undo_snapshot()
        targets = self._deck["slides"] if apply_all else [self._cur_slide()]
        for sl in targets:
            sl["footer_text"] = footer_text.strip()
            sl["show_slide_number"] = bool(show_slide_number)
            if date_text is not None:
                sl["date_text"] = date_text.strip()
        self._on_mutated()

    def _header_footer_dialog(self) -> None:
        from PySide6.QtWidgets import QCheckBox, QDialogButtonBox

        l = self._lang
        sl = self._cur_slide()
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Đầu trang & Chân trang Slide — HMS-ESHOW", "Slide Header & Footer — HMS-ESHOW", "슬라이드 머리글 및 바닥글 — HMS-ESHOW", lang=l))
        dlg.resize(400, 215)
        lay = QVBoxLayout(dlg)
        chk_num = QCheckBox(tr("Hiển thị số trang chiếu (Slide number)", "Show slide number", "슬라이드 번호 표시", lang=l), dlg)
        chk_num.setChecked(bool(sl.get("show_slide_number", False)))
        lay.addWidget(chk_num)
        dt_lbl = QLabel(tr("Ngày / Giờ (Date placeholder):", "Date and time text:", "날짜 및 시간:", lang=l), dlg)
        dt_in = QLineEdit(str(sl.get("date_text") or ""), dlg)
        dt_in.setPlaceholderText("2026-12-04")
        lay.addWidget(dt_lbl)
        lay.addWidget(dt_in)
        ftr_lbl = QLabel(tr("Nội dung chân trang (Footer):", "Footer text:", "바닥글 텍스트:", lang=l), dlg)
        ftr_in = QLineEdit(str(sl.get("footer_text") or ""), dlg)
        ftr_in.setPlaceholderText(tr("Ví dụ: Bản trình bày HMS-ESHOW 2026", "e.g. HMS-ESHOW Presentation 2026", "예: HMS-ESHOW 프레젠테이션 2026", lang=l))
        lay.addWidget(ftr_lbl)
        lay.addWidget(ftr_in)
        btn_row = QHBoxLayout()
        btn_one = QPushButton(tr("Áp dụng Slide này", "Apply to Slide", "현재 슬라이드에 적용", lang=l), dlg)
        btn_all = QPushButton(tr("Áp dụng cho tất cả", "Apply to All", "모두 적용", lang=l), dlg)
        btn_all.setProperty("accent", True)
        btn_cancel = QPushButton(tr("Hủy", "Cancel", "취소", lang=l), dlg)
        mode = {"apply": None}
        btn_one.clicked.connect(lambda: (mode.__setitem__("apply", "one"), dlg.accept()))
        btn_all.clicked.connect(lambda: (mode.__setitem__("apply", "all"), dlg.accept()))
        btn_cancel.clicked.connect(dlg.reject)
        btn_row.addWidget(btn_one)
        btn_row.addWidget(btn_all)
        btn_row.addWidget(btn_cancel)
        lay.addLayout(btn_row)
        _ = QDialogButtonBox  # keep import clean if extended later
        if dlg.exec() == QDialog.DialogCode.Accepted and mode["apply"]:
            self.set_slide_header_footer(
                footer_text=ftr_in.text(),
                show_slide_number=chk_num.isChecked(),
                date_text=dt_in.text(),
                apply_all=(mode["apply"] == "all"),
            )

    def _ribbon_actions(self) -> dict[str, Callable[[], object]]:
        """Buttons that call one function each; the longer ones are in the command function below."""
        return {
            **self._extra_actions(),
            "ppt.text_shadow": self.toggle_element_text_shadow,
            "ppt.bullets": lambda: self._toggle_list("bullet"),
            "ppt.numbering": lambda: self._toggle_list("numbered"),
            "ppt.line_spacing": self._cycle_line_spacing,
            "ppt.org_chart": self._insert_org_chart_prompt,
            "ppt.process": self._insert_process_prompt,
            "ppt.advance_after": self._advance_after_prompt,
            "ppt.loop": self._toggle_slideshow_loop,
            "ppt.export_handout": self._export_handout_pdf_dialog,
            "ppt.flip_h": self.toggle_flip_horizontal,
            "ppt.flip_v": self.toggle_flip_vertical,
            "ppt.add_comment": self._add_slide_comment_prompt,
            "ppt.zoom_in": lambda: self.zoom_slider.setValue(self.zoom_slider.value() + 10),
            "ppt.zoom_out": lambda: self.zoom_slider.setValue(self.zoom_slider.value() - 10),
            "ppt.zoom_100": lambda: self.zoom_slider.setValue(100),
            "ppt.advance_click": self._toggle_advance_on_click,
        }

    def _toggle_list(self, kind: str) -> None:
        if self._selected_el is not None:
            self.set_element_list_kind("" if str(self._selected_el.get("list_kind") or "") == kind else kind)

    def _cycle_line_spacing(self) -> None:
        if self._selected_el is None:
            return
        steps = (1.0, 1.5, 2.0)
        cur = float(self._selected_el.get("line_spacing") or 1.0)
        self.set_element_line_spacing(next((s for s in steps if s > cur + 0.01), steps[0]))

    def _toggle_slideshow_loop(self) -> None:
        on = self.set_slideshow_loop(not bool(self._deck.get("slideshow_loop", False)))
        self.status_left.setText(
            tr("Chiếu lặp lại: Bật", "Loop show: ON", "반복 재생: 켜짐", lang=self._lang)
            if on
            else tr("Chiếu lặp lại: Tắt", "Loop show: OFF", "반복 재생: 꺼짐", lang=self._lang)
        )

    def _toggle_advance_on_click(self) -> None:
        on = self.set_slide_advance_on_click(bool(self._cur_slide().get("disable_advance_on_click", False)))
        self.status_left.setText(
            tr("Bấm chuột để sang trang: Bật", "Advance on click: ON", "클릭 시 전환: 켜짐", lang=self._lang)
            if on
            else tr("Bấm chuột để sang trang: Tắt", "Advance on click: OFF", "클릭 시 전환: 꺼짐", lang=self._lang)
        )

    def _advance_after_prompt(self) -> None:
        if self._read_only:
            return
        sec, ok = QInputDialog.getDouble(
            self,
            tr("Tự chuyển trang", "Advance Slide", "자동 전환", lang=self._lang),
            tr("Sang trang sau số giây (0 = không tự chuyển):", "Seconds until the next slide (0 = off):", "다음 슬라이드까지 초 (0 = 끔):", lang=self._lang),
            float(self._cur_slide().get("advance_after_ms") or 0) / 1000.0,
            0.0,
            60.0,
            1,
        )
        if ok:
            self.set_slide_advance_after_ms(int(round(sec * 1000)))
            self.prop_adv_sec.blockSignals(True)
            self.prop_adv_sec.setValue(int(round(sec)))
            self.prop_adv_sec.blockSignals(False)

    def _ask_lines(self, title: str, label: str, sample: str) -> list[str]:
        if self._read_only:
            return []
        txt, ok = QInputDialog.getMultiLineText(self, title, label, sample)
        return [ln.strip() for ln in txt.splitlines() if ln.strip()] if ok else []

    def _insert_org_chart_prompt(self) -> None:
        l = self._lang
        names = self._ask_lines(
            tr("Sơ đồ tổ chức", "Org Chart", "조직도", lang=l),
            tr("Dòng đầu là cấp trên, mỗi dòng sau một bộ phận (nhiều nhất 5):", "First line: the head. Then one unit per line (5 at most):", "첫 줄: 상위 조직. 다음 줄마다 하위 조직 하나 (최대 5개):", lang=l),
            tr("Ban giám đốc\nKinh doanh\nKỹ thuật\nKế toán", "Management\nSales\nEngineering\nFinance", "경영진\n영업\n기술\n회계", lang=l),
        )
        if len(names) >= 2:
            self.insert_org_chart_diagram(names[0], names[1:])

    def _insert_process_prompt(self) -> None:
        l = self._lang
        steps = self._ask_lines(
            tr("Quy trình", "Process", "프로세스", lang=l),
            tr("Mỗi dòng một bước (nhiều nhất 6):", "One step per line (6 at most):", "한 줄에 한 단계 (최대 6개):", lang=l),
            tr("Bước 1\nBước 2\nBước 3", "Step 1\nStep 2\nStep 3", "1단계\n2단계\n3단계", lang=l),
        )
        if steps:
            self.insert_process_diagram(steps)

    def _on_command(self, cmd_id: str) -> None:
        if (action := self._ribbon_actions().get(cmd_id)) is not None:
            action()
            return
        if cmd_id == "ppt.save":
            self.save_document()
        elif cmd_id == "ppt.undo":
            self._undo()
        elif cmd_id == "ppt.redo":
            self._redo()
        elif cmd_id == "ppt.export_pdf":
            self.export_pdf_dialog()
        elif cmd_id == "ppt.new_slide" and not self._read_only:
            self._push_undo_snapshot()
            bg = self._cur_slide().get("bg_color", "#FFFFFF")
            self._deck["slides"].insert(self._cur_idx + 1, _new_slide("content", bg))
            self._cur_idx += 1
            self._selected_el = None
            self._on_mutated()
        elif cmd_id == "ppt.dup_slide" and not self._read_only:
            self._push_undo_snapshot()
            cloned = copy.deepcopy(self._cur_slide())
            new_ids = {str(el.get("id")): f"el_{uuid.uuid4().hex[:6]}" for el in cloned.get("elements") or []}
            for el in cloned.get("elements") or []:
                el["id"] = new_ids[str(el.get("id"))]
                for end in ("start_conn_id", "end_conn_id"):
                    if el.get(end) in new_ids:
                        el[end] = new_ids[el[end]]
            self._deck["slides"].insert(self._cur_idx + 1, cloned)
            self._cur_idx += 1
            self._selected_el = None
            self._on_mutated()
        elif cmd_id == "ppt.del_slide" and not self._read_only:
            if len(self._deck["slides"]) > 1:
                self._push_undo_snapshot()
                self._deck["slides"].pop(self._cur_idx)
                self._cur_idx = max(0, self._cur_idx - 1)
                self._selected_el = None
                self._on_mutated()
        elif cmd_id == "ppt.dup_el" and not self._read_only and self._selected_el is not None:
            self._push_undo_snapshot()
            clone = copy.deepcopy(self._selected_el)
            clone["id"] = f"el_{uuid.uuid4().hex[:6]}"
            clone["x_pt"] = round(min(float(self._deck["slide_width_pt"]) - 40.0, float(clone.get("x_pt", 0.0)) + 20.0), 1)
            clone["y_pt"] = round(min(float(self._deck["slide_height_pt"]) - 40.0, float(clone.get("y_pt", 0.0)) + 20.0), 1)
            self._cur_slide()["elements"].append(clone)
            self._selected_el = clone
            self._on_mutated()
        elif cmd_id == "ppt.del_el" and not self._read_only and self._selected_el is not None:
            self._push_undo_snapshot()
            els = self._cur_slide()["elements"]
            self._cur_slide()["elements"] = [e for e in els if e.get("id") != self._selected_el["id"]]
            self._selected_el = None
            self._on_mutated()
        elif cmd_id == "ppt.bold" and self._selected_el and not self._read_only:
            self._push_undo_snapshot()
            self._selected_el["bold"] = not bool(self._selected_el.get("bold"))
            self._on_mutated()
        elif cmd_id == "ppt.italic" and self._selected_el and not self._read_only:
            self._push_undo_snapshot()
            self._selected_el["italic"] = not bool(self._selected_el.get("italic"))
            self._on_mutated()
        elif cmd_id == "ppt.underline" and self._selected_el and not self._read_only:
            self._push_undo_snapshot()
            self._selected_el["underline"] = not bool(self._selected_el.get("underline"))
            self._on_el_selected(self._selected_el)
            self._on_mutated()
        elif cmd_id == "ppt.strike" and self._selected_el and not self._read_only:
            self._push_undo_snapshot()
            self._selected_el["strike"] = not bool(self._selected_el.get("strike"))
            self._on_el_selected(self._selected_el)
            self._on_mutated()
        elif cmd_id == "ppt.doc_props":
            self._doc_props_dialog()
        elif cmd_id == "ppt.find_replace":
            self._find_replace_dialog()
        elif cmd_id == "ppt.text_color" and self._selected_el and not self._read_only:
            c = QColorDialog.getColor(QColor("#1F1F1F"), self, "Màu chữ")
            if c.isValid():
                self._push_undo_snapshot()
                self._selected_el["text_color"] = c.name()
                self._on_mutated()
        elif cmd_id == "ppt.fill_color" and self._selected_el and not self._read_only:
            c = QColorDialog.getColor(QColor("#FCECE7"), self, "Màu nền khối")
            if c.isValid():
                self._push_undo_snapshot()
                self._selected_el["fill_color"] = c.name()
                self._on_mutated()
        elif cmd_id == "ppt.stroke_color" and self._selected_el and not self._read_only:
            c = QColorDialog.getColor(QColor("#C43E1C"), self, tr("Màu viền khối", "Shape Border Color", "도형 테두리 색", lang=self._lang))
            if c.isValid():
                self._push_undo_snapshot()
                self._selected_el["stroke_color"] = c.name()
                self._on_mutated()
        elif cmd_id == "ppt.apply_all_bg" and not self._read_only:
            bg = str(self._cur_slide().get("bg_color") or "#FFFFFF")
            bg_end = str(self._cur_slide().get("bg_gradient_end") or "")
            bg_image = str(self._cur_slide().get("bg_image_name") or "")
            self._push_undo_snapshot()
            for sl in self._deck["slides"]:
                sl["bg_color"] = bg
                sl["bg_gradient_end"] = bg_end
                sl["bg_image_name"] = bg_image
            self._on_mutated()
            self.status_left.setText(
                tr(f"Đã áp nền {bg} cho tất cả {len(self._deck['slides'])} slide", f"Applied background {bg} to all {len(self._deck['slides'])} slides", f"모든 슬라이드({len(self._deck['slides'])})에 배경 {bg} 적용됨", lang=self._lang)
            )
        elif cmd_id == "ppt.align_left" and self._selected_el and not self._read_only:
            self._push_undo_snapshot()
            self._selected_el["align"] = "left"
            self._on_mutated()
        elif cmd_id == "ppt.align_center" and self._selected_el and not self._read_only:
            self._push_undo_snapshot()
            self._selected_el["align"] = "center"
            self._on_mutated()
        elif cmd_id == "ppt.align_right" and self._selected_el and not self._read_only:
            self._push_undo_snapshot()
            self._selected_el["align"] = "right"
            self._on_mutated()
        elif cmd_id == "ppt.bring_front" and self._selected_el and not self._read_only:
            els = self._cur_slide()["elements"]
            if self._selected_el in els:
                self._push_undo_snapshot()
                els.remove(self._selected_el)
                els.append(self._selected_el)
                self._on_mutated()
        elif cmd_id == "ppt.send_back" and self._selected_el and not self._read_only:
            els = self._cur_slide()["elements"]
            if self._selected_el in els:
                self._push_undo_snapshot()
                els.remove(self._selected_el)
                els.insert(0, self._selected_el)
                self._on_mutated()
        elif cmd_id == "ppt.cycle_layout" and not self._read_only:
            self._push_undo_snapshot()
            layouts = ("content", "two_col", "title", "blank")
            idx = getattr(self, "_layout_cycle_idx", 0)
            nxt = layouts[(idx + 1) % len(layouts)]
            self._layout_cycle_idx = idx + 1
            self._set_layout(self._cur_slide(), nxt)
            self._on_mutated()
        elif cmd_id.startswith("ppt.anim_") and not self._read_only:
            aname = cmd_id.split("_", 1)[1]
            target = self._selected_el or (self._cur_slide().get("elements") or [None])[0]
            if isinstance(target, dict):
                self._push_undo_snapshot()
                target["animation"] = "" if aname == "none" else aname
                self._refresh_all()
                self.set_dirty(True)
        elif cmd_id == "ppt.view_normal":
            self.center_stack.setCurrentIndex(0)
            self.set_active_status_view("normal")
        elif cmd_id == "ppt.view_sorter":
            self.center_stack.setCurrentIndex(1)
            self.set_active_status_view("sorter")
        elif cmd_id == "ppt.add_textbox":
            self._add_shape("textbox")
        elif cmd_id.startswith("ppt.shape_"):
            self._add_shape(cmd_id.split("_", 1)[1])
        elif cmd_id == "ppt.add_table" and not self._read_only:
            self._push_undo_snapshot()
            el = {
                "id": f"tbl_{uuid.uuid4().hex[:6]}",
                "kind": "table",
                "x_pt": 110.0,
                "y_pt": 160.0,
                "w_pt": 720.0,
                "h_pt": 220.0,
                "table_rows": [["Hạng mục", "Chỉ tiêu", "Kết quả"], ["Quý 1", "100", "112"], ["Quý 2", "120", "130"]],
            }
            self._cur_slide()["elements"].append(el)
            self._selected_el = el
            self._on_mutated()
        elif cmd_id == "ppt.add_image" and not self._read_only:
            p, _ = QFileDialog.getOpenFileName(
                self,
                tr("Chèn ảnh vào Slide", "Insert Image to Slide", "슬라이드에 이미지 삽입", lang=self._lang),
                "",
                tr("Ảnh (*.png *.jpg *.jpeg *.bmp)", "Images (*.png *.jpg *.jpeg *.bmp)", "이미지 (*.png *.jpg *.jpeg *.bmp)", lang=self._lang),
            )
            if p:
                self._insert_picture(Path(p))
        elif cmd_id == "ppt.hyperlink" and not self._read_only:
            target_el = self._selected_el or (self._cur_slide().get("elements") or [None])[0]
            if isinstance(target_el, dict):
                self._selected_el = target_el
                cur_url = str(target_el.get("hyperlink") or "https://")
                url, ok = QInputDialog.getText(
                    self,
                    tr("Liên kết đối tượng Slide (Ctrl+K)", "Slide Shape Hyperlink (Ctrl+K)", "슬라이드 도형 링크 (Ctrl+K)", lang=self._lang),
                    tr("URL đích (để trống để xóa):", "Target URL (leave blank to remove):", "대상 URL (비우면 제거):", lang=self._lang),
                    text=cur_url,
                )
                if ok:
                    self.set_shape_hyperlink(url)
        elif cmd_id == "ppt.header_footer" and not self._read_only:
            self._header_footer_dialog()
        elif cmd_id == "ppt.theme_light" and not self._read_only:
            self._push_undo_snapshot()
            for sl in self._deck["slides"]:
                sl["bg_color"] = "#FFFFFF"
                sl["bg_gradient_end"] = ""
                sl["bg_image_name"] = ""
                _keep_text_readable(sl)
            self._on_mutated()
        elif cmd_id == "ppt.theme_dark" and not self._read_only:
            self._push_undo_snapshot()
            for sl in self._deck["slides"]:
                sl["bg_color"] = "#1E293B"
                sl["bg_gradient_end"] = ""
                sl["bg_image_name"] = ""
                _keep_text_readable(sl)
            self._on_mutated()
        elif cmd_id == "ppt.slide_bg" and not self._read_only:
            c = QColorDialog.getColor(
                QColor(self._cur_slide().get("bg_color", "#FFFFFF")),
                self,
                tr("Màu nền Slide", "Slide Background Color", "슬라이드 배경색", lang=self._lang),
            )
            if c.isValid():
                self._push_undo_snapshot()
                self._cur_slide()["bg_color"] = c.name()
                self._cur_slide()["bg_gradient_end"] = ""
                self._cur_slide()["bg_image_name"] = ""
                _keep_text_readable(self._cur_slide())
                self._on_mutated()
        elif cmd_id == "ppt.slide_gradient" and not self._read_only:
            self._slide_gradient_dialog()
        elif cmd_id == "ppt.add_chart" and not self._read_only:
            self._add_chart_prompt()
        elif cmd_id == "ppt.ratio_toggle" and not self._read_only:
            self._push_undo_snapshot()
            if abs(self._deck["slide_width_pt"] - 960.0) < 5:
                self._deck["slide_width_pt"], self._deck["slide_height_pt"] = 720.0, 540.0
            else:
                self._deck["slide_width_pt"], self._deck["slide_height_pt"] = 960.0, 540.0
            self._on_mutated()
        elif cmd_id.startswith("ppt.trans_") and not self._read_only:
            self._push_undo_snapshot()
            trans_name = cmd_id.split("_", 1)[1]
            self._cur_slide()["transition"] = "" if trans_name == "none" else trans_name
            self._on_mutated()
        elif cmd_id == "ppt.play_start":
            self._start_slideshow(0)
        elif cmd_id == "ppt.play_cur":
            self._start_slideshow(self._cur_idx)
        elif cmd_id == "ppt.hide_slide" and not self._read_only:
            self.toggle_hide_slide()
        elif cmd_id == "ppt.export_png":
            out_dir = QFileDialog.getExistingDirectory(
                self,
                tr("Chọn thư mục lưu ảnh PNG từng slide", "Select Folder for Slide PNG Images", "슬라이드 PNG 저장 폴더 선택", lang=self._lang),
            )
            if out_dir:
                try:
                    self._export_png_files(Path(out_dir))
                except OSError as exc:
                    self._report_file_error(tr("CHƯA XUẤT ĐƯỢC hết ảnh PNG", "Not all PNG images were exported", "일부 PNG 이미지를 내보내지 못했습니다", lang=self._lang), Path(out_dir), exc)
                    return
                QMessageBox.information(
                    self,
                    "HMS-ESHOW",
                    tr(
                        f"Đã xuất {len(self._deck['slides'])} ảnh PNG.",
                        f"Exported {len(self._deck['slides'])} PNG image(s).",
                        f"{len(self._deck['slides'])}개의 PNG 이미지를 내보냈습니다.",
                        lang=self._lang,
                    ),
                )
        elif cmd_id == "ppt.lan_share":
            if self._current_path is None:
                if not self.save_document_as():
                    return
            assert self._current_path is not None
            self._teardown_lan()
            self._attach_lan_session(self._current_path)
        elif cmd_id.startswith("ppt.el_align_") and self._selected_el and not self._read_only:
            sw = float(self._deck.get("slide_width_pt", 960.0))
            sh = float(self._deck.get("slide_height_pt", 540.0))
            ew = float(self._selected_el.get("w_pt", 100.0))
            eh = float(self._selected_el.get("h_pt", 60.0))
            self._push_undo_snapshot()
            mode = cmd_id.split("ppt.el_align_", 1)[1]
            if mode == "left":
                self._selected_el["x_pt"] = 24.0
            elif mode == "hcenter":
                self._selected_el["x_pt"] = round(max(0.0, (sw - ew) * 0.5), 1)
            elif mode == "right":
                self._selected_el["x_pt"] = round(max(0.0, sw - ew - 24.0), 1)
            elif mode == "top":
                self._selected_el["y_pt"] = 24.0
            elif mode == "vcenter":
                self._selected_el["y_pt"] = round(max(0.0, (sh - eh) * 0.5), 1)
            elif mode == "bottom":
                self._selected_el["y_pt"] = round(max(0.0, sh - eh - 24.0), 1)
            self._on_mutated()
        elif cmd_id == "ppt.toggle_notes":
            vis = not self.notes_wrap.isVisible()
            self.notes_wrap.setVisible(vis)
            if hasattr(self, "status_notes_btn"):
                self.status_notes_btn.blockSignals(True)
                self.status_notes_btn.setChecked(vis)
                self.status_notes_btn.blockSignals(False)

    def _insert_picture(self, path: Path) -> dict[str, Any] | None:
        try:
            raw = path.read_bytes()
            picture = QImage.fromData(raw)
            if picture.isNull():
                raise ValueError("not a picture")
        except (OSError, ValueError) as exc:
            self._report_file_error(tr("Không chèn được ảnh", "The picture cannot be inserted", "그림을 삽입할 수 없습니다", lang=self._lang), path, exc)
            return None
        self._push_undo_snapshot()
        # As large as fits into the usual place, in its own proportions
        scale = min(420.0 / picture.width(), 280.0 / picture.height())
        w, h = round(picture.width() * scale, 1), round(picture.height() * scale, 1)
        el = {
            "id": f"img_{uuid.uuid4().hex[:6]}",
            "kind": "image",
            "x_pt": round(180.0 + (420.0 - w) / 2, 1),
            "y_pt": round(130.0 + (280.0 - h) / 2, 1),
            "w_pt": w,
            "h_pt": h,
            "image_name": self._add_media(path.name, raw),
        }
        self._cur_slide()["elements"].append(el)
        self._selected_el = el
        self._on_mutated()
        return el

    def _add_media(self, name: str, raw: bytes) -> str:
        """Put a file into the presentation. Another one with this name, in any case of letters, keeps its own."""
        media = self._deck.setdefault("media", {})
        data = base64.b64encode(raw).decode("ascii")
        taken = {n.lower() for n in media}
        path, new, n = Path(name), name, 2
        while new.lower() in taken and media.get(new) != data:
            new = f"{path.stem}_{n}{path.suffix}"
            n += 1
        media[new] = data
        return new

    def _export_png_files(self, folder: Path) -> int:
        """Write each slide as a picture. Raises OSError with the file that could not be written."""
        sw = int(self._deck["slide_width_pt"] * 2)
        sh = int(self._deck["slide_height_pt"] * 2)
        for idx, sl in enumerate(self._deck["slides"], start=1):
            img = QImage(sw, sh, QImage.Format.Format_ARGB32)
            img.fill(QColor("#FFFFFF"))
            p = QPainter(img)
            paint_slide(p, QRectF(0, 0, sw, sh), sl, self._deck["slide_width_pt"], self._deck["slide_height_pt"], self._deck.get("media") or {}, slide_number=idx, looks=self._deck.get("looks"))
            p.end()
            data = QByteArray()
            buffer = QBuffer(data)
            buffer.open(QIODevice.OpenModeFlag.WriteOnly)
            if not img.save(buffer, "PNG"):
                raise OSError(f"cannot make the picture of slide {idx}")
            with atomic_path(folder / f"Slide_{idx:02d}.png") as tmp:
                tmp.write_bytes(bytes(data))
        return len(self._deck["slides"])

    def _start_slideshow(self, start_idx: int) -> None:
        self._show_win = SlideShowWindow(self._deck, start_idx, self)
        self._show_win.showFullScreen()

    # ── Round 23 PowerPoint 16 Parity: Soft Edges, Reflection, Custom Slide Shows & Rehearsal Timings ──

    def set_element_soft_edge_and_reflection(
        self,
        *,
        soft_edge_pt: float | None = None,
        reflection: bool | None = None,
    ) -> dict[str, Any]:
        """Set PowerPoint 16 Shape Soft Edges (<a:softEdge/>) and Reflection (<a:reflection/>) on selected shape."""
        if self._read_only or self._selected_el is None:
            return {}
        self._push_undo_snapshot()
        if soft_edge_pt is not None:
            self._selected_el["soft_edge_pt"] = round(max(0.0, min(64.0, float(soft_edge_pt))), 1)
        if reflection is not None:
            self._selected_el["reflection"] = bool(reflection)
        self._on_mutated()
        return {
            "soft_edge_pt": float(self._selected_el.get("soft_edge_pt") or 0.0),
            "reflection": bool(self._selected_el.get("reflection", False)),
        }

    def define_custom_show(self, name: str, slide_indices: list[int]) -> dict[str, Any]:
        """Create or update a PowerPoint 16 Named Custom Slide Show (<p:custShowLst>)."""
        if self._read_only:
            return {}
        clean = str(name or "").strip()
        total = len(self._deck.get("slides") or [])
        valid = [int(i) for i in slide_indices if 0 <= int(i) < total]
        if not clean or not valid:
            raise ValueError("Custom show requires a non-empty name and valid slide indices.")
        self._push_undo_snapshot()
        shows: list[dict[str, Any]] = [
            s for s in (self._deck.get("custom_shows") or []) if str(s.get("name") or "").strip().lower() != clean.lower()
        ]
        entry = {"name": clean, "slide_indices": valid}
        shows.append(entry)
        self._deck["custom_shows"] = shows
        self._on_mutated()
        return entry

    def list_custom_shows(self) -> list[dict[str, Any]]:
        return [dict(s) for s in (self._deck.get("custom_shows") or [])]

    def delete_custom_show(self, name: str) -> bool:
        if self._read_only:
            return False
        clean = str(name or "").strip().lower()
        cur = list(self._deck.get("custom_shows") or [])
        nxt = [s for s in cur if str(s.get("name") or "").strip().lower() != clean]
        if len(nxt) == len(cur):
            return False
        self._push_undo_snapshot()
        self._deck["custom_shows"] = nxt
        self._on_mutated()
        return True

    def set_show_without_animation(self, enabled: bool = True) -> bool:
        """Toggle PowerPoint 16 Show Without Animation (<p:showPr showAnimation='0'/>)."""
        if not self._read_only:
            self._push_undo_snapshot()
            self._deck["show_without_animation"] = bool(enabled)
            self._on_mutated()
        return bool(self._deck.get("show_without_animation", False))

    def record_slide_timing(self, seconds: float, slide_idx: int | None = None) -> int:
        """PowerPoint 16 Rehearse Timings: record auto-advance duration (ms) for a slide."""
        slides = self._deck.get("slides") or []
        idx = self._cur_idx if slide_idx is None else int(slide_idx)
        if self._read_only or not (0 <= idx < len(slides)):
            return 0
        ms = max(0, int(round(float(seconds) * 1000.0)))
        self._push_undo_snapshot()
        slides[idx]["advance_after_ms"] = ms
        self._on_mutated()
        return ms

    # ── Round 24 PowerPoint 16 Parity: 3D Shape Bevel, Text AutoFit/Vertical & Chart Analytics ──

    def set_shape_3d_bevel(
        self,
        preset: str = "relaxedInset",
        width_pt: float = 6.0,
        height_pt: float = 3.0,
        *,
        element: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Shape 3D Bevel (<a:scene3d> + <a:sp3d><a:bevelT .../></a:sp3d>)."""
        target = element or self._selected_el
        if self._read_only or target is None:
            return {}
        allowed = {"", "circle", "relaxedInset", "softRound", "convex", "slope", "angle", "cross"}
        clean = str(preset or "").strip()
        if clean not in allowed:
            clean = "relaxedInset"
        bw = round(max(0.0, min(48.0, float(width_pt))), 1)
        bh = round(max(0.0, min(48.0, float(height_pt))), 1)
        self._push_undo_snapshot()
        target["bevel_preset"] = clean
        target["bevel_width_pt"] = bw if clean else 0.0
        target["bevel_height_pt"] = bh if clean else 0.0
        self._on_mutated()
        return {
            "bevel_preset": target["bevel_preset"],
            "bevel_width_pt": target["bevel_width_pt"],
            "bevel_height_pt": target["bevel_height_pt"],
        }

    def set_text_autofit_and_vertical(
        self,
        *,
        autofit: str | None = None,
        vertical: str | None = None,
        element: dict[str, Any] | None = None,
    ) -> dict[str, str]:
        """Configure PowerPoint 16 Text AutoFit (none/shrink/resize) & Vertical Orientation (vert/vert270/eaVert)."""
        target = element or self._selected_el
        if self._read_only or target is None:
            return {}
        self._push_undo_snapshot()
        if autofit is not None:
            af = str(autofit or "").strip().lower()
            target["text_autofit"] = af if af in ("", "none", "shrink", "resize") else ""
        if vertical is not None:
            vt = str(vertical or "").strip()
            target["text_vertical"] = vt if vt in ("", "vert", "vert270", "eaVert") else ""
        self._on_mutated()
        return {
            "text_autofit": str(target.get("text_autofit") or ""),
            "text_vertical": str(target.get("text_vertical") or ""),
        }

    def set_chart_analytics(
        self,
        *,
        trendline_type: str | None = None,
        show_data_table: bool | None = None,
        minor_gridlines: bool | None = None,
        element: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Chart Trendline, Data Table (<c:dTable>) & Minor Gridlines (<c:minorGridlines/>)."""
        target = element or self._selected_el
        if self._read_only or target is None or target.get("kind") != "chart":
            return {}
        cdata = target.setdefault("chart", {})
        self._push_undo_snapshot()
        if trendline_type is not None:
            tt = str(trendline_type or "").strip()
            cdata["trendline_type"] = tt if tt in ("", "linear", "exp", "log", "poly", "power", "movingAvg") else "linear"
        if show_data_table is not None:
            cdata["show_data_table"] = bool(show_data_table)
        if minor_gridlines is not None:
            cdata["minor_gridlines"] = bool(minor_gridlines)
        self._on_mutated()
        return {
            "trendline_type": str(cdata.get("trendline_type") or ""),
            "show_data_table": bool(cdata.get("show_data_table", False)),
            "minor_gridlines": bool(cdata.get("minor_gridlines", False)),
        }

    def set_shape_hover_action(
        self,
        action_or_url: str,
        *,
        tooltip: str = "",
        element: dict[str, Any] | None = None,
    ) -> dict[str, str]:
        """Configure PowerPoint 16 Mouse-Over Action Setting (<a:hlinkHover>) on a slide element."""
        target = element or self._selected_el
        if self._read_only or target is None:
            return {}
        self._push_undo_snapshot()
        act = str(action_or_url or "").strip()
        tip = str(tooltip or "").strip()
        target["hover_action"] = act
        target["hover_tooltip"] = tip if act else ""
        self._on_mutated()
        return {"hover_action": target["hover_action"], "hover_tooltip": target["hover_tooltip"]}

    def set_chart_bar_geometry(
        self,
        *,
        gap_width: int | None = None,
        overlap: int | None = None,
        element: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Bar/Column chart <c:gapWidth> (0..500) and <c:overlap> (-100..100)."""
        target = element or self._selected_el
        if self._read_only or target is None or target.get("kind") != "chart":
            return {}
        cdata = target.setdefault("chart", {})
        self._push_undo_snapshot()
        if gap_width is not None:
            cdata["gap_width"] = max(0, min(500, int(gap_width)))
        if overlap is not None:
            cdata["overlap"] = max(-100, min(100, int(overlap)))
        self._on_mutated()
        return {
            "gap_width": int(cdata.get("gap_width") or 0),
            "overlap": cdata.get("overlap"),
        }

    def get_chart_embedded_table(self, element: dict[str, Any] | None = None) -> list[list[Any]]:
        """Return the 2D worksheet grid synchronized with ppt/embeddings/Microsoft_Excel_Worksheet*.xlsx."""
        target = element or self._selected_el
        if target is None or target.get("kind") != "chart":
            return []
        cdata = target.get("chart") or {}
        cats = list(cdata.get("categories") or [])
        series = list(cdata.get("series") or [])
        header = ["Category"] + [str(s.get("name") or f"Series {i + 1}") for i, s in enumerate(series)]
        max_r = max([len(cats)] + [len(s.get("values") or []) for s in series] + [0])
        rows: list[list[Any]] = [header]
        for ri in range(max_r):
            row: list[Any] = [cats[ri] if ri < len(cats) else f"Cat {ri + 1}"]
            for s in series:
                vals = s.get("values") or []
                row.append(float(vals[ri]) if ri < len(vals) else 0.0)
            rows.append(row)
        return rows

    def set_chart_axis_scale(
        self,
        *,
        val_min: float | None = None,
        val_max: float | None = None,
        val_major_unit: float | None = None,
        val_num_fmt: str | None = None,
        element: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Value Axis scaling (<c:min>, <c:max>, <c:majorUnit>, <c:numFmt>)."""
        target = element or self._selected_el
        if self._read_only or target is None or target.get("kind") != "chart":
            return {}
        cdata = target.setdefault("chart", {})
        self._push_undo_snapshot()
        if val_min is not None:
            cdata["val_min"] = float(val_min)
        if val_max is not None:
            cdata["val_max"] = float(val_max)
        if val_major_unit is not None and float(val_major_unit) > 0.0:
            cdata["val_major_unit"] = float(val_major_unit)
        if val_num_fmt is not None:
            cdata["val_num_fmt"] = str(val_num_fmt).strip()
        self._on_mutated()
        return {
            "val_min": cdata.get("val_min"),
            "val_max": cdata.get("val_max"),
            "val_major_unit": cdata.get("val_major_unit"),
            "val_num_fmt": str(cdata.get("val_num_fmt") or ""),
        }

    def set_pie_explosion(self, explosion_pct: int, *, element: dict[str, Any] | None = None) -> int:
        """Configure PowerPoint 16 Pie chart uniform slice explosion percent 0..400 (<c:explosion>)."""
        target = element or self._selected_el
        if self._read_only or target is None or target.get("kind") != "chart":
            return 0
        cdata = target.setdefault("chart", {})
        self._push_undo_snapshot()
        val = max(0, min(400, int(explosion_pct)))
        cdata["pie_explosion"] = val
        self._on_mutated()
        return val

    def set_handout_master_header_footer(
        self,
        *,
        header: str = "",
        footer: str = "",
        date: str = "",
    ) -> dict[str, str]:
        """Configure PowerPoint 16 Handout Master header/footer/date (ppt/handoutMasters/handoutMaster1.xml)."""
        if self._read_only:
            return {}
        self._push_undo_snapshot()
        self._deck["handout_header"] = str(header or "").strip()
        self._deck["handout_footer"] = str(footer or "").strip()
        self._deck["handout_date"] = str(date or "").strip()
        self._on_mutated()
        return self.get_handout_master_header_footer()

    def get_handout_master_header_footer(self) -> dict[str, str]:
        """Return configured PowerPoint 16 Handout Master header/footer/date strings."""
        return {
            "header": str(self._deck.get("handout_header") or ""),
            "footer": str(self._deck.get("handout_footer") or ""),
            "date": str(self._deck.get("handout_date") or ""),
        }

    # ── Round 27 PowerPoint 16 Parity: Log/Reversed Axis, Empty-Cell Policy, Error Bars & Custom DocProps ──

    def set_chart_scientific_options(
        self,
        *,
        val_log_base: float | None = None,
        val_reverse_order: bool | None = None,
        disp_blanks_as: str | None = None,
        element: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 scientific chart options (<c:logBase>, <c:orientation maxMin>, <c:dispBlanksAs>)."""
        target = element or self._selected_el
        if self._read_only or target is None or target.get("kind") != "chart":
            return {}
        cdata = target.setdefault("chart", {})
        self._push_undo_snapshot()
        if val_log_base is not None:
            lb = float(val_log_base)
            cdata["val_log_base"] = lb if 2.0 <= lb <= 1000.0 else None
        if val_reverse_order is not None:
            cdata["val_reverse_order"] = bool(val_reverse_order)
        if disp_blanks_as is not None:
            db = str(disp_blanks_as).strip()
            if db in ("", "gap", "zero", "span"):
                cdata["disp_blanks_as"] = db
        self._on_mutated()
        return {
            "val_log_base": cdata.get("val_log_base"),
            "val_reverse_order": bool(cdata.get("val_reverse_order", False)),
            "disp_blanks_as": str(cdata.get("disp_blanks_as") or ""),
        }

    def set_chart_error_bars(
        self,
        err_bar_type: str = "both",
        *,
        err_bar_val_type: str = "percentage",
        err_bar_val: float = 10.0,
        element: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Series Error Bars (<c:errBars>: both/plus/minus, percentage/fixedVal/stdDev/stdErr)."""
        target = element or self._selected_el
        if self._read_only or target is None or target.get("kind") != "chart":
            return {}
        cdata = target.setdefault("chart", {})
        ebt = str(err_bar_type or "").strip()
        if ebt not in ("", "both", "plus", "minus"):
            ebt = "both"
        evt = str(err_bar_val_type or "percentage").strip()
        if evt not in ("fixedVal", "percentage", "stdDev", "stdErr"):
            evt = "fixedVal"
        self._push_undo_snapshot()
        cdata["err_bar_type"] = ebt
        cdata["err_bar_val_type"] = evt if ebt else ""
        cdata["err_bar_val"] = max(0.0, float(err_bar_val)) if ebt else 0.0
        self._on_mutated()
        return {
            "err_bar_type": cdata["err_bar_type"],
            "err_bar_val_type": cdata["err_bar_val_type"],
            "err_bar_val": cdata["err_bar_val"],
        }

    def set_custom_document_property(self, name: str, value: Any) -> dict[str, str]:
        """Set a PowerPoint 16 Custom Document Property persisted into docProps/custom.xml."""
        key = str(name or "").strip()
        if self._read_only or not key:
            return self.get_custom_document_properties()
        self._push_undo_snapshot()
        props = self._deck.setdefault("custom_props", {})
        props[key] = str(value)
        self._on_mutated()
        return self.get_custom_document_properties()

    def get_custom_document_properties(self) -> dict[str, str]:
        raw = self._deck.get("custom_props") or {}
        return {str(k): str(v) for k, v in raw.items()} if isinstance(raw, dict) else {}

    def serialize_lan_snapshot(self) -> dict[str, Any]:
        return self._deck

    def apply_lan_snapshot(self, payload: dict[str, Any]) -> None:
        if payload and "slides" in payload:
            self._deck = payload
            self._refresh_all()

    def apply_lan_delta(self, payload: dict[str, Any]) -> None:
        if payload.get("type") == "deck_sync" and isinstance(payload.get("deck"), dict):
            self._deck = payload["deck"]
            self._refresh_all()

    def on_new_template(self, template_id: str) -> None:
        if template_id == "pitch":
            s1 = _new_slide("title")
            s2 = _new_slide("content")
            s2["transition"] = "fade"
            s2["notes"] = "Trình bày số liệu chính"
            s2["elements"].append({"id": "tbl1", "kind": "table", "x_pt": 520.0, "y_pt": 140.0, "w_pt": 360.0, "h_pt": 180.0, "table_rows": [["Quý", "Doanh thu"], ["Q1", "120 tỷ"], ["Q2", "155 tỷ"]]})
            s3 = _new_slide("content")
            s3["elements"][0]["text"] = "Tổng kết & Kế hoạch"
            self._deck = {"slide_width_pt": 960.0, "slide_height_pt": 540.0, "slides": [s1, s2, s3], "media": {}}
        elif template_id == "dark_deck":
            self._deck = {"slide_width_pt": 960.0, "slide_height_pt": 540.0, "slides": [_new_slide("title", "#1E293B"), _new_slide("content", "#1E293B")], "media": {}}
        else:
            self._deck = {"slide_width_pt": 960.0, "slide_height_pt": 540.0, "slides": [_new_slide("title")], "media": {}}
        self._cur_idx = 0
        self._selected_el = None
        self._undo_stack.clear()
        self._redo_stack.clear()
        self._refresh_all()

    def on_load_file(self, path: Path) -> None:
        if path.suffix.lower() == ".ppt":
            raw = hms_office_core.ppt_read_legacy_ppt_json(str(path))
        else:
            raw = hms_office_core.ppt_read_pptx_json(str(path))
        self._deck = json.loads(raw)
        share_looks(self._deck)
        self._cur_idx = 0
        self._selected_el = None
        self._undo_stack.clear()
        self._redo_stack.clear()
        self._typing = None
        self._refresh_all()
        if path.suffix.lower() == ".ppt":
            text = tr(
                "Từ tệp .ppt cũ, HMS-ESHOW chỉ đọc được chữ và ghi chú. Hình ảnh, bảng, biểu đồ và màu sắc không có ở đây; tệp gốc không bị thay đổi.",
                "From an old .ppt file, HMS-ESHOW reads only the text and the notes. Pictures, tables, charts and colours are missing here; the file itself is not changed.",
                "이전 .ppt 파일에서는 텍스트와 노트만 읽습니다. 그림, 표, 차트, 색은 여기에 없으며 원본 파일은 변경되지 않습니다.",
                lang=self._lang,
            )
            self.status_left.setText(text)
            if self._is_interactive():
                QMessageBox.information(self, "HMS-ESHOW", text)

    def on_save_file(self, path: Path) -> None:
        ext = path.suffix.lower()
        if ext == ".pdf":
            self.on_export_pdf(path)
            return
        thumb = render_slide_thumbnail_b64(self._deck)
        if thumb:
            self._deck["thumbnail_b64"] = thumb
        hms_office_core.ppt_write_pptx_json(json.dumps(self._deck, ensure_ascii=False), str(path), ext == ".potx")

    def document_paper_mm(self) -> tuple[float, float]:
        """A4, lying or standing like the slides."""
        upright = float(self._deck.get("slide_height_pt") or 540.0) > float(self._deck.get("slide_width_pt") or 960.0)
        return (210.0, 297.0) if upright else (297.0, 210.0)

    def print_pages(self, layout: QPageLayout, settings: dict[str, Any]) -> PrintPages:
        deck = self._deck
        slides = deck.get("slides") or []
        if settings.get("scope") == "notes":
            return DrawnPages(layout, len(slides), self._paint_notes_page)
        if int(settings.get("per_sheet", 1)) > 1:  # the sheet has an edge of its own
            layout = without_margins(layout)
        return slide_pages(layout, deck)

    def on_export_pdf(self, path: Path) -> None:
        self._fill_print_settings()
        width, height = self.document_paper_mm()
        layout = self._sheet_layout(self.backstage.get_print_settings())
        layout.setOrientation(QPageLayout.Orientation.Landscape if width >= height else QPageLayout.Orientation.Portrait)
        self.write_pages_pdf(path, pages=slide_pages(layout, self._deck))

    def _paint_notes_page(self, p: QPainter, idx: int, sheet: QRectF) -> None:
        """The slide, and below it what the speaker wants to say."""
        slides = self._deck.get("slides") or []
        sl = slides[idx]
        sw = max(1.0, float(self._deck.get("slide_width_pt", 960.0) or 960.0))
        sh = max(1.0, float(self._deck.get("slide_height_pt", 540.0) or 540.0))
        k = min(sheet.width(), sheet.height()) / 595.0  # to the point on A4
        room = sheet.adjusted(48 * k, 40 * k, -48 * k, -40 * k)
        slide_h = min(room.height() * 0.5, room.width() * sh / sw)
        srect = QRectF(room.center().x() - slide_h * sw / sh / 2, room.top(), slide_h * sw / sh, slide_h)
        paint_slide(p, srect, sl, sw, sh, self._deck.get("media") or {}, slide_number=idx + 1, looks=self._deck.get("looks"))
        p.setPen(QPen(QColor("#94A3B8"), k))
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawRect(srect)
        font = QFont("Segoe UI")
        font.setPixelSize(max(1, round(11 * k)))
        font.setBold(True)
        p.setFont(font)
        p.setPen(QColor("#C43E1C"))
        head = QRectF(room.left(), srect.bottom() + 16 * k, room.width(), 20 * k)
        title = tr("Ghi chú của người nói", "Speaker notes", "발표자 노트", lang=self._lang)
        p.drawText(head, int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter), f"Slide {idx + 1} / {len(slides)} — {title}")
        body = QRectF(room.left(), head.bottom() + 6 * k, room.width(), room.bottom() - head.bottom() - 6 * k)
        font.setBold(False)
        flags = int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop | Qt.TextFlag.TextWordWrap)
        text = str(sl.get("notes") or "").strip()
        for size in (11.0, 9.5, 8.0, 7.0, 6.0):  # long notes in smaller letters
            font.setPixelSize(max(1, round(size * k)))
            p.setFont(font)
            if p.boundingRect(body, flags, text).height() <= body.height():
                break
        p.setPen(QColor("#1F2937"))
        p.drawText(body, flags, text)

    def export_handout_pdf(self, path: str | Path) -> Path:
        """Export PowerPoint 16 Notes Pages / Handout PDF (Slide preview on top + Speaker Notes box below)."""
        out_p = Path(path)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        slides = self._deck.get("slides") or []
        self.write_pages_pdf(out_p, pages=DrawnPages(sheet_layout("a4", False), len(slides), self._paint_notes_page))
        return out_p

    def _export_handout_pdf_dialog(self) -> None:
        dest, _ = QFileDialog.getSaveFileName(self, "Export Handout / Notes PDF", "handout_notes.pdf", "PDF Files (*.pdf)")
        if dest:
            out = self.export_handout_pdf(dest)
            self.status_left.setText(f"Exported Handout PDF -> {out.name}")

    # ── Round 28 PowerPoint 16 Parity: Complete presProps Slide Show Setup & Smooth Line Series ──

    def configure_slideshow_setup(
        self,
        *,
        show_type: str | None = None,
        kiosk_restart_ms: int | None = None,
        loop: bool | None = None,
        manual_advance: bool | None = None,
        no_narration: bool | None = None,
        no_animation: bool | None = None,
        range_start: int | None = None,
        range_end: int | None = None,
        pen_color: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Set Up Slide Show (ppt/presProps.xml <p:showPr>)."""
        if show_type is not None:
            st = str(show_type).strip().lower()
            self._deck["slideshow_type"] = st if st in ("speaker", "browse", "kiosk") else ""
        if kiosk_restart_ms is not None:
            self._deck["slideshow_kiosk_restart_ms"] = max(0, int(kiosk_restart_ms))
        if loop is not None:
            self._deck["slideshow_loop"] = bool(loop)
        if manual_advance is not None:
            self._deck["slideshow_manual_advance"] = bool(manual_advance)
        if no_narration is not None:
            self._deck["slideshow_no_narration"] = bool(no_narration)
        if no_animation is not None:
            self._deck["show_without_animation"] = bool(no_animation)
        if range_start is not None:
            self._deck["slideshow_range_start"] = max(0, int(range_start))
        if range_end is not None:
            self._deck["slideshow_range_end"] = max(0, int(range_end))
        if pen_color is not None:
            pc = str(pen_color).strip()
            self._deck["slideshow_pen_color"] = pc if pc.startswith("#") else (f"#{pc}" if len(pc) == 6 else "")
        self.set_dirty(True)
        return self.get_slideshow_setup()

    def get_slideshow_setup(self) -> dict[str, Any]:
        return {
            "show_type": str(self._deck.get("slideshow_type") or "speaker"),
            "kiosk_restart_ms": int(self._deck.get("slideshow_kiosk_restart_ms") or 0),
            "loop": bool(self._deck.get("slideshow_loop", False)),
            "manual_advance": bool(self._deck.get("slideshow_manual_advance", False)),
            "no_narration": bool(self._deck.get("slideshow_no_narration", False)),
            "no_animation": bool(self._deck.get("show_without_animation", False)),
            "range_start": int(self._deck.get("slideshow_range_start") or 0),
            "range_end": int(self._deck.get("slideshow_range_end") or 0),
            "pen_color": str(self._deck.get("slideshow_pen_color") or ""),
        }

    def set_chart_series_smooth(self, element_id: str, series_idx: int = 0, smooth: bool = True) -> bool:
        """Toggle PowerPoint 16 Smooth Line curve (<c:smooth val='1'/>) on a chart series."""
        sl = self._cur_slide()
        for el in sl.get("elements") or []:
            if el.get("id") == element_id and el.get("kind") == "chart":
                sers = (el.get("chart") or {}).get("series") or []
                if 0 <= series_idx < len(sers):
                    sers[series_idx]["smooth"] = bool(smooth)
                    self.set_dirty(True)
                    self._refresh_all()
                    return True
        return False

    # ── Round 29 PowerPoint 16 Parity: ViewProps, WordArt Text Warp, Picture Crop & Pattern Background ──

    def configure_view_props(
        self,
        *,
        last_view: str | None = None,
        zoom_pct: int | None = None,
        grid_spacing_pt: float | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 ppt/viewProps.xml (lastView, slideView zoom %, gridSpacing)."""
        if last_view is not None:
            lv = str(last_view or "").strip()
            valid_lv = (
                "sldView",
                "sldMasterView",
                "notesView",
                "handoutView",
                "notesMasterView",
                "outlineView",
                "sldSorterView",
                "sldThumbnailView",
            )
            self._deck["view_last_view"] = lv if lv in valid_lv else ""
        if zoom_pct is not None:
            zp = int(zoom_pct)
            self._deck["view_zoom_pct"] = max(10, min(400, zp)) if zp > 0 else 0
        if grid_spacing_pt is not None:
            gs = float(grid_spacing_pt)
            self._deck["grid_spacing_pt"] = round(max(1.0, min(144.0, gs)), 2) if gs > 0.1 else 0.0
        self.set_dirty(True)
        return self.get_view_props()

    def get_view_props(self) -> dict[str, Any]:
        return {
            "last_view": str(self._deck.get("view_last_view") or ""),
            "zoom_pct": int(self._deck.get("view_zoom_pct") or 0),
            "grid_spacing_pt": float(self._deck.get("grid_spacing_pt") or 0.0),
        }

    def set_element_text_warp(self, warp_preset: str, *, element_id: str | None = None) -> str:
        """Apply PowerPoint 16 WordArt Preset Text Warp (<a:prstTxWarp prst='...'>) to an element."""
        sl = self._cur_slide()
        target = None
        if element_id:
            for el in sl.get("elements") or []:
                if el.get("id") == element_id:
                    target = el
                    break
        else:
            target = self._selected_el
        if target is None:
            return ""
        clean = str(warp_preset or "").strip()
        target["text_warp"] = "" if clean in ("", "none", "textNoShape") else clean
        self.set_dirty(True)
        self._refresh_all()
        return str(target["text_warp"])

    def set_image_crop_and_lock(
        self,
        *,
        element_id: str | None = None,
        crop_left: float = 0.0,
        crop_top: float = 0.0,
        crop_right: float = 0.0,
        crop_bottom: float = 0.0,
        lock_aspect_ratio: bool = True,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Picture Crop (<a:srcRect>) and Aspect Lock (<a:picLocks noChangeAspect='1'/>)."""
        sl = self._cur_slide()
        target = None
        if element_id:
            for el in sl.get("elements") or []:
                if el.get("id") == element_id:
                    target = el
                    break
        else:
            target = self._selected_el
        if target is None or target.get("kind") != "image":
            return {}
        target["lock_aspect_ratio"] = bool(lock_aspect_ratio)
        target["crop_left"] = round(max(0.0, min(0.49, float(crop_left))), 6)
        target["crop_top"] = round(max(0.0, min(0.49, float(crop_top))), 6)
        target["crop_right"] = round(max(0.0, min(0.49, float(crop_right))), 6)
        target["crop_bottom"] = round(max(0.0, min(0.49, float(crop_bottom))), 6)
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "lock_aspect_ratio": bool(target["lock_aspect_ratio"]),
            "crop_left": float(target["crop_left"]),
            "crop_top": float(target["crop_top"]),
            "crop_right": float(target["crop_right"]),
            "crop_bottom": float(target["crop_bottom"]),
        }

    def set_slide_pattern_background(
        self,
        pattern: str,
        fg_hex: str = "#185ABD",
        bg_hex: str = "#EFF6FF",
    ) -> dict[str, Any]:
        """Set PowerPoint 16 Slide Background Pattern Fill (<a:pattFill prst='...'>)."""
        sl = self._cur_slide()
        clean = str(pattern or "").strip()
        fg = str(fg_hex or "#185ABD").strip()
        if fg and not fg.startswith("#"):
            fg = f"#{fg}"
        bg = str(bg_hex or "#EFF6FF").strip()
        if bg and not bg.startswith("#"):
            bg = f"#{bg}"
        sl["bg_pattern"] = clean
        sl["bg_pattern_fg"] = fg if clean else ""
        sl["bg_pattern_bg"] = bg if clean else ""
        self.set_dirty(True)
        self._refresh_all()
        return {
            "bg_pattern": str(sl.get("bg_pattern") or ""),
            "bg_pattern_fg": str(sl.get("bg_pattern_fg") or ""),
            "bg_pattern_bg": str(sl.get("bg_pattern_bg") or ""),
        }

    # ── Round 30 PowerPoint 16 Parity: Image Color Effects, Compound Line/Cap, Bullet Style & View Comments ──

    def set_image_color_adjustments(
        self,
        *,
        element_id: str | None = None,
        grayscale: bool = False,
        bilevel_thresh: int = 0,
        brightness_pct: int = 0,
        contrast_pct: int = 0,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Picture Color Effects (<a:grayscl/>, <a:biLevel/>, <a:lum/>)."""
        sl = self._cur_slide()
        target = None
        if element_id:
            for el in sl.get("elements") or []:
                if el.get("id") == element_id:
                    target = el
                    break
        else:
            target = self._selected_el
        if target is None or target.get("kind") != "image":
            return {}
        target["img_grayscale"] = bool(grayscale)
        target["img_bilevel_thresh"] = max(0, min(100, int(bilevel_thresh)))
        target["img_brightness_pct"] = max(-100, min(100, int(brightness_pct)))
        target["img_contrast_pct"] = max(-100, min(100, int(contrast_pct)))
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "img_grayscale": bool(target["img_grayscale"]),
            "img_bilevel_thresh": int(target["img_bilevel_thresh"]),
            "img_brightness_pct": int(target["img_brightness_pct"]),
            "img_contrast_pct": int(target["img_contrast_pct"]),
        }

    def set_element_compound_stroke(
        self,
        compound: str = "dbl",
        *,
        cap: str = "",
        stroke_pt: float | None = None,
        stroke_color: str | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Compound Line Type (<a:ln cmpd='...'>) and Cap (<a:ln cap='...'>)."""
        sl = self._cur_slide()
        target = None
        if element_id:
            for el in sl.get("elements") or []:
                if el.get("id") == element_id:
                    target = el
                    break
        else:
            target = self._selected_el
        if target is None:
            return {}
        cmpd_clean = str(compound or "").strip()
        target["stroke_compound"] = cmpd_clean if cmpd_clean in ("sng", "dbl", "thickThin", "thinThick", "tri") else ""
        cap_clean = str(cap or "").strip()
        if cap_clean in ("flat", "rnd", "sq"):
            target["stroke_cap"] = cap_clean
        elif cap == "":
            target.setdefault("stroke_cap", "")
        if stroke_pt is not None:
            target["stroke_pt"] = round(max(0.75, min(36.0, float(stroke_pt))), 2)
        if stroke_color is not None:
            sc = str(stroke_color).strip()
            target["stroke_color"] = sc if sc.startswith("#") else (f"#{sc}" if len(sc) == 6 else "")
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "stroke_compound": str(target.get("stroke_compound") or ""),
            "stroke_cap": str(target.get("stroke_cap") or ""),
            "stroke_pt": float(target.get("stroke_pt") or 1.2),
            "stroke_color": str(target.get("stroke_color") or ""),
        }

    def set_element_bullet_style(
        self,
        *,
        bullet_color: str = "",
        bullet_size_pct: int = 0,
        list_kind: str | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Bullet Color (<a:buClr>) and Relative Size (<a:buSzPct>)."""
        sl = self._cur_slide()
        target = None
        if element_id:
            for el in sl.get("elements") or []:
                if el.get("id") == element_id:
                    target = el
                    break
        else:
            target = self._selected_el
        if target is None:
            return {}
        if list_kind is not None:
            lk = str(list_kind or "").strip()
            target["list_kind"] = lk if lk in ("", "bullet", "numbered") else ""
        elif not str(target.get("list_kind") or "").strip():
            target["list_kind"] = "bullet"
        bc = str(bullet_color or "").strip()
        if bc:
            target["bullet_color"] = bc if bc.startswith("#") else f"#{bc}"
        else:
            target["bullet_color"] = ""
        bsp = int(bullet_size_pct or 0)
        target["bullet_size_pct"] = max(25, min(400, bsp)) if bsp > 0 else 0
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "list_kind": str(target.get("list_kind") or ""),
            "bullet_color": str(target.get("bullet_color") or ""),
            "bullet_size_pct": int(target.get("bullet_size_pct") or 0),
        }

    def set_view_show_comments(self, show: bool) -> dict[str, Any]:
        """Configure PowerPoint 16 View Properties showComments flag (<p:viewPr showComments='0|1'>)."""
        self._deck["view_show_comments"] = bool(show)
        self.set_dirty(True)
        return {
            **self.get_view_props(),
            "show_comments": bool(self._deck["view_show_comments"]),
        }

    # ── Round 31 PowerPoint 16 Parity: Font Embedding, Master Shapes, Pattern Fill, Inner Shadow, Line Join, Chroma-Key & RTL ──

    def set_deck_font_embedding_and_compression(
        self,
        *,
        embed_truetype_fonts: bool | None = None,
        save_subset_fonts: bool | None = None,
        auto_compress_pictures: bool | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 <p:presentation embedTrueTypeFonts/saveSubsetFonts/autoCompressPictures>."""
        if embed_truetype_fonts is not None:
            self._deck["embed_truetype_fonts"] = bool(embed_truetype_fonts)
        if save_subset_fonts is not None:
            self._deck["save_subset_fonts"] = bool(save_subset_fonts)
        if auto_compress_pictures is not None:
            self._deck["auto_compress_pictures"] = bool(auto_compress_pictures)
        self.set_dirty(True)
        return {
            "embed_truetype_fonts": bool(self._deck.get("embed_truetype_fonts", False)),
            "save_subset_fonts": bool(self._deck.get("save_subset_fonts", False)),
            "auto_compress_pictures": self._deck.get("auto_compress_pictures", None),
        }

    def set_slide_show_master_shapes(self, show: bool = True) -> dict[str, Any]:
        """Toggle PowerPoint 16 Hide Background Graphics (<p:sld showMasterSp='0'> when show=False)."""
        sl = self._cur_slide()
        sl["hide_master_shapes"] = not bool(show)
        self.set_dirty(True)
        self._refresh_all()
        return {"slide_index": int(self._cur_idx), "show_master_shapes": not bool(sl["hide_master_shapes"])}

    def _resolve_r31_element(self, element_id: str | None) -> dict[str, Any] | None:
        sl = self._cur_slide()
        if element_id:
            for el in sl.get("elements") or []:
                if el.get("id") == element_id:
                    return el
            return None
        return self._selected_el

    def set_element_pattern_fill(
        self,
        pattern: str = "wdDnDiag",
        *,
        fg_color: str = "#185ABD",
        bg_color: str = "#EFF6FF",
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Shape Pattern Fill (<a:pattFill prst='...'>)."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        pat_clean = str(pattern or "").strip()
        target["fill_pattern"] = pat_clean
        fg_c = str(fg_color or "").strip()
        bg_c = str(bg_color or "").strip()
        target["fill_pattern_fg"] = (fg_c if fg_c.startswith("#") else f"#{fg_c}") if fg_c else ""
        target["fill_pattern_bg"] = (bg_c if bg_c.startswith("#") else f"#{bg_c}") if bg_c else ""
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "fill_pattern": str(target.get("fill_pattern") or ""),
            "fill_pattern_fg": str(target.get("fill_pattern_fg") or ""),
            "fill_pattern_bg": str(target.get("fill_pattern_bg") or ""),
        }

    def set_element_inner_shadow_and_join(
        self,
        *,
        inner_shadow: bool | None = None,
        stroke_join: str | None = None,
        stroke_color: str | None = None,
        stroke_pt: float | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Shape Inner Shadow (<a:innerShdw>) and Line Join (<a:round|bevel|miter/>)."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        if inner_shadow is not None:
            target["inner_shadow"] = bool(inner_shadow)
        if stroke_join is not None:
            sj = str(stroke_join or "").strip().lower()
            target["stroke_join"] = sj if sj in ("round", "bevel", "miter") else ""
        if stroke_color is not None:
            sc = str(stroke_color).strip()
            target["stroke_color"] = sc if sc.startswith("#") else (f"#{sc}" if len(sc) == 6 else "")
        if stroke_pt is not None:
            target["stroke_pt"] = round(max(0.75, min(36.0, float(stroke_pt))), 2)
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "inner_shadow": bool(target.get("inner_shadow", False)),
            "stroke_join": str(target.get("stroke_join") or ""),
            "stroke_color": str(target.get("stroke_color") or ""),
            "stroke_pt": float(target.get("stroke_pt") or 1.2),
        }

    def set_image_transparent_color(
        self,
        color_hex: str = "#FFFFFF",
        *,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Picture Set Transparent Color (<a:blip><a:clrChange>)."""
        target = self._resolve_r31_element(element_id)
        if target is None or target.get("kind") != "image":
            return {}
        c_clean = str(color_hex or "").strip().lstrip("#")
        target["img_transparent_color"] = f"#{c_clean.upper()}" if len(c_clean) == 6 else ""
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "img_transparent_color": str(target.get("img_transparent_color") or ""),
        }

    def set_element_rtl(self, rtl: bool = True, *, element_id: str | None = None) -> dict[str, Any]:
        """Configure PowerPoint 16 Paragraph RTL Direction (<a:pPr rtl='1'/>)."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        target["rtl"] = bool(rtl)
        self.set_dirty(True)
        self._refresh_all()
        return {"id": str(target.get("id") or ""), "rtl": bool(target.get("rtl", False))}

    # ── Round 32 PowerPoint 16 Parity: Deck RTL, Rich Text Highlight/Baseline/SmallCaps/DblStrike/Underline, No-Wrap, Tab Stops & Picture Border/Shadow ──

    def set_deck_rtl_and_title_placeholders(
        self,
        *,
        rtl: bool | None = None,
        hide_special_placeholders_on_title: bool | None = None,
    ) -> dict[str, bool]:
        """Configure PowerPoint 16 <p:presentation rtl='1' showSpecialPlsOnTitleSld='0'>."""
        if rtl is not None:
            self._deck["rtl"] = bool(rtl)
        if hide_special_placeholders_on_title is not None:
            self._deck["hide_special_placeholders_on_title"] = bool(hide_special_placeholders_on_title)
        self.set_dirty(True)
        return {
            "rtl": bool(self._deck.get("rtl", False)),
            "hide_special_placeholders_on_title": bool(self._deck.get("hide_special_placeholders_on_title", False)),
        }

    def set_element_rich_text_fx(
        self,
        *,
        text_highlight: str | None = None,
        text_baseline_pct: int | None = None,
        small_caps: bool | None = None,
        double_strike: bool | None = None,
        underline_style: str | None = None,
        text_no_wrap: bool | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 run highlight, baseline offset, smallCaps, double strike, extended underline & wrap='none'."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        if text_highlight is not None:
            hc = str(text_highlight).strip().lstrip("#")
            target["text_highlight"] = f"#{hc.upper()}" if len(hc) == 6 else ""
        if text_baseline_pct is not None:
            target["text_baseline_pct"] = max(-100, min(100, int(text_baseline_pct)))
        if small_caps is not None:
            target["small_caps"] = bool(small_caps)
        if double_strike is not None:
            target["double_strike"] = bool(double_strike)
            if double_strike:
                target["strike"] = True
        if underline_style is not None:
            us = str(underline_style).strip()
            valid_u = {"", "sng", "dbl", "heavy", "dotted", "dottedHeavy", "dash", "dashHeavy", "wavy", "wavyHeavy", "wavyDbl"}
            target["underline_style"] = us if us in valid_u else ""
            if target["underline_style"]:
                target["underline"] = True
        if text_no_wrap is not None:
            target["text_no_wrap"] = bool(text_no_wrap)
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "text_highlight": str(target.get("text_highlight") or ""),
            "text_baseline_pct": int(target.get("text_baseline_pct") or 0),
            "small_caps": bool(target.get("small_caps", False)),
            "double_strike": bool(target.get("double_strike", False)),
            "underline_style": str(target.get("underline_style") or ""),
            "text_no_wrap": bool(target.get("text_no_wrap", False)),
        }

    def set_element_tab_stops(
        self,
        tab_stops: list[dict[str, Any]],
        *,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 paragraph <a:tabLst><a:tab pos='EMU' algn='l|ctr|r|dec'/></a:tabLst>."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        cleaned: list[dict[str, Any]] = []
        for ts in tab_stops or []:
            pos_pt = round(max(1.0, float(ts.get("pos_pt") or 0.0)), 2)
            raw_al = str(ts.get("align") or "l").strip().lower()
            al = {"center": "ctr", "ctr": "ctr", "right": "r", "r": "r", "decimal": "dec", "dec": "dec"}.get(raw_al, "l")
            cleaned.append({"pos_pt": pos_pt, "align": al})
        target["tab_stops"] = cleaned
        self.set_dirty(True)
        self._refresh_all()
        return {"id": str(target.get("id") or ""), "tab_stops": list(cleaned)}

    def set_image_border_and_shadow(
        self,
        *,
        stroke_color: str | None = None,
        stroke_pt: float | None = None,
        shadow: bool | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Picture <p:pic><p:spPr><a:ln> border and <a:outerShdw> drop shadow."""
        target = self._resolve_r31_element(element_id)
        if target is None or target.get("kind") != "image":
            return {}
        if stroke_color is not None:
            sc = str(stroke_color).strip().lstrip("#")
            target["stroke_color"] = f"#{sc.upper()}" if len(sc) == 6 else ""
        if stroke_pt is not None:
            target["stroke_pt"] = round(max(0.5, min(36.0, float(stroke_pt))), 2)
        if shadow is not None:
            target["shadow"] = bool(shadow)
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "stroke_color": str(target.get("stroke_color") or ""),
            "stroke_pt": float(target.get("stroke_pt") or 1.2),
            "shadow": bool(target.get("shadow", False)),
        }

    # ── Round 33 PowerPoint 16 Parity: Remove PII, Text Outline/Glow, Indent/StartAt/BulletChar, Hidden Shape & Aspect Lock ──

    def set_deck_remove_personal_info(self, enabled: bool = True) -> dict[str, bool]:
        """Configure PowerPoint 16 <p:presentation removePersonalInfoOnSave='1'>."""
        self._deck["remove_personal_info_on_save"] = bool(enabled)
        self.set_dirty(True)
        return {"remove_personal_info_on_save": bool(self._deck.get("remove_personal_info_on_save", False))}

    def set_element_text_outline_and_glow(
        self,
        *,
        text_outline_color: str | None = None,
        text_outline_pt: float | None = None,
        text_glow_color: str | None = None,
        text_glow_radius_pt: float | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 run <a:ln> text outline and <a:effectLst><a:glow> text glow."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        if text_outline_color is not None:
            oc = str(text_outline_color).strip().lstrip("#")
            target["text_outline_color"] = f"#{oc.upper()}" if len(oc) == 6 else ""
        if text_outline_pt is not None:
            target["text_outline_pt"] = round(max(0.0, min(24.0, float(text_outline_pt))), 2)
        if text_glow_color is not None:
            gc = str(text_glow_color).strip().lstrip("#")
            target["text_glow_color"] = f"#{gc.upper()}" if len(gc) == 6 else ""
        if text_glow_radius_pt is not None:
            target["text_glow_radius_pt"] = round(max(0.0, min(64.0, float(text_glow_radius_pt))), 2)
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "text_outline_color": str(target.get("text_outline_color") or ""),
            "text_outline_pt": float(target.get("text_outline_pt") or 0.0),
            "text_glow_color": str(target.get("text_glow_color") or ""),
            "text_glow_radius_pt": float(target.get("text_glow_radius_pt") or 0.0),
        }

    def set_element_indent_and_bullet_options(
        self,
        *,
        para_left_indent_pt: float | None = None,
        para_first_line_indent_pt: float | None = None,
        para_def_tab_sz_pt: float | None = None,
        bullet_start_at: int | None = None,
        bullet_char: str | None = None,
        list_kind: str | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 <a:pPr marL/indent/defTabSz>, <a:buAutoNum startAt>, and custom <a:buChar char>."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        if list_kind is not None:
            lk = str(list_kind).strip().lower()
            target["list_kind"] = lk if lk in ("", "bullet", "numbered") else ""
        if para_left_indent_pt is not None:
            target["para_left_indent_pt"] = round(max(0.0, min(500.0, float(para_left_indent_pt))), 2)
        if para_first_line_indent_pt is not None:
            target["para_first_line_indent_pt"] = round(max(-500.0, min(500.0, float(para_first_line_indent_pt))), 2)
        if para_def_tab_sz_pt is not None:
            target["para_def_tab_sz_pt"] = round(max(0.0, min(720.0, float(para_def_tab_sz_pt))), 2)
        if bullet_start_at is not None:
            target["bullet_start_at"] = max(0, min(32767, int(bullet_start_at)))
        if bullet_char is not None:
            target["bullet_char"] = str(bullet_char).strip()[:2]
            if target["bullet_char"] and not target.get("list_kind"):
                target["list_kind"] = "bullet"
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "list_kind": str(target.get("list_kind") or ""),
            "para_left_indent_pt": float(target.get("para_left_indent_pt") or 0.0),
            "para_first_line_indent_pt": float(target.get("para_first_line_indent_pt") or 0.0),
            "para_def_tab_sz_pt": float(target.get("para_def_tab_sz_pt") or 0.0),
            "bullet_start_at": int(target.get("bullet_start_at") or 0),
            "bullet_char": str(target.get("bullet_char") or ""),
        }

    def set_element_visibility_and_aspect_lock(
        self,
        *,
        hidden: bool | None = None,
        lock_aspect_ratio: bool | None = None,
        text_upright: bool | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 <p:cNvPr hidden='1'>, <a:spLocks noChangeAspect='1'>, and <a:bodyPr upright='1'>."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        if hidden is not None:
            target["hidden"] = bool(hidden)
        if lock_aspect_ratio is not None:
            target["lock_aspect_ratio"] = bool(lock_aspect_ratio)
        if text_upright is not None:
            target["text_upright"] = bool(text_upright)
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "hidden": bool(target.get("hidden", False)),
            "lock_aspect_ratio": bool(target.get("lock_aspect_ratio", False)),
            "text_upright": bool(target.get("text_upright", False)),
        }

    # ── Round 34 PowerPoint 16 Parity: Arrowheads, Text Opacity, Bullet Font, 3D Extrusion & Table Banding ──

    def set_element_arrowhead_options(
        self,
        *,
        start_arrow: bool | None = None,
        start_arrow_type: str | None = None,
        start_arrow_w: str | None = None,
        start_arrow_len: str | None = None,
        end_arrow: bool | None = None,
        end_arrow_type: str | None = None,
        end_arrow_w: str | None = None,
        end_arrow_len: str | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 <a:headEnd>/<a:tailEnd> arrowhead style, width, and length."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        valid_types = ("", "triangle", "stealth", "diamond", "oval", "arrow")
        valid_dims = ("", "sm", "med", "lg")
        if start_arrow is not None:
            target["start_arrow"] = bool(start_arrow)
        if start_arrow_type is not None:
            t = str(start_arrow_type).strip()
            target["start_arrow_type"] = t if t in valid_types else ""
            if target["start_arrow_type"]:
                target["start_arrow"] = True
        if start_arrow_w is not None:
            w_val = str(start_arrow_w).strip()
            target["start_arrow_w"] = w_val if w_val in valid_dims else ""
        if start_arrow_len is not None:
            l_val = str(start_arrow_len).strip()
            target["start_arrow_len"] = l_val if l_val in valid_dims else ""
        if end_arrow is not None:
            target["end_arrow"] = bool(end_arrow)
        if end_arrow_type is not None:
            t = str(end_arrow_type).strip()
            target["end_arrow_type"] = t if t in valid_types else ""
            if target["end_arrow_type"]:
                target["end_arrow"] = True
        if end_arrow_w is not None:
            w_val = str(end_arrow_w).strip()
            target["end_arrow_w"] = w_val if w_val in valid_dims else ""
        if end_arrow_len is not None:
            l_val = str(end_arrow_len).strip()
            target["end_arrow_len"] = l_val if l_val in valid_dims else ""
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "start_arrow": bool(target.get("start_arrow", False)),
            "start_arrow_type": str(target.get("start_arrow_type") or ""),
            "start_arrow_w": str(target.get("start_arrow_w") or ""),
            "start_arrow_len": str(target.get("start_arrow_len") or ""),
            "end_arrow": bool(target.get("end_arrow", False)),
            "end_arrow_type": str(target.get("end_arrow_type") or ""),
            "end_arrow_w": str(target.get("end_arrow_w") or ""),
            "end_arrow_len": str(target.get("end_arrow_len") or ""),
        }

    def set_element_text_opacity_and_bullet_font(
        self,
        *,
        text_opacity: float | None = None,
        bullet_font: str | None = None,
        bullet_char: str | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 text fill alpha (<a:alpha>) and custom <a:buFont typeface>."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        if text_opacity is not None:
            target["text_opacity"] = round(max(0.05, min(1.0, float(text_opacity))), 3)
        if bullet_font is not None:
            target["bullet_font"] = str(bullet_font).strip()
            if target["bullet_font"] and not target.get("list_kind"):
                target["list_kind"] = "bullet"
        if bullet_char is not None:
            target["bullet_char"] = str(bullet_char).strip()[:2]
            if target["bullet_char"] and not target.get("list_kind"):
                target["list_kind"] = "bullet"
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "text_opacity": float(target.get("text_opacity", 1.0) or 1.0),
            "bullet_font": str(target.get("bullet_font") or ""),
            "bullet_char": str(target.get("bullet_char") or ""),
        }

    def set_element_3d_extrusion_and_material(
        self,
        *,
        extrusion_pt: float | None = None,
        contour_pt: float | None = None,
        material_preset: str | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 <a:sp3d extrusionH/contourW/prstMaterial> 3D depth and material."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        valid_mats = (
            "",
            "plastic",
            "metal",
            "matte",
            "warmMatte",
            "dkEdge",
            "softEdge",
            "flat",
            "powder",
            "translucentPowder",
            "clear",
            "legacyMetal",
            "legacyMatte",
            "legacyPlastic",
            "legacyWireframe",
        )
        if extrusion_pt is not None:
            target["extrusion_pt"] = round(max(0.0, min(500.0, float(extrusion_pt))), 2)
        if contour_pt is not None:
            target["contour_pt"] = round(max(0.0, min(48.0, float(contour_pt))), 2)
        if material_preset is not None:
            mp = str(material_preset).strip()
            target["material_preset"] = mp if mp in valid_mats else ""
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "extrusion_pt": float(target.get("extrusion_pt") or 0.0),
            "contour_pt": float(target.get("contour_pt") or 0.0),
            "material_preset": str(target.get("material_preset") or ""),
        }

    def set_table_banding_options(
        self,
        *,
        table_last_row: bool | None = None,
        table_first_col: bool | None = None,
        table_last_col: bool | None = None,
        table_band_col: bool | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 <a:tblPr lastRow/firstCol/lastCol/bandCol> table emphasis flags."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        if table_last_row is not None:
            target["table_last_row"] = bool(table_last_row)
        if table_first_col is not None:
            target["table_first_col"] = bool(table_first_col)
        if table_last_col is not None:
            target["table_last_col"] = bool(table_last_col)
        if table_band_col is not None:
            target["table_band_col"] = bool(table_band_col)
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "table_last_row": bool(target.get("table_last_row", False)),
            "table_first_col": bool(target.get("table_first_col", False)),
            "table_last_col": bool(target.get("table_last_col", False)),
            "table_band_col": bool(target.get("table_band_col", False)),
        }

    # ── Round 35 PowerPoint 16 Parity: App Props, 3D Camera/BevelB, Roman Lists, p14:dur & Duotone/Blur ──

    def set_deck_extended_properties(
        self,
        *,
        presentation_format: str | None = None,
        doc_manager: str | None = None,
        doc_company: str | None = None,
        doc_hyperlink_base: str | None = None,
    ) -> dict[str, str]:
        """Configure PowerPoint 16 docProps/app.xml (PresentationFormat, Manager, Company, HyperlinkBase)."""
        if presentation_format is not None:
            self._deck["presentation_format"] = str(presentation_format).strip()
        if doc_manager is not None:
            self._deck["doc_manager"] = str(doc_manager).strip()
        if doc_company is not None:
            self._deck["doc_company"] = str(doc_company).strip()
        if doc_hyperlink_base is not None:
            self._deck["doc_hyperlink_base"] = str(doc_hyperlink_base).strip()
        self.set_dirty(True)
        return {
            "presentation_format": str(self._deck.get("presentation_format") or ""),
            "doc_manager": str(self._deck.get("doc_manager") or ""),
            "doc_company": str(self._deck.get("doc_company") or ""),
            "doc_hyperlink_base": str(self._deck.get("doc_hyperlink_base") or ""),
        }

    def set_element_3d_camera_and_bottom_bevel(
        self,
        *,
        camera_preset: str | None = None,
        camera_rot_lat_deg: float | None = None,
        camera_rot_lon_deg: float | None = None,
        camera_rot_rev_deg: float | None = None,
        light_rig: str | None = None,
        light_dir: str | None = None,
        bevel_preset: str | None = None,
        bevel_width_pt: float | None = None,
        bevel_height_pt: float | None = None,
        bevel_bottom_preset: str | None = None,
        bevel_bottom_width_pt: float | None = None,
        bevel_bottom_height_pt: float | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 <a:scene3d> camera/rotation/lightRig and <a:bevelB> bottom bevel."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        if camera_preset is not None:
            target["camera_preset"] = str(camera_preset).strip()
        if camera_rot_lat_deg is not None:
            target["camera_rot_lat_deg"] = round(float(camera_rot_lat_deg) % 360.0, 2)
        if camera_rot_lon_deg is not None:
            target["camera_rot_lon_deg"] = round(float(camera_rot_lon_deg) % 360.0, 2)
        if camera_rot_rev_deg is not None:
            target["camera_rot_rev_deg"] = round(float(camera_rot_rev_deg) % 360.0, 2)
        if light_rig is not None:
            target["light_rig"] = str(light_rig).strip()
        if light_dir is not None:
            ld = str(light_dir).strip().lower()
            target["light_dir"] = ld if ld in ("tl", "t", "tr", "l", "r", "bl", "b", "br") else "t"
        if bevel_preset is not None:
            target["bevel_preset"] = str(bevel_preset).strip()
        if bevel_width_pt is not None:
            target["bevel_width_pt"] = round(max(0.0, min(48.0, float(bevel_width_pt))), 2)
        if bevel_height_pt is not None:
            target["bevel_height_pt"] = round(max(0.0, min(48.0, float(bevel_height_pt))), 2)
        if bevel_bottom_preset is not None:
            target["bevel_bottom_preset"] = str(bevel_bottom_preset).strip()
        if bevel_bottom_width_pt is not None:
            target["bevel_bottom_width_pt"] = round(max(0.0, min(48.0, float(bevel_bottom_width_pt))), 2)
        if bevel_bottom_height_pt is not None:
            target["bevel_bottom_height_pt"] = round(max(0.0, min(48.0, float(bevel_bottom_height_pt))), 2)
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "camera_preset": str(target.get("camera_preset") or ""),
            "camera_rot_lat_deg": float(target.get("camera_rot_lat_deg") or 0.0),
            "camera_rot_lon_deg": float(target.get("camera_rot_lon_deg") or 0.0),
            "camera_rot_rev_deg": float(target.get("camera_rot_rev_deg") or 0.0),
            "light_rig": str(target.get("light_rig") or ""),
            "light_dir": str(target.get("light_dir") or ""),
            "bevel_bottom_preset": str(target.get("bevel_bottom_preset") or ""),
            "bevel_bottom_width_pt": float(target.get("bevel_bottom_width_pt") or 0.0),
            "bevel_bottom_height_pt": float(target.get("bevel_bottom_height_pt") or 0.0),
        }

    def set_element_numbering_style_and_right_indent(
        self,
        *,
        bullet_num_type: str | None = None,
        bullet_start_at: int | None = None,
        para_right_indent_pt: float | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 <a:buAutoNum type='romanUcPeriod|alphaLcParenR|...'> and <a:pPr marR>."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        valid_num = (
            "arabicPeriod",
            "arabicParenR",
            "arabicParenBoth",
            "romanUcPeriod",
            "romanLcPeriod",
            "romanUcParenR",
            "romanLcParenR",
            "alphaUcPeriod",
            "alphaLcPeriod",
            "alphaUcParenR",
            "alphaLcParenR",
        )
        if bullet_num_type is not None:
            nt = str(bullet_num_type).strip()
            target["list_kind"] = "numbered"
            target["bullet_num_type"] = nt if nt in valid_num else "arabicPeriod"
        if bullet_start_at is not None:
            target["list_kind"] = "numbered"
            target["bullet_start_at"] = max(1, min(32767, int(bullet_start_at)))
        if para_right_indent_pt is not None:
            target["para_right_indent_pt"] = round(max(0.0, min(500.0, float(para_right_indent_pt))), 2)
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "list_kind": str(target.get("list_kind") or ""),
            "bullet_num_type": str(target.get("bullet_num_type") or ""),
            "bullet_start_at": int(target.get("bullet_start_at") or 1),
            "para_right_indent_pt": float(target.get("para_right_indent_pt") or 0.0),
        }

    def set_slide_transition_duration_ms(
        self,
        transition_duration_ms: int,
        *,
        transition: str | None = None,
        slide_idx: int | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 exact slide transition duration (<p:transition p14:dur='N'>)."""
        slides = self._deck.get("slides") or []
        idx = self._cur_idx if slide_idx is None else int(slide_idx)
        if not (0 <= idx < len(slides)):
            return {}
        sl = slides[idx]
        if transition is not None:
            sl["transition"] = str(transition).strip()
        elif not sl.get("transition"):
            sl["transition"] = "fade"
        dur = max(0, min(60000, int(transition_duration_ms)))
        sl["transition_duration_ms"] = dur
        self.set_dirty(True)
        self._refresh_all()
        return {
            "slide_idx": idx,
            "transition": str(sl.get("transition") or ""),
            "transition_duration_ms": dur,
        }

    def set_picture_duotone_and_blur(
        self,
        *,
        duotone_dark: str | None = None,
        duotone_light: str | None = None,
        blur_pt: float | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 picture <a:duotone> tint and <a:blur rad='EMU'> artistic blur."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        if duotone_dark is not None:
            dk = str(duotone_dark).strip().lstrip("#")
            target["img_duotone_dark"] = f"#{dk.upper()}" if len(dk) == 6 else ""
        if duotone_light is not None:
            lt = str(duotone_light).strip().lstrip("#")
            target["img_duotone_light"] = f"#{lt.upper()}" if len(lt) == 6 else ""
        if blur_pt is not None:
            target["img_blur_pt"] = round(max(0.0, min(100.0, float(blur_pt))), 2)
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "img_duotone_dark": str(target.get("img_duotone_dark") or ""),
            "img_duotone_light": str(target.get("img_duotone_light") or ""),
            "img_blur_pt": float(target.get("img_blur_pt") or 0.0),
        }

    # ── Round 36 PowerPoint 16 Parity: Core Metadata, Notes Master, 3D Colors, Radial/3-Stop Grad, Indent Lvl, Click Action & Chart DLbls ──

    def set_deck_core_metadata_and_notes_master(
        self,
        *,
        doc_keywords: str | None = None,
        doc_description: str | None = None,
        doc_status: str | None = None,
        doc_last_modified_by: str | None = None,
        doc_revision: str | None = None,
        doc_created_utc: str | None = None,
        doc_modified_utc: str | None = None,
        notes_header: str | None = None,
        notes_footer: str | None = None,
        notes_date: str | None = None,
    ) -> dict[str, str]:
        """Configure PowerPoint 16 docProps/core.xml metadata/timestamps and ppt/notesMasters/notesMaster1.xml header/footer/date."""
        fields = (
            ("doc_keywords", doc_keywords),
            ("doc_description", doc_description),
            ("doc_status", doc_status),
            ("doc_last_modified_by", doc_last_modified_by),
            ("doc_revision", doc_revision),
            ("doc_created_utc", doc_created_utc),
            ("doc_modified_utc", doc_modified_utc),
            ("notes_header", notes_header),
            ("notes_footer", notes_footer),
            ("notes_date", notes_date),
        )
        for k, v in fields:
            if v is not None:
                self._deck[k] = str(v).strip()
        self.set_dirty(True)
        return self.get_deck_core_metadata_and_notes_master()

    def get_deck_core_metadata_and_notes_master(self) -> dict[str, str]:
        keys = (
            "doc_keywords",
            "doc_description",
            "doc_status",
            "doc_last_modified_by",
            "doc_revision",
            "doc_created_utc",
            "doc_modified_utc",
            "notes_header",
            "notes_footer",
            "notes_date",
        )
        return {k: str(self._deck.get(k) or "") for k in keys}

    def set_element_3d_colors_and_radial_gradient(
        self,
        *,
        extrusion_pt: float | None = None,
        contour_pt: float | None = None,
        extrusion_color: str | None = None,
        contour_color: str | None = None,
        fill_color: str | None = None,
        fill_gradient_type: str | None = None,
        fill_gradient_mid_color: str | None = None,
        fill_gradient_mid_pos: float | None = None,
        fill_gradient_end: str | None = None,
        fill_gradient_angle_deg: float | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 <a:sp3d><a:extrusionClr>/<a:contourClr> and 3-stop / Radial/Path <a:gradFill>."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        if extrusion_pt is not None:
            target["extrusion_pt"] = round(max(0.0, min(500.0, float(extrusion_pt))), 2)
        if contour_pt is not None:
            target["contour_pt"] = round(max(0.0, min(48.0, float(contour_pt))), 2)
        for ck, cv in (
            ("extrusion_color", extrusion_color),
            ("contour_color", contour_color),
            ("fill_color", fill_color),
            ("fill_gradient_mid_color", fill_gradient_mid_color),
            ("fill_gradient_end", fill_gradient_end),
        ):
            if cv is not None:
                raw = str(cv).strip().lstrip("#")
                target[ck] = f"#{raw.upper()}" if len(raw) == 6 else ""
        if fill_gradient_type is not None:
            gt = str(fill_gradient_type).strip().lower()
            target["fill_gradient_type"] = gt if gt in ("", "linear", "circle", "rect", "shape") else ""
        if fill_gradient_mid_pos is not None:
            target["fill_gradient_mid_pos"] = round(max(0.01, min(0.99, float(fill_gradient_mid_pos))), 3)
        if fill_gradient_angle_deg is not None:
            target["fill_gradient_angle_deg"] = round(float(fill_gradient_angle_deg) % 360.0, 2)
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "extrusion_pt": float(target.get("extrusion_pt") or 0.0),
            "contour_pt": float(target.get("contour_pt") or 0.0),
            "extrusion_color": str(target.get("extrusion_color") or ""),
            "contour_color": str(target.get("contour_color") or ""),
            "fill_color": str(target.get("fill_color") or ""),
            "fill_gradient_type": str(target.get("fill_gradient_type") or ""),
            "fill_gradient_mid_color": str(target.get("fill_gradient_mid_color") or ""),
            "fill_gradient_mid_pos": float(target.get("fill_gradient_mid_pos") or 0.0),
            "fill_gradient_end": str(target.get("fill_gradient_end") or ""),
        }

    def set_element_indent_level_and_click_action(
        self,
        *,
        para_indent_level: int | None = None,
        click_action: str | None = None,
        click_tooltip: str | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 <a:pPr lvl='0..8'/> and <a:hlinkClick action='ppaction://hlinkshowjump?jump=...' tooltip='...'/>."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        if para_indent_level is not None:
            target["para_indent_level"] = max(0, min(8, int(para_indent_level)))
        if click_action is not None:
            ca = str(click_action).strip()
            valid_ca = ("", "nextslide", "previousslide", "firstslide", "lastslide", "endshow", "lastslideviewed")
            target["click_action"] = ca if (ca in valid_ca or ca.startswith("ppaction://")) else ""
        if click_tooltip is not None:
            target["click_tooltip"] = str(click_tooltip).strip()
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "para_indent_level": int(target.get("para_indent_level") or 0),
            "click_action": str(target.get("click_action") or ""),
            "click_tooltip": str(target.get("click_tooltip") or ""),
        }

    def set_chart_doughnut_and_data_label_options(
        self,
        *,
        doughnut_hole_size: int | None = None,
        pie_first_slice_ang: int | None = None,
        show_data_labels: bool | None = None,
        data_label_show_cat_name: bool | None = None,
        data_label_show_ser_name: bool | None = None,
        data_label_show_percent: bool | None = None,
        data_label_show_leader_lines: bool | None = None,
        data_label_pos: str | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 chart <c:holeSize>, <c:firstSliceAng> and <c:dLbls> cat/ser/percent/leader/pos."""
        target = self._resolve_r31_element(element_id)
        if target is None or str(target.get("kind") or "") != "chart":
            slides = self._deck.get("slides") or []
            if 0 <= self._cur_idx < len(slides):
                target = next((e for e in (slides[self._cur_idx].get("elements") or []) if str(e.get("kind") or "") == "chart"), None)
        if target is None:
            return {}
        ch = target.setdefault("chart", {})
        if doughnut_hole_size is not None:
            ch["doughnut_hole_size"] = max(10, min(90, int(doughnut_hole_size)))
        if pie_first_slice_ang is not None:
            ch["pie_first_slice_ang"] = int(pie_first_slice_ang) % 360
        if show_data_labels is not None:
            ch["show_data_labels"] = bool(show_data_labels)
        if data_label_show_cat_name is not None:
            ch["data_label_show_cat_name"] = bool(data_label_show_cat_name)
        if data_label_show_ser_name is not None:
            ch["data_label_show_ser_name"] = bool(data_label_show_ser_name)
        if data_label_show_percent is not None:
            ch["data_label_show_percent"] = bool(data_label_show_percent)
        if data_label_show_leader_lines is not None:
            ch["data_label_show_leader_lines"] = bool(data_label_show_leader_lines)
        if data_label_pos is not None:
            dp = str(data_label_pos).strip()
            ch["data_label_pos"] = dp if dp in ("", "bestFit", "ctr", "inBase", "inEnd", "outEnd", "t", "b", "l", "r") else ""
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "doughnut_hole_size": int(ch.get("doughnut_hole_size") or 0),
            "pie_first_slice_ang": int(ch.get("pie_first_slice_ang") or 0),
            "show_data_labels": bool(ch.get("show_data_labels", False)),
            "data_label_show_cat_name": bool(ch.get("data_label_show_cat_name", False)),
            "data_label_show_ser_name": bool(ch.get("data_label_show_ser_name", False)),
            "data_label_show_percent": bool(ch.get("data_label_show_percent", False)),
            "data_label_show_leader_lines": bool(ch.get("data_label_show_leader_lines", False)),
            "data_label_pos": str(ch.get("data_label_pos") or ""),
        }

    # ── Round 37 PowerPoint 16 Parity: Custom Tags Parts, AnchorCtr, NormAutofit Scale, Kern, BuSzPts, CustDash & Chart Ticks/Lines/UpDown/Forecast ──

    def set_deck_and_slide_tags(
        self,
        *,
        deck_tags: dict[str, str] | list[tuple[str, str]] | list[list[str]] | None = None,
        slide_tags: dict[str, str] | list[tuple[str, str]] | list[list[str]] | None = None,
        slide_index: int | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 custom key/value tags (ppt/tags/tagN.xml + <p:custDataLst><p:tags r:id='...'/>) on deck and slide."""
        def _norm_pairs(src: Any) -> list[list[str]]:
            if isinstance(src, dict):
                return [[str(k).strip(), str(v)] for k, v in src.items() if str(k).strip()]
            return [
                [str(item[0]).strip(), str(item[1])]
                for item in (src or [])
                if isinstance(item, (list, tuple)) and len(item) >= 2 and str(item[0]).strip()
            ]

        if deck_tags is not None:
            self._deck["tags"] = _norm_pairs(deck_tags)
        slides = self._deck.get("slides") or []
        idx = self._cur_idx if slide_index is None else int(slide_index)
        if slide_tags is not None and 0 <= idx < len(slides):
            slides[idx]["tags"] = _norm_pairs(slide_tags)
        self.set_dirty(True)
        return self.get_deck_and_slide_tags(slide_index=idx)

    def get_deck_and_slide_tags(self, slide_index: int | None = None) -> dict[str, Any]:
        slides = self._deck.get("slides") or []
        idx = self._cur_idx if slide_index is None else int(slide_index)
        s_tags = [list(p) for p in (slides[idx].get("tags") or [])] if 0 <= idx < len(slides) else []
        return {
            "deck_tags": [list(p) for p in (self._deck.get("tags") or [])],
            "slide_index": idx,
            "slide_tags": s_tags,
        }

    def set_element_anchor_autofit_kern_and_custom_dash(
        self,
        *,
        text_anchor_ctr: bool | None = None,
        text_autofit: str | None = None,
        autofit_font_scale_pct: float | None = None,
        autofit_ln_spc_reduction_pct: float | None = None,
        kern_pt: float | None = None,
        bullet_size_pt: float | None = None,
        stroke_custom_dash: list[tuple[int, int]] | list[list[int]] | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 <a:bodyPr anchorCtr>, <a:normAutofit fontScale/lnSpcReduction>, <a:rPr kern>, <a:buSzPts> and <a:custDash>."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        if text_anchor_ctr is not None:
            target["text_anchor_ctr"] = bool(text_anchor_ctr)
        if text_autofit is not None:
            af = str(text_autofit).strip().lower()
            target["text_autofit"] = af if af in ("", "none", "shrink", "resize") else ""
        if autofit_font_scale_pct is not None:
            target["autofit_font_scale_pct"] = round(max(10.0, min(100.0, float(autofit_font_scale_pct))), 2)
        if autofit_ln_spc_reduction_pct is not None:
            target["autofit_ln_spc_reduction_pct"] = round(max(0.0, min(90.0, float(autofit_ln_spc_reduction_pct))), 2)
        if kern_pt is not None:
            target["kern_pt"] = round(max(0.0, min(400.0, float(kern_pt))), 2)
        if bullet_size_pt is not None:
            target["bullet_size_pt"] = round(max(0.0, min(400.0, float(bullet_size_pt))), 2)
        if stroke_custom_dash is not None:
            cleaned: list[list[int]] = []
            for pair in stroke_custom_dash:
                if isinstance(pair, (list, tuple)) and len(pair) >= 2:
                    cleaned.append([max(10, min(5000, int(pair[0]))), max(10, min(5000, int(pair[1])))])
            target["stroke_custom_dash"] = cleaned
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "text_anchor_ctr": bool(target.get("text_anchor_ctr", False)),
            "text_autofit": str(target.get("text_autofit") or ""),
            "autofit_font_scale_pct": float(target.get("autofit_font_scale_pct") or 0.0),
            "autofit_ln_spc_reduction_pct": float(target.get("autofit_ln_spc_reduction_pct") or 0.0),
            "kern_pt": float(target.get("kern_pt") or 0.0),
            "bullet_size_pt": float(target.get("bullet_size_pt") or 0.0),
            "stroke_custom_dash": [list(p) for p in (target.get("stroke_custom_dash") or [])],
        }

    def set_chart_axis_ticks_lines_updown_and_forecast(
        self,
        *,
        major_tick_mark: str | None = None,
        minor_tick_mark: str | None = None,
        drop_lines: bool | None = None,
        hi_low_lines: bool | None = None,
        up_down_bars: bool | None = None,
        up_down_gap_width: int | None = None,
        trendline_type: str | None = None,
        trendline_forward: float | None = None,
        trendline_backward: float | None = None,
        trendline_intercept: float | None = None,
        trendline_period: int | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 chart <c:majorTickMark>/<c:minorTickMark>, <c:dropLines>, <c:hiLowLines>, <c:upDownBars> & trendline forecast/intercept/period."""
        target = self._resolve_r31_element(element_id)
        if target is None or str(target.get("kind") or "") != "chart":
            slides = self._deck.get("slides") or []
            if 0 <= self._cur_idx < len(slides):
                target = next((e for e in (slides[self._cur_idx].get("elements") or []) if str(e.get("kind") or "") == "chart"), None)
        if target is None:
            return {}
        ch = target.setdefault("chart", {})
        if major_tick_mark is not None:
            mt = str(major_tick_mark).strip().lower()
            ch["major_tick_mark"] = mt if mt in ("", "none", "in", "out", "cross") else ""
        if minor_tick_mark is not None:
            mnt = str(minor_tick_mark).strip().lower()
            ch["minor_tick_mark"] = mnt if mnt in ("", "none", "in", "out", "cross") else ""
        if drop_lines is not None:
            ch["drop_lines"] = bool(drop_lines)
        if hi_low_lines is not None:
            ch["hi_low_lines"] = bool(hi_low_lines)
        if up_down_bars is not None:
            ch["up_down_bars"] = bool(up_down_bars)
        if up_down_gap_width is not None:
            ch["up_down_gap_width"] = max(0, min(500, int(up_down_gap_width)))
        if trendline_type is not None:
            tt = str(trendline_type).strip()
            ch["trendline_type"] = tt if tt in ("", "linear", "exp", "log", "poly", "power", "movingAvg") else ""
        if trendline_forward is not None:
            ch["trendline_forward"] = round(max(0.0, min(50.0, float(trendline_forward))), 3)
        if trendline_backward is not None:
            ch["trendline_backward"] = round(max(0.0, min(50.0, float(trendline_backward))), 3)
        if trendline_intercept is not None:
            ch["trendline_intercept"] = round(float(trendline_intercept), 4)
        if trendline_period is not None:
            ch["trendline_period"] = max(2, min(64, int(trendline_period)))
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "major_tick_mark": str(ch.get("major_tick_mark") or ""),
            "minor_tick_mark": str(ch.get("minor_tick_mark") or ""),
            "drop_lines": bool(ch.get("drop_lines", False)),
            "hi_low_lines": bool(ch.get("hi_low_lines", False)),
            "up_down_bars": bool(ch.get("up_down_bars", False)),
            "up_down_gap_width": int(ch.get("up_down_gap_width") or 0),
            "trendline_type": str(ch.get("trendline_type") or ""),
            "trendline_forward": float(ch.get("trendline_forward") or 0.0),
            "trendline_backward": float(ch.get("trendline_backward") or 0.0),
            "trendline_intercept": ch.get("trendline_intercept"),
            "trendline_period": int(ch.get("trendline_period") or 0),
        }

    # ── Round 38 PowerPoint 16 Parity: PhotoAlbum, ModifyVerifier, BodyRot/Flags, Image Alpha/ClrRepl, 3D Chart View/DisplayUnits/SeriesLines ──

    def set_deck_photo_album_and_modify_verifier(
        self,
        *,
        photo_album_bw: bool | None = None,
        photo_album_show_captions: bool | None = None,
        photo_album_layout: str | None = None,
        photo_album_frame: str | None = None,
        modify_verifier_algorithm: str | None = None,
        modify_verifier_salt_b64: str | None = None,
        modify_verifier_hash_b64: str | None = None,
        modify_verifier_spin_count: int | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 presentation.xml <p:photoAlbum> and <p:modifyVerifier>."""
        if photo_album_bw is not None:
            self._deck["photo_album_bw"] = bool(photo_album_bw)
        if photo_album_show_captions is not None:
            self._deck["photo_album_show_captions"] = bool(photo_album_show_captions)
        if photo_album_layout is not None:
            self._deck["photo_album_layout"] = str(photo_album_layout).strip()
        if photo_album_frame is not None:
            self._deck["photo_album_frame"] = str(photo_album_frame).strip()
        if modify_verifier_algorithm is not None:
            self._deck["modify_verifier_algorithm"] = str(modify_verifier_algorithm).strip() or "SHA-512"
        if modify_verifier_salt_b64 is not None:
            self._deck["modify_verifier_salt_b64"] = str(modify_verifier_salt_b64).strip()
        if modify_verifier_hash_b64 is not None:
            self._deck["modify_verifier_hash_b64"] = str(modify_verifier_hash_b64).strip()
        if modify_verifier_spin_count is not None:
            self._deck["modify_verifier_spin_count"] = max(1, int(modify_verifier_spin_count))
        self.set_dirty(True)
        return {
            "photo_album_bw": bool(self._deck.get("photo_album_bw", False)),
            "photo_album_show_captions": bool(self._deck.get("photo_album_show_captions", False)),
            "photo_album_layout": str(self._deck.get("photo_album_layout") or ""),
            "photo_album_frame": str(self._deck.get("photo_album_frame") or ""),
            "modify_verifier_algorithm": str(self._deck.get("modify_verifier_algorithm") or ""),
            "modify_verifier_salt_b64": str(self._deck.get("modify_verifier_salt_b64") or ""),
            "modify_verifier_hash_b64": str(self._deck.get("modify_verifier_hash_b64") or ""),
            "modify_verifier_spin_count": int(self._deck.get("modify_verifier_spin_count") or 0),
        }

    def set_element_body_rot_flags_and_image_alpha_clrrepl(
        self,
        *,
        text_body_rot_deg: float | None = None,
        text_compat_ln_spc: bool | None = None,
        text_force_aa: bool | None = None,
        text_from_wordart: bool | None = None,
        img_alpha_pct: float | None = None,
        img_clr_repl_from: str | None = None,
        img_clr_repl_to: str | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 <a:bodyPr rot/compatLnSpc/forceAA/fromWordArt> and <a:blip><a:alphaModFix>/<a:clrChange>."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        if text_body_rot_deg is not None:
            target["text_body_rot_deg"] = round(max(-360.0, min(360.0, float(text_body_rot_deg))), 2)
        if text_compat_ln_spc is not None:
            target["text_compat_ln_spc"] = bool(text_compat_ln_spc)
        if text_force_aa is not None:
            target["text_force_aa"] = bool(text_force_aa)
        if text_from_wordart is not None:
            target["text_from_wordart"] = bool(text_from_wordart)
        if img_alpha_pct is not None:
            target["img_alpha_pct"] = round(max(0.0, min(100.0, float(img_alpha_pct))), 2)
        if img_clr_repl_from is not None:
            c1 = str(img_clr_repl_from).strip().lstrip("#")
            target["img_clr_repl_from"] = f"#{c1.upper()}" if len(c1) == 6 else ""
        if img_clr_repl_to is not None:
            c2 = str(img_clr_repl_to).strip().lstrip("#")
            target["img_clr_repl_to"] = f"#{c2.upper()}" if len(c2) == 6 else ""
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "text_body_rot_deg": float(target.get("text_body_rot_deg") or 0.0),
            "text_compat_ln_spc": bool(target.get("text_compat_ln_spc", False)),
            "text_force_aa": bool(target.get("text_force_aa", False)),
            "text_from_wordart": bool(target.get("text_from_wordart", False)),
            "img_alpha_pct": float(target.get("img_alpha_pct") or 0.0),
            "img_clr_repl_from": str(target.get("img_clr_repl_from") or ""),
            "img_clr_repl_to": str(target.get("img_clr_repl_to") or ""),
        }

    def set_chart_view3d_disp_units_crosses_and_ser_lines(
        self,
        *,
        view_3d: bool | None = None,
        view_3d_rot_x: int | None = None,
        view_3d_rot_y: int | None = None,
        view_3d_perspective: int | None = None,
        view_3d_right_angle_axes: bool | None = None,
        display_units: str | None = None,
        series_lines: bool | None = None,
        show_dlbls_over_max: bool | None = None,
        cat_axis_crosses: str | None = None,
        val_axis_crosses: str | None = None,
        val_axis_cross_between: str | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 chart <c:view3D>, <c:bar3DChart>, <c:dispUnits>, <c:serLines/>, <c:showDLblsOverMax/> and axis crossing rules."""
        target = self._resolve_r31_element(element_id)
        if target is None or str(target.get("kind") or "") != "chart":
            slides = self._deck.get("slides") or []
            if 0 <= self._cur_idx < len(slides):
                target = next((e for e in (slides[self._cur_idx].get("elements") or []) if str(e.get("kind") or "") == "chart"), None)
        if target is None:
            return {}
        ch = target.setdefault("chart", {})
        if view_3d is not None:
            ch["view_3d"] = bool(view_3d)
        if view_3d_rot_x is not None:
            ch["view_3d_rot_x"] = max(-90, min(90, int(view_3d_rot_x)))
        if view_3d_rot_y is not None:
            ch["view_3d_rot_y"] = max(0, min(360, int(view_3d_rot_y)))
        if view_3d_perspective is not None:
            ch["view_3d_perspective"] = max(0, min(240, int(view_3d_perspective)))
        if view_3d_right_angle_axes is not None:
            ch["view_3d_right_angle_axes"] = bool(view_3d_right_angle_axes)
        if display_units is not None:
            du = str(display_units).strip()
            valid_du = ("", "hundreds", "thousands", "tenThousands", "hundredThousands", "millions", "tenMillions", "hundredMillions", "billions", "trillions")
            ch["display_units"] = du if du in valid_du else ""
        if series_lines is not None:
            ch["series_lines"] = bool(series_lines)
        if show_dlbls_over_max is not None:
            ch["show_dlbls_over_max"] = bool(show_dlbls_over_max)
        if cat_axis_crosses is not None:
            cc = str(cat_axis_crosses).strip()
            ch["cat_axis_crosses"] = cc if cc in ("", "autoZero", "min", "max") else ""
        if val_axis_crosses is not None:
            vc = str(val_axis_crosses).strip()
            ch["val_axis_crosses"] = vc if vc in ("", "autoZero", "min", "max") else ""
        if val_axis_cross_between is not None:
            cb = str(val_axis_cross_between).strip()
            ch["val_axis_cross_between"] = cb if cb in ("", "between", "midCat") else ""
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "view_3d": bool(ch.get("view_3d", False)),
            "view_3d_rot_x": int(ch.get("view_3d_rot_x") or 0),
            "view_3d_rot_y": int(ch.get("view_3d_rot_y") or 0),
            "view_3d_perspective": int(ch.get("view_3d_perspective") or 0),
            "view_3d_right_angle_axes": bool(ch.get("view_3d_right_angle_axes", False)),
            "display_units": str(ch.get("display_units") or ""),
            "series_lines": bool(ch.get("series_lines", False)),
            "show_dlbls_over_max": bool(ch.get("show_dlbls_over_max", False)),
            "cat_axis_crosses": str(ch.get("cat_axis_crosses") or ""),
            "val_axis_crosses": str(ch.get("val_axis_crosses") or ""),
            "val_axis_cross_between": str(ch.get("val_axis_cross_between") or ""),
        }

    # ── Round 39 PowerPoint 16 OOXML Parity: Combo Secondary Axis, Bubble Chart & Preset Shadow/Anim Repeat ──

    def insert_combo_secondary_axis_chart(
        self,
        *,
        title: str = "Revenue vs Margin",
        categories: list[str] | None = None,
        primary_name: str = "Revenue (M)",
        primary_values: list[float] | None = None,
        primary_color: str = "#185ABD",
        secondary_name: str = "Margin %",
        secondary_values: list[float] | None = None,
        secondary_color: str = "#C43E1C",
        val_axis_title: str = "Revenue (M)",
        secondary_val_axis_title: str = "Margin (%)",
        show_data_labels: bool = True,
        x_pt: float = 40.0,
        y_pt: float = 110.0,
        w_pt: float = 430.0,
        h_pt: float = 340.0,
    ) -> dict[str, Any]:
        """Insert a native PowerPoint 16 Combo Chart (<c:barChart> + <c:lineChart>) with a right-hand Secondary Value Axis."""
        cats = list(categories or ["Q1", "Q2", "Q3", "Q4"])
        pvals = [float(v) for v in (primary_values or [120.0, 165.0, 148.0, 210.0])]
        svals = [float(v) for v in (secondary_values or [18.0, 24.0, 21.0, 29.0])]
        el_id = f"combo_ch_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": "chart",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "fill_color": "#FFFFFF",
            "stroke_color": "#CBD5E1",
            "stroke_pt": 1.0,
            "chart": {
                "chart_type": "bar",
                "title": str(title),
                "categories": cats,
                "show_data_labels": bool(show_data_labels),
                "legend_pos": "b",
                "val_axis_title": str(val_axis_title),
                "secondary_val_axis_title": str(secondary_val_axis_title),
                "series": [
                    {
                        "name": str(primary_name),
                        "values": pvals,
                        "color": str(primary_color),
                        "chart_type": "bar",
                        "secondary_axis": False,
                    },
                    {
                        "name": str(secondary_name),
                        "values": svals,
                        "color": str(secondary_color),
                        "chart_type": "line_markers",
                        "secondary_axis": True,
                    },
                ],
            },
        }
        slides = self._deck.setdefault("slides", [])
        if 0 <= self._cur_idx < len(slides):
            slides[self._cur_idx].setdefault("elements", []).append(el)
            self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": el_id,
            "title": str(title),
            "series_count": 2,
            "has_secondary_axis": True,
            "secondary_val_axis_title": str(secondary_val_axis_title),
        }

    def insert_bubble_chart_with_scale_and_size_mode(
        self,
        *,
        title: str = "Portfolio Impact Matrix",
        series_name: str = "Projects",
        x_values: list[float] | None = None,
        y_values: list[float] | None = None,
        bubble_sizes: list[float] | None = None,
        color: str = "#0F766E",
        bubble_scale: int = 85,
        bubble_size_represents: str = "w",
        show_neg_bubbles: bool = True,
        bubble_3d: bool = True,
        cat_axis_title: str = "Effort Index",
        val_axis_title: str = "ROI Score",
        show_data_labels: bool = True,
        x_pt: float = 490.0,
        y_pt: float = 110.0,
        w_pt: float = 430.0,
        h_pt: float = 340.0,
    ) -> dict[str, Any]:
        """Insert a native PowerPoint 16 Bubble Chart (<c:bubbleChart> with <c:bubbleScale>, <c:sizeRepresents>, <c:showNegBubbles>, <c:bubble3D>)."""
        xs = [float(v) for v in (x_values or [15.0, 35.0, 60.0, 82.0])]
        ys = [float(v) for v in (y_values or [30.0, 68.0, 52.0, 88.0])]
        sz = [float(v) for v in (bubble_sizes or [12.0, 28.0, 19.0, 36.0])]
        rep = str(bubble_size_represents or "area").strip().lower()
        if rep not in ("area", "w"):
            rep = "area"
        bscale = max(10, min(300, int(bubble_scale or 100)))
        el_id = f"bubble_ch_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": "chart",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "fill_color": "#FFFFFF",
            "stroke_color": "#CBD5E1",
            "stroke_pt": 1.0,
            "chart": {
                "chart_type": "bubble",
                "title": str(title),
                "categories": [str(int(x)) for x in xs],
                "show_data_labels": bool(show_data_labels),
                "legend_pos": "b",
                "cat_axis_title": str(cat_axis_title),
                "val_axis_title": str(val_axis_title),
                "bubble_scale": bscale,
                "bubble_size_represents": rep,
                "show_neg_bubbles": bool(show_neg_bubbles),
                "bubble_3d": bool(bubble_3d),
                "series": [
                    {
                        "name": str(series_name),
                        "x_values": xs,
                        "values": ys,
                        "bubble_sizes": sz,
                        "color": str(color),
                    }
                ],
            },
        }
        slides = self._deck.setdefault("slides", [])
        if 0 <= self._cur_idx < len(slides):
            slides[self._cur_idx].setdefault("elements", []).append(el)
            self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": el_id,
            "title": str(title),
            "bubble_scale": bscale,
            "bubble_size_represents": rep,
            "show_neg_bubbles": bool(show_neg_bubbles),
            "bubble_3d": bool(bubble_3d),
            "point_count": len(ys),
        }

    def configure_shape_preset_shadow_and_anim_repeat(
        self,
        *,
        preset_shadow: str | None = None,
        preset_shadow_color: str | None = None,
        animation: str | None = None,
        animation_repeat_count: int | None = None,
        animation_auto_reverse: bool | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Configure PowerPoint 16 Preset Shadow (<a:prstShdw>) and Animation Timing repeatCount/autoRev on a slide element."""
        target = self._resolve_r31_element(element_id)
        if target is None:
            return {}
        if preset_shadow is not None:
            ps = str(preset_shadow).strip()
            valid_ps = {f"shdw{i}" for i in range(1, 21)}
            target["preset_shadow"] = ps if (ps == "" or ps in valid_ps) else "shdw14"
        if preset_shadow_color is not None:
            c = str(preset_shadow_color).strip().lstrip("#")
            target["preset_shadow_color"] = f"#{c.upper()}" if len(c) == 6 else ""
        if animation is not None:
            an = str(animation).strip().lower()
            target["animation"] = an if an in ("", "fade", "fly", "zoom") else "fade"
        if animation_repeat_count is not None:
            target["animation_repeat_count"] = max(0, min(100, int(animation_repeat_count)))
        if animation_auto_reverse is not None:
            target["animation_auto_reverse"] = bool(animation_auto_reverse)
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": str(target.get("id") or ""),
            "preset_shadow": str(target.get("preset_shadow") or ""),
            "preset_shadow_color": str(target.get("preset_shadow_color") or ""),
            "animation": str(target.get("animation") or ""),
            "animation_repeat_count": int(target.get("animation_repeat_count") or 0),
            "animation_auto_reverse": bool(target.get("animation_auto_reverse", False)),
        }

    # ── Round 40 PowerPoint 16 OOXML Parity: Merged Styled Tables, Routed <p:cxnSp> Connectors & 3D Pie + <c:dPt> ──

    def insert_merged_styled_table(
        self,
        rows: list[list[str]],
        *,
        merges: list[dict[str, int]] | None = None,
        cell_styles: list[dict[str, Any]] | None = None,
        x_pt: float = 36.0,
        y_pt: float = 72.0,
        w_pt: float = 400.0,
        h_pt: float = 210.0,
        table_last_row: bool = False,
        table_first_col: bool = False,
    ) -> dict[str, Any]:
        """Insert a native PowerPoint 16 table with gridSpan/rowSpan cell merges and per-cell fill/text/align styling."""
        clean_rows = [[str(c) for c in r] for r in (rows or [["Region", "H1 Revenue", ""], ["North", "420", "480"], ["", "510", "560"]])]
        clean_merges = [
            {
                "row": max(0, int(m.get("row", 0))),
                "col": max(0, int(m.get("col", 0))),
                "row_span": max(1, int(m.get("row_span", 1))),
                "col_span": max(1, int(m.get("col_span", 1))),
            }
            for m in (merges or [])
            if isinstance(m, dict)
        ]
        clean_styles = [
            {
                "row": max(0, int(cs.get("row", 0))),
                "col": max(0, int(cs.get("col", 0))),
                "fill_color": str(cs.get("fill_color") or ""),
                "text_color": str(cs.get("text_color") or ""),
                "bold": cs.get("bold"),
                "align": str(cs.get("align") or ""),
            }
            for cs in (cell_styles or [])
            if isinstance(cs, dict)
        ]
        el_id = f"tbl_r40_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": "table",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "table_rows": clean_rows,
            "table_merges": clean_merges,
            "table_cell_styles": clean_styles,
            "table_last_row": bool(table_last_row),
            "table_first_col": bool(table_first_col),
        }
        slides = self._deck.setdefault("slides", [])
        if 0 <= self._cur_idx < len(slides):
            slides[self._cur_idx].setdefault("elements", []).append(el)
            self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": el_id,
            "rows": len(clean_rows),
            "cols": max((len(r) for r in clean_rows), default=0),
            "merge_count": len(clean_merges),
            "styled_cell_count": len(clean_styles),
        }

    def insert_routed_elbow_or_curved_connector(
        self,
        *,
        connector_type: str = "elbow",
        x_pt: float = 448.0,
        y_pt: float = 105.0,
        w_pt: float = 96.0,
        h_pt: float = 60.0,
        stroke_color: str = "#185ABD",
        stroke_pt: float = 2.25,
        stroke_dash: str = "",
        start_arrow: bool = False,
        end_arrow: bool = True,
    ) -> dict[str, Any]:
        """Insert a native PowerPoint 16 routed connector (<p:cxnSp> bentConnector3 / curvedConnector3 / straightConnector1)."""
        ct = str(connector_type or "elbow").strip().lower()
        kind = "connector_curved" if ct in ("curved", "curve", "curvedconnector3") else (
            "connector_straight" if ct in ("straight", "straightconnector1") else "connector_elbow"
        )
        el_id = f"cxn_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": kind,
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "stroke_color": str(stroke_color or "#185ABD"),
            "stroke_pt": max(1.0, float(stroke_pt or 2.25)),
            "stroke_dash": str(stroke_dash or "").strip(),
            "start_arrow": bool(start_arrow),
            "end_arrow": bool(end_arrow),
        }
        slides = self._deck.setdefault("slides", [])
        if 0 <= self._cur_idx < len(slides):
            slides[self._cur_idx].setdefault("elements", []).append(el)
            self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": el_id,
            "kind": kind,
            "stroke_color": el["stroke_color"],
            "end_arrow": el["end_arrow"],
            "start_arrow": el["start_arrow"],
        }

    def insert_pie3d_chart_with_custom_slice_explosion(
        self,
        *,
        title: str = "Regional Share 3D",
        categories: list[str] | None = None,
        values: list[float] | None = None,
        data_points: list[dict[str, Any]] | None = None,
        rot_x: int = 32,
        rot_y: int = 25,
        show_data_labels: bool = True,
        show_percent: bool = True,
        x_pt: float = 556.0,
        y_pt: float = 72.0,
        w_pt: float = 368.0,
        h_pt: float = 350.0,
    ) -> dict[str, Any]:
        """Insert a native PowerPoint 16 3D Pie Chart (<c:pie3DChart>) with per-slice <c:dPt> custom colors and explosion."""
        cats = [str(c) for c in (categories or ["North", "Central", "South", "Export"])]
        vals = [float(v) for v in (values or [38.0, 27.0, 22.0, 13.0])]
        default_dp = [
            {"idx": 0, "fill_color": "#185ABD", "explosion": 0},
            {"idx": 1, "fill_color": "#C43E1C", "explosion": 28},
            {"idx": 2, "fill_color": "#0F766E", "explosion": 0},
            {"idx": 3, "fill_color": "#D97706", "explosion": 10},
        ]
        dps = [
            {
                "idx": max(0, int(dp.get("idx", i))),
                "fill_color": str(dp.get("fill_color") or ""),
                "explosion": max(0, min(400, int(dp.get("explosion") or 0))),
            }
            for i, dp in enumerate(data_points if data_points is not None else default_dp)
            if isinstance(dp, dict)
        ]
        el_id = f"pie3d_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": "chart",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "fill_color": "#FFFFFF",
            "stroke_color": "#CBD5E1",
            "stroke_pt": 1.0,
            "chart": {
                "chart_type": "pie_3d",
                "title": str(title),
                "categories": cats,
                "show_data_labels": bool(show_data_labels),
                "data_label_show_percent": bool(show_percent),
                "legend_pos": "b",
                "view_3d": True,
                "view_3d_rot_x": max(-90, min(90, int(rot_x))),
                "view_3d_rot_y": max(0, min(360, int(rot_y))),
                "series": [
                    {
                        "name": "Share",
                        "values": vals,
                        "data_points": dps,
                    }
                ],
            },
        }
        slides = self._deck.setdefault("slides", [])
        if 0 <= self._cur_idx < len(slides):
            slides[self._cur_idx].setdefault("elements", []).append(el)
            self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": el_id,
            "chart_type": "pie_3d",
            "title": str(title),
            "slice_count": len(vals),
            "data_point_count": len(dps),
            "rot_x": max(-90, min(90, int(rot_x))),
            "rot_y": max(0, min(360, int(rot_y))),
        }

    # ── Round 41 PowerPoint 16 OOXML Parity: <c:ofPieChart>, <a:custGeom> Freeform, <a:tableStyleId> & <a:hlinkMouseOver> ──

    def insert_of_pie_callout_chart(
        self,
        *,
        subtype: str = "pie_of_pie",
        title: str = "Revenue Breakdown (Pie of Pie)",
        categories: list[str] | None = None,
        values: list[float] | None = None,
        split_type: str = "pos",
        split_pos: float = 2.0,
        second_size_pct: int = 75,
        gap_width: int = 150,
        show_data_labels: bool = True,
        x_pt: float = 36.0,
        y_pt: float = 72.0,
        w_pt: float = 476.0,
        h_pt: float = 380.0,
    ) -> dict[str, Any]:
        """Insert a native PowerPoint 16 Pie-of-Pie or Bar-of-Pie chart (<c:ofPieChart> with <c:splitType>, <c:splitPos>, <c:secondPieSize>)."""
        st_kind = "bar_of_pie" if str(subtype or "pie_of_pie").strip().lower() in ("bar", "bar_of_pie", "barofpie") else "pie_of_pie"
        sp_type = str(split_type or "pos").strip().lower()
        if sp_type not in ("pos", "val", "percent", "auto", "cust"):
            sp_type = "pos"
        sp_pos = max(1.0, float(split_pos or 2.0))
        sec_sz = max(5, min(200, int(second_size_pct or 75)))
        gw = max(0, min(500, int(gap_width or 150)))
        cats = [str(c) for c in (categories or ["Enterprise", "Cloud", "Support", "Training", "Other"])]
        vals = [float(v) for v in (values or [42.0, 28.0, 14.0, 10.0, 6.0])]
        el_id = f"ofpie_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": "chart",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "fill_color": "#FFFFFF",
            "stroke_color": "#CBD5E1",
            "stroke_pt": 1.0,
            "chart": {
                "chart_type": st_kind,
                "title": str(title),
                "categories": cats,
                "show_data_labels": bool(show_data_labels),
                "data_label_show_percent": True,
                "legend_pos": "b",
                "gap_width": gw,
                "of_pie_split_type": sp_type,
                "of_pie_split_pos": sp_pos,
                "of_pie_second_size": sec_sz,
                "series": [
                    {
                        "name": "Share",
                        "values": vals,
                        "data_points": [
                            {"idx": 0, "fill_color": "#185ABD", "explosion": 0},
                            {"idx": 1, "fill_color": "#0F766E", "explosion": 0},
                            {"idx": 2, "fill_color": "#C43E1C", "explosion": 0},
                            {"idx": 3, "fill_color": "#D97706", "explosion": 0},
                            {"idx": 4, "fill_color": "#7C3AED", "explosion": 0},
                        ][: len(vals)],
                    }
                ],
            },
        }
        slides = self._deck.setdefault("slides", [])
        if 0 <= self._cur_idx < len(slides):
            slides[self._cur_idx].setdefault("elements", []).append(el)
            self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": el_id,
            "chart_type": st_kind,
            "title": str(title),
            "split_type": sp_type,
            "split_pos": sp_pos,
            "second_size_pct": sec_sz,
            "gap_width": gw,
            "slice_count": len(vals),
        }

    def insert_custom_freeform_vector_shape(
        self,
        *,
        path_cmds: list[dict[str, Any]] | None = None,
        text: str = "Freeform Ribbon",
        fill_color: str = "#185ABD",
        stroke_color: str = "#0F2B5B",
        stroke_pt: float = 1.6,
        text_color: str = "#FFFFFF",
        text_hover_url: str = "",
        x_pt: float = 532.0,
        y_pt: float = 72.0,
        w_pt: float = 392.0,
        h_pt: float = 148.0,
    ) -> dict[str, Any]:
        """Insert a native PowerPoint 16 custom freeform vector shape (<a:custGeom><a:pathLst><a:path>...) with optional text-run mouseover URL."""
        default_cmds = [
            {"op": "M", "pts": [[0.0, 0.18]]},
            {"op": "L", "pts": [[0.80, 0.18]]},
            {"op": "L", "pts": [[0.80, 0.0]]},
            {"op": "L", "pts": [[1.0, 0.50]]},
            {"op": "L", "pts": [[0.80, 1.0]]},
            {"op": "L", "pts": [[0.80, 0.82]]},
            {"op": "L", "pts": [[0.0, 0.82]]},
            {"op": "C", "pts": [[0.08, 0.62], [0.08, 0.38], [0.0, 0.18]]},
            {"op": "Z", "pts": []},
        ]
        cmds = list(path_cmds) if path_cmds else default_cmds
        el_id = f"freeform_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": "freeform",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "fill_color": str(fill_color or "#185ABD"),
            "stroke_color": str(stroke_color or "#0F2B5B"),
            "stroke_pt": max(0.5, float(stroke_pt or 1.6)),
            "text": str(text or ""),
            "font_family": "Calibri",
            "font_size_pt": 15.0,
            "bold": True,
            "text_color": str(text_color or "#FFFFFF"),
            "align": "center",
            "valign": "middle",
            "custom_path": cmds,
            "text_hover_url": str(text_hover_url or "").strip(),
        }
        slides = self._deck.setdefault("slides", [])
        if 0 <= self._cur_idx < len(slides):
            slides[self._cur_idx].setdefault("elements", []).append(el)
            self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": el_id,
            "kind": "freeform",
            "command_count": len(cmds),
            "has_cubic_bezier": any(str(c.get("op") or "").upper() == "C" for c in cmds if isinstance(c, dict)),
            "text_hover_url": el["text_hover_url"],
        }

    def apply_mouseover_action_and_table_style_guid(
        self,
        *,
        table_style_id: str = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}",
        rows: list[list[str]] | None = None,
        hover_shape_id: str | None = None,
        text_hover_url: str = "https://hms.pro.vn/docs",
        x_pt: float = 532.0,
        y_pt: float = 244.0,
        w_pt: float = 392.0,
        h_pt: float = 208.0,
    ) -> dict[str, Any]:
        """Insert/style a native PowerPoint 16 table with built-in <a:tableStyleId> GUID and attach text-run <a:hlinkMouseOver> to a shape."""
        guid = str(table_style_id or "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}").strip()
        clean_rows = [[str(c) for c in r] for r in (rows or [
            ["Segment", "FY25", "FY26 Plan"],
            ["Enterprise", "$4.2M", "$5.8M"],
            ["Cloud SaaS", "$2.8M", "$4.1M"],
            ["Total", "$7.0M", "$9.9M"],
        ])]
        tbl_id = f"tbl_guid_{uuid.uuid4().hex[:6]}"
        tbl_el: dict[str, Any] = {
            "id": tbl_id,
            "kind": "table",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "table_rows": clean_rows,
            "table_style_id": guid,
            "table_last_row": True,
            "table_first_col": True,
        }
        slides = self._deck.setdefault("slides", [])
        hover_applied_id = ""
        if 0 <= self._cur_idx < len(slides):
            elems = slides[self._cur_idx].setdefault("elements", [])
            elems.append(tbl_el)
            self._selected_id = tbl_id
            url_s = str(text_hover_url or "").strip()
            if url_s:
                tgt = self._resolve_r31_element(hover_shape_id) if hover_shape_id else next(
                    (e for e in reversed(elems) if str(e.get("kind") or "") not in ("table", "chart", "image")),
                    None,
                )
                if tgt is not None:
                    tgt["text_hover_url"] = url_s
                    hover_applied_id = str(tgt.get("id") or "")
        self.set_dirty(True)
        self._refresh_all()
        return {
            "table_id": tbl_id,
            "table_style_id": guid,
            "row_count": len(clean_rows),
            "hover_shape_id": hover_applied_id,
            "text_hover_url": str(text_hover_url or "").strip(),
        }

    # ── Round 42 PowerPoint 16 OOXML Parity: Stock OHLC Chart, Picture Bullets (<a:buBlip>), Morph/Wheel/Zoom & Quad/Arc Freeform ──

    def insert_stock_candlestick_ohlc_chart(
        self,
        *,
        chart_type: str = "stock_ohlc",
        title: str = "HMS Equity OHLC Performance",
        categories: list[str] | None = None,
        open_values: list[float] | None = None,
        high_values: list[float] | None = None,
        low_values: list[float] | None = None,
        close_values: list[float] | None = None,
        x_pt: float = 36.0,
        y_pt: float = 76.0,
        w_pt: float = 490.0,
        h_pt: float = 380.0,
    ) -> dict[str, Any]:
        """Insert a native PowerPoint 16 <c:stockChart> (OHLC 4-series candlestick or HLC 3-series high-low-close)."""
        ctype = "stock_hlc" if str(chart_type or "").strip().lower() in ("stock_hlc", "hlc") else "stock_ohlc"
        cats = [str(c) for c in (categories or ["Mon", "Tue", "Wed", "Thu", "Fri"])]
        o_vals = [float(v) for v in (open_values or [102.0, 110.0, 106.0, 114.0, 118.0])]
        h_vals = [float(v) for v in (high_values or [114.0, 117.0, 119.0, 125.0, 129.0])]
        l_vals = [float(v) for v in (low_values or [98.0, 103.0, 101.0, 109.0, 115.0])]
        c_vals = [float(v) for v in (close_values or [111.0, 105.0, 116.0, 121.0, 126.0])]
        if ctype == "stock_ohlc":
            ser = [
                {"name": "Open", "values": o_vals, "color": "#185ABD"},
                {"name": "High", "values": h_vals, "color": "#10B981"},
                {"name": "Low", "values": l_vals, "color": "#EF4444"},
                {"name": "Close", "values": c_vals, "color": "#0F172A"},
            ]
        else:
            ser = [
                {"name": "High", "values": h_vals, "color": "#10B981"},
                {"name": "Low", "values": l_vals, "color": "#EF4444"},
                {"name": "Close", "values": c_vals, "color": "#185ABD"},
            ]
        el_id = f"stk_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": "chart",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "chart": {
                "chart_type": ctype,
                "title": str(title or "Stock Performance"),
                "categories": cats,
                "series": ser,
                "hi_low_lines": True,
                "up_down_bars": ctype == "stock_ohlc",
                "legend_pos": "b",
            },
        }
        slides = self._deck.setdefault("slides", [])
        if 0 <= self._cur_idx < len(slides):
            slides[self._cur_idx].setdefault("elements", []).append(el)
            self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": el_id,
            "chart_type": ctype,
            "series_count": len(ser),
            "point_count": len(cats),
        }

    def insert_picture_bullet_list_box(
        self,
        items: list[str] | None = None,
        *,
        bullet_image_path: str | Path | None = None,
        bullet_image_name: str = "",
        bullet_color_hex: str = "#185ABD",
        x_pt: float = 548.0,
        y_pt: float = 76.0,
        w_pt: float = 376.0,
        h_pt: float = 176.0,
        font_size_pt: float = 15.0,
    ) -> dict[str, Any]:
        """Insert a native PowerPoint 16 picture-bullet textbox (<a:buBlip><a:blip r:embed='rId...'/></a:buBlip>)."""
        import base64 as _b64
        from PySide6.QtCore import QBuffer, QByteArray, QIODevice
        from PySide6.QtGui import QImage, QLinearGradient

        lines = [str(it).strip() for it in (items or [
            "Native OOXML Stock Candlestick Charts",
            "Picture Bullet Icons via a:buBlip",
            "Quadratic Bezier and Elliptical Arcs",
            "PowerPoint 16 Wheel, Zoom and Morph",
        ]) if str(it).strip()]
        media = self._deck.setdefault("media", {})
        img_name = str(bullet_image_name or "").strip()
        if bullet_image_path is not None and Path(bullet_image_path).is_file():
            raw = Path(bullet_image_path).read_bytes()
            img_name = img_name or Path(bullet_image_path).name
            media[img_name] = _b64.b64encode(raw).decode("ascii")
        elif not img_name or img_name not in media:
            img_name = img_name or f"bullet_icon_{uuid.uuid4().hex[:6]}.png"
            img = QImage(24, 24, QImage.Format.Format_ARGB32)
            img.fill(Qt.GlobalColor.transparent)
            pt = QPainter(img)
            pt.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            bcol = QColor(bullet_color_hex) if QColor(bullet_color_hex).isValid() else QColor("#185ABD")
            pt.setPen(Qt.PenStyle.NoPen)
            pt.setBrush(bcol)
            pt.drawRoundedRect(2, 2, 20, 20, 5.0, 5.0)
            pt.setBrush(QColor("#FFFFFF"))
            pt.drawEllipse(8, 8, 8, 8)
            pt.end()
            ba = QByteArray()
            buf = QBuffer(ba)
            buf.open(QIODevice.OpenModeFlag.WriteOnly)
            img.save(buf, "PNG")
            buf.close()
            media[img_name] = _b64.b64encode(bytes(ba)).decode("ascii")

        el_id = f"pbul_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": "textbox",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "fill_color": "#F8FAFC",
            "stroke_color": "#CBD5E1",
            "stroke_pt": 1.0,
            "text": "\n".join(lines),
            "list_kind": "bullet",
            "bullet_image_name": img_name,
            "font_family": "Calibri",
            "font_size_pt": max(10.0, float(font_size_pt or 15.0)),
            "text_color": "#0F172A",
            "align": "left",
            "vertical_align": "top",
            "margin_left_pt": 12.0,
            "margin_top_pt": 10.0,
            "margin_right_pt": 10.0,
            "space_after_pt": 6.0,
        }
        slides = self._deck.setdefault("slides", [])
        if 0 <= self._cur_idx < len(slides):
            slides[self._cur_idx].setdefault("elements", []).append(el)
            self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": el_id,
            "bullet_image_name": img_name,
            "item_count": len(lines),
            "media_bytes": len(_b64.b64decode(media[img_name])),
        }

    def configure_morph_wheel_zoom_transition_and_quad_arc_shape(
        self,
        *,
        transition: str = "wheel",
        transition_dir: str = "in",
        transition_duration_ms: int = 800,
        shape_text: str = "Quad + Arc Vector Ribbon",
        x_pt: float = 548.0,
        y_pt: float = 276.0,
        w_pt: float = 376.0,
        h_pt: float = 180.0,
        fill_color: str = "#DBEAFE",
        stroke_color: str = "#185ABD",
    ) -> dict[str, Any]:
        """Apply wheel/zoom/morph slide transition and insert a <a:custGeom> shape using <a:quadBezTo> and <a:arcTo>."""
        tr = str(transition or "wheel").strip().lower()
        if tr not in ("wheel", "zoom", "morph"):
            tr = "wheel"
        tdir = "out" if str(transition_dir or "in").strip().lower() == "out" else "in"
        dur_ms = max(0, min(60000, int(transition_duration_ms or 0)))

        cmds = [
            {"op": "M", "pts": [[0.06, 0.78]]},
            {"op": "Q", "pts": [[0.45, 0.08], [0.84, 0.42]]},
            {"op": "A", "pts": [[0.14, 0.24], [-90.0, 180.0]]},
            {"op": "L", "pts": [[0.06, 0.78]]},
            {"op": "Z", "pts": []},
        ]
        el_id = f"qa_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": "freeform",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "fill_color": str(fill_color or "#DBEAFE"),
            "stroke_color": str(stroke_color or "#185ABD"),
            "stroke_pt": 2.0,
            "text": str(shape_text or "Quad + Arc Vector Ribbon"),
            "font_family": "Calibri",
            "font_size_pt": 13.0,
            "bold": True,
            "text_color": "#0F172A",
            "align": "center",
            "vertical_align": "middle",
            "custom_path": cmds,
        }
        slides = self._deck.setdefault("slides", [])
        if 0 <= self._cur_idx < len(slides):
            sl = slides[self._cur_idx]
            sl["transition"] = tr
            if tr == "zoom":
                sl["transition_dir"] = tdir
            if dur_ms > 0:
                sl["transition_duration_ms"] = dur_ms
            sl.setdefault("elements", []).append(el)
            self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "shape_id": el_id,
            "transition": tr,
            "transition_dir": tdir if tr == "zoom" else "",
            "transition_duration_ms": dur_ms,
            "has_quad_bezier": True,
            "has_elliptical_arc": True,
            "command_count": len(cmds),
        }

    # ── Round 43 PowerPoint 16 OOXML Parity: 3D Surface/Contour Chart (<c:surface3DChart>), Picture-Filled Shape (<a:blipFill>), Motion/Spin/Scale/Color Animations & 20 Extended Transitions ──

    def insert_surface_3d_contour_chart(
        self,
        *,
        chart_type: str = "surface3d",
        title: str = "3D Thermal Response Surface",
        categories: list[str] | None = None,
        series: list[dict[str, Any]] | None = None,
        x_pt: float = 36.0,
        y_pt: float = 72.0,
        w_pt: float = 490.0,
        h_pt: float = 385.0,
    ) -> dict[str, Any]:
        """Insert a native PowerPoint 16 <c:surface3DChart> / <c:surfaceChart> (3D color-banded mesh, wireframe, or 2D contour)."""
        ct = str(chart_type or "surface3d").strip().lower()
        if ct not in ("surface3d", "surface3d_wireframe", "surface", "surface_wireframe"):
            ct = "surface3d"
        cats = [str(c) for c in (categories or ["10°C", "20°C", "30°C", "40°C", "50°C"])]
        ser = list(series or [
            {"name": "Zone A", "values": [18.0, 34.0, 58.0, 44.0, 26.0], "color": "#1E3A8A"},
            {"name": "Zone B", "values": [32.0, 62.0, 88.0, 74.0, 48.0], "color": "#0D9488"},
            {"name": "Zone C", "values": [45.0, 78.0, 96.0, 82.0, 56.0], "color": "#F59E0B"},
            {"name": "Zone D", "values": [28.0, 50.0, 68.0, 58.0, 36.0], "color": "#DC2626"},
        ])
        el_id = f"surf_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": "chart",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "fill_color": "#FFFFFF",
            "stroke_color": "#CBD5E1",
            "stroke_pt": 1.0,
            "chart": {
                "chart_type": ct,
                "title": str(title or "3D Surface Chart"),
                "categories": cats,
                "series": ser,
                "view_3d": ct in ("surface3d", "surface3d_wireframe"),
                "view_3d_rot_x": 15,
                "view_3d_rot_y": 20,
                "view_3d_perspective": 30,
                "legend_pos": "b",
            },
        }
        slides = self._deck.setdefault("slides", [])
        if 0 <= self._cur_idx < len(slides):
            slides[self._cur_idx].setdefault("elements", []).append(el)
            self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": el_id,
            "chart_type": ct,
            "wireframe": ct in ("surface3d_wireframe", "surface_wireframe"),
            "series_count": len(ser),
            "category_count": len(cats),
        }

    def insert_picture_filled_vector_shape(
        self,
        *,
        shape_kind: str = "roundRect",
        text: str = "Picture-Filled Vector Card",
        image_path: str | Path | None = None,
        image_name: str = "",
        tile: bool = False,
        x_pt: float = 548.0,
        y_pt: float = 72.0,
        w_pt: float = 376.0,
        h_pt: float = 176.0,
        stroke_color: str = "#185ABD",
    ) -> dict[str, Any]:
        """Insert a PowerPoint 16 vector shape filled with an embedded PNG texture via <a:blipFill> (stretch or tile)."""
        import base64 as _b64
        from PySide6.QtCore import QBuffer, QByteArray, QIODevice
        from PySide6.QtGui import QImage, QLinearGradient

        sk = str(shape_kind or "roundRect").strip()
        if sk not in ("rect", "roundRect", "ellipse", "diamond", "triangle", "star5", "rightArrow"):
            sk = "roundRect"
        media = self._deck.setdefault("media", {})
        img_name = str(image_name or "").strip()
        if image_path is not None and Path(image_path).is_file():
            raw = Path(image_path).read_bytes()
            img_name = img_name or Path(image_path).name
            media[img_name] = _b64.b64encode(raw).decode("ascii")
        elif not img_name or img_name not in media:
            img_name = img_name or f"shape_tex_{uuid.uuid4().hex[:6]}.png"
            img = QImage(160, 96, QImage.Format.Format_ARGB32)
            img.fill(QColor("#0F2B5B"))
            pt = QPainter(img)
            pt.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            grad = QLinearGradient(0.0, 0.0, 160.0, 96.0)
            grad.setColorAt(0.0, QColor("#0F2B5B"))
            grad.setColorAt(0.5, QColor("#185ABD"))
            grad.setColorAt(1.0, QColor("#0D9488"))
            pt.fillRect(0, 0, 160, 96, grad)
            pt.setPen(QPen(QColor(255, 255, 255, 42), 2.0))
            for off in range(-96, 200, 18):
                pt.drawLine(off, 0, off + 96, 96)
            pt.setPen(Qt.PenStyle.NoPen)
            pt.setBrush(QColor(255, 255, 255, 36))
            pt.drawEllipse(112, -16, 68, 68)
            pt.drawEllipse(-20, 52, 72, 72)
            pt.end()
            ba = QByteArray()
            buf = QBuffer(ba)
            buf.open(QIODevice.OpenModeFlag.WriteOnly)
            img.save(buf, "PNG")
            buf.close()
            media[img_name] = _b64.b64encode(bytes(ba)).decode("ascii")

        el_id = f"picsh_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": sk,
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "fill_image_name": img_name,
            "fill_image_tile": bool(tile),
            "stroke_color": str(stroke_color or "#185ABD"),
            "stroke_pt": 2.0,
            "text": str(text or ""),
            "font_family": "Calibri",
            "font_size_pt": 15.0,
            "bold": True,
            "text_color": "#FFFFFF",
            "text_shadow": True,
            "align": "center",
            "vertical_align": "middle",
        }
        slides = self._deck.setdefault("slides", [])
        if 0 <= self._cur_idx < len(slides):
            slides[self._cur_idx].setdefault("elements", []).append(el)
            self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": el_id,
            "shape_kind": sk,
            "fill_image_name": img_name,
            "fill_image_tile": bool(tile),
            "media_bytes": len(_b64.b64decode(media[img_name])),
        }

    def configure_motion_rot_scale_color_animations_and_transitions(
        self,
        *,
        transition: str = "glitter",
        transition_duration_ms: int = 900,
        motion_path: str = "M 0 0 L 0.22 0.08 E",
        spin_deg: float = 360.0,
        scale_pct: float = 135.0,
        fill_color_target: str = "#EA580C",
        add_demo_shapes: bool = True,
    ) -> dict[str, Any]:
        """Apply PowerPoint 16 extended slide transition (20 types incl. p14:glitter/vortex/cube/doors/ripple) and rich animMotion/animRot/animScale/animClr shapes."""
        valid_tr = {
            "fade", "push", "wipe", "split", "cut", "wheel", "zoom", "morph",
            "blinds", "checker", "dissolve", "comb", "strips", "cover", "pull",
            "plus", "diamond", "circle", "wedge", "newsflash", "random_bar",
            "vortex", "cube", "doors", "ripple", "honeycomb", "glitter", "gallery",
        }
        tr = str(transition or "glitter").strip().lower()
        if tr not in valid_tr:
            tr = "glitter"
        dur_ms = max(100, min(60000, int(transition_duration_ms or 900)))
        col_hex = str(fill_color_target or "#EA580C").strip()
        if not col_hex.startswith("#"):
            col_hex = f"#{col_hex}"

        created_ids: list[str] = []
        slides = self._deck.setdefault("slides", [])
        if 0 <= self._cur_idx < len(slides):
            sl = slides[self._cur_idx]
            sl["transition"] = tr
            sl["transition_duration_ms"] = dur_ms
            if add_demo_shapes:
                specs = [
                    ("motion", "Motion Path\n(animMotion)", 548.0, 274.0, 178.0, 82.0, "#EFF6FF", "#185ABD", {"animation_motion_path": str(motion_path or "M 0 0 L 0.22 0.08 E")}),
                    ("spin", f"Spin {int(round(spin_deg))}°\n(animRot)", 746.0, 274.0, 178.0, 82.0, "#F0FDFA", "#0D9488", {"animation_spin_deg": float(spin_deg)}),
                    ("grow_shrink", f"Scale {int(round(scale_pct))}%\n(animScale)", 548.0, 374.0, 178.0, 82.0, "#FEF3C7", "#D97706", {"animation_scale_pct": float(scale_pct)}),
                    ("fill_color", f"Color {col_hex}\n(animClr)", 746.0, 374.0, 178.0, 82.0, "#FFF1F2", "#E11D48", {"animation_color": col_hex}),
                ]
                elems = sl.setdefault("elements", [])
                for anim_k, lbl, bx, by, bw, bh, bg_c, st_c, extra in specs:
                    eid = f"anim_{anim_k}_{uuid.uuid4().hex[:5]}"
                    el: dict[str, Any] = {
                        "id": eid,
                        "kind": "roundRect",
                        "x_pt": bx,
                        "y_pt": by,
                        "w_pt": bw,
                        "h_pt": bh,
                        "fill_color": bg_c,
                        "stroke_color": st_c,
                        "stroke_pt": 1.6,
                        "text": lbl,
                        "font_family": "Calibri",
                        "font_size_pt": 11.5,
                        "bold": True,
                        "text_color": "#0F172A",
                        "align": "center",
                        "vertical_align": "middle",
                        "animation": anim_k,
                        "animation_duration_ms": 800,
                    }
                    el.update(extra)
                    elems.append(el)
                    created_ids.append(eid)
                if created_ids:
                    self._selected_id = created_ids[0]
        self.set_dirty(True)
        self._refresh_all()
        return {
            "transition": tr,
            "transition_duration_ms": dur_ms,
            "created_shape_ids": created_ids,
            "animation_types": ["motion", "spin", "grow_shrink", "fill_color"] if created_ids else [],
            "motion_path": str(motion_path),
            "spin_deg": float(spin_deg),
            "scale_pct": float(scale_pct),
            "fill_color_target": col_hex,
        }

    # ── Round 44 PowerPoint 16 OOXML Parity: Glued Flowchart Connectors (<a:stCxn>/<a:endCxn>), Callouts & Action Buttons, 3D Cylinder/Pyramid Charts & Transition Sound ──

    def insert_glued_flowchart_connector_between_shapes(
        self,
        start_shape_id: str,
        end_shape_id: str,
        *,
        connector_type: str = "elbow",
        start_site_idx: int = 3,
        end_site_idx: int = 1,
        stroke_color: str = "#185ABD",
        stroke_pt: float = 2.25,
        end_arrow: bool = True,
        start_arrow: bool = False,
    ) -> dict[str, Any]:
        """Insert a PowerPoint 16 glued connector (<p:cxnSp><p:nvCxnSpPr><p:cNvCxnSpPr><a:stCxn/><a:endCxn/>) anchored to two shapes."""
        slides = self._deck.setdefault("slides", [])
        if not (0 <= self._cur_idx < len(slides)):
            return {}
        elems = slides[self._cur_idx].setdefault("elements", [])
        by_id = {str(e.get("id") or ""): e for e in elems}
        sh_a = by_id.get(str(start_shape_id or "").strip())
        sh_b = by_id.get(str(end_shape_id or "").strip())
        if sh_a is None or sh_b is None:
            raise ValueError(f"Both start_shape_id ({start_shape_id}) and end_shape_id ({end_shape_id}) must exist on current slide")

        def _site_pt(sh: dict[str, Any], idx: int) -> tuple[float, float]:
            sx, sy = float(sh.get("x_pt", 0.0)), float(sh.get("y_pt", 0.0))
            sw, shh = float(sh.get("w_pt", 100.0)), float(sh.get("h_pt", 60.0))
            m = int(idx) % 4
            if m == 0:
                return (sx + sw * 0.5, sy)
            if m == 1:
                return (sx, sy + shh * 0.5)
            if m == 2:
                return (sx + sw * 0.5, sy + shh)
            return (sx + sw, sy + shh * 0.5)

        p0x, p0y = _site_pt(sh_a, start_site_idx)
        p1x, p1y = _site_pt(sh_b, end_site_idx)
        ct = str(connector_type or "elbow").strip().lower()
        kind = "connector_curved" if ct in ("curved", "curve", "curvedconnector3") else (
            "connector_straight" if ct in ("straight", "straightconnector1") else "connector_elbow"
        )
        flip_h = p1x < p0x
        flip_v = p1y < p0y
        bx = min(p0x, p1x)
        by = min(p0y, p1y)
        bw = max(8.0, abs(p1x - p0x))
        bh = max(8.0, abs(p1y - p0y))
        el_id = f"glue_cxn_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": kind,
            "x_pt": round(bx, 2),
            "y_pt": round(by, 2),
            "w_pt": round(bw, 2),
            "h_pt": round(bh, 2),
            "flip_h": flip_h,
            "flip_v": flip_v,
            "stroke_color": str(stroke_color or "#185ABD"),
            "stroke_pt": max(1.0, float(stroke_pt or 2.25)),
            "start_arrow": bool(start_arrow),
            "end_arrow": bool(end_arrow),
            "start_conn_id": str(start_shape_id).strip(),
            "start_conn_idx": max(0, int(start_site_idx)),
            "end_conn_id": str(end_shape_id).strip(),
            "end_conn_idx": max(0, int(end_site_idx)),
        }
        elems.append(el)
        self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "id": el_id,
            "kind": kind,
            "start_conn_id": el["start_conn_id"],
            "start_conn_idx": el["start_conn_idx"],
            "end_conn_id": el["end_conn_id"],
            "end_conn_idx": el["end_conn_idx"],
            "x_pt": el["x_pt"],
            "y_pt": el["y_pt"],
            "w_pt": el["w_pt"],
            "h_pt": el["h_pt"],
        }

    def insert_callout_and_action_button_shapes(
        self,
        *,
        callout_text: str = "Key Architecture Insight",
        cloud_text: str = "Cloud Sync Idea",
        action_label: str = "Next Slide",
        action_kind: str = "actionButtonForwardNext",
        click_action: str = "next_slide",
        base_x_pt: float = 36.0,
        base_y_pt: float = 285.0,
    ) -> dict[str, Any]:
        """Insert native PowerPoint 16 Callout (wedgeRoundRectCallout, cloudCallout) and Action Button shapes."""
        slides = self._deck.setdefault("slides", [])
        if not (0 <= self._cur_idx < len(slides)):
            return {}
        elems = slides[self._cur_idx].setdefault("elements", [])
        valid_actions = {
            "actionButtonForwardNext",
            "actionButtonBackPrevious",
            "actionButtonHome",
            "actionButtonInformation",
            "actionButtonBeginning",
            "actionButtonEnd",
            "actionButtonReturn",
            "actionButtonSound",
        }
        ak = str(action_kind or "actionButtonForwardNext").strip()
        if ak not in valid_actions:
            ak = "actionButtonForwardNext"
        c1_id = f"callout_wedge_{uuid.uuid4().hex[:5]}"
        c2_id = f"callout_cloud_{uuid.uuid4().hex[:5]}"
        ab_id = f"action_btn_{uuid.uuid4().hex[:5]}"
        new_els = [
            {
                "id": c1_id,
                "kind": "wedgeRoundRectCallout",
                "x_pt": float(base_x_pt),
                "y_pt": float(base_y_pt),
                "w_pt": 195.0,
                "h_pt": 98.0,
                "fill_color": "#FEF3C7",
                "stroke_color": "#D97706",
                "stroke_pt": 1.6,
                "text": str(callout_text),
                "font_family": "Calibri",
                "font_size_pt": 12.0,
                "bold": True,
                "text_color": "#78350F",
                "align": "center",
                "vertical_align": "middle",
            },
            {
                "id": c2_id,
                "kind": "cloudCallout",
                "x_pt": float(base_x_pt) + 215.0,
                "y_pt": float(base_y_pt),
                "w_pt": 195.0,
                "h_pt": 98.0,
                "fill_color": "#DBEAFE",
                "stroke_color": "#185ABD",
                "stroke_pt": 1.6,
                "text": str(cloud_text),
                "font_family": "Calibri",
                "font_size_pt": 12.0,
                "bold": True,
                "text_color": "#1E3A8A",
                "align": "center",
                "vertical_align": "middle",
            },
            {
                "id": ab_id,
                "kind": ak,
                "x_pt": float(base_x_pt),
                "y_pt": float(base_y_pt) + 122.0,
                "w_pt": 152.0,
                "h_pt": 46.0,
                "fill_color": "#185ABD",
                "stroke_color": "#0F3D85",
                "stroke_pt": 1.5,
                "text": str(action_label),
                "font_family": "Calibri",
                "font_size_pt": 12.5,
                "bold": True,
                "text_color": "#FFFFFF",
                "align": "center",
                "vertical_align": "middle",
                "click_action": str(click_action or "next_slide"),
            },
        ]
        elems.extend(new_els)
        self._selected_id = c1_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "wedge_callout_id": c1_id,
            "cloud_callout_id": c2_id,
            "action_button_id": ab_id,
            "action_kind": ak,
            "shape_kinds": ["wedgeRoundRectCallout", "cloudCallout", ak],
        }

    def insert_3d_cylinder_pyramid_chart_and_transition_sound(
        self,
        *,
        title: str = "Q1–Q4 3D Cylinder Growth",
        categories: list[str] | None = None,
        series_name: str = "Revenue",
        values: list[float] | None = None,
        bar_shape: str = "cylinder",
        gap_depth: int = 180,
        sound_filename: str = "hms_r44_chime.wav",
        transition: str = "fade",
        transition_duration_ms: int = 1200,
        x_pt: float = 485.0,
        y_pt: float = 78.0,
        w_pt: float = 435.0,
        h_pt: float = 378.0,
    ) -> dict[str, Any]:
        """Insert a PowerPoint 16 3D Cylinder/Cone/Pyramid Chart (<c:shape>/<c:gapDepth>) and embed a slide transition WAV sound (<p:sndAc>)."""
        import base64 as _b64
        import math as _math
        import struct as _struct
        import wave as _wave
        import io as _io

        slides = self._deck.setdefault("slides", [])
        if not (0 <= self._cur_idx < len(slides)):
            return {}
        sl = slides[self._cur_idx]
        bs = str(bar_shape or "cylinder").strip()
        if bs not in ("box", "cylinder", "cone", "coneToMax", "pyramid", "pyramidToMax"):
            bs = "cylinder"
        gd = max(0, min(500, int(gap_depth or 180)))
        cats = [str(c) for c in (categories or ["Q1", "Q2", "Q3", "Q4"])]
        vals = [float(v) for v in (values or [44.0, 62.0, 78.0, 96.0])]

        el_id = f"cyl3d_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": "chart",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "fill_color": "#FFFFFF",
            "stroke_color": "#CBD5E1",
            "stroke_pt": 1.0,
            "chart": {
                "chart_type": "bar",
                "title": str(title),
                "categories": cats,
                "show_data_labels": True,
                "legend_pos": "b",
                "view_3d": True,
                "view_3d_rot_x": 15,
                "view_3d_rot_y": 20,
                "bar_shape": bs,
                "gap_depth": gd,
                "series": [
                    {
                        "name": str(series_name),
                        "values": vals,
                        "color": "#185ABD",
                    }
                ],
            },
        }
        sl.setdefault("elements", []).append(el)

        # Synthesize compact valid 8kHz mono PCM WAV chime into deck media & link to slide transition
        snd_name = str(sound_filename or "hms_r44_chime.wav").strip()
        if not snd_name.lower().endswith(".wav"):
            snd_name += ".wav"
        sr = 8000
        n_frames = int(sr * 0.10)
        pcm = bytearray()
        for i in range(n_frames):
            env = max(0.0, 1.0 - i / float(n_frames))
            s_val = int(14000.0 * env * _math.sin(2.0 * _math.pi * 880.0 * i / sr))
            pcm.extend(_struct.pack("<h", max(-32767, min(32767, s_val))))
        wbuf = _io.BytesIO()
        with _wave.open(wbuf, "wb") as wf:
            wf.setnchannels(1)
            wf.setsampwidth(2)
            wf.setframerate(sr)
            wf.writeframes(bytes(pcm))
        wav_raw = wbuf.getvalue()
        self._deck.setdefault("media", {})[snd_name] = _b64.b64encode(wav_raw).decode("ascii")
        sl["transition"] = str(transition or "fade").strip().lower() or "fade"
        sl["transition_duration_ms"] = max(100, min(60000, int(transition_duration_ms or 1200)))
        sl["transition_sound_name"] = snd_name

        self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "chart_id": el_id,
            "bar_shape": bs,
            "gap_depth": gd,
            "transition": sl["transition"],
            "transition_sound_name": snd_name,
            "wav_bytes": len(wav_raw),
        }

    # ── Round 45 PowerPoint 16 OOXML Parity Methods ──

    def insert_diagonal_bordered_comparison_table(
        self,
        *,
        rows: list[list[str]] | None = None,
        diag_cells: list[dict[str, Any]] | None = None,
        x_pt: float = 36.0,
        y_pt: float = 92.0,
        w_pt: float = 410.0,
        h_pt: float = 195.0,
    ) -> dict[str, Any]:
        """Insert a PowerPoint 16 table with cell diagonal borders (<a:lnTlToBr> / <a:lnBlToTr>)."""
        slides = self._deck.setdefault("slides", [])
        if not (0 <= self._cur_idx < len(slides)):
            return {}
        sl = slides[self._cur_idx]
        tbl_rows = rows or [
            ["Tier / KPI", "Standard", "Pro", "Enterprise"],
            ["SLA Uptime", "99.5%", "99.9%", "99.99%"],
            ["Latency", "45 ms", "18 ms", "8 ms"],
            ["Custom Split", "N/A", "Included", "Included"],
        ]
        cell_styles = list(
            diag_cells
            or [
                {
                    "row": 0,
                    "col": 0,
                    "fill_color": "#1E3A8A",
                    "text_color": "#FFFFFF",
                    "bold": True,
                    "align": "center",
                    "diag_down_color": "#F59E0B",
                    "diag_width_pt": 2.0,
                },
                {
                    "row": 3,
                    "col": 1,
                    "fill_color": "#FEF2F2",
                    "text_color": "#991B1B",
                    "bold": True,
                    "align": "center",
                    "diag_down_color": "#DC2626",
                    "diag_up_color": "#DC2626",
                    "diag_width_pt": 1.6,
                },
                {
                    "row": 2,
                    "col": 3,
                    "fill_color": "#ECFDF5",
                    "text_color": "#065F46",
                    "bold": True,
                    "align": "center",
                    "diag_up_color": "#10B981",
                    "diag_width_pt": 1.6,
                },
            ]
        )
        el_id = f"tbl_diag_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": "table",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "table_rows": [[str(c) for c in r] for r in tbl_rows],
            "table_cell_styles": cell_styles,
            "table_style_id": "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}",
        }
        sl.setdefault("elements", []).append(el)
        self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "table_id": el_id,
            "rows": len(tbl_rows),
            "cols": max((len(r) for r in tbl_rows), default=0),
            "diagonal_styled_cells": len(cell_styles),
        }

    def insert_embedded_slide_audio_media_object(
        self,
        *,
        audio_filename: str = "hms_r45_narration.wav",
        volume_pct: int = 75,
        auto_play: bool = False,
        freq_hz: float = 523.25,
        duration_sec: float = 0.14,
        x_pt: float = 36.0,
        y_pt: float = 312.0,
        w_pt: float = 410.0,
        h_pt: float = 112.0,
    ) -> dict[str, Any]:
        """Insert a PowerPoint 16 embedded on-slide audio media object (<a:audioFile> + <p14:media> + <p:cMediaNode>)."""
        import base64 as _b64
        import io as _io
        import math as _math
        import struct as _struct
        import wave as _wave

        slides = self._deck.setdefault("slides", [])
        if not (0 <= self._cur_idx < len(slides)):
            return {}
        sl = slides[self._cur_idx]
        fname = str(audio_filename or "hms_r45_narration.wav").strip()
        if not fname.lower().endswith(".wav"):
            fname += ".wav"
        vol = max(1, min(100, int(volume_pct or 75)))
        sr = 8000
        n_frames = max(200, int(sr * max(0.05, min(1.5, float(duration_sec or 0.14)))))
        pcm = bytearray()
        for i in range(n_frames):
            env = min(1.0, i / 80.0) * max(0.0, 1.0 - i / float(n_frames))
            s_val = int(16000.0 * env * _math.sin(2.0 * _math.pi * float(freq_hz) * i / sr))
            pcm.extend(_struct.pack("<h", max(-32767, min(32767, s_val))))
        wbuf = _io.BytesIO()
        with _wave.open(wbuf, "wb") as wf:
            wf.setnchannels(1)
            wf.setsampwidth(2)
            wf.setframerate(sr)
            wf.writeframes(bytes(pcm))
        wav_raw = wbuf.getvalue()
        self._deck.setdefault("media", {})[fname] = _b64.b64encode(wav_raw).decode("ascii")

        el_id = f"aud_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": "audio",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "audio_name": fname,
            "audio_volume_pct": vol,
            "audio_auto_play": bool(auto_play),
        }
        sl.setdefault("elements", []).append(el)
        self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "audio_id": el_id,
            "audio_name": fname,
            "volume_pct": vol,
            "auto_play": bool(auto_play),
            "wav_bytes": len(wav_raw),
        }

    def configure_colored_slide_guides_and_custom_split_ofpie_chart(
        self,
        *,
        guides: list[dict[str, Any]] | None = None,
        title: str = "Revenue Mix — Custom Split Breakdown",
        categories: list[str] | None = None,
        values: list[float] | None = None,
        custom_split_pts: list[int] | None = None,
        second_pie_size: int = 75,
        x_pt: float = 472.0,
        y_pt: float = 92.0,
        w_pt: float = 452.0,
        h_pt: float = 355.0,
    ) -> dict[str, Any]:
        """Configure colored slide drawing guides (<p15:sldGuideLst>) and insert a Pie-of-Pie chart with <c:custSplit>."""
        slides = self._deck.setdefault("slides", [])
        if not (0 <= self._cur_idx < len(slides)):
            return {}
        sl = slides[self._cur_idx]
        norm_guides: list[dict[str, Any]] = []
        for g in (
            guides
            or [
                {"orient": "horz", "pos_pt": 270.0, "color": "#699605"},
                {"orient": "vert", "pos_pt": 460.0, "color": "#BD5A18"},
            ]
        ):
            if isinstance(g, dict):
                norm_guides.append({
                    "orient": "horz" if str(g.get("orient") or "").lower().startswith("h") else "vert",
                    "pos_pt": float(g.get("pos_pt") or 270.0),
                    "color": str(g.get("color") or "#699605").strip().upper(),
                })
        self._deck["guides"] = norm_guides

        cats = [str(c) for c in (categories or ["Enterprise", "Cloud SaaS", "Partner", "Services", "OEM"])]
        vals = [float(v) for v in (values or [44.0, 26.0, 14.0, 10.0, 6.0])]
        cpts = sorted({int(i) for i in (custom_split_pts or [2, 4]) if 0 <= int(i) < len(vals)})
        if not cpts and len(vals) >= 2:
            cpts = [len(vals) - 1]
        el_id = f"ofpie_cust_{uuid.uuid4().hex[:6]}"
        el: dict[str, Any] = {
            "id": el_id,
            "kind": "chart",
            "x_pt": float(x_pt),
            "y_pt": float(y_pt),
            "w_pt": float(w_pt),
            "h_pt": float(h_pt),
            "fill_color": "#FFFFFF",
            "stroke_color": "#CBD5E1",
            "stroke_pt": 1.0,
            "chart": {
                "chart_type": "pie_of_pie",
                "title": str(title),
                "categories": cats,
                "show_data_labels": True,
                "legend_pos": "b",
                "of_pie_split_type": "cust",
                "of_pie_custom_split_pts": cpts,
                "of_pie_second_size": max(20, min(150, int(second_pie_size or 75))),
                "series": [
                    {
                        "name": "Revenue Share",
                        "values": vals,
                        "color": "#185ABD",
                    }
                ],
            },
        }
        sl.setdefault("elements", []).append(el)
        self._selected_id = el_id
        self.set_dirty(True)
        self._refresh_all()
        return {
            "chart_id": el_id,
            "guide_count": len(norm_guides),
            "guides": norm_guides,
            "of_pie_split_type": "cust",
            "of_pie_custom_split_pts": cpts,
        }
