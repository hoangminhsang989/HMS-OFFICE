"""PowerPoint's tools for text, effects, pictures, tables and custom shows, each behind one button."""

from __future__ import annotations

from collections.abc import Callable
from typing import Any

from PySide6.QtWidgets import QMessageBox

from hms_office.common.forms import Field, ask_form
from hms_office.common.i18n import tr
from hms_office.common.ribbon import RibbonCommandDef, RibbonGroupDef, RibbonTabDef
from hms_office.common.snapping import nearest_point, side_points
from hms_office.ppoint.canvas import SlideShowWindow
from hms_office.ppoint.connect import follow, is_line, rect_of, set_ends, sites_of, turn_of

T3 = tuple[str, str, str]


def _group(lang: str, title: T3, *commands: tuple[Any, ...]) -> RibbonGroupDef:
    """Commands are (key, (vi, en, ko), icon) and True for a large button."""
    return RibbonGroupDef(
        tr(*title, lang=lang),
        tuple(RibbonCommandDef(f"ppt.{key}", tr(*text, lang=lang), icon, large=bool(large)) for key, text, icon, *large in commands),
    )


def callout_group(lang: str) -> RibbonGroupDef:
    return _group(
        lang,
        ("Đường & Chú thích", "Lines & Callouts", "선 및 설명선"),
        ("shape_line", ("Đường kẻ", "Line", "선"), "shape_line"),
        ("line_arrow", ("Đường mũi tên", "Arrow Line", "화살표 선"), "line_arrow"),
        ("connect_elbow", ("Nối gấp khúc", "Elbow Connector", "꺾인 연결선"), "connect_elbow"),
        ("connect_curve", ("Nối cong", "Curved Connector", "구부러진 연결선"), "connect_curve"),
        ("callout", ("Bong bóng chữ", "Callout", "설명선"), "callout"),
        ("cloud", ("Đám mây", "Cloud Callout", "구름 설명선"), "cloud_callout"),
        ("action_button", ("Nút chuyển trang", "Action Button", "실행 단추"), "action_button"),
        ("summary", ("Trang tổng quan", "Summary Slide", "요약 슬라이드"), "summary_slide"),
    )


def text_tab(lang: str) -> RibbonTabDef:
    return RibbonTabDef(
        "text",
        tr("Chữ", "Text", "텍스트", lang=lang),
        (
            _group(
                lang,
                ("Kiểu chữ", "Font", "글꼴"),
                ("t_caps", ("CHỮ HOA", "All Caps", "모두 대문자"), "all_caps", True),
                ("t_letters", ("Giãn chữ", "Letter Spacing", "자간"), "letter_spacing", True),
                ("t_opacity", ("Độ trong của chữ", "Transparency", "텍스트 투명도"), "opacity", True),
            ),
            _group(
                lang,
                ("Đoạn văn", "Paragraph", "단락"),
                ("t_space", ("Cách đoạn", "Paragraph Spacing", "단락 간격"), "line_spacing", True),
                ("t_numbers", ("Kiểu đánh số", "Number Style", "번호 스타일"), "numbering", True),
                ("t_bullet", ("Dấu đầu dòng", "Bullet Sign", "글머리 기호"), "bullets", True),
            ),
            _group(
                lang,
                ("Khung chữ", "Text Box", "텍스트 상자"),
                ("t_columns", ("Chia cột chữ", "Columns", "단"), "columns", True),
                ("t_direction", ("Hướng chữ", "Text Direction", "텍스트 방향"), "text_direction", True),
                ("t_margins", ("Lề trong khung", "Inner Margins", "안쪽 여백"), "margins", True),
            ),
        ),
    )


def effects_group(lang: str) -> RibbonGroupDef:
    return _group(
        lang,
        ("Hiệu ứng", "Effects", "효과"),
        ("fx_pattern", ("Nền hoa văn", "Pattern Fill", "무늬 채우기"), "pattern_fill"),
        ("fx_outline", ("Kiểu viền", "Outline Style", "윤곽선 스타일"), "outline_style"),
        ("fx_shadow", ("Đổ bóng", "Shadow", "그림자"), "shadow"),
        ("fx_glow", ("Phát sáng", "Glow", "네온"), "glow"),
        ("fx_soft", ("Mờ cạnh", "Soft Edges", "부드러운 가장자리"), "soft_edges"),
        ("fx_reflection", ("Phản chiếu", "Reflection", "반사"), "reflection"),
        ("fx_inner", ("Bóng trong", "Inner Shadow", "안쪽 그림자"), "inner_shadow"),
        ("fx_bevel", ("Cạnh vát", "Bevel", "입체 효과"), "bevel"),
        ("obj_turn", ("Góc xoay", "Rotation", "회전"), "rotate_obj"),
        ("alt_text", ("Văn bản thay thế", "Alt Text", "대체 텍스트"), "alt_text"),
    )


def objects_tab(lang: str) -> RibbonTabDef:
    return RibbonTabDef(
        "objects",
        tr("Ảnh, Bảng", "Objects", "개체", lang=lang),
        (
            _group(
                lang,
                ("Ảnh", "Picture", "그림"),
                ("pic_crop", ("Cắt ảnh", "Crop", "자르기"), "crop", True),
                ("pic_light", ("Sáng / Tương phản", "Brightness", "밝기/대비"), "brightness", True),
                ("pic_gray", ("Ảnh đen trắng", "Grayscale", "회색조"), "grayscale", True),
                ("pic_tone", ("Phủ màu ảnh", "Recolor", "다시 칠하기"), "pic_recolor", True),
                ("pic_clear", ("Độ trong của ảnh", "Transparency", "투명도"), "pic_transparency", True),
                ("pic_key", ("Xóa màu nền ảnh", "Transparent Color", "투명한 색 설정"), "remove_bg_color"),
                ("pic_blur", ("Làm mờ ảnh", "Blur", "흐리게"), "soft_edges"),
                ("pic_reset", ("Trả lại ảnh gốc", "Reset Picture", "그림 원래대로"), "pic_reset"),
            ),
            _group(
                lang,
                ("Hiệu ứng ảnh", "Picture Effects", "그림 효과"),
                ("pic_frame", ("Viền ảnh", "Picture Border", "그림 테두리"), "outline_style"),
                ("fx_shadow", ("Đổ bóng", "Shadow", "그림자"), "shadow"),
                ("fx_glow", ("Phát sáng", "Glow", "네온"), "glow"),
                ("fx_soft", ("Mờ cạnh", "Soft Edges", "부드러운 가장자리"), "soft_edges"),
                ("fx_reflection", ("Phản chiếu", "Reflection", "반사"), "reflection"),
                ("obj_turn", ("Góc xoay", "Rotation", "회전"), "rotate_obj"),
            ),
            _group(
                lang,
                ("Bảng", "Table", "표"),
                ("tbl_style", ("Nhấn hàng / cột", "Style Options", "표 스타일 옵션"), "table_style", True),
            ),
            _group(
                lang,
                ("Biểu đồ", "Chart", "차트"),
                ("chart_axis", ("Thang trục số", "Value Axis", "값 축"), "chart_axis", True),
            ),
        ),
    )


def pattern_command(lang: str) -> RibbonCommandDef:
    return RibbonCommandDef("ppt.bg_pattern", tr("Nền hoa văn", "Pattern BG", "무늬 배경", lang=lang), "pattern_fill", large=True)


def shows_group(lang: str) -> RibbonGroupDef:
    return _group(
        lang,
        ("Trình chiếu tùy chọn", "Custom Shows", "쇼 재구성"),
        ("show_play", ("Chiếu bộ đã chọn", "Play Custom Show", "재구성한 쇼 실행"), "play_current", True),
        ("show_new", ("Tạo / Sửa bộ", "Define Show", "쇼 만들기"), "custom_show"),
        ("show_delete", ("Xóa bộ", "Delete Show", "쇼 삭제"), "delete"),
    )


def patterns(lang: str) -> list[tuple[str, str]]:
    return [
        ("", tr("(không)", "(none)", "(없음)", lang=lang)),
        ("wdDnDiag", tr("Sọc chéo xuống", "Diagonal down", "하향 대각선", lang=lang)),
        ("wdUpDiag", tr("Sọc chéo lên", "Diagonal up", "상향 대각선", lang=lang)),
        ("horz", tr("Sọc ngang", "Horizontal lines", "가로줄", lang=lang)),
        ("vert", tr("Sọc dọc", "Vertical lines", "세로줄", lang=lang)),
        ("smGrid", tr("Kẻ ô", "Grid", "눈금", lang=lang)),
        ("diagCross", tr("Ô chéo", "Diagonal cross", "대각선 교차", lang=lang)),
        ("pct20", tr("Chấm", "Dots", "점", lang=lang)),
    ]


def slide_numbers(text: str, count: int) -> list[int]:
    """"1, 3-5" as places of slides counted from 0, in the order written; the same slide may come twice."""
    found: list[int] = []
    for part in text.replace(";", ",").split(","):
        first, _, last = part.strip().partition("-")
        if first.strip().isdigit() and (not last or last.strip().isdigit()):
            a, b = int(first), int(last or first)
            found += range(a - 1, b) if a <= b else range(a - 1, b - 2, -1)
    return [i for i in found if 0 <= i < count]


class PPointExtras:
    """Mixed into the window of HMS-ESHOW."""

    def _extra_actions(self) -> dict[str, Callable[[], object]]:
        def on(kinds: str, act: Callable[[], object]) -> Callable[[], object]:
            return lambda: self._on_element(kinds, act)

        return {
            "ppt.line_arrow": self._insert_arrow_line,
            "ppt.connect_elbow": lambda: self._insert_connector("connector_elbow"),
            "ppt.connect_curve": lambda: self._insert_connector("connector_curved"),
            "ppt.callout": lambda: self._insert_shape("wedgeRoundRectCallout"),
            "ppt.cloud": lambda: self._insert_shape("cloudCallout"),
            "ppt.action_button": self._action_button_form,
            "ppt.summary": self._summary_form,
            "ppt.t_caps": on("text", self.toggle_element_all_caps),
            "ppt.t_letters": on("text", self._letters_form),
            "ppt.t_opacity": on("text", self._opacity_form),
            "ppt.t_space": on("text", self._spacing_form),
            "ppt.t_numbers": on("text", self._numbers_form),
            "ppt.t_bullet": on("text", self._bullet_form),
            "ppt.t_columns": on("text", self._columns_form),
            "ppt.t_direction": on("text", self._direction_form),
            "ppt.t_margins": on("text", self._margins_form),
            "ppt.fx_pattern": on("shape", self._pattern_form),
            "ppt.fx_outline": on("shape", self._outline_form),
            "ppt.fx_shadow": on("look", lambda: self._set_look(shadow=not self._selected_el.get("shadow"))),
            "ppt.fx_inner": on("shape", lambda: self._set_look(inner_shadow=not self._selected_el.get("inner_shadow"))),
            "ppt.fx_bevel": on("shape", self._bevel_form),
            "ppt.obj_turn": on("look", self._turn_form),
            "ppt.fx_glow": on("look", self._glow_form),
            "ppt.fx_soft": on("look", self._soft_form),
            "ppt.fx_reflection": on("look", lambda: self.set_element_soft_edge_and_reflection(reflection=not self._selected_el.get("reflection"))),
            "ppt.alt_text": on("", self._alt_text_form),
            "ppt.pic_crop": on("image", self._crop_form),
            "ppt.pic_light": on("image", self._light_form),
            "ppt.pic_gray": on("image", lambda: self._picture_look(grayscale=not self._selected_el.get("img_grayscale"))),
            "ppt.pic_tone": on("image", self._recolor_form),
            "ppt.pic_clear": on("image", self._clear_form),
            "ppt.pic_key": on("image", self._key_color_form),
            "ppt.pic_blur": on("image", self._blur_form),
            "ppt.pic_reset": on("image", self._reset_picture),
            "ppt.pic_frame": on("image", self._frame_form),
            "ppt.tbl_style": on("table", self._table_form),
            "ppt.chart_axis": on("chart", self._axis_form),
            "ppt.bg_pattern": self._background_form,
            "ppt.show_new": self._define_show_form,
            "ppt.show_play": self._play_show,
            "ppt.show_delete": self._delete_show,
        }

    # What a button works on

    def _on_element(self, kinds: str, act: Callable[[], object]) -> None:
        if self._read_only:
            return
        kind = str((self._selected_el or {}).get("kind") or "")
        special = ("image", "table", "chart")
        fits = bool(kind) and (not kinds or kind == kinds or (kinds == "look" and kind not in ("table", "chart")) or (kinds == "shape" and kind not in special) or (kinds == "text" and kind not in (*special, "line")))
        if not fits:
            what = {
                "image": ("một ảnh", "a picture", "그림을"),
                "table": ("một bảng", "a table", "표를"),
                "chart": ("một biểu đồ", "a chart", "차트를"),
                "text": ("một khung chữ hoặc hình", "a text box or shape", "텍스트 상자나 도형을"),
            }.get(kinds, ("một đối tượng", "an object", "개체를"))
            self._say(f"Hãy chọn {what[0]} trước.", f"Select {what[1]} first.", f"먼저 {what[2]} 선택하세요.")
            return
        act()

    def _say(self, vi: str, en: str, ko: str) -> None:
        QMessageBox.information(self, "HMS-ESHOW", tr(vi, en, ko, lang=self._lang))

    def _form(self, title: T3, *fields: Field, note: T3 | None = None) -> dict[str, Any] | None:
        if self._read_only:
            return None
        return ask_form(self, tr(*title, lang=self._lang), fields, lang=self._lang, note=tr(*note, lang=self._lang) if note else "")

    def _one_step(self, *acts: Callable[[], object]) -> None:
        """Several changes that Ctrl+Z takes back together."""
        self._push_undo_snapshot()
        before = list(self._undo_stack)
        for act in acts:
            act()
        self._undo_stack[:] = before
        self._on_el_selected(self._selected_el)
        self._on_mutated()

    # Text

    def _letters_form(self) -> None:
        el = self._selected_el
        got = self._form(
            ("Giãn chữ", "Letter Spacing", "자간"),
            Field("pt", tr("Khoảng cách thêm giữa các chữ:", "Extra space between letters:", "글자 사이 추가 간격:", lang=self._lang), float(el.get("char_spacing_pt") or 0.0), -5, 40, " pt"),
        )
        if got:
            self.set_element_char_spacing_pt(got["pt"])

    def _opacity_form(self) -> None:
        now = round(100 - 100 * float(self._selected_el.get("text_opacity") or 1.0))
        got = self._form(("Độ trong của chữ", "Text Transparency", "텍스트 투명도"), Field("pct", tr("Độ trong:", "Transparency:", "투명도:", lang=self._lang), now, 0, 95, " %"))
        if got:
            self._one_step(lambda: self.set_element_text_opacity_and_bullet_font(text_opacity=1.0 - got["pct"] / 100.0))

    def _spacing_form(self) -> None:
        l, el = self._lang, self._selected_el
        got = self._form(
            ("Cách đoạn", "Paragraph Spacing", "단락 간격"),
            Field("before", tr("Trước đoạn:", "Before:", "앞:", lang=l), float(el.get("space_before_pt") or 0.0), 0, 200, " pt"),
            Field("after", tr("Sau đoạn:", "After:", "뒤:", lang=l), float(el.get("space_after_pt") or 0.0), 0, 200, " pt"),
            Field("left", tr("Thụt trái:", "Left indent:", "왼쪽 들여쓰기:", lang=l), float(el.get("para_left_indent_pt") or 0.0), 0, 400, " pt"),
        )
        if got:
            self._one_step(
                lambda: self.set_element_space_before_pt(got["before"]),
                lambda: self.set_element_space_after_pt(got["after"]),
                lambda: self.set_element_indent_and_bullet_options(para_left_indent_pt=got["left"]),
            )

    def _numbers_form(self) -> None:
        l, el = self._lang, self._selected_el
        kinds = [("arabicPeriod", "1. 2. 3."), ("arabicParenR", "1) 2) 3)"), ("romanUcPeriod", "I. II. III."), ("romanLcPeriod", "i. ii. iii."), ("alphaUcPeriod", "A. B. C."), ("alphaLcPeriod", "a. b. c."), ("alphaLcParenR", "a) b) c)")]
        got = self._form(
            ("Kiểu đánh số", "Number Style", "번호 스타일"),
            Field("kind", tr("Kiểu:", "Style:", "스타일:", lang=l), str(el.get("bullet_num_type") or "arabicPeriod"), options=kinds),
            Field("start", tr("Bắt đầu từ:", "Start at:", "시작 번호:", lang=l), int(el.get("bullet_start_at") or 1), 1, 9999),
        )
        if got:
            self._one_step(lambda: self.set_element_numbering_style_and_right_indent(bullet_num_type=got["kind"], bullet_start_at=got["start"]))

    def _bullet_form(self) -> None:
        signs = [(c, c) for c in ("•", "–", "▪", "◆", "►", "✓", "★", "○")]
        got = self._form(("Dấu đầu dòng", "Bullet Sign", "글머리 기호"), Field("sign", tr("Dấu:", "Sign:", "기호:", lang=self._lang), str(self._selected_el.get("bullet_char") or "•"), options=signs))
        if got:

            def put() -> None:
                self._selected_el["list_kind"] = "bullet"
                self.set_element_text_opacity_and_bullet_font(bullet_char=got["sign"])

            self._one_step(put)

    def _columns_form(self) -> None:
        got = self._form(("Chia cột chữ", "Text Columns", "텍스트 단"), Field("cols", tr("Số cột:", "Columns:", "단 수:", lang=self._lang), int(self._selected_el.get("text_columns") or 1), 1, 4))
        if got:
            self.set_element_text_columns(got["cols"])

    def _direction_form(self) -> None:
        l = self._lang
        kinds = [
            ("", tr("Ngang", "Horizontal", "가로", lang=l)),
            ("vert", tr("Xoay 90°", "Rotated 90°", "90° 회전", lang=l)),
            ("vert270", tr("Xoay 270°", "Rotated 270°", "270° 회전", lang=l)),
        ]
        got = self._form(("Hướng chữ", "Text Direction", "텍스트 방향"), Field("dir", tr("Hướng:", "Direction:", "방향:", lang=l), str(self._selected_el.get("text_vertical") or ""), options=kinds))
        if got:
            self.set_text_autofit_and_vertical(vertical=got["dir"])

    def _margins_form(self) -> None:
        l, el = self._lang, self._selected_el
        sides = (("left", ("Trái:", "Left:", "왼쪽:")), ("top", ("Trên:", "Top:", "위쪽:")), ("right", ("Phải:", "Right:", "오른쪽:")), ("bottom", ("Dưới:", "Bottom:", "아래쪽:")))
        got = self._form(("Lề trong khung chữ", "Text Box Margins", "텍스트 상자 여백"), *(Field(k, tr(*t, lang=l), float(el.get(f"margin_{k}_pt") or 0.0), 0, 72, " pt") for k, t in sides))
        if got:
            self.set_text_margins_pt(got["left"], got["top"], got["right"], got["bottom"])

    # Shapes

    def _pattern_fields(self, pattern: str, line: str, ground: str) -> tuple[Field, ...]:
        l = self._lang
        return (
            Field("pattern", tr("Hoa văn:", "Pattern:", "무늬:", lang=l), pattern or "wdDnDiag", options=patterns(l)),
            Field("fg", tr("Màu nét:", "Line color:", "무늬 색:", lang=l), line or "#185ABD", kind="color"),
            Field("bg", tr("Màu nền:", "Background:", "배경색:", lang=l), ground or "#EFF6FF", kind="color"),
        )

    def _pattern_form(self) -> None:
        el = self._selected_el
        got = self._form(("Nền hoa văn", "Pattern Fill", "무늬 채우기"), *self._pattern_fields(*(str(el.get(k) or "") for k in ("fill_pattern", "fill_pattern_fg", "fill_pattern_bg"))))
        if got:
            self._one_step(lambda: self.set_element_pattern_fill(got["pattern"], fg_color=got["fg"], bg_color=got["bg"]))

    def _background_form(self) -> None:
        sl = self._cur_slide()
        got = self._form(("Nền hoa văn của trang", "Slide Pattern", "슬라이드 무늬"), *self._pattern_fields(*(str(sl.get(k) or "") for k in ("bg_pattern", "bg_pattern_fg", "bg_pattern_bg"))))
        if got:
            self._one_step(lambda: self.set_slide_pattern_background(got["pattern"], got["fg"], got["bg"]))

    def _outline_form(self) -> None:
        l, el = self._lang, self._selected_el
        kinds = [
            ("sng", tr("Nét đơn", "Single", "단선", lang=l)),
            ("dbl", tr("Nét đôi", "Double", "이중선", lang=l)),
            ("thickThin", tr("Dày - mảnh", "Thick - thin", "굵고 얇게", lang=l)),
            ("thinThick", tr("Mảnh - dày", "Thin - thick", "얇고 굵게", lang=l)),
            ("tri", tr("Ba nét", "Triple", "삼중선", lang=l)),
        ]
        got = self._form(
            ("Kiểu viền", "Outline Style", "윤곽선 스타일"),
            Field("kind", tr("Kiểu:", "Kind:", "종류:", lang=l), str(el.get("stroke_compound") or "sng"), options=kinds),
            Field("pt", tr("Độ dày:", "Width:", "너비:", lang=l), float(el.get("stroke_pt") or 1.5), 0.8, 36, " pt"),
            Field("color", tr("Màu:", "Color:", "색:", lang=l), str(el.get("stroke_color") or "#24292F"), kind="color"),
        )
        if got:
            self._one_step(lambda: self.set_element_compound_stroke(got["kind"], stroke_pt=got["pt"], stroke_color=got["color"]))

    def _glow_form(self) -> None:
        l, el = self._lang, self._selected_el
        got = self._form(
            ("Phát sáng", "Glow", "네온"),
            Field("pt", tr("Độ rộng (0 = tắt):", "Size (0 = off):", "크기 (0 = 끔):", lang=l), float(el.get("glow_radius_pt") or 10.0), 0, 64, " pt"),
            Field("color", tr("Màu:", "Color:", "색:", lang=l), str(el.get("glow_color") or "#F59E0B"), kind="color"),
        )
        if got:
            self.set_element_glow(got["color"], got["pt"])

    def _soft_form(self) -> None:
        got = self._form(
            ("Mờ cạnh", "Soft Edges", "부드러운 가장자리"),
            Field("pt", tr("Độ rộng (0 = tắt):", "Size (0 = off):", "크기 (0 = 끔):", lang=self._lang), float(self._selected_el.get("soft_edge_pt") or 0.0), 0, 64, " pt"),
        )
        if got:
            self.set_element_soft_edge_and_reflection(soft_edge_pt=got["pt"])

    def _alt_text_form(self) -> None:
        got = self._form(
            ("Văn bản thay thế", "Alt Text", "대체 텍스트"),
            Field("text", tr("Mô tả:", "Description:", "설명:", lang=self._lang), str(self._selected_el.get("alt_text") or ""), kind="lines"),
            note=("Phần mềm đọc màn hình đọc mô tả này cho người khiếm thị.", "Screen readers read this description aloud.", "화면 읽기 프로그램이 이 설명을 읽어 줍니다."),
        )
        if got:
            self.set_element_alt_text(got["text"])

    def _insert_shape(self, kind: str) -> None:
        if not self._read_only:
            self._on_command(f"ppt.shape_{kind}")
            self._on_el_selected(self._selected_el)

    def _insert_arrow_line(self) -> None:
        if self._read_only:
            return
        self._on_command("ppt.shape_line")
        if self._selected_el is not None:
            self._selected_el["end_arrow"] = True
            self._on_el_selected(self._selected_el)
            self._on_mutated()

    def _insert_connector(self, kind: str) -> None:
        """A line whose ends hold on to shapes: put on them with the mouse, or here to the selected one."""
        if self._read_only:
            return
        start = self._selected_el
        self._on_command(f"ppt.shape_{kind}")
        el = self._selected_el
        if el is None or el.get("kind") != kind:
            return
        el.update(text="", fill_color="", stroke_color="#0F6CBD", stroke_pt=2.0, end_arrow=True)
        a, b = (380.0, 210.0), (560.0, 330.0)
        if start is not None and not is_line(start):
            a = sites_of(start)[-1] if len(sites_of(start)) == 4 else side_points(rect_of(start), turn_of(start))[3]
            taken = nearest_point(a, [(start, sites_of(start))], 1.0)
            if taken:
                el["start_conn_id"], el["start_conn_idx"] = str(start.get("id") or ""), taken[1]
            b = (min(float(self._deck.get("slide_width_pt", 960.0)) - 10.0, a[0] + 150.0), a[1] + 80.0)
        set_ends(el, a, b)
        self._on_el_selected(el)
        self._on_mutated()

    def _action_button_form(self) -> None:
        l = self._lang
        kinds = [
            ("nextslide", tr("Trang sau", "Next slide", "다음 슬라이드", lang=l)),
            ("previousslide", tr("Trang trước", "Previous slide", "이전 슬라이드", lang=l)),
            ("firstslide", tr("Trang đầu", "First slide", "첫 슬라이드", lang=l)),
            ("lastslide", tr("Trang cuối", "Last slide", "마지막 슬라이드", lang=l)),
        ]
        got = self._form(("Nút chuyển trang", "Action Button", "실행 단추"), Field("go", tr("Khi bấm thì tới:", "Goes to:", "이동 위치:", lang=l), "nextslide", options=kinds))
        if not got:
            return
        icon = {"nextslide": "ForwardNext", "previousslide": "BackPrevious", "firstslide": "Beginning", "lastslide": "End"}[got["go"]]
        self._on_command(f"ppt.shape_actionButton{icon}")
        if self._selected_el is not None:
            self._selected_el.update(w_pt=64.0, h_pt=44.0, text="", fill_color="#475569", stroke_color="#334155", text_color="#FFFFFF", click_action=got["go"])
            self._on_el_selected(self._selected_el)
            self._on_mutated()

    def _summary_form(self) -> None:
        l = self._lang
        got = self._form(
            ("Trang tổng quan", "Summary Slide", "요약 슬라이드"),
            Field("title", tr("Tiêu đề:", "Title:", "제목:", lang=l), tr("Tổng quan nội dung", "Overview", "내용 요약", lang=l)),
            note=("Thêm một trang đầu có ô bấm tới 6 trang đầu tiên.", "Adds a first slide with buttons to the first 6 slides.", "처음 6개 슬라이드로 가는 단추가 있는 첫 슬라이드를 추가합니다."),
        )
        if got:
            self.create_summary_zoom_slide(got["title"] or " ")

    # Pictures, tables, charts

    def _crop_form(self) -> None:
        l, el = self._lang, self._selected_el
        sides = (("left", ("Trái:", "Left:", "왼쪽:")), ("top", ("Trên:", "Top:", "위쪽:")), ("right", ("Phải:", "Right:", "오른쪽:")), ("bottom", ("Dưới:", "Bottom:", "아래쪽:")))
        now = {k: float(el.get(f"crop_{k}") or 0.0) for k, _t in sides}
        got = self._form(("Cắt ảnh", "Crop Picture", "그림 자르기"), *(Field(k, tr(*t, lang=l), round(now[k] * 100, 1), 0, 95, " %") for k, t in sides))
        if not got:
            return
        new = {k: got[k] / 100.0 for k in now}

        def put() -> None:
            # What is left of the picture keeps its size and place on the slide.
            w = float(el["w_pt"]) / max(0.02, 1 - now["left"] - now["right"])
            h = float(el["h_pt"]) / max(0.02, 1 - now["top"] - now["bottom"])
            el["x_pt"] = float(el["x_pt"]) + w * (new["left"] - now["left"])
            el["y_pt"] = float(el["y_pt"]) + h * (new["top"] - now["top"])
            el["w_pt"], el["h_pt"] = w * (1 - new["left"] - new["right"]), h * (1 - new["top"] - new["bottom"])
            self.set_image_crop_and_lock(**{f"crop_{k}": v for k, v in new.items()}, lock_aspect_ratio=bool(el.get("lock_aspect_ratio", True)))

        self._one_step(put)

    def _picture_look(self, **change: Any) -> None:
        el = self._selected_el
        look = {
            "grayscale": bool(el.get("img_grayscale")),
            "bilevel_thresh": int(el.get("img_bilevel_thresh") or 0),
            "brightness_pct": int(el.get("img_brightness_pct") or 0),
            "contrast_pct": int(el.get("img_contrast_pct") or 0),
        }
        self._one_step(lambda: self.set_image_color_adjustments(**{**look, **change}))

    def _light_form(self) -> None:
        l, el = self._lang, self._selected_el
        got = self._form(
            ("Sáng và tương phản", "Brightness and Contrast", "밝기 및 대비"),
            Field("brightness_pct", tr("Độ sáng:", "Brightness:", "밝기:", lang=l), int(el.get("img_brightness_pct") or 0), -100, 100, " %"),
            Field("contrast_pct", tr("Tương phản:", "Contrast:", "대비:", lang=l), int(el.get("img_contrast_pct") or 0), -100, 100, " %"),
        )
        if got:
            self._picture_look(**got)

    def _set_look(self, **values: Any) -> None:
        self._one_step(lambda: self._selected_el.update(values))

    def _turn_form(self) -> None:
        got = self._form(
            ("Góc xoay", "Rotation", "회전"),
            Field("deg", tr("Góc theo chiều kim đồng hồ:", "Clockwise angle:", "시계 방향 각도:", lang=self._lang), float(self._selected_el.get("rotation_deg") or 0.0), -360, 360, "°"),
        )
        if got:
            el = self._selected_el

            def put() -> None:
                before = (rect_of(el), turn_of(el))
                el["rotation_deg"] = got["deg"] % 360.0
                follow(self._cur_slide().get("elements") or [], el, before)

            self._one_step(put)

    def _bevel_form(self) -> None:
        l, el = self._lang, self._selected_el
        kinds = [
            ("", tr("Không", "None", "없음", lang=l)),
            ("circle", tr("Tròn", "Round", "둥글게", lang=l)),
            ("relaxedInset", tr("Thoải", "Relaxed inset", "완만하게", lang=l)),
            ("softRound", tr("Tròn mềm", "Soft round", "부드럽게 둥글게", lang=l)),
            ("slope", tr("Dốc", "Slope", "경사", lang=l)),
            ("angle", tr("Góc", "Angle", "각지게", lang=l)),
            ("convex", tr("Lồi", "Convex", "볼록하게", lang=l)),
            ("cross", tr("Chéo", "Cross", "교차", lang=l)),
        ]
        got = self._form(
            ("Cạnh vát", "Bevel", "입체 효과"),
            Field("kind", tr("Kiểu:", "Kind:", "종류:", lang=l), str(el.get("bevel_preset") or "circle"), options=kinds),
            Field("pt", tr("Độ rộng:", "Width:", "너비:", lang=l), float(el.get("bevel_width_pt") or 6.0), 0.5, 48, " pt"),
        )
        if got:
            self.set_shape_3d_bevel(got["kind"], got["pt"], got["pt"] / 2.0)

    def _recolor_form(self) -> None:
        l, el = self._lang, self._selected_el
        pairs = {
            "none": ("", "", ("Màu gốc", "Original colors", "원래 색")),
            "sepia": ("#3B2314", "#FBF0D9", ("Nâu cổ điển", "Sepia", "세피아")),
            "blue": ("#0B2545", "#DCEBFA", ("Xanh dương", "Blue", "파랑")),
            "green": ("#12331F", "#E0F5E6", ("Xanh lá", "Green", "녹색")),
            "orange": ("#4A1F05", "#FDE9D9", ("Cam", "Orange", "주황")),
            "purple": ("#2A1145", "#EFE3FA", ("Tím", "Purple", "보라")),
            "gray": ("#1F2937", "#F3F4F6", ("Xám", "Gray", "회색")),
        }
        now = str(el.get("img_duotone_dark") or "").upper()
        chosen = next((k for k, v in pairs.items() if v[0] == now), "none")
        got = self._form(
            ("Phủ màu ảnh", "Recolor", "다시 칠하기"),
            Field("tone", tr("Màu:", "Color:", "색:", lang=l), chosen, options=[(k, tr(*v[2], lang=l)) for k, v in pairs.items()]),
            Field("bw", tr("Đen trắng hai màu, ngưỡng (0 = tắt):", "Black and white at (0 = off):", "흑백 임계값 (0 = 끔):", lang=l), int(el.get("img_bilevel_thresh") or 0), 0, 100, " %"),
        )
        if got:
            dark, light, _name = pairs[got["tone"]]
            self._set_look(img_duotone_dark=dark, img_duotone_light=light, img_bilevel_thresh=int(got["bw"]))

    def _clear_form(self) -> None:
        shown = float(self._selected_el.get("img_alpha_pct") or 0.0) or 100.0
        got = self._form(
            ("Độ trong của ảnh", "Picture Transparency", "그림 투명도"),
            Field("pct", tr("Trong suốt:", "Transparency:", "투명도:", lang=self._lang), round(100.0 - shown), 0, 99, " %"),
        )
        if got:
            self._set_look(img_alpha_pct=0.0 if got["pct"] < 0.5 else 100.0 - got["pct"])

    def _key_color_form(self) -> None:
        l, el = self._lang, self._selected_el
        got = self._form(
            ("Xóa màu nền ảnh", "Set Transparent Color", "투명한 색 설정"),
            Field("on", tr("Làm trong suốt một màu", "Make one color transparent", "한 가지 색을 투명하게", lang=l), True),
            Field("color", tr("Màu:", "Color:", "색:", lang=l), str(el.get("img_transparent_color") or "#FFFFFF"), kind="color"),
        )
        if got:
            self._set_look(img_transparent_color=str(got["color"]).upper() if got["on"] else "")

    def _blur_form(self) -> None:
        got = self._form(
            ("Làm mờ ảnh", "Blur", "흐리게"),
            Field("pt", tr("Độ mờ (0 = tắt):", "Radius (0 = off):", "반경 (0 = 끔):", lang=self._lang), float(self._selected_el.get("img_blur_pt") or 0.0), 0, 100, " pt"),
        )
        if got:
            self._set_look(img_blur_pt=got["pt"])

    def _frame_form(self) -> None:
        l, el = self._lang, self._selected_el
        dashes = [("", tr("Liền", "Solid", "실선", lang=l)), ("dash", tr("Gạch", "Dashes", "파선", lang=l)), ("dot", tr("Chấm", "Dots", "점선", lang=l))]
        got = self._form(
            ("Viền ảnh", "Picture Border", "그림 테두리"),
            Field("on", tr("Có viền", "Border", "테두리", lang=l), True),
            Field("pt", tr("Độ dày:", "Width:", "너비:", lang=l), float(el.get("stroke_pt") or 1.5) if el.get("stroke_color") else 1.5, 0.5, 36, " pt"),
            Field("color", tr("Màu:", "Color:", "색:", lang=l), str(el.get("stroke_color") or "#24292F"), kind="color"),
            Field("dash", tr("Nét:", "Dash:", "대시:", lang=l), str(el.get("stroke_dash") or ""), options=dashes),
        )
        if got:
            self._set_look(stroke_color=got["color"] if got["on"] else "", stroke_pt=got["pt"], stroke_dash=got["dash"])

    def _reset_picture(self) -> None:
        """Takes off effects and colours; the size, the place and the cut stay as they are."""
        self._set_look(
            img_grayscale=False, img_bilevel_thresh=0, img_brightness_pct=0, img_contrast_pct=0, img_blur_pt=0.0, img_alpha_pct=0.0,
            img_transparent_color="", img_clr_repl_from="", img_clr_repl_to="", img_duotone_dark="", img_duotone_light="",
            shadow=False, preset_shadow="", glow_color="", glow_radius_pt=0.0, soft_edge_pt=0.0, reflection=False, inner_shadow=False,
            stroke_color="", stroke_dash="",
        )

    def _table_form(self) -> None:
        l, el = self._lang, self._selected_el
        names = {
            "table_last_row": ("Nhấn hàng cuối (tổng)", "Total row", "요약 행"),
            "table_first_col": ("Nhấn cột đầu", "First column", "첫째 열"),
            "table_last_col": ("Nhấn cột cuối", "Last column", "마지막 열"),
            "table_band_col": ("Cột xen màu", "Banded columns", "줄무늬 열"),
        }
        got = self._form(("Nhấn hàng / cột của bảng", "Table Style Options", "표 스타일 옵션"), *(Field(k, tr(*t, lang=l), bool(el.get(k))) for k, t in names.items()))
        if got:
            self._one_step(lambda: self.set_table_banding_options(**got))

    def _axis_form(self) -> None:
        l = self._lang
        chart = self._selected_el.get("chart") or {}
        fixed = chart.get("val_min") is not None or chart.get("val_max") is not None
        got = self._form(
            ("Thang trục số", "Value Axis", "값 축"),
            Field("fixed", tr("Tự đặt giới hạn (bỏ chọn = tự động)", "Own limits (off = automatic)", "직접 지정 (해제 = 자동)", lang=l), fixed),
            Field("low", tr("Nhỏ nhất:", "Minimum:", "최소:", lang=l), float(chart.get("val_min") or 0.0), -1e12, 1e12),
            Field("high", tr("Lớn nhất:", "Maximum:", "최대:", lang=l), float(chart.get("val_max") or 100.0), -1e12, 1e12),
        )
        if not got:
            return
        if got["fixed"] and got["high"] <= got["low"]:
            self._say("Số lớn nhất phải lớn hơn số nhỏ nhất.", "The maximum must be above the minimum.", "최대값은 최소값보다 커야 합니다.")
            return

        def put() -> None:
            if got["fixed"]:
                self.set_chart_axis_scale(val_min=got["low"], val_max=got["high"])
            else:
                for key in ("val_min", "val_max", "val_major_unit"):
                    self._selected_el.get("chart", {}).pop(key, None)

        self._one_step(put)

    # Custom shows

    def _define_show_form(self) -> None:
        l = self._lang
        count = len(self._deck.get("slides") or [])
        got = self._form(
            ("Bộ trình chiếu tùy chọn", "Custom Show", "쇼 재구성"),
            Field("name", tr("Tên bộ:", "Name:", "이름:", lang=l)),
            Field("slides", tr("Các trang:", "Slides:", "슬라이드:", lang=l), f"1-{count}"),
            note=("Ví dụ: 1, 3-5, 2. Các trang chiếu theo đúng thứ tự này. Đặt trùng tên cũ thì bộ cũ được thay.", "For example 1, 3-5, 2; they play in this order. The same name replaces the old show.", "예: 1, 3-5, 2. 이 순서로 재생됩니다. 같은 이름이면 기존 쇼를 바꿉니다."),
        )
        if not got:
            return
        chosen = slide_numbers(got["slides"], count)
        if not got["name"] or not chosen:
            self._say("Cần có tên và ít nhất một trang.", "A name and at least one slide are needed.", "이름과 슬라이드가 하나 이상 필요합니다.")
            return
        self.define_custom_show(got["name"], chosen)

    def _choose_show(self, title: T3) -> dict[str, Any] | None:
        shows = self.list_custom_shows()
        if not shows:
            self._say("Chưa có bộ trình chiếu nào. Bấm “Tạo / Sửa bộ” trước.", "There are no custom shows yet. Press “Define Show” first.", "재구성한 쇼가 없습니다. 먼저 “쇼 만들기”를 누르세요.")
            return None
        if len(shows) == 1 and title[1].startswith("Play"):
            return shows[0]
        l = self._lang
        got = ask_form(self, tr(*title, lang=l), [Field("name", tr("Bộ:", "Show:", "쇼:", lang=l), shows[0]["name"], options=[(s["name"], s["name"]) for s in shows])], lang=l, ok="OK")
        return next((s for s in shows if got and s["name"] == got["name"]), None)

    def _play_show(self) -> None:
        if show := self._choose_show(("Chiếu bộ đã chọn", "Play Custom Show", "재구성한 쇼 실행")):
            self._show_win = SlideShowWindow(self._deck, 0, self, order=show["slide_indices"])
            self._show_win.showFullScreen()

    def _delete_show(self) -> None:
        if not self._read_only and (show := self._choose_show(("Xóa bộ trình chiếu", "Delete Custom Show", "쇼 삭제"))):
            self.delete_custom_show(show["name"])
