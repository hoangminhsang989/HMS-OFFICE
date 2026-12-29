"""Word's dialogs for paragraphs, tabs, borders, pages and columns, and the tools for tables."""

from __future__ import annotations

from collections.abc import Callable, Iterator
import re
from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont, QTextBlock, QTextBlockFormat, QTextCharFormat, QTextCursor, QTextDocumentFragment, QTextTable
from PySide6.QtWidgets import QMessageBox

from hms_office.common.forms import Field, ask_form
from hms_office.common.i18n import tr
from hms_office.common.ribbon import RibbonCommandDef, RibbonGroupDef, RibbonTabDef
from hms_office.werd.doc_bridge import INDENT_TWIPS

T3 = tuple[str, str, str]
CM = 1440 / 2.54  # twips
_PROP = 0x100000
PAPERS = {"A4": (11906, 16838), "A3": (16838, 23811), "A5": (8391, 11906), "B5": (10318, 14570), "Letter": (12240, 15840), "Legal": (12240, 20160)}


def _group(lang: str, title: T3, *commands: tuple[str, T3, str, bool]) -> RibbonGroupDef:
    return RibbonGroupDef(
        tr(*title, lang=lang),
        tuple(RibbonCommandDef(f"werd.{key}", tr(*label, lang=lang), icon, large=large) for key, label, icon, large in commands),
    )


def form_group(lang: str) -> RibbonGroupDef:
    return _group(
        lang,
        ("Biểu mẫu", "Forms", "양식"),
        ("checkbox", ("Ô đánh dấu", "Check Box", "확인란"), "todo", False),
        ("doc_field", ("Trường tài liệu", "Field", "필드"), "merge_field", False),
    )


def page_group(lang: str) -> RibbonGroupDef:
    return _group(
        lang,
        ("Hộp thoại", "Dialogs", "대화 상자"),
        ("page_setup", ("Thiết lập trang…", "Page Setup…", "페이지 설정…"), "page_vcenter", True),
        ("columns_more", ("Cột…", "Columns…", "단…"), "columns", False),
        ("tabs", ("Điểm dừng tab…", "Tabs…", "탭…"), "tab_stops", False),
        ("para_border", ("Viền đoạn…", "Borders…", "테두리…"), "border_style", False),
        ("paragraph", ("Đoạn văn…", "Paragraph…", "단락…"), "pilcrow", True),
        ("font_more", ("Chữ nâng cao…", "Font…", "글꼴…"), "char_scale", True),
    )


def table_tab(lang: str) -> RibbonTabDef:
    return RibbonTabDef(
        "table",
        tr("Bảng", "Table", "표", lang=lang),
        (
            _group(
                lang,
                ("Hàng & Cột", "Rows & Columns", "행 및 열"),
                ("t_row_above", ("Thêm hàng trên", "Insert Above", "위에 삽입"), "add_row", False),
                ("t_row_below", ("Thêm hàng dưới", "Insert Below", "아래에 삽입"), "add_row", False),
                ("t_col_left", ("Thêm cột trái", "Insert Left", "왼쪽에 삽입"), "columns", False),
                ("t_col_right", ("Thêm cột phải", "Insert Right", "오른쪽에 삽입"), "columns", False),
                ("t_del_row", ("Xóa hàng", "Delete Row", "행 삭제"), "delete", False),
                ("t_del_col", ("Xóa cột", "Delete Column", "열 삭제"), "delete", False),
            ),
            _group(
                lang,
                ("Gộp ô", "Merge", "병합"),
                ("t_merge", ("Gộp ô đã chọn", "Merge Cells", "셀 병합"), "compress", True),
                ("t_split", ("Tách ô đã gộp", "Split Cell", "셀 분할"), "design_layout", True),
            ),
            _group(
                lang,
                ("Kích thước", "Size", "크기"),
                ("t_rows", ("Hàng & Lề ô…", "Row Height…", "행 높이…"), "row_height", True),
                ("t_cols", ("Độ rộng cột…", "Column Width…", "열 너비…"), "cell_margins", True),
            ),
            _group(
                lang,
                ("Căn chữ trong ô", "Alignment", "맞춤"),
                ("t_top", ("Sát trên", "Top", "위쪽"), "obj_top", False),
                ("t_middle", ("Giữa ô", "Middle", "가운데"), "obj_vcenter", False),
                ("t_bottom", ("Sát dưới", "Bottom", "아래쪽"), "obj_bottom", False),
            ),
            _group(
                lang,
                ("Dữ liệu", "Data", "데이터"),
                ("t_sort", ("Sắp xếp…", "Sort…", "정렬…"), "sort_az", True),
                ("t_formula", ("Tính tổng…", "Formula…", "수식…"), "totals_sigma", True),
                ("t_header", ("Lặp dòng tiêu đề", "Repeat Header", "머리글 행 반복"), "header_footer", False),
                ("t_bands", ("Kẻ sọc xen kẽ", "Banded Rows", "줄무늬 행"), "table_style", False),
                ("t_delete", ("Xóa cả bảng", "Delete Table", "표 삭제"), "delete_page", False),
            ),
        ),
    )


class WerdExtras:
    """Mixed into the window of HMS-EDOC."""

    def _extra_actions(self) -> dict[str, Callable[[], object]]:
        def table(act: Callable[[QTextTable], object]) -> Callable[[], object]:
            return lambda: self._on_table(act)

        def edit(op: str) -> Callable[[], object]:
            return table(lambda _t: self._table_edit_action(op))

        return {
            "werd.checkbox": self._checkbox_form,
            "werd.doc_field": self._field_form,
            "werd.page_setup": self._page_setup_form,
            "werd.columns_more": self._columns_form,
            "werd.tabs": self._tabs_form,
            "werd.para_border": self._border_form,
            "werd.paragraph": self._paragraph_form,
            "werd.font_more": self._font_form,
            "werd.t_row_above": table(lambda t: self._insert_in_table(t, "row")),
            "werd.t_row_below": edit("insert_row_below"),
            "werd.t_col_left": table(lambda t: self._insert_in_table(t, "column")),
            "werd.t_col_right": edit("insert_col_right"),
            "werd.t_del_row": edit("delete_row"),
            "werd.t_del_col": edit("delete_col"),
            "werd.t_merge": table(self._merge_chosen),
            "werd.t_split": table(self._split_cell),
            "werd.t_rows": table(self._rows_form),
            "werd.t_cols": table(self._widths_form),
            "werd.t_top": edit("valign_top"),
            "werd.t_middle": edit("valign_center"),
            "werd.t_bottom": edit("valign_bottom"),
            "werd.t_sort": table(self._sort_form),
            "werd.t_formula": table(self._formula_form),
            "werd.t_header": edit("toggle_header_row"),
            "werd.t_bands": table(lambda t: self.set_table_banding(not t.format().property(_PROP + 19))),
            "werd.t_delete": table(self._delete_table),
        }

    def _locked(self) -> bool:
        return bool(self._read_only or self._read_only_protection)

    def _say(self, vi: str, en: str, ko: str) -> None:
        QMessageBox.information(self, "HMS-EDOC", tr(vi, en, ko, lang=self._lang))

    def _form(self, title: T3, *fields: Field, note: T3 | None = None) -> dict[str, Any] | None:
        if self._locked():
            return None
        return ask_form(self, tr(*title, lang=self._lang), fields, lang=self._lang, note=tr(*note, lang=self._lang) if note else "")

    # Paragraphs

    def _chosen_blocks(self) -> Iterator[QTextBlock]:
        cur = self.editor.textCursor()
        block, end = self.editor.document().findBlock(cur.selectionStart()), cur.selectionEnd()
        while block.isValid() and (block.position() < end or block.contains(cur.selectionStart())):
            yield block
            block = block.next()

    def _change_paragraphs(self, change: Callable[[QTextBlockFormat, QTextBlock], None]) -> None:
        """Change each chosen paragraph and leave the rest of its format alone. Ctrl+Z takes all back at once."""
        cur = QTextCursor(self.editor.document())
        blocks = list(self._chosen_blocks())
        cur.beginEditBlock()
        for block in blocks:
            form = QTextBlockFormat(block.blockFormat())
            change(form, block)
            cur.setPosition(block.position())
            cur.setBlockFormat(form)
        cur.endEditBlock()
        self._on_doc_modified()

    def _paragraph_form(self) -> None:
        l = self._lang
        block = self.editor.textCursor().block()
        form = block.blockFormat()
        hanging = int(form.property(_PROP + 6) or 0)
        first = max(0.0, form.textIndent()) * 20
        exact, least = int(form.property(_PROP + 30) or 0), int(form.property(_PROP + 33) or 0)
        many = form.lineHeight() / 100 if form.lineHeightType() == 1 and form.lineHeight() > 0 else 1.0
        rule = "exact" if exact else "least" if least else "many"
        aligns = {"left": Qt.AlignmentFlag.AlignLeft, "center": Qt.AlignmentFlag.AlignHCenter, "right": Qt.AlignmentFlag.AlignRight, "justify": Qt.AlignmentFlag.AlignJustify}
        align = next((name for name, flag in aligns.items() if form.alignment() & flag), "left")
        left = max(int(form.property(INDENT_TWIPS) or 0) or form.indent() * 720, hanging)
        in_list = block.textList() is not None
        got = self._form(
            ("Đoạn văn", "Paragraph", "단락"),
            Field("align", tr("Căn lề:", "Alignment:", "맞춤:", lang=l), align, options=(("left", tr("Trái", "Left", "왼쪽", lang=l)), ("center", tr("Giữa", "Centered", "가운데", lang=l)), ("right", tr("Phải", "Right", "오른쪽", lang=l)), ("justify", tr("Đều hai bên", "Justified", "양쪽", lang=l)))),
            Field("left", tr("Thụt lề trái:", "Left indent:", "왼쪽 들여쓰기:", lang=l), round(left / CM, 2), 0, 40, " cm"),
            Field("right", tr("Thụt lề phải:", "Right indent:", "오른쪽 들여쓰기:", lang=l), round(form.rightMargin() * 20 / CM, 2), 0, 40, " cm"),
            Field("special", tr("Đặc biệt:", "Special:", "첫 줄:", lang=l), "hang" if hanging else "first" if first else "", options=(("", tr("(không)", "(none)", "(없음)", lang=l)), ("first", tr("Thụt dòng đầu", "First line", "첫 줄", lang=l)), ("hang", tr("Treo (các dòng sau thụt vào)", "Hanging", "내어쓰기", lang=l)))),
            Field("by", tr("Thụt bao nhiêu:", "By:", "값:", lang=l), round((hanging or first or 720) / CM, 2), 0, 20, " cm"),
            Field("before", tr("Cách đoạn trước:", "Space before:", "단락 앞:", lang=l), float(form.topMargin()), 0, 500, " pt"),
            Field("after", tr("Cách đoạn sau:", "Space after:", "단락 뒤:", lang=l), float(form.bottomMargin()), 0, 500, " pt"),
            Field("rule", tr("Giãn dòng:", "Line spacing:", "줄 간격:", lang=l), rule, options=(("many", tr("Số lần dòng đơn", "Multiple", "배수", lang=l)), ("least", tr("Ít nhất (pt)", "At least (pt)", "최소 (pt)", lang=l)), ("exact", tr("Đúng bằng (pt)", "Exactly (pt)", "고정 (pt)", lang=l)))),
            Field("lines", tr("Giá trị giãn dòng:", "At:", "값:", lang=l), round((exact or least) / 20 or many, 2), 0.5, 400),
        )
        if not got:
            return
        if got["rule"] == "many" and got["lines"] > 10:  # points left over from the other two ways
            got["lines"] = 1.0

        def change(form: QTextBlockFormat, block: QTextBlock) -> None:
            form.setAlignment(aligns[got["align"]])
            form.setRightMargin(got["right"] * CM / 20)
            form.setTopMargin(got["before"])
            form.setBottomMargin(got["after"])
            if not (block.textList() is not None and in_list and abs(got["left"] * CM - left) < 9):
                by = round(got["by"] * CM)
                hang = by if got["special"] == "hang" else 0
                twips = max(round(got["left"] * CM), hang)
                form.setProperty(_PROP + 6, hang)
                form.setLeftMargin(0)
                form.setIndent(max(1, round(twips / 720)) if twips else 0)
                form.setProperty(INDENT_TWIPS, twips)
                form.setTextIndent(-hang / 20 if hang else by / 20 if got["special"] == "first" else 0)
            points = round(got["lines"] * 20) if got["rule"] != "many" else 0
            form.setProperty(_PROP + 30, points if got["rule"] == "exact" else 0)
            form.setProperty(_PROP + 33, points if got["rule"] == "least" else 0)
            if points:
                form.setLineHeight(points / 15, 2 if got["rule"] == "exact" else 3)
            else:
                form.setLineHeight(got["lines"] * 100, 1)

        self._change_paragraphs(change)

    def _tabs_form(self) -> None:
        l = self._lang
        now = self._tab_stops(self.editor.textCursor().block())
        names = {"left": tr("trái", "left", "왼쪽", lang=l), "center": tr("giữa", "center", "가운데", lang=l), "right": tr("phải", "right", "오른쪽", lang=l), "decimal": tr("dấu thập phân", "decimal", "소수점", lang=l)}
        shown = "; ".join(f"{t['pos_twips'] / CM:.1f} cm ({names.get(t['align'], t['align'])})" for t in now)
        got = self._form(
            ("Điểm dừng tab", "Tabs", "탭"),
            Field("at", tr("Vị trí:", "Position:", "위치:", lang=l), 15.0, 0.1, 55, " cm"),
            Field("align", tr("Chữ nằm về phía:", "Alignment:", "맞춤:", lang=l), "right", options=[(k, v.capitalize()) for k, v in names.items()]),
            Field("leader", tr("Dấu dẫn:", "Leader:", "채움선:", lang=l), "dot", options=(("", tr("(không)", "(none)", "(없음)", lang=l)), ("dot", "......"), ("hyphen", "------"), ("underscore", "______"))),
            Field("clear", tr("Bỏ các điểm dừng cũ của đoạn", "Clear the old stops", "기존 탭 지우기", lang=l), False),
            note=(
                f"Đang có: {shown or 'chưa có điểm nào'}. Gõ phím Tab để nhảy tới điểm dừng.",
                f"Now: {shown or 'none'}. Press Tab to go to a stop.",
                f"현재: {shown or '없음'}. Tab 키로 이동합니다.",
            ),
        )
        if not got:
            return
        new = {"pos_twips": round(got["at"] * CM), "align": got["align"], "leader": got["leader"]}
        cur = self.editor.textCursor()
        blocks = list(self._chosen_blocks())
        for block in blocks:
            old = [] if got["clear"] else [t for t in self._tab_stops(block) if abs(t["pos_twips"] - new["pos_twips"]) > 30]
            self.editor.setTextCursor(QTextCursor(block))
            self.set_paragraph_multi_tab_stops([*old, new])
        self.editor.setTextCursor(cur)

    @staticmethod
    def _tab_stops(block: QTextBlock) -> list[dict[str, Any]]:
        import json

        raw = block.blockFormat().property(_PROP + 95)
        return json.loads(raw) if isinstance(raw, str) and raw.strip() else []

    def _border_form(self) -> None:
        l = self._lang
        form = self.editor.textCursor().blockFormat()
        color = str(form.property(_PROP + 3) or "")
        got = self._form(
            ("Viền đoạn", "Paragraph Borders", "단락 테두리"),
            Field("style", tr("Kiểu nét:", "Style:", "스타일:", lang=l), (str(form.property(_PROP + 27) or "") or "single") if color else "single", options=(("", tr("(bỏ viền)", "(none)", "(없음)", lang=l)), ("single", tr("Nét liền", "Single", "실선", lang=l)), ("double", tr("Nét đôi", "Double", "이중선", lang=l)), ("dashed", tr("Gạch đứt", "Dashed", "파선", lang=l)), ("dotted", tr("Chấm", "Dotted", "점선", lang=l)))),
            Field("where", tr("Vị trí:", "Where:", "위치:", lang=l), bool(form.property(_PROP + 8)), options=((False, tr("Khung quanh đoạn", "Box", "상자", lang=l)), (True, tr("Chỉ đường dưới", "Bottom only", "아래쪽만", lang=l)))),
            Field("color", tr("Màu:", "Color:", "색:", lang=l), color or "#000000", kind="color"),
        )
        if not got:
            return

        def change(form: QTextBlockFormat, _block: QTextBlock) -> None:
            form.setProperty(_PROP + 3, got["color"] if got["style"] else "")
            form.setProperty(_PROP + 27, got["style"])
            form.setProperty(_PROP + 8, bool(got["where"] and got["style"]))

        self._change_paragraphs(change)

    # Letters

    def _font_form(self) -> None:
        l = self._lang
        form = self.editor.textCursor().charFormat()
        spacing = form.fontLetterSpacing() if form.fontLetterSpacingType() == QFont.SpacingType.AbsoluteSpacing else 0.0
        got = self._form(
            ("Chữ nâng cao", "Font: Advanced", "글꼴: 고급"),
            Field("scale", tr("Bề ngang chữ:", "Scale:", "장평:", lang=l), int(form.property(_PROP + 40) or 100), 50, 200, " %"),
            Field("space", tr("Giãn chữ:", "Spacing:", "자간:", lang=l), float(spacing), -5, 50, " pt"),
            Field("hidden", tr("Chữ ẩn (không in ra)", "Hidden (does not print)", "숨김 (인쇄되지 않음)", lang=l), bool(form.property(_PROP + 31))),
            note=("Áp dụng cho chữ đang chọn, hoặc từ có con trỏ.", "Works on the selected text, or the word at the cursor.", "선택한 텍스트 또는 커서 위치의 단어에 적용됩니다."),
        )
        if not got:
            return
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.WordUnderCursor)
        new = QTextCharFormat()
        new.setProperty(_PROP + 40, got["scale"] if got["scale"] != 100 else 0)
        new.setFontStretch(got["scale"])
        absolute = abs(got["space"]) > 0.04
        new.setFontLetterSpacingType(QFont.SpacingType.AbsoluteSpacing if absolute else QFont.SpacingType.PercentageSpacing)
        new.setFontLetterSpacing(got["space"] if absolute else 100.0)
        new.setProperty(_PROP + 31, got["hidden"])
        cur.mergeCharFormat(new)
        self._on_doc_modified()

    def _checkbox_form(self) -> None:
        l = self._lang
        got = self._form(
            ("Ô đánh dấu", "Check Box", "확인란"),
            Field("label", tr("Chữ bên cạnh:", "Label:", "레이블:", lang=l)),
            Field("checked", tr("Đánh dấu sẵn", "Checked", "선택됨", lang=l), False),
        )
        if got:
            self.insert_checkbox_content_control(checked=got["checked"], label=got["label"])

    def _field_form(self) -> None:
        l = self._lang
        kinds = (("NUMWORDS", tr("Số từ", "Number of words", "단어 수", lang=l)), ("NUMCHARS", tr("Số chữ cái", "Number of characters", "문자 수", lang=l)), ("AUTHOR", tr("Tác giả", "Author", "만든 이", lang=l)), ("TITLE", tr("Tên tài liệu", "Title", "제목", lang=l)))
        if got := self._form(("Trường tài liệu", "Field", "필드"), Field("kind", tr("Chèn:", "Insert:", "삽입:", lang=l), "NUMWORDS", options=kinds)):
            self.insert_document_field(got["kind"])

    # Pages

    def _page_setup_form(self) -> None:
        l = self._lang
        s = self._page_setup
        size = tuple(sorted((int(s["width_twips"]), int(s["height_twips"]))))
        paper = next((name for name, known in PAPERS.items() if all(abs(a - b) < 30 for a, b in zip(size, known))), "")
        wide = int(s["width_twips"]) > int(s["height_twips"])

        def cm(key: str, vi: str, en: str, ko: str, least: int = 0) -> Field:
            return Field(key, tr(vi, en, ko, lang=l), round((int(s.get(key) or 0) or least) / CM, 2), 0, 20, " cm")

        numerals = (("decimal", "1, 2, 3"), ("lowerRoman", "i, ii, iii"), ("upperRoman", "I, II, III"), ("lowerLetter", "a, b, c"), ("upperLetter", "A, B, C"))
        got = self._form(
            ("Thiết lập trang", "Page Setup", "페이지 설정"),
            Field("paper", tr("Khổ giấy:", "Paper size:", "용지 크기:", lang=l), paper, options=[*((n, f"{n} ({w / CM:.1f} × {h / CM:.1f} cm)") for n, (w, h) in PAPERS.items()), *([] if paper else [("", tr("Giữ khổ hiện tại", "Keep the present size", "현재 크기 유지", lang=l))])]),
            Field("wide", tr("Hướng giấy:", "Orientation:", "방향:", lang=l), wide, options=((False, tr("Dọc", "Portrait", "세로", lang=l)), (True, tr("Ngang", "Landscape", "가로", lang=l)))),
            cm("margin_top_twips", "Lề trên:", "Top margin:", "위쪽 여백:"),
            cm("margin_bottom_twips", "Lề dưới:", "Bottom margin:", "아래쪽 여백:"),
            cm("margin_left_twips", "Lề trái:", "Left margin:", "왼쪽 여백:"),
            cm("margin_right_twips", "Lề phải:", "Right margin:", "오른쪽 여백:"),
            cm("gutter_twips", "Lề đóng gáy:", "Gutter:", "제본용 여백:"),
            Field("mirror", tr("Đối xứng lề trang chẵn và lẻ (in hai mặt)", "Mirror margins (two-sided printing)", "좌우 대칭 여백 (양면 인쇄)", lang=l), bool(self._mirror_margins)),
            cm("header_dist_twips", "Đầu trang cách mép giấy:", "Header from edge:", "머리글 위치:", 720),
            cm("footer_dist_twips", "Chân trang cách mép giấy:", "Footer from edge:", "바닥글 위치:", 720),
            Field("valign", tr("Chữ trên trang nằm:", "Vertical alignment:", "세로 맞춤:", lang=l), str(s.get("vertical_align") or "top"), options=(("top", tr("Phía trên", "Top", "위쪽", lang=l)), ("center", tr("Giữa trang", "Center", "가운데", lang=l)), ("bottom", tr("Phía dưới", "Bottom", "아래쪽", lang=l)))),
            Field("numbers", tr("Kiểu số trang:", "Page numbers:", "페이지 번호 형식:", lang=l), str(s.get("page_number_fmt") or "decimal"), options=numerals),
            Field("start", tr("Trang đầu là số:", "Start at:", "시작 번호:", lang=l), int(s.get("page_number_start") or 1), 1, 9999),
        )
        if not got:
            return
        w, h = PAPERS.get(got["paper"], size)
        across, down = (h, w) if got["wide"] else (w, h)
        sides = {k: round(got[k] * CM) for k in ("margin_top_twips", "margin_bottom_twips", "margin_left_twips", "margin_right_twips", "gutter_twips")}
        if across - sides["margin_left_twips"] - sides["margin_right_twips"] - sides["gutter_twips"] < 720 or down - sides["margin_top_twips"] - sides["margin_bottom_twips"] < 1440:
            self._say("Lề quá rộng: không còn chỗ cho chữ.", "The margins leave no room for text.", "여백이 너무 커서 텍스트 공간이 없습니다.")
            return
        s.update(sides, width_twips=across, height_twips=down, landscape=got["wide"], page_number_fmt=got["numbers"], vertical_align="" if got["valign"] == "top" else got["valign"])
        s["header_dist_twips"], s["footer_dist_twips"] = round(got["header_dist_twips"] * CM), round(got["footer_dist_twips"] * CM)
        s["page_number_start"] = got["start"] if got["start"] > 1 or s.get("page_number_start") else 0
        self._mirror_margins = got["mirror"]
        self.paper_frame.setFixedWidth(1040 if got["wide"] else 794)
        side = 28 if sides["margin_left_twips"] <= 720 else 56
        self.paper_frame.layout().setContentsMargins(side, 32, side, 32)
        self._sync_rulers()
        self._on_doc_modified()

    def _columns_form(self) -> None:
        l = self._lang
        s = self._page_setup
        got = self._form(
            ("Cột", "Columns", "단"),
            Field("n", tr("Số cột:", "Number of columns:", "단 수:", lang=l), int(s.get("columns") or 1), 1, 6),
            Field("space", tr("Khoảng cách giữa cột:", "Spacing:", "간격:", lang=l), round((int(s.get("column_space_twips") or 0) or 720) / CM, 2), 0.2, 10, " cm"),
            Field("line", tr("Kẻ đường giữa các cột", "Line between", "단 사이 구분선", lang=l), bool(s.get("column_line_between"))),
        )
        if got:
            self.set_columns_layout(got["n"], line_between=got["line"])
            s["column_space_twips"] = round(got["space"] * CM)
            s["column_widths_twips"] = []
            self._on_doc_modified()

    # Tables

    def _on_table(self, act: Callable[[QTextTable], object]) -> None:
        if self._locked():
            return
        table = self.editor.textCursor().currentTable()
        if table is None:
            self._say("Hãy đặt con trỏ vào một bảng trước.", "Put the cursor in a table first.", "먼저 표 안에 커서를 두세요.")
            return
        act(table)

    def _insert_in_table(self, table: QTextTable, what: str) -> None:
        cell = table.cellAt(self.editor.textCursor())
        row, column = cell.row(), cell.column()
        if what == "row":
            table.insertRows(row, 1)
        else:
            table.insertColumns(column, 1)
        self.editor.setTextCursor(table.cellAt(row, column).firstCursorPosition())  # in the new one, as in Word
        self._on_doc_modified()

    def _merge_chosen(self, table: QTextTable) -> None:
        row, rows, column, columns = self.editor.textCursor().selectedTableCells()
        if rows * columns < 2:
            self._say("Hãy kéo chuột chọn từ hai ô trở lên.", "Select two or more cells first.", "두 개 이상의 셀을 선택하세요.")
            return
        table.mergeCells(row, column, rows, columns)
        self._on_doc_modified()

    def _split_cell(self, table: QTextTable) -> None:
        cell = table.cellAt(self.editor.textCursor())
        if cell.rowSpan() * cell.columnSpan() < 2:
            self._say("Ô này chưa được gộp nên không tách được.", "This cell is not merged, so it cannot be split.", "병합되지 않은 셀은 분할할 수 없습니다.")
            return
        table.splitCell(cell.row(), cell.column(), 1, 1)
        self._on_doc_modified()

    def _delete_table(self, table: QTextTable) -> None:
        cur = QTextCursor(self.editor.document())
        cur.beginEditBlock()
        table.removeRows(0, table.rows())
        cur.endEditBlock()
        self._on_doc_modified()

    def _rows_form(self, table: QTextTable) -> None:
        l = self._lang
        form = table.format()
        got = self._form(
            ("Hàng & Lề ô", "Row Height & Cell Margins", "행 높이 및 셀 여백"),
            Field("height", tr("Hàng cao ít nhất (0 = tự động):", "Row height at least (0 = auto):", "최소 행 높이 (0 = 자동):", lang=l), round(int(form.property(_PROP + 24) or 0) / CM, 2), 0, 25, " cm"),
            Field("pad", tr("Chữ cách viền ô:", "Cell margins:", "셀 여백:", lang=l), round((int(form.property(_PROP + 25) or 0) or form.cellPadding() * 15) / CM, 2), 0, 2.5, " cm"),
        )
        if got:
            self.set_table_row_height_and_padding(round(got["height"] * CM), round(got["pad"] * CM))

    def _widths_form(self, table: QTextTable) -> None:
        l = self._lang
        known = [int(w) for w in str(table.format().property(_PROP + 15) or "").split(",") if w.strip().isdigit()]
        s = self._page_setup
        room = int(s["width_twips"]) - int(s["margin_left_twips"]) - int(s["margin_right_twips"])
        n = min(12, table.columns())
        widths = known if len(known) == table.columns() else [room // table.columns()] * table.columns()
        got = self._form(
            ("Độ rộng cột", "Column Width", "열 너비"),
            *(Field(f"c{i}", tr(f"Cột {i + 1}:", f"Column {i + 1}:", f"열 {i + 1}:", lang=l), round(widths[i] / CM, 2), 0.7, 50, " cm") for i in range(n)),
            note=(f"Chữ trên trang rộng {room / CM:.1f} cm.", f"The text on the page is {room / CM:.1f} cm wide.", f"본문 너비는 {room / CM:.1f}cm입니다."),
        )
        if got:
            self.set_table_col_widths([round(got[f"c{i}"] * CM) for i in range(n)] + widths[n:])

    def _sort_form(self, table: QTextTable) -> None:
        l = self._lang
        if any(table.cellAt(r, c).rowSpan() * table.cellAt(r, c).columnSpan() > 1 for r in range(table.rows()) for c in range(table.columns())):
            self._say("Bảng có ô đã gộp nên không sắp xếp được.", "A table with merged cells cannot be sorted.", "병합된 셀이 있는 표는 정렬할 수 없습니다.")
            return
        here = table.cellAt(self.editor.textCursor()).column()
        names = [cell_text(table, 0, c) or tr(f"Cột {c + 1}", f"Column {c + 1}", f"열 {c + 1}", lang=l) for c in range(table.columns())]
        got = self._form(
            ("Sắp xếp bảng", "Sort Table", "표 정렬"),
            Field("by", tr("Theo cột:", "Sort by:", "기준 열:", lang=l), here, options=list(enumerate(names))),
            Field("down", tr("Thứ tự:", "Order:", "순서:", lang=l), False, options=((False, tr("Tăng dần (A → Z)", "Ascending", "오름차순", lang=l)), (True, tr("Giảm dần (Z → A)", "Descending", "내림차순", lang=l)))),
            Field("head", tr("Dòng đầu là tiêu đề, giữ nguyên", "The first row is a header", "첫 행은 머리글", lang=l), table.rows() > 1),
        )
        if not got:
            return
        first = 1 if got["head"] else 0
        rows = list(range(first, table.rows()))
        numbers = [number_of(cell_text(table, r, got["by"])) for r in rows]
        filled = [n for r, n in zip(rows, numbers) if cell_text(table, r, got["by"])]
        as_numbers = bool(filled) and all(n is not None for n in filled)
        keys = {r: (n if as_numbers and n is not None else cell_text(table, r, got["by"]).casefold()) for r, n in zip(rows, numbers)}
        order = sorted((r for r in rows if cell_text(table, r, got["by"])), key=lambda r: keys[r], reverse=got["down"])
        order += [r for r in rows if r not in order]  # Empty cells come last both ways
        contents = {r: [self._cell_content(table, r, c) for c in range(table.columns())] for r in rows}
        cur = QTextCursor(self.editor.document())
        cur.beginEditBlock()
        for place, source in zip(rows, order):
            if place == source:
                continue
            for c, (form, content) in enumerate(contents[source]):
                inner = table.cellAt(place, c).firstCursorPosition()
                inner.setPosition(table.cellAt(place, c).lastPosition(), QTextCursor.MoveMode.KeepAnchor)
                inner.removeSelectedText()
                inner.insertFragment(content)
                table.cellAt(place, c).firstCursorPosition().setBlockFormat(form)
        cur.endEditBlock()
        self._on_doc_modified()

    @staticmethod
    def _cell_content(table: QTextTable, row: int, column: int) -> tuple[QTextBlockFormat, QTextDocumentFragment]:
        cell = table.cellAt(row, column)
        cur = cell.firstCursorPosition()
        form = QTextBlockFormat(cur.blockFormat())
        cur.setPosition(cell.lastPosition(), QTextCursor.MoveMode.KeepAnchor)
        return form, QTextDocumentFragment(cur)

    def _formula_form(self, table: QTextTable) -> None:
        l = self._lang
        cell = table.cellAt(self.editor.textCursor())
        got = self._form(
            ("Tính trong bảng", "Table Formula", "표 수식"),
            Field("what", tr("Phép tính:", "Formula:", "함수:", lang=l), "sum", options=(("sum", tr("Tổng", "Sum", "합계", lang=l)), ("avg", tr("Trung bình", "Average", "평균", lang=l)), ("count", tr("Đếm số", "Count", "개수", lang=l)), ("max", tr("Lớn nhất", "Maximum", "최대", lang=l)), ("min", tr("Nhỏ nhất", "Minimum", "최소", lang=l)))),
            Field("side", tr("Các số nằm ở:", "Numbers are:", "숫자 위치:", lang=l), "above" if cell.row() else "left", options=(("above", tr("Phía trên ô này", "Above", "위쪽", lang=l)), ("left", tr("Bên trái ô này", "Left", "왼쪽", lang=l)))),
            note=("Kết quả được ghi vào ô có con trỏ. Số đổi thì bấm lại lệnh này.", "The result goes into this cell. Run it again when the numbers change.", "결과는 현재 셀에 입력됩니다. 숫자가 바뀌면 다시 실행하세요."),
        )
        if not got:
            return
        places = [(r, cell.column()) for r in range(cell.row())] if got["side"] == "above" else [(cell.row(), c) for c in range(cell.column())]
        found = [n for r, c in places if (n := number_of(cell_text(table, r, c))) is not None]
        if not found:
            self._say("Không thấy số nào ở phía đó.", "There are no numbers on that side.", "해당 방향에 숫자가 없습니다.")
            return
        value = {"sum": sum(found), "avg": sum(found) / len(found), "count": len(found), "max": max(found), "min": min(found)}[got["what"]]
        cur = cell.firstCursorPosition()
        cur.setPosition(cell.lastPosition(), QTextCursor.MoveMode.KeepAnchor)
        cur.insertText(number_text(float(value), l))
        self._on_doc_modified()


def cell_text(table: QTextTable, row: int, column: int) -> str:
    cell = table.cellAt(row, column)
    cur = cell.firstCursorPosition()
    cur.setPosition(cell.lastPosition(), QTextCursor.MoveMode.KeepAnchor)
    return cur.selectedText().replace("\u2029", " ").strip()


def number_of(text: str) -> float | None:
    """1.200.000 đ, 1,200.50 and 12,5 % as people write them; None for anything else."""
    clean = re.sub(r"[\s\u00a0]|đ|₫|vnđ|vnd|usd|[$€₩%]", "", text.casefold())
    if not re.fullmatch(r"\(?[-+]?\d[\d.,]*\)?", clean):
        return None
    minus = clean.startswith(("-", "("))
    clean = clean.strip("()+-")
    marks = [ch for ch in clean if ch in ".,"]
    if len(set(marks)) == 2:  # the last kind is the decimal point
        clean = clean.replace(marks[0], "").replace(marks[-1], ".")
    elif marks:
        whole, _, rest = clean.rpartition(marks[0])
        groups = len(marks) > 1 or (len(rest) == 3 and whole != "0")
        clean = clean.replace(marks[0], "" if groups else ".")
    try:
        return -float(clean) if minus else float(clean)
    except ValueError:
        return None


def number_text(value: float, lang: str) -> str:
    text = f"{value:,.2f}".rstrip("0").rstrip(".")
    return text.translate(str.maketrans(",.", ".,")) if lang == "vi" else text
