"""Publisher's tools for text in frames, ready-made publications, mailings and the way to the print shop."""

from __future__ import annotations

from collections.abc import Callable
import datetime as _dt
from pathlib import Path
from typing import Any

from PySide6.QtWidgets import QFileDialog, QInputDialog, QMessageBox

from hms_office.common.forms import Field, ask_form, read_records
from hms_office.common.i18n import tr
from hms_office.common.ribbon import RibbonCommandDef, RibbonGroupDef, RibbonTabDef


def text_tab(lang: str) -> RibbonTabDef:
    def cmd(key: str, vi: str, en: str, ko: str, icon: str, *, large: bool = False) -> RibbonCommandDef:
        return RibbonCommandDef(f"pub.{key}", tr(vi, en, ko, lang=lang), icon, large=large)

    return RibbonTabDef(
        "text",
        tr("Chữ", "Text", "텍스트", lang=lang),
        (
            RibbonGroupDef(
                tr("Kiểu chữ", "Font Effects", "글꼴 효과", lang=lang),
                (
                    cmd("t_underline", "Gạch chân", "Underline", "밑줄", "underline"),
                    cmd("t_strike", "Gạch ngang", "Strikethrough", "취소선", "strikethrough"),
                    cmd("t_caps", "CHỮ HOA", "All Caps", "모두 대문자", "all_caps"),
                    cmd("t_spacing", "Giãn chữ", "Letter Spacing", "자간", "letter_spacing"),
                ),
            ),
            RibbonGroupDef(
                tr("Bố trí trong khung", "Text Layout", "텍스트 배치", lang=lang),
                (
                    cmd("t_dropcap", "Chữ cái lớn", "Drop Cap", "첫 문자 장식", "drop_cap", large=True),
                    cmd("t_columns", "Chia cột chữ", "Columns", "단", "columns", large=True),
                ),
            ),
            RibbonGroupDef(
                tr("Cả ấn phẩm", "Whole Publication", "전체 출판물", lang=lang),
                (
                    cmd("replace", "Tìm / Thay", "Find / Replace", "찾기/바꾸기", "replace", large=True),
                    cmd("toc", "Mục lục", "Contents", "목차", "toc", large=True),
                ),
            ),
        ),
    )


def mailings_tab(lang: str) -> RibbonTabDef:
    def cmd(key: str, vi: str, en: str, ko: str, icon: str) -> RibbonCommandDef:
        return RibbonCommandDef(f"pub.{key}", tr(vi, en, ko, lang=lang), icon, large=True)

    return RibbonTabDef(
        "mailings",
        tr("Trộn dữ liệu", "Mailings", "메일링", lang=lang),
        (
            RibbonGroupDef(
                tr("Trộn từ Excel / CSV", "Merge from Excel / CSV", "Excel / CSV 병합", lang=lang),
                (
                    cmd("merge_load", "Nạp dữ liệu", "Load Data", "데이터 로드", "merge_data"),
                    cmd("merge_field", "Chèn trường", "Insert Field", "필드 삽입", "merge_field"),
                    cmd("merge_pages", "Tạo các trang", "Make Pages", "페이지 만들기", "merge_run"),
                ),
            ),
            RibbonGroupDef(
                tr("Nhãn & Vé", "Labels & Tickets", "레이블 및 티켓", lang=lang),
                (
                    cmd("labels", "Nhãn địa chỉ", "Address Labels", "주소 레이블", "labels"),
                    cmd("tickets", "Vé đánh số", "Numbered Tickets", "번호 티켓", "tickets"),
                ),
            ),
        ),
    )


def shape_group(lang: str) -> RibbonGroupDef:
    return RibbonGroupDef(
        tr("Hình trang trí", "Decorations", "장식", lang=lang),
        (
            RibbonCommandDef("pub.star", tr("Sao / Đa giác", "Star / Polygon", "별/다각형", lang=lang), "shape_star"),
            RibbonCommandDef("pub.callout", tr("Bong bóng chữ", "Callout", "설명선", lang=lang), "callout"),
            RibbonCommandDef("pub.ribbon", tr("Băng chữ", "Ribbon", "리본", lang=lang), "banner"),
            RibbonCommandDef("pub.arch", tr("Chữ uốn cong", "Arched Text", "아치형 텍스트", lang=lang), "arch_text"),
        ),
    )


TONES = {
    "none": ("", "", ("Màu gốc", "Original colors", "원래 색")),
    "gray": ("", "", ("Đen trắng", "Grayscale", "회색조")),
    "sepia": ("#3B2314", "#FBF0D9", ("Nâu cổ điển", "Sepia", "세피아")),
    "blue": ("#0B2545", "#DCEBFA", ("Xanh dương", "Blue", "파랑")),
    "green": ("#12331F", "#E0F5E6", ("Xanh lá", "Green", "녹색")),
    "orange": ("#4A1F05", "#FDE9D9", ("Cam", "Orange", "주황")),
    "purple": ("#2A1145", "#EFE3FA", ("Tím", "Purple", "보라")),
}


def picture_tab(lang: str) -> RibbonTabDef:
    def cmd(key: str, vi: str, en: str, ko: str, icon: str, large: bool = False) -> RibbonCommandDef:
        return RibbonCommandDef(f"pub.{key}", tr(vi, en, ko, lang=lang), icon, large=large)

    return RibbonTabDef(
        "picture",
        tr("Ảnh, Hiệu ứng", "Picture, Effects", "그림, 효과", lang=lang),
        (
            RibbonGroupDef(
                tr("Ảnh", "Picture", "그림", lang=lang),
                (
                    cmd("pic_crop", "Cắt ảnh", "Crop", "자르기", "crop", True),
                    cmd("pic_light", "Sáng / Tương phản", "Brightness", "밝기/대비", "brightness", True),
                    cmd("pic_tone", "Phủ màu ảnh", "Recolor", "다시 칠하기", "pic_recolor", True),
                    cmd("pic_clear", "Độ trong của ảnh", "Transparency", "투명도", "pic_transparency", True),
                    cmd("pic_key", "Xóa màu nền ảnh", "Transparent Color", "투명한 색 설정", "remove_bg_color"),
                    cmd("pic_blur", "Làm mờ ảnh", "Blur", "흐리게", "opacity"),
                ),
            ),
            RibbonGroupDef(
                tr("Hiệu ứng", "Effects", "효과", lang=lang),
                (
                    cmd("fx_shadow", "Đổ bóng", "Shadow", "그림자", "shadow", True),
                    cmd("fx_glow", "Phát sáng", "Glow", "네온", "glow", True),
                    cmd("fx_soft", "Mờ cạnh", "Soft Edges", "부드러운 가장자리", "soft_edges", True),
                    cmd("fx_reflection", "Phản chiếu", "Reflection", "반사", "reflection", True),
                    cmd("fx_none", "Bỏ mọi hiệu ứng", "Reset", "모든 효과 제거", "pic_reset", True),
                ),
            ),
        ),
    )


def parts_group(lang: str) -> RibbonGroupDef:
    return RibbonGroupDef(
        tr("Khối dùng lại", "Page Parts", "페이지 요소", lang=lang),
        (
            RibbonCommandDef("pub.part_insert", tr("Chèn khối", "Insert Part", "요소 삽입", lang=lang), "part_insert", large=True),
            RibbonCommandDef("pub.part_save", tr("Lưu khung thành khối", "Save as Part", "요소로 저장", lang=lang), "part_save"),
            RibbonCommandDef("pub.part_delete", tr("Xóa khối đã lưu", "Delete Part", "요소 삭제", lang=lang), "delete"),
        ),
    )


def template_group(lang: str) -> RibbonGroupDef:
    return RibbonGroupDef(
        tr("Mẫu có sẵn", "Templates", "서식 파일", lang=lang),
        (
            RibbonCommandDef("pub.tpl_card", tr("Danh thiếp 10/tờ", "Business Cards", "명함 10장", lang=lang), "business_card"),
            RibbonCommandDef("pub.tpl_invoice", tr("Hóa đơn", "Invoice", "송장", lang=lang), "invoice"),
            RibbonCommandDef("pub.tpl_certificate", tr("Giấy khen", "Certificate", "상장", lang=lang), "certificate"),
            RibbonCommandDef("pub.tpl_calendar", tr("Lịch tháng", "Calendar", "달력", lang=lang), "calendar"),
        ),
    )


def press_group(lang: str) -> RibbonGroupDef:
    return RibbonGroupDef(
        tr("In ấn & Bàn giao", "Printing & Delivery", "인쇄 및 전달", lang=lang),
        (
            RibbonCommandDef("pub.preflight", tr("Kiểm tra in", "Preflight", "인쇄 점검", lang=lang), "preflight", large=True),
            RibbonCommandDef("pub.design_check", tr("Kiểm tra thiết kế", "Design Checker", "디자인 검사", lang=lang), "design_check"),
            RibbonCommandDef("pub.booklet", tr("PDF sách gấp đôi", "Booklet PDF", "소책자 PDF", lang=lang), "booklet"),
            RibbonCommandDef("pub.all_png", tr("Ảnh mọi trang", "All Pages as PNG", "모든 페이지 PNG", lang=lang), "file_image"),
            RibbonCommandDef("pub.pack", tr("Gói gửi nhà in", "Pack and Go", "인쇄소용 패키지", lang=lang), "package"),
        ),
    )


# What the ready-made pages say in English, and what they should say to the user.
_WORDS: dict[str, tuple[str, str]] = {
    "INVOICE": ("HÓA ĐƠN", "송장"),
    "DESCRIPTION": ("NỘI DUNG", "내용"),
    "QTY": ("SL", "수량"),
    "UNIT PRICE": ("ĐƠN GIÁ", "단가"),
    "AMOUNT": ("THÀNH TIỀN", "금액"),
    "Subtotal:": ("Cộng:", "소계:"),
    "TOTAL DUE": ("TỔNG CỘNG", "합계"),
    "THIS CERTIFICATE IS PROUDLY PRESENTED TO": ("TRÂN TRỌNG TRAO TẶNG", "이 상장을 수여합니다"),
    "MON": ("T2", "월"),
    "TUE": ("T3", "화"),
    "WED": ("T4", "수"),
    "THU": ("T5", "목"),
    "FRI": ("T6", "금"),
    "SAT": ("T7", "토"),
    "SUN": ("CN", "일"),
}


class PubliExtras:
    """Mixed into the window of HMS-EPRINT; every method here answers one button."""

    def _extra_actions(self) -> dict[str, Callable[[], object]]:
        return {
            "pub.t_underline": lambda: self._on_text_frame(self.toggle_frame_underline),
            "pub.t_strike": lambda: self._on_text_frame(self.toggle_frame_strike),
            "pub.t_caps": lambda: self._on_text_frame(self.toggle_frame_all_caps),
            "pub.t_spacing": lambda: self._on_text_frame(self._letter_spacing_form),
            "pub.t_dropcap": lambda: self._on_text_frame(self._drop_cap_form),
            "pub.t_columns": lambda: self._on_text_frame(self._text_columns_form),
            "pub.replace": self._replace_form,
            "pub.toc": self._contents_form,
            "pub.star": self._star_form,
            "pub.callout": lambda: self._shape_with_text(self.insert_callout_frame),
            "pub.ribbon": lambda: self._shape_with_text(self.insert_ribbon_banner),
            "pub.arch": lambda: self._shape_with_text(self.insert_arch_banner),
            "pub.pic_crop": lambda: self._on_look(self._crop_form, picture=True),
            "pub.pic_light": lambda: self._on_look(self._light_form, picture=True),
            "pub.pic_tone": lambda: self._on_look(self._recolor_form, picture=True),
            "pub.pic_clear": lambda: self._on_look(self._clear_form, picture=True),
            "pub.pic_key": lambda: self._on_look(self._key_color_form, picture=True),
            "pub.pic_blur": lambda: self._on_look(self._blur_form, picture=True),
            "pub.fx_shadow": lambda: self._on_look(lambda: self._put_look(shadow=not self._selected_frame.get("shadow"))),
            "pub.fx_glow": lambda: self._on_look(self._glow_form),
            "pub.fx_soft": lambda: self._on_look(self._soft_form),
            "pub.fx_reflection": lambda: self._on_look(lambda: self._put_look(reflection=not self._look().get("reflection"))),
            "pub.fx_none": lambda: self._on_look(self._no_look),
            "pub.part_save": self._save_part,
            "pub.part_insert": self._insert_part,
            "pub.part_delete": self._delete_part,
            "pub.tpl_card": self._cards_form,
            "pub.tpl_invoice": self._invoice_form,
            "pub.tpl_certificate": self._certificate_form,
            "pub.tpl_calendar": self._calendar_form,
            "pub.tickets": self._tickets_form,
            "pub.labels": self._labels_from_table,
            "pub.merge_load": self._merge_load,
            "pub.merge_field": self._merge_field,
            "pub.merge_pages": self._merge_pages,
            "pub.design_check": self._design_check,
            "pub.booklet": self._booklet,
            "pub.all_png": self._all_png,
            "pub.pack": self._pack,
        }

    def _tell(self, vi: str, en: str, ko: str) -> None:
        self.status_left.setText(tr(vi, en, ko, lang=self._lang))

    def _say(self, vi: str, en: str, ko: str) -> None:
        QMessageBox.information(self, "HMS-EPRINT", tr(vi, en, ko, lang=self._lang))

    def _form(self, title: tuple[str, str, str], fields: list[Field], note: tuple[str, str, str] | None = None) -> dict[str, Any] | None:
        if self._read_only:
            return None
        return ask_form(self, tr(*title, lang=self._lang), fields, lang=self._lang, note=tr(*note, lang=self._lang) if note else "")

    # Pictures and effects

    def _look(self) -> dict[str, Any]:
        return dict((self._selected_frame or {}).get("look") or {})

    def _on_look(self, act: Callable[[], object], *, picture: bool = False) -> None:
        frame = self._selected_frame
        if self._read_only:
            return
        if frame is None or (picture and frame.get("kind") != "image"):
            what = ("một ảnh", "a picture", "그림을") if picture else ("một ảnh hoặc hình", "a picture or shape", "그림이나 도형을")
            self._say(f"Hãy chọn {what[0]} trước.", f"Select {what[1]} first.", f"먼저 {what[2]} 선택하세요.")
        elif frame.get("locked"):
            self._say("Khung này đang khóa.", "This frame is locked.", "이 프레임은 잠겨 있습니다.")
        elif frame.get("kind") in ("text", "table", "line"):
            self._say("Hiệu ứng này dùng cho ảnh và hình, không dùng cho khung chữ, bảng và đường kẻ.", "These effects are for pictures and shapes, not for text boxes, tables and lines.", "이 효과는 그림과 도형에만 사용할 수 있습니다.")
        else:
            act()

    def _put_look(self, **values: Any) -> None:
        """One step to undo; ``shadow`` and the cut are settings of the frame itself."""
        self._push_undo_snapshot()
        frame, look = self._selected_frame, self._look()
        for key, value in values.items():
            if key == "shadow" or key.startswith("crop_") or key.endswith("_mm"):
                frame[key] = value
            elif value:
                look[key] = value
            else:
                look.pop(key, None)
        frame["look"] = look
        self._on_mutated()

    def _no_look(self) -> None:
        self._put_look(shadow=False, **dict.fromkeys(self._look()))

    def _crop_form(self) -> None:
        f = self._selected_frame
        sides = {"left": ("Trái:", "Left:", "왼쪽:"), "top": ("Trên:", "Top:", "위쪽:"), "right": ("Phải:", "Right:", "오른쪽:"), "bottom": ("Dưới:", "Bottom:", "아래쪽:")}
        now = {k: float(f.get(f"crop_{k}") or 0.0) for k in sides}
        got = self._form(("Cắt ảnh", "Crop Picture", "그림 자르기"), [Field(k, tr(*t, lang=self._lang), round(now[k] * 100, 1), 0, 45, " %") for k, t in sides.items()])
        if not got:
            return
        new = {k: got[k] / 100.0 for k in now}
        # What is left of the picture keeps its size and place on the page.
        w = float(f["w_mm"]) / max(0.02, 1 - now["left"] - now["right"])
        h = float(f["h_mm"]) / max(0.02, 1 - now["top"] - now["bottom"])
        self._put_look(
            **{f"crop_{k}": round(v, 4) for k, v in new.items()},
            x_mm=round(float(f["x_mm"]) + w * (new["left"] - now["left"]), 2), y_mm=round(float(f["y_mm"]) + h * (new["top"] - now["top"]), 2),
            w_mm=round(w * (1 - new["left"] - new["right"]), 2), h_mm=round(h * (1 - new["top"] - new["bottom"]), 2),
        )

    def _light_form(self) -> None:
        l, look = self._lang, self._look()
        got = self._form(("Sáng và tương phản", "Brightness and Contrast", "밝기 및 대비"), [
            Field("img_brightness_pct", tr("Độ sáng:", "Brightness:", "밝기:", lang=l), int(look.get("img_brightness_pct") or 0), -100, 100, " %"),
            Field("img_contrast_pct", tr("Tương phản:", "Contrast:", "대비:", lang=l), int(look.get("img_contrast_pct") or 0), -100, 100, " %"),
        ])
        if got:
            self._put_look(**got)

    def _recolor_form(self) -> None:
        l, look = self._lang, self._look()
        now = "gray" if look.get("img_grayscale") else next((k for k, v in TONES.items() if v[0] and v[0] == look.get("img_duotone_dark")), "none")
        got = self._form(("Phủ màu ảnh", "Recolor", "다시 칠하기"), [
            Field("tone", tr("Màu:", "Color:", "색:", lang=l), now, options=[(k, tr(*v[2], lang=l)) for k, v in TONES.items()]),
            Field("bw", tr("Đen trắng hai màu, ngưỡng (0 = tắt):", "Black and white at (0 = off):", "흑백 임계값 (0 = 끔):", lang=l), int(look.get("img_bilevel_thresh") or 0), 0, 100, " %"),
        ])
        if got:
            dark, light, _name = TONES[got["tone"]]
            self._put_look(img_duotone_dark=dark, img_duotone_light=light, img_grayscale=got["tone"] == "gray", img_bilevel_thresh=int(got["bw"]))

    def _clear_form(self) -> None:
        shown = float(self._look().get("img_alpha_pct") or 0.0) or 100.0
        got = self._form(("Độ trong của ảnh", "Picture Transparency", "그림 투명도"), [Field("pct", tr("Trong suốt:", "Transparency:", "투명도:", lang=self._lang), round(100.0 - shown), 0, 99, " %")])
        if got:
            self._put_look(img_alpha_pct=0.0 if got["pct"] < 0.5 else 100.0 - got["pct"])

    def _key_color_form(self) -> None:
        l = self._lang
        got = self._form(("Xóa màu nền ảnh", "Set Transparent Color", "투명한 색 설정"), [
            Field("on", tr("Làm trong suốt một màu", "Make one color transparent", "한 가지 색을 투명하게", lang=l), True),
            Field("color", tr("Màu:", "Color:", "색:", lang=l), str(self._look().get("img_transparent_color") or "#FFFFFF"), kind="color"),
        ])
        if got:
            self._put_look(img_transparent_color=str(got["color"]).upper() if got["on"] else "")

    def _blur_form(self) -> None:
        got = self._form(("Làm mờ ảnh", "Blur", "흐리게"), [Field("pt", tr("Độ mờ (0 = tắt):", "Radius (0 = off):", "반경 (0 = 끔):", lang=self._lang), float(self._look().get("img_blur_pt") or 0.0), 0, 100, " pt")])
        if got:
            self._put_look(img_blur_pt=got["pt"])

    def _glow_form(self) -> None:
        l, look = self._lang, self._look()
        got = self._form(("Phát sáng", "Glow", "네온"), [
            Field("pt", tr("Độ rộng (0 = tắt):", "Size (0 = off):", "크기 (0 = 끔):", lang=l), float(look.get("glow_radius_pt") or 10.0), 0, 64, " pt"),
            Field("color", tr("Màu:", "Color:", "색:", lang=l), str(look.get("glow_color") or "#F59E0B"), kind="color"),
        ])
        if got:
            self._put_look(glow_radius_pt=got["pt"], glow_color=got["color"] if got["pt"] else "")

    def _soft_form(self) -> None:
        got = self._form(("Mờ cạnh", "Soft Edges", "부드러운 가장자리"), [Field("pt", tr("Độ rộng (0 = tắt):", "Size (0 = off):", "크기 (0 = 끔):", lang=self._lang), float(self._look().get("soft_edge_pt") or 0.0), 0, 64, " pt")])
        if got:
            self._put_look(soft_edge_pt=got["pt"])

    # Text of a frame

    def _on_text_frame(self, act: Callable[[], object]) -> None:
        fr = self._selected_frame
        if self._read_only:
            return
        if not fr or str(fr.get("kind") or "text") not in ("text", "callout"):
            self._say("Hãy chọn một khung chữ trước.", "Select a text frame first.", "먼저 텍스트 프레임을 선택하세요.")
            return
        act()

    def _letter_spacing_form(self) -> None:
        l = self._lang
        cur = float(self._selected_frame.get("letter_spacing_pt") or 0.0)
        if got := self._form(("Giãn chữ", "Letter Spacing", "자간"), [Field("pt", tr("Khoảng cách thêm giữa các chữ:", "Extra space between letters:", "글자 사이 추가 간격:", lang=l), cur, -5, 40, " pt")]):
            self.set_frame_letter_spacing(got["pt"])

    def _drop_cap_form(self) -> None:
        l = self._lang
        cur = int(self._selected_frame.get("drop_cap_lines") or 0)
        choices = [(0, tr("Không", "None", "없음", lang=l)), *((n, tr(f"Cao {n} dòng", f"{n} lines high", f"{n}줄 높이", lang=l)) for n in (2, 3, 4, 5))]
        if got := self._form(("Chữ cái lớn đầu đoạn", "Drop Cap", "첫 문자 장식"), [Field("lines", tr("Chữ cái đầu:", "First letter:", "첫 글자:", lang=l), cur or 3, options=choices)]):
            self.set_frame_drop_cap(got["lines"])

    def _text_columns_form(self) -> None:
        l = self._lang
        fr = self._selected_frame
        got = self._form(
            ("Chia cột chữ", "Text Columns", "텍스트 단"),
            [
                Field("cols", tr("Số cột:", "Columns:", "단 수:", lang=l), int(fr.get("text_columns") or 1), 1, 3),
                Field("gap", tr("Khoảng cách giữa cột:", "Space between:", "단 간격:", lang=l), float(fr.get("text_gutter_mm") or 4.0), 1, 20, " mm"),
            ],
        )
        if got:
            self.set_frame_text_columns(got["cols"], got["gap"])

    def _replace_form(self) -> None:
        l = self._lang
        got = self._form(
            ("Tìm và thay trong cả ấn phẩm", "Find and Replace", "찾기 및 바꾸기"),
            [
                Field("find", tr("Tìm:", "Find:", "찾기:", lang=l)),
                Field("new", tr("Thay bằng:", "Replace with:", "바꿀 내용:", lang=l)),
                Field("case", tr("Phân biệt HOA/thường", "Match case", "대/소문자 구분", lang=l), False),
            ],
        )
        if got and got["find"]:
            n = self.find_replace_all(got["find"], got["new"], case_sensitive=got["case"])
            self._say(f"Đã thay {n} chỗ.", f"{n} replacement(s) made.", f"{n}개를 바꿨습니다.")

    def _contents_form(self) -> None:
        l = self._lang
        got = self._form(
            ("Mục lục", "Table of Contents", "목차"),
            [Field("pt", tr("Lấy các khung có cỡ chữ từ:", "Take frames with text from:", "다음 크기 이상의 프레임:", lang=l), 14.0, 6, 96, " pt")],
            ("Mục lục được đặt ở trang đầu. Chạy lại lệnh này để cập nhật.", "The list goes on the first page. Run this again to update it.", "목차는 첫 페이지에 놓입니다. 다시 실행하면 업데이트됩니다."),
        )
        if not got:
            return
        found = self.generate_table_of_contents(min_font_pt=got["pt"])
        self._translate_frames({"TABLE OF CONTENTS": tr("MỤC LỤC", "TABLE OF CONTENTS", "목차", lang=l)}, lead=True)
        self._tell(f"Mục lục: {len(found)} mục", f"Contents: {len(found)} entries", f"목차: {len(found)}개 항목")

    # Shapes

    def _star_form(self) -> None:
        l = self._lang
        got = self._form(
            ("Sao / Đa giác", "Star / Polygon", "별/다각형"),
            [
                Field("star", tr("Kiểu:", "Kind:", "종류:", lang=l), True, options=((True, tr("Ngôi sao", "Star", "별", lang=l)), (False, tr("Đa giác", "Polygon", "다각형", lang=l)))),
                Field("sides", tr("Số cánh / số cạnh:", "Points / sides:", "꼭짓점/변 수:", lang=l), 5, 3, 24),
                Field("fill", tr("Màu nền:", "Fill:", "채우기:", lang=l), "#F59E0B", kind="color"),
            ],
        )
        if got:
            self.insert_polygon_frame(got["sides"], 0.45 if got["star"] else 1.0, fill_color=got["fill"], stroke_color="#475569")

    def _shape_with_text(self, insert: Callable[..., dict[str, Any]]) -> None:
        l = self._lang
        got = self._form(
            ("Chữ trong hình", "Text in the Shape", "도형 텍스트"),
            [
                Field("text", tr("Chữ:", "Text:", "텍스트:", lang=l), tr("Nội dung", "Your text", "내용", lang=l)),
                Field("fill", tr("Màu nền:", "Fill:", "채우기:", lang=l), "#FEF3C7" if insert == self.insert_callout_frame else "#077568", kind="color"),
            ],
        )
        if got:
            insert(got["text"], fill_color=got["fill"])

    # Parts used again

    def _save_part(self) -> None:
        if self._read_only:
            return
        if not self._selected_frame:
            self._say("Hãy chọn khung cần lưu trước.", "Select the frame to save first.", "먼저 저장할 프레임을 선택하세요.")
            return
        l = self._lang
        if (got := self._form(("Lưu thành khối dùng lại", "Save as Page Part", "페이지 요소로 저장"), [Field("name", tr("Tên khối:", "Name:", "이름:", lang=l))])) and got["name"]:
            self.save_building_block(got["name"])
            self._tell(f"Đã lưu khối: {got['name']}", f"Part saved: {got['name']}", f"요소 저장됨: {got['name']}")

    def _choose_part(self, title: tuple[str, str, str]) -> str:
        parts = self.list_building_blocks()
        if not parts:
            self._say(
                "Ấn phẩm này chưa có khối nào. Chọn một khung rồi bấm “Lưu khung thành khối”.",
                "This publication has no parts yet. Select a frame, then press “Save as Part”.",
                "저장된 요소가 없습니다. 프레임을 선택하고 “요소로 저장”을 누르세요.",
            )
            return ""
        got = self._form(title, [Field("id", tr("Khối:", "Part:", "요소:", lang=self._lang), parts[0]["id"], options=[(p["id"], p["name"]) for p in parts])])
        return str(got["id"]) if got else ""

    def _insert_part(self) -> None:
        if not self._read_only and (part := self._choose_part(("Chèn khối", "Insert Page Part", "요소 삽입"))):
            self.insert_building_block(part, offset_x_mm=5.0, offset_y_mm=5.0)

    def _delete_part(self) -> None:
        if not self._read_only and (part := self._choose_part(("Xóa khối đã lưu", "Delete Page Part", "요소 삭제"))):
            self.delete_building_block(part)

    # Ready-made publications

    def _may_replace_page(self) -> bool:
        pages = self._pub_doc.get("pages") or []
        frames = pages[self._page_idx].get("frames") if 0 <= self._page_idx < len(pages) else None
        if not frames and len(pages) <= 1:
            return True
        return (
            QMessageBox.question(
                self,
                "HMS-EPRINT",
                tr(
                    "Mẫu sẽ thay nội dung và khổ giấy đang có. Tiếp tục? (Hoàn tác được bằng Ctrl+Z)",
                    "The template replaces what is on the page and its size. Go on? (Ctrl+Z brings it back)",
                    "서식 파일이 현재 내용과 용지 크기를 바꿉니다. 계속할까요? (Ctrl+Z로 되돌릴 수 있음)",
                    lang=self._lang,
                ),
            )
            == QMessageBox.StandardButton.Yes
        )

    def _translate_frames(self, words: dict[str, str], *, lead: bool = False) -> None:
        """Put other words into the frames; with ``lead`` only the beginning of the text has to match."""
        for page in self._pub_doc.get("pages") or []:
            for fr in page.get("frames") or []:
                text = str(fr.get("text") or "")
                if text in words:
                    fr["text"] = words[text]
                elif lead:
                    for old, new in words.items():
                        if text.startswith(old):
                            fr["text"] = new + text[len(old) :]
        self._on_mutated()

    def _own_words(self) -> dict[str, str]:
        column = {"vi": 0, "ko": 1}.get(self._lang)
        return {} if column is None else {en: other[column] for en, other in _WORDS.items()}

    def _cards_form(self) -> None:
        l = self._lang
        got = self._form(
            ("Danh thiếp (10 cái trên một tờ A4)", "Business Cards (10 on one A4)", "명함 (A4 한 장에 10장)"),
            [
                Field("full_name", tr("Họ tên:", "Name:", "이름:", lang=l)),
                Field("job_title", tr("Chức vụ:", "Job title:", "직책:", lang=l)),
                Field("company", tr("Công ty:", "Company:", "회사:", lang=l)),
                Field("phone", tr("Điện thoại:", "Phone:", "전화:", lang=l)),
                Field("email", "Email:"),
                Field("website", tr("Trang web:", "Website:", "웹사이트:", lang=l)),
                Field("accent_hex", tr("Màu:", "Color:", "색:", lang=l), "#185ABD", kind="color"),
            ],
        )
        if not got or not self._may_replace_page():
            return
        contact = [(tr("ĐT", "Tel", "전화", lang=l), got["phone"]), ("Email", got["email"]), ("Web", got["website"])]
        made = "\n".join(f"{name}: {value}" for name, value in contact if value)
        self.generate_business_card_sheet_template(**{k: v or " " for k, v in got.items()})
        for page in self._pub_doc["pages"]:
            for fr in page["frames"]:
                if str(fr.get("text") or "").startswith("Tel:"):
                    fr["text"] = made
        self._on_mutated()

    def _invoice_form(self) -> None:
        l = self._lang
        today = _dt.date.today()
        got = self._form(
            ("Hóa đơn", "Invoice", "송장"),
            [
                Field("company", tr("Bên bán:", "Seller:", "판매자:", lang=l)),
                Field("details", tr("Địa chỉ, mã số thuế bên bán:", "Seller's address, tax number:", "판매자 주소, 사업자번호:", lang=l), kind="lines"),
                Field("client", tr("Khách hàng:", "Customer:", "고객:", lang=l)),
                Field("no", tr("Số hóa đơn:", "Invoice number:", "송장 번호:", lang=l), f"{today:%Y}-0001"),
                Field("items", tr("Hàng (tên; số lượng; đơn giá):", "Items (name; quantity; price):", "항목 (이름; 수량; 단가):", lang=l), tr("Tên hàng 1; 1; 100000\nTên hàng 2; 2; 50000", "Item 1; 1; 100\nItem 2; 2; 50", "항목 1; 1; 10000\n항목 2; 2; 5000", lang=l), kind="lines"),
                Field("tax", tr("Thuế:", "Tax:", "세금:", lang=l), 10.0, 0, 50, " %"),
                Field("money", tr("Đơn vị tiền:", "Currency:", "통화:", lang=l), tr("đ", "$", "₩", lang=l)),
            ],
            ("Mỗi dòng một món, nhiều nhất 10 món.", "One item per line, 10 at most.", "한 줄에 한 항목, 최대 10개."),
        )
        if not got:
            return
        items = parse_items(got["items"])
        if not items:
            self._say("Chưa có món hàng nào.", "There are no items.", "항목이 없습니다.")
            return
        if not self._may_replace_page():
            return
        self.generate_invoice_receipt_template(invoice_no=got["no"], company=got["company"] or " ", client=got["client"] or " ", items=items, tax_rate_pct=got["tax"])
        words = self._own_words()
        unit, whole = got["money"], all(float(i["unit_price"]).is_integer() for i in items) and l != "en"
        for page in self._pub_doc["pages"]:
            for fr in page["frames"]:
                text = str(fr.get("text") or "")
                if text in words:
                    fr["text"] = words[text]
                elif text.startswith("Enterprise Productivity"):
                    fr["text"] = ""
                elif text.startswith("No: "):
                    fr["text"] = tr(f"Số: {got['no']}\nNgày: {today:%d/%m/%Y}", f"No: {got['no']}\nDate: {today:%Y-%m-%d}", f"번호: {got['no']}\n날짜: {today:%Y-%m-%d}", lang=l)
                elif text.startswith("ISSUED BY"):
                    fr["text"] = "\n".join(s for s in (tr("BÊN BÁN", "ISSUED BY", "판매자", lang=l), got["company"], got["details"].strip()) if s)
                elif text.startswith("BILL TO"):
                    fr["text"] = f"{tr('KHÁCH HÀNG', 'BILL TO', '고객', lang=l)}\n{got['client']}"
                elif text.startswith("PAYMENT NOTES"):
                    fr["text"] = tr(f"GHI CHÚ THANH TOÁN\nNội dung chuyển khoản: {got['no']}", f"PAYMENT NOTES\nReference: {got['no']}", f"결제 안내\n참조: {got['no']}", lang=l)
                elif text.startswith("Tax ("):
                    fr["text"] = tr(f"Thuế ({got['tax']:g}%):", f"Tax ({got['tax']:g}%):", f"세금 ({got['tax']:g}%):", lang=l)
                elif text.startswith("$"):
                    fr["text"] = money(float(text[1:].replace(",", "")), unit, l, whole=whole)
                elif "Official Commercial Invoice" in text:
                    fr["text"] = got["company"]
        self._on_mutated()

    def _certificate_form(self) -> None:
        l = self._lang
        today = _dt.date.today()
        got = self._form(
            ("Giấy khen", "Certificate", "상장"),
            [
                Field("title", tr("Tên giấy:", "Title:", "제목:", lang=l), tr("GIẤY KHEN", "Certificate of Excellence", "상장", lang=l)),
                Field("org", tr("Đơn vị trao:", "Given by:", "수여 기관:", lang=l)),
                Field("name", tr("Người nhận:", "Given to:", "받는 사람:", lang=l)),
                Field("why", tr("Lý do:", "Reason:", "사유:", lang=l), kind="lines"),
                Field("signer", tr("Người ký:", "Signed by:", "서명자:", lang=l)),
                Field("accent", tr("Màu:", "Color:", "색:", lang=l), "#185ABD", kind="color"),
            ],
        )
        if not got or not self._may_replace_page():
            return
        self.generate_certificate_or_calendar_template("certificate", title=got["title"] or " ", recipient=got["name"] or " ", accent_hex=got["accent"])
        words = self._own_words()
        rule = "________________________\n"
        for page in self._pub_doc["pages"]:
            for fr in page["frames"]:
                text = str(fr.get("text") or "")
                if text in words:
                    fr["text"] = words[text]
                elif text.startswith("HMS-OFFICE"):
                    fr["text"] = got["org"]
                elif text.startswith("In recognition"):
                    fr["text"] = got["why"]
                elif text.startswith("VERIFIED"):
                    fr["text"] = str(today.year)
                elif text.startswith(rule + "Director"):
                    fr["text"] = rule + got["signer"]
                elif text.startswith(rule + "Issued"):
                    fr["text"] = rule + tr(f"Ngày {today:%d/%m/%Y}", f"{today:%Y-%m-%d}", f"{today:%Y-%m-%d}", lang=l)
        self._on_mutated()

    def _calendar_form(self) -> None:
        l = self._lang
        today = _dt.date.today()
        got = self._form(
            ("Lịch tháng", "Month Calendar", "월간 달력"),
            [
                Field("month", tr("Tháng:", "Month:", "월:", lang=l), today.month, 1, 12),
                Field("year", tr("Năm:", "Year:", "연도:", lang=l), today.year, 1900, 2200),
                Field("title", tr("Dòng chữ thêm:", "Extra heading:", "추가 제목:", lang=l)),
                Field("accent", tr("Màu:", "Color:", "색:", lang=l), "#185ABD", kind="color"),
            ],
        )
        if not got or not self._may_replace_page():
            return
        self.generate_certificate_or_calendar_template("calendar", title="@@", year=got["year"], month=got["month"], accent_hex=got["accent"])
        words = self._own_words()
        month = _dt.date(got["year"], got["month"], 1)
        name = tr(f"THÁNG {month.month} NĂM {month.year}", f"{month:%B %Y}".upper(), f"{month.year}년 {month.month}월", lang=l)
        for page in self._pub_doc["pages"]:
            for fr in page["frames"]:
                text = str(fr.get("text") or "")
                if text.endswith("@@"):
                    fr["text"] = f"{name}  -  {got['title']}" if got["title"] else name
                elif text in words:
                    fr["text"] = words[text]
        self._on_mutated()

    def _tickets_form(self) -> None:
        l = self._lang
        got = self._form(
            ("Vé đánh số", "Numbered Tickets", "번호 티켓"),
            [
                Field("title", tr("Tên sự kiện:", "Event:", "행사:", lang=l), tr("VÉ VÀO CỬA", "ADMISSION TICKET", "입장권", lang=l)),
                Field("subtitle", tr("Dòng dưới:", "Second line:", "둘째 줄:", lang=l)),
                Field("prefix", tr("Chữ trước số:", "Before the number:", "번호 앞 문자:", lang=l)),
                Field("start_num", tr("Số đầu tiên:", "First number:", "시작 번호:", lang=l), 1, 0, 999999),
                Field("count", tr("Số lượng vé:", "How many:", "수량:", lang=l), 8, 1, 500),
                Field("accent_hex", tr("Màu:", "Color:", "색:", lang=l), "#0F766E", kind="color"),
            ],
            ("8 vé trên một trang; các trang được thêm vào cuối.", "8 tickets on a page; the pages are added at the end.", "한 페이지에 8장, 페이지는 끝에 추가됩니다."),
        )
        if got:
            made = self.generate_numbered_ticket_sheet(**{**got, "subtitle": got["subtitle"] or " "})
            self._tell(f"Đã tạo {made['created_tickets']} vé", f"{made['created_tickets']} tickets made", f"티켓 {made['created_tickets']}장 생성됨")

    # Mailings

    def _choose_table(self) -> tuple[str, list[dict[str, str]]] | None:
        l = self._lang
        p, _ = QFileDialog.getOpenFileName(
            self,
            tr("Chọn bảng dữ liệu", "Choose the Data Table", "데이터 표 선택", lang=l),
            "",
            tr("Bảng tính (*.xlsx *.csv)", "Spreadsheets (*.xlsx *.csv)", "스프레드시트 (*.xlsx *.csv)", lang=l),
        )
        if not p:
            return None
        try:
            rows = read_records(Path(p))
        except Exception as exc:
            QMessageBox.warning(self, "HMS-EPRINT", tr(f"Không đọc được tệp: {exc}", f"The file could not be read: {exc}", f"파일을 읽을 수 없습니다: {exc}", lang=l))
            return None
        if not rows:
            self._say("Bảng không có dòng dữ liệu nào.", "The table has no rows.", "표에 데이터 행이 없습니다.")
            return None
        return Path(p).stem, rows

    def _merge_load(self) -> None:
        if self._read_only or (table := self._choose_table()) is None:
            return
        name, rows = table
        fields = self.bind_catalog_merge_data(name, rows)["fields"]
        self._tell(f"Đã nạp {len(rows)} dòng: {', '.join(fields[:6])}", f"{len(rows)} rows loaded: {', '.join(fields[:6])}", f"{len(rows)}행 로드됨: {', '.join(fields[:6])}")

    def _merge_fields(self) -> list[str]:
        fields = list((self._pub_doc.get("merge_schema") or {}).get("fields") or [])
        if not fields:
            self._say("Hãy nạp dữ liệu Excel hoặc CSV trước.", "Load the Excel or CSV data first.", "먼저 Excel 또는 CSV 데이터를 로드하세요.")
        return fields

    def _merge_field(self) -> None:
        if self._read_only or not (fields := self._merge_fields()):
            return
        l = self._lang
        name, chosen = QInputDialog.getItem(self, tr("Chèn trường", "Insert Field", "필드 삽입", lang=l), tr("Trường:", "Field:", "필드:", lang=l), fields, 0, False)
        if not chosen:
            return
        fr = self._selected_frame
        if fr is None or str(fr.get("kind") or "text") != "text":
            self._on_command("pub.add_text")
            fr = self._selected_frame
            fr["text"] = ""
        self._push_undo_snapshot()
        text = str(fr.get("text") or "")
        fr["text"] = f"{text}{' ' if text and not text[-1].isspace() else ''}{{{{{name}}}}}"
        self._on_frame_selected(fr)
        self._on_mutated()

    def _merge_pages(self) -> None:
        if self._read_only or not self._merge_fields():
            return
        pages = self._pub_doc.get("pages") or []
        if not any("{{" in str(fr.get("text") or "") for fr in pages[self._page_idx].get("frames") or []):
            self._say("Trang này chưa có trường nào để trộn. Hãy chèn trường trước.", "This page has no fields to fill. Insert fields first.", "이 페이지에 병합할 필드가 없습니다. 먼저 필드를 삽입하세요.")
            return
        n = self.generate_catalog_merged_pages(template_page_idx=self._page_idx)
        self._say(f"Đã thêm {n} trang vào cuối ấn phẩm, mỗi dòng dữ liệu một trang.", f"{n} pages were added at the end, one for each row.", f"행마다 한 페이지씩 {n}페이지를 끝에 추가했습니다.")

    def _labels_from_table(self) -> None:
        if self._read_only or (table := self._choose_table()) is None:
            return
        l = self._lang
        _name, rows = table
        names = list(rows[0])
        none = ("", tr("(không)", "(none)", "(없음)", lang=l))
        options = [none, *((n, n) for n in names)]
        got = self._form(
            ("Nhãn địa chỉ (21 nhãn trên một tờ A4)", "Address Labels (21 on one A4)", "주소 레이블 (A4 한 장에 21개)"),
            [Field(f"l{i}", tr(f"Dòng {i + 1}:", f"Line {i + 1}:", f"{i + 1}째 줄:", lang=l), names[i] if i < len(names) else "", options=options) for i in range(4)],
        )
        columns = [got[f"l{i}"] for i in range(4) if got[f"l{i}"]] if got else []
        if columns:
            pages = self.make_label_pages([[row.get(c, "") for c in columns] for row in rows])
            self._tell(f"Đã tạo {len(rows)} nhãn trên {pages} trang", f"{len(rows)} labels on {pages} page(s)", f"{pages}페이지에 레이블 {len(rows)}개 생성됨")

    def make_label_pages(self, labels: list[list[str]], *, cols: int = 3, rows: int = 7) -> int:
        """Add as many pages as the labels need; the first line of each is bold."""
        if self._read_only or not labels:
            return 0
        self._push_undo_snapshot()
        width, height = float(self._pub_doc["width_mm"]), float(self._pub_doc["height_mm"])
        edge, gap, per_page = 8.0, 3.0, cols * rows
        w, h = (width - 2 * edge - (cols - 1) * gap) / cols, (height - 2 * edge - (rows - 1) * gap) / rows
        pages = self._pub_doc["pages"]
        count = 0
        for start in range(0, len(labels), per_page):
            count += 1
            frames: list[dict[str, Any]] = []
            for i, label in enumerate(labels[start : start + per_page]):
                x, y = edge + (i % cols) * (w + gap), edge + (i // cols) * (h + gap)
                place = {"x_mm": round(x, 2), "w_mm": round(w, 2), "font_family": "Segoe UI", "stroke_color": "", "fill_color": ""}
                key = f"lb_{count}_{i}"
                frames.append({**place, "id": f"{key}_a", "kind": "text", "y_mm": round(y, 2), "h_mm": 9.0, "text": label[0], "font_size_pt": 11.0, "bold": True})
                if len(label) > 1:
                    frames.append({**place, "id": f"{key}_b", "kind": "text", "y_mm": round(y + 9.0, 2), "h_mm": round(h - 9.0, 2), "text": "\n".join(s for s in label[1:] if s), "font_size_pt": 9.5})
            pages.append({"id": f"pg_labels_{len(pages) + 1}", "name": tr(f"Nhãn {count}", f"Labels {count}", f"레이블 {count}", lang=self._lang), "frames": frames})
        self._on_mutated()
        return count

    # The way to the print shop

    def _design_check(self) -> None:
        l = self._lang
        found = self.run_design_checker()
        if not found:
            self._say("Không thấy lỗi thiết kế nào.", "No design problems found.", "디자인 문제가 없습니다.")
            return
        what = {
            "outside_margin": tr("khung vượt ra ngoài lề", "frame outside the margins", "여백을 벗어난 프레임", lang=l),
            "empty_text_frame": tr("khung chữ trống", "empty text frame", "빈 텍스트 프레임", lang=l),
            "text_overflow": tr("chữ không vừa khung", "text does not fit its frame", "프레임에 넘치는 텍스트", lang=l),
            "frame_overlap": tr("hai khung đè lên nhau", "frames cover each other", "겹치는 프레임", lang=l),
            "unresolved_merge_token": tr("trường trộn chưa có dữ liệu", "merge field without data", "데이터가 없는 병합 필드", lang=l),
        }
        lines = [tr(f"Trang {i['page_index'] + 1}: ", f"Page {i['page_index'] + 1}: ", f"{i['page_index'] + 1}페이지: ", lang=l) + what.get(str(i["code"]), str(i["message"])) for i in found]
        fixable = [i for i in found if i.get("autofixable")]
        text = "\n".join(lines[:15]) + (f"\n… (+{len(lines) - 15})" if len(lines) > 15 else "")
        if not fixable or self._read_only:
            QMessageBox.information(self, "HMS-EPRINT", text)
            return
        ask = tr(f"\n\nTự sửa {len(fixable)} chỗ?", f"\n\nCorrect {len(fixable)} of them now?", f"\n\n{len(fixable)}개를 자동으로 고칠까요?", lang=l)
        if QMessageBox.question(self, "HMS-EPRINT", text + ask) == QMessageBox.StandardButton.Yes:
            done = sum(self.autofix_design_issue(i) for i in fixable)
            self._tell(f"Đã sửa {done} chỗ", f"{done} corrected", f"{done}개 수정됨")

    def _save_as(self, title: tuple[str, str, str], name: str, kind: str, write: Callable[[Path], object]) -> None:
        p, _ = QFileDialog.getSaveFileName(self, tr(*title, lang=self._lang), name, kind)
        if p:
            self._write_export(p, write)

    def _booklet(self) -> None:
        self._save_as(("PDF sách gấp đôi", "Booklet PDF", "소책자 PDF"), "Booklet.pdf", "PDF (*.pdf)", self.export_booklet_pdf)

    def _pack(self) -> None:
        self._save_as(("Gói gửi nhà in", "Pack and Go", "인쇄소용 패키지"), "Publication.zip", "ZIP (*.zip)", self.pack_and_go)

    def _all_png(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, tr("Thư mục để lưu ảnh các trang", "Folder for the Page Pictures", "페이지 그림을 저장할 폴더", lang=self._lang))
        if folder:
            self._write_export(folder, self.export_all_pages_png)


def parse_items(text: str) -> list[dict[str, Any]]:
    """Goods as "name; quantity; price", one on a line."""
    items: list[dict[str, Any]] = []
    for line in text.splitlines():
        name, *numbers = (part.strip() for part in line.split(";"))
        if not name:
            continue
        values = [_number(n) for n in numbers[:2]] + [1.0, 0.0][len(numbers[:2]) :]
        items.append({"description": name, "qty": max(1, int(values[0])), "unit_price": values[1]})
    return items[:10]


def _number(text: str) -> float:
    """1.200.000, 1,200,000 and 12,5 as people write them."""
    clean = text.replace(" ", "")
    for sign in ".,":
        if clean.count(sign) > 1 or (clean.count(sign) == 1 and len(clean.rsplit(sign, 1)[1]) == 3):
            clean = clean.replace(sign, "")
    try:
        return max(0.0, float(clean.replace(",", ".")))
    except ValueError:
        return 0.0


def money(value: float, unit: str, lang: str, *, whole: bool) -> str:
    text = f"{value:,.0f}" if whole and float(value).is_integer() else f"{value:,.2f}"
    if lang == "vi":
        text = text.replace(",", "\0").replace(".", ",").replace("\0", ".")
        return f"{text} {unit}".strip()
    return f"{unit}{text}"
