"""OneNote's ready-made pages, page lists, and tools for a whole notebook, each behind one button."""

from __future__ import annotations

from collections.abc import Callable
import datetime as _dt
from pathlib import Path
from typing import Any
import uuid

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QDialog, QFileDialog, QInputDialog, QLabel, QLineEdit, QListWidget, QListWidgetItem, QMessageBox, QPushButton, QVBoxLayout

from hms_office.common.forms import Field, ask_form
from hms_office.common.i18n import tr
from hms_office.common.printing import TextPages, sheet_layout, text_area
from hms_office.common.ribbon import RibbonCommandDef, RibbonGroupDef

T3 = tuple[str, str, str]


def _group(lang: str, title: T3, *commands: tuple[str, T3, str, bool]) -> RibbonGroupDef:
    return RibbonGroupDef(
        tr(*title, lang=lang),
        tuple(RibbonCommandDef(f"note.{key}", tr(*label, lang=lang), icon, large=large) for key, label, icon, large in commands),
    )


def review_group(lang: str) -> RibbonGroupDef:
    return _group(
        lang,
        ("Tìm & Xem lại", "Find & Review", "찾기 및 검토"),
        ("recent", ("Sửa gần đây", "Recent Edits", "최근 편집"), "recent", True),
        ("backlinks", ("Trang dẫn tới đây", "Linked From", "백링크"), "backlinks", False),
        ("replace_all", ("Thay trong cả sổ", "Replace in Notebook", "필기장 전체 바꾸기"), "replace", False),
    )


def pages_group(lang: str) -> RibbonGroupDef:
    return _group(
        lang,
        ("Trang dựng sẵn", "Ready-made Pages", "준비된 페이지"),
        ("daily", ("Nhật ký hôm nay", "Daily Journal", "오늘 일지"), "daily_journal", True),
        ("cornell", ("Ghi bài Cornell", "Cornell Notes", "코넬 노트"), "cornell", False),
        ("kanban", ("Bảng công việc", "Kanban Board", "칸반 보드"), "kanban", False),
        ("save_template", ("Lưu làm mẫu…", "Save as Template…", "서식으로 저장…"), "page_template", False),
    )


def notebook_group(lang: str) -> RibbonGroupDef:
    return _group(
        lang,
        ("Mục & Cả sổ", "Sections & Notebook", "섹션 및 필기장"),
        ("lock_section", ("Khóa mục", "Lock Section", "섹션 잠금"), "lock", False),
        ("move_page", ("Chuyển trang…", "Move Page…", "페이지 이동…"), "duplicate_page", False),
        ("merge_sections", ("Gộp mục…", "Merge Sections…", "섹션 병합…"), "merge_sections", False),
        ("book_pdf", ("Cả sổ ra PDF", "Notebook to PDF", "필기장 PDF"), "export_pdf", False),
        ("book_epub", ("Sách điện tử", "E-book (EPUB)", "전자책 (EPUB)"), "file_epub", False),
    )


class ONoteExtras:
    """Mixed into the window of HMS-ENOTE."""

    def _extra_actions(self) -> dict[str, Callable[[], object]]:
        return {
            "note.recent": self._recent_dialog,
            "note.backlinks": self._backlinks_dialog,
            "note.replace_all": self._replace_all_form,
            "note.daily": self._open_daily_page,
            "note.cornell": self._cornell_form,
            "note.kanban": self._kanban_form,
            "note.save_template": self._template_form,
            "note.lock_section": self._toggle_section_lock,
            "note.move_page": self._move_page_form,
            "note.merge_sections": self._merge_form,
            "note.book_pdf": self._notebook_to_pdf,
            "note.book_epub": self._notebook_to_epub,
        }

    def _t(self, vi: str, en: str, ko: str) -> str:
        return tr(vi, en, ko, lang=self._lang)

    def _say(self, vi: str, en: str, ko: str) -> None:
        QMessageBox.information(self, "HMS-ENOTE", self._t(vi, en, ko))

    def _writable(self) -> bool:
        """Tell why nothing can be added to the open section, if so."""
        if self._read_only:
            self._say("Sổ tay đang mở ở chế độ chỉ đọc.", "The notebook is read-only.", "필기장이 읽기 전용입니다.")
            return False
        if self.is_section_locked():
            self._say_section_is_locked()
            return False
        return True

    # Lists of pages

    def _pick_page(self, title: str, rows: list[tuple[str, int, int]], nothing: str) -> None:
        """Show pages as (text, section, page); opening one goes there."""
        dlg = QDialog(self)
        dlg.setWindowTitle(title)
        dlg.resize(520, 380)
        box = QVBoxLayout(dlg)
        if not rows:
            label = QLabel(nothing, dlg)
            label.setWordWrap(True)
            box.addWidget(label)
        listing = QListWidget(dlg)
        for text, si, pi in rows:
            item = QListWidgetItem(text)
            item.setData(Qt.ItemDataRole.UserRole, (si, pi))
            listing.addItem(item)
        listing.setCurrentRow(0)
        listing.itemDoubleClicked.connect(lambda _it: dlg.accept())
        box.addWidget(listing, 1)
        go = QPushButton(self._t("Mở trang", "Open Page", "페이지 열기"), dlg)
        go.setProperty("accent", True)
        go.setEnabled(bool(rows))
        go.clicked.connect(dlg.accept)
        box.addWidget(go)
        if dlg.exec() == QDialog.DialogCode.Accepted and (item := listing.currentItem()) is not None:
            self._go_to(*item.data(Qt.ItemDataRole.UserRole))

    def _go_to(self, section: int, page: int) -> None:
        self.canvas.take_open_cell()
        self._sec_idx, self._page_idx = section, page
        self._refresh_nav()

    def _recent_dialog(self) -> None:
        rows = [
            (f"{hit['modified_at'].replace('T', ' ')[:16]}   {hit['title']}   ({hit['section']})", hit["sec_idx"], hit["page_idx"])
            for hit in self.get_recent_edits(30)
            if not self.is_section_locked(hit["sec_idx"])
        ]
        self._pick_page(
            self._t("Trang sửa trong 30 ngày qua", "Pages Edited in the Last 30 Days", "최근 30일간 편집한 페이지"),
            rows,
            self._t("Chưa có trang nào được sửa trong 30 ngày qua.", "No pages were edited in the last 30 days.", "최근 30일간 편집한 페이지가 없습니다."),
        )

    def _backlinks_dialog(self) -> None:
        if self.is_section_locked():
            self._say_section_is_locked()
            return
        page = self._cur_page()
        name, uri = str(page.get("title") or "").strip().casefold(), f"/{page.get('id')}"
        rows = []
        for si, sec in enumerate(self._nb["sections"]):
            for pi, other in enumerate([] if self.is_section_locked(si) else sec.get("pages") or []):
                if other is page:
                    continue
                for blk in other.get("blocks") or []:
                    text = "\n".join([str(blk.get("title") or ""), str(blk.get("body") or ""), *(str(c) for row in blk.get("table_rows") or [] for c in row)])
                    link = str(blk.get("link_url") or "")
                    if (link.startswith("hms-note://") and link.endswith(uri)) or (name and f"[[{name}]]" in text.casefold()):
                        rows.append((f"{other.get('title', '')}   ({sec.get('title', '')})", si, pi))
                        break
        self._pick_page(
            self._t("Các trang dẫn tới trang này", "Pages That Link Here", "이 페이지로 연결된 페이지"),
            rows,
            self._t(
                f"Chưa trang nào dẫn tới đây. Ở trang khác, gõ [[{page.get('title', '')}]] để tạo liên kết.",
                f"No page links here yet. Type [[{page.get('title', '')}]] on another page to make a link.",
                f"연결된 페이지가 없습니다. 다른 페이지에 [[{page.get('title', '')}]]을 입력하세요.",
            ),
        )

    def _replace_all_form(self) -> None:
        if self._read_only:
            return
        got = ask_form(
            self,
            self._t("Tìm và thay trong cả sổ tay", "Replace in the Whole Notebook", "필기장 전체 바꾸기"),
            [
                Field("find", self._t("Tìm:", "Find:", "찾기:")),
                Field("put", self._t("Thay bằng:", "Replace with:", "바꿀 내용:")),
                Field("case", self._t("Phân biệt chữ HOA và chữ thường", "Match case", "대/소문자 구분"), False),
            ],
            lang=self._lang,
            note=self._t("Trang và mục đang khóa được giữ nguyên. Ctrl+Z để hoàn tác.", "Locked pages and sections are left alone. Ctrl+Z takes it back.", "잠긴 페이지와 섹션은 변경되지 않습니다. Ctrl+Z로 취소합니다."),
        )
        if not got or not got["find"]:
            return
        self.canvas.take_open_cell()
        done = self.find_and_replace_notebook(got["find"], got["put"], case_sensitive=got["case"])
        n, pages = done["replacements"], done["pages_touched"]
        self._say(f"Đã thay {n} chỗ trên {pages} trang.", f"Replaced {n} times on {pages} pages.", f"{pages}개 페이지에서 {n}개를 바꿨습니다.")

    # Ready-made pages

    def _new_page(self, title: str, notes: list[tuple[float, float, float, str, str, str]], **more: Any) -> dict[str, Any]:
        """Add a page with notes given as (x, y, width, title, text, colour) to the open section."""
        page = {
            "id": uuid.uuid4().hex[:8],
            "title": title,
            "created_at": _dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
            "level": 0,
            "blocks": [{"id": uuid.uuid4().hex[:8], "x": x, "y": y, "w": w, "title": head, "body": body, "bg_color": color} for x, y, w, head, body, color in notes],
            "ink_strokes": [],
            **more,
        }
        pages = self._cur_section().setdefault("pages", [])
        pages.append(page)
        self._page_idx = len(pages) - 1
        return page

    def _open_daily_page(self) -> None:
        today = _dt.date.today()
        for si, sec in enumerate(self._nb["sections"]):
            for pi, page in enumerate(sec.get("pages") or []):
                if page.get("journal_date") == today.isoformat() and not self.is_section_locked(si):
                    self._go_to(si, pi)
                    return
        if self._read_only:
            self._writable()
            return
        self.canvas.take_open_cell()
        self._push_nb_undo()
        sections = self._nb["sections"]
        at = next((i for i, s in enumerate(sections) if s.get("journal") and not self.is_section_locked(i)), -1)
        if at < 0:
            sections.append({"id": uuid.uuid4().hex[:6], "title": self._t("Nhật ký", "Journal", "일지"), "color": "#0F766E", "pages": [], "journal": True})
            at = len(sections) - 1
        self._sec_idx = at
        days = ("Thứ Hai", "Thứ Ba", "Thứ Tư", "Thứ Năm", "Thứ Sáu", "Thứ Bảy", "Chủ nhật")
        names = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
        title = self._t(f"{days[today.weekday()]}, {today:%d/%m/%Y}", f"{names[today.weekday()]}, {today.isoformat()}", f"{today:%Y-%m-%d} ({'월화수목금토일'[today.weekday()]})")
        self._new_page(
            title,
            [
                (36, 24, 420, self._t("Việc quan trọng hôm nay", "Today's Priorities", "오늘의 중요한 일"), "☐ \n☐ \n☐ ", "#FEF3C7"),
                (36, 184, 420, self._t("Ghi chép trong ngày", "Notes", "메모"), "• ", ""),
                (36, 344, 420, self._t("Nhìn lại cuối ngày", "End of the Day", "하루 돌아보기"), self._t("• Làm được:\n• Để lại ngày mai:", "• Done:\n• For tomorrow:", "• 완료:\n• 내일 할 일:"), "#DCFCE7"),
            ],
            journal_date=today.isoformat(),
        )
        self._refresh_nav()
        self._on_mutated()

    def _cornell_form(self) -> None:
        if not self._writable():
            return
        got = ask_form(self, self._t("Trang ghi bài Cornell", "Cornell Notes", "코넬 노트"), [Field("topic", self._t("Bài học / chủ đề:", "Topic:", "주제:"))], lang=self._lang)
        if got is None:
            return
        self._push_nb_undo()
        self._new_page(
            got["topic"] or self._t("Ghi bài Cornell", "Cornell Notes", "코넬 노트"),
            [
                (36, 24, 320, self._t("Câu hỏi & Từ khóa", "Cues & Questions", "질문 및 키워드"), "• ", "#FEF3C7"),
                (376, 24, 500, self._t("Nội dung bài", "Notes", "노트"), "• ", ""),
                (36, 344, 840, self._t("Tóm tắt", "Summary", "요약"), "", "#DBEAFE"),
            ],
        )
        self._refresh_nav()
        self._on_mutated()

    def _kanban_form(self) -> None:
        if not self._writable():
            return
        got = ask_form(
            self,
            self._t("Bảng công việc", "Kanban Board", "칸반 보드"),
            [
                Field("title", self._t("Tên bảng:", "Title:", "제목:"), self._t("Bảng công việc", "Task Board", "작업 보드")),
                Field("columns", self._t("Các cột (mỗi dòng một cột):", "Columns (one per line):", "열 (한 줄에 하나):"), self._t("Cần làm\nĐang làm\nĐã xong", "To Do\nDoing\nDone", "할 일\n진행 중\n완료"), kind="lines"),
            ],
            lang=self._lang,
        )
        columns = [c.strip() for c in (got or {}).get("columns", "").splitlines() if c.strip()][:8]
        if not got or not columns:
            return
        colors = ("#FEF3C7", "#DBEAFE", "#DCFCE7", "#FAE8FF")
        self._push_nb_undo()
        self._new_page(
            got["title"] or self._t("Bảng công việc", "Task Board", "작업 보드"),
            [(36 + i * 330, 24, 310, name, "☐ ", colors[i % 4]) for i, name in enumerate(columns)],
        )
        self._refresh_nav()
        self._on_mutated()

    def _template_form(self) -> None:
        if not self._writable():
            return
        self.canvas.take_open_cell()
        got = ask_form(
            self,
            self._t("Lưu trang này làm mẫu", "Save This Page as a Template", "이 페이지를 서식으로 저장"),
            [Field("name", self._t("Tên mẫu:", "Name:", "이름:"), str(self._cur_page().get("title") or ""))],
            lang=self._lang,
            note=self._t("Mẫu nằm trong sổ tay này. Dùng lại ở nút Mẫu trang.", "The template is kept in this notebook. Find it under Templates.", "서식은 이 필기장에 저장되며 페이지 서식에서 사용할 수 있습니다."),
        )
        if got and got["name"]:
            self.save_custom_page_template(got["name"])
            self.status_left.setText(self._t(f"Đã lưu mẫu trang: {got['name']}", f"Template saved: {got['name']}", f"서식 저장됨: {got['name']}"))

    # Sections and the whole notebook

    def _toggle_section_lock(self) -> None:
        if self._read_only:
            return
        at = self._sec_idx
        if self.is_section_locked(at):
            word, ok = QInputDialog.getText(self, "HMS-ENOTE", self._t("Nhập mật khẩu mở khóa mục:", "Enter section password:", "섹션 암호 입력:"), QLineEdit.EchoMode.Password)
            if ok and not self.unlock_section(word, sec_idx=at):
                QMessageBox.warning(self, "HMS-ENOTE", self._t("Sai mật khẩu!", "Incorrect password!", "암호가 일치하지 않습니다!"))
            return
        self.canvas.take_open_cell()
        if str(self._cur_section().get("id") or "") in self._section_keys:
            self.lock_open_section(at)
        elif word := self._ask_new_password():
            self.set_section_password(word, sec_idx=at)

    def _other_sections(self) -> list[tuple[int, str]]:
        return [(i, str(s.get("title") or "")) for i, s in enumerate(self._nb["sections"]) if i != self._sec_idx and not self.is_section_locked(i)]

    def _choose_section(self, title: T3, label: T3, note: T3) -> int | None:
        if not self._writable():
            return None
        others = self._other_sections()
        if not others:
            self._say("Sổ tay chưa có mục nào khác đang mở khóa.", "There is no other unlocked section.", "잠금 해제된 다른 섹션이 없습니다.")
            return None
        self.canvas.take_open_cell()
        got = ask_form(self, self._t(*title), [Field("to", self._t(*label), others[0][0], options=others)], lang=self._lang, note=self._t(*note))
        return None if got is None else int(got["to"])

    def _move_page_form(self) -> None:
        to = self._choose_section(
            ("Chuyển trang", "Move Page", "페이지 이동"),
            ("Chuyển sang mục:", "To section:", "대상 섹션:"),
            ("Các trang con đi theo trang chính.", "Subpages go along with their page.", "하위 페이지도 함께 이동합니다."),
        )
        if to is not None:
            self.move_page_to_section(to)

    def _merge_form(self) -> None:
        name = str(self._cur_section().get("title") or "")
        to = self._choose_section(
            ("Gộp mục", "Merge Sections", "섹션 병합"),
            ("Gộp vào mục:", "Merge into:", "병합할 섹션:"),
            (f"Mọi trang của mục “{name}” chuyển sang mục đã chọn, rồi mục này được bỏ đi.", f"All pages of “{name}” move to the chosen section, and “{name}” is removed.", f"“{name}”의 모든 페이지가 이동하고 섹션은 제거됩니다."),
        )
        if to is not None:
            self.merge_sections(self._sec_idx, to)

    def _export(self, kind: str, filter_: str, write: Callable[[Path], object]) -> None:
        locked = any(self.is_section_locked(i) for i in range(len(self._nb["sections"])))
        path, _ = QFileDialog.getSaveFileName(self, self._t("Xuất cả sổ tay", "Export the Notebook", "필기장 내보내기"), f"{self._nb.get('title') or 'HMS-ENOTE'}.{kind}", filter_)
        if self._write_export(path, write) is None:
            return
        left = self._t(" Các mục đang khóa không được xuất.", " Locked sections were left out.", " 잠긴 섹션은 제외되었습니다.") if locked else ""
        self.status_left.setText(self._t(f"Đã xuất: {Path(path).name}.", f"Exported: {Path(path).name}.", f"내보냄: {Path(path).name}.") + left)

    def _notebook_to_pdf(self) -> None:
        self._export("pdf", "PDF (*.pdf)", lambda path: self.write_pages_pdf(path, pages=self._notebook_pages()))

    def _notebook_pages(self) -> TextPages:
        layout = sheet_layout("A4", False)
        pages = [p for i, s in enumerate(self._nb["sections"]) if not self.is_section_locked(i) for p in s.get("pages") or []]
        return TextPages(layout, self._print_text(text_area(layout), pages or [self._cur_page()]))

    def _notebook_to_epub(self) -> None:
        self._export("epub", "EPUB (*.epub)", lambda path: self.export_notebook_epub(path, author=str(self._cur_page().get("author") or "HMS-ENOTE")))
