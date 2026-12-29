"""HMS-OFICE Suite Hub window launching all 7 productivity apps & opening recent documents."""

from __future__ import annotations

import os
from pathlib import Path
import subprocess
import sys

from PySide6.QtCore import QPoint, QSize, Qt, QUrl
from PySide6.QtGui import QDesktopServices, QDragEnterEvent, QDropEvent, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)
import unicodedata

from hms_office.branding import (
    APP_SPECS,
    AppBrandSpec,
    app_replaces_label,
    app_tagline,
    clear_suite_recent_files,
    load_suite_recent_files,
    remove_suite_recent_file,
    resolve_app_for_extension,
    resolve_launch_command,
    toggle_suite_recent_pin,
)
from hms_office.common.base_window import OfficeAppMainWindow
from hms_office.common.i18n import get_suite_language, tr
from hms_office.common.icons import load_app_icon, load_branding_pixmap
from hms_office.common.ribbon import RibbonCommandDef, RibbonGroupDef, RibbonTabDef
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.common.theme import OfficeThemePalette, ui_font


class HubMainWindow(OfficeAppMainWindow):
    """Unified HMS-ESUITE Hub launcher for all 7 applications."""

    def __init__(self, runtime_paths: SuiteRuntimePaths | None = None) -> None:
        self._paths_pre = runtime_paths
        lang = get_suite_language(runtime_paths)
        tabs, qat = self.build_ribbon_defs(lang)
        super().__init__("esuite", tabs, qat_commands=qat, runtime_paths=runtime_paths, support_lan=False)
        self.ribbon.command_triggered.connect(self._on_ribbon_cmd)
        self._cards: list[tuple[QFrame, AppBrandSpec]] = []
        self._card_widgets: dict[str, tuple[QLabel, QLabel, QPushButton]] = {}
        self._build_hub_ui()
        # The hub starts the other programs and has no document that could be made, saved or printed
        self.backstage.hide_sections("new", "save", "save_as", "print")
        for shortcut in (self._shortcut_new, self._shortcut_save, self._shortcut_save_as, self._shortcut_print):
            shortcut.setEnabled(False)

    def save_document(self) -> bool:
        return False

    def save_document_as(self) -> bool:
        return False

    def export_pdf_dialog(self) -> None:
        pass

    def print_document(self) -> None:
        pass

    def prompt_open_file(self) -> None:
        self.open_any_file_dialog()

    def open_document_path(self, path_str: str | Path) -> None:
        """Files open in the program they belong to."""
        path = Path(path_str)
        if not path.is_file():
            QMessageBox.warning(
                self,
                "HMS-ESUITE",
                tr(f"Không tìm thấy tệp:\n{path}", f"File not found:\n{path}", f"파일을 찾을 수 없습니다:\n{path}", lang=self._lang),
            )
            return
        self._open_with_matching_app(str(path))
        self.close_backstage()

    def build_ribbon_defs(self, lang: str) -> tuple[tuple[RibbonTabDef, ...], tuple[RibbonCommandDef, ...]]:
        tabs = (
            RibbonTabDef(
                "home",
                tr("Trang chủ", "Home", "홈", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Bộ ứng dụng HMS-ESUITE", "HMS-ESUITE Apps", "HMS-ESUITE 앱", lang=lang),
                        (
                            RibbonCommandDef("hub.edoc", "HMS-EDOC", "app:edoc", tr("Soạn thảo văn bản", "Word Processor", "문서 작성", lang=lang), large=True),
                            RibbonCommandDef("hub.ecell", "HMS-ECELL", "app:ecell", tr("Bảng tính Excel", "Spreadsheet", "스프레드시트", lang=lang), large=True),
                            RibbonCommandDef("hub.eshow", "HMS-ESHOW", "app:eshow", tr("Trình chiếu Slide", "Presentation", "프레젠테이션", lang=lang), large=True),
                            RibbonCommandDef("hub.email", "HMS-EMAIL", "app:email", tr("Email & Lịch", "Mail & Calendar", "메일 및 일정", lang=lang), large=True),
                            RibbonCommandDef("hub.edata", "HMS-EDATA", "app:edata", tr("Cơ sở dữ liệu", "Database", "데이터베이스", lang=lang), large=True),
                            RibbonCommandDef("hub.eprint", "HMS-EPRINT", "app:eprint", tr("Chế bản & In ấn", "Desktop Publishing", "출판 및 인쇄", lang=lang), large=True),
                            RibbonCommandDef("hub.enote", "HMS-ENOTE", "app:enote", tr("Sổ tay Ghi chú", "Notebooks", "노트 필기", lang=lang), large=True),
                            RibbonCommandDef("hub.epdf", "HMS-EPDF", "app:epdf", tr("Đọc & Sửa PDF", "PDF Reader & Editor", "PDF 뷰어 및 편집", lang=lang), large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Tệp & Hệ thống", "Files & System", "파일 및 시스템", lang=lang),
                        (
                            RibbonCommandDef("hub.open_any", tr("Mở tệp bất kỳ...", "Open File...", "파일 열기...", lang=lang), "open", tr("Tự nhận diện app theo đuôi file", "Auto-detect app by extension", "확장자로 앱 자동 선택", lang=lang), large=True),
                        ),
                    ),
                ),
            ),
        )
        return tabs, ()

    def _build_hub_ui(self) -> None:
        scroll = QScrollArea(self.content_host)
        self._hub_scroll = scroll
        scroll.setObjectName("HubScroll")
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        body = QWidget()
        self._hub_body = body
        body.setObjectName("HubBody")
        vl = QVBoxLayout(body)
        vl.setContentsMargins(20, 14, 20, 18)
        vl.setSpacing(12)

        hero = QLabel(body)
        pm = load_branding_pixmap("hms_esuite_hero.svg", 480, 96)
        if pm is not None:
            hero.setPixmap(pm)
        vl.addWidget(hero)

        hdr = QHBoxLayout()
        self._hub_title_lbl = QLabel(
            tr(
                "<b>Bộ Phần Mềm HMS-ESUITE</b> — Chọn ứng dụng hoặc mở tài liệu gần đây",
                "<b>HMS-ESUITE Apps</b> — Launch an application or open recent files",
                "<b>HMS-ESUITE 제품군</b> — 앱을 실행하거나 최근 문서를 여세요",
                lang=self._lang,
            )
        )
        self._hub_title_lbl.setFont(ui_font(11))
        self._hub_title_lbl.setWordWrap(True)
        hdr.addWidget(self._hub_title_lbl, 1)
        self.search_edit = QLineEdit(body)
        self.search_edit.setPlaceholderText(tr("Tìm ứng dụng hoặc tài liệu...", "Search apps or files...", "앱 또는 파일 검색...", lang=self._lang))
        self.search_edit.setFixedWidth(230)
        self.search_edit.textChanged.connect(self._filter_cards)
        hdr.addWidget(self.search_edit)
        vl.addLayout(hdr)

        grid = QGridLayout()
        grid.setSpacing(10)
        suite_apps = [s for s in APP_SPECS if s.key != "esuite"]
        ncols = 4 if len(suite_apps) >= 8 else 3
        for col in range(ncols):
            grid.setColumnStretch(col, 1)
        for idx, spec in enumerate(suite_apps):
            card = self._make_app_card(spec, body)
            self._cards.append((card, spec))
            grid.addWidget(card, idx // ncols, idx % ncols)
        vl.addLayout(grid)

        rec_hdr = QHBoxLayout()
        self._rec_lbl = QLabel(
            tr(
                "Tài liệu mở gần đây trong toàn bộ HMS-ESUITE",
                "Recent Documents Across HMS-ESUITE",
                "HMS-ESUITE 전체 최근 문서",
                lang=self._lang,
            )
        )
        self._rec_lbl.setFont(ui_font(11, bold=True))
        rec_hdr.addWidget(self._rec_lbl)
        rec_hdr.addStretch(1)
        self._clear_rec_btn = QPushButton(tr("Xóa lịch sử", "Clear Recent", "최근 기록 지우기", lang=self._lang))
        self._clear_rec_btn.clicked.connect(lambda: self.clear_recent_files(keep_pinned=True))
        rec_hdr.addWidget(self._clear_rec_btn)
        self._open_any_btn = QPushButton(tr("Mở tệp bằng ứng dụng phù hợp...", "Open file with matching app...", "연결된 앱으로 파일 열기...", lang=self._lang))
        self._open_any_btn.clicked.connect(self.open_any_file_dialog)
        rec_hdr.addWidget(self._open_any_btn)
        vl.addLayout(rec_hdr)

        self.suite_recent = QListWidget(body)
        self.suite_recent.setMinimumHeight(110)
        self.suite_recent.itemDoubleClicked.connect(self._open_recent_item)
        self.suite_recent.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.suite_recent.customContextMenuRequested.connect(self._show_recent_context_menu)
        self.refresh_suite_recent()
        vl.addWidget(self.suite_recent)

        scroll.setWidget(body)
        self.content_layout.addWidget(scroll, 1)
        self._search_shortcut = QShortcut(QKeySequence("Ctrl+F"), self)
        self._search_shortcut.activated.connect(self._focus_hub_search)
        self._apply_hub_theme_styles()

    def _focus_hub_search(self) -> None:
        self.search_edit.setFocus()
        self.search_edit.selectAll()

    @staticmethod
    def _fold_search_text(text: str) -> str:
        norm = unicodedata.normalize("NFKD", text.lower().replace("đ", "d"))
        return "".join(ch for ch in norm if not unicodedata.combining(ch))

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        md = event.mimeData()
        if md is not None and md.hasUrls():
            for url in md.urls():
                if url.isLocalFile() and resolve_app_for_extension(url.toLocalFile()) is not None:
                    event.acceptProposedAction()
                    return
        event.ignore()

    def dropEvent(self, event: QDropEvent) -> None:
        md = event.mimeData()
        if md is not None and md.hasUrls():
            for url in md.urls():
                if url.isLocalFile():
                    fp = str(Path(url.toLocalFile()))
                    spec = resolve_app_for_extension(fp)
                    if spec is not None:
                        self.launch_app(spec.key, fp)
                        event.acceptProposedAction()
                        return
        event.ignore()

    def _show_recent_context_menu(self, pos: QPoint) -> None:
        it = self.suite_recent.itemAt(pos)
        if it is None:
            return
        self.suite_recent.setCurrentItem(it)
        data = it.data(Qt.ItemDataRole.UserRole)
        if not (isinstance(data, tuple) and len(data) == 2):
            return
        app_k, fpath = str(data[0]), str(data[1])
        is_pinned = bool(it.data(Qt.ItemDataRole.UserRole + 1))
        l = self._lang
        menu = QMenu(self)
        act_open = menu.addAction(tr("Mở tài liệu", "Open Document", "문서 열기", lang=l))
        act_pin = menu.addAction(
            tr("Bỏ ghim khỏi đầu danh sách", "Unpin from Top", "상단 고정 해제", lang=l)
            if is_pinned
            else tr("Ghim lên đầu danh sách", "Pin to Top", "상단에 고정", lang=l)
        )
        act_dir = menu.addAction(tr("Mở thư mục chứa tệp", "Open Containing Folder", "포함된 폴더 열기", lang=l))
        menu.addSeparator()
        act_rem = menu.addAction(tr("Xóa khỏi danh sách gần đây", "Remove from Recent", "최근 목록에서 제거", lang=l))
        act_clr = menu.addAction(tr("Xóa lịch sử chưa ghim", "Clear Unpinned Recent", "고정되지 않은 기록 지우기", lang=l))
        chosen = menu.exec(self.suite_recent.mapToGlobal(pos))
        if chosen is act_open:
            self.launch_app(app_k, fpath)
        elif chosen is act_pin:
            self.toggle_pin_recent(fpath)
        elif chosen is act_dir:
            parent = Path(fpath).parent
            if parent.exists():
                QDesktopServices.openUrl(QUrl.fromLocalFile(str(parent)))
        elif chosen is act_rem:
            remove_suite_recent_file(fpath)
            self.refresh_suite_recent()
            self._filter_cards(self.search_edit.text())
        elif chosen is act_clr:
            self.clear_recent_files(keep_pinned=True)

    def _make_app_card(self, spec: AppBrandSpec, parent: QWidget) -> QFrame:
        card = QFrame(parent)
        card.setMinimumHeight(152)
        card.setFrameShape(QFrame.Shape.StyledPanel)
        card.setStyleSheet(
            f"QFrame {{ background: {self._palette.page_bg}; border: 1px solid {self._palette.control_border}; border-radius: 6px; border-left: 5px solid {spec.accent}; }}"
        )
        vl = QVBoxLayout(card)
        vl.setContentsMargins(12, 10, 12, 10)
        vl.setSpacing(6)
        top = QHBoxLayout()
        top.setSpacing(8)
        ico = QLabel(card)
        ico.setFixedSize(34, 34)
        ico.setStyleSheet("border: none;")
        ico.setPixmap(load_app_icon(spec.key).pixmap(QSize(32, 32)))
        top.addWidget(ico)
        name_lbl = QLabel(f"<b>{spec.name}</b><br><span style='font-size:8pt;color:{self._palette.text_subtle}'>{app_replaces_label(spec, self._lang)}</span>")
        name_lbl.setMinimumHeight(36)
        name_lbl.setStyleSheet(f"border: none; color: {self._palette.text_primary}; background: transparent;")
        top.addWidget(name_lbl, 1)
        vl.addLayout(top)

        desc = QLabel(app_tagline(spec, self._lang), card)
        desc.setWordWrap(True)
        desc.setFont(ui_font(8))
        desc.setStyleSheet(f"border: none; color: {self._palette.text_subtle}; background: transparent;")
        vl.addWidget(desc, 1)

        exts = "  ".join(spec.extensions[:4])
        ext_lbl = QLabel(exts, card)
        ext_lbl.setFont(ui_font(8))
        ext_lbl.setStyleSheet(f"border: none; color: {spec.accent}; font-weight: 600;")
        card.ext_label = ext_lbl
        vl.addWidget(ext_lbl)

        btn = QPushButton(tr(f"Mở {spec.name}", f"Open {spec.name}", f"{spec.name} 열기", lang=self._lang), card)
        btn.setStyleSheet(f"QPushButton {{ background: {spec.accent}; color: #FFFFFF; border: none; padding: 5px 10px; font-weight: 600; }} QPushButton:hover {{ background: {spec.accent_dark}; }}")
        btn.clicked.connect(lambda _c=False, k=spec.key: self.launch_app(k))
        vl.addWidget(btn)
        self._card_widgets[spec.key] = (name_lbl, desc, btn)
        return card

    def retranslate_workspace(self, lang: str) -> None:
        self._hub_title_lbl.setText(
            tr(
                "<b>Bộ Phần Mềm HMS-ESUITE</b> — Chọn ứng dụng hoặc mở tài liệu gần đây",
                "<b>HMS-ESUITE Apps</b> — Launch an application or open recent files",
                "<b>HMS-ESUITE 제품군</b> — 앱을 실행하거나 최근 문서를 여세요",
                lang=lang,
            )
        )
        self.search_edit.setPlaceholderText(tr("Tìm ứng dụng hoặc tài liệu...", "Search apps or files...", "앱 또는 파일 검색...", lang=lang))
        self._rec_lbl.setText(
            tr(
                "Tài liệu mở gần đây trong toàn bộ HMS-ESUITE",
                "Recent Documents Across HMS-ESUITE",
                "HMS-ESUITE 전체 최근 문서",
                lang=lang,
            )
        )
        if hasattr(self, "_clear_rec_btn"):
            self._clear_rec_btn.setText(tr("Xóa lịch sử", "Clear Recent", "최근 기록 지우기", lang=lang))
        self._open_any_btn.setText(tr("Mở tệp bằng ứng dụng phù hợp...", "Open file with matching app...", "연결된 앱으로 파일 열기...", lang=lang))
        for _card, spec in self._cards:
            w = self._card_widgets.get(spec.key)
            if w is not None:
                name_lbl, desc_lbl, btn = w
                name_lbl.setText(f"<b>{spec.name}</b><br><span style='font-size:8pt;color:{self._palette.text_subtle}'>{app_replaces_label(spec, lang)}</span>")
                desc_lbl.setText(app_tagline(spec, lang))
                btn.setText(tr(f"Mở {spec.name}", f"Open {spec.name}", f"{spec.name} 열기", lang=lang))

    def _filter_cards(self, query: str) -> None:
        q = self._fold_search_text(query.strip())
        for card, spec in self._cards:
            hay = self._fold_search_text(
                f"{spec.name} {spec.replaces_label} {app_replaces_label(spec, self._lang)} "
                f"{spec.tagline} {app_tagline(spec, self._lang)} {' '.join(spec.extensions)}"
            )
            card.setVisible((not q) or (q in hay))
        for i in range(self.suite_recent.count()):
            item = self.suite_recent.item(i)
            if item is not None:
                item.setHidden(bool(q) and (q not in self._fold_search_text(item.text())))

    def toggle_pin_recent(self, file_path: str) -> bool:
        """Pin or unpin a recent document in the Hub list (persisted in recent_suite.json)."""
        pinned = toggle_suite_recent_pin(file_path)
        self.refresh_suite_recent()
        self._filter_cards(self.search_edit.text())
        return pinned

    def clear_recent_files(self, *, keep_pinned: bool = True) -> int:
        """Clear unpinned (or all) recent documents from the Hub MRU list."""
        removed = clear_suite_recent_files(keep_pinned=keep_pinned)
        self.refresh_suite_recent()
        self._filter_cards(self.search_edit.text())
        self.status_left.setText(
            tr(
                f"Đã xóa {removed} mục lịch sử gần đây",
                f"Cleared {removed} recent item(s)",
                f"최근 항목 {removed}개 삭제됨",
                lang=self._lang,
            )
        )
        return removed

    def refresh_suite_recent(self) -> None:
        self.suite_recent.clear()
        for entry in load_suite_recent_files():
            app_k = str(entry.get("app", "esuite"))
            path = str(entry.get("path", ""))
            is_pinned = bool(entry.get("pinned"))
            pin_prefix = "📌 " if is_pinned else ""
            item = QListWidgetItem(f"{pin_prefix}[{app_k.upper()}]  {entry.get('title', path)}   —   {path}")
            if is_pinned:
                f = item.font()
                f.setBold(True)
                item.setFont(f)
            item.setData(Qt.ItemDataRole.UserRole, (app_k, path))
            item.setData(Qt.ItemDataRole.UserRole + 1, is_pinned)
            self.suite_recent.addItem(item)

    def _open_recent_item(self, item: QListWidgetItem) -> None:
        data = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(data, tuple) and len(data) == 2:
            self.launch_app(str(data[0]), str(data[1]))

    def _on_ribbon_cmd(self, cmd_id: str) -> None:
        if cmd_id == "hub.open_any":
            self.open_any_file_dialog()
        elif cmd_id.startswith("hub."):
            self.launch_app(cmd_id.split(".", 1)[1])

    def open_any_file_dialog(self) -> None:
        p, _ = QFileDialog.getOpenFileName(
            self,
            tr("Mở tệp HMS-ESUITE", "Open HMS-ESUITE File", "HMS-ESUITE 파일 열기", lang=self._lang),
            "",
            tr("Tất cả tệp (*.*)", "All Files (*.*)", "모든 파일 (*.*)", lang=self._lang),
        )
        if p:
            self._open_with_matching_app(p)

    def _open_with_matching_app(self, p: str) -> None:
        spec = resolve_app_for_extension(p)
        if spec is None:
            QMessageBox.information(
                self,
                "HMS-ESUITE",
                tr(
                    f"Không xác định được ứng dụng phù hợp cho đuôi tệp:\n{p}",
                    f"No matching HMS-ESUITE app found for file extension:\n{p}",
                    f"파일 확장자에 맞는 HMS-ESUITE 앱을 찾을 수 없습니다:\n{p}",
                    lang=self._lang,
                ),
            )
            return
        self.launch_app(spec.key, p)

    def launch_app(self, app_key: str, file_path: str | None = None) -> subprocess.Popen[bytes] | None:
        if app_key == "esuite" and file_path:  # lists written by older versions
            self._open_with_matching_app(file_path)
            return None
        argv, cwd = resolve_launch_command(app_key, file_path, lang=self._lang)
        self.status_left.setText(
            tr(
                f"Đang khởi chạy {app_key.upper()}...",
                f"Launching {app_key.upper()}...",
                f"{app_key.upper()} 실행 중...",
                lang=self._lang,
            )
        )
        flags = 0x00000008 if sys.platform == "win32" else 0
        env = dict(os.environ)
        env["HMS_ESUITE_LANG"] = self._lang
        try:
            proc = subprocess.Popen(argv, cwd=str(cwd) if cwd else None, env=env, creationflags=flags)
            return proc
        except OSError as exc:
            QMessageBox.warning(
                self,
                "HMS-ESUITE",
                tr(
                    f"Không khởi chạy được {app_key}: {exc}",
                    f"Failed to launch {app_key}: {exc}",
                    f"{app_key} 실행 실패: {exc}",
                    lang=self._lang,
                ),
            )
            return None

    def _apply_hub_theme_styles(self) -> None:
        pal = self._palette
        if hasattr(self, "_hub_scroll"):
            self._hub_scroll.setStyleSheet(f"QScrollArea#HubScroll {{ background: {pal.canvas_bg}; border: none; }}")
            self._hub_body.setStyleSheet(f"QWidget#HubBody {{ background: {pal.canvas_bg}; }}")
            self._hub_title_lbl.setStyleSheet(f"color: {pal.text_primary}; background: transparent;")
            self._rec_lbl.setStyleSheet(f"color: {pal.text_primary}; background: transparent;")
        if hasattr(self, "_cards"):
            for card, spec in self._cards:
                card.setStyleSheet(
                    f"QFrame {{ background: {pal.page_bg}; border: 1px solid {pal.control_border}; border-radius: 6px; border-left: 5px solid {spec.accent}; }}"
                )
                card.ext_label.setStyleSheet(
                    f"border: none; color: {pal.text_subtle if pal.is_dark else spec.accent}; font-weight: 600;"
                )
                w = self._card_widgets.get(spec.key)
                if w is not None:
                    name_lbl, desc_lbl, _btn = w
                    name_lbl.setStyleSheet(f"border: none; color: {pal.text_primary}; background: transparent;")
                    desc_lbl.setStyleSheet(f"border: none; color: {pal.text_subtle}; background: transparent;")
                    name_lbl.setText(f"<b>{spec.name}</b><br><span style='font-size:8pt;color:{pal.text_subtle}'>{app_replaces_label(spec, self._lang)}</span>")

    def apply_office_theme(self, theme_name: str) -> None:
        super().apply_office_theme(theme_name)
        self._apply_hub_theme_styles()
