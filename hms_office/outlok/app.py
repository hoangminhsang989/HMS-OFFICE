"""HMS-OUTLOK desktop PIM client (Mail, Calendar, Contacts, Tasks)."""

from __future__ import annotations

from collections.abc import Callable
import datetime as _dt
import html
import json
from pathlib import Path
from typing import Any
import unicodedata

from PySide6.QtCore import QEventLoop, QMimeData, QPoint, QSize, Qt, QTimer, QUrl
from PySide6.QtGui import QPageLayout, QColor, QDesktopServices, QFont, QImage, QKeySequence, QShortcut, QTextBlockFormat, QTextCharFormat, QTextCursor, QTextDocument, QTextListFormat
from PySide6.QtGui import Qt as GuiQt  # has the functions for rich text, the one of QtCore does not
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QCalendarWidget,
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
    QPlainTextEdit,
    QPushButton,
    QSpinBox,
    QSplitter,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QTextBrowser,
    QTextEdit,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from hms_office.common.base_window import OfficeAppMainWindow
from hms_office.common.i18n import get_suite_language, tr
from hms_office.common.icons import render_command_icon
from hms_office.common.printing import PrintPages, TablePages, TextPages
from hms_office.common.ribbon import RibbonCommandDef, RibbonGroupDef, RibbonTabDef
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.common.safe_files import explain_file_error
from hms_office.outlok import extras
from hms_office.outlok.extras import OutlokExtras
from hms_office.outlok.mime import file_name, reply_all_addresses, unique_file_names
from hms_office.outlok.store import OutlokStore


def _nothing(kind: int) -> object:
    """Stands for everything a mail wants to load. Without a picture Qt would open the address itself."""
    if kind == QTextDocument.ResourceType.ImageResource.value:
        image = QImage(1, 1, QImage.Format.Format_ARGB32)
        image.fill(Qt.GlobalColor.transparent)
        return image
    return ""


class _MailView(QTextBrowser):
    """Shows a mail and never loads files, network folders or web pictures it names."""

    def loadResource(self, kind: int, _name: QUrl) -> object:
        return _nothing(kind)


class _MailEdit(QTextEdit):
    """Mail being written, which may quote one that was received."""

    on_rich_paste: Callable[[], None] | None = None

    def loadResource(self, kind: int, _name: QUrl) -> object:
        return _nothing(kind)

    def insertFromMimeData(self, source: QMimeData) -> None:
        if source.hasHtml() and self.on_rich_paste is not None:
            self.on_rich_paste()
        super().insertFromMimeData(source)


class _MailDocument(QTextDocument):
    def loadResource(self, kind: int, _name: QUrl) -> object:
        return _nothing(kind)


def _html_to_text(source: str) -> str:
    doc = _MailDocument()
    doc.setHtml(source)
    return doc.toPlainText()


def _box_text(text: str) -> str:
    """Text from a mail or a server for a message box, which would show tags in it as HTML."""
    return GuiQt.convertFromPlainText(text) if GuiQt.mightBeRichText(text) else text


def _attachment_names(msg: dict[str, Any]) -> list[str]:
    try:
        return [str(x) for x in json.loads(str(msg.get("attachments_json") or "[]"))]
    except ValueError:
        return []


class _ComposeDialog(QDialog):
    """Closing it in any way first asks ``may_close``."""

    may_close: Callable[[], bool] | None = None

    def reject(self) -> None:
        if self.may_close is None or self.may_close():
            super().reject()


class OutlokMainWindow(OutlokExtras, OfficeAppMainWindow):
    """Unified Mail, Calendar, Contacts, and Tasks workspace for HMS-EMAIL."""

    def __init__(self, runtime_paths: SuiteRuntimePaths | None = None, *, db_path: Path | None = None) -> None:
        lang = get_suite_language(runtime_paths)
        tabs, qat = self.build_ribbon_defs(lang)
        super().__init__("email", tabs, qat_commands=qat, runtime_paths=runtime_paths, support_lan=False)
        target_db = db_path or (self._paths.data_dir / "email_store.db")
        self.store = OutlokStore(target_db)
        self._cur_folder = "Inbox"
        self._mail_filter = "all"
        self._reading_pane_mode = "right"  # right | bottom | off
        self._cur_msg_id: int | None = None
        self._cur_msgs: list[dict[str, Any]] = []

        self._build_workspace()
        self._install_outlok_shortcuts()
        self.ribbon.command_triggered.connect(self._on_command)
        self._refresh_mail()
        self._refresh_calendar()
        self._refresh_contacts()
        self._refresh_tasks()
        self._reminder_dialogs: dict[str, QDialog] = {}
        self._reminder_timer = QTimer(self)
        self._reminder_timer.timeout.connect(self._check_reminders)
        self._reminder_timer.start(30_000)

    def build_ribbon_defs(self, lang: str) -> tuple[tuple[RibbonTabDef, ...], tuple[RibbonCommandDef, ...]]:
        tabs = (
            RibbonTabDef(
                "home",
                tr("Trang chủ", "Home", "홈", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Mới", "New", "새로 만들기", lang=lang),
                        (
                            RibbonCommandDef("ol.new_mail", tr("Soạn thư mới", "Compose Email", "새 메일 작성", lang=lang), "new_mail", large=True),
                            RibbonCommandDef("ol.new_event", tr("Lịch hẹn", "Appointment", "약속", lang=lang), "new_event"),
                            RibbonCommandDef("ol.new_contact", tr("Liên hệ", "Contact", "연락처", lang=lang), "new_contact"),
                            RibbonCommandDef("ol.new_task", tr("Công việc", "Task", "작업", lang=lang), "new_task"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Xóa", "Delete", "삭제", lang=lang),
                        (
                            RibbonCommandDef("ol.delete", tr("Xóa thư", "Delete", "삭제", lang=lang), "delete", large=True),
                            RibbonCommandDef("ol.archive", tr("Lưu trữ", "Archive", "보관", lang=lang), "archive", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Phản hồi", "Respond", "응답", lang=lang),
                        (
                            RibbonCommandDef("ol.reply", tr("Trả lời", "Reply", "답장", lang=lang), "reply", large=True),
                            RibbonCommandDef("ol.reply_all", tr("Trả lời tất cả", "Reply All", "전체 답장", lang=lang), "reply_all", large=True),
                            RibbonCommandDef("ol.forward", tr("Chuyển tiếp", "Forward", "전달", lang=lang), "forward", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Đánh dấu", "Tags", "태그", lang=lang),
                        (
                            RibbonCommandDef("ol.mark_unread", tr("Chưa đọc", "Unread", "읽지 않음", lang=lang), "mail_unread"),
                            RibbonCommandDef("ol.flag", tr("Gắn cờ", "Flag", "플래그", lang=lang), "flag"),
                            RibbonCommandDef("ol.mark_all_read", tr("Đọc hết thư mục", "Mark All Read", "모두 읽음", lang=lang), "mail_read"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Di chuyển", "Move", "이동", lang=lang),
                        (
                            RibbonCommandDef("ol.move_important", tr("Quan trọng", "Important", "중요", lang=lang), "important"),
                            RibbonCommandDef("ol.move_inbox", tr("Về Hộp thư đến", "Move to Inbox", "받은 편지함으로", lang=lang), "inbox"),
                            RibbonCommandDef("ol.add_rule", tr("Luật lọc thư", "Rules", "규칙", lang=lang), "mail_rule"),
                        ),
                    ),
                    extras.conversation_group(lang),
                    RibbonGroupDef(
                        tr("Đồng bộ", "Sync", "동기화", lang=lang),
                        (
                            RibbonCommandDef("ol.sync", tr("Đồng bộ thư", "Sync Mail", "메일 동기화", lang=lang), "sync_mail", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "send_receive",
                tr("Gửi / Nhận", "Send / Receive", "보내기/받기", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Gửi & Nhận", "Send & Receive", "보내기 및 받기", lang=lang),
                        (
                            RibbonCommandDef("ol.sync", tr("Đồng bộ thư", "Sync Mail", "메일 동기화", lang=lang), "sync_mail", large=True),
                            RibbonCommandDef("ol.load_older", tr("Tải thư cũ hơn", "Load Older Mail", "이전 메일 받기", lang=lang), "mail_older", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Máy chủ IMAP / SMTP", "IMAP / SMTP", "IMAP / SMTP", lang=lang),
                        (
                            RibbonCommandDef("ol.account", tr("Cấu hình tài khoản", "Account Setup", "계정 설정", lang=lang), "account", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "folder",
                tr("Thư mục", "Folder", "폴더", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Thư mục", "Folders", "폴더", lang=lang),
                        (
                            RibbonCommandDef("ol.new_folder", tr("Thư mục mới", "New Folder", "새 폴더", lang=lang), "new_folder", large=True),
                            RibbonCommandDef("ol.mark_all_read", tr("Đọc hết thư mục", "Mark All Read", "모두 읽음", lang=lang), "mail_read", large=True),
                            RibbonCommandDef("ol.empty_trash", tr("Dọn Thùng rác", "Empty Trash", "휴지통 비우기", lang=lang), "empty_trash", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Quy tắc", "Rules", "규칙", lang=lang),
                        (
                            RibbonCommandDef("ol.add_rule", tr("Luật lọc thư", "Rules", "규칙", lang=lang), "mail_rule", large=True),
                        ),
                    ),
                    extras.automatic_group(lang),
                    RibbonGroupDef(
                        tr("Tệp thư", "Mail Files", "메일 파일", lang=lang),
                        (
                            RibbonCommandDef("ol.import_eml", tr("Mở .eml/.msg", "Open .eml", ".eml 열기", lang=lang), "mail_open_file", large=True),
                            RibbonCommandDef("ol.export_eml", tr("Lưu .eml", "Save .eml", ".eml 저장", lang=lang), "mail_save_file", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "view",
                tr("Hiển thị", "View", "보기", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Phân hệ", "Modules", "모듈", lang=lang),
                        (
                            RibbonCommandDef("ol.nav_mail", tr("Thư điện tử", "Mail", "메일", lang=lang), "mail", large=True),
                            RibbonCommandDef("ol.nav_cal", tr("Lịch hẹn", "Calendar", "일정", lang=lang), "calendar", large=True),
                            RibbonCommandDef("ol.nav_contacts", tr("Danh bạ", "Contacts", "연락처", lang=lang), "address_book", large=True),
                            RibbonCommandDef("ol.nav_tasks", tr("Công việc", "Tasks", "작업", lang=lang), "tasks", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Bố cục đọc thư", "Layout", "레이아웃", lang=lang),
                        (
                            RibbonCommandDef("ol.reading_pane", tr("Khung đọc thư", "Reading Pane", "읽기 창", lang=lang), "reading_pane", large=True),
                        ),
                    ),
                ),
            ),
        )
        qat = (
            RibbonCommandDef("ol.new_mail", tr("Soạn thư mới", "Compose Email", "새 메일 작성", lang=lang), "new_mail"),
            RibbonCommandDef("ol.sync", tr("Đồng bộ thư", "Sync Mail", "메일 동기화", lang=lang), "sync_mail"),
            RibbonCommandDef("ol.account", tr("Cấu hình tài khoản", "Account Setup", "계정 설정", lang=lang), "contacts"),
        )
        return tabs, qat

    def _build_workspace(self) -> None:
        outer = QHBoxLayout()
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)
        host_wrap = QWidget(self.content_host)
        host_wrap.setLayout(outer)
        self.content_layout.addWidget(host_wrap, 1)

        # Far-left Outlook Module Rail (Mail / Calendar / Contacts / Tasks)
        self._module_rail = QFrame(host_wrap)
        self._module_rail.setFixedWidth(48)
        mrl = QVBoxLayout(self._module_rail)
        mrl.setContentsMargins(4, 10, 4, 10)
        mrl.setSpacing(6)
        self._mod_group = QButtonGroup(self._module_rail)
        self._mod_group.setExclusive(True)
        self._mod_buttons: list[tuple[QToolButton, str]] = []
        for idx, (cmd_k, ico_k) in enumerate((
            ("ol.nav_mail", "new_mail"),
            ("ol.nav_cal", "calendar"),
            ("ol.nav_contacts", "contacts"),
            ("ol.nav_tasks", "tasks"),
        )):
            mb = QToolButton(self._module_rail)
            mb.setCheckable(True)
            mb.setChecked(idx == 0)
            mb.setFixedSize(40, 38)
            mb.setIconSize(QSize(20, 20))
            mb.setIcon(render_command_icon(ico_k, self._palette, size=20))
            mb.clicked.connect(lambda _c=False, c=cmd_k: self._on_command(c))
            self._mod_group.addButton(mb)
            mrl.addWidget(mb)
            self._mod_buttons.append((mb, ico_k))
        mrl.addStretch(1)
        outer.addWidget(self._module_rail)

        self.mode_stack = QStackedWidget(host_wrap)
        outer.addWidget(self.mode_stack, 1)

        # Page 0: Mail
        mail_split = QSplitter(Qt.Orientation.Horizontal, self.mode_stack)
        self._mail_outer_split = mail_split
        self.folder_list = QListWidget(mail_split)
        self.folder_list.setFixedWidth(182)
        self._folder_specs = [
            ("Inbox", ("Hộp thư đến", "Inbox", "받은 편지함")),
            ("Sent", ("Đã gửi", "Sent", "보낸 편지함")),
            ("Outbox", ("Hộp thư đi", "Outbox", "보낼 편지함")),
            ("Drafts", ("Thư nháp", "Drafts", "임시 보관함")),
            ("Quan trọng", ("Quan trọng", "Important", "중요")),
            ("Archive", ("Lưu trữ", "Archive", "보관함")),
            ("Trash", ("Thùng rác", "Trash", "휴지통")),
        ]
        self._conversation_view: bool = False
        self._populate_folders(self._lang)
        self.folder_list.setCurrentRow(0)
        self.folder_list.currentRowChanged.connect(self._on_folder_row_changed)
        self.folder_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.folder_list.customContextMenuRequested.connect(self._show_folder_context_menu)

        self._mail_body_split = QSplitter(Qt.Orientation.Horizontal, mail_split)
        mid = QWidget(self._mail_body_split)
        ml = QVBoxLayout(mid)
        ml.setContentsMargins(6, 6, 6, 6)
        ml.setSpacing(6)
        self.mail_search = QLineEdit(mid)
        self.mail_search.setPlaceholderText(tr("Tìm nhanh FTS5 (tiêu đề, người gửi, nội dung)...", "Fast FTS5 search (subject, sender, body)...", "빠른 FTS5 검색 (제목, 보낸 사람, 본문)...", lang=self._lang))
        self.mail_search.textChanged.connect(lambda _t: self._refresh_mail())
        ml.addWidget(self.mail_search)

        frow = QHBoxLayout()
        frow.setSpacing(4)
        self._flt_group = QButtonGroup(mid)
        self._flt_group.setExclusive(True)
        self._flt_btns: dict[str, QPushButton] = {}
        for fkey in ("all", "unread", "flagged", "attachments", "high"):
            fb = QPushButton("", mid)
            fb.setCheckable(True)
            fb.setChecked(fkey == "all")
            if fkey in ("attachments", "high"):
                fb.setFixedWidth(32)
                fb.setStyleSheet("QPushButton { padding: 2px 0px; font-weight: 700; }")
            fb.clicked.connect(lambda _c=False, k=fkey: self._set_mail_filter(k))
            self._flt_group.addButton(fb)
            frow.addWidget(fb)
            self._flt_btns[fkey] = fb
        frow.addStretch(1)
        self.mail_sort_cb = QComboBox(mid)
        self.mail_sort_cb.addItem(tr("Mới nhất", "Newest", "최신순", lang=self._lang), "newest")
        self.mail_sort_cb.addItem(tr("Cũ nhất", "Oldest", "오래된순", lang=self._lang), "oldest")
        self.mail_sort_cb.addItem(tr("Người gửi A→Z", "Sender A→Z", "보낸 사람순", lang=self._lang), "sender")
        self.mail_sort_cb.addItem(tr("Tiêu đề A→Z", "Subject A→Z", "제목순", lang=self._lang), "subject")
        self.mail_sort_cb.setFixedWidth(118)
        self.mail_sort_cb.currentIndexChanged.connect(lambda _i: self._refresh_mail())
        frow.addWidget(self.mail_sort_cb)
        ml.addLayout(frow)

        self.msg_list = QListWidget(mid)
        self.msg_list.setSelectionMode(QListWidget.SelectionMode.ExtendedSelection)
        self.msg_list.currentRowChanged.connect(self._on_msg_selected)
        self.msg_list.itemDoubleClicked.connect(self._on_msg_double_clicked)
        self.msg_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.msg_list.customContextMenuRequested.connect(self._show_msg_context_menu)
        ml.addWidget(self.msg_list, 1)

        right = QWidget(self._mail_body_split)
        self._reading_pane = right
        rl = QVBoxLayout(right)
        rl.setContentsMargins(10, 8, 10, 8)
        rl.setSpacing(6)
        r_bar = QHBoxLayout()
        r_bar.setSpacing(6)
        self._rp_edit_draft_btn = QPushButton(tr("Sửa thư nháp", "Edit Draft", "임시 보관 편집", lang=self._lang), right)
        self._rp_edit_draft_btn.setProperty("accent", True)
        self._rp_edit_draft_btn.setVisible(False)
        self._rp_edit_draft_btn.clicked.connect(lambda: self.open_draft_for_edit())
        self._rp_reply_btn = QPushButton(tr("Trả lời", "Reply", "답장", lang=self._lang), right)
        self._rp_reply_btn.clicked.connect(lambda: self._on_command("ol.reply"))
        self._rp_replyall_btn = QPushButton(tr("Trả lời tất cả", "Reply All", "전체 답장", lang=self._lang), right)
        self._rp_replyall_btn.clicked.connect(lambda: self._on_command("ol.reply_all"))
        self._rp_fwd_btn = QPushButton(tr("Chuyển tiếp", "Forward", "전달", lang=self._lang), right)
        self._rp_fwd_btn.clicked.connect(lambda: self._on_command("ol.forward"))
        self._rp_flag_btn = QPushButton(tr("Gắn cờ", "Flag", "플래그", lang=self._lang), right)
        self._rp_flag_btn.clicked.connect(lambda: self._on_command("ol.flag"))
        self._rp_print_btn = QPushButton(tr("In / PDF", "Print / PDF", "인쇄 / PDF", lang=self._lang), right)
        self._rp_print_btn.clicked.connect(self.export_pdf_dialog)
        self._rp_sig_btn = QPushButton(tr("Chữ ký", "Sign", "서명", lang=self._lang), right)
        self._rp_sig_btn.setToolTip(tr("Quản lý chữ ký email Outlook (Signatures)", "Manage Email Signatures", "이메일 서명 관리", lang=self._lang))
        self._rp_sig_btn.clicked.connect(self.manage_signatures_dialog)
        self._rp_thread_btn = QPushButton("💬 2", right)
        self._rp_thread_btn.setVisible(False)
        self._rp_thread_btn.setToolTip(tr("Chuyển nhanh giữa các thư trong chuỗi hội thoại", "Switch messages in conversation thread", "대화 스레드 전환", lang=self._lang))
        self._rp_thread_btn.clicked.connect(self._show_thread_switcher)
        for b in (self._rp_edit_draft_btn, self._rp_reply_btn, self._rp_replyall_btn, self._rp_fwd_btn, self._rp_flag_btn, self._rp_print_btn, self._rp_sig_btn, self._rp_thread_btn):
            r_bar.addWidget(b)
        r_bar.addStretch(1)
        rl.addLayout(r_bar)

        self.msg_hdr = QLabel(tr("Chọn một email để xem", "Select an email to read", "읽을 이메일을 선택하세요", lang=self._lang), right)
        self.msg_hdr.setWordWrap(True)
        att_bar = QHBoxLayout()
        att_bar.setContentsMargins(0, 0, 0, 0)
        att_bar.setSpacing(6)
        self.msg_att_lbl = QLabel("", right)
        self.msg_att_lbl.setTextFormat(Qt.TextFormat.PlainText)
        self.msg_att_lbl.setWordWrap(True)
        self.msg_att_lbl.setVisible(False)
        self._save_att_btn = QPushButton(tr("Lưu đính kèm...", "Save Attachment...", "첨부 저장...", lang=self._lang), right)
        self._save_att_btn.setVisible(False)
        self._save_att_btn.clicked.connect(self._save_selected_attachment_dialog)
        att_bar.addWidget(self.msg_att_lbl, 1)
        att_bar.addWidget(self._save_att_btn)
        self.msg_body = _MailView(right)
        self.msg_body.setOpenLinks(False)
        self.msg_body.anchorClicked.connect(self._open_mail_link)
        rl.addWidget(self.msg_hdr)
        rl.addLayout(att_bar)
        rl.addWidget(self.msg_body, 1)

        # Outlook 16 Inline Quick-Reply Bar inside Reading Pane
        self._quick_reply_wrap = QFrame(right)
        qrl = QHBoxLayout(self._quick_reply_wrap)
        qrl.setContentsMargins(6, 5, 6, 5)
        qrl.setSpacing(6)
        self.quick_reply_in = QLineEdit(self._quick_reply_wrap)
        self.quick_reply_in.setPlaceholderText(
            tr("Trả lời nhanh trực tiếp (Enter để gửi)...", "Quick reply inline (Enter to send)...", "빠른 인라인 답장 (Enter로 보내기)...", lang=self._lang)
        )
        self.quick_reply_in.returnPressed.connect(self.send_quick_reply)
        self._quick_reply_send_btn = QPushButton(tr("Gửi nhanh", "Quick Send", "빠른 보내기", lang=self._lang), self._quick_reply_wrap)
        self._quick_reply_send_btn.setProperty("accent", True)
        self._quick_reply_send_btn.clicked.connect(lambda: self.send_quick_reply())
        qrl.addWidget(self.quick_reply_in, 1)
        qrl.addWidget(self._quick_reply_send_btn)
        self._quick_reply_wrap.setVisible(False)
        rl.addWidget(self._quick_reply_wrap)

        self._mail_body_split.setSizes([352, 618])
        mail_split.setSizes([182, 970])
        self.mode_stack.addWidget(mail_split)
        self._retranslate_filters(self._lang)
        self._install_status_views(self._lang)

        # Page 1: Calendar
        cal_page = QWidget(self.mode_stack)
        cl = QHBoxLayout(cal_page)
        self.cal_widget = QCalendarWidget(cal_page)
        self.cal_widget.setFixedWidth(340)
        self.cal_widget.selectionChanged.connect(self._refresh_calendar)
        self.cal_widget.activated.connect(lambda _d: self._add_event_dialog())
        cal_right = QVBoxLayout()
        cal_btns = QHBoxLayout()
        self._add_ev_btn = QPushButton(tr("+ Tạo sự kiện", "+ New Event", "+ 일정 추가", lang=self._lang), cal_page)
        self._add_ev_btn.setProperty("accent", True)
        self._add_ev_btn.clicked.connect(self._add_event_dialog)
        self._del_ev_btn = QPushButton(tr("Xóa sự kiện", "Delete Event", "일정 삭제", lang=self._lang), cal_page)
        self._del_ev_btn.clicked.connect(self._delete_selected_event)
        self._cal_filter_chk = QCheckBox(tr("Lọc theo ngày chọn", "Selected date only", "선택 날짜만", lang=self._lang), cal_page)
        self._cal_filter_chk.toggled.connect(lambda _c: self._refresh_calendar())
        self._imp_ics_btn = QPushButton(tr("Nhập .ics", "Import .ics", ".ics 가져오기", lang=self._lang), cal_page)
        self._imp_ics_btn.clicked.connect(self._import_ics)
        self._exp_ics_btn = QPushButton(tr("Xuất .ics", "Export .ics", ".ics 내보내기", lang=self._lang), cal_page)
        self._exp_ics_btn.clicked.connect(self._export_ics)
        cal_btns.addWidget(self._add_ev_btn)
        cal_btns.addWidget(self._del_ev_btn)
        cal_btns.addWidget(self._cal_filter_chk)
        cal_btns.addWidget(self._imp_ics_btn)
        cal_btns.addWidget(self._exp_ics_btn)
        cal_btns.addStretch(1)
        self.cal_search = QLineEdit(cal_page)
        self.cal_search.setPlaceholderText(tr("Tìm sự kiện...", "Search events...", "일정 검색...", lang=self._lang))
        self.cal_search.setFixedWidth(180)
        self.cal_search.textChanged.connect(lambda _t: self._refresh_calendar())
        cal_btns.addWidget(self.cal_search)
        self.events_table = QTableWidget(0, 4, cal_page)
        self.events_table.setHorizontalHeaderLabels([
            tr("Tiêu đề", "Title", "제목", lang=self._lang),
            tr("Bắt đầu", "Start", "시작", lang=self._lang),
            tr("Kết thúc", "End", "종료", lang=self._lang),
            tr("Địa điểm", "Location", "위치", lang=self._lang),
        ])
        self.events_table.horizontalHeader().setStretchLastSection(True)
        self.events_table.setColumnWidth(0, 260)
        self.events_table.setColumnWidth(1, 138)
        self.events_table.setColumnWidth(2, 138)
        self.events_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.events_table.cellDoubleClicked.connect(lambda r, _c: self._edit_event_dialog(r))
        cal_right.addLayout(cal_btns)
        self.cal_reminder_banner = QLabel("", cal_page)
        self.cal_reminder_banner.setTextFormat(Qt.TextFormat.PlainText)
        self.cal_reminder_banner.setWordWrap(True)
        self.cal_reminder_banner.setStyleSheet(
            "QLabel { background: #FEF9C3; color: #713F12; border: 1px solid #FDE047; border-radius: 4px; padding: 5px 8px; font-size: 8.5pt; }"
        )
        self.cal_reminder_banner.setVisible(False)
        cal_right.addWidget(self.cal_reminder_banner)
        cal_right.addWidget(self.events_table, 1)
        cl.addWidget(self.cal_widget)
        cl.addLayout(cal_right, 1)
        self.mode_stack.addWidget(cal_page)

        # Page 2: Contacts
        con_page = QWidget(self.mode_stack)
        col = QVBoxLayout(con_page)
        cb_row = QHBoxLayout()
        self._add_c_btn = QPushButton(tr("+ Thêm liên hệ", "+ New Contact", "+ 연락처 추가", lang=self._lang), con_page)
        self._add_c_btn.setProperty("accent", True)
        self._add_c_btn.clicked.connect(self._add_contact_dialog)
        self._del_c_btn = QPushButton(tr("Xóa liên hệ", "Delete Contact", "연락처 삭제", lang=self._lang), con_page)
        self._del_c_btn.clicked.connect(self._delete_selected_contact)
        self._imp_v_btn = QPushButton(tr("Nhập .vcf", "Import .vcf", ".vcf 가져오기", lang=self._lang), con_page)
        self._imp_v_btn.clicked.connect(self._import_vcf)
        self._exp_v_btn = QPushButton(tr("Xuất .vcf", "Export .vcf", ".vcf 내보내기", lang=self._lang), con_page)
        self._exp_v_btn.clicked.connect(self._export_vcf)
        self._imp_csv_btn = QPushButton(tr("Nhập CSV", "Import CSV", "CSV 가져오기", lang=self._lang), con_page)
        self._imp_csv_btn.clicked.connect(self._import_contacts_csv_dialog)
        self._exp_csv_btn = QPushButton(tr("Xuất CSV", "Export CSV", "CSV 내보내기", lang=self._lang), con_page)
        self._exp_csv_btn.clicked.connect(self._export_contacts_csv_dialog)
        cb_row.addWidget(self._add_c_btn)
        cb_row.addWidget(self._del_c_btn)
        cb_row.addWidget(self._imp_v_btn)
        cb_row.addWidget(self._exp_v_btn)
        cb_row.addWidget(self._imp_csv_btn)
        cb_row.addWidget(self._exp_csv_btn)
        cb_row.addStretch(1)
        self.contact_search = QLineEdit(con_page)
        self.contact_search.setPlaceholderText(tr("Tìm danh bạ (tên, email, công ty)...", "Search contacts (name, email, org)...", "연락처 검색...", lang=self._lang))
        self.contact_search.setFixedWidth(230)
        self.contact_search.textChanged.connect(lambda _t: self._refresh_contacts())
        cb_row.addWidget(self.contact_search)
        self.contacts_table = QTableWidget(0, 5, con_page)
        self.contacts_table.setHorizontalHeaderLabels([
            tr("Họ tên", "Full Name", "이름", lang=self._lang),
            "Email",
            tr("SĐT", "Phone", "전화", lang=self._lang),
            tr("Công ty", "Company", "회사", lang=self._lang),
            tr("Chức danh", "Title", "직함", lang=self._lang),
        ])
        self.contacts_table.horizontalHeader().setStretchLastSection(True)
        self.contacts_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.contacts_table.cellDoubleClicked.connect(lambda r, _c: self._edit_contact_dialog(r))
        self.contacts_table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.contacts_table.customContextMenuRequested.connect(self._show_contact_context_menu)
        col.addLayout(cb_row)
        col.addWidget(self.contacts_table, 1)
        self.mode_stack.addWidget(con_page)

        # Page 3: Tasks
        tsk_page = QWidget(self.mode_stack)
        tl = QVBoxLayout(tsk_page)
        trow = QHBoxLayout()
        self.task_input = QLineEdit(tsk_page)
        self.task_input.setPlaceholderText(tr("Nhập việc cần làm mới...", "Enter a new task...", "새 할 일 입력...", lang=self._lang))
        self.task_input.returnPressed.connect(self._add_task_inline)
        self.task_due_in = QLineEdit(tsk_page)
        self.task_due_in.setPlaceholderText(tr("Hạn (YYYY-MM-DD)", "Due (YYYY-MM-DD)", "마감일 (YYYY-MM-DD)", lang=self._lang))
        self.task_due_in.setFixedWidth(130)
        self.task_prio_cb = QComboBox(tsk_page)
        self.task_prio_cb.addItem(tr("Bình thường", "Normal", "보통", lang=self._lang), "Normal")
        self.task_prio_cb.addItem(tr("Cao (!)", "High (!)", "높음 (!)", lang=self._lang), "High")
        self.task_prio_cb.addItem(tr("Thấp", "Low", "낮음", lang=self._lang), "Low")
        self.task_prio_cb.setFixedWidth(112)
        self._add_t_btn = QPushButton(tr("+ Thêm việc", "+ Add Task", "+ 작업 추가", lang=self._lang), tsk_page)
        self._add_t_btn.setProperty("accent", True)
        self._add_t_btn.clicked.connect(self._add_task_inline)
        self._del_t_btn = QPushButton(tr("Xóa việc", "Delete Task", "작업 삭제", lang=self._lang), tsk_page)
        self._del_t_btn.clicked.connect(self._delete_selected_task)
        self._clear_done_t_btn = QPushButton(tr("Xóa đã xong", "Clear Done", "완료 삭제", lang=self._lang), tsk_page)
        self._clear_done_t_btn.clicked.connect(self._clear_completed_tasks)
        trow.addWidget(self.task_input, 1)
        trow.addWidget(self.task_due_in)
        trow.addWidget(self.task_prio_cb)
        trow.addWidget(self._add_t_btn)
        trow.addWidget(self._del_t_btn)
        trow.addWidget(self._clear_done_t_btn)
        self.task_search = QLineEdit(tsk_page)
        self.task_search.setPlaceholderText(tr("Lọc tác vụ...", "Filter tasks...", "작업 필터...", lang=self._lang))
        self.task_search.setFixedWidth(160)
        self.task_search.textChanged.connect(lambda _t: self._refresh_tasks())
        trow.addWidget(self.task_search)
        self.tasks_list = QListWidget(tsk_page)
        self.tasks_list.itemChanged.connect(self._on_task_toggled)
        self.tasks_list.itemDoubleClicked.connect(self._edit_task_dialog)
        self.tasks_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.tasks_list.customContextMenuRequested.connect(self._show_task_context_menu)
        tl.addLayout(trow)
        tl.addWidget(self.tasks_list, 1)
        self.mode_stack.addWidget(tsk_page)
        self._apply_outlok_styles()

    def _populate_folders(self, lang: str) -> None:
        unread = self.store.unread_counts_by_folder() if hasattr(self, "store") else {}
        totals = self.store.folder_total_counts() if hasattr(self, "store") else {}
        custom = self.store.list_custom_folders() if hasattr(self, "store") else []
        self._all_folder_ids: list[str] = [f_id for f_id, _ in self._folder_specs] + custom
        self.folder_list.blockSignals(True)
        self.folder_list.clear()
        for f_id, labels in self._folder_specs:
            base = tr(labels[0], labels[1], labels[2], lang=lang)
            cnt = unread.get(f_id, 0)
            if f_id == "Drafts":
                dcnt = totals.get("Drafts", 0)
                lbl = f"{base} [{dcnt}]" if dcnt > 0 else base
            else:
                lbl = f"{base} ({cnt})" if cnt > 0 else base
            it = QListWidgetItem(lbl)
            it.setData(Qt.ItemDataRole.UserRole, f_id)
            if cnt > 0 or (f_id == "Drafts" and totals.get("Drafts", 0) > 0):
                f = it.font()
                f.setBold(cnt > 0)
                f.setItalic(f_id == "Drafts" and totals.get("Drafts", 0) > 0)
                it.setFont(f)
            self.folder_list.addItem(it)
        for cf in custom:
            cnt = unread.get(cf, 0)
            it = QListWidgetItem(f"📁 {cf} ({cnt})" if cnt > 0 else f"📁 {cf}")
            it.setData(Qt.ItemDataRole.UserRole, cf)
            if cnt > 0:
                f = it.font()
                f.setBold(True)
                it.setFont(f)
            self.folder_list.addItem(it)
        if self._cur_folder in self._all_folder_ids:
            self.folder_list.setCurrentRow(self._all_folder_ids.index(self._cur_folder))
        else:
            self._cur_folder = "Inbox"
            self.folder_list.setCurrentRow(0)
        self.folder_list.blockSignals(False)

    def _on_folder_row_changed(self, row: int) -> None:
        ids = getattr(self, "_all_folder_ids", [f_id for f_id, _ in self._folder_specs])
        if 0 <= row < len(ids):
            self._cur_folder = ids[row]
            self._refresh_mail()

    def create_custom_folder(self, name: str) -> bool:
        """Create a persistent custom Outlook mail folder and refresh sidebar."""
        if not self.store.create_folder(name):
            return False
        self._populate_folders(self._lang)
        self.status_left.setText(tr(f"Đã tạo thư mục: {name.strip()}", f"Created folder: {name.strip()}", f"폴더 생성됨: {name.strip()}", lang=self._lang))
        return True

    def delete_custom_folder(self, name: str) -> bool:
        """Delete a custom mail folder (moving its emails back to Inbox)."""
        if not self.store.delete_folder(name):
            return False
        if self._cur_folder == name.strip():
            self._cur_folder = "Inbox"
        self._refresh_mail()
        self.status_left.setText(tr(f"Đã xóa thư mục: {name.strip()}", f"Deleted folder: {name.strip()}", f"폴더 삭제됨: {name.strip()}", lang=self._lang))
        return True

    def create_task_from_current_mail(self) -> int:
        """Convert the currently selected email into an Outlook Task and refresh Tasks."""
        if self._cur_msg_id is None:
            return 0
        tid = self.store.create_task_from_message(self._cur_msg_id)
        if tid > 0:
            self._refresh_tasks()
            self.status_left.setText(tr("Đã tạo công việc từ email đang chọn", "Created task from selected email", "선택한 메일에서 작업 생성됨", lang=self._lang))
        return tid

    def create_event_from_current_mail(self) -> int:
        """Convert the currently selected email into an Outlook Calendar Event and refresh Calendar."""
        if self._cur_msg_id is None:
            return 0
        eid = self.store.create_event_from_message(self._cur_msg_id)
        if eid > 0:
            self._refresh_calendar()
            self.status_left.setText(tr("Đã tạo lịch hẹn từ email đang chọn", "Created calendar event from email", "선택한 메일에서 일정 생성됨", lang=self._lang))
        return eid

    def run_rules_now(self) -> int:
        """Retroactively run all saved mail rules against existing Inbox messages."""
        cnt = self.store.apply_rules_to_inbox()
        if cnt > 0:
            self._cur_msg_id = None
            self._refresh_mail()
        self.status_left.setText(
            tr(
                f"Đã áp dụng luật lọc lên {cnt} thư trong Hộp thư đến",
                f"Applied rules to {cnt} Inbox message(s)",
                f"받은 편지함 메일 {cnt}개에 규칙 적용됨",
                lang=self._lang,
            )
        )
        return cnt

    def selected_message_ids(self) -> list[int]:
        """Return all message IDs currently selected in ``msg_list`` (supports multi-select)."""
        ids: list[int] = []
        seen: set[int] = set()
        for it in self.msg_list.selectedItems():
            r = self.msg_list.row(it)
            if 0 <= r < len(self._cur_msgs):
                mid = int(self._cur_msgs[r]["id"])
                if mid not in seen:
                    seen.add(mid)
                    ids.append(mid)
        if not ids and self._cur_msg_id is not None:
            ids.append(self._cur_msg_id)
        return ids

    def _retranslate_filters(self, lang: str) -> None:
        labels = {
            "all": tr("Tất cả", "All", "전체", lang=lang),
            "unread": tr("Chưa đọc", "Unread", "읽지 않음", lang=lang),
            "flagged": tr("Gắn cờ", "Flagged", "플래그", lang=lang),
            "attachments": "📎",
            "high": "!",
        }
        for k, btn in self._flt_btns.items():
            btn.setText(labels[k])
        if "attachments" in self._flt_btns:
            self._flt_btns["attachments"].setToolTip(
                tr("Chỉ thư có tệp đính kèm", "Has Attachments", "첨부 파일 있음", lang=lang)
            )
        if "high" in self._flt_btns:
            self._flt_btns["high"].setToolTip(
                tr("Chỉ thư Quan trọng cao (!)", "High Importance Only (!)", "높은 중요도만 (!)", lang=lang)
            )
        if hasattr(self, "quick_reply_in"):
            self.quick_reply_in.setPlaceholderText(
                tr("Trả lời nhanh trực tiếp (Enter để gửi)...", "Quick reply inline (Enter to send)...", "빠른 인라인 답장 (Enter로 보내기)...", lang=lang)
            )
            self._quick_reply_send_btn.setText(tr("Gửi nhanh", "Quick Send", "빠른 보내기", lang=lang))
        if hasattr(self, "_rp_edit_draft_btn"):
            self._rp_edit_draft_btn.setText(tr("Sửa thư nháp", "Edit Draft", "임시 보관 편집", lang=lang))
        self._rp_reply_btn.setText(tr("Trả lời", "Reply", "답장", lang=lang))
        self._rp_replyall_btn.setText(tr("Trả lời tất cả", "Reply All", "전체 답장", lang=lang))
        self._rp_fwd_btn.setText(tr("Chuyển tiếp", "Forward", "전달", lang=lang))
        self._rp_flag_btn.setText(tr("Gắn cờ", "Flag", "플래그", lang=lang))

    def _set_mail_filter(self, fkey: str) -> None:
        self._mail_filter = fkey
        self._refresh_mail()

    def _install_status_views(self, lang: str) -> None:
        idx = self.mode_stack.currentIndex() if hasattr(self, "mode_stack") else 0
        key = {0: "mail", 1: "cal", 2: "con", 3: "tsk"}.get(idx, "mail")
        self.set_status_view_buttons(
            (
                ("mail", "new_mail", tr("Thư", "Mail", "메일", lang=lang)),
                ("cal", "calendar", tr("Lịch", "Calendar", "일정", lang=lang)),
                ("con", "contacts", tr("Danh bạ", "Contacts", "연락처", lang=lang)),
                ("tsk", "tasks", tr("Công việc", "Tasks", "작업", lang=lang)),
            ),
            key,
            self._on_status_view_pick,
        )

    def _on_status_view_pick(self, key: str) -> None:
        cmd_map = {"mail": "ol.nav_mail", "cal": "ol.nav_cal", "con": "ol.nav_contacts", "tsk": "ol.nav_tasks"}
        if key in cmd_map:
            self._on_command(cmd_map[key])

    def _apply_outlok_styles(self) -> None:
        pal = self._palette
        if not hasattr(self, "_module_rail"):
            return
        rail_bg = "#202124" if pal.is_dark else "#EFF6FC"
        rail_hov = "#323438" if pal.is_dark else "#CFE4FA"
        rail_chk = "#2B2D31" if pal.is_dark else "#FFFFFF"
        acc_fg = "#60A5FA" if pal.is_dark else pal.accent
        self._module_rail.setStyleSheet(
            f"QFrame {{ background: {rail_bg}; border-right: 1px solid {pal.control_border}; }}"
            "QToolButton { border: none; border-radius: 4px; background: transparent; margin: 2px; }"
            f"QToolButton:hover {{ background: {rail_hov}; }}"
            f"QToolButton:checked {{ background: {rail_chk}; border-left: 3px solid {acc_fg}; }}"
        )
        fld_bg = pal.ribbon_body_bg if pal.is_dark else "#F8FAFC"
        fld_sel = "#2D3B4E" if pal.is_dark else "#CFE4FA"
        self.folder_list.setStyleSheet(
            f"QListWidget {{ background: {fld_bg}; color: {pal.text_primary}; border-right: 1px solid {pal.control_border}; padding: 6px; }}"
            "QListWidget::item { padding: 6px 8px; border-radius: 3px; }"
            f"QListWidget::item:selected {{ background: {fld_sel}; color: {acc_fg}; font-weight: 600; }}"
        )
        if hasattr(self, "_quick_reply_wrap"):
            self._quick_reply_wrap.setStyleSheet(
                f"QFrame {{ background: {fld_bg}; border-top: 1px solid {pal.control_border}; border-radius: 4px; }}"
            )
        flt_chk = "#2D3B4E" if pal.is_dark else "#E5F1FB"
        for fb in self._flt_btns.values():
            fb.setStyleSheet(
                f"QPushButton {{ padding: 3px 7px; font-size: 8pt; background: {pal.control_bg}; color: {pal.text_primary}; border: 1px solid {pal.control_border}; }}"
                f"QPushButton:checked {{ background: {flt_chk}; color: {acc_fg}; border-color: {acc_fg}; font-weight: 600; }}"
            )
        hdr_bg = "#2B2D31" if pal.is_dark else "#F8FAFC"
        self.msg_hdr.setStyleSheet(
            f"QLabel {{ background: {hdr_bg}; color: {pal.text_primary}; border: 1px solid {pal.control_border}; border-radius: 4px; padding: 10px 12px; }}"
        )
        if hasattr(self, "msg_att_lbl"):
            self.msg_att_lbl.setStyleSheet(
                f"QLabel {{ background: {pal.accent_tint}; color: {pal.text_primary}; border: 1px solid {pal.control_border}; border-radius: 3px; padding: 4px 10px; font-size: 8.5pt; }}"
            )
        self.cal_widget.setStyleSheet(
            f"QCalendarWidget QWidget {{ background-color: {pal.page_bg}; color: {pal.text_primary}; alternate-background-color: {pal.ribbon_body_bg}; }}"
            f"QCalendarWidget QWidget#qt_calendar_navigationbar {{ background-color: {pal.accent}; }}"
            "QCalendarWidget QToolButton { color: #FFFFFF; background: transparent; border: none; font-weight: 600; }"
            f"QCalendarWidget QAbstractItemView {{ background-color: {pal.page_bg}; color: {pal.text_primary}; selection-background-color: {fld_sel}; selection-color: {acc_fg}; }}"
        )

    def apply_office_theme(self, theme_name: str) -> None:
        super().apply_office_theme(theme_name)
        if hasattr(self, "_mod_buttons"):
            for mb, ik in self._mod_buttons:
                mb.setIcon(render_command_icon(ik, self._palette, size=20))
        self._apply_outlok_styles()

    def retranslate_workspace(self, lang: str) -> None:
        self._populate_folders(lang)
        self._retranslate_filters(lang)
        self._install_status_views(lang)
        self.mail_search.setPlaceholderText(tr("Tìm nhanh FTS5 (tiêu đề, người gửi, nội dung)...", "Fast FTS5 search (subject, sender, body)...", "빠른 FTS5 검색 (제목, 보낸 사람, 본문)...", lang=lang))
        if self._cur_msg_id is None:
            self.msg_hdr.setText(tr("Chọn một email để xem", "Select an email to read", "읽을 이메일을 선택하세요", lang=lang))
        self._add_ev_btn.setText(tr("+ Tạo sự kiện", "+ New Event", "+ 일정 추가", lang=lang))
        self._del_ev_btn.setText(tr("Xóa sự kiện", "Delete Event", "일정 삭제", lang=lang))
        self._cal_filter_chk.setText(tr("Lọc theo ngày chọn", "Selected date only", "선택 날짜만", lang=lang))
        self._imp_ics_btn.setText(tr("Nhập .ics", "Import .ics", ".ics 가져오기", lang=lang))
        self._exp_ics_btn.setText(tr("Xuất .ics", "Export .ics", ".ics 내보내기", lang=lang))
        self.events_table.setHorizontalHeaderLabels([
            tr("Tiêu đề", "Title", "제목", lang=lang),
            tr("Bắt đầu", "Start", "시작", lang=lang),
            tr("Kết thúc", "End", "종료", lang=lang),
            tr("Địa điểm", "Location", "위치", lang=lang),
        ])
        self._add_c_btn.setText(tr("+ Thêm liên hệ", "+ New Contact", "+ 연락처 추가", lang=lang))
        self._del_c_btn.setText(tr("Xóa liên hệ", "Delete Contact", "연락처 삭제", lang=lang))
        self._imp_v_btn.setText(tr("Nhập .vcf", "Import .vcf", ".vcf 가져오기", lang=lang))
        self._exp_v_btn.setText(tr("Xuất .vcf", "Export .vcf", ".vcf 내보내기", lang=lang))
        if hasattr(self, "_imp_csv_btn"):
            self._imp_csv_btn.setText(tr("Nhập CSV", "Import CSV", "CSV 가져오기", lang=lang))
        if hasattr(self, "_exp_csv_btn"):
            self._exp_csv_btn.setText(tr("Xuất CSV", "Export CSV", "CSV 내보내기", lang=lang))
        self.contacts_table.setHorizontalHeaderLabels([
            tr("Họ tên", "Full Name", "이름", lang=lang),
            "Email",
            tr("SĐT", "Phone", "전화", lang=lang),
            tr("Công ty", "Company", "회사", lang=lang),
            tr("Chức danh", "Title", "직함", lang=lang),
        ])
        self.task_input.setPlaceholderText(tr("Nhập việc cần làm mới...", "Enter a new task...", "새 할 일 입력...", lang=lang))
        if hasattr(self, "task_due_in"):
            self.task_due_in.setPlaceholderText(tr("Hạn (YYYY-MM-DD)", "Due (YYYY-MM-DD)", "마감일 (YYYY-MM-DD)", lang=lang))
        if hasattr(self, "cal_search"):
            self.cal_search.setPlaceholderText(tr("Tìm sự kiện...", "Search events...", "일정 검색...", lang=lang))
        if hasattr(self, "contact_search"):
            self.contact_search.setPlaceholderText(tr("Tìm danh bạ (tên, email, công ty)...", "Search contacts (name, email, org)...", "연락처 검색...", lang=lang))
        if hasattr(self, "task_search"):
            self.task_search.setPlaceholderText(tr("Lọc tác vụ...", "Filter tasks...", "작업 필터...", lang=lang))
            self.task_prio_cb.setItemText(0, tr("Bình thường", "Normal", "보통", lang=lang))
            self.task_prio_cb.setItemText(1, tr("Cao (!)", "High (!)", "높음 (!)", lang=lang))
            self.task_prio_cb.setItemText(2, tr("Thấp", "Low", "낮음", lang=lang))
        if hasattr(self, "_save_att_btn"):
            self._save_att_btn.setText(tr("Lưu đính kèm...", "Save Attachment...", "첨부 저장...", lang=lang))
        if hasattr(self, "_rp_print_btn"):
            self._rp_print_btn.setText(tr("In / PDF", "Print / PDF", "인쇄 / PDF", lang=lang))
        if hasattr(self, "mail_sort_cb"):
            self.mail_sort_cb.setItemText(0, tr("Mới nhất", "Newest", "최신순", lang=lang))
            self.mail_sort_cb.setItemText(1, tr("Cũ nhất", "Oldest", "오래된순", lang=lang))
            self.mail_sort_cb.setItemText(2, tr("Người gửi A→Z", "Sender A→Z", "보낸 사람순", lang=lang))
            self.mail_sort_cb.setItemText(3, tr("Tiêu đề A→Z", "Subject A→Z", "제목순", lang=lang))
        if hasattr(self, "_clear_done_t_btn"):
            self._clear_done_t_btn.setText(tr("Xóa đã xong", "Clear Done", "완료 삭제", lang=lang))
        self._add_t_btn.setText(tr("+ Thêm việc", "+ Add Task", "+ 작업 추가", lang=lang))
        self._del_t_btn.setText(tr("Xóa việc", "Delete Task", "작업 삭제", lang=lang))
        self._refresh_mail()

    _CATEGORY_COLORS: dict[str, str] = {
        "Khẩn cấp": "#DC2626",
        "Dự án": "#0F6CBD",
        "Khách hàng": "#107C41",
        "Tài chính": "#D97706",
        "Nội bộ": "#7719AA",
    }

    def set_message_category(self, msg_id: int, category: str) -> None:
        self.store.set_message_category(msg_id, category)
        self._refresh_mail()

    def _clear_completed_tasks(self) -> int:
        cnt = self.store.clear_completed_tasks()
        self._refresh_tasks()
        if cnt > 0:
            self.status_left.setText(tr(f"Đã xóa {cnt} tác vụ hoàn tất", f"Cleared {cnt} completed task(s)", f"완료된 작업 {cnt}개 삭제됨", lang=self._lang))
        return cnt

    def _refresh_mail(self) -> None:
        all_msgs = self.store.list_messages(self._cur_folder, self.mail_search.text())
        if self._mail_filter == "unread":
            self._cur_msgs = [m for m in all_msgs if not m.get("is_read")]
        elif self._mail_filter == "flagged":
            self._cur_msgs = [m for m in all_msgs if m.get("flagged")]
        elif self._mail_filter == "attachments":
            def _has_att(msg: dict[str, Any]) -> bool:
                try:
                    return len(json.loads(str(msg.get("attachments_json") or "[]"))) > 0
                except ValueError:
                    return False

            self._cur_msgs = [m for m in all_msgs if _has_att(m)]
        elif self._mail_filter == "high":
            self._cur_msgs = [m for m in all_msgs if str(m.get("importance") or "") == "High"]
        else:
            self._cur_msgs = all_msgs
        sort_mode = str(self.mail_sort_cb.currentData() or "newest") if hasattr(self, "mail_sort_cb") else "newest"
        if sort_mode in ("newest", "oldest"):
            self._cur_msgs = sorted(
                self._cur_msgs,
                key=lambda m: (str(m.get("sent_at") or "").replace("T", " ")[:16], int(m.get("id", 0))),
                reverse=sort_mode == "newest",
            )
        elif sort_mode == "sender":
            self._cur_msgs = sorted(self._cur_msgs, key=lambda m: self._fold_vi(str(m.get("sender") or "")))
        elif sort_mode == "subject":
            self._cur_msgs = sorted(self._cur_msgs, key=lambda m: self._fold_vi(str(m.get("subject") or "")))
        thread_counts: dict[int, int] = {}
        if getattr(self, "_conversation_view", False):
            grouped: list[dict[str, Any]] = []
            seen_keys: dict[str, int] = {}
            for m in self._cur_msgs:
                tkey = self.store.normalize_subject(str(m.get("subject") or "")) or f"id:{m['id']}"
                if tkey not in seen_keys:
                    seen_keys[tkey] = len(grouped)
                    grouped.append(m)
                    thread_counts[int(m["id"])] = 1
                else:
                    rep = grouped[seen_keys[tkey]]
                    thread_counts[int(rep["id"])] = thread_counts.get(int(rep["id"]), 1) + 1
            self._cur_msgs = grouped
        self.msg_list.clear()
        for m in self._cur_msgs:
            mark = "" if m["is_read"] else tr("[Mới] ", "[New] ", "[새 메일] ", lang=self._lang)
            flag = "★ " if m.get("flagged") else ""
            imp = "❗ " if str(m.get("importance") or "") == "High" else ""
            cat = str(m.get("category") or "").strip()
            cat_tag = f"[{cat}] " if cat else ""
            t_cnt = thread_counts.get(int(m["id"]), 1)
            t_tag = f" ({t_cnt})" if t_cnt > 1 else ""
            sched = str(m.get("scheduled_at") or "").strip()
            sched_tag = f" ⏰{sched}" if sched else ""
            atts = []
            try:
                atts = json.loads(str(m.get("attachments_json") or "[]"))
            except ValueError:
                atts = []
            clip = "📎 " if atts else ""
            it = QListWidgetItem(f"{imp}{flag}{clip}{cat_tag}{mark}{m['subject']}{t_tag}{sched_tag}\n{m['sender']} — {m['sent_at']}")
            if not m["is_read"]:
                f = it.font()
                f.setBold(True)
                it.setFont(f)
            self.msg_list.addItem(it)
        f_lbl = next((tr(lbl[0], lbl[1], lbl[2], lang=self._lang) for fid, lbl in self._folder_specs if fid == self._cur_folder), self._cur_folder)
        self.status_metrics.setText(tr(f"{f_lbl}: {len(self._cur_msgs)} thư", f"{f_lbl}: {len(self._cur_msgs)} messages", f"{f_lbl}: {len(self._cur_msgs)}개", lang=self._lang))
        self._populate_folders(self._lang)

    def _on_msg_selected(self, row: int) -> None:
        if not (0 <= row < len(self._cur_msgs)):
            return
        m = self._cur_msgs[row]
        self._cur_msg_id = int(m["id"])
        was_unread = not bool(m.get("is_read"))
        self.store.set_message_read(self._cur_msg_id, True)
        m["is_read"] = 1
        if was_unread:
            self._populate_folders(self._lang)
        shown = {k: html.escape(str(m.get(k) or "")) for k in ("subject", "sender", "recipients", "cc", "sent_at")}
        cc_part = f" &nbsp;|&nbsp; CC: {shown['cc']}" if shown["cc"] else ""
        imp_badge = f" <span style='color:#C4314B;'>[{tr('Quan trọng cao', 'High Importance', '높은 중요도', lang=self._lang)}]</span>" if str(m.get("importance") or "") == "High" else ""
        cat_val = str(m.get("category") or "").strip()
        cat_col = self._CATEGORY_COLORS.get(cat_val, "#0F6CBD")
        cat_badge = f" <span style='background:{cat_col}; color:#FFFFFF; padding:1px 6px; border-radius:3px; font-size:8pt;'>{html.escape(cat_val)}</span>" if cat_val else ""
        thread_msgs = self.store.list_thread_messages(str(m.get("subject") or ""))
        thread_badge = (
            f" <span style='background:#EFF6FF; color:#0F6CBD; border:1px solid #BFDBFE; padding:1px 6px; border-radius:3px; font-size:8pt;'>💬 {len(thread_msgs)}</span>"
            if len(thread_msgs) > 1
            else ""
        )
        self.msg_hdr.setText(
            f"<b>{shown['subject']}</b>{imp_badge}{cat_badge}{thread_badge}<br>"
            + tr(
                f"Từ: {shown['sender']} &nbsp;|&nbsp; Tới: {shown['recipients']}{cc_part} &nbsp;|&nbsp; {shown['sent_at']}",
                f"From: {shown['sender']} &nbsp;|&nbsp; To: {shown['recipients']}{cc_part} &nbsp;|&nbsp; {shown['sent_at']}",
                f"보낸 사람: {shown['sender']} &nbsp;|&nbsp; 받는 사람: {shown['recipients']}{cc_part} &nbsp;|&nbsp; {shown['sent_at']}",
                lang=self._lang,
            )
        )
        atts = _attachment_names(m)
        if atts:
            self.msg_att_lbl.setText(tr("Đính kèm: ", "Attachments: ", "첨부 파일: ", lang=self._lang) + "  •  ".join(atts))
            self.msg_att_lbl.setVisible(True)
            has_stored = any(self.store.get_attachment_path(self._cur_msg_id, a) is not None for a in atts)
            self._save_att_btn.setVisible(has_stored)
        else:
            self.msg_att_lbl.setVisible(False)
            self._save_att_btn.setVisible(False)
        if m.get("is_html"):
            self.msg_body.setHtml(str(m["body"]))
        else:
            self.msg_body.setPlainText(str(m["body"]))
        if hasattr(self, "_rp_edit_draft_btn"):
            self._rp_edit_draft_btn.setVisible(str(m.get("folder") or "") == "Drafts")
        if hasattr(self, "_rp_thread_btn"):
            self._cur_thread_msgs = thread_msgs
            self._rp_thread_btn.setVisible(len(thread_msgs) > 1)
            self._rp_thread_btn.setText(f"💬 {len(thread_msgs)}")
        if hasattr(self, "_quick_reply_wrap"):
            self._quick_reply_wrap.setVisible(str(m.get("folder") or "") not in ("Drafts", "Trash"))

    def jump_to_message_id(self, msg_id: int) -> bool:
        """Select and display a message across folders (used by Conversation Thread Switcher)."""
        row = self.store.conn.execute("SELECT folder FROM messages WHERE id=?", (int(msg_id),)).fetchone()
        if row is None:
            return False
        target_folder = str(row[0] or "Inbox")
        self._cur_folder = target_folder
        self._mail_filter = "all"
        if hasattr(self, "mail_search"):
            self.mail_search.blockSignals(True)
            self.mail_search.clear()
            self.mail_search.blockSignals(False)
        self._refresh_mail()
        for idx, m in enumerate(self._cur_msgs):
            if int(m["id"]) == int(msg_id):
                self.msg_list.setCurrentRow(idx)
                return True
        return False

    def _show_thread_switcher(self) -> None:
        tmsgs = getattr(self, "_cur_thread_msgs", None) or []
        if len(tmsgs) <= 1:
            return
        menu = QMenu(self)
        acts: dict[Any, int] = {}
        for tm in tmsgs:
            mid = int(tm["id"])
            mark = "● " if mid == self._cur_msg_id else "   "
            lbl = f"{mark}[{tm.get('folder', '')}] {tm.get('sender', '')} — {tm.get('sent_at', '')}"
            acts[menu.addAction(lbl)] = mid
        chosen = menu.exec(self._rp_thread_btn.mapToGlobal(self._rp_thread_btn.rect().bottomLeft()))
        if chosen in acts:
            self.jump_to_message_id(acts[chosen])

    def manage_signatures_dialog(self) -> None:
        """Outlook 16 Signatures Manager dialog supporting multiple named signatures + default."""
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Quản lý Chữ ký Email — HMS-EMAIL", "Email Signatures — HMS-EMAIL", "이메일 서명 관리", lang=l))
        dlg.resize(480, 320)
        vl = QVBoxLayout(dlg)
        lst = QListWidget(dlg)
        vl.addWidget(lst, 1)
        fl = QFormLayout()
        name_in = QLineEdit(dlg)
        body_in = QPlainTextEdit(dlg)
        body_in.setFixedHeight(80)
        chk_def = QCheckBox(tr("Đặt làm chữ ký mặc định cho thư mới & trả lời nhanh", "Set as default signature", "기본 서명으로 설정", lang=l), dlg)
        chk_def.setChecked(True)
        fl.addRow(tr("Tên chữ ký:", "Signature name:", "서명 이름:", lang=l), name_in)
        fl.addRow(tr("Nội dung:", "Signature text:", "서명 내용:", lang=l), body_in)
        fl.addRow("", chk_def)
        vl.addLayout(fl)

        def _reload() -> None:
            lst.clear()
            for s in self.store.list_signatures():
                star = "★ " if s.get("is_default") else ""
                it = QListWidgetItem(f"{star}{s['name']}: {str(s['body_text']).splitlines()[0][:48] if s['body_text'] else ''}")
                it.setData(Qt.ItemDataRole.UserRole, s)
                lst.addItem(it)

        def _pick(it: QListWidgetItem) -> None:
            s = it.data(Qt.ItemDataRole.UserRole) or {}
            name_in.setText(str(s.get("name") or ""))
            body_in.setPlainText(str(s.get("body_text") or ""))
            chk_def.setChecked(bool(s.get("is_default")))

        lst.itemClicked.connect(_pick)
        _reload()
        brow = QHBoxLayout()
        save_b = QPushButton(tr("Lưu chữ ký", "Save Signature", "서명 저장", lang=l), dlg)
        save_b.setProperty("accent", True)
        del_b = QPushButton(tr("Xóa chọn", "Delete", "삭제", lang=l), dlg)
        close_b = QPushButton(tr("Đóng", "Close", "닫기", lang=l), dlg)
        save_b.clicked.connect(lambda: (self.store.save_signature(name_in.text().strip() or "Mặc định", body_in.toPlainText(), is_default=chk_def.isChecked()), _reload()))
        del_b.clicked.connect(lambda: (self.store.delete_signature(int((lst.currentItem().data(Qt.ItemDataRole.UserRole) or {}).get("id", 0))), _reload()) if lst.currentItem() else None)
        close_b.clicked.connect(dlg.accept)
        brow.addWidget(save_b)
        brow.addWidget(del_b)
        brow.addStretch(1)
        brow.addWidget(close_b)
        vl.addLayout(brow)
        dlg.exec()

    def send_quick_reply(self, reply_text: str | None = None) -> int:
        """Answer the active message and return the id of the copy kept: in Sent, or without an account in Drafts."""
        if self._cur_msg_id is None:
            return 0
        txt = (self.quick_reply_in.text() if reply_text is None else str(reply_text)).strip()
        if not txt:
            return 0
        cur = next((m for m in self._cur_msgs if int(m["id"]) == self._cur_msg_id), None)
        if cur is None:
            return 0
        orig_subj = str(cur.get("subject") or "(No Subject)")
        subj = orig_subj if orig_subj.lower().startswith("re:") else f"Re: {orig_subj}"
        acc = self.store.get_account() or {}
        sig = self.store.get_default_signature()
        body = f"{txt}\n\n--\n{sig}" if sig else txt
        body = f"{body}\n\n--- {cur.get('sender', '')} ({cur.get('sent_at', '')}) ---\n{self._body_text(cur)}"
        receiver = str(cur.get("sender") or "")
        if acc.get("smtp_host"):
            QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
            try:
                sent = self.store.send_smtp(receiver, subj, body, in_reply_to=self._message_id(cur))
            except Exception as exc:
                QApplication.restoreOverrideCursor()
                self._warn(
                    tr(f"CHƯA GỬI được trả lời: {exc}", f"The reply was NOT sent: {exc}", f"답장을 보내지 못했습니다: {exc}", lang=self._lang)
                )
                return 0
            QApplication.restoreOverrideCursor()
            new_id = sent.msg_id
            note = tr("Đã gửi trả lời nhanh", "Quick reply sent", "빠른 답장을 보냈습니다", lang=self._lang)
        else:
            new_id = self.store.add_message(folder="Drafts", subject=subj, sender="user@hms.local", recipients=receiver, body=body)
            note = tr(
                "CHƯA GỬI: chưa có tài khoản thư. Trả lời được giữ trong Thư nháp",
                "NOT SENT: no mail account is set up. The reply is kept in Drafts",
                "보내지 않음: 메일 계정이 없습니다. 답장은 임시 보관함에 있습니다",
                lang=self._lang,
            )
        if hasattr(self, "quick_reply_in"):
            self.quick_reply_in.clear()
        self._populate_folders(self._lang)
        # Re-render active header so conversation thread count increments immediately
        cur_row = self.msg_list.currentRow()
        if 0 <= cur_row < len(self._cur_msgs):
            self._on_msg_selected(cur_row)
        self.status_left.setText(note)
        return new_id

    def _warn(self, text: str, parent: QWidget | None = None) -> None:
        QMessageBox.warning(parent or self, "HMS-EMAIL", _box_text(text))

    @staticmethod
    def _body_text(msg: dict[str, Any]) -> str:
        body = str(msg.get("body") or "")
        return _html_to_text(body) if msg.get("is_html") else body

    @staticmethod
    def _message_id(msg: dict[str, Any]) -> str:
        """Older versions kept the Message-ID only as the identity of the stored mail."""
        uid = str(msg.get("uid") or "")
        return str(msg.get("message_id") or "") or (uid if uid.startswith("<") else "")

    def _open_mail_link(self, url: QUrl) -> None:
        """Show where a link of a mail really leads before the browser opens it."""
        address = url.toString()
        if url.scheme().lower() == "mailto":
            self._compose_dialog(to_prefill=url.path())
            return
        if address.startswith("#"):
            self.msg_body.scrollToAnchor(url.fragment())
            return
        if url.scheme().lower() not in ("http", "https"):
            if address:
                self._warn(
                    tr(
                        f"Liên kết này không dẫn đến trang web nên không được mở:\n{address}",
                        f"This link does not lead to a web page and was not opened:\n{address}",
                        f"웹 페이지가 아닌 링크라서 열지 않았습니다:\n{address}",
                        lang=self._lang,
                    )
                )
            return
        ans = QMessageBox.question(
            self,
            "HMS-EMAIL",
            _box_text(tr(f"Mở địa chỉ này trong trình duyệt?\n{address}", f"Open this address in the browser?\n{address}", f"브라우저에서 이 주소를 여시겠습니까?\n{address}", lang=self._lang)),
        )
        if ans == QMessageBox.StandardButton.Yes:
            QDesktopServices.openUrl(url)

    def _save_selected_attachment_dialog(self) -> None:
        if self._cur_msg_id is None:
            return
        cur = next((m for m in self._cur_msgs if m["id"] == self._cur_msg_id), None)
        if cur is None:
            return
        atts = _attachment_names(cur)
        avail = [a for a in atts if self.store.get_attachment_path(self._cur_msg_id, a) is not None]
        if not avail:
            return
        chosen_name = avail[0]
        if len(avail) > 1:
            nm, ok = QInputDialog.getItem(
                self,
                tr("Lưu tệp đính kèm", "Save Attachment", "첨부 파일 저장", lang=self._lang),
                tr("Chọn tệp:", "Select attachment:", "파일 선택:", lang=self._lang),
                avail,
                0,
                False,
            )
            if not ok or not nm:
                return
            chosen_name = nm
        dest, _ = QFileDialog.getSaveFileName(
            self,
            tr("Lưu tệp đính kèm", "Save Attachment", "첨부 파일 저장", lang=self._lang),
            file_name(chosen_name),
        )
        if not dest:
            return
        try:
            saved = self.store.save_attachment_to(self._cur_msg_id, chosen_name, Path(dest))
        except OSError as exc:
            self._report_file_error(tr("CHƯA LƯU ĐƯỢC tệp", "The file was NOT SAVED", "파일이 저장되지 않았습니다", lang=self._lang), Path(dest), exc)
            return
        if saved:
            self.status_left.setText(
                tr(f"Đã lưu tệp đính kèm: {Path(dest).name}", f"Saved attachment: {Path(dest).name}", f"첨부 파일 저장됨: {Path(dest).name}", lang=self._lang)
            )

    def set_reading_pane_mode(self, mode: str) -> str:
        clean = mode if mode in ("right", "bottom", "off") else "right"
        self._reading_pane_mode = clean
        if clean == "off":
            self._reading_pane.setVisible(False)
        else:
            self._reading_pane.setVisible(True)
            self._mail_body_split.setOrientation(
                Qt.Orientation.Horizontal if clean == "right" else Qt.Orientation.Vertical
            )
        return clean

    def _show_folder_context_menu(self, pos: QPoint) -> None:
        it = self.folder_list.itemAt(pos)
        if it is not None:
            self.folder_list.setCurrentItem(it)
        l = self._lang
        menu = QMenu(self)
        act_new = menu.addAction(tr("Tạo thư mục mới...", "New Folder...", "새 폴더...", lang=l))
        act_read = menu.addAction(tr("Đánh dấu tất cả đã đọc", "Mark All as Read", "모두 읽음으로 표시", lang=l))
        act_empty = None
        if self._cur_folder == "Trash":
            act_empty = menu.addAction(tr("Dọn sạch Thùng rác", "Empty Trash", "휴지통 비우기", lang=l))
        act_del_f = None
        if self._cur_folder in self.store.list_custom_folders():
            menu.addSeparator()
            act_del_f = menu.addAction(tr("Xóa thư mục này", "Delete Folder", "폴더 삭제", lang=l))
        chosen = menu.exec(self.folder_list.mapToGlobal(pos))
        if chosen is act_new:
            self._on_command("ol.new_folder")
        elif chosen is act_read:
            self._on_command("ol.mark_all_read")
        elif act_empty is not None and chosen is act_empty:
            self._on_command("ol.empty_trash")
        elif act_del_f is not None and chosen is act_del_f:
            self.delete_custom_folder(self._cur_folder)

    def open_draft_for_edit(self, msg_id: int | None = None) -> bool:
        """Re-open an existing Drafts message in the Compose dialog."""
        target_id = self._cur_msg_id if msg_id is None else int(msg_id)
        if target_id is None:
            return False
        cur = next((m for m in self._cur_msgs if int(m["id"]) == target_id and str(m.get("folder") or "") == "Drafts"), None)
        if cur is None:
            drafts = self.store.list_messages("Drafts")
            cur = next((m for m in drafts if int(m["id"]) == target_id), None)
        if cur is None:
            return False
        self._compose_dialog(draft_msg=cur)
        return True

    def promote_draft_to_sent(
        self,
        msg_id: int,
        *,
        subject: str | None = None,
        recipients: str | None = None,
        body: str | None = None,
    ) -> bool:
        """Update and promote a Draft message into the Sent folder without duplicating it."""
        drafts = self.store.list_messages("Drafts")
        cur = next((m for m in drafts if int(m["id"]) == int(msg_id)), None)
        if cur is None:
            return False
        atts = _attachment_names(cur)
        self.store.update_message(
            int(msg_id),
            folder="Sent",
            subject=(subject if subject is not None else str(cur.get("subject") or "(No Subject)")).strip() or "(No Subject)",
            sender=str(cur.get("sender") or "user@hms.local"),
            recipients=recipients if recipients is not None else str(cur.get("recipients") or ""),
            cc=str(cur.get("cc") or ""),
            bcc=str(cur.get("bcc") or ""),
            importance=str(cur.get("importance") or "Normal"),
            body=body if body is not None else str(cur.get("body") or ""),
            attachments=atts,
        )
        self._refresh_mail()
        return True

    def _on_msg_double_clicked(self, _item: QListWidgetItem) -> None:
        if self._cur_folder == "Drafts" and self._cur_msg_id is not None:
            self.open_draft_for_edit(self._cur_msg_id)

    def _compose_dialog(
        self,
        to_prefill: str = "",
        subj_prefill: str = "",
        body_prefill: str = "",
        *,
        draft_msg: dict[str, Any] | None = None,
        cc_prefill: str = "",
        html_prefill: str = "",
        attached: list[tuple[str, Path | None]] | None = None,
        in_reply_to: str = "",
    ) -> None:
        """Write a mail. ``attached`` are names and files to begin with, None for a file that is gone."""
        l = self._lang
        acc = self.store.get_account() or {}
        sig = self.store.get_default_signature()
        if draft_msg is not None:
            to_prefill = str(draft_msg.get("recipients") or "")
            subj_prefill = str(draft_msg.get("subject") or "")
            initial_body = str(draft_msg.get("body") or "")
            cc_prefill = str(draft_msg.get("cc") or "")
            bcc_prefill = str(draft_msg.get("bcc") or "")
            imp_prefill = str(draft_msg.get("importance") or "Normal")
            initial_is_html = bool(draft_msg.get("is_html"))
            attached = self._stored_attachments(draft_msg)
        else:
            initial_is_html = bool(html_prefill)
            initial_body = html_prefill or body_prefill
            if sig and initial_is_html:
                initial_body += "<p>--<br>" + html.escape(sig).replace("\n", "<br>") + "</p>"
            elif sig and sig not in initial_body:
                initial_body = (initial_body + "\n\n--\n" + sig) if initial_body else ("\n\n--\n" + sig)
            bcc_prefill = ""
            imp_prefill = "Normal"
        dlg = _ComposeDialog(self)
        dlg.setWindowTitle(
            tr("Sửa Thư nháp — HMS-EMAIL", "Edit Draft — HMS-EMAIL", "임시 보관함 편집 — HMS-EMAIL", lang=l)
            if draft_msg is not None
            else tr("Soạn thư — HMS-EMAIL", "Compose Email — HMS-EMAIL", "새 메일 작성 — HMS-EMAIL", lang=l)
        )
        dlg.resize(600, 480)
        vl = QVBoxLayout(dlg)
        fl = QFormLayout()
        to_in = QLineEdit(to_prefill, dlg)
        cc_in = QLineEdit(cc_prefill, dlg)
        bcc_in = QLineEdit(bcc_prefill, dlg)
        sub_in = QLineEdit(subj_prefill, dlg)
        imp_cb = QComboBox(dlg)
        imp_cb.addItem(tr("Bình thường", "Normal", "보통", lang=l), "Normal")
        imp_cb.addItem(tr("Quan trọng cao (!)", "High (!)", "높음 (!)", lang=l), "High")
        imp_cb.addItem(tr("Thấp", "Low", "낮음", lang=l), "Low")
        imp_idx = imp_cb.findData(imp_prefill)
        if imp_idx >= 0:
            imp_cb.setCurrentIndex(imp_idx)
        fl.addRow(tr("Tới:", "To:", "받는 사람:", lang=l), to_in)
        fl.addRow("CC:", cc_in)
        fl.addRow("BCC:", bcc_in)
        fl.addRow(tr("Tiêu đề:", "Subject:", "제목:", lang=l), sub_in)
        fl.addRow(tr("Độ quan trọng:", "Importance:", "중요도:", lang=l), imp_cb)
        tpl_cb = QComboBox(dlg)
        tpl_cb.addItem(tr("— Chọn mẫu thư nhanh —", "— Quick Email Templates —", "— 빠른 이메일 서식 —", lang=l), ("", ""))
        for t_label, t_subj, t_body in self.get_email_templates(l):
            tpl_cb.addItem(t_label, (t_subj, t_body))
        fl.addRow(tr("Mẫu nhanh:", "Template:", "서식:", lang=l), tpl_cb)
        vl.addLayout(fl)

        att_paths: list[Path] = [p for _, p in attached or [] if p is not None]
        att_missing: list[str] = [name for name, p in attached or [] if p is None]
        att_row = QHBoxLayout()
        att_btn = QPushButton(tr("Đính kèm tệp...", "Attach File...", "파일 첨부...", lang=l), dlg)
        att_lbl = QLabel(dlg)
        att_lbl.setTextFormat(Qt.TextFormat.PlainText)
        att_lbl.setWordWrap(True)
        att_clear = QPushButton(tr("Xóa", "Clear", "지우기", lang=l), dlg)
        att_clear.setFixedWidth(56)

        def _show_atts() -> None:
            gone = tr("không còn tệp", "file is gone", "파일 없음", lang=l)
            names = [p.name for p in att_paths] + [f"{name} ({gone})" for name in att_missing]
            att_lbl.setText(", ".join(names) or tr("Chưa có tệp đính kèm", "No attachments", "첨부 파일 없음", lang=l))

        def _pick_atts() -> None:
            files, _ = QFileDialog.getOpenFileNames(dlg, tr("Chọn tệp đính kèm", "Select Attachments", "첨부 파일 선택", lang=l))
            for fp in files:
                p = Path(fp)
                if p.is_file() and p not in att_paths:
                    att_paths.append(p)
            _show_atts()

        def _clear_atts() -> None:
            att_paths.clear()
            att_missing.clear()
            _show_atts()

        _show_atts()
        att_btn.clicked.connect(_pick_atts)
        att_clear.clicked.connect(_clear_atts)
        att_row.addWidget(att_btn)
        att_row.addWidget(att_lbl, 1)
        att_row.addWidget(att_clear)
        vl.addLayout(att_row)

        fmt_bar = QHBoxLayout()
        fmt_bar.setSpacing(4)
        html_mode_chk = QCheckBox(tr("Định dạng HTML", "Rich HTML", "HTML 서식", lang=l), dlg)
        html_mode_chk.setChecked(initial_is_html)
        body_in = _MailEdit(dlg)
        if initial_is_html:
            body_in.setHtml(initial_body)
        else:
            body_in.setPlainText(initial_body)

        def _html_mode_changed(on: bool) -> None:
            if not on:  # what is seen is what is sent
                cur = QTextCursor(body_in.document())
                text = body_in.toPlainText()
                cur.beginEditBlock()
                cur.select(QTextCursor.SelectionType.Document)
                cur.removeSelectedText()
                cur.setBlockFormat(QTextBlockFormat())
                cur.insertText(text, QTextCharFormat())
                cur.endEditBlock()

        html_mode_chk.toggled.connect(_html_mode_changed)
        body_in.on_rich_paste = lambda: html_mode_chk.setChecked(True)

        def _toggle_fmt(kind: str) -> None:
            html_mode_chk.setChecked(True)
            cur = body_in.textCursor()
            cf = QTextCharFormat()
            if kind == "bold":
                is_b = body_in.fontWeight() >= QFont.Weight.Bold
                cf.setFontWeight(QFont.Weight.Normal if is_b else QFont.Weight.Bold)
                cur.mergeCharFormat(cf)
                body_in.mergeCurrentCharFormat(cf)
            elif kind == "italic":
                cf.setFontItalic(not body_in.fontItalic())
                cur.mergeCharFormat(cf)
                body_in.mergeCurrentCharFormat(cf)
            elif kind == "underline":
                cf.setFontUnderline(not body_in.fontUnderline())
                cur.mergeCharFormat(cf)
                body_in.mergeCurrentCharFormat(cf)
            elif kind == "bullet":
                lf = QTextListFormat()
                lf.setStyle(QTextListFormat.Style.ListDisc)
                cur.createList(lf)
            elif kind == "color":
                col = QColorDialog.getColor(QColor("#0F6CBD"), dlg, tr("Màu chữ", "Text Color", "글자 색", lang=l))
                if col.isValid():
                    cf.setForeground(col)
                    cur.mergeCharFormat(cf)
                    body_in.mergeCurrentCharFormat(cf)
            elif kind == "link":
                url, ok_u = QInputDialog.getText(dlg, tr("Chèn liên kết", "Insert Link", "링크 삽입", lang=l), "URL:", text="https://")
                if ok_u and url.strip():
                    label = cur.selectedText().strip() or url.strip()
                    cur.insertHtml(f'<a href="{html.escape(url.strip())}">{html.escape(label)}</a>')

        for lbl_b, k_b, tip_b in (
            ("B", "bold", "Bold"),
            ("I", "italic", "Italic"),
            ("U", "underline", "Underline"),
            ("•", "bullet", "Bullet List"),
            ("A", "color", "Text Color"),
            ("🔗", "link", "Insert Link"),
        ):
            tb = QPushButton(lbl_b, dlg)
            tb.setFixedWidth(28)
            tb.setStyleSheet("QPushButton { padding: 2px 0px; }")
            tb.setToolTip(tip_b)
            tb.clicked.connect(lambda _c=False, k=k_b: _toggle_fmt(k))
            fmt_bar.addWidget(tb)
        fmt_bar.addSpacing(8)
        fmt_bar.addWidget(html_mode_chk)
        fmt_bar.addStretch(1)
        vl.addLayout(fmt_bar)
        vl.addWidget(body_in, 1)

        def _apply_quick_template(idx: int) -> None:
            if idx <= 0:
                return
            data = tpl_cb.itemData(idx)
            if isinstance(data, tuple) and len(data) == 2:
                t_subj, t_body = data
                if not sub_in.text().strip():
                    sub_in.setText(str(t_subj))
                full_b = str(t_body)
                if sig:
                    full_b = f"{full_b}\n\n--\n{sig}"
                body_in.setPlainText(full_b)
            tpl_cb.blockSignals(True)
            tpl_cb.setCurrentIndex(0)
            tpl_cb.blockSignals(False)

        tpl_cb.currentIndexChanged.connect(_apply_quick_template)
        row = QHBoxLayout()
        send_smtp = QPushButton(tr("Gửi SMTP ngay", "Send via SMTP", "SMTP로 바로 보내기", lang=l), dlg)
        send_smtp.setProperty("accent", True)
        save_draft_btn = QPushButton(tr("Lưu Thư nháp", "Save Draft", "임시 저장", lang=l), dlg)
        save_sent_btn = QPushButton(tr("Lưu vào Đã gửi (Offline)", "Save to Sent (Offline)", "보낸 편지함에 저장", lang=l), dlg)

        draft_id = int(draft_msg["id"]) if draft_msg is not None and draft_msg.get("id") is not None else None
        auto_id: int | None = None  # copy in Drafts for the case that the program stops
        auto_atts: list[Path] | None = None

        def _state() -> tuple[Any, ...]:
            fields = tuple(w.text() for w in (to_in, cc_in, bcc_in, sub_in))
            return (*fields, imp_cb.currentData(), html_mode_chk.isChecked(), body_in.toHtml(), tuple(att_paths), tuple(att_missing))

        def _keep(folder: str, msg_id: int | None, with_files: bool = True) -> int:
            """Write the mail into the mailbox, over ``msg_id`` if given."""
            use_html = html_mode_chk.isChecked()
            fields: dict[str, Any] = {
                "folder": folder,
                "subject": sub_in.text().strip() or "(No Subject)",
                "sender": acc.get("email") or "user@hms.local",
                "recipients": to_in.text().strip(),
                "cc": cc_in.text().strip(),
                "bcc": bcc_in.text().strip(),
                "importance": str(imp_cb.currentData() or "Normal"),
                "body": body_in.toHtml() if use_html else body_in.toPlainText(),
                "is_html": use_html,
                "attachments": [*unique_file_names([p.name for p in att_paths]), *att_missing],
            }
            files = [(p.name, p.read_bytes()) for p in att_paths] if with_files else []
            if msg_id is None:
                msg_id = self.store.add_message(**fields)
            else:
                self.store.update_message(msg_id, **fields)
            if with_files:
                self.store.set_attachments(msg_id, files, missing=att_missing)
            return msg_id

        def _drop_autosaved() -> None:
            nonlocal auto_id
            if auto_id is not None:
                self.store.purge_message(auto_id)
                auto_id = None

        def _autosave() -> None:
            nonlocal auto_id, auto_atts, saved_state
            now = _state()
            if now == saved_state:
                return
            try:
                auto_id = _keep("Drafts", auto_id, with_files=auto_atts != att_paths)
            except OSError:
                return  # an attachment was moved away; the user is told when sending or saving
            auto_atts = list(att_paths)
            saved_state = now

        def _do_send(mode: str) -> bool:
            after = ""
            try:
                if mode == "smtp":
                    if att_missing:
                        gone = ", ".join(att_missing)
                        raise FileNotFoundError(
                            tr(
                                f"Không còn tệp đính kèm: {gone}. Hãy bấm 'Xóa' rồi đính kèm lại.",
                                f"The attachment is gone: {gone}. Press 'Clear' and attach it again.",
                                f"첨부 파일이 없습니다: {gone}. '지우기'를 누른 후 다시 첨부하세요.",
                                lang=l,
                            )
                        )
                    sent = self.store.send_smtp(
                        to_in.text().strip(),
                        sub_in.text().strip(),
                        body_in.toPlainText(),
                        attachment_paths=att_paths,
                        cc_addr=cc_in.text().strip(),
                        bcc_addr=bcc_in.text().strip(),
                        importance=str(imp_cb.currentData() or "Normal"),
                        body_html=body_in.toHtml() if html_mode_chk.isChecked() else "",
                        in_reply_to=in_reply_to,
                    )
                    if sent.refused:
                        names = ", ".join(sent.refused)
                        after = tr(
                            f"Máy chủ KHÔNG nhận thư cho: {names}\nNhững người còn lại đã được gửi.",
                            f"The server did NOT accept the mail for: {names}\nIt was sent to the others.",
                            f"서버가 다음 수신자를 거부했습니다: {names}\n나머지 수신자에게는 보냈습니다.",
                            lang=l,
                        )
                    if not sent.files_kept:
                        after += "\n" + tr(
                            "Thư đã được gửi, nhưng chưa giữ được bản sao tệp đính kèm trong Đã gửi.",
                            "The mail was sent, but its attachments could not be kept in Sent.",
                            "메일은 보냈지만 첨부 파일 사본을 보낸 편지함에 저장하지 못했습니다.",
                            lang=l,
                        )
                    elif draft_id is not None:
                        self.store.purge_message(draft_id)
                else:
                    _keep("Drafts" if mode == "draft" else "Sent", draft_id)
            except Exception as exc:
                if mode == "smtp":
                    text = tr(f"Lỗi gửi SMTP: {exc}", f"SMTP error: {exc}", f"SMTP 전송 오류: {exc}", lang=l)
                else:
                    text = tr("CHƯA LƯU được thư: ", "The mail was NOT saved: ", "메일을 저장하지 못했습니다: ", lang=l) + explain_file_error(exc, l)
                self._warn(text, dlg)
                return False
            _drop_autosaved()
            dlg.accept()
            if after:
                self._warn(after.strip())
            self._refresh_mail()
            return True

        def _may_close() -> bool:
            if _state() != first_state:
                box = QMessageBox(dlg)
                box.setWindowTitle("HMS-EMAIL")
                box.setIcon(QMessageBox.Icon.Warning)
                box.setText(tr("Thư này chưa được gửi. Bạn có muốn giữ lại không?", "This mail was not sent. Do you want to keep it?", "이 메일은 아직 보내지 않았습니다. 보관하시겠습니까?", lang=l))
                keep_b = box.addButton(tr("Lưu Thư nháp", "Save Draft", "임시 저장", lang=l), QMessageBox.ButtonRole.AcceptRole)
                drop_b = box.addButton(tr("Bỏ thư", "Discard", "삭제", lang=l), QMessageBox.ButtonRole.DestructiveRole)
                back_b = box.addButton(tr("Viết tiếp", "Continue Writing", "계속 작성", lang=l), QMessageBox.ButtonRole.RejectRole)
                box.setDefaultButton(keep_b)
                box.setEscapeButton(back_b)
                box.exec()
                if box.clickedButton() is keep_b:
                    _do_send("draft")
                    return False  # saved and closed, or still open because it failed
                if box.clickedButton() is not drop_b:
                    return False
            _drop_autosaved()
            return True

        send_smtp.clicked.connect(lambda: _do_send("smtp"))
        save_draft_btn.clicked.connect(lambda: _do_send("draft"))
        save_sent_btn.clicked.connect(lambda: _do_send("sent"))
        row.addWidget(send_smtp)
        row.addWidget(save_draft_btn)
        row.addWidget(save_sent_btn)
        vl.addLayout(row)
        first_state = saved_state = _state()
        dlg.may_close = _may_close
        autosave = QTimer(dlg)
        autosave.timeout.connect(_autosave)
        autosave.start(60_000)
        dlg.exec()
        autosave.stop()

    def _stored_attachments(self, msg: dict[str, Any]) -> list[tuple[str, Path | None]]:
        return [(name, self.store.get_attachment_path(int(msg["id"]), name)) for name in _attachment_names(msg)]

    def _answer_mail(self, cur: dict[str, Any], cmd_id: str) -> None:
        """Open the compose window for a reply, a reply to everyone or a forward of ``cur``."""
        forward = cmd_id == "ol.forward"
        lines = [tr("--- Thư gốc ---", "--- Original Message ---", "--- 원본 메시지 ---", lang=self._lang)]
        for label, key in (
            (tr("Từ", "From", "보낸 사람", lang=self._lang), "sender"),
            (tr("Tới", "To", "받는 사람", lang=self._lang), "recipients"),
            ("CC", "cc"),
            (tr("Ngày", "Date", "날짜", lang=self._lang), "sent_at"),
            (tr("Tiêu đề", "Subject", "제목", lang=self._lang), "subject"),
        ):
            if cur.get(key):
                lines.append(f"{label}: {cur[key]}")
        body = str(cur.get("body") or "")
        quoted = {"html_prefill": "<p><br></p><p>" + "<br>".join(map(html.escape, lines)) + "</p>" + body} if cur.get("is_html") else {}
        text = "\n\n" + "\n".join(lines) + "\n\n" + body
        subject = str(cur.get("subject") or "")
        prefix = "Fwd: " if forward else "Re: "
        if not subject.lower().startswith(prefix.lower()):
            subject = prefix + subject
        to = cc = ""
        if cmd_id == "ol.reply_all":
            own = str((self.store.get_account() or {}).get("email") or "")
            to, cc = reply_all_addresses(str(cur.get("sender") or ""), str(cur.get("recipients") or ""), str(cur.get("cc") or ""), own)
        elif not forward:
            to = str(cur.get("sender") or "")
        self._compose_dialog(
            to,
            subject,
            text,
            cc_prefill=cc,
            attached=self._stored_attachments(cur) if forward else None,
            in_reply_to="" if forward else self._message_id(cur),
            **quoted,
        )

    def _account_dialog(self) -> None:
        l = self._lang
        acc = self.store.get_account() or {}
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Cấu hình Tài khoản IMAP / SMTP", "IMAP / SMTP Account Settings", "IMAP / SMTP 계정 설정", lang=l))
        fl = QFormLayout(dlg)
        email_in = QLineEdit(str(acc.get("email") or ""), dlg)
        imap_in = QLineEdit(str(acc.get("imap_host") or "imap.gmail.com"), dlg)
        imap_port = QSpinBox(dlg)
        imap_port.setRange(1, 65535)
        imap_port.setValue(int(acc.get("imap_port") or 993))
        smtp_in = QLineEdit(str(acc.get("smtp_host") or "smtp.gmail.com"), dlg)
        smtp_port = QSpinBox(dlg)
        smtp_port.setRange(1, 65535)
        smtp_port.setValue(int(acc.get("smtp_port") or 465))
        pw_in = QLineEdit(str(acc.get("password") or ""), dlg)
        pw_in.setEchoMode(QLineEdit.EchoMode.Password)
        ssl_chk = QCheckBox(tr("Dùng SSL/TLS", "Use SSL/TLS", "SSL/TLS 사용", lang=l), dlg)
        ssl_chk.setChecked(bool(acc.get("use_ssl", 1)))
        sig_in = QPlainTextEdit(str(acc.get("signature_html") or ""), dlg)
        sig_in.setFixedHeight(64)
        fl.addRow("Email:", email_in)
        fl.addRow("IMAP Host:", imap_in)
        fl.addRow("IMAP Port:", imap_port)
        fl.addRow("SMTP Host:", smtp_in)
        fl.addRow("SMTP Port:", smtp_port)
        fl.addRow(tr("Mật khẩu (lưu DPAPI):", "Password (DPAPI encrypted):", "비밀번호 (DPAPI 암호화):", lang=l), pw_in)
        fl.addRow(tr("Chữ ký tự động:", "Auto-Signature:", "자동 서명:", lang=l), sig_in)
        fl.addRow("", ssl_chk)
        own_cert_chk = QCheckBox(tr("Chấp nhận chứng chỉ tự ký", "Accept a self-signed certificate", "자체 서명 인증서 허용", lang=l), dlg)
        own_cert_chk.setChecked(bool(acc.get("allow_own_cert", 0)))
        own_cert_chk.setToolTip(
            tr(
                "Chỉ bật cho máy chủ riêng của công ty, sau khi đã hỏi người quản trị.\nChứng chỉ gặp ở lần kết nối đầu tiên sẽ được ghi nhớ; chứng chỉ khác sẽ bị từ chối.",
                "Only for your company's own server, after asking its administrator.\nThe certificate of the first connection is remembered; any other is refused.",
                "관리자에게 확인한 회사 자체 서버에만 사용하세요.\n첫 연결의 인증서를 기억하고 다른 인증서는 거부합니다.",
                lang=l,
            )
        )
        fl.addRow("", own_cert_chk)
        ok = QPushButton(tr("Lưu tài khoản", "Save Account", "계정 저장", lang=l), dlg)
        ok.setProperty("accent", True)
        ok.clicked.connect(dlg.accept)
        fl.addRow(ok)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.store.save_account(
                email_in.text().strip(),
                imap_in.text().strip(),
                imap_port.value(),
                smtp_in.text().strip(),
                smtp_port.value(),
                pw_in.text(),
                use_ssl=ssl_chk.isChecked(),
                signature=sig_in.toPlainText().strip(),
                allow_own_cert=own_cert_chk.isChecked(),
            )

    def _add_rule_dialog(self) -> None:
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Quản lý Luật lọc thư tự động", "Manage Auto Mail Rules", "자동 메일 규칙 관리", lang=l))
        dlg.resize(480, 380)
        vl = QVBoxLayout(dlg)
        vl.addWidget(QLabel(tr("<b>Luật hiện có:</b>", "<b>Existing Rules:</b>", "<b>기존 규칙:</b>", lang=l), dlg))
        rules_lw = QListWidget(dlg)
        rules_lw.setFixedHeight(120)

        def _reload_rules() -> None:
            rules_lw.clear()
            for r in self.store.list_rules():
                it = QListWidgetItem(f"#{r['id']} {r['name']}: [{r['field']} ∋ '{r['contains_text']}'] → {r['target_folder']}")
                it.setData(Qt.ItemDataRole.UserRole, int(r["id"]))
                rules_lw.addItem(it)

        _reload_rules()
        vl.addWidget(rules_lw)
        del_btn = QPushButton(tr("Xóa luật chọn", "Delete Selected Rule", "선택 규칙 삭제", lang=l), dlg)

        def _del_rule() -> None:
            it = rules_lw.currentItem()
            if it is not None:
                rid = it.data(Qt.ItemDataRole.UserRole)
                if isinstance(rid, int) and self.store.delete_rule(rid):
                    _reload_rules()

        del_btn.clicked.connect(_del_rule)
        vl.addWidget(del_btn)

        vl.addWidget(QLabel(tr("<b>Thêm luật mới:</b>", "<b>Add New Rule:</b>", "<b>새 규칙 추가:</b>", lang=l), dlg))
        fl = QFormLayout()
        name_in = QLineEdit(tr("Thư quan trọng", "Important Mail", "중요 메일", lang=l), dlg)
        field_cb = QComboBox(dlg)
        field_cb.addItems(["subject", "sender"])
        needle_in = QLineEdit(dlg)
        folder_cb = QComboBox(dlg)
        folder_cb.addItems(["Quan trọng", "Archive", "Trash", "Drafts"] + self.store.list_custom_folders())
        fl.addRow(tr("Tên luật:", "Rule name:", "규칙 이름:", lang=l), name_in)
        fl.addRow(tr("Kiểm tra trường:", "Match field:", "조건 필드:", lang=l), field_cb)
        fl.addRow(tr("Chứa từ khóa:", "Contains keyword:", "포함 키워드:", lang=l), needle_in)
        fl.addRow(tr("Chuyển vào thư mục:", "Move to folder:", "이동할 폴더:", lang=l), folder_cb)
        vl.addLayout(fl)
        btn_row = QHBoxLayout()
        add_btn = QPushButton(tr("+ Lưu luật mới", "+ Save New Rule", "+ 규칙 저장", lang=l), dlg)
        add_btn.setProperty("accent", True)

        def _save_rule() -> None:
            if needle_in.text().strip():
                self.store.add_rule(name_in.text().strip(), field_cb.currentText(), needle_in.text().strip(), folder_cb.currentText(), mark_flagged=True)
                needle_in.clear()
                _reload_rules()

        add_btn.clicked.connect(_save_rule)
        run_now_btn = QPushButton(tr("▶ Chạy luật lên Hộp thư đến", "▶ Run Rules on Inbox", "▶ 받은 편지함에 규칙 실행", lang=l), dlg)

        def _run_rules_click() -> None:
            cnt = self.run_rules_now()
            QMessageBox.information(
                dlg,
                "HMS-EMAIL",
                tr(
                    f"Đã áp dụng luật lọc lên {cnt} thư.",
                    f"Applied rules to {cnt} message(s).",
                    f"메일 {cnt}개에 규칙을 적용했습니다.",
                    lang=l,
                ),
            )

        run_now_btn.clicked.connect(_run_rules_click)
        close_btn = QPushButton(tr("Đóng", "Close", "닫기", lang=l), dlg)
        close_btn.clicked.connect(dlg.accept)
        btn_row.addWidget(add_btn)
        btn_row.addWidget(run_now_btn)
        btn_row.addWidget(close_btn)
        vl.addLayout(btn_row)
        dlg.exec()

    def _add_event_dialog(self) -> None:
        l = self._lang
        d_str = self.cal_widget.selectedDate().toString("yyyyMMdd")
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Tạo Lịch hẹn", "New Calendar Event", "새 일정 만들기", lang=l))
        fl = QFormLayout(dlg)
        sum_in = QLineEdit(dlg)
        st_in = QLineEdit(f"{d_str}T090000", dlg)
        en_in = QLineEdit(f"{d_str}T100000", dlg)
        loc_in = QLineEdit(dlg)
        rrule_cb = QComboBox(dlg)
        rrule_cb.addItem(tr("Không lặp", "None", "반복 안 함", lang=l), "")
        rrule_cb.addItem(tr("Hằng ngày", "Daily", "매일", lang=l), "FREQ=DAILY")
        rrule_cb.addItem(tr("Hằng tuần", "Weekly", "매주", lang=l), "FREQ=WEEKLY")
        rrule_cb.addItem(tr("Hằng tháng", "Monthly", "매월", lang=l), "FREQ=MONTHLY")
        rrule_cb.addItem(tr("Hằng năm", "Yearly", "매년", lang=l), "FREQ=YEARLY")
        rem_cb = QComboBox(dlg)
        for lbl, mins in (("Không nhắc", 0), ("5 phút trước", 5), ("15 phút trước", 15), ("30 phút trước", 30), ("1 giờ trước", 60)):
            rem_cb.addItem(lbl, mins)
        rem_cb.setCurrentIndex(2)
        st_cb = QComboBox(dlg)
        st_cb.addItems(["CONFIRMED", "TENTATIVE", "CANCELLED"])
        fl.addRow(tr("Tiêu đề:", "Title:", "제목:", lang=l), sum_in)
        fl.addRow(tr("Bắt đầu:", "Start:", "시작:", lang=l), st_in)
        fl.addRow(tr("Kết thúc:", "End:", "종료:", lang=l), en_in)
        fl.addRow(tr("Địa điểm:", "Location:", "위치:", lang=l), loc_in)
        fl.addRow(tr("Lặp lại:", "Recurrence:", "반복:", lang=l), rrule_cb)
        fl.addRow(tr("Nhắc trước:", "Reminder:", "미리 알림:", lang=l), rem_cb)
        fl.addRow(tr("Trạng thái:", "Status:", "상태:", lang=l), st_cb)
        ok = QPushButton(tr("Lưu lịch hẹn", "Save Event", "일정 저장", lang=l), dlg)
        ok.setProperty("accent", True)
        ok.clicked.connect(dlg.accept)
        fl.addRow(ok)
        if dlg.exec() == QDialog.DialogCode.Accepted and sum_in.text().strip():
            conflicts = self.store.find_event_conflicts(st_in.text().strip(), en_in.text().strip())
            if conflicts:
                c_titles = ", ".join(str(c.get("summary") or "") for c in conflicts[:3])
                ans = QMessageBox.question(
                    self,
                    tr("Cảnh báo trùng lịch hẹn", "Schedule Conflict Warning", "일정 충돌 경고", lang=l),
                    _box_text(tr(
                        f"Khung giờ này bị trùng với: {c_titles}.\nBạn vẫn muốn lưu sự kiện?",
                        f"This time overlaps with: {c_titles}.\nSave event anyway?",
                        f"다음 일정과 겹칩니다: {c_titles}.\n그래도 저장할까요?",
                        lang=l,
                    )),
                )
                if ans != QMessageBox.StandardButton.Yes:
                    return
            self.store.add_event(
                sum_in.text().strip(),
                st_in.text().strip(),
                en_in.text().strip(),
                loc_in.text().strip(),
                rrule=str(rrule_cb.currentData() or ""),
                reminder_min=int(rem_cb.currentData() or 0),
                status=st_cb.currentText(),
            )
            self._refresh_calendar()

    def bulk_mail_action(self, action: str, *, msg_ids: list[int] | None = None, target_folder: str = "") -> int:
        """Apply Outlook 16 multi-select bulk mail actions (mark_read, mark_unread, flag, unflag, move, delete)."""
        mids = list(msg_ids) if msg_ids is not None else self.selected_message_ids()
        if not mids:
            return 0
        act = action.strip().lower()
        affected = 0
        if act == "mark_read":
            affected = self.store.bulk_update_messages(mids, is_read=1)
        elif act == "mark_unread":
            affected = self.store.bulk_update_messages(mids, is_read=0)
        elif act == "flag":
            affected = self.store.bulk_update_messages(mids, flagged=1)
        elif act == "unflag":
            affected = self.store.bulk_update_messages(mids, flagged=0)
        elif act == "move" and target_folder.strip():
            affected = self.store.bulk_update_messages(mids, folder=target_folder.strip())
        elif act == "delete":
            affected = self.store.bulk_update_messages(mids, folder="Trash")
        if affected:
            self._refresh_mail()
            self.status_left.setText(
                tr(f"Đã cập nhật hàng loạt {affected} thư ({act})", f"Bulk updated {affected} message(s) ({act})", f"{affected}개 메일 일괄 처리 ({act})", lang=self._lang)
            )
        return affected

    def snooze_message(self, msg_id: int, until_iso: str) -> bool:
        """Snooze a message with a follow-up reminder timestamp."""
        ok = self.store.snooze_message(msg_id, until_iso)
        if ok:
            self._refresh_mail()
            self.status_left.setText(f"Snoozed #{msg_id} -> {until_iso}")
        return ok

    def configure_out_of_office(self, *, enabled: bool, subject: str, body: str) -> dict[str, Any]:
        """Configure Outlook 16 Out-of-Office automatic reply settings."""
        cfg = self.store.set_ooo_settings(enabled=enabled, subject=subject, body=body)
        self.status_left.setText(
            tr(
                f"Tự động trả lời (OOO): {'Bật' if cfg['enabled'] else 'Tắt'}",
                f"Out-of-Office Auto-Reply: {'ON' if cfg['enabled'] else 'OFF'}",
                f"부재중 자동 회신: {'켜짐' if cfg['enabled'] else '꺼짐'}",
                lang=self._lang,
            )
        )
        return cfg

    def get_out_of_office(self) -> dict[str, Any]:
        return self.store.get_ooo_settings()

    def save_all_message_attachments(self, msg_id: int, dest_dir: Path) -> list[Path]:
        """Save all attachments of ``msg_id`` into ``dest_dir`` in one step."""
        return self.store.save_all_attachments(msg_id, dest_dir)

    @staticmethod
    def _fold_vi(text: str) -> str:
        s = text.replace("đ", "d").replace("Đ", "D")
        return "".join(ch for ch in unicodedata.normalize("NFKD", s) if not unicodedata.combining(ch)).lower()

    def _refresh_calendar(self) -> None:
        if hasattr(self, "_cal_filter_chk") and self._cal_filter_chk.isChecked():
            d_iso = self.cal_widget.selectedDate().toString("yyyy-MM-dd")
            evs = self.store.expand_recurring_events(d_iso, d_iso)
        else:
            evs = self.store.list_events()
        q_ev = self._fold_vi(self.cal_search.text().strip()) if hasattr(self, "cal_search") else ""
        if q_ev:
            evs = [
                e for e in evs
                if q_ev in self._fold_vi(f"{e.get('summary', '')} {e.get('location', '')} {e.get('dtstart', '')}")
            ]
        self.events_table.setRowCount(len(evs))
        for r, ev in enumerate(evs):
            rec_tag = "🔁 " if str(ev.get("rrule") or "").strip() else ""
            rem_m = int(ev.get("reminder_min") or 0)
            rem_tag = f" ⏰{rem_m}m" if rem_m > 0 else ""
            for c, k in enumerate(("summary", "dtstart", "dtend", "location")):
                val = f"{rec_tag}{ev.get(k) or ''}{rem_tag}" if c == 0 else str(ev.get(k) or "")
                item = QTableWidgetItem(val)
                if c == 0:
                    item.setData(Qt.ItemDataRole.UserRole, int(ev["id"]))
                self.events_table.setItem(r, c, item)
        if hasattr(self, "cal_reminder_banner"):
            rems = self.store.upcoming_reminder_events(limit=3)
            if rems:
                summary_str = "  •  ".join(f"{e['summary']} ({e['dtstart']}, ⏰{e['reminder_min']}m)" for e in rems)
                self.cal_reminder_banner.setText(
                    tr(f"🔔 Nhắc lịch sắp tới: {summary_str}", f"🔔 Upcoming reminders: {summary_str}", f"🔔 예정된 알림: {summary_str}", lang=self._lang)
                )
                self.cal_reminder_banner.setVisible(True)
            else:
                self.cal_reminder_banner.setVisible(False)

    def _edit_event_dialog(self, row: int) -> None:
        it = self.events_table.item(row, 0)
        if it is None:
            return
        eid = it.data(Qt.ItemDataRole.UserRole)
        ev = self.store.get_event(eid) if isinstance(eid, int) else None
        if ev is None:
            return
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Sửa Lịch hẹn", "Edit Calendar Event", "일정 편집", lang=l))
        fl = QFormLayout(dlg)
        # The table shows extra marks and, for repeating events, the date of one occurrence
        sum_in = QLineEdit(str(ev["summary"] or ""), dlg)
        st_in = QLineEdit(str(ev["dtstart"] or ""), dlg)
        en_in = QLineEdit(str(ev["dtend"] or ""), dlg)
        loc_in = QLineEdit(str(ev["location"] or ""), dlg)
        fl.addRow(tr("Tiêu đề:", "Title:", "제목:", lang=l), sum_in)
        fl.addRow(tr("Bắt đầu:", "Start:", "시작:", lang=l), st_in)
        fl.addRow(tr("Kết thúc:", "End:", "종료:", lang=l), en_in)
        fl.addRow(tr("Địa điểm:", "Location:", "위치:", lang=l), loc_in)
        ok = QPushButton(tr("Cập nhật", "Update", "업데이트", lang=l), dlg)
        ok.setProperty("accent", True)
        ok.clicked.connect(dlg.accept)
        fl.addRow(ok)
        if dlg.exec() == QDialog.DialogCode.Accepted and sum_in.text().strip():
            self.store.update_event(eid, sum_in.text().strip(), st_in.text().strip(), en_in.text().strip(), loc_in.text().strip())
            self._refresh_calendar()

    def _delete_selected_event(self) -> None:
        row = self.events_table.currentRow()
        if row < 0:
            return
        it = self.events_table.item(row, 0)
        if it is not None:
            eid = it.data(Qt.ItemDataRole.UserRole)
            ev = self.store.get_event(eid) if isinstance(eid, int) else None
            if ev is None:
                return
            if str(ev["rrule"] or "").strip():
                name = str(ev["summary"] or "")
                ans = QMessageBox.question(
                    self,
                    tr("Xoá lịch lặp", "Delete Repeating Event", "반복 일정 삭제", lang=self._lang),
                    _box_text(tr(
                        f"Xoá tất cả các lần lặp của “{name}”?",
                        f"Delete every occurrence of “{name}”?",
                        f"“{name}”의 모든 반복 일정을 삭제할까요?",
                        lang=self._lang,
                    )),
                )
                if ans != QMessageBox.StandardButton.Yes:
                    return
            self.store.delete_event(eid)
            self._refresh_calendar()

    def _add_contact_dialog(self) -> None:
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Thêm Liên hệ mới", "Add New Contact", "새 연락처 추가", lang=l))
        fl = QFormLayout(dlg)
        n_in = QLineEdit(dlg)
        e_in = QLineEdit(dlg)
        p_in = QLineEdit(dlg)
        o_in = QLineEdit(dlg)
        t_in = QLineEdit(dlg)
        a_in = QLineEdit(dlg)
        b_in = QLineEdit(dlg)
        b_in.setPlaceholderText("YYYY-MM-DD")
        nt_in = QLineEdit(dlg)
        fl.addRow(tr("Họ tên:", "Full name:", "이름:", lang=l), n_in)
        fl.addRow("Email:", e_in)
        fl.addRow(tr("SĐT:", "Phone:", "전화:", lang=l), p_in)
        fl.addRow(tr("Công ty:", "Company:", "회사:", lang=l), o_in)
        fl.addRow(tr("Chức danh:", "Title:", "직함:", lang=l), t_in)
        fl.addRow(tr("Địa chỉ:", "Address:", "주소:", lang=l), a_in)
        fl.addRow(tr("Ngày sinh:", "Birthday:", "생일:", lang=l), b_in)
        fl.addRow(tr("Ghi chú:", "Notes:", "메모:", lang=l), nt_in)
        ok = QPushButton(tr("Lưu liên hệ", "Save Contact", "연락처 저장", lang=l), dlg)
        ok.setProperty("accent", True)
        ok.clicked.connect(dlg.accept)
        fl.addRow(ok)
        if dlg.exec() == QDialog.DialogCode.Accepted and n_in.text().strip():
            self.store.add_contact(
                n_in.text().strip(),
                e_in.text().strip(),
                p_in.text().strip(),
                o_in.text().strip(),
                t_in.text().strip(),
                address=a_in.text().strip(),
                notes=nt_in.text().strip(),
                birthday=b_in.text().strip(),
            )
            self._refresh_contacts()

    def _refresh_contacts(self) -> None:
        cs = self.store.list_contacts()
        q_c = self._fold_vi(self.contact_search.text().strip()) if hasattr(self, "contact_search") else ""
        if q_c:
            cs = [
                c for c in cs
                if q_c in self._fold_vi(
                    f"{c.get('full_name', '')} {c.get('email', '')} {c.get('phone', '')} {c.get('org', '')} {c.get('title', '')}"
                )
            ]
        self.contacts_table.setRowCount(len(cs))
        for r, c_obj in enumerate(cs):
            for c, k in enumerate(("full_name", "email", "phone", "org", "title")):
                item = QTableWidgetItem(str(c_obj.get(k) or ""))
                if c == 0:
                    item.setData(Qt.ItemDataRole.UserRole, int(c_obj["id"]))
                self.contacts_table.setItem(r, c, item)

    def _edit_contact_dialog(self, row: int) -> None:
        it = self.contacts_table.item(row, 0)
        if it is None:
            return
        cid = it.data(Qt.ItemDataRole.UserRole)
        contact = self.store.get_contact(cid) if isinstance(cid, int) else None
        if contact is None:
            return
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Sửa Liên hệ", "Edit Contact", "연락처 편집", lang=l))
        fl = QFormLayout(dlg)
        keys = ("full_name", "email", "phone", "org", "title", "address", "birthday")
        n_in, e_in, p_in, o_in, t_in, a_in, b_in = (QLineEdit(str(contact[k] or ""), dlg) for k in keys)
        nt_in = QPlainTextEdit(str(contact["notes"] or ""), dlg)
        nt_in.setFixedHeight(64)
        fl.addRow(tr("Họ tên:", "Full name:", "이름:", lang=l), n_in)
        fl.addRow("Email:", e_in)
        fl.addRow(tr("SĐT:", "Phone:", "전화:", lang=l), p_in)
        fl.addRow(tr("Công ty:", "Company:", "회사:", lang=l), o_in)
        fl.addRow(tr("Chức danh:", "Title:", "직함:", lang=l), t_in)
        fl.addRow(tr("Địa chỉ:", "Address:", "주소:", lang=l), a_in)
        fl.addRow(tr("Ngày sinh:", "Birthday:", "생일:", lang=l), b_in)
        fl.addRow(tr("Ghi chú:", "Notes:", "메모:", lang=l), nt_in)
        ok = QPushButton(tr("Cập nhật", "Update", "업데이트", lang=l), dlg)
        ok.setProperty("accent", True)
        ok.clicked.connect(dlg.accept)
        fl.addRow(ok)
        if dlg.exec() == QDialog.DialogCode.Accepted and n_in.text().strip():
            self.store.update_contact(
                cid,
                n_in.text(),
                e_in.text(),
                p_in.text(),
                o_in.text(),
                t_in.text(),
                address=a_in.text(),
                notes=nt_in.toPlainText(),
                birthday=b_in.text(),
            )
            self._refresh_contacts()

    def _delete_selected_contact(self) -> None:
        row = self.contacts_table.currentRow()
        if row < 0:
            return
        it = self.contacts_table.item(row, 0)
        if it is not None:
            cid = it.data(Qt.ItemDataRole.UserRole)
            if isinstance(cid, int):
                self.store.delete_contact(cid)
                self._refresh_contacts()

    def _show_contact_context_menu(self, pos: QPoint) -> None:
        row = self.contacts_table.currentRow()
        if row < 0:
            return
        l = self._lang
        menu = QMenu(self)
        act_mail = menu.addAction(tr("Soạn thư cho liên hệ này", "Email Contact", "이 연락처에 메일 보내기", lang=l))
        act_del = menu.addAction(tr("Xóa liên hệ", "Delete Contact", "연락처 삭제", lang=l))
        chosen = menu.exec(self.contacts_table.viewport().mapToGlobal(pos))
        if chosen is act_mail:
            email_it = self.contacts_table.item(row, 1)
            self._compose_dialog(to_prefill=email_it.text() if email_it else "")
        elif chosen is act_del:
            self._delete_selected_contact()

    def _add_task_inline(self) -> None:
        t = self.task_input.text().strip()
        if t:
            due = self.task_due_in.text().strip() if hasattr(self, "task_due_in") else ""
            prio = str(self.task_prio_cb.currentData() or "Normal") if hasattr(self, "task_prio_cb") else "Normal"
            self.store.add_task(t, due_date=due, priority=prio)
            self.task_input.clear()
            if hasattr(self, "task_due_in"):
                self.task_due_in.clear()
            self._refresh_tasks()

    def _refresh_tasks(self) -> None:
        self.tasks_list.blockSignals(True)
        try:
            self.tasks_list.clear()
            q_t = self._fold_vi(self.task_search.text().strip()) if hasattr(self, "task_search") else ""
            for t in self.store.list_tasks():
                prio = str(t.get("priority") or "Normal")
                due = str(t.get("due_date") or "").strip()
                if q_t and q_t not in self._fold_vi(f"{t.get('title', '')} {prio} {due}"):
                    continue
                prefix = "❗ " if prio == "High" else ""
                due_part = f" — 📅 {due}" if due else ""
                item = QListWidgetItem(f"{prefix}{t['title']} ({prio}){due_part}")
                item.setData(Qt.ItemDataRole.UserRole, int(t["id"]))
                item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                item.setCheckState(Qt.CheckState.Checked if t["completed"] else Qt.CheckState.Unchecked)
                self.tasks_list.addItem(item)
        finally:
            self.tasks_list.blockSignals(False)

    def _on_task_toggled(self, item: QListWidgetItem) -> None:
        tid = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(tid, int):
            self.store.toggle_task(tid, item.checkState() == Qt.CheckState.Checked)

    def _delete_selected_task(self) -> None:
        item = self.tasks_list.currentItem()
        if item is None:
            return
        tid = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(tid, int):
            self.store.delete_task(tid)
            self._refresh_tasks()

    def _edit_task_dialog(self, item: QListWidgetItem | None = None) -> None:
        target = item or self.tasks_list.currentItem()
        if target is None:
            return
        tid = target.data(Qt.ItemDataRole.UserRole)
        if not isinstance(tid, int):
            return
        cur = next((t for t in self.store.list_tasks() if int(t["id"]) == tid), None)
        if cur is None:
            return
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Sửa Công việc — HMS-EMAIL", "Edit Task — HMS-EMAIL", "작업 편집 — HMS-EMAIL", lang=l))
        fl = QFormLayout(dlg)
        title_in = QLineEdit(str(cur.get("title") or ""), dlg)
        due_in = QLineEdit(str(cur.get("due_date") or ""), dlg)
        prio_cb = QComboBox(dlg)
        prio_cb.addItem(tr("Bình thường", "Normal", "보통", lang=l), "Normal")
        prio_cb.addItem(tr("Cao (!)", "High (!)", "높음 (!)", lang=l), "High")
        prio_cb.addItem(tr("Thấp", "Low", "낮음", lang=l), "Low")
        pi = prio_cb.findData(str(cur.get("priority") or "Normal"))
        if pi >= 0:
            prio_cb.setCurrentIndex(pi)
        fl.addRow(tr("Nội dung:", "Task:", "내용:", lang=l), title_in)
        fl.addRow(tr("Hạn chót:", "Due date:", "마감일:", lang=l), due_in)
        fl.addRow(tr("Ưu tiên:", "Priority:", "우선 순위:", lang=l), prio_cb)
        ok_b = QPushButton(tr("Cập nhật", "Update", "업데이트", lang=l), dlg)
        ok_b.setProperty("accent", True)
        ok_b.clicked.connect(dlg.accept)
        fl.addRow(ok_b)
        if dlg.exec() == QDialog.DialogCode.Accepted and title_in.text().strip():
            self.store.update_task(tid, title_in.text(), due_in.text(), str(prio_cb.currentData() or "Normal"))
            self._refresh_tasks()

    def _show_task_context_menu(self, pos: QPoint) -> None:
        item = self.tasks_list.currentItem()
        if item is None:
            return
        l = self._lang
        menu = QMenu(self)
        act_edit = menu.addAction(tr("Sửa công việc...", "Edit Task...", "작업 편집...", lang=l))
        act_tog = menu.addAction(tr("Đổi trạng thái hoàn thành", "Toggle Completed", "완료 상태 전환", lang=l))
        act_del = menu.addAction(tr("Xóa việc", "Delete Task", "작업 삭제", lang=l))
        chosen = menu.exec(self.tasks_list.mapToGlobal(pos))
        if chosen is act_edit:
            self._edit_task_dialog(item)
        elif chosen is act_tog:
            nxt = Qt.CheckState.Unchecked if item.checkState() == Qt.CheckState.Checked else Qt.CheckState.Checked
            item.setCheckState(nxt)
        elif chosen is act_del:
            self._delete_selected_task()

    def _install_outlok_shortcuts(self) -> None:
        self._ol_shortcuts: list[QShortcut] = []

        def _sc(seq: str, cb) -> None:
            s = QShortcut(QKeySequence(seq), self)
            s.activated.connect(cb)
            self._ol_shortcuts.append(s)

        _sc("Ctrl+1", lambda: self._on_command("ol.nav_mail"))
        _sc("Ctrl+2", lambda: self._on_command("ol.nav_cal"))
        _sc("Ctrl+3", lambda: self._on_command("ol.nav_contacts"))
        _sc("Ctrl+4", lambda: self._on_command("ol.nav_tasks"))
        _sc("Ctrl+R", lambda: self._on_command("ol.reply"))
        _sc("Ctrl+Shift+R", lambda: self._on_command("ol.reply_all"))
        _sc("Ctrl+F", lambda: self._on_command("ol.forward"))
        _sc("Ctrl+D", self._delete_active_item)
        _sc("Ctrl+Q", self._mark_current_read)
        _sc("Ctrl+U", lambda: self._on_command("ol.mark_unread"))
        _sc("Ctrl+E", self._focus_mail_search)
        _sc("Ctrl+Shift+M", lambda: self._on_command("ol.new_mail"))
        _sc("F9", lambda: self._on_command("ol.sync"))

    def on_new_template(self, template_id: str) -> None:
        _ = template_id
        idx = self.mode_stack.currentIndex()
        if idx == 1:
            self._add_event_dialog()
        elif idx == 2:
            self._add_contact_dialog()
        elif idx == 3:
            self.task_input.setFocus()
        else:
            self._compose_dialog()

    def _focus_mail_search(self) -> None:
        self._on_command("ol.nav_mail")
        self.mail_search.setFocus()
        self.mail_search.selectAll()

    def _mark_current_read(self) -> None:
        mids = self.selected_message_ids()
        if mids:
            for mid in mids:
                self.store.set_message_read(mid, True)
            self._refresh_mail()

    def _delete_active_item(self) -> None:
        idx = self.mode_stack.currentIndex()
        if idx == 0:
            self._on_command("ol.delete")
        elif idx == 1:
            self._delete_selected_event()
        elif idx == 2:
            self._delete_selected_contact()
        elif idx == 3:
            self._delete_selected_task()

    def _show_msg_context_menu(self, pos: QPoint) -> None:
        it = self.msg_list.itemAt(pos)
        if it is not None and not it.isSelected():
            self.msg_list.setCurrentItem(it)
        mids = self.selected_message_ids()
        if not mids:
            return
        l = self._lang
        menu = QMenu(self)
        act_edit_draft = None
        if self._cur_folder == "Drafts":
            act_edit_draft = menu.addAction(tr("Sửa & Gửi thư nháp...", "Continue Editing Draft...", "임시 보관 편집...", lang=l))
            menu.addSeparator()
        act_rep = menu.addAction(tr("Trả lời (Ctrl+R)", "Reply (Ctrl+R)", "답장 (Ctrl+R)", lang=l))
        act_rep_all = menu.addAction(tr("Trả lời tất cả (Ctrl+Shift+R)", "Reply All (Ctrl+Shift+R)", "전체 답장 (Ctrl+Shift+R)", lang=l))
        act_fwd = menu.addAction(tr("Chuyển tiếp (Ctrl+F)", "Forward (Ctrl+F)", "전달 (Ctrl+F)", lang=l))
        menu.addSeparator()
        act_read = menu.addAction(tr("Đánh dấu đã đọc (Ctrl+Q)", "Mark as Read (Ctrl+Q)", "읽음으로 표시 (Ctrl+Q)", lang=l))
        act_unread = menu.addAction(tr("Đánh dấu chưa đọc (Ctrl+U)", "Mark as Unread (Ctrl+U)", "읽지 않음으로 표시 (Ctrl+U)", lang=l))
        act_flag = menu.addAction(tr("Gắn / Bỏ cờ", "Toggle Flag", "플래그 전환", lang=l))
        cat_menu = menu.addMenu(tr("Phân loại (Category)", "Categorize", "범주 지정", lang=l))
        cat_actions: dict[Any, str] = {}
        for cname in self._CATEGORY_COLORS:
            ca = cat_menu.addAction(cname)
            cat_actions[ca] = cname
        cat_menu.addSeparator()
        ca_clear = cat_menu.addAction(tr("Xóa phân loại", "Clear Category", "범주 지우기", lang=l))
        cat_actions[ca_clear] = ""
        menu.addSeparator()
        act_imp = menu.addAction(tr("Chuyển vào Quan trọng", "Move to Important", "중요 폴더로 이동", lang=l))
        act_arch = menu.addAction(tr("Lưu trữ (Archive)", "Archive", "보관", lang=l))
        act_inb = menu.addAction(tr("Chuyển về Hộp thư đến", "Move to Inbox", "받은 편지함으로 이동", lang=l))
        custom_move_actions: dict[Any, str] = {}
        custom_flds = self.store.list_custom_folders()
        if custom_flds:
            mv_menu = menu.addMenu(tr("Chuyển vào thư mục...", "Move to Folder...", "폴더로 이동...", lang=l))
            for cf in custom_flds:
                custom_move_actions[mv_menu.addAction(f"📁 {cf}")] = cf
        act_to_task = menu.addAction(tr("Tạo công việc từ thư này", "Create Task from Email", "메일에서 작업 만들기", lang=l))
        act_to_event = menu.addAction(tr("Tạo lịch hẹn từ thư này", "Create Event from Email", "메일에서 일정 만들기", lang=l))
        act_eml = menu.addAction(tr("Lưu dạng .eml...", "Save as .eml...", ".eml로 저장...", lang=l))
        menu.addSeparator()
        act_del = menu.addAction(tr("Xóa thư (Ctrl+D)", "Delete (Ctrl+D)", "삭제 (Ctrl+D)", lang=l))
        chosen = menu.exec(self.msg_list.mapToGlobal(pos))
        if act_edit_draft is not None and chosen is act_edit_draft:
            self.open_draft_for_edit()
        elif chosen is act_rep:
            self._on_command("ol.reply")
        elif chosen is act_rep_all:
            self._on_command("ol.reply_all")
        elif chosen is act_fwd:
            self._on_command("ol.forward")
        elif chosen is act_read:
            self._mark_current_read()
        elif chosen is act_unread:
            self._on_command("ol.mark_unread")
        elif chosen is act_flag:
            self._on_command("ol.flag")
        elif chosen in cat_actions:
            for mid in mids:
                self.store.set_message_category(mid, cat_actions[chosen])
            self._refresh_mail()
        elif chosen is act_imp:
            self._on_command("ol.move_important")
        elif chosen is act_arch:
            self._on_command("ol.archive")
        elif chosen is act_inb:
            self._on_command("ol.move_inbox")
        elif chosen in custom_move_actions:
            for mid in mids:
                self.store.move_message(mid, custom_move_actions[chosen])
            self._refresh_mail()
        elif chosen is act_to_task:
            self.create_task_from_current_mail()
        elif chosen is act_to_event:
            self.create_event_from_current_mail()
        elif chosen is act_eml:
            self._on_command("ol.export_eml")
        elif chosen is act_del:
            self._on_command("ol.delete")

    def _import_ics(self) -> None:
        p, _ = QFileDialog.getOpenFileName(
            self,
            tr("Nhập lịch .ics", "Import Calendar (.ics)", "일정 가져오기 (.ics)", lang=self._lang),
            "",
            "iCalendar (*.ics)",
        )
        if p:
            self.store.import_ics_file(Path(p))
            self._refresh_calendar()

    def _export_ics(self) -> None:
        p, _ = QFileDialog.getSaveFileName(
            self,
            tr("Xuất lịch .ics", "Export Calendar (.ics)", "일정 내보내기 (.ics)", lang=self._lang),
            "LichHen.ics",
            "iCalendar (*.ics)",
        )
        if p:
            self.store.export_ics_file(Path(p))

    def _import_vcf(self) -> None:
        p, _ = QFileDialog.getOpenFileName(
            self,
            tr("Nhập danh bạ .vcf", "Import Contacts (.vcf)", "연락처 가져오기 (.vcf)", lang=self._lang),
            "",
            "vCard (*.vcf)",
        )
        if p:
            self.store.import_vcf_file(Path(p))
            self._refresh_contacts()

    def _export_vcf(self) -> None:
        p, _ = QFileDialog.getSaveFileName(
            self,
            tr("Xuất danh bạ .vcf", "Export Contacts (.vcf)", "연락처 내보내기 (.vcf)", lang=self._lang),
            "DanhBa.vcf",
            "vCard (*.vcf)",
        )
        if p:
            self.store.export_vcf_file(Path(p))

    @staticmethod
    def get_email_templates(lang: str = "vi") -> list[tuple[str, str, str]]:
        """Return localized quick-compose email templates: (label, subject, body)."""
        return [
            (
                tr("Báo cáo tiến độ tuần", "Weekly Progress Update", "주간 진행 보고", lang=lang),
                tr("[Báo cáo] Cập nhật tiến độ công việc tuần", "[Report] Weekly Progress Update", "[보고] 주간 업무 진행 현황", lang=lang),
                tr(
                    "Kính gửi Anh/Chị,\n\nEm xin gửi báo cáo tiến độ công việc trong tuần như sau:\n1. Hạng mục hoàn thành:\n2. Hạng mục đang triển khai:\n3. Kế hoạch tuần tới:\n\nTrân trọng,",
                    "Hello,\n\nHere is our weekly progress update:\n1. Completed items:\n2. In progress:\n3. Next week's plan:\n\nBest regards,",
                    "안녕하세요,\n\n금주 업무 진행 현황을 공유드립니다:\n1. 완료 항목:\n2. 진행 중:\n3. 차주 계획:\n\n감사합니다.",
                    lang=lang,
                ),
            ),
            (
                tr("Xác nhận lịch họp", "Meeting Confirmation", "회의 일정 확인", lang=lang),
                tr("Xác nhận lịch họp dự án", "Project Meeting Confirmation", "프로젝트 회의 일정 확인", lang=lang),
                tr(
                    "Chào Anh/Chị,\n\nEm xin xác nhận lịch họp của chúng ta vào:\n- Thời gian:\n- Địa điểm / Liên kết:\n- Nội dung trao đổi:\n\nRất mong được gặp Anh/Chị đúng giờ.",
                    "Hello,\n\nConfirming our upcoming project meeting:\n- Date & Time:\n- Location / Link:\n- Agenda:\n\nLooking forward to speaking with you.",
                    "안녕하세요,\n\n예정된 회의 일정을 확인드립니다:\n- 일시:\n- 장소 / 링크:\n- 안건:\n\n감사합니다.",
                    lang=lang,
                ),
            ),
            (
                tr("Cảm ơn khách hàng", "Client Thank-You", "고객 감사 메일", lang=lang),
                tr("Cảm ơn Quý khách đã đồng hành cùng HMS", "Thank You for Partnering with HMS", "HMS와 함께해 주셔서 감사합니다", lang=lang),
                tr(
                    "Kính gửi Quý khách hàng,\n\nCảm ơn Quý khách đã tin tưởng và trao đổi cùng chúng tôi. Nếu cần hỗ trợ thêm thông tin, Quý khách vui lòng phản hồi trực tiếp qua email này.\n\nTrân trọng,",
                    "Dear Valued Client,\n\nThank you for your time and partnership. Please reply directly to this email if you need any further assistance.\n\nWarm regards,",
                    "고객님께,\n\n소중한 시간 내어 주셔서 감사합니다. 추가 지원이 필요하시면 언제든 회신해 주세요.\n\n감사합니다.",
                    lang=lang,
                ),
            ),
        ]

    def export_contacts_csv(self, dest: Path) -> int:
        return self.store.export_contacts_csv(dest)

    def import_contacts_csv(self, path: Path) -> int:
        n = self.store.import_contacts_csv(path)
        self._refresh_contacts()
        return n

    def _import_contacts_csv_dialog(self) -> None:
        p, _ = QFileDialog.getOpenFileName(
            self,
            tr("Nhập danh bạ CSV", "Import Contacts CSV", "연락처 CSV 가져오기", lang=self._lang),
            "",
            "CSV (*.csv)",
        )
        if p:
            n = self.import_contacts_csv(Path(p))
            self.status_left.setText(
                tr(f"Đã nhập {n} liên hệ từ CSV", f"Imported {n} contact(s) from CSV", f"CSV에서 연락처 {n}개 가져옴", lang=self._lang)
            )

    def _export_contacts_csv_dialog(self) -> None:
        p, _ = QFileDialog.getSaveFileName(
            self,
            tr("Xuất danh bạ CSV", "Export Contacts CSV", "연락처 CSV 내보내기", lang=self._lang),
            "DanhBa.csv",
            "CSV (*.csv)",
        )
        if p:
            n = self.export_contacts_csv(Path(p))
            self.status_left.setText(
                tr(f"Đã xuất {n} liên hệ ra CSV", f"Exported {n} contact(s) to CSV", f"연락처 {n}개 CSV 내보냄", lang=self._lang)
            )

    def _ribbon_actions(self) -> dict[str, Callable[[], object]]:
        """Buttons that call one function each; the longer ones are in the command function below."""
        return {
            **self._extra_actions(),
            "ol.new_event": self._add_event_dialog,
            "ol.new_contact": self._add_contact_dialog,
            "ol.new_task": self._new_task,
        }

    def _new_task(self) -> None:
        self._on_command("ol.nav_tasks")
        self.task_input.setFocus(Qt.FocusReason.OtherFocusReason)

    def _on_command(self, cmd_id: str) -> None:
        if (action := self._ribbon_actions().get(cmd_id)) is not None:
            action()
            return
        if cmd_id == "ol.new_mail":
            self._compose_dialog()
        elif cmd_id in ("ol.reply", "ol.reply_all", "ol.forward"):
            if self._cur_msg_id is not None:
                cur = next((m for m in self._cur_msgs if m["id"] == self._cur_msg_id), None)
                if cur:
                    self._answer_mail(cur, cmd_id)
        elif cmd_id == "ol.mark_unread":
            mids = self.selected_message_ids()
            if mids:
                for mid in mids:
                    self.store.set_message_read(mid, False)
                self._refresh_mail()
        elif cmd_id == "ol.flag":
            mids = self.selected_message_ids()
            if mids:
                by_id = {int(m["id"]): m for m in self._cur_msgs}
                first = by_id.get(mids[0])
                target_flag = not bool(first.get("flagged")) if first else True
                for mid in mids:
                    self.store.set_message_flagged(mid, target_flag)
                self._refresh_mail()
        elif cmd_id == "ol.new_folder":
            fname, ok = QInputDialog.getText(
                self,
                tr("Tạo Thư mục thư mới", "Create New Mail Folder", "새 메일 폴더 만들기", lang=self._lang),
                tr("Tên thư mục:", "Folder name:", "폴더 이름:", lang=self._lang),
            )
            if ok and fname.strip():
                self.create_custom_folder(fname.strip())
        elif cmd_id == "ol.move_important":
            mids = self.selected_message_ids()
            if mids:
                for mid in mids:
                    self.store.move_message(mid, "Quan trọng")
                self._refresh_mail()
        elif cmd_id == "ol.archive":
            mids = self.selected_message_ids()
            if mids:
                for mid in mids:
                    self.store.move_message(mid, "Archive")
                self._refresh_mail()
        elif cmd_id == "ol.move_inbox":
            mids = self.selected_message_ids()
            if mids:
                for mid in mids:
                    self.store.move_message(mid, "Inbox")
                self._refresh_mail()
        elif cmd_id == "ol.mark_all_read":
            n = self.store.mark_folder_all_read(self._cur_folder)
            self._refresh_mail()
            self.status_left.setText(tr(f"Đã đánh dấu đã đọc {n} thư", f"Marked {n} message(s) as read", f"{n}개 메일을 읽음으로 표시함", lang=self._lang))
        elif cmd_id == "ol.empty_trash":
            n = self.store.empty_trash()
            self._cur_msg_id = None
            self._refresh_mail()
            self.status_left.setText(tr(f"Đã xóa vĩnh viễn {n} thư trong Thùng rác", f"Permanently deleted {n} message(s) from Trash", f"휴지통에서 {n}개 메일 영구 삭제됨", lang=self._lang))
        elif cmd_id == "ol.reading_pane":
            order = ("right", "bottom", "off")
            nxt = order[(order.index(self._reading_pane_mode) + 1) % len(order)]
            self.set_reading_pane_mode(nxt)
            lbl = {"right": tr("Phải", "Right", "오른쪽", lang=self._lang), "bottom": tr("Dưới", "Bottom", "아래쪽", lang=self._lang), "off": tr("Tắt", "Off", "끄기", lang=self._lang)}[nxt]
            self.status_left.setText(tr(f"Khung đọc thư: {lbl}", f"Reading Pane: {lbl}", f"읽기 창: {lbl}", lang=self._lang))
        elif cmd_id in ("ol.sync", "ol.load_older"):
            self._receive_mail(older=cmd_id == "ol.load_older")
        elif cmd_id == "ol.delete":
            mids = self.selected_message_ids()
            if mids:
                for mid in mids:
                    self.store.delete_message(mid)
                self._cur_msg_id = None
                self._refresh_mail()
        elif cmd_id == "ol.nav_mail":
            self.mode_stack.setCurrentIndex(0)
            self._mod_buttons[0][0].setChecked(True)
            self.set_active_status_view("mail")
        elif cmd_id == "ol.nav_cal":
            self.mode_stack.setCurrentIndex(1)
            self._mod_buttons[1][0].setChecked(True)
            self.set_active_status_view("cal")
        elif cmd_id == "ol.nav_contacts":
            self.mode_stack.setCurrentIndex(2)
            self._mod_buttons[2][0].setChecked(True)
            self.set_active_status_view("con")
        elif cmd_id == "ol.nav_tasks":
            self.mode_stack.setCurrentIndex(3)
            self._mod_buttons[3][0].setChecked(True)
            self.set_active_status_view("tsk")
        elif cmd_id == "ol.import_eml":
            p, _ = QFileDialog.getOpenFileName(
                self,
                tr("Mở thư .eml / .msg", "Open Email (.eml / .msg)", "이메일 열기 (.eml / .msg)", lang=self._lang),
                "",
                "Email (*.eml *.msg)",
            )
            if p:
                self.on_load_file(Path(p))
        elif cmd_id == "ol.export_eml":
            self.save_document_as()
        elif cmd_id == "ol.add_rule":
            self._add_rule_dialog()
        elif cmd_id == "ol.account":
            self._account_dialog()

    def _receive_mail(self, *, older: bool = False) -> None:
        def progress(done: int, total: int) -> None:
            self.status_left.setText(tr(f"Đang tải thư {done + 1}/{total}...", f"Receiving mail {done + 1}/{total}...", f"메일 받는 중 {done + 1}/{total}...", lang=self._lang))
            QApplication.processEvents(QEventLoop.ProcessEventsFlag.ExcludeUserInputEvents)

        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            got = self.store.sync_imap(older=older, progress=progress)
            problem = ""
        except Exception as exc:
            problem = tr(f"Đồng bộ IMAP: {exc}", f"IMAP Sync: {exc}", f"IMAP 동기화: {exc}", lang=self._lang)
        finally:
            QApplication.restoreOverrideCursor()
        self._refresh_mail()  # also after a break: what came before it is there
        if problem:
            self.status_left.setText(tr("Nhận thư chưa xong", "Receiving mail did not finish", "메일 받기가 완료되지 않았습니다", lang=self._lang))
            QMessageBox.information(self, "HMS-EMAIL", _box_text(problem))
            return
        text = tr(f"Đã tải {got.new} thư mới", f"{got.new} new message(s)", f"새 메일 {got.new}개", lang=self._lang)
        if got.answered:
            text += tr(f" — đã tự trả lời {got.answered} người", f" — {got.answered} automatic reply(ies) sent", f" — 자동 회신 {got.answered}건", lang=self._lang)
        if got.older_left:
            text += tr(
                " — trên máy chủ còn thư cũ hơn (Gửi / Nhận → Tải thư cũ hơn)",
                " — older mail is still on the server (Send / Receive → Load Older Mail)",
                " — 서버에 이전 메일이 더 있습니다 (보내기/받기 → 이전 메일 받기)",
                lang=self._lang,
            )
        if got.missed:
            text += tr(f" — {got.missed} thư chưa tải được, sẽ thử lại", f" — {got.missed} not received, will be tried again", f" — {got.missed}개는 받지 못해 다시 시도합니다", lang=self._lang)
        self.status_left.setText(text)

    def _check_reminders(self) -> None:
        """Show a small window for each event whose reminder time has come."""
        if not self.isVisible():
            return
        l = self._lang
        for ev in self.store.due_reminders():
            key = str(ev["reminder_key"])
            if key in self._reminder_dialogs:
                continue
            dlg = QDialog(self)
            dlg.setWindowTitle(tr("🔔 Nhắc lịch — HMS-EMAIL", "🔔 Reminder — HMS-EMAIL", "🔔 알림 — HMS-EMAIL", lang=l))
            vl = QVBoxLayout(dlg)
            place = f"\n{ev['location']}" if ev.get("location") else ""
            lbl = QLabel(f"{ev['summary']}\n{str(ev['dtstart']).replace('T', ' ')[:16]}{place}", dlg)
            lbl.setTextFormat(Qt.TextFormat.PlainText)
            vl.addWidget(lbl)
            row = QHBoxLayout()
            later_b = QPushButton(tr("Nhắc lại sau 5 phút", "Remind me in 5 minutes", "5분 후 다시 알림", lang=l), dlg)
            close_b = QPushButton(tr("Đóng", "Close", "닫기", lang=l), dlg)
            later_b.clicked.connect(lambda _c=False, d=dlg: d.done(2))
            close_b.clicked.connect(dlg.reject)
            row.addWidget(later_b)
            row.addWidget(close_b)
            vl.addLayout(row)
            dlg.finished.connect(lambda result, k=key: self._reminder_answered(k, again=result == 2))
            self._reminder_dialogs[key] = dlg
            dlg.show()
            QApplication.beep()
            QApplication.alert(self)

    def _reminder_answered(self, key: str, *, again: bool) -> None:
        self.store.settle_reminder(key, _dt.datetime.now() + _dt.timedelta(minutes=5) if again else None)
        dlg = self._reminder_dialogs.pop(key, None)
        if dlg is not None:
            dlg.deleteLater()

    def on_load_file(self, path: Path) -> None:
        ext = path.suffix.lower()
        if ext == ".eml":
            self._show_message(self.store.import_eml_file(path))
        elif ext == ".msg":
            self._show_message(self.store.import_msg_file(path))
        elif ext == ".mbox":
            self.store.import_mbox_file(path)
            self.mode_stack.setCurrentIndex(0)
            self._refresh_mail()
        elif ext == ".ics":
            self.store.import_ics_file(path)
            self.mode_stack.setCurrentIndex(1)
            self._refresh_calendar()
        elif ext == ".vcf":
            self.store.import_vcf_file(path)
            self.mode_stack.setCurrentIndex(2)
            self._refresh_contacts()

    def _show_message(self, msg_id: int) -> None:
        self._on_command("ol.nav_mail")
        self.jump_to_message_id(msg_id)

    def save_document(self) -> bool:
        """Mail is kept in the mailbox all the time; saving means a file of the message being read."""
        return self.save_document_as()

    def save_document_as(self) -> bool:
        if self._cur_msg_id is None:
            self.status_left.setText(tr("Hãy chọn một thư để lưu", "Select a message to save", "저장할 메일을 선택하세요", lang=self._lang))
            return False
        chosen, _ = QFileDialog.getSaveFileName(
            self,
            tr("Lưu thư .eml", "Save Email (.eml)", "이메일 저장 (.eml)", lang=self._lang),
            "email.eml",
            "Email (*.eml)",
        )
        if not chosen:
            return False
        try:
            self.store.export_eml_file(self._cur_msg_id, Path(chosen))
        except OSError as exc:
            self._report_file_error(tr("CHƯA LƯU ĐƯỢC tệp", "The file was NOT SAVED", "파일이 저장되지 않았습니다", lang=self._lang), Path(chosen), exc)
            return False
        self.status_left.setText(tr(f"Đã lưu {Path(chosen).name}", f"Saved {Path(chosen).name}", f"{Path(chosen).name} 저장됨", lang=self._lang))
        self.close_backstage()
        return True

    def on_export_pdf(self, path: Path) -> None:
        self.write_pages_pdf(path)

    def print_pages(self, layout: QPageLayout, settings: dict[str, Any]) -> PrintPages | None:
        """The mail with its sender, receivers and attachments, or the list that the window shows."""
        mode = self.mode_stack.currentIndex()
        doc = _MailDocument()
        doc.setDefaultFont(QFont("Segoe UI", 10))
        if mode:
            return TablePages(layout, *self._list_for_paper(mode))
        msg = next((m for m in self._cur_msgs if int(m["id"]) == self._cur_msg_id), None)
        if msg is None:
            return None
        if msg.get("is_html"):
            doc.setHtml(str(msg["body"]))
        else:
            doc.setPlainText(str(msg["body"]))
        self._put_mail_head(doc, msg)
        return TextPages(layout, doc)

    def _put_mail_head(self, doc: QTextDocument, msg: dict[str, Any]) -> None:
        lines = [
            (tr("Từ", "From", "보낸 사람", lang=self._lang), msg.get("sender")),
            (tr("Tới", "To", "받는 사람", lang=self._lang), msg.get("recipients")),
            ("CC", msg.get("cc")),
            (tr("Ngày", "Date", "날짜", lang=self._lang), msg.get("sent_at")),
            (tr("Đính kèm", "Attachments", "첨부 파일", lang=self._lang), ", ".join(_attachment_names(msg))),
        ]
        rows = "".join(
            f"<tr><td style='color:#605E5C;padding-right:14px'>{name}:</td><td>{html.escape(str(value))}</td></tr>" for name, value in lines if value
        )
        cursor = QTextCursor(doc)
        cursor.insertBlock(QTextBlockFormat(), QTextCharFormat())
        cursor.movePosition(QTextCursor.MoveOperation.Start)
        cursor.setBlockFormat(QTextBlockFormat())
        cursor.insertHtml(f"<h2>{html.escape(str(msg.get('subject') or ''))}</h2><table cellspacing='0' cellpadding='2'>{rows}</table><hr>")

    def _list_for_paper(self, mode: int) -> tuple[str, list[str], list[tuple[Any, ...]]]:
        lang = self._lang
        title = tr("Tiêu đề", "Title", "제목", lang=lang)
        if mode == 1:
            rows = [(e["summary"], e["dtstart"], e["dtend"], e.get("location")) for e in self.store.list_events()]
            cols = [title, tr("Bắt đầu", "Start", "시작", lang=lang), tr("Kết thúc", "End", "종료", lang=lang), tr("Địa điểm", "Location", "위치", lang=lang)]
            return tr("Lịch", "Calendar", "일정", lang=lang), cols, rows
        if mode == 2:
            rows = [(c["full_name"], c.get("email"), c.get("phone"), c.get("org")) for c in self.store.list_contacts()]
            cols = [tr("Họ tên", "Name", "이름", lang=lang), "Email", tr("Điện thoại", "Phone", "전화", lang=lang), tr("Đơn vị", "Company", "회사", lang=lang)]
            return tr("Danh bạ", "Contacts", "연락처", lang=lang), cols, rows
        rows = [("☑" if k["completed"] else "☐", k["title"], k.get("due_date"), k.get("priority")) for k in self.store.list_tasks()]
        cols = ["", title, tr("Hạn", "Due", "마감일", lang=lang), tr("Ưu tiên", "Priority", "우선순위", lang=lang)]
        return tr("Việc cần làm", "Tasks", "작업", lang=lang), cols, rows

    # ── Round 18 Outlook 16: Conversation View, Scheduled Send & Quick Steps ──

    def set_conversation_grouping(self, enabled: bool) -> bool:
        """Toggle Outlook 16 'Show as Conversations' thread grouping in the mail list."""
        self._conversation_view = bool(enabled)
        self._refresh_mail()
        return self._conversation_view

    def schedule_send_message(
        self,
        *,
        subject: str,
        recipients: str,
        body: str,
        send_at_iso: str,
        sender: str = "me@hms.local",
        cc: str = "",
        importance: str = "Normal",
    ) -> int:
        """Queue a delayed-delivery message in Outbox until ``send_at_iso``."""
        mid = self.store.schedule_send_message(
            subject=subject,
            sender=sender,
            recipients=recipients,
            body=body,
            send_at_iso=send_at_iso,
            cc=cc,
            importance=importance,
        )
        self._refresh_mail()
        self.status_left.setText(f"Scheduled Outbox #{mid} @ {send_at_iso}")
        return mid

    def process_due_scheduled(self, now_iso: str | None = None) -> list[int]:
        """Deliver all due Outbox scheduled messages into Sent and refresh the mail list."""
        sent_ids = self.store.process_due_scheduled(now_iso=now_iso)
        self._refresh_mail()
        if sent_ids:
            self.status_left.setText(f"Delivered {len(sent_ids)} scheduled message(s)")
        return sent_ids

    def save_quick_step(self, name: str, actions: dict[str, Any]) -> str:
        return self.store.save_quick_step(name, actions)

    def run_quick_step(self, name: str, msg_id: int) -> dict[str, Any]:
        applied = self.store.run_quick_step(name, msg_id)
        self._refresh_mail()
        self.status_left.setText(f"Quick Step '{name}' -> #{msg_id}")
        return applied

    # ── Round 19 Outlook 16: .mbox Import/Export, AutoArchive & Storage Inspector ──

    def import_mbox_file(self, path: str | Path, folder: str = "Inbox") -> int:
        cnt = self.store.import_mbox_file(Path(path), folder=folder)
        self._refresh_mail()
        self.status_left.setText(f"Imported {cnt} message(s) from .mbox -> {folder}")
        return cnt

    def export_folder_mbox(self, folder: str, dest: str | Path) -> int:
        cnt = self.store.export_folder_mbox(folder, Path(dest))
        self.status_left.setText(f"Exported {cnt} message(s) from {folder} -> .mbox")
        return cnt

    def archive_older_than(self, cutoff_iso: str, *, source_folder: str = "Inbox", target_folder: str = "Archive") -> int:
        moved = self.store.archive_older_than(cutoff_iso, source_folder=source_folder, target_folder=target_folder)
        self._refresh_mail()
        self.status_left.setText(f"AutoArchive: moved {moved} message(s) -> {target_folder}")
        return moved

    def list_storage_stats(self) -> dict[str, Any]:
        return self.store.list_storage_stats()

    # ── Round 20 Outlook 16: Mail Templates, Focused Inbox & RFC 2047 MIME Header Decoding ──

    def save_mail_template(self, name: str, subject: str, body: str) -> str:
        saved = self.store.save_mail_template(name, subject, body)
        self.status_left.setText(f"Saved template '{saved}'")
        return saved

    def list_mail_templates(self) -> list[dict[str, str]]:
        return self.store.list_mail_templates()

    def render_mail_template(self, name: str, variables: dict[str, Any] | None = None) -> dict[str, str]:
        return self.store.render_mail_template(name, variables)

    def list_focused_messages(self, folder: str = "Inbox", *, bucket: str = "focused") -> list[dict[str, Any]]:
        return self.store.list_focused_messages(folder=folder, bucket=bucket)

    def decode_mime_header(self, raw: str) -> str:
        return self.store.decode_mime_header(raw)

    # ── Round 21 Outlook 16: Conversation Threads, Contact Deduplication & Mail Merge Drafts ──

    def list_conversation_threads(self, folder: str = "Inbox") -> list[dict[str, Any]]:
        return self.store.list_conversation_threads(folder=folder)

    def merge_duplicate_contacts(self) -> dict[str, int]:
        res = self.store.merge_duplicate_contacts()
        self._refresh_contacts()
        return res

    def create_mail_merge_drafts(
        self,
        template_name: str,
        recipients: list[dict[str, Any]],
        *,
        sender: str = "me@hms.local",
    ) -> list[int]:
        ids = self.store.create_mail_merge_drafts(template_name, recipients, sender=sender)
        self._refresh_mail()
        self.status_left.setText(f"Created {len(ids)} mail-merge draft(s) from '{template_name}'")
        return ids

    # ── Round 22 Outlook 16: Search Folders, Recurring Calendar Expansion & Safe/Blocked Junk Filter ──

    def save_search_folder(self, name: str, criteria: dict[str, Any]) -> str:
        saved = self.store.save_search_folder(name, criteria)
        self.status_left.setText(f"Saved Search Folder '{saved}'")
        return saved

    def list_search_folders(self) -> list[dict[str, Any]]:
        return self.store.list_search_folders()

    def run_search_folder(self, name: str) -> list[dict[str, Any]]:
        hits = self.store.run_search_folder(name)
        self.status_left.setText(f"Search Folder '{name}': {len(hits)} message(s)")
        return hits

    def expand_recurring_events(self, start_date: str, end_date: str) -> list[dict[str, Any]]:
        return self.store.expand_recurring_events(start_date, end_date)

    def add_junk_rule(self, kind: str, pattern: str) -> dict[str, str]:
        return self.store.add_junk_rule(kind, pattern)

    def apply_junk_filter(self, source_folder: str = "Inbox") -> int:
        moved = self.store.apply_junk_filter(source_folder=source_folder)
        if moved:
            self._refresh_mail()
        self.status_left.setText(f"Junk filter: moved {moved} message(s) -> Junk")
        return moved

    # ── Round 23 Outlook 16: Clean Up Conversation, RFC 5545 ICS RRULE/VALARM & Recall Scheduled Mail ──

    def cleanup_redundant_messages(self, folder: str = "Inbox", *, target_folder: str = "Trash") -> dict[str, Any]:
        res = self.store.cleanup_redundant_messages(folder=folder, target_folder=target_folder)
        if res["cleaned_count"]:
            self._refresh_mail()
        self.status_left.setText(f"Clean Up: removed {res['cleaned_count']} redundant message(s)")
        return res

    def export_calendar_ics(self, dest: str | Path) -> dict[str, Any]:
        return self.store.export_calendar_ics(dest)

    def import_calendar_ics(self, path: str | Path) -> int:
        cnt = self.store.import_calendar_ics(path)
        if cnt:
            self._refresh_calendar()
        self.status_left.setText(f"Imported {cnt} calendar event(s) from ICS")
        return cnt

    def recall_scheduled_message(self, msg_id: int) -> bool:
        ok = self.store.recall_scheduled_message(msg_id)
        if ok:
            self._refresh_mail()
            self.status_left.setText("Recalled scheduled message back to Drafts")
        return ok

    # ── Round 24 Outlook 16: OOF Window/Anti-Loop Policy, Read Receipts & Follow-Up Reminders ──

    def set_oof_policy(
        self,
        enabled: bool,
        internal_reply: str,
        external_reply: str = "",
        *,
        start_iso: str = "",
        end_iso: str = "",
        internal_domain: str = "hms.local",
    ) -> dict[str, Any]:
        pol = self.store.set_oof_policy(
            enabled,
            internal_reply,
            external_reply,
            start_iso=start_iso,
            end_iso=end_iso,
            internal_domain=internal_domain,
        )
        self.status_left.setText(f"OOF Policy: {'ON' if pol['enabled'] else 'OFF'}")
        return pol

    def get_oof_policy(self) -> dict[str, Any]:
        return self.store.get_oof_policy()

    def evaluate_oof_for_incoming(self, sender: str, *, now_iso: str | None = None) -> dict[str, Any]:
        return self.store.evaluate_oof_for_incoming(sender, now_iso=now_iso)

    def request_read_receipt(self, msg_id: int) -> bool:
        return self.store.request_read_receipt(msg_id)

    def record_read_receipt(self, msg_id: int, read_at_iso: str | None = None) -> bool:
        return self.store.record_read_receipt(msg_id, read_at_iso=read_at_iso)

    def list_read_receipt_status(self) -> list[dict[str, Any]]:
        return self.store.list_read_receipt_status()

    def set_followup_reminder(self, msg_id: int, remind_at_iso: str, note: str = "") -> dict[str, Any]:
        res = self.store.set_followup_reminder(msg_id, remind_at_iso, note=note)
        self._refresh_mail()
        self.status_left.setText(f"Reminder set #{msg_id} @ {remind_at_iso}")
        return res

    def list_due_reminders(self, now_iso: str | None = None) -> list[dict[str, Any]]:
        return self.store.list_due_reminders(now_iso=now_iso)

    def snooze_followup_reminder(self, msg_id: int, minutes: int = 30) -> str:
        nxt = self.store.snooze_followup_reminder(msg_id, minutes=minutes)
        if nxt:
            self.status_left.setText(f"Snoozed reminder #{msg_id} -> {nxt}")
        return nxt

    def dismiss_followup_reminder(self, msg_id: int) -> bool:
        ok = self.store.dismiss_followup_reminder(msg_id)
        if ok:
            self.status_left.setText(f"Dismissed reminder #{msg_id}")
        return ok

    # ── Round 25 Outlook 16 Parity: Meeting Invites/RSVP, Free/Busy, Voting Buttons & View Formatting ──

    def create_meeting_invite(self, subject: str, organizer: str, start_iso: str, end_iso: str, **kwargs: Any) -> dict[str, Any]:
        res = self.store.create_meeting_invite(subject, organizer, start_iso, end_iso, **kwargs)
        self.status_left.setText(f"Meeting created #{res['meeting_id']}: {res['subject']}")
        return res

    def respond_meeting_rsvp(self, meeting_id: int, attendee_email: str, status: str, *, comment: str = "") -> dict[str, Any]:
        return self.store.respond_meeting_rsvp(meeting_id, attendee_email, status, comment=comment)

    def get_meeting_attendance_summary(self, meeting_id: int) -> dict[str, Any]:
        return self.store.get_meeting_attendance_summary(meeting_id)

    def check_free_busy_conflicts(self, start_iso: str, end_iso: str, *, exclude_meeting_id: int | None = None) -> list[dict[str, Any]]:
        return self.store.check_free_busy_conflicts(start_iso, end_iso, exclude_meeting_id=exclude_meeting_id)

    def set_voting_options(self, msg_id: int, options: list[str]) -> list[str]:
        res = self.store.set_voting_options(msg_id, options)
        self.status_left.setText(f"Voting buttons set on #{msg_id}: {', '.join(res)}")
        return res

    def cast_voting_response(self, msg_id: int, voter_email: str, choice: str) -> dict[str, Any]:
        return self.store.cast_voting_response(msg_id, voter_email, choice)

    def tally_voting_responses(self, msg_id: int) -> dict[str, Any]:
        return self.store.tally_voting_responses(msg_id)

    def add_view_formatting_rule(self, name: str, field: str, contains_value: str, **kwargs: Any) -> dict[str, Any]:
        res = self.store.add_view_formatting_rule(name, field, contains_value, **kwargs)
        self._refresh_mail()
        return res

    def list_view_formatting_rules(self) -> list[dict[str, Any]]:
        return self.store.list_view_formatting_rules()

    def evaluate_message_style(self, message: dict[str, Any]) -> dict[str, Any]:
        return self.store.evaluate_message_style(message)

    # ── Round 26 Outlook 16 Wrappers ─────────────────────────────────────

    def set_retention_policy(self, folder: str, max_age_days: int = 90, **kwargs: Any) -> dict[str, Any]:
        res = self.store.set_retention_policy(folder, max_age_days, **kwargs)
        self.status_left.setText(f"Retention policy: {res['folder']} > {res['max_age_days']}d -> {res['action']}")
        return res

    def list_retention_policies(self) -> list[dict[str, Any]]:
        return self.store.list_retention_policies()

    def run_retention_sweep(self, *, now_iso: str | None = None, dry_run: bool = False) -> dict[str, Any]:
        res = self.store.run_retention_sweep(now_iso=now_iso, dry_run=dry_run)
        if not dry_run and res.get("affected_count"):
            self._refresh_mail()
        self.status_left.setText(f"Retention sweep: {res['affected_count']} message(s)")
        return res

    def set_sender_focus_override(self, sender_pattern: str, bucket: str = "focused") -> dict[str, str]:
        return self.store.set_sender_focus_override(sender_pattern, bucket=bucket)

    def list_sender_focus_overrides(self) -> list[dict[str, str]]:
        return self.store.list_sender_focus_overrides()

    def classify_message_focus(self, message: dict[str, Any]) -> str:
        return self.store.classify_message_focus(message)

    def set_mailbox_delegate(self, delegate_email: str, **kwargs: Any) -> dict[str, Any]:
        return self.store.set_mailbox_delegate(delegate_email, **kwargs)

    def list_mailbox_delegates(self) -> list[dict[str, Any]]:
        return self.store.list_mailbox_delegates()

    def remove_mailbox_delegate(self, delegate_email: str) -> bool:
        return self.store.remove_mailbox_delegate(delegate_email)

    def check_delegate_permission(self, delegate_email: str, folder: str, required_level: str = "reviewer") -> bool:
        return self.store.check_delegate_permission(delegate_email, folder, required_level=required_level)

    def ignore_conversation_thread(self, subject: str, *, move_existing: bool = True) -> dict[str, Any]:
        res = self.store.ignore_conversation_thread(subject, move_existing=move_existing)
        if res.get("moved_count"):
            self._refresh_mail()
        return res

    def unignore_conversation_thread(self, subject: str) -> bool:
        return self.store.unignore_conversation_thread(subject)

    def list_ignored_threads(self) -> list[str]:
        return self.store.list_ignored_threads()

    def route_ignored_incoming(self, subject: str, sender: str, recipients: str, body: str) -> dict[str, Any]:
        res = self.store.route_ignored_incoming(subject, sender, recipients, body)
        self._refresh_mail()
        return res

    # ── Round 27 Outlook 16 Wrappers ─────────────────────────────────────

    def save_email_template(self, name: str, subject: str, body: str, **kwargs: Any) -> dict[str, str]:
        return self.store.save_email_template(name, subject, body, **kwargs)

    def list_email_templates(self) -> list[dict[str, str]]:
        return self.store.list_email_templates()

    def render_email_template(self, name: str, variables: dict[str, Any] | None = None) -> dict[str, str]:
        return self.store.render_email_template(name, variables=variables)

    def delete_email_template(self, name: str) -> bool:
        return self.store.delete_email_template(name)

    def save_quick_part(self, name: str, content: str, **kwargs: Any) -> dict[str, str]:
        return self.store.save_quick_part(name, content, **kwargs)

    def list_quick_parts(self, category: str | None = None) -> list[dict[str, str]]:
        return self.store.list_quick_parts(category=category)

    def delete_quick_part(self, name: str) -> bool:
        return self.store.delete_quick_part(name)

    def audit_mailbox_storage(self) -> dict[str, Any]:
        return self.store.audit_mailbox_storage()

    def find_large_messages(self, *, min_bytes: int = 10240) -> list[dict[str, Any]]:
        return self.store.find_large_messages(min_bytes=min_bytes)

    def purge_old_trash(self, **kwargs: Any) -> dict[str, Any]:
        res = self.store.purge_old_trash(**kwargs)
        if res.get("purged_count"):
            self._refresh_mail()
        return res

    # ── Round 28 Outlook Pro Parity Wrappers ──

    def create_contact_group(self, name: str, description: str = "", members: list[str] | None = None) -> dict[str, Any]:
        return self.store.create_contact_group(name, description=description, members=members)

    def add_contact_group_member(self, group_name: str, email: str, display_name: str = "") -> bool:
        return self.store.add_contact_group_member(group_name, email, display_name=display_name)

    def list_contact_groups(self) -> list[dict[str, Any]]:
        return self.store.list_contact_groups()

    def expand_contact_group_recipients(self, group_name: str) -> list[str]:
        return self.store.expand_contact_group_recipients(group_name)

    def delete_contact_group(self, group_name: str) -> bool:
        return self.store.delete_contact_group(group_name)

    def analyze_response_sla(self, **kwargs: Any) -> dict[str, Any]:
        return self.store.analyze_response_sla(**kwargs)

    def set_signature_routing_rule(self, **kwargs: Any) -> dict[str, Any]:
        return self.store.set_signature_routing_rule(**kwargs)

    def list_signature_routing_rules(self) -> list[dict[str, Any]]:
        return self.store.list_signature_routing_rules()

    def resolve_signature_for_recipient(self, recipient_email: str, *, internal_domain: str = "hms.vn") -> dict[str, Any]:
        return self.store.resolve_signature_for_recipient(recipient_email, internal_domain=internal_domain)

    def find_available_meeting_slots(self, **kwargs: Any) -> list[dict[str, Any]]:
        return self.store.find_available_meeting_slots(**kwargs)

    # ── Round 29 Outlook Pro Parity Wrappers ──

    def summarize_conversation_thread(self, subject: str) -> dict[str, Any]:
        return self.store.summarize_conversation_thread(subject)

    def inspect_message_authentication(self, raw_headers_or_eml: str, *, body_html: str = "") -> dict[str, Any]:
        return self.store.inspect_message_authentication(raw_headers_or_eml, body_html=body_html)

    def add_recurring_task(
        self,
        title: str,
        due_date: str,
        recurrence: str = "weekly",
        *,
        interval_n: int = 1,
        notes: str = "",
    ) -> dict[str, Any]:
        return self.store.add_recurring_task(title, due_date, recurrence, interval_n=interval_n, notes=notes)

    def complete_recurring_task_spawn_next(self, task_id: int) -> dict[str, Any]:
        return self.store.complete_recurring_task_spawn_next(task_id)

    def get_contact_interaction_timeline(self, email: str) -> dict[str, Any]:
        return self.store.get_contact_interaction_timeline(email)

    # ── Round 30 Outlook Pro Parity Wrappers ──

    def export_calendar_ics_feed(self, dest_ics: str | Path, *, calendar_name: str = "HMS-EMAIL") -> dict[str, Any]:
        return self.store.export_calendar_ics_feed(dest_ics, calendar_name=calendar_name)

    def export_contacts_vcard_bundle(self, dest_vcf: str | Path) -> dict[str, Any]:
        return self.store.export_contacts_vcard_bundle(dest_vcf)

    def import_contacts_vcard_bundle(self, src_vcf: str | Path, *, deduplicate: bool = True) -> dict[str, int]:
        res = self.store.import_contacts_vcard_bundle(src_vcf, deduplicate=deduplicate)
        if res.get("imported") and hasattr(self, "_refresh_contacts"):
            self._refresh_contacts()
        return res

    def build_inbox_digest_report(self, *, since_iso: str = "", reference_date: str = "") -> dict[str, Any]:
        return self.store.build_inbox_digest_report(since_iso=since_iso, reference_date=reference_date)

    def apply_bulk_cleanup_rules(
        self,
        *,
        folder: str = "Inbox",
        deduplicate_exact: bool = True,
        delete_older_than_iso: str = "",
        move_sender_domain_map: dict[str, str] | None = None,
    ) -> dict[str, int]:
        res = self.store.apply_bulk_cleanup_rules(
            folder=folder,
            deduplicate_exact=deduplicate_exact,
            delete_older_than_iso=delete_older_than_iso,
            move_sender_domain_map=move_sender_domain_map,
        )
        if res.get("total_affected"):
            self._refresh_mail()
        return res

    # ── Round 31 Outlook Pro Parity Wrappers ──

    def schedule_delayed_send(
        self,
        subject: str,
        recipients: str,
        body: str,
        send_after_iso: str,
        *,
        cc: str = "",
        importance: str = "Normal",
        sender: str = "me@hms.local",
    ) -> dict[str, Any]:
        return self.store.schedule_delayed_send(
            subject,
            recipients,
            body,
            send_after_iso,
            cc=cc,
            importance=importance,
            sender=sender,
        )

    def dispatch_due_scheduled_messages(self, now_iso: str = "") -> dict[str, Any]:
        res = self.store.dispatch_due_scheduled_messages(now_iso=now_iso)
        if res.get("dispatched_count"):
            self._refresh_mail()
        return res

    def detect_attachment_and_follow_up_reminders(
        self,
        subject: str,
        body: str,
        *,
        attachments: list[str] | None = None,
    ) -> dict[str, Any]:
        return self.store.detect_attachment_and_follow_up_reminders(subject, body, attachments=attachments)

    def compute_communication_network_graph(self, *, limit_edges: int = 50) -> dict[str, Any]:
        return self.store.compute_communication_network_graph(limit_edges=limit_edges)

    def export_mailbox_compliance_archive(
        self,
        dest_zip: str | Path,
        *,
        folder: str | None = None,
        since_iso: str = "",
    ) -> dict[str, Any]:
        return self.store.export_mailbox_compliance_archive(dest_zip, folder=folder, since_iso=since_iso)

    # ── Round 32 Outlook Pro Parity Wrappers ──

    def compute_response_time_and_sla_metrics(self, *, sla_hours: float = 24.0) -> dict[str, Any]:
        return self.store.compute_response_time_and_sla_metrics(sla_hours=sla_hours)

    def deduplicate_and_merge_contacts(self, *, dry_run: bool = True) -> dict[str, Any]:
        res = self.store.deduplicate_and_merge_contacts(dry_run=dry_run)
        if not dry_run and res.get("removed_count"):
            if hasattr(self, "_refresh_contacts"):
                self._refresh_contacts()
        return res

    def compute_calendar_focus_time_and_heatmap(
        self,
        *,
        start_date: str = "",
        days: int = 7,
        work_start_hour: int = 9,
        work_end_hour: int = 18,
    ) -> dict[str, Any]:
        return self.store.compute_calendar_focus_time_and_heatmap(
            start_date=start_date,
            days=days,
            work_start_hour=work_start_hour,
            work_end_hour=work_end_hour,
        )

    def export_mailbox_to_csv(self, dest_csv: str | Path, *, folder: str | None = None) -> dict[str, Any]:
        return self.store.export_mailbox_to_csv(dest_csv, folder=folder)

    # ── Round 33 Outlook Pro Parity Wrappers ──

    def set_out_of_office_auto_reply(
        self,
        *,
        enabled: bool = True,
        start_iso: str = "",
        end_iso: str = "",
        subject_prefix: str = "Automatic Reply: ",
        body: str = "I am currently out of office.",
        external_enabled: bool = False,
    ) -> dict[str, Any]:
        return self.store.set_out_of_office_auto_reply(
            enabled=enabled,
            start_iso=start_iso,
            end_iso=end_iso,
            subject_prefix=subject_prefix,
            body=body,
            external_enabled=external_enabled,
        )

    def evaluate_out_of_office_reply(
        self,
        sender: str,
        subject: str,
        *,
        now_iso: str = "",
    ) -> dict[str, Any]:
        return self.store.evaluate_out_of_office_reply(sender, subject, now_iso=now_iso)

    def generate_ics_calendar_invite(
        self,
        dest_ics: str | Path,
        *,
        summary: str,
        dtstart: str,
        dtend: str,
        organizer_email: str,
        attendee_emails: list[str],
        location: str = "",
        description: str = "",
        method: str = "REQUEST",
    ) -> dict[str, Any]:
        res = self.store.generate_ics_calendar_invite(
            dest_ics,
            summary=summary,
            dtstart=dtstart,
            dtend=dtend,
            organizer_email=organizer_email,
            attendee_emails=attendee_emails,
            location=location,
            description=description,
            method=method,
        )
        if hasattr(self, "_refresh_calendar"):
            self._refresh_calendar()
        return res

    def classify_and_triage_inbox_priority(self) -> dict[str, Any]:
        return self.store.classify_and_triage_inbox_priority()

    def archive_old_messages(
        self,
        *,
        older_than_days: int = 90,
        source_folder: str = "Inbox",
        archive_folder: str = "Archive",
        dry_run: bool = True,
        reference_iso: str = "",
    ) -> dict[str, Any]:
        res = self.store.archive_old_messages(
            older_than_days=older_than_days,
            source_folder=source_folder,
            archive_folder=archive_folder,
            dry_run=dry_run,
            reference_iso=reference_iso,
        )
        if not dry_run and res.get("archived_count"):
            self._refresh_mail()
        return res

    # ── Round 34 Outlook Pro Parity Wrappers ──

    def create_and_apply_mail_routing_rule(
        self,
        name: str,
        *,
        sender_contains: str = "",
        subject_contains: str = "",
        target_folder: str = "Archive",
        mark_read: bool = False,
        flag: bool = False,
        apply_now: bool = True,
    ) -> dict[str, Any]:
        res = self.store.create_and_apply_mail_routing_rule(
            name,
            sender_contains=sender_contains,
            subject_contains=subject_contains,
            target_folder=target_folder,
            mark_read=mark_read,
            flag=flag,
            apply_now=apply_now,
        )
        if apply_now and res.get("matched_count"):
            self._refresh_mail()
        return res

    def export_contacts_to_csv(self, dest_csv: str | Path) -> dict[str, Any]:
        return self.store.export_contacts_to_csv(dest_csv)

    def import_contacts_from_csv(self, src_csv: str | Path, *, deduplicate: bool = True) -> dict[str, Any]:
        res = self.store.import_contacts_from_csv(src_csv, deduplicate=deduplicate)
        if hasattr(self, "_refresh_contacts") and res.get("imported_count"):
            self._refresh_contacts()
        return res

    def detect_calendar_schedule_conflicts(self, *, start_date: str = "", end_date: str = "") -> dict[str, Any]:
        return self.store.detect_calendar_schedule_conflicts(start_date=start_date, end_date=end_date)

    def compute_sender_domain_statistics(self, *, folder: str | None = None, top_n: int = 15) -> dict[str, Any]:
        return self.store.compute_sender_domain_statistics(folder=folder, top_n=top_n)

    # ── Round 35 Outlook/PIM Parity Wrappers ──

    def create_recurring_calendar_series(
        self,
        summary: str,
        start_iso: str,
        *,
        duration_min: int = 60,
        freq: str = "WEEKLY",
        count: int = 4,
        location: str = "",
        description: str = "",
    ) -> dict[str, Any]:
        res = self.store.create_recurring_calendar_series(
            summary,
            start_iso,
            duration_min=duration_min,
            freq=freq,
            count=count,
            location=location,
            description=description,
        )
        if hasattr(self, "_refresh_calendar"):
            self._refresh_calendar()
        return res

    def generate_email_thread_conversation_tree(self, *, folder: str | None = None) -> dict[str, Any]:
        return self.store.generate_email_thread_conversation_tree(folder=folder)

    def schedule_delayed_draft_send(
        self,
        subject: str,
        recipients: str,
        body: str,
        send_at_iso: str,
        *,
        now_iso: str | None = None,
    ) -> dict[str, Any]:
        res = self.store.schedule_delayed_draft_send(
            subject,
            recipients,
            body,
            send_at_iso,
            now_iso=now_iso,
        )
        self._refresh_mail()
        return res

    def audit_mailbox_storage_quota_report(self, *, quota_mb: float = 50.0) -> dict[str, Any]:
        return self.store.audit_mailbox_storage_quota_report(quota_mb=quota_mb)

    # ── Round 36 Outlook/PIM Parity Wrappers ──

    def create_and_apply_email_template(
        self,
        name: str,
        subject_tpl: str,
        body_tpl: str,
        *,
        variables: dict[str, Any] | None = None,
        save_draft: bool = False,
        recipients: str = "",
    ) -> dict[str, Any]:
        res = self.store.create_and_apply_email_template(
            name,
            subject_tpl,
            body_tpl,
            variables=variables,
            save_draft=save_draft,
            recipients=recipients,
        )
        if save_draft:
            self._refresh_mail()
        return res

    def manage_vip_senders_and_digest(
        self,
        action: str = "list",
        *,
        email: str = "",
        display_name: str = "",
    ) -> dict[str, Any]:
        return self.store.manage_vip_senders_and_digest(action, email=email, display_name=display_name)

    def export_calendar_events_to_ics_bundle(self, dest_ics: str | Path) -> dict[str, Any]:
        return self.store.export_calendar_events_to_ics_bundle(dest_ics)

    def import_calendar_ics_bundle(self, src_ics: str | Path) -> dict[str, Any]:
        res = self.store.import_calendar_ics_bundle(src_ics)
        if hasattr(self, "_refresh_calendar") and res.get("imported_count"):
            self._refresh_calendar()
        return res

    def manage_follow_up_flags_and_reminders(
        self,
        *,
        action: str = "list",
        message_id: int | None = None,
        due_iso: str = "",
        note: str = "",
    ) -> dict[str, Any]:
        res = self.store.manage_follow_up_flags_and_reminders(
            action=action,
            message_id=message_id,
            due_iso=due_iso,
            note=note,
        )
        if action in ("set", "complete", "clear"):
            self._refresh_mail()
        return res

    # ── Round 37 Outlook/PIM Parity Wrappers ──

    def create_and_run_sender_sweep_keep_latest(
        self,
        sender_pattern: str,
        *,
        keep_latest: int = 1,
        source_folder: str = "Inbox",
        action: str = "archive",
        target_folder: str = "Archive",
    ) -> dict[str, Any]:
        res = self.store.create_and_run_sender_sweep_keep_latest(
            sender_pattern,
            keep_latest=keep_latest,
            source_folder=source_folder,
            action=action,
            target_folder=target_folder,
        )
        if res.get("affected_ids"):
            self._refresh_mail()
        return res

    def build_multi_attendee_free_busy_matrix(
        self,
        date_iso: str,
        attendee_schedules: dict[str, list[tuple[str, str]]] | None = None,
        *,
        work_start_hour: int = 9,
        work_end_hour: int = 17,
        slot_minutes: int = 30,
        include_local_calendar: bool = True,
    ) -> dict[str, Any]:
        return self.store.build_multi_attendee_free_busy_matrix(
            date_iso,
            attendee_schedules=attendee_schedules,
            work_start_hour=work_start_hour,
            work_end_hour=work_end_hour,
            slot_minutes=slot_minutes,
            include_local_calendar=include_local_calendar,
        )

    def manage_email_aliases_and_send_as_profiles(
        self,
        action: str = "list",
        *,
        alias_email: str = "",
        display_name: str = "",
        reply_to: str = "",
        default_domain: str = "",
        is_default: bool = False,
        recipient_email: str = "",
    ) -> dict[str, Any]:
        return self.store.manage_email_aliases_and_send_as_profiles(
            action,
            alias_email=alias_email,
            display_name=display_name,
            reply_to=reply_to,
            default_domain=default_domain,
            is_default=is_default,
            recipient_email=recipient_email,
        )

    def generate_action_item_digest_from_mailbox(
        self,
        *,
        folder: str = "Inbox",
        unread_only: bool = False,
    ) -> dict[str, Any]:
        return self.store.generate_action_item_digest_from_mailbox(folder=folder, unread_only=unread_only)

    # ── Round 38 Outlook/PIM Parity Wrappers ──

    def configure_out_of_office_auto_responder(
        self,
        *,
        enabled: bool = True,
        start_iso: str = "",
        end_iso: str = "",
        internal_message: str = "",
        external_message: str = "",
        reply_external: bool = True,
        internal_domain: str = "hms.pro.vn",
        simulate_incoming_sender: str = "",
        simulate_now_iso: str = "",
    ) -> dict[str, Any]:
        return self.store.configure_out_of_office_auto_responder(
            enabled=enabled,
            start_iso=start_iso,
            end_iso=end_iso,
            internal_message=internal_message,
            external_message=external_message,
            reply_external=reply_external,
            internal_domain=internal_domain,
            simulate_incoming_sender=simulate_incoming_sender,
            simulate_now_iso=simulate_now_iso,
        )

    def create_shared_mailbox_delegation_rule(
        self,
        mailbox_email: str,
        delegate_email: str,
        *,
        permission: str = "send_as",
        folder_scope: str = "All",
        active: bool = True,
    ) -> dict[str, Any]:
        return self.store.create_shared_mailbox_delegation_rule(
            mailbox_email,
            delegate_email,
            permission=permission,
            folder_scope=folder_scope,
            active=active,
        )

    def compute_email_response_sla_metrics(
        self,
        *,
        sla_target_minutes: int = 240,
        folder: str = "Inbox",
    ) -> dict[str, Any]:
        return self.store.compute_email_response_sla_metrics(
            sla_target_minutes=sla_target_minutes,
            folder=folder,
        )

    def quarantine_and_score_phishing_signals(
        self,
        *,
        folder: str = "Inbox",
        quarantine_threshold: int = 60,
        move_to_quarantine: bool = True,
    ) -> dict[str, Any]:
        res = self.store.quarantine_and_score_phishing_signals(
            folder=folder,
            quarantine_threshold=quarantine_threshold,
            move_to_quarantine=move_to_quarantine,
        )
        if res.get("quarantined_ids"):
            self._refresh_mail()
        return res

    # ── Round 39 Outlook/PIM Parity Wrappers ──

    def classify_focused_and_other_inbox(
        self,
        *,
        vip_domains: list[str] | None = None,
        vip_senders: list[str] | None = None,
        override_message_bucket: dict[int, str] | None = None,
    ) -> dict[str, Any]:
        return self.store.classify_focused_and_other_inbox(
            vip_domains=vip_domains,
            vip_senders=vip_senders,
            override_message_bucket=override_message_bucket,
        )

    def apply_conditional_formatting_view_rules(
        self,
        rules: list[dict[str, Any]] | None = None,
        *,
        folder: str = "Inbox",
    ) -> dict[str, Any]:
        return self.store.apply_conditional_formatting_view_rules(rules=rules, folder=folder)

    def find_meeting_free_busy_slots_ics(
        self,
        target_date_iso: str,
        *,
        duration_minutes: int = 30,
        work_start_hour: int = 9,
        work_end_hour: int = 17,
        external_ics_paths: list[str | Path] | None = None,
    ) -> dict[str, Any]:
        return self.store.find_meeting_free_busy_slots_ics(
            target_date_iso,
            duration_minutes=duration_minutes,
            work_start_hour=work_start_hour,
            work_end_hour=work_end_hour,
            external_ics_paths=external_ics_paths,
        )

    def run_retention_policy_auto_archive_mbox(
        self,
        dest_mbox: str | Path,
        *,
        older_than_days: int = 90,
        source_folder: str = "Inbox",
        archive_folder: str = "Archive",
        reference_date_iso: str = "2026-12-05",
        move_to_archive: bool = True,
    ) -> dict[str, Any]:
        res = self.store.run_retention_policy_auto_archive_mbox(
            dest_mbox,
            older_than_days=older_than_days,
            source_folder=source_folder,
            archive_folder=archive_folder,
            reference_date_iso=reference_date_iso,
            move_to_archive=move_to_archive,
        )
        if res.get("archived_ids") and move_to_archive:
            self._refresh_mail()
        return res

    # ── Round 40 Outlook/PIM Parity Wrappers ──

    def build_conversation_thread_tree_view(self, *, folder: str = "") -> dict[str, Any]:
        return self.store.build_conversation_thread_tree_view(folder=folder)

    def create_recurring_calendar_event_rrule(
        self,
        summary: str,
        dtstart_iso: str,
        *,
        duration_minutes: int = 60,
        freq: str = "WEEKLY",
        interval: int = 1,
        count: int = 4,
        location: str = "",
        description: str = "",
        expand_occurrences: bool = True,
    ) -> dict[str, Any]:
        res = self.store.create_recurring_calendar_event_rrule(
            summary,
            dtstart_iso,
            duration_minutes=duration_minutes,
            freq=freq,
            interval=interval,
            count=count,
            location=location,
            description=description,
            expand_occurrences=expand_occurrences,
        )
        if hasattr(self, "_refresh_events"):
            try:
                self._refresh_events()
            except Exception:
                pass
        return res

    def detect_and_merge_duplicate_contacts(self, *, auto_merge: bool = True) -> dict[str, Any]:
        res = self.store.detect_and_merge_duplicate_contacts(auto_merge=auto_merge)
        if res.get("merged_count") and hasattr(self, "_refresh_contacts"):
            try:
                self._refresh_contacts()
            except Exception:
                pass
        return res

    def export_mailbox_compliance_pst_audit_manifest(
        self,
        dest_json: str | Path,
        *,
        custodian: str = "me@hms.pro.vn",
    ) -> dict[str, Any]:
        return self.store.export_mailbox_compliance_pst_audit_manifest(dest_json, custodian=custodian)

    # ── Round 41 Outlook/PIM Parity Wrappers ──

    def create_mail_merge_campaign_drafts(
        self,
        subject_tpl: str,
        body_tpl: str,
        recipients: list[dict[str, Any]],
        *,
        sender: str = "me@hms.pro.vn",
    ) -> dict[str, Any]:
        res = self.store.create_mail_merge_campaign_drafts(subject_tpl, body_tpl, recipients, sender=sender)
        if res.get("created_count") and hasattr(self, "_refresh_mail"):
            try:
                self._refresh_mail()
            except Exception:
                pass
        return res

    def evaluate_inbox_sla_response_time_metrics(
        self,
        *,
        sla_minutes: float = 120.0,
        user_email: str = "me@hms.pro.vn",
    ) -> dict[str, Any]:
        return self.store.evaluate_inbox_sla_response_time_metrics(sla_minutes=sla_minutes, user_email=user_email)

    def export_contacts_to_vcard_vcf_bundle(self, dest_vcf: str | Path) -> dict[str, Any]:
        return self.store.export_contacts_to_vcard_vcf_bundle(dest_vcf)

    def build_sender_domain_analytics_and_quarantine_report(
        self,
        *,
        trusted_domains: list[str] | None = None,
    ) -> dict[str, Any]:
        return self.store.build_sender_domain_analytics_and_quarantine_report(trusted_domains=trusted_domains)

    def build_weekly_calendar_agenda_markdown_digest(
        self,
        week_start_iso: str,
        *,
        dest_md: str | Path | None = None,
    ) -> dict[str, Any]:
        return self.store.build_weekly_calendar_agenda_markdown_digest(week_start_iso, dest_md=dest_md)

    def create_auto_filing_rule_engine_and_apply(
        self,
        name: str,
        *,
        field: str = "subject",
        contains_text: str = "",
        target_folder: str = "Archive",
        mark_flagged: bool = False,
        apply_now: bool = True,
    ) -> dict[str, Any]:
        res = self.store.create_auto_filing_rule_engine_and_apply(
            name,
            field=field,
            contains_text=contains_text,
            target_folder=target_folder,
            mark_flagged=mark_flagged,
            apply_now=apply_now,
        )
        self._refresh_mail()
        return res

    def export_thread_conversation_to_eml_archive_zip(
        self,
        topic_keyword: str,
        dest_zip: str | Path,
    ) -> dict[str, Any]:
        return self.store.export_thread_conversation_to_eml_archive_zip(topic_keyword, dest_zip)

    def audit_mailbox_storage_quotas_and_large_attachments(
        self,
        *,
        quota_mb: float = 50.0,
        large_attachment_kb: float = 100.0,
    ) -> dict[str, Any]:
        return self.store.audit_mailbox_storage_quotas_and_large_attachments(
            quota_mb=quota_mb,
            large_attachment_kb=large_attachment_kb,
        )

    # ── Round 43 Outlook/PIM Parity Wrappers ──

    def create_email_signature_profiles_and_apply_to_draft(
        self,
        profile_name: str,
        *,
        display_name: str = "HMS Executive",
        title: str = "Director of Engineering",
        email: str = "me@hms.pro.vn",
        phone: str = "+84 28 3800 2026",
        html_footer: str = "",
        draft_subject: str = "",
        draft_recipients: str = "",
        draft_body: str = "",
    ) -> dict[str, Any]:
        res = self.store.create_email_signature_profiles_and_apply_to_draft(
            profile_name,
            display_name=display_name,
            title=title,
            email=email,
            phone=phone,
            html_footer=html_footer,
            draft_subject=draft_subject,
            draft_recipients=draft_recipients,
            draft_body=draft_body,
        )
        if res.get("draft_id") and hasattr(self, "_refresh_mail"):
            self._refresh_mail()
        return res

    def detect_duplicate_contacts_and_merge_cleanly(
        self,
        *,
        match_by: str = "email",
        dry_run: bool = False,
    ) -> dict[str, Any]:
        res = self.store.detect_duplicate_contacts_and_merge_cleanly(match_by=match_by, dry_run=dry_run)
        if res.get("merged_count") and hasattr(self, "_refresh_contacts"):
            self._refresh_contacts()
        return res

    def schedule_recurring_calendar_event_series_with_ics(
        self,
        summary: str,
        start_iso: str,
        *,
        duration_min: int = 45,
        freq: str = "WEEKLY",
        interval: int = 1,
        count: int = 4,
        location: str = "",
        description: str = "",
        dest_ics: str | Path | None = None,
    ) -> dict[str, Any]:
        res = self.store.schedule_recurring_calendar_event_series_with_ics(
            summary,
            start_iso,
            duration_min=duration_min,
            freq=freq,
            interval=interval,
            count=count,
            location=location,
            description=description,
            dest_ics=dest_ics,
        )
        if hasattr(self, "_refresh_calendar"):
            try:
                self._refresh_calendar()
            except Exception:
                pass
        return res

    def generate_mailbox_activity_heatmap_and_response_report(
        self,
        *,
        folder: str | None = None,
    ) -> dict[str, Any]:
        return self.store.generate_mailbox_activity_heatmap_and_response_report(folder=folder)

    # ── Round 44 Outlook/PIM Parity Wrappers ──

    def create_out_of_office_auto_responder_schedule_and_simulate(
        self,
        *,
        start_iso: str,
        end_iso: str,
        internal_message: str,
        external_message: str = "",
        internal_domain: str = "hms.pro.vn",
        exempt_senders: list[str] | None = None,
        test_senders: list[dict[str, str]] | None = None,
    ) -> dict[str, Any]:
        return self.store.create_out_of_office_auto_responder_schedule_and_simulate(
            start_iso=start_iso,
            end_iso=end_iso,
            internal_message=internal_message,
            external_message=external_message,
            internal_domain=internal_domain,
            exempt_senders=exempt_senders,
            test_senders=test_senders,
        )

    def create_email_follow_up_snooze_queue_and_wake_due(
        self,
        *,
        snooze_items: list[dict[str, Any]] | None = None,
        now_iso: str = "",
    ) -> dict[str, Any]:
        res = self.store.create_email_follow_up_snooze_queue_and_wake_due(
            snooze_items=snooze_items,
            now_iso=now_iso,
        )
        if hasattr(self, "_refresh_mail"):
            try:
                self._refresh_mail()
            except Exception:
                pass
        return res

    def export_calendar_free_busy_availability_grid_json(
        self,
        start_date: str,
        *,
        days: int = 5,
        work_start_hour: int = 8,
        work_end_hour: int = 18,
        slot_minutes: int = 60,
        dest_json: str | Path | None = None,
    ) -> dict[str, Any]:
        return self.store.export_calendar_free_busy_availability_grid_json(
            start_date,
            days=days,
            work_start_hour=work_start_hour,
            work_end_hour=work_end_hour,
            slot_minutes=slot_minutes,
            dest_json=dest_json,
        )

    def run_phishing_and_suspicious_link_security_scanner(
        self,
        *,
        folder: str | None = None,
        trusted_domains: list[str] | None = None,
    ) -> dict[str, Any]:
        return self.store.run_phishing_and_suspicious_link_security_scanner(
            folder=folder,
            trusted_domains=trusted_domains,
        )

    # ── Round 45 Outlook/PIM Parity Wrappers ──

    def create_email_thread_conversation_tree_and_summarize(
        self,
        *,
        folder: str | None = None,
    ) -> dict[str, Any]:
        return self.store.create_email_thread_conversation_tree_and_summarize(folder=folder)

    def apply_retention_archive_policy_and_purge_old_mail(
        self,
        *,
        cutoff_iso: str,
        archive_folder: str = "Archive",
        source_folders: list[str] | None = None,
        purge_older_than_iso: str | None = None,
        dry_run: bool = False,
    ) -> dict[str, Any]:
        res = self.store.apply_retention_archive_policy_and_purge_old_mail(
            cutoff_iso=cutoff_iso,
            archive_folder=archive_folder,
            source_folders=source_folders,
            purge_older_than_iso=purge_older_than_iso,
            dry_run=dry_run,
        )
        if not dry_run and hasattr(self, "_refresh_mail"):
            try:
                self._refresh_mail()
            except Exception:
                pass
        return res

    def detect_calendar_meeting_conflicts_and_suggest_open_slots(
        self,
        *,
        date_prefix: str = "",
        work_start_hour: int = 9,
        work_end_hour: int = 17,
        min_slot_minutes: int = 30,
    ) -> dict[str, Any]:
        return self.store.detect_calendar_meeting_conflicts_and_suggest_open_slots(
            date_prefix=date_prefix,
            work_start_hour=work_start_hour,
            work_end_hour=work_end_hour,
            min_slot_minutes=min_slot_minutes,
        )

    def export_contacts_address_book_to_vcard_vcf_and_csv(
        self,
        dest_vcf: str | Path,
        dest_csv: str | Path,
        *,
        org_filter: str = "",
    ) -> dict[str, Any]:
        return self.store.export_contacts_address_book_to_vcard_vcf_and_csv(
            dest_vcf,
            dest_csv,
            org_filter=org_filter,
        )

    def on_window_closed(self) -> None:
        self._reminder_timer.stop()
        for dlg in self._reminder_dialogs.values():
            dlg.blockSignals(True)  # not answered, so it comes again next time
        self.store.close()
