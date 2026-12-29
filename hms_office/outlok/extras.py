"""Outlook's automatic replies, conversations and clean-up tools, each behind one button."""

from __future__ import annotations

from collections.abc import Callable
import datetime as _dt
from pathlib import Path

from PySide6.QtWidgets import QFileDialog, QMessageBox

from hms_office.common.forms import Field, ask_form
from hms_office.common.i18n import tr
from hms_office.common.ribbon import RibbonCommandDef, RibbonGroupDef
from hms_office.common.safe_files import explain_file_error

T3 = tuple[str, str, str]


def _group(lang: str, title: T3, *commands: tuple[str, T3, str, bool]) -> RibbonGroupDef:
    return RibbonGroupDef(
        tr(*title, lang=lang),
        tuple(RibbonCommandDef(f"ol.{key}", tr(*label, lang=lang), icon, large=large) for key, label, icon, large in commands),
    )


def conversation_group(lang: str) -> RibbonGroupDef:
    return _group(
        lang,
        ("Hội thoại", "Conversations", "대화"),
        ("conversations", ("Gom hội thoại", "Group", "대화별 보기"), "conversation", True),
        ("ignore", ("Bỏ qua hội thoại", "Ignore", "대화 무시"), "delete", False),
        ("save_attachments", ("Lưu đính kèm", "Save Attachments", "첨부 저장"), "save_attachments", False),
    )


def automatic_group(lang: str) -> RibbonGroupDef:
    return _group(
        lang,
        ("Tự động", "Automatic", "자동"),
        ("out_of_office", ("Trả lời vắng mặt", "Automatic Replies", "부재중 회신"), "out_of_office", True),
        ("run_rules", ("Chạy luật lọc", "Run Rules Now", "규칙 실행"), "mail_rule", False),
        ("merge_contacts", ("Gộp liên hệ trùng", "Merge Contacts", "중복 연락처 병합"), "find_duplicates", False),
    )


class OutlokExtras:
    """Mixed into the window of HMS-EMAIL."""

    def _extra_actions(self) -> dict[str, Callable[[], object]]:
        return {
            "ol.conversations": self._toggle_conversations,
            "ol.ignore": self._ignore_conversation,
            "ol.save_attachments": self._save_chosen_attachments,
            "ol.out_of_office": self._out_of_office_form,
            "ol.run_rules": self.run_rules_now,
            "ol.merge_contacts": self._merge_contacts,
        }

    def _t(self, vi: str, en: str, ko: str) -> str:
        return tr(vi, en, ko, lang=self._lang)

    def _say(self, vi: str, en: str, ko: str) -> None:
        QMessageBox.information(self, "HMS-EMAIL", self._t(vi, en, ko))

    def _sure(self, vi: str, en: str, ko: str) -> bool:
        return QMessageBox.question(self, "HMS-EMAIL", self._t(vi, en, ko)) == QMessageBox.StandardButton.Yes

    def _toggle_conversations(self) -> None:
        if self.set_conversation_grouping(not self._conversation_view):
            self.status_left.setText(self._t("Mỗi hội thoại hiện một dòng, kèm số thư", "One line for each conversation", "대화마다 한 줄로 표시"))
        else:
            self.status_left.setText(self._t("Mỗi thư hiện một dòng", "One line for each message", "메일마다 한 줄로 표시"))

    def _ignore_conversation(self) -> None:
        row = self.msg_list.currentRow()
        if not 0 <= row < len(self._cur_msgs):
            self._say("Hãy chọn một thư trước.", "Select a message first.", "먼저 메일을 선택하세요.")
            return
        subject = str(self._cur_msgs[row].get("subject") or "")
        if not self._sure(
            f"Chuyển mọi thư của hội thoại “{subject}” vào Thùng rác?",
            f"Move all messages of the conversation “{subject}” to the Trash?",
            f"“{subject}” 대화의 모든 메일을 휴지통으로 이동할까요?",
        ):
            return
        n = self.ignore_conversation_thread(subject)["moved_count"]
        self._cur_msg_id = None
        self.status_left.setText(self._t(f"Đã chuyển {n} thư vào Thùng rác", f"{n} message(s) moved to the Trash", f"{n}개 메일을 휴지통으로 이동함"))

    def _save_chosen_attachments(self) -> None:
        chosen = [m for m in self.selected_message_ids() if self.store.has_stored_attachments(m)]
        if not chosen:
            self._say("Thư đang chọn không có tệp đính kèm.", "The selected messages have no attachments.", "선택한 메일에 첨부 파일이 없습니다.")
            return
        folder = QFileDialog.getExistingDirectory(self, self._t("Lưu đính kèm vào thư mục", "Save Attachments to", "첨부 파일 저장 위치"))
        if not folder:
            return
        try:
            n = sum(len(self.save_all_message_attachments(m, Path(folder))) for m in chosen)
        except OSError as exc:
            QMessageBox.warning(self, "HMS-EMAIL", explain_file_error(exc))
            return
        self.status_left.setText(self._t(f"Đã lưu {n} tệp đính kèm vào {folder}", f"{n} attachment(s) saved to {folder}", f"첨부 파일 {n}개를 {folder}에 저장함"))

    def _out_of_office_form(self) -> None:
        now = self.store.get_ooo_settings()
        got = ask_form(
            self,
            self._t("Trả lời tự động khi vắng mặt", "Automatic Replies", "부재중 자동 회신"),
            [
                Field("enabled", self._t("Bật trả lời tự động", "Send automatic replies", "자동 회신 사용"), bool(now["enabled"])),
                Field("until", self._t("Tự tắt sau ngày (NN/TT/NNNN, để trống = không hạn):", "Until (DD/MM/YYYY, empty = no end):", "종료일 (DD/MM/YYYY, 비우면 무기한):"), _shown(now["until"])),
                Field("subject", self._t("Tiêu đề:", "Subject:", "제목:"), now["subject"] or self._t("Tôi đang vắng mặt", "I am away", "부재중입니다")),
                Field(
                    "body",
                    self._t("Nội dung:", "Text:", "내용:"),
                    now["body"]
                    or self._t(
                        "Xin chào,\n\nTôi đang vắng mặt và sẽ trả lời thư của bạn khi trở lại.\n\nTrân trọng.",
                        "Hello,\n\nI am away and will answer your message when I am back.\n\nKind regards.",
                        "안녕하세요.\n\n현재 부재중이며 돌아온 후 답장드리겠습니다.\n\n감사합니다.",
                    ),
                    kind="lines",
                ),
            ],
            lang=self._lang,
            note=self._t(
                "Mỗi người gửi nhận một thư trả lời, ngay khi HMS-EMAIL nhận thư của họ. Chương trình phải đang mở và được bấm Đồng bộ. "
                "Không trả lời bản tin, thư quảng cáo và thư tự động.",
                "Each sender gets one reply, when HMS-EMAIL receives their message. The program must be open and synced. "
                "Newsletters and automatic messages get no reply.",
                "보낸 사람마다 한 번만 회신합니다. HMS-EMAIL이 열려 있고 동기화되어야 합니다. 뉴스레터와 자동 메일에는 회신하지 않습니다.",
            ),
        )
        if got is None:
            return
        until = _read_day(got["until"])
        if got["until"].strip() and until is None:
            self._say("Ngày không đúng. Ví dụ đúng: 05/01/2027.", "That is not a date. Example: 05/01/2027.", "날짜가 올바르지 않습니다. 예: 05/01/2027.")
            return
        if got["enabled"] and not got["body"].strip():
            self._say("Hãy viết nội dung trả lời.", "Write the text of the reply.", "회신 내용을 입력하세요.")
            return
        self.store.set_ooo_settings(enabled=got["enabled"], subject=got["subject"], body=got["body"], until=until.isoformat() if until else "")
        self.status_left.setText(
            self._t("Trả lời tự động: đang bật", "Automatic replies are on", "자동 회신: 켜짐") if got["enabled"] else self._t("Trả lời tự động: đã tắt", "Automatic replies are off", "자동 회신: 꺼짐")
        )

    def _merge_contacts(self) -> None:
        if not self._sure(
            "Gộp các liên hệ trùng địa chỉ thư (hoặc trùng tên và số điện thoại) thành một?",
            "Merge contacts with the same address (or the same name and phone number)?",
            "이메일(또는 이름과 전화번호)이 같은 연락처를 하나로 병합할까요?",
        ):
            return
        done = self.merge_duplicate_contacts()
        self.status_left.setText(
            self._t(f"Đã gộp {done['merged_groups']} nhóm, bớt {done['removed_count']} liên hệ", f"{done['merged_groups']} group(s) merged, {done['removed_count']} contact(s) fewer", f"{done['merged_groups']}개 그룹 병합, 연락처 {done['removed_count']}개 감소")
        )


def _shown(iso: str) -> str:
    try:
        return f"{_dt.date.fromisoformat(iso):%d/%m/%Y}"
    except ValueError:
        return ""


def _read_day(text: str) -> _dt.date | None:
    for form in ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y-%m-%d"):
        try:
            return _dt.datetime.strptime(text.strip(), form).date()
        except ValueError:
            continue
    return None
