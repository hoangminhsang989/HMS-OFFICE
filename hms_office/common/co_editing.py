"""Several PCs in one document over the LAN, for every app that can give and take its whole document.

One PC is the host: it was first to open the file and it alone writes it. Changes travel as whole documents, which
cannot be merged, so only one person writes at a time. Whoever starts typing has the turn; the others see who is
writing and cannot type until that person has paused for TURN_SECONDS. The host decides: a change made without
having the turn, or on top of an old version, is refused and its sender gets the current document back.
"""

from __future__ import annotations

import json
import os
from pathlib import Path
import time
from typing import Any

import shiboken6
from PySide6.QtCore import QEventLoop, QTimer
from PySide6.QtGui import QTextCursor
from PySide6.QtWidgets import QAbstractScrollArea, QDialog, QMessageBox, QPlainTextEdit, QTextEdit, QWidget

from hms_office.common.i18n import t, tr
from hms_office.common.input_lock import InputLock
from hms_office.common.lan_share import (
    HostApprovalDialog,
    LanDocumentClient,
    LanDocumentHub,
    LanHostLock,
    SharedLanOpenDialog,
    is_lock_alive,
    read_sidecar_lock,
)
from hms_office.common.safe_files import explain_file_error

TURN_SECONDS = 2.0
SEND_MS = 400  # changes are gathered for so long before they are sent
SAVE_WAIT_SECONDS = 30.0
_HOST = "host"
# Steps back in the apps are whole old documents: they would wipe out what somebody else has written since
_UNDO_LISTS = ("_undo_stack", "_redo_stack", "_nb_undo_stack", "_nb_redo_stack", "_ink_redo_stack")


_SELECTIONS = ("_selected_el", "_selected_frame")


def _find_by_id(node: Any, wanted: Any) -> dict[str, Any] | None:
    if isinstance(node, dict):
        if wanted is not None and node.get("id") == wanted:
            return node
        node = node.values()
    elif not isinstance(node, list):
        return None
    return next((found for child in node if (found := _find_by_id(child, wanted)) is not None), None)


class _Place:
    """Where the reader is: scroll positions and text cursors, which showing a whole new document would reset."""

    def __init__(self, host: QWidget) -> None:
        self._bars = [
            (bar, bar.value())
            for area in host.findChildren(QAbstractScrollArea)
            for bar in (area.verticalScrollBar(), area.horizontalScrollBar())
            if bar.value() != bar.minimum()
        ]
        self._cursors = [
            (edit, edit.textCursor().anchor(), edit.textCursor().position(), edit.toPlainText())
            for edit in (*host.findChildren(QTextEdit), *host.findChildren(QPlainTextEdit))
            if edit.textCursor().position() or edit.textCursor().anchor()
        ]

    def restore(self) -> None:
        for edit, anchor, position, old in self._cursors:
            if not shiboken6.isValid(edit):
                continue
            new = edit.toPlainText()
            same = next((i for i, (a, b) in enumerate(zip(old, new)) if a != b), min(len(old), len(new)))
            last = edit.document().characterCount() - 1
            places = [min(last, p if p <= same else max(same, p + len(new) - len(old))) for p in (anchor, position)]
            signals = edit.blockSignals(True)
            cursor = edit.textCursor()
            cursor.setPosition(places[0])
            cursor.setPosition(places[1], QTextCursor.MoveMode.KeepAnchor)
            edit.setTextCursor(cursor)
            edit.blockSignals(signals)
        self._scroll()
        QTimer.singleShot(0, self._scroll)  # again when the new content has got its size

    def _scroll(self) -> None:
        for bar, value in self._bars:
            if shiboken6.isValid(bar):
                bar.setValue(value)


class CoEditingMixin:
    """The part of ``OfficeAppMainWindow`` that shares a document.

    Used from the app: ``serialize_lan_snapshot`` and ``apply_lan_snapshot``; changes are noticed by ``set_dirty``.
    """

    def _init_co_editing(self) -> None:
        self._input_lock = InputLock(self)
        self._read_only_state = False
        self._lan_hub: LanDocumentHub | None = None
        self._lan_client: LanDocumentClient | None = None
        self._lan_send_timer = QTimer(self)
        self._lan_send_timer.setSingleShot(True)
        self._lan_send_timer.setInterval(SEND_MS)
        self._lan_send_timer.timeout.connect(self._lan_send_state)
        self._lan_idle_timer = QTimer(self)
        self._lan_idle_timer.setSingleShot(True)
        self._lan_idle_timer.timeout.connect(self._lan_end_turn)
        self._lan_apply_timer = QTimer(self)
        self._lan_apply_timer.setSingleShot(True)
        self._lan_apply_timer.setInterval(0)
        self._lan_apply_timer.timeout.connect(self._lan_apply_newest)
        self._lan_reset()

    def _lan_reset(self) -> None:
        for timer in (self._lan_send_timer, self._lan_idle_timer, self._lan_apply_timer):
            timer.stop()
        self._lan_rev = 0  # counts the accepted changes
        self._lan_shared: str | None = None  # the document all agree on, as JSON
        self._lan_newest: str | None = None  # received, not shown yet
        self._lan_unsent = False  # changed here, not sent yet
        self._lan_refused = False  # the host did not take our last change
        self._lan_applying = False
        self._lan_turn = ""  # host: who may write, "host" or the id of a guest; "" is free
        self._lan_writer = ""  # name of the person who writes, when it is not this window
        self._lan_turn_told = 0.0
        self._lan_first_snapshot: dict[str, Any] | None = None
        self._lan_questions: list[dict[str, Any]] = []
        self._lan_asking = False
        self._lan_saving: list[bool] | None = None
        self._input_lock.set_engaged(self._read_only_state)

    # ------------------------------------------------------------------ read-only

    @property
    def _read_only(self) -> bool:
        """The document must not be changed here. Blocks the input of every app, see ``InputLock``."""
        return self._read_only_state

    @_read_only.setter
    def _read_only(self, value: bool) -> None:
        self._read_only_state = bool(value)
        self._input_lock.set_engaged(self._read_only_state or bool(self._lan_writer))

    def _lan_set_writer(self, name: str) -> None:
        if name == self._lan_writer:
            return
        self._lan_writer = name
        self._input_lock.set_engaged(self._read_only_state or bool(name))
        self._lan_show_state()

    def explain_input_lock(self) -> None:
        if self._lan_writer:
            text = tr(
                f"{self._lan_writer} đang sửa. Bạn sửa được sau khi người đó ngừng gõ vài giây.",
                f"{self._lan_writer} is editing. You can edit a few seconds after they stop.",
                f"{self._lan_writer} 님이 편집 중입니다. 입력을 멈추고 몇 초 뒤에 편집할 수 있습니다.",
                lang=self._lang,
            )
        else:
            text = tr(
                "Tài liệu chỉ đọc: không sửa được. Dùng 'Lưu thành...' để làm một bản riêng.",
                "Read-only: this document cannot be changed. Use 'Save As...' to make your own copy.",
                "읽기 전용 문서라 수정할 수 없습니다. '다른 이름으로 저장...'으로 사본을 만드세요.",
                lang=self._lang,
            )
        self.status_left.setText(text)

    # ------------------------------------------------------------------ hooks of the app

    def serialize_lan_snapshot(self) -> dict[str, Any]:
        """The whole document, as something JSON can hold."""
        return {}

    def apply_lan_snapshot(self, payload: dict[str, Any]) -> None:
        """Show this document instead."""

    def broadcast_lan_change(self, payload: dict[str, Any]) -> None:
        """The document was changed. ``set_dirty(True)`` says the same; what is sent is always the snapshot."""
        self._lan_note_change()

    # ------------------------------------------------------------------ starting and ending

    def _attach_lan_session(self, path: Path) -> None:
        existing = read_sidecar_lock(path)
        if existing is not None and is_lock_alive(existing):
            self._lan_join(path, existing)
        else:
            self._lan_become_host(path)

    def _lan_join(self, path: Path, existing: LanHostLock) -> None:
        if self._dirty and self._is_interactive():
            QMessageBox.information(
                self,
                self._spec.name,
                tr(
                    f"Máy {existing.host_machine} đang giữ tệp này, còn bạn có nội dung chưa lưu.\nHãy lưu thành một bản riêng trước.",
                    f"{existing.host_machine} holds this file now, and you have unsaved work.\nPlease save your own copy first.",
                    f"{existing.host_machine}에서 이 파일을 사용 중이며 저장하지 않은 내용이 있습니다.\n먼저 사본을 저장하세요.",
                    lang=self._lang,
                ),
            )
            if not self.save_document_as():  # never over what the other PC is writing
                self._lan_say_lost(t("status.lan_ro_banner", lang=self._lang, host=existing.host_machine), t("status.lan_ro_action", lang=self._lang))
            return
        dlg = SharedLanOpenDialog(path.name, existing, self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            dlg.choice = "readonly"  # never two PCs that both write the file
        self._read_only = True
        if dlg.choice == "readonly":
            self.status_lan.setText(t("status.lan_readonly", lang=self._lang, host=existing.host_machine))
            self.lan_banner.show_banner(
                t("status.lan_ro_banner", lang=self._lang, host=existing.host_machine),
                action_label=t("status.lan_ro_action", lang=self._lang),
            )
            self._refresh_title()
            return
        self.lan_banner.setVisible(False)
        self.status_lan.setText(t("status.lan_waiting", lang=self._lang, host=existing.host_machine))
        self._refresh_title()
        self._start_lan_client(existing)

    def _lan_become_host(self, path: Path) -> None:
        hub = LanDocumentHub(self._spec.key, path, self)
        hub.greeting = lambda: {"rev": self._lan_rev, "dirty": self._dirty, "turn": self._lan_turn_name()}
        try:
            hub.start(self.serialize_lan_snapshot)
        except RuntimeError:  # another PC was faster
            self._read_only = True
            self.lan_banner.show_banner(
                t("status.lan_ro_banner", lang=self._lang, host="LAN"), action_label=t("status.lan_ro_action", lang=self._lang)
            )
            self._refresh_title()
            return
        except Exception:  # noqa: BLE001 - a folder one may only read, no network: the document opens all the same
            self.status_lan.setText("")
            self.lan_banner.show_banner(
                tr(
                    "Không chia sẻ được: bạn không có quyền ghi vào thư mục này hoặc mạng bị chặn. Nếu không lưu được, hãy dùng 'Lưu thành...'.",
                    "Not shared: you may not write to this folder, or the network is blocked. If saving fails, use 'Save As...'.",
                    "공유할 수 없습니다. 이 폴더에 쓸 권한이 없거나 네트워크가 차단되었습니다. 저장되지 않으면 '다른 이름으로 저장...'을 사용하세요.",
                    lang=self._lang,
                )
            )
            return
        if self._read_only and not self._lan_take_over(path):
            hub.stop()
            return
        hub.access_requested.connect(self._on_host_access_request)
        hub.remote_doc_updated.connect(self._on_guest_change)
        hub.remote_save_requested.connect(self._on_host_save_requested)
        hub.peer_count_changed.connect(lambda _n: self._lan_show_state())
        hub.host_replaced.connect(self._on_host_replaced)
        self._lan_hub = hub
        self._lan_show_state()
        self._refresh_title()

    def _lan_take_over(self, path: Path) -> bool:
        """This window only read the document and is the host now: go on from the newest there is."""
        self._read_only = False  # the apps build their editors by it
        try:
            if not self._dirty:
                if self.on_load_file(path) is False:
                    self._read_only = True
                    return False
            else:
                self._lan_show(json.dumps(self.serialize_lan_snapshot(), ensure_ascii=False))
        except Exception as exc:  # noqa: BLE001 - the apps and the Rust cores raise anything
            self._report_file_error(tr("Không mở được tệp", "The file cannot be opened", "파일을 열 수 없습니다", lang=self._lang), path, exc)
            self._read_only = True
            return False
        return True

    def _start_lan_client(self, lock: LanHostLock) -> None:
        client = LanDocumentClient(lock, self)
        client.snapshot_received.connect(self._on_first_snapshot)
        client.doc_update_received.connect(self._on_host_message)
        client.decision_received.connect(self._on_guest_decision)
        client.save_status_received.connect(self._on_guest_save_status)
        client.host_closed.connect(self._on_host_closed_for_guest)
        self._lan_client = client
        client.connect_and_request()

    def _teardown_lan(self) -> None:
        hub, client = self._lan_hub, self._lan_client
        self._lan_hub = self._lan_client = None
        for end, stop in ((hub, "stop"), (client, "close")):
            if end is not None:
                end.blockSignals(True)
                getattr(end, stop)()
                end.deleteLater()
        self._lan_reset()

    def _on_lan_banner_action(self) -> None:
        if self._current_path is None:
            return
        self._teardown_lan()
        self._attach_lan_session(self._current_path)

    def _lan_show_state(self) -> None:
        """Banner and status bar say who is writing, or how the document is shared."""
        if self._lan_writer:
            self.lan_banner.show_banner(
                tr(f"✎ {self._lan_writer} đang sửa tài liệu…", f"✎ {self._lan_writer} is editing…", f"✎ {self._lan_writer} 님이 편집 중…", lang=self._lang),
                bg="#FFE8A3",
            )
        elif self._lan_hub is not None:
            url = f"{self._lan_hub.ips[0]}:{self._lan_hub.port}"
            count = self._lan_hub.guest_count()
            self.status_lan.setText(
                tr(f"LAN Máy chủ ({count} máy cùng sửa)", f"LAN Host ({count} co-editors)", f"LAN 호스트 ({count}대 공동 편집)", lang=self._lang)
                if count
                else t("status.lan_host", lang=self._lang, url=url)
            )
            self.lan_banner.show_banner(t("status.lan_host_banner", lang=self._lang, url=url), bg=self._palette.accent_tint)
        elif self._lan_client is not None and not self._read_only:
            self.status_lan.setText(tr("LAN Đồng chỉnh sửa", "LAN Co-Editing", "LAN 공동 편집", lang=self._lang))
            self.lan_banner.show_banner(
                tr(
                    "Đang cùng sửa với Máy chủ. Mỗi lúc một người gõ; ngừng vài giây thì đến lượt người khác.",
                    "Co-editing with the host. One person writes at a time; pause a few seconds to let others write.",
                    "호스트와 공동 편집 중입니다. 한 번에 한 사람만 입력하며, 몇 초 멈추면 다른 사람이 입력할 수 있습니다.",
                    lang=self._lang,
                ),
                bg=self._palette.accent_tint,
            )

    # ------------------------------------------------------------------ changes made here

    def _lan_note_change(self) -> None:
        if self._lan_applying or self._read_only_state or (self._lan_hub is None and self._lan_client is None):
            return
        if self._lan_writer:  # slipped past the input lock, for instance from a dialog that was already open
            if self._lan_newest is None:
                self._lan_newest = self._lan_shared
            self._lan_apply_timer.start()
            self.explain_input_lock()
            return
        self._lan_unsent = True
        if self._lan_hub is not None:
            self._lan_give_turn(_HOST, self._lan_send_timer.interval())
        elif time.monotonic() - self._lan_turn_told > TURN_SECONDS / 2:
            self._lan_turn_told = time.monotonic()
            self._lan_client.send_doc_update({"type": "turn", "base": self._lan_rev, "hold": self._lan_send_timer.interval()})
        if not self._lan_send_timer.isActive():
            self._lan_send_timer.start()

    def _lan_send_state(self) -> None:
        if not self._lan_unsent:
            return
        started = time.monotonic()
        state = json.dumps(self.serialize_lan_snapshot(), ensure_ascii=False)
        self._lan_unsent = False
        # A big document is sent less often, so that typing stays fluent here and there
        self._lan_send_timer.setInterval(min(10_000, max(SEND_MS, int((time.monotonic() - started) * 5000), len(state) // 5000)))
        if state == self._lan_shared:
            return
        if self._lan_hub is not None:
            self._lan_accept(state, _HOST)
        elif self._lan_client is not None:
            self._lan_shared = state
            self._lan_client.send_doc_update({"type": "state", "base": self._lan_rev, "state": state})

    def _lan_set_dirty(self, dirty: bool) -> None:
        """Dirty by the work of somebody else: nothing to send."""
        applying, self._lan_applying = self._lan_applying, True
        self.set_dirty(dirty)
        self._lan_applying = applying

    def _lan_show(self, state: str) -> None:
        """Put a received document into the window. The app may think meanwhile that it is not read-only."""
        read_only, self._read_only_state = self._read_only_state, False
        dirty = self._dirty
        place = _Place(self.content_host)
        self._lan_applying = True
        try:
            document = json.loads(state)
            for name in _SELECTIONS:  # the selected thing is part of the old document: changing it would do nothing
                selected = getattr(self, name, None)
                if isinstance(selected, dict):
                    setattr(self, name, _find_by_id(document, selected.get("id")))
            self.apply_lan_snapshot(document)
            place.restore()
        finally:
            self._lan_applying = False
            self._read_only_state = read_only
        self._lan_set_dirty(dirty)
        for name in _UNDO_LISTS:
            steps = getattr(self, name, None)
            if isinstance(steps, list):
                steps.clear()

    def _reload_in_place(self, path: Path) -> None:
        place = _Place(self.content_host)
        try:
            if path.suffix.lower() == self._spec.extensions[0]:
                self.on_load_file(path)
            else:  # a text file has not kept everything that is on the screen
                self._lan_show(json.dumps(self.serialize_lan_snapshot(), ensure_ascii=False))
        except Exception as exc:  # noqa: BLE001 - the apps and the Rust cores raise anything
            self._report_file_error(tr("Không mở được tệp", "The file cannot be opened", "파일을 열 수 없습니다", lang=self._lang), path, exc)
        place.restore()

    def _lan_apply_newest(self) -> None:
        self._lan_apply_timer.stop()
        state, self._lan_newest = self._lan_newest, None
        if state is not None:
            self._lan_show(state)

    # ------------------------------------------------------------------ the host

    def _lan_turn_name(self) -> str:
        if self._lan_turn == _HOST:
            return tr("Máy chủ", "The host", "호스트", lang=self._lang) + f" ({self._lan_user()})"
        return self._lan_hub.guest_name(self._lan_turn) if self._lan_turn and self._lan_hub is not None else ""

    @staticmethod
    def _lan_user() -> str:
        return os.environ.get("USERNAME", "") or "?"

    def _lan_give_turn(self, who: str, hold_ms: int = 0) -> None:
        """``hold_ms``: how long the changes of a big document may take until they are sent."""
        self._lan_idle_timer.start(int(TURN_SECONDS * 1000) + max(0, min(hold_ms, 10_000)))
        if self._lan_turn == who or self._lan_hub is None:
            return
        self._lan_turn = who
        name = self._lan_turn_name()
        self._lan_set_writer("" if who == _HOST else name)
        self._lan_hub.broadcast_doc_update({"type": "turn", "writer": name}, exclude_id=None if who == _HOST else who)

    def _lan_end_turn(self) -> None:
        if self._lan_hub is None or not self._lan_turn:
            return
        if self._lan_unsent:
            self._lan_send_state()
        self._lan_apply_newest()
        self._lan_turn = ""
        self._lan_set_writer("")
        self._lan_hub.broadcast_doc_update({"type": "turn", "writer": ""})

    def _lan_accept(self, state: str, sender: str) -> None:
        self._lan_rev += 1
        self._lan_shared = state
        self._lan_hub.broadcast_doc_update(
            {"type": "state", "rev": self._lan_rev, "state": state}, exclude_id=None if sender == _HOST else sender
        )
        if sender != _HOST:
            self._lan_hub.send_doc_update(sender, {"type": "taken", "rev": self._lan_rev})

    def _on_guest_change(self, msg: dict[str, Any]) -> None:
        if self._lan_hub is None:
            return
        cid = str(msg.get("cid", ""))
        payload = msg.get("payload")
        if not isinstance(payload, dict) or not self._lan_hub.has_guest(cid):
            return
        in_turn = self._lan_turn == cid or (not self._lan_turn and payload.get("base") == self._lan_rev)
        state = payload.get("state")
        if in_turn and payload.get("type") == "state":
            try:
                in_turn = isinstance(state, str) and isinstance(json.loads(state), dict)
            except (ValueError, RecursionError):
                in_turn = False
        if not in_turn:
            if self._lan_unsent:
                self._lan_send_state()
            if self._lan_shared is None:
                self._lan_shared = json.dumps(self.serialize_lan_snapshot(), ensure_ascii=False)
            self._lan_hub.send_doc_update(cid, {"type": "state", "rev": self._lan_rev, "state": self._lan_shared, "refused": True})
            self._lan_hub.send_doc_update(cid, {"type": "turn", "writer": self._lan_turn_name() if self._lan_turn != cid else ""})
            return
        hold = payload.get("hold")
        self._lan_give_turn(cid, hold if isinstance(hold, int) else 0)
        if payload.get("type") != "state" or state == self._lan_shared:
            return
        self._lan_accept(state, cid)
        self._lan_newest = state
        self._lan_apply_timer.start()
        self._lan_set_dirty(True)  # the host saves the file, so it is the host who is asked when closing

    def _on_host_access_request(self, req: dict[str, Any]) -> None:
        self._lan_questions.append(req)
        if self._lan_asking:
            return  # one question on the screen at a time
        self._lan_asking = True
        try:
            while self._lan_questions and self._lan_hub is not None:
                hub, req = self._lan_hub, self._lan_questions.pop(0)
                if not hub.is_waiting(str(req.get("req_id", ""))):
                    continue
                doc_name = self._current_path.name if self._current_path else self._spec.default_doc_title
                dlg = HostApprovalDialog(req, doc_name, self)
                dlg.exec()
                if self._lan_hub is hub:
                    self._lan_apply_newest()
                    hub.respond_access_request(str(req.get("req_id", "")), dlg.decision)
        finally:
            self._lan_asking = False

    def _on_host_save_requested(self, msg: dict[str, Any]) -> None:
        if self._current_path is None or self._lan_hub is None:
            return
        self._lan_apply_newest()
        cid = str(msg.get("cid", ""))
        if not self.can_write(self._current_path):
            self._lan_hub.notify_save_committed(False, self._current_path.suffix, only_id=cid)
            return
        try:
            if self.on_save_file(self._current_path) is False:
                raise OSError(self._current_path.name)
        except Exception as exc:  # noqa: BLE001 - the apps and the Rust cores raise anything
            self._lan_hub.notify_save_committed(False, explain_file_error(exc, self._lang), only_id=cid)
            return
        self._after_saving(self._current_path)

    def _lan_tell_saved(self) -> None:
        if self._lan_hub is not None:
            self._lan_hub.notify_save_committed(
                True, tr("Máy chủ đã lưu tệp thành công.", "Host saved the file.", "호스트가 파일을 저장했습니다.", lang=self._lang)
            )

    def _on_host_replaced(self) -> None:
        """The network was cut, another PC became the host and saves the file now."""
        self._lan_apply_newest()
        self._teardown_lan()
        self._lan_say_lost(
            tr(
                "Mạng bị ngắt và máy khác đã nhận làm Máy chủ. Hãy dùng 'Lưu thành...' nếu bạn còn nội dung chưa lưu.",
                "The network was cut and another PC became the host. Use 'Save As...' if you have unsaved work.",
                "네트워크가 끊겨 다른 PC가 호스트가 되었습니다. 저장하지 않은 내용은 '다른 이름으로 저장...'을 사용하세요.",
                lang=self._lang,
            ),
            t("status.lan_ro_action", lang=self._lang),
        )

    # ------------------------------------------------------------------ the guest

    def _on_first_snapshot(self, payload: dict[str, Any]) -> None:
        self._lan_first_snapshot = payload

    def _on_guest_decision(self, decision: str, _tok: str) -> None:
        if self._lan_client is None:
            return
        if decision == "approve":
            greeting = self._lan_client.greeting
            self._read_only = False
            self._lan_rev = int(greeting.get("rev") or 0)
            self._lan_shared = json.dumps(self._lan_first_snapshot or {}, ensure_ascii=False)
            self._lan_first_snapshot = None
            self._lan_show(self._lan_shared)
            self._lan_set_dirty(bool(greeting.get("dirty")))
            self._lan_show_state()
            self._lan_set_writer(str(greeting.get("turn") or "")[:60])
        else:
            self._read_only = True
            self.status_lan.setText(tr("LAN Chỉ đọc", "LAN Read-Only", "LAN 읽기 전용", lang=self._lang))
            self.lan_banner.show_banner(
                tr("Máy chủ chỉ cho phép bạn xem Chỉ đọc.", "Host granted Read-Only access.", "호스트가 읽기 전용 권한만 허용했습니다.", lang=self._lang),
                action_label=tr("Xin lại quyền", "Request Again", "권한 다시 요청", lang=self._lang),
            )
        self._refresh_title()

    def _on_host_message(self, payload: dict[str, Any]) -> None:
        if self._lan_client is None:
            return
        kind = payload.get("type")
        if kind == "taken":
            self._lan_rev = int(payload.get("rev") or 0)
            self._lan_set_dirty(True)
        elif kind == "turn":
            self._lan_set_writer(str(payload.get("writer") or "")[:60])
        elif kind == "state" and isinstance(payload.get("state"), str):
            self._lan_rev = int(payload.get("rev") or 0)
            self._lan_shared = self._lan_newest = payload["state"]
            self._lan_unsent = False
            self._lan_send_timer.stop()
            self._lan_apply_timer.start()
            if payload.get("refused"):
                self._lan_refused = True
                self._lan_turn_told = 0.0
                self.status_left.setText(
                    tr(
                        "Người khác gõ trước, nên phần bạn vừa gõ KHÔNG được ghi nhận. Hãy gõ lại khi đến lượt.",
                        "Someone else was first, so what you just typed was NOT taken over. Type it again on your turn.",
                        "다른 사람이 먼저 입력하여 방금 입력한 내용은 반영되지 않았습니다. 차례가 되면 다시 입력하세요.",
                        lang=self._lang,
                    )
                )
            else:
                self._lan_set_dirty(True)

    def _on_guest_save_status(self, ok: bool, msg: str) -> None:
        if ok:
            if not self._lan_unsent:
                self._recovery.clear()
                self.set_dirty(False)
            self.status_left.setText(msg or tr("Đã lưu lên Máy chủ LAN", "Saved to LAN Host", "LAN 호스트에 저장됨", lang=self._lang))
        else:
            text = tr(f"CHƯA LƯU: Máy chủ không lưu được tệp: {msg}", f"NOT SAVED: Host failed to save: {msg}", f"저장되지 않음: 호스트 저장 실패: {msg}", lang=self._lang)
            self.status_left.setText(text)
            if self._is_interactive():
                QMessageBox.warning(self, self._spec.name, text)
        if self._lan_saving is not None:
            self._lan_saving.append(ok)

    def _save_at_host(self) -> bool:
        """Ask the host to save and wait for its answer: only then is the work safe."""
        if self._lan_saving is not None:
            return False
        self._lan_send_timer.stop()
        self._lan_refused = False
        self._lan_send_state()
        self._lan_client.send_save_request({})
        self.status_left.setText(tr("Đang lưu trên Máy chủ LAN...", "Saving on the LAN host...", "LAN 호스트에 저장하는 중...", lang=self._lang))
        answers = self._lan_saving = []
        loop = QEventLoop()
        poll = QTimer()
        poll.timeout.connect(loop.quit)
        poll.start(50)
        deadline = time.monotonic() + SAVE_WAIT_SECONDS
        while not answers and self._lan_client is not None and time.monotonic() < deadline:
            loop.exec(QEventLoop.ProcessEventsFlag.ExcludeUserInputEvents)
        self._lan_saving = None
        if answers:
            return answers[0] and not self._lan_refused
        if self._is_interactive():
            QMessageBox.warning(
                self,
                self._spec.name,
                tr(
                    "CHƯA LƯU: không nhận được trả lời của Máy chủ.\nHãy dùng 'Lưu thành...' để giữ một bản trên máy bạn.",
                    "NOT SAVED: the host does not answer.\nUse 'Save As...' to keep a copy on your PC.",
                    "저장되지 않음: 호스트가 응답하지 않습니다.\n'다른 이름으로 저장...'으로 내 PC에 사본을 남기세요.",
                    lang=self._lang,
                ),
            )
        return False

    def _on_host_closed_for_guest(self) -> None:
        if self._lan_client is None:
            return
        self._lan_apply_newest()
        self._teardown_lan()
        self._lan_say_lost(
            tr(
                "Máy chủ đã đóng tệp hoặc mất kết nối. Bạn có thể nhận làm Máy chủ để sửa tiếp, hoặc dùng 'Lưu thành...' để giữ một bản.",
                "The host closed the file or the connection is lost. Become the host to go on, or use 'Save As...' to keep a copy.",
                "호스트가 파일을 닫았거나 연결이 끊겼습니다. 호스트로 전환하여 계속하거나 '다른 이름으로 저장...'으로 사본을 남기세요.",
                lang=self._lang,
            ),
            tr("Nhận làm Máy chủ", "Become Host", "호스트로 전환", lang=self._lang),
        )

    def _lan_say_lost(self, text: str, action: str) -> None:
        self._read_only = True
        self.status_lan.setText(tr("Đã ngắt chia sẻ LAN", "LAN sharing ended", "LAN 공유 종료됨", lang=self._lang))
        self.lan_banner.show_banner(text, action_label=action)
        self._refresh_title()
