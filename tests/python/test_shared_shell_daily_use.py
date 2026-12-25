"""The window all apps share in daily use: one file on several PCs, read-only files, settings and the hub."""

from __future__ import annotations

import asyncio
import json
import os
from pathlib import Path
import socket
import ssl
import time

import pytest
from PySide6.QtCore import QEvent, QMarginsF, QMimeData, QPointF, Qt, QUrl
from PySide6.QtGui import QDropEvent, QPageLayout, QTextCursor
from PySide6.QtTest import QTest
from PySide6.QtWidgets import (
    QAbstractButton,
    QAbstractSpinBox,
    QApplication,
    QComboBox,
    QFileDialog,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QTextEdit,
    QWidget,
)

from hms_office import branding
from hms_office.axess.app import AxessMainWindow
from hms_office.common import i18n, lan_share, runtime_paths
from hms_office.common.base_window import OfficeAppMainWindow
from hms_office.common.lan_share import HostApprovalDialog, LanDocumentHub, SharedLanOpenDialog, read_sidecar_lock, sidecar_lock_path
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.common.safe_files import explain_file_error
from hms_office.hub.app import HubMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow

APPS = {"werd": (WerdMainWindow, ".docx"), "ppoint": (PPointMainWindow, ".pptx"), "publi": (PubliMainWindow, ".hpub"), "onote": (ONoteMainWindow, ".hnote")}


def pump(seconds: float) -> None:
    end = time.monotonic() + seconds
    while time.monotonic() < end:
        QApplication.processEvents()
        time.sleep(0.005)


def wait_for(what, seconds: float = 15.0) -> None:
    end = time.monotonic() + seconds
    while not what():
        assert time.monotonic() < end, "did not happen in time"
        QApplication.processEvents()
        time.sleep(0.005)


@pytest.fixture
def user(monkeypatch):
    """Answers questions: ``press`` is part of a button's text, ``save_as`` the name chosen in the file dialog."""
    state = {"press": "Hủy", "asked": [], "told": [], "save_as": "", "decision": "approve", "choice": "coedit"}
    pressed: list = [None]

    def run(box):
        state["asked"].append(box.text())
        pressed[0] = next(b for b in box.buttons() if b.text() == state["press"])
        return 0

    monkeypatch.setattr(QMessageBox, "exec", run)
    monkeypatch.setattr(QMessageBox, "clickedButton", lambda _box: pressed[0])
    for kind in ("warning", "information", "critical"):
        monkeypatch.setattr(QMessageBox, kind, lambda _p, _t, text, *a, **k: state["told"].append(text))
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: (state["save_as"], ""))
    monkeypatch.setattr(OfficeAppMainWindow, "_is_interactive", lambda _w: True)

    def open_shared(dlg):
        dlg.choice = state["choice"]
        return 1

    def approve(dlg):
        dlg.decision = state["decision"]
        return 1

    monkeypatch.setattr(SharedLanOpenDialog, "exec", open_shared)
    monkeypatch.setattr(HostApprovalDialog, "exec", approve)
    return state


@pytest.fixture
def windows(tmp_path, monkeypatch, user):
    """Makes windows that share over 127.0.0.1 only, and closes them."""
    monkeypatch.setenv("HMS_FORCE_LAN_SHARE", "1")
    monkeypatch.setattr(lan_share, "detect_lan_ipv4_addresses", lambda: ["127.0.0.1"])
    real = asyncio.start_server

    async def local(cb, _host, port, **kw):
        return await real(cb, "127.0.0.1", port, **kw)

    monkeypatch.setattr(asyncio, "start_server", local)
    QApplication.instance() or QApplication([])
    # Windows of earlier tests go now, not in the middle of a conversation between two of these
    QApplication.sendPostedEvents(None, QEvent.Type.DeferredDelete)
    made: list[OfficeAppMainWindow] = []

    def make(key: str = "werd"):
        paths = SuiteRuntimePaths(key, tmp_path, tmp_path, tmp_path / "data" / f"{key}{len(made)}", False)
        win = APPS[key][0](runtime_paths=paths)
        win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen)
        win.show()
        made.append(win)
        return win

    yield make
    for win in reversed(made):
        win._teardown_lan()
        win._dirty = False
        win.close()
        win.deleteLater()
    pump(0.05)


def pair(windows, tmp_path: Path, key: str = "werd", text: str = "nội dung chung"):
    """A file open on two PCs that may both write."""
    doc = tmp_path / f"chung{APPS[key][1]}"
    first = windows(key)
    if key == "werd":
        first.editor.setPlainText(text)
    first.on_save_file(doc)
    first.set_dirty(False)
    first.open_document_path(doc)
    guest = windows(key)
    guest.open_document_path(doc)
    wait_for(lambda: not guest._read_only and guest._lan_client is not None)
    return doc, first, guest


def type_at_end(win, text: str) -> None:
    win.editor.moveCursor(QTextCursor.MoveOperation.End)
    QTest.keyClicks(win.editor, text)


def body(win) -> str:
    return win.editor.toPlainText()


# ---------------------------------------------------------------- read-only


@pytest.mark.parametrize("key", list(APPS))
def test_nothing_in_a_read_only_window_can_change_the_document(windows, tmp_path, user, monkeypatch, key):
    monkeypatch.delenv("HMS_FORCE_LAN_SHARE")
    win = windows(key)
    win._current_path = tmp_path / f"x{APPS[key][1]}"
    win.set_dirty(False)
    win._read_only = True
    before = json.dumps(win.serialize_lan_snapshot(), sort_keys=True)
    tried = 0
    for widget in win.content_host.findChildren(QWidget):
        if not widget.isVisible() or not widget.isEnabled():
            continue
        if isinstance(widget, (QTextEdit, QPlainTextEdit, QLineEdit, QComboBox, QAbstractSpinBox)) or type(widget).__module__.startswith("hms_office"):
            for press in (Qt.Key.Key_7, Qt.Key.Key_Delete, Qt.Key.Key_Tab, Qt.Key.Key_Return):
                QTest.keyClick(widget, press)
            QTest.keyClick(widget, Qt.Key.Key_V, Qt.KeyboardModifier.ControlModifier)
            tried += 1
        if isinstance(widget, QAbstractButton) and widget.objectName() != "qt_scrollarea_hcontainer":
            QTest.mouseClick(widget, Qt.MouseButton.LeftButton)
            tried += 1
    assert tried
    sent = []
    win.ribbon.command_triggered.connect(sent.append)
    for btn in win.ribbon.body_stack.findChildren(QAbstractButton):
        cmd = str(btn.property("cmd_id") or "")
        if cmd.rpartition(".")[2] in ("bold", "undo", "paste", "add_slide", "add_page", "new_slide", "new_page"):
            QTest.mouseClick(btn, Qt.MouseButton.LeftButton)
    assert sent == []
    assert json.dumps(win.serialize_lan_snapshot(), sort_keys=True) == before
    assert not win._dirty
    assert "chỉ đọc" in win.status_left.text()


def test_reading_goes_on_in_a_read_only_window(windows, tmp_path, monkeypatch):
    monkeypatch.delenv("HMS_FORCE_LAN_SHARE")
    win = windows()
    win.editor.setPlainText("một hai ba")
    win.set_dirty(False)
    win._read_only = True
    QTest.keyClick(win.editor, Qt.Key.Key_End)
    assert win.editor.textCursor().position() == 10
    QTest.keyClick(win.editor, Qt.Key.Key_A, Qt.KeyboardModifier.ControlModifier)
    assert win.editor.textCursor().selectedText() == "một hai ba"
    data = QMimeData()
    data.setText("thả vào")
    drop = QDropEvent(QPointF(5, 5), Qt.DropAction.CopyAction, data, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
    QApplication.sendEvent(win.editor.viewport(), drop)
    assert win.editor.toPlainText() == "một hai ba"
    assert win._input_lock.allows_command("doc.save") and not win._input_lock.allows_command("doc.bold")
    win._read_only = False
    QTest.keyClicks(win.editor, "x")
    assert win.editor.toPlainText() == "x"


def test_unsaved_work_in_a_read_only_window_is_asked_about_and_can_be_saved_as_a_copy(windows, tmp_path, user, monkeypatch):
    monkeypatch.delenv("HMS_FORCE_LAN_SHARE")
    win = windows()
    win.editor.setPlainText("việc của tôi")
    win._current_path = tmp_path / "gốc.docx"
    win._read_only = True
    win.set_dirty(True)
    assert not win.confirm_close_if_dirty()
    assert len(user["asked"]) == 1
    user["press"], user["save_as"] = "Lưu", str(tmp_path / "bản sao.docx")
    assert win.confirm_close_if_dirty()
    assert (tmp_path / "bản sao.docx").is_file() and not (tmp_path / "gốc.docx").exists()
    assert not win._read_only and win._current_path == tmp_path / "bản sao.docx"
    type_at_end(win, "+")
    assert win.editor.toPlainText().strip() == "việc của tôi+"


def test_a_copy_of_a_read_only_deck_can_be_edited_at_once(windows, tmp_path, user, monkeypatch):
    monkeypatch.delenv("HMS_FORCE_LAN_SHARE")
    win = windows("ppoint")
    win._read_only = True
    win._refresh_all()
    assert win.canvas.read_only
    user["save_as"] = str(tmp_path / "bản sao.pptx")
    assert win.save_document_as()
    assert not win.canvas.read_only and not win._dirty


# ---------------------------------------------------------------- several PCs


@pytest.mark.parametrize("length", [300, 40_000])
def test_a_guest_joins_and_writes_whatever_the_size_of_the_document(windows, tmp_path, user, length):
    doc, host, guest = pair(windows, tmp_path, text="văn bản dài " * (length // 12))
    assert body(guest) == body(host)
    type_at_end(guest, "KHACH")
    wait_for(lambda: body(host).endswith("KHACH"))
    assert guest.save_document()
    assert not guest._dirty and not host._dirty
    reader = windows()
    reader.on_load_file(doc)
    assert body(reader).strip().endswith("KHACH")


def _change(win, key: str, mark: str) -> None:
    if key == "werd":
        win.editor.textCursor().insertText(mark)
    elif key == "ppoint":
        win._deck["slides"][0]["notes"] = mark
        win.set_dirty(True)  # as the box for notes does
    elif key == "publi":
        win._pub_doc["pages"][0]["name"] = mark
        win._on_mutated()
    else:
        win._nb["sections"][0]["title"] = mark
        win._on_mutated()


@pytest.mark.parametrize("key", list(APPS))
def test_changes_go_both_ways_and_do_not_echo(windows, tmp_path, key):
    _doc, host, guest = pair(windows, tmp_path, key)
    _change(guest, key, "TU KHACH")
    wait_for(lambda: "TU KHACH" in json.dumps(host.serialize_lan_snapshot()))
    wait_for(lambda: host._lan_turn == "")
    pump(1.0)
    assert host._lan_rev == guest._lan_rev == 1
    _change(host, key, "TU CHU")
    wait_for(lambda: "TU CHU" in json.dumps(guest.serialize_lan_snapshot()))
    wait_for(lambda: guest._lan_writer == "")
    assert host._lan_rev == guest._lan_rev == 2


def test_one_person_writes_at_a_time(windows, tmp_path):
    _doc, host, guest = pair(windows, tmp_path)
    type_at_end(host, "AAA")
    wait_for(lambda: guest._lan_writer != "")
    assert "đang sửa" in guest.lan_banner.msg_label.text()
    type_at_end(guest, "BBB")  # its turn has not come
    assert "BBB" not in body(guest)
    wait_for(lambda: body(guest).endswith("AAA"))
    wait_for(lambda: guest._lan_writer == "" and host._lan_turn == "")
    type_at_end(guest, "BBB")
    wait_for(lambda: body(host).endswith("AAABBB"))
    assert body(guest) == body(host)


def test_when_both_start_together_one_wins_and_both_see_the_same(windows, tmp_path):
    _doc, host, guest = pair(windows, tmp_path)
    type_at_end(guest, "BBB")
    type_at_end(host, "AAA")  # the message of the guest has not been read yet
    wait_for(lambda: "KHÔNG được ghi nhận" in guest.status_left.text())
    wait_for(lambda: body(guest) == body(host))
    assert body(host).endswith("AAA")


def test_the_reader_stays_where_he_is_while_somebody_writes(windows, tmp_path):
    _doc, host, guest = pair(windows, tmp_path, text="\n".join(f"dòng {i}" for i in range(400)))
    cursor = guest.editor.textCursor()
    cursor.setPosition(guest.editor.document().findBlockByNumber(200).position())
    guest.editor.setTextCursor(cursor)
    host.editor.moveCursor(QTextCursor.MoveOperation.Start)
    QTest.keyClicks(host.editor, "MOI ")
    wait_for(lambda: body(guest).startswith("MOI"))
    assert guest.editor.textCursor().block().text() == "dòng 200"


def test_the_host_is_asked_when_only_the_guest_has_changed_something(windows, tmp_path, user):
    _doc, host, guest = pair(windows, tmp_path)
    type_at_end(guest, "KHACH")
    wait_for(lambda: body(host).endswith("KHACH"))
    assert host._dirty
    host.close()
    assert user["asked"] and host.isVisible()


def test_a_guest_is_told_that_the_host_is_gone_and_can_go_on(windows, tmp_path, user):
    doc, host, guest = pair(windows, tmp_path)
    type_at_end(guest, "KHACH")
    wait_for(lambda: guest._lan_rev == 1)
    hub = host._lan_hub
    hub._loop.call_soon_threadsafe(lambda: [w.transport.abort() for w, _i in hub._clients.values()])
    wait_for(lambda: guest._lan_client is None)
    assert guest._read_only and guest._dirty
    assert "mất kết nối" in guest.lan_banner.msg_label.text()
    assert guest.save_document() is False  # nothing was chosen in "Save as": not saved, and not said to be
    host._teardown_lan()
    guest._on_lan_banner_action()
    assert guest._lan_hub is not None and not guest._read_only
    type_at_end(guest, "+")
    assert guest.save_document() and not guest._dirty
    reader = windows()
    reader.on_load_file(doc)
    assert body(reader).strip().endswith("KHACH+")


def test_saving_as_guest_is_only_reported_when_the_host_has_done_it(windows, tmp_path, user, monkeypatch):
    _doc, host, guest = pair(windows, tmp_path)
    type_at_end(guest, "KHACH")

    def fail(_path):
        raise PermissionError(13, "locked")

    monkeypatch.setattr(host, "on_save_file", fail)
    assert guest.save_document() is False
    assert guest._dirty and any("CHƯA LƯU" in x for x in user["told"])


def test_silence_ends_a_connection(windows, tmp_path, monkeypatch):
    """A pulled cable sends no goodbye."""
    monkeypatch.setattr(lan_share._MessageReader.read, "__defaults__", (1.0,))
    monkeypatch.setattr(lan_share, "PING_SECONDS", 0.3)
    _doc, host, guest = pair(windows, tmp_path)
    pump(1.6)
    assert guest._lan_client is not None, "quiet is not gone"
    monkeypatch.setattr(lan_share, "PING_SECONDS", 1000.0)
    wait_for(lambda: guest._lan_client is None, 5)


def test_a_reader_is_not_told_that_the_host_is_gone(windows, tmp_path, user, monkeypatch):
    monkeypatch.setattr(lan_share._MessageReader.read, "__defaults__", (1.0,))
    doc = tmp_path / "chung.docx"
    host = windows()
    host.editor.setPlainText("cũ")
    host.on_save_file(doc)
    host.set_dirty(False)
    host.open_document_path(doc)
    user["choice"] = "readonly"
    guest = windows()
    guest.open_document_path(doc)
    wait_for(lambda: "Chỉ đọc" in guest.status_lan.text(), 5)
    pump(1.6)
    assert guest._read_only and "Chỉ đọc" in guest.status_lan.text()


def test_a_reader_who_becomes_the_host_can_write(windows, tmp_path, user):
    doc = tmp_path / "chung.docx"
    host = windows()
    host.editor.setPlainText("cũ")
    host.on_save_file(doc)
    host.set_dirty(False)
    host.open_document_path(doc)
    user["choice"] = "readonly"
    guest = windows()
    guest.open_document_path(doc)
    assert guest._read_only
    host.editor.setPlainText("mới")
    assert host.save_document()
    host._teardown_lan()
    guest._on_lan_banner_action()
    assert not guest._read_only and guest._lan_hub is not None
    assert body(guest).strip() == "mới"


def test_a_file_the_other_pc_writes_is_not_overwritten_by_save_as(windows, tmp_path, user):
    doc, _host, _guest = pair(windows, tmp_path)
    before = doc.read_bytes()
    other = windows()
    other.editor.setPlainText("khác")
    user["save_as"] = str(doc)
    assert other.save_document_as() is False
    assert doc.read_bytes() == before and "CHƯA LƯU" in user["told"][-1]


def test_a_file_in_a_folder_one_may_only_read_opens(windows, tmp_path, monkeypatch):
    doc = tmp_path / "chung.docx"
    win = windows()
    win.editor.setPlainText("đọc được")
    win.on_save_file(doc)

    def refuse(*_a, **_k):
        raise PermissionError(13, "no")

    monkeypatch.setattr("hms_office.common.lan_share.claim_sidecar_lock", refuse)
    reader = windows()
    reader.open_document_path(doc)
    assert body(reader).strip() == "đọc được"
    assert reader._lan_hub is None and "Không chia sẻ được" in reader.lan_banner.msg_label.text()


def test_an_older_version_is_not_asked_to_edit_together(tmp_path):
    raw = {"host_machine": "PC", "host_ips": ["127.0.0.1"], "port": 5}
    old = lan_share.LanHostLock.from_dict(raw)
    QApplication.instance() or QApplication([])
    assert [b.isVisibleTo(b.parentWidget()) for b in SharedLanOpenDialog("x.docx", old).findChildren(QAbstractButton)].count(False) == 1


# ---------------------------------------------------------------- strangers on the network


@pytest.fixture
def hub(tmp_path, monkeypatch):
    real = asyncio.start_server

    async def local(cb, _host, port, **kw):
        return await real(cb, "127.0.0.1", port, **kw)

    monkeypatch.setattr(asyncio, "start_server", local)
    monkeypatch.setattr(lan_share, "detect_lan_ipv4_addresses", lambda: ["127.0.0.1"])
    QApplication.instance() or QApplication([])
    hub = LanDocumentHub("werd", tmp_path / "x.docx")
    hub.start(lambda: {"secret": 1})
    yield hub
    hub.stop()


def _stranger(hub):
    ctx = ssl.create_default_context()
    ctx.check_hostname, ctx.verify_mode = False, ssl.CERT_NONE
    sock = ctx.wrap_socket(socket.create_connection(("127.0.0.1", hub.port), 5))
    sock.settimeout(0.2)
    return sock


def _ask(sock) -> None:
    sock.sendall((json.dumps({"type": "access_request", "machine": "M", "user": "U", "protocol": lan_share.LAN_PROTOCOL}) + "\n").encode())


def _heard(sock, seconds: float = 3.0) -> str:
    got = b""
    end = time.monotonic() + seconds
    while time.monotonic() < end and b"access_decision" not in got:
        QApplication.processEvents()
        try:
            chunk = sock.recv(65536)
        except TimeoutError:
            continue
        except OSError:
            return "closed"
        if not chunk:
            return "closed"
        got += chunk
    return got.decode()


def test_strangers_cannot_flood_the_host_with_questions(hub):
    asked = []
    hub.access_requested.connect(asked.append)
    socks = [_stranger(hub) for _ in range(4)]
    for sock in socks:
        for _ in range(5):
            _ask(sock)
    pump(1.0)
    assert len(asked) == 1
    hub.respond_access_request(asked[0]["req_id"], "deny")
    pump(0.3)
    again = _stranger(hub)
    _ask(again)
    assert '"deny"' in _heard(again)
    assert len(asked) == 1
    for sock in (*socks, again):
        sock.close()


def test_a_stranger_cannot_fill_the_memory(hub):
    sock = _stranger(hub)
    try:
        sock.sendall(b"x" * 200_000)
    except OSError:
        pass
    assert _heard(sock) == "closed"
    sock.close()


def test_the_question_shows_names_as_text_and_no_key_answers_it():
    QApplication.instance() or QApplication([])
    req = {"machine": "<img src='//evil/x.png'>" * 9, "user": "</b><h1>IT", "peer_ip": "10.0.0.5"}
    dlg = HostApprovalDialog(req, "a&b<i>.docx")
    dlg.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen)
    dlg.show()
    shown = " ".join(x.text() for x in dlg.findChildren(QLabel))
    assert "<img" not in shown and "<h1>" not in shown and "<i>" not in shown
    buttons = dlg.findChildren(QAbstractButton)
    assert buttons and not any(b.isEnabled() for b in buttons)
    pump(1.0)
    assert all(b.isEnabled() for b in buttons)
    for press in (Qt.Key.Key_Space, Qt.Key.Key_Return):
        QTest.keyClick(dlg.focusWidget() or dlg, press)
    assert dlg.isVisible()
    dlg.close()


def test_no_private_key_stays_in_the_temp_folder(tmp_path, monkeypatch, request):
    import tempfile

    monkeypatch.setattr(tempfile, "tempdir", str(tmp_path))
    hub = request.getfixturevalue("hub")
    assert not list(tmp_path.rglob("*.pem")) and not list(tmp_path.rglob("*key*"))
    assert read_sidecar_lock(hub.doc_path) is not None
    hub.stop()
    assert not sidecar_lock_path(hub.doc_path).exists()


# ---------------------------------------------------------------- settings


def test_settings_that_cannot_be_written_do_not_stop_the_work(tmp_path, monkeypatch):
    blocked = tmp_path / "file"
    blocked.write_text("")
    monkeypatch.setattr(branding, "suite_data_dir", lambda: blocked / "sub")
    branding.record_suite_recent_file("werd", tmp_path / "a.docx")
    paths = SuiteRuntimePaths("werd", tmp_path, tmp_path, blocked / "sub" / "werd", False)
    assert i18n.save_persisted_setting("theme", "dark", paths) == "dark"


def test_a_file_read_at_the_same_moment_is_written_all_the_same(tmp_path, monkeypatch):
    real, tries = os.replace, []

    def busy(a, b):
        tries.append(1)
        if len(tries) < 3:
            raise PermissionError(5, "busy")
        real(a, b)

    monkeypatch.setattr(os, "replace", busy)
    assert runtime_paths.write_small_json(tmp_path / "x.json", [1])
    assert json.loads((tmp_path / "x.json").read_text()) == [1]
    assert [p.name for p in tmp_path.iterdir()] == ["x.json"]


def test_a_portable_copy_keeps_the_recent_files_with_it(tmp_path, monkeypatch):
    monkeypatch.setattr(runtime_paths, "_repo_root", lambda: tmp_path)
    assert branding.suite_data_dir() != tmp_path / "Data"
    (tmp_path / "portable.flag").write_text("")
    branding.record_suite_recent_file("werd", tmp_path / "a.docx")
    assert (tmp_path / "Data" / "recent_suite.json").is_file()
    assert runtime_paths.resolve_runtime_paths("werd").data_dir == tmp_path / "Data" / "werd"
    monkeypatch.setattr(runtime_paths, "_may_write_in", lambda _f: False)  # a write-protected stick
    paths = runtime_paths.resolve_runtime_paths("werd")
    assert not paths.portable and paths.data_dir.parent == branding.suite_data_dir()


def test_the_language_chosen_later_beats_the_one_the_hub_started_with(tmp_path, monkeypatch):
    monkeypatch.setenv("HMS_ESUITE_LANG", "vi")
    i18n.set_suite_language("en", persist=False)
    assert i18n.tr("Lưu", "Save", "저장") == "Save"


def test_access_files_are_not_offered_but_explained(tmp_path, user):
    spec = branding.get_app_spec("edata")
    assert not {".accdb", ".mdb"} & set(spec.extensions)
    assert branding.resolve_app_for_extension("Kho.ACCDB") is spec
    QApplication.instance() or QApplication([])
    win = AxessMainWindow(runtime_paths=SuiteRuntimePaths("edata", tmp_path, tmp_path, tmp_path / "data" / "edata", False))
    doc = tmp_path / "Kho.accdb"
    doc.write_bytes(b"\x00\x01\x00\x00Standard ACE DB\x00" + b"\x00" * 4000)
    data = QMimeData()
    data.setUrls([QUrl.fromLocalFile(str(doc))])
    win.dropEvent(QDropEvent(QPointF(5, 5), Qt.DropAction.CopyAction, data, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier))
    assert "Microsoft Access" in user["told"][0] and "hỏng" not in user["told"][0]
    assert "hỏng" in explain_file_error(ValueError("bad zip"), "vi")
    win.close()


class _Registry:
    """Stands in for ``winreg``: tests leave the registry of whoever runs them alone."""

    HKEY_CURRENT_USER, KEY_SET_VALUE, KEY_ALL_ACCESS, REG_SZ, REG_NONE = "HKCU", 0, 0, 1, 0

    class _Key(str):
        def __enter__(self):
            return self

        def __exit__(self, *_exc):
            return None

    def __init__(self):
        self.keys: dict[str, dict] = {}

    def CreateKey(self, _root, path):
        parts = path.split("\\")
        for n in range(1, len(parts) + 1):
            self.keys.setdefault("\\".join(parts[:n]), {})
        return self._Key(path)

    def OpenKey(self, _root, path, *_access):
        if path not in self.keys:
            raise FileNotFoundError(path)
        return self._Key(path)

    def SetValueEx(self, key, name, _zero, _kind, value):
        self.keys[key][name] = value

    def QueryValueEx(self, key, name):
        if name not in self.keys[key]:
            raise FileNotFoundError(name)
        return self.keys[key][name], 1

    def DeleteValue(self, key, name):
        if self.keys[key].pop(name, None) is None:
            raise FileNotFoundError(name)

    def EnumKey(self, key, index):
        found = [k for k in self.keys if k.rpartition("\\")[0] == key]
        if index >= len(found):
            raise OSError("no more")
        return found[index].rpartition("\\")[2]

    def DeleteKey(self, _root, path):
        del self.keys[path]


def test_registering_gives_access_files_back(monkeypatch):
    """Version 0.1.1 had taken them over."""
    from hms_office.common import os_integration

    reg = _Registry()
    monkeypatch.setattr(os_integration, "winreg", reg)
    prog = f"{branding.get_app_spec('edata').prog_id}.ACCDB"
    key = reg.CreateKey("", "T\\.accdb")
    reg.SetValueEx(key, "", 0, 1, prog)
    reg.SetValueEx(key, "HMSEsuitePrevDefault", 0, 1, "Access.Application.16")
    reg.CreateKey("", f"T\\{prog}\\shell")
    os_integration.register_suite_file_associations(class_prefix="T")
    assert reg.keys["T\\.accdb"] == {"": "Access.Application.16"}
    assert not [k for k in reg.keys if "ACCDB" in k]
    assert reg.keys["T\\.hdb"][""].endswith(".HDB")
    os_integration.unregister_suite_file_associations(class_prefix="T")
    assert not [k for k in reg.keys if "HMSE" in k]


# ---------------------------------------------------------------- printing and the hub


def test_printing_starts_with_the_paper_of_the_document(windows, monkeypatch):
    from PySide6.QtPrintSupport import QPrinter

    monkeypatch.delenv("HMS_FORCE_LAN_SHARE")
    win = windows()
    size = [297.0, 210.0]
    monkeypatch.setattr(win, "document_paper_mm", lambda: tuple(size))
    win.open_backstage("print")
    assert win.backstage.get_print_settings()["orientation"] == "landscape"
    box = win.backstage.print_orient_combo
    box.setCurrentIndex(box.findData("portrait"))
    win.open_backstage("print")
    assert win.backstage.get_print_settings()["orientation"] == "portrait", "the user has chosen"
    size[:] = [420.0, 297.0]
    win.open_backstage("print")
    printer = QPrinter()
    printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
    win.apply_backstage_print_settings(printer)
    assert printer.pageLayout().orientation() == QPageLayout.Orientation.Landscape
    printer.setPageMargins(QMarginsF(0, 0, 0, 0))
    full = printer.pageLayout().fullRect(QPageLayout.Unit.Millimeter)
    assert (round(full.width()), round(full.height())) == (420, 297)


def test_the_hub_opens_files_in_their_program_and_offers_no_saving(tmp_path, monkeypatch, user):
    QApplication.instance() or QApplication([])
    win = HubMainWindow(runtime_paths=SuiteRuntimePaths("esuite", tmp_path, tmp_path, tmp_path / "data" / "esuite", False))
    started = []
    monkeypatch.setattr("subprocess.Popen", lambda argv, **k: started.append(argv))
    doc = tmp_path / "a.docx"
    doc.write_bytes(b"x")
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: (str(doc), ""))
    win._shortcut_open.activated.emit()
    win.backstage.open_recent_requested.emit(str(doc))
    win.launch_app("esuite", str(doc))
    assert len(started) == 3 and all(argv[-1] == str(doc) and any("werd" in a or "edoc" in a for a in argv) for argv in started)
    assert not win._shortcut_save.isEnabled() and not win._shortcut_save_as.isEnabled()
    shown = [k for b, k in zip(win.backstage._nav_buttons, win.backstage._nav_keys) if not b.isHidden()]
    assert shown == ["bs.nav.info", "bs.nav.open", "bs.nav.options"]
    assert win.backstage._info_save_tile.isHidden()
    win.close()
