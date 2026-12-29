"""What an office worker does with HMS-EMAIL every day. Servers are fakes on 127.0.0.1."""

from __future__ import annotations

import base64
import datetime as dt
from email import message_from_bytes, policy
from email.message import EmailMessage
from email.utils import format_datetime
import json
from pathlib import Path
import re
import socket
import sqlite3
import ssl
import threading
from urllib.parse import quote

import pytest
from PySide6.QtCore import QUrl
from PySide6.QtGui import QColor, QDesktopServices, QImage
from PySide6.QtWidgets import QDialog, QFileDialog, QInputDialog, QLabel, QLineEdit, QMessageBox, QPlainTextEdit, QPushButton, QTextEdit

from hms_office.common import i18n
from hms_office.outlok import app as mail_app
from hms_office.outlok import store as mail_store
from hms_office.outlok.app import OutlokMainWindow
from hms_office.outlok.mime import file_name, parse_addresses, read_mail
from hms_office.outlok.store import OutlokStore

ME = "toi@congty.vn"


class _Server:
    def __init__(self, tls: ssl.SSLContext | None = None) -> None:
        self.tls, self.log = tls, []
        self.sock = socket.create_server(("127.0.0.1", 0))
        self.port = self.sock.getsockname()[1]
        threading.Thread(target=self._loop, daemon=True).start()

    def _loop(self) -> None:
        while True:
            try:
                conn, _ = self.sock.accept()
            except OSError:
                return
            threading.Thread(target=self._run, args=(conn,), daemon=True).start()

    def _run(self, conn: socket.socket) -> None:
        try:
            self.serve(conn)
        except OSError:
            pass
        finally:
            conn.close()


class Imap(_Server):
    """``mails`` maps UID to the raw mail."""

    def __init__(self, mails: dict[int, bytes], **kw) -> None:
        self.mails, self.validity, self.seen, self.refuse, self.drop = mails, 1, set(), set(), None
        super().__init__(**kw)

    def serve(self, conn: socket.socket) -> None:
        if self.tls:
            conn = self.tls.wrap_socket(conn, server_side=True)
        f = conn.makefile("rwb")

        def say(line: bytes) -> None:
            f.write(line + b"\r\n")
            f.flush()

        say(b"* OK fake")
        for line in f:
            tag, _, rest = line.strip().partition(b" ")
            self.log.append(rest.decode())
            up = rest.upper()
            if up.startswith(b"CAPABILITY"):
                say(b"* CAPABILITY IMAP4rev1")
            elif up.startswith((b"SELECT", b"EXAMINE")):
                say(b"* %d EXISTS" % len(self.mails))
                say(b"* OK [UIDVALIDITY %d] ok" % self.validity)
            elif up.startswith(b"UID SEARCH"):
                uids = sorted(self.mails)
                if m := re.search(rb"UID (\d+):(\d+|\*)$", up):
                    low, high = int(m[1]), max(uids, default=0) if m[2] == b"*" else int(m[2])
                    uids = [u for u in uids if min(low, high) <= u <= max(low, high)]
                say(b"* SEARCH " + b" ".join(b"%d" % u for u in uids))
            elif up.startswith(b"UID FETCH"):
                uid = int(rest.split()[2])
                if uid == self.drop:
                    conn.shutdown(socket.SHUT_RDWR)
                    return
                if uid in self.refuse:
                    say(tag + b" NO not now")
                    continue
                if b"PEEK" not in up:
                    self.seen.add(uid)
                raw = self.mails[uid]
                f.write(b"* 1 FETCH (UID %d BODY[] {%d}\r\n" % (uid, len(raw)) + raw + b")\r\n")
            say(tag + b" OK done")
            if up.startswith(b"LOGOUT"):
                return


class Smtp(_Server):
    def __init__(self, refuse: tuple[str, ...] = (), **kw) -> None:
        self.refuse, self.got = refuse, []
        super().__init__(**kw)

    def serve(self, conn: socket.socket) -> None:
        f = conn.makefile("rwb")

        def say(line: bytes) -> None:
            f.write(line + b"\r\n")
            f.flush()

        say(b"220 fake")
        to: list[str] = []
        while line := f.readline():
            line = line.strip()
            self.log.append(line.decode())
            up = line.upper()
            if up.startswith(b"EHLO"):
                say(b"250-fake")
                if self.tls and not isinstance(conn, ssl.SSLSocket):
                    say(b"250-STARTTLS")
                say(b"250 AUTH PLAIN")
            elif up == b"STARTTLS":
                say(b"220 go")
                conn = self.tls.wrap_socket(conn, server_side=True)
                f = conn.makefile("rwb")
            elif up.startswith(b"AUTH"):
                say(b"235 ok")
            elif up.startswith(b"RCPT"):
                who = re.search(rb"<(.*?)>", line)[1].decode()
                if who in self.refuse:
                    say(b"550 no such user")
                else:
                    to.append(who)
                    say(b"250 ok")
            elif up == b"DATA":
                say(b"354 go")
                data = b""
                while not data.endswith(b"\r\n.\r\n"):
                    data += f.readline()
                self.got.append((to, message_from_bytes(data[:-3], policy=policy.default)))
                to = []
                say(b"250 queued")
            elif up == b"QUIT":
                say(b"221 bye")
                return
            else:
                say(b"250 ok")


def _mail(subject: str, *, text: str | None = "Xin chào", html: str = "", files=(), mid: str | None = None, **headers) -> bytes:
    m = EmailMessage()
    m["Subject"] = subject
    m["From"] = headers.pop("sender", "Nguyễn Văn An <an@doitac.vn>")
    m["To"] = headers.pop("to", ME)
    m["Date"] = headers.pop("date", "Fri, 25 Dec 2026 08:00:00 +0700")
    if mid is not None:
        m["Message-ID"] = mid
    for k, v in headers.items():
        m[k] = v
    if text is not None:
        m.set_content(text)
        if html:
            m.add_alternative(html, subtype="html")
    else:
        m.set_content(html, subtype="html")
    for name, raw in files:
        m.add_attachment(raw, maintype="application", subtype="octet-stream", filename=name)
    return m.as_bytes(policy=policy.SMTP)


@pytest.fixture
def box(tmp_path):
    store = OutlokStore(tmp_path / "mail.db")
    yield store
    store.close()


@pytest.fixture
def shown(monkeypatch):
    """Every message the user gets."""
    texts: list[str] = []
    for kind in ("warning", "information"):
        monkeypatch.setattr(QMessageBox, kind, lambda *a, **k: texts.append(a[2]))
    return texts


@pytest.fixture
def win(qtbot, tmp_path, shown, monkeypatch):
    monkeypatch.setattr(i18n, "_ACTIVE_LANGUAGE", "vi")
    w = OutlokMainWindow(db_path=tmp_path / "win.db")
    qtbot.addWidget(w)
    w.store.conn.execute("DELETE FROM messages")
    yield w
    w.close()


def _account(store: OutlokStore, imap: int = 1, smtp: int = 1, tls: bool = False, **kw) -> None:
    store.save_account(ME, "127.0.0.1", imap, "127.0.0.1", smtp, "mk", use_ssl=tls, **kw)


def _all(store: OutlokStore, folder: str = "Inbox") -> list[dict]:
    return [m for m in store.list_messages(folder) if "hms.local" not in m["sender"]]


def _press(root, text: str) -> None:
    next(b for b in root.findChildren(QPushButton) if text in b.text()).click()


def _with_dialog(monkeypatch, action, fill) -> None:
    """Run ``action``, which opens a window, and let ``fill`` play the user in it."""

    def run(dlg) -> int:
        dlg.show()
        fill(dlg)
        return dlg.result()

    with monkeypatch.context() as m:
        m.setattr(QDialog, "exec", run)
        action()


def _select(win, text: str) -> dict:
    win._refresh_mail()
    row = next(i for i, m in enumerate(win._cur_msgs) if text in m["subject"])
    win.msg_list.setCurrentRow(row)
    return win._cur_msgs[row]


def _open_folder(win, folder: str) -> None:
    win._cur_folder = folder
    win._refresh_mail()


# ── Quick reply ─────────────────────────────────────────────────────────────


def test_quick_reply_is_sent(win, shown):
    server = Smtp()
    _account(win.store, smtp=server.port)
    win.store.store_read_mail(read_mail(_mail("Họp", mid="<hop@x>")), "Inbox")
    _select(win, "Họp")
    win.quick_reply_in.setText("Tôi sẽ đến")
    win._quick_reply_send_btn.click()
    (to, sent) = server.got[0]
    assert to == ["an@doitac.vn"] and sent["Subject"] == "Re: Họp" and sent["In-Reply-To"] == "<hop@x>"
    assert "Tôi sẽ đến" in sent.get_content()
    assert win.quick_reply_in.text() == "" and shown == []
    assert len(_all(win.store, "Sent")) == 1


def test_quick_reply_that_fails_stays_in_the_bar(win, shown):
    server = Smtp(refuse=("an@doitac.vn",))
    _account(win.store, smtp=server.port)
    win.store.store_read_mail(read_mail(_mail("Họp")), "Inbox")
    _select(win, "Họp")
    win.quick_reply_in.setText("Tôi sẽ đến")
    assert win.send_quick_reply() == 0
    assert win.quick_reply_in.text() == "Tôi sẽ đến" and len(shown) == 1 and "an@doitac.vn" in shown[0]
    assert _all(win.store, "Sent") == []


def test_quick_reply_without_account_says_it_was_not_sent(win):
    win.store.store_read_mail(read_mail(_mail("Họp")), "Inbox")
    _select(win, "Họp")
    win.send_quick_reply("Tôi sẽ đến")
    assert win.store.list_messages("Sent") == [] and len(win.store.list_messages("Drafts")) == 1
    assert "CHƯA GỬI" in win.status_left.text()


# ── Sending ─────────────────────────────────────────────────────────────────


def _draft_with_file(win, tmp_path) -> int:
    src = tmp_path / "Hợp đồng.txt"
    src.write_bytes(b"HOP DONG")
    mid = win.store.add_message(folder="Drafts", subject="Nháp", sender=ME, recipients="a@x.vn", body="gửi kèm")
    win.store.set_attachments(mid, [(src.name, src.read_bytes())])
    src.unlink()
    _open_folder(win, "Drafts")
    _select(win, "Nháp")
    return mid


def test_draft_is_sent_with_its_attachments(win, tmp_path, monkeypatch, shown):
    server = Smtp()
    _account(win.store, smtp=server.port)
    _draft_with_file(win, tmp_path)
    _with_dialog(monkeypatch, win._rp_edit_draft_btn.click, lambda dlg: _press(dlg, "Gửi SMTP"))
    [(_, sent)] = server.got
    assert [(p.get_filename(), p.get_content()) for p in sent.iter_attachments()] == [("Hợp đồng.txt", b"HOP DONG")]
    assert win.store.list_messages("Drafts") == [] and shown == []
    [kept] = _all(win.store, "Sent") or win.store.list_messages("Sent")
    assert win.store.get_attachment_path(kept["id"], "Hợp đồng.txt").read_bytes() == b"HOP DONG"


def test_draft_whose_file_is_gone_is_not_sent(win, tmp_path, monkeypatch, shown):
    server = Smtp()
    _account(win.store, smtp=server.port)
    mid = _draft_with_file(win, tmp_path)
    win.store.get_attachment_path(mid, "Hợp đồng.txt").unlink()
    _with_dialog(monkeypatch, win.open_draft_for_edit, lambda dlg: _press(dlg, "Gửi SMTP"))
    assert server.got == [] and "Hợp đồng.txt" in shown[0]
    assert len(win.store.list_messages("Drafts")) == 1


def test_everyone_named_gets_the_mail(box):
    server = Smtp()
    _account(box, smtp=server.port)
    box.send_smtp('a@x.vn; "Trần, Bích" <b@x.vn>, c@x.vn;', "Hai người", "x", cc_addr="d@x.vn", bcc_addr="e@x.vn")
    [(to, sent)] = server.got
    assert sorted(to) == ["a@x.vn", "b@x.vn", "c@x.vn", "d@x.vn", "e@x.vn"]
    assert sent["Bcc"] is None and sent["Date"] and sent["Message-ID"].endswith("@congty.vn>")


@pytest.mark.parametrize("to", ["a@x.vn; Nguyễn Văn A", "", "a@", "a@x.vn b@x.vn"])
def test_wrong_address_stops_the_mail(box, to):
    server = Smtp()
    _account(box, smtp=server.port)
    with pytest.raises(ValueError):
        box.send_smtp(to, "x", "x")
    assert server.got == [] and box.list_messages("Sent") == []


def test_refused_receiver_is_named(win, monkeypatch, shown):
    server = Smtp(refuse=("b@x.vn",))
    _account(win.store, smtp=server.port)

    def fill(dlg) -> None:
        dlg.findChildren(QLineEdit)[0].setText("a@x.vn, b@x.vn")
        _press(dlg, "Gửi SMTP")

    _with_dialog(monkeypatch, lambda: win._on_command("ol.new_mail"), fill)
    assert server.got[0][0] == ["a@x.vn"]
    assert len(shown) == 1 and "b@x.vn" in shown[0] and "a@x.vn" not in shown[0]


def test_formatted_text_is_sent_as_html_with_plain_text(win, monkeypatch):
    server = Smtp()
    _account(win.store, smtp=server.port)
    monkeypatch.setattr(QInputDialog, "getText", lambda *a, **k: ("https://hms.vn/hopdong", True))

    def fill(dlg) -> None:
        dlg.findChildren(QLineEdit)[0].setText("a@x.vn")
        dlg.findChildren(QTextEdit)[0].setPlainText("Xem ở đây")
        _press(dlg, "🔗")
        _press(dlg, "Gửi SMTP")

    _with_dialog(monkeypatch, lambda: win._on_command("ol.new_mail"), fill)
    [(_, sent)] = server.got
    assert sent.get_content_type() == "multipart/alternative"
    assert 'href="https://hms.vn/hopdong"' in sent.get_body(("html",)).get_content()
    assert "Xem ở đây" in sent.get_body(("plain",)).get_content()
    assert win.store.list_messages("Sent")[0]["is_html"] == 1


def test_forward_takes_the_attachments_along(win, monkeypatch):
    server = Smtp()
    _account(win.store, smtp=server.port)
    win.store.store_read_mail(read_mail(_mail("Hợp đồng", text="Nội dung", files=[("hd.pdf", b"%PDF")])), "Inbox")
    _select(win, "Hợp đồng")

    def fill(dlg) -> None:
        dlg.findChildren(QLineEdit)[0].setText("kt@x.vn")
        _press(dlg, "Gửi SMTP")

    _with_dialog(monkeypatch, lambda: win._on_command("ol.forward"), fill)
    [(_, sent)] = server.got
    assert [(p.get_filename(), p.get_content()) for p in sent.iter_attachments()] == [("hd.pdf", b"%PDF")]
    text = sent.get_body().get_content()
    assert "an@doitac.vn" in text and "Nội dung" in text


def test_reply_all_includes_cc_but_not_me(win, monkeypatch):
    _account(win.store)
    win.store.store_read_mail(read_mail(_mail("Họp", to=f"{ME}, ban@congty.vn", Cc="sep@congty.vn")), "Inbox")
    _select(win, "Họp")
    seen = []
    _with_dialog(
        monkeypatch,
        lambda: win._on_command("ol.reply_all"),
        lambda dlg: seen.extend(e.text() for e in dlg.findChildren(QLineEdit)[:2]),
    )
    assert "an@doitac.vn" in seen[0] and "ban@congty.vn" in seen[0] and ME not in seen[0]
    assert seen[1] == "sep@congty.vn"


@pytest.mark.parametrize(("answer", "drafts", "closed"), [("Lưu Thư nháp", 1, True), ("Bỏ thư", 0, True), ("Viết tiếp", 0, False)])
def test_closing_the_compose_window_asks(win, monkeypatch, answer, drafts, closed):
    asked, visible = [], []

    def ask(box) -> int:
        asked.append(box.text())
        next(b for b in box.buttons() if b.text() == answer).click()
        return 0

    def fill(dlg) -> None:
        dlg.findChildren(QTextEdit)[0].setPlainText("một trang dài")
        dlg.close()
        visible.append(dlg.isVisible())
        dlg.hide()

    monkeypatch.setattr(QMessageBox, "exec", ask)
    _with_dialog(monkeypatch, lambda: win._on_command("ol.new_mail"), fill)
    assert len(asked) == 1 and visible == [not closed]
    kept = win.store.list_messages("Drafts")
    assert len(kept) == drafts and all("một trang dài" in m["body"] for m in kept)


def test_untouched_compose_window_closes_without_a_question(win, monkeypatch):
    monkeypatch.setattr(QMessageBox, "exec", lambda *a: pytest.fail("asked"))
    _with_dialog(monkeypatch, lambda: win._on_command("ol.new_mail"), lambda dlg: dlg.close())
    assert win.store.list_messages("Drafts") == []


def test_mail_being_written_is_kept_every_minute(win, monkeypatch):
    server = Smtp()
    _account(win.store, smtp=server.port)
    counts = []

    def fill(dlg) -> None:
        dlg.findChildren(QLineEdit)[0].setText("a@x.vn")
        for text in ("một", "một hai"):
            dlg.findChildren(QTextEdit)[0].setPlainText(text)
            [t for t in dlg.findChildren(mail_app.QTimer) if t.interval() == 60_000][0].timeout.emit()
            counts.append([m["body"] for m in win.store.list_messages("Drafts")])
        _press(dlg, "Gửi SMTP")

    _with_dialog(monkeypatch, lambda: win._on_command("ol.new_mail"), fill)
    assert counts == [["một"], ["một hai"]]
    assert win.store.list_messages("Drafts") == [] and len(server.got) == 1


# ── Receiving ───────────────────────────────────────────────────────────────


def test_received_mail_is_complete(box):
    server = Imap(
        {
            5: _mail("Có tệp", files=[("Hóa đơn.pdf", b"%PDF")], Cc="sep@congty.vn", Importance="High"),
            6: _mail("HTML", text=None, html="<h1>Khuyến mãi</h1>"),
        }
    )
    _account(box, imap=server.port)
    assert box.sync_imap().new == 2
    by = {m["subject"]: m for m in _all(box)}
    assert box.get_attachment_path(by["Có tệp"]["id"], "Hóa đơn.pdf").read_bytes() == b"%PDF"
    assert by["Có tệp"]["cc"] == "sep@congty.vn" and by["Có tệp"]["importance"] == "High"
    assert by["HTML"]["is_html"] == 1
    assert server.seen == set()


def test_odd_mails_do_not_stop_the_others(box):
    odd = _mail("Lạ", mid="<la@x>")
    server = Imap(
        {
            1: _mail("Trước", mid="<1@x>"),
            2: odd.replace(b'charset="utf-8"', b'charset="x-unknown"'),
            3: odd.replace(b"<la@x>", b"<lb@x>").replace(b'charset="utf-8"', b'charset=""'),
            4: b"From: =?utf-8?B?!!!?= <a@x.vn>, <\r\nMessage-ID: <\r\nSubject: b\xc3\xa1o\r\n\r\nch\xc3\xa0o",
            5: b"\x00\x01\xff",
            6: _mail("Sau", mid="<6@x>"),
        }
    )
    _account(box, imap=server.port)
    assert box.sync_imap().new == 6
    found = {m["subject"]: m["body"].strip() for m in _all(box)}
    assert found["Lạ"] == "Xin chào" and found["báo"] == "chào" and {"Trước", "Sau"} <= found.keys()


def test_every_new_mail_is_fetched_and_older_ones_on_request(box):
    server = Imap({n: _mail(f"Thư {n:03}", mid=f"<{n}@x>") for n in range(1, 71)})
    _account(box, imap=server.port)
    first = box.sync_imap()
    assert first.new == 50 and first.older_left
    server.mails.update({n: _mail(f"Thư {n:03}", mid=f"<{n}@x>") for n in range(71, 141)})
    assert box.sync_imap().new == 70
    assert box.sync_imap().new == 0
    older = box.sync_imap(older=True)
    assert older.new == 20 and not older.older_left
    assert sorted(m["subject"] for m in _all(box)) == [f"Thư {n:03}" for n in range(1, 141)]


def test_receiving_goes_on_after_a_break(box):
    server = Imap({n: _mail(f"Thư {n}", mid=f"<{n}@x>") for n in range(1, 6)})
    _account(box, imap=server.port)
    server.drop = 3
    with pytest.raises(Exception):
        box.sync_imap()
    assert len(_all(box)) == 2
    server.drop, server.refuse = None, {4}
    got = box.sync_imap()
    assert (got.new, got.missed) == (2, 1)
    server.refuse = set()
    assert box.sync_imap().new == 1
    assert len(_all(box)) == 5


def test_mails_without_or_with_the_same_message_id_all_appear(box):
    server = Imap({1: _mail("A"), 2: _mail("B")})
    _account(box, imap=server.port)
    assert box.sync_imap().new == 2
    server.mails = {3: _mail("C"), 4: _mail("D"), 5: _mail("Máy quét 1", mid="<scan>"), 6: _mail("Máy quét 2", mid="<scan>")}
    assert box.sync_imap().new == 4
    server.validity = 2  # the server numbers its mails anew
    assert box.sync_imap().new == 0
    assert len(_all(box)) == 6


def test_a_mail_to_myself_arrives(box):
    smtp = Smtp()
    _account(box, smtp=smtp.port)
    box.send_smtp(ME, "Ghi nhớ", "x")
    server = Imap({1: smtp.got[0][1].as_bytes()})
    _account(box, imap=server.port)
    assert box.sync_imap().new == 1


def test_deleted_mail_does_not_come_back(box):
    server = Imap({1: _mail("Bỏ", mid="<1@x>", files=[("a.txt", b"a")])})
    _account(box, imap=server.port)
    box.sync_imap()
    box.delete_message(_all(box)[0]["id"])
    box.empty_trash()
    assert not list(box.attachments_dir.rglob("*.txt"))
    assert box.sync_imap().new == 0 and _all(box) == []


def test_newest_mail_is_on_top_also_after_loading_older_ones(win):
    server = Imap({n: _mail(f"Thư {n}", mid=f"<{n}@x>", date=f"Fri, 25 Dec 2026 0{n}:00:00 +0700") for n in range(1, 6)})
    _account(win.store, imap=server.port)
    win.store.sync_imap(limit=2)
    win._on_command("ol.load_older")
    win._refresh_mail()
    assert [m["subject"] for m in win._cur_msgs] == [f"Thư {n}" for n in (5, 4, 3, 2, 1)]


def test_mailbox_of_the_version_before_is_kept_and_completed(tmp_path):
    db = tmp_path / "cu.db"
    OutlokStore(db).close()
    old = sqlite3.connect(db)
    old.execute("DELETE FROM messages")
    for table, column in (("messages", "message_id"), ("messages", "fully_read"), ("accounts", "allow_own_cert"), ("accounts", "cert_pins")):
        old.execute(f"ALTER TABLE {table} DROP COLUMN {column}")
    date = "Fri, 25 Dec 2026 08:00:00 +0700"
    for uid, folder, subject in (("<a@x>", "Archive", "Có tệp"), ("imap-2", "Inbox", "Không ID"), ("x1", "Inbox", "Thư khác")):
        old.execute(
            "INSERT INTO messages(uid, folder, subject, sender, sent_at, body, is_read, flagged) VALUES (?,?,?,'An <an@x>',?,'Xin chào\n',1,1)",
            (uid, folder, subject, date),
        )
    server = Imap({1: _mail("Có tệp", mid="<a@x>", files=[("a.txt", b"a")]), 2: _mail("Không ID"), 3: _mail("Mới", mid="<c@x>")})
    old.execute(
        "INSERT INTO accounts(email, imap_host, imap_port, use_ssl, password_enc) VALUES (?, '127.0.0.1', ?, 0, ?)",
        (ME, server.port, "raw:" + base64.b64encode(b"mk").decode()),
    )
    old.commit()
    old.close()
    store = OutlokStore(db)
    try:
        assert store.get_account()["allow_own_cert"] == 0
        assert store.sync_imap().new == 1
        rows = {m["subject"]: m for m in store.conn.execute("SELECT * FROM messages")}
        assert len(rows) == 4 == store.conn.execute("SELECT COUNT(*) FROM messages").fetchone()[0]
        kept = rows["Có tệp"]
        assert (kept["folder"], kept["is_read"], kept["flagged"]) == ("Archive", 1, 1)
        assert store.get_attachment_path(kept["id"], "a.txt").read_bytes() == b"a"
        assert rows["Thư khác"]["sent_at"][:8] == "2026-12-"
    finally:
        store.close()


# ── Who the server is ───────────────────────────────────────────────────────


@pytest.fixture(scope="module")
def own_certs(tmp_path_factory):
    """Two self-signed certificates, made on the spot."""
    from cryptography import x509
    from cryptography.hazmat.primitives import hashes, serialization
    from cryptography.hazmat.primitives.asymmetric import ec
    from cryptography.x509.oid import NameOID

    contexts = []
    for n in range(2):
        key = ec.generate_private_key(ec.SECP256R1())
        name = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "mail.congty.vn")])
        now = dt.datetime.now(dt.timezone.utc)
        cert = (
            x509.CertificateBuilder()
            .subject_name(name)
            .issuer_name(name)
            .public_key(key.public_key())
            .serial_number(x509.random_serial_number())
            .not_valid_before(now - dt.timedelta(days=1))
            .not_valid_after(now + dt.timedelta(days=9))
            .sign(key, hashes.SHA256())
        )
        file = tmp_path_factory.mktemp("cert") / f"{n}.pem"
        pem = serialization.Encoding.PEM
        file.write_bytes(
            key.private_bytes(pem, serialization.PrivateFormat.PKCS8, serialization.NoEncryption()) + cert.public_bytes(pem)
        )
        ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
        ctx.load_cert_chain(file)
        contexts.append(ctx)
    return contexts


def test_password_is_not_given_to_an_unknown_server(box, own_certs):
    imap, smtp = Imap({1: _mail("x")}, tls=own_certs[0]), Smtp(tls=own_certs[0])
    _account(box, imap.port, smtp.port, tls=True)
    with pytest.raises(RuntimeError, match="127.0.0.1"):
        box.sync_imap()
    with pytest.raises(RuntimeError, match="127.0.0.1"):
        box.send_smtp("a@x.vn", "x", "x")
    assert not [line for line in imap.log + smtp.log if line.startswith(("LOGIN", "AUTH"))]
    assert smtp.got == []


def test_mail_over_ssl_port_checks_the_server_too(box, monkeypatch):
    used = []

    def connect(*_a, context=None, **_k):
        used.append(context)
        raise OSError("stop here")

    monkeypatch.setattr(mail_store.smtplib, "SMTP_SSL", connect)
    _account(box, smtp=465, tls=True)
    with pytest.raises(OSError):
        box.send_smtp("a@x.vn", "x", "x")
    assert used[0].verify_mode == ssl.CERT_REQUIRED and used[0].check_hostname


def test_own_certificate_needs_consent_and_must_stay_the_same(box, own_certs):
    imap, smtp = Imap({1: _mail("x")}, tls=own_certs[0]), Smtp(tls=own_certs[0])
    _account(box, imap.port, smtp.port, tls=True, allow_own_cert=True)
    assert box.sync_imap().new == 1
    box.send_smtp("a@x.vn", "x", "x")
    assert len(smtp.got) == 1
    imap.log.clear()
    imap.tls = own_certs[1]
    with pytest.raises(RuntimeError):
        box.sync_imap()
    assert not [line for line in imap.log if line.startswith("LOGIN")]


def test_account_window_leaves_checking_on(win, monkeypatch):
    def fill(dlg) -> None:
        [chk] = [c for c in dlg.findChildren(mail_app.QCheckBox) if "tự ký" in c.text()]
        assert not chk.isChecked()
        _press(dlg, "Lưu tài khoản")

    _with_dialog(monkeypatch, win._account_dialog, fill)
    assert win.store.get_account()["allow_own_cert"] == 0


# ── Hostile mail ────────────────────────────────────────────────────────────


@pytest.mark.parametrize("form", ["{p}", "file:///{p}", "{unc}", "file:{unc}"])
def test_nothing_named_in_a_mail_is_loaded(win, tmp_path, form):
    picture = tmp_path / "secret.png"
    image = QImage(300, 60, QImage.Format.Format_RGB32)
    image.fill(QColor("#ff0000"))
    image.save(str(picture))
    p = picture.as_posix()
    address = form.format(p=p, unc=f"//127.0.0.1/{p[0]}$/{quote(p[3:])}")
    for mail in (
        _mail("Ảnh", text=None, html=f'<body background="{address}"><img src="{address}"><table background="{address}"><tr><td>x</td></tr></table></body>'),
        _mail(f'Ảnh <img src="{address}">', sender="Vietcombank <kegian@evil.example>"),
    ):
        mid = win.store.store_read_mail(read_mail(mail), "Inbox")
        win._show_message(mid)
        win.show()
        for view in (win.msg_body, win.msg_hdr):
            shot = view.grab().toImage()
            red = sum(shot.pixelColor(x, y) == QColor("#ff0000") for x in range(0, shot.width(), 5) for y in range(0, shot.height(), 5))
            assert red == 0
    assert "&lt;kegian@evil.example&gt;" in win.msg_hdr.text() and "&lt;img" in win.msg_hdr.text()
    editor = mail_app._MailEdit()
    editor.setHtml(f'<img src="{address}">')
    assert editor.document().size().width() < 300


def test_links_show_where_they_lead(win, monkeypatch, shown):
    opened, asked = [], []
    monkeypatch.setattr(QDesktopServices, "openUrl", lambda url: opened.append(url.toString()))
    monkeypatch.setattr(QMessageBox, "question", lambda *a, **k: (asked.append(a[2]), QMessageBox.StandardButton.Yes)[1])
    win.msg_body.setPlainText("thư")
    win.msg_body.anchorClicked.emit(QUrl("https://evil.example/login"))
    win.msg_body.anchorClicked.emit(QUrl("file:///C:/Windows/win.ini"))
    assert opened == ["https://evil.example/login"] and "evil.example" in asked[0]
    assert len(shown) == 1 and win.msg_body.toPlainText() == "thư"


# ── Attachments ─────────────────────────────────────────────────────────────


def test_any_attachment_name_can_be_opened_and_saved(win, tmp_path, monkeypatch):
    files = [
        ("Bạn có rảnh?.docx", b"1"),
        ("image.png", b"2"),
        ("image.png", b"3"),
        ("Báo cáo " * 35 + ".docx", b"4"),
        ("..\\..\\x.exe", b"5"),
        ("Hợp đồng: bản cuối.pdf", b"6"),
        ("CON.txt", b"7"),
    ]
    path = tmp_path / "thu.eml"
    path.write_bytes(_mail("Nhiều tệp", files=files))
    win.open_document_path(path)
    names = json.loads(win._cur_msgs[win.msg_list.currentRow()]["attachments_json"])
    assert len(names) == len(files) and not win._save_att_btn.isHidden()
    for name, (_, raw) in zip(names, files):
        dest = tmp_path / "luu" / name
        monkeypatch.setattr(QInputDialog, "getItem", lambda *a, _n=name, **k: (_n, True))
        monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, _d=dest, **k: (str(_d), ""))
        win._save_att_btn.click()
        assert dest.read_bytes() == raw
    assert not (tmp_path / "x.exe").exists()


def test_file_names_are_ones_windows_permits():
    assert file_name("a/b\\c?.txt") == "c_.txt"
    assert file_name("") == file_name("..") == "attachment.bin"
    assert len(file_name("x" * 300 + ".docx")) == 120 and file_name("x" * 300 + ".docx").endswith(".docx")


def test_mail_attached_to_a_mail_is_kept(box):
    m = EmailMessage()
    m["Subject"] = "Chuyển kèm"
    m.set_content("xem thư")
    m.add_attachment(message_from_bytes(_mail("Bên trong"), policy=policy.default))
    [(name, raw)] = read_mail(m.as_bytes()).attachments
    assert name == "Bên trong.eml" and read_mail(raw).subject == "Bên trong"


def test_mbox_and_saved_eml_keep_everything(box, tmp_path):
    raw = _mail("Báo giá", text=None, html="<p>Xin <b>chào</b></p>", files=[("Báo giá.pdf", b"%PDF")]).replace(b"\r\n", b"\n")
    path = tmp_path / "thu.mbox"
    path.write_bytes(b"From an@x Fri Dec 25 08:00:00 2026\n" + raw + b"\nFrom an@x Fri Dec 25\n" + _mail("Hai").replace(b"\r\n", b"\n"))
    assert box.import_mbox_file(path) == 2
    mail = next(m for m in _all(box) if m["subject"] == "Báo giá")
    box.export_eml_file(mail["id"], tmp_path / "ra.eml")
    back = read_mail((tmp_path / "ra.eml").read_bytes())
    assert (back.is_html, back.body.strip(), back.sent_at) == (True, "<p>Xin <b>chào</b></p>", mail["sent_at"])
    assert back.attachments == [("Báo giá.pdf", b"%PDF")]


# ── Contacts and reminders ──────────────────────────────────────────────────


def test_changing_a_phone_number_keeps_the_rest(win, monkeypatch):
    win.store.add_contact("Bích", "b@x.vn", "0909", address="12 Lê Lợi", notes="Khách VIP\nsáng", birthday="1990-05-01")
    win._refresh_contacts()

    def fill(dlg) -> None:
        texts = [e.text() for e in dlg.findChildren(QLineEdit)]
        assert "12 Lê Lợi" in texts and "1990-05-01" in texts
        assert "Khách VIP" in dlg.findChildren(QPlainTextEdit)[0].toPlainText()
        dlg.findChildren(QLineEdit)[2].setText("0911")
        _press(dlg, "Cập nhật")

    _with_dialog(monkeypatch, lambda: win._edit_contact_dialog(0), fill)
    [c] = win.store.list_contacts()
    assert (c["phone"], c["address"], c["notes"], c["birthday"]) == ("0911", "12 Lê Lợi", "Khách VIP\nsáng", "1990-05-01")
    win.store.update_contact(c["id"], "Bích", phone="1")
    assert win.store.list_contacts()[0]["address"] == "12 Lê Lợi"


def test_reminder_appears_once_and_again_when_asked(win):
    now = dt.datetime.now().replace(microsecond=0)
    win.store.add_event("Sắp họp <b>", (now + dt.timedelta(minutes=5)).isoformat(), reminder_min=15)
    win.store.add_event("Để sau", (now + dt.timedelta(minutes=50)).isoformat(), reminder_min=15)
    win.show()
    assert win._reminder_timer.isActive()
    win._check_reminders()
    win._check_reminders()
    [dlg] = win._reminder_dialogs.values()
    assert "Sắp họp <b>" in dlg.findChildren(QLabel)[0].text()
    _press(dlg, "Nhắc lại")
    assert win.store.due_reminders() == []
    [again] = win.store.due_reminders(now + dt.timedelta(minutes=6))
    win.store.settle_reminder(again["reminder_key"])
    assert win.store.due_reminders(now + dt.timedelta(minutes=6)) == []


def test_addresses_are_cut_at_the_right_places():
    good, bad = parse_addresses('"A; B" <a@x.vn>;b@x.vn\nHoa')
    assert [a.addr_spec for a in good] == ["a@x.vn", "b@x.vn"] and bad == ["Hoa"]


# ── Automatic replies ───────────────────────────────────────────────────────


def _today(minutes: int = 5) -> str:
    return format_datetime(dt.datetime.now(dt.UTC) + dt.timedelta(minutes=minutes))


def test_each_person_gets_one_automatic_reply(box):
    server = Imap({1: _mail("Cũ", mid="<1@x>")})
    out = Smtp()
    _account(box, imap=server.port, smtp=out.port)
    box.sync_imap()
    box.set_ooo_settings(enabled=True, subject="Tôi nghỉ phép", body="Hẹn thứ Hai")
    server.mails.update({2: _mail("Báo giá", mid="<2@x>", date=_today()), 3: _mail("Nhắc lại", mid="<3@x>", date=_today())})
    assert box.sync_imap().answered == 1
    server.mails[4] = _mail("Nữa", mid="<4@x>", date=_today())
    assert box.sync_imap().answered == 0
    [(to, mail)] = out.got
    assert to == ["an@doitac.vn"] and mail["Subject"] == "Tôi nghỉ phép: Báo giá" and "Hẹn thứ Hai" in mail.get_content()
    assert mail["Auto-Submitted"] == "auto-replied" and mail["In-Reply-To"] == "<2@x>"


@pytest.mark.parametrize(
    "headers",
    [
        {"List-Unsubscribe": "<mailto:x@y.vn>"},
        {"Auto-Submitted": "auto-replied"},
        {"Precedence": "bulk"},
        {"sender": "Tin <no-reply@shop.vn>"},
        {"sender": f"Tôi <{ME}>"},
        {"to": "tat-ca@congty.vn"},
        {"date": "Fri, 01 Dec 2023 08:00:00 +0700"},
    ],
)
def test_robots_lists_and_old_mail_get_no_automatic_reply(box, headers):
    server = Imap({1: _mail("Cũ", mid="<1@x>")})
    out = Smtp()
    _account(box, imap=server.port, smtp=out.port)
    box.sync_imap()
    box.set_ooo_settings(enabled=True, subject="Nghỉ", body="Hẹn")
    server.mails[2] = _mail("Mới", mid="<2@x>", **{"date": _today(), **headers})
    got = box.sync_imap()
    assert got.new == 1 and got.answered == 0 and out.got == []


def test_automatic_replies_stop_after_the_last_day_and_when_switched_off(box):
    server = Imap({1: _mail("Cũ", mid="<1@x>")})
    out = Smtp()
    _account(box, imap=server.port, smtp=out.port)
    box.sync_imap()
    box.set_ooo_settings(enabled=True, subject="Nghỉ", body="Hẹn", until=(dt.date.today() - dt.timedelta(days=1)).isoformat())
    server.mails[2] = _mail("Mới", mid="<2@x>", date=_today())
    box.sync_imap()
    box.set_ooo_settings(enabled=False, subject="Nghỉ", body="Hẹn")
    server.mails[3] = _mail("Mới nữa", mid="<3@x>", date=_today())
    box.sync_imap()
    assert out.got == [] and len(_all(box)) == 3


def test_a_reply_that_fails_does_not_lose_the_mail(box):
    server = Imap({1: _mail("Cũ", mid="<1@x>")})
    out = Smtp(refuse=("an@doitac.vn",))
    _account(box, imap=server.port, smtp=out.port)
    box.sync_imap()
    box.set_ooo_settings(enabled=True, subject="Nghỉ", body="Hẹn")
    server.mails[2] = _mail("Mới", mid="<2@x>", date=_today())
    got = box.sync_imap()
    assert (got.new, got.answered) == (1, 0) and box.get_ooo_settings()["answered"] == []


def test_a_sender_that_cannot_be_answered_does_not_stop_the_others(box):
    server = Imap({1: _mail("Cũ", mid="<1@x>")})
    out = Smtp()
    _account(box, imap=server.port, smtp=out.port)
    box.sync_imap()
    box.set_ooo_settings(enabled=True, subject="Nghỉ", body="Hẹn")
    server.mails.update({2: _mail("Hỏng", mid="<2@x>", sender="chi-co-ten", date=_today()), 3: _mail("Tốt", mid="<3@x>", date=_today())})
    assert box.sync_imap().answered == 1
    assert [to for to, _mail_sent in out.got] == [["an@doitac.vn"]]
