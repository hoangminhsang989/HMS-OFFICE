"""SQLite FTS5 mail/PIM store, Win32 DPAPI secret protection, Rules & IMAP/SMTP client."""

from __future__ import annotations

import base64
import csv
import ctypes
import ctypes.wintypes as wt
import datetime as _dt
from email import message_from_bytes
from email.message import EmailMessage
from email.policy import compat32
from email.utils import format_datetime, formatdate, getaddresses, make_msgid, parseaddr, parsedate_to_datetime
import hashlib
import imaplib
import json
from pathlib import Path
import re
import shutil
import smtplib
import sqlite3
import ssl
import sys
from typing import Any, Callable, NamedTuple, TypeVar
import uuid

import hms_office_core

from hms_office.common.i18n import tr
from hms_office.common.safe_files import atomic_path
from hms_office.outlok.ics_timezones import occurrence_uid, read_calendar
from hms_office.outlok.mime import ReadMail, file_name, local_time, parse_addresses, read_mail, split_mbox, unique_file_names
from hms_office.outlok.recurrence import add_months, occurrence_dates

_Client = TypeVar("_Client", imaplib.IMAP4, smtplib.SMTP)
_NETWORK_TIMEOUT = 20  # seconds without an answer


class SyncResult(NamedTuple):
    new: int
    older_left: bool  # mails before the oldest one fetched are still only on the server
    missed: int  # mails the server did not hand over; asked for again next time
    answered: int = 0  # automatic replies sent for the new mails


class SentMail(NamedTuple):
    msg_id: int
    refused: list[str]  # receivers the server did not accept
    files_kept: bool  # the copy in "Sent" has its attachments


def dpapi_protect(secret: str) -> str:
    """Encrypt ``secret`` with Windows CryptProtectData (CurrentUser) or UTF-8 fallback."""
    raw = secret.encode("utf-8")
    if sys.platform != "win32" or not raw:
        return "raw:" + base64.b64encode(raw).decode("ascii")
    class DATA_BLOB(ctypes.Structure):
        _fields_ = [("cbData", wt.DWORD), ("pbData", ctypes.POINTER(ctypes.c_ubyte))]

    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    buf = (ctypes.c_ubyte * len(raw)).from_buffer_copy(raw)
    blob_in = DATA_BLOB(len(raw), buf)
    blob_out = DATA_BLOB()
    if not crypt32.CryptProtectData(ctypes.byref(blob_in), "HMS-EMAIL", None, None, None, 0, ctypes.byref(blob_out)):
        return "raw:" + base64.b64encode(raw).decode("ascii")
    try:
        out_bytes = bytes(ctypes.string_at(blob_out.pbData, blob_out.cbData))
        return "dpapi:" + base64.b64encode(out_bytes).decode("ascii")
    finally:
        kernel32.LocalFree(blob_out.pbData)


def dpapi_unprotect(token: str) -> str:
    if not token:
        return ""
    if token.startswith("raw:"):
        return base64.b64decode(token[4:]).decode("utf-8", errors="replace")
    if token.startswith("dpapi:") and sys.platform == "win32":
        raw = base64.b64decode(token[6:])
        if not raw:
            return ""
        class DATA_BLOB(ctypes.Structure):
            _fields_ = [("cbData", wt.DWORD), ("pbData", ctypes.POINTER(ctypes.c_ubyte))]

        crypt32 = ctypes.windll.crypt32
        kernel32 = ctypes.windll.kernel32
        buf = (ctypes.c_ubyte * len(raw)).from_buffer_copy(raw)
        blob_in = DATA_BLOB(len(raw), buf)
        blob_out = DATA_BLOB()
        if crypt32.CryptUnprotectData(ctypes.byref(blob_in), None, None, None, None, 0, ctypes.byref(blob_out)):
            try:
                return bytes(ctypes.string_at(blob_out.pbData, blob_out.cbData)).decode("utf-8", errors="replace")
            finally:
                kernel32.LocalFree(blob_out.pbData)
    return ""


def _ics_escape(text: Any) -> str:
    """Escape an iCalendar/vCard text value."""
    s = str(text or "").replace("\r\n", "\n").replace("\r", "\n")
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def _ics_unescape(text: str) -> str:
    """Reverse :func:`_ics_escape`."""
    return re.sub(r"\\(.)", lambda m: "\n" if m[1] in "nN" else m[1], str(text or ""))


def _ics_local_iso(raw: Any) -> str:
    """Convert an iCalendar date (``20261207T020000Z``) to local ISO time; keep other values.

    Dates without ``Z`` are already local. Date-only values stay date-only.
    """
    s = str(raw or "").strip()
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2})?(Z?))?", s)
    if m is None:
        return s
    day = f"{m[1]}-{m[2]}-{m[3]}"
    if m[4] is None:
        return day
    iso = f"{day}T{m[4]}:{m[5]}:{m[6] or '00'}"
    if not m[7]:
        return iso
    try:
        utc = _dt.datetime.fromisoformat(iso).replace(tzinfo=_dt.timezone.utc)
        return utc.astimezone().replace(tzinfo=None).isoformat(timespec="seconds")
    except (ValueError, OverflowError, OSError):
        return iso


def _ics_floating(raw: Any) -> str:
    """Convert a stored local time to iCalendar form without a zone (``20261207T090000``)."""
    digits = re.sub(r"[^0-9]", "", _ics_local_iso(raw))
    if len(digits) < 8:
        return ""
    return digits[:8] if len(digits) < 12 else f"{digits[:8]}T{digits[8:14].ljust(6, '0')}"


def _ics_event_times(ev: Any, default: str) -> list[str]:
    """Return the ``DTSTART``, ``DTEND`` and ``RRULE`` lines of a stored event.

    Repeating events use local time, because their weekdays may differ in UTC.
    """
    rule = str(ev["rrule"] or "").strip()
    if not rule or not _ics_floating(ev["dtstart"]):
        start = _ics_utc(ev["dtstart"], default)
        return [f"DTSTART:{start}", f"DTEND:{_ics_utc(ev['dtend'] or ev['dtstart'], start)}"]
    rule = re.sub(r"(?<=UNTIL=)\d{8}T\d{6}Z", lambda m: _ics_floating(m[0]), rule)
    return [
        f"DTSTART:{_ics_floating(ev['dtstart'])}",
        f"DTEND:{_ics_floating(ev['dtend'] or ev['dtstart'])}",
        f"RRULE:{rule}",
        *_ics_skipped(ev),
    ]


def _ics_skipped(ev: Any) -> list[str]:
    """Return the ``EXDATE`` line of a stored repeating event, if it skips any dates."""
    time = _ics_floating(ev["dtstart"])[8:]
    days = [f"{day.replace('-', '')}{time}" for day in str(ev["exdates"] or "").split(",") if day]
    if not days or not str(ev["rrule"] or "").strip():
        return []
    return [f"EXDATE{'' if time else ';VALUE=DATE'}:{','.join(days)}"]


def _ics_status(ev: Any) -> list[str]:
    """Return a ``STATUS`` line for a cancelled event, which others must not show as active."""
    return ["STATUS:CANCELLED"] if str(ev["status"] or "").upper() == "CANCELLED" else []


def _ics_utc(raw: Any, default: str) -> str:
    """Convert a stored local time to iCalendar UTC; a bare date means 09:00 local."""
    text = _ics_local_iso(raw)
    try:
        when = _dt.datetime.fromisoformat(f"{text}T09:00:00" if len(text) == 10 else text)
        return when.astimezone(_dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    except (ValueError, OverflowError, OSError):
        return default


def _ics_stamp() -> str:
    return _dt.datetime.now(_dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ")


class OutlokStore:
    """Persistent SQLite + FTS5 repository for emails, calendar events, contacts, tasks & rules."""

    def __init__(self, db_path: Path) -> None:
        db_path.parent.mkdir(parents=True, exist_ok=True)
        self.db_path = db_path
        self.conn = sqlite3.connect(str(db_path))
        self.conn.row_factory = sqlite3.Row
        self._init_schema()

    def _init_schema(self) -> None:
        c = self.conn
        c.executescript(
            """
            CREATE TABLE IF NOT EXISTS messages (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                uid TEXT UNIQUE,
                folder TEXT NOT NULL DEFAULT 'Inbox',
                subject TEXT NOT NULL DEFAULT '',
                sender TEXT NOT NULL DEFAULT '',
                recipients TEXT NOT NULL DEFAULT '',
                sent_at TEXT NOT NULL DEFAULT '',
                body TEXT NOT NULL DEFAULT '',
                is_html INTEGER NOT NULL DEFAULT 0,
                is_read INTEGER NOT NULL DEFAULT 0,
                flagged INTEGER NOT NULL DEFAULT 0,
                attachments_json TEXT NOT NULL DEFAULT '[]'
            );
            CREATE VIRTUAL TABLE IF NOT EXISTS messages_fts USING fts5(
                subject, sender, recipients, body, content='messages', content_rowid='id'
            );
            CREATE TRIGGER IF NOT EXISTS messages_ai AFTER INSERT ON messages BEGIN
                INSERT INTO messages_fts(rowid, subject, sender, recipients, body)
                VALUES (new.id, new.subject, new.sender, new.recipients, new.body);
            END;
            CREATE TRIGGER IF NOT EXISTS messages_ad AFTER DELETE ON messages BEGIN
                INSERT INTO messages_fts(messages_fts, rowid, subject, sender, recipients, body)
                VALUES ('delete', old.id, old.subject, old.sender, old.recipients, old.body);
            END;
            CREATE TRIGGER IF NOT EXISTS messages_au AFTER UPDATE ON messages BEGIN
                INSERT INTO messages_fts(messages_fts, rowid, subject, sender, recipients, body)
                VALUES ('delete', old.id, old.subject, old.sender, old.recipients, old.body);
                INSERT INTO messages_fts(rowid, subject, sender, recipients, body)
                VALUES (new.id, new.subject, new.sender, new.recipients, new.body);
            END;
            CREATE TABLE IF NOT EXISTS events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                uid TEXT UNIQUE,
                summary TEXT NOT NULL,
                dtstart TEXT NOT NULL,
                dtend TEXT NOT NULL DEFAULT '',
                location TEXT NOT NULL DEFAULT '',
                description TEXT NOT NULL DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS contacts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                full_name TEXT NOT NULL,
                email TEXT NOT NULL DEFAULT '',
                phone TEXT NOT NULL DEFAULT '',
                org TEXT NOT NULL DEFAULT '',
                title TEXT NOT NULL DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS tasks (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                due_date TEXT NOT NULL DEFAULT '',
                priority TEXT NOT NULL DEFAULT 'Normal',
                completed INTEGER NOT NULL DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS rules (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                field TEXT NOT NULL,
                contains_text TEXT NOT NULL,
                target_folder TEXT NOT NULL DEFAULT 'Quan trọng',
                mark_flagged INTEGER NOT NULL DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS accounts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email TEXT NOT NULL,
                imap_host TEXT NOT NULL DEFAULT '',
                imap_port INTEGER NOT NULL DEFAULT 993,
                smtp_host TEXT NOT NULL DEFAULT '',
                smtp_port INTEGER NOT NULL DEFAULT 465,
                use_ssl INTEGER NOT NULL DEFAULT 1,
                password_enc TEXT NOT NULL DEFAULT '',
                signature_html TEXT NOT NULL DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS custom_folders (
                name TEXT PRIMARY KEY
            );
            CREATE TABLE IF NOT EXISTS signatures (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT UNIQUE NOT NULL,
                body_text TEXT NOT NULL DEFAULT '',
                is_default INTEGER NOT NULL DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS app_settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS quick_steps (
                name TEXT PRIMARY KEY,
                actions_json TEXT NOT NULL DEFAULT '{}'
            );
            CREATE TABLE IF NOT EXISTS mail_templates (
                name TEXT PRIMARY KEY,
                subject TEXT NOT NULL DEFAULT '',
                body TEXT NOT NULL DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS search_folders (
                name TEXT PRIMARY KEY,
                criteria_json TEXT NOT NULL DEFAULT '{}'
            );
            CREATE TABLE IF NOT EXISTS junk_rules (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kind TEXT NOT NULL,
                pattern TEXT NOT NULL,
                UNIQUE(kind, pattern)
            );
            CREATE TABLE IF NOT EXISTS oof_sent_log (
                sender_email TEXT PRIMARY KEY,
                sent_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS followup_reminders (
                msg_id INTEGER PRIMARY KEY,
                remind_at TEXT NOT NULL,
                note TEXT NOT NULL DEFAULT '',
                dismissed INTEGER NOT NULL DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS meeting_rsvps (
                meeting_id INTEGER NOT NULL,
                attendee_email TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'pending',
                comment TEXT NOT NULL DEFAULT '',
                responded_at TEXT NOT NULL DEFAULT '',
                PRIMARY KEY (meeting_id, attendee_email)
            );
            CREATE TABLE IF NOT EXISTS voting_options (
                msg_id INTEGER PRIMARY KEY,
                options_json TEXT NOT NULL DEFAULT '[]'
            );
            CREATE TABLE IF NOT EXISTS voting_responses (
                msg_id INTEGER NOT NULL,
                voter_email TEXT NOT NULL,
                choice TEXT NOT NULL,
                voted_at TEXT NOT NULL DEFAULT '',
                PRIMARY KEY (msg_id, voter_email)
            );
            CREATE TABLE IF NOT EXISTS view_formatting_rules (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT UNIQUE NOT NULL,
                field TEXT NOT NULL DEFAULT 'subject',
                contains_value TEXT NOT NULL DEFAULT '',
                font_color TEXT NOT NULL DEFAULT '#B91C1C',
                bold INTEGER NOT NULL DEFAULT 1,
                italic INTEGER NOT NULL DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS retention_policies (
                folder TEXT PRIMARY KEY,
                max_age_days INTEGER NOT NULL DEFAULT 90,
                action TEXT NOT NULL DEFAULT 'archive',
                target_folder TEXT NOT NULL DEFAULT 'Archive',
                enabled INTEGER NOT NULL DEFAULT 1
            );
            CREATE TABLE IF NOT EXISTS sender_focus_overrides (
                sender_pattern TEXT PRIMARY KEY,
                bucket TEXT NOT NULL DEFAULT 'focused'
            );
            CREATE TABLE IF NOT EXISTS mailbox_delegates (
                delegate_email TEXT PRIMARY KEY,
                inbox_perm TEXT NOT NULL DEFAULT 'none',
                calendar_perm TEXT NOT NULL DEFAULT 'none',
                tasks_perm TEXT NOT NULL DEFAULT 'none',
                contacts_perm TEXT NOT NULL DEFAULT 'none',
                can_see_private INTEGER NOT NULL DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS ignored_threads (
                thread_key TEXT PRIMARY KEY,
                ignored_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS email_templates (
                name TEXT PRIMARY KEY,
                subject TEXT NOT NULL DEFAULT '',
                body TEXT NOT NULL DEFAULT '',
                default_to TEXT NOT NULL DEFAULT '',
                category TEXT NOT NULL DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS quick_parts (
                name TEXT PRIMARY KEY,
                content TEXT NOT NULL DEFAULT '',
                category TEXT NOT NULL DEFAULT 'General'
            );
            """
        )
        c.commit()
        existing_cols = {str(r["name"]) for r in c.execute("PRAGMA table_info(messages)").fetchall()}
        for col_name, col_def in (
            ("cc", "TEXT NOT NULL DEFAULT ''"),
            ("bcc", "TEXT NOT NULL DEFAULT ''"),
            ("importance", "TEXT NOT NULL DEFAULT 'Normal'"),
            ("category", "TEXT NOT NULL DEFAULT ''"),
            ("snooze_until", "TEXT NOT NULL DEFAULT ''"),
            ("scheduled_at", "TEXT NOT NULL DEFAULT ''"),
            ("read_receipt_requested", "INTEGER NOT NULL DEFAULT 0"),
            ("read_receipt_at", "TEXT NOT NULL DEFAULT ''"),
            ("message_id", "TEXT NOT NULL DEFAULT ''"),
            # 0 for mails of older versions, which stored them without attachments, CC and format
            ("fully_read", "INTEGER NOT NULL DEFAULT 0"),
        ):
            if col_name not in existing_cols:
                c.execute(f"ALTER TABLE messages ADD COLUMN {col_name} {col_def}")
        # Older versions kept the date as the mail had it (Fri, 25 Dec 2026 08:00:00 +0700), which cannot be sorted
        for r in c.execute("SELECT id, sent_at FROM messages WHERE sent_at GLOB '*[A-Z][a-z][a-z] *:*'").fetchall():
            c.execute("UPDATE messages SET sent_at=? WHERE id=?", (local_time(r["sent_at"]), r["id"]))
        acc_cols = {str(r["name"]) for r in c.execute("PRAGMA table_info(accounts)").fetchall()}
        for col_name, col_def in (
            ("allow_own_cert", "INTEGER NOT NULL DEFAULT 0"),
            ("cert_pins", "TEXT NOT NULL DEFAULT '{}'"),
        ):
            if col_name not in acc_cols:
                c.execute(f"ALTER TABLE accounts ADD COLUMN {col_name} {col_def}")
        ev_cols = {str(r["name"]) for r in c.execute("PRAGMA table_info(events)").fetchall()}
        for col_name, col_def in (
            ("rrule", "TEXT NOT NULL DEFAULT ''"),
            ("exdates", "TEXT NOT NULL DEFAULT ''"),
            ("reminder_min", "INTEGER NOT NULL DEFAULT 0"),
            ("status", "TEXT NOT NULL DEFAULT 'CONFIRMED'"),
            ("organizer", "TEXT NOT NULL DEFAULT ''"),
            ("attendees", "TEXT NOT NULL DEFAULT '[]'"),
            ("categories", "TEXT NOT NULL DEFAULT ''"),
            ("priority", "INTEGER NOT NULL DEFAULT 0"),
        ):
            if col_name not in ev_cols:
                c.execute(f"ALTER TABLE events ADD COLUMN {col_name} {col_def}")
        # Older versions stored iCalendar dates (20261207T090000), which date searches missed
        for r in c.execute("SELECT id, dtstart, dtend FROM events WHERE dtstart GLOB '[0-9][0-9][0-9][0-9][0-9]*'").fetchall():
            c.execute(
                "UPDATE events SET dtstart=?, dtend=? WHERE id=?",
                (_ics_local_iso(r["dtstart"]), _ics_local_iso(r["dtend"]), r["id"]),
            )
        ct_cols = {str(r["name"]) for r in c.execute("PRAGMA table_info(contacts)").fetchall()}
        for col_name, col_def in (
            ("address", "TEXT NOT NULL DEFAULT ''"),
            ("notes", "TEXT NOT NULL DEFAULT ''"),
            ("birthday", "TEXT NOT NULL DEFAULT ''"),
            ("url", "TEXT NOT NULL DEFAULT ''"),
            ("nickname", "TEXT NOT NULL DEFAULT ''"),
            ("categories", "TEXT NOT NULL DEFAULT ''"),
        ):
            if col_name not in ct_cols:
                c.execute(f"ALTER TABLE contacts ADD COLUMN {col_name} {col_def}")
        c.commit()
        if c.execute("SELECT COUNT(*) FROM messages").fetchone()[0] == 0:
            self.add_message(
                folder="Inbox",
                subject="Chào mừng đến với HMS-EMAIL",
                sender="HMS-ESUITE <support@hms.local>",
                recipients="user@hms.local",
                body="Chào bạn!\n\nĐây là hộp thư HMS-EMAIL tích hợp Email (IMAP/SMTP/.eml/.msg), Lịch (.ics), Danh bạ (.vcf) và Công việc.\nChúc bạn làm việc hiệu quả!",
                is_read=0,
            )

    def add_message(
        self,
        *,
        folder: str = "Inbox",
        subject: str,
        sender: str,
        recipients: str,
        body: str,
        cc: str = "",
        bcc: str = "",
        importance: str = "Normal",
        sent_at: str | None = None,
        is_html: bool = False,
        is_read: int = 1,
        flagged: int = 0,
        attachments: list[str] | None = None,
        uid: str | None = None,
        message_id: str = "",
        fully_read: bool = False,
    ) -> int:
        """Store a mail and return its id, or 0 if one with this ``uid`` is already there."""
        # Apply automated rules for Inbox arrivals
        if folder == "Inbox":
            for rule in self.list_rules():
                needle = str(rule["contains_text"]).lower()
                hay = (sender if rule["field"] == "sender" else subject).lower()
                if needle and needle in hay:
                    folder = str(rule["target_folder"])
                    if rule["mark_flagged"]:
                        flagged = 1
                    break
        cur = self.conn.execute(
            "INSERT OR IGNORE INTO messages(uid, folder, subject, sender, recipients, cc, bcc, importance, sent_at, body, is_html, is_read, flagged, attachments_json, message_id, fully_read) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (
                uid or uuid.uuid4().hex,
                folder,
                subject,
                sender,
                recipients,
                cc,
                bcc,
                importance or "Normal",
                sent_at or _dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
                body,
                1 if is_html else 0,
                is_read,
                flagged,
                json.dumps(attachments or [], ensure_ascii=False),
                message_id,
                1 if fully_read else 0,
            ),
        )
        self.conn.commit()
        return int(cur.lastrowid or 0) if cur.rowcount > 0 else 0

    def store_read_mail(self, mail: ReadMail, folder: str, uid: str | None = None) -> int:
        """Store a mail from outside together with its attachments."""
        mid = self.add_message(
            folder=folder,
            subject=mail.subject or "(Không tiêu đề)",
            sender=mail.sender,
            recipients=mail.recipients,
            cc=mail.cc,
            importance=mail.importance,
            sent_at=mail.sent_at,
            body=mail.body,
            is_html=mail.is_html,
            is_read=0,
            uid=uid,
            message_id=mail.message_id,
            fully_read=True,
        )
        if mid and mail.attachments:
            try:
                self.set_attachments(mid, mail.attachments)
            except OSError:
                self.purge_message(mid)
                raise
        return mid

    def list_messages(self, folder: str = "Inbox", query: str = "") -> list[dict[str, Any]]:
        q = query.strip()
        if q:
            import shlex

            try:
                tokens = shlex.split(q)
            except ValueError:
                tokens = q.split()
            conds: list[str] = []
            params: list[Any] = []
            free_terms: list[str] = []
            for tok in tokens:
                low = tok.lower()
                if ":" in tok:
                    k, v = tok.split(":", 1)
                    kl = k.strip().lower()
                    vl = v.strip()
                    if kl == "from" and vl:
                        conds.append("LOWER(m.sender) LIKE ?")
                        params.append(f"%{vl.lower()}%")
                        continue
                    if kl == "to" and vl:
                        conds.append("LOWER(m.recipients) LIKE ?")
                        params.append(f"%{vl.lower()}%")
                        continue
                    if kl == "subject" and vl:
                        conds.append("LOWER(m.subject) LIKE ?")
                        params.append(f"%{vl.lower()}%")
                        continue
                    if kl == "category" and vl:
                        conds.append("LOWER(m.category) LIKE ?")
                        params.append(f"%{vl.lower()}%")
                        continue
                    if kl == "has" and vl.lower() in ("attachment", "attachments", "file"):
                        conds.append("m.attachments_json != '[]' AND m.attachments_json != ''")
                        continue
                    if kl == "is" and vl.lower() == "unread":
                        conds.append("m.is_read = 0")
                        continue
                    if kl == "is" and vl.lower() == "flagged":
                        conds.append("m.flagged = 1")
                        continue
                    if kl == "importance" and vl:
                        conds.append("LOWER(m.importance) = ?")
                        params.append(vl.lower())
                        continue
                free_terms.append(tok)
            if conds:
                if free_terms:
                    ft = " ".join(free_terms).replace('"', "")
                    sql = f"SELECT m.* FROM messages m JOIN messages_fts f ON m.id = f.rowid WHERE messages_fts MATCH ? AND {' AND '.join(conds)} ORDER BY m.id DESC"
                    rows = self.conn.execute(sql, [f'"{ft}"*', *params]).fetchall()
                else:
                    sql = f"SELECT m.* FROM messages m WHERE {' AND '.join(conds)} ORDER BY m.id DESC"
                    rows = self.conn.execute(sql, params).fetchall()
            else:
                rows = self.conn.execute(
                    "SELECT m.* FROM messages m JOIN messages_fts f ON m.id = f.rowid WHERE messages_fts MATCH ? ORDER BY m.id DESC",
                    (f'"{q.replace(chr(34), "")}"*',),
                ).fetchall()
        elif folder == "Quan trọng":
            rows = self.conn.execute("SELECT * FROM messages WHERE folder=? OR flagged=1 ORDER BY id DESC", (folder,)).fetchall()
        else:
            rows = self.conn.execute("SELECT * FROM messages WHERE folder=? ORDER BY id DESC", (folder,)).fetchall()
        return [dict(r) for r in rows]

    def list_signatures(self) -> list[dict[str, Any]]:
        return [dict(r) for r in self.conn.execute("SELECT * FROM signatures ORDER BY is_default DESC, name ASC").fetchall()]

    def save_signature(self, name: str, body_text: str, *, is_default: bool = False) -> int:
        clean = name.strip()
        if not clean:
            raise ValueError("Tên chữ ký không được rỗng")
        if is_default:
            self.conn.execute("UPDATE signatures SET is_default=0")
        self.conn.execute(
            "INSERT INTO signatures(name, body_text, is_default) VALUES (?,?,?) "
            "ON CONFLICT(name) DO UPDATE SET body_text=excluded.body_text, is_default=excluded.is_default",
            (clean, body_text.strip(), 1 if is_default else 0),
        )
        self.conn.commit()
        row = self.conn.execute("SELECT id FROM signatures WHERE name=?", (clean,)).fetchone()
        return int(row[0]) if row else 0

    def delete_signature(self, sig_id: int) -> None:
        self.conn.execute("DELETE FROM signatures WHERE id=?", (int(sig_id),))
        self.conn.commit()

    def get_default_signature(self) -> str:
        row = self.conn.execute("SELECT body_text FROM signatures WHERE is_default=1 ORDER BY id DESC LIMIT 1").fetchone()
        if row and str(row[0] or "").strip():
            return str(row[0]).strip()
        acc = self.get_account() or {}
        return str(acc.get("signature_html") or "").strip()

    @staticmethod
    def normalize_subject(subject: str) -> str:
        """Strip repeating Re:/Fwd:/FW:/Trl:/[EXT] prefixes via Rust core for Outlook 16 threading."""
        return str(hms_office_core.outlok_normalize_thread_subject(subject or "")).casefold()

    def list_thread_messages(self, subject: str) -> list[dict[str, Any]]:
        """Return all non-Trash messages belonging to the same conversation thread, oldest first."""
        key = self.normalize_subject(subject)
        if not key:
            return []
        rows = self.conn.execute(
            "SELECT * FROM messages WHERE folder != 'Trash' ORDER BY id ASC"
        ).fetchall()
        return [dict(r) for r in rows if self.normalize_subject(str(r["subject"] or "")) == key]

    def set_message_read(self, msg_id: int, read: bool = True) -> None:
        self.conn.execute("UPDATE messages SET is_read=? WHERE id=?", (1 if read else 0, msg_id))
        self.conn.commit()

    def set_message_category(self, msg_id: int, category: str) -> None:
        self.conn.execute("UPDATE messages SET category=? WHERE id=?", (category.strip(), msg_id))
        self.conn.commit()

    def clear_completed_tasks(self) -> int:
        cur = self.conn.execute("DELETE FROM tasks WHERE completed = 1")
        self.conn.commit()
        return int(cur.rowcount or 0)

    def set_message_flagged(self, msg_id: int, flagged: bool = True) -> None:
        self.conn.execute("UPDATE messages SET flagged=? WHERE id=?", (1 if flagged else 0, msg_id))
        self.conn.commit()

    def move_message(self, msg_id: int, folder: str) -> None:
        self.conn.execute("UPDATE messages SET folder=? WHERE id=?", (folder, msg_id))
        self.conn.commit()

    def update_message(
        self,
        msg_id: int,
        *,
        folder: str,
        subject: str,
        sender: str,
        recipients: str,
        body: str,
        cc: str = "",
        bcc: str = "",
        importance: str = "Normal",
        is_html: bool = False,
        attachments: list[str] | None = None,
    ) -> None:
        self.conn.execute(
            "UPDATE messages SET folder=?, subject=?, sender=?, recipients=?, cc=?, bcc=?, importance=?, sent_at=?, body=?, is_html=?, attachments_json=? WHERE id=?",
            (
                folder,
                subject,
                sender,
                recipients,
                cc,
                bcc,
                importance or "Normal",
                _dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
                body,
                1 if is_html else 0,
                json.dumps(attachments or [], ensure_ascii=False),
                msg_id,
            ),
        )
        self.conn.commit()

    def bulk_update_messages(
        self,
        msg_ids: list[int],
        *,
        is_read: int | None = None,
        flagged: int | None = None,
        folder: str | None = None,
    ) -> int:
        """Apply Outlook 16 bulk actions to multiple selected messages in one transaction."""
        ids = [int(mid) for mid in msg_ids if int(mid) > 0]
        if not ids:
            return 0
        sets: list[str] = []
        params: list[Any] = []
        if is_read is not None:
            sets.append("is_read=?")
            params.append(1 if is_read else 0)
        if flagged is not None:
            sets.append("flagged=?")
            params.append(1 if flagged else 0)
        if folder is not None and folder.strip():
            sets.append("folder=?")
            params.append(folder.strip())
        if not sets:
            return 0
        ph = ",".join("?" for _ in ids)
        cur = self.conn.execute(f"UPDATE messages SET {', '.join(sets)} WHERE id IN ({ph})", [*params, *ids])
        self.conn.commit()
        return int(cur.rowcount or 0)

    def purge_message(self, msg_id: int) -> None:
        self.conn.execute("DELETE FROM messages WHERE id=?", (msg_id,))
        self.conn.commit()
        shutil.rmtree(self.attachments_dir / str(int(msg_id)), ignore_errors=True)

    @property
    def attachments_dir(self) -> Path:
        return self.db_path.parent / "attachments"

    def store_attachment_bytes(self, msg_id: int, filename: str, raw: bytes) -> Path:
        dst = self.attachments_dir / str(int(msg_id)) / file_name(filename)
        dst.parent.mkdir(parents=True, exist_ok=True)
        with atomic_path(dst) as tmp:
            tmp.write_bytes(raw)
        return dst

    def store_attachment_files(self, msg_id: int, paths: list[Path]) -> list[str]:
        saved: list[str] = []
        for p in paths:
            if p.is_file():
                self.store_attachment_bytes(msg_id, p.name, p.read_bytes())
                saved.append(p.name)
        return saved

    def set_attachments(self, msg_id: int, items: list[tuple[str, bytes]], missing: list[str] | None = None) -> list[str]:
        """Make ``items`` the attachments of a message, each under a name of its own that Windows permits.

        ``missing`` are names still to be shown although their files are gone.
        """
        names = unique_file_names([name for name, _ in items])
        for name, (_, raw) in zip(names, items):
            self.store_attachment_bytes(msg_id, name, raw)
        self.conn.execute(
            "UPDATE messages SET attachments_json=? WHERE id=?",
            (json.dumps([*names, *(missing or [])], ensure_ascii=False), int(msg_id)),
        )
        self.conn.commit()
        kept = {n.casefold() for n in names}
        folder = self.attachments_dir / str(int(msg_id))
        for old in folder.iterdir() if folder.is_dir() else ():
            if old.is_file() and old.name.casefold() not in kept:
                old.unlink(missing_ok=True)
        return names

    def get_attachment_path(self, msg_id: int, filename: str) -> Path | None:
        folder = self.attachments_dir / str(int(msg_id))
        # Older versions kept the name as it came, e.g. longer than now
        for name in (file_name(filename), Path(filename).name):
            if name and (folder / name).is_file():
                return folder / name
        return None

    def has_stored_attachments(self, msg_id: int) -> bool:
        row = self.conn.execute("SELECT attachments_json FROM messages WHERE id = ?", (int(msg_id),)).fetchone()
        try:
            names = json.loads(str(row["attachments_json"] or "[]")) if row is not None else []
        except ValueError:
            return False
        return any(self.get_attachment_path(msg_id, str(name)) is not None for name in names)

    def save_attachment_to(self, msg_id: int, filename: str, dest: Path) -> bool:
        src = self.get_attachment_path(msg_id, filename)
        if src is None:
            return False
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_bytes(src.read_bytes())
        return True

    def save_all_attachments(self, msg_id: int, dest_dir: Path) -> list[Path]:
        """Outlook 16 Save All Attachments helper writing every attachment of msg_id into dest_dir."""
        row = self.conn.execute("SELECT attachments_json FROM messages WHERE id = ?", (int(msg_id),)).fetchone()
        if row is None:
            return []
        try:
            names = json.loads(str(row["attachments_json"] or "[]"))
        except ValueError:
            names = []
        dest_dir.mkdir(parents=True, exist_ok=True)
        saved: list[Path] = []
        for fn in names:
            out_p = dest_dir / file_name(str(fn))
            stem, n = out_p.stem, 2
            while out_p.exists():  # a file of another mail, or one the user keeps there
                out_p, n = out_p.with_name(f"{stem} ({n}){out_p.suffix}"), n + 1
            if self.save_attachment_to(int(msg_id), str(fn), out_p):
                saved.append(out_p)
        return saved

    def snooze_message(self, msg_id: int, until_iso: str) -> bool:
        cur = self.conn.execute(
            "UPDATE messages SET snooze_until = ? WHERE id = ?",
            (until_iso.strip(), int(msg_id)),
        )
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def list_snoozed_messages(self) -> list[dict[str, Any]]:
        rows = self.conn.execute(
            "SELECT * FROM messages WHERE TRIM(COALESCE(snooze_until, '')) != '' ORDER BY snooze_until ASC"
        ).fetchall()
        return [dict(r) for r in rows]

    # ── Round 18 Outlook 16: Scheduled Send (Outbox Delay) & Quick Steps ──

    def schedule_send_message(
        self,
        *,
        subject: str,
        sender: str,
        recipients: str,
        body: str,
        send_at_iso: str,
        cc: str = "",
        importance: str = "Normal",
    ) -> int:
        """Queue an outgoing message in Outbox with a scheduled delivery timestamp."""
        mid = self.add_message(
            folder="Outbox",
            subject=subject,
            sender=sender,
            recipients=recipients,
            cc=cc,
            importance=importance,
            body=body,
            is_read=1,
        )
        self.conn.execute(
            "UPDATE messages SET scheduled_at = ? WHERE id = ?",
            (send_at_iso.strip(), mid),
        )
        self.conn.commit()
        return mid

    def list_scheduled_messages(self) -> list[dict[str, Any]]:
        rows = self.conn.execute(
            "SELECT * FROM messages WHERE folder = 'Outbox' AND TRIM(COALESCE(scheduled_at, '')) != '' ORDER BY scheduled_at ASC"
        ).fetchall()
        return [dict(r) for r in rows]

    def process_due_scheduled(self, now_iso: str | None = None) -> list[int]:
        """Deliver all scheduled Outbox messages with scheduled_at <= now_iso into Sent folder."""
        cutoff = (now_iso or _dt.datetime.now().strftime("%Y-%m-%d %H:%M")).strip()
        rows = self.conn.execute(
            "SELECT id FROM messages WHERE folder = 'Outbox' AND TRIM(COALESCE(scheduled_at, '')) != '' AND scheduled_at <= ?",
            (cutoff,),
        ).fetchall()
        due_ids = [int(r["id"]) for r in rows]
        for mid in due_ids:
            self.conn.execute(
                "UPDATE messages SET folder = 'Sent', sent_at = ?, scheduled_at = '' WHERE id = ?",
                (cutoff, mid),
            )
        if due_ids:
            self.conn.commit()
        return due_ids

    def save_quick_step(self, name: str, actions: dict[str, Any]) -> str:
        """Persist a named Outlook 16 Quick Step multi-action macro (mark_read, flag, category, move_folder)."""
        clean = name.strip()
        if not clean:
            raise ValueError("Tên Quick Step không được rỗng")
        self.conn.execute(
            "INSERT OR REPLACE INTO quick_steps(name, actions_json) VALUES (?, ?)",
            (clean, json.dumps(actions or {}, ensure_ascii=False)),
        )
        self.conn.commit()
        return clean

    def list_quick_steps(self) -> list[dict[str, Any]]:
        rows = self.conn.execute("SELECT name, actions_json FROM quick_steps ORDER BY name ASC").fetchall()
        out: list[dict[str, Any]] = []
        for r in rows:
            try:
                acts = json.loads(str(r["actions_json"] or "{}"))
            except ValueError:
                acts = {}
            out.append({"name": str(r["name"]), "actions": acts})
        return out

    def run_quick_step(self, name: str, msg_id: int) -> dict[str, Any]:
        """Execute a saved Outlook 16 Quick Step macro against ``msg_id`` atomically."""
        row = self.conn.execute("SELECT actions_json FROM quick_steps WHERE name = ?", (name.strip(),)).fetchone()
        if row is None:
            raise ValueError(f"Quick Step không tồn tại: {name!r}")
        acts = json.loads(str(row["actions_json"] or "{}"))
        applied: dict[str, Any] = {}
        if "mark_read" in acts:
            self.set_message_read(msg_id, bool(acts["mark_read"]))
            applied["mark_read"] = bool(acts["mark_read"])
        if "flag" in acts:
            self.set_message_flagged(msg_id, bool(acts["flag"]))
            applied["flag"] = bool(acts["flag"])
        if acts.get("category"):
            self.set_message_category(msg_id, str(acts["category"]))
            applied["category"] = str(acts["category"])
        if acts.get("move_folder"):
            self.move_message(msg_id, str(acts["move_folder"]))
            applied["move_folder"] = str(acts["move_folder"])
        return applied

    def set_ooo_settings(self, *, enabled: bool, subject: str, body: str, until: str = "") -> dict[str, Any]:
        """Automatic replies while away, up to and including the day ``until``. Only mail from now on is answered."""
        payload = {"enabled": bool(enabled), "subject": subject.strip(), "body": body, "until": until}
        if enabled:
            before = self.get_ooo_settings()
            payload["since"] = before["since"] if before["enabled"] and before["since"] else _dt.datetime.now(_dt.UTC).isoformat(timespec="seconds")
            payload["answered"] = before["answered"] if before["enabled"] else []
        self.conn.execute(
            "INSERT OR REPLACE INTO app_settings(key, value) VALUES ('out_of_office', ?)",
            (json.dumps(payload, ensure_ascii=False),),
        )
        self.conn.commit()
        return payload

    def get_ooo_settings(self) -> dict[str, Any]:
        row = self.conn.execute("SELECT value FROM app_settings WHERE key = 'out_of_office'").fetchone()
        try:
            data = json.loads(str(row["value"] or "{}")) if row is not None else {}
        except ValueError:
            data = {}
        return {
            "enabled": bool(data.get("enabled", False)),
            "subject": str(data.get("subject") or ""),
            "body": str(data.get("body") or ""),
            "until": str(data.get("until") or ""),
            "since": str(data.get("since") or ""),
            "answered": list(data.get("answered") or []),
        }

    def _wants_automatic_reply(self, raw: bytes, own_address: str) -> bool:
        """Whether a person wrote this mail to us (RFC 3834): never answer lists, robots or other automatic replies."""
        head = message_from_bytes(raw.partition(b"\r\n\r\n")[0] + b"\r\n\r\n", policy=compat32)
        if any(head.get(name) for name in ("List-Id", "List-Unsubscribe", "List-Post", "X-Auto-Response-Suppress", "X-Autoreply")):
            return False
        if str(head.get("Auto-Submitted") or "no").strip().casefold() != "no" or str(head.get("Precedence") or "").strip().casefold() in ("bulk", "list", "junk"):
            return False
        if str(head.get("Return-Path") or "").strip() == "<>":
            return False
        own = parseaddr(own_address)[1].casefold()
        sender = parseaddr(str(head.get("Reply-To") or head.get("From") or ""))[1].casefold()
        name = sender.partition("@")[0]
        if not sender or sender == own or re.search(r"no.?reply|donotreply|mailer-daemon|postmaster|bounce|notification|newsletter", name):
            return False
        return own in {a.casefold() for _n, a in getaddresses([str(v) for h in ("To", "Cc") for v in head.get_all(h, [])])}

    def _answer_while_away(self, raw: bytes, own_address: str) -> int:
        """Send the reply for one new mail; 1 if it went out. Each person gets one, however much they write."""
        away = self.get_ooo_settings()
        if not away["enabled"] or not away["body"].strip() or (away["until"] and _dt.date.today().isoformat() > away["until"]):
            return 0
        if not self._wants_automatic_reply(raw, own_address) or self.is_sender_blocked(read_mail(raw).sender):
            return 0
        head = message_from_bytes(raw.partition(b"\r\n\r\n")[0] + b"\r\n\r\n", policy=compat32)
        try:
            when = parsedate_to_datetime(str(head.get("Date") or ""))
            if when.astimezone(_dt.UTC) < _dt.datetime.fromisoformat(away["since"]):
                return 0  # it was waiting on the server from before
        except (ValueError, TypeError, OverflowError, OSError):
            return 0
        to = parseaddr(str(head.get("Reply-To") or head.get("From") or ""))[1]
        if to.casefold() in away["answered"]:
            return 0
        subject = read_mail(raw).subject
        title = away["subject"] or tr("Tôi đang vắng mặt", "I am away", "부재중입니다")
        self.send_smtp(to, f"{title}: {subject}" if subject else title, away["body"], in_reply_to=str(head.get("Message-ID") or ""), automatic=True)
        # Written down only now: a reply that did not go out may be tried for the next mail of that person
        self._set_setting("out_of_office", {**away, "answered": [*away["answered"], to.casefold()]})
        return 1

    def mark_folder_all_read(self, folder: str) -> int:
        if folder == "Quan trọng":
            cur = self.conn.execute("UPDATE messages SET is_read=1 WHERE (folder=? OR flagged=1) AND is_read=0", (folder,))
        else:
            cur = self.conn.execute("UPDATE messages SET is_read=1 WHERE folder=? AND is_read=0", (folder,))
        self.conn.commit()
        return int(cur.rowcount or 0)

    def empty_trash(self) -> int:
        ids = [int(r["id"]) for r in self.conn.execute("SELECT id FROM messages WHERE folder='Trash'").fetchall()]
        for mid in ids:
            self.purge_message(mid)
        return len(ids)

    def unread_counts_by_folder(self) -> dict[str, int]:
        rows = self.conn.execute(
            "SELECT folder, COUNT(*) AS cnt FROM messages WHERE is_read = 0 GROUP BY folder"
        ).fetchall()
        counts = {str(r["folder"]): int(r["cnt"]) for r in rows}
        imp_row = self.conn.execute(
            "SELECT COUNT(*) AS cnt FROM messages WHERE is_read = 0 AND (folder = 'Quan trọng' OR flagged = 1)"
        ).fetchone()
        if imp_row and int(imp_row["cnt"]) > 0:
            counts["Quan trọng"] = int(imp_row["cnt"])
        return counts

    def folder_total_counts(self) -> dict[str, int]:
        rows = self.conn.execute("SELECT folder, COUNT(*) AS cnt FROM messages GROUP BY folder").fetchall()
        return {str(r["folder"]): int(r["cnt"]) for r in rows}

    def delete_message(self, msg_id: int) -> None:
        row = self.conn.execute("SELECT folder FROM messages WHERE id=?", (msg_id,)).fetchone()
        if row and row["folder"] != "Trash":
            self.move_message(msg_id, "Trash")
        else:
            self.purge_message(msg_id)

    def import_eml_file(self, path: Path, folder: str = "Inbox") -> int:
        raw = path.read_bytes()
        if not raw.strip():
            raise ValueError(tr("Tệp rỗng", "The file is empty", "빈 파일입니다"))
        return self.store_read_mail(read_mail(raw), folder)

    def import_msg_file(self, path: Path, folder: str = "Inbox") -> int:
        parsed = json.loads(hms_office_core.outlok_read_msg_json(str(path)))
        body_html = str(parsed.get("body_html") or "").strip()
        body_text = str(parsed.get("body_text") or "")
        use_html = bool(body_html)
        raw_sent = str(parsed.get("sent_at") or "").strip()
        sent_at = raw_sent.replace("T", " ").rstrip("Z")[:16] if raw_sent else None
        imp_num = int(parsed.get("importance", 1) if parsed.get("importance") is not None else 1)
        imp_str = "High" if imp_num >= 2 else ("Low" if imp_num <= 0 else "Normal")
        names = [str(n) for n in parsed.get("attachment_names") or []]
        files = [(name, bytes(raw)) for name, raw in hms_office_core.outlok_read_msg_attachments(str(path))]
        mid = self.add_message(
            folder=folder,
            subject=parsed.get("subject") or path.stem,
            sender=f"{parsed.get('sender_name', '')} <{parsed.get('sender_email', '')}>".strip(),
            recipients=parsed.get("to_recipients", ""),
            cc=parsed.get("cc_recipients", ""),
            importance=imp_str,
            sent_at=sent_at,
            body=body_html if use_html else body_text,
            is_html=use_html,
            is_read=0,
            attachments=names,
            message_id=str(parsed.get("message_id") or ""),
        )
        if files:
            stored = {name for name, _ in files}
            self.set_attachments(mid, files, missing=[n for n in names if n not in stored])
        return mid

    def export_eml_file(self, msg_id: int, dest: Path) -> None:
        row = self.conn.execute("SELECT * FROM messages WHERE id=?", (msg_id,)).fetchone()
        if not row:
            return
        em = EmailMessage()
        em["Subject"] = " ".join(str(row["subject"]).splitlines())
        em["From"] = row["sender"]
        em["To"] = row["recipients"]
        if row["cc"]:
            em["Cc"] = row["cc"]
        if row["importance"] and row["importance"] != "Normal":
            em["Importance"] = row["importance"]
        try:
            em["Date"] = format_datetime(_dt.datetime.fromisoformat(str(row["sent_at"])).astimezone())
        except (ValueError, OverflowError, OSError):
            pass
        em.set_content(row["body"], subtype="html" if row["is_html"] else "plain")
        try:
            att_names = [str(x) for x in json.loads(str(row["attachments_json"] or "[]"))]
        except ValueError:
            att_names = []
        for aname in att_names:
            ap = self.get_attachment_path(msg_id, aname)
            if ap is not None:
                em.add_attachment(ap.read_bytes(), maintype="application", subtype="octet-stream", filename=ap.name)
        with atomic_path(dest) as tmp:
            tmp.write_bytes(em.as_bytes())

    # Calendar
    def add_event(
        self,
        summary: str,
        dtstart: str,
        dtend: str = "",
        location: str = "",
        description: str = "",
        uid: str = "",
        rrule: str = "",
        reminder_min: int = 0,
        status: str = "CONFIRMED",
        organizer: str = "",
        attendees: list[str] | None = None,
        categories: str = "",
        priority: int = 0,
    ) -> int:
        att_list = [str(a).strip() for a in (attendees or []) if str(a).strip()]
        cur = self.conn.execute(
            "INSERT OR REPLACE INTO events(uid, summary, dtstart, dtend, location, description, rrule, reminder_min, status, organizer, attendees, categories, priority) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (
                uid or uuid.uuid4().hex,
                summary,
                _ics_local_iso(dtstart),
                _ics_local_iso(dtend),
                location,
                description,
                rrule.strip(),
                max(0, int(reminder_min or 0)),
                (status or "CONFIRMED").strip().upper(),
                organizer.strip(),
                json.dumps(att_list, ensure_ascii=False),
                categories.strip(),
                max(0, min(9, int(priority or 0))),
            ),
        )
        self.conn.commit()
        return int(cur.lastrowid or 0)

    def list_events(self) -> list[dict[str, Any]]:
        return [dict(r) for r in self.conn.execute("SELECT * FROM events ORDER BY dtstart").fetchall()]

    @staticmethod
    def _norm_dt_key(dt_str: str) -> str:
        digits = "".join(ch for ch in str(dt_str or "") if ch.isdigit())
        return digits.ljust(14, "0")[:14] if len(digits) >= 8 else ""

    def _busy_events(self, first: _dt.date, last: _dt.date) -> list[dict[str, Any]]:
        """Return non-cancelled occurrences that may overlap the given days, including multi-day ones."""
        lookback = first - _dt.timedelta(days=31)
        return [
            ev
            for ev in self.expand_recurring_events(lookback.isoformat(), last.isoformat())
            if str(ev.get("status") or "").upper() != "CANCELLED"
        ]

    def find_event_conflicts(self, dtstart: str, dtend: str = "", *, exclude_id: int | None = None) -> list[dict[str, Any]]:
        """Detect Outlook 16 calendar schedule overlaps with existing non-cancelled events."""
        s1 = self._norm_dt_key(dtstart)
        if not s1:
            return []
        e1 = max(self._norm_dt_key(dtend), s1)
        try:
            first, last = (_dt.datetime.strptime(k[:8], "%Y%m%d").date() for k in (s1, e1))
        except ValueError:
            return []
        conflicts: dict[int, dict[str, Any]] = {}
        for ev in self._busy_events(first, last):
            if exclude_id is not None and int(ev["id"]) == int(exclude_id):
                continue
            s2 = self._norm_dt_key(str(ev.get("dtstart") or ""))
            e2 = max(self._norm_dt_key(str(ev.get("dtend") or "")), s2)
            # Overlap if ranges intersect (or identical start point)
            if (s1 < e2 and s2 < e1) or s1 == s2:
                conflicts.setdefault(int(ev["id"]), ev)
        return list(conflicts.values())

    def upcoming_reminder_events(self, limit: int = 5) -> list[dict[str, Any]]:
        """Return the next occurrence of each non-cancelled event with a reminder, soonest first."""
        now = _dt.datetime.now()
        today = now.date()
        found: dict[int, dict[str, Any]] = {}
        for ev in self.expand_recurring_events(today.isoformat(), (today + _dt.timedelta(days=366)).isoformat()):
            if int(ev.get("reminder_min") or 0) <= 0 or str(ev.get("status") or "").upper() == "CANCELLED":
                continue
            start = self._norm_dt_key(str(ev["dtstart"]))
            all_day = len(str(ev["dtstart"])) <= 10
            if all_day or start >= now.strftime("%Y%m%d%H%M%S"):
                found.setdefault(int(ev["id"]), ev)
        return list(found.values())[: max(1, int(limit))]

    def due_reminders(self, now: _dt.datetime | None = None) -> list[dict[str, Any]]:
        """Occurrences whose reminder time has come and that were not confirmed yet (see ``settle_reminder``)."""
        now = now or _dt.datetime.now()
        longest = self.conn.execute("SELECT MAX(reminder_min) FROM events").fetchone()[0] or 0
        if longest <= 0:
            return []
        settled = self._settled_reminders()
        due = []
        last = now + _dt.timedelta(minutes=min(int(longest), 60 * 24 * 366))
        for ev in self.expand_recurring_events((now - _dt.timedelta(days=1)).isoformat(), last.isoformat()):
            minutes = int(ev.get("reminder_min") or 0)
            if minutes <= 0 or str(ev.get("status") or "").upper() == "CANCELLED":
                continue
            start = _dt.datetime.fromisoformat(str(ev["dtstart"]).replace("Z", "")).replace(tzinfo=None)
            # An event that began while the program was closed is still worth a word for a while
            gone = start + (_dt.timedelta(days=1) if len(str(ev["dtstart"])) <= 10 else _dt.timedelta(minutes=30))
            if start - _dt.timedelta(minutes=minutes) <= now < gone:
                key = f"{ev['uid']}|{ev['dtstart']}"
                if settled.get(key, "") <= now.isoformat():
                    due.append({**ev, "reminder_key": key})
        return due

    def _settled_reminders(self) -> dict[str, str]:
        row = self.conn.execute("SELECT value FROM app_settings WHERE key='reminders_settled'").fetchone()
        try:
            return {str(k): str(v) for k, v in json.loads(row["value"]).items()} if row is not None else {}
        except (ValueError, AttributeError):
            return {}

    def settle_reminder(self, key: str, again_at: _dt.datetime | None = None) -> None:
        """Do not show a reminder any more, or not before ``again_at``."""
        old = (_dt.datetime.now() - _dt.timedelta(days=7)).isoformat()
        settled = {k: v for k, v in self._settled_reminders().items() if k.rpartition("|")[2] > old}
        settled[key] = again_at.isoformat() if again_at is not None else "9999"
        self._set_setting("reminders_settled", settled)

    def _set_setting(self, key: str, value: Any) -> None:
        self.conn.execute(
            "INSERT OR REPLACE INTO app_settings(key, value) VALUES (?, ?)", (key, json.dumps(value, ensure_ascii=False))
        )
        self.conn.commit()

    def get_event(self, event_id: int) -> dict[str, Any] | None:
        row = self.conn.execute("SELECT * FROM events WHERE id=?", (int(event_id),)).fetchone()
        return dict(row) if row is not None else None

    def delete_event(self, event_id: int) -> None:
        """Delete an event; for a series, also the occurrences that were moved on their own."""
        ev = self.get_event(event_id)
        if ev is not None and ev["rrule"] and ev["uid"]:
            prefix = occurrence_uid(ev["uid"], "")
            self.conn.execute("DELETE FROM events WHERE substr(uid, 1, ?) = ?", (len(prefix), prefix))
        self.conn.execute("DELETE FROM events WHERE id=?", (event_id,))
        self.conn.commit()

    def _skip_occurrences(self, skipped: dict[str, set[str]], imported: set[str]) -> None:
        """Hide the given dates of each stored series, together with occurrences stored on their own.

        ``imported`` holds the ``UID`` of each event just read. Moved occurrences stored earlier that
        the calendar now reports as cancelled are removed.
        """
        for uid, days in skipped.items():
            gone = [occurrence_uid(uid, d) for d in days if occurrence_uid(uid, d) not in imported]
            self.conn.executemany("DELETE FROM events WHERE uid=?", [(g,) for g in gone])
        for uid in skipped.keys() | imported:
            row = self.conn.execute("SELECT exdates FROM events WHERE uid=? AND rrule<>''", (uid,)).fetchone()
            if row is None:
                continue
            prefix = occurrence_uid(uid, "")
            own = self.conn.execute("SELECT uid FROM events WHERE substr(uid, 1, ?) = ?", (len(prefix), prefix))
            days = {*str(row["exdates"]).split(","), *skipped.get(uid, ()), *(r["uid"][len(prefix) :] for r in own)}
            self.conn.execute("UPDATE events SET exdates=? WHERE uid=?", (",".join(sorted(days - {""})), uid))
        self.conn.commit()

    def update_event(
        self,
        event_id: int,
        summary: str,
        dtstart: str,
        dtend: str = "",
        location: str = "",
        description: str | None = None,
        rrule: str | None = None,
        reminder_min: int | None = None,
        status: str | None = None,
    ) -> None:
        """Update an event. Fields left as ``None`` keep their stored value."""
        changes: dict[str, Any] = {
            "summary": summary,
            "dtstart": _ics_local_iso(dtstart),
            "dtend": _ics_local_iso(dtend),
            "location": location,
            "description": description,
            "rrule": None if rrule is None else rrule.strip(),
            "reminder_min": None if reminder_min is None else max(0, int(reminder_min)),
            "status": None if status is None else (status or "CONFIRMED").strip().upper(),
        }
        changes = {k: v for k, v in changes.items() if v is not None}
        self.conn.execute(
            f"UPDATE events SET {', '.join(f'{k}=?' for k in changes)} WHERE id=?", (*changes.values(), event_id)
        )
        self.conn.commit()

    def import_ics_file(self, path: Path) -> int:
        text, skipped = read_calendar(path.read_text(encoding="utf-8", errors="replace"))
        evs = json.loads(hms_office_core.outlok_parse_ics_json(text))
        for ev in evs:
            self.add_event(
                ev.get("summary", ""),
                _ics_local_iso(ev.get("dtstart", "")),
                _ics_local_iso(ev.get("dtend", "")),
                ev.get("location", ""),
                ev.get("description", ""),
                ev.get("uid", "") or uuid.uuid4().hex,
                ev.get("rrule", ""),
                int(ev.get("reminder_min", 0) or 0),
                ev.get("status", "CONFIRMED") or "CONFIRMED",
                organizer=str(ev.get("organizer") or ""),
                attendees=list(ev.get("attendees") or []),
                categories=str(ev.get("categories") or ""),
                priority=int(ev.get("priority", 0) or 0),
            )
        self._skip_occurrences(skipped, {str(ev.get("uid") or "") for ev in evs})
        return len(evs)

    def export_ics_file(self, dest: Path) -> None:
        evs = self.list_events()
        payload = []
        for e in evs:
            try:
                att = json.loads(str(e.get("attendees") or "[]"))
                if not isinstance(att, list):
                    att = []
            except ValueError:
                att = []
            payload.append(
                {
                    "uid": e["uid"],
                    "summary": e["summary"],
                    "dtstart": _ics_floating(e["dtstart"]),
                    "dtend": _ics_floating(e["dtend"]),
                    "location": e["location"],
                    "description": e["description"],
                    "rrule": "\r\n".join([str(e.get("rrule") or ""), *_ics_skipped(e)]),
                    "reminder_min": int(e.get("reminder_min") or 0),
                    "status": e.get("status", "CONFIRMED") or "CONFIRMED",
                    "organizer": str(e.get("organizer") or ""),
                    "attendees": [str(a) for a in att],
                    "categories": str(e.get("categories") or ""),
                    "priority": int(e.get("priority") or 0),
                }
            )
        text = hms_office_core.outlok_build_ics(json.dumps(payload))
        text = text.replace("BEGIN:VEVENT\r\n", f"BEGIN:VEVENT\r\nDTSTAMP:{_ics_stamp()}\r\n")
        dest.write_text(text, encoding="utf-8", newline="")

    # Contacts
    def add_contact(
        self,
        full_name: str,
        email: str = "",
        phone: str = "",
        org: str = "",
        title: str = "",
        address: str = "",
        notes: str = "",
        birthday: str = "",
        url: str = "",
        nickname: str = "",
        categories: str = "",
    ) -> int:
        cur = self.conn.execute(
            "INSERT INTO contacts(full_name, email, phone, org, title, address, notes, birthday, url, nickname, categories) VALUES (?,?,?,?,?,?,?,?,?,?,?)",
            (full_name, email, phone, org, title, address.strip(), notes.strip(), birthday.strip(), url.strip(), nickname.strip(), categories.strip()),
        )
        self.conn.commit()
        return int(cur.lastrowid or 0)

    def list_contacts(self) -> list[dict[str, Any]]:
        return [dict(r) for r in self.conn.execute("SELECT * FROM contacts ORDER BY full_name").fetchall()]

    def delete_contact(self, contact_id: int) -> None:
        self.conn.execute("DELETE FROM contacts WHERE id=?", (contact_id,))
        self.conn.commit()

    def update_contact(
        self,
        contact_id: int,
        full_name: str,
        email: str | None = None,
        phone: str | None = None,
        org: str | None = None,
        title: str | None = None,
        address: str | None = None,
        notes: str | None = None,
        birthday: str | None = None,
    ) -> None:
        """Update a contact. Fields left as ``None`` keep their stored value."""
        fields = {
            "full_name": full_name,
            "email": email,
            "phone": phone,
            "org": org,
            "title": title,
            "address": address,
            "notes": notes,
            "birthday": birthday,
        }
        changes = {k: v.strip() for k, v in fields.items() if v is not None}
        self.conn.execute(
            f"UPDATE contacts SET {', '.join(f'{k}=?' for k in changes)} WHERE id=?", (*changes.values(), contact_id)
        )
        self.conn.commit()

    def get_contact(self, contact_id: int) -> dict[str, Any] | None:
        row = self.conn.execute("SELECT * FROM contacts WHERE id=?", (int(contact_id),)).fetchone()
        return dict(row) if row is not None else None

    def import_vcf_file(self, path: Path) -> int:
        cards = json.loads(hms_office_core.outlok_parse_vcf_json(path.read_text(encoding="utf-8", errors="replace")))
        for c in cards:
            self.add_contact(
                c.get("full_name", ""),
                c.get("email", ""),
                c.get("phone", ""),
                c.get("org", ""),
                c.get("title", ""),
                c.get("address", ""),
                c.get("notes", ""),
                c.get("birthday", ""),
                url=c.get("url", ""),
                nickname=c.get("nickname", ""),
                categories=c.get("categories", ""),
            )
        return len(cards)

    def export_vcf_file(self, dest: Path) -> None:
        cards = [
            {
                "full_name": c["full_name"],
                "email": c["email"],
                "phone": c["phone"],
                "org": c["org"],
                "title": c["title"],
                "address": c.get("address", ""),
                "notes": c.get("notes", ""),
                "birthday": c.get("birthday", ""),
                "url": c.get("url", ""),
                "nickname": c.get("nickname", ""),
                "categories": c.get("categories", ""),
            }
            for c in self.list_contacts()
        ]
        dest.write_text(hms_office_core.outlok_build_vcf(json.dumps(cards)), encoding="utf-8", newline="")

    def export_contacts_csv(self, dest: Path) -> int:
        contacts = self.list_contacts()
        dest.parent.mkdir(parents=True, exist_ok=True)
        with dest.open("w", encoding="utf-8-sig", newline="") as fh:
            w = csv.writer(fh)
            w.writerow(["Full Name", "Email", "Phone", "Company", "Title"])
            for c in contacts:
                w.writerow([c["full_name"], c["email"], c["phone"], c["org"], c["title"]])
        return len(contacts)

    def import_contacts_csv(self, path: Path) -> int:
        """Import contacts from CSV (supports HMS-EMAIL, Outlook EN, and Vietnamese headers)."""
        imported = 0
        with path.open("r", encoding="utf-8-sig", newline="") as fh:
            reader = csv.DictReader(fh)
            for row in reader:
                norm = {str(k or "").strip().lower(): str(v or "").strip() for k, v in row.items()}

                def _pick(*keys: str) -> str:
                    for k in keys:
                        if norm.get(k):
                            return norm[k]
                    return ""

                full_name = _pick("full name", "name", "họ tên", "ho ten", "display name")
                if not full_name:
                    first = _pick("first name", "tên")
                    last = _pick("last name", "họ")
                    full_name = f"{first} {last}".strip()
                email = _pick("email", "e-mail address", "e-mail", "email address", "thư điện tử")
                phone = _pick("phone", "sđt", "sdt", "mobile phone", "business phone", "telephone", "điện thoại")
                org = _pick("company", "org", "organization", "công ty", "cong ty")
                title = _pick("title", "job title", "chức danh", "chuc danh")
                if not (full_name or email):
                    continue
                self.add_contact(full_name or email, email, phone, org, title)
                imported += 1
        return imported

    # Tasks
    def add_task(self, title: str, due_date: str = "", priority: str = "Normal") -> int:
        cur = self.conn.execute("INSERT INTO tasks(title, due_date, priority, completed) VALUES (?,?,?,0)", (title, due_date, priority))
        self.conn.commit()
        return int(cur.lastrowid or 0)

    def list_tasks(self) -> list[dict[str, Any]]:
        return [dict(r) for r in self.conn.execute("SELECT * FROM tasks ORDER BY completed, id DESC").fetchall()]

    def toggle_task(self, task_id: int, completed: bool) -> None:
        self.conn.execute("UPDATE tasks SET completed=? WHERE id=?", (1 if completed else 0, task_id))
        self.conn.commit()

    def delete_task(self, task_id: int) -> None:
        self.conn.execute("DELETE FROM tasks WHERE id=?", (task_id,))
        self.conn.commit()

    def update_task(self, task_id: int, title: str, due_date: str = "", priority: str = "Normal") -> None:
        self.conn.execute(
            "UPDATE tasks SET title=?, due_date=?, priority=? WHERE id=?",
            (title.strip(), due_date.strip(), priority or "Normal", int(task_id)),
        )
        self.conn.commit()

    def create_task_from_message(self, msg_id: int, due_date: str = "") -> int:
        row = self.conn.execute("SELECT subject, importance FROM messages WHERE id=?", (int(msg_id),)).fetchone()
        if not row:
            return 0
        subj = str(row["subject"] or "(No Subject)").strip()
        prio = "High" if str(row["importance"] or "") == "High" else "Normal"
        return self.add_task(f"[Email] {subj}", due_date=due_date, priority=prio)

    def create_event_from_message(
        self, msg_id: int, dtstart: str = "", dtend: str = "", location: str = ""
    ) -> int:
        """Convert an email message into a Calendar appointment (Outlook 16 Meeting from Email)."""
        row = self.conn.execute("SELECT subject, sender, body FROM messages WHERE id=?", (int(msg_id),)).fetchone()
        if not row:
            return 0
        subj = str(row["subject"] or "(No Subject)").strip()
        sender = str(row["sender"] or "").strip()
        body = str(row["body"] or "").strip()
        if not dtstart:
            tmr = _dt.date.today() + _dt.timedelta(days=1)
            dtstart = f"{tmr.isoformat()} 09:00"
            if not dtend:
                dtend = f"{tmr.isoformat()} 10:00"
        desc = f"From: {sender}\n\n{body[:800]}".strip()
        return self.add_event(f"[Email] {subj}", dtstart=dtstart, dtend=dtend, location=location, description=desc)

    # Custom Mail Folders
    _BUILTIN_FOLDERS = {"Inbox", "Sent", "Drafts", "Quan trọng", "Archive", "Trash"}

    def list_custom_folders(self) -> list[str]:
        rows = self.conn.execute("SELECT name FROM custom_folders ORDER BY name COLLATE NOCASE").fetchall()
        return [str(r["name"]) for r in rows if str(r["name"]) not in self._BUILTIN_FOLDERS]

    def create_folder(self, name: str) -> bool:
        clean = name.strip()
        if not clean or clean in self._BUILTIN_FOLDERS:
            return False
        cur = self.conn.execute("INSERT OR IGNORE INTO custom_folders(name) VALUES (?)", (clean,))
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def delete_folder(self, name: str) -> bool:
        clean = name.strip()
        if not clean or clean in self._BUILTIN_FOLDERS:
            return False
        self.conn.execute("UPDATE messages SET folder='Inbox' WHERE folder=?", (clean,))
        cur = self.conn.execute("DELETE FROM custom_folders WHERE name=?", (clean,))
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    # Rules & Accounts
    def add_rule(self, name: str, field: str, contains_text: str, target_folder: str, mark_flagged: bool = False) -> None:
        self.conn.execute(
            "INSERT INTO rules(name, field, contains_text, target_folder, mark_flagged) VALUES (?,?,?,?,?)",
            (name, field, contains_text, target_folder, 1 if mark_flagged else 0),
        )
        self.conn.commit()

    def list_rules(self) -> list[dict[str, Any]]:
        return [dict(r) for r in self.conn.execute("SELECT * FROM rules ORDER BY id").fetchall()]

    def delete_rule(self, rule_id: int) -> bool:
        cur = self.conn.execute("DELETE FROM rules WHERE id = ?", (int(rule_id),))
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def apply_rules_to_inbox(self) -> int:
        """Retroactively apply all saved mail rules to existing Inbox messages."""
        rules = self.list_rules()
        if not rules:
            return 0
        inbox_msgs = self.conn.execute("SELECT id, subject, sender, folder, flagged FROM messages WHERE folder='Inbox'").fetchall()
        affected = 0
        for m in inbox_msgs:
            for rule in rules:
                needle = str(rule["contains_text"]).lower().strip()
                if not needle:
                    continue
                hay = str(m["sender"] if rule["field"] == "sender" else m["subject"]).lower()
                if needle in hay:
                    target = str(rule["target_folder"] or "Quan trọng")
                    flag_val = 1 if rule["mark_flagged"] else int(m["flagged"])
                    self.conn.execute(
                        "UPDATE messages SET folder=?, flagged=? WHERE id=?",
                        (target, flag_val, int(m["id"])),
                    )
                    affected += 1
                    break
        if affected:
            self.conn.commit()
        return affected

    def save_account(self, email_addr: str, imap_host: str, imap_port: int, smtp_host: str, smtp_port: int, password: str, *, use_ssl: bool = True, signature: str = "", allow_own_cert: bool = False) -> None:
        self.conn.execute("DELETE FROM accounts")
        self.conn.execute(
            "INSERT INTO accounts(email, imap_host, imap_port, smtp_host, smtp_port, use_ssl, password_enc, signature_html, allow_own_cert) VALUES (?,?,?,?,?,?,?,?,?)",
            (email_addr, imap_host, imap_port, smtp_host, smtp_port, 1 if use_ssl else 0, dpapi_protect(password), signature, 1 if allow_own_cert else 0),
        )
        self.conn.commit()

    def get_account(self) -> dict[str, Any] | None:
        row = self.conn.execute("SELECT * FROM accounts LIMIT 1").fetchone()
        if not row:
            return None
        d = dict(row)
        d["password"] = dpapi_unprotect(str(d.get("password_enc") or ""))
        return d

    def _secure(self, acc: dict[str, Any], host: str, port: int, connect: Callable[[ssl.SSLContext], _Client]) -> _Client:
        """Connect to a server that has proved who it is. Runs before the password is sent.

        With the user's consent a certificate made by the server's owner is accepted too, but from then on
        only this one.
        """
        context = ssl.create_default_context()
        # Certificates of company authorities often lack fields the strict mode asks for; they are still verified
        context.verify_flags &= ~ssl.VERIFY_X509_STRICT
        try:
            return connect(context)
        except ssl.SSLCertVerificationError as exc:
            if not acc.get("allow_own_cert"):
                raise RuntimeError(
                    tr(
                        f"Máy chủ {host} không chứng minh được danh tính ({exc.verify_message}). Đã ngắt kết nối, mật khẩu CHƯA được gửi.\n"
                        "Nếu đây là máy chủ riêng của công ty dùng chứng chỉ tự ký, hãy hỏi người quản trị rồi bật "
                        "'Chấp nhận chứng chỉ tự ký' trong Tài khoản.",
                        f"The server {host} could not prove its identity ({exc.verify_message}). The connection was closed; your password was NOT sent.\n"
                        "If this is your company's own server with a self-signed certificate, ask its administrator and then turn on "
                        "'Accept a self-signed certificate' in Account Setup.",
                        f"서버 {host}의 신원을 확인할 수 없습니다({exc.verify_message}). 연결을 끊었으며 비밀번호는 전송되지 않았습니다.\n"
                        "자체 서명 인증서를 쓰는 회사 서버라면 관리자에게 확인한 후 계정 설정에서 "
                        "'자체 서명 인증서 허용'을 켜세요.",
                    )
                ) from exc
        context = ssl.create_default_context()
        context.check_hostname = False
        context.verify_mode = ssl.CERT_NONE
        client = connect(context)
        found = hashlib.sha256(client.sock.getpeercert(binary_form=True)).hexdigest()
        pins = json.loads(str(acc.get("cert_pins") or "{}"))
        server = f"{host.lower()}:{port}"
        if pins.setdefault(server, found) != found:
            client.sock.close()
            raise RuntimeError(
                tr(
                    f"Chứng chỉ của máy chủ {host} đã khác lần trước. Đã ngắt kết nối, mật khẩu CHƯA được gửi.\n"
                    "Hãy hỏi người quản trị; nếu họ vừa thay chứng chỉ, mở Tài khoản và lưu lại để chấp nhận chứng chỉ mới.",
                    f"The certificate of the server {host} is not the one seen before. The connection was closed; your password was NOT sent.\n"
                    "Ask its administrator; if it was replaced, open Account Setup and save again to accept the new one.",
                    f"서버 {host}의 인증서가 이전과 다릅니다. 연결을 끊었으며 비밀번호는 전송되지 않았습니다.\n"
                    "관리자에게 확인하세요. 인증서를 교체했다면 계정 설정을 열고 다시 저장하여 새 인증서를 허용하세요.",
                )
            )
        acc["cert_pins"] = json.dumps(pins)
        self.conn.execute("UPDATE accounts SET cert_pins=? WHERE id=?", (acc["cert_pins"], acc["id"]))
        self.conn.commit()
        return client

    def _open_imap(self, acc: dict[str, Any]) -> imaplib.IMAP4:
        host, port = str(acc["imap_host"]), int(acc["imap_port"])
        if not acc["use_ssl"]:
            return imaplib.IMAP4(host, port, timeout=_NETWORK_TIMEOUT)
        return self._secure(acc, host, port, lambda ctx: imaplib.IMAP4_SSL(host, port, ssl_context=ctx, timeout=_NETWORK_TIMEOUT))

    def _open_smtp(self, acc: dict[str, Any]) -> smtplib.SMTP:
        host, port = str(acc["smtp_host"]), int(acc["smtp_port"])
        if not acc["use_ssl"]:
            return smtplib.SMTP(host, port, timeout=_NETWORK_TIMEOUT)
        if port == 465:
            return self._secure(acc, host, port, lambda ctx: smtplib.SMTP_SSL(host, port, timeout=_NETWORK_TIMEOUT, context=ctx))

        def start_tls(ctx: ssl.SSLContext) -> smtplib.SMTP:
            srv = smtplib.SMTP(host, port, timeout=_NETWORK_TIMEOUT)
            try:
                srv.starttls(context=ctx)
            except Exception:
                srv.close()
                raise
            return srv

        return self._secure(acc, host, port, start_tls)

    def sync_imap(self, limit: int = 50, *, older: bool = False, progress: Callable[[int, int], None] | None = None) -> SyncResult:
        """Fetch every mail that arrived since the last time; the first time the newest ``limit`` ones.

        ``older`` instead fetches the ``limit`` mails before the oldest one fetched so far.
        """
        acc = self.get_account()
        if not acc or not acc.get("imap_host"):
            raise RuntimeError(tr("Chưa cấu hình máy chủ IMAP.", "No IMAP server is set up.", "IMAP 서버가 설정되지 않았습니다."))
        setting = f"imap:{acc['email']}@{acc['imap_host']}:{acc['imap_port']}"
        row = self.conn.execute("SELECT value FROM app_settings WHERE key=?", (setting,)).fetchone()
        state: dict[str, Any] = json.loads(row["value"]) if row is not None else {}
        new = 0
        arrived: list[bytes] = []
        with self._open_imap(acc) as imap:
            imap.login(acc["email"], acc["password"])
            typ, data = imap.select("INBOX", readonly=True)
            if typ != "OK":
                raise RuntimeError(f"INBOX: {data}")
            validity = str((imap.response("UIDVALIDITY")[1] or [b""])[0] or b"")
            if state.get("validity") != validity:  # first time, or the server has numbered its mails anew
                state = {"validity": validity, "first": 0, "last": 0, "missed": [], "older_left": False}

            def search(what: str) -> list[int]:
                kind, found = imap.uid("SEARCH", what)
                if kind != "OK":
                    raise RuntimeError(f"SEARCH: {found}")
                return sorted({int(n) for line in found if line for n in line.split()})

            first, last = int(state["first"]), int(state["last"])
            if not last:
                uids = search("ALL")
                state["older_left"] = len(uids) > limit
                uids = uids[-limit:]
            elif older:  # newest first, so that a break leaves no gap
                uids = search(f"UID 1:{first - 1}") if first > 1 else []
                uids = [n for n in uids if n < first]
                state["older_left"] = len(uids) > limit
                uids = uids[-limit:][::-1]
            else:  # "5:*" also gives the last mail when there is none from 5 on
                uids = [n for n in search(f"UID {last + 1}:*") if n > last]
                uids = [*state["missed"], *uids]
            for done, uid in enumerate(uids):
                if progress is not None:
                    progress(done, len(uids))
                raw = self._fetch_mail(imap, uid)
                if raw:
                    stored = self._store_received(raw, acc["email"])
                    new += stored
                    if stored and last and not older:
                        arrived.append(raw)
                missed = {*state["missed"], uid} if raw is None else {*state["missed"]} - {uid}
                state["missed"] = sorted(missed)
                state["last"] = max(int(state["last"]), uid)
                state["first"] = min(int(state["first"]) or uid, uid)
                self._set_setting(setting, state)
            if uids or not last:
                self._set_setting(setting, state)
        answered = 0
        if acc.get("smtp_host"):
            for raw in arrived:
                try:
                    answered += self._answer_while_away(raw, acc["email"])
                except (OSError, smtplib.SMTPException):
                    break  # no way to send now; the mail is here all the same, and the next one of that person is answered
                except (RuntimeError, ValueError):
                    continue  # an address or a title that no mail can have; the others still get their reply
        return SyncResult(new, bool(state["older_left"]), len(state["missed"]), answered)

    @staticmethod
    def _fetch_mail(imap: imaplib.IMAP4, uid: int) -> bytes | None:
        """A mail without marking it as read on the server; empty if it was deleted there, None if refused."""
        typ, data = imap.uid("FETCH", str(uid), "(BODY.PEEK[])")
        if typ != "OK":
            return None
        return next((bytes(part[1]) for part in data if isinstance(part, tuple) and len(part) >= 2), b"")

    def _store_received(self, raw: bytes, own_address: str) -> int:
        """Store a mail from the server; 1 if it was not here yet."""
        mail = read_mail(raw)
        mail.recipients = mail.recipients or own_address
        digest = hashlib.sha256(raw).hexdigest()
        uid = mail.message_id or f"sha256-{digest}"
        subject = mail.subject or "(No Subject)"
        known = self.conn.execute("SELECT * FROM messages WHERE uid=?", (uid,)).fetchone()
        if known is None and not mail.message_id:  # older versions named these by their place in the mailbox
            known = self.conn.execute(
                "SELECT * FROM messages WHERE uid LIKE 'imap-%' AND fully_read=0 AND subject=? AND (sent_at=? OR body=?)",
                (subject, mail.sent_at, mail.body),
            ).fetchone()
        same_time = known is not None and mail.sent_at in ("", known["sent_at"])
        if known is not None and not known["fully_read"] and (same_time or not mail.message_id):
            self.conn.execute(
                "UPDATE messages SET uid=?, cc=?, importance=?, body=?, is_html=?, message_id=?, fully_read=1 WHERE id=?",
                (uid, mail.cc, mail.importance, mail.body, 1 if mail.is_html else 0, mail.message_id, known["id"]),
            )
            self.conn.commit()
            if mail.attachments:
                self.set_attachments(int(known["id"]), mail.attachments)
            return 0
        if known is not None:
            if same_time and known["subject"] == (mail.subject or "(Không tiêu đề)"):
                return 0
            uid = f"{uid}#{digest[:16]}"  # some devices give all their mails the same Message-ID
        return 1 if self.store_read_mail(mail, "Inbox", uid) else 0

    def send_smtp(
        self,
        to_addr: str,
        subject: str,
        body: str,
        attachment_paths: list[Path] | None = None,
        *,
        cc_addr: str = "",
        bcc_addr: str = "",
        importance: str = "Normal",
        body_html: str = "",
        in_reply_to: str = "",
        automatic: bool = False,
    ) -> SentMail:
        """Send a mail and keep a copy in Sent. Nothing is sent if an address or an attachment is wrong."""
        acc = self.get_account()
        if not acc or not acc.get("smtp_host"):
            raise RuntimeError(tr("Chưa cấu hình máy chủ SMTP.", "No SMTP server is set up.", "SMTP 서버가 설정되지 않았습니다."))
        receivers = {}
        wrong: list[str] = []
        for header, text in (("To", to_addr), ("Cc", cc_addr), ("Bcc", bcc_addr)):
            receivers[header], bad = parse_addresses(text)
            wrong += bad
        if wrong:
            names = ", ".join(wrong)
            raise ValueError(
                tr(f"Địa chỉ không hợp lệ: {names}", f"Not a valid address: {names}", f"잘못된 주소: {names}")
            )
        if not any(receivers.values()):
            raise ValueError(tr("Chưa có người nhận.", "There is no receiver.", "받는 사람이 없습니다."))
        paths = attachment_paths or []
        gone = ", ".join(p.name for p in paths if not p.is_file())
        if gone:
            raise FileNotFoundError(
                tr(f"Không còn tệp đính kèm: {gone}", f"The attachment is gone: {gone}", f"첨부 파일이 없습니다: {gone}")
            )
        files = [(p.name, p.read_bytes()) for p in paths]
        subject = " ".join(subject.splitlines())
        msg = EmailMessage()
        msg["From"] = acc["email"]
        for header, people in receivers.items():
            if people:
                msg[header] = people
        msg["Subject"] = subject
        msg["Date"] = formatdate(localtime=True)
        domain = parseaddr(str(acc["email"]))[1].rpartition("@")[2]
        msg["Message-ID"] = make_msgid(domain=domain if domain and domain.isascii() else "hms.local")
        if in_reply_to.strip():
            msg["In-Reply-To"] = msg["References"] = " ".join(in_reply_to.split())
        if automatic:  # other programs must not answer this one in turn
            msg["Auto-Submitted"] = "auto-replied"
            msg["X-Auto-Response-Suppress"] = "All"
        if importance == "High":
            msg["Importance"] = "High"
            msg["X-Priority"] = "1"
        elif importance == "Low":
            msg["Importance"] = "Low"
            msg["X-Priority"] = "5"
        msg.set_content(body)
        if body_html:
            msg.add_alternative(body_html, subtype="html")
        for name, raw in files:
            msg.add_attachment(raw, maintype="application", subtype="octet-stream", filename=name)
        srv = self._open_smtp(acc)
        try:
            srv.login(acc["email"], acc["password"])
            refused = srv.send_message(msg)
        except smtplib.SMTPRecipientsRefused as exc:
            srv.close()
            names = ", ".join(exc.recipients)
            raise RuntimeError(
                tr(f"Máy chủ không nhận thư cho: {names}", f"The server did not accept mail for: {names}", f"서버가 수신자를 거부했습니다: {names}")
            ) from exc
        except Exception:
            srv.close()
            raise
        # From here on the mail is out: a bad goodbye or a full disk must not look like a failed sending
        try:
            srv.quit()
        except (smtplib.SMTPException, OSError):
            srv.close()
        sent_id = self.add_message(
            folder="Sent",
            subject=subject,
            sender=acc["email"],
            recipients=", ".join(map(str, receivers["To"])),
            cc=", ".join(map(str, receivers["Cc"])),
            bcc=", ".join(map(str, receivers["Bcc"])),
            importance=importance,
            body=body_html or body,
            is_html=bool(body_html),
            is_read=1,
            message_id=str(msg["Message-ID"]),
        )
        try:
            self.set_attachments(sent_id, files)
            kept = True
        except OSError:
            kept = False
        return SentMail(sent_id, list(refused or {}), kept)

    # ── Round 19 Outlook 16 Parity: RFC 4155 .mbox Import/Export, AutoArchive & Storage Stats ──

    def import_mbox_file(self, path: Path, folder: str = "Inbox") -> int:
        """Import all messages from an RFC 4155 .mbox mailbox archive."""
        mails = split_mbox(Path(path).read_bytes())
        for raw in mails:
            self.store_read_mail(read_mail(raw), folder)
        return len(mails)

    def export_folder_mbox(self, folder: str, dest: Path) -> int:
        """Export all messages in ``folder`` to an RFC 4155 .mbox archive via Rust core."""
        rows = self.list_messages(folder=folder)
        imp_rev = {"High": 2, "Low": 0}
        payload: list[dict[str, Any]] = []
        for r in rows:
            sender_raw = str(r.get("sender") or "")
            sname, semail = "", sender_raw
            if "<" in sender_raw and ">" in sender_raw:
                lt, gt = sender_raw.find("<"), sender_raw.rfind(">")
                sname = sender_raw[:lt].strip().strip('"')
                semail = sender_raw[lt + 1 : gt].strip()
            payload.append(
                {
                    "subject": str(r.get("subject") or ""),
                    "sender_name": sname,
                    "sender_email": semail,
                    "to_recipients": str(r.get("recipients") or ""),
                    "cc_recipients": str(r.get("cc") or ""),
                    "body_text": str(r.get("body") or ""),
                    "body_html": "",
                    "sent_at": str(r.get("sent_at") or ""),
                    "importance": imp_rev.get(str(r.get("importance") or "Normal"), 1),
                    "message_id": f"<hms-msg-{r['id']}@hms.local>",
                    "in_reply_to": "",
                    "attachment_names": [],
                }
            )
        mbox_txt = hms_office_core.outlok_build_mbox(json.dumps(payload, ensure_ascii=False))
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(mbox_txt, encoding="utf-8")
        return len(payload)

    def archive_older_than(
        self,
        cutoff_iso: str,
        *,
        source_folder: str = "Inbox",
        target_folder: str = "Archive",
    ) -> int:
        """Outlook 16 AutoArchive policy moving messages older than ``cutoff_iso`` to ``target_folder``."""
        cutoff = str(cutoff_iso or "").strip()
        if not cutoff:
            return 0
        self.create_folder(target_folder)
        cur = self.conn.execute(
            "UPDATE messages SET folder=? WHERE folder=? AND sent_at != '' AND sent_at < ?",
            (target_folder, source_folder, cutoff),
        )
        self.conn.commit()
        return int(cur.rowcount or 0)

    def list_storage_stats(self) -> dict[str, Any]:
        """Outlook 16 Mailbox Cleanup storage breakdown per folder (message count, unread, body & attachment bytes)."""
        rows = self.conn.execute(
            "SELECT folder, COUNT(*) AS cnt, SUM(CASE WHEN is_read=0 THEN 1 ELSE 0 END) AS unread, "
            "SUM(LENGTH(CAST(subject AS BLOB)) + LENGTH(CAST(body AS BLOB))) AS body_bytes "
            "FROM messages GROUP BY folder ORDER BY folder"
        ).fetchall()
        att_root = self.attachments_dir
        att_bytes = sum(p.stat().st_size for p in att_root.rglob("*") if p.is_file()) if att_root.exists() else 0
        folders = [
            {
                "folder": str(r["folder"]),
                "count": int(r["cnt"] or 0),
                "unread": int(r["unread"] or 0),
                "body_bytes": int(r["body_bytes"] or 0),
            }
            for r in rows
        ]
        total_msgs = sum(f["count"] for f in folders)
        total_body = sum(f["body_bytes"] for f in folders)
        return {
            "total_messages": total_msgs,
            "total_body_bytes": total_body,
            "attachment_bytes": att_bytes,
            "total_bytes": total_body + att_bytes,
            "folders": folders,
        }

    # ── Round 20 Outlook 16 Parity: Mail Templates, Focused/Other Inbox & RFC 2047 Decoder ──

    @staticmethod
    def decode_mime_header(raw: str) -> str:
        """Decode RFC 2047 MIME encoded-word headers (=?UTF-8?B?...?= / =?...?Q?...?=) via Rust core."""
        s = str(raw or "")
        return hms_office_core.outlok_decode_mime_header(s) if "=?" in s else s

    def save_mail_template(self, name: str, subject: str, body: str) -> str:
        """Save a reusable Outlook 16 mail template (supports {{Variable}} placeholders)."""
        clean = name.strip()
        if not clean:
            raise ValueError("Tên mẫu email không được rỗng")
        self.conn.execute(
            "INSERT OR REPLACE INTO mail_templates(name, subject, body) VALUES (?, ?, ?)",
            (clean, subject, body),
        )
        self.conn.commit()
        return clean

    def list_mail_templates(self) -> list[dict[str, str]]:
        rows = self.conn.execute("SELECT name, subject, body FROM mail_templates ORDER BY name ASC").fetchall()
        return [{"name": str(r["name"]), "subject": str(r["subject"]), "body": str(r["body"])} for r in rows]

    def delete_mail_template(self, name: str) -> bool:
        cur = self.conn.execute("DELETE FROM mail_templates WHERE name = ?", (name.strip(),))
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def render_mail_template(self, name: str, variables: dict[str, Any] | None = None) -> dict[str, str]:
        row = self.conn.execute("SELECT subject, body FROM mail_templates WHERE name = ?", (name.strip(),)).fetchone()
        if row is None:
            raise ValueError(f"Mẫu email không tồn tại: {name!r}")
        subj = str(row["subject"])
        body = str(row["body"])
        for k, v in (variables or {}).items():
            tok = f"{{{{{k}}}}}"
            subj = subj.replace(tok, str(v))
            body = body.replace(tok, str(v))
        return {"name": name.strip(), "subject": subj, "body": body}

    _OTHER_MARKERS = ("noreply", "no-reply", "newsletter", "digest", "unsubscribe", "marketing", "notifications@", "mailer-daemon")

    def list_focused_messages(self, folder: str = "Inbox", *, bucket: str = "focused") -> list[dict[str, Any]]:
        """Outlook 16 Focused Inbox classifier separating direct/important mail ('focused') from bulk/newsletters ('other')."""
        want_other = str(bucket or "focused").strip().lower() == "other"
        out: list[dict[str, Any]] = []
        for m in self.list_messages(folder=folder):
            is_high = str(m.get("importance") or "").lower() == "high" or bool(m.get("flagged"))
            hay = f"{m.get('sender', '')} {m.get('subject', '')} {m.get('body', '')[:400]}".lower()
            is_bulk = (not is_high) and any(tok in hay for tok in self._OTHER_MARKERS)
            if is_bulk == want_other:
                out.append(m)
        return out

    # ── Round 21 Outlook 16 Parity: Conversation Threads, Contact Deduplication & Mail Merge Drafts ──

    def list_conversation_threads(self, folder: str = "Inbox") -> list[dict[str, Any]]:
        """Group folder messages into Outlook 16 Conversation Threads via Rust subject normalizer."""
        msgs = self.list_messages(folder=folder)
        groups: dict[str, dict[str, Any]] = {}
        order: list[str] = []
        for m in msgs:
            raw_subj = str(m.get("subject") or "(No Subject)").strip()
            norm = hms_office_core.outlok_normalize_thread_subject(raw_subj).strip() or raw_subj
            key = norm.casefold()
            if key not in groups:
                order.append(key)
                groups[key] = {
                    "thread_subject": norm,
                    "count": 0,
                    "unread": 0,
                    "latest_sent_at": str(m.get("sent_at") or ""),
                    "latest_id": int(m["id"]),
                    "participants": [],
                    "message_ids": [],
                }
            g = groups[key]
            g["count"] += 1
            if not int(m.get("is_read") or 0):
                g["unread"] += 1
            g["message_ids"].append(int(m["id"]))
            sent_at = str(m.get("sent_at") or "")
            if sent_at > str(g["latest_sent_at"]):
                g["latest_sent_at"] = sent_at
                g["latest_id"] = int(m["id"])
            snd = str(m.get("sender") or "").strip()
            if snd and snd not in g["participants"]:
                g["participants"].append(snd)
        return [groups[k] for k in order]

    def merge_duplicate_contacts(self) -> dict[str, int]:
        """Outlook 16 People Deduplication: merge contacts sharing the same normalized email or name+phone."""
        rows = self.list_contacts()
        buckets: dict[str, list[dict[str, Any]]] = {}
        for c in rows:
            em = str(c.get("email") or "").strip().lower()
            if em:
                key = f"em:{em}"
            else:
                nm = str(c.get("full_name") or "").strip().lower()
                ph = "".join(ch for ch in str(c.get("phone") or "") if ch.isdigit())
                if not nm:
                    continue
                key = f"np:{nm}|{ph}"
            buckets.setdefault(key, []).append(c)

        merged_groups = 0
        removed_count = 0
        merge_cols = ("full_name", "email", "phone", "org", "title", "address", "notes", "birthday", "url", "nickname", "categories")
        for grp in buckets.values():
            if len(grp) < 2:
                continue
            grp.sort(key=lambda r: int(r["id"]))
            keep = dict(grp[0])
            for dup in grp[1:]:
                for col in merge_cols:
                    if not str(keep.get(col) or "").strip() and str(dup.get(col) or "").strip():
                        keep[col] = str(dup[col]).strip()
                self.conn.execute("DELETE FROM contacts WHERE id = ?", (int(dup["id"]),))
                removed_count += 1
            self.conn.execute(
                "UPDATE contacts SET full_name=?, email=?, phone=?, org=?, title=?, address=?, notes=?, birthday=?, url=?, nickname=?, categories=? WHERE id=?",
                (*(str(keep.get(c) or "") for c in merge_cols), int(keep["id"])),
            )
            merged_groups += 1
        if removed_count > 0:
            self.conn.commit()
        return {
            "merged_groups": merged_groups,
            "removed_count": removed_count,
            "remaining": len(self.list_contacts()),
        }

    def create_mail_merge_drafts(
        self,
        template_name: str,
        recipients: list[dict[str, Any]],
        *,
        sender: str = "me@hms.local",
    ) -> list[int]:
        """Generate personalized Draft messages for every recipient using a saved mail template."""
        draft_ids: list[int] = []
        now_s = _dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        for rec in recipients or []:
            to_addr = str(rec.get("email") or rec.get("to") or "").strip()
            if not to_addr:
                continue
            rendered = self.render_mail_template(template_name, rec)
            mid = self.add_message(
                folder="Drafts",
                subject=rendered["subject"],
                sender=sender,
                recipients=to_addr,
                sent_at=now_s,
                body=rendered["body"],
                is_read=1,
            )
            draft_ids.append(mid)
        return draft_ids

    # ── Round 22 Outlook 16 Parity: Search Folders, Recurring Calendar Expansion & Junk Safe/Blocked Lists ──

    def save_search_folder(self, name: str, criteria: dict[str, Any]) -> str:
        """Persist an Outlook 16 virtual Search Folder with dynamic filter criteria."""
        clean = str(name or "").strip()
        if not clean:
            raise ValueError("Tên Search Folder không được rỗng.")
        self.conn.execute(
            "INSERT OR REPLACE INTO search_folders(name, criteria_json) VALUES (?, ?)",
            (clean, json.dumps(criteria or {}, ensure_ascii=False)),
        )
        self.conn.commit()
        return clean

    def list_search_folders(self) -> list[dict[str, Any]]:
        rows = self.conn.execute("SELECT name, criteria_json FROM search_folders ORDER BY name").fetchall()
        out: list[dict[str, Any]] = []
        for r in rows:
            try:
                crit = json.loads(str(r["criteria_json"] or "{}"))
            except Exception:
                crit = {}
            out.append({"name": str(r["name"]), "criteria": crit})
        return out

    def delete_search_folder(self, name: str) -> None:
        self.conn.execute("DELETE FROM search_folders WHERE name = ?", (str(name or "").strip(),))
        self.conn.commit()

    def run_search_folder(self, name: str) -> list[dict[str, Any]]:
        """Execute a saved Search Folder dynamically across all non-Trash folders."""
        row = self.conn.execute(
            "SELECT criteria_json FROM search_folders WHERE name = ?",
            (str(name or "").strip(),),
        ).fetchone()
        if row is None:
            raise ValueError(f"Search Folder không tồn tại: {name!r}")
        crit = json.loads(str(row["criteria_json"] or "{}"))
        all_msgs = [dict(r) for r in self.conn.execute("SELECT * FROM messages WHERE folder != 'Trash' ORDER BY id DESC").fetchall()]
        out: list[dict[str, Any]] = []
        q_low = str(crit.get("query") or "").strip().lower()
        snd_low = str(crit.get("sender_contains") or "").strip().lower()
        cat_low = str(crit.get("category") or "").strip().lower()
        for m in all_msgs:
            if crit.get("unread_only") and int(m.get("is_read") or 0):
                continue
            if crit.get("flagged_only") and not int(m.get("flagged") or 0):
                continue
            if crit.get("has_attachments"):
                try:
                    atts = json.loads(str(m.get("attachments_json") or "[]"))
                except Exception:
                    atts = []
                if not atts:
                    continue
            if snd_low and snd_low not in str(m.get("sender") or "").lower():
                continue
            if cat_low and cat_low != str(m.get("category") or "").strip().lower():
                continue
            if q_low:
                hay = f"{m.get('subject', '')} {m.get('body', '')} {m.get('sender', '')}".lower()
                if q_low not in hay:
                    continue
            out.append(m)
        return out

    def expand_recurring_events(self, start_date: str, end_date: str) -> list[dict[str, Any]]:
        """List events starting within [start_date, end_date], one entry per occurrence of repeating events."""
        w_start = _dt.date.fromisoformat(str(start_date).strip()[:10])
        w_end = _dt.date.fromisoformat(str(end_date).strip()[:10])
        expanded: list[dict[str, Any]] = []
        for ev in self.list_events():
            raw_start = _ics_local_iso(ev.get("dtstart"))
            raw_end = _ics_local_iso(ev.get("dtend"))
            try:
                start = _dt.datetime.fromisoformat(raw_start.replace("Z", "")).replace(tzinfo=None)
            except ValueError:
                continue
            try:
                days_long = (_dt.date.fromisoformat(raw_end[:10]) - start.date()).days
            except ValueError:
                days_long = None
            rule = str(ev.get("rrule") or "").strip()
            skipped = set(str(ev.get("exdates") or "").split(",")) if rule else set()
            for index, day in enumerate(occurrence_dates(rule, start, w_end, _ics_local_iso)):
                if day < w_start or day.isoformat() in skipped:
                    continue
                entry = {**ev, "dtstart": raw_start, "dtend": raw_end, "occurrence_date": day.isoformat()}
                if rule:
                    entry["dtstart"] = f"{day.isoformat()}{raw_start[10:]}"
                    if days_long is not None:
                        entry["dtend"] = f"{(day + _dt.timedelta(days=days_long)).isoformat()}{raw_end[10:]}"
                    entry["occurrence_index"] = index
                expanded.append(entry)
        expanded.sort(key=lambda e: self._norm_dt_key(str(e["dtstart"])))
        return expanded

    def add_junk_rule(self, kind: str, pattern: str) -> dict[str, str]:
        """Add an Outlook 16 Safe Sender ('safe') or Blocked Sender/Domain ('blocked') rule."""
        k = "safe" if str(kind or "").strip().lower() == "safe" else "blocked"
        p = str(pattern or "").strip().lower()
        if not p:
            raise ValueError("Mẫu email/tên miền không được rỗng.")
        self.conn.execute("INSERT OR IGNORE INTO junk_rules(kind, pattern) VALUES (?, ?)", (k, p))
        self.conn.commit()
        return {"kind": k, "pattern": p}

    def list_junk_rules(self, kind: str | None = None) -> list[dict[str, str]]:
        if kind:
            rows = self.conn.execute(
                "SELECT kind, pattern FROM junk_rules WHERE kind = ? ORDER BY pattern",
                (kind.strip().lower(),),
            ).fetchall()
        else:
            rows = self.conn.execute("SELECT kind, pattern FROM junk_rules ORDER BY kind, pattern").fetchall()
        return [{"kind": str(r["kind"]), "pattern": str(r["pattern"])} for r in rows]

    def is_sender_blocked(self, sender: str) -> bool:
        """Check sender against Safe Senders whitelist first, then Blocked Senders/Domains."""
        s = str(sender or "").strip().lower()
        if not s:
            return False
        m_addr = re.search(r"[\w.+-]+@[\w.-]+", s)
        addr = m_addr.group(0) if m_addr else s
        dom = f"@{addr.split('@', 1)[1]}" if "@" in addr else ""
        rules = self.list_junk_rules()
        for r in rules:
            if r["kind"] == "safe" and (r["pattern"] == addr or (dom and r["pattern"] == dom)):
                return False
        for r in rules:
            if r["kind"] == "blocked" and (r["pattern"] == addr or (dom and r["pattern"] == dom)):
                return True
        return False

    def apply_junk_filter(self, source_folder: str = "Inbox") -> int:
        """Move Inbox messages matching Blocked Senders (and not in Safe Senders) into Junk."""
        moved = 0
        for m in self.list_messages(folder=source_folder):
            if self.is_sender_blocked(str(m.get("sender") or "")):
                self.conn.execute("UPDATE messages SET folder = 'Junk' WHERE id = ?", (int(m["id"]),))
                moved += 1
        if moved:
            self.conn.commit()
        return moved

    # ── Round 23 Outlook 16 Parity: Clean Up Conversation, RFC 5545 ICS RRULE/VALARM & Recall Scheduled Mail ──

    def cleanup_redundant_messages(
        self,
        folder: str = "Inbox",
        *,
        target_folder: str = "Trash",
    ) -> dict[str, Any]:
        """Outlook 16 Clean Up Conversation: move unflagged older thread messages whose content is quoted in a newer message."""
        threads = self.list_conversation_threads(folder=folder)
        cleaned_ids: list[int] = []
        for th in threads:
            mids = list(th.get("message_ids") or [])
            if len(mids) < 2:
                continue
            rows = [
                dict(r)
                for r in self.conn.execute(
                    f"SELECT * FROM messages WHERE id IN ({','.join('?' for _ in mids)}) ORDER BY sent_at ASC, id ASC",
                    tuple(mids),
                ).fetchall()
            ]
            # Normalize whitespace to test containment against newer replies in the same conversation
            norm_bodies = [re.sub(r"\s+", " ", str(r.get("body") or "")).strip().lower() for r in rows]
            for i in range(len(rows) - 1):
                if int(rows[i].get("flagged") or 0):
                    continue
                bi = norm_bodies[i]
                if not bi:
                    continue
                if any(bi in norm_bodies[j] for j in range(i + 1, len(rows))):
                    mid = int(rows[i]["id"])
                    self.conn.execute("UPDATE messages SET folder = ? WHERE id = ?", (target_folder, mid))
                    cleaned_ids.append(mid)
        if cleaned_ids:
            self.conn.commit()
        return {"cleaned_count": len(cleaned_ids), "cleaned_ids": cleaned_ids, "target_folder": target_folder}

    def export_calendar_ics(self, dest: str | Path) -> dict[str, Any]:
        """Export all calendar events to RFC 5545 iCalendar (.ics) preserving RRULE recurrence & VALARM reminders."""
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        rows = self.conn.execute("SELECT * FROM events ORDER BY dtstart ASC, id ASC").fetchall()
        lines = [
            "BEGIN:VCALENDAR",
            "VERSION:2.0",
            "PRODID:-//HMS Engineering//HMS-EMAIL Calendar//EN",
        ]
        for r in rows:
            uid = str(r["uid"] or f"hms-evt-{r['id']}@hms.local")
            dtstart = _ics_floating(r["dtstart"])
            dtend = _ics_floating(r["dtend"])
            lines.append("BEGIN:VEVENT")
            lines.append(f"UID:{uid}")
            lines.append(f"DTSTAMP:{_ics_stamp()}")
            if dtstart:
                lines.append(f"DTSTART:{dtstart}")
            if dtend:
                lines.append(f"DTEND:{dtend}")
            lines.append(f"SUMMARY:{_ics_escape(r['summary'])}")
            if r["location"]:
                lines.append(f"LOCATION:{_ics_escape(r['location'])}")
            if r["description"]:
                lines.append(f"DESCRIPTION:{_ics_escape(r['description'])}")
            rrule = str(r["rrule"] or "").strip() if "rrule" in r.keys() else ""
            if rrule:
                lines.extend([f"RRULE:{rrule}", *_ics_skipped(r)])
            lines.extend(_ics_status(r))
            rem = int(r["reminder_min"] or 0) if "reminder_min" in r.keys() else 0
            if rem > 0:
                lines.extend(
                    [
                        "BEGIN:VALARM",
                        "ACTION:DISPLAY",
                        f"TRIGGER:-PT{rem}M",
                        "DESCRIPTION:HMS-EMAIL Reminder",
                        "END:VALARM",
                    ]
                )
            lines.append("END:VEVENT")
        lines.append("END:VCALENDAR")
        out_p.write_text("\r\n".join(lines) + "\r\n", encoding="utf-8", newline="")
        return {"path": str(out_p), "exported_count": len(rows)}

    def import_calendar_ics(self, path: str | Path) -> int:
        """Import RFC 5545 .ics calendar events including RRULE & VALARM reminder trigger."""
        raw = Path(path).read_text(encoding="utf-8", errors="replace")
        unfolded, skipped = read_calendar(raw)
        imported = 0
        uids: set[str] = set()
        in_ev = False
        in_alarm = False
        cur: dict[str, Any] = {}
        for line in unfolded.splitlines():
            s = line.strip()
            if s == "BEGIN:VEVENT":
                in_ev = True
                in_alarm = False
                cur = {"summary": "", "dtstart": "", "dtend": "", "location": "", "description": "", "rrule": "", "reminder_min": 0, "uid": "", "status": ""}
            elif s == "BEGIN:VALARM" and in_ev:
                in_alarm = True
            elif s == "END:VALARM" and in_ev:
                in_alarm = False
            elif s == "END:VEVENT" and in_ev:
                in_ev = False
                if cur.get("summary") or cur.get("dtstart"):
                    self.add_event(
                        summary=str(cur["summary"] or "(Event)"),
                        dtstart=_ics_local_iso(cur["dtstart"]),
                        dtend=_ics_local_iso(cur["dtend"] or cur["dtstart"]),
                        location=str(cur["location"] or ""),
                        description=str(cur["description"] or ""),
                        uid=str(cur["uid"] or ""),
                        rrule=str(cur["rrule"] or ""),
                        reminder_min=int(cur["reminder_min"] or 0),
                        status=str(cur["status"]),
                    )
                    uids.add(str(cur["uid"]))
                    imported += 1
            elif in_ev and ":" in s:
                k_raw, val = s.split(":", 1)
                k = k_raw.split(";", 1)[0].upper()
                if in_alarm:
                    if k == "TRIGGER":
                        m_min = re.search(r"-PT(\d+)M", val.upper())
                        if m_min:
                            cur["reminder_min"] = int(m_min.group(1))
                elif k == "SUMMARY":
                    cur["summary"] = _ics_unescape(val)
                elif k == "UID":
                    cur["uid"] = val.strip()
                elif k == "DTSTART":
                    cur["dtstart"] = val
                elif k == "DTEND":
                    cur["dtend"] = val
                elif k == "LOCATION":
                    cur["location"] = _ics_unescape(val)
                elif k == "DESCRIPTION":
                    cur["description"] = _ics_unescape(val)
                elif k == "RRULE":
                    cur["rrule"] = val
                elif k == "STATUS":
                    cur["status"] = val
        self._skip_occurrences(skipped, uids)
        return imported

    def recall_scheduled_message(self, msg_id: int) -> bool:
        """Cancel a pending delayed/scheduled send in Outbox and return the message cleanly to Drafts."""
        row = self.conn.execute(
            "SELECT id, folder, scheduled_at FROM messages WHERE id = ?",
            (int(msg_id),),
        ).fetchone()
        if row is None or str(row["folder"]) != "Outbox" or not str(row["scheduled_at"] or "").strip():
            return False
        self.conn.execute(
            "UPDATE messages SET folder = 'Drafts', scheduled_at = '' WHERE id = ?",
            (int(msg_id),),
        )
        self.conn.commit()
        return True

    # ── Round 24 Outlook 16 Parity: Scheduled OOF Internal/External Anti-Loop, Read Receipts & Follow-Up Reminders ──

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
        """Configure Outlook 16 Automatic Replies (OOF) with time window, internal/external templates & reset sender log."""
        policy_obj = {
            "enabled": bool(enabled),
            "internal_reply": str(internal_reply or "").strip(),
            "external_reply": str(external_reply or "").strip(),
            "start_iso": str(start_iso or "").strip(),
            "end_iso": str(end_iso or "").strip(),
            "internal_domain": str(internal_domain or "hms.local").strip().lower().lstrip("@"),
        }
        self.conn.execute(
            "INSERT OR REPLACE INTO app_settings(key, value) VALUES ('oof_policy', ?)",
            (json.dumps(policy_obj, ensure_ascii=False),),
        )
        self.conn.execute("DELETE FROM oof_sent_log")
        self.conn.commit()
        return policy_obj

    def get_oof_policy(self) -> dict[str, Any]:
        row = self.conn.execute("SELECT value FROM app_settings WHERE key = 'oof_policy'").fetchone()
        if not row or not str(row["value"] or "").strip():
            return {
                "enabled": False,
                "internal_reply": "",
                "external_reply": "",
                "start_iso": "",
                "end_iso": "",
                "internal_domain": "hms.local",
            }
        return dict(json.loads(str(row["value"])))

    def evaluate_oof_for_incoming(self, sender: str, *, now_iso: str | None = None) -> dict[str, Any]:
        """Evaluate Outlook 16 OOF policy for an incoming sender: enforces time window, anti-loop once-per-sender & audience."""
        pol = self.get_oof_policy()
        if not pol.get("enabled"):
            return {"should_reply": False, "audience": "", "reply_body": "", "reason": "disabled"}
        m_addr = re.search(r"[\w.+-]+@[\w.-]+", str(sender or "").lower())
        addr = m_addr.group(0) if m_addr else str(sender or "").strip().lower()
        if not addr or any(tok in addr for tok in ("noreply", "no-reply", "mailer-daemon", "postmaster@")):
            return {"should_reply": False, "audience": "", "reply_body": "", "reason": "automated_sender"}
        now_s = str(now_iso or _dt.datetime.now().strftime("%Y-%m-%dT%H:%M")).strip()
        start_s = str(pol.get("start_iso") or "").strip()
        end_s = str(pol.get("end_iso") or "").strip()
        if start_s and now_s < start_s:
            return {"should_reply": False, "audience": "", "reply_body": "", "reason": "before_window"}
        if end_s and now_s > end_s:
            return {"should_reply": False, "audience": "", "reply_body": "", "reason": "after_window"}
        already = self.conn.execute("SELECT 1 FROM oof_sent_log WHERE sender_email = ?", (addr,)).fetchone()
        if already is not None:
            return {"should_reply": False, "audience": "", "reply_body": "", "reason": "already_replied"}
        dom = addr.split("@", 1)[1] if "@" in addr else ""
        int_dom = str(pol.get("internal_domain") or "hms.local").lower()
        is_internal = bool(dom and dom == int_dom)
        audience = "internal" if is_internal else "external"
        body = str(pol.get("internal_reply") if is_internal else (pol.get("external_reply") or "")).strip()
        if not body:
            return {"should_reply": False, "audience": audience, "reply_body": "", "reason": "no_template_for_audience"}
        self.conn.execute(
            "INSERT OR REPLACE INTO oof_sent_log(sender_email, sent_at) VALUES (?, ?)",
            (addr, now_s),
        )
        self.conn.commit()
        return {"should_reply": True, "audience": audience, "reply_body": body, "reason": "sent"}

    def request_read_receipt(self, msg_id: int) -> bool:
        """Mark a message as requesting an RFC 3798 Disposition-Notification-To read receipt."""
        cur = self.conn.execute(
            "UPDATE messages SET read_receipt_requested = 1 WHERE id = ?",
            (int(msg_id),),
        )
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def record_read_receipt(self, msg_id: int, read_at_iso: str | None = None) -> bool:
        """Record an incoming MDN read-receipt confirmation timestamp for ``msg_id``."""
        ts = str(read_at_iso or _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S")).strip()
        cur = self.conn.execute(
            "UPDATE messages SET read_receipt_requested = 1, read_receipt_at = ? WHERE id = ?",
            (ts, int(msg_id)),
        )
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def list_read_receipt_status(self) -> list[dict[str, Any]]:
        """Return delivery/read receipt tracking status for all messages that requested a read receipt."""
        rows = self.conn.execute(
            "SELECT id, subject, recipients, read_receipt_requested, read_receipt_at FROM messages "
            "WHERE read_receipt_requested = 1 ORDER BY id DESC"
        ).fetchall()
        return [
            {
                "id": int(r["id"]),
                "subject": str(r["subject"] or ""),
                "recipients": str(r["recipients"] or ""),
                "read_at": str(r["read_receipt_at"] or ""),
                "status": "Read" if str(r["read_receipt_at"] or "").strip() else "Pending",
            }
            for r in rows
        ]

    def set_followup_reminder(self, msg_id: int, remind_at_iso: str, note: str = "") -> dict[str, Any]:
        """Attach an Outlook 16 Follow-Up Reminder alarm to ``msg_id`` (also sets flag=1)."""
        ts = str(remind_at_iso or "").strip()
        if not ts:
            raise ValueError("Thời điểm nhắc việc không được rỗng.")
        self.conn.execute("UPDATE messages SET flagged = 1 WHERE id = ?", (int(msg_id),))
        self.conn.execute(
            "INSERT OR REPLACE INTO followup_reminders(msg_id, remind_at, note, dismissed) VALUES (?, ?, ?, 0)",
            (int(msg_id), ts, str(note or "").strip()),
        )
        self.conn.commit()
        return {"msg_id": int(msg_id), "remind_at": ts, "note": str(note or "").strip(), "dismissed": False}

    def list_due_reminders(self, now_iso: str | None = None) -> list[dict[str, Any]]:
        """List active non-dismissed Follow-Up Reminders whose ``remind_at`` <= ``now_iso``."""
        now_s = str(now_iso or _dt.datetime.now().strftime("%Y-%m-%dT%H:%M")).strip()
        rows = self.conn.execute(
            "SELECT f.msg_id, f.remind_at, f.note, m.subject, m.sender "
            "FROM followup_reminders f JOIN messages m ON m.id = f.msg_id "
            "WHERE f.dismissed = 0 AND f.remind_at <= ? ORDER BY f.remind_at ASC",
            (now_s,),
        ).fetchall()
        return [
            {
                "msg_id": int(r["msg_id"]),
                "remind_at": str(r["remind_at"]),
                "note": str(r["note"] or ""),
                "subject": str(r["subject"] or ""),
                "sender": str(r["sender"] or ""),
            }
            for r in rows
        ]

    def snooze_followup_reminder(self, msg_id: int, minutes: int = 30) -> str:
        """Snooze a Follow-Up Reminder forward by ``minutes`` minutes."""
        row = self.conn.execute("SELECT remind_at FROM followup_reminders WHERE msg_id = ?", (int(msg_id),)).fetchone()
        if row is None:
            return ""
        raw = str(row["remind_at"] or "").strip()
        try:
            base = _dt.datetime.fromisoformat(raw.replace(" ", "T"))
        except Exception:
            base = _dt.datetime.now()
        nxt = (base + _dt.timedelta(minutes=max(1, int(minutes)))).strftime("%Y-%m-%dT%H:%M")
        self.conn.execute(
            "UPDATE followup_reminders SET remind_at = ?, dismissed = 0 WHERE msg_id = ?",
            (nxt, int(msg_id)),
        )
        self.conn.commit()
        return nxt

    def dismiss_followup_reminder(self, msg_id: int) -> bool:
        """Dismiss an active Follow-Up Reminder."""
        cur = self.conn.execute(
            "UPDATE followup_reminders SET dismissed = 1 WHERE msg_id = ?",
            (int(msg_id),),
        )
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    # ── Round 25 Outlook 16 Parity: Meeting Invites & RSVP, Free/Busy Conflicts, Voting Buttons & View Conditional Formatting ──

    def create_meeting_invite(
        self,
        subject: str,
        organizer: str,
        start_iso: str,
        end_iso: str,
        *,
        location: str = "",
        attendees: list[str] | None = None,
        description: str = "",
    ) -> dict[str, Any]:
        """Create an Outlook 16 Meeting Invite event and initialize attendee RSVP tracking rows."""
        att_list = [str(a).strip().lower() for a in (attendees or []) if str(a).strip()]
        uid = f"hms-mtg-{uuid.uuid4().hex[:10]}@hms.local"
        cur = self.conn.execute(
            "INSERT INTO events(uid, summary, dtstart, dtend, location, description, organizer, attendees, status) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'CONFIRMED')",
            (uid, str(subject or "").strip(), str(start_iso).strip(), str(end_iso).strip(), str(location or ""), str(description or ""), str(organizer or "").strip(), json.dumps(att_list)),
        )
        mid = int(cur.lastrowid)
        for email in att_list:
            self.conn.execute(
                "INSERT OR REPLACE INTO meeting_rsvps(meeting_id, attendee_email, status, comment, responded_at) VALUES (?, ?, 'pending', '', '')",
                (mid, email),
            )
        self.conn.commit()
        return {
            "meeting_id": mid,
            "uid": uid,
            "subject": str(subject or "").strip(),
            "organizer": str(organizer or "").strip(),
            "start_iso": str(start_iso).strip(),
            "end_iso": str(end_iso).strip(),
            "attendees": att_list,
        }

    def respond_meeting_rsvp(
        self,
        meeting_id: int,
        attendee_email: str,
        status: str,
        *,
        comment: str = "",
    ) -> dict[str, Any]:
        """Record an attendee's RSVP ('accepted', 'tentative', 'declined') for a meeting."""
        st = str(status or "").strip().lower()
        if st not in ("accepted", "tentative", "declined", "pending"):
            st = "tentative"
        email = str(attendee_email or "").strip().lower()
        now_s = _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S")
        self.conn.execute(
            "INSERT OR REPLACE INTO meeting_rsvps(meeting_id, attendee_email, status, comment, responded_at) VALUES (?, ?, ?, ?, ?)",
            (int(meeting_id), email, st, str(comment or ""), now_s),
        )
        self.conn.commit()
        return {"meeting_id": int(meeting_id), "attendee_email": email, "status": st, "comment": str(comment or ""), "responded_at": now_s}

    def get_meeting_attendance_summary(self, meeting_id: int) -> dict[str, Any]:
        """Summarize accepted/tentative/declined/pending RSVP counts for an Outlook meeting."""
        rows = self.conn.execute(
            "SELECT attendee_email, status, comment, responded_at FROM meeting_rsvps WHERE meeting_id = ? ORDER BY attendee_email",
            (int(meeting_id),),
        ).fetchall()
        counts = {"accepted": 0, "tentative": 0, "declined": 0, "pending": 0}
        details: list[dict[str, str]] = []
        for r in rows:
            st = str(r["status"] or "pending").lower()
            counts[st] = counts.get(st, 0) + 1
            details.append(
                {
                    "attendee_email": str(r["attendee_email"]),
                    "status": st,
                    "comment": str(r["comment"] or ""),
                    "responded_at": str(r["responded_at"] or ""),
                }
            )
        return {"meeting_id": int(meeting_id), "counts": counts, "total": len(details), "attendees": details}

    def check_free_busy_conflicts(
        self,
        start_iso: str,
        end_iso: str,
        *,
        exclude_meeting_id: int | None = None,
    ) -> list[dict[str, Any]]:
        """Outlook 16 Scheduling Assistant: detect calendar events overlapping [start_iso, end_iso)."""
        s_norm = str(start_iso or "").strip()
        e_norm = str(end_iso or "").strip()
        s_key, e_key = self._norm_dt_key(s_norm), self._norm_dt_key(e_norm)
        if not s_key or not e_key:
            return []
        first, last = (_dt.datetime.strptime(k[:8], "%Y%m%d").date() for k in (s_key, e_key))
        conflicts: list[dict[str, Any]] = []
        for r in self._busy_events(first, last):
            eid = int(r["id"])
            if exclude_meeting_id is not None and eid == int(exclude_meeting_id):
                continue
            rs = str(r["dtstart"] or "").strip()
            re_ = str(r["dtend"] or "").strip()
            if rs and re_ and self._norm_dt_key(rs) < e_key and self._norm_dt_key(re_) > s_key:
                conflicts.append(
                    {
                        "event_id": eid,
                        "summary": str(r["summary"] or ""),
                        "dtstart": rs,
                        "dtend": re_,
                        "location": str(r["location"] or ""),
                    }
                )
        return conflicts

    def set_voting_options(self, msg_id: int, options: list[str]) -> list[str]:
        """Attach Outlook 16 Voting Buttons (e.g. ['Approve', 'Reject', 'Needs Revision']) to a message."""
        clean = [str(o).strip() for o in options if str(o).strip()]
        self.conn.execute(
            "INSERT OR REPLACE INTO voting_options(msg_id, options_json) VALUES (?, ?)",
            (int(msg_id), json.dumps(clean, ensure_ascii=False)),
        )
        self.conn.commit()
        return clean

    def cast_voting_response(self, msg_id: int, voter_email: str, choice: str) -> dict[str, Any]:
        """Record a recipient's Voting Button selection on a message."""
        row = self.conn.execute("SELECT options_json FROM voting_options WHERE msg_id = ?", (int(msg_id),)).fetchone()
        allowed = json.loads(str(row["options_json"])) if row else []
        ch = str(choice or "").strip()
        if allowed and ch not in allowed:
            raise ValueError(f"Lựa chọn bình chọn {ch!r} không nằm trong danh sách {allowed}.")
        now_s = _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S")
        email = str(voter_email or "").strip().lower()
        self.conn.execute(
            "INSERT OR REPLACE INTO voting_responses(msg_id, voter_email, choice, voted_at) VALUES (?, ?, ?, ?)",
            (int(msg_id), email, ch, now_s),
        )
        self.conn.commit()
        return {"msg_id": int(msg_id), "voter_email": email, "choice": ch, "voted_at": now_s}

    def tally_voting_responses(self, msg_id: int) -> dict[str, Any]:
        """Tally Outlook 16 Voting Button responses by option."""
        row = self.conn.execute("SELECT options_json FROM voting_options WHERE msg_id = ?", (int(msg_id),)).fetchone()
        options = json.loads(str(row["options_json"])) if row else []
        tally: dict[str, int] = {o: 0 for o in options}
        votes: list[dict[str, str]] = []
        for r in self.conn.execute(
            "SELECT voter_email, choice, voted_at FROM voting_responses WHERE msg_id = ? ORDER BY voter_email",
            (int(msg_id),),
        ).fetchall():
            ch = str(r["choice"])
            tally[ch] = tally.get(ch, 0) + 1
            votes.append({"voter_email": str(r["voter_email"]), "choice": ch, "voted_at": str(r["voted_at"] or "")})
        return {"msg_id": int(msg_id), "options": options, "tally": tally, "total_votes": len(votes), "votes": votes}

    def add_view_formatting_rule(
        self,
        name: str,
        field: str,
        contains_value: str,
        *,
        font_color: str = "#B91C1C",
        bold: bool = True,
        italic: bool = False,
    ) -> dict[str, Any]:
        """Create an Outlook 16 Conditional Formatting view rule highlighting matching mail rows."""
        fld = str(field or "subject").strip().lower()
        if fld not in ("subject", "sender", "body", "category", "importance"):
            fld = "subject"
        self.conn.execute(
            "INSERT OR REPLACE INTO view_formatting_rules(name, field, contains_value, font_color, bold, italic) VALUES (?, ?, ?, ?, ?, ?)",
            (str(name).strip(), fld, str(contains_value or "").strip(), str(font_color or "#B91C1C").strip(), 1 if bold else 0, 1 if italic else 0),
        )
        self.conn.commit()
        return {
            "name": str(name).strip(),
            "field": fld,
            "contains_value": str(contains_value or "").strip(),
            "font_color": str(font_color or "#B91C1C").strip(),
            "bold": bool(bold),
            "italic": bool(italic),
        }

    def list_view_formatting_rules(self) -> list[dict[str, Any]]:
        rows = self.conn.execute(
            "SELECT name, field, contains_value, font_color, bold, italic FROM view_formatting_rules ORDER BY id ASC"
        ).fetchall()
        return [
            {
                "name": str(r["name"]),
                "field": str(r["field"]),
                "contains_value": str(r["contains_value"]),
                "font_color": str(r["font_color"]),
                "bold": bool(r["bold"]),
                "italic": bool(r["italic"]),
            }
            for r in rows
        ]

    def evaluate_message_style(self, message: dict[str, Any]) -> dict[str, Any]:
        """Evaluate Outlook 16 Conditional Formatting rules against a message row and return first matching style."""
        for rule in self.list_view_formatting_rules():
            hay = str(message.get(rule["field"]) or "").lower()
            needle = rule["contains_value"].lower()
            if needle and needle in hay:
                return {
                    "matched_rule": rule["name"],
                    "font_color": rule["font_color"],
                    "bold": rule["bold"],
                    "italic": rule["italic"],
                }
        return {"matched_rule": "", "font_color": "", "bold": False, "italic": False}

    # ── Round 26 Outlook 16 Parity: Retention Policies, Focused Overrides, Delegates & Ignore Thread ──

    def set_retention_policy(
        self,
        folder: str,
        max_age_days: int = 90,
        *,
        action: str = "archive",
        target_folder: str = "Archive",
        enabled: bool = True,
    ) -> dict[str, Any]:
        """Configure Outlook 16 per-folder Retention & Auto-Archive policy (archive/delete/flag)."""
        fld = str(folder or "Inbox").strip() or "Inbox"
        days = max(1, int(max_age_days))
        act = str(action or "archive").strip().lower()
        if act not in ("archive", "delete", "flag"):
            act = "archive"
        tgt = str(target_folder or ("Trash" if act == "delete" else "Archive")).strip()
        self.conn.execute(
            "INSERT OR REPLACE INTO retention_policies(folder, max_age_days, action, target_folder, enabled) VALUES (?, ?, ?, ?, ?)",
            (fld, days, act, tgt, 1 if enabled else 0),
        )
        self.conn.commit()
        return {"folder": fld, "max_age_days": days, "action": act, "target_folder": tgt, "enabled": bool(enabled)}

    def list_retention_policies(self) -> list[dict[str, Any]]:
        rows = self.conn.execute(
            "SELECT folder, max_age_days, action, target_folder, enabled FROM retention_policies ORDER BY folder ASC"
        ).fetchall()
        return [
            {
                "folder": str(r["folder"]),
                "max_age_days": int(r["max_age_days"]),
                "action": str(r["action"]),
                "target_folder": str(r["target_folder"]),
                "enabled": bool(r["enabled"]),
            }
            for r in rows
        ]

    def run_retention_sweep(self, *, now_iso: str | None = None, dry_run: bool = False) -> dict[str, Any]:
        """Evaluate all enabled Retention Policies and archive/delete/flag expired messages."""
        now_dt = (
            _dt.datetime.fromisoformat(str(now_iso).strip()[:19])
            if now_iso
            else _dt.datetime.now()
        )
        affected: list[dict[str, Any]] = []
        for pol in self.list_retention_policies():
            if not pol["enabled"]:
                continue
            cutoff = (now_dt - _dt.timedelta(days=int(pol["max_age_days"]))).strftime("%Y-%m-%d")
            rows = self.conn.execute(
                "SELECT id, subject, sent_at FROM messages WHERE folder = ? AND sent_at != '' AND substr(sent_at, 1, 10) <= ?",
                (pol["folder"], cutoff),
            ).fetchall()
            for r in rows:
                mid = int(r["id"])
                affected.append(
                    {
                        "msg_id": mid,
                        "subject": str(r["subject"]),
                        "folder": pol["folder"],
                        "action": pol["action"],
                        "target_folder": pol["target_folder"],
                    }
                )
                if not dry_run:
                    if pol["action"] == "archive":
                        self.conn.execute("UPDATE messages SET folder = ? WHERE id = ?", (pol["target_folder"], mid))
                    elif pol["action"] == "delete":
                        self.conn.execute("UPDATE messages SET folder = 'Trash' WHERE id = ?", (mid,))
                    elif pol["action"] == "flag":
                        self.conn.execute("UPDATE messages SET flagged = 1 WHERE id = ?", (mid,))
        if not dry_run and affected:
            self.conn.commit()
        return {"dry_run": bool(dry_run), "affected_count": len(affected), "items": affected}

    def set_sender_focus_override(self, sender_pattern: str, bucket: str = "focused") -> dict[str, str]:
        """Always route messages from a sender email or @domain into Outlook Focused or Other bucket."""
        pat = str(sender_pattern or "").strip().lower()
        if not pat:
            raise ValueError("sender_pattern cannot be empty")
        bkt = "other" if str(bucket or "").strip().lower() == "other" else "focused"
        self.conn.execute(
            "INSERT OR REPLACE INTO sender_focus_overrides(sender_pattern, bucket) VALUES (?, ?)",
            (pat, bkt),
        )
        self.conn.commit()
        return {"sender_pattern": pat, "bucket": bkt}

    def list_sender_focus_overrides(self) -> list[dict[str, str]]:
        rows = self.conn.execute(
            "SELECT sender_pattern, bucket FROM sender_focus_overrides ORDER BY sender_pattern ASC"
        ).fetchall()
        return [{"sender_pattern": str(r["sender_pattern"]), "bucket": str(r["bucket"])} for r in rows]

    def classify_message_focus(self, message: dict[str, Any]) -> str:
        """Classify a message as 'focused' or 'other' honoring explicit sender overrides before heuristics."""
        sender = str(message.get("sender") or "").strip().lower()
        overrides = self.list_sender_focus_overrides()
        for ov in overrides:
            pat = ov["sender_pattern"]
            if pat == sender or (pat.startswith("@") and sender.endswith(pat)) or (pat in sender):
                return ov["bucket"]
        subj = str(message.get("subject") or "").lower()
        if any(k in sender for k in ("noreply", "no-reply", "newsletter", "promo", "digest")) or any(
            k in subj for k in ("unsubscribe", "newsletter", "promotion", "sale")
        ):
            return "other"
        return "focused"

    def set_mailbox_delegate(
        self,
        delegate_email: str,
        *,
        inbox_perm: str = "none",
        calendar_perm: str = "editor",
        tasks_perm: str = "none",
        contacts_perm: str = "none",
        can_see_private: bool = False,
    ) -> dict[str, Any]:
        """Configure Outlook 16 Delegate Access permissions (none/reviewer/author/editor) per folder."""
        valid = {"none", "reviewer", "author", "editor"}
        email = str(delegate_email or "").strip().lower()
        if not email:
            raise ValueError("delegate_email cannot be empty")
        perms = {
            "inbox_perm": str(inbox_perm).lower() if str(inbox_perm).lower() in valid else "none",
            "calendar_perm": str(calendar_perm).lower() if str(calendar_perm).lower() in valid else "none",
            "tasks_perm": str(tasks_perm).lower() if str(tasks_perm).lower() in valid else "none",
            "contacts_perm": str(contacts_perm).lower() if str(contacts_perm).lower() in valid else "none",
        }
        self.conn.execute(
            "INSERT OR REPLACE INTO mailbox_delegates(delegate_email, inbox_perm, calendar_perm, tasks_perm, contacts_perm, can_see_private) "
            "VALUES (?, ?, ?, ?, ?, ?)",
            (email, perms["inbox_perm"], perms["calendar_perm"], perms["tasks_perm"], perms["contacts_perm"], 1 if can_see_private else 0),
        )
        self.conn.commit()
        return {"delegate_email": email, **perms, "can_see_private": bool(can_see_private)}

    def list_mailbox_delegates(self) -> list[dict[str, Any]]:
        rows = self.conn.execute(
            "SELECT delegate_email, inbox_perm, calendar_perm, tasks_perm, contacts_perm, can_see_private FROM mailbox_delegates ORDER BY delegate_email"
        ).fetchall()
        return [
            {
                "delegate_email": str(r["delegate_email"]),
                "inbox_perm": str(r["inbox_perm"]),
                "calendar_perm": str(r["calendar_perm"]),
                "tasks_perm": str(r["tasks_perm"]),
                "contacts_perm": str(r["contacts_perm"]),
                "can_see_private": bool(r["can_see_private"]),
            }
            for r in rows
        ]

    def remove_mailbox_delegate(self, delegate_email: str) -> bool:
        cur = self.conn.execute(
            "DELETE FROM mailbox_delegates WHERE delegate_email = ?",
            (str(delegate_email or "").strip().lower(),),
        )
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def check_delegate_permission(self, delegate_email: str, folder: str, required_level: str = "reviewer") -> bool:
        """Check whether ``delegate_email`` holds at least ``required_level`` permission on ``folder``."""
        rank = {"none": 0, "reviewer": 1, "author": 2, "editor": 3}
        col_map = {"inbox": "inbox_perm", "calendar": "calendar_perm", "tasks": "tasks_perm", "contacts": "contacts_perm"}
        col = col_map.get(str(folder or "").strip().lower())
        if not col:
            return False
        row = self.conn.execute(
            f"SELECT {col} FROM mailbox_delegates WHERE delegate_email = ?",
            (str(delegate_email or "").strip().lower(),),
        ).fetchone()
        if row is None:
            return False
        return rank.get(str(row[col]), 0) >= rank.get(str(required_level or "reviewer").lower(), 1)

    def ignore_conversation_thread(self, subject: str, *, move_existing: bool = True) -> dict[str, Any]:
        """Outlook 16 Ignore Conversation: mute thread key and move existing messages in thread to Trash."""
        key = self.normalize_subject(subject).lower()
        if not key:
            return {"thread_key": "", "moved_count": 0}
        now_s = _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S")
        self.conn.execute(
            "INSERT OR REPLACE INTO ignored_threads(thread_key, ignored_at) VALUES (?, ?)",
            (key, now_s),
        )
        moved = 0
        if move_existing:
            rows = self.conn.execute("SELECT id, subject FROM messages WHERE folder != 'Trash'").fetchall()
            for r in rows:
                if self.normalize_subject(str(r["subject"])).lower() == key:
                    self.conn.execute("UPDATE messages SET folder = 'Trash' WHERE id = ?", (int(r["id"]),))
                    moved += 1
        self.conn.commit()
        return {"thread_key": key, "moved_count": moved}

    def unignore_conversation_thread(self, subject: str) -> bool:
        key = self.normalize_subject(subject).lower()
        cur = self.conn.execute("DELETE FROM ignored_threads WHERE thread_key = ?", (key,))
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def list_ignored_threads(self) -> list[str]:
        rows = self.conn.execute("SELECT thread_key FROM ignored_threads ORDER BY ignored_at DESC").fetchall()
        return [str(r["thread_key"]) for r in rows]

    def route_ignored_incoming(self, subject: str, sender: str, recipients: str, body: str) -> dict[str, Any]:
        """Deliver an incoming message, automatically routing muted conversation threads straight to Trash."""
        key = self.normalize_subject(subject).lower()
        is_ignored = self.conn.execute("SELECT 1 FROM ignored_threads WHERE thread_key = ?", (key,)).fetchone() is not None
        folder = "Trash" if is_ignored else "Inbox"
        mid = self.add_message(
            folder=folder,
            subject=subject,
            sender=sender,
            recipients=recipients,
            body=body,
            is_read=is_ignored,
        )
        return {"msg_id": mid, "folder": folder, "ignored": is_ignored}

    # ── Round 27 Outlook 16 Parity: Email Templates (.oft), Quick Parts & Mailbox Cleanup Analyzer ──

    def save_email_template(
        self,
        name: str,
        subject: str,
        body: str,
        *,
        default_to: str = "",
        category: str = "",
    ) -> dict[str, str]:
        """Save or update a reusable Outlook-style email template supporting {{placeholder}} substitution."""
        nm = str(name or "").strip()
        if not nm:
            raise ValueError("Template name cannot be empty")
        self.conn.execute(
            "INSERT OR REPLACE INTO email_templates(name, subject, body, default_to, category) VALUES (?, ?, ?, ?, ?)",
            (nm, str(subject or ""), str(body or ""), str(default_to or "").strip(), str(category or "").strip()),
        )
        self.conn.commit()
        return {
            "name": nm,
            "subject": str(subject or ""),
            "body": str(body or ""),
            "default_to": str(default_to or "").strip(),
            "category": str(category or "").strip(),
        }

    def list_email_templates(self) -> list[dict[str, str]]:
        rows = self.conn.execute(
            "SELECT name, subject, body, default_to, category FROM email_templates ORDER BY name ASC"
        ).fetchall()
        return [
            {
                "name": str(r["name"]),
                "subject": str(r["subject"]),
                "body": str(r["body"]),
                "default_to": str(r["default_to"]),
                "category": str(r["category"]),
            }
            for r in rows
        ]

    def render_email_template(self, name: str, variables: dict[str, Any] | None = None) -> dict[str, str]:
        """Render a saved email template by replacing {{key}} placeholders in subject, body and default_to."""
        row = self.conn.execute(
            "SELECT subject, body, default_to, category FROM email_templates WHERE name = ?",
            (str(name or "").strip(),),
        ).fetchone()
        if row is None:
            raise ValueError(f"Unknown email template: {name}")
        subj = str(row["subject"])
        body = str(row["body"])
        to_v = str(row["default_to"])
        for k, v in (variables or {}).items():
            tok = f"{{{{{k}}}}}"
            subj = subj.replace(tok, str(v))
            body = body.replace(tok, str(v))
            to_v = to_v.replace(tok, str(v))
        return {"name": str(name).strip(), "subject": subj, "body": body, "to": to_v, "category": str(row["category"])}

    def delete_email_template(self, name: str) -> bool:
        cur = self.conn.execute("DELETE FROM email_templates WHERE name = ?", (str(name or "").strip(),))
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def save_quick_part(self, name: str, content: str, *, category: str = "General") -> dict[str, str]:
        """Save a reusable Outlook Quick Part text snippet."""
        nm = str(name or "").strip()
        if not nm:
            raise ValueError("Quick Part name cannot be empty")
        cat = str(category or "General").strip() or "General"
        self.conn.execute(
            "INSERT OR REPLACE INTO quick_parts(name, content, category) VALUES (?, ?, ?)",
            (nm, str(content or ""), cat),
        )
        self.conn.commit()
        return {"name": nm, "content": str(content or ""), "category": cat}

    def list_quick_parts(self, category: str | None = None) -> list[dict[str, str]]:
        if category is not None and str(category).strip():
            rows = self.conn.execute(
                "SELECT name, content, category FROM quick_parts WHERE category = ? ORDER BY name ASC",
                (str(category).strip(),),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT name, content, category FROM quick_parts ORDER BY category ASC, name ASC"
            ).fetchall()
        return [{"name": str(r["name"]), "content": str(r["content"]), "category": str(r["category"])} for r in rows]

    def delete_quick_part(self, name: str) -> bool:
        cur = self.conn.execute("DELETE FROM quick_parts WHERE name = ?", (str(name or "").strip(),))
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def audit_mailbox_storage(self) -> dict[str, Any]:
        """Outlook 16 Mailbox Cleanup: compute per-folder message counts and payload/attachment byte totals."""
        rows = self.conn.execute(
            "SELECT folder, COUNT(*) AS cnt, "
            "SUM(LENGTH(CAST(subject AS BLOB)) + LENGTH(CAST(body AS BLOB)) + LENGTH(CAST(attachments_json AS BLOB))) AS sz "
            "FROM messages GROUP BY folder ORDER BY sz DESC"
        ).fetchall()
        folders = [
            {"folder": str(r["folder"]), "count": int(r["cnt"]), "bytes": int(r["sz"] or 0)}
            for r in rows
        ]
        return {
            "total_messages": sum(f["count"] for f in folders),
            "total_bytes": sum(f["bytes"] for f in folders),
            "folders": folders,
        }

    def find_large_messages(self, *, min_bytes: int = 10240) -> list[dict[str, Any]]:
        """Find messages whose subject + body + attachment payload meets or exceeds ``min_bytes``."""
        thresh = max(1, int(min_bytes))
        rows = self.conn.execute(
            "SELECT id, folder, subject, sender, sent_at, "
            "(LENGTH(CAST(subject AS BLOB)) + LENGTH(CAST(body AS BLOB)) + LENGTH(CAST(attachments_json AS BLOB))) AS sz "
            "FROM messages "
            "WHERE (LENGTH(CAST(subject AS BLOB)) + LENGTH(CAST(body AS BLOB)) + LENGTH(CAST(attachments_json AS BLOB))) >= ? "
            "ORDER BY sz DESC",
            (thresh,),
        ).fetchall()
        return [
            {
                "id": int(r["id"]),
                "folder": str(r["folder"]),
                "subject": str(r["subject"]),
                "sender": str(r["sender"]),
                "sent_at": str(r["sent_at"]),
                "bytes": int(r["sz"] or 0),
            }
            for r in rows
        ]

    def purge_old_trash(self, *, older_than_days: int = 30, now_iso: str | None = None) -> dict[str, Any]:
        """Permanently delete messages in Trash older than ``older_than_days`` and report reclaimed bytes."""
        now_dt = _dt.datetime.fromisoformat(now_iso) if now_iso else _dt.datetime.now()
        cutoff = now_dt - _dt.timedelta(days=max(0, int(older_than_days)))
        rows = self.conn.execute(
            "SELECT id, sent_at, (LENGTH(CAST(subject AS BLOB)) + LENGTH(CAST(body AS BLOB)) + LENGTH(CAST(attachments_json AS BLOB))) AS sz "
            "FROM messages WHERE folder = 'Trash'"
        ).fetchall()
        purged_ids: list[int] = []
        reclaimed = 0
        for r in rows:
            raw_dt = str(r["sent_at"] or "").strip()
            if not raw_dt:
                continue
            try:
                msg_dt = _dt.datetime.fromisoformat(raw_dt.replace("Z", "+00:00")).replace(tzinfo=None)
            except Exception:
                continue
            if msg_dt <= cutoff:
                purged_ids.append(int(r["id"]))
                reclaimed += int(r["sz"] or 0)
        for mid in purged_ids:
            self.conn.execute("DELETE FROM messages WHERE id = ?", (mid,))
        if purged_ids:
            self.conn.commit()
        return {"purged_count": len(purged_ids), "reclaimed_bytes": reclaimed, "purged_ids": purged_ids}

    # ── Round 28 Outlook Pro Parity: Contact Groups, SLA Analytics, Signature Routing & Meeting Free-Slot Finder ──

    def _ensure_r28_tables(self) -> None:
        self.conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS contact_groups (
                name TEXT PRIMARY KEY,
                description TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL DEFAULT (datetime('now'))
            );
            CREATE TABLE IF NOT EXISTS contact_group_members (
                group_name TEXT NOT NULL,
                member_email TEXT NOT NULL,
                display_name TEXT NOT NULL DEFAULT '',
                PRIMARY KEY (group_name, member_email)
            );
            CREATE TABLE IF NOT EXISTS signature_routing_rules (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                scope TEXT NOT NULL,
                domain_pattern TEXT NOT NULL DEFAULT '',
                signature_name TEXT NOT NULL,
                priority INTEGER NOT NULL DEFAULT 10
            );
            """
        )
        self.conn.commit()

    def create_contact_group(self, name: str, description: str = "", members: list[str] | None = None) -> dict[str, Any]:
        """Create or update an Outlook Contact Distribution List / Contact Group."""
        self._ensure_r28_tables()
        gn = str(name).strip()
        if not gn:
            raise ValueError("Contact group name is required")
        self.conn.execute(
            "INSERT OR REPLACE INTO contact_groups(name, description) VALUES (?, ?)",
            (gn, str(description or "").strip()),
        )
        for em in (members or []):
            clean = str(em).strip().lower()
            if clean:
                self.conn.execute(
                    "INSERT OR REPLACE INTO contact_group_members(group_name, member_email, display_name) VALUES (?,?,?)",
                    (gn, clean, ""),
                )
        self.conn.commit()
        return {"name": gn, "description": str(description or "").strip(), "members": self.expand_contact_group_recipients(gn)}

    def add_contact_group_member(self, group_name: str, email: str, display_name: str = "") -> bool:
        self._ensure_r28_tables()
        gn = str(group_name).strip()
        em = str(email).strip().lower()
        if not gn or not em:
            return False
        self.conn.execute("INSERT OR IGNORE INTO contact_groups(name) VALUES (?)", (gn,))
        self.conn.execute(
            "INSERT OR REPLACE INTO contact_group_members(group_name, member_email, display_name) VALUES (?,?,?)",
            (gn, em, str(display_name or "").strip()),
        )
        self.conn.commit()
        return True

    def list_contact_groups(self) -> list[dict[str, Any]]:
        self._ensure_r28_tables()
        rows = self.conn.execute("SELECT name, description FROM contact_groups ORDER BY name").fetchall()
        out: list[dict[str, Any]] = []
        for r in rows:
            gn = str(r["name"])
            out.append({"name": gn, "description": str(r["description"]), "members": self.expand_contact_group_recipients(gn)})
        return out

    def expand_contact_group_recipients(self, group_name: str) -> list[str]:
        """Expand a Contact Group into a deduplicated, sorted list of recipient emails."""
        self._ensure_r28_tables()
        rows = self.conn.execute(
            "SELECT member_email FROM contact_group_members WHERE group_name = ? ORDER BY member_email",
            (str(group_name).strip(),),
        ).fetchall()
        return [str(r["member_email"]) for r in rows]

    def delete_contact_group(self, group_name: str) -> bool:
        self._ensure_r28_tables()
        gn = str(group_name).strip()
        self.conn.execute("DELETE FROM contact_group_members WHERE group_name = ?", (gn,))
        cur = self.conn.execute("DELETE FROM contact_groups WHERE name = ?", (gn,))
        self.conn.commit()
        return cur.rowcount > 0

    def analyze_response_sla(
        self,
        *,
        sla_hours: float = 24.0,
        self_email: str = "",
        now_iso: str | None = None,
    ) -> dict[str, Any]:
        """Analyze thread reply latency, sender volume, and unanswered messages exceeding SLA hours."""
        from datetime import datetime as _dt, timezone as _tz

        now = _dt.fromisoformat(now_iso.replace("Z", "+00:00")) if now_iso else _dt.now(_tz.utc)
        if now.tzinfo is None:
            now = now.replace(tzinfo=_tz.utc)
        me = str(self_email or "").strip().lower()
        rows = self.conn.execute(
            "SELECT id, folder, subject, sender, recipients, sent_at FROM messages ORDER BY sent_at ASC, id ASC"
        ).fetchall()
        by_thread: dict[str, list[dict[str, Any]]] = {}
        sender_volume: dict[str, int] = {}
        for r in rows:
            ts_raw = str(r["sent_at"] or "").strip()
            try:
                dt = _dt.fromisoformat(ts_raw.replace("Z", "+00:00"))
                if dt.tzinfo is None:
                    dt = dt.replace(tzinfo=_tz.utc)
            except Exception:
                dt = now
            snd = str(r["sender"] or "").strip().lower()
            sender_volume[snd] = sender_volume.get(snd, 0) + 1
            tk = self.normalize_subject(str(r["subject"] or "")).lower()
            by_thread.setdefault(tk, []).append(
                {
                    "id": int(r["id"]),
                    "folder": str(r["folder"]),
                    "subject": str(r["subject"]),
                    "sender": snd,
                    "dt": dt,
                    "is_outbound": (str(r["folder"]).lower() in ("sent", "đã gửi")) or (bool(me) and snd == me),
                }
            )
        latencies_h: list[float] = []
        overdue_unanswered: list[dict[str, Any]] = []
        for tk, msgs in by_thread.items():
            msgs.sort(key=lambda m: m["dt"])
            first_in = next((m for m in msgs if not m["is_outbound"]), None)
            if first_in is None:
                continue
            first_reply = next((m for m in msgs if m["is_outbound"] and m["dt"] >= first_in["dt"]), None)
            if first_reply is not None:
                lat_h = max(0.0, (first_reply["dt"] - first_in["dt"]).total_seconds() / 3600.0)
                latencies_h.append(lat_h)
            else:
                age_h = max(0.0, (now - first_in["dt"]).total_seconds() / 3600.0)
                if age_h >= float(sla_hours):
                    overdue_unanswered.append(
                        {
                            "msg_id": first_in["id"],
                            "subject": first_in["subject"],
                            "sender": first_in["sender"],
                            "wait_hours": round(age_h, 2),
                        }
                    )
        avg_lat = round(sum(latencies_h) / len(latencies_h), 2) if latencies_h else 0.0
        return {
            "threads_analyzed": len(by_thread),
            "replied_threads": len(latencies_h),
            "avg_reply_hours": avg_lat,
            "sla_hours": float(sla_hours),
            "overdue_count": len(overdue_unanswered),
            "overdue_unanswered": overdue_unanswered,
            "sender_volume": sender_volume,
        }

    def set_signature_routing_rule(
        self,
        *,
        scope: str,
        signature_name: str,
        domain_pattern: str = "",
        priority: int = 10,
    ) -> dict[str, Any]:
        """Route email signatures automatically by recipient domain, internal, or external scope."""
        self._ensure_r28_tables()
        sc = str(scope).strip().lower()
        if sc not in ("domain", "internal", "external", "default"):
            sc = "domain"
        dom = str(domain_pattern or "").strip().lower().lstrip("@")
        sig = str(signature_name).strip()
        if not sig:
            raise ValueError("signature_name is required")
        cur = self.conn.execute(
            "INSERT INTO signature_routing_rules(scope, domain_pattern, signature_name, priority) VALUES (?,?,?,?)",
            (sc, dom, sig, int(priority)),
        )
        self.conn.commit()
        return {"id": int(cur.lastrowid or 0), "scope": sc, "domain_pattern": dom, "signature_name": sig, "priority": int(priority)}

    def list_signature_routing_rules(self) -> list[dict[str, Any]]:
        self._ensure_r28_tables()
        rows = self.conn.execute(
            "SELECT id, scope, domain_pattern, signature_name, priority FROM signature_routing_rules ORDER BY priority ASC, id ASC"
        ).fetchall()
        return [dict(r) for r in rows]

    def resolve_signature_for_recipient(self, recipient_email: str, *, internal_domain: str = "hms.vn") -> dict[str, Any]:
        """Select the highest-priority matching signature for a recipient address."""
        self._ensure_r28_tables()
        rec = str(recipient_email or "").strip().lower()
        rcpt_dom = rec.split("@", 1)[1] if "@" in rec else ""
        int_dom = str(internal_domain or "").strip().lower().lstrip("@")
        is_internal = bool(rcpt_dom and int_dom and (rcpt_dom == int_dom or rcpt_dom.endswith("." + int_dom)))
        sigs = {str(s["name"]): str(s["body_text"]) for s in self.list_signatures()}
        for rule in self.list_signature_routing_rules():
            sc = str(rule["scope"])
            pat = str(rule["domain_pattern"])
            matched = (
                (sc == "domain" and pat and (rcpt_dom == pat or rcpt_dom.endswith("." + pat)))
                or (sc == "internal" and is_internal)
                or (sc == "external" and not is_internal)
                or (sc == "default")
            )
            if matched:
                sn = str(rule["signature_name"])
                return {"matched_rule_id": int(rule["id"]), "scope": sc, "signature_name": sn, "body_text": sigs.get(sn, "")}
        default_sig = self.get_default_signature()
        return {"matched_rule_id": 0, "scope": "fallback", "signature_name": default_sig.get("name", "") if isinstance(default_sig, dict) else "", "body_text": default_sig.get("body_text", "") if isinstance(default_sig, dict) else str(default_sig or "")}

    def find_available_meeting_slots(
        self,
        *,
        start_date: str,
        end_date: str,
        duration_minutes: int = 30,
        work_start_hour: int = 9,
        work_end_hour: int = 17,
    ) -> list[dict[str, Any]]:
        """Outlook Scheduling Assistant: find all conflict-free meeting windows within working hours."""
        from datetime import date as _date, datetime as _dt, time as _time, timedelta as _td

        d0 = _date.fromisoformat(str(start_date).strip()[:10])
        d1 = _date.fromisoformat(str(end_date).strip()[:10])
        dur = _td(minutes=max(10, int(duration_minutes)))
        events = self._busy_events(d0, d1)
        busy: list[tuple[_dt, _dt]] = []
        for ev in events:
            try:
                s = _dt.fromisoformat(str(ev.get("dtstart") or "").replace("Z", ""))
                e_raw = str(ev.get("dtend") or "").strip()
                e = _dt.fromisoformat(e_raw.replace("Z", "")) if e_raw else (s + _td(minutes=30))
                if e > s:
                    busy.append((s.replace(tzinfo=None), e.replace(tzinfo=None)))
            except Exception:
                continue
        busy.sort(key=lambda x: x[0])
        slots: list[dict[str, Any]] = []
        cur_day = d0
        while cur_day <= d1:
            day_start = _dt.combine(cur_day, _time(hour=max(0, min(23, int(work_start_hour))), minute=0))
            day_end = _dt.combine(cur_day, _time(hour=max(1, min(23, int(work_end_hour))), minute=0))
            day_busy = [(max(day_start, s), min(day_end, e)) for s, e in busy if e > day_start and s < day_end]
            # Merge overlapping intervals
            merged: list[tuple[_dt, _dt]] = []
            for s, e in sorted(day_busy):
                if merged and s <= merged[-1][1]:
                    merged[-1] = (merged[-1][0], max(merged[-1][1], e))
                else:
                    merged.append((s, e))
            cursor = day_start
            for s, e in merged:
                if s - cursor >= dur:
                    slots.append(
                        {
                            "date": cur_day.isoformat(),
                            "start": cursor.isoformat(timespec="minutes"),
                            "end": s.isoformat(timespec="minutes"),
                            "free_minutes": int((s - cursor).total_seconds() // 60),
                        }
                    )
                cursor = max(cursor, e)
            if day_end - cursor >= dur:
                slots.append(
                    {
                        "date": cur_day.isoformat(),
                        "start": cursor.isoformat(timespec="minutes"),
                        "end": day_end.isoformat(timespec="minutes"),
                        "free_minutes": int((day_end - cursor).total_seconds() // 60),
                    }
                )
            cur_day += _td(days=1)
        return slots

    # ── Round 29 Outlook Pro Parity: Thread Summarizer, SPF/DKIM/DMARC Phishing Audit, Recurring Tasks & Contact Timeline ──

    def _ensure_r29_tables(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS recurring_tasks (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                due_date TEXT NOT NULL,
                recurrence TEXT NOT NULL DEFAULT 'weekly',
                interval_n INTEGER NOT NULL DEFAULT 1,
                status TEXT NOT NULL DEFAULT 'open',
                completed_at TEXT NOT NULL DEFAULT '',
                parent_series_id INTEGER NOT NULL DEFAULT 0,
                occurrence_num INTEGER NOT NULL DEFAULT 1,
                notes TEXT NOT NULL DEFAULT ''
            )
            """
        )

    def summarize_conversation_thread(self, subject: str) -> dict[str, Any]:
        """Summarize an Outlook email thread: participants, timeline, open questions, and action items."""
        norm = lambda s: re.sub(r"^(?:\s*(?:re|fwd|fw)\s*:\s*)+", "", str(s or ""), flags=re.I).strip().lower()
        target_key = norm(subject)
        rows = self.conn.execute(
            "SELECT id, folder, subject, sender, recipients, sent_at, body FROM messages ORDER BY sent_at ASC, id ASC"
        ).fetchall()
        matched = [dict(r) for r in rows if norm(r["subject"]) == target_key]
        participants: list[str] = []
        seen_p: set[str] = set()
        questions: list[str] = []
        actions: list[str] = []
        act_rx = re.compile(r"\b(please|action|todo|deadline|confirm|approve|review|send|submit|vui lòng|cần|xác nhận|gửi)\b", re.I)
        for m in matched:
            for field in (m.get("sender"), m.get("recipients")):
                for part in str(field or "").split(","):
                    p_clean = part.strip()
                    if p_clean and p_clean.lower() not in seen_p:
                        seen_p.add(p_clean.lower())
                        participants.append(p_clean)
            for raw_line in str(m.get("body") or "").splitlines():
                ln = raw_line.strip()
                if not ln or ln.startswith(">"):
                    continue
                if "?" in ln:
                    questions.append(ln)
                if act_rx.search(ln):
                    actions.append(ln)
        first_at = str(matched[0].get("sent_at") or "") if matched else ""
        last_at = str(matched[-1].get("sent_at") or "") if matched else ""
        digest = (
            f"Thread '{matched[0]['subject']}' ({len(matched)} msg(s), {len(participants)} participant(s), "
            f"{len(actions)} action(s), {len(questions)} question(s))"
            if matched
            else f"No messages found for thread '{subject}'"
        )
        return {
            "subject_key": target_key,
            "message_count": len(matched),
            "participants": participants,
            "first_at": first_at,
            "last_at": last_at,
            "open_questions": questions,
            "action_items": actions,
            "digest": digest,
        }

    def inspect_message_authentication(self, raw_headers_or_eml: str, *, body_html: str = "") -> dict[str, Any]:
        """Audit SPF/DKIM/DMARC headers, From vs Return-Path alignment, punycode lookalikes, and mismatched HTML links."""
        raw = str(raw_headers_or_eml or "")
        # Unfold RFC 5322 folded headers
        unfolded = re.sub(r"\r?\n[ \t]+", " ", raw)
        hdrs: dict[str, list[str]] = {}
        for ln in unfolded.splitlines():
            if not ln.strip():
                break
            if ":" in ln:
                k, v = ln.split(":", 1)
                hdrs.setdefault(k.strip().lower(), []).append(v.strip())
        auth_res = " ".join(hdrs.get("authentication-results", []))
        rcvd_spf = " ".join(hdrs.get("received-spf", []))
        from_h = (hdrs.get("from") or [""])[0]
        rp_h = (hdrs.get("return-path") or [""])[0]
        reply_to = (hdrs.get("reply-to") or [""])[0]

        def _extract_verdict(blob: str, key: str) -> str:
            m = re.search(rf"\b{key}\s*=\s*(pass|fail|softfail|neutral|temperror|permerror|none)\b", blob, re.I)
            return m.group(1).lower() if m else "none"

        spf = _extract_verdict(auth_res, "spf")
        if spf == "none" and rcvd_spf:
            m_spf = re.match(r"^\s*(pass|fail|softfail|neutral|none)\b", rcvd_spf, re.I)
            if m_spf:
                spf = m_spf.group(1).lower()
        dkim = _extract_verdict(auth_res, "dkim")
        if dkim == "none" and hdrs.get("dkim-signature"):
            dkim = "present"
        dmarc = _extract_verdict(auth_res, "dmarc")

        def _dom(addr: str) -> str:
            m = re.search(r"@([A-Za-z0-9._-]+)", addr)
            return m.group(1).lower().rstrip(".") if m else ""

        from_dom = _dom(from_h)
        rp_dom = _dom(rp_h)
        rt_dom = _dom(reply_to)
        aligned = (not from_dom) or (not rp_dom) or (from_dom == rp_dom) or rp_dom.endswith("." + from_dom)

        puny_domains = sorted(set(re.findall(r"\bxn--[a-z0-9-]+\.[a-z0-9.-]+\b", raw + " " + body_html, re.I)))
        mismatched_links: list[dict[str, str]] = []
        for m in re.finditer(r'<a[^>]+href=["\']([^"\']+)["\'][^>]*>(.*?)</a>', body_html, re.I | re.S):
            href = m.group(1).strip()
            disp = re.sub(r"<[^>]+>", "", m.group(2)).strip()
            mh = re.search(r"https?://([^/:\s]+)", href, re.I)
            md = re.search(r"https?://([^/:\s]+)", disp, re.I)
            if mh and md and mh.group(1).lower() != md.group(1).lower():
                mismatched_links.append({"href_host": mh.group(1).lower(), "display_host": md.group(1).lower(), "href": href})

        risk = 0
        flags: list[str] = []
        if spf in ("fail", "softfail"):
            risk += 30
            flags.append(f"spf_{spf}")
        if dkim == "fail":
            risk += 30
            flags.append("dkim_fail")
        if dmarc == "fail":
            risk += 30
            flags.append("dmarc_fail")
        if not aligned:
            risk += 20
            flags.append("return_path_mismatch")
        if rt_dom and from_dom and rt_dom != from_dom:
            risk += 10
            flags.append("reply_to_mismatch")
        if puny_domains:
            risk += 25
            flags.append("punycode_lookalike")
        if mismatched_links:
            risk += 30
            flags.append("mismatched_anchor_url")
        risk = min(100, risk)
        level = "high" if risk >= 50 else ("medium" if risk >= 20 else "low")
        return {
            "spf": spf,
            "dkim": dkim,
            "dmarc": dmarc,
            "from_domain": from_dom,
            "return_path_domain": rp_dom,
            "from_return_path_aligned": aligned,
            "punycode_domains": puny_domains,
            "mismatched_links": mismatched_links,
            "flags": flags,
            "risk_score": risk,
            "risk_level": level,
        }

    def add_recurring_task(
        self,
        title: str,
        due_date: str,
        recurrence: str = "weekly",
        *,
        interval_n: int = 1,
        notes: str = "",
    ) -> dict[str, Any]:
        """Create an Outlook-style recurring task (daily/weekly/monthly/yearly)."""
        self._ensure_r29_tables()
        rec = str(recurrence or "weekly").strip().lower()
        if rec not in ("daily", "weekly", "monthly", "yearly"):
            rec = "weekly"
        iv = max(1, int(interval_n))
        cur = self.conn.execute(
            "INSERT INTO recurring_tasks(title, due_date, recurrence, interval_n, status, occurrence_num, notes) "
            "VALUES (?, ?, ?, ?, 'open', 1, ?)",
            (str(title).strip(), str(due_date).strip()[:10], rec, iv, str(notes or "")),
        )
        tid = int(cur.lastrowid)
        self.conn.execute("UPDATE recurring_tasks SET parent_series_id=? WHERE id=?", (tid, tid))
        self.conn.commit()
        row = self.conn.execute("SELECT * FROM recurring_tasks WHERE id=?", (tid,)).fetchone()
        return dict(row)

    def complete_recurring_task_spawn_next(self, task_id: int) -> dict[str, Any]:
        """Complete a recurring task occurrence and automatically spawn the next scheduled occurrence."""
        import calendar as _cal
        from datetime import date as _date, datetime as _dt, timedelta as _td

        self._ensure_r29_tables()
        row = self.conn.execute("SELECT * FROM recurring_tasks WHERE id=?", (int(task_id),)).fetchone()
        if not row:
            raise ValueError(f"Recurring task #{task_id} not found")
        rec = dict(row)
        d0 = _date.fromisoformat(str(rec["due_date"])[:10])
        mode = str(rec["recurrence"])
        iv = max(1, int(rec["interval_n"]))
        if mode == "daily":
            d_next = d0 + _td(days=iv)
        elif mode == "weekly":
            d_next = d0 + _td(days=7 * iv)
        elif mode == "monthly":
            tot_m = (d0.year * 12 + (d0.month - 1)) + iv
            ny, nm = tot_m // 12, (tot_m % 12) + 1
            nd = min(d0.day, _cal.monthrange(ny, nm)[1])
            d_next = _date(ny, nm, nd)
        else:
            ny = d0.year + iv
            nd = min(d0.day, _cal.monthrange(ny, d0.month)[1])
            d_next = _date(ny, d0.month, nd)
        now_iso = _dt.now().isoformat(timespec="seconds")
        self.conn.execute(
            "UPDATE recurring_tasks SET status='completed', completed_at=? WHERE id=?",
            (now_iso, int(task_id)),
        )
        series_id = int(rec["parent_series_id"] or rec["id"])
        next_occ = int(rec["occurrence_num"] or 1) + 1
        cur = self.conn.execute(
            "INSERT INTO recurring_tasks(title, due_date, recurrence, interval_n, status, parent_series_id, occurrence_num, notes) "
            "VALUES (?, ?, ?, ?, 'open', ?, ?, ?)",
            (rec["title"], d_next.isoformat(), mode, iv, series_id, next_occ, rec["notes"]),
        )
        next_id = int(cur.lastrowid)
        self.conn.commit()
        old_d = dict(self.conn.execute("SELECT * FROM recurring_tasks WHERE id=?", (int(task_id),)).fetchone())
        new_d = dict(self.conn.execute("SELECT * FROM recurring_tasks WHERE id=?", (next_id,)).fetchone())
        return {"completed_task": old_d, "next_task": new_d}

    def get_contact_interaction_timeline(self, email: str) -> dict[str, Any]:
        """Correlate contact card, all sent/received emails, and calendar events into a unified chronological timeline."""
        em = str(email or "").strip().lower()
        contact_row = self.conn.execute("SELECT * FROM contacts WHERE LOWER(email) = ? LIMIT 1", (em,)).fetchone()
        contact = dict(contact_row) if contact_row else None
        contact_name = str(contact.get("full_name") or contact.get("name") or "").strip().lower() if contact else ""
        timeline: list[dict[str, Any]] = []
        msg_cnt = 0
        for r in self.conn.execute(
            "SELECT id, folder, subject, sender, recipients, cc, sent_at FROM messages ORDER BY sent_at ASC, id ASC"
        ).fetchall():
            blob = f"{r['sender']} {r['recipients']} {r['cc']}".lower()
            if em and em in blob:
                direction = "received" if em in str(r["sender"] or "").lower() else "sent"
                timeline.append(
                    {
                        "kind": "email",
                        "direction": direction,
                        "timestamp": str(r["sent_at"] or ""),
                        "id": int(r["id"]),
                        "folder": str(r["folder"] or ""),
                        "summary": str(r["subject"] or ""),
                    }
                )
                msg_cnt += 1
        ev_cnt = 0
        for ev in self.list_events():
            ev_title = str(ev.get("summary") or ev.get("title") or "")
            blob = f"{ev_title} {ev.get('location', '')} {ev.get('description', '')} {ev.get('notes', '')} {ev.get('organizer', '')} {ev.get('attendees', '')}".lower()
            if (em and em in blob) or (contact_name and len(contact_name) >= 3 and contact_name in blob):
                timeline.append(
                    {
                        "kind": "event",
                        "direction": "meeting",
                        "timestamp": str(ev.get("dtstart") or ""),
                        "id": int(ev.get("id") or 0),
                        "folder": "Calendar",
                        "summary": ev_title,
                    }
                )
                ev_cnt += 1
        timeline.sort(key=lambda item: item["timestamp"])
        return {
            "email": em,
            "contact": contact,
            "message_count": msg_cnt,
            "event_count": ev_cnt,
            "timeline": timeline,
        }

    # ── Round 30 Outlook Pro Parity: RFC 5545 ICS Feed, RFC 6350 vCard Bundle, Inbox Digest & Bulk Cleanup ──

    def export_calendar_ics_feed(self, dest_ics: str | Path, *, calendar_name: str = "HMS-EMAIL") -> dict[str, Any]:
        """Export all calendar events into an RFC 5545 VCALENDAR/VEVENT/VALARM .ics feed file."""
        events = self.list_events()
        cal_name = str(calendar_name or "HMS-EMAIL").replace("\r", " ").replace("\n", " ").strip()

        lines = [
            "BEGIN:VCALENDAR",
            "VERSION:2.0",
            "PRODID:-//HMS-ESUITE//HMS-EMAIL Calendar//EN",
            "CALSCALE:GREGORIAN",
            "METHOD:PUBLISH",
            f"X-WR-CALNAME:{_ics_escape(cal_name)}",
        ]
        for ev in events:
            eid = int(ev.get("id") or 0)
            summary = str(ev.get("summary") or ev.get("title") or "Untitled Event")
            loc = str(ev.get("location") or "")
            desc = str(ev.get("description") or ev.get("notes") or "")
            lines.extend(
                [
                    "BEGIN:VEVENT",
                    f"UID:hms-event-{eid}@hms.pro.vn",
                    f"DTSTAMP:{_ics_stamp()}",
                    *_ics_event_times(ev, "20260101T090000Z"),
                    f"SUMMARY:{_ics_escape(summary)}",
                    *_ics_status(ev),
                ]
            )
            if loc:
                lines.append(f"LOCATION:{_ics_escape(loc)}")
            if desc:
                lines.append(f"DESCRIPTION:{_ics_escape(desc)}")
            lines.extend(
                [
                    "BEGIN:VALARM",
                    "TRIGGER:-PT15M",
                    "ACTION:DISPLAY",
                    f"DESCRIPTION:Reminder: {_ics_escape(summary)}",
                    "END:VALARM",
                    "END:VEVENT",
                ]
            )
        lines.append("END:VCALENDAR")
        out_p = Path(dest_ics)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text("\r\n".join(lines) + "\r\n", encoding="utf-8", newline="")
        return {"path": str(out_p), "event_count": len(events), "size_bytes": out_p.stat().st_size}

    def export_contacts_vcard_bundle(self, dest_vcf: str | Path) -> dict[str, Any]:
        """Export all People contacts into an RFC 6350 vCard 3.0 multi-contact .vcf bundle."""
        contacts = self.list_contacts()
        blocks: list[str] = []
        for c in contacts:
            fn = str(c.get("full_name") or "").strip() or "Unnamed"
            em = str(c.get("email") or "").strip()
            tel = str(c.get("phone") or "").strip()
            org = str(c.get("org") or "").strip()
            title = str(c.get("title") or "").strip()
            notes = str(c.get("notes") or "").strip()
            card = ["BEGIN:VCARD", "VERSION:3.0", f"FN:{_ics_escape(fn)}", f"N:{_ics_escape(fn)};;;;"]
            if em:
                card.append(f"EMAIL;TYPE=INTERNET:{em}")
            if tel:
                card.append(f"TEL;TYPE=CELL:{tel}")
            if org:
                card.append(f"ORG:{_ics_escape(org)}")
            if title:
                card.append(f"TITLE:{_ics_escape(title)}")
            if notes:
                card.append(f"NOTE:{_ics_escape(notes)}")
            card.append("END:VCARD")
            blocks.append("\r\n".join(card))
        out_p = Path(dest_vcf)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text("\r\n".join(blocks) + ("\r\n" if blocks else ""), encoding="utf-8", newline="")
        return {"path": str(out_p), "exported_count": len(contacts), "size_bytes": out_p.stat().st_size}

    def import_contacts_vcard_bundle(self, src_vcf: str | Path, *, deduplicate: bool = True) -> dict[str, int]:
        """Import contacts from a multi-contact .vcf vCard bundle with optional email deduplication."""
        raw = Path(src_vcf).read_text(encoding="utf-8", errors="replace")
        existing_emails = {
            str(c.get("email") or "").strip().lower()
            for c in self.list_contacts()
            if str(c.get("email") or "").strip()
        }
        imported = 0
        skipped_dup = 0
        cards = re.findall(r"BEGIN:VCARD(.*?)END:VCARD", raw, flags=re.I | re.S)
        for card in cards:
            fields: dict[str, str] = {}
            for ln in card.splitlines():
                if ":" not in ln:
                    continue
                k, v = ln.split(":", 1)
                base_k = k.split(";", 1)[0].strip().upper()
                fields[base_k] = _ics_unescape(v.strip())
            fn = fields.get("FN", "").strip()
            em = fields.get("EMAIL", "").strip()
            if not fn and not em:
                continue
            if deduplicate and em and em.lower() in existing_emails:
                skipped_dup += 1
                continue
            self.add_contact(
                full_name=fn or em,
                email=em,
                phone=fields.get("TEL", ""),
                org=fields.get("ORG", ""),
                title=fields.get("TITLE", ""),
                notes=fields.get("NOTE", ""),
            )
            if em:
                existing_emails.add(em.lower())
            imported += 1
        return {"imported": imported, "skipped_duplicates": skipped_dup, "total_cards": len(cards)}

    def build_inbox_digest_report(self, *, since_iso: str = "", reference_date: str = "") -> dict[str, Any]:
        """Build an executive daily/period mailbox digest across Inbox mail, upcoming 7-day events, and open recurring tasks."""
        since_key = str(since_iso or "").strip()[:19]
        msgs = self.conn.execute(
            "SELECT id, subject, sender, sent_at, is_read, flagged, importance FROM messages WHERE folder='Inbox' ORDER BY sent_at DESC, id DESC"
        ).fetchall()
        unread = 0
        flagged = 0
        high_imp = 0
        sender_counts: dict[str, int] = {}
        considered = 0
        for r in msgs:
            ts = str(r["sent_at"] or "")
            if since_key and ts and ts[: len(since_key)] < since_key:
                continue
            considered += 1
            if not bool(r["is_read"]):
                unread += 1
            if bool(r["flagged"]):
                flagged += 1
            if str(r["importance"] or "").lower() == "high":
                high_imp += 1
            snd = str(r["sender"] or "").strip().lower()
            if snd:
                sender_counts[snd] = sender_counts.get(snd, 0) + 1
        top_senders = sorted(sender_counts.items(), key=lambda kv: (-kv[1], kv[0]))[:5]
        ref_d = (
            _dt.date.fromisoformat(str(reference_date).strip()[:10])
            if reference_date
            else _dt.date.today()
        )
        end_d = ref_d + _dt.timedelta(days=7)
        upcoming_events: list[dict[str, str]] = []
        for ev in self.expand_recurring_events(ref_d.isoformat(), end_d.isoformat()):
            upcoming_events.append({"dtstart": str(ev["dtstart"]), "summary": str(ev.get("summary") or "")})
        self._ensure_r29_tables()
        open_tasks = [
            dict(r)
            for r in self.conn.execute("SELECT id, title, due_date, recurrence FROM recurring_tasks WHERE status='open' ORDER BY due_date ASC").fetchall()
        ]
        return {
            "since_iso": since_key,
            "inbox_considered": considered,
            "unread_count": unread,
            "flagged_count": flagged,
            "high_importance_count": high_imp,
            "top_senders": [{"sender": s, "count": c} for s, c in top_senders],
            "upcoming_7d_events": upcoming_events,
            "open_recurring_tasks": open_tasks,
        }

    def apply_bulk_cleanup_rules(
        self,
        *,
        folder: str = "Inbox",
        deduplicate_exact: bool = True,
        delete_older_than_iso: str = "",
        move_sender_domain_map: dict[str, str] | None = None,
    ) -> dict[str, int]:
        """Atomically clean up a mail folder: deduplicate exact copies, prune aged mail to Trash, and route domains."""
        fld = str(folder or "Inbox").strip() or "Inbox"
        cutoff = str(delete_older_than_iso or "").strip()[:19]
        dom_map = {str(k).strip().lower().lstrip("@"): str(v).strip() for k, v in (move_sender_domain_map or {}).items() if str(k).strip() and str(v).strip()}
        rows = self.conn.execute(
            "SELECT id, subject, sender, body, sent_at FROM messages WHERE folder=? ORDER BY id ASC",
            (fld,),
        ).fetchall()
        seen_sigs: set[tuple[str, str, str]] = set()
        deduped = 0
        aged_deleted = 0
        domain_moved = 0
        for r in rows:
            mid = int(r["id"])
            subj = str(r["subject"] or "")
            snd = str(r["sender"] or "")
            body = str(r["body"] or "")
            ts = str(r["sent_at"] or "")
            sig = (subj.strip().lower(), snd.strip().lower(), body.strip())
            if deduplicate_exact and sig in seen_sigs:
                self.conn.execute("UPDATE messages SET folder='Trash' WHERE id=?", (mid,))
                deduped += 1
                continue
            seen_sigs.add(sig)
            if cutoff and ts and ts[: len(cutoff)] < cutoff:
                self.conn.execute("UPDATE messages SET folder='Trash' WHERE id=?", (mid,))
                aged_deleted += 1
                continue
            if dom_map and "@" in snd:
                dom = snd.split("@", 1)[1].strip().lower().rstrip(">")
                tgt = dom_map.get(dom)
                if tgt and tgt != fld:
                    self.conn.execute("UPDATE messages SET folder=? WHERE id=?", (tgt, mid))
                    domain_moved += 1
        if deduped or aged_deleted or domain_moved:
            self.conn.commit()
        return {
            "folder": fld,
            "deduplicated": deduped,
            "aged_to_trash": aged_deleted,
            "domain_routed": domain_moved,
            "total_affected": deduped + aged_deleted + domain_moved,
        }

    # ── Round 31 Outlook Pro Parity: Delayed Send Queue, Attachment/Follow-Up Guard, Network Graph & Compliance ZIP ──

    def _ensure_r31_scheduled_table(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS scheduled_outbox (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                subject TEXT NOT NULL DEFAULT '',
                sender TEXT NOT NULL DEFAULT 'me@hms.local',
                recipients TEXT NOT NULL DEFAULT '',
                cc TEXT NOT NULL DEFAULT '',
                body TEXT NOT NULL DEFAULT '',
                importance TEXT NOT NULL DEFAULT 'Normal',
                send_after_iso TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'pending',
                created_at TEXT NOT NULL DEFAULT '',
                sent_message_id INTEGER NOT NULL DEFAULT 0
            )
            """
        )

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
        """Queue an outgoing message for Outlook-style Delay Delivery at ``send_after_iso``."""
        self._ensure_r31_scheduled_table()
        sa = str(send_after_iso or "").strip()
        if not sa:
            raise ValueError("send_after_iso is required")
        now_s = _dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        cur = self.conn.execute(
            """
            INSERT INTO scheduled_outbox(subject, sender, recipients, cc, body, importance, send_after_iso, status, created_at)
            VALUES (?,?,?,?,?,?,?,'pending',?)
            """,
            (str(subject or ""), str(sender or "me@hms.local"), str(recipients or ""), str(cc or ""), str(body or ""), str(importance or "Normal"), sa, now_s),
        )
        self.conn.commit()
        return {
            "id": int(cur.lastrowid or 0),
            "subject": str(subject or ""),
            "recipients": str(recipients or ""),
            "send_after_iso": sa,
            "status": "pending",
        }

    def dispatch_due_scheduled_messages(self, now_iso: str = "") -> dict[str, Any]:
        """Dispatch all pending delayed-delivery messages whose send_after_iso <= now_iso into the Sent folder."""
        self._ensure_r31_scheduled_table()
        now_key = str(now_iso or "").strip() or _dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        due_rows = self.conn.execute(
            "SELECT * FROM scheduled_outbox WHERE status='pending' AND send_after_iso <= ? ORDER BY send_after_iso ASC, id ASC",
            (now_key,),
        ).fetchall()
        sent_ids: list[int] = []
        for r in due_rows:
            mid = self.add_message(
                folder="Sent",
                subject=str(r["subject"] or ""),
                sender=str(r["sender"] or "me@hms.local"),
                recipients=str(r["recipients"] or ""),
                cc=str(r["cc"] or ""),
                body=str(r["body"] or ""),
                importance=str(r["importance"] or "Normal"),
                sent_at=str(r["send_after_iso"] or now_key),
                is_read=1,
            )
            self.conn.execute(
                "UPDATE scheduled_outbox SET status='sent', sent_message_id=? WHERE id=?",
                (mid, int(r["id"])),
            )
            sent_ids.append(mid)
        if sent_ids:
            self.conn.commit()
        rem = int(self.conn.execute("SELECT COUNT(*) FROM scheduled_outbox WHERE status='pending'").fetchone()[0])
        return {
            "now_iso": now_key,
            "dispatched_count": len(sent_ids),
            "sent_message_ids": sent_ids,
            "remaining_pending": rem,
        }

    def detect_attachment_and_follow_up_reminders(
        self,
        subject: str,
        body: str,
        *,
        attachments: list[str] | None = None,
    ) -> dict[str, Any]:
        """Outlook Forgotten Attachment Detector + bilingual (EN/VI) follow-up & deadline commitment extractor."""
        import re as _re

        full_text = f"{subject or ''}\n{body or ''}"
        low = full_text.lower()
        attach_patterns = (
            "attached", "attachment", "attach ", "enclosed", "see file", "pdf below",
            "đính kèm", "gửi kèm", "file kèm", "tệp kèm", "tài liệu kèm", "báo giá kèm",
        )
        triggers = [p.strip() for p in attach_patterns if p in low]
        has_att = bool(attachments and any(str(a).strip() for a in attachments))
        missing_warning = bool(triggers) and not has_att

        follow_up_kw = (
            "follow up", "follow-up", "deadline", "due by", "by friday", "by monday",
            "by tomorrow", "please confirm", "remind me", "action required",
            "hạn chót", "trước ngày", "nhắc lại", "phản hồi trước", "vui lòng xác nhận",
        )
        reminders: list[str] = []
        for raw_ln in _re.split(r"[\n.!?]+", full_text):
            ln = raw_ln.strip()
            if not ln:
                continue
            ll = ln.lower()
            if any(k in ll for k in follow_up_kw):
                reminders.append(ln[:160])

        dates = sorted(set(_re.findall(r"\b(?:\d{4}-\d{2}-\d{2}|\d{1,2}/\d{1,2}/\d{4})\b", full_text)))
        return {
            "missing_attachment_warning": missing_warning,
            "attachment_triggers": triggers,
            "has_attachments": has_att,
            "follow_up_reminders": reminders,
            "detected_dates": dates,
        }

    def compute_communication_network_graph(self, *, limit_edges: int = 50) -> dict[str, Any]:
        """Build a directed weighted email interaction graph (nodes, edges & top collaborators) from the mailbox."""
        import re as _re

        email_re = _re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
        sent_counts: dict[str, int] = {}
        recv_counts: dict[str, int] = {}
        edge_weights: dict[tuple[str, str], int] = {}

        rows = self.conn.execute("SELECT sender, recipients, cc FROM messages").fetchall()
        for r in rows:
            senders = [e.lower() for e in email_re.findall(str(r["sender"] or ""))]
            if not senders:
                continue
            src = senders[0]
            recips = sorted(set(e.lower() for e in email_re.findall(f"{r['recipients'] or ''} {r['cc'] or ''}")))
            sent_counts[src] = sent_counts.get(src, 0) + 1
            for dst in recips:
                recv_counts[dst] = recv_counts.get(dst, 0) + 1
                if dst != src:
                    edge_weights[(src, dst)] = edge_weights.get((src, dst), 0) + 1

        all_addrs = sorted(set(sent_counts) | set(recv_counts))
        nodes = [
            {
                "email": a,
                "sent_count": sent_counts.get(a, 0),
                "received_count": recv_counts.get(a, 0),
                "total_interactions": sent_counts.get(a, 0) + recv_counts.get(a, 0),
            }
            for a in all_addrs
        ]
        nodes.sort(key=lambda n: (-n["total_interactions"], n["email"]))
        edges_sorted = sorted(edge_weights.items(), key=lambda kv: (-kv[1], kv[0]))[: max(1, int(limit_edges))]
        edges = [{"from": k[0], "to": k[1], "weight": w} for k, w in edges_sorted]
        return {
            "node_count": len(nodes),
            "edge_count": len(edges),
            "nodes": nodes,
            "edges": edges,
            "top_collaborators": [n["email"] for n in nodes[:5]],
        }

    def export_mailbox_compliance_archive(
        self,
        dest_zip: str | Path,
        *,
        folder: str | None = None,
        since_iso: str = "",
    ) -> dict[str, Any]:
        """Export a tamper-evident eDiscovery ZIP archive containing RFC 5322 .eml files + SHA-256 manifest.json."""
        import hashlib as _hl
        import zipfile as _zf

        q = "SELECT id, uid, folder, subject, sender, recipients, cc, importance, sent_at, body FROM messages WHERE 1=1"
        params: list[Any] = []
        if folder:
            q += " AND folder=?"
            params.append(str(folder))
        if str(since_iso or "").strip():
            q += " AND sent_at >= ?"
            params.append(str(since_iso).strip())
        q += " ORDER BY id ASC"
        rows = self.conn.execute(q, params).fetchall()

        out_p = Path(dest_zip)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        entries: list[dict[str, Any]] = []
        with _zf.ZipFile(out_p, "w", compression=_zf.ZIP_DEFLATED) as zf:
            for idx, r in enumerate(rows, 1):
                eml_path = f"messages/msg_{idx:04d}.eml"
                hdrs = [
                    f"Message-ID: <{r['uid']}@hms.local>",
                    f"From: {r['sender']}",
                    f"To: {r['recipients']}",
                ]
                if str(r["cc"] or "").strip():
                    hdrs.append(f"Cc: {r['cc']}")
                hdrs.extend([
                    f"Date: {r['sent_at']}",
                    f"Subject: {r['subject']}",
                    f"X-HMS-Folder: {r['folder']}",
                    f"Importance: {r['importance']}",
                    "Content-Type: text/plain; charset=utf-8",
                    "",
                    str(r["body"] or ""),
                ])
                raw_bytes = "\r\n".join(hdrs).encode("utf-8")
                digest = _hl.sha256(raw_bytes).hexdigest()
                zf.writestr(eml_path, raw_bytes)
                entries.append({
                    "path": eml_path,
                    "message_id": int(r["id"]),
                    "folder": str(r["folder"]),
                    "subject": str(r["subject"]),
                    "sent_at": str(r["sent_at"]),
                    "sha256": digest,
                    "bytes": len(raw_bytes),
                })
            root_seed = "\n".join(f"{e['path']}:{e['sha256']}" for e in entries).encode("utf-8")
            root_sha = _hl.sha256(root_seed).hexdigest()
            manifest = {
                "format": "HMS-EMAIL-COMPLIANCE-V1",
                "exported_at": _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "folder_filter": folder or "ALL",
                "since_iso": str(since_iso or ""),
                "message_count": len(entries),
                "root_sha256": root_sha,
                "entries": entries,
            }
            zf.writestr("manifest.json", json.dumps(manifest, indent=2, ensure_ascii=False).encode("utf-8"))
        return {
            "path": str(out_p),
            "message_count": len(entries),
            "root_sha256": root_sha,
            "zip_bytes": out_p.stat().st_size,
        }

    # ── Round 32 Outlook Pro Parity: Response SLA Metrics, Contact Dedupe/Merge, Focus Time Heatmap & Mailbox CSV Export ──

    def compute_response_time_and_sla_metrics(self, *, sla_hours: float = 24.0) -> dict[str, Any]:
        """Pair Inbox inquiries with Sent replies by normalized thread subject and compute SLA compliance metrics."""
        import datetime as _dt
        import re as _re
        import statistics as _stats

        def _norm_subj(s: str) -> str:
            t = str(s or "").strip()
            while True:
                nt = _re.sub(r"^(?:re|fwd|fw|tr|aw)\s*:\s*", "", t, flags=_re.IGNORECASE).strip()
                if nt == t:
                    break
                t = nt
            return t.lower()

        def _parse_ts(s: str) -> _dt.datetime | None:
            raw = str(s or "").strip().replace("T", " ").rstrip("Z")
            for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
                try:
                    return _dt.datetime.strptime(raw[:19], fmt)
                except ValueError:
                    continue
            return None

        inbox_rows = self.conn.execute(
            "SELECT id, subject, sender, sent_at FROM messages WHERE lower(folder)='inbox' ORDER BY sent_at ASC"
        ).fetchall()
        sent_rows = self.conn.execute(
            "SELECT id, subject, recipients, sent_at FROM messages WHERE lower(folder)='sent' ORDER BY sent_at ASC"
        ).fetchall()

        sent_by_subj: dict[str, list[tuple[_dt.datetime, int]]] = {}
        for r in sent_rows:
            ts = _parse_ts(str(r["sent_at"]))
            key = _norm_subj(str(r["subject"]))
            if ts and key:
                sent_by_subj.setdefault(key, []).append((ts, int(r["id"])))

        pairs: list[dict[str, Any]] = []
        hrs_list: list[float] = []
        within_sla = 0
        sla_lim = max(0.01, float(sla_hours))
        for r in inbox_rows:
            t_in = _parse_ts(str(r["sent_at"]))
            key = _norm_subj(str(r["subject"]))
            if not t_in or not key:
                continue
            replies = sent_by_subj.get(key) or []
            matched = next(((ts_out, mid_out) for ts_out, mid_out in replies if ts_out >= t_in), None)
            if matched is None:
                continue
            t_out, mid_out = matched
            delta_h = round((t_out - t_in).total_seconds() / 3600.0, 3)
            ok = delta_h <= sla_lim
            if ok:
                within_sla += 1
            hrs_list.append(delta_h)
            pairs.append({
                "inbox_id": int(r["id"]),
                "sent_id": mid_out,
                "subject": str(r["subject"]),
                "response_hours": delta_h,
                "within_sla": ok,
            })

        hrs_sorted = sorted(hrs_list)
        p95_idx = min(len(hrs_sorted) - 1, max(0, int(round(0.95 * (len(hrs_sorted) - 1))))) if hrs_sorted else 0
        return {
            "sla_hours": sla_lim,
            "paired_threads": len(pairs),
            "within_sla_count": within_sla,
            "breached_sla_count": len(pairs) - within_sla,
            "sla_compliance_pct": round(100.0 * within_sla / len(pairs), 2) if pairs else 100.0,
            "avg_response_hours": round(sum(hrs_sorted) / len(hrs_sorted), 3) if hrs_sorted else 0.0,
            "median_response_hours": round(float(_stats.median(hrs_sorted)), 3) if hrs_sorted else 0.0,
            "p95_response_hours": round(hrs_sorted[p95_idx], 3) if hrs_sorted else 0.0,
            "threads": pairs,
        }

    def deduplicate_and_merge_contacts(self, *, dry_run: bool = True) -> dict[str, Any]:
        """Detect duplicate contacts by normalized email or full_name, merge missing fields, and optionally delete duplicates."""
        rows = [dict(r) for r in self.conn.execute("SELECT id, full_name, email, phone, org, title FROM contacts ORDER BY id ASC").fetchall()]
        groups: dict[str, list[dict[str, Any]]] = {}
        for r in rows:
            em = str(r.get("email") or "").strip().lower()
            nm = " ".join(str(r.get("full_name") or "").strip().lower().split())
            key = f"email:{em}" if em else (f"name:{nm}" if nm else "")
            if key:
                groups.setdefault(key, []).append(r)

        merged_groups: list[dict[str, Any]] = []
        removed_ids: list[int] = []
        for key, members in groups.items():
            if len(members) < 2:
                continue
            primary = dict(members[0])
            dups = members[1:]
            fields_filled: list[str] = []
            for dup in dups:
                for col in ("full_name", "email", "phone", "org", "title"):
                    if not str(primary.get(col) or "").strip() and str(dup.get(col) or "").strip():
                        primary[col] = str(dup[col]).strip()
                        if col not in fields_filled:
                            fields_filled.append(col)
                removed_ids.append(int(dup["id"]))
            if not dry_run:
                self.conn.execute(
                    "UPDATE contacts SET full_name=?, email=?, phone=?, org=?, title=? WHERE id=?",
                    (primary["full_name"], primary["email"], primary["phone"], primary["org"], primary["title"], primary["id"]),
                )
            merged_groups.append({
                "key": key,
                "primary_id": int(primary["id"]),
                "duplicate_ids": [int(d["id"]) for d in dups],
                "fields_filled": fields_filled,
                "merged_contact": primary,
            })

        if removed_ids and not dry_run:
            placeholders = ",".join("?" for _ in removed_ids)
            self.conn.execute(f"DELETE FROM contacts WHERE id IN ({placeholders})", removed_ids)
            self.conn.commit()
        return {
            "dry_run": bool(dry_run),
            "duplicate_group_count": len(merged_groups),
            "duplicates_found": len(removed_ids),
            "removed_count": 0 if dry_run else len(removed_ids),
            "groups": merged_groups,
        }

    def compute_calendar_focus_time_and_heatmap(
        self,
        *,
        start_date: str = "",
        days: int = 7,
        work_start_hour: int = 9,
        work_end_hour: int = 18,
    ) -> dict[str, Any]:
        """Analyze calendar events over a date range to report meeting hours, free focus blocks & weekday load heatmap."""
        import datetime as _dt

        n_days = max(1, min(90, int(days)))
        ws_h = max(0, min(23, int(work_start_hour)))
        we_h = max(ws_h + 1, min(24, int(work_end_hour)))
        work_mins = (we_h - ws_h) * 60

        def _parse_dt(s: str) -> _dt.datetime | None:
            raw = str(s or "").strip().replace("T", " ").rstrip("Z")
            for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
                try:
                    return _dt.datetime.strptime(raw[:19], fmt)
                except ValueError:
                    continue
            return None

        if str(start_date or "").strip():
            d0 = _dt.datetime.strptime(str(start_date).strip()[:10], "%Y-%m-%d").date()
        else:
            starts = [d for d in (_parse_dt(_ics_local_iso(ev["dtstart"])) for ev in self.list_events()) if d]
            d0 = min(starts).date() if starts else _dt.date.today()

        parsed_events: list[tuple[_dt.datetime, _dt.datetime, str]] = []
        for r in self._busy_events(d0, d0 + _dt.timedelta(days=n_days)):
            st = _parse_dt(str(r["dtstart"]))
            if not st:
                continue
            en = _parse_dt(str(r["dtend"])) if str(r["dtend"] or "").strip() else None
            if en is None or en <= st:
                en = st + _dt.timedelta(hours=1)
            parsed_events.append((st, en, str(r["summary"])))

        daily: list[dict[str, Any]] = []
        weekday_totals: dict[str, float] = {k: 0.0 for k in ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")}
        wd_names = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
        total_meet_h = 0.0
        total_focus_h = 0.0

        for off in range(n_days):
            cur_d = d0 + _dt.timedelta(days=off)
            win_s = _dt.datetime.combine(cur_d, _dt.time(ws_h, 0))
            win_e = _dt.datetime.combine(cur_d, _dt.time(we_h, 0)) if we_h < 24 else _dt.datetime.combine(cur_d + _dt.timedelta(days=1), _dt.time(0, 0))
            busy: list[tuple[_dt.datetime, _dt.datetime]] = []
            for st, en, _ in parsed_events:
                cs = max(st, win_s)
                ce = min(en, win_e)
                if ce > cs:
                    busy.append((cs, ce))
            busy.sort()
            merged: list[tuple[_dt.datetime, _dt.datetime]] = []
            for cs, ce in busy:
                if merged and cs <= merged[-1][1]:
                    merged[-1] = (merged[-1][0], max(merged[-1][1], ce))
                else:
                    merged.append((cs, ce))
            meet_mins = sum((ce - cs).total_seconds() / 60.0 for cs, ce in merged)
            focus_mins = max(0.0, work_mins - meet_mins)
            free_blocks: list[dict[str, Any]] = []
            cursor = win_s
            for cs, ce in merged:
                if cs > cursor:
                    free_blocks.append({
                        "start": cursor.strftime("%H:%M"),
                        "end": cs.strftime("%H:%M"),
                        "minutes": int(round((cs - cursor).total_seconds() / 60.0)),
                    })
                cursor = max(cursor, ce)
            if cursor < win_e:
                free_blocks.append({
                    "start": cursor.strftime("%H:%M"),
                    "end": win_e.strftime("%H:%M"),
                    "minutes": int(round((win_e - cursor).total_seconds() / 60.0)),
                })
            mh = round(meet_mins / 60.0, 2)
            fh = round(focus_mins / 60.0, 2)
            total_meet_h += mh
            total_focus_h += fh
            wd = wd_names[cur_d.weekday()]
            weekday_totals[wd] = round(weekday_totals[wd] + mh, 2)
            daily.append({
                "date": cur_d.isoformat(),
                "weekday": wd,
                "meeting_hours": mh,
                "focus_hours": fh,
                "busy_ratio_pct": round(100.0 * meet_mins / max(1, work_mins), 1),
                "free_focus_blocks": free_blocks,
            })

        return {
            "start_date": d0.isoformat(),
            "days": n_days,
            "work_hours_per_day": we_h - ws_h,
            "total_meeting_hours": round(total_meet_h, 2),
            "total_focus_hours": round(total_focus_h, 2),
            "weekday_heatmap_hours": weekday_totals,
            "daily": daily,
        }

    def export_mailbox_to_csv(self, dest_csv: str | Path, *, folder: str | None = None) -> dict[str, Any]:
        """Export mailbox messages (or a single folder) to RFC 4180 UTF-8 CSV."""
        import csv as _csv

        if folder:
            rows = self.conn.execute(
                "SELECT id, folder, subject, sender, recipients, sent_at, is_read, flagged, body FROM messages WHERE folder=? ORDER BY id ASC",
                (folder,),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT id, folder, subject, sender, recipients, sent_at, is_read, flagged, body FROM messages ORDER BY id ASC"
            ).fetchall()
        out_p = Path(dest_csv)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        headers = ["id", "folder", "subject", "sender", "recipients", "sent_at", "is_read", "flagged", "body"]
        with out_p.open("w", encoding="utf-8", newline="") as fh:
            w = _csv.writer(fh)
            w.writerow(headers)
            for r in rows:
                w.writerow([r[h] for h in headers])
        return {
            "path": str(out_p),
            "folder_filter": folder or "ALL",
            "row_count": len(rows),
            "bytes": out_p.stat().st_size,
        }

    # ── Round 33 Outlook Pro Parity: Out-of-Office Auto-Reply, RFC 5545 ICS Invite, Focused Inbox Triage & AutoArchive ──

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
        """Persist Out-of-Office (Automatic Replies) configuration and reset replied-sender log."""
        self.conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS _hms_ooo_config (
                id INTEGER PRIMARY KEY CHECK (id = 1),
                enabled INTEGER NOT NULL DEFAULT 0,
                start_iso TEXT NOT NULL DEFAULT '',
                end_iso TEXT NOT NULL DEFAULT '',
                subject_prefix TEXT NOT NULL DEFAULT 'Automatic Reply: ',
                body TEXT NOT NULL DEFAULT '',
                external_enabled INTEGER NOT NULL DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS _hms_ooo_replied (
                sender_lower TEXT PRIMARY KEY,
                replied_at TEXT NOT NULL
            );
            """
        )
        self.conn.execute(
            """
            INSERT INTO _hms_ooo_config(id, enabled, start_iso, end_iso, subject_prefix, body, external_enabled)
            VALUES (1, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(id) DO UPDATE SET
                enabled=excluded.enabled,
                start_iso=excluded.start_iso,
                end_iso=excluded.end_iso,
                subject_prefix=excluded.subject_prefix,
                body=excluded.body,
                external_enabled=excluded.external_enabled
            """,
            (
                1 if enabled else 0,
                str(start_iso or "").strip(),
                str(end_iso or "").strip(),
                str(subject_prefix or "Automatic Reply: "),
                str(body or ""),
                1 if external_enabled else 0,
            ),
        )
        self.conn.execute("DELETE FROM _hms_ooo_replied")
        self.conn.commit()
        return {
            "enabled": bool(enabled),
            "start_iso": str(start_iso or "").strip(),
            "end_iso": str(end_iso or "").strip(),
            "subject_prefix": str(subject_prefix or "Automatic Reply: "),
            "body": str(body or ""),
            "external_enabled": bool(external_enabled),
        }

    def evaluate_out_of_office_reply(
        self,
        sender: str,
        subject: str,
        *,
        now_iso: str = "",
    ) -> dict[str, Any]:
        """Evaluate OOO rules and return an idempotent once-per-sender auto-reply payload if active."""
        import datetime as _dt

        row_tbl = self.conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name='_hms_ooo_config'"
        ).fetchone()
        if not row_tbl:
            return {"should_reply": False, "reason": "not_configured"}
        cfg = self.conn.execute("SELECT * FROM _hms_ooo_config WHERE id=1").fetchone()
        if not cfg or not int(cfg["enabled"]):
            return {"should_reply": False, "reason": "disabled"}

        now_s = str(now_iso or "").strip() or _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S")
        st_s = str(cfg["start_iso"] or "").strip()
        en_s = str(cfg["end_iso"] or "").strip()
        if st_s and now_s < st_s:
            return {"should_reply": False, "reason": "before_window"}
        if en_s and now_s > en_s:
            return {"should_reply": False, "reason": "after_window"}

        snd_clean = str(sender or "").strip().lower()
        if not snd_clean:
            return {"should_reply": False, "reason": "empty_sender"}
        if any(tok in snd_clean for tok in ("noreply", "no-reply", "mailer-daemon", "postmaster")):
            return {"should_reply": False, "reason": "automated_sender"}

        is_internal = snd_clean.endswith("@hms.local") or snd_clean.endswith("@hms.pro.vn")
        if not is_internal and not int(cfg["external_enabled"]):
            return {"should_reply": False, "reason": "external_disabled"}

        prev = self.conn.execute(
            "SELECT replied_at FROM _hms_ooo_replied WHERE sender_lower=?",
            (snd_clean,),
        ).fetchone()
        if prev:
            return {"should_reply": False, "reason": "already_replied"}

        self.conn.execute(
            "INSERT INTO _hms_ooo_replied(sender_lower, replied_at) VALUES (?, ?)",
            (snd_clean, now_s),
        )
        self.conn.commit()
        return {
            "should_reply": True,
            "reason": "active",
            "to": str(sender).strip(),
            "subject": f"{cfg['subject_prefix']}{str(subject or '').strip()}",
            "body": str(cfg["body"] or ""),
        }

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
        """Generate a standards-compliant RFC 5545 METHOD:REQUEST .ics meeting invite and persist it into ``events``."""
        uid = f"hms-invite-{uuid.uuid4().hex}@hms.pro.vn"
        dtstamp = _ics_stamp()
        meth = str(method or "REQUEST").strip().upper()
        attendees_clean = [str(a).strip() for a in (attendee_emails or []) if str(a).strip()]
        ics_lines = [
            "BEGIN:VCALENDAR",
            "VERSION:2.0",
            "PRODID:-//HMS-EMAIL//Office Suite 16//EN",
            "CALSCALE:GREGORIAN",
            f"METHOD:{meth}",
            "BEGIN:VEVENT",
            f"UID:{uid}",
            f"DTSTAMP:{dtstamp}",
            f"DTSTART:{_ics_utc(dtstart, dtstamp)}",
            f"DTEND:{_ics_utc(dtend, dtstamp)}",
            f"SUMMARY:{_ics_escape(summary)}",
            f"ORGANIZER:mailto:{str(organizer_email).strip()}",
        ]
        if location:
            ics_lines.append(f"LOCATION:{_ics_escape(location)}")
        if description:
            ics_lines.append(f"DESCRIPTION:{_ics_escape(description)}")
        for att in attendees_clean:
            ics_lines.append(f"ATTENDEE;ROLE=REQ-PARTICIPANT;RSVP=TRUE:mailto:{att}")
        ics_lines.extend(["STATUS:CONFIRMED", "END:VEVENT", "END:VCALENDAR"])

        out_p = Path(dest_ics)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text("\r\n".join(ics_lines) + "\r\n", encoding="utf-8", newline="")

        self.conn.execute(
            "INSERT OR REPLACE INTO events(uid, summary, dtstart, dtend, location, description) VALUES (?, ?, ?, ?, ?, ?)",
            (uid, str(summary), str(dtstart), str(dtend), str(location), str(description)),
        )
        self.conn.commit()
        return {
            "path": str(out_p),
            "uid": uid,
            "method": meth,
            "attendee_count": len(attendees_clean),
            "bytes": out_p.stat().st_size,
        }

    def classify_and_triage_inbox_priority(self) -> dict[str, Any]:
        """Score Inbox messages into Outlook-style Focused vs Other tabs using contacts, urgency & newsletter signals."""
        vip_emails = {
            str(r["email"] or "").strip().lower()
            for r in self.conn.execute("SELECT email FROM contacts").fetchall()
            if str(r["email"] or "").strip()
        }
        rows = self.conn.execute(
            "SELECT id, subject, sender, body, flagged, is_read FROM messages WHERE folder='Inbox' ORDER BY id ASC"
        ).fetchall()
        urgent_terms = ("urgent", "asap", "action required", "deadline", "invoice", "approval", "review", "meeting")
        bulk_terms = ("unsubscribe", "newsletter", "digest", "promotion", "sale", "noreply", "no-reply", "marketing")
        focused: list[dict[str, Any]] = []
        other: list[dict[str, Any]] = []
        for r in rows:
            subj = str(r["subject"] or "")
            snd = str(r["sender"] or "")
            body = str(r["body"] or "")
            hay = f"{subj} {snd} {body}".lower()
            score = 50
            reasons: list[str] = []
            if int(r["flagged"] or 0):
                score += 30
                reasons.append("flagged")
            if snd.strip().lower() in vip_emails:
                score += 25
                reasons.append("known_contact")
            if any(t in hay for t in urgent_terms):
                score += 20
                reasons.append("urgent_keyword")
            if any(t in hay for t in bulk_terms):
                score -= 40
                reasons.append("bulk_or_newsletter")
            bucket = "Focused" if score >= 50 else "Other"
            entry = {
                "id": int(r["id"]),
                "subject": subj,
                "sender": snd,
                "score": max(0, min(100, score)),
                "bucket": bucket,
                "reasons": reasons,
            }
            if bucket == "Focused":
                focused.append(entry)
            else:
                other.append(entry)
        return {
            "total_inbox": len(rows),
            "focused_count": len(focused),
            "other_count": len(other),
            "focused": focused,
            "other": other,
        }

    def archive_old_messages(
        self,
        *,
        older_than_days: int = 90,
        source_folder: str = "Inbox",
        archive_folder: str = "Archive",
        dry_run: bool = True,
        reference_iso: str = "",
    ) -> dict[str, Any]:
        """Outlook AutoArchive retention policy moving messages older than ``older_than_days`` to ``archive_folder``."""
        import datetime as _dt

        ref_s = str(reference_iso or "").strip()[:10]
        ref_d = _dt.datetime.strptime(ref_s, "%Y-%m-%d").date() if ref_s else _dt.date.today()
        cutoff_d = ref_d - _dt.timedelta(days=max(1, int(older_than_days)))
        cutoff_iso = cutoff_d.isoformat()
        rows = self.conn.execute(
            "SELECT id, subject, sent_at FROM messages WHERE folder=? ORDER BY id ASC",
            (str(source_folder),),
        ).fetchall()
        matched_ids: list[int] = []
        for r in rows:
            sd = str(r["sent_at"] or "").strip()[:10]
            if len(sd) == 10 and sd < cutoff_iso:
                matched_ids.append(int(r["id"]))
        moved = 0
        if matched_ids and not dry_run:
            placeholders = ",".join("?" for _ in matched_ids)
            self.conn.execute(
                f"UPDATE messages SET folder=? WHERE id IN ({placeholders})",
                [str(archive_folder), *matched_ids],
            )
            self.conn.commit()
            moved = len(matched_ids)
        return {
            "dry_run": bool(dry_run),
            "cutoff_date": cutoff_iso,
            "source_folder": str(source_folder),
            "archive_folder": str(archive_folder),
            "candidates_found": len(matched_ids),
            "archived_count": moved,
            "message_ids": matched_ids,
        }

    # ── Round 34 Outlook Pro Parity: Routing Rules, Contact CSV Round-Trip, Conflict Detector & Domain Stats ──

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
        """Persist an Outlook inbox routing rule and optionally execute it retroactively across Inbox."""
        rname = str(name or "").strip() or "Mail Rule"
        s_pat = str(sender_contains or "").strip()
        sub_pat = str(subject_contains or "").strip()
        tgt = str(target_folder or "Archive").strip() or "Archive"
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_routing_rules (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT UNIQUE NOT NULL,
                sender_contains TEXT NOT NULL DEFAULT '',
                subject_contains TEXT NOT NULL DEFAULT '',
                target_folder TEXT NOT NULL DEFAULT 'Archive',
                mark_read INTEGER NOT NULL DEFAULT 0,
                flag INTEGER NOT NULL DEFAULT 0,
                enabled INTEGER NOT NULL DEFAULT 1
            )
            """
        )
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_routing_rules(name, sender_contains, subject_contains, target_folder, mark_read, flag, enabled) "
            "VALUES (?, ?, ?, ?, ?, ?, 1)",
            (rname, s_pat, sub_pat, tgt, 1 if mark_read else 0, 1 if flag else 0),
        )
        matched_ids: list[int] = []
        if apply_now and (s_pat or sub_pat):
            rows = self.conn.execute(
                "SELECT id, sender, subject FROM messages WHERE folder='Inbox' ORDER BY id ASC"
            ).fetchall()
            s_low = s_pat.lower()
            sub_low = sub_pat.lower()
            for r in rows:
                snd = str(r["sender"] or "").lower()
                sbj = str(r["subject"] or "").lower()
                if (not s_low or s_low in snd) and (not sub_low or sub_low in sbj):
                    mid = int(r["id"])
                    matched_ids.append(mid)
                    self.conn.execute(
                        "UPDATE messages SET folder=?, is_read=CASE WHEN ?=1 THEN 1 ELSE is_read END, "
                        "flagged=CASE WHEN ?=1 THEN 1 ELSE flagged END WHERE id=?",
                        (tgt, 1 if mark_read else 0, 1 if flag else 0, mid),
                    )
        self.conn.commit()
        return {
            "name": rname,
            "sender_contains": s_pat,
            "subject_contains": sub_pat,
            "target_folder": tgt,
            "mark_read": bool(mark_read),
            "flag": bool(flag),
            "matched_count": len(matched_ids),
            "matched_ids": matched_ids,
        }

    def export_contacts_to_csv(self, dest_csv: str | Path) -> dict[str, Any]:
        """Export Outlook address book contacts to a standard UTF-8 CSV file."""
        import csv as _csv

        out_p = Path(dest_csv)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        rows = self.conn.execute(
            "SELECT full_name, email, phone, org, title FROM contacts ORDER BY id ASC"
        ).fetchall()
        fields = ["full_name", "email", "phone", "org", "title"]
        with out_p.open("w", encoding="utf-8", newline="") as fh:
            writer = _csv.DictWriter(fh, fieldnames=fields)
            writer.writeheader()
            for r in rows:
                writer.writerow({k: str(r[k] or "") for k in fields})
        return {
            "path": str(out_p),
            "exported_count": len(rows),
            "bytes": out_p.stat().st_size,
        }

    def import_contacts_from_csv(
        self,
        src_csv: str | Path,
        *,
        deduplicate: bool = True,
    ) -> dict[str, Any]:
        """Import contacts from CSV into the address book with optional case-insensitive email deduplication."""
        import csv as _csv

        in_p = Path(src_csv)
        if not in_p.is_file():
            raise FileNotFoundError(f"CSV file not found: {in_p}")
        existing_emails = {
            str(r[0] or "").strip().lower()
            for r in self.conn.execute("SELECT email FROM contacts WHERE email != ''").fetchall()
        }
        imported = 0
        skipped = 0
        with in_p.open("r", encoding="utf-8-sig", newline="") as fh:
            reader = _csv.DictReader(fh)
            for row in reader:
                fn = str(row.get("full_name") or row.get("name") or "").strip()
                em = str(row.get("email") or "").strip()
                ph = str(row.get("phone") or "").strip()
                org = str(row.get("org") or row.get("company") or "").strip()
                ttl = str(row.get("title") or "").strip()
                if not fn and not em:
                    skipped += 1
                    continue
                em_low = em.lower()
                if deduplicate and em_low and em_low in existing_emails:
                    skipped += 1
                    continue
                self.conn.execute(
                    "INSERT INTO contacts(full_name, email, phone, org, title) VALUES (?, ?, ?, ?, ?)",
                    (fn or em, em, ph, org, ttl),
                )
                if em_low:
                    existing_emails.add(em_low)
                imported += 1
        self.conn.commit()
        return {
            "path": str(in_p),
            "imported_count": imported,
            "skipped_count": skipped,
        }

    def detect_calendar_schedule_conflicts(
        self,
        *,
        start_date: str = "",
        end_date: str = "",
    ) -> dict[str, Any]:
        """Sweep calendar events for overlapping time intervals and compute overlap minutes."""
        import datetime as _dt

        def _parse_ts(raw: str) -> _dt.datetime | None:
            s = str(raw or "").strip()
            if not s:
                return None
            if s.endswith("Z"):
                s = s[:-1]
            for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y%m%dT%H%M%S", "%Y%m%dT%H%M"):
                try:
                    return _dt.datetime.strptime(s[:19], fmt)
                except ValueError:
                    continue
            return None

        sd_filter = str(start_date or "").strip()[:10]
        ed_filter = str(end_date or "").strip()[:10]
        rows = (
            self.expand_recurring_events(sd_filter, ed_filter)
            if sd_filter and ed_filter
            else self.list_events()
        )
        parsed: list[tuple[int, str, _dt.datetime, _dt.datetime, str]] = []
        for r in rows:
            s_dt = _parse_ts(str(r["dtstart"] or ""))
            if s_dt is None:
                continue
            d_iso = s_dt.strftime("%Y-%m-%d")
            if sd_filter and d_iso < sd_filter:
                continue
            if ed_filter and d_iso > ed_filter:
                continue
            e_dt = _parse_ts(str(r["dtend"] or "")) or (s_dt + _dt.timedelta(hours=1))
            if e_dt <= s_dt:
                e_dt = s_dt + _dt.timedelta(minutes=30)
            parsed.append((int(r["id"]), str(r["summary"] or ""), s_dt, e_dt, str(r["location"] or "")))
        parsed.sort(key=lambda item: item[2])
        conflicts: list[dict[str, Any]] = []
        for i in range(len(parsed)):
            id1, sum1, s1, e1, _ = parsed[i]
            for j in range(i + 1, len(parsed)):
                id2, sum2, s2, e2, _ = parsed[j]
                if s2 >= e1:
                    break
                ov_start = max(s1, s2)
                ov_end = min(e1, e2)
                ov_min = int((ov_end - ov_start).total_seconds() // 60)
                if ov_min > 0:
                    conflicts.append({
                        "event_a_id": id1,
                        "event_a_summary": sum1,
                        "event_b_id": id2,
                        "event_b_summary": sum2,
                        "overlap_minutes": ov_min,
                        "overlap_start": ov_start.isoformat(timespec="minutes"),
                        "overlap_end": ov_end.isoformat(timespec="minutes"),
                    })
        return {
            "events_checked": len(parsed),
            "conflict_count": len(conflicts),
            "conflicts": conflicts,
        }

    def compute_sender_domain_statistics(
        self,
        *,
        folder: str | None = None,
        top_n: int = 15,
    ) -> dict[str, Any]:
        """Group mailbox messages by sender email domain with total, unread, flagged counts & share %."""
        if folder:
            rows = self.conn.execute(
                "SELECT sender, is_read, flagged FROM messages WHERE folder=?",
                (str(folder),),
            ).fetchall()
        else:
            rows = self.conn.execute("SELECT sender, is_read, flagged FROM messages").fetchall()
        stats: dict[str, dict[str, int]] = {}
        total_msgs = len(rows)
        for r in rows:
            raw_s = str(r["sender"] or "").strip().lower()
            m = re.search(r"@([a-z0-9.-]+\.[a-z]{2,})", raw_s)
            dom = m.group(1) if m else "(unknown)"
            entry = stats.setdefault(dom, {"total": 0, "unread": 0, "flagged": 0})
            entry["total"] += 1
            if not int(r["is_read"] or 0):
                entry["unread"] += 1
            if int(r["flagged"] or 0):
                entry["flagged"] += 1
        ranked = sorted(stats.items(), key=lambda kv: (-kv[1]["total"], kv[0]))[: max(1, int(top_n))]
        domains_out = [
            {
                "domain": dom,
                "total": info["total"],
                "unread": info["unread"],
                "flagged": info["flagged"],
                "share_pct": round(100.0 * info["total"] / max(1, total_msgs), 1),
            }
            for dom, info in ranked
        ]
        return {
            "folder": folder or "ALL",
            "total_messages": total_msgs,
            "unique_domains": len(stats),
            "domains": domains_out,
        }

    # ── Round 35 Outlook/PIM Parity: Recurring Series, Thread Tree, Delayed Send & Quota Audit ──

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
        """Expand a recurring calendar series (DAILY/WEEKLY/BIWEEKLY/MONTHLY) into persisted events."""
        raw_s = str(start_iso or "").strip().replace("Z", "")
        dt0 = _dt.datetime.fromisoformat(raw_s)
        dur = max(5, min(1440, int(duration_min or 60)))
        cnt = max(1, min(52, int(count or 1)))
        fq = str(freq or "WEEKLY").strip().upper()
        series_id = f"ser_{uuid.uuid4().hex[:10]}"
        event_ids: list[int] = []
        occurrences: list[dict[str, str]] = []
        cur = dt0
        for i in range(cnt):
            dt_end = cur + _dt.timedelta(minutes=dur)
            uid = f"{series_id}_{i + 1:02d}@hms-email"
            desc_full = f"{description}\n[RRULE:FREQ={fq};SERIES={series_id}]".strip()
            cur_q = self.conn.execute(
                "INSERT INTO events(uid, summary, dtstart, dtend, location, description) VALUES (?,?,?,?,?,?)",
                (uid, str(summary), cur.isoformat(timespec="seconds"), dt_end.isoformat(timespec="seconds"), str(location), desc_full),
            )
            event_ids.append(int(cur_q.lastrowid or 0))
            occurrences.append({
                "uid": uid,
                "dtstart": cur.isoformat(timespec="seconds"),
                "dtend": dt_end.isoformat(timespec="seconds"),
            })
            if fq == "DAILY":
                cur = cur + _dt.timedelta(days=1)
            elif fq == "BIWEEKLY":
                cur = cur + _dt.timedelta(days=14)
            elif fq == "MONTHLY":
                cur = add_months(dt0, i + 1)
            else:
                cur = cur + _dt.timedelta(days=7)
        self.conn.commit()
        return {
            "series_id": series_id,
            "summary": str(summary),
            "freq": fq,
            "count": len(event_ids),
            "event_ids": event_ids,
            "occurrences": occurrences,
        }

    def generate_email_thread_conversation_tree(self, *, folder: str | None = None) -> dict[str, Any]:
        """Group messages into chronological conversation threads using normalized subjects."""
        if folder:
            rows = self.conn.execute(
                "SELECT id, folder, subject, sender, recipients, sent_at, is_read, flagged "
                "FROM messages WHERE folder = ? ORDER BY sent_at ASC, id ASC",
                (folder,),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT id, folder, subject, sender, recipients, sent_at, is_read, flagged "
                "FROM messages ORDER BY sent_at ASC, id ASC"
            ).fetchall()
        groups: dict[str, list[dict[str, Any]]] = {}
        for r in rows:
            subj = str(r["subject"] or "")
            try:
                norm = str(hms_office_core.outlok_normalize_thread_subject(subj)).strip().lower()
            except Exception:
                norm = re.sub(r"^(?:(?:re|fwd|fw)\s*:\s*)+", "", subj, flags=re.IGNORECASE).strip().lower()
            key = norm or f"msg-{r['id']}"
            groups.setdefault(key, []).append({
                "id": int(r["id"]),
                "folder": str(r["folder"]),
                "subject": subj,
                "sender": str(r["sender"] or ""),
                "recipients": str(r["recipients"] or ""),
                "sent_at": str(r["sent_at"] or ""),
                "is_read": bool(r["is_read"]),
                "flagged": bool(r["flagged"]),
            })
        threads: list[dict[str, Any]] = []
        for key, msgs in groups.items():
            parts = sorted({m["sender"] for m in msgs if m["sender"]})
            threads.append({
                "thread_key": key,
                "root_subject": msgs[0]["subject"],
                "message_count": len(msgs),
                "unread_count": sum(1 for m in msgs if not m["is_read"]),
                "participants": parts,
                "messages": msgs,
            })
        threads.sort(key=lambda t: (-t["message_count"], t["thread_key"]))
        return {
            "folder": folder or "ALL",
            "thread_count": len(threads),
            "total_messages": len(rows),
            "threads": threads,
        }

    def schedule_delayed_draft_send(
        self,
        subject: str,
        recipients: str,
        body: str,
        send_at_iso: str,
        *,
        now_iso: str | None = None,
    ) -> dict[str, Any]:
        """Queue a delayed-send email draft and automatically dispatch if send_at <= now."""
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS scheduled_sends (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                message_id INTEGER NOT NULL,
                subject TEXT NOT NULL,
                recipients TEXT NOT NULL,
                send_at TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'scheduled'
            )
            """
        )
        send_dt = _dt.datetime.fromisoformat(str(send_at_iso).strip().replace("Z", ""))
        now_dt = (
            _dt.datetime.fromisoformat(str(now_iso).strip().replace("Z", ""))
            if now_iso
            else _dt.datetime.now()
        )
        due = send_dt <= now_dt
        folder = "Sent" if due else "Outbox"
        status = "sent" if due else "scheduled"
        uid = f"sched_{uuid.uuid4().hex[:10]}@hms-email"
        cur_m = self.conn.execute(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_html, is_read, flagged) "
            "VALUES (?,?,?,?,?,?,?,0,1,0)",
            (uid, folder, str(subject), "me@hms.pro.vn", str(recipients), send_dt.isoformat(timespec="seconds"), str(body)),
        )
        msg_id = int(cur_m.lastrowid or 0)
        cur_s = self.conn.execute(
            "INSERT INTO scheduled_sends(message_id, subject, recipients, send_at, status) VALUES (?,?,?,?,?)",
            (msg_id, str(subject), str(recipients), send_dt.isoformat(timespec="seconds"), status),
        )
        sched_id = int(cur_s.lastrowid or 0)
        self.conn.commit()
        return {
            "schedule_id": sched_id,
            "message_id": msg_id,
            "folder": folder,
            "status": status,
            "send_at": send_dt.isoformat(timespec="seconds"),
            "subject": str(subject),
            "recipients": str(recipients),
        }

    def audit_mailbox_storage_quota_report(self, *, quota_mb: float = 50.0) -> dict[str, Any]:
        """Calculate per-folder storage consumption, largest messages, and quota status."""
        q_mb = max(0.1, float(quota_mb or 50.0))
        rows = self.conn.execute(
            "SELECT id, folder, subject, sender, body, attachments_json FROM messages"
        ).fetchall()
        folder_map: dict[str, dict[str, int]] = {}
        msg_sizes: list[dict[str, Any]] = []
        total_bytes = 0
        for r in rows:
            sz = (
                len(str(r["subject"] or "").encode("utf-8"))
                + len(str(r["body"] or "").encode("utf-8"))
                + len(str(r["attachments_json"] or "").encode("utf-8"))
            )
            total_bytes += sz
            fld = str(r["folder"] or "Inbox")
            ent = folder_map.setdefault(fld, {"count": 0, "bytes": 0})
            ent["count"] += 1
            ent["bytes"] += sz
            msg_sizes.append({"id": int(r["id"]), "folder": fld, "subject": str(r["subject"] or ""), "bytes": sz})
        msg_sizes.sort(key=lambda m: (-m["bytes"], m["id"]))
        used_mb = round(total_bytes / (1024.0 * 1024.0), 4)
        used_pct = round(100.0 * used_mb / q_mb, 2)
        status = "over_quota" if used_pct >= 100.0 else ("warning" if used_pct >= 80.0 else "ok")
        return {
            "quota_mb": q_mb,
            "used_bytes": total_bytes,
            "used_mb": used_mb,
            "used_pct": used_pct,
            "status": status,
            "total_messages": len(rows),
            "folders": folder_map,
            "largest_messages": msg_sizes[:10],
        }

    # ── Round 36 Outlook/PIM Parity: Email Templates, VIP Senders Digest, ICS Calendar Bundle & Follow-up Flags ──

    def create_and_apply_email_template(
        self,
        name: str,
        subject_tpl: str,
        body_tpl: str,
        *,
        variables: dict[str, Any] | None = None,
        save_draft: bool = False,
        recipients: str = "",
        category: str = "General",
    ) -> dict[str, Any]:
        """Store a reusable email template in email_templates and render {{variable}} substitutions (optionally saving a Draft)."""
        tname = str(name or "").strip()
        if not tname:
            raise ValueError("Template name is required")
        self.conn.execute(
            "INSERT OR REPLACE INTO email_templates(name, subject, body, default_to, category) VALUES (?,?,?,?,?)",
            (tname, str(subject_tpl), str(body_tpl), str(recipients or "").strip(), str(category or "General").strip()),
        )
        rendered_subj = str(subject_tpl)
        rendered_body = str(body_tpl)
        for k, v in (variables or {}).items():
            tok = "{{" + str(k) + "}}"
            rendered_subj = rendered_subj.replace(tok, str(v))
            rendered_body = rendered_body.replace(tok, str(v))
        draft_id = 0
        if save_draft:
            uid = f"tpl_{uuid.uuid4().hex[:10]}@hms-email"
            now_s = _dt.datetime.now().isoformat(timespec="seconds")
            cur = self.conn.execute(
                "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_html, is_read, flagged) "
                "VALUES (?,?,?,?,?,?,?,0,1,0)",
                (uid, "Drafts", rendered_subj, "me@hms.pro.vn", str(recipients), now_s, rendered_body),
            )
            draft_id = int(cur.lastrowid or 0)
        self.conn.commit()
        return {
            "template_name": tname,
            "rendered_subject": rendered_subj,
            "rendered_body": rendered_body,
            "draft_id": draft_id,
            "saved_draft": bool(save_draft),
        }

    def manage_vip_senders_and_digest(
        self,
        action: str = "list",
        *,
        email: str = "",
        display_name: str = "",
    ) -> dict[str, Any]:
        """Manage VIP senders list ('add', 'remove', 'list', 'digest') and prioritize VIP inbox digest."""
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS vip_senders (
                email TEXT PRIMARY KEY,
                display_name TEXT NOT NULL DEFAULT '',
                added_at TEXT NOT NULL
            )
            """
        )
        act = str(action or "list").strip().lower()
        em = str(email or "").strip().lower()
        if act == "add" and em:
            self.conn.execute(
                "INSERT OR REPLACE INTO vip_senders(email, display_name, added_at) VALUES (?,?,datetime('now'))",
                (em, str(display_name or em).strip()),
            )
            self.conn.commit()
        elif act == "remove" and em:
            self.conn.execute("DELETE FROM vip_senders WHERE lower(email) = ?", (em,))
            self.conn.commit()

        vips = [
            {"email": str(r["email"]), "display_name": str(r["display_name"]), "added_at": str(r["added_at"])}
            for r in self.conn.execute("SELECT email, display_name, added_at FROM vip_senders ORDER BY email ASC").fetchall()
        ]
        vip_set = {v["email"].lower() for v in vips}
        digest: list[dict[str, Any]] = []
        if vip_set:
            rows = self.conn.execute(
                "SELECT id, folder, subject, sender, sent_at, is_read, flagged FROM messages ORDER BY sent_at DESC, id DESC"
            ).fetchall()
            for r in rows:
                snd = str(r["sender"] or "").strip().lower()
                if any(ve in snd for ve in vip_set):
                    digest.append({
                        "id": int(r["id"]),
                        "folder": str(r["folder"]),
                        "subject": str(r["subject"] or ""),
                        "sender": str(r["sender"] or ""),
                        "sent_at": str(r["sent_at"] or ""),
                        "is_read": bool(r["is_read"]),
                        "flagged": bool(r["flagged"]),
                    })
        return {
            "action": act,
            "vip_count": len(vips),
            "vips": vips,
            "digest_count": len(digest),
            "unread_vip_count": sum(1 for m in digest if not m["is_read"]),
            "digest": digest,
        }

    def export_calendar_events_to_ics_bundle(self, dest_ics: str | Path) -> dict[str, Any]:
        """Export all calendar events to an RFC 5545 VCALENDAR .ics bundle."""
        rows = self.conn.execute(
            "SELECT id, uid, summary, dtstart, dtend, location, description, rrule, exdates, status FROM events ORDER BY dtstart ASC, id ASC"
        ).fetchall()
        lines = [
            "BEGIN:VCALENDAR",
            "VERSION:2.0",
            "PRODID:-//HMS Enterprise//HMS-EMAIL//EN",
            "CALSCALE:GREGORIAN",
        ]
        for r in rows:
            uid = str(r["uid"] or f"ev-{r['id']}@hms-email")
            lines.extend([
                "BEGIN:VEVENT",
                f"UID:{uid}",
                f"DTSTAMP:{_ics_stamp()}",
                *_ics_event_times(r, "20261201T090000Z"),
                f"SUMMARY:{_ics_escape(str(r['summary'] or ''))}",
                f"LOCATION:{_ics_escape(str(r['location'] or ''))}",
                f"DESCRIPTION:{_ics_escape(str(r['description'] or ''))}",
                *_ics_status(r),
                "END:VEVENT",
            ])
        lines.append("END:VCALENDAR")
        content = "\r\n".join(lines) + "\r\n"
        out_p = Path(dest_ics)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(content, encoding="utf-8", newline="")
        return {
            "path": str(out_p),
            "exported_count": len(rows),
            "ics_bytes": len(content.encode("utf-8")),
        }

    def import_calendar_ics_bundle(self, src_ics: str | Path) -> dict[str, Any]:
        """Import RFC 5545 VEVENT entries from an .ics bundle with UID deduplication."""
        def _parse_ics_dt(raw: str) -> str:
            d = re.sub(r"[^0-9]", "", _ics_local_iso(raw))
            if len(d) >= 14:
                return f"{d[0:4]}-{d[4:6]}-{d[6:8]}T{d[8:10]}:{d[10:12]}:{d[12:14]}"
            if len(d) >= 8:
                return f"{d[0:4]}-{d[4:6]}-{d[6:8]}T09:00:00"
            return "2026-12-01T09:00:00"

        text, skipped_days = read_calendar(Path(src_ics).read_text(encoding="utf-8", errors="replace"))
        imported = 0
        skipped = 0
        in_ev = False
        in_alarm = False
        uids: set[str] = set()
        cur_ev: dict[str, str] = {}
        for raw_ln in text.splitlines():
            ln = raw_ln.strip()
            if ln == "BEGIN:VEVENT":
                in_ev = True
                cur_ev = {}
            elif ln == "END:VEVENT" and in_ev:
                in_ev = False
                uid = cur_ev.get("UID") or f"imp_{uuid.uuid4().hex[:10]}@hms-email"
                uids.add(uid)
                exists = self.conn.execute("SELECT 1 FROM events WHERE uid = ?", (uid,)).fetchone()
                if exists:
                    skipped += 1
                    continue
                self.conn.execute(
                    "INSERT INTO events(uid, summary, dtstart, dtend, location, description, rrule, status) VALUES (?,?,?,?,?,?,?,?)",
                    (
                        uid,
                        _ics_unescape(cur_ev.get("SUMMARY", "Untitled Event")),
                        _parse_ics_dt(cur_ev.get("DTSTART", "")),
                        _parse_ics_dt(cur_ev.get("DTEND", cur_ev.get("DTSTART", ""))),
                        _ics_unescape(cur_ev.get("LOCATION", "")),
                        _ics_unescape(cur_ev.get("DESCRIPTION", "")),
                        cur_ev.get("RRULE", ""),
                        cur_ev.get("STATUS", "").upper() or "CONFIRMED",
                    ),
                )
                imported += 1
            elif ln in ("BEGIN:VALARM", "END:VALARM"):
                in_alarm = ln == "BEGIN:VALARM"
            elif in_ev and not in_alarm and ":" in ln:
                k_raw, val = ln.split(":", 1)
                k = k_raw.split(";", 1)[0].strip().upper()
                cur_ev[k] = val.strip()
        self._skip_occurrences(skipped_days, uids)
        return {
            "path": str(src_ics),
            "imported_count": imported,
            "skipped_duplicates": skipped,
        }

    def manage_follow_up_flags_and_reminders(
        self,
        *,
        action: str = "list",
        message_id: int | None = None,
        due_iso: str = "",
        note: str = "",
    ) -> dict[str, Any]:
        """Manage Outlook-style follow-up flags with due dates and completion tracking."""
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS follow_up_flags (
                message_id INTEGER PRIMARY KEY,
                due_iso TEXT NOT NULL DEFAULT '',
                note TEXT NOT NULL DEFAULT '',
                status TEXT NOT NULL DEFAULT 'open',
                updated_at TEXT NOT NULL
            )
            """
        )
        act = str(action or "list").strip().lower()
        if act == "set" and message_id is not None:
            mid = int(message_id)
            self.conn.execute(
                "INSERT OR REPLACE INTO follow_up_flags(message_id, due_iso, note, status, updated_at) VALUES (?,?,?,'open',datetime('now'))",
                (mid, str(due_iso).strip(), str(note).strip()),
            )
            self.conn.execute("UPDATE messages SET flagged = 1 WHERE id = ?", (mid,))
            self.conn.commit()
        elif act == "complete" and message_id is not None:
            mid = int(message_id)
            self.conn.execute(
                "UPDATE follow_up_flags SET status = 'completed', updated_at = datetime('now') WHERE message_id = ?",
                (mid,),
            )
            self.conn.execute("UPDATE messages SET flagged = 0 WHERE id = ?", (mid,))
            self.conn.commit()
        elif act == "clear" and message_id is not None:
            mid = int(message_id)
            self.conn.execute("DELETE FROM follow_up_flags WHERE message_id = ?", (mid,))
            self.conn.execute("UPDATE messages SET flagged = 0 WHERE id = ?", (mid,))
            self.conn.commit()

        rows = self.conn.execute(
            "SELECT f.message_id, f.due_iso, f.note, f.status, m.subject, m.sender "
            "FROM follow_up_flags f LEFT JOIN messages m ON m.id = f.message_id "
            "ORDER BY f.status DESC, f.due_iso ASC, f.message_id ASC"
        ).fetchall()
        items = [
            {
                "message_id": int(r["message_id"]),
                "due_iso": str(r["due_iso"] or ""),
                "note": str(r["note"] or ""),
                "status": str(r["status"] or "open"),
                "subject": str(r["subject"] or ""),
                "sender": str(r["sender"] or ""),
            }
            for r in rows
        ]
        return {
            "action": act,
            "total_flags": len(items),
            "open_count": sum(1 for it in items if it["status"] == "open"),
            "completed_count": sum(1 for it in items if it["status"] == "completed"),
            "items": items,
        }

    # ── Round 37 Outlook/PIM Parity: Sender Sweep, Multi-Attendee Free/Busy Matrix, Send-As Aliases & Action-Item Digest ──

    def create_and_run_sender_sweep_keep_latest(
        self,
        sender_pattern: str,
        *,
        keep_latest: int = 1,
        source_folder: str = "Inbox",
        action: str = "archive",
        target_folder: str = "Archive",
    ) -> dict[str, Any]:
        """Outlook-style Sender Sweep: keep only the newest N messages from a sender and archive/move/delete older ones."""
        pat = str(sender_pattern or "").strip().lower()
        if not pat:
            raise ValueError("sender_pattern is required")
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS sender_sweep_rules (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                sender_pattern TEXT NOT NULL,
                keep_latest INTEGER NOT NULL DEFAULT 1,
                source_folder TEXT NOT NULL DEFAULT 'Inbox',
                action TEXT NOT NULL DEFAULT 'archive',
                target_folder TEXT NOT NULL DEFAULT 'Archive',
                last_run_at TEXT NOT NULL
            )
            """
        )
        keep_n = max(0, int(keep_latest))
        act = str(action or "archive").strip().lower()
        src_f = str(source_folder or "Inbox").strip()
        dst_f = str(target_folder or "Archive").strip()
        rows = self.conn.execute(
            "SELECT id, sender, sent_at FROM messages WHERE folder = ? ORDER BY sent_at DESC, id DESC",
            (src_f,),
        ).fetchall()
        matched = [int(r["id"]) for r in rows if pat in str(r["sender"] or "").lower()]
        kept_ids = matched[:keep_n]
        affected_ids = matched[keep_n:]
        for mid in affected_ids:
            if act == "delete":
                self.conn.execute("DELETE FROM messages WHERE id = ?", (mid,))
            else:
                self.conn.execute("UPDATE messages SET folder = ? WHERE id = ?", (dst_f, mid))
        cur = self.conn.execute(
            "INSERT INTO sender_sweep_rules(sender_pattern, keep_latest, source_folder, action, target_folder, last_run_at) "
            "VALUES (?,?,?,?,?,datetime('now'))",
            (pat, keep_n, src_f, act, dst_f),
        )
        self.conn.commit()
        return {
            "rule_id": int(cur.lastrowid or 0),
            "sender_pattern": pat,
            "keep_latest": keep_n,
            "source_folder": src_f,
            "action": act,
            "target_folder": dst_f,
            "matched_count": len(matched),
            "kept_ids": kept_ids,
            "affected_ids": affected_ids,
        }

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
        """Build a 30-min availability grid across local + external attendees and return common free meeting windows."""
        day_s = str(date_iso or "").strip()[:10]
        if len(day_s) != 10:
            raise ValueError("date_iso must be YYYY-MM-DD")
        step = max(15, min(120, int(slot_minutes)))
        start_m = max(0, min(23, int(work_start_hour))) * 60
        end_m = max(start_m + step, min(24 * 60, int(work_end_hour) * 60))

        def _parse_hhmm(raw: str) -> int | None:
            m = re.search(r"(\d{2}):(\d{2})", str(raw or ""))
            if not m:
                return None
            return int(m.group(1)) * 60 + int(m.group(2))

        busy_map: dict[str, list[tuple[int, int]]] = {}
        if include_local_calendar:
            me_busy: list[tuple[int, int]] = []
            for r in self.expand_recurring_events(day_s, day_s):
                if str(r.get("status") or "").upper() == "CANCELLED":
                    continue
                s_min = _parse_hhmm(str(r["dtstart"] or ""))
                e_min = _parse_hhmm(str(r["dtend"] or ""))
                if s_min is not None:
                    me_busy.append((s_min, e_min if (e_min is not None and e_min > s_min) else s_min + 60))
            busy_map["me"] = me_busy
        for att, windows in (attendee_schedules or {}).items():
            att_k = str(att or "").strip()
            if not att_k:
                continue
            parsed_w: list[tuple[int, int]] = []
            for s_raw, e_raw in windows or []:
                s_min = _parse_hhmm(s_raw)
                e_min = _parse_hhmm(e_raw)
                if s_min is not None and e_min is not None and e_min > s_min:
                    parsed_w.append((s_min, e_min))
            busy_map[att_k] = parsed_w

        attendees = list(busy_map.keys())
        slots: list[dict[str, Any]] = []
        common_free: list[str] = []
        cur_m = start_m
        while cur_m + step <= end_m:
            nxt_m = cur_m + step
            lbl = f"{cur_m // 60:02d}:{cur_m % 60:02d}-{nxt_m // 60:02d}:{nxt_m % 60:02d}"
            busy_who: list[str] = []
            for att in attendees:
                if any(not (e <= cur_m or s >= nxt_m) for s, e in busy_map[att]):
                    busy_who.append(att)
            all_free = len(busy_who) == 0
            if all_free:
                common_free.append(lbl)
            slots.append({
                "slot": lbl,
                "all_free": all_free,
                "busy_attendees": busy_who,
                "free_count": len(attendees) - len(busy_who),
            })
            cur_m = nxt_m
        return {
            "date": day_s,
            "attendees": attendees,
            "slot_minutes": step,
            "total_slots": len(slots),
            "common_free_count": len(common_free),
            "common_free_slots": common_free,
            "best_slot": common_free[0] if common_free else "",
            "slots": slots,
        }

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
        """Manage Send-As email aliases ('add', 'remove', 'list', 'resolve') with per-recipient-domain persona routing."""
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS email_aliases (
                alias_email TEXT PRIMARY KEY,
                display_name TEXT NOT NULL DEFAULT '',
                reply_to TEXT NOT NULL DEFAULT '',
                default_domain TEXT NOT NULL DEFAULT '',
                is_default INTEGER NOT NULL DEFAULT 0
            )
            """
        )
        act = str(action or "list").strip().lower()
        em = str(alias_email or "").strip().lower()
        if act == "add" and em:
            if is_default:
                self.conn.execute("UPDATE email_aliases SET is_default = 0")
            self.conn.execute(
                "INSERT OR REPLACE INTO email_aliases(alias_email, display_name, reply_to, default_domain, is_default) VALUES (?,?,?,?,?)",
                (
                    em,
                    str(display_name or em).strip(),
                    str(reply_to or em).strip().lower(),
                    str(default_domain or "").strip().lower().lstrip("@"),
                    1 if is_default else 0,
                ),
            )
            self.conn.commit()
        elif act == "remove" and em:
            self.conn.execute("DELETE FROM email_aliases WHERE lower(alias_email) = ?", (em,))
            self.conn.commit()

        profiles = [
            {
                "alias_email": str(r["alias_email"]),
                "display_name": str(r["display_name"]),
                "reply_to": str(r["reply_to"]),
                "default_domain": str(r["default_domain"]),
                "is_default": bool(r["is_default"]),
            }
            for r in self.conn.execute(
                "SELECT alias_email, display_name, reply_to, default_domain, is_default FROM email_aliases ORDER BY is_default DESC, alias_email ASC"
            ).fetchall()
        ]
        resolved: dict[str, Any] | None = None
        if act == "resolve" or recipient_email:
            rcpt = str(recipient_email or "").strip().lower()
            rcpt_dom = rcpt.split("@", 1)[1] if "@" in rcpt else ""
            if rcpt_dom:
                resolved = next((p for p in profiles if p["default_domain"] and p["default_domain"] == rcpt_dom), None)
            if resolved is None:
                resolved = next((p for p in profiles if p["is_default"]), profiles[0] if profiles else None)
        return {
            "action": act,
            "profile_count": len(profiles),
            "profiles": profiles,
            "resolved_profile": resolved,
        }

    def generate_action_item_digest_from_mailbox(
        self,
        *,
        folder: str = "Inbox",
        unread_only: bool = False,
    ) -> dict[str, Any]:
        """Extract actionable tasks, owners, priority flags, and ISO deadlines from mailbox messages."""
        sql = "SELECT id, subject, sender, sent_at, body, is_read, flagged FROM messages WHERE folder = ?"
        params: list[Any] = [str(folder or "Inbox")]
        if unread_only:
            sql += " AND is_read = 0"
        sql += " ORDER BY sent_at DESC, id DESC"
        rows = self.conn.execute(sql, params).fetchall()
        cue_rx = re.compile(r"\b(TODO|ACTION|PLEASE|URGENT|DEADLINE|APPROVE|REVIEW|CONFIRM|SEND|SUBMIT|FIX)\b", re.IGNORECASE)
        date_rx = re.compile(r"\b(20\d{2}-\d{2}-\d{2}|EOD|COB|ASAP)\b", re.IGNORECASE)
        urgent_rx = re.compile(r"\b(URGENT|ASAP|CRITICAL|P0|BLOCKER|DEADLINE)\b", re.IGNORECASE)
        items: list[dict[str, Any]] = []
        for r in rows:
            subj = str(r["subject"] or "")
            body = str(r["body"] or "")
            lines = [ln.strip() for ln in body.splitlines() if ln.strip()]
            matched_lines = [ln for ln in lines if cue_rx.search(ln)]
            if not matched_lines and cue_rx.search(subj):
                matched_lines = [subj]
            for ln in matched_lines[:3]:
                dm = date_rx.search(ln) or date_rx.search(subj)
                prio = "high" if (bool(r["flagged"]) or urgent_rx.search(ln) or urgent_rx.search(subj)) else "normal"
                items.append({
                    "message_id": int(r["id"]),
                    "subject": subj,
                    "sender": str(r["sender"] or ""),
                    "action_text": ln[:200],
                    "deadline": dm.group(1) if dm else "",
                    "priority": prio,
                })
        return {
            "folder": str(folder or "Inbox"),
            "messages_scanned": len(rows),
            "action_item_count": len(items),
            "high_priority_count": sum(1 for it in items if it["priority"] == "high"),
            "items": items,
        }

    # ── Round 38 Outlook/PIM Parity: Out-of-Office Auto-Responder, Shared Mailbox Delegation, Response SLA Metrics & Phishing Scorer ──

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
        """Persist Out-of-Office automatic reply window/templates with anti-loop sender deduplication."""
        import datetime as _dt

        self.conn.execute(
            "CREATE TABLE IF NOT EXISTS ooo_settings ("
            "id INTEGER PRIMARY KEY CHECK (id = 1), "
            "enabled INTEGER NOT NULL, "
            "start_iso TEXT NOT NULL, "
            "end_iso TEXT NOT NULL, "
            "internal_message TEXT NOT NULL, "
            "external_message TEXT NOT NULL, "
            "reply_external INTEGER NOT NULL, "
            "internal_domain TEXT NOT NULL)"
        )
        self.conn.execute(
            "CREATE TABLE IF NOT EXISTS ooo_reply_log ("
            "sender TEXT PRIMARY KEY, "
            "replied_at TEXT NOT NULL, "
            "audience TEXT NOT NULL, "
            "message TEXT NOT NULL)"
        )
        dom = str(internal_domain or "hms.pro.vn").strip().lower().lstrip("@")
        int_msg = str(internal_message or "I am currently out of the office with limited access to email.").strip()
        ext_msg = str(external_message or int_msg).strip()
        st = str(start_iso or "").strip()
        en = str(end_iso or "").strip()
        self.conn.execute(
            "INSERT OR REPLACE INTO ooo_settings "
            "(id, enabled, start_iso, end_iso, internal_message, external_message, reply_external, internal_domain) "
            "VALUES (1, ?, ?, ?, ?, ?, ?, ?)",
            (1 if enabled else 0, st, en, int_msg, ext_msg, 1 if reply_external else 0, dom),
        )
        self.conn.commit()

        sim_res: dict[str, Any] | None = None
        sender = str(simulate_incoming_sender or "").strip().lower()
        if sender:
            now_s = str(simulate_now_iso or _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S")).strip()
            in_window = True
            if st and now_s < st:
                in_window = False
            if en and now_s > en:
                in_window = False
            s_dom = sender.split("@", 1)[1] if "@" in sender else ""
            is_internal = bool(dom and s_dom == dom)
            prev = self.conn.execute("SELECT replied_at FROM ooo_reply_log WHERE sender = ?", (sender,)).fetchone()
            if not enabled:
                sim_res = {"sent": False, "reason": "disabled", "sender": sender}
            elif not in_window:
                sim_res = {"sent": False, "reason": "outside_window", "sender": sender}
            elif (not is_internal) and (not reply_external):
                sim_res = {"sent": False, "reason": "external_disabled", "sender": sender}
            elif prev is not None:
                sim_res = {"sent": False, "reason": "already_replied_dedup", "sender": sender}
            else:
                aud = "internal" if is_internal else "external"
                body_use = int_msg if is_internal else ext_msg
                self.conn.execute(
                    "INSERT INTO ooo_reply_log(sender, replied_at, audience, message) VALUES (?, ?, ?, ?)",
                    (sender, now_s, aud, body_use),
                )
                self.conn.commit()
                sim_res = {"sent": True, "audience": aud, "sender": sender, "reply_body": body_use}

        replied_n = int(self.conn.execute("SELECT COUNT(*) FROM ooo_reply_log").fetchone()[0] or 0)
        return {
            "enabled": bool(enabled),
            "start_iso": st,
            "end_iso": en,
            "internal_message": int_msg,
            "external_message": ext_msg,
            "reply_external": bool(reply_external),
            "internal_domain": dom,
            "logged_auto_replies": replied_n,
            "simulation": sim_res,
        }

    def create_shared_mailbox_delegation_rule(
        self,
        mailbox_email: str,
        delegate_email: str,
        *,
        permission: str = "send_as",
        folder_scope: str = "All",
        active: bool = True,
    ) -> dict[str, Any]:
        """Configure shared-mailbox delegation rules (read_only, send_on_behalf, send_as, full_access)."""
        self.conn.execute(
            "CREATE TABLE IF NOT EXISTS mailbox_delegations ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT, "
            "mailbox_email TEXT NOT NULL, "
            "delegate_email TEXT NOT NULL, "
            "permission TEXT NOT NULL, "
            "folder_scope TEXT NOT NULL, "
            "active INTEGER NOT NULL DEFAULT 1, "
            "UNIQUE(mailbox_email, delegate_email))"
        )
        mb = str(mailbox_email or "").strip().lower()
        dg = str(delegate_email or "").strip().lower()
        if not mb or not dg:
            raise ValueError("Both mailbox_email and delegate_email are required")
        perm = str(permission or "send_as").strip().lower()
        if perm not in ("read_only", "send_on_behalf", "send_as", "full_access"):
            perm = "send_as"
        scope = str(folder_scope or "All").strip() or "All"
        self.conn.execute(
            "INSERT OR REPLACE INTO mailbox_delegations (mailbox_email, delegate_email, permission, folder_scope, active) "
            "VALUES (?, ?, ?, ?, ?)",
            (mb, dg, perm, scope, 1 if active else 0),
        )
        self.conn.commit()
        rows = self.conn.execute(
            "SELECT mailbox_email, delegate_email, permission, folder_scope, active "
            "FROM mailbox_delegations WHERE mailbox_email = ? ORDER BY delegate_email",
            (mb,),
        ).fetchall()
        delegates = [
            {
                "mailbox_email": str(r["mailbox_email"]),
                "delegate_email": str(r["delegate_email"]),
                "permission": str(r["permission"]),
                "folder_scope": str(r["folder_scope"]),
                "active": bool(r["active"]),
            }
            for r in rows
        ]
        return {
            "mailbox_email": mb,
            "delegate_email": dg,
            "permission": perm,
            "folder_scope": scope,
            "active": bool(active),
            "delegate_count": len(delegates),
            "delegates": delegates,
        }

    def compute_email_response_sla_metrics(
        self,
        *,
        sla_target_minutes: int = 240,
        folder: str = "Inbox",
    ) -> dict[str, Any]:
        """Measure thread response latency between incoming messages and Sent replies against an SLA target."""
        import datetime as _dt

        def _norm_subj(s: str) -> str:
            t = str(s or "").strip()
            while True:
                nt = re.sub(r"^(re|fw|fwd)\s*:\s*", "", t, flags=re.IGNORECASE).strip()
                if nt == t:
                    break
                t = nt
            return t.lower()

        def _parse_ts(raw: str) -> _dt.datetime | None:
            s = str(raw or "").strip().replace("Z", "")
            for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%dT%H:%M", "%Y-%m-%d"):
                try:
                    return _dt.datetime.strptime(s[: len(fmt) + 2].strip(), fmt)
                except ValueError:
                    continue
            return None

        target = max(1, int(sla_target_minutes))
        in_rows = self.conn.execute(
            "SELECT id, subject, sender, sent_at FROM messages WHERE folder = ? ORDER BY sent_at ASC, id ASC",
            (str(folder or "Inbox"),),
        ).fetchall()
        sent_rows = self.conn.execute(
            "SELECT id, subject, sent_at FROM messages WHERE folder = 'Sent' ORDER BY sent_at ASC, id ASC"
        ).fetchall()
        sent_by_key: dict[str, list[_dt.datetime]] = {}
        for sr in sent_rows:
            ts = _parse_ts(str(sr["sent_at"] or ""))
            if ts is not None:
                sent_by_key.setdefault(_norm_subj(str(sr["subject"] or "")), []).append(ts)

        latencies: list[float] = []
        breached: list[dict[str, Any]] = []
        replied_count = 0
        for ir in in_rows:
            key = _norm_subj(str(ir["subject"] or ""))
            in_ts = _parse_ts(str(ir["sent_at"] or ""))
            if not key or in_ts is None:
                continue
            cand = [t for t in sent_by_key.get(key, []) if t >= in_ts]
            if not cand:
                continue
            first_reply = min(cand)
            mins = round((first_reply - in_ts).total_seconds() / 60.0, 2)
            latencies.append(mins)
            replied_count += 1
            if mins > target:
                breached.append({
                    "message_id": int(ir["id"]),
                    "subject": str(ir["subject"] or ""),
                    "sender": str(ir["sender"] or ""),
                    "response_minutes": mins,
                    "sla_target_minutes": target,
                })
        lat_sorted = sorted(latencies)
        n = len(lat_sorted)
        avg_m = round(sum(lat_sorted) / n, 2) if n else 0.0
        med_m = round(lat_sorted[n // 2], 2) if n else 0.0
        p90_m = round(lat_sorted[min(n - 1, int(n * 0.9))], 2) if n else 0.0
        within_n = n - len(breached)
        within_pct = round((within_n / n) * 100.0, 1) if n else 100.0
        return {
            "folder": str(folder or "Inbox"),
            "sla_target_minutes": target,
            "incoming_scanned": len(in_rows),
            "replied_threads": replied_count,
            "within_sla_count": within_n,
            "breached_count": len(breached),
            "within_sla_pct": within_pct,
            "avg_response_minutes": avg_m,
            "median_response_minutes": med_m,
            "p90_response_minutes": p90_m,
            "breached_threads": breached,
        }

    def quarantine_and_score_phishing_signals(
        self,
        *,
        folder: str = "Inbox",
        quarantine_threshold: int = 60,
        move_to_quarantine: bool = True,
    ) -> dict[str, Any]:
        """Score mailbox messages on concrete phishing heuristics and optionally quarantine high-risk items."""
        thresh = max(10, min(100, int(quarantine_threshold)))
        rows = self.conn.execute(
            "SELECT id, subject, sender, body, attachments_json FROM messages WHERE folder = ? ORDER BY id ASC",
            (str(folder or "Inbox"),),
        ).fetchall()
        suspicious_tlds = (".ru", ".tk", ".xyz", ".top", ".click", ".zip", ".mov")
        danger_exts = (".exe", ".scr", ".js", ".vbs", ".hta", ".bat", ".cmd", ".ps1")
        urgency_rx = re.compile(
            r"\b(verify your account|password expir|wire transfer|urgent action required|suspended|click here immediately|login credentials|gift card)\b",
            re.IGNORECASE,
        )
        ip_url_rx = re.compile(r"https?://\d{1,3}(?:\.\d{1,3}){3}", re.IGNORECASE)
        url_rx = re.compile(r"https?://([^\s/\"'<>]+)", re.IGNORECASE)

        scored: list[dict[str, Any]] = []
        quarantined_ids: list[int] = []
        for r in rows:
            mid = int(r["id"])
            subj = str(r["subject"] or "")
            sender = str(r["sender"] or "")
            body = str(r["body"] or "")
            raw_att = str(r["attachments_json"] or "")
            score = 0
            signals: list[str] = []

            low_sender = sender.lower()
            if any(tld in low_sender for tld in suspicious_tlds):
                score += 25
                signals.append("suspicious_sender_tld")
            if ("bank" in low_sender or "payroll" in low_sender or "microsoft" in low_sender or "ceo" in low_sender) and any(
                free in low_sender for free in ("@gmail.com", "@yahoo.com", "@hotmail.com", "verify-", "secure-")
            ):
                score += 30
                signals.append("brand_or_exec_spoof_domain")
            if urgency_rx.search(subj) or urgency_rx.search(body):
                score += 30
                signals.append("credential_or_urgency_lure")
            if ip_url_rx.search(body):
                score += 35
                signals.append("raw_ip_url")
            else:
                for host in url_rx.findall(body):
                    if any(host.lower().endswith(tld) for tld in suspicious_tlds):
                        score += 25
                        signals.append(f"suspicious_link_tld:{host.lower()}")
                        break
            if any(ext in raw_att.lower() for ext in danger_exts):
                score += 40
                signals.append("dangerous_executable_attachment")

            score = min(100, score)
            is_q = score >= thresh
            if is_q and move_to_quarantine:
                self.conn.execute("UPDATE messages SET folder = 'Quarantine' WHERE id = ?", (mid,))
                quarantined_ids.append(mid)
            scored.append({
                "message_id": mid,
                "subject": subj,
                "sender": sender,
                "risk_score": score,
                "quarantined": is_q and move_to_quarantine,
                "signals": signals,
            })
        if quarantined_ids:
            self.conn.commit()
        return {
            "folder": str(folder or "Inbox"),
            "threshold": thresh,
            "messages_scanned": len(rows),
            "quarantined_count": len(quarantined_ids),
            "quarantined_ids": quarantined_ids,
            "results": scored,
        }

    # ── Round 39 Outlook/PIM Parity: Focused/Other Inbox, Conditional View Rules, Multi-Attendee Free/Busy ICS & Retention MBOX Archive ──

    def classify_focused_and_other_inbox(
        self,
        *,
        vip_domains: list[str] | None = None,
        vip_senders: list[str] | None = None,
        override_message_bucket: dict[int, str] | None = None,
    ) -> dict[str, Any]:
        """Classify Inbox messages into Outlook Focused vs Other tabs with persisted per-message overrides and VIP domains."""
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_focused_overrides (
                message_id INTEGER PRIMARY KEY,
                bucket TEXT NOT NULL
            )
            """
        )
        for mid, bkt in (override_message_bucket or {}).items():
            b = "Focused" if str(bkt).strip().lower() == "focused" else "Other"
            self.conn.execute(
                "INSERT OR REPLACE INTO _hms_focused_overrides(message_id, bucket) VALUES (?, ?)",
                (int(mid), b),
            )
        if override_message_bucket:
            self.conn.commit()
        overrides = {
            int(r["message_id"]): str(r["bucket"])
            for r in self.conn.execute("SELECT message_id, bucket FROM _hms_focused_overrides").fetchall()
        }
        vip_dom_set = {str(d).strip().lower().lstrip("@") for d in (vip_domains or []) if str(d).strip()}
        vip_snd_set = {str(s).strip().lower() for s in (vip_senders or []) if str(s).strip()}
        known_contacts = {
            str(r["email"] or "").strip().lower()
            for r in self.conn.execute("SELECT email FROM contacts WHERE email != ''").fetchall()
        }
        rows = self.conn.execute(
            "SELECT id, subject, sender, body, flagged, is_read FROM messages WHERE folder='Inbox' ORDER BY id ASC"
        ).fetchall()
        promo_kw = ("unsubscribe", "newsletter", "digest", "promotion", "marketing", "noreply", "no-reply", "automated")
        direct_kw = ("action required", "urgent", "review", "approval", "deadline", "invoice", "contract", "meeting")
        focused: list[dict[str, Any]] = []
        other: list[dict[str, Any]] = []
        for r in rows:
            mid = int(r["id"])
            subj = str(r["subject"] or "")
            snd = str(r["sender"] or "")
            snd_l = snd.strip().lower()
            dom = snd_l.split("@")[-1] if "@" in snd_l else ""
            hay = f"{subj} {snd} {str(r['body'] or '')}".lower()
            if mid in overrides:
                bucket = overrides[mid]
                score = 95 if bucket == "Focused" else 15
                reason = "manual_override"
            else:
                score = 50
                if int(r["flagged"] or 0):
                    score += 30
                if snd_l in vip_snd_set or snd_l in known_contacts or (dom and dom in vip_dom_set):
                    score += 25
                if any(k in hay for k in direct_kw):
                    score += 18
                if any(k in hay for k in promo_kw):
                    score -= 42
                score = max(0, min(100, score))
                bucket = "Focused" if score >= 50 else "Other"
                reason = "vip_or_direct" if bucket == "Focused" else "bulk_or_automated"
            item = {"id": mid, "subject": subj, "sender": snd, "score": score, "bucket": bucket, "reason": reason}
            (focused if bucket == "Focused" else other).append(item)
        return {
            "total_inbox": len(rows),
            "focused_count": len(focused),
            "other_count": len(other),
            "focused": focused,
            "other": other,
        }

    def apply_conditional_formatting_view_rules(
        self,
        rules: list[dict[str, Any]] | None = None,
        *,
        folder: str = "Inbox",
    ) -> dict[str, Any]:
        """Persist Outlook View Conditional Formatting rules and evaluate computed highlight styles per message."""
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_view_format_rules (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT UNIQUE NOT NULL,
                condition_json TEXT NOT NULL,
                style_json TEXT NOT NULL,
                priority INTEGER NOT NULL DEFAULT 10
            )
            """
        )
        for idx, rule in enumerate(rules or []):
            rname = str(rule.get("name") or f"Rule {idx + 1}").strip()
            cond = {
                "sender_contains": str(rule.get("sender_contains") or "").strip(),
                "subject_contains": str(rule.get("subject_contains") or "").strip(),
                "unread_only": bool(rule.get("unread_only", False)),
                "flagged_only": bool(rule.get("flagged_only", False)),
            }
            style = {
                "color": str(rule.get("color") or "#185ABD").strip(),
                "bg_color": str(rule.get("bg_color") or "").strip(),
                "bold": bool(rule.get("bold", False)),
                "italic": bool(rule.get("italic", False)),
                "font_size_pt": int(rule.get("font_size_pt") or 10),
            }
            prio = int(rule.get("priority", idx + 1))
            self.conn.execute(
                "INSERT OR REPLACE INTO _hms_view_format_rules(name, condition_json, style_json, priority) VALUES (?, ?, ?, ?)",
                (rname, json.dumps(cond), json.dumps(style), prio),
            )
        if rules:
            self.conn.commit()
        active_rules = [
            {
                "name": str(r["name"]),
                "condition": json.loads(str(r["condition_json"] or "{}")),
                "style": json.loads(str(r["style_json"] or "{}")),
                "priority": int(r["priority"] or 10),
            }
            for r in self.conn.execute("SELECT name, condition_json, style_json, priority FROM _hms_view_format_rules ORDER BY priority ASC, id ASC").fetchall()
        ]
        msgs = self.conn.execute(
            "SELECT id, subject, sender, is_read, flagged FROM messages WHERE folder = ? ORDER BY id ASC",
            (str(folder or "Inbox"),),
        ).fetchall()
        styled: list[dict[str, Any]] = []
        matched_count = 0
        for m in msgs:
            applied_rule = ""
            applied_style: dict[str, Any] = {}
            for ar in active_rules:
                c = ar["condition"]
                if c.get("unread_only") and int(m["is_read"] or 0) != 0:
                    continue
                if c.get("flagged_only") and int(m["flagged"] or 0) == 0:
                    continue
                sc = str(c.get("sender_contains") or "").lower()
                if sc and sc not in str(m["sender"] or "").lower():
                    continue
                sbc = str(c.get("subject_contains") or "").lower()
                if sbc and sbc not in str(m["subject"] or "").lower():
                    continue
                applied_rule = ar["name"]
                applied_style = dict(ar["style"])
                break
            if applied_rule:
                matched_count += 1
            styled.append(
                {
                    "message_id": int(m["id"]),
                    "subject": str(m["subject"] or ""),
                    "matched_rule": applied_rule,
                    "style": applied_style,
                }
            )
        return {
            "folder": str(folder or "Inbox"),
            "rule_count": len(active_rules),
            "messages_evaluated": len(msgs),
            "matched_count": matched_count,
            "styled_messages": styled,
        }

    def find_meeting_free_busy_slots_ics(
        self,
        target_date_iso: str,
        *,
        duration_minutes: int = 30,
        work_start_hour: int = 9,
        work_end_hour: int = 17,
        external_ics_paths: list[str | Path] | None = None,
    ) -> dict[str, Any]:
        """Compute Scheduling Assistant free meeting slots merging local calendar events and external attendee .ics busy blocks."""
        import datetime as _dt

        day_s = str(target_date_iso or "").strip()[:10]
        day_d = _dt.datetime.strptime(day_s, "%Y-%m-%d").date()
        ws = _dt.datetime(day_d.year, day_d.month, day_d.day, max(0, min(22, int(work_start_hour))), 0)
        we = _dt.datetime(day_d.year, day_d.month, day_d.day, max(ws.hour + 1, min(23, int(work_end_hour))), 0)
        dur = max(15, min(240, int(duration_minutes or 30)))

        def _parse_any_dt(raw: str) -> _dt.datetime | None:
            s = _ics_local_iso(raw)
            if not s:
                return None
            digits = "".join(ch for ch in s if ch.isdigit())
            if len(digits) >= 14:
                return _dt.datetime.strptime(digits[:14], "%Y%m%d%H%M%S")
            if len(digits) >= 12:
                return _dt.datetime.strptime(digits[:12], "%Y%m%d%H%M")
            return None

        busy: list[tuple[_dt.datetime, _dt.datetime]] = []
        for ev in self._busy_events(day_d, day_d):
            ds = _parse_any_dt(str(ev["dtstart"] or ""))
            de = _parse_any_dt(str(ev["dtend"] or ""))
            if ds and de and de > ds:
                busy.append((max(ws, ds), min(we, de)))

        ext_events_loaded = 0
        for ics_p in (external_ics_paths or []):
            p = Path(ics_p)
            if not p.is_file():
                continue
            text, skipped = read_calendar(p.read_text(encoding="utf-8", errors="replace"))
            cur_s, cur_e, cur_rule, cur_uid = None, None, "", ""
            for ln in text.splitlines():
                up = ln.strip()
                if up.startswith("BEGIN:VEVENT"):
                    cur_s, cur_e, cur_rule, cur_uid = None, None, "", ""
                elif up.startswith("UID"):
                    cur_uid = up.split(":", 1)[-1].strip()
                elif up == "STATUS:CANCELLED":
                    cur_s = None
                elif up.startswith("RRULE:"):
                    cur_rule = up[6:]
                elif up.startswith("DTSTART"):
                    cur_s = _parse_any_dt(up.split(":", 1)[-1])
                elif up.startswith("DTEND"):
                    cur_e = _parse_any_dt(up.split(":", 1)[-1])
                elif up.startswith("END:VEVENT"):
                    if cur_s and cur_e and cur_e > cur_s:
                        for day in occurrence_dates(cur_rule, cur_s, day_d, _ics_local_iso):
                            if cur_rule and day.isoformat() in skipped.get(cur_uid, ()):
                                continue
                            occ_s = _dt.datetime.combine(day, cur_s.time())
                            occ_e = occ_s + (cur_e - cur_s)
                            if occ_e > ws and occ_s < we:
                                busy.append((max(ws, occ_s), min(we, occ_e)))
                                ext_events_loaded += 1

        busy = [(a, b) for a, b in busy if b > a]
        busy.sort(key=lambda t: t[0])
        merged: list[tuple[_dt.datetime, _dt.datetime]] = []
        for a, b in busy:
            if not merged or a > merged[-1][1]:
                merged.append((a, b))
            else:
                merged[-1] = (merged[-1][0], max(merged[-1][1], b))

        free_slots: list[dict[str, Any]] = []
        cur = ws
        for a, b in merged:
            if (a - cur).total_seconds() >= dur * 60:
                free_slots.append(
                    {
                        "start": cur.strftime("%H:%M"),
                        "end": a.strftime("%H:%M"),
                        "minutes": int((a - cur).total_seconds() // 60),
                    }
                )
            cur = max(cur, b)
        if (we - cur).total_seconds() >= dur * 60:
            free_slots.append(
                {
                    "start": cur.strftime("%H:%M"),
                    "end": we.strftime("%H:%M"),
                    "minutes": int((we - cur).total_seconds() // 60),
                }
            )
        return {
            "date": day_d.isoformat(),
            "duration_minutes": dur,
            "external_events_loaded": ext_events_loaded,
            "busy_blocks": [{"start": a.strftime("%H:%M"), "end": b.strftime("%H:%M")} for a, b in merged],
            "free_slots": free_slots,
            "free_slot_count": len(free_slots),
        }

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
        """Archive messages older than retention threshold to an RFC 4155 .mbox file and optionally move them to Archive."""
        import datetime as _dt

        ref_d = _dt.datetime.strptime(str(reference_date_iso or "2026-12-05")[:10], "%Y-%m-%d").date()
        cutoff_iso = (ref_d - _dt.timedelta(days=max(1, int(older_than_days)))).isoformat()
        rows = self.conn.execute(
            "SELECT id, subject, sender, recipients, sent_at, body FROM messages WHERE folder = ? ORDER BY id ASC",
            (str(source_folder or "Inbox"),),
        ).fetchall()
        matched = [r for r in rows if len(str(r["sent_at"] or "")[:10]) == 10 and str(r["sent_at"])[:10] < cutoff_iso]
        out_p = Path(dest_mbox)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        chunks: list[str] = []
        archived_ids: list[int] = []
        for r in matched:
            archived_ids.append(int(r["id"]))
            snd = str(r["sender"] or "unknown@hms.local").strip()
            rcp = str(r["recipients"] or "").strip()
            sbj = str(r["subject"] or "(No Subject)").strip()
            dt_s = str(r["sent_at"] or cutoff_iso).strip()
            body_lines = []
            for ln in str(r["body"] or "").splitlines():
                body_lines.append(f">{ln}" if ln.startswith("From ") else ln)
            chunks.append(
                f"From {snd} {dt_s}\n"
                f"From: {snd}\n"
                f"To: {rcp}\n"
                f"Subject: {sbj}\n"
                f"Date: {dt_s}\n"
                f"X-HMS-Message-ID: {int(r['id'])}\n\n"
                + "\n".join(body_lines)
                + "\n\n"
            )
        out_p.write_text("".join(chunks), encoding="utf-8")
        if archived_ids and move_to_archive:
            ph = ",".join("?" for _ in archived_ids)
            self.conn.execute(
                f"UPDATE messages SET folder = ? WHERE id IN ({ph})",
                [str(archive_folder or "Archive"), *archived_ids],
            )
            self.conn.commit()
        return {
            "path": str(out_p),
            "cutoff_date": cutoff_iso,
            "archived_count": len(archived_ids),
            "archived_ids": archived_ids,
            "moved_to_folder": str(archive_folder or "Archive") if (archived_ids and move_to_archive) else "",
            "mbox_bytes": out_p.stat().st_size if out_p.exists() else 0,
        }

    # ── Round 40 Outlook/PIM Parity: Conversation Tree, RRULE Recurrence, Contact Dedup Merge & Compliance Manifest ──

    def build_conversation_thread_tree_view(self, *, folder: str = "") -> dict[str, Any]:
        """Group messages into hierarchical conversation trees (root -> chronologically ordered nested replies)."""
        def _norm_subject(s: str) -> str:
            t = str(s or "").strip()
            while True:
                nt = re.sub(r"^(re|fw|fwd)\s*:\s*", "", t, flags=re.IGNORECASE).strip()
                if nt == t:
                    break
                t = nt
            return t or "(No Subject)"

        if folder:
            rows = self.conn.execute(
                "SELECT id, folder, subject, sender, recipients, sent_at, is_read, flagged FROM messages WHERE folder = ? ORDER BY sent_at ASC, id ASC",
                (str(folder),),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT id, folder, subject, sender, recipients, sent_at, is_read, flagged FROM messages ORDER BY sent_at ASC, id ASC"
            ).fetchall()

        buckets: dict[str, list[dict[str, Any]]] = {}
        for r in rows:
            key = _norm_subject(str(r["subject"] or "")).lower()
            buckets.setdefault(key, []).append({
                "id": int(r["id"]),
                "folder": str(r["folder"] or ""),
                "subject": str(r["subject"] or ""),
                "sender": str(r["sender"] or ""),
                "recipients": str(r["recipients"] or ""),
                "sent_at": str(r["sent_at"] or ""),
                "is_read": bool(r["is_read"]),
                "flagged": bool(r["flagged"]),
            })

        threads: list[dict[str, Any]] = []
        max_depth = 0
        for _k, items in buckets.items():
            root = dict(items[0])
            root["depth"] = 0
            root["replies"] = []
            cur_parent = root
            for idx, msg in enumerate(items[1:], start=1):
                node = dict(msg)
                node["depth"] = idx
                node["replies"] = []
                cur_parent["replies"].append(node)
                cur_parent = node
                if idx > max_depth:
                    max_depth = idx
            threads.append({
                "topic": _norm_subject(root["subject"]),
                "root_id": root["id"],
                "message_count": len(items),
                "unread_count": sum(1 for m in items if not m["is_read"]),
                "participants": sorted({m["sender"] for m in items if m["sender"]}),
                "tree": root,
            })
        threads.sort(key=lambda t: (-t["message_count"], t["topic"].lower()))
        return {
            "folder": folder or "ALL",
            "thread_count": len(threads),
            "message_count": len(rows),
            "max_depth": max_depth,
            "threads": threads,
        }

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
        """Create a recurring RFC 5545 RRULE calendar series and expand individual occurrence rows into events."""
        import datetime as _dt

        self.conn.execute(
            "CREATE TABLE IF NOT EXISTS recurring_events ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT, "
            "series_uid TEXT NOT NULL UNIQUE, "
            "summary TEXT NOT NULL, "
            "dtstart TEXT NOT NULL, "
            "duration_minutes INTEGER NOT NULL, "
            "rrule TEXT NOT NULL, "
            "location TEXT NOT NULL DEFAULT '', "
            "description TEXT NOT NULL DEFAULT '')"
        )
        fq = str(freq or "WEEKLY").strip().upper()
        if fq not in ("DAILY", "WEEKLY", "MONTHLY"):
            fq = "WEEKLY"
        iv = max(1, min(30, int(interval or 1)))
        cnt = max(1, min(52, int(count or 4)))
        dur = max(5, min(720, int(duration_minutes or 60)))
        rrule = f"FREQ={fq};INTERVAL={iv};COUNT={cnt}"
        base_dt = _dt.datetime.fromisoformat(str(dtstart_iso).strip().replace("Z", ""))
        series_uid = f"rrule_{uuid.uuid4().hex[:10]}@hms-email"
        self.conn.execute(
            "INSERT INTO recurring_events(series_uid, summary, dtstart, duration_minutes, rrule, location, description) "
            "VALUES (?,?,?,?,?,?,?)",
            (series_uid, str(summary), base_dt.isoformat(timespec="seconds"), dur, rrule, str(location), str(description)),
        )

        occurrences: list[dict[str, str]] = []
        event_ids: list[int] = []
        for k in range(cnt):
            if fq == "DAILY":
                occ_start = base_dt + _dt.timedelta(days=k * iv)
            elif fq == "MONTHLY":
                occ_start = add_months(base_dt, k * iv)
            else:
                occ_start = base_dt + _dt.timedelta(weeks=k * iv)
            occ_end = occ_start + _dt.timedelta(minutes=dur)
            s_iso = occ_start.isoformat(timespec="seconds")
            e_iso = occ_end.isoformat(timespec="seconds")
            occurrences.append({"index": str(k + 1), "dtstart": s_iso, "dtend": e_iso})
            if expand_occurrences:
                occ_uid = f"{series_uid}#occ{k + 1}"
                cur = self.conn.execute(
                    "INSERT INTO events(uid, summary, dtstart, dtend, location, description) VALUES (?,?,?,?,?,?)",
                    (occ_uid, str(summary), s_iso, e_iso, str(location), f"{description} [RRULE:{rrule}]".strip()),
                )
                event_ids.append(int(cur.lastrowid or 0))
        self.conn.commit()
        return {
            "series_uid": series_uid,
            "summary": str(summary),
            "rrule": rrule,
            "occurrence_count": len(occurrences),
            "occurrences": occurrences,
            "event_ids": event_ids,
        }

    def detect_and_merge_duplicate_contacts(self, *, auto_merge: bool = True) -> dict[str, Any]:
        """Detect duplicate contacts by normalized email or full_name and optionally merge fields into the primary contact."""
        rows = self.conn.execute(
            "SELECT id, full_name, email, phone, org, title FROM contacts ORDER BY id ASC"
        ).fetchall()
        by_key: dict[str, list[dict[str, Any]]] = {}
        for r in rows:
            em = str(r["email"] or "").strip().lower()
            nm = re.sub(r"\s+", " ", str(r["full_name"] or "").strip().lower())
            key = f"email:{em}" if em else f"name:{nm}"
            by_key.setdefault(key, []).append({
                "id": int(r["id"]),
                "full_name": str(r["full_name"] or "").strip(),
                "email": str(r["email"] or "").strip(),
                "phone": str(r["phone"] or "").strip(),
                "org": str(r["org"] or "").strip(),
                "title": str(r["title"] or "").strip(),
            })

        groups: list[dict[str, Any]] = []
        merged_count = 0
        for key, items in by_key.items():
            if len(items) < 2:
                continue
            primary = dict(items[0])
            dup_ids = [it["id"] for it in items[1:]]
            for it in items[1:]:
                for field in ("full_name", "email", "phone", "org", "title"):
                    if not primary[field] and it[field]:
                        primary[field] = it[field]
            groups.append({
                "key": key,
                "primary_id": primary["id"],
                "duplicate_ids": dup_ids,
                "merged_contact": primary,
            })
            if auto_merge:
                self.conn.execute(
                    "UPDATE contacts SET full_name=?, email=?, phone=?, org=?, title=? WHERE id=?",
                    (primary["full_name"], primary["email"], primary["phone"], primary["org"], primary["title"], primary["id"]),
                )
                ph = ",".join("?" for _ in dup_ids)
                self.conn.execute(f"DELETE FROM contacts WHERE id IN ({ph})", dup_ids)
                merged_count += len(dup_ids)
        if auto_merge and merged_count > 0:
            self.conn.commit()
        return {
            "duplicate_group_count": len(groups),
            "merged_count": merged_count,
            "auto_merged": bool(auto_merge),
            "groups": groups,
        }

    def export_mailbox_compliance_pst_audit_manifest(
        self,
        dest_json: str | Path,
        *,
        custodian: str = "me@hms.pro.vn",
    ) -> dict[str, Any]:
        """Export a SHA-256 tamper-evident eDiscovery/compliance mailbox audit manifest covering messages, events, and contacts."""
        import hashlib as _hl

        msgs = self.conn.execute(
            "SELECT id, uid, folder, subject, sender, recipients, sent_at, body FROM messages ORDER BY id ASC"
        ).fetchall()
        evs = self.conn.execute("SELECT id, uid, summary, dtstart, dtend FROM events ORDER BY id ASC").fetchall()
        ctcs = self.conn.execute("SELECT id, full_name, email, phone, org FROM contacts ORDER BY id ASC").fetchall()

        msg_entries: list[dict[str, Any]] = []
        folder_counts: dict[str, int] = {}
        for m in msgs:
            fld = str(m["folder"] or "Inbox")
            folder_counts[fld] = folder_counts.get(fld, 0) + 1
            raw_sig = f"{m['uid']}|{fld}|{m['subject']}|{m['sender']}|{m['recipients']}|{m['sent_at']}|{m['body']}".encode("utf-8")
            msg_entries.append({
                "id": int(m["id"]),
                "uid": str(m["uid"] or ""),
                "folder": fld,
                "subject": str(m["subject"] or ""),
                "sender": str(m["sender"] or ""),
                "sent_at": str(m["sent_at"] or ""),
                "sha256": _hl.sha256(raw_sig).hexdigest(),
            })

        payload_core = {
            "format": "HMS-EMAIL-COMPLIANCE-MANIFEST-V1",
            "custodian": str(custodian or "me@hms.pro.vn"),
            "folder_counts": folder_counts,
            "message_count": len(msg_entries),
            "event_count": len(evs),
            "contact_count": len(ctcs),
            "messages": msg_entries,
        }
        bundle_hash = _hl.sha256(json.dumps(payload_core, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()
        manifest = {**payload_core, "bundle_sha256": bundle_hash}
        out_p = Path(dest_json)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        return {
            "path": str(out_p),
            "custodian": payload_core["custodian"],
            "message_count": len(msg_entries),
            "event_count": len(evs),
            "contact_count": len(ctcs),
            "bundle_sha256": bundle_hash,
            "manifest_bytes": out_p.stat().st_size,
        }

    # ── Round 41 Outlook/PIM Parity: Mail Merge Drafts, Inbox SLA Metrics, vCard VCF Bundle & Domain Analytics ──

    def create_mail_merge_campaign_drafts(
        self,
        subject_tpl: str,
        body_tpl: str,
        recipients: list[dict[str, Any]],
        *,
        sender: str = "me@hms.pro.vn",
    ) -> dict[str, Any]:
        """Generate personalized Draft messages in the mailbox by rendering {{field}} merge templates for each recipient."""
        import datetime as _dt

        ph_rx = re.compile(r"\{\{\s*([A-Za-z0-9_.-]+)\s*\}\}")

        def _render(tpl: str, rec: dict[str, Any]) -> str:
            return ph_rx.sub(lambda m: str(rec.get(m.group(1), "")), str(tpl or ""))

        draft_ids: list[int] = []
        previews: list[dict[str, Any]] = []
        now_s = _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        for idx, rec in enumerate(recipients or []):
            if not isinstance(rec, dict):
                continue
            email_to = str(rec.get("email") or rec.get("to") or "").strip()
            if not email_to:
                continue
            subj = _render(subject_tpl, rec)
            body = _render(body_tpl, rec)
            uid = f"merge_{uuid.uuid4().hex[:10]}_{idx}@hms-email"
            cur = self.conn.execute(
                "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_read, flagged) "
                "VALUES (?, 'Drafts', ?, ?, ?, ?, ?, 1, 0)",
                (uid, subj, str(sender or "me@hms.pro.vn"), email_to, now_s, body),
            )
            mid = int(cur.lastrowid or 0)
            draft_ids.append(mid)
            previews.append({"id": mid, "to": email_to, "subject": subj, "body_preview": body[:160]})
        if draft_ids:
            self.conn.commit()
        return {
            "created_count": len(draft_ids),
            "draft_ids": draft_ids,
            "folder": "Drafts",
            "previews": previews,
        }

    def evaluate_inbox_sla_response_time_metrics(
        self,
        *,
        sla_minutes: float = 120.0,
        user_email: str = "me@hms.pro.vn",
    ) -> dict[str, Any]:
        """Evaluate Inbox-to-Sent thread first-response SLA latency, compliance rate, breaches, and unanswered backlog."""
        import datetime as _dt

        def _norm_subj(s: str) -> str:
            t = str(s or "").strip()
            while True:
                nt = re.sub(r"^(re|fw|fwd)\s*:\s*", "", t, flags=re.IGNORECASE).strip()
                if nt == t:
                    break
                t = nt
            return t.lower()

        def _parse_ts(raw: str) -> _dt.datetime | None:
            s = str(raw or "").strip().replace("Z", "")
            for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%dT%H:%M", "%Y-%m-%d"):
                try:
                    return _dt.datetime.strptime(s[: len(fmt) + 2].strip(), fmt)
                except ValueError:
                    continue
            return None

        sla_lim = max(1.0, float(sla_minutes or 120.0))
        me_low = str(user_email or "").strip().lower()
        inbox_rows = self.conn.execute(
            "SELECT id, subject, sender, sent_at FROM messages WHERE folder = 'Inbox' ORDER BY sent_at ASC, id ASC"
        ).fetchall()
        sent_rows = self.conn.execute(
            "SELECT id, subject, sender, sent_at FROM messages WHERE folder = 'Sent' ORDER BY sent_at ASC, id ASC"
        ).fetchall()

        sent_map: dict[str, list[_dt.datetime]] = {}
        for sr in sent_rows:
            if me_low and str(sr["sender"] or "").strip().lower() not in ("", me_low):
                continue
            ts = _parse_ts(str(sr["sent_at"] or ""))
            if ts is not None:
                sent_map.setdefault(_norm_subj(str(sr["subject"] or "")), []).append(ts)

        latencies: list[float] = []
        breaches: list[dict[str, Any]] = []
        unanswered: list[dict[str, Any]] = []
        for ir in inbox_rows:
            key = _norm_subj(str(ir["subject"] or ""))
            in_ts = _parse_ts(str(ir["sent_at"] or ""))
            if not key or in_ts is None:
                continue
            replies = [t for t in sent_map.get(key, []) if t >= in_ts]
            if not replies:
                unanswered.append({"message_id": int(ir["id"]), "subject": str(ir["subject"] or ""), "sender": str(ir["sender"] or "")})
                continue
            dt_min = round((min(replies) - in_ts).total_seconds() / 60.0, 2)
            latencies.append(dt_min)
            if dt_min > sla_lim:
                breaches.append({
                    "message_id": int(ir["id"]),
                    "subject": str(ir["subject"] or ""),
                    "sender": str(ir["sender"] or ""),
                    "response_minutes": dt_min,
                })

        n = len(latencies)
        met = n - len(breaches)
        return {
            "sla_minutes": sla_lim,
            "inbox_threads": len(inbox_rows),
            "replied_count": n,
            "unanswered_count": len(unanswered),
            "sla_met_count": met,
            "sla_breached_count": len(breaches),
            "sla_compliance_pct": round(100.0 * met / n, 1) if n else 100.0,
            "avg_response_minutes": round(sum(latencies) / n, 2) if n else 0.0,
            "max_response_minutes": max(latencies) if n else 0.0,
            "breaches": breaches,
            "unanswered": unanswered,
        }

    def export_contacts_to_vcard_vcf_bundle(self, dest_vcf: str | Path) -> dict[str, Any]:
        """Export every address-book contact into a standard RFC 6350 / vCard 3.0 (.vcf) file."""
        rows = self.conn.execute(
            "SELECT id, full_name, email, phone, org, title FROM contacts ORDER BY id ASC"
        ).fetchall()

        cards: list[str] = []
        for r in rows:
            fn = str(r["full_name"] or "").strip() or "Unnamed Contact"
            parts = fn.split()
            family = parts[-1] if len(parts) >= 2 else fn
            given = " ".join(parts[:-1]) if len(parts) >= 2 else ""
            lines = [
                "BEGIN:VCARD",
                "VERSION:3.0",
                f"FN:{_ics_escape(fn)}",
                f"N:{_ics_escape(family)};{_ics_escape(given)};;;",
            ]
            if str(r["email"] or "").strip():
                lines.append(f"EMAIL;TYPE=INTERNET:{str(r['email']).strip()}")
            if str(r["phone"] or "").strip():
                lines.append(f"TEL;TYPE=CELL:{str(r['phone']).strip()}")
            if str(r["org"] or "").strip():
                lines.append(f"ORG:{_ics_escape(str(r['org']).strip())}")
            if str(r["title"] or "").strip():
                lines.append(f"TITLE:{_ics_escape(str(r['title']).strip())}")
            lines.append("END:VCARD")
            cards.append("\r\n".join(lines))

        payload = ("\r\n".join(cards) + "\r\n") if cards else ""
        out_p = Path(dest_vcf)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(payload, encoding="utf-8", newline="")
        return {
            "path": str(out_p),
            "contact_count": len(rows),
            "vcf_bytes": len(payload.encode("utf-8")),
        }

    def build_sender_domain_analytics_and_quarantine_report(
        self,
        *,
        trusted_domains: list[str] | None = None,
    ) -> dict[str, Any]:
        """Aggregate mailbox sender-domain volume, unread/flagged counts, and flag untrusted/high-risk domains."""
        trusted = {str(d).strip().lower().lstrip("@") for d in (trusted_domains or ["hms.pro.vn"]) if str(d).strip()}
        risky_tlds = (".ru", ".tk", ".xyz", ".top", ".click", ".zip", ".mov")
        rows = self.conn.execute(
            "SELECT id, folder, sender, is_read, flagged FROM messages ORDER BY id ASC"
        ).fetchall()
        stats: dict[str, dict[str, Any]] = {}
        for r in rows:
            snd = str(r["sender"] or "").strip().lower()
            m_em = re.search(r"([a-z0-9._%+-]+@([a-z0-9.-]+\.[a-z]{2,}))", snd)
            dom = m_em.group(2) if m_em else (snd.split("@", 1)[1].strip("<> ") if "@" in snd else "local")
            st = stats.setdefault(dom, {
                "domain": dom,
                "total": 0,
                "unread": 0,
                "flagged": 0,
                "quarantined": 0,
                "trusted": dom in trusted,
                "high_risk": any(dom.endswith(tld) for tld in risky_tlds),
            })
            st["total"] += 1
            if not bool(r["is_read"]):
                st["unread"] += 1
            if bool(r["flagged"]):
                st["flagged"] += 1
            if str(r["folder"] or "").strip().lower() in ("quarantine", "junk", "spam"):
                st["quarantined"] += 1

        ranked = sorted(stats.values(), key=lambda x: (-x["total"], x["domain"]))
        high_risk = [d for d in ranked if d["high_risk"] or d["quarantined"] > 0]
        return {
            "total_messages": len(rows),
            "unique_domains": len(ranked),
            "trusted_domain_count": sum(1 for d in ranked if d["trusted"]),
            "high_risk_domain_count": len(high_risk),
            "high_risk_domains": [d["domain"] for d in high_risk],
            "domains": ranked,
        }

    # ── Round 42 Outlook/PIM Parity: Weekly Agenda Digest, Auto-Filing Rule Engine, Thread EML ZIP & Storage Quota Audit ──

    def build_weekly_calendar_agenda_markdown_digest(
        self,
        week_start_iso: str,
        *,
        dest_md: str | Path | None = None,
    ) -> dict[str, Any]:
        """Build a 7-day Markdown agenda digest grouping calendar events by date from week_start_iso."""
        import datetime as _dt

        start_d = _dt.date.fromisoformat(str(week_start_iso).strip()[:10])
        end_d = start_d + _dt.timedelta(days=6)
        rows = self.expand_recurring_events(start_d.isoformat(), end_d.isoformat())
        by_day: dict[str, list[dict[str, Any]]] = {
            (start_d + _dt.timedelta(days=i)).isoformat(): [] for i in range(7)
        }
        matched = 0
        for r in rows:
            ds = str(r["dtstart"] or "").strip()
            day_key = ds[:10]
            if day_key in by_day:
                by_day[day_key].append({
                    "id": int(r["id"]),
                    "summary": str(r["summary"] or ""),
                    "dtstart": ds,
                    "dtend": str(r["dtend"] or ""),
                    "location": str(r["location"] or ""),
                })
                matched += 1
        md_lines = [f"# Weekly Calendar Agenda ({start_d.isoformat()} to {end_d.isoformat()})", ""]
        for dkey, evs in by_day.items():
            md_lines.append(f"## {dkey} ({len(evs)} events)")
            if not evs:
                md_lines.append("- _No scheduled events_")
            else:
                for ev in evs:
                    loc = f" @ {ev['location']}" if ev["location"] else ""
                    md_lines.append(f"- **{ev['dtstart'][11:16] or 'All-day'}** {ev['summary']}{loc}")
            md_lines.append("")
        md_text = "\n".join(md_lines)
        out_path = ""
        if dest_md is not None:
            p = Path(dest_md)
            p.parent.mkdir(parents=True, exist_ok=True)
            p.write_text(md_text, encoding="utf-8")
            out_path = str(p)
        return {
            "week_start": start_d.isoformat(),
            "week_end": end_d.isoformat(),
            "event_count": matched,
            "busy_days": sum(1 for evs in by_day.values() if evs),
            "markdown": md_text,
            "path": out_path,
        }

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
        """Persist an inbox auto-filing rule and optionally execute it immediately against matching messages."""
        fld = str(field or "subject").strip().lower()
        if fld not in ("subject", "sender", "body", "recipients"):
            fld = "subject"
        needle = str(contains_text or "").strip()
        if not needle:
            raise ValueError("contains_text cannot be empty.")
        tgt = str(target_folder or "Archive").strip()
        cur = self.conn.execute(
            "INSERT INTO rules (name, field, contains_text, target_folder, mark_flagged) VALUES (?, ?, ?, ?, ?)",
            (str(name or "Auto Rule").strip(), fld, needle, tgt, 1 if mark_flagged else 0),
        )
        rule_id = int(cur.lastrowid or 0)
        self.conn.execute("INSERT OR IGNORE INTO custom_folders (name) VALUES (?)", (tgt,))
        moved_ids: list[int] = []
        if apply_now:
            rows = self.conn.execute(
                f"SELECT id FROM messages WHERE lower({fld}) LIKE ? AND folder != ?",
                (f"%{needle.lower()}%", tgt),
            ).fetchall()
            moved_ids = [int(r["id"]) for r in rows]
            if moved_ids:
                ph = ",".join("?" for _ in moved_ids)
                if mark_flagged:
                    self.conn.execute(
                        f"UPDATE messages SET folder = ?, flagged = 1 WHERE id IN ({ph})",
                        [tgt, *moved_ids],
                    )
                else:
                    self.conn.execute(
                        f"UPDATE messages SET folder = ? WHERE id IN ({ph})",
                        [tgt, *moved_ids],
                    )
        self.conn.commit()
        return {
            "rule_id": rule_id,
            "name": str(name or "Auto Rule").strip(),
            "field": fld,
            "contains_text": needle,
            "target_folder": tgt,
            "mark_flagged": bool(mark_flagged),
            "moved_count": len(moved_ids),
            "moved_ids": moved_ids,
        }

    def export_thread_conversation_to_eml_archive_zip(
        self,
        topic_keyword: str,
        dest_zip: str | Path,
    ) -> dict[str, Any]:
        """Export all messages matching a conversation topic into RFC 5322 .eml files inside a ZIP archive with index.json."""
        import json as _json
        import zipfile as _zf

        key = str(topic_keyword or "").strip().lower()
        if not key:
            raise ValueError("topic_keyword is required.")
        rows = self.conn.execute(
            "SELECT id, folder, subject, sender, recipients, sent_at, body FROM messages ORDER BY sent_at ASC, id ASC"
        ).fetchall()
        matched = [r for r in rows if key in str(r["subject"] or "").lower()]
        out_p = Path(dest_zip)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        manifest_items: list[dict[str, Any]] = []
        with _zf.ZipFile(out_p, "w", compression=_zf.ZIP_DEFLATED) as zf:
            for idx, r in enumerate(matched, start=1):
                fname = f"{idx:03d}_msg_{int(r['id'])}.eml"
                eml = (
                    f"From: {r['sender']}\r\n"
                    f"To: {r['recipients']}\r\n"
                    f"Date: {r['sent_at']}\r\n"
                    f"Subject: {r['subject']}\r\n"
                    "MIME-Version: 1.0\r\n"
                    "Content-Type: text/plain; charset=utf-8\r\n"
                    "\r\n"
                    f"{r['body']}\r\n"
                )
                zf.writestr(fname, eml.encode("utf-8"))
                manifest_items.append({
                    "id": int(r["id"]),
                    "filename": fname,
                    "subject": str(r["subject"] or ""),
                    "sender": str(r["sender"] or ""),
                    "sent_at": str(r["sent_at"] or ""),
                })
            zf.writestr("index.json", _json.dumps({"topic": topic_keyword, "count": len(manifest_items), "messages": manifest_items}, indent=2))
        return {
            "path": str(out_p),
            "topic_keyword": topic_keyword,
            "exported_count": len(manifest_items),
            "zip_bytes": out_p.stat().st_size if out_p.exists() else 0,
            "files": [m["filename"] for m in manifest_items],
        }

    def audit_mailbox_storage_quotas_and_large_attachments(
        self,
        *,
        quota_mb: float = 50.0,
        large_attachment_kb: float = 100.0,
    ) -> dict[str, Any]:
        """Audit per-folder message bytes, attachment sizes, quota utilization, and flag oversized attachments."""
        import json as _json

        rows = self.conn.execute(
            "SELECT id, folder, subject, body, attachments_json FROM messages"
        ).fetchall()
        folder_bytes: dict[str, int] = {}
        large_atts: list[dict[str, Any]] = []
        total_bytes = 0
        thresh_b = int(round(max(1.0, float(large_attachment_kb)) * 1024.0))
        for r in rows:
            fld = str(r["folder"] or "Inbox")
            msg_b = len(str(r["subject"] or "").encode("utf-8")) + len(str(r["body"] or "").encode("utf-8"))
            raw_att = str(r["attachments_json"] or "[]")
            try:
                atts = _json.loads(raw_att)
            except Exception:
                atts = []
            for att in (atts if isinstance(atts, list) else []):
                if isinstance(att, dict):
                    sz = int(att.get("size_bytes") or att.get("size") or len(str(att.get("content_b64") or "")) * 3 // 4)
                    aname = str(att.get("name") or att.get("filename") or "attachment.bin")
                else:
                    sz = len(str(att).encode("utf-8"))
                    aname = str(att)
                msg_b += max(0, sz)
                if sz >= thresh_b:
                    large_atts.append({
                        "msg_id": int(r["id"]),
                        "folder": fld,
                        "subject": str(r["subject"] or ""),
                        "attachment_name": aname,
                        "size_bytes": sz,
                    })
            folder_bytes[fld] = folder_bytes.get(fld, 0) + msg_b
            total_bytes += msg_b
        quota_b = max(1.0, float(quota_mb) * 1024.0 * 1024.0)
        return {
            "message_count": len(rows),
            "total_bytes": total_bytes,
            "quota_mb": float(quota_mb),
            "usage_pct": round(100.0 * total_bytes / quota_b, 4),
            "folder_breakdown_bytes": dict(sorted(folder_bytes.items())),
            "large_attachment_count": len(large_atts),
            "large_attachments": large_atts,
        }

    # ── Round 43 Outlook/PIM Parity: Signature Profiles, Clean Duplicate Contact Merger, Recurring ICS Series & Activity Heatmap ──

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
        """Save a reusable email signature profile (plain + HTML) and optionally apply it to a new Draft message."""
        import html as _html

        pname = str(profile_name or "").strip()
        if not pname:
            raise ValueError("Signature profile name is required.")
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS email_signature_profiles (
                name TEXT PRIMARY KEY,
                display_name TEXT NOT NULL DEFAULT '',
                title TEXT NOT NULL DEFAULT '',
                email TEXT NOT NULL DEFAULT '',
                phone TEXT NOT NULL DEFAULT '',
                html_footer TEXT NOT NULL DEFAULT '',
                plain_text TEXT NOT NULL DEFAULT '',
                updated_at TEXT NOT NULL
            )
            """
        )
        plain_sig = f"-- \n{display_name}\n{title}\n{email} | {phone}".strip()
        html_sig = html_footer.strip() or (
            "<div style='margin-top:14px;padding-top:8px;border-top:1px solid #CBD5E1;font-family:Segoe UI,sans-serif;font-size:12px;'>"
            f"<strong>{_html.escape(display_name)}</strong><br/>"
            f"<span style='color:#475569;'>{_html.escape(title)}</span><br/>"
            f"<a href='mailto:{_html.escape(email)}'>{_html.escape(email)}</a> &bull; {_html.escape(phone)}</div>"
        )
        now_s = _dt.datetime.now().isoformat(timespec="seconds")
        self.conn.execute(
            "INSERT OR REPLACE INTO email_signature_profiles(name, display_name, title, email, phone, html_footer, plain_text, updated_at) "
            "VALUES (?,?,?,?,?,?,?,?)",
            (pname, str(display_name), str(title), str(email), str(phone), html_sig, plain_sig, now_s),
        )
        draft_id = 0
        if draft_subject or draft_body or draft_recipients:
            uid = f"sigdraft_{uuid.uuid4().hex[:10]}@hms-email"
            full_body = f"{draft_body.rstrip()}\n\n{plain_sig}".strip()
            cur = self.conn.execute(
                "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_html, is_read, flagged) "
                "VALUES (?,?,?,?,?,?,?,0,1,0)",
                (uid, "Drafts", str(draft_subject or "(No Subject)"), str(email), str(draft_recipients), now_s, full_body),
            )
            draft_id = int(cur.lastrowid or 0)
        self.conn.commit()
        pcount = int(self.conn.execute("SELECT COUNT(*) FROM email_signature_profiles").fetchone()[0])
        return {
            "profile_name": pname,
            "plain_signature": plain_sig,
            "html_signature": html_sig,
            "draft_id": draft_id,
            "profile_count": pcount,
        }

    def detect_duplicate_contacts_and_merge_cleanly(
        self,
        *,
        match_by: str = "email",
        dry_run: bool = False,
    ) -> dict[str, Any]:
        """Group duplicate contacts by normalized email or full_name and merge non-empty fields into the canonical contact."""
        mode = "full_name" if str(match_by or "email").strip().lower() in ("name", "full_name") else "email"
        rows = [
            dict(r)
            for r in self.conn.execute(
                "SELECT id, full_name, email, phone, org, title FROM contacts ORDER BY id ASC"
            ).fetchall()
        ]
        buckets: dict[str, list[dict[str, Any]]] = {}
        for r in rows:
            key = str(r.get(mode) or "").strip().lower()
            if not key:
                continue
            buckets.setdefault(key, []).append(r)

        dup_groups: list[dict[str, Any]] = []
        removed_ids: list[int] = []
        merged_count = 0
        for key, items in buckets.items():
            if len(items) < 2:
                continue
            canon = dict(items[0])
            others = items[1:]
            for o in others:
                for field in ("full_name", "email", "phone", "org", "title"):
                    cur_v = str(canon.get(field) or "").strip()
                    cand_v = str(o.get(field) or "").strip()
                    if not cur_v and cand_v:
                        canon[field] = cand_v
                removed_ids.append(int(o["id"]))
            dup_groups.append({
                "key": key,
                "canonical_id": int(canon["id"]),
                "merged_ids": [int(o["id"]) for o in others],
                "merged_record": {
                    "full_name": canon["full_name"],
                    "email": canon["email"],
                    "phone": canon["phone"],
                    "org": canon["org"],
                    "title": canon["title"],
                },
            })
            if not dry_run:
                self.conn.execute(
                    "UPDATE contacts SET full_name=?, email=?, phone=?, org=?, title=? WHERE id=?",
                    (canon["full_name"], canon["email"], canon["phone"], canon["org"], canon["title"], int(canon["id"])),
                )
                for o in others:
                    self.conn.execute("DELETE FROM contacts WHERE id=?", (int(o["id"]),))
                merged_count += len(others)
        if not dry_run and merged_count > 0:
            self.conn.commit()
        return {
            "match_by": mode,
            "dry_run": bool(dry_run),
            "duplicate_groups": len(dup_groups),
            "merged_count": merged_count,
            "removed_ids": removed_ids,
            "groups": dup_groups,
        }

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
        """Schedule recurring calendar events in SQLite and generate a standards-compliant RFC 5545 VCALENDAR .ics feed."""
        dt0 = _dt.datetime.fromisoformat(str(start_iso or "").strip().replace("Z", ""))
        dur = max(5, min(1440, int(duration_min or 45)))
        fq = str(freq or "WEEKLY").strip().upper()
        if fq not in ("DAILY", "WEEKLY", "MONTHLY"):
            fq = "WEEKLY"
        iv = max(1, min(12, int(interval or 1)))
        cnt = max(1, min(52, int(count or 4)))
        series_id = f"r43ser_{uuid.uuid4().hex[:8]}"
        rrule = f"FREQ={fq};INTERVAL={iv};COUNT={cnt}"
        event_ids: list[int] = []
        cur = dt0
        for i in range(cnt):
            dt_end = cur + _dt.timedelta(minutes=dur)
            uid = f"{series_id}_{i + 1:02d}@hms-email"
            cur_q = self.conn.execute(
                "INSERT INTO events(uid, summary, dtstart, dtend, location, description) VALUES (?,?,?,?,?,?)",
                (uid, str(summary), cur.isoformat(timespec="seconds"), dt_end.isoformat(timespec="seconds"), str(location), str(description)),
            )
            event_ids.append(int(cur_q.lastrowid or 0))
            if fq == "DAILY":
                cur = cur + _dt.timedelta(days=iv)
            elif fq == "MONTHLY":
                cur = add_months(dt0, (i + 1) * iv)
            else:
                cur = cur + _dt.timedelta(days=7 * iv)
        self.conn.commit()
        dtend0 = dt0 + _dt.timedelta(minutes=dur)
        ics_lines = [
            "BEGIN:VCALENDAR",
            "VERSION:2.0",
            "PRODID:-//HMS-EMAIL//Round43 Calendar//EN",
            "BEGIN:VEVENT",
            f"UID:{series_id}@hms-email",
            f"DTSTAMP:{_ics_stamp()}",
            f"DTSTART:{dt0.strftime('%Y%m%dT%H%M%S')}",
            f"DTEND:{dtend0.strftime('%Y%m%dT%H%M%S')}",
            f"RRULE:{rrule}",
            f"SUMMARY:{_ics_escape(summary)}",
            f"LOCATION:{_ics_escape(location)}",
            f"DESCRIPTION:{_ics_escape(description)}",
            "END:VEVENT",
            "END:VCALENDAR",
        ]
        ics_text = "\r\n".join(ics_lines) + "\r\n"
        ics_path_str = ""
        if dest_ics is not None:
            out_p = Path(dest_ics)
            out_p.parent.mkdir(parents=True, exist_ok=True)
            out_p.write_text(ics_text, encoding="utf-8", newline="")
            ics_path_str = str(out_p)
        return {
            "series_id": series_id,
            "summary": str(summary),
            "rrule": rrule,
            "occurrence_count": len(event_ids),
            "event_ids": event_ids,
            "ics_path": ics_path_str,
            "ics_text": ics_text,
        }

    def generate_mailbox_activity_heatmap_and_response_report(
        self,
        *,
        folder: str | None = None,
    ) -> dict[str, Any]:
        """Compute a 7x24 weekday-by-hour mailbox traffic heatmap, peak activity slot, and top sender ranking."""
        if folder:
            rows = self.conn.execute(
                "SELECT sender, sent_at, is_read, flagged FROM messages WHERE folder=?",
                (str(folder),),
            ).fetchall()
        else:
            rows = self.conn.execute("SELECT sender, sent_at, is_read, flagged FROM messages").fetchall()
        weekdays = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
        matrix = [[0 for _ in range(24)] for _ in range(7)]
        wd_counts = {w: 0 for w in weekdays}
        hr_counts = [0] * 24
        sender_counts: dict[str, int] = {}
        unread_cnt = 0
        flagged_cnt = 0
        for r in rows:
            snd = str(r["sender"] or "").strip().lower() or "(unknown)"
            sender_counts[snd] = sender_counts.get(snd, 0) + 1
            if not int(r["is_read"] or 0):
                unread_cnt += 1
            if int(r["flagged"] or 0):
                flagged_cnt += 1
            raw_ts = str(r["sent_at"] or "").strip().replace("Z", "")
            dt_obj: _dt.datetime | None = None
            for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
                try:
                    dt_obj = _dt.datetime.strptime(raw_ts[:19], fmt)
                    break
                except ValueError:
                    continue
            if dt_obj is not None:
                wd = dt_obj.weekday()
                hr = dt_obj.hour
                matrix[wd][hr] += 1
                wd_counts[weekdays[wd]] += 1
                hr_counts[hr] += 1
        peak_wd = max(weekdays, key=lambda w: wd_counts[w]) if rows else "Mon"
        peak_hr = max(range(24), key=lambda h: hr_counts[h]) if rows else 9
        top_senders = [
            {"sender": s, "count": c}
            for s, c in sorted(sender_counts.items(), key=lambda kv: (-kv[1], kv[0]))[:10]
        ]
        return {
            "folder": folder or "ALL",
            "total_messages": len(rows),
            "unread_count": unread_cnt,
            "flagged_count": flagged_cnt,
            "peak_weekday": peak_wd,
            "peak_hour": peak_hr,
            "weekday_counts": wd_counts,
            "hour_counts": hr_counts,
            "heatmap_matrix": matrix,
            "top_senders": top_senders,
        }

    # ── Round 44 Outlook/PIM Parity (OOO Responder, Snooze Queue, Free/Busy Grid, Phishing Scanner) ──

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
        """Persist an Out-of-Office automatic reply window (internal/external + exempt + once-per-sender dedup) and simulate replies."""
        self.conn.execute(
            "CREATE TABLE IF NOT EXISTS ooo_schedules ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT, start_iso TEXT NOT NULL, end_iso TEXT NOT NULL, "
            "internal_message TEXT NOT NULL, external_message TEXT NOT NULL, internal_domain TEXT NOT NULL, "
            "exempt_json TEXT NOT NULL DEFAULT '[]', enabled INTEGER NOT NULL DEFAULT 1)"
        )
        exempt_norm = sorted({str(s).strip().lower() for s in (exempt_senders or []) if str(s).strip()})
        ext_msg = str(external_message or internal_message)
        dom = str(internal_domain or "hms.pro.vn").strip().lower().lstrip("@")
        cur = self.conn.execute(
            "INSERT INTO ooo_schedules(start_iso, end_iso, internal_message, external_message, internal_domain, exempt_json, enabled) "
            "VALUES (?,?,?,?,?,?,1)",
            (str(start_iso), str(end_iso), str(internal_message), ext_msg, dom, json.dumps(exempt_norm)),
        )
        sched_id = int(cur.lastrowid or 0)
        self.conn.commit()

        replied_once: set[str] = set()
        sim_results: list[dict[str, Any]] = []
        for item in (test_senders or []):
            snd = str(item.get("sender") or "").strip().lower()
            recv = str(item.get("received_at") or start_iso).strip()
            in_window = str(start_iso) <= recv <= str(end_iso)
            if not in_window:
                sim_results.append({"sender": snd, "received_at": recv, "sent": False, "reason": "outside_window", "reply_body": ""})
            elif snd in exempt_norm or "noreply" in snd or "no-reply" in snd:
                sim_results.append({"sender": snd, "received_at": recv, "sent": False, "reason": "exempt_sender", "reply_body": ""})
            elif snd in replied_once:
                sim_results.append({"sender": snd, "received_at": recv, "sent": False, "reason": "already_replied_in_window", "reply_body": ""})
            else:
                replied_once.add(snd)
                is_int = snd.endswith("@" + dom)
                body = str(internal_message) if is_int else ext_msg
                sim_results.append({
                    "sender": snd,
                    "received_at": recv,
                    "sent": True,
                    "audience": "internal" if is_int else "external",
                    "reason": "auto_replied",
                    "reply_body": body,
                })

        return {
            "schedule_id": sched_id,
            "start_iso": str(start_iso),
            "end_iso": str(end_iso),
            "internal_domain": dom,
            "exempt_count": len(exempt_norm),
            "simulated_count": len(sim_results),
            "replies_sent": sum(1 for r in sim_results if r["sent"]),
            "simulations": sim_results,
        }

    def create_email_follow_up_snooze_queue_and_wake_due(
        self,
        *,
        snooze_items: list[dict[str, Any]] | None = None,
        now_iso: str = "",
    ) -> dict[str, Any]:
        """Snooze emails out of Inbox until wake_at_iso and automatically wake all due items back to Inbox as unread+flagged."""
        self.conn.execute(
            "CREATE TABLE IF NOT EXISTS snooze_queue ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT, message_id INTEGER NOT NULL, "
            "original_folder TEXT NOT NULL DEFAULT 'Inbox', wake_at TEXT NOT NULL, "
            "note TEXT NOT NULL DEFAULT '', status TEXT NOT NULL DEFAULT 'snoozed')"
        )
        added = 0
        for item in (snooze_items or []):
            mid = int(item.get("message_id") or 0)
            wake_at = str(item.get("wake_at_iso") or item.get("wake_at") or "").strip()
            note = str(item.get("note") or "")
            if mid <= 0 or not wake_at:
                continue
            mrow = self.conn.execute("SELECT folder FROM messages WHERE id=?", (mid,)).fetchone()
            if not mrow:
                continue
            orig_folder = str(mrow["folder"] or "Inbox")
            self.conn.execute("UPDATE messages SET folder='Snoozed' WHERE id=?", (mid,))
            self.conn.execute(
                "INSERT INTO snooze_queue(message_id, original_folder, wake_at, note, status) VALUES (?,?,?,?, 'snoozed')",
                (mid, orig_folder, wake_at, note),
            )
            added += 1

        now_eff = str(now_iso or _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S"))
        due = self.conn.execute(
            "SELECT id, message_id, original_folder, wake_at, note FROM snooze_queue WHERE status='snoozed' AND wake_at <= ? ORDER BY wake_at",
            (now_eff,),
        ).fetchall()
        woken_ids: list[int] = []
        for r in due:
            qid = int(r["id"])
            mid = int(r["message_id"])
            dest_f = str(r["original_folder"] or "Inbox")
            if dest_f == "Snoozed":
                dest_f = "Inbox"
            self.conn.execute("UPDATE messages SET folder=?, is_read=0, flagged=1 WHERE id=?", (dest_f, mid))
            self.conn.execute("UPDATE snooze_queue SET status='woken' WHERE id=?", (qid,))
            woken_ids.append(mid)
        self.conn.commit()
        still_snoozed = int(
            self.conn.execute("SELECT COUNT(*) FROM snooze_queue WHERE status='snoozed'").fetchone()[0]
        )
        return {
            "now_iso": now_eff,
            "snoozed_added": added,
            "woken_count": len(woken_ids),
            "woken_message_ids": woken_ids,
            "still_snoozed_count": still_snoozed,
        }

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
        """Build a slot-by-slot Free/Busy calendar availability grid over ``days`` and optionally write JSON."""
        d0 = _dt.date.fromisoformat(str(start_date)[:10])
        n_days = max(1, min(31, int(days or 5)))
        h0 = max(0, min(22, int(work_start_hour)))
        h1 = max(h0 + 1, min(24, int(work_end_hour)))
        step_m = max(15, min(120, int(slot_minutes or 60)))

        def _parse_dt(raw: str) -> _dt.datetime | None:
            s = str(raw or "").strip().replace("Z", "")
            for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
                try:
                    return _dt.datetime.strptime(s[:19], fmt)
                except ValueError:
                    continue
            return None

        ev_intervals: list[tuple[_dt.datetime, _dt.datetime, str]] = []
        for er in self._busy_events(d0, d0 + _dt.timedelta(days=n_days)):
            ds = _parse_dt(str(er["dtstart"] or ""))
            if ds is None:
                continue
            de = _parse_dt(str(er["dtend"] or "")) or (ds + _dt.timedelta(hours=1))
            if de <= ds:
                de = ds + _dt.timedelta(minutes=30)
            ev_intervals.append((ds, de, str(er["summary"] or "Busy")))

        grid: list[dict[str, Any]] = []
        busy_slots = 0
        free_slots = 0
        for d_off in range(n_days):
            cur_d = d0 + _dt.timedelta(days=d_off)
            day_slots: list[dict[str, Any]] = []
            cur_t = _dt.datetime(cur_d.year, cur_d.month, cur_d.day, h0, 0)
            end_t = _dt.datetime(cur_d.year, cur_d.month, cur_d.day, h1, 0)
            while cur_t < end_t:
                nxt_t = cur_t + _dt.timedelta(minutes=step_m)
                hits = [sm for (es, ee, sm) in ev_intervals if es < nxt_t and ee > cur_t]
                status = "busy" if hits else "free"
                if hits:
                    busy_slots += 1
                else:
                    free_slots += 1
                day_slots.append({
                    "start": cur_t.strftime("%H:%M"),
                    "end": nxt_t.strftime("%H:%M"),
                    "status": status,
                    "events": hits,
                })
                cur_t = nxt_t
            grid.append({"date": cur_d.isoformat(), "weekday": cur_d.strftime("%a"), "slots": day_slots})

        total_slots = max(1, busy_slots + free_slots)
        payload: dict[str, Any] = {
            "start_date": d0.isoformat(),
            "days": n_days,
            "slot_minutes": step_m,
            "busy_slots": busy_slots,
            "free_slots": free_slots,
            "busy_hours": round(busy_slots * step_m / 60.0, 2),
            "free_hours": round(free_slots * step_m / 60.0, 2),
            "utilization_pct": round(100.0 * busy_slots / total_slots, 2),
            "grid": grid,
            "json_path": "",
        }
        if dest_json is not None:
            jp = Path(dest_json)
            jp.parent.mkdir(parents=True, exist_ok=True)
            jp.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
            payload["json_path"] = str(jp)
        return payload

    def run_phishing_and_suspicious_link_security_scanner(
        self,
        *,
        folder: str | None = None,
        trusted_domains: list[str] | None = None,
    ) -> dict[str, Any]:
        """Scan stored messages for IP URLs, mismatched href anchors, credential-lure phrases, and dangerous attachment extensions."""
        trusted = {str(d).strip().lower() for d in (trusted_domains or ["hms.pro.vn"]) if str(d).strip()}
        if folder:
            rows = self.conn.execute(
                "SELECT id, folder, subject, sender, body, attachments_json FROM messages WHERE folder=?",
                (str(folder),),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT id, folder, subject, sender, body, attachments_json FROM messages"
            ).fetchall()

        ip_url_rx = re.compile(r"https?://(?:\d{1,3}\.){3}\d{1,3}(?::\d+)?(?:/[^\s\"'<>]*)?", re.IGNORECASE)
        anchor_rx = re.compile(r"<a\s+[^>]*href=[\"']([^\"']+)[\"'][^>]*>(.*?)</a>", re.IGNORECASE | re.DOTALL)
        domain_rx = re.compile(r"https?://([A-Za-z0-9.-]+)", re.IGNORECASE)
        lure_phrases = (
            "verify your password",
            "account suspended",
            "urgent wire transfer",
            "confirm your otp",
            "reset password immediately",
            "click immediately",
            "bank account locked",
        )
        danger_exts = (".exe", ".scr", ".bat", ".cmd", ".vbs", ".js", ".ps1", ".hta", ".lnk")

        findings: list[dict[str, Any]] = []
        high_risk_count = 0
        for r in rows:
            mid = int(r["id"])
            subj = str(r["subject"] or "")
            snd = str(r["sender"] or "")
            body = str(r["body"] or "")
            blob = f"{subj}\n{body}"
            blob_l = blob.lower()
            reasons: list[str] = []
            score = 0

            if ip_url_rx.search(blob):
                reasons.append("raw_ip_url")
                score += 40
            for href, label in anchor_rx.findall(body):
                m_href = domain_rx.search(href)
                m_lbl = domain_rx.search(re.sub(r"<[^>]+>", "", label))
                if m_href and m_lbl and m_href.group(1).lower() != m_lbl.group(1).lower():
                    reasons.append(f"mismatched_anchor:{m_lbl.group(1)}->{m_href.group(1)}")
                    score += 45
                    break
            matched_lures = [p for p in lure_phrases if p in blob_l]
            if matched_lures:
                reasons.append(f"credential_lure:{matched_lures[0]}")
                score += 25 + min(15, (len(matched_lures) - 1) * 10)
            try:
                atts = json.loads(str(r["attachments_json"] or "[]"))
            except Exception:
                atts = []
            for att in atts:
                aname = str(att.get("name") if isinstance(att, dict) else att).lower()
                if any(aname.endswith(ext) for ext in danger_exts):
                    reasons.append(f"dangerous_attachment:{aname}")
                    score += 45
            # Check sender domain spoof against trusted brands
            snd_dom = snd.split("@", 1)[1].strip().lower() if "@" in snd else ""
            for td in trusted:
                brand = td.split(".")[0]
                if brand and brand in snd_dom and snd_dom != td and not snd_dom.endswith("." + td):
                    reasons.append(f"lookalike_sender_domain:{snd_dom}")
                    score += 30

            score = min(100, score)
            if score >= 70:
                sev = "critical"
                high_risk_count += 1
            elif score >= 45:
                sev = "high"
                high_risk_count += 1
            elif score >= 25:
                sev = "medium"
            elif score > 0:
                sev = "low"
            else:
                sev = "safe"

            if score > 0:
                findings.append({
                    "message_id": mid,
                    "folder": str(r["folder"] or ""),
                    "sender": snd,
                    "subject": subj,
                    "risk_score": score,
                    "severity": sev,
                    "reasons": reasons,
                })

        findings.sort(key=lambda x: (-x["risk_score"], x["message_id"]))
        return {
            "folder": folder or "ALL",
            "scanned_messages": len(rows),
            "flagged_count": len(findings),
            "high_risk_count": high_risk_count,
            "findings": findings,
        }

    # ── Round 45 Outlook/PIM Parity Methods ──

    def create_email_thread_conversation_tree_and_summarize(
        self,
        *,
        folder: str | None = None,
    ) -> dict[str, Any]:
        """Group emails into chronological conversation trees by normalized subject and summarize each thread."""
        if folder:
            rows = self.conn.execute(
                "SELECT id, folder, subject, sender, recipients, sent_at, body, is_read, flagged FROM messages WHERE folder=? ORDER BY sent_at ASC, id ASC",
                (folder,),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT id, folder, subject, sender, recipients, sent_at, body, is_read, flagged FROM messages ORDER BY sent_at ASC, id ASC"
            ).fetchall()

        prefix_rx = re.compile(r"^(?:\s*(?:re|fwd|fw)\s*:\s*)+", re.IGNORECASE)
        groups: dict[str, list[dict[str, Any]]] = {}
        for r in rows:
            raw_subj = str(r["subject"] or "").strip()
            norm = prefix_rx.sub("", raw_subj).strip() or "(No Subject)"
            key = norm.lower()
            body_clean = re.sub(r"<[^>]+>", " ", str(r["body"] or "")).strip()
            body_clean = re.sub(r"\s+", " ", body_clean)
            groups.setdefault(key, []).append({
                "id": int(r["id"]),
                "folder": str(r["folder"] or ""),
                "subject": raw_subj,
                "normalized_subject": norm,
                "sender": str(r["sender"] or ""),
                "recipients": str(r["recipients"] or ""),
                "sent_at": str(r["sent_at"] or ""),
                "is_read": bool(r["is_read"]),
                "flagged": bool(r["flagged"]),
                "snippet": body_clean[:120],
            })

        threads: list[dict[str, Any]] = []
        multi_msg_threads = 0
        for _, msgs in groups.items():
            msgs.sort(key=lambda m: (m["sent_at"], m["id"]))
            root = msgs[0]
            replies = msgs[1:]
            if replies:
                multi_msg_threads += 1
            participants: list[str] = []
            for m in msgs:
                if m["sender"] and m["sender"] not in participants:
                    participants.append(m["sender"])
            unread_cnt = sum(1 for m in msgs if not m["is_read"])
            threads.append({
                "thread_subject": root["normalized_subject"],
                "message_count": len(msgs),
                "reply_count": len(replies),
                "unread_count": unread_cnt,
                "participants": participants,
                "started_at": root["sent_at"],
                "last_activity_at": msgs[-1]["sent_at"],
                "root_message_id": root["id"],
                "reply_ids": [m["id"] for m in replies],
                "summary": f"{root['normalized_subject']} ({len(msgs)} msgs, {len(participants)} participants) — latest: {msgs[-1]['snippet'][:72]}",
            })
        threads.sort(key=lambda t: (-t["message_count"], t["thread_subject"]))
        return {
            "folder": folder or "ALL",
            "total_messages": len(rows),
            "thread_count": len(threads),
            "multi_message_thread_count": multi_msg_threads,
            "threads": threads,
        }

    def apply_retention_archive_policy_and_purge_old_mail(
        self,
        *,
        cutoff_iso: str,
        archive_folder: str = "Archive",
        source_folders: list[str] | None = None,
        purge_older_than_iso: str | None = None,
        dry_run: bool = False,
    ) -> dict[str, Any]:
        """Archive unflagged mail older than cutoff_iso and optionally purge archived mail older than purge_older_than_iso."""
        src = [str(f).strip() for f in (source_folders or ["Inbox", "Sent"]) if str(f).strip()]
        arch = str(archive_folder or "Archive").strip()
        cut = str(cutoff_iso or "").strip()
        if not cut:
            raise ValueError("cutoff_iso is required.")

        placeholders = ", ".join("?" for _ in src)
        to_archive = self.conn.execute(
            f"SELECT id, folder, subject, sent_at FROM messages WHERE folder IN ({placeholders}) AND flagged=0 AND sent_at != '' AND sent_at < ?",
            (*src, cut),
        ).fetchall()
        arch_ids = [int(r["id"]) for r in to_archive]

        if not dry_run and arch_ids:
            p_ids = ", ".join("?" for _ in arch_ids)
            self.conn.execute(f"UPDATE messages SET folder=? WHERE id IN ({p_ids})", (arch, *arch_ids))

        purged_ids: list[int] = []
        if purge_older_than_iso:
            pcut = str(purge_older_than_iso).strip()
            to_purge = self.conn.execute(
                "SELECT id FROM messages WHERE folder IN (?, 'Trash') AND flagged=0 AND sent_at != '' AND sent_at < ?",
                (arch, pcut),
            ).fetchall()
            purged_ids = [int(r["id"]) for r in to_purge]
            if not dry_run and purged_ids:
                p_del = ", ".join("?" for _ in purged_ids)
                self.conn.execute(f"DELETE FROM messages WHERE id IN ({p_del})", (*purged_ids,))

        if not dry_run:
            self.conn.commit()
        return {
            "dry_run": bool(dry_run),
            "cutoff_iso": cut,
            "archive_folder": arch,
            "archived_count": len(arch_ids),
            "archived_ids": arch_ids,
            "purged_count": len(purged_ids),
            "purged_ids": purged_ids,
        }

    def detect_calendar_meeting_conflicts_and_suggest_open_slots(
        self,
        *,
        date_prefix: str = "",
        work_start_hour: int = 9,
        work_end_hour: int = 17,
        min_slot_minutes: int = 30,
    ) -> dict[str, Any]:
        """Detect overlapping calendar meetings and compute available open work-hour slots."""
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}", date_prefix):
            rows = self.expand_recurring_events(date_prefix, date_prefix)
        elif date_prefix:
            rows = self.conn.execute(
                "SELECT id, uid, summary, dtstart, dtend, location FROM events WHERE dtstart LIKE ? ORDER BY dtstart ASC, id ASC",
                (f"{date_prefix}%",),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT id, uid, summary, dtstart, dtend, location FROM events ORDER BY dtstart ASC, id ASC"
            ).fetchall()

        def _parse_iso(val: str) -> _dt.datetime | None:
            s = str(val or "").strip().replace("Z", "")
            for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
                try:
                    return _dt.datetime.strptime(s[:19], fmt)
                except Exception:
                    continue
            return None

        parsed: list[dict[str, Any]] = []
        for r in rows:
            st = _parse_iso(str(r["dtstart"] or ""))
            if st is None:
                continue
            en = _parse_iso(str(r["dtend"] or "")) or (st + _dt.timedelta(hours=1))
            if en <= st:
                en = st + _dt.timedelta(minutes=30)
            parsed.append({
                "id": int(r["id"]),
                "summary": str(r["summary"] or ""),
                "start": st,
                "end": en,
                "day": st.strftime("%Y-%m-%d"),
            })

        conflicts: list[dict[str, Any]] = []
        for i in range(len(parsed)):
            for j in range(i + 1, len(parsed)):
                a, b = parsed[i], parsed[j]
                if a["start"] < b["end"] and b["start"] < a["end"]:
                    ov_s = max(a["start"], b["start"])
                    ov_e = min(a["end"], b["end"])
                    ov_min = int((ov_e - ov_s).total_seconds() // 60)
                    conflicts.append({
                        "event_a_id": a["id"],
                        "event_a_summary": a["summary"],
                        "event_b_id": b["id"],
                        "event_b_summary": b["summary"],
                        "overlap_minutes": ov_min,
                        "overlap_window": f"{ov_s.strftime('%Y-%m-%dT%H:%M')}..{ov_e.strftime('%H:%M')}",
                    })

        target_day = date_prefix[:10] if len(date_prefix) >= 10 else (parsed[0]["day"] if parsed else _dt.date.today().isoformat())
        ws = _dt.datetime.strptime(f"{target_day} {max(0, min(23, int(work_start_hour))):02d}:00", "%Y-%m-%d %H:%M")
        we = _dt.datetime.strptime(f"{target_day} {max(1, min(23, int(work_end_hour))):02d}:00", "%Y-%m-%d %H:%M")
        day_busy = sorted(
            [(max(ws, e["start"]), min(we, e["end"])) for e in parsed if e["day"] == target_day and e["end"] > ws and e["start"] < we],
            key=lambda x: x[0],
        )
        merged: list[tuple[_dt.datetime, _dt.datetime]] = []
        for s, e in day_busy:
            if merged and s <= merged[-1][1]:
                merged[-1] = (merged[-1][0], max(merged[-1][1], e))
            else:
                merged.append((s, e))

        open_slots: list[dict[str, Any]] = []
        cursor = ws
        min_m = max(15, int(min_slot_minutes or 30))
        for s, e in merged:
            gap_m = int((s - cursor).total_seconds() // 60)
            if gap_m >= min_m:
                open_slots.append({
                    "start": cursor.strftime("%Y-%m-%dT%H:%M"),
                    "end": s.strftime("%Y-%m-%dT%H:%M"),
                    "duration_minutes": gap_m,
                })
            cursor = max(cursor, e)
        tail_m = int((we - cursor).total_seconds() // 60)
        if tail_m >= min_m:
            open_slots.append({
                "start": cursor.strftime("%Y-%m-%dT%H:%M"),
                "end": we.strftime("%Y-%m-%dT%H:%M"),
                "duration_minutes": tail_m,
            })

        return {
            "date": target_day,
            "events_scanned": len(parsed),
            "conflict_count": len(conflicts),
            "conflicts": conflicts,
            "open_slot_count": len(open_slots),
            "open_slots": open_slots,
        }

    def export_contacts_address_book_to_vcard_vcf_and_csv(
        self,
        dest_vcf: str | Path,
        dest_csv: str | Path,
        *,
        org_filter: str = "",
    ) -> dict[str, Any]:
        """Export address book contacts to RFC 6350 vCard 4.0 (.vcf) and UTF-8 CSV."""
        vcf_p = Path(dest_vcf)
        csv_p = Path(dest_csv)
        vcf_p.parent.mkdir(parents=True, exist_ok=True)
        csv_p.parent.mkdir(parents=True, exist_ok=True)

        if org_filter.strip():
            rows = self.conn.execute(
                "SELECT id, full_name, email, phone, org, title FROM contacts WHERE LOWER(org) LIKE ? ORDER BY full_name ASC, id ASC",
                (f"%{org_filter.strip().lower()}%",),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT id, full_name, email, phone, org, title FROM contacts ORDER BY full_name ASC, id ASC"
            ).fetchall()

        vcf_cards: list[str] = []
        with csv_p.open("w", encoding="utf-8", newline="") as cf:
            writer = csv.writer(cf)
            writer.writerow(["id", "full_name", "email", "phone", "org", "title"])
            for r in rows:
                cid = int(r["id"])
                fn = str(r["full_name"] or "").strip()
                em = str(r["email"] or "").strip()
                ph = str(r["phone"] or "").strip()
                org = str(r["org"] or "").strip()
                ttl = str(r["title"] or "").strip()
                writer.writerow([cid, fn, em, ph, org, ttl])
                card = ["BEGIN:VCARD", "VERSION:4.0", f"FN:{_ics_escape(fn)}"]
                if org:
                    card.append(f"ORG:{_ics_escape(org)}")
                if ttl:
                    card.append(f"TITLE:{_ics_escape(ttl)}")
                if ph:
                    card.append(f"TEL;TYPE=work,voice:{ph}")
                if em:
                    card.append(f"EMAIL;TYPE=work:{em}")
                card.append("END:VCARD")
                vcf_cards.append("\r\n".join(card))

        vcf_p.write_text("\r\n".join(vcf_cards) + ("\r\n" if vcf_cards else ""), encoding="utf-8", newline="")
        return {
            "contact_count": len(rows),
            "vcf_path": str(vcf_p),
            "vcf_bytes": vcf_p.stat().st_size if vcf_p.exists() else 0,
            "csv_path": str(csv_p),
            "csv_bytes": csv_p.stat().st_size if csv_p.exists() else 0,
        }

    def close(self) -> None:
        self.conn.close()
