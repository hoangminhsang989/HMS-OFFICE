"""Reading mail from raw bytes (servers, .eml, .mbox) and checking the addresses of outgoing mail."""

from __future__ import annotations

from collections.abc import Iterator
from dataclasses import dataclass, field
from email import policy
from email.headerregistry import Address
from email.message import EmailMessage
from email.parser import BytesParser
from email.utils import parseaddr, parsedate_to_datetime
import html
import mimetypes
from pathlib import PurePath
import re

import hms_office_core

from hms_office.common.i18n import tr


@dataclass(slots=True)
class ReadMail:
    subject: str = ""
    sender: str = ""
    recipients: str = ""
    cc: str = ""
    importance: str = "Normal"
    sent_at: str = ""
    message_id: str = ""
    body: str = ""
    is_html: bool = False
    attachments: list[tuple[str, bytes]] = field(default_factory=list)


def read_mail(raw: bytes) -> ReadMail:
    """Read a mail as well as possible. One that cannot be read becomes a note with the original attached."""
    try:
        return _read(raw)
    except Exception as exc:  # whatever a stranger sent must not stop the other mails
        found = re.search(rb"(?im)^Subject:[ \t]*([^\r\n]*)", raw)
        return ReadMail(
            subject=_decode(found[1], "") if found else "",
            body=tr(
                f"Không đọc được thư này ({type(exc).__name__}). Thư gốc nằm trong tệp đính kèm.",
                f"This message cannot be read ({type(exc).__name__}). The original is attached.",
                f"이 메일을 읽을 수 없습니다({type(exc).__name__}). 원본이 첨부되어 있습니다.",
            ),
            attachments=[("original.eml", raw)],
        )


def _read(raw: bytes) -> ReadMail:
    msg = BytesParser(policy=policy.default).parsebytes(raw)
    mail = ReadMail(
        subject=_header(msg, "Subject"),
        sender=_header(msg, "From"),
        recipients=_header(msg, "To"),
        cc=_header(msg, "Cc"),
        importance=_importance(msg),
        sent_at=local_time(_header(msg, "Date")),
        message_id=_header(msg, "Message-ID"),
    )
    body = _find_body(msg)
    if body is not None:
        mail.body = _text(body)
        mail.is_html = body.get_content_subtype() == "html"
    for number, part in enumerate(_other_parts(msg, body), 1):
        inline_text = part.get_content_maintype() == "text" and not _is_file(part)
        if inline_text and part.get_content_subtype() in ("plain", "html") and (mail.is_html or part.get_content_subtype() == "plain"):
            text = _text(part)  # e.g. what was written below a picture, or the footer of a mailing list
            if mail.is_html and part.get_content_subtype() == "plain":
                text = "<br>" + html.escape(text).replace("\n", "<br>")
            mail.body += f"\n{text}" if text.strip() else ""
        else:
            mail.attachments.append(_file(part, number))
    return mail


def split_mbox(raw: bytes) -> list[bytes]:
    """The mails of an .mbox archive. Each begins with a "From " line at the start or after an empty line."""
    starts = list(re.finditer(rb"(?:\A|(?<=\n\n)|(?<=\n\r\n))From [^\n]*\n", raw))
    if not starts:
        return [raw] if raw.strip() else []
    ends = [m.start() for m in starts[1:]] + [len(raw)]
    mails = (raw[m.end() : end] for m, end in zip(starts, ends))
    return [re.sub(rb"(?m)^>(>*From )", rb"\1", m) for m in mails if m.strip()]


def local_time(date: str) -> str:
    """A mail date as local ``YYYY-MM-DD HH:MM``, like the mails written here; other texts stay as they are."""
    try:
        when = parsedate_to_datetime(date)
        return (when.astimezone() if when.tzinfo else when).strftime("%Y-%m-%d %H:%M")
    except (ValueError, TypeError, IndexError, OverflowError, OSError):
        return date


def _clean(text: str) -> str:
    """Bytes that were no valid text cannot be stored or shown."""
    try:
        raw = text.encode("utf-8", "surrogateescape")
    except UnicodeEncodeError:
        raw = text.encode("utf-8", "replace")
    return raw.decode("utf-8", "replace").replace("\0", "")


def _header(msg: EmailMessage, name: str) -> str:
    raw = next((str(v) for k, v in msg.raw_items() if k.lower() == name.lower()), "")
    raw = " ".join(line.strip() for line in raw.splitlines())
    try:  # letters that were sent without encoding
        raw = _decode(raw.encode("ascii", "surrogateescape"), "")
    except UnicodeEncodeError:
        pass
    try:
        return _clean(str(policy.default.header_factory(name, raw))).strip()
    except Exception:  # the parser of Python fails on some broken headers
        return _clean(hms_office_core.outlok_decode_mime_header(raw)).strip()


def _importance(msg: EmailMessage) -> str:
    named = _header(msg, "Importance").capitalize()
    if named in ("High", "Low", "Normal"):
        return named
    return {"1": "High", "2": "High", "4": "Low", "5": "Low"}.get(_header(msg, "X-Priority")[:1], "Normal")


def _decode(raw: bytes, charset: str) -> str:
    name = re.sub(r"^(?:windows|cp|ibm)-?(\d+)$", r"cp\1", charset.strip().lower())
    name = {"unicode-1-1-utf-7": "utf-7"}.get(name, re.sub(r"^(iso-8859-\d+)-[ie]$", r"\1", name))
    for encoding, errors in ((name, "strict"), ("utf-8", "strict"), (name, "replace"), ("cp1252", "replace")):
        if encoding in ("", "us-ascii", "ascii") and errors == "replace":
            continue
        try:
            return _clean(raw.decode(encoding or "utf-8", errors))
        except (LookupError, ValueError):
            continue
    return raw.decode("latin-1")


def _text(part: EmailMessage) -> str:
    return _decode(part.get_payload(decode=True) or b"", str(part.get_param("charset") or ""))


def _is_file(part: EmailMessage) -> bool:
    return part.get_content_disposition() == "attachment" or bool(part.get_filename())


def _find_body(part: EmailMessage) -> EmailMessage | None:
    kind = part.get_content_type()
    if kind in ("text/plain", "text/html"):
        return None if _is_file(part) else part
    if part.get_content_maintype() != "multipart" or not part.is_multipart():
        return None
    found = [b for b in map(_find_body, part.get_payload()) if b is not None]
    if kind == "multipart/alternative":  # the same text several times
        filled = [b for b in found if _text(b).strip()]
        return next((b for b in filled if b.get_content_subtype() == "plain"), (filled or found or [None])[0])
    return found[0] if found else None


def _other_parts(part: EmailMessage, body: EmailMessage | None, alternative: bool = False) -> Iterator[EmailMessage]:
    """Everything except the body and other versions of it."""
    if part.get_content_maintype() == "multipart" and part.is_multipart():
        alternative = alternative or part.get_content_type() == "multipart/alternative"
        for sub in part.get_payload():
            yield from _other_parts(sub, body, alternative)
    elif part is not body and not (
        alternative and part.get_content_type() in ("text/plain", "text/html") and not _is_file(part)
    ):
        yield part


def _file(part: EmailMessage, number: int) -> tuple[str, bytes]:
    name = _clean(str(part.get_filename() or ""))
    if part.get_content_type() == "message/rfc822" and part.is_multipart():
        inner = part.get_payload(0)
        try:
            raw = inner.as_bytes(policy=policy.compat32)
        except Exception:
            raw = str(inner.get_payload()).encode("utf-8", "replace")
        return name or f"{_header(inner, 'Subject') or f'attachment_{number}'}.eml", raw
    payload = part.get_payload(decode=True)
    if payload is None:  # a container of an unusual kind
        payload = part.as_bytes(policy=policy.compat32)
    return name or f"attachment_{number}{mimetypes.guess_extension(part.get_content_type()) or '.bin'}", payload


_RESERVED = re.compile(r"(?i)^(con|prn|aux|nul|com\d|lpt\d)(\.|$)")


def file_name(name: str, max_length: int = 120) -> str:
    """The name of an attachment as Windows permits it."""
    base = re.split(r"[\\/]", name or "")[-1]
    clean = re.sub(r'[<>:"|?*\x00-\x1f\u200e\u200f\u202a-\u202e\u2066-\u2069]', "_", base).strip().rstrip(". ")
    if not clean:
        return "attachment.bin"
    if _RESERVED.match(clean):
        clean = f"_{clean}"
    if len(clean) > max_length:
        ext = PurePath(clean).suffix[:20]
        clean = clean[: max_length - len(ext)].rstrip(". ") + ext
    return clean


def unique_file_names(names: list[str]) -> list[str]:
    """Permitted names, each only once: the second ``image.png`` becomes ``image (2).png``."""
    used: set[str] = set()
    out: list[str] = []
    for name in map(file_name, names):
        candidate, n = name, 1
        while candidate.casefold() in used:
            n += 1
            p = PurePath(name)
            candidate = f"{p.stem} ({n}){p.suffix}"
        used.add(candidate.casefold())
        out.append(candidate)
    return out


def _split_addresses(text: str) -> list[str]:
    """Cut at commas, semicolons and line ends that are not inside quotes or ``<>``."""
    parts, cur, quoted, angle = [], "", False, False
    for i, ch in enumerate(text):
        if ch == '"' and text[max(i - 1, 0)] != "\\":
            quoted = not quoted
        elif not quoted and ch in "<>":
            angle = ch == "<"
        if ch in ",;\r\n" and not quoted and not angle:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
    return [p.strip() for p in (*parts, cur) if p.strip()]


def parse_addresses(text: str) -> tuple[list[Address], list[str]]:
    """The addresses in what was typed, and the entries that are none."""
    good: list[Address] = []
    bad: list[str] = []
    for entry in _split_addresses(text):
        name, spec = parseaddr(entry)
        try:
            local, at, domain = spec.rpartition("@")
            if not domain.isascii():
                domain = domain.encode("idna").decode("ascii")
            address = Address(name, addr_spec=f"{local}{at}{domain}")
            if not address.username or not address.domain:
                raise ValueError(entry)
            good.append(address)
        except Exception:  # Address raises many different kinds
            bad.append(entry)
    return good, bad


def reply_all_addresses(sender: str, recipients: str, cc: str, own: str) -> tuple[str, str]:
    """Whom an answer to everyone goes to (To, CC): nobody twice, and not oneself."""
    seen = {own.strip().casefold()}
    out = []
    for text in (f"{sender}, {recipients}", cc):
        keep = []
        for entry in _split_addresses(text):
            key = (parseaddr(entry)[1] or entry).casefold()
            if key not in seen:
                seen.add(key)
                keep.append(entry)
        out.append(", ".join(keep))
    return out[0] or sender, out[1]
