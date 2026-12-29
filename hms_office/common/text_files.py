"""Plain text and HTML files in the encodings that office computers have."""

from __future__ import annotations

import codecs
import ctypes
import locale
from pathlib import Path
import re
import sys
import unicodedata

TONES = "\u0300\u0301\u0303\u0309\u0323"
BOMS = ((codecs.BOM_UTF8, "utf-8-sig"), (codecs.BOM_UTF16_LE, "utf-16"), (codecs.BOM_UTF16_BE, "utf-16"))
EAST_ASIAN = ("cp949", "cp932", "cp936", "cp950", "cp874")


def _system_encoding() -> str:
    if sys.platform == "win32":
        return f"cp{ctypes.windll.kernel32.GetACP()}"
    return locale.getpreferredencoding(False)


def _guess_encoding(data: bytes) -> str:
    """Return the encoding of ``data``, which has no byte order mark."""
    if data[:4000].count(0) > len(data[:4000]) // 5:
        return "utf-16-le" if data[1:4000:2].count(0) >= data[:4000:2].count(0) else "utf-16-be"
    named = re.search(rb"<meta[^>]+charset\s*=\s*[\"']?([\w-]+)", data[:2000], re.IGNORECASE)
    for name in ("utf-8", named.group(1).decode("ascii") if named else "", _system_encoding()):
        try:
            if name == "utf-8" or name.lower() in EAST_ASIAN or (named and name == named.group(1).decode("ascii")):
                data.decode(name)
                return name
        except (LookupError, UnicodeDecodeError):
            pass
    try:
        text = data.decode("cp1258")
        marks = [i for i, c in enumerate(text) if c in TONES]
        if marks and all(i and unicodedata.normalize("NFD", text[i - 1])[0] in "aeiouyAEIOUY" for i in marks):
            return "cp1258"
        data.decode("cp1252")
        return "cp1252"
    except UnicodeDecodeError:
        return "latin-1"


def read_text(path: Path) -> tuple[str, str]:
    """Return the text of a file and the encoding to save it with again."""
    data = path.read_bytes()
    encoding = next((name for bom, name in BOMS if data.startswith(bom)), None) or _guess_encoding(data)
    text = data.decode(encoding, errors="replace")
    if encoding == "cp1258":
        text = unicodedata.normalize("NFC", text)
    return text.replace("\r\n", "\n").replace("\r", "\n"), encoding


def _split_tones(error: UnicodeError) -> tuple[bytes, int]:
    """Code page 1258 writes the tone of a Vietnamese letter behind the letter."""
    assert isinstance(error, UnicodeEncodeError)
    out = b""
    for char in error.object[error.start : error.end]:
        parts = unicodedata.normalize("NFD", char)
        tone = "".join(c for c in parts if c in TONES)
        letter = unicodedata.normalize("NFC", "".join(c for c in parts if c not in TONES))
        if not tone:
            raise error
        out += (letter + tone).encode("cp1258")
    return out, error.end


codecs.register_error("hms-split-tones", _split_tones)


def write_text(path: Path, text: str, encoding: str) -> str:
    """Write ``text``, as UTF-8 if ``encoding`` lacks some of its letters. Returns the encoding used."""
    from hms_office.common.safe_files import atomic_path

    text = text.replace("\n", "\r\n")
    try:
        data = text.encode(encoding, "hms-split-tones" if encoding == "cp1258" else "strict")
    except UnicodeError:
        encoding = "utf-8-sig"
        data = text.encode(encoding)
    with atomic_path(path) as tmp:
        tmp.write_bytes(data)
    return encoding
