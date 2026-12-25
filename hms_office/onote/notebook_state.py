"""Notebook data without any window: states to go back to, and the secret part of protected sections."""

from __future__ import annotations

import base64
from collections.abc import Iterable, Iterator
import copy
import json
import os
from typing import Any

from cryptography.exceptions import InvalidTag
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

_NOTHING = object()


# ── States ──


def snapshot(new: Any, old: Any = _NOTHING) -> Any:
    """Copy of ``new`` in which everything equal to ``old`` is the very same object. Never change a snapshot."""
    if isinstance(new, dict):
        before = old if isinstance(old, dict) else {}
        same = isinstance(old, dict) and len(old) == len(new)
        out: dict[str, Any] = {}
        for key, value in new.items():
            was = before.get(key, _NOTHING)
            out[key] = snapshot(value, was)
            same = same and out[key] is was
        return old if same else out
    if isinstance(new, list):
        was_list = old if isinstance(old, list) else []
        by_id = {x["id"]: x for x in was_list if isinstance(x, dict) and "id" in x} if len(was_list) != len(new) else {}
        same = isinstance(old, list) and len(old) == len(new)
        items = []
        for i, value in enumerate(new):
            was = was_list[i] if i < len(was_list) else _NOTHING
            if by_id and isinstance(value, dict):
                was = by_id.get(value.get("id"), was)
            items.append(snapshot(value, was))
            same = same and items[-1] is was
        return old if same else items
    return old if type(old) is type(new) and old == new else new


# ── Password protection ──

OLD_ITERATIONS = 120_000  # files written before the number was stored in them
ITERATIONS = 600_000
_MEDIA_FIELDS = ("image_name", "attachment_name", "audio_name", "audio_path")
SEAL_FIELDS = ("locked", "lock_salt_b64", "lock_nonce_b64", "lock_iterations", "encrypted_pages_b64")


def is_sealed(sec: dict[str, Any]) -> bool:
    return bool(sec.get("encrypted_pages_b64"))


def _file_names(node: Any) -> Iterator[str]:
    if isinstance(node, dict):
        for k, v in node.items():
            if k in _MEDIA_FIELDS and isinstance(v, str):
                yield v
            else:
                yield from _file_names(v)
    elif isinstance(node, list):
        for v in node:
            yield from _file_names(v)


def _files_in(node: Any, media: dict[str, str]) -> set[str]:
    return {name for name in _file_names(node) if name in media}


def _section_id(sec: dict[str, Any]) -> str:
    return str(sec.get("id") or "")


def take_out(nb: dict[str, Any], sid: str, all_protected: set[str]) -> tuple[dict[str, Any], dict[str, Any]]:
    """The notebook without what belongs only to section ``sid``, and that part. ``nb`` itself is not changed.

    That is not only its pages: also its pictures and files, its pages in the recycle bin and its study cards.
    """
    media = nb.get("media") or {}
    sections = nb.get("sections") or []
    pages = [p for s in sections if _section_id(s) == sid for p in s.get("pages") or []]
    bin_all = nb.get("deleted_pages") or []
    bin_mine = [d for d in bin_all if str(d.get("origin_section_id") or "") == sid]
    bin_rest = [d for d in bin_all if str(d.get("origin_section_id") or "") != sid]
    page_ids = {str(p.get("id")) for p in (*pages, *(d.get("page") or {} for d in bin_mine))}
    cards = nb.get("flashcards") or []
    in_clear = _files_in(
        [
            [s for s in sections if _section_id(s) != sid and _section_id(s) not in all_protected],
            [d for d in bin_rest if str(d.get("origin_section_id") or "") not in all_protected],
            [v for k, v in nb.items() if k not in ("sections", "deleted_pages", "media")],
        ],
        media,
    )
    # A file nobody uses any more may come from here (a picture that was deleted), so it is not left readable
    others = _files_in([[s for s in sections if _section_id(s) != sid], bin_rest], media)
    mine = (set(media) - in_clear) - (others - _files_in([pages, bin_mine], media))
    private = {
        "pages": pages,
        "media": {k: media[k] for k in sorted(mine)},
        "deleted_pages": bin_mine,
        "flashcards": [c for c in cards if str(c.get("page_id") or "") in page_ids],
    }
    out = {
        **nb,
        "sections": [{**s, "pages": []} if _section_id(s) == sid else s for s in sections],
        "media": {k: v for k, v in media.items() if k not in mine or k in others},
    }
    if bin_mine:
        out["deleted_pages"] = bin_rest
    if private["flashcards"]:
        out["flashcards"] = [c for c in cards if str(c.get("page_id") or "") not in page_ids]
    return out, private


def _rename_files(node: Any, names: dict[str, str]) -> None:
    if isinstance(node, dict):
        for k, v in node.items():
            if k in _MEDIA_FIELDS and v in names:
                node[k] = names[v]
            else:
                _rename_files(v, names)
    elif isinstance(node, list):
        for v in node:
            _rename_files(v, names)


def free_name(name: str, taken: Iterable[str]) -> str:
    """``name``, or ``name_2`` and so on when it is taken."""
    stem, dot, ext = name.rpartition(".")
    if not dot:
        stem, ext = name, ""
    out, n = name, 2
    while out in taken:
        out = f"{stem}_{n}{dot}{ext}"
        n += 1
    return out


def put_back(nb: dict[str, Any], sid: str, private: dict[str, Any]) -> dict[str, Any]:
    """The opposite of `take_out`. ``nb`` itself is not changed."""
    media = dict(nb.get("media") or {})
    names = {}
    for name, data in (private.get("media") or {}).items():
        new = name if media.get(name) in (None, data) else free_name(name, {*media, *private["media"]})
        if new != name:
            names[name] = new
        media[new] = data
    if names:
        private = copy.deepcopy({k: v for k, v in private.items() if k != "media"})
        _rename_files(private, names)
    out = {
        **nb,
        # A page that got into the section while it was locked is kept
        "sections": [
            {**s, "pages": [*(private.get("pages") or []), *(s.get("pages") or [])]} if _section_id(s) == sid else s
            for s in nb.get("sections") or []
        ],
        "media": media,
    }
    for key in ("deleted_pages", "flashcards"):
        if private.get(key):
            out[key] = [*(nb.get(key) or []), *private[key]]
    return out


def open_section(nb: dict[str, Any], sid: str, private: dict[str, Any]) -> dict[str, Any]:
    """The notebook with the decrypted content of a sealed section in its place."""
    out = put_back(nb, sid, private)
    out["sections"] = [{k: v for k, v in s.items() if k not in SEAL_FIELDS} if _section_id(s) == sid else s for s in out["sections"]]
    return out


class SectionKey:
    """The key made from a password. It is kept while the section is open; the password itself is not."""

    def __init__(self, password: str, salt: bytes | None = None, iterations: int = ITERATIONS) -> None:
        self.salt = salt or os.urandom(16)
        self.iterations = iterations
        kdf = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=self.salt, iterations=iterations)
        self._key = kdf.derive(password.encode("utf-8"))
        self._last: tuple[Any, dict[str, Any]] | None = None

    @classmethod
    def for_section(cls, sec: dict[str, Any], password: str) -> SectionKey:
        rounds = int(sec.get("lock_iterations") or OLD_ITERATIONS)
        if not 1 <= rounds <= 10_000_000:
            raise ValueError("unreasonable number of rounds")
        return cls(password, base64.b64decode(str(sec.get("lock_salt_b64") or "")), rounds)

    def same_password(self, password: str) -> bool:
        return SectionKey(password, self.salt, self.iterations)._key == self._key

    def seal(self, sid: str, private: dict[str, Any]) -> dict[str, Any]:
        """The fields to store in the section. Unchanged content gives the same fields again."""
        state = snapshot(private, self._last[0] if self._last else _NOTHING)
        if self._last is None or state is not self._last[0]:
            nonce = os.urandom(12)
            secret = AESGCM(self._key).encrypt(nonce, json.dumps(private, ensure_ascii=False).encode("utf-8"), sid.encode("utf-8"))
            text = lambda b: base64.b64encode(b).decode("ascii")  # noqa: E731
            values = (True, text(self.salt), text(nonce), self.iterations, text(secret))
            self._last = (state, dict(zip(SEAL_FIELDS, values)))
        return dict(self._last[1])

    def open(self, sec: dict[str, Any]) -> dict[str, Any] | None:
        """The secret part of a sealed section, or None when the key does not fit."""
        try:
            nonce = base64.b64decode(str(sec.get("lock_nonce_b64") or ""))
            secret = base64.b64decode(str(sec["encrypted_pages_b64"]))
            data = json.loads(AESGCM(self._key).decrypt(nonce, secret, _section_id(sec).encode("utf-8")))
        except (InvalidTag, ValueError):
            return None
        if isinstance(data, list):  # older files: the pages alone
            return {"pages": data, "media": {}, "deleted_pages": [], "flashcards": []}
        self._last = (snapshot(data), {k: sec.get(k) for k in SEAL_FIELDS})
        return data
