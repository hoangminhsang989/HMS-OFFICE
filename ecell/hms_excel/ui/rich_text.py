"""Character formats inside one cell: runs as the core keeps them, and their place in an editor."""

from __future__ import annotations

from typing import Any

from PySide6.QtGui import QColor, QFont, QTextCharFormat, QTextCursor, QTextDocument, QTextFormat

Run = dict[str, Any]

# A run in the editor keeps its own settings here; what is not set comes from the cell.
_RUN_PROP = int(QTextFormat.Property.UserProperty) + 17
_KEYS = ("bold", "italic", "underline", "strike", "font_name", "font_size", "color", "vert_align")


def same_runs(a: list[Run], b: list[Run]) -> bool:
    """True when both lists give every character the same look."""

    def plain(runs: list[Run]) -> list[Run]:
        out: list[Run] = []
        for run in runs:
            own = {k: run[k] for k in _KEYS if run.get(k) and run[k] != "none"}
            if out and {k: v for k, v in out[-1].items() if k != "text"} == own:
                out[-1]["text"] += str(run["text"])
            elif run["text"]:
                out.append({**own, "text": str(run["text"])})
        return out if any(len(run) > 1 for run in out) else []

    return plain(a) == plain(b)


def adapt_runs(runs: list[Run], text: str) -> list[Run]:
    """Runs for ``text``, typed in place of the text of ``runs``: what stays keeps its look."""
    old = "".join(str(run["text"]) for run in runs)
    limit = min(len(old), len(text))
    head = 0
    while head < limit and old[head] == text[head]:
        head += 1
    tail = 0
    while tail < limit - head and old[-1 - tail] == text[-1 - tail]:
        tail += 1
    if not head and not tail:
        return []
    added = text[head : len(text) - tail]
    out: list[Run] = []
    pos = 0
    for run in runs:
        chunk = str(run["text"])
        start, pos = pos, pos + len(chunk)
        kept = chunk[: max(0, head - start)] if start < head else ""
        # New characters look like the one before them.
        if added and (start < head <= pos or (head == 0 and start == 0)):
            kept += added
        cut = len(old) - tail
        if pos > cut:
            kept += chunk[max(0, cut - start) :]
        if kept:
            out.append({**run, "text": kept})
    return out


def font_patch_to_run(patch: dict[str, Any]) -> Run:
    """The part of a cell font patch that single characters can have."""
    out: Run = {}
    for src, dst in (("bold", "bold"), ("italic", "italic"), ("strikethrough", "strike")):
        if patch.get(src) is not None:
            out[dst] = bool(patch[src])
    if patch.get("underline") is not None:
        out["underline"] = str(patch["underline"]) != "none"
    if patch.get("name"):
        out["font_name"] = str(patch["name"])
    if patch.get("size"):
        out["font_size"] = float(patch["size"])
    if "color_rgb" in patch:
        rgb = patch["color_rgb"]
        out["color"] = None if rgb is None else f"FF{int(rgb) & 0xFFFFFF:06X}"
    if patch.get("vert_align") is not None:
        out["vert_align"] = str(patch["vert_align"])
    for flag, name in (("superscript", "superscript"), ("subscript", "subscript")):
        if patch.get(flag) is not None:
            out["vert_align"] = name if patch[flag] else "none"
    return out


def cell_font_run(font: dict[str, Any]) -> Run:
    """The font of a cell written as the settings of a run."""
    return {
        "bold": bool(font.get("bold")),
        "italic": bool(font.get("italic")),
        "underline": str(font.get("underline") or "none") != "none",
        "strike": bool(font.get("strikethrough")),
        "font_name": str(font.get("name") or "Calibri"),
        "font_size": float(font.get("size") or 11.0),
        "color": None if font.get("color_rgb") is None else f"FF{int(font['color_rgb']) & 0xFFFFFF:06X}",
        "vert_align": str(font.get("vert_align") or "none"),
    }


def run_format(run: Run, zoom: float) -> QTextCharFormat:
    """How a run looks in the cell editor."""
    fmt = QTextCharFormat()
    fmt.setProperty(_RUN_PROP, {k: run.get(k) for k in _KEYS})
    fmt.setFontWeight(QFont.Weight.Bold if run.get("bold") else QFont.Weight.Normal)
    fmt.setFontItalic(bool(run.get("italic")))
    fmt.setFontUnderline(bool(run.get("underline")))
    fmt.setFontStrikeOut(bool(run.get("strike")))
    if run.get("font_name"):
        fmt.setFontFamilies([str(run["font_name"])])
    if run.get("font_size"):
        fmt.setFontPointSize(max(1.0, float(run["font_size"]) * zoom))
    if run.get("color"):
        fmt.setForeground(QColor(f"#{str(run['color'])[-6:]}"))
    shift = str(run.get("vert_align") or "none")
    if shift == "superscript":
        fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSuperScript)
    elif shift == "subscript":
        fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSubScript)
    return fmt


def read_format(fmt: QTextCharFormat) -> Run | None:
    """The own settings of a stretch of text; None when it looks like the cell."""
    prop = fmt.property(_RUN_PROP)
    return dict(prop) if prop else None


def _pieces(doc: QTextDocument) -> list[tuple[int, int, Run | None]]:
    """Every stretch of the document with one look: start, length and its own settings."""
    out: list[tuple[int, int, Run | None]] = []
    block = doc.begin()
    while block.isValid():
        it = block.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid():
                out.append((frag.position(), frag.length(), read_format(frag.charFormat())))
            it += 1
        block = block.next()
    return out


def load_runs(doc: QTextDocument, runs: list[Run], zoom: float) -> None:
    """Gives the text already in ``doc`` the look of ``runs``."""
    pos = 0
    for run in runs:
        length = len(str(run["text"]).encode("utf-16-le")) // 2
        if any(run.get(k) for k in _KEYS if k != "vert_align") or run.get("vert_align") not in (None, "none"):
            cur = QTextCursor(doc)
            cur.setPosition(pos)
            cur.setPosition(pos + length, QTextCursor.MoveMode.KeepAnchor)
            cur.setCharFormat(run_format(run, zoom))
        pos += length


def read_runs(doc: QTextDocument) -> list[Run]:
    """Runs of the text in ``doc``; empty when no character has a look of its own."""
    text = doc.toPlainText()
    raw = text.encode("utf-16-le")
    out: list[Run] = []
    end = 0
    for start, length, own in _pieces(doc):
        # The line breaks between blocks are in no fragment: they go with what is before them.
        gap = raw[end * 2 : start * 2].decode("utf-16-le")
        if gap and out:
            out[-1]["text"] += gap
        elif gap:
            out.append({"text": gap})
        end = start + length
        chunk = raw[start * 2 : end * 2].decode("utf-16-le")
        own = own or {}
        if out and {k: v for k, v in out[-1].items() if k != "text"} == own:
            out[-1]["text"] += chunk
        else:
            out.append({**own, "text": chunk})
    rest = raw[end * 2 :].decode("utf-16-le")
    if rest and out:
        out[-1]["text"] += rest
    return out if any(len(run) > 1 for run in out) else []


def format_at(cursor: QTextCursor, base: Run) -> Run:
    """Settings of the first selected character, or of the next one to be typed."""
    probe = QTextCursor(cursor)
    if cursor.hasSelection():
        probe.setPosition(cursor.selectionStart() + 1)
    return read_format(probe.charFormat()) or dict(base)


def change_selection(cursor: QTextCursor, patch: Run, base: Run, zoom: float) -> None:
    """Changes the look of the selected characters and leaves their other settings alone."""
    lo, hi = cursor.selectionStart(), cursor.selectionEnd()
    doc = cursor.document()
    todo = [
        (max(lo, start), min(hi, start + length), {**(own or base), **patch})
        for start, length, own in _pieces(doc)
        if start < hi and start + length > lo
    ]
    edit = QTextCursor(doc)
    edit.beginEditBlock()
    for start, end, run in todo:
        edit.setPosition(start)
        edit.setPosition(end, QTextCursor.MoveMode.KeepAnchor)
        edit.setCharFormat(run_format(run, zoom))
    edit.endEditBlock()
