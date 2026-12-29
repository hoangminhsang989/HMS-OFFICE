"""Pages of a document for the printer and for PDF files.

Each section is laid out in a document of its own, in pixels of 1/96 inch, and painted page by page between
its header and its footnotes and footer.
"""

from __future__ import annotations

import copy
from dataclasses import dataclass, field
import gc
import io
import json
import re
import threading
from typing import Any, Callable
import zipfile

from PySide6.QtCore import QMarginsF, QPointF, QRectF, QSizeF, Qt
from PySide6.QtGui import (
    QAbstractTextDocumentLayout,
    QColor,
    QFont,
    QImage,
    QPageLayout,
    QPageSize,
    QPainter,
    QPen,
    QTextBlockFormat,
    QTextCharFormat,
    QTextCursor,
    QTextDocument,
    QTextFormat,
    QTextOption,
)

import hms_office_core
from hms_office.common.printing import PrintJob, PrintOptions, PrintPages, without_margins

from . import marks
from .doc_bridge import FOOTNOTE_REF, INDENT_TWIPS, ORIGINAL_MEDIA, all_paragraphs, model_to_qtextdocument, qtextdocument_to_model

_PX = 1 / 15.0  # one twip in pixels
_FINE = 10  # The layout is made that much larger, because Qt rounds the size of letters to whole pixels
_FIELDS = {"{PAGE}": "page", "{TRANG}": "page", "{NUMPAGES}": "pages", "{TONGTRANG}": "pages"}
_BOX = "\u2063text box"  # Caption of the tables that stand for text boxes
_CAPTION = 0x100000 + 29
_BREAK_BEFORE = QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore


@dataclass
class _Section:
    width: float
    height: float
    left: float
    top: float
    right: float
    bottom: float
    header_at: float
    footer_at: float
    columns: int = 1
    gap: float = 48.0
    title_page: bool = False
    # "header first", "footer default" and so on -> blocks and pictures
    parts: dict[str, dict[str, Any]] = field(default_factory=dict)
    start: str = ""
    blocks: list[dict[str, Any]] = field(default_factory=list)

    @property
    def text_width(self) -> float:
        return max(48.0, self.width - self.left - self.right)

    @property
    def column_width(self) -> float:
        return max(24.0, (self.text_width - self.gap * (self.columns - 1)) / self.columns)

    @property
    def text_height(self) -> float:
        return max(96.0, self.height - self.top - self.bottom)


@dataclass
class _Page:
    section: _Section
    # Document, its page, and where that is on the paper: x, y, width, height
    pieces: list[tuple[QTextDocument, int, float, float, float, float]] = field(default_factory=list)
    notes: list[QTextDocument] = field(default_factory=list)
    number: int = 1
    first: bool = False
    used: float = 0.0
    down: float = 0.0  # The text stands that much lower, for pages with their text in the middle or at the bottom


def _new_document(width: float, device: QImage) -> QTextDocument:
    doc = QTextDocument()
    doc.setUndoRedoEnabled(False)
    doc.setDefaultFont(QFont("Calibri", 11))
    doc.setUseDesignMetrics(True)
    doc.setDocumentMargin(0)
    option = QTextOption(doc.defaultTextOption())
    option.setTabStopDistance(48)
    doc.setDefaultTextOption(option)
    doc.documentLayout().setPaintDevice(device)
    doc.setTextWidth(width * _FINE)
    return doc


def _measure_as_word(doc: QTextDocument) -> None:
    """The model gives distances in points, and Qt takes them for pixels; some of them are not made larger for the paper either."""
    doc.setIndentWidth(48)
    cursor = QTextCursor(doc)
    block = doc.begin()
    while block.isValid():
        form = block.blockFormat()
        left = form.leftMargin() / 0.75
        exact = int(form.property(INDENT_TWIPS) or 0)
        if form.indent() and exact and block.textList() is None:
            left += exact * _PX - 48 * form.indent()
        above, below = marks.border_room(block)
        values = ((form.topMargin() + above) / 0.75, (form.bottomMargin() + below) / 0.75, left * _FINE, form.rightMargin() / 0.75 * _FINE, form.textIndent() / 0.75 * _FINE)
        if values != (form.topMargin(), form.bottomMargin(), form.leftMargin(), form.rightMargin(), form.textIndent()):
            form.setTopMargin(values[0])
            form.setBottomMargin(values[1])
            form.setLeftMargin(values[2])
            form.setRightMargin(values[3])
            form.setTextIndent(values[4])
            cursor.setPosition(block.position())
            cursor.setBlockFormat(form)
        block = block.next()
    if doc.begin().blockFormat().topMargin() > 0:
        # Qt leaves the space above the very first paragraph out; behind this flat line it does not
        first, letters = QTextBlockFormat(doc.begin().blockFormat()), QTextCharFormat(doc.begin().charFormat())
        cursor.setPosition(0)
        cursor.insertBlock(first, letters)
        flat = QTextBlockFormat()
        flat.setLineHeight(1, QTextBlockFormat.LineHeightTypes.FixedHeight.value)
        flat.setProperty(marks.NO_NUMBER, True)
        cursor.setPosition(0)
        cursor.setBlockFormat(flat)


def _tall(doc: QTextDocument) -> float:
    return doc.size().height() / _FINE


def _header_blocks(archive: zipfile.ZipFile, target: str) -> dict[str, Any]:
    """Read a header or footer part as if it were a document, with page fields as ``{PAGE}``."""
    xml = archive.read(target).decode("utf-8")
    start = re.search(r"<w:(?:hdr|ftr)\b[^>]*>", xml)
    if start is None:
        return {"blocks": []}
    body = re.sub(r"</w:(?:hdr|ftr)>\s*$", "", xml[start.end() :])
    names = re.sub(r"^<w:(?:hdr|ftr)", "", start.group())
    fields: list[list[Any]] = []

    def replace(found: re.Match[str]) -> str:
        kind, code, text = found.group(1), found.group(2), found.group(3)
        if kind == "begin":
            fields.append(["", False])
        elif kind == "separate" and fields:
            fields[-1][1] = True
        elif kind == "end" and fields:
            fields.pop()
        elif code is not None and fields:
            fields[-1][0] += code
        elif text is not None and fields and fields[-1][1]:
            name = (fields[-1][0].split() or [""])[0].upper()
            if name in ("PAGE", "NUMPAGES"):
                fields[-1][0] = "shown"
                return f"<w:t>{{{name}}}</w:t>"
            if name == "SHOWN":
                return "<w:t></w:t>"
        return found.group()

    body = re.sub(
        r'<w:fldChar\b[^>]*?w:fldCharType="(\w+)"[^>]*>|<w:instrText\b[^>]*>(.*?)</w:instrText>|<w:t(?:\s[^>]*)?>(.*?)</w:t>',
        replace,
        body,
        flags=re.S,
    )
    body = re.sub(
        r'(<w:fldSimple\b[^>]*w:instr="\s*(PAGE|NUMPAGES)\b.*?<w:t(?:\s[^>]*)?>)[^<]*',
        lambda found: f"{found.group(1)}{{{found.group(2)}}}",
        body,
        flags=re.S,
    )
    # A page number in a frame of its own at the middle or the right
    body = re.sub(r'<w:framePr\b[^>]*w:xAlign="(center|right)"[^>]*/>', r'<w:jc w:val="\1"/>', body)
    out = io.BytesIO()
    folder, _, name = target.rpartition("/")
    rels = f"{folder}/_rels/{name}.rels"
    with zipfile.ZipFile(out, "w") as copied:
        for part in archive.namelist():
            if part not in ("word/document.xml", "word/_rels/document.xml.rels"):
                copied.writestr(part, archive.read(part))
        copied.writestr("word/document.xml", f"<w:document{names}<w:body>{body}</w:body></w:document>")
        if rels in archive.namelist():
            copied.writestr("word/_rels/document.xml.rels", archive.read(rels))
    model = json.loads(hms_office_core.word_read_docx_bytes_json(out.getvalue()))
    blocks = model["blocks"]
    # Word programs often leave an empty paragraph after the page number
    while len(blocks) > 1 and blocks[-1]["kind"] == "paragraph" and not any(
        run.get("text") or run.get("image_name") for run in blocks[-1]["runs"]
    ):
        blocks.pop()
    return {"blocks": blocks, "media": model["media"]}


def _attribute(xml: str, tag: str, name: str) -> str:
    found = re.search(rf'<w:{tag}\b[^>]*\bw:{name}="([^"]*)"', xml)
    return found.group(1) if found else ""


def _file_sections(original: bytes) -> list[dict[str, Any]]:
    """Margins and headers of each section of the Word file."""
    archive = zipfile.ZipFile(io.BytesIO(original))
    names = archive.namelist()
    if "word/document.xml" not in names:
        return []
    xml = re.sub(r"<w:sectPrChange\b.*?</w:sectPrChange>", "", archive.read("word/document.xml").decode("utf-8"), flags=re.S)
    targets: dict[str, str] = {}
    if "word/_rels/document.xml.rels" in names:
        for rel in re.findall(r"<Relationship\b[^>]*>", archive.read("word/_rels/document.xml.rels").decode("utf-8")):
            pair = [re.search(rf'\b{key}="([^"]*)"', rel) for key in ("Id", "Target")]
            if all(pair):
                target = pair[1].group(1)
                targets[pair[0].group(1)] = target.lstrip("/") if target.startswith("/") else f"word/{target}"
    read: dict[str, dict[str, Any]] = {}
    parts: dict[str, dict[str, Any]] = {}
    sections = []
    for sect in re.findall(r"<w:sectPr\b.*?</w:sectPr>", xml, flags=re.S):
        for kind, rest in re.findall(r"<w:(header|footer)Reference\b([^>]*)>", sect):
            use = re.search(r'w:type="(\w+)"', rest)
            rel = re.search(r'\br:id="([^"]*)"', rest)
            target = targets.get(rel.group(1), "") if rel else ""
            if target in names:
                if target not in read:
                    read[target] = _header_blocks(archive, target)
                parts[f"{kind} {use.group(1) if use else 'default'}"] = read[target]
        margins = {side: _attribute(sect, "pgMar", side) for side in ("left", "right", "top", "bottom", "header", "footer")}
        sections.append(
            {
                "margins": {side: abs(int(float(value))) * _PX for side, value in margins.items() if value},
                "title_page": bool(re.search(r'<w:titlePg(?!\w)(?![^>]*w:val="(?:0|false)")', sect)),
                "parts": dict(parts),
            }
        )
    return sections


def _plain_part(text: str) -> dict[str, Any]:
    tabs = [{"pos_twips": 4680, "align": "center"}, {"pos_twips": 9360, "align": "right"}]
    runs = lambda line: [{"text": line, "font_family": "Calibri", "font_size_pt": 11.0}]  # noqa: E731
    return {"blocks": [{"kind": "paragraph", "runs": runs(line), "tab_stops": tabs} for line in text.split("\n")]}


def _sections(model: dict[str, Any], original: bytes | None, before: dict[str, Any] | None, override: dict[str, Any]) -> list[_Section]:
    setup = model["page_setup"]
    groups: list[tuple[dict[str, Any] | None, list[dict[str, Any]]]] = [(None, [])]
    for index, block in enumerate(model["blocks"]):
        groups[-1][1].append(block)
        for box in model.get("text_boxes") or []:
            if int(box.get("block_index") or 0) == index and str(box.get("text") or "").strip():
                groups[-1][1].append(_text_box(box))
        if block.get("section_break"):
            groups[-1] = (block, groups[-1][1])
            groups.append((None, []))
    if len(groups) > 1 and not groups[-1][1]:
        groups.pop()
    from_file = _file_sections(original) if original else []
    same = len(from_file) == len(groups)
    texts = {
        "header default": "header_text",
        "footer default": "footer_text",
        "header first": "first_header_text",
        "footer first": "first_footer_text",
        "header even": "even_header_text",
        "footer even": "even_footer_text",
    }
    own = {key: str(model.get(name) or "") for key, name in texts.items()}
    kept = {key for key, name in texts.items() if before is not None and own[key] == str(before.get(name) or "")}
    out: list[_Section] = []
    for index, (end, blocks) in enumerate(groups):
        found = from_file[index] if same else (from_file[-1] if from_file else {})
        margins = {
            side: int(setup.get(f"margin_{side}_twips") or 0) * _PX for side in ("left", "right", "top", "bottom")
        }
        margins["header"] = (int(setup.get("header_dist_twips") or 0) or 720) * _PX
        margins["footer"] = (int(setup.get("footer_dist_twips") or 0) or 720) * _PX
        width, height = int(setup["width_twips"]) * _PX, int(setup["height_twips"]) * _PX
        columns, gap = int(setup.get("columns") or 1), (int(setup.get("column_space_twips") or 0) or 720) * _PX
        start = str(setup.get("section_start_type") or "")
        if end is not None:
            if same:
                margins.update(found["margins"])
            columns, start = int(end.get("section_columns") or 1), str(end["section_break"])
            sizes = (int(end.get("section_width_twips") or 0) * _PX, int(end.get("section_height_twips") or 0) * _PX)
            if min(sizes) > 0:
                width, height = sizes
            if bool(end.get("section_landscape")) != (width > height):
                width, height = height, width
        elif not start and index:
            start = str(groups[index - 1][0]["section_break"])
        if override.get("turn"):
            width, height = height, width
        if override.get("margin"):
            margins.update(dict.fromkeys(("left", "right", "top", "bottom"), override["margin"]))
        parts = {key: part for key, part in found.get("parts", {}).items() if key in kept}
        parts.update({key: _plain_part(text) for key, text in own.items() if text and key not in kept})
        section = _Section(
            width=width,
            height=height,
            left=margins["left"] + int(setup.get("gutter_twips") or 0) * _PX,
            top=margins["top"],
            right=margins["right"],
            bottom=margins["bottom"],
            header_at=margins["header"],
            footer_at=margins["footer"],
            columns=max(1, columns),
            gap=gap,
            title_page=bool(found["title_page"]) if same and index + 1 < len(groups) else bool(model.get("different_first_page")),
            parts=parts,
            start=start,
            blocks=blocks,
        )
        last = out[-1] if out else None
        if last is not None and start == "continuous" and (last.width, last.height, last.left, last.right, last.columns) == (
            section.width,
            section.height,
            section.left,
            section.right,
            section.columns,
        ):
            last.blocks += blocks  # Nothing changes there, so the text goes on
        else:
            out.append(section)
    return out


def _text_box(box: dict[str, Any]) -> dict[str, Any]:
    cell = {"text": str(box["text"]), "shading": str(box.get("fill_color") or "")}
    width = int(float(box.get("w_pt") or 180) * 20)
    return {"kind": "table", "rows": [[cell]], "col_widths_twips": [width], "caption": _BOX}


def _note_document(marker: str, text: str, width: float, device: QImage) -> QTextDocument:
    doc = _new_document(width, device)
    cursor = QTextCursor(doc)
    base = cursor.charFormat()
    base.setFontFamilies(["Calibri"])
    base.setFontPointSize(10)
    raised = cursor.charFormat()
    raised.setFontFamilies(["Calibri"])
    raised.setFontPointSize(10)
    raised.setVerticalAlignment(raised.VerticalAlignment.AlignSuperScript)
    cursor.insertText(marker, raised)
    cursor.insertText(" " + text, base)
    return doc


def _markers(doc: QTextDocument) -> list[tuple[int, int]]:
    """Position and ID of each footnote marker."""
    out = []
    block = doc.begin()
    while block.isValid():
        it = block.begin()
        while not it.atEnd():
            part = it.fragment()
            ref = part.charFormat().property(FOOTNOTE_REF)
            if ref:
                out.append((part.position(), int(ref)))
            it += 1
        block = block.next()
    return out


def _line_bottom(doc: QTextDocument, position: int) -> float:
    block = doc.findBlock(position)
    line = block.layout().lineForTextPosition(position - block.position())
    top = doc.documentLayout().blockBoundingRect(block).top()
    return (top + (line.y() + line.height() if line.isValid() else 0)) / _FINE


def _move_to_next_page(doc: QTextDocument, page: int, limit: float) -> bool:
    """Put the first line that ends below ``limit`` on the next page. False: it cannot be moved."""
    layout = doc.documentLayout()
    height = doc.pageSize().height()
    limit *= _FINE
    block = doc.begin()
    while block.isValid():
        rect = layout.blockBoundingRect(block)
        if rect.bottom() > limit:
            break
        block = block.next()
    if not block.isValid() or rect.top() >= (page + 1) * height:
        return True
    cursor = QTextCursor(block)
    if cursor.currentTable() is not None:
        return False
    text = block.layout()
    index = next((i for i in range(text.lineCount()) if rect.top() + text.lineAt(i).rect().bottom() > limit), 0)
    starts_here = rect.top() > page * height + 1
    if index and block.textList() is None:
        cursor.setPosition(block.position() + text.lineAt(index).textStart())
        first = cursor.blockFormat()
        cursor.insertBlock()
        rest = cursor.blockFormat()
        rest.setTextIndent(0)
        rest.setTopMargin(0)
        rest.setPageBreakPolicy(_BREAK_BEFORE)
        cursor.setBlockFormat(rest)
        first.setBottomMargin(0)
        cursor.movePosition(QTextCursor.MoveOperation.PreviousBlock)
        cursor.setBlockFormat(first)
        return True
    if not starts_here:
        return False
    moved = cursor.blockFormat()
    moved.setPageBreakPolicy(_BREAK_BEFORE)
    cursor.setBlockFormat(moved)
    return True


class Pages:
    """The pages of a document model."""

    def __init__(
        self,
        model: dict[str, Any],
        original: bytes | None = None,
        before: dict[str, Any] | None = None,
        *,
        turn: bool = False,
        margin: float = 0.0,
        stop: Callable[[], bool] = lambda: False,
    ) -> None:
        self._stop = stop
        self._device = QImage(1, 1, QImage.Format.Format_RGB32)
        self._device.setDotsPerMeterX(3780 * _FINE)
        self._device.setDotsPerMeterY(3780 * _FINE)
        self._model = model
        self._notes = {int(n["id"]): str(n.get("text") or "") for n in model.get("footnotes") or []}
        self._even = bool(model.get("different_odd_even"))
        for para in all_paragraphs(model["blocks"]):
            if any(run.get("hidden") for run in para.get("runs") or []):
                para["runs"] = [run for run in para["runs"] if not run.get("hidden")]
        self._big: dict[int, dict[int, marks.BigLetter]] = {}
        self._marked: dict[int, marks.Marked] = {}  # Paragraphs are the same on each page
        self._numbers: dict[int, list[tuple[float, float, int]]] | None = None  # by page and place on it
        self.pages: list[_Page] = []
        self._waiting: list[QTextDocument] = []
        sections = _sections(model, original, before, {"turn": turn, "margin": margin})
        ends = [n for n in model.get("endnotes") or [] if str(n.get("text") or "").strip()]
        for index, section in enumerate(sections):
            self._make_room_for_headers(section)
            self._add_section(section, ends if index + 1 == len(sections) else [])
        while self._waiting:
            self._new_page(self.pages[-1].section)
            self._place_notes([], self.pages[-1], 0)
        first = int(model["page_setup"].get("page_number_start") or 0) or 1
        for index, page in enumerate(self.pages):
            page.number = first + index
        self._settle()

    # -- making the pages

    def _settle(self) -> None:
        """Pages that are not full can have their text in the middle or at the bottom."""
        align = str(self._model["page_setup"].get("vertical_align") or "")
        if align not in ("center", "bottom"):
            return
        for page in self.pages:
            if page.notes or any(place[3] != page.section.top for place in page.pieces):
                continue
            lowest = 0.0
            for doc, number, _x, _y, _w, height in page.pieces:
                step = doc.pageSize().height()
                layout, block = doc.documentLayout(), doc.begin()
                while block.isValid():
                    top = layout.blockBoundingRect(block).top()
                    for line in marks.text_lines(block):
                        if int((top + line.y() + 1) // step) == number:
                            lowest = max(lowest, (top + line.y() + line.height() - number * step) / _FINE)
                    block = block.next()
            room = max(0.0, (page.pieces[0][5] if page.pieces else 0.0) - lowest)
            page.down = room / 2 if align == "center" else room

    def _line_numbers(self, index: int) -> list[tuple[float, float, int]]:
        """The numbers beside the lines of a page: left edge of the text, base line, number."""
        setup = self._model["page_setup"]
        if not setup.get("line_numbering"):
            return []
        if self._numbers is None:
            self._numbers = {}
            every, restart = max(1, int(setup.get("line_num_count_by") or 1)), str(setup.get("line_num_restart") or "newPage")
            start = max(1, int(setup.get("line_num_start") or 0) or 1) - 1
            count, section, known = start, None, {}
            for place, page in enumerate(self.pages):
                if restart == "newPage" or (restart == "newSection" and page.section is not section):
                    count = start
                section = page.section
                for doc, number, x, y, _w, _h in page.pieces:
                    if id(doc) not in known:
                        known[id(doc)] = marks.lines_by_page(doc)
                    for _top, base in known[id(doc)].get(number, []):
                        count += 1
                        if count % every == 0:
                            self._numbers.setdefault(place, []).append((x, y + base / _FINE - number * doc.pageSize().height() / _FINE, count))
        return self._numbers.get(index, [])

    def _part(self, page: _Page, kind: str) -> dict[str, Any] | None:
        parts = page.section.parts
        if page.first and page.section.title_page:
            return parts.get(f"{kind} first")
        if self._even and page.number % 2 == 0:
            return parts.get(f"{kind} even")
        return parts.get(f"{kind} default")

    def _part_document(self, part: dict[str, Any], section: _Section, values: dict[str, str]) -> QTextDocument:
        shown = {"blocks": copy.deepcopy(part["blocks"]), "media": part.get("media") or {}}
        for para in all_paragraphs(shown["blocks"]):
            for run in para.get("runs") or []:
                for name, value in _FIELDS.items():
                    run["text"] = str(run.get("text") or "").replace(name, values[value])
        doc = _new_document(section.text_width, self._device)
        model_to_qtextdocument(shown, doc)
        _measure_as_word(doc)
        self._prepare(doc, section.text_width)
        return doc

    def _prepare(self, doc: QTextDocument, width: float, height: float = -1) -> None:
        doc.setUndoRedoEnabled(False)
        doc.setDocumentMargin(0)
        doc.documentLayout().setPaintDevice(self._device)
        if height > 0:
            doc.setPageSize(QSizeF(width * _FINE, height * _FINE))
        else:
            doc.setTextWidth(width * _FINE)

    def _make_room_for_headers(self, section: _Section) -> None:
        values = {"page": "1", "pages": "1"}
        for key, part in section.parts.items():
            height = _tall(self._part_document(part, section, values))
            if key.startswith("header"):
                section.top = max(section.top, min(section.header_at + height, section.height / 2))
            else:
                section.bottom = max(section.bottom, min(section.footer_at + height, section.height / 2))

    def _new_page(self, section: _Section, first: bool = False) -> _Page:
        self.pages.append(_Page(section, first=first))
        return self.pages[-1]

    def _add_section(self, section: _Section, ends: list[dict[str, Any]]) -> None:
        doc = _new_document(section.column_width, self._device)
        model_to_qtextdocument({**self._model, "blocks": section.blocks}, doc)
        _measure_as_word(doc)
        if ends:
            cursor = QTextCursor(doc)
            cursor.movePosition(QTextCursor.MoveOperation.End)
            for number, note in enumerate(ends, 1):
                cursor.insertBlock(type(cursor.blockFormat())(), type(cursor.charFormat())())
                text = f"[e{note.get('id') or number}] {note['text']}"
                char = cursor.charFormat()
                char.setFontFamilies(["Calibri"])
                char.setFontPointSize(10)
                cursor.insertText(("\u2014" * 12 + "\u2028" if number == 1 else "") + text, char)
        width, height, columns = section.column_width, section.text_height, section.columns
        self._big[id(doc)] = marks.make_big_letters(doc)
        self._prepare(doc, width, height)
        markers = _markers(doc)
        page = self.pages[-1] if self.pages else None
        if page is not None and section.start == "continuous" and not markers and not page.notes:
            # A short section goes on below the one before it
            room = page.section.height - page.section.bottom - (page.section.top + page.used)
            total = self._height(doc)
            tall = total / columns if (page.section.width, page.section.height) == (section.width, section.height) else room
            while tall < room:
                self._prepare(doc, width, tall)
                if doc.pageCount() <= columns:
                    self._place(page, section, doc, 0, page.section.top + page.used, tall)
                    page.used += tall
                    return
                tall += 12
            self._prepare(doc, width, height)
        index = 0
        while index < doc.pageCount():
            if self._stop():
                raise InterruptedError
            page = self._new_page(section, first=index == 0)
            self._place(page, section, doc, index, section.top, height)
            here = markers if self._notes else []
            self._place_notes(here, page, index)
            if self._notes:
                markers = _markers(doc)
            index += columns
        last = page
        last.used = height if columns > 1 else self._height(doc) - (index - 1) * height

    @staticmethod
    def _height(doc: QTextDocument) -> float:
        """Where the text ends."""
        layout = doc.documentLayout()
        last = doc.lastBlock()
        bottom = layout.blockBoundingRect(last).bottom()
        for frame in doc.rootFrame().childFrames():
            bottom = max(bottom, layout.frameBoundingRect(frame).bottom())
        return bottom / _FINE

    @staticmethod
    def _place(page: _Page, section: _Section, doc: QTextDocument, index: int, y: float, height: float) -> None:
        for column in range(section.columns):
            x = section.left + column * (section.column_width + section.gap)
            page.pieces.append((doc, index + column, x, y, section.column_width, height))

    def _place_notes(self, markers: list[tuple[int, int]], page: _Page, index: int) -> None:
        """Put the notes of the page at its bottom, and the text that has no room then on the next page."""
        section = page.section
        room = section.text_height
        page.notes, self._waiting = self._waiting, []
        height = 12 + sum(map(_tall, page.notes)) if page.notes else 0.0
        doc = page.pieces[0][0] if page.pieces else None
        own: list[tuple[int, int]] = []
        if doc is not None:
            size = doc.pageSize().height() / _FINE
            pages = range(index, index + section.columns)
            own = [m for m in markers if int((_line_bottom(doc, m[0]) - 1) // size) in pages]
        for position, ref in own:
            marker = doc.findBlock(position)
            shown = next((p.text() for p in _fragments(marker) if p.position() == position), str(ref))
            note = _note_document(shown.strip("[]"), self._notes.get(ref, ""), section.text_width, self._device)
            needed = height + _tall(note) + (0 if page.notes else 12)
            at = _line_bottom(doc, position)
            on = int((at - 1) // size)
            if needed > room * 0.6 or at > on * size + room - needed + 1:
                # The marker itself would go to the next page. Its note goes there too, whatever happens.
                can_move = needed <= room * 0.6 and _move_to_next_page(doc, on, on * size + room - height - (12 if not height else 0) - _tall(note))
                if can_move and int((_line_bottom(doc, position) - 1) // size) not in pages:
                    break
                if not can_move:
                    self._waiting.append(note)
                    continue
            page.notes.append(note)
            height = needed
        if not height or doc is None:
            return
        for on in pages:
            if on >= doc.pageCount():
                break
            if not _move_to_next_page(doc, on, on * size + room - height + 0.5):
                # Text in a table stays, and the notes go to the next page
                self._waiting = page.notes + self._waiting
                page.notes = []
                return

    def starts(self, source: QTextDocument) -> list[int]:
        """Where each page starts in ``source``, the document that the model was made of."""
        counts: list[int] = []
        firsts: dict[int, dict[int, int]] = {}
        done = 0
        for page in self.pages:
            for doc, _index, *_place in page.pieces:
                if id(doc) not in firsts:
                    firsts[id(doc)], done = _first_letters(doc, done)
            found = firsts[id(page.pieces[0][0])].get(page.pieces[0][1]) if page.pieces else None
            counts.append(found if found is not None else counts[-1] if counts else 0)
        # Count the same letters in the source. Spaces do not count, for lines can be broken there.
        out = []
        done = 0
        block = source.begin()
        for count in counts:
            while block.next().isValid() and done + _letters(marks.shown_text(block)) <= count:
                done += _letters(marks.shown_text(block))
                block = block.next()
            at, left = 0, count - done
            text = marks.shown_text(block)
            while at < len(text) and (left > 0 or text[at].isspace()):
                left -= not text[at].isspace()
                at += 1
            out.append(block.position() + at)
        return out

    # -- painting

    def paint(self, painter: QPainter, index: int) -> None:
        """Paint a page. One unit is a pixel of 1/96 inch."""
        page = self.pages[index]
        section = page.section
        setup = self._model["page_setup"]
        watermark = str(self._model.get("watermark") or "")
        if watermark:
            painter.save()
            painter.translate(section.width / 2, section.height / 2)
            painter.rotate(-45)
            font = QFont("Calibri", 1)
            font.setPixelSize(max(20, min(96, int(section.width * 1.1 / max(6, len(watermark)) * 1.6))))
            font.setBold(True)
            painter.setFont(font)
            painter.setPen(QColor("#D9D9D9"))
            painter.drawText(QRectF(-600, -100, 1200, 200), Qt.AlignmentFlag.AlignCenter, watermark)
            painter.restore()
        color = str(setup.get("page_border_color") or "")
        if color:
            painter.setPen(QPen(QColor(color), max(0.5, int(setup.get("page_border_sz") or 4) / 6)))
            painter.drawRect(QRectF(32, 32, section.width - 64, section.height - 64))
        # The margins of facing pages are swapped on the pages with even numbers
        aside = section.right - section.left if self._model.get("mirror_margins") and page.number % 2 == 0 else 0.0
        values = {"page": _numeral(page.number, str(setup.get("page_number_fmt") or "")), "pages": str(len(self.pages))}
        for kind in ("header", "footer"):
            part = self._part(page, kind)
            if part is not None:
                doc = self._part_document(part, section, values)
                tall = _tall(doc)
                y = section.header_at if kind == "header" else section.height - section.footer_at - tall
                self._draw(painter, doc, section.left + aside, y, QRectF(0, 0, section.text_width, tall))
        for doc, number, x, y, width, height in page.pieces:
            if number < doc.pageCount():
                if id(doc) not in self._marked:
                    self._marked[id(doc)] = marks.Marked(doc)
                step = doc.pageSize().height() / _FINE
                self._draw(painter, doc, x + aside, y + page.down - number * step, QRectF(0, number * step, width, height), self._big.get(id(doc)), self._marked[id(doc)])
        if setup.get("column_line_between"):
            painter.setPen(QPen(QColor("#000000"), 0.7))
            for _doc, _number, x, y, _width, height in page.pieces:
                if x > section.left + 1:
                    painter.drawLine(QPointF(x + aside - section.gap / 2, y), QPointF(x + aside - section.gap / 2, y + min(height, page.used or height)))
        numbers = self._line_numbers(index)
        if numbers:
            font = QFont("Calibri", 1)
            font.setPixelSize(15)
            painter.setFont(font)
            painter.setPen(QColor("#000000"))
            for x, base, number in numbers:
                painter.drawText(QPointF(x + aside - 24 - painter.fontMetrics().horizontalAdvance(str(number)), base + page.down), str(number))
        if page.notes:
            y = section.height - section.bottom - sum(map(_tall, page.notes))
            painter.setPen(QPen(QColor("#000000"), 0.7))
            painter.drawLine(int(section.left + aside), int(y - 5), int(section.left + aside + min(192, section.text_width)), int(y - 5))
            for note in page.notes:
                self._draw(painter, note, section.left + aside, y, QRectF(0, 0, section.text_width, _tall(note)))
                y += _tall(note)

    @staticmethod
    def _draw(painter: QPainter, doc: QTextDocument, x: float, y: float, part: QRectF, big: dict[int, marks.BigLetter] | None = None, found: marks.Marked | None = None) -> None:
        painter.save()
        painter.translate(x, y)
        painter.scale(1 / _FINE, 1 / _FINE)
        # Pictures and lines at the edge of the text may stand out a little
        part = part.adjusted(-200, 0, 200, -0.6)
        part = QRectF(part.x() * _FINE, part.y() * _FINE, part.width() * _FINE, part.height() * _FINE)
        painter.setClipRect(part)
        context = QAbstractTextDocumentLayout.PaintContext()
        context.clip = part
        context.palette.setColor(context.palette.ColorRole.Text, QColor("#000000"))
        doc.documentLayout().draw(painter, context)
        found = found or marks.Marked(doc)
        marks.paint_leaders(painter, doc, found, part, _FINE)
        marks.paint_big_letters(painter, doc, big or {}, part)
        painter.setClipRect(part.adjusted(0, -40, 0, 40))  # The border of a paragraph stands around its lines
        marks.paint_borders(painter, doc, found, part, _FINE)
        painter.restore()

    def page_layout(self, index: int) -> QPageLayout:
        section = self.pages[index].section
        short, long = sorted((section.width, section.height))
        # Known sizes are found by their size in points
        size = QPageSize(QSizeF(short * 0.75, long * 0.75), QPageSize.Unit.Point, "", QPageSize.SizeMatchPolicy.FuzzyMatch)
        turned = QPageLayout.Orientation.Landscape if section.width > section.height else QPageLayout.Orientation.Portrait
        layout = QPageLayout(size, turned, QMarginsF(0, 0, 0, 0))
        layout.setMode(QPageLayout.Mode.FullPageMode)
        return layout

    def print_to(self, printer: Any, *, own_paper: bool = True) -> None:
        """Print the pages. Without ``own_paper`` they are made to fit the paper of the printer."""
        chosen = f"{printer.fromPage()}-{printer.toPage() or ''}" if printer.fromPage() else ""
        PrintJob(DocumentPages(self, None if own_paper else printer.pageLayout()), PrintOptions(pages=chosen)).send(printer)


class DocumentPages(PrintPages):
    """For the print page: on the paper of each section, or made to fit ``layout``."""

    def __init__(self, pages: Pages, layout: QPageLayout | None) -> None:
        super().__init__(without_margins(layout) if layout is not None else pages.page_layout(0), len(pages.pages))
        self._own = layout is None
        self._pages = pages

    def layout(self, index: int) -> QPageLayout:
        return self._pages.page_layout(index) if self._own else self._layout

    def paint(self, painter: QPainter, index: int, sheet: QRectF) -> None:
        section = self._pages.pages[index].section
        scale = min(sheet.width() / section.width, sheet.height() / section.height)
        painter.save()
        painter.translate(sheet.center().x() - section.width * scale / 2, sheet.center().y() - section.height * scale / 2)
        painter.scale(scale, scale)
        self._pages.paint(painter, index)
        painter.restore()


def _fragments(block: Any) -> list[Any]:
    out = []
    it = block.begin()
    while not it.atEnd():
        out.append(it.fragment())
        it += 1
    return out


def _numeral(number: int, fmt: str) -> str:
    if fmt in ("lowerLetter", "upperLetter"):
        text = chr(ord("a") + (number - 1) % 26) * ((number - 1) // 26 + 1)
    elif fmt in ("lowerRoman", "upperRoman"):
        text = ""
        for value, sign in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
            text += sign * (number // value)
            number %= value
    else:
        return str(number)
    return text.upper() if fmt.startswith("upper") else text


def _letters(text: str) -> int:
    return len("".join(text.split()))


def _first_letters(doc: QTextDocument, done: int) -> tuple[dict[int, int], int]:
    """The number of letters before each page of ``doc``, and after its end."""
    first: dict[int, int] = {}
    layout = doc.documentLayout()
    height = doc.pageSize().height()
    block = doc.begin()
    while block.isValid():
        table = QTextCursor(block).currentTable()
        if table is None or table.format().property(_CAPTION) != _BOX:
            top = layout.blockBoundingRect(block).top()
            text = block.text()
            lines = block.layout()
            for index in range(lines.lineCount()):
                line = lines.lineAt(index)
                page = int((top + line.y() + 1) // height)
                if page not in first:
                    first[page] = done + _letters(text[: line.textStart()])
            done += _letters(text)
        block = block.next()
    return first, done


class PageCount:
    """Finds where the pages start without holding up the window. Ask ``ready`` from time to time."""

    _running = 0
    _collects = True

    def __init__(self, doc: QTextDocument, parts: dict[str, Any], original: bytes | None, before: dict[str, Any] | None) -> None:
        self.starts: list[int] = []
        self._doc = doc.clone()
        self._doc.setProperty(ORIGINAL_MEDIA, doc.property(ORIGINAL_MEDIA))
        self.stopped = False
        self._work = (copy.deepcopy(parts), original, before)
        # The garbage collector could take away a window while it runs in the thread, which Qt does not allow
        if PageCount._running == 0:
            PageCount._collects = gc.isenabled()
            gc.disable()
        PageCount._running += 1
        self._thread: threading.Thread | None = threading.Thread(target=self._run, name="edoc pages")
        self._thread.start()

    def _run(self) -> None:
        parts, original, before = self._work
        try:
            model = qtextdocument_to_model(self._doc, **parts)
            self.starts = Pages(model, original, before, stop=lambda: self.stopped).starts(self._doc)
        except InterruptedError:
            pass
        except Exception:  # The status bar then goes on without a page number
            self.starts = []

    def ready(self) -> bool:
        if self._thread is not None and not self._thread.is_alive():
            self._finish()
        return self._thread is None

    def stop(self, *, wait: bool = False) -> None:
        self.stopped = True
        if wait:
            self._finish()

    def _finish(self) -> None:
        if self._thread is None:
            return
        self._thread.join()
        self._thread = None
        PageCount._running -= 1
        if PageCount._running == 0 and PageCount._collects:
            gc.enable()
