"""Bidirectional bridge between Qt QTextDocument and Rust WordprocessingML JSON."""

from __future__ import annotations

import base64
from collections.abc import Iterator
import json
from pathlib import Path
from typing import Any

from PySide6.QtCore import QByteArray, QUrl, Qt
from PySide6.QtGui import (
    QColor,
    QFont,
    QImage,
    QTextBlock,
    QTextBlockFormat,
    QTextCharFormat,
    QTextCursor,
    QTextDocument,
    QTextFrame,
    QTextFrameFormat,
    QTextImageFormat,
    QTextList,
    QTextListFormat,
    QTextOption,
    QTextTable,
    QTextTableCellFormat,
    QTextTableFormat,
)

# Marks an empty block that exists only because Qt needs one next to a table
FILLER_BLOCK = 0x100000 + 189
# Exact left indent; Qt itself only stores whole steps of half an inch
INDENT_TWIPS = 0x100000 + 190
SECTION_MARGINS = 0x100000 + 191
REVISION_LOOK = 0x100000 + 192  # JSON: colour, underline and strike that a tracked change hides
COMMENT_IDS = 0x100000 + 193  # "1,2": comments on this text, or on an empty paragraph
FOOTNOTE_REF = 0x100000 + 194  # ID of the note that the marker "[1]" stands for
ENDNOTE_REF = 0x100000 + 195
SRC = 0x100000 + 196  # Number of the paragraph or table in the file it came from
LIST_ID = 0x100000 + 197
LIST_FMT = 0x100000 + 198
LIST_TEXT = 0x100000 + 199
LIST_START = 0x100000 + 200
NO_BORDERS = 0x100000 + 201
# IDs from here on belong to lists that were made in the editor
NEW_LIST = 1_000_000
REVISION_COLORS = {"ins": "#185abd", "del": "#c4314b", "moveFrom": "#0f766e", "moveTo": "#0f766e"}

# Document property: image name -> [base64 as read, key of the image made from it]
ORIGINAL_MEDIA = "hmsOriginalMedia"

STYLE_FONT_PT: dict[str, tuple[float, bool, str]] = {
    "Title": (24.0, True, "#185ABD"),
    "Subtitle": (14.0, False, "#595959"),
    "Heading1": (16.0, True, "#185ABD"),
    "Heading2": (13.0, True, "#185ABD"),
    "Heading3": (12.0, True, "#1F4E79"),
    "Quote": (11.0, False, "#404040"),
}

HIGHLIGHT_NAME_TO_HEX: dict[str, str] = {
    "yellow": "#FEF08A",
    "green": "#BBF7D0",
    "cyan": "#BAE6FD",
    "magenta": "#FBCFE8",
    "red": "#FECACA",
    "lightgray": "#E5E7EB",
}
HIGHLIGHT_HEX_TO_NAME: dict[str, str] = {v.lower(): k for k, v in HIGHLIGHT_NAME_TO_HEX.items()}

ALIGN_TO_QT = {
    "left": Qt.AlignmentFlag.AlignLeft,
    "center": Qt.AlignmentFlag.AlignHCenter,
    "right": Qt.AlignmentFlag.AlignRight,
    "both": Qt.AlignmentFlag.AlignJustify,
    "justify": Qt.AlignmentFlag.AlignJustify,
}


_LIST = QTextListFormat.Style
NUMBER_STYLES = {
    "decimal": _LIST.ListDecimal,
    "lowerLetter": _LIST.ListLowerAlpha,
    "upperLetter": _LIST.ListUpperAlpha,
    "lowerRoman": _LIST.ListLowerRoman,
    "upperRoman": _LIST.ListUpperRoman,
}
# What a numbered list looks like when nothing else is set, by level
USUAL_NUMBERS = (("decimal", "%1."), ("lowerLetter", "%2."), ("lowerRoman", "%3."), ("decimal", "(%4)"))


def blocks_text(blocks: list[dict[str, Any]]) -> str:
    """Return the plain text of the content of a table cell, as the core does."""
    lines: list[str] = []
    for blk in blocks:
        if blk.get("kind") == "table":
            lines += [blocks_text(c.get("blocks") or []) for row in blk.get("rows") or [] for c in row]
        else:
            lines.append("".join(str(run.get("text") or "") for run in blk.get("runs") or []))
    return "\n".join(lines)


def all_paragraphs(blocks: list[dict[str, Any]]) -> Iterator[dict[str, Any]]:
    """Return the paragraphs of a model, also those in tables."""
    for blk in blocks:
        if blk.get("kind") == "table":
            for row in blk.get("rows") or []:
                for cell in row:
                    yield from all_paragraphs(cell.get("blocks") or [])
        else:
            yield blk


def note_marker(kind: int, note_id: int) -> str:
    return f"[{note_id}]" if kind == FOOTNOTE_REF else f"[e{note_id}]"


def _ids(value: Any) -> list[int]:
    return [int(v) for v in str(value or "").split(",") if v]


def _filler_beside_table(blk: QTextBlock) -> bool:
    """Tell whether ``blk`` is an empty block that exists only because of the table next to it."""
    if blk.text() or not blk.blockFormat().property(FILLER_BLOCK):
        return False
    frame = QTextCursor(blk).currentFrame()
    for other in (blk.previous(), blk.next()):
        inner = QTextCursor(other).currentFrame() if other.isValid() else None
        if isinstance(inner, QTextTable) and inner != frame and inner.parentFrame() == frame:
            return True
    return False


def _list_to_model(qlist: QTextList, level: int) -> dict[str, Any]:
    lf = qlist.format()
    out = {"list_kind": "bullet", "list_id": int(lf.property(LIST_ID) or 0) or NEW_LIST + qlist.objectIndex()}
    fmt = next((name for name, style in NUMBER_STYLES.items() if style == lf.style()), "")
    if fmt:
        out["list_kind"] = "numbered"
        own = str(lf.property(LIST_FMT) or "")
        out["list_fmt"] = own or ("" if fmt == USUAL_NUMBERS[level][0] else fmt)
        out["list_text"] = str(lf.property(LIST_TEXT) or "")
        out["list_start"] = int(lf.property(LIST_START) or 0)
    return out


def _numbers_like(lf: QTextListFormat, blk: dict[str, Any], level: int, above: list[int]) -> None:
    """Make ``lf`` show the numbers as the file defines them. ``above`` are the numbers of the outer levels."""
    lf.setStyle(NUMBER_STYLES[USUAL_NUMBERS[level][0]])
    fmt, text = str(blk.get("list_fmt") or ""), str(blk.get("list_text") or "")
    if fmt:
        lf.setProperty(LIST_FMT, fmt)
        lf.setStyle(NUMBER_STYLES.get(fmt, _LIST.ListDecimal))
    if text:
        lf.setProperty(LIST_TEXT, text)
        for i, number in enumerate(above, 1):
            text = text.replace(f"%{i}", str(number))
        prefix, _, suffix = text.partition(f"%{level + 1}")
        lf.setNumberPrefix(prefix)
        lf.setNumberSuffix(suffix)
    start = int(blk.get("list_start") or 0)
    if start > 0:
        lf.setProperty(LIST_START, start)
        lf.setStart(start)


def _tie_notes(model: dict[str, Any]) -> None:
    """Find out which comments and notes have a mark in the text; without it they are gone."""
    blocks = model.get("blocks") or []
    runs = [run for p in all_paragraphs(blocks) for run in p.get("runs") or []]
    marked = {
        "comments": {i for run in runs for i in run.get("comment_ids") or []},
        "footnotes": {run.get("footnote_ref") for run in runs},
        "endnotes": {run.get("endnote_ref") for run in runs},
    }
    from_file = any(p.get("src") for p in blocks)
    for kind, ids in marked.items():
        for note in model.get(kind) or []:
            if note.get("id") in ids:
                note["anchored"] = True
            elif from_file:
                # In a text box, for example, which the editor does not show
                note["elsewhere"] = not note.get("anchored")
            elif kind == "comments":
                at = int(note.get("block_index") or 0)
                blk = blocks[at] if at < len(blocks) else {}
                own = [run for p in all_paragraphs([blk]) for run in p.get("runs") or [] if run.get("text")]
                for run in own:
                    run["comment_ids"] = [*(run.get("comment_ids") or []), int(note.get("id") or 0)]
                note["anchored"] = bool(own)


def _notes_at(notes: list[dict[str, Any]] | None, places: dict[int, int]) -> list[dict[str, Any]]:
    """Return the notes with the number of the block they are in now, without those whose text is gone."""
    out = []
    for note in notes or []:
        at = places.get(int(note.get("id") or 0))
        if at is not None:
            out.append({**note, "block_index": at})
        elif not note.get("anchored"):
            out.append(note)
    return out


def qt_align_to_str(align: Qt.AlignmentFlag) -> str:
    if align & Qt.AlignmentFlag.AlignHCenter:
        return "center"
    if align & Qt.AlignmentFlag.AlignRight:
        return "right"
    if align & Qt.AlignmentFlag.AlignJustify:
        return "both"
    return "left"


def _blocks_to_model(qdoc: QTextDocument, it: QTextFrame.iterator, media: dict[str, str]) -> list[dict[str, Any]]:
    """Return the paragraphs and tables from ``it`` on, and add the images in them to ``media``."""
    blocks: list[dict[str, Any]] = []
    while not it.atEnd():
        tbl = it.currentFrame()
        if isinstance(tbl, QTextTable):
            rows_data: list[list[dict[str, Any]]] = []
            for r in range(tbl.rows()):
                row_cells: list[dict[str, Any]] = []
                c = 0
                while c < tbl.columns():
                    cell = tbl.cellAt(r, c)
                    if cell.column() != c:
                        c += 1
                        continue
                    c_span = max(1, int(cell.columnSpan()))
                    r_span = max(1, int(cell.rowSpan()))
                    if cell.row() != r:
                        row_cells.append(
                            {
                                "text": "",
                                "bold": False,
                                "shading": "",
                                "align": "",
                                "col_span": c_span if c_span > 1 else 0,
                                "v_align": "",
                                "v_merge": "continue",
                            }
                        )
                        c += c_span
                        continue
                    c_fmt = cell.format().toTableCellFormat()
                    bg = ""
                    if c_fmt.background().style() != Qt.BrushStyle.NoBrush:
                        bg = c_fmt.background().color().name()
                    v_align = str(c_fmt.property(0x100000 + 12) or "").strip().lower()
                    if not v_align:
                        cva = c_fmt.verticalAlignment()
                        if cva == QTextCharFormat.VerticalAlignment.AlignMiddle:
                            v_align = "center"
                        elif cva == QTextCharFormat.VerticalAlignment.AlignBottom:
                            v_align = "bottom"
                        elif cva == QTextCharFormat.VerticalAlignment.AlignTop:
                            v_align = "top"
                    content = _blocks_to_model(qdoc, cell.begin(), media)
                    is_bold = False
                    fcur = cell.firstCursorPosition()
                    # The format of the first character, which is the one after the cursor
                    fchar = QTextCursor(fcur)
                    if fcur.block().length() > 1:
                        fchar.movePosition(QTextCursor.MoveOperation.NextCharacter)
                    fc = fchar.charFormat()
                    if fc.fontWeight() >= QFont.Weight.Bold:
                        is_bold = True
                    has_color = fc.foreground().style() != Qt.BrushStyle.NoBrush
                    cell_align = qt_align_to_str(fcur.blockFormat().alignment())
                    if cell_align == "left":
                        cell_align = ""
                    row_cells.append(
                        {
                            "text": blocks_text(content),
                            "blocks": content,
                            "bold": is_bold,
                            "italic": fc.fontItalic(),
                            "font_family": (fc.fontFamilies() or [""])[0],
                            "font_size_pt": max(0.0, fc.fontPointSize()),
                            "color": fc.foreground().color().name() if has_color else "",
                            "shading": bg,
                            "align": cell_align,
                            "col_span": c_span if c_span > 1 else 0,
                            "v_align": v_align,
                            "v_merge": "restart" if r_span > 1 else "",
                            "text_direction": str(c_fmt.property(0x100000 + 39) or "").strip(),
                            "diagonal_border": str(c_fmt.property(0x100000 + 44) or "").strip(),
                            "no_wrap": bool(c_fmt.property(0x100000 + 86)),
                            "fit_text": bool(c_fmt.property(0x100000 + 87)),
                            "margin_top_twips": max(0, int(c_fmt.property(0x100000 + 100) or 0)),
                            "margin_bottom_twips": max(0, int(c_fmt.property(0x100000 + 101) or 0)),
                            "margin_left_twips": max(0, int(c_fmt.property(0x100000 + 102) or 0)),
                            "margin_right_twips": max(0, int(c_fmt.property(0x100000 + 103) or 0)),
                            "hide_mark": bool(c_fmt.property(0x100000 + 116)),
                            "cnf_style": str(c_fmt.property(0x100000 + 117) or "").strip(),
                            "tc_pr_change_author": str(c_fmt.property(0x100000 + 173) or "").strip(),
                            "tc_pr_change_date": str(c_fmt.property(0x100000 + 174) or "").strip(),
                        }
                    )
                    c += c_span
                rows_data.append(row_cells)
            tf = tbl.format()
            header_row = bool(tf.headerRowCount() > 0)
            tbl_align = str(tf.property(0x100000 + 14) or "").strip().lower()
            if not tbl_align:
                ta = tf.alignment()
                if ta & Qt.AlignmentFlag.AlignHCenter:
                    tbl_align = "center"
                elif ta & Qt.AlignmentFlag.AlignRight:
                    tbl_align = "right"
            raw_cw = tf.property(0x100000 + 15)
            col_widths_twips: list[int] = []
            if isinstance(raw_cw, str) and raw_cw.strip():
                try:
                    col_widths_twips = [max(360, int(v)) for v in raw_cw.split(",") if v.strip()]
                except Exception:
                    col_widths_twips = []
            banded_rows = bool(tf.property(0x100000 + 19))
            border_color = str(tf.property(0x100000 + 20) or "").strip()
            row_height_twips = max(0, int(tf.property(0x100000 + 24) or 0))
            cell_margin_twips = max(0, int(tf.property(0x100000 + 25) or 0))
            cant_split_rows = bool(tf.property(0x100000 + 28))
            tbl_caption = str(tf.property(0x100000 + 29) or "").strip()
            tbl_description = str(tf.property(0x100000 + 65) or "").strip()
            cell_spacing_twips = max(0, int(tf.property(0x100000 + 54) or 0))
            last_row = bool(tf.property(0x100000 + 61))
            first_column = bool(tf.property(0x100000 + 62))
            last_column = bool(tf.property(0x100000 + 63))
            banded_columns = bool(tf.property(0x100000 + 64))
            layout_fixed = bool(tf.property(0x100000 + 67))
            wrap_around_text = bool(tf.property(0x100000 + 71))
            float_h_align = str(tf.property(0x100000 + 72) or "").strip()
            float_v_offset_twips = int(tf.property(0x100000 + 73) or 0)
            tbl_indent_twips = int(tf.property(0x100000 + 79) or 0)
            bidi_visual = bool(tf.property(0x100000 + 80))
            style_row_band_size = max(0, int(tf.property(0x100000 + 118) or 0))
            style_col_band_size = max(0, int(tf.property(0x100000 + 119) or 0))
            raw_hr = tf.property(0x100000 + 120)
            hidden_rows: list[int] = []
            if isinstance(raw_hr, str) and raw_hr.strip():
                try:
                    hidden_rows = [int(v) for v in json.loads(raw_hr) if int(v) >= 0]
                except Exception:
                    hidden_rows = []
            raw_rcnf = tf.property(0x100000 + 121)
            row_cnf_styles: list[str] = []
            if isinstance(raw_rcnf, str) and raw_rcnf.strip():
                try:
                    row_cnf_styles = [str(v) for v in json.loads(raw_rcnf)]
                except Exception:
                    row_cnf_styles = []
            style_header_fill_hex = str(tf.property(0x100000 + 137) or "").strip()
            style_band_fill_hex = str(tf.property(0x100000 + 138) or "").strip()
            style_last_row_fill_hex = str(tf.property(0x100000 + 139) or "").strip()
            style_first_col_bold = bool(tf.property(0x100000 + 140))
            tbl_pr_change_author = str(tf.property(0x100000 + 171) or "").strip()
            tbl_pr_change_date = str(tf.property(0x100000 + 172) or "").strip()
            raw_row_revs = tf.property(0x100000 + 180)
            row_revisions: list[dict[str, Any]] = []
            if isinstance(raw_row_revs, str) and raw_row_revs.strip():
                try:
                    parsed_rr = json.loads(raw_row_revs)
                    if isinstance(parsed_rr, list):
                        row_revisions = [dict(x) for x in parsed_rr if isinstance(x, dict)]
                except Exception:
                    row_revisions = []
            raw_tgc = tf.property(0x100000 + 181)
            tbl_grid_change_widths_twips: list[int] = []
            if isinstance(raw_tgc, str) and raw_tgc.strip():
                try:
                    parsed_tgc = json.loads(raw_tgc)
                    if isinstance(parsed_tgc, list):
                        tbl_grid_change_widths_twips = [int(v) for v in parsed_tgc if int(v or 0) > 0]
                except Exception:
                    tbl_grid_change_widths_twips = []
            blocks.append(
                {
                    "kind": "table",
                    "src": int(tf.property(SRC) or 0),
                    "no_borders": bool(tf.property(NO_BORDERS)) and tf.border() == 0,
                    "rows": rows_data,
                    "header_row": header_row,
                    "align": tbl_align,
                    "col_widths_twips": col_widths_twips,
                    "banded_rows": banded_rows,
                    "border_color": border_color,
                    "row_height_twips": row_height_twips,
                    "cell_margin_twips": cell_margin_twips,
                    "cant_split_rows": cant_split_rows,
                    "caption": tbl_caption,
                    "description": tbl_description,
                    "cell_spacing_twips": cell_spacing_twips,
                    "last_row": last_row,
                    "first_column": first_column,
                    "last_column": last_column,
                    "banded_columns": banded_columns,
                    "layout_fixed": layout_fixed,
                    "wrap_around_text": wrap_around_text,
                    "float_h_align": float_h_align,
                    "float_v_offset_twips": float_v_offset_twips,
                    "indent_twips": tbl_indent_twips,
                    "bidi_visual": bidi_visual,
                    "style_row_band_size": style_row_band_size,
                    "style_col_band_size": style_col_band_size,
                    "hidden_rows": hidden_rows,
                    "row_cnf_styles": row_cnf_styles,
                    "style_header_fill_hex": style_header_fill_hex,
                    "style_band_fill_hex": style_band_fill_hex,
                    "style_last_row_fill_hex": style_last_row_fill_hex,
                    "style_first_col_bold": style_first_col_bold,
                    "tbl_pr_change_author": tbl_pr_change_author,
                    "tbl_pr_change_date": tbl_pr_change_date,
                    "row_revisions": row_revisions,
                    "tbl_grid_change_widths_twips": tbl_grid_change_widths_twips,
                }
            )
            it += 1
            continue

        blk = it.currentBlock()
        if blk.isValid() and _filler_beside_table(blk):
            it += 1
            continue
        if blk.isValid():
            bf = blk.blockFormat()
            style_id = str(bf.property(0x100000 + 1) or "")
            list_kind = ""
            list_level = 0
            numbers: dict[str, Any] = {}
            if blk.textList() is not None:
                raw_lvl = bf.property(0x100000 + 21)
                if raw_lvl is not None:
                    list_level = max(0, min(3, int(raw_lvl)))
                else:
                    list_level = max(0, min(3, int(blk.textList().format().indent()) - 1))
                numbers = _list_to_model(blk.textList(), list_level)
                list_kind = numbers["list_kind"]
            page_break = bool(bf.pageBreakPolicy() & QTextBlockFormat.PageBreakFlag.PageBreak_AlwaysBefore)

            runs: list[dict[str, Any]] = []
            fit = blk.begin()
            while not fit.atEnd():
                frag = fit.fragment()
                if frag.isValid():
                    cf = frag.charFormat()
                    txt = frag.text().replace("\u2028", "\n")
                    if cf.isImageFormat():
                        im_fmt = cf.toImageFormat()
                        name = im_fmt.name() or f"image{len(media) + 1}.png"
                        fname = Path(name).name or f"image{len(media) + 1}.png"
                        res = qdoc.resource(QTextDocument.ResourceType.ImageResource, QUrl(im_fmt.name()))
                        w_px = int(im_fmt.width() or 240)
                        h_px = int(im_fmt.height() or 160)
                        if isinstance(res, QImage) and not res.isNull():
                            original = (qdoc.property(ORIGINAL_MEDIA) or {}).get(fname)
                            if original and original[1] == str(res.cacheKey()):
                                media[fname] = original[0]
                            else:
                                ba = QByteArray()
                                from PySide6.QtCore import QBuffer, QIODevice

                                qbuf = QBuffer(ba)
                                qbuf.open(QIODevice.OpenModeFlag.WriteOnly)
                                res.save(qbuf, "PNG")
                                qbuf.close()
                                media[fname] = base64.b64encode(bytes(ba)).decode("ascii")
                            if im_fmt.width() <= 0:
                                w_px = res.width()
                                h_px = res.height()
                        runs.append(
                            {
                                "text": "",
                                "image_name": fname,
                                "image_width_px": max(1, w_px),
                                "image_height_px": max(1, h_px),
                                "comment_ids": _ids(cf.property(COMMENT_IDS)),
                            }
                        )
                    elif txt and txt != "\ufffc":
                        va = cf.verticalAlignment()
                        rev = str(cf.property(0x100000 + 2) or "")
                        color = cf.foreground().color().name() if cf.foreground().style() != Qt.BrushStyle.NoBrush else ""
                        hl = ""
                        r_shd = ""
                        if cf.background().style() != Qt.BrushStyle.NoBrush:
                            bg_hex = cf.background().color().name().lower()
                            if bg_hex not in ("#ffffff", "#000000"):
                                if bg_hex in HIGHLIGHT_HEX_TO_NAME:
                                    hl = HIGHLIGHT_HEX_TO_NAME[bg_hex]
                                else:
                                    r_shd = bg_hex
                        ls_twips = 0
                        if cf.fontLetterSpacingType() == QFont.SpacingType.AbsoluteSpacing and abs(float(cf.fontLetterSpacing())) > 0.05:
                            ls_twips = int(round(float(cf.fontLetterSpacing()) * 20.0))
                        dbl_strike = bool(cf.property(0x100000 + 9))
                        u_style = str(cf.property(0x100000 + 13) or "").strip().lower()
                        u_color = str(cf.property(0x100000 + 92) or "").strip()
                        is_ul = bool(cf.fontUnderline()) or bool(u_style and u_style != "none") or bool(u_color)
                        if not u_style and is_ul:
                            qt_us = cf.underlineStyle()
                            if qt_us == QTextCharFormat.UnderlineStyle.WaveUnderline:
                                u_style = "wave"
                            elif qt_us == QTextCharFormat.UnderlineStyle.DotLine:
                                u_style = "dotted"
                            elif qt_us == QTextCharFormat.UnderlineStyle.DashUnderline:
                                u_style = "dashed"
                            else:
                                u_style = "single"
                        strike = bool(cf.fontStrikeOut()) and not dbl_strike
                        if rev and color == REVISION_COLORS.get(rev):
                            # The editor shows the change with this look; it is not in the text
                            color, own_ul, own_strike = json.loads(str(cf.property(REVISION_LOOK) or '["", false, false]'))
                            if rev in ("ins", "moveTo") and not own_ul and u_style == "single" and not u_color:
                                is_ul, u_style = False, ""
                            if rev in ("del", "moveFrom"):
                                strike = own_strike
                        runs.append(
                            {
                                "text": txt,
                                "bold": cf.fontWeight() >= QFont.Weight.Bold,
                                "italic": bool(cf.fontItalic()),
                                "underline": is_ul,
                                "underline_style": u_style,
                                "underline_color": u_color,
                                "strike": strike,
                                "double_strike": dbl_strike,
                                "superscript": va == QTextCharFormat.VerticalAlignment.AlignSuperScript,
                                "subscript": va == QTextCharFormat.VerticalAlignment.AlignSubScript,
                                "all_caps": cf.fontCapitalization() == QFont.Capitalization.AllUppercase,
                                "small_caps": cf.fontCapitalization() == QFont.Capitalization.SmallCaps,
                                "char_spacing_twips": ls_twips,
                                "font_family": (cf.fontFamilies()[0] if cf.fontFamilies() else cf.font().family()) or "Calibri",
                                "font_size_pt": float(cf.fontPointSize() or 11.0),
                                "color": color,
                                "highlight": hl,
                                "shading": r_shd,
                                "revision": rev,
                                "hyperlink": str(cf.anchorHref() or "") if cf.isAnchor() else "",
                                "hyperlink_tooltip": str(cf.property(0x100000 + 26) or cf.toolTip() or "").strip() if cf.isAnchor() else "",
                                "ref_target": str(cf.property(0x100000 + 23) or "").strip(),
                                "hidden": bool(cf.property(0x100000 + 31)),
                                "lang": str(cf.property(0x100000 + 32) or "").strip(),
                                "shadow": bool(cf.property(0x100000 + 35)),
                                "outline": bool(cf.property(0x100000 + 36)),
                                "position_half_pt": int(cf.property(0x100000 + 37) or 0),
                                "scale_pct": int(cf.property(0x100000 + 40) or 0),
                                "emboss": bool(cf.property(0x100000 + 41)),
                                "imprint": bool(cf.property(0x100000 + 42)),
                                "kern_half_pt": max(0, int(cf.property(0x100000 + 45) or 0)),
                                "emphasis_mark": str(cf.property(0x100000 + 55) or "").strip(),
                                "char_border_color": str(cf.property(0x100000 + 56) or "").strip(),
                                "char_border_style": str(cf.property(0x100000 + 57) or "").strip(),
                                "char_border_sz": max(0, int(cf.property(0x100000 + 58) or 0)),
                                "rtl": bool(cf.property(0x100000 + 59)),
                                "pageref_target": str(cf.property(0x100000 + 60) or "").strip(),
                                "doc_field": str(cf.property(0x100000 + 66) or "").strip().upper(),
                                "fit_text_twips": max(0, int(cf.property(0x100000 + 77) or 0)),
                                "web_hidden": bool(cf.property(0x100000 + 78)),
                                "no_proof": bool(cf.property(0x100000 + 81)),
                                "east_asian_combine_brackets": str(cf.property(0x100000 + 82) or "").strip(),
                                "spec_vanish": bool(cf.property(0x100000 + 93)),
                                "text_anim_effect": str(cf.property(0x100000 + 94) or "").strip(),
                                "ligatures": str(cf.property(0x100000 + 96) or "").strip(),
                                "num_form": str(cf.property(0x100000 + 97) or "").strip(),
                                "num_spacing": str(cf.property(0x100000 + 98) or "").strip(),
                                "stylistic_set": max(0, min(20, int(cf.property(0x100000 + 99) or 0))),
                                "glow_color": str(cf.property(0x100000 + 108) or "").strip(),
                                "glow_radius_pt": float(cf.property(0x100000 + 109) or 0.0),
                                "text_outline_color": str(cf.property(0x100000 + 110) or "").strip(),
                                "text_outline_pt": float(cf.property(0x100000 + 111) or 0.0),
                                "text_shadow_w14": bool(cf.property(0x100000 + 112)),
                                "font_cs": str(cf.property(0x100000 + 113) or "").strip(),
                                "bold_cs": bool(cf.property(0x100000 + 114)),
                                "italic_cs": bool(cf.property(0x100000 + 115)),
                                "reflection": bool(cf.property(0x100000 + 122)),
                                "reflection_blur_pt": float(cf.property(0x100000 + 123) or 0.0),
                                "reflection_distance_pt": float(cf.property(0x100000 + 124) or 0.0),
                                "reflection_alpha_pct": max(0, min(100, int(cf.property(0x100000 + 125) or 0))),
                                "text_fill_gradient_start": str(cf.property(0x100000 + 126) or "").strip(),
                                "text_fill_gradient_end": str(cf.property(0x100000 + 127) or "").strip(),
                                "text_fill_gradient_angle_deg": float(cf.property(0x100000 + 128) or 0.0),
                                "contextual_alternates": bool(cf.property(0x100000 + 129)),
                                "east_asian_vert": bool(cf.property(0x100000 + 130)),
                                "east_asian_combine": bool(cf.property(0x100000 + 131)),
                                "char_style_id": str(cf.property(0x100000 + 132) or "").strip(),
                                "ruby_text": str(cf.property(0x100000 + 133) or "").strip(),
                                "ruby_align": str(cf.property(0x100000 + 134) or "").strip(),
                                "ruby_hps": max(0, int(cf.property(0x100000 + 135) or 0)),
                                "revision_author": str(cf.property(0x100000 + 141) or "").strip(),
                                "revision_date": str(cf.property(0x100000 + 142) or "").strip(),
                                "index_entry_xe": str(cf.property(0x100000 + 143) or "").strip(),
                                "symbol_font": str(cf.property(0x100000 + 150) or "").strip(),
                                "symbol_char": str(cf.property(0x100000 + 151) or "").strip().upper(),
                                "move_group_name": str(cf.property(0x100000 + 152) or "").strip(),
                                "ptab_alignment": str(cf.property(0x100000 + 153) or "").strip(),
                                "ptab_relative_to": str(cf.property(0x100000 + 154) or "").strip(),
                                "ptab_leader": str(cf.property(0x100000 + 155) or "").strip(),
                                "no_break_hyphen": bool(cf.property(0x100000 + 156)),
                                "form_field_type": str(cf.property(0x100000 + 157) or "").strip(),
                                "form_field_name": str(cf.property(0x100000 + 158) or "").strip(),
                                "form_field_default": str(cf.property(0x100000 + 159) or ""),
                                "form_field_checked": bool(cf.property(0x100000 + 160)),
                                "form_field_options": (
                                    json.loads(str(cf.property(0x100000 + 161)))
                                    if cf.property(0x100000 + 161)
                                    else []
                                ),
                                "break_type": str(cf.property(0x100000 + 162) or "").strip(),
                                "soft_hyphen": bool(cf.property(0x100000 + 163)),
                                "rpr_change_author": str(cf.property(0x100000 + 164) or "").strip(),
                                "rpr_change_date": str(cf.property(0x100000 + 165) or "").strip(),
                                "comment_ids": _ids(cf.property(COMMENT_IDS)),
                            }
                        )
                        for kind, key in ((FOOTNOTE_REF, "footnote_ref"), (ENDNOTE_REF, "endnote_ref")):
                            marker = note_marker(kind, int(cf.property(kind) or 0))
                            if cf.property(kind) and marker in txt:
                                # Text typed next to a marker has the same format
                                own = runs.pop()
                                before, _, after = txt.partition(marker)
                                parts = [{**own, "text": before}, {**own, "text": "", key: int(cf.property(kind))}]
                                runs += [p for p in (*parts, {**own, "text": after}) if p["text"] or p.get(key)]
                        if runs[-1]["symbol_char"]:
                            runs[-1]["text"] = ""
                        elif runs[-1]["ptab_alignment"] and runs[-1]["text"] == "\t":
                            runs[-1]["text"] = ""
                        elif runs[-1]["no_break_hyphen"] and runs[-1]["text"] == "\u2011":
                            runs[-1]["text"] = ""
                        elif runs[-1]["form_field_type"] == "checkbox" and runs[-1]["text"] in ("☑", "☐"):
                            runs[-1]["text"] = ""
                        elif runs[-1]["break_type"] and runs[-1]["text"] == "\u200B":
                            runs[-1]["text"] = ""
                        elif runs[-1]["soft_hyphen"] and runs[-1]["text"] == "\u00AD":
                            runs[-1]["text"] = ""
                fit += 1

            if not runs:
                cf = blk.charFormat()
                family = (cf.fontFamilies() or ["Calibri"])[0]
                runs.append({"text": "", "font_family": family, "font_size_pt": float(cf.fontPointSize() or 11.0)})

            indent_twips = max(0, int(bf.indent())) * 720
            exact_indent = int(bf.property(INDENT_TWIPS) or 0)
            if exact_indent and max(1, round(exact_indent / 720.0)) == int(bf.indent()):
                indent_twips = exact_indent
            right_indent_twips = int(round(max(0.0, float(bf.rightMargin())) * 20.0))
            raw_ti = float(bf.textIndent())
            hanging_twips = int(bf.property(0x100000 + 6) or 0)
            if hanging_twips <= 0 and raw_ti < -0.5:
                hanging_twips = int(round(abs(raw_ti) * 20.0))
            first_line_twips = 0 if hanging_twips > 0 else int(round(max(0.0, raw_ti) * 20.0))
            if hanging_twips > 0 and indent_twips < hanging_twips:
                indent_twips = hanging_twips
            line_spacing_exact_twips = max(0, int(bf.property(0x100000 + 30) or 0))
            line_spacing_at_least_twips = max(0, int(bf.property(0x100000 + 33) or 0))
            equation_omml = str(bf.property(0x100000 + 34) or "").strip()
            outline_level = max(0, min(9, int(bf.property(0x100000 + 38) or 0)))
            rtl_dir = bool(bf.property(0x100000 + 43)) or bf.layoutDirection() == Qt.LayoutDirection.RightToLeft
            if equation_omml:
                runs = []
            line_spacing_pct = (
                0
                if (line_spacing_exact_twips > 0 or line_spacing_at_least_twips > 0)
                else (
                    int(round(float(bf.lineHeight())))
                    if int(bf.lineHeightType()) == 1 and float(bf.lineHeight()) > 0.0
                    else 0
                )
            )
            space_before_twips = int(round(max(0.0, float(bf.topMargin())) * 20.0))
            space_after_twips = int(round(max(0.0, float(bf.bottomMargin())) * 20.0))
            p_shading = ""
            if bf.background().style() != Qt.BrushStyle.NoBrush:
                sh_hex = bf.background().color().name().lower()
                if sh_hex not in ("#ffffff", "#000000"):
                    p_shading = sh_hex
            p_border = str(bf.property(0x100000 + 3) or "").strip()
            p_border_style = str(bf.property(0x100000 + 27) or "").strip()
            p_bookmark = str(bf.property(0x100000 + 4) or "").strip()
            keep_with_next = bool(bf.property(0x100000 + 5))
            keep_lines_together = bool(bf.property(0x100000 + 7))
            border_bottom_only = bool(bf.property(0x100000 + 8))
            right_tab_pos_twips = int(bf.property(0x100000 + 10) or 0)
            right_tab_leader = str(bf.property(0x100000 + 11) or "").strip()
            raw_tab_stops = bf.property(0x100000 + 95)
            tab_stops: list[dict[str, Any]] = []
            if isinstance(raw_tab_stops, str) and raw_tab_stops.strip():
                try:
                    parsed_ts = json.loads(raw_tab_stops)
                    if isinstance(parsed_ts, list):
                        for entry in parsed_ts:
                            if isinstance(entry, dict) and int(entry.get("pos_twips") or 0) > 0:
                                tab_stops.append(
                                    {
                                        "pos_twips": int(entry.get("pos_twips") or 0),
                                        "align": str(entry.get("align") or "left").strip(),
                                        "leader": str(entry.get("leader") or "").strip(),
                                    }
                                )
                except Exception:
                    tab_stops = []
            elif isinstance(raw_tab_stops, list):
                for entry in raw_tab_stops:
                    if isinstance(entry, dict) and int(entry.get("pos_twips") or 0) > 0:
                        tab_stops.append(
                            {
                                "pos_twips": int(entry.get("pos_twips") or 0),
                                "align": str(entry.get("align") or "left").strip(),
                                "leader": str(entry.get("leader") or "").strip(),
                            }
                        )
            drop_cap_lines = max(0, min(6, int(bf.property(0x100000 + 16) or 0)))
            widow_control = bool(bf.property(0x100000 + 17))
            is_toc = bool(bf.property(0x100000 + 18))
            caption_kind = str(bf.property(0x100000 + 22) or "").strip()
            suppress_line_numbers = bool(bf.property(0x100000 + 46))
            suppress_auto_hyphens = bool(bf.property(0x100000 + 47))
            mirror_indents = bool(bf.property(0x100000 + 48))
            contextual_spacing = bool(bf.property(0x100000 + 69))
            _raw_sdt_k = str(bf.property(0x100000 + 49) or "").strip()
            sdt_kind = (
                _raw_sdt_k
                if (
                    blk.text().strip()
                    or _raw_sdt_k in ("checkbox", "picture", "repeating_section")
                    or bool(runs)
                )
                else ""
            )
            sdt_checked = bool(bf.property(0x100000 + 70)) if sdt_kind == "checkbox" else False
            sdt_alias = str(bf.property(0x100000 + 50) or "").strip() if sdt_kind else ""
            sdt_tag = str(bf.property(0x100000 + 51) or "").strip() if sdt_kind else ""
            raw_sdt_items = bf.property(0x100000 + 52) if sdt_kind else None
            sdt_items: list[str] = []
            if isinstance(raw_sdt_items, str) and raw_sdt_items.strip():
                try:
                    parsed_items = json.loads(raw_sdt_items)
                    if isinstance(parsed_items, list):
                        sdt_items = [str(v) for v in parsed_items if str(v).strip()]
                except Exception:
                    sdt_items = [s.strip() for s in raw_sdt_items.split("|") if s.strip()]
            elif isinstance(raw_sdt_items, list):
                sdt_items = [str(v) for v in raw_sdt_items if str(v).strip()]
            sdt_date_format = str(bf.property(0x100000 + 53) or "").strip()
            sdt_binding_xpath = str(bf.property(0x100000 + 166) or "").strip() if sdt_kind else ""
            sdt_binding_prefix = str(bf.property(0x100000 + 167) or "").strip() if sdt_kind else ""
            sdt_binding_store_id = str(bf.property(0x100000 + 168) or "").strip() if sdt_kind else ""
            sdt_lock = str(bf.property(0x100000 + 175) or "").strip() if sdt_kind else ""
            sdt_placeholder_doc_part = str(bf.property(0x100000 + 176) or "").strip() if sdt_kind else ""
            sdt_showing_placeholder = bool(bf.property(0x100000 + 177)) if sdt_kind else False
            sdt_color = str(bf.property(0x100000 + 178) or "").strip() if sdt_kind else ""
            sdt_appearance = str(bf.property(0x100000 + 179) or "").strip() if sdt_kind else ""
            collapsed = bool(bf.property(0x100000 + 182))
            sdt_repeating_section_title = str(bf.property(0x100000 + 183) or "").strip() if sdt_kind else ""
            sdt_repeating_disallow_insert_delete = bool(bf.property(0x100000 + 184)) if sdt_kind else False
            raw_rep_items = bf.property(0x100000 + 185) if sdt_kind else None
            sdt_repeating_items: list[str] = []
            if isinstance(raw_rep_items, str) and raw_rep_items.strip():
                try:
                    parsed_rep = json.loads(raw_rep_items)
                    if isinstance(parsed_rep, list):
                        sdt_repeating_items = [str(v) for v in parsed_rep if str(v).strip()]
                except Exception:
                    sdt_repeating_items = [s.strip() for s in raw_rep_items.split("|") if s.strip()]
            elif isinstance(raw_rep_items, list):
                sdt_repeating_items = [str(v) for v in raw_rep_items if str(v).strip()]
            numbering_change_author = str(bf.property(0x100000 + 186) or "").strip()
            numbering_change_date = str(bf.property(0x100000 + 187) or "").strip()
            numbering_change_original = str(bf.property(0x100000 + 188) or "").strip()
            ppr_change_author = str(bf.property(0x100000 + 169) or "").strip()
            ppr_change_date = str(bf.property(0x100000 + 170) or "").strip()
            disable_grid_snap = bool(bf.property(0x100000 + 68))
            text_alignment = str(bf.property(0x100000 + 74) or "").strip()
            disable_kinsoku = bool(bf.property(0x100000 + 75))
            disable_overflow_punct = bool(bf.property(0x100000 + 76))
            disable_word_wrap = bool(bf.property(0x100000 + 83))
            disable_auto_space_de = bool(bf.property(0x100000 + 84))
            disable_auto_space_dn = bool(bf.property(0x100000 + 85))
            disable_adjust_right_ind = bool(bf.property(0x100000 + 88))
            top_line_punct = bool(bf.property(0x100000 + 89))
            space_before_auto = bool(bf.property(0x100000 + 90))
            space_after_auto = bool(bf.property(0x100000 + 91))
            border_between = bool(bf.property(0x100000 + 104))
            border_bar = bool(bf.property(0x100000 + 105))
            shading_pattern = str(bf.property(0x100000 + 106) or "").strip()
            shading_pattern_color = str(bf.property(0x100000 + 107) or "").strip()
            editable_region_group = str(bf.property(0x100000 + 136) or "").strip()
            is_index = bool(bf.property(0x100000 + 144))
            section_break = str(bf.property(0x100000 + 145) or "").strip()
            section_landscape = bool(bf.property(0x100000 + 146))
            section_columns = max(0, int(bf.property(0x100000 + 147) or 0))
            section_width_twips = max(0, int(bf.property(0x100000 + 148) or 0))
            section_margins = str(bf.property(SECTION_MARGINS) or "")
            section_height_twips = max(0, int(bf.property(0x100000 + 149) or 0))
            blocks.append(
                {
                    "kind": "paragraph",
                    "style_id": style_id,
                    "align": qt_align_to_str(bf.alignment()),
                    "src": int(bf.property(SRC) or 0),
                    "comment_ids": _ids(bf.property(COMMENT_IDS)) if not blk.text() else [],
                    "list_kind": list_kind,
                    "list_level": list_level,
                    **numbers,
                    "caption_kind": caption_kind,
                    "page_break_before": page_break,
                    "keep_with_next": keep_with_next,
                    "keep_lines_together": keep_lines_together,
                    "widow_control": widow_control,
                    "drop_cap_lines": drop_cap_lines,
                    "is_toc": is_toc,
                    "is_index": is_index,
                    "section_break": section_break,
                    "section_landscape": section_landscape,
                    "section_columns": section_columns,
                    "section_width_twips": section_width_twips,
                    "section_height_twips": section_height_twips,
                    "section_margins_twips": [int(v) for v in section_margins.split(",") if v],
                    "indent_twips": indent_twips,
                    "right_indent_twips": right_indent_twips,
                    "first_line_twips": first_line_twips,
                    "hanging_twips": hanging_twips,
                    "line_spacing_pct": line_spacing_pct,
                    "line_spacing_exact_twips": line_spacing_exact_twips,
                    "line_spacing_at_least_twips": line_spacing_at_least_twips,
                    "equation_omml": equation_omml,
                    "outline_level": outline_level,
                    "rtl": rtl_dir,
                    "suppress_line_numbers": suppress_line_numbers,
                    "suppress_auto_hyphens": suppress_auto_hyphens,
                    "mirror_indents": mirror_indents,
                    "contextual_spacing": contextual_spacing,
                    "disable_grid_snap": disable_grid_snap,
                    "text_alignment": text_alignment,
                    "disable_kinsoku": disable_kinsoku,
                    "disable_word_wrap": disable_word_wrap,
                    "disable_overflow_punct": disable_overflow_punct,
                    "disable_auto_space_de": disable_auto_space_de,
                    "disable_auto_space_dn": disable_auto_space_dn,
                    "disable_adjust_right_ind": disable_adjust_right_ind,
                    "top_line_punct": top_line_punct,
                    "sdt_kind": sdt_kind,
                    "sdt_checked": sdt_checked,
                    "sdt_alias": sdt_alias,
                    "sdt_tag": sdt_tag,
                    "sdt_items": sdt_items,
                    "sdt_date_format": sdt_date_format,
                    "sdt_binding_xpath": sdt_binding_xpath,
                    "sdt_binding_prefix": sdt_binding_prefix,
                    "sdt_binding_store_id": sdt_binding_store_id,
                    "sdt_lock": sdt_lock,
                    "sdt_placeholder_doc_part": sdt_placeholder_doc_part,
                    "sdt_showing_placeholder": sdt_showing_placeholder,
                    "sdt_color": sdt_color,
                    "sdt_appearance": sdt_appearance,
                    "collapsed": collapsed,
                    "sdt_repeating_section_title": sdt_repeating_section_title,
                    "sdt_repeating_disallow_insert_delete": sdt_repeating_disallow_insert_delete,
                    "sdt_repeating_items": sdt_repeating_items,
                    "numbering_change_author": numbering_change_author,
                    "numbering_change_date": numbering_change_date,
                    "numbering_change_original": numbering_change_original,
                    "ppr_change_author": ppr_change_author,
                    "ppr_change_date": ppr_change_date,
                    "space_before_twips": space_before_twips,
                    "space_after_twips": space_after_twips,
                    "space_before_auto": space_before_auto,
                    "space_after_auto": space_after_auto,
                    "shading": p_shading,
                    "shading_pattern": shading_pattern,
                    "shading_pattern_color": shading_pattern_color,
                    "border_color": p_border,
                    "border_style": p_border_style,
                    "border_bottom_only": border_bottom_only,
                    "border_between": border_between,
                    "border_bar": border_bar,
                    "bookmark": p_bookmark,
                    "right_tab_pos_twips": right_tab_pos_twips,
                    "right_tab_leader": right_tab_leader,
                    "tab_stops": tab_stops,
                    "editable_region_group": editable_region_group,
                    "runs": runs,
                }
            )
        it += 1
    return blocks


def qtextdocument_to_model(
    qdoc: QTextDocument,
    *,
    header_text: str = "",
    footer_text: str = "",
    different_first_page: bool = False,
    first_header_text: str = "",
    first_footer_text: str = "",
    different_odd_even: bool = False,
    even_header_text: str = "",
    even_footer_text: str = "",
    comments: list[dict[str, Any]] | None = None,
    footnotes: list[dict[str, Any]] | None = None,
    endnotes: list[dict[str, Any]] | None = None,
    footnote_num_fmt: str = "",
    page_setup: dict[str, Any] | None = None,
    track_changes: bool = False,
    read_only_protection: bool = False,
    mirror_margins: bool = False,
    auto_hyphenation: bool = False,
    hyphenation_zone_twips: int = 0,
    default_tab_stop_twips: int = 0,
    page_color: str = "",
    watermark: str = "",
    doc_title: str = "",
    doc_author: str = "",
    doc_subject: str = "",
    doc_keywords: str = "",
    doc_category: str = "",
    doc_description: str = "",
    doc_status: str = "",
    custom_props: dict[str, str] | None = None,
    text_boxes: list[dict[str, Any]] | None = None,
    read_only_recommended: bool = False,
    book_fold_printing: bool = False,
    book_fold_sheets: int = 0,
    gutter_at_top: bool = False,
    consecutive_hyphen_limit: int = 0,
    do_not_hyphenate_caps: bool = False,
    update_fields_on_open: bool = False,
    hide_spelling_errors: bool = False,
    hide_grammar_errors: bool = False,
    custom_xml_parts: list[dict[str, Any]] | None = None,
    glossary_entries: list[dict[str, Any]] | None = None,
    view_mode: str = "",
    zoom_percent: int = 0,
    zoom_fit: str = "",
    do_not_track_moves: bool = False,
    do_not_track_formatting: bool = False,
    no_punctuation_kerning: bool = False,
    char_spacing_control: str = "",
    do_not_display_page_boundaries: bool = False,
    embed_truetype_fonts: bool = False,
    save_subset_fonts: bool = False,
    borders_do_not_surround_header: bool = False,
    borders_do_not_surround_footer: bool = False,
    rev_view_hide_ins_del: bool = False,
    rev_view_hide_formatting: bool = False,
    rev_view_hide_comments: bool = False,
    decimal_symbol: str = "",
    list_separator: str = "",
    remove_personal_information: bool = False,
    remove_date_and_time: bool = False,
    print_postscript_over_text: bool = False,
    print_forms_data: bool = False,
    do_not_auto_compress_pictures: bool = False,
    link_styles: bool = False,
    print_two_on_one: bool = False,
    proof_spelling_clean: bool = False,
    proof_grammar_clean: bool = False,
    drawing_grid_h_twips: int = 0,
    drawing_grid_v_twips: int = 0,
    display_grid_h_every: int = 0,
    display_grid_v_every: int = 0,
    grid_origin_not_margin: bool = False,
    embed_system_fonts: bool = False,
    book_fold_rev_printing: bool = False,
    drawing_grid_h_origin_twips: int = 0,
    drawing_grid_v_origin_twips: int = 0,
    no_line_breaks_before: str = "",
    no_line_breaks_after: str = "",
    strict_first_and_last_chars: bool = False,
    do_not_shade_form_data: bool = False,
    save_forms_data: bool = False,
    footnote_pos: str = "",
    footnote_num_start: int = 0,
    footnote_num_restart: str = "",
    endnote_pos: str = "",
    endnote_num_fmt: str = "",
    endnote_num_start: int = 0,
    endnote_num_restart: str = "",
    theme_font_lang_latin: str = "",
    theme_font_lang_ea: str = "",
    theme_font_lang_bidi: str = "",
    style_lock_theme: bool = False,
    style_lock_qf_set: bool = False,
    do_not_include_subdocs_in_stats: bool = False,
    doc_company: str = "",
    doc_manager: str = "",
    doc_hyperlink_base: str = "",
    compat_mode: int = 0,
    forms_design: bool = False,
    align_borders_and_edges: bool = False,
    always_show_placeholder_text: bool = False,
    click_and_type_style: str = "",
    default_table_style: str = "",
    document_protection_edit: str = "",
    doc_last_modified_by: str = "",
    doc_revision: str = "",
    doc_created_utc: str = "",
    doc_modified_utc: str = "",
    doc_language: str = "",
    doc_vars: list[tuple[str, str]] | list[list[str]] | dict[str, str] | None = None,
    document_type: str = "",
    save_preview_picture: bool = False,
    auto_format_override: bool = False,
    summary_length: int = 0,
    do_not_validate_against_schema: bool = False,
    save_xml_data_only: bool = False,
    attached_template: str = "",
    rsid_root: str = "",
    rsids: list[str] | None = None,
    active_writing_style_lang: str = "",
    mail_merge_doc_type: str = "",
    mail_merge_data_type: str = "",
    mail_merge_query: str = "",
    mail_merge_data_source: str = "",
) -> dict[str, Any]:
    """Serialize a ``QTextDocument`` into the Rust ``WordDocumentModel`` dictionary."""
    media: dict[str, str] = {}
    blocks = _blocks_to_model(qdoc, qdoc.rootFrame().begin(), media)
    comment_at: dict[int, int] = {}
    footnote_at: dict[int, int] = {}
    endnote_at: dict[int, int] = {}
    for i, blk in enumerate(blocks):
        for para in all_paragraphs([blk]):
            for cid in para.pop("comment_ids", []):
                comment_at.setdefault(cid, i)
            for run in para["runs"]:
                for cid in run.get("comment_ids") or []:
                    comment_at.setdefault(cid, i)
                if run.get("footnote_ref"):
                    footnote_at.setdefault(run["footnote_ref"], i)
                if run.get("endnote_ref"):
                    endnote_at.setdefault(run["endnote_ref"], i)

    ps = page_setup or {
        "width_twips": 11906,
        "height_twips": 16838,
        "margin_top_twips": 1440,
        "margin_bottom_twips": 1440,
        "margin_left_twips": 1440,
        "margin_right_twips": 1440,
        "landscape": False,
        "columns": 1,
        "column_line_between": False,
        "page_border_color": "",
        "page_border_sz": 12,
        "page_number_start": 0,
        "gutter_twips": 0,
        "header_dist_twips": 720,
        "footer_dist_twips": 720,
        "line_numbering": False,
        "line_num_count_by": 1,
        "line_num_restart": "newPage",
        "line_num_start": 0,
        "line_num_distance_twips": 0,
        "page_border_offset_from": "",
        "page_border_z_order": "",
        "page_border_display": "",
        "page_border_style": "",
        "page_border_space_top": 0,
        "page_border_space_bottom": 0,
        "page_border_space_left": 0,
        "page_border_space_right": 0,
        "page_border_shadow": False,
        "page_border_frame": False,
        "page_number_chap_style": 0,
        "page_number_chap_sep": "",
    }
    return {
        "blocks": blocks,
        "header_text": header_text,
        "footer_text": footer_text,
        "different_first_page": different_first_page,
        "first_header_text": first_header_text,
        "first_footer_text": first_footer_text,
        "different_odd_even": different_odd_even,
        "even_header_text": even_header_text,
        "even_footer_text": even_footer_text,
        "comments": _notes_at(comments, comment_at),
        "footnotes": _notes_at(footnotes, footnote_at),
        "endnotes": _notes_at(endnotes, endnote_at),
        "footnote_num_fmt": str(footnote_num_fmt or "").strip(),
        "page_setup": ps,
        "track_changes": track_changes,
        "read_only_protection": bool(read_only_protection),
        "mirror_margins": bool(mirror_margins),
        "auto_hyphenation": bool(auto_hyphenation),
        "hyphenation_zone_twips": max(0, int(hyphenation_zone_twips or 0)),
        "default_tab_stop_twips": max(0, int(default_tab_stop_twips or 0)),
        "page_color": page_color,
        "watermark": watermark,
        "doc_title": doc_title,
        "doc_author": doc_author,
        "doc_subject": doc_subject,
        "doc_keywords": doc_keywords,
        "doc_category": doc_category,
        "doc_description": doc_description,
        "doc_status": doc_status,
        "custom_props": {str(k): str(v) for k, v in (custom_props or {}).items() if str(k).strip()},
        "text_boxes": list(text_boxes or []),
        "read_only_recommended": bool(read_only_recommended),
        "book_fold_printing": bool(book_fold_printing),
        "book_fold_sheets": max(0, int(book_fold_sheets or 0)),
        "gutter_at_top": bool(gutter_at_top),
        "consecutive_hyphen_limit": max(0, int(consecutive_hyphen_limit or 0)),
        "do_not_hyphenate_caps": bool(do_not_hyphenate_caps),
        "update_fields_on_open": bool(update_fields_on_open),
        "hide_spelling_errors": bool(hide_spelling_errors),
        "hide_grammar_errors": bool(hide_grammar_errors),
        "custom_xml_parts": list(custom_xml_parts or []),
        "glossary_entries": list(glossary_entries or []),
        "view_mode": str(view_mode or "").strip(),
        "zoom_percent": max(0, int(zoom_percent or 0)),
        "zoom_fit": str(zoom_fit or "").strip(),
        "do_not_track_moves": bool(do_not_track_moves),
        "do_not_track_formatting": bool(do_not_track_formatting),
        "no_punctuation_kerning": bool(no_punctuation_kerning),
        "char_spacing_control": str(char_spacing_control or "").strip(),
        "do_not_display_page_boundaries": bool(do_not_display_page_boundaries),
        "embed_truetype_fonts": bool(embed_truetype_fonts),
        "save_subset_fonts": bool(save_subset_fonts),
        "borders_do_not_surround_header": bool(borders_do_not_surround_header),
        "borders_do_not_surround_footer": bool(borders_do_not_surround_footer),
        "rev_view_hide_ins_del": bool(rev_view_hide_ins_del),
        "rev_view_hide_formatting": bool(rev_view_hide_formatting),
        "rev_view_hide_comments": bool(rev_view_hide_comments),
        "decimal_symbol": str(decimal_symbol or ""),
        "list_separator": str(list_separator or ""),
        "remove_personal_information": bool(remove_personal_information),
        "remove_date_and_time": bool(remove_date_and_time),
        "print_postscript_over_text": bool(print_postscript_over_text),
        "print_forms_data": bool(print_forms_data),
        "do_not_auto_compress_pictures": bool(do_not_auto_compress_pictures),
        "link_styles": bool(link_styles),
        "print_two_on_one": bool(print_two_on_one),
        "proof_spelling_clean": bool(proof_spelling_clean),
        "proof_grammar_clean": bool(proof_grammar_clean),
        "drawing_grid_h_twips": max(0, int(drawing_grid_h_twips or 0)),
        "drawing_grid_v_twips": max(0, int(drawing_grid_v_twips or 0)),
        "display_grid_h_every": max(0, int(display_grid_h_every or 0)),
        "display_grid_v_every": max(0, int(display_grid_v_every or 0)),
        "grid_origin_not_margin": bool(grid_origin_not_margin),
        "embed_system_fonts": bool(embed_system_fonts),
        "book_fold_rev_printing": bool(book_fold_rev_printing),
        "drawing_grid_h_origin_twips": max(0, int(drawing_grid_h_origin_twips or 0)),
        "drawing_grid_v_origin_twips": max(0, int(drawing_grid_v_origin_twips or 0)),
        "no_line_breaks_before": str(no_line_breaks_before or ""),
        "no_line_breaks_after": str(no_line_breaks_after or ""),
        "strict_first_and_last_chars": bool(strict_first_and_last_chars),
        "do_not_shade_form_data": bool(do_not_shade_form_data),
        "save_forms_data": bool(save_forms_data),
        "footnote_pos": str(footnote_pos or "").strip(),
        "footnote_num_start": max(0, int(footnote_num_start or 0)),
        "footnote_num_restart": str(footnote_num_restart or "").strip(),
        "endnote_pos": str(endnote_pos or "").strip(),
        "endnote_num_fmt": str(endnote_num_fmt or "").strip(),
        "endnote_num_start": max(0, int(endnote_num_start or 0)),
        "endnote_num_restart": str(endnote_num_restart or "").strip(),
        "theme_font_lang_latin": str(theme_font_lang_latin or "").strip(),
        "theme_font_lang_ea": str(theme_font_lang_ea or "").strip(),
        "theme_font_lang_bidi": str(theme_font_lang_bidi or "").strip(),
        "style_lock_theme": bool(style_lock_theme),
        "style_lock_qf_set": bool(style_lock_qf_set),
        "do_not_include_subdocs_in_stats": bool(do_not_include_subdocs_in_stats),
        "doc_company": str(doc_company or "").strip(),
        "doc_manager": str(doc_manager or "").strip(),
        "doc_hyperlink_base": str(doc_hyperlink_base or "").strip(),
        "compat_mode": max(0, int(compat_mode or 0)),
        "forms_design": bool(forms_design),
        "align_borders_and_edges": bool(align_borders_and_edges),
        "always_show_placeholder_text": bool(always_show_placeholder_text),
        "click_and_type_style": str(click_and_type_style or "").strip(),
        "default_table_style": str(default_table_style or "").strip(),
        "document_protection_edit": str(document_protection_edit or "").strip(),
        "doc_last_modified_by": str(doc_last_modified_by or "").strip(),
        "doc_revision": str(doc_revision or "").strip(),
        "doc_created_utc": str(doc_created_utc or "").strip(),
        "doc_modified_utc": str(doc_modified_utc or "").strip(),
        "doc_language": str(doc_language or "").strip(),
        "doc_vars": (
            [[str(k).strip(), str(v)] for k, v in doc_vars.items() if str(k).strip()]
            if isinstance(doc_vars, dict)
            else [[str(item[0]).strip(), str(item[1])] for item in (doc_vars or []) if len(item) >= 2 and str(item[0]).strip()]
        ),
        "document_type": str(document_type or "").strip(),
        "save_preview_picture": bool(save_preview_picture),
        "auto_format_override": bool(auto_format_override),
        "summary_length": max(0, min(100, int(summary_length or 0))),
        "do_not_validate_against_schema": bool(do_not_validate_against_schema),
        "save_xml_data_only": bool(save_xml_data_only),
        "attached_template": str(attached_template or "").strip(),
        "rsid_root": str(rsid_root or "").strip(),
        "rsids": [str(r).strip().upper() for r in (rsids or []) if str(r).strip()],
        "active_writing_style_lang": str(active_writing_style_lang or "").strip(),
        "mail_merge_doc_type": str(mail_merge_doc_type or "").strip(),
        "mail_merge_data_type": str(mail_merge_data_type or "").strip(),
        "mail_merge_query": str(mail_merge_query or "").strip(),
        "mail_merge_data_source": str(mail_merge_data_source or "").strip(),
        "media": media,
    }


def model_to_qtextdocument(model: dict[str, Any], qdoc: QTextDocument) -> None:
    """Populate ``qdoc`` from a ``WordDocumentModel`` dictionary."""
    qdoc.clear()
    media = model.get("media") or {}
    originals: dict[str, list[str]] = {}
    for fname, b64 in media.items():
        try:
            img = QImage.fromData(base64.b64decode(b64))
        except ValueError:
            continue
        if img.isNull():
            # A format that Qt cannot show, such as EMF; a grey box marks the place
            img = QImage(8, 8, QImage.Format.Format_RGB32)
            img.fill(QColor("#E2E8F0"))
        originals[fname] = [b64, str(img.cacheKey())]
        qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(f"media/{fname}"), img)
    qdoc.setProperty(ORIGINAL_MEDIA, originals)

    _tie_notes(model)
    # One change without steps to undo, or each paragraph would lay out the document again
    undo = qdoc.isUndoRedoEnabled()
    qdoc.setUndoRedoEnabled(False)
    cur = QTextCursor(qdoc)
    cur.beginEditBlock()
    try:
        _insert_blocks(cur, model.get("blocks") or [], {})
    finally:
        cur.endEditBlock()
        qdoc.setUndoRedoEnabled(undo)


def _insert_blocks(cur: QTextCursor, blocks: list[dict[str, Any]], file_lists: dict[tuple[int, int], QTextList]) -> None:
    """Insert ``blocks`` at ``cur``, an empty document or table cell. ``file_lists`` are the lists so far."""
    # True while the cursor is in an empty block that no paragraph of the model has used yet
    fresh_block = True
    open_lists: dict[int, tuple[str, Any]] = {}
    for idx, blk in enumerate(blocks):
        if blk.get("kind") == "table":
            rows = blk.get("rows") or []
            if not rows:
                continue
            nrows = len(rows)
            ncols = max((sum(max(1, int(c.get("col_span") or 1)) for c in r) for r in rows), default=0)
            if ncols <= 0:
                continue
            tfmt = QTextTableFormat()
            cm_tw = max(0, int(blk.get("cell_margin_twips") or 0))
            rh_tw = max(0, int(blk.get("row_height_twips") or 0))
            tfmt.setCellPadding(max(2.0, cm_tw / 20.0) if cm_tw > 0 else 5.0)
            if rh_tw > 0:
                tfmt.setProperty(0x100000 + 24, rh_tw)
            if cm_tw > 0:
                tfmt.setProperty(0x100000 + 25, cm_tw)
            if bool(blk.get("cant_split_rows", False)):
                tfmt.setProperty(0x100000 + 28, True)
            tbl_cap = str(blk.get("caption") or "").strip()
            if tbl_cap:
                tfmt.setProperty(0x100000 + 29, tbl_cap)
            cs_tw = max(0, int(blk.get("cell_spacing_twips") or 0))
            if cs_tw > 0:
                tfmt.setProperty(0x100000 + 54, cs_tw)
                tfmt.setCellSpacing(cs_tw / 10.0)
            else:
                tfmt.setCellSpacing(0.0)
            if blk.get("src"):
                tfmt.setProperty(SRC, int(blk["src"]))
            tfmt.setBorder(1.0)  # thinner lines are not drawn
            tfmt.setBorderStyle(QTextFrameFormat.BorderStyle.BorderStyle_Solid)
            tbl_bdr_col = str(blk.get("border_color") or "").strip()
            tfmt.setBorderBrush(QColor(tbl_bdr_col if tbl_bdr_col.startswith("#") else "#94A3B8"))
            if tbl_bdr_col:
                tfmt.setProperty(0x100000 + 20, tbl_bdr_col)
            if blk.get("no_borders"):
                tfmt.setProperty(NO_BORDERS, True)
                tfmt.setBorder(0)
                tfmt.setBorderStyle(QTextFrameFormat.BorderStyle.BorderStyle_None)
            banded_rows = bool(blk.get("banded_rows", False))
            if banded_rows:
                tfmt.setProperty(0x100000 + 19, True)
            if blk.get("last_row"):
                tfmt.setProperty(0x100000 + 61, True)
            if blk.get("first_column"):
                tfmt.setProperty(0x100000 + 62, True)
            if blk.get("last_column"):
                tfmt.setProperty(0x100000 + 63, True)
            if blk.get("banded_columns"):
                tfmt.setProperty(0x100000 + 64, True)
            tbl_desc = str(blk.get("description") or "").strip()
            if tbl_desc:
                tfmt.setProperty(0x100000 + 65, tbl_desc)
            if bool(blk.get("layout_fixed", False)):
                tfmt.setProperty(0x100000 + 67, True)
            if bool(blk.get("wrap_around_text", False)):
                tfmt.setProperty(0x100000 + 71, True)
                fh = str(blk.get("float_h_align") or "").strip()
                if fh:
                    tfmt.setProperty(0x100000 + 72, fh)
                fv = int(blk.get("float_v_offset_twips") or 0)
                if fv:
                    tfmt.setProperty(0x100000 + 73, fv)
            t_ind = int(blk.get("indent_twips") or 0)
            if t_ind:
                tfmt.setProperty(0x100000 + 79, t_ind)
                if t_ind > 0:
                    tfmt.setLeftMargin(t_ind / 20.0)
            if bool(blk.get("bidi_visual", False)):
                tfmt.setProperty(0x100000 + 80, True)
            s_rband = max(0, int(blk.get("style_row_band_size") or 0))
            if s_rband >= 1:
                tfmt.setProperty(0x100000 + 118, s_rband)
            s_cband = max(0, int(blk.get("style_col_band_size") or 0))
            if s_cband >= 1:
                tfmt.setProperty(0x100000 + 119, s_cband)
            h_rows = [int(v) for v in (blk.get("hidden_rows") or []) if int(v) >= 0]
            if h_rows:
                tfmt.setProperty(0x100000 + 120, json.dumps(h_rows))
            r_cnfs = [str(v) for v in (blk.get("row_cnf_styles") or [])]
            if any(s.strip() for s in r_cnfs):
                tfmt.setProperty(0x100000 + 121, json.dumps(r_cnfs))
            sh_fill = str(blk.get("style_header_fill_hex") or "").strip()
            if sh_fill:
                tfmt.setProperty(0x100000 + 137, sh_fill)
            sb_fill = str(blk.get("style_band_fill_hex") or "").strip()
            if sb_fill:
                tfmt.setProperty(0x100000 + 138, sb_fill)
            sl_fill = str(blk.get("style_last_row_fill_hex") or "").strip()
            if sl_fill:
                tfmt.setProperty(0x100000 + 139, sl_fill)
            if bool(blk.get("style_first_col_bold", False)):
                tfmt.setProperty(0x100000 + 140, True)
            tbl_pc_auth = str(blk.get("tbl_pr_change_author") or "").strip()
            tbl_pc_dt = str(blk.get("tbl_pr_change_date") or "").strip()
            if tbl_pc_auth:
                tfmt.setProperty(0x100000 + 171, tbl_pc_auth)
            if tbl_pc_dt:
                tfmt.setProperty(0x100000 + 172, tbl_pc_dt)
            r_revs = blk.get("row_revisions") or []
            if isinstance(r_revs, list) and r_revs:
                tfmt.setProperty(0x100000 + 180, json.dumps(r_revs, ensure_ascii=False))
            tgc_ws = blk.get("tbl_grid_change_widths_twips") or []
            if isinstance(tgc_ws, list) and tgc_ws:
                clean_tgc = [int(v) for v in tgc_ws if int(v or 0) > 0]
                if clean_tgc:
                    tfmt.setProperty(0x100000 + 181, json.dumps(clean_tgc))
            if blk.get("header_row"):
                tfmt.setHeaderRowCount(1)
            tbl_align = str(blk.get("align") or "").strip().lower()
            if tbl_align in ("left", "center", "right"):
                tfmt.setAlignment(ALIGN_TO_QT[tbl_align])
                tfmt.setProperty(0x100000 + 14, tbl_align)
            cw_list = blk.get("col_widths_twips") or []
            if isinstance(cw_list, list) and cw_list:
                clean_cw = [max(360, int(v)) for v in cw_list if int(v or 0) > 0]
                if clean_cw:
                    tfmt.setProperty(0x100000 + 15, ",".join(str(v) for v in clean_cw))
                    from PySide6.QtGui import QTextLength

                    constraints = [
                        QTextLength(QTextLength.Type.FixedLength, (clean_cw[ci] if ci < len(clean_cw) else clean_cw[-1]) / 20.0 * (96.0 / 72.0))
                        for ci in range(ncols)
                    ]
                    tfmt.setColumnWidthConstraints(constraints)
            if fresh_block:
                # Qt also needs a block in front of a table
                filler = QTextBlockFormat()
                filler.setProperty(FILLER_BLOCK, True)
                cur.setBlockFormat(filler)
            tbl = cur.insertTable(nrows, ncols, tfmt)
            fresh_block = False
            grid_rows: list[list[tuple[int, int, dict[str, Any]]]] = []
            for row in rows:
                vc = 0
                entries: list[tuple[int, int, dict[str, Any]]] = []
                for cell in row:
                    if vc >= ncols:
                        break
                    span = max(1, min(ncols - vc, int(cell.get("col_span") or 1)))
                    entries.append((vc, span, cell))
                    vc += span
                grid_rows.append(entries)
            va_map = {
                "top": QTextCharFormat.VerticalAlignment.AlignTop,
                "center": QTextCharFormat.VerticalAlignment.AlignMiddle,
                "bottom": QTextCharFormat.VerticalAlignment.AlignBottom,
            }
            for r_i, entries in enumerate(grid_rows):
                for vc, span, cell in entries:
                    vm = str(cell.get("v_merge") or "").strip().lower()
                    if vm == "continue":
                        continue
                    rspan = 1
                    if vm == "restart":
                        nr = r_i + 1
                        while nr < nrows:
                            found_cont = any(
                                n_vc == vc and str(n_cell.get("v_merge") or "").strip().lower() == "continue"
                                for n_vc, _ns, n_cell in grid_rows[nr]
                            )
                            if not found_cont:
                                break
                            rspan += 1
                            nr += 1
                    if rspan > 1 or span > 1:
                        tbl.mergeCells(r_i, vc, rspan, span)
                    tcell = tbl.cellAt(r_i, vc)
                    sh = str(cell.get("shading") or "")
                    if not sh and banded_rows and r_i > 0 and r_i % 2 == 1:
                        sh = "#F1F5F9"
                    cva = str(cell.get("v_align") or "").strip().lower()
                    ctd = str(cell.get("text_direction") or "").strip()
                    cdiag = str(cell.get("diagonal_border") or "").strip()
                    c_nowrap = bool(cell.get("no_wrap", False))
                    c_fit = bool(cell.get("fit_text", False))
                    cm_t = max(0, int(cell.get("margin_top_twips") or 0))
                    cm_b = max(0, int(cell.get("margin_bottom_twips") or 0))
                    cm_l = max(0, int(cell.get("margin_left_twips") or 0))
                    cm_r = max(0, int(cell.get("margin_right_twips") or 0))
                    c_hmark = bool(cell.get("hide_mark", False))
                    c_cnf = str(cell.get("cnf_style") or "").strip()
                    c_tc_auth = str(cell.get("tc_pr_change_author") or "").strip()
                    c_tc_dt = str(cell.get("tc_pr_change_date") or "").strip()
                    if (
                        sh
                        or cva in va_map
                        or ctd in ("tbRl", "btLr", "lrTb")
                        or cdiag in ("tl2br", "tr2bl")
                        or c_nowrap
                        or c_fit
                        or cm_t > 0
                        or cm_b > 0
                        or cm_l > 0
                        or cm_r > 0
                        or c_hmark
                        or c_cnf
                        or c_tc_auth
                        or c_tc_dt
                    ):
                        cf = QTextTableCellFormat(tcell.format().toTableCellFormat())
                        if sh:
                            cf.setBackground(QColor(sh))
                        if cva in va_map:
                            cf.setVerticalAlignment(va_map[cva])
                            cf.setProperty(0x100000 + 12, cva)
                        if ctd in ("tbRl", "btLr", "lrTb"):
                            cf.setProperty(0x100000 + 39, ctd)
                        if cdiag in ("tl2br", "tr2bl"):
                            cf.setProperty(0x100000 + 44, cdiag)
                        if c_nowrap:
                            cf.setProperty(0x100000 + 86, True)
                        if c_fit:
                            cf.setProperty(0x100000 + 87, True)
                        if cm_t > 0:
                            cf.setProperty(0x100000 + 100, cm_t)
                            cf.setTopPadding(cm_t / 20.0)
                        if cm_b > 0:
                            cf.setProperty(0x100000 + 101, cm_b)
                            cf.setBottomPadding(cm_b / 20.0)
                        if cm_l > 0:
                            cf.setProperty(0x100000 + 102, cm_l)
                            cf.setLeftPadding(cm_l / 20.0)
                        if cm_r > 0:
                            cf.setProperty(0x100000 + 103, cm_r)
                            cf.setRightPadding(cm_r / 20.0)
                        if c_hmark:
                            cf.setProperty(0x100000 + 116, True)
                        if c_cnf:
                            cf.setProperty(0x100000 + 117, c_cnf)
                        if c_tc_auth:
                            cf.setProperty(0x100000 + 173, c_tc_auth)
                        if c_tc_dt:
                            cf.setProperty(0x100000 + 174, c_tc_dt)
                        tcell.setFormat(cf)
                    ccur = tcell.firstCursorPosition()
                    content = cell.get("blocks") or []
                    if content and blocks_text(content) == str(cell.get("text") or ""):
                        _insert_blocks(ccur, content, file_lists)
                        continue
                    cal = str(cell.get("align") or "").strip().lower()
                    if cal in ALIGN_TO_QT:
                        cbf = QTextBlockFormat(ccur.blockFormat())
                        cbf.setAlignment(ALIGN_TO_QT[cal])
                        ccur.setBlockFormat(cbf)
                    ch = QTextCharFormat()
                    if cell.get("bold"):
                        ch.setFontWeight(QFont.Weight.Bold)
                    if cell.get("italic"):
                        ch.setFontItalic(True)
                    if cell.get("font_family"):
                        ch.setFontFamilies([str(cell["font_family"])])
                    if cell.get("font_size_pt"):
                        ch.setFontPointSize(float(cell["font_size_pt"]))
                    if cell.get("color"):
                        ch.setForeground(QColor(str(cell["color"])))
                    ccur.setCharFormat(ch)
                    ccur.insertText(str(cell.get("text") or ""), ch)
            cur.setPosition(tbl.lastPosition() + 1)
            # Qt keeps a block after every table; the next paragraph goes there
            filler = QTextBlockFormat()
            filler.setProperty(FILLER_BLOCK, True)
            cur.setBlockFormat(filler)
            fresh_block = True
            continue

        if not fresh_block:
            cur.insertBlock()
        fresh_block = False
        bf = QTextBlockFormat()
        if blk.get("src"):
            bf.setProperty(SRC, int(blk["src"]))
        align_str = str(blk.get("align") or "left").lower()
        bf.setAlignment(ALIGN_TO_QT.get(align_str, Qt.AlignmentFlag.AlignLeft))
        style_id = str(blk.get("style_id") or "")
        if style_id:
            bf.setProperty(0x100000 + 1, style_id)
        if blk.get("page_break_before"):
            bf.setPageBreakPolicy(QTextBlockFormat.PageBreakFlag.PageBreak_AlwaysBefore)
        indent_twips = int(blk.get("indent_twips") or 0)
        hanging_twips = int(blk.get("hanging_twips") or 0)
        if hanging_twips > 0:
            bf.setProperty(0x100000 + 6, hanging_twips)
            bf.setTextIndent(-hanging_twips / 20.0)
            indent_twips = max(indent_twips, hanging_twips)
            bf.setIndent(max(1, int(round(indent_twips / 720.0))))
            bf.setProperty(INDENT_TWIPS, indent_twips)
        else:
            if indent_twips > 0:
                bf.setIndent(max(1, int(round(indent_twips / 720.0))))
                bf.setProperty(INDENT_TWIPS, indent_twips)
            first_line = int(blk.get("first_line_twips") or 0)
            if first_line > 0:
                bf.setTextIndent(first_line / 20.0)
        right_ind = int(blk.get("right_indent_twips") or 0)
        if right_ind > 0:
            bf.setRightMargin(right_ind / 20.0)
        line_spacing_exact = max(0, int(blk.get("line_spacing_exact_twips") or 0))
        line_spacing_at_least = max(0, int(blk.get("line_spacing_at_least_twips") or 0))
        line_spacing_pct = int(blk.get("line_spacing_pct") or 0)
        if line_spacing_exact > 0:
            bf.setProperty(0x100000 + 30, line_spacing_exact)
            bf.setLineHeight((line_spacing_exact / 20.0) * (96.0 / 72.0), 2)
        elif line_spacing_at_least > 0:
            bf.setProperty(0x100000 + 33, line_spacing_at_least)
            bf.setLineHeight((line_spacing_at_least / 20.0) * (96.0 / 72.0), 3)
        elif line_spacing_pct > 0:
            bf.setLineHeight(float(line_spacing_pct), 1)
        eq_omml = str(blk.get("equation_omml") or "").strip()
        if eq_omml:
            bf.setProperty(0x100000 + 34, eq_omml)
            if align_str == "left":
                bf.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        olvl = max(0, min(9, int(blk.get("outline_level") or 0)))
        if olvl > 0:
            bf.setProperty(0x100000 + 38, olvl)
        if bool(blk.get("rtl", False)):
            bf.setProperty(0x100000 + 43, True)
            bf.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        if bool(blk.get("suppress_line_numbers", False)):
            bf.setProperty(0x100000 + 46, True)
        if bool(blk.get("suppress_auto_hyphens", False)):
            bf.setProperty(0x100000 + 47, True)
        if bool(blk.get("mirror_indents", False)):
            bf.setProperty(0x100000 + 48, True)
        if bool(blk.get("contextual_spacing", False)):
            bf.setProperty(0x100000 + 69, True)
        if bool(blk.get("disable_grid_snap", False)):
            bf.setProperty(0x100000 + 68, True)
        ta_val = str(blk.get("text_alignment") or "").strip()
        if ta_val:
            bf.setProperty(0x100000 + 74, ta_val)
        if bool(blk.get("disable_kinsoku", False)):
            bf.setProperty(0x100000 + 75, True)
        if bool(blk.get("disable_overflow_punct", False)):
            bf.setProperty(0x100000 + 76, True)
        if bool(blk.get("disable_word_wrap", False)):
            bf.setProperty(0x100000 + 83, True)
        if bool(blk.get("disable_auto_space_de", False)):
            bf.setProperty(0x100000 + 84, True)
        if bool(blk.get("disable_auto_space_dn", False)):
            bf.setProperty(0x100000 + 85, True)
        if bool(blk.get("disable_adjust_right_ind", False)):
            bf.setProperty(0x100000 + 88, True)
        if bool(blk.get("top_line_punct", False)):
            bf.setProperty(0x100000 + 89, True)
        if bool(blk.get("space_before_auto", False)):
            bf.setProperty(0x100000 + 90, True)
        if bool(blk.get("space_after_auto", False)):
            bf.setProperty(0x100000 + 91, True)
        sdt_k = str(blk.get("sdt_kind") or "").strip()
        if sdt_k:
            bf.setProperty(0x100000 + 49, sdt_k)
            if sdt_k == "checkbox":
                bf.setProperty(0x100000 + 70, bool(blk.get("sdt_checked", False)))
            bf.setProperty(0x100000 + 50, str(blk.get("sdt_alias") or "").strip())
            bf.setProperty(0x100000 + 51, str(blk.get("sdt_tag") or "").strip())
            s_items = blk.get("sdt_items") or []
            if isinstance(s_items, list) and s_items:
                bf.setProperty(0x100000 + 52, json.dumps([str(v) for v in s_items], ensure_ascii=False))
            s_dfmt = str(blk.get("sdt_date_format") or "").strip()
            if s_dfmt:
                bf.setProperty(0x100000 + 53, s_dfmt)
            s_bx = str(blk.get("sdt_binding_xpath") or "").strip()
            if s_bx:
                bf.setProperty(0x100000 + 166, s_bx)
            s_bp = str(blk.get("sdt_binding_prefix") or "").strip()
            if s_bp:
                bf.setProperty(0x100000 + 167, s_bp)
            s_bs = str(blk.get("sdt_binding_store_id") or "").strip()
            if s_bs:
                bf.setProperty(0x100000 + 168, s_bs)
            s_lock = str(blk.get("sdt_lock") or "").strip()
            if s_lock:
                bf.setProperty(0x100000 + 175, s_lock)
            s_plc = str(blk.get("sdt_placeholder_doc_part") or "").strip()
            if s_plc:
                bf.setProperty(0x100000 + 176, s_plc)
            if bool(blk.get("sdt_showing_placeholder", False)):
                bf.setProperty(0x100000 + 177, True)
            s_col = str(blk.get("sdt_color") or "").strip()
            if s_col:
                bf.setProperty(0x100000 + 178, s_col)
            s_app = str(blk.get("sdt_appearance") or "").strip()
            if s_app:
                bf.setProperty(0x100000 + 179, s_app)
            s_rtitle = str(blk.get("sdt_repeating_section_title") or "").strip()
            if s_rtitle:
                bf.setProperty(0x100000 + 183, s_rtitle)
            if bool(blk.get("sdt_repeating_disallow_insert_delete", False)):
                bf.setProperty(0x100000 + 184, True)
            s_ritems = [str(v) for v in (blk.get("sdt_repeating_items") or []) if str(v).strip()]
            if s_ritems:
                bf.setProperty(0x100000 + 185, json.dumps(s_ritems, ensure_ascii=False))
        if bool(blk.get("collapsed", False)):
            bf.setProperty(0x100000 + 182, True)
        nc_auth = str(blk.get("numbering_change_author") or "").strip()
        if nc_auth:
            bf.setProperty(0x100000 + 186, nc_auth)
        nc_dt = str(blk.get("numbering_change_date") or "").strip()
        if nc_dt:
            bf.setProperty(0x100000 + 187, nc_dt)
        nc_orig = str(blk.get("numbering_change_original") or "").strip()
        if nc_orig:
            bf.setProperty(0x100000 + 188, nc_orig)
        ppr_c_auth = str(blk.get("ppr_change_author") or "").strip()
        if ppr_c_auth:
            bf.setProperty(0x100000 + 169, ppr_c_auth)
        ppr_c_dt = str(blk.get("ppr_change_date") or "").strip()
        if ppr_c_dt:
            bf.setProperty(0x100000 + 170, ppr_c_dt)
        space_before = int(blk.get("space_before_twips") or 0)
        if space_before > 0:
            bf.setTopMargin(space_before / 20.0)
        space_after = int(blk.get("space_after_twips") or 0)
        if space_after > 0:
            bf.setBottomMargin(space_after / 20.0)
        if blk.get("keep_with_next"):
            bf.setProperty(0x100000 + 5, True)
        if blk.get("keep_lines_together"):
            bf.setProperty(0x100000 + 7, True)
        dc_lines = int(blk.get("drop_cap_lines") or 0)
        if dc_lines >= 2:
            bf.setProperty(0x100000 + 16, min(6, dc_lines))
        if blk.get("widow_control"):
            bf.setProperty(0x100000 + 17, True)
        if blk.get("is_toc"):
            bf.setProperty(0x100000 + 18, True)
        cap_k = str(blk.get("caption_kind") or "").strip()
        if cap_k:
            bf.setProperty(0x100000 + 22, cap_k)
        list_lvl = max(0, min(3, int(blk.get("list_level") or 0)))
        if blk.get("list_kind"):
            bf.setProperty(0x100000 + 21, list_lvl)
        p_shd = str(blk.get("shading") or "").strip()
        if p_shd and p_shd.lower() != "#ffffff":
            bf.setBackground(QColor(p_shd))
        elif sdt_k:
            bf.setBackground(QColor("#F0F9FF"))
        p_shd_pat = str(blk.get("shading_pattern") or "").strip()
        if p_shd_pat:
            bf.setProperty(0x100000 + 106, p_shd_pat)
        p_shd_pat_col = str(blk.get("shading_pattern_color") or "").strip()
        if p_shd_pat_col:
            bf.setProperty(0x100000 + 107, p_shd_pat_col)
        p_bdr = str(blk.get("border_color") or "").strip()
        if p_bdr:
            bf.setProperty(0x100000 + 3, p_bdr)
            p_bs = str(blk.get("border_style") or "").strip()
            if p_bs:
                bf.setProperty(0x100000 + 27, p_bs)
            if blk.get("border_bottom_only"):
                bf.setProperty(0x100000 + 8, True)
        if bool(blk.get("border_between", False)):
            bf.setProperty(0x100000 + 104, True)
        if bool(blk.get("border_bar", False)):
            bf.setProperty(0x100000 + 105, True)
        p_bm = str(blk.get("bookmark") or "").strip()
        if p_bm:
            bf.setProperty(0x100000 + 4, p_bm)
        rtab_pos = int(blk.get("right_tab_pos_twips") or 0)
        rtab_ldr = str(blk.get("right_tab_leader") or "").strip()
        raw_ts = blk.get("tab_stops") or []
        clean_ts: list[dict[str, Any]] = []
        if isinstance(raw_ts, list):
            for entry in raw_ts:
                if isinstance(entry, dict) and int(entry.get("pos_twips") or 0) > 0:
                    clean_ts.append(
                        {
                            "pos_twips": int(entry.get("pos_twips") or 0),
                            "align": str(entry.get("align") or "left").strip(),
                            "leader": str(entry.get("leader") or "").strip(),
                        }
                    )
        if rtab_pos > 0:
            bf.setProperty(0x100000 + 10, rtab_pos)
            bf.setProperty(0x100000 + 11, rtab_ldr)
        if clean_ts:
            bf.setProperty(0x100000 + 95, json.dumps(clean_ts, ensure_ascii=False))
            qt_tabs: list[QTextOption.Tab] = []
            for entry in clean_ts:
                pos_px = max(24.0, min(680.0, (entry["pos_twips"] / 20.0) * (96.0 / 72.0)))
                al_t = entry["align"].lower()
                if al_t == "center":
                    qt_tabs.append(QTextOption.Tab(pos_px, QTextOption.TabType.CenterTab))
                elif al_t == "right":
                    qt_tabs.append(QTextOption.Tab(pos_px, QTextOption.TabType.RightTab))
                elif al_t == "decimal":
                    qt_tabs.append(QTextOption.Tab(pos_px, QTextOption.TabType.DelimiterTab, "."))
                else:
                    qt_tabs.append(QTextOption.Tab(pos_px, QTextOption.TabType.LeftTab))
            bf.setTabPositions(qt_tabs)
        elif rtab_pos > 0:
            tab_px = max(80.0, min(620.0, (rtab_pos / 20.0) * (96.0 / 72.0)))
            bf.setTabPositions([QTextOption.Tab(tab_px, QTextOption.TabType.RightTab)])
        ed_grp = str(blk.get("editable_region_group") or "").strip()
        if ed_grp:
            bf.setProperty(0x100000 + 136, ed_grp)
        if bool(blk.get("is_index", False)):
            bf.setProperty(0x100000 + 144, True)
        sec_brk = str(blk.get("section_break") or "").strip()
        if sec_brk:
            bf.setProperty(0x100000 + 145, sec_brk)
        if bool(blk.get("section_landscape", False)):
            bf.setProperty(0x100000 + 146, True)
        sec_cols = max(0, int(blk.get("section_columns") or 0))
        if sec_cols > 0:
            bf.setProperty(0x100000 + 147, sec_cols)
        sec_w = max(0, int(blk.get("section_width_twips") or 0))
        if sec_w > 0:
            bf.setProperty(0x100000 + 148, sec_w)
        sec_h = max(0, int(blk.get("section_height_twips") or 0))
        if sec_h > 0:
            bf.setProperty(0x100000 + 149, sec_h)
        sec_mar = blk.get("section_margins_twips") or []
        if len(sec_mar) == 4:
            bf.setProperty(SECTION_MARGINS, ",".join(str(int(v)) for v in sec_mar))
        cur.setBlockFormat(bf)

        list_kind = str(blk.get("list_kind") or "")
        if list_kind:
            list_id = int(blk.get("list_id") or 0)
            lf = QTextListFormat()
            if list_id:
                lf.setProperty(LIST_ID, list_id)
            if list_kind == "numbered":
                outer = [file_lists.get((list_id, i)) for i in range(list_lvl)]
                # A list is over when the outer list goes on, so these numbers stay right
                above = [ql.format().start() + ql.count() - 1 if ql else 1 for ql in outer]
                _numbers_like(lf, blk, list_lvl, above)
            else:
                bul_styles = (
                    QTextListFormat.Style.ListDisc,
                    QTextListFormat.Style.ListCircle,
                    QTextListFormat.Style.ListSquare,
                    QTextListFormat.Style.ListDisc,
                )
                lf.setStyle(bul_styles[list_lvl])
            lf.setIndent(list_lvl + 1)
            # Neighbouring items share a list, so that their numbers count up
            for lvl in [lvl for lvl in open_lists if lvl > list_lvl]:
                del open_lists[lvl]
            if list_id:
                # A list of a file goes on after other paragraphs
                for key in [key for key in file_lists if key[0] == list_id and key[1] > list_lvl]:
                    del file_lists[key]
                kind, qlist = list_kind, file_lists.get((list_id, list_lvl))
            else:
                kind, qlist = open_lists.get(list_lvl, ("", None))
            if qlist is not None and kind == list_kind:
                qlist.add(cur.block())
            else:
                qlist = cur.createList(lf)
            open_lists[list_lvl] = (list_kind, qlist)
            if list_id:
                file_lists[(list_id, list_lvl)] = qlist
        else:
            open_lists.clear()

        style_defaults = STYLE_FONT_PT.get(style_id)
        if eq_omml and not (blk.get("runs") or []):
            eq_cf = QTextCharFormat()
            eq_cf.setFontFamilies(["Cambria Math"])
            eq_cf.setFontPointSize(13.0)
            eq_cf.setFontItalic(True)
            eq_cf.setForeground(QColor("#1E3A8A"))
            cur.insertText(f"ƒ(x)  {eq_omml}", eq_cf)
        for run in blk.get("runs") or []:
            img_name = str(run.get("image_name") or "")
            if img_name:
                ifmt = QTextImageFormat()
                ifmt.setName(f"media/{img_name}")
                if run.get("image_width_px"):
                    ifmt.setWidth(float(run["image_width_px"]))
                if run.get("image_height_px"):
                    ifmt.setHeight(float(run["image_height_px"]))
                if run.get("comment_ids"):
                    ifmt.setProperty(COMMENT_IDS, ",".join(str(i) for i in run["comment_ids"]))
                cur.insertImage(ifmt)
                continue

            cf = QTextCharFormat()
            # A run with its own size carries its full format; the style adds nothing to it
            run_defaults = None if run.get("font_size_pt") else style_defaults
            ff = str(run.get("font_family") or "Calibri")
            cf.setFontFamilies([ff])
            pt = float(run.get("font_size_pt") or (run_defaults[0] if run_defaults else 11.0))
            cf.setFontPointSize(pt if pt > 0 else 11.0)
            bold = bool(run.get("bold") or (run_defaults and run_defaults[1]))
            cf.setFontWeight(QFont.Weight.Bold if bold else QFont.Weight.Normal)
            cf.setFontItalic(bool(run.get("italic") or (run_defaults and style_id in ("Subtitle", "Quote"))))
            if run.get("all_caps"):
                cf.setFontCapitalization(QFont.Capitalization.AllUppercase)
            elif run.get("small_caps"):
                cf.setFontCapitalization(QFont.Capitalization.SmallCaps)
            u_style = str(run.get("underline_style") or "").strip().lower()
            u_color = str(run.get("underline_color") or "").strip()
            if u_style and u_style != "none":
                cf.setProperty(0x100000 + 13, u_style)
                cf.setFontUnderline(True)
                if u_style == "wave":
                    cf.setUnderlineStyle(QTextCharFormat.UnderlineStyle.WaveUnderline)
                elif u_style == "dotted":
                    cf.setUnderlineStyle(QTextCharFormat.UnderlineStyle.DotLine)
                elif u_style in ("dashed", "dash"):
                    cf.setUnderlineStyle(QTextCharFormat.UnderlineStyle.DashUnderline)
                else:
                    cf.setUnderlineStyle(QTextCharFormat.UnderlineStyle.SingleUnderline)
            else:
                cf.setFontUnderline(bool(run.get("underline")) or bool(u_color))
            if u_color:
                uc_norm = u_color if u_color.startswith("#") else f"#{u_color}"
                cf.setProperty(0x100000 + 92, uc_norm.upper())
                if QColor(uc_norm).isValid():
                    cf.setUnderlineColor(QColor(uc_norm))
            if run.get("double_strike"):
                cf.setProperty(0x100000 + 9, True)
                cf.setFontStrikeOut(True)
            else:
                cf.setFontStrikeOut(bool(run.get("strike")) or run.get("revision") == "del")
            cs_tw = int(run.get("char_spacing_twips") or 0)
            if cs_tw != 0:
                cf.setFontLetterSpacingType(QFont.SpacingType.AbsoluteSpacing)
                cf.setFontLetterSpacing(cs_tw / 20.0)
            if run.get("superscript"):
                cf.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSuperScript)
            elif run.get("subscript"):
                cf.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSubScript)
            color = str(run.get("color") or (run_defaults[2] if run_defaults else ""))
            if color:
                cf.setForeground(QColor(color))
            rev = str(run.get("revision") or "")
            if rev:
                cf.setProperty(0x100000 + 2, rev)
                look = [color, bool(run.get("underline")), bool(run.get("strike"))]
                cf.setProperty(REVISION_LOOK, json.dumps(look))
                if rev == "ins":
                    cf.setForeground(QColor("#185ABD"))
                    cf.setFontUnderline(True)
                elif rev == "del":
                    cf.setForeground(QColor("#C4314B"))
                    cf.setFontStrikeOut(True)
                elif rev == "moveFrom":
                    cf.setForeground(QColor("#0F766E"))
                    cf.setFontStrikeOut(True)
                elif rev == "moveTo":
                    cf.setForeground(QColor("#0F766E"))
                    cf.setFontUnderline(True)
            elif run.get("highlight"):
                hl_raw = str(run.get("highlight") or "").strip().lower()
                hl_hex = hl_raw if hl_raw.startswith("#") else HIGHLIGHT_NAME_TO_HEX.get(hl_raw, "#FEF08A")
                cf.setBackground(QColor(hl_hex))
            elif run.get("shading"):
                sh_raw = str(run.get("shading") or "").strip()
                if sh_raw:
                    cf.setBackground(QColor(sh_raw if sh_raw.startswith("#") else f"#{sh_raw}"))
            href = str(run.get("hyperlink") or "").strip()
            if href:
                cf.setAnchor(True)
                cf.setAnchorHref(href)
                hl_tip = str(run.get("hyperlink_tooltip") or "").strip()
                if hl_tip:
                    cf.setToolTip(hl_tip)
                    cf.setProperty(0x100000 + 26, hl_tip)
                if not color:
                    cf.setForeground(QColor("#0F6CBD"))
                cf.setFontUnderline(True)
            ref_tgt = str(run.get("ref_target") or "").strip()
            if ref_tgt:
                cf.setProperty(0x100000 + 23, ref_tgt)
                if not href:
                    cf.setAnchor(True)
                    cf.setAnchorHref(f"#{ref_tgt}")
                if not color:
                    cf.setForeground(QColor("#0F6CBD"))
            if bool(run.get("hidden", False)):
                cf.setProperty(0x100000 + 31, True)
            run_lang = str(run.get("lang") or "").strip()
            if run_lang:
                cf.setProperty(0x100000 + 32, run_lang)
            if bool(run.get("shadow", False)):
                cf.setProperty(0x100000 + 35, True)
            if bool(run.get("outline", False)):
                cf.setProperty(0x100000 + 36, True)
            pos_hp = int(run.get("position_half_pt") or 0)
            if pos_hp != 0:
                cf.setProperty(0x100000 + 37, pos_hp)
            sc_pct = int(run.get("scale_pct") or 0)
            if sc_pct > 0 and sc_pct != 100:
                cf.setProperty(0x100000 + 40, sc_pct)
                cf.setFontStretch(max(50, min(200, sc_pct)))
            if bool(run.get("emboss", False)):
                cf.setProperty(0x100000 + 41, True)
            if bool(run.get("imprint", False)):
                cf.setProperty(0x100000 + 42, True)
            kern_hp = max(0, int(run.get("kern_half_pt") or 0))
            if kern_hp > 0:
                cf.setProperty(0x100000 + 45, kern_hp)
                cf.setFontKerning(True)
            em_mark = str(run.get("emphasis_mark") or "").strip()
            if em_mark:
                cf.setProperty(0x100000 + 55, em_mark)
            cb_col = str(run.get("char_border_color") or "").strip()
            cb_st = str(run.get("char_border_style") or "").strip()
            cb_sz = max(0, int(run.get("char_border_sz") or 0))
            if cb_col or cb_st:
                cf.setProperty(0x100000 + 56, cb_col or "#1F4E79")
                cf.setProperty(0x100000 + 57, cb_st or "single")
                cf.setProperty(0x100000 + 58, cb_sz or 6)
            if bool(run.get("rtl", False)):
                cf.setProperty(0x100000 + 59, True)
            pr_tgt = str(run.get("pageref_target") or "").strip()
            if pr_tgt:
                cf.setProperty(0x100000 + 60, pr_tgt)
                if not color:
                    cf.setForeground(QColor("#0F6CBD"))
            df_kind = str(run.get("doc_field") or "").strip().upper()
            if df_kind in ("NUMWORDS", "NUMCHARS", "AUTHOR", "TITLE"):
                cf.setProperty(0x100000 + 66, df_kind)
            ft_tw = max(0, int(run.get("fit_text_twips") or 0))
            if ft_tw > 0:
                cf.setProperty(0x100000 + 77, ft_tw)
            if bool(run.get("web_hidden", False)):
                cf.setProperty(0x100000 + 78, True)
            if bool(run.get("no_proof", False)):
                cf.setProperty(0x100000 + 81, True)
            ea_cb = str(run.get("east_asian_combine_brackets") or "").strip()
            if ea_cb:
                cf.setProperty(0x100000 + 82, ea_cb)
            if bool(run.get("spec_vanish", False)):
                cf.setProperty(0x100000 + 93, True)
            anim_eff = str(run.get("text_anim_effect") or "").strip()
            if anim_eff:
                cf.setProperty(0x100000 + 94, anim_eff)
            ot_lig = str(run.get("ligatures") or "").strip()
            if ot_lig:
                cf.setProperty(0x100000 + 96, ot_lig)
            ot_nf = str(run.get("num_form") or "").strip()
            if ot_nf:
                cf.setProperty(0x100000 + 97, ot_nf)
            ot_ns = str(run.get("num_spacing") or "").strip()
            if ot_ns:
                cf.setProperty(0x100000 + 98, ot_ns)
            ot_ss = max(0, min(20, int(run.get("stylistic_set") or 0)))
            if ot_ss > 0:
                cf.setProperty(0x100000 + 99, ot_ss)
            r_glow_c = str(run.get("glow_color") or "").strip()
            r_glow_r = max(0.0, float(run.get("glow_radius_pt") or 0.0))
            if r_glow_c:
                cf.setProperty(0x100000 + 108, r_glow_c)
            if r_glow_r > 0.0:
                cf.setProperty(0x100000 + 109, r_glow_r)
            r_out_c = str(run.get("text_outline_color") or "").strip()
            r_out_pt = max(0.0, float(run.get("text_outline_pt") or 0.0))
            if r_out_c:
                cf.setProperty(0x100000 + 110, r_out_c)
            if r_out_pt > 0.0:
                cf.setProperty(0x100000 + 111, r_out_pt)
            if bool(run.get("text_shadow_w14", False)):
                cf.setProperty(0x100000 + 112, True)
            r_fcs = str(run.get("font_cs") or "").strip()
            if r_fcs:
                cf.setProperty(0x100000 + 113, r_fcs)
            if bool(run.get("bold_cs", False)):
                cf.setProperty(0x100000 + 114, True)
            if bool(run.get("italic_cs", False)):
                cf.setProperty(0x100000 + 115, True)
            if bool(run.get("reflection", False)):
                cf.setProperty(0x100000 + 122, True)
            r_rb = max(0.0, float(run.get("reflection_blur_pt") or 0.0))
            if r_rb > 0.0:
                cf.setProperty(0x100000 + 123, r_rb)
            r_rd = max(0.0, float(run.get("reflection_distance_pt") or 0.0))
            if r_rd > 0.0:
                cf.setProperty(0x100000 + 124, r_rd)
            r_ra = max(0, min(100, int(run.get("reflection_alpha_pct") or 0)))
            if r_ra > 0:
                cf.setProperty(0x100000 + 125, r_ra)
            tf_gs = str(run.get("text_fill_gradient_start") or "").strip()
            tf_ge = str(run.get("text_fill_gradient_end") or "").strip()
            if tf_gs:
                cf.setProperty(0x100000 + 126, tf_gs)
            if tf_ge:
                cf.setProperty(0x100000 + 127, tf_ge)
            tf_ga = float(run.get("text_fill_gradient_angle_deg") or 0.0)
            if abs(tf_ga) > 0.01:
                cf.setProperty(0x100000 + 128, tf_ga)
            if bool(run.get("contextual_alternates", False)):
                cf.setProperty(0x100000 + 129, True)
            if bool(run.get("east_asian_vert", False)):
                cf.setProperty(0x100000 + 130, True)
            if bool(run.get("east_asian_combine", False)):
                cf.setProperty(0x100000 + 131, True)
            c_sid = str(run.get("char_style_id") or "").strip()
            if c_sid:
                cf.setProperty(0x100000 + 132, c_sid)
            r_txt = str(run.get("ruby_text") or "").strip()
            if r_txt:
                cf.setProperty(0x100000 + 133, r_txt)
            r_aln = str(run.get("ruby_align") or "").strip()
            if r_aln:
                cf.setProperty(0x100000 + 134, r_aln)
            r_hps = max(0, int(run.get("ruby_hps") or 0))
            if r_hps > 0:
                cf.setProperty(0x100000 + 135, r_hps)
            rev_auth = str(run.get("revision_author") or "").strip()
            if rev_auth:
                cf.setProperty(0x100000 + 141, rev_auth)
            rev_dt = str(run.get("revision_date") or "").strip()
            if rev_dt:
                cf.setProperty(0x100000 + 142, rev_dt)
            xe_txt = str(run.get("index_entry_xe") or "").strip()
            if xe_txt:
                cf.setProperty(0x100000 + 143, xe_txt)
            sym_font = str(run.get("symbol_font") or "").strip()
            sym_char = str(run.get("symbol_char") or "").strip().upper()
            if sym_font:
                cf.setProperty(0x100000 + 150, sym_font)
            if sym_char:
                cf.setProperty(0x100000 + 151, sym_char)
            mv_grp = str(run.get("move_group_name") or "").strip()
            if mv_grp:
                cf.setProperty(0x100000 + 152, mv_grp)
            ptab_al = str(run.get("ptab_alignment") or "").strip()
            ptab_rel = str(run.get("ptab_relative_to") or "").strip()
            ptab_ldr = str(run.get("ptab_leader") or "").strip()
            if ptab_al:
                cf.setProperty(0x100000 + 153, ptab_al)
            if ptab_rel:
                cf.setProperty(0x100000 + 154, ptab_rel)
            if ptab_ldr:
                cf.setProperty(0x100000 + 155, ptab_ldr)
            nb_hy = bool(run.get("no_break_hyphen", False))
            if nb_hy:
                cf.setProperty(0x100000 + 156, True)
            ff_type = str(run.get("form_field_type") or "").strip().lower()
            ff_name = str(run.get("form_field_name") or "").strip()
            ff_def = str(run.get("form_field_default") or "")
            ff_chk = bool(run.get("form_field_checked", False))
            ff_opts = [str(o) for o in (run.get("form_field_options") or []) if str(o).strip()]
            if ff_type:
                cf.setProperty(0x100000 + 157, ff_type)
            if ff_name:
                cf.setProperty(0x100000 + 158, ff_name)
            if ff_def:
                cf.setProperty(0x100000 + 159, ff_def)
            if ff_chk:
                cf.setProperty(0x100000 + 160, True)
            if ff_opts:
                cf.setProperty(0x100000 + 161, json.dumps(ff_opts, ensure_ascii=False))
            brk_type = str(run.get("break_type") or "").strip()
            if brk_type:
                cf.setProperty(0x100000 + 162, brk_type)
            soft_hy = bool(run.get("soft_hyphen", False))
            if soft_hy:
                cf.setProperty(0x100000 + 163, True)
            rpr_auth = str(run.get("rpr_change_author") or "").strip()
            rpr_dt = str(run.get("rpr_change_date") or "").strip()
            if rpr_auth:
                cf.setProperty(0x100000 + 164, rpr_auth)
            if rpr_dt:
                cf.setProperty(0x100000 + 165, rpr_dt)
            if run.get("comment_ids"):
                cf.setProperty(COMMENT_IDS, ",".join(str(i) for i in run["comment_ids"]))
            # A new line inside the paragraph
            ins_txt = str(run.get("text") or "").replace("\n", "\u2028")
            for kind, key in ((FOOTNOTE_REF, "footnote_ref"), (ENDNOTE_REF, "endnote_ref")):
                if run.get(key):
                    ins_txt = note_marker(kind, int(run[key]))
                    cf.setProperty(kind, int(run[key]))
                    cf.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSuperScript)
                    cf.setForeground(QColor("#185ABD" if kind == FOOTNOTE_REF else "#7C3AED"))
            if sym_char and not ins_txt:
                _sym_glyphs = {"F0FC": "✓", "F0FB": "✗", "F0AB": "★", "F06C": "●", "F076": "❖", "F0E0": "➔"}
                ins_txt = _sym_glyphs.get(sym_char, "❖")
            elif ptab_al and not ins_txt:
                ins_txt = "\t"
            elif nb_hy and not ins_txt:
                ins_txt = "\u2011"
            elif ff_type == "checkbox" and not ins_txt:
                ins_txt = "☑" if ff_chk else "☐"
            elif ff_type == "dropdown" and not ins_txt:
                try:
                    _dd_idx = int(ff_def or "0")
                except ValueError:
                    _dd_idx = 0
                ins_txt = ff_opts[_dd_idx] if (0 <= _dd_idx < len(ff_opts)) else (ff_opts[0] if ff_opts else f"[{ff_name or 'DropDown'}]")
            elif ff_type == "text" and not ins_txt:
                ins_txt = ff_def or f"[{ff_name or 'Text'}]"
            elif brk_type and not ins_txt:
                ins_txt = "\u200B"
            elif soft_hy and not ins_txt:
                ins_txt = "\u00AD"
            if ins_txt:
                cur.insertText(ins_txt, cf)
            else:
                cur.mergeBlockCharFormat(cf)  # In the first paragraph of a cell it also holds the merging and colour of the cell
