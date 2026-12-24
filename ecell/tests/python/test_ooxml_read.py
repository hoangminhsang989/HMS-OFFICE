from __future__ import annotations

import io
import json
import zipfile

import openpyxl
import pytest
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.colors import Color
from openpyxl.utils.datetime import CALENDAR_MAC_1904

from hms_excel_core import MAX_COLS, MAX_ROWS, PyWorkbook


def _build_corpus_xlsx_bytes() -> bytes:
    wb = openpyxl.Workbook()
    wb.epoch = CALENDAR_MAC_1904

    ws = wb.active
    ws.title = "Summary"
    ws.sheet_properties.tabColor = "FF336699"
    ws.freeze_panes = "B3"

    # Styled numbers: built-in numFmt & custom numFmt + theme+tint + borders + alignment
    ws["A1"] = 10
    ws["A2"] = 25
    ws["B1"] = 0.255
    ws["B1"].number_format = "0.00%"
    ws["B2"] = 1234.5
    ws["B2"].number_format = '"USD "#,##0.00'
    ws["B2"].font = Font(name="Arial", size=14, bold=True, color=Color(theme=4, tint=0.4))
    ws["B2"].fill = PatternFill("solid", fgColor=Color(theme=5, tint=-0.25))
    ws["B2"].border = Border(
        left=Side("thin", color="FF00AA00"),
        bottom=Side("double", color="FFFF0000"),
    )
    ws["B2"].alignment = Alignment(
        horizontal="center",
        vertical="top",
        wrap_text=True,
        indent=2,
        text_rotation=45,
    )

    # Rich text & preserved whitespace
    ws["C1"] = CellRichText(
        ["Hello ", TextBlock(InlineFont(b=True), "Rich\nWorld")]
    )
    ws["C2"] = "  leading & trailing  "

    # Formula without cached <v> (evaluated by Rust)
    ws["A3"] = "=SUM(A1:A2)"

    # Merges, dimensions, hidden rows/cols, comment, hyperlink, sparse corner
    ws.merge_cells("D1:E1")
    ws["D1"] = "MergedHdr"
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].hidden = True
    ws.row_dimensions[2].height = 30
    ws.row_dimensions[4].hidden = True

    ws["B2"].comment = Comment("Check audit trail", "Bob")
    ws["A1"].hyperlink = "https://example.com/report"

    ws.cell(row=MAX_ROWS, column=MAX_COLS, value="SparseCorner")

    ws2 = wb.create_sheet("HiddenTab")
    ws2.sheet_state = "hidden"
    ws2["A1"] = 777

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    # Patch sheet1.xml inside zip to test:
    # 1) Shared formula <f t="shared" si="0" ref="E2:E3">A2*10</f> + follower <f t="shared" si="0"/>
    # 2) Formula WITH cached <v> for unimplemented function =XLOOKUP(...) -> must preserve <v>
    # 3) Explicit sharedStrings.xml part & custom pass-through part
    out_buf = io.BytesIO()
    with zipfile.ZipFile(buf, "r") as zin, zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                xml = data.decode("utf-8")
                extra_cells = (
                    '<row r="5">'
                    '<c r="E5"><f t="shared" si="0" ref="E5:E6">A1*10</f></c>'
                    '<c r="F5"><f>XLOOKUP(A1,A1:A2,B1:B2)</f><v>123.75</v></c>'
                    '</row>'
                    '<row r="6">'
                    '<c r="E6"><f t="shared" si="0"/></c>'
                    '</row>'
                )
                xml = xml.replace("</sheetData>", extra_cells + "</sheetData>")
                data = xml.encode("utf-8")
            zout.writestr(item, data)
        zout.writestr("xl/customXml/item1.xml", b"<custom>preserve_me</custom>")

    return out_buf.getvalue()


def test_pyworkbook_reads_openpyxl_corpus_and_sparse_corner(tmp_path):
    raw_bytes = _build_corpus_xlsx_bytes()
    xlsx_path = tmp_path / "corpus.xlsx"
    xlsx_path.write_bytes(raw_bytes)

    wb = PyWorkbook.from_xlsx(str(xlsx_path))
    wb_mem = PyWorkbook.from_xlsx_bytes(raw_bytes)

    for inst in (wb, wb_mem):
        assert inst.sheet_names() == ["Summary", "HiddenTab"]
        assert inst.get_date_1904() is True

        # Formulas & cached <v> preservation
        assert inst.get_cell_value("Summary", 2, 0) == 35.0
        assert inst.get_cell_formula("Summary", 2, 0) == "=SUM(A1:A2)"

        # Shared formula expansion (E5 = A1*10 = 100, E6 = A2*10 = 250)
        assert inst.get_cell_formula("Summary", 4, 4) == "=A1*10"
        assert inst.get_cell_value("Summary", 4, 4) == 100.0
        assert inst.get_cell_formula("Summary", 5, 4) == "=A2*10"
        assert inst.get_cell_value("Summary", 5, 4) == 250.0

        # Cached <v> preserved for unimplemented XLOOKUP
        assert inst.get_cell_formula("Summary", 4, 5) == "=XLOOKUP(A1,A1:A2,B1:B2)"
        assert inst.get_cell_value("Summary", 4, 5) == 123.75

        # Strings & whitespace
        assert inst.get_cell_value("Summary", 0, 2) == "Hello Rich\nWorld"
        assert inst.get_cell_value("Summary", 1, 2) == "  leading & trailing  "

        # Built-in & custom number formats
        assert inst.get_cell_display("Summary", 0, 1) == "25.50%"
        assert inst.get_cell_display("Summary", 1, 1) == "USD 1,234.50"

        # Style JSON check (font, theme+tint fill, borders, alignment)
        b2_style = json.loads(inst.get_cell_style_json("Summary", 1, 1))
        assert b2_style["font"]["name"] == "Arial"
        assert b2_style["font"]["bold"] is True
        assert b2_style["font"]["color_rgb"] is not None
        assert b2_style["fill"]["pattern"] == "solid"
        assert b2_style["fill"]["fg_rgb"] is not None
        assert b2_style["borders"]["left"]["line_style"] == "continuous"
        assert b2_style["borders"]["bottom"]["line_style"] == "double"
        assert b2_style["alignment"]["horizontal"] == "center"
        assert b2_style["alignment"]["wrap_text"] is True
        assert b2_style["alignment"]["indent"] == 2
        assert b2_style["alignment"]["text_rotation"] == 45

        # Dimensions, freezes, merges, tab color, hidden axes
        # OOXML width 20 already includes the 5px cell padding: 20 * 7 = 140px in Excel 16
        assert inst.get_col_width("Summary", 1) == pytest.approx(140.0)
        assert inst.get_row_height("Summary", 1) == pytest.approx(40.0)
        assert inst.get_freeze_panes("Summary") == (2, 1)
        assert inst.merged_ranges("Summary") == [(0, 3, 0, 4)]
        assert inst.get_tab_color("Summary") == 0x336699
        assert inst.is_col_hidden("Summary", 2) is True
        assert inst.is_col_hidden("Summary", 1) is False
        assert inst.is_row_hidden("Summary", 3) is True
        assert inst.is_row_hidden("Summary", 1) is False

        # Comments, hyperlinks, search integration
        assert inst.get_cell_comment("Summary", 1, 1) == "Check audit trail"
        assert inst.get_cell_hyperlink("Summary", 0, 0) == "https://example.com/report"

        cmt_hits = inst.find_cells("Summary", "*audit*", look_in="comments")
        assert len(cmt_hits) == 1
        assert (cmt_hits[0][1], cmt_hits[0][2]) == (1, 1)

        vis = inst.go_to_special("Summary", "visible", ranges=[(0, 0, 3, 3)])
        assert (3, 0) not in vis  # row 3 hidden
        assert (0, 2) not in vis  # col 2 hidden
        assert (1, 1) in vis

        # Sparse XFD1048576 without OOM
        assert inst.get_cell_value("Summary", MAX_ROWS - 1, MAX_COLS - 1) == "SparseCorner"
        assert inst.allocated_chunk_count("Summary") <= 6

        # Archive cache preserves unknown parts
        parts = inst.archive_part_names()
        assert "xl/customXml/item1.xml" in parts

        # Hidden / row & tab color mutators
        inst.set_row_hidden("Summary", 0, True)
        assert inst.is_row_hidden("Summary", 0) is True
        inst.set_col_hidden("Summary", 0, True)
        assert inst.is_col_hidden("Summary", 0) is True
        inst.set_tab_color("Summary", 0xAABBCC)
        assert inst.get_tab_color("Summary") == 0xAABBCC

    # load_xlsx replaces workbook and resets undo/redo history cleanly
    wb2 = PyWorkbook()
    wb2.set_cell_input("Sheet1", 0, 0, "dirty")
    assert wb2.can_undo() is True
    wb2.load_xlsx(str(xlsx_path))
    assert wb2.can_undo() is False
    assert wb2.can_redo() is False
    assert wb2.sheet_names() == ["Summary", "HiddenTab"]
    assert wb2.get_cell_value("Summary", 2, 0) == 35.0

    # Invalid bytes/paths raise ValueError without mutating existing wb2 on failed load_xlsx
    with pytest.raises(ValueError):
        PyWorkbook.from_xlsx_bytes(b"not-an-xlsx")
    with pytest.raises(ValueError):
        wb2.load_xlsx(str(tmp_path / "does_not_exist.xlsx"))
    assert wb2.sheet_names() == ["Summary", "HiddenTab"]
    assert wb2.get_cell_value("Summary", 2, 0) == 35.0

