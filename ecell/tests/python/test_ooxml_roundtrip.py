from __future__ import annotations

import io
import json
import zipfile

import openpyxl
import pytest

from hms_excel_core import MAX_COLS, MAX_ROWS, PyWorkbook


def test_roundtrip_openpyxl_reads_hms_ecell_xlsx(tmp_path):
    wb = PyWorkbook()
    wb.rename_sheet("Sheet1", "DataSheet")
    wb.set_date_1904(True)

    wb.set_cell_input("DataSheet", 0, 0, "10")
    wb.set_cell_input("DataSheet", 1, 0, "25.5")
    wb.set_cell_input("DataSheet", 2, 0, "=SUM(A1:A2)")
    wb.set_cell_input("DataSheet", 0, 1, "  leading & trailing  ")
    wb.set_cell_input("DataSheet", 1, 1, "Line1\nLine2")
    wb.set_cell_input("DataSheet", 0, 2, "TRUE")
    wb.set_cell_input("DataSheet", 1, 2, "#DIV/0!")
    wb.set_cell_input("DataSheet", 2, 1, '=IF(A1>5,"high","low")')

    rich_patch = json.dumps(
        {
            "font": {
                "name": "Arial",
                "size": 14.0,
                "bold": True,
                "italic": True,
                "underline": "double",
                "strikethrough": True,
                "color_rgb": "#112233",
            },
            "fill": {
                "pattern": "solid",
                "fg_rgb": "#FFEEAA",
            },
            "borders": {
                "left": {"line_style": "continuous", "weight": "thin", "color_rgb": "#00AA00"},
                "right": {"line_style": "dash", "weight": "medium", "color_rgb": "#0000FF"},
                "top": {"line_style": "dot", "weight": "thin", "color_rgb": "#333333"},
                "bottom": {"line_style": "double", "weight": "thick", "color_rgb": "#FF0000"},
            },
            "alignment": {
                "horizontal": "center",
                "vertical": "top",
                "wrap_text": True,
                "indent": 2,
                "text_rotation": 45,
            },
            "num_format": "#,##0.00;[Red](#,##0.00)",
        }
    )
    wb.apply_style_range("DataSheet", 0, 0, 0, 0, rich_patch)
    wb.apply_style_range(
        "DataSheet", 1, 0, 1, 0, json.dumps({"num_format": "0.00%"})
    )

    wb.merge_cells("DataSheet", 0, 3, 0, 4)
    wb.set_cell_input("DataSheet", 0, 3, "MergedHeader")
    wb.set_freeze_panes("DataSheet", 2, 1)
    wb.set_col_width("DataSheet", 1, 140.0)
    wb.set_row_height("DataSheet", 0, 40.0)
    wb.set_row_hidden("DataSheet", 3, True)
    wb.set_col_hidden("DataSheet", 5, True)
    wb.set_tab_color("DataSheet", 0x336699)

    wb.set_cell_input("DataSheet", MAX_ROWS - 1, MAX_COLS - 1, "CornerCell")

    wb.add_sheet("Second")
    wb.set_cell_input("Second", 0, 0, "123")

    out_path = tmp_path / "hms_out.xlsx"
    wb.save_xlsx(str(out_path))
    raw_bytes = wb.save_xlsx_bytes()
    assert isinstance(raw_bytes, bytes)
    assert out_path.read_bytes() == raw_bytes

    # 1) Verify openpyxl reads formulas + styles + metadata cleanly
    ox = openpyxl.load_workbook(out_path, data_only=False)
    assert ox.sheetnames == ["DataSheet", "Second"]
    assert ox.epoch == openpyxl.utils.datetime.CALENDAR_MAC_1904

    ws = ox["DataSheet"]
    assert ws["A1"].value == 10
    assert ws["A2"].value == 25.5
    assert ws["A3"].value == "=SUM(A1:A2)"
    assert ws["B1"].value == "  leading & trailing  "
    assert ws["B2"].value == "Line1\nLine2"
    assert ws["C1"].value is True
    assert ws["C2"].value == "#DIV/0!"
    assert ws["B3"].value == '=IF(A1>5,"high","low")'
    assert ws.cell(row=MAX_ROWS, column=MAX_COLS).value == "CornerCell"

    assert ws["A1"].number_format == "#,##0.00;[Red](#,##0.00)"
    assert ws["A2"].number_format == "0.00%"
    assert ws["A1"].font.name == "Arial"
    assert ws["A1"].font.size == 14
    assert ws["A1"].font.bold is True
    assert ws["A1"].font.italic is True
    assert ws["A1"].font.underline == "double"
    assert ws["A1"].font.strike is True
    assert ws["A1"].font.color.rgb == "00112233" or ws["A1"].font.color.rgb == "FF112233"
    assert ws["A1"].fill.fill_type == "solid"
    assert ws["A1"].fill.start_color.rgb == "00FFEEAA" or ws["A1"].fill.start_color.rgb == "FFFFEEAA"
    assert ws["A1"].border.left.style == "thin"
    assert ws["A1"].border.right.style == "mediumDashed"
    assert ws["A1"].border.top.style == "dotted"
    assert ws["A1"].border.bottom.style == "double"
    assert ws["A1"].alignment.horizontal == "center"
    assert ws["A1"].alignment.vertical == "top"
    assert ws["A1"].alignment.wrap_text is True
    assert ws["A1"].alignment.indent == 2
    assert ws["A1"].alignment.text_rotation == 45

    assert str(ws.merged_cells) == "D1:E1"
    assert ws.freeze_panes == "B3"
    assert ws.column_dimensions["B"].width == pytest.approx(20.0)
    assert ws.column_dimensions["F"].hidden is True
    assert ws.row_dimensions[1].height == pytest.approx(30.0)
    assert ws.row_dimensions[4].hidden is True
    assert ws.sheet_properties.tabColor.rgb in ("FF336699", "00336699")

    # 2) Verify openpyxl data_only=True sees cached formula values
    ox_vals = openpyxl.load_workbook(out_path, data_only=True)
    assert ox_vals["DataSheet"]["A3"].value == 35.5
    assert ox_vals["DataSheet"]["B3"].value == "high"

    # 3) Verify HMS-ECELL re-reads its own written output cleanly
    wb_rt = PyWorkbook.from_xlsx(str(out_path))
    assert wb_rt.sheet_names() == ["DataSheet", "Second"]
    assert wb_rt.get_date_1904() is True
    assert wb_rt.get_cell_value("DataSheet", 2, 0) == 35.5
    assert wb_rt.get_cell_formula("DataSheet", 2, 0) == "=SUM(A1:A2)"
    assert wb_rt.get_cell_value("DataSheet", 0, 1) == "  leading & trailing  "
    assert wb_rt.get_cell_value("DataSheet", MAX_ROWS - 1, MAX_COLS - 1) == "CornerCell"
    assert wb_rt.allocated_chunk_count("DataSheet") <= 6
    assert wb_rt.get_freeze_panes("DataSheet") == (2, 1)
    assert wb_rt.merged_ranges("DataSheet") == [(0, 3, 0, 4)]
    assert wb_rt.get_col_width("DataSheet", 1) == pytest.approx(140.0)
    assert wb_rt.get_row_height("DataSheet", 0) == pytest.approx(40.0)
    assert wb_rt.is_row_hidden("DataSheet", 3) is True
    assert wb_rt.is_col_hidden("DataSheet", 5) is True
    assert wb_rt.get_tab_color("DataSheet") == 0x336699


def test_xlsm_and_unknown_part_passthrough_preserves_vbaproject_and_custom_xml(tmp_path):
    vba_payload = b"\xD0\xCF\x11\xE0FAKE_VBA_BIN_12345"
    chart_payload = b"<chartSpace><title>KeepChart</title></chartSpace>"
    drawing_payload = b"<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"/>"
    custom_payload = b"<root><node>KeepCustomXml</node></root>"
    core_payload = b"<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\"/>"

    content_types = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        b'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        b'<Default Extension="xml" ContentType="application/xml"/>'
        b'<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
        b'<Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>'
        b'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        b'<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        b'<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>'
        b'<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
        b'<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>'
        b'<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        b"</Types>"
    )
    root_rels = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        b'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        b"</Relationships>"
    )
    workbook_xml = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        b'<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>'
        b'<definedNames><definedName name="MyRate">0.25</definedName></definedNames>'
        b'<calcPr calcId="191029" calcMode="manual"/>'
        b"</workbook>"
    )
    wb_rels = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        b'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        b'<Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>'
        b"</Relationships>"
    )
    sheet1_xml = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<sheetData><row r="1"><c r="A1"><v>5</v></c></row></sheetData>'
        b"</worksheet>"
    )
    styles_xml = b'<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>'

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml)
        zf.writestr("xl/vbaProject.bin", vba_payload)
        zf.writestr("xl/charts/chart1.xml", chart_payload)
        zf.writestr("xl/drawings/drawing1.xml", drawing_payload)
        zf.writestr("customXml/item1.xml", custom_payload)
        zf.writestr("docProps/core.xml", core_payload)
        zf.writestr("xl/calcChain.xml", b"<calcChain/>")

    wb = PyWorkbook.from_xlsx_bytes(buf.getvalue())
    assert wb.get_calc_mode() == "manual"
    wb.set_cell_input("Sheet1", 0, 0, "42")

    out_xlsm = tmp_path / "saved.xlsm"
    wb.save_xlsx(str(out_xlsm))

    with zipfile.ZipFile(out_xlsm, "r") as zout:
        names = zout.namelist()
        assert len(names) == len(set(names))
        assert "xl/calcChain.xml" not in names
        assert zout.read("xl/vbaProject.bin") == vba_payload
        assert zout.read("xl/charts/chart1.xml") == chart_payload
        assert zout.read("xl/drawings/drawing1.xml") == drawing_payload
        assert zout.read("customXml/item1.xml") == custom_payload
        assert zout.read("docProps/core.xml") == core_payload

        ct_text = zout.read("[Content_Types].xml").decode("utf-8")
        assert "application/vnd.ms-excel.sheet.macroEnabled.main+xml" in ct_text
        assert "calcChain" not in ct_text

        wb_text = zout.read("xl/workbook.xml").decode("utf-8")
        assert "MyRate" in wb_text
        assert 'calcMode="manual"' in wb_text

    wb_re = PyWorkbook.from_xlsx(str(out_xlsm))
    assert wb_re.get_cell_value("Sheet1", 0, 0) == 42.0
    assert wb_re.get_calc_mode() == "manual"
