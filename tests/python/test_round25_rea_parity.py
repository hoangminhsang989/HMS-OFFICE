"""Round 25 REA parity test suite across all 8 HMS-ESUITE + HMS-ECELL apps."""
from __future__ import annotations

import base64
import io
import zipfile
from pathlib import Path

from PySide6.QtGui import QColor, QImage
import pytest


def test_r25_ecell_doc_properties_and_custom_xml(tmp_path: Path) -> None:
    import hms_excel_core

    wb = hms_excel_core.PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "Metric")
    wb.set_cell_input("Sheet1", 0, 1, "Value")
    wb.set_cell_input("Sheet1", 1, 0, "Revenue")
    wb.set_cell_input("Sheet1", 1, 1, "12500.5")
    wb.set_document_property("title", "HMS Q4 Financial Plan")
    wb.set_document_property("subject", "Quarterly Forecast")
    wb.set_document_property("creator", "HMS Engineering")
    wb.set_document_property("keywords", "excel,ooxml,r25")
    wb.set_document_property("description", "Round 25 REA parity workbook")
    wb.set_document_property("category", "Finance")
    wb.set_document_property("company", "HMS Corp")
    wb.set_document_property("manager", "Lead Architect")
    wb.set_custom_property("Project", "HMS-ECELL-R25")
    wb.set_custom_property("Revision", 25)
    wb.set_custom_property("BudgetUSD", 12500.5)
    wb.set_custom_property("Approved", True)

    out_xlsx = tmp_path / "r25_props.xlsx"
    wb.save_xlsx(str(out_xlsx))

    with zipfile.ZipFile(out_xlsx) as zf:
        names = set(zf.namelist())
        assert {"docProps/core.xml", "docProps/app.xml", "docProps/custom.xml", "xl/theme/theme1.xml"} <= names
        custom_xml = zf.read("docProps/custom.xml").decode("utf-8")
        assert 'name="Project"><vt:lpwstr>HMS-ECELL-R25</vt:lpwstr>' in custom_xml
        assert 'name="Revision"><vt:i4>25</vt:i4>' in custom_xml
        assert 'name="BudgetUSD"><vt:r8>12500.5</vt:r8>' in custom_xml
        assert 'name="Approved"><vt:bool>true</vt:bool>' in custom_xml

    wb2 = hms_excel_core.PyWorkbook.from_xlsx(str(out_xlsx))
    dp = wb2.get_document_properties()
    cp = wb2.get_custom_properties()
    assert dp["title"] == "HMS Q4 Financial Plan"
    assert dp["company"] == "HMS Corp"
    assert dp["manager"] == "Lead Architect"
    assert cp == {"Project": "HMS-ECELL-R25", "Revision": 25, "BudgetUSD": 12500.5, "Approved": True}
    assert wb2.delete_custom_property("Revision") is True
    assert "Revision" not in wb2.get_custom_properties()


def test_r25_epdf_xfdf_initial_view_header_footer_and_pdfua(qtbot, tmp_path: Path) -> None:
    from hms_office.epdf.app import EPdfMainWindow

    win = EPdfMainWindow()
    qtbot.addWidget(win)
    try:
        win.engine.new_blank("HMS PDF Round 25 Cover", ["Cover body line"])
        win.engine.insert_blank_page(1)
        win.engine._doc[1].insert_text((72, 120), "HMS PDF Round 25 Page Two", fontsize=14)
        win.engine.add_form_field(0, (72, 180, 280, 204), "full_name", field_type="text", value="Initial Name")
        win.engine.add_form_field(0, (72, 220, 92, 240), "approved", field_type="checkbox", value=False)
        win.engine.add_bookmark("Cover", 0)

        xfdf_out = tmp_path / "form.xfdf"
        exp = win.export_form_data_xfdf(xfdf_out)
        assert exp["field_count"] == 2
        assert "Initial Name" in xfdf_out.read_text(encoding="utf-8")

        xfdf_in = tmp_path / "filled.xfdf"
        xfdf_in.write_text(
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            '<xfdf xmlns="http://ns.adobe.com/xfdf/"><fields>'
            '<field name="full_name"><value>Nguyen Van B</value></field>'
            '<field name="approved"><value>true</value></field>'
            "</fields></xfdf>",
            encoding="utf-8",
        )
        imp = win.import_form_data_xfdf(xfdf_in)
        assert imp["updated_count"] == 2
        flds = {f["name"]: f["value"] for f in win.engine.list_form_fields()}
        assert flds["full_name"] == "Nguyen Van B"

        iv = win.set_initial_view(page_mode="UseOutlines", page_layout="TwoPageRight", display_doc_title=True, fit_window=True)
        assert iv["page_mode"] == "UseOutlines"
        assert iv["page_layout"] == "TwoPageRight"
        assert iv["display_doc_title"] is True
        assert iv["fit_window"] is True

        hf = win.stamp_dynamic_header_footer(
            header_left="HMS Spec",
            header_right="&[Date]",
            footer_center="Page &[Page] of &[Pages]",
        )
        assert hf["pages_stamped"] == 2
        assert "Page 2 of 2" in win.engine._doc[1].get_text("text").replace("\xa0", " ")

        ua = win.set_accessibility_metadata(lang="vi-VN", title="HMS R25 Accessible PDF", marked=True, display_doc_title=True)
        assert ua["passed"] is True
        assert ua["score"] == 100
        assert ua["lang"] == "vi-VN"

        saved_pdf = tmp_path / "r25_saved.pdf"
        win.engine.save(saved_pdf)
        win.engine.open(saved_pdf)
        assert win.get_initial_view()["page_mode"] == "UseOutlines"
        assert win.audit_accessibility_pdfua()["passed"] is True
    finally:
        win.set_dirty(False)
        win.engine.modified = False
        win.close()


def test_r25_werd_emphasis_char_border_rtl_pageref_and_tbl_look(qtbot, tmp_path: Path) -> None:
    from PySide6.QtGui import QTextCursor
    from hms_office.werd.app import WerdMainWindow

    win = WerdMainWindow()
    qtbot.addWidget(win)
    try:
        win.editor.clear()
        cur = win.editor.textCursor()
        cur.insertText("Emphasized Bordered Text")
        win.editor.setTextCursor(cur)
        win.set_paragraph_bookmark("sec_intro")
        em_res = win.set_run_emphasis_and_border(emphasis_mark="dot", border_color="#1F4E79", border_style="single", border_sz=6)
        assert em_res["emphasis_mark"] == "dot"
        assert em_res["char_border_color"] == "#1F4E79"
        assert win.set_run_rtl(True) is True

        cur = win.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        cur.insertBlock()
        cur.insertText("See page ")
        win.editor.setTextCursor(cur)
        pr = win.insert_pageref_field("sec_intro", "1")
        assert pr["pageref_target"] == "sec_intro"

        cur = win.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        cur.insertBlock()
        tbl = cur.insertTable(2, 2)
        tbl.cellAt(0, 0).firstCursorPosition().insertText("Item")
        tbl.cellAt(0, 1).firstCursorPosition().insertText("Score")
        tbl.cellAt(1, 0).firstCursorPosition().insertText("Alpha")
        tbl.cellAt(1, 1).firstCursorPosition().insertText("98")
        win.editor.setTextCursor(tbl.cellAt(0, 0).firstCursorPosition())
        lk = win.set_table_look_flags(header_row=True, last_row=True, first_column=True, last_column=True, banded_rows=True, banded_columns=True)
        assert all(lk.values())

        out_docx = tmp_path / "r25_werd.docx"
        win.on_save_file(out_docx)
        with zipfile.ZipFile(out_docx) as zf:
            dxml = zf.read("word/document.xml").decode("utf-8")
            assert '<w:em w:val="dot"/>' in dxml
            assert '<w:bdr w:val="single" w:sz="6" w:space="0" w:color="1F4E79"/>' in dxml
            assert "<w:rtl/>" in dxml
            assert "PAGEREF sec_intro" in dxml
            assert 'w:firstRow="1" w:lastRow="1" w:firstColumn="1" w:lastColumn="1" w:noHBand="0" w:noVBand="0"' in dxml

        win2 = WerdMainWindow()
        qtbot.addWidget(win2)
        try:
            win2.on_load_file(out_docx)
            m = win2.to_document_model()
            p0 = m["blocks"][0]
            assert p0["runs"][0]["emphasis_mark"] == "dot"
            assert p0["runs"][0]["char_border_color"] == "#1F4E79"
            assert p0["runs"][0]["rtl"] is True
            p1 = m["blocks"][1]
            assert any(r.get("pageref_target") == "sec_intro" for r in p1["runs"])
            t0 = next(b for b in m["blocks"] if b.get("kind") == "table")
            assert t0["last_row"] is True and t0["first_column"] is True and t0["banded_columns"] is True
        finally:
            win2.set_dirty(False)
            win2.close()
    finally:
        win.set_dirty(False)
        win.close()


def test_r25_ppoint_embedded_chart_xlsx_gap_overlap_hover_and_notes_master(qtbot, tmp_path: Path) -> None:
    from hms_office.ppoint.app import PPointMainWindow

    win = PPointMainWindow()
    qtbot.addWidget(win)
    try:
        win.on_new_template("blank")
        sl = win._deck["slides"][0]
        sl["notes"] = "Slide 1 speaker notes for NotesMaster"
        el_h1 = {"id": "h1", "kind": "roundRect", "x_pt": 40.0, "y_pt": 30.0, "w_pt": 200.0, "h_pt": 50.0, "text": "Hover Next", "fill_color": "#C43E1C", "text_color": "#FFFFFF"}
        el_h2 = {"id": "h2", "kind": "roundRect", "x_pt": 260.0, "y_pt": 30.0, "w_pt": 200.0, "h_pt": 50.0, "text": "Hover Portal", "fill_color": "#2B579A", "text_color": "#FFFFFF"}
        el_ch = {
            "id": "ch1",
            "kind": "chart",
            "x_pt": 40.0,
            "y_pt": 110.0,
            "w_pt": 520.0,
            "h_pt": 320.0,
            "chart": {
                "chart_type": "bar",
                "title": "Q1-Q2 Revenue",
                "categories": ["Q1", "Q2"],
                "series": [
                    {"name": "Actual", "values": [120.0, 180.0], "color": "#C43E1C"},
                    {"name": "Target", "values": [110.0, 170.0], "color": "#2B579A"},
                ],
            },
        }
        sl["elements"] = [el_h1, el_h2, el_ch]
        win._deck["slides"].append({"bg_color": "#FFFFFF", "elements": [{"id": "s2", "kind": "textbox", "x_pt": 60.0, "y_pt": 60.0, "w_pt": 300.0, "h_pt": 60.0, "text": "Slide 2"}]})

        r1 = win.set_shape_hover_action("nextslide", element=el_h1)
        r2 = win.set_shape_hover_action("https://hms.pro.vn", tooltip="Open HMS Portal", element=el_h2)
        bg = win.set_chart_bar_geometry(gap_width=80, overlap=25, element=el_ch)
        grid = win.get_chart_embedded_table(element=el_ch)
        assert r1["hover_action"] == "nextslide"
        assert r2["hover_tooltip"] == "Open HMS Portal"
        assert bg == {"gap_width": 80, "overlap": 25}
        assert grid == [["Category", "Actual", "Target"], ["Q1", 120.0, 110.0], ["Q2", 180.0, 170.0]]

        out_pptx = tmp_path / "r25_ppt.pptx"
        win.on_save_file(out_pptx)
        with zipfile.ZipFile(out_pptx) as zf:
            names = set(zf.namelist())
            assert "ppt/charts/_rels/chart1.xml.rels" in names
            assert "ppt/embeddings/Microsoft_Excel_Worksheet.xlsx" in names
            assert "ppt/notesMasters/notesMaster1.xml" in names
            assert "ppt/notesMasters/_rels/notesMaster1.xml.rels" in names
            with zipfile.ZipFile(io.BytesIO(zf.read("ppt/embeddings/Microsoft_Excel_Worksheet.xlsx"))) as ezf:
                s1_xml = ezf.read("xl/worksheets/sheet1.xml").decode("utf-8")
                assert "Actual" in s1_xml and "120" in s1_xml and "180" in s1_xml

        win2 = PPointMainWindow()
        qtbot.addWidget(win2)
        try:
            win2.on_load_file(out_pptx)
            els = win2._deck["slides"][0]["elements"]
            assert els[0]["hover_action"] == "nextslide"
            assert els[1]["hover_action"] == "https://hms.pro.vn"
            assert els[1]["hover_tooltip"] == "Open HMS Portal"
            assert els[2]["chart"]["gap_width"] == 80
            assert els[2]["chart"]["overlap"] == 25
        finally:
            win2.set_dirty(False)
            win2.close()
    finally:
        win.set_dirty(False)
        win.close()


def test_r25_publi_master_pages_style_cascade_and_image_crop(qtbot, tmp_path: Path) -> None:
    from hms_office.publi.app import PubliMainWindow

    win = PubliMainWindow()
    qtbot.addWidget(win)
    try:
        mp = win.add_master_page("A-Chapter Master", master_id="master_a")
        win.add_master_page_frame("master_a", {"kind": "text", "x_mm": 12.0, "y_mm": 6.0, "w_mm": 180.0, "h_mm": 10.0, "text": "HMS Quarterly • Page {{PAGE}}", "font_size_pt": 9.0, "text_color": "#077568"})
        assert win.assign_master_page("master_a", page_idx=0) == "master_a"
        assert len(win.list_master_pages()) == 1

        st = win.define_text_style("Headline", font_family="Georgia", font_size_pt=20.0, color="#0F172A", bold=True)
        assert st["name"] == "Headline"
        fr0 = {"id": "txt_r25", "kind": "text", "x_mm": 18.0, "y_mm": 24.0, "w_mm": 150.0, "h_mm": 30.0, "text": "HMS Publisher Headline"}
        win._pub_doc["pages"][0].setdefault("frames", []).append(fr0)
        assert win.apply_text_style("Headline", frame=fr0) is True
        assert fr0["font_family"] == "Georgia" and fr0["font_size_pt"] == 20.0
        cascaded = win.update_text_style_cascade("Headline", font_size_pt=24.0, color="#077568")
        assert cascaded >= 1
        assert fr0["font_size_pt"] == 24.0 and fr0["text_color"] == "#077568"

        # Non-destructive image crop + round-trip
        img = QImage(40, 40, QImage.Format.Format_ARGB32)
        img.fill(QColor("#077568"))
        buf_img = tmp_path / "sample.png"
        img.save(str(buf_img))
        win._pub_doc.setdefault("media", {})["sample.png"] = base64.b64encode(buf_img.read_bytes()).decode("ascii")
        img_fr = {"id": "im1", "kind": "image", "x_mm": 20.0, "y_mm": 80.0, "w_mm": 60.0, "h_mm": 40.0, "image_name": "sample.png"}
        win._pub_doc["pages"][0]["frames"].append(img_fr)
        cr = win.set_frame_image_crop(0.1, 0.05, 0.15, 0.1, frame=img_fr)
        assert cr == {"crop_left": 0.1, "crop_top": 0.05, "crop_right": 0.15, "crop_bottom": 0.1}

        out_hpub = tmp_path / "r25_pub.hpub"
        win.on_save_file(out_hpub)
        win2 = PubliMainWindow()
        qtbot.addWidget(win2)
        try:
            win2.on_load_file(out_hpub)
            assert win2._pub_doc["pages"][0]["master_page_id"] == "master_a"
            assert len(win2.list_master_pages()) == 1
            assert len(win2.list_text_styles()) == 1
            loaded_img = next(f for f in win2._pub_doc["pages"][0]["frames"] if f.get("id") == "im1")
            assert loaded_img["crop_left"] == pytest.approx(0.1)
        finally:
            win2.set_dirty(False)
            win2.close()
    finally:
        win.set_dirty(False)
        win.close()


def test_r25_axess_calculated_cols_input_masks_lookups_and_grouped_report(qtbot) -> None:
    from hms_office.axess.app import AxessMainWindow

    win = AxessMainWindow()
    qtbot.addWidget(win)
    try:
        win.db.execute_sql("CREATE TABLE r25_depts (id INTEGER PRIMARY KEY, dept_name TEXT)")
        win.db.execute_sql("INSERT INTO r25_depts(id, dept_name) VALUES (1, 'Engineering'), (2, 'Sales')")
        win.db.execute_sql("CREATE TABLE r25_orders (id INTEGER PRIMARY KEY, dept_id INTEGER, qty REAL, unit_price REAL, phone TEXT)")
        win.db.execute_sql("INSERT INTO r25_orders(id, dept_id, qty, unit_price, phone) VALUES (1, 1, 3, 100.0, '0901234567'), (2, 1, 2, 150.0, '0912345678'), (3, 2, 5, 80.0, '0987654321')")

        calc = win.add_calculated_column("r25_orders", "line_total", "qty * unit_price", col_type="REAL")
        assert calc["column"] == "line_total"
        _, rows = win.db.execute_sql("SELECT id, line_total FROM r25_orders ORDER BY id")
        assert [float(r[1]) for r in rows] == [300.0, 300.0, 400.0]

        win.set_field_input_mask("r25_orders", "phone", "(000) 000-0000")
        assert len(win.list_input_masks("r25_orders")) == 1
        assert win.apply_input_mask("(000) 000-0000", "0901234567") == "(090) 123-4567"
        assert win.validate_input_mask("(000) 000-0000", "(090) 123-4567") is True
        assert win.validate_input_mask("(000) 000-0000", "abc") is False

        win.set_lookup_field("r25_orders", "dept_id", "table", "r25_depts", bound_col="id", display_col="dept_name")
        assert win.resolve_lookup_display("r25_orders", "dept_id", 1) == "Engineering"
        win.set_lookup_field("r25_orders", "status_code", "value_list", "1:Open;2:Closed")
        assert win.resolve_lookup_display("r25_orders", "status_code", 2) == "Closed"

        rep = win.generate_grouped_report("r25_orders", "dept_id", "line_total", title="Orders by Dept")
        assert rep["grand_count"] == 3
        assert rep["grand_total"] == pytest.approx(1000.0)
        assert [g["running_sum"] for g in rep["groups"]] == [600.0, 1000.0]
        assert "Grand Total" in rep["html"]
    finally:
        win.set_dirty(False)
        win.close()


def test_r25_outlok_meeting_rsvp_free_busy_voting_and_view_formatting(qtbot, tmp_path: Path) -> None:
    from hms_office.outlok.app import OutlokMainWindow

    win = OutlokMainWindow(db_path=tmp_path / "r25_mail.db")
    qtbot.addWidget(win)
    try:
        mtg = win.create_meeting_invite(
            "Sprint R25 Review",
            "lead@hms.local",
            "2026-12-10T09:00",
            "2026-12-10T10:00",
            location="Room A",
            attendees=["alice@hms.local", "bob@hms.local", "carol@hms.local"],
        )
        mid = mtg["meeting_id"]
        win.respond_meeting_rsvp(mid, "alice@hms.local", "accepted", comment="On time")
        win.respond_meeting_rsvp(mid, "bob@hms.local", "declined", comment="Travel")
        summ = win.get_meeting_attendance_summary(mid)
        assert summ["counts"] == {"accepted": 1, "tentative": 0, "declined": 1, "pending": 1}

        conflicts = win.check_free_busy_conflicts("2026-12-10T09:30", "2026-12-10T10:30")
        assert any(c["event_id"] == mid for c in conflicts)
        assert win.check_free_busy_conflicts("2026-12-10T10:00", "2026-12-10T11:00") == []

        msg_id = win.store.add_message(
            folder="Inbox",
            sender="ceo@hms.local",
            recipients="team@hms.local",
            subject="[URGENT] Approve Q4 Budget",
            body="Please vote",
        )
        win.set_voting_options(msg_id, ["Approve", "Reject", "Abstain"])
        win.cast_voting_response(msg_id, "alice@hms.local", "Approve")
        win.cast_voting_response(msg_id, "bob@hms.local", "Approve")
        win.cast_voting_response(msg_id, "carol@hms.local", "Reject")
        tally = win.tally_voting_responses(msg_id)
        assert tally["tally"] == {"Approve": 2, "Reject": 1, "Abstain": 0}
        assert tally["total_votes"] == 3

        win.add_view_formatting_rule("Urgent Highlight", "subject", "URGENT", font_color="#DC2626", bold=True, italic=False)
        style = win.evaluate_message_style({"subject": "[URGENT] Approve Q4 Budget", "sender": "ceo@hms.local"})
        assert style["matched_rule"] == "Urgent Highlight"
        assert style["font_color"] == "#DC2626"
        assert style["bold"] is True
    finally:
        win.set_dirty(False)
        win.close()


def test_r25_onote_audio_bookmarks_linked_sources_and_quick_notes(qtbot, tmp_path: Path) -> None:
    from hms_office.onote.app import ONoteMainWindow

    win = ONoteMainWindow()
    qtbot.addWidget(win)
    try:
        bm = win.add_audio_bookmark("Key Decision", 145.5, transcript="Ship embedded chart workbook in R25", audio_path="sync.wav")
        assert bm["timestamp_sec"] == 145.5
        assert len(win.list_audio_bookmarks()) == 1
        hits = win.search_audio_transcripts("embedded chart")
        assert len(hits) == 1 and hits[0]["bookmark"]["label"] == "Key Decision"

        src = win.add_linked_source("https://hms.pro.vn/spec/r25", app_name="HMS-EDOC", title="R25 Spec", excerpt="Section 3.2")
        assert src["app_name"] == "HMS-EDOC"
        assert len(win.list_linked_sources()) == 1

        qn = win.add_quick_note("Follow up", "Check COM verification logs", color="#FEF3C7", pinned=True)
        assert qn["pinned"] is True
        assert len(win.list_quick_notes()) == 1

        out_hnote = tmp_path / "r25_note.hnote"
        win.on_save_file(out_hnote)
        win2 = ONoteMainWindow()
        qtbot.addWidget(win2)
        try:
            win2.on_load_file(out_hnote)
            assert len(win2.list_audio_bookmarks()) == 1
            assert len(win2.list_linked_sources()) == 1
            assert len(win2.list_quick_notes()) == 1
            assert win2.delete_quick_note(qn["id"]) is True
            assert len(win2.list_quick_notes()) == 0
        finally:
            win2.set_dirty(False)
            win2.close()
    finally:
        win.set_dirty(False)
        win.close()
