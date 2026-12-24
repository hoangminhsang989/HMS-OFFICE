"""Round 26 REA Office 16 & Pro PDF Parity Tests across all 8 HMS-ESUITE / HMS-ECELL apps."""
from __future__ import annotations

import math
import zipfile
from pathlib import Path

import fitz
import hms_excel_core
from PySide6.QtGui import QTextCursor

from hms_office.axess.app import AxessMainWindow
from hms_office.epdf.app import EPdfMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def test_r26_ecell_sheet_view_zoom_formulas_zeros_and_rich_text_roundtrip(tmp_path: Path) -> None:
    xlsx = tmp_path / "r26_ecell.xlsx"
    wb = hms_excel_core.PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "Metric")
    wb.set_cell_input("Sheet1", 1, 1, "0")
    wb.set_cell_input("Sheet1", 2, 1, "=B2+42")
    wb.set_cell_rich_text(
        "Sheet1",
        1,
        0,
        [
            {"text": "HMS ", "bold": True},
            {"text": "Bold ", "bold": True, "font_name": "Calibri", "font_size": 11.0},
            {"text": "Italic ", "italic": True, "underline": True},
            {"text": "Red", "strike": True, "font_size": 14.0, "color": "#FF0000"},
        ],
    )
    wb.set_sheet_view_options(
        "Sheet1",
        show_formulas=True,
        show_zeros=False,
        view_mode="pageBreakPreview",
        zoom_scale=60,
        zoom_scale_normal=125,
        zoom_scale_page_layout=90,
        zoom_scale_page_break=60,
    )
    wb.save_xlsx(str(xlsx))

    with zipfile.ZipFile(xlsx) as zf:
        s1 = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        ss = zf.read("xl/sharedStrings.xml").decode("utf-8")
    assert 'showFormulas="1"' in s1
    assert 'showZeros="0"' in s1
    assert 'view="pageBreakPreview"' in s1
    assert 'zoomScale="60"' in s1
    assert 'zoomScaleNormal="125"' in s1
    assert "<r><rPr><b/>" in ss
    assert 'rgb="FFFF0000"' in ss

    wb2 = hms_excel_core.PyWorkbook.from_xlsx(str(xlsx))
    opts = wb2.get_sheet_view_options("Sheet1")
    assert opts["show_formulas"] is True
    assert opts["show_zeros"] is False
    assert opts["view_mode"] == "pageBreakPreview"
    assert opts["zoom_scale"] == 60
    assert opts["zoom_scale_normal"] == 125
    runs = wb2.get_cell_rich_text("Sheet1", 1, 0)
    assert runs is not None and len(runs) == 4
    assert runs[0]["bold"] is True
    assert runs[2]["italic"] is True and runs[2]["underline"] is True
    assert runs[3]["color"] == "FFFF0000" and abs(runs[3]["font_size"] - 14.0) < 0.01


def test_r26_werd_threaded_comments_unequal_cols_tbl_desc_and_doc_fields(qtbot, tmp_path: Path) -> None:
    docx = tmp_path / "r26_werd.docx"
    w = WerdMainWindow()
    qtbot.addWidget(w)
    try:
        w.editor.clear()
        w._doc_props["doc_author"] = "HMS Architect"
        w._doc_props["doc_title"] = "Round 26 Spec"
        cur = w.editor.textCursor()
        cur.insertText("Commented paragraph. Words: ")
        w.editor.setTextCursor(cur)
        w.insert_document_field("NUMWORDS", "10")
        cur = w.editor.textCursor()
        cur.insertText(" | Author: ")
        w.editor.setTextCursor(cur)
        w.insert_document_field("AUTHOR")
        c0 = w.add_threaded_comment("Initial review comment", author="HMS Architect", block_index=0)
        c1 = w.add_threaded_comment("Addressed in R26", author="HMS QA", parent_comment_id=c0["id"])
        res_th = w.resolve_comment_thread(c0["id"], done=True)
        assert res_th["updated_count"] == 2
        assert c1["parent_para_id"] == c0["para_id"]

        w.set_section_unequal_columns([3600, 5040], space_twips=720, line_between=True)
        cur = w.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        cur.insertBlock()
        tbl = cur.insertTable(2, 2)
        tbl.cellAt(0, 0).firstCursorPosition().insertText("Dept")
        tbl.cellAt(0, 1).firstCursorPosition().insertText("USD")
        tbl.cellAt(1, 0).firstCursorPosition().insertText("Eng")
        tbl.cellAt(1, 1).firstCursorPosition().insertText("25000")
        w.editor.setTextCursor(tbl.cellAt(0, 0).firstCursorPosition())
        w.set_table_accessibility_meta("Q4 Revenue Table", "Summarizes Q4 actual vs target revenue")
        w.on_save_file(docx)
    finally:
        w.set_dirty(False)

    with zipfile.ZipFile(docx) as zf:
        names = set(zf.namelist())
        assert "word/commentsExtended.xml" in names
        assert "word/people.xml" in names
        cex = zf.read("word/commentsExtended.xml").decode("utf-8")
        assert 'w15:done="1"' in cex
        assert f'w15:paraIdParent="{c0["para_id"]}"' in cex
        dxml = zf.read("word/document.xml").decode("utf-8")
        assert 'w:tblDescription w:val="Summarizes Q4 actual vs target revenue"' in dxml
        assert 'w:equalWidth="0"' in dxml
        assert "NUMWORDS" in dxml and "AUTHOR" in dxml

    w2 = WerdMainWindow()
    qtbot.addWidget(w2)
    try:
        w2.on_load_file(docx)
        assert w2._page_setup["column_widths_twips"] == [3600, 5040]
        assert len(w2._comments) == 2
        assert w2._comments[0]["done"] is True
        assert w2._comments[1]["parent_para_id"] == c0["para_id"]
    finally:
        w2.set_dirty(False)


def test_r26_ppoint_axis_scale_pie_explosion_exact_emb_and_handout_master(qtbot, tmp_path: Path) -> None:
    pptx = tmp_path / "r26_ppoint.pptx"
    w = PPointMainWindow()
    qtbot.addWidget(w)
    try:
        w.on_new_template("blank")
        sl = w._deck["slides"][0]
        sl["notes"] = "Slide notes alongside HandoutMaster"
        el_bar = {
            "id": "bar1",
            "kind": "chart",
            "x_pt": 40.0,
            "y_pt": 40.0,
            "w_pt": 420.0,
            "h_pt": 280.0,
            "chart": {
                "chart_type": "bar",
                "title": "Scaled Bar",
                "categories": ["Q1", "Q2"],
                "series": [{"name": "Actual", "values": [120.0, 240.0], "color": "#C43E1C"}],
            },
        }
        el_pie = {
            "id": "pie1",
            "kind": "chart",
            "x_pt": 490.0,
            "y_pt": 40.0,
            "w_pt": 410.0,
            "h_pt": 280.0,
            "chart": {
                "chart_type": "pie",
                "title": "Exploded Pie",
                "categories": ["Pro", "Team", "Enterprise"],
                "series": [{"name": "Share", "values": [55.0, 30.0, 15.0], "color": "#2B579A"}],
            },
        }
        sl["elements"] = [el_bar, el_pie]
        w.set_chart_axis_scale(val_min=0.0, val_max=300.0, val_major_unit=50.0, val_num_fmt="#,##0", element=el_bar)
        w.set_pie_explosion(18, element=el_pie)
        hm = w.set_handout_master_header_footer(header="HMS Handout Header", footer="HMS Handout Footer", date="2026-12-05")
        assert hm["header"] == "HMS Handout Header"
        w.on_save_file(pptx)
    finally:
        w.set_dirty(False)

    with zipfile.ZipFile(pptx) as zf:
        names = set(zf.namelist())
        assert "ppt/embeddings/Microsoft_Excel_Worksheet.xlsx" in names
        assert "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx" in names
        assert "ppt/handoutMasters/handoutMaster1.xml" in names
        assert "ppt/theme/theme2.xml" in names
        assert "ppt/theme/theme3.xml" in names
        assert "../theme/theme3.xml" in zf.read("ppt/handoutMasters/_rels/handoutMaster1.xml.rels").decode("utf-8")

    w2 = PPointMainWindow()
    qtbot.addWidget(w2)
    try:
        w2.on_load_file(pptx)
        assert w2.get_handout_master_header_footer()["header"] == "HMS Handout Header"
        assert w2._deck["slides"][0]["elements"][0]["chart"]["val_max"] == 300.0
        assert w2._deck["slides"][0]["elements"][0]["chart"]["val_major_unit"] == 50.0
        assert w2._deck["slides"][0]["elements"][0]["chart"]["val_num_fmt"] == "#,##0"
        assert w2._deck["slides"][0]["elements"][1]["chart"]["pie_explosion"] == 18
    finally:
        w2.set_dirty(False)


def test_r26_epdf_measurements_dynamic_stamp_tiled_watermark_poster_and_grayscale(qtbot, tmp_path: Path) -> None:
    w = EPdfMainWindow()
    qtbot.addWidget(w)
    try:
        w.engine.new_blank("HMS-EPDF Round 26 Floorplan", ["Blueprint & Approval Check"])
        sc = w.set_page_measurement_scale(0, units_per_pt=0.5, unit_label="mm", scale_label="1:20")
        assert sc["unit_label"] == "mm"
        dm = w.add_distance_measurement(0, (100.0, 200.0), (300.0, 200.0))
        assert abs(dm["distance_value"] - 100.0) < 0.01
        am = w.add_area_measurement(0, [(100.0, 260.0), (200.0, 260.0), (200.0, 360.0), (100.0, 360.0)])
        assert abs(am["area_value"] - 2500.0) < 0.01
        assert len(w.list_measurements(0)) == 2
        st = w.add_dynamic_stamp(0, (360.0, 120.0, 540.0, 160.0), stamp_type="APPROVED", author="QA Lead", timestamp="2026-12-05 07:00")
        assert st["stamp_type"] == "APPROVED"
        wm = w.apply_tiled_diagonal_watermark("CONFIDENTIAL HMS-R26")
        assert wm["tiles_drawn"] >= 6

        poster_pdf = tmp_path / "poster_2x2.pdf"
        pr = w.export_poster_tiles_pdf(poster_pdf, page_index=0, tile_cols=2, tile_rows=2, overlap_pt=18.0)
        assert pr["tile_count"] == 4
        with fitz.open(str(poster_pdf)) as pd:
            assert pd.page_count == 4

        gray_pdf = tmp_path / "grayscale.pdf"
        gr = w.convert_to_grayscale_pdf(gray_pdf, dpi=96)
        assert gr["colorspace"] == "DeviceGray" and gr["page_count"] == 1
        with fitz.open(str(gray_pdf)) as gd:
            assert gd.page_count == 1
            imgs = gd[0].get_images(full=True)
            assert len(imgs) >= 1
    finally:
        w.set_dirty(False)
        w.engine.modified = False


def test_r26_publi_building_blocks_align_distribute_and_catalog_merge(qtbot, tmp_path: Path) -> None:
    hpub = tmp_path / "r26_publi.hpub"
    w = PubliMainWindow()
    qtbot.addWidget(w)
    try:
        f1 = {"id": "a1", "kind": "rect", "x_mm": 20.0, "y_mm": 30.0, "w_mm": 40.0, "h_mm": 25.0, "text": "SKU: {{SKU}}"}
        f2 = {"id": "a2", "kind": "rect", "x_mm": 65.0, "y_mm": 50.0, "w_mm": 40.0, "h_mm": 25.0, "text": "Price: {{PRICE}}"}
        f3 = {"id": "a3", "kind": "rect", "x_mm": 150.0, "y_mm": 40.0, "w_mm": 40.0, "h_mm": 25.0, "text": "Tier"}
        w._pub_doc["pages"][0]["frames"] = [f1, f2, f3]
        assert w.align_frames(["a1", "a2", "a3"], mode="top") == 3
        assert f2["y_mm"] == 30.0 and f3["y_mm"] == 30.0
        assert w.distribute_frames(["a1", "a2", "a3"], axis="horizontal") == 3
        assert abs(f2["x_mm"] - 85.0) < 0.05

        bb = w.save_building_block("Promo Card", frames=[f1], category="Callouts", block_id="bb_promo")
        assert bb["id"] == "bb_promo"
        assert len(w.list_building_blocks("Callouts")) == 1
        ins = w.insert_building_block("bb_promo", offset_x_mm=10.0, offset_y_mm=60.0)
        assert len(ins) == 1 and abs(ins[0]["x_mm"] - 30.0) < 0.05

        w.bind_catalog_merge_data("Q4Catalog", [{"SKU": "HMS-01", "PRICE": "$199"}, {"SKU": "HMS-02", "PRICE": "$299"}])
        prev = w.preview_catalog_merge_record(1)
        assert any("HMS-02" in it["text"] for it in prev)
        created = w.generate_catalog_merged_pages(template_page_idx=0)
        assert created == 2
        assert len(w._pub_doc["pages"]) == 3
        w.on_save_file(hpub)
    finally:
        w.set_dirty(False)

    w2 = PubliMainWindow()
    qtbot.addWidget(w2)
    try:
        w2.on_load_file(hpub)
        assert len(w2.list_building_blocks()) == 1
        assert w2._pub_doc["merge_schema"]["data_source_name"] == "Q4Catalog"
    finally:
        w2.set_dirty(False)


def test_r26_axess_transfer_specs_query_profiler_snapshots_and_switchboard(qtbot, tmp_path: Path) -> None:
    w = AxessMainWindow()
    qtbot.addWidget(w)
    try:
        w.db.create_table("OrdersR26", [("id", "INTEGER PRIMARY KEY"), ("customer", "TEXT"), ("amount", "REAL")])
        w.db.conn.execute("INSERT INTO OrdersR26(id, customer, amount) VALUES (1, 'Alpha', 100.0), (2, 'Beta', 250.0)")
        w.db.conn.commit()

        # 1. Transfer Spec export & import
        w.save_transfer_spec("ExportOrders", "OrdersR26", direction="export", delimiter=";", column_map={"customer": "Client"})
        tsv = tmp_path / "orders_r26.csv"
        ex = w.run_transfer_spec("ExportOrders", tsv)
        assert ex["row_count"] == 2
        assert "Client" in tsv.read_text("utf-8")

        w.db.create_table("OrdersImport", [("id", "INTEGER"), ("customer", "TEXT"), ("amount", "REAL")])
        w.save_transfer_spec("ImportOrders", "OrdersImport", direction="import", delimiter=";", column_map={"Client": "customer"})
        im = w.run_transfer_spec("ImportOrders", tsv)
        assert im["row_count"] == 2

        # 2. Query Performance Profiler & Index Advisor
        prof = w.profile_query_performance("SELECT * FROM OrdersR26 WHERE customer = 'Alpha'")
        assert prof["row_count"] == 1
        assert "OrdersR26" in prof["full_table_scans"]
        assert any("CREATE INDEX idx_OrdersR26_customer" in r for r in prof["index_recommendations"])

        # 3. Temporal Table Snapshots & Row Diff
        w.capture_table_snapshot("OrdersR26", "v1", key_column="id")
        w.db.conn.execute("UPDATE OrdersR26 SET amount = 175.0 WHERE id = 1")
        w.db.conn.execute("DELETE FROM OrdersR26 WHERE id = 2")
        w.db.conn.execute("INSERT INTO OrdersR26(id, customer, amount) VALUES (3, 'Gamma', 400.0)")
        w.db.conn.commit()
        w.capture_table_snapshot("OrdersR26", "v2", key_column="id")
        diff = w.diff_table_snapshots("OrdersR26", "v1", "v2")
        assert len(diff["added"]) == 1 and diff["added"][0]["customer"] == "Gamma"
        assert len(diff["removed"]) == 1 and diff["removed"][0]["customer"] == "Beta"
        assert len(diff["modified"]) == 1 and diff["modified"][0]["changes"]["amount"]["after"] == 175.0

        # 4. Switchboard Menu
        w.save_switchboard_item("Open Orders Form", "form", "OrdersForm", sort_order=1)
        w.save_switchboard_item("Run Sales Report", "report", "SalesReport", sort_order=2)
        items = w.list_switchboard_items()
        assert len(items) == 2 and items[0]["label"] == "Open Orders Form"
        assert w.delete_switchboard_item("Run Sales Report") is True
        assert len(w.list_switchboard_items()) == 1
    finally:
        w.set_dirty(False)


def test_r26_outlok_retention_focus_override_delegates_and_ignore_thread(qtbot, tmp_path: Path) -> None:
    w = OutlokMainWindow(db_path=tmp_path / "r26_mail.db")
    qtbot.addWidget(w)
    try:
        old_id = w.store.add_message(
            folder="Inbox",
            subject="Old Q1 Report",
            sender="finance@hms.local",
            recipients="me@hms.local",
            body="Historical archive item",
            sent_at="2025-01-10 09:00",
        )
        w.set_retention_policy("Inbox", max_age_days=90, action="archive", target_folder="Archive")
        dry = w.run_retention_sweep(now_iso="2026-12-05T07:00:00", dry_run=True)
        assert any(it["msg_id"] == old_id for it in dry["items"])
        real = w.run_retention_sweep(now_iso="2026-12-05T07:00:00", dry_run=False)
        assert real["affected_count"] >= 1
        assert any(m["id"] == old_id for m in w.store.list_messages("Archive"))

        # Focused Inbox Sender Overrides
        w.set_sender_focus_override("alerts@vip.hms.pro", "focused")
        w.set_sender_focus_override("@bulk.example.com", "other")
        assert w.classify_message_focus({"sender": "alerts@vip.hms.pro", "subject": "Newsletter digest"}) == "focused"
        assert w.classify_message_focus({"sender": "ceo@bulk.example.com", "subject": "Hello"}) == "other"

        # Mailbox Delegates
        w.set_mailbox_delegate("assistant@hms.local", inbox_perm="reviewer", calendar_perm="editor", can_see_private=True)
        assert w.check_delegate_permission("assistant@hms.local", "calendar", "editor") is True
        assert w.check_delegate_permission("assistant@hms.local", "inbox", "editor") is False
        assert w.check_delegate_permission("assistant@hms.local", "inbox", "reviewer") is True
        assert w.remove_mailbox_delegate("assistant@hms.local") is True

        # Ignore Conversation Thread
        w.store.add_message(folder="Inbox", subject="Office Party Thread", sender="hr@hms.local", recipients="all@hms.local", body="Join us")
        ig = w.ignore_conversation_thread("Re: Office Party Thread")
        assert ig["moved_count"] >= 1
        routed = w.route_ignored_incoming("RE: Fwd: Office Party Thread", "bob@hms.local", "all@hms.local", "Count me in")
        assert routed["ignored"] is True and routed["folder"] == "Trash"
        assert w.unignore_conversation_thread("Office Party Thread") is True
    finally:
        w.set_dirty(False)


def test_r26_onote_math_blocks_custom_tags_review_status_and_ink_to_shape(qtbot, tmp_path: Path) -> None:
    hnote = tmp_path / "r26_onote.hnote"
    w = ONoteMainWindow()
    qtbot.addWidget(w)
    try:
        mb1 = w.add_math_block("2*x + 5 = 13", latex="2x + 5 = 13")
        assert mb1["evaluated_result"] == "x = 4"
        assert len(mb1["steps"]) >= 2
        mb2 = w.add_math_block("(12 + 8) * 3 / 4")
        assert mb2["evaluated_result"] == "15"

        w.define_custom_tag("blocker", "Release Blocker", icon="alert", color="#DC2626", priority=1)
        w.define_custom_tag("followup", "Follow Up", icon="clock", color="#D97706", priority=2)
        pg = w._cur_page()
        pg["blocks"] = [
            {"id": "b1", "x": 20.0, "y": 20.0, "w": 240.0, "title": "Fix theme2", "body": "Done", "tag": "blocker"},
            {"id": "b2", "x": 20.0, "y": 100.0, "w": 240.0, "title": "Email QA", "body": "Soon", "tag": "followup"},
        ]
        rep = w.generate_structured_tag_report()
        assert rep["total_tagged_blocks"] == 2
        assert rep["groups"][0]["key"] == "blocker" and rep["groups"][0]["priority"] == 1

        w.set_page_review_status("approved", reviewer="Lead QA")
        assert w.get_page_review_status()["review_status"] == "approved"

        # Ink-to-Shape recognition: line, circle (ellipse), and rectangle
        line_sh = w.recognize_ink_stroke_shape([(10, 10), (50, 11), (100, 10), (150, 11)])
        assert line_sh["kind"] == "line"
        circle_pts = [(100 + 40 * math.cos(2 * math.pi * i / 24), 100 + 40 * math.sin(2 * math.pi * i / 24)) for i in range(25)]
        circ_sh = w.recognize_ink_stroke_shape(circle_pts)
        assert circ_sh["kind"] == "ellipse"
        rect_pts = [(10, 10), (110, 10), (110, 80), (10, 80), (10, 10)]
        rect_sh = w.recognize_ink_stroke_shape(rect_pts)
        assert rect_sh["kind"] == "rect"

        w.on_save_file(hnote)
    finally:
        w.set_dirty(False)

    w2 = ONoteMainWindow()
    qtbot.addWidget(w2)
    try:
        w2.on_load_file(hnote)
        assert len(w2.list_math_blocks()) == 2
        assert w2.list_math_blocks()[0]["evaluated_result"] == "x = 4"
        assert len(w2.list_custom_tags()) == 2
        assert w2.get_page_review_status() == {"review_status": "approved", "reviewed_by": "Lead QA"}
    finally:
        w2.set_dirty(False)
