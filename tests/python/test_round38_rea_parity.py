"""Round 38 REA Parity Tests — full end-to-end verification across all 8 HMS-ESUITE apps."""
from __future__ import annotations

import base64
import json
import sqlite3
import zipfile
from pathlib import Path

import fitz
import pytest


def test_r38_ecell_named_cell_styles_web_publish_and_dynamic_array_metadata(tmp_path: Path) -> None:
    import hms_excel_core

    wb = hms_excel_core.PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "Quarter")
    wb.set_cell_input("Sheet1", 0, 1, "Revenue")
    wb.set_cell_input("Sheet1", 1, 0, "Q1")
    wb.set_cell_input("Sheet1", 1, 1, "12500")
    wb.set_cell_input("Sheet1", 0, 3, "=SEQUENCE(3,1,10,5)")

    style_patch = json.dumps({
        "font": {"bold": True, "color_rgb": 0x1E3A8A},
        "fill": {"pattern": "solid", "fg_rgb": 0xFEF3C7},
        "num_format": "#,##0.00",
    })
    wb.add_named_cell_style("HMSHighlight", style_patch)
    wb.apply_named_cell_style("Sheet1", 0, 0, 0, 1, "HMSHighlight")
    wb.set_web_publish_items_and_objects(
        "Sheet1",
        sheet_items=[{
            "id": 17013,
            "div_id": "HMS_DIV_R38",
            "source_type": "range",
            "source_ref": "$A$1:$B$2",
            "destination_file": "C:\\HMS_Exports\\r38_sheet.htm",
            "title": "HMS R38 Web Table",
            "auto_republish": True,
        }],
        workbook_objects=[{
            "id": 17014,
            "div_id": "HMS_WB_DIV_R38",
            "destination_file": "C:\\HMS_Exports\\r38_wb.htm",
            "title": "HMS R38 Workbook Web",
            "auto_republish": False,
        }],
    )

    out_xlsx = tmp_path / "r38_ecell.xlsx"
    wb.save_xlsx(str(out_xlsx))

    with zipfile.ZipFile(out_xlsx) as zf:
        styles_xml = zf.read("xl/styles.xml").decode("utf-8")
        assert '<cellStyleXfs count="2">' in styles_xml
        assert 'name="HMSHighlight" xfId="1"' in styles_xml
        assert 'xfId="1"' in styles_xml
        meta_xml = zf.read("xl/metadata.xml").decode("utf-8")
        assert 'name="XLDAPR"' in meta_xml
        assert 'fDynamic="1"' in meta_xml
        sh1_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert '<c r="D1" cm="1">' in sh1_xml
        assert 'divId="HMS_DIV_R38"' in sh1_xml
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        assert 'divId="HMS_WB_DIV_R38"' in wb_xml

    rt = hms_excel_core.PyWorkbook.from_xlsx(str(out_xlsx))
    ns_list = rt.get_named_cell_styles()
    assert len(ns_list) == 1
    assert ns_list[0]["name"] == "HMSHighlight"
    a1_st = json.loads(rt.get_cell_style_json("Sheet1", 0, 0))
    assert a1_st["named_style"] == "HMSHighlight"
    wp = rt.get_web_publish_items_and_objects("Sheet1")
    assert len(wp["sheet_items"]) == 1
    assert wp["sheet_items"][0]["div_id"] == "HMS_DIV_R38"
    assert wp["sheet_items"][0]["auto_republish"] is True
    assert len(wp["workbook_objects"]) == 1
    assert wp["workbook_objects"][0]["div_id"] == "HMS_WB_DIV_R38"


def test_r38_werd_template_rsids_table_bands_pgborder_shadow_and_w14_reflection_textfill(qapp, tmp_path: Path) -> None:
    from hms_office.werd.app import WerdMainWindow

    win = WerdMainWindow()
    try:
        win.load_document_model({
            "blocks": [
                {"kind": "paragraph", "runs": [{"text": "HMS R38 Gradient Reflection Heading", "bold": True, "font_size_pt": 18.0}]},
                {"kind": "table", "header_row": True, "rows": [[{"text": "KPI", "bold": True}, {"text": "Score", "bold": True}], [{"text": "HiddenAudit"}, {"text": "99"}]]},
            ]
        })
        cur = win.editor.textCursor()
        cur.movePosition(cur.MoveOperation.Start)
        cur.select(cur.SelectionType.BlockUnderCursor)
        win.editor.setTextCursor(cur)

        s_res = win.set_document_template_rsids_and_writing_style(
            attached_template="https://hms.pro.vn/templates/HMS-Corporate.dotx",
            rsid_root="006A2E35",
            rsids=["006A2E35", "00AB3A8B"],
            active_writing_style_lang="en-US",
        )
        assert s_res["rsid_root"] == "006A2E35"

        r_res = win.set_selection_w14_reflection_textfill_cntxtalts_and_ea_layout(
            reflection=True,
            reflection_blur_pt=0.5,
            reflection_distance_pt=1.5,
            reflection_alpha_pct=60,
            text_fill_gradient_start="#185ABD",
            text_fill_gradient_end="#0D9488",
            text_fill_gradient_angle_deg=45.0,
            contextual_alternates=True,
            east_asian_vert=True,
            east_asian_combine=True,
        )
        assert r_res["reflection"] is True
        assert r_res["contextual_alternates"] is True

        t_res = win.set_table_band_sizes_and_row_cell_flags(
            style_row_band_size=2,
            style_col_band_size=3,
            hidden_rows=[1],
            row_cnf_styles=["100000000000", "000000100000"],
            cell_row=0,
            cell_col=0,
            cell_hide_mark=True,
            cell_cnf_style="100000000000",
        )
        assert t_res["style_row_band_size"] == 2
        assert t_res["hidden_rows"] == [1]

        b_res = win.set_section_page_border_shadow_frame(
            color="#1E3A8A",
            shadow=True,
            frame=True,
            size_eighths_pt=12,
        )
        assert b_res["page_border_shadow"] is True
        assert b_res["page_border_frame"] is True

        out_docx = tmp_path / "r38_werd.docx"
        win.on_save_file(out_docx)

        with zipfile.ZipFile(out_docx) as zf:
            sxml = zf.read("word/settings.xml").decode("utf-8")
            assert '<w:attachedTemplate r:id="rId1"/>' in sxml
            assert '<w:rsidRoot w:val="006A2E35"/>' in sxml
            assert '<w:activeWritingStyle w:lang="en-US"' in sxml
            dxml = zf.read("word/document.xml").decode("utf-8")
            assert "<w14:reflection " in dxml
            assert "<w14:textFill><w14:gradFill>" in dxml
            assert "<w14:cntxtAlts/>" in dxml
            assert '<w:tblStyleRowBandSize w:val="2"/>' in dxml
            assert '<w:tblStyleColBandSize w:val="3"/>' in dxml
            assert "<w:hidden/>" in dxml
            assert "<w:hideMark/>" in dxml
            assert 'w:shadow="1" w:frame="1"' in dxml

        win2 = WerdMainWindow()
        try:
            win2.on_load_file(out_docx)
            m2 = win2.to_document_model()
            assert m2["attached_template"].endswith("HMS-Corporate.dotx")
            assert m2["rsid_root"] == "006A2E35"
            assert m2["active_writing_style_lang"] == "en-US"
            assert m2["page_setup"]["page_border_shadow"] is True
            assert m2["page_setup"]["page_border_frame"] is True
            p0 = next(b for b in m2["blocks"] if b["kind"] == "paragraph")
            assert p0["runs"][0]["reflection"] is True
            assert p0["runs"][0]["text_fill_gradient_start"] == "#185ABD"
            assert p0["runs"][0]["contextual_alternates"] is True
            t0 = next(b for b in m2["blocks"] if b["kind"] == "table")
            assert t0["style_row_band_size"] == 2
            assert t0["hidden_rows"] == [1]
            assert t0["rows"][0][0]["hide_mark"] is True
        finally:
            win2.close()
    finally:
        win.close()


def test_r38_ppoint_photo_album_verifier_body_rot_img_alpha_and_3d_dispunits_serlines_chart(qapp, tmp_path: Path) -> None:
    from PySide6.QtGui import QColor, QImage, QPainter
    from hms_office.ppoint.app import PPointMainWindow
    from hms_office.ppoint.canvas import paint_slide

    win = PPointMainWindow()
    try:
        # 2x2 red/white PNG for image alpha & color-replacement verification
        img = QImage(12, 12, QImage.Format.Format_RGBA8888)
        img.fill(QColor("#FF0000"))
        png_path = tmp_path / "red.png"
        img.save(str(png_path))
        b64_png = base64.b64encode(png_path.read_bytes()).decode("ascii")
        win._deck.setdefault("media", {})["r38_red.png"] = b64_png

        sl0 = win._deck["slides"][0]
        sl0["elements"] = [
            {
                "id": "tb_r38",
                "kind": "textbox",
                "x_pt": 40.0,
                "y_pt": 22.0,
                "w_pt": 340.0,
                "h_pt": 64.0,
                "text": "FY26 Executive Dashboard",
                "font_size_pt": 22.0,
                "bold": True,
                "text_color": "#0F2B5B",
            },
            {
                "id": "img_r38",
                "kind": "image",
                "x_pt": 780.0,
                "y_pt": 24.0,
                "w_pt": 110.0,
                "h_pt": 60.0,
                "image_name": "r38_red.png",
            },
            {
                "id": "cht_3d",
                "kind": "chart",
                "x_pt": 40.0,
                "y_pt": 110.0,
                "w_pt": 420.0,
                "h_pt": 380.0,
                "chart": {
                    "chart_type": "bar",
                    "title": "3D Revenue (Thousands)",
                    "categories": ["Q1", "Q2", "Q3", "Q4"],
                    "series": [{"name": "North", "values": [12000, 18500, 21000, 27500], "color": "#185ABD"}],
                    "show_data_labels": True,
                },
            },
            {
                "id": "cht_stack",
                "kind": "chart",
                "x_pt": 490.0,
                "y_pt": 110.0,
                "w_pt": 420.0,
                "h_pt": 380.0,
                "chart": {
                    "chart_type": "bar_stacked",
                    "title": "Stacked Mix + Series Lines",
                    "categories": ["Q1", "Q2", "Q3"],
                    "series": [
                        {"name": "Core", "values": [40, 55, 62], "color": "#185ABD"},
                        {"name": "Cloud", "values": [25, 35, 48], "color": "#0D9488"},
                    ],
                },
            },
        ]

        pa = win.set_deck_photo_album_and_modify_verifier(
            photo_album_bw=True,
            photo_album_show_captions=True,
            photo_album_layout="2pic",
            photo_album_frame="frameStyle2",
            modify_verifier_algorithm="SHA-512",
            modify_verifier_salt_b64="SE1TX1IzOF9TQUxUXzE2Qg==",
            modify_verifier_hash_b64="SE1TX1IzOF9IQVNIX1NIQTUxMg==",
            modify_verifier_spin_count=100000,
        )
        assert pa["photo_album_layout"] == "2pic"

        tb_res = win.set_element_body_rot_flags_and_image_alpha_clrrepl(
            text_body_rot_deg=-12.0,
            text_compat_ln_spc=True,
            text_force_aa=True,
            text_from_wordart=True,
            element_id="tb_r38",
        )
        assert abs(tb_res["text_body_rot_deg"] - (-12.0)) < 0.05

        im_res = win.set_element_body_rot_flags_and_image_alpha_clrrepl(
            img_alpha_pct=65.0,
            img_clr_repl_from="#FF0000",
            img_clr_repl_to="#0D9488",
            element_id="img_r38",
        )
        assert im_res["img_clr_repl_to"] == "#0D9488"

        c3d = win.set_chart_view3d_disp_units_crosses_and_ser_lines(
            view_3d=True,
            view_3d_rot_x=20,
            view_3d_rot_y=30,
            view_3d_perspective=24,
            view_3d_right_angle_axes=False,
            display_units="thousands",
            show_dlbls_over_max=True,
            val_axis_crosses="min",
            val_axis_cross_between="midCat",
            element_id="cht_3d",
        )
        assert c3d["view_3d"] is True
        assert c3d["display_units"] == "thousands"

        cs = win.set_chart_view3d_disp_units_crosses_and_ser_lines(
            series_lines=True,
            cat_axis_crosses="max",
            element_id="cht_stack",
        )
        assert cs["series_lines"] is True

        # Render on real QImage to prove zero painting exceptions
        canvas_img = QImage(960, 540, QImage.Format.Format_RGBA8888)
        canvas_img.fill(QColor("#FFFFFF"))
        painter = QPainter(canvas_img)
        try:
            paint_slide(painter, canvas_img.rect().toRectF(), sl0, 960.0, 540.0, win._deck.get("media") or {})
        finally:
            painter.end()

        out_pptx = tmp_path / "r38_ppoint.pptx"
        win.on_save_file(out_pptx)

        with zipfile.ZipFile(out_pptx) as zf:
            pxml = zf.read("ppt/presentation.xml").decode("utf-8")
            assert '<p:photoAlbum bw="1" showCaptions="1" layout="2pic" frame="frameStyle2"/>' in pxml
            assert "<p:modifyVerifier " in pxml
            ch1 = zf.read("ppt/charts/chart1.xml").decode("utf-8")
            assert "<c:view3D>" in ch1 and "<c:bar3DChart>" in ch1
            assert '<c:builtInUnit val="thousands"/>' in ch1
            assert '<c:showDLblsOverMax val="1"/>' in ch1
            ch2 = zf.read("ppt/charts/chart2.xml").decode("utf-8")
            assert "<c:serLines/>" in ch2

        win2 = PPointMainWindow()
        try:
            win2.on_load_file(out_pptx)
            assert win2._deck["photo_album_layout"] == "2pic"
            assert win2._deck["modify_verifier_algorithm"] == "SHA-512"
            els2 = win2._deck["slides"][0]["elements"]
            assert els2[2]["chart"]["view_3d"] is True
            assert els2[2]["chart"]["display_units"] == "thousands"
            assert els2[3]["chart"]["series_lines"] is True
        finally:
            win2.close()
    finally:
        win.close()


def test_r38_epdf_sticky_thread_flatten_font_audit_and_contact_sheet(qapp, tmp_path: Path) -> None:
    from hms_office.epdf.app import EPdfMainWindow

    src_pdf = tmp_path / "r38_src.pdf"
    doc = fitz.open()
    for pi in range(4):
        pg = doc.new_page(width=595.0, height=842.0)
        pg.insert_textbox(
            fitz.Rect(48, 48, 360, 120),
            f"HMS-EPDF ROUND 38 SPECIFICATION - PAGE {pi + 1}\nEngineering sign-off review package.",
            fontsize=12.0,
            fontname="hebo",
            color=(0.06, 0.17, 0.36),
        )
        if pi == 0:
            w = fitz.Widget()
            w.field_type = fitz.PDF_WIDGET_TYPE_TEXT
            w.field_name = "reviewer_code"
            w.field_value = "HMS-QA-2026"
            w.rect = fitz.Rect(48, 150, 220, 176)
            pg.add_widget(w)
    doc.save(str(src_pdf))
    doc.close()

    win = EPdfMainWindow()
    try:
        win.open_path(src_pdf)
        th = win.add_sticky_note_comment_thread(
            "An Nguyen",
            "Verify structural tolerance on Section 3 before production release.",
            replies=[
                {"author": "Binh Tran", "time": "10:15", "text": "Confirmed +/-0.02mm tolerance in CAD."},
                {"author": "Chi Le", "time": "10:42", "text": "Approved for final sign-off."},
            ],
            page_idx=0,
        )
        assert th["reply_count"] == 2
        assert th["total_notes"] == 3

        fa = win.compute_pdf_font_embedding_and_subset_audit()
        assert fa["total_unique_fonts"] >= 1
        assert fa["all_embedded_or_standard"] is True

        cs_pdf = tmp_path / "r38_contact_sheet.pdf"
        cs = win.build_contact_sheet_thumbnail_pdf(cs_pdf, cols=2, rows=2, header_title="HMS R38 REVIEW CONTACT SHEET")
        assert cs["source_pages"] == 4
        assert cs["sheet_count"] == 1
        assert cs["pdf_bytes"] > 1000

        fl = win.flatten_annotations_and_form_widgets(pages=[0])
        assert fl["widgets_flattened"] >= 1
        assert fl["annots_flattened"] >= 1
        assert fl["remaining_widgets"] == 0
        assert fl["remaining_annots"] == 0

        flat_out = tmp_path / "r38_flat.pdf"
        win.engine.save(flat_out)
        assert flat_out.exists() and flat_out.stat().st_size > 1000
    finally:
        win.close()


def test_r38_publi_annual_report_cover_golden_grid_swatches_and_bleed_validator(qapp, tmp_path: Path) -> None:
    from hms_office.publi.app import PubliMainWindow

    win = PubliMainWindow()
    try:
        tpl = win.generate_annual_report_cover_template()
        assert tpl["width_mm"] == 210.0 and tpl["height_mm"] == 297.0
        assert tpl["kpi_count"] == 3

        fit = win.audit_text_frame_overflow_and_fit()
        assert fit["all_fit"] is True, f"Overflow found: {fit}"

        val = win.validate_print_bleed_and_safe_zone_margins(bleed_mm=3.0, safe_margin_mm=10.0)
        assert val["safe_zone_violations"] == 0
        assert val["print_ready"] is True

        grid = win.apply_golden_ratio_modular_grid(page_idx=0, margin_mm=15.0, gutter_mm=4.0)
        assert abs(grid["ratio_verified"] - 1.618) < 0.02

        sw_pdf = tmp_path / "r38_brand_swatches.pdf"
        sw = win.export_color_swatches_brand_sheet_pdf(sw_pdf, brand_name="HMS Enterprise")
        assert sw["swatch_count"] >= 3
        assert sw["pdf_bytes"] > 1000
    finally:
        win.close()


def test_r38_axess_temporal_audit_rfm_recursive_cte_and_sql_dump(qapp, tmp_path: Path) -> None:
    from hms_office.axess.app import AxessMainWindow

    win = AxessMainWindow()
    try:
        win.db.conn.execute("CREATE TABLE products_r38 (id INTEGER PRIMARY KEY, sku TEXT, price REAL)")
        win.db.conn.commit()
        trg = win.create_temporal_audit_trail_triggers("products_r38", key_col="id", tracked_cols=["sku", "price"])
        assert len(trg["triggers"]) == 3
        win.db.conn.execute("INSERT INTO products_r38 VALUES (1, 'HMS-01', 100.0)")
        win.db.conn.execute("UPDATE products_r38 SET price = 125.0 WHERE id = 1")
        win.db.conn.execute("DELETE FROM products_r38 WHERE id = 1")
        win.db.conn.commit()
        ops = [r[0] for r in win.db.conn.execute("SELECT op FROM products_r38_audit_log ORDER BY audit_id").fetchall()]
        assert ops == ["INSERT", "UPDATE", "DELETE"]

        win.db.conn.execute("CREATE TABLE orders_r38 (id INTEGER PRIMARY KEY, customer_id TEXT, order_date TEXT, amount REAL)")
        win.db.conn.executemany(
            "INSERT INTO orders_r38 VALUES (?, ?, ?, ?)",
            [
                (1, "C_VIP", "2026-12-01", 5000.0),
                (2, "C_VIP", "2026-12-03", 4500.0),
                (3, "C_VIP", "2026-12-04", 6000.0),
                (4, "C_OLD", "2025-01-10", 120.0),
                (5, "C_MID", "2026-11-15", 1400.0),
                (6, "C_MID", "2026-11-28", 1600.0),
            ],
        )
        win.db.conn.commit()
        rfm = win.compute_rfm_customer_segmentation("orders_r38", reference_date_iso="2026-12-05")
        assert rfm["customer_count"] == 3
        vip = next(c for c in rfm["customers"] if c["customer"] == "C_VIP")
        assert vip["segment"] == "Champions"

        win.db.conn.execute("CREATE TABLE org_r38 (id INTEGER PRIMARY KEY, parent_id INTEGER, name TEXT)")
        win.db.conn.executemany(
            "INSERT INTO org_r38 VALUES (?, ?, ?)",
            [(1, None, "HMS HQ"), (2, 1, "Engineering"), (3, 2, "Core Rust"), (4, 1, "Operations")],
        )
        win.db.conn.commit()
        tree = win.create_hierarchical_cte_tree_query("org_r38", view_name="v_org_tree_r38")
        assert tree["node_count"] == 4
        assert tree["max_depth_reached"] == 2
        assert any(r["path"] == "HMS HQ / Engineering / Core Rust" for r in tree["rows"])

        dump_path = tmp_path / "r38_dump.sql"
        dmp = win.export_sqlite_schema_and_data_sql_dump(dump_path, tables=["org_r38"])
        assert dmp["sql_bytes"] > 100
        chk_conn = sqlite3.connect(":memory:")
        chk_conn.executescript(dump_path.read_text(encoding="utf-8"))
        assert chk_conn.execute("SELECT COUNT(*) FROM org_r38").fetchone()[0] == 4
        chk_conn.close()
    finally:
        win.close()


def test_r38_outlok_ooo_delegation_response_sla_and_phishing_quarantine(qapp, tmp_path: Path) -> None:
    from hms_office.outlok.app import OutlokMainWindow

    win = OutlokMainWindow(db_path=tmp_path / "r38_mail.db")
    try:
        o1 = win.configure_out_of_office_auto_responder(
            enabled=True,
            start_iso="2026-12-01T00:00:00",
            end_iso="2026-12-10T23:59:59",
            internal_message="Internal OOO reply",
            external_message="External OOO reply",
            simulate_incoming_sender="client@partner.io",
            simulate_now_iso="2026-12-05T09:00:00",
        )
        assert o1["simulation"]["sent"] is True
        assert o1["simulation"]["audience"] == "external"
        o2 = win.configure_out_of_office_auto_responder(
            enabled=True,
            start_iso="2026-12-01T00:00:00",
            end_iso="2026-12-10T23:59:59",
            simulate_incoming_sender="client@partner.io",
            simulate_now_iso="2026-12-05T10:00:00",
        )
        assert o2["simulation"]["sent"] is False
        assert o2["simulation"]["reason"] == "already_replied_dedup"

        dl = win.create_shared_mailbox_delegation_rule("support@hms.pro.vn", "ops@hms.pro.vn", permission="send_as")
        assert dl["delegate_count"] == 1
        assert dl["permission"] == "send_as"

        # Seed Inbox + Sent for SLA & Phishing tests
        win.store.conn.execute(
            "INSERT INTO messages (folder, sender, recipients, subject, body, sent_at, is_read, flagged, attachments_json) "
            "VALUES ('Inbox', 'alice@client.com', 'me@hms.pro.vn', 'Contract Review', 'Please check', '2026-12-05 09:00:00', 0, 0, '[]')"
        )
        win.store.conn.execute(
            "INSERT INTO messages (folder, sender, recipients, subject, body, sent_at, is_read, flagged, attachments_json) "
            "VALUES ('Sent', 'me@hms.pro.vn', 'alice@client.com', 'Re: Contract Review', 'Done', '2026-12-05 10:30:00', 1, 0, '[]')"
        )
        win.store.conn.execute(
            "INSERT INTO messages (folder, sender, recipients, subject, body, sent_at, is_read, flagged, attachments_json) "
            "VALUES ('Inbox', 'payroll-alert@secure-login.xyz', 'me@hms.pro.vn', 'URGENT: Verify your account now', "
            "'Click here immediately http://185.10.20.30/login to avoid suspended payroll', '2026-12-05 11:00:00', 0, 0, '[\"invoice.exe\"]')"
        )
        win.store.conn.commit()

        sla = win.compute_email_response_sla_metrics(sla_target_minutes=120)
        assert sla["replied_threads"] >= 1
        assert sla["within_sla_pct"] == 100.0
        assert abs(sla["avg_response_minutes"] - 90.0) < 0.1

        ph = win.quarantine_and_score_phishing_signals(quarantine_threshold=60, move_to_quarantine=True)
        assert ph["quarantined_count"] >= 1
    finally:
        win.close()


def test_r38_onote_okr_tracker_flashcards_html_wiki_and_readability(qapp, tmp_path: Path) -> None:
    from hms_office.onote.app import ONoteMainWindow

    win = ONoteMainWindow()
    try:
        okr = win.create_okr_quarterly_tracker_page(
            "Q4 2026",
            [
                {
                    "title": "Deliver Native Office 16 Parity",
                    "owner": "Core Team",
                    "key_results": [
                        {"title": "OOXML round-trip coverage", "current": 92, "target": 100, "weight": 2.0},
                        {"title": "Zero DirectWrite UI clipping", "current": 100, "target": 100, "weight": 1.0},
                    ],
                }
            ],
        )
        assert okr["overall_status"] == "On Track"
        assert okr["overall_progress_pct"] > 90.0

        # Add flashcard Q/A page in current section
        sec = win._nb["sections"][win._sec_idx]
        sec["pages"].append({
            "id": "study_r38",
            "title": "OOXML Quick Reference",
            "blocks": [{
                "id": "b1",
                "kind": "text",
                "title": "Dynamic Array",
                "body": "XLDAPR :: Excel dynamic array cell metadata schema\nQ: What tag enables 3D chart view?\nA: c:view3D with c:bar3DChart",
            }],
        })
        deck = win.create_flashcard_study_deck_from_section(deck_title="OOXML Deck")
        assert deck["card_count"] >= 2

        wiki_path = tmp_path / "r38_wiki.html"
        wk = win.export_notebook_to_standalone_html_wiki(wiki_path, include_toc=True, theme="light")
        assert wk["page_count"] >= 2
        assert wk["html_bytes"] > 800
        assert "filterWiki" in wiki_path.read_text(encoding="utf-8")

        stats = win.compute_notebook_readability_and_word_stats()
        assert stats["total_words"] >= 20
        assert stats["total_sentences"] >= 2
    finally:
        win.close()
