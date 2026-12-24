"""Round 44 REA Office 16 Parity & 7-App Suite Integration Tests."""
from __future__ import annotations

import json
import zipfile
from pathlib import Path

import fitz
import pytest

import hms_excel_core
import hms_office_core


def test_r44_excel16_bubble_bar_shape_separator_updownbars_roundtrip(tmp_path: Path) -> None:
    wb = hms_excel_core.PyWorkbook()
    rows = [
        ("Item", "X", "Y", "Size", "Open", "Close"),
        ("Alpha", "10", "45", "18", "100", "124"),
        ("Beta", "24", "68", "35", "124", "112"),
        ("Gamma", "38", "52", "22", "112", "146"),
        ("Delta", "52", "84", "48", "146", "138"),
    ]
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            wb.set_cell_input("Sheet1", r, c, val)

    c_bub = wb.create_chart(
        "Sheet1",
        chart_type="bubble",
        title="Portfolio Risk vs Return",
        bubble_scale_pct=75,
        bubble_size_represents="w",
        show_neg_bubbles=True,
        series=[
            {
                "name": "Projects",
                "name_formula": "Sheet1!$C$1",
                "categories_formula": "Sheet1!$B$2:$B$5",
                "values_formula": "Sheet1!$C$2:$C$5",
                "sizes_formula": "Sheet1!$D$2:$D$5",
                "data_labels": {
                    "show_value": True,
                    "show_bubble_size": True,
                    "separator": " | ",
                },
            }
        ],
        x=40.0, y=10.0, width=420.0, height=260.0,
    )
    assert c_bub["bubble_scale_pct"] == 75
    assert c_bub["bubble_size_represents"] == "w"
    assert c_bub["show_neg_bubbles"] is True
    assert c_bub["series"][0]["data_labels"]["separator"] == " | "

    c_cyl = wb.create_chart(
        "Sheet1",
        chart_type="column_3d",
        title="3D Cylinder Output",
        bar_shape="cylinder",
        gap_depth_pct=185,
        series=[
            {
                "name": "Y",
                "name_formula": "Sheet1!$C$1",
                "categories_formula": "Sheet1!$A$2:$A$5",
                "values_formula": "Sheet1!$C$2:$C$5",
                "data_labels": {"show_value": True, "show_category_name": True, "separator": " / "},
            }
        ],
        x=480.0, y=10.0, width=420.0, height=260.0,
    )
    assert c_cyl["bar_shape"] == "cylinder"
    assert c_cyl["gap_depth_pct"] == 185

    c_ud = wb.create_chart(
        "Sheet1",
        chart_type="line",
        title="Open vs Close UpDownBars",
        up_down_bars=True,
        up_down_bars_gap_width=130,
        up_bars_fill_rgb="#16A34A",
        down_bars_fill_rgb="#DC2626",
        series=[
            {
                "name": "Open",
                "name_formula": "Sheet1!$E$1",
                "categories_formula": "Sheet1!$A$2:$A$5",
                "values_formula": "Sheet1!$E$2:$E$5",
            },
            {
                "name": "Close",
                "name_formula": "Sheet1!$F$1",
                "categories_formula": "Sheet1!$A$2:$A$5",
                "values_formula": "Sheet1!$F$2:$F$5",
            },
        ],
        x=40.0, y=290.0, width=420.0, height=260.0,
    )
    assert c_ud["up_down_bars"] is True
    assert c_ud["up_down_bars_gap_width"] == 130
    assert c_ud["up_bars_fill_rgb"] == 0x16A34A
    assert c_ud["down_bars_fill_rgb"] == 0xDC2626

    out_xlsx = tmp_path / "r44_excel16.xlsx"
    wb.save_xlsx(str(out_xlsx))
    with zipfile.ZipFile(out_xlsx, "r") as zf:
        ch_xmls = [zf.read(n).decode("utf-8") for n in sorted(zf.namelist()) if n.startswith("xl/charts/chart") and n.endswith(".xml")]
    joined = "\n".join(ch_xmls)
    assert '<c:bubbleScale val="75"/>' in joined
    assert '<c:sizeRepresents val="w"/>' in joined
    assert '<c:showNegBubbles val="1"/>' in joined
    assert '<c:shape val="cylinder"/>' in joined
    assert '<c:gapDepth val="185"/>' in joined
    assert "<c:separator> | </c:separator>" in joined
    assert "<c:upDownBars>" in joined
    assert "<c:upBars>" in joined and "16A34A" in joined
    assert "<c:downBars>" in joined and "DC2626" in joined

    wb2 = hms_excel_core.PyWorkbook()
    wb2.load_xlsx(str(out_xlsx))
    charts2 = wb2.list_charts("Sheet1")
    assert len(charts2) == 3
    by_title = {c["title"]: c for c in charts2}
    assert by_title["Portfolio Risk vs Return"]["bubble_scale_pct"] == 75
    assert by_title["Portfolio Risk vs Return"]["bubble_size_represents"] == "w"
    assert by_title["Portfolio Risk vs Return"]["show_neg_bubbles"] is True
    assert by_title["Portfolio Risk vs Return"]["series"][0]["data_labels"]["separator"] == " | "
    assert by_title["3D Cylinder Output"]["bar_shape"] == "cylinder"
    assert by_title["3D Cylinder Output"]["gap_depth_pct"] == 185
    assert by_title["Open vs Close UpDownBars"]["up_down_bars"] is True
    assert by_title["Open vs Close UpDownBars"]["up_down_bars_gap_width"] == 130
    assert by_title["Open vs Close UpDownBars"]["up_bars_fill_rgb"] == 0x16A34A
    assert by_title["Open vs Close UpDownBars"]["down_bars_fill_rgb"] == 0xDC2626


def test_r44_word16_locked_placeholder_sdt_row_grid_revisions_and_glossary(qapp, tmp_path: Path) -> None:
    from hms_office.werd.app import WerdMainWindow

    win = WerdMainWindow()
    try:
        g_res = win.register_glossary_building_block_entry(
            name="HMSExecClause",
            text="Standard HMS Enterprise Governance Clause.",
            category="Legal",
            gallery="autoTxt",
        )
        assert g_res["name"] == "HMSExecClause" and g_res["gallery"] == "autoTxt"

        sdt = win.insert_locked_placeholder_content_control(
            alias="Executive Summary",
            tag="exec_summary",
            placeholder_text="Type executive summary here...",
            lock_mode="sdtLocked",
            color_hex="#185ABD",
            appearance="tags",
            placeholder_doc_part="DefaultPlaceholder_R44",
        )
        assert sdt["sdt_lock"] == "sdtLocked"
        assert sdt["sdt_color"] == "#185ABD"
        assert sdt["sdt_appearance"] == "tags"
        assert sdt["sdt_showing_placeholder"] is True

        tbl = win.insert_tracked_row_and_grid_revisions_table(
            author="HMS Table Auditor",
            date_iso="2026-12-06T07:00:00Z",
            col_widths_twips=[3600, 4680],
            prev_grid_widths_twips=[4140, 4140],
        )
        assert tbl["col_widths_twips"] == [3600, 4680]
        assert len(tbl["row_revisions"]) == 2

        audit = win.audit_word16_sdt_locks_row_revisions_and_glossary()
        assert audit["parity_ok"] is True
        assert audit["locked_sdt_count"] >= 1
        assert audit["grid_change_table_count"] >= 1
        assert audit["glossary_entry_count"] >= 2

        out_docx = tmp_path / "r44_word16.docx"
        hms_office_core.word_write_docx_json(json.dumps(win.to_document_model(), ensure_ascii=False), str(out_docx), False)
        with zipfile.ZipFile(out_docx, "r") as zf:
            names = set(zf.namelist())
            doc_xml = zf.read("word/document.xml").decode("utf-8")
            people_xml = zf.read("word/people.xml").decode("utf-8")
            gloss_xml = zf.read("word/glossary/document.xml").decode("utf-8")

        assert "word/people.xml" in names
        assert "word/glossary/document.xml" in names
        assert "word/glossary/_rels/document.xml.rels" in names
        assert "word/glossary/styles.xml" in names
        assert "word/glossary/settings.xml" in names
        assert "word/glossary/webSettings.xml" in names
        assert "word/glossary/fontTable.xml" in names
        assert '<w:lock w:val="sdtLocked"/>' in doc_xml
        assert "<w:showingPlcHdr/>" in doc_xml
        assert '<w:docPart w:val="DefaultPlaceholder_R44"/>' in doc_xml
        assert '<w15:color w:val="185ABD"/>' in doc_xml
        assert '<w15:appearance w15:val="tags"/>' in doc_xml
        assert "<w:tblGridChange " in doc_xml
        assert "<w:trPrChange " in doc_xml
        assert "<w:ins " in doc_xml
        assert "HMS Table Auditor" in people_xml
        assert "HMSExecClause" in gloss_xml

        rt = json.loads(hms_office_core.word_read_docx_json(str(out_docx)))
        win.load_document_model(rt)
        audit2 = win.audit_word16_sdt_locks_row_revisions_and_glossary()
        assert audit2["parity_ok"] is True
        assert audit2["locked_sdt_count"] >= 1
        assert audit2["glossary_entry_count"] >= 2
    finally:
        win.set_dirty(False)
        win.close()


def test_r44_ppt16_glued_connectors_callouts_action_buttons_cyl3d_sound(qapp, tmp_path: Path) -> None:
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QColor, QImage, QPainter
    from hms_office.ppoint.app import PPointMainWindow
    from hms_office.ppoint.canvas import paint_slide

    win = PPointMainWindow()
    try:
        # Clear default title placeholders on slide 1 and place two flowchart shapes
        win._deck["slides"][0]["elements"] = [
            {
                "id": "fc_start",
                "kind": "roundRect",
                "x_pt": 42.0,
                "y_pt": 90.0,
                "w_pt": 150.0,
                "h_pt": 68.0,
                "fill_color": "#EFF6FF",
                "stroke_color": "#185ABD",
                "stroke_pt": 1.6,
                "text": "Start Trigger",
                "font_family": "Calibri",
                "font_size_pt": 13.0,
                "bold": True,
                "text_color": "#0F2B5B",
                "align": "center",
                "vertical_align": "middle",
            },
            {
                "id": "fc_gate",
                "kind": "roundRect",
                "x_pt": 280.0,
                "y_pt": 150.0,
                "w_pt": 165.0,
                "h_pt": 68.0,
                "fill_color": "#ECFDF5",
                "stroke_color": "#059669",
                "stroke_pt": 1.6,
                "text": "Validation Gate",
                "font_family": "Calibri",
                "font_size_pt": 13.0,
                "bold": True,
                "text_color": "#065F46",
                "align": "center",
                "vertical_align": "middle",
            },
        ]

        glue = win.insert_glued_flowchart_connector_between_shapes(
            start_shape_id="fc_start",
            end_shape_id="fc_gate",
            connector_type="elbow",
            start_site_idx=3,
            end_site_idx=1,
        )
        assert glue["kind"] == "connector_elbow"
        assert glue["start_conn_id"] == "fc_start" and glue["end_conn_id"] == "fc_gate"

        callouts = win.insert_callout_and_action_button_shapes(
            callout_text="Executive Note",
            cloud_text="Cloud Idea",
            action_kind="actionButtonForwardNext",
            action_label="Next Slide",
        )
        assert callouts["shape_kinds"] == ["wedgeRoundRectCallout", "cloudCallout", "actionButtonForwardNext"]

        cyl = win.insert_3d_cylinder_pyramid_chart_and_transition_sound(
            title="Q1-Q4 3D Cylinder Output",
            bar_shape="cylinder",
            gap_depth=180,
            sound_filename="hms_r44_chime.wav",
            transition="fade",
        )
        assert cyl["bar_shape"] == "cylinder"
        assert cyl["gap_depth"] == 180
        assert cyl["wav_bytes"] > 100

        img = QImage(960, 540, QImage.Format.Format_ARGB32)
        img.fill(QColor("#FFFFFF"))
        p = QPainter(img)
        paint_slide(p, QRectF(0, 0, 960, 540), win._deck["slides"][0], 960.0, 540.0, win._deck.get("media") or {})
        p.end()
        assert img.pixelColor(100, 120) != QColor("#FFFFFF") or img.pixelColor(650, 260) != QColor("#FFFFFF")

        out_pptx = tmp_path / "r44_ppt16.pptx"
        hms_office_core.ppt_write_pptx_json(json.dumps(win._deck, ensure_ascii=False), str(out_pptx), False)
        with zipfile.ZipFile(out_pptx, "r") as zf:
            names = set(zf.namelist())
            sl1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            ch1 = zf.read("ppt/charts/chart1.xml").decode("utf-8")
        assert "<p:cxnSp>" in sl1
        assert "<a:stCxn " in sl1 and "<a:endCxn " in sl1
        assert 'prst="wedgeRoundRectCallout"' in sl1
        assert 'prst="cloudCallout"' in sl1
        assert 'prst="actionButtonForwardNext"' in sl1
        assert "<p:sndAc><p:stSnd><p:snd " in sl1
        assert any(n.startswith("ppt/media/") and n.endswith(".wav") for n in names)
        assert '<c:shape val="cylinder"/>' in ch1
        assert '<c:gapDepth val="180"/>' in ch1

        rt = json.loads(hms_office_core.ppt_read_pptx_json(str(out_pptx)))
        sl_rt = rt["slides"][0]
        assert sl_rt["transition_sound_name"].endswith(".wav")
        els_rt = sl_rt["elements"]
        cxn_rt = [e for e in els_rt if e.get("start_conn_id") and e.get("end_conn_id")]
        assert len(cxn_rt) == 1
        assert {"wedgeRoundRectCallout", "cloudCallout", "actionButtonForwardNext"}.issubset({e.get("kind") for e in els_rt})
        ch_rt = [e["chart"] for e in els_rt if e.get("chart")]
        assert ch_rt and ch_rt[0]["bar_shape"] == "cylinder" and ch_rt[0]["gap_depth"] == 180
    finally:
        win.set_dirty(False)
        win.close()


def test_r44_epdf_watermark_acroform_image_optimize_and_outline_labels(qapp, tmp_path: Path) -> None:
    import io
    from PIL import Image as PilImage
    from hms_office.epdf.app import EPdfMainWindow

    src_pdf = tmp_path / "r44_src.pdf"
    d = fitz.open()
    for idx, heading in enumerate(["Cover Sheet", "Approval Form", "Appendix A"], start=1):
        pg = d.new_page(width=595, height=842)
        pg.insert_textbox(fitz.Rect(46, 36, 549, 76), f"HMS Enterprise — {heading}", fontname="hebo", fontsize=16)
        pg.insert_textbox(fitz.Rect(46, 86, 549, 180), f"Round 44 Acrobat Pro verification page {idx}.", fontname="helv", fontsize=11)
        if idx == 1:
            # Embed a large uncompressed-style gradient PNG so JPEG optimization yields real byte savings
            im = PilImage.new("RGB", (900, 600))
            px = im.load()
            for y in range(600):
                for x in range(900):
                    px[x, y] = ((x * 255) // 900, (y * 255) // 600, ((x + y) * 127) // 1500)
            buf = io.BytesIO()
            im.save(buf, format="PNG")
            pg.insert_image(fitz.Rect(46, 200, 549, 520), stream=buf.getvalue())
    d.set_toc([[1, "Cover Sheet", 1], [1, "Approval Form", 2], [2, "Signature Block", 2], [1, "Appendix A", 3]])
    d.set_page_labels([{"startpage": 0, "prefix": "i-", "style": "r", "firstpagenum": 1}, {"startpage": 1, "prefix": "P-", "style": "D", "firstpagenum": 1}])
    d.save(str(src_pdf))
    d.close()

    win = EPdfMainWindow()
    try:
        win.open_path(src_pdf)
        wm = win.apply_dynamic_diagonal_text_watermark_all_pages(
            "CONFIDENTIAL — HMS R44",
            angle_deg=35.0,
            opacity=0.22,
        )
        assert wm["stamped_page_count"] == 3 and wm["stamp_count"] == 3

        af = win.insert_interactive_acroform_signature_and_text_fields(page_index=1, signer_name="HMS CTO")
        assert af["text_field_count"] == 4
        assert af["signature_field_name"] == "HMS_Digital_Signature"
        assert af["total_widgets_on_page"] >= 5

        opt_pdf = tmp_path / "r44_optimized.pdf"
        opt = win.optimize_pdf_compress_embedded_images_and_report_savings(opt_pdf, jpeg_quality=60, max_image_dim=640)
        assert Path(opt["path"]).is_file()
        assert opt["images_scanned"] >= 1
        assert opt["images_recompressed"] >= 1
        assert opt["saved_bytes"] > 0 and opt["savings_pct"] > 0.0

        outline_json = tmp_path / "r44_outline.json"
        outl = win.extract_pdf_outline_bookmarks_and_page_labels_json(dest_json=outline_json)
        assert outl["bookmark_count"] == 4 and outl["top_level_count"] == 3
        assert len(outl["resolved_page_labels"]) == 3
        assert outline_json.is_file()
    finally:
        win.set_dirty(False)
        win.close()


def test_r44_publi_10up_business_cards_pagination_swatches_and_cmyk_plates(qapp, tmp_path: Path) -> None:
    from hms_office.publi.app import PubliMainWindow

    win = PubliMainWindow()
    try:
        bc = win.generate_business_card_sheet_10up_a4_template(
            company="HMS ENTERPRISE",
            holder_name="Nguyen Hoang Minh",
            title="Chief Solutions Architect",
        )
        assert bc["card_count"] == 10 and bc["cols"] == 2 and bc["rows"] == 5
        assert bc["preflight_issues"] == 0 and bc["preflight_score"] == 100

        pg_ctrl = win.apply_paragraph_keep_with_next_and_widow_orphan_layout(
            keep_with_next_headings=True,
            widow_control=2,
            orphan_control=2,
        )
        assert pg_ctrl["configured_frames"] >= 20
        assert pg_ctrl["heading_frames_protected"] >= 1

        sw = win.build_color_swatch_palette_spec_sheet_page()
        assert sw["swatch_count"] == 6
        assert all(len(s["cmyk_pct"]) == 4 for s in sw["swatches"])

        plates = win.export_publication_cmyk_separation_preview_pngs(tmp_path / "cmyk_plates", page_index=0, width_px=520)
        assert set(plates["plate_paths"].keys()) == {"C", "M", "Y", "K"}
        assert all(Path(p).is_file() and Path(p).stat().st_size > 500 for p in plates["plate_paths"].values())
        assert plates["peak_tac_pct"] > 0.0
    finally:
        win.set_dirty(False)
        win.close()


def test_r44_axess_temporal_history_smells_param_report_and_ddl_replay(qapp, tmp_path: Path) -> None:
    from hms_office.axess.app import AxessMainWindow

    win = AxessMainWindow()
    try:
        tmp = win.create_temporal_history_versioned_table_and_query_as_of(
            "r44_contracts",
            columns=[("client", "TEXT"), ("tier", "TEXT"), ("value_usd", "REAL")],
            seed_rows=[
                {"client": "Acme Corp", "tier": "Gold", "value_usd": 12000.0, "valid_from": "2026-01-01T00:00:00Z"},
                {"client": "Globex", "tier": "Silver", "value_usd": 8500.0, "valid_from": "2026-01-01T00:00:00Z"},
            ],
            as_of_iso="2026-02-01T00:00:00Z",
        )
        assert tmp["current_row_count"] == 2 and tmp["as_of_row_count"] == 2

        # Mutate contract at T2 and query historical state as of T1
        win.db.conn.execute(
            "UPDATE r44_contracts SET tier='Platinum', value_usd=25000.0, valid_from='2026-06-01T00:00:00Z' WHERE client='Acme Corp'"
        )
        win.db.conn.commit()
        as_of_old = win.create_temporal_history_versioned_table_and_query_as_of(
            "r44_contracts",
            columns=[("client", "TEXT"), ("tier", "TEXT"), ("value_usd", "REAL")],
            as_of_iso="2026-03-01T00:00:00Z",
        )
        assert as_of_old["history_row_count"] >= 1
        acme_old = [r for r in as_of_old["as_of_rows"] if r.get("client") == "Acme Corp"]
        assert acme_old and acme_old[0]["tier"] == "Gold" and acme_old[0]["_source"] == "history"

        # Add an intentional unnormalized wide/repeating table and scan smells
        win.db.conn.execute(
            "CREATE TABLE r44_bad_contacts (name TEXT, phone1 TEXT, phone2 TEXT, phone3 TEXT, dept TEXT)"
        )
        for i in range(8):
            win.db.conn.execute(
                "INSERT INTO r44_bad_contacts VALUES (?, '0901', '0902', '0903', 'Sales')", (f"User {i}",)
            )
        win.db.conn.commit()
        smells = win.detect_schema_normalization_and_wide_table_smells(wide_col_threshold=5)
        smell_codes = {s["smell"] for s in smells["smells"]}
        assert "MISSING_PRIMARY_KEY" in smell_codes
        assert "REPEATING_COLUMN_GROUP" in smell_codes
        assert "WIDE_TABLE" in smell_codes

        rep = win.create_saved_parameterized_report_view_and_run(
            "high_value_contracts",
            "SELECT client, tier, value_usd FROM r44_contracts WHERE value_usd >= :min_val ORDER BY value_usd DESC",
            params={"min_val": 10000.0},
            description="Enterprise contracts >= $10k",
        )
        assert rep["row_count"] == 1 and rep["rows"][0]["client"] == "Acme Corp"
        assert rep["numeric_aggregates"]["value_usd"]["sum"] == pytest.approx(25000.0)

        ddl_sql = tmp_path / "r44_full_export.sql"
        exp = win.export_database_full_ddl_and_seed_sql_script(ddl_sql, verify_replay=True)
        assert ddl_sql.is_file() and exp["replay_verified"] is True and exp["table_count"] >= 3
        assert exp["trigger_count"] >= 2 and exp["seed_row_count"] >= 10
    finally:
        win.set_dirty(False)
        win.close()


def test_r44_outlok_ooo_snooze_freebusy_and_phishing_scanner(qapp, tmp_path: Path) -> None:
    import uuid
    from hms_office.outlok.app import OutlokMainWindow

    tag = uuid.uuid4().hex[:8]
    u1, u2, uev = f"r44_m1_{tag}", f"r44_m2_{tag}", f"r44_ev1_{tag}"
    win = OutlokMainWindow()
    try:
        ooo = win.create_out_of_office_auto_responder_schedule_and_simulate(
            start_iso="2026-12-20T00:00:00",
            end_iso="2026-12-28T23:59:59",
            internal_message="On leave; ping Minh on Teams.",
            external_message="Thank you. Out of office until Dec 29.",
            internal_domain="hms.pro.vn",
            exempt_senders=["alerts@hms.pro.vn"],
            test_senders=[
                {"sender": "dev@hms.pro.vn", "received_at": "2026-12-22T10:00:00"},
                {"sender": "dev@hms.pro.vn", "received_at": "2026-12-23T11:00:00"},
                {"sender": "partner@client.com", "received_at": "2026-12-24T09:00:00"},
                {"sender": "alerts@hms.pro.vn", "received_at": "2026-12-24T09:30:00"},
                {"sender": "late@client.com", "received_at": "2026-12-30T09:00:00"},
            ],
        )
        assert ooo["replies_sent"] == 2
        reasons = [s["reason"] for s in ooo["simulations"]]
        assert reasons == ["auto_replied", "already_replied_in_window", "auto_replied", "exempt_sender", "outside_window"]

        c1 = win.store.conn.execute(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_read, flagged, attachments_json) "
            "VALUES (?,'Inbox','Follow-up contract','cfo@hms.pro.vn','me@hms.pro.vn','2026-12-06T08:00:00','Review Q4.',1,0,'[]')",
            (u1,),
        ).lastrowid
        c2 = win.store.conn.execute(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_read, flagged, attachments_json) "
            "VALUES (?,'Inbox','URGENT: Account Suspended','security@hms-login-verify.ru','me@hms.pro.vn','2026-12-06T08:05:00',"
            "'Verify your password at <a href=\"http://185.12.34.56/steal\">https://hms.pro.vn/login</a> immediately.',0,0,'[{\"name\":\"invoice.exe\"}]')",
            (u2,),
        ).lastrowid
        win.store.conn.commit()

        snz = win.create_email_follow_up_snooze_queue_and_wake_due(
            snooze_items=[
                {"message_id": c1, "wake_at_iso": "2026-12-06T09:00:00", "note": "Morning review"},
                {"message_id": c2, "wake_at_iso": "2026-12-08T09:00:00", "note": "Later"},
            ],
            now_iso="2026-12-06T10:00:00",
        )
        assert snz["snoozed_added"] == 2 and snz["woken_count"] >= 1 and snz["still_snoozed_count"] >= 1
        assert c1 in snz["woken_message_ids"]

        win.store.conn.execute(
            "INSERT INTO events(uid, summary, dtstart, dtend, location, description) "
            "VALUES (?,'Architecture Review','2026-12-07T09:00:00','2026-12-07T11:00:00','HQ','R44')",
            (uev,),
        )
        win.store.conn.commit()
        fb_json = tmp_path / "r44_freebusy.json"
        fb = win.export_calendar_free_busy_availability_grid_json(
            "2026-12-07", days=3, work_start_hour=8, work_end_hour=12, slot_minutes=60, dest_json=fb_json
        )
        assert fb["busy_slots"] >= 2 and fb["free_slots"] >= 1 and fb_json.is_file()

        ph = win.run_phishing_and_suspicious_link_security_scanner(trusted_domains=["hms.pro.vn"])
        assert ph["flagged_count"] >= 1 and ph["high_risk_count"] >= 1
        hits = [f for f in ph["findings"] if f["message_id"] == c2]
        assert hits and hits[0]["severity"] == "critical"
        assert any("raw_ip_url" in r for r in hits[0]["reasons"])
        assert any("dangerous_attachment" in r for r in hits[0]["reasons"])
    finally:
        try:
            win.store.conn.execute("DELETE FROM messages WHERE uid IN (?, ?)", (u1, u2))
            win.store.conn.execute("DELETE FROM events WHERE uid = ?", (uev,))
            win.store.conn.execute("DELETE FROM snooze_queue WHERE message_id IN (?, ?)", (c1, c2))
            win.store.conn.commit()
        except Exception:
            pass
        win.close()


def test_r44_onote_kanban_action_tracker_static_wiki_and_tag_taxonomy(qapp, tmp_path: Path) -> None:
    from hms_office.onote.app import ONoteMainWindow

    win = ONoteMainWindow()
    try:
        kb = win.create_kanban_sprint_board_structured_page("Sprint 44 Parity Board")
        assert kb["column_count"] == 4 and kb["total_cards"] == 5 and kb["done_points"] == 8

        trk = win.extract_all_notebook_action_items_to_master_tracker_page(page_title="Master Action Tracker R44")
        assert trk["open_count"] >= 4 and trk["done_count"] >= 1 and trk["total_items"] >= 5

        wiki_dir = tmp_path / "r44_wiki"
        wiki = win.export_notebook_section_to_static_wiki_html_site(wiki_dir)
        assert Path(wiki["index_path"]).is_file() and wiki["page_count"] >= 2
        idx_html = Path(wiki["index_path"]).read_text(encoding="utf-8")
        assert "Sprint 44 Parity Board" in idx_html and "filterNav" in idx_html

        tax = win.compute_notebook_tag_taxonomy_and_word_frequency_stats(top_n=10)
        assert tax["unique_tag_count"] >= 3 and tax["total_words"] >= 20
        assert len(tax["top_words"]) >= 3 and tax["estimated_reading_minutes"] > 0.0
    finally:
        win.set_dirty(False)
        win.close()
