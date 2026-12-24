"""Round 33 REA-driven Office 16 / Pro parity test suite across all 8 HMS applications."""
from __future__ import annotations

import json
from pathlib import Path
import sqlite3
import zipfile

import fitz
from PySide6.QtCore import QBuffer, QIODevice, QRectF
from PySide6.QtGui import QColor, QImage, QPainter
from PySide6.QtWidgets import QApplication

import hms_excel_core
from hms_office.axess.app import AxessMainWindow
from hms_office.epdf.app import EPdfMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.ppoint.canvas import paint_slide
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def _app() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _make_sample_png_bytes(w: int = 96, h: int = 64, hex_color: str = "#185ABD") -> bytes:
    img = QImage(w, h, QImage.Format.Format_ARGB32)
    img.fill(QColor(hex_color))
    buf = QBuffer()
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    img.save(buf, "PNG")
    return bytes(buf.data())


def test_r33_ecell_content_status_geometry_pivot_filter_recovery_and_sheet_sync(tmp_path: Path) -> None:
    wb = hms_excel_core.PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "HMS R33 Excel 16 Parity")
    wb.set_document_property("content_status", "Final")
    wb.set_document_property("language", "vi-VN")
    wb.set_document_property("version", "3.3")
    wb.set_workbook_geometry_and_recovery_flags(
        show_pivot_chart_filter=True,
        publish_items=True,
        window_minimized=True,
        window_x=390,
        window_y=420,
        window_width=21600,
        window_height=11295,
        concurrent_manual_count=4,
        repair_load=True,
        crash_save=True,
        data_extract_load=True,
    )
    wb.set_sheet_publish_and_sync(
        "Sheet1",
        published=False,
        sync_horizontal=True,
        sync_vertical=True,
        sync_ref="B2",
    )

    out = tmp_path / "r33_ecell.xlsx"
    wb.save_xlsx(str(out))

    with zipfile.ZipFile(out, "r") as zf:
        core_xml = zf.read("docProps/core.xml").decode("utf-8")
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        sh_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")

    assert "<cp:contentStatus>Final</cp:contentStatus>" in core_xml
    assert "<dc:language>vi-VN</dc:language>" in core_xml
    assert "<cp:version>3.3</cp:version>" in core_xml
    assert 'showPivotChartFilter="1"' in wb_xml
    assert 'publishItems="1"' in wb_xml
    assert 'minimized="1"' in wb_xml
    assert 'xWindow="390"' in wb_xml
    assert 'windowWidth="21600"' in wb_xml
    assert 'concurrentManualCount="4"' in wb_xml
    assert 'repairLoad="1"' in wb_xml
    assert 'crashSave="1"' in wb_xml
    assert 'dataExtractLoad="1"' in wb_xml
    assert 'published="0"' in sh_xml
    assert 'syncHorizontal="1"' in sh_xml
    assert 'syncVertical="1"' in sh_xml
    assert 'syncRef="B2"' in sh_xml

    wb2 = hms_excel_core.PyWorkbook()
    wb2.load_xlsx(str(out))
    props = wb2.get_document_properties()
    assert props["content_status"] == "Final"
    assert props["language"] == "vi-VN"
    assert props["version"] == "3.3"
    geo = wb2.get_workbook_geometry_and_recovery_flags()
    assert geo["show_pivot_chart_filter"] is True
    assert geo["publish_items"] is True
    assert geo["window_minimized"] is True
    assert geo["window_x"] == 390
    assert geo["window_y"] == 420
    assert geo["window_width"] == 21600
    assert geo["window_height"] == 11295
    assert geo["concurrent_manual_count"] == 4
    assert geo["repair_load"] is True
    assert geo["crash_save"] is True
    assert geo["data_extract_load"] is True
    sync = wb2.get_sheet_publish_and_sync("Sheet1")
    assert sync == {
        "published": False,
        "sync_horizontal": True,
        "sync_vertical": True,
        "sync_ref": "B2",
    }


def test_r33_edoc_underline_color_autospacing_bookfold_rev_embed_sys_and_grid_origin(tmp_path: Path) -> None:
    _app()
    win = WerdMainWindow()
    try:
        win.editor.setPlainText("HMS R33 Red Underline & AutoSpacing")
        win.set_paragraph_auto_spacing(space_before_auto=True, space_after_auto=True)
        ul_res = win.set_selection_underline_color("#FF0000", underline_style="single")
        assert ul_res["underline_color"] == "#FF0000"
        win.set_document_publishing_options(embed_truetype_fonts=True, save_subset_fonts=False)
        win.set_document_grid_and_style_links(grid_origin_not_margin=True)
        cfg = win.set_document_bookfold_rev_embed_sys_and_grid_origin(
            embed_system_fonts=True,
            book_fold_rev_printing=True,
            drawing_grid_h_origin_twips=720,
            drawing_grid_v_origin_twips=1080,
            no_line_breaks_before="([",
            no_line_breaks_after=")].,",
            strict_first_and_last_chars=True,
            do_not_shade_form_data=True,
        )
        assert cfg["embed_system_fonts"] is True
        assert cfg["book_fold_rev_printing"] is True
        assert cfg["drawing_grid_h_origin_twips"] == 720
        assert cfg["drawing_grid_v_origin_twips"] == 1080

        out = tmp_path / "r33_edoc.docx"
        win.on_save_file(out)

        with zipfile.ZipFile(out, "r") as zf:
            sxml = zf.read("word/settings.xml").decode("utf-8")
            dxml = zf.read("word/document.xml").decode("utf-8")

        assert "<w:embedTrueTypeFonts/><w:embedSystemFonts/>" in sxml
        assert "<w:bookFoldRevPrinting/>" in sxml
        assert '<w:drawingGridHorizontalOrigin w:val="720"/>' in sxml
        assert '<w:drawingGridVerticalOrigin w:val="1080"/>' in sxml
        assert "<w:doNotShadeFormData/>" in sxml
        assert "<w:strictFirstAndLastChars/>" in sxml
        assert 'w:beforeAutospacing="1"' in dxml
        assert 'w:afterAutospacing="1"' in dxml
        assert 'w:color="FF0000"' in dxml

        win2 = WerdMainWindow()
        try:
            win2.on_load_file(out)
            back = win2.get_document_bookfold_rev_embed_sys_and_grid_origin()
            assert back["embed_system_fonts"] is True
            assert back["book_fold_rev_printing"] is True
            assert back["drawing_grid_h_origin_twips"] == 720
            assert back["drawing_grid_v_origin_twips"] == 1080
            assert back["no_line_breaks_before"] == "(["
            assert back["no_line_breaks_after"] == ")].,"
            assert back["strict_first_and_last_chars"] is True
            assert back["do_not_shade_form_data"] is True
            blk0 = win2.editor.document().firstBlock()
            bf0 = blk0.blockFormat()
            assert bool(bf0.property(0x100000 + 90)) is True
            assert bool(bf0.property(0x100000 + 91)) is True
            frag_it = blk0.begin()
            assert not frag_it.atEnd()
            assert str(frag_it.fragment().charFormat().property(0x100000 + 92)) == "#FF0000"
        finally:
            win2.close()
    finally:
        win.close()


def test_r33_eshow_remove_pii_text_outline_glow_indent_bullet_start_char_and_hidden_shape(tmp_path: Path) -> None:
    _app()
    win = PPointMainWindow()
    try:
        win.set_deck_remove_personal_info(True)
        sl = win._deck["slides"][0]
        sl["elements"] = [
            {
                "id": "el_main",
                "kind": "roundRect",
                "x_pt": 50.0,
                "y_pt": 50.0,
                "w_pt": 460.0,
                "h_pt": 150.0,
                "text": "HMS R33 Text Outline & Glow\nNumbered StartAt 5",
                "font_family": "Segoe UI",
                "font_size_pt": 22.0,
                "bold": True,
                "text_color": "#0F172A",
                "fill_color": "#EFF6FF",
                "stroke_color": "#185ABD",
                "stroke_pt": 2.0,
                "align": "left",
            },
            {
                "id": "el_hidden",
                "kind": "rect",
                "x_pt": 560.0,
                "y_pt": 50.0,
                "w_pt": 220.0,
                "h_pt": 100.0,
                "text": "Hidden Layer Shape",
                "fill_color": "#FEE2E2",
                "stroke_color": "#DC2626",
                "stroke_pt": 2.0,
            },
            {
                "id": "el_stars",
                "kind": "textbox",
                "x_pt": 50.0,
                "y_pt": 230.0,
                "w_pt": 460.0,
                "h_pt": 120.0,
                "text": "Custom Star Bullet Alpha\nCustom Star Bullet Beta",
                "font_family": "Segoe UI",
                "font_size_pt": 18.0,
                "text_color": "#1E293B",
                "align": "left",
            },
        ]
        win.set_element_text_outline_and_glow(
            text_outline_color="#CC0000",
            text_outline_pt=1.5,
            text_glow_color="#FFCC00",
            text_glow_radius_pt=8.0,
            element_id="el_main",
        )
        win.set_element_indent_and_bullet_options(
            list_kind="numbered",
            bullet_start_at=5,
            para_left_indent_pt=42.0,
            para_first_line_indent_pt=-24.0,
            para_def_tab_sz_pt=54.0,
            element_id="el_main",
        )
        win.set_element_visibility_and_aspect_lock(
            lock_aspect_ratio=True,
            text_upright=True,
            element_id="el_main",
        )
        win.set_element_visibility_and_aspect_lock(hidden=True, element_id="el_hidden")
        win.set_element_indent_and_bullet_options(list_kind="bullet", bullet_char="★", element_id="el_stars")

        # Verify canvas renders cleanly & genuinely skips hidden shape
        img = QImage(960, 540, QImage.Format.Format_ARGB32)
        img.fill(QColor("#FFFFFF"))
        p = QPainter(img)
        try:
            paint_slide(p, QRectF(0.0, 0.0, 960.0, 540.0), sl, 960.0, 540.0, {})
        finally:
            p.end()
        # Pixel inside el_hidden (560..780, 50..150) must stay white (#FFFFFF), proving hidden skip works
        hidden_center = img.pixelColor(670, 100)
        assert hidden_center.name().upper() == "#FFFFFF"

        out = tmp_path / "r33_eshow.pptx"
        win.on_save_file(out)

        with zipfile.ZipFile(out, "r") as zf:
            pxml = zf.read("ppt/presentation.xml").decode("utf-8")
            s1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")

        assert 'removePersonalInfoOnSave="1"' in pxml
        assert '<a:spLocks noChangeAspect="1"/>' in s1
        assert 'hidden="1"' in s1
        assert 'upright="1"' in s1
        assert 'startAt="5"' in s1
        assert '<a:buChar char="★"/>' in s1
        assert '<a:ln w="19050"><a:solidFill><a:srgbClr val="CC0000"/></a:solidFill></a:ln><a:solidFill>' in s1
        assert '<a:glow rad="101600"><a:srgbClr val="FFCC00"><a:alpha val="60000"/></a:srgbClr></a:glow>' in s1

        win2 = PPointMainWindow()
        try:
            win2.on_load_file(out)
            assert win2._deck["remove_personal_info_on_save"] is True
            els = win2._deck["slides"][0]["elements"]
            assert len(els) == 3
            assert els[0]["text_outline_color"] == "#CC0000"
            assert abs(els[0]["text_outline_pt"] - 1.5) < 0.1
            assert els[0]["text_glow_color"] == "#FFCC00"
            assert abs(els[0]["text_glow_radius_pt"] - 8.0) < 0.1
            assert els[0]["bullet_start_at"] == 5
            assert els[0]["lock_aspect_ratio"] is True
            assert els[0]["text_upright"] is True
            assert els[1]["hidden"] is True
            assert els[2]["bullet_char"] == "★"
        finally:
            win2.close()
    finally:
        win.close()


def test_r33_epdf_compare_diff_header_footer_extract_images_and_wcag_audit(tmp_path: Path) -> None:
    _app()
    pdf_a = tmp_path / "doc_a.pdf"
    pdf_b = tmp_path / "doc_b.pdf"
    png_bytes = _make_sample_png_bytes(64, 48, "#185ABD")

    d1 = fitz.open()
    p1 = d1.new_page(width=595, height=842)
    p1.insert_text((72, 120), "HMS-EPDF Round 33 Report\nSection 1: Overview\nTotal Revenue: 100M", fontsize=12)
    p1.insert_image(fitz.Rect(72, 200, 168, 272), stream=png_bytes)
    p2 = d1.new_page(width=595, height=842)
    p2.insert_text((72, 120), "Section 2: Unchanged Appendix", fontsize=12)
    d1.set_metadata({"title": "HMS R33 Spec"})
    d1.set_toc([[1, "Overview", 1], [1, "Appendix", 2]])
    d1.save(str(pdf_a))
    d1.close()

    d2 = fitz.open()
    q1 = d2.new_page(width=595, height=842)
    q1.insert_text((72, 120), "HMS-EPDF Round 33 Report\nSection 1: Overview\nTotal Revenue: 145M", fontsize=12)
    q2 = d2.new_page(width=595, height=842)
    q2.insert_text((72, 120), "Section 2: Unchanged Appendix", fontsize=12)
    d2.save(str(pdf_b))
    d2.close()

    win = EPdfMainWindow()
    try:
        win.open_path(pdf_a)
        diff = win.compare_pdf_text_diff(pdf_b)
        assert diff["left_pages"] == 2
        assert diff["right_pages"] == 2
        assert diff["changed_pages"] == 1
        assert diff["identical"] is False
        assert diff["pages"][0]["changed"] is True
        assert diff["pages"][1]["changed"] is False

        hf = win.insert_header_footer_stamps(
            left_header="HMS-OFFICE PRO",
            right_header="Date: {date}",
            center_footer="Page {page} of {pages}",
        )
        assert hf["page_count"] == 2
        assert hf["stamps_applied"] == 6
        txt_p1 = win.engine._doc[0].get_text("text")
        assert "HMS-OFFICE PRO" in txt_p1
        assert "Page 1 of 2" in txt_p1

        img_dir = tmp_path / "extracted_imgs"
        imgs = win.extract_embedded_images(img_dir, min_width=16, min_height=16)
        assert imgs["image_count"] == 1
        assert imgs["images"][0]["width"] == 64
        assert Path(imgs["images"][0]["path"]).exists()

        wcag = win.audit_pdf_accessibility_wcag()
        assert wcag["checks"]["has_title"] is True
        assert wcag["checks"]["has_bookmarks"] is True
        assert wcag["checks"]["has_text_layer"] is True
        assert wcag["accessibility_score"] >= 55
        assert "is_tagged" in wcag["issues"]
    finally:
        win.close()


def test_r33_eprint_business_card_sheet_styles_flipbook_and_align_distribute(tmp_path: Path) -> None:
    _app()
    win = PubliMainWindow()
    try:
        bc = win.generate_business_card_sheet_template(
            full_name="Tran Minh Khoi",
            job_title="Principal Architect",
            company="HMS Engineering",
            accent_hex="#0F766E",
        )
        assert bc["width_mm"] == 210.0
        assert bc["height_mm"] == 297.0
        assert bc["card_count"] == 10
        assert bc["crop_marks"] == 18

        st = win.create_and_apply_paragraph_style(
            "CardTitle",
            font_family="Georgia",
            font_size_pt=14.0,
            bold=True,
            text_color="#0F766E",
            align="center",
            apply_to_frame_ids=["bc_name_1", "bc_name_2"],
        )
        assert st["applied_count"] == 2
        frames_p0 = win._pub_doc["pages"][0]["frames"]
        by_id = {f["id"]: f for f in frames_p0}
        assert by_id["bc_name_1"]["font_family"] == "Georgia"
        assert by_id["bc_name_2"]["align"] == "center"

        # Add 3 misaligned test boxes and align+distribute them
        frames_p0.extend([
            {"id": "ad1", "kind": "rect", "x_mm": 20.0, "y_mm": 10.0, "w_mm": 20.0, "h_mm": 10.0, "fill_color": "#DBEAFE"},
            {"id": "ad2", "kind": "rect", "x_mm": 50.0, "y_mm": 25.0, "w_mm": 20.0, "h_mm": 10.0, "fill_color": "#DBEAFE"},
            {"id": "ad3", "kind": "rect", "x_mm": 140.0, "y_mm": 40.0, "w_mm": 20.0, "h_mm": 10.0, "fill_color": "#DBEAFE"},
        ])
        ad = win.align_and_distribute_frames(["ad1", "ad2", "ad3"], align="top", distribute="horizontal")
        assert ad["aligned_count"] == 3
        ad_map = {f["id"]: f for f in ad["frames"]}
        assert ad_map["ad1"]["y_mm"] == 10.0
        assert ad_map["ad2"]["y_mm"] == 10.0
        assert ad_map["ad3"]["y_mm"] == 10.0
        assert abs(ad_map["ad2"]["x_mm"] - 80.0) < 0.05

        flip_html = tmp_path / "flipbook.html"
        fb = win.export_publication_html_flipbook(flip_html, title="HMS Business Cards")
        assert fb["page_count"] == 1
        assert fb["bytes"] > 2000
        raw_html = flip_html.read_text(encoding="utf-8")
        assert "data:image/png;base64," in raw_html
        assert "HMS Business Cards" in raw_html
    finally:
        win.close()


def test_r33_edata_schema_diff_profiler_sql_dump_and_audit_triggers(tmp_path: Path) -> None:
    _app()
    db1_path = tmp_path / "primary.db"
    db2_path = tmp_path / "target.db"

    c2 = sqlite3.connect(str(db2_path))
    c2.executescript(
        """
        CREATE TABLE orders (id INTEGER PRIMARY KEY, customer TEXT, amount REAL, region TEXT);
        CREATE TABLE shipments (id INTEGER PRIMARY KEY, order_id INTEGER, status TEXT);
        CREATE INDEX idx_orders_region ON orders(region);
        """
    )
    c2.commit()
    c2.close()

    win = AxessMainWindow(db_path=db1_path)
    try:
        win.db.conn.executescript(
            """
            CREATE TABLE orders (id INTEGER PRIMARY KEY, customer TEXT, amount REAL);
            INSERT INTO orders VALUES (1, 'Alice', 100.0);
            INSERT INTO orders VALUES (2, 'Bob', 200.0);
            INSERT INTO orders VALUES (3, 'Alice', 300.0);
            INSERT INTO orders VALUES (4, NULL, 400.0);
            """
        )
        win.db.conn.commit()

        diff = win.diff_database_schema(db2_path)
        assert diff["identical"] is False
        assert "shipments" in diff["tables_only_in_other"]
        assert "region" in diff["column_diffs"]["orders"]["added_in_other"]
        assert "idx_orders_region" in diff["indexes_only_in_other"]
        assert any("ALTER TABLE" in s and "region" in s for s in diff["migration_ddl"])

        prof = win.profile_table_statistics("orders")
        assert prof["row_count"] == 4
        col_map = {c["column"]: c for c in prof["columns"]}
        assert col_map["customer"]["null_count"] == 1
        assert col_map["customer"]["null_pct"] == 25.0
        assert col_map["customer"]["top_values"][0]["value"] == "Alice"
        assert col_map["amount"]["numeric_stats"]["mean"] == 250.0
        assert col_map["amount"]["numeric_stats"]["min"] == 100.0
        assert col_map["amount"]["numeric_stats"]["max"] == 400.0

        dump_sql = tmp_path / "orders_dump.sql"
        dmp = win.export_table_sql_dump("orders", dump_sql, include_schema=True, batch_size=2)
        assert dmp["row_count"] == 4
        assert dmp["insert_statements"] == 2
        sql_txt = dump_sql.read_text(encoding="utf-8")
        assert "CREATE TABLE orders" in sql_txt
        assert "INSERT INTO" in sql_txt

        # Verify dump restores cleanly into a fresh SQLite DB
        c_restore = sqlite3.connect(":memory:")
        c_restore.executescript(sql_txt)
        assert c_restore.execute("SELECT COUNT(*) FROM orders").fetchone()[0] == 4
        c_restore.close()

        aud = win.create_audit_trail_triggers("orders")
        assert len(aud["triggers"]) == 3
        win.db.conn.execute("INSERT INTO orders VALUES (5, 'Cara', 550.0)")
        win.db.conn.execute("UPDATE orders SET amount=600.0 WHERE id=5")
        win.db.conn.execute("DELETE FROM orders WHERE id=5")
        win.db.conn.commit()
        logs = win.db.conn.execute("SELECT action, old_row_json, new_row_json FROM _hms_audit_log ORDER BY id ASC").fetchall()
        assert [r[0] for r in logs] == ["INSERT", "UPDATE", "DELETE"]
        assert json.loads(logs[0][2])["customer"] == "Cara"
        assert json.loads(logs[1][1])["amount"] == 550.0
        assert json.loads(logs[1][2])["amount"] == 600.0
        assert json.loads(logs[2][1])["id"] == 5
    finally:
        win.close()


def test_r33_email_ooo_ics_invite_focused_inbox_and_autoarchive(tmp_path: Path) -> None:
    _app()
    win = OutlokMainWindow(db_path=tmp_path / "mail.db")
    try:
        # 1. Out-of-Office Auto-Reply with idempotent once-per-sender guard
        win.set_out_of_office_auto_reply(
            enabled=True,
            start_iso="2026-12-01T00:00:00",
            end_iso="2026-12-10T23:59:59",
            subject_prefix="OOO: ",
            body="Away until Dec 11.",
            external_enabled=False,
        )
        r_ext = win.evaluate_out_of_office_reply("partner@external.org", "Hello", now_iso="2026-12-05T10:00:00")
        assert r_ext["should_reply"] is False
        assert r_ext["reason"] == "external_disabled"

        r_int1 = win.evaluate_out_of_office_reply("lead@hms.pro.vn", "Q4 Signoff", now_iso="2026-12-05T10:00:00")
        assert r_int1["should_reply"] is True
        assert r_int1["subject"] == "OOO: Q4 Signoff"

        r_int2 = win.evaluate_out_of_office_reply("lead@hms.pro.vn", "Second Ping", now_iso="2026-12-05T11:00:00")
        assert r_int2["should_reply"] is False
        assert r_int2["reason"] == "already_replied"

        # 2. RFC 5545 METHOD:REQUEST ICS invite
        ics_path = tmp_path / "kickoff.ics"
        inv = win.generate_ics_calendar_invite(
            ics_path,
            summary="HMS R33 Launch Review",
            dtstart="2026-12-08T09:00:00",
            dtend="2026-12-08T10:00:00",
            organizer_email="pm@hms.pro.vn",
            attendee_emails=["eng1@hms.pro.vn", "qa@hms.pro.vn"],
            location="Room A1",
            description="Final release signoff",
        )
        assert inv["attendee_count"] == 2
        ics_txt = ics_path.read_text(encoding="utf-8")
        assert "METHOD:REQUEST" in ics_txt
        assert "ATTENDEE;ROLE=REQ-PARTICIPANT;RSVP=TRUE:mailto:eng1@hms.pro.vn" in ics_txt
        ev_cnt = win.store.conn.execute("SELECT COUNT(*) FROM events WHERE uid=?", (inv["uid"],)).fetchone()[0]
        assert ev_cnt == 1

        # 3. Focused vs Other Inbox Triage + AutoArchive
        win.store.conn.execute("DELETE FROM messages")
        win.store.conn.execute("INSERT INTO contacts(full_name, email) VALUES ('Director', 'vip@hms.pro.vn')")
        win.store.conn.execute(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, flagged) VALUES (?,?,?,?,?,?,?,?)",
            ("m1", "Inbox", "URGENT: Invoice Approval", "vip@hms.pro.vn", "me@hms.local", "2026-12-04", "Please review ASAP", 1),
        )
        win.store.conn.execute(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, flagged) VALUES (?,?,?,?,?,?,?,?)",
            ("m2", "Inbox", "Weekly Sale Digest", "noreply@promo.example", "me@hms.local", "2026-06-01", "Click unsubscribe anytime", 0),
        )
        win.store.conn.commit()

        triage = win.classify_and_triage_inbox_priority()
        assert triage["focused_count"] == 1
        assert triage["other_count"] == 1
        assert triage["focused"][0]["sender"] == "vip@hms.pro.vn"
        assert triage["other"][0]["sender"] == "noreply@promo.example"

        arch_dry = win.archive_old_messages(older_than_days=90, dry_run=True, reference_iso="2026-12-05")
        assert arch_dry["candidates_found"] == 1
        assert arch_dry["archived_count"] == 0
        arch_run = win.archive_old_messages(older_than_days=90, dry_run=False, reference_iso="2026-12-05")
        assert arch_run["archived_count"] == 1
        archived_cnt = win.store.conn.execute("SELECT COUNT(*) FROM messages WHERE folder='Archive'").fetchone()[0]
        assert archived_cnt == 1
    finally:
        win.close()


def test_r33_enote_backlinks_cornell_kanban_and_html_wiki(tmp_path: Path) -> None:
    _app()
    win = ONoteMainWindow()
    try:
        win._nb = {
            "title": "HMS R33 Engineering Wiki",
            "sections": [
                {
                    "title": "Architecture",
                    "color": "#185ABD",
                    "pages": [
                        {
                            "id": "p_hub",
                            "title": "Core Engine",
                            "blocks": [
                                {
                                    "id": "b1",
                                    "kind": "text",
                                    "x": 24,
                                    "y": 24,
                                    "w": 500,
                                    "h": 120,
                                    "text": "See [[OOXML Pipeline]] and [[Missing Spec]].\n[x] Ship R33 Rust core\n[~] Verify visual PNGs\n[ ] Publish release notes",
                                }
                            ],
                        },
                        {
                            "id": "p_pipe",
                            "title": "OOXML Pipeline",
                            "blocks": [
                                {
                                    "id": "b2",
                                    "kind": "text",
                                    "x": 24,
                                    "y": 24,
                                    "w": 500,
                                    "h": 100,
                                    "text": "Back to [[Core Engine]].\n[x] Validate Word & PPT XML",
                                }
                            ],
                        },
                        {
                            "id": "p_orphan",
                            "title": "Scratchpad",
                            "blocks": [{"id": "b3", "kind": "text", "x": 24, "y": 24, "w": 400, "h": 80, "text": "Unlinked notes"}],
                        },
                    ],
                }
            ],
        }

        graph = win.compute_notebook_backlinks_graph()
        assert graph["node_count"] == 3
        assert graph["edge_count"] == 2
        assert graph["backlinks"]["OOXML Pipeline"] == ["Core Engine"]
        assert graph["backlinks"]["Core Engine"] == ["OOXML Pipeline"]
        assert graph["orphans"] == ["Scratchpad"]
        assert graph["unresolved_links"] == ["Missing Spec"]

        cornell = win.create_cornell_study_note_page("DrawingML Text Effects", course="Office 16 Internals")
        assert cornell["block_count"] == 4
        assert "DrawingML Text Effects" in cornell["title"]

        kanban = win.run_task_kanban_rollup()
        assert kanban["total_tasks"] == 4
        assert kanban["todo_count"] == 1
        assert kanban["in_progress_count"] == 1
        assert kanban["done_count"] == 2
        assert kanban["completion_pct"] == 50.0

        wiki_path = tmp_path / "hms_wiki.html"
        wiki = win.export_notebook_self_contained_html_wiki(wiki_path)
        assert wiki["page_count"] == 4
        raw = wiki_path.read_text(encoding="utf-8")
        assert 'class="wikilink"' in raw
        assert "DrawingML Text Effects" in raw
        assert 'id="q"' in raw
    finally:
        win.close()
