"""Round 30 REA parity tests across all 8 HMS-ESUITE apps (zero overlap with Rounds 1-29)."""

from __future__ import annotations

import base64
import json
from pathlib import Path
import sqlite3
import zipfile

import fitz
import pytest
from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QRectF
from PySide6.QtGui import QColor, QImage, QPainter, QTextCursor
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


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _make_sample_png_bytes(w: int = 120, h: int = 80) -> bytes:
    img = QImage(w, h, QImage.Format.Format_ARGB32)
    img.fill(QColor("#EFF6FF"))
    p = QPainter(img)
    p.fillRect(0, 0, w // 2, h // 2, QColor("#185ABD"))
    p.fillRect(w // 2, h // 2, w // 2, h // 2, QColor("#C43E1C"))
    p.fillRect(w // 4, h // 4, w // 2, h // 2, QColor("#0F766E"))
    p.end()
    ba = QByteArray()
    buf = QBuffer(ba)
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    img.save(buf, "PNG")
    buf.close()
    return bytes(ba)


def test_r30_ecell_calc_pr_sheet_pr_and_ignored_errors_roundtrip(tmp_path: Path) -> None:
    wb = hms_excel_core.PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "Metric")
    wb.set_cell_input("Sheet1", 1, 1, "'00123")
    wb.set_workbook_calc_options(
        full_precision=False,
        force_full_calc=True,
        concurrent_calc=False,
        save_external_link_values=False,
        check_compatibility=True,
        refresh_all_connections=True,
    )
    wb.set_sheet_calc_options(
        "Sheet1",
        enable_format_conditions_calc=False,
        transition_evaluation=True,
        transition_entry=True,
    )
    wb.set_ignored_errors(
        "Sheet1",
        [
            {"sqref": "B2", "number_stored_as_text": True, "eval_error": True},
            {"sqref": "C2:C10", "formula": True, "two_digit_text_year": True},
        ],
    )
    out_xlsx = tmp_path / "r30_ecell.xlsx"
    wb.save_xlsx(str(out_xlsx))

    with zipfile.ZipFile(out_xlsx, "r") as zf:
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        sh_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
    assert 'saveExternalLinkValues="0"' in wb_xml
    assert 'checkCompatibility="1"' in wb_xml
    assert 'refreshAllConnections="1"' in wb_xml
    assert 'fullPrecision="0"' in wb_xml
    assert 'forceFullCalc="1"' in wb_xml
    assert 'concurrentCalc="0"' in wb_xml
    assert 'enableFormatConditionsCalculation="0"' in sh_xml
    assert 'transitionEvaluation="1"' in sh_xml
    assert 'transitionEntry="1"' in sh_xml
    assert '<ignoredErrors><ignoredError sqref="B2" evalError="1" numberStoredAsText="1"/>' in sh_xml

    wb2 = hms_excel_core.PyWorkbook.from_xlsx(str(out_xlsx))
    wc = wb2.get_workbook_calc_options()
    assert wc["full_precision"] is False
    assert wc["force_full_calc"] is True
    assert wc["concurrent_calc"] is False
    assert wc["save_external_link_values"] is False
    assert wc["check_compatibility"] is True
    assert wc["refresh_all_connections"] is True
    sc = wb2.get_sheet_calc_options("Sheet1")
    assert sc["enable_format_conditions_calc"] is False
    assert sc["transition_evaluation"] is True
    assert sc["transition_entry"] is True
    ies = wb2.get_ignored_errors("Sheet1")
    assert len(ies) == 2
    assert ies[0]["sqref"] == "B2" and ies[0]["number_stored_as_text"] is True and ies[0]["eval_error"] is True
    assert ies[1]["sqref"] == "C2:C10" and ies[1]["formula"] is True and ies[1]["two_digit_text_year"] is True


def test_r30_edoc_publishing_settings_rev_view_noproof_and_bidi_table_roundtrip(
    qapp: QApplication, tmp_path: Path
) -> None:
    win = WerdMainWindow()
    try:
        win.load_document_model(
            {
                "blocks": [
                    {
                        "kind": "paragraph",
                        "runs": [
                            {"text": "HMS R30 NoProof"},
                            {"text": " 2026"},
                        ],
                    },
                    {
                        "kind": "table",
                        "rows": [
                            [{"text": "Col1", "bold": True}, {"text": "Col2", "bold": True}],
                            [{"text": "V1"}, {"text": "V2"}],
                        ],
                    },
                ]
            }
        )
        pub = win.set_document_publishing_options(
            do_not_display_page_boundaries=True,
            embed_truetype_fonts=True,
            save_subset_fonts=True,
            borders_do_not_surround_header=True,
            borders_do_not_surround_footer=True,
            decimal_symbol=",",
            list_separator=";",
        )
        assert pub["embed_truetype_fonts"] is True and pub["decimal_symbol"] == ","
        rv = win.set_revision_view_filters(hide_ins_del=True, hide_formatting=True, hide_comments=False)
        assert rv == {"hide_ins_del": True, "hide_formatting": True, "hide_comments": False}

        # Select first phrase and apply noProof, then second phrase with combineBrackets='round'
        cur = win.editor.textCursor()
        cur.setPosition(0)
        cur.setPosition(15, QTextCursor.MoveMode.KeepAnchor)
        win.editor.setTextCursor(cur)
        r1 = win.set_run_no_proof_and_combine(no_proof=True)
        assert r1["no_proof"] is True

        cur.setPosition(16)
        cur.setPosition(20, QTextCursor.MoveMode.KeepAnchor)
        win.editor.setTextCursor(cur)
        r2 = win.set_run_no_proof_and_combine(combine_brackets="round")
        assert r2["combine_brackets"] == "round"

        ti = win.set_table_indent_and_bidi(indent_twips=720, bidi_visual=True)
        assert ti == {"indent_twips": 720, "bidi_visual": True}

        out_docx = tmp_path / "r30_edoc.docx"
        win.on_save_file(out_docx)

        with zipfile.ZipFile(out_docx, "r") as zf:
            sxml = zf.read("word/settings.xml").decode("utf-8")
            dxml = zf.read("word/document.xml").decode("utf-8")
        assert "<w:doNotDisplayPageBoundaries/>" in sxml
        assert "<w:embedTrueTypeFonts/>" in sxml
        assert "<w:saveSubsetFonts/>" in sxml
        assert "<w:bordersDoNotSurroundHeader/>" in sxml
        assert "<w:bordersDoNotSurroundFooter/>" in sxml
        assert '<w:revisionView w:markup="1" w:comments="1" w:insDel="0" w:formatting="0"/>' in sxml
        assert '<w:decimalSymbol w:val=","/>' in sxml
        assert '<w:listSeparator w:val=";"/>' in sxml
        assert "<w:noProof/>" in dxml
        assert '<w:eastAsianLayout w:combine="1" w:combineBrackets="round"/>' in dxml
        assert "<w:bidiVisual/>" in dxml
        assert '<w:tblInd w:w="720" w:type="dxa"/>' in dxml

        win2 = WerdMainWindow()
        try:
            win2.on_load_file(out_docx)
            pub2 = win2.get_document_publishing_options()
            assert pub2["do_not_display_page_boundaries"] is True
            assert pub2["embed_truetype_fonts"] is True
            assert pub2["save_subset_fonts"] is True
            assert pub2["borders_do_not_surround_header"] is True
            assert pub2["borders_do_not_surround_footer"] is True
            assert pub2["decimal_symbol"] == ","
            assert pub2["list_separator"] == ";"
            assert win2.get_revision_view_filters() == {"hide_ins_del": True, "hide_formatting": True, "hide_comments": False}
            m2 = win2.to_document_model()
            p0 = next(b for b in m2["blocks"] if b["kind"] == "paragraph")
            assert any(r.get("no_proof") for r in p0["runs"])
            assert any(r.get("east_asian_combine_brackets") == "round" for r in p0["runs"])
            tbl = next(b for b in m2["blocks"] if b["kind"] == "table")
            assert tbl["indent_twips"] == 720
            assert tbl["bidi_visual"] is True
        finally:
            win2.close()
    finally:
        win.close()


def test_r30_eshow_image_fx_compound_line_bullet_style_and_view_comments(
    qapp: QApplication, tmp_path: Path
) -> None:
    win = PPointMainWindow()
    try:
        png_b64 = base64.b64encode(_make_sample_png_bytes(160, 100)).decode("ascii")
        win._deck["media"] = {"image1.png": png_b64}
        sl = win._cur_slide()
        sl["elements"] = [
            {
                "id": "r30_box",
                "kind": "roundRect",
                "x_pt": 50.0,
                "y_pt": 50.0,
                "w_pt": 420.0,
                "h_pt": 150.0,
                "text": "First Bullet Point\nSecond Bullet Point",
                "font_size_pt": 20.0,
                "fill_color": "#FFFFFF",
                "stroke_color": "#185ABD",
                "stroke_pt": 4.5,
            },
            {
                "id": "r30_img",
                "kind": "image",
                "x_pt": 520.0,
                "y_pt": 60.0,
                "w_pt": 320.0,
                "h_pt": 200.0,
                "image_name": "image1.png",
            },
        ]
        c_res = win.set_element_compound_stroke("dbl", cap="rnd", stroke_pt=4.5, stroke_color="#185ABD", element_id="r30_box")
        assert c_res["stroke_compound"] == "dbl" and c_res["stroke_cap"] == "rnd"
        b_res = win.set_element_bullet_style(bullet_color="#C43E1C", bullet_size_pct=135, list_kind="bullet", element_id="r30_box")
        assert b_res["bullet_color"] == "#C43E1C" and b_res["bullet_size_pct"] == 135
        i_res = win.set_image_color_adjustments(element_id="r30_img", grayscale=True, brightness_pct=20, contrast_pct=16)
        assert i_res["img_grayscale"] is True and i_res["img_brightness_pct"] == 20 and i_res["img_contrast_pct"] == 16
        vc = win.set_view_show_comments(False)
        assert vc["show_comments"] is False

        # Verify pixel grayscale effect actually desaturates rendered image pixels
        canvas_img = QImage(960, 540, QImage.Format.Format_ARGB32)
        canvas_img.fill(QColor("#FFFFFF"))
        p = QPainter(canvas_img)
        paint_slide(p, QRectF(0, 0, 960, 540), sl, 960.0, 540.0, win._deck["media"])
        p.end()
        px = canvas_img.pixelColor(560, 100)
        assert abs(px.red() - px.green()) <= 2 and abs(px.green() - px.blue()) <= 2

        out_pptx = tmp_path / "r30_eshow.pptx"
        win.on_save_file(out_pptx)

        with zipfile.ZipFile(out_pptx, "r") as zf:
            vpxml = zf.read("ppt/viewProps.xml").decode("utf-8")
            s1xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
        assert 'showComments="0"' in vpxml
        assert 'cap="rnd" cmpd="dbl"' in s1xml
        assert '<a:buClr><a:srgbClr val="C43E1C"/></a:buClr><a:buSzPct val="135000"/>' in s1xml
        assert '<a:grayscl/><a:lum bright="20000" contrast="16000"/>' in s1xml

        win2 = PPointMainWindow()
        try:
            win2.on_load_file(out_pptx)
            assert win2._deck.get("view_show_comments") is False
            els = win2._deck["slides"][0]["elements"]
            box2 = next(e for e in els if e.get("kind") == "roundRect")
            img2 = next(e for e in els if e.get("kind") == "image")
            assert box2["stroke_compound"] == "dbl"
            assert box2["stroke_cap"] == "rnd"
            assert box2["bullet_color"].upper() == "#C43E1C"
            assert box2["bullet_size_pct"] == 135
            assert img2["img_grayscale"] is True
            assert img2["img_brightness_pct"] == 20
            assert img2["img_contrast_pct"] == 16
        finally:
            win2.close()
    finally:
        win.close()


def test_r30_epdf_link_audit_xmp_accessible_html_and_qr_badge(qapp: QApplication, tmp_path: Path) -> None:
    pdf_path = tmp_path / "r30_sample.pdf"
    doc = fitz.open()
    doc.new_page()
    doc.new_page()
    p1 = doc[0]
    p2 = doc[1]
    p1.insert_text((50, 70), "HMS Quarterly Engineering Report", fontsize=20)
    p1.insert_text((50, 110), "Section 1: Overview", fontsize=14)
    p1.insert_text((50, 140), "This paragraph contains accessible body text for WCAG HTML5 export.", fontsize=10.5)
    p1.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(50, 170, 220, 190), "uri": "https://hms.pro.vn/docs"})
    p1.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(50, 200, 220, 220), "uri": "http://legacy.example.com/old"})
    p1.insert_link({"kind": fitz.LINK_GOTO, "from": fitz.Rect(50, 230, 220, 250), "page": 1})
    p2.insert_text((50, 70), "Appendix A", fontsize=16)
    p2.insert_text((50, 105), "Verification appendix page.", fontsize=11)
    doc.save(str(pdf_path))
    doc.close()

    win = EPdfMainWindow()
    try:
        win.open_path(pdf_path)
        audit = win.extract_hyperlinks_and_audit()
        assert audit["total_links"] == 3
        assert audit["uri_count"] == 2
        assert audit["internal_count"] == 1
        assert len(audit["insecure_http"]) == 1
        assert audit["domains"]["hms.pro.vn"] == 1
        assert audit["domains"]["legacy.example.com"] == 1

        xmp_w = win.embed_xmp_custom_metadata(
            "hmsdoc",
            "https://hms.pro.vn/ns/r30/",
            {"DocCode": "HMS-R30-2026", "Classification": "Internal"},
        )
        assert xmp_w["properties"]["DocCode"] == "HMS-R30-2026"
        xmp_r = win.extract_xmp_custom_metadata("https://hms.pro.vn/ns/r30/")
        assert xmp_r["present"] is True
        assert xmp_r["properties"]["DocCode"] == "HMS-R30-2026"
        assert xmp_r["properties"]["Classification"] == "Internal"

        html_out = tmp_path / "r30_accessible.html"
        hres = win.export_accessible_html(html_out, title="HMS R30 Report")
        assert hres["pages"] == 2
        assert hres["headings"] >= 2
        html_txt = html_out.read_text(encoding="utf-8")
        assert '<nav aria-label="Table of Contents">' in html_txt
        assert "<h1" in html_txt and "HMS Quarterly Engineering Report" in html_txt

        badge = win.stamp_qr_verification_badge(
            0,
            "https://hms.pro.vn/verify/HMS-R30-2026",
            corner="bottom_right",
            size_pt=78.0,
            caption="HMS Verified",
        )
        assert badge["modules"] == 25 and badge["dark_modules"] > 150
        saved_pdf = tmp_path / "r30_badged.pdf"
        win.engine.save(saved_pdf)
        assert saved_pdf.exists() and saved_pdf.stat().st_size > pdf_path.stat().st_size
    finally:
        win.close()


def test_r30_eprint_booklet_plan_step_repeat_cmyk_tac_and_qr_frame(qapp: QApplication) -> None:
    win = PubliMainWindow()
    try:
        # 6-page booklet -> pads to 8 pages (2 press sheets, 2 blank pages padded)
        while len(win._pub_doc["pages"]) < 6:
            win._pub_doc["pages"].append({"id": f"p{len(win._pub_doc['pages']) + 1}", "name": f"Page {len(win._pub_doc['pages']) + 1}", "frames": []})
        plan = win.compute_booklet_saddle_stitch_plan(paper_thickness_mm=0.12)
        assert plan["source_pages"] == 6
        assert plan["imposed_pages"] == 8
        assert plan["blank_pages_padded"] == 2
        assert plan["sheet_count"] == 2
        assert plan["sheets"][0]["front"] == (0, 1)  # page 8 is blank (0), paired with cover page 1
        assert plan["sheets"][1]["front"] == (6, 3)

        win._page_idx = 0
        win._pub_doc["pages"][0]["frames"] = [
            {
                "id": "card_master",
                "kind": "text",
                "x_mm": 14.0,
                "y_mm": 18.0,
                "w_mm": 54.0,
                "h_mm": 30.0,
                "text": "HMS Studio Card",
                "fill_color": "#0A0A0C",
                "text_color": "#FFFFFF",
                "stroke_color": "#077568",
                "stroke_width_mm": 0.6,
            }
        ]
        grid = win.apply_step_and_repeat_grid("card_master", cols=3, rows=2, gap_x_mm=6.0, gap_y_mm=6.0)
        assert grid["created_count"] == 5 and grid["total_grid_items"] == 6
        assert len(win._pub_doc["pages"][0]["frames"]) == 6

        cmyk = win.convert_rgb_to_cmyk_swatch_report(tac_limit_pct=300.0)
        assert cmyk["swatch_count"] >= 3
        assert cmyk["over_ink_count"] >= 1
        assert any(w["hex"] == "#0A0A0C" and w["tac_pct"] > 300.0 for w in cmyk["over_ink_warnings"])

        qr = win.generate_qr_verification_frame(
            "https://hms.pro.vn/card/R30",
            x_mm=14.0,
            y_mm=100.0,
            size_mm=36.0,
            caption="Scan HMS",
        )
        assert qr["png_bytes"] > 200
        assert qr["media_name"] in win._pub_doc["media"]
        assert qr["caption_frame_id"]
    finally:
        win.close()


def test_r30_edata_schema_migration_upsert_json_bundle_and_anomalies(qapp: QApplication, tmp_path: Path) -> None:
    db_v1 = tmp_path / "v1.hdb"
    c1 = sqlite3.connect(str(db_v1))
    c1.execute("CREATE TABLE products (id INTEGER PRIMARY KEY, sku TEXT, price REAL)")
    c1.commit()
    c1.close()

    win = AxessMainWindow()
    try:
        win.db.execute_sql("CREATE TABLE products (id INTEGER PRIMARY KEY, sku TEXT, price REAL, category TEXT DEFAULT 'General')")
        win.db.execute_sql("CREATE TABLE warehouses (id INTEGER PRIMARY KEY, code TEXT)")
        win.db.execute_sql("CREATE INDEX idx_products_sku ON products(sku)")
        win.db.execute_sql("CREATE VIEW v_active_products AS SELECT id, sku, price FROM products")

        diff = win.generate_schema_migration_diff(db_v1)
        assert diff["identical"] is False
        assert "warehouses" in diff["added_tables"]
        assert any(c["table"] == "products" and c["column"] == "category" for c in diff["added_columns"])
        assert "idx_products_sku" in diff["added_indexes"]
        assert "v_active_products" in diff["added_views"]
        # Apply generated migration DDL onto db_v1 and confirm it executes cleanly
        c1_apply = sqlite3.connect(str(db_v1))
        c1_apply.executescript(diff["migration_sql"])
        c1_apply.close()
        assert win.generate_schema_migration_diff(db_v1)["identical"] is True

        m1 = win.create_upsert_staging_merge(
            "products",
            [
                {"id": 1, "sku": "P-01", "price": 100.0, "category": "Tools"},
                {"id": 2, "sku": "P-02", "price": 105.0, "category": "Tools"},
                {"id": 3, "sku": "P-03", "price": 98.0, "category": "Tools"},
                {"id": 4, "sku": "P-04", "price": 102.0, "category": "Tools"},
                {"id": 5, "sku": "P-05", "price": 101.0, "category": "Tools"},
                {"id": 6, "sku": "P-06", "price": 99.0, "category": "Tools"},
                {"id": 7, "sku": "P-07", "price": 103.0, "category": "Tools"},
                {"id": 8, "sku": "P-08", "price": 950.0, "category": "Luxury"},
            ],
            ["sku"],
        )
        assert m1 == {"inserted": 8, "updated": 0, "unchanged": 0, "total_processed": 8}
        m2 = win.create_upsert_staging_merge(
            "products",
            [
                {"id": 1, "sku": "P-01", "price": 100.0, "category": "Tools"},
                {"id": 2, "sku": "P-02", "price": 106.0, "category": "Tools"},
                {"id": 9, "sku": "P-09", "price": 104.0, "category": "Tools"},
            ],
            ["sku"],
        )
        assert m2 == {"inserted": 1, "updated": 1, "unchanged": 1, "total_processed": 3}

        anom = win.detect_numeric_anomalies("products", "price", z_threshold=2.2)
        assert anom["count"] == 9
        assert anom["anomaly_count"] == 1
        assert anom["anomalies"][0]["value"] == 950.0

        bundle_path = tmp_path / "r30_bundle.json"
        exp = win.export_json_schema_bundle(bundle_path)
        assert exp["table_count"] >= 2 and exp["total_rows"] >= 9 and len(exp["sha256"]) == 64

        win2 = AxessMainWindow()
        try:
            imp = win2.import_json_schema_bundle(bundle_path, replace_existing=True)
            assert imp["verified_sha256"] == exp["sha256"]
            assert imp["rows_restored"] == exp["total_rows"]
            _, rows = win2.db.execute_sql("SELECT COUNT(*) FROM products")
            assert tuple(rows[0])[0] == 9
        finally:
            win2.close()
    finally:
        win.close()


def test_r30_email_ics_feed_vcard_bundle_digest_and_bulk_cleanup(qapp: QApplication, tmp_path: Path) -> None:
    win = OutlokMainWindow(db_path=tmp_path / "r30_mail.db")
    try:
        win.store.add_event(
            summary="HMS R30 Launch Review",
            dtstart="2026-12-08T09:00:00",
            dtend="2026-12-08T10:30:00",
            location="Room A1",
            description="Review release gates",
        )
        ics_path = tmp_path / "r30_cal.ics"
        ics = win.export_calendar_ics_feed(ics_path, calendar_name="HMS Ops")
        assert ics["event_count"] >= 1
        ics_txt = ics_path.read_text(encoding="utf-8")
        assert "BEGIN:VCALENDAR" in ics_txt and "HMS R30 Launch Review" in ics_txt and "BEGIN:VALARM" in ics_txt

        win.store.add_contact(full_name="Nguyen Van A", email="vana@hms.vn", phone="0901234567", org="HMS")
        win.store.add_contact(full_name="Tran Thi B", email="thib@hms.vn", phone="0907654321", org="HMS")
        vcf_path = tmp_path / "r30_contacts.vcf"
        vexp = win.export_contacts_vcard_bundle(vcf_path)
        assert vexp["exported_count"] >= 2
        # Re-importing into same DB deduplicates existing emails
        vimp_dup = win.import_contacts_vcard_bundle(vcf_path, deduplicate=True)
        assert vimp_dup["imported"] == 0 and vimp_dup["skipped_duplicates"] == vexp["exported_count"]

        win.store.add_message(folder="Inbox", subject="Dup Alert", sender="ops@hms.vn", recipients="me@hms.vn", body="Check disk", sent_at="2026-12-05T10:00:00", is_read=False, importance="high", flagged=True)
        win.store.add_message(folder="Inbox", subject="Dup Alert", sender="ops@hms.vn", recipients="me@hms.vn", body="Check disk", sent_at="2026-12-05T10:01:00", is_read=False)
        win.store.add_message(folder="Inbox", subject="Old Promo", sender="promo@vendor.io", recipients="me@hms.vn", body="Sale 2024", sent_at="2024-01-10T08:00:00", is_read=True)
        win.store.add_message(folder="Inbox", subject="Invoice #88", sender="billing@partner.org", recipients="me@hms.vn", body="Attached", sent_at="2026-12-05T11:00:00", is_read=False)
        win.add_recurring_task("Weekly Backup Check", "2026-12-09", recurrence="weekly")

        digest = win.build_inbox_digest_report(since_iso="2026-12-01", reference_date="2026-12-05")
        assert digest["unread_count"] >= 3
        assert digest["flagged_count"] >= 1
        assert digest["high_importance_count"] >= 1
        assert len(digest["upcoming_7d_events"]) >= 1
        assert len(digest["open_recurring_tasks"]) >= 1

        clean = win.apply_bulk_cleanup_rules(
            folder="Inbox",
            deduplicate_exact=True,
            delete_older_than_iso="2025-01-01",
            move_sender_domain_map={"partner.org": "Archive"},
        )
        assert clean["deduplicated"] == 1
        assert clean["aged_to_trash"] == 1
        assert clean["domain_routed"] == 1
    finally:
        win.close()


def test_r30_enote_glossary_searchable_site_kanban_and_markdown_folder(qapp: QApplication, tmp_path: Path) -> None:
    win = ONoteMainWindow()
    try:
        pg0 = win._cur_page()
        pg0["title"] = "Architecture Glossary"
        pg0["blocks"] = [
            {
                "id": "b1",
                "x": 36.0,
                "y": 32.0,
                "w": 480.0,
                "title": "Terms & Tasks",
                "body": (
                    "OOXML :: Office Open XML standard for Word, Excel, and PowerPoint\n"
                    "**DirectWrite**: Windows hardware-accelerated text rendering engine\n"
                    "- [ ] Finalize R30 release notes @alice\n"
                    "- [~] Verify COM automation @bob\n"
                    "- [x] Ship Rust OOXML upgrades @carol\n"
                    "See also [[Architecture Glossary]]"
                ),
                "tag": "",
            }
        ]
        gloss = win.build_notebook_glossary_index(create_page=True)
        assert gloss["term_count"] == 2
        assert [e["term"] for e in gloss["entries"]] == ["DirectWrite", "OOXML"]
        assert gloss["created_page_id"]

        kb = win.build_action_item_kanban_board(create_page=True)
        assert kb["total_items"] == 3
        assert kb["counts"] == {"todo": 1, "in_progress": 1, "done": 1}
        assert kb["columns"]["todo"][0]["owner"] == "alice"
        assert kb["completion_pct"] == 33.3
        assert kb["created_page_id"]

        md_dir = tmp_path / "md_notes"
        (md_dir / "sub").mkdir(parents=True)
        (md_dir / "alpha.md").write_text("# Alpha Spec\n## Checklist\n- [ ] Task One\n- [x] Task Two\n", encoding="utf-8")
        (md_dir / "sub" / "beta.md").write_text("# Beta Metrics\n## Table\n| Key | Value |\n| --- | --- |\n| Pass | 100% |\n", encoding="utf-8")
        imp = win.import_markdown_folder(md_dir, section_title="R30 Imported Docs")
        assert imp["imported_count"] == 2
        assert imp["page_titles"] == ["Alpha Spec", "Beta Metrics"]

        site_dir = tmp_path / "r30_wiki"
        site = win.export_notebook_searchable_site(site_dir)
        assert site["page_count"] >= 5
        idx_json = json.loads((site_dir / "search-index.json").read_text(encoding="utf-8"))
        assert len(idx_json) == site["page_count"]
        assert (site_dir / "index.html").exists()
        assert "filterNav" in (site_dir / "index.html").read_text(encoding="utf-8")
    finally:
        win.close()
