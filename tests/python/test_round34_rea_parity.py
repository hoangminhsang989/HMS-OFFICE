"""Round 34 REA Parity & Pro-Feature End-to-End Test Suite across all 8 HMS-OFFICE apps."""
from __future__ import annotations

import zipfile
from pathlib import Path

import pytest


def _ensure_qapp():
    from PySide6.QtWidgets import QApplication

    return QApplication.instance() or QApplication([])


def test_r34_01_ecell_excel16_template_web_publishing_compat_and_thick_borders(tmp_path: Path) -> None:
    """HMS-ECELL: docProps Template/identifier/lastPrinted, webPublishing, dateCompatibility, functionGroups, sheetFormatPr thickTop/Bottom & pageSetup usePrinterDefaults."""
    import hms_excel_core as core

    wb = core.PyWorkbook()
    wb.rename_sheet(wb.sheet_names()[0], "R34Sheet")
    wb.set_cell_input("R34Sheet", 0, 0, "HMS-ECELL Round 34")
    wb.set_document_property("template", "HMS_Standard_R34.xltx")
    wb.set_document_property("identifier", "HMS-DOC-R34-001")
    wb.set_document_property("last_printed", "2026-12-05T08:30:00Z")
    wb.set_workbook_web_publishing_and_compat(
        date_compatibility=False,
        prompted_solutions=True,
        builtin_function_group_count=17,
        web_pub_css=True,
        web_pub_thicket=True,
        web_pub_long_file_names=True,
        web_pub_vml=True,
        web_pub_allow_png=True,
        web_pub_target_screen_size="1024x768",
        web_pub_dpi=120,
        web_pub_code_page=65001,
    )
    wb.set_sheet_format_borders_and_printer_defaults(
        "R34Sheet",
        thick_top=True,
        thick_bottom=True,
        use_printer_defaults=False,
    )

    out_xlsx = tmp_path / "r34_ecell.xlsx"
    wb.save_xlsx(str(out_xlsx))

    with zipfile.ZipFile(out_xlsx, "r") as zf:
        app_xml = zf.read("docProps/app.xml").decode("utf-8")
        core_xml = zf.read("docProps/core.xml").decode("utf-8")
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        sh_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")

    assert "<Template>HMS_Standard_R34.xltx</Template>" in app_xml
    assert "<dc:identifier>HMS-DOC-R34-001</dc:identifier>" in core_xml
    assert "<cp:lastPrinted>2026-12-05T08:30:00Z</cp:lastPrinted>" in core_xml
    assert 'dateCompatibility="0"' in wb_xml
    assert 'promptedSolutions="1"' in wb_xml
    assert '<functionGroups builtInGroupCount="17"/>' in wb_xml
    assert 'allowPng="1"' in wb_xml and 'targetScreenSize="1024x768"' in wb_xml and 'dpi="120"' in wb_xml
    assert 'thickTop="1"' in sh_xml and 'thickBottom="1"' in sh_xml and 'usePrinterDefaults="0"' in sh_xml

    wb2 = core.PyWorkbook.from_xlsx(str(out_xlsx))
    dp = wb2.get_document_properties()
    assert dp["template"] == "HMS_Standard_R34.xltx"
    assert dp["identifier"] == "HMS-DOC-R34-001"
    assert dp["last_printed"] == "2026-12-05T08:30:00Z"
    wp = wb2.get_workbook_web_publishing_and_compat()
    assert wp["date_compatibility"] is False
    assert wp["prompted_solutions"] is True
    assert wp["builtin_function_group_count"] == 17
    assert wp["web_pub_allow_png"] is True
    assert wp["web_pub_target_screen_size"] == "1024x768"
    assert wp["web_pub_dpi"] == 120
    assert wp["web_pub_code_page"] == 65001
    sf = wb2.get_sheet_format_borders_and_printer_defaults("R34Sheet")
    assert sf == {"thick_top": True, "thick_bottom": True, "use_printer_defaults": False}


def test_r34_02_werd_word16_notes_options_paper_trays_theme_lang_and_run_effects(tmp_path: Path) -> None:
    """HMS-EDOC: footnotePr/endnotePr options, saveFormsData, themeFontLang, styleLockTheme/QFSet, paperSrc trays, specVanish & text effect."""
    _ensure_qapp()
    from hms_office.werd.app import WerdMainWindow

    w = WerdMainWindow()
    try:
        w.editor.setPlainText("HMS-EDOC Round 34 Parity Paragraph")
        w.set_document_notes_options_and_forms_save(
            save_forms_data=True,
            footnote_pos="beneathText",
            footnote_num_fmt="decimal",
            footnote_num_start=5,
            footnote_num_restart="continuous",
            endnote_pos="sectEnd",
            endnote_num_fmt="upperRoman",
            endnote_num_start=1,
            endnote_num_restart="eachSect",
            theme_font_lang_latin="en-US",
            theme_font_lang_ea="ja-JP",
            theme_font_lang_bidi="ar-SA",
            style_lock_theme=True,
            style_lock_qf_set=True,
            do_not_include_subdocs_in_stats=True,
        )
        trays = w.set_section_paper_source_trays(first_page_tray=260, other_pages_tray=261)
        assert trays == {"first_page_tray": 260, "other_pages_tray": 261}
        eff = w.set_selection_spec_vanish_and_effect(spec_vanish=True, text_anim_effect="shimmer")
        assert eff["spec_vanish"] is True and eff["text_anim_effect"] == "shimmer"

        out_docx = tmp_path / "r34_werd.docx"
        w.on_save_file(out_docx)
    finally:
        w.close()

    with zipfile.ZipFile(out_docx, "r") as zf:
        sxml = zf.read("word/settings.xml").decode("utf-8")
        dxml = zf.read("word/document.xml").decode("utf-8")

    assert "<w:saveFormsData/>" in sxml
    assert '<w:pos w:val="beneathText"/>' in sxml
    assert '<w:numStart w:val="5"/>' in sxml
    assert '<w:pos w:val="sectEnd"/>' in sxml
    assert '<w:numFmt w:val="upperRoman"/>' in sxml
    assert '<w:numRestart w:val="eachSect"/>' in sxml
    assert '<w:themeFontLang w:val="en-US" w:eastAsia="ja-JP" w:bidi="ar-SA"/>' in sxml
    assert "<w:styleLockTheme/>" in sxml and "<w:styleLockQFSet/>" in sxml
    assert "<w:doNotIncludeSubdocsInStats/>" in sxml
    assert '<w:paperSrc w:first="260" w:other="261"/>' in dxml
    assert "<w:specVanish/>" in dxml and '<w:effect w:val="shimmer"/>' in dxml

    w2 = WerdMainWindow()
    try:
        w2.on_load_file(out_docx)
        opts = w2.get_document_notes_options_and_forms_save()
        assert opts["save_forms_data"] is True
        assert opts["footnote_pos"] == "beneathText"
        assert opts["footnote_num_start"] == 5
        assert opts["footnote_num_restart"] == "continuous"
        assert opts["endnote_pos"] == "sectEnd"
        assert opts["endnote_num_fmt"] == "upperRoman"
        assert opts["endnote_num_restart"] == "eachSect"
        assert opts["theme_font_lang_ea"] == "ja-JP"
        assert opts["style_lock_theme"] is True
        assert opts["style_lock_qf_set"] is True
        assert opts["do_not_include_subdocs_in_stats"] is True
        assert w2.get_section_paper_source_trays() == {"first_page_tray": 260, "other_pages_tray": 261}
    finally:
        w2.close()


def test_r34_03_ppoint_ppt16_arrowheads_text_alpha_bullet_font_3d_extrusion_and_table_banding(tmp_path: Path) -> None:
    """HMS-ESHOW: arrowhead styles/dimensions, text alpha, custom bullet font, 3D extrusion/material, table banding & QImage rendering."""
    _ensure_qapp()
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QImage, QPainter
    from hms_office.ppoint.app import PPointMainWindow
    from hms_office.ppoint.canvas import paint_slide

    p = PPointMainWindow()
    try:
        sl = p._deck["slides"][0]
        sl["elements"] = [
            {"id": "arr1", "kind": "line", "x_pt": 40.0, "y_pt": 50.0, "w_pt": 320.0, "h_pt": 12.0, "stroke_color": "#1133AA", "stroke_pt": 3.0},
            {"id": "txt1", "kind": "textbox", "x_pt": 40.0, "y_pt": 100.0, "w_pt": 340.0, "h_pt": 90.0, "text": "Alpha Bullet Item", "text_color": "#1133CC", "font_size_pt": 20.0},
            {"id": "box3d", "kind": "rect", "x_pt": 420.0, "y_pt": 45.0, "w_pt": 200.0, "h_pt": 110.0, "fill_color": "#2266BB", "text": "3D Extruded", "text_color": "#FFFFFF"},
            {"id": "tbl1", "kind": "table", "x_pt": 40.0, "y_pt": 220.0, "w_pt": 440.0, "h_pt": 140.0, "table_rows": [["Item", "Q1", "Total"], ["Alpha", "100", "250"], ["Total", "100", "250"]]},
        ]
        p.set_element_arrowhead_options(
            start_arrow_type="diamond",
            start_arrow_w="lg",
            start_arrow_len="lg",
            end_arrow_type="stealth",
            end_arrow_w="sm",
            end_arrow_len="med",
            element_id="arr1",
        )
        p.set_element_text_opacity_and_bullet_font(
            text_opacity=0.6,
            bullet_font="Georgia",
            bullet_char="◆",
            element_id="txt1",
        )
        p.set_element_3d_extrusion_and_material(
            extrusion_pt=24.0,
            contour_pt=2.5,
            material_preset="metal",
            element_id="box3d",
        )
        p.set_table_banding_options(
            table_last_row=True,
            table_first_col=True,
            table_last_col=True,
            table_band_col=True,
            element_id="tbl1",
        )

        # Verify visual canvas paint succeeds cleanly
        img = QImage(960, 540, QImage.Format.Format_ARGB32)
        img.fill(0xFFFFFFFF)
        painter = QPainter(img)
        paint_slide(painter, QRectF(0, 0, 960, 540), sl, p._deck["slide_width_pt"], p._deck["slide_height_pt"], {})
        painter.end()
        assert not img.isNull()

        out_pptx = tmp_path / "r34_ppoint.pptx"
        p.on_save_file(out_pptx)
    finally:
        p.close()

    with zipfile.ZipFile(out_pptx, "r") as zf:
        s1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")

    assert '<a:headEnd type="diamond" w="lg" len="lg"/>' in s1
    assert '<a:tailEnd type="stealth" w="sm" len="med"/>' in s1
    assert '<a:buFont typeface="Georgia"/>' in s1
    assert '<a:srgbClr val="1133CC"><a:alpha val="60000"/></a:srgbClr>' in s1
    assert '<a:sp3d extrusionH="304800" contourW="31750" prstMaterial="metal"/>' in s1
    assert '<a:tblPr firstRow="1" firstCol="1" lastRow="1" lastCol="1" bandRow="1" bandCol="1"/>' in s1

    p2 = PPointMainWindow()
    try:
        p2.on_load_file(out_pptx)
        els = p2._deck["slides"][0]["elements"]
        assert els[0]["start_arrow_type"] == "diamond" and els[0]["end_arrow_type"] == "stealth"
        assert abs(els[1]["text_opacity"] - 0.6) < 0.02 and els[1]["bullet_font"] == "Georgia"
        assert abs(els[2]["extrusion_pt"] - 24.0) < 0.1 and els[2]["material_preset"] == "metal"
        assert els[3]["table_last_row"] is True and els[3]["table_band_col"] is True
    finally:
        p2.close()


def test_r34_04_epdf_attachments_page_labels_bates_badges_and_crop_margins(tmp_path: Path) -> None:
    """HMS-EPDF: /EmbeddedFiles attach+extract SHA-256, /PageLabels numbering, Bates badges, and batch margin cropping."""
    _ensure_qapp()
    import fitz
    from hms_office.epdf.app import EPdfMainWindow

    src_pdf = tmp_path / "r34_sample.pdf"
    doc = fitz.open()
    for i in range(3):
        pg = doc.new_page(width=595, height=842)
        pg.insert_text((72, 90), f"HMS-EPDF Legal Exhibit Page {i + 1}", fontsize=16)
    doc.save(str(src_pdf))
    doc.close()

    att_file = tmp_path / "contract_appendix.txt"
    att_file.write_text("Signed Appendix A — HMS Technology 2026", encoding="utf-8")

    win = EPdfMainWindow()
    try:
        win.open_path(src_pdf)
        emb = win.embed_file_attachment(att_file, name="AppendixA", desc="Signed Appendix")
        assert emb["total_attachments"] == 1 and emb["bytes"] > 0

        ext = win.list_and_extract_attachments(tmp_path / "extracted_att")
        assert ext["attachment_count"] == 1
        assert ext["attachments"][0]["sha256"] == emb["sha256"]
        assert Path(ext["attachments"][0]["extracted_path"]).read_text(encoding="utf-8") == "Signed Appendix A — HMS Technology 2026"

        lbl = win.set_page_labels_numbering([
            {"startpage": 0, "style": "r", "prefix": "", "firstpagenum": 1},
            {"startpage": 2, "style": "D", "prefix": "EX-", "firstpagenum": 1},
        ])
        assert lbl["page_labels"] == ["i", "ii", "EX-1"]

        bates = win.insert_bates_numbering_range(prefix="HMS-", start_number=101, digits=6, position="bottom_right")
        assert bates["stamped_pages"] == 3
        assert bates["first_code"] == "HMS-000101" and bates["last_code"] == "HMS-000103"

        crop = win.crop_pages_margins(left_pt=18.0, top_pt=18.0, right_pt=18.0, bottom_pt=18.0, pages=[0, 1])
        assert crop["cropped_pages"] == 2
        assert crop["pages"][0]["new_width_pt"] == pytest.approx(595.0 - 36.0, abs=0.5)
    finally:
        win.close()


def test_r34_05_publi_trifold_brochure_preflight_batch_replace_and_wcag_swatches(tmp_path: Path) -> None:
    """HMS-EPRINT: A4 Landscape Tri-Fold Brochure template, print preflight check, batch find/replace & WCAG swatch palettes."""
    _ensure_qapp()
    from hms_office.publi.app import PubliMainWindow

    win = PubliMainWindow()
    try:
        tf = win.generate_trifold_brochure_template(title="HMS-OFFICE 2026", company="HMS Corp")
        assert tf["page_width_mm"] == 297.0 and tf["page_height_mm"] == 210.0
        assert tf["fold_guides_mm"] == [99.0, 198.0]
        assert tf["frame_count"] >= 14

        pf = win.preflight_print_readiness_check(min_font_pt=6.0, min_margin_mm=5.0)
        assert pf["ready"] is True and pf["error_count"] == 0

        # Add an intentional tiny font frame and confirm preflight flags it
        win._pub_doc["pages"][0]["frames"].append({
            "id": "bad_tiny",
            "kind": "text",
            "x_mm": 15.0,
            "y_mm": 15.0,
            "w_mm": 40.0,
            "h_mm": 10.0,
            "text": "Fine print",
            "font_size_pt": 4.0,
        })
        pf2 = win.preflight_print_readiness_check(min_font_pt=6.0, min_margin_mm=5.0)
        assert pf2["ready"] is False and any(i["code"] == "tiny_font" for i in pf2["issues"])

        rep = win.batch_find_and_replace_text("HMS Corp", "HMS Global JSC")
        assert rep["replacements"] >= 2 and rep["frames_modified"] >= 2

        pal = win.create_color_palette_swatches("HMS Brand", ["#185ABD", "#0F172A", "#F8FAFC"])
        assert pal["swatch_count"] == 3
        assert pal["swatches"][0]["wcag_aa_white"] is True
        assert pal["swatches"][2]["wcag_aa_black"] is True
    finally:
        win.close()


def test_r34_06_axess_fts5_search_deduplicate_health_report_and_pii_masking(tmp_path: Path) -> None:
    """HMS-EDATA: SQLite FTS5 synchronized search, duplicate detection/deduplication, PRAGMA health report & PII masking."""
    _ensure_qapp()
    from hms_office.axess.app import AxessMainWindow

    db_path = tmp_path / "r34_edata.hdb"
    win = AxessMainWindow()
    try:
        win.db.close()
        from hms_office.axess.db_engine import AxessDatabase

        win.db = AxessDatabase(db_path)
        win.db.conn.execute(
            "CREATE TABLE customers (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT, email TEXT, phone TEXT, notes TEXT)"
        )
        win.db.conn.executemany(
            "INSERT INTO customers(name, email, phone, notes) VALUES (?, ?, ?, ?)",
            [
                ("Nguyen An", "an@hms.pro.vn", "0901234567", "Enterprise Rust desktop suite client"),
                ("Nguyen An", "an@hms.pro.vn", "0901234567", "Duplicate entry for testing"),
                ("Tran Binh", "binh@example.com", "0912345678", "Cloud analytics and database lead"),
            ],
        )
        win.db.conn.commit()

        idx = win.create_fulltext_fts5_search_index("customers", ["name", "notes"])
        assert idx["indexed_rows"] == 3 and len(idx["triggers"]) == 3

        # Insert new row after trigger creation and verify live FTS5 sync
        win.db.conn.execute(
            "INSERT INTO customers(name, email, phone, notes) VALUES (?, ?, ?, ?)",
            ("Le Cuong", "cuong@hms.pro.vn", "0987654321", "Quantum spreadsheet accelerator"),
        )
        win.db.conn.commit()
        qres = win.query_fulltext_fts5("customers", "Quantum")
        assert qres["match_count"] == 1 and qres["hits"][0]["row"]["name"] == "Le Cuong"

        dup_dry = win.detect_duplicate_rows_and_deduplicate("customers", ["email"], dry_run=True)
        assert dup_dry["duplicate_groups"] == 1 and dup_dry["excess_rows"] == 1 and dup_dry["deleted_rows"] == 0
        dup_exec = win.detect_duplicate_rows_and_deduplicate("customers", ["email"], dry_run=False)
        assert dup_exec["deleted_rows"] == 1

        health = win.generate_database_health_and_fragmentation_report()
        assert health["integrity_ok"] is True and health["page_count"] >= 1 and health["size_bytes"] > 0

        masked = win.mask_sensitive_pii_columns("customers", {"email": "email", "phone": "phone"}, dry_run=False)
        assert masked["rows_updated"] == 3
        row0 = win.db.conn.execute("SELECT email, phone FROM customers WHERE name='Nguyen An'").fetchone()
        assert row0["email"] == "a***@hms.pro.vn" and row0["phone"] == "***-***-4567"
    finally:
        win.close()


def test_r34_07_outlok_routing_rules_contacts_csv_conflicts_and_domain_stats(tmp_path: Path) -> None:
    """HMS-EMAIL: Mail routing rule execution, CSV contacts export/import dedup, calendar conflict sweep & domain stats."""
    _ensure_qapp()
    from hms_office.outlok.app import OutlokMainWindow

    db_path = tmp_path / "r34_mail.sqlite"
    win = OutlokMainWindow()
    try:
        win.store.close()
        from hms_office.outlok.store import OutlokStore

        win.store = OutlokStore(db_path)
        win.store.conn.execute("DELETE FROM messages")
        win.store.conn.execute("DELETE FROM contacts")
        win.store.conn.execute("DELETE FROM events")
        win.store.conn.executemany(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_read, flagged) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            [
                ("u1", "Inbox", "Invoice #2026-01", "billing@acme.com", "me@hms.pro.vn", "2026-12-05T09:00:00", "Attached", 0, 0),
                ("u2", "Inbox", "Invoice #2026-02", "billing@acme.com", "me@hms.pro.vn", "2026-12-05T10:00:00", "Attached", 0, 0),
                ("u3", "Inbox", "Sprint Review", "lead@hms.pro.vn", "me@hms.pro.vn", "2026-12-05T11:00:00", "Agenda", 1, 1),
            ],
        )
        win.store.conn.executemany(
            "INSERT INTO contacts(full_name, email, phone, org, title) VALUES (?, ?, ?, ?, ?)",
            [
                ("Alice Nguyen", "alice@hms.pro.vn", "0901111222", "HMS", "CTO"),
                ("Bob Tran", "bob@acme.com", "0903333444", "Acme", "CFO"),
            ],
        )
        win.store.conn.executemany(
            "INSERT INTO events(uid, summary, dtstart, dtend, location) VALUES (?, ?, ?, ?, ?)",
            [
                ("ev1", "Architecture Sync", "2026-12-06T09:00:00", "2026-12-06T10:30:00", "Room A"),
                ("ev2", "Client Demo", "2026-12-06T10:00:00", "2026-12-06T11:00:00", "Zoom"),
                ("ev3", "Afternoon Standup", "2026-12-06T14:00:00", "2026-12-06T14:30:00", "Room B"),
            ],
        )
        win.store.conn.commit()

        rule = win.create_and_apply_mail_routing_rule(
            "Route Acme Invoices",
            sender_contains="acme.com",
            subject_contains="Invoice",
            target_folder="Finance",
            mark_read=True,
            flag=True,
            apply_now=True,
        )
        assert rule["matched_count"] == 2

        csv_p = tmp_path / "contacts_export.csv"
        exp = win.export_contacts_to_csv(csv_p)
        assert exp["exported_count"] == 2 and csv_p.is_file()
        imp_dup = win.import_contacts_from_csv(csv_p, deduplicate=True)
        assert imp_dup["imported_count"] == 0 and imp_dup["skipped_count"] == 2

        conf = win.detect_calendar_schedule_conflicts(start_date="2026-12-06", end_date="2026-12-06")
        assert conf["conflict_count"] == 1
        assert conf["conflicts"][0]["overlap_minutes"] == 30

        stats = win.compute_sender_domain_statistics()
        assert stats["total_messages"] == 3 and stats["unique_domains"] == 2
        assert stats["domains"][0]["domain"] == "acme.com" and stats["domains"][0]["total"] == 2
    finally:
        win.close()


def test_r34_08_onote_swot_matrix_flashcards_regex_search_and_verified_backup(tmp_path: Path) -> None:
    """HMS-ENOTE: 2x2 SWOT matrix page, SM-2 flashcard extractor, regex context search & SHA-256 JSON backup/restore."""
    _ensure_qapp()
    from hms_office.onote.app import ONoteMainWindow

    win = ONoteMainWindow()
    try:
        swot = win.create_swot_analysis_matrix_page("HMS-OFFICE 2026 Launch", section_title="Strategy")
        assert swot["quadrant_count"] == 4
        assert swot["quadrants"] == ["Strengths", "Weaknesses", "Opportunities", "Threats"]

        # Add a study page with Q:/A: and Term :: Definition cards
        win._cur_page()["blocks"].append({
            "id": "study_1",
            "x": 40.0,
            "y": 540.0,
            "w": 420.0,
            "title": "Study Cards",
            "body": "Q: What protocol powers LAN Co-Editing?\nA: WebSocket + CRDT\nOOXML :: Office Open XML Standard\n",
            "text": "Q: What protocol powers LAN Co-Editing?\nA: WebSocket + CRDT\nOOXML :: Office Open XML Standard\n",
        })

        deck = win.generate_flashcards_spaced_repetition_deck()
        assert deck["algorithm"] == "SM-2" and deck["card_count"] == 2

        srch = win.search_notes_with_regex_context(r"CRDT|OOXML")
        assert srch["match_count"] == 2 and all("snippet" in m for m in srch["matches"])

        bkp = tmp_path / "r34_notebook_backup.json"
        exp = win.export_notebook_json_backup_and_restore(bkp, mode="export")
        assert exp["bytes"] > 0 and len(exp["sha256"]) == 64

        # Mutate live notebook then verify clean restore
        win._nb["sections"] = []
        rest = win.export_notebook_json_backup_and_restore(bkp, mode="restore")
        assert rest["verified"] is True and rest["sha256"] == exp["sha256"]
        assert rest["section_count"] == exp["section_count"]
    finally:
        win.close()
