"""Round 32 REA-driven Office 16 / Pro parity test suite across all 8 HMS applications."""
from __future__ import annotations

import base64
import csv
import json
from pathlib import Path
import zipfile

import fitz
import pytest
from PySide6.QtGui import QColor, QImage
from PySide6.QtWidgets import QApplication

import hms_excel_core
from hms_office.axess.app import AxessMainWindow
from hms_office.epdf.app import EPdfMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def _app() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _make_sample_png_bytes(w: int = 120, h: int = 80, hex_color: str = "#185ABD") -> bytes:
    img = QImage(w, h, QImage.Format.Format_ARGB32)
    img.fill(QColor(hex_color))
    from PySide6.QtCore import QBuffer, QIODevice

    buf = QBuffer()
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    img.save(buf, "PNG")
    return bytes(buf.data())


def test_r32_ecell_reading_order_window_vis_ink_protection_and_hyperlink_base(tmp_path: Path) -> None:
    wb = hms_excel_core.PyWorkbook()
    wb.add_sheet("Sheet2")
    wb.set_cell_input("Sheet1", 0, 0, "RTL Heading")
    wb.set_cell_input("Sheet1", 1, 0, "LTR Detail")
    wb.apply_style_range(
        "Sheet1", 0, 0, 0, 0, json.dumps({"alignment": {"reading_order": 2, "justify_last_line": True}})
    )
    wb.apply_style_range("Sheet1", 1, 0, 1, 0, json.dumps({"alignment": {"reading_order": 1}}))
    wb.set_workbook_window_and_display_options(
        show_border_unselected_tables=False,
        show_ink_annotation=False,
        window_visibility="hidden",
        first_sheet=1,
    )
    wb.set_sheet_window_protection("Sheet1", True)
    wb.set_document_property("hyperlink_base", "https://hms.pro.vn/docs/")

    out = tmp_path / "r32_ecell.xlsx"
    wb.save_xlsx(str(out))

    with zipfile.ZipFile(out, "r") as zf:
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        st_xml = zf.read("xl/styles.xml").decode("utf-8")
        sh_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        app_xml = zf.read("docProps/app.xml").decode("utf-8")

    assert 'showBorderUnselectedTables="0"' in wb_xml
    assert 'showInkAnnotation="0"' in wb_xml
    assert 'visibility="hidden"' in wb_xml
    assert 'firstSheet="1"' in wb_xml
    assert 'justifyLastLine="1"' in st_xml
    assert 'readingOrder="2"' in st_xml
    assert 'readingOrder="1"' in st_xml
    assert 'windowProtection="1"' in sh_xml
    assert "<SharedDoc>false</SharedDoc><HyperlinkBase>https://hms.pro.vn/docs/</HyperlinkBase><HyperlinksChanged>false</HyperlinksChanged>" in app_xml

    wb2 = hms_excel_core.PyWorkbook()
    wb2.load_xlsx(str(out))
    opts = wb2.get_workbook_window_and_display_options()
    assert opts["show_border_unselected_tables"] is False
    assert opts["show_ink_annotation"] is False
    assert opts["window_visibility"] == "hidden"
    assert opts["first_sheet"] == 1
    assert wb2.get_sheet_window_protection("Sheet1") is True
    props = wb2.get_document_properties()
    assert props["hyperlink_base"] == "https://hms.pro.vn/docs/"
    st0 = json.loads(wb2.get_cell_style_json("Sheet1", 0, 0))
    st1 = json.loads(wb2.get_cell_style_json("Sheet1", 1, 0))
    assert st0["alignment"]["reading_order"] == 2
    assert st0["alignment"]["justify_last_line"] is True
    assert st1["alignment"]["reading_order"] == 1
    assert st1["alignment"]["justify_last_line"] is False


def test_r32_werd_drawing_grid_link_styles_two_on_one_proof_rtl_gutter_and_docgrid(tmp_path: Path) -> None:
    _app()
    win = WerdMainWindow()
    try:
        win.editor.setPlainText("HMS R32 Word16 Grid, Link Styles, TwoOnOne, Proof & DocGrid")
        res_doc = win.set_document_grid_and_style_links(
            link_styles=True,
            print_two_on_one=True,
            proof_spelling_clean=True,
            proof_grammar_clean=True,
            drawing_grid_h_twips=120,
            drawing_grid_v_twips=240,
            display_grid_h_every=2,
            display_grid_v_every=3,
            grid_origin_not_margin=True,
        )
        assert res_doc["link_styles"] is True
        assert res_doc["drawing_grid_v_twips"] == 240

        res_sec = win.set_section_doc_grid_and_rtl_gutter(
            rtl_gutter=True,
            doc_grid_type="linesAndChars",
            doc_grid_line_pitch=360,
            doc_grid_char_space=4096,
        )
        assert res_sec["rtl_gutter"] is True
        assert res_sec["doc_grid_type"] == "linesAndChars"

        res_p = win.set_paragraph_right_ind_and_top_punct(
            disable_adjust_right_ind=True,
            top_line_punct=True,
        )
        assert res_p["disable_adjust_right_ind"] is True
        assert res_p["top_line_punct"] is True

        out = tmp_path / "r32_word16.docx"
        win.on_save_file(out)

        with zipfile.ZipFile(out, "r") as zf:
            sxml = zf.read("word/settings.xml").decode("utf-8")
            dxml = zf.read("word/document.xml").decode("utf-8")
        assert '<w:proofState w:spelling="clean" w:grammar="clean"/>' in sxml
        assert "<w:linkStyles/>" in sxml
        assert '<w:drawingGridHorizontalSpacing w:val="120"/>' in sxml
        assert '<w:drawingGridVerticalSpacing w:val="240"/>' in sxml
        assert '<w:displayHorizontalDrawingGridEvery w:val="2"/>' in sxml
        assert '<w:displayVerticalDrawingGridEvery w:val="3"/>' in sxml
        assert "<w:doNotUseMarginsForDrawingGridOrigin/>" in sxml
        assert "<w:printTwoOnOne/>" in sxml
        assert '<w:adjustRightInd w:val="0"/>' in dxml
        assert "<w:topLinePunct/>" in dxml
        assert "<w:rtlGutter/>" in dxml
        assert '<w:docGrid w:type="linesAndChars" w:linePitch="360" w:charSpace="4096"/>' in dxml

        win2 = WerdMainWindow()
        try:
            win2.on_load_file(out)
            g2 = win2.get_document_grid_and_style_links()
            assert g2["link_styles"] is True
            assert g2["print_two_on_one"] is True
            assert g2["proof_spelling_clean"] is True
            assert g2["proof_grammar_clean"] is True
            assert g2["drawing_grid_h_twips"] == 120
            assert g2["drawing_grid_v_twips"] == 240
            assert g2["display_grid_h_every"] == 2
            assert g2["display_grid_v_every"] == 3
            assert g2["grid_origin_not_margin"] is True
            s2 = win2.get_section_doc_grid_and_rtl_gutter()
            assert s2["rtl_gutter"] is True
            assert s2["doc_grid_type"] == "linesAndChars"
            assert s2["doc_grid_line_pitch"] == 360
            assert s2["doc_grid_char_space"] == 4096
            bf0 = win2.editor.document().firstBlock().blockFormat()
            assert bool(bf0.property(0x100000 + 88)) is True
            assert bool(bf0.property(0x100000 + 89)) is True
        finally:
            win2.close()
    finally:
        win.close()


def test_r32_ppoint_highlight_baseline_smallcaps_dblstrike_tabs_pic_border_shadow_and_rtl_deck(tmp_path: Path) -> None:
    _app()
    win = PPointMainWindow()
    try:
        sl = win._cur_slide()
        sl["elements"] = [
            {
                "id": "r32_txt",
                "kind": "roundRect",
                "x_pt": 50.0,
                "y_pt": 60.0,
                "w_pt": 420.0,
                "h_pt": 120.0,
                "text": "HMS R32 Highlight\tSuperscript",
                "font_family": "Segoe UI",
                "font_size_pt": 22.0,
                "fill_color": "#F8FAFC",
                "stroke_color": "#185ABD",
                "stroke_pt": 1.5,
                "align": "center",
            },
            {
                "id": "r32_img",
                "kind": "image",
                "x_pt": 500.0,
                "y_pt": 60.0,
                "w_pt": 180.0,
                "h_pt": 120.0,
                "image_name": "pic_r32.png",
            },
        ]
        win._deck.setdefault("media", {})["pic_r32.png"] = base64.b64encode(_make_sample_png_bytes()).decode("ascii")

        d_res = win.set_deck_rtl_and_title_placeholders(rtl=True, hide_special_placeholders_on_title=True)
        assert d_res == {"rtl": True, "hide_special_placeholders_on_title": True}

        fx = win.set_element_rich_text_fx(
            text_highlight="#FFFF00",
            text_baseline_pct=30,
            small_caps=True,
            double_strike=True,
            underline_style="dbl",
            text_no_wrap=True,
            element_id="r32_txt",
        )
        assert fx["text_highlight"] == "#FFFF00"
        assert fx["text_baseline_pct"] == 30
        assert fx["small_caps"] is True
        assert fx["double_strike"] is True
        assert fx["underline_style"] == "dbl"
        assert fx["text_no_wrap"] is True

        ts = win.set_element_tab_stops([{"pos_pt": 220.0, "align": "ctr"}], element_id="r32_txt")
        assert len(ts["tab_stops"]) == 1

        pb = win.set_image_border_and_shadow(
            stroke_color="#C43E1C", stroke_pt=3.0, shadow=True, element_id="r32_img"
        )
        assert pb["stroke_color"] == "#C43E1C"
        assert pb["shadow"] is True

        out = tmp_path / "r32_ppt16.pptx"
        win.on_save_file(out)

        with zipfile.ZipFile(out, "r") as zf:
            pxml = zf.read("ppt/presentation.xml").decode("utf-8")
            s1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")
        assert 'rtl="1"' in pxml
        assert 'showSpecialPlsOnTitleSld="0"' in pxml
        assert 'wrap="none"' in s1
        assert '<a:tabLst><a:tab pos="2794000" algn="ctr"/></a:tabLst>' in s1
        assert '<a:highlight><a:srgbClr val="FFFF00"/></a:highlight>' in s1
        assert 'baseline="30000"' in s1
        assert 'cap="small"' in s1
        assert 'strike="dblStrike"' in s1
        assert 'u="dbl"' in s1
        assert '<a:ln w="38100"><a:solidFill><a:srgbClr val="C43E1C"/></a:solidFill></a:ln><a:effectLst><a:outerShdw ' in s1

        win2 = PPointMainWindow()
        try:
            win2.on_load_file(out)
            assert win2._deck.get("rtl") is True
            assert win2._deck.get("hide_special_placeholders_on_title") is True
            els = win2._deck["slides"][0]["elements"]
            assert els[0]["text_highlight"] == "#FFFF00"
            assert els[0]["text_baseline_pct"] == 30
            assert els[0]["small_caps"] is True
            assert els[0]["double_strike"] is True
            assert els[0]["underline_style"] == "dbl"
            assert els[0]["text_no_wrap"] is True
            assert len(els[0]["tab_stops"]) == 1
            assert els[1]["stroke_color"] == "#C43E1C"
            assert els[1]["shadow"] is True
        finally:
            win2.close()
    finally:
        win.close()


def test_r32_epdf_contact_sheet_font_audit_table_csv_and_size_split(tmp_path: Path) -> None:
    _app()
    src_pdf = tmp_path / "r32_source.pdf"
    doc = fitz.open()
    for i in range(6):
        doc.new_page(width=595, height=842)
    for i in range(6):
        pg = doc[i]
        pg.insert_text((50, 70), f"HMS-EPDF Report Page {i + 1}", fontsize=16)
        if i == 0:
            # Draw explicit 3x3 ruled table so PyMuPDF find_tables() reliably detects it
            x0, y0, cw, rh = 50.0, 120.0, 140.0, 26.0
            headers = ["SKU", "Product", "Price"]
            rows_data = [["A01", "Widget Pro", "$120"], ["B02", "Sensor X", "$245"]]
            all_rows = [headers] + rows_data
            for r_idx, r_vals in enumerate(all_rows):
                for c_idx, txt in enumerate(r_vals):
                    rect = fitz.Rect(x0 + c_idx * cw, y0 + r_idx * rh, x0 + (c_idx + 1) * cw, y0 + (r_idx + 1) * rh)
                    pg.draw_rect(rect, color=(0.1, 0.1, 0.1), width=0.8)
                    pg.insert_text((rect.x0 + 6, rect.y0 + 17), txt, fontsize=10)
    doc.save(str(src_pdf))
    doc.close()

    win = EPdfMainWindow()
    try:
        win.open_path(src_pdf)
        cs_pdf = tmp_path / "contact_sheet.pdf"
        cs = win.export_contact_sheet_pdf(cs_pdf, cols=3, rows=2, show_labels=True)
        assert cs_pdf.exists()
        assert cs["source_pages"] == 6
        assert cs["sheet_pages"] == 1
        assert cs["grid"] == "3x2"

        fa = win.audit_fonts_and_embedding()
        assert fa["page_count"] == 6
        assert fa["unique_font_count"] >= 1
        assert isinstance(fa["fonts"], list)

        csv_dir = tmp_path / "tables_csv"
        tc = win.export_detected_tables_csv(csv_dir)
        assert tc["table_count"] >= 1
        first_csv = Path(tc["files"][0]["path"])
        assert first_csv.exists()
        with first_csv.open("r", encoding="utf-8") as fh:
            parsed = list(csv.reader(fh))
        assert parsed[0][0] == "SKU"
        assert parsed[1][1] == "Widget Pro"

        split_dir = tmp_path / "split_parts"
        sp = win.split_pdf_by_max_size_mb(split_dir, max_mb=0.005, prefix="chunk")
        assert sp["part_count"] >= 2
        assert sum(p["page_count"] for p in sp["parts"]) == 6
        for part in sp["parts"]:
            assert Path(part["path"]).exists()
    finally:
        win.close()


def test_r32_publi_package_zip_global_replace_wcag_and_certificate_calendar(tmp_path: Path) -> None:
    _app()
    win = PubliMainWindow()
    try:
        cert = win.generate_certificate_or_calendar_template(
            "certificate",
            title="Certificate of Mastery",
            recipient="Tran Minh Khoa",
            year=2026,
            month=12,
            accent_hex="#185ABD",
        )
        assert cert["template_kind"] == "certificate"
        assert cert["frame_count"] >= 10

        # Add a low-contrast frame to verify WCAG audit detects failures accurately
        win._pub_doc["pages"][0]["frames"].append({
            "id": "low_contrast_note",
            "kind": "text",
            "x_mm": 20.0,
            "y_mm": 182.0,
            "w_mm": 80.0,
            "h_mm": 10.0,
            "fill_color": "#FFFFFF",
            "text_color": "#D1D5DB",
            "font_family": "Georgia",
            "font_size_pt": 11.0,
            "text": "Low contrast disclaimer",
        })
        wcag = win.audit_wcag_color_contrast()
        assert wcag["checked_frames"] >= 5
        assert wcag["failing_count"] >= 1
        assert wcag["wcag_aa_ok"] is False

        rep = win.find_and_replace_font_and_color(
            find_font="Georgia",
            replace_font="Cambria",
            find_color="#185ABD",
            replace_color="#0F766E",
        )
        assert rep["font_replacements"] >= 2
        assert rep["color_replacements"] >= 2

        win._pub_doc.setdefault("media", {})["seal_logo.png"] = base64.b64encode(_make_sample_png_bytes(64, 64)).decode("ascii")
        pkg_zip = tmp_path / "r32_print_package.zip"
        pkg = win.package_publication_for_print(pkg_zip)
        assert pkg_zip.exists()
        assert "Cambria" in pkg["fonts"]
        assert "#0F766E" in pkg["color_swatches"]
        assert pkg["link_count"] == 1
        with zipfile.ZipFile(pkg_zip, "r") as zf:
            names = set(zf.namelist())
            assert "publication.hpub" in names
            assert "manifest.json" in names
            assert "links/seal_logo.png" in names

        cal = win.generate_certificate_or_calendar_template(
            "calendar", title="HMS Schedule", year=2026, month=12, accent_hex="#185ABD"
        )
        assert cal["template_kind"] == "calendar"
        assert cal["frame_count"] >= 35
    finally:
        win.close()


def test_r32_axess_index_advisor_benchmark_jsonl_and_sql_linter(tmp_path: Path) -> None:
    _app()
    win = AxessMainWindow()
    try:
        win.db.conn.execute("CREATE TABLE orders_r32 (id INTEGER PRIMARY KEY, customer TEXT, region TEXT, amount REAL)")
        win.db.conn.executemany(
            "INSERT INTO orders_r32(customer, region, amount) VALUES (?, ?, ?)",
            [(f"Cust{i}", "APAC" if i % 2 == 0 else "EU", float(100 + i * 5)) for i in range(60)],
        )
        win.db.conn.commit()

        adv = win.run_index_advisor_and_query_plan("SELECT id, amount FROM orders_r32 WHERE region = 'APAC' ORDER BY amount")
        assert "orders_r32" in adv["full_scan_tables"]
        assert any("CREATE INDEX IF NOT EXISTS" in r["ddl"] and "region" in r["ddl"] for r in adv["recommendations"])

        bm = win.benchmark_sql_query("SELECT region, COUNT(*) FROM orders_r32 GROUP BY region", iterations=8)
        assert bm["iterations"] == 8
        assert bm["row_count"] == 2
        assert bm["min_ms"] >= 0.0 and bm["max_ms"] >= bm["min_ms"]

        jl = tmp_path / "orders.jsonl"
        ex = win.export_table_jsonl("orders_r32", jl)
        assert jl.exists() and ex["rows"] == 60
        im = win.import_table_jsonl(jl, "orders_r32_copy", replace=True)
        assert im["rows_imported"] == 60
        cnt = win.db.conn.execute("SELECT COUNT(*) FROM orders_r32_copy").fetchone()[0]
        assert cnt == 60

        lint_bad = win.lint_sql_query("DELETE FROM orders_r32")
        assert lint_bad["high_severity_count"] == 1
        assert any(w["code"] == "MUTATION_NO_WHERE" for w in lint_bad["warnings"])
        lint_multi = win.lint_sql_query("SELECT * FROM orders_r32, orders_r32_copy WHERE customer LIKE '%Cust%' AND id NOT IN (1, 2)")
        codes = {w["code"] for w in lint_multi["warnings"]}
        assert {"SELECT_STAR", "IMPLICIT_CROSS_JOIN", "LEADING_WILDCARD_LIKE", "NOT_IN_NULL_RISK"}.issubset(codes)
    finally:
        win.close()


def test_r32_outlok_sla_contact_dedupe_focus_heatmap_and_csv(tmp_path: Path) -> None:
    _app()
    win = OutlokMainWindow(db_path=tmp_path / "r32_mail.db")
    try:
        st = win.store
        st.conn.execute(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body) VALUES (?,?,?,?,?,?,?)",
            ("u_in_1", "Inbox", "Q4 Budget Review", "alice@acme.com", "me@hms.vn", "2026-12-01 09:00:00", "Please review."),
        )
        st.conn.execute(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body) VALUES (?,?,?,?,?,?,?)",
            ("u_out_1", "Sent", "Re: Q4 Budget Review", "me@hms.vn", "alice@acme.com", "2026-12-01 11:30:00", "Approved!"),
        )
        st.conn.execute(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body) VALUES (?,?,?,?,?,?,?)",
            ("u_in_2", "Inbox", "Vendor Contract", "bob@vendor.io", "me@hms.vn", "2026-12-01 08:00:00", "Urgent sign-off."),
        )
        st.conn.execute(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body) VALUES (?,?,?,?,?,?,?)",
            ("u_out_2", "Sent", "RE: Vendor Contract", "me@hms.vn", "bob@vendor.io", "2026-12-03 08:00:00", "Signed."),
        )
        st.conn.execute(
            "INSERT INTO contacts(full_name, email, phone, org, title) VALUES (?,?,?,?,?)",
            ("Nguyen Van A", "nva@hms.vn", "", "HMS Corp", ""),
        )
        st.conn.execute(
            "INSERT INTO contacts(full_name, email, phone, org, title) VALUES (?,?,?,?,?)",
            ("Nguyen Van A", "NVA@HMS.VN", "0901234567", "", "CTO"),
        )
        st.conn.execute(
            "INSERT INTO events(uid, summary, dtstart, dtend, location, description) VALUES (?,?,?,?,?,?)",
            ("ev1", "Sprint Planning", "2026-12-01 10:00", "2026-12-01 12:00", "Room A", "Planning"),
        )
        st.conn.execute(
            "INSERT INTO events(uid, summary, dtstart, dtend, location, description) VALUES (?,?,?,?,?,?)",
            ("ev2", "Architecture Sync", "2026-12-01 14:00", "2026-12-01 15:30", "Zoom", "Design"),
        )
        st.conn.commit()

        sla = win.compute_response_time_and_sla_metrics(sla_hours=24.0)
        assert sla["paired_threads"] >= 2
        assert sla["within_sla_count"] >= 1
        assert sla["breached_sla_count"] >= 1

        dry = win.deduplicate_and_merge_contacts(dry_run=True)
        assert dry["duplicates_found"] >= 1
        assert dry["removed_count"] == 0
        applied = win.deduplicate_and_merge_contacts(dry_run=False)
        assert applied["removed_count"] >= 1
        row_c = st.conn.execute("SELECT phone, org, title FROM contacts WHERE lower(email)='nva@hms.vn'").fetchone()
        assert row_c["phone"] == "0901234567" and row_c["org"] == "HMS Corp" and row_c["title"] == "CTO"

        hm = win.compute_calendar_focus_time_and_heatmap(start_date="2026-12-01", days=3, work_start_hour=9, work_end_hour=18)
        assert hm["daily"][0]["meeting_hours"] == pytest.approx(3.5, abs=0.05)
        assert hm["daily"][0]["focus_hours"] == pytest.approx(5.5, abs=0.05)
        assert len(hm["daily"][0]["free_focus_blocks"]) == 3

        csv_p = tmp_path / "mailbox_inbox.csv"
        ce = win.export_mailbox_to_csv(csv_p, folder="Inbox")
        assert csv_p.exists() and ce["row_count"] >= 2
    finally:
        win.close()


def test_r32_onote_daily_journal_obsidian_vault_reading_time_and_epub3(tmp_path: Path) -> None:
    _app()
    win = ONoteMainWindow()
    try:
        dj1 = win.create_or_open_daily_journal_page("2026-12-05")
        assert dj1["created"] is True
        dj2 = win.create_or_open_daily_journal_page("2026-12-05")
        assert dj2["created"] is False
        assert dj2["section_index"] == dj1["section_index"]
        assert dj2["page_index"] == dj1["page_index"]

        # Add an image block & rich prose for Obsidian + Reading Time + EPUB verification
        pg = win._nb["sections"][dj1["section_index"]]["pages"][dj1["page_index"]]
        pg["blocks"].append({
            "id": "prose_r32",
            "kind": "text",
            "x": 28.0,
            "y": 410.0,
            "w": 520.0,
            "h": 120.0,
            "text": "Architecture engineering architecture verification [[Release Checklist]] " * 12,
        })
        pg["blocks"].append({
            "id": "img_r32",
            "kind": "image",
            "x": 28.0,
            "y": 540.0,
            "w": 160.0,
            "h": 100.0,
            "image_name": "diagram_r32.png",
            "image_b64": base64.b64encode(_make_sample_png_bytes(64, 48)).decode("ascii"),
        })

        vault_dir = tmp_path / "obsidian_vault"
        vault = win.export_obsidian_markdown_vault(vault_dir)
        assert vault["markdown_count"] >= 1
        assert vault["asset_count"] == 1
        assert (vault_dir / "attachments" / "diagram_r32.png").exists()
        sample_md = Path(vault["files"][-1]).read_text(encoding="utf-8")
        assert sample_md.startswith("---\n")
        assert "![[diagram_r32.png]]" in sample_md

        stats = win.compute_reading_time_and_word_frequency(top_n=10, min_len=4)
        assert stats["total_words"] >= 60
        assert stats["total_reading_minutes"] > 0.0
        top_words = {w["word"] for w in stats["top_words"]}
        assert "architecture" in top_words

        epub_p = tmp_path / "r32_notebook.epub"
        ep = win.export_notebook_epub(epub_p, author="HMS Engineering")
        assert epub_p.exists() and ep["chapter_count"] >= 1
        with zipfile.ZipFile(epub_p, "r") as zf:
            infos = zf.infolist()
            assert infos[0].filename == "mimetype"
            assert infos[0].compress_type == zipfile.ZIP_STORED
            assert zf.read("mimetype") == b"application/epub+zip"
            assert "META-INF/container.xml" in zf.namelist()
            assert "OEBPS/content.opf" in zf.namelist()
            assert "OEBPS/nav.xhtml" in zf.namelist()
    finally:
        win.close()
