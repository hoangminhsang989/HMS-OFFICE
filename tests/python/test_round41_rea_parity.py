"""Round 41 REA Office 16 Parity & 8-App Suite Regression Tests."""

from __future__ import annotations

import json
from pathlib import Path
import zipfile

import fitz
import pytest
from PySide6.QtCore import QRectF
from PySide6.QtGui import QColor, QImage, QPainter

from hms_office.axess.app import AxessMainWindow
from hms_office.epdf.app import EPdfMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.ppoint.canvas import paint_slide
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def _make_tiny_png(path: Path) -> Path:
    img = QImage(64, 32, QImage.Format.Format_RGBA8888)
    img.fill(QColor("#185ABD"))
    p = QPainter(img)
    p.fillRect(0, 0, 20, 32, QColor("#0F766E"))
    p.end()
    img.save(str(path), "PNG")
    return path


def test_r41_excel16_x14_iconset_legacy_drawing_hf_and_of_pie_chart(tmp_path: Path) -> None:
    import hms_excel_core

    wb = hms_excel_core.PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "Segment")
    wb.set_cell_input("Sheet1", 0, 1, "Value")
    for idx, (cat, val) in enumerate([("Enterprise", 42), ("Cloud", 28), ("Support", 14), ("Training", 10), ("Other", 6)], start=1):
        wb.set_cell_input("Sheet1", idx, 0, cat)
        wb.set_cell_input("Sheet1", idx, 1, str(val))

    wb.add_cf_rule("Sheet1", "B2:B6", {"kind": "icon_set", "icon_set": "3Triangles"})
    logo_path = _make_tiny_png(tmp_path / "hf_logo.png")
    wb.set_page_setup("Sheet1", {"odd_header": "&C&G"})
    wb.set_sheet_header_footer_picture("Sheet1", "CH", logo_path.read_bytes(), "png", 48.0, 24.0, "HMS Logo")
    wb.create_chart(
        "Sheet1",
        chart_type="pie_of_pie",
        series=[
            {
                "name": "Revenue",
                "categories_formula": "Sheet1!$A$2:$A$6",
                "values_formula": "Sheet1!$B$2:$B$6",
            }
        ],
        x=300.0,
        y=24.0,
        width=420.0,
        height=280.0,
        title="Revenue Breakdown (Pie of Pie)",
        gap_width_pct=150,
        of_pie_split_type="pos",
        of_pie_split_pos=2.0,
        of_pie_second_size_pct=75,
    )

    out_xlsx = tmp_path / "r41_excel.xlsx"
    wb.save_xlsx(str(out_xlsx))

    with zipfile.ZipFile(out_xlsx, "r") as zf:
        names = set(zf.namelist())
        sxml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        cxml = zf.read("xl/charts/chart1.xml").decode("utf-8")
        assert "xl/drawings/vmlDrawing1.vml" in names
        assert "xl/drawings/_rels/vmlDrawing1.vml.rels" in names
        assert "<x14:conditionalFormattings>" in sxml
        assert 'iconSet="3Triangles"' in sxml
        assert "<legacyDrawingHF " in sxml
        assert "<c:ofPieChart>" in cxml
        assert '<c:ofPieType val="pie"/>' in cxml
        assert '<c:splitType val="pos"/>' in cxml
        assert '<c:splitPos val="2"/>' in cxml
        assert '<c:secondPieSize val="75"/>' in cxml

    wb2 = hms_excel_core.PyWorkbook.from_xlsx(str(out_xlsx))
    hf = wb2.get_sheet_header_footer_picture("Sheet1", "CH")
    assert hf is not None
    assert hf["title"] == "HMS Logo"
    assert len(hf["bytes"]) > 50
    assert abs(float(hf["width_pt"]) - 48.0) < 0.2
    charts = wb2.list_charts("Sheet1")
    assert len(charts) == 1
    assert charts[0]["chart_type"] == "pie_of_pie"
    assert charts[0]["of_pie_split_type"] == "pos"
    assert abs(float(charts[0]["of_pie_split_pos"]) - 2.0) < 0.01
    assert int(charts[0]["of_pie_second_size_pct"]) == 75
    cfs = wb2.list_cf_rules("Sheet1")
    assert any(c.get("icon_set") == "3Triangles" for c in cfs)


def test_r41_word16_sym_tracked_move_ptab_and_nobreak_hyphen(qtbot, tmp_path: Path) -> None:
    win = WerdMainWindow()
    qtbot.addWidget(win)
    win.on_new_template("blank")

    r_sym = win.insert_symbol_glyph_run("Wingdings", "F0FC", label_prefix="Compliance Check: ")
    assert r_sym["symbol_font"] == "Wingdings"
    assert r_sym["symbol_char"] == "F0FC"

    r_ptab = win.insert_positional_alignment_tab_line(
        "ISO-27001 Enterprise Standard",
        "Certified",
        alignment="right",
        relative_to="margin",
        leader="dot",
        use_nonbreaking_hyphen=True,
    )
    assert r_ptab["no_break_hyphen_used"] is True
    assert r_ptab["leader"] == "dot"

    r_mv = win.insert_tracked_move_from_to_pair(
        "Section 4.2 security controls relocated to Executive Appendix.",
        group_name="move_r41_sec42",
        author="Nguyen Minh",
        date_utc="2026-12-06T00:15:00Z",
    )
    assert r_mv["group_name"] == "move_r41_sec42"

    audit = win.audit_word16_symbols_moves_and_ptabs_parity()
    assert audit["parity_ok"] is True
    assert audit["symbol_count"] == 1
    assert "move_r41_sec42" in audit["paired_move_groups"]
    assert audit["ptab_count"] == 1
    assert audit["no_break_hyphen_count"] >= 1

    out_docx = tmp_path / "r41_word.docx"
    win.on_save_file(out_docx)
    with zipfile.ZipFile(out_docx, "r") as zf:
        dxml = zf.read("word/document.xml").decode("utf-8")
        assert '<w:sym w:font="Wingdings" w:char="F0FC"/>' in dxml
        assert '<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="dot"/>' in dxml
        assert "<w:noBreakHyphen/>" in dxml
        assert 'w:name="move_r41_sec42"' in dxml
        assert "<w:moveFrom " in dxml and "<w:moveTo " in dxml

    win2 = WerdMainWindow()
    qtbot.addWidget(win2)
    win2.on_load_file(out_docx)
    audit2 = win2.audit_word16_symbols_moves_and_ptabs_parity()
    assert audit2["parity_ok"] is True
    assert audit2["symbols"][0]["font"] == "Wingdings"
    assert audit2["symbols"][0]["char"] == "F0FC"
    assert "move_r41_sec42" in audit2["paired_move_groups"]
    assert audit2["ptabs"][0]["leader"] == "dot"


def test_r41_ppoint16_of_pie_freeform_table_style_guid_and_mouseover(qtbot, tmp_path: Path) -> None:
    win = PPointMainWindow()
    qtbot.addWidget(win)
    win.on_new_template("blank")

    ch = win.insert_of_pie_callout_chart(
        subtype="pie_of_pie",
        title="FY26 Revenue Split",
        categories=["Enterprise", "Cloud", "Support", "Training", "Other"],
        values=[42.0, 28.0, 14.0, 10.0, 6.0],
        split_type="pos",
        split_pos=2.0,
        second_size_pct=75,
    )
    assert ch["chart_type"] == "pie_of_pie"

    ff = win.insert_custom_freeform_vector_shape(
        text="Native Freeform Flow",
        fill_color="#185ABD",
        stroke_color="#0F2B5B",
    )
    assert ff["has_cubic_bezier"] is True

    tbl = win.apply_mouseover_action_and_table_style_guid(
        table_style_id="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}",
        hover_shape_id=ff["id"],
        text_hover_url="https://hms.pro.vn/docs",
    )
    assert tbl["table_style_id"] == "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"
    assert tbl["hover_shape_id"] == ff["id"]

    # Verify QPainter slide render produces rich non-blank pixels
    img = QImage(960, 540, QImage.Format.Format_RGBA8888)
    img.fill(QColor("#FFFFFF"))
    p = QPainter(img)
    paint_slide(p, QRectF(0, 0, 960, 540), win._deck["slides"][0], 960.0, 540.0, {})
    p.end()
    non_white = sum(
        1
        for y in range(0, 540, 6)
        for x in range(0, 960, 6)
        if img.pixelColor(x, y) != QColor("#FFFFFF")
    )
    assert non_white > 1200

    out_pptx = tmp_path / "r41_ppt.pptx"
    win.on_save_file(out_pptx)
    with zipfile.ZipFile(out_pptx, "r") as zf:
        sxml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
        cxml = zf.read("ppt/charts/chart1.xml").decode("utf-8")
        assert "<c:ofPieChart>" in cxml
        assert '<c:ofPieType val="pie"/>' in cxml
        assert "<a:custGeom>" in sxml and "<a:cubicBezTo>" in sxml
        assert "<a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId>" in sxml
        assert "<a:hlinkMouseOver " in sxml

    win2 = PPointMainWindow()
    qtbot.addWidget(win2)
    win2.on_load_file(out_pptx)
    elems = win2._deck["slides"][0]["elements"]
    ch_el = next(e for e in elems if e.get("kind") == "chart")
    ff_el = next(e for e in elems if e.get("kind") == "freeform")
    tbl_el = next(e for e in elems if e.get("kind") == "table")
    assert ch_el["chart"]["chart_type"] == "pie_of_pie"
    assert int(ch_el["chart"]["of_pie_second_size"]) == 75
    assert len(ff_el["custom_path"]) >= 8
    assert ff_el["text_hover_url"] == "https://hms.pro.vn/docs"
    assert tbl_el["table_style_id"] == "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"


def test_r41_epdf_poster_tiling_portfolio_grayscale_and_boxes_audit(qtbot, tmp_path: Path) -> None:
    seed_pdf = tmp_path / "seed_color.pdf"
    doc = fitz.open()
    pg = doc.new_page(width=595.0, height=842.0)
    sh = pg.new_shape()
    sh.draw_rect(fitz.Rect(36, 36, 559, 140))
    sh.finish(fill=(0.09, 0.35, 0.74), color=None)
    sh.draw_rect(fitz.Rect(36, 170, 280, 420))
    sh.finish(fill=(0.77, 0.24, 0.11), color=(0.1, 0.1, 0.1), width=1.2)
    sh.draw_rect(fitz.Rect(310, 170, 559, 420))
    sh.finish(fill=(0.06, 0.46, 0.43), color=(0.1, 0.1, 0.1), width=1.2)
    sh.commit()
    pg.insert_textbox(fitz.Rect(50, 58, 540, 120), "HMS-EPDF POSTER BLUEPRINT 2026", fontsize=22.0, fontname="hebo", color=(1, 1, 1))
    pg.insert_textbox(fitz.Rect(50, 460, 540, 540), "High-resolution engineering poster for 2x2 overlap tiling and grayscale press conversion.", fontsize=13.0, fontname="helv", color=(0.1, 0.1, 0.1))
    doc.save(str(seed_pdf))
    doc.close()

    win = EPdfMainWindow()
    qtbot.addWidget(win)
    win.open_path(seed_pdf)

    tiles_pdf = tmp_path / "poster_2x2.pdf"
    t_res = win.apply_poster_tiling_split_pdf(tiles_pdf, page_idx=0, tile_cols=2, tile_rows=2, overlap_pt=18.0, add_cut_marks=True)
    assert t_res["tile_count"] == 4
    assert tiles_pdf.exists() and tiles_pdf.stat().st_size > 1000
    tdoc = fitz.open(str(tiles_pdf))
    assert len(tdoc) == 4
    tdoc.close()

    port_pdf = tmp_path / "portfolio.pdf"
    p_res = win.add_pdf_portfolio_embedded_attachments_and_manifest(
        [
            {"name": "bom.csv", "data": "sku,qty\nHMS-01,12\n", "description": "Bill of Materials"},
            {"name": "spec.json", "data": b'{"version":"41.0"}', "description": "Spec Metadata"},
        ],
        dest_pdf=port_pdf,
    )
    assert p_res["added_count"] == 2
    assert set(p_res["embedded_names"]) >= {"bom.csv", "spec.json"}
    assert len(p_res["manifest"][0]["sha256"]) == 64
    vport = fitz.open(str(port_pdf))
    assert set(vport.embfile_names()) >= {"bom.csv", "spec.json"}
    vport.close()

    gray_pdf = tmp_path / "grayscale.pdf"
    g_res = win.convert_pdf_pages_to_grayscale_print_optimized(gray_pdf, dpi=120)
    assert g_res["pages_converted"] == 1
    assert g_res["verified_device_gray"] is True

    audit = win.audit_pdf_fonts_embedding_and_page_boxes()
    assert audit["page_count"] == 1
    assert audit["font_count"] >= 1
    assert abs(audit["page_boxes"][0]["mediabox"]["width_pt"] - 595.0) < 0.5


def test_r41_publi_annual_report_baseline_grid_qr_barcode_and_preflight(qtbot) -> None:
    win = PubliMainWindow()
    qtbot.addWidget(win)

    cov = win.generate_executive_annual_report_cover_template(
        year="2026",
        company_name="HMS ENTERPRISE CORP.",
        report_title="ANNUAL REPORT",
        subtitle="Engineering Excellence & Global Growth",
        accent_hex="#185ABD",
    )
    assert cov["frame_count"] >= 16

    qr = win.create_qr_code_and_barcode_vector_block(
        "https://hms.pro.vn/reports/fy2026",
        label="VERIFY",
        x_mm=144.0,
        y_mm=196.0,
        size_mm=48.0,
    )
    assert qr["png_bytes"] > 200
    assert len(qr["payload_sha256"]) == 64

    snap = win.apply_baseline_grid_snap_to_text_frames(grid_mm=4.0, page_idx=0)
    assert snap["snapped_count"] >= 10
    for fr in win._pub_doc["pages"][0]["frames"]:
        if fr.get("kind") == "text":
            assert abs((float(fr["y_mm"]) % 4.0)) < 1e-6 or abs((float(fr["y_mm"]) % 4.0) - 4.0) < 1e-6

    wcag = win.audit_wcag_color_contrast()
    assert wcag["wcag_aa_ok"] is True, wcag
    typo = win.audit_typography_orphans_widows_and_leading()
    assert typo["passed"] is True, typo
    pre = win.audit_preflight_press_readiness_checklist(min_margin_mm=10.0, max_tac_pct=320.0)
    assert pre["ready_for_press"] is True, pre
    assert pre["score"] == 100


def test_r41_axess_fts5_pivot_integrity_vacuum_and_mermaid_erd(qtbot, tmp_path: Path) -> None:
    win = AxessMainWindow()
    qtbot.addWidget(win)
    win.db.conn.execute("PRAGMA foreign_keys = ON")
    win.db.conn.execute("CREATE TABLE departments (id INTEGER PRIMARY KEY, name TEXT NOT NULL)")
    win.db.conn.execute(
        "CREATE TABLE sales_notes ("
        "id INTEGER PRIMARY KEY, dept_id INTEGER REFERENCES departments(id), "
        "region TEXT, quarter TEXT, amount REAL, summary TEXT)"
    )
    win.db.conn.executemany("INSERT INTO departments(id, name) VALUES (?, ?)", [(1, "Cloud"), (2, "Enterprise")])
    win.db.conn.executemany(
        "INSERT INTO sales_notes(id, dept_id, region, quarter, amount, summary) VALUES (?,?,?,?,?,?)",
        [
            (1, 1, "North", "Q1", 120.0, "Native Rust OOXML engine rollout"),
            (2, 1, "North", "Q2", 160.0, "Cloud analytics dashboard upgrade"),
            (3, 2, "South", "Q1", 95.0, "Enterprise Rust compliance milestone"),
            (4, 2, "South", "Q2", 145.0, "Global office parity certification"),
        ],
    )
    win.db.conn.commit()

    fts = win.create_fts5_fulltext_search_index_and_query("sales_notes", ["region", "summary"], "Rust")
    assert fts["indexed_rows"] == 4
    assert fts["hit_count"] == 2
    assert "[" in fts["hits"][0]["highlight"]

    piv = win.compute_pivot_crosstab_summary_table("sales_notes", "region", "quarter", "amount", agg="SUM", dest_table="sales_pivot")
    assert piv["pivot_values"] == ["Q1", "Q2"]
    assert abs(piv["grand_total"] - 520.0) < 0.01
    assert piv["rows"][0]["region"] == "North" and abs(piv["rows"][0]["RowTotal"] - 280.0) < 0.01

    diag = win.run_database_integrity_and_vacuum_diagnostics(run_vacuum=True)
    assert diag["healthy"] is True
    assert diag["integrity_ok"] is True
    assert diag["foreign_key_violation_count"] == 0
    assert diag["vacuum_ran"] is True

    mmd_path = tmp_path / "schema_erd.mmd"
    erd = win.export_schema_erd_mermaid_diagram(dest_mmd=mmd_path)
    assert erd["relationship_count"] >= 1
    assert "erDiagram" in erd["mermaid"]
    assert "departments ||--o{ sales_notes" in erd["mermaid"]
    assert mmd_path.exists()


def test_r41_outlok_mail_merge_sla_vcard_and_domain_analytics(qtbot, tmp_path: Path) -> None:
    win = OutlokMainWindow()
    qtbot.addWidget(win)
    st = win.store
    st.conn.execute("DELETE FROM messages")
    st.conn.execute("DELETE FROM contacts")
    st.conn.executemany(
        "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_read, flagged) VALUES (?,?,?,?,?,?,?,?,?)",
        [
            ("m1", "Inbox", "Q4 Budget Approval", "cfo@hms.pro.vn", "me@hms.pro.vn", "2026-12-05 09:00:00", "Please approve.", 1, 1),
            ("m2", "Sent", "Re: Q4 Budget Approval", "me@hms.pro.vn", "cfo@hms.pro.vn", "2026-12-05 09:45:00", "Approved.", 1, 0),
            ("m3", "Inbox", "Vendor Security Audit", "audit@partner.io", "me@hms.pro.vn", "2026-12-05 08:00:00", "Checklist attached.", 0, 0),
            ("m4", "Sent", "Re: Vendor Security Audit", "me@hms.pro.vn", "audit@partner.io", "2026-12-05 11:30:00", "Done.", 1, 0),
            ("m5", "Quarantine", "Claim Prize Now", "promo@phish-alert.xyz", "me@hms.pro.vn", "2026-12-05 12:00:00", "Click link.", 0, 0),
        ],
    )
    st.conn.executemany(
        "INSERT INTO contacts(full_name, email, phone, org, title) VALUES (?,?,?,?,?)",
        [
            ("Nguyen Minh", "minh@hms.pro.vn", "+84-901-222-333", "HMS Corp", "Chief Architect"),
            ("Tran Lan", "lan@partner.io", "+84-909-444-555", "Partner IO", "PM"),
        ],
    )
    st.conn.commit()

    mm = win.create_mail_merge_campaign_drafts(
        "Welcome {{name}} - {{tier}} Plan",
        "Hi {{name}}, your {{tier}} workspace is live.",
        [
            {"name": "An", "email": "an@hms.pro.vn", "tier": "Enterprise"},
            {"name": "Binh", "email": "binh@partner.io", "tier": "Pro"},
        ],
    )
    assert mm["created_count"] == 2
    assert "Enterprise" in mm["previews"][0]["subject"]

    sla = win.evaluate_inbox_sla_response_time_metrics(sla_minutes=120.0, user_email="me@hms.pro.vn")
    assert sla["replied_count"] == 2
    assert sla["sla_met_count"] == 1
    assert sla["sla_breached_count"] == 1
    assert abs(sla["sla_compliance_pct"] - 50.0) < 0.1

    vcf_path = tmp_path / "contacts.vcf"
    vc = win.export_contacts_to_vcard_vcf_bundle(vcf_path)
    assert vc["contact_count"] == 2
    vcf_txt = vcf_path.read_text(encoding="utf-8")
    assert "BEGIN:VCARD" in vcf_txt and "FN:Nguyen Minh" in vcf_txt and "ORG:HMS Corp" in vcf_txt

    dom = win.build_sender_domain_analytics_and_quarantine_report(trusted_domains=["hms.pro.vn"])
    assert dom["unique_domains"] >= 3
    assert "phish-alert.xyz" in dom["high_risk_domains"]


def test_r41_onote_retrospective_backlink_graph_wiki_and_spaced_repetition(qtbot, tmp_path: Path) -> None:
    win = ONoteMainWindow()
    qtbot.addWidget(win)
    win._nb = {
        "title": "HMS Engineering Wiki",
        "sections": [
            {
                "id": "sec_arch",
                "title": "Architecture",
                "color": "#7719AA",
                "pages": [
                    {
                        "id": "pg_core",
                        "title": "Rust Core",
                        "blocks": [
                            {
                                "id": "b1",
                                "title": "Overview",
                                "body": "See [[OOXML Spec]] for XML rules.\nOOXML :: Office Open XML ISO/IEC 29500 standard\nQ: What chart tag stores Pie-of-Pie?\nA: c:ofPieChart",
                            }
                        ],
                        "ink_strokes": [],
                    },
                    {
                        "id": "pg_spec",
                        "title": "OOXML Spec",
                        "blocks": [
                            {
                                "id": "b2",
                                "title": "Cross Reference",
                                "body": "Implemented inside [[Rust Core]] with zero warnings.",
                            }
                        ],
                        "ink_strokes": [],
                    },
                    {
                        "id": "pg_orphan",
                        "title": "Scratch Pad",
                        "blocks": [{"id": "b3", "title": "Note", "body": "Standalone draft"}],
                        "ink_strokes": [],
                    },
                ],
            }
        ],
        "flashcards": [],
    }
    win._sec_idx = 0
    win._page_idx = 0

    retro = win.create_retrospective_sprint_review_page(
        "Sprint 41",
        went_well=["Excel x14 IconSet passed live COM", "PowerPoint ofPieChart rendered cleanly"],
        needs_improvement=["Faster wheel packaging"],
        action_items=["Add CI visual diff @Minh"],
    )
    assert retro["section_title"] == "Retrospectives"
    assert retro["block_count"] == 4

    graph = win.build_wikilink_backlinks_knowledge_graph()
    assert graph["edge_count"] == 2
    assert "pg_spec" in graph["nodes"]["pg_core"]["backlinks"]
    assert "pg_orphan" in graph["orphans"]

    wiki_dir = tmp_path / "static_wiki"
    wiki = win.export_notebook_to_static_html_wiki_bundle(wiki_dir)
    assert wiki["page_count"] == 4
    assert (wiki_dir / "index.html").exists()
    assert (wiki_dir / "graph.json").exists()
    core_html = (wiki_dir / "wiki_pg_core.html").read_text(encoding="utf-8")
    assert "Backlinks (1)" in core_html
    assert 'href="wiki_pg_spec.html"' in core_html

    sr = win.run_spaced_repetition_flashcard_review_queue(quality_map={"OOXML": 5})
    assert sr["total_cards"] == 2
    assert sr["reviewed_count"] == 1
    assert sr["due_count"] == 1
    reviewed_card = next(c for c in sr["cards"] if c["front"] == "OOXML")
    assert reviewed_card["repetitions"] == 1
    assert reviewed_card["interval_days"] == 1
