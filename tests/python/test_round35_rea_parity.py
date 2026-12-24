"""Round 35 REA Parity & Pro-Feature End-to-End Test Suite across all 8 HMS-OFFICE apps."""
from __future__ import annotations

import base64
import sqlite3
import zipfile
from pathlib import Path

import pytest


def _ensure_qapp():
    from PySide6.QtWidgets import QApplication

    return QApplication.instance() or QApplication([])


def test_r35_01_ecell_excel16_revision_timestamps_app_flags_ole_size_smart_tag_custom_paper(tmp_path: Path) -> None:
    """HMS-ECELL: revision/created/modified, DocSecurity/ScaleCrop/SharedDoc/LinksUpToDate/HyperlinksChanged, defaultThemeVersion, oleSize, smartTagPr, baseColWidth, paperWidth/Height."""
    import hms_excel_core as core

    wb = core.PyWorkbook()
    wb.rename_sheet(wb.sheet_names()[0], "R35Sheet")
    wb.set_cell_input("R35Sheet", 0, 0, "HMS-ECELL Round 35")
    wb.set_document_property("revision", "7")
    wb.set_document_property("created", "2026-12-01T09:15:00Z")
    wb.set_document_property("modified", "2026-12-05T14:45:00Z")
    wb.set_workbook_app_flags_and_smart_tags(
        doc_security=4,
        scale_crop=True,
        shared_doc=True,
        links_up_to_date=True,
        hyperlinks_changed=True,
        default_theme_version=166925,
        ole_size_ref="A1:F20",
        smart_tag_embed=True,
        smart_tag_show="noIndicator",
    )
    wb.set_sheet_base_col_width_and_custom_paper(
        "R35Sheet",
        base_col_width=10,
        paper_width_mm=210.0,
        paper_height_mm=297.0,
    )

    out_xlsx = tmp_path / "r35_ecell.xlsx"
    wb.save_xlsx(str(out_xlsx))

    with zipfile.ZipFile(out_xlsx, "r") as zf:
        core_xml = zf.read("docProps/core.xml").decode("utf-8")
        app_xml = zf.read("docProps/app.xml").decode("utf-8")
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        sh_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")

    assert "<cp:revision>7</cp:revision>" in core_xml
    assert "2026-12-01T09:15:00Z" in core_xml
    assert "2026-12-05T14:45:00Z" in core_xml
    assert "<DocSecurity>4</DocSecurity>" in app_xml
    assert "<ScaleCrop>true</ScaleCrop>" in app_xml
    assert "<SharedDoc>true</SharedDoc>" in app_xml
    assert "<LinksUpToDate>true</LinksUpToDate>" in app_xml
    assert "<HyperlinksChanged>true</HyperlinksChanged>" in app_xml
    assert 'defaultThemeVersion="166925"' in wb_xml
    assert '<oleSize ref="A1:F20"/>' in wb_xml
    assert '<smartTagPr embed="1" show="noIndicator"/>' in wb_xml
    assert wb_xml.index("<calcPr") < wb_xml.index("<oleSize") < wb_xml.index("<smartTagPr")
    assert 'baseColWidth="10"' in sh_xml
    assert 'paperWidth="210mm"' in sh_xml
    assert 'paperHeight="297mm"' in sh_xml

    rt = core.PyWorkbook.from_xlsx(str(out_xlsx))
    dp = rt.get_document_properties()
    assert dp["revision"] == "7"
    assert dp["created"] == "2026-12-01T09:15:00Z"
    assert dp["modified"] == "2026-12-05T14:45:00Z"
    af = rt.get_workbook_app_flags_and_smart_tags()
    assert af["doc_security"] == 4
    assert af["scale_crop"] is True
    assert af["shared_doc"] is True
    assert af["links_up_to_date"] is True
    assert af["hyperlinks_changed"] is True
    assert af["default_theme_version"] == 166925
    assert af["ole_size_ref"] == "A1:F20"
    assert af["smart_tag_embed"] is True
    assert af["smart_tag_show"] == "noIndicator"
    sp = rt.get_sheet_base_col_width_and_custom_paper("R35Sheet")
    assert sp["base_col_width"] == 10
    assert abs(sp["paper_width_mm"] - 210.0) < 0.01
    assert abs(sp["paper_height_mm"] - 297.0) < 0.01


def test_r35_02_werd_word16_app_props_compat_forms_pgborders_and_line_num(tmp_path: Path) -> None:
    """HMS-EDOC: Company/Manager/HyperlinkBase in app.xml, compatMode=15, formsDesign, alignBordersAndEdges, alwaysShowPlaceholderText, clickAndTypeStyle, defaultTableStyle, pgBorders & lnNumType."""
    _ensure_qapp()
    from hms_office.werd.app import WerdMainWindow

    win = WerdMainWindow()
    try:
        win.editor.setPlainText("HMS-EDOC Round 35 Word 16 Parity Document\nSecond line for margin numbering.")
        win.set_document_extended_props_and_compat(
            doc_company="HMS Technology Corp",
            doc_manager="Chief Architect",
            doc_hyperlink_base="https://hms.pro.vn/docs/",
            compat_mode=15,
            forms_design=True,
            align_borders_and_edges=True,
            always_show_placeholder_text=True,
            click_and_type_style="Normal",
            default_table_style="TableGrid",
        )
        win.set_section_border_display_and_line_num_options(
            page_border_color="#1E3A8A",
            page_border_sz=16,
            page_border_offset_from="text",
            page_border_z_order="back",
            page_border_display="firstPage",
            line_numbering=True,
            line_num_count_by=2,
            line_num_start=5,
            line_num_distance_twips=360,
            line_num_restart="continuous",
        )

        out_docx = tmp_path / "r35_werd.docx"
        win.on_save_file(out_docx)
        assert out_docx.exists()

        with zipfile.ZipFile(out_docx, "r") as zf:
            app_xml = zf.read("docProps/app.xml").decode("utf-8")
            sxml = zf.read("word/settings.xml").decode("utf-8")
            dxml = zf.read("word/document.xml").decode("utf-8")

        assert "<Company>HMS Technology Corp</Company>" in app_xml
        assert "<Manager>Chief Architect</Manager>" in app_xml
        assert "<HyperlinkBase>https://hms.pro.vn/docs/</HyperlinkBase>" in app_xml
        assert 'w:name="compatibilityMode"' in sxml and 'w:val="15"' in sxml
        assert "<w:formsDesign/>" in sxml
        assert "<w:alignBordersAndEdges/>" in sxml
        assert "<w:alwaysShowPlaceholderText/>" in sxml
        assert '<w:clickAndTypeStyle w:val="Normal"/>' in sxml
        assert '<w:defaultTableStyle w:val="TableGrid"/>' in sxml
        assert 'w:offsetFrom="text" w:zOrder="back" w:display="firstPage"' in dxml
        assert '<w:lnNumType w:countBy="2" w:start="4" w:distance="360" w:restart="continuous"/>' in dxml

        win2 = WerdMainWindow()
        try:
            win2.on_load_file(out_docx)
            ext = win2.get_document_extended_props_and_compat()
            assert ext["doc_company"] == "HMS Technology Corp"
            assert ext["doc_manager"] == "Chief Architect"
            assert ext["doc_hyperlink_base"] == "https://hms.pro.vn/docs/"
            assert ext["compat_mode"] == 15
            assert ext["forms_design"] is True
            assert ext["align_borders_and_edges"] is True
            assert ext["always_show_placeholder_text"] is True
            assert ext["click_and_type_style"] == "Normal"
            assert ext["default_table_style"] == "TableGrid"
            sec = win2.get_section_border_display_and_line_num_options()
            assert sec["page_border_offset_from"] == "text"
            assert sec["page_border_z_order"] == "back"
            assert sec["page_border_display"] == "firstPage"
            assert sec["line_numbering"] is True
            assert sec["line_num_count_by"] == 2
            assert sec["line_num_start"] == 5
            assert sec["line_num_distance_twips"] == 360
            assert sec["line_num_restart"] == "continuous"
        finally:
            win2.close()
    finally:
        win.close()


def test_r35_03_ppoint_ppt16_app_props_3d_camera_bevel_bottom_roman_list_dur_duotone(tmp_path: Path) -> None:
    """HMS-ESHOW: app.xml props, 3D camera+lightRig+bevelB, Roman list + marR, p14:dur, and picture duotone+blur."""
    _ensure_qapp()
    from PySide6.QtCore import QBuffer, QIODevice, QRectF
    from PySide6.QtGui import QColor, QImage, QPainter
    from hms_office.ppoint.app import PPointMainWindow
    from hms_office.ppoint.canvas import paint_slide

    win = PPointMainWindow()
    try:
        win.set_deck_extended_properties(
            presentation_format="On-screen Show (16:9)",
            doc_manager="VP Engineering",
            doc_company="HMS Technology Corp",
            doc_hyperlink_base="https://hms.pro.vn/decks/",
        )
        # Create sample RGB gradient image for duotone + blur test
        img = QImage(96, 64, QImage.Format.Format_RGBA8888)
        for yy in range(64):
            for xx in range(96):
                img.setPixelColor(xx, yy, QColor(int(xx * 2.5), int(yy * 3.8), 160))
        qbuf = QBuffer()
        qbuf.open(QIODevice.OpenModeFlag.WriteOnly)
        img.save(qbuf, "PNG")
        b64 = base64.b64encode(bytes(qbuf.data())).decode("ascii")
        win._deck.setdefault("media", {})["grad_r35.png"] = b64

        sl = win._deck["slides"][0]
        sl["elements"] = [
            {
                "id": "el_3d",
                "kind": "rect",
                "x_pt": 40.0,
                "y_pt": 50.0,
                "w_pt": 220.0,
                "h_pt": 130.0,
                "fill_color": "#1D4ED8",
                "text": "3D Camera & BevelB",
                "text_color": "#FFFFFF",
                "font_size_pt": 16.0,
                "bold": True,
            },
            {
                "id": "el_roman",
                "kind": "textbox",
                "x_pt": 290.0,
                "y_pt": 50.0,
                "w_pt": 320.0,
                "h_pt": 150.0,
                "text": "Architecture Overview\nOOXML Parity Verification\nDirectWrite Visual Audit",
                "font_size_pt": 15.0,
                "text_color": "#0F172A",
            },
            {
                "id": "el_pic",
                "kind": "image",
                "x_pt": 40.0,
                "y_pt": 220.0,
                "w_pt": 240.0,
                "h_pt": 160.0,
                "image_name": "grad_r35.png",
            },
        ]
        win.set_element_3d_camera_and_bottom_bevel(
            camera_preset="orthographicFront",
            camera_rot_lat_deg=330.0,
            camera_rot_lon_deg=335.0,
            camera_rot_rev_deg=350.0,
            light_rig="legacyFlat3",
            light_dir="tl",
            bevel_preset="relaxedInset",
            bevel_width_pt=6.0,
            bevel_height_pt=4.0,
            bevel_bottom_preset="cross",
            bevel_bottom_width_pt=5.0,
            bevel_bottom_height_pt=3.0,
            element_id="el_3d",
        )
        win.set_element_numbering_style_and_right_indent(
            bullet_num_type="romanUcPeriod",
            bullet_start_at=3,
            para_right_indent_pt=24.0,
            element_id="el_roman",
        )
        win.set_picture_duotone_and_blur(
            duotone_dark="#1E3A8A",
            duotone_light="#FDE68A",
            blur_pt=4.5,
            element_id="el_pic",
        )
        win.set_slide_transition_duration_ms(1750, transition="fade", slide_idx=0)

        # Render canvas to ensure zero paint exceptions
        canvas_img = QImage(960, 540, QImage.Format.Format_RGBA8888)
        canvas_img.fill(QColor("#FFFFFF"))
        p = QPainter(canvas_img)
        paint_slide(p, QRectF(0, 0, 960, 540), sl, 960.0, 540.0, win._deck["media"])
        p.end()

        out_pptx = tmp_path / "r35_ppoint.pptx"
        win.on_save_file(out_pptx)
        assert out_pptx.exists()

        with zipfile.ZipFile(out_pptx, "r") as zf:
            axml = zf.read("docProps/app.xml").decode("utf-8")
            s1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")

        assert "<PresentationFormat>On-screen Show (16:9)</PresentationFormat>" in axml
        assert "<Manager>VP Engineering</Manager>" in axml
        assert "<Company>HMS Technology Corp</Company>" in axml
        assert "<HyperlinkBase>https://hms.pro.vn/decks/</HyperlinkBase>" in axml
        assert '<a:rot lat="19800000" lon="20100000" rev="21000000"/>' in s1
        assert '<a:lightRig rig="legacyFlat3" dir="tl"/>' in s1
        assert '<a:bevelB w="63500" h="38100" prst="cross"/>' in s1
        assert 'marR="304800"' in s1
        assert '<a:buAutoNum type="romanUcPeriod" startAt="3"/>' in s1
        assert 'p14:dur="1750"' in s1
        assert '<a:blur rad="57150"/>' in s1
        assert '<a:duotone><a:srgbClr val="1E3A8A"/><a:srgbClr val="FDE68A"/></a:duotone>' in s1

        win2 = PPointMainWindow()
        try:
            win2.on_load_file(out_pptx)
            assert win2._deck["presentation_format"] == "On-screen Show (16:9)"
            assert win2._deck["doc_manager"] == "VP Engineering"
            assert win2._deck["doc_company"] == "HMS Technology Corp"
            assert win2._deck["doc_hyperlink_base"] == "https://hms.pro.vn/decks/"
            sl2 = win2._deck["slides"][0]
            assert sl2["transition_duration_ms"] == 1750
            e3 = sl2["elements"][0]
            assert abs(e3["camera_rot_lat_deg"] - 330.0) < 0.1
            assert e3["bevel_bottom_preset"] == "cross"
            er = sl2["elements"][1]
            assert er["bullet_num_type"] == "romanUcPeriod"
            assert er["bullet_start_at"] == 3
            assert abs(er["para_right_indent_pt"] - 24.0) < 0.1
            ep = sl2["elements"][2]
            assert ep["img_duotone_dark"] == "#1E3A8A"
            assert ep["img_duotone_light"] == "#FDE68A"
            assert abs(ep["img_blur_pt"] - 4.5) < 0.1
        finally:
            win2.close()
    finally:
        win.close()


def test_r35_04_epdf_qr_stamp_markdown_outline_sanitize_and_reorder(tmp_path: Path) -> None:
    """HMS-EPDF: vector QR verification stamp, Markdown outline export, metadata/script sanitize, and page reorder/duplicate."""
    _ensure_qapp()
    import fitz
    from hms_office.epdf.app import EPdfMainWindow

    src_pdf = tmp_path / "r35_src.pdf"
    doc = fitz.open()
    p0 = doc.new_page(width=595, height=842)
    p0.insert_text((50, 72), "HMS-EPDF Verification Certificate", fontsize=20, fontname="hebo")
    p0.insert_text((50, 110), "Section 1: Document Authenticity", fontsize=15, fontname="hebo")
    p0.insert_text((50, 140), "Official verified report for Round 35 Acrobat parity.", fontsize=11, fontname="helv")
    p1 = doc.new_page(width=595, height=842)
    p1.insert_text((50, 72), "Appendix A: Audit Trail", fontsize=15, fontname="hebo")
    p1.insert_text((50, 104), "Page two audit notes.", fontsize=11, fontname="helv")
    doc.set_metadata({"title": "Secret Draft", "author": "Internal User", "keywords": "confidential"})
    doc.set_toc([[1, "Verification Certificate", 1], [1, "Appendix A", 2]])
    doc.save(str(src_pdf))
    doc.close()

    win = EPdfMainWindow()
    try:
        win.open_path(src_pdf)
        st = win.add_qr_verification_stamp(
            "https://hms.pro.vn/verify/R35-CERT-2026",
            page_idx=0,
            position="top_right",
            size_pt=84.0,
            label="HMS VERIFY",
        )
        assert st["stamped"] is True
        assert st["modules"] == 21
        assert st["dark_modules"] > 100

        out_md = tmp_path / "outline.md"
        md_res = win.export_pdf_to_word_markdown_outline(out_md)
        assert md_res["exported"] is True
        assert md_res["headings_count"] >= 2
        md_txt = out_md.read_text(encoding="utf-8")
        assert "# HMS-EPDF Verification Certificate" in md_txt
        assert "## Section 1: Document Authenticity" in md_txt

        san = win.sanitize_remove_pdf_metadata_and_scripts()
        assert san["sanitized"] is True
        assert "author" in san["cleared_metadata_fields"]

        reord = win.reorder_and_duplicate_pages([1, 0, 0])
        assert reord["old_page_count"] == 2
        assert reord["new_page_count"] == 3

        out_pdf = tmp_path / "r35_out.pdf"
        win.engine.save(out_pdf)
        chk = fitz.open(str(out_pdf))
        assert len(chk) == 3
        assert not (chk.metadata or {}).get("author")
        chk.close()
    finally:
        win.close()


def test_r35_05_publi_invoice_template_cmyk_separation_grid_guides_and_typography_audit(tmp_path: Path) -> None:
    """HMS-EPRINT: A4 invoice template, 4-plate CMYK separation PNGs, modular grid guides, and typography audit."""
    _ensure_qapp()
    from hms_office.publi.app import PubliMainWindow

    win = PubliMainWindow()
    try:
        inv = win.generate_invoice_receipt_template(
            invoice_no="INV-2026-0035",
            company="HMS Technology",
            client="Global Manufacturing Ltd.",
            tax_rate_pct=10.0,
        )
        assert inv["page_width_mm"] == 210.0
        assert inv["page_height_mm"] == 297.0
        assert inv["item_count"] == 4
        assert inv["subtotal"] == 2260.0
        assert inv["tax_amount"] == 226.0
        assert inv["total"] == 2486.0
        assert win._pub_doc["width_mm"] == 210.0
        assert win._pub_doc["height_mm"] == 297.0

        cmyk_dir = tmp_path / "cmyk_plates"
        sep = win.export_color_separation_cmyk_preview(cmyk_dir, page_idx=0)
        for ch in ("C", "M", "Y", "K"):
            p = Path(sep["plates"][ch])
            assert p.exists() and p.stat().st_size > 200
        assert sep["coverage_pct"]["C"] > 0.0
        assert sep["max_tac_pct"] > 0.0

        grid = win.create_grid_layout_guides(cols=3, rows=4, gutter_mm=6.0, margin_mm=12.0)
        assert len(grid["cells"]) == 12
        assert len(grid["guides_x_mm"]) == 6
        assert len(grid["guides_y_mm"]) == 8

        audit = win.compute_document_typography_audit()
        assert audit["text_frame_count"] >= 20
        assert "Segoe UI" in audit["unique_fonts"]
        assert audit["bold_frames"] >= 5
        assert audit["total_words"] >= 40
    finally:
        win.close()


def test_r35_06_axess_check_constraints_pivot_crosstab_csv_inference_and_er_mermaid(tmp_path: Path) -> None:
    """HMS-EDATA: CHECK constraint triggers, Access crosstab pivot, CSV type inference, and Mermaid ER diagram."""
    _ensure_qapp()
    from hms_office.axess.app import AxessMainWindow

    db_path = tmp_path / "r35_edata.sqlite"
    win = AxessMainWindow(db_path=db_path)
    try:
        win.db.conn.execute(
            "CREATE TABLE customers (id INTEGER PRIMARY KEY, name TEXT NOT NULL)"
        )
        win.db.conn.execute(
            "CREATE TABLE orders (id INTEGER PRIMARY KEY, customer_id INTEGER REFERENCES customers(id), region TEXT, quarter TEXT, amount REAL)"
        )
        win.db.conn.execute("INSERT INTO customers(id, name) VALUES (1, 'Acme'), (2, 'Beta')")
        win.db.conn.executemany(
            "INSERT INTO orders(customer_id, region, quarter, amount) VALUES (?,?,?,?)",
            [
                (1, "North", "Q1", 100.0),
                (1, "North", "Q2", 150.0),
                (2, "South", "Q1", 200.0),
                (2, "South", "Q2", 250.0),
            ],
        )
        win.db.conn.commit()

        chk = win.create_table_check_constraint_validator(
            "orders",
            [{"name": "positive_amount", "expression": "amount > 0", "message": "Amount must be positive"}],
        )
        assert chk["rules_installed"] == 1
        with pytest.raises(sqlite3.IntegrityError, match="Amount must be positive"):
            win.db.conn.execute(
                "INSERT INTO orders(customer_id, region, quarter, amount) VALUES (1, 'North', 'Q3', -50.0)"
            )

        piv = win.generate_pivot_crosstab_table(
            "orders", "region", "quarter", "amount", agg="SUM", dest_table="sales_crosstab"
        )
        assert piv["pivot_columns"] == ["Q1", "Q2"]
        assert piv["row_count"] == 2
        by_reg = {r["region"]: r for r in piv["rows"]}
        assert by_reg["North"]["Q1"] == 100.0 and by_reg["North"]["Q2"] == 150.0
        assert by_reg["South"]["Q1"] == 200.0 and by_reg["South"]["Q2"] == 250.0

        csv_p = tmp_path / "products.csv"
        csv_p.write_text("sku,qty,price,title\nA01,10,19.95,Widget\nA02,25,9.50,Gadget\n", encoding="utf-8")
        imp = win.import_csv_with_type_inference(csv_p, "products", replace=True)
        assert imp["rows_imported"] == 2
        assert imp["inferred_types"] == {"sku": "TEXT", "qty": "INTEGER", "price": "REAL", "title": "TEXT"}

        mmd_p = tmp_path / "schema.mmd"
        er = win.export_database_er_diagram_mermaid(mmd_p)
        assert er["table_count"] >= 4
        assert er["relationship_count"] >= 1
        assert "erDiagram" in er["mermaid"]
        assert "customers ||--o{ orders" in er["mermaid"]
        assert mmd_p.exists()
    finally:
        win.close()


def test_r35_07_outlok_recurring_series_thread_tree_delayed_send_and_quota(tmp_path: Path) -> None:
    """HMS-EMAIL: recurring calendar series, conversation thread tree, delayed draft send, and storage quota audit."""
    _ensure_qapp()
    from hms_office.outlok.app import OutlokMainWindow

    db_p = tmp_path / "r35_email.sqlite"
    win = OutlokMainWindow(db_path=db_p)
    try:
        ser = win.create_recurring_calendar_series(
            "Weekly Architecture Sync",
            "2026-12-07T09:00:00",
            duration_min=45,
            freq="WEEKLY",
            count=4,
            location="Room A",
        )
        assert ser["count"] == 4
        assert ser["occurrences"][0]["dtstart"] == "2026-12-07T09:00:00"
        assert ser["occurrences"][3]["dtstart"] == "2026-12-28T09:00:00"

        for i, (subj, sender, body) in enumerate([
            ("Round 35 Release Plan", "alice@hms.pro.vn", "Initial checklist"),
            ("Re: Round 35 Release Plan", "bob@hms.pro.vn", "Looks good to me"),
            ("RE: Re: Round 35 Release Plan", "carol@hms.pro.vn", "Approved for ship"),
            ("Budget Update", "finance@hms.pro.vn", "Q4 summary attached"),
        ]):
            win.store.conn.execute(
                "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_read, flagged) "
                "VALUES (?,?,?,?,?,?,?,0,0)",
                (f"m_{i}", "Inbox", subj, sender, "team@hms.pro.vn", f"2026-12-05T10:0{i}:00", body),
            )
        win.store.conn.commit()

        tree = win.generate_email_thread_conversation_tree(folder="Inbox")
        assert tree["thread_count"] >= 2
        by_key = {t["thread_key"]: t for t in tree["threads"]}
        assert "round 35 release plan" in by_key
        assert by_key["round 35 release plan"]["message_count"] == 3
        assert len(by_key["round 35 release plan"]["participants"]) == 3

        s_future = win.schedule_delayed_draft_send(
            "Scheduled Report",
            "ceo@hms.pro.vn",
            "Will go out tomorrow",
            "2026-12-06T08:00:00",
            now_iso="2026-12-05T12:00:00",
        )
        assert s_future["status"] == "scheduled"
        assert s_future["folder"] == "Outbox"

        s_due = win.schedule_delayed_draft_send(
            "Immediate Dispatch",
            "ops@hms.pro.vn",
            "Ready now",
            "2026-12-05T11:00:00",
            now_iso="2026-12-05T12:00:00",
        )
        assert s_due["status"] == "sent"
        assert s_due["folder"] == "Sent"

        quota = win.audit_mailbox_storage_quota_report(quota_mb=10.0)
        assert quota["total_messages"] >= 6
        assert quota["used_bytes"] > 100
        assert quota["status"] == "ok"
        assert "Inbox" in quota["folders"]
    finally:
        win.close()


def test_r35_08_onote_cornell_notes_tag_matrix_action_tracker_and_printable_booklet(tmp_path: Path) -> None:
    """HMS-ENOTE: Cornell Study Notes page, cross-section tag matrix, action items tracker, and HTML5 printable booklet."""
    _ensure_qapp()
    from hms_office.onote.app import ONoteMainWindow

    win = ONoteMainWindow()
    try:
        cn = win.create_cornell_study_notes_page("Rust OOXML Architecture", section_title="Engineering Study")
        assert cn["block_count"] == 4
        assert cn["section"] == "Engineering Study"
        assert "Cornell: Rust OOXML Architecture" == cn["title"]

        # Add a completed item and TODO item to test tracker
        cur_pg = win._nb["sections"][win._sec_idx]["pages"][win._page_idx]
        cur_pg["blocks"].append({
            "id": "act_extra",
            "title": "Sprint Follow-up",
            "body": "[x] Ship Round 34 packages @alice due:2026-12-04\nTODO: Verify Office 16 COM @bob due:2026-12-06 #release",
            "x": 24.0,
            "y": 520.0,
            "w": 680.0,
            "h": 80.0,
            "tags": ["release"],
        })

        tm = win.compute_notebook_tag_matrix_summary()
        assert tm["unique_tags"] >= 4
        assert tm["tag_counts"]["cornell"] >= 1
        assert tm["tag_counts"]["release"] >= 1
        assert "Engineering Study" in tm["section_matrix"]

        tr = win.generate_meeting_action_items_tracker()
        assert tr["total_items"] >= 3
        assert tr["done_count"] >= 1
        assert tr["open_count"] >= 2
        assert "alice" in tr["owners"] and "bob" in tr["owners"]

        out_html = tmp_path / "notebook_booklet.html"
        bk = win.export_notebook_static_printable_booklet_html(out_html)
        assert bk["section_count"] >= 1
        assert bk["page_count"] >= 1
        assert bk["html_bytes"] > 500
        html_txt = out_html.read_text(encoding="utf-8")
        assert "Rust OOXML Architecture" in html_txt
        assert "@media print" in html_txt
    finally:
        win.close()
