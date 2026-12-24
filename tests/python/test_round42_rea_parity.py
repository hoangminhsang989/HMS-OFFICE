"""Round 42 REA Office 16 Parity & 7-App Suite Integration Tests."""
from __future__ import annotations

import json
import sqlite3
import zipfile
from pathlib import Path

import fitz
import pytest

import hms_excel_core
import hms_office_core


def test_r42_excel16_dtable_disp_units_drop_lines_and_3d_line_area_py(tmp_path: Path) -> None:
    wb = hms_excel_core.PyWorkbook()
    data = [
        ("Quarter", "Revenue", "Cost"),
        ("Q1", "125000", "82000"),
        ("Q2", "168000", "94000"),
        ("Q3", "192000", "108000"),
        ("Q4", "245000", "126000"),
    ]
    for r, row in enumerate(data):
        for c, val in enumerate(row):
            wb.set_cell_input("Sheet1", r, c, val)

    c1 = wb.create_chart(
        "Sheet1",
        chart_type="line",
        title="Revenue Trend",
        show_data_table=True,
        data_table_show_keys=True,
        drop_lines=True,
        y_axis={"display_units": "thousands", "show_display_units_label": True},
        series=[
            {"name": "Revenue", "name_formula": "Sheet1!$B$1", "categories_formula": "Sheet1!$A$2:$A$5", "values_formula": "Sheet1!$B$2:$B$5"},
            {"name": "Cost", "name_formula": "Sheet1!$C$1", "categories_formula": "Sheet1!$A$2:$A$5", "values_formula": "Sheet1!$C$2:$C$5"},
        ],
        x=200.0, y=10.0, width=420.0, height=260.0,
    )
    assert c1["show_data_table"] is True
    assert c1["data_table_show_keys"] is True
    assert c1["drop_lines"] is True
    assert c1["y_axis"]["display_units"] == "thousands"
    assert c1["y_axis"]["show_display_units_label"] is True

    c2 = wb.create_chart(
        "Sheet1",
        chart_type="line_3d",
        title="3D Line",
        series=[{"name": "Revenue", "name_formula": "Sheet1!$B$1", "categories_formula": "Sheet1!$A$2:$A$5", "values_formula": "Sheet1!$B$2:$B$5"}],
        x=200.0, y=290.0, width=420.0, height=260.0,
    )
    assert c2["chart_type"] == "line_3d"
    assert c2["chart_type_code"] == -4101

    c3 = wb.create_chart(
        "Sheet1",
        chart_type="area_3d",
        title="3D Area",
        drop_lines=True,
        series=[{"name": "Cost", "name_formula": "Sheet1!$C$1", "categories_formula": "Sheet1!$A$2:$A$5", "values_formula": "Sheet1!$C$2:$C$5"}],
        x=640.0, y=10.0, width=420.0, height=260.0,
    )
    assert c3["chart_type"] == "area_3d"
    assert c3["chart_type_code"] == -4098

    out_xlsx = tmp_path / "r42_excel16.xlsx"
    wb.save_xlsx(str(out_xlsx))
    with zipfile.ZipFile(out_xlsx) as zf:
        ch1 = zf.read("xl/charts/chart1.xml").decode("utf-8")
        ch2 = zf.read("xl/charts/chart2.xml").decode("utf-8")
        ch3 = zf.read("xl/charts/chart3.xml").decode("utf-8")
    assert "<c:dropLines/>" in ch1
    assert '<c:dispUnits><c:builtInUnit val="thousands"/><c:dispUnitsLbl/></c:dispUnits>' in ch1
    assert '<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>' in ch1
    assert "<c:line3DChart>" in ch2 and "<c:serAx>" in ch2 and "<c:view3D>" in ch2
    assert "<c:area3DChart>" in ch3 and "<c:dropLines/>" in ch3 and "<c:serAx>" in ch3

    wb2 = hms_excel_core.PyWorkbook.from_xlsx(str(out_xlsx))
    charts = wb2.list_charts("Sheet1")
    assert len(charts) == 3
    assert charts[0]["show_data_table"] is True and charts[0]["drop_lines"] is True
    assert charts[0]["y_axis"]["display_units"] == "thousands"
    assert charts[1]["chart_type"] == "line_3d"
    assert charts[2]["chart_type"] == "area_3d" and charts[2]["drop_lines"] is True


def test_r42_werd_legacy_form_fields_breaks_soft_hyphen_and_rpr_change(qapp, tmp_path: Path) -> None:
    from hms_office.werd.app import WerdMainWindow

    win = WerdMainWindow()
    try:
        r_txt = win.insert_word16_legacy_form_field(
            "text", name="ApplicantName", label_prefix="Applicant: ", default_value="Nguyen Minh"
        )
        r_chk = win.insert_word16_legacy_form_field(
            "checkbox", name="ApprovedFlag", label_prefix="Approved: ", checked=True
        )
        r_dd = win.insert_word16_legacy_form_field(
            "dropdown", name="DeptSelect", label_prefix="Department: ",
            options=["Engineering", "Finance", "Operations"], selected_index=1,
        )
        assert r_txt["field_type"] == "text"
        assert r_chk["checked"] is True
        assert r_dd["options"] == ["Engineering", "Finance", "Operations"]

        r_brk = win.insert_column_break_and_soft_hyphen_run(
            word_prefix="Inter", word_suffix="nationalization standard.", break_type="column",
            after_break_text="Second column begins here.",
        )
        assert r_brk["soft_hyphen"] is True and r_brk["break_type"] == "column"

        r_fmt = win.insert_tracked_formatting_change_run(
            "Formatted Clause", bold=True, italic=True, author="HMS Reviewer", date_iso="2026-12-06T01:20:00Z"
        )
        assert r_fmt["author"] == "HMS Reviewer"

        aud = win.audit_word16_form_fields_breaks_and_fmt_revisions()
        assert aud["parity_ok"] is True
        assert aud["form_field_count"] == 3
        assert aud["break_count"] >= 1
        assert aud["soft_hyphen_count"] >= 1
        assert aud["fmt_revision_count"] >= 1

        out_docx = tmp_path / "r42_werd.docx"
        model_json = json.dumps(win.to_document_model(), ensure_ascii=False)
        hms_office_core.word_write_docx_json(model_json, str(out_docx), False)
        with zipfile.ZipFile(out_docx) as zf:
            dxml = zf.read("word/document.xml").decode("utf-8")
        assert "<w:ffData>" in dxml and "FORMTEXT" in dxml and "FORMCHECKBOX" in dxml and "FORMDROPDOWN" in dxml
        assert "<w:softHyphen/>" in dxml and '<w:br w:type="column"/>' in dxml and "<w:rPrChange " in dxml

        win.on_load_file(out_docx)
        aud2 = win.audit_word16_form_fields_breaks_and_fmt_revisions()
        assert aud2["parity_ok"] is True and aud2["form_field_count"] == 3 and aud2["fmt_revision_count"] >= 1
    finally:
        win.close()


def test_r42_ppoint_stock_ohlc_picture_bullets_transitions_and_quad_arc(qapp, tmp_path: Path) -> None:
    from hms_office.ppoint.app import PPointMainWindow

    win = PPointMainWindow()
    try:
        res_stk = win.insert_stock_candlestick_ohlc_chart(chart_type="stock_ohlc", title="HMS Equity OHLC")
        assert res_stk["chart_type"] == "stock_ohlc" and res_stk["series_count"] == 4

        res_pb = win.insert_picture_bullet_list_box(
            ["Candlestick Stock Chart", "Custom Picture Bullets", "Quadratic & Arc Geometry"]
        )
        assert res_pb["item_count"] == 3 and res_pb["media_bytes"] > 50

        res_qa = win.configure_morph_wheel_zoom_transition_and_quad_arc_shape(
            transition="wheel", transition_duration_ms=800
        )
        assert res_qa["transition"] == "wheel" and res_qa["has_quad_bezier"] and res_qa["has_elliptical_arc"]

        # Add slide 2 with morph transition
        win._deck["slides"].append({"bg_color": "#FFFFFF", "elements": [], "transition": "morph", "transition_duration_ms": 1200})

        out_pptx = tmp_path / "r42_ppoint.pptx"
        hms_office_core.ppt_write_pptx_json(json.dumps(win._deck, ensure_ascii=False), str(out_pptx), False)
        with zipfile.ZipFile(out_pptx) as zf:
            s1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            s2 = zf.read("ppt/slides/slide2.xml").decode("utf-8")
            ch1 = zf.read("ppt/charts/chart1.xml").decode("utf-8")
        assert "<c:stockChart>" in ch1 and "<c:hiLowLines/>" in ch1 and "<c:upDownBars>" in ch1
        assert "<a:buBlip><a:blip r:embed=" in s1
        assert '<p:wheel spokes="4"/>' in s1
        assert "<a:quadBezTo>" in s1 and "<a:arcTo " in s1
        assert '<p159:morph option="byObject"/>' in s2

        rt = json.loads(hms_office_core.ppt_read_pptx_json(str(out_pptx)))
        assert rt["slides"][0]["transition"] == "wheel"
        assert rt["slides"][1]["transition"] == "morph"
        assert any((e.get("chart") or {}).get("chart_type") == "stock_ohlc" for e in rt["slides"][0]["elements"])
        assert any(bool(e.get("bullet_image_name")) for e in rt["slides"][0]["elements"])
    finally:
        win.close()


def test_r42_epdf_images_crop_toc_cover_and_ink_audit(qapp, tmp_path: Path) -> None:
    from PySide6.QtGui import QColor, QImage
    from hms_office.epdf.app import EPdfMainWindow

    seed_png = tmp_path / "sample_diagram.png"
    img = QImage(300, 180, QImage.Format.Format_RGB32)
    img.fill(QColor("#185ABD"))
    img.save(str(seed_png), "PNG")

    src_pdf = tmp_path / "r42_source.pdf"
    doc = fitz.open()
    for i, heading in enumerate(["Executive Financial Overview", "Technical Architecture Notes"], start=1):
        pg = doc.new_page(width=595, height=842)
        pg.insert_textbox(fitz.Rect(50, 50, 545, 92), heading, fontname="hebo", fontsize=18, color=(0.06, 0.17, 0.36))
        pg.insert_textbox(fitz.Rect(50, 110, 545, 200), f"Section {i} body content for HMS-EPDF verification.", fontname="helv", fontsize=12)
        if i == 1:
            pg.insert_image(fitz.Rect(50, 220, 350, 400), filename=str(seed_png))
    doc.save(str(src_pdf))
    doc.close()

    win = EPdfMainWindow()
    try:
        win.open_path(src_pdf)
        ex = win.extract_pdf_images_to_folder_with_dpi_manifest(tmp_path / "extracted_imgs", min_dpi_warning=150.0)
        assert ex["image_count"] == 1
        assert Path(ex["manifest_path"]).is_file()
        assert ex["images"][0]["effective_dpi"] > 50.0

        crop = win.apply_pdf_crop_box_margins_and_trim_box(left_pt=18.0, top_pt=18.0, right_pt=18.0, bottom_pt=18.0, trim_inset_pt=6.0)
        assert crop["pages_updated"] == 2
        assert crop["pages"][0]["cropbox_w_pt"] == pytest.approx(559.0, abs=0.5)
        assert crop["pages"][0]["trimbox_w_pt"] == pytest.approx(547.0, abs=0.5)

        toc = win.create_pdf_toc_cover_index_page(cover_title="HMS Release Package Index")
        assert toc["cover_page_index"] == 0 and toc["links_added"] == 2 and toc["total_pages"] == 3

        ink = win.audit_pdf_color_spaces_and_ink_coverage_stats(sample_dpi=72, tac_limit_pct=300.0)
        assert ink["page_count"] == 3
        assert ink["pages"][0]["ink_coverage_pct"] > 5.0
        assert any(cs in ("DeviceRGB", "ICCBased") for cs in ink["color_spaces"])
    finally:
        win.close()


def test_r42_publi_a3_poster_optical_dropcap_newsletter_and_html(qapp, tmp_path: Path) -> None:
    from hms_office.publi.app import PubliMainWindow

    win = PubliMainWindow()
    try:
        poster = win.generate_event_poster_flyer_a3_template()
        assert poster["format"] == "A3"
        assert poster["width_mm"] == 297.0 and poster["height_mm"] == 420.0
        assert poster["ready_for_press"] is True and poster["preflight_score"] == 100

        opt = win.apply_optical_margin_alignment_and_drop_cap(frame_id="a3_highlight_1", drop_cap_lines=3, optical_hang_pt=5.0)
        assert opt["optical_margin_alignment"] is True and opt["drop_cap_lines"] == 3 and opt["drop_cap_char"] == "S"

        nl = win.create_multi_column_newsletter_grid_spread(columns=3)
        assert nl["column_count"] == 3 and nl["total_pages"] == 2

        html_out = tmp_path / "publi_preview.html"
        web = win.export_publication_web_responsive_html_preview(html_out)
        assert web["page_count"] == 2 and web["frame_count"] >= 9 and web["bytes"] > 1000
        html_txt = html_out.read_text(encoding="utf-8")
        assert "@media" in html_txt and "HMS ENGINEERING SUMMIT 2026" in html_txt
    finally:
        win.close()


def test_r42_axess_json_schema_cohort_pii_and_backup_bundle(qapp, tmp_path: Path) -> None:
    from hms_office.axess.app import AxessMainWindow

    win = AxessMainWindow()
    try:
        js = win.create_json_schema_validator_check_constraints(
            "api_events", json_column="payload", required_keys=["user", "status"], numeric_keys=["amount"]
        )
        assert js["constraint_count"] == 4
        win.db.conn.execute('INSERT INTO api_events(payload) VALUES (?)', ('{"user":"an","status":"paid","amount":250}',))
        win.db.conn.commit()
        with pytest.raises(sqlite3.IntegrityError):
            win.db.conn.execute('INSERT INTO api_events(payload) VALUES (?)', ('{"user":"an","status":"paid","amount":"bad"}',))

        win.db.conn.execute("CREATE TABLE orders_r42 (user_id TEXT, event_date TEXT, email TEXT, phone TEXT)")
        win.db.conn.executemany(
            "INSERT INTO orders_r42 VALUES (?, ?, ?, ?)",
            [
                ("u1", "2026-01-05", "alice@hms.vn", "0901234567"),
                ("u1", "2026-02-10", "alice@hms.vn", "0901234567"),
                ("u2", "2026-01-12", "bob@hms.vn", "0912345678"),
                ("u3", "2026-02-01", "carol@hms.vn", "0987654321"),
            ],
        )
        win.db.conn.commit()

        coh = win.compute_cohort_retention_matrix_query("orders_r42")
        assert coh["cohort_count"] == 2 and coh["unique_users"] == 3
        jan = next(c for c in coh["cohorts"] if c["cohort"] == "2026-01")
        assert jan["cohort_size"] == 2 and jan["retention_pct"]["M+1"] == 50.0

        pii = win.run_sql_query_masking_pii_anonymizer("SELECT user_id, email, phone FROM orders_r42")
        assert pii["row_count"] == 4 and pii["masked_cells"] == 8
        assert pii["rows"][0]["email"].startswith("a***@hms.vn")
        assert pii["rows"][0]["phone"].endswith("567") and pii["rows"][0]["phone"].startswith("***")

        bak = win.export_database_sqlite_backup_and_checksum_bundle(tmp_path / "db_bak", bundle_name="r42_snap")
        assert Path(bak["backup_path"]).is_file() and Path(bak["manifest_path"]).is_file()
        assert len(bak["sha256"]) == 64 and "api_events" in bak["tables"]
    finally:
        win.close()


def test_r42_outlok_weekly_digest_auto_rules_eml_zip_and_quota(qapp, tmp_path: Path) -> None:
    from hms_office.outlok.app import OutlokMainWindow

    win = OutlokMainWindow(db_path=tmp_path / "outlok_r42.db")
    try:
        win.store.conn.execute(
            "INSERT INTO events (uid, summary, dtstart, dtend, location) VALUES (?, ?, ?, ?, ?)",
            ("ev-r42-1", "Architecture Sync", "2027-01-11T09:30:00", "2027-01-11T10:30:00", "Room A"),
        )
        win.store.conn.execute(
            "INSERT INTO events (uid, summary, dtstart, dtend, location) VALUES (?, ?, ?, ?, ?)",
            ("ev-r42-2", "Release Sign-Off", "2027-01-13T14:00:00", "2027-01-13T15:00:00", "Hall B"),
        )
        big_att = json.dumps([{"name": "cad_drawing.step", "size_bytes": 240_000}])
        win.store.conn.execute(
            "INSERT INTO messages (uid, folder, subject, sender, recipients, sent_at, body, attachments_json) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            ("m-r42-1", "Inbox", "[INVOICE] Q4 Cloud Settlement", "billing@vendor.io", "finance@hms.vn", "2027-01-11T08:00:00", "Please review Q4 settlement.", big_att),
        )
        win.store.conn.execute(
            "INSERT INTO messages (uid, folder, subject, sender, recipients, sent_at, body, attachments_json) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            ("m-r42-2", "Inbox", "Re: [INVOICE] Q4 Cloud Settlement", "finance@hms.vn", "billing@vendor.io", "2027-01-11T09:15:00", "Approved for transfer.", "[]"),
        )
        win.store.conn.commit()

        dig = win.build_weekly_calendar_agenda_markdown_digest("2027-01-11", dest_md=tmp_path / "agenda.md")
        assert dig["event_count"] == 2 and dig["busy_days"] == 2 and "Architecture Sync" in dig["markdown"]

        rule = win.create_auto_filing_rule_engine_and_apply(
            "File Invoices", field="subject", contains_text="[INVOICE]", target_folder="Billing", mark_flagged=True
        )
        assert rule["moved_count"] == 2 and rule["target_folder"] == "Billing"

        zout = tmp_path / "invoice_thread.zip"
        zres = win.export_thread_conversation_to_eml_archive_zip("Q4 Cloud Settlement", zout)
        assert zres["exported_count"] == 2 and zout.is_file()
        with zipfile.ZipFile(zout) as zf:
            names = zf.namelist()
            assert "index.json" in names and len(names) == 3

        quota = win.audit_mailbox_storage_quotas_and_large_attachments(quota_mb=10.0, large_attachment_kb=100.0)
        assert quota["large_attachment_count"] == 1
        assert quota["large_attachments"][0]["attachment_name"] == "cad_drawing.step"
    finally:
        win.close()


def test_r42_onote_adr_code_snippets_regex_replace_and_master_toc(qapp, tmp_path: Path) -> None:
    from hms_office.onote.app import ONoteMainWindow

    win = ONoteMainWindow()
    try:
        adr = win.create_adr_architecture_decision_record_page(
            adr_number=42, title="Adopt Native Stock & FormField Codecs", status="Accepted"
        )
        assert adr["adr_id"] == "ADR-0042" and adr["block_count"] == 3

        # Add a code snippet block on the ADR page
        sec = win._cur_section()
        sec["pages"][-1]["blocks"].append({
            "id": "code_demo",
            "x": 24.0, "y": 460.0, "w": 620.0,
            "title": "Code Sample",
            "body": "Legacy token: OLD_API_V1\n```python\ndef check_parity():\n    return 'OLD_API_V1'\n```\n```rust\nfn ok() -> bool { true }\n```",
            "bg_color": "#F1F5F9",
        })

        snips = win.extract_code_blocks_and_export_snippet_library(tmp_path / "snippets")
        assert snips["snippet_count"] == 2 and set(snips["languages"]) == {"python", "rust"}
        assert Path(snips["manifest_path"]).is_file()

        rep = win.run_notebook_fulltext_regex_search_and_replace(r"OLD_API_V1", "HMS_API_V2")
        assert rep["total_hits"] == 2 and rep["replaced_count"] == 2

        toc = win.generate_notebook_table_of_contents_master_page()
        assert toc["indexed_pages"] >= 1 and "ADR-0042" in toc["markdown"]
    finally:
        win.close()
