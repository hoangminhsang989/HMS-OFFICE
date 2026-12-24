"""Round 43 REA Office 16 Parity & 7-App Suite Integration Tests."""
from __future__ import annotations

import json
import zipfile
from pathlib import Path

import fitz
import pytest

import hms_excel_core
import hms_office_core


def test_r43_excel16_leader_lines_manual_layout_gap_depth_and_trendline_lbl(tmp_path: Path) -> None:
    wb = hms_excel_core.PyWorkbook()
    rows = [
        ("Category", "Sales", "Cost"),
        ("North", "120", "70"),
        ("South", "185", "95"),
        ("East", "145", "80"),
        ("West", "220", "115"),
    ]
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            wb.set_cell_input("Sheet1", r, c, val)

    c_pie = wb.create_chart(
        "Sheet1",
        chart_type="pie",
        title="Regional Share",
        plot_area_layout={"x": 0.12, "y": 0.16, "w": 0.68, "h": 0.72, "layout_target": "inner"},
        legend_layout={"x": 0.82, "y": 0.22, "w": 0.16, "h": 0.45},
        show_dlbls_over_max=True,
        series=[
            {
                "name": "Sales",
                "name_formula": "Sheet1!$B$1",
                "categories_formula": "Sheet1!$A$2:$A$5",
                "values_formula": "Sheet1!$B$2:$B$5",
                "data_labels": {
                    "show_value": True,
                    "show_percent": True,
                    "show_leader_lines": True,
                    "leader_lines_color_rgb": "#185ABD",
                    "position": "outside_end",
                },
            }
        ],
        x=240.0, y=10.0, width=420.0, height=260.0,
    )
    assert c_pie["series"][0]["data_labels"]["show_leader_lines"] is True
    assert c_pie["series"][0]["data_labels"]["leader_lines_color_rgb"] == 0x185ABD
    assert c_pie["plot_area_layout"]["x"] == pytest.approx(0.12, abs=1e-4)
    assert c_pie["legend_layout"]["w"] == pytest.approx(0.16, abs=1e-4)
    assert c_pie["show_dlbls_over_max"] is True

    c_3d = wb.create_chart(
        "Sheet1",
        chart_type="column_3d",
        title="3D Depth Chart",
        gap_depth_pct=215,
        series=[
            {
                "name": "Sales",
                "name_formula": "Sheet1!$B$1",
                "categories_formula": "Sheet1!$A$2:$A$5",
                "values_formula": "Sheet1!$B$2:$B$5",
            }
        ],
        x=240.0, y=290.0, width=420.0, height=260.0,
    )
    assert c_3d["gap_depth_pct"] == 215

    c_line = wb.create_chart(
        "Sheet1",
        chart_type="line",
        title="Trendline Label Format",
        series=[
            {
                "name": "Sales",
                "name_formula": "Sheet1!$B$1",
                "categories_formula": "Sheet1!$A$2:$A$5",
                "values_formula": "Sheet1!$B$2:$B$5",
                "trendlines": [
                    {
                        "type": "linear",
                        "display_equation": True,
                        "display_r_squared": True,
                        "label_num_format": "0.000",
                    }
                ],
            }
        ],
        x=680.0, y=10.0, width=420.0, height=260.0,
    )
    assert c_line["series"][0]["trendlines"][0]["label_num_format"] == "0.000"

    out_xlsx = tmp_path / "r43_excel16.xlsx"
    wb.save_xlsx(str(out_xlsx))

    with zipfile.ZipFile(out_xlsx, "r") as zf:
        ch1 = zf.read("xl/charts/chart1.xml").decode("utf-8")
        ch2 = zf.read("xl/charts/chart2.xml").decode("utf-8")
        ch3 = zf.read("xl/charts/chart3.xml").decode("utf-8")
    assert '<c:dLblPos val="outEnd"/>' in ch1
    assert '<c:showLeaderLines val="1"/>' in ch1
    assert "<c:leaderLines>" in ch1 and 'val="185ABD"' in ch1
    assert "<c:manualLayout>" in ch1 and '<c:layoutTarget val="inner"/>' in ch1
    assert '<c:showDLblsOverMax val="1"/>' in ch1
    assert '<c:gapDepth val="215"/>' in ch2
    assert "<c:serAx>" in ch2
    assert '<c:trendlineLbl><c:numFmt formatCode="0.000" sourceLinked="0"/></c:trendlineLbl>' in ch3

    wb2 = hms_excel_core.PyWorkbook.from_xlsx(str(out_xlsx))
    charts2 = wb2.list_charts("Sheet1")
    assert len(charts2) == 3
    assert charts2[0]["series"][0]["data_labels"]["show_leader_lines"] is True
    assert charts2[0]["series"][0]["data_labels"]["leader_lines_color_rgb"] == 0x185ABD
    assert charts2[0]["plot_area_layout"]["x"] == pytest.approx(0.12, abs=1e-4)
    assert charts2[0]["legend_layout"]["w"] == pytest.approx(0.16, abs=1e-4)
    assert charts2[0]["show_dlbls_over_max"] is True
    assert charts2[1]["gap_depth_pct"] == 215
    assert charts2[2]["series"][0]["trendlines"][0]["label_num_format"] == "0.000"


def test_r43_word16_combobox_xml_binding_and_property_revisions(qapp, tmp_path: Path) -> None:
    from hms_office.werd.app import WerdMainWindow

    win = WerdMainWindow()
    try:
        cb = win.insert_word16_combobox_content_control(
            alias="Department Combo",
            tag="dept_cb",
            items=["Engineering", "Finance", "Operations"],
            selected_value="Engineering",
        )
        assert cb["sdt_kind"] == "combobox" and len(cb["items"]) == 3

        bnd = win.bind_custom_xml_part_and_content_control(
            xml_payload='<hmsOrder xmlns="urn:hms:r43"><client>HMS Enterprise</client></hmsOrder>',
            schema_uri="urn:hms:r43",
            xpath="/ns0:hmsOrder[1]/ns0:client[1]",
            prefix_mappings="xmlns:ns0='urn:hms:r43'",
            alias="Bound Client",
            display_text="HMS Enterprise",
        )
        assert bnd["store_item_id"].startswith("{") and bnd["custom_xml_part_count"] == 1

        rev = win.insert_tracked_property_revisions_demo(author="HMS Auditor", date_iso="2026-12-06T02:30:00Z")
        assert rev["has_ppr_change"] and rev["has_tbl_pr_change"] and rev["has_tc_pr_change"] and rev["has_sect_pr_change"]

        audit = win.audit_word16_prop_revisions_combobox_and_xml_bindings()
        assert audit["parity_ok"] is True
        assert audit["combobox_count"] == 1 and audit["xml_binding_count"] == 1
        assert audit["ppr_change_count"] >= 1 and audit["tbl_pr_change_count"] >= 1 and audit["tc_pr_change_count"] >= 1

        out_docx = tmp_path / "r43_word16.docx"
        hms_office_core.word_write_docx_json(json.dumps(win.to_document_model(), ensure_ascii=False), str(out_docx), False)
        with zipfile.ZipFile(out_docx, "r") as zf:
            doc_xml = zf.read("word/document.xml").decode("utf-8")
            names = set(zf.namelist())
        assert "<w:comboBox>" in doc_xml
        assert "<w:dataBinding " in doc_xml and "/ns0:hmsOrder[1]/ns0:client[1]" in doc_xml
        assert "<w:pPrChange " in doc_xml
        assert "<w:tblPrChange " in doc_xml
        assert "<w:tcPrChange " in doc_xml
        assert "<w:sectPrChange " in doc_xml
        assert "customXml/item1.xml" in names

        rt = json.loads(hms_office_core.word_read_docx_json(str(out_docx)))
        win.load_document_model(rt)
        audit2 = win.audit_word16_prop_revisions_combobox_and_xml_bindings()
        assert audit2["parity_ok"] is True
        assert audit2["sect_pr_change_author"] == "HMS Auditor"
    finally:
        win.set_dirty(False)
        win.close()


def test_r43_ppt16_surface3d_blipfill_rich_anims_and_extended_transitions(qapp, tmp_path: Path) -> None:
    from PySide6.QtGui import QColor, QImage, QPainter
    from PySide6.QtCore import QRectF
    from hms_office.ppoint.app import PPointMainWindow
    from hms_office.ppoint.canvas import paint_slide

    win = PPointMainWindow()
    try:
        surf = win.insert_surface_3d_contour_chart(chart_type="surface3d", title="3D Thermal Surface")
        assert surf["chart_type"] == "surface3d" and surf["series_count"] == 4

        pic = win.insert_picture_filled_vector_shape(shape_kind="roundRect", text="Picture-Filled Card", tile=False)
        assert pic["fill_image_name"].endswith(".png") and pic["media_bytes"] > 100

        anim = win.configure_motion_rot_scale_color_animations_and_transitions(
            transition="glitter",
            motion_path="M 0 0 L 0.22 0.08 E",
            spin_deg=360.0,
            scale_pct=135.0,
            fill_color_target="#EA580C",
        )
        assert anim["transition"] == "glitter" and len(anim["created_shape_ids"]) == 4

        # Verify real QPainter render produces non-blank image cleanly
        img = QImage(960, 540, QImage.Format.Format_ARGB32)
        img.fill(QColor("#FFFFFF"))
        p = QPainter(img)
        paint_slide(p, QRectF(0, 0, 960, 540), win._deck["slides"][0], 960.0, 540.0, win._deck.get("media") or {})
        p.end()
        assert img.pixelColor(220, 260) != QColor("#FFFFFF") or img.pixelColor(660, 140) != QColor("#FFFFFF")

        out_pptx = tmp_path / "r43_ppt16.pptx"
        hms_office_core.ppt_write_pptx_json(json.dumps(win._deck, ensure_ascii=False), str(out_pptx), False)
        with zipfile.ZipFile(out_pptx, "r") as zf:
            sl1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            ch1 = zf.read("ppt/charts/chart1.xml").decode("utf-8")
        assert "<c:surface3DChart>" in ch1 and "<c:serAx>" in ch1 and "<c:bandFmts/>" in ch1
        assert "<a:blipFill" in sl1
        assert "<p:animMotion " in sl1 and "<p:animRot " in sl1 and "<p:animScale>" in sl1 and "<p:animClr " in sl1
        assert "<p14:glitter" in sl1

        rt = json.loads(hms_office_core.ppt_read_pptx_json(str(out_pptx)))
        assert rt["slides"][0]["transition"] == "glitter"
        els = rt["slides"][0]["elements"]
        assert any((e.get("chart") or {}).get("chart_type") == "surface3d" for e in els)
        assert any(bool(e.get("fill_image_name")) for e in els)
        assert {"motion", "spin", "grow_shrink", "fill_color"}.issubset({str(e.get("animation") or "") for e in els})
    finally:
        win.set_dirty(False)
        win.close()


def test_r43_epdf_bates_privacy_diff_and_bookmark_split(qapp, tmp_path: Path) -> None:
    from hms_office.epdf.app import EPdfMainWindow

    pdf_a = tmp_path / "r43_doc_a.pdf"
    pdf_b = tmp_path / "r43_doc_b.pdf"
    for dest, extra in ((pdf_a, "Version A"), (pdf_b, "Version B Modified")):
        d = fitz.open()
        for idx, title in enumerate(["Chapter 1 Intro", "Chapter 2 Compliance", "Chapter 3 Appendix"], start=1):
            pg = d.new_page(width=595, height=842)
            pg.insert_textbox(fitz.Rect(50, 50, 545, 92), f"{title} ({extra})", fontname="hebo", fontsize=16)
            pg.insert_textbox(fitz.Rect(50, 110, 545, 220), f"Body page {idx} for Round 43 PDF testing.", fontname="helv", fontsize=12)
        d.set_toc([[1, "Chapter 1 Intro", 1], [1, "Chapter 2 Compliance", 2], [1, "Chapter 3 Appendix", 3]])
        d.set_metadata({"author": "Secret Author", "creator": "Internal Tool", "title": "Confidential Spec"})
        d.save(str(dest))
        d.close()

    win = EPdfMainWindow()
    try:
        win.open_path(pdf_a)
        bates = win.insert_pdf_bates_numbering_stamps(prefix="HMS-", start_number=101, digits=6, position="bottom_right")
        assert bates["stamped_pages"] == 3 and bates["bates_ids"] == ["HMS-000101", "HMS-000102", "HMS-000103"]

        clean_pdf = tmp_path / "r43_sanitized.pdf"
        san = win.linearize_and_sanitize_pdf_metadata_privacy(clean_pdf, keep_title="Public Release")
        assert Path(san["path"]).is_file() and san["bytes"] > 500
        chk = fitz.open(str(clean_pdf))
        try:
            assert chk.metadata.get("author") == ""
            assert chk.metadata.get("title") == "Public Release"
        finally:
            chk.close()

        diff = win.compare_two_pdf_documents_visual_and_text_diff(pdf_b)
        assert diff["compared_pages"] == 3 and diff["identical"] is False and diff["pages_with_text_diff"] == 3

        split_res = win.split_pdf_by_top_level_bookmarks_to_folder(tmp_path / "split_chapters")
        assert split_res["chapter_count"] == 3
        assert Path(split_res["manifest_path"]).is_file()
        assert all(Path(f["path"]).is_file() for f in split_res["files"])
    finally:
        win.set_dirty(False)
        win.close()


def test_r43_publi_trifold_text_wrap_catalog_and_press_pdf(qapp, tmp_path: Path) -> None:
    from hms_office.publi.app import PubliMainWindow

    win = PubliMainWindow()
    try:
        tf = win.generate_trifold_brochure_a4_duplex_template()
        assert tf["page_count"] == 2 and tf["width_mm"] == 297.0 and tf["height_mm"] == 210.0
        assert tf["preflight_issues"] == 0 and tf["preflight_score"] == 100

        # Add obstacle overlapping flap body and apply wrap
        frames = win._cur_page()["frames"]
        t_id = frames[1]["id"]
        obs = {
            "id": "obs_box_1",
            "kind": "rect",
            "x_mm": 54.0,
            "y_mm": 52.0,
            "w_mm": 34.0,
            "h_mm": 28.0,
            "fill_color": "#DBEAFE",
            "stroke_color": "#185ABD",
            "stroke_width_mm": 0.4,
        }
        frames.append(obs)
        wrap = win.apply_text_wrap_around_bounding_box_shapes(t_id, "obs_box_1", standoff_mm=4.0)
        assert wrap["intersected"] is True and wrap["wrapped_line_count"] >= 3

        cat = win.create_data_driven_catalog_product_cards_grid(
            [
                {"sku": "HMS-01", "name": "HMS-ECELL", "price": "$99", "category": "Spreadsheet", "summary": "Rust grid & OOXML."},
                {"sku": "HMS-02", "name": "HMS-EWORD", "price": "$99", "category": "Word", "summary": "Full Word 16 parity."},
                {"sku": "HMS-03", "name": "HMS-PPOINT", "price": "$99", "category": "Slides", "summary": "3D charts & motion."},
                {"sku": "HMS-04", "name": "HMS-EPDF", "price": "$99", "category": "PDF", "summary": "Bates & prepress."},
            ],
            cols=2,
            card_h_mm=52.0,
        )
        assert cat["card_count"] == 4 and len(cat["page_indices"]) >= 1

        press_pdf = tmp_path / "r43_trifold_press.pdf"
        ex = win.export_publication_print_ready_pdf_with_crop_bleed_marks(press_pdf, bleed_mm=3.0, slug_mm=9.0)
        assert Path(ex["path"]).is_file() and ex["has_trim_box"] is True and ex["has_bleed_box"] is True and ex["bytes"] > 2000
        pdoc = fitz.open(str(press_pdf))
        try:
            assert pdoc.page_count >= 3
            assert pdoc[0].trimbox.width < pdoc[0].mediabox.width
            assert pdoc[0].bleedbox.width > pdoc[0].trimbox.width
        finally:
            pdoc.close()
    finally:
        win.set_dirty(False)
        win.close()


def test_r43_axess_audit_triggers_fk_orphan_seed_and_md_html_report(qapp, tmp_path: Path) -> None:
    from hms_office.axess.app import AxessMainWindow

    win = AxessMainWindow()
    try:
        win.db.conn.execute("PRAGMA foreign_keys = OFF")
        win.db.conn.execute("CREATE TABLE r43_depts (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT)")
        win.db.conn.execute(
            "CREATE TABLE r43_staff (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT, email TEXT, dept_id INTEGER REFERENCES r43_depts(id), salary REAL)"
        )
        win.db.conn.execute("INSERT INTO r43_depts(name) VALUES ('Engineering'), ('Finance')")
        win.db.conn.commit()

        aud = win.create_audit_trail_trigger_system_for_table("r43_depts", audit_table="r43_audit_log")
        assert len(aud["triggers"]) == 3
        win.db.conn.execute("INSERT INTO r43_depts(name) VALUES ('Operations')")
        win.db.conn.execute("UPDATE r43_depts SET name='Ops & Logistics' WHERE name='Operations'")
        win.db.conn.commit()
        aud_rows = win.db.conn.execute("SELECT operation FROM r43_audit_log ORDER BY id").fetchall()
        assert [r[0] for r in aud_rows] == ["INSERT", "UPDATE"]

        seed = win.generate_synthetic_seed_dataset_for_table("r43_staff", row_count=12, seed=43)
        assert seed["inserted_rows"] == 12 and seed["total_rows"] == 12
        # Insert intentional orphan FK row and scan
        win.db.conn.execute("INSERT INTO r43_staff(name, email, dept_id, salary) VALUES ('Orphan', 'o@hms.pro.vn', 9999, 100.0)")
        win.db.conn.commit()
        fk = win.run_referential_integrity_and_orphan_key_scanner()
        assert fk["foreign_key_count"] >= 1 and fk["orphan_violation_count"] >= 1 and fk["integrity_clean"] is False

        md_p = tmp_path / "r43_staff.md"
        html_p = tmp_path / "r43_staff.html"
        rep = win.export_query_result_to_markdown_and_html_report("SELECT id, name, email, salary FROM r43_staff LIMIT 10", md_p, html_p, title="Staff Export")
        assert rep["row_count"] == 10 and md_p.is_file() and html_p.is_file()
        assert "| id | name | email | salary |" in md_p.read_text(encoding="utf-8")
        assert "<table>" in html_p.read_text(encoding="utf-8")
    finally:
        win.set_dirty(False)
        win.close()


def test_r43_outlok_signatures_contact_merge_ics_series_and_heatmap(qapp, tmp_path: Path) -> None:
    from hms_office.outlok.app import OutlokMainWindow

    win = OutlokMainWindow()
    try:
        sig = win.create_email_signature_profiles_and_apply_to_draft(
            "exec_hms",
            display_name="Minh Tran",
            title="VP Engineering",
            email="minh@hms.pro.vn",
            draft_subject="Q4 Architecture Sign-off",
            draft_recipients="board@hms.pro.vn",
            draft_body="Please review the Round 43 release notes.",
        )
        assert sig["draft_id"] > 0 and "Minh Tran" in sig["plain_signature"] and "<strong>Minh Tran</strong>" in sig["html_signature"]

        win.store.conn.execute("INSERT INTO contacts(full_name, email, phone, org, title) VALUES ('Lan Nguyen', 'lan@hms.pro.vn', '', 'HMS', '')")
        win.store.conn.execute("INSERT INTO contacts(full_name, email, phone, org, title) VALUES ('Lan Nguyen', 'LAN@hms.pro.vn', '+84-901234567', '', 'PM')")
        win.store.conn.commit()
        mg = win.detect_duplicate_contacts_and_merge_cleanly(match_by="email", dry_run=False)
        assert mg["duplicate_groups"] >= 1 and mg["merged_count"] >= 1
        assert mg["groups"][0]["merged_record"]["phone"] == "+84-901234567"
        assert mg["groups"][0]["merged_record"]["title"] == "PM"

        ics_p = tmp_path / "r43_standup.ics"
        ser = win.schedule_recurring_calendar_event_series_with_ics(
            "HMS Release Sync",
            "2026-12-07T09:30:00",
            duration_min=30,
            freq="WEEKLY",
            count=4,
            location="Room A",
            dest_ics=ics_p,
        )
        assert ser["occurrence_count"] == 4 and ics_p.is_file()
        assert "RRULE:FREQ=WEEKLY;INTERVAL=1;COUNT=4" in ics_p.read_text(encoding="utf-8")

        hm = win.generate_mailbox_activity_heatmap_and_response_report()
        assert hm["total_messages"] >= 1 and len(hm["heatmap_matrix"]) == 7 and len(hm["heatmap_matrix"][0]) == 24
    finally:
        win.close()


def test_r43_onote_cornell_markdown_pdf_handout_and_stale_orphan_audit(qapp, tmp_path: Path) -> None:
    from hms_office.onote.app import ONoteMainWindow

    win = ONoteMainWindow()
    try:
        cn = win.create_cornell_study_notes_structured_page(
            title="Round 43 Study Guide",
            topic="OOXML Parity",
            cues=["What is leaderLines?", "How does surface3DChart serialize?"],
        )
        assert cn["block_count"] == 4 and cn["cue_count"] == 2

        md_txt = (
            "# Sprint Checklist\n"
            "## Deliverables\n"
            "- [x] Rust OOXML engine\n"
            "- [ ] Visual QA sign-off\n"
            "| App | Status |\n"
            "| --- | --- |\n"
            "| HMS-ECELL | Ready |\n"
            "| HMS-PPOINT | Ready |\n"
            "See also [[Missing Wiki Target]].\n"
        )
        md_res = win.convert_markdown_table_and_checklist_to_structured_page(md_txt)
        assert md_res["table_count"] == 1 and md_res["task_done"] == 1 and md_res["task_open"] == 1

        pdf_out = tmp_path / "r43_onote_handout.pdf"
        exp = win.export_page_to_standalone_styled_pdf_handout(pdf_out)
        assert Path(exp["path"]).is_file() and exp["pdf_pages"] >= 1 and exp["bytes"] > 1000

        # Add an empty orphan page to verify detection
        win._cur_section()["pages"].append({"id": "orphan_1", "title": "Empty Orphan", "blocks": []})
        aud = win.audit_notebook_stale_tasks_and_orphan_pages()
        assert aud["open_task_count"] >= 1 and aud["completed_task_count"] >= 1
        assert aud["orphan_page_count"] >= 1 and aud["broken_wiki_link_count"] >= 1
    finally:
        win.set_dirty(False)
        win.close()
