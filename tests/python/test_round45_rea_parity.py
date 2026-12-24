"""Round 45 REA Office 16 Parity & 7-App Suite Integration Tests."""
from __future__ import annotations

import json
import uuid
import zipfile
from pathlib import Path

import fitz
import pytest

import hms_excel_core
import hms_office_core


def test_r45_excel16_ofpie_cust_split_axis_intervals_cust_unit_and_point_dlbl_roundtrip(tmp_path: Path) -> None:
    wb = hms_excel_core.PyWorkbook()
    rows = [
        ("Channel", "Revenue"),
        ("Direct", "45000"),
        ("Partner", "25000"),
        ("Online", "14000"),
        ("Retail", "10000"),
        ("Other", "6000"),
    ]
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            wb.set_cell_input("Sheet1", r, c, val)

    c_ofpie = wb.create_chart(
        "Sheet1",
        chart_type="pie_of_pie",
        title="Custom Split Pie-of-Pie",
        of_pie_split_type="cust",
        of_pie_custom_split_pts=[2, 4],
        of_pie_second_size_pct=75,
        series=[
            {
                "name": "Revenue",
                "name_formula": "Sheet1!$B$1",
                "categories_formula": "Sheet1!$A$2:$A$6",
                "values_formula": "Sheet1!$B$2:$B$6",
                "data_labels": {
                    "show_value": True,
                    "point_labels": [
                        {"idx": 0, "text": "Direct Peak!", "show_value": True, "show_percent": True},
                        {"idx": 3, "show_category": True, "position": "outEnd"},
                    ],
                },
            }
        ],
        x=20.0,
        y=10.0,
        width=420.0,
        height=260.0,
    )
    assert c_ofpie["of_pie_split_type"] == "cust"
    assert c_ofpie["of_pie_custom_split_pts"] == [2, 4]
    pl = c_ofpie["series"][0]["data_labels"]["point_labels"]
    assert len(pl) == 2 and pl[0]["text"] == "Direct Peak!" and pl[1]["position"] == "outEnd"

    c_col = wb.create_chart(
        "Sheet1",
        chart_type="column",
        title="Axis Intervals & Custom Display Unit",
        x_axis={
            "tick_label_skip": 2,
            "tick_mark_skip": 3,
            "label_offset_pct": 180,
            "no_multi_level_lbl": True,
        },
        y_axis={
            "custom_display_unit": 500.0,
            "show_display_unit_label": True,
        },
        series=[
            {
                "name": "Revenue",
                "name_formula": "Sheet1!$B$1",
                "categories_formula": "Sheet1!$A$2:$A$6",
                "values_formula": "Sheet1!$B$2:$B$6",
            }
        ],
        x=460.0,
        y=10.0,
        width=420.0,
        height=260.0,
    )
    assert c_col["x_axis"]["tick_label_skip"] == 2
    assert c_col["x_axis"]["tick_mark_skip"] == 3
    assert c_col["x_axis"]["label_offset_pct"] == 180
    assert c_col["x_axis"]["no_multi_level_lbl"] is True
    assert c_col["y_axis"]["custom_display_unit"] == pytest.approx(500.0)

    out_xlsx = tmp_path / "r45_excel16_parity.xlsx"
    wb.save_xlsx(str(out_xlsx))

    with zipfile.ZipFile(out_xlsx, "r") as zf:
        ch1 = zf.read("xl/charts/chart1.xml").decode("utf-8")
        ch2 = zf.read("xl/charts/chart2.xml").decode("utf-8")
        assert '<c:splitType val="cust"/>' in ch1
        assert '<c:custSplit><c:secondPiePt val="2"/><c:secondPiePt val="4"/></c:custSplit>' in ch1
        assert "<c:dLbl>" in ch1 and "Direct Peak!" in ch1 and '<c:dLblPos val="outEnd"/>' in ch1
        assert '<c:tickLblSkip val="2"/>' in ch2
        assert '<c:tickMarkSkip val="3"/>' in ch2
        assert '<c:lblOffset val="180"/>' in ch2
        assert '<c:noMultiLvlLbl val="1"/>' in ch2
        assert '<c:custUnit val="500"/>' in ch2

    wb2 = hms_excel_core.PyWorkbook()
    wb2.load_xlsx(str(out_xlsx))
    charts2 = wb2.list_charts("Sheet1")
    assert len(charts2) == 2
    assert charts2[0]["of_pie_split_type"] == "cust"
    assert charts2[0]["of_pie_custom_split_pts"] == [2, 4]
    assert charts2[0]["series"][0]["data_labels"]["point_labels"][0]["text"] == "Direct Peak!"
    assert charts2[1]["x_axis"]["tick_label_skip"] == 2
    assert charts2[1]["x_axis"]["tick_mark_skip"] == 3
    assert charts2[1]["x_axis"]["label_offset_pct"] == 180
    assert charts2[1]["x_axis"]["no_multi_level_lbl"] is True
    assert charts2[1]["y_axis"]["custom_display_unit"] == pytest.approx(500.0)


def test_r45_word16_repeating_section_collapsed_picture_citation_and_numbering_change(qapp, tmp_path: Path) -> None:
    from hms_office.werd.app import WerdMainWindow

    win = WerdMainWindow()
    try:
        rep = win.insert_repeating_section_content_control(
            alias="Project Milestones",
            tag="r45_milestones",
            section_title="Milestone Item",
            items=["Phase 1: Schema Audit", "Phase 2: COM Verification", "Phase 3: Release"],
            disallow_insert_delete=True,
        )
        assert rep["sdt_kind"] == "repeating_section" and rep["item_count"] == 3

        col_pic = win.insert_collapsible_heading_and_picture_sdt(
            heading_text="1. Collapsible Architecture Brief",
            picture_alias="System Topology",
            picture_tag="r45_pic_sdt",
        )
        assert col_pic["collapsed"] is True and col_pic["image_name"].endswith(".png")

        cit = win.insert_citation_bibliography_and_numbering_change_demo(
            citation_text="(HMS Systems, 2026)",
            bibliography_text="HMS Systems (2026). Office 16 Parity Specification.",
            list_item_text="Renumbered security gate checkpoint",
            author="HMS R45 Auditor",
            original_num="%1:1:0:.",
        )
        assert cit["numbering_change_author"] == "HMS R45 Auditor"

        audit = win.audit_word16_repeating_section_collapsed_and_picture_sdt()
        assert audit["parity_ok"] is True
        assert audit["repeating_section_count"] >= 1
        assert audit["collapsed_heading_count"] >= 1
        assert audit["picture_sdt_count"] >= 1
        assert audit["citation_sdt_count"] >= 1
        assert audit["bibliography_sdt_count"] >= 1
        assert audit["numbering_change_count"] >= 1

        out_docx = tmp_path / "r45_word16_parity.docx"
        model = win.to_document_model()
        hms_office_core.word_write_docx_json(json.dumps(model, ensure_ascii=False), str(out_docx), False)

        with zipfile.ZipFile(out_docx, "r") as zf:
            dxml = zf.read("word/document.xml").decode("utf-8")
            sxml = zf.read("word/styles.xml").decode("utf-8")
            assert "<w15:collapsed/>" in dxml
            assert "<w15:repeatingSection>" in dxml
            assert '<w15:sectionTitle w:val="Milestone Item"/>' in dxml
            assert '<w15:doNotAllowInsertDeleteSection w:val="1"/>' in dxml
            assert "<w15:repeatingSectionItem/>" in dxml
            assert "<w:picture/>" in dxml
            assert "<w:citation/>" in dxml
            assert "<w:bibliography/>" in dxml
            assert "<w:numberingChange " in dxml and 'w:original="%1:1:0:."' in dxml
            assert '<w:outlineLvl w:val="0"/>' in sxml

        back = json.loads(hms_office_core.word_read_docx_json(str(out_docx)))
        p_blocks = [b for b in back["blocks"] if b.get("kind") == "paragraph"]
        assert any(b.get("collapsed") is True for b in p_blocks)
        rep_b = [b for b in p_blocks if b.get("sdt_kind") == "repeating_section"]
        assert rep_b and len(rep_b[0].get("sdt_repeating_items") or []) == 3
        assert any(b.get("sdt_kind") == "picture" for b in p_blocks)
        assert any(b.get("sdt_kind") == "citation" for b in p_blocks)
        assert any(b.get("sdt_kind") == "bibliography" for b in p_blocks)
        assert any(b.get("numbering_change_author") == "HMS R45 Auditor" for b in p_blocks)
    finally:
        win.set_dirty(False)
        win.close()


def test_r45_ppoint16_diagonal_table_embedded_audio_guides_and_ofpie_cust_split(qapp, tmp_path: Path) -> None:
    from hms_office.ppoint.app import PPointMainWindow

    win = PPointMainWindow()
    try:
        tbl_res = win.insert_diagonal_bordered_comparison_table()
        assert tbl_res["rows"] == 4 and tbl_res["diagonal_styled_cells"] == 3

        aud_res = win.insert_embedded_slide_audio_media_object(
            audio_filename="r45_slide_voice.wav",
            volume_pct=70,
            auto_play=False,
        )
        assert aud_res["audio_name"] == "r45_slide_voice.wav" and aud_res["wav_bytes"] > 100

        gd_res = win.configure_colored_slide_guides_and_custom_split_ofpie_chart(
            guides=[
                {"orient": "horz", "pos_pt": 270.0, "color": "#699605"},
                {"orient": "vert", "pos_pt": 460.0, "color": "#BD5A18"},
            ],
            custom_split_pts=[2, 4],
        )
        assert gd_res["guide_count"] == 2 and gd_res["of_pie_custom_split_pts"] == [2, 4]

        out_pptx = tmp_path / "r45_ppt16_parity.pptx"
        hms_office_core.ppt_write_pptx_json(json.dumps(win._deck, ensure_ascii=False), str(out_pptx), False)

        with zipfile.ZipFile(out_pptx, "r") as zf:
            pres = zf.read("ppt/presentation.xml").decode("utf-8")
            s1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            ch1 = zf.read("ppt/charts/chart1.xml").decode("utf-8")
            assert "<p15:sldGuideLst" in pres and 'val="699605"' in pres and 'val="BD5A18"' in pres
            assert "<a:lnTlToBr " in s1 and "<a:lnBlToTr " in s1
            assert "<a:audioFile " in s1 and "<p14:media " in s1 and 'vol="70000"' in s1 and "playFrom(0.0)" in s1
            assert '<c:splitType val="cust"/>' in ch1 and '<c:custSplit><c:secondPiePt val="2"/><c:secondPiePt val="4"/></c:custSplit>' in ch1
            assert "ppt/media/r45_slide_voice.wav" in zf.namelist()

        back = json.loads(hms_office_core.ppt_read_pptx_json(str(out_pptx)))
        assert len(back.get("guides") or []) == 2
        els = back["slides"][0]["elements"]
        assert any(el.get("kind") == "audio" and el.get("audio_name") == "r45_slide_voice.wav" and el.get("audio_volume_pct") == 70 for el in els)
        tbl_el = next(el for el in els if el.get("kind") == "table")
        assert any(cs.get("diag_down_color") == "#F59E0B" for cs in (tbl_el.get("table_cell_styles") or []))
        cht_el = next(el for el in els if el.get("kind") == "chart")
        assert cht_el["chart"]["of_pie_split_type"] == "cust"
        assert cht_el["chart"]["of_pie_custom_split_pts"] == [2, 4]
    finally:
        win.set_dirty(False)
        win.close()


def test_r45_epdf_redaction_burnin_header_footer_grayscale_and_clickable_toc(qapp, tmp_path: Path) -> None:
    from hms_office.epdf.app import EPdfMainWindow

    src_pdf = tmp_path / "r45_source.pdf"
    doc = fitz.open()
    p1 = doc.new_page(width=595, height=842)
    p1.insert_textbox(
        fitz.Rect(48, 64, 540, 260),
        "1. Executive Compliance Report\n"
        "Client SSN: 999-45-8821 must be permanently redacted.\n"
        "Secret Token: HMS-SECRET-KEY-4500 shall not remain searchable.\n"
        "Public Metric: System uptime 99.99% verified.",
        fontname="helv",
        fontsize=12,
    )
    p2 = doc.new_page(width=595, height=842)
    p2.insert_textbox(
        fitz.Rect(48, 64, 540, 200),
        "2. Prepress & Distribution Summary\n"
        "Approved for grayscale print proof and clickable TOC cover.",
        fontname="helv",
        fontsize=12,
    )
    doc.set_toc([[1, "1. Executive Compliance Report", 1], [1, "2. Prepress & Distribution Summary", 2]])
    doc.save(str(src_pdf))
    doc.close()

    win = EPdfMainWindow()
    try:
        win.open_path(src_pdf)
        red = win.apply_redaction_burn_in_boxes_and_audit_removed_text(
            ["999-45-8821", "HMS-SECRET-KEY-4500"],
            overlay_code="REDACTED [PII]",
        )
        assert red["redaction_boxes_applied"] == 2
        assert red["residual_hits"] == 0
        assert red["verified_irrecoverable"] is True

        toc = win.generate_pdf_clickable_table_of_contents_cover_page(
            title="TABLE OF CONTENTS",
            subtitle="HMS-EPDF Round 45 Navigation",
        )
        assert toc["new_page_count"] == 3 and toc["clickable_link_count"] == 2
        assert len(win.engine._doc[0].get_links()) >= 2

        hf = win.add_pdf_header_footer_and_page_number_stamps(
            header_left="HMS-EPDF CONFIDENTIAL DOSSIER",
            footer_left="HMS-ESUITE Document Control",
        )
        assert hf["pages_stamped"] == 3 and hf["total_pages"] == 3

        gray_pdf = tmp_path / "r45_gray_proof.pdf"
        gp = win.convert_pdf_pages_to_grayscale_print_proof(gray_pdf, dpi=120)
        assert gp["all_grayscale"] is True and gp["page_count"] == 3 and gray_pdf.stat().st_size > 2000
    finally:
        win.set_dirty(False)
        win.close()


def test_r45_publi_newsletter_3col_spot_colors_21up_labels_and_html_flipbook(qapp, tmp_path: Path) -> None:
    from hms_office.publi.app import PubliMainWindow

    win = PubliMainWindow()
    try:
        nl = win.generate_newsletter_3col_masthead_template()
        assert nl["page_count"] == 2 and nl["columns"] == 3 and nl["preflight_score"] == 100

        spot = win.run_spot_color_pantone_inventory_and_ink_budget()
        assert spot["unique_spot_colors"] >= 4
        assert spot["total_effective_ink_cm2"] > 0.0
        assert spot["estimated_ink_budget_usd"] > 0.0
        assert all(s["pantone_match"].startswith("PANTONE ") for s in spot["swatches"])

        lbl = win.create_data_driven_mailing_labels_sheet_21up_a4()
        assert lbl["grid"] == [3, 7] and lbl["label_count"] == 21

        flip_html = tmp_path / "r45_flipbook.html"
        fb = win.export_publication_web_responsive_html_flipbook(flip_html)
        assert flip_html.is_file() and fb["page_count"] == 3 and fb["bytes"] > 1500
        html_txt = flip_html.read_text(encoding="utf-8")
        assert "function flip(" in html_txt and "HMS ARCHITECTURE QUARTERLY" in html_txt
    finally:
        win.set_dirty(False)
        win.close()


def test_r45_axess_materialized_snapshot_index_advisor_json_import_and_er_mermaid(qapp, tmp_path: Path) -> None:
    from hms_office.axess.app import AxessMainWindow

    win = AxessMainWindow()
    try:
        win.db.conn.executescript(
            """
            CREATE TABLE r45_customers (id INTEGER PRIMARY KEY, name TEXT NOT NULL, region TEXT);
            CREATE TABLE r45_orders (id INTEGER PRIMARY KEY, customer_id INTEGER REFERENCES r45_customers(id), amount REAL, status TEXT);
            INSERT INTO r45_customers VALUES (1, 'Alpha', 'APAC'), (2, 'Beta', 'EMEA');
            INSERT INTO r45_orders VALUES (10, 1, 1500.0, 'PAID'), (11, 1, 2500.0, 'PAID'), (12, 2, 900.0, 'OPEN');
            """
        )
        win.db.conn.commit()

        snap = win.create_materialized_summary_snapshot_table_and_refresh(
            "r45_region_summary",
            "SELECT c.region, COUNT(o.id) AS order_cnt, SUM(o.amount) AS total_usd FROM r45_customers c JOIN r45_orders o ON o.customer_id = c.id GROUP BY c.region",
            description="Regional sales summary",
        )
        assert snap["row_count"] == 2 and "total_usd" in snap["columns"]

        adv = win.run_sql_index_advisor_and_query_plan_analyzer(
            [
                "SELECT * FROM r45_orders WHERE status = 'PAID'",
                "SELECT * FROM r45_customers WHERE region = 'APAC'",
            ]
        )
        assert adv["queries_analyzed"] == 2 and adv["full_scan_query_count"] == 2
        assert adv["recommendation_count"] >= 2
        assert any("CREATE INDEX" in r["ddl"] and "status" in r["ddl"] for r in adv["recommendations"])

        jimp = win.import_json_array_into_typed_table_with_schema_inference(
            "r45_telemetry",
            [
                {"node": "edge-1", "cpu_pct": 42.5, "cores": 8, "healthy": True},
                {"node": "edge-2", "cpu_pct": 67.2, "cores": 16, "healthy": False},
            ],
        )
        assert jimp["rows_inserted"] == 2
        schema_map = {s["column"]: s["type"] for s in jimp["inferred_schema"]}
        assert schema_map["node"] == "TEXT" and schema_map["cpu_pct"] == "REAL" and schema_map["cores"] == "INTEGER"

        mmd_p = tmp_path / "r45_er.mmd"
        dd_json = tmp_path / "r45_dd.json"
        dd = win.export_table_data_dictionary_er_mermaid_and_json(mmd_p, dd_json)
        assert mmd_p.is_file() and dd_json.is_file()
        assert dd["table_count"] >= 4 and dd["relationship_count"] >= 1
        mmd_txt = mmd_p.read_text(encoding="utf-8")
        assert "erDiagram" in mmd_txt and "r45_customers ||--o{ r45_orders" in mmd_txt
    finally:
        win.set_dirty(False)
        win.close()


def test_r45_outlok_threads_retention_conflicts_and_vcard_csv(qapp, tmp_path: Path) -> None:
    from hms_office.outlok.app import OutlokMainWindow

    tag = uuid.uuid4().hex[:8]
    u1, u2, u3 = f"r45_t1_{tag}", f"r45_t2_{tag}", f"r45_old_{tag}"
    ev1, ev2 = f"r45_ev1_{tag}", f"r45_ev2_{tag}"
    contact_org = f"HMS_R45_{tag}"
    win = OutlokMainWindow()
    try:
        win.store.conn.execute(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_read, flagged, attachments_json) "
            "VALUES (?,'Inbox','Q4 Release Gate','minh@hms.pro.vn','team@hms.pro.vn','2026-12-06T08:00:00','Kickoff review',1,0,'[]')",
            (u1,),
        )
        win.store.conn.execute(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_read, flagged, attachments_json) "
            "VALUES (?,'Inbox','Re: Q4 Release Gate','lan@hms.pro.vn','minh@hms.pro.vn','2026-12-06T09:15:00','COM checks pass 3/3',0,0,'[]')",
            (u2,),
        )
        win.store.conn.execute(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_read, flagged, attachments_json) "
            "VALUES (?,'Inbox','Legacy 2024 Notice','old@hms.pro.vn','team@hms.pro.vn','2024-01-10T08:00:00','Old memo',1,0,'[]')",
            (u3,),
        )
        win.store.conn.execute(
            "INSERT INTO events(uid, summary, dtstart, dtend, location, description) "
            "VALUES (?,'Design Review','2026-12-09T10:00:00','2026-12-09T11:30:00','Room A','R45')",
            (ev1,),
        )
        win.store.conn.execute(
            "INSERT INTO events(uid, summary, dtstart, dtend, location, description) "
            "VALUES (?,'Security Audit','2026-12-09T11:00:00','2026-12-09T12:00:00','Room B','R45')",
            (ev2,),
        )
        win.store.conn.execute(
            "INSERT INTO contacts(full_name, email, phone, org, title) VALUES ('Nguyen Minh', 'minh@hms.pro.vn', '+84-901-0001', ?, 'Principal Architect')",
            (contact_org,),
        )
        win.store.conn.execute(
            "INSERT INTO contacts(full_name, email, phone, org, title) VALUES ('Tran Lan', 'lan@hms.pro.vn', '+84-901-0002', ?, 'QA Lead')",
            (contact_org,),
        )
        win.store.conn.commit()

        tr = win.create_email_thread_conversation_tree_and_summarize(folder="Inbox")
        hit_t = [t for t in tr["threads"] if t["thread_subject"] == "Q4 Release Gate"]
        assert hit_t and hit_t[0]["message_count"] == 2 and hit_t[0]["reply_count"] == 1

        ret = win.apply_retention_archive_policy_and_purge_old_mail(
            cutoff_iso="2025-01-01T00:00:00",
            archive_folder="Archive",
            source_folders=["Inbox"],
        )
        assert ret["archived_count"] >= 1

        conf = win.detect_calendar_meeting_conflicts_and_suggest_open_slots(
            date_prefix="2026-12-09",
            work_start_hour=9,
            work_end_hour=17,
            min_slot_minutes=30,
        )
        assert conf["conflict_count"] >= 1
        assert conf["conflicts"][0]["overlap_minutes"] == 30
        assert conf["open_slot_count"] >= 2

        vcf_p = tmp_path / "r45_contacts.vcf"
        csv_p = tmp_path / "r45_contacts.csv"
        exp = win.export_contacts_address_book_to_vcard_vcf_and_csv(vcf_p, csv_p, org_filter=contact_org)
        assert exp["contact_count"] == 2 and vcf_p.is_file() and csv_p.is_file()
        assert "BEGIN:VCARD" in vcf_p.read_text(encoding="utf-8")
        assert "Nguyen Minh" in csv_p.read_text(encoding="utf-8")
    finally:
        try:
            win.store.conn.execute("DELETE FROM messages WHERE uid IN (?, ?, ?)", (u1, u2, u3))
            win.store.conn.execute("DELETE FROM events WHERE uid IN (?, ?)", (ev1, ev2))
            win.store.conn.execute("DELETE FROM contacts WHERE org = ?", (contact_org,))
            win.store.conn.commit()
        except Exception:
            pass
        win.close()


def test_r45_onote_meeting_minutes_diff_backlink_graph_and_obsidian_vault(qapp, tmp_path: Path) -> None:
    from hms_office.onote.app import ONoteMainWindow

    win = ONoteMainWindow()
    try:
        mm1 = win.create_meeting_minutes_agenda_and_decisions_page(
            meeting_title="Round 45 Architecture Kickoff",
            meeting_date="2026-12-06",
            decisions=["Adopt [[Release Checklist R45]] for packaging"],
        )
        assert mm1["block_count"] == 4 and mm1["decision_count"] == 1

        mm2 = win.create_meeting_minutes_agenda_and_decisions_page(
            meeting_title="Release Checklist R45",
            meeting_date="2026-12-06",
            decisions=["Verify [[Round 45 Architecture Kickoff]] outcomes", "Sign off 10-EXE smoke"],
        )
        assert mm2["decision_count"] == 2

        diff = win.compare_two_notebook_pages_and_highlight_diff(mm1["page_id"], mm2["page_id"])
        assert diff["added_count"] >= 1 and diff["removed_count"] >= 1
        assert 0.0 < diff["similarity_ratio"] < 1.0 and "---" in diff["unified_diff"]

        kg_json = tmp_path / "r45_kg.json"
        kg = win.build_notebook_backlink_knowledge_graph_json(dest_json=kg_json)
        assert kg_json.is_file() and kg["resolved_edge_count"] >= 2
        assert any(n["title"] == "Release Checklist R45" and n["in_degree"] >= 1 for n in kg["nodes"])

        vault_dir = tmp_path / "r45_obsidian_vault"
        vault = win.export_notebook_full_markdown_vault_obsidian_bundle(vault_dir)
        assert Path(vault["readme_path"]).is_file() and vault["markdown_file_count"] >= 2
        assert "[[Round 45 Architecture Kickoff]]" in Path(vault["readme_path"]).read_text(encoding="utf-8")
    finally:
        win.set_dirty(False)
        win.close()
