"""Round 28 REA & Office 16 Parity Regression Tests across HMS-ECELL + all 7 HMS-ESUITE apps."""
from __future__ import annotations

import zipfile
from pathlib import Path

import hms_excel_core
from hms_office.axess.app import AxessMainWindow
from hms_office.epdf.app import EPdfMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def test_r28_ecell_excel16_workbook_pr_tab_ratio_gridline_color_and_codename(tmp_path: Path) -> None:
    wb = hms_excel_core.PyWorkbook()
    wb.rename_sheet("Sheet1", "LayoutView")
    wb.set_cell_input("LayoutView", 0, 0, "HMS R28 PageBreakPreview & OverThenDown")
    wb.set_cell_input("LayoutView", 1, 1, "2026")
    wb.set_filter_privacy(True)
    wb.set_hide_pivot_field_list(True)
    wb.set_tab_ratio(750)
    wb.set_sheet_view_options(
        "LayoutView",
        view_mode="pageBreakPreview",
        zoom_scale=60,
        zoom_scale_normal=100,
        gridline_color_id=17,
        show_white_space=False,
        code_name="Sheet1",
    )
    wb.set_page_setup("LayoutView", {"page_order": "over_then_down"})

    out = tmp_path / "r28_ecell.xlsx"
    wb.save_xlsx(str(out))
    with zipfile.ZipFile(out) as zf:
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        sh_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
    assert 'filterPrivacy="1"' in wb_xml
    assert 'hidePivotFieldList="1"' in wb_xml
    assert 'tabRatio="750"' in wb_xml
    assert 'codeName="Sheet1"' in sh_xml
    assert 'defaultGridColor="0"' in sh_xml
    assert 'colorId="17"' in sh_xml
    assert 'showWhiteSpace="0"' in sh_xml
    assert 'view="pageBreakPreview"' in sh_xml
    assert 'pageOrder="overThenDown"' in sh_xml

    rt = hms_excel_core.PyWorkbook.from_xlsx(str(out))
    assert rt.get_filter_privacy() is True
    assert rt.get_hide_pivot_field_list() is True
    assert rt.get_tab_ratio() == 750
    sv = rt.get_sheet_view_options("LayoutView")
    assert sv["view_mode"] == "pageBreakPreview"
    assert sv["gridline_color_id"] == 17
    assert sv["show_white_space"] is False
    assert sv["code_name"] == "Sheet1"


def test_r28_werd_word16_settings_checkbox_sdt_contextual_spacing_and_custom_xml(qtbot, tmp_path: Path) -> None:
    win = WerdMainWindow()
    qtbot.addWidget(win)
    win.editor.setPlainText("HMS R28 Contextual Spacing Paragraph")
    assert win.set_paragraph_contextual_spacing(True) is True
    cb = win.insert_checkbox_content_control(alias="Approve Release", tag="r28_approve", checked=True)
    assert cb["sdt_kind"] == "checkbox" and cb["sdt_checked"] is True
    st = win.set_document_word16_settings(
        read_only_recommended=True,
        book_fold_printing=True,
        book_fold_sheets=16,
        gutter_at_top=True,
        consecutive_hyphen_limit=2,
        do_not_hyphenate_caps=True,
        update_fields_on_open=True,
        hide_spelling_errors=True,
        hide_grammar_errors=True,
    )
    assert st["read_only_recommended"] is True and st["book_fold_sheets"] == 16
    win.add_custom_xml_part(
        '<hmsMetadata xmlns="http://hms.vn/schema/r28"><release>R28</release><owner>HMS Engineering</owner></hmsMetadata>',
        schema_uri="http://hms.vn/schema/r28",
    )

    out = tmp_path / "r28_werd.docx"
    win.on_save_file(out)
    with zipfile.ZipFile(out) as zf:
        names = set(zf.namelist())
        assert "customXml/item1.xml" in names
        assert "customXml/itemProps1.xml" in names
        assert "customXml/_rels/item1.xml.rels" in names
        sxml = zf.read("word/settings.xml").decode("utf-8")
        dxml = zf.read("word/document.xml").decode("utf-8")
    assert '<w:writeProtection w:recommended="1"/>' in sxml
    assert "<w:bookFoldPrinting/>" in sxml
    assert '<w:bookFoldPrintingSheets w:val="16"/>' in sxml
    assert "<w:gutterAtTop/>" in sxml
    assert '<w:consecutiveHyphenLimit w:val="2"/>' in sxml
    assert "<w:doNotHyphenateCaps/>" in sxml
    assert '<w:updateFields w:val="true"/>' in sxml
    assert "<w:hideSpellingErrors/>" in sxml
    assert "<w:hideGrammaticalErrors/>" in sxml
    assert "<w:contextualSpacing/>" in dxml
    assert '<w14:checkbox><w14:checked w14:val="1"/>' in dxml

    win2 = WerdMainWindow()
    qtbot.addWidget(win2)
    win2.on_load_file(out)
    st2 = win2.get_document_word16_settings()
    assert st2["read_only_recommended"] is True
    assert st2["book_fold_printing"] is True
    assert st2["book_fold_sheets"] == 16
    assert st2["gutter_at_top"] is True
    assert st2["consecutive_hyphen_limit"] == 2
    assert st2["do_not_hyphenate_caps"] is True
    assert st2["update_fields_on_open"] is True
    assert st2["hide_spelling_errors"] is True
    assert st2["hide_grammar_errors"] is True
    cx = win2.list_custom_xml_parts()
    assert len(cx) == 1 and cx[0]["schema_uri"] == "http://hms.vn/schema/r28"
    win.set_dirty(False)
    win2.set_dirty(False)


def test_r28_ppoint_pres_props_kiosk_range_pen_and_smooth_chart_series(qtbot, tmp_path: Path) -> None:
    win = PPointMainWindow()
    qtbot.addWidget(win)
    win.on_new_template("blank")
    win._deck["slides"].append({"id": "s2", "elements": [], "notes": ""})
    win._deck["slides"].append({"id": "s3", "elements": [], "notes": ""})
    win._deck["slides"][0]["elements"] = [
        {
            "id": "ch_smooth",
            "kind": "chart",
            "x_pt": 60.0,
            "y_pt": 60.0,
            "w_pt": 560.0,
            "h_pt": 360.0,
            "chart": {
                "chart_type": "line_markers",
                "title": "Smooth Bezier Signal",
                "categories": ["Q1", "Q2", "Q3", "Q4"],
                "series": [{"name": "Gain", "values": [12.0, 48.0, 31.0, 74.0], "color": "#185ABD", "smooth": False}],
            },
        }
    ]
    assert win.set_chart_series_smooth("ch_smooth", 0, True) is True
    cfg = win.configure_slideshow_setup(
        show_type="kiosk",
        kiosk_restart_ms=360000,
        loop=True,
        manual_advance=True,
        no_narration=True,
        range_start=1,
        range_end=2,
        pen_color="#185ABD",
    )
    assert cfg["show_type"] == "kiosk" and cfg["range_end"] == 2

    out = tmp_path / "r28_ppoint.pptx"
    win.on_save_file(out)
    with zipfile.ZipFile(out) as zf:
        assert "docProps/thumbnail.jpeg" in zf.namelist()
        ppxml = zf.read("ppt/presProps.xml").decode("utf-8")
        c1xml = zf.read("ppt/charts/chart1.xml").decode("utf-8")
    assert '<p:kiosk restart="360000"/>' in ppxml
    assert 'useTimings="0"' in ppxml
    assert 'showNarration="0"' in ppxml
    assert '<p:sldRg st="1" end="2"/>' in ppxml
    assert '<p:penClr><a:srgbClr val="185ABD"/></p:penClr>' in ppxml
    assert '<c:smooth val="1"/>' in c1xml

    win2 = PPointMainWindow()
    qtbot.addWidget(win2)
    win2.on_load_file(out)
    cfg2 = win2.get_slideshow_setup()
    assert cfg2["show_type"] == "kiosk"
    assert cfg2["kiosk_restart_ms"] == 360000
    assert cfg2["manual_advance"] is True
    assert cfg2["no_narration"] is True
    assert cfg2["range_start"] == 1 and cfg2["range_end"] == 2
    assert cfg2["pen_color"] == "#185ABD"
    assert win2._deck["slides"][0]["elements"][0]["chart"]["series"][0]["smooth"] is True
    win.set_dirty(False)
    win2.set_dirty(False)


def test_r28_epdf_pii_redaction_geometry_boxes_bookmarks_json_and_outline(qtbot) -> None:
    win = EPdfMainWindow()
    qtbot.addWidget(win)
    win.engine.new_blank(
        "Executive Privacy Audit",
        [
            "Contact: ceo.audit@hms.vn | Phone: 0912345678 | CCCD: 079095001234",
            "Test Visa: 4111 1111 1111 1111 | IBAN: DE89370400440532013000",
        ],
    )
    hits = win.scan_pii_candidates()
    cats = {h["category"] for h in hits}
    assert {"email", "phone", "vn_cccd", "credit_card", "iban"}.issubset(cats)

    red = win.redact_pii_patterns(categories=["email", "vn_cccd"])
    assert red["redacted_hits"] >= 2
    txt_after = win.engine.extract_page_text(0)
    assert "ceo.audit@hms.vn" not in txt_after
    assert "079095001234" not in txt_after

    # ISO 32000 5-box inspection & reset
    win.engine.crop_page(0, 20.0, 20.0, 500.0, 700.0)
    boxes = win.inspect_page_geometry_boxes(0)
    assert boxes["CropBox"]["width_pt"] < boxes["MediaBox"]["width_pt"]
    assert win.reset_page_crop_to_media([0]) == 1
    boxes2 = win.inspect_page_geometry_boxes(0)
    assert abs(boxes2["CropBox"]["width_pt"] - boxes2["MediaBox"]["width_pt"]) < 0.5

    # Bookmarks JSON round-trip & destination audit
    n_imp = win.import_bookmarks_json([{"level": 1, "title": "Section 1", "page": 1}, {"level": 2, "title": "Details", "page": 1}])
    assert n_imp == 2
    exp_bm = win.export_bookmarks_json()
    assert len(exp_bm) == 2 and exp_bm[0]["title"] == "Section 1"
    aud = win.audit_bookmark_destinations()
    assert aud["total"] == 2 and aud["valid"] == 2 and aud["issues"] == []

    # Outline typographic structure extractor
    struct = win.extract_document_outline_structure()
    assert struct["heading_count"] >= 1
    assert any(n["role"] in ("H1", "H2") for n in struct["nodes"])
    win.set_dirty(False)
    win.engine.modified = False


def test_r28_publi_text_wrap_master_override_typography_and_cross_refs(qtbot, tmp_path: Path) -> None:
    win = PubliMainWindow()
    qtbot.addWidget(win)
    mp = win.add_master_page("Running Header Master")
    win.add_master_page_frame(mp["id"], {"id": "mf_hdr", "kind": "text", "x_mm": 15.0, "y_mm": 8.0, "w_mm": 180.0, "h_mm": 12.0, "text": "HMS Annual Report"})
    win._pub_doc["pages"] = [
        {
            "id": "p1",
            "name": "Intro",
            "bg_color": "#FFFFFF",
            "master_page_id": mp["id"],
            "overridden_master_ids": [],
            "frames": [
                {"id": "body1", "kind": "text", "x_mm": 15.0, "y_mm": 30.0, "w_mm": 170.0, "h_mm": 100.0, "text": 'HMS Publisher -- "Smart" typography avoids short orphan word.'},
                {"id": "img_box", "kind": "rect", "x_mm": 90.0, "y_mm": 45.0, "w_mm": 50.0, "h_mm": 40.0, "text": ""},
            ],
        },
        {
            "id": "p2",
            "name": "Charts",
            "bg_color": "#FFFFFF",
            "master_page_id": mp["id"],
            "overridden_master_ids": [],
            "frames": [
                {"id": "fig1", "kind": "rect", "x_mm": 20.0, "y_mm": 30.0, "w_mm": 150.0, "h_mm": 60.0, "text": "Figure 1: Revenue Forecast"},
            ],
        },
    ]
    wc = win.set_frame_wrap_contour("img_box", mode="around", offset_mm=4.0)
    assert wc["wrap_offset_mm"] == 4.0
    ex = win.compute_text_wrap_exclusions(0)
    assert len(ex) == 1 and "body1" in ex[0]["affected_text_frames"]

    # Master page override detach & resync
    ovr = win.override_master_frame_on_page(0, "mf_hdr")
    assert ovr["id"] == "ovr_1_mf_hdr"
    assert "mf_hdr" in win._pub_doc["pages"][0]["overridden_master_ids"]
    assert win.resync_page_to_master(0) >= 1
    assert win._pub_doc["pages"][0]["overridden_master_ids"] == []

    # Smart typography (em-dash, curly quotes, orphan NBSP)
    typ = win.optimize_frame_typography("body1")
    assert typ["modified_frames"] == 1
    t_body = win._pub_doc["pages"][0]["frames"][0]["text"]
    assert "\u2014" in t_body and "\u201cSmart\u201d" in t_body and "\u00a0" in t_body

    # Live cross-reference update after inserting a blank page before page 2
    xr = win.insert_cross_reference("body1", "fig1", label="Figure 1")
    assert xr["last_resolved_page"] == 2 and "See Figure 1 on page 2" in win._pub_doc["pages"][0]["frames"][0]["text"]
    win._pub_doc["pages"].insert(1, {"id": "p_mid", "name": "Interlude", "bg_color": "#FFFFFF", "master_page_id": "", "overridden_master_ids": [], "frames": []})
    upd = win.update_all_cross_references()
    assert upd["updated"] == 1 and upd["broken"] == []
    assert "See Figure 1 on page 3" in win._pub_doc["pages"][0]["frames"][0]["text"]

    # Persist through Rust .hpub
    out = tmp_path / "r28_pub.hpub"
    win.on_save_file(out)
    win2 = PubliMainWindow()
    qtbot.addWidget(win2)
    win2.on_load_file(out)
    assert len(win2._pub_doc.get("cross_refs") or []) == 1
    assert win2._pub_doc["cross_refs"][0]["last_resolved_page"] == 3
    win.set_dirty(False)
    win2.set_dirty(False)


def test_r28_axess_check_rules_pivot_cube_column_impact_and_synthetic_seeder(qtbot) -> None:
    win = AxessMainWindow()
    qtbot.addWidget(win)
    win.db.conn.executescript(
        """
        CREATE TABLE SalesR28 (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            region TEXT NOT NULL,
            quarter TEXT NOT NULL,
            price REAL NOT NULL,
            discount REAL NOT NULL
        );
        INSERT INTO SalesR28(region, quarter, price, discount) VALUES
            ('North', 'Q1', 1000, 100),
            ('North', 'Q2', 1500, 200),
            ('South', 'Q1', 500, 400);
        CREATE VIEW v_sales_north AS SELECT region, price FROM SalesR28 WHERE region = 'North';
        """
    )
    win.db.conn.commit()
    win.db.save_query("q_sales_price", "SELECT region, SUM(price) FROM SalesR28 GROUP BY region")

    win.add_table_check_rule("SalesR28", "max_50pct_discount", "discount <= price * 0.5", "Discount cannot exceed 50%")
    ev = win.evaluate_table_check_rules("SalesR28")
    assert ev["passed"] is False and ev["violation_count"] == 1
    assert ev["violations"][0]["row"]["region"] == "South"

    cube = win.build_pivot_cube("SalesR28", "region", "quarter", "price", agg="SUM")
    assert cube["grand_total"] == 3000.0
    assert cube["row_totals"]["North"] == 2500.0
    assert abs(cube["pct_of_grand"]["North"]["Q2"] - 50.0) < 0.05

    imp = win.trace_column_impact("SalesR28", "price")
    assert imp["safe_to_drop"] is False
    assert "v_sales_north" in imp["impacts"]["views"]
    assert "q_sales_price" in imp["impacts"]["saved_queries"]

    seeded = win.generate_synthetic_rows("SalesR28", count=6, seed=7)
    assert seeded["inserted"] == 6
    cnt = win.db.conn.execute("SELECT COUNT(*) FROM SalesR28").fetchone()[0]
    assert cnt == 9
    win.set_dirty(False)


def test_r28_outlok_contact_groups_sla_signature_routing_and_meeting_slots(qtbot, tmp_path: Path) -> None:
    win = OutlokMainWindow(db_path=tmp_path / "r28_mail.db")
    qtbot.addWidget(win)
    grp = win.create_contact_group("Engineering", "Core Team", members=["dev1@hms.vn", "dev2@hms.vn"])
    assert len(grp["members"]) == 2
    assert win.add_contact_group_member("Engineering", "lead@hms.vn", "Tech Lead") is True
    assert win.expand_contact_group_recipients("Engineering") == ["dev1@hms.vn", "dev2@hms.vn", "lead@hms.vn"]

    # SLA response tracker
    win.store.add_message(folder="Inbox", subject="Contract Q4", sender="client@ext.com", recipients="me@hms.vn", sent_at="2026-12-01T08:00:00Z", body="Please review")
    win.store.add_message(folder="Sent", subject="Re: Contract Q4", sender="me@hms.vn", recipients="client@ext.com", sent_at="2026-12-01T11:00:00Z", body="Reviewed")
    win.store.add_message(folder="Inbox", subject="Urgent Invoice", sender="billing@ext.com", recipients="me@hms.vn", sent_at="2026-12-01T09:00:00Z", body="Pending")
    sla = win.analyze_response_sla(sla_hours=24.0, self_email="me@hms.vn", now_iso="2026-12-03T09:00:00Z")
    assert sla["replied_threads"] == 1 and abs(sla["avg_reply_hours"] - 3.0) < 0.05
    assert sla["overdue_count"] == 1 and sla["overdue_unanswered"][0]["sender"] == "billing@ext.com"

    # Signature routing
    win.store.save_signature("InternalShort", "-- HMS Team", is_default=False)
    win.store.save_signature("ExternalLegal", "Best regards,\nHMS Engineering Corp.\nConfidential.", is_default=True)
    win.set_signature_routing_rule(scope="internal", signature_name="InternalShort", priority=1)
    win.set_signature_routing_rule(scope="external", signature_name="ExternalLegal", priority=2)
    r_int = win.resolve_signature_for_recipient("alice@hms.vn", internal_domain="hms.vn")
    r_ext = win.resolve_signature_for_recipient("partner@acme.org", internal_domain="hms.vn")
    assert r_int["signature_name"] == "InternalShort"
    assert r_ext["signature_name"] == "ExternalLegal"

    # Available meeting slots
    win.store.add_event(summary="Standup", dtstart="2026-12-10T10:00:00", dtend="2026-12-10T11:30:00")
    win.store.add_event(summary="Design Review", dtstart="2026-12-10T14:00:00", dtend="2026-12-10T15:00:00")
    slots = win.find_available_meeting_slots(start_date="2026-12-10", end_date="2026-12-10", duration_minutes=60, work_start_hour=9, work_end_hour=17)
    assert len(slots) == 3
    assert slots[0]["start"] == "2026-12-10T09:00" and slots[0]["end"] == "2026-12-10T10:00"
    assert slots[1]["start"] == "2026-12-10T11:30" and slots[1]["end"] == "2026-12-10T14:00"
    assert slots[2]["start"] == "2026-12-10T15:00" and slots[2]["end"] == "2026-12-10T17:00"
    assert win.delete_contact_group("Engineering") is True


def test_r28_onote_version_diff_cornell_kanban_link_audit_and_flashcards(qtbot, tmp_path: Path) -> None:
    win = ONoteMainWindow()
    qtbot.addWidget(win)
    pg0 = win._cur_page()
    assert pg0 is not None
    pg0["title"] = "Architecture Hub"
    pg0["blocks"] = [
        {"id": "b1", "x": 20.0, "y": 20.0, "w": 360.0, "title": "Core", "body": "Q: What is OOXML?\nA: Office Open XML ZIP container\nSM-2 :: Spaced Repetition Algorithm\nSee [[Missing Target]]"},
    ]
    v1 = win.snapshot_page_version("v1")
    v1_id = (v1.get("id") or v1.get("version_id")) if isinstance(v1, dict) else str(v1)
    pg0["blocks"][0]["body"] += "\nAdded Round 28 verification line"
    diff = win.diff_page_versions(v1_id)
    assert diff["changed"] is True and diff["added_lines"] >= 1

    # Cornell layout + Kanban page + card movement
    kb = win.create_kanban_board_page("Sprint 28", ["To Do", "In Progress", "Done"])
    assert len(kb["columns"]) == 3
    assert win.move_kanban_card("Ship R28 Release", "To Do") is True
    assert win.move_kanban_card("Ship R28 Release", "Done") is True
    kb_pg = win._cur_page()
    assert "Ship R28 Release" in kb_pg["blocks"][2]["body"]
    assert "Ship R28 Release" not in kb_pg["blocks"][0]["body"]
    kb_pg["blocks"][2]["body"] += "\nRef [[Architecture Hub]]"

    # Link audit across notebook
    audit = win.audit_notebook_links()
    assert audit["valid_links"] >= 1
    assert audit["broken_count"] >= 1
    assert any(b["target"] == "Missing Target" for b in audit["broken_links"])
    assert any(h["title"] == "Architecture Hub" for h in audit["hub_pages"])

    # Flashcard extraction + SM-2 review + .hnote persistence
    cards = win.extract_study_flashcards(save_to_notebook=True)
    assert len(cards) >= 2
    r1 = win.record_flashcard_review(cards[0]["id"], quality=5)
    assert r1["repetitions"] == 1 and r1["interval_days"] == 1
    r2 = win.record_flashcard_review(cards[0]["id"], quality=4)
    assert r2["repetitions"] == 2 and r2["interval_days"] == 6

    cn = win.apply_cornell_note_layout("Distributed Systems")
    assert cn["layout_kind"] == "cornell" and cn["block_count"] == 3

    out = tmp_path / "r28_note.hnote"
    win.on_save_file(out)
    win2 = ONoteMainWindow()
    qtbot.addWidget(win2)
    win2.on_load_file(out)
    assert len(win2._nb.get("flashcards") or []) >= 2
    assert win2._nb["flashcards"][0]["interval_days"] == 6
    win.set_dirty(False)
    win2.set_dirty(False)
