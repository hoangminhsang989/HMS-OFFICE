"""Round 39 REA Parity Tests — end-to-end verification across all 8 HMS-ESUITE apps."""
from __future__ import annotations

import json
import zipfile
from datetime import datetime, timezone
from pathlib import Path

import fitz


def test_r39_ecell_calc_chain_and_ctrl_props_roundtrip(tmp_path: Path) -> None:
    import hms_excel_core

    wb = hms_excel_core.PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "100")
    wb.set_cell_input("Sheet1", 0, 1, "200")
    wb.set_cell_input("Sheet1", 0, 2, "=A1+B1")
    wb.set_cell_input("Sheet1", 0, 3, "=C1*2")
    wb.set_cell_input("Sheet1", 1, 3, "=SEQUENCE(2,1,10,5)")

    wb.add_form_control(
        "Sheet1",
        "CheckBox",
        "Approved",
        160.0,
        20.0,
        120.0,
        24.0,
        linked_cell="$E$1",
        checked=True,
    )
    wb.add_form_control(
        "Sheet1",
        "SpinButton",
        "",
        160.0,
        54.0,
        24.0,
        48.0,
        linked_cell="$E$2",
        value=25,
        min=0,
        max=100,
        step=5,
    )

    out_xlsx = tmp_path / "r39_ecell.xlsx"
    wb.save_xlsx(str(out_xlsx))

    with zipfile.ZipFile(out_xlsx) as zf:
        names = set(zf.namelist())
        assert "xl/calcChain.xml" in names
        assert "xl/ctrlProps/ctrlProp1.xml" in names
        assert "xl/ctrlProps/ctrlProp2.xml" in names
        cc_xml = zf.read("xl/calcChain.xml").decode("utf-8")
        assert '<c r="C1" i="1"' in cc_xml
        assert '<c r="D1" i="1"' in cc_xml
        assert 'a="1"' in cc_xml  # dynamic array flag on D2
        cp1 = zf.read("xl/ctrlProps/ctrlProp1.xml").decode("utf-8")
        assert 'objectType="CheckBox"' in cp1
        assert 'checked="Checked"' in cp1
        assert 'fmlaLink="$E$1"' in cp1
        cp2 = zf.read("xl/ctrlProps/ctrlProp2.xml").decode("utf-8")
        assert 'objectType="Spin"' in cp2
        assert 'val="25"' in cp2
        assert 'inc="5"' in cp2
        sh1 = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert '<mc:Choice Requires="x14">' in sh1
        assert "<controls>" in sh1
        assert "<legacyDrawing " in sh1
        assert sh1.index("<legacyDrawing ") < sh1.index('<mc:Choice Requires="x14">')

    rt = hms_excel_core.PyWorkbook.from_xlsx(str(out_xlsx))
    chain = rt.get_calc_chain()
    refs = [entry["cell_ref"] for entry in chain]
    assert "C1" in refs and "D1" in refs and "D2" in refs
    assert refs.index("C1") < refs.index("D1")
    drawings = rt.list_drawings("Sheet1")
    fcs = [d for d in drawings if d.get("kind") == "form_control"]
    assert len(fcs) == 2
    cb = next(d for d in fcs if str(d.get("control_kind") or "").lower() == "checkbox")
    sp = next(d for d in fcs if str(d.get("control_kind") or "").lower() in ("spin_button", "spinbutton", "spin"))
    assert cb["checked"] is True
    assert cb["linked_cell"] == "$E$1"
    assert sp["value"] == 25
    assert sp["step"] == 5


def test_r39_werd_tbl_style_pr_font_panose_mail_merge_ruby_perm(qapp, tmp_path: Path) -> None:
    from hms_office.werd.app import WerdMainWindow

    win = WerdMainWindow()
    try:
        win.load_document_model(
            {
                "blocks": [
                    {"kind": "paragraph", "runs": [{"text": "HMS R39 Word 16 Parity Document", "bold": True, "font_size_pt": 16.0}]},
                    {
                        "kind": "table",
                        "header_row": True,
                        "rows": [
                            [{"text": "Metric", "bold": True}, {"text": "Value", "bold": True}],
                            [{"text": "Latency"}, {"text": "12 ms"}],
                            [{"text": "Total"}, {"text": "99.9%"}],
                        ],
                    },
                ]
            }
        )
        tcfg = win.configure_table_conditional_style_banding(
            header_fill_hex="#185ABD",
            band_fill_hex="#E8F1FA",
            last_row_fill_hex="#F1F5F9",
            first_col_bold=True,
            banded_rows=True,
            header_row=True,
            last_row=True,
            first_column=True,
        )
        assert tcfg["style_header_fill_hex"] == "#185ABD"
        assert tcfg["style_first_col_bold"] is True

        mm = win.configure_word16_mail_merge_settings(
            doc_type="formLetters",
            data_type="textFile",
            query="SELECT * FROM recipients.csv",
            data_source="recipients.csv",
        )
        assert mm["mail_merge_doc_type"] == "formLetters"
        assert mm["mail_merge_data_source"] == "recipients.csv"

        rb = win.insert_phonetic_ruby_and_range_permission(
            "東京",
            ruby_text="とうきょう",
            ruby_align="distributeSpace",
            ruby_hps=10,
            char_style_id="Strong",
            editable_region_group="everyone",
        )
        assert rb["ruby_text"] == "とうきょう"
        assert rb["char_style_id"] == "Strong"
        assert rb["editable_region_group"] == "everyone"

        out_docx = tmp_path / "r39_werd.docx"
        win.on_save_file(out_docx)

        audit = win.audit_word16_font_table_and_style_parity(out_docx)
        assert audit["all_core_font_and_style_ready"] is True
        assert audit["passed_count"] == audit["total_checks"], f"Audit failed checks: {audit}"

        win2 = WerdMainWindow()
        try:
            win2.on_load_file(out_docx)
            m2 = win2.to_document_model()
            assert m2["mail_merge_doc_type"] == "formLetters"
            assert m2["mail_merge_data_source"] == "recipients.csv"
            tbl_blk = next(b for b in m2["blocks"] if b.get("kind") == "table")
            assert tbl_blk["style_header_fill_hex"] == "#185ABD"
            assert tbl_blk["style_band_fill_hex"] == "#E8F1FA"
            assert tbl_blk["style_first_col_bold"] is True
            ruby_runs = [r for b in m2["blocks"] if b.get("kind") == "paragraph" for r in (b.get("runs") or []) if r.get("ruby_text")]
            assert len(ruby_runs) >= 1 and ruby_runs[0]["ruby_text"] == "とうきょう"
            assert ruby_runs[0]["char_style_id"] == "Strong"
            perm_blks = [b for b in m2["blocks"] if b.get("editable_region_group") == "everyone"]
            assert len(perm_blks) >= 1
        finally:
            win2.close()
    finally:
        win.close()


def test_r39_ppoint_combo_secondary_axis_bubble_prst_shdw_and_anim_repeat(qapp, tmp_path: Path) -> None:
    from PySide6.QtGui import QColor, QImage, QPainter
    from hms_office.ppoint.app import PPointMainWindow
    from hms_office.ppoint.canvas import paint_slide

    win = PPointMainWindow()
    try:
        sl0 = win._deck["slides"][0]
        sl0["elements"] = [
            {
                "id": "hdr_r39",
                "kind": "roundRect",
                "x_pt": 40.0,
                "y_pt": 22.0,
                "w_pt": 880.0,
                "h_pt": 64.0,
                "text": "HMS R39 Combo Secondary Axis & 3D Bubble Analytics",
                "font_size_pt": 20.0,
                "bold": True,
                "fill_color": "#0F2B5B",
                "text_color": "#FFFFFF",
                "align": "center",
                "vertical_align": "middle",
            }
        ]
        sh_res = win.configure_shape_preset_shadow_and_anim_repeat(
            preset_shadow="shdw14",
            preset_shadow_color="#1E293B",
            animation="fade",
            animation_repeat_count=2,
            animation_auto_reverse=True,
            element_id="hdr_r39",
        )
        assert sh_res["preset_shadow"] == "shdw14"
        assert sh_res["animation_repeat_count"] == 2
        assert sh_res["animation_auto_reverse"] is True

        combo_res = win.insert_combo_secondary_axis_chart(
            title="Revenue (M) vs Margin (%)",
            categories=["Q1", "Q2", "Q3", "Q4"],
            primary_values=[120.0, 165.0, 152.0, 215.0],
            secondary_values=[18.0, 24.0, 21.0, 29.0],
        )
        assert combo_res["has_secondary_axis"] is True

        bub_res = win.insert_bubble_chart_with_scale_and_size_mode(
            title="Portfolio Impact Matrix",
            x_values=[15.0, 38.0, 62.0, 84.0],
            y_values=[32.0, 68.0, 54.0, 88.0],
            bubble_sizes=[12.0, 28.0, 19.0, 36.0],
            bubble_scale=80,
            bubble_size_represents="w",
            show_neg_bubbles=True,
            bubble_3d=True,
        )
        assert bub_res["bubble_scale"] == 80
        assert bub_res["bubble_size_represents"] == "w"

        img = QImage(960, 540, QImage.Format.Format_RGBA8888)
        img.fill(QColor("#FFFFFF"))
        p = QPainter(img)
        try:
            paint_slide(p, img.rect().toRectF(), sl0, 960.0, 540.0, win._deck.get("media") or {})
        finally:
            p.end()

        out_pptx = tmp_path / "r39_ppoint.pptx"
        win.on_save_file(out_pptx)

        with zipfile.ZipFile(out_pptx) as zf:
            sl_xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            assert '<a:prstShdw prst="shdw14"' in sl_xml
            assert 'repeatCount="2000"' in sl_xml
            assert 'autoRev="1"' in sl_xml
            ch1 = zf.read("ppt/charts/chart1.xml").decode("utf-8")
            assert "<c:barChart>" in ch1 and "<c:lineChart>" in ch1
            assert '<c:axPos val="r"/>' in ch1
            ch2 = zf.read("ppt/charts/chart2.xml").decode("utf-8")
            assert "<c:bubbleChart>" in ch2
            assert '<c:bubbleScale val="80"/>' in ch2
            assert '<c:sizeRepresents val="w"/>' in ch2
            assert '<c:showNegBubbles val="1"/>' in ch2

        win2 = PPointMainWindow()
        try:
            win2.on_load_file(out_pptx)
            els2 = win2._deck["slides"][0]["elements"]
            hdr2 = next(e for e in els2 if e.get("preset_shadow") == "shdw14")
            assert hdr2["animation_repeat_count"] == 2
            assert hdr2["animation_auto_reverse"] is True
            charts2 = [e["chart"] for e in els2 if e.get("kind") == "chart"]
            assert len(charts2) == 2
            assert any(s.get("secondary_axis") for s in charts2[0]["series"])
            assert charts2[1]["chart_type"] == "bubble"
            assert charts2[1]["bubble_scale"] == 80
            assert charts2[1]["bubble_size_represents"] == "w"
        finally:
            win2.close()
    finally:
        win.close()


def test_r39_epdf_redaction_pdfa_booklet_and_bates(qapp, tmp_path: Path) -> None:
    from hms_office.epdf.app import EPdfMainWindow

    src_pdf = tmp_path / "r39_src.pdf"
    doc = fitz.open()
    for pi in range(4):
        pg = doc.new_page(width=595.0, height=842.0)
        pg.insert_textbox(
            fitz.Rect(48, 56, 540, 220),
            (
                f"HMS CONFIDENTIAL AUDIT REPORT - PAGE {pi + 1}\n\n"
                f"Client Reference: HMS-2026-0{pi + 1}\n"
                f"Taxpayer Secret ID: SECRET-TAX-998877\n"
                f"Approved technical summary remains readable after redaction."
            ),
            fontsize=11.5,
            fontname="helv",
            color=(0.08, 0.14, 0.24),
        )
    doc.set_metadata({"title": "HMS R39 Audit Report", "author": "HMS QA", "producer": "HMS-EPDF"})
    doc.save(str(src_pdf))
    doc.close()

    win = EPdfMainWindow()
    try:
        win.open_path(src_pdf)
        red = win.apply_permanent_text_redaction_boxes(["SECRET-TAX-998877"], overlay_text="REDACTED (b)(4)")
        assert red["redacted_boxes"] == 4
        assert len(red["pages_touched"]) == 4

        bates = win.stamp_clean_header_footer_with_bates(
            header_left="HMS LEGAL DISCOVERY",
            header_right="CONFIDENTIAL",
            footer_left="HMS-EPDF Production Set",
            bates_prefix="HMS-R39-",
            bates_start=101,
            bates_digits=4,
        )
        assert bates["stamped_pages"] == 4
        assert bates["first_bates"] == "HMS-R39-0101"
        assert bates["last_bates"] == "HMS-R39-0104"

        out_red = tmp_path / "r39_redacted.pdf"
        win.engine.save(out_red)
        # Verify underlying secret text was permanently stripped from PDF streams
        chk = fitz.open(str(out_red))
        try:
            for pi in range(len(chk)):
                txt = chk[pi].get_text("text")
                assert "SECRET-TAX-998877" not in txt
                assert "HMS-R39-010" in txt
        finally:
            chk.close()

        pf = win.audit_pdfa_preflight_compliance(profile="PDF/A-2b")
        assert pf["checks"]["unencrypted"] is True
        assert pf["checks"]["metadata_present"] is True
        assert pf["score_pct"] >= 80.0

        bk_pdf = tmp_path / "r39_booklet.pdf"
        bk = win.export_saddle_stitch_booklet_pdf(bk_pdf)
        assert bk["source_pages"] == 4
        assert bk["sheet_count"] == 1
        assert bk["imposition_order"] == [(4, 1), (2, 3)]
        assert bk["pdf_bytes"] > 1000
    finally:
        win.close()


def test_r39_publi_trifold_brochure_catalog_typo_and_preflight(qapp, tmp_path: Path) -> None:
    from hms_office.publi.app import PubliMainWindow

    win = PubliMainWindow()
    try:
        tf = win.generate_trifold_brochure_6panel_template(brand_name="HMS SUITE 16")
        assert tf["page_count"] == 2
        assert tf["panel_count"] == 6
        assert tf["width_mm"] == 297.0 and tf["height_mm"] == 210.0

        typo = win.audit_typography_orphans_widows_and_leading(min_font_pt=7.5)
        assert typo["frames_checked"] >= 10
        assert typo["passed"] is True, f"Typography issues: {typo}"

        pf_pdf = tmp_path / "r39_preflight.pdf"
        pf = win.export_print_preflight_ink_summary_pdf(pf_pdf, tac_limit_pct=300.0)
        assert pf["pdf_bytes"] > 1500
        assert pf["over_ink_count"] == 0
        assert pf["typography_passed"] is True

        cat = win.generate_mail_merge_catalog_cards_pages(
            [
                {"name": "CNC Fixture A1", "sku": "FX-101", "price": "$420", "desc": "Hardened steel jig."},
                {"name": "Optical Gauge B2", "sku": "OG-204", "price": "$890", "desc": "0.005mm resolution."},
                {"name": "Rotary Table C3", "sku": "RT-309", "price": "$1,250", "desc": "5-axis indexing."},
            ],
            cols=2,
            rows=2,
        )
        assert cat["cards_created"] == 3
        assert cat["pages_added"] == 1
    finally:
        win.close()


def test_r39_axess_crosstab_fk_cascade_param_query_and_erd_documenter(qapp, tmp_path: Path) -> None:
    from hms_office.axess.app import AxessMainWindow

    win = AxessMainWindow()
    try:
        win.db.conn.execute("PRAGMA foreign_keys = OFF")
        win.db.conn.execute("CREATE TABLE depts_r39 (id INTEGER PRIMARY KEY, name TEXT NOT NULL)")
        win.db.conn.execute(
            "CREATE TABLE sales_r39 (id INTEGER PRIMARY KEY, dept_id INTEGER REFERENCES depts_r39(id), quarter TEXT, revenue REAL)"
        )
        win.db.conn.executemany("INSERT INTO depts_r39 VALUES (?, ?)", [(1, "North"), (2, "South")])
        win.db.conn.executemany(
            "INSERT INTO sales_r39 VALUES (?, ?, ?, ?)",
            [
                (1, 1, "Q1", 100.0),
                (2, 1, "Q2", 150.0),
                (3, 2, "Q1", 200.0),
                (4, 2, "Q2", 250.0),
                (5, 99, "Q2", 50.0),  # intentional orphan FK
            ],
        )
        win.db.conn.commit()

        rep = win.validate_referential_integrity_and_cascade(child_table="sales_r39", orphan_action="report")
        assert rep["total_orphans"] == 1
        fix = win.validate_referential_integrity_and_cascade(child_table="sales_r39", orphan_action="delete")
        assert fix["fixed_rows"] == 1
        assert fix["integrity_clean"] is True

        xt = win.execute_crosstab_pivot_query("sales_r39", "dept_id", "quarter", "revenue", agg="SUM")
        assert xt["pivot_columns"] == ["Q1", "Q2"]
        assert xt["grand_total"]["Total"] == 700.0

        pq = win.execute_parameterized_saved_query(
            "SalesByQuarter",
            sql_template="SELECT id, revenue FROM sales_r39 WHERE quarter = [TargetQ] AND revenue >= [MinRev] ORDER BY id",
            params={"TargetQ": "Q2", "MinRev": 150.0},
        )
        assert pq["row_count"] == 2
        # Execute again from saved template without passing sql_template
        pq2 = win.execute_parameterized_saved_query("SalesByQuarter", params={"TargetQ": "Q1", "MinRev": 150.0})
        assert pq2["row_count"] == 1 and pq2["rows"][0]["revenue"] == 200.0

        md_out = tmp_path / "r39_erd.md"
        doc_rep = win.generate_database_erd_documenter_report(dest_md=md_out)
        assert doc_rep["table_count"] >= 2
        assert doc_rep["foreign_key_count"] >= 1
        assert "depts_r39" in md_out.read_text(encoding="utf-8")
    finally:
        win.close()


def test_r39_outlok_focused_cond_rules_free_busy_ics_and_retention_mbox(qapp, tmp_path: Path) -> None:
    from hms_office.outlok.app import OutlokMainWindow

    win = OutlokMainWindow(db_path=tmp_path / "r39_mail.db")
    try:
        win.store.conn.execute(
            "INSERT INTO messages (folder, sender, recipients, subject, body, sent_at, is_read, flagged, attachments_json) "
            "VALUES ('Inbox', 'ceo@hms.pro.vn', 'me@hms.pro.vn', 'Q4 Contract Approval', 'Urgent review needed', '2026-12-04 09:00:00', 0, 1, '[]')"
        )
        win.store.conn.execute(
            "INSERT INTO messages (folder, sender, recipients, subject, body, sent_at, is_read, flagged, attachments_json) "
            "VALUES ('Inbox', 'noreply@promo.shop', 'me@hms.pro.vn', 'Weekly Newsletter Digest', 'Click unsubscribe anytime', '2026-01-10 08:00:00', 1, 0, '[]')"
        )
        win.store.conn.execute(
            "INSERT INTO events(uid, summary, dtstart, dtend, location, description) "
            "VALUES ('ev_local_1', 'Daily Standup', '2026-12-05T09:00:00', '2026-12-05T10:00:00', 'Room A', 'Sync')"
        )
        win.store.conn.commit()

        foc = win.classify_focused_and_other_inbox(vip_domains=["hms.pro.vn"])
        assert foc["focused_count"] >= 1
        assert foc["other_count"] >= 1

        cf = win.apply_conditional_formatting_view_rules(
            rules=[
                {"name": "VIP Unread", "sender_contains": "hms.pro.vn", "unread_only": True, "color": "#B91C1C", "bold": True, "priority": 1},
                {"name": "Newsletters", "subject_contains": "Newsletter", "color": "#64748B", "italic": True, "priority": 2},
            ]
        )
        assert cf["rule_count"] == 2
        assert cf["matched_count"] >= 2

        # An attendee who is busy 11:00-13:00 local time, written in UTC as calendar apps do
        busy_from, busy_to = (
            datetime(2026, 12, 5, hour).astimezone(timezone.utc).strftime("%Y%m%dT%H%M%SZ") for hour in (11, 13)
        )
        ext_ics = tmp_path / "attendee_busy.ics"
        ext_ics.write_text(
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\n"
            f"DTSTART:{busy_from}\r\nDTEND:{busy_to}\r\nSUMMARY:Client Demo\r\n"
            "END:VEVENT\r\nEND:VCALENDAR\r\n",
            encoding="utf-8",
        )
        fb = win.find_meeting_free_busy_slots_ics(
            "2026-12-05",
            duration_minutes=45,
            work_start_hour=9,
            work_end_hour=17,
            external_ics_paths=[ext_ics],
        )
        assert fb["external_events_loaded"] == 1
        assert len(fb["busy_blocks"]) == 2
        assert any(s["start"] == "10:00" and s["end"] == "11:00" for s in fb["free_slots"])

        mbox_out = tmp_path / "r39_archive.mbox"
        arch = win.run_retention_policy_auto_archive_mbox(
            mbox_out,
            older_than_days=90,
            reference_date_iso="2026-12-05",
            move_to_archive=True,
        )
        assert arch["archived_count"] >= 1
        assert arch["mbox_bytes"] > 50
        assert "Weekly Newsletter Digest" in mbox_out.read_text(encoding="utf-8")
    finally:
        win.close()


def test_r39_onote_meeting_actions_version_rollback_ink_bounds_and_graph_audit(qapp) -> None:
    from hms_office.onote.app import ONoteMainWindow

    win = ONoteMainWindow()
    try:
        win._nb["sections"] = [
            {
                "id": "sec_r39",
                "title": "Architecture",
                "color": "#7719AA",
                "pages": [
                    {
                        "id": "pg_hub",
                        "title": "Release Plan",
                        "blocks": [
                            {
                                "id": "b_act",
                                "x": 40.0,
                                "y": 40.0,
                                "w": 360.0,
                                "h": 140.0,
                                "title": "Kickoff Actions",
                                "body": (
                                    "- [ ] Finalize Rust calcChain @minh due:2026-12-08 !high\n"
                                    "ACTION: Verify PowerPoint bubble chart @lan due:2026-12-09\n"
                                    "- [x] Sync COM probe @minh\n"
                                    "See [[Design Spec]] and [[MissingDoc]]"
                                ),
                            }
                        ],
                        "versions": [
                            {
                                "saved_at": "2026-12-04 10:00:00",
                                "title": "Release Plan v1",
                                "blocks": [{"id": "b_act", "title": "Kickoff Actions", "body": "Initial draft notes"}],
                            }
                        ],
                        "ink_strokes": [
                            {"color": "#C43E1C", "width": 3.0, "points": [[60.0, 60.0], [140.0, 90.0], [200.0, 110.0]]},
                            {"color": "#185ABD", "width": 2.0, "points": [[450.0, 300.0], [520.0, 340.0]]},
                        ],
                    },
                    {
                        "id": "pg_spec",
                        "title": "Design Spec",
                        "blocks": [{"id": "b2", "body": "Backlink to [[Release Plan]]"}],
                    },
                    {
                        "id": "pg_orphan",
                        "title": "Isolated Scratch",
                        "blocks": [{"id": "b3", "body": "Standalone memo with no links."}],
                    },
                ],
            }
        ]
        win._sec_idx = 0
        win._page_idx = 0

        acts = win.extract_meeting_action_items_and_owners()
        assert acts["total_items"] == 3
        assert acts["open_count"] == 2
        assert acts["by_owner"]["minh"] == 2
        assert any(i["priority"] == "high" and i["due_date"] == "2026-12-08" for i in acts["items"])

        ink = win.index_ink_stroke_bounds_and_tag_regions(sec_idx=0, page_idx=0)
        assert ink["stroke_count"] == 2
        assert ink["total_length_px"] > 150.0
        assert ink["annotated_blocks"].get("b_act") == 1

        gr = win.audit_notebook_graph_orphans_and_broken_links()
        assert gr["edge_count"] == 2
        assert gr["broken_link_count"] == 1
        assert "Isolated Scratch" in gr["orphan_pages"]

        diff_only = win.compare_page_versions_and_rollback(version_index=0, rollback=False, sec_idx=0, page_idx=0)
        assert diff_only["has_versions"] is True
        assert diff_only["added_lines"] >= 1
        rb = win.compare_page_versions_and_rollback(version_index=0, rollback=True, sec_idx=0, page_idx=0)
        assert rb["rolled_back"] is True
        assert win._nb["sections"][0]["pages"][0]["title"] == "Release Plan v1"
        assert rb["version_count"] == 2  # lossless rollback saved prior current state
    finally:
        win.close()
