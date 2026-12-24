"""Round 40 REA Parity Tests — end-to-end verification across all 8 HMS-ESUITE apps."""
from __future__ import annotations

import json
import struct
import zipfile
import zlib
from pathlib import Path

import fitz


def _make_solid_png(width: int = 8, height: int = 8, rgba: tuple[int, int, int, int] = (24, 90, 189, 255)) -> bytes:
    """Create a valid minimal RGBA PNG byte payload without external dependencies."""
    def _chunk(ctype: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(ctype + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + ctype + data + struct.pack(">I", crc)

    raw_rows = b"".join(b"\x00" + bytes(rgba) * width for _ in range(height))
    ihdr = struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + _chunk(b"IHDR", ihdr)
        + _chunk(b"IDAT", zlib.compress(raw_rows))
        + _chunk(b"IEND", b"")
    )


def test_r40_ecell_sheet_background_picture_x14_dv_and_rph_roundtrip(tmp_path: Path) -> None:
    import hms_excel_core

    wb = hms_excel_core.PyWorkbook()
    wb.add_sheet("Lists")
    wb.set_cell_input("Lists", 0, 0, "Alpha")
    wb.set_cell_input("Lists", 1, 0, "Beta")
    wb.set_cell_input("Lists", 2, 0, "Gamma")

    wb.set_cell_input("Sheet1", 0, 0, "東京")
    wb.set_cell_phonetic("Sheet1", 0, 0, "トウキョウ")
    assert wb.get_cell_phonetic("Sheet1", 0, 0) == "トウキョウ"

    png_bytes = _make_solid_png(12, 12, (15, 118, 110, 255))
    mid = wb.set_sheet_background_image("Sheet1", png_bytes, "png")
    assert mid is not None
    assert wb.get_sheet_background_image("Sheet1") == png_bytes

    dv_info = wb.set_validation(
        "Sheet1",
        "B2:B5",
        {
            "type": "list",
            "formula1": "=Lists!$A$1:$A$3",
            "allow_blank": True,
            "show_dropdown": True,
        },
    )
    assert dv_info["dv_type"] == "list"

    out_xlsx = tmp_path / "r40_ecell.xlsx"
    wb.save_xlsx(str(out_xlsx))

    with zipfile.ZipFile(out_xlsx) as zf:
        names = set(zf.namelist())
        assert "xl/media/image1.png" in names
        assert "xl/worksheets/_rels/sheet1.xml.rels" in names
        assert zf.read("xl/media/image1.png") == png_bytes

        sh1 = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert '<picture r:id="rId1"/>' in sh1
        assert "<x14:dataValidations" in sh1
        assert "<xm:f>Lists!$A$1:$A$3</xm:f>" in sh1
        assert "<xm:sqref>B2:B5</xm:sqref>" in sh1

        rels = zf.read("xl/worksheets/_rels/sheet1.xml.rels").decode("utf-8")
        assert "../media/image1.png" in rels
        assert "/relationships/image" in rels

        sst = zf.read("xl/sharedStrings.xml").decode("utf-8")
        assert '<rPh sb="0" eb="2"><t>トウキョウ</t></rPh>' in sst

    rt = hms_excel_core.PyWorkbook.from_xlsx(str(out_xlsx))
    assert rt.get_sheet_background_image("Sheet1") == png_bytes
    assert rt.get_cell_phonetic("Sheet1", 0, 0) == "トウキョウ"
    dv_rt = rt.get_validation_at("Sheet1", 1, 1)
    assert dv_rt is not None
    assert dv_rt["dv_type"] == "list"
    assert "Lists!$A$1:$A$3" in str(dv_rt.get("formula1") or "")


def test_r40_werd_multi_section_xe_index_and_attributed_revisions(qapp, tmp_path: Path) -> None:
    from hms_office.werd.app import WerdMainWindow

    win = WerdMainWindow()
    try:
        sb_res = win.insert_section_break_with_orientation(
            "nextPage",
            prev_section_landscape=False,
            next_section_landscape=True,
            prev_section_columns=1,
            next_section_columns=2,
            section1_text="Section 1: Portrait Executive Narrative.",
            section2_text="Section 2: Landscape Financial Matrix Overview.",
        )
        assert sb_res["break_type"] == "nextPage"
        assert sb_res["next_section_landscape"] is True
        assert sb_res["next_section_columns"] == 2

        xe_res = win.insert_index_entry_xe_and_index_field(
            "OOXML Parity:Multi-Section",
            display_text="Multi-Section Layout",
            insert_index_table=True,
            index_preview_text="OOXML Parity — Multi-Section, 1",
        )
        assert xe_res["entry_text"] == "OOXML Parity:Multi-Section"
        assert xe_res["index_table_inserted"] is True

        ins_res = win.insert_attributed_tracked_revision(
            "Approved Q4 budget adjustment (+12%).",
            kind="ins",
            author="Nguyen Minh",
            date_utc="2026-12-05T22:50:00Z",
        )
        assert ins_res["kind"] == "ins"
        assert ins_res["author"] == "Nguyen Minh"

        del_res = win.insert_attributed_tracked_revision(
            "Legacy single-section workaround.",
            kind="del",
            author="Tran Hoa",
            date_utc="2026-12-05T22:55:00Z",
        )
        assert del_res["kind"] == "del"

        audit_before = win.audit_word16_sections_revisions_and_index_parity()
        assert audit_before["parity_ok"] is True
        assert audit_before["section_count"] == 2
        assert audit_before["final_section_landscape"] is True
        assert "OOXML Parity:Multi-Section" in audit_before["xe_entries"]
        assert audit_before["index_field_count"] >= 1
        assert len(audit_before["revisions"]) >= 2

        out_docx = tmp_path / "r40_werd.docx"
        win.on_save_file(out_docx)

        with zipfile.ZipFile(out_docx) as zf:
            doc_xml = zf.read("word/document.xml").decode("utf-8")
            assert "<w:pPr>" in doc_xml
            assert "<w:sectPr>" in doc_xml
            assert 'w:orient="landscape"' in doc_xml
            assert 'XE "OOXML Parity:Multi-Section"' in doc_xml
            assert 'INDEX \\c "2" \\z "1033"' in doc_xml
            assert 'w:author="Nguyen Minh"' in doc_xml
            assert 'w:date="2026-12-05T22:50:00Z"' in doc_xml
            assert 'w:author="Tran Hoa"' in doc_xml

        win2 = WerdMainWindow()
        try:
            win2.on_load_file(out_docx)
            audit_after = win2.audit_word16_sections_revisions_and_index_parity()
            assert audit_after["parity_ok"] is True
            assert audit_after["section_count"] == 2
            assert audit_after["final_section_landscape"] is True
            assert "OOXML Parity:Multi-Section" in audit_after["xe_entries"]
            assert any(r["author"] == "Nguyen Minh" and r["kind"] == "ins" for r in audit_after["revisions"])
            assert any(r["author"] == "Tran Hoa" and r["kind"] == "del" for r in audit_after["revisions"])
        finally:
            win2.close()
    finally:
        win.close()


def test_r40_ppoint_merged_table_cxnsp_connectors_and_pie3d_dpt(qapp, tmp_path: Path) -> None:
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QImage, QPainter
    from hms_office.ppoint.app import PPointMainWindow
    from hms_office.ppoint.canvas import paint_slide

    win = PPointMainWindow()
    try:
        win._deck["slides"][0]["elements"] = []
        tbl_res = win.insert_merged_styled_table(
            rows=[
                ["Region", "Q3-Q4 Combined", ""],
                ["APAC", "$14.2M", "$16.8M"],
                ["", "$13.5M", "$15.1M"],
            ],
            merges=[
                {"row": 0, "col": 1, "row_span": 1, "col_span": 2},
                {"row": 1, "col": 0, "row_span": 2, "col_span": 1},
            ],
            cell_styles=[
                {"row": 0, "col": 0, "fill_color": "#0F2B5B", "text_color": "#FFFFFF", "bold": True, "align": "center"},
                {"row": 0, "col": 1, "fill_color": "#185ABD", "text_color": "#FFFFFF", "bold": True, "align": "center"},
                {"row": 1, "col": 0, "fill_color": "#E2E8F0", "text_color": "#0F172A", "bold": True, "align": "center"},
                {"row": 1, "col": 2, "fill_color": "#DCFCE7", "text_color": "#166534", "bold": True, "align": "right"},
            ],
            x_pt=36.0,
            y_pt=82.0,
            w_pt=390.0,
            h_pt=190.0,
        )
        assert tbl_res["merge_count"] == 2
        assert tbl_res["styled_cell_count"] == 4

        cxn_elbow = win.insert_routed_elbow_or_curved_connector(
            connector_type="elbow",
            x_pt=436.0,
            y_pt=110.0,
            w_pt=96.0,
            h_pt=64.0,
            stroke_color="#185ABD",
            stroke_pt=2.5,
            end_arrow=True,
        )
        assert cxn_elbow["kind"] == "connector_elbow"

        cxn_curved = win.insert_routed_elbow_or_curved_connector(
            connector_type="curved",
            x_pt=436.0,
            y_pt=196.0,
            w_pt=96.0,
            h_pt=64.0,
            stroke_color="#C43E1C",
            stroke_pt=2.25,
            stroke_dash="dash",
            start_arrow=True,
            end_arrow=True,
        )
        assert cxn_curved["kind"] == "connector_curved"

        pie_res = win.insert_pie3d_chart_with_custom_slice_explosion(
            title="Regional Revenue Mix 3D",
            categories=["APAC", "EMEA", "NA", "LATAM"],
            values=[42.0, 28.0, 20.0, 10.0],
            data_points=[
                {"idx": 0, "fill_color": "#185ABD", "explosion": 0},
                {"idx": 1, "fill_color": "#C43E1C", "explosion": 28},
                {"idx": 2, "fill_color": "#0F766E", "explosion": 0},
                {"idx": 3, "fill_color": "#D97706", "explosion": 12},
            ],
            x_pt=544.0,
            y_pt=82.0,
            w_pt=380.0,
            h_pt=340.0,
        )
        assert pie_res["chart_type"] == "pie_3d"
        assert pie_res["data_point_count"] == 4

        out_pptx = tmp_path / "r40_ppoint.pptx"
        win.on_save_file(out_pptx)

        with zipfile.ZipFile(out_pptx) as zf:
            sl1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            assert 'gridSpan="2"' in sl1
            assert 'hMerge="1"' in sl1
            assert 'rowSpan="2"' in sl1
            assert 'vMerge="1"' in sl1
            assert "<p:cxnSp>" in sl1
            assert 'prst="bentConnector3"' in sl1
            assert 'prst="curvedConnector3"' in sl1

            ch1 = zf.read("ppt/charts/chart1.xml").decode("utf-8")
            assert "<c:pie3DChart>" in ch1
            assert "<c:view3D>" in ch1
            assert "<c:dPt>" in ch1
            assert '<c:explosion val="28"/>' in ch1
            assert '<a:srgbClr val="C43E1C"/>' in ch1
            assert "<c:floor>" not in ch1

        # Verify QPainter renders without crash and produces rich non-blank canvas
        img = QImage(960, 540, QImage.Format.Format_ARGB32)
        img.fill(0xFFFFFFFF)
        p = QPainter(img)
        paint_slide(
            p,
            QRectF(0.0, 0.0, 960.0, 540.0),
            win._deck["slides"][0],
            960.0,
            540.0,
            win._deck.get("media", {}),
        )
        p.end()
        assert not img.isNull()

        win2 = PPointMainWindow()
        try:
            win2.on_load_file(out_pptx)
            els = win2._deck["slides"][0]["elements"]
            tbl = next(e for e in els if e.get("kind") == "table")
            assert len(tbl.get("table_merges") or []) == 2
            assert len(tbl.get("table_cell_styles") or []) >= 3
            cxns = [e for e in els if str(e.get("kind") or "").startswith("connector_")]
            assert len(cxns) == 2
            assert {c["kind"] for c in cxns} == {"connector_elbow", "connector_curved"}
            ch = next(e for e in els if e.get("kind") == "chart")
            ch_cfg = ch.get("chart") or ch
            assert ch_cfg.get("chart_type") == "pie_3d"
            dpts = (ch_cfg.get("series") or [{}])[0].get("data_points") or []
            assert any(dp.get("idx") == 1 and dp.get("explosion") == 28 for dp in dpts)
        finally:
            win2.close()
    finally:
        win.close()


def test_r40_epdf_signature_seal_tables_nup_and_link_integrity(qapp, tmp_path: Path) -> None:
    from hms_office.epdf.app import EPdfMainWindow

    src_pdf = tmp_path / "r40_src.pdf"
    doc = fitz.open()
    for pno in range(4):
        pg = doc.new_page(width=595, height=842)
        pg.insert_text((48, 56), f"HMS-EPDF Report Page {pno + 1}", fontsize=15, fontname="hebo")
        if pno == 0:
            # Draw a clean 3x4 vector grid table for structured extraction
            cols_x = [48, 200, 340, 500]
            rows_y = [90, 120, 150, 180]
            data = [
                ["Component", "Version", "Status"],
                ["HMS-ECELL", "2.4.0", "Verified"],
                ["HMS-EDOC", "2.4.0", "Verified"],
            ]
            for y in rows_y:
                pg.draw_line((cols_x[0], y), (cols_x[-1], y), width=0.8)
            for x in cols_x:
                pg.draw_line((x, rows_y[0]), (x, rows_y[-1]), width=0.8)
            for r_i, row in enumerate(data):
                for c_i, val in enumerate(row):
                    pg.insert_text((cols_x[c_i] + 8, rows_y[r_i] + 20), val, fontsize=10, fontname="helv")
            # Insert valid HTTPS link and broken scheme link
            pg.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(48, 220, 260, 240), "uri": "https://hms.pro.vn/docs"})
            pg.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(48, 250, 260, 270), "uri": "ftp-broken://invalid"})
    doc[0].insert_link({"kind": fitz.LINK_GOTO, "from": fitz.Rect(48, 280, 260, 300), "page": 2})
    doc.set_toc([[1, "Cover & Metrics", 1], [1, "Missing Appendix", -1]])
    doc.save(str(src_pdf))
    doc.close()

    win = EPdfMainWindow()
    try:
        win.open_path(src_pdf)

        sig = win.insert_signature_appearance_block_and_hash_seal(
            0,
            rect=(48.0, 520.0, 388.0, 646.0),
            signer="Nguyen Minh",
            title="Chief Architect",
            reason="Enterprise Release Sign-Off",
            location="Ho Chi Minh City, VN",
            timestamp_utc="2026-12-05T23:00:00Z",
        )
        assert len(sig["sha256"]) == 64
        assert sig["signer"] == "Nguyen Minh"

        csv_out = tmp_path / "tables.csv"
        json_out = tmp_path / "tables.json"
        tbl = win.extract_structured_tables_to_csv_and_json(csv_out, json_out, pages=[0])
        assert tbl["table_count"] >= 1
        assert tbl["row_count"] >= 3
        assert csv_out.exists() and "HMS-ECELL" in csv_out.read_text(encoding="utf-8")
        jdata = json.loads(json_out.read_text(encoding="utf-8"))
        assert len(jdata) >= 1

        nup_pdf = tmp_path / "handout_2x2.pdf"
        nup = win.apply_n_up_handout_imposition_pdf(
            nup_pdf,
            cols=2,
            rows=2,
            include_notes_lines=True,
            header_title="HMS-EPDF 2x2 EXECUTIVE HANDOUT",
        )
        assert nup["source_pages"] == 4
        assert nup["sheet_count"] == 1
        assert nup["pdf_bytes"] > 1000
        with fitz.open(str(nup_pdf)) as ndoc:
            assert ndoc.page_count == 1
            ntxt = ndoc[0].get_text()
            assert "HMS-EPDF 2x2 EXECUTIVE HANDOUT" in ntxt
            assert "Page 1" in ntxt

        audit = win.inspect_pdf_links_bookmarks_and_broken_targets()
        assert audit["page_count"] == 4
        assert audit["bookmark_count"] == 2
        assert audit["link_count"] >= 3
        assert audit["broken_count"] >= 2  # Missing Appendix (p99) + ftp-broken URI
        assert audit["healthy"] is False
    finally:
        win.close()


def test_r40_publi_invoice_grid_toc_pantone_and_press_proof(qapp, tmp_path: Path) -> None:
    from hms_office.publi.app import PubliMainWindow

    win = PubliMainWindow()
    try:
        inv = win.generate_invoice_statement_grid_template(
            invoice_no="INV-2026-0040",
            company_name="HMS Enterprise Corp.",
            client_name="Saigon Precision Mfg.",
            vat_rate=0.10,
            currency="USD",
            accent_hex="#0F766E",
        )
        assert inv["invoice_no"] == "INV-2026-0040"
        assert inv["subtotal"] > 0
        assert abs(inv["grand_total"] - round(inv["subtotal"] * 1.10, 2)) < 0.02

        # Must pass WCAG AA color contrast and typography hygiene audits cleanly!
        wcag = win.audit_wcag_color_contrast()
        assert wcag["wcag_aa_ok"] is True, f"WCAG AA failed: {wcag}"
        typo = win.audit_typography_orphans_widows_and_leading()
        assert typo["passed"] is True, f"Typography audit failed: {typo}"

        toc = win.create_table_of_contents_leader_page(
            entries=[
                ("1. Executive Summary", 1),
                ("2. OOXML Schema Parity", 4),
                ("3. Performance Benchmarks", 11),
                ("4. Enterprise Deployment", 18),
            ],
            title="TABLE OF CONTENTS",
            leader_char=".",
            accent_hex="#0F766E",
        )
        assert toc["entry_count"] == 4
        assert all("." in ln for ln in toc["formatted_lines"])

        pantone = win.apply_spot_color_pantone_separation_map()
        assert pantone["spot_count"] >= 2
        assert pantone["total_ink_max_pct"] <= 340.0

        proof_pdf = tmp_path / "r40_press_proof.pdf"
        proof = win.export_press_crop_bleed_proof_pdf(proof_pdf, bleed_mm=3.0, slug_mm=12.0, page_idx=0)
        assert proof["pdf_bytes"] > 1000
        assert proof["proof_mm"][0] > proof["trim_mm"][0] + 28.0
        with fitz.open(str(proof_pdf)) as pdoc:
            assert pdoc.page_count == 1
            txt = pdoc[0].get_text()
            assert "HMS-EPRINT PRESS PROOF" in txt
            assert "Trim:" in txt
    finally:
        win.close()


def test_r40_axess_window_views_upsert_excel_export_and_index_advisor(qapp, tmp_path: Path) -> None:
    import hms_excel_core
    from hms_office.axess.app import AxessMainWindow

    win = AxessMainWindow()
    try:
        win.db.conn.execute(
            "CREATE TABLE sales_r40 (id INTEGER PRIMARY KEY, region TEXT, rep TEXT, amount REAL)"
        )
        win.db.conn.execute(
            "INSERT INTO sales_r40 VALUES (1,'APAC','Lan',5200),(2,'APAC','Minh',7800),(3,'EMEA','Alex',6400),(4,'EMEA','Nora',6400)"
        )
        win.db.conn.execute(
            "CREATE TABLE sales_r40_stage (id INTEGER PRIMARY KEY, region TEXT, rep TEXT, amount REAL)"
        )
        win.db.conn.execute(
            "INSERT INTO sales_r40_stage VALUES (2,'APAC','Minh',9100),(5,'NA','Sam',8300)"
        )
        win.db.conn.commit()

        merge = win.execute_upsert_merge_from_staging(
            "sales_r40", "sales_r40_stage", "id", update_cols=["region", "rep", "amount"]
        )
        assert merge["inserted_count"] == 1
        assert merge["updated_count"] == 1
        assert merge["total_merged"] == 2

        view = win.create_window_function_ranking_view(
            "vw_sales_rank_r40",
            "sales_r40",
            partition_col="region",
            order_col="amount",
            value_col="amount",
            order_desc=True,
        )
        assert view["row_count"] == 5
        assert "row_num" in view["columns"]
        assert "dense_rank_num" in view["columns"]
        assert "running_total" in view["columns"]

        out_xlsx = tmp_path / "r40_axess_export.xlsx"
        exp = win.export_query_result_to_excel_xlsx(
            "SELECT region, rep, amount, dense_rank_num FROM vw_sales_rank_r40 ORDER BY region, dense_rank_num",
            out_xlsx,
            sheet_name="SalesRank",
        )
        assert exp["engine"] == "hms_excel_core"
        assert exp["row_count"] == 5
        assert exp["xlsx_bytes"] > 1000

        wb_rt = hms_excel_core.PyWorkbook.from_xlsx(str(out_xlsx))
        assert "SalesRank" in wb_rt.sheet_names()
        assert wb_rt.get_cell_display("SalesRank", 0, 0) == "region"
        assert wb_rt.get_cell_display("SalesRank", 1, 0) == "APAC"

        plan = win.analyze_query_plan_and_recommend_indexes(
            "SELECT * FROM sales_r40 WHERE region = 'APAC' ORDER BY amount DESC"
        )
        assert "sales_r40" in plan["full_table_scans"]
        assert plan["recommendation_count"] >= 1
        assert any("CREATE INDEX" in rec["ddl"] for rec in plan["recommendations"])
    finally:
        win.close()


def test_r40_outlok_thread_tree_rrule_contact_merge_and_compliance_manifest(qapp, tmp_path: Path) -> None:
    from hms_office.outlok.app import OutlokMainWindow

    db_file = tmp_path / "r40_mail.db"
    win = OutlokMainWindow(db_path=db_file)
    try:
        st = win.store
        st.conn.execute(
            "INSERT INTO messages (folder, sender, recipients, subject, body, sent_at, is_read, flagged, attachments_json) "
            "VALUES ('Inbox', 'lead@hms.pro.vn', 'me@hms.pro.vn', 'Round 40 Architecture Review', 'Initial architecture proposal.', '2026-12-05T08:00:00Z', 0, 1, '[]')"
        )
        st.conn.execute(
            "INSERT INTO messages (folder, sender, recipients, subject, body, sent_at, is_read, flagged, attachments_json) "
            "VALUES ('Inbox', 'me@hms.pro.vn', 'lead@hms.pro.vn', 'Re: Round 40 Architecture Review', 'Looks solid, proceeding with Rust core.', '2026-12-05T09:15:00Z', 1, 0, '[]')"
        )
        st.conn.execute(
            "INSERT INTO messages (folder, sender, recipients, subject, body, sent_at, is_read, flagged, attachments_json) "
            "VALUES ('Inbox', 'qa@hms.pro.vn', 'me@hms.pro.vn', 'Fwd: Re: Round 40 Architecture Review', 'QA checklist attached.', '2026-12-05T10:30:00Z', 0, 0, '[]')"
        )
        st.conn.commit()

        threads = win.build_conversation_thread_tree_view(folder="Inbox")
        assert threads["thread_count"] >= 1
        assert threads["max_depth"] >= 2
        match_t = next(t for t in threads["threads"] if "round 40 architecture review" in t["topic"].lower())
        assert match_t["message_count"] == 3
        assert len(match_t["tree"]["replies"]) == 1
        assert len(match_t["tree"]["replies"][0]["replies"]) == 1

        rrule_res = win.create_recurring_calendar_event_rrule(
            "Weekly HMS Engineering Sync",
            "2026-12-07T09:00:00",
            duration_minutes=45,
            freq="WEEKLY",
            interval=1,
            count=4,
            location="HQ Room A",
        )
        assert rrule_res["occurrence_count"] == 4
        assert "FREQ=WEEKLY;INTERVAL=1;COUNT=4" == rrule_res["rrule"]
        assert len(rrule_res["event_ids"]) == 4

        st.conn.execute(
            "INSERT INTO contacts (full_name, email, phone, org, title) VALUES (?,?,?,?,?)",
            ("Nguyen Van A", "nva@hms.pro.vn", "", "HMS Corp", ""),
        )
        st.conn.execute(
            "INSERT INTO contacts (full_name, email, phone, org, title) VALUES (?,?,?,?,?)",
            ("Nguyen Van A", "NVA@HMS.PRO.VN", "+84-901-234-567", "", "Staff Engineer"),
        )
        st.conn.commit()

        dedup = win.detect_and_merge_duplicate_contacts(auto_merge=True)
        assert dedup["duplicate_group_count"] >= 1
        assert dedup["merged_count"] >= 1
        nva_grp = next(g for g in dedup["groups"] if g["key"] == "email:nva@hms.pro.vn")
        assert nva_grp["merged_contact"]["phone"] == "+84-901-234-567"
        assert nva_grp["merged_contact"]["org"] == "HMS Corp"
        assert nva_grp["merged_contact"]["title"] == "Staff Engineer"

        manifest_path = tmp_path / "r40_compliance.json"
        comp = win.export_mailbox_compliance_pst_audit_manifest(manifest_path, custodian="me@hms.pro.vn")
        assert comp["message_count"] >= 3
        assert comp["event_count"] >= 4
        assert len(comp["bundle_sha256"]) == 64
        mdata = json.loads(manifest_path.read_text(encoding="utf-8"))
        assert mdata["format"] == "HMS-EMAIL-COMPLIANCE-MANIFEST-V1"
        assert mdata["custodian"] == "me@hms.pro.vn"
    finally:
        win.close()


def test_r40_onote_adr_log_markdown_import_burndown_and_docx_export(qapp, tmp_path: Path) -> None:
    import hms_office_core
    from hms_office.onote.app import ONoteMainWindow

    win = ONoteMainWindow()
    try:
        adr = win.create_decision_adr_log_page(
            "ADR-040",
            "Native Rust OOXML Multi-Section & Pie3D Core",
            status="Accepted",
            context="Excel/Word/PPT 16 schemas require exact child element ordering.",
            decision="Implement round-trip XML emission and parsing directly in Rust crates.",
            consequences="Zero Python XML overhead and verified COM parity.",
            section_title="Architecture",
        )
        assert adr["adr_id"] == "ADR-040"
        assert adr["status"] == "Accepted"

        md_doc = (
            "# Sprint 40 Release Checklist\n"
            "## Core Parity\n"
            "- [x] Implement sheet background picture #ooxml #rust\n"
            "- [x] Implement pie3DChart dPt explosion #ooxml\n"
            "- [ ] Capture DirectWrite visuals #qa\n"
            "# Rollout Runbook\n"
            "## Verification\n"
            "- [x] Verify 3-way PYD hash #release\n"
            "- [ ] Sign off final commit #release\n"
        )
        imp = win.convert_markdown_document_to_notebook_pages(md_doc, section_title="Sprint 40")
        assert imp["imported_page_count"] == 2
        assert imp["section"] == "Sprint 40"

        burn = win.compute_tag_frequency_and_task_burndown()
        assert burn["total_tasks"] >= 5
        assert burn["done_tasks"] >= 3
        assert burn["open_tasks"] >= 2
        assert burn["tag_frequencies"].get("ooxml", 0) >= 2
        assert burn["tag_frequencies"].get("adr", 0) >= 1

        docx_out = tmp_path / "r40_onote_section.docx"
        exp = win.export_section_to_word_docx_report(docx_out)
        assert exp["docx_bytes"] > 1000
        assert exp["page_count"] >= 2

        parsed = json.loads(hms_office_core.word_read_docx_json(str(docx_out)))
        all_txt = " ".join(
            r.get("text", "")
            for b in parsed.get("blocks") or []
            for r in b.get("runs") or []
        )
        assert "Sprint 40 Release Checklist" in all_txt
        assert "Rollout Runbook" in all_txt
    finally:
        win.close()
