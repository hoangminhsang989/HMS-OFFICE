"""Round 24 REA-driven Office 16 & Acrobat Pro parity tests across HMS-ECELL and all 7 HMS-ESUITE apps."""

from __future__ import annotations

import json
import zipfile
from pathlib import Path

import fitz
import hms_office_core
import pytest

from hms_office.axess.app import AxessMainWindow
from hms_office.epdf.app import EPdfMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def test_r24_ecell_fresh_xlsx_docprops_and_theme1(tmp_path: Path) -> None:
    import hms_excel_core

    wb = hms_excel_core.PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "Quarter")
    wb.set_cell_input("Sheet1", 0, 1, "Revenue")
    wb.set_cell_input("Sheet1", 1, 0, "Q1")
    wb.set_cell_input("Sheet1", 1, 1, "1500")
    wb.add_sheet("Summary")
    wb.set_cell_input("Summary", 0, 0, "=Sheet1!B2*2")
    out_xlsx = tmp_path / "r24_fresh.xlsx"
    wb.save_xlsx(str(out_xlsx))

    with zipfile.ZipFile(out_xlsx, "r") as zf:
        names = set(zf.namelist())
        assert "docProps/core.xml" in names
        assert "docProps/app.xml" in names
        assert "xl/theme/theme1.xml" in names
        core = zf.read("docProps/core.xml").decode("utf-8")
        app_xml = zf.read("docProps/app.xml").decode("utf-8")
        theme_xml = zf.read("xl/theme/theme1.xml").decode("utf-8")
        root_rels = zf.read("_rels/.rels").decode("utf-8")
        wb_rels = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        ct_xml = zf.read("[Content_Types].xml").decode("utf-8")

    assert "<dc:creator>HMS-ECELL</dc:creator>" in core
    assert "<Application>HMS-ECELL</Application>" in app_xml
    assert "<vt:lpstr>Sheet1</vt:lpstr>" in app_xml
    assert "<vt:lpstr>Summary</vt:lpstr>" in app_xml
    assert '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' in theme_xml
    assert "docProps/core.xml" in root_rels and "docProps/app.xml" in root_rels
    assert "theme/theme1.xml" in wb_rels
    assert "/docProps/core.xml" in ct_xml and "/xl/theme/theme1.xml" in ct_xml


def test_r24_epdf_split_bookmarks_size_autocrop_and_transitions(qapp, tmp_path: Path) -> None:
    src = tmp_path / "book.pdf"
    doc = fitz.open()
    for idx in range(4):
        pg = doc.new_page(width=595, height=842)
        pg.draw_rect((120, 180, 470, 360), color=(0.1, 0.3, 0.7), width=1.5)
        pg.insert_text((140, 240), f"Chapter Content Page {idx + 1} - HMS EPDF", fontsize=12)
        pg.insert_text((140, 270), "Auto-crop white margins test payload", fontsize=11)
    doc.set_toc([[1, "Chapter 1 Intro", 1], [1, "Chapter 2 Design", 3]])
    doc.save(str(src))
    doc.close()

    w = EPdfMainWindow()
    try:
        w.open_path(src)
        # 1. Split by top-level bookmarks
        bm_parts = w.split_by_bookmarks(tmp_path / "by_bm")
        assert len(bm_parts) == 2
        assert bm_parts[0]["start_page"] == 1 and bm_parts[0]["end_page"] == 2
        assert bm_parts[1]["start_page"] == 3 and bm_parts[1]["end_page"] == 4
        assert Path(bm_parts[0]["path"]).is_file() and Path(bm_parts[1]["path"]).is_file()

        # 2. Split by max size KB (tiny cap forces multi-part chunks)
        sz_parts = w.split_by_max_size_kb(tmp_path / "by_size", max_kb=5.0)
        assert len(sz_parts) >= 1
        assert sum(p["page_count"] for p in sz_parts) == 4

        # 3. Auto-crop white margins shrinks cropbox tightly around ink
        cropped = w.auto_crop_white_margins(padding_pt=12.0)
        assert len(cropped) == 4
        assert cropped[0]["new_rect"][2] - cropped[0]["new_rect"][0] < 450.0
        assert cropped[0]["new_rect"][3] - cropped[0]["new_rect"][1] < 300.0

        # 4. ISO 32000-1 /Trans page transitions survive save & reload
        tr_res = w.set_page_transition("Dissolve", duration_sec=1.2, advance_sec=5.0)
        assert tr_res["style"] == "Dissolve"
        out_pdf = tmp_path / "with_trans.pdf"
        w.save_document(out_pdf)
        w.open_path(out_pdf)
        tr_read = w.get_page_transitions()
        assert len(tr_read) == 4
        assert all(t["style"] == "Dissolve" and abs(t["duration_sec"] - 1.2) < 0.05 and abs(t["advance_sec"] - 5.0) < 0.05 for t in tr_read)
    finally:
        w.close()


def test_r24_werd_content_controls_kerning_layout_flags_and_cell_spacing(qapp, tmp_path: Path) -> None:
    w = WerdMainWindow()
    try:
        w.editor.clear()
        cur = w.editor.textCursor()
        cur.insertText("Styled Typographic Paragraph")
        w.editor.setTextCursor(cur)
        assert w.set_run_kerning(12.0) == 24
        flags = w.set_paragraph_layout_flags(suppress_line_numbers=True, suppress_auto_hyphens=True, mirror_indents=True)
        assert flags == {"suppress_line_numbers": True, "suppress_auto_hyphens": True, "mirror_indents": True}

        w.insert_content_control("text", "Customer Name", "cust_name", "HMS Corp")
        w.insert_content_control("dropdown", "Status", "doc_status", "Approved", items=["Draft", "Review", "Approved"])
        w.insert_content_control("date", "Sign Date", "sign_date", "2026-12-05", date_format="yyyy-MM-dd")
        ccs = w.list_content_controls()
        assert len(ccs) == 3
        assert [c["kind"] for c in ccs] == ["text", "dropdown", "date"]

        cur = w.editor.textCursor()
        cur.movePosition(cur.MoveOperation.End)
        cur.insertBlock()
        tbl = cur.insertTable(2, 2)
        tbl.cellAt(0, 0).firstCursorPosition().insertText("K")
        tbl.cellAt(0, 1).firstCursorPosition().insertText("V")
        w.editor.setTextCursor(tbl.cellAt(0, 0).firstCursorPosition())
        assert w.set_table_cell_spacing(3.0) == 30

        docx_p = tmp_path / "r24_word.docx"
        w.on_save_file(docx_p)
        with zipfile.ZipFile(docx_p, "r") as zf:
            dxml = zf.read("word/document.xml").decode("utf-8")
        assert '<w:kern w:val="24"/>' in dxml
        assert "<w:suppressLineNumbers/>" in dxml
        assert "<w:suppressAutoHyphens/>" in dxml
        assert "<w:mirrorIndents/>" in dxml
        assert "<w:dropDownList>" in dxml and "<w:date w:fullDate=" in dxml
        assert '<w:tblCellSpacing w:w="30" w:type="dxa"/>' in dxml

        # Round-trip reload into a fresh window
        w2 = WerdMainWindow()
        try:
            w2.on_load_file(docx_p)
            ccs2 = w2.list_content_controls()
            assert len(ccs2) == 3
            assert ccs2[1]["items"] == ["Draft", "Review", "Approved"]
            assert ccs2[2]["date_format"] == "yyyy-MM-dd"
            model2 = w2.to_document_model()
            p0 = next(b for b in model2["blocks"] if b["kind"] == "paragraph" and not b.get("sdt_kind"))
            assert p0["suppress_line_numbers"] is True
            assert p0["suppress_auto_hyphens"] is True
            assert p0["mirror_indents"] is True
            assert p0["runs"][0]["kern_half_pt"] == 24
            t0 = next(b for b in model2["blocks"] if b["kind"] == "table")
            assert t0["cell_spacing_twips"] == 30
        finally:
            w2.close()
    finally:
        w.close()


def test_r24_ppoint_bevel_autofit_vertical_and_chart_analytics(qapp, tmp_path: Path) -> None:
    p = PPointMainWindow()
    try:
        sl = p._cur_slide()
        sl["elements"] = []
        el = {
            "id": "b1",
            "kind": "roundRect",
            "x_pt": 40.0,
            "y_pt": 60.0,
            "w_pt": 150.0,
            "h_pt": 320.0,
            "text": "VERTICAL BEVEL",
            "fill_color": "#185ABD",
            "text_color": "#FFFFFF",
        }
        sl["elements"].append(el)
        p._selected_el = el
        bev = p.set_shape_3d_bevel("relaxedInset", 6.0, 3.0)
        assert bev["bevel_preset"] == "relaxedInset"
        tv = p.set_text_autofit_and_vertical(autofit="shrink", vertical="vert270")
        assert tv == {"text_autofit": "shrink", "text_vertical": "vert270"}

        cht = p.insert_chart(
            chart_type="bar",
            title="Trend Chart",
            categories=["Q1", "Q2", "Q3", "Q4"],
            series=[{"name": "Sales", "values": [100.0, 140.0, 180.0, 230.0], "color": "#185ABD"}],
            x_pt=220.0,
            y_pt=60.0,
            w_pt=640.0,
            h_pt=380.0,
        )
        ca = p.set_chart_analytics(trendline_type="linear", show_data_table=True, minor_gridlines=True, element=cht)
        assert ca == {"trendline_type": "linear", "show_data_table": True, "minor_gridlines": True}

        pptx_p = tmp_path / "r24_deck.pptx"
        p.on_save_file(pptx_p)
        with zipfile.ZipFile(pptx_p, "r") as zf:
            sxml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            cxml = zf.read("ppt/charts/chart1.xml").decode("utf-8")
        assert "<a:scene3d>" in sxml and 'prst="relaxedInset"' in sxml
        assert 'vert="vert270"' in sxml and "<a:normAutofit/>" in sxml
        assert '<c:trendlineType val="linear"/>' in cxml
        assert "<c:dTable>" in cxml
        assert "<c:minorGridlines/>" in cxml

        p2 = PPointMainWindow()
        try:
            p2.on_load_file(pptx_p)
            els2 = p2._cur_slide()["elements"]
            sh2 = next(e for e in els2 if e["kind"] == "roundRect")
            ch2 = next(e for e in els2 if e["kind"] == "chart")
            assert sh2["bevel_preset"] == "relaxedInset"
            assert sh2["text_autofit"] == "shrink"
            assert sh2["text_vertical"] == "vert270"
            assert ch2["chart"]["trendline_type"] == "linear"
            assert ch2["chart"]["show_data_table"] is True
            assert ch2["chart"]["minor_gridlines"] is True
        finally:
            p2.close()
    finally:
        p.close()


def test_r24_publi_facing_pages_spot_swatches_and_cross_page_reflow(qapp, tmp_path: Path) -> None:
    pub = PubliMainWindow()
    try:
        fp = pub.set_facing_pages(True, inside_margin_mm=24.0, outside_margin_mm=12.0)
        assert fp["facing_pages"] is True and fp["inside_margin_mm"] == 24.0
        pub.add_spot_swatch("Brand Teal", "#077568", "PANTONE 3292 C")
        assert len(pub.list_spot_swatches()) == 1

        # Build 2 pages with linked text frames across pages
        pub._pub_doc["pages"] = [
            {
                "id": "p1",
                "name": "Page 1",
                "bg_color": "#FFFFFF",
                "frames": [
                    {
                        "id": "f_a",
                        "kind": "text",
                        "x_mm": 24.0,
                        "y_mm": 20.0,
                        "w_mm": 60.0,
                        "h_mm": 18.0,
                        "font_size_pt": 12.0,
                        "text": " ".join(f"Word{i}" for i in range(1, 55)),
                        "fill_color": "#077568",
                        "linked_next_id": "f_b",
                    }
                ],
            },
            {
                "id": "p2",
                "name": "Page 2",
                "bg_color": "#FFFFFF",
                "frames": [
                    {
                        "id": "f_b",
                        "kind": "text",
                        "x_mm": 12.0,
                        "y_mm": 20.0,
                        "w_mm": 120.0,
                        "h_mm": 80.0,
                        "font_size_pt": 12.0,
                        "text": "",
                        "fill_color": "#077568",
                    }
                ],
            },
        ]
        reflow = pub.reflow_linked_text_chain("f_a")
        assert len(reflow) == 2
        assert reflow[0]["page_idx"] == 0 and reflow[1]["page_idx"] == 1
        assert reflow[1]["placed_chars"] > 20

        # Global spot swatch recolor
        recolored = pub.recolor_by_swatch("#077568", "#1D4ED8")
        assert recolored == 2
        assert pub.list_spot_swatches()[0]["hex"] == "#1D4ED8"

        # Verify Rust SVG emits mirrored recto/verso facing margins & .hpub round-trip
        doc_json = json.dumps(pub._pub_doc, ensure_ascii=False)
        svg0 = hms_office_core.publi_page_svg(doc_json, 0)
        svg1 = hms_office_core.publi_page_svg(doc_json, 1)
        assert 'data-facing-page="recto"' in svg0
        assert 'data-facing-page="verso"' in svg1

        hpub_p = tmp_path / "r24_pub.hpub"
        pub.on_save_file(hpub_p)
        pub2 = PubliMainWindow()
        try:
            pub2.on_load_file(hpub_p)
            assert pub2._pub_doc["facing_pages"] is True
            assert pub2.list_spot_swatches()[0]["spot_code"] == "PANTONE 3292 C"
        finally:
            pub2.close()
    finally:
        pub.close()


def test_r24_axess_parameterized_query_normalizer_and_split_db(qapp, tmp_path: Path) -> None:
    ax = AxessMainWindow()
    try:
        ax.db.execute_sql("DROP TABLE IF EXISTS SalesR24")
        ax.db.execute_sql(
            "CREATE TABLE SalesR24 (id INTEGER PRIMARY KEY AUTOINCREMENT, Region TEXT, Rep TEXT, Amount REAL)"
        )
        for reg, rep, amt in (
            ("North", "An", 100.0),
            ("North", "Binh", 250.0),
            ("South", "An", 180.0),
            ("North", "An", 320.0),
            ("South", "Binh", 90.0),
        ):
            ax.db.conn.execute("INSERT INTO SalesR24(Region, Rep, Amount) VALUES (?,?,?)", (reg, rep, amt))
        ax.db.conn.commit()

        # 1. Access 16 Parameterized Query [TargetRegion] & [MinAmt]
        q_sql = "SELECT Region, Rep, Amount FROM SalesR24 WHERE Region = [TargetRegion] AND Amount >= [MinAmt] ORDER BY Amount"
        params = ax.extract_query_parameters(q_sql)
        assert params == ["TargetRegion", "MinAmt"]
        hdrs, rows = ax.execute_parameterized_query(q_sql, {"TargetRegion": "North", "MinAmt": 200.0})
        assert hdrs == ["Region", "Rep", "Amount"]
        assert len(rows) == 2 and rows[0][2] == 250.0 and rows[1][2] == 320.0

        # 2. Table Analyzer + Normalize Extract Lookup Table
        analysis = ax.analyze_table_normalization("SalesR24")
        assert analysis["already_normalized"] is False
        assert any("Region" in r["columns"] for r in analysis["recommended_extractions"])
        norm = ax.normalize_extract_lookup_table("SalesR24", ["Region"], "Regions_Lkp", "region_id")
        assert norm["lookup_rows"] == 2 and norm["updated_rows"] == 5

        # 3. Split Frontend / Backend Database + ATTACH linked tables
        be_path = tmp_path / "sales_backend.hdb"
        split = ax.split_database_frontend_backend(be_path, alias="be_sales")
        assert Path(split["backend_path"]).is_file()
        assert "SalesR24" in split["exported_tables"]
        linked = ax.list_linked_tables()
        assert any(t["alias"] == "be_sales" and t["table_name"] == "SalesR24" and t["row_count"] == 5 for t in linked)
    finally:
        ax.close()


def test_r24_outlok_oof_policy_read_receipts_and_followup_reminders(qapp, tmp_path: Path) -> None:
    ol = OutlokMainWindow(db_path=tmp_path / "r24_mail.db")
    try:
        # 1. OOF Policy with time window, internal vs external template, anti-loop once-per-sender
        pol = ol.set_oof_policy(
            True,
            "Internal OOF: contact backup@hms.local",
            "External OOF: returning Monday",
            start_iso="2026-12-01T00:00",
            end_iso="2026-12-10T23:59",
            internal_domain="hms.local",
        )
        assert pol["enabled"] is True
        r_before = ol.evaluate_oof_for_incoming("colleague@hms.local", now_iso="2026-11-28T09:00")
        assert r_before["should_reply"] is False and r_before["reason"] == "before_window"

        r_int1 = ol.evaluate_oof_for_incoming("Colleague <colleague@hms.local>", now_iso="2026-12-05T10:00")
        assert r_int1["should_reply"] is True and r_int1["audience"] == "internal"
        assert "backup@hms.local" in r_int1["reply_body"]

        r_int2 = ol.evaluate_oof_for_incoming("colleague@hms.local", now_iso="2026-12-05T11:00")
        assert r_int2["should_reply"] is False and r_int2["reason"] == "already_replied"

        r_ext = ol.evaluate_oof_for_incoming("client@partner.com", now_iso="2026-12-05T12:00")
        assert r_ext["should_reply"] is True and r_ext["audience"] == "external"
        assert "Monday" in r_ext["reply_body"]

        r_bot = ol.evaluate_oof_for_incoming("no-reply@alerts.com", now_iso="2026-12-05T12:05")
        assert r_bot["should_reply"] is False and r_bot["reason"] == "automated_sender"

        # 2. RFC 3798 Read Receipts
        mid = ol.store.add_message(
            folder="Sent",
            subject="Contract Proposal",
            sender="me@hms.local",
            recipients="client@partner.com",
            body="Please review.",
        )
        assert ol.request_read_receipt(mid) is True
        st1 = ol.list_read_receipt_status()
        assert any(r["id"] == mid and r["status"] == "Pending" for r in st1)
        assert ol.record_read_receipt(mid, "2026-12-05T14:30:00") is True
        st2 = ol.list_read_receipt_status()
        assert any(r["id"] == mid and r["status"] == "Read" and r["read_at"] == "2026-12-05T14:30:00" for r in st2)

        # 3. Follow-Up Reminders + Snooze + Dismiss
        ol.set_followup_reminder(mid, "2026-12-05T15:00", note="Call client")
        due1 = ol.list_due_reminders("2026-12-05T15:05")
        assert any(d["msg_id"] == mid and d["note"] == "Call client" for d in due1)
        nxt_ts = ol.snooze_followup_reminder(mid, minutes=60)
        assert nxt_ts == "2026-12-05T16:00"
        assert not any(d["msg_id"] == mid for d in ol.list_due_reminders("2026-12-05T15:30"))
        assert ol.dismiss_followup_reminder(mid) is True
        assert not any(d["msg_id"] == mid for d in ol.list_due_reminders("2026-12-05T17:00"))
    finally:
        ol.close()


def test_r24_onote_templates_author_recent_edits_and_obsidian_markdown(qapp, tmp_path: Path) -> None:
    nb = ONoteMainWindow()
    try:
        # 1. Custom Page Template + Section Default Template + .hnote round-trip
        nb._cur_page()["title"] = "Sprint Kickoff"
        nb._cur_page()["bg_color"] = "#FEF9C3"
        nb._cur_page()["rule_lines"] = "college"
        nb._cur_page()["tags_meta"] = ["sprint", "r24"]
        nb.set_page_author("Alice Nguyen", "2026-12-05T09:30:00")
        tpl = nb.save_custom_page_template("Sprint Template", "Standard agile sprint note")
        assert tpl["name"] == "Sprint Template"
        assert nb.set_section_default_template(tpl["id"]) == tpl["id"]
        created_pg = nb.apply_custom_page_template(tpl["id"], title="Sprint 24 Notes")
        assert created_pg["bg_color"] == "#FEF9C3" and created_pg["rule_lines"] == "college"
        nb.set_page_author("Bob Tran", "2026-11-10T08:00:00")

        # 2. Find by Author & Recent Edits
        alice_hits = nb.list_pages_by_author("alice")
        assert len(alice_hits) == 1 and alice_hits[0]["title"] == "Sprint Kickoff"
        recent = nb.get_recent_edits(days=7, now_iso="2026-12-05T12:00:00")
        assert any(r["title"] == "Sprint Kickoff" for r in recent)
        assert not any(r["title"] == "Sprint 24 Notes" for r in recent)

        # 3. Obsidian Markdown with YAML Frontmatter Export & Import
        nb._page_idx = 0
        md_path = tmp_path / "obsidian_note.md"
        md_txt = nb.export_page_markdown_frontmatter(md_path)
        assert md_txt.startswith("---\n")
        assert 'title: "Sprint Kickoff"' in md_txt
        assert 'author: "Alice Nguyen"' in md_txt
        assert "tags: [sprint, r24]" in md_txt

        imp = nb.import_obsidian_markdown(md_path)
        assert imp["title"] == "Sprint Kickoff"
        assert imp["author"] == "Alice Nguyen"
        assert imp["tags_meta"] == ["sprint", "r24"]

        # Verify .hnote persistence of custom templates & author/modified_at
        hnote_p = tmp_path / "r24_nb.hnote"
        nb.on_save_file(hnote_p)
        nb2 = ONoteMainWindow()
        try:
            nb2.on_load_file(hnote_p)
            assert len(nb2.list_custom_page_templates()) == 1
            assert nb2._cur_section().get("default_template_id") == tpl["id"]
            assert len(nb2.list_pages_by_author("Alice Nguyen")) >= 1
        finally:
            nb2.close()
    finally:
        nb.close()
