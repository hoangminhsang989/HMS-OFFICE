"""Round 27 REA Office 16 & Pro Suite Parity Test Suite (all 8 HMS apps)."""
from __future__ import annotations

import zipfile
from pathlib import Path

import fitz
import pytest
from PySide6.QtGui import QTextCursor

from hms_office.axess.app import AxessMainWindow
from hms_office.epdf.app import EPdfMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def test_r27_ecell_outline_symbols_active_selection_and_draft_errors(tmp_path: Path) -> None:
    import hms_excel_core

    xlsx = tmp_path / "r27_ecell.xlsx"
    wb = hms_excel_core.PyWorkbook()
    wb.rename_sheet("Sheet1", "R27Truth")
    wb.set_cell_input("R27Truth", 0, 0, "Header")
    wb.set_cell_input("R27Truth", 4, 2, "123.45")
    wb.set_sheet_view_options(
        "R27Truth",
        show_headings=False,
        show_outline_symbols=False,
        active_cell="C5",
        selection_sqref="C5:E8",
    )
    wb.set_page_setup("R27Truth", {"draft": True, "print_errors": "dash"})
    wb.save_xlsx(str(xlsx))

    with zipfile.ZipFile(xlsx) as zf:
        s1 = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
    assert '<outlinePr showOutlineSymbols="0"/>' in s1
    assert 'showRowColHeaders="0"' in s1
    assert 'showOutlineSymbols="0"' in s1
    assert '<selection activeCell="C5" sqref="C5:E8"/>' in s1
    assert 'draft="1"' in s1
    assert 'errors="dash"' in s1

    wb2 = hms_excel_core.PyWorkbook.from_xlsx(str(xlsx))
    opts = wb2.get_sheet_view_options("R27Truth")
    assert opts["show_headings"] is False
    assert opts["show_outline_symbols"] is False
    assert opts["active_cell"] == "C5"
    assert opts["selection_sqref"] == "C5:E8"
    ps = wb2.get_page_setup("R27Truth")
    assert ps["draft"] is True
    assert ps["print_errors"] == "dash"


def test_r27_werd_comments_ids_extensible_snap_grid_fixed_table_and_textbox(qtbot, tmp_path: Path) -> None:
    docx = tmp_path / "r27_werd.docx"
    w = WerdMainWindow()
    qtbot.addWidget(w)
    try:
        w.editor.clear()
        cur = w.editor.textCursor()
        cur.insertText("Paragraph without line grid snap")
        w.editor.setTextCursor(cur)
        assert w.set_paragraph_disable_grid_snap(True) is True

        c0 = w.add_threaded_comment("Root comment with durableId", author="HMS Lead", block_index=0)
        c1 = w.add_threaded_comment("Reply comment", author="HMS QA", parent_comment_id=c0["id"])
        w.resolve_comment_thread(c0["id"], done=True)
        assert c0["durable_id"] and c1["durable_id"]

        tb = w.insert_floating_textbox(
            "HMS-EDOC Floating Callout Box",
            x_pt=72.0,
            y_pt=180.0,
            w_pt=220.0,
            h_pt=72.0,
            fill_color="#EFF6FF",
            border_color="#185ABD",
            name="Callout Box 1",
            block_index=0,
        )
        assert tb["text"] == "HMS-EDOC Floating Callout Box"

        cur = w.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        cur.insertBlock()
        tbl = cur.insertTable(2, 2)
        tbl.cellAt(0, 0).firstCursorPosition().insertText("Col A")
        tbl.cellAt(0, 1).firstCursorPosition().insertText("Col B")
        tbl.cellAt(1, 0).firstCursorPosition().insertText("Val 1")
        tbl.cellAt(1, 1).firstCursorPosition().insertText("Val 2")
        w.editor.setTextCursor(tbl.cellAt(0, 0).firstCursorPosition())
        assert w.set_table_layout_fixed(True) is True
        w.on_save_file(docx)
    finally:
        w.set_dirty(False)

    with zipfile.ZipFile(docx) as zf:
        names = set(zf.namelist())
        assert "word/commentsIds.xml" in names
        assert "word/commentsExtensible.xml" in names
        cids = zf.read("word/commentsIds.xml").decode("utf-8")
        cext = zf.read("word/commentsExtensible.xml").decode("utf-8")
        dxml = zf.read("word/document.xml").decode("utf-8")
        assert c0["durable_id"] in cids
        assert c0["durable_id"] in cext
        assert '<w:snapToGrid w:val="0"/>' in dxml
        assert '<w:tblLayout w:type="fixed"/>' in dxml
        assert "wps:wsp" in dxml and "HMS-EDOC Floating Callout Box" in dxml

    w2 = WerdMainWindow()
    qtbot.addWidget(w2)
    try:
        w2.on_load_file(docx)
        tbs = w2.list_floating_textboxes()
        assert len(tbs) == 1
        assert tbs[0]["text"] == "HMS-EDOC Floating Callout Box"
        model2 = w2.to_document_model()
        assert model2["blocks"][0]["disable_grid_snap"] is True
        tbl_blks = [b for b in model2["blocks"] if b.get("kind") == "table"]
        assert len(tbl_blks) == 1 and tbl_blks[0]["layout_fixed"] is True
        assert model2["comments"][0]["durable_id"] == c0["durable_id"]
    finally:
        w2.set_dirty(False)


def test_r27_ppoint_companion_chart_parts_custom_props_log_reverse_and_error_bars(qtbot, tmp_path: Path) -> None:
    pptx = tmp_path / "r27_ppt.pptx"
    w = PPointMainWindow()
    qtbot.addWidget(w)
    try:
        w.on_new_template("blank")
        w.set_custom_document_property("Department", "HMS Engineering")
        w.set_custom_document_property("Revision", 27)
        el = {
            "id": "ch1",
            "kind": "chart",
            "x_pt": 40.0,
            "y_pt": 40.0,
            "w_pt": 520.0,
            "h_pt": 320.0,
            "chart": {
                "chart_type": "line",
                "title": "Log Signal Response",
                "categories": ["T1", "T2", "T3", "T4"],
                "series": [{"name": "Signal", "values": [10.0, 100.0, 1000.0, 10000.0], "color": "#185ABD"}],
            },
        }
        w._deck["slides"][0]["elements"] = [el]
        sci = w.set_chart_scientific_options(val_log_base=10.0, val_reverse_order=True, disp_blanks_as="span", element=el)
        err = w.set_chart_error_bars("both", err_bar_val_type="percentage", err_bar_val=10.0, element=el)
        assert sci == {"val_log_base": 10.0, "val_reverse_order": True, "disp_blanks_as": "span"}
        assert err == {"err_bar_type": "both", "err_bar_val_type": "percentage", "err_bar_val": 10.0}
        w.on_save_file(pptx)
    finally:
        w.set_dirty(False)

    with zipfile.ZipFile(pptx) as zf:
        names = set(zf.namelist())
        assert "docProps/custom.xml" in names
        assert "ppt/charts/style1.xml" in names
        assert "ppt/charts/colors1.xml" in names
        ch_xml = zf.read("ppt/charts/chart1.xml").decode("utf-8")
        assert '<c:logBase val="10"/>' in ch_xml
        assert '<c:orientation val="maxMin"/>' in ch_xml
        assert '<c:dispBlanksAs val="span"/>' in ch_xml
        assert '<c:errBarType val="both"/>' in ch_xml
        assert '<c:errValType val="percentage"/>' in ch_xml

    w2 = PPointMainWindow()
    qtbot.addWidget(w2)
    try:
        w2.on_load_file(pptx)
        cprops = w2.get_custom_document_properties()
        assert cprops["Department"] == "HMS Engineering"
        assert cprops["Revision"] == "27"
        ch2 = w2._deck["slides"][0]["elements"][0]["chart"]
        assert ch2["val_log_base"] == 10.0
        assert ch2["val_reverse_order"] is True
        assert ch2["disp_blanks_as"] == "span"
        assert ch2["err_bar_type"] == "both"
        assert ch2["err_bar_val_type"] == "percentage"
        assert abs(ch2["err_bar_val"] - 10.0) < 1e-6
    finally:
        w2.set_dirty(False)


def test_r27_epdf_booklet_prepress_links_and_fonts(qtbot, tmp_path: Path) -> None:
    w = EPdfMainWindow()
    qtbot.addWidget(w)
    try:
        w.engine.new_blank("HMS-EPDF R27 Page 1", ["Commercial print & link audit"])
        for i in range(2, 6):
            np = w.engine._doc.new_page()
            np.insert_text(fitz.Point(72, 72), f"HMS-EPDF R27 Page {i}", fontsize=14)
        # Add valid HTTP URI link + invalid-scheme URI link + valid GoTo link on page 0
        p0 = w.engine._doc[0]
        p0.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(72, 120, 260, 140), "uri": "http://legacy.hms.local/docs/r27"})
        p0.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(72, 150, 260, 170), "uri": "ftp://legacy.hms.local/bad-scheme"})
        p0.insert_link({"kind": fitz.LINK_GOTO, "from": fitz.Rect(72, 180, 260, 200), "page": 1})

        bk_path = tmp_path / "r27_booklet.pdf"
        bk = w.export_booklet_pdf(bk_path)
        assert bk["source_pages"] == 5
        assert bk["padded_pages"] == 8
        assert bk["sheet_count"] == 4
        assert bk["imposition_order"] == [[8, 1], [2, 7], [6, 3], [4, 5]]
        with fitz.open(bk_path) as d_bk:
            assert d_bk.page_count == 4

        pp_path = tmp_path / "r27_prepress.pdf"
        pp = w.apply_prepress_boxes_and_marks(pp_path, bleed_pt=9.0, slug_pt=24.0, pages=[0])
        assert pp["pages_processed"] == 1
        with fitz.open(pp_path) as d_pp:
            pg = d_pp[0]
            assert pg.trimbox.width < pg.bleedbox.width < pg.mediabox.width

        la = w.audit_links()
        assert la["total_links"] >= 2
        assert la["broken_count"] >= 1
        rw = w.rewrite_uri_links("http://legacy.hms.local", "https://hms.pro.vn")
        assert rw["rewritten"] == 1
        la2 = w.audit_links()
        assert any(lk["uri"] == "https://hms.pro.vn/docs/r27" for lk in la2["links"])

        fa = w.audit_fonts()
        assert fa["total_fonts"] >= 1
    finally:
        w.set_dirty(False)
        w.engine.modified = False


def test_r27_publi_design_checker_autofix_toc_and_index(qtbot, tmp_path: Path) -> None:
    hpub = tmp_path / "r27_pub.hpub"
    w = PubliMainWindow()
    qtbot.addWidget(w)
    try:
        w._pub_doc["pages"] = [
            {
                "id": "p1",
                "name": "Page 1",
                "bg_color": "#FFFFFF",
                "master_page_id": "",
                "frames": [
                    {"id": "h1", "kind": "text", "x_mm": 16.0, "y_mm": 20.0, "w_mm": 160.0, "h_mm": 14.0, "text": "Chapter 1: Architecture", "font_size_pt": 18.0, "bold": True},
                    {"id": "clip1", "kind": "text", "x_mm": 2.0, "y_mm": 5.0, "w_mm": 60.0, "h_mm": 12.0, "text": "Clipped margin box", "font_size_pt": 11.0},
                    {"id": "empty1", "kind": "text", "x_mm": 16.0, "y_mm": 60.0, "w_mm": 60.0, "h_mm": 12.0, "text": "   ", "font_size_pt": 11.0},
                    {"id": "ovf1", "kind": "text", "x_mm": 16.0, "y_mm": 90.0, "w_mm": 40.0, "h_mm": 8.0, "text": "Long paragraph that overflows a tiny 8mm tall text box significantly when wrapped.", "font_size_pt": 11.0},
                    {"id": "m1", "kind": "text", "x_mm": 16.0, "y_mm": 160.0, "w_mm": 80.0, "h_mm": 14.0, "text": "Unresolved {{SKU_CODE}}", "font_size_pt": 11.0},
                ],
            },
            {
                "id": "p2",
                "name": "Page 2",
                "bg_color": "#FFFFFF",
                "master_page_id": "",
                "frames": [
                    {"id": "h2", "kind": "text", "x_mm": 16.0, "y_mm": 20.0, "w_mm": 160.0, "h_mm": 14.0, "text": "Chapter 2: Prepress", "font_size_pt": 18.0, "bold": True},
                ],
            },
        ]
        issues = w.run_design_checker()
        codes = {it["code"] for it in issues}
        assert {"outside_margin", "empty_text_frame", "text_overflow", "unresolved_merge_token"} <= codes
        for it in issues:
            if it["autofixable"]:
                assert w.autofix_design_issue(it) is True
        issues_after = w.run_design_checker()
        assert "empty_text_frame" not in {it["code"] for it in issues_after}

        assert w.set_optical_margin_alignment(True) is True
        toc = w.generate_table_of_contents(min_font_pt=14.0, target_page_idx=0, insert_frame=True)
        assert len(toc) == 2
        assert toc[0]["title"] == "Chapter 1: Architecture" and toc[0]["page_number"] == 1
        assert toc[1]["title"] == "Chapter 2: Prepress" and toc[1]["page_number"] == 2

        w.add_index_entry("Prepress", 2, subterm="Bleed Marks")
        w.add_index_entry("Architecture", 1)
        idx_pg = w.generate_index_page()
        assert idx_pg["name"] == "Index"
        w.on_save_file(hpub)
    finally:
        w.set_dirty(False)

    w2 = PubliMainWindow()
    qtbot.addWidget(w2)
    try:
        w2.on_load_file(hpub)
        assert w2._pub_doc["optical_margin_alignment"] is True
        assert len(w2._pub_doc["toc_entries"]) == 2
        assert len(w2._pub_doc["index_entries"]) == 2
    finally:
        w2.set_dirty(False)


def test_r27_axess_documenter_duplicates_unmatched_and_param_queries(qtbot, tmp_path: Path) -> None:
    w = AxessMainWindow()
    qtbot.addWidget(w)
    try:
        w.db.conn.executescript(
            """
            CREATE TABLE customers (id INTEGER PRIMARY KEY, email TEXT NOT NULL, tier TEXT NOT NULL);
            CREATE TABLE orders (id INTEGER PRIMARY KEY, customer_id INTEGER, amount REAL NOT NULL);
            INSERT INTO customers VALUES (1, 'a@hms.vn', 'Pro'), (2, 'a@hms.vn', 'Pro'), (3, 'b@hms.vn', 'Basic');
            INSERT INTO orders VALUES (10, 1, 250.0), (11, 99, 120.0);
            """
        )
        w.db.conn.commit()
        doc_md = tmp_path / "schema.md"
        doc = w.generate_database_documentation(fmt="markdown", dest=doc_md)
        assert doc["table_count"] >= 2
        assert doc_md.exists() and "customers" in doc_md.read_text(encoding="utf-8")

        dups = w.find_duplicate_records("customers", ["email"])
        assert dups["duplicate_group_count"] == 1
        assert dups["groups"][0]["count"] == 2
        assert len(dups["matching_rows"]) == 2

        unm = w.find_unmatched_records("orders", "customers", "customer_id", "id")
        assert unm["unmatched_count"] == 1
        assert unm["rows"][0]["id"] == 11

        w.save_parameter_query(
            "OrdersAbove",
            "SELECT id, amount FROM orders WHERE amount >= :min_amt ORDER BY id",
            [{"name": "min_amt", "type": "float", "default": 100.0}],
            description="Filter orders by minimum threshold",
        )
        assert len(w.list_parameter_queries()) == 1
        r_def = w.run_parameter_query("OrdersAbove")
        assert r_def["row_count"] == 2
        r_hi = w.run_parameter_query("OrdersAbove", {"min_amt": 200})
        assert r_hi["row_count"] == 1 and r_hi["rows"][0]["id"] == 10
    finally:
        w.set_dirty(False)


def test_r27_outlok_templates_quick_parts_and_mailbox_cleanup(qtbot, tmp_path: Path) -> None:
    w = OutlokMainWindow(db_path=tmp_path / "r27_mail.db")
    qtbot.addWidget(w)
    try:
        w.save_email_template(
            "ReleaseNotice",
            "HMS Release {{ver}} Ready",
            "Hi {{name}}, version {{ver}} passed all audits.",
            default_to="{{email}}",
            category="Releases",
        )
        assert len(w.list_email_templates()) == 1
        ren = w.render_email_template("ReleaseNotice", {"ver": "R27", "name": "Bro", "email": "bro@hms.pro.vn"})
        assert ren["subject"] == "HMS Release R27 Ready"
        assert ren["to"] == "bro@hms.pro.vn"
        assert "passed all audits" in ren["body"]

        w.save_quick_part("SignatureHMS", "Best regards,\nHMS Engineering", category="Signatures")
        qps = w.list_quick_parts("Signatures")
        assert len(qps) == 1 and "HMS Engineering" in qps[0]["content"]

        w.store.add_message(folder="Inbox", subject="Big Report", sender="qa@hms.vn", recipients="me@hms.vn", body="X" * 16000, sent_at="2026-12-05T08:00:00")
        w.store.add_message(folder="Trash", subject="Old Trash", sender="old@hms.vn", recipients="me@hms.vn", body="Old payload", sent_at="2025-01-10T08:00:00")
        st = w.audit_mailbox_storage()
        assert st["total_bytes"] >= 16000
        large = w.find_large_messages(min_bytes=12000)
        assert len(large) == 1 and large[0]["subject"] == "Big Report"
        purged = w.purge_old_trash(older_than_days=30, now_iso="2026-12-05T09:00:00")
        assert purged["purged_count"] == 1
    finally:
        w.set_dirty(False)


def test_r27_onote_templates_meeting_notes_action_items_and_knowledge_bundle(qtbot, tmp_path: Path) -> None:
    hnote = tmp_path / "r27_notes.hnote"
    w = ONoteMainWindow()
    qtbot.addWidget(w)
    try:
        pg = w._cur_page()
        pg["bg_color"] = "#FEFCE8"
        pg["rule_lines"] = "college"
        pg["blocks"] = [{"id": "b1", "x": 20.0, "y": 20.0, "w": 360.0, "title": "Agenda", "body": "TODO: Verify package checksums @QA"}]
        tpl = w.save_page_as_template("Sprint Sync", description="Weekly template", set_as_section_default=True)
        assert tpl["name"] == "Sprint Sync"
        assert w._cur_section()["default_template_id"] == tpl["id"]

        new_pg = w.create_page_from_template("Sprint Sync", title="2026-12-05 Release Sync")
        assert new_pg["bg_color"] == "#FEFCE8"
        mn = w.add_meeting_note_entry("Ship Round 27 installers", timestamp_mmss="04:30", speaker="Architect", owner="ReleaseBot", is_action_item=True)
        assert mn["timestamp_mmss"] == "04:30"

        actions = w.extract_action_items()
        assert len(actions) >= 2
        assert any(a["owner"] == "ReleaseBot" for a in actions)
        assert any(a["owner"] == "QA" for a in actions)

        html_out = tmp_path / "kb.html"
        md_out = tmp_path / "kb.md"
        r_html = w.export_notebook_knowledge_bundle(html_out, fmt="html")
        r_md = w.export_notebook_knowledge_bundle(md_out, fmt="markdown")
        assert r_html["page_count"] >= 2 and html_out.exists()
        assert r_md["action_item_count"] >= 2 and "Ship Round 27 installers" in md_out.read_text(encoding="utf-8")

        w.on_save_file(hnote)
    finally:
        w.set_dirty(False)

    w2 = ONoteMainWindow()
    qtbot.addWidget(w2)
    try:
        w2.on_load_file(hnote)
        assert len(w2.list_page_templates()) == 1
        assert len(w2.extract_action_items()) >= 2
    finally:
        w2.set_dirty(False)
