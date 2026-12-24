"""Round 29 REA parity tests across all 8 HMS-ESUITE apps (zero overlap with Rounds 1-28)."""

from __future__ import annotations

import base64
import json
from pathlib import Path
import zipfile

import fitz
import pytest
from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QRectF
from PySide6.QtGui import QColor, QImage, QPainter
from PySide6.QtWidgets import QApplication

import hms_excel_core
import hms_office_core
from hms_office.axess.app import AxessMainWindow
from hms_office.epdf.app import EPdfMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.ppoint.canvas import paint_slide
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _make_sample_png_bytes(w: int = 120, h: int = 80) -> bytes:
    img = QImage(w, h, QImage.Format.Format_ARGB32)
    img.fill(QColor("#EFF6FF"))
    p = QPainter(img)
    p.fillRect(0, 0, w // 2, h // 2, QColor("#185ABD"))
    p.fillRect(w // 2, h // 2, w // 2, h // 2, QColor("#C43E1C"))
    p.fillRect(w // 4, h // 4, w // 2, h // 2, QColor("#0F766E"))
    p.end()
    ba = QByteArray()
    buf = QBuffer(ba)
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    img.save(buf, "PNG")
    buf.close()
    return bytes(ba)


def test_r29_ecell_excel16_workbook_view_scrollbars_show_objects_topleft_and_copies(tmp_path: Path) -> None:
    wb = hms_excel_core.PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "HMS Round 29")
    wb.set_cell_input("Sheet1", 11, 3, "2026")
    wb.set_workbook_view_options(
        show_horizontal_scroll=False,
        show_vertical_scroll=False,
        show_sheet_tabs=False,
        show_objects="placeholders",
        backup_file=True,
        auto_compress_pictures=False,
    )
    wb.set_sheet_view_options("Sheet1", top_left_cell="D12")
    wb.set_page_setup("Sheet1", {"copies": 3, "page_order": "over_then_down"})

    xlsx_path = tmp_path / "r29_ecell.xlsx"
    wb.save_xlsx(str(xlsx_path))

    with zipfile.ZipFile(xlsx_path, "r") as zf:
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        sh_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert 'showObjects="placeholders"' in wb_xml
        assert 'backupFile="1"' in wb_xml
        assert 'autoCompressPictures="0"' in wb_xml
        assert 'showHorizontalScroll="0"' in wb_xml
        assert 'showVerticalScroll="0"' in wb_xml
        assert 'showSheetTabs="0"' in wb_xml
        assert 'topLeftCell="D12"' in sh_xml
        assert 'copies="3"' in sh_xml

    wb2 = hms_excel_core.PyWorkbook.from_xlsx(str(xlsx_path))
    wopts = wb2.get_workbook_view_options()
    assert wopts["show_horizontal_scroll"] is False
    assert wopts["show_vertical_scroll"] is False
    assert wopts["show_sheet_tabs"] is False
    assert wopts["show_objects"] == "placeholders"
    assert wopts["backup_file"] is True
    assert wopts["auto_compress_pictures"] is False
    sv = wb2.get_sheet_view_options("Sheet1")
    assert sv["top_left_cell"] == "D12"
    ps = wb2.get_page_setup("Sheet1")
    assert ps["copies"] == 3


def test_r29_edoc_word16_view_zoom_track_spacing_fittext_floating_table_and_section_type(
    qapp: QApplication, tmp_path: Path
) -> None:
    win = WerdMainWindow()
    try:
        win.load_document_model(
            {
                "blocks": [
                    {
                        "kind": "paragraph",
                        "runs": [{"text": "HMS R29 FitText Header"}],
                    },
                    {
                        "kind": "table",
                        "header_row": True,
                        "rows": [
                            [{"text": "Metric", "bold": True}, {"text": "Value", "bold": True}],
                            [{"text": "Round"}, {"text": "29"}],
                        ],
                    },
                ]
            }
        )
        win.set_document_view_and_zoom(view_mode="web", zoom_percent=125, zoom_fit="bestFit")
        win.set_tracking_and_spacing_options(
            do_not_track_moves=True,
            do_not_track_formatting=True,
            no_punctuation_kerning=True,
            char_spacing_control="compressPunctuation",
        )
        assert win.set_section_break_type("continuous") == "continuous"

        cur = win.editor.textCursor()
        cur.movePosition(cur.MoveOperation.Start)
        win.editor.setTextCursor(cur)
        win.set_paragraph_asian_typography(
            text_alignment="center",
            disable_kinsoku=True,
            disable_overflow_punct=True,
        )
        win.set_run_fit_text_and_web_hidden(fit_text_twips=1440, web_hidden=True)
        ft = win.set_table_floating_wrap(True, float_h_align="center", float_v_offset_twips=120)
        assert ft["wrap_around_text"] is True
        assert ft["float_h_align"] == "center"

        docx_path = tmp_path / "r29_edoc.docx"
        win.on_save_file(docx_path)

        with zipfile.ZipFile(docx_path, "r") as zf:
            sxml = zf.read("word/settings.xml").decode("utf-8")
            dxml = zf.read("word/document.xml").decode("utf-8")
            assert '<w:view w:val="web"/>' in sxml
            assert '<w:zoom w:val="bestFit" w:percent="125"/>' in sxml
            assert "<w:doNotTrackMoves/>" in sxml
            assert "<w:doNotTrackFormatting/>" in sxml
            assert "<w:noPunctuationKerning/>" in sxml
            assert '<w:characterSpacingControl w:val="compressPunctuation"/>' in sxml
            assert '<w:textAlignment w:val="center"/>' in dxml
            assert '<w:kinsoku w:val="0"/>' in dxml
            assert '<w:overflowPunct w:val="0"/>' in dxml
            assert '<w:fitText w:val="1440"' in dxml
            assert "<w:webHidden/>" in dxml
            assert 'w:tblpXSpec="center" w:tblpY="120"' in dxml
            assert '<w:tblOverlap w:val="never"/>' in dxml
            assert '<w:type w:val="continuous"/>' in dxml

        win2 = WerdMainWindow()
        try:
            win2.on_load_file(docx_path)
            vz = win2.get_document_view_and_zoom()
            assert vz == {"view_mode": "web", "zoom_percent": 125, "zoom_fit": "bestFit"}
            ts = win2.get_tracking_and_spacing_options()
            assert ts["do_not_track_moves"] is True
            assert ts["do_not_track_formatting"] is True
            assert ts["no_punctuation_kerning"] is True
            assert ts["char_spacing_control"] == "compressPunctuation"
            mdl2 = win2.to_document_model()
            assert mdl2["page_setup"]["section_start_type"] == "continuous"
            p0 = next(b for b in mdl2["blocks"] if b["kind"] == "paragraph")
            assert p0["text_alignment"] == "center"
            assert p0["disable_kinsoku"] is True
            assert p0["disable_overflow_punct"] is True
            assert p0["runs"][0]["fit_text_twips"] == 1440
            assert p0["runs"][0]["web_hidden"] is True
            t0 = next(b for b in mdl2["blocks"] if b["kind"] == "table")
            assert t0["wrap_around_text"] is True
            assert t0["float_h_align"] == "center"
            assert t0["float_v_offset_twips"] == 120
        finally:
            win2.close()
    finally:
        win.close()


def test_r29_eshow_ppt16_view_props_text_warp_picture_crop_and_pattern_bg(
    qapp: QApplication, tmp_path: Path
) -> None:
    win = PPointMainWindow()
    try:
        png_b64 = base64.b64encode(_make_sample_png_bytes(160, 120)).decode("ascii")
        win._deck.setdefault("media", {})["image1.png"] = png_b64
        sl = win._cur_slide()
        sl["elements"] = [
            {
                "id": "wa_title",
                "kind": "textbox",
                "x_pt": 70.0,
                "y_pt": 36.0,
                "w_pt": 820.0,
                "h_pt": 96.0,
                "text": "HMS ROUND 29 WORDART ARCH",
                "font_family": "Calibri",
                "font_size_pt": 34.0,
                "bold": True,
                "text_color": "#0F172A",
                "align": "center",
            },
            {
                "id": "pic_crop",
                "kind": "image",
                "x_pt": 220.0,
                "y_pt": 170.0,
                "w_pt": 520.0,
                "h_pt": 290.0,
                "image_name": "image1.png",
            },
        ]
        vp = win.configure_view_props(last_view="sldView", zoom_pct=85, grid_spacing_pt=12.0)
        assert vp == {"last_view": "sldView", "zoom_pct": 85, "grid_spacing_pt": 12.0}
        assert win.set_element_text_warp("textArchUp", element_id="wa_title") == "textArchUp"
        cr = win.set_image_crop_and_lock(
            element_id="pic_crop",
            crop_left=0.20,
            crop_top=0.15,
            crop_right=0.20,
            crop_bottom=0.15,
            lock_aspect_ratio=True,
        )
        assert cr["lock_aspect_ratio"] is True
        assert abs(cr["crop_left"] - 0.20) < 1e-5
        bg = win.set_slide_pattern_background("dnDiag", "#185ABD", "#EFF6FF")
        assert bg["bg_pattern"] == "dnDiag"

        # Render visual slide to verify pattern bg + arched WordArt + cropped image paint cleanly
        img = QImage(960, 540, QImage.Format.Format_ARGB32_Premultiplied)
        img.fill(QColor("#FFFFFF"))
        p = QPainter(img)
        paint_slide(p, QRectF(0, 0, 960, 540), sl, 960.0, 540.0, win._deck["media"])
        p.end()
        assert img.pixelColor(480, 315) == QColor("#0F766E")  # Center teal region preserved after crop!

        pptx_path = tmp_path / "r29_eshow.pptx"
        win.on_save_file(pptx_path)

        with zipfile.ZipFile(pptx_path, "r") as zf:
            vpxml = zf.read("ppt/viewProps.xml").decode("utf-8")
            s1xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            assert 'lastView="sldView"' in vpxml
            assert '<a:sx n="85" d="100"/>' in vpxml
            assert 'cx="152400"' in vpxml
            assert '<a:pattFill prst="dnDiag">' in s1xml
            assert '<a:prstTxWarp prst="textArchUp"><a:avLst/></a:prstTxWarp>' in s1xml
            assert '<a:picLocks noChangeAspect="1"/>' in s1xml
            assert '<a:srcRect l="20000" t="15000" r="20000" b="15000"/>' in s1xml

        win2 = PPointMainWindow()
        try:
            win2.on_load_file(pptx_path)
            assert win2.get_view_props() == {"last_view": "sldView", "zoom_pct": 85, "grid_spacing_pt": 12.0}
            sl2 = win2._cur_slide()
            assert sl2["bg_pattern"] == "dnDiag"
            assert sl2["bg_pattern_fg"] == "#185ABD"
            assert sl2["bg_pattern_bg"] == "#EFF6FF"
            el_wa = next(e for e in sl2["elements"] if e["kind"] == "textbox")
            el_pic = next(e for e in sl2["elements"] if e["kind"] == "image")
            assert el_wa["text_warp"] == "textArchUp"
            assert el_pic["lock_aspect_ratio"] is True
            assert abs(el_pic["crop_left"] - 0.20) < 1e-4
        finally:
            win2.close()
    finally:
        win.close()


def test_r29_epdf_xfdf_concordance_image_dpi_audit_and_structured_diff(
    qapp: QApplication, tmp_path: Path
) -> None:
    pdf_a = tmp_path / "r29_doc_a.pdf"
    pdf_b = tmp_path / "r29_doc_b.pdf"
    png_bytes = _make_sample_png_bytes(100, 100)

    d1 = fitz.open()
    p1 = d1.new_page(width=595, height=842)
    p1.insert_text((72, 90), "Quarterly Architecture Governance Report", fontsize=14)
    p1.insert_text((72, 120), "Architecture compliance governance milestone approved.", fontsize=11)
    # Place 100x100 px image into 144x144 pt (2x2 in) => 50 DPI (flagged low DPI!)
    p1.insert_image(fitz.Rect(72, 160, 216, 304), stream=png_bytes)
    an = p1.add_text_annot((72, 340), "Verify budget appendix before signoff.")
    an.set_info(title="ReviewerA", content="Verify budget appendix before signoff.")
    an.update()
    p2 = d1.new_page(width=595, height=842)
    p2.insert_text((72, 90), "Governance telemetry audit checklist.", fontsize=11)
    d1.save(str(pdf_a))
    d1.close()

    d2 = fitz.open()
    q1 = d2.new_page(width=595, height=842)
    q1.insert_text((72, 90), "Quarterly Architecture Governance Report", fontsize=14)
    q1.insert_text((72, 120), "Architecture compliance governance milestone revised v2.", fontsize=11)
    q2 = d2.new_page(width=595, height=842)
    q2.insert_text((72, 90), "Governance telemetry audit checklist.", fontsize=11)
    d2.save(str(pdf_b))
    d2.close()

    win = EPdfMainWindow()
    try:
        win.open_path(pdf_a)
        xfdf_path = tmp_path / "annots.xfdf"
        exp = win.export_annotations_xfdf(xfdf_path)
        assert exp["count"] == 1
        assert "<annots>" in xfdf_path.read_text(encoding="utf-8")

        conc = win.build_word_concordance_index(min_word_len=5, top_n=10)
        words_map = {e["word"]: e for e in conc["entries"]}
        assert "governance" in words_map
        assert words_map["governance"]["count"] == 3
        assert words_map["governance"]["pages"] == [1, 2]

        dpi = win.audit_image_dpi_and_colorspace(min_dpi=150.0)
        assert dpi["total_images"] == 1
        assert dpi["low_dpi_count"] == 1
        assert dpi["images"][0]["effective_dpi"] == pytest.approx(50.0, abs=1.5)

        diff_html = tmp_path / "diff_report.html"
        diff = win.generate_structured_diff_report(pdf_b, dest_html=diff_html)
        assert diff["identical"] is False
        assert diff["changed_pages"] == [1]
        assert diff_html.exists() and "revised v2" in diff_html.read_text(encoding="utf-8")

        # Round-trip import XFDF into clean pdf_b
        win.open_path(pdf_b)
        imp = win.import_annotations_xfdf(xfdf_path)
        assert imp["imported"] == 1
        annots_after = win.engine.list_annotations()
        assert any("Verify budget appendix" in str(a.get("content") or "") for a in annots_after)
    finally:
        win.close()


def test_r29_eprint_numbered_tickets_grep_style_bleed_audit_and_html_flipbook(
    qapp: QApplication, tmp_path: Path
) -> None:
    win = PubliMainWindow()
    try:
        win._pub_doc["bleed_mm"] = 3.0
        win._pub_doc["margin_mm"] = 12.0
        # Seed edge-touching background rect (incomplete bleed) + price text for GREP style
        win._pub_doc["pages"][0]["frames"] = [
            {
                "id": "bg_edge",
                "kind": "rect",
                "x_mm": 0.0,
                "y_mm": 0.0,
                "w_mm": 210.0,
                "h_mm": 50.0,
                "fill_color": "#0F766E",
                "stroke_color": "",
                "text": "",
            },
            {
                "id": "price_lbl",
                "kind": "text",
                "x_mm": 20.0,
                "y_mm": 70.0,
                "w_mm": 160.0,
                "h_mm": 24.0,
                "text": "Promo price: USD 199 (VIP)",
                "text_color": "#1E293B",
            },
        ]
        aud_before = win.audit_bleed_and_safe_zone()
        assert aud_before["passed"] is False
        assert any(i["code"] == "incomplete_bleed" for i in aud_before["issues"])

        ext = win.auto_extend_frames_to_bleed()
        assert ext["extended_count"] == 1
        bg_fr = win._pub_doc["pages"][0]["frames"][0]
        assert bg_fr["x_mm"] == -3.0 and bg_fr["y_mm"] == -3.0 and bg_fr["w_mm"] == 216.0

        aud_after = win.audit_bleed_and_safe_zone()
        assert aud_after["passed"] is True

        grep = win.grep_style_replace(
            r"USD\s+(\d+)",
            r"$\1.00",
            style_updates={"text_color": "#B91C1C", "bold": True},
        )
        assert grep["replacements"] == 1
        assert "$199.00" in win._pub_doc["pages"][0]["frames"][1]["text"]
        assert win._pub_doc["pages"][0]["frames"][1]["text_color"] == "#B91C1C"

        tkt = win.generate_numbered_ticket_sheet(prefix="VIP-", start_num=101, count=6, cols=2, rows=3)
        assert tkt["created_tickets"] == 6
        assert tkt["pages_added"] == 1
        assert tkt["serials"][0] == "VIP-0101" and tkt["serials"][-1] == "VIP-0106"

        flip_path = tmp_path / "r29_flipbook.html"
        fb = win.export_interactive_html_flipbook(flip_path, title="HMS Catalog R29")
        assert fb["page_count"] == 2
        assert fb["size_bytes"] > 2000
        html_txt = flip_path.read_text(encoding="utf-8")
        assert "data:image/png;base64," in html_txt
        assert "toggleSpread()" in html_txt
    finally:
        win.close()


def test_r29_edata_row_versioning_rollback_typed_csv_quality_profiler_and_erd(
    qapp: QApplication, tmp_path: Path
) -> None:
    win = AxessMainWindow()
    try:
        win.db.create_table("Departments", [("id", "INTEGER PRIMARY KEY"), ("name", "TEXT")])
        win.db.conn.execute("INSERT INTO Departments(id, name) VALUES (1, 'Engineering')")
        win.db.create_table(
            "Staff",
            [
                ("id", "INTEGER PRIMARY KEY"),
                ("full_name", "TEXT"),
                ("salary", "REAL"),
                ("dept_id", "INTEGER REFERENCES Departments(id)"),
            ],
        )
        win.db.conn.execute("INSERT INTO Staff(id, full_name, salary, dept_id) VALUES (10, 'Lan Nguyen', 2500.0, 1)")
        win.db.conn.commit()

        ver = win.enable_row_versioning("Staff", pk_column="id")
        assert len(ver["triggers"]) == 3 and ver["initial_snapshots"] == 1

        win.db.conn.execute("UPDATE Staff SET salary = 3200.0 WHERE id = 10")
        win.db.conn.execute("DELETE FROM Staff WHERE id = 10")
        win.db.conn.commit()

        hist = win.get_row_change_history("Staff", 10)
        assert [h["action"] for h in hist] == ["BASELINE", "UPDATE", "DELETE"]
        baseline_vid = hist[0]["version_id"]

        rb = win.rollback_row_to_version("Staff", baseline_vid)
        assert rb["restored_row"]["salary"] == 2500.0
        restored = win.db.conn.execute("SELECT full_name, salary FROM Staff WHERE id = 10").fetchone()
        assert tuple(restored) == ("Lan Nguyen", 2500.0)

        csv_file = tmp_path / "metrics.csv"
        csv_file.write_text(
            "order_id,amount,order_date,region\n1,120.5,2026-12-01,North\n2,85.0,2026-12-02,South\n3,,2026-12-03,North\n",
            encoding="utf-8",
        )
        imp = win.infer_and_import_typed_csv(csv_file, "OrdersR29")
        col_types = {c["name"]: c["inferred_type"] for c in imp["columns"]}
        assert col_types == {"order_id": "INTEGER", "amount": "REAL", "order_date": "DATE", "region": "TEXT"}
        assert imp["row_count"] == 3

        prof = win.profile_table_data_quality("OrdersR29")
        amt_p = next(c for c in prof["columns"] if c["name"] == "amount")
        assert amt_p["null_count"] == 1
        assert amt_p["mean"] == pytest.approx(102.75)

        erd_svg = tmp_path / "schema_erd.svg"
        erd_html = tmp_path / "schema_erd.html"
        erd = win.export_erd_diagram(dest_svg=erd_svg, dest_html=erd_html)
        assert erd["table_count"] >= 3
        assert erd["relationship_count"] >= 1
        assert "erDiagram" in erd["mermaid"]
        assert erd_svg.exists() and "<svg" in erd_svg.read_text(encoding="utf-8")
        assert erd_html.exists()
    finally:
        win.close()


def test_r29_email_thread_summary_auth_phishing_audit_recurring_tasks_and_contact_timeline(
    qapp: QApplication, tmp_path: Path
) -> None:
    win = OutlokMainWindow(db_path=tmp_path / "r29_mail.db")
    try:
        win.store.add_contact(full_name="Minh Tran", email="minh@partner.vn", phone="0901234567")
        win.store.add_message(
            folder="Inbox",
            subject="Q4 Release Signoff",
            sender="minh@partner.vn",
            recipients="lead@hms.vn",
            sent_at="2026-12-01 09:00",
            body="Can you confirm the release date?\nPlease review the QA report before Friday.",
        )
        win.store.add_message(
            folder="Sent",
            subject="Re: Q4 Release Signoff",
            sender="lead@hms.vn",
            recipients="minh@partner.vn",
            sent_at="2026-12-01 11:30",
            body="Confirmed! Please approve the final checklist today.",
        )
        win.store.add_event(
            summary="Sync with Minh Tran",
            dtstart="2026-12-02T10:00",
            dtend="2026-12-02T10:30",
            description="Release review with Minh",
            attendees=["minh@partner.vn"],
        )

        summ = win.summarize_conversation_thread("Re: Q4 Release Signoff")
        assert summ["message_count"] == 2
        assert len(summ["open_questions"]) == 1
        assert len(summ["action_items"]) >= 2

        phish_hdr = (
            "From: Security <alert@bank-safe.com>\r\n"
            "Return-Path: <bounce@xn--bnk-safe-9za.evil.net>\r\n"
            "Authentication-Results: mx.hms.vn; spf=fail; dkim=fail; dmarc=fail\r\n"
        )
        phish_html = '<a href="https://steal.evil.net/login">https://bank-safe.com/verify</a>'
        audit = win.inspect_message_authentication(phish_hdr, body_html=phish_html)
        assert audit["spf"] == "fail" and audit["dkim"] == "fail" and audit["dmarc"] == "fail"
        assert audit["from_return_path_aligned"] is False
        assert len(audit["punycode_domains"]) == 1
        assert len(audit["mismatched_links"]) == 1
        assert audit["risk_level"] == "high"

        t1 = win.add_recurring_task("Monthly Backup Drill", "2026-01-31", recurrence="monthly", interval_n=1)
        res = win.complete_recurring_task_spawn_next(t1["id"])
        assert res["completed_task"]["status"] == "completed"
        assert res["next_task"]["due_date"] == "2026-02-28"
        assert res["next_task"]["occurrence_num"] == 2

        tl = win.get_contact_interaction_timeline("minh@partner.vn")
        assert tl["message_count"] == 2
        assert tl["event_count"] == 1
        assert len(tl["timeline"]) == 3
    finally:
        win.close()


def test_r29_enote_related_pages_table_formulas_encrypted_bundle_and_pptx_outline(
    qapp: QApplication, tmp_path: Path
) -> None:
    win = ONoteMainWindow()
    try:
        win._nb = {
            "title": "HMS R29 Notebook",
            "sections": [
                {
                    "id": "sec1",
                    "title": "Engineering",
                    "color": "#7719AA",
                    "pages": [
                        {
                            "id": "pg_budget",
                            "title": "Cloud Infrastructure Budget Plan",
                            "blocks": [
                                {
                                    "id": "blk_intro",
                                    "x": 24,
                                    "y": 24,
                                    "w": 460,
                                    "title": "Kubernetes Cluster Budget",
                                    "body": "Quarterly cloud kubernetes storage compute optimization budget forecast.",
                                },
                                {
                                    "id": "blk_tbl",
                                    "x": 24,
                                    "y": 170,
                                    "w": 520,
                                    "title": "Cost Breakdown",
                                    "body": "",
                                    "table_rows": [
                                        ["Item", "Qty", "UnitCost", "Total"],
                                        ["Compute Nodes", "4", "120", "=B2*C2"],
                                        ["NVMe Storage", "10", "15", "=B3*C3"],
                                        ["Grand Total", "=SUM(ABOVE)", "=AVG(ABOVE)", "=SUM(ABOVE)"],
                                    ],
                                },
                            ],
                        },
                        {
                            "id": "pg_k8s",
                            "title": "Kubernetes Compute Scaling Guide",
                            "blocks": [
                                {
                                    "id": "blk_k1",
                                    "x": 24,
                                    "y": 24,
                                    "w": 460,
                                    "title": "Autoscaling",
                                    "body": "Cloud kubernetes compute cluster scaling nodes and storage optimization.",
                                }
                            ],
                        },
                        {
                            "id": "pg_lunch",
                            "title": "Office Cafe Menu",
                            "blocks": [
                                {
                                    "id": "blk_l1",
                                    "x": 24,
                                    "y": 24,
                                    "w": 460,
                                    "title": "Beverages",
                                    "body": "Espresso matcha croissant bakery recipes.",
                                }
                            ],
                        },
                    ],
                }
            ],
        }
        win._sec_idx = 0
        win._page_idx = 0
        win._refresh_nav()

        rel = win.find_related_pages(page_id="pg_budget", top_k=3)
        assert len(rel) >= 1
        assert rel[0]["page_id"] == "pg_k8s"
        assert rel[0]["similarity"] > 0.15

        ev = win.evaluate_table_block_formulas(block_id="blk_tbl")
        assert ev["evaluated_cells"] == 5
        rows = ev["table_rows"]
        assert rows[1][3] == "480"
        assert rows[2][3] == "150"
        assert rows[3][1] == "14"
        assert rows[3][2] == "67.5"
        assert rows[3][3] == "630"

        enc_path = tmp_path / "vault.hnote.enc"
        exp = win.export_encrypted_notebook_bundle(enc_path, "HMS-Secret-2026!")
        assert exp["cipher"] == "AES-256-GCM" and enc_path.exists()
        assert "Kubernetes" not in enc_path.read_text(encoding="utf-8")

        with pytest.raises(ValueError):
            win.import_encrypted_notebook_bundle(enc_path, "WrongPassword")

        imp = win.import_encrypted_notebook_bundle(enc_path, "HMS-Secret-2026!")
        assert imp["verified_auth"] is True and imp["pages"] == 3

        pptx_out = tmp_path / "note_outline.pptx"
        so = win.export_page_to_slide_outline(pptx_out, sec_idx=0, page_idx=0)
        assert so["slide_count"] == 3 and pptx_out.exists()
        parsed_deck = json.loads(hms_office_core.ppt_read_pptx_json(str(pptx_out)))
        assert len(parsed_deck["slides"]) == 3
    finally:
        win.close()
