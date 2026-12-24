"""Round 31 REA Deep Parity Regression Suite covering all 8 HMS Office apps."""

from __future__ import annotations

import base64
import json
import zipfile
from pathlib import Path

import fitz
import pytest
from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QRectF
from PySide6.QtGui import QColor, QImage, QPainter
from PySide6.QtWidgets import QApplication

import hms_excel_core
from hms_office.axess.app import AxessMainWindow
from hms_office.epdf.app import EPdfMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.ppoint.canvas import paint_slide
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def _qapp() -> QApplication:
    app = QApplication.instance()
    return app if isinstance(app, QApplication) else QApplication([])


def _make_png_bytes(w: int = 80, h: int = 60, bg_hex: str = "#FFFFFF", fg_hex: str = "#185ABD") -> bytes:
    img = QImage(w, h, QImage.Format.Format_RGBA8888)
    img.fill(QColor(bg_hex))
    p = QPainter(img)
    p.fillRect(QRectF(w * 0.25, h * 0.25, w * 0.5, h * 0.5), QColor(fg_hex))
    p.end()
    ba = QByteArray()
    buf = QBuffer(ba)
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    img.save(buf, "PNG")
    buf.close()
    return bytes(ba)


def test_r31_ecell_links_recovery_ruler_outline_roundtrip(tmp_path: Path) -> None:
    wb = hms_excel_core.PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "HMS-ECELL Round 31")
    wb.set_workbook_recovery_and_links(
        update_links="always",
        allow_refresh_query=False,
        auto_filter_date_grouping=False,
        calc_on_save=False,
        auto_recover=False,
    )
    wb.set_sheet_view_and_outline_options(
        "Sheet1",
        outline_apply_styles=True,
        auto_page_breaks=False,
        show_ruler=False,
    )
    wb.set_window_view("Sheet1", "pageLayout")

    xlsx = tmp_path / "r31_ecell.xlsx"
    wb.save_xlsx(str(xlsx))

    with zipfile.ZipFile(xlsx) as zf:
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        sh_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
    assert 'updateLinks="always"' in wb_xml
    assert 'allowRefreshQuery="0"' in wb_xml
    assert 'autoFilterDateGrouping="0"' in wb_xml
    assert 'calcOnSave="0"' in wb_xml
    assert '<fileRecoveryPr autoRecover="0"/>' in wb_xml
    assert 'applyStyles="1"' in sh_xml
    assert 'autoPageBreaks="0"' in sh_xml
    assert 'showRuler="0"' in sh_xml

    wb2 = hms_excel_core.PyWorkbook()
    wb2.load_xlsx(str(xlsx))
    assert wb2.get_workbook_recovery_and_links() == {
        "update_links": "always",
        "allow_refresh_query": False,
        "auto_filter_date_grouping": False,
        "calc_on_save": False,
        "auto_recover": False,
    }
    assert wb2.get_sheet_view_and_outline_options("Sheet1") == {
        "outline_apply_styles": True,
        "auto_page_breaks": False,
        "show_ruler": False,
    }


def test_r31_werd_privacy_print_section_cjk_cell_fit_roundtrip(tmp_path: Path) -> None:
    _qapp()
    win = WerdMainWindow()
    try:
        win.load_document_model(
            {
                "blocks": [
                    {"kind": "paragraph", "runs": [{"text": "HMS-EDOC Round 31 CJK Wrap Paragraph"}]},
                    {
                        "kind": "table",
                        "rows": [
                            [{"text": "NoWrapCell"}, {"text": "FitTextCell"}],
                            [{"text": "Row2A"}, {"text": "Row2B"}],
                        ],
                    },
                ]
            }
        )
        priv = win.set_document_privacy_and_print_options(
            remove_personal_information=True,
            remove_date_and_time=True,
            print_postscript_over_text=True,
            print_forms_data=True,
            do_not_auto_compress_pictures=True,
        )
        assert all(priv.values())

        sec = win.set_section_protection_and_endnotes(
            section_form_prot=True,
            suppress_endnotes=True,
            section_bidi=True,
        )
        assert all(sec.values())

        cur = win.editor.textCursor()
        cur.movePosition(cur.MoveOperation.Start)
        win.editor.setTextCursor(cur)
        cjk = win.set_paragraph_cjk_spacing_and_wrap(
            disable_word_wrap=True,
            disable_auto_space_de=True,
            disable_auto_space_dn=True,
        )
        assert all(cjk.values())

        c0 = win.set_table_cell_wrap_and_fit(0, 0, no_wrap=True, fit_text=False)
        c1 = win.set_table_cell_wrap_and_fit(0, 1, no_wrap=False, fit_text=True)
        assert c0["no_wrap"] is True and c0["fit_text"] is False
        assert c1["no_wrap"] is False and c1["fit_text"] is True

        out_docx = tmp_path / "r31_werd.docx"
        win.on_save_file(out_docx)

        with zipfile.ZipFile(out_docx) as zf:
            sxml = zf.read("word/settings.xml").decode("utf-8")
            dxml = zf.read("word/document.xml").decode("utf-8")
        for tok in (
            "<w:removePersonalInformation/>",
            "<w:removeDateAndTime/>",
            "<w:printPostScriptOverText/>",
            "<w:printFormsData/>",
            "<w:doNotAutoCompressPictures/>",
        ):
            assert tok in sxml
        for tok in (
            '<w:wordWrap w:val="0"/>',
            '<w:autoSpaceDE w:val="0"/>',
            '<w:autoSpaceDN w:val="0"/>',
            "<w:noWrap/>",
            "<w:tcFitText/>",
            "<w:formProt/>",
            "<w:noEndnote/>",
            "<w:bidi/>",
        ):
            assert tok in dxml

        win2 = WerdMainWindow()
        try:
            win2.on_load_file(out_docx)
            assert win2.get_document_privacy_and_print_options() == priv
            assert win2.get_section_protection_and_endnotes() == sec
            m2 = win2.to_document_model()
            p0 = next(b for b in m2["blocks"] if b["kind"] == "paragraph")
            assert p0["disable_word_wrap"] is True
            assert p0["disable_auto_space_de"] is True
            assert p0["disable_auto_space_dn"] is True
            t0 = next(b for b in m2["blocks"] if b["kind"] == "table")
            assert t0["rows"][0][0]["no_wrap"] is True
            assert t0["rows"][0][1]["fit_text"] is True
        finally:
            win2.close()
    finally:
        win.close()


def test_r31_ppoint_pattern_inner_shadow_join_chroma_rtl_roundtrip(tmp_path: Path) -> None:
    _qapp()
    win = PPointMainWindow()
    try:
        png_b64 = base64.b64encode(_make_png_bytes(120, 80, "#FFFFFF", "#0F766E")).decode("ascii")
        win._deck["media"] = {"badge.png": png_b64}
        win._deck["slides"] = [
            {
                "bg_color": "#F8FAFC",
                "elements": [
                    {
                        "id": "shp_r31",
                        "kind": "roundRect",
                        "x_pt": 60.0,
                        "y_pt": 80.0,
                        "w_pt": 380.0,
                        "h_pt": 180.0,
                        "text": "HMS-ESHOW Pattern & Inner Shadow",
                        "font_size_pt": 20.0,
                        "bold": True,
                        "align": "center",
                    },
                    {
                        "id": "img_r31",
                        "kind": "image",
                        "x_pt": 500.0,
                        "y_pt": 90.0,
                        "w_pt": 280.0,
                        "h_pt": 180.0,
                        "image_name": "badge.png",
                    },
                ],
            }
        ]
        win._cur_idx = 0

        fe = win.set_deck_font_embedding_and_compression(
            embed_truetype_fonts=True,
            save_subset_fonts=True,
            auto_compress_pictures=False,
        )
        assert fe["embed_truetype_fonts"] is True
        assert fe["save_subset_fonts"] is True
        assert fe["auto_compress_pictures"] is False

        ms = win.set_slide_show_master_shapes(False)
        assert ms["show_master_shapes"] is False

        pf = win.set_element_pattern_fill("wdDnDiag", fg_color="#185ABD", bg_color="#EFF6FF", element_id="shp_r31")
        assert pf["fill_pattern"] == "wdDnDiag"

        ish = win.set_element_inner_shadow_and_join(
            inner_shadow=True,
            stroke_join="bevel",
            stroke_color="#C43E1C",
            stroke_pt=3.5,
            element_id="shp_r31",
        )
        assert ish["inner_shadow"] is True and ish["stroke_join"] == "bevel"

        rtl_res = win.set_element_rtl(True, element_id="shp_r31")
        assert rtl_res["rtl"] is True

        tc = win.set_image_transparent_color("#FFFFFF", element_id="img_r31")
        assert tc["img_transparent_color"] == "#FFFFFF"

        # Verify canvas renders chroma-keyed image + pattern fill + inner shadow cleanly without crash
        shot = QImage(960, 540, QImage.Format.Format_RGBA8888)
        shot.fill(QColor("#E2E8F0"))
        painter = QPainter(shot)
        paint_slide(painter, QRectF(0, 0, 960, 540), win._deck["slides"][0], 960.0, 540.0, win._deck["media"])
        painter.end()
        # Top-left corner of badge.png was #FFFFFF -> chroma-keyed transparent -> reveals slide bg #F8FAFC (not #FFFFFF)
        corner_px = shot.pixelColor(505, 95)
        assert corner_px.name().lower() == "#f8fafc"

        out_pptx = tmp_path / "r31_ppoint.pptx"
        win.on_save_file(out_pptx)

        with zipfile.ZipFile(out_pptx) as zf:
            pxml = zf.read("ppt/presentation.xml").decode("utf-8")
            s1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")
        assert 'embedTrueTypeFonts="1"' in pxml
        assert 'saveSubsetFonts="1"' in pxml
        assert 'autoCompressPictures="0"' in pxml
        assert 'showMasterSp="0"' in s1
        assert '<a:pattFill prst="wdDnDiag">' in s1
        assert "<a:innerShdw " in s1
        assert "<a:bevel/>" in s1
        assert 'rtl="1"' in s1
        assert "<a:clrChange>" in s1

        win2 = PPointMainWindow()
        try:
            win2.on_load_file(out_pptx)
            assert win2._deck["embed_truetype_fonts"] is True
            assert win2._deck["save_subset_fonts"] is True
            assert win2._deck["auto_compress_pictures"] is False
            sl2 = win2._deck["slides"][0]
            assert sl2["hide_master_shapes"] is True
            e0 = sl2["elements"][0]
            assert e0["fill_pattern"] == "wdDnDiag"
            assert e0["inner_shadow"] is True
            assert e0["stroke_join"] == "bevel"
            assert e0["rtl"] is True
            assert sl2["elements"][1]["img_transparent_color"] == "#FFFFFF"
        finally:
            win2.close()
    finally:
        win.close()


def test_r31_epdf_named_dests_js_audit_tiled_watermark_markdown(tmp_path: Path) -> None:
    _qapp()
    src_pdf = tmp_path / "r31_src.pdf"
    doc = fitz.open()
    doc.new_page(width=595, height=842)
    doc.new_page(width=595, height=842)
    p1 = doc[0]
    p2 = doc[1]
    p1.insert_text((50, 72), "HMS Technical Report", fontsize=22)
    p1.insert_text((50, 110), "Executive Summary", fontsize=16)
    p1.insert_text((50, 140), "Body paragraph describing the native PDF engine.", fontsize=11)
    p1.insert_text((50, 165), "- Native Named Destinations", fontsize=11)
    p1.insert_text((50, 185), "- Security Action Audit", fontsize=11)
    # Draw simple 2x2 grid table on page 2
    sh = p2.new_shape()
    for r in range(3):
        sh.draw_line((50, 80 + r * 28), (350, 80 + r * 28))
    for c in range(3):
        sh.draw_line((50 + c * 150, 80), (50 + c * 150, 136))
    sh.finish(color=(0, 0, 0), width=0.8)
    sh.commit()
    p2.insert_text((60, 98), "Metric", fontsize=11)
    p2.insert_text((210, 98), "Value", fontsize=11)
    p2.insert_text((60, 126), "Latency", fontsize=11)
    p2.insert_text((210, 126), "12ms", fontsize=11)
    doc.save(str(src_pdf))
    doc.close()

    win = EPdfMainWindow()
    try:
        assert win.open_path(src_pdf) is True
        d1 = win.add_named_destination(0, "sec_intro", y_pt=72.0)
        d2 = win.add_named_destination(1, "sec_metrics", y_pt=80.0)
        assert d1["total_destinations"] == 1
        assert d2["total_destinations"] == 2
        dests = win.list_named_destinations()
        assert [d["name"] for d in dests] == ["sec_intro", "sec_metrics"]
        assert dests[1]["page"] == 2

        clean_audit = win.audit_javascript_and_actions()
        assert clean_audit["risk_level"] == "clean"
        assert clean_audit["javascript_count"] == 0

        # Inject a JS OpenAction to verify high-risk detection
        js_xref = win.engine._doc.get_new_xref()
        win.engine._doc.update_object(js_xref, "<< /S /JavaScript /JS (app.alert('test');) >>")
        win.engine._doc.xref_set_key(win.engine._doc.pdf_catalog(), "OpenAction", f"{js_xref} 0 R")
        risky_audit = win.audit_javascript_and_actions()
        assert risky_audit["risk_level"] == "high"
        assert risky_audit["javascript_count"] >= 1
        assert risky_audit["open_action_present"] is True

        md_out = tmp_path / "r31_out.md"
        md_res = win.export_pdf_to_markdown(md_out)
        md_text = md_out.read_text(encoding="utf-8")
        assert md_res["headings"] >= 2
        assert "# HMS Technical Report" in md_text
        assert "## Executive Summary" in md_text
        assert "- Native Named Destinations" in md_text
        assert "Metric" in md_text and "12ms" in md_text

        wm_res = win.stamp_diagonal_tiled_watermark("HMS CONFIDENTIAL", opacity=0.2, angle_deg=35.0, spacing_pt=160.0)
        assert wm_res["pages_stamped"] == 2
        assert wm_res["tiles_stamped"] >= 12

        saved_pdf = tmp_path / "r31_saved.pdf"
        win.engine.save(saved_pdf)
        win2 = EPdfMainWindow()
        try:
            assert win2.open_path(saved_pdf) is True
            assert [d["name"] for d in win2.list_named_destinations()] == ["sec_intro", "sec_metrics"]
        finally:
            win2.close()
    finally:
        win.close()


def test_r31_publi_folding_brochure_modular_scale_dpi_cmyk_plates(tmp_path: Path) -> None:
    _qapp()
    win = PubliMainWindow()
    try:
        bro = win.generate_folding_brochure_template("tri_fold", title="HMS 2026 Brochure", accent_hex="#0F766E")
        assert bro["page_count"] == 2
        assert bro["width_mm"] == 297.0 and bro["height_mm"] == 210.0
        assert bro["panel_widths_front_mm"] == [98.0, 100.0, 99.0]
        assert bro["guides_x_mm"] == [98.0, 198.0]

        scale = win.compute_typographic_modular_scale(base_pt=10.5, ratio=1.25, apply_to_document=True)
        assert scale["applied"] is True
        assert len(scale["steps"]) == 7
        style_names = {s["name"] for s in win.list_text_styles()}
        assert {"Caption", "Body", "H1", "Display"}.issubset(style_names)

        # Add one crisp high-DPI image and one stretched low-DPI image to audit
        win._pub_doc.setdefault("media", {})["hi.png"] = base64.b64encode(_make_png_bytes(600, 600)).decode("ascii")
        win._pub_doc["media"]["lo.png"] = base64.b64encode(_make_png_bytes(80, 40)).decode("ascii")
        win._pub_doc["pages"][0]["frames"].extend([
            {"id": "img_hi", "kind": "image", "x_mm": 110.0, "y_mm": 50.0, "w_mm": 40.0, "h_mm": 40.0, "image_name": "hi.png"},
            {"id": "img_lo", "kind": "image", "x_mm": 110.0, "y_mm": 95.0, "w_mm": 60.0, "h_mm": 20.0, "image_name": "lo.png"},
        ])
        dpi_audit = win.audit_image_effective_resolution(min_dpi=150.0, warn_dpi=300.0)
        assert dpi_audit["image_count"] == 2
        assert dpi_audit["critical_count"] == 1
        assert dpi_audit["passed"] is False
        by_id = {it["frame_id"]: it for it in dpi_audit["images"]}
        assert by_id["img_hi"]["status"] == "ok" and by_id["img_hi"]["effective_dpi"] > 350.0
        assert by_id["img_lo"]["status"] == "critical_low_dpi"
        assert by_id["img_lo"]["non_uniform_stretch"] is True

        plates_dir = tmp_path / "cmyk_plates"
        sep = win.export_color_separation_plates_png(plates_dir, page_idx=0, dpi=72)
        assert set(sep["plates"].keys()) == {"C", "M", "Y", "K"}
        for ch, ppath in sep["plates"].items():
            assert Path(ppath).exists() and Path(ppath).stat().st_size > 200
        assert sep["coverage"]["C_pct"] > 1.0  # Teal hero block uses strong Cyan ink
        assert sep["coverage"]["total_ink_pct"] > 5.0
    finally:
        win.close()


def test_r31_axess_crud_fd_materialized_summary_and_markdown_dict(tmp_path: Path) -> None:
    _qapp()
    win = AxessMainWindow()
    try:
        win.db.conn.executescript(
            """
            CREATE TABLE orders_r31 (
                id INTEGER PRIMARY KEY,
                dept_code TEXT NOT NULL,
                dept_name TEXT NOT NULL,
                amount REAL NOT NULL
            );
            INSERT INTO orders_r31 VALUES
                (1, 'ENG', 'Engineering', 1200.0),
                (2, 'ENG', 'Engineering', 800.0),
                (3, 'FIN', 'Finance', 500.0),
                (4, 'OPS', 'Operations', 950.0);
            """
        )
        win.db.conn.commit()

        crud = win.generate_sql_crud_templates("orders_r31")
        assert crud["pk_columns"] == ["id"]
        assert "ON CONFLICT(" in crud["upsert"]
        assert "WHERE" in crud["update_by_pk"]

        fd = win.detect_functional_dependencies("orders_r31")
        assert any(d["determinant"] == ["dept_code"] and d["dependent"] == "dept_name" for d in fd["dependencies"])
        assert any("dept_code -> dept_name" in h for h in fd["normalization_hints"])

        ms = win.create_materialized_summary_table(
            "orders_r31",
            ["dept_code"],
            [{"column": "amount", "func": "SUM", "alias": "total_amount"}, {"column": "*", "func": "COUNT", "alias": "order_cnt"}],
            "mv_dept_sales",
        )
        assert ms["row_count"] == 3
        eng_tot = win.db.conn.execute("SELECT total_amount FROM mv_dept_sales WHERE dept_code='ENG'").fetchone()[0]
        assert eng_tot == pytest.approx(2000.0)

        win.db.conn.execute("INSERT INTO orders_r31 VALUES (5, 'ENG', 'Engineering', 500.0)")
        win.db.conn.commit()
        ms2 = win.refresh_materialized_summary("mv_dept_sales")
        assert ms2["row_count"] == 3
        eng_tot2 = win.db.conn.execute("SELECT total_amount FROM mv_dept_sales WHERE dept_code='ENG'").fetchone()[0]
        assert eng_tot2 == pytest.approx(2500.0)

        md_path = tmp_path / "r31_dict.md"
        dd = win.export_database_markdown_dictionary(md_path)
        assert dd["table_count"] >= 2
        md_txt = md_path.read_text(encoding="utf-8")
        assert "## Table `orders_r31`" in md_txt
        assert "| `dept_code` |" in md_txt
    finally:
        win.close()


def test_r31_outlok_delayed_send_attachment_guard_network_compliance_zip(tmp_path: Path) -> None:
    _qapp()
    win = OutlokMainWindow(db_path=tmp_path / "r31_mail.db")
    try:
        s1 = win.schedule_delayed_send("Quarterly Report", "alice@hms.vn", "Ready to ship", "2026-12-05 09:00")
        s2 = win.schedule_delayed_send("Future Memo", "bob@hms.vn", "Hold until Monday", "2026-12-10 09:00")
        assert s1["status"] == "pending" and s2["status"] == "pending"

        disp = win.dispatch_due_scheduled_messages(now_iso="2026-12-05 10:00")
        assert disp["dispatched_count"] == 1
        assert disp["remaining_pending"] == 1

        guard_warn = win.detect_attachment_and_follow_up_reminders(
            "Báo giá kèm theo",
            "Please see attached invoice PDF. Follow up before deadline 2026-12-12.",
            attachments=[],
        )
        assert guard_warn["missing_attachment_warning"] is True
        assert "2026-12-12" in guard_warn["detected_dates"]
        assert len(guard_warn["follow_up_reminders"]) >= 1

        guard_ok = win.detect_attachment_and_follow_up_reminders(
            "Báo giá kèm theo",
            "Please see attached invoice PDF.",
            attachments=["invoice.pdf"],
        )
        assert guard_ok["missing_attachment_warning"] is False

        win.store.add_message(folder="Inbox", subject="Sync", sender="alice@hms.vn", recipients="me@hms.local, bob@hms.vn", body="Hi", sent_at="2026-12-05 11:00")
        win.store.add_message(folder="Sent", subject="Re: Sync", sender="me@hms.local", recipients="alice@hms.vn", body="Done", sent_at="2026-12-05 11:30")
        graph = win.compute_communication_network_graph()
        assert graph["node_count"] >= 3
        assert any(e["from"] == "me@hms.local" and e["to"] == "alice@hms.vn" and e["weight"] >= 2 for e in graph["edges"])

        arc_zip = tmp_path / "r31_compliance.zip"
        arc = win.export_mailbox_compliance_archive(arc_zip)
        assert arc["message_count"] >= 3
        assert len(arc["root_sha256"]) == 64
        with zipfile.ZipFile(arc_zip) as zf:
            manifest = json.loads(zf.read("manifest.json").decode("utf-8"))
            assert manifest["root_sha256"] == arc["root_sha256"]
            assert manifest["message_count"] == arc["message_count"]
            first_eml = zf.read(manifest["entries"][0]["path"]).decode("utf-8")
            assert "Message-ID:" in first_eml and "Subject:" in first_eml
    finally:
        win.close()


def test_r31_onote_mindmap_svg_code_catalog_sm2_flashcards_dedup(tmp_path: Path) -> None:
    _qapp()
    win = ONoteMainWindow()
    try:
        win._nb = {
            "title": "HMS Engineering Wiki",
            "sections": [
                {
                    "id": "sec1",
                    "title": "Architecture",
                    "color": "#185ABD",
                    "pages": [
                        {
                            "id": "p1",
                            "title": "Rust OOXML Notes",
                            "tags_meta": ["study", "rust"],
                            "blocks": [
                                {
                                    "id": "b1",
                                    "x": 20.0,
                                    "y": 20.0,
                                    "w": 520.0,
                                    "title": "Snippet",
                                    "body": "```rust\nfn main() { println!(\"HMS\"); }\n```\nQ: What is OOXML?\nA: Office Open XML\nSM-2 :: Spaced repetition algorithm",
                                }
                            ],
                            "ink_strokes": [],
                        },
                        {
                            "id": "p2",
                            "title": "  rust  ooxml notes ",
                            "tags_meta": ["extra"],
                            "blocks": [
                                {
                                    "id": "b2",
                                    "x": 20.0,
                                    "y": 20.0,
                                    "w": 520.0,
                                    "title": "Python Helper",
                                    "body": "```python\ndef add(a, b):\n    return a + b\n```",
                                }
                            ],
                            "ink_strokes": [],
                        },
                    ],
                }
            ],
        }
        win._sec_idx = 0
        win._page_idx = 0

        svg_out = tmp_path / "r31_mindmap.svg"
        mm = win.build_mindmap_svg_from_notebook(svg_out)
        assert mm["nodes"] >= 5 and mm["edges"] >= 4
        svg_txt = svg_out.read_text(encoding="utf-8")
        assert "<svg " in svg_txt and "HMS Engineering Wiki" in svg_txt

        cat_all = win.extract_code_snippets_catalog()
        assert cat_all["total_snippets"] == 2
        assert cat_all["languages"] == {"rust": 1, "python": 1}
        cat_py = win.extract_code_snippets_catalog(language_filter="python")
        assert cat_py["total_snippets"] == 1 and "def add" in cat_py["snippets"][0]["code"]

        fc1 = win.compute_spaced_repetition_flashcards(deck_tag="study", reference_date="2026-12-05")
        assert fc1["card_count"] == 2
        assert fc1["due_count"] == 2
        cid0 = fc1["cards"][0]["id"]
        fc2 = win.compute_spaced_repetition_flashcards(deck_tag="study", review_results={cid0: 5}, reference_date="2026-12-05")
        c0_after = next(c for c in fc2["cards"] if c["id"] == cid0)
        assert c0_after["repetitions"] == 1 and c0_after["interval_days"] == 1 and c0_after["next_review_date"] == "2026-12-06"

        dry = win.merge_duplicate_pages(dry_run=True)
        assert dry["duplicate_group_count"] == 1 and dry["duplicates_found"] == 1 and dry["removed_pages"] == 0
        merged = win.merge_duplicate_pages(dry_run=False)
        assert merged["removed_pages"] == 1 and merged["blocks_merged"] == 1
        assert len(win._nb["sections"][0]["pages"]) == 1
        assert len(win._nb["sections"][0]["pages"][0]["blocks"]) == 2
    finally:
        win.close()
