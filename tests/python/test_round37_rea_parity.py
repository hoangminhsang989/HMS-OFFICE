"""Round 37 REA Parity Tests across all 8 HMS applications.

Covers:
1. HMS-ECELL (Excel 16): styles.xml <colors><indexedColors>/<mruColors>, workbook.xml <smartTagTypes>,
   worksheet <sheetPr filterMode="1">, <dataConsolidate>, <customProperties> + xl/customPropertyN.bin (UTF-16LE).
2. HMS-EDOC (Word 16): settings.xml <w:docVars>, <w:documentType>, <w:savePreviewPicture>, <w:autoFormatOverride>,
   <w:summaryLength>, XML validation flags; <w:tcMar> per-cell margins; <w:shd> pattern shading & <w:between>/<w:bar>;
   Office 2010+ <w14:glow>/<w14:shadow>/<w14:textOutline> + Complex-Script <w:rFonts w:cs>/<w:bCs>/<w:iCs>.
3. HMS-ESHOW (PowerPoint 16): ppt/tags/tagN.xml + <p:custDataLst><p:tags>; <a:bodyPr anchorCtr>,
   <a:normAutofit fontScale/lnSpcReduction>, <a:rPr kern>, <a:buSzPts>, <a:custDash>;
   chart <c:majorTickMark>/<c:minorTickMark>, <c:dropLines>, <c:hiLowLines>, <c:upDownBars>, trendline forecast/intercept/period.
4. HMS-EPDF: vector callout annotation bubble, link/URL security audit, duplex ADF PDF interleave, legal margin line numbers.
5. HMS-EPRINT: A4 Product Catalog 2x3 grid template, WCAG 2.1 color contrast matrix, N-up imposition PDF, QFontMetricsF overflow audit.
6. HMS-EDATA: JSON column path query & expression index, SQL window analytics table, SCD Type-2 history, Pearson correlation matrix.
7. HMS-EMAIL: Outlook sender sweep keep-latest, multi-attendee Free/Busy matrix, Send-As alias profiles, action-item digest.
8. HMS-ENOTE: SRE incident postmortem page, ADR decision log index, executive PPTX summary deck export, stale/broken-link audit.
"""

from __future__ import annotations

import json
from pathlib import Path
import zipfile

import fitz
import pytest
from PySide6.QtCore import QRectF
from PySide6.QtGui import QImage, QPainter, QTextCursor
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


def _ensure_qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def test_r37_hms_ecell_excel16_colors_smart_tags_filter_consolidate_custom_props(tmp_path: Path) -> None:
    wb = hms_excel_core.PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "Region")
    wb.set_cell_input("Sheet1", 0, 1, "Revenue")
    wb.set_cell_input("Sheet1", 1, 0, "North")
    wb.set_cell_input("Sheet1", 1, 1, "1250")
    wb.set_cell_input("Sheet1", 2, 0, "South")
    wb.set_cell_input("Sheet1", 2, 1, "1890")
    wb.toggle_auto_filter("Sheet1", 0, 0, 2, 1, True)

    wb.set_workbook_colors_and_smart_tag_types(
        indexed_palette_overrides={8: "#185ABD", 10: "#0F766E"},
        mru_colors=["#0F2B5B", "#C43E1C", "#D97706"],
        smart_tag_types=[
            {
                "namespace_uri": "urn:schemas-hms:office:smarttags",
                "name": "stockticker",
                "url": "https://hms.pro.vn/smarttags",
            }
        ],
    )
    wb.set_sheet_filter_consolidate_and_custom_props(
        "Sheet1",
        filter_mode=True,
        data_consolidate={
            "function": "average",
            "start_labels": True,
            "left_labels": True,
            "top_labels": True,
            "link": False,
            "refs": [{"ref": "A1:B3", "sheet": "Sheet1"}],
        },
        custom_properties=[("HMS_AUDIT_TAG", "R37-VERIFIED"), ("HMS_OWNER", "QA-TEAM")],
    )

    out_xlsx = tmp_path / "ecell_r37.xlsx"
    wb.save_xlsx(str(out_xlsx))
    assert out_xlsx.exists() and out_xlsx.stat().st_size > 2000

    with zipfile.ZipFile(out_xlsx, "r") as zf:
        names = set(zf.namelist())
        assert "xl/customProperty1.bin" in names
        assert "xl/customProperty2.bin" in names
        st_xml = zf.read("xl/styles.xml").decode("utf-8")
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        sh_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert "<indexedColors>" in st_xml and "00185ABD" in st_xml
        assert "<mruColors>" in st_xml and "FF0F2B5B" in st_xml
        assert "<smartTagTypes>" in wb_xml and "stockticker" in wb_xml
        assert 'filterMode="1"' in sh_xml
        assert '<dataConsolidate function="average"' in sh_xml
        assert "<customProperties>" in sh_xml and "HMS_AUDIT_TAG" in sh_xml
        assert zf.read("xl/customProperty1.bin").decode("utf-16-le") == "R37-VERIFIED"

    wb2 = hms_excel_core.PyWorkbook.from_xlsx(str(out_xlsx))
    col_meta = wb2.get_workbook_colors_and_smart_tag_types()
    assert col_meta["indexed_palette_overrides"][8] == "#185ABD"
    assert col_meta["indexed_palette_overrides"][10] == "#0F766E"
    assert col_meta["mru_colors"] == ["#0F2B5B", "#C43E1C", "#D97706"]
    assert len(col_meta["smart_tag_types"]) == 1
    assert col_meta["smart_tag_types"][0]["name"] == "stockticker"

    sh_meta = wb2.get_sheet_filter_consolidate_and_custom_props("Sheet1")
    assert sh_meta["filter_mode"] is True
    assert sh_meta["data_consolidate"]["function"] == "average"
    assert sh_meta["data_consolidate"]["refs"][0]["ref"] == "A1:B3"
    assert ("HMS_AUDIT_TAG", "R37-VERIFIED") in sh_meta["custom_properties"]
    assert ("HMS_OWNER", "QA-TEAM") in sh_meta["custom_properties"]


def test_r37_hms_edoc_word16_docvars_tcmar_pattern_shading_w14_effects_cs(tmp_path: Path) -> None:
    _ensure_qapp()
    win = WerdMainWindow()
    try:
        win.load_document_model(
            {
                "blocks": [
                    {
                        "kind": "paragraph",
                        "runs": [{"text": "Round 37 Word 16 Parity Showcase", "font_size_pt": 14.0, "bold": True}],
                    },
                    {
                        "kind": "table",
                        "header_row": True,
                        "rows": [
                            [{"text": "Metric", "bold": True}, {"text": "Value", "bold": True}],
                            [{"text": "Parity"}, {"text": "100%"}],
                        ],
                    },
                ]
            }
        )
        dv_res = win.set_document_vars_and_type_settings(
            doc_vars={"HMS_CASE_ID": "R37-2026", "HMS_APPROVER": "BOARD"},
            document_type="letter",
            save_preview_picture=True,
            auto_format_override=True,
            summary_length=25,
            do_not_validate_against_schema=True,
            save_xml_data_only=False,
        )
        assert dv_res["document_type"] == "letter"
        assert ["HMS_CASE_ID", "R37-2026"] in dv_res["doc_vars"]

        cur = win.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.Start)
        cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        win.editor.setTextCursor(cur)

        p_res = win.set_paragraph_pattern_shading_and_borders(
            shading_fill="#EFF6FF",
            shading_pattern="pct20",
            shading_pattern_color="#185ABD",
            border_color="#0F2B5B",
            border_style="single",
            border_between=True,
            border_bar=True,
        )
        assert p_res["shading_pattern"] == "pct20"
        assert p_res["border_between"] is True and p_res["border_bar"] is True

        r_res = win.set_selection_w14_glow_outline_and_cs_font(
            glow_color="#2563EB",
            glow_radius_pt=6.0,
            text_outline_color="#0F2B5B",
            text_outline_pt=1.25,
            text_shadow_w14=True,
            font_cs="Arial",
            bold_cs=True,
            italic_cs=True,
        )
        assert r_res["glow_color"] == "#2563EB"
        assert r_res["text_shadow_w14"] is True
        assert r_res["font_cs"] == "Arial"

        tc_res = win.set_table_cell_margins(0, 0, top_twips=120, bottom_twips=140, left_twips=180, right_twips=200)
        assert tc_res["margin_left_twips"] == 180 and tc_res["margin_right_twips"] == 200

        out_docx = tmp_path / "edoc_r37.docx"
        win.on_save_file(out_docx)
        assert out_docx.exists()

        with zipfile.ZipFile(out_docx, "r") as zf:
            set_xml = zf.read("word/settings.xml").decode("utf-8")
            doc_xml = zf.read("word/document.xml").decode("utf-8")
            assert "<w:docVars>" in set_xml and "HMS_CASE_ID" in set_xml
            assert '<w:documentType w:val="letter"/>' in set_xml
            assert "<w:savePreviewPicture/>" in set_xml
            assert '<w:summaryLength w:val="25"/>' in set_xml
            assert "<w:tcMar>" in doc_xml and 'w:w="180"' in doc_xml
            assert 'w:val="pct20"' in doc_xml and "<w:between " in doc_xml and "<w:bar " in doc_xml
            assert "<w14:glow " in doc_xml and "<w14:shadow " in doc_xml and "<w14:textOutline " in doc_xml
            assert 'w:cs="Arial"' in doc_xml and "<w:bCs/>" in doc_xml and "<w:iCs/>" in doc_xml

        win2 = WerdMainWindow()
        try:
            win2.on_load_file(out_docx)
            st2 = win2.get_document_vars_and_type_settings()
            assert st2["document_type"] == "letter"
            assert st2["summary_length"] == 25
            assert ["HMS_CASE_ID", "R37-2026"] in st2["doc_vars"]
            m2 = win2.to_document_model()
            p0 = m2["blocks"][0]
            assert p0["shading_pattern"] == "pct20"
            assert p0["border_between"] is True and p0["border_bar"] is True
            r0 = p0["runs"][0]
            assert r0["glow_color"] == "#2563EB"
            assert r0["text_outline_color"] == "#0F2B5B"
            assert r0["text_shadow_w14"] is True
            assert r0["font_cs"] == "Arial" and r0["bold_cs"] is True and r0["italic_cs"] is True
            t0 = next(b for b in m2["blocks"] if b["kind"] == "table")
            assert t0["rows"][0][0]["margin_left_twips"] == 180
            assert t0["rows"][0][0]["margin_right_twips"] == 200
        finally:
            win2.close()
    finally:
        win.close()


def test_r37_hms_eshow_ppt16_tags_custdash_autofit_and_chart_ticks_updown_forecast(tmp_path: Path) -> None:
    _ensure_qapp()
    win = PPointMainWindow()
    try:
        sl = win._deck["slides"][0]
        sl["bg_color"] = "#FFFFFF"
        sl["elements"] = [
            {
                "id": "el_box",
                "kind": "roundRect",
                "x_pt": 40.0,
                "y_pt": 32.0,
                "w_pt": 320.0,
                "h_pt": 150.0,
                "fill_color": "#EFF6FF",
                "stroke_color": "#185ABD",
                "stroke_pt": 2.4,
                "text": "Precision Cadence\nForecast Pipeline",
                "list_kind": "bullet",
                "font_size_pt": 18.0,
                "bold": True,
                "text_color": "#0F2B5B",
            },
            {
                "id": "el_chart",
                "kind": "chart",
                "x_pt": 388.0,
                "y_pt": 32.0,
                "w_pt": 532.0,
                "h_pt": 456.0,
                "chart": {
                    "chart_type": "line_markers",
                    "title": "Q1-Q4 Open vs Close Forecast",
                    "categories": ["Q1", "Q2", "Q3", "Q4"],
                    "series": [
                        {"name": "Open", "values": [120, 145, 138, 165], "color": "#185ABD"},
                        {"name": "Close", "values": [138, 132, 168, 192], "color": "#0F766E"},
                    ],
                    "show_data_labels": True,
                },
            },
        ]
        t_res = win.set_deck_and_slide_tags(
            deck_tags={"HMS_BUILD": "R37", "HMS_SUITE": "ESUITE"},
            slide_tags={"SLIDE_ROLE": "EXEC_FORECAST"},
        )
        assert ["HMS_BUILD", "R37"] in t_res["deck_tags"]
        assert ["SLIDE_ROLE", "EXEC_FORECAST"] in t_res["slide_tags"]

        el_res = win.set_element_anchor_autofit_kern_and_custom_dash(
            text_anchor_ctr=True,
            text_autofit="shrink",
            autofit_font_scale_pct=85.0,
            autofit_ln_spc_reduction_pct=15.0,
            kern_pt=12.0,
            bullet_size_pt=16.0,
            stroke_custom_dash=[(400, 200), (120, 200)],
            element_id="el_box",
        )
        assert el_res["text_anchor_ctr"] is True
        assert el_res["stroke_custom_dash"] == [[400, 200], [120, 200]]

        ch_res = win.set_chart_axis_ticks_lines_updown_and_forecast(
            major_tick_mark="cross",
            minor_tick_mark="in",
            drop_lines=True,
            hi_low_lines=True,
            up_down_bars=True,
            up_down_gap_width=140,
            trendline_type="linear",
            trendline_forward=1.5,
            trendline_backward=0.5,
            trendline_intercept=110.0,
            element_id="el_chart",
        )
        assert ch_res["major_tick_mark"] == "cross"
        assert ch_res["up_down_bars"] is True and ch_res["trendline_forward"] == 1.5

        # Verify canvas renders cleanly without exceptions
        img = QImage(960, 540, QImage.Format.Format_ARGB32)
        img.fill(0xFFFFFFFF)
        painter = QPainter(img)
        try:
            paint_slide(painter, QRectF(0, 0, 960, 540), win._deck["slides"][0], 960.0, 540.0, {})
        finally:
            painter.end()
        assert not img.isNull()

        out_pptx = tmp_path / "eshow_r37.pptx"
        win.on_save_file(out_pptx)
        assert out_pptx.exists()

        with zipfile.ZipFile(out_pptx, "r") as zf:
            names = set(zf.namelist())
            assert "ppt/tags/tag1.xml" in names
            assert "ppt/tags/tag2.xml" in names
            s1_xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            ch_xml = zf.read("ppt/charts/chart1.xml").decode("utf-8")
            assert 'anchorCtr="1"' in s1_xml
            assert "<a:custDash>" in s1_xml and 'd="400000"' in s1_xml
            assert 'kern="1200"' in s1_xml and '<a:buSzPts val="1600"/>' in s1_xml
            assert '<c:majorTickMark val="cross"/>' in ch_xml
            assert "<c:dropLines/>" in ch_xml and "<c:hiLowLines/>" in ch_xml and "<c:upDownBars>" in ch_xml
            assert '<c:forward val="1.5"/>' in ch_xml and '<c:intercept val="110"/>' in ch_xml

        win2 = PPointMainWindow()
        try:
            win2.on_load_file(out_pptx)
            t2 = win2.get_deck_and_slide_tags(0)
            assert ["HMS_BUILD", "R37"] in t2["deck_tags"]
            assert ["SLIDE_ROLE", "EXEC_FORECAST"] in t2["slide_tags"]
            e0 = win2._deck["slides"][0]["elements"][0]
            assert e0["text_anchor_ctr"] is True
            assert e0["stroke_custom_dash"] == [[400, 200], [120, 200]]
            ch2 = win2._deck["slides"][0]["elements"][1]["chart"]
            assert ch2["major_tick_mark"] == "cross"
            assert ch2["up_down_bars"] is True
            assert ch2["trendline_forward"] == 1.5
        finally:
            win2.close()
    finally:
        win.close()


def test_r37_hms_epdf_callout_link_audit_duplex_and_line_numbers(tmp_path: Path) -> None:
    _ensure_qapp()
    src_pdf = tmp_path / "base_r37.pdf"
    doc = fitz.open()
    try:
        doc.new_page(width=595, height=842)
        doc.new_page(width=595, height=842)
        p0 = doc[0]
        p1 = doc[1]
        p0.insert_text(fitz.Point(72, 90), "HMS Enterprise Architecture Specification — Section 4.2", fontsize=14, fontname="hebo")
        p0.insert_text(fitz.Point(72, 130), "Target clause: All TLS connections must enforce modern cipher suites.", fontsize=10.5)
        p0.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(72, 160, 260, 180), "uri": "https://hms.pro.vn/docs"})
        p0.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(72, 190, 260, 210), "uri": "http://legacy.internal/api"})
        p0.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(72, 220, 260, 240), "uri": "https://hms.pro.vn/docs"})
        p0.insert_link({"kind": fitz.LINK_GOTO, "from": fitz.Rect(72, 250, 220, 270), "page": 1})
        p1.insert_text(fitz.Point(72, 90), "Page 2 Appendix", fontsize=12)
        doc.save(str(src_pdf))
    finally:
        doc.close()

    odd_pdf = tmp_path / "odd.pdf"
    even_pdf = tmp_path / "even.pdf"
    for fp, labels in ((odd_pdf, ["P1", "P3"]), (even_pdf, ["P4", "P2"])):
        d = fitz.open()
        try:
            for lbl in labels:
                pg = d.new_page()
                pg.insert_text(fitz.Point(72, 90), lbl, fontsize=18)
            d.save(str(fp))
        finally:
            d.close()

    win = EPdfMainWindow()
    try:
        win.open_path(src_pdf)
        c_res = win.add_callout_annotation_bubble(
            "Security Gate Check",
            "Upgrade legacy HTTP endpoint to TLS 1.3 before production sign-off.",
            anchor_xy=(148.0, 200.0),
            box_xy=(330.0, 145.0),
            badge="ACTION",
        )
        assert c_res["added"] is True and c_res["badge"] == "ACTION"

        l_res = win.extract_pdf_links_and_audit_urls()
        assert l_res["total_links"] == 4
        assert l_res["insecure_http_count"] == 1
        assert "https://hms.pro.vn/docs" in l_res["duplicate_urls"]
        assert l_res["broken_internal_count"] == 0

        ln_res = win.add_margin_line_numbers_and_stamp(start_number=1, step=1, stamp_text="HMS LEGAL REVIEW")
        assert ln_res["pages_numbered"] == 2
        assert ln_res["total_line_numbers"] >= 40

        saved_pdf = tmp_path / "epdf_r37_out.pdf"
        win.engine.save(saved_pdf)
        assert saved_pdf.exists() and saved_pdf.stat().st_size > 2000

        duplex_out = tmp_path / "duplex_r37.pdf"
        d_res = win.merge_and_interleave_duplex_pdfs(odd_pdf, even_pdf, duplex_out, reverse_even=True)
        assert d_res["total_pages"] == 4
        assert d_res["page_order"] == ["odd:1", "even:2", "odd:2", "even:1"]
        chk = fitz.open(str(duplex_out))
        try:
            texts = [chk[i].get_text().strip() for i in range(4)]
            assert texts == ["P1", "P2", "P3", "P4"]
        finally:
            chk.close()
    finally:
        win.close()


def test_r37_hms_eprint_product_catalog_wcag_nup_and_overflow_audit(tmp_path: Path) -> None:
    _ensure_qapp()
    win = PubliMainWindow()
    try:
        cat_res = win.generate_product_catalog_grid_template(edition_label="R37 CATALOG")
        assert cat_res["product_count"] == 6
        assert cat_res["page_width_mm"] == 210.0 and cat_res["page_height_mm"] == 297.0

        wcag = win.build_color_contrast_wcag_matrix()
        assert wcag["total_text_frames"] >= 25
        assert wcag["aa_pass_rate_pct"] >= 90.0

        ov0 = win.audit_text_frame_overflow_and_fit(auto_expand=False)
        assert ov0["all_fit"] is True

        # Intentionally inject a tiny overflowing text box and verify auto_expand fixes it
        win._pub_doc["pages"][0]["frames"].append(
            {
                "id": "r37_overflow_probe",
                "kind": "text",
                "x_mm": 14.0,
                "y_mm": 250.0,
                "w_mm": 40.0,
                "h_mm": 3.0,
                "text": "Line one overflowing\nLine two overflowing\nLine three overflowing",
                "font_family": "Segoe UI",
                "font_size_pt": 10.0,
                "text_color": "#0F172A",
            }
        )
        ov1 = win.audit_text_frame_overflow_and_fit(auto_expand=True)
        assert ov1["overflow_count"] >= 1
        assert ov1["auto_expanded_count"] >= 1

        # Add a second page and export 2x1 N-up imposition PDF
        win._pub_doc["pages"].append({"frames": list(win._pub_doc["pages"][0]["frames"][:6])})
        nup_pdf = tmp_path / "catalog_2up.pdf"
        nup = win.export_imposition_nup_grid_pdf(nup_pdf, cols=2, rows=1)
        assert nup["sheet_count"] == 1 and nup["pdf_bytes"] > 1000
    finally:
        win.close()


def test_r37_hms_edata_json_query_window_analytics_scd2_and_correlation(tmp_path: Path) -> None:
    _ensure_qapp()
    win = AxessMainWindow()
    try:
        win.db.conn.execute("CREATE TABLE telemetry (id INTEGER PRIMARY KEY, payload TEXT)")
        win.db.conn.executemany(
            "INSERT INTO telemetry(payload) VALUES (?)",
            [
                (json.dumps({"region": "APAC", "latency_ms": 42}),),
                (json.dumps({"region": "EMEA", "latency_ms": 58}),),
                (json.dumps({"region": "APAC", "latency_ms": 39}),),
            ],
        )
        win.db.conn.execute("CREATE TABLE sales_daily (region TEXT, day_num INTEGER, revenue REAL, ad_spend REAL)")
        win.db.conn.executemany(
            "INSERT INTO sales_daily VALUES (?,?,?,?)",
            [
                ("North", 1, 100.0, 20.0),
                ("North", 2, 150.0, 30.0),
                ("North", 3, 200.0, 40.0),
                ("South", 1, 80.0, 16.0),
                ("South", 2, 120.0, 24.0),
            ],
        )
        win.db.conn.commit()

        jq = win.create_json_document_column_query("telemetry", "payload", "$.region", alias="reg", where_equals="APAC")
        assert jq["row_count"] == 2
        assert jq["index_name"].startswith("idx_telemetry_")

        wa = win.create_rolling_window_analytics_table(
            "sales_daily",
            order_col="day_num",
            val_col="revenue",
            partition_col="region",
            window_size=2,
            dest_table="sales_window_out",
        )
        assert wa["row_count"] == 5
        north_rows = [r for r in wa["rows"] if r["region"] == "North"]
        assert north_rows[-1]["running_total"] == pytest.approx(450.0)
        assert north_rows[-1]["rolling_avg"] == pytest.approx(175.0)
        assert north_rows[-1]["value_rank"] == 1

        scd_v1 = win.create_slowly_changing_dimension_scd2(
            "dim_customer",
            "cust_code",
            ["tier", "city"],
            [
                {"cust_code": "C001", "tier": "Silver", "city": "Hanoi"},
                {"cust_code": "C002", "tier": "Gold", "city": "HCMC"},
            ],
            effective_date="2026-11-01",
        )
        assert scd_v1["inserted_new"] == 2 and scd_v1["active_rows"] == 2
        scd_v2 = win.create_slowly_changing_dimension_scd2(
            "dim_customer",
            "cust_code",
            ["tier", "city"],
            [
                {"cust_code": "C001", "tier": "Platinum", "city": "Hanoi"},
                {"cust_code": "C002", "tier": "Gold", "city": "HCMC"},
            ],
            effective_date="2026-12-05",
        )
        assert scd_v2["versioned_updates"] == 1 and scd_v2["unchanged"] == 1
        assert scd_v2["total_rows"] == 3 and scd_v2["active_rows"] == 2

        corr = win.compute_column_correlation_matrix("sales_daily", ["revenue", "ad_spend"])
        assert corr["matrix"]["revenue"]["ad_spend"] == pytest.approx(1.0, abs=1e-3)
        assert corr["strongest_pair"]["r"] == pytest.approx(1.0, abs=1e-3)
    finally:
        win.close()


def test_r37_hms_email_sweep_freebusy_aliases_and_action_digest(tmp_path: Path) -> None:
    _ensure_qapp()
    win = OutlokMainWindow(db_path=tmp_path / "outlok_r37.db")
    try:
        for idx, ts in enumerate(("2026-12-01T08:00:00", "2026-12-03T08:00:00", "2026-12-05T08:00:00"), 1):
            win.store.conn.execute(
                "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_read, flagged) "
                "VALUES (?,?,?,?,?,?,?,0,0)",
                (f"nl_{idx}", "Inbox", f"Daily Digest #{idx}", "digest@news.io", "me@hms.pro.vn", ts, "Summary update"),
            )
        win.store.conn.execute(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_read, flagged) "
            "VALUES (?,?,?,?,?,?,?,0,1)",
            (
                "act_1",
                "Inbox",
                "URGENT: Release Sign-off",
                "pm@hms.pro.vn",
                "me@hms.pro.vn",
                "2026-12-05T09:15:00",
                "Please approve the release checklist by 2026-12-06.\nACTION: Send final checksums to QA.",
            ),
        )
        win.store.conn.execute(
            "INSERT INTO events(uid, summary, dtstart, dtend, location, description) VALUES (?,?,?,?,?,?)",
            ("ev_me_1", "Standup", "2026-12-05T09:00:00", "2026-12-05T10:00:00", "Room A", "Daily"),
        )
        win.store.conn.commit()

        sw = win.create_and_run_sender_sweep_keep_latest("digest@news.io", keep_latest=1, action="archive")
        assert sw["matched_count"] == 3
        assert len(sw["kept_ids"]) == 1 and len(sw["affected_ids"]) == 2

        fb = win.build_multi_attendee_free_busy_matrix(
            "2026-12-05",
            attendee_schedules={"alice@hms.pro.vn": [("10:00", "11:00")], "bob@hms.pro.vn": [("09:30", "10:30")]},
            work_start_hour=9,
            work_end_hour=12,
            slot_minutes=30,
        )
        assert fb["best_slot"] == "11:00-11:30"
        assert "11:00-11:30" in fb["common_free_slots"]
        assert "09:00-09:30" not in fb["common_free_slots"]

        win.manage_email_aliases_and_send_as_profiles(
            "add", alias_email="cto@hms.pro.vn", display_name="HMS CTO", is_default=True
        )
        win.manage_email_aliases_and_send_as_profiles(
            "add", alias_email="partners@hms.pro.vn", display_name="HMS Alliances", default_domain="partner.org"
        )
        res_al = win.manage_email_aliases_and_send_as_profiles("resolve", recipient_email="lead@partner.org")
        assert res_al["resolved_profile"]["alias_email"] == "partners@hms.pro.vn"

        dig = win.generate_action_item_digest_from_mailbox(folder="Inbox")
        assert dig["action_item_count"] >= 2
        assert dig["high_priority_count"] >= 1
        assert any(it["deadline"] == "2026-12-06" for it in dig["items"])
    finally:
        win.close()


def test_r37_hms_enote_postmortem_adr_index_pptx_deck_and_stale_audit(tmp_path: Path) -> None:
    _ensure_qapp()
    win = ONoteMainWindow()
    try:
        pm = win.create_incident_postmortem_page(
            "INC-2026-37",
            "Gateway Retry Storm",
            severity="SEV-1",
        )
        assert pm["severity"] == "SEV-1" and pm["block_count"] == 4

        # Add an ADR page and a stale/empty page + broken bookmark for audit verification
        sec0 = win._nb["sections"][0]
        sec0["pages"].append(
            {
                "id": "adr_001",
                "title": "ADR-001 Adopt Rust OOXML Core",
                "tags": ["adr"],
                "updated_at": "2026-12-01",
                "blocks": [{"id": "b_adr", "title": "Decision", "body": "Status: ACCEPTED — Native Rust core for OOXML."}],
                "strokes": [],
            }
        )
        sec0["pages"].append(
            {
                "id": "stale_old_1",
                "title": "Legacy Draft",
                "tags": [],
                "updated_at": "2026-09-01",
                "blocks": [],
                "strokes": [],
            }
        )
        win._nb.setdefault("bookmarks", []).append({"page_id": "missing_page_xyz", "label": "Ghost"})

        adr_res = win.generate_decision_log_adr_index_page()
        assert adr_res["decision_count"] >= 1
        assert any(d["status"] == "ACCEPTED" for d in adr_res["decisions"])

        pptx_out = tmp_path / "enote_r37_summary.pptx"
        deck_res = win.export_notebook_to_pptx_summary_deck(pptx_out)
        assert deck_res["slide_count"] >= 3
        assert deck_res["pptx_bytes"] > 3000
        with zipfile.ZipFile(pptx_out, "r") as zf:
            assert "ppt/slides/slide1.xml" in zf.namelist()
            assert "ppt/slides/slide2.xml" in zf.namelist()

        aud = win.audit_notebook_stale_pages_and_broken_links(stale_days=30, reference_date_iso="2026-12-05")
        assert aud["stale_page_count"] >= 1
        assert aud["empty_page_count"] >= 1
        assert aud["broken_link_count"] >= 1
        assert aud["healthy"] is False
    finally:
        win.close()
