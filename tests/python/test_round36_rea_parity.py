"""Round 36 REA Parity & Pro-Feature End-to-End Test Suite across all 8 HMS-OFFICE apps."""
from __future__ import annotations

import base64
import json
import zipfile
from pathlib import Path

import pytest


def _ensure_qapp():
    from PySide6.QtWidgets import QApplication

    return QApplication.instance() or QApplication([])


def test_r36_01_ecell_excel16_font_effects_quote_prefix_table_styles_watches_calc_phonetic_ime(tmp_path: Path) -> None:
    """HMS-ECELL: Font outline/shadow/family/charset/scheme, xf quotePrefix, tableStyles defaults, cellWatches, sheetCalcPr, phoneticPr, dataValidation imeMode."""
    import hms_excel_core as core

    wb = core.PyWorkbook()
    wb.rename_sheet(wb.sheet_names()[0], "R36Sheet")
    wb.set_cell_input("R36Sheet", 0, 0, "ID-00123")
    wb.set_cell_input("R36Sheet", 1, 1, "42")

    patch_json = json.dumps(
        {
            "font": {
                "name": "Calibri",
                "size_pt": 14.0,
                "bold": True,
                "outline": True,
                "shadow": True,
                "family": 2,
                "charset": 163,
                "scheme": "minor",
            },
            "quote_prefix": True,
        }
    )
    wb.apply_style_range("R36Sheet", 0, 0, 0, 0, patch_json)
    wb.set_workbook_default_table_styles(
        default_table_style="TableStyleDark11",
        default_pivot_style="PivotStyleMedium9",
    )
    wb.set_sheet_watches_and_calc_phonetic(
        "R36Sheet",
        cell_watches=["A1", "B2"],
        sheet_calc_full_on_load=True,
        phonetic_type="fullwidthKatakana",
        phonetic_alignment="center",
    )
    wb.set_validation(
        "R36Sheet",
        "B2",
        {
            "kind": "whole",
            "operator": "between",
            "formula1": "1",
            "formula2": "100",
            "ime_mode": "halfKatakana",
        },
    )

    out_xlsx = tmp_path / "r36_ecell.xlsx"
    wb.save_xlsx(str(out_xlsx))

    with zipfile.ZipFile(out_xlsx, "r") as zf:
        styles_xml = zf.read("xl/styles.xml").decode("utf-8")
        sheet_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")

    assert "<outline/>" in styles_xml
    assert "<shadow/>" in styles_xml
    assert '<family val="2"/>' in styles_xml
    assert '<charset val="163"/>' in styles_xml
    assert '<scheme val="minor"/>' in styles_xml
    assert 'quotePrefix="1"' in styles_xml
    assert 'defaultTableStyle="TableStyleDark11"' in styles_xml
    assert 'defaultPivotStyle="PivotStyleMedium9"' in styles_xml
    assert '<sheetCalcPr fullCalcOnLoad="1"/>' in sheet_xml
    assert '<phoneticPr fontId="0" type="fullwidthKatakana" alignment="center"/>' in sheet_xml
    assert 'imeMode="halfKatakana"' in sheet_xml
    assert '<cellWatches><cellWatch r="A1"/><cellWatch r="B2"/></cellWatches>' in sheet_xml
    assert sheet_xml.index("</sheetData>") < sheet_xml.index("<sheetCalcPr") < sheet_xml.index("<phoneticPr") < sheet_xml.index("<dataValidations") < sheet_xml.index("<cellWatches")

    rt = core.PyWorkbook.from_xlsx(str(out_xlsx))
    st = json.loads(rt.get_cell_style_json("R36Sheet", 0, 0))
    assert st["font"]["outline"] is True
    assert st["font"]["shadow"] is True
    assert st["font"]["family"] == 2
    assert st["font"]["charset"] == 163
    assert st["font"]["scheme"] == "minor"
    assert st["quote_prefix"] is True
    ts = rt.get_workbook_default_table_styles()
    assert ts["default_table_style"] == "TableStyleDark11"
    assert ts["default_pivot_style"] == "PivotStyleMedium9"
    sw = rt.get_sheet_watches_and_calc_phonetic("R36Sheet")
    assert sw["cell_watches"] == ["A1", "B2"]
    assert sw["sheet_calc_full_on_load"] is True
    assert sw["phonetic_type"] == "fullwidthKatakana"
    assert sw["phonetic_alignment"] == "center"
    vals = rt.list_validations("R36Sheet")
    assert len(vals) == 1
    assert vals[0]["ime_mode"] == "halfKatakana"


def test_r36_02_werd_word16_core_timestamps_protection_multitabs_opentype_pgborders_chap_sep(tmp_path: Path) -> None:
    """HMS-EDOC: core.xml timestamps/revision/lang, multi-mode documentProtection, multi-tab stops, OpenType w14 typography, pageBorder style+per-side spacing & chapSep."""
    _ensure_qapp()
    from hms_office.werd.app import WerdMainWindow

    win = WerdMainWindow()
    try:
        win.editor.setPlainText("HMS-EDOC Round 36\tColumnA\t123.45\tRightCol")
        win.set_document_core_timestamps_and_protection(
            document_protection_edit="comments",
            doc_last_modified_by="HMS QA Bot",
            doc_revision="9",
            doc_created_utc="2026-12-01T08:00:00Z",
            doc_modified_utc="2026-12-05T17:30:00Z",
            doc_language="vi-VN",
        )
        tabs = win.set_paragraph_multi_tab_stops(
            [
                {"pos_twips": 2880, "align": "center", "leader": "dot"},
                {"pos_twips": 5760, "align": "decimal", "leader": "hyphen"},
                {"pos_twips": 8640, "align": "right", "leader": "underscore"},
            ]
        )
        assert len(tabs) == 3
        ot = win.set_selection_opentype_typography(
            ligatures="all",
            num_form="oldStyle",
            num_spacing="tabular",
            stylistic_set=2,
        )
        assert ot["ligatures"] == "all"
        assert ot["stylistic_set"] == 2
        pg = win.set_section_border_style_and_chapter_numbering(
            page_border_color="#185ABD",
            page_border_style="double",
            page_border_sz=12,
            page_border_space_top=18,
            page_border_space_bottom=16,
            page_border_space_left=20,
            page_border_space_right=20,
            page_number_chap_style=1,
            page_number_chap_sep="period",
        )
        assert pg["page_border_style"] == "double"
        assert pg["page_number_chap_sep"] == "period"

        out_docx = tmp_path / "r36_werd.docx"
        win.on_save_file(out_docx)

        with zipfile.ZipFile(out_docx, "r") as zf:
            core_xml = zf.read("docProps/core.xml").decode("utf-8")
            settings_xml = zf.read("word/settings.xml").decode("utf-8")
            doc_xml = zf.read("word/document.xml").decode("utf-8")

        assert "<cp:lastModifiedBy>HMS QA Bot</cp:lastModifiedBy>" in core_xml
        assert "<cp:revision>9</cp:revision>" in core_xml
        assert "2026-12-01T08:00:00Z" in core_xml
        assert "2026-12-05T17:30:00Z" in core_xml
        assert "<dc:language>vi-VN</dc:language>" in core_xml
        assert '<w:documentProtection w:edit="comments" w:enforcement="1"/>' in settings_xml
        assert '<w:tab w:val="center" w:leader="dot" w:pos="2880"/>' in doc_xml
        assert '<w:tab w:val="decimal" w:leader="hyphen" w:pos="5760"/>' in doc_xml
        assert '<w:tab w:val="right" w:leader="underscore" w:pos="8640"/>' in doc_xml
        assert '<w14:ligatures w14:val="all"/>' in doc_xml
        assert '<w14:numForm w14:val="oldStyle"/>' in doc_xml
        assert '<w14:numSpacing w14:val="tabular"/>' in doc_xml
        assert '<w14:styleSet w14:id="2"/>' in doc_xml
        assert 'w:val="double"' in doc_xml
        assert 'w:space="18"' in doc_xml
        assert 'w:chapStyle="1"' in doc_xml
        assert 'w:chapSep="period"' in doc_xml

        win2 = WerdMainWindow()
        try:
            win2.on_load_file(out_docx)
            cp = win2.get_document_core_timestamps_and_protection()
            assert cp["document_protection_edit"] == "comments"
            assert cp["doc_last_modified_by"] == "HMS QA Bot"
            assert cp["doc_revision"] == "9"
            assert cp["doc_language"] == "vi-VN"
            rt_tabs = win2.get_paragraph_multi_tab_stops()
            assert len(rt_tabs) == 3
            assert rt_tabs[1]["align"] == "decimal"
            rt_ot = win2.get_selection_opentype_typography()
            assert rt_ot["ligatures"] == "all"
            assert rt_ot["num_form"] == "oldStyle"
            assert rt_ot["num_spacing"] == "tabular"
            assert rt_ot["stylistic_set"] == 2
            rt_pg = win2.get_section_border_style_and_chapter_numbering()
            assert rt_pg["page_border_style"] == "double"
            assert rt_pg["page_border_space_top"] == 18
            assert rt_pg["page_number_chap_style"] == 1
            assert rt_pg["page_number_chap_sep"] == "period"
        finally:
            win2.close()
    finally:
        win.close()


def test_r36_03_ppoint_ppt16_core_notes_master_3d_colors_radial_grad_lvl_action_and_chart_dlbls(tmp_path: Path) -> None:
    """HMS-ESHOW: core.xml metadata/timestamps, notesMaster header/footer/date, 3D extrusion/contour colors, radial 3-stop gradient, para_indent_level, click_action & chart doughnut/dLbls."""
    _ensure_qapp()
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QColor, QImage, QPainter
    from hms_office.ppoint.app import PPointMainWindow
    from hms_office.ppoint.canvas import paint_slide

    win = PPointMainWindow()
    try:
        meta = win.set_deck_core_metadata_and_notes_master(
            doc_keywords="ooxml,r36,ppt16",
            doc_description="Round 36 PowerPoint 16 parity deck",
            doc_status="Final",
            doc_last_modified_by="HMS Slide QA",
            doc_revision="5",
            doc_created_utc="2026-12-01T10:00:00Z",
            doc_modified_utc="2026-12-05T16:15:00Z",
            notes_header="HMS CONFIDENTIAL",
            notes_footer="Speaker Notes Deck",
            notes_date="2026-12-05",
        )
        assert meta["notes_header"] == "HMS CONFIDENTIAL"

        slide = win._deck["slides"][0]
        slide["elements"] = [
            {
                "id": "r36_box3d",
                "kind": "roundRect",
                "x_pt": 48.0,
                "y_pt": 52.0,
                "w_pt": 360.0,
                "h_pt": 170.0,
                "text": "3D Radial Badge",
                "font_family": "Calibri",
                "font_size_pt": 22.0,
                "bold": True,
                "text_color": "#FFFFFF",
                "align": "center",
                "fill_color": "#0F2B5B",
                "stroke_color": "#F59E0B",
                "stroke_pt": 2.0,
            },
            {
                "id": "r36_outline",
                "kind": "textbox",
                "x_pt": 48.0,
                "y_pt": 250.0,
                "w_pt": 360.0,
                "h_pt": 140.0,
                "text": "Nested Bullet Detail",
                "list_kind": "bullet",
                "font_family": "Calibri",
                "font_size_pt": 18.0,
                "text_color": "#0F172A",
                "align": "left",
                "fill_color": "#F8FAFC",
                "stroke_color": "#CBD5E1",
                "stroke_pt": 1.0,
            },
            {
                "id": "r36_donut",
                "kind": "chart",
                "x_pt": 450.0,
                "y_pt": 52.0,
                "w_pt": 462.0,
                "h_pt": 410.0,
                "fill_color": "#FFFFFF",
                "chart": {
                    "chart_type": "doughnut",
                    "title": "Revenue Mix",
                    "categories": ["Cloud", "Enterprise", "Services", "Support"],
                    "series": [{"name": "FY26", "values": [42, 28, 18, 12], "color": "#185ABD"}],
                    "show_data_labels": True,
                    "legend_pos": "b",
                },
            },
        ]

        res3d = win.set_element_3d_colors_and_radial_gradient(
            extrusion_pt=18.0,
            contour_pt=2.5,
            extrusion_color="#1E3A8A",
            contour_color="#F59E0B",
            fill_color="#0F2B5B",
            fill_gradient_type="circle",
            fill_gradient_mid_color="#2563EB",
            fill_gradient_mid_pos=0.5,
            fill_gradient_end="#38BDF8",
            element_id="r36_box3d",
        )
        assert res3d["extrusion_color"] == "#1E3A8A"
        assert res3d["fill_gradient_type"] == "circle"

        res_act = win.set_element_indent_level_and_click_action(
            para_indent_level=2,
            click_action="nextslide",
            click_tooltip="Jump Next",
            element_id="r36_outline",
        )
        assert res_act["para_indent_level"] == 2
        assert res_act["click_action"] == "nextslide"

        res_ch = win.set_chart_doughnut_and_data_label_options(
            doughnut_hole_size=55,
            pie_first_slice_ang=45,
            show_data_labels=True,
            data_label_show_cat_name=True,
            data_label_show_ser_name=False,
            data_label_show_percent=True,
            data_label_show_leader_lines=True,
            data_label_pos="outEnd",
            element_id="r36_donut",
        )
        assert res_ch["doughnut_hole_size"] == 55
        assert res_ch["pie_first_slice_ang"] == 45

        # Paint on real QImage canvas and ensure non-empty vibrant render
        img = QImage(960, 540, QImage.Format.Format_RGBA8888)
        img.fill(QColor("#FFFFFF"))
        p = QPainter(img)
        paint_slide(p, QRectF(0, 0, 960, 540), slide, 960.0, 540.0, {})
        p.end()
        assert img.pixelColor(220, 120) != QColor("#FFFFFF")

        out_pptx = tmp_path / "r36_ppoint.pptx"
        win.on_save_file(out_pptx)

        with zipfile.ZipFile(out_pptx, "r") as zf:
            core_xml = zf.read("docProps/core.xml").decode("utf-8")
            notes_m = zf.read("ppt/notesMasters/notesMaster1.xml").decode("utf-8")
            slide_xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            chart_xml = zf.read("ppt/charts/chart1.xml").decode("utf-8")

        assert "<cp:keywords>ooxml,r36,ppt16</cp:keywords>" in core_xml
        assert "<cp:lastModifiedBy>HMS Slide QA</cp:lastModifiedBy>" in core_xml
        assert "<cp:revision>5</cp:revision>" in core_xml
        assert "HMS CONFIDENTIAL" in notes_m
        assert "Speaker Notes Deck" in notes_m
        assert '<a:extrusionClr><a:srgbClr val="1E3A8A"/></a:extrusionClr>' in slide_xml
        assert '<a:contourClr><a:srgbClr val="F59E0B"/></a:contourClr>' in slide_xml
        assert '<a:path path="circle">' in slide_xml
        assert '<a:gs pos="50000"><a:srgbClr val="2563EB"/></a:gs>' in slide_xml
        assert 'lvl="2"' in slide_xml
        assert 'action="ppaction://hlinkshowjump?jump=nextslide"' in slide_xml
        assert '<c:holeSize val="55"/>' in chart_xml
        assert '<c:firstSliceAng val="45"/>' in chart_xml
        assert '<c:showCatName val="1"/>' in chart_xml
        assert '<c:showPercent val="1"/>' in chart_xml
        assert '<c:showLeaderLines val="1"/>' in chart_xml
        assert '<c:dLblPos' not in chart_xml  # ECMA-376 forbids dLblPos on doughnutChart

        win2 = PPointMainWindow()
        try:
            win2.on_load_file(out_pptx)
            rt_meta = win2.get_deck_core_metadata_and_notes_master()
            assert rt_meta["doc_keywords"] == "ooxml,r36,ppt16"
            assert rt_meta["notes_header"] == "HMS CONFIDENTIAL"
            els = win2._deck["slides"][0]["elements"]
            box_rt = next(e for e in els if e.get("extrusion_color"))
            assert box_rt["extrusion_color"].upper() == "#1E3A8A"
            assert box_rt["contour_color"].upper() == "#F59E0B"
            assert box_rt["fill_gradient_type"] == "circle"
            assert box_rt["fill_gradient_mid_color"].upper() == "#2563EB"
            act_rt = next(e for e in els if e.get("click_action"))
            assert act_rt["para_indent_level"] == 2
            assert act_rt["click_action"] == "nextslide"
            ch_rt = next(e for e in els if e.get("kind") == "chart")["chart"]
            assert ch_rt["doughnut_hole_size"] == 55
            assert ch_rt["pie_first_slice_ang"] == 45
            assert ch_rt["data_label_show_cat_name"] is True
            assert ch_rt["data_label_show_percent"] is True
            assert ch_rt["data_label_show_leader_lines"] is True
        finally:
            win2.close()
    finally:
        win.close()


def test_r36_04_epdf_signature_block_bookmarks_json_grid_ruler_and_split(tmp_path: Path) -> None:
    """HMS-EPDF: vector approval signature card, hierarchical bookmarks JSON, measurement grid+ruler overlay, and chapter split."""
    _ensure_qapp()
    import fitz
    from hms_office.epdf.app import EPdfMainWindow

    src_pdf = tmp_path / "r36_src.pdf"
    doc = fitz.open()
    for i, title in enumerate(("Chapter 1 Executive Summary", "Chapter 1 Details", "Chapter 2 Financial Plan", "Chapter 2 Appendix"), 1):
        pg = doc.new_page(width=595, height=842)
        pg.insert_text((48, 72), title, fontsize=18, fontname="hebo")
        pg.insert_text((48, 110), f"HMS-EPDF Round 36 sample body content on page {i}.", fontsize=11)
    doc.set_toc([
        [1, "Executive Summary", 1],
        [2, "Background", 2],
        [1, "Financial Plan", 3],
        [2, "Appendix", 4],
    ])
    doc.save(str(src_pdf))
    doc.close()

    win = EPdfMainWindow()
    try:
        win.open_path(src_pdf)
        sig = win.add_signature_block_and_approval_box(
            "Nguyen Minh Hoang",
            signer_title="VP of Engineering",
            organization="HMS Enterprise Corp",
            status_label="APPROVED",
            timestamp_utc="2026-12-05 18:00 UTC",
            page_idx=0,
            position="bottom_right",
        )
        assert sig["signed"] is True
        assert len(sig["digest_sha256"]) == 64

        toc_json = tmp_path / "toc.json"
        toc_res = win.extract_document_bookmarks_and_toc_json(dest_json=toc_json)
        assert toc_res["bookmark_count"] == 4
        assert toc_res["max_depth"] == 2
        assert len(toc_res["tree"]) == 2
        assert len(toc_res["tree"][0]["children"]) == 1
        assert toc_json.exists()

        grid_res = win.overlay_grid_and_measurement_ruler(page_idx=0, step_pt=36.0, show_rulers=True)
        assert grid_res["vertical_lines"] > 10
        assert grid_res["horizontal_lines"] > 15
        assert grid_res["ruler_ticks"] > 20

        split_dir = tmp_path / "split_chapters"
        split_res = win.split_pdf_by_bookmarks_or_ranges(split_dir, bookmark_level=1)
        assert split_res["file_count"] == 2
        assert split_res["files"][0]["page_count"] == 2
        assert split_res["files"][1]["page_count"] == 2
        for f_info in split_res["files"]:
            assert Path(f_info["path"]).exists()

        out_pdf = tmp_path / "r36_signed.pdf"
        win.engine.save(out_pdf)
        ver = fitz.open(str(out_pdf))
        txt0 = ver[0].get_text()
        ver.close()
        assert "Nguyen Minh Hoang" in txt0
        assert "DIGITAL APPROVAL" in txt0
        assert "APPROVED" in txt0
    finally:
        win.close()


def test_r36_05_publi_newsletter_spread_data_merge_bleed_crop_and_dpi_audit(tmp_path: Path) -> None:
    """HMS-EPRINT: A4 magazine newsletter spread, variable-data batch PDF merge, bleed+crop marks overlay, and image DPI audit."""
    _ensure_qapp()
    from PySide6.QtCore import QBuffer, QByteArray, QIODevice
    from PySide6.QtGui import QColor, QImage
    from hms_office.publi.app import PubliMainWindow

    win = PubliMainWindow()
    try:
        nl = win.generate_newsletter_magazine_spread_template(
            publication_title="HMS EXECUTIVE BRIEF",
            headline="Native OOXML Parity for {{client_name}}",
            issue_label="ISSUE #36",
        )
        assert nl["page_width_mm"] == 210.0
        assert nl["page_height_mm"] == 297.0
        assert nl["frame_count"] >= 25

        merge_dir = tmp_path / "merged_pdfs"
        mres = win.create_data_merge_batch_pdfs(
            [
                {"client_name": "Acme Corp", "code": "ACME"},
                {"client_name": "VietTech Labs", "code": "VTL"},
            ],
            merge_dir,
            filename_pattern="brief_{code}.pdf",
        )
        assert mres["generated_count"] == 2
        assert mres["total_replacements"] == 2
        for fp in mres["files"]:
            assert Path(fp).exists() and Path(fp).stat().st_size > 1500
        # Master template must remain untouched with {{client_name}}
        assert any("{{client_name}}" in str(fr.get("text") or "") for fr in win._pub_doc["pages"][0]["frames"])

        bleed = win.apply_bleed_and_crop_marks_overlay(bleed_mm=3.0, page_idx=0)
        assert bleed["applied"] is True
        assert bleed["crop_marks_added"] == 8
        assert bleed["trim_width_mm"] == 204.0

        # Add one crisp 300+ DPI image and one low-DPI image to verify DPI audit
        hi_im = QImage(400, 400, QImage.Format.Format_RGB32)
        hi_im.fill(QColor("#185ABD"))
        lo_im = QImage(80, 80, QImage.Format.Format_RGB32)
        lo_im.fill(QColor("#C43E1C"))

        def _b64_png(im: QImage) -> str:
            ba = QByteArray()
            buf = QBuffer(ba)
            buf.open(QIODevice.OpenModeFlag.WriteOnly)
            im.save(buf, "PNG")
            buf.close()
            return base64.b64encode(bytes(ba)).decode("ascii")

        win._pub_doc["pages"][0]["frames"].extend([
            {"id": "img_hi", "kind": "image", "x_mm": 14.0, "y_mm": 100.0, "w_mm": 25.4, "h_mm": 25.4, "image_name": "hi.png", "image_b64": _b64_png(hi_im)},
            {"id": "img_lo", "kind": "image", "x_mm": 50.0, "y_mm": 100.0, "w_mm": 50.8, "h_mm": 50.8, "image_name": "lo.png", "image_b64": _b64_png(lo_im)},
        ])
        audit = win.audit_image_dpi_and_linked_assets(min_dpi=300.0)
        assert audit["image_count"] == 2
        assert audit["low_dpi_count"] == 1
        assert audit["print_ready"] is False
    finally:
        win.close()


def test_r36_06_axess_synthetic_seed_materialized_view_html_report_and_table_diff(tmp_path: Path) -> None:
    """HMS-EDATA: deterministic synthetic seed generator, materialized summary view + refresh, HTML query report, and primary-key table row diff."""
    _ensure_qapp()
    from hms_office.axess.app import AxessMainWindow

    win = AxessMainWindow()
    try:
        win.db.conn.execute(
            "CREATE TABLE r36_orders (id INTEGER PRIMARY KEY AUTOINCREMENT, dept TEXT, email TEXT, amount REAL, status TEXT)"
        )
        win.db.conn.commit()
        seed_res = win.generate_synthetic_seed_rows("r36_orders", row_count=30, seed=123)
        assert seed_res["rows_inserted"] == 30

        mv = win.create_materialized_summary_view(
            "mv_dept_sales",
            "r36_orders",
            "dept",
            [("COUNT", "*", "order_cnt"), ("SUM", "amount", "total_amt"), ("AVG", "amount", "avg_amt")],
        )
        assert mv["row_count"] == 5

        win.db.conn.execute("INSERT INTO r36_orders(dept, email, amount, status) VALUES ('Engineering', 'extra@hms.pro.vn', 5000.0, 'approved')")
        win.db.conn.commit()
        mv2 = win.refresh_materialized_summary_view("mv_dept_sales")
        eng_before = next(r for r in mv["rows"] if r["dept"] == "Engineering")
        eng_after = next(r for r in mv2["rows"] if r["dept"] == "Engineering")
        assert eng_after["order_cnt"] == eng_before["order_cnt"] + 1

        out_html = tmp_path / "r36_report.html"
        hres = win.export_query_result_to_html_report(
            "SELECT dept, order_cnt, ROUND(total_amt, 2) AS total_amt FROM mv_dept_sales ORDER BY dept",
            out_html,
            title="Department Revenue Summary",
        )
        assert hres["row_count"] == 5
        assert out_html.exists()
        assert "Department Revenue Summary" in out_html.read_text(encoding="utf-8")

        win.db.conn.execute("CREATE TABLE r36_snap_a (sku TEXT PRIMARY KEY, qty INTEGER, price REAL)")
        win.db.conn.execute("CREATE TABLE r36_snap_b (sku TEXT PRIMARY KEY, qty INTEGER, price REAL)")
        win.db.conn.executemany("INSERT INTO r36_snap_a VALUES (?,?,?)", [("A1", 10, 5.0), ("A2", 20, 8.0), ("A3", 30, 12.0)])
        win.db.conn.executemany("INSERT INTO r36_snap_b VALUES (?,?,?)", [("A1", 10, 5.0), ("A2", 25, 8.0), ("A4", 15, 9.5)])
        win.db.conn.commit()
        diff = win.compare_two_tables_row_diff("r36_snap_a", "r36_snap_b", "sku")
        assert diff["added_keys"] == ["A4"]
        assert diff["removed_keys"] == ["A3"]
        assert diff["unchanged_count"] == 1
        assert len(diff["modified_rows"]) == 1
        assert diff["modified_rows"][0]["changes"]["qty"] == {"before": 20, "after": 25}
    finally:
        win.close()


def test_r36_07_outlok_templates_vip_digest_ics_bundle_and_follow_up_flags(tmp_path: Path) -> None:
    """HMS-EMAIL: reusable email templates, VIP senders digest, RFC 5545 .ics export/import bundle, and follow-up flags/reminders."""
    _ensure_qapp()
    from hms_office.outlok.app import OutlokMainWindow

    win = OutlokMainWindow(db_path=tmp_path / "r36_outlok.db")
    try:
        tpl = win.create_and_apply_email_template(
            "release_ready",
            "Release {{version}} Approved",
            "Hi {{name}},\nBuild {{version}} passed all quality gates.",
            variables={"version": "v3.6", "name": "Executive Team"},
            save_draft=True,
            recipients="exec@hms.pro.vn",
        )
        assert tpl["rendered_subject"] == "Release v3.6 Approved"
        assert tpl["draft_id"] > 0

        cur = win.store.conn.execute(
            "INSERT INTO messages(uid, folder, subject, sender, recipients, sent_at, body, is_html, is_read, flagged) "
            "VALUES ('vip_msg_1', 'Inbox', 'Board Deck Review', 'ceo@hms.pro.vn', 'me@hms.pro.vn', '2026-12-05T09:30:00', 'Please review.', 0, 0, 0)"
        )
        vip_msg_id = int(cur.lastrowid)
        win.store.conn.commit()

        vip_res = win.manage_vip_senders_and_digest("add", email="ceo@hms.pro.vn", display_name="CEO Office")
        assert vip_res["vip_count"] >= 1
        assert vip_res["digest_count"] >= 1
        assert vip_res["unread_vip_count"] >= 1

        win.create_recurring_calendar_series("Weekly Sync", "2026-12-07T09:00:00", count=2)
        ics_path = tmp_path / "calendar_bundle.ics"
        exp = win.export_calendar_events_to_ics_bundle(ics_path)
        assert exp["exported_count"] >= 2
        assert "BEGIN:VCALENDAR" in ics_path.read_text(encoding="utf-8")

        # Deduplication on re-import, plus importing a new event
        imp_dup = win.import_calendar_ics_bundle(ics_path)
        assert imp_dup["imported_count"] == 0
        assert imp_dup["skipped_duplicates"] >= 2

        new_ics = tmp_path / "external_event.ics"
        new_ics.write_text(
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\nUID:ext-r36-001@partner\r\nDTSTART:20261215T140000Z\r\nDTEND:20261215T150000Z\r\nSUMMARY:Partner Kickoff\r\nLOCATION:Hanoi HQ\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n",
            encoding="utf-8",
        )
        imp_new = win.import_calendar_ics_bundle(new_ics)
        assert imp_new["imported_count"] == 1

        fl_set = win.manage_follow_up_flags_and_reminders(
            action="set",
            message_id=vip_msg_id,
            due_iso="2026-12-06T17:00:00",
            note="Send finalized KPI slide",
        )
        assert fl_set["open_count"] == 1
        fl_done = win.manage_follow_up_flags_and_reminders(action="complete", message_id=vip_msg_id)
        assert fl_done["open_count"] == 0
        assert fl_done["completed_count"] == 1
    finally:
        win.close()


def test_r36_08_onote_roadmap_weekly_digest_native_docx_export_and_bookmarks_crosslinks(tmp_path: Path) -> None:
    """HMS-ENOTE: project roadmap page, weekly review digest, native Word 16 .docx outline export, and persistent bookmarks/cross-links."""
    _ensure_qapp()
    from hms_office.onote.app import ONoteMainWindow

    win = ONoteMainWindow()
    try:
        rm = win.create_project_roadmap_milestone_page(
            "HMS Suite 2026",
            milestones=[
                {"quarter": "Q1", "title": "OOXML Rust Core", "owner": "core", "status": "DONE"},
                {"quarter": "Q2", "title": "DirectWrite Polish", "owner": "ui", "status": "IN PROGRESS"},
            ],
        )
        assert rm["milestone_count"] == 2
        assert rm["block_count"] == 3

        wk = win.generate_weekly_review_digest_page(week_label="2026-W49")
        assert wk["week_label"] == "2026-W49"
        assert wk["open_tasks"] >= 2

        bm1 = win.manage_page_bookmarks_and_cross_links("add", page_id=rm["page_id"], label="Master Roadmap")
        assert bm1["bookmark_count"] == 1
        assert bm1["bookmarks"][0]["exists"] is True

        xl = win.manage_page_bookmarks_and_cross_links(
            "add",
            page_id=wk["page_id"],
            target_page_id=rm["page_id"],
            label="tracks roadmap",
        )
        assert xl["cross_link_count"] == 1
        assert xl["cross_links"][0]["valid"] is True

        out_docx = tmp_path / "r36_notebook_outline.docx"
        dx = win.export_notebook_to_docx_outline(out_docx)
        assert out_docx.exists()
        assert dx["docx_bytes"] > 2000
        with zipfile.ZipFile(out_docx, "r") as zf:
            doc_xml = zf.read("word/document.xml").decode("utf-8")
        assert "Roadmap: HMS Suite 2026" in doc_xml
        assert "Weekly Review 2026-W49" in doc_xml
    finally:
        win.close()
