"""Round 20 REA-driven Office 16 & Pro PDF parity verification across all 7 HMS-ESUITE apps."""

from __future__ import annotations

import json
from pathlib import Path
import zipfile

import fitz
import openpyxl
from PySide6.QtGui import QColor, QImage

import hms_office_core
from hms_office.axess.app import AxessMainWindow
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.epdf.app import EPdfMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def _isolated_paths(tmp_path: Path, app_key: str) -> SuiteRuntimePaths:
    return SuiteRuntimePaths(
        app_key=app_key,
        install_dir=tmp_path,
        resource_root=tmp_path,
        data_dir=tmp_path / f"{app_key}_data",
        portable=False,
    )


def test_r20_epdf_auto_bookmarks_search_redact_extract_images_and_links(qapp, tmp_path: Path) -> None:
    # Build a 2-page PDF containing styled headings, confidential tokens, and an embedded PNG image.
    img_path = tmp_path / "badge.png"
    qim = QImage(96, 64, QImage.Format.Format_ARGB32)
    qim.fill(QColor("#185ABD"))
    assert qim.save(str(img_path), "PNG")

    src_pdf = tmp_path / "r20_epdf_src.pdf"
    doc = fitz.open()
    p1 = doc.new_page(width=595, height=842)
    p1.insert_text((56, 72), "CHAPTER 1 OVERVIEW", fontsize=18.0, fontname="helv")
    p1.insert_text((56, 110), "1.1 Scope Summary", fontsize=14.0, fontname="helv")
    p1.insert_text((56, 148), "Contract secret code: SECRET-9941 and SSN 123-45-6789.", fontsize=11.0, fontname="helv")
    p1.insert_image(fitz.Rect(56, 200, 180, 280), filename=str(img_path))
    p2 = doc.new_page(width=595, height=842)
    p2.insert_text((56, 72), "CHAPTER 2 DETAILS", fontsize=18.0, fontname="helv")
    p2.insert_text((56, 115), "Secondary secret reference: SECRET-9941 for audit.", fontsize=11.0, fontname="helv")
    doc.save(str(src_pdf))
    doc.close()

    win = EPdfMainWindow()
    try:
        assert win.open_path(src_pdf)
        # 1. Auto-generate multi-level TOC bookmarks
        toc = win.auto_generate_bookmarks(min_font_size=13.5, h1_font_size=16.0)
        assert len(toc) >= 3
        assert toc[0][0] == 1 and "CHAPTER 1" in toc[0][1]
        assert any(lvl == 2 and "1.1" in title for lvl, title, _p in toc)
        assert any(lvl == 1 and "CHAPTER 2" in title and pg == 2 for lvl, title, pg in toc)
        assert win.bookmark_tree.topLevelItemCount() >= 3

        # 2. Extract embedded raster images
        img_out = win.extract_images_to(tmp_path / "extracted_imgs")
        assert len(img_out) == 1
        assert img_out[0].is_file() and img_out[0].stat().st_size > 80

        # 3. Insert external URI & internal page-jump links
        lk_uri = win.add_link(0, (56, 300, 260, 324), "https://hms.pro.vn/docs")
        lk_goto = win.add_link(0, (56, 336, 260, 360), 1)
        assert lk_uri["kind"] == "uri" and lk_goto["kind"] == "goto" and lk_goto["target_page"] == 1
        links = win.list_links(0)
        assert any(l["uri"] == "https://hms.pro.vn/docs" for l in links)
        assert any(l["kind"] == "goto" and l["target_page"] == 1 for l in links)

        # 4. Search & Redact across ALL pages (plain text + regex)
        cnt_plain = win.redact_search_text("SECRET-9941", label="TOP SECRET")
        cnt_rx = win.redact_search_text(r"\b\d{3}-\d{2}-\d{4}\b", regex=True, label="PII")
        assert cnt_plain == 2
        assert cnt_rx == 1

        saved = tmp_path / "r20_epdf_out.pdf"
        win.save_document(saved)
        reopened = fitz.open(str(saved))
        try:
            full_text = "\n".join(reopened[i].get_text("text") for i in range(reopened.page_count))
            assert "SECRET-9941" not in full_text
            assert "123-45-6789" not in full_text
            assert len(reopened.get_toc()) >= 3
        finally:
            reopened.close()
    finally:
        win.set_dirty(False)
        win._dirty = False
        win.close()


def test_r20_werd_cant_split_table_caption_exact_spacing_custom_props_and_app_stats(qapp, tmp_path: Path) -> None:
    win = WerdMainWindow()
    try:
        win.on_new_template("report")
        cur = win.editor.textCursor()
        cur.movePosition(cur.MoveOperation.Start)
        win.editor.setTextCursor(cur)
        tw = win.set_exact_line_spacing_pt(18.0)
        assert tw == 360
        assert win.set_table_cant_split(True) is True
        assert win.set_table_caption("Bảng tổng hợp tiến độ Vòng 20") == "Bảng tổng hợp tiến độ Vòng 20"
        win.set_custom_property("ProjectCode", "HMS-2026-R20")
        win.set_custom_property("Department", "Kỹ thuật")
        assert win.get_custom_properties()["ProjectCode"] == "HMS-2026-R20"

        out_docx = tmp_path / "r20_werd.docx"
        win.on_save_file(out_docx)
        with zipfile.ZipFile(out_docx, "r") as zf:
            doc_xml = zf.read("word/document.xml").decode("utf-8")
            custom_xml = zf.read("docProps/custom.xml").decode("utf-8")
            app_xml = zf.read("docProps/app.xml").decode("utf-8")
            assert "<w:cantSplit/>" in doc_xml
            assert "w:tblCaption" in doc_xml and "Vòng 20" in doc_xml
            assert 'w:lineRule="exact"' in doc_xml and 'w:line="360"' in doc_xml
            assert 'name="ProjectCode"' in custom_xml and "HMS-2026-R20" in custom_xml
            assert "<Characters>" in app_xml and "<Lines>" in app_xml

        win2 = WerdMainWindow()
        try:
            win2.on_load_file(out_docx)
            m = win2.to_document_model()
            assert m["custom_props"]["ProjectCode"] == "HMS-2026-R20"
            assert m["custom_props"]["Department"] == "Kỹ thuật"
            p0 = next(b for b in m["blocks"] if b["kind"] == "paragraph")
            assert p0["line_spacing_exact_twips"] == 360
            t0 = next(b for b in m["blocks"] if b["kind"] == "table")
            assert t0["cant_split_rows"] is True
            assert t0["caption"] == "Bảng tổng hợp tiến độ Vòng 20"
        finally:
            win2.set_dirty(False)
            win2._dirty = False
            win2.close()
    finally:
        win.set_dirty(False)
        win._dirty = False
        win.close()


def test_r20_ppoint_extended_charts_data_labels_alt_text_and_summary_zoom(qapp, tmp_path: Path) -> None:
    win = PPointMainWindow()
    try:
        win.on_new_template("blank")
        el_h = win.insert_chart(
            "bar_h",
            "Doanh số theo khu vực",
            ["Bắc", "Trung", "Nam"],
            [{"name": "2026", "values": [120, 95, 160], "color": "#185ABD"}],
            x_pt=40, y_pt=90, w_pt=420, h_pt=220,
            show_data_labels=True,
            alt_text="Biểu đồ thanh ngang tiến độ",
        )
        assert el_h["chart"]["chart_type"] == "bar_h"
        assert el_h["chart"]["show_data_labels"] is True
        assert el_h["alt_text"] == "Biểu đồ thanh ngang tiến độ"

        win.insert_chart(
            "area",
            "Xu hướng tăng trưởng",
            ["Q1", "Q2", "Q3"],
            [{"name": "Tăng trưởng", "values": [40, 75, 115], "color": "#0F766E"}],
            x_pt=480, y_pt=90, w_pt=420, h_pt=220,
            show_data_labels=True,
        )
        el_d = win.insert_chart(
            "doughnut",
            "Tỷ trọng kênh bán",
            ["Web", "App", "Đại lý"],
            [{"name": "Tỷ trọng", "values": [45, 35, 20], "color": "#C43E1C"}],
            x_pt=250, y_pt=320, w_pt=440, h_pt=200,
            show_data_labels=True,
        )
        assert win.set_element_alt_text("Biểu đồ vòng cơ cấu") == "Biểu đồ vòng cơ cấu"
        assert el_d["alt_text"] == "Biểu đồ vòng cơ cấu"

        # Insert Summary Zoom TOC slide at index 0
        z_slide = win.create_summary_zoom_slide("Mục lục Tổng quan")
        assert len(win._deck["slides"]) == 2
        assert z_slide["elements"][1]["hyperlink"] == "slide:2"

        out_pptx = tmp_path / "r20_ppoint.pptx"
        win.on_save_file(out_pptx)
        with zipfile.ZipFile(out_pptx, "r") as zf:
            names = set(zf.namelist())
            assert {"ppt/charts/chart1.xml", "ppt/charts/chart2.xml", "ppt/charts/chart3.xml"} <= names
            c1 = zf.read("ppt/charts/chart1.xml").decode("utf-8")
            c2 = zf.read("ppt/charts/chart2.xml").decode("utf-8")
            c3 = zf.read("ppt/charts/chart3.xml").decode("utf-8")
            assert '<c:barDir val="bar"/>' in c1 and '<c:showVal val="1"/>' in c1
            assert "<c:areaChart>" in c2 and '<c:showVal val="1"/>' in c2
            assert "<c:doughnutChart>" in c3 and '<c:holeSize val="50"/>' in c3
            s2 = zf.read("ppt/slides/slide2.xml").decode("utf-8")
            assert "Biểu đồ thanh ngang tiến độ" in s2

        raw = json.loads(hms_office_core.ppt_read_pptx_json(str(out_pptx)))
        charts = [e for e in raw["slides"][1]["elements"] if e["kind"] == "chart"]
        assert [c["chart"]["chart_type"] for c in charts] == ["bar_h", "area", "doughnut"]
        assert all(c["chart"]["show_data_labels"] is True for c in charts)
        assert charts[0]["alt_text"] == "Biểu đồ thanh ngang tiến độ"
    finally:
        win.set_dirty(False)
        win._dirty = False
        win.close()


def test_r20_publi_polygon_star_svg_and_pack_and_go_zip(qapp, tmp_path: Path) -> None:
    win = PubliMainWindow()
    try:
        win.on_new_template("flyer")
        star = win.insert_polygon_frame(sides=5, star_inner_ratio=0.45, x_mm=142.0, y_mm=28.0, w_mm=44.0, h_mm=44.0, text="HOT")
        hexa = win.insert_polygon_frame(sides=6, star_inner_ratio=0.0, x_mm=142.0, y_mm=80.0, w_mm=44.0, h_mm=44.0, fill_color="#0F766E", stroke_color="#115E59", text="VIP")
        assert star["kind"] == "polygon" and star["sides"] == 5
        assert hexa["kind"] == "polygon" and hexa["sides"] == 6

        svg = hms_office_core.publi_page_svg(json.dumps(win._pub_doc, ensure_ascii=False), 0)
        assert svg.count('data-polygon-frame="true"') == 2

        pack_zip = tmp_path / "commercial_press_r20.zip"
        manifest = win.pack_and_go(pack_zip)
        assert pack_zip.is_file()
        assert manifest["page_count"] >= 1
        with zipfile.ZipFile(pack_zip, "r") as zf:
            names = set(zf.namelist())
            assert {"publication.hpub", "print_ready.pdf", "pages/page_01.svg", "preflight_report.json", "manifest.json"} <= names
            m_data = json.loads(zf.read("manifest.json").decode("utf-8"))
            assert m_data["product"] == "HMS-EPRINT Pack-and-Go"
            assert zf.getinfo("print_ready.pdf").file_size > 500
    finally:
        win.set_dirty(False)
        win._dirty = False
        win.close()


def test_r20_axess_audit_trail_make_table_and_export_all_tables_xlsx(qapp, tmp_path: Path) -> None:
    win = AxessMainWindow()
    try:
        win.db.create_table("SanPham", [("MaSP", "TEXT"), ("TenSP", "TEXT"), ("DonGia", "INTEGER"), ("TonKho", "INTEGER")])
        trgs = win.enable_audit_trail("SanPham")
        assert len(trgs) == 3

        # Trigger INSERT, UPDATE, DELETE on SanPham
        win.db.execute_sql("INSERT INTO SanPham(MaSP, TenSP, DonGia, TonKho) VALUES ('SP01', 'Bộ điều khiển CNC', 1800000, 5)")
        win.db.execute_sql("INSERT INTO SanPham(MaSP, TenSP, DonGia, TonKho) VALUES ('SP99', 'Cảm biến R20', 250000, 12)")
        win.db.execute_sql("UPDATE SanPham SET TenSP = 'Cảm biến R20 Pro' WHERE MaSP = 'SP99'")
        win.db.execute_sql("DELETE FROM SanPham WHERE MaSP = 'SP99'")
        logs = win.list_audit_log("SanPham")
        actions = [e["action"] for e in logs]
        assert {"INSERT", "UPDATE", "DELETE"} <= set(actions)
        assert any("Cảm biến R20 -> Cảm biến R20 Pro" in e["details"] for e in logs)

        # Make-Table Action Query
        n_rows = win.make_table_from_query("SELECT MaSP, TenSP, DonGia FROM SanPham WHERE DonGia > 0", "BangGiaR20")
        assert n_rows >= 1
        assert "BangGiaR20" in win.db.list_tables()

        # Multi-sheet full-DB XLSX export
        xlsx_out = tmp_path / "full_db_r20.xlsx"
        counts = win.export_all_tables_xlsx(xlsx_out)
        assert xlsx_out.is_file()
        assert "SanPham" in counts and "BangGiaR20" in counts
        wb = openpyxl.load_workbook(xlsx_out, read_only=True)
        try:
            assert "SanPham" in wb.sheetnames and "BangGiaR20" in wb.sheetnames
        finally:
            wb.close()
    finally:
        win.set_dirty(False)
        win._dirty = False
        win.close()


def test_r20_outlok_templates_focused_inbox_and_rfc2047_eml_import(qapp, tmp_path: Path) -> None:
    win = OutlokMainWindow(runtime_paths=_isolated_paths(tmp_path, "email"))
    try:
        # 1. Mail templates with {{Variable}} rendering
        assert win.save_mail_template(
            "BaoGia",
            "Báo giá dự án {{Project}} cho {{Client}}",
            "Kính gửi {{Client}},\nTổng giá trị dự án {{Project}} là {{Amount}} VNĐ.",
        ) == "BaoGia"
        assert any(t["name"] == "BaoGia" for t in win.list_mail_templates())
        rendered = win.render_mail_template("BaoGia", {"Project": "HMS-R20", "Client": "Công ty Minh An", "Amount": "450.000.000"})
        assert rendered["subject"] == "Báo giá dự án HMS-R20 cho Công ty Minh An"
        assert "450.000.000 VNĐ" in rendered["body"]

        # 2. Focused vs Other Inbox classifier
        win.store.add_message(
            folder="Inbox",
            subject="Hợp đồng triển khai khẩn",
            sender="Giám đốc <gd@partner.vn>",
            recipients="me@hms.local",
            body="Vui lòng xem hồ sơ đính kèm.",
            importance="High",
        )
        win.store.add_message(
            folder="Inbox",
            subject="Weekly Newsletter Digest",
            sender="News <noreply@marketing.example.com>",
            recipients="me@hms.local",
            body="Click unsubscribe to opt out.",
        )
        focused = win.list_focused_messages("Inbox", bucket="focused")
        other = win.list_focused_messages("Inbox", bucket="other")
        assert any("Hợp đồng triển khai khẩn" in m["subject"] for m in focused)
        assert any("Weekly Newsletter Digest" in m["subject"] for m in other)
        assert not any("Weekly Newsletter Digest" in m["subject"] for m in focused)

        # 3. RFC 2047 MIME Header decoding (direct + .eml import)
        decoded = win.decode_mime_header("=?UTF-8?B?QsOhbyBjw6FvIHRow6FuZyAxMg==?= - =?UTF-8?Q?Kh=E1=BA=A9n?=")
        assert decoded == "Báo cáo tháng 12 - Khẩn"
        eml_path = tmp_path / "encoded_r20.eml"
        eml_path.write_bytes(
            b"From: =?UTF-8?B?Tmd1eeG7hW4gQW4=?= <an@hms.local>\r\n"
            b"To: me@hms.local\r\n"
            b"Subject: =?UTF-8?B?QsOhbyBjw6FvIHRow6FuZyAxMg==?=\r\n"
            b"Content-Type: text/plain; charset=utf-8\r\n\r\n"
            b"Noi dung bao cao."
        )
        mid = win.store.import_eml_file(eml_path, folder="Inbox")
        imported = next(m for m in win.store.list_messages(folder="Inbox") if int(m["id"]) == mid)
        assert imported["subject"] == "Báo cáo tháng 12"
        assert "Nguyễn An" in imported["sender"]
    finally:
        win.set_dirty(False)
        win._dirty = False
        win.close()


def test_r20_onote_wiki_backlinks_html_wiki_export_and_stats(qapp, tmp_path: Path) -> None:
    win = ONoteMainWindow()
    try:
        win.on_new_template("blank")
        sec0 = win._nb["sections"][0]
        sec0["pages"][0]["title"] = "Kiến trúc lõi"
        target_id = sec0["pages"][0]["id"]
        # Add second page referencing the first via [[Kiến trúc lõi]]
        sec0["pages"].append(
            {
                "id": "pg_ref_r20",
                "title": "Kế hoạch Vòng 20",
                "created_at": "2026-12-05 02:00",
                "level": 0,
                "tags_meta": ["round20", "wiki"],
                "blocks": [],
                "ink_strokes": [],
            }
        )
        win._page_idx = len(sec0["pages"]) - 1
        blk = win.insert_wiki_link("Kiến trúc lõi", note_text="Xem mục bảo mật CFG và Zero-PDB.")
        assert "[[Kiến trúc lõi]]" in blk["body"]
        assert blk["link_url"].endswith(f"/{target_id}")

        backlinks = win.find_backlinks(target_id)
        assert len(backlinks) == 1
        assert backlinks[0]["page_id"] == "pg_ref_r20"

        html_idx = win.export_html_notebook(tmp_path / "html_wiki")
        assert html_idx.is_file()
        ref_html = (tmp_path / "html_wiki" / "page_pg_ref_r20.html").read_text(encoding="utf-8")
        assert f'href="page_{target_id}.html"' in ref_html
        assert "#round20" in ref_html

        stats = win.get_notebook_stats()
        assert stats["sections"] >= 1
        assert stats["pages"] >= 2
        assert stats["blocks"] >= 1
        assert stats["words"] >= 5
    finally:
        win.set_dirty(False)
        win._dirty = False
        win.close()
