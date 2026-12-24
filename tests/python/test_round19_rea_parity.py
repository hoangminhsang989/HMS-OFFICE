"""Round 19 REA & Office 16 / Foxit Pro parity tests across all 7 HMS-ESUITE apps."""

from __future__ import annotations

import json
from pathlib import Path
import zipfile

import fitz
import hms_office_core
from PySide6.QtCore import QRectF
from PySide6.QtGui import QColor, QFont, QImage, QPainter

from hms_office.axess.app import AxessMainWindow
from hms_office.epdf.app import EPdfMainWindow
from hms_office.epdf.pdf_engine import PdfDocumentEngine
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.ppoint.canvas import paint_slide
from hms_office.publi.app import PubliMainWindow
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.werd.app import WerdMainWindow


def _isolated_paths(tmp_path: Path, app_key: str) -> SuiteRuntimePaths:
    repo = Path(__file__).resolve().parents[2]
    data_dir = tmp_path / f"{app_key}_data"
    data_dir.mkdir(parents=True, exist_ok=True)
    return SuiteRuntimePaths(
        app_key=app_key,
        install_dir=repo,
        resource_root=repo / "resources",
        data_dir=data_dir,
        portable=False,
    )


def _close_clean(win) -> None:
    if hasattr(win, "set_dirty"):
        win.set_dirty(False)
    win._dirty = False
    win.close()


def test_r19_epdf_offline_winrt_ocr_attachments_ocg_and_facing(qapp, tmp_path: Path) -> None:
    # 1. Create a genuine image-only scanned PDF with ZERO text layer
    scan_png = tmp_path / "scanned_invoice.png"
    img = QImage(1240, 620, QImage.Format.Format_ARGB32)
    img.fill(QColor("#FFFFFF"))
    p = QPainter(img)
    p.setPen(QColor("#0F172A"))
    f = QFont("Arial", 42)
    f.setBold(True)
    p.setFont(f)
    p.drawText(80, 190, "HMS-EPDF OFFLINE WINDOWS OCR 2026")
    p.setFont(QFont("Arial", 28))
    p.drawText(80, 310, "INVOICE NUMBER 88421 APPROVED")
    p.end()
    assert img.save(str(scan_png), "PNG")

    scanned_pdf = tmp_path / "scanned_only.pdf"
    PdfDocumentEngine.create_from_images([scan_png], scanned_pdf)

    w = EPdfMainWindow()
    try:
        w.open_path(scanned_pdf)
        # Confirm image-only PDF initially has ZERO searchable text
        assert w.engine.extract_page_text(0).strip() == ""
        assert w.engine.search_text("OFFLINE") == []

        # Run real offline Windows WinRT OCR -> invisible searchable text layer
        ocr_res = w.ocr_current_page(dpi=200)
        assert ocr_res["word_count"] >= 5
        extracted = w.engine.extract_page_text(0).upper()
        assert "OFFLINE" in extracted
        assert "2026" in extracted
        hits = w.engine.search_text("OFFLINE")
        assert len(hits) >= 1 and hits[0]["page_idx"] == 0

        # 2. PDF Portfolio / Embedded Attachments (excluding internal crypto seal)
        att_src = tmp_path / "spec_notes.txt"
        att_src.write_text("Tài liệu đính kèm Round 19", encoding="utf-8")
        key = w.add_attachment(att_src, desc="Thông số kỹ thuật")
        assert key == "spec_notes.txt"
        atts = w.list_attachments()
        assert any(a["name"] == "spec_notes.txt" for a in atts)
        out_att = tmp_path / "extracted_spec.txt"
        w.extract_attachment("spec_notes.txt", out_att)
        assert out_att.read_text(encoding="utf-8") == "Tài liệu đính kèm Round 19"

        # 3. PDF OCG Layers (Foxit LayerPanel parity)
        xref = w.add_layer_watermark("ConfidentialLayer", "SECRET_LAYER_TOKEN", page_indices=[0])
        layers = w.list_layers()
        assert any(ly["xref"] == xref and ly["on"] is True for ly in layers)
        assert "SECRET_LAYER_TOKEN" in w.engine.extract_page_text(0)
        assert w.set_layer_visible(xref, False)
        assert "SECRET_LAYER_TOKEN" not in w.engine.extract_page_text(0)
        assert w.set_layer_visible(xref, True)
        assert "SECRET_LAYER_TOKEN" in w.engine.extract_page_text(0)

        # 4. Two-Page Facing Spread View
        w.insert_blank_after_current()
        w.go_to_page(0)
        single_w = w.canvas.width()
        assert w.set_facing_view(True) is True
        facing_w = w.canvas.width()
        assert facing_w > single_w * 1.5

        # Save and confirm searchable OCR text & attachment survive save/reopen
        out_pdf = tmp_path / "searchable_r19.pdf"
        w.save_document(out_pdf)
        assert w.delete_attachment("spec_notes.txt") is True
        assert w.list_attachments() == []
    finally:
        _close_clean(w)

    eng2 = PdfDocumentEngine()
    try:
        eng2.open(out_pdf)
        assert "OFFLINE" in eng2.extract_page_text(0).upper()
        assert any(a["name"] == "spec_notes.txt" for a in eng2.list_attachments())
    finally:
        eng2.close()


def test_r19_werd_protection_mirror_margins_border_style_and_run_shading(qapp, tmp_path: Path) -> None:
    w = WerdMainWindow()
    try:
        w.editor.clear()
        cur = w.editor.textCursor()
        cur.insertText("Điều khoản bảo mật Round 19")
        cur.select(cur.SelectionType.LineUnderCursor)
        w.editor.setTextCursor(cur)
        assert w.set_run_shading("#E0F2FE") is True
        assert w.set_paragraph_border_style("double", "#185ABD", bottom_only=True) is True
        assert w.set_mirror_margins(True) is True
        assert w.set_header_footer_distance(540, 500) == (540, 500)
        assert w.set_restrict_editing(True) is True
        assert w.editor.isReadOnly() is True

        out_docx = tmp_path / "werd_r19.docx"
        w.on_save_file(out_docx)
    finally:
        _close_clean(w)

    with zipfile.ZipFile(out_docx, "r") as zf:
        settings_xml = zf.read("word/settings.xml").decode("utf-8")
        doc_xml = zf.read("word/document.xml").decode("utf-8")
    assert "<w:mirrorMargins/>" in settings_xml
    assert 'w:edit="readOnly"' in settings_xml and 'w:enforcement="1"' in settings_xml
    assert 'w:header="540" w:footer="500"' in doc_xml
    assert 'w:val="double"' in doc_xml
    assert 'w:fill="e0f2fe"' in doc_xml.lower()

    w2 = WerdMainWindow()
    try:
        w2.on_load_file(out_docx)
        assert w2._read_only_protection is True
        assert w2.editor.isReadOnly() is True
        assert w2._mirror_margins is True
        assert int(w2._page_setup.get("header_dist_twips", 0)) == 540
        assert int(w2._page_setup.get("footer_dist_twips", 0)) == 500
        model = w2.to_document_model()
        p0 = model["blocks"][0]
        assert p0["border_style"] == "double"
        assert p0["border_bottom_only"] is True
        assert p0["runs"][0]["shading"].lower() == "#e0f2fe"
    finally:
        _close_clean(w2)


def test_r19_ppoint_native_charts_theme_accent_and_ratio(qapp, tmp_path: Path) -> None:
    w = PPointMainWindow()
    try:
        assert w.set_theme_accent("#185ABD") == "#185ABD"
        assert w.set_aspect_ratio("4:3") == (720.0, 540.0)
        assert w.set_aspect_ratio("16:9") == (960.0, 540.0)
        el_bar = w.insert_chart(
            "bar",
            "Doanh thu HMS 2026",
            ["Q1", "Q2", "Q3", "Q4"],
            [
                {"name": "Mục tiêu", "values": [120.0, 150.0, 180.0, 210.0], "color": "#185ABD"},
                {"name": "Thực tế", "values": [135.0, 162.0, 195.0, 240.0], "color": "#C43E1C"},
            ],
            x_pt=40.0,
            y_pt=120.0,
            w_pt=430.0,
            h_pt=320.0,
        )
        el_pie = w.insert_chart(
            "pie",
            "Thị phần gói",
            ["Pro", "Team", "Enterprise"],
            [{"name": "Tỷ trọng", "values": [55.0, 30.0, 15.0], "color": "#0F766E"}],
            x_pt=490.0,
            y_pt=120.0,
            w_pt=420.0,
            h_pt=320.0,
        )
        assert el_bar["kind"] == "chart"
        assert el_pie["kind"] == "chart"

        # Verify canvas renders chart pixels cleanly without error
        im = QImage(960, 540, QImage.Format.Format_ARGB32)
        im.fill(QColor("#FFFFFF"))
        p = QPainter(im)
        paint_slide(p, QRectF(0, 0, 960, 540), w._cur_slide(), 960.0, 540.0, w._deck.get("media") or {})
        p.end()
        assert not im.isNull()

        out_pptx = tmp_path / "charts_r19.pptx"
        w.on_save_file(out_pptx)
    finally:
        _close_clean(w)

    with zipfile.ZipFile(out_pptx, "r") as zf:
        names = set(zf.namelist())
        assert "ppt/charts/chart1.xml" in names
        assert "ppt/charts/chart2.xml" in names
        assert 'val="185ABD"' in zf.read("ppt/theme/theme1.xml").decode("utf-8")

    w2 = PPointMainWindow()
    try:
        w2.on_load_file(out_pptx)
        assert w2._deck.get("theme_accent", "").upper() == "#185ABD"
        charts = [el for el in w2._cur_slide().get("elements") or [] if el.get("kind") == "chart"]
        assert len(charts) == 2
        assert charts[0]["chart"]["chart_type"] == "bar"
        assert charts[0]["chart"]["title"] == "Doanh thu HMS 2026"
        assert len(charts[0]["chart"]["series"]) == 2
        assert charts[1]["chart"]["chart_type"] == "pie"
    finally:
        _close_clean(w2)


def test_r19_publi_barcode_and_booklet_imposition(qapp, tmp_path: Path) -> None:
    w = PubliMainWindow()
    try:
        bc = w.insert_barcode_frame("HMS-2026-R19", x_mm=20.0, y_mm=65.0, w_mm=72.0, h_mm=22.0)
        assert bc["kind"] == "barcode"
        assert bc["barcode_data"] == "HMS-2026-R19"
        svg = hms_office_core.publi_page_svg(json.dumps(w._pub_doc, ensure_ascii=False), 0)
        assert 'data-barcode-frame="true"' in svg
        assert "HMS-2026-R19" in svg

        # Ensure 4 pages for saddle-stitch booklet imposition: [(4, 1), (2, 3)]
        while len(w._pub_doc["pages"]) < 4:
            idx = len(w._pub_doc["pages"]) + 1
            w._pub_doc["pages"].append({"id": f"p{idx}", "name": f"Trang {idx}", "bg_color": "#FFFFFF", "frames": []})
        booklet_pdf = tmp_path / "booklet_r19.pdf"
        pairs = w.export_booklet_pdf(booklet_pdf)
        assert pairs == [(4, 1), (2, 3)]
        assert booklet_pdf.exists() and booklet_pdf.stat().st_size > 1000
        doc = fitz.open(str(booklet_pdf))
        try:
            assert doc.page_count == 2
            assert doc[0].rect.width > doc[0].rect.height
        finally:
            doc.close()
    finally:
        _close_clean(w)


def test_r19_axess_schema_diff_action_preview_and_html_report(qapp, tmp_path: Path) -> None:
    w = AxessMainWindow()
    try:
        w.db.create_table("Orders_2025", [("OrderID", "INTEGER"), ("Customer", "TEXT"), ("Amount", "INTEGER")])
        w.db.create_table("Orders_2026", [("OrderID", "INTEGER"), ("Customer", "TEXT"), ("Amount", "REAL"), ("Channel", "TEXT")])
        w.db.conn.execute("INSERT INTO Orders_2025(OrderID, Customer, Amount) VALUES (1, 'An', 100), (2, 'Binh', 250)")
        w.db.conn.execute(
            "INSERT INTO Orders_2026(OrderID, Customer, Amount, Channel) VALUES (1, 'An', 120.5, 'Online'), (2, 'Binh', 310.0, 'Direct'), (3, 'Chi <VIP>', 490.0, 'Online')"
        )
        w.db.conn.commit()

        diff = w.compare_tables("Orders_2025", "Orders_2026")
        assert diff["added_columns"] == ["Channel"]
        assert diff["removed_columns"] == []
        assert len(diff["type_changes"]) == 1 and diff["type_changes"][0]["column"] == "Amount"
        assert diff["count_a"] == 2 and diff["count_b"] == 3 and diff["row_delta"] == 1

        prev = w.preview_action_query("Orders_2026", "Channel = ? AND Amount >= ?", params=("Online", 100.0))
        assert prev["matched_rows"] == 2
        assert len(prev["sample_rows"]) == 2

        html_out = tmp_path / "orders_report.html"
        w.export_query_html("SELECT OrderID, Customer, Amount, Channel FROM Orders_2026 ORDER BY OrderID", html_out, title="Báo cáo Đơn hàng 2026")
        html_txt = html_out.read_text(encoding="utf-8")
        assert "Báo cáo Đơn hàng 2026" in html_txt
        assert "Chi &lt;VIP&gt;" in html_txt
        assert "Tổng số dòng: 3" in html_txt
    finally:
        _close_clean(w)


def test_r19_outlok_mbox_autoarchive_and_storage_stats(qapp, tmp_path: Path) -> None:
    paths = _isolated_paths(tmp_path, "email")
    w = OutlokMainWindow(runtime_paths=paths)
    try:
        w.store.add_message(
            folder="Inbox",
            subject="Báo cáo cũ Q1",
            sender="Nguyễn Sáng <sang@hms.local>",
            recipients="team@hms.local",
            sent_at="2025-03-10T09:00:00Z",
            body="Xin chào,\nFrom phòng kỹ thuật gửi báo cáo.",
            importance="High",
            is_read=0,
        )
        w.store.add_message(
            folder="Inbox",
            subject="Kế hoạch mới Q4",
            sender="lead@hms.local",
            recipients="team@hms.local",
            sent_at="2026-12-05T10:00:00Z",
            body="Bản cập nhật mới nhất.",
            is_read=1,
        )

        mbox_file = tmp_path / "inbox_export.mbox"
        exported = w.export_folder_mbox("Inbox", mbox_file)
        assert exported >= 2
        assert ">From phòng kỹ thuật" in mbox_file.read_text(encoding="utf-8")

        w.store.create_folder("ImportedMbox")
        imported = w.import_mbox_file(mbox_file, folder="ImportedMbox")
        assert imported == exported
        imp_msgs = w.store.list_messages(folder="ImportedMbox")
        assert any("From phòng kỹ thuật gửi báo cáo." in m["body"] for m in imp_msgs)

        moved = w.archive_older_than("2026-01-01", source_folder="Inbox", target_folder="Archive")
        assert moved >= 1
        arch_msgs = w.store.list_messages(folder="Archive")
        assert any(m["subject"] == "Báo cáo cũ Q1" for m in arch_msgs)

        stats = w.list_storage_stats()
        assert stats["total_messages"] >= 4
        assert stats["total_bytes"] > 0
        assert any(f["folder"] == "Archive" for f in stats["folders"])
    finally:
        _close_clean(w)


def test_r19_onote_section_groups_tags_and_markdown_import(qapp, tmp_path: Path) -> None:
    w = ONoteMainWindow()
    try:
        assert w.set_section_group(0, "Dự án Q4") == "Dự án Q4"
        groups = w.list_section_groups()
        assert "Dự án Q4" in groups

        md_src = tmp_path / "sprint_plan.md"
        md_src.write_text(
            "# Kế hoạch Sprint 19\n\n"
            "Tags: Release, Priority, OCR\n\n"
            "## - [ ] Danh sách kiểm thử\n"
            "- [ ] Kiểm thử OCR WinRT offline\n"
            "- [x] Bật CFG cho hms_excel_core\n\n"
            "## Ma trận bàn giao\n"
            "| Ứng dụng | Trạng thái |\n"
            "| --- | --- |\n"
            "| HMS-EPDF | Hoàn thành |\n",
            encoding="utf-8",
        )
        pg = w.import_markdown_file(md_src)
        assert pg["title"] == "Kế hoạch Sprint 19"
        assert pg["tags_meta"] == ["Release", "Priority", "OCR"]
        assert len(pg["blocks"]) == 2
        assert pg["blocks"][1]["table_rows"][1][0] == "HMS-EPDF"

        assert w.set_page_tags(["Release", "Priority", "OCR", "Verified"]) == ["Release", "Priority", "OCR", "Verified"]
        assert w.get_page_tags() == ["Release", "Priority", "OCR", "Verified"]

        out_hnote = tmp_path / "r19_notebook.hnote"
        w.on_save_file(out_hnote)
    finally:
        _close_clean(w)

    nb_back = json.loads(hms_office_core.onote_read_hnote_json(str(out_hnote)))
    assert nb_back["sections"][0]["section_group"] == "Dự án Q4"
    hits_grp = json.loads(hms_office_core.onote_search_json(json.dumps(nb_back, ensure_ascii=False), "du an q4"))
    assert len(hits_grp) >= 1
    hits_tag = json.loads(hms_office_core.onote_search_json(json.dumps(nb_back, ensure_ascii=False), "Verified"))
    assert any(h["page_title"] == "Kế hoạch Sprint 19" for h in hits_tag)
