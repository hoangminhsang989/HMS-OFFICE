"""Round 22 REA + Office 16 COM + Pro PDF parity tests across all 7 HMS-ESUITE apps."""

from __future__ import annotations

import os
from pathlib import Path
import sqlite3
import zipfile

import fitz
import pytest

from hms_office.axess.app import AxessMainWindow
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.epdf.app import EPdfMainWindow
from hms_office.epdf.pdf_engine import PdfDocumentEngine
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def test_r22_epdf_preflight_image_optimizer_nup_and_standardizer(qapp, tmp_path: Path) -> None:
    src = tmp_path / "r22_mixed.pdf"
    doc = fitz.open()
    # Page 1: Letter size with an oversized uncompressed high-res image & unembedded Base14 font
    p1 = doc.new_page(width=612, height=792)
    p1.insert_text((48, 60), "HMS-EPDF Round 22 Preflight & Optimizer", fontsize=14.0, fontname="helv")
    # Generate a 1200x900 synthetic gradient PNG and place it into a 2x1.5 inch rect (~600 DPI -> compressible!)
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 1200, 900), 0)
    raw_samples = bytearray(1200 * 900 * 3)
    for y in range(900):
        row_off = y * 1200 * 3
        v = (y * 255) // 900
        for x in range(0, 1200 * 3, 3):
            raw_samples[row_off + x] = (x // 15) % 256
            raw_samples[row_off + x + 1] = v
            raw_samples[row_off + x + 2] = 180
    pix = fitz.Pixmap(fitz.csRGB, 1200, 900, bytes(raw_samples), False)
    p1.insert_image(fitz.Rect(48, 100, 192, 208), pixmap=pix)
    # Page 2: Small receipt size (mixed page sizes!) + low-res 30x20 image in 2x1.5 in rect (~15 DPI)
    p2 = doc.new_page(width=300, height=450)
    p2.insert_text((24, 48), "Page 2 Mixed Receipt", fontsize=11.0, fontname="helv")
    tiny_pix = fitz.Pixmap(fitz.csRGB, 30, 20, bytes([120, 140, 200] * (30 * 20)), False)
    p2.insert_image(fitz.Rect(24, 80, 168, 188), pixmap=tiny_pix)
    doc.save(str(src), deflate=False)
    doc.close()

    win = EPdfMainWindow()
    try:
        win.open_path(src)
        audit = win.run_preflight_audit(min_print_dpi=150.0)
        assert audit["page_count"] == 2
        assert audit["mixed_page_sizes"] is True
        assert audit["image_count"] == 2
        assert len(audit["low_res_images"]) >= 1
        assert audit["print_ready"] is False
        assert 0 <= audit["score"] < 100

        opt_pdf = tmp_path / "r22_optimized.pdf"
        opt = win.optimize_pdf_images(opt_pdf, target_dpi=120, jpeg_quality=70)
        assert opt_pdf.is_file()
        assert opt["images_optimized"] >= 1
        assert opt["after_bytes"] < opt["before_bytes"]
        assert opt["saved_pct"] > 30.0

        nup_pdf = tmp_path / "r22_2up.pdf"
        nup = win.create_nup_pdf(nup_pdf, cols=2, rows=1)
        assert nup_pdf.is_file()
        assert nup["source_pages"] == 2 and nup["sheet_count"] == 1 and nup["layout"] == "2x1"
        with fitz.open(str(nup_pdf)) as ndoc:
            assert ndoc.page_count == 1
            assert abs(ndoc[0].rect.width - 842.0) < 1.0

        std_pdf = tmp_path / "r22_a4.pdf"
        std = win.standardize_page_sizes(std_pdf, preset="a4", orientation="portrait")
        assert std_pdf.is_file() and std["page_count"] == 2
        with fitz.open(str(std_pdf)) as sdoc:
            assert sdoc.page_count == 2
            for pno in range(2):
                assert abs(sdoc[pno].rect.width - 595.28) < 1.0
                assert abs(sdoc[pno].rect.height - 841.89) < 1.0
    finally:
        win.close()


def test_r22_werd_outline_effects_valign_pgnumfmt_vertical_cell_and_status(qapp, tmp_path: Path) -> None:
    win = WerdMainWindow()
    try:
        win.set_doc_description_and_status(description="Round 22 Engineering Spec", status="Final")
        win.set_page_vertical_alignment("center")
        win.set_page_number_format("lowerRoman", start=3)
        win.editor.setPlainText("Shadow Raised Outlined")
        win.set_paragraph_outline_level(2)

        cur = win.editor.textCursor()
        cur.setPosition(0)
        cur.setPosition(13, cur.MoveMode.KeepAnchor)
        win.editor.setTextCursor(cur)
        win.set_run_text_effects(shadow=True, position_pt=4.0)

        cur.setPosition(14)
        cur.setPosition(22, cur.MoveMode.KeepAnchor)
        win.editor.setTextCursor(cur)
        win.set_run_text_effects(outline=True)

        # Insert 2x2 table and set cell (0,0) vertical textDirection = tbRl
        cur.movePosition(cur.MoveOperation.End)
        win.editor.setTextCursor(cur)
        tbl = cur.insertTable(2, 2)
        tbl.cellAt(0, 0).firstCursorPosition().insertText("VERTICAL")
        tbl.cellAt(0, 1).firstCursorPosition().insertText("Header")
        tbl.cellAt(1, 0).firstCursorPosition().insertText("Row1")
        tbl.cellAt(1, 1).firstCursorPosition().insertText("Val1")
        assert win.set_table_cell_text_direction("tbRl", 0, 0) == "tbRl"

        out_docx = tmp_path / "r22_werd.docx"
        win.on_save_file(out_docx)
        with zipfile.ZipFile(out_docx, "r") as zf:
            dxml = zf.read("word/document.xml").decode("utf-8")
            cxml = zf.read("docProps/core.xml").decode("utf-8")
        assert '<w:outlineLvl w:val="1"/>' in dxml
        assert "<w:shadow/>" in dxml
        assert "<w:outline/>" in dxml
        assert '<w:position w:val="8"/>' in dxml
        assert '<w:textDirection w:val="tbRl"/>' in dxml
        assert '<w:pgNumType w:fmt="lowerRoman" w:start="3"/>' in dxml
        assert '<w:vAlign w:val="center"/>' in dxml
        assert "<dc:description>Round 22 Engineering Spec</dc:description>" in cxml
        assert "<cp:contentStatus>Final</cp:contentStatus>" in cxml

        win2 = WerdMainWindow()
        try:
            win2.on_load_file(out_docx)
            m = win2.to_document_model()
            assert m["doc_description"] == "Round 22 Engineering Spec"
            assert m["doc_status"] == "Final"
            assert m["page_setup"]["vertical_align"] == "center"
            assert m["page_setup"]["page_number_fmt"] == "lowerRoman"
            assert m["page_setup"]["page_number_start"] == 3
            p0 = m["blocks"][0]
            assert p0["outline_level"] == 2
            assert any(r.get("shadow") and r.get("position_half_pt") == 8 for r in p0["runs"])
            assert any(r.get("outline") for r in p0["runs"])
            tbl_blk = next(b for b in m["blocks"] if b.get("kind") == "table")
            assert tbl_blk["rows"][0][0]["text_direction"] == "tbRl"
        finally:
            win2.set_dirty(False)
            win2.close()
    finally:
        win.set_dirty(False)
        win.close()


def test_r22_ppoint_radar_barh_stacked_legend_glow_first_slide_advclick_and_org_chart(qapp, tmp_path: Path) -> None:
    win = PPointMainWindow()
    try:
        assert win.set_first_slide_number(5) == 5
        assert win.set_slide_advance_on_click(False) is False
        win.set_slide_advance_after_ms(4000)
        win._cur_slide()["elements"] = []

        org_els = win.insert_org_chart_diagram(
            "Giám đốc Kỹ thuật",
            ["Lõi Rust", "Giao diện Qt", "Kiểm chứng COM", "Đóng gói"],
            title="Cơ cấu Tổ chức Vòng 22",
            y_pt=360.0,
        )
        assert len(org_els) >= 7
        glow_res = win.set_element_glow("#38BDF8", 8.0, element=org_els[1])
        assert glow_res["glow_color"] == "#38BDF8" and abs(glow_res["glow_radius_pt"] - 8.0) < 0.1

        win.insert_chart(
            chart_type="radar",
            title="Năng lực HMS",
            categories=["Tốc độ", "An toàn", "UX", "Chuẩn"],
            series=[{"name": "HMS", "values": [94.0, 96.0, 92.0, 95.0], "color": "#185ABD"}],
            x_pt=24.0,
            y_pt=64.0,
            w_pt=295.0,
            h_pt=240.0,
            show_data_labels=True,
            legend_pos="t",
        )
        win.insert_chart(
            chart_type="bar_h_stacked",
            title="Thanh ngang xếp chồng",
            categories=["Team A", "Team B"],
            series=[
                {"name": "Xong", "values": [65.0, 80.0], "color": "#0F766E"},
                {"name": "Mở", "values": [35.0, 20.0], "color": "#D97706"},
            ],
            x_pt=332.0,
            y_pt=64.0,
            w_pt=295.0,
            h_pt=240.0,
            legend_pos="r",
        )
        win.insert_chart(
            chart_type="bar_h_percent",
            title="Cơ cấu ngang 100%",
            categories=["Q1", "Q2"],
            series=[
                {"name": "B2B", "values": [70.0, 60.0], "color": "#185ABD"},
                {"name": "B2C", "values": [30.0, 40.0], "color": "#C43E1C"},
            ],
            x_pt=640.0,
            y_pt=64.0,
            w_pt=295.0,
            h_pt=240.0,
            legend_pos="none",
        )

        out_pptx = tmp_path / "r22_ppoint.pptx"
        win.on_save_file(out_pptx)
        with zipfile.ZipFile(out_pptx, "r") as zf:
            pxml = zf.read("ppt/presentation.xml").decode("utf-8")
            sxml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            c1 = zf.read("ppt/charts/chart1.xml").decode("utf-8")
            c3 = zf.read("ppt/charts/chart3.xml").decode("utf-8")
        assert 'firstSlideNum="5"' in pxml
        assert 'advClick="0"' in sxml
        assert '<a:glow rad="101600">' in sxml
        assert "<c:radarChart>" in c1 and '<c:legendPos val="t"/>' in c1
        assert "<c:legend>" not in c3

        win2 = PPointMainWindow()
        try:
            win2.on_load_file(out_pptx)
            assert int(win2._deck.get("first_slide_num") or 0) == 5
            sl0 = win2._deck["slides"][0]
            assert sl0.get("disable_advance_on_click") is True
            charts = [e["chart"] for e in sl0["elements"] if e.get("kind") == "chart"]
            assert [c["chart_type"] for c in charts] == ["radar", "bar_h_stacked", "bar_h_percent"]
            assert [c["legend_pos"] for c in charts] == ["t", "r", "none"]
            assert any(abs(float(e.get("glow_radius_pt") or 0.0) - 8.0) < 0.2 for e in sl0["elements"])
        finally:
            win2.set_dirty(False)
            win2.close()
    finally:
        win.set_dirty(False)
        win.close()


def test_r22_publi_baseline_grid_registration_marks_arch_banner_and_print_pdf(qapp, tmp_path: Path) -> None:
    win = PubliMainWindow()
    try:
        bg = win.set_baseline_grid(12.0, visible=True)
        assert bg["show_baseline_grid"] is True and abs(bg["baseline_grid_pt"] - 12.0) < 0.01
        reg = win.set_registration_marks(True, bleed_mm=3.0)
        assert reg["registration_marks"] is True
        ab = win.insert_arch_banner("HMS WORDART ARCH R22", x_mm=20.0, y_mm=18.0, w_mm=170.0, h_mm=32.0)
        assert ab["kind"] == "arch_banner"

        # Save .hpub and verify Rust SVG export
        hpub = tmp_path / "r22_press.hpub"
        win.on_save_file(hpub)
        import hms_office_core
        import json

        svg = hms_office_core.publi_page_svg(json.dumps(win._pub_doc, ensure_ascii=False), 0)
        assert 'data-registration-marks="true"' in svg
        assert 'data-baseline-grid="true"' in svg
        assert 'data-arch-banner="true"' in svg
        assert "<textPath href=" in svg

        # Print-ready PDF with bleed + registration marks
        pr_pdf = tmp_path / "r22_press_ready.pdf"
        win.export_print_ready_pdf(pr_pdf, bleed_mm=3.0)
        assert pr_pdf.is_file() and pr_pdf.stat().st_size > 1500
        with fitz.open(str(pr_pdf)) as pdoc:
            assert pdoc.page_count >= 1
            # Media box expanded beyond A4 (210mm = 595pt -> 232mm = ~657pt)
            assert pdoc[0].rect.width > 630.0

        # Non-shadowed move_page returns bool cleanly
        win.duplicate_page()
        assert win.move_page(-1) is True
    finally:
        win.set_dirty(False)
        win.close()


def test_r22_axess_validation_rules_object_dependencies_and_schema_diff(qapp, tmp_path: Path) -> None:
    win = AxessMainWindow(db_path=tmp_path / "r22_edata.hdb")
    try:
        # Install validation rule: DonHang.TongTien >= 1000
        rule = win.set_validation_rule("DonHang", "TongTien", ">= 1000", "Tổng tiền phải >= 1000")
        assert rule["column"] == "TongTien"
        assert len(win.list_validation_rules("DonHang")) == 1
        assert win.validate_table_rows("DonHang") == []

        # Inserting invalid negative amount MUST be rejected by SQLite BEFORE INSERT trigger!
        with pytest.raises(sqlite3.IntegrityError, match="Tổng tiền phải >= 1000"):
            win.db.conn.execute(
                "INSERT INTO DonHang(MaKH, SanPham, TongTien) VALUES (1, 'Loi Am', -500)"
            )
        win.db.conn.rollback()

        # Valid insert succeeds
        win.db.conn.execute(
            "INSERT INTO DonHang(MaKH, SanPham, TongTien) VALUES (1, 'Goi Pro', 250000)"
        )
        win.db.conn.commit()

        # Object dependency tracking on KhachHang
        win.db.create_view("V_KhachHang_VIP", "SELECT MaKH, TenKH FROM KhachHang")
        win.save_macro("M_TouchKH", ["UPDATE KhachHang SET TenKH = TenKH WHERE MaKH = 1"])
        deps = win.get_object_dependencies("KhachHang")
        assert "V_KhachHang_VIP" in deps["views"]
        assert "M_TouchKH" in deps["macros"]
        assert deps["total_dependents"] >= 2

        # Save baseline DB then create modified DB to test Schema Diff
        db_other = tmp_path / "other_r22.hdb"
        win.db.save_to_path(db_other)
        conn2 = sqlite3.connect(str(db_other))
        try:
            conn2.execute("CREATE TABLE NhanVien (ID INTEGER PRIMARY KEY, HoTen TEXT)")
            conn2.execute("ALTER TABLE KhachHang ADD COLUMN MaSoThue TEXT")
            conn2.execute("CREATE VIEW V_Moi AS SELECT * FROM NhanVien")
            conn2.commit()
        finally:
            conn2.close()
        diff = win.compare_database_schemas(db_other)
        assert "NhanVien" in diff["added_tables"]
        assert "MaSoThue" in diff["column_diffs"]["KhachHang"]["added"]
        assert "V_Moi" in diff["added_views"]
    finally:
        win.set_dirty(False)
        win.close()


def test_r22_outlok_search_folders_recurring_events_and_junk_filter(qapp, tmp_path: Path) -> None:
    iso = SuiteRuntimePaths(
        app_key="email",
        install_dir=tmp_path,
        resource_root=tmp_path,
        data_dir=tmp_path / "outlok_data",
        portable=False,
    )
    win = OutlokMainWindow(runtime_paths=iso)
    try:
        # 1. Search Folders
        win.store.add_message(
            folder="Inbox",
            subject="Khẩn: Duyệt hợp đồng R22",
            sender="director@hms.local",
            recipients="me@hms.local",
            sent_at="2026-12-05 08:00",
            body="Cần ký ngay hôm nay",
            is_read=0,
            flagged=1,
        )
        win.store.add_message(
            folder="Inbox",
            subject="Tin tức định kỳ",
            sender="news@spammer.bad",
            recipients="me@hms.local",
            sent_at="2026-12-05 08:15",
            body="Khuyến mãi",
            is_read=1,
            flagged=0,
        )
        win.save_search_folder("Cần xử lý gấp", {"unread_only": True, "flagged_only": True, "query": "hợp đồng"})
        hits = win.run_search_folder("Cần xử lý gấp")
        assert len(hits) == 1 and "Duyệt hợp đồng R22" in hits[0]["subject"]
        assert any(sf["name"] == "Cần xử lý gấp" for sf in win.list_search_folders())

        # 2. Recurring Calendar Event expansion (WEEKLY, COUNT=4)
        win.store.add_event(
            summary="Họp giao ban tuần",
            dtstart="2026-12-01 09:00",
            dtend="2026-12-01 10:00",
            location="Phòng A",
            rrule="FREQ=WEEKLY;COUNT=4",
        )
        occ = win.expand_recurring_events("2026-12-01", "2026-12-31")
        dates = [e["occurrence_date"] for e in occ if e["summary"] == "Họp giao ban tuần"]
        assert dates == ["2026-12-01", "2026-12-08", "2026-12-15", "2026-12-22"]

        # 3. Safe / Blocked Senders Junk Filter (Safe overrides Blocked domain!)
        win.add_junk_rule("blocked", "@spammer.bad")
        win.add_junk_rule("safe", "vip@spammer.bad")
        win.store.add_message(
            folder="Inbox",
            subject="Thư từ VIP được miễn lọc",
            sender="vip@spammer.bad",
            recipients="me@hms.local",
            sent_at="2026-12-05 09:00",
            body="An toàn",
        )
        moved = win.apply_junk_filter("Inbox")
        assert moved == 1
        junk_subjs = [m["subject"] for m in win.store.list_messages(folder="Junk")]
        inbox_subjs = [m["subject"] for m in win.store.list_messages(folder="Inbox")]
        assert "Tin tức định kỳ" in junk_subjs
        assert "Thư từ VIP được miễn lọc" in inbox_subjs
    finally:
        win.set_dirty(False)
        win.close()


def test_r22_onote_table_block_todo_dashboard_section_merge_and_integrity(qapp, tmp_path: Path) -> None:
    win = ONoteMainWindow()
    try:
        # 1. Embedded Table Block + cell update + CSV export
        tbl = win.insert_table_block(
            "Bảng tiến độ Vòng 22",
            [["Hạng mục", "Trạng thái"], ["PDF Preflight", "Đang làm"], ["Word OMML", "Xong"]],
        )
        assert tbl["id"].startswith("tbl_")
        assert win.update_table_block_cell(tbl["id"], 1, 1, "Hoàn thành") is True
        csv_p = tmp_path / "onote_table.csv"
        win.export_table_block_csv(tbl["id"], csv_p)
        csv_txt = csv_p.read_text(encoding="utf-8-sig")
        assert "PDF Preflight,Hoàn thành" in csv_txt

        # 2. Global Cross-Notebook To-Do Dashboard & Toggle with Undo
        cur_pg = win._cur_page()
        cur_pg["blocks"].append(
            {
                "id": "todo_blk",
                "x": 36.0,
                "y": 240.0,
                "w": 420.0,
                "title": "Danh sách kiểm tra",
                "body": "☐ Đóng gói manifest PerMonitorV2\n☑ Kiểm thử Rust 52/52\n☐ Chạy Smoke 10 EXE",
                "tag": "todo",
            }
        )
        dash = win.list_all_todo_items()
        assert dash["total"] == 3 and dash["completed"] == 1 and dash["pending"] == 2
        first_pending = next(it for it in dash["items"] if not it["done"])
        assert win.toggle_todo_item(first_pending["page_id"], first_pending["block_id"], first_pending["line_idx"]) is True
        dash2 = win.list_all_todo_items()
        assert dash2["completed"] == 2 and dash2["pending"] == 1

        # 3. Section Merge + Integrity Check (broken wiki link + orphaned media)
        win._nb["sections"].append(
            {
                "id": "sec2",
                "title": "Mục tạm",
                "color": "#0F766E",
                "pages": [
                    {
                        "id": "pg_extra",
                        "title": "Trang phụ",
                        "created_at": "2026-12-05 10:00",
                        "level": 0,
                        "blocks": [{"id": "bx1", "x": 30, "y": 30, "w": 320, "title": "Liên kết", "body": "Xem [[Trang không tồn tại]]", "tag": ""}],
                        "ink_strokes": [],
                    }
                ],
            }
        )
        win._nb["media"]["orphan_img.png"] = "AAAA"
        moved = win.merge_sections(1, 0)
        assert moved == 1 and len(win._nb["sections"]) == 1

        health = win.verify_notebook_integrity()
        assert health["healthy"] is False
        assert any(bl["target"] == "Trang không tồn tại" for bl in health["broken_wiki_links"])
        assert "orphan_img.png" in health["orphaned_media"]
    finally:
        win.set_dirty(False)
        win.close()
