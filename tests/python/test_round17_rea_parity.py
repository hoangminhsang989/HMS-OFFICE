"""Round 17 REA parity & HMS-EPDF full-suite tests (EPDF + 6 apps + 5 Rust modules)."""

from __future__ import annotations

import json
from pathlib import Path
import zipfile

import fitz
from PIL import Image
from PySide6.QtWidgets import QApplication

from hms_office.axess.app import AxessMainWindow
from hms_office.epdf.app import EPdfMainWindow
from hms_office.epdf.pdf_engine import PdfDocumentEngine
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def test_r17_epdf_viewer_annotator_organize_protect_and_convert(tmp_path: Path, qtbot) -> None:
    """Verify full HMS-EPDF lifecycle: render, search, bookmarks, annotations, redact, AES-256, merge/split, DOCX/PNG."""
    win = EPdfMainWindow()
    qtbot.addWidget(win)
    win.show()
    QApplication.processEvents()
    try:
        # 1. Search, dark reading, zoom, bookmark
        hits = win.run_search("HMS-EPDF")
        assert len(hits) >= 2
        win.next_search_hit()
        win.prev_search_hit()
        win.toggle_dark_reading()
        assert win.dark_reading is True
        win.toggle_dark_reading()
        win.add_bookmark_current("Chương 1 — Tổng quan")
        assert any("Chương 1" in str(b[1]) for b in win.engine.get_toc())

        # 2. Annotations + Signature Stamp + Sticky Note + Ink
        win.engine.add_highlight(0, (44, 100, 260, 120), note="Quan trọng")
        win.engine.add_underline(0, (44, 130, 220, 145))
        win.engine.add_sticky_note(0, (480, 120), "Cần duyệt gấp")
        win.engine.add_freetext(0, (360, 420, 540, 465), "Ghi chú PDF R17")
        win.engine.add_ink_annot(0, [[(80, 500), (140, 520), (200, 495)]])
        win.apply_signature_rect((360, 520, 540, 585), "HMS Director", "APPROVED / ĐÃ KÝ")
        assert len(win.engine.list_annotations(0)) >= 6

        # 3. Organize pages: blank page, image page, rotate, move, merge, extract, split
        win.insert_blank_after_current()
        assert win.engine.page_count == 2
        win.rotate_current_page(90)
        assert win.engine.doc[win.current_page].rotation == 90
        win.move_current_page(-1)
        assert win.current_page == 0
        win.move_current_page(1)

        img_p = tmp_path / "sample.png"
        Image.new("RGB", (200, 140), (185, 28, 28)).save(img_p)
        win.engine.insert_image_page(win.engine.page_count - 1, img_p)
        assert win.engine.page_count == 3

        extra_pdf = tmp_path / "extra.pdf"
        d_ext = fitz.open()
        p_ext = d_ext.new_page()
        p_ext.insert_text((50, 80), "Extra Merged Page Token SECRET_XYZ", fontsize=14)
        d_ext.save(str(extra_pdf))
        d_ext.close()
        added = win.merge_from_path(extra_pdf)
        assert added == 1 and win.engine.page_count == 4

        # 4. Permanent Redaction removes underlying secret token
        win.go_to_page(3)
        assert "SECRET_XYZ" in win.engine.extract_page_text(3)
        sec_rects = win.engine.doc[3].search_for("SECRET_XYZ")
        assert sec_rects
        r0 = sec_rects[0]
        assert win.apply_redaction_rect((r0.x0 - 2, r0.y0 - 2, r0.x1 + 2, r0.y1 + 2))
        assert "SECRET_XYZ" not in win.engine.extract_page_text(3)

        # 5. Watermark + Header/Footer + Save + Atomic overwrite + Compress + AES-256 Encrypt/Decrypt
        win.apply_watermark("HMS CONFIDENTIAL")
        win.apply_header_footer("HMS-ESUITE Header", "HMS Footer", page_numbers=True)
        out_pdf = tmp_path / "r17_suite.pdf"
        assert win.save_document(out_pdf) == out_pdf
        assert out_pdf.is_file() and out_pdf.stat().st_size > 2000
        # Atomic in-place re-save on Windows
        assert win.save_document(out_pdf) == out_pdf

        comp_pdf = tmp_path / "r17_compressed.pdf"
        win.compress_to_path(comp_pdf)
        assert comp_pdf.is_file()

        enc_pdf = tmp_path / "r17_aes256.pdf"
        win.encrypt_to_path(enc_pdf, "hms2026!", allow_print=True, allow_copy=False)
        chk_doc = fitz.open(str(enc_pdf))
        try:
            assert chk_doc.needs_pass
            assert not chk_doc.authenticate("wrongpass")
            assert chk_doc.authenticate("hms2026!")
        finally:
            chk_doc.close()

        # 6. Extract, Split, Export to DOCX, PNG, TXT, Create from Images
        ext_out = tmp_path / "extracted.pdf"
        win.engine.extract_pages([0, 2], ext_out)
        with fitz.open(str(ext_out)) as d_check:
            assert d_check.page_count == 2
        splits = win.engine.split_pdf(tmp_path / "splits", pages_per_chunk=2)
        assert len(splits) == 2

        docx_out = tmp_path / "pdf_to_word.docx"
        win.export_to_docx(docx_out)
        assert docx_out.is_file()
        with zipfile.ZipFile(docx_out) as zf:
            dxml = zf.read("word/document.xml").decode("utf-8")
            assert "HMS" in dxml

        pngs = win.engine.export_pages_to_images(tmp_path / "pngs", dpi=96)
        assert len(pngs) == 4 and all(p.is_file() for p in pngs)
        txt_out = win.engine.export_to_text(tmp_path / "out.txt")
        assert txt_out.is_file() and "HMS" in txt_out.read_text(encoding="utf-8")

        from_img_pdf = PdfDocumentEngine.create_from_images([img_p], tmp_path / "from_img.pdf")
        assert from_img_pdf.is_file()
    finally:
        win.close()


def test_r17_werd_anchor_multilevel_caption_crossref_and_pdf_import(tmp_path: Path, qtbot) -> None:
    win = WerdMainWindow()
    qtbot.addWidget(win)
    win.show()
    QApplication.processEvents()
    try:
        win.load_document_model(
            {
                "blocks": [
                    {
                        "kind": "paragraph",
                        "style_id": "Heading1",
                        "bookmark": "SecAlpha",
                        "runs": [{"text": "Mục tiêu Kiến trúc"}],
                    },
                    {
                        "kind": "paragraph",
                        "list_kind": "bullet",
                        "list_level": 0,
                        "runs": [{"text": "Cấp 0"}],
                    },
                ]
            }
        )
        cur = win.editor.textCursor()
        cur.movePosition(cur.MoveOperation.End)
        win.editor.setTextCursor(cur)
        assert win.set_list_level(1) == 1
        assert win.set_list_level(1) == 2

        cap_label = win.insert_caption("Figure", "Sơ đồ HMS-ESUITE")
        assert cap_label == "Figure 1: Sơ đồ HMS-ESUITE"
        cur = win.editor.textCursor()
        cur.insertBlock()
        cur.insertText("Xem lại ")
        win.editor.setTextCursor(cur)
        assert win.insert_cross_reference("SecAlpha")

        out_docx = tmp_path / "r17_werd.docx"
        win.on_save_file(out_docx)
        with zipfile.ZipFile(out_docx) as zf:
            dxml = zf.read("word/document.xml").decode("utf-8")
            nxml = zf.read("word/numbering.xml").decode("utf-8")
            assert 'w:ilvl w:val="2"' in dxml
            assert 'w:ilvl="2"' in nxml
            assert "SEQ Figure" in dxml
            assert "REF SecAlpha \\h" in dxml
            assert 'w:anchor="SecAlpha"' in dxml

        # Reload roundtrip
        win.on_load_file(out_docx)
        model = win.to_document_model()
        assert any(b.get("list_level") == 2 for b in model["blocks"] if b.get("kind") == "paragraph")
        assert any(b.get("caption_kind") == "Figure" for b in model["blocks"] if b.get("kind") == "paragraph")
        assert any(
            any(r.get("ref_target") == "SecAlpha" for r in b.get("runs", []))
            for b in model["blocks"]
            if b.get("kind") == "paragraph"
        )

        # Direct PDF -> Editable Word import
        pdf_p = tmp_path / "import_me.pdf"
        eng = PdfDocumentEngine()
        eng.new_blank("Tài liệu nhập từ PDF")
        eng.save(pdf_p)
        eng.close()
        assert win.import_pdf_to_doc(pdf_p)
        assert "Tài liệu nhập từ PDF" in win.editor.toPlainText()
    finally:
        win.close()


def test_r17_ppoint_11_layouts_and_handout_notes_pdf(tmp_path: Path, qtbot) -> None:
    win = PPointMainWindow()
    qtbot.addWidget(win)
    win.show()
    QApplication.processEvents()
    try:
        win.apply_slide_layout("title")
        win._cur_slide()["notes"] = "Ghi chú trình bày Slide 1 cho bản Handout PDF."
        win._on_command("ppt.new_slide")
        win.apply_slide_layout("two_col")
        win._cur_slide()["notes"] = "So sánh hai cột ở Slide 2."
        out_pptx = tmp_path / "r17_11layouts.pptx"
        win.on_save_file(out_pptx)

        with zipfile.ZipFile(out_pptx) as zf:
            names = set(zf.namelist())
            for i in range(1, 12):
                assert f"ppt/slideLayouts/slideLayout{i}.xml" in names
                assert f"ppt/slideLayouts/_rels/slideLayout{i}.xml.rels" in names
            assert "slideLayout1.xml" in zf.read("ppt/slides/_rels/slide1.xml.rels").decode("utf-8")
            assert "slideLayout4.xml" in zf.read("ppt/slides/_rels/slide2.xml.rels").decode("utf-8")

        win.on_load_file(out_pptx)
        assert win._deck["slides"][0].get("layout_type") == "title"
        assert win._deck["slides"][1].get("layout_type") == "two_col"

        handout_pdf = tmp_path / "r17_handout.pdf"
        win.export_handout_pdf(handout_pdf)
        assert handout_pdf.is_file() and handout_pdf.stat().st_size > 1500
        with fitz.open(str(handout_pdf)) as hdoc:
            assert hdoc.page_count == 2
            assert "Slide 1 / 2" in hdoc[0].get_text("text")
            assert "Ghi chú trình bày Slide 1" in hdoc[0].get_text("text")
    finally:
        win.close()


def test_r17_publi_text_wrap_find_replace_and_move_page(tmp_path: Path, qtbot) -> None:
    win = PubliMainWindow()
    qtbot.addWidget(win)
    win.show()
    QApplication.processEvents()
    try:
        win._pub_doc["pages"] = [
            {
                "id": "p1",
                "name": "Trang 1",
                "bg_color": "#FFFFFF",
                "frames": [
                    {
                        "id": "t1",
                        "kind": "text",
                        "x_mm": 12.0,
                        "y_mm": 12.0,
                        "w_mm": 150.0,
                        "h_mm": 80.0,
                        "text": "TokenOld line 1\nTokenOld line 2\nLine 3",
                    },
                    {
                        "id": "o1",
                        "kind": "rect",
                        "x_mm": 14.0,
                        "y_mm": 14.0,
                        "w_mm": 32.0,
                        "h_mm": 16.0,
                        "fill_color": "#077568",
                    },
                ],
            },
            {"id": "p2", "name": "Trang 2", "bg_color": "#FFFFFF", "frames": []},
        ]
        win._page_idx = 0
        win._selected_frame = win._pub_doc["pages"][0]["frames"][1]
        assert win.set_frame_text_wrap("square") == "square"
        replaced = win.find_replace_all("TokenOld", "TokenNew")
        assert replaced == 2
        assert "TokenNew" in win._pub_doc["pages"][0]["frames"][0]["text"]
        assert win.move_page(1) == 1
        assert win._pub_doc["pages"][1]["id"] == "p1"

        out_hpub = tmp_path / "r17_pub.hpub"
        win.on_save_file(out_hpub)
        win.on_load_file(out_hpub)
        assert win._pub_doc["pages"][1]["frames"][1]["text_wrap"] == "square"
    finally:
        win.close()


def test_r17_axess_subdatasheet_edit_view_and_triggers(tmp_path: Path, qtbot) -> None:
    win = AxessMainWindow()
    qtbot.addWidget(win)
    win.show()
    QApplication.processEvents()
    try:
        win.db.create_view("v_kh_r17", "SELECT MaKH, TenKH FROM KhachHang")
        win.db.update_view("v_kh_r17", "SELECT MaKH, TenKH, Email FROM KhachHang")
        assert "email" in win.db.get_view_sql("v_kh_r17").lower()

        win.db.execute_sql("CREATE TABLE IF NOT EXISTS AuditR17 (id INTEGER PRIMARY KEY AUTOINCREMENT, note TEXT)")
        win.db.create_trigger(
            "trg_kh_audit",
            "KhachHang",
            "AFTER",
            "INSERT",
            "INSERT INTO AuditR17(note) VALUES (NEW.TenKH)",
        )
        assert any(t["name"] == "trg_kh_audit" for t in win.db.list_triggers())
        win.db.execute_sql("INSERT INTO KhachHang(TenKH, Email, DienThoai) VALUES ('TriggerTest', 't@hms.vn', '0900')")
        _, arows = win.db.execute_sql("SELECT note FROM AuditR17 WHERE note = 'TriggerTest'")
        assert arows and arows[0][0] == "TriggerTest"
        assert win.db.drop_trigger("trg_kh_audit")

        # Subdatasheet auto-populates child DonHang rows when selecting a KhachHang row
        win._load_table_datasheet("KhachHang")
        groups = win.refresh_subdatasheet_for_row(0)
        assert groups and groups[0]["child_table"] == "DonHang"
        assert win.subds_panel.isVisible()
    finally:
        win.close()


def test_r17_outlok_rfc5545_ooo_snooze_and_save_all_attachments(tmp_path: Path, qtbot) -> None:
    from hms_office.common.runtime_paths import SuiteRuntimePaths

    paths = SuiteRuntimePaths(
        app_key="email",
        install_dir=Path(__file__).resolve().parents[2],
        resource_root=Path(__file__).resolve().parents[2],
        data_dir=tmp_path / "email_data",
        portable=False,
    )
    win = OutlokMainWindow(runtime_paths=paths)
    qtbot.addWidget(win)
    win.show()
    QApplication.processEvents()
    try:
        att1 = tmp_path / "spec.txt"
        att2 = tmp_path / "plan.txt"
        att1.write_text("Spec R17", encoding="utf-8")
        att2.write_text("Plan R17", encoding="utf-8")
        mid = win.store.add_message(
            folder="Inbox",
            subject="R17 Attachments & Snooze",
            sender="lead@hms.local",
            recipients="dev@hms.local",
            body="Check attachments",
            attachments=[att1.name, att2.name],
        )
        win.store.store_attachment_files(mid, [att1, att2])
        assert win.snooze_message(mid, "2026-12-06T09:00:00")
        assert any(m["id"] == mid for m in win.store.list_snoozed_messages())

        saved_atts = win.save_all_message_attachments(mid, tmp_path / "all_atts")
        assert len(saved_atts) == 2

        cfg = win.configure_out_of_office(enabled=True, subject="Đang nghỉ phép", body="Tôi sẽ phản hồi vào thứ 2.")
        assert cfg["enabled"] is True
        assert win.get_out_of_office()["subject"] == "Đang nghỉ phép"

        # Extended RFC 5545 + vCard 3.0 roundtrip through SQLite store + Rust
        win.store.add_event(
            "R17 Review",
            "20261205T100000",
            "20261205T110000",
            "Room 1",
            organizer="cto@hms.local",
            attendees=["a@hms.local", "b@hms.local"],
            categories="Release,Q4",
            priority=1,
        )
        ics_p = tmp_path / "r17.ics"
        win.store.export_ics_file(ics_p)
        ics_txt = ics_p.read_text(encoding="utf-8")
        assert "ORGANIZER:mailto:cto@hms.local" in ics_txt
        assert "ATTENDEE:mailto:b@hms.local" in ics_txt
        assert "PRIORITY:1" in ics_txt

        win.store.add_contact(
            "Lê Minh",
            "minh@hms.local",
            "0912345678",
            "HMS",
            "Lead",
            url="https://hms.pro.vn",
            nickname="MinhDev",
            categories="Core,VIP",
        )
        vcf_p = tmp_path / "r17.vcf"
        win.store.export_vcf_file(vcf_p)
        vcf_txt = vcf_p.read_text(encoding="utf-8")
        assert "URL:https://hms.pro.vn" in vcf_txt
        assert "NICKNAME:MinhDev" in vcf_txt
        assert "CATEGORIES:Core,VIP" in vcf_txt
    finally:
        win.close()


def test_r17_onote_vector_shapes_tag_filter_and_notebook_docx(tmp_path: Path, qtbot) -> None:
    win = ONoteMainWindow()
    qtbot.addWidget(win)
    win.show()
    QApplication.processEvents()
    try:
        sh = win.add_canvas_shape("arrow", 40, 40, 220, 120, color="#B91C1C", width=3.0)
        assert sh["kind"] == "arrow"
        out_hnote = tmp_path / "r17_shapes.hnote"
        win.on_save_file(out_hnote)
        win.on_load_file(out_hnote)
        assert len(win._cur_page().get("shapes") or []) == 1
        assert win._cur_page()["shapes"][0]["kind"] == "arrow"

        # Tag filter ComboBox
        win._cur_page()["blocks"] = [
            {"id": "b1", "x": 30, "y": 30, "w": 260, "title": "Việc mở", "body": "Task", "tag": "todo"},
            {"id": "b2", "x": 320, "y": 30, "w": 260, "title": "Điểm nóng", "body": "Hot", "tag": "important"},
        ]
        win.tags_filter_cb.setCurrentIndex(win.tags_filter_cb.findData("important"))
        filtered = win._refresh_tag_summary()
        assert len(filtered) == 1 and filtered[0]["tag"] == "important"

        # Export entire multi-section notebook to single .docx
        win._nb["sections"].append(
            {
                "id": "sec2",
                "title": "Phần 2 — Kế hoạch PDF",
                "color": "#B91C1C",
                "pages": [{"id": "p2", "title": "Trang PDF", "blocks": [{"id": "bx", "x": 20, "y": 20, "w": 300, "title": "PDF Note", "body": "Nội dung phần 2"}]}],
            }
        )
        nb_docx = tmp_path / "full_notebook.docx"
        n_pages = win.export_notebook_docx(nb_docx)
        assert n_pages >= 2 and nb_docx.is_file()
        with zipfile.ZipFile(nb_docx) as zf:
            dxml = zf.read("word/document.xml").decode("utf-8")
            assert "Phần 2 — Kế hoạch PDF" in dxml
            assert "Nội dung phần 2" in dxml
    finally:
        win.close()
