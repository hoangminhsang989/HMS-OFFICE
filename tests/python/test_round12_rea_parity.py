"""Round 12 REA-driven Office 16 parity tests across all 6 productivity apps & Rust core."""

from __future__ import annotations

import json
from pathlib import Path
import zipfile

from PySide6.QtCore import Qt
from PySide6.QtGui import QTextCursor

import hms_office_core
from hms_office.axess.app import AxessMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.ppoint.canvas import SlideShowWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def test_r12_werd_hanging_indent_keep_lines_all_caps_and_bottom_border_roundtrip(qapp, tmp_path: Path) -> None:
    win = WerdMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.editor.setPlainText("Nguyen, V. (2026). Tài liệu tham khảo kỹ thuật HMS-EDOC chuẩn Word 16.")
    cur = win.editor.textCursor()
    cur.select(QTextCursor.SelectionType.Document)
    win.editor.setTextCursor(cur)

    assert win.toggle_hanging_indent(720) == 720
    assert win.toggle_keep_lines_together() is True
    assert win.toggle_all_caps() is True
    win.apply_paragraph_bottom_border("#185ABD")

    out_docx = tmp_path / "r12_werd.docx"
    win.on_save_file(out_docx)
    with zipfile.ZipFile(out_docx) as zf:
        dxml = zf.read("word/document.xml").decode("utf-8")
    assert "<w:keepLines/>" in dxml
    assert '<w:pBdr><w:bottom w:val="single" w:sz="12" w:space="1" w:color="185ABD"/></w:pBdr>' in dxml
    assert 'w:left="720" w:hanging="720"' in dxml
    assert "<w:caps/>" in dxml
    # Exact Word 16 <w:pPr> order: keepLines < pBdr < ind
    assert dxml.index("<w:keepLines/>") < dxml.index("<w:pBdr>") < dxml.index("<w:ind ")

    win2 = WerdMainWindow()
    win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win2.on_load_file(out_docx)
    m2 = win2.to_document_model()
    p0 = m2["blocks"][0]
    assert p0["hanging_twips"] == 720
    assert p0["keep_lines_together"] is True
    assert p0["border_color"].upper() == "#185ABD"
    assert p0["border_bottom_only"] is True
    assert p0["runs"][0]["all_caps"] is True
    # Original text casing preserved non-destructively & Qt word-wrap remains enabled
    assert "Tài liệu tham khảo" in p0["runs"][0]["text"]
    assert win2.editor.document().begin().blockFormat().nonBreakableLines() is False
    win.close()
    win2.close()


def test_r12_ppoint_line_spacing_flip_h_and_auto_advance_roundtrip(qapp, tmp_path: Path) -> None:
    win = PPointMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win._on_command("ppt.shape_rightArrow")
    assert win._selected_el is not None
    win._selected_el["text"] = "Dòng 1 giãn rộng\nDòng 2 lật mũi tên"
    assert win.set_element_line_spacing(1.5) is True
    assert win.toggle_flip_horizontal() is True
    assert win.set_slide_advance_after_ms(5000) == 5000
    win.prop_trans_combo.setCurrentIndex(win.prop_trans_combo.findData("fade"))
    win._on_command("ppt.new_slide")

    out_pptx = tmp_path / "r12_ppoint.pptx"
    win.on_save_file(out_pptx)
    with zipfile.ZipFile(out_pptx) as zf:
        sxml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
    assert 'flipH="1"' in sxml
    assert '<a:lnSpc><a:spcPct val="150000"/></a:lnSpc>' in sxml
    assert 'advTm="5000"' in sxml

    win2 = PPointMainWindow()
    win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win2.on_load_file(out_pptx)
    assert win2._deck["slides"][0]["advance_after_ms"] == 5000
    arr = next(e for e in win2._deck["slides"][0]["elements"] if "giãn rộng" in e.get("text", ""))
    assert arr["flip_h"] is True
    assert abs(float(arr["line_spacing"]) - 1.5) < 0.02

    # SlideShowWindow arms single-shot auto-advance timer when advance_after_ms > 0
    show = SlideShowWindow(win2._deck, start_index=0)
    show.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    assert show._advance_timer.isActive() is True
    show._on_auto_advance()
    assert show._idx == 1
    show.close()
    win.close()
    win2.close()


def test_r12_publi_page_bg_valign_padding_rename_and_batch_png_export(qapp, tmp_path: Path) -> None:
    win = PubliMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    assert win.set_page_bg_color("#FDF8F0") == "#FDF8F0"
    assert win.rename_page(0, "Bia_Truoc") is True
    win._on_command("pub.add_text")
    assert win._selected_frame is not None
    win._selected_frame["text"] = "Tiêu đề căn giữa dọc\nĐệm rộng 4mm"
    win.frame_valign.setCurrentIndex(win.frame_valign.findData("middle"))
    win.frame_pad.setValue(4.0)
    win._on_command("pub.add_page")
    assert win.rename_page(1, "Trang_Noi_Dung") is True

    svg = hms_office_core.publi_page_svg(json.dumps(win._pub_doc), 0)
    assert 'fill="#FDF8F0"' in svg

    png_dir = tmp_path / "batch_png"
    exported = win.export_all_pages_png(png_dir, dpi=72)
    assert len(exported) == 2
    assert all(p.is_file() and p.stat().st_size > 200 for p in exported)

    out_hpub = tmp_path / "r12_pub.hpub"
    win.on_save_file(out_hpub)
    win2 = PubliMainWindow()
    win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win2.on_load_file(out_hpub)
    assert win2._pub_doc["pages"][0]["bg_color"].upper() == "#FDF8F0"
    assert win2._pub_doc["pages"][0]["name"] == "Bia_Truoc"
    f0 = win2._pub_doc["pages"][0]["frames"][0]
    assert f0["vertical_align"] == "middle"
    assert abs(float(f0["padding_mm"]) - 4.0) < 0.05
    win.close()
    win2.close()


def test_r12_axess_json_io_duplicate_table_unique_index_and_param_sql(qapp, tmp_path: Path) -> None:
    win = AxessMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)

    # 1. Export & Import JSON with type inference
    json_path = tmp_path / "khach_hang.json"
    n_exp = win.db.export_table_json("KhachHang", json_path)
    assert n_exp >= 2
    n_imp = win.db.import_json_table(json_path, "KhachHangJSON")
    assert n_imp == n_exp
    assert "KhachHangJSON" in win.db.list_tables()

    # 2. Duplicate table preserving schema + rows
    n_dup = win.db.duplicate_table("DonHang", "DonHang_Backup")
    assert n_dup >= 2
    assert "DonHang_Backup" in win.db.list_tables()

    # 3. UNIQUE index via Design View checkbox
    win._cur_table = "KhachHang"
    win._open_design_view()
    win._des_unique_chk.setChecked(True)
    win.design_table.selectRow(2)  # Email column
    win._on_index_design_column()
    assert any("Email" in ix for ix in win.db.list_indexes("KhachHang"))

    # 4. Access-style parameterized SQL query [MinTotal]
    sql_p = "SELECT SanPham, TongTien FROM DonHang WHERE TongTien >= [MinTotal] ORDER BY TongTien DESC;"
    assert win.db.extract_sql_parameters(sql_p) == ["MinTotal"]
    cols, rows = win.run_sql_with_params(sql_p, {"MinTotal": "5000000"})
    assert cols == ["SanPham", "TongTien"]
    assert len(rows) == 1
    assert float(rows[0][1]) >= 5000000.0
    win.close()


def test_r12_outlok_multi_select_retro_rules_event_from_mail_and_drafts_badge(qapp, tmp_path: Path) -> None:
    db_file = tmp_path / "r12_mail.db"
    win = OutlokMainWindow(db_path=db_file)
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)

    m1 = win.store.add_message(
        folder="Inbox",
        subject="Báo giá thiết bị CNC #1",
        sender="vendor1@hms.vn",
        recipients="user@hms.local",
        body="Chi tiết báo giá CNC đợt 1.",
        is_read=0,
    )
    m2 = win.store.add_message(
        folder="Inbox",
        subject="Báo giá thiết bị CNC #2",
        sender="vendor2@hms.vn",
        recipients="user@hms.local",
        body="Chi tiết báo giá CNC đợt 2.",
        is_read=0,
    )
    win.store.add_message(
        folder="Drafts",
        subject="Bản nháp hợp đồng",
        sender="user@hms.local",
        recipients="client@hms.vn",
        body="Đang soạn thảo...",
        is_read=1,
    )
    win._refresh_mail()

    # Drafts badge shows total draft count [1] even when read
    assert any("[1]" in win.folder_list.item(i).text() for i in range(win.folder_list.count()))

    # Multi-select two messages and batch-flag both
    win.msg_list.clearSelection()
    win.msg_list.item(0).setSelected(True)
    win.msg_list.item(1).setSelected(True)
    assert len(win.selected_message_ids()) == 2
    win._on_command("ol.flag")
    flagged_ids = {m["id"] for m in win.store.list_messages("Inbox") if m["flagged"]}
    assert m1 in flagged_ids and m2 in flagged_ids

    # Retroactive rule execution moves existing matching Inbox messages
    win.store.add_rule("Luật Báo giá", "subject", "Báo giá", "Archive", mark_flagged=True)
    moved = win.run_rules_now()
    assert moved == 2
    arch_ids = {m["id"] for m in win.store.list_messages("Archive")}
    assert m1 in arch_ids and m2 in arch_ids

    # Create Calendar event from selected email
    win._cur_folder = "Archive"
    win._refresh_mail()
    win.msg_list.setCurrentRow(0)
    ev_id = win.create_event_from_current_mail()
    assert ev_id > 0
    assert any("[Email]" in ev["summary"] for ev in win.store.list_events())
    win.close()


def test_r12_onote_undo_redo_page_lock_pen_size_and_section_docx_export(qapp, tmp_path: Path) -> None:
    win = ONoteMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)

    # 1. Pen thickness cycling
    w0 = win.canvas.pen_width
    win._on_command("note.pen_size")
    assert win.canvas.pen_width != w0
    assert win.canvas.ink_mode is True

    # 2. Notebook-level Undo / Redo for structural edits
    n_before = len(win._cur_section()["pages"])
    win._on_command("note.add_page")
    assert len(win._cur_section()["pages"]) == n_before + 1
    assert win.undo_notebook() is True
    assert len(win._cur_section()["pages"]) == n_before
    assert win.redo_notebook() is True
    assert len(win._cur_section()["pages"]) == n_before + 1

    # 3. Multi-page section export to Word (.docx) with page break between pages
    win._cur_page()["title"] = "Trang 2 Tổng kết"
    win._add_note_block("important")
    sec_docx = tmp_path / "r12_section.docx"
    exported_pages = win.export_section_docx(sec_docx)
    assert exported_pages == 2
    with zipfile.ZipFile(sec_docx) as zf:
        dxml = zf.read("word/document.xml").decode("utf-8")
    assert "<w:pageBreakBefore/>" in dxml
    assert "Trang 2 Tổng kết" in dxml

    # 4. Page Lock read-only enforcement + .hnote roundtrip
    assert win.toggle_lock_page() is True
    assert win.is_current_page_locked() is True
    assert win.canvas.read_only is True
    assert win.page_title_in.isReadOnly() is True
    blk_before = len(win._cur_page()["blocks"])
    win._add_note_block("todo")
    assert len(win._cur_page()["blocks"]) == blk_before  # blocked while locked!

    hnote_path = tmp_path / "r12_locked.hnote"
    win.on_save_file(hnote_path)
    win2 = ONoteMainWindow()
    win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win2.on_load_file(hnote_path)
    assert win2._nb["sections"][0]["pages"][1]["locked"] is True
    win.close()
    win2.close()
