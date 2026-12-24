"""Round 11 REA-driven Office 16 parity tests across all 6 productivity apps & Rust core."""

from __future__ import annotations

import json
from pathlib import Path
import zipfile

from PySide6.QtCore import Qt
from PySide6.QtGui import QTextCursor, QTextTableFormat

import hms_office_core
from hms_office.axess.app import AxessMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def test_r11_werd_keep_next_space_before_tbl_header_and_core_props_roundtrip(qapp, tmp_path: Path) -> None:
    win = WerdMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.editor.setPlainText("Mục 1: Tổng quan\nNội dung chi tiết bám sát tiêu đề.")
    cur = win.editor.textCursor()
    cur.setPosition(0)
    win.editor.setTextCursor(cur)

    # Heading1 sets keep_with_next automatically; also test explicit space_before_pt
    win._apply_paragraph_style("Heading1")
    win.apply_space_before_pt(12.0)
    win.apply_space_after_pt(6.0)

    # Append a Word table with repeating header row (<w:tblHeader/>)
    cur.movePosition(QTextCursor.MoveOperation.End)
    cur.insertBlock()
    tf = QTextTableFormat()
    tf.setHeaderRowCount(1)
    tbl = cur.insertTable(2, 2, tf)
    tbl.cellAt(0, 0).firstCursorPosition().insertText("Cột A")
    tbl.cellAt(0, 1).firstCursorPosition().insertText("Cột B")
    tbl.cellAt(1, 0).firstCursorPosition().insertText("100")
    tbl.cellAt(1, 1).firstCursorPosition().insertText("200")

    win.set_doc_properties(
        title="Báo cáo Vòng 11",
        author="HMS Studio",
        subject="Kiểm chứng OOXML",
        keywords="hms,word16,v11",
    )

    out_docx = tmp_path / "r11_werd.docx"
    win.on_save_file(out_docx)
    with zipfile.ZipFile(out_docx) as zf:
        dxml = zf.read("word/document.xml").decode("utf-8")
        cxml = zf.read("docProps/core.xml").decode("utf-8")
    assert "<w:keepNext/>" in dxml
    assert 'w:before="240"' in dxml
    assert 'w:after="120"' in dxml
    assert "<w:tblHeader/>" in dxml
    assert dxml.index("<w:keepNext/>") < dxml.index("<w:spacing ")
    assert "<dc:title>Báo cáo Vòng 11</dc:title>" in cxml
    assert "<dc:creator>HMS Studio</dc:creator>" in cxml
    assert "<cp:keywords>hms,word16,v11</cp:keywords>" in cxml

    win2 = WerdMainWindow()
    win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win2.on_load_file(out_docx)
    m2 = win2.to_document_model()
    assert m2["doc_title"] == "Báo cáo Vòng 11"
    assert m2["doc_author"] == "HMS Studio"
    assert m2["doc_subject"] == "Kiểm chứng OOXML"
    assert m2["doc_keywords"] == "hms,word16,v11"
    p0 = m2["blocks"][0]
    assert p0["keep_with_next"] is True
    assert p0["space_before_twips"] == 240
    assert p0["space_after_twips"] == 120
    t_blk = next(b for b in m2["blocks"] if b["kind"] == "table")
    assert t_blk["header_row"] is True
    win.close()
    win2.close()


def test_r11_ppoint_valign_fill_opacity_strike_trans_speed_and_doc_props_roundtrip(qapp, tmp_path: Path) -> None:
    win = PPointMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win._on_command("ppt.shape_roundRect")
    assert win._selected_el is not None
    win._selected_el["text"] = "Khối bán trong suốt có gạch ngang"
    win._selected_el["fill_color"] = "#C43E1C"
    win._on_command("ppt.strike")
    win.prop_valign_combo.setCurrentIndex(win.prop_valign_combo.findData("middle"))
    win.prop_fill_op.setValue(70)
    win.prop_trans_combo.setCurrentIndex(win.prop_trans_combo.findData("fade"))
    win.prop_trans_spd.setCurrentIndex(win.prop_trans_spd.findData(1000))
    win.set_doc_properties(title="Thuyết trình Vòng 11", author="HMS Presenter", subject="PowerPoint 16")

    out_pptx = tmp_path / "r11_ppoint.pptx"
    win.on_save_file(out_pptx)
    with zipfile.ZipFile(out_pptx) as zf:
        sxml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
        cxml = zf.read("docProps/core.xml").decode("utf-8")
    assert 'anchor="ctr"' in sxml
    assert '<a:alpha val="70000"/>' in sxml
    assert 'strike="sngStrike"' in sxml
    assert '<p:transition spd="slow">' in sxml
    assert "<dc:title>Thuyết trình Vòng 11</dc:title>" in cxml
    assert "<dc:creator>HMS Presenter</dc:creator>" in cxml

    win2 = PPointMainWindow()
    win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win2.on_load_file(out_pptx)
    assert win2._deck["doc_title"] == "Thuyết trình Vòng 11"
    assert win2._deck["doc_author"] == "HMS Presenter"
    assert win2._deck["slides"][0]["transition_ms"] == 1000
    card = next(e for e in win2._deck["slides"][0]["elements"] if "bán trong suốt" in e.get("text", ""))
    assert card["strike"] is True
    assert card["vertical_align"] == "middle"
    assert abs(float(card["fill_opacity"]) - 0.70) < 0.02
    win.close()
    win2.close()


def test_r11_publi_columns_layers_hide_and_line_height_roundtrip(qapp, tmp_path: Path) -> None:
    win = PubliMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    assert win.set_page_columns(3, 6.0) == 3
    win._on_command("pub.add_text")
    f1 = win._selected_frame
    assert f1 is not None
    f1["text"] = "Dòng 1\nDòng 2 giãn rộng"
    win.frame_line_h.setValue(1.80)
    win._on_command("pub.add_rect")
    f2 = win._selected_frame
    assert f2 is not None
    assert win.layers_list.count() == 2

    # Hide f2 -> disappears from SVG export and Preflight warnings
    assert win.toggle_frame_hidden(f2["id"]) is True
    assert f2["hidden"] is True
    assert any("🚫" in win.layers_list.item(i).text() for i in range(win.layers_list.count()))

    svg = hms_office_core.publi_page_svg(json.dumps(win._pub_doc), 0)
    assert "Dòng 1" in svg and "Dòng 2 giãn rộng" in svg
    assert f2["fill_color"] not in svg

    out_hpub = tmp_path / "r11_pub.hpub"
    win.on_save_file(out_hpub)
    win2 = PubliMainWindow()
    win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win2.on_load_file(out_hpub)
    assert win2._pub_doc["columns"] == 3
    assert abs(float(win2._pub_doc["gutter_mm"]) - 6.0) < 0.05
    frs2 = win2._cur_page()["frames"]
    assert abs(float(frs2[0]["line_height"]) - 1.80) < 0.02
    assert frs2[1]["hidden"] is True
    win.close()
    win2.close()


def test_r11_axess_import_sql_script_find_replace_and_saved_reports_crud(qapp, tmp_path: Path) -> None:
    win = AxessMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)

    sql_file = tmp_path / "seed_v11.sql"
    sql_file.write_text(
        "CREATE TABLE SanPham (MaSP INTEGER PRIMARY KEY AUTOINCREMENT, TenSP TEXT, Hang TEXT);\n"
        "INSERT INTO SanPham(TenSP, Hang) VALUES ('HMS-EDOC Old', 'HMS'), ('HMS-ESHOW Old', 'HMS');\n",
        encoding="utf-8",
    )
    cnt = win.db.import_sql_script(sql_file)
    assert cnt >= 2
    assert "SanPham" in win.db.list_tables()

    updated = win.db.find_replace_in_table("SanPham", "TenSP", "Old", "Pro V11")
    assert updated == 2
    _c, _rids, rows = win.db.select_table_with_rowid("SanPham")
    assert all("Pro V11" in str(r[1]) for r in rows)

    win.db.save_report("BaoCaoSanPham", "SELECT * FROM SanPham ORDER BY MaSP", "BÁO CÁO SẢN PHẨM V11")
    win._refresh_objects()
    assert any(win.obj_reports.item(i).text() == "BaoCaoSanPham" for i in range(win.obj_reports.count()))
    assert win.db.delete_saved_report("BaoCaoSanPham") is True
    win._refresh_objects()
    assert not any(win.obj_reports.item(i).text() == "BaoCaoSanPham" for i in range(win.obj_reports.count()))
    win.close()


def test_r11_outlok_custom_folders_mail_to_task_and_task_update(qapp, tmp_path: Path) -> None:
    db_file = tmp_path / "r11_mail.db"
    win = OutlokMainWindow(db_path=db_file)
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)

    assert win.create_custom_folder("Dự án 2026") is True
    assert "Dự án 2026" in win.store.list_custom_folders()
    assert any("Dự án 2026" in win.folder_list.item(i).text() for i in range(win.folder_list.count()))

    mid = win.store.add_message(
        folder="Inbox",
        subject="Duyệt hợp đồng Q4",
        sender="partner@hms.vn",
        recipients="user@hms.local",
        importance="High",
        body="Vui lòng kiểm tra và ký duyệt.",
        is_read=0,
    )
    win.store.move_message(mid, "Dự án 2026")
    win._cur_folder = "Dự án 2026"
    win._refresh_mail()
    assert len(win._cur_msgs) == 1
    assert any("Dự án 2026 (1)" in win.folder_list.item(i).text() for i in range(win.folder_list.count()))

    # Convert email to task (preserving High priority) and edit task
    win.msg_list.setCurrentRow(0)
    tid = win.create_task_from_current_mail()
    assert tid > 0
    tasks = win.store.list_tasks()
    t0 = next(t for t in tasks if t["id"] == tid)
    assert "Duyệt hợp đồng Q4" in t0["title"] and t0["priority"] == "High"
    win.store.update_task(tid, "Duyệt hợp đồng Q4 — Đã rà soát", "2026-12-20", "Normal")
    t1 = next(t for t in win.store.list_tasks() if t["id"] == tid)
    assert t1["due_date"] == "2026-12-20" and t1["priority"] == "Normal"

    # Deleting custom folder safely returns its messages to Inbox
    assert win.delete_custom_folder("Dự án 2026") is True
    assert "Dự án 2026" not in win.store.list_custom_folders()
    inbox_ids = [m["id"] for m in win.store.list_messages("Inbox")]
    assert mid in inbox_ids
    win.close()


def test_r11_onote_search_results_list_unchecked_tag_filter_and_import_markdown(qapp, tmp_path: Path) -> None:
    win = ONoteMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)

    md_file = tmp_path / "ke_hoach_v11.md"
    md_file.write_text(
        "# Kế hoạch Kiểm thử Vòng 11\n\n"
        "## Tổng quan\n"
        "Đồng bộ chuẩn Office 16 toàn bộ 6 ứng dụng.\n\n"
        "- [ ] Hoàn thiện kiểm chứng COM\n"
        "- [x] Biên dịch Rust lõi\n\n"
        "| Ứng dụng | Trạng thái |\n"
        "| --- | --- |\n"
        "| HMS-EDOC | Đạt |\n"
        "| HMS-ESHOW | Đạt |\n",
        encoding="utf-8",
    )
    pg = win.import_markdown_page(md_file)
    assert pg["title"] == "Kế hoạch Kiểm thử Vòng 11"
    tags = [b.get("tag") for b in pg["blocks"]]
    assert "todo" in tags and "todo_done" in tags
    assert any(b.get("table_rows") and len(b["table_rows"]) == 3 for b in pg["blocks"])

    # Tag Summary unchecked-only filter
    win.tags_unchecked_chk.setChecked(False)
    all_tags = win._refresh_tag_summary()
    win.tags_unchecked_chk.setChecked(True)
    open_tags = win._refresh_tag_summary()
    assert len(all_tags) > len(open_tags) >= 1
    assert all(t["tag"] == "todo" for t in open_tags)

    # Search results list populates across pages & clears when search cleared
    win._on_search("Office 16")
    assert win.search_results_list.count() >= 1
    win._on_search("")
    assert win.search_results_list.count() == 0
    win.close()
