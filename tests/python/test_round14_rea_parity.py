"""Round 14 REA + Microsoft Office 16 parity regression tests across Rust core and all 6 apps."""
from __future__ import annotations

import json
from pathlib import Path
import zipfile

from PySide6.QtGui import QImage, QPainter, QTextTableFormat
from PySide6.QtCore import QRectF

import hms_office_core
from hms_office.axess.app import AxessMainWindow
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.ppoint.canvas import paint_slide
from hms_office.publi.app import PubliMainWindow, paint_publication_page
from hms_office.werd.app import WerdMainWindow


def _rt(tmp_path: Path, name: str) -> SuiteRuntimePaths:
    d = tmp_path / name
    d.mkdir(parents=True, exist_ok=True)
    return SuiteRuntimePaths(
        app_key=name,
        install_dir=d,
        resource_root=Path(__file__).resolve().parents[2],
        data_dir=d,
        portable=True,
    )


def test_edoc_theme_websettings_titlepg_colsep_right_indent_and_table_vmerge_valign(qtbot, tmp_path: Path) -> None:
    win = WerdMainWindow(_rt(tmp_path, "werd_r14"))
    qtbot.addWidget(win)
    win.header_edit.setText("Tiêu đề trang thường")
    win.footer_edit.setText("Trang {PAGE}")
    assert win.set_different_first_page(True, "Tiêu đề bìa trang 1", "Bản quyền HMS") is True
    assert win.set_columns_layout(2, line_between=True) == (2, True)

    cur = win.editor.textCursor()
    cur.insertText("Đoạn trích dẫn thụt lề phải.")
    win.editor.setTextCursor(cur)
    assert win.toggle_right_indent(720) == 720

    cur.movePosition(cur.MoveOperation.End)
    cur.insertBlock()
    tf = QTextTableFormat()
    tbl = cur.insertTable(3, 2, tf)
    tbl.cellAt(0, 0).firstCursorPosition().insertText("Nhóm gộp dọc")
    tbl.cellAt(0, 1).firstCursorPosition().insertText("Dòng 1")
    tbl.cellAt(1, 1).firstCursorPosition().insertText("Dòng 2")
    tbl.cellAt(2, 0).firstCursorPosition().insertText("Đáy trái")
    tbl.cellAt(2, 1).firstCursorPosition().insertText("Đáy phải")
    win.editor.setTextCursor(tbl.cellAt(0, 0).firstCursorPosition())
    assert win._table_edit_action("merge_cell_down") is True
    assert win._table_edit_action("valign_center") is True
    win.editor.setTextCursor(tbl.cellAt(2, 0).firstCursorPosition())
    assert win._table_edit_action("valign_bottom") is True

    out_docx = tmp_path / "r14_edoc.docx"
    win.on_save_file(out_docx)

    with zipfile.ZipFile(out_docx) as zf:
        names = set(zf.namelist())
        assert "word/theme/theme1.xml" in names
        assert "word/webSettings.xml" in names
        assert "word/header2.xml" in names
        assert "word/footer2.xml" in names
        dxml = zf.read("word/document.xml").decode("utf-8")
        assert "<w:titlePg/>" in dxml
        assert 'w:sep="1"' in dxml
        assert 'w:right="720"' in dxml
        assert '<w:vMerge w:val="restart"/>' in dxml
        assert "<w:vMerge/>" in dxml
        assert '<w:vAlign w:val="center"/>' in dxml
        assert '<w:vAlign w:val="bottom"/>' in dxml

    win2 = WerdMainWindow(_rt(tmp_path, "werd_r14_reload"))
    qtbot.addWidget(win2)
    win2.on_load_file(out_docx)
    m2 = win2.to_document_model()
    assert m2["different_first_page"] is True
    assert m2["header_text"] == "Tiêu đề trang thường"
    assert m2["first_header_text"] == "Tiêu đề bìa trang 1"
    assert m2["first_footer_text"] == "Bản quyền HMS"
    assert m2["page_setup"]["columns"] == 2
    assert m2["page_setup"]["column_line_between"] is True
    p0 = next(b for b in m2["blocks"] if b["kind"] == "paragraph")
    assert p0["right_indent_twips"] == 720
    t0 = next(b for b in m2["blocks"] if b["kind"] == "table")
    assert t0["rows"][0][0]["v_merge"] == "restart"
    assert t0["rows"][0][0]["v_align"] == "center"
    assert t0["rows"][1][0]["v_merge"] == "continue"
    assert t0["rows"][2][0]["v_align"] == "bottom"


def test_eshow_char_spacing_space_before_and_numbered_list_roundtrip(qtbot, tmp_path: Path) -> None:
    win = PPointMainWindow(_rt(tmp_path, "eshow_r14"))
    qtbot.addWidget(win)
    el = win._cur_slide()["elements"][0]
    el["text"] = "Mục phân tích 1\nMục phân tích 2"
    win._on_el_selected(el)
    assert abs(win.set_element_char_spacing_pt(3.0) - 3.0) < 0.05
    assert abs(win.set_element_space_before_pt(8.0) - 8.0) < 0.05
    assert win.set_element_list_kind("numbered") == "numbered"

    out_pptx = tmp_path / "r14_eshow.pptx"
    win.on_save_file(out_pptx)

    with zipfile.ZipFile(out_pptx) as zf:
        sxml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
        assert 'spc="300"' in sxml
        assert '<a:spcBef><a:spcPts val="800"/></a:spcBef>' in sxml
        assert '<a:buAutoNum type="arabicPeriod"/>' in sxml

    win2 = PPointMainWindow(_rt(tmp_path, "eshow_r14_reload"))
    qtbot.addWidget(win2)
    win2.on_load_file(out_pptx)
    el2 = win2._cur_slide()["elements"][0]
    assert abs(float(el2["char_spacing_pt"]) - 3.0) < 0.1
    assert abs(float(el2["space_before_pt"]) - 8.0) < 0.1
    assert el2["list_kind"] == "numbered"
    img = QImage(480, 270, QImage.Format.Format_ARGB32)
    p = QPainter(img)
    paint_slide(
        p,
        QRectF(0, 0, 480, 270),
        win2._cur_slide(),
        float(win2._deck["slide_width_pt"]),
        float(win2._deck["slide_height_pt"]),
        win2._deck.get("media") or {},
    )
    p.end()


def test_eprint_strike_all_caps_flip_v_and_gradient_fill_roundtrip(qtbot, tmp_path: Path) -> None:
    win = PubliMainWindow(_rt(tmp_path, "eprint_r14"))
    qtbot.addWidget(win)
    win.on_new_template("flyer")
    fr = win._cur_page()["frames"][1]
    win._on_frame_selected(fr)
    assert win.toggle_frame_strike() is True
    assert win.toggle_frame_all_caps() is True
    assert win.toggle_frame_flip_v() is True
    assert win.set_frame_fill_gradient("#BAE6FD") == "#BAE6FD"

    out_hpub = tmp_path / "r14_eprint.hpub"
    win.on_save_file(out_hpub)

    svg = hms_office_core.publi_page_svg(json.dumps(win._pub_doc), 0)
    assert 'text-decoration="line-through"' in svg
    assert "<linearGradient" in svg
    assert "scale(1 -1)" in svg

    win2 = PubliMainWindow(_rt(tmp_path, "eprint_r14_reload"))
    qtbot.addWidget(win2)
    win2.on_load_file(out_hpub)
    fr2 = next(f for f in win2._cur_page()["frames"] if f["id"] == fr["id"])
    assert fr2["strike"] is True
    assert fr2["all_caps"] is True
    assert fr2["flip_v"] is True
    assert fr2["fill_gradient_end"].upper() == "#BAE6FD"
    img = QImage(320, 440, QImage.Format.Format_ARGB32)
    p = QPainter(img)
    paint_publication_page(p, QRectF(0, 0, 320, 440), win2._pub_doc, 0, show_guides=False)
    p.end()


def test_edata_saved_forms_crud_and_sql_views(qtbot, tmp_path: Path) -> None:
    win = AxessMainWindow(_rt(tmp_path, "edata_r14"))
    qtbot.addWidget(win)
    win._on_table_pick("KhachHang")
    fdef = win.save_current_form("Form_KH", title="Phiếu Khách Hàng")
    assert fdef["name"] == "Form_KH"
    assert fdef["source_table"] == "KhachHang"
    assert win.open_saved_form("Form_KH") is True
    assert win.work_stack.currentIndex() == 2
    assert "Phiếu Khách Hàng" in win.form_hdr.text()

    assert win.db.rename_saved_form("Form_KH", "Form_KH_V2") is True
    assert win.db.get_form("Form_KH_V2") is not None

    vname = win.create_sql_view("v_DonHangLon", "SELECT MaDH, SanPham, TongTien FROM DonHang WHERE TongTien >= 1000000")
    assert vname == "v_DonHangLon"
    assert "v_DonHangLon" in win.db.list_views()
    assert "CREATE VIEW" in win.db.get_view_sql("v_DonHangLon").upper()
    cols, rows = win.db.execute_sql('SELECT * FROM "v_DonHangLon"')
    assert "SanPham" in cols and len(rows) >= 1

    saved_db = tmp_path / "r14_edata.hmsdb"
    win.on_save_file(saved_db)
    win2 = AxessMainWindow(_rt(tmp_path, "edata_r14_reload"))
    qtbot.addWidget(win2)
    win2.on_load_file(saved_db)
    assert "v_DonHangLon" in win2.db.list_views()
    assert win2.db.get_form("Form_KH_V2") is not None
    assert win2.db.drop_view("v_DonHangLon") is True
    assert win2.db.delete_saved_form("Form_KH_V2") is True


def test_email_inline_quick_reply_threading_and_high_importance_filter(qtbot, tmp_path: Path) -> None:
    win = OutlokMainWindow(_rt(tmp_path, "email_r14"))
    qtbot.addWidget(win)
    m_hi = win.store.add_message(
        folder="Inbox",
        subject="Phê duyệt báo giá Q4",
        sender="khach@hms.vn",
        recipients="user@hms.local",
        body="Nhờ anh xác nhận sớm.",
        importance="High",
        is_read=0,
    )
    win.store.add_message(
        folder="Inbox",
        subject="Bản tin nội bộ",
        sender="hr@hms.vn",
        recipients="user@hms.local",
        body="Thông báo thường.",
        importance="Normal",
        is_read=1,
    )
    win._set_mail_filter("high")
    assert len(win._cur_msgs) == 1
    assert int(win._cur_msgs[0]["id"]) == m_hi

    win.msg_list.setCurrentRow(0)
    assert win._quick_reply_wrap.isHidden() is False
    reply_id = win.send_quick_reply("Đã phê duyệt, tiến hành ngay.")
    assert reply_id > 0
    thread = win.store.list_thread_messages("Phê duyệt báo giá Q4")
    assert len(thread) == 2
    assert thread[1]["subject"] == "Re: Phê duyệt báo giá Q4"
    assert "💬 2" in win.msg_hdr.text()


def test_enote_tag_summary_page_find_replace_and_move_page(qtbot, tmp_path: Path) -> None:
    win = ONoteMainWindow(_rt(tmp_path, "enote_r14"))
    qtbot.addWidget(win)
    pg0 = win._cur_page()
    pg0["blocks"] = [
        {"id": "b1", "x": 36, "y": 24, "w": 360, "title": "Việc cũ Alpha", "body": "Kiểm tra Alpha trước thứ 6", "tag": "todo"},
        {"id": "b2", "x": 36, "y": 210, "w": 360, "title": "Lưu ý Alpha", "body": "", "tag": "important", "table_rows": [["Mã", "Ghi chú"], ["Alpha", "OK"]]},
    ]
    win._refresh_nav()

    cnt = win.find_replace_in_page("Alpha", "Beta")
    assert cnt == 4
    assert "Beta" in pg0["blocks"][0]["body"]
    assert pg0["blocks"][1]["table_rows"][1][0] == "Beta"

    # Locked page rejects replace
    win.toggle_lock_page()
    assert win.find_replace_in_page("Beta", "Gamma") == 0
    win.toggle_lock_page()

    # OneNote 16 Create Summary Page
    sum_pg = win.create_tag_summary_page()
    assert sum_pg is not None
    assert len(sum_pg["blocks"]) == 2
    assert sum_pg["blocks"][0]["link_url"].startswith("hms-note://")
    assert "Việc cũ Beta" in sum_pg["blocks"][0]["body"]

    # Reorder pages up/down inside section
    end_idx = win._page_idx
    assert end_idx >= 1
    assert win.move_page(-1) is True
    assert win._page_idx == end_idx - 1
    assert win.move_page(1) is True
    assert win._page_idx == end_idx
