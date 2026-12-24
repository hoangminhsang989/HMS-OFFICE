"""Round 13 REA-driven Office 16 parity tests across Rust core & all 6 productivity apps."""

from __future__ import annotations

from pathlib import Path
import zipfile

from PySide6.QtCore import Qt
from PySide6.QtGui import QTextCursor

import hms_office_core
from hms_office.axess.app import AxessMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def test_r13_werd_font_table_small_caps_dstrike_tracking_tabs_and_merged_table(qapp, tmp_path: Path) -> None:
    win = WerdMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.load_document_model(
        {
            "blocks": [
                {
                    "kind": "paragraph",
                    "right_tab_pos_twips": 9000,
                    "right_tab_leader": "dot",
                    "runs": [
                        {"text": "Mục lục Vòng 13\t12", "small_caps": True, "char_spacing_twips": 40},
                    ],
                },
                {
                    "kind": "paragraph",
                    "runs": [{"text": "Hiệu đính cũ", "double_strike": True}],
                },
                {
                    "kind": "table",
                    "header_row": True,
                    "rows": [
                        [
                            {"text": "Nhóm A (Gộp 2 cột)", "bold": True, "shading": "#D9E1F2", "align": "center", "col_span": 2},
                            {"text": "Thành tiền", "bold": True, "shading": "#D9E1F2", "align": "right", "col_span": 1},
                        ],
                        [
                            {"text": "SP-01", "align": "left"},
                            {"text": "SL 5", "align": "center"},
                            {"text": "1,200", "align": "right"},
                        ],
                    ],
                },
            ]
        }
    )

    out_docx = tmp_path / "r13_werd.docx"
    win.on_save_file(out_docx)
    with zipfile.ZipFile(out_docx) as zf:
        names = set(zf.namelist())
        assert "word/fontTable.xml" in names
        dxml = zf.read("word/document.xml").decode("utf-8")
        rels = zf.read("word/_rels/document.xml.rels").decode("utf-8")
    assert "fontTable.xml" in rels
    assert "<w:smallCaps/>" in dxml
    assert "<w:dstrike/>" in dxml
    assert '<w:spacing w:val="40"/>' in dxml
    assert '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs>' in dxml
    assert "<w:tab/>" in dxml
    assert '<w:gridSpan w:val="2"/>' in dxml
    assert '<w:jc w:val="right"/>' in dxml

    win2 = WerdMainWindow()
    win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win2.on_load_file(out_docx)
    m2 = win2.to_document_model()
    p0, p1, tbl = m2["blocks"][0], m2["blocks"][1], m2["blocks"][2]
    assert p0["right_tab_pos_twips"] == 9000
    assert p0["right_tab_leader"] == "dot"
    assert p0["runs"][0]["small_caps"] is True
    assert p0["runs"][0]["char_spacing_twips"] == 40
    assert p0["runs"][0]["text"] == "Mục lục Vòng 13\t12"
    assert p1["runs"][0]["double_strike"] is True
    assert tbl["rows"][0][0]["col_span"] == 2
    assert tbl["rows"][0][0]["align"] == "center"
    assert tbl["rows"][0][1]["align"] == "right"
    assert tbl["rows"][1][2]["align"] == "right"

    # Also test interactive toggle helpers on editor cursor
    cur = win2.editor.textCursor()
    cur.setPosition(0)
    cur.select(QTextCursor.SelectionType.WordUnderCursor)
    win2.editor.setTextCursor(cur)
    assert win2.toggle_small_caps() is False
    assert win2.toggle_char_spacing(40) == 0
    assert win2.toggle_right_dot_tab(9000) == 0
    win.close()
    win2.close()


def test_r13_ppoint_flip_v_all_caps_space_after_and_gradient_angle(qapp, tmp_path: Path) -> None:
    win = PPointMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.set_slide_gradient("#FDF2F8", "#E0F2FE", angle_deg=135.0)
    win._on_command("ppt.shape_triangle")
    assert win._selected_el is not None
    win._selected_el["text"] = "Tiêu đề HOA\nĐoạn hai cách 12pt"
    assert win.toggle_flip_vertical() is True
    assert win.toggle_element_all_caps() is True
    assert win.set_element_space_after_pt(12.0) == 12.0

    out_pptx = tmp_path / "r13_ppoint.pptx"
    win.on_save_file(out_pptx)
    with zipfile.ZipFile(out_pptx) as zf:
        sxml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
    assert 'flipV="1"' in sxml
    assert 'cap="all"' in sxml
    assert '<a:spcAft><a:spcPts val="1200"/></a:spcAft>' in sxml
    assert '<a:lin ang="8100000" scaled="1"/>' in sxml

    win2 = PPointMainWindow()
    win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win2.on_load_file(out_pptx)
    assert abs(float(win2._deck["slides"][0]["bg_gradient_angle_deg"]) - 135.0) < 0.5
    tri = next(e for e in win2._deck["slides"][0]["elements"] if "cách 12pt" in e.get("text", ""))
    assert tri["flip_v"] is True
    assert tri["all_caps"] is True
    assert abs(float(tri["space_after_pt"]) - 12.0) < 0.1
    win.close()
    win2.close()


def test_r13_publi_underline_letter_spacing_flip_h_and_duplicate_page(qapp, tmp_path: Path) -> None:
    win = PubliMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.on_new_template("flyer")
    f0 = win._cur_page()["frames"][1]
    win._on_frame_selected(f0)
    assert win.toggle_frame_underline() is True
    assert win.set_frame_letter_spacing(2.5) == 2.5
    assert win.toggle_frame_flip_h() is True
    new_idx = win.duplicate_page(0)
    assert new_idx == 1
    assert len(win._pub_doc["pages"]) == 2

    out_hpub = tmp_path / "r13_pub.hpub"
    win.on_save_file(out_hpub)
    win2 = PubliMainWindow()
    win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win2.on_load_file(out_hpub)
    assert len(win2._pub_doc["pages"]) == 2
    fr_back = win2._pub_doc["pages"][0]["frames"][1]
    assert fr_back["underline"] is True
    assert abs(float(fr_back["letter_spacing_pt"]) - 2.5) < 0.05
    assert fr_back["flip_h"] is True

    svg = hms_office_core.publi_page_svg(
        hms_office_core.publi_read_hpub_json(str(out_hpub)),
        0,
    )
    assert 'text-decoration="underline"' in svg
    assert "letter-spacing=" in svg
    assert "scale(-1 1)" in svg
    win.close()
    win2.close()


def test_r13_axess_column_quick_stats_header_sort_and_rename_query_report(qapp, tmp_path: Path) -> None:
    win = AxessMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win._load_table_datasheet("DonHang")
    st = win.update_column_quick_stats("TongTien")
    assert st["non_null"] == 2
    assert abs(float(st["sum"]) - 16000000.0) < 0.01
    assert abs(float(st["avg"]) - 8000000.0) < 0.01

    # Clicking column header toggles SQL-backed ascending/descending sort cleanly
    tong_col = [win.ds_table.horizontalHeaderItem(i).text() for i in range(win.ds_table.columnCount())].index("TongTien")
    win._on_ds_header_clicked(tong_col)
    assert win._ds_sort_col == "TongTien" and win._ds_sort_desc is False
    assert "3,500,000" in win.ds_table.item(0, tong_col).text()
    win._on_ds_header_clicked(tong_col)
    assert win._ds_sort_desc is True
    assert "12,500,000" in win.ds_table.item(0, tong_col).text()

    # Saved query & report rename persist inside SQLite
    win.db.save_query("TruyVanCu", "SELECT * FROM KhachHang")
    assert win.db.rename_saved_query("TruyVanCu", "TruyVanMoi") is True
    qnames = [q["name"] for q in win.db.list_saved("queries")]
    assert "TruyVanMoi" in qnames and "TruyVanCu" not in qnames

    win.db.save_report("BaoCaoCu", "SELECT * FROM DonHang", "Title")
    assert win.db.rename_saved_report("BaoCaoCu", "BaoCaoMoi") is True
    rnames = [r["name"] for r in win.db.list_saved("reports")]
    assert "BaoCaoMoi" in rnames and "BaoCaoCu" not in rnames
    win.close()


def test_r13_outlok_attachment_filter_and_draft_edit_promote_flow(qapp, tmp_path: Path) -> None:
    from hms_office.common.runtime_paths import SuiteRuntimePaths

    rp = SuiteRuntimePaths(app_key="email", install_dir=tmp_path, resource_root=tmp_path, data_dir=tmp_path, portable=True)
    win = OutlokMainWindow(runtime_paths=rp)
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.store.add_message(
        folder="Inbox",
        subject="Hợp đồng có đính kèm PDF",
        sender="legal@hms.vn",
        recipients="user@hms.local",
        body="Xem file đính kèm.",
        attachments=["HopDong2026.pdf"],
        is_read=0,
    )
    win._set_mail_filter("attachments")
    assert len(win._cur_msgs) == 1
    assert "đính kèm" in win._cur_msgs[0]["subject"]

    # Draft lifecycle: save draft -> select in Drafts (Edit Draft button visible) -> promote to Sent (no duplicate)
    did = win.store.add_message(
        folder="Drafts",
        subject="Thư nháp Vòng 13",
        sender="user@hms.local",
        recipients="partner@hms.vn",
        body="Nội dung tạm...",
    )
    win._cur_folder = "Drafts"
    win._set_mail_filter("all")
    win.msg_list.setCurrentRow(0)
    assert win._rp_edit_draft_btn.isHidden() is False
    assert win.promote_draft_to_sent(did, subject="Thư chính thức Vòng 13", body="Đã hoàn thiện gửi đi.") is True
    assert len(win.store.list_messages("Drafts")) == 0
    sent = win.store.list_messages("Sent")
    assert any(m["id"] == did and m["subject"] == "Thư chính thức Vòng 13" for m in sent)
    win.close()


def test_r13_onote_inline_checkbox_copy_page_and_internal_wiki_links(qapp, tmp_path: Path) -> None:
    win = ONoteMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win._cur_page()["blocks"] = [
        {
            "id": "cl1",
            "x": 32.0,
            "y": 32.0,
            "w": 360.0,
            "title": "Checklist Vòng 13",
            "body": "[ ] Kiểm tra OOXML\n[ ] Chạy COM Office 16\n[x] Đóng gói Wheel",
            "tag": "todo",
            "image_name": "",
        }
    ]
    win._refresh_nav()
    st0 = win.get_page_stats()
    assert st0["todo_total"] == 4 and st0["todo_done"] == 1  # 1 card-level todo + 3 inline checklist lines (1 done)

    assert win.toggle_block_checkbox(0, 0) is True
    assert win._cur_page()["blocks"][0]["body"].splitlines()[0] == "[x] Kiểm tra OOXML"
    st1 = win.get_page_stats()
    assert st1["todo_done"] == 2

    # Locked page blocks inline checkbox toggling
    assert win.toggle_lock_page() is True
    assert win.toggle_block_checkbox(0, 1) is False
    assert win.toggle_lock_page() is False

    # Copy page to second section & navigate via internal hms-note:// wiki link
    win._nb["sections"].append({"id": "sec2", "title": "Dự án 2", "color": "#0F6CBD", "pages": []})
    origin_uri = win.get_page_internal_link(0, 0)
    assert origin_uri.startswith("hms-note://")
    assert win.copy_page_to_section(1) is True
    assert win._sec_idx == 1
    assert len(win._nb["sections"][0]["pages"]) >= 1
    assert len(win._nb["sections"][1]["pages"]) == 1

    # Insert internal link back to origin page and follow it
    win.add_hyperlink_block("Quay lại Trang gốc", origin_uri)
    assert win.navigate_to_internal_link(origin_uri) is True
    assert win._sec_idx == 0 and win._page_idx == 0
    win.close()
