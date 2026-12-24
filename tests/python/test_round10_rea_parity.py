"""Round 10 REA-driven Office 16 parity tests across all 6 productivity apps & Rust core."""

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
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def test_r10_werd_para_border_first_line_indent_space_after_and_bookmark_roundtrip(qapp, tmp_path: Path) -> None:
    win = WerdMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.editor.setPlainText("Đoạn văn có khung viền, thụt đầu dòng và đánh dấu.\nĐoạn thứ hai.")
    cur = win.editor.textCursor()
    cur.setPosition(0)
    win.editor.setTextCursor(cur)

    win.apply_paragraph_border("#185ABD")
    win.apply_space_after_pt(12.0)
    fl = win.toggle_first_line_indent(720)
    assert fl == 720
    bm = win.set_paragraph_bookmark("Muc Quan Trong")
    assert bm == "Muc_Quan_Trong"
    assert any("Muc_Quan_Trong" in win.nav_list.item(i).text() for i in range(win.nav_list.count()))

    out_docx = tmp_path / "r10_werd.docx"
    win.on_save_file(out_docx)
    with zipfile.ZipFile(out_docx) as zf:
        dxml = zf.read("word/document.xml").decode("utf-8")
    assert "<w:pBdr>" in dxml
    assert 'w:color="185ABD"' in dxml
    assert 'w:firstLine="720"' in dxml
    assert 'w:after="240"' in dxml
    assert '<w:bookmarkStart ' in dxml and 'w:name="Muc_Quan_Trong"' in dxml
    assert '<w:bookmarkEnd ' in dxml
    # Strictly verify OOXML <w:pPr> ordering: <w:pBdr> must appear before <w:spacing> and <w:ind>
    assert dxml.index("<w:pBdr>") < dxml.index("<w:spacing ") < dxml.index("<w:ind ")

    win2 = WerdMainWindow()
    win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win2.on_load_file(out_docx)
    m2 = win2.to_document_model()
    p0 = m2["blocks"][0]
    assert p0["border_color"].upper() == "#185ABD"
    assert p0["first_line_twips"] == 720
    assert p0["space_after_twips"] == 240
    assert p0["bookmark"] == "Muc_Quan_Trong"
    assert any("Muc_Quan_Trong" in win2.nav_list.item(i).text() for i in range(win2.nav_list.count()))

    # Toggling first-line indent off returns 0
    cur2 = win2.editor.textCursor()
    cur2.movePosition(QTextCursor.MoveOperation.Start)
    win2.editor.setTextCursor(cur2)
    assert win2.toggle_first_line_indent() == 0
    win.close()
    win2.close()


def test_r10_ppoint_underline_shadow_dashed_outline_and_find_replace_roundtrip(qapp, tmp_path: Path) -> None:
    win = PPointMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win._on_command("ppt.shape_roundRect")
    assert win._selected_el is not None
    win._selected_el["text"] = "Phiên bản Alpha cần thay"
    win._on_command("ppt.underline")
    win.prop_shadow_chk.setChecked(True)
    dash_idx = win.prop_dash_combo.findData("dash")
    assert dash_idx >= 0
    win.prop_dash_combo.setCurrentIndex(dash_idx)
    win._cur_slide()["notes"] = "Ghi chú Alpha cho thuyết trình"

    replaced = win.find_and_replace_all("Alpha", "V10")
    assert replaced == 2
    assert "V10" in win._selected_el["text"]
    assert "V10" in win._cur_slide()["notes"]

    out_pptx = tmp_path / "r10_ppoint.pptx"
    win.on_save_file(out_pptx)
    with zipfile.ZipFile(out_pptx) as zf:
        sxml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
    assert 'u="sng"' in sxml
    assert '<a:prstDash val="dash"/>' in sxml
    assert "<a:outerShdw " in sxml

    win2 = PPointMainWindow()
    win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win2.on_load_file(out_pptx)
    els = win2._deck["slides"][0]["elements"]
    card = next(e for e in els if "V10" in e.get("text", ""))
    assert card["kind"] == "roundRect"
    assert card["underline"] is True
    assert card["shadow"] is True
    assert card["stroke_dash"] == "dash"
    win.close()
    win2.close()


def test_r10_publi_frame_lock_dashed_stroke_snap_grid_and_preflight(qapp, tmp_path: Path) -> None:
    win = PubliMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win._on_command("pub.add_text")
    fr = win._selected_frame
    assert fr is not None
    fr["x_mm"] = 20.0
    fr["y_mm"] = 30.0
    fr["stroke_dash"] = "dash"
    assert win.toggle_frame_locked() is True
    assert fr["locked"] is True

    # Locked frame resists nudge, alignment, and deletion
    win._nudge_selected(10.0, 10.0)
    win._on_command("pub.center_h")
    win._on_command("pub.del_frame")
    assert fr in win._cur_page()["frames"]
    assert fr["x_mm"] == 20.0

    # Save & reload preserves locked + stroke_dash + SVG stroke-dasharray
    out_hpub = tmp_path / "r10_pub.hpub"
    win.on_save_file(out_hpub)
    svg = hms_office_core.publi_page_svg(json.dumps(win._pub_doc), 0)
    assert 'stroke-dasharray="3.2,1.8"' in svg

    win2 = PubliMainWindow()
    win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win2.on_load_file(out_hpub)
    fr2 = win2._cur_page()["frames"][0]
    assert fr2["locked"] is True
    assert fr2["stroke_dash"] == "dash"

    # Preflight catches overflow, out-of-bleed frame, and missing media
    win2._cur_page()["frames"].append(
        {"id": "oob1", "kind": "rect", "x_mm": 200.0, "y_mm": 10.0, "w_mm": 40.0, "h_mm": 20.0, "fill_color": "#E4F4F2"}
    )
    win2._cur_page()["frames"].append(
        {"id": "badimg", "kind": "image", "x_mm": 20.0, "y_mm": 100.0, "w_mm": 40.0, "h_mm": 30.0, "image_name": "missing.png"}
    )
    issues = win2.run_preflight_checks()
    assert any("oob1" in x for x in issues)
    assert any("badimg" in x for x in issues)

    # Toggle Snap Grid 5mm
    win2._on_toggled("pub.snap_grid", True)
    assert win2.canvas.snap_grid is True
    win.close()
    win2.close()


def test_r10_axess_duplicate_row_sql_templates_and_sql_dump(qapp, tmp_path: Path) -> None:
    win = AxessMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win._cur_table = "KhachHang"
    win._load_table_datasheet("KhachHang")
    before = len(win.db.select_table_with_rowid("KhachHang")[2])
    win.ds_table.selectRow(0)
    new_rid = win.duplicate_selected_ds_row()
    assert isinstance(new_rid, int) and new_rid > 0
    after = len(win.db.select_table_with_rowid("KhachHang")[2])
    assert after == before + 1

    # SQL template generation executes cleanly
    sql_join = win.apply_sql_template("join")
    assert "INNER JOIN" in sql_join
    cols, rows = win.db.execute_sql(sql_join)
    assert len(cols) > 0 and len(rows) > 0

    # Export full SQL dump (.sql)
    dump_path = tmp_path / "r10_dump.sql"
    n_lines = win.db.export_sql_dump(dump_path)
    assert n_lines > 5
    dump_txt = dump_path.read_text(encoding="utf-8")
    assert "CREATE TABLE KhachHang" in dump_txt
    assert "INSERT INTO" in dump_txt
    win.close()


def test_r10_outlok_import_contacts_csv_and_quick_templates(qapp, tmp_path: Path) -> None:
    db_file = tmp_path / "r10_mail.db"
    win = OutlokMainWindow(db_path=db_file)
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)

    csv_file = tmp_path / "contacts_in.csv"
    csv_file.write_text(
        "Họ tên,Email,SĐT,Công ty,Chức danh\n"
        "Trần Minh Anh,anh@hms.vn,0909123456,HMS Corp,Kỹ sư trưởng\n"
        "Lê Thu Hà,ha@hms.vn,0912987654,HMS Studio,Quản lý dự án\n",
        encoding="utf-8-sig",
    )
    imported = win.import_contacts_csv(csv_file)
    assert imported == 2
    contacts = win.store.list_contacts()
    assert any(c["full_name"] == "Trần Minh Anh" and c["phone"] == "0909123456" for c in contacts)
    assert win.contacts_table.rowCount() >= 2

    tpls_vi = win.get_email_templates("vi")
    tpls_en = win.get_email_templates("en")
    assert len(tpls_vi) == 3 and len(tpls_en) == 3
    assert all(lbl and subj and body for lbl, subj, body in tpls_vi)
    win.close()


def test_r10_onote_pin_page_sort_and_full_notebook_html_export(qapp, tmp_path: Path) -> None:
    win = ONoteMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win._on_command("note.add_page")
    win._cur_page()["title"] = "Zeta Ghi chú"
    win._on_command("note.add_page")
    win._cur_page()["title"] = "Alpha Ghi chú"
    win._refresh_nav()

    # Pin 'Alpha Ghi chú' -> floats to index 0 with 📌 badge
    assert win.toggle_pin_page() is True
    assert win._page_idx == 0
    assert win._cur_section()["pages"][0]["title"] == "Alpha Ghi chú"
    assert win._cur_section()["pages"][0]["pinned"] is True
    assert "📌" in win.page_list.item(0).text()

    # Sort by title keeps pinned page first, sorts remaining pages A->Z
    win.sort_section_pages("title")
    titles = [p["title"] for p in win._cur_section()["pages"]]
    assert titles[0] == "Alpha Ghi chú"
    assert titles[1:] == sorted(titles[1:], key=str.casefold)

    # Roundtrip .hnote preserves pinned flag
    hnote_path = tmp_path / "r10_note.hnote"
    win.on_save_file(hnote_path)
    win2 = ONoteMainWindow()
    win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win2.on_load_file(hnote_path)
    assert win2._nb["sections"][0]["pages"][0]["pinned"] is True

    # Full notebook HTML export includes TOC & all pages
    out_html = tmp_path / "r10_notebook.html"
    cnt = win2.export_notebook_html(out_html)
    assert cnt == 3
    html_txt = out_html.read_text(encoding="utf-8")
    assert "Mục lục Sổ tay (3 trang)" in html_txt
    assert "Alpha Ghi chú" in html_txt and "Zeta Ghi chú" in html_txt
    win.close()
    win2.close()
