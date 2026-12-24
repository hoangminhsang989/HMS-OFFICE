"""Round 7 REA + Office 16 parity regression tests across all 6 HMS-ESUITE apps."""

from __future__ import annotations

import json
from pathlib import Path
import zipfile

import pytest
from PySide6.QtCore import Qt
from PySide6.QtGui import QImage, QPainter, QTextCursor
from PySide6.QtWidgets import QPushButton, QTableWidget

import hms_office_core
from hms_office.axess.app import AxessMainWindow
from hms_office.common import i18n
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.ppoint.canvas import paint_slide
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


@pytest.fixture(autouse=True)
def _restore_suite_lang():
    prev = i18n._ACTIVE_LANGUAGE
    i18n._ACTIVE_LANGUAGE = "vi"
    yield
    i18n._ACTIVE_LANGUAGE = prev


def _isolated_paths(tmp_path: Path, app_key: str) -> SuiteRuntimePaths:
    data_dir = tmp_path / "suite_r7" / app_key
    data_dir.mkdir(parents=True, exist_ok=True)
    return SuiteRuntimePaths(
        app_key=app_key,
        install_dir=Path(__file__).resolve().parents[2],
        resource_root=Path(__file__).resolve().parents[2],
        data_dir=data_dir,
        portable=True,
    )


def _silent_show(win) -> None:
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.resize(1280, 800)
    win.show()


def test_round7_edoc_track_changes_type_delete_and_page_borders_roundtrip(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "edoc")
    win = WerdMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        win.editor.setPlainText("Bản gốc đầu tiên.")
        win._on_toggled("werd.track_changes", True)
        # Select "đầu tiên" and mark deletion via Track Changes
        cur = win.editor.textCursor()
        txt = win.editor.toPlainText()
        pos = txt.index("đầu tiên")
        cur.setPosition(pos)
        cur.setPosition(pos + len("đầu tiên"), QTextCursor.MoveMode.KeepAnchor)
        win.editor.setTextCursor(cur)
        assert win.track_delete_selection() is True

        # Move to end and type tracked insertion
        cur = win.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        win.editor.setTextCursor(cur)
        win.track_insert_text(" Đã cập nhật.")

        # Enable persistent Page Borders (<w:pgBorders>)
        win._on_command("werd.page_border")
        assert win._page_border_accent is True
        assert win._page_setup["page_border_color"] == "#185ABD"

        out_docx = tmp_path / "r7_track_border.docx"
        win.on_save_file(out_docx)
        assert out_docx.exists()

        with zipfile.ZipFile(out_docx, "r") as zf:
            settings_xml = zf.read("word/settings.xml").decode("utf-8")
            doc_xml = zf.read("word/document.xml").decode("utf-8")
        assert "<w:trackRevisions/>" in settings_xml
        assert "<w:pgBorders" in doc_xml
        assert 'w:color="185ABD"' in doc_xml
        assert '<w:del w:id="1"' in doc_xml
        assert '<w:ins w:id="2"' in doc_xml

        # Reload into fresh window and verify both page border & revisions survive
        win2 = WerdMainWindow(runtime_paths=rp)
        _silent_show(win2)
        try:
            win2.on_load_file(out_docx)
            assert win2._track_changes is True
            assert win2._page_border_accent is True
            assert win2._page_setup["page_border_color"].upper() == "#185ABD"
            m = win2.to_document_model()
            revs = [r.get("revision") for r in m["blocks"][0]["runs"] if r.get("revision")]
            assert "del" in revs and "ins" in revs

            # Accept revisions removes "đầu tiên" and keeps "Đã cập nhật."
            win2._on_command("werd.accept_revs")
            plain = win2.editor.toPlainText()
            assert "đầu tiên" not in plain
            assert "Đã cập nhật." in plain
        finally:
            win2.close()
    finally:
        win.close()


def test_round7_eshow_bullets_slide_number_and_footer_roundtrip(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "eshow")
    win = PPointMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        win._cur_slide()["elements"] = [
            {
                "id": "el_bul",
                "kind": "textbox",
                "x_pt": 72.0,
                "y_pt": 110.0,
                "w_pt": 700.0,
                "h_pt": 220.0,
                "text": "• Điểm thứ nhất\n• Điểm thứ hai\nĐoạn kết luận",
                "font_family": "Calibri",
                "font_size_pt": 20.0,
                "text_color": "#1F1F1F",
                "align": "left",
            }
        ]
        win.set_slide_header_footer(footer_text="HMS-ESHOW 2026", show_slide_number=True, apply_all=True)
        out_pptx = tmp_path / "r7_bullets_hf.pptx"
        win.on_save_file(out_pptx)

        with zipfile.ZipFile(out_pptx, "r") as zf:
            sxml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
        assert '<a:buChar char="•"/>' in sxml
        assert 'type="sldNum"' in sxml
        assert 'type="slidenum"' in sxml
        assert 'type="ftr"' in sxml
        assert "HMS-ESHOW 2026" in sxml

        # Render via paint_slide with slide_number=1
        img = QImage(960, 540, QImage.Format.Format_ARGB32)
        p = QPainter(img)
        paint_slide(p, img.rect().toRectF(), win._cur_slide(), 960.0, 540.0, {}, slide_number=1)
        p.end()
        assert not img.isNull()

        win2 = PPointMainWindow(runtime_paths=rp)
        _silent_show(win2)
        try:
            win2.on_load_file(out_pptx)
            sl = win2._deck["slides"][0]
            assert sl["show_slide_number"] is True
            assert sl["footer_text"] == "HMS-ESHOW 2026"
            assert len(sl["elements"]) == 1
            assert sl["elements"][0]["text"] == "• Điểm thứ nhất\n• Điểm thứ hai\nĐoạn kết luận"
        finally:
            win2.close()
    finally:
        win.close()


def test_round7_edata_sort_asc_desc_and_drop_foreign_key(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "edata")
    win = AxessMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        win._cur_table = "KhachHang"
        win.sort_datasheet_column("TenKH", desc=False)
        asc_names = [win.ds_table.item(r, 1).text() for r in range(win.ds_table.rowCount())]
        assert asc_names == sorted(asc_names)

        win.sort_datasheet_column("TenKH", desc=True)
        desc_names = [win.ds_table.item(r, 1).text() for r in range(win.ds_table.rowCount())]
        assert desc_names == sorted(desc_names, reverse=True)
        assert asc_names[0] != desc_names[0]

        # Create a table with FK and then drop that FK cleanly while preserving rows
        win.db.create_table("ChiNhanh", [("ID", "INTEGER PRIMARY KEY AUTOINCREMENT"), ("TenCN", "TEXT NOT NULL")])
        win.db.conn.execute("INSERT INTO ChiNhanh (TenCN) VALUES ('Hà Nội')")
        win.db.create_table("KhoHang", [("ID", "INTEGER PRIMARY KEY AUTOINCREMENT"), ("ChiNhanhID", "INTEGER"), ("TenKho", "TEXT")])
        win.db.conn.execute("INSERT INTO KhoHang (ChiNhanhID, TenKho) VALUES (1, 'Kho Bắc')")
        win.db.conn.commit()

        win.db.add_foreign_key("KhoHang", "ChiNhanhID", "ChiNhanh", "ID")
        assert any(fk["from_table"] == "KhoHang" and fk["to_table"] == "ChiNhanh" for fk in win.db.list_relationships())

        assert win.db.drop_foreign_key("KhoHang", "ChiNhanhID", "ChiNhanh", "ID") is True
        assert not any(fk["from_table"] == "KhoHang" and fk["to_table"] == "ChiNhanh" for fk in win.db.list_relationships())
        _, rows = win.db.execute_sql("SELECT TenKho FROM KhoHang")
        assert rows == [["Kho Bắc"]]
    finally:
        win.close()


def test_round7_eprint_stroke_width_page_reorder_and_png_export(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "eprint")
    win = PubliMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        win._pub_doc["pages"][0]["name"] = "Trang A"
        win._on_command("pub.add_page")
        win._pub_doc["pages"][1]["name"] = "Trang B"
        assert win._page_idx == 1
        assert win.move_page(-1) is True
        assert win._page_idx == 0
        assert [p["name"] for p in win._pub_doc["pages"]] == ["Trang B", "Trang A"]

        win._on_command("pub.add_rect")
        assert win._selected_frame is not None
        win.frame_stroke_w.setValue(1.6)
        assert abs(float(win._selected_frame["stroke_width_mm"]) - 1.6) < 0.05

        out_hpub = tmp_path / "r7_dtp.hpub"
        win.on_save_file(out_hpub)
        loaded = json.loads(hms_office_core.publi_read_hpub_json(str(out_hpub)))
        assert abs(float(loaded["pages"][0]["frames"][0]["stroke_width_mm"]) - 1.6) < 0.05
        svg = hms_office_core.publi_page_svg(json.dumps(loaded), 0)
        assert 'stroke-width="1.60"' in svg

        out_png = tmp_path / "page1.png"
        win.export_page_png(out_png, dpi=100)
        assert out_png.exists() and out_png.read_bytes()[:8] == b"\x89PNG\r\n\x1a\n"
        im = QImage(str(out_png))
        assert im.width() > 300 and im.height() > 300
    finally:
        win.close()


def test_round7_enote_table_del_row_col_ink_redo_and_export_docx(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "enote")
    win = ONoteMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        win._on_command("note.add_table")
        tbl_blk = next(b for b in win._cur_page()["blocks"] if b.get("table_rows"))
        assert len(tbl_blk["table_rows"]) == 3
        assert len(tbl_blk["table_rows"][0]) == 3

        # Find the container's "- Hàng" and "- Cột" buttons and trigger them
        tbl_box = next(c for c in win.canvas._containers if c.findChild(QTableWidget) is not None)
        btns = {b.text(): b for b in tbl_box.findChildren(QPushButton)}
        assert "- Hàng" in btns and "- Cột" in btns
        btns["- Hàng"].click()
        btns["- Cột"].click()
        assert len(tbl_blk["table_rows"]) == 2
        assert len(tbl_blk["table_rows"][0]) == 2

        # Ink undo + redo stack
        win._cur_page()["ink_strokes"] = [
            {"color": "#7719AA", "width": 2.6, "points": [[10.0, 10.0], [40.0, 40.0]]},
            {"color": "#0F6CBD", "width": 2.6, "points": [[50.0, 20.0], [90.0, 60.0]]},
        ]
        assert win.undo_last_ink_stroke() is True
        assert len(win._cur_page()["ink_strokes"]) == 1
        assert win.redo_last_ink_stroke() is True
        assert len(win._cur_page()["ink_strokes"]) == 2

        # Export active OneNote page directly to Word 16 .docx
        out_docx = tmp_path / "enote_page.docx"
        win.export_page_docx(out_docx)
        assert out_docx.exists()
        doc_model = json.loads(hms_office_core.word_read_docx_json(str(out_docx)))
        tbl_blocks = [b for b in doc_model["blocks"] if b.get("kind") == "table"]
        assert len(tbl_blocks) == 1
        assert len(tbl_blocks[0]["rows"]) == 2
        assert len(tbl_blocks[0]["rows"][0]) == 2
    finally:
        win.close()


def test_round7_email_accent_folded_search_cal_contacts_tasks(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "email")
    win = OutlokMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        win.store.add_event("Họp triển khai dự án Q4", "20261210T090000", "20261210T100000", "Phòng họp B")
        win.store.add_contact("Nguyễn Minh Khôi", "khoi@hms.pro.vn", "0909888777", "HMS Tech", "Kỹ sư")
        win.store.add_task("Kiểm thử bản phát hành Đợt 7", due_date="2026-12-12", priority="High")

        win._refresh_calendar()
        win.cal_search.setText("hop trien khai")
        assert win.events_table.rowCount() >= 1
        assert any("triển khai" in win.events_table.item(r, 0).text() for r in range(win.events_table.rowCount()))
        win.cal_search.setText("khong_ton_tai_xyz")
        assert win.events_table.rowCount() == 0

        win._refresh_contacts()
        win.contact_search.setText("nguyen minh khoi")
        assert win.contacts_table.rowCount() == 1
        assert win.contacts_table.item(0, 0).text() == "Nguyễn Minh Khôi"
        win.contact_search.setText("khong_ton_tai_xyz")
        assert win.contacts_table.rowCount() == 0

        win._refresh_tasks()
        win.task_search.setText("kiem thu ban phat hanh")
        assert win.tasks_list.count() == 1
        assert "Kiểm thử bản phát hành Đợt 7" in win.tasks_list.item(0).text()
        win.task_search.setText("khong_ton_tai_xyz")
        assert win.tasks_list.count() == 0
    finally:
        win.close()
