"""Round 8 REA + Office 16 parity regression tests across all 6 HMS-ESUITE apps."""

from __future__ import annotations

import json
from pathlib import Path
import zipfile

import pytest
from PySide6.QtCore import Qt

import hms_office_core
from hms_office.axess.app import AxessMainWindow
from hms_office.common import i18n
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.ppoint.canvas import SlideShowWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


@pytest.fixture(autouse=True)
def _restore_suite_lang():
    prev = i18n._ACTIVE_LANGUAGE
    i18n._ACTIVE_LANGUAGE = "vi"
    yield
    i18n._ACTIVE_LANGUAGE = prev


def _isolated_paths(tmp_path: Path, app_key: str) -> SuiteRuntimePaths:
    data_dir = tmp_path / "suite_r8" / app_key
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


def test_round8_edoc_docx_table_grid_widths_and_rtf_table_export(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "edoc")
    win = WerdMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        win.load_document_model(
            {
                "blocks": [
                    {"kind": "paragraph", "runs": [{"text": "Báo cáo có bảng:"}]},
                    {
                        "kind": "table",
                        "rows": [
                            [
                                {"text": "Hạng mục", "bold": True, "shading": "#D9E1F2"},
                                {"text": "Trạng thái", "bold": True, "shading": "#D9E1F2"},
                            ],
                            [
                                {"text": "Đợt 8 REA"},
                                {"text": "Hoàn tất"},
                            ],
                        ],
                    },
                ]
            }
        )
        out_docx = tmp_path / "r8_table.docx"
        win.on_save_file(out_docx)
        with zipfile.ZipFile(out_docx, "r") as zf:
            dxml = zf.read("word/document.xml").decode("utf-8")
        assert "<w:tblW " in dxml
        assert "<w:tblGrid>" in dxml
        assert "<w:gridCol " in dxml
        assert "<w:tcW " in dxml
        assert "<w:tblCellMar>" in dxml

        out_rtf = tmp_path / "r8_table.rtf"
        win.on_save_file(out_rtf)
        rtf_txt = out_rtf.read_text(encoding="utf-8")
        assert "\\trowd" in rtf_txt
        assert "\\cellx" in rtf_txt
        assert "\\row" in rtf_txt
    finally:
        win.close()


def test_round8_eshow_hide_slide_skips_in_slideshow_and_styled_pptx_table(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "eshow")
    win = PPointMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        # Slide 1 has a styled table; Slide 2 is hidden; Slide 3 is visible
        win._cur_slide()["elements"].append(
            {
                "id": "tbl_r8",
                "kind": "table",
                "x_pt": 72.0,
                "y_pt": 140.0,
                "w_pt": 520.0,
                "h_pt": 150.0,
                "table_rows": [["Chỉ tiêu", "Kết quả"], ["Đợt 8", "100%"]],
            }
        )
        win._on_command("ppt.new_slide")  # Slide 2 (idx 1)
        assert win.toggle_hide_slide() is True
        win._on_command("ppt.new_slide")  # Slide 3 (idx 2)
        assert bool(win._deck["slides"][1].get("hidden")) is True
        assert "⊘" in win.slide_list.item(1).text()

        # SlideShowWindow must skip hidden Slide 2 (0 -> 2 -> 0)
        ss = SlideShowWindow(win._deck, start_index=0)
        try:
            assert ss._idx == 0
            ss.next_slide()
            assert ss._idx == 2
            ss.prev_slide()
            assert ss._idx == 0
        finally:
            ss.close()

        out_pptx = tmp_path / "r8_hidden_tbl.pptx"
        win.on_save_file(out_pptx)
        with zipfile.ZipFile(out_pptx, "r") as zf:
            s1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            s2 = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        assert 'val="C43E1C"' in s1
        assert "<a:lnB " in s1
        assert 'show="0"' in s2

        win2 = PPointMainWindow(runtime_paths=rp)
        _silent_show(win2)
        try:
            win2.on_load_file(out_pptx)
            assert win2._deck["slides"][0].get("hidden") is False
            assert win2._deck["slides"][1].get("hidden") is True
            assert win2._deck["slides"][2].get("hidden") is False
        finally:
            win2.close()
    finally:
        win.close()


def test_round8_eprint_svg_exports_text_and_corner_radius(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "eprint")
    win = PubliMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        win._on_command("pub.add_text")
        assert win._selected_frame is not None
        win.frame_text.setPlainText("Tiêu đề DTP Đợt 8\nDòng thứ hai")
        win.frame_corner_r.setValue(4.0)
        assert abs(float(win._selected_frame["corner_radius_mm"]) - 4.0) < 0.05

        out_hpub = tmp_path / "r8_pub.hpub"
        win.on_save_file(out_hpub)
        loaded = json.loads(hms_office_core.publi_read_hpub_json(str(out_hpub)))
        assert abs(float(loaded["pages"][0]["frames"][0]["corner_radius_mm"]) - 4.0) < 0.05
        svg = hms_office_core.publi_page_svg(json.dumps(loaded), 0)
        assert 'rx="4.00"' in svg
        assert "<text " in svg
        assert "Tiêu đề DTP Đợt 8" in svg
        assert "Dòng thứ hai" in svg
        assert "<tspan " in svg
    finally:
        win.close()


def test_round8_edata_design_rename_drop_column_and_create_index(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "edata")
    win = AxessMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        win._cur_table = "KhachHang"
        win.db.add_column("KhachHang", "GhiChuTam", "TEXT")
        assert any(c["name"] == "GhiChuTam" for c in win.db.table_columns("KhachHang"))

        win.db.rename_column("KhachHang", "GhiChuTam", "PhanHoi")
        col_names = [c["name"] for c in win.db.table_columns("KhachHang")]
        assert "PhanHoi" in col_names and "GhiChuTam" not in col_names

        idx = win.db.create_index("KhachHang", "TenKH")
        assert idx in win.db.list_indexes("KhachHang")

        win.db.drop_column("KhachHang", "PhanHoi")
        assert "PhanHoi" not in [c["name"] for c in win.db.table_columns("KhachHang")]
    finally:
        win.close()


def test_round8_email_categories_sort_and_clear_completed_tasks(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "email")
    win = OutlokMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        m1 = win.store.add_message(folder="Inbox", subject="Báo cáo Alpha", sender="an@hms.local", recipients="me@hms.local", body="Nội dung A")
        m2 = win.store.add_message(folder="Inbox", subject="Chào mừng Beta", sender="binh@hms.local", recipients="me@hms.local", body="Nội dung B")
        win.set_message_category(m1, "Dự án")
        win._refresh_mail()
        assert any("[Dự án]" in win.msg_list.item(i).text() for i in range(win.msg_list.count()))

        # Select categorized message and verify pill badge in reading pane header
        idx_m1 = next(i for i, m in enumerate(win._cur_msgs) if m["id"] == m1)
        win._on_msg_selected(idx_m1)
        assert "Dự án" in win.msg_hdr.text()
        assert hasattr(win, "_rp_print_btn")

        # Sort by Subject A->Z
        si = win.mail_sort_cb.findData("subject")
        win.mail_sort_cb.setCurrentIndex(si)
        subjects = [m["subject"] for m in win._cur_msgs]
        assert subjects.index("Báo cáo Alpha") < subjects.index("Chào mừng Beta")
        _ = m2

        # Clear completed tasks leaves incomplete ones intact
        t1 = win.store.add_task("Việc đã hoàn tất")
        win.store.add_task("Việc đang làm")
        win.store.toggle_task(t1, True)
        cleared = win._clear_completed_tasks()
        assert cleared == 1
        rem_titles = [t["title"] for t in win.store.list_tasks()]
        assert rem_titles == ["Việc đang làm"]
    finally:
        win.close()


def test_round8_enote_page_templates_hyperlink_block_and_move_section(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "enote")
    win = ONoteMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        # Apply built-in Meeting Notes template
        pg = win.apply_page_template("meeting")
        assert pg["title"] == "Biên bản Họp"
        assert any(b.get("table_rows") for b in pg["blocks"])

        # Add hyperlink block and verify .hnote round-trip preserves link_url
        win.add_hyperlink_block("Tài liệu HMS", "https://hms.pro.vn/docs")
        out_hnote = tmp_path / "r8_note.hnote"
        win.on_save_file(out_hnote)
        reloaded = json.loads(hms_office_core.onote_read_hnote_json(str(out_hnote)))
        urls = [
            b.get("link_url")
            for s in reloaded["sections"]
            for p in s["pages"]
            for b in p["blocks"]
            if b.get("link_url")
        ]
        assert "https://hms.pro.vn/docs" in urls

        # Add a second section and move it left to index 0
        win._nb["sections"].append({"id": "sec2", "title": "Mục Dự Án", "color": "#0F6CBD", "pages": [{"id": "p2", "title": "Trang 1", "level": 0, "blocks": [], "ink_strokes": []}]})
        win._refresh_nav()
        assert win.move_section(1, -1) is True
        assert win._nb["sections"][0]["title"] == "Mục Dự Án"
    finally:
        win.close()
