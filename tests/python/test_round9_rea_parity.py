"""Round 9 REA + Office 16 parity regression tests across Hub + all 6 HMS-ESUITE apps."""

from __future__ import annotations

import csv
import json
from pathlib import Path
import zipfile

import pytest
from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QMouseEvent

import hms_office_core
from hms_office import branding
from hms_office.axess.app import AxessMainWindow
from hms_office.common import i18n
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.hub.app import HubMainWindow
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
    data_dir = tmp_path / "suite_r9" / app_key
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


def test_round9_hub_pin_favorite_and_clear_unpinned_recent(qapp, tmp_path: Path, monkeypatch) -> None:
    mru_dir = tmp_path / "mru_store"
    mru_dir.mkdir(parents=True, exist_ok=True)
    monkeypatch.setattr(branding, "suite_data_dir", lambda: mru_dir)

    f1 = tmp_path / "BaoCao_QuanTrong.docx"
    f2 = tmp_path / "Nháp_TamThoi.pptx"
    f1.write_text("a", encoding="utf-8")
    f2.write_text("b", encoding="utf-8")
    branding.record_suite_recent_file("edoc", f1, f1.name)
    branding.record_suite_recent_file("eshow", f2, f2.name)

    rp = _isolated_paths(tmp_path, "esuite")
    win = HubMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        assert win.suite_recent.count() == 2
        # Pin older item f1 -> must jump to index 0 with 📌 badge
        assert win.toggle_pin_recent(str(f1.resolve())) is True
        assert win.suite_recent.item(0).text().startswith("📌 ")
        assert f1.name in win.suite_recent.item(0).text()

        # Clear unpinned removes f2 while preserving pinned f1
        removed = win.clear_recent_files(keep_pinned=True)
        assert removed == 1
        assert win.suite_recent.count() == 1
        assert f1.name in win.suite_recent.item(0).text()
    finally:
        win.close()


def test_round9_edoc_footnotes_panel_and_paragraph_shading_roundtrip(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "edoc")
    win = WerdMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        win.editor.setPlainText("Đoạn văn nổi bật có tô nền và chú thích.")
        win.apply_paragraph_shading("#EFF6FF")
        win.add_footnote("Nguồn đối chứng Word 16 Đợt 9")
        assert win.footnotes_list.count() == 1
        assert "Nguồn đối chứng Word 16 Đợt 9" in win.footnotes_list.item(0).text()

        out_docx = tmp_path / "r9_shd_fn.docx"
        win.on_save_file(out_docx)
        with zipfile.ZipFile(out_docx, "r") as zf:
            dxml = zf.read("word/document.xml").decode("utf-8")
            fnxml = zf.read("word/footnotes.xml").decode("utf-8")
        assert '<w:shd w:val="clear" w:color="auto" w:fill="eff6ff"/>' in dxml.lower()
        assert "Nguồn đối chứng Word 16 Đợt 9" in fnxml

        win2 = WerdMainWindow(runtime_paths=rp)
        _silent_show(win2)
        try:
            win2.on_load_file(out_docx)
            assert win2.footnotes_list.count() == 1
            assert "Nguồn đối chứng Word 16 Đợt 9" in win2.footnotes_list.item(0).text()
            blk0_bg = win2.editor.document().begin().blockFormat().background().color().name().lower()
            assert blk0_bg == "#eff6ff"
            assert win2.delete_footnote(0) is True
            assert win2.footnotes_list.count() == 0
        finally:
            win2.close()
    finally:
        win.close()


def test_round9_eshow_gradient_bg_and_clickable_shape_hyperlink(qapp, tmp_path: Path, monkeypatch) -> None:
    rp = _isolated_paths(tmp_path, "eshow")
    win = PPointMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        win.set_slide_gradient("#F8F2FD", "#F0E8E2")
        win._add_shape("roundRect")
        assert win._selected_el is not None
        assert win.set_shape_hyperlink("https://hms.pro.vn/") is True
        assert "https://hms.pro.vn/" in win.prop_link_lbl.text()

        # Verify SlideShowWindow detects click on hyperlinked shape and opens URL instead of advancing
        opened: list[str] = []
        from hms_office.ppoint import canvas as ppt_canvas

        monkeypatch.setattr(ppt_canvas.QDesktopServices, "openUrl", lambda u: (opened.append(u.toString()), True)[1])
        win._on_command("ppt.new_slide")
        ss = SlideShowWindow(win._deck, start_index=0)
        ss.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
        ss.resize(960, 540)
        ss.show()
        try:
            el = win._deck["slides"][0]["elements"][-1]
            cx = float(el["x_pt"]) + float(el["w_pt"]) * 0.5
            cy = float(el["y_pt"]) + float(el["h_pt"]) * 0.5
            ev = QMouseEvent(
                QMouseEvent.Type.MouseButtonPress,
                QPointF(cx, cy),
                QPointF(cx, cy),
                Qt.MouseButton.LeftButton,
                Qt.MouseButton.LeftButton,
                Qt.KeyboardModifier.NoModifier,
            )
            ss.mousePressEvent(ev)
            assert ss._idx == 0
            assert opened == ["https://hms.pro.vn/"]
        finally:
            ss.close()

        out_pptx = tmp_path / "r9_grad_link.pptx"
        win.on_save_file(out_pptx)
        with zipfile.ZipFile(out_pptx, "r") as zf:
            sxml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            srels = zf.read("ppt/slides/_rels/slide1.xml.rels").decode("utf-8")
        assert "<a:gradFill " in sxml
        assert "<a:hlinkClick " in sxml
        assert 'Target="https://hms.pro.vn/"' in srels

        win2 = PPointMainWindow(runtime_paths=rp)
        _silent_show(win2)
        try:
            win2.on_load_file(out_pptx)
            s0 = win2._deck["slides"][0]
            assert s0["bg_color"].upper() == "#F8F2FD"
            assert s0["bg_gradient_end"].upper() == "#F0E8E2"
            assert any(e.get("hyperlink") == "https://hms.pro.vn/" for e in s0["elements"])
        finally:
            win2.close()
    finally:
        win.close()


def test_round9_eprint_opacity_shadow_align_and_svg_linked_overflow(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "eprint")
    win = PubliMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        win._on_command("pub.add_text")
        f1 = win._selected_frame
        assert f1 is not None
        f1["w_mm"] = 30.0
        f1["h_mm"] = 10.0
        f1["text"] = "Doan van ban rat dai de tran sang khung thu hai R9OverflowMarker"
        win.frame_opacity.setValue(80)
        win.frame_shadow.setChecked(True)
        win._apply_frame_align("center")
        assert f1["align"] == "center"
        assert abs(float(f1["opacity"]) - 0.80) < 0.02
        assert bool(f1["shadow"]) is True

        win._on_command("pub.align_left_page")
        assert abs(float(f1["x_mm"]) - float(win._pub_doc["margin_mm"])) < 0.1

        # Add linked second text frame to verify Rust SVG export carries overflow text
        win._on_command("pub.add_text")
        f2 = win._selected_frame
        assert f2 is not None
        f2["text"] = ""
        f1["linked_next_id"] = f2["id"]

        out_hpub = tmp_path / "r9_fx_flow.hpub"
        win.on_save_file(out_hpub)
        loaded = json.loads(hms_office_core.publi_read_hpub_json(str(out_hpub)))
        svg = hms_office_core.publi_page_svg(json.dumps(loaded), 0)
        assert 'opacity="0.80"' in svg
        assert "hmsDropShadow" in svg
        assert "R9OverflowMarker" in svg
    finally:
        win.close()


def test_round9_edata_numeric_import_inference_and_drop_index(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "edata")
    win = AxessMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        csv_file = tmp_path / "DoanhSo.csv"
        with csv_file.open("w", encoding="utf-8-sig", newline="") as fh:
            w = csv.writer(fh)
            w.writerow(["MaSP", "SoLuong", "DonGia", "SoDienThoai"])
            w.writerow(["SP01", "10", "125000.5", "0909111222"])
            w.writerow(["SP02", "25", "200000.0", "0912333444"])
        cnt = win.db.import_xlsx_or_csv(csv_file, "DoanhSo")
        assert cnt == 2

        col_types = {c["name"]: c["type"].upper() for c in win.db.table_columns("DoanhSo")}
        assert col_types["SoLuong"] == "INTEGER"
        assert col_types["DonGia"] == "REAL"
        assert col_types["SoDienThoai"] == "TEXT"

        _cols, sum_rows = win.db.execute_sql("SELECT SUM(SoLuong), SUM(DonGia), MIN(SoDienThoai) FROM DoanhSo")
        assert sum_rows[0][0] == 35
        assert abs(float(sum_rows[0][1]) - 325000.5) < 0.01
        assert sum_rows[0][2] == "0909111222"

        # Design view active index display + drop_index
        win._cur_table = "DoanhSo"
        idx = win.db.create_index("DoanhSo", "MaSP")
        win._open_design_view()
        assert idx in win.design_indexes_lbl.text()
        assert win.db.drop_index(idx) is True
        win._refresh_design_indexes_label()
        assert idx not in win.design_indexes_lbl.text()
    finally:
        win.close()


def test_round9_email_delete_rule_and_export_contacts_csv(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "email")
    win = OutlokMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        win.store.add_rule("Luật Hóa đơn", "subject", "Hóa đơn", "Quan trọng", mark_flagged=True)
        rules = win.store.list_rules()
        assert len(rules) == 1
        assert win.store.delete_rule(int(rules[0]["id"])) is True
        assert win.store.list_rules() == []

        win.store.add_contact("Nguyễn Văn A", "a@hms.pro.vn", "0909888777", "HMS Corp", "Kỹ sư")
        out_csv = tmp_path / "DanhBa_R9.csv"
        exported = win.export_contacts_csv(out_csv)
        assert exported == 1
        content = out_csv.read_text(encoding="utf-8-sig")
        assert "Nguyễn Văn A" in content
        assert "a@hms.pro.vn" in content
        assert "0909888777" in content
    finally:
        win.close()


def test_round9_enote_block_bg_color_duplicate_and_page_stats(qapp, tmp_path: Path) -> None:
    rp = _isolated_paths(tmp_path, "enote")
    win = ONoteMainWindow(runtime_paths=rp)
    _silent_show(win)
    try:
        pg = win._cur_page()
        blk0 = pg["blocks"][0]
        win.canvas._cycle_block_bg_color(blk0)
        assert blk0.get("bg_color") == "#FEF9C3"
        win.canvas._duplicate_block(blk0)
        assert len(pg["blocks"]) == 2
        assert pg["blocks"][1]["id"] != blk0["id"]
        assert pg["blocks"][1]["bg_color"] == "#FEF9C3"

        stats = win.get_page_stats()
        assert stats["blocks"] == 2
        assert stats["words"] >= 10
        assert stats["todo_total"] == 2

        out_hnote = tmp_path / "r9_note.hnote"
        win.on_save_file(out_hnote)
        reloaded = json.loads(hms_office_core.onote_read_hnote_json(str(out_hnote)))
        assert reloaded["sections"][0]["pages"][0]["blocks"][0]["bg_color"] == "#FEF9C3"
    finally:
        win.close()
