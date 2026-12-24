"""Round 5 REA + target-mcp-kit v3.1.0 Office 16 parity & zero-data-loss tests."""

from __future__ import annotations

import json
from pathlib import Path
import xml.etree.ElementTree as ET
import zipfile

import pytest
from PySide6.QtCore import QMimeData, QPoint, QPointF, Qt, QUrl
from PySide6.QtGui import QColor, QDragEnterEvent, QDropEvent, QTextBlockFormat, QTextCharFormat
from PySide6.QtWidgets import QApplication

import hms_office_core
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


def _isolated_paths(tmp_path: Path, app_key: str = "edoc") -> SuiteRuntimePaths:
    root = tmp_path / "suite_data"
    data_dir = root / app_key
    data_dir.mkdir(parents=True, exist_ok=True)
    return SuiteRuntimePaths(
        app_key=app_key,
        install_dir=Path(__file__).resolve().parents[2],
        resource_root=Path(__file__).resolve().parents[2],
        data_dir=data_dir,
        portable=True,
    )


def test_werd_round5_ooxml_full_fidelity_and_hyperlink_bridge(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    assert app is not None
    paths = _isolated_paths(tmp_path)
    win = WerdMainWindow(runtime_paths=paths)
    try:
        # Insert formatted paragraph with indent, line spacing 1.5x, and external hyperlink
        cur = win.editor.textCursor()
        bf = QTextBlockFormat(cur.blockFormat())
        bf.setIndent(2)
        bf.setLineHeight(150.0, 1)
        cur.setBlockFormat(bf)
        cur.insertText("Tài liệu tham khảo: ")
        hl_fmt = QTextCharFormat()
        hl_fmt.setAnchor(True)
        hl_fmt.setAnchorHref("https://hms.pro.vn/docs/round5")
        hl_fmt.setForeground(QColor("#0F6CBD"))
        hl_fmt.setFontUnderline(True)
        cur.insertText("HMS Docs", hl_fmt)
        win.editor.setTextCursor(cur)

        # Page color & watermark
        win._on_command("werd.page_cream")
        win._on_command("werd.watermark")  # cycles to first watermark ("BẢN NHÁP")
        assert win._page_tint == "#FEF9EE"
        assert win.paper_frame.watermark_text != ""

        out_docx = tmp_path / "round5_full.docx"
        win.on_save_file(out_docx)
        assert out_docx.is_file()

        # Verify Office 16 standard OOXML metadata & external hyperlink relationship
        with zipfile.ZipFile(out_docx, "r") as zf:
            names = set(zf.namelist())
            assert "docProps/core.xml" in names
            assert "docProps/app.xml" in names
            assert "word/settings.xml" in names
            assert "docProps/custom.xml" in names
            settings_xml = zf.read("word/settings.xml").decode("utf-8")
            assert "displayBackgroundShape" in settings_xml
            rels_xml = zf.read("word/_rels/document.xml.rels").decode("utf-8")
            assert 'Target="https://hms.pro.vn/docs/round5"' in rels_xml
            assert 'TargetMode="External"' in rels_xml
            app_root = ET.fromstring(zf.read("docProps/app.xml"))
            app_tags = {el.tag.split("}")[-1]: (el.text or "").strip() for el in app_root}
            assert app_tags.get("AppVersion") == "16.0000"

        # Reload into a fresh WerdMainWindow and assert ZERO data loss!
        win2 = WerdMainWindow(runtime_paths=paths)
        try:
            win2.on_load_file(out_docx)
            assert win2._page_tint.upper() == "#FEF9EE"
            assert win2.paper_frame.watermark_text == win.paper_frame.watermark_text
            blk = win2.editor.document().begin()
            assert blk.blockFormat().indent() == 2
            assert int(round(blk.blockFormat().lineHeight())) == 150
            found_href = ""
            fit = blk.begin()
            while not fit.atEnd():
                frag = fit.fragment()
                if frag.isValid() and frag.charFormat().isAnchor():
                    found_href = frag.charFormat().anchorHref()
                fit += 1
            assert found_href == "https://hms.pro.vn/docs/round5"
        finally:
            win2.close()
    finally:
        win.close()


def test_ppoint_round5_rotation_animation_ooxml_and_slideshow(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    assert app is not None
    paths = _isolated_paths(tmp_path, "eshow")
    win = PPointMainWindow(runtime_paths=paths)
    try:
        el = win._cur_slide()["elements"][0]
        win._on_el_selected(el)
        win.prop_rot.setValue(30)
        win.prop_anim_combo.setCurrentIndex(win.prop_anim_combo.findData("fly"))
        assert el["rotation_deg"] == 30.0
        assert el["animation"] == "fly"

        out_pptx = tmp_path / "round5_anim_rot.pptx"
        win.on_save_file(out_pptx)

        with zipfile.ZipFile(out_pptx, "r") as zf:
            names = set(zf.namelist())
            assert "docProps/core.xml" in names
            assert "docProps/app.xml" in names
            slide_xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            assert 'rot="1800000"' in slide_xml
            # The effect is in the timing part; the alternative text stays free for the user
            assert "<p:timing" in slide_xml and 'presetID="2"' in slide_xml
            assert "hms:anim" not in slide_xml

        # Reload and verify zero data loss
        win2 = PPointMainWindow(runtime_paths=paths)
        try:
            win2.on_load_file(out_pptx)
            reloaded_el = win2._cur_slide()["elements"][0]
            assert reloaded_el["animation"] == "fly"
            assert abs(float(reloaded_el["rotation_deg"]) - 30.0) < 0.1
            win2._on_el_selected(reloaded_el)
            assert win2.prop_rot.value() == 30
        finally:
            win2.close()

        # Verify SlideShowWindow live entrance animation ticks cleanly without crashing
        ss = SlideShowWindow(win._deck, start_index=0)
        try:
            assert ss._anim_progress < 1.0
            states = ss._current_anim_states(win._deck["slides"][0])
            assert states is not None and str(el["id"]) in states
            while ss._anim_progress < 1.0:
                ss._tick_animations()
            assert ss._anim_progress >= 1.0
            assert not ss._anim_timer.isActive()
        finally:
            ss.close()
    finally:
        win.close()


def test_publi_round5_hpub_zero_data_loss_and_margin_bleed(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    assert app is not None
    paths = _isolated_paths(tmp_path, "eprint")
    win = PubliMainWindow(runtime_paths=paths)
    try:
        win._on_command("pub.add_text")
        fr = win._selected_frame
        assert fr is not None
        win.frame_italic.setChecked(True)
        win._apply_frame_align("center")
        win.frame_rot.setValue(25)
        win.doc_margin_spin.setValue(15.0)
        win.doc_bleed_spin.setValue(4.5)
        win._on_command("pub.add_line")

        out_hpub = tmp_path / "round5_pub.hpub"
        win.on_save_file(out_hpub)

        win2 = PubliMainWindow(runtime_paths=paths)
        try:
            win2.on_load_file(out_hpub)
            assert abs(float(win2._pub_doc["margin_mm"]) - 15.0) < 0.05
            assert abs(float(win2._pub_doc["bleed_mm"]) - 4.5) < 0.05
            assert abs(win2.doc_margin_spin.value() - 15.0) < 0.05
            assert abs(win2.doc_bleed_spin.value() - 4.5) < 0.05
            txt_frs = [f for f in win2._pub_doc["pages"][0]["frames"] if f.get("italic")]
            assert len(txt_frs) == 1
            assert txt_frs[0]["align"] == "center"
            assert abs(float(txt_frs[0]["rotation_deg"]) - 25.0) < 0.05
            svg = hms_office_core.publi_page_svg(json.dumps(win2._pub_doc), 0)
            assert "rotate(25" in svg
            assert "<line" in svg
        finally:
            win2.close()
    finally:
        win.close()


def test_hub_round5_drag_drop_routing_and_accent_folded_recent_search(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    app = QApplication.instance() or QApplication([])
    assert app is not None
    paths = _isolated_paths(tmp_path, "esuite")
    launched: list[tuple[str, str | None]] = []

    win = HubMainWindow(runtime_paths=paths)
    try:
        monkeypatch.setattr(win, "launch_app", lambda k, fp=None: launched.append((k, fp)) or None)
        # Seed synthetic recent list items and test accent-folded filtering
        from PySide6.QtWidgets import QListWidgetItem

        win.suite_recent.clear()
        it1 = QListWidgetItem("[EDOC]  Báo cáo tường lửa.docx   —   C:/docs/bao_cao.docx")
        it2 = QListWidgetItem("[ECELL]  BangLuong2026.xlsx   —   C:/docs/luong.xlsx")
        win.suite_recent.addItem(it1)
        win.suite_recent.addItem(it2)

        win.search_edit.setText("tuong lua")
        assert not it1.isHidden()
        assert it2.isHidden()

        win.search_edit.setText("")
        assert not it1.isHidden() and not it2.isHidden()

        # Test Drag-and-Drop routing for a .docx file onto Hub
        sample_docx = tmp_path / "dropped_report.docx"
        sample_docx.write_bytes(b"PK\x03\x04")
        mime = QMimeData()
        mime.setUrls([QUrl.fromLocalFile(str(sample_docx))])
        enter_ev = QDragEnterEvent(QPoint(20, 20), Qt.DropAction.CopyAction, mime, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
        win.dragEnterEvent(enter_ev)
        assert enter_ev.isAccepted()
        drop_ev = QDropEvent(QPointF(20, 20), Qt.DropAction.CopyAction, mime, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
        win.dropEvent(drop_ev)
        assert drop_ev.isAccepted()
        assert launched == [("edoc", str(sample_docx))]
    finally:
        win.close()


def test_email_round5_draft_update_in_place_and_fts5_sync(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    assert app is not None
    paths = _isolated_paths(tmp_path, "email")
    win = OutlokMainWindow(runtime_paths=paths)
    try:
        draft_id = win.store.add_message(
            folder="Drafts",
            subject="Bản nháp cũ",
            sender="me@hms.local",
            recipients="boss@hms.local",
            cc="team@hms.local",
            importance="High",
            body="Nội dung ban đầu",
            attachments=["spec.pdf"],
        )
        # Update draft in place -> verify no duplicate AND FTS5 sees new subject/body
        win.store.update_message(
            draft_id,
            folder="Drafts",
            subject="Bản nháp đã sửa",
            sender="me@hms.local",
            recipients="boss@hms.local",
            cc="team@hms.local",
            importance="High",
            body="Nội dung cập nhật Round5Token",
            attachments=["spec.pdf", "chart.png"],
        )
        drafts = win.store.list_messages("Drafts")
        assert len(drafts) == 1
        assert drafts[0]["subject"] == "Bản nháp đã sửa"
        hits = win.store.list_messages("Drafts", "Round5Token")
        assert len(hits) == 1 and hits[0]["id"] == draft_id

        # Move/send draft in place to Sent -> Drafts becomes empty, Sent has updated message
        win.store.update_message(
            draft_id,
            folder="Sent",
            subject="Bản nháp đã gửi",
            sender="me@hms.local",
            recipients="boss@hms.local",
            cc="team@hms.local",
            importance="High",
            body="Đã gửi thành công",
            attachments=["spec.pdf"],
        )
        assert len(win.store.list_messages("Drafts")) == 0
        sent = win.store.list_messages("Sent")
        assert len(sent) == 1 and sent[0]["subject"] == "Bản nháp đã gửi"

        # Export .eml preserves CC & Importance
        eml_path = tmp_path / "exported.eml"
        win.store.export_eml_file(draft_id, eml_path)
        eml_txt = eml_path.read_text(encoding="utf-8", errors="replace")
        assert "Cc: team@hms.local" in eml_txt
        assert "Importance: High" in eml_txt
    finally:
        win.close()


def test_axess_round5_sql_export_and_delete_saved_query(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    assert app is not None
    paths = _isolated_paths(tmp_path, "edata")
    win = AxessMainWindow(runtime_paths=paths)
    try:
        win.sql_edit.setPlainText("SELECT * FROM KhachHang;")
        win._exec_sql_box()
        assert len(win._last_sql_cols) >= 2
        assert len(win._last_sql_rows) >= 1

        out_xlsx = tmp_path / "sql_out.xlsx"
        out_csv = tmp_path / "sql_out.csv"
        n_xlsx = win.export_sql_results(out_xlsx)
        n_csv = win.export_sql_results(out_csv)
        assert n_xlsx == len(win._last_sql_rows) and out_xlsx.is_file()
        assert n_csv == len(win._last_sql_rows) and out_csv.is_file()

        win.db.save_query("TempQueryR5", "SELECT 1 AS OK;")
        win._refresh_objects()
        assert any(q["name"] == "TempQueryR5" for q in win.db.list_saved("queries"))
        assert win.db.delete_saved_query("TempQueryR5") is True
        win._refresh_objects()
        assert all(q["name"] != "TempQueryR5" for q in win.db.list_saved("queries"))
    finally:
        win.close()


def test_onote_round5_move_page_to_section_and_accent_folded_search(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    assert app is not None
    paths = _isolated_paths(tmp_path, "enote")
    win = ONoteMainWindow(runtime_paths=paths)
    try:
        # Ensure at least 2 sections exist
        win._nb["sections"].append({"id": "sec_dst", "title": "Lưu trữ", "color": "#0F6CBD", "pages": []})
        src_pg = win._cur_page()
        src_pg["title"] = "Kế hoạch tường lửa"
        src_pg["blocks"].append({"id": "b_r5", "x": 40.0, "y": 40.0, "w": 320.0, "title": "Mục tiêu", "body": "Cấu hình bảo mật", "tag": "todo"})
        win._refresh_nav()

        # Accent-folded parallel Rust search finds accented Vietnamese page!
        hits = json.loads(hms_office_core.onote_search_json(json.dumps(win._nb), "tuong lua"))
        assert len(hits) >= 1
        assert hits[0]["page_title"] == "Kế hoạch tường lửa"

        # Move page to section 1 ("Lưu trữ")
        target_idx = len(win._nb["sections"]) - 1
        assert win.move_page_to_section(target_idx) is True
        assert win._sec_idx == target_idx
        assert win._cur_page()["title"] == "Kế hoạch tường lửa"
        # Source section still has at least 1 valid page (never left empty)
        assert len(win._nb["sections"][0]["pages"]) >= 1
    finally:
        win.close()
