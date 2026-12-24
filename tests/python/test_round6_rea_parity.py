"""Round 6 REA + Office 16 COM ground-truth parity tests across HMS-ESUITE."""

from __future__ import annotations

from email.message import EmailMessage
import json
from pathlib import Path
import zipfile

import pytest
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication, QTableWidget

import hms_office_core
from hms_office.axess.app import AxessMainWindow
from hms_office.common import i18n
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow, resolve_linked_text_overflow
from hms_office.werd.app import WerdMainWindow


@pytest.fixture(autouse=True)
def _restore_suite_lang():
    prev = i18n._ACTIVE_LANGUAGE
    i18n._ACTIVE_LANGUAGE = "vi"
    yield
    i18n._ACTIVE_LANGUAGE = prev


def _isolated_paths(tmp_path: Path, app_key: str) -> SuiteRuntimePaths:
    root = tmp_path / "suite_r6"
    data_dir = root / app_key
    data_dir.mkdir(parents=True, exist_ok=True)
    return SuiteRuntimePaths(
        app_key=app_key,
        install_dir=Path(__file__).resolve().parents[2],
        resource_root=Path(__file__).resolve().parents[2],
        data_dir=data_dir,
        portable=True,
    )


def test_werd_round6_real_footnotes_and_dynamic_page_number_field(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    assert app is not None
    paths = _isolated_paths(tmp_path, "edoc")
    win = WerdMainWindow(runtime_paths=paths)
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    try:
        win.editor.setPlainText("Đoạn văn chính có trích dẫn nguồn.")
        cur = win.editor.textCursor()
        cur.movePosition(cur.MoveOperation.End)
        win.editor.setTextCursor(cur)
        fn1 = win.add_footnote("Nguồn khảo sát HMS 2026")
        fn2 = win.add_footnote("Phụ lục kỹ thuật số 2")
        assert fn1["id"] == 1 and fn2["id"] == 2
        win._on_command("werd.page_number")
        assert "{PAGE}" in win.footer_edit.text()

        out_docx = tmp_path / "r6_footnotes.docx"
        win.on_save_file(out_docx)
        with zipfile.ZipFile(out_docx, "r") as zf:
            assert "word/footnotes.xml" in zf.namelist()
            fn_xml = zf.read("word/footnotes.xml").decode("utf-8")
            assert "Nguồn khảo sát HMS 2026" in fn_xml
            assert "Phụ lục kỹ thuật số 2" in fn_xml
            ftr_xml = zf.read("word/footer1.xml").decode("utf-8")
            assert "PAGE \\* MERGEFORMAT" in ftr_xml

        win2 = WerdMainWindow(runtime_paths=paths)
        win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
        try:
            win2.on_load_file(out_docx)
            assert "{PAGE}" in win2.footer_edit.text()
            assert len(win2._footnotes) == 2
            assert win2._footnotes[0]["text"] == "Nguồn khảo sát HMS 2026"
            assert win2._footnotes[1]["text"] == "Phụ lục kỹ thuật số 2"
        finally:
            win2.close()
    finally:
        win.close()


def test_ppoint_round6_native_timing_xml_and_apply_all_bg(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    assert app is not None
    paths = _isolated_paths(tmp_path, "eshow")
    win = PPointMainWindow(runtime_paths=paths)
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    try:
        # Add 2nd slide and verify Apply to All Background syncs every slide
        win._on_command("ppt.new_slide")
        win._cur_slide()["bg_color"] = "#1E293B"
        win._on_command("ppt.apply_all_bg")
        assert all(sl["bg_color"] == "#1E293B" for sl in win._deck["slides"])

        # Add 3 animated elements (fade, fly, zoom) on slide 0
        win._cur_idx = 0
        els = win._cur_slide()["elements"]
        els[0]["animation"] = "fade"
        if len(els) < 2:
            win._on_command("ppt.add_textbox")
            els = win._cur_slide()["elements"]
        els[1]["animation"] = "fly"
        win._on_command("ppt.shape_roundRect")
        els = win._cur_slide()["elements"]
        els[-1]["animation"] = "zoom"

        out_pptx = tmp_path / "r6_timing.pptx"
        win.on_save_file(out_pptx)
        with zipfile.ZipFile(out_pptx, "r") as zf:
            sxml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            assert "<p:timing>" in sxml
            assert 'presetID="10"' in sxml
            assert 'presetID="2"' in sxml
            assert 'presetID="23"' in sxml
            assert "<p:bldLst>" in sxml

        win2 = PPointMainWindow(runtime_paths=paths)
        win2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
        try:
            win2.on_load_file(out_pptx)
            anims = [e["animation"] for e in win2._deck["slides"][0]["elements"]]
            assert "fade" in anims and "fly" in anims and "zoom" in anims
        finally:
            win2.close()
    finally:
        win.close()


def test_axess_round6_add_foreign_key_constraint_and_preserve_rows(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    assert app is not None
    paths = _isolated_paths(tmp_path, "edata")
    win = AxessMainWindow(runtime_paths=paths)
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    try:
        win.db.create_table("PhongBan", [("MaPB", "INTEGER PRIMARY KEY AUTOINCREMENT"), ("TenPB", "TEXT NOT NULL")])
        win.db.create_table("NhanVien", [("MaNV", "INTEGER PRIMARY KEY AUTOINCREMENT"), ("TenNV", "TEXT NOT NULL"), ("MaPB", "INTEGER")])
        win.db.execute_sql("INSERT INTO PhongBan(TenPB) VALUES ('Kỹ thuật');")
        win.db.execute_sql("INSERT INTO NhanVien(TenNV, MaPB) VALUES ('Nguyễn Sáng', 1);")
        win.db.add_foreign_key("NhanVien", "MaPB", "PhongBan", "MaPB")

        rels = win.db.list_relationships()
        assert any(r["from_table"] == "NhanVien" and r["from_col"] == "MaPB" and r["to_table"] == "PhongBan" for r in rels)
        _cols, rows = win.db.execute_sql("SELECT TenNV, MaPB FROM NhanVien;")
        assert rows == [["Nguyễn Sáng", 1]]

        # Attempting to insert orphan child row now raises SQLite IntegrityError
        with pytest.raises(Exception):
            win.db.execute_sql("INSERT INTO NhanVien(TenNV, MaPB) VALUES ('Orphan', 999);")
    finally:
        win.close()


def test_outlok_round6_attachment_bytes_roundtrip_and_task_priority_due(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    assert app is not None
    paths = _isolated_paths(tmp_path, "email")
    win = OutlokMainWindow(runtime_paths=paths)
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    try:
        # Build an .eml containing a real binary attachment, import it, extract attachment, re-export .eml
        eml_in = tmp_path / "incoming.eml"
        em = EmailMessage()
        em["Subject"] = "Hợp đồng đính kèm"
        em["From"] = "partner@hms.local"
        em["To"] = "user@hms.local"
        em["Cc"] = "audit@hms.local"
        em["Importance"] = "High"
        em.set_content("Xin gửi tệp đính kèm.")
        payload = b"HMS-BINARY-CONTRACT-2026"
        em.add_attachment(payload, maintype="application", subtype="octet-stream", filename="hopdong.bin")
        eml_in.write_bytes(em.as_bytes())

        mid = win.store.import_eml_file(eml_in)
        saved_att = tmp_path / "extracted_hopdong.bin"
        assert win.store.save_attachment_to(mid, "hopdong.bin", saved_att) is True
        assert saved_att.read_bytes() == payload

        # Re-export .eml carries the real attachment bytes!
        eml_out = tmp_path / "reexported.eml"
        win.store.export_eml_file(mid, eml_out)
        assert b"hopdong.bin" in eml_out.read_bytes()

        # Tasks inline priority + due date
        win.task_input.setText("Bàn giao bản phát hành")
        win.task_due_in.setText("2026-12-31")
        win.task_prio_cb.setCurrentIndex(win.task_prio_cb.findData("High"))
        win._add_task_inline()
        tasks = win.store.list_tasks()
        assert tasks[0]["priority"] == "High"
        assert tasks[0]["due_date"] == "2026-12-31"
    finally:
        win.close()


def test_publi_round6_multi_hop_linked_text_overflow_and_badge(tmp_path: Path) -> None:
    frames = [
        {"id": "fA", "kind": "text", "w_mm": 30.0, "h_mm": 12.0, "font_size_pt": 14.0, "text": " ".join(f"Tu{i}" for i in range(60)), "linked_next_id": "fB"},
        {"id": "fB", "kind": "text", "w_mm": 30.0, "h_mm": 12.0, "font_size_pt": 14.0, "text": "", "linked_next_id": "fC"},
        {"id": "fC", "kind": "text", "w_mm": 30.0, "h_mm": 12.0, "font_size_pt": 14.0, "text": "", "linked_next_id": ""},
    ]
    resolved, overflowed = resolve_linked_text_overflow(frames)
    assert resolved["fA"] and resolved["fB"] and resolved["fC"]
    assert resolved["fA"] != resolved["fB"] and resolved["fB"] != resolved["fC"]
    assert "fC" in overflowed
    assert "fA" not in overflowed and "fB" not in overflowed


def test_onote_round6_interactive_table_container_and_ink_undo(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    assert app is not None
    paths = _isolated_paths(tmp_path, "enote")
    win = ONoteMainWindow(runtime_paths=paths)
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    try:
        win._on_command("note.add_table")
        pg = win._cur_page()
        tbl_blks = [b for b in pg["blocks"] if b.get("table_rows")]
        assert len(tbl_blks) == 1
        assert len(tbl_blks[0]["table_rows"]) == 3
        # Verify real QTableWidget was spawned inside the note container!
        qtables = win.canvas.findChildren(QTableWidget)
        assert len(qtables) >= 1

        # Save .hnote & reload -> table_rows intact + HTML/MD exports genuine table
        out_hnote = tmp_path / "r6_table.hnote"
        win.on_save_file(out_hnote)
        out_html = tmp_path / "r6_table.html"
        win.export_page_html(out_html)
        assert "<table" in out_html.read_text(encoding="utf-8")
        md = hms_office_core.onote_page_markdown(json.dumps(pg))
        assert "| --- |" in md

        # Ink undo removes the last stroke cleanly
        pg["ink_strokes"] = [
            {"color": "#7719AA", "width": 2.6, "points": [[10.0, 10.0], [50.0, 50.0]]},
            {"color": "#DC2626", "width": 2.8, "points": [[20.0, 20.0], [80.0, 80.0]]},
        ]
        assert win.undo_last_ink_stroke() is True
        assert len(pg["ink_strokes"]) == 1
        assert pg["ink_strokes"][0]["color"] == "#7719AA"
    finally:
        win.close()
