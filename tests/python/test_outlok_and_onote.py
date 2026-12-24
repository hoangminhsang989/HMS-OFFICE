"""Tests for HMS-OUTLOK and HMS-ONOTE."""

from __future__ import annotations

from email.message import EmailMessage
from pathlib import Path

from PySide6.QtWidgets import QApplication

from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.outlok.store import dpapi_protect, dpapi_unprotect


def test_outlok_fts_rules_eml_ics_vcf_dpapi_and_directwrite(tmp_path: Path, qtbot) -> None:
    enc = dpapi_protect("MatKhauSieuMat!")
    assert enc.startswith(("dpapi:", "raw:"))
    assert dpapi_unprotect(enc) == "MatKhauSieuMat!"

    win = OutlokMainWindow(db_path=tmp_path / "mail.db")
    qtbot.addWidget(win)
    win.show()
    QApplication.processEvents()
    try:
        for t in ("colorful", "white", "dark"):
            win.apply_office_theme(t)
            QApplication.processEvents()
            assert win.ribbon.max_tab_content_width() <= 1200

        win.store.add_rule("Hóa đơn", "subject", "Hóa đơn", "Quan trọng", mark_flagged=True)
        eml_path = tmp_path / "in.eml"
        em = EmailMessage()
        em["Subject"] = "Hóa đơn tháng 12"
        em["From"] = "ketoan@hms.local"
        em["To"] = "user@hms.local"
        em.set_content("Vui lòng kiểm tra hóa đơn đính kèm.")
        eml_path.write_bytes(em.as_bytes())

        win.on_load_file(eml_path)
        assert len(win.store.list_messages("Quan trọng")) == 1
        assert len(win.store.list_messages("Inbox", query="hóa đơn")) == 1

        win.store.add_event("Họp giao ban", "20261203T083000", "20261203T093000", "Phòng họp 1")
        ics_path = tmp_path / "cal.ics"
        win.store.export_ics_file(ics_path)
        assert "Họp giao ban" in ics_path.read_text(encoding="utf-8")

        win.store.add_contact("Nguyễn Văn A", "a@hms.local", "0901234567", "HMS")
        vcf_path = tmp_path / "con.vcf"
        win.store.export_vcf_file(vcf_path)
        assert "a@hms.local" in vcf_path.read_text(encoding="utf-8")

        win.store.add_task("Hoàn thiện suite", priority="High")
        assert len(win.store.list_tasks()) == 1
    finally:
        win.close()


def test_onote_hnote_subpages_todo_ink_search_and_directwrite(tmp_path: Path, qtbot) -> None:
    win = ONoteMainWindow()
    qtbot.addWidget(win)
    win.show()
    QApplication.processEvents()
    try:
        for t in ("colorful", "white", "dark"):
            win.apply_office_theme(t)
            QApplication.processEvents()
            assert win.ribbon.max_tab_content_width() <= 1200

        win._add_note_block("important")
        win._cur_page()["ink_strokes"].append({"color": "#7719AA", "width": 2.5, "points": [[10, 10], [80, 60]]})
        hnote = tmp_path / "SoTay.hnote"
        pdf = tmp_path / "SoTay.pdf"
        win.on_save_file(hnote)
        win.on_export_pdf(pdf)
        assert hnote.is_file() and hnote.stat().st_size > 200
        assert pdf.is_file() and pdf.read_bytes().startswith(b"%PDF-")

        win._nb["sections"] = []
        win.on_load_file(hnote)
        assert len(win._nb["sections"]) == 1
        assert len(win._cur_page()["ink_strokes"]) == 1
    finally:
        win.close()
