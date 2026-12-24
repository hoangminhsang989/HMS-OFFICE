"""Tests for HMS-PPOINT (.pptx/.pdf/DirectWrite/Slides/PowerPoint COM parity)."""

from __future__ import annotations

from pathlib import Path
import time

from PySide6.QtWidgets import QApplication
import pytest

from hms_office.ppoint.app import PPointMainWindow


def test_ppoint_pptx_pdf_themes_and_directwrite(tmp_path: Path, qtbot) -> None:
    win = PPointMainWindow()
    qtbot.addWidget(win)
    win.show()
    QApplication.processEvents()
    try:
        for t in ("colorful", "white", "dark"):
            win.apply_office_theme(t)
            QApplication.processEvents()
            assert win.ribbon.max_tab_content_width() <= 1200

        win.on_new_template("pitch")
        assert len(win._deck["slides"]) == 3
        pptx_path = tmp_path / "ThuyetTrinh.pptx"
        pdf_path = tmp_path / "ThuyetTrinh.pdf"
        win.on_save_file(pptx_path)
        win.on_export_pdf(pdf_path)

        assert pptx_path.is_file() and pptx_path.stat().st_size > 1500
        assert pdf_path.is_file() and pdf_path.read_bytes().startswith(b"%PDF-")

        win.on_new_template("blank")
        win.on_load_file(pptx_path)
        assert len(win._deck["slides"]) == 3
        assert win._deck["slides"][1]["transition"] == "fade"
        assert "Trình bày số liệu chính" in win._deck["slides"][1]["notes"]
    finally:
        win.close()


def test_ppoint_pptx_compatible_with_live_powerpnt_com(tmp_path: Path, qtbot) -> None:
    win32com = pytest.importorskip("win32com.client")
    pythoncom = pytest.importorskip("pythoncom")

    win = PPointMainWindow()
    qtbot.addWidget(win)
    win.on_new_template("pitch")
    pptx_path = tmp_path / "OracleDeck.pptx"
    win.on_save_file(pptx_path)
    win.close()

    pythoncom.CoInitialize()
    ppt_app = None
    pres = None
    try:
        try:
            ppt_app = win32com.DispatchEx("PowerPoint.Application")
        except Exception:
            pytest.skip("POWERPNT.EXE COM automation not available")
        pres = ppt_app.Presentations.Open(str(pptx_path), WithWindow=False)
        assert pres.Slides.Count == 3
        s1_texts = [sh.TextFrame.TextRange.Text for sh in pres.Slides(1).Shapes if sh.HasTextFrame]
        assert any("Tiêu đề Bài Thuyết Trình" in t for t in s1_texts)
        notes_texts = [sh.TextFrame.TextRange.Text for sh in pres.Slides(2).NotesPage.Shapes if sh.HasTextFrame]
        assert any("Trình bày số liệu chính" in t for t in notes_texts)
        tables = [sh.Table for sh in pres.Slides(2).Shapes if sh.HasTable]
        assert len(tables) == 1
        assert tables[0].Cell(2, 2).Shape.TextFrame.TextRange.Text.strip() == "120 tỷ"
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if ppt_app is not None:
            try:
                ppt_app.Quit()
                time.sleep(0.3)
            except Exception:
                pass
        pythoncom.CoUninitialize()
