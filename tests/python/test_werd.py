"""Tests for HMS-WERD (.docx/.dotx/.rtf/.pdf/Mail Merge/DirectWrite/WINWORD interop)."""

from __future__ import annotations

import json
from pathlib import Path
import time

from PySide6.QtWidgets import QApplication
import pytest

from hms_office.werd.app import WerdMainWindow


def test_werd_docx_rtf_pdf_styles_tables_and_directwrite(tmp_path: Path, qtbot) -> None:
    win = WerdMainWindow()
    qtbot.addWidget(win)
    win.show()
    QApplication.processEvents()
    try:
        for t in ("colorful", "white", "dark"):
            win.apply_office_theme(t)
            QApplication.processEvents()
            assert win.ribbon.max_tab_content_width() <= 1200

        win.on_new_template("report")
        win.header_edit.setText("CÔNG TY HMS")
        win.footer_edit.setText("Trang nội bộ")
        win._comments.append({"id": 1, "author": "QA", "date": "2026-12-03T12:00:00Z", "text": "Kiểm tra bảng", "block_index": 0})

        docx_path = tmp_path / "BaoCao.docx"
        rtf_path = tmp_path / "BaoCao.rtf"
        pdf_path = tmp_path / "BaoCao.pdf"
        win.on_save_file(docx_path)
        win.on_save_file(rtf_path)
        win.on_export_pdf(pdf_path)

        assert docx_path.is_file() and docx_path.stat().st_size > 1000
        assert rtf_path.is_file() and rtf_path.stat().st_size > 100
        assert pdf_path.is_file() and pdf_path.read_bytes().startswith(b"%PDF-")

        # Reload .docx and .rtf cleanly
        win.on_new_template("blank")
        win.on_load_file(docx_path)
        assert win.header_edit.text() == "CÔNG TY HMS"
        assert "BÁO CÁO TIẾN ĐỘ CÔNG VIỆC" in win.editor.toPlainText()
        assert len(win._comments) == 1

        win.on_load_file(rtf_path)
        assert "BÁO CÁO TIẾN ĐỘ CÔNG VIỆC" in win.editor.toPlainText()
    finally:
        win.close()


def test_werd_docx_compatible_with_live_winword_com(tmp_path: Path, qtbot) -> None:
    win32com = pytest.importorskip("win32com.client")
    pythoncom = pytest.importorskip("pythoncom")

    win = WerdMainWindow()
    qtbot.addWidget(win)
    win.on_new_template("report")
    win.header_edit.setText("HMS-EDOC Header")
    docx_path = tmp_path / "OracleWord.docx"
    win.on_save_file(docx_path)
    win.close()

    pythoncom.CoInitialize()
    word_app = None
    doc = None
    try:
        try:
            word_app = win32com.DispatchEx("Word.Application")
        except Exception:
            pytest.skip("WINWORD.EXE COM automation not available")
        word_app.Visible = False
        word_app.DisplayAlerts = 0
        doc = word_app.Documents.Open(str(docx_path), ReadOnly=True)
        full_text = doc.Content.Text
        assert "BÁO CÁO TIẾN ĐỘ CÔNG VIỆC" in full_text
        assert doc.Tables.Count == 1
        assert doc.Tables(1).Cell(1, 1).Range.Text.strip("\r\x07 ") == "Hạng mục"
        hdr_text = doc.Sections(1).Headers(1).Range.Text.strip("\r\x07 ")
        assert "HMS-EDOC Header" in hdr_text
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
            doc = None
        if word_app is not None:
            try:
                word_app.Quit(0)
                time.sleep(0.3)
            except Exception:
                pass
            word_app = None
        pythoncom.CoUninitialize()
