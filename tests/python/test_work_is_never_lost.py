"""What the shared window does when a file cannot be written or read, and after a crash."""

from __future__ import annotations

import os
from pathlib import Path
import stat

import pytest
from PySide6.QtGui import QCloseEvent
from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox

from hms_office.common.base_window import OfficeAppMainWindow
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.common.safe_files import RecoveryStore, atomic_path
from hms_office.onote.app import ONoteMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


@pytest.fixture
def answers(monkeypatch):
    """Answers questions like a user would: ``answers["press"]`` is part of a button's text."""
    state = {"press": "", "asked": [], "warned": []}
    pressed: list = [None]

    def run(box):
        state["asked"].append(box.text())
        pressed[0] = next(b for b in box.buttons() if state["press"] in b.text())
        return 0

    monkeypatch.setattr(QMessageBox, "exec", run)
    monkeypatch.setattr(QMessageBox, "clickedButton", lambda _box: pressed[0])
    monkeypatch.setattr(QMessageBox, "warning", lambda _p, _t, text, *a, **k: state["warned"].append(text))
    monkeypatch.setattr(OfficeAppMainWindow, "_is_interactive", lambda _w: True)
    return state


def _paths(tmp_path: Path, key: str) -> SuiteRuntimePaths:
    return SuiteRuntimePaths(key, tmp_path, tmp_path, tmp_path / "data" / key, False)


def _werd(tmp_path: Path) -> WerdMainWindow:
    QApplication.instance() or QApplication([])
    return WerdMainWindow(runtime_paths=_paths(tmp_path, "werd"))


def _text(path: Path, tmp_path: Path) -> str:
    win = _werd(tmp_path / "reader")
    win.open_document_path(path)
    return win.editor.toPlainText().strip()


def test_closing_with_save_keeps_the_window_when_the_file_cannot_be_written(tmp_path, answers):
    win = _werd(tmp_path)
    win.editor.setPlainText("bản cũ")
    doc = tmp_path / "Báo cáo quý.docx"
    win._current_path = doc
    assert win.save_document()
    old = doc.read_bytes()
    win.editor.setPlainText("bản mới")
    win.set_dirty(True)
    doc.chmod(stat.S_IREAD)
    try:
        answers["press"] = "Lưu"
        event = QCloseEvent()
        win.closeEvent(event)
        assert not event.isAccepted()
        assert win._dirty and win.editor.toPlainText() == "bản mới"
        assert "CHƯA LƯU" in answers["warned"][-1] and "chỉ đọc" in answers["warned"][-1]
        assert doc.read_bytes() == old
    finally:
        doc.chmod(stat.S_IWRITE)
    assert sorted(p.name for p in tmp_path.iterdir()) == [doc.name]


@pytest.mark.parametrize("make,name", [(WerdMainWindow, "x.docx"), (PPointMainWindow, "x.pptx"), (PubliMainWindow, "x.hpub"), (ONoteMainWindow, "x.hnote")])
@pytest.mark.parametrize("content", [b"", b"PK\x03\x04rubbish"])
def test_a_damaged_file_gives_a_message_and_keeps_the_open_document(tmp_path, answers, make, name, content):
    QApplication.instance() or QApplication([])
    win = make(runtime_paths=_paths(tmp_path, "app"))
    bad = tmp_path / name
    bad.write_bytes(content)
    win.open_document_path(bad)
    assert len(answers["warned"]) == 1 and name in answers["warned"][0]
    assert win._current_path is None


def test_pdf_export_to_a_locked_file_does_not_claim_success(tmp_path, answers, monkeypatch):
    win = _werd(tmp_path)
    win.editor.setPlainText("x")
    out = tmp_path / "x.pdf"
    out.write_bytes(b"old")
    out.chmod(stat.S_IREAD)
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: (str(out), ""))
    win.status_left.setText("")
    try:
        win.export_pdf_dialog()
    finally:
        out.chmod(stat.S_IWRITE)
    assert "CHƯA XUẤT" in answers["warned"][0] and win.status_left.text() == ""
    assert out.read_bytes() == b"old"
    win.export_pdf_dialog()
    assert out.read_bytes()[:5] == b"%PDF-" and "x.pdf" in win.status_left.text()


def test_saving_as_pdf_is_a_printout_and_not_the_document(tmp_path, answers, monkeypatch):
    win = _werd(tmp_path)
    doc = tmp_path / "a.docx"
    win._current_path = doc
    win.save_document()
    win.editor.setPlainText("chưa lưu")
    win.set_dirty(True)
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: (str(tmp_path / "a.pdf"), ""))
    assert not win.save_document_as()  # so that "save" while closing does not throw the document away
    assert (tmp_path / "a.pdf").is_file()
    assert win._current_path == doc and win._dirty


def test_an_old_word_file_is_never_overwritten_but_saved_as_docx(tmp_path, answers, monkeypatch):
    win = _werd(tmp_path)
    old = tmp_path / "cu.doc"
    old.write_bytes(b"word 97")
    win._current_path = old
    win.editor.setPlainText("nội dung")
    asked = []
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda _p, _t, name, _f: asked.append(name) or (name, ""))
    assert win.save_document()
    assert asked == [str(tmp_path / "cu.docx")] and win._current_path == tmp_path / "cu.docx"
    assert old.read_bytes() == b"word 97"
    assert ".doc)" not in win._build_save_filters()


def _crash(win) -> None:
    """The process ends: nothing is tidied up, Windows closes the open files."""
    win._recovery._running.close()
    win._recovery._running = None
    win._recovery._folder = None


def test_after_a_crash_the_unsaved_work_is_offered_and_the_original_stays(tmp_path, answers):
    win = _werd(tmp_path)
    doc = tmp_path / "Hợp đồng.docx"
    win.editor.setPlainText("đã lưu")
    win._current_path = doc
    win.save_document()
    win.editor.setPlainText("viết thêm hai trang")
    win.set_dirty(True)
    assert win.perform_autorecover_snapshot() is not None
    assert win._current_path == doc and win._dirty

    second = _werd(tmp_path)
    answers["press"] = "Mở bản"
    assert not second.offer_recovery()  # the first window is still running
    _crash(win)
    assert not second.offer_recovery(only_for=tmp_path / "khác.docx")
    assert second.offer_recovery(only_for=doc)
    assert "Hợp đồng.docx" in answers["asked"][-1]
    assert second.editor.toPlainText().strip() == "viết thêm hai trang"
    assert second._current_path is None and second._dirty
    assert _text(doc, tmp_path) == "đã lưu"

    # it stopped again before anything was saved: still there
    _crash(second)
    third = _werd(tmp_path)
    assert third.offer_recovery()
    answers["press"] = "Không"
    third.closeEvent(QCloseEvent())
    assert not list((tmp_path / "data" / "werd" / "autorecover").iterdir())


def test_saving_removes_the_recovery_copy(tmp_path, answers):
    win = _werd(tmp_path)
    win._current_path = tmp_path / "a.docx"
    win.set_dirty(True)
    snap = win.perform_autorecover_snapshot()
    assert snap.is_file()
    assert win.save_document()
    assert not snap.exists()


def test_a_write_that_stops_half_way_leaves_the_old_file(tmp_path):
    file = tmp_path / "a.txt"
    file.write_text("cũ", encoding="utf-8")
    with pytest.raises(ZeroDivisionError), atomic_path(file) as tmp:
        tmp.write_text("mới", encoding="utf-8")
        raise ZeroDivisionError
    assert file.read_text(encoding="utf-8") == "cũ" and os.listdir(tmp_path) == ["a.txt"]


def test_a_copy_that_cannot_be_read_just_now_is_not_thrown_away(tmp_path, monkeypatch):
    folder = tmp_path / "window1"
    folder.mkdir()
    (folder / "copy.docx").write_bytes(b"work")
    (folder / "copy.json").write_text('{"file": "copy.docx", "source": "a.docx", "title": "a", "saved_at": 1}', encoding="utf-8")
    store = RecoveryStore(tmp_path)
    with monkeypatch.context() as held:
        held.setattr(Path, "read_text", lambda *_a, **_k: (_ for _ in ()).throw(PermissionError(13, "held by a virus scanner")))
        assert store.orphans() == []
    assert [c.file.read_bytes() for c in store.orphans()] == [b"work"]
