"""Files that come from the command line, a double click or a drop, and what can be done with them next."""

from __future__ import annotations

import importlib
from pathlib import Path
import re

import fitz
import pytest
from PySide6.QtPdf import QPdfDocument
from PySide6.QtPrintSupport import QPrinter
from PySide6.QtWidgets import QFileDialog, QInputDialog, QMessageBox, QScrollArea

from hms_office.axess.app import AxessMainWindow
from hms_office.axess.db_engine import AxessDatabase
from hms_office.common.base_window import OfficeAppMainWindow
from hms_office.epdf.app import EPdfMainWindow, print_pdf
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow

_ROOT = Path(__file__).resolve().parents[2]


def _pdf(path: Path, *texts: str, password: str = "", size=(595, 842)) -> Path:
    with fitz.open() as doc:
        for text in texts:
            doc.new_page(width=size[0], height=size[1]).insert_text((72, 100), text, fontsize=28)
        extra = {"encryption": fitz.PDF_ENCRYPT_AES_256, "user_pw": password, "owner_pw": password} if password else {}
        doc.save(str(path), **extra)
    return path


def _text(path: Path, password: str = "") -> list[str]:
    with fitz.open(str(path)) as doc:
        if password:
            assert doc.authenticate(password)
        return [page.get_text().strip() for page in doc]


@pytest.fixture
def pdf(qtbot):
    w = EPdfMainWindow()
    qtbot.addWidget(w)
    yield w
    w.set_dirty(False)


@pytest.fixture
def mail(qtbot):
    w = OutlokMainWindow()
    qtbot.addWidget(w)
    return w


@pytest.mark.parametrize("name", ["werd", "ppoint", "outlok", "axess", "publi", "onote", "epdf"])
def test_every_app_fills_in_the_shared_file_commands(name):
    module = importlib.import_module(f"hms_office.{name}.app")
    window = next(
        c for c in vars(module).values()
        if isinstance(c, type) and issubclass(c, OfficeAppMainWindow) and c.__module__ == module.__name__
    )  # fmt: skip
    hooks = ["on_new_template", "on_load_file", "on_export_pdf", "on_print_document"]
    if name != "outlok":  # saving a message has a window of its own
        hooks.append("on_save_file")
    missing = [h for h in hooks if getattr(window, h) is getattr(OfficeAppMainWindow, h)]
    assert not missing


def test_pdf_from_outside_is_shown_and_saved(pdf, tmp_path):
    path = _pdf(tmp_path / "mau.pdf", "Trang mot", "Trang hai")
    pdf.open_document_path(str(path))
    assert pdf.engine.page_count == 2
    assert "Trang mot" in pdf.engine.extract_page_text(0)
    pdf.save_document()
    assert _text(path) == ["Trang mot", "Trang hai"]


def test_new_pdf_does_not_touch_the_one_before(pdf, tmp_path, monkeypatch):
    path = _pdf(tmp_path / "mau.pdf", "Trang mot")
    pdf.open_document_path(path)
    pdf._handle_new_template("blank")
    assert "Trang mot" not in pdf.engine.extract_page_text(0)
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: ("", ""))
    pdf.save_document()
    assert _text(path) == ["Trang mot"]


def test_pdf_that_cannot_be_opened_leaves_the_open_one(pdf, tmp_path, monkeypatch):
    path = _pdf(tmp_path / "mau.pdf", "Trang mot")
    locked = _pdf(tmp_path / "khoa.pdf", "Bi mat", password="abc")
    broken = tmp_path / "hong.pdf"
    broken.write_bytes(b"")
    shown = []
    monkeypatch.setattr(QMessageBox, "warning", lambda *a, **k: shown.append(a))
    pdf.open_document_path(path)
    pdf.open_document_path(broken)
    assert len(shown) == 1
    for answer in (("abc", False), ("sai", True)):
        monkeypatch.setattr(QInputDialog, "getText", lambda *a, _r=answer, **k: _r)
        pdf.open_document_path(locked)
        assert pdf._current_path == pdf.engine.path == path
        assert "Trang mot" in pdf.engine.extract_page_text(0)


def test_pdf_with_a_password_can_be_saved_again_and_again(pdf, tmp_path, monkeypatch):
    path = _pdf(tmp_path / "khoa.pdf", "Bi mat", password="abc")
    monkeypatch.setattr(QInputDialog, "getText", lambda *a, **k: ("abc", True))
    pdf.open_document_path(path)
    for _ in range(2):
        pdf.save_document()
        assert "Bi mat" in pdf.engine.extract_page_text(0)
    assert _text(path, "abc") == ["Bi mat"]


def test_pdf_export_writes_a_copy(pdf, tmp_path):
    path = _pdf(tmp_path / "mau.pdf", "Trang mot")
    pdf.open_document_path(path)
    pdf.on_export_pdf(tmp_path / "ban-sao.pdf")
    assert _text(tmp_path / "ban-sao.pdf") == ["Trang mot"]
    assert pdf.engine.path == path


@pytest.mark.parametrize("size", [(595, 842), (842, 595), (300, 300)])
def test_printed_pdf_fills_the_paper(pdf, tmp_path, size):
    pdf.open_document_path(_pdf(tmp_path / "mau.pdf", "Mot", "Hai", "Ba", size=size))
    printer = QPrinter(QPrinter.PrinterMode.HighResolution)
    printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
    printer.setOutputFileName(str(tmp_path / "in.pdf"))
    printer.setFromTo(2, 3)
    print_pdf(printer, pdf.engine)
    out = QPdfDocument()
    out.load(str(tmp_path / "in.pdf"))
    assert out.pageCount() == 2
    paper = out.pagePointSize(0)
    out.close()
    with fitz.open(str(tmp_path / "in.pdf")) as doc:

        x0, y0, x1, y1 = doc[0].get_image_info()[0]["bbox"]
    assert x0 >= -1 and y0 >= -1
    w, h = x1 - x0, y1 - y0
    short, long = sorted(size)
    assert max(w, h) / min(w, h) == pytest.approx(long / short, rel=0.02)
    assert x1 <= paper.width() + 1 and y1 <= paper.height() + 1
    assert w > paper.width() * 0.85 or h > paper.height() * 0.85


def _eml(path: Path, subject: str) -> Path:
    path.write_bytes(
        f"From: a@example.com\r\nTo: b@example.com\r\nSubject: {subject}\r\n"
        "Date: Thu, 24 Dec 2026 10:00:00 +0700\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nXin chao\r\n".encode()
    )
    return path


def test_message_from_outside_is_shown(mail, tmp_path):
    mail.mode_stack.setCurrentIndex(1)
    mail.mail_search.setText("khong co")
    mail._cur_folder = "Sent"
    mail.open_document_path(_eml(tmp_path / "thu.eml", "Thu thu"))
    assert mail.mode_stack.currentIndex() == 0
    assert "Thu thu" in mail.msg_hdr.text()
    assert "Xin chao" in mail.msg_body.toPlainText()


def test_saving_a_message_writes_the_one_being_read(mail, tmp_path, monkeypatch):
    first = _eml(tmp_path / "mot.eml", "Mot")
    before = first.read_bytes()
    mail.open_document_path(first)
    mail.open_document_path(_eml(tmp_path / "hai.eml", "Hai"))
    out = tmp_path / "luu.eml"
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: (str(out), ""))
    assert mail.save_document()
    assert b"Subject: Hai" in out.read_bytes()
    assert first.read_bytes() == before


def test_new_database_lets_go_of_the_open_file(qtbot, tmp_path):
    path = tmp_path / "kho.hdb"
    db = AxessDatabase(path)
    db.conn.execute("CREATE TABLE HangRieng (a INTEGER)")
    db.conn.commit()
    db.close()
    w = AxessMainWindow()
    qtbot.addWidget(w)
    w.open_document_path(path)
    assert "HangRieng" in w.db.list_tables()
    w._handle_new_template("blank")
    assert "HangRieng" not in w.db.list_tables()
    assert w.db.db_path is None
    w.set_dirty(False)


@pytest.mark.parametrize("action", ["new", "open"])
def test_unsaved_work_is_kept_when_the_user_cancels(pdf, tmp_path, monkeypatch, action):
    path = _pdf(tmp_path / "mau.pdf", "Trang mot")
    pdf.open_document_path(path)
    pdf.set_dirty(True)
    monkeypatch.setattr(pdf, "confirm_close_if_dirty", lambda **k: False)
    if action == "new":
        pdf._on_ribbon_cmd("epdf.new")
    else:
        pdf.open_document_path(_pdf(tmp_path / "hai.pdf", "Trang hai"))
    assert pdf._current_path == path
    assert "Trang mot" in pdf.engine.extract_page_text(0)


@pytest.mark.parametrize("window", [PPointMainWindow, PubliMainWindow])
def test_side_panel_scrolls_on_a_small_screen(qtbot, window):
    w = window()
    qtbot.addWidget(w)
    assert isinstance(w._insp_pane.parentWidget().parentWidget(), QScrollArea)
    assert w.minimumSizeHint().height() < 700
    w.set_dirty(False)


def test_every_part_has_the_same_version():
    from hms_office import __version__
    from hms_office.branding import SUITE_VERSION

    assert SUITE_VERSION == __version__
    four = f"{__version__}.0"
    for name, pattern, want in [
        ("Cargo.toml", r'^version = "(.+)"', __version__),
        ("pyproject.toml", r'^version = "(.+)"', __version__),
        ("ecell/Cargo.toml", r'^version = "(.+)"', __version__),
        ("ecell/pyproject.toml", r'^version = "(.+)"', __version__),
        ("ecell/hms_excel/__init__.py", r'^__version__ = "(.+)"', __version__),
        ("scripts/suite_installer.iss", r'^#define MyAppVersion "(.+)"', __version__),
        ("scripts/suite_installer.iss", r"^VersionInfo(?:Product)?Version=(.+)", four),
        ("hms_office_suite.spec", r'(?:File|Product)Version", "(.+?)"', four),
        ("hms_office_suite.spec", r"(?:file|prod)vers=\((.+?)\)", four.replace(".", ", ")),
        ("rust/hms_office_core.rc", r"^ (?:FILE|PRODUCT)VERSION (\S+)", four.replace(".", ",")),
        ("resources/hms_esuite.manifest", r'name="HMS.Engineering.ESuite" version="(.+?)"', four),
    ]:
        found = re.findall(pattern, (_ROOT / name).read_text(encoding="utf-8"), re.MULTILINE)
        assert found and set(found) == {want}, name
