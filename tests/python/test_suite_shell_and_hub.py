"""Tests for HMS-OFICE shared shell, brand assets, DirectWrite Ribbon, Hub & LAN collab."""

from __future__ import annotations

from pathlib import Path
import time

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication, QToolButton

from hms_office.branding import APP_SPECS, get_app_spec, resolve_app_for_extension, resolve_launch_command
from hms_office.common.lan_share import (
    LanDocumentClient,
    LanDocumentHub,
    is_lock_alive,
    read_sidecar_lock,
    sidecar_lock_path,
)
from hms_office.hub.app import HubMainWindow
from hms_office.werd.app import WerdMainWindow


def test_brand_specs_unique_modified_names_and_icons() -> None:
    keys = [s.key for s in APP_SPECS]
    assert keys == ["esuite", "edoc", "ecell", "eshow", "email", "edata", "eprint", "enote", "epdf"]
    names = [s.name for s in APP_SPECS]
    assert names == ["HMS-ESUITE", "HMS-EDOC", "HMS-ECELL", "HMS-ESHOW", "HMS-EMAIL", "HMS-EDATA", "HMS-EPRINT", "HMS-ENOTE", "HMS-EPDF"]
    assert len(set(names)) == 9
    for spec in APP_SPECS:
        ico = Path(__file__).resolve().parents[2] / "resources" / "icons" / spec.icon_filename
        assert ico.is_file() and ico.stat().st_size > 1000
    assert resolve_app_for_extension("baocao.docx").key == "edoc"
    assert resolve_app_for_extension("bangtinh.xlsx").key == "ecell"
    assert resolve_app_for_extension("slide.pptx").key == "eshow"
    assert resolve_app_for_extension("hopthu.eml").key == "email"
    assert resolve_app_for_extension("dulieu.hdb").key == "edata"
    assert resolve_app_for_extension("toroi.hpub").key == "eprint"
    assert resolve_app_for_extension("ghichu.hnote").key == "enote"
    assert resolve_app_for_extension("tailieu.pdf").key == "epdf"
    argv, _cwd = resolve_launch_command("ecell")
    assert argv
    argv_ko, _cwd_ko = resolve_launch_command("ecell", lang="ko")
    assert "--lang" in argv_ko and "ko" in argv_ko


def test_hub_window_directwrite_themes_under_1200(qtbot) -> None:
    win = HubMainWindow()
    qtbot.addWidget(win)
    win.show()
    QApplication.processEvents()
    try:
        for t in ("colorful", "white", "dark"):
            win.apply_office_theme(t)
            QApplication.processEvents()
            assert win.ribbon.max_tab_content_width() <= 1200
        win.search_edit.setText("Word")
        visible = [c.isVisibleTo(win) for c, _ in win._cards]
        assert sum(visible) == 1
        win.search_edit.setText("")
        assert sum(c.isVisibleTo(win) for c, _ in win._cards) == 8
    finally:
        win.close()


def test_lan_document_hub_approval_sync_and_save_request(tmp_path: Path, qtbot) -> None:
    doc = tmp_path / "HopDong.docx"
    doc.write_bytes(b"initial")
    hub = LanDocumentHub("edoc", doc)
    client: LanDocumentClient | None = None
    try:
        lock = hub.start(lambda: {"text": "Noi dung goc", "rev": 1})
        assert is_lock_alive(lock)
        assert sidecar_lock_path(doc).is_file()

        reqs: list[dict] = []
        hub.access_requested.connect(reqs.append)
        client = LanDocumentClient(lock)
        snaps: list[dict] = []
        decisions: list[tuple[str, str]] = []
        updates: list[dict] = []
        saves: list[tuple[bool, str]] = []
        host_updates: list[dict] = []
        host_saves: list[dict] = []

        client.snapshot_received.connect(snaps.append)
        client.decision_received.connect(lambda d, tok: decisions.append((d, tok)))
        client.doc_update_received.connect(updates.append)
        client.save_status_received.connect(lambda ok, m: saves.append((ok, m)))
        hub.remote_doc_updated.connect(host_updates.append)
        hub.remote_save_requested.connect(host_saves.append)

        client.connect_and_request()
        deadline = time.time() + 5.0
        while not reqs and time.time() < deadline:
            QApplication.processEvents()
            time.sleep(0.02)
        assert len(reqs) == 1

        hub.respond_access_request(reqs[0]["req_id"], "approve")
        deadline = time.time() + 5.0
        while (not snaps or not decisions) and time.time() < deadline:
            QApplication.processEvents()
            time.sleep(0.02)
        assert snaps[0]["text"] == "Noi dung goc"
        assert decisions[0][0] == "approve"
        assert decisions[0][1]

        client.send_doc_update({"text": "Sua tu may khach"})
        deadline = time.time() + 5.0
        while not host_updates and time.time() < deadline:
            QApplication.processEvents()
            time.sleep(0.02)
        assert host_updates[0]["payload"]["text"] == "Sua tu may khach"

        client.send_save_request({"text": "Ban luu cuoi"})
        deadline = time.time() + 5.0
        while not host_saves and time.time() < deadline:
            QApplication.processEvents()
            time.sleep(0.02)
        hub.notify_save_committed(True, "Saved OK")
        deadline = time.time() + 5.0
        while not saves and time.time() < deadline:
            QApplication.processEvents()
            time.sleep(0.02)
        assert saves[0] == (True, "Saved OK")
    finally:
        if client is not None:
            client.close()
        hub.stop()
        assert read_sidecar_lock(doc) is None


def test_ribbon_is_as_large_as_in_office_and_still_fits_a_small_window() -> None:
    app = QApplication.instance() or QApplication([])
    win = WerdMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.resize(1700, 800)
    win.show()
    app.processEvents()
    rb = win.ribbon
    assert rb.body_stack.height() >= 98
    buttons = [b for b in rb.body_stack.findChildren(QToolButton) if b.property("cmd_id")]
    large = [b for b in buttons if b.property("is_large")]
    small = [b for b in buttons if not b.property("is_large")]
    assert large and all(b.iconSize().width() == 32 and b.height() >= 72 for b in large)
    assert small and all(b.iconSize().width() >= 18 and b.height() >= 24 for b in small)

    wide_font, wide_width = large[0].font().pointSizeF(), large[0].minimumWidth()
    narrow = rb.max_tab_content_width()
    assert large[0].font().pointSizeF() == wide_font, "measuring must not change what is on screen"
    assert narrow < rb._wide_need
    rb.resize(rb._wide_need - 1, rb.height())  # the ribbon alone: the window may have a larger minimum
    assert large[0].font().pointSizeF() < wide_font and large[0].minimumWidth() < wide_width
    assert rb.body_stack.minimumSizeHint().width() == narrow
    win.close()
