"""Regressions for co-editing structural sync and the tab color command."""

from __future__ import annotations

from typing import Any

import pytest
from PySide6.QtGui import QColor
from PySide6.QtWidgets import QColorDialog

from hms_excel.app import ExcelMainWindow

STRUCTURES: dict[str, tuple[Any, Any]] = {
    "table": (lambda b: b.create_table(0, 0, 3, 2), lambda b: b.list_tables("Sheet1")),
    "cond_format": (
        lambda b: b.add_cf_rule("A2:A4", {"kind": "cell_is", "operator": "greater_than", "formula1": "1"}),
        lambda b: b.list_cf_rules("Sheet1"),
    ),
    "validation": (
        lambda b: b.set_validation("E1:E3", {"dv_type": "list", "formula1": '"a,b"'}),
        lambda b: b.list_validations("Sheet1"),
    ),
    "chart": (lambda b: b.create_chart(source_range="A1:C4"), lambda b: b.list_charts("Sheet1")),
    "name": (lambda b: b.set_defined_name("Foo", "Sheet1!$A$1"), lambda b: b.list_defined_names()),
}


def test_structural_changes_reach_the_other_editor(qtbot) -> None:
    host, guest = ExcelMainWindow(), ExcelMainWindow()
    qtbot.addWidget(host)
    qtbot.addWidget(guest)
    for r in range(4):
        for c in range(3):
            host.bridge.set_cell_input(r, c, f"h{c}" if r == 0 else str(r + c))
    url = host.collab_controller.start_host(host="127.0.0.1", port=0, display_name="Alice")
    guest.collab_controller.join_session(url, display_name="Bob")

    def settled(check) -> bool:
        host.collab_controller.pump_messages()
        guest.collab_controller.pump_messages()
        return bool(check())

    try:
        qtbot.waitUntil(lambda: settled(lambda: guest.bridge.get_cell_value(3, 2) == 5.0), timeout=5000)
        for name, (create, read) in STRUCTURES.items():
            create(host.bridge)
            try:
                qtbot.waitUntil(lambda: settled(lambda: read(guest.bridge)), timeout=5000)
            except Exception as exc:  # noqa: BLE001
                raise AssertionError(f"{name} did not reach the guest") from exc
        # Changes made by the guest travel back as well
        guest.bridge.set_defined_name("Bar", "Sheet1!$B$1")
        qtbot.waitUntil(lambda: settled(lambda: len(host.bridge.list_defined_names()) == 2), timeout=5000)
        assert len(host.bridge.list_tables("Sheet1")) == 1
    finally:
        guest.collab_controller.disconnect_session()
        host.collab_controller.disconnect_session()


def test_tab_color_command(qtbot, monkeypatch: pytest.MonkeyPatch) -> None:
    win = ExcelMainWindow()
    qtbot.addWidget(win)
    monkeypatch.setattr(QColorDialog, "getColor", lambda *_a, **_k: QColor("#112233"))
    win._cmd_pick_active_tab_color()
    assert win.bridge.get_tab_color(win.bridge.active_sheet()) == 0x112233
