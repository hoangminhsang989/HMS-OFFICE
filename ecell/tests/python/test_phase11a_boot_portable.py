"""Phase 11A tests: vector icon badges, lazy collab, --profile-boot, and Portable Mode."""

from __future__ import annotations

import json
from pathlib import Path
import sys

from PySide6.QtGui import QPainter
from PySide6.QtWidgets import QApplication
import pytest


def _ensure_qapp() -> QApplication:
    app = QApplication.instance()
    return app if app is not None else QApplication(["pytest"])


def _pixmap_has_ink(icon) -> bool:
    img = icon.pixmap(20, 20).toImage()
    for y in range(img.height()):
        for x in range(img.width()):
            if img.pixelColor(x, y).alpha() > 20:
                return True
    return False


def test_vector_letter_badges_render_without_qfont_drawtext(monkeypatch: pytest.MonkeyPatch) -> None:
    _ensure_qapp()
    from hms_excel.ui.ribbon import make_command_icon

    def _forbid_draw_text(*_args, **_kwargs):
        raise AssertionError("QPainter.drawText should not be called in make_command_icon")

    monkeypatch.setattr(QPainter, "drawText", _forbid_draw_text)

    keys = (
        "bold",
        "italic",
        "underline",
        "strikethrough",
        "font_color",
        "currency",
        "percent",
        "comma",
        "decimal_inc",
        "decimal_dec",
        "autosum",
        "replace",
        "insert_function",
        "show_formulas",
        "evaluate_formula",
        "sort_asc",
        "sort_desc",
        "subtotal",
        "formula_bar",
        "help",
        "about",
        "textbox",
        "vba_inspector",
        "xll_manager",
        "officejs",
        "power_query",
        "queries_pane",
        "solver",
        "data_analysis",
        "custom_unknown_icon",
    )
    for k in keys:
        ico = make_command_icon(k)
        assert not ico.isNull(), k
        assert _pixmap_has_ink(ico), f"expected vector badge pixels for {k}"


def test_excel_main_window_lazy_collab_controller() -> None:
    _ensure_qapp()
    for mod in ("hms_excel.collab", "hms_excel.collab.sync_server"):
        sys.modules.pop(mod, None)

    from hms_excel.app import ExcelMainWindow

    win = ExcelMainWindow()
    assert "hms_excel.collab" not in sys.modules
    assert win._collab_controller is None
    win.close()
    assert "hms_excel.collab" not in sys.modules

    win2 = ExcelMainWindow()
    ctrl = win2.collab_controller
    assert "hms_excel.collab" in sys.modules
    assert ctrl is win2._collab_controller
    ctrl.status_message.emit("Peer joined")
    assert "Peer joined" in win2.status_bar.notice_label.text()
    win2.close()


def test_runtime_paths_portable_vs_installed(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from hms_excel.runtime_paths import resolve_runtime_paths

    app_dir = tmp_path / "install_dir"
    app_dir.mkdir(parents=True)
    appdata_dir = tmp_path / "roaming"
    appdata_dir.mkdir(parents=True)

    monkeypatch.setenv("APPDATA", str(appdata_dir))
    monkeypatch.setenv("HMS_ECELL_APP_DIR", str(app_dir))
    monkeypatch.delenv("HMS_ECELL_PORTABLE", raising=False)
    monkeypatch.delenv("HMS_ECELL_DATA_DIR", raising=False)

    std = resolve_runtime_paths()
    assert std.portable is False
    assert std.app_dir == app_dir.resolve()
    assert std.data_dir == (appdata_dir / "HMS-ECELL")
    assert std.recent_files_path == (appdata_dir / "HMS-ECELL" / "recent_files.json")

    cli_port = resolve_runtime_paths(cli_portable=True)
    assert cli_port.portable is True
    assert cli_port.data_dir == (app_dir.resolve() / "portable_data")

    marker = app_dir / ".portable"
    marker.write_text("1\n", encoding="utf-8")
    auto_port = resolve_runtime_paths()
    assert auto_port.portable is True
    assert auto_port.data_dir == (app_dir.resolve() / "portable_data")

    # Parent/stale HMS_ECELL_DATA_DIR must never override an explicit .portable bundle or --portable flag.
    monkeypatch.setenv("HMS_ECELL_PORTABLE", "1")
    monkeypatch.setenv("HMS_ECELL_DATA_DIR", str(tmp_path / "stale_other" / "portable_data"))
    pinned = resolve_runtime_paths()
    assert pinned.data_dir == (app_dir.resolve() / "portable_data")
    pinned_cli = resolve_runtime_paths(cli_portable=True)
    assert pinned_cli.data_dir == (app_dir.resolve() / "portable_data")


def test_portable_cli_mru_persistence_and_boot_profile(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    _ensure_qapp()
    import os
    from hms_excel.__main__ import main as cli_main
    from hms_excel.app import ExcelMainWindow
    from hms_excel_core import PyWorkbook

    app_dir = tmp_path / "portable_bundle"
    app_dir.mkdir(parents=True)
    appdata_dir = tmp_path / "roaming"
    appdata_dir.mkdir(parents=True)

    sample = tmp_path / "budget.xlsx"
    wb = PyWorkbook()
    wb.set_cells_bulk("Sheet1", [(0, 0, "Portable OK")])
    wb.save_xlsx(str(sample))

    monkeypatch.setenv("APPDATA", str(appdata_dir))
    monkeypatch.setenv("HMS_ECELL_APP_DIR", str(app_dir))
    monkeypatch.delenv("HMS_ECELL_PORTABLE", raising=False)
    monkeypatch.delenv("HMS_ECELL_DATA_DIR", raising=False)

    rc = cli_main([str(sample), "--portable", "--smoke", "--profile-boot"])
    assert rc == 0
    assert "HMS_ECELL_PORTABLE" not in os.environ
    assert "HMS_ECELL_DATA_DIR" not in os.environ

    out = capsys.readouterr().out
    prof_lines = [ln for ln in out.splitlines() if ln.startswith("[BOOT_PROFILE] ")]
    assert len(prof_lines) == 1, out
    prof = json.loads(prof_lines[0].split(" ", 1)[1])
    assert prof["portable"] is True
    assert Path(prof["data_dir"]) == (app_dir.resolve() / "portable_data")
    assert prof["total_ms"] >= 0.0

    mru_file = app_dir / "portable_data" / "recent_files.json"
    assert mru_file.is_file()
    saved_mru = json.loads(mru_file.read_text(encoding="utf-8"))
    assert str(sample) in saved_mru
    assert not (appdata_dir / "HMS-ECELL").exists()

    # Backstage must reflect the passed portable_data folder cleanly without needing env mutation.
    win = ExcelMainWindow(user_data_dir=app_dir / "portable_data")
    assert str(sample) in win.bridge.recent_files
    win.open_backstage("Info")
    assert "Portable" in win.backstage.info_storage_mode_label.text()
    assert str(app_dir / "portable_data") in win.backstage.info_storage_mode_label.text()
    win.close()


def test_default_bridge_keeps_mru_isolated_from_appdata(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from hms_excel.bridge import WorkbookBridge

    appdata_dir = tmp_path / "roaming"
    monkeypatch.setenv("APPDATA", str(appdata_dir))
    bridge = WorkbookBridge()
    bridge._add_recent_file(str(tmp_path / "secret.xlsx"))
    assert not (appdata_dir / "HMS-ECELL").exists()
