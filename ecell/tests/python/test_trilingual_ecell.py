"""Comprehensive tri-lingual (VI primary / EN / KO) & Inno Setup tests for HMS-ECELL."""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

import pytest
from PySide6.QtCore import Qt, qInstallMessageHandler
from PySide6.QtGui import QFontMetrics
from PySide6.QtWidgets import QApplication, QGroupBox, QLabel

import hms_excel.i18n as ecell_i18n
from hms_excel.__main__ import _build_parser
from hms_excel.app import ExcelMainWindow
from hms_excel.runtime_paths import RuntimePaths
from hms_excel.ui.status_bar import ZoomDialog

REPO_ROOT = Path(__file__).resolve().parents[2]


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


@pytest.fixture()
def qt_warnings():
    messages: list[str] = []

    def handler(msg_type, _context, msg):
        name = getattr(msg_type, "name", str(msg_type))
        if "Warning" in name or "Critical" in name or "Fatal" in name:
            if "QFontDatabase: Cannot find font directory" in msg:
                return
            if QApplication.platformName() == "offscreen" and (
                "This plugin does not support" in msg
                or "Point size <= 0 (-0.750000)" in msg
            ):
                return
            if (
                "OleSetClipboard:" in msg
                or "Retrying to obtain clipboard." in msg
                or "Unable to obtain clipboard." in msg
            ):
                return
            messages.append(f"{name}: {msg}")

    prev = qInstallMessageHandler(handler)
    try:
        yield messages
    finally:
        qInstallMessageHandler(prev)


def _make_rp(data_dir: Path, *, portable: bool = False) -> RuntimePaths:
    data_dir.mkdir(parents=True, exist_ok=True)
    return RuntimePaths(
        portable=portable,
        app_dir=data_dir.parent,
        data_dir=data_dir,
        recent_files_path=data_dir / "recent_files.json",
        settings_path=data_dir / "settings.json",
        addins_dir=data_dir / "addins",
        recovery_dir=data_dir / "recovery",
    )


@pytest.fixture()
def isolated_i18n(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    appdata_dir = tmp_path / "appdata"
    ecell_dir = appdata_dir / "HMS-ECELL"
    ecell_dir.mkdir(parents=True, exist_ok=True)
    monkeypatch.setenv("APPDATA", str(appdata_dir))
    monkeypatch.delenv("HMS_ESUITE_LANG", raising=False)
    monkeypatch.delenv("HMS_ECELL_LANG", raising=False)
    ecell_i18n._ACTIVE_LANGUAGE = None
    try:
        yield appdata_dir, _make_rp(ecell_dir, portable=False)
    finally:
        ecell_i18n._ACTIVE_LANGUAGE = None


def test_default_vietnamese_and_live_trilingual_switching(
    qapp, qt_warnings, isolated_i18n
) -> None:
    appdata_dir, _rp = isolated_i18n
    win = ExcelMainWindow(user_data_dir=appdata_dir / "HMS-ECELL")
    try:
        win.resize(1200, 760)
        win.show()
        qapp.processEvents()

        # Default UI must be Vietnamese ("vi")
        assert win.ribbon.file_button.text() == "Tệp"
        assert win.ribbon.lang_combo.currentData() == "vi"
        assert win.ribbon.tab_labels() == [
            "Trang chủ",
            "Chèn",
            "Bố cục trang",
            "Công thức",
            "Dữ liệu",
            "Xem lại",
            "Hiển thị",
            "Trợ giúp",
            "Nhà phát triển",
        ]
        assert win.status_bar.mode_text() == "Sẵn sàng"
        assert win.ribbon.command_button("home.autosum").text() == "Tổng tự động"
        assert win.ribbon.command_button("home.find").text() == "Tìm kiếm"
        win.open_backstage("Open")
        assert win.backstage.language_combo.currentData() == "vi"
        assert win.backstage._nav_buttons["Info"].text() == "Thông tin"
        open_labels = [lbl.text() for lbl in win.backstage.findChildren(QLabel)]
        assert any(".xltx / .xltm" in txt for txt in open_labels)
        win.close_backstage()

        # Live switch via Ribbon selector -> English ("en")
        idx_en = win.ribbon.lang_combo.findData("en")
        assert idx_en >= 0
        win.ribbon.lang_combo.setCurrentIndex(idx_en)
        qapp.processEvents()

        assert win.ribbon.file_button.text() == "File"
        assert win.ribbon.tab_labels()[:4] == ["Home", "Insert", "Page Layout", "Formulas"]
        assert win.status_bar.mode_text() == "Ready"
        assert win.backstage.language_combo.currentData() == "en"
        assert win.backstage._nav_buttons["Info"].text() == "Info"
        win.open_backstage("Print")
        print_groups_en = [gb.title() for gb in win.backstage.findChildren(QGroupBox)]
        assert "Printer" in print_groups_en and "Settings" in print_groups_en
        win.close_backstage()

        # Live switch via Backstage selector -> Korean ("ko")
        win.open_backstage("Options")
        idx_ko = win.backstage.language_combo.findData("ko")
        assert idx_ko >= 0
        win.backstage.language_combo.setCurrentIndex(idx_ko)
        qapp.processEvents()

        assert win.ribbon.lang_combo.currentData() == "ko"
        assert win.ribbon.file_button.text() == "파일"
        assert win.ribbon.tab_labels()[:4] == ["홈", "삽입", "페이지 레이아웃", "수식"]
        assert win.status_bar.mode_text() == "준비"
        assert win.backstage._nav_buttons["Info"].text() == "정보"
        win.close_backstage()

        # Color gallery & ZoomDialog honor active language
        fill_menu = win.ribbon.command_button("home.fill_color").menu()
        fill_menu.aboutToShow.emit()
        menu_labels = [a.text() for a in fill_menu.actions() if a.text()]
        menu_hdrs = [lbl.text() for lbl in fill_menu.findChildren(QLabel)]
        assert "테마 색" in menu_hdrs and "표준 색" in menu_hdrs
        assert "다른 색..." in menu_labels

        zdlg = ZoomDialog(100, lang="ko")
        try:
            assert zdlg.windowTitle() == "확대/축소"
        finally:
            zdlg.close()

        # Switch back to Vietnamese ("vi")
        idx_vi = win.ribbon.lang_combo.findData("vi")
        assert idx_vi >= 0
        win.ribbon.lang_combo.setCurrentIndex(idx_vi)
        qapp.processEvents()
        assert win.ribbon.file_button.text() == "Tệp"
        assert win.status_bar.mode_text() == "Sẵn sàng"
        assert win.ribbon.command_button("home.autosum").text() == "Tổng tự động"
        assert win.ribbon.command_button("home.find").text() == "Tìm kiếm"
    finally:
        win.close()

    assert qt_warnings == []


def test_suite_shared_language_sync_and_cli_flags(
    qapp, isolated_i18n, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    appdata_dir, standard_rp = isolated_i18n

    # Standard appdata install syncs HMS-ESUITE\settings.json
    ecell_i18n.set_language("ko", standard_rp, persist=True)
    suite_settings = appdata_dir / "HMS-ESUITE" / "settings.json"
    assert suite_settings.is_file()
    assert json.loads(suite_settings.read_text(encoding="utf-8"))["language"] == "ko"

    # Fresh standard resolve inherits shared suite setting when local setting removed
    (standard_rp.settings_path).unlink(missing_ok=True)
    ecell_i18n._ACTIVE_LANGUAGE = None
    assert ecell_i18n.get_language(standard_rp) == "ko"

    # Portable / isolated RuntimePaths does NOT read or overwrite HMS-ESUITE\settings.json
    portable_dir = tmp_path / "portable_data"
    portable_rp = _make_rp(portable_dir, portable=True)
    ecell_i18n._ACTIVE_LANGUAGE = None
    assert ecell_i18n.get_language(portable_rp) == "vi"
    ecell_i18n.set_language("en", portable_rp, persist=True)
    assert json.loads(portable_rp.settings_path.read_text(encoding="utf-8"))["language"] == "en"
    assert json.loads(suite_settings.read_text(encoding="utf-8"))["language"] == "ko"

    # CLI --lang parser + environment override
    parser = _build_parser()
    args = parser.parse_args(["--lang", "ko", "--headless-check"])
    assert args.lang == "ko" and args.headless_check is True

    monkeypatch.setenv("HMS_ESUITE_LANG", "en")
    win = ExcelMainWindow(user_data_dir=tmp_path / "env_iso")
    try:
        assert win.ribbon.file_button.text() == "File"
    finally:
        win.close()


def test_directwrite_ribbon_widths_under_1200_all_languages_and_themes(tmp_path: Path) -> None:
    code = (
        "import os\n"
        "from PySide6.QtCore import Qt\n"
        "from PySide6.QtGui import QFontMetrics\n"
        "from PySide6.QtWidgets import QApplication\n"
        "from hms_excel.app import ExcelMainWindow\n"
        "app = QApplication([])\n"
        "for lang in ('vi', 'en', 'ko'):\n"
        "    for theme_name in ('colorful', 'white', 'dark'):\n"
        "        w = ExcelMainWindow(lang=lang, user_data_dir=os.path.join(r'" + str(tmp_path) + "', f'{lang}_{theme_name}'))\n"
        "        w.set_office_theme(theme_name, persist=False)\n"
        "        w.resize(1200, 760)\n"
        "        w.show()\n"
        "        w.ribbon.ensure_all_tabs_built()\n"
        "        max_w = w.ribbon.max_tab_content_width()\n"
        "        print('DW_MATRIX', lang, theme_name, max_w)\n"
        "        assert max_w <= 1200, f'Overflow {lang}/{theme_name}: {max_w}'\n"
        "        w.ribbon.set_pivot_context(True)\n"
        "        for lbl in list(w.ribbon.tab_labels()):\n"
        "            w.ribbon.select_tab(lbl)\n"
        "            app.processEvents()\n"
        "            tw = w.ribbon.minimumSizeHint().width()\n"
        "            assert tw <= 1200, f'Tab {lbl} overflow ({lang}/{theme_name}): {tw}'\n"
        "        for cid, btn in w.ribbon._command_buttons.items():\n"
        "            txt = btn.text()\n"
        "            if not txt:\n"
        "                continue\n"
        "            fm = QFontMetrics(btn.font())\n"
        "            ico = btn.iconSize().width() if btn.toolButtonStyle() == Qt.ToolButtonStyle.ToolButtonTextBesideIcon else 0\n"
        "            need = max(fm.horizontalAdvance(p) for p in txt.split('\\n'))\n"
        "            assert need <= btn.width() - ico - 4, f'Clip {lang}/{theme_name} {cid}: need={need}, w={btn.width()}'\n"
        "        w.close()\n"
    )
    env = dict(os.environ)
    env.pop("QT_QPA_PLATFORM", None)
    env.pop("HMS_ESUITE_LANG", None)
    env.pop("HMS_ECELL_LANG", None)
    proc = subprocess.run(
        [sys.executable, "-c", code],
        cwd=str(REPO_ROOT),
        env=env,
        capture_output=True,
        text=True,
        timeout=90,
    )
    assert proc.returncode == 0, proc.stdout + "\n" + proc.stderr
    for lang in ("vi", "en", "ko"):
        for theme_name in ("colorful", "white", "dark"):
            assert f"DW_MATRIX {lang} {theme_name} " in proc.stdout


def test_inno_setup_trilingual_configuration() -> None:
    isl = REPO_ROOT / "scripts" / "languages" / "Vietnamese.isl"
    iss = REPO_ROOT / "scripts" / "installer.iss"
    assert isl.is_file()
    raw_isl = isl.read_bytes()
    assert not raw_isl.startswith(b"\xef\xbb\xbf")

    iss_text = iss.read_text(encoding="utf-8")
    assert "[Languages]" in iss_text
    pos_vi = iss_text.index('Name: "vietnamese"')
    pos_en = iss_text.index('Name: "english"')
    pos_ko = iss_text.index('Name: "korean"')
    assert pos_vi < pos_en < pos_ko
    assert "vietnamese.GroupOsIntegration=" in iss_text
    assert "english.GroupOsIntegration=" in iss_text
    assert "korean.GroupOsIntegration=" in iss_text


def test_backstage_print_geometry_and_trilingual_labels(qapp, qt_warnings, isolated_i18n) -> None:
    appdata_dir, _rp = isolated_i18n
    win = ExcelMainWindow(user_data_dir=appdata_dir / "HMS-ECELL")
    try:
        win.resize(1240, 800)
        win.show()
        win.open_backstage("Print")
        qapp.processEvents()
        bs = win.backstage
        assert bs.print_from_spin.width() >= 90
        assert bs.print_to_spin.width() >= 90
        assert bs.print_what_combo.width() >= 200
        assert bs.print_margins_combo.itemText(bs.print_margins_combo.findData("normal")) == "Lề chuẩn"
        assert "Phạm vi:" in bs.print_range_label.text()
        assert "Trang 1 /" in bs.print_preview_widget.page_status_label.text()

        win.apply_language("en", persist=False)
        qapp.processEvents()
        assert bs.print_margins_combo.itemText(bs.print_margins_combo.findData("normal")) == "Normal Margins"
        assert "Range:" in bs.print_range_label.text()
        assert "Page 1 of" in bs.print_preview_widget.page_status_label.text()

        win.apply_language("ko", persist=False)
        qapp.processEvents()
        assert bs.print_margins_combo.itemText(bs.print_margins_combo.findData("normal")) == "표준 여백"
        assert "범위:" in bs.print_range_label.text()
    finally:
        win.close()
        assert qt_warnings == []
