"""Tests for HMS-ECELL brand artwork, app/filetype .ico assets, wizard BMPs, and Fluent SVG icons."""

from __future__ import annotations

import xml.etree.ElementTree as ET
from pathlib import Path

from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[2]
RESOURCES_DIR = REPO_ROOT / "resources"
ICONS_DIR = RESOURCES_DIR / "icons"
FILETYPES_DIR = ICONS_DIR / "filetypes"
BRANDING_DIR = RESOURCES_DIR / "branding"

FILETYPE_ICON_NAMES: tuple[str, ...] = (
    "hms_xlsx.ico",
    "hms_xlsm.ico",
    "hms_xltx.ico",
    "hms_xltm.ico",
    "hms_xlsb.ico",
    "hms_xls.ico",
    "hms_ods.ico",
    "hms_csv.ico",
)


def _ico_sizes(path: Path) -> set[tuple[int, int]]:
    with Image.open(path) as img:
        sizes: set[tuple[int, int]] = set(img.info.get("sizes") or ())
        if not sizes:
            sizes.add(img.size)
        for s in sorted(sizes):
            img.size = s
            img.load()
        return sizes


def test_brand_assets_and_zero_legacy_office_icos() -> None:
    legacy = (
        list(ICONS_DIR.glob("excel_*.ico"))
        + list(ICONS_DIR.glob("xlicons_*.ico"))
        + ([ICONS_DIR / "icon_index.json"] if (ICONS_DIR / "icon_index.json").exists() else [])
    )
    assert legacy == [], f"Legacy Office assets still present: {legacy}"

    app_ico = ICONS_DIR / "hms_ecell.ico"
    assert app_ico.is_file(), "Missing primary HMS-ECELL application .ico"
    app_sizes = _ico_sizes(app_ico)
    for required in ((16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)):
        assert required in app_sizes, f"hms_ecell.ico missing size {required}, got {app_sizes}"

    for fname in FILETYPE_ICON_NAMES:
        ft_path = FILETYPES_DIR / fname
        assert ft_path.is_file(), f"Missing filetype icon: {ft_path}"
        ft_sizes = _ico_sizes(ft_path)
        for required in ((16, 16), (32, 32), (48, 48), (256, 256)):
            assert required in ft_sizes, f"{fname} missing size {required}, got {ft_sizes}"

    sidebar_bmp = BRANDING_DIR / "wizard_sidebar.bmp"
    small_bmp = BRANDING_DIR / "wizard_small.bmp"
    assert sidebar_bmp.is_file() and small_bmp.is_file()
    with Image.open(sidebar_bmp) as im_side:
        assert im_side.format == "BMP"
        assert im_side.size == (164, 314)
        assert im_side.mode == "RGB"
    with Image.open(small_bmp) as im_small:
        assert im_small.format == "BMP"
        assert im_small.size == (55, 55)
        assert im_small.mode == "RGB"

    for svg_name in ("hms_ecell_mark.svg", "hms_ecell_hero.svg", "tpl_blank.svg", "tpl_budget.svg", "tpl_invoice.svg"):
        svg_path = BRANDING_DIR / svg_name
        assert svg_path.is_file(), f"Missing brand SVG: {svg_path}"
        root = ET.fromstring(svg_path.read_text(encoding="utf-8"))
        assert root.tag.endswith("svg"), svg_name


def _collect_all_spec_icon_keys() -> set[str]:
    import json

    rc = json.loads((REPO_ROOT / "data" / "excel_spec" / "ribbon_commands.json").read_text(encoding="utf-8"))
    keys: set[str] = {"file_new", "file_open", "quick_print"}

    def _walk(node: object) -> None:
        if isinstance(node, dict):
            ik = node.get("icon_key")
            if isinstance(ik, str) and ik.strip():
                keys.add(ik.strip())
            for v in node.values():
                _walk(v)
        elif isinstance(node, list):
            for v in node:
                _walk(v)

    _walk(rc)
    return keys


def _icon_ink_bounds(icon: object, size: int) -> tuple[int, tuple[int, int, int, int] | None]:
    pm = icon.pixmap(size, size)  # type: ignore[attr-defined]
    im = pm.toImage()
    non_zero = 0
    colors: set[tuple[int, int, int]] = set()
    for y in range(im.height()):
        for x in range(im.width()):
            px = im.pixelColor(x, y)
            if px.alpha() > 16:
                non_zero += 1
                colors.add((px.red(), px.green(), px.blue()))
    first_c = next(iter(colors)) if colors else None
    return non_zero, (first_c[0], first_c[1], first_c[2], len(colors)) if first_c else None


def test_every_ribbon_and_qat_icon_key_has_dedicated_svg() -> None:
    from PySide6.QtWidgets import QApplication
    from hms_excel.ui.icon_engine import render_command_icon, svg_path_for_key

    _app = QApplication.instance() or QApplication([])
    expected_keys = _collect_all_spec_icon_keys()
    assert len(expected_keys) >= 163

    cmd_svg_dir = ICONS_DIR / "commands"
    assert (cmd_svg_dir / "_fallback.svg").is_file()

    for key in sorted(expected_keys):
        svg_file = svg_path_for_key(key)
        assert svg_file is not None and svg_file.is_file(), f"Missing SVG for icon_key={key!r}"
        svg_text = svg_file.read_text(encoding="utf-8")
        assert "<text" not in svg_text.lower(), f"SVG for {key!r} must use vector paths, not <text>"
        root = ET.fromstring(svg_text)
        assert root.tag.endswith("svg"), key
        ico = render_command_icon(key, size=20)
        assert not ico.isNull(), key
        ink, _ = _icon_ink_bounds(ico, 20)
        assert ink > 8, f"Expected visible SVG ink for {key!r}, got {ink}"


def test_icon_engine_themes_hidpi_indicator_zero_and_fallback(monkeypatch: object) -> None:
    import os
    from PySide6.QtGui import QPainter
    from PySide6.QtWidgets import QApplication
    from hms_excel.ui.ribbon import make_command_icon
    from hms_excel.ui.icon_engine import render_command_icon

    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    _app = QApplication.instance() or QApplication([])

    def _forbid_draw_text(*_args: object, **_kwargs: object) -> None:
        raise AssertionError("QPainter.drawText must never be called for icons")

    monkeypatch.setattr(QPainter, "drawText", _forbid_draw_text)  # type: ignore[attr-defined]

    # HiDPI 1x + 2x coverage
    ico_large = make_command_icon("paste", size=32)
    assert not ico_large.isNull()
    assert any(sz.width() >= 32 for sz in ico_large.availableSizes())

    # 0x000000 black indicator must NOT fall back to red/yellow!
    ico_black_fill = render_command_icon("fill_color", indicator_rgb=0x000000)
    ico_none_fill = render_command_icon("fill_color", indicator_rgb=None)
    im_black = ico_black_fill.pixmap(20, 20).toImage()
    im_none = ico_none_fill.pixmap(20, 20).toImage()
    bottom_black = [
        im_black.pixelColor(x, y)
        for y in range(im_black.height() - 5, im_black.height() - 1)
        for x in range(5, 15)
    ]
    bottom_none = [
        im_none.pixelColor(x, y)
        for y in range(im_none.height() - 5, im_none.height() - 1)
        for x in range(5, 15)
    ]
    assert any(c.alpha() > 200 and c.red() == 0 and c.green() == 0 and c.blue() == 0 for c in bottom_black)
    assert bottom_black != bottom_none

    # Light vs dark / theme contrast
    c_light = render_command_icon("pivot_table", light=False, theme_name="colorful")
    c_dark = render_command_icon("pivot_table", light=True, theme_name="dark")
    c_white = render_command_icon("pivot_table", light=False, theme_name="white")
    assert c_light.pixmap(20, 20).toImage() != c_dark.pixmap(20, 20).toImage()
    assert not c_white.isNull()

    # Unknown & empty key graceful fallback
    for bad in ("", "unknown_brand_new_key_xyz"):
        fb = make_command_icon(bad)
        assert not fb.isNull()
        ink, _ = _icon_ink_bounds(fb, 20)
        assert ink > 8

    # Cache clears both QIcon dict and _read_svg_text LRU, and defaults light=True to colorful QAT
    from hms_excel.ui import icon_engine as ie

    ico_qat_default = render_command_icon("undo", light=True)
    ico_qat_colorful = render_command_icon("undo", light=True, theme_name="colorful")
    assert ico_qat_default.pixmap(20, 20).toImage() == ico_qat_colorful.pixmap(20, 20).toImage()

    ie.clear_icon_cache()
    assert len(ie._ICON_CACHE) == 0
    assert ie._read_svg_text.cache_info().currsize == 0
    assert ie._command_svg_map.cache_info().currsize == 0
    assert ie._commands_dir.cache_info().currsize == 0

    monkeypatch.setattr(ie, "_MAX_ICON_CACHE", 2)
    ie.render_command_icon("undo", size=20)
    ie.render_command_icon("redo", size=20)
    ie.render_command_icon("undo", size=20)  # promote "undo" as MRU
    ie.render_command_icon("paste", size=20)  # must evict "redo", keep "undo" + "paste"
    cached_keys = [k[0] for k in ie._ICON_CACHE]
    assert cached_keys == ["undo", "paste"], cached_keys
    ie.clear_icon_cache()


def test_ui_branding_integration_backstage_help_and_window_icons() -> None:
    import os
    from PySide6.QtCore import Qt
    from PySide6.QtWidgets import QApplication, QLabel
    from hms_excel.app import ExcelMainWindow
    from hms_excel.spec_loader import SpecLoader
    from hms_excel.ui.ribbon import resolve_app_icon_path

    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    app = QApplication.instance() or QApplication([])
    SpecLoader.clear_cache()
    spec = SpecLoader.default()
    assert spec.app_icon == "resources/icons/hms_ecell.ico"
    ico_path = resolve_app_icon_path(spec)
    assert ico_path is not None and ico_path.name == "hms_ecell.ico"

    win = ExcelMainWindow()
    try:
        win.resize(1200, 760)
        assert not win.windowIcon().isNull()
        assert not app.windowIcon().isNull()

        ribbon_icon_lbl = win.ribbon.findChild(QLabel, "ribbon_app_icon")
        assert ribbon_icon_lbl is not None
        assert not ribbon_icon_lbl.pixmap().isNull()
        assert win.ribbon.app_icon().pixmap(ribbon_icon_lbl.pixmap().size(), 2.0).devicePixelRatio() == 2.0

        import subprocess, sys
        scale_env = dict(os.environ)
        scale_env["QT_QPA_PLATFORM"] = "offscreen"
        scale_env["QT_SCALE_FACTOR"] = "2"
        scale_env["PYTHONPATH"] = str(REPO_ROOT)
        hidpi_chk = subprocess.run(
            [
                sys.executable,
                "-c",
                "from PySide6.QtWidgets import QApplication, QLabel; "
                "from hms_excel.ui.ribbon import ExcelRibbon; "
                "app = QApplication([]); r = ExcelRibbon(); "
                "lbl = r.findChild(QLabel, 'ribbon_app_icon'); "
                "pm = lbl.pixmap(); "
                "assert pm.devicePixelRatio() == 2.0 and pm.width() >= 36, (pm.size(), pm.devicePixelRatio())",
            ],
            cwd=str(REPO_ROOT),
            env=scale_env,
            capture_output=True,
            text=True,
            timeout=15,
        )
        assert hidpi_chk.returncode == 0, hidpi_chk.stderr or hidpi_chk.stdout

        bs = win.backstage
        win.open_backstage("Info")
        app.processEvents()
        assert win.minimumSizeHint().height() <= 760, win.minimumSizeHint()
        assert win.height() <= 760, win.size()

        assert not bs.brand_logo_label.pixmap().isNull()
        assert not bs.backstage_hero_banner.pixmap().isNull()
        assert (bs.backstage_hero_banner.width(), bs.backstage_hero_banner.height()) == (480, 104)
        assert bs.templates_list.count() >= 3
        tpl_ids = [bs.templates_list.item(idx).data(Qt.ItemDataRole.UserRole) for idx in range(bs.templates_list.count())]
        assert "blank_workbook" in tpl_ids
        for idx in range(bs.templates_list.count()):
            assert not bs.templates_list.item(idx).icon().isNull()
        assert not bs.new_workbook_btn.icon().isNull()

        bs.select_section("Options")
        app.processEvents()
        assert win.minimumSizeHint().height() <= 760, win.minimumSizeHint()

        for theme_name in ("colorful", "white", "dark"):
            win.set_office_theme(theme_name, persist=False)
            app.processEvents()
            assert not bs.brand_logo_label.pixmap().isNull()
            assert not bs.backstage_hero_banner.pixmap().isNull()

        hd = win.open_help_dialog("about")
        assert not hd.windowIcon().isNull()
        assert not hd.about_hero_banner.pixmap().isNull()
        assert (hd.about_hero_banner.width(), hd.about_hero_banner.height()) == (480, 104)
        assert not hasattr(hd, "about_brand_logo")
        hd.close()

        from hms_excel.ui.dialogs.help_dialog import HelpDialog
        standalone_hd = HelpDialog("shortcuts")
        assert not standalone_hd.windowIcon().isNull()
        standalone_hd.close()
    finally:
        win.close()


def test_directwrite_nine_tabs_and_themes_under_1200() -> None:
    import os
    import subprocess
    import sys

    probe_code = "\n".join(
        [
            "import sys",
            "from PySide6.QtWidgets import QApplication",
            "from hms_excel.app import ExcelMainWindow",
            "app = QApplication([])",
            "assert app.platformName() != 'offscreen', app.platformName()",
            "w = ExcelMainWindow()",
            "tabs = [b.text() for b in w.ribbon._tab_buttons]",
            "assert len(tabs) >= 9, tabs",
            "for th in ('colorful', 'white', 'dark'):",
            "    w.set_office_theme(th, persist=False)",
            "    for t in tabs:",
            "        w.ribbon.select_tab(t)",
            "        app.processEvents()",
            "        rw = w.ribbon.minimumSizeHint().width()",
            "        dw = w.ribbon._stack.currentWidget().minimumSizeHint().width()",
            "        assert rw <= 1200 and dw <= 1200, f'{th}/{t}: {rw}, {dw}'",
            "w.close()",
        ]
    )
    env = {k: v for k, v in os.environ.items() if k != "QT_QPA_PLATFORM"}
    env["PYTHONPATH"] = str(REPO_ROOT)
    proc = subprocess.run(
        [sys.executable, "-c", probe_code],
        cwd=str(REPO_ROOT),
        env=env,
        capture_output=True,
        text=True,
        timeout=45,
    )
    assert proc.returncode == 0, proc.stderr or proc.stdout


def test_os_integration_per_extension_icons_and_packaging_specs() -> None:
    import ast
    import uuid
    import winreg

    from hms_excel.os_integration import (
        EXTENSION_METADATA,
        SUPPORTED_EXTENSIONS,
        _delete_reg_tree_if_exists,
        register_file_associations,
        resolve_icon_path,
        unregister_file_associations,
    )

    app_ico = Path(resolve_icon_path())
    assert app_ico.name == "hms_ecell.ico"
    assert app_ico.is_file()
    assert Path(resolve_icon_path(".unknown")).name == "hms_ecell.ico"

    for ext in SUPPORTED_EXTENSIONS:
        ext_ico = Path(resolve_icon_path(ext))
        expected_name = f"hms_{ext.lstrip('.').lower()}.ico"
        assert ext_ico.name == expected_name, f"{ext} -> {ext_ico}"
        assert ext_ico.parent.name == "filetypes"
        assert ext_ico.is_file()
        assert Path(resolve_icon_path(ext.lstrip(".").upper())) == ext_ico

    test_root = rf"Software\HMS-ECELL-BrandTest-{uuid.uuid4().hex[:8]}"
    base_subkey = rf"{test_root}\Classes"
    try:
        register_file_associations(
            command_path=r'"C:\Apps\HMS-ECELL\hms-ecell.exe" "%1"',
            icon_path=None,
            scope="user",
            base_subkey=base_subkey,
        )
        for ext, (progid, _desc) in EXTENSION_METADATA.items():
            with winreg.OpenKeyEx(
                winreg.HKEY_CURRENT_USER,
                f"{base_subkey}\\{progid}\\DefaultIcon",
                0,
                winreg.KEY_READ,
            ) as k:
                val, _ = winreg.QueryValueEx(k, "")
            expected_ico = Path(resolve_icon_path(ext))
            assert val == f'"{expected_ico}",0', f"{ext}: {val}"

        with winreg.OpenKeyEx(
            winreg.HKEY_CURRENT_USER,
            f"{base_subkey}\\Applications\\hms-ecell.exe\\DefaultIcon",
            0,
            winreg.KEY_READ,
        ) as k:
            app_val, _ = winreg.QueryValueEx(k, "")
        assert app_val == f'"{app_ico}",0'

        unregister_file_associations(scope="user", base_subkey=base_subkey)

        custom_ico = r"C:\Custom\override.ico"
        register_file_associations(
            command_path=r'"C:\Apps\HMS-ECELL\hms-ecell.exe" "%1"',
            icon_path=custom_ico,
            scope="user",
            base_subkey=base_subkey,
        )
        with winreg.OpenKeyEx(
            winreg.HKEY_CURRENT_USER,
            f"{base_subkey}\\HMS-ECELL.xlsx\\DefaultIcon",
            0,
            winreg.KEY_READ,
        ) as k:
            override_val, _ = winreg.QueryValueEx(k, "")
        assert override_val == f'"{custom_ico}",0'
        unregister_file_associations(scope="user", base_subkey=base_subkey)
    finally:
        _delete_reg_tree_if_exists(winreg.HKEY_CURRENT_USER, test_root)

    spec_path = REPO_ROOT / "hms_excel.spec"
    spec_text = spec_path.read_text(encoding="utf-8")
    assert "excel_257.ico" not in spec_text
    assert '"hms_ecell.ico"' in spec_text
    assert '"resources/branding"' in spec_text

    spec_ast = ast.parse(spec_text, filename=str(spec_path))
    assigns: dict[str, ast.AST] = {}
    for node in spec_ast.body:
        if isinstance(node, ast.Assign) and len(node.targets) == 1 and isinstance(node.targets[0], ast.Name):
            assigns[node.targets[0].id] = node.value

    excludes_vals = [
        elt.value for elt in assigns["excludes"].elts if isinstance(elt, ast.Constant) and isinstance(elt.value, str)
    ]
    hidden_vals = [
        elt.value
        for elt in assigns["hiddenimports"].elts
        if isinstance(elt, ast.Constant) and isinstance(elt.value, str)
    ]
    drop_frags = [
        elt.value
        for elt in assigns["_DROP_BINARY_FRAGMENTS"].elts
        if isinstance(elt, ast.Constant) and isinstance(elt.value, str)
    ]
    assert "PySide6.QtSvg" not in excludes_vals
    assert "PySide6.QtSvg" in hidden_vals
    assert "PySide6.QtSvgWidgets" in excludes_vals
    assert "PIL" in excludes_vals
    assert "PySide6.QtWebEngineCore" in excludes_vals
    assert "qt6svg" not in drop_frags
    assert "qsvg" not in drop_frags

    iss_text = (REPO_ROOT / "scripts" / "installer.iss").read_text(encoding="utf-8")
    assert "excel_257.ico" not in iss_text
    assert r"SetupIconFile=..\resources\icons\hms_ecell.ico" in iss_text
    assert r"WizardImageFile=..\resources\branding\wizard_sidebar.bmp" in iss_text
    assert r"WizardSmallImageFile=..\resources\branding\wizard_small.bmp" in iss_text


def test_ui_brand_copy_uses_hms_ecell_everywhere(monkeypatch: object) -> None:
    import os
    from PySide6.QtWidgets import QApplication, QLabel, QMessageBox
    from hms_excel.app import ExcelMainWindow
    from hms_excel.spec_loader import SpecLoader
    from hms_excel.ui.dialogs.help_dialog import HelpDialog
    from hms_excel.ui.dialogs.officejs_pane import OfficeJsTaskPane
    from hms_excel.ui.dialogs.power_query_dialog import PowerQueryDialog
    from hms_excel.ui.dialogs.text_to_columns import TextToColumnsDialog
    from hms_excel.ui.dialogs.xll_manager import XllManagerDialog

    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    _app = QApplication.instance() or QApplication([])

    SpecLoader.clear_cache()
    spec = SpecLoader.default()
    dev_tab = next(t for t in spec.ribbon_tabs if t.id == "TabDeveloper")
    dev_labels = [c.label for g in dev_tab.groups for c in g.commands]
    assert "XLL Add-Ins" in dev_labels
    assert "Web Add-Ins" in dev_labels
    assert all("excel" not in lbl.lower() and "office" not in lbl.lower() for lbl in dev_labels), dev_labels
    dev_tips = [c.tooltip for g in dev_tab.groups for c in g.commands]
    assert all("office" not in tip.lower() and "excel" not in tip.lower() for tip in dev_tips), dev_tips

    tbl_tab = next(t for t in spec.contextual_tabs if t.id == "TabTableDesign")
    tbl_tips = [c.tooltip for g in tbl_tab.groups for c in g.commands]
    assert all("excel" not in tip.lower() for tip in tbl_tips), tbl_tips

    hd = HelpDialog("about")
    try:
        about_texts = " ".join(lbl.text() for lbl in hd.findChildren(QLabel))
        assert "Microsoft" not in about_texts
        assert "Office 16" not in about_texts
    finally:
        hd.close()

    win = ExcelMainWindow()
    bridge = win.bridge
    try:
        bs_labels = [lbl.text() for lbl in win.backstage.findChildren(QLabel)]
        assert "Giao diện ứng dụng:" in bs_labels
        assert "Office Theme:" not in bs_labels
        win.set_office_theme("white", persist=False)
        assert "Giao diện:" in win.status_bar._notice_label.text() if hasattr(win.status_bar, "_notice_label") else True

        bridge.set_selection((0, 0), [(0, 0, 1, 1)])
        ttc = TextToColumnsDialog(bridge)
        try:
            assert "HMS-ECELL" in ttc.status_label.text()
            assert "Microsoft Excel" not in ttc.status_label.text()
        finally:
            ttc.close()

        pq = PowerQueryDialog(bridge)
        try:
            assert "Microsoft" not in pq.create_table_chk.text()
            assert "Excel" not in pq.create_table_chk.text()
            assert "Excel" not in pq.excel_m_chk.text()
            kinds = [pq.kind_combo.itemText(i) for i in range(pq.kind_combo.count())]
            assert all("Excel" not in k for k in kinds), kinds
        finally:
            pq.close()

        xll = XllManagerDialog(bridge)
        try:
            assert "HMS-ECELL" in xll.windowTitle()
            assert "Excel" not in xll.windowTitle()
        finally:
            xll.close()

        pane = OfficeJsTaskPane(bridge)
        try:
            assert "Microsoft" not in pane.manifest_summary_label.text()
            assert "HMS-ECELL" in pane.windowTitle()
            assert "Office.js Add-In" not in pane.windowTitle()
        finally:
            pane.close()

        # Data Validation default error popup title must be HMS-ECELL, not Microsoft Excel
        captured_titles: list[str] = []

        def _fake_show(msg_box: QMessageBox) -> None:
            captured_titles.append(msg_box.windowTitle())

        def _fake_exec(msg_box: QMessageBox) -> int:
            captured_titles.append(msg_box.windowTitle())
            return int(QMessageBox.StandardButton.Cancel)

        monkeypatch.setattr(QMessageBox, "show", _fake_show)  # type: ignore[attr-defined]
        monkeypatch.setattr(QMessageBox, "exec", _fake_exec)  # type: ignore[attr-defined]
        monkeypatch.setattr(
            bridge,
            "validate_cell_input",
            lambda _r, _c, _t: {"valid": False, "show_error": True, "alert_style": "stop"},
        )
        assert win.grid_canvas._validate_before_commit(0, 0, "99") is False
        assert captured_titles == ["HMS-ECELL"], captured_titles
    finally:
        alert_box = getattr(win.grid_canvas, "_active_validation_alert_box", None)
        if alert_box is not None:
            alert_box.close()
        win.set_office_theme("colorful", persist=False)
        win.close()


