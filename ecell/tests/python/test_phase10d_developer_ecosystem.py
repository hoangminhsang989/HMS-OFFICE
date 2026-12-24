"""End-to-end Phase 10D Developer Ecosystem tests (VBA Macro Editor, Form Controls, 32-bit XLL IPC, Office.js Pane)."""

from __future__ import annotations

import os
from pathlib import Path
import subprocess
import sys
import zipfile

from PySide6.QtCore import QEvent, Qt, QtMsgType, qInstallMessageHandler
from PySide6.QtGui import QMouseEvent
import pytest

from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.dialogs import OfficeJsTaskPane, VbaInspectorDialog, XllManagerDialog


@pytest.fixture()
def qt_warnings():
    warnings: list[str] = []

    def handler(mode, _ctx, msg):
        text = str(msg)
        if (
            "QFontDatabase: Cannot find font directory" in text
            or "This plugin does not support propagateSizeHints()" in text
        ):
            return
        if mode in (QtMsgType.QtWarningMsg, QtMsgType.QtCriticalMsg, QtMsgType.QtFatalMsg):
            warnings.append(text)

    prev = qInstallMessageHandler(handler)
    try:
        yield warnings
    finally:
        qInstallMessageHandler(prev)


def _click_canvas(canvas, pos) -> None:
    ev_press = QMouseEvent(
        QEvent.Type.MouseButtonPress,
        pos,
        pos,
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
    )
    canvas.mousePressEvent(ev_press)
    ev_rel = QMouseEvent(
        QEvent.Type.MouseButtonRelease,
        pos,
        pos,
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.NoButton,
        Qt.KeyboardModifier.NoModifier,
    )
    canvas.mouseReleaseEvent(ev_rel)


def test_phase10d_vba_macro_editor_and_persistence(qapp, tmp_path: Path, qt_warnings) -> None:
    bridge = WorkbookBridge()
    bridge.add_sheet("Summary", switch=False)
    dlg = VbaInspectorDialog(bridge)
    dlg.show()
    qapp.processEvents()

    dlg.module_name_edit.setText("LedgerBot")
    assert dlg.add_module() is True
    qapp.processEvents()

    dlg.source_edit.setPlainText(
        'Sub BuildSummary()\n'
        '    Range("A1:B2").Value = 25\n'
        '    Cells(3, 1).Formula = "=SUM(A1:B2)"\n'
        '    Worksheets("Summary").Range("B1").Value = Range("A1").Value + 5\n'
        '    Debug.Print "Macro ran cleanly"\n'
        'End Sub\n'
    )
    dlg.udf_name_edit.setText("BuildSummary")
    assert dlg.run_macro() is True
    qapp.processEvents()

    assert "Macro ran cleanly" in dlg.macro_output_edit.toPlainText()
    assert bridge.get_cell_value(0, 0, sheet="Sheet1") == 25.0
    assert bridge.get_cell_value(2, 0, sheet="Sheet1") == 100.0
    assert bridge.get_cell_value(0, 1, sheet="Summary") == 30.0

    # Atomic Ctrl+Z undo rolls back both sheets at once; Redo restores cleanly
    assert bridge.undo() is True
    assert bridge.get_cell_value(0, 0, sheet="Sheet1") is None
    assert bridge.get_cell_value(0, 1, sheet="Summary") is None
    assert bridge.redo() is True
    assert bridge.get_cell_value(2, 0, sheet="Sheet1") == 100.0
    assert bridge.get_cell_value(0, 1, sheet="Summary") == 30.0

    saved = tmp_path / "phase10d_vba_macro.xlsx"
    bridge.save_xlsx(saved)
    with zipfile.ZipFile(saved, "r") as zf:
        assert "customXml/hmsVbaModules.xml" in zf.namelist()

    b2 = WorkbookBridge()
    b2.open_file(str(saved))
    mods = b2.list_vba_modules()
    assert len(mods) == 1 and mods[0]["name"] == "LedgerBot"
    assert "Sub BuildSummary()" in b2.get_vba_module_source("LedgerBot")
    dlg.close()
    assert qt_warnings == []


def test_phase10d_form_controls_canvas_vml_and_ribbon(qapp, tmp_path: Path, qt_warnings) -> None:
    win = ExcelMainWindow()
    try:
        win.show()
        qapp.processEvents()
        bridge = win.bridge
        canvas = win.grid_canvas

        # Register VBA macro triggered by Button Form Control
        bridge.set_vba_source_module(
            "BtnMod",
            "Standard",
            'Sub FillFromBtn()\n    Range("C1").Value = 88\n    Debug.Print "ClickedButton"\nEnd Sub\n',
        )

        # Insert Button via Developer ribbon command and assign macro
        win.execute_command("developer.insert_control")
        qapp.processEvents()
        btn = canvas.selected_drawing()
        assert btn is not None and btn["kind"] == "form_control"
        bridge.update_form_control(int(btn["id"]), label="Run Macro", macro_name="FillFromBtn")
        bridge.update_drawing(int(btn["id"]), x=180.0, y=24.0, width=100.0, height=28.0)

        # Click Button directly on GridCanvas
        btn_rect = canvas.drawing_screen_rect(int(btn["id"]))
        assert btn_rect is not None
        _click_canvas(canvas, btn_rect.center())
        qapp.processEvents()
        assert bridge.get_cell_value(0, 2) == 88.0

        # Add CheckBox linked to D1, two OptionButtons linked to E1, and SpinButton linked to F1
        chk = bridge.add_form_control("checkbox", label="Active", x=180.0, y=64.0, width=110.0, height=24.0, linked_cell="$D$1")
        opt1 = bridge.add_form_control("option_button", label="Tier 1", x=180.0, y=96.0, width=110.0, height=24.0, linked_cell="$E$1")
        opt2 = bridge.add_form_control("option_button", label="Tier 2", x=180.0, y=126.0, width=110.0, height=24.0, linked_cell="$E$1")
        spin = bridge.add_form_control("spin_button", label="", x=310.0, y=64.0, width=36.0, height=48.0, linked_cell="$F$1", value=4, min_val=0, max_val=20, step=2)
        qapp.processEvents()

        _click_canvas(canvas, canvas.drawing_screen_rect(int(chk["id"])).center())
        _click_canvas(canvas, canvas.drawing_screen_rect(int(opt2["id"])).center())
        spin_rect = canvas.drawing_screen_rect(int(spin["id"]))
        assert spin_rect is not None
        # Top half increments (+2 -> 6), bottom half decrements (-2 -> 4)
        _click_canvas(canvas, spin_rect.topLeft() + (spin_rect.center() - spin_rect.topLeft()) * 0.5)
        assert bridge.get_cell_value(0, 3) is True
        assert bridge.get_cell_value(0, 4) == 2.0
        assert bridge.get_cell_value(0, 5) == 6.0

        _click_canvas(canvas, spin_rect.bottomRight() - (spin_rect.bottomRight() - spin_rect.center()) * 0.5)
        assert bridge.get_cell_value(0, 5) == 4.0

        # OptionButton mutual exclusion verified cleanly
        drws = {int(d["id"]): d for d in bridge.list_drawings()}
        assert drws[int(opt1["id"])]["checked"] is False
        assert drws[int(opt2["id"])]["checked"] is True

        # Undo SpinButton step back to 6.0
        assert bridge.undo() is True
        assert bridge.get_cell_value(0, 5) == 6.0

        # Save OOXML and verify pure VML FormControls without stray drawing1.xml
        out_xlsx = tmp_path / "phase10d_controls.xlsx"
        bridge.save_xlsx(out_xlsx)
        with zipfile.ZipFile(out_xlsx, "r") as zf:
            names = zf.namelist()
            assert "xl/drawings/vmlDrawing1.vml" in names
            assert "xl/drawings/drawing1.xml" not in names

        b_reopen = WorkbookBridge()
        b_reopen.open_file(str(out_xlsx))
        assert len(b_reopen.list_drawings()) == 5

        # Developer tab completeness & DirectWrite Ribbon layout width <= 1200 across key tabs
        dev_tab = next(t for t in win.spec.ribbon_tabs if t.id == "TabDeveloper")
        dev_cmd_ids = {c.id for g in dev_tab.groups for c in g.commands}
        assert {
            "developer.automation",
            "developer.record_macro",
            "developer.vba_inspector",
            "developer.insert_control",
            "developer.control_properties",
            "developer.xll_manager",
            "developer.officejs_pane",
            "developer.perf_stats",
        }.issubset(dev_cmd_ids)
        assert dev_cmd_ids.issubset(set(win._command_handlers.keys()))

        repo_root = Path(__file__).resolve().parents[2]
        wheel_stage = repo_root / "build" / "wheel_stage"
        if qapp.platformName() != "offscreen":
            for tab_lbl in ("Home", "Insert", "Data", "Developer"):
                win.ribbon.select_tab(tab_lbl)
                qapp.processEvents()
                assert win.ribbon.minimumSizeHint().width() <= 1200
                assert win.ribbon._stack.currentWidget().minimumSizeHint().width() <= 1200
        else:
            dw_env = {k: v for k, v in os.environ.items() if k != "QT_QPA_PLATFORM"}
            py_entries = [str(repo_root)]
            if wheel_stage.is_dir():
                py_entries.insert(0, str(wheel_stage))
            dw_env["PYTHONPATH"] = os.pathsep.join(py_entries)
            dw_probe = subprocess.run(
                [
                    sys.executable,
                    "-c",
                    (
                        "from PySide6.QtWidgets import QApplication\n"
                        "from hms_excel.app import ExcelMainWindow\n"
                        "app = QApplication([])\n"
                        "w = ExcelMainWindow()\n"
                        "for tab in ('Home', 'Insert', 'Data', 'Developer'):\n"
                        "    w.ribbon.select_tab(tab)\n"
                        "    app.processEvents()\n"
                        "    rw = w.ribbon.minimumSizeHint().width()\n"
                        "    dw = w.ribbon._stack.currentWidget().minimumSizeHint().width()\n"
                        "    assert rw <= 1200 and dw <= 1200, f'{tab} overflow: rw={rw}, dw={dw}'\n"
                        "w.close()\n"
                    ),
                ],
                env=dw_env,
                capture_output=True,
                text=True,
                timeout=30,
            )
            assert dw_probe.returncode == 0, dw_probe.stderr or dw_probe.stdout
    finally:
        win.close()
    assert qt_warnings == []


def test_phase10d_x86_xll_manager_dialog(qapp, tmp_path: Path, qt_warnings) -> None:
    vsdev = Path(r"C:\Program Files (x86)\Microsoft Visual Studio\18\BuildTools\Common7\Tools\VsDevCmd.bat")
    if not vsdev.exists():
        return
    repo_root = Path(__file__).resolve().parents[2]
    xlcall_lib = Path(os.environ.get("TEMP", str(tmp_path))) / "hms_xlcall32.lib"
    if not xlcall_lib.exists():
        build_host_bat = repo_root / "tools" / "xll_bridge32" / "build_x86_host.bat"
        st_host = subprocess.run(["cmd", "/c", str(build_host_bat)], capture_output=True, text=True, timeout=60)
        assert st_host.returncode == 0, st_host.stderr or st_host.stdout

    c_src = tmp_path / "ui_xll32.c"
    def_src = tmp_path / "ui_xll32.def"
    xll_out = tmp_path / "ui_xll32.xll"
    c_src.write_text(
        """#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <wchar.h>
#include <stdlib.h>
#include <string.h>

typedef struct { union { double num; wchar_t *str; int xbool; int err; int w; unsigned char raw[20]; } val; DWORD xltype; } XLOPER12;
__declspec(dllimport) int __stdcall Excel12v(int xlfn, XLOPER12 *operRes, int count, XLOPER12 *opers[]);
static wchar_t* s12(const wchar_t *s) { size_t n = wcslen(s); wchar_t *p = (wchar_t*)calloc(n+2, sizeof(wchar_t)); p[0]=(wchar_t)n; memcpy(p+1, s, n*sizeof(wchar_t)); return p; }
__declspec(dllexport) int __stdcall xlAutoOpen(void) {
    XLOPER12 xd={0}, o1={0}, o2={0}, o3={0}, o4={0}, o5={0}, r={0};
    xd.xltype = 0x100;
    Excel12v(0x4009, &xd, 0, NULL);
    o1.val.str = s12(L"X86Triple"); o1.xltype = 2;
    o2.val.str = s12(L"BB$");       o2.xltype = 2;
    o3.val.str = s12(L"X86Triple"); o3.xltype = 2;
    o4.val.str = s12(L"x");         o4.xltype = 2;
    o5.val.num = 1.0;               o5.xltype = 1;
    XLOPER12 *args[] = { &xd, &o1, &o2, &o3, &o4, &o5 };
    Excel12v(149, &r, 6, args);
    XLOPER12 nil={0}; nil.xltype = 0x100;
    XLOPER12 *fr[] = { &xd };
    Excel12v(0x4000, &nil, 1, fr);
    return 1;
}
__declspec(dllexport) double __stdcall X86Triple(double x) { return x * 3.0; }
""",
        encoding="utf-8",
    )
    def_src.write_text("LIBRARY ui_xll32\nEXPORTS\n    xlAutoOpen\n    X86Triple\n", encoding="utf-8")
    bat = tmp_path / "build_ui_xll32.bat"
    bat.write_text(
        f'@echo off\r\ncall "{vsdev}" -arch=x86 -host_arch=amd64 -no_logo\r\n'
        f'if errorlevel 1 exit /b 1\r\n'
        f'cl.exe /nologo /MT /O2 /LD "{c_src}" /Fe:"{xll_out}" /Fo:"{tmp_path / "ui_xll32.obj"}" '
        f'/link "{xlcall_lib}" /DEF:"{def_src}"\r\n',
        encoding="utf-8",
    )
    res = subprocess.run(["cmd", "/c", str(bat)], capture_output=True, text=True, timeout=60)
    assert res.returncode == 0, res.stderr or res.stdout

    bridge = WorkbookBridge()
    dlg = XllManagerDialog(bridge)
    assert dlg.load_addin_path(xll_out) is True
    qapp.processEvents()
    assert dlg.addins_table.rowCount() == 1
    assert dlg.addins_table.item(0, 1).text() == "x86 (32-bit IPC)"

    bridge.set_cell_input(0, 0, "=X86Triple(7)")
    assert bridge.get_cell_value(0, 0) == 21.0
    assert dlg.unload_selected() is True
    assert dlg.addins_table.rowCount() == 0
    dlg.close()
    assert qt_warnings == []


def test_phase10d_lightweight_officejs_pane_and_manifest(qapp, tmp_path: Path, qt_warnings) -> None:
    html_path = tmp_path / "taskpane.html"
    js_path = tmp_path / "taskpane.js"
    manifest_path = tmp_path / "manifest.xml"

    js_path.write_text(
        'Office.onReady((info) => {\n'
        '  console.log("Host:", info.host);\n'
        '});\n'
        'Excel.run(async (context) => {\n'
        '  const ws = context.workbook.worksheets.getActiveWorksheet();\n'
        '  const hdr = ws.getRange("A1:B1");\n'
        '  hdr.values = [["Item", "Amount"]];\n'
        '  hdr.format.font.bold = true;\n'
        '  hdr.format.fill.color = "#D9EAD3";\n'
        '  const rows = ws.getRange("A2:B3");\n'
        '  rows.values = [["Alpha", 120], ["Beta", 80]];\n'
        '  ws.tables.add("A1:B3", true);\n'
        '  const sumCell = ws.getRange("B4");\n'
        '  sumCell.formulas = [["=SUM(B2:B3)"]];\n'
        '  sumCell.load("values");\n'
        '  await context.sync();\n'
        '  console.log("LoadedSum=" + sumCell.values[0][0]);\n'
        '});\n',
        encoding="utf-8",
    )
    html_path.write_text(
        '<html><body><h2>Sales Add-In</h2><script src="taskpane.js"></script></body></html>',
        encoding="utf-8",
    )
    manifest_path.write_text(
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1">\n'
        '  <Id>12345678-1234-1234-1234-1234567890ab</Id>\n'
        '  <Version>1.2.0.0</Version>\n'
        '  <ProviderName>HMS Dev</ProviderName>\n'
        '  <DefaultLocale>en-US</DefaultLocale>\n'
        '  <DisplayName DefaultValue="Sales Helper"/>\n'
        '  <Description DefaultValue="Local test manifest"/>\n'
        '  <DefaultSettings><SourceLocation DefaultValue="taskpane.html"/></DefaultSettings>\n'
        '  <Permissions>ReadWriteDocument</Permissions>\n'
        '</OfficeApp>\n',
        encoding="utf-8",
    )

    bridge = WorkbookBridge()
    pane = OfficeJsTaskPane(bridge)
    info = pane.load_manifest_path(manifest_path)
    assert info is not None
    assert info.display_name == "Sales Helper"
    assert info.version == "1.2.0.0"

    res = pane.run_current_script()
    qapp.processEvents()
    assert res.ok is True, res.error
    assert bridge.get_cell_value(0, 0) == "Item"
    assert bridge.get_cell_value(3, 1) == 200.0
    assert len(bridge.list_tables()) == 1
    assert any("LoadedSum=200" in line for line in res.logs)

    # Single Undo rolls back the entire Excel.run batch atomically
    assert bridge.undo() is True
    assert bridge.get_cell_value(3, 1) is None
    assert len(bridge.list_tables()) == 0

    assert "PySide6.QtWebEngineCore" not in sys.modules
    assert "PySide6.QtWebEngineWidgets" not in sys.modules
    pane.close()

    # Verify manifest path-traversal blocking, multi-sync atomic single Undo, chained await, and timeout guard
    bad_manifest = tmp_path / "evil_manifest.xml"
    bad_manifest.write_text(
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1">\n'
        '  <DisplayName DefaultValue="Evil"/>\n'
        '  <DefaultSettings><SourceLocation DefaultValue="../secret.html"/></DefaultSettings>\n'
        '</OfficeApp>\n',
        encoding="utf-8",
    )
    from hms_excel.addins.officejs_runtime import OfficeJsRuntime, parse_office_manifest
    with pytest.raises(ValueError, match="escapes"):
        parse_office_manifest(bad_manifest)

    rt = OfficeJsRuntime(bridge)
    res_multi = rt.run_script(
        'Excel.run(async (ctx) => {\n'
        '  const ws = ctx.workbook.worksheets.getActiveWorksheet();\n'
        '  const c1 = ws.getRange("C1");\n'
        '  const c2 = ws.getRange("C2");\n'
        '  assert_pre = (c1.values === null);\n'
        '  c1.values = [[10]]; c2.values = [[15]];\n'
        '  await ctx.sync();\n'
        '  c1.load("values"); c2.load("values");\n'
        '  await ctx.sync();\n'
        '  const total = (await Promise.resolve(c1.values[0][0])) + (await Promise.resolve(c2.values[0][0]));\n'
        '  ws.getRange("C3").values = [[assert_pre ? total : -1]];\n'
        '  await ctx.sync();\n'
        '});\n'
    )
    assert res_multi.ok is True, res_multi.error
    assert res_multi.synced_batches == 3
    assert bridge.get_cell_value(2, 2) == 25.0
    # All 3 context.sync() calls inside Excel.run collapse into ONE Undo step
    assert bridge.undo() is True
    assert bridge.get_cell_value(0, 2) is None
    assert bridge.get_cell_value(2, 2) is None

    res_hang = rt.run_script("while (true) {}", timeout_ms=80)
    assert res_hang.ok is False and res_hang.error is not None

    # Form Control CheckBox with assigned macro rolls back both state and macro mutations in 1 Undo
    b_fc = WorkbookBridge()
    b_fc.set_vba_source_module("HookMod", "Standard", 'Sub OnToggle()\n    Range("B1").Value = 42\nEnd Sub\n')
    chk = b_fc.add_form_control("checkbox", label="Hook", linked_cell="$A$1", macro_name="OnToggle")
    b_fc.click_form_control(int(chk["id"]))
    assert b_fc.get_cell_value(0, 0) is True
    assert b_fc.get_cell_value(0, 1) == 42.0
    assert b_fc.undo() is True
    assert b_fc.get_cell_value(0, 0) is None
    assert b_fc.get_cell_value(0, 1) is None

    assert qt_warnings == []
