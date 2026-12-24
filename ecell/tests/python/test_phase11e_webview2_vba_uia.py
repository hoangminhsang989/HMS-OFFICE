"""Phase 11E tests: Edge WebView2 Task Pane, VBA Objects/Events/UserForm, ListBox/ComboBox, UIA, MiniToolbar, Themes."""

from __future__ import annotations

import json
import os
from pathlib import Path
import subprocess
import sys
import zipfile

from PySide6.QtCore import Qt, qInstallMessageHandler
from PySide6.QtGui import QAccessible
from PySide6.QtWidgets import QApplication, QCheckBox, QDialog, QLineEdit
import pytest

REPO_ROOT = Path(__file__).resolve().parents[2]


@pytest.fixture()
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    yield app


@pytest.fixture()
def qt_warnings():
    captured: list[str] = []

    def handler(msg_type, _ctx, msg):  # noqa: ANN001, ANN202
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
            captured.append(f"{name}: {msg}")

    prev = qInstallMessageHandler(handler)
    try:
        yield captured
    finally:
        qInstallMessageHandler(prev)


def _desktop_subproc_env() -> dict[str, str]:
    env = {k: v for k, v in os.environ.items() if k != "QT_QPA_PLATFORM"}
    py_entries = [str(REPO_ROOT)]
    wheel_stage = REPO_ROOT / "build" / "wheel_stage"
    if wheel_stage.exists():
        py_entries.insert(0, str(wheel_stage))
    old_pp = env.get("PYTHONPATH", "").strip()
    if old_pp:
        py_entries.append(old_pp)
    env["PYTHONPATH"] = os.pathsep.join(py_entries)
    return env


def test_phase11e_officejs_webview2_real_edge_dom_and_qjsengine_fallback(
    qapp, qt_warnings, tmp_path: Path
) -> None:
    from hms_excel.addins.officejs_webview2 import (
        find_edge_webview2_version,
        find_webview2_loader,
        is_webview2_available,
    )
    from hms_excel.bridge import WorkbookBridge
    from hms_excel.ui.dialogs.officejs_pane import OfficeJsTaskPane

    assert find_edge_webview2_version() is not None
    loader = find_webview2_loader()
    assert loader is not None and loader.exists()

    bridge = WorkbookBridge()
    if qapp.platformName().lower() == "offscreen":
        # Offscreen test runner must safely disable WebView2 and fall back cleanly to QJSEngine.
        assert is_webview2_available() is False
        pane = OfficeJsTaskPane(bridge)
        assert pane.backend_mode() == "qjsengine"
    else:
        assert is_webview2_available() is True
        pane = OfficeJsTaskPane(bridge)
        assert pane.backend_mode() == "webview2"

    addin_dir = tmp_path / "addin"
    addin_dir.mkdir(parents=True)
    html_file = addin_dir / "taskpane.html"
    html_file.write_text(
        """<!doctype html>
<html><body>
  <button id="applyBtn" onclick="window.__applyTest()">Apply</button>
  <script>
    window.__applyTest = async function() {
      await Excel.run(async (context) => {
        const ws = context.workbook.worksheets.getActiveWorksheet();
        ws.getRange("B2").values = [[777]];
        ws.getRange("C2").formulas = [["=B2*2"]];
        await context.sync();
      });
    };
  </script>
</body></html>""",
        encoding="utf-8",
    )
    manifest_file = addin_dir / "manifest.xml"
    manifest_file.write_text(
        """<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1" xsi:type="TaskPaneApp" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <Id>11111111-2222-3333-4444-555555555555</Id>
  <Version>1.0.0.0</Version>
  <DisplayName DefaultValue="HMS WebView2 Test Addin"/>
  <Description DefaultValue="Test Office.js Task Pane"/>
  <Permissions>ReadWriteDocument</Permissions>
  <DefaultSettings><SourceLocation DefaultValue="taskpane.html"/></DefaultSettings>
</OfficeApp>""",
        encoding="utf-8",
    )

    info = pane.load_manifest_path(manifest_file)
    assert info is not None and info.display_name == "HMS WebView2 Test Addin"

    # Regression: wrap_html_for_webview2 must reject root-relative src and case-variant </SCRIPT> breakouts
    from hms_excel.addins.officejs_runtime import wrap_html_for_webview2

    (addin_dir / "helper.js").write_text("var x='</SCRIPT><script>evil()';var y='</SCRIPT ><script>evil2()';", encoding="utf-8")
    wrapped_sec = wrap_html_for_webview2(
        '<html><head><script src="/escape.js"></script><script src="helper.js"></script></head><body></body></html>',
        manifest_dir=addin_dir,
    )
    assert "/escape.js" not in wrapped_sec
    assert "</SCRIPT><script>evil" not in wrapped_sec
    assert "</SCRIPT ><script>evil2" not in wrapped_sec
    assert r"<\/script>" in wrapped_sec
    assert r"<\/script >" in wrapped_sec

    pane.script_edit.setPlainText(
        """
Excel.run(async (ctx) => {
  const ws = ctx.workbook.worksheets.getActiveWorksheet();
  ws.getRange("A1").values = [[21]];
  ws.getRange("A2").formulas = [["=A1*2"]];
  await ctx.sync();
});
"""
    )
    res = pane.run_current_script(backend="qjsengine")
    assert res.ok, res.error
    assert bridge.get_cell_value(0, 0) == 21.0
    assert bridge.get_cell_value(1, 0) == 42.0
    pane.close()

    # Live native-desktop Edge WebView2 DOM -> Excel.run bridge + early-dispose UAF regression check
    wv_script = f"""
from pathlib import Path
from PySide6.QtWidgets import QApplication
from hms_excel.addins.officejs_webview2 import WebView2HostWidget, _LIVE_COM_HANDLERS
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.dialogs.officejs_pane import OfficeJsTaskPane

app = QApplication([])

# Regression: immediate dispose() during async COM init must NEVER crash (0xC0000005)
for _ in range(2):
    early = WebView2HostWidget()
    early.ensure_initialized()
    early.dispose()
    for _ in range(10):
        app.processEvents()

bridge = WorkbookBridge()
pane = OfficeJsTaskPane(bridge)
pane.resize(520, 420)
pane.show()
assert pane.backend_mode() == "webview2", f"backend={{pane.backend_mode()}}"
assert pane.wait_webview2_ready(30000), "WebView2 runtime did not become ready"
html_path = Path(r"{html_file}")
pane.load_html_addin(html_path.read_text(encoding="utf-8"), base_dir=html_path.parent)
assert pane.wait_webview2_navigation(6000), "WebView2 NavigateToString timed out"
pane.execute_webview2_script("document.getElementById('applyBtn').click();")
import time
deadline = time.monotonic() + 6.0
while time.monotonic() < deadline and (
    bridge.get_cell_value(1, 1) != 777.0 or pane.is_webview2_batch_active()
):
    app.processEvents()
    time.sleep(0.02)
assert bridge.get_cell_value(1, 1) == 777.0, f"B2={{bridge.get_cell_value(1, 1)!r}}"
assert bridge.get_cell_value(1, 2) == 1554.0, f"C2={{bridge.get_cell_value(1, 2)!r}}"
assert not pane.is_webview2_batch_active()
bridge.undo()
assert bridge.get_cell_value(1, 1) is None
res = pane.run_webview2_script("Excel.run(async (ctx) => {{ ctx.workbook.worksheets.getActiveWorksheet().getRange('D1').values = [[88]]; await ctx.sync(); }});")
assert res.ok, res.error
assert bridge.get_cell_value(0, 3) == 88.0
assert not pane.is_webview2_batch_active()
pane.close()
for _ in range(15):
    app.processEvents()
assert len(_LIVE_COM_HANDLERS) == 0, f"Leaked COM handlers: {{len(_LIVE_COM_HANDLERS)}}"
print("WV2_PHASE11E_OK")
"""
    proc = subprocess.run(
        [sys.executable, "-c", wv_script],
        cwd=str(REPO_ROOT),
        env=_desktop_subproc_env(),
        capture_output=True,
        text=True,
        timeout=75,
    )
    assert proc.returncode == 0, proc.stderr or proc.stdout
    assert "WV2_PHASE11E_OK" in proc.stdout
    assert not qt_warnings, f"Unexpected Qt warnings: {qt_warnings}"


def test_phase11e_vba_dictionary_collection_events_and_userform_ui(
    qapp, qt_warnings, tmp_path: Path
) -> None:
    from hms_excel.bridge import WorkbookBridge
    from hms_excel.ui.backstage import BackstageView
    from hms_excel.ui.dialogs.vba_inspector import VbaInspectorDialog

    bridge = WorkbookBridge()
    bridge.workbook.set_vba_source_module(
        "StdMod",
        "Standard",
        """
Sub FillCollections()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    d.Add "k1", 10
    d.Add "K2", 25
    Dim s As Long
    Dim keyVar As Variant
    For Each keyVar In d.Keys
        s = s + d.Item(keyVar)
    Next keyVar
    Range("A1").Value = s
    Range("A2").Value = d.Exists("K1")

    Dim c As New Collection
    c.Add "First", Key:="a"
    c.Add "Third", Key:="c"
    c.Add "Second", Key:="b", Before:=2
    Range("B1").Value = c.Count
    Range("B2").Value = c(2)
    Range("B3").Value = c("c")
End Sub

Sub BadCreateObj()
    Dim sh As Object
    Set sh = CreateObject("WScript.Shell")
End Sub
""",
    )
    bridge.run_vba_macro("FillCollections")
    assert bridge.get_cell_value(0, 0) == 35.0
    assert bridge.get_cell_value(1, 0) is True
    assert bridge.get_cell_value(0, 1) == 3.0
    assert bridge.get_cell_value(1, 1) == "Second"
    assert bridge.get_cell_value(2, 1) == "Third"

    with pytest.raises(ValueError, match="Security|blocked|External"):
        bridge.run_vba_macro("BadCreateObj")

    # Document events: safe by default (trusted_macros == False)
    bridge.workbook.set_vba_source_module(
        "Sheet1",
        "Document",
        """
Private Sub Workbook_Open()
    Worksheets(1).Range("E1").Value = "Opened"
End Sub

Private Sub Worksheet_Change(ByVal Target As Range)
    If Not Intersect(Target, Range("C1:C5")) Is Nothing Then
        Application.EnableEvents = False
        Range("F1").Value = Target.Address
        Application.EnableEvents = True
    End If
End Sub

Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    Application.EnableEvents = False
    Range("G1").Value = Target.Address
    Application.EnableEvents = True
End Sub
""",
    )
    assert bridge.trusted_macros is False
    bridge.set_cell_input(2, 2, "123")
    assert bridge.get_cell_value(0, 5) is None

    # Save & reload with trusted_macros disabled -> Workbook_Open does not auto-run
    xlsm_path = tmp_path / "events_test.xlsx"
    bridge.save_xlsx(xlsm_path)
    bridge.set_trusted_macros(True)
    bridge.new_workbook()
    assert bridge.trusted_macros is False  # Reset safely across workbooks

    bridge2 = WorkbookBridge()
    bridge2.set_trusted_macros(True)
    bridge2.load_xlsx(xlsm_path)
    assert bridge2.trusted_macros is False  # Untrusted load resets prior trust
    assert bridge2.get_cell_value(0, 4) is None

    # Explicit trusted load fires Workbook_Open & enables Backstage Options checkbox
    bridge2.load_xlsx(xlsm_path, trusted_macros=True)
    assert bridge2.trusted_macros is True
    assert bridge2.get_cell_value(0, 4) == "Opened"

    bs = BackstageView(bridge2)
    assert bs._stack.count() == len(bs._SECTIONS)
    assert bs.trusted_macros_chk.isChecked() is True
    bridge2.set_cell_input(2, 2, "999")
    assert bridge2.get_cell_value(0, 5) == "$C$3"
    bridge2.set_selection((4, 1), [(4, 1, 4, 1)])
    assert bridge2.get_cell_value(0, 6) == "$B$5"
    bs.close()

    # UserForm designer split, VbaInspectorDialog preview, interactive button click & Unload Me
    frm_source = """VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} InputForm
   Caption         =   "Order Entry"
   ClientHeight    =   3200
   ClientWidth     =   4800
   Begin MSForms.TextBox txtCustomer
      Caption      =   ""
   End
   Begin MSForms.CheckBox chkRush
      Caption      =   "Rush Order"
   End
   Begin MSForms.CommandButton btnSave
      Caption      =   "Save Order"
   End
End
Attribute VB_Name = "InputForm"
Private Sub UserForm_Initialize()
    txtCustomer.Value = "Acme"
End Sub
Public Sub btnSave_Click()
    Range("H1").Value = Me.txtCustomer.Value
    Range("H2").Value = Me.chkRush.Value
    Unload Me
End Sub
"""
    bridge.workbook.set_vba_source_module("InputForm", "UserForm", frm_source)
    inspector = VbaInspectorDialog(bridge)
    inspector.refresh()
    for row in range(inspector.module_list.count()):
        if "InputForm" in inspector.module_list.item(row).text():
            inspector.module_list.setCurrentRow(row)
            break
    assert inspector.preview_form_btn.isEnabled() is True
    form_dlg = inspector.open_selected_userform()
    assert form_dlg is not None
    txt = form_dlg.control_widget("txtCustomer")
    chk = form_dlg.control_widget("chkRush")
    btn = form_dlg.control_widget("btnSave")
    assert isinstance(txt, QLineEdit) and txt.text() == "Acme"
    assert isinstance(chk, QCheckBox)
    txt.setText("HMS Robotics")
    chk.setChecked(True)
    btn.click()
    assert bridge.get_cell_value(0, 7) == "HMS Robotics"
    assert bridge.get_cell_value(1, 7) is True
    assert form_dlg.result() == QDialog.DialogCode.Accepted
    form_dlg.close()
    inspector.close()
    assert not qt_warnings, f"Unexpected Qt warnings: {qt_warnings}"


def test_phase11e_form_controls_listbox_combobox_canvas_ooxml_and_excel_oracle(
    qapp, qt_warnings, tmp_path: Path
) -> None:
    from hms_excel.app import ExcelMainWindow
    from hms_excel.bridge import WorkbookBridge

    win = ExcelMainWindow()
    win.resize(1200, 760)
    b = win.bridge

    b.set_cell_input(0, 3, "Alpha")
    b.set_cell_input(1, 3, "Beta")
    b.set_cell_input(2, 3, "Gamma")

    lst = b.add_form_control(
        "list_box",
        name="ListRegion",
        x=40.0,
        y=60.0,
        width=130.0,
        height=74.0,
        linked_cell="$A$1",
        input_range="D1:D3",
        value=1,
    )
    cmb = b.add_form_control(
        "combo_box",
        name="ComboTier",
        x=200.0,
        y=60.0,
        width=130.0,
        height=24.0,
        linked_cell="$B$1",
        input_range="D1:D3",
        value=1,
    )
    b.set_cell_input(0, 2, "=INDEX(D1:D3, A1)")
    b.set_cell_input(1, 2, "=INDEX(D1:D3, B1)")

    # Menu helper exposes List Box & Combo Box items cleanly
    dev_menu = win.ribbon.command_button("developer.insert_control").menu()
    assert dev_menu is not None
    dev_menu.aboutToShow.emit()
    dev_labels = [act.text() for act in dev_menu.actions() if not act.isSeparator()]
    assert any("List Box" in lbl for lbl in dev_labels)
    assert any("Combo Box" in lbl for lbl in dev_labels)

    # Activate selections + non-blocking ComboBox popup verification
    b.click_form_control(int(lst["id"]), selected_index=2)
    b.click_form_control(int(cmb["id"]), selected_index=3)
    assert b.get_cell_value(0, 0) == 2.0
    assert b.get_cell_value(0, 1) == 3.0
    assert b.get_cell_value(0, 2) == "Beta"
    assert b.get_cell_value(1, 2) == "Gamma"

    # ComboBox popup menu helper opens non-blocking popup with resolved items
    popup = win.grid_canvas.open_form_combo_popup(
        cmb, win.grid_canvas.mapToGlobal(win.grid_canvas.rect().center())
    )
    qapp.processEvents()
    assert popup is not None and popup.isVisible()
    popup_texts = [a.text() for a in popup.actions()]
    assert popup_texts == ["Alpha", "Beta", "Gamma"]
    popup.close()

    # Undo/Redo linked cell updates cleanly
    b.undo()
    assert b.get_cell_value(0, 1) is None
    b.redo()
    assert b.get_cell_value(0, 1) == 3.0

    # Regression: Missing sheet in input_range must not crash resolve_form_control_items or GridCanvas paint
    bad_ctrl = b.add_form_control("combo_box", name="MissingRefCombo", input_range="MissingSheet!A1:A3", x=360.0, y=60.0)
    assert b.resolve_form_control_items(bad_ctrl) == []
    win.grid_canvas.grab()
    b.delete_drawing(int(bad_ctrl["id"]))

    # Save .xlsx and verify VML + roundtrip reload
    saved_xlsx = tmp_path / "phase11e_controls.xlsx"
    b.save_xlsx(saved_xlsx)
    with zipfile.ZipFile(saved_xlsx, "r") as zf:
        vml_text = zf.read("xl/drawings/vmlDrawing1.vml").decode("utf-8")
        assert 'ObjectType="List"' in vml_text
        assert 'ObjectType="Drop"' in vml_text
        assert "<x:FmlaRange>D1:D3</x:FmlaRange>" in vml_text
        assert "<x:Sel>2</x:Sel>" in vml_text
        assert "<x:Sel>3</x:Sel>" in vml_text

    reloaded = WorkbookBridge()
    reloaded.load_xlsx(saved_xlsx)
    drws = reloaded.list_drawings()
    assert len(drws) == 2
    assert drws[0]["control_kind"] == "list_box" and int(drws[0]["value"]) == 2
    assert drws[1]["control_kind"] == "combo_box" and int(drws[1]["value"]) == 3

    # Live EXCEL.EXE 16.0 oracle check on VML ListBox & ComboBox interoperability
    from tests.oracle.run_differential import excel_app, is_excel_com_available

    if is_excel_com_available():
        with excel_app() as xl:
            wb_com = xl.Workbooks.Open(str(saved_xlsx.resolve()), ReadOnly=True)
            try:
                ws_com = wb_com.Worksheets("Sheet1")
                assert int(ws_com.ListBoxes().Count) == 1
                assert int(ws_com.DropDowns().Count) == 1
                lb = ws_com.ListBoxes(1)
                dd = ws_com.DropDowns(1)
                assert int(lb.ListIndex) == 2
                assert "$D$1:$D$3" in str(lb.ListFillRange).replace("'", "") or "D1:D3" in str(lb.ListFillRange)
                assert str(lb.LinkedCell).replace("$", "") == "A1"
                assert int(dd.ListIndex) == 3
                assert str(dd.LinkedCell).replace("$", "") == "B1"
                assert str(ws_com.Range("C1").Value) == "Beta"
                assert str(ws_com.Range("C2").Value) == "Gamma"
            finally:
                wb_com.Close(False)

    win.close()
    assert not qt_warnings, f"Unexpected Qt warnings: {qt_warnings}"


def test_phase11e_uia_accessibility_mini_toolbar_and_theme_directwrite(
    qapp, qt_warnings, tmp_path: Path
) -> None:
    from hms_excel.app import ExcelMainWindow
    from hms_excel.ui.theme import get_palette

    ud_dir = tmp_path / "userdata"
    win = ExcelMainWindow(user_data_dir=ud_dir)
    win.resize(1200, 760)
    b = win.bridge

    b.set_cell_input(0, 0, "=10+5")
    b.set_selection((0, 0), [(0, 0, 0, 0)])
    win.sheet_tabs.add_sheet()
    qapp.processEvents()

    # 1. Windows UIA QAccessibleInterface adapters for Grid, FormulaBar, SheetTabs, Ribbon
    grid_acc = QAccessible.queryAccessibleInterface(win.grid_canvas)
    fb_acc = QAccessible.queryAccessibleInterface(win.formula_bar)
    tabs_acc = QAccessible.queryAccessibleInterface(win.sheet_tabs)
    rib_acc = QAccessible.queryAccessibleInterface(win.ribbon)

    assert grid_acc is not None and grid_acc.role() == QAccessible.Role.Table
    assert fb_acc is not None and fb_acc.role() == QAccessible.Role.Grouping
    assert fb_acc.childCount() == 2
    assert tabs_acc is not None and tabs_acc.role() == QAccessible.Role.PageTabList
    assert tabs_acc.text(QAccessible.Text.Value) == b.active_sheet()
    assert tabs_acc.childCount() >= 2
    assert rib_acc is not None and rib_acc.role() == QAccessible.Role.ToolBar
    assert rib_acc.childCount() >= 8

    # 2. Right-click MiniFormattingToolbar interaction + cleanup on menu close
    b.set_active_sheet("Sheet1")
    b.set_selection((0, 0), [(0, 0, 0, 0)])
    menu = win.grid_canvas.open_context_menu_at_active_cell()
    assert menu is not None
    qapp.processEvents()
    mt = win.grid_canvas.mini_toolbar()
    assert mt is not None and mt.isVisible()
    mt.bold_btn.click()
    mt.italic_btn.click()
    mt.underline_btn.click()
    style_after = b.get_cell_style(0, 0)
    assert style_after["font"]["bold"] is True
    assert style_after["font"]["italic"] is True
    assert style_after["font"]["underline"] == "single"
    menu.close()
    qapp.processEvents()
    assert not mt.isVisible()

    # Regression: Escape on GridCanvas dismisses MiniFormattingToolbar cleanly
    from PySide6.QtTest import QTest

    mt.show_near_point(win.grid_canvas.mapToGlobal(win.grid_canvas.rect().center()))
    assert mt.isVisible()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Escape)
    assert not mt.isVisible()

    # 3. Office Theme runtime switcher via VISIBLE Backstage Options page + persistence in ui_prefs.json
    win.open_backstage("Options")
    bs = win.backstage
    assert bs._stack.count() == len(bs._SECTIONS)
    bs.select_section("Options")
    vis_combos = bs._stack.currentWidget().findChildren(type(bs.office_theme_combo))
    assert bs.office_theme_combo in vis_combos
    for idx in range(bs.office_theme_combo.count()):
        if bs.office_theme_combo.itemData(idx) == "dark":
            bs.office_theme_combo.setCurrentIndex(idx)
            break
    assert win.office_theme() == "dark"
    assert get_palette().grid_bg == "#1E1E1E"
    prefs = json.loads((ud_dir / "ui_prefs.json").read_text(encoding="utf-8"))
    assert prefs["office_theme"] == "dark"
    win.close()

    win2 = ExcelMainWindow(user_data_dir=ud_dir)
    assert win2.office_theme() == "dark"
    assert get_palette().is_dark is True
    win2.set_office_theme("white", persist=True)
    assert win2.office_theme() == "white"
    assert get_palette().ribbon_header_bg == "#FFFFFF"
    win2.set_office_theme("colorful", persist=True)
    win2.close()

    # 4. Native Windows DirectWrite Ribbon width check (<= 1200px) across all tabs & all 3 themes
    dw_script = """
from PySide6.QtWidgets import QApplication
from hms_excel.app import ExcelMainWindow

app = QApplication([])
w = ExcelMainWindow()
w.resize(1200, 760)
tabs = ["Home", "Insert", "Page Layout", "Formulas", "Data", "Review", "View", "Developer"]
for theme_name in ("colorful", "white", "dark"):
    w.set_office_theme(theme_name, persist=False)
    for tab in tabs:
        w.ribbon.select_tab(tab)
        app.processEvents()
        rw = w.ribbon.minimumSizeHint().width()
        pw = w.ribbon._stack.currentWidget().minimumSizeHint().width()
        assert rw <= 1200 and pw <= 1200, f"Theme={theme_name} Tab={tab} overflow: rw={rw}, pw={pw}"
w.close()
print("DIRECTWRITE_THEMES_OK")
"""
    proc = subprocess.run(
        [sys.executable, "-c", dw_script],
        cwd=str(REPO_ROOT),
        env=_desktop_subproc_env(),
        capture_output=True,
        text=True,
        timeout=45,
    )
    assert proc.returncode == 0, proc.stderr or proc.stdout
    assert "DIRECTWRITE_THEMES_OK" in proc.stdout
    assert not qt_warnings, f"Unexpected Qt warnings: {qt_warnings}"
