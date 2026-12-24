"""Phase 12B tests: R1C1 mode, Iterative Calc, What-If/Consolidate/Forecast/External Links, M365 functions, DirectWrite, and COM."""

from __future__ import annotations

import os
from pathlib import Path
import subprocess
import sys

from PySide6.QtCore import Qt, qInstallMessageHandler
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QMenu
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
            captured.append(f"{name}: {msg}")

    prev = qInstallMessageHandler(handler)
    try:
        yield captured
    finally:
        qInstallMessageHandler(prev)


def test_phase12b_r1c1_iteration_ui_f4_namebox_and_headers(
    qapp, qt_warnings, tmp_path: Path
) -> None:
    from hms_excel.app import ExcelMainWindow
    from hms_excel.runtime_paths import resolve_runtime_paths

    rt_dir = tmp_path / "app_cfg"
    rt_dir.mkdir(parents=True)
    win = ExcelMainWindow(
        user_data_dir=tmp_path / "ud1",
        runtime_paths=resolve_runtime_paths(app_dir=rt_dir),
    )
    try:
        win.show()
        qapp.processEvents()

        # 1. Backstage Options: toggle R1C1 on
        win.open_backstage("Options")
        qapp.processEvents()
        assert not win.backstage.r1c1_chk.isChecked()
        win.backstage.r1c1_chk.setChecked(True)
        qapp.processEvents()
        win.close_backstage()
        qapp.processEvents()

        assert win.bridge.get_r1c1_mode() is True
        assert win.formula_bar.name_box.text() == "R1C1"
        assert win.grid_canvas._scrollbar_tooltip_text("h", 2) == "Column: 3"

        # Paint sanity in R1C1 mode (numeric headers 1, 2, 3...)
        pm = win.grid_canvas.grab()
        assert pm.width() > 0 and pm.height() > 0

        # 2. Navigate via NameBox in R1C1 mode -> R2C3 (row=1, col=2)
        win.bridge.set_cell_input(0, 0, "10")
        win.bridge.set_cell_input(0, 1, "5")
        win.formula_bar.name_box.setText("R2C3")
        QTest.keyClick(win.formula_bar.name_box, Qt.Key.Key_Return)
        qapp.processEvents()
        assert win.bridge.active_cell() == (1, 2)
        assert win.formula_bar.name_box.text() == "R2C3"

        # 3. FormulaBar R1C1 commit & canonical A1 storage + FormulaBar F4 cycling
        win.formula_bar.fx_input.setPlainText("=R[-1]C[-2]+R[-1]C[-1]")
        cur = win.formula_bar.fx_input.textCursor()
        cur.setPosition(3)
        win.formula_bar.fx_input.setTextCursor(cur)
        QTest.keyClick(win.formula_bar.fx_input, Qt.Key.Key_F4)
        qapp.processEvents()
        assert win.formula_bar.fx_input.toPlainText() == "=R1C1+R[-1]C[-1]"
        QTest.keyClick(win.formula_bar.fx_input, Qt.Key.Key_F4)
        QTest.keyClick(win.formula_bar.fx_input, Qt.Key.Key_F4)
        QTest.keyClick(win.formula_bar.fx_input, Qt.Key.Key_F4)
        qapp.processEvents()
        assert win.formula_bar.fx_input.toPlainText() == "=R[-1]C[-2]+R[-1]C[-1]"

        QTest.keyClick(win.formula_bar.fx_input, Qt.Key.Key_Return)
        qapp.processEvents()
        assert win.bridge.get_cell_value(1, 2) == 15.0
        assert win.bridge.get_cell_raw(1, 2) == "=A1+B1"
        assert win.bridge.get_cell_raw_r1c1(1, 2) == "=R[-1]C[-2]+R[-1]C[-1]"
        assert win.formula_bar.fx_input.toPlainText() == "=R[-1]C[-2]+R[-1]C[-1]"

        # 4. Inline CellEditor R1C1 F4 & FormulaBar point-mode R1C1 insertion
        win.grid_canvas.start_inline_edit("=R[-1]C[-2]")
        win.grid_canvas.editor.setCursorPosition(3)
        QTest.keyClick(win.grid_canvas.editor, Qt.Key.Key_F4)
        qapp.processEvents()
        assert win.grid_canvas.editor.text() == "=R1C1"
        win.grid_canvas.cancel_edit()

        win.formula_bar.fx_input.setPlainText("=")
        cur2 = win.formula_bar.fx_input.textCursor()
        cur2.setPosition(1)
        win.formula_bar.fx_input.setTextCursor(cur2)
        win.formula_bar.fx_input._formula_edit_active = True
        assert win._handle_formula_bar_point_selection("drag", 0, 0, 0, 1) is True
        assert win.formula_bar.fx_input.toPlainText() == "=R[-1]C[-2]:R[-1]C[-1]"
        win.formula_bar.fx_input._formula_edit_active = False

        # 5. Toggle R1C1 back off -> NameBox shows C2 and FormulaBar shows =A1+B1
        win.open_backstage("Options")
        win.backstage.r1c1_chk.setChecked(False)
        qapp.processEvents()
        assert win.grid_canvas._scrollbar_tooltip_text("h", 2) == "Column: C"
        assert win.formula_bar.name_box.text() == "C2"
        assert win.formula_bar.fx_input.toPlainText() == "=A1+B1"

        # 6. Backstage Iterative Calculation & CalcMode AutoExceptTables
        win.backstage.iter_max_spin.setValue(150)
        win.backstage.iter_change_input.setText("0.0001")
        win.backstage._on_iter_change_committed()
        win.backstage.iter_enabled_chk.setChecked(True)
        idx_tbl = win.backstage.calc_mode_combo.findData("auto_except_tables")
        assert idx_tbl >= 0
        win.backstage.calc_mode_combo.setCurrentIndex(idx_tbl)
        win.close_backstage()
        qapp.processEvents()

        assert win.bridge.get_iterate() is True
        assert win.bridge.get_iterate_count() == 150
        assert abs(win.bridge.get_iterate_delta() - 0.0001) < 1e-12
        assert win.bridge.get_calc_mode() == "auto_except_tables"

        win.bridge.set_calc_mode("auto")
        win.bridge.set_cell_input(3, 0, "10")
        win.bridge.set_cell_input(3, 1, "=0.5*B4+A4")
        assert abs(float(win.bridge.get_cell_value(3, 1)) - 20.0) < 1e-2

        # Calculation Options menu contains "Tự động trừ Bảng dữ liệu" ("Automatic Except for Data Tables")
        calc_menu = QMenu(win)
        win._build_calc_options_menu(calc_menu)
        assert "Tự động trừ Bảng dữ liệu" in [a.text() for a in calc_menu.actions()]

        assert qt_warnings == []
    finally:
        win.close()
        qapp.processEvents()


def test_phase12b_dialogs_whatif_consolidate_forecast_edit_links_and_directwrite(
    qapp, qt_warnings, tmp_path: Path
) -> None:
    from hms_excel.app import ExcelMainWindow
    from hms_excel.runtime_paths import resolve_runtime_paths
    from hms_excel.ui.dialogs import (
        ConsolidateDialog,
        DataTableDialog,
        EditLinksDialog,
        ForecastSheetDialog,
        ScenarioManagerDialog,
    )
    from hms_excel_core import PyWorkbook

    rt_dir = tmp_path / "app_cfg"
    rt_dir.mkdir(parents=True)
    win = ExcelMainWindow(
        user_data_dir=tmp_path / "ud2",
        runtime_paths=resolve_runtime_paths(app_dir=rt_dir),
    )
    try:
        win.show()
        qapp.processEvents()

        # What-If dropdown attaches to data.goal_seek and keeps button valid
        assert win.ribbon.command_button("data.goal_seek") is not None
        wi_menu = QMenu(win)
        win._build_what_if_menu(wi_menu)
        labels = [a.text() for a in wi_menu.actions() if a.text()]
        assert {"Scenario Manager...", "Goal Seek...", "Data Table...", "Consolidate...", "Forecast Sheet...", "Edit Workbook Links..."}.issubset(
            set(labels)
        )

        # DirectWrite Ribbon width check (all tabs <= 1200)
        win.ribbon.select_tab("Data")
        qapp.processEvents()
        if qapp.platformName() != "offscreen":
            assert win.ribbon.minimumSizeHint().width() <= 1200
            assert win.ribbon._stack.currentWidget().minimumSizeHint().width() <= 1200
        else:
            dw_env = {k: v for k, v in os.environ.items() if k != "QT_QPA_PLATFORM"}
            dw_probe = subprocess.run(
                [
                    sys.executable,
                    "-c",
                    (
                        "from PySide6.QtWidgets import QApplication; "
                        "from hms_excel.app import ExcelMainWindow; "
                        "app = QApplication([]); "
                        "w = ExcelMainWindow(); "
                        "w.ribbon.select_tab('Data'); "
                        "app.processEvents(); "
                        "rw = w.ribbon.minimumSizeHint().width(); "
                        "dw = w.ribbon._stack.currentWidget().minimumSizeHint().width(); "
                        "w.close(); "
                        "assert rw <= 1200 and dw <= 1200, f'TabData too wide: ribbon={rw}, page={dw}'"
                    ),
                ],
                env=dw_env,
                capture_output=True,
                text=True,
                timeout=30,
            )
            assert dw_probe.returncode == 0, dw_probe.stderr or dw_probe.stdout

        # 1. DataTableDialog (2-var over A1:C3 with inputs E1, F1)
        win.bridge.set_cell_input(0, 4, "2")  # E1 (row_input)
        win.bridge.set_cell_input(0, 5, "3")  # F1 (col_input)
        win.bridge.set_cell_input(0, 0, "=E1*10+F1")
        win.bridge.set_cell_input(0, 1, "1")
        win.bridge.set_cell_input(0, 2, "2")
        win.bridge.set_cell_input(1, 0, "4")
        win.bridge.set_cell_input(2, 0, "5")
        dt_dlg = DataTableDialog(win.bridge, parent=win)
        dt_dlg.target_range_edit.setText("A1:C3")
        dt_dlg.row_input_edit.setText("E1")
        dt_dlg.col_input_edit.setText("F1")
        dt_dlg._on_ok()
        assert dt_dlg.result() == DataTableDialog.DialogCode.Accepted
        assert win.bridge.get_cell_value(1, 1) == 14.0
        assert win.bridge.get_cell_value(2, 2) == 25.0
        assert win.bridge.get_cell_raw(1, 1) == "{=TABLE(E1,F1)}"
        assert win.bridge.get_cell_raw_r1c1(1, 1) == "{=TABLE(R[-1]C[3],R[-1]C[4])}"

        # 2. ScenarioManagerDialog (save, show, summary)
        win.bridge.add_sheet("Scen")
        win.bridge.set_active_sheet("Scen")
        win.bridge.set_cell_input(0, 0, "10")
        win.bridge.set_cell_input(1, 0, "=A1*3")
        win.bridge.save_scenario("Low", [(0, 0, "10")])
        win.bridge.save_scenario("High", [(0, 0, "25")])
        sm_dlg = ScenarioManagerDialog(win.bridge, parent=win)
        assert sm_dlg.scenario_list.count() == 2
        sm_dlg.scenario_list.setCurrentRow(1)
        sm_dlg._on_show()
        assert win.bridge.get_cell_value(1, 0, sheet="Scen") == 75.0
        # Real ScenarioManagerDialog._on_edit (rename + value update + atomic undo)
        for row_idx in range(sm_dlg.scenario_list.count()):
            if "High" in sm_dlg.scenario_list.item(row_idx).text():
                sm_dlg.scenario_list.setCurrentRow(row_idx)
                break
        from unittest.mock import patch
        from hms_excel.ui.dialogs.data_tools_dialogs import _ScenarioEditDialog

        with patch.object(_ScenarioEditDialog, "exec", return_value=int(ScenarioManagerDialog.DialogCode.Accepted)):
            orig_init = _ScenarioEditDialog.__init__

            def _patched_init(self_ed, *a, **kw):
                orig_init(self_ed, *a, **kw)
                self_ed.name_edit.setText("Peak")
                self_ed.values_edit.setText("30")
                self_ed._on_ok()

            with patch.object(_ScenarioEditDialog, "__init__", _patched_init):
                sm_dlg._on_edit()
        scen_names = [s["name"] for s in win.bridge.get_scenarios("Scen")]
        assert "Peak" in scen_names and "High" not in scen_names
        assert win.bridge.undo() is True
        scen_names_after_undo = [s["name"] for s in win.bridge.get_scenarios("Scen")]
        assert "High" in scen_names_after_undo and "Peak" not in scen_names_after_undo
        # Cross-sheet ref rejection in DataTableDialog
        dt_bad = DataTableDialog(win.bridge, parent=win)
        dt_bad.target_range_edit.setText("Scen!D1:E2")
        dt_bad.row_input_edit.setText("Sheet1!E1")
        dt_bad._on_ok()
        assert "same worksheet" in dt_bad.status_label.text().lower()

        # R1C1 Ctrl+Enter batch commit + active_formula_highlights
        win.bridge.set_r1c1_mode(True)
        win.bridge.set_selection((0, 1), [(0, 1, 1, 1)])
        win.bridge.set_cell_input(0, 0, "3")
        win.bridge.set_cell_input(1, 0, "4")
        win.grid_canvas.commit_batch_edit("=RC[-1]*2")
        assert win.bridge.get_cell_value(0, 1, sheet="Scen") == 6.0
        assert win.bridge.get_cell_value(1, 1, sheet="Scen") == 8.0
        win.grid_canvas.set_active_formula_text("=R1C1+R[1]C[1]")
        assert len(win.grid_canvas.active_formula_highlights()) == 2
        win.grid_canvas.set_active_formula_text(None)
        win.bridge.set_r1c1_mode(False)

        sm_dlg.result_cells_edit.setText("A2")
        sm_dlg._on_summary()
        assert sm_dlg.last_summary is not None
        assert sm_dlg.last_summary["sheet_name"] == "Scenario Summary"
        sm_dlg.accept()

        # 3. ConsolidateDialog
        win.bridge.add_sheet("J1")
        win.bridge.add_sheet("J2")
        win.bridge.add_sheet("Consol")
        for sh, vals in (("J1", [(0, 1, "Q1"), (1, 0, "A"), (1, 1, "10")]), ("J2", [(0, 1, "Q1"), (1, 0, "A"), (1, 1, "15")])):
            for r, c, v in vals:
                win.bridge.set_cell_input(sh, r, c, v)
        win.bridge.set_active_sheet("Consol")
        c_dlg = ConsolidateDialog(win.bridge, parent=win)
        c_dlg.ref_input.setText("J1!A1:B2")
        c_dlg._on_add_ref()
        c_dlg.ref_input.setText("J2!A1:B2")
        c_dlg._on_add_ref()
        c_dlg.dest_input.setText("Consol!A1")
        c_dlg._on_ok()
        assert c_dlg.result() == ConsolidateDialog.DialogCode.Accepted
        assert win.bridge.get_cell_value(1, 1, sheet="Consol") == 25.0

        # 4. ForecastSheetDialog
        win.bridge.add_sheet("Hist")
        win.bridge.set_active_sheet("Hist")
        for idx, yv in enumerate([10, 12, 14, 16, 18, 20]):
            win.bridge.set_cell_input("Hist", idx, 0, str(idx + 1))
            win.bridge.set_cell_input("Hist", idx, 1, str(yv))
        f_dlg = ForecastSheetDialog(win.bridge, parent=win)
        f_dlg.timeline_edit.setText("A1:A6")
        f_dlg.values_edit.setText("B1:B6")
        f_dlg.forecast_end_edit.setText("9")
        f_dlg._on_create()
        assert f_dlg.result() == ForecastSheetDialog.DialogCode.Accepted
        f_sheet = str(f_dlg.last_result["sheet_name"])
        assert f_sheet == "Forecast"
        assert "FORECAST.ETS(" in str(win.bridge.get_cell_formula(7, 2, sheet=f_sheet))
        assert "FORECAST.ETS.CONFINT(" in str(win.bridge.get_cell_formula(7, 3, sheet=f_sheet))
        assert float(win.bridge.get_cell_value(9, 2, sheet=f_sheet)) > 20.0
        assert len(win.bridge.list_charts(sheet=f_sheet)) == 1

        # 5. EditLinksDialog (external link cache -> update -> break link)
        src_wb = PyWorkbook()
        src_wb.set_cell_input("Sheet1", 1, 1, "77")
        ext_path = tmp_path / "ExtSource.xlsx"
        src_wb.save_xlsx(str(ext_path))

        win.bridge.add_sheet("LinksTest")
        win.bridge.set_active_sheet("LinksTest")
        win.bridge.set_external_link_cache(
            "ExtSource.xlsx",
            target=str(ext_path),
            sheet_names=["Sheet1"],
            cached_cells={"Sheet1": {"B2": 55.0}},
        )
        win.bridge.set_cell_input("LinksTest", 0, 0, "=[ExtSource.xlsx]Sheet1!B2+3")
        assert win.bridge.get_cell_value(0, 0, sheet="LinksTest") == 58.0

        el_dlg = EditLinksDialog(win.bridge, parent=win)
        assert el_dlg.links_list.count() == 1
        el_dlg.source_path_edit.setText(str(ext_path))
        el_dlg._on_update()
        assert win.bridge.get_cell_value(0, 0, sheet="LinksTest") == 80.0
        el_dlg._on_break()
        assert win.bridge.list_external_links() == []
        assert win.bridge.get_cell_formula(0, 0, sheet="LinksTest") is None
        assert win.bridge.get_cell_value(0, 0, sheet="LinksTest") == 80.0
        el_dlg.accept()

        assert qt_warnings == []
    finally:
        win.close()
        qapp.processEvents()


def test_phase12b_com_automation_and_m365_functions() -> None:
    from hms_excel.automation import Application
    from hms_excel.automation.enums import XlCalculation, XlReferenceStyle

    app = Application()
    wb = app.Workbooks.Add()
    ws = wb.Worksheets(1)

    assert app.ReferenceStyle == int(XlReferenceStyle.xlA1)
    app.ReferenceStyle = XlReferenceStyle.xlR1C1
    assert app.ReferenceStyle == int(XlReferenceStyle.xlR1C1)
    assert wb._bridge.get_r1c1_mode() is True
    app.ReferenceStyle = XlReferenceStyle.xlA1
    assert app.ReferenceStyle == int(XlReferenceStyle.xlA1)

    app.Iteration = True
    app.MaxIterations = 120
    app.MaxChange = 1e-6
    assert app.Iteration is True
    assert app.MaxIterations == 120
    assert abs(app.MaxChange - 1e-6) < 1e-12

    ws.Range("A1").Value = 10
    ws.Range("B1").Formula = "=0.5*B1+A1"
    assert abs(float(ws.Range("B1").Value) - 20.0) < 1e-4

    app.Calculation = XlCalculation.xlCalculationSemiautomatic
    assert wb._bridge.get_calc_mode() == "auto_except_tables"
    app.Calculation = XlCalculation.xlCalculationAutomatic

    # Range.Table 2D COM method
    ws.Range("E1").Value = 2
    ws.Range("E2").Value = 3
    ws.Range("G1").Formula = "=E1*10+E2"
    ws.Range("H1").Value = 1
    ws.Range("I1").Value = 2
    ws.Range("G2").Value = 8
    ws.Range("G3").Value = 9
    ws.Range("G1:I3").Table(RowInput=ws.Range("E1"), ColumnInput=ws.Range("E2"))
    assert ws.Range("H2").Value == 18.0
    assert ws.Range("I3").Value == 29.0

    # Modern M365 functions via Evaluate / Worksheet cells
    assert app.Evaluate('REGEXTEST("Item-2026","^[A-Za-z]+-\\d{4}$")') is True
    assert app.Evaluate('REGEXREPLACE("a1b22c","\\d+","X",2)') == "a1bXc"
    ws.Range("A5").Value = "Dept"
    ws.Range("B5").Value = "Amt"
    ws.Range("A6").Value = "Sales"
    ws.Range("B6").Value = 10
    ws.Range("A7").Value = "Eng"
    ws.Range("B7").Value = 20
    ws.Range("A8").Value = "Sales"
    ws.Range("B8").Value = 30
    ws.Range("D5").Formula = "=GROUPBY(A5:A8,B5:B8,SUM,3,1)"
    assert ws.Range("E8").Value == 60.0
    assert abs(float(app.Evaluate("PERCENTOF(B6:B7,B6:B8)")) - 0.5) < 1e-9
    assert app.Evaluate("AREAS((A1:A2,B1:B3))") == 2.0
    # JIS is a Japanese-locale name; Excel 16 returns #NAME? for it elsewhere
    assert app.Evaluate('JIS("A1")') == "#NAME?"
    assert app.Evaluate('IMAGE("https://example.com/p.png","Photo")') == "Photo"

    # Real in-process IDispatch win32com verification for TypeLib + Range.Table return type
    import pythoncom
    from hms_excel.automation.com_server import make_inproc_dispatch_app

    pythoncom.CoInitialize()
    try:
        disp_app = make_inproc_dispatch_app()
        assert disp_app.Name == "HMS-ECELL"
        disp_app.ReferenceStyle = int(XlReferenceStyle.xlR1C1)
        assert int(disp_app.ReferenceStyle) == int(XlReferenceStyle.xlR1C1)
        disp_app.Iteration = True
        assert disp_app.Iteration is True
        dws = disp_app.ActiveSheet
        dws.Range("E1").Value = 2
        dws.Range("E2").Value = 3
        dws.Range("G1").Formula = "=E1*10+E2"
        dws.Range("H1").Value = 1
        dws.Range("I1").Value = 2
        dws.Range("G2").Value = 5
        dws.Range("G3").Value = 6
        tbl_ok = dws.Range("G1:I3").Table(RowInput=dws.Range("E1"), ColumnInput=dws.Range("E2"))
        assert tbl_ok is True
        assert float(dws.Range("H2").Value) == 15.0
        assert float(dws.Range("I3").Value) == 26.0
        disp_app.Quit()
    finally:
        pythoncom.CoUninitialize()


def test_phase12b_utf8_and_dialog_edge_cases(qapp, qt_warnings, tmp_path: Path) -> None:
    from hms_excel.bridge import WorkbookBridge
    from hms_excel.data_tools.forecast_sheet import _coerce_forecast_end
    from hms_excel.ui.dialogs.data_tools_dialogs import _ScenarioEditDialog
    from hms_excel_core import PyWorkbook

    # 1. UTF-8 char-boundary safety (non-URI path + formula _xlfn./_xleta./error prefix)
    wb = PyWorkbook()
    with pytest.raises(Exception) as exc_info:
        wb.update_external_link("Book.xlsx", "D:/A/m\u1ed9t.xlsx")
    assert "Panic" not in type(exc_info.value).__name__

    wb.set_cell_input("Sheet1", 0, 0, "K")
    wb.set_cell_input("Sheet1", 0, 1, "10")
    wb.set_cell_input("Sheet1", 2, 0, "=GROUPBY(A1:A1, B1:B1, a\u1ed3\u1ec7)")
    wb.set_cell_input("Sheet1", 2, 1, "=GROUPBY(A1:A1, B1:B1, _xlfn.abcde\u1ed9z)")
    wb.set_cell_input("Sheet1", 2, 2, "=#ab\u1ed9")
    assert str(wb.get_cell_value("Sheet1", 2, 0)).startswith("#")
    assert str(wb.get_cell_value("Sheet1", 2, 1)).startswith("#")

    # 2. _coerce_forecast_end rejects NaN/Inf inputs
    for bad in (float("nan"), float("inf"), float("-inf"), "nan", "inf", "-inf"):
        with pytest.raises(ValueError):
            _coerce_forecast_end(bad, False)

    # 3. _ScenarioEditDialog allows blank string for single changing cell, rejects multi-cell blank
    bridge = WorkbookBridge()
    dlg = _ScenarioEditDialog(bridge, changing_coords=[(0, 0)])
    try:
        dlg.name_edit.setText("BlankOne")
        dlg.values_edit.setText("")
        dlg._on_ok()
        assert dlg.result_spec is not None
        assert dlg.result_spec["changing_cells"] == [(0, 0, "")]

        dlg2 = _ScenarioEditDialog(bridge, changing_coords=[(0, 0), (1, 0)])
        try:
            dlg2.name_edit.setText("BlankTwo")
            dlg2.values_edit.setText("")
            dlg2._on_ok()
            assert dlg2.result_spec is None
            assert "comma-separated" in dlg2.status_label.text()
        finally:
            dlg2.close()
    finally:
        dlg.close()
        qapp.processEvents()
    assert qt_warnings == []

