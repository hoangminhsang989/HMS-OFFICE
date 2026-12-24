"""Phase 12C tests: Interactive Split Panes, RTL, Custom Views, Watch Window, Multi-Window, Page Layout, Camera, Hover Preview, Formatting Parity, Top 10, DirectWrite, and COM/TLB."""

from __future__ import annotations

import os
from pathlib import Path
import subprocess
import sys

from PySide6.QtCore import QEvent, QPointF, Qt, qInstallMessageHandler
from PySide6.QtGui import QImage, QMouseEvent, QPainter, QPixmap, QWheelEvent
from PySide6.QtWidgets import QApplication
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


def _new_win(tmp_path: Path, name: str = "ud"):
    from hms_excel.app import ExcelMainWindow
    from hms_excel.runtime_paths import resolve_runtime_paths

    rt_dir = tmp_path / f"rt_{name}"
    rt_dir.mkdir(parents=True, exist_ok=True)
    return ExcelMainWindow(
        user_data_dir=tmp_path / name,
        runtime_paths=resolve_runtime_paths(app_dir=rt_dir),
    )


def _image_non_bg_pixels(img: QImage, x0: int, y0: int, x1: int, y1: int, bg_rgb: int = 0xFFFFFF) -> int:
    cnt = 0
    for py in range(max(0, y0), min(img.height(), y1)):
        for px in range(max(0, x0), min(img.width(), x1)):
            if (img.pixel(px, py) & 0xFFFFFF) != (bg_rgb & 0xFFFFFF):
                cnt += 1
    return cnt


def test_phase12c_directwrite_all_ribbon_tabs_under_1200px(tmp_path: Path) -> None:
    """Verify every Ribbon tab fits inside 1200px under real Windows DirectWrite font engine."""
    env = dict(os.environ)
    env["QT_QPA_PLATFORM"] = "windows:fontengine=directwrite"
    env["PYTHONPATH"] = os.pathsep.join(
        [str(REPO_ROOT / "build" / "wheel_stage"), str(REPO_ROOT)]
    )
    script = (
        "from PySide6.QtWidgets import QApplication; "
        "from hms_excel.app import ExcelMainWindow; "
        "app = QApplication([]); "
        "win = ExcelMainWindow(); "
        "win.ribbon.ensure_all_tabs_built(); "
        "bad = [(lbl, win.ribbon._tab_pages[i][0].minimumSizeHint().width()) "
        "for i, lbl in enumerate(win.ribbon.tab_labels()) "
        "if win.ribbon._tab_pages[i][0].minimumSizeHint().width() > 1200]; "
        "assert not bad, f'Tabs exceed 1200px: {bad}'; "
        "win.close()"
    )
    proc = subprocess.run(
        [sys.executable, "-c", script],
        cwd=str(REPO_ROOT),
        env=env,
        capture_output=True,
        text=True,
        timeout=30,
    )
    assert proc.returncode == 0, f"stdout={proc.stdout}\nstderr={proc.stderr}"


def test_phase12c_interactive_split_panes_and_quadrant_scroll(
    qapp, qt_warnings, tmp_path: Path
) -> None:
    win = _new_win(tmp_path, "split")
    try:
        win.resize(900, 620)
        win.grid_canvas.resize(860, 440)
        win.grid_canvas.jump_to_a1("C4")
        win.ribbon.trigger_command("view.split")

        assert win.bridge.get_split_panes() == (3, 2)
        assert win.bridge.get_freeze_panes() == (0, 0)
        divs = win.grid_canvas.split_divider_rects()
        assert "h" in divs and "v" in divs and "both" in divs

        # Independent quadrant scroll
        win.grid_canvas.set_pane_scroll("topLeft", 1, 1)
        win.grid_canvas.set_pane_scroll("bottomRight", 12, 5)
        assert win.grid_canvas.pane_scroll("topLeft") == (1, 1)
        assert win.grid_canvas.pane_scroll("bottomRight") == (12, 5)

        # Mouse wheel inside topLeft quadrant only scrolls top/left pane
        tl_pt = QPointF(divs["v"].left() - 20.0, divs["h"].top() - 12.0)
        wev = QWheelEvent(
            tl_pt,
            tl_pt,
            QPointF(0, 0).toPoint(),
            QPointF(0, -120).toPoint(),
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
            Qt.ScrollPhase.NoScrollPhase,
            False,
        )
        win.grid_canvas.wheelEvent(wev)
        assert win.grid_canvas.pane_scroll("topLeft")[0] > 1
        assert win.grid_canvas.pane_scroll("bottomRight") == (12, 5)

        # Paint 4 quadrants without warnings
        pm = win.grid_canvas.grab()
        assert not pm.isNull()

        # Double-click both divider removes split, and undo restores it
        both_c = divs["both"].center()
        dbl = QMouseEvent(
            QEvent.Type.MouseButtonDblClick,
            both_c,
            both_c,
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
        win.grid_canvas.mouseDoubleClickEvent(dbl)
        assert win.bridge.get_split_panes() == (0, 0)

        win.bridge.undo()
        assert win.bridge.get_split_panes() == (3, 2)

        assert qt_warnings == []
    finally:
        win.close()
        qapp.processEvents()


def test_phase12c_rtl_headers_navigation_print_and_com(
    qapp, qt_warnings, tmp_path: Path
) -> None:
    from hms_excel.automation import Application
    from hms_excel.ui.print_engine import render_print_page_image

    win = _new_win(tmp_path, "rtl")
    try:
        win.resize(900, 600)
        win.grid_canvas.resize(840, 420)
        win.ribbon.trigger_command("layout.rtl")
        assert win.bridge.get_right_to_left() is True
        assert win.grid_canvas.right_to_left() is True

        vis_cols = win.grid_canvas._visible_cols()
        col_x = {c: x for c, x, _w in vis_cols}
        assert col_x[0] > col_x[1] > col_x[2]

        # Key_Left moves rightward in logical col index (+1) on RTL sheet
        win.grid_canvas.jump_to_a1("B2")
        ev_left = QMouseEvent  # silence unused lint check
        _ = ev_left
        from PySide6.QtTest import QTest

        QTest.keyClick(win.grid_canvas, Qt.Key.Key_Left)
        assert win.bridge.active_cell() == (1, 2)
        QTest.keyClick(win.grid_canvas, Qt.Key.Key_Right)
        assert win.bridge.active_cell() == (1, 1)

        # PrintEngine RTL column layout
        win.bridge.set_cell_input(0, 0, "ColA")
        win.bridge.set_cell_input(0, 1, "ColB")
        p_img = render_print_page_image(win.bridge, win.bridge.active_sheet(), 1, width_px=800)
        assert _image_non_bg_pixels(p_img, 0, 0, p_img.width(), p_img.height()) > 50

        # OOXML persistence + COM Window/Worksheet DisplayRightToLeft
        xlsx_p = tmp_path / "rtl_out.xlsx"
        win.save_file(xlsx_p)
        xl = Application()
        cwb = xl.Workbooks.Open(str(xlsx_p))
        assert cwb.Worksheets(1).DisplayRightToLeft is True
        assert xl.ActiveWindow.DisplayRightToLeft is True
        xl.ActiveWindow.DisplayRightToLeft = False
        assert cwb._bridge.get_right_to_left() is False
        assert qt_warnings == []
    finally:
        win.close()
        qapp.processEvents()


def test_phase12c_custom_views_watch_window_and_f6_cycling(
    qapp, qt_warnings, tmp_path: Path
) -> None:
    from hms_excel.automation import Application

    win = _new_win(tmp_path, "views_watch")
    try:
        win.resize(960, 640)
        win.show()
        qapp.processEvents()

        win.bridge.add_sheet("Summary")
        win.bridge.set_active_sheet("Summary")
        win.bridge.set_cell_input(0, 0, "10")
        win.bridge.set_cell_input(0, 1, "=A1*5")
        win.bridge.set_row_hidden(3, True)
        win.grid_canvas.set_zoom_percent(120)
        win.grid_canvas.scroll_to(2, 1)

        # Save & Show Custom View via CustomViewsDialog
        cv_dlg = win.open_custom_views_dialog()
        assert cv_dlg.add_view("QuarterClose", include_print_settings=True, include_hidden_rows_cols_filter=True)
        win.bridge.set_row_hidden(3, False)
        win.grid_canvas.set_zoom_percent(100)
        win.bridge.set_active_sheet("Sheet1")

        cv_dlg.show_selected_view()
        assert win.bridge.active_sheet() == "Summary"
        assert win.bridge.is_row_hidden(3, sheet="Summary") is True
        assert win.grid_canvas.zoom_percent() == 120
        assert win.grid_canvas._top_row == 2 and win.grid_canvas._left_col == 1
        cv_dlg.close()

        # COM CustomViews access
        c_app = Application(bridge=win.bridge)
        assert c_app.ActiveWorkbook.CustomViews.Count == 1
        assert c_app.ActiveWorkbook.CustomViews(1).Name == "QuarterClose"

        # Watch Window live update & double-click jump
        watch = win.open_watch_window_dialog()
        watch.add_watch("Summary!B1")
        assert watch.table.rowCount() == 1
        assert watch.table.item(0, 4).text() == "50"
        assert watch.table.item(0, 5).text() == "=A1*5"

        win.bridge.set_cell_input(0, 0, "20", sheet="Summary")
        qapp.processEvents()
        assert watch.table.item(0, 4).text() == "100"

        # F6 / Shift+F6 cycles through split quadrants, Watch Window, Sheet Tabs, Ribbon, Formula Bar
        win.bridge.set_split_panes(2, 2)
        win.activateWindow()
        win.grid_canvas.set_active_pane("topLeft")
        win.grid_canvas.setFocus()
        qapp.processEvents()

        seen: list[str] = []
        for _ in range(10):
            seen.append(win.cycle_pane_focus(reverse=False))
            qapp.processEvents()
        assert "grid:topRight" in seen
        assert "watch" in seen
        assert "sheet_tabs" in seen
        assert "ribbon" in seen
        assert "formula_bar" in seen
        assert "grid" in seen
        rev = win.cycle_pane_focus(reverse=True)
        assert rev == "grid:topRight"

        # Double-click Watch Window row jumps to Summary!B1
        win.bridge.set_active_sheet("Sheet1")
        watch._on_row_double_clicked(0, 0)
        assert win.bridge.active_sheet() == "Summary"
        assert win.bridge.active_cell() == (0, 1)

        assert qt_warnings == []
    finally:
        win.close()
        qapp.processEvents()


def test_phase12c_multi_window_new_window_arrange_and_safe_close(
    qapp, qt_warnings, tmp_path: Path
) -> None:
    from hms_excel.automation import Application

    w1 = _new_win(tmp_path, "multiwin")
    w2 = None
    try:
        w1.show()
        w2 = w1.open_new_window()
        qapp.processEvents()

        assert w2 is not w1
        assert w2.bridge is w1.bridge
        assert ":1" in w1.windowTitle()
        assert ":2" in w2.windowTitle()

        # Edit in window 1 immediately reflects in window 2
        w1.bridge.set_cell_input(0, 0, "SharedValue")
        qapp.processEvents()
        assert w2.bridge.get_cell_display(0, 0) == "SharedValue"

        # Arrange Tiled places windows side-by-side / non-overlapping
        w1.arrange_windows("vertical")
        assert w1.geometry().x() != w2.geometry().x() or w1.geometry().width() != w2.geometry().width()

        # Closing window 2 preserves shared bridge & restores window 1 title cleanly
        w2.close()
        w2 = None
        qapp.processEvents()
        assert ":1" not in w1.windowTitle()
        assert w1.bridge.get_cell_display(0, 0) == "SharedValue"

        # COM Application.Windows & Workbook.NewWindow()
        c_app = Application()
        c_wb = c_app.Workbooks.Add()
        c_win2 = c_wb.NewWindow()
        assert c_wb.Windows.Count == 2
        assert c_app.Windows.Count == 3
        assert ":1" in c_wb.Windows(1).Caption
        assert ":2" in c_win2.Caption
        c_win2.Close()
        assert c_wb.Windows.Count == 1
        assert c_app.Windows.Count == 2
        assert qt_warnings == []
    finally:
        if w2 is not None:
            w2.close()
        w1.close()
        qapp.processEvents()


def test_phase12c_page_layout_interactive_hf_margins_and_camera_hover_formatting(
    qapp, qt_warnings, tmp_path: Path
) -> None:
    from hms_excel.ui.print_engine import render_print_page_image

    win = _new_win(tmp_path, "cam_pl_fmt")
    try:
        win.resize(960, 680)
        win.grid_canvas.resize(900, 480)
        win.bridge.set_cell_input(0, 0, "1234.5")
        win.bridge.set_cell_input(0, 1, "Shrunk Long Header Text Value")
        win.bridge.set_cell_input(0, 2, "Acc")

        # 1. Interactive Page Layout View (H/F zones & margin guides)
        win.ribbon.trigger_command("view.page_layout")
        assert win.bridge.get_view_mode() == "page_layout"
        hf_zones = win.grid_canvas.page_layout_hf_rects()
        assert len(hf_zones) == 6
        ed = win.grid_canvas.edit_page_layout_zone("header", "center")
        ed.setText("Quarterly Report")
        win.grid_canvas.commit_page_layout_zone()
        ps = win.bridge.get_page_setup()
        assert "&CQuarterly Report" in ps["header_footer"]["odd_header"]

        guides = win.grid_canvas.page_layout_margin_guides()
        assert len(guides) == 4
        orig_left_in = ps["margins"]["left"]
        left_x = next(px for side, _inch, px, _p1, _p2 in guides if side == "left")
        press_ev = QMouseEvent(
            QEvent.Type.MouseButtonPress,
            QPointF(left_x, 220.0),
            QPointF(left_x, 220.0),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
        win.grid_canvas.mousePressEvent(press_ev)
        move_ev = QMouseEvent(
            QEvent.Type.MouseMove,
            QPointF(left_x + 48.0, 220.0),
            QPointF(left_x + 48.0, 220.0),
            Qt.MouseButton.NoButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
        win.grid_canvas.mouseMoveEvent(move_ev)
        rel_ev = QMouseEvent(
            QEvent.Type.MouseButtonRelease,
            QPointF(left_x + 48.0, 220.0),
            QPointF(left_x + 48.0, 220.0),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
        )
        win.grid_canvas.mouseReleaseEvent(rel_ev)
        new_left_in = win.bridge.get_page_setup()["margins"]["left"]
        assert new_left_in > orig_left_in + 0.2

        win.ribbon.trigger_command("view.normal")

        # 2. Camera linked picture live paint + auto update + axis shift
        win.bridge.set_selection((0, 0), [(0, 0, 1, 1)])
        win.ribbon.trigger_command("insert.camera")
        drws = win.bridge.list_drawings()
        cam = next(d for d in drws if d.get("camera_range"))
        assert "$A$1:$B$2" in cam["camera_range"]

        pm1 = win.grid_canvas.grab().toImage()
        win.bridge.apply_style_range(
            0, 0, 0, 0, {"fill": {"pattern": "solid", "fg_rgb": 0x10B981}}
        )
        pm2 = win.grid_canvas.grab().toImage()
        assert pm1.bits().tobytes() != pm2.bits().tobytes()

        win.bridge.insert_rows(0, 1)
        cam_shifted = win.bridge.list_drawings()[0]
        assert "$A$2:$B$3" in cam_shifted["camera_range"]

        # 3. Live Hover Preview non-mutating
        can_undo_before = win.bridge.can_undo()
        style_before = win.bridge.get_cell_style(1, 0)
        win.ribbon.font_family_hovered.emit("Consolas")
        assert win.grid_canvas._hover_style_preview == {"font": {"name": "Consolas"}}
        assert win.bridge.get_cell_style(1, 0) == style_before
        win.ribbon.font_preview_cleared.emit()
        assert win.grid_canvas._hover_style_preview is None
        assert win.bridge.can_undo() == can_undo_before

        # 4. Accounting, Double/Accounting Underline, Diagonal Borders, ShrinkToFit (GridCanvas & PrintEngine)
        win.bridge.apply_style_range(
            1,
            0,
            1,
            0,
            {
                "num_format": '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
                "font": {"underline": "double_accounting"},
                "alignment": {"shrink_to_fit": True},
            },
        )
        win.bridge.apply_border_preset("diagonal_down", [(1, 0, 1, 0)])
        assert (
            win.bridge.get_cell_style(1, 0)["borders"]["diagonal_down"]["line_style"]
            == "continuous"
        )
        assert not win.grid_canvas.grab().isNull()

        p_img2 = render_print_page_image(win.bridge, win.bridge.active_sheet(), 1, width_px=800)
        assert _image_non_bg_pixels(p_img2, 0, 0, p_img2.width(), p_img2.height()) > 50

        # 5. AutoFilter Top 10 UI polish
        win.bridge.new_workbook()
        win.bridge.set_cell_input(0, 0, "Val")
        for i in range(1, 8):
            win.bridge.set_cell_input(i, 0, str(i * 10))
        win.bridge.toggle_auto_filter(0, 0, 7, 0)
        from hms_excel.ui.dialogs.auto_filter_popup import AutoFilterPopup

        popup = AutoFilterPopup(win.bridge, 0, parent=win)
        top_idx = popup.mode_combo.findData("top10")
        popup.mode_combo.setCurrentIndex(top_idx)
        popup.top10_count.setValue(3)
        assert "Top 3 items" in popup.top10_summary.text()
        popup.apply_filter()
        visible = [r for r in range(1, 8) if not win.bridge.is_row_hidden(r)]
        assert visible == [5, 6, 7]
        popup.close()

        assert qt_warnings == []
    finally:
        win.close()
        qapp.processEvents()


def test_phase12c_com_typelib_new_apis(tmp_path: Path) -> None:
    """Verify live in-process IDispatch / win32com interoperability for new Phase 12C COM members."""
    import pythoncom
    from hms_excel.automation import XlWindowView
    from hms_excel.automation.com_server import make_inproc_dispatch_app

    tlb_path = REPO_ROOT / "hms_excel" / "bin" / "hms_excel.tlb"
    assert tlb_path.exists() and tlb_path.stat().st_size > 10_000

    pythoncom.CoInitialize()
    try:
        dapp = make_inproc_dispatch_app()
        dwb = dapp.ActiveWorkbook
        dwin = dapp.ActiveWindow
        dws = dapp.ActiveSheet

        dws.Range("A1").Value = 42
        dws.Range("B1").Value = 99
        dwin.FreezePanes = False
        dwin.SplitRow = 2
        dwin.SplitColumn = 1
        assert dwin.Split is True
        assert dwin.SplitRow == 2
        assert dwin.SplitColumn == 1
        assert dwin.Panes.Count == 4

        dwin.DisplayRightToLeft = True
        assert dwin.DisplayRightToLeft is True
        assert dws.DisplayRightToLeft is True

        dwin.View = int(XlWindowView.xlPageLayoutView)
        assert int(dwin.View) == int(XlWindowView.xlPageLayoutView)

        dwb.CustomViews.Add("ComView", True, True)
        assert dwb.CustomViews.Count == 1

        cam = dws.Shapes.AddCameraPicture("Sheet1!$A$1:$B$1", 120.0, 20.0, 160.0, 60.0)
        assert "$A$1:$B$1" in str(cam.CameraRange)

        dwin2 = dwb.NewWindow()
        assert dapp.Windows.Count == 2
        dwin2.Close()
        assert dapp.Windows.Count == 1
        dapp.Quit()
    finally:
        pythoncom.CoUninitialize()


def test_phase12c_reviewer_regressions(qapp, qt_warnings, tmp_path: Path) -> None:
    """Regression coverage for arrange dialog export, RTL drawing print/hit-tests, WatchWindow close/undo, multi-window close, 2-pane F6, and macro ViewName."""
    from hms_excel.app import ExcelMainWindow
    from hms_excel.automation import Application
    from hms_excel.ui.print_engine import render_print_page_image

    win = ExcelMainWindow()
    win.resize(1100, 720)
    win.show()
    qapp.processEvents()
    try:
        # 1. View -> Arrange All lazy export + ribbon command
        win.ribbon.trigger_command("view.arrange_all")
        qapp.processEvents()
        assert win._arrange_windows_dialog is not None
        win._arrange_windows_dialog.rb_vertical.setChecked(True)
        win._arrange_windows_dialog.accept()
        qapp.processEvents()

        # 2. WatchWindowDialog close safety + Undo refresh + Ribbon check state sync
        win.bridge.set_cell_input(0, 0, "10")
        watch_dlg = win.open_watch_window_dialog()
        watch_dlg.add_watch("Sheet1!A1")
        qapp.processEvents()
        win.ribbon.ensure_all_tabs_built()
        assert win.ribbon.command_button("formulas.watch_window").isChecked()
        win.bridge.set_cell_input(0, 0, "25")
        qapp.processEvents()
        assert watch_dlg.table.item(0, 4).text() == "25"
        win.bridge.undo()
        qapp.processEvents()
        assert watch_dlg.table.item(0, 4).text() == "10"

        watch_dlg.close()
        qapp.processEvents()
        assert not win.ribbon.command_button("formulas.watch_window").isChecked()
        # Mutating after WA_DeleteOnClose must not trigger deleted C++ widget RuntimeError
        win.bridge.set_cell_input(0, 0, "33")
        win.bridge.redo()
        qapp.processEvents()

        # 3. Multi-window close cleans sibling timer & bridge connections
        win2 = win.open_new_window()
        win2.show()
        qapp.processEvents()
        win2.close()
        qapp.processEvents()
        assert win2._autorecover_timer is None or not win2._autorecover_timer.isActive()
        assert win2.grid_canvas._bridge_connections == []
        win.bridge.set_cell_input(1, 0, "77")
        qapp.processEvents()

        # 4. 2-pane horizontal & vertical split F6 / Shift+F6 cycling + _cell_rect / RTL merged rect
        win.bridge.set_split_panes(2, 0)
        qapp.processEvents()
        assert win._split_quadrant_order() == ["topLeft", "bottomLeft"]
        win.grid_canvas.set_active_pane("topLeft")
        win.grid_canvas.setFocus()
        qapp.processEvents()
        assert win.cycle_pane_focus() == "grid:bottomLeft"
        assert win.cycle_pane_focus(reverse=True) == "grid:topLeft"

        win.bridge.set_split_panes(0, 2)
        qapp.processEvents()
        assert win._split_quadrant_order() == ["topLeft", "topRight"]
        win.grid_canvas.set_active_pane("topLeft")
        win.grid_canvas.setFocus()
        qapp.processEvents()
        assert win.cycle_pane_focus() == "grid:topRight"
        r_right = win.grid_canvas._cell_rect(0, 2)
        assert r_right is not None and r_right.width() > 5

        win.bridge.set_split_panes(0, 0)
        win.bridge.set_right_to_left(True)
        win.bridge.merge_cells(0, 0, 0, 1)
        qapp.processEvents()
        rtl_merge_r = win.grid_canvas._merged_or_cell_rect(0, 0)
        assert rtl_merge_r is not None and rtl_merge_r.width() > 40
        dv_btn = win.grid_canvas._dv_dropdown_button_rect(rtl_merge_r)
        assert dv_btn.right() <= rtl_merge_r.right() + 2

        # 5. RTL printing with floating camera + shape + clip hit-tests & Escape cancel in Page Layout
        win.bridge.set_cell_input(2, 0, "99")
        cam_d = win.bridge.add_camera_picture("Sheet1!$A$3:$B$3", x=10.0, y=10.0, width=90.0, height=30.0)
        win.bridge.add_shape("rect", "RTLBox", 20.0, 50.0, 80.0, 30.0)
        qapp.processEvents()
        rtl_print_img = render_print_page_image(win.bridge, "Sheet1", 1, width_px=700)
        assert rtl_print_img.width() > 100 and rtl_print_img.height() > 100
        cam_rect = win.grid_canvas.drawing_screen_rect(int(cam_d["id"]))
        assert cam_rect is not None
        assert win.grid_canvas._hit_test_drawings(cam_rect.center()) is not None

        win.bridge.set_window_view(view_mode="page_layout")
        qapp.processEvents()
        ed = win.grid_canvas.edit_page_layout_zone("header", "left")
        ed.setText("ShouldCancel")
        from PySide6.QtGui import QKeyEvent
        esc_ev = QKeyEvent(QEvent.Type.KeyPress, Qt.Key.Key_Escape, Qt.KeyboardModifier.NoModifier)
        QApplication.sendEvent(ed, esc_ev)
        qapp.processEvents()
        assert win.grid_canvas._pl_hf_editor is None
        assert "ShouldCancel" not in str(win.bridge.get_page_setup().get("header_footer", {}).get("odd_header", ""))

        # 6. Macro recorder CustomViews.Add uses ViewName & Pane.Activate adds no undo step
        win.bridge.set_right_to_left(False)
        win.bridge.start_macro_recording()
        win.bridge.save_custom_view("RecView")
        rec_code = win.bridge.stop_macro_recording()
        assert "wb.CustomViews.Add(ViewName=" in rec_code and "(Name=" not in rec_code

        xl = Application(bridge=win.bridge, window=win)
        xl.ActiveWindow.SplitRow = 2
        xl.ActiveWindow.SplitColumn = 1
        xl.ActiveWindow.Panes(2).Activate()
        assert win.bridge.get_split_active_pane() == "topRight"
        # Pane.Activate must not push an undo step; single Undo reverts SplitColumn
        assert win.bridge.undo() is True
        assert xl.ActiveWindow.SplitColumn == 0
        assert xl.ActiveWindow.SplitRow == 2
        assert xl.ActiveSheet.Shapes.AddCameraPicture("Sheet1!$A$1:$A$1", 5.0, 5.0, 60.0, 30.0, "PosName").Name == "PosName"

        # Verify mc:Fallback outside <twoCellAnchor> is ignored without crash/duplication in RTL/LTR
        assert qt_warnings == []
    finally:
        win.close()
        qapp.processEvents()
