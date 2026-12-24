"""Phase 11C tests: Templates (.xltx/.xltm), Native .ods, Extended Charts & Error Bars, and PivotTable Timeline Slicers."""

from __future__ import annotations

import gc
import json
import os
from pathlib import Path
import subprocess
import sys
import zipfile

from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QColor, QImage, QPainter
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QInputDialog

REPO_ROOT = Path(__file__).resolve().parents[2]


def _stage_pythonpath_env(extra: dict[str, str] | None = None) -> dict[str, str]:
    env = dict(os.environ)
    stage = REPO_ROOT / "build" / "wheel_stage"
    parts = [str(stage)] if stage.is_dir() else []
    parts.append(str(REPO_ROOT))
    if env.get("PYTHONPATH"):
        parts.append(env["PYTHONPATH"])
    env["PYTHONPATH"] = os.pathsep.join(parts)
    if extra:
        env.update(extra)
    return env


def _nonwhite_pixel_count(img: QImage, x0: int, y0: int, x1: int, y1: int) -> int:
    cnt = 0
    for y in range(max(0, y0), min(img.height(), y1)):
        for x in range(max(0, x0), min(img.width(), x1)):
            c = img.pixelColor(x, y)
            if c.red() < 248 or c.green() < 248 or c.blue() < 248:
                cnt += 1
    return cnt


def test_phase11c_templates_xltx_xltm_ods_and_backstage_flow(
    qtbot, tmp_path: Path, monkeypatch
) -> None:
    from hms_excel.app import ExcelMainWindow
    from hms_excel.bridge import WorkbookBridge
    from hms_excel.os_integration import EXTENSION_METADATA, SUPPORTED_EXTENSIONS

    for ext in (".xltx", ".xltm", ".ods"):
        assert ext in SUPPORTED_EXTENSIONS
        assert ext in EXTENSION_METADATA

    # 1. Build a rich workbook and verify .xltx, .xltm, .ods roundtrips
    b = WorkbookBridge()
    b.add_sheet("HiddenMeta")
    b.set_sheet_visibility("hidden", sheet="HiddenMeta")
    b.set_cell_input(0, 0, "Template Header", sheet="Sheet1")
    b.set_cell_input(1, 0, "42", sheet="Sheet1")
    b.set_cell_input(1, 1, "=A2*3", sheet="Sheet1")
    b.merge_cells(2, 0, 2, 1, sheet="Sheet1")
    b.set_cell_input(2, 0, "Merged Footer", sheet="Sheet1")
    b.apply_style_range(
        0,
        0,
        0,
        1,
        {"font": {"bold": True, "size_pt": 13.0, "color_rgb": 0x1F4E79}},
        sheet="Sheet1",
    )
    b.set_cell_input(0, 0, "HiddenNote", sheet="HiddenMeta")

    xltx_path = tmp_path / "report.xltx"
    xltm_path = tmp_path / "macro_report.xltm"
    ods_path = tmp_path / "calc_export.ods"

    b.save_file(xltx_path)
    b.save_file(xltm_path)
    b.save_ods(ods_path)

    with zipfile.ZipFile(xltx_path) as zf:
        ct = zf.read("[Content_Types].xml").decode("utf-8")
        assert "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml" in ct
    with zipfile.ZipFile(xltm_path) as zf:
        ct = zf.read("[Content_Types].xml").decode("utf-8")
        assert "application/vnd.ms-excel.template.macroEnabled.main+xml" in ct
    with zipfile.ZipFile(ods_path) as zf:
        names = set(zf.namelist())
        assert {"mimetype", "content.xml", "styles.xml"} <= names
        assert zf.read("mimetype").decode("utf-8").strip() == "application/vnd.oasis.opendocument.spreadsheet"

    for p in (xltx_path, xltm_path, ods_path):
        b2 = WorkbookBridge()
        b2.open_file(p)
        assert b2.get_cell_value(0, 0, sheet="Sheet1") == "Template Header"
        assert b2.get_cell_value(1, 1, sheet="Sheet1") == 126.0
        assert b2.get_cell_value(2, 0, sheet="Sheet1") == "Merged Footer"
        assert (2, 0, 2, 1) in b2.merged_ranges("Sheet1")
        assert b2.get_sheet_visibility("HiddenMeta") == "hidden"

    # 2. Opening a template instantiates an unsaved workbook (current_file_path is None)
    b_inst = WorkbookBridge()
    b_inst.new_from_template(xltx_path)
    assert b_inst.current_file_path is None
    assert b_inst.get_cell_value(0, 0, sheet="Sheet1") == "Template Header"
    assert b_inst.get_cell_value(1, 1, sheet="Sheet1") == 126.0

    # 3. Backstage featured templates + Open Template dialog flow
    win = ExcelMainWindow()
    qtbot.addWidget(win)
    win.open_backstage("New")
    tpl_ids = [
        win.backstage.templates_list.item(i).data(Qt.ItemDataRole.UserRole)
        for i in range(win.backstage.templates_list.count())
    ]
    assert "monthly_budget" in tpl_ids
    assert "invoice_tracker" in tpl_ids

    win.backstage.templates_list.setCurrentRow(tpl_ids.index("monthly_budget"))
    win.backstage.use_template_btn.click()
    assert win.bridge.current_file_path is None
    assert "Budget" in str(win.bridge.get_cell_value(0, 0) or "")

    monkeypatch.setattr(
        "PySide6.QtWidgets.QFileDialog.getOpenFileName",
        lambda *a, **kw: (str(xltx_path), ""),
    )
    win.open_backstage("New")
    win.backstage.open_template_btn.click()
    assert win.bridge.current_file_path is None
    assert win.bridge.get_cell_value(0, 0) == "Template Header"
    assert win.bridge.get_cell_value(1, 1) == 126.0

    # Verify Open / Save subtitles and file dialog filters include all Phase 11C extensions
    from PySide6.QtWidgets import QLabel

    backstage_text = " ".join(lbl.text() for lbl in win.backstage.findChildren(QLabel))
    assert ".xltx" in backstage_text and ".xltm" in backstage_text and ".ods" in backstage_text

    captured_filters: list[str] = []

    def _fake_open_dlg(_p, _cap, _dir, filt="", *a, **kw):
        captured_filters.append(str(filt))
        return ("", "")

    def _fake_save_dlg(_p, _cap, _dir, filt="", *a, **kw):
        captured_filters.append(str(filt))
        return ("", "")

    monkeypatch.setattr("PySide6.QtWidgets.QFileDialog.getOpenFileName", _fake_open_dlg)
    monkeypatch.setattr("PySide6.QtWidgets.QFileDialog.getSaveFileName", _fake_save_dlg)
    win.open_file_dialog()
    win.save_file_as_dialog()
    assert len(captured_filters) == 2
    for flt in captured_filters:
        assert "*.xltx" in flt and "*.xltm" in flt and "*.ods" in flt


def test_phase11c_extended_charts_rendering_error_bars_legend_and_secondary_axis(
    qtbot, tmp_path: Path
) -> None:
    from hms_excel.bridge import WorkbookBridge
    from hms_excel.ui.charts.chart_renderer import paint_chart
    from hms_excel.ui.dialogs.chart_dialog import CHART_TYPE_CHOICES, ChartDialog

    b = WorkbookBridge()
    # Populate numeric sheet for Bubble, Stock OHLC, Surface
    rows = [
        ["X", "Y", "Size", "Open", "High", "Low", "Close"],
        [10, 20, 5, 100, 115, 95, 110],
        [20, 35, 15, 110, 125, 105, 102],
        [30, 50, 25, 102, 130, 99, 128],
    ]
    for r, vals in enumerate(rows):
        for c, v in enumerate(vals):
            b.set_cell_input(r, c, str(v), sheet="Sheet1")

    created_specs: list[tuple[str, int]] = []
    # Bubble & Bubble 3D (X=A2:A4, Y=B2:B4, Size=C2:C4)
    for ct, expected_ct in (("bubble", "bubble"), ("bubble3d", "bubble_3d")):
        ch = b.create_chart(
            ct,
            title=f"Chart {ct}",
            series=[
                {
                    "name": "Bubbles",
                    "categories_formula": "Sheet1!$A$2:$A$4",
                    "values_formula": "Sheet1!$B$2:$B$4",
                    "bubble_sizes_formula": "Sheet1!$C$2:$C$4",
                    "error_bars": {"error_type": "fixed", "direction": "both", "value": 4.0},
                }
            ],
            legend_pos="top",
        )
        created_specs.append((expected_ct, int(ch["id"])))

    # Stock HLC & Stock OHLC from selection heuristic
    ch_hlc = b.create_chart_from_selection(
        0, 4, 3, 6, chart_type="stock_hlc", title="Stock HLC"
    )
    created_specs.append(("stock_hlc", int(ch_hlc["id"])))
    ch_ohlc = b.create_chart_from_selection(
        0, 3, 3, 6, chart_type="stock_ohlc", title="Stock OHLC"
    )
    assert ch_ohlc["row_col"] == "columns"
    created_specs.append(("stock_ohlc", int(ch_ohlc["id"])))

    # Surface / Surface Heatmap / Surface Wireframe
    for ct in ("surface", "surface_heatmap", "surface_wireframe"):
        ch_s = b.create_chart_from_selection(
            0, 0, 3, 2, chart_type=ct, title=f"Surf {ct}"
        )
        created_specs.append((ct, int(ch_s["id"])))

    # Multi-series combo chart for ChartDialog test
    ch_dlg_target = b.create_chart(
        "column_clustered",
        title="Dialog Test",
        series=[
            {
                "name": "Primary",
                "categories_formula": "Sheet1!$A$2:$A$4",
                "values_formula": "Sheet1!$B$2:$B$4",
            },
            {
                "name": "Secondary",
                "categories_formula": "Sheet1!$A$2:$A$4",
                "values_formula": "Sheet1!$C$2:$C$4",
            },
        ],
    )

    # Render every extended chart to offscreen QImage and verify non-blank drawing + hit targets
    for expected_ct, cid in created_specs:
        snap = b.evaluate_chart_snapshot(cid)
        assert snap["chart_type"] == expected_ct
        if expected_ct.startswith("bubble"):
            assert snap["series"][0]["bubble_sizes"] == [5.0, 15.0, 25.0]
            assert snap["series"][0]["error_deltas"] == [4.0, 4.0, 4.0]

        img = QImage(420, 260, QImage.Format.Format_ARGB32)
        img.fill(QColor("#FFFFFF"))
        painter = QPainter(img)
        hits = paint_chart(painter, QRectF(0, 0, 420, 260), snap)
        painter.end()
        assert _nonwhite_pixel_count(img, 30, 30, 390, 230) > 120, f"{expected_ct} rendered blank"
        assert len(hits) >= 3, f"{expected_ct} produced too few hit targets: {len(hits)}"

    # OOXML roundtrip retains exact subtypes, bubble sizes & error bars
    xlsx_path = tmp_path / "extended_charts.xlsx"
    b.save_file(xlsx_path)
    b2 = WorkbookBridge()
    b2.open_file(xlsx_path)
    rt_types = {c["chart_type"] for c in b2.list_charts("Sheet1")}
    assert {ct for ct, _ in created_specs} <= rt_types
    bubble_rt = next(c for c in b2.list_charts("Sheet1") if c["chart_type"] == "bubble_3d")
    snap_rt = b2.evaluate_chart_snapshot(int(bubble_rt["id"]))
    assert snap_rt["series"][0]["bubble_sizes"] == [5.0, 15.0, 25.0]
    assert snap_rt["series"][0]["error_bars"]["error_type"] == "fixed"

    # ChartDialog UI controls for Extended Types, ErrorBars, full DataLabels, Legend & Secondary Axis
    choice_keys = {k for _, k in CHART_TYPE_CHOICES}
    assert {
        "bubble",
        "bubble_3d",
        "stock_hlc",
        "stock_ohlc",
        "surface",
        "surface_heatmap",
        "surface_wireframe",
    } <= choice_keys

    dlg = ChartDialog(b, chart_id=int(ch_dlg_target["id"]))
    qtbot.addWidget(dlg)
    dlg.legend_pos_combo.setCurrentIndex(dlg.legend_pos_combo.findData("right"))
    dlg.series_list.setCurrentRow(1)
    qtbot.waitUntil(lambda: dlg.series_list.currentRow() == 1)

    dlg.ser_axis_combo.setCurrentIndex(dlg.ser_axis_combo.findData("secondary"))
    dlg.chk_dl_val.setChecked(True)
    dlg.chk_dl_pct.setChecked(True)
    dlg.chk_dl_ser.setChecked(True)
    dlg.chk_dl_cat.setChecked(True)
    dlg.dl_pos_combo.setCurrentIndex(dlg.dl_pos_combo.findData("outEnd"))
    dlg.err_type_combo.setCurrentIndex(dlg.err_type_combo.findData("percentage"))
    dlg.err_dir_combo.setCurrentIndex(dlg.err_dir_combo.findData("plus"))
    dlg.err_val_spin.setValue(12.5)
    dlg.accept()

    updated = b.get_chart(int(ch_dlg_target["id"]))
    assert updated["legend_pos"] == "right"
    s2 = updated["series"][1]
    assert s2["axis_group"] == "secondary"
    assert s2["data_labels"]["show_value"] is True
    assert s2["data_labels"]["show_percent"] is True
    assert s2["data_labels"]["show_series_name"] is True
    assert s2["data_labels"]["show_category"] is True
    assert s2["data_labels"]["position"] == "outEnd"
    assert s2["error_bars"]["error_type"] == "percentage"
    assert s2["error_bars"]["direction"] == "plus"
    assert s2["error_bars"]["value"] == 12.5

    # Switching type_combo on a NEW ChartDialog must rebuild series & populate bubble_sizes_formula
    dlg_new = ChartDialog(b, default_chart_type="column_clustered", default_range=(0, 0, 3, 2))
    qtbot.addWidget(dlg_new)
    bub_idx = dlg_new.type_combo.findData("bubble")
    assert bub_idx >= 0
    dlg_new.type_combo.setCurrentIndex(bub_idx)
    QApplication.processEvents()
    assert dlg_new._series_override
    assert dlg_new._series_override[0].get("bubble_sizes_formula")
    dlg_new.accept()
    assert dlg_new.result_chart is not None
    assert dlg_new.result_chart["chart_type"] == "bubble"
    assert dlg_new.result_chart["series"][0]["bubble_sizes_formula"]


def test_phase11c_pivot_timeline_canvas_drag_granularity_pivotbuilder_and_roundtrip(
    qtbot, tmp_path: Path, monkeypatch
) -> None:
    from hms_excel.app import ExcelMainWindow
    from hms_excel.bridge import WorkbookBridge

    win = ExcelMainWindow()
    qtbot.addWidget(win)
    win.resize(1200, 760)
    win.show()
    QApplication.processEvents()

    # Source dataset with dates spanning 2024 Q1..2025 Q1
    src_rows = [
        ("OrderDate", "Region", "Sales"),
        ("2024-02-15", "North", "100"),
        ("2024-05-10", "South", "250"),
        ("2024-08-20", "West", "400"),
        ("2025-01-12", "North", "150"),
    ]
    for r, row_vals in enumerate(src_rows):
        for c, val in enumerate(row_vals):
            win.bridge.set_cell_input(r, c, val, sheet="Sheet1")

    pt = win.bridge.create_pivot_table(
        dest_sheet="Sheet1",
        top_left=(0, 5),
        source_sheet="Sheet1",
        source_range=(0, 0, 4, 2),
        name="SalesPivot",
        fields=[{"name": "Region", "orientation": "row"}],
        data_fields=[{"field": "Sales", "function": "sum", "name": "Sum of Sales"}],
    )
    sl = win.bridge.create_pivot_slicer(
        field_name="Region",
        cache_id=int(pt["cache_id"]),
        sheet="Sheet1",
        target_pivot_ids=[int(pt["id"])],
        x=600.0,
        y=20.0,
        width=140.0,
        height=140.0,
    )

    # 1. PivotBuilder "Insert Timeline" flow
    dlg = win.open_pivot_builder(pivot_id=int(pt["id"]))
    assert dlg is not None
    order_idx = next(
        i
        for i in range(dlg.avail_list.count())
        if dlg.avail_list.item(i).text() == "OrderDate"
    )
    dlg.avail_list.setCurrentRow(order_idx)
    dlg._insert_timeline_for_selected()
    dlg.accept()

    timelines = win.bridge.list_pivot_timelines("Sheet1")
    assert len(timelines) == 1
    tid = int(timelines[0]["id"])

    # Verify Ribbon command insert.timeline & pivot.insert_timeline
    ribbon_spec = json.loads(
        (REPO_ROOT / "data" / "excel_spec" / "ribbon_commands.json").read_text(encoding="utf-8")
    )
    cmd_ids = {
        c["id"]
        for section in ("tabs", "contextual_tabs")
        for t in ribbon_spec.get(section, [])
        for g in t.get("groups", [])
        for c in g.get("commands", [])
    }
    assert {"insert.timeline", "pivot.insert_timeline"} <= cmd_ids

    monkeypatch.setattr(QInputDialog, "getItem", lambda *a, **kw: ("OrderDate", True))
    win.bridge.set_selection((1, 5))
    win.execute_command("insert.timeline")
    assert len(win.bridge.list_pivot_timelines("Sheet1")) == 2
    second_tid = int(win.bridge.list_pivot_timelines("Sheet1")[1]["id"])
    win.bridge.delete_pivot_timeline(second_tid)
    assert len(win.bridge.list_pivot_timelines("Sheet1")) == 1

    # Position primary Timeline cleanly on canvas & render/interact via mouse
    win.bridge.update_pivot_timeline(tid, x=340.0, y=190.0, width=380.0, height=120.0)
    win.grid_canvas.select_timeline(tid)
    QApplication.processEvents()
    assert win.ribbon.is_contextual_tab_visible("TabPivotAnalyze")

    # Verify rendered canvas grabs non-white Timeline card pixels
    tl_rect = win.grid_canvas.timeline_screen_rect(tid)
    assert tl_rect is not None and tl_rect.width() > 200.0
    shot = win.grid_canvas.grab().toImage()
    assert (
        _nonwhite_pixel_count(
            shot,
            int(tl_rect.left() + 4),
            int(tl_rect.top() + 4),
            int(tl_rect.right() - 4),
            int(tl_rect.bottom() - 4),
        )
        > 200
    )

    # 2. Click 'Q' granularity pill on canvas
    q_rect = win.grid_canvas.timeline_granularity_screen_rect(tid, "quarters")
    assert q_rect is not None
    QTest.mouseClick(
        win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, q_rect.center().toPoint()
    )
    QApplication.processEvents()
    assert win.bridge.get_pivot_timeline(tid)["granularity"] == "quarters"

    # 3. Drag across buckets "2024 Q2" .. "2024 Q3" on canvas
    b_q2 = win.grid_canvas.timeline_bucket_screen_rect(tid, "2024 Q2")
    b_q3 = win.grid_canvas.timeline_bucket_screen_rect(tid, "2024 Q3")
    assert b_q2 is not None and b_q3 is not None
    QTest.mousePress(
        win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, b_q2.center().toPoint()
    )
    QTest.mouseMove(win.grid_canvas, b_q3.center().toPoint())
    QTest.mouseRelease(
        win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, b_q3.center().toPoint()
    )
    QApplication.processEvents()

    tl_state = win.bridge.get_pivot_timeline(tid)
    assert tl_state["start_date"] == "2024-04-01"
    assert tl_state["end_date"] == "2024-09-30"

    def _pivot_grand_total(br: WorkbookBridge) -> float | None:
        for rr in range(1, 10):
            if br.get_cell_value(rr, 5, sheet="Sheet1") == "Grand Total":
                val = br.get_cell_value(rr, 6, sheet="Sheet1")
                return float(val) if val is not None else None
        return None

    assert _pivot_grand_total(win.bridge) == 650.0
    north_item = next(
        it for it in win.bridge.get_slicer_items(int(sl["id"])) if it["value"] == "North"
    )
    assert north_item["has_data"] is False

    # 4. Clear filter via canvas '✕' button
    clr_rect = win.grid_canvas.timeline_clear_screen_rect(tid)
    assert clr_rect is not None
    QTest.mouseClick(
        win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, clr_rect.center().toPoint()
    )
    QApplication.processEvents()
    assert _pivot_grand_total(win.bridge) == 900.0

    # Re-apply Q2..Q3 filter for OOXML save test & test Delete/Undo
    win.bridge.set_timeline_selection(tid, start_date="2024-04-01", end_date="2024-09-30")
    assert _pivot_grand_total(win.bridge) == 650.0

    xlsx_path = tmp_path / "timeline_pivot.xlsx"
    win.bridge.save_file(xlsx_path)
    b_rt = WorkbookBridge()
    b_rt.open_file(xlsx_path)
    rt_tls = b_rt.list_pivot_timelines("Sheet1")
    assert len(rt_tls) == 1
    assert rt_tls[0]["granularity"] == "quarters"
    assert rt_tls[0]["start_date"] == "2024-04-01"
    assert rt_tls[0]["end_date"] == "2024-09-30"
    assert _pivot_grand_total(b_rt) == 650.0

    # Delete Timeline with Delete key restores 900.0; Undo brings it back at 650.0
    win.grid_canvas.select_timeline(tid)
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Delete)
    QApplication.processEvents()
    assert win.bridge.list_pivot_timelines("Sheet1") == []
    assert _pivot_grand_total(win.bridge) == 900.0
    assert win.bridge.undo() is True
    assert len(win.bridge.list_pivot_timelines("Sheet1")) == 1
    assert _pivot_grand_total(win.bridge) == 650.0

    # Horizontal scroll controls appear and advance on narrow/long daily Timeline cards
    win.bridge.update_pivot_timeline(tid, width=210.0)
    win.bridge.set_timeline_selection(tid, start_date="2024-04-01", end_date="2024-09-30", granularity="days")
    QApplication.processEvents()
    tl_ov = next(t for t in win.bridge.list_pivot_timelines("Sheet1") if int(t["id"]) == tid)
    ov_rect = win.grid_canvas.timeline_screen_rect(tid)
    assert ov_rect is not None
    lay0 = win.grid_canvas._timeline_layout_rects(tl_ov, ov_rect)
    assert lay0["prev_rect"] is not None and lay0["next_rect"] is not None
    assert lay0["scroll_offset"] == 0
    for _ in range(4):
        QTest.mouseClick(
            win.grid_canvas,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
            lay0["next_rect"].center().toPoint(),
        )
        QApplication.processEvents()
    lay1 = win.grid_canvas._timeline_layout_rects(tl_ov, ov_rect)
    assert lay1["scroll_offset"] >= lay0["vis_count"]
    vis_buckets = lay1["bucket_rects"]
    assert len(vis_buckets) >= 3

    # Clicking and dragging visible scrolled buckets past vis_count selects exact scrolled dates
    _, b_first, r_first = vis_buckets[0]
    QTest.mouseClick(
        win.grid_canvas,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
        r_first.center().toPoint(),
    )
    QApplication.processEvents()
    st_click = win.bridge.get_pivot_timeline(tid)
    assert st_click["start_date"] == b_first["start_date"]
    assert st_click["end_date"] == b_first["end_date"]

    _, b_last, r_last = vis_buckets[2]
    QTest.mousePress(
        win.grid_canvas,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
        r_first.center().toPoint(),
    )
    QTest.mouseMove(win.grid_canvas, r_last.center().toPoint())
    QTest.mouseRelease(
        win.grid_canvas,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
        r_last.center().toPoint(),
    )
    QApplication.processEvents()
    st_drag = win.bridge.get_pivot_timeline(tid)
    assert st_drag["start_date"] == b_first["start_date"]
    assert st_drag["end_date"] == b_last["end_date"]

    win.close()


def test_phase11c_directwrite_ribbon_widths_and_live_excel_oracle(tmp_path: Path) -> None:
    from hms_excel.bridge import WorkbookBridge
    from tests.oracle import is_excel_com_available
    from tests.oracle.run_differential import excel_app

    # 1. Native Windows DirectWrite Ribbon width check <= 1200px across all tabs + Insert/PivotAnalyze
    code = (
        "from PySide6.QtWidgets import QApplication\n"
        "from hms_excel.app import ExcelMainWindow\n"
        "app = QApplication([])\n"
        "w = ExcelMainWindow()\n"
        "w.resize(1200, 760)\n"
        "w.show()\n"
        "w.ribbon.ensure_all_tabs_built()\n"
        "w.ribbon.set_pivot_context(True)\n"
        "tabs = list(w.ribbon.tab_labels()) + ['Phân tích Pivot']\n"
        "for tab in tabs:\n"
        "    w.ribbon.select_tab(tab)\n"
        "    app.processEvents()\n"
        "    rw = w.ribbon.minimumSizeHint().width()\n"
        "    dw = w.ribbon._stack.currentWidget().minimumSizeHint().width()\n"
        "    print('DW_TAB', tab, rw, dw)\n"
        "    assert rw <= 1200 and dw <= 1200, f'Tab {tab} overflow under DirectWrite: rw={rw}, dw={dw}'\n"
        "w.close()\n"
    )
    env = _stage_pythonpath_env({"PYTHONIOENCODING": "utf-8"})
    env.pop("QT_QPA_PLATFORM", None)
    proc = subprocess.run(
        [sys.executable, "-c", code],
        cwd=str(REPO_ROOT),
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=45,
    )
    assert proc.returncode == 0, proc.stdout + "\n" + proc.stderr
    assert "DW_TAB Chèn" in proc.stdout
    assert "DW_TAB Phân tích Pivot" in proc.stdout

    # 2. Live Microsoft EXCEL.EXE 16.0 interoperability oracle for .xltx, extended charts, and timeline
    if not is_excel_com_available():
        return

    b_tpl = WorkbookBridge()
    b_tpl.set_cell_input(0, 0, "Quarter")
    b_tpl.set_cell_input(0, 1, "Target")
    b_tpl.set_cell_input(1, 0, "Q1")
    b_tpl.set_cell_input(1, 1, "100")
    xltx_path = tmp_path / "oracle_tpl.xltx"
    b_tpl.save_file(xltx_path)

    b_ch = WorkbookBridge()
    rows = [
        ["X", "Y", "Size", "Open", "High", "Low", "Close"],
        [10, 20, 5, 100, 115, 95, 110],
        [20, 35, 15, 110, 125, 105, 102],
        [30, 50, 25, 102, 130, 99, 128],
    ]
    for r, vals in enumerate(rows):
        for c, v in enumerate(vals):
            b_ch.set_cell_input(r, c, str(v), sheet="Sheet1")
    b_ch.create_chart(
        "bubble",
        series=[
            {
                "name": "Bub",
                "categories_formula": "Sheet1!$A$2:$A$4",
                "values_formula": "Sheet1!$B$2:$B$4",
                "bubble_sizes_formula": "Sheet1!$C$2:$C$4",
                "error_bars": {"error_type": "fixed", "direction": "both", "value": 3.0},
            }
        ],
    )
    b_ch.create_chart_from_selection(0, 3, 3, 6, chart_type="stock_ohlc", title="Stock")
    b_ch.create_chart_from_selection(0, 0, 3, 2, chart_type="surface_heatmap", title="Heat")
    charts_xlsx = tmp_path / "oracle_charts.xlsx"
    b_ch.save_file(charts_xlsx)

    b_tl = WorkbookBridge()
    tl_rows = [
        ("OrderDate", "Region", "Sales"),
        ("2024-02-15", "North", "100"),
        ("2024-05-10", "South", "250"),
        ("2024-08-20", "West", "400"),
    ]
    for r, rv in enumerate(tl_rows):
        for c, val in enumerate(rv):
            b_tl.set_cell_input(r, c, val, sheet="Sheet1")
    b_tl.apply_style_range(1, 0, 3, 0, {"num_format": "yyyy-mm-dd"}, sheet="Sheet1")
    pt = b_tl.create_pivot_table(
        dest_sheet="Sheet1",
        top_left=(0, 5),
        source_sheet="Sheet1",
        source_range=(0, 0, 3, 2),
        fields=[{"name": "Region", "orientation": "row"}],
        data_fields=[{"field": "Sales", "function": "sum", "name": "SumSales"}],
    )
    tl = b_tl.create_pivot_timeline(
        field_name="OrderDate",
        cache_id=int(pt["cache_id"]),
        sheet="Sheet1",
        target_pivot_ids=[int(pt["id"])],
        granularity="quarters",
    )
    b_tl.set_timeline_selection(int(tl["id"]), start_date="2024-04-01", end_date="2024-09-30")
    tl_xlsx = tmp_path / "oracle_timeline.xlsx"
    b_tl.save_file(tl_xlsx)

    with excel_app() as excel:
        wb1 = excel.Workbooks.Open(str(xltx_path), ReadOnly=True)
        try:
            assert str(wb1.Worksheets(1).Cells(1, 1).Value) == "Quarter"
        finally:
            wb1.Close(False)
            del wb1

        wb2 = excel.Workbooks.Open(str(charts_xlsx), ReadOnly=True)
        try:
            assert int(wb2.Worksheets(1).ChartObjects().Count) == 3
        finally:
            wb2.Close(False)
            del wb2

        wb3 = excel.Workbooks.Open(str(tl_xlsx), ReadOnly=True)
        try:
            assert int(wb3.SlicerCaches.Count) >= 1
            sc = wb3.SlicerCaches(1)
            assert int(sc.SlicerCacheType) == 2
            del sc
        finally:
            wb3.Close(False)
            del wb3
        gc.collect()
