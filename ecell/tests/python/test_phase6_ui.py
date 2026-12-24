from __future__ import annotations

import os

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QPointF, Qt, qInstallMessageHandler
from PySide6.QtGui import QColor, QImage
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge


PNG_1X1 = bytes(
    [
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
        0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
        0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
        0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53, 0xDE,
        0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41, 0x54,
        0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00, 0x00,
        0x03, 0x01, 0x01, 0x00, 0x18, 0xDD, 0x8D, 0xB0,
        0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44,
        0xAE, 0x42, 0x60, 0x82,
    ]
)


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


@pytest.fixture()
def qt_warnings():
    messages: list[str] = []

    def handler(msg_type, context, msg):
        name = getattr(msg_type, "name", str(msg_type))
        if "Warning" in name or "Critical" in name or "Fatal" in name:
            if "QFontDatabase: Cannot find font directory" in msg:
                return
            if "This plugin does not support propagateSizeHints()" in msg:
                return
            messages.append(f"{name}: {msg}")

    prev = qInstallMessageHandler(handler)
    try:
        yield messages
    finally:
        qInstallMessageHandler(prev)


def _image_nonwhite_pixels(img: QImage) -> int:
    bg = QColor("#FFFFFF").rgb()
    count = 0
    for y in range(0, img.height(), 4):
        for x in range(0, img.width(), 4):
            if img.pixel(x, y) != bg:
                count += 1
    return count


def test_chart_qpainter_renderer_all_types_and_hit_testing(qapp, qt_warnings):
    from hms_excel.ui.charts.chart_renderer import (
        hit_test_chart_targets,
        paint_chart,
        render_chart_to_image,
    )

    bridge = WorkbookBridge()
    rows = [
        ("Cat", "Sales", "Margin", "Delta"),
        ("Q1", "100", "0.20", "100"),
        ("Q2", "150", "0.25", "50"),
        ("Q3", "130", "0.18", "-20"),
        ("Q4", "220", "0.32", "130"),
    ]
    for r, row in enumerate(rows):
        for c, v in enumerate(row):
            bridge.set_cell_input(r, c, v)

    chart_types = [
        "column_clustered",
        "column_stacked",
        "column_stacked_100",
        "bar_clustered",
        "bar_stacked",
        "line_markers",
        "area_stacked",
        "pie",
        "pie_exploded",
        "doughnut",
        "xy_scatter_lines",
        "radar_filled",
        "waterfall",
    ]
    for ct in chart_types:
        ch = bridge.create_chart(
            chart_type=ct,
            title=f"Chart {ct}",
            series=[
                {
                    "name_formula": "Sheet1!$B$1",
                    "categories_formula": "Sheet1!$A$2:$A$5",
                    "values_formula": "Sheet1!$B$2:$B$5",
                    "waterfall_totals": [3] if ct == "waterfall" else [],
                },
                {
                    "name_formula": "Sheet1!$D$1",
                    "categories_formula": "Sheet1!$A$2:$A$5",
                    "values_formula": "Sheet1!$D$2:$D$5",
                },
            ],
        )
        snap = bridge.evaluate_chart_snapshot(ch["id"])
        img, targets = render_chart_to_image(snap, 420, 260)
        assert not img.isNull()
        assert _image_nonwhite_pixels(img) > 100, f"Chart {ct} rendered blank"
        assert len(targets) >= 4, f"Missing hit targets for {ct}"
        tgt = targets[-1]
        pt = tgt.center
        if pt is None and tgt.bounds is not None:
            pt = tgt.bounds.center()
        assert pt is not None
        hit = hit_test_chart_targets(targets, pt)
        assert hit is not None
        assert hit.series_index == tgt.series_index
        assert hit.point_index == tgt.point_index

    # Combo chart with secondary Y axis + linear trendline + equation/R^2
    combo = bridge.create_chart(
        chart_type="column_clustered",
        title="Combo Chart",
        series=[
            {
                "name_formula": "Sheet1!$B$1",
                "categories_formula": "Sheet1!$A$2:$A$5",
                "values_formula": "Sheet1!$B$2:$B$5",
                "chart_type": "column_clustered",
                "axis_group": "primary",
                "trendlines": [
                    {
                        "trend_type": "linear",
                        "display_equation": True,
                        "display_r_squared": True,
                    }
                ],
            },
            {
                "name_formula": "Sheet1!$C$1",
                "categories_formula": "Sheet1!$A$2:$A$5",
                "values_formula": "Sheet1!$C$2:$C$5",
                "chart_type": "line_markers",
                "axis_group": "secondary",
            },
        ],
    )
    combo_snap = bridge.evaluate_chart_snapshot(combo["id"])
    combo_img, combo_targets = render_chart_to_image(combo_snap, 460, 280)
    assert _image_nonwhite_pixels(combo_img) > 150
    assert len(combo_targets) >= 8
    assert qt_warnings == []


def test_grid_canvas_sparklines_comments_drawings_slicers_and_interactions(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1280, 800)
    win.show()
    qapp.processEvents()

    # Seed table for Pivot + Slicer + Sparklines + Comment
    data = [
        ("Region", "Q1", "Q2", "Q3", "Q4"),
        ("East", "100", "120", "80", "140"),
        ("West", "200", "150", "220", "180"),
    ]
    for r, row in enumerate(data):
        for c, v in enumerate(row):
            win.bridge.set_cell_input(r, c, v)

    # Sparkline at F2:F3
    win.bridge.create_sparkline_group(
        "B2:E3",
        "F2:F3",
        spark_type="column",
        show_high=True,
        show_negative=True,
    )
    # Comment on A1
    win.bridge.set_comment(0, 0, "Primary region header", author="Idris")

    # Floating Shape, TextBox, Picture, Chart
    sh = win.bridge.add_shape(
        preset="round_rect",
        text="KPI",
        x=180.0,
        y=100.0,
        width=120.0,
        height=60.0,
        style={"fill_rgb": 0x4472C4, "font_rgb": 0xFFFFFF},
    )
    win.bridge.add_picture(PNG_1X1, x=320.0, y=100.0, width=60.0, height=60.0)
    ch = win.bridge.create_chart_from_selection(
        0, 0, 2, 4, chart_type="column_clustered", x=420.0, y=40.0, width=320.0, height=200.0
    )

    # PivotTable + Interactive Slicer
    pt = win.bridge.create_pivot_table(
        source_sheet="Sheet1",
        source_range=(0, 0, 2, 4),
        dest_sheet="Sheet1",
        top_left=(12, 0),
        fields=[{"name": "Region", "orientation": "row"}],
        data_fields=[{"field_name": "Q1", "function": "sum", "caption": "SumQ1"}],
    )
    slicer = win.bridge.create_pivot_slicer(
        pivot_id=pt["id"],
        field_name="Region",
        x=260.0,
        y=260.0,
        width=150.0,
        height=160.0,
    )
    win.bridge.set_cell_input(10, 0, '=GETPIVOTDATA("SumQ1", A13)')
    assert win.bridge.get_cell_value(10, 0) == pytest.approx(300.0)

    win.grid_canvas.repaint()
    qapp.processEvents()

    # Click Chart -> selects drawing, exposes 8 handles & TabChartDesign contextual tab
    chart_rect = win.grid_canvas.drawing_screen_rect(ch["drawing_id"])
    assert chart_rect is not None
    QTest.mouseClick(
        win.grid_canvas,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
        chart_rect.center().toPoint(),
    )
    qapp.processEvents()
    assert win.grid_canvas.selected_drawing_id() == ch["drawing_id"]
    assert len(win.grid_canvas.selected_drawing_handles()) == 8
    assert win.ribbon.is_contextual_tab_visible("TabChartDesign") is True

    # Click shape -> drag-move & bottom-right handle resize
    sh_rect = win.grid_canvas.drawing_screen_rect(sh["id"])
    assert sh_rect is not None
    start_pt = sh_rect.center().toPoint()
    QTest.mousePress(win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, start_pt)
    QTest.mouseMove(win.grid_canvas, start_pt + (QPointF(24.0, 16.0).toPoint()))
    QTest.mouseRelease(
        win.grid_canvas,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
        start_pt + (QPointF(24.0, 16.0).toPoint()),
    )
    qapp.processEvents()
    moved = [d for d in win.bridge.list_drawings() if d["id"] == sh["id"]][0]
    assert moved["rect"][0] > 195.0

    # Handle resize SE
    handles = win.grid_canvas.selected_drawing_handles()
    se_pt = handles["se"].center().toPoint()
    QTest.mousePress(win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, se_pt)
    QTest.mouseMove(win.grid_canvas, se_pt + QPointF(30.0, 20.0).toPoint())
    QTest.mouseRelease(
        win.grid_canvas,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
        se_pt + QPointF(30.0, 20.0).toPoint(),
    )
    qapp.processEvents()
    resized = [d for d in win.bridge.list_drawings() if d["id"] == sh["id"]][0]
    assert resized["rect"][2] > 140.0

    # Delete key deletes selected drawing, Ctrl+Z restores
    win.grid_canvas.setFocus()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Delete)
    qapp.processEvents()
    assert not any(d["id"] == sh["id"] for d in win.bridge.list_drawings())
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert any(d["id"] == sh["id"] for d in win.bridge.list_drawings())

    # Click Slicer item "East" on GridCanvas -> live PivotTable recalculation!
    slicer_item_rect = win.grid_canvas.slicer_item_screen_rect(slicer["id"], "East")
    assert slicer_item_rect is not None
    QTest.mouseClick(
        win.grid_canvas,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
        slicer_item_rect.center().toPoint(),
    )
    qapp.processEvents()
    assert win.bridge.get_cell_value(10, 0) == pytest.approx(100.0)

    # Ctrl+Click "West" -> multi-select restores both (300.0)
    west_rect = win.grid_canvas.slicer_item_screen_rect(slicer["id"], "West")
    assert west_rect is not None
    QTest.mouseClick(
        win.grid_canvas,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.ControlModifier,
        west_rect.center().toPoint(),
    )
    qapp.processEvents()
    assert win.bridge.get_cell_value(10, 0) == pytest.approx(300.0)

    # Jump cursor into PivotTable -> TabPivotAnalyze becomes visible
    win.grid_canvas.jump_to_a1("A14")
    qapp.processEvents()
    assert win.ribbon.is_contextual_tab_visible("TabPivotAnalyze") is True

    # Show all comments toggle + hover callout repaint
    win.ribbon.command_button("review.show_comments").click()
    qapp.processEvents()
    assert win.grid_canvas.show_all_comments() is True
    win.grid_canvas.repaint()
    qapp.processEvents()

    win.close()
    assert qt_warnings == []


def test_phase6_ribbon_and_dialogs_smoke_and_crud(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1280, 800)
    win.show()
    qapp.processEvents()

    expected_btns = [
        "insert.pictures",
        "insert.shapes",
        "insert.textbox",
        "insert.chart_column",
        "insert.chart_line",
        "insert.chart_pie",
        "insert.chart_bar",
        "insert.chart_area",
        "insert.chart_scatter",
        "insert.chart_gallery",
        "insert.sparkline_line",
        "insert.sparkline_column",
        "insert.sparkline_winloss",
        "insert.pivot",
        "insert.slicer",
        "review.new_comment",
        "review.edit_comment",
        "review.delete_comment",
        "review.show_comments",
        "chart.edit_dialog",
        "chart.switch_row_col",
        "chart.change_type",
        "chart.toggle_legend",
        "chart.add_trendline",
        "chart.bring_front",
        "chart.send_back",
        "chart.delete",
        "pivot.builder",
        "pivot.refresh",
        "pivot.refresh_all",
        "pivot.insert_slicer",
        "pivot.toggle_row_totals",
        "pivot.toggle_col_totals",
        "pivot.delete",
    ]
    for cid in expected_btns:
        btn = win.ribbon.command_button(cid)
        assert btn is not None, f"Missing Phase 6 ribbon button: {cid}"
        assert not btn.icon().isNull(), f"Null icon on {cid}"

    # Seed sample data
    rows = [
        ("Region", "Category", "Sales", "Cost"),
        ("East", "Widgets", "100", "40"),
        ("West", "Gadgets", "250", "90"),
    ]
    for r, row in enumerate(rows):
        for c, v in enumerate(row):
            win.bridge.set_cell_input(r, c, v)

    # SparklineDialog
    win.grid_canvas.jump_to_a1("C2:C3")
    sp_dlg = win.open_sparkline_dialog(default_type="line")
    assert sp_dlg is not None and sp_dlg.isVisible()
    sp_dlg.set_inputs(data_range="C2:D2", location_range="E2", spark_type="line")
    sp_dlg.accept()
    qapp.processEvents()
    assert len(win.bridge.list_sparkline_groups()) == 1

    # ChartDialog
    win.grid_canvas.jump_to_a1("A1:D3")
    ch_dlg = win.open_chart_dialog()
    assert ch_dlg is not None and ch_dlg.isVisible()
    ch_dlg.set_chart_config(chart_type="bar_clustered", title="Sales vs Cost")
    ch_dlg.accept()
    qapp.processEvents()
    assert len(win.bridge.list_charts()) == 1
    assert win.bridge.list_charts()[0]["chart_type"] == "bar_clustered"

    # PivotBuilderPane
    win.grid_canvas.jump_to_a1("A1:D3")
    pb = win.open_pivot_builder()
    assert pb is not None and pb.isVisible()
    pb.configure_pivot(
        dest_sheet="Sheet1",
        dest_top_left="A8",
        row_fields=["Region"],
        col_fields=["Category"],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "SumSales"}],
        calculated_fields=[{"name": "Margin", "formula": "=Sales - Cost"}],
    )
    pb.apply_pivot()
    qapp.processEvents()
    assert len(win.bridge.list_pivot_tables()) == 1
    pb.close()

    # CommentDialog
    win.grid_canvas.jump_to_a1("A1")
    cmt_dlg = win.open_comment_dialog()
    assert cmt_dlg is not None and cmt_dlg.isVisible()
    cmt_dlg.set_comment_values("Header note", author="Idris")
    cmt_dlg.accept()
    qapp.processEvents()
    assert win.bridge.get_cell_comment(0, 0) == "Header note"

    win.close()
    assert qt_warnings == []


def test_grid_canvas_sparse_scroll_and_freeze_quadrant_clipping(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(900, 620)
    win.show()
    qapp.processEvents()

    win.bridge.set_freeze_panes(2, 1)
    d_frozen = win.bridge.add_shape("rectangle", x=4.0, y=4.0, width=48.0, height=30.0)
    # Row 10002, Col 2 -> sheet Y = 10002 * 20 = 200040.0
    d_scroll = win.bridge.add_shape("rectangle", x=128.0, y=10002 * 20.0, width=120.0, height=60.0)
    # Row 9999, Col 2 -> scrolled above freeze split when top_row = 10000
    d_clip = win.bridge.add_shape("rectangle", x=128.0, y=9999 * 20.0, width=120.0, height=60.0)

    canvas = win.grid_canvas
    canvas.scroll_to(10000, 1)

    orig_is_row_hidden = canvas._bridge.is_row_hidden
    orig_get_row_height = canvas._bridge.get_row_height
    row_loop_calls = {"count": 0}

    def counted_hidden(r):
        row_loop_calls["count"] += 1
        return orig_is_row_hidden(r)

    def counted_height(r):
        row_loop_calls["count"] += 1
        return orig_get_row_height(r)

    canvas._bridge.is_row_hidden = counted_hidden  # type: ignore[method-assign]
    canvas._bridge.get_row_height = counted_height  # type: ignore[method-assign]
    try:
        r_frozen = canvas.drawing_screen_rect(int(d_frozen["id"]))
        r_scroll = canvas.drawing_screen_rect(int(d_scroll["id"]))
        canvas.grab()
    finally:
        canvas._bridge.is_row_hidden = orig_is_row_hidden  # type: ignore[method-assign]
        canvas._bridge.get_row_height = orig_get_row_height  # type: ignore[method-assign]

    assert row_loop_calls["count"] < 200
    assert r_frozen is not None and r_scroll is not None
    rh_w = float(canvas._row_header_width())
    ch_h = float(canvas._col_header_height())
    assert abs(r_frozen.left() - (rh_w + 4.0)) < 1.5
    assert abs(r_frozen.top() - (ch_h + 4.0)) < 1.5
    # freeze_y = 2 * 20 = 40 -> row 10000 sits at ch_h + 40; row 10002 sits at ch_h + 80
    assert abs(r_scroll.top() - (ch_h + 80.0)) < 1.5

    # Clipped scrolled drawing (row 9999) must NOT hit-test inside frozen rows or col header
    assert canvas._hit_test_drawings(QPointF(rh_w + 64.0 + 40.0, ch_h + 10.0)) is None
    assert canvas._hit_test_drawings(QPointF(rh_w + 64.0 + 40.0, 4.0)) is None
    assert canvas._hit_test_drawings(QPointF(r_scroll.center().x(), r_scroll.center().y())) is not None
    _ = d_clip
    win.close()
    assert qt_warnings == []


def test_chart_renderer_polar_hittest_secondary_trendline_and_nonfinite(qapp):
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QPainter
    from hms_excel.ui.charts.chart_renderer import hit_test_chart_targets, paint_chart, render_chart_to_image

    # 1. Doughnut hole & outside wedge must NOT fall through to bounding box
    donut_snap = {
        "chart_type": "doughnut",
        "title": None,
        "show_legend": False,
        "hole_size_pct": 60,
        "series": [
            {
                "index": 0,
                "name": "S1",
                "categories": ["A", "B"],
                "values": [50.0, 50.0],
                "trendlines": [],
            }
        ],
    }
    img = QImage(300, 260, QImage.Format.Format_ARGB32)
    img.fill(Qt.GlobalColor.white)
    painter = QPainter(img)
    targets = paint_chart(painter, QRectF(0.0, 0.0, 300.0, 260.0), donut_snap)
    painter.end()
    assert len(targets) == 2
    origin = targets[0].polar_origin
    assert origin is not None
    assert targets[0].inner_radius > 10.0
    # Center inside hole -> None (previously fell through to bounds!)
    assert hit_test_chart_targets(targets, origin) is None
    # Corner far outside circle -> None
    assert hit_test_chart_targets(targets, QPointF(10.0, 10.0)) is None
    # Point inside wedge 0 annulus (right of center, 3 o'clock)
    mid_r = (targets[0].inner_radius + targets[0].outer_radius) / 2.0
    assert hit_test_chart_targets(targets, QPointF(origin.x() + mid_r, origin.y())) is targets[0]

    # 2. Secondary-axis trendline coordinates must map via secondary Y axis in cartesian & scatter
    class _PathRecorder(QPainter):
        def __init__(self, device):
            super().__init__(device)
            self.recorded_dashed_paths: list[list[float]] = []

        def drawPath(self, path):  # noqa: N802
            if self.pen().style() == Qt.PenStyle.DashLine and path.elementCount() >= 2:
                ys = [path.elementAt(i).y for i in range(path.elementCount())]
                self.recorded_dashed_paths.append(ys)
            super().drawPath(path)

    for ct, extra in (
        ("column_clustered", {}),
        ("xy_scatter_lines", {"x_values": [1.0, 2.0, 3.0]}),
    ):
        snap_sec = {
            "chart_type": ct,
            "title": None,
            "show_legend": False,
            "has_secondary_axis": True,
            "x_axis": {},
            "y_axis": {"min": 0.0, "max": 100.0},
            "secondary_y_axis": {"min": 0.0, "max": 4000.0},
            "series": [
                {
                    "index": 0,
                    "name": "Prim",
                    "axis_group": "primary",
                    "categories": ["A", "B", "C"],
                    "x_values": [1.0, 2.0, 3.0],
                    "values": [10.0, 20.0, 30.0],
                    "trendlines": [],
                },
                {
                    "index": 1,
                    "name": "Sec",
                    "axis_group": "secondary",
                    "categories": ["A", "B", "C"],
                    "x_values": [1.0, 2.0, 3.0],
                    "values": [1000.0, 2000.0, 3000.0],
                    **extra,
                    "trendlines": [
                        {
                            "trend_type": "linear",
                            "points": [[1.0, 1000.0], [3.0, 3000.0]],
                            "display_equation": False,
                            "display_r_squared": False,
                        }
                    ],
                },
            ],
        }
        s_img = QImage(360, 260, QImage.Format.Format_ARGB32)
        s_img.fill(Qt.GlobalColor.white)
        rec = _PathRecorder(s_img)
        tgs = paint_chart(rec, QRectF(0.0, 0.0, 360.0, 260.0), snap_sec)
        rec.end()
        assert len(rec.recorded_dashed_paths) == 1
        y_start, y_end = rec.recorded_dashed_paths[0][0], rec.recorded_dashed_paths[0][-1]
        # Secondary series point 0 is at 1000/4000, point 2 is at 3000/4000
        sec_tgs = [t for t in tgs if t.series_index == 1]
        assert len(sec_tgs) == 3
        exp0 = sec_tgs[0].bounds.top() if ct == "column_clustered" else sec_tgs[0].center.y()
        exp2 = sec_tgs[2].bounds.top() if ct == "column_clustered" else sec_tgs[2].center.y()
        assert abs(y_start - exp0) < 2.0
        assert abs(y_end - exp2) < 2.0

    # 3. Non-finite values (NaN / +Inf / -Inf) never raise ValueError / OverflowError
    for ct in ("column_clustered", "xy_scatter", "radar", "pie", "waterfall"):
        nf_snap = {
            "chart_type": ct,
            "title": "NonFinite",
            "x_axis": {"min": float("nan"), "max": float("inf")},
            "y_axis": {"min": float("-inf"), "major_unit": float("nan")},
            "series": [
                {
                    "index": 0,
                    "name": "Bad",
                    "categories": ["A", "B", "C"],
                    "x_values": [float("nan"), 2.0, float("inf")],
                    "values": [float("nan"), float("inf"), float("-inf")],
                    "waterfall_steps": [
                        {"start": float("nan"), "end": float("inf"), "value": 1.0, "category": "A", "kind": "increase"}
                    ]
                    if ct == "waterfall"
                    else [],
                    "trendlines": [
                        {"trend_type": "linear", "points": [[1.0, float("nan")], [2.0, 5.0]], "r_squared": float("nan")}
                    ],
                }
            ],
        }
        nf_img, _ = render_chart_to_image(nf_snap, 280, 200)
        assert not nf_img.isNull()


def test_chart_dialog_live_preview_and_series_persistence(qapp, qt_warnings):
    from hms_excel.ui.dialogs.chart_dialog import ChartDialog

    bridge = WorkbookBridge()
    for r, row in enumerate(
        [
            ("Cat", "Sales", "Cost"),
            ("Jan", "100", "40"),
            ("Feb", "250", "90"),
            ("Mar", "180", "70"),
        ]
    ):
        for c, v in enumerate(row):
            bridge.set_cell_input(r, c, v)

    dlg = ChartDialog(bridge, default_range=(0, 0, 3, 2))
    assert dlg._last_preview_snapshot.get("row_col") == "columns"
    assert len(dlg._series_override or []) == 2

    # Flip row/col orientation -> rebuilds _series_override + preview updates
    rc_row_idx = dlg.row_col_combo.findData("rows")
    dlg.row_col_combo.setCurrentIndex(rc_row_idx)
    qapp.processEvents()
    assert dlg._last_preview_snapshot.get("row_col") == "rows"
    assert len(dlg._series_override or []) == 3

    # Flip back to columns, customize color_rgb & Show Data Labels ONLY (no trendline/sec axis)
    dlg.row_col_combo.setCurrentIndex(dlg.row_col_combo.findData("columns"))
    qapp.processEvents()
    dlg._series_override[0]["color_rgb"] = 0xFF3366
    dlg.chk_dl_val.setChecked(True)
    qapp.processEvents()
    assert dlg._last_preview_snapshot["series"][0]["color_rgb"] == 0xFF3366
    assert dlg._last_preview_snapshot["series"][0]["data_labels"]["show_value"] is True

    dlg.accept()
    assert dlg.result_chart is not None
    cid = int(dlg.result_chart["id"])
    created = bridge.get_chart(cid)
    assert created["series"][0]["color_rgb"] == 0xFF3366
    assert created["series"][0]["data_labels"]["show_value"] is True

    # Open existing chart in Edit mode -> live preview must reflect edits BEFORE accept()
    ed = ChartDialog(bridge, chart_id=cid)
    ed.title_edit.setText("Live Edit Title")
    ed.ser_axis_combo.setCurrentIndex(ed.ser_axis_combo.findData("secondary"))
    ed.trend_combo.setCurrentIndex(ed.trend_combo.findData("linear"))
    qapp.processEvents()
    assert ed._last_preview_snapshot.get("title") == "Live Edit Title"
    assert ed._last_preview_snapshot["series"][0]["axis_group"] == "secondary"
    assert len(ed._last_preview_snapshot["series"][0]["trendlines"]) == 1
    ed.title_edit.setText("")
    ed.accept()
    assert bridge.get_chart(cid)["title"] is None
    assert qt_warnings == []


def test_grid_canvas_float_hover_clears_comment_and_slicer_double_click_priority(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(900, 620)
    win.show()
    qapp.processEvents()

    for r, row in enumerate([("Reg", "Sales"), ("East", "100"), ("West", "200")]):
        for c, v in enumerate(row):
            win.bridge.set_cell_input(r, c, v)
    win.bridge.set_comment(1, 1, "B2 note")
    pt = win.bridge.create_pivot_table(
        dest_sheet="Sheet1",
        top_left="A6",
        source_range="A1:B3",
        fields=[{"name": "Reg", "orientation": "row"}],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "SumSales"}],
    )
    ch = win.bridge.create_chart("column_clustered", x=60.0, y=20.0, width=280.0, height=180.0)
    sl = win.bridge.create_pivot_slicer(
        field_name="Reg",
        sheet="Sheet1",
        pivot_id=int(pt["id"]),
        x=70.0,
        y=30.0,
        width=140.0,
        height=120.0,
    )
    qapp.processEvents()

    canvas = win.grid_canvas
    ch_drw_id = int(ch["drawing_id"])
    ch_rect = canvas.drawing_screen_rect(ch_drw_id)
    sl_rect = canvas.slicer_screen_rect(int(sl["id"]))
    assert ch_rect is not None and sl_rect is not None

    # Hovering slicer clears _hovered_comment_cell
    canvas._hovered_comment_cell = (1, 1)
    assert canvas._update_float_hover(sl_rect.center()) is True
    assert canvas._hovered_comment_cell is None

    # Hovering chart-only region clears _hovered_comment_cell
    canvas._hovered_comment_cell = (1, 1)
    chart_only = QPointF(ch_rect.right() - 12.0, ch_rect.center().y())
    assert canvas._update_float_hover(chart_only) is True
    assert canvas._hovered_comment_cell is None

    # Double-clicking overlap between slicer & underlying chart prioritizes slicer and does NOT open chart dialog
    chart_edit_calls: list[int] = []
    canvas.chart_edit_requested.connect(chart_edit_calls.append)
    assert canvas._handle_float_double_click(sl_rect.center()) is True
    assert canvas.selected_slicer_id() == int(sl["id"])
    assert chart_edit_calls == []

    win.close()
    assert qt_warnings == []


def test_app_active_pivot_slicer_multi_pivot_and_deselection_sync(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(900, 620)
    win.show()
    qapp.processEvents()

    for r, row in enumerate([("Reg", "Sales"), ("East", "100"), ("West", "200")]):
        for c, v in enumerate(row):
            win.bridge.set_cell_input(r, c, v)

    pt1 = win.bridge.create_pivot_table(
        dest_sheet="Sheet1",
        top_left="A5",
        source_range="A1:B3",
        fields=[{"name": "Reg", "orientation": "row"}],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "Sum1"}],
    )
    pt2 = win.bridge.create_pivot_table(
        dest_sheet="Sheet1",
        top_left="A12",
        source_range="A1:B3",
        fields=[{"name": "Reg", "orientation": "row"}],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "Sum2"}],
    )
    sl2 = win.bridge.create_pivot_slicer(
        field_name="Reg",
        sheet="Sheet1",
        pivot_id=int(pt2["id"]),
        target_pivot_ids=[int(pt2["id"])],
        x=260.0,
        y=20.0,
    )
    qapp.processEvents()

    # Active cell outside any pivot -> selecting slicer resolves PT2, shows TabPivotAnalyze, and syncs Grand Total toggles!
    win.bridge.update_pivot_table(int(pt2["id"]), row_grand_totals=False, col_grand_totals=True)
    win.bridge.set_selection((25, 4))
    win.grid_canvas.select_slicer(int(sl2["id"]))
    qapp.processEvents()
    tab_btn, _, _ = win.ribbon._contextual_buttons["TabPivotAnalyze"]
    row_tot_btn = win.ribbon.command_button("pivot.toggle_row_totals")
    col_tot_btn = win.ribbon.command_button("pivot.toggle_col_totals")
    assert tab_btn.isVisible() is True
    active = win._active_pivot()
    assert active is not None and int(active["id"]) == int(pt2["id"])
    assert row_tot_btn.isChecked() is False
    assert col_tot_btn.isChecked() is True

    # Clicking Col Grand Totals button while active cell is outside any pivot toggles PT2 and syncs checked state
    col_tot_btn.click()
    qapp.processEvents()
    assert win.bridge.get_pivot_table(int(pt2["id"]))["col_grand_totals"] is False
    assert win.bridge.get_pivot_table(int(pt1["id"]))["col_grand_totals"] is True
    assert col_tot_btn.isChecked() is False

    # Deselecting slicer while outside any pivot hides TabPivotAnalyze
    win.grid_canvas._clear_float_selection()
    qapp.processEvents()
    assert tab_btn.isVisible() is False

    # Active cell inside PT1: selecting slicer resolves PT2 (with PT2's toggle states); deselecting restores PT1 context & toggle states!
    win.bridge.set_selection((5, 0))
    win.grid_canvas.select_slicer(int(sl2["id"]))
    qapp.processEvents()
    assert int(win._active_pivot()["id"]) == int(pt2["id"])
    assert row_tot_btn.isChecked() is False
    assert col_tot_btn.isChecked() is False
    win.grid_canvas._clear_float_selection()
    qapp.processEvents()
    assert tab_btn.isVisible() is True
    assert int(win._active_pivot()["id"]) == int(pt1["id"])
    assert row_tot_btn.isChecked() is True
    assert col_tot_btn.isChecked() is True

    win.close()
    assert qt_warnings == []


def test_app_refresh_all_pivots_multi_sheet_single_undo(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(900, 620)
    win.show()
    qapp.processEvents()

    for r, row in enumerate([("Reg", "Sales"), ("East", "100"), ("West", "200")]):
        for c, v in enumerate(row):
            win.bridge.set_cell_input(r, c, v, sheet="Sheet1")

    win.bridge.add_sheet("Sheet2", switch=False)
    pt1 = win.bridge.create_pivot_table(
        source_sheet="Sheet1",
        source_range="A1:B3",
        dest_sheet="Sheet1",
        top_left="D1",
        fields=[{"name": "Reg", "orientation": "row"}],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "Sum1"}],
    )
    pt2 = win.bridge.create_pivot_table(
        source_sheet="Sheet1",
        source_range="A1:B3",
        dest_sheet="Sheet2",
        top_left="A1",
        fields=[{"name": "Reg", "orientation": "row"}],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "Sum2"}],
    )
    assert pt1["sheet"] == "Sheet1"
    assert pt2["sheet"] == "Sheet2"
    assert win.bridge.get_cell_value(3, 4, sheet="Sheet1") == pytest.approx(300.0)
    assert win.bridge.get_cell_value(3, 1, sheet="Sheet2") == pytest.approx(300.0)

    # Modify source data while Sheet1 is active, then invoke Refresh All
    win.bridge.set_cell_input(1, 1, "500", sheet="Sheet1")
    assert win.bridge.active_sheet() == "Sheet1"
    win.execute_command("pivot.refresh_all")
    qapp.processEvents()

    assert win.bridge.get_cell_value(3, 4, sheet="Sheet1") == pytest.approx(700.0)
    assert win.bridge.get_cell_value(3, 1, sheet="Sheet2") == pytest.approx(700.0)

    # Single undo must revert BOTH sheets' PivotTables together!
    assert win.bridge.undo() is True
    qapp.processEvents()
    assert win.bridge.get_cell_value(3, 4, sheet="Sheet1") == pytest.approx(300.0)
    assert win.bridge.get_cell_value(3, 1, sheet="Sheet2") == pytest.approx(300.0)

    # Single redo re-applies BOTH sheets' refreshed totals
    assert win.bridge.redo() is True
    qapp.processEvents()
    assert win.bridge.get_cell_value(3, 4, sheet="Sheet1") == pytest.approx(700.0)
    assert win.bridge.get_cell_value(3, 1, sheet="Sheet2") == pytest.approx(700.0)

    win.close()
    assert qt_warnings == []
