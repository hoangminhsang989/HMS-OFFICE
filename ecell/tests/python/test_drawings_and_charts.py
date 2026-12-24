from __future__ import annotations

import io
import zipfile

import pytest

from hms_excel.bridge import WorkbookBridge
from hms_excel_core import PyWorkbook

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


def test_python_bridge_shapes_pictures_zorder_undo_redo_and_ooxml():
    bridge = WorkbookBridge()
    drawing_events: list[str] = []
    bridge.drawings_changed.connect(drawing_events.append)

    sh = bridge.add_shape(
        preset="round_rect",
        text="KPI Box",
        x=64.0,
        y=20.0,
        width=128.0,
        height=40.0,
        placement="move_and_size",
        name="KpiShape",
        style={
            "fill_rgb": "#4472C4",
            "fill_alpha": 0.8,
            "stroke_rgb": "#2F5597",
            "stroke_width_pt": 1.5,
            "font_rgb": "#FFFFFF",
            "font_size_pt": 12.0,
            "bold": True,
            "h_align": "center",
        },
        rotation_deg=15.0,
    )
    assert sh["name"] == "KpiShape"
    assert sh["kind"] == "shape"
    assert sh["preset"] == "round_rect"
    assert sh["z_order"] == 0
    assert drawing_events[-1] == "Sheet1"

    tb = bridge.add_shape(
        preset="text_box",
        text="Sticky Info",
        x=192.0,
        y=20.0,
        width=100.0,
        height=50.0,
        placement="move",
    )
    assert tb["placement"] == "move"
    assert tb["anchor"]["kind"] == "one_cell"

    pic1 = bridge.add_picture(
        PNG_1X1,
        x=100.0,
        y=100.0,
        width=64.0,
        height=64.0,
        placement="free_floating",
        description="Logo1",
    )
    pic2 = bridge.add_picture(
        PNG_1X1,
        x=200.0,
        y=100.0,
        width=64.0,
        height=64.0,
        placement="move_and_size",
        description="Logo2",
    )
    assert pic1["media_id"] == pic2["media_id"]
    assert bridge.get_media_bytes(pic1["media_id"]) == PNG_1X1

    rects = bridge.get_drawing_rects()
    assert len(rects) == 4
    assert rects[0]["x"] == pytest.approx(64.0, abs=0.01)
    assert rects[0]["width"] == pytest.approx(128.0, abs=0.01)

    # Widen col 1 (between B=1 and D=3): TwoCell shape grows, OneCell & Absolute keep size
    bridge.set_col_width(1, 100.0)
    rects_wide = {r["id"]: r for r in bridge.get_drawing_rects()}
    assert rects_wide[sh["id"]]["width"] == pytest.approx(164.0, abs=0.01)
    assert rects_wide[tb["id"]]["x"] == pytest.approx(228.0, abs=0.01)
    assert rects_wide[tb["id"]]["width"] == pytest.approx(100.0, abs=0.01)
    assert rects_wide[pic1["id"]]["x"] == pytest.approx(100.0, abs=0.01)

    # Reorder Z-order + Undo/Redo
    reordered = bridge.reorder_drawing(sh["id"], "bring_to_front")
    assert [d["id"] for d in reordered][-1] == sh["id"]
    assert bridge.undo()
    assert [d["id"] for d in bridge.list_drawings()][0] == sh["id"]
    assert bridge.redo()
    assert [d["id"] for d in bridge.list_drawings()][-1] == sh["id"]

    # Update shape text/style/position
    updated = bridge.update_drawing(
        sh["id"],
        text="Updated KPI",
        rotation_deg=45.0,
        style={"fill_rgb": "#ED7D31", "bold": False},
    )
    assert updated["text"] == "Updated KPI"
    assert updated["rotation_deg"] == pytest.approx(45.0)
    assert updated["style"]["fill_rgb"] == 0xED7D31
    assert updated["style"]["bold"] is False

    # OOXML round-trip
    raw = bridge.workbook.save_xlsx_bytes()
    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
        names = zf.namelist()
        assert "xl/drawings/drawing1.xml" in names
        assert "xl/drawings/_rels/drawing1.xml.rels" in names
        media_files = [n for n in names if n.startswith("xl/media/")]
        assert len(media_files) == 1

    rt = PyWorkbook.from_xlsx_bytes(raw)
    assert len(rt.list_drawings("Sheet1")) == 4

    # Delete all drawings -> verify zip cleanup
    for d in list(bridge.list_drawings()):
        bridge.delete_drawing(d["id"])
    assert bridge.list_drawings() == []
    cleaned_raw = bridge.workbook.save_xlsx_bytes()
    with zipfile.ZipFile(io.BytesIO(cleaned_raw)) as zf:
        cnames = zf.namelist()
        assert not any(n.startswith("xl/drawings/") for n in cnames)
        assert not any(n.startswith("xl/media/") for n in cnames)
    rt_clean = PyWorkbook.from_xlsx_bytes(cleaned_raw)
    assert rt_clean.list_drawings("Sheet1") == []

    assert bridge.undo()
    assert len(bridge.list_drawings()) == 1
    assert bridge.redo()
    assert bridge.list_drawings() == []


def test_python_bridge_comments_crud_undo_redo_and_ooxml():
    bridge = WorkbookBridge()
    comment_events: list[str] = []
    cell_events: list[str] = []
    bridge.comments_changed.connect(comment_events.append)
    bridge.cells_changed.connect(cell_events.append)

    c1 = bridge.set_comment(2, 3, "Check variance", author="Idris")
    assert c1["a1"] == "D3"
    assert c1["text"] == "Check variance"
    assert c1["author"] == "Idris"
    assert comment_events[-1] == "Sheet1"
    assert cell_events[-1] == "Sheet1"

    bridge.set_comment(2, 3, "Updated variance", author="Idris")
    comments = bridge.list_comments()
    assert len(comments) == 1
    assert comments[0]["text"] == "Updated variance"

    assert bridge.undo()
    assert bridge.list_comments()[0]["text"] == "Check variance"
    assert bridge.redo()
    assert bridge.list_comments()[0]["text"] == "Updated variance"

    raw = bridge.workbook.save_xlsx_bytes()
    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
        assert "xl/comments1.xml" in zf.namelist()
    rt = PyWorkbook.from_xlsx_bytes(raw)
    assert rt.get_cell_comment("Sheet1", 2, 3) == "Updated variance"

    bridge.delete_comment(2, 3)
    assert bridge.list_comments() == []
    assert bridge.undo()
    assert len(bridge.list_comments()) == 1


def test_python_bridge_reset_emits_drawings_and_comments_changed(tmp_path):
    bridge = WorkbookBridge()
    bridge.rename_sheet("Sheet1", "Dashboard")
    bridge.add_shape(
        preset="rect",
        text="ResetCheck",
        x=10.0,
        y=10.0,
        width=80.0,
        height=40.0,
    )
    bridge.set_comment(0, 0, "Note before reset", author="Idris")
    xlsx_path = tmp_path / "reset_signals.xlsx"
    bridge.save_xlsx(xlsx_path)

    drawing_events: list[str] = []
    comment_events: list[str] = []
    bridge.drawings_changed.connect(drawing_events.append)
    bridge.comments_changed.connect(comment_events.append)

    bridge.new_workbook()
    assert drawing_events == ["Sheet1"]
    assert comment_events == ["Sheet1"]
    assert bridge.list_drawings() == []
    assert bridge.list_comments() == []

    drawing_events.clear()
    comment_events.clear()
    bridge.load_xlsx(xlsx_path)
    assert drawing_events == ["Dashboard"]
    assert comment_events == ["Dashboard"]
    assert len(bridge.list_drawings()) == 1
    assert len(bridge.list_comments()) == 1


def test_python_bridge_charts_selection_live_updates_trendlines_combo_waterfall_and_ooxml(tmp_path):
    bridge = WorkbookBridge()
    chart_events: list[str] = []
    drawing_events: list[str] = []
    bridge.charts_changed.connect(chart_events.append)
    bridge.drawings_changed.connect(drawing_events.append)

    # Populate sample table data
    rows = [
        ("Month", "Sales", "Margin"),
        ("Jan", "100", "0.20"),
        ("Feb", "150", "0.25"),
        ("Mar", "210", "0.30"),
        ("Apr", "260", "0.35"),
    ]
    for r, row_vals in enumerate(rows):
        for c, v in enumerate(row_vals):
            bridge.set_cell_input(r, c, v)

    # 1. Create chart from selection (auto-detects headers & Columns orientation)
    ch = bridge.create_chart_from_selection(
        0, 0, 4, 2,
        chart_type="column_clustered",
        title="Monthly Revenue",
    )
    cid = ch["id"]
    assert ch["row_col"] == "columns"
    assert len(ch["series"]) == 2
    assert chart_events[-1] == "Sheet1"
    assert drawing_events[-1] == "Sheet1"
    assert len(bridge.list_drawings()) == 1
    assert bridge.list_drawings()[0]["kind"] == "chart"

    # Live snapshot reflects initial values
    snap = bridge.evaluate_chart_snapshot(cid)
    assert snap["series"][0]["categories"] == ["Jan", "Feb", "Mar", "Apr"]
    assert snap["series"][0]["values"] == [100.0, 150.0, 210.0, 260.0]

    # Edit cell -> charts_changed fires & live snapshot updates!
    chart_events.clear()
    bridge.set_cell_input(2, 1, "180")
    assert "Sheet1" in chart_events
    snap_edit = bridge.evaluate_chart_snapshot(cid)
    assert snap_edit["series"][0]["values"] == [100.0, 180.0, 210.0, 260.0]

    # Hide row 2 -> plot_visible_only excludes Feb
    chart_events.clear()
    bridge.set_row_hidden(2, True)
    assert "Sheet1" in chart_events
    snap_hid = bridge.evaluate_chart_snapshot(cid)
    assert snap_hid["series"][0]["categories"] == ["Jan", "Mar", "Apr"]
    assert snap_hid["series"][0]["values"] == [100.0, 210.0, 260.0]
    bridge.set_row_hidden(2, False)

    # 2. Update to Combo chart with Secondary Y axis + Polynomial/Linear trendlines
    updated = bridge.update_chart(
        cid,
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
                        "forward": 1.0,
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
                "trendlines": [
                    {
                        "trend_type": "polynomial",
                        "order": 2,
                        "display_r_squared": True,
                    }
                ],
            },
        ],
        secondary_y_axis={"title": "Margin %", "num_format": "0%"},
    )
    assert len(updated["series"]) == 2
    snap_combo = bridge.evaluate_chart_snapshot(cid)
    assert snap_combo["has_secondary_axis"] is True
    assert snap_combo["secondary_y_axis"] is not None
    assert snap_combo["series"][1]["axis_group"] == "secondary"
    assert snap_combo["series"][1]["trendlines"][0]["r_squared"] == pytest.approx(1.0, abs=1e-9)

    # 3. Waterfall chart with automatic "Total" detection
    for idx, (lbl, val) in enumerate([("Start", "100"), ("Add", "50"), ("Sub", "-20"), ("Total", "130")]):
        bridge.set_cell_input(10 + idx, 0, lbl)
        bridge.set_cell_input(10 + idx, 1, val)
    wf = bridge.create_chart(
        chart_type="waterfall",
        x=400.0,
        y=40.0,
        width=360.0,
        height=240.0,
        series=[
            {
                "name": "Bridge",
                "categories_formula": "Sheet1!$A$11:$A$14",
                "values_formula": "Sheet1!$B$11:$B$14",
            }
        ],
    )
    wf_snap = bridge.evaluate_chart_snapshot(wf["id"])
    wf_steps = wf_snap["series"][0]["waterfall_steps"]
    assert [s["end"] for s in wf_steps] == [100.0, 150.0, 130.0, 130.0]
    assert wf_steps[-1]["is_total"] is True

    # 4. OOXML save + reload round-trip + undo/redo + signal check
    out_path = tmp_path / "charts_roundtrip.xlsx"
    bridge.save_xlsx(out_path)
    with zipfile.ZipFile(out_path) as zf:
        names = zf.namelist()
        assert "xl/charts/chart1.xml" in names
        assert "xl/charts/chart2.xml" in names
        assert "xl/drawings/_rels/drawing1.xml.rels" in names

    bridge2 = WorkbookBridge()
    events2: list[str] = []
    bridge2.charts_changed.connect(events2.append)
    bridge2.load_xlsx(out_path)
    assert events2 == ["Sheet1"]
    assert len(bridge2.list_charts()) == 2
    assert bridge2.evaluate_chart_snapshot(bridge2.list_charts()[0]["id"])["has_secondary_axis"] is True

    # Delete chart + undo/redo
    bridge.delete_chart(wf["id"])
    assert len(bridge.list_charts()) == 1
    assert bridge.undo()
    assert len(bridge.list_charts()) == 2
    assert bridge.redo()
    assert len(bridge.list_charts()) == 1


def test_python_bridge_charts_changed_signals_comprehensive(tmp_path):
    bridge = WorkbookBridge()
    chart_events: list[str] = []
    bridge.charts_changed.connect(chart_events.append)

    # Seed Sheet1 data and create a chart + a plain shape
    for r, (k, v) in enumerate([("Item", "Val"), ("A", "10"), ("A", "10"), ("B", "20")]):
        bridge.set_cell_input(r, 0, k)
        bridge.set_cell_input(r, 1, v)
    ch = bridge.create_chart(
        chart_type="column_clustered",
        series=[{
            "name": "Val",
            "categories_formula": "Sheet1!$A$2:$A$4",
            "values_formula": "Sheet1!$B$2:$B$4",
        }],
    )
    chart_drawing_id = [d for d in bridge.list_drawings() if d["kind"] == "chart"][0]["id"]
    shape = bridge.add_shape(preset="rect", text="Box", x=10.0, y=10.0, width=40.0, height=20.0)

    # update_drawing on ChartRef emits charts_changed; on Shape does NOT
    chart_events.clear()
    bridge.update_drawing(shape["id"], x=20.0)
    assert chart_events == []
    bridge.update_drawing(chart_drawing_id, x=120.0)
    assert chart_events == ["Sheet1"]

    # remove_duplicates emits charts_changed
    chart_events.clear()
    bridge.remove_duplicates(0, 0, 3, 1, [0, 1], has_header=True)
    assert "Sheet1" in chart_events

    # flash_fill emits charts_changed
    bridge.set_cell_input(5, 0, "John Doe")
    bridge.set_cell_input(6, 0, "Jane Roe")
    bridge.set_cell_input(5, 1, "John")
    chart_events.clear()
    bridge.flash_fill(5, 0, 6, 1)
    assert "Sheet1" in chart_events

    # goal_seek emits charts_changed
    bridge.set_cell_input(8, 0, "5")
    bridge.set_cell_input(8, 1, "=A9*2")
    chart_events.clear()
    bridge.goal_seek(8, 1, 20.0, 8, 0)
    assert "Sheet1" in chart_events

    # text_to_columns & merge_cells emit charts_changed
    bridge.set_cell_input(10, 0, "x,y")
    chart_events.clear()
    bridge.text_to_columns(10, 0, 10, delimiters=",")
    assert "Sheet1" in chart_events

    chart_events.clear()
    bridge.merge_cells(11, 0, 11, 1)
    assert "Sheet1" in chart_events

    # set_date_1904, set_calc_mode, import_csv(sheet=...) & import_csv_bytes(sheet=...) emit charts_changed
    chart_events.clear()
    bridge.set_date_1904(True)
    assert "Sheet1" in chart_events

    chart_events.clear()
    bridge.set_calc_mode("manual")
    assert "Sheet1" in chart_events
    bridge.set_calc_mode("auto")

    csv_path = tmp_path / "data.csv"
    csv_path.write_text("X,Y\n1,2\n", encoding="utf-8")
    bridge.add_sheet("DataTab", switch=False)
    chart_events.clear()
    bridge.import_csv(csv_path, sheet="DataTab")
    assert "Sheet1" in chart_events

    chart_events.clear()
    bridge.import_csv_bytes(b"X,Y\n3,4\n", sheet="DataTab")
    assert "Sheet1" in chart_events

    # Undo/redo removing the LAST chart on a NON-ACTIVE sheet still emits charts_changed for that sheet!
    bridge.add_sheet("NonActive", switch=True)
    ch2 = bridge.create_chart(
        chart_type="line",
        series=[{"name": "S2", "cached_categories": ["A", "B"], "cached_values": [1.0, 2.0]}],
        sheet="NonActive",
    )
    assert ch2["sheet"] == "NonActive"
    bridge.set_active_sheet("Sheet1")

    chart_events.clear()
    assert bridge.undo()  # removes last chart on NonActive while active sheet is Sheet1
    assert "NonActive" in chart_events
    assert bridge.list_charts("NonActive") == []

    chart_events.clear()
    assert bridge.redo()  # restores chart on NonActive
    assert "NonActive" in chart_events
    assert len(bridge.list_charts("NonActive")) == 1
    assert ch["id"] != ch2["id"]


def test_bar_of_pie_and_stacked100_renderer_parity() -> None:
    """Offscreen PySide6 regression test for FIX-CHT-011 (bar_of_pie dispatch),
    FIX-CHT-012 (stacked_100 pct_values / 100 normalization), and MINOR-CHT-P2-003
    (explicit empty of_pie_secondary_indices)."""
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QImage, QPainter
    from PySide6.QtWidgets import QApplication
    from hms_excel.ui.charts.chart_renderer import (
        _is_horizontal_bar,
        _is_pie_or_doughnut,
        paint_chart,
    )

    _ = QApplication.instance() or QApplication([])
    assert _is_pie_or_doughnut("bar_of_pie") is True
    assert _is_horizontal_bar("bar_of_pie") is False

    img = QImage(480, 300, QImage.Format.Format_ARGB32)
    img.fill(0xFFFFFFFF)
    painter = QPainter(img)
    snap_bop = {
        "chart_type": "bar_of_pie",
        "title": "Bar of Pie",
        "show_legend": False,
        "of_pie_secondary_indices": [3, 4],
        "of_pie_second_size_pct": 75,
        "gap_width_pct": 150,
        "series": [
            {
                "name": "S1",
                "categories": ["A", "B", "C", "D", "E"],
                "values": [50.0, 30.0, 10.0, 6.0, 4.0],
            }
        ],
    }
    targets_bop = paint_chart(painter, QRectF(0, 0, 480, 300), snap_bop)
    painter.end()
    polar_targets = [t for t in targets_bop if t.polar_origin is not None]
    bar_targets = [t for t in targets_bop if t.polar_origin is None]
    assert len(polar_targets) == 3
    assert len(bar_targets) == 2
    assert max(t.center.x() for t in polar_targets) < min(t.center.x() for t in bar_targets)

    # Explicit empty split list keeps all slices on primary pie
    img2 = QImage(480, 300, QImage.Format.Format_ARGB32)
    img2.fill(0xFFFFFFFF)
    painter2 = QPainter(img2)
    targets_empty = paint_chart(
        painter2, QRectF(0, 0, 480, 300), dict(snap_bop, of_pie_secondary_indices=[])
    )
    painter2.end()
    assert len(targets_empty) == 5
    assert all(t.polar_origin is not None for t in targets_empty)

    # Stacked 100% normalizes Rust pct_values [0..100] onto [0.0..1.0] axis
    img3 = QImage(480, 300, QImage.Format.Format_ARGB32)
    img3.fill(0xFFFFFFFF)
    painter3 = QPainter(img3)
    snap_s100 = {
        "chart_type": "column_stacked_100",
        "title": "Stacked 100%",
        "show_legend": False,
        "x_axis": {"spec": {}, "auto_min": 0.0, "auto_max": 2.0},
        "y_axis": {"spec": {}, "auto_min": 0.0, "auto_max": 1.0, "auto_major_unit": 0.1},
        "series": [
            {
                "name": "S1",
                "chart_type": "column_stacked_100",
                "axis_group": "primary",
                "categories": ["Q1", "Q2"],
                "values": [25.0, 50.0],
                "pct_values": [25.0, 50.0],
            },
            {
                "name": "S2",
                "chart_type": "column_stacked_100",
                "axis_group": "primary",
                "categories": ["Q1", "Q2"],
                "values": [75.0, 50.0],
                "pct_values": [75.0, 50.0],
            },
        ],
    }
    targets_s100 = paint_chart(painter3, QRectF(0, 0, 480, 300), snap_s100)
    painter3.end()
    assert len(targets_s100) == 4
    for t in targets_s100:
        assert 0.0 <= t.bounds.top() and t.bounds.bottom() <= 300.0
        assert t.bounds.height() < 260.0


def test_bridge_evaluate_chart_snapshot_end_to_end_parity() -> None:
    """End-to-end FIX-CHT-015 test: Rust WorkbookBridge -> evaluate_chart_snapshot() PyO3 dict -> paint_chart()."""
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QImage, QPainter
    from PySide6.QtWidgets import QApplication
    from hms_excel.bridge import WorkbookBridge
    from hms_excel.ui.charts.chart_renderer import _nice_axis_bounds, paint_chart

    _ = QApplication.instance() or QApplication([])
    bridge = WorkbookBridge()
    bridge.set_cell_input(0, 0, "Cat")
    bridge.set_cell_input(0, 1, "Val")
    for idx, (cat, val) in enumerate([("A", 85), ("B", 90), ("C", 95), ("D", 100)], start=1):
        bridge.set_cell_input(idx, 0, cat)
        bridge.set_cell_input(idx, 1, str(val))

    # 1. Column [85..100] + linear trendline -> Rust 5/6 auto-scale [75, 105, major=5] reaches Python snapshot & renderer
    ch_col = bridge.create_chart(
        chart_type="column_clustered",
        series=[{
            "name": "Val",
            "categories_formula": "Sheet1!$A$2:$A$5",
            "values_formula": "Sheet1!$B$2:$B$5",
            "trendlines": [{"trend_type": "linear", "display_equation": True, "display_r_squared": True}],
        }],
    )
    snap_col = bridge.evaluate_chart_snapshot(ch_col["id"])
    assert snap_col["y_axis"]["auto_min"] == 75.0
    assert snap_col["y_axis"]["auto_max"] == 105.0
    assert snap_col["y_axis"]["auto_major_unit"] == 5.0
    assert snap_col["y_axis"]["auto_minor_unit"] == 1.0
    assert snap_col["y_axis"]["auto_crosses_at"] == 75.0
    assert _nice_axis_bounds(snap_col["y_axis"], [85.0, 90.0, 95.0, 100.0]) == (75.0, 105.0, 5.0)
    ser0 = snap_col["series"][0]
    assert ser0["trendlines"][0]["r_squared_text"] == "R\u00b2 = 1"
    assert "\u000bR\u00b2 = 1" in ser0["trendlines"][0]["label_text"]

    # 2. Signed negative Percentage 25% Minus error bars -> error_centers/minus_ends/plus_ends & axis [-120, 0, major=20]
    bridge.set_cell_input(0, 2, "Neg")
    for idx, val in enumerate([-10, -20, -30, -100], start=1):
        bridge.set_cell_input(idx, 2, str(val))
    ch_err = bridge.create_chart(
        chart_type="line",
        series=[{
            "name": "Neg",
            "categories_formula": "Sheet1!$A$2:$A$5",
            "values_formula": "Sheet1!$C$2:$C$5",
            "error_bars": {"error_type": "percentage", "direction": "minus", "value": 25.0},
        }],
    )
    snap_err = bridge.evaluate_chart_snapshot(ch_err["id"])
    assert snap_err["y_axis"]["auto_min"] == -120.0
    assert snap_err["y_axis"]["auto_max"] == 0.0
    assert snap_err["y_axis"]["auto_major_unit"] == 20.0
    es = snap_err["series"][0]
    assert es["error_centers"] == [-10.0, -20.0, -30.0, -100.0]
    assert es["error_minus_ends"] == [-7.5, -15.0, -22.5, -75.0]
    assert es["error_plus_ends"] == [-10.0, -20.0, -30.0, -100.0]

    # 3. BarOfPie end-to-end: Rust of_pie_secondary_indices, of_pie_second_size_pct & of_pie_default_layout -> paint_chart()
    ch_bop = bridge.create_chart(
        chart_type="bar_of_pie",
        of_pie_second_size_pct=200,
        width=600.0,
        height=200.0,
        series=[{
            "name": "Val",
            "categories_formula": "Sheet1!$A$2:$A$5",
            "values_formula": "Sheet1!$B$2:$B$5",
        }],
    )
    snap_bop = bridge.evaluate_chart_snapshot(ch_bop["id"])
    # n=4 -> (4-1)//3 + 1 = 2 trailing slices [2, 3]
    assert snap_bop["of_pie_secondary_indices"] == [2, 3]
    assert snap_bop["of_pie_second_size_pct"] == 200
    assert isinstance(snap_bop["of_pie_default_layout"], dict)
    assert snap_bop["of_pie_default_layout"]["primary_radius"] > 0.0

    img = QImage(600, 200, QImage.Format.Format_ARGB32)
    img.fill(0xFFFFFFFF)
    p = QPainter(img)
    targets = paint_chart(p, QRectF(0, 0, 600, 200), snap_bop)
    p.end()
    polar_targets = [t for t in targets if t.polar_origin is not None]
    bar_targets = [t for t in targets if t.polar_origin is None]
    assert len(polar_targets) == 2 and len(bar_targets) == 2
