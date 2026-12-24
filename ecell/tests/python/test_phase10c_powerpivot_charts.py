"""Phase 10C tests: Power Pivot Data Model, DAX, Star-Schema Pivot, Extended & 3D Charts UI."""

from __future__ import annotations

import os
from pathlib import Path
import subprocess
import sys

from PySide6.QtCore import QPointF, QRectF, qInstallMessageHandler
from PySide6.QtGui import QImage, QPainter
from PySide6.QtWidgets import QApplication
import pytest

from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.charts.chart_renderer import (
    hit_test_chart_targets,
    paint_chart,
    render_chart_to_image,
)
from hms_excel.ui.dialogs.chart_dialog import CHART_TYPE_CHOICES, ChartDialog
from hms_excel.ui.dialogs.data_model_dialog import DataModelDialog
from hms_excel.ui.dialogs.pivot_builder import PivotBuilderPane


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    yield app


def _seed_star_bridge() -> WorkbookBridge:
    b = WorkbookBridge()
    b.rename_sheet("Sheet1", "FactSales")
    b.add_sheet("DimProduct")
    b.add_sheet("DimCustomer")

    fact_rows = [
        ("OrderId", "ProdId", "CustId", "Qty", "Price"),
        ("1", "P1", "C1", "2", "50"),
        ("2", "P2", "C1", "1", "120"),
        ("3", "P1", "C2", "3", "50"),
        ("4", "P3", "C2", "5", "20"),
        ("5", "P2", "C3", "2", "120"),
    ]
    b.set_range_inputs(
        [(r, c, val) for r, row in enumerate(fact_rows) for c, val in enumerate(row)],
        sheet="FactSales",
    )

    prod_rows = [
        ("ProdId", "Category", "UnitCost"),
        ("P1", "Audio", "30"),
        ("P2", "Video", "70"),
        ("P3", "Cables", "8"),
    ]
    b.set_range_inputs(
        [(r, c, val) for r, row in enumerate(prod_rows) for c, val in enumerate(row)],
        sheet="DimProduct",
    )

    cust_rows = [
        ("CustId", "Region"),
        ("C1", "East"),
        ("C2", "West"),
        ("C3", "East"),
    ]
    b.set_range_inputs(
        [(r, c, val) for r, row in enumerate(cust_rows) for c, val in enumerate(row)],
        sheet="DimCustomer",
    )

    b.import_sheet_to_data_model("FactSales", sheet="FactSales", range_ref="A1:E6")
    b.import_sheet_to_data_model("DimProduct", sheet="DimProduct", range_ref="A1:C4")
    b.import_sheet_to_data_model("DimCustomer", sheet="DimCustomer", range_ref="A1:B4")
    b.add_model_relationship("FactSales", "ProdId", "DimProduct", "ProdId")
    b.add_model_relationship("FactSales", "CustId", "DimCustomer", "CustId")
    return b


def test_python_data_model_dax_star_pivot_undo_and_ooxml(tmp_path: Path):
    b = _seed_star_bridge()

    # Enforce unique-key & cycle validation on M:1 relationships
    b.add_data_model_table("BadDim", ["Key", "Val"], [["K1", 1], ["K1", 2]])
    with pytest.raises(Exception, match="unique"):
        b.add_model_relationship("DimCustomer", "CustId", "BadDim", "Key")
    assert b.remove_data_model_table("BadDim") is True

    # Calculated column via RELATED across relationship
    b.add_dax_calculated_column(
        "FactSales",
        "LineProfit",
        "FactSales[Qty] * (FactSales[Price] - RELATED(DimProduct[UnitCost]))",
    )
    assert abs(b.evaluate_dax("SUM(FactSales[LineProfit])") - 310.0) < 1e-6

    # DAX measures (SUMX, VAR...RETURN, DIVIDE, CALCULATE + ALL / ALLEXCEPT / FILTER, DISTINCTCOUNT)
    b.set_dax_measure("Total Revenue", "FactSales", "SUMX(FactSales, FactSales[Qty] * FactSales[Price])")
    b.set_dax_measure(
        "Revenue Margin",
        "FactSales",
        "VAR r = [Total Revenue] VAR p = SUM(FactSales[LineProfit]) RETURN DIVIDE(p, r, 0)",
        num_format="0.0%",
    )
    b.set_dax_measure(
        "All Regions Revenue",
        "FactSales",
        "CALCULATE([Total Revenue], ALL(DimCustomer[Region]))",
    )
    b.set_dax_measure("Distinct Buyers", "FactSales", "DISTINCTCOUNT(FactSales[CustId])")

    assert abs(b.evaluate_dax_measure("Total Revenue") - 710.0) < 1e-6
    assert abs(b.evaluate_dax_measure("Total Revenue", filters={"DimCustomer[Region]": "East"}) - 460.0) < 1e-6
    assert abs(b.evaluate_dax_measure("All Regions Revenue", filters={"DimCustomer[Region]": "East"}) - 710.0) < 1e-6
    assert b.evaluate_dax_measure("Distinct Buyers", filters={"DimCustomer[Region]": "West"}) == 1.0

    # Star-schema PivotTable sourced from DataModel with related dimension fields & DAX measure
    b.add_sheet("ModelPivot")
    pt = b.create_pivot_table(
        dest_sheet="ModelPivot",
        top_left="A1",
        source_model_table="FactSales",
        fields=[
            {"name": "DimProduct[Category]", "orientation": "row"},
            {"name": "DimCustomer[Region]", "orientation": "column"},
        ],
        data_fields=[{"measure_name": "Total Revenue", "caption": "Total Revenue"}],
    )
    cache = b.get_pivot_cache(int(pt["cache_id"]))
    assert cache["source_model_table"] == "FactSales"
    assert b.get_cell_value(2, 0, sheet="ModelPivot") == "Audio"
    assert abs(b.get_cell_value(2, 1, sheet="ModelPivot") - 100.0) < 1e-6
    assert abs(b.get_cell_value(5, 3, sheet="ModelPivot") - 710.0) < 1e-6

    # Undo/redo measure mutation + OOXML persistence via customXml/hmsDataModel.xml
    assert b.remove_dax_measure("Distinct Buyers") is True
    assert len(b.get_data_model()["measures"]) == 3
    b.undo()
    assert len(b.get_data_model()["measures"]) == 4

    with pytest.raises(Exception, match="core structural OOXML part"):
        b.set_custom_part("customXml/hmsDataModel.xml", b"<bad/>")

    out_xlsx = tmp_path / "powerpivot.xlsx"
    b.save_xlsx(out_xlsx)

    reopened = WorkbookBridge()
    reopened.open_file(out_xlsx)
    dm2 = reopened.get_data_model()
    assert len(dm2["tables"]) == 3
    assert len(dm2["relationships"]) == 2
    assert len(dm2["measures"]) == 4
    assert abs(reopened.evaluate_dax_measure("Revenue Margin") - (310.0 / 710.0)) < 1e-6


def test_extended_and_3d_charts_rendering_and_hit_testing(qapp, tmp_path: Path):
    b = WorkbookBridge()
    rows = [
        ("Item", "Score", "Sub"),
        ("Hardware/Laptop", "12", "10"),
        ("Hardware/Monitor", "15", "14"),
        ("Software/OS", "18", "20"),
        ("Software/IDE", "22", "16"),
        ("Services/Support", "19", "45"),
        ("Services/Audit", "35", "11"),
    ]
    b.set_range_inputs([(r, c, v) for r, row in enumerate(rows) for c, v in enumerate(row)])

    extended_types = [
        "treemap",
        "sunburst",
        "histogram",
        "pareto",
        "box_whisker",
        "funnel",
        "column_3d",
        "column_3d_clustered",
        "column_3d_stacked",
        "column_3d_stacked_100",
        "bar_3d_clustered",
        "bar_3d_stacked",
        "bar_3d_stacked_100",
        "pie_3d",
        "pie_3d_exploded",
    ]
    for i, ct in enumerate(extended_types):
        rng = (0, 2, 6, 2) if ct in ("histogram", "box_whisker") else (0, 0, 6, 1)
        ch = b.create_chart_from_selection(*rng, chart_type=ct, title=f"Title {ct}")
        snap = b.evaluate_chart_snapshot(int(ch["id"]))
        assert snap["chart_type"] == ct

        img = QImage(360, 240, QImage.Format.Format_ARGB32)
        img.fill(0xFFFFFFFF)
        painter = QPainter(img)
        targets = paint_chart(painter, QRectF(0, 0, 360, 240), snap, selected=(i == 0))
        painter.end()

        assert len(targets) >= 1, f"expected hit targets for {ct}"
        hit = hit_test_chart_targets(targets, targets[0].center)
        assert hit is not None
        assert hit.tooltip_text

        img2, targets2 = render_chart_to_image(snap, 360, 240, hovered_target=hit)
        assert not img2.isNull()
        assert len(targets2) == len(targets)
        assert img2.pixelColor(int(hit.center.x()), int(hit.center.y())) != img2.pixelColor(2, 2)

    out_xlsx = tmp_path / "charts_10c.xlsx"
    b.save_xlsx(out_xlsx)
    b2 = WorkbookBridge()
    b2.open_file(out_xlsx)
    assert [c["chart_type"] for c in b2.list_charts()] == extended_types


def test_phase10c_dialogs_ribbon_and_directwrite_budget(qapp):
    qt_warnings: list[str] = []
    prev_handler = qInstallMessageHandler(lambda _t, _c, msg: qt_warnings.append(msg))
    try:
        win = ExcelMainWindow()
        b = win.bridge
        b.rename_sheet("Sheet1", "Sales")
        b.set_range_inputs(
            [
                (0, 0, "Prod"),
                (0, 1, "Region"),
                (0, 2, "Amount"),
                (1, 0, "A"),
                (1, 1, "North"),
                (1, 2, "100"),
                (2, 0, "B"),
                (2, 1, "South"),
                (2, 2, "200"),
                (3, 0, "A"),
                (3, 1, "South"),
                (3, 2, "50"),
            ],
            sheet="Sales",
        )
        b.set_selection((0, 0), [(0, 0, 3, 2)])

        # Verify TabData & TabInsert command registration
        data_tab = next(t for t in win.spec.ribbon_tabs if t.id == "TabData")
        data_cmd_ids = {c.id for g in data_tab.groups for c in g.commands}
        assert {"data.data_model", "data.add_to_model"}.issubset(data_cmd_ids)
        assert data_cmd_ids.issubset(set(win._command_handlers.keys()))

        # Windows DirectWrite layout width <= 1200 across Home, Insert, Data
        if qapp.platformName() != "offscreen":
            for tab_lbl in ("Home", "Insert", "Data"):
                win.ribbon.select_tab(tab_lbl)
                qapp.processEvents()
                assert win.ribbon.minimumSizeHint().width() <= 1200
                assert win.ribbon._stack.currentWidget().minimumSizeHint().width() <= 1200
        else:
            dw_env = {k: v for k, v in os.environ.items() if k != "QT_QPA_PLATFORM"}
            dw_probe = subprocess.run(
                [
                    sys.executable,
                    "-c",
                    (
                        "from PySide6.QtWidgets import QApplication\n"
                        "from hms_excel.app import ExcelMainWindow\n"
                        "app = QApplication([])\n"
                        "w = ExcelMainWindow()\n"
                        "for tab in ('Home', 'Insert', 'Data'):\n"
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

        # Test Ribbon "Add to Model" handler & DataModelDialog
        win._cmd_add_selection_to_model()
        assert len(b.get_data_model()["tables"]) == 1

        dm_dlg = win.open_data_model_dialog()
        assert isinstance(dm_dlg, DataModelDialog)
        dm_dlg.imp_name_edit.setText("SalesTbl")
        dm_dlg.imp_sheet_edit.setText("Sales")
        dm_dlg.imp_range_edit.setText("A1:C4")
        dm_dlg.import_selected_range()
        dm_dlg.measure_name_edit.setText("Total Amount")
        idx = dm_dlg.measure_table_combo.findText("SalesTbl")
        dm_dlg.measure_table_combo.setCurrentIndex(idx)
        dm_dlg.measure_expr_edit.setText("SUM(SalesTbl[Amount])")
        dm_dlg.save_measure()
        assert "= 350" in dm_dlg.eval_result_lbl.text()
        dm_dlg.close()

        # Test extended PivotBuilderPane Data Model + DAX Measures workflow
        b.add_sheet("ModelPivotUI")
        pb = PivotBuilderPane(b, parent=win)
        pb.configure_pivot(
            source_model_table="SalesTbl",
            dest_sheet="ModelPivotUI",
            dest_top_left="A1",
            row_fields=["Prod"],
            col_fields=["Region"],
            data_fields=[{"measure_name": "Total Amount", "field_name": "Total Amount", "caption": "Total Amount"}],
        )
        res_pt = pb.apply_pivot()
        assert res_pt is not None
        assert abs(b.get_cell_value(2, 3, sheet="ModelPivotUI") - 150.0) < 1e-6  # Prod A: 100+50
        pb.close()

        # Test ChartDialog includes all Extended & 3D types and previews/creates Treemap & Column3DClustered
        choice_keys = {k for _, k in CHART_TYPE_CHOICES}
        assert {"treemap", "sunburst", "histogram", "pareto", "box_whisker", "funnel", "column_3d_clustered", "pie_3d_exploded"}.issubset(choice_keys)

        win.bridge.set_active_sheet("Sales")
        win.bridge.set_selection((0, 0), [(0, 0, 3, 2)])
        cd = ChartDialog(b, parent=win)
        cd.set_chart_config(chart_type="treemap", title="Prod Breakdown")
        assert cd._last_preview_snapshot.get("chart_type") == "treemap"
        cd.accept()
        assert b.list_charts()[-1]["chart_type"] == "treemap"

        cd2 = ChartDialog(b, parent=win)
        cd2.set_chart_config(chart_type="column_3d_clustered", title="3D Columns")
        cd2.accept()
        assert b.list_charts()[-1]["chart_type"] == "column_3d_clustered"

        # Test 3D Pie squashed Y ellipse hit-testing geometry matches rendered shape
        from PySide6.QtCore import QPointF, QRectF
        from PySide6.QtGui import QImage, QPainter
        from hms_excel.ui.charts.chart_renderer import hit_test_chart_targets, paint_chart

        pie3d_snap = {
            "chart_type": "pie_3d_exploded",
            "title": None,
            "show_legend": False,
            "legend_pos": "right",
            "series": [{"name": "Val", "categories": ["A", "B"], "values": [50.0, 50.0]}],
        }
        img = QImage(300, 300, QImage.Format.Format_ARGB32)
        p = QPainter(img)
        targets = paint_chart(p, QRectF(0.0, 0.0, 300.0, 300.0), pie3d_snap)
        p.end()
        assert len(targets) == 2
        assert abs(targets[0].y_scale - 0.72) < 1e-6
        cy = targets[0].polar_origin.y()
        r_out = targets[0].outer_radius
        # Point at 85% unscaled radius above center lies inside rendered ellipse? 0.85 > 0.72 -> OUTSIDE top edge!
        assert hit_test_chart_targets(targets, QPointF(targets[0].polar_origin.x() + 12.0, cy - r_out * 0.85)) is None
        # Point at 50% unscaled radius above center lies well inside the squashed ellipse -> hits slice 0
        hit = hit_test_chart_targets(targets, QPointF(targets[0].polar_origin.x() + 12.0, cy - r_out * 0.50))
        assert hit is not None and hit.point_index == 0

        # Test PivotBuilder edit mode retains all model fields when editing a Data Model PivotTable
        pb_edit = PivotBuilderPane(b, pivot_id=int(res_pt["id"]), parent=win)
        avail_items = [pb_edit.avail_list.item(i).text() for i in range(pb_edit.avail_list.count())]
        assert "Amount" in avail_items and "Prod" in avail_items and "Region" in avail_items
        pb_edit.close()

        win.close()
    finally:
        qInstallMessageHandler(prev_handler)

    assert qt_warnings == []
