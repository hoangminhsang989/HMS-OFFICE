"""Phase 10B tests: Power Query connectors & M pipeline, customXml roundtrip, Solver, ToolPak & Data UI."""

from __future__ import annotations

from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
import os
import sqlite3
import subprocess
import sys
import threading
import pytest
from PySide6.QtCore import qInstallMessageHandler
from PySide6.QtWidgets import QApplication

from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge
from hms_excel.data_tools.analysis_toolpak import (
    anova_single_factor,
    correlation_matrix,
    covariance_matrix,
    descriptive_statistics,
    exponential_smoothing,
    histogram,
    moving_average,
    read_numeric_columns,
    regression_ols,
    ttest_two_sample,
)
from hms_excel.data_tools.power_query import (
    PowerQueryDefinition,
    QueryStep,
    evaluate_query,
    from_csv,
    from_folder,
    from_html_table,
    from_json,
    from_sheet_range,
    from_sqlite,
    from_web,
    load_queries_from_workbook,
    load_query_to_sheet,
    parse_m_script,
    refresh_all_queries,
    render_m_script,
)
from hms_excel.data_tools.solver_engine import (
    SolverConstraint,
    SolverModel,
    generate_answer_report,
    solve_workbook_model,
)
from hms_excel.ui.dialogs.power_query_dialog import PowerQueryDialog, QueriesConnectionsDialog
from hms_excel.ui.dialogs.solver_dialog import SolverDialog
from hms_excel.ui.dialogs.toolpak_dialog import DataAnalysisDialog


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    yield app


def test_power_query_connectors_transforms_and_m_roundtrip(tmp_path: Path):
    # 1. CSV + PromoteHeaders + Split/Merge/AddCalculated + Filter + Sort
    csv_file = tmp_path / "orders.csv"
    csv_file.write_text(
        "Item;Qty;Price;Meta\nWidget;5;12.5;East-A\nGadget;2;30.0;West-B\nBolt;10;1.5;East-C\n",
        encoding="utf-8",
    )
    tbl_csv = from_csv(csv_file)
    assert tbl_csv.columns == ["Item", "Qty", "Price", "Meta"]
    assert tbl_csv.rows[0] == ["Widget", 5, 12.5, "East-A"]

    # 2. JSON + nested object flatten
    json_file = tmp_path / "products.json"
    json_file.write_text(
        '{"items":[{"sku":"Widget","cat":{"group":"Hardware"},"rate":1.1},'
        '{"sku":"Bolt","cat":{"group":"Fasteners"},"rate":1.05}]}',
        encoding="utf-8",
    )
    tbl_json = from_json(json_file, record_path="items")
    assert tbl_json.columns == ["sku", "cat.group", "rate"]
    assert tbl_json.rows[0][1] == "Hardware"

    # 3. HTML Table
    html_file = tmp_path / "rates.html"
    html_file.write_text(
        "<html><body><table><tr><th>Region</th><th>Tax</th></tr>"
        "<tr><td>East</td><td>0.08</td></tr><tr><td>West</td><td>0.05</td></tr></table></body></html>",
        encoding="utf-8",
    )
    tbl_html = from_html_table(html_file)
    assert tbl_html.columns == ["Region", "Tax"]
    assert tbl_html.rows == [["East", 0.08], ["West", 0.05]]

    # 4. SQLite read-only connector + DML injection guard
    db_file = tmp_path / "store.db"
    conn = sqlite3.connect(db_file)
    conn.execute("CREATE TABLE stock (sku TEXT, on_hand INTEGER)")
    conn.executemany("INSERT INTO stock VALUES (?, ?)", [("Widget", 50), ("Bolt", 200)])
    conn.commit()
    conn.close()
    tbl_sql = from_sqlite(db_file, "SELECT sku, on_hand FROM stock ORDER BY sku")
    assert tbl_sql.rows == [["Bolt", 200], ["Widget", 50]]
    with pytest.raises(ValueError, match="read-only"):
        from_sqlite(db_file, "DROP TABLE stock")

    # 5. Folder connector
    tbl_dir = from_folder(tmp_path, glob_pattern="*.csv")
    assert len(tbl_dir.rows) == 1 and tbl_dir.rows[0][0] == "orders.csv"

    # 6. Local HTTP Web connector + SSRF / file:// / max_bytes security guards
    with pytest.raises(ValueError, match="blocked"):
        from_web(html_file.as_uri())

    handler = partial(SimpleHTTPRequestHandler, directory=str(tmp_path))
    srv = ThreadingHTTPServer(("127.0.0.1", 0), handler)
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    try:
        port = srv.server_address[1]
        with pytest.raises(ValueError, match="Blocked"):
            from_web(f"http://127.0.0.1:{port}/rates.html")
        with pytest.raises(ValueError, match="exceeded max"):
            from_web(
                f"http://127.0.0.1:{port}/rates.html",
                allow_private_network=True,
                max_bytes=8,
            )
        tbl_web = from_web(f"http://127.0.0.1:{port}/rates.html", allow_private_network=True)
        assert tbl_web.rows == [["East", 0.08], ["West", 0.05]]
    finally:
        srv.shutdown()
        srv.server_close()

    # 7. Pipeline transforms: Filter + AddCalculatedColumn + SplitColumn + MergeJoin + GroupBy + Unpivot + Append + M script
    q_orders = PowerQueryDefinition(
        name="OrdersClean",
        source_kind="csv",
        source_params={"path": str(csv_file)},
        steps=[
            QueryStep("SplitColumn", {"column": "Meta", "delimiter": "-", "new_columns": ["Region", "Code"]}),
            QueryStep("AddCalculatedColumn", {"name": "Total", "expression": "[Qty] * [Price]"}),
            QueryStep("FilterRows", {"column": "Total", "op": "ge", "value": 20}),
            QueryStep(
                "MergeJoin",
                {
                    "right_query": "ProductMeta",
                    "left_key": "Item",
                    "right_key": "sku",
                    "join_kind": "left",
                },
            ),
            QueryStep("SortRows", {"specs": [["Total", False]]}),
        ],
    )
    q_meta = PowerQueryDefinition(
        name="ProductMeta",
        source_kind="json",
        source_params={"path": str(json_file), "record_path": "items"},
    )
    res_joined = evaluate_query(q_orders, all_queries={"OrdersClean": q_orders, "ProductMeta": q_meta})
    assert res_joined.rows[0][0] == "Widget"
    idx_tot = res_joined.col_index("Total")
    idx_grp = res_joined.col_index("cat.group")
    assert res_joined.rows[0][idx_tot] == 62.5
    assert res_joined.rows[0][idx_grp] == "Hardware"

    # AST safety guard against __import__
    with pytest.raises(ValueError):
        bad_q = PowerQueryDefinition(
            name="Bad",
            source_kind="csv",
            source_params={"path": str(csv_file)},
            steps=[QueryStep("AddCalculatedColumn", {"name": "X", "expression": "__import__('os').system('echo bad')"})],
        )
        evaluate_query(bad_q)

    # Render + parse M script roundtrip preserving source_params, `"in stock"`, and bracket literals
    q_meta_m = parse_m_script("ProductMeta", render_m_script(q_meta))
    assert q_meta_m.source_kind == "json"
    assert q_meta_m.source_params.get("record_path") == "items"

    q_in_str = PowerQueryDefinition(
        name="InStr",
        source_kind="csv",
        source_params={"path": str(csv_file), "encoding": "utf-8"},
        steps=[
            QueryStep("AddCalculatedColumn", {"name": "Tag", "expression": "'[in stock]'"}),
            QueryStep("FilterRows", {"column": "Tag", "op": "eq", "value": "[in stock]"}),
        ],
    )
    q_in_str_rt = parse_m_script("InStr", render_m_script(q_in_str))
    assert len(q_in_str_rt.steps) == 2
    assert q_in_str_rt.source_params.get("encoding") == "utf-8"
    assert evaluate_query(q_in_str_rt).rows[0][-1] == "[in stock]"

    m_txt = render_m_script(q_orders)
    parsed_q = parse_m_script("OrdersClean", m_txt)
    assert parsed_q.source_kind == "csv"
    assert [s.op for s in parsed_q.steps] == [s.op for s in q_orders.steps]

    # GroupBy + Unpivot
    q_grp = PowerQueryDefinition(
        name="Grouped",
        source_kind="csv",
        source_params={"path": str(csv_file)},
        steps=[
            QueryStep("SplitColumn", {"column": "Meta", "delimiter": "-", "new_columns": ["Region", "Code"]}),
            QueryStep(
                "GroupBy",
                {
                    "keys": ["Region"],
                    "aggregations": [{"name": "SumQty", "column": "Qty", "op": "sum"}],
                },
            ),
        ],
    )
    grp_tbl = evaluate_query(q_grp)
    qty_by_reg = {r[0]: r[1] for r in grp_tbl.rows}
    assert qty_by_reg == {"East": 15.0, "West": 2.0}

    q_unpivot = PowerQueryDefinition(
        name="Unpivoted",
        source_kind="csv",
        source_params={"path": str(csv_file)},
        steps=[
            QueryStep("SelectColumns", {"columns": ["Item", "Qty", "Price"]}),
            QueryStep("UnpivotColumns", {"id_columns": ["Item"]}),
        ],
    )
    unp_tbl = evaluate_query(q_unpivot)
    assert len(unp_tbl.rows) == 6
    assert unp_tbl.columns == ["Item", "Attribute", "Value"]


def test_power_query_ooxml_customxml_roundtrip_and_topological_refresh(tmp_path: Path):
    csv_file = tmp_path / "live_src.csv"
    csv_file.write_text("Name,Score\nAn,80\nBinh,95\n", encoding="utf-8")

    b = WorkbookBridge()
    q = PowerQueryDefinition(
        name="ScoresQuery",
        source_kind="csv",
        source_params={"path": str(csv_file)},
        steps=[QueryStep("SortRows", {"specs": [["Score", False]]})],
        target_sheet="Scores",
        create_table=True,
    )
    load_query_to_sheet(b, q)
    assert b.get_cell_value(1, 0, sheet="Scores") == "Binh"
    assert len(b.list_tables(sheet="Scores")) == 1

    # Sheet/Table range connector directly from live workbook
    live_tbl = from_sheet_range(b, "Scores", q.table_name)
    assert live_tbl.columns == ["Name", "Score"]
    assert len(live_tbl.rows) == 2

    xlsx_path = tmp_path / "with_queries.xlsx"
    b.save_xlsx(xlsx_path)

    # Modify CSV on disk, reopen .xlsx, and verify topological Refresh All updates sheet in ONE undo step
    csv_file.write_text("Name,Score\nAn,80\nBinh,95\nChi,100\n", encoding="utf-8")
    b2 = WorkbookBridge()
    b2.open_file(xlsx_path)
    loaded = load_queries_from_workbook(b2)
    assert len(loaded) == 1 and loaded[0].name == "ScoresQuery"
    refresh_all_queries(b2)
    assert b2.get_cell_value(1, 0, sheet="Scores") == "Chi"
    assert b2.get_cell_value(1, 1, sheet="Scores") == 100.0
    assert b2.undo()
    assert b2.get_cell_value(1, 0, sheet="Scores") == "Binh"

    # Foreign customXml/item1.xml must never crash or be deleted; atomic undo on Load + cross-sheet + 0-row cleanup
    b3 = WorkbookBridge()
    foreign_xml = b"<ForeignSchema><Key>KeepMe</Key></ForeignSchema>"
    b3.set_custom_part("customXml/item1.xml", foreign_xml, content_type="application/xml")
    assert load_queries_from_workbook(b3) == []
    q_fk = PowerQueryDefinition(
        name="ForeignSafe",
        source_kind="csv",
        source_params={"path": str(csv_file)},
        target_sheet="LoadedPQ",
        create_table=True,
    )
    load_query_to_sheet(b3, q_fk)
    assert b3.get_custom_part("customXml/item1.xml") == foreign_xml
    assert b3.get_custom_part("customXml/item2.xml") is not None
    # Reload same query onto a different sheet & verify old table removed
    q_fk.target_sheet = "MovedPQ"
    load_query_to_sheet(b3, q_fk)
    assert b3.list_tables(sheet="LoadedPQ") == []
    assert len(b3.list_tables(sheet="MovedPQ")) == 1
    # Single undo removes MovedPQ sheet + table creation cleanly
    assert b3.undo()
    assert "MovedPQ" not in b3.sheet_names()
    # Saving empty query list leaves foreign customXml/item1.xml intact
    from hms_excel.data_tools.power_query import save_queries_to_workbook

    save_queries_to_workbook(b3, [])
    assert b3.get_custom_part("customXml/item1.xml") == foreign_xml


def test_solver_lp_milp_grg_evolutionary_and_undo():
    # 1. Simplex LP with integer (MILP) variable: max 5*x + 4*y s.t. x+y<=5, 10*x+6*y<=45, x,y int >= 0
    b = WorkbookBridge()
    b.set_cell_input(0, 0, "0")
    b.set_cell_input(0, 1, "0")
    b.set_cell_input(0, 2, "=5*A1+4*B1")
    b.set_cell_input(1, 0, "=A1+B1")
    b.set_cell_input(1, 1, "=10*A1+6*B1")

    milp = SolverModel(
        objective_cell="C1",
        sense="max",
        changing_cells=["A1:B1"],
        constraints=[
            SolverConstraint("A2", "<=", 5),
            SolverConstraint("B2", "<=", 45),
            SolverConstraint("A1:B1", "int"),
        ],
        method="simplex_lp",
        assume_non_negative=True,
    )
    res_lp = solve_workbook_model(b, milp, apply_solution=True)
    assert res_lp.success
    assert abs(res_lp.final_objective - 23.0) < 1e-6  # (x=3, y=2) -> 15+8=23
    assert b.get_cell_value(0, 2) == 23.0
    rep_sheet = generate_answer_report(b, milp, res_lp)
    assert rep_sheet in b.sheet_names()
    # Undo Solver Answer Report + Solver Solution restores original inputs
    b.undo()
    b.undo()
    assert b.get_cell_value(0, 0) == 0.0

    # 2. GRG Nonlinear: minimize (x - 3)^2 + (y - 2)^2 s.t. x + y >= 7
    b2 = WorkbookBridge()
    b2.set_cell_input(0, 0, "1")
    b2.set_cell_input(0, 1, "1")
    b2.set_cell_input(0, 2, "=(A1-3)^2+(B1-2)^2")
    b2.set_cell_input(1, 0, "=A1+B1")
    grg = SolverModel(
        objective_cell="C1",
        sense="min",
        changing_cells=["A1:B1"],
        constraints=[SolverConstraint("A2", ">=", 7)],
        method="grg_nonlinear",
    )
    res_grg = solve_workbook_model(b2, grg, apply_solution=True)
    assert res_grg.success
    assert abs(res_grg.final_objective - 2.0) < 1e-4  # (4, 3) -> 1^2 + 1^2 = 2

    # 3. Evolutionary with ValueOf + AllDifferent (1, 2) minimizing (x - 2)^2
    b3 = WorkbookBridge()
    b3.set_cell_input(0, 0, "1")
    b3.set_cell_input(0, 1, "1")
    b3.set_cell_input(0, 2, "=10*A1+B1")
    evo = SolverModel(
        objective_cell="C1",
        sense="value",
        target_value=21.0,
        changing_cells=["A1:B1"],
        constraints=[SolverConstraint("A1:B1", "dif")],
        method="evolutionary",
        max_iter=60,
    )
    res_evo = solve_workbook_model(b3, evo, apply_solution=True)
    assert abs(res_evo.final_objective - 21.0) < 1e-4

    # 4. Reject dif on simplex_lp / grg_nonlinear; honor string RHS bounds; mark infeasible rounded GRG failed
    with pytest.raises(ValueError, match="Evolutionary"):
        solve_workbook_model(
            b3,
            SolverModel(objective_cell="C1", sense="min", changing_cells=["A1:B1"], constraints=[SolverConstraint("A1:B1", "dif")], method="simplex_lp"),
        )
    b4 = WorkbookBridge()
    b4.set_cell_input(0, 0, "0.4")
    b4.set_cell_input(0, 1, "=A1")
    b4.set_cell_input(1, 0, "=A1")
    # x in {0, 1}, x >= 0.4 and x <= 0.6 -> no feasible integer solution
    infeasible_grg = SolverModel(
        objective_cell="B1",
        sense="min",
        changing_cells=["A1"],
        constraints=[SolverConstraint("A1", "bin"), SolverConstraint("A2", ">=", "0.4"), SolverConstraint("A2", "<=", "0.6")],
        method="grg_nonlinear",
    )
    res_inf = solve_workbook_model(b4, infeasible_grg, apply_solution=False)
    assert not res_inf.success
    assert any(cr["formula"] == "Binary" for cr in res_inf.constraint_rows)
    assert any(cr["status"] == "Violated" for cr in res_inf.constraint_rows)


def test_analysis_toolpak_routines():
    xs = [1.0, 2.0, 3.0, 4.0, 5.0, 6.0]
    ys = [2.0, 4.0, 6.0, 8.0, 10.0, 12.0]
    ds = descriptive_statistics(xs)
    assert abs(ds["mean"] - 3.5) < 1e-9
    assert ds["count"] == 6

    corr = correlation_matrix([xs, ys], ["X", "Y"])
    assert abs(corr["matrix"][0][1] - 1.0) < 1e-9
    cov = covariance_matrix([xs, ys], ["X", "Y"])
    assert cov["matrix"][0][1] > 5.0

    reg = regression_ols(ys, [xs], x_labels=["X"])
    assert abs(reg["r_square"] - 1.0) < 1e-9
    assert abs(reg["coefficients"][0]["coefficient"]) < 1e-9
    assert abs(reg["coefficients"][1]["coefficient"] - 2.0) < 1e-9

    hist = histogram([1, 2, 5, 7, 12], bins=[3, 8])
    assert [r["frequency"] for r in hist["rows"]] == [2, 2, 1]

    anv = anova_single_factor([[10, 11, 12], [20, 21, 22]])
    assert anv["f_stat"] > 100.0 and anv["p_value"] < 0.001

    tt = ttest_two_sample([10, 11, 12, 13], [20, 22, 24, 26], mode="paired")
    assert tt["p_two_tail"] < 0.01
    tt_zero_var = ttest_two_sample([5, 5, 5], [5, 5, 5], mode="equal")
    assert tt_zero_var["t_stat"] == 0.0 and tt_zero_var["p_two_tail"] == 1.0

    ma = moving_average([2, 4, 6, 8], interval=2)
    assert ma == [None, 3.0, 5.0, 7.0]
    es = exponential_smoothing([10.0, 20.0, 30.0], damping_factor=0.3)
    assert es[0] is None and es[1] == 10.0 and abs(es[2] - 17.0) < 1e-9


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


def test_phase10b_ui_dialogs_ribbon_and_lazy_scipy_boot(qapp, qt_warnings, tmp_path: Path):
    # Cold boot in fresh process: scipy / numpy / lazy Phase 10B modules MUST remain unimported
    probe = subprocess.run(
        [
            sys.executable,
            "-c",
            (
                "import sys; "
                "from PySide6.QtWidgets import QApplication; "
                "from hms_excel.app import ExcelMainWindow; "
                "app = QApplication([]); "
                "w = ExcelMainWindow(); "
                "bad = [m for m in ('scipy', 'numpy', 'hms_excel.data_tools.solver_engine', "
                "'hms_excel.data_tools.analysis_toolpak') if m in sys.modules]; "
                "w.close(); "
                "assert not bad, f'Unexpected cold-boot imports: {bad}'"
            ),
        ],
        env={**os.environ, "QT_QPA_PLATFORM": "offscreen"},
        capture_output=True,
        text=True,
        timeout=30,
    )
    assert probe.returncode == 0, probe.stderr or probe.stdout

    win = ExcelMainWindow()

    win.spec.ribbon_tabs
    tab_names = {t.id: t for t in win.spec.ribbon_tabs}
    assert "TabData" in tab_names
    cmd_ids = {c.id for g in tab_names["TabData"].groups for c in g.commands}
    assert {
        "data.get_data",
        "data.from_csv",
        "data.from_json_web",
        "data.queries_pane",
        "data.refresh_all",
        "data.solver",
        "data.analysis_toolpak",
    }.issubset(cmd_ids)
    assert cmd_ids.issubset(set(win._command_handlers.keys()))

    # Data tab layout width <= 1200 under Windows DirectWrite (never bypassed even in offscreen runs)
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
                    "assert rw <= 1200 and dw <= 1200, f'Data tab too wide under DirectWrite: ribbon={rw}, page={dw}'"
                ),
            ],
            env=dw_env,
            capture_output=True,
            text=True,
            timeout=30,
        )
        assert dw_probe.returncode == 0, dw_probe.stderr or dw_probe.stdout

    # Exercise all 4 dialogs programmatically without closing warnings (including direct M script edit & Refresh All command)
    csv_f = tmp_path / "ui_pq.csv"
    csv_f.write_text("Item,Val\nA,10\nB,20\n", encoding="utf-8")
    pq_dlg = PowerQueryDialog(win.bridge, initial_kind="csv", parent=win)
    pq_dlg.source_edit.setText(str(csv_f))
    pq_dlg.target_sheet_edit.setText("UI_PQ")
    assert pq_dlg.refresh_preview() is not None
    pq_dlg.accept()
    assert win.bridge.get_cell_value(1, 0, sheet="UI_PQ") == "A"

    # Direct M script edit test
    pq_dlg2 = PowerQueryDialog(win.bridge, initial_kind="csv", parent=win)
    pq_dlg2.name_edit.setText("EditedM")
    pq_dlg2.target_sheet_edit.setText("UI_PQ2")
    pq_dlg2.m_editor.setPlainText(
        'let\n'
        f'    Source = Csv.Document(File.Contents("{str(csv_f)}")),\n'
        '    Filter_1 = Table.FilterRows(Source, {"column": "Item", "op": "eq", "value": "B"})\n'
        'in\n    Filter_1'
    )
    pq_dlg2.accept()
    assert win.bridge.get_cell_value(1, 0, sheet="UI_PQ2") == "B"

    qc_dlg = QueriesConnectionsDialog(win.bridge, parent=win)
    assert qc_dlg.list_widget.count() == 2
    qc_dlg.refresh_all()
    qc_dlg.close()
    win._cmd_refresh_all_data()

    # Solver dialog
    win.bridge.set_cell_input(0, 0, "0", sheet="Sheet1")
    win.bridge.set_cell_input(0, 1, "=2*A1+1", sheet="Sheet1")
    win.bridge.set_active_sheet("Sheet1")
    s_dlg = SolverDialog(win.bridge, parent=win)
    s_dlg.obj_edit.setText("B1")
    s_dlg.val_radio.setChecked(True)
    s_dlg.target_val_edit.setText("9")
    s_dlg.vars_edit.setText("A1")
    s_dlg.add_constraint("A1", "<=", "10")
    res = s_dlg.run_solve()
    assert res is not None and res.success
    assert abs(win.bridge.get_cell_value(0, 0, sheet="Sheet1") - 4.0) < 1e-4
    s_dlg.close()

    # Data Analysis ToolPak dialog
    win.bridge.set_range_inputs(
        [(dr, 3, val) for dr, val in enumerate(["Val", "10", "20", "30", "40"])],
        sheet="Sheet1",
    )
    da_dlg = DataAnalysisDialog(win.bridge, parent=win)
    da_dlg.select_tool("descriptive")
    da_dlg.range1_edit.setText("D1:D5")
    da_dlg.out_sheet_edit.setText("UI_Stats")
    out = da_dlg.run_analysis()
    assert out is not None and "stats" in out
    assert win.bridge.get_cell_value(1, 1, sheet="UI_Stats") == 25.0
    da_dlg.close()

    # Direct python module bridge check for read_numeric_columns
    lbls, cols = read_numeric_columns(win.bridge, "D1:D5", sheet="Sheet1")
    assert lbls == ["Val"] and cols == [[10.0, 20.0, 30.0, 40.0]]

    win.close()
    assert qt_warnings == []
