"""Phase 14C tests: Real Power Query M parser/evaluator, Transform Wizards & Excel M roundtrip."""

from __future__ import annotations

import threading
from pathlib import Path

import pytest
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication

from hms_excel.bridge import WorkbookBridge
from hms_excel.data_tools.m_lang import evaluate_m_script, extract_m_dependencies, parse_m_ast
from hms_excel.data_tools.power_query import (
    PowerQueryDefinition,
    QueryCancelledError,
    QueryStep,
    TabularData,
    apply_step,
    evaluate_query,
    load_queries_from_workbook,
    parse_m_script,
    render_m_script,
    save_queries_to_workbook,
)
from hms_excel.ui.dialogs.power_query_dialog import (
    ColumnSelectDialog,
    GroupByWizardDialog,
    PivotUnpivotWizardDialog,
    PowerQueryDialog,
    QueriesConnectionsDialog,
    ReplaceValuesWizardDialog,
    TransformColumnWizardDialog,
)


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def test_real_m_parser_and_standard_library_transforms(tmp_path: Path):
    # Real Excel-exported M pipeline using comments, quoted step identifiers, #table,
    # FillDown, ReplaceValue, TransformColumnTypes, TransformColumns, SelectRows, AddColumn, Group
    m_script = """
// Leading comment about sales pipeline
let
    /* Multi-line
       block comment */
    Source = #table(
        type table [Region = text, #"Order Date" = date, #"Unit Price" = number, Qty = Int64.Type, Note = text],
        {
            {"  north ", #date(2026, 2, 10), "12.5", 4, "urgent-v1"},
            {null, #date(2026, 3, 5), "20.0", 2, "std-v1"},
            {"south", #date(2025, 12, 20), "15.0", 3, "old-v1"},
            {"south", #date(2026, 4, 1), "30.0", 1, null}
        }
    ),
    #"Filled Down" = Table.FillDown(Source, {"Region"}),
    #"Replaced Sub" = Table.ReplaceValue(#"Filled Down", "v1", "v2", Replacer.ReplaceText, {"Note"}),
    #"Replaced Null" = Table.ReplaceValue(#"Replaced Sub", null, "none", Replacer.ReplaceValue, {"Note"}),
    #"Cleaned Text" = Table.TransformColumns(#"Replaced Null", {{"Region", each Text.Upper(Text.Trim(_)), type text}}),
    #"Added Total" = Table.AddColumn(#"Cleaned Text", "Total", each Number.Round([Unit Price] * [Qty], 2), type number),
    #"Added Qtr" = Table.AddColumn(#"Added Total", "Quarter", each "Q" & Text.From(Date.QuarterOfYear([Order Date])), type text),
    #"Filtered 2026" = Table.SelectRows(#"Added Qtr", each Date.Year([Order Date]) = 2026 and ([Total] >= 30 or [Region] = "SOUTH"))
in
    #"Filtered 2026"
"""
    res = evaluate_m_script(m_script)
    assert res.columns == ["Region", "Order Date", "Unit Price", "Qty", "Note", "Total", "Quarter"]
    assert len(res.rows) == 3
    assert res.rows[0] == ["NORTH", "2026-02-10", 12.5, 4, "urgent-v2", 50.0, "Q1"]
    assert res.rows[1] == ["NORTH", "2026-03-05", 20.0, 2, "std-v2", 40.0, "Q1"]
    assert res.rows[2] == ["SOUTH", "2026-04-01", 30.0, 1, "none", 30.0, "Q2"]

    # Range list {1..5}, try/otherwise, Date.AddMonths, Text.* helpers
    expr_m = """
let
    Base = #table({"Id", "Raw"}, List.Transform({1..3}, each {_, "  item_" & Text.PadStart(Text.From(_), 2, "0") & " "})),
    Parsed = Table.AddColumn(Base, "BadOrZero", each try Number.FromText([Raw]) otherwise 0, Int64.Type),
    Clean = Table.TransformColumns(Parsed, {{"Raw", each Text.Proper(Text.Trim(_)), type text}}),
    NextMo = Table.AddColumn(Clean, "Due", each Date.ToText(Date.AddMonths(#date(2026, 1, 31), [Id]), "yyyy-MM-dd"), type text)
in
    NextMo
"""
    r2 = evaluate_m_script(expr_m)
    assert r2.rows == [
        [1, "Item_01", 0, "2026-02-28"],
        [2, "Item_02", 0, "2026-03-31"],
        [3, "Item_03", 0, "2026-04-30"],
    ]

    # Workbook M file catalog navigation: Excel.Workbook(File.Contents(...)){[Item="Orders",Kind="Sheet"]}[Data]
    xlsx_path = tmp_path / "src_book.xlsx"
    b = WorkbookBridge()
    b.rename_sheet("Sheet1", "Orders")
    b.set_range_inputs(
        [
            (0, 0, "ProdId"),
            (0, 1, "Category"),
            (0, 2, "Amount"),
            (1, 0, "P1"),
            (1, 1, "Hardware"),
            (1, 2, "120"),
            (2, 0, "P2"),
            (2, 1, ""),
            (2, 2, "80"),
        ],
        sheet="Orders",
    )
    b.save_xlsx(xlsx_path)

    wb_m = """
let
    Source = Excel.Workbook(File.Contents("__XLSX__"), null, true),
    Orders_Sheet = Source{[Item="Orders",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Orders_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers", {{"ProdId", type text}, {"Category", type text}, {"Amount", Int64.Type}}),
    #"Filled" = Table.FillDown(#"Changed Type", {"Category"})
in
    #"Filled"
""".replace("__XLSX__", str(xlsx_path).replace('"', '""'))
    wb_q = parse_m_script("OrdersNav", wb_m)
    assert wb_q.source_kind == "m_script"
    nav_res = evaluate_query(wb_q)
    assert nav_res.columns == ["ProdId", "Category", "Amount"]
    assert nav_res.rows == [["P1", "Hardware", 120], ["P2", "Hardware", 80]]


def test_real_m_nested_join_expand_pivot_unpivot_group_and_roundtrip(tmp_path: Path):
    csv_orders = tmp_path / "orders.csv"
    csv_orders.write_text(
        "OrderId,CustId,Region,Month,Sales\n1,C1,North,Jan,100\n2,C2,,Jan,150\n3,C1,North,Feb,200\n4,C9,West,Feb,50\n",
        encoding="utf-8",
    )
    csv_cust = tmp_path / "customers.csv"
    csv_cust.write_text("CustId,Name,Tier\nC1,Alice,Gold\nC2,Bob,Silver\n", encoding="utf-8")

    m_cust = """
let
    Source = Csv.Document(File.Contents("__CSV__")),
    #"Typed" = Table.TransformColumnTypes(Source, {{"CustId", type text}, {"Name", type text}})
in
    #"Typed"
""".replace("__CSV__", str(csv_cust).replace('"', '""'))
    m_orders = """
let
    Source = Csv.Document(File.Contents("__CSV__")),
    #"Filled" = Table.FillDown(Source, {"Region"}),
    #"Typed" = Table.TransformColumnTypes(#"Filled", {{"OrderId", Int64.Type}, {"Sales", type number}}),
    #"Joined" = Table.NestedJoin(#"Typed", {"CustId"}, Customers, {"CustId"}, "CustInfo", JoinKind.LeftOuter),
    #"Expanded" = Table.ExpandTableColumn(#"Joined", "CustInfo", {"Name", "Tier"}, {"Cust.Name", "Cust.Tier"}),
    #"Pivoted" = Table.Pivot(#"Expanded", List.Distinct(#"Expanded"[Month]), "Month", "Sales", List.Sum),
    #"Sorted" = Table.Sort(#"Pivoted", {{"OrderId", Order.Ascending}})
in
    #"Sorted"
""".replace("__CSV__", str(csv_orders).replace('"', '""'))
    q_cust = parse_m_script("Customers", m_cust)
    q_orders = parse_m_script("OrdersSummary", m_orders)
    assert q_cust.source_kind == "csv"
    assert [s.op for s in q_orders.steps] == [
        "FillDown",
        "ChangeType",
        "NestedJoin",
        "ExpandTableColumn",
        "PivotColumns",
        "SortRows",
    ]
    assert extract_m_dependencies(m_orders, {"Customers", "Other"}) == ["Customers"]

    all_q = {"Customers": q_cust, "OrdersSummary": q_orders}
    out = evaluate_query(q_orders, all_queries=all_q)
    assert out.columns == ["OrderId", "CustId", "Region", "Cust.Name", "Cust.Tier", "Jan", "Feb"]
    assert out.rows == [
        [1, "C1", "North", "Alice", "Gold", 100.0, None],
        [2, "C2", "North", "Bob", "Silver", 150.0, None],
        [3, "C1", "North", "Alice", "Gold", None, 200.0],
        [4, "C9", "West", None, None, None, 50.0],
    ]

    # Table.UnpivotOtherColumns + Table.Group + Table.Distinct + Table.RenameColumns roundtrip in excel_style=True
    q_wide = PowerQueryDefinition(
        name="WideSales",
        source_kind="csv",
        source_params={"path": str(csv_orders)},
        steps=[
            QueryStep("FillDown", {"columns": ["Region"]}),
            QueryStep("RenameColumns", {"renames": [["Sales", "Revenue"]]}),
            QueryStep("GroupBy", {"keys": ["Region"], "aggregations": [{"name": "TotalRev", "column": "Revenue", "op": "sum"}, {"name": "Rows", "op": "count_rows"}]}),
            QueryStep("SortRows", {"specs": [["Region", True]]}),
        ],
    )
    excel_m = render_m_script(q_wide, excel_style=True)
    assert "Table.FillDown(" in excel_m
    assert "Table.RenameColumns(" in excel_m
    assert "Table.Group(" in excel_m
    assert "each List.Sum([Revenue])" in excel_m
    reparsed_wide = parse_m_script("WideSales", excel_m)
    r_wide = evaluate_query(reparsed_wide)
    assert r_wide.rows == [["North", 450.0, 3], ["West", 50.0, 1]]

    # Direct UnpivotOtherColumns & Distinct
    t_piv = TabularData(columns=["Id", "Q1", "Q2"], rows=[[1, 10, 20], [1, 10, 20], [2, 30, None]])
    t_dist = apply_step(t_piv, QueryStep("DistinctRows", {"columns": ["Id"]}))
    assert t_dist.rows == [[1, 10, 20], [2, 30, None]]
    t_unp = apply_step(t_dist, QueryStep("UnpivotColumns", {"id_columns": ["Id"], "attribute_col": "Qtr", "value_col": "Amt", "mode": "other"}))
    assert t_unp.columns == ["Id", "Qtr", "Amt"]
    assert t_unp.rows == [[1, "Q1", 10], [1, "Q2", 20], [2, "Q1", 30]]


def test_real_m_security_ssrf_depth_and_cancellation_guards(tmp_path: Path):
    # 1. Legacy AST guard must still block __import__
    with pytest.raises(ValueError):
        apply_step(
            TabularData(columns=["A"], rows=[[1]]),
            QueryStep("AddCalculatedColumn", {"name": "Bad", "expression": "__import__('os').system('echo x')"}),
        )

    # 2. SSRF private network block applies inside Web.Contents evaluated by real M engine
    q_ssrf = parse_m_script(
        "SSRF",
        'let Source = Web.Contents("http://127.0.0.1:9999/secret.csv") in Source',
    )
    with pytest.raises(ValueError):
        evaluate_query(q_ssrf)

    # 3. Unknown identifier & recursion limit errors cleanly
    assert parse_m_ast("let x = {1..3} in x") is not None
    with pytest.raises(ValueError):
        evaluate_m_script("let rec = (n) => rec(n + 1), out = rec(0) in out")

    # 4. Cancellation inside M Table.SelectRows
    ev = threading.Event()
    ev.set()
    with pytest.raises(QueryCancelledError):
        evaluate_m_script('let t = #table({"A"}, {{1}, {2}}), f = Table.SelectRows(t, each [A] > 0) in f', cancel_event=ev)


def test_phase14c_ui_transform_wizards_and_excel_m_editor(qapp: QApplication, tmp_path: Path):
    del qapp
    csv_f = tmp_path / "ui_14c.csv"
    csv_f.write_text(
        "Region,Category,Quarter,Sales,Code\nnorth,Hardware,Q1,100,ab-1\n,Software,Q1,200,cd-1\nsouth,Hardware,Q2,150,ef-1\n",
        encoding="utf-8",
    )

    cols = ["Region", "Category", "Quarter", "Sales", "Code"]
    # 1. ReplaceValuesWizardDialog create + roundtrip edit
    rw = ReplaceValuesWizardDialog(cols)
    rw.old_edit.setText("ab-1")
    rw.new_edit.setText("AB-2")
    rw.cols_list.item(4).setCheckState(Qt.CheckState.Checked)
    rw.cols_list.item(0).setCheckState(Qt.CheckState.Unchecked)
    s_rep = rw.to_step()
    assert s_rep.op == "ReplaceValue"
    assert s_rep.params["columns"] == ["Code"]
    rw.close()

    # 2. PivotUnpivotWizardDialog create + roundtrip edit
    pw = PivotUnpivotWizardDialog(cols)
    pw.mode_combo.setCurrentIndex(pw.mode_combo.findData("pivot"))
    pw.pivot_attr_combo.setCurrentText("Quarter")
    pw.pivot_val_combo.setCurrentText("Sales")
    s_piv = pw.to_step()
    assert s_piv.op == "PivotColumns"
    assert s_piv.params["attribute_col"] == "Quarter"
    assert s_piv.params["value_col"] == "Sales"
    pw.close()

    # 3. TransformColumnWizardDialog ChangeType + TextTransform
    tw = TransformColumnWizardDialog(cols)
    cb_sales = tw.types_table.cellWidget(3, 1)
    cb_sales.setCurrentIndex(cb_sales.findData("number"))
    s_ct = tw.to_step()
    assert s_ct.op == "ChangeType"
    assert s_ct.params["col_types"] == {"Sales": "number"}
    tw.close()

    # 4. GroupByWizardDialog
    gw = GroupByWizardDialog(cols)
    s_gb = gw.to_step()
    assert s_gb.op == "GroupBy"
    gw.close()

    # 5. ColumnSelectDialog FillDown
    fd = ColumnSelectDialog("Fill Down", cols, "FillDown")
    s_fd = fd.to_step()
    assert s_fd == QueryStep(op="FillDown", params={"columns": ["Region"]})
    fd.close()

    # 6. PowerQueryDialog live UI integration + Excel M toggle + manual Excel M apply + workbook save/reload
    b = WorkbookBridge()
    dlg = PowerQueryDialog(b, initial_kind="csv")
    try:
        dlg.name_edit.setText("SalesClean")
        dlg.source_edit.setText(str(csv_f))
        dlg.target_sheet_edit.setText("SalesOut")
        dlg._steps = [s_fd, s_ct, s_rep]
        dlg.excel_m_chk.setChecked(True)
        m_txt = dlg.m_editor.toPlainText()
        assert "Table.FillDown(" in m_txt
        assert "Table.TransformColumnTypes(" in m_txt
        assert "Table.ReplaceValue(" in m_txt

        # Hand-edit authentic M script with #table and SelectRows + Text.Upper and click Apply M
        custom_m = """let
    Source = #table({"Name", "Score"}, {{"alice", 90}, {"bob", 70}}),
    #"Upper" = Table.TransformColumns(Source, {{"Name", Text.Upper, type text}}),
    #"Pass" = Table.SelectRows(#"Upper", each [Score] >= 80)
in
    #"Pass"
"""
        dlg.m_editor.setPlainText(custom_m)
        assert dlg.apply_m_script_edits() is True
        assert dlg.last_preview is not None
        assert dlg.last_preview.columns == ["Name", "Score"]
        assert dlg.last_preview.rows == [["ALICE", 90]]
        dlg.accept()
    finally:
        dlg.close()

    assert b.get_cell_value(1, 0, sheet="SalesOut") == "ALICE"
    assert b.get_cell_value(1, 1, sheet="SalesOut") == 90

    loaded = load_queries_from_workbook(b)
    assert len(loaded) == 1
    assert loaded[0].source_kind == "m_script"
    qc = QueriesConnectionsDialog(b)
    try:
        qc.refresh_all()
    finally:
        qc.close()
    assert b.get_cell_value(1, 0, sheet="SalesOut") == "ALICE"


def test_phase14c_review_regression_guards(qapp: QApplication, tmp_path: Path):
    del qapp
    from hms_excel.data_tools.m_lang import MRuntimeError

    # 1. Critical #1: Lexical closure capture inside `let`, real recursion, and MAX_M_DEPTH guard
    lex_m = """
let
    Limit = 10,
    Mult = 2,
    Fact = (n) => if n <= 1 then 1 else n * Fact(n - 1),
    Base = #table({"A"}, {{4}, {8}, {12}}),
    Filt = Table.SelectRows(Base, each [A] * Mult > Limit),
    Added = Table.AddColumn(Filt, "Fact5", each Fact(5) + Mult)
in
    Added
"""
    lex_res = evaluate_m_script(lex_m)
    assert lex_res.rows == [[8, 122], [12, 122]]

    with pytest.raises(MRuntimeError, match="Maximum M call recursion depth exceeded"):
        evaluate_m_script("let rec = (n) => rec(n + 1), out = rec(0) in out")
    safe_rec = evaluate_m_script("let rec = (n) => rec(n + 1), out = try rec(0) otherwise -1 in out")
    assert safe_rec.rows == [[-1]]

    # 2. Important #2: `"open"` substring inside valid M expression must not be blocked
    open_tbl = apply_step(
        TabularData(columns=["Status"], rows=[["open"], ["closed"]]),
        QueryStep("AddCalculatedColumn", {"name": "IsOpen", "expression": 'if [Status] = "open" then 1 else 0'}),
    )
    assert open_tbl.rows == [["open", 1], ["closed", 0]]

    # 3. Important #3: Apply M blocks unsuppressed signals (no legacy overwrite) and clears stale source fields
    csv_f = tmp_path / "apply_m.csv"
    csv_f.write_text("Item,Val\nA,10\nB,25\n", encoding="utf-8")
    b = WorkbookBridge()
    dlg = PowerQueryDialog(b, initial_kind="csv")
    try:
        dlg.name_edit.setText("CsvRealM")
        dlg.excel_m_chk.setChecked(False)
        dlg.extra_edit.setText("stale-opt")
        excel_csv_m = (
            "let\n"
            f'    Source = Csv.Document(File.Contents("{str(csv_f)}")),\n'
            '    #"Filtered" = Table.SelectRows(Source, each [Val] > 15)\n'
            "in\n"
            '    #"Filtered"'
        )
        dlg.m_editor.setPlainText(excel_csv_m)
        assert dlg.apply_m_script_edits() is True
        assert "Table.SelectRows(" in dlg.m_editor.toPlainText()
        assert len(dlg._steps) == 1
        assert dlg._steps[0].op == "FilterRows"
        assert dlg.last_preview is not None and dlg.last_preview.rows == [["B", 25]]

        # Switching to #table m_script via Apply M must clear stale source_edit / extra_edit
        dlg.m_editor.setPlainText('let Source = #table({"K"}, {{1}}) in Source')
        assert dlg.apply_m_script_edits() is True
        assert dlg.kind_combo.currentData() == "m_script"
        assert dlg.source_edit.text() == ""
        assert dlg.extra_edit.text() == ""
    finally:
        dlg.close()

    # 4. Important #4: Excel.CurrentWorkbook(){[Name = "..."]}[Content] AST roundtrip with spaces around '='
    wb_range_q = PowerQueryDefinition(
        name="RangeQ",
        source_kind="range",
        source_params={"ref": "Sheet1!A1:B3"},
        steps=[QueryStep("FillDown", {"columns": ["Region"]})],
    )
    rendered_r = render_m_script(wb_range_q, excel_style=True)
    reparsed_r = parse_m_script("RangeQ", rendered_r.replace('[Name="', '[Name = "'))
    assert reparsed_r.source_kind == "range"
    assert reparsed_r.source_params.get("ref") == "Sheet1!A1:B3"
    assert [s.op for s in reparsed_r.steps] == ["FillDown"]

    # 5. Minor #6: precedence (`1 < 2 is logical`), bool range guard, List.Sum, Text.BeforeDelimiter, JoinKind=0 Inner
    assert evaluate_m_script("1 < 2 is logical").rows == [[True]]
    with pytest.raises(MRuntimeError):
        evaluate_m_script("{false..true}")
    assert evaluate_m_script("List.Sum({})").rows == [[None]]
    assert evaluate_m_script('List.Sum({"10", 5.5})').rows == [[15.5]]
    assert evaluate_m_script('Text.BeforeDelimiter("a-b-c", "-", 1)').rows == [["a-b"]]
    join_inner = evaluate_m_script(
        """let
            L = #table({"K"}, {{1}, {2}}),
            R = #table({"K", "V"}, {{2, "hit"}}),
            J = Table.NestedJoin(L, "K", R, "K", "Sub", 0),
            E = Table.ExpandTableColumn(J, "Sub", {"V"}, {"V"})
        in E"""
    )
    assert join_inner.rows == [[2, "hit"]]
