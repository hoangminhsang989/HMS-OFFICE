"""What an office worker does every day: type, paste, filter, move, save, recover."""

from __future__ import annotations

from datetime import date
import os
import zipfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QFileDialog
import pytest

from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui import user_entry
from hms_excel.ui.user_entry import EN_US, VI_VN, formula_for_user, formula_from_user, parse_user_entry

DEC_25 = user_entry.date_to_serial(date(2026, 12, 25))


@pytest.fixture
def vi():
    user_entry.set_entry_locale(VI_VN)
    yield
    user_entry.set_entry_locale(None)


@pytest.fixture
def en():
    user_entry.set_entry_locale(EN_US)
    yield
    user_entry.set_entry_locale(None)


@pytest.fixture
def win(tmp_path, en):
    app = QApplication.instance() or QApplication([])
    w = ExcelMainWindow(user_data_dir=tmp_path / "data")
    w.resize(1000, 700)
    w.show()
    app.processEvents()
    yield w
    w._bypass_unsaved_prompt = True
    w.close()
    app.processEvents()


def fill(b: WorkbookBridge, rows: list[list[str]], r0: int = 0, c0: int = 0) -> None:
    b.set_range_inputs([(r0 + r, c0 + c, v) for r, row in enumerate(rows) for c, v in enumerate(row)])


def filtered_list(b: WorkbookBridge) -> None:
    """Rows 2 and 4 (0-based) are hidden by the filter."""
    fill(b, [["Loai", "So"], ["A", "1"], ["B", "2"], ["A", "3"], ["B", "4"], ["A", "5"]])
    b.set_selection((0, 0), [(0, 0, 5, 1)])
    b.toggle_auto_filter()
    b.apply_column_filter(0, {"kind": "values", "values": ["A"]})
    assert [r for r in range(6) if b.is_row_filter_hidden(r)] == [2, 4]


# ---- typing --------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("text", "raw", "num_format"),
    [
        ("1.234,5", "1234.5", "#,##0.00"),
        ("1234,5", "1234.5", None),
        ("0,25", "0.25", None),
        ("500.000 đ", "500000", '#,##0 "đ"'),
        ("12,5%", "0.125", "0.00%"),
        ("25/12/2026", str(DEC_25), "dd/mm/yyyy"),
        ("0123456789", "0123456789", None),
        ("Phòng 12", "Phòng 12", None),
        ("=SUM(A1;1,5)", "=SUM(A1,1.5)", None),
        ("=SUM(A1,B1)", "=SUM(A1,B1)", None),
    ],
)
def test_vietnamese_typing(text, raw, num_format):
    entry = parse_user_entry(text, VI_VN)
    assert (entry.raw, entry.num_format) == (raw, num_format)


@pytest.mark.parametrize(
    ("text", "raw"),
    [("1,234.5", "1234.5"), ("12/25/2026", str(DEC_25)), ("25/12/2026", "25/12/2026"), ("=SUM(A1,B1)", "=SUM(A1,B1)")],
)
def test_english_typing(text, raw):
    assert parse_user_entry(text, EN_US).raw == raw


def test_formula_text_goes_there_and_back():
    f = '=IF(A1>1.5,"a,b;c",ROUND(B1,2))'
    shown = formula_for_user(f, VI_VN)
    assert shown == '=IF(A1>1,5;"a,b;c";ROUND(B1;2))'
    assert formula_from_user(shown, VI_VN) == f


def test_typing_in_a_cell_and_editing_it_again(win, vi):
    g, b = win.grid_canvas, win.bridge
    g.commit_edit("25/12/2026")
    assert b.get_cell_value(0, 0) == DEC_25
    assert b.get_cell_display(0, 0) == "25/12/2026"
    assert b.get_cell_display_raw(0, 0) == "25/12/2026"
    g.commit_edit(b.get_cell_display_raw(0, 0))
    assert b.get_cell_value(0, 0) == DEC_25
    b.set_selection((1, 0), [(1, 0, 1, 0)])
    g.commit_edit("1.234,56")
    assert b.get_cell_value(1, 0) == 1234.56
    assert b.iter_shown_cells(1, 0, 1, 0)[0][2] == "1.234,56"
    b.set_selection((2, 0), [(2, 0, 2, 0)])
    g.commit_edit("=ROUND(A2;1)*1,5")
    assert b.get_cell_raw(2, 0) == "=ROUND(A2,1)*1.5"
    assert b.get_cell_display_raw(2, 0) == "=ROUND(A2;1)*1,5"
    b.set_selection((3, 0), [(3, 0, 5, 0)])
    g.commit_batch_edit("=ROUND(3;2)")
    assert [b.get_cell_raw(r, 0) for r in (3, 4, 5)] == ["=ROUND(3,2)"] * 3


def test_typed_date_is_one_undo_step_and_codes_stay_text(win, vi):
    g, b = win.grid_canvas, win.bridge
    g.commit_edit("25/12/2026")
    b.undo()
    assert b.get_cell_value(0, 0) is None
    assert b.get_cell_style(0, 0)["num_format"] == "General"
    g.commit_edit("'0123")
    assert b.get_cell_value(0, 0) == "0123"
    b.apply_style_range(1, 0, 1, 0, {"num_format": "@"})
    b.set_selection((1, 0), [(1, 0, 1, 0)])
    g.commit_edit("0912345678")
    assert b.get_cell_value(1, 0) == "0912345678"


def test_paste_from_another_program_and_insert_date(win, vi):
    g, b = win.grid_canvas, win.bridge
    g.paste_tsv("Ngày\tTiền\n25/12/2026\t1.500,5")
    assert b.get_cell_value(1, 0) == DEC_25
    assert b.get_cell_value(1, 1) == 1500.5
    b.set_selection((4, 0), [(4, 0, 4, 0)])
    win._cmd_insert_current_date()
    assert isinstance(b.get_cell_value(4, 0), (int, float))
    win._cmd_insert_current_date()
    b.set_selection((4, 0), [(4, 0, 4, 0)])
    g.fill_down_drag(6, 0)
    assert b.get_cell_value(6, 0) == b.get_cell_value(4, 0) + 2


# ---- what is still being typed -------------------------------------------------------------------


def test_save_takes_the_cell_being_edited(win, tmp_path):
    path = tmp_path / "a.xlsx"
    QTest.keyClicks(win.grid_canvas, "77")
    assert win.grid_canvas.is_editing()
    win.save_file(path)
    check = WorkbookBridge()
    check.open_file(path)
    assert check.get_cell_value(0, 0) == 77


def test_save_and_sheet_switch_take_the_formula_bar_text(win, tmp_path):
    QTest.keyClicks(win.formula_bar.fx_input, "88")
    win.save_file(tmp_path / "a.xlsx")
    assert win.bridge.get_cell_value(0, 0) == 88
    win.bridge.add_sheet("Hai", switch=False)
    win.bridge.set_selection((1, 0), [(1, 0, 1, 0)])
    QTest.keyClicks(win.grid_canvas, "99")
    win.sheet_tabs.select_sheet("Hai")
    assert win.bridge.get_cell_value(1, 0, sheet="Sheet1") == 99
    assert win.bridge.get_cell_value(1, 0, sheet="Hai") is None


def test_closing_asks_about_the_cell_being_edited(win):
    asked = []
    win.set_unsaved_prompt_handler(lambda what: asked.append(what) or "cancel")
    QTest.keyClicks(win.grid_canvas, "5")
    win.close()
    assert asked == ["close"]
    assert win.bridge.get_cell_value(0, 0) == 5


# ---- filtered lists ------------------------------------------------------------------------------


def test_clear_fill_and_batch_entry_leave_filtered_rows_alone(win):
    g, b = win.grid_canvas, win.bridge
    filtered_list(b)
    b.set_selection((1, 1), [(1, 1, 5, 1)])
    g.fill_down_selection()
    assert [b.get_cell_value(r, 1) for r in range(1, 6)] == [1, 2, 1, 4, 1]
    g.commit_batch_edit("9")
    assert [b.get_cell_value(r, 1) for r in range(1, 6)] == [9, 2, 9, 4, 9]
    b.set_selection((1, 1), [(1, 1, 5, 1)])
    g._clear_selection_cells()
    assert [b.get_cell_value(r, 1) for r in range(1, 6)] == [None, 2, None, 4, None]


def test_copy_takes_only_the_rows_in_view(win):
    g, b = win.grid_canvas, win.bridge
    filtered_list(b)
    b.set_cell_input(5, 2, "=B6*10")
    b.set_selection((1, 0), [(1, 0, 5, 2)])
    assert g.copy_selection().split("\n") == ["A\t1\t", "A\t3\t", "A\t5\t50"]
    b.set_selection((10, 0), [(10, 0, 10, 0)])
    assert g.paste_from_clipboard()
    assert [b.get_cell_value(r, 1) for r in range(10, 14)] == [1, 3, 5, None]
    assert b.get_cell_raw(12, 2) == "=B13*10"


# ---- cut, copy, paste ----------------------------------------------------------------------------


def test_moved_cells_keep_their_formulas(win):
    g, b = win.grid_canvas, win.bridge
    fill(b, [["1", "=A1+A2", ""], ["2", "=SUM(A1:A2)", "=C9"]])
    b.set_defined_name("Tong", "=Sheet1!$A$1:$A$2")
    b.set_selection((0, 0), [(0, 0, 1, 0)])
    g.copy_selection(cut=True)
    b.set_selection((0, 4), [(0, 4, 0, 4)])
    assert g.paste_from_clipboard()
    assert b.get_cell_raw(0, 1) == "=E1+E2"
    assert b.get_cell_raw(1, 1) == "=SUM(E1:E2)"
    assert b.get_cell_raw(1, 2) == "=C9"
    assert b.get_cell_value(1, 1) == 3
    assert "$E$1:$E$2" in str(b.list_defined_names())
    b.undo()
    assert b.get_cell_raw(0, 1) == "=A1+A2"
    assert b.get_cell_value(0, 0) == 1


def test_moved_formula_does_not_shift(win):
    g, b = win.grid_canvas, win.bridge
    fill(b, [["1", "=A1*2"]])
    b.set_selection((0, 1), [(0, 1, 0, 1)])
    g.copy_selection(cut=True)
    b.set_selection((5, 5), [(5, 5, 5, 5)])
    g.paste_from_clipboard()
    assert b.get_cell_raw(5, 5) == "=A1*2"


def test_one_copied_cell_fills_the_selection(win):
    g, b = win.grid_canvas, win.bridge
    fill(b, [["1", "=A1*2"], ["2", ""], ["3", ""]])
    b.set_selection((0, 1), [(0, 1, 0, 1)])
    g.copy_selection()
    b.set_selection((1, 1), [(1, 1, 2, 1)])
    g.paste_from_clipboard()
    assert [b.get_cell_raw(r, 1) for r in range(3)] == ["=A1*2", "=A2*2", "=A3*2"]
    b.set_selection((0, 5), [(0, 5, 2, 6)])
    g.paste_tsv("7")
    assert all(b.get_cell_value(r, c) == 7 for r in range(3) for c in (5, 6))


# ---- files ---------------------------------------------------------------------------------------


def test_failed_save_keeps_the_old_file(tmp_path, monkeypatch):
    path = tmp_path / "a.xlsx"
    b = WorkbookBridge()
    b.set_cell_input(0, 0, "1")
    b.save_file(path)
    old = path.read_bytes()
    os.chmod(path, 0o444)
    b.set_cell_input(0, 0, "2")
    try:
        with pytest.raises((OSError, ValueError)):
            b.save_file(path)
        assert path.read_bytes() == old
        assert [p.name for p in tmp_path.iterdir()] == ["a.xlsx"]
    finally:
        os.chmod(path, 0o666)


def test_csv_keeps_full_values_and_codes(tmp_path):
    b = WorkbookBridge()
    fill(b, [["1234567.891", "123456789012"]])
    b.set_col_width(0, 2)
    out = tmp_path / "a.csv"
    b.export_csv(out, encoding="utf-8", delimiter=",")
    text = out.read_text(encoding="utf-8-sig")
    assert "1234567.891,123456789012" in text and "#" not in text
    src = tmp_path / "b.csv"
    src.write_text("0912345678,079123456789,1234567890123456789\n", encoding="utf-8")
    b2 = WorkbookBridge()
    b2.import_csv(src)
    assert [b2.get_cell_value(0, c) for c in range(3)] == ["0912345678", "079123456789", "1234567890123456789"]


def test_ods_keeps_number_formats(tmp_path):
    formats = ["dd/mm/yyyy", "#,##0", "0.00%", "@", "#,##0.00"]
    b = WorkbookBridge()
    for c, f in enumerate(formats):
        b.set_cell_input(0, c, "46381")
        b.apply_style_range(0, c, 0, c, {"num_format": f})
    before = [b.get_cell_display(0, c) for c in range(5)]
    b.save_file(tmp_path / "a.ods")
    b2 = WorkbookBridge()
    b2.open_file(tmp_path / "a.ods")
    assert [b2.get_cell_display(0, c) for c in range(5)] == before


def test_old_formats_warn_before_dropping_content(win, tmp_path):
    fill(win.bridge, [["a", "b"], ["1", "2"]])
    win.bridge.create_chart(source_range="A1:B2")
    asked = []
    answer = ["cancel"]
    win.set_format_loss_handler(lambda path, lost: asked.append(lost) or answer[0])
    assert win.save_file(tmp_path / "a.xls") is None
    assert asked == [["charts"]] and not (tmp_path / "a.xls").exists()
    answer[0] = "xlsx"
    win.save_file(tmp_path / "a.xls")
    assert (tmp_path / "a.xlsx").exists() and not (tmp_path / "a.xls").exists()
    answer[0] = "keep"
    assert win.save_file(tmp_path / "a.xls")
    win.save_file()
    assert len(asked) == 3, "not asked again for the same file and content"
    win.bridge.new_workbook()
    win.bridge.set_cell_input(0, 0, "1")
    assert win.save_file(tmp_path / "plain.xls")
    assert len(asked) == 3


def test_content_not_read_from_the_file_is_reported(win, tmp_path):
    from hms_excel.format_loss import lost_content

    path = tmp_path / "a.ods"
    win.bridge.set_cell_input(0, 0, "1")
    win.bridge.save_file(path)
    with zipfile.ZipFile(path, "a") as zf:
        zf.writestr("Object 1/content.xml", "<x/>")
    win.bridge.open_file(path)
    assert lost_content(win.bridge, path) == ["charts"]


def test_txt_is_saved_as_text_and_other_types_are_refused(tmp_path):
    src = tmp_path / "a.txt"
    src.write_text("a\tb\n1\t2\n", encoding="utf-8")
    b = WorkbookBridge()
    b.open_file(src)
    b.set_cell_input(1, 1, "3")
    b.save_file(src)
    assert not zipfile.is_zipfile(src)
    assert src.read_text(encoding="utf-8-sig").split() == ["a", "b", "1", "3"]
    with pytest.raises(ValueError):
        b.save_file(tmp_path / "a.pdf")
    assert not (tmp_path / "a.pdf").exists()


def test_save_as_adds_the_picked_extension(win, tmp_path, monkeypatch):
    monkeypatch.setattr(
        QFileDialog,
        "getSaveFileName",
        lambda *a, **k: (str(tmp_path / "Bao cao 25.12"), "Legacy 97-2003 Workbook (*.xls)"),
    )
    win.bridge.set_cell_input(0, 0, "1")
    win.save_file_as_dialog()
    assert (tmp_path / "Bao cao 25.12.xls").exists()


def test_recovering_one_workbook_keeps_the_others(win, monkeypatch):
    from types import SimpleNamespace

    orphans = [SimpleNamespace(title=t, saved_at_utc="") for t in ("moi", "cu")]
    dismissed, recovered = [], []
    monkeypatch.setattr(win, "list_orphaned_autorecover", lambda: orphans)
    monkeypatch.setattr(win, "recover_autorecover_snapshot", lambda s, password=None: recovered.append(s.title))
    monkeypatch.setattr(win, "dismiss_autorecover_snapshot", lambda s: dismissed.append(s.title))
    assert win.check_and_offer_autorecover(lambda _o: "recover") == "recovered"
    assert (recovered, dismissed) == (["moi"], [])


def test_damaged_file_on_the_command_line_does_not_stop_the_start(tmp_path, monkeypatch):
    from hms_excel import __main__ as entry

    bad = tmp_path / "hong.xlsx"
    bad.write_bytes(b"not a workbook")
    monkeypatch.setenv("HMS_EXCEL_DATA_DIR", str(tmp_path / "d"))
    monkeypatch.setenv("APPDATA", str(tmp_path / "ad"))
    assert entry.main(["--smoke", str(bad)]) == 0


# ---- lists ---------------------------------------------------------------------------------------


def test_sort_without_titles_sorts_every_row(win):
    b = win.bridge
    fill(b, [["5"], ["3"], ["9"], ["1"]])
    b.set_selection((0, 0), [(0, 0, 0, 0)])
    win._cmd_quick_sort("ascending")
    assert [b.get_cell_value(r, 0) for r in range(4)] == [1, 3, 5, 9]


def test_sort_keeps_titles(win):
    b = win.bridge
    fill(b, [["Diem"], ["3"], ["9"], ["1"]])
    b.set_selection((0, 0), [(0, 0, 0, 0)])
    win._cmd_quick_sort("ascending")
    assert [b.get_cell_value(r, 0) for r in range(4)] == ["Diem", 1, 3, 9]


def test_rows_can_be_inserted_inside_a_filtered_list(win):
    b = win.bridge
    fill(b, [["Loai", "So"], ["A", "1"], ["B", "2"]])
    b.set_selection((0, 0), [(0, 0, 2, 1)])
    b.toggle_auto_filter()
    b.insert_rows(2, 1)
    assert b.get_cell_value(3, 0) == "B"
    assert tuple(b.get_auto_filter_info()["range"]) == (0, 0, 3, 1)


def test_dark_theme_shows_black_text(win):
    from PySide6.QtCore import QRectF

    g = win.grid_canvas
    style = win.bridge.get_cell_style(0, 0)
    win.set_office_theme("dark", persist=False)
    try:
        color = g._resolve_cell_text_appearance(None, QRectF(0, 0, 50, 20), style, None, None, None)[2]
        assert color and color > 0x808080
        filled = {**style, "fill": {**style["fill"], "pattern": "solid", "fg_rgb": 0xFFFF00}}
        assert g._resolve_cell_text_appearance(None, QRectF(0, 0, 50, 20), filled, None, None, None)[2] is None
    finally:
        win.set_office_theme("colorful", persist=False)


def test_merged_cells_grow_with_inserted_rows(win):
    b = win.bridge
    b.set_cell_input(0, 0, "Nhóm")
    b.merge_cells(0, 0, 3, 0)
    b.insert_rows(2, 1)
    assert [tuple(m) for m in b.merged_ranges()] == [(0, 0, 4, 0)]
    b.undo()
    assert [tuple(m) for m in b.merged_ranges()] == [(0, 0, 3, 0)]


def test_slice_colours_of_a_chart_are_read_and_kept(tmp_path):
    b = WorkbookBridge()
    fill(b, [["", "So"], ["a", "1"], ["b", "2"]])
    b.create_chart_from_selection(0, 0, 2, 1, chart_type="pie")
    b.save_file(tmp_path / "a.xlsx")
    point = (
        '<c:dPt><c:idx val="1"/><c:bubble3D val="0"/><c:spPr><a:solidFill xmlns:a="http://schemas.openxmlformats.org/'
        'drawingml/2006/main"><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dPt>'
    )
    with zipfile.ZipFile(tmp_path / "a.xlsx") as src, zipfile.ZipFile(tmp_path / "b.xlsx", "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name.startswith("xl/charts/chart"):
                assert b"<c:val>" in data
                data = data.replace(b"<c:val>", point.encode() + b"<c:val>", 1)
            dst.writestr(name, data)
    for source, target in (("b.xlsx", "c.xlsx"), ("c.xlsx", "d.xlsx")):
        other = WorkbookBridge()
        other.open_file(tmp_path / source)
        chart = other.list_charts()[0]
        snap = other.evaluate_chart_snapshot(chart["id"])
        assert snap["series"][0]["point_colors"] == {1: 0xFF0000}
        other.save_file(tmp_path / target)


def test_large_paste_respects_a_text_column(vi):
    b = WorkbookBridge()
    b.apply_style_range(0, 1, 1048575, 1, {"num_format": "@"})
    b.enter_user_texts([(r, c, "0912") for r in range(100) for c in range(2)])
    assert (b.get_cell_value(50, 0), b.get_cell_value(50, 1)) == (912, "0912")
