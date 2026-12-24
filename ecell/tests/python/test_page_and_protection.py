from __future__ import annotations

import zipfile
import pytest

from hms_excel.bridge import WorkbookBridge
from hms_excel_core import PyWorkbook


def test_python_page_setup_paper_sizes_tokens_breaks_pagination_and_signals(tmp_path):
    bridge = WorkbookBridge()
    page_events: list[str] = []
    view_events: list[str] = []
    dn_events: int = 0

    def on_dn():
        nonlocal dn_events
        dn_events += 1

    bridge.page_setup_changed.connect(page_events.append)
    bridge.view_mode_changed.connect(view_events.append)
    bridge.defined_names_changed.connect(on_dn)

    sizes = bridge.list_paper_sizes()
    assert len(sizes) == 42
    assert any(s["name"] == "a4" and s["code"] == 9 for s in sizes)

    for r in range(60):
        bridge.set_cell_input(r, 0, f"Row{r + 1}")
        bridge.set_cell_input(r, 8, r * 10)

    bridge.set_page_setup(
        {
            "orientation": "landscape",
            "paper_size": "a4",
            "scale": 90,
            "fit_to_page": False,
            "page_order": "over_then_down",
            "print_errors": "dash",
            "print_comments": "in_place",
            "first_page_number": 3,
            "margins": {"left": 0.5, "right": 0.5, "top": 0.6, "bottom": 0.6},
            "options": {"gridlines": True, "headings": True, "horizontal_centered": True},
            "header_footer": {
                "odd_header": "&L&BReport &F&C&A&RPage &P of &N",
                "odd_footer": "&L&D &T&R&Z",
            },
        }
    )
    assert "Sheet1" in page_events

    ps = bridge.get_page_setup()
    assert ps["orientation"] == "landscape"
    assert ps["orientation_code"] == 2
    assert ps["paper_size"] == "a4"
    assert ps["paper_size_code"] == 9
    assert ps["scale"] == 90
    assert ps["page_order"] == "over_then_down"
    assert ps["print_errors"] == "dash"
    assert ps["print_comments"] == "in_place"
    assert ps["first_page_number"] == 3
    assert ps["options"]["gridlines"] is True

    hf_fmt = bridge.format_header_footer(
        2,
        7,
        workbook_name="Sales.xlsx",
        file_path=r"C:\Work\Sales.xlsx",
        now=(2026, 11, 25, 14, 30, 0),
    )
    assert hf_fmt["header"]["left"] == "Report Sales.xlsx"
    assert hf_fmt["header"]["center"] == "Sheet1"
    assert hf_fmt["header"]["right"] == "Page 2 of 7"
    assert hf_fmt["footer"]["left"] == "2026-11-25 14:30"
    assert hf_fmt["footer"]["right"] == "C:\\Work\\"

    bridge.set_print_area([(0, 0, 29, 8)])
    bridge.set_print_titles(row_range=(0, 1), col_range=(0, 0))
    assert dn_events >= 2
    assert bridge.get_print_area() == [(0, 0, 29, 8)]
    assert bridge.get_print_titles() == {"row_range": (0, 1), "col_range": (0, 0)}

    bridge.set_manual_page_break("row", 10, enabled=True)
    bridge.set_manual_page_break("col", 4, enabled=True)
    breaks = bridge.get_page_breaks()
    assert breaks["manual_rows"] == [10]
    assert breaks["manual_cols"] == [4]

    pages = bridge.compute_print_pages()
    assert pages["total_pages"] >= 4
    assert pages["pages"][0]["page_number"] == 3
    assert pages["pages"][0]["row_range"] == (0, 9)

    bridge.set_window_view(view_mode="page_break_preview", show_gridlines=False, show_headings=False)
    assert "Sheet1" in view_events
    wv = bridge.get_window_view()
    assert wv == {
        "view_mode": "page_break_preview",
        "view_mode_code": 2,
        "show_gridlines": False,
        "show_headings": False,
        "right_to_left": False,
    }

    # Undo/Redo fires view_mode_changed & page_setup_changed
    page_events.clear()
    view_events.clear()
    assert bridge.undo() is True
    assert "Sheet1" in view_events
    assert "Sheet1" in page_events
    assert bridge.get_window_view()["view_mode"] == "normal"
    assert bridge.redo() is True
    assert bridge.get_window_view()["view_mode"] == "page_break_preview"

    out_xlsx = tmp_path / "page_setup.xlsx"
    bridge.save_xlsx(out_xlsx)

    with zipfile.ZipFile(out_xlsx, "r") as zf:
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        s1_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert "_xlnm.Print_Area" in wb_xml
        assert "_xlnm.Print_Titles" in wb_xml
        assert 'view="pageBreakPreview"' in s1_xml
        assert 'showGridLines="0"' in s1_xml
        assert 'showRowColHeaders="0"' in s1_xml

    page_events.clear()
    view_events.clear()
    bridge2 = WorkbookBridge()
    bridge2.page_setup_changed.connect(page_events.append)
    bridge2.view_mode_changed.connect(view_events.append)
    bridge2.load_xlsx(out_xlsx)
    assert "Sheet1" in page_events
    assert "Sheet1" in view_events
    assert bridge2.get_window_view()["view_mode"] == "page_break_preview"
    assert bridge2.get_page_setup()["paper_size"] == "a4"
    assert bridge2.get_page_breaks()["manual_rows"] == [10]
    assert bridge2.get_print_area() == [(0, 0, 29, 8)]

    py_wb = PyWorkbook.from_xlsx(str(out_xlsx))
    assert py_wb.get_page_setup("Sheet1")["orientation"] == "landscape"

    # Also verify TypeLib integer codes for window_view, sheet rename syncs Print_Area, and new_workbook resets signals
    bridge2.set_window_view(view_mode=3, show_gridlines=True, show_headings=True)
    assert bridge2.get_view_mode() == "page_layout"
    assert bridge2.get_show_gridlines() is True
    assert bridge2.get_show_headings() is True
    bridge2.rename_sheet("Sheet1", "Summary Sheet")
    assert any(
        dn[0] == "_xlnm.Print_Area" and dn[1] == "Summary Sheet" and "'Summary Sheet'!" in dn[2]
        for dn in bridge2.list_defined_names()
    )
    page_events.clear()
    view_events.clear()
    bridge2.new_workbook()
    assert "Sheet1" in page_events
    assert "Sheet1" in view_events
    assert bridge2.get_view_mode() == "normal"


def test_python_set_print_area_string_sheet_qualified_and_whole_axis_and_utf8_hf():
    bridge = WorkbookBridge()
    bridge.add_sheet("My Sheet")
    bridge.set_active_sheet("Sheet1")
    bridge.set_cell_input(0, 0, "A")
    bridge.set_cell_input(2, 2, "C3")

    # Sheet-qualified single & multi-area strings (unquoted & quoted)
    bridge.set_print_area("Sheet1!$A$1:$D$10")
    assert bridge.get_print_area("Sheet1") == [(0, 0, 9, 3)]

    bridge.set_print_area("sheet1!$B$2:$C$4")
    assert bridge.get_print_area("Sheet1") == [(1, 1, 3, 2)]

    bridge.set_print_area("'My Sheet'!$A$1:$D$10, 'My Sheet'!$F$2:$H$8", sheet="My Sheet")
    assert bridge.get_print_area("My Sheet") == [(0, 0, 9, 3), (1, 5, 7, 7)]

    # Whole-column and whole-row Print_Area strings
    bridge.set_print_area("$A:$C", sheet="Sheet1")
    assert bridge.get_print_area("Sheet1") == [(0, 0, 1_048_575, 2)]
    pages_col = bridge.compute_print_pages("Sheet1")
    assert pages_col["total_pages"] == 1
    assert pages_col["pages"][0]["col_range"] == (0, 2)

    bridge.set_print_area("Sheet1!$1:$5", sheet="Sheet1")
    assert bridge.get_print_area("Sheet1") == [(0, 0, 4, 16_383)]
    pages_row = bridge.compute_print_pages("Sheet1")
    assert pages_row["total_pages"] == 1
    assert pages_row["pages"][0]["row_range"] == (0, 4)
    assert pages_row["pages"][0]["col_range"] == (0, 2)

    # Mismatched foreign sheet or invalid formula expression raises ValueError
    with pytest.raises(ValueError):
        bridge.set_print_area("My Sheet!$A$1:$D$10", sheet="Sheet1")
    with pytest.raises(ValueError):
        bridge.set_print_area("'My Sheet'!$A$1:$D$10", sheet="Sheet1")
    with pytest.raises(ValueError):
        bridge.set_print_area("=1+2", sheet="Sheet1")

    # Empty string clears print area
    bridge.set_print_area("", sheet="Sheet1")
    assert bridge.get_print_area("Sheet1") == []

    # UTF-8 Vietnamese header/footer around &K does not panic
    bridge.set_page_setup(
        {
            "header_footer": {
                "odd_header": '&L&K123Đỏ&C&KFF0000Tiếng Việt&R&"Calibri,Bold"A &"Arial,Italic"B',
            }
        },
        sheet="Sheet1",
    )
    hf = bridge.format_header_footer(1, 1, sheet="Sheet1")
    assert hf["header"]["left"] == "123Đỏ"
    assert hf["header"]["center"] == "Tiếng Việt"
    assert hf["header"]["right"] == "A B"
    assert hf["header"]["right_runs"][1]["bold"] is False
    assert hf["header"]["right_runs"][1]["italic"] is True


def test_python_sheet_workbook_protection_allow_edit_ranges_cell_style_and_signals(tmp_path):
    from hms_excel_core import is_offcrypto_ole2, read_xlsx_bytes_with_password, write_xlsx_bytes_with_password

    bridge = WorkbookBridge()
    prot_events: list[str] = []
    bridge.protection_changed.connect(prot_events.append)

    bridge.set_cell_input(0, 0, "LockedVal")
    bridge.set_cell_input(0, 1, "=10+20")
    bridge.set_cell_input(1, 0, 30)
    bridge.set_cell_input(2, 0, 10)
    bridge.set_cell_input(3, 0, 20)

    # Default cell protection
    assert bridge.get_cell_protection(0, 0) == {"locked": True, "hidden": False}
    assert bridge.is_cell_editable(0, 0) is True
    assert bridge.is_cell_formula_hidden(0, 1) is False

    # Unlock B2 (1, 1) and hide formula on B1 (0, 1)
    bridge.set_cell_protection(1, 1, 1, 1, locked=False)
    bridge.set_cell_protection(0, 1, 0, 1, hidden=True)
    assert bridge.get_cell_protection(1, 1) == {"locked": False, "hidden": False}
    assert bridge.get_cell_protection(0, 1) == {"locked": True, "hidden": True}

    # AllowEditRange: C1:D3 passworded, E1:E3 open
    bridge.set_protected_ranges(
        [
            {"title": "Area1", "sqref": "C1:D3", "password": "rngpw"},
            {"title": "Open", "sqref": [(0, 4, 2, 4)]},
        ]
    )
    assert "Sheet1" in prot_events
    prot_events.clear()

    bridge.protect_sheet(password="sheetpw")
    assert "Sheet1" in prot_events
    status = bridge.get_protection_status()
    assert status["sheet_protected"] is True
    assert status["has_sheet_password"] is True
    assert status["workbook_protected"] is False
    assert bridge.is_cell_formula_hidden(0, 1) is True
    assert bridge.is_cell_editable(0, 0) is False
    assert bridge.is_cell_editable(1, 1) is True
    assert bridge.is_cell_editable(0, 2) is False
    assert bridge.is_cell_editable(0, 4) is True

    # Locked cell edit fails, unlocked succeeds, open range succeeds
    with pytest.raises(ValueError):
        bridge.set_cell_input(0, 0, "Blocked")
    bridge.set_cell_input(1, 1, "UnlockedOK")
    assert bridge.get_cell_display(1, 1) == "UnlockedOK"
    bridge.set_cell_input(0, 4, "OpenOK")
    assert bridge.get_cell_display(0, 4) == "OpenOK"

    # Unlock passworded AllowEditRange
    with pytest.raises(ValueError):
        bridge.unlock_protected_range("Area1", "wrong")
    bridge.unlock_protected_range("Area1", "rngpw")
    assert bridge.is_cell_editable(0, 2) is True
    bridge.set_cell_input(0, 2, "RangeUnlocked")
    assert bridge.get_cell_display(0, 2) == "RangeUnlocked"

    # Wrong password on unprotect raises ValueError and keeps sheet protected
    with pytest.raises(ValueError):
        bridge.unprotect_sheet("badpw")
    assert bridge.get_protection_status()["sheet_protected"] is True

    # Unprotect + Undo/Redo emits protection_changed
    prot_events.clear()
    bridge.unprotect_sheet("sheetpw")
    assert "Sheet1" in prot_events
    assert bridge.get_protection_status()["sheet_protected"] is False
    prot_events.clear()
    assert bridge.undo() is True
    assert "Sheet1" in prot_events
    assert bridge.get_protection_status()["sheet_protected"] is True
    assert bridge.redo() is True
    assert bridge.get_protection_status()["sheet_protected"] is False

    # Workbook protection blocks add/rename/delete sheet
    prot_events.clear()
    bridge.protect_workbook(password="wbpw", lock_structure=True, lock_windows=True)
    assert bridge.get_protection_status()["workbook_protected"] is True
    with pytest.raises(ValueError):
        bridge.add_sheet("BlockedSheet")
    with pytest.raises(ValueError):
        bridge.rename_sheet("Sheet1", "Nope")

    with pytest.raises(ValueError):
        bridge.unprotect_workbook("wrong")
    bridge.unprotect_workbook("wbpw")
    assert bridge.get_protection_status()["workbook_protected"] is False

    # Re-protect for encrypted file roundtrip
    bridge.protect_sheet(password="s2", allow_sort=True, allow_auto_filter=True)
    bridge.protect_workbook(password="wb2", lock_structure=True)

    enc_path = tmp_path / "encrypted.xlsx"
    bridge.save_file(enc_path, password="FileSecret!1")
    raw_bytes = enc_path.read_bytes()
    assert is_offcrypto_ole2(raw_bytes) is True

    # Opening without password or wrong password raises ValueError
    bridge2 = WorkbookBridge()
    with pytest.raises(ValueError):
        bridge2.open_file(enc_path)
    with pytest.raises(ValueError):
        bridge2.open_file(enc_path, password="wrong")

    prot_events.clear()
    bridge2.protection_changed.connect(prot_events.append)
    bridge2.open_file(enc_path, password="FileSecret!1")
    assert "Sheet1" in prot_events
    assert bridge2.get_cell_display(1, 1) == "UnlockedOK"
    assert bridge2.get_protection_status()["sheet_protected"] is True
    assert bridge2.get_protection_status()["workbook_protected"] is True
    assert bridge2.get_protection_status()["sheet_protection"]["allow_sort"] is True
    assert bridge2.get_protection_status()["sheet_protection"]["allow_auto_filter"] is True

    # Module-level PyO3 helpers
    wb_bytes = write_xlsx_bytes_with_password(bridge2.workbook, "PassB")
    assert is_offcrypto_ole2(wb_bytes) is True
    py_wb2 = read_xlsx_bytes_with_password(wb_bytes, "PassB")
    assert py_wb2.get_cell_display("Sheet1", 1, 1) == "UnlockedOK"

    # new_workbook emits protection_changed
    prot_events.clear()
    bridge2.new_workbook()
    assert "Sheet1" in prot_events
    assert bridge2.get_protection_status()["sheet_protected"] is False
    assert bridge2.get_protection_status()["workbook_protected"] is False


def test_fix_round1_python_protection_strict_visibility_and_csv_password_clear(tmp_path):
    bridge = WorkbookBridge()

    # 1. Overwriting/clearing active sheet or workbook protection without unprotecting raises ValueError
    bridge.protect_sheet(password="s1", allow_format_cells=True)
    with pytest.raises(ValueError):
        bridge.protect_sheet(password="s2")
    with pytest.raises(ValueError):
        bridge.protect_sheet(objects=False, scenarios=False)
    bridge.unprotect_sheet("s1")
    bridge.protect_sheet(password="s2", allow_format_cells=True)

    # Locking/unlocking cell protection fails even with allow_format_cells=True
    with pytest.raises(ValueError):
        bridge.set_cell_protection(0, 0, 0, 0, locked=False)
    with pytest.raises(ValueError):
        bridge.apply_style_range(0, 0, 0, 0, {"protection": {"hidden": True}})

    # Row/col hiding & print area defined name are blocked on protected sheet
    with pytest.raises(ValueError):
        bridge.set_row_hidden(0, True)
    with pytest.raises(ValueError):
        bridge.set_col_hidden(0, True)
    with pytest.raises(ValueError):
        bridge.set_defined_name("_xlnm.Print_Area", "Sheet1!$A$1:$B$2", scope="Sheet1")

    # Workbook protection overwrite rejected & lock_windows blocks freeze panes
    bridge.protect_workbook(password="w1", lock_structure=True, lock_windows=True)
    with pytest.raises(ValueError):
        bridge.protect_workbook(password="w2", lock_structure=False, lock_windows=False)
    with pytest.raises(ValueError):
        bridge.set_freeze_panes(1, 0)
    bridge.unprotect_workbook("w1")
    bridge.protect_workbook(password="w2", lock_structure=False, lock_windows=False)
    bridge.set_freeze_panes(1, 0)
    assert bridge.get_freeze_panes() == (1, 0)
    bridge.unprotect_workbook("w2")
    bridge.unprotect_sheet("s2")

    # 2. Strict sheet visibility parsing
    bridge.add_sheet("Second")
    bridge.set_sheet_visibility("hidden", sheet="Second")
    assert bridge.get_sheet_visibility("Second") == "hidden"
    bridge.set_sheet_visibility("very_hidden", sheet="Second")
    assert bridge.get_sheet_visibility("Second") == "veryHidden"
    bridge.set_sheet_visibility("VERYHIDDEN", sheet="Second")
    assert bridge.get_sheet_visibility("Second") == "veryHidden"
    bridge.set_sheet_visibility("Visible", sheet="Second")
    assert bridge.get_sheet_visibility("Second") == "visible"
    with pytest.raises(ValueError):
        bridge.set_sheet_visibility("invalid_state", sheet="Second")
    with pytest.raises(ValueError):
        bridge.set_sheet_visibility("hide", sheet="Second")

    # 3. import_csv / import_csv_bytes clears stale _encryption_password when sheet is None
    enc_path = tmp_path / "enc_src.xlsx"
    bridge.save_file(enc_path, password="FileSecret!1")
    bridge.load_xlsx(enc_path, password="FileSecret!1")
    assert bridge.has_encryption_password is True

    # Sheet-targeted CSV import keeps workbook encryption password
    bridge.import_csv_bytes(b"A,B\n1,2\n", sheet="CsvTab")
    assert bridge.has_encryption_password is True

    # Full-workbook import_csv_bytes (sheet=None) clears _encryption_password
    bridge.import_csv_bytes(b"A,B\n3,4\n")
    assert bridge.has_encryption_password is False

    # Reload encrypted then import_csv(path, sheet=None) clears _encryption_password
    bridge.load_xlsx(enc_path, password="FileSecret!1")
    assert bridge.has_encryption_password is True
    csv_path = tmp_path / "plain.csv"
    csv_path.write_text("X,Y\n5,6\n", encoding="utf-8")
    bridge.import_csv(csv_path)
    assert bridge.has_encryption_password is False

