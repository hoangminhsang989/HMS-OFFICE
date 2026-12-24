"""Phase 9D UX, navigation, sheet-tab, hyperlink, zoom, and lifecycle parity tests."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import QPoint, QPointF, Qt
from PySide6.QtGui import QKeyEvent, QMouseEvent, QWheelEvent
from PySide6.QtWidgets import QApplication

from hms_excel_core import MAX_COLS, MAX_ROWS

from hms_excel.app import ExcelMainWindow
from hms_excel.ui.status_bar import ZoomDialog


def _send_key(
    target,
    key: int,
    modifiers: Qt.KeyboardModifier = Qt.KeyboardModifier.NoModifier,
    text: str = "",
) -> None:
    ev = QKeyEvent(QKeyEvent.Type.KeyPress, key, modifiers, text)
    QApplication.sendEvent(target, ev)


def _send_wheel(target, delta_y: int, modifiers: Qt.KeyboardModifier) -> None:
    pos = QPointF(200.0, 150.0)
    ev = QWheelEvent(
        pos,
        pos,
        QPoint(0, 0),
        QPoint(0, delta_y),
        Qt.MouseButton.NoButton,
        modifiers,
        Qt.ScrollPhase.NoScrollPhase,
        False,
    )
    QApplication.sendEvent(target, ev)


def test_name_box_cross_sheet_defined_name_and_table_navigation(qapp) -> None:
    """Name Box resolves Sheet!Ref, 'Quoted Sheet'!Ref, DefinedNames (scoped/global), and Table names."""
    win = ExcelMainWindow()
    win.resize(1000, 680)
    b = win.bridge
    b.add_sheet("Sales 2025", switch=False)
    b.add_sheet("Sheet3", switch=False)

    b.set_defined_name("TaxRate", "=Sheet3!$C$4")
    b.set_defined_name("LocalKPI", "='Sales 2025'!$B$2:$B$5", scope="Sales 2025")
    b.set_defined_name("LocalKPI", "=Sheet1!$D$3", scope="Sheet1")

    b.set_range_inputs(
        [(0, 4, "Region"), (0, 5, "Qty"), (1, 4, "North"), (1, 5, "12")],
        sheet="Sales 2025",
    )
    b.create_table(0, 4, 3, 5, name="OrdersTbl", sheet="Sales 2025")

    fb = win.formula_bar
    fb.name_box.setText("Sheet3!D5")
    fb._on_name_box_submitted()
    qapp.processEvents()
    assert b.active_sheet() == "Sheet3"
    assert b.active_cell() == (4, 3)

    fb.name_box.setText("'Sales 2025'!A1:B3")
    fb._on_name_box_submitted()
    qapp.processEvents()
    assert b.active_sheet() == "Sales 2025"
    assert b.selection_range() == (0, 0, 2, 1)

    # Scoped LocalKPI on Sales 2025 wins when active on Sales 2025
    fb.name_box.setText("LocalKPI")
    fb._on_name_box_submitted()
    qapp.processEvents()
    assert b.active_sheet() == "Sales 2025"
    assert b.selection_range() == (1, 1, 4, 1)

    # Scoped LocalKPI on Sheet1 wins when active on Sheet1
    b.set_active_sheet("Sheet1")
    fb.name_box.setText("LocalKPI")
    fb._on_name_box_submitted()
    qapp.processEvents()
    assert b.active_sheet() == "Sheet1"
    assert b.active_cell() == (2, 3)

    # Global DefinedName jumps across sheets
    fb.name_box.setText("TaxRate")
    fb._on_name_box_submitted()
    qapp.processEvents()
    assert b.active_sheet() == "Sheet3"
    assert b.active_cell() == (3, 2)

    # Excel Table name resolves to sheet + full table range
    fb.name_box.setText("OrdersTbl")
    fb._on_name_box_submitted()
    qapp.processEvents()
    assert b.active_sheet() == "Sales 2025"
    assert b.selection_range() == (0, 4, 3, 5)
    win.close()


def test_ctrl_wheel_zoom_and_status_bar_zoom_dialog(qapp) -> None:
    """Ctrl+Wheel adjusts zoom +/-10% synced with status bar; clicking zoom label opens ZoomDialog."""
    win = ExcelMainWindow()
    win.resize(960, 640)
    gc = win.grid_canvas

    assert round(gc.zoom(), 2) == 1.0
    _send_wheel(gc, 120, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert round(gc.zoom(), 2) == 1.10
    assert win.status_bar.zoom_percent() == 110
    assert win.status_bar.zoom_label.text() == "110%"

    _send_wheel(gc, -120, Qt.KeyboardModifier.ControlModifier)
    _send_wheel(gc, -120, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert round(gc.zoom(), 2) == 0.90
    assert win.status_bar.zoom_percent() == 90

    win.status_bar.zoom_label.clicked.emit()
    qapp.processEvents()
    dlg = win._zoom_dialog
    assert isinstance(dlg, ZoomDialog) and dlg.isVisible()
    assert dlg.testAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)

    dlg2 = win.open_zoom_dialog()
    qapp.processEvents()
    assert dlg2 is not dlg
    dlg2.custom_spin.setValue(135)
    dlg2.accept()
    qapp.processEvents()
    assert round(gc.zoom(), 2) == 1.35
    assert win.status_bar.zoom_percent() == 135
    assert win.status_bar.zoom_label.text() == "135%"
    win.close()


def test_ctrl_d_ctrl_r_ctrl_space_shift_space_ctrl_drag_and_multi_autofit(qapp) -> None:
    """Ctrl+D, Ctrl+R, Ctrl+Space, Shift+Space, Ctrl-drag col/row headers, and multi-col AutoFit work."""
    win = ExcelMainWindow()
    win.resize(1000, 680)
    win.show()
    qapp.processEvents()
    b = win.bridge
    gc = win.grid_canvas

    b.set_cell_input(0, 0, "10")
    b.set_cell_input(0, 1, "=A1*2")
    b.set_cell_input(0, 2, "SuperLongColumnHeaderA")
    b.set_cell_input(0, 3, "SuperLongColumnHeaderB")

    # Ctrl+D on multi-row selection copies top row down with shifted formulas
    b.set_selection((0, 0), [(0, 0, 2, 1)])
    _send_key(gc, Qt.Key.Key_D, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert b.get_cell_display(1, 0) == "10"
    assert b.get_cell_raw(2, 1) == "=A3*2"

    # Ctrl+D on single cell copies from row above
    b.set_selection((3, 1), [(3, 1, 3, 1)])
    _send_key(gc, Qt.Key.Key_D, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert b.get_cell_raw(3, 1) == "=A4*2"

    # Ctrl+R on multi-col row copies left column right
    b.set_cell_input(5, 0, "7")
    b.set_cell_input(6, 0, "=A6+1")
    b.set_selection((5, 0), [(5, 0, 6, 2)])
    _send_key(gc, Qt.Key.Key_R, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert b.get_cell_display(5, 2) == "7"
    assert b.get_cell_raw(6, 2) == "=C6+1"

    # Ctrl+Space selects entire column; Shift+Space selects entire row
    b.set_selection((2, 1), [(2, 1, 2, 1)])
    _send_key(gc, Qt.Key.Key_Space, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert b.selection_range() == (0, 1, MAX_ROWS - 1, 1)

    b.set_selection((4, 2), [(4, 2, 4, 2)])
    _send_key(gc, Qt.Key.Key_Space, Qt.KeyboardModifier.ShiftModifier)
    qapp.processEvents()
    assert b.selection_range() == (4, 0, 4, MAX_COLS - 1)

    # Ctrl-drag on column headers preserves prior multi-selection range
    rhw = gc._row_header_width()
    chh = gc._col_header_height()
    x_col0 = rhw + gc._col_width_px(0) * 0.5
    x_col2 = rhw + gc._col_width_px(0) + gc._col_width_px(1) + gc._col_width_px(2) * 0.5
    x_col3 = x_col2 + gc._col_width_px(2) * 0.5 + gc._col_width_px(3) * 0.5

    b.set_selection((0, 0), [(0, 0, MAX_ROWS - 1, 0)])
    press_ev = QMouseEvent(
        QMouseEvent.Type.MouseButtonPress,
        QPointF(x_col2, chh * 0.5),
        QPointF(x_col2, chh * 0.5),
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.ControlModifier,
    )
    move_ev = QMouseEvent(
        QMouseEvent.Type.MouseMove,
        QPointF(x_col3, chh * 0.5),
        QPointF(x_col3, chh * 0.5),
        Qt.MouseButton.NoButton,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.ControlModifier,
    )
    rel_ev = QMouseEvent(
        QMouseEvent.Type.MouseButtonRelease,
        QPointF(x_col3, chh * 0.5),
        QPointF(x_col3, chh * 0.5),
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.NoButton,
        Qt.KeyboardModifier.NoModifier,
    )
    QApplication.sendEvent(gc, press_ev)
    QApplication.sendEvent(gc, move_ev)
    QApplication.sendEvent(gc, rel_ev)
    qapp.processEvents()
    ranges = b.selection_ranges()
    assert (0, 0, MAX_ROWS - 1, 0) in ranges
    assert (0, 2, MAX_ROWS - 1, 3) in ranges

    # Ctrl-drag on row headers preserves prior multi-selection range
    y_row2 = chh + gc._row_height_px(0) + gc._row_height_px(1) + gc._row_height_px(2) * 0.5
    y_row3 = y_row2 + gc._row_height_px(2) * 0.5 + gc._row_height_px(3) * 0.5
    b.set_selection((0, 0), [(0, 0, 0, MAX_COLS - 1)])
    r_press = QMouseEvent(
        QMouseEvent.Type.MouseButtonPress,
        QPointF(rhw * 0.5, y_row2),
        QPointF(rhw * 0.5, y_row2),
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.ControlModifier,
    )
    r_move = QMouseEvent(
        QMouseEvent.Type.MouseMove,
        QPointF(rhw * 0.5, y_row3),
        QPointF(rhw * 0.5, y_row3),
        Qt.MouseButton.NoButton,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.ControlModifier,
    )
    r_rel = QMouseEvent(
        QMouseEvent.Type.MouseButtonRelease,
        QPointF(rhw * 0.5, y_row3),
        QPointF(rhw * 0.5, y_row3),
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.NoButton,
        Qt.KeyboardModifier.NoModifier,
    )
    QApplication.sendEvent(gc, r_press)
    QApplication.sendEvent(gc, r_move)
    QApplication.sendEvent(gc, r_rel)
    qapp.processEvents()
    rranges = b.selection_ranges()
    assert (0, 0, 0, MAX_COLS - 1) in rranges
    assert (2, 0, 3, MAX_COLS - 1) in rranges

    # Double-clicking column resize divider inside multi-col selection AutoFits all selected cols
    b.set_col_width(2, 30.0)
    b.set_col_width(3, 30.0)
    b.set_selection((0, 2), [(0, 2, MAX_ROWS - 1, 3)])
    div_x = rhw + gc._col_width_px(0) + gc._col_width_px(1) + gc._col_width_px(2)
    dbl_ev = QMouseEvent(
        QMouseEvent.Type.MouseButtonDblClick,
        QPointF(div_x - 1.0, chh * 0.5),
        QPointF(div_x - 1.0, chh * 0.5),
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
    )
    QApplication.sendEvent(gc, dbl_ev)
    qapp.processEvents()
    assert b.get_col_width(2) > 90.0
    assert b.get_col_width(3) > 90.0
    assert x_col0 > 0
    win.close()


def test_cell_hyperlinks_internal_navigation_and_context_menu(qapp, tmp_path: Path) -> None:
    """Hyperlinks from native .xlsx and =HYPERLINK() activate via Ctrl+Click and context menu."""
    import openpyxl

    xlsx_path = tmp_path / "links.xlsx"
    owb = openpyxl.Workbook()
    ws1 = owb.active
    ws1.title = "Sheet1"
    ws1["A1"] = "Jump"
    ws1["A1"].hyperlink = "#Sheet2!C4"
    owb.create_sheet("Sheet2")
    owb["Sheet2"]["C4"] = "TargetCell"
    owb.save(xlsx_path)

    win = ExcelMainWindow()
    win.resize(960, 620)
    win.show()
    qapp.processEvents()
    win.open_file(xlsx_path)
    b = win.bridge
    gc = win.grid_canvas
    b.set_cell_input(1, 0, '=HYPERLINK("https://example.org/docs", "Docs")')

    assert b.get_cell_hyperlink(0, 0) == "#Sheet2!C4"
    assert b.get_cell_hyperlink(1, 0) == "https://example.org/docs"

    # Context menu includes "Open Hyperlink" only on hyperlink cells
    menu_a1 = gc.build_context_menu_for_hit("cell", 0, 0)
    assert menu_a1 is not None
    assert "Open Hyperlink" in [act.text() for act in menu_a1.actions()]
    menu_a1.close()

    menu_b4 = gc.build_context_menu_for_hit("cell", 3, 1)
    assert menu_b4 is not None
    assert "Open Hyperlink" not in [act.text() for act in menu_b4.actions()]
    menu_b4.close()

    seen: list[str] = []
    gc.hyperlink_activated.connect(seen.append)

    # Ctrl+LeftClick on A1 jumps internally to Sheet2!C4
    cx = gc._row_header_width() + 10.0
    cy = gc._col_header_height() + 5.0
    ctrl_click = QMouseEvent(
        QMouseEvent.Type.MouseButtonPress,
        QPointF(cx, cy),
        QPointF(cx, cy),
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.ControlModifier,
    )
    QApplication.sendEvent(gc, ctrl_click)
    qapp.processEvents()
    assert seen == ["#Sheet2!C4"]
    assert b.active_sheet() == "Sheet2"
    assert b.active_cell() == (3, 2)

    b.set_active_sheet("Sheet1")
    assert gc.open_hyperlink_at(1, 0) == "https://example.org/docs"
    assert seen == ["#Sheet2!C4", "https://example.org/docs"]
    win.close()


def test_sheet_tabs_duplicate_move_tab_color_hide_unhide_and_protect(qapp) -> None:
    """SheetTabBar supports Duplicate, Move Left/Right, Tab Color, Hide/Unhide, and Protect Sheet."""
    win = ExcelMainWindow()
    win.resize(1000, 640)
    b = win.bridge
    tabs = win.sheet_tabs

    b.set_cell_input(0, 0, "Total")
    b.set_cell_input(1, 0, "=10+5")
    b.apply_style_range(0, 0, 0, 0, {"font": {"bold": True}})
    b.merge_cells(2, 0, 2, 1)
    b.set_comment(0, 0, "Check formula")
    b.set_freeze_panes(1, 0)
    assert tabs.set_tab_color(0x4472C4, "Sheet1") is True

    # Tab button stylesheet renders the configured accent color
    btn1 = tabs.tab_button("Sheet1")
    assert btn1 is not None
    assert "#4472C4" in btn1.styleSheet()
    assert not tabs.grab().isNull()

    # Duplicate preserves content, formula, merge, comment, freeze panes, and tab color
    dup = tabs.duplicate_sheet("Sheet1")
    qapp.processEvents()
    assert dup == "Sheet1 (2)"
    assert b.active_sheet() == "Sheet1 (2)"
    assert b.sheet_names() == ["Sheet1", "Sheet1 (2)"]
    assert b.get_cell_raw(1, 0) == "=10+5"
    assert b.get_cell_display(1, 0) == "15"
    assert (2, 0, 2, 1) in b.merged_ranges("Sheet1 (2)")
    assert b.get_cell_comment(0, 0, "Sheet1 (2)") == "Check formula"
    assert b.get_freeze_panes("Sheet1 (2)") == (1, 0)
    assert tabs.tab_color("Sheet1 (2)") == 0x4472C4

    # Move Left / Right updates sheet order
    assert tabs.move_sheet_left("Sheet1 (2)") is True
    assert b.sheet_names() == ["Sheet1 (2)", "Sheet1"]
    assert tabs.move_sheet_right("Sheet1 (2)") is True
    assert b.sheet_names() == ["Sheet1", "Sheet1 (2)"]

    # Hiding the active sheet switches to the nearest remaining visible tab
    assert tabs.hide_sheet("Sheet1 (2)") is True
    qapp.processEvents()
    assert b.active_sheet() == "Sheet1"
    assert tabs.visible_sheet_names() == ["Sheet1"]
    assert tabs.tab_button("Sheet1 (2)") is None
    assert "Sheet1 (2)" in tabs.sheet_names()
    # Last visible sheet cannot be hidden
    assert tabs.hide_sheet("Sheet1") is False

    # Unhide dialog lists hidden sheet and makes it visible + active on accept
    unhide_dlg = tabs.unhide_sheet_dialog()
    assert unhide_dlg is not None
    assert "Sheet1 (2)" in unhide_dlg.comboBoxItems()
    unhide_dlg.setTextValue("Sheet1 (2)")
    unhide_dlg.accept()
    qapp.processEvents()
    assert tabs.visible_sheet_names() == ["Sheet1", "Sheet1 (2)"]
    assert b.active_sheet() == "Sheet1 (2)"

    # Context menu uses WA_DeleteOnClose + full actions + Protect Sheet...
    menu = tabs._show_context_menu("Sheet1", tabs.mapToGlobal(QPoint(10, 10)))
    assert menu.testAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
    labels = [act.text() for act in menu.actions() if act.text()]
    for expected in (
        "Chèn...",
        "Xóa",
        "Đổi tên",
        "Di chuyển hoặc Sao chép...",
        "← Chuyển sang trái",
        "→ Chuyển sang phải",
        "Màu thẻ",
        "Ẩn",
        "Hiện...",
        "Bảo vệ Sheet...",
    ):
        assert expected in labels
    protect_act = next(a for a in menu.actions() if a.text() == "Bảo vệ Sheet...")
    protect_act.trigger()
    qapp.processEvents()
    assert win._protect_sheet_dialog is not None
    assert win._protect_sheet_dialog.isVisible()
    assert tabs._context_menu is None
    win.close()


def test_unsaved_changes_prompt_and_dialog_lifecycle_hygiene(qapp, tmp_path: Path) -> None:
    """Unsaved changes prompt gates close/new/open; remaining dialogs use stale close + WA_DeleteOnClose."""
    win = ExcelMainWindow()
    win.resize(900, 600)
    win.show()
    qapp.processEvents()

    # Cancel prevents close & new_workbook when dirty
    win.bridge.set_cell_input(0, 0, "Unsaved")
    prompts: list[str] = []
    win.set_unsaved_prompt_handler(lambda action: (prompts.append(action), "cancel")[1])
    assert win.close() is False
    assert win.isVisible() is True
    win.new_workbook()
    assert win.bridge.get_cell_display(0, 0) == "Unsaved"
    assert len(prompts) == 2

    # Save choice persists existing path-backed workbook and closes cleanly
    save_path = tmp_path / "dirty_guard.xlsx"
    win.save_file(save_path)
    win.bridge.set_cell_input(0, 0, "UpdatedValue")
    assert win.bridge.is_dirty is True
    win.set_unsaved_prompt_handler(lambda _action: "save")
    assert win.close() is True
    assert win.bridge.is_dirty is False

    # Re-open in fresh window and verify value persisted
    win2 = ExcelMainWindow()
    win2.open_file(save_path)
    assert win2.bridge.get_cell_display(0, 0) == "UpdatedValue"

    # Dialog lifecycle hygiene on PageSetup, PrintPreview, ProtectSheet/Workbook, Encrypt, AllowEditRanges
    for opener, attr in (
        (win2.open_page_setup_dialog, "_page_setup_dialog"),
        (win2.open_print_preview_dialog, "_print_preview_dialog"),
        (win2.open_protect_sheet_dialog, "_protect_sheet_dialog"),
        (win2.open_protect_workbook_dialog, "_protect_workbook_dialog"),
        (win2.open_encrypt_workbook_dialog, "_encrypt_workbook_dialog"),
        (win2.open_allow_edit_ranges_dialog, "_allow_edit_ranges_dialog"),
        (win2.open_zoom_dialog, "_zoom_dialog"),
    ):
        opener()
        qapp.processEvents()
        first = getattr(win2, attr)
        assert first is not None and first.isVisible()
        assert first.testAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
        opener()
        qapp.processEvents()
        second = getattr(win2, attr)
        assert second is not None and second is not first
        second.close()
        qapp.processEvents()

    # Older one-shot dialogs clean up stale instances; non-post-inspected ones delete on close
    for opener, attr in (
        (win2.open_sort_dialog, "_sort_dialog"),
        (win2.open_chart_dialog, "_chart_dialog"),
        (win2.open_create_table_dialog, "_create_table_dialog"),
    ):
        opener()
        qapp.processEvents()
        first = getattr(win2, attr)
        assert first is not None and first.isVisible()
        assert first.testAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
        opener()
        qapp.processEvents()
        second = getattr(win2, attr)
        assert second is not None and second is not first
        second.close()
        qapp.processEvents()

    for opener, attr in (
        (win2.open_format_cells_dialog, "_format_dialog"),
        (win2.open_evaluate_formula_dialog, "_eval_formula_dialog"),
    ):
        first = opener()
        qapp.processEvents()
        assert getattr(win2, attr) is first and first.isVisible()
        second = opener()
        qapp.processEvents()
        assert getattr(win2, attr) is second and second is not first
        second.close()
        qapp.processEvents()

    win2.close()


def test_phase9d_review_regressions(qapp, tmp_path: Path) -> None:
    """Verify all Phase 9D review fixes: presets, hash-bang URLs, merged Ctrl+Click, Shift+Arrow, union refs, duplicate_sheet undo/spills/axes/protection."""
    import openpyxl

    # 1. Union refs in Name Box
    win = ExcelMainWindow()
    win.resize(1000, 680)
    win.show()
    qapp.processEvents()
    b = win.bridge
    gc = win.grid_canvas
    fb = win.formula_bar
    b.add_sheet("OtherSheet", switch=False)
    b.set_defined_name("MultiArea", "=OtherSheet!$A$1:$B$2,OtherSheet!$D$4")

    fb.name_box.setText("Sheet1!A1:B2,Sheet1!D4")
    fb._on_name_box_submitted()
    qapp.processEvents()
    assert b.selection_ranges() == [(0, 0, 1, 1), (3, 3, 3, 3)]

    fb.name_box.setText("MultiArea")
    fb._on_name_box_submitted()
    qapp.processEvents()
    assert b.active_sheet() == "OtherSheet"
    assert b.selection_ranges() == [(0, 0, 1, 1), (3, 3, 3, 3)]

    # 2. ZoomDialog preset radio stays checked (no Custom snap-back)
    dlg = win.open_zoom_dialog()
    qapp.processEvents()
    dlg._radios[200].setChecked(True)
    qapp.processEvents()
    assert dlg._radios[200].isChecked() is True
    assert dlg._radios[None].isChecked() is False
    assert dlg.selected_percent() == 200
    dlg.accept()
    qapp.processEvents()
    assert win.status_bar.zoom_percent() == 200

    # 3. Ctrl+Space then Shift+Right; Shift+Space then Shift+Down extend rather than collapsing
    b.set_active_sheet("Sheet1")
    b.set_selection((2, 1), [(2, 1, 2, 1)])
    _send_key(gc, Qt.Key.Key_Space, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    _send_key(
        gc,
        Qt.Key.Key_Right,
        Qt.KeyboardModifier.ShiftModifier,
    )
    qapp.processEvents()
    assert b.selection_range() == (0, 1, MAX_ROWS - 1, 2)

    b.set_selection((4, 2), [(4, 2, 4, 2)])
    _send_key(gc, Qt.Key.Key_Space, Qt.KeyboardModifier.ShiftModifier)
    qapp.processEvents()
    _send_key(
        gc,
        Qt.Key.Key_Down,
        Qt.KeyboardModifier.ShiftModifier,
    )
    qapp.processEvents()
    assert b.selection_range() == (4, 0, 5, MAX_COLS - 1)

    # 4. External URLs containing '!' are NOT classified as internal links; merged non-anchor Ctrl+Click works
    xlsx_path = tmp_path / "merged_hashbang_links.xlsx"
    owb = openpyxl.Workbook()
    ws = owb.active
    ws.title = "Sheet1"
    ws["A1"] = "MergedJump"
    ws["A1"].hyperlink = "#Sheet2!C4"
    ws.merge_cells("A1:B1")
    owb.create_sheet("Sheet2")
    owb.save(xlsx_path)

    win.open_file(xlsx_path)
    b = win.bridge
    b.set_cell_input(2, 0, '=HYPERLINK("https://example.com/#!/docs", "HashBang")')
    seen_links: list[str] = []
    gc.hyperlink_activated.connect(seen_links.append)

    win.status_bar.set_notice("")
    gc.open_hyperlink_at(2, 0)
    assert seen_links[-1] == "https://example.com/#!/docs"
    assert "Invalid link target" not in win.status_bar.notice_text()

    # Ctrl+Click on non-anchor merged cell B1 triggers A1's hyperlink
    rhw = gc._row_header_width()
    chh = gc._col_header_height()
    bx = rhw + gc._col_width_px(0) + gc._col_width_px(1) * 0.5
    by = chh + gc._row_height_px(0) * 0.5
    ctrl_click_b1 = QMouseEvent(
        QMouseEvent.Type.MouseButtonPress,
        QPointF(bx, by),
        QPointF(bx, by),
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.ControlModifier,
    )
    QApplication.sendEvent(gc, ctrl_click_b1)
    qapp.processEvents()
    assert seen_links[-1] == "#Sheet2!C4"
    assert b.active_sheet() == "Sheet2"
    assert b.active_cell() == (3, 2)

    # 5. duplicate_sheet handles spill formulas, out-of-used axes/styles, undo/redo, and protection
    dup_path = tmp_path / "dup_clean.xlsx"
    win.new_workbook()
    b = win.bridge
    b.add_sheet("TailSheet", switch=False)
    b.set_active_sheet("Sheet1")
    b.set_cell_input(0, 0, "=SEQUENCE(3)")
    b.apply_style_range(0, 4, MAX_ROWS - 1, 4, {"fill": {"pattern": "solid", "fg_rgb": 0xFFE699}})
    b.set_col_width(5, 140.0)
    b.set_col_hidden(5, True)
    b.set_row_height(15, 48.0)
    b.set_row_hidden(15, True)
    b.set_tab_color(0xC00000, sheet="Sheet1")
    win.save_file(dup_path)
    assert b.is_dirty is False

    clone = b.duplicate_sheet("Sheet1")
    assert clone == "Sheet1 (2)"
    assert b.sheet_names() == ["Sheet1", "Sheet1 (2)", "TailSheet"]
    assert [b.get_cell_display(r, 0, sheet=clone) for r in range(3)] == ["1", "2", "3"]
    assert b.get_cell_style(10, 4, sheet=clone)["fill"]["fg_rgb"] == 0xFFE699
    assert b.get_col_width(5, sheet=clone) == 140.0
    assert b.is_col_hidden(5, sheet=clone) is True
    assert b.get_row_height(15, sheet=clone) == 48.0
    assert b.is_row_hidden(15, sheet=clone) is True
    assert b.get_tab_color(clone) == 0xC00000

    # Undo removes clone and restores clean state; Redo restores clone at index 1 with full fidelity
    assert b.undo() is True
    assert b.sheet_names() == ["Sheet1", "TailSheet"]
    assert b.is_dirty is False
    assert b.redo() is True
    assert b.sheet_names() == ["Sheet1", "Sheet1 (2)", "TailSheet"]
    assert b.get_cell_display(2, 0, sheet=clone) == "3"
    assert b.get_tab_color(clone) == 0xC00000
    assert b.is_col_hidden(5, sheet=clone) is True
    assert b.is_row_hidden(15, sheet=clone) is True

    # Cloning a protected sheet preserves sheet protection flags, allowed edit ranges,
    # tab color, index placement, and hidden rows/cols across undo AND redo (including large hidden band)
    b.set_rows_hidden_range(100, 300, True, sheet="Sheet1")
    b.set_protected_ranges([{"title": "Editable", "sqref": "A1:B3"}], sheet="Sheet1")
    b.protect_sheet(sheet="Sheet1", allow_sort=True)
    prot_clone = b.duplicate_sheet("Sheet1")
    assert b.get_protection_status(prot_clone)["sheet_protected"] is True
    assert b.get_protection_status(prot_clone)["sheet_protection"]["allow_sort"] is True
    assert [pr["title"] for pr in b.get_protected_ranges(prot_clone)] == ["Editable"]
    assert b.get_tab_color(prot_clone) == 0xC00000
    assert b.is_col_hidden(5, sheet=prot_clone) is True
    assert b.is_row_hidden(15, sheet=prot_clone) is True
    assert b.is_row_hidden(250, sheet=prot_clone) is True

    assert b.undo() is True
    assert prot_clone not in b.sheet_names()
    assert b.redo() is True
    assert b.sheet_names()[1] == prot_clone
    assert b.get_protection_status(prot_clone)["sheet_protected"] is True
    assert [pr["title"] for pr in b.get_protected_ranges(prot_clone)] == ["Editable"]
    assert b.get_tab_color(prot_clone) == 0xC00000
    assert b.is_col_hidden(5, sheet=prot_clone) is True
    assert b.is_row_hidden(15, sheet=prot_clone) is True
    assert b.is_row_hidden(250, sheet=prot_clone) is True

    # Backstage CSV import dialog path checks unsaved prompt before replacing workbook
    win._bypass_unsaved_prompt = False
    b.set_cell_input(0, 0, "KeepMe", sheet="Sheet1")
    csv_prompts: list[str] = []
    win.set_unsaved_prompt_handler(lambda action: (csv_prompts.append(action), "cancel")[1])
    from PySide6.QtWidgets import QFileDialog
    orig_get_open = QFileDialog.getOpenFileName
    try:
        QFileDialog.getOpenFileName = staticmethod(lambda *_a, **_kw: (str(tmp_path / "dummy.csv"), "CSV"))  # type: ignore[method-assign]
        win._open_csv_file_dialog()
    finally:
        QFileDialog.getOpenFileName = orig_get_open  # type: ignore[method-assign]
    assert len(csv_prompts) == 1
    assert win.csv_import_dialog() is None
    win.close()

