"""UI chrome, Ribbon text/width DirectWrite parity, Backstage Print layout, header contrast, and Format Cells tests."""

from __future__ import annotations

import os
from pathlib import Path
import subprocess
import sys

from PySide6.QtCore import QPoint, Qt
from PySide6.QtGui import QColor
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QScrollArea, QWidget
import pytest

from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.dialogs.format_cells import FormatCellsDialog
from hms_excel.ui.dialogs.print_preview_dialog import PrintPreviewWidget
from hms_excel.ui.theme import get_palette
from hms_excel.ui.window_chrome import make_caption_icon

REPO_ROOT = Path(__file__).resolve().parents[2]


@pytest.fixture()
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication(["hms-ecell-chrome-test"])
    yield app


def _make_win() -> ExcelMainWindow:
    win = ExcelMainWindow()
    win._bypass_unsaved_prompt = True
    return win


def _select_category(dlg: FormatCellsDialog, name: str) -> None:
    items = dlg.category_list.findItems(name, Qt.MatchFlag.MatchExactly)
    assert items, f"Missing FormatCells category: {name}"
    dlg.category_list.setCurrentItem(items[0])


def test_frameless_titlebar_and_caption_buttons_parity(qapp) -> None:
    win = _make_win()
    try:
        assert bool(win.windowFlags() & Qt.WindowType.FramelessWindowHint)
        assert hasattr(win.ribbon, "caption_buttons")
        assert hasattr(win.backstage, "caption_buttons")
        assert hasattr(win.ribbon, "_title_drag_ctrl")
        assert hasattr(win.backstage, "_caption_drag_ctrl")

        win.setWindowTitle("Budget.xlsx - HMS-ECELL")
        assert win.ribbon.title_label.text() == "Budget.xlsx - HMS-ECELL"

        win.resize(1280, 760)
        win.show()
        qapp.processEvents()
        assert win.contentsMargins().left() == 1
        assert win.ribbon.caption_buttons._maximized is False
        assert win.backstage.caption_buttons._maximized is False

        win._toggle_maximize_restore()
        qapp.processEvents()
        assert win.isMaximized()
        assert win.contentsMargins().left() == 0
        assert win.ribbon.caption_buttons._maximized is True
        assert win.backstage.caption_buttons._maximized is True

        win._toggle_maximize_restore()
        qapp.processEvents()
        assert not win.isMaximized()
        assert win.contentsMargins().left() == 1
        assert win.ribbon.caption_buttons._maximized is False
        assert win.backstage.caption_buttons._maximized is False

        for kind in ("min", "max", "restore", "close"):
            icon = make_caption_icon(kind, "#FFFFFF", size=12)
            assert not icon.pixmap(12, 12).isNull()
            assert not icon.pixmap(24, 24).isNull()
    finally:
        win.close()


def test_backstage_print_layout_and_preview_navigation(qapp) -> None:
    standalone_bridge = WorkbookBridge()
    standalone_ppw = PrintPreviewWidget(standalone_bridge, embedded_backstage=False)
    try:
        assert not standalone_ppw.page_setup_btn.isHidden()
        assert not standalone_ppw.export_pdf_btn.isHidden()
        assert not standalone_ppw.print_btn.isHidden()
    finally:
        standalone_ppw.close()

    win = _make_win()
    try:
        win.bridge.set_cell_input(0, 0, "Quarter")
        win.bridge.set_cell_input(0, 1, 2026)
        win.open_backstage("Print")
        win.resize(1200, 760)
        win.show()
        qapp.processEvents()

        ppw = win.backstage.print_preview_widget
        assert ppw.page_setup_btn.isHidden()
        assert ppw.export_pdf_btn.isHidden()
        assert ppw.print_btn.isHidden()

        nav_bar = ppw.findChild(QWidget, "preview_nav_bar")
        assert nav_bar is not None
        assert nav_bar.y() > ppw.scroll_area.y()
        assert ppw.first_btn.text() == "|<"
        assert ppw.last_btn.text() == ">|"
        assert ppw.first_btn.width() >= 34
        assert ppw.last_btn.width() >= 34

        sc = win.backstage.findChild(QScrollArea, "backstage_print_scroll")
        assert sc is not None
        sp = sc.widget()
        assert sp is not None
        if qapp.platformName() != "offscreen":
            for width, height in ((1200, 760), (1366, 768)):
                win.resize(width, height)
                qapp.processEvents()
                assert sc.viewport().width() >= sp.minimumSizeHint().width()
                assert sp.width() <= sc.viewport().width()
                for child in (
                    win.backstage.print_export_pdf_btn,
                    win.backstage.printer_combo,
                    win.backstage.print_from_spin,
                    win.backstage.print_to_spin,
                    win.backstage.print_paper_combo,
                ):
                    top_right = child.mapTo(sp, child.rect().topRight())
                    assert top_right.x() <= sp.width(), (width, child, top_right.x(), sp.width())
    finally:
        win.close()

    if qapp.platformName() == "offscreen":
        probe_code = "\n".join(
            [
                "from PySide6.QtWidgets import QApplication, QScrollArea",
                "from hms_excel.app import ExcelMainWindow",
                "app = QApplication([])",
                "assert app.platformName() != 'offscreen', app.platformName()",
                "w = ExcelMainWindow()",
                "w._bypass_unsaved_prompt = True",
                "w.bridge.set_cell_input(0, 0, 'Quarter')",
                "w.open_backstage('Print')",
                "w.show()",
                "sc = w.backstage.findChild(QScrollArea, 'backstage_print_scroll')",
                "sp = sc.widget()",
                "for width, height in ((1200, 760), (1366, 768)):",
                "    w.resize(width, height)",
                "    app.processEvents()",
                "    assert sc.viewport().width() >= sp.minimumSizeHint().width(), (width, sc.viewport().width(), sp.minimumSizeHint().width())",
                "    assert sp.width() <= sc.viewport().width(), (width, sp.width(), sc.viewport().width())",
                "w.close()",
            ]
        )
        env = {k: v for k, v in os.environ.items() if k != "QT_QPA_PLATFORM"}
        env["PYTHONPATH"] = str(REPO_ROOT)
        proc = subprocess.run(
            [sys.executable, "-c", probe_code],
            cwd=str(REPO_ROOT),
            env=env,
            capture_output=True,
            text=True,
            timeout=45,
        )
        assert proc.returncode == 0, proc.stderr or proc.stdout


def test_ribbon_directwrite_widths_and_unclipped_commands() -> None:
    probe_code = "\n".join(
        [
            "from PySide6.QtWidgets import QApplication",
            "from hms_excel.app import ExcelMainWindow",
            "app = QApplication([])",
            "assert app.platformName() != 'offscreen', app.platformName()",
            "w = ExcelMainWindow()",
            "w._bypass_unsaved_prompt = True",
            "w.resize(1200, 760)",
            "w.show()",
            "app.processEvents()",
            "[w.ribbon._ensure_tab_built(i) for i in range(w.ribbon._stack.count())]",
            "tabs = [b.text() for b in w.ribbon._tab_buttons]",
            "for th in ('colorful', 'white', 'dark'):",
            "    w.set_office_theme(th, persist=False)",
            "    for t in tabs:",
            "        w.ribbon.select_tab(t)",
            "        app.processEvents()",
            "        rw = w.ribbon.minimumSizeHint().width()",
            "        dw = w.ribbon._stack.currentWidget().minimumSizeHint().width()",
            "        assert rw <= 1200 and dw <= 1200, f'{th}/{t}: {rw}, {dw}'",
            "assert w.minimumSizeHint().height() <= 760, w.minimumSizeHint()",
            "ttc = w.ribbon._command_buttons.raw_get('data.text_to_columns')",
            "assert ttc is not None",
            "w.ribbon.select_tab('Data')",
            "app.processEvents()",
            "ttc_max_w = max(ttc.fontMetrics().horizontalAdvance(p) for p in ttc.text().split('\\n'))",
            "assert ttc.width() >= ttc_max_w + 8, (ttc.width(), ttc_max_w)",
            "for cid, btn in w.ribbon._command_buttons.items():",
            "    if btn.property('ribbon_stacked'):",
            "        assert '\\n' not in btn.text(), (cid, btn.text())",
            "        assert btn.height() >= btn.fontMetrics().height() + 2, (cid, btn.height(), btn.fontMetrics().height())",
            "w.ribbon.select_tab('Review')",
            "app.processEvents()",
            "ps_btn = w.ribbon._command_buttons.raw_get('review.protect_sheet')",
            "assert ps_btn is not None and ps_btn.text() == 'Bảo vệ Sheet'",
            "w.bridge.protect_sheet()",
            "w.ribbon.sync_page_and_protection_state()",
            "app.processEvents()",
            "assert ps_btn.text() == 'Bỏ BV Sheet', repr(ps_btn.text())",
            "assert '\\n' not in ps_btn.text()",
            "assert ps_btn.width() >= ps_btn.fontMetrics().horizontalAdvance('Bỏ BV Sheet') + 16",
            "w.bridge.unprotect_sheet()",
            "w.close()",
        ]
    )
    env = {k: v for k, v in os.environ.items() if k not in ("QT_QPA_PLATFORM", "HMS_ESUITE_LANG", "HMS_ECELL_LANG")}
    env["PYTHONPATH"] = str(REPO_ROOT)
    proc = subprocess.run(
        [sys.executable, "-c", probe_code],
        cwd=str(REPO_ROOT),
        env=env,
        capture_output=True,
        text=True,
        timeout=45,
    )
    assert proc.returncode == 0, proc.stderr or proc.stdout


def test_grid_symmetric_active_row_column_header_contrast(qapp) -> None:
    pal = get_palette("colorful")
    assert pal.header_active_bg != pal.header_bg
    win = _make_win()
    try:
        win.resize(1200, 760)
        win.show()
        qapp.processEvents()
        win.grid_canvas._select_cell_or_extend(1, 1, extend=False)  # B2
        qapp.processEvents()

        gc = win.grid_canvas
        img = gc.grab().toImage()
        dpr = gc.devicePixelRatioF()

        col_b_x = int(round((gc._row_header_width() + gc._col_width_px(0) + 4) * dpr))
        col_d_x = int(
            round(
                (
                    gc._row_header_width()
                    + gc._col_width_px(0)
                    + gc._col_width_px(1)
                    + gc._col_width_px(2)
                    + 4
                )
                * dpr
            )
        )
        hdr_y = int(round(4 * dpr))

        row_2_y = int(round((gc._col_header_height() + gc._row_height_px(0) + 4) * dpr))
        row_4_y = int(
            round(
                (
                    gc._col_header_height()
                    + gc._row_height_px(0)
                    + gc._row_height_px(1)
                    + gc._row_height_px(2)
                    + 4
                )
                * dpr
            )
        )
        row_hdr_x = int(round(4 * dpr))

        assert img.pixelColor(col_b_x, hdr_y) == QColor(pal.header_active_bg)
        assert img.pixelColor(col_d_x, hdr_y) == QColor(pal.header_bg)
        assert img.pixelColor(row_hdr_x, row_2_y) == QColor(pal.header_active_bg)
        assert img.pixelColor(row_hdr_x, row_4_y) == QColor(pal.header_bg)

        col_accent_y = int(round((gc._col_header_height() - 2) * dpr))
        row_accent_x = int(round((gc._row_header_width() - 2) * dpr))
        assert img.pixelColor(col_b_x, col_accent_y) == QColor(pal.accent)
        assert img.pixelColor(row_accent_x, row_2_y) == QColor(pal.accent)
    finally:
        win.close()


def test_format_cells_contextual_number_controls(qapp) -> None:
    bridge = WorkbookBridge()
    bridge.set_cell_input(0, 0, 1234.567)
    dlg = FormatCellsDialog(bridge)
    try:
        _select_category(dlg, "General")
        assert dlg.decimal_places_spin.isHidden()
        assert dlg.decimal_places_lbl.isHidden()
        assert dlg.thousands_chk.isHidden()
        assert dlg.currency_combo.isHidden()
        assert dlg.currency_lbl.isHidden()
        assert dlg.neg_format_combo.isHidden()
        assert dlg.neg_format_lbl.isHidden()
        assert dlg.custom_format_edit.isHidden()
        assert dlg.format_preset_list.isHidden()
        assert not dlg.number_hint_lbl.isHidden()
        assert dlg.build_style_patch().get("num_format") is None

        _select_category(dlg, "Text")
        assert dlg.decimal_places_spin.isHidden()
        assert dlg.custom_format_edit.isHidden()
        assert dlg.build_style_patch()["num_format"] == "@"

        _select_category(dlg, "Number")
        assert not dlg.decimal_places_spin.isHidden()
        assert not dlg.thousands_chk.isHidden()
        assert not dlg.neg_format_combo.isHidden()
        assert dlg.currency_combo.isHidden()
        assert dlg.custom_format_edit.isHidden()

        _select_category(dlg, "Currency")
        assert not dlg.decimal_places_spin.isHidden()
        assert not dlg.currency_combo.isHidden()
        assert not dlg.neg_format_combo.isHidden()

        _select_category(dlg, "Accounting")
        assert not dlg.decimal_places_spin.isHidden()
        assert not dlg.currency_combo.isHidden()
        assert dlg.neg_format_combo.isHidden()
        dlg.decimal_places_spin.setValue(0)
        acct_pat = dlg.build_style_patch()["num_format"]
        assert acct_pat is not None and "_(" in acct_pat

        _select_category(dlg, "Percentage")
        dlg.decimal_places_spin.setValue(0)
        assert dlg.build_style_patch()["num_format"] == "0%"
        dlg.decimal_places_spin.setValue(2)
        assert dlg.build_style_patch()["num_format"] == "0.00%"

        _select_category(dlg, "Custom")
        assert not dlg.custom_format_edit.isHidden()
        assert not dlg.format_preset_list.isHidden()
    finally:
        dlg.close()


def test_format_cells_superscript_subscript_gradient_com_and_render_parity(qapp) -> None:
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QFont, QImage, QPainter
    from hms_excel.automation import Application
    from hms_excel.ui.cell_render_helpers import draw_cell_text_with_parity, paint_cell_fill_parity
    from hms_excel.ui.dialogs.format_cells import FormatCellsDialog, _FillEffectsDialog

    bridge = WorkbookBridge()
    bridge.set_cell_input(0, 0, "E=mc2")
    com = Application(bridge)
    rng = com.ActiveSheet.Range("A1")

    # COM Font.Superscript & Font.Subscript mutual exclusion
    rng.Font.Superscript = True
    assert rng.Font.Superscript is True
    assert rng.Font.Subscript is False
    assert bridge.get_cell_style(0, 0)["font"]["vert_align"] == "superscript"

    rng.Font.Subscript = True
    assert rng.Font.Subscript is True
    assert rng.Font.Superscript is False
    assert bridge.get_cell_style(0, 0)["font"]["vert_align"] == "subscript"

    # FormatCellsDialog loads subscript, enforces mutex, and emits Fill Effects gradient patch
    dlg = FormatCellsDialog(bridge, parent=None)
    try:
        assert dlg.subscript_chk.isChecked() is True
        assert dlg.superscript_chk.isChecked() is False

        dlg.superscript_chk.setChecked(True)
        assert dlg.subscript_chk.isChecked() is False
        assert "<sup>" in dlg.font_preview_label.text()

        dlg.set_font_color(0xFFFFFF)
        assert "#2B2B2B" in dlg.font_preview_label.styleSheet()

        fe = _FillEffectsDialog(
            fg_rgb=0x107C41,
            bg_rgb=0x63BE7B,
            pattern="linear_gradient",
            degree=45,
            parent=dlg,
        )
        try:
            assert fe.sample_frame._fill_spec["pattern"] == "linear_gradient"
            fe._on_style_toggled(True, "rectangular_gradient", 0)
            assert fe.result_fill() == {
                "pattern": "rectangular_gradient",
                "fg_rgb": 0x107C41,
                "bg_rgb": 0x63BE7B,
                "gradient_degree": 0,
            }
        finally:
            fe.close()

        idx_lin = dlg.fill_pattern_combo.findData("linear_gradient")
        dlg.fill_pattern_combo.setCurrentIndex(idx_lin)
        deg_idx = dlg.gradient_dir_combo.findData(45)
        dlg.gradient_dir_combo.setCurrentIndex(deg_idx)
        dlg.set_fill_color(0x107C41)
        patch = dlg.build_style_patch()
        assert patch["font"]["vert_align"] == "superscript"
        assert patch["fill"]["pattern"] == "linear_gradient"
        assert patch["fill"]["gradient_degree"] == 45
        bridge.apply_style_range(0, 0, 0, 0, patch)
    finally:
        dlg.close()

    # Parity render verification: gradient paints & superscript renders at distinct baseline from normal
    def _render_y_centroid(vert_align: str) -> float:
        img = QImage(120, 48, QImage.Format.Format_ARGB32)
        img.fill(Qt.GlobalColor.white)
        p = QPainter(img)
        st = {
            "font": {"name": "Calibri", "size": 12.0, "vert_align": vert_align},
            "alignment": {"horizontal": "center", "vertical": "center"},
        }
        draw_cell_text_with_parity(
            p,
            QRectF(0, 0, 120, 48),
            QRectF(0, 0, 120, 48),
            "8",
            st,
            0x000000,
            "text",
            QFont("Calibri", 12),
            1.0,
        )
        p.end()
        ys = [
            y
            for y in range(48)
            for x in range(120)
            if img.pixelColor(x, y).red() < 200
        ]
        assert ys
        return sum(ys) / len(ys)

    sup_y = _render_y_centroid("superscript")
    norm_y = _render_y_centroid("none")
    sub_y = _render_y_centroid("subscript")
    assert sup_y < norm_y < sub_y, (sup_y, norm_y, sub_y)

    grad_img = QImage(100, 40, QImage.Format.Format_ARGB32)
    grad_img.fill(Qt.GlobalColor.white)
    gp = QPainter(grad_img)
    assert paint_cell_fill_parity(
        gp,
        QRectF(0, 0, 100, 40),
        {"pattern": "linear_gradient", "fg_rgb": 0x107C41, "bg_rgb": 0xFFFFFF, "gradient_degree": 0},
    )
    gp.end()
    assert grad_img.pixelColor(5, 20).red() < grad_img.pixelColor(95, 20).red()


def test_insert_shapes_gallery_memory_and_new_presets_parity(qapp) -> None:
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QImage, QPainter
    from PySide6.QtWidgets import QLabel, QToolButton
    from hms_excel.ui.cell_render_helpers import paint_shape_or_textbox_parity
    from hms_excel.ui.dialogs.drawing_tools import SHAPE_PRESET_CHOICES

    assert len(SHAPE_PRESET_CHOICES) == 16
    win = _make_win()
    try:
        win.resize(1200, 760)
        win.ribbon.select_tab("Insert")
        qapp.processEvents()

        shapes_btn = win.ribbon.command_button("insert.shapes")
        assert shapes_btn is not None and shapes_btn.menu() is not None
        menu = shapes_btn.menu()
        menu.aboutToShow.emit()
        qapp.processEvents()

        titles = [lbl.text() for lbl in menu.findChildren(QLabel)]
        for cat in ("Lines & Rectangles", "Basic Shapes", "Block Arrows", "Stars & Callouts"):
            assert cat in titles, titles

        star_btn = next(
            b for b in menu.findChildren(QToolButton) if "5-Point Star" in b.toolTip()
        )
        star_btn.click()
        qapp.processEvents()
        assert win._last_shape_preset == "star5"
        # The shape is drawn with the mouse; a click alone gives it one inch
        assert win.grid_canvas.object_drag.pending == "star5"
        win.show()
        qapp.processEvents()
        spot = QPoint(400, 300)
        QTest.mouseClick(win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, spot)
        drawings = win.bridge.list_drawings()
        assert len(drawings) == 1
        assert drawings[0]["preset"] == "star5"

        # Clicking Insert -> Shapes again reuses the remembered last preset
        win.execute_command("insert.shapes")
        qapp.processEvents()
        assert len(win.bridge.list_drawings()) == 2
        assert win.bridge.list_drawings()[-1]["preset"] == "star5"

        # Render check all 6 newly added presets + callout
        for prst in ("leftArrow", "upArrow", "pentagon", "hexagon", "star5", "plus", "callout_rect"):
            img = QImage(64, 64, QImage.Format.Format_ARGB32)
            img.fill(Qt.GlobalColor.white)
            p = QPainter(img)
            paint_shape_or_textbox_parity(
                p,
                {
                    "kind": "shape",
                    "preset": prst,
                    "style": {"fill_rgb": 0x4472C4, "stroke_rgb": 0x1F3864, "stroke_width_pt": 1.5},
                },
                QRectF(4, 4, 56, 56),
            )
            p.end()
            non_white = sum(
                1
                for y in range(64)
                for x in range(64)
                if img.pixelColor(x, y).red() < 245
            )
            assert non_white > 40, prst
    finally:
        win.close()


def test_home_cells_format_editing_fill_and_series_parity(qapp) -> None:
    from hms_excel.ui.dialogs.data_tools_dialogs import FillSeriesDialog

    win = _make_win()
    try:
        win.resize(1200, 760)
        qapp.processEvents()

        for cid in ("home.insert_cell", "home.delete_cell", "home.format", "home.fill"):
            btn = win.ribbon.command_button(cid)
            assert btn is not None and btn.menu() is not None

        # Verify Home -> Format menu items & Lock Cell toggle
        fmt_menu = win.ribbon.command_button("home.format").menu()
        fmt_menu.aboutToShow.emit()
        fmt_texts = [a.text() for a in fmt_menu.actions() if not a.isSeparator()]
        assert "Tự chỉnh chiều cao hàng" in fmt_texts
        assert "Tự chỉnh độ rộng cột" in fmt_texts
        assert "Ẩn && Hiện" in fmt_texts
        lock_act = next(a for a in fmt_menu.actions() if a.text() == "Khóa ô")
        assert lock_act.isChecked() is True
        lock_act.trigger()
        assert win.bridge.get_cell_style(0, 0)["protection"]["locked"] is False

        # Fill Up & Fill Left from Home -> Fill menu
        win.bridge.set_cell_input(2, 0, "Seed")
        win.grid_canvas.jump_to_a1("A1:A3")
        fill_menu = win.ribbon.command_button("home.fill").menu()
        fill_menu.aboutToShow.emit()
        next(a for a in fill_menu.actions() if a.text() == "Lên").trigger()
        assert win.bridge.get_cell_value(0, 0) == "Seed"
        assert win.bridge.get_cell_value(1, 0) == "Seed"

        win.bridge.set_cell_input(0, 3, "LeftVal")
        win.grid_canvas.jump_to_a1("B1:D1")
        fill_menu.aboutToShow.emit()
        next(a for a in fill_menu.actions() if a.text() == "Sang trái").trigger()
        assert win.bridge.get_cell_value(0, 1) == "LeftVal"
        assert win.bridge.get_cell_value(0, 2) == "LeftVal"

        # FillSeriesDialog Linear (step=5) & Growth (step=2)
        win.bridge.set_cell_input(4, 0, "10")
        win.grid_canvas.jump_to_a1("A5:A8")
        dlg = FillSeriesDialog(win.bridge, win)
        try:
            dlg.cols_radio.setChecked(True)
            dlg.linear_radio.setChecked(True)
            dlg.step_edit.setText("5")
            dlg._on_apply()
        finally:
            dlg.close()
        assert [win.bridge.get_cell_value(r, 0) for r in range(4, 8)] == [10.0, 15.0, 20.0, 25.0]

        win.bridge.set_cell_input(4, 1, "2")
        win.grid_canvas.jump_to_a1("B5:B8")
        gdlg = FillSeriesDialog(win.bridge, win)
        try:
            gdlg.cols_radio.setChecked(True)
            gdlg.growth_radio.setChecked(True)
            gdlg.step_edit.setText("2")
            gdlg._on_apply()
        finally:
            gdlg.close()
        assert [win.bridge.get_cell_value(r, 1) for r in range(4, 8)] == [2.0, 4.0, 8.0, 16.0]

        win.bridge.set_cell_input(4, 2, "Jan")
        win.grid_canvas.jump_to_a1("C5:F5")
        adlg = FillSeriesDialog(win.bridge, win)
        try:
            adlg.rows_radio.setChecked(True)
            adlg.autofill_radio.setChecked(True)
            adlg._on_apply()
        finally:
            adlg.close()
        assert [win.bridge.get_cell_value(4, c) for c in range(2, 6)] == ["Jan", "Feb", "Mar", "Apr"]
    finally:
        win.close()


def test_backstage_flat_sections_templates_and_options_layout(qapp) -> None:
    from PySide6.QtWidgets import QGroupBox, QListWidget

    win = _make_win()
    try:
        win.resize(1200, 760)
        win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
        win.show()
        qapp.processEvents()

        bs = win.backstage
        for sec in ("Info", "New", "Open", "Save", "Options"):
            win.open_backstage(sec)
            qapp.processEvents()
            assert win.minimumSizeHint().height() <= 760, (sec, win.minimumSizeHint())

        win.open_backstage("Info")
        qapp.processEvents()
        flat_boxes = [
            gb.title()
            for gb in bs.findChildren(QGroupBox)
            if gb.objectName() == "bsFlatSection"
        ]
        for required in (
            "Bảo vệ Sổ tính && Trang tính",
            "Nhà phát triển, Tự động hóa && Tiện ích",
            "Thuộc tính",
            "Tài liệu mở gần đây",
            "Công thức && Tính toán",
            "Tùy chọn Hiển thị && Ngôn ngữ",
        ):
            assert required in flat_boxes, flat_boxes
        assert bs.info_dirty_label.width() >= 260
        assert "Đã lưu" in bs.info_dirty_label.text() or "Đã sửa" in bs.info_dirty_label.text()
        assert bs.info_accessibility_label.text() == "QAccessible UIA Active"

        win.open_backstage("New")
        qapp.processEvents()
        assert bs.templates_list.viewMode() == QListWidget.ViewMode.IconMode

        win.open_backstage("Options")
        qapp.processEvents()
        assert bs.calc_now_btn.width() <= 200, bs.calc_now_btn.width()

        win.set_office_theme("dark", persist=False)
        qapp.processEvents()
        assert "bsActionTile" in bs._stack.styleSheet()
    finally:
        win.close()


def test_checkboxes_flat_print_corner_triangle_and_galleries_parity(qapp) -> None:
    """Verify corner triangle, flat Print backstage + 2x preview, ribbon checkboxes, Scale to Fit live readouts, Function Library, and Cell Styles/CF galleries."""
    from PySide6.QtWidgets import QFrame, QGroupBox, QLabel, QToolButton, QWidgetAction

    import hms_excel.ui.theme as _ui_theme
    from hms_excel.ui.dialogs.insert_function import InsertFunctionDialog

    win = _make_win()
    try:
        win.resize(1200, 760)
        win.show()
        qapp.processEvents()

        # 1. Grid corner triangle contrast across themes
        assert get_palette("colorful").corner_triangle == "#8A8A8A"
        assert get_palette("dark").corner_triangle == "#9A9A9A"
        win.set_office_theme("colorful", persist=False)
        assert _ui_theme.CORNER_TRIANGLE_COLOR == "#8A8A8A"

        # 2. View & Page Layout borderless Excel checkboxes + dark theme refresh
        win.ribbon.select_tab("View")
        qapp.processEvents()
        for cid in ("view.gridlines", "view.formula_bar", "view.headings"):
            btn = win.ribbon.command_button(cid)
            assert btn is not None
            assert btn.property("ribbon_checkbox") is True
            assert not btn.icon().isNull()
        win.set_office_theme("dark", persist=False)
        qapp.processEvents()
        assert _ui_theme.CORNER_TRIANGLE_COLOR == "#9A9A9A"
        win.ribbon.select_tab("Page Layout")
        qapp.processEvents()
        for cid in ("layout.gridlines", "layout.gridlines_print", "layout.headings", "layout.headings_print"):
            btn = win.ribbon.command_button(cid)
            assert btn is not None
            assert btn.property("ribbon_checkbox") is True
            assert not btn.icon().isNull()

        # 3. Page Layout Scale to Fit live readouts
        win._set_page_setup_and_notify({"fit_to_page": True, "fit_to_width": 1, "fit_to_height": 2}, "Fit 1x2")
        qapp.processEvents()
        assert win.ribbon.command_button("layout.scale_width").text() == "Rộng: 1 trang"
        assert win.ribbon.command_button("layout.scale_height").text() == "Cao: 2 trang"
        win._set_page_setup_and_notify(
            {"fit_to_page": False, "fit_to_width": 0, "fit_to_height": 0, "scale": 75},
            "Print scale: 75%",
        )
        qapp.processEvents()
        assert win.ribbon.command_button("layout.scale_pct").text() == "Tỷ lệ: 75%"

        # 4. Flat Backstage Print & >=2x Print Preview
        win.set_office_theme("colorful", persist=False)
        win.bridge.set_cell_input(0, 0, "PrintCheck")
        win.open_backstage("Print")
        qapp.processEvents()
        bs = win.backstage
        flat_titles = [
            gb.title()
            for gb in bs.findChildren(QGroupBox)
            if gb.objectName() == "bsFlatSection"
        ]
        assert "Máy in" in flat_titles and "Thiết lập" in flat_titles, flat_titles
        assert len([f for f in bs.findChildren(QFrame) if f.objectName() == "bsCardPanel"]) >= 2
        preview = bs.findChild(PrintPreviewWidget)
        assert preview is not None
        hi_img = getattr(preview, "_preview_image", None)
        assert hi_img is not None and not hi_img.isNull()
        assert hi_img.devicePixelRatio() >= 2.0
        assert hi_img.width() >= preview.canvas_label.pixmap().width() * 2 - 2
        win.close_backstage()

        # 5. Formulas Function Library categories, More Functions submenu, Calculate Sheet, & InsertFunctionDialog category preselect
        win.ribbon.select_tab("Formulas")
        qapp.processEvents()
        for cid in (
            "formulas.recent",
            "formulas.financial",
            "formulas.logical",
            "formulas.text",
            "formulas.datetime",
            "formulas.lookup",
            "formulas.math",
            "formulas.more",
            "formulas.recalc_sheet",
        ):
            assert win.ribbon.command_button(cid) is not None, cid
        logical_menu = win.ribbon.command_button("formulas.logical").menu()
        assert logical_menu is not None
        logical_menu.aboutToShow.emit()
        assert any(a.text().startswith("IF") for a in logical_menu.actions())
        more_menu = win.ribbon.command_button("formulas.more").menu()
        assert more_menu is not None
        more_menu.aboutToShow.emit()
        assert any(a.menu() is not None for a in more_menu.actions())

        fn_dlg = InsertFunctionDialog(win.spec.worksheet_functions, initial_category="Logical", initial_function="IF")
        try:
            assert fn_dlg.category_combo.currentData() == "Logical"
            cur = fn_dlg.function_list.currentItem()
            assert cur is not None and cur.text().startswith("IF")
        finally:
            fn_dlg.close()

        # 6. Home -> Cell Styles 4-column colored tile gallery + Conditional Formatting swatch icons
        win.ribbon.select_tab("Home")
        qapp.processEvents()
        win.execute_command("style.cell_styles")
        cs_menu = win._cell_styles_menu
        assert cs_menu is not None
        try:
            widget_acts = [a for a in cs_menu.actions() if isinstance(a, QWidgetAction)]
            assert widget_acts
            tile_texts = {b.text() for b in widget_acts[0].defaultWidget().findChildren(QToolButton)}
            for expected in ("Good", "Heading 4", "Input", "Output", "Check Cell", "Accent6"):
                assert expected in tile_texts, expected
            good_act = next(a for a in cs_menu.actions() if a.text() == "Good")
            assert not good_act.isVisible()
        finally:
            cs_menu.close()

        cf_menu = win.ribbon.command_button("home.cond_format").menu()
        assert cf_menu is not None
        cf_menu.aboutToShow.emit()
        for lbl in (
            "Quy tắc tô sáng ô",
            "Thanh dữ liệu",
            "Thang màu (Xanh - Vàng - Đỏ)",
            "Bộ biểu tượng (3 mũi tên)",
        ):
            act = next(a for a in cf_menu.actions() if a.text() == lbl)
            assert not act.icon().isNull(), lbl
    finally:
        win.close()
