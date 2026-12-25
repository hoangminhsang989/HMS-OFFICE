"""Regression tests for Round 2 UI/Theme parity, subviews, and ghost-tab cleanup across HMS-ESUITE."""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication, QToolButton

from hms_office.axess.app import AxessMainWindow
from hms_office.hub.app import HubMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def _app() -> QApplication:
    return QApplication.instance() or QApplication([])


def test_ribbon_rebuild_tabs_leaves_no_ghost_buttons_or_dark_overlap() -> None:
    app = _app()
    win = HubMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.resize(1280, 820)
    win.show()
    for lang in ("vi", "en", "ko", "vi"):
        win.apply_language(lang)
    win.apply_office_theme("dark")
    app.processEvents()

    # Only live tab buttons + file_btn + collapse_btn should exist inside tab_bar
    tool_btns = [b for b in win.ribbon.tab_bar.findChildren(QToolButton) if b.parent() is win.ribbon.tab_bar]
    assert len(tool_btns) == 1 + len(win.ribbon._tab_buttons) + 1
    assert "color: #A3ACB9" in win.styleSheet() or "QWidget#SuiteStatusBar QLabel" in win.styleSheet()
    assert "#1E2024" in win._hub_scroll.styleSheet()
    win.close()


def test_edata_design_view_add_column_html_report_and_themes(tmp_path) -> None:
    app = _app()
    win = AxessMainWindow(db_path=tmp_path / "r2.hdb")
    win._cur_table = "KhachHang"
    win._on_command("ax.design")
    assert win.work_stack.currentIndex() == 5
    before_cols = [c["name"] for c in win.db.table_columns("KhachHang")]
    win.des_name_in.setText("DiaChiMoi")
    win.des_type_combo.setCurrentText("TEXT")
    win._on_add_design_column()
    after_cols = [c["name"] for c in win.db.table_columns("KhachHang")]
    assert "DiaChiMoi" in after_cols and len(after_cols) == len(before_cols) + 1

    win._on_command("ax.report")
    assert win.work_stack.currentIndex() == 4
    html_src = win.report_view.toHtml()
    assert "<table" in html_src.lower()
    win.apply_office_theme("dark")
    app.processEvents()
    assert win._palette.is_dark
    win.apply_office_theme("white")
    app.processEvents()
    win.close()


def test_eshow_two_col_inspector_sync_and_dark_surround() -> None:
    app = _app()
    win = PPointMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.show()
    # Select slide first element and confirm ribbon combos & inspector sync
    el = win._cur_slide()["elements"][0]
    win._on_el_selected(el)
    assert int(win.ribbon_size_combo.currentText()) == int(round(float(el["font_size_pt"])))
    win.prop_bold_btn.setChecked(False)
    assert el["bold"] is False
    win.prop_trans_combo.setCurrentIndex(1)
    assert win._cur_slide()["transition"] == "fade"

    # Cycle layouts until two_col appears
    layouts_seen = set()
    for _ in range(4):
        win._on_command("ppt.cycle_layout")
        layouts_seen.add(len(win._cur_slide()["elements"]))
    assert 3 in layouts_seen  # two_col adds title + left col + right col

    win.apply_office_theme("dark")
    app.processEvents()
    assert win.canvas.surround_bg.name().lower() == win._palette.canvas_bg.lower()
    win.close()


def test_edoc_eprint_email_enote_round2_parity() -> None:
    app = _app()

    # HMS-EDOC: zoom updates rulers & cursor page tracker works
    w = WerdMainWindow()
    w.editor.setPlainText("\n".join(f"Line {i}" for i in range(80)))
    cur = w.editor.textCursor()
    cur.movePosition(cur.MoveOperation.End)
    w.editor.setTextCursor(cur)
    assert w.count_pages() == 2
    assert "2/2" in w.status_metrics.text()
    w.on_zoom_changed(125)
    assert w.paper_frame.width() > 900
    w.apply_office_theme("dark")
    w.close()

    # HMS-EPRINT: geometry spinboxes, Bold & dark canvas surround
    p = PubliMainWindow()
    p._on_command("pub.add_text")
    fr = p._cur_page()["frames"][0]
    p._on_frame_selected(fr)
    p.frame_x.setValue(42.5)
    p.frame_bold.setChecked(True)
    assert fr["x_mm"] == 42.5 and fr["bold"] is True
    p.apply_office_theme("dark")
    assert p.canvas._surround_col.name().lower() == p._palette.canvas_bg.lower()
    p.close()

    # HMS-EMAIL & HMS-ENOTE: dark theme styles apply cleanly without light overrides
    ol = OutlokMainWindow()
    ol.apply_office_theme("dark")
    assert "#202124" in ol._module_rail.styleSheet()
    ol.close()

    no = ONoteMainWindow()
    no.apply_office_theme("dark")
    assert no.canvas._is_dark is True
    app.processEvents()
    no.close()
