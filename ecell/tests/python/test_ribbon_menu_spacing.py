"""Regression checks for Ribbon dropdown menu spacing and localized theme status notices."""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtGui import QFontMetrics
from PySide6.QtWidgets import QApplication

from hms_excel.app import ExcelMainWindow


def _app() -> QApplication:
    return QApplication.instance() or QApplication([])


def test_ecell_editing_menu_buttons_fit_text_and_dropdown_across_themes() -> None:
    app = _app()
    win = ExcelMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.resize(1360, 860)
    win.show()

    for lang in ("vi", "en", "ko"):
        win.apply_language(lang, persist=False)
        for theme_name in ("colorful", "dark", "white"):
            win.set_office_theme(theme_name, persist=False)
            app.processEvents()
            btn = win.ribbon.command_button("home.autosum")
            assert btn is not None
            adv = QFontMetrics(btn.font()).horizontalAdvance(btn.text())
            # Stacked split-menu button must retain enough clearance for icon + arrow indicator
            assert btn.width() >= adv + 42, f"{lang}/{theme_name}: width={btn.width()} adv={adv}"

    # Verify localized theme notice in Vietnamese
    win.apply_language("vi", persist=False)
    win.set_office_theme("dark", persist=False)
    assert "Tối" in win.status_bar.notice_label.text()
    win.set_office_theme("colorful", persist=False)
    win.close()


def test_ecell_tell_me_search_and_execute_across_languages() -> None:
    app = _app()
    win = ExcelMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.resize(1360, 860)
    win.show()
    app.processEvents()

    for lang in ("vi", "en", "ko"):
        win.apply_language(lang, persist=False)
        app.processEvents()
        assert hasattr(win.ribbon, "tell_me_edit")
        assert win.ribbon.tell_me_edit.isVisible()
        assert len(win.ribbon._tell_me_map) >= 40
        win.ribbon.focus_tell_me()
        hits = win.ribbon.search_commands("a")
        assert isinstance(hits, list)

    win.apply_language("en", persist=False)
    app.processEvents()
    hits_en = win.ribbon.search_commands("AutoSum")
    assert any(cid == "home.autosum" for cid, _ in hits_en), hits_en

    # Round 4: Accent-insensitive Vietnamese + English canonical Tell Me search while in Vietnamese UI
    win.apply_language("vi", persist=False)
    app.processEvents()
    hits_en_in_vi = win.ribbon.search_commands("AutoSum")
    assert any(cid == "home.autosum" for cid, _ in hits_en_in_vi), hits_en_in_vi
    hits_no_accent = win.ribbon.search_commands("co dinh")
    assert any(cid == "view.freeze_panes" for cid, _ in hits_no_accent), hits_no_accent
    hits_freeze_en = win.ribbon.search_commands("Freeze")
    assert any(cid == "view.freeze_panes" for cid, _ in hits_freeze_en), hits_freeze_en
    if app.platformName().lower() == "windows":
        assert win.ribbon.minimumSizeHint().width() <= 1200
    win.close()


def test_ribbon_is_as_large_as_in_excel_and_still_fits_a_small_window() -> None:
    """Excel at 100 %: large pictures of 32 px, small ones in buttons of 24 px or more, body near 100 px."""
    app = _app()
    win = ExcelMainWindow()
    win._bypass_unsaved_prompt = True
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.resize(1700, 800)
    win.show()
    app.processEvents()
    rb = win.ribbon
    rb.ensure_all_tabs_built()
    assert rb._body.height() >= 98
    large = rb.command_button("home.paste")
    small = rb.command_button("home.cut")
    assert large.iconSize().width() == 32 and large.height() >= 72
    assert small.iconSize().width() >= 18 and small.height() >= 24
    for btn in dict.values(rb._command_buttons):  # the text and picture have room
        if btn.toolButtonStyle() == Qt.ToolButtonStyle.ToolButtonTextUnderIcon:
            lines = btn.text().count("\n") + 1
            assert btn.height() >= 32 + lines * btn.fontMetrics().height(), btn.objectName()

    wide_btn, wide_combo = small.width(), rb.font_family_combo.width()
    narrowest = rb._stack.minimumSizeHint().width()
    if app.platformName() != "offscreen":  # its replacement font is much wider than the real one
        assert win.minimumSizeHint().width() <= 1200
    rb.resize(rb._page_needs[rb._stack.currentIndex()], rb.height())  # just too narrow for the wide Home tab
    assert small.width() < wide_btn and rb.font_family_combo.width() < wide_combo
    assert small.iconSize().width() >= 18, "a small window has less air, not smaller pictures"
    assert rb._stack.minimumSizeHint().width() == narrowest, "the wide buttons must not stop the window from shrinking"
    win.resize(1700, 800)
    app.processEvents()
    assert small.width() == wide_btn
    win.close()
