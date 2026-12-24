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
