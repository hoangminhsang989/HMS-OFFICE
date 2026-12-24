"""Shared base QMainWindow shell for every HMS-OFICE desktop application."""

from __future__ import annotations

import argparse
import ctypes
from pathlib import Path
import os
import sys
import time
from typing import Any, Callable

from PySide6.QtCore import QMarginsF, Qt, QTimer, Signal
from PySide6.QtGui import QDragEnterEvent, QDropEvent, QKeySequence, QPageLayout, QPageSize, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMessageBox,
    QRadioButton,
    QScrollArea,
    QSlider,
    QSpinBox,
    QSplitter,
    QStackedWidget,
    QStyle,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from hms_office.branding import app_default_doc_title, get_app_spec, record_suite_recent_file
from hms_office.common.chrome import handle_win32_nchittest
from hms_office.common.i18n import (
    get_suite_language,
    load_persisted_setting,
    save_persisted_setting,
    set_suite_language as persist_suite_language,
    t,
    tr,
)
from hms_office.common.icons import load_app_icon
from hms_office.common.lan_share import (
    HostApprovalDialog,
    LanDocumentClient,
    LanDocumentHub,
    LanInfoBanner,
    SharedLanOpenDialog,
    is_lock_alive,
    is_network_path,
    read_sidecar_lock,
)
from hms_office.common.ribbon import OfficeRibbon, RibbonCommandDef, RibbonTabDef
from hms_office.common.backstage import BackstageTemplateDef, OfficeBackstageView
from hms_office.common.runtime_paths import SuiteRuntimePaths, resolve_runtime_paths
from hms_office.common.theme import OfficeThemePalette, build_global_qss, build_palette, ui_font


def scroll_side_panel(panel: QWidget, splitter: QSplitter) -> QScrollArea:
    """Let a tall side panel scroll, so that the window fits on a small screen."""
    area = QScrollArea(splitter)
    area.setFrameShape(QFrame.Shape.NoFrame)
    area.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
    area.setWidgetResizable(True)
    area.setWidget(panel)
    area.setFixedWidth(panel.minimumWidth() + area.style().pixelMetric(QStyle.PixelMetric.PM_ScrollBarExtent))
    return area


class OfficeAppMainWindow(QMainWindow):
    """Frameless Office21 main window with Ribbon, Backstage, StatusBar & LAN collab."""

    theme_updated = Signal(object)
    language_updated = Signal(str)
    status_metrics_clicked = Signal()

    def __init__(
        self,
        app_key: str,
        tabs: tuple[RibbonTabDef, ...],
        *,
        qat_commands: tuple[RibbonCommandDef, ...] = (),
        templates: tuple[BackstageTemplateDef, ...] = (),
        runtime_paths: SuiteRuntimePaths | None = None,
        support_lan: bool = True,
    ) -> None:
        super().__init__()
        self._spec = get_app_spec(app_key)
        self._paths = runtime_paths or resolve_runtime_paths(app_key)
        self._lang = get_suite_language(self._paths)
        persist_suite_language(self._lang, self._paths, persist=False)
        raw_theme = str(os.environ.get("HMS_ESUITE_THEME") or load_persisted_setting("theme", "colorful", self._paths) or "colorful").strip().lower()
        self._theme_name = raw_theme if raw_theme in ("colorful", "white", "dark") else "colorful"
        self._palette: OfficeThemePalette = build_palette(app_key, self._theme_name)
        self._dirty = False
        self._read_only = False
        self._smoke_mode = False
        self._prompt_unsaved_on_close = True
        self._current_path: Path | None = None
        self._support_lan = support_lan
        self._lan_hub: LanDocumentHub | None = None
        self._lan_client: LanDocumentClient | None = None
        self._lan_lock_check_timer = QTimer(self)
        self._lan_lock_check_timer.setInterval(4000)
        try:
            saved_ar = int(load_persisted_setting("autorecover_minutes", 10, self._paths) or 10)
        except (TypeError, ValueError):
            saved_ar = 10
        self._autorecover_minutes = max(1, min(120, saved_ar))
        self._autorecover_timer = QTimer(self)
        self._autorecover_timer.setInterval(self._autorecover_minutes * 60_000)
        self._autorecover_timer.timeout.connect(self._on_autorecover_tick)
        self._autorecover_timer.start()

        self.setWindowFlags(Qt.WindowType.FramelessWindowHint | Qt.WindowType.Window)
        self.setWindowIcon(load_app_icon(app_key))
        self.setAcceptDrops(True)
        screen = QApplication.primaryScreen()
        avail = screen.availableGeometry() if screen is not None else None
        if avail is not None and avail.width() >= 640 and avail.height() >= 480:
            init_w = min(1260, max(640, avail.width() - 24))
            init_h = min(820, max(480, avail.height() - 24))
            self.resize(init_w, init_h)
            self.move(
                avail.x() + max(0, (avail.width() - init_w) // 2),
                avail.y() + max(0, (avail.height() - init_h) // 2),
            )
        else:
            self.resize(1260, 820)

        self._root_stack = QStackedWidget(self)
        self.setCentralWidget(self._root_stack)

        # Page 0: Main workspace (Ribbon + LAN Banner + Workspace + Status Bar)
        self._workspace_page = QWidget()
        wl = QVBoxLayout(self._workspace_page)
        wl.setContentsMargins(0, 0, 0, 0)
        wl.setSpacing(0)

        self.ribbon = OfficeRibbon(app_key, tabs, self, qat_commands=qat_commands, palette=self._palette, lang=self._lang)
        self.ribbon.file_clicked.connect(self.open_backstage)
        self.ribbon.language_changed.connect(self.apply_language)
        self.ribbon.caption_buttons.minimize_clicked.connect(self.showMinimized)
        self.ribbon.caption_buttons.maximize_clicked.connect(self.toggle_maximize_restore)
        self.ribbon.caption_buttons.close_clicked.connect(self.close)
        wl.addWidget(self.ribbon)

        self.lan_banner = LanInfoBanner(self._workspace_page)
        self.lan_banner.action_clicked.connect(self._on_lan_banner_action)
        wl.addWidget(self.lan_banner)

        self.content_host = QWidget(self._workspace_page)
        self.content_layout = QVBoxLayout(self.content_host)
        self.content_layout.setContentsMargins(0, 0, 0, 0)
        self.content_layout.setSpacing(0)
        wl.addWidget(self.content_host, 1)

        # Status bar
        self.status_bar_widget = QWidget(self._workspace_page)
        self.status_bar_widget.setObjectName("SuiteStatusBar")
        self.status_bar_widget.setFixedHeight(26)
        sl = QHBoxLayout(self.status_bar_widget)
        sl.setContentsMargins(10, 0, 10, 0)
        sl.setSpacing(12)
        self.status_left = QLabel(t("status.ready", lang=self._lang), self.status_bar_widget)
        self.status_left.setFont(ui_font(8))
        self.status_lan = QLabel("", self.status_bar_widget)
        self.status_lan.setFont(ui_font(8))
        self.status_metrics = QToolButton(self.status_bar_widget)
        self.status_metrics.setText("")
        self.status_metrics.setAutoRaise(True)
        self.status_metrics.setFont(ui_font(8))
        self.status_metrics.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.status_metrics.setCursor(Qt.CursorShape.PointingHandCursor)
        self.status_metrics.clicked.connect(self.status_metrics_clicked)

        self.zoom_out_btn = QToolButton(self.status_bar_widget)
        self.zoom_out_btn.setText("−")
        self.zoom_out_btn.setFixedSize(20, 20)
        self.zoom_out_btn.setStyleSheet("padding: 0px; font-weight: 700;")
        self.zoom_out_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.zoom_out_btn.setToolTip(t("zoom.out_tip", lang=self._lang))
        self.zoom_out_btn.clicked.connect(lambda: self.zoom_slider.setValue(max(50, self.zoom_slider.value() - 10)))

        self.zoom_slider = QSlider(Qt.Orientation.Horizontal, self.status_bar_widget)
        self.zoom_slider.setRange(50, 200)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setFixedWidth(96)

        self.zoom_in_btn = QToolButton(self.status_bar_widget)
        self.zoom_in_btn.setText("+")
        self.zoom_in_btn.setFixedSize(20, 20)
        self.zoom_in_btn.setStyleSheet("padding: 0px; font-weight: 700;")
        self.zoom_in_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.zoom_in_btn.setToolTip(t("zoom.in_tip", lang=self._lang))
        self.zoom_in_btn.clicked.connect(lambda: self.zoom_slider.setValue(min(200, self.zoom_slider.value() + 10)))

        self.zoom_label = QToolButton(self.status_bar_widget)
        self.zoom_label.setText("100%")
        self.zoom_label.setFixedHeight(20)
        self.zoom_label.setMinimumWidth(44)
        self.zoom_label.setStyleSheet("padding: 0px 4px;")
        self.zoom_label.setFont(ui_font(8))
        self.zoom_label.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.zoom_label.setCursor(Qt.CursorShape.PointingHandCursor)
        self.zoom_label.setToolTip(t("zoom.btn_tip", lang=self._lang))
        self.zoom_label.clicked.connect(self.open_zoom_dialog)
        self.zoom_slider.valueChanged.connect(self._on_zoom_changed)
        sl.addWidget(self.status_left)
        sl.addWidget(self.status_lan)
        sl.addStretch(1)
        self.status_view_host = QWidget(self.status_bar_widget)
        self._status_view_layout = QHBoxLayout(self.status_view_host)
        self._status_view_layout.setContentsMargins(0, 0, 4, 0)
        self._status_view_layout.setSpacing(2)
        self._status_view_buttons: list[tuple[Any, str, str]] = []
        sl.addWidget(self.status_view_host)
        sl.addWidget(self.status_metrics)
        sl.addWidget(self.zoom_out_btn)
        sl.addWidget(self.zoom_slider)
        sl.addWidget(self.zoom_in_btn)
        sl.addWidget(self.zoom_label)
        wl.addWidget(self.status_bar_widget)

        self._root_stack.addWidget(self._workspace_page)

        # Page 1: Backstage View
        self.backstage = OfficeBackstageView(app_key, templates=templates, palette=self._palette, parent=self)
        self.backstage.back_requested.connect(self.close_backstage)
        self.backstage.new_template_requested.connect(self._handle_new_template)
        self.backstage.open_dialog_requested.connect(self.prompt_open_file)
        self.backstage.open_recent_requested.connect(self.open_document_path)
        self.backstage.save_requested.connect(self.save_document)
        self.backstage.save_as_requested.connect(self.save_document_as)
        self.backstage.export_pdf_requested.connect(self.export_pdf_dialog)
        self.backstage.print_requested.connect(self.print_document)
        self.backstage.theme_changed.connect(self.set_office_theme)
        self.backstage.autorecover_changed.connect(self.set_autorecover_minutes)
        self.backstage.language_changed.connect(self.apply_language)
        self.backstage.apply_language(self._lang, templates=templates)
        self.backstage.set_theme_value(self._theme_name)
        self.backstage.set_autorecover_value(self._autorecover_minutes)
        self._root_stack.addWidget(self.backstage)

        self._shortcut_f1 = QShortcut(QKeySequence("Ctrl+F1"), self)
        self._shortcut_f1.activated.connect(self.ribbon.toggle_collapsed)
        self._shortcut_save = QShortcut(QKeySequence("Ctrl+S"), self)
        self._shortcut_save.activated.connect(self.save_document)
        self._shortcut_save_as = QShortcut(QKeySequence("F12"), self)
        self._shortcut_save_as.activated.connect(self.save_document_as)
        self._shortcut_open = QShortcut(QKeySequence("Ctrl+O"), self)
        self._shortcut_open.activated.connect(self.prompt_open_file)
        self._shortcut_new = QShortcut(QKeySequence("Ctrl+N"), self)
        self._shortcut_new.activated.connect(lambda: self._handle_new_template("blank"))
        self._shortcut_print = QShortcut(QKeySequence("Ctrl+P"), self)
        self._shortcut_print.activated.connect(lambda: self.open_backstage("print"))
        self._shortcut_tell_me = QShortcut(QKeySequence("Alt+Q"), self)
        self._shortcut_tell_me.activated.connect(self.ribbon.focus_tell_me)
        self._shortcut_esc_bs = QShortcut(QKeySequence("Esc"), self)
        self._shortcut_esc_bs.activated.connect(self._on_escape_key)
        self._shortcut_zoom_in = QShortcut(QKeySequence("Ctrl+="), self)
        self._shortcut_zoom_in.activated.connect(lambda: self.zoom_slider.setValue(min(200, self.zoom_slider.value() + 10)))
        self._shortcut_zoom_out = QShortcut(QKeySequence("Ctrl+-"), self)
        self._shortcut_zoom_out.activated.connect(lambda: self.zoom_slider.setValue(max(50, self.zoom_slider.value() - 10)))
        self._shortcut_zoom_reset = QShortcut(QKeySequence("Ctrl+0"), self)
        self._shortcut_zoom_reset.activated.connect(lambda: self.zoom_slider.setValue(100))

        self.apply_office_theme(self._theme_name)
        self.ribbon.caption_buttons.set_language(self._lang)
        self._refresh_title()

    def _on_escape_key(self) -> None:
        if self._root_stack.currentIndex() == 1:
            self.close_backstage()

    def set_office_theme(self, theme_name: str, *, persist: bool = True) -> None:
        clean = (theme_name or "colorful").strip().lower()
        if clean not in ("colorful", "white", "dark"):
            clean = "colorful"
        self.apply_office_theme(clean)
        self.backstage.set_theme_value(clean)
        if persist:
            save_persisted_setting("theme", clean, self._paths)

    def set_autorecover_minutes(self, minutes: int, *, persist: bool = True) -> int:
        clean = max(1, min(120, int(minutes)))
        self._autorecover_minutes = clean
        self._autorecover_timer.setInterval(clean * 60_000)
        self.backstage.set_autorecover_value(clean)
        if persist:
            save_persisted_setting("autorecover_minutes", clean, self._paths)
        return clean

    def perform_autorecover_snapshot(self) -> Path | None:
        """Persist a non-destructive AutoRecover snapshot if document is dirty."""
        if not self._dirty or self._read_only or not self._spec.extensions:
            return None
        try:
            ar_dir = self._paths.data_dir / "autorecover"
            ar_dir.mkdir(parents=True, exist_ok=True)
            stem = self._current_path.stem if self._current_path is not None else self._spec.key
            ext = self._current_path.suffix if (self._current_path is not None and self._current_path.suffix) else self._spec.extensions[0]
            target = ar_dir / f"autorecover_{stem}{ext}"
            self.on_save_file(target)
            self.status_left.setText(t("status.autorecovered", lang=self._lang, time=time.strftime("%H:%M")))
            return target
        except Exception:
            return None

    def _on_autorecover_tick(self) -> None:
        self.perform_autorecover_snapshot()

    def apply_backstage_print_settings(self, printer: Any) -> dict[str, object]:
        """Apply Backstage Print settings (copies, paper, orientation, margins) to ``QPrinter``."""
        cfg = self.backstage.get_print_settings()
        try:
            printer.setCopyCount(max(1, int(cfg.get("copies", 1))))
        except Exception:
            pass
        paper_map = {
            "a4": QPageSize.PageSizeId.A4,
            "letter": QPageSize.PageSizeId.Letter,
            "a5": QPageSize.PageSizeId.A5,
        }
        ps_id = paper_map.get(str(cfg.get("paper", "a4")).lower(), QPageSize.PageSizeId.A4)
        try:
            printer.setPageSize(QPageSize(ps_id))
        except Exception:
            pass
        orient = (
            QPageLayout.Orientation.Landscape
            if str(cfg.get("orientation", "portrait")).lower() == "landscape"
            else QPageLayout.Orientation.Portrait
        )
        try:
            printer.setPageOrientation(orient)
        except Exception:
            pass
        margin_map = {
            "normal": QMarginsF(20.0, 20.0, 20.0, 20.0),
            "narrow": QMarginsF(10.0, 10.0, 10.0, 10.0),
            "wide": QMarginsF(32.0, 24.0, 32.0, 24.0),
        }
        margins = margin_map.get(str(cfg.get("margins", "normal")).lower(), margin_map["normal"])
        try:
            printer.setPageMargins(margins, QPageLayout.Unit.Millimeter)
        except Exception:
            pass
        return cfg

    def open_zoom_dialog(self) -> None:
        """Open Office 16 style Zoom preset & custom percentage dialog."""
        dlg = QDialog(self)
        dlg.setWindowTitle(t("zoom.title", lang=self._lang))
        dlg.setFixedWidth(280)
        vl = QVBoxLayout(dlg)
        cur = int(self.zoom_slider.value())
        radios: list[tuple[int, QRadioButton]] = []
        for pct in (200, 150, 125, 100, 75, 50):
            rb = QRadioButton(f"{pct}%", dlg)
            if pct == cur:
                rb.setChecked(True)
            vl.addWidget(rb)
            radios.append((pct, rb))
        row = QHBoxLayout()
        row.addWidget(QLabel(t("zoom.custom", lang=self._lang), dlg))
        sp = QSpinBox(dlg)
        sp.setRange(50, 200)
        sp.setSuffix("%")
        sp.setValue(cur)
        row.addWidget(sp)
        vl.addLayout(row)
        for pct, rb in radios:
            rb.toggled.connect(lambda checked, p=pct: sp.setValue(p) if checked else None)
        btns = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, dlg)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        vl.addWidget(btns)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.zoom_slider.setValue(int(sp.value()))

    def build_ribbon_defs(self, lang: str) -> tuple[tuple[RibbonTabDef, ...], tuple[RibbonCommandDef, ...]] | None:
        """Override in subclasses to return localized ``(tabs, qat_commands)`` for ``lang``."""
        _ = lang
        return None

    def build_templates(self, lang: str) -> tuple[BackstageTemplateDef, ...]:
        """Override in subclasses to return localized Backstage templates for ``lang``."""
        _ = lang
        return ()

    def retranslate_workspace(self, lang: str) -> None:
        """Override in subclasses to refresh non-ribbon labels when ``lang`` changes."""
        _ = lang

    def apply_language(self, lang: str, *, persist: bool = True) -> None:
        self._lang = persist_suite_language(lang, self._paths, persist=persist)
        rebuilt = self.build_ribbon_defs(self._lang)
        if rebuilt is not None:
            self.ribbon.rebuild_tabs(rebuilt[0], rebuilt[1], lang=self._lang)
        else:
            self.ribbon.set_language_value(self._lang)
        self.ribbon.caption_buttons.set_language(self._lang)
        self.backstage.apply_language(self._lang, templates=self.build_templates(self._lang))
        self.zoom_out_btn.setToolTip(t("zoom.out_tip", lang=self._lang))
        self.zoom_in_btn.setToolTip(t("zoom.in_tip", lang=self._lang))
        self.zoom_label.setToolTip(t("zoom.btn_tip", lang=self._lang))
        if not self._dirty:
            self.status_left.setText(t("status.ready", lang=self._lang))
        self._refresh_title()
        self.retranslate_workspace(self._lang)
        self.language_updated.emit(self._lang)

    def set_status_view_buttons(
        self,
        specs: tuple[tuple[str, str, str], ...],
        active_key: str,
        callback: Callable[[str], None],
    ) -> None:
        """Install bottom-right Office view-mode switcher buttons before the zoom slider."""
        from PySide6.QtCore import QSize
        from PySide6.QtWidgets import QButtonGroup, QToolButton
        from hms_office.common.icons import render_command_icon

        while self._status_view_layout.count():
            it = self._status_view_layout.takeAt(0)
            w = it.widget()
            if w is not None:
                w.hide()
                w.setParent(None)
                w.deleteLater()
        self._status_view_buttons.clear()
        self._status_view_group = QButtonGroup(self.status_view_host)
        self._status_view_group.setExclusive(True)
        for vkey, icon_key, tip in specs:
            btn = QToolButton(self.status_view_host)
            btn.setCheckable(True)
            btn.setChecked(vkey == active_key)
            btn.setFixedSize(24, 20)
            btn.setIconSize(QSize(13, 13))
            btn.setIcon(render_command_icon(icon_key, self._palette, size=13))
            btn.setToolTip(tip)
            btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            btn.clicked.connect(lambda _c=False, k=vkey, cb=callback: cb(k))
            self._status_view_group.addButton(btn)
            self._status_view_layout.addWidget(btn)
            self._status_view_buttons.append((btn, icon_key, vkey))

    def set_active_status_view(self, active_key: str) -> None:
        for btn, _ikey, vkey in self._status_view_buttons:
            btn.setChecked(vkey == active_key)

    def apply_office_theme(self, theme_name: str) -> None:
        from hms_office.common.icons import render_command_icon

        self._theme_name = theme_name
        self._palette = build_palette(self._spec.key, theme_name)
        self.setStyleSheet(build_global_qss(self._palette))
        self.ribbon.apply_palette(self._palette)
        self.backstage.apply_palette(self._palette)
        for btn, ikey, _vkey in getattr(self, "_status_view_buttons", ()):
            btn.setIcon(render_command_icon(ikey, self._palette, size=13))
        self.theme_updated.emit(self._palette)

    def toggle_maximize_restore(self) -> None:
        if self.isMaximized():
            self.showNormal()
        else:
            self.showMaximized()
        self.ribbon.caption_buttons.set_maximized_state(self.isMaximized())

    def nativeEvent(self, eventType: object, message: object) -> tuple[bool, int]:
        try:
            handled, code = handle_win32_nchittest(self, int(message))
            if handled:
                return True, code
        except Exception:
            pass
        return super().nativeEvent(eventType, message)

    def set_dirty(self, dirty: bool = True) -> None:
        self._dirty = bool(dirty)
        self._refresh_title()

    def _refresh_title(self) -> None:
        name = self._current_path.name if self._current_path else app_default_doc_title(self._spec, self._lang)
        star = " *" if self._dirty else ""
        ro = f" {t('status.readonly', lang=self._lang)}" if self._read_only else ""
        full = f"{name}{star}{ro} - {self._spec.name}"
        self.setWindowTitle(full)
        self.ribbon.set_document_title(full)
        self.backstage.set_document_summary(
            name,
            str(self._current_path) if self._current_path else None,
            dirty=self._dirty,
            lan_text=self.status_lan.text(),
            lang=self._lang,
        )

    def render_print_preview_pixmap(self):
        """Capture clean visual preview of the document area for Backstage Print."""
        if self.content_host.width() <= 0 or self.content_host.height() <= 0:
            return None
        return self.content_host.grab()

    def open_backstage(self, section: str | None = None) -> None:
        self._refresh_title()
        self.backstage.set_print_preview_pixmap(self.render_print_preview_pixmap())
        if section:
            self.backstage.select_section(section)
        self._root_stack.setCurrentIndex(1)

    def close_backstage(self) -> None:
        self._root_stack.setCurrentIndex(0)

    def _on_zoom_changed(self, pct: int) -> None:
        self.zoom_label.setText(f"{pct}%")
        self.on_zoom_changed(pct)

    def on_zoom_changed(self, pct: int) -> None:  # pragma: no cover - hook
        pass

    # Document hooks overridden by subclasses
    def on_new_template(self, template_id: str) -> None:  # pragma: no cover
        pass

    def on_load_file(self, path: Path) -> bool | None:  # pragma: no cover
        """Show the file. ``False`` says it was not opened, so that the window keeps its document."""

    def on_save_file(self, path: Path) -> None:  # pragma: no cover
        pass

    def on_export_pdf(self, path: Path) -> None:  # pragma: no cover
        pass

    def on_print_document(self) -> None:  # pragma: no cover
        pass

    def serialize_lan_snapshot(self) -> dict[str, Any]:
        return {}

    def apply_lan_snapshot(self, payload: dict[str, Any]) -> None:
        pass

    def apply_lan_delta(self, payload: dict[str, Any]) -> None:
        pass

    def broadcast_lan_change(self, payload: dict[str, Any]) -> None:
        if self._read_only:
            return
        if self._lan_hub is not None:
            self._lan_hub.broadcast_doc_update(payload)
        elif self._lan_client is not None:
            self._lan_client.send_doc_update(payload)

    def _handle_new_template(self, template_id: str) -> None:
        if not self.confirm_close_if_dirty():
            return
        self._teardown_lan()
        self._current_path = None
        self._read_only = False
        self.lan_banner.setVisible(False)
        self.on_new_template(template_id)
        self.set_dirty(False)
        self.close_backstage()

    def prompt_open_file(self) -> None:
        exts = " ".join(f"*{e}" for e in self._spec.extensions) or "*.*"
        path_str, _ = QFileDialog.getOpenFileName(
            self,
            tr(f"Mở tệp {self._spec.name}", f"Open {self._spec.name} File", f"{self._spec.name} 파일 열기", lang=self._lang),
            str(self._current_path.parent) if self._current_path else "",
            tr(
                f"Tệp {self._spec.name} ({exts});;Tất cả tệp (*.*)",
                f"{self._spec.name} Files ({exts});;All Files (*.*)",
                f"{self._spec.name} 파일 ({exts});;모든 파일 (*.*)",
                lang=self._lang,
            ),
        )
        if path_str:
            self.open_document_path(path_str)

    def open_document_path(self, path_str: str | Path) -> None:
        p = Path(path_str)
        if not p.is_file():
            QMessageBox.warning(
                self,
                self._spec.name,
                tr(f"Không tìm thấy tệp:\n{p}", f"File not found:\n{p}", f"파일을 찾을 수 없습니다:\n{p}", lang=self._lang),
            )
            return
        if not self.confirm_close_if_dirty():
            return
        self._teardown_lan()
        self._read_only = False
        self.lan_banner.setVisible(False)
        if self.on_load_file(p) is False:
            return
        self._current_path = p
        record_suite_recent_file(self._spec.key, p)
        self.set_dirty(False)
        self.close_backstage()
        if self._support_lan and (is_network_path(p) or os.environ.get("HMS_FORCE_LAN_SHARE") == "1"):
            self._attach_lan_session(p)

    def _attach_lan_session(self, path: Path) -> None:
        existing = read_sidecar_lock(path)
        if existing is not None and is_lock_alive(existing):
            dlg = SharedLanOpenDialog(path.name, existing, self)
            if dlg.exec() != QDialog.DialogCode.Accepted:
                return
            if dlg.choice == "readonly":
                self._read_only = True
                self.status_lan.setText(t("status.lan_readonly", lang=self._lang, host=existing.host_machine))
                self.lan_banner.show_banner(
                    t("status.lan_ro_banner", lang=self._lang, host=existing.host_machine),
                    action_label=t("status.lan_ro_action", lang=self._lang),
                )
                self._refresh_title()
                return
            # Co-edit request
            self._read_only = True
            self.status_lan.setText(t("status.lan_waiting", lang=self._lang, host=existing.host_machine))
            self._start_lan_client(existing)
            return

        # Become LAN Host
        hub = LanDocumentHub(self._spec.key, path, self)
        try:
            lock = hub.start(self.serialize_lan_snapshot)
        except RuntimeError:
            self._read_only = True
            self._refresh_title()
            return
        hub.access_requested.connect(self._on_host_access_request)
        hub.remote_doc_updated.connect(lambda msg: self.apply_lan_delta(msg.get("payload") or {}))
        hub.remote_save_requested.connect(self._on_host_save_requested)
        hub.peer_count_changed.connect(
            lambda n: self.status_lan.setText(
                tr(f"LAN Máy chủ ({n} máy cùng sửa)", f"LAN Host ({n} co-editors)", f"LAN 호스트 ({n}대 공동 편집)", lang=self._lang)
            )
        )
        self._lan_hub = hub
        url = f"{lock.host_ips[0]}:{lock.port}"
        self.status_lan.setText(t("status.lan_host", lang=self._lang, url=url))
        self.lan_banner.show_banner(
            t("status.lan_host_banner", lang=self._lang, url=url),
            bg=self._palette.accent_tint,
        )

    def _start_lan_client(self, lock: Any) -> None:
        client = LanDocumentClient(lock, self)
        client.snapshot_received.connect(self.apply_lan_snapshot)
        client.doc_update_received.connect(self.apply_lan_delta)
        client.decision_received.connect(self._on_guest_decision)
        client.save_status_received.connect(self._on_guest_save_status)
        client.host_closed.connect(self._on_host_closed_for_guest)
        self._lan_client = client
        client.connect_and_request()

    def _on_host_access_request(self, req: dict[str, Any]) -> None:
        if self._lan_hub is None:
            return
        doc_name = self._current_path.name if self._current_path else self._spec.default_doc_title
        dlg = HostApprovalDialog(req, doc_name, self)
        dlg.exec()
        self._lan_hub.respond_access_request(str(req.get("req_id", "")), dlg.decision)

    def _on_host_save_requested(self, msg: dict[str, Any]) -> None:
        if self._current_path is None or self._lan_hub is None:
            return
        try:
            payload = msg.get("payload") or {}
            if payload:
                self.apply_lan_delta(payload)
            self.on_save_file(self._current_path)
            self.set_dirty(False)
            self._lan_hub.notify_save_committed(True, tr("Máy chủ đã lưu tệp thành công.", "Host saved the file.", "호스트가 파일을 저장했습니다.", lang=self._lang))
        except Exception as exc:
            self._lan_hub.notify_save_committed(False, str(exc))

    def _on_guest_decision(self, decision: str, _tok: str) -> None:
        if decision == "approve":
            self._read_only = False
            self.status_lan.setText(tr("LAN Đồng chỉnh sửa", "LAN Co-Editing", "LAN 공동 편집", lang=self._lang))
            self.lan_banner.show_banner(
                tr("Đã được Máy chủ duyệt — bạn có thể cùng chỉnh sửa thời gian thực.", "Approved by Host — real-time co-editing is active.", "호스트가 승인했습니다 — 실시간 공동 편집이 가능합니다.", lang=self._lang),
                bg=self._palette.accent_tint,
            )
        else:
            self._read_only = True
            self.status_lan.setText(tr("LAN Chỉ đọc", "LAN Read-Only", "LAN 읽기 전용", lang=self._lang))
            self.lan_banner.show_banner(
                tr("Máy chủ chỉ cho phép bạn xem Chỉ đọc.", "Host granted Read-Only access.", "호스트가 읽기 전용 권한만 허용했습니다.", lang=self._lang),
                action_label=tr("Xin lại quyền", "Request Again", "권한 다시 요청", lang=self._lang),
            )
        self._refresh_title()

    def _on_guest_save_status(self, ok: bool, msg: str) -> None:
        if ok:
            self.set_dirty(False)
            self.status_left.setText(msg or tr("Đã lưu lên Máy chủ LAN", "Saved to LAN Host", "LAN 호스트에 저장됨", lang=self._lang))
        else:
            QMessageBox.warning(self, self._spec.name, tr(f"Máy chủ không lưu được tệp: {msg}", f"Host failed to save: {msg}", f"호스트 저장 실패: {msg}", lang=self._lang))

    def _on_host_closed_for_guest(self) -> None:
        self._read_only = True
        self.status_lan.setText(tr("Máy chủ LAN đã đóng", "LAN Host closed", "LAN 호스트 종료됨", lang=self._lang))
        self.lan_banner.show_banner(
            tr("Máy chủ đã đóng tệp. Bạn có thể nhận làm Máy chủ để tiếp tục sửa.", "Host closed the file. You can take over as Host.", "호스트가 파일을 닫았습니다. 호스트로 전환하여 편집할 수 있습니다.", lang=self._lang),
            action_label=tr("Nhận làm Máy chủ", "Become Host", "호스트로 전환", lang=self._lang),
        )
        self._refresh_title()

    def _on_lan_banner_action(self) -> None:
        if self._current_path is None:
            return
        self._teardown_lan()
        self._attach_lan_session(self._current_path)

    def _teardown_lan(self) -> None:
        if self._lan_hub is not None:
            self._lan_hub.stop()
            self._lan_hub = None
        if self._lan_client is not None:
            self._lan_client.close()
            self._lan_client = None

    def save_document(self) -> bool:
        if self._read_only:
            QMessageBox.information(
                self,
                self._spec.name,
                tr("Tài liệu đang ở chế độ Chỉ đọc. Dùng 'Lưu thành...' để lưu bản sao.", "Document is Read-Only. Use 'Save As...' for a copy.", "읽기 전용 문서입니다. 사본을 저장하려면 '다른 이름으로 저장...'을 사용하세요.", lang=self._lang),
            )
            return False
        if self._lan_client is not None:
            self._lan_client.send_save_request(self.serialize_lan_snapshot())
            self.status_left.setText(tr("Đã gửi yêu cầu lưu tới Máy chủ LAN...", "Sent save request to LAN Host...", "LAN 호스트에 저장 요청 전송 중...", lang=self._lang))
            return True
        if self._current_path is None:
            return self.save_document_as()
        self.on_save_file(self._current_path)
        record_suite_recent_file(self._spec.key, self._current_path)
        self.set_dirty(False)
        self.status_left.setText(t("status.saved", lang=self._lang, name=self._current_path.name))
        return True

    def _build_save_filters(self) -> str:
        exts = list(self._spec.extensions)
        if not exts:
            return tr("Tất cả tệp (*.*)", "All Files (*.*)", "모든 파일 (*.*)", lang=self._lang)
        parts: list[str] = []
        primary = exts[0]
        parts.append(
            tr(
                f"Tệp {self._spec.name} (*{primary})",
                f"{self._spec.name} Document (*{primary})",
                f"{self._spec.name} 문서 (*{primary})",
                lang=self._lang,
            )
        )
        for ext in exts[1:]:
            up = ext.lstrip(".").upper()
            parts.append(f"{up} (*{ext})")
        parts.append(tr("Tất cả tệp (*.*)", "All Files (*.*)", "모든 파일 (*.*)", lang=self._lang))
        return ";;".join(parts)

    def save_document_as(self) -> bool:
        flt = self._build_save_filters()
        default_dir = str(self._current_path.parent) if self._current_path else ""
        path_str, selected_filter = QFileDialog.getSaveFileName(
            self,
            tr(f"Lưu tệp {self._spec.name}", f"Save {self._spec.name}", f"{self._spec.name} 저장", lang=self._lang),
            default_dir,
            flt,
        )
        if not path_str:
            return False
        p = Path(path_str)
        if not p.suffix and self._spec.extensions:
            chosen_ext = self._spec.extensions[0]
            for ext in self._spec.extensions:
                if f"*{ext}" in (selected_filter or ""):
                    chosen_ext = ext
                    break
            p = p.with_suffix(chosen_ext)
        self.on_save_file(p)
        self._current_path = p
        self._read_only = False
        record_suite_recent_file(self._spec.key, p)
        self.set_dirty(False)
        self.close_backstage()
        return True

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls() and self._spec.extensions:
            for url in event.mimeData().urls():
                if url.isLocalFile():
                    suf = Path(url.toLocalFile()).suffix.lower()
                    if suf in {e.lower() for e in self._spec.extensions}:
                        event.acceptProposedAction()
                        return
        event.ignore()

    def dropEvent(self, event: QDropEvent) -> None:
        if event.mimeData().hasUrls() and self._spec.extensions:
            allowed = {e.lower() for e in self._spec.extensions}
            for url in event.mimeData().urls():
                if url.isLocalFile():
                    p = Path(url.toLocalFile())
                    if p.is_file() and p.suffix.lower() in allowed:
                        self.open_document_path(str(p))
                        event.acceptProposedAction()
                        return
        event.ignore()

    def confirm_close_if_dirty(self, *, force_prompt: bool = False) -> bool:
        """Prompt user to Save / Don't Save / Cancel when closing a dirty interactive window."""
        if not self._dirty or self._read_only:
            return True
        if not force_prompt:
            if (
                self._smoke_mode
                or not self._prompt_unsaved_on_close
                or not self.isVisible()
                or self.testAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen)
                or os.environ.get("PYTEST_CURRENT_TEST")
            ):
                return True
        doc_name = self._current_path.name if self._current_path else app_default_doc_title(self._spec, self._lang)
        box = QMessageBox(self)
        box.setWindowTitle(t("close.unsaved_title", lang=self._lang))
        box.setText(t("close.unsaved_body", lang=self._lang, doc=doc_name))
        box.setIcon(QMessageBox.Icon.Warning)
        btn_save = box.addButton(t("close.save", lang=self._lang), QMessageBox.ButtonRole.AcceptRole)
        btn_discard = box.addButton(t("close.dont_save", lang=self._lang), QMessageBox.ButtonRole.DestructiveRole)
        btn_cancel = box.addButton(t("close.cancel", lang=self._lang), QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(btn_save)
        box.exec()
        clicked = box.clickedButton()
        if clicked is btn_cancel or clicked is None:
            return False
        if clicked is btn_save:
            return bool(self.save_document())
        return clicked is btn_discard

    def export_pdf_dialog(self) -> None:
        default = str(self._current_path.with_suffix(".pdf")) if self._current_path else f"{app_default_doc_title(self._spec, self._lang)}.pdf"
        path_str, _ = QFileDialog.getSaveFileName(self, tr("Xuất PDF", "Export PDF", "PDF 내보내기", lang=self._lang), default, "PDF (*.pdf)")
        if path_str:
            self.on_export_pdf(Path(path_str))
            self.status_left.setText(t("status.exported_pdf", lang=self._lang, name=Path(path_str).name))
            self.close_backstage()

    def print_document(self) -> None:
        self.on_print_document()

    def closeEvent(self, event: object) -> None:
        if not self.confirm_close_if_dirty():
            event.ignore()  # type: ignore[attr-defined]
            return
        self._autorecover_timer.stop()
        self._teardown_lan()
        super().closeEvent(event)  # type: ignore[misc]


def run_suite_app_cli(
    app_key: str,
    window_factory: Callable[[SuiteRuntimePaths], OfficeAppMainWindow],
    headless_check_fn: Callable[[], str],
    argv: list[str] | None = None,
) -> int:
    """Common CLI runner supporting --version, --headless-check, --smoke, --profile-boot & --portable."""
    raw_argv = list(sys.argv[1:] if argv is None else argv)
    if sys.platform == "win32":
        wants_cli = any(
            f in raw_argv
            for f in (
                "--version",
                "--headless-check",
                "--smoke",
                "--profile-boot",
                "--register-files",
                "--unregister-files",
                "--help",
                "-h",
            )
        )
        if wants_cli and (getattr(sys, "stdout", None) is None or getattr(sys, "stderr", None) is None):
            try:
                ctypes.windll.kernel32.AttachConsole(0xFFFFFFFF)
                if getattr(sys, "stdout", None) is None:
                    sys.stdout = open("CONOUT$", "w", encoding="utf-8", errors="replace", buffering=1)
                if getattr(sys, "stderr", None) is None:
                    sys.stderr = open("CONOUT$", "w", encoding="utf-8", errors="replace", buffering=1)
            except OSError:
                pass

    parser = argparse.ArgumentParser(prog=f"hms_{app_key}")
    parser.add_argument("file", nargs="?", default=None)
    parser.add_argument("--version", action="store_true")
    parser.add_argument("--headless-check", action="store_true")
    parser.add_argument("--smoke", action="store_true")
    parser.add_argument("--profile-boot", action="store_true")
    parser.add_argument("--portable", action="store_true")
    parser.add_argument("--register-files", action="store_true")
    parser.add_argument("--unregister-files", action="store_true")
    parser.add_argument("--all-users", action="store_true")
    parser.add_argument("--lang", choices=["vi", "en", "ko"], default=None)
    args, _ = parser.parse_known_args(raw_argv)

    spec = get_app_spec(app_key)
    if args.register_files:
        from hms_office.common.os_integration import register_suite_file_associations

        stats = register_suite_file_associations(all_users=bool(args.all_users))
        print(f"REGISTERED_FILES apps={stats['apps']} extensions={stats['extensions']} all_users={bool(args.all_users)}")
        return 0

    if args.unregister_files:
        from hms_office.common.os_integration import unregister_suite_file_associations

        stats = unregister_suite_file_associations(all_users=bool(args.all_users))
        print(f"UNREGISTERED_FILES apps={stats['apps']} extensions={stats['extensions']} all_users={bool(args.all_users)}")
        return 0

    if args.version:
        import hms_office_core

        print(f"{spec.name} v{hms_office_core.version()} ({spec.replaces_label} replacement)")
        return 0

    if args.headless_check:
        print(headless_check_fn())
        return 0

    t0 = time.perf_counter()
    qt_app = QApplication.instance() or QApplication([sys.argv[0] if sys.argv else spec.exe_name])
    paths = resolve_runtime_paths(app_key, cli_portable=bool(args.portable))
    if args.lang:
        persist_suite_language(args.lang, paths, persist=False)
    win = window_factory(paths)
    if args.file:
        win.open_document_path(args.file)
    win.show()
    qt_app.processEvents()
    t1 = time.perf_counter()
    if args.profile_boot:
        print(f"[BOOT_PROFILE] {spec.key} total_ms={round((t1 - t0) * 1000.0, 2)}")
    if args.smoke:
        win._smoke_mode = True
        win.close()
        qt_app.processEvents()
        return 0
    return int(qt_app.exec())
