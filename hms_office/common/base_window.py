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
from PySide6.QtGui import QDragEnterEvent, QDropEvent, QKeySequence, QPageLayout, QPdfWriter, QPixmap, QShortcut
from PySide6.QtPrintSupport import QPrintDialog, QPrinter, QPrinterInfo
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
    QProgressDialog,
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
from hms_office.common.co_editing import CoEditingMixin
from hms_office.common.lan_share import LanInfoBanner, is_lock_alive, is_network_path, read_sidecar_lock
from hms_office.common.ribbon import OfficeRibbon, RibbonCommandDef, RibbonTabDef
from hms_office.common.backstage import BackstageTemplateDef, OfficeBackstageView
from hms_office.common.print_page import PrintPage
from hms_office.common.printing import PrintJob, PrintOptions, PrintPages, sheet_layout
from hms_office.common.safe_files import RecoveryStore, UserFileError, explain_file_error
from hms_office.common.runtime_paths import PORTABLE_VARIABLE, SuiteRuntimePaths, resolve_runtime_paths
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


class OfficeAppMainWindow(CoEditingMixin, QMainWindow):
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
        self._init_co_editing()
        self._spec = get_app_spec(app_key)
        self._paths = runtime_paths or resolve_runtime_paths(app_key)
        self._lang = get_suite_language(self._paths)
        persist_suite_language(self._lang, self._paths, persist=False)
        raw_theme = str(os.environ.get("HMS_ESUITE_THEME") or load_persisted_setting("theme", "colorful", self._paths) or "colorful").strip().lower()
        self._theme_name = raw_theme if raw_theme in ("colorful", "white", "dark") else "colorful"
        self._palette: OfficeThemePalette = build_palette(app_key, self._theme_name)
        self._dirty = False
        self._smoke_mode = False
        self._prompt_unsaved_on_close = True
        self._current_path: Path | None = None
        self._support_lan = support_lan
        self._print_paper_filled: tuple[float, float] | None = None
        try:
            saved_ar = int(load_persisted_setting("autorecover_minutes", 10, self._paths) or 10)
        except (TypeError, ValueError):
            saved_ar = 10
        self._autorecover_minutes = max(1, min(120, saved_ar))
        self._recovery = RecoveryStore(self._paths.data_dir / "autorecover")
        self._recovered_from: Path | None = None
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
        self.backstage.print_now_requested.connect(lambda: self._print(dialog=False))
        self.backstage.export_print_pdf_requested.connect(self._export_print_pdf)
        self.backstage.print_page_shown.connect(self._show_print_page)
        self._preview_timer = QTimer(self)
        self._preview_timer.setSingleShot(True)
        self._preview_timer.setInterval(250)
        self._preview_timer.timeout.connect(self.refresh_print_preview)
        self.backstage.print_settings_changed.connect(self._preview_timer.start)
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

        self.shared_shortcuts = frozenset(v for k, v in vars(self).items() if k.startswith("_shortcut_"))
        self.ribbon.command_gate = self._input_lock.allows_command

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

    def write_recovery_copy(self, path: Path) -> None:
        """Write the document to ``path`` for the case of a crash. Must not change which file is being edited."""
        self.on_save_file(path)

    def perform_autorecover_snapshot(self) -> Path | None:
        """Persist a non-destructive AutoRecover snapshot if document is dirty."""
        if not self._dirty or not self._spec.extensions:
            return None
        try:
            source = self._current_path or self._recovered_from
            stem = source.stem if source is not None else self._spec.key
            ext = source.suffix if source is not None and self.can_write(source) else self._spec.extensions[0]
            tmp = self._recovery.folder() / f"writing{ext}"
            self.write_recovery_copy(tmp)
            title = source.name if source is not None else app_default_doc_title(self._spec, self._lang)
            saved = self._recovery.commit(tmp, f"autorecover_{stem}{ext}", source, title)
            self.status_left.setText(t("status.autorecovered", lang=self._lang, time=time.strftime("%H:%M")))
            return saved
        except Exception as exc:
            self.status_left.setText(
                tr("Chưa sao lưu khôi phục được: ", "AutoRecover copy failed: ", "자동 복구 저장 실패: ", lang=self._lang)
                + explain_file_error(exc, self._lang).splitlines()[0]
            )
            return None

    def offer_recovery(self, only_for: Path | None = None) -> bool:
        """After a crash: ask what to do with the copies of unsaved work. True if one was opened."""
        for copy in self._recovery.orphans():
            if only_for is not None and (not copy.source or Path(copy.source) != only_for.absolute()):
                continue
            when = time.strftime("%H:%M %d/%m/%Y", time.localtime(copy.saved_at))
            box = QMessageBox(self)
            box.setWindowTitle(self._spec.name)
            box.setIcon(QMessageBox.Icon.Question)
            box.setText(
                tr(
                    f"Lần trước chương trình đã dừng khi '{copy.title}' chưa được lưu.\nCó bản sao lưu lúc {when}. Bạn muốn mở bản này không?",
                    f"The program stopped last time while '{copy.title}' was not saved.\nThere is a copy from {when}. Open it?",
                    f"지난번 '{copy.title}'이(가) 저장되지 않은 상태에서 프로그램이 종료되었습니다.\n{when}에 저장된 사본이 있습니다. 여시겠습니까?",
                    lang=self._lang,
                )
            )
            restore = box.addButton(tr("Mở bản sao lưu", "Open the copy", "사본 열기", lang=self._lang), QMessageBox.ButtonRole.AcceptRole)
            drop = box.addButton(tr("Xóa bản sao lưu", "Delete the copy", "사본 삭제", lang=self._lang), QMessageBox.ButtonRole.DestructiveRole)
            later = box.addButton(tr("Để sau", "Later", "나중에", lang=self._lang), QMessageBox.ButtonRole.RejectRole)
            box.setDefaultButton(restore)
            box.setEscapeButton(later)
            box.exec()
            if box.clickedButton() is drop:
                self._recovery.forget(copy)
                continue
            if box.clickedButton() is not restore:
                continue
            try:
                loaded = self.on_load_file(copy.file) is not False
            except Exception as exc:
                self._report_file_error(tr("Không mở được bản sao lưu", "The copy cannot be opened", "사본을 열 수 없습니다", lang=self._lang), copy.file, exc)
                continue
            if not loaded:
                continue
            # Never written over the original without the user choosing so in "Save as"
            self._current_path = None
            self._recovered_from = Path(copy.source) if copy.source else None
            self.set_dirty(True)
            self.close_backstage()
            if self.perform_autorecover_snapshot() is not None:
                self._recovery.forget(copy)
            return True
        return False

    def _is_interactive(self) -> bool:
        """A person is in front of the window, so questions and messages can be answered."""
        return not (
            self._smoke_mode
            or not self._prompt_unsaved_on_close
            or not self.isVisible()
            or self.testAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen)
            or bool(os.environ.get("PYTEST_CURRENT_TEST"))
        )

    def _report_file_error(self, what: str, path: Path, exc: Exception) -> None:
        if not self._is_interactive():
            raise exc
        QMessageBox.warning(self, self._spec.name, f"{what}:\n{path}\n\n{explain_file_error(exc, self._lang)}")

    def can_write(self, path: Path) -> bool:
        """Old Office and Access formats can only be read, and a PDF is a printout, not the document."""
        suffix = path.suffix.lower()
        return suffix not in (".doc", ".ppt", ".accdb", ".mdb") and (suffix != ".pdf" or ".pdf" in self._spec.extensions)

    def _write_document(self, path: Path) -> bool:
        try:
            return self.on_save_file(path) is not False
        except Exception as exc:
            self._report_file_error(tr("CHƯA LƯU ĐƯỢC tệp", "The file was NOT SAVED", "파일이 저장되지 않았습니다", lang=self._lang), path, exc)
            return False

    def _export_pdf_to(self, path: Path, write: Callable[[Path], None] | None = None) -> bool:
        """Export and look whether a file was really written: the PDF printer of Qt fails without a word."""
        existed = path.exists()
        before = path.stat() if existed else None
        try:
            with open(path, "ab"):
                pass
            (write or self.on_export_pdf)(path)
            after = path.stat() if path.exists() else None
            if after is None or after.st_size == 0 or (before is not None and (after.st_mtime_ns, after.st_size) == (before.st_mtime_ns, before.st_size)):
                raise OSError("no PDF was written")
        except Exception as exc:
            if not existed and path.exists() and path.stat().st_size == 0:
                path.unlink(missing_ok=True)
            self._report_file_error(tr("CHƯA XUẤT ĐƯỢC PDF", "The PDF was NOT EXPORTED", "PDF를 내보내지 못했습니다", lang=self._lang), path, exc)
            return False
        self.status_left.setText(t("status.exported_pdf", lang=self._lang, name=path.name))
        return True

    def _on_autorecover_tick(self) -> None:
        self.perform_autorecover_snapshot()

    def apply_backstage_print_settings(self, printer: Any) -> dict[str, object]:
        """Apply Backstage Print settings (copies, paper, orientation, margins) to ``QPrinter``."""
        cfg = self.backstage.get_print_settings()
        try:
            printer.setCopyCount(max(1, int(cfg.get("copies", 1))))
        except Exception:
            pass
        layout = self._sheet_layout(cfg)
        try:
            printer.setPageSize(layout.pageSize())
            printer.setPageOrientation(layout.orientation())
            printer.setPageMargins(layout.margins(), QPageLayout.Unit.Millimeter)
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
        if self._dirty:
            self._lan_note_change()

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

    # ---- printing

    def print_pages(self, layout: QPageLayout, settings: dict[str, Any]) -> PrintPages | None:
        """The document as pages on the paper of ``layout``. The preview, printers and PDF files all use them."""
        return None

    def _sheet_layout(self, settings: dict[str, Any]) -> QPageLayout:
        return sheet_layout(
            str(settings.get("paper", "a4")).lower(),
            str(settings.get("orientation", "portrait")).lower() == "landscape",
            str(settings.get("margins", "normal")).lower(),
            self._print_paper_filled,
        )

    def _print_job(self, layout: QPageLayout | None = None, options: PrintOptions | None = None) -> PrintJob | None:
        settings = self.backstage.get_print_settings()
        pages = self.print_pages(layout or self._sheet_layout(settings), settings)
        if pages is None or not pages.count:
            return None
        try:
            return PrintJob(pages, options or PrintPage.options(settings))
        except ValueError as exc:
            raise UserFileError(
                tr(
                    f"Không có trang “{exc}”. Tài liệu có {pages.count} trang; ví dụ cách ghi: 1-3, 5",
                    f"There is no page “{exc}”. The document has {pages.count} pages; write for example 1-3, 5",
                    f"“{exc}” 페이지가 없습니다. 문서는 {pages.count}페이지입니다. 예: 1-3, 5",
                    lang=self._lang,
                )
            ) from None

    def render_print_preview_pixmap(self) -> QPixmap | None:
        """The first sheet as it will be printed."""
        self._fill_print_settings()
        job = self._print_job()
        return QPixmap.fromImage(job.picture(0, 520, 560)) if job else None

    def _show_print_page(self) -> None:
        self.backstage.print_page.load_printers()
        self.refresh_print_preview()

    def refresh_print_preview(self) -> None:
        self._preview_timer.stop()
        if not self.backstage.print_page_is_shown():
            return
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            self.backstage.print_page.set_job(self._print_job())
        except Exception as exc:
            self.backstage.print_page.set_job(None, explain_file_error(exc, self._lang))
        finally:
            QApplication.restoreOverrideCursor()

    def _print(self, *, dialog: bool) -> None:
        try:
            self._send_to_printer(dialog=dialog)
        except Exception as exc:
            if not self._is_interactive():
                raise
            QMessageBox.warning(
                self, self._spec.name, tr("CHƯA IN ĐƯỢC", "NOT PRINTED", "인쇄하지 못했습니다", lang=self._lang) + "\n\n" + explain_file_error(exc, self._lang)
            )

    def _send_to_printer(self, *, dialog: bool) -> None:
        settings = self.backstage.get_print_settings()
        job = self._print_job()
        if job is None:
            raise UserFileError(tr("Không có gì để in.", "There is nothing to print.", "인쇄할 내용이 없습니다.", lang=self._lang))
        name = str(settings.get("printer", ""))
        info = QPrinterInfo.printerInfo(name) if name else QPrinterInfo.defaultPrinter()
        printer = QPrinter(QPrinter.PrinterMode.HighResolution) if info.isNull() else QPrinter(info, QPrinter.PrinterMode.HighResolution)
        printer.setDocName(self._current_path.name if self._current_path else self._spec.name)
        job.set_up(printer)
        if dialog:
            before = printer.pageLayout()
            box = QPrintDialog(printer, self)
            box.setOption(QPrintDialog.PrintDialogOption.PrintPageRange, True)
            box.setOption(QPrintDialog.PrintDialogOption.PrintCollateCopies, True)
            box.setMinMax(1, job.pages.count)
            if box.exec() != QDialog.DialogCode.Accepted:
                return
            options = job.options
            if printer.fromPage() > 0:
                options.pages = f"{printer.fromPage()}-{max(printer.fromPage(), printer.toPage() or job.pages.count)}"
            after = printer.pageLayout()
            other_paper = not after.pageSize().isEquivalentTo(before.pageSize()) or after.orientation() != before.orientation()
            own = self._sheet_layout(settings)
            if other_paper and options.per_sheet == 1:
                own.setPageSize(after.pageSize(), QMarginsF(0, 0, 0, 0))
                own.setOrientation(after.orientation())
            job = self._print_job(own, options) or job
        waiting = QProgressDialog(
            tr("Đang in…", "Printing…", "인쇄 중…", lang=self._lang), tr("Dừng", "Stop", "중지", lang=self._lang), 0, len(job), self
        )
        waiting.setWindowTitle(self._spec.name)
        waiting.setWindowModality(Qt.WindowModality.WindowModal)
        waiting.setMinimumDuration(1200)

        def progress(done: int, total: int) -> bool:
            waiting.setMaximum(total)
            waiting.setValue(done)
            return not waiting.wasCanceled()

        try:
            sides = job.send(printer, progress)
        finally:
            waiting.close()
            waiting.deleteLater()
        where = printer.printerName() or name
        if sides:
            self.status_left.setText(
                tr(f"Đã gửi {sides} trang giấy tới {where}", f"Sent {sides} side(s) to {where}", f"{where}(으)로 {sides}면을 보냈습니다", lang=self._lang)
            )
            self.close_backstage()
        else:
            self.status_left.setText(tr("Đã dừng in", "Printing was stopped", "인쇄를 중지했습니다", lang=self._lang))

    def write_pages_pdf(self, path: Path, options: PrintOptions | None = None, *, pages: PrintPages | None = None) -> None:
        """The pages of the print page as a PDF file; without ``options`` all of them, one to a sheet."""
        options = options or PrintOptions()
        job = PrintJob(pages, options) if pages is not None else self._print_job(options=options)
        if not job:
            raise UserFileError(tr("Không có gì để xuất.", "There is nothing to export.", "내보낼 내용이 없습니다.", lang=self._lang))
        writer = QPdfWriter(str(path))  # unlike QPrinter it does not first look for every printer in the network
        writer.setTitle(self._current_path.stem if self._current_path else self._spec.name)
        writer.setCreator(self._spec.name)
        writer.setResolution(600)
        if job.options.gray:
            writer.setColorModel(QPdfWriter.ColorModel.Grayscale)
        job.send(writer)

    def _export_print_pdf(self) -> None:
        """The PDF button of the print page: with the pages and sheets chosen there."""
        options = PrintPage.options(self.backstage.get_print_settings())
        if not options.pages and options.per_sheet == 1 and not options.gray:
            self.export_pdf_dialog()
            return
        self.export_pdf_dialog(write=lambda path: self.write_pages_pdf(path, options))

    def document_paper_mm(self) -> tuple[float, float] | None:
        """Width and height of the paper of the document as it lies, so that printing starts with it. None: unknown."""
        setup = getattr(self, "_page_setup", None)
        if not isinstance(setup, dict):
            return None
        width, height = float(setup.get("width_twips") or 0), float(setup.get("height_twips") or 0)
        return (width * 25.4 / 1440, height * 25.4 / 1440) if width > 0 and height > 0 else None

    def _fill_print_settings(self) -> None:
        """Paper and direction of the document go to the print page; what the user chose there since then stays."""
        paper = self.document_paper_mm()
        if paper is not None and paper != self._print_paper_filled:
            self._print_paper_filled = paper
            self.backstage.set_document_paper(*paper, lang=self._lang)

    def open_backstage(self, section: str | None = None) -> None:
        self._refresh_title()
        self._fill_print_settings()
        if section:
            self.backstage.select_section(section)
        self._root_stack.setCurrentIndex(1)
        if self.backstage.print_page_is_shown():
            self._show_print_page()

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

    def _handle_new_template(self, template_id: str) -> None:
        if not self.confirm_close_if_dirty():
            return
        self._teardown_lan()
        self._current_path = None
        self._read_only = False
        self.lan_banner.setVisible(False)
        self.on_new_template(template_id)
        self._recovered_from = None
        self._recovery.clear()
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
        was_shared = self._lan_hub is not None or self._lan_client is not None
        self._teardown_lan()
        was_read_only, self._read_only = self._read_only, False  # the apps build their editors by it
        try:
            loaded = self.on_load_file(p) is not False
        except Exception as exc:
            loaded = False
            self._report_file_error(tr("Không mở được tệp", "The file cannot be opened", "파일을 열 수 없습니다", lang=self._lang), p, exc)
        if not loaded:
            self._read_only = was_read_only
            if was_shared and self._current_path is not None:
                self._attach_lan_session(self._current_path)
            return
        self.lan_banner.setVisible(False)
        self._recovered_from = None
        self._recovery.clear()
        self._current_path = p
        record_suite_recent_file(self._spec.key, p)
        self.set_dirty(False)
        self.close_backstage()
        self.status_lan.setText("")
        if self._shares_over_lan(p):
            self._attach_lan_session(p)

    def _shares_over_lan(self, path: Path) -> bool:
        return self._support_lan and (is_network_path(path) or os.environ.get("HMS_FORCE_LAN_SHARE") == "1")

    def _after_saving(self, path: Path) -> None:
        self._recovery.clear()
        record_suite_recent_file(self._spec.key, path)
        self.set_dirty(False)
        self.status_left.setText(t("status.saved", lang=self._lang, name=path.name))
        self._lan_tell_saved()

    def save_document(self) -> bool:
        if self._read_only:
            QMessageBox.information(
                self,
                self._spec.name,
                tr("Tài liệu đang ở chế độ Chỉ đọc. Dùng 'Lưu thành...' để lưu bản sao.", "Document is Read-Only. Use 'Save As...' for a copy.", "읽기 전용 문서입니다. 사본을 저장하려면 '다른 이름으로 저장...'을 사용하세요.", lang=self._lang),
            )
            return self.save_document_as() if self._dirty else False
        if self._lan_client is not None:
            return self._save_at_host()
        if self._current_path is None or not self.can_write(self._current_path):
            return self.save_document_as()
        if not self._write_document(self._current_path):
            return False
        self._after_saving(self._current_path)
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
            if not self.can_write(Path(f"x{ext}")):
                continue
            up = ext.lstrip(".").upper()
            parts.append(f"{up} (*{ext})")
        parts.append(tr("Tất cả tệp (*.*)", "All Files (*.*)", "모든 파일 (*.*)", lang=self._lang))
        return ";;".join(parts)

    def save_document_as(self) -> bool:
        flt = self._build_save_filters()
        source = self._current_path or self._recovered_from
        if source is None:
            suggested = ""
        elif self.can_write(source):
            suggested = str(source)
        else:
            suggested = str(source.with_suffix(self._spec.extensions[0]))
        path_str, selected_filter = QFileDialog.getSaveFileName(
            self,
            tr(f"Lưu tệp {self._spec.name}", f"Save {self._spec.name}", f"{self._spec.name} 저장", lang=self._lang),
            suggested,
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
        if p.suffix.lower() == ".pdf" and not self.can_write(p):
            self._export_pdf_to(p)  # a printout: the document itself is still where it was, saved or not
            self.close_backstage()
            return not self._dirty
        if not self.can_write(p):
            p = p.with_name(p.name + self._spec.extensions[0])
        same = self._current_path is not None and os.path.normcase(self._current_path.absolute()) == os.path.normcase(p.absolute())
        if self._lan_client is not None and same:
            return self._save_at_host()  # this file is the host's to write
        holder = read_sidecar_lock(p) if self._support_lan and not (same and self._lan_hub is not None) else None
        if holder is not None and is_lock_alive(holder):
            text = tr(
                f"CHƯA LƯU: máy {holder.host_machine} đang giữ tệp này. Hãy chọn tên khác.",
                f"NOT SAVED: {holder.host_machine} holds this file. Please choose another name.",
                f"저장되지 않음: {holder.host_machine}에서 이 파일을 사용 중입니다. 다른 이름을 선택하세요.",
                lang=self._lang,
            )
            self.status_left.setText(text)
            if self._is_interactive():
                QMessageBox.warning(self, self._spec.name, text)
            return False
        if not self._write_document(p):
            return False
        was_read_only = self._read_only
        moved = not same or was_read_only
        if moved:  # it is a document of its own from here on
            self._teardown_lan()
            self._read_only = False
            self.status_lan.setText("")
            self.lan_banner.setVisible(False)
        self._recovered_from = None
        self._current_path = p
        if was_read_only:  # the apps may have built editors that refuse input: build them anew from the copy
            self._reload_in_place(p)
        self._after_saving(p)
        self.close_backstage()
        if moved and self._shares_over_lan(p):
            self._attach_lan_session(p)
        return True

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls() and self._spec.extensions:
            for url in event.mimeData().urls():
                if url.isLocalFile():
                    suf = Path(url.toLocalFile()).suffix.lower()
                    if suf in (*self._spec.extensions, *self._spec.refused_extensions):
                        event.acceptProposedAction()
                        return
        event.ignore()

    def dropEvent(self, event: QDropEvent) -> None:
        if event.mimeData().hasUrls() and self._spec.extensions:
            allowed = (*self._spec.extensions, *self._spec.refused_extensions)  # the refused ones for the explanation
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
        if not self._dirty:
            return True
        if not force_prompt and not self._is_interactive():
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

    def export_pdf_dialog(self, *, write: Callable[[Path], None] | None = None) -> None:
        default = str(self._current_path.with_suffix(".pdf")) if self._current_path else f"{app_default_doc_title(self._spec, self._lang)}.pdf"
        path_str, _ = QFileDialog.getSaveFileName(self, tr("Xuất PDF", "Export PDF", "PDF 내보내기", lang=self._lang), default, "PDF (*.pdf)")
        if path_str and self._export_pdf_to(Path(path_str), write):
            self.close_backstage()

    def print_document(self) -> None:
        self._fill_print_settings()
        self._print(dialog=True)

    def on_window_closed(self) -> None:
        """The user has answered all questions and the window goes away: let go of files here, not in closeEvent."""

    def closeEvent(self, event: object) -> None:
        if not self.confirm_close_if_dirty():
            event.ignore()  # type: ignore[attr-defined]
            return
        self._autorecover_timer.stop()
        self._teardown_lan()
        self._input_lock.set_engaged(False)
        self._recovery.clear()
        self.on_window_closed()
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
    if args.portable:
        os.environ[PORTABLE_VARIABLE] = "1"  # for the recent files, too, and for programs started from here
    paths = resolve_runtime_paths(app_key)
    if args.lang:
        persist_suite_language(args.lang, paths, persist=False)
    try:
        win = window_factory(paths)
    except Exception as exc:
        if args.smoke or args.profile_boot or os.environ.get("PYTEST_CURRENT_TEST"):
            raise
        QMessageBox.critical(
            None,
            spec.name,
            tr("Chương trình không khởi động được", "The program cannot start", "프로그램을 시작할 수 없습니다")
            + f":\n{paths.data_dir}\n\n{explain_file_error(exc)}",
        )
        return 1
    # Shown first, so that a file that cannot be opened gives a message and not a program that never appears
    win.show()
    if args.file:
        if not win.offer_recovery(only_for=Path(args.file)):
            win.open_document_path(args.file)
    elif not args.smoke:
        win.offer_recovery()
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
