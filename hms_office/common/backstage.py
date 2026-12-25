"""Flat modern Office21 Backstage view shared across HMS-ESUITE applications."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Callable

from PySide6.QtCore import QSignalBlocker, QSize, Qt, Signal
from PySide6.QtWidgets import (
    QComboBox,
    QFormLayout,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QStackedWidget,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from hms_office.branding import app_default_doc_title, app_tagline, get_app_spec, load_suite_recent_files
from hms_office.common.i18n import SUPPORTED_LANGUAGES, get_suite_language, t, tr
from hms_office.common.icons import load_app_icon, load_branding_pixmap
from hms_office.common.theme import OfficeThemePalette, build_palette, ui_font


@dataclass(frozen=True, slots=True)
class BackstageTemplateDef:
    template_id: str
    title: str
    subtitle: str


class OfficeBackstageView(QWidget):
    """Flat modern Backstage screen (Info, New, Open, Save, Save As, Print, Options)."""

    back_requested = Signal()
    new_template_requested = Signal(str)
    open_dialog_requested = Signal()
    open_recent_requested = Signal(str)
    save_requested = Signal()
    save_as_requested = Signal()
    export_pdf_requested = Signal()
    print_requested = Signal()
    theme_changed = Signal(str)
    autorecover_changed = Signal(int)
    language_changed = Signal(str)

    def __init__(
        self,
        app_key: str,
        *,
        templates: tuple[BackstageTemplateDef, ...] = (),
        palette: OfficeThemePalette | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._spec = get_app_spec(app_key)
        self._pal = palette or build_palette(app_key, "colorful")
        self._custom_templates = templates
        self._templates = self._resolve_templates(templates, get_suite_language())
        self._nav_buttons: list[QToolButton] = []
        self._last_title = app_default_doc_title(self._spec)
        self._last_path: str | None = None
        self._last_details = ""

        root = QHBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # Left navigation rail
        self.rail = QWidget(self)
        self.rail.setFixedWidth(190)
        rl = QVBoxLayout(self.rail)
        rl.setContentsMargins(10, 14, 10, 14)
        rl.setSpacing(4)

        self.back_btn = QToolButton(self.rail)
        self.back_btn.setText(t("bs.back"))
        self.back_btn.setFixedHeight(34)
        self.back_btn.setFont(ui_font(10, bold=True))
        self.back_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.back_btn.clicked.connect(self.back_requested)
        rl.addWidget(self.back_btn)
        rl.addSpacing(8)

        self._nav_keys = (
            "bs.nav.info",
            "bs.nav.new",
            "bs.nav.open",
            "bs.nav.save",
            "bs.nav.save_as",
            "bs.nav.print",
            "bs.nav.options",
        )
        for idx, nkey in enumerate(self._nav_keys):
            nb = QToolButton(self.rail)
            nb.setText(t(nkey))
            nb.setCheckable(True)
            nb.setFixedHeight(34)
            nb.setFont(ui_font(9))
            nb.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            nb.clicked.connect(lambda _c=False, i=idx: self._on_nav(i))
            rl.addWidget(nb)
            self._nav_buttons.append(nb)

        rl.addStretch(1)
        root.addWidget(self.rail)

        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.stack = QStackedWidget(scroll)
        scroll.setWidget(self.stack)
        root.addWidget(scroll, 1)

        self._build_info_page()
        self._build_new_page()
        self._build_open_page()
        self._save_lbl, self._save_desc, self._save_btn = self._build_action_page(
            t("bs.save_h"), t("bs.save_d"), t("bs.save_b"), self.save_requested
        )
        self._saveas_lbl, self._saveas_desc, self._saveas_btn = self._build_action_page(
            t("bs.saveas_h"), t("bs.saveas_d"), t("bs.saveas_b"), self.save_as_requested
        )
        self._build_print_page()
        self._build_options_page()

        self.apply_palette(self._pal)
        self._on_nav(0)

    def _resolve_templates(self, templates: tuple[BackstageTemplateDef, ...], lang: str) -> tuple[BackstageTemplateDef, ...]:
        if templates:
            return templates
        return (
            BackstageTemplateDef(
                "blank",
                t("bs.blank_title", lang=lang),
                t("bs.blank_sub", lang=lang, title=app_default_doc_title(self._spec, lang)),
            ),
        )

    def _on_nav(self, idx: int) -> None:
        if idx == 3:
            self.save_requested.emit()
            return
        if idx == 4:
            self.save_as_requested.emit()
            return
        for i, nb in enumerate(self._nav_buttons):
            nb.setChecked(i == idx)
        self.stack.setCurrentIndex(idx)
        if idx == 2:
            self.refresh_recent()

    def _build_info_page(self) -> None:
        w = QWidget()
        vl = QVBoxLayout(w)
        vl.setContentsMargins(28, 24, 28, 24)
        vl.setSpacing(12)
        hdr = QHBoxLayout()
        ico = QLabel()
        ico.setPixmap(load_app_icon(self._spec.key).pixmap(QSize(44, 44)))
        hdr.addWidget(ico)
        self._info_title_lbl = QLabel(
            f"<b>{self._spec.name}</b><br><span style='color:{self._pal.text_subtle}'>{app_tagline(self._spec)}</span>"
        )
        self._info_title_lbl.setFont(ui_font(12))
        hdr.addWidget(self._info_title_lbl, 1)
        vl.addLayout(hdr)
        self.info_meta = QLabel("")
        self.info_meta.setWordWrap(True)
        vl.addWidget(self.info_meta)
        vl.addStretch(1)
        self.stack.addWidget(w)

    def _build_new_page(self) -> None:
        w = QWidget()
        vl = QVBoxLayout(w)
        vl.setContentsMargins(28, 24, 28, 24)
        vl.setSpacing(12)
        self._new_heading = QLabel(t("bs.new_heading"))
        self._new_heading.setFont(ui_font(13, bold=True))
        vl.addWidget(self._new_heading)
        self._tpl_grid = QGridLayout()
        self._tpl_grid.setSpacing(12)
        self._populate_templates_grid()
        vl.addLayout(self._tpl_grid)
        vl.addStretch(1)
        self.stack.addWidget(w)

    def _populate_templates_grid(self) -> None:
        while self._tpl_grid.count():
            item = self._tpl_grid.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
        for idx, tpl in enumerate(self._templates):
            card = QPushButton(f"{tpl.title}\n\n{tpl.subtitle}")
            card.setObjectName("BsTemplateTile")
            card.setCursor(Qt.CursorShape.PointingHandCursor)
            card.setFixedSize(220, 114)
            card.clicked.connect(lambda _c=False, tid=tpl.template_id: self.new_template_requested.emit(tid))
            self._tpl_grid.addWidget(card, idx // 3, idx % 3)

    def _build_open_page(self) -> None:
        w = QWidget()
        vl = QVBoxLayout(w)
        vl.setContentsMargins(28, 24, 28, 24)
        vl.setSpacing(10)
        top = QHBoxLayout()
        self._open_heading = QLabel(t("bs.recent_heading"))
        self._open_heading.setFont(ui_font(13, bold=True))
        top.addWidget(self._open_heading)
        top.addStretch(1)
        self._browse_btn = QPushButton(t("bs.browse"))
        self._browse_btn.setObjectName("BsPrimaryBtn")
        self._browse_btn.setProperty("accent", True)
        self._browse_btn.clicked.connect(self.open_dialog_requested)
        top.addWidget(self._browse_btn)
        vl.addLayout(top)
        self.recent_list = QListWidget()
        self.recent_list.setObjectName("BsRecentList")
        self.recent_list.itemDoubleClicked.connect(lambda item: self.open_recent_requested.emit(str(item.data(Qt.ItemDataRole.UserRole))))
        vl.addWidget(self.recent_list, 1)
        self.stack.addWidget(w)

    def _build_action_page(self, heading: str, desc: str, btn_text: str, sig: Signal) -> tuple[QLabel, QLabel, QPushButton]:
        w = QWidget()
        vl = QVBoxLayout(w)
        vl.setContentsMargins(28, 24, 28, 24)
        vl.setSpacing(12)
        card = QFrame(w)
        card.setObjectName("BsCard")
        card.setMaximumWidth(560)
        cl = QVBoxLayout(card)
        cl.setContentsMargins(20, 18, 20, 18)
        cl.setSpacing(10)
        lbl = QLabel(heading, card)
        lbl.setFont(ui_font(13, bold=True))
        cl.addWidget(lbl)
        dlbl = QLabel(desc, card)
        dlbl.setWordWrap(True)
        cl.addWidget(dlbl)
        btn = QPushButton(btn_text, card)
        btn.setObjectName("BsPrimaryBtn")
        btn.setProperty("accent", True)
        btn.setFixedWidth(190)
        btn.clicked.connect(sig)
        cl.addWidget(btn)
        vl.addWidget(card)
        vl.addStretch(1)
        self.stack.addWidget(w)
        return lbl, dlbl, btn

    def _enhance_info_page(self) -> None:
        info_page = self.stack.widget(0)
        if info_page is None:
            return
        vl = info_page.layout()
        if vl is None:
            return
        if vl.count() > 0 and vl.itemAt(vl.count() - 1).spacerItem() is not None:
            vl.takeAt(vl.count() - 1)
        cols = QHBoxLayout()
        cols.setSpacing(18)

        # Left column: Quick Actions
        act_col = QVBoxLayout()
        act_col.setSpacing(8)
        self._info_actions_hdr = QLabel(t("bs.info_actions"), info_page)
        self._info_actions_hdr.setFont(ui_font(11, bold=True))
        act_col.addWidget(self._info_actions_hdr)

        self._info_save_tile = QPushButton(t("bs.save_b"), info_page)
        self._info_save_tile.setObjectName("BsActionTile")
        self._info_save_tile.setCursor(Qt.CursorShape.PointingHandCursor)
        self._info_save_tile.setFixedSize(260, 44)
        self._info_save_tile.clicked.connect(self.save_requested)
        act_col.addWidget(self._info_save_tile)

        self._info_saveas_tile = QPushButton(t("bs.saveas_b"), info_page)
        self._info_saveas_tile.setObjectName("BsActionTile")
        self._info_saveas_tile.setCursor(Qt.CursorShape.PointingHandCursor)
        self._info_saveas_tile.setFixedSize(260, 44)
        self._info_saveas_tile.clicked.connect(self.save_as_requested)
        act_col.addWidget(self._info_saveas_tile)

        self._info_pdf_tile = QPushButton(t("bs.pdf_b"), info_page)
        self._info_pdf_tile.setObjectName("BsActionTile")
        self._info_pdf_tile.setCursor(Qt.CursorShape.PointingHandCursor)
        self._info_pdf_tile.setFixedSize(260, 44)
        self._info_pdf_tile.clicked.connect(self.export_pdf_requested)
        act_col.addWidget(self._info_pdf_tile)

        self._info_print_tile = QPushButton(t("bs.nav.print"), info_page)
        self._info_print_tile.setObjectName("BsActionTile")
        self._info_print_tile.setCursor(Qt.CursorShape.PointingHandCursor)
        self._info_print_tile.setFixedSize(260, 44)
        self._info_print_tile.clicked.connect(lambda: self.select_section("print"))
        act_col.addWidget(self._info_print_tile)
        act_col.addStretch(1)
        cols.addLayout(act_col)

        # Right column: Structured Document Properties Card
        prop_card = QFrame(info_page)
        prop_card.setObjectName("BsCard")
        pl = QVBoxLayout(prop_card)
        pl.setContentsMargins(16, 14, 16, 14)
        pl.setSpacing(8)
        self._info_props_hdr = QLabel(t("bs.info_props"), prop_card)
        self._info_props_hdr.setFont(ui_font(11, bold=True))
        pl.addWidget(self._info_props_hdr)

        pform = QFormLayout()
        pform.setSpacing(6)
        self._info_lbl_app_k = QLabel(t("bs.info_app_type"), prop_card)
        self._info_val_app = QLabel(self._spec.name, prop_card)
        self._info_lbl_status_k = QLabel(t("bs.info_status"), prop_card)
        self.info_prop_status_val = QLabel(t("bs.info_clean"), prop_card)
        self._info_lbl_lan_k = QLabel(t("bs.info_lan"), prop_card)
        self.info_prop_lan_val = QLabel(t("bs.info_lan_local"), prop_card)
        pform.addRow(self._info_lbl_app_k, self._info_val_app)
        pform.addRow(self._info_lbl_status_k, self.info_prop_status_val)
        pform.addRow(self._info_lbl_lan_k, self.info_prop_lan_val)
        pl.addLayout(pform)
        self.info_meta.setParent(prop_card)
        self.info_meta.setStyleSheet("padding-top: 6px;")
        pl.addWidget(self.info_meta)
        pl.addStretch(1)
        cols.addWidget(prop_card, 1, Qt.AlignmentFlag.AlignTop)

        vl.addLayout(cols)
        vl.addStretch(1)

    def _build_print_page(self) -> None:
        self._enhance_info_page()
        w = QWidget()
        vl = QVBoxLayout(w)
        vl.setContentsMargins(24, 20, 24, 20)
        vl.setSpacing(12)
        self._print_heading = QLabel(t("bs.print_h"))
        self._print_heading.setFont(ui_font(13, bold=True))
        vl.addWidget(self._print_heading)

        split = QHBoxLayout()
        split.setSpacing(18)
        left_panel = QWidget(w)
        left_panel.setFixedWidth(330)
        ll = QVBoxLayout(left_panel)
        ll.setContentsMargins(0, 0, 0, 0)
        ll.setSpacing(10)

        top_row = QHBoxLayout()
        top_row.setSpacing(10)
        self._print_now_btn = QPushButton(t("bs.print_now"), left_panel)
        self._print_now_btn.setObjectName("BsPrimaryBtn")
        self._print_now_btn.setProperty("accent", True)
        self._print_now_btn.setFixedSize(118, 46)
        self._print_now_btn.clicked.connect(self.print_requested)
        top_row.addWidget(self._print_now_btn)

        cp_col = QVBoxLayout()
        cp_col.setSpacing(2)
        self._print_copies_lbl = QLabel(t("bs.print_copies"), left_panel)
        self.print_copies_spin = QSpinBox(left_panel)
        self.print_copies_spin.setRange(1, 99)
        self.print_copies_spin.setValue(1)
        self.print_copies_spin.setFixedHeight(28)
        cp_col.addWidget(self._print_copies_lbl)
        cp_col.addWidget(self.print_copies_spin)
        top_row.addLayout(cp_col, 1)
        ll.addLayout(top_row)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        self._print_btn = QPushButton(t("bs.print_b"), left_panel)
        self._print_btn.clicked.connect(self.print_requested)
        self._pdf_btn = QPushButton(t("bs.pdf_b"), left_panel)
        self._pdf_btn.clicked.connect(self.export_pdf_requested)
        btn_row.addWidget(self._print_btn, 1)
        btn_row.addWidget(self._pdf_btn, 1)
        ll.addLayout(btn_row)

        cfg_card = QFrame(left_panel)
        cfg_card.setObjectName("BsCard")
        cform = QFormLayout(cfg_card)
        cform.setContentsMargins(12, 12, 12, 12)
        cform.setSpacing(8)
        cform.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.ExpandingFieldsGrow)
        self._print_paper_lbl = QLabel(t("bs.print_paper"), cfg_card)
        self.print_paper_combo = QComboBox(cfg_card)
        self.print_paper_combo.setMinimumWidth(195)
        self.print_paper_combo.addItem("A4 (210 × 297 mm)", "a4")
        self.print_paper_combo.addItem("Letter (8.5 × 11 in)", "letter")
        self.print_paper_combo.addItem("A5 (148 × 210 mm)", "a5")
        cform.addRow(self._print_paper_lbl, self.print_paper_combo)

        self._print_orient_lbl = QLabel(t("bs.print_orient"), cfg_card)
        self.print_orient_combo = QComboBox(cfg_card)
        self.print_orient_combo.setMinimumWidth(195)
        self.print_orient_combo.addItem(t("bs.print_portrait"), "portrait")
        self.print_orient_combo.addItem(t("bs.print_landscape"), "landscape")
        cform.addRow(self._print_orient_lbl, self.print_orient_combo)

        self._print_margins_lbl = QLabel(t("bs.print_margins"), cfg_card)
        self.print_margins_combo = QComboBox(cfg_card)
        self.print_margins_combo.setMinimumWidth(195)
        self.print_margins_combo.addItem(t("bs.print_margin_normal"), "normal")
        self.print_margins_combo.addItem(t("bs.print_margin_narrow"), "narrow")
        self.print_margins_combo.addItem(t("bs.print_margin_wide"), "wide")
        cform.addRow(self._print_margins_lbl, self.print_margins_combo)
        ll.addWidget(cfg_card)
        ll.addStretch(1)
        split.addWidget(left_panel)

        preview_host = QFrame(w)
        preview_host.setObjectName("BsPreviewHost")
        pl = QVBoxLayout(preview_host)
        pl.setContentsMargins(14, 14, 14, 12)
        pl.setSpacing(8)
        self.print_preview_label = QLabel(t("bs.print_preview"), preview_host)
        self.print_preview_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        pl.addWidget(self.print_preview_label, 1)
        self._print_preview_cap = QLabel(t("bs.print_preview"), preview_host)
        self._print_preview_cap.setAlignment(Qt.AlignmentFlag.AlignCenter)
        pl.addWidget(self._print_preview_cap)
        split.addWidget(preview_host, 1)

        vl.addLayout(split, 1)
        self.stack.addWidget(w)

    def _build_options_page(self) -> None:
        w = QWidget()
        vl = QVBoxLayout(w)
        vl.setContentsMargins(28, 24, 28, 24)
        vl.setSpacing(12)
        self._opt_heading = QLabel(t("bs.opt_h", name=self._spec.name))
        self._opt_heading.setFont(ui_font(13, bold=True))
        vl.addWidget(self._opt_heading)

        card = QFrame(w)
        card.setObjectName("BsCard")
        card.setMaximumWidth(620)
        cl = QVBoxLayout(card)
        cl.setContentsMargins(18, 16, 18, 16)
        form = QFormLayout()
        form.setSpacing(10)

        self.lang_combo = QComboBox(card)
        self.lang_combo.setMinimumWidth(240)
        for code, label in SUPPORTED_LANGUAGES:
            self.lang_combo.addItem(label, code)
        with QSignalBlocker(self.lang_combo):
            idx = self.lang_combo.findData(get_suite_language())
            if idx >= 0:
                self.lang_combo.setCurrentIndex(idx)
        self.lang_combo.currentIndexChanged.connect(
            lambda _i: self.language_changed.emit(str(self.lang_combo.currentData() or "vi"))
        )
        self._opt_lang_lbl = QLabel(t("bs.opt_lang"), card)
        form.addRow(self._opt_lang_lbl, self.lang_combo)

        self.theme_combo = QComboBox(card)
        self.theme_combo.setMinimumWidth(240)
        self.theme_combo.addItem(t("bs.theme.colorful"), "colorful")
        self.theme_combo.addItem(t("bs.theme.white"), "white")
        self.theme_combo.addItem(t("bs.theme.dark"), "dark")
        self.theme_combo.currentIndexChanged.connect(
            lambda _i: self.theme_changed.emit(str(self.theme_combo.currentData()))
        )
        self._opt_theme_lbl = QLabel(t("bs.opt_theme"), card)
        form.addRow(self._opt_theme_lbl, self.theme_combo)

        self.autorecover_spin = QSpinBox(card)
        self.autorecover_spin.setRange(1, 120)
        self.autorecover_spin.setValue(10)
        self.autorecover_spin.setMinimumWidth(140)
        self.autorecover_spin.setSuffix(t("bs.opt_minutes"))
        self.autorecover_spin.valueChanged.connect(self.autorecover_changed)
        self._opt_auto_lbl = QLabel(t("bs.opt_autosave"), card)
        form.addRow(self._opt_auto_lbl, self.autorecover_spin)
        cl.addLayout(form)
        vl.addWidget(card)
        vl.addStretch(1)
        self.stack.addWidget(w)

    def get_print_settings(self) -> dict[str, object]:
        """Return currently selected Backstage Print settings (copies, paper, orientation, margins)."""
        return {
            "copies": int(self.print_copies_spin.value()),
            "paper": str(self.print_paper_combo.currentData() or "a4"),
            "orientation": str(self.print_orient_combo.currentData() or "portrait"),
            "margins": str(self.print_margins_combo.currentData() or "normal"),
        }

    def set_document_paper(self, width_mm: float, height_mm: float, *, lang: str | None = None) -> None:
        """Start the print page with the paper of the document."""
        combo = self.print_paper_combo
        old = combo.findData("document")
        if old >= 0:
            combo.removeItem(old)
        short, long = sorted((width_mm, height_mm))
        known = {"a4": (210.0, 297.0), "letter": (215.9, 279.4), "a5": (148.0, 210.0)}
        key = next((k for k, (s, g) in known.items() if abs(s - short) < 2 and abs(g - long) < 2), "document")
        if key == "document":
            combo.addItem(tr("Theo tài liệu", "As in the document", "문서와 동일", lang=lang) + f" ({short:.0f} × {long:.0f} mm)", key)
        combo.setCurrentIndex(combo.findData(key))
        self.print_orient_combo.setCurrentIndex(self.print_orient_combo.findData("landscape" if width_mm > height_mm else "portrait"))

    def hide_sections(self, *names: str) -> None:
        """For a window without documents of its own."""
        for button, key in zip(self._nav_buttons, self._nav_keys):
            button.setVisible(key.rpartition(".")[2] not in names)
        self._info_save_tile.setVisible("save" not in names)
        self._info_saveas_tile.setVisible("save_as" not in names)
        self._info_pdf_tile.setVisible("save_as" not in names)
        self._info_print_tile.setVisible("print" not in names)

    def set_theme_value(self, theme_name: str) -> None:
        with QSignalBlocker(self.theme_combo):
            idx = self.theme_combo.findData((theme_name or "colorful").strip().lower())
            if idx >= 0:
                self.theme_combo.setCurrentIndex(idx)

    def set_autorecover_value(self, minutes: int) -> None:
        with QSignalBlocker(self.autorecover_spin):
            self.autorecover_spin.setValue(max(1, min(120, int(minutes))))

    def select_section(self, nav_key: str) -> None:
        key = nav_key.strip().lower()
        for idx, k in enumerate(self._nav_keys):
            if k.split(".")[-1] == key or k == key:
                for nb in self._nav_buttons:
                    nb.setChecked(False)
                self._nav_buttons[idx].setChecked(True)
                self.stack.setCurrentIndex(idx)
                return

    def set_print_preview_pixmap(self, pixmap) -> None:
        if pixmap is None or pixmap.isNull():
            self.print_preview_label.setText(t("bs.print_preview"))
            return
        scaled = pixmap.scaled(520, 560, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
        self.print_preview_label.setPixmap(scaled)

    def apply_language(self, lang: str, *, templates: tuple[BackstageTemplateDef, ...] = ()) -> None:
        self.back_btn.setText(t("bs.back", lang=lang))
        for nb, nkey in zip(self._nav_buttons, self._nav_keys):
            nb.setText(t(nkey, lang=lang))
        self._info_title_lbl.setText(
            f"<b>{self._spec.name}</b><br><span style='color:{self._pal.text_subtle}'>{app_tagline(self._spec, lang)}</span>"
        )
        self._info_actions_hdr.setText(t("bs.info_actions", lang=lang))
        self._info_save_tile.setText(t("bs.save_b", lang=lang))
        self._info_saveas_tile.setText(t("bs.saveas_b", lang=lang))
        self._info_pdf_tile.setText(t("bs.pdf_b", lang=lang))
        self._info_print_tile.setText(t("bs.nav.print", lang=lang))
        self._info_props_hdr.setText(t("bs.info_props", lang=lang))
        self._info_lbl_app_k.setText(t("bs.info_app_type", lang=lang))
        self._info_lbl_status_k.setText(t("bs.info_status", lang=lang))
        self._info_lbl_lan_k.setText(t("bs.info_lan", lang=lang))

        self._templates = self._resolve_templates(templates or self._custom_templates, lang)
        self._new_heading.setText(t("bs.new_heading", lang=lang))
        self._populate_templates_grid()
        self._open_heading.setText(t("bs.recent_heading", lang=lang))
        self._browse_btn.setText(t("bs.browse", lang=lang))
        self._save_lbl.setText(t("bs.save_h", lang=lang))
        self._save_desc.setText(t("bs.save_d", lang=lang))
        self._save_btn.setText(t("bs.save_b", lang=lang))
        self._saveas_lbl.setText(t("bs.saveas_h", lang=lang))
        self._saveas_desc.setText(t("bs.saveas_d", lang=lang))
        self._saveas_btn.setText(t("bs.saveas_b", lang=lang))

        self._print_heading.setText(t("bs.print_h", lang=lang))
        self._print_now_btn.setText(t("bs.print_now", lang=lang))
        self._print_copies_lbl.setText(t("bs.print_copies", lang=lang))
        self._print_btn.setText(t("bs.print_b", lang=lang))
        self._pdf_btn.setText(t("bs.pdf_b", lang=lang))
        self._print_paper_lbl.setText(t("bs.print_paper", lang=lang))
        self._print_orient_lbl.setText(t("bs.print_orient", lang=lang))
        self._print_margins_lbl.setText(t("bs.print_margins", lang=lang))
        self._print_preview_cap.setText(t("bs.print_preview", lang=lang))
        with QSignalBlocker(self.print_orient_combo):
            cur_o = self.print_orient_combo.currentData() or "portrait"
            self.print_orient_combo.clear()
            self.print_orient_combo.addItem(t("bs.print_portrait", lang=lang), "portrait")
            self.print_orient_combo.addItem(t("bs.print_landscape", lang=lang), "landscape")
            oi = self.print_orient_combo.findData(cur_o)
            if oi >= 0:
                self.print_orient_combo.setCurrentIndex(oi)
        with QSignalBlocker(self.print_margins_combo):
            cur_m = self.print_margins_combo.currentData() or "normal"
            self.print_margins_combo.clear()
            self.print_margins_combo.addItem(t("bs.print_margin_normal", lang=lang), "normal")
            self.print_margins_combo.addItem(t("bs.print_margin_narrow", lang=lang), "narrow")
            self.print_margins_combo.addItem(t("bs.print_margin_wide", lang=lang), "wide")
            mi = self.print_margins_combo.findData(cur_m)
            if mi >= 0:
                self.print_margins_combo.setCurrentIndex(mi)

        self._opt_heading.setText(t("bs.opt_h", lang=lang, name=self._spec.name))
        self._opt_lang_lbl.setText(t("bs.opt_lang", lang=lang))
        self._opt_theme_lbl.setText(t("bs.opt_theme", lang=lang))
        self._opt_auto_lbl.setText(t("bs.opt_autosave", lang=lang))
        self.autorecover_spin.setSuffix(t("bs.opt_minutes", lang=lang))
        with QSignalBlocker(self.lang_combo):
            idx = self.lang_combo.findData(lang)
            if idx >= 0:
                self.lang_combo.setCurrentIndex(idx)
        with QSignalBlocker(self.theme_combo):
            cur = self.theme_combo.currentIndex()
            self.theme_combo.setItemText(0, t("bs.theme.colorful", lang=lang))
            self.theme_combo.setItemText(1, t("bs.theme.white", lang=lang))
            self.theme_combo.setItemText(2, t("bs.theme.dark", lang=lang))
            if cur >= 0:
                self.theme_combo.setCurrentIndex(cur)
        self.set_document_summary(self._last_title, self._last_path, self._last_details)

    def refresh_recent(self) -> None:
        self.recent_list.clear()
        for entry in load_suite_recent_files():
            if entry.get("app") == self._spec.key:
                path = str(entry.get("path", ""))
                pin_prefix = "📌 " if entry.get("pinned") else ""
                item = QListWidgetItem(f"{pin_prefix}{entry.get('title', path)} — {path}")
                item.setData(Qt.ItemDataRole.UserRole, path)
                self.recent_list.addItem(item)

    def set_document_summary(
        self,
        title: str,
        path: str | None,
        details: str = "",
        *,
        dirty: bool = False,
        lan_text: str = "",
        lang: str | None = None,
    ) -> None:
        self._last_title = title
        self._last_path = path
        self._last_details = details
        loc = path or t("bs.doc_unsaved", lang=lang)
        extra = f"\n{details}" if details else ""
        self.info_meta.setText(t("bs.doc_summary", lang=lang, title=title, loc=loc) + extra)
        self.info_prop_status_val.setText(t("bs.info_dirty" if dirty else "bs.info_clean", lang=lang))
        self.info_prop_lan_val.setText(lan_text or t("bs.info_lan_local", lang=lang))

    def apply_palette(self, pal: OfficeThemePalette) -> None:
        self._pal = pal
        self.rail.setObjectName("OfficeBackstageRail")
        self.stack.setObjectName("OfficeBackstageStack")
        rail_bg = pal.ribbon_header_bg if pal.is_dark else pal.accent
        rail_hover = pal.ribbon_header_hover if pal.is_dark else pal.accent_dark
        self.rail.setStyleSheet(
            f"QWidget#OfficeBackstageRail {{ background: {rail_bg}; color: #FFFFFF; border: none; }}"
            f"QToolButton {{ border: none; border-radius: 0px; color: #FFFFFF; background: transparent; text-align: left; padding: 8px 18px; font-size: 10pt; }}"
            f"QToolButton:hover {{ background: {rail_hover}; }}"
            f"QToolButton:checked {{ background: {rail_hover}; font-weight: 600; border-left: 4px solid #FFFFFF; }}"
        )
        card_bg = "#2B2D31" if pal.is_dark else "#FFFFFF"
        prev_bg = "#1E2024" if pal.is_dark else "#E5E7EB"
        self.stack.setStyleSheet(
            f"QStackedWidget#OfficeBackstageStack {{ background: {pal.ribbon_body_bg}; color: {pal.text_primary}; }}"
            f"QLabel {{ color: {pal.text_primary}; background: transparent; }}"
            f"QFrame#BsCard {{ background: {card_bg}; border: 1px solid {pal.control_border}; border-radius: 5px; }}"
            f"QFrame#BsPreviewHost {{ background: {prev_bg}; border: 1px solid {pal.control_border}; border-radius: 5px; }}"
            f"QPushButton#BsPrimaryBtn {{ background: {pal.accent}; color: #FFFFFF; border: 1px solid {pal.accent_dark}; border-radius: 3px; font-weight: 600; padding: 6px 14px; }}"
            f"QPushButton#BsPrimaryBtn:hover {{ background: {pal.accent_dark}; }}"
            f"QPushButton#BsActionTile {{ background: {card_bg}; color: {pal.text_primary}; border: 1px solid {pal.control_border}; border-radius: 4px; text-align: left; padding: 6px 12px; font-weight: 500; }}"
            f"QPushButton#BsActionTile:hover {{ background: {pal.accent_tint}; border-color: {pal.accent}; }}"
            f"QPushButton#BsTemplateTile {{ background: {card_bg}; color: {pal.text_primary}; border: 1px solid {pal.control_border}; border-top: 4px solid {pal.accent}; border-radius: 5px; padding: 10px 12px; text-align: left; }}"
            f"QPushButton#BsTemplateTile:hover {{ background: {pal.accent_tint}; border-color: {pal.accent}; }}"
            f"QListWidget#BsRecentList {{ background: {card_bg}; color: {pal.text_primary}; border: 1px solid {pal.control_border}; border-radius: 4px; }}"
        )
