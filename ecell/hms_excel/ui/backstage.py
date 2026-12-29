"""Office16 File Backstage view (Info, New, Open, Save, Print, Options, Close)."""

from __future__ import annotations

from pathlib import Path
from typing import Callable

from PySide6.QtCore import QSignalBlocker, QSize, Qt, Signal
from PySide6.QtGui import QDoubleValidator, QFont, QIcon, QKeyEvent, QPixmap
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QFormLayout,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSpinBox,
    QStackedWidget,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge, coord_to_a1
from hms_excel.i18n import SUPPORTED_LANGUAGES, get_language, normalize_language, t, tr
from hms_excel.ui.dialogs.print_preview_dialog import PrintPreviewWidget
from hms_excel.ui.print_engine import PAGE_MARGIN_PRESETS
from hms_excel.ui.icon_engine import (
    branding_asset_path,
    create_hero_banner,
    render_command_icon,
    render_svg_pixmap,
)
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    EXCEL_GREEN,
    EXCEL_GREEN_DARK,
    EXCEL_GREEN_TINT,
    GRID_BG_COLOR,
    GRID_LINE_COLOR,
    HEADER_BG_COLOR,
    SUBTLE_TEXT_COLOR,
    UI_FONT_FAMILY,
    UI_FONT_PT,
)
from hms_excel.ui.window_chrome import TitleBarDragController, WindowCaptionButtons


class _RecentWorkbooksList(QListWidget):
    """Recent workbooks list emitting ``open_path`` once per click or Enter press."""

    open_path = Signal(str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.itemClicked.connect(self._emit_item)

    def _emit_item(self, item: QListWidgetItem | None) -> None:
        if item is None:
            return
        path = item.data(Qt.ItemDataRole.UserRole) or item.text()
        if isinstance(path, str) and path:
            self.open_path.emit(path)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self._emit_item(self.currentItem())
            event.accept()
            return
        super().keyPressEvent(event)


class BackstageView(QWidget):
    """Office16 green-rail File Backstage view wired to ``WorkbookBridge``."""

    back_requested = Signal()
    recalculate_requested = Signal()
    show_gridlines_toggled = Signal(bool)
    show_headings_toggled = Signal(bool)
    show_formula_bar_toggled = Signal(bool)
    office_theme_changed = Signal(str)
    language_changed = Signal(str)
    trusted_macros_toggled = Signal(bool)
    external_webservice_toggled = Signal(bool)
    autorecover_toggled = Signal(bool)
    autorecover_interval_changed = Signal(int)
    new_workbook_requested = Signal()
    new_from_template_requested = Signal(str)
    open_requested = Signal()
    import_csv_requested = Signal()
    open_file_requested = Signal(str)
    save_requested = Signal()
    save_as_requested = Signal()
    export_csv_requested = Signal()
    protect_sheet_requested = Signal()
    protect_workbook_requested = Signal()
    encrypt_workbook_requested = Signal()
    allow_edit_ranges_requested = Signal()
    page_setup_requested = Signal()
    automation_console_requested = Signal()
    vba_inspector_requested = Signal()
    xll_manager_requested = Signal()
    recalc_diagnostics_requested = Signal()
    inspect_document_requested = Signal()
    digital_signatures_requested = Signal()
    coauthor_requested = Signal()
    accessibility_requested = Signal()
    close_requested = Signal()
    window_minimize_requested = Signal()
    window_maximize_requested = Signal()
    window_close_requested = Signal()

    _SECTIONS = ("Info", "New", "Open", "Save", "Print", "Options", "Close")

    def __init__(
        self,
        bridge: WorkbookBridge,
        parent: QWidget | None = None,
        *,
        storage_mode_text: str | None = None,
        lang: str | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._storage_mode_text = storage_mode_text
        self._lang: str = normalize_language(lang or get_language())
        self._tr_updaters: list[Callable[[str], None]] = []
        self._nav_buttons: dict[str, QToolButton] = {}
        self._nav_group = QButtonGroup(self)
        self._nav_group.setExclusive(True)

        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)

        root = QHBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        self._rail = QFrame(self)
        self._rail.setFixedWidth(180)
        rail = self._rail
        rail_layout = QVBoxLayout(rail)
        rail_layout.setContentsMargins(0, 10, 0, 12)
        rail_layout.setSpacing(2)

        brand_row = QWidget(rail)
        brand_row.setStyleSheet("background: transparent;")
        brand_lay = QHBoxLayout(brand_row)
        brand_lay.setContentsMargins(16, 4, 12, 10)
        brand_lay.setSpacing(8)
        self.brand_logo_label = QLabel(brand_row)
        self.brand_logo_label.setFixedSize(28, 28)
        brand_lay.addWidget(self.brand_logo_label)
        brand_text_col = QVBoxLayout()
        brand_text_col.setContentsMargins(0, 0, 0, 0)
        brand_text_col.setSpacing(0)
        self._brand_title_lbl = QLabel("HMS-ECELL", brand_row)
        self._brand_title_lbl.setStyleSheet("color: #FFFFFF; font-weight: 700; font-size: 10.5pt; background: transparent;")
        self._brand_sub_lbl = QLabel(t("bs.subtitle", lang=self._lang), brand_row)
        self._brand_sub_lbl.setStyleSheet("color: #C7D2FE; font-size: 7.5pt; background: transparent;")
        brand_text_col.addWidget(self._brand_title_lbl)
        brand_text_col.addWidget(self._brand_sub_lbl)
        brand_lay.addLayout(brand_text_col, 1)
        rail_layout.addWidget(brand_row)

        self.back_btn = QToolButton(rail)
        self.back_btn.setObjectName("backstage_back_btn")
        self.back_btn.setText(t("bs.back", lang=self._lang))
        self.back_btn.setToolTip(t("bs.back_tip", lang=self._lang))
        self.back_btn.setFixedHeight(38)
        self.back_btn.clicked.connect(self.back_requested.emit)
        rail_layout.addWidget(self.back_btn)
        rail_layout.addSpacing(8)

        self._stack = QStackedWidget(self)

        for idx, name in enumerate(self._SECTIONS):
            btn = QToolButton(rail)
            btn.setObjectName(f"backstage_nav_{name.lower()}")
            btn.setText(t(f"bs.sec.{name}", lang=self._lang))
            btn.setCheckable(True)
            btn.setAutoRaise(False)
            btn.setFixedHeight(36)
            btn.setFixedWidth(180)
            btn.clicked.connect(lambda _checked=False, n=name: self.select_section(n))
            self._nav_group.addButton(btn, idx)
            self._nav_buttons[name] = btn
            rail_layout.addWidget(btn)

        rail_layout.addStretch(1)

        right_container = QWidget(self)
        right_layout = QVBoxLayout(right_container)
        right_layout.setContentsMargins(0, 0, 0, 0)
        right_layout.setSpacing(0)

        self._caption_bar = QWidget(right_container)
        self._caption_bar.setObjectName("backstage_caption_bar")
        self._caption_bar.setFixedHeight(32)
        cap_lay = QHBoxLayout(self._caption_bar)
        cap_lay.setContentsMargins(0, 0, 0, 0)
        cap_lay.setSpacing(0)
        cap_lay.addStretch(1)
        self.caption_buttons = WindowCaptionButtons(
            self._caption_bar,
            fg_color="#323130",
            hover_bg="#E1DFDD",
            button_height=32,
            button_width=42,
        )
        self.caption_buttons.minimize_clicked.connect(self.window_minimize_requested.emit)
        self.caption_buttons.maximize_clicked.connect(self.window_maximize_requested.emit)
        self.caption_buttons.close_clicked.connect(self.window_close_requested.emit)
        cap_lay.addWidget(self.caption_buttons)
        self._caption_drag_ctrl = TitleBarDragController(
            self,
            on_double_click=self.window_maximize_requested.emit,
            drag_widgets=(self._caption_bar,),
        )

        right_layout.addWidget(self._caption_bar)
        right_layout.addWidget(self._stack, 1)

        root.addWidget(rail)
        root.addWidget(right_container, 1)

        self._office_theme: str = "colorful"
        self._autorecover_enabled: bool = True
        self._autorecover_interval_min: int = 10
        self._brand_artwork_loaded: bool = False
        self._printers_loaded: bool = False
        self._constructed: bool = False
        self._header_labels: list[QLabel] = []
        self._sub_labels: list[QLabel] = []
        self._build_info_page()
        self._build_new_page()
        self._build_open_page()
        self._build_save_page()
        self._build_print_page()
        self._build_options_page()
        self._build_close_page()
        from hms_excel.ui.theme import get_palette as _get_pal
        self.apply_theme(_get_pal())

        self._bridge.options_changed.connect(self.refresh)
        self._bridge.sheet_changed.connect(lambda _s: self.refresh())
        self._bridge.sheets_modified.connect(self.refresh)
        self._bridge.style_changed.connect(lambda _s: self.refresh())
        self._bridge.workbook_reset.connect(self.refresh)
        self._bridge.file_path_changed.connect(lambda _p: self.refresh())
        self._bridge.dirty_changed.connect(lambda _d: self.refresh())
        self._bridge.vba_changed.connect(self.refresh)
        self._bridge.xll_addins_changed.connect(self.refresh)
        self._bridge.comments_changed.connect(lambda _s: self.refresh())
        self._bridge.ink_changed.connect(lambda _s: self.refresh())
        self._bridge.track_changes_changed.connect(self.refresh)

        self.select_section("Info")
        self._constructed = True

    def set_maximized_state(self, maximized: bool) -> None:
        """Synchronize Maximize/Restore caption glyph on Backstage top-right bar."""
        if hasattr(self, "caption_buttons"):
            self.caption_buttons.set_maximized(maximized)

    def _reg_tr(self, fn: Callable[[str], None]) -> None:
        self._tr_updaters.append(fn)
        fn(self._lang)

    def _tr_lbl(self, vi: str, en: str, ko: str, parent: QWidget, *, obj_name: str = "") -> QLabel:
        lbl = QLabel("", parent)
        if obj_name:
            lbl.setObjectName(obj_name)
        self._reg_tr(lambda l, w=lbl: w.setText(tr(vi, en, ko, lang=l)))
        return lbl

    def _tr_btn(self, w: QPushButton | QCheckBox, vi: str, en: str, ko: str):
        self._reg_tr(lambda l, btn=w: btn.setText(tr(vi, en, ko, lang=l)))
        return w

    def _tr_group(self, vi: str, en: str, ko: str, parent: QWidget) -> QGroupBox:
        box = self._make_flat_group("", parent)
        self._reg_tr(lambda l, b=box: b.setTitle(tr(vi, en, ko, lang=l)))
        return box

    def _page_shell(self, title: str, subtitle: str, *, sec_key: str = "", sub_tr: tuple[str, str, str] | None = None) -> tuple[QWidget, QVBoxLayout]:
        page = QWidget(self._stack)
        layout = QVBoxLayout(page)
        layout.setContentsMargins(32, 8, 32, 20)
        layout.setSpacing(10)

        hdr = QLabel(title, page)
        hdr_font = QFont(UI_FONT_FAMILY, 16)
        hdr_font.setBold(True)
        hdr.setFont(hdr_font)
        hdr.setStyleSheet(f"color: {EXCEL_GREEN};")
        self._header_labels.append(hdr)
        if sec_key:
            self._reg_tr(lambda l, h=hdr, sk=sec_key: h.setText(t(f"bs.title.{sk}", lang=l)))
        layout.addWidget(hdr)

        sub = QLabel(subtitle, page)
        sub.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        self._sub_labels.append(sub)
        if sub_tr is not None:
            self._reg_tr(lambda l, s=sub, st=sub_tr: s.setText(tr(st[0], st[1], st[2], lang=l)))
        layout.addWidget(sub)
        return page, layout

    def _finalize_page(self, page: QWidget, *, scrollable: bool = False) -> None:
        if not scrollable:
            self._stack.addWidget(page)
            return
        page.setObjectName("backstage_scroll_page")
        scroll = QScrollArea(self._stack)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.viewport().setObjectName("backstage_scroll_viewport")
        scroll.viewport().setAutoFillBackground(False)
        scroll.setWidget(page)
        self._stack.addWidget(scroll)

    def _apply_brand_logo_pixmap(self) -> None:
        mark_path = branding_asset_path("hms_ecell_mark.svg")
        if mark_path is not None and hasattr(self, "brand_logo_label"):
            self.brand_logo_label.setPixmap(render_svg_pixmap(mark_path, 28, 28, dpr=2.0))

    def _ensure_brand_artwork(self) -> None:
        if self._brand_artwork_loaded:
            return
        self._brand_artwork_loaded = True
        self._apply_brand_logo_pixmap()
        hero_path = branding_asset_path("hms_ecell_hero.svg")
        if hero_path is not None and hasattr(self, "backstage_hero_banner"):
            self.backstage_hero_banner.setPixmap(render_svg_pixmap(hero_path, 480, 104, dpr=2.0))
        if hasattr(self, "templates_list"):
            for idx in range(self.templates_list.count()):
                item = self.templates_list.item(idx)
                tpl_svg = item.data(Qt.ItemDataRole.UserRole + 1)
                if isinstance(tpl_svg, str) and tpl_svg:
                    svg_p = branding_asset_path(tpl_svg)
                    if svg_p is not None:
                        item.setIcon(QIcon(render_svg_pixmap(svg_p, 72, 48, dpr=2.0)))
        from hms_excel.ui.theme import get_palette as _get_pal
        pal = _get_pal(self._office_theme)
        if hasattr(self, "new_workbook_btn"):
            self.new_workbook_btn.setIcon(render_command_icon("file_new", light=True, size=18, theme_name=pal.name))
        if hasattr(self, "open_template_btn"):
            self.open_template_btn.setIcon(
                render_command_icon("file_open", light=pal.is_dark, size=18, theme_name=pal.name)
            )

    @staticmethod
    def _make_hline(parent: QWidget) -> QFrame:
        line = QFrame(parent)
        line.setObjectName("bsDivider")
        line.setFrameShape(QFrame.Shape.NoFrame)
        line.setFixedHeight(1)
        return line

    @staticmethod
    def _make_vline(parent: QWidget) -> QFrame:
        line = QFrame(parent)
        line.setObjectName("bsDivider")
        line.setFrameShape(QFrame.Shape.NoFrame)
        line.setFixedWidth(1)
        return line

    @staticmethod
    def _make_flat_group(title: str, parent: QWidget) -> QGroupBox:
        box = QGroupBox(title, parent)
        box.setObjectName("bsFlatSection")
        return box

    def _build_info_page(self) -> None:
        page, layout = self._page_shell(
            "Info",
            "Workbook properties, protection, and live sparse engine telemetry.",
            sec_key="Info",
            sub_tr=(
                "Thuộc tính sổ tính, bảo vệ dữ liệu và thông số bộ xử lý thưa theo thời gian thực.",
                "Workbook properties, protection, and live sparse engine telemetry.",
                "통합 문서 속성, 보호 설정 및 실시간 희소 엔진 상태입니다.",
            ),
        )
        body = QHBoxLayout()
        body.setContentsMargins(0, 4, 0, 0)
        body.setSpacing(24)

        left_col = QWidget(page)
        left_lay = QVBoxLayout(left_col)
        left_lay.setContentsMargins(0, 0, 0, 0)
        left_lay.setSpacing(12)

        prot_box = self._tr_group("Bảo vệ Sổ tính && Trang tính", "Protect Workbook && Sheet", "통합 문서 및 시트 보호", left_col)
        prot_lay = QVBoxLayout(prot_box)
        prot_lay.setContentsMargins(0, 6, 0, 4)
        prot_lay.setSpacing(8)
        prot_lay.addWidget(self._make_hline(prot_box))

        self.info_protection_label = QLabel("", prot_box)
        self.info_protection_label.setObjectName("bsStatusMeta")
        self.info_protection_label.setWordWrap(True)
        prot_lay.addWidget(self.info_protection_label)

        prot_grid = QGridLayout()
        prot_grid.setSpacing(8)
        self.encrypt_workbook_btn = self._tr_btn(QPushButton("", prot_box), "Mã hóa bằng mật khẩu...", "Encrypt with Password...", "암호로 암호화...")
        self.protect_sheet_btn = self._tr_btn(QPushButton("", prot_box), "Bảo vệ Trang tính hiện tại...", "Protect Current Sheet...", "현재 시트 보호...")
        self.protect_workbook_btn = self._tr_btn(QPushButton("", prot_box), "Bảo vệ Cấu trúc...", "Protect Structure...", "구조 보호...")
        self.allow_ranges_btn = self._tr_btn(QPushButton("", prot_box), "Vùng cho phép sửa...", "Allow Edit Ranges...", "범위 편집 허용...")
        self.encrypt_workbook_btn.clicked.connect(self.encrypt_workbook_requested.emit)
        self.protect_sheet_btn.clicked.connect(self.protect_sheet_requested.emit)
        self.protect_workbook_btn.clicked.connect(self.protect_workbook_requested.emit)
        self.allow_ranges_btn.clicked.connect(self.allow_edit_ranges_requested.emit)
        for idx, b in enumerate((
            self.encrypt_workbook_btn,
            self.protect_sheet_btn,
            self.protect_workbook_btn,
            self.allow_ranges_btn,
        )):
            b.setObjectName("bsActionTile")
            prot_grid.addWidget(b, idx // 2, idx % 2)
        prot_lay.addLayout(prot_grid)

        inspect_lbl = self._tr_lbl("Kiểm tra Sổ tính", "Inspect Workbook", "통합 문서 검사", prot_box, obj_name="bsSubSectionTitle")
        prot_lay.addWidget(inspect_lbl)

        audit_grid = QGridLayout()
        audit_grid.setSpacing(8)
        self.inspect_doc_btn = self._tr_btn(QPushButton("", prot_box), "Kiểm tra Tài liệu...", "Inspect Document...", "문서 검사...")
        self.digital_sig_btn = self._tr_btn(QPushButton("", prot_box), "Chữ ký Số...", "Digital Signatures...", "디지털 서명...")
        self.coauthor_btn = self._tr_btn(QPushButton("", prot_box), "Đồng soạn thảo && Sửa đổi...", "Co-Author && Changes...", "공동 작업 및 변경...")
        self.accessibility_btn = self._tr_btn(QPushButton("", prot_box), "Kiểm tra Trợ năng...", "Check Accessibility...", "접근성 확인...")
        self.inspect_doc_btn.clicked.connect(self.inspect_document_requested.emit)
        self.digital_sig_btn.clicked.connect(self.digital_signatures_requested.emit)
        self.coauthor_btn.clicked.connect(self.coauthor_requested.emit)
        self.accessibility_btn.clicked.connect(self.accessibility_requested.emit)
        for idx, b in enumerate((
            self.inspect_doc_btn,
            self.digital_sig_btn,
            self.coauthor_btn,
            self.accessibility_btn,
        )):
            b.setObjectName("bsActionTile")
            audit_grid.addWidget(b, idx // 2, idx % 2)
        prot_lay.addLayout(audit_grid)
        left_lay.addWidget(prot_box)

        dev_box = self._tr_group("Nhà phát triển, Tự động hóa && Tiện ích", "Developer, Automation && Add-Ins", "개발, 자동화 및 추가 기능", left_col)
        dev_lay = QVBoxLayout(dev_box)
        dev_lay.setContentsMargins(0, 6, 0, 4)
        dev_lay.setSpacing(8)
        dev_lay.addWidget(self._make_hline(dev_box))

        recalc_row = QHBoxLayout()
        recalc_row.setContentsMargins(0, 0, 0, 2)
        self.info_recalc_btn = self._tr_btn(QPushButton("", dev_box), "Tính toán ngay (F9)", "Calculate Now (F9)", "지금 계산 (F9)")
        self.info_recalc_btn.setObjectName("primaryBtn")
        self.info_recalc_btn.setFixedWidth(168)
        self.info_recalc_btn.clicked.connect(self._on_recalc_clicked)
        recalc_row.addWidget(self.info_recalc_btn)
        recalc_row.addStretch(1)
        dev_lay.addLayout(recalc_row)

        dev_grid = QGridLayout()
        dev_grid.setSpacing(8)
        self.automation_console_btn = self._tr_btn(QPushButton("", dev_box), "Bảng điều khiển Tự động...", "Automation Console...", "자동화 콘솔...")
        self.vba_inspector_btn = self._tr_btn(QPushButton("", dev_box), "Trình kiểm tra VBA...", "VBA Inspector...", "VBA 검사기...")
        self.xll_manager_btn = self._tr_btn(QPushButton("", dev_box), "Tiện ích XLL...", "XLL Add-Ins...", "XLL 추가 기능...")
        self.recalc_diag_btn = self._tr_btn(QPushButton("", dev_box), "Chẩn đoán Tính toán...", "Recalc Diagnostics...", "계산 성능 진단...")
        self.automation_console_btn.clicked.connect(self.automation_console_requested.emit)
        self.vba_inspector_btn.clicked.connect(self.vba_inspector_requested.emit)
        self.xll_manager_btn.clicked.connect(self.xll_manager_requested.emit)
        self.recalc_diag_btn.clicked.connect(self.recalc_diagnostics_requested.emit)
        for idx, b in enumerate((
            self.automation_console_btn,
            self.vba_inspector_btn,
            self.xll_manager_btn,
            self.recalc_diag_btn,
        )):
            b.setObjectName("bsActionTile")
            dev_grid.addWidget(b, idx // 2, idx % 2)
        dev_lay.addLayout(dev_grid)
        left_lay.addWidget(dev_box)
        left_lay.addStretch(1)

        right_col = QWidget(page)
        right_col.setFixedWidth(484)
        right_lay = QVBoxLayout(right_col)
        right_lay.setContentsMargins(0, 0, 0, 0)
        right_lay.setSpacing(10)

        self.backstage_hero_banner = create_hero_banner(
            "HMS-ECELL Workbook",
            "Sparse Engine  •  OOXML / BIFF / VBA / M",
            right_col,
            width=480,
            height=104,
            object_name="backstage_hero_banner",
            title_pt=11.5,
            render_pixmap=False,
        )
        right_lay.addWidget(self.backstage_hero_banner)

        box = self._tr_group("Thuộc tính", "Properties", "속성", right_col)
        box_outer = QVBoxLayout(box)
        box_outer.setContentsMargins(0, 6, 0, 4)
        box_outer.setSpacing(6)
        box_outer.addWidget(self._make_hline(box))

        prop_card = QFrame(box)
        prop_card.setObjectName("bsCardPanel")
        form = QFormLayout(prop_card)
        form.setContentsMargins(14, 10, 14, 10)
        form.setHorizontalSpacing(14)
        form.setVerticalSpacing(5)
        form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)

        self.info_file_path_label = QLabel("", prop_card)
        self.info_dirty_label = QLabel("", prop_card)
        self.info_sheet_label = QLabel("", prop_card)
        self.info_sheets_count_label = QLabel("", prop_card)
        self.info_used_range_label = QLabel("", prop_card)
        self.info_tiles_label = QLabel("", prop_card)
        self.info_calc_mode_label = QLabel("", prop_card)
        self.info_date_1904_label = QLabel("", prop_card)
        self.info_freeze_label = QLabel("", prop_card)
        self.info_merges_label = QLabel("", prop_card)
        self.info_vba_label = QLabel("", prop_card)
        self.info_xll_label = QLabel("", prop_card)
        self.info_comments_label = QLabel("", prop_card)
        self.info_signatures_label = QLabel("", prop_card)
        self.info_accessibility_label = QLabel("", prop_card)
        self.info_lan_status_label = QLabel("", prop_card)
        self.info_storage_mode_label = QLabel("", prop_card)
        self._lan_status_text: str = ""

        for key_vi, key_en, key_ko, val_lbl in (
            ("Vị trí tệp", "File Location", "파일 위치", self.info_file_path_label),
            ("Trạng thái lưu", "Save Status", "저장 상태", self.info_dirty_label),
            ("Trang tính hiện tại", "Active Sheet", "현재 시트", self.info_sheet_label),
            ("Tổng số trang tính", "Total Sheets", "전체 시트 수", self.info_sheets_count_label),
            ("Vùng dữ liệu", "Used Range", "사용된 범위", self.info_used_range_label),
            ("Ô lưới 64×16 đã cấp", "Allocated 64×16 Tiles", "할당된 64×16 타일", self.info_tiles_label),
            ("Chế độ tính toán", "Calculation Mode", "계산 모드", self.info_calc_mode_label),
            ("Hệ thống ngày", "Date System", "날짜 체계", self.info_date_1904_label),
            ("Cố định ô (Freeze)", "Frozen Panes", "틀 고정", self.info_freeze_label),
            ("Vùng gộp ô", "Merged Spans", "병합된 셀", self.info_merges_label),
            ("Dự án VBA", "VBA Project", "VBA 프로젝트", self.info_vba_label),
            ("Tiện ích XLL", "XLL Add-Ins", "XLL 추가 기능", self.info_xll_label),
            ("Ghi chú & Bút mực", "Review & Ink", "메모 및 잉크", self.info_comments_label),
            ("Chữ ký số", "Digital Signatures", "디지털 서명", self.info_signatures_label),
            ("Trợ năng UIA", "Accessibility UIA", "접근성 UIA", self.info_accessibility_label),
            ("Chia sẻ mạng LAN", "LAN Sharing", "LAN 공유", self.info_lan_status_label),
            ("Chế độ lưu trữ", "Storage Mode", "저장 모드", self.info_storage_mode_label),
        ):
            val_lbl.setWordWrap(True)
            val_lbl.setMinimumWidth(275)
            val_lbl.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
            val_lbl.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            key_lbl = self._tr_lbl(key_vi, key_en, key_ko, prop_card, obj_name="bsPropKey")
            form.addRow(key_lbl, val_lbl)

        box_outer.addWidget(prop_card)
        right_lay.addWidget(box)
        right_lay.addStretch(1)

        body.addWidget(left_col, 1)
        body.addWidget(self._make_vline(page))
        body.addWidget(right_col)
        layout.addLayout(body, 1)
        self._finalize_page(page, scrollable=True)

    def _build_new_page(self) -> None:
        page, layout = self._page_shell(
            "New",
            "Start a fresh blank spreadsheet workbook or create one from a template.",
            sec_key="New",
            sub_tr=(
                "Tạo sổ tính trống mới hoặc khởi tạo từ các mẫu có sẵn.",
                "Start a fresh blank spreadsheet workbook or create one from a template.",
                "새 빈 통합 문서를 만들거나 서식 파일에서 시작합니다.",
            ),
        )
        btn_row = QHBoxLayout()
        btn_row.setSpacing(10)
        self.new_workbook_btn = self._tr_btn(QPushButton("", page), "Sổ tính trống", "Blank Workbook", "빈 통합 문서")
        self.new_workbook_btn.setObjectName("primaryBtn")
        self.new_workbook_btn.setFixedHeight(36)
        self.new_workbook_btn.setFixedWidth(180)
        self.new_workbook_btn.setIconSize(QSize(18, 18))
        self.new_workbook_btn.clicked.connect(self.new_workbook_requested.emit)
        btn_row.addWidget(self.new_workbook_btn)

        self.open_template_btn = self._tr_btn(QPushButton("", page), "Mở mẫu (.xltx / .xltm)...", "Open Template (.xltx / .xltm)...", "서식 파일 열기 (.xltx / .xltm)...")
        self.open_template_btn.setObjectName("bsActionTile")
        self.open_template_btn.setFixedHeight(36)
        self.open_template_btn.setFixedWidth(240)
        self.open_template_btn.setIconSize(QSize(18, 18))
        self.open_template_btn.clicked.connect(lambda: self.new_from_template_requested.emit(""))
        btn_row.addWidget(self.open_template_btn)

        self.use_template_btn = self._tr_btn(QPushButton("", page), "Tạo từ mẫu đang chọn", "Create from Selected Template", "선택한 서식 파일로 만들기")
        self.use_template_btn.setObjectName("bsActionTile")
        self.use_template_btn.setFixedHeight(36)
        self.use_template_btn.setFixedWidth(220)
        self.use_template_btn.clicked.connect(self._emit_selected_template)
        btn_row.addWidget(self.use_template_btn)
        btn_row.addStretch(1)
        layout.addLayout(btn_row)
        layout.addWidget(self._make_hline(page))

        tpl_hdr = self._tr_lbl("Mẫu nổi bật", "Featured Templates", "추천 서식 파일", page, obj_name="bsSectionHeading")
        layout.addWidget(tpl_hdr)

        self.templates_list = QListWidget(page)
        self.templates_list.setObjectName("bsTemplateGrid")
        self.templates_list.setViewMode(QListWidget.ViewMode.IconMode)
        self.templates_list.setFlow(QListWidget.Flow.LeftToRight)
        self.templates_list.setWrapping(True)
        self.templates_list.setResizeMode(QListWidget.ResizeMode.Adjust)
        self.templates_list.setMovement(QListWidget.Movement.Static)
        self.templates_list.setUniformItemSizes(True)
        self.templates_list.setWordWrap(True)
        self.templates_list.setIconSize(QSize(72, 48))
        self.templates_list.setGridSize(QSize(244, 134))
        self.templates_list.setSpacing(10)
        self.templates_list.setMinimumHeight(290)
        self._populate_templates()
        self.templates_list.setCurrentRow(0)
        self.templates_list.itemActivated.connect(self._on_template_item_activated)
        layout.addWidget(self.templates_list, 1)
        self._stack.addWidget(page)

    def _populate_templates(self) -> None:
        cur_row = self.templates_list.currentRow() if hasattr(self, "templates_list") and self.templates_list.count() else 0
        self.templates_list.clear()
        for tpl_id, title_tr, tip_tr, tpl_svg in (
            (
                "monthly_budget",
                ("Ngân sách hàng tháng\nThu nhập, chi tiêu & số dư", "Monthly Budget\nIncome, expenses & net balance", "월간 예산\n수입, 지출 및 잔액"),
                ("Ngân sách tháng — Tổng hợp thu chi", "Monthly Budget — Income, expenses & net balance summary", "월간 예산 요약"),
                "tpl_budget.svg",
            ),
            (
                "invoice_tracker",
                ("Theo dõi hóa đơn\nCông nợ khách & thanh toán", "Invoice Tracker\nClient billing & payment log", "청구서 추적기\n고객 청구 및 결제 내역"),
                ("Theo dõi hóa đơn & thanh toán", "Invoice Tracker — Client billing, tax & payment schedule", "청구서 및 결제 일정"),
                "tpl_invoice.svg",
            ),
            (
                "blank_workbook",
                ("Sổ tính trống\n1.048.576 × 16.384 ô", "Blank Workbook\nSparse 1,048,576 × 16,384 sheet", "빈 통합 문서\n1,048,576 × 16,384 시트"),
                ("Sổ tính trống tiêu chuẩn", "Blank Workbook — Empty 1,048,576 × 16,384 sparse worksheet", "빈 워크시트"),
                "tpl_blank.svg",
            ),
        ):
            item = QListWidgetItem(tr(*title_tr, lang=self._lang))
            item.setToolTip(tr(*tip_tr, lang=self._lang))
            item.setTextAlignment(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop)
            item.setSizeHint(QSize(232, 122))
            item.setData(Qt.ItemDataRole.UserRole, tpl_id)
            item.setData(Qt.ItemDataRole.UserRole + 1, tpl_svg)
            self.templates_list.addItem(item)
        if 0 <= cur_row < self.templates_list.count():
            self.templates_list.setCurrentRow(cur_row)

    def _on_template_item_activated(self, item: QListWidgetItem | None) -> None:
        if item is None:
            return
        tpl_id = str(item.data(Qt.ItemDataRole.UserRole) or "")
        if tpl_id == "blank_workbook":
            self.new_workbook_requested.emit()
        elif tpl_id:
            self.new_from_template_requested.emit(tpl_id)

    def _emit_selected_template(self) -> None:
        self._on_template_item_activated(self.templates_list.currentItem())

    def _build_open_page(self) -> None:
        page, layout = self._page_shell(
            "Open",
            "Open .xlsx / .xlsm / .xltx / .xltm / .xlsb / .xls / .ods workbooks or import CSV / TSV.",
            sec_key="Open",
            sub_tr=(
                "Mở sổ tính .xlsx / .xlsm / .xltx / .xltm / .xlsb / .xls / .ods hoặc nhập CSV / TSV.",
                "Open .xlsx / .xlsm / .xltx / .xltm / .xlsb / .xls / .ods workbooks or import CSV / TSV.",
                ".xlsx / .xlsm / .xltx / .xltm / .xlsb / .xls / .ods 통합 문서를 열거나 CSV / TSV를 가져옵니다.",
            ),
        )
        body = QHBoxLayout()
        body.setContentsMargins(0, 6, 0, 0)
        body.setSpacing(22)

        places = QWidget(page)
        places.setFixedWidth(238)
        pl_lay = QVBoxLayout(places)
        pl_lay.setContentsMargins(0, 0, 0, 0)
        pl_lay.setSpacing(8)
        places_hdr = self._tr_lbl("Duyệt & Nhập tệp", "Browse && Import", "찾아보기 및 가져오기", places, obj_name="bsSectionHeading")
        pl_lay.addWidget(places_hdr)
        pl_lay.addWidget(self._make_hline(places))

        self.open_btn = self._tr_btn(QPushButton("", places), "Mở tệp...", "Open File...", "파일 열기...")
        self.open_btn.setObjectName("primaryBtn")
        self.open_btn.setFixedHeight(38)
        self.open_btn.clicked.connect(self.open_requested.emit)
        pl_lay.addWidget(self.open_btn)

        self.import_csv_btn = self._tr_btn(QPushButton("", places), "Nhập CSV / TSV...", "Import CSV / TSV...", "CSV / TSV 가져오기...")
        self.import_csv_btn.setObjectName("bsActionTile")
        self.import_csv_btn.setFixedHeight(38)
        self.import_csv_btn.clicked.connect(self.import_csv_requested.emit)
        pl_lay.addWidget(self.import_csv_btn)

        hint_lbl = self._tr_lbl(
            "Chọn tệp gần đây trong danh sách hoặc duyệt sổ tính trên máy.",
            "Select a recent file from the list or browse local workbooks and delimited text files.",
            "목록에서 최근 파일을 선택하거나 로컬 파일을 찾아보세요.",
            places,
            obj_name="bsStatusMeta",
        )
        hint_lbl.setWordWrap(True)
        pl_lay.addSpacing(4)
        pl_lay.addWidget(hint_lbl)
        pl_lay.addStretch(1)

        recent_box = self._tr_group("Tài liệu mở gần đây", "Recent Workbooks", "최근 통합 문서", page)
        recent_layout = QVBoxLayout(recent_box)
        recent_layout.setContentsMargins(0, 6, 0, 0)
        recent_layout.setSpacing(8)
        recent_layout.addWidget(self._make_hline(recent_box))
        self.recent_files_list = _RecentWorkbooksList(recent_box)
        self.recent_files_list.setObjectName("bsRecentList")
        self.recent_files_list.open_path.connect(self.open_file_requested.emit)
        recent_layout.addWidget(self.recent_files_list, 1)

        body.addWidget(places)
        body.addWidget(self._make_vline(page))
        body.addWidget(recent_box, 1)
        layout.addLayout(body, 1)
        self._stack.addWidget(page)

    def _build_save_page(self) -> None:
        page, layout = self._page_shell(
            "Save",
            "Save as .xlsx / .xlsm / .xltx / .xltm / .xlsb / .xls / .ods or export CSV / TSV.",
            sec_key="Save",
            sub_tr=(
                "Lưu định dạng .xlsx / .xlsm / .xlsb / .xls / .ods hoặc xuất ra CSV / TSV.",
                "Save as .xlsx / .xlsm / .xltx / .xltm / .xlsb / .xls / .ods or export CSV / TSV.",
                ".xlsx / .xlsm / .xlsb / .xls / .ods로 저장하거나 CSV / TSV로 내보냅니다.",
            ),
        )
        layout.addSpacing(4)
        loc_card = QFrame(page)
        loc_card.setObjectName("bsCardPanel")
        loc_lay = QVBoxLayout(loc_card)
        loc_lay.setContentsMargins(16, 14, 16, 14)
        loc_lay.setSpacing(6)
        loc_hdr = self._tr_lbl("Vị trí lưu sổ tính", "Workbook Destination", "저장 위치", loc_card, obj_name="bsSectionHeading")
        loc_lay.addWidget(loc_hdr)
        self.save_path_label = QLabel(tr("Sổ tính chưa lưu (Book1)", "Unsaved workbook (Book1)", "저장되지 않은 통합 문서 (Book1)", lang=self._lang), loc_card)
        self.save_path_label.setObjectName("bsStatusMeta")
        self.save_path_label.setWordWrap(True)
        loc_lay.addWidget(self.save_path_label)
        layout.addWidget(loc_card)

        layout.addSpacing(6)
        layout.addWidget(self._make_hline(page))

        btn_row = QHBoxLayout()
        btn_row.setSpacing(10)
        self.save_btn = self._tr_btn(QPushButton("", page), "Lưu", "Save", "저장")
        self.save_btn.setObjectName("primaryBtn")
        self.save_btn.setFixedHeight(38)
        self.save_btn.setFixedWidth(156)
        self.save_btn.clicked.connect(self.save_requested.emit)

        self.save_as_btn = self._tr_btn(QPushButton("", page), "Lưu thành...", "Save As...", "다른 이름으로 저장...")
        self.save_as_btn.setObjectName("bsActionTile")
        self.save_as_btn.setFixedHeight(38)
        self.save_as_btn.setFixedWidth(156)
        self.save_as_btn.clicked.connect(self.save_as_requested.emit)

        self.export_csv_btn = self._tr_btn(QPushButton("", page), "Xuất CSV...", "Export CSV...", "CSV 내보내기...")
        self.export_csv_btn.setObjectName("bsActionTile")
        self.export_csv_btn.setFixedHeight(38)
        self.export_csv_btn.setFixedWidth(156)
        self.export_csv_btn.clicked.connect(self.export_csv_requested.emit)

        btn_row.addWidget(self.save_btn)
        btn_row.addWidget(self.save_as_btn)
        btn_row.addWidget(self.export_csv_btn)
        btn_row.addStretch(1)
        layout.addLayout(btn_row)
        layout.addStretch(1)
        self._stack.addWidget(page)

    def _build_print_page(self) -> None:
        page, layout = self._page_shell(
            "Print",
            "Printer selection, page settings, WYSIWYG preview, and vector PDF export.",
            sec_key="Print",
            sub_tr=(
                "Chọn máy in, thiết lập trang, xem trước bản in và xuất tệp PDF vector.",
                "Printer selection, page settings, WYSIWYG preview, and vector PDF export.",
                "프린터 선택, 페이지 설정, 미리 보기 및 벡터 PDF 내보내기입니다.",
            ),
        )
        self.print_range_label = QLabel("", page)
        self.print_range_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR}; font-size: 8.5pt;")
        layout.addWidget(self.print_range_label)

        body_row = QHBoxLayout()
        body_row.setSpacing(16)

        settings_scroll = QScrollArea(page)
        settings_scroll.setObjectName("backstage_print_scroll")
        settings_scroll.setFixedWidth(418)
        settings_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        settings_scroll.setWidgetResizable(True)
        settings_scroll.setFrameShape(QFrame.Shape.NoFrame)
        settings_scroll.viewport().setObjectName("backstage_scroll_viewport")
        settings_panel = QWidget(settings_scroll)
        settings_panel.setObjectName("backstage_scroll_page")
        sp_lay = QVBoxLayout(settings_panel)
        sp_lay.setContentsMargins(0, 0, 8, 4)
        sp_lay.setSpacing(10)

        def _prep_combo(cb: QComboBox) -> QComboBox:
            cb.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
            cb.setMinimumContentsLength(18)
            cb.setMinimumWidth(220)
            cb.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
            return cb

        # Primary Print + Copies row
        top_actions = QHBoxLayout()
        top_actions.setSpacing(10)
        self.print_now_btn = self._tr_btn(QPushButton("", settings_panel), "In", "Print", "인쇄")
        self.print_now_btn.setObjectName("primaryBtn")
        self.print_now_btn.setFixedSize(112, 48)
        self.print_now_btn.clicked.connect(self._on_backstage_print_clicked)

        copies_col = QVBoxLayout()
        copies_col.setSpacing(3)
        copies_col.addWidget(self._tr_lbl("Số bản:", "Copies:", "매수:", settings_panel))
        self.print_copies_spin = QSpinBox(settings_panel)
        self.print_copies_spin.setRange(1, 999)
        self.print_copies_spin.setValue(1)
        self.print_copies_spin.setFixedHeight(28)
        copies_col.addWidget(self.print_copies_spin)
        copies_col.addStretch(1)
        top_actions.addWidget(self.print_now_btn)
        top_actions.addLayout(copies_col, 1)
        sp_lay.addLayout(top_actions)

        alt_btns = QHBoxLayout()
        alt_btns.setSpacing(8)
        self.print_dialog_btn = self._tr_btn(QPushButton("", settings_panel), "Hộp thoại In...", "Print Dialog...", "인쇄 대화 상자...")
        self.print_dialog_btn.setObjectName("compactActionBtn")
        self.print_dialog_btn.clicked.connect(lambda: self.print_preview_widget._on_print_clicked())
        self.print_export_pdf_btn = self._tr_btn(QPushButton("", settings_panel), "Xuất PDF...", "Export PDF...", "PDF 내보내기...")
        self.print_export_pdf_btn.setObjectName("compactActionBtn")
        self.print_export_pdf_btn.clicked.connect(lambda: self.print_preview_widget._on_export_pdf_clicked())
        alt_btns.addWidget(self.print_dialog_btn, 1)
        alt_btns.addWidget(self.print_export_pdf_btn, 1)
        sp_lay.addLayout(alt_btns)

        printer_box = self._tr_group("Máy in", "Printer", "프린터", settings_panel)
        pr_outer = QVBoxLayout(printer_box)
        pr_outer.setContentsMargins(0, 6, 0, 2)
        pr_outer.setSpacing(6)
        pr_outer.addWidget(self._make_hline(printer_box))
        pr_card = QFrame(printer_box)
        pr_card.setObjectName("bsCardPanel")
        pr_lay = QVBoxLayout(pr_card)
        pr_lay.setContentsMargins(10, 8, 10, 8)
        pr_lay.setSpacing(5)
        self.printer_combo = _prep_combo(QComboBox(pr_card))
        self.printer_combo.addItem(tr("(Máy in mặc định)", "(Default System Printer)", "(시스템 기본 프린터)", lang=self._lang), "")
        self.printer_combo.currentIndexChanged.connect(self._on_printer_combo_changed)
        self.printer_status_label = QLabel(tr("Sẵn sàng (tải khi bấm In)", "Ready (load on Print)", "준비됨 (인쇄 시 로드)", lang=self._lang), pr_card)
        self.printer_status_label.setObjectName("bsStatusMeta")
        self.printer_status_label.setStyleSheet("font-size: 8pt;")
        self.printer_status_label.setWordWrap(True)
        pr_lay.addWidget(self.printer_combo)
        pr_lay.addWidget(self.printer_status_label)
        pr_outer.addWidget(pr_card)
        sp_lay.addWidget(printer_box)

        cfg_box = self._tr_group("Thiết lập", "Settings", "설정", settings_panel)
        cfg_outer = QVBoxLayout(cfg_box)
        cfg_outer.setContentsMargins(0, 6, 0, 2)
        cfg_outer.setSpacing(6)
        cfg_outer.addWidget(self._make_hline(cfg_box))
        cfg_card = QFrame(cfg_box)
        cfg_card.setObjectName("bsCardPanel")
        cfg_form = QFormLayout(cfg_card)
        cfg_form.setContentsMargins(10, 8, 10, 8)
        cfg_form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.ExpandingFieldsGrow)
        cfg_form.setHorizontalSpacing(8)
        cfg_form.setVerticalSpacing(7)

        self.print_what_combo = _prep_combo(QComboBox(cfg_card))
        self._reg_print_what_items = lambda l: self._repopulate_combo_preserve_data(
            self.print_what_combo,
            [
                (tr("In các trang tính đang chọn", "Print Active Sheets", "활성 시트 인쇄", lang=l), "active"),
                (tr("In toàn bộ sổ tính", "Print Entire Workbook", "전체 통합 문서 인쇄", lang=l), "workbook"),
                (tr("In vùng đang chọn", "Print Selection", "선택 영역 인쇄", lang=l), "selection"),
                (tr("In bảng đang chọn", "Print Selected Table", "선택한 표 인쇄", lang=l), "table"),
                (tr("In biểu đồ đang chọn", "Print Selected Chart", "선택한 차트 인쇄", lang=l), "chart"),
            ],
        )
        self._reg_tr(self._reg_print_what_items)
        self.print_what_combo.currentIndexChanged.connect(self._on_print_what_changed)
        cfg_form.addRow(self._tr_lbl("Phạm vi in:", "Print What:", "인쇄 대상:", cfg_card), self.print_what_combo)

        pages_row = QHBoxLayout()
        pages_row.setSpacing(6)
        self.print_ignore_area_chk = QCheckBox("", cfg_card)
        self._reg_tr(lambda l: self.print_ignore_area_chk.setText(tr("Bỏ qua vùng in", "Ignore Print Area", "인쇄 영역 무시", lang=l)))
        self.print_ignore_area_chk.toggled.connect(lambda on: self.print_preview_widget.set_ignore_print_area(on))
        cfg_form.addRow("", self.print_ignore_area_chk)

        self.print_from_spin = QSpinBox(cfg_card)
        self.print_from_spin.setRange(0, 99999)
        self.print_from_spin.setFixedWidth(104)
        self.print_to_spin = QSpinBox(cfg_card)
        self.print_to_spin.setRange(0, 99999)
        self.print_to_spin.setFixedWidth(104)
        self._reg_tr(lambda l: (self.print_from_spin.setSpecialValueText(tr("Tất cả", "All", "모두", lang=l)), self.print_to_spin.setSpecialValueText(tr("Tất cả", "All", "모두", lang=l))))
        self.print_from_spin.valueChanged.connect(self._on_print_page_range_changed)
        self.print_to_spin.valueChanged.connect(self._on_print_page_range_changed)
        pages_row.addWidget(self.print_from_spin)
        pages_row.addWidget(self._tr_lbl("đến", "to", "~", cfg_card))
        pages_row.addWidget(self.print_to_spin)
        pages_row.addStretch(1)
        cfg_form.addRow(self._tr_lbl("Trang:", "Pages:", "페이지:", cfg_card), pages_row)

        self.print_collate_combo = _prep_combo(QComboBox(cfg_card))
        self._reg_tr(
            lambda l: self._repopulate_combo_preserve_data(
                self.print_collate_combo,
                [
                    (tr("Theo bộ (1,2,3...)", "Collated (1,2,3...)", "한 부씩 인쇄 (1,2,3...)", lang=l), True),
                    (tr("Theo trang (1,1,2,2...)", "Uncollated (1,1,2,2...)", "페이지별 인쇄 (1,1,2,2...)", lang=l), False),
                ],
            )
        )
        cfg_form.addRow(self._tr_lbl("Thứ tự in:", "Collation:", "인쇄 순서:", cfg_card), self.print_collate_combo)

        self.print_sides_combo = _prep_combo(QComboBox(cfg_card))
        self._reg_tr(
            lambda l: self._repopulate_combo_preserve_data(
                self.print_sides_combo,
                [
                    (tr("Theo máy in", "As the printer is set", "프린터 설정대로", lang=l), "printer"),
                    (tr("Một mặt", "One side", "단면", lang=l), "one"),
                    (tr("Hai mặt, lật cạnh dài", "Both sides, long edge", "양면, 긴 쪽", lang=l), "long"),
                    (tr("Hai mặt, lật cạnh ngắn", "Both sides, short edge", "양면, 짧은 쪽", lang=l), "short"),
                ],
            )
        )
        cfg_form.addRow(self._tr_lbl("Mặt giấy:", "Sides:", "인쇄 면:", cfg_card), self.print_sides_combo)

        self.print_orient_combo = _prep_combo(QComboBox(cfg_card))
        self._reg_tr(
            lambda l: self._repopulate_combo_preserve_data(
                self.print_orient_combo,
                [
                    (tr("Hướng dọc", "Portrait Orientation", "세로 방향", lang=l), "portrait"),
                    (tr("Hướng ngang", "Landscape Orientation", "가로 방향", lang=l), "landscape"),
                ],
            )
        )
        self.print_orient_combo.currentIndexChanged.connect(self._on_print_orient_changed)
        cfg_form.addRow(self._tr_lbl("Hướng giấy:", "Orientation:", "용지 방향:", cfg_card), self.print_orient_combo)

        self.print_paper_combo = _prep_combo(QComboBox(cfg_card))
        for pinfo in self._bridge.list_paper_sizes():
            self.print_paper_combo.addItem(
                f"{pinfo['display_name']} ({pinfo['width_in']:.2f}\" x {pinfo['height_in']:.2f}\")",
                pinfo["name"],
            )
        self.print_paper_combo.currentIndexChanged.connect(self._on_print_paper_changed)
        cfg_form.addRow(self._tr_lbl("Khổ giấy:", "Paper Size:", "용지 크기:", cfg_card), self.print_paper_combo)

        self.print_margins_combo = _prep_combo(QComboBox(cfg_card))
        _margin_i18n = {
            "normal": ("Lề chuẩn", "Normal Margins", "표준 여백"),
            "wide": ("Lề rộng", "Wide Margins", "넓은 여백"),
            "narrow": ("Lề hẹp", "Narrow Margins", "좁은 여백"),
        }
        self._reg_tr(
            lambda l: self._repopulate_combo_preserve_data(
                self.print_margins_combo,
                [
                    *[
                        (
                            tr(*_margin_i18n.get(mname.lower(), (f"{mname} Margins", f"{mname} Margins", f"{mname} 여백")), lang=l),
                            mname.lower(),
                        )
                        for mname, _vals in PAGE_MARGIN_PRESETS
                    ],
                    (tr("Lề tùy chỉnh...", "Custom Margins...", "사용자 지정 여백...", lang=l), "custom"),
                ],
            )
        )
        self.print_margins_combo.currentIndexChanged.connect(self._on_print_margins_changed)
        cfg_form.addRow(self._tr_lbl("Lề trang:", "Margins:", "여백:", cfg_card), self.print_margins_combo)

        self.print_scaling_combo = _prep_combo(QComboBox(cfg_card))
        self._reg_tr(
            lambda l: self._repopulate_combo_preserve_data(
                self.print_scaling_combo,
                [
                    (tr("Không thu phóng (100%)", "No Scaling (100%)", "현재 크기로 인쇄 (100%)", lang=l), "none"),
                    (tr("Thu vừa 1 trang", "Fit Sheet on One Page", "한 페이지에 시트 맞추기", lang=l), "fit_sheet"),
                    (tr("Thu vừa tất cả cột", "Fit All Columns on One Page", "한 페이지에 모든 열 맞추기", lang=l), "fit_cols"),
                    (tr("Thu vừa tất cả hàng", "Fit All Rows on One Page", "한 페이지에 모든 행 맞추기", lang=l), "fit_rows"),
                    (tr("Tùy chỉnh tỷ lệ...", "Custom Scaling...", "사용자 지정 배율...", lang=l), "custom"),
                ],
            )
        )
        self.print_scaling_combo.currentIndexChanged.connect(self._on_print_scaling_changed)
        cfg_form.addRow(self._tr_lbl("Thu phóng:", "Scaling:", "배율:", cfg_card), self.print_scaling_combo)

        self.print_page_setup_link = self._tr_btn(QPushButton("", cfg_card), "Thiết lập trang...", "Page Setup...", "페이지 설정...")
        self.print_page_setup_link.setObjectName("linkBtn")
        self.print_page_setup_link.setCursor(Qt.CursorShape.PointingHandCursor)
        self.print_page_setup_link.clicked.connect(lambda: self.print_preview_widget.open_page_setup())
        cfg_form.addRow("", self.print_page_setup_link)

        cfg_outer.addWidget(cfg_card)
        sp_lay.addWidget(cfg_box)
        sp_lay.addStretch(1)
        settings_scroll.setWidget(settings_panel)

        self.print_preview_widget = PrintPreviewWidget(
            self._bridge, page, embedded_backstage=True, lang=self._lang
        )
        body_row.addWidget(settings_scroll)
        body_row.addWidget(self.print_preview_widget, 1)
        layout.addLayout(body_row, 1)
        self._stack.addWidget(page)

    def _ensure_printers_loaded(self) -> None:
        if self._printers_loaded:
            return
        self._printers_loaded = True
        from PySide6.QtPrintSupport import QPrinterInfo

        printers = QPrinterInfo.availablePrinters()
        default_name = QPrinterInfo.defaultPrinterName()
        with QSignalBlocker(self.printer_combo):
            self.printer_combo.clear()
            if not printers:
                self.printer_combo.addItem(tr("(Máy in mặc định / PDF)", "(System Default / PDF)", "(시스템 기본 / PDF)", lang=self._lang), "")
            else:
                def_tag = tr(" (Mặc định)", " (Default)", " (기본값)", lang=self._lang)
                for pinfo in printers:
                    pname = pinfo.printerName()
                    tag = def_tag if pname == default_name else ""
                    self.printer_combo.addItem(f"{pname}{tag}", pname)
                idx = self.printer_combo.findData(default_name)
                if idx >= 0:
                    self.printer_combo.setCurrentIndex(idx)
        self._update_printer_status()

    def _update_printer_status(self) -> None:
        pname = str(self.printer_combo.currentData() or self.printer_combo.currentText() or "")
        ready_lbl = tr("Sẵn sàng", "Ready", "준비됨", lang=self._lang)
        self.printer_status_label.setText(f"{ready_lbl} — {pname}" if pname else ready_lbl)

    def _on_printer_combo_changed(self, _idx: int) -> None:
        self._update_printer_status()

    def offer_print_objects(self, chart_id: int | None) -> None:
        """Let the table with the active cell and the chart in use be printed alone, where there are such."""
        self.print_preview_widget.set_chart(chart_id)
        there = {"table": self._bridge.get_table_at(*self._bridge.active_cell()) is not None, "chart": chart_id is not None}
        model = self.print_what_combo.model()
        for key, usable in there.items():
            idx = self.print_what_combo.findData(key)
            model.item(idx).setEnabled(usable)
            if not usable and self.print_what_combo.currentIndex() == idx:
                self.print_what_combo.setCurrentIndex(self.print_what_combo.findData("active"))
        # Excel offers the chart first when one is selected.
        if chart_id is not None:
            self.print_what_combo.setCurrentIndex(self.print_what_combo.findData("chart"))

    def _on_print_what_changed(self, _idx: int) -> None:
        mode = str(self.print_what_combo.currentData() or "active")
        self.print_preview_widget.set_print_what(mode)
        self.refresh()

    def _on_print_page_range_changed(self, _val: int) -> None:
        fp = int(self.print_from_spin.value())
        tp = int(self.print_to_spin.value())
        self.print_preview_widget.set_page_range(fp if fp > 0 else None, tp if tp > 0 else None)

    def _on_print_orient_changed(self, _idx: int) -> None:
        orient = str(self.print_orient_combo.currentData() or "portrait")
        self._bridge.set_page_setup({"orientation": orient})

    def _on_print_paper_changed(self, _idx: int) -> None:
        paper = str(self.print_paper_combo.currentData() or "letter")
        self._bridge.set_page_setup({"paper_size": paper})

    def _on_print_margins_changed(self, _idx: int) -> None:
        key = str(self.print_margins_combo.currentData() or "normal")
        if key == "custom":
            self.print_preview_widget.open_page_setup()
            return
        for name, vals in PAGE_MARGIN_PRESETS:
            if name.lower() == key:
                self._bridge.set_page_setup({"margins": dict(vals)})
                return

    def _on_print_scaling_changed(self, _idx: int) -> None:
        key = str(self.print_scaling_combo.currentData() or "none")
        if key == "custom":
            self.print_preview_widget.open_page_setup()
            return
        if key == "none":
            self._bridge.set_page_setup({"fit_to_page": False, "scale": 100})
        elif key == "fit_sheet":
            self._bridge.set_page_setup({"fit_to_page": True, "fit_to_width": 1, "fit_to_height": 1})
        elif key == "fit_cols":
            self._bridge.set_page_setup({"fit_to_page": True, "fit_to_width": 1, "fit_to_height": 0})
        elif key == "fit_rows":
            self._bridge.set_page_setup({"fit_to_page": True, "fit_to_width": 0, "fit_to_height": 1})

    def _on_backstage_print_clicked(self) -> None:
        self._ensure_printers_loaded()
        pname = str(self.printer_combo.currentData() or "")
        fp = int(self.print_from_spin.value())
        tp = int(self.print_to_spin.value())
        copies = int(self.print_copies_spin.value())
        collate = bool(self.print_collate_combo.currentData())
        try:
            written = self.print_preview_widget.print_to_named_printer(
                pname or None,
                copies=copies,
                collate=collate,
                sides=str(self.print_sides_combo.currentData() or "printer"),
                from_page=fp if fp > 0 else None,
                to_page=tp if tp > 0 else None,
            )
        except OSError:
            self.print_preview_widget.report_printer_failure()
            return
        where = pname or tr("máy in mặc định", "the default printer", "기본 프린터", lang=self._lang)
        self.printer_status_label.setText(
            tr(f"Đã gửi {written} trang tới {where}", f"Sent {written} page(s) to {where}", f"{where}(으)로 {written}페이지를 보냈습니다", lang=self._lang)
            if written
            else tr("Không có gì để in.", "There is nothing to print.", "인쇄할 내용이 없습니다.", lang=self._lang)
        )

    def export_print_pdf(self, path: str | Path, *, all_sheets: bool | None = None) -> int:
        return self.print_preview_widget.export_pdf(path, all_sheets=all_sheets)

    @staticmethod
    def _repopulate_combo_preserve_data(combo: QComboBox, items: list[tuple[str, Any]]) -> None:
        cur = combo.currentData() if combo.count() else None
        with QSignalBlocker(combo):
            combo.clear()
            for lbl, data in items:
                combo.addItem(lbl, data)
            if cur is not None:
                idx = combo.findData(cur)
                if idx >= 0:
                    combo.setCurrentIndex(idx)

    def _build_options_page(self) -> None:
        page, layout = self._page_shell(
            "Options",
            "Workbook calculation, date system, and display preferences.",
            sec_key="Options",
            sub_tr=(
                "Tùy chọn tính toán công thức, hệ thống ngày, giao diện và ngôn ngữ.",
                "Workbook calculation, date system, and display preferences.",
                "통합 문서 계산, 날짜 체계, 테마 및 언어 기본 설정입니다.",
            ),
        )

        calc_box = self._tr_group("Công thức && Tính toán", "Formulas && Calculation", "수식 및 계산", page)
        calc_outer = QVBoxLayout(calc_box)
        calc_outer.setContentsMargins(0, 6, 0, 4)
        calc_outer.setSpacing(10)
        calc_outer.addWidget(self._make_hline(calc_box))

        calc_card = QFrame(calc_box)
        calc_card.setObjectName("bsCardPanel")
        calc_layout = QFormLayout(calc_card)
        calc_layout.setContentsMargins(16, 12, 16, 12)
        calc_layout.setHorizontalSpacing(18)
        calc_layout.setVerticalSpacing(9)

        calc_mode_row = QHBoxLayout()
        calc_mode_row.setSpacing(10)
        self.calc_mode_combo = QComboBox(calc_card)
        self.calc_mode_combo.setMaximumWidth(280)
        self._reg_tr(
            lambda l: self._repopulate_combo_preserve_data(
                self.calc_mode_combo,
                [
                    (tr("Tự động", "Automatic", "자동", lang=l), "auto"),
                    (tr("Tự động trừ Bảng dữ liệu", "Automatic Except for Data Tables", "데이터 테이블 제외 자동", lang=l), "auto_except_tables"),
                    (tr("Thủ công", "Manual", "수동", lang=l), "manual"),
                ],
            )
        )
        self.calc_mode_combo.currentIndexChanged.connect(self._on_calc_mode_changed)

        self.calc_now_btn = self._tr_btn(QPushButton("", calc_card), "Tính toán ngay (F9)", "Calculate Now (F9)", "지금 계산 (F9)")
        self.calc_now_btn.setObjectName("primaryBtn")
        self.calc_now_btn.setFixedWidth(168)
        self.calc_now_btn.clicked.connect(self._on_recalc_clicked)
        calc_mode_row.addWidget(self.calc_mode_combo)
        calc_mode_row.addWidget(self.calc_now_btn)
        calc_mode_row.addStretch(1)
        calc_layout.addRow(self._tr_lbl("Tính toán sổ tính:", "Workbook Calculation:", "통합 문서 계산:", calc_card), calc_mode_row)

        self.iter_enabled_chk = self._tr_btn(QCheckBox("", calc_card), "Bật tính lặp vòng", "Enable iterative calculation", "반복 계산 사용")
        self.iter_enabled_chk.setObjectName("backstage_iter_enabled_chk")
        self.iter_enabled_chk.toggled.connect(self._on_iter_enabled_toggled)
        calc_layout.addRow(self._tr_lbl("Tham chiếu vòng:", "Circular References:", "순환 참조:", calc_card), self.iter_enabled_chk)

        iter_params = QHBoxLayout()
        iter_params.setSpacing(8)
        self.iter_max_spin = QSpinBox(calc_card)
        self.iter_max_spin.setObjectName("backstage_iter_max_spin")
        self.iter_max_spin.setRange(1, 32767)
        self.iter_max_spin.setValue(100)
        self.iter_max_spin.setFixedWidth(90)
        self.iter_max_spin.valueChanged.connect(self._on_iter_max_changed)
        self.iter_change_input = QLineEdit(calc_card)
        self.iter_change_input.setObjectName("backstage_iter_change_input")
        self.iter_change_input.setValidator(QDoubleValidator(0.0, 1e12, 12, self.iter_change_input))
        self.iter_change_input.setFixedWidth(120)
        self.iter_change_input.editingFinished.connect(self._on_iter_change_committed)
        iter_params.addWidget(self._tr_lbl("Số lần lặp tối đa:", "Maximum Iterations:", "최대 반복 횟수:", calc_card))
        iter_params.addWidget(self.iter_max_spin)
        iter_params.addSpacing(8)
        iter_params.addWidget(self._tr_lbl("Mức thay đổi tối đa:", "Maximum Change:", "최대 변화값:", calc_card))
        iter_params.addWidget(self.iter_change_input)
        iter_params.addStretch(1)
        calc_layout.addRow("", iter_params)

        self.r1c1_chk = self._tr_btn(QCheckBox("", calc_card), "Dùng kiểu tham chiếu R1C1", "Use R1C1 reference style", "R1C1 참조 스타일 사용")
        self.r1c1_chk.setObjectName("backstage_r1c1_chk")
        self.r1c1_chk.toggled.connect(self._on_r1c1_toggled)
        calc_layout.addRow(self._tr_lbl("Làm việc với công thức:", "Working with formulas:", "수식 작업:", calc_card), self.r1c1_chk)

        self.date_1904_chk = self._tr_btn(QCheckBox("", calc_card), "Dùng hệ thống ngày 1904", "Use 1904 date system", "1904 날짜 체계 사용")
        self.date_1904_chk.toggled.connect(self._on_date_1904_toggled)
        calc_layout.addRow(self._tr_lbl("Khi tính sổ tính này:", "When calculating this workbook:", "통합 문서 계산 시:", calc_card), self.date_1904_chk)
        calc_outer.addWidget(calc_card)
        layout.addWidget(calc_box)

        disp_box = self._tr_group("Tùy chọn Hiển thị && Ngôn ngữ", "Display Options", "표시 및 언어 옵션", page)
        disp_outer = QVBoxLayout(disp_box)
        disp_outer.setContentsMargins(0, 6, 0, 4)
        disp_outer.setSpacing(10)
        disp_outer.addWidget(self._make_hline(disp_box))

        disp_card = QFrame(disp_box)
        disp_card.setObjectName("bsCardPanel")
        disp_layout = QVBoxLayout(disp_card)
        disp_layout.setContentsMargins(16, 12, 16, 12)
        disp_layout.setSpacing(8)

        self.show_gridlines_chk = self._tr_btn(QCheckBox("", disp_card), "Hiện đường lưới", "Show gridlines", "눈금선 표시")
        self.show_gridlines_chk.setChecked(True)
        self.show_gridlines_chk.toggled.connect(self.show_gridlines_toggled.emit)

        self.show_headings_chk = self._tr_btn(QCheckBox("", disp_card), "Hiện tiêu đề hàng và cột", "Show row and column headings", "행/열 머리글 표시")
        self.show_headings_chk.setChecked(True)
        self.show_headings_chk.toggled.connect(self.show_headings_toggled.emit)

        self.show_formula_bar_chk = self._tr_btn(QCheckBox("", disp_card), "Hiện thanh công thức", "Show formula bar", "수식 입력줄 표시")
        self.show_formula_bar_chk.setChecked(True)
        self.show_formula_bar_chk.toggled.connect(self.show_formula_bar_toggled.emit)

        lang_row = QHBoxLayout()
        lang_row.setSpacing(10)
        lang_lbl = self._tr_lbl("Ngôn ngữ giao diện:", "Interface Language:", "UI 언어:", disp_card)
        self.language_combo = QComboBox(disp_card)
        self.language_combo.setObjectName("backstage_language_combo")
        self.language_combo.setMaximumWidth(180)
        for code, label in SUPPORTED_LANGUAGES:
            self.language_combo.addItem(label, code)
        with QSignalBlocker(self.language_combo):
            li = self.language_combo.findData(self._lang)
            if li >= 0:
                self.language_combo.setCurrentIndex(li)
        self.language_combo.currentIndexChanged.connect(self._on_language_combo_changed)
        lang_row.addWidget(lang_lbl)
        lang_row.addWidget(self.language_combo)
        lang_row.addStretch(1)

        theme_row = QHBoxLayout()
        theme_row.setSpacing(10)
        theme_lbl = self._tr_lbl("Giao diện ứng dụng:", "App Theme:", "앱 테마:", disp_card)
        self.office_theme_combo = QComboBox(disp_card)
        self.office_theme_combo.setObjectName("backstage_office_theme_combo")
        self.office_theme_combo.setMaximumWidth(180)
        self._reg_tr(
            lambda l: self._repopulate_combo_preserve_data(
                self.office_theme_combo,
                [
                    (t("bs.theme.colorful", lang=l), "colorful"),
                    (t("bs.theme.white", lang=l), "white"),
                    (t("bs.theme.dark", lang=l), "dark"),
                ],
            )
        )
        self.office_theme_combo.currentIndexChanged.connect(self._on_office_theme_combo_changed)
        theme_row.addWidget(theme_lbl)
        theme_row.addWidget(self.office_theme_combo)
        theme_row.addStretch(1)

        self.trusted_macros_chk = self._tr_btn(QCheckBox("", disp_card), "Bật sự kiện tài liệu VBA (sổ tính tin cậy)", "Enable VBA document events (trusted workbook)", "VBA 문서 이벤트 사용 (신뢰할 수 있는 통합 문서)")
        self.trusted_macros_chk.setObjectName("backstage_trusted_macros_chk")
        self.trusted_macros_chk.setChecked(bool(self._bridge.trusted_macros))
        self.trusted_macros_chk.toggled.connect(self._on_trusted_macros_toggled)

        self.external_webservice_chk = self._tr_btn(
            QCheckBox("", disp_card),
            "Bật kết nối mạng WEBSERVICE ngoài (sổ tính này)",
            "Enable external WEBSERVICE network calls (this workbook)",
            "외부 WEBSERVICE 네트워크 호출 사용 (이 통합 문서)",
        )
        self.external_webservice_chk.setObjectName("backstage_external_webservice_chk")
        self.external_webservice_chk.setChecked(bool(self._bridge.external_webservice_enabled))
        self.external_webservice_chk.toggled.connect(self._on_external_webservice_toggled)

        ar_row = QHBoxLayout()
        ar_row.setSpacing(8)
        self.autorecover_chk = self._tr_btn(QCheckBox("", disp_card), "Tự động lưu bản khôi phục sau mỗi", "Save AutoRecover information every", "자동 복구 정보 저장 간격")
        self.autorecover_chk.setObjectName("backstage_autorecover_chk")
        self.autorecover_chk.setChecked(self._autorecover_enabled)
        self.autorecover_chk.toggled.connect(self._on_autorecover_toggled)
        self.autorecover_spin = QSpinBox(disp_card)
        self.autorecover_spin.setObjectName("backstage_autorecover_spin")
        self.autorecover_spin.setRange(1, 120)
        self._reg_tr(lambda l: self.autorecover_spin.setSuffix(tr(" phút", " min", "분", lang=l)))
        self.autorecover_spin.setValue(self._autorecover_interval_min)
        self.autorecover_spin.setEnabled(self._autorecover_enabled)
        self.autorecover_spin.valueChanged.connect(self._on_autorecover_interval_changed)
        ar_row.addWidget(self.autorecover_chk)
        ar_row.addWidget(self.autorecover_spin)
        ar_row.addStretch(1)

        disp_layout.addWidget(self.show_gridlines_chk)
        disp_layout.addWidget(self.show_headings_chk)
        disp_layout.addWidget(self.show_formula_bar_chk)
        disp_layout.addLayout(lang_row)
        disp_layout.addLayout(theme_row)
        disp_layout.addWidget(self.trusted_macros_chk)
        disp_layout.addWidget(self.external_webservice_chk)
        disp_layout.addLayout(ar_row)
        disp_outer.addWidget(disp_card)
        layout.addWidget(disp_box)
        layout.addStretch(1)
        self._finalize_page(page, scrollable=True)

    def _on_office_theme_combo_changed(self, _idx: int) -> None:
        key = str(self.office_theme_combo.currentData() or "colorful")
        self._office_theme = key
        self.office_theme_changed.emit(key)

    def _on_language_combo_changed(self, _idx: int) -> None:
        code = str(self.language_combo.currentData() or "vi")
        self.language_changed.emit(code)

    def apply_language(self, lang: str) -> None:
        """Retranslate all Backstage sections, controls, and metrics live."""
        self._lang = normalize_language(lang)
        self._brand_sub_lbl.setText(t("bs.subtitle", lang=self._lang))
        self.back_btn.setText(t("bs.back", lang=self._lang))
        self.back_btn.setToolTip(t("bs.back_tip", lang=self._lang))
        for sec, btn in self._nav_buttons.items():
            btn.setText(t(f"bs.sec.{sec}", lang=self._lang))
        if hasattr(self, "language_combo"):
            with QSignalBlocker(self.language_combo):
                li = self.language_combo.findData(self._lang)
                if li >= 0:
                    self.language_combo.setCurrentIndex(li)
        for fn in self._tr_updaters:
            fn(self._lang)
        if hasattr(self, "print_preview_widget"):
            self.print_preview_widget.set_language(self._lang)
        if getattr(self, "_printers_loaded", False):
            self._update_printer_status()
        if hasattr(self, "templates_list"):
            self._populate_templates()
            self._brand_artwork_loaded = False
            self._ensure_brand_artwork()
        self.refresh()

    def _on_trusted_macros_toggled(self, checked: bool) -> None:
        self._bridge.set_trusted_macros(bool(checked))
        self.trusted_macros_toggled.emit(bool(checked))

    def _on_external_webservice_toggled(self, checked: bool) -> None:
        self._bridge.set_external_webservice_enabled(bool(checked))
        self.external_webservice_toggled.emit(bool(checked))

    def _on_autorecover_toggled(self, checked: bool) -> None:
        self._autorecover_enabled = bool(checked)
        self.autorecover_spin.setEnabled(self._autorecover_enabled)
        self.autorecover_toggled.emit(self._autorecover_enabled)

    def _on_autorecover_interval_changed(self, val: int) -> None:
        self._autorecover_interval_min = max(1, min(120, int(val)))
        self.autorecover_interval_changed.emit(self._autorecover_interval_min)

    def set_autorecover_prefs(self, enabled: bool, interval_minutes: int) -> None:
        """Sync AutoRecover controls cleanly without emitting signals."""
        self._autorecover_enabled = bool(enabled)
        self._autorecover_interval_min = max(1, min(120, int(interval_minutes)))
        with QSignalBlocker(self.autorecover_chk):
            self.autorecover_chk.setChecked(self._autorecover_enabled)
        with QSignalBlocker(self.autorecover_spin):
            self.autorecover_spin.setValue(self._autorecover_interval_min)
            self.autorecover_spin.setEnabled(self._autorecover_enabled)

    def set_office_theme(self, theme_name: str) -> None:
        """Sync the Office Theme selector cleanly without re-emitting."""
        from hms_excel.ui.theme import normalize_theme_name

        key = normalize_theme_name(theme_name)
        self._office_theme = key
        with QSignalBlocker(self.office_theme_combo):
            idx = self.office_theme_combo.findData(key)
            if idx >= 0:
                self.office_theme_combo.setCurrentIndex(idx)

    def set_lan_status_text(self, text: str) -> None:
        """Update the LAN sharing status readout on Backstage Info."""
        self._lan_status_text = text.strip()
        if hasattr(self, "info_lan_status_label"):
            self.info_lan_status_label.setText(
                self._lan_status_text
                or tr("Cá nhân (Chưa chia sẻ LAN)", "Private (Not shared on LAN)", "개인 (LAN 공유 안 됨)", lang=self._lang)
            )

    def apply_theme(self, palette) -> None:
        """Apply ``ThemePalette`` styling to the Backstage rail and pages."""
        self._office_theme = str(getattr(palette, "name", self._office_theme))
        rail_bg = palette.ribbon_header_bg if palette.is_dark else palette.accent
        rail_hover = palette.ribbon_header_hover if palette.is_dark else palette.accent_dark
        self._rail.setStyleSheet(f"QFrame {{ background-color: {rail_bg}; color: #FFFFFF; }}")
        self.back_btn.setStyleSheet(
            "QToolButton { background: transparent; color: #FFFFFF; border: none;"
            "  text-align: left; padding: 6px 18px; font-weight: 600; font-size: 10pt; }"
            f"QToolButton:hover {{ background-color: {rail_hover}; }}"
        )
        nav_style = (
            "QToolButton { background: transparent; color: #FFFFFF; border: none;"
            "  text-align: left; padding: 8px 22px; font-size: 10pt; }"
            f"QToolButton:hover {{ background-color: {rail_hover}; }}"
            f"QToolButton:checked {{ background-color: {rail_hover}; font-weight: 600; border-left: 4px solid #FFFFFF; }}"
        )
        for btn in self._nav_buttons.values():
            btn.setStyleSheet(nav_style)
        if hasattr(self, "_caption_bar") and hasattr(self, "caption_buttons"):
            self._caption_bar.setStyleSheet(f"background-color: {palette.grid_bg};")
            cap_hover = palette.header_active_bg if palette.is_dark else "#E1DFDD"
            self.caption_buttons.apply_colors(palette.cell_text, cap_hover)
        card_bg = "#262729" if palette.is_dark else "#F8F9FA"
        tile_bg = "#2D2E30" if palette.is_dark else "#FFFFFF"
        divider_col = "#3A3B3D" if palette.is_dark else "#E1DFDD"
        sec_title_col = palette.cell_text if palette.is_dark else palette.accent_dark
        self._stack.setStyleSheet(
            f"QStackedWidget {{ background-color: {palette.grid_bg}; color: {palette.cell_text}; }}"
            "QScrollArea, #backstage_scroll_viewport, #backstage_scroll_page { background: transparent; border: none; }"
            f"QLabel, QCheckBox {{ color: {palette.cell_text}; }}"
            f"QLabel#bsSectionHeading {{ font-size: 11pt; font-weight: 600; color: {sec_title_col}; }}"
            f"QLabel#bsSubSectionTitle {{ font-size: 10pt; font-weight: 600; color: {sec_title_col}; margin-top: 6px; }}"
            f"QLabel#bsPropKey {{ color: {palette.subtle_text}; }}"
            f"QLabel#bsStatusMeta {{ color: {palette.subtle_text}; }}"
            f"QFrame#bsDivider {{ background-color: {divider_col}; border: none; }}"
            f"QFrame#bsCardPanel {{ background-color: {card_bg}; border: 1px solid {divider_col}; border-radius: 4px; }}"
            f"QGroupBox#bsFlatSection {{ border: none; background: transparent; margin-top: 22px; padding: 6px 0px 0px 0px; font-size: 11pt; font-weight: 600; color: {sec_title_col}; }}"
            f"QGroupBox#bsFlatSection::title {{ subcontrol-origin: margin; subcontrol-position: top left; left: 0px; top: 0px; padding: 0px 0px 4px 0px; background: transparent; color: {sec_title_col}; }}"
            f"QGroupBox {{ border: 1px solid {divider_col}; border-radius: 3px; margin-top: 10px; padding: 10px; font-weight: 600; color: {palette.cell_text}; }}"
            f"QGroupBox::title {{ subcontrol-origin: margin; left: 10px; padding: 0 4px; }}"
            f"QPushButton {{ background-color: {palette.header_bg}; color: {palette.cell_text}; border: 1px solid {palette.grid_line}; padding: 6px 14px; border-radius: 3px; }}"
            f"QPushButton:hover {{ background-color: {palette.accent_tint}; border-color: {palette.accent}; }}"
            f"QPushButton#bsActionTile {{ background-color: {tile_bg}; color: {palette.cell_text}; border: 1px solid {divider_col}; border-radius: 3px; padding: 8px 12px; text-align: left; font-weight: 500; }}"
            f"QPushButton#bsActionTile:hover {{ background-color: {palette.accent_tint}; border-color: {palette.accent}; }}"
            f"QPushButton#compactActionBtn {{ padding: 5px 8px; }}"
            f"QPushButton#linkBtn {{ background: transparent; border: none; color: {palette.header_active_text}; padding: 3px 2px; text-align: left; font-weight: 600; }}"
            f"QPushButton#linkBtn:hover {{ background: transparent; border: none; text-decoration: underline; }}"
            f"QPushButton#primaryBtn {{ background-color: {palette.accent}; color: #FFFFFF; border: 1px solid {palette.accent_dark}; border-radius: 3px; font-weight: 600; padding: 6px 14px; }}"
            f"QPushButton#primaryBtn:hover {{ background-color: {palette.accent_dark}; }}"
            f"QComboBox, QSpinBox, QLineEdit {{ background-color: {palette.control_bg}; color: {palette.cell_text}; border: 1px solid {palette.control_border}; padding: 4px 8px; border-radius: 2px; }}"
            f"QComboBox {{ min-width: 108px; }}"
        )
        for lbl in self._header_labels:
            lbl.setStyleSheet(f"color: {palette.header_active_text};")
        for lbl in self._sub_labels:
            lbl.setStyleSheet(f"color: {palette.subtle_text};")
        if getattr(self, "_brand_artwork_loaded", False):
            if hasattr(self, "new_workbook_btn"):
                self.new_workbook_btn.setIcon(render_command_icon("file_new", light=True, size=18, theme_name=palette.name))
            if hasattr(self, "open_template_btn"):
                self.open_template_btn.setIcon(
                    render_command_icon("file_open", light=palette.is_dark, size=18, theme_name=palette.name)
                )
        if hasattr(self, "templates_list"):
            self.templates_list.setStyleSheet(
                f"QListWidget#bsTemplateGrid {{ background: transparent; color: {palette.cell_text}; border: none; outline: none; }}"
                f"QListWidget#bsTemplateGrid::item {{ background-color: {tile_bg}; border: 1px solid {divider_col}; border-radius: 4px; padding: 12px 8px; color: {palette.cell_text}; }}"
                f"QListWidget#bsTemplateGrid::item:hover {{ background-color: {palette.accent_tint}; border-color: {palette.accent}; }}"
                f"QListWidget#bsTemplateGrid::item:selected {{ background-color: {palette.accent_tint}; border: 2px solid {palette.accent}; color: {palette.cell_text}; }}"
            )
        if hasattr(self, "recent_files_list"):
            self.recent_files_list.setStyleSheet(
                f"QListWidget#bsRecentList {{ background: {card_bg}; color: {palette.cell_text}; border: 1px solid {divider_col}; border-radius: 4px; padding: 4px; outline: none; }}"
                f"QListWidget#bsRecentList::item {{ padding: 8px 10px; border-radius: 3px; border-bottom: 1px solid {divider_col}; }}"
                f"QListWidget#bsRecentList::item:hover {{ background-color: {palette.accent_tint}; }}"
                f"QListWidget#bsRecentList::item:selected {{ background-color: {palette.accent_tint}; color: {palette.cell_text}; border-left: 3px solid {palette.accent}; }}"
            )

    def _build_close_page(self) -> None:
        page, layout = self._page_shell(
            "Close",
            "Close Backstage or exit the current workbook session.",
            sec_key="Close",
            sub_tr=(
                "Đóng trình đơn Tệp hoặc thoát phiên làm việc bảng tính hiện tại.",
                "Close Backstage or exit the current workbook session.",
                "백스테이지를 닫거나 현재 통합 문서 창을 종료합니다.",
            ),
        )
        btn_row = QHBoxLayout()
        self.close_btn = self._tr_btn(QPushButton("", page), "Quay lại bảng tính", "Return to Workbook", "통합 문서로 돌아가기")
        self.close_btn.setObjectName("primaryBtn")
        self.close_btn.clicked.connect(self.back_requested.emit)
        self.exit_btn = self._tr_btn(QPushButton("", page), "Đóng cửa sổ", "Close Window", "창 닫기")
        self.exit_btn.clicked.connect(self.close_requested.emit)
        btn_row.addWidget(self.close_btn)
        btn_row.addWidget(self.exit_btn)
        btn_row.addStretch(1)
        layout.addLayout(btn_row)
        layout.addStretch(1)
        self._stack.addWidget(page)

    def _on_calc_mode_changed(self, _index: int) -> None:
        mode = self.calc_mode_combo.currentData()
        if isinstance(mode, str):
            self._bridge.set_calc_mode(mode)

    def _on_r1c1_toggled(self, checked: bool) -> None:
        self._bridge.set_r1c1_mode(bool(checked))

    def _on_iter_enabled_toggled(self, checked: bool) -> None:
        self._bridge.set_iterate(bool(checked))

    def _on_iter_max_changed(self, value: int) -> None:
        self._bridge.set_iterate_count(int(value))

    def _on_iter_change_committed(self) -> None:
        raw = self.iter_change_input.text().strip()
        try:
            delta = float(raw)
        except ValueError:
            self.refresh()
            return
        if delta < 0.0:
            self.refresh()
            return
        self._bridge.set_iterate_delta(delta)

    def _on_date_1904_toggled(self, checked: bool) -> None:
        self._bridge.set_date_1904(bool(checked))

    def _on_recalc_clicked(self) -> None:
        self._bridge.recalculate()
        self.recalculate_requested.emit()
        self.refresh()

    def sync_display_flags(
        self,
        *,
        show_gridlines: bool,
        show_headings: bool,
        show_formula_bar: bool,
    ) -> None:
        with QSignalBlocker(self.show_gridlines_chk):
            self.show_gridlines_chk.setChecked(bool(show_gridlines))
        with QSignalBlocker(self.show_headings_chk):
            self.show_headings_chk.setChecked(bool(show_headings))
        with QSignalBlocker(self.show_formula_bar_chk):
            self.show_formula_bar_chk.setChecked(bool(show_formula_bar))

    def refresh(self) -> None:
        sheet = self._bridge.active_sheet()
        bounds = self._bridge.used_range(sheet)
        empty_tok = tr("(trống)", "(empty)", "(비어 있음)", lang=self._lang)
        if bounds is None:
            used_str = empty_tok
        else:
            (r0, c0), (r1, c1) = bounds
            used_str = f"{coord_to_a1(r0, c0)}:{coord_to_a1(r1, c1)}"

        calc_mode = self._bridge.get_calc_mode()
        date_1904 = self._bridge.get_date_1904()
        freeze = self._bridge.get_freeze_panes(sheet)
        merges = self._bridge.merged_ranges(sheet)
        tiles = self._bridge.allocated_chunk_count(sheet)

        cur_path = self._bridge.current_file_path
        dirty = self._bridge.is_dirty
        unsaved_txt = tr("Sổ tính chưa lưu (Book1)", "Unsaved workbook (Book1)", "저장되지 않은 통합 문서 (Book1)", lang=self._lang)
        self.info_file_path_label.setText(cur_path if cur_path else unsaved_txt)
        self.info_dirty_label.setText(
            tr("Đã sửa (chưa lưu thay đổi)", "Modified (unsaved changes)", "수정됨 (저장 안 됨)", lang=self._lang)
            if dirty
            else tr("Đã lưu / Sạch", "Saved / Clean", "저장됨", lang=self._lang)
        )
        self.save_path_label.setText(
            tr(f"Tệp hiện tại: {cur_path}", f"Current file: {cur_path}", f"현재 파일: {cur_path}", lang=self._lang)
            if cur_path
            else unsaved_txt
        )

        with QSignalBlocker(self.recent_files_list):
            self.recent_files_list.clear()
            for rpath in self._bridge.recent_files:
                item = QListWidgetItem(rpath)
                item.setData(Qt.ItemDataRole.UserRole, rpath)
                self.recent_files_list.addItem(item)

        self.info_sheet_label.setText(sheet)
        self.info_sheets_count_label.setText(str(len(self._bridge.sheet_names())))
        self.info_used_range_label.setText(used_str)
        ps = self._bridge.get_page_setup(sheet)
        if hasattr(self, "print_preview_widget"):
            self.print_preview_widget.refresh()
            pg_cnt = self.print_preview_widget.total_pages()
            has_content = self.print_preview_widget.has_printable_content()
        else:
            pg_cnt = int(self._bridge.compute_print_pages(sheet).get("total_pages", 0))
            has_content = pg_cnt > 0
        empty_suffix = "" if has_content else f" {empty_tok}"
        raw_orient = str(ps.get("orientation", "portrait")).lower()
        orient_txt = (
            tr("Ngang", "Landscape", "가로", lang=self._lang)
            if raw_orient == "landscape"
            else tr("Dọc", "Portrait", "세로", lang=self._lang)
        )
        paper_up = str(ps.get("paper_size", "letter")).upper()
        self.print_range_label.setText(
            tr(
                f"Phạm vi: {used_str}   |   Khổ giấy: {paper_up}   |   Hướng: {orient_txt}   |   Trang: {pg_cnt}{empty_suffix}",
                f"Range: {used_str}   |   Paper: {paper_up}   |   Orientation: {orient_txt}   |   Pages: {pg_cnt}{empty_suffix}",
                f"범위: {used_str}   |   용지: {paper_up}   |   방향: {orient_txt}   |   페이지: {pg_cnt}{empty_suffix}",
                lang=self._lang,
            )
        )
        if hasattr(self, "print_orient_combo"):
            with QSignalBlocker(self.print_orient_combo):
                oi = self.print_orient_combo.findData(ps.get("orientation", "portrait"))
                if oi >= 0:
                    self.print_orient_combo.setCurrentIndex(oi)
            with QSignalBlocker(self.print_paper_combo):
                pi = self.print_paper_combo.findData(ps.get("paper_size", "letter"))
                if pi >= 0:
                    self.print_paper_combo.setCurrentIndex(pi)
            with QSignalBlocker(self.print_margins_combo):
                m_cur = ps.get("margins", {})
                matched_m = "custom"
                for mname, mvals in PAGE_MARGIN_PRESETS:
                    if all(abs(float(m_cur.get(k, 0.0)) - mvals[k]) < 0.02 for k in mvals):
                        matched_m = mname.lower()
                        break
                mi = self.print_margins_combo.findData(matched_m)
                if mi >= 0:
                    self.print_margins_combo.setCurrentIndex(mi)
            with QSignalBlocker(self.print_scaling_combo):
                if not ps.get("fit_to_page", False) and int(ps.get("scale", 100)) == 100:
                    sc_key = "none"
                elif ps.get("fit_to_page", False) and int(ps.get("fit_to_width", 0)) == 1 and int(ps.get("fit_to_height", 0)) == 1:
                    sc_key = "fit_sheet"
                elif ps.get("fit_to_page", False) and int(ps.get("fit_to_width", 0)) == 1 and int(ps.get("fit_to_height", 0)) == 0:
                    sc_key = "fit_cols"
                elif ps.get("fit_to_page", False) and int(ps.get("fit_to_width", 0)) == 0 and int(ps.get("fit_to_height", 0)) == 1:
                    sc_key = "fit_rows"
                else:
                    sc_key = "custom"
                si = self.print_scaling_combo.findData(sc_key)
                if si >= 0:
                    self.print_scaling_combo.setCurrentIndex(si)
        prot = self._bridge.get_protection_status(sheet)
        prot_parts = []
        if self._bridge.has_encryption_password:
            prot_parts.append("Encrypted (AES-256)")
        if prot.get("sheet_protected"):
            prot_parts.append("Sheet Protected")
        wp = prot.get("workbook_protection") or {}
        if wp.get("lock_structure"):
            prot_parts.append("Structure Locked")
        self.info_protection_label.setText(
            ", ".join(prot_parts)
            if prot_parts
            else tr("Chưa bật bảo vệ", "No protection active", "보호 설정 없음", lang=self._lang)
        )
        self.info_tiles_label.setText(str(tiles))
        if calc_mode == "manual":
            calc_lbl = tr("Thủ công", "Manual", "수동", lang=self._lang)
        elif calc_mode == "auto_except_tables":
            calc_lbl = tr("Tự động trừ Bảng dữ liệu", "Automatic Except for Data Tables", "데이터 테이블 제외 자동", lang=self._lang)
        else:
            calc_lbl = tr("Tự động", "Automatic", "자동", lang=self._lang)
        self.info_calc_mode_label.setText(calc_lbl)
        self.info_date_1904_label.setText(
            tr("Hệ ngày 1904", "1904 Date System", "1904 날짜 체계", lang=self._lang)
            if date_1904
            else tr("Hệ ngày 1900", "1900 Date System", "1900 날짜 체계", lang=self._lang)
        )
        self.info_freeze_label.setText(
            tr(f"{freeze[0]} hàng, {freeze[1]} cột", f"{freeze[0]} row(s), {freeze[1]} col(s)", f"{freeze[0]}행, {freeze[1]}열", lang=self._lang)
        )
        self.info_merges_label.setText(str(len(merges)))
        vba_info = self._bridge.vba_project_info()
        vba_mods = self._bridge.list_vba_modules()
        if vba_info is not None or vba_mods:
            pname = (vba_info or {}).get("project_name") or "VBAProject"
            self.info_vba_label.setText(
                tr(f"{pname} ({len(vba_mods)} mô-đun)", f"{pname} ({len(vba_mods)} module(s))", f"{pname} ({len(vba_mods)}개 모듈)", lang=self._lang)
            )
        else:
            self.info_vba_label.setText(tr("Không có", "None", "없음", lang=self._lang))
        xlls = self._bridge.list_xll_addins()
        if xlls:
            fn_tot = sum(len(x.get("functions", [])) for x in xlls)
            self.info_xll_label.setText(
                tr(f"Đã nạp {len(xlls)} ({fn_tot} hàm UDF)", f"{len(xlls)} loaded ({fn_tot} UDF(s))", f"{len(xlls)}개 로드됨 (UDF {fn_tot}개)", lang=self._lang)
            )
        else:
            self.info_xll_label.setText(tr("Không có", "None", "없음", lang=self._lang))
        insp = self._bridge.inspect_document()
        c_n = int(insp.get("comments_count", 0))
        tc_n = int(insp.get("threaded_comments_count", 0))
        ink_n = int(insp.get("ink_strokes_count", 0))
        trk_n = int(insp.get("track_changes_count", 0))
        self.info_comments_label.setText(
            tr(
                f"{c_n} ghi chú, {tc_n} chuỗi trao đổi, {ink_n} nét mực, {trk_n} thay đổi theo dõi",
                f"{c_n} note(s), {tc_n} threaded, {ink_n} ink stroke(s), {trk_n} tracked change(s)",
                f"메모 {c_n}개, 스레드 {tc_n}개, 잉크 {ink_n}개, 변경 추적 {trk_n}개",
                lang=self._lang,
            )
        )
        sig_n = int(insp.get("xml_signatures_count", 0))
        self.info_signatures_label.setText(
            tr(f"Có {sig_n} chữ ký XML", f"{sig_n} XML signature(s) present", f"XML 서명 {sig_n}개", lang=self._lang)
            if sig_n
            else tr("Chưa ký số", "Unsigned", "서명되지 않음", lang=self._lang)
        )
        self.info_accessibility_label.setText("QAccessible UIA Active")
        self.info_lan_status_label.setText(
            self._lan_status_text
            or tr("Cá nhân (Chưa chia sẻ LAN)", "Private (Not shared on LAN)", "개인 (LAN 공유 안 됨)", lang=self._lang)
        )

        if self._storage_mode_text:
            self.info_storage_mode_label.setText(self._storage_mode_text)
        else:
            from hms_excel.runtime_paths import get_runtime_paths

            rt = get_runtime_paths()
            mode_tag = "Portable" if rt.portable else tr("Cài đặt", "Installed", "설치형", lang=self._lang)
            self.info_storage_mode_label.setText(f"{mode_tag} ({rt.data_dir})")

        with QSignalBlocker(self.calc_mode_combo):
            idx = self.calc_mode_combo.findData(calc_mode)
            if idx >= 0:
                self.calc_mode_combo.setCurrentIndex(idx)

        with QSignalBlocker(self.iter_enabled_chk):
            self.iter_enabled_chk.setChecked(bool(self._bridge.get_iterate()))

        with QSignalBlocker(self.iter_max_spin):
            self.iter_max_spin.setValue(int(self._bridge.get_iterate_count()))

        with QSignalBlocker(self.iter_change_input):
            self.iter_change_input.setText(f"{self._bridge.get_iterate_delta():g}")

        with QSignalBlocker(self.r1c1_chk):
            self.r1c1_chk.setChecked(bool(self._bridge.get_r1c1_mode()))

        with QSignalBlocker(self.date_1904_chk):
            self.date_1904_chk.setChecked(date_1904)

        with QSignalBlocker(self.trusted_macros_chk):
            self.trusted_macros_chk.setChecked(bool(self._bridge.trusted_macros))

        with QSignalBlocker(self.external_webservice_chk):
            self.external_webservice_chk.setChecked(bool(self._bridge.external_webservice_enabled))

        self.set_office_theme(self._office_theme)
        self.set_autorecover_prefs(self._autorecover_enabled, self._autorecover_interval_min)

    def select_section(self, name: str) -> None:
        if getattr(self, "_constructed", False):
            self._ensure_brand_artwork()
        target = name.strip().lower()
        for idx, sec in enumerate(self._SECTIONS):
            if sec.lower() == target:
                if sec == "Print":
                    self._ensure_printers_loaded()
                self._nav_buttons[sec].setChecked(True)
                self._stack.setCurrentIndex(idx)
                self.refresh()
                return
        raise ValueError(f"Unknown Backstage section: {name}")

    def showEvent(self, event) -> None:  # type: ignore[override]
        self._ensure_brand_artwork()
        super().showEvent(event)

    def current_section(self) -> str:
        idx = self._stack.currentIndex()
        if 0 <= idx < len(self._SECTIONS):
            return self._SECTIONS[idx]
        return ""

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.key() == Qt.Key.Key_Escape:
            self.back_requested.emit()
            event.accept()
            return
        super().keyPressEvent(event)
