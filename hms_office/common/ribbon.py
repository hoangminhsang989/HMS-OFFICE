"""Spec-driven Office21 Ribbon with QAT, DirectWrite <= 1200px guard & Ctrl+F1 collapse."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Callable
import unicodedata

from PySide6.QtCore import QSignalBlocker, QSize, QStringListModel, Qt, Signal
from PySide6.QtWidgets import (
    QComboBox,
    QCompleter,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMenu,
    QSizePolicy,
    QStackedWidget,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from hms_office.common.chrome import TitleBarDragController, WindowCaptionButtons
from hms_office.common.i18n import SUPPORTED_LANGUAGES, get_suite_language, normalize_language, t, tr
from hms_office.common.icons import load_app_icon, render_command_icon
from hms_office.common.theme import OfficeThemePalette, arrow_qss, build_palette, menu_button_qss, ui_font


@dataclass(frozen=True, slots=True)
class RibbonCommandDef:
    cmd_id: str
    label: str
    icon_key: str
    tooltip: str = ""
    large: bool = False
    checkable: bool = False
    menu_builder: Callable[[], QMenu] | None = None


@dataclass(frozen=True, slots=True)
class RibbonGroupDef:
    title: str
    commands: tuple[RibbonCommandDef, ...] = ()


@dataclass(frozen=True, slots=True)
class RibbonTabDef:
    tab_id: str
    title: str
    groups: tuple[RibbonGroupDef, ...] = ()


# Sizes in pixels at 100 %, measured on Microsoft Office with a window of the same size.
HEADER_H = 36
TAB_BAR_H = 32
BODY_H = 104
LARGE_ICON = 32
SMALL_ICON = 18
QAT_ICON = 20


class _RibbonStack(QStackedWidget):
    """Pages of the Ribbon; the window may become as narrow as the pages are with their small text."""

    narrow_width = 0

    def minimumSizeHint(self) -> QSize:  # noqa: N802
        hint = super().minimumSizeHint()
        return QSize(self.narrow_width, hint.height()) if self.narrow_width else hint

    def sizeHint(self) -> QSize:  # noqa: N802
        return self.minimumSizeHint()


class OfficeRibbon(QWidget):
    """Office21 Ribbon header + QAT + stacked tab groups respecting <= 1200px width."""

    file_clicked = Signal()
    command_triggered = Signal(str)
    command_toggled = Signal(str, bool)
    language_changed = Signal(str)

    def __init__(
        self,
        app_key: str,
        tabs: tuple[RibbonTabDef, ...],
        parent_window: QWidget,
        *,
        qat_commands: tuple[RibbonCommandDef, ...] = (),
        palette: OfficeThemePalette | None = None,
        lang: str | None = None,
    ) -> None:
        super().__init__(parent_window)
        self._app_key = app_key
        self._tabs = tabs
        self._qat_commands = qat_commands
        self._win = parent_window
        self._pal = palette or build_palette(app_key, "colorful")
        self._lang = normalize_language(lang or get_suite_language())
        self._collapsed = False
        self._buttons: dict[str, QToolButton] = {}
        self._tab_buttons: list[QToolButton] = []
        self._tab_panels: list[QWidget] = []
        self._qat_buttons: list[tuple[QToolButton, RibbonCommandDef]] = []
        self.command_gate: Callable[[str], bool] = lambda _cmd_id: True  # says no while the document is read-only

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # Top colored caption + QAT + Title + Window buttons
        self.header_bar = QWidget(self)
        self.header_bar.setObjectName("OfficeRibbonHeader")
        self.header_bar.setFixedHeight(HEADER_H)
        hl = QHBoxLayout(self.header_bar)
        self._header_layout = hl
        hl.setContentsMargins(8, 0, 0, 0)
        hl.setSpacing(4)

        self.app_icon_lbl = QLabel(self.header_bar)
        app_ico = load_app_icon(app_key)
        self.app_icon_lbl.setPixmap(app_ico.pixmap(QSize(20, 20), max(1.0, self.devicePixelRatioF())))
        self.app_icon_lbl.setFixedSize(22, 22)
        hl.addWidget(self.app_icon_lbl)

        self._qat_insert_index = hl.count()
        for qcmd in qat_commands:
            qb = self._create_qat_button(qcmd)
            hl.insertWidget(self._qat_insert_index + len(self._qat_buttons), qb)
            self._qat_buttons.append((qb, qcmd))
            self._buttons[qcmd.cmd_id] = qb

        hl.addStretch(1)
        self.title_label = QLabel("", self.header_bar)
        self.title_label.setFont(ui_font(9, bold=False))
        self.title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hl.addWidget(self.title_label)
        hl.addStretch(1)

        self.caption_buttons = WindowCaptionButtons(
            self.header_bar,
            fg_color=self._pal.ribbon_header_fg,
            hover_bg=self._pal.ribbon_header_hover,
            button_height=HEADER_H,
        )
        hl.addWidget(self.caption_buttons)
        self._drag_controller = TitleBarDragController(self.header_bar, self._win)
        root.addWidget(self.header_bar)

        # Tab strip: File + tabs + Language switcher + Collapse toggle
        self.tab_bar = QWidget(self)
        self.tab_bar.setFixedHeight(TAB_BAR_H)
        tl = QHBoxLayout(self.tab_bar)
        self._tab_bar_layout = tl
        tl.setContentsMargins(6, 2, 8, 0)
        tl.setSpacing(2)

        self.file_btn = QToolButton(self.tab_bar)
        self.file_btn.setText(t("ribbon.file", lang=self._lang))
        self.file_btn.setFont(ui_font(9, bold=False))
        self.file_btn.setFixedHeight(TAB_BAR_H - 2)
        self.file_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.file_btn.clicked.connect(self.file_clicked)
        tl.addWidget(self.file_btn)

        for idx, tdef in enumerate(tabs):
            tb = self._create_tab_button(idx, tdef)
            tl.addWidget(tb)
            self._tab_buttons.append(tb)

        tl.addStretch(1)
        self._tell_me_map: dict[str, tuple[str, int, bool]] = {}
        self._tell_me_haystacks: dict[str, str] = {}
        self._tell_me_model = QStringListModel(self)
        self.tell_me_edit = QLineEdit(self.tab_bar)
        self.tell_me_edit.setObjectName("OfficeTellMe")
        self.tell_me_edit.setFont(ui_font(8))
        self.tell_me_edit.setFixedSize(168, 25)
        self.tell_me_edit.setClearButtonEnabled(True)
        self.tell_me_edit.setFocusPolicy(Qt.FocusPolicy.ClickFocus)  # the document gets the cursor when the window opens
        self._tell_me_completer = QCompleter(self._tell_me_model, self.tell_me_edit)
        self._tell_me_completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        self._tell_me_completer.setFilterMode(Qt.MatchFlag.MatchContains)
        self._tell_me_completer.activated.connect(self._on_tell_me_activated)
        self.tell_me_edit.setCompleter(self._tell_me_completer)
        self.tell_me_edit.returnPressed.connect(self._on_tell_me_return)
        tl.addWidget(self.tell_me_edit)

        self.lang_combo = QComboBox(self.tab_bar)
        self.lang_combo.setFont(ui_font(8))
        self.lang_combo.setFixedHeight(25)
        self.lang_combo.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        for code, label in SUPPORTED_LANGUAGES:
            self.lang_combo.addItem(label, code)
        self.lang_combo.currentIndexChanged.connect(self._on_lang_combo_changed)
        tl.addWidget(self.lang_combo)

        self.collapse_btn = QToolButton(self.tab_bar)
        self.collapse_btn.setText("⌃")
        self.collapse_btn.setFixedSize(22, 22)
        self.collapse_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.collapse_btn.clicked.connect(self.toggle_collapsed)
        tl.addWidget(self.collapse_btn)
        self.set_language_value(self._lang)
        root.addWidget(self.tab_bar)

        # Ribbon body stack
        self._wide = False
        self._wide_need = 0
        self.body_stack = _RibbonStack(self)
        self.body_stack.setFixedHeight(BODY_H)
        for tdef in tabs:
            panel = self._build_tab_panel(tdef)
            self.body_stack.addWidget(panel)
            self._tab_panels.append(panel)
        root.addWidget(self.body_stack)

        self.apply_palette(self._pal)
        self._measure_pages()
        if self._tab_buttons:
            self.select_tab(0)

    def _create_qat_button(self, qcmd: RibbonCommandDef) -> QToolButton:
        qb = QToolButton(self.header_bar)
        qb.setAutoRaise(True)
        qb.setFixedSize(30, 30)
        qb.setIconSize(QSize(QAT_ICON, QAT_ICON))
        qb.setToolTip(qcmd.tooltip or qcmd.label)
        qb.setProperty("cmd_id", qcmd.cmd_id)
        qb.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        qb.clicked.connect(lambda _c=False, cid=qcmd.cmd_id: self.command_triggered.emit(cid))
        return qb

    def _create_tab_button(self, idx: int, tdef: RibbonTabDef) -> QToolButton:
        tb = QToolButton(self.tab_bar)
        tb.setText(tdef.title)
        tb.setCheckable(True)
        tb.setFont(ui_font(9, bold=False))
        tb.setFixedHeight(TAB_BAR_H - 2)
        tb.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        tb.clicked.connect(lambda _c=False, i=idx: self.select_tab(i))
        return tb

    def _on_lang_combo_changed(self, _idx: int) -> None:
        code = str(self.lang_combo.currentData() or "vi")
        self.language_changed.emit(code)

    def set_language_value(self, lang: str) -> None:
        self._lang = normalize_language(lang)
        with QSignalBlocker(self.lang_combo):
            idx = self.lang_combo.findData(self._lang)
            if idx >= 0:
                self.lang_combo.setCurrentIndex(idx)
        self.file_btn.setText(t("ribbon.file", lang=self._lang))
        self.lang_combo.setToolTip(t("ribbon.lang_tip", lang=self._lang))
        self.collapse_btn.setToolTip(t("ribbon.collapse_tip", lang=self._lang))
        if hasattr(self, "tell_me_edit"):
            self.tell_me_edit.setPlaceholderText(
                tr("Tìm lệnh (Alt+Q)...", "Tell me (Alt+Q)...", "실행할 작업 (Alt+Q)...", lang=self._lang)
            )
            self._rebuild_tell_me_index()

    def focus_tell_me(self) -> None:
        """Focus the Office 16 Tell Me command search box (Alt+Q)."""
        if hasattr(self, "tell_me_edit"):
            self.tell_me_edit.setFocus()
            self.tell_me_edit.selectAll()

    @staticmethod
    def _fold_tell_me(text: str) -> str:
        s = text.replace("đ", "d").replace("Đ", "D")
        return "".join(ch for ch in unicodedata.normalize("NFKD", s) if not unicodedata.combining(ch)).lower()

    def _rebuild_tell_me_index(self) -> None:
        self._tell_me_map.clear()
        self._tell_me_haystacks.clear()
        items: list[str] = []
        for tab_idx, tdef in enumerate(self._tabs):
            for grp in tdef.groups:
                for cmd in grp.commands:
                    lbl = (cmd.label or cmd.tooltip).replace("\n", " ").strip()
                    if not lbl:
                        continue
                    entry = f"{lbl}  [{tdef.title}]"
                    if entry not in self._tell_me_map:
                        self._tell_me_map[entry] = (cmd.cmd_id, tab_idx, cmd.checkable)
                        tip = (cmd.tooltip or "").replace("\n", " ").strip()
                        self._tell_me_haystacks[entry] = self._fold_tell_me(
                            f"{entry} {tip} {cmd.cmd_id.replace('.', ' ').replace('_', ' ')}"
                        )
                        items.append(entry)
        self._tell_me_model.setStringList(items)

    def search_commands(self, query: str) -> list[tuple[str, str]]:
        """Return matching ``(cmd_id, label)`` entries for Tell Me command search."""
        q = query.strip().lower()
        if not q:
            return []
        qf = self._fold_tell_me(q)
        return [
            (info[0], label)
            for label, info in self._tell_me_map.items()
            if q in label.lower() or qf in self._tell_me_haystacks.get(label, "")
        ]

    def execute_tell_me_query(self, query: str) -> str | None:
        """Execute exact or first matching Ribbon command (accent-insensitive + tooltip aware)."""
        q = query.strip()
        if not q:
            return None
        info = self._tell_me_map.get(q)
        if info is None:
            ql = q.lower()
            qf = self._fold_tell_me(q)
            info = next((v for k, v in self._tell_me_map.items() if ql in k.lower()), None)
            if info is None:
                info = next(
                    (v for k, v in self._tell_me_map.items() if qf in self._tell_me_haystacks.get(k, "")),
                    None,
                )
        if info is None:
            return None
        cmd_id, tab_idx, checkable = info
        if not self.command_gate(cmd_id):
            return None
        if 0 <= tab_idx < len(self._tab_buttons):
            self.select_tab(tab_idx)
        btn = self._buttons.get(cmd_id)
        if checkable and btn is not None and btn.isCheckable():
            btn.setChecked(not btn.isChecked())
        else:
            self.command_triggered.emit(cmd_id)
        return cmd_id

    def _on_tell_me_activated(self, text: str) -> None:
        self.execute_tell_me_query(text)
        self.tell_me_edit.clear()

    def _on_tell_me_return(self) -> None:
        if self.execute_tell_me_query(self.tell_me_edit.text()):
            self.tell_me_edit.clear()

    def tab_names(self) -> list[str]:
        return [tb.text() for tb in self._tab_buttons]

    def rebuild_tabs(
        self,
        tabs: tuple[RibbonTabDef, ...],
        qat_commands: tuple[RibbonCommandDef, ...] = (),
        *,
        lang: str | None = None,
    ) -> None:
        """Rebuild ribbon tabs and QAT items in place (used for live language switching)."""
        cur_idx = self.body_stack.currentIndex() if self._tab_panels else 0
        was_collapsed = self._collapsed
        checked_ids = {cid for cid, btn in self._buttons.items() if btn.isCheckable() and btn.isChecked()}

        for qb, _ in self._qat_buttons:
            self._header_layout.removeWidget(qb)
            qb.hide()
            qb.setParent(None)
            qb.deleteLater()
        self._qat_buttons.clear()

        for tb in self._tab_buttons:
            self._tab_bar_layout.removeWidget(tb)
            tb.hide()
            tb.setParent(None)
            tb.deleteLater()
        self._tab_buttons.clear()

        for panel in self._tab_panels:
            self.body_stack.removeWidget(panel)
            panel.hide()
            panel.setParent(None)
            panel.deleteLater()
        self._tab_panels.clear()
        self._buttons.clear()

        self._tabs = tabs
        self._qat_commands = qat_commands
        for idx_q, qcmd in enumerate(qat_commands):
            qb = self._create_qat_button(qcmd)
            self._header_layout.insertWidget(self._qat_insert_index + idx_q, qb)
            self._qat_buttons.append((qb, qcmd))
            self._buttons[qcmd.cmd_id] = qb

        for idx, tdef in enumerate(tabs):
            tb = self._create_tab_button(idx, tdef)
            self._tab_bar_layout.insertWidget(1 + idx, tb)
            self._tab_buttons.append(tb)
            panel = self._build_tab_panel(tdef)
            self.body_stack.addWidget(panel)
            self._tab_panels.append(panel)

        for cid, btn in self._buttons.items():
            if cid in checked_ids and btn.isCheckable():
                with QSignalBlocker(btn):
                    btn.setChecked(True)

        self.set_language_value(lang or self._lang)
        self.apply_palette(self._pal)
        if self._tab_buttons:
            target = min(max(0, cur_idx), len(self._tab_buttons) - 1)
            self.select_tab(target)
        if was_collapsed:
            self.set_collapsed(True)
        self._measure_pages()
        self._tab_bar_layout.invalidate()
        self._tab_bar_layout.activate()
        self.tab_bar.updateGeometry()
        self.body_stack.updateGeometry()

    def _build_tab_panel(self, tdef: RibbonTabDef) -> QWidget:
        panel = QWidget(self.body_stack)
        panel.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Fixed)
        layout = QHBoxLayout(panel)
        layout.setContentsMargins(6, 3, 6, 3)
        layout.setSpacing(4)

        for g_idx, grp in enumerate(tdef.groups):
            if g_idx > 0:
                sep = QFrame(panel)
                sep.setObjectName("RibbonGroupSep")
                sep.setFrameShape(QFrame.Shape.VLine)
                sep.setFixedWidth(1)
                layout.addWidget(sep)

            gbox = QWidget(panel)
            gl = QVBoxLayout(gbox)
            gl.setContentsMargins(3, 1, 3, 1)
            gl.setSpacing(1)

            cmd_row = QHBoxLayout()
            cmd_row.setContentsMargins(0, 0, 0, 0)
            cmd_row.setSpacing(2)

            small: list[QToolButton] = []
            for cmd in grp.commands:
                btn = self._create_command_button(gbox, cmd)
                self._buttons[cmd.cmd_id] = btn
                if cmd.large:
                    self._stack_small(cmd_row, small)
                    small = []
                    cmd_row.addWidget(btn)
                else:
                    small.append(btn)
            self._stack_small(cmd_row, small)
            gl.addLayout(cmd_row, 1)

            lbl = QLabel(grp.title, gbox)
            lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            lbl.setFont(ui_font(8))
            lbl.setObjectName("RibbonGroupLabel")
            lbl.setFixedHeight(16)  # the names of all groups stand on one line
            gl.addStretch(0)
            gl.addWidget(lbl)
            layout.addWidget(gbox)

        layout.addStretch(1)
        return panel

    @staticmethod
    def _stack_small(row: QHBoxLayout, buttons: list[QToolButton]) -> None:
        """Small buttons as in Office: pictures alone in two rows, those with a name in columns of three."""
        if not buttons:
            return
        if not any(b.text() for b in buttons):
            rows = QVBoxLayout()
            rows.setSpacing(2)
            half = (len(buttons) + 1) // 2
            for part in (buttons[:half], buttons[half:]):
                line = QHBoxLayout()
                line.setSpacing(2)
                for b in part:
                    b.setFixedHeight(32)
                    line.addWidget(b)
                line.addStretch(1)
                rows.addLayout(line)
            row.addLayout(rows)
            return
        tall = 2 if len(buttons) in (2, 4) else 3
        for start in range(0, len(buttons), tall):
            col = QVBoxLayout()
            col.setSpacing(0)
            for b in buttons[start : start + tall]:
                b.setFixedHeight(25 if tall == 3 else 34)
                col.addWidget(b)
            col.addStretch(1)
            row.addLayout(col)

    def _create_command_button(self, parent: QWidget, cmd: RibbonCommandDef) -> QToolButton:
        btn = QToolButton(parent)
        btn.setAutoRaise(True)
        btn.setCheckable(cmd.checkable)
        btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        btn.setToolTip(cmd.tooltip or cmd.label.replace("\n", " "))
        btn.setProperty("icon_key", cmd.icon_key)
        btn.setProperty("cmd_id", cmd.cmd_id)
        btn.setProperty("is_large", cmd.large)
        if cmd.large:
            btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
            btn.setIconSize(QSize(LARGE_ICON, LARGE_ICON))
            btn.setFixedHeight(76)
            btn.setText(cmd.label.replace("&", "&&"))
        else:
            btn.setToolButtonStyle(
                Qt.ToolButtonStyle.ToolButtonTextBesideIcon if cmd.label else Qt.ToolButtonStyle.ToolButtonIconOnly
            )
            btn.setIconSize(QSize(SMALL_ICON, SMALL_ICON))
            btn.setFixedHeight(34)
            btn.setText(cmd.label.replace("&", "&&"))
        if cmd.menu_builder is not None:
            btn.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
            menu = cmd.menu_builder()
            btn.setMenu(menu)
        self._set_text_size(btn, wide=False)
        if cmd.checkable:
            btn.toggled.connect(lambda checked, cid=cmd.cmd_id: self.command_toggled.emit(cid, checked))
        else:
            btn.clicked.connect(lambda _c=False, cid=cmd.cmd_id: self.command_triggered.emit(cid))
        return btn

    @staticmethod
    def _set_text_size(btn: QToolButton, *, wide: bool) -> None:
        """Text of 9 pt and more air when the window has room, the text of 8 pt otherwise."""
        btn.setFont(ui_font(9 if wide else 8))
        arrow = 10 if btn.menu() is not None else 0
        width = arrow + max(btn.fontMetrics().horizontalAdvance(line) for line in btn.text().split("\n"))
        if btn.property("is_large"):
            btn.setMinimumWidth(max(52, width + 20) if wide else max(46, width + 14))
        else:
            btn.setMinimumWidth((width + 42 if wide else width + 34) if btn.text() else (32 if wide else 28) + arrow)

    def _use_text_size(self, wide: bool) -> int:
        """Change all pages; returns the width the widest page needs."""
        self._wide = wide
        for btn in self.body_stack.findChildren(QToolButton):
            if btn.property("cmd_id"):
                self._set_text_size(btn, wide=wide)
        for panel in self._tab_panels:
            for box in panel.findChildren(QWidget, options=Qt.FindChildOption.FindDirectChildrenOnly):
                if box.layout() is not None:
                    box.layout().invalidate()
                    box.layout().activate()
            panel.layout().invalidate()
            panel.layout().activate()
        return max((p.layout().minimumSize().width() for p in self._tab_panels), default=0)

    def _measure_pages(self) -> None:
        self._wide_need = self._use_text_size(True)
        self.body_stack.narrow_width = self._use_text_size(False)
        self.body_stack.updateGeometry()
        self._fit_text_size()

    def _fit_text_size(self) -> None:
        wide = bool(self._wide_need) and self.width() >= self._wide_need
        if wide != self._wide:
            self._use_text_size(wide)

    def showEvent(self, event) -> None:  # type: ignore[override]  # noqa: N802
        super().showEvent(event)
        self._measure_pages()

    def resizeEvent(self, event) -> None:  # type: ignore[override]  # noqa: N802
        super().resizeEvent(event)
        self._fit_text_size()

    def set_document_title(self, title: str) -> None:
        self.title_label.setText(title)

    def select_tab(self, index: int) -> None:
        if not (0 <= index < len(self._tab_buttons)):
            return
        for i, tb in enumerate(self._tab_buttons):
            tb.setChecked(i == index)
        self.body_stack.setCurrentIndex(index)
        if self._collapsed:
            self.set_collapsed(False)

    def toggle_collapsed(self) -> None:
        self.set_collapsed(not self._collapsed)

    def set_collapsed(self, collapsed: bool) -> None:
        self._collapsed = bool(collapsed)
        self.body_stack.setVisible(not self._collapsed)
        self.collapse_btn.setText("⌄" if self._collapsed else "⌃")

    def qat_buttons(self) -> list[tuple[QToolButton, RibbonCommandDef]]:
        return self._qat_buttons

    def button(self, cmd_id: str) -> QToolButton | None:
        return self._buttons.get(cmd_id)

    def max_tab_content_width(self) -> int:
        """Return the width the widest tab needs with its small text, under the current font engine."""
        self._measure_pages()
        return self.body_stack.narrow_width

    def apply_palette(self, pal: OfficeThemePalette) -> None:
        self._pal = pal
        self.tab_bar.setObjectName("OfficeTabBar")
        self.file_btn.setObjectName("OfficeFileTab")
        self.body_stack.setObjectName("OfficeRibbonBody")
        self.header_bar.setStyleSheet(
            f"QWidget#OfficeRibbonHeader {{ background: {pal.ribbon_header_bg}; color: {pal.ribbon_header_fg}; }}"
            f"QLabel {{ color: {pal.ribbon_header_fg}; background: transparent; }}"
            + menu_button_qss(pal, tone="dark" if pal.name == "white" else "light")
        )
        self.caption_buttons.apply_colors(pal.ribbon_header_fg, pal.ribbon_header_hover)
        self.tab_bar.setStyleSheet(
            f"QWidget#OfficeTabBar {{ background: {pal.ribbon_header_bg}; }}"
            f"QToolButton {{ border: none; padding: 3px 12px; color: {pal.ribbon_header_fg}; background: transparent; border-top-left-radius: 3px; border-top-right-radius: 3px; margin-top: 2px; }}"
            f"QToolButton:hover {{ background: {pal.ribbon_header_hover}; }}"
            f"QToolButton:checked {{ background: {pal.ribbon_active_tab_bg}; color: {pal.ribbon_active_tab_fg}; font-weight: 600; }}"
            f"QComboBox {{ background: {pal.ribbon_header_hover}; color: {pal.ribbon_header_fg}; border: 1px solid {pal.ribbon_header_hover}; border-radius: 3px; padding: 1px 6px; }}"
        )
        file_bg = pal.accent_dark if not pal.is_dark else "#323438"
        file_fg = "#FFFFFF"
        self.file_btn.setStyleSheet(
            f"QToolButton#OfficeFileTab {{ background: {file_bg}; color: {file_fg}; border: none; padding: 3px 14px; font-weight: 600; border-top-left-radius: 3px; border-top-right-radius: 3px; margin-top: 2px; margin-right: 4px; }}"
            f"QToolButton#OfficeFileTab:hover {{ background: {pal.accent_hover}; }}"
        )
        self.lang_combo.setStyleSheet(
            f"QComboBox {{ background: {pal.ribbon_header_hover}; color: {pal.ribbon_header_fg}; border: 1px solid transparent; border-radius: 3px; padding: 1px 6px; }}"
            f"QComboBox QAbstractItemView {{ background: {pal.page_bg}; color: {pal.text_primary}; selection-background-color: {pal.accent_tint}; }}"
            + arrow_qss(pal, tone="dark" if pal.name == "white" else "light")
        )
        if hasattr(self, "tell_me_edit"):
            tm_bg = pal.control_bg if pal.name == "white" else pal.ribbon_header_hover
            tm_bdr = pal.control_border if pal.name == "white" else "transparent"
            self.tell_me_edit.setStyleSheet(
                f"QLineEdit#OfficeTellMe {{ background: {tm_bg}; color: {pal.ribbon_header_fg}; border: 1px solid {tm_bdr}; border-radius: 3px; padding: 1px 6px; }}"
                f"QLineEdit#OfficeTellMe:focus {{ background: {pal.page_bg}; color: {pal.text_primary}; placeholder-text-color: {pal.text_subtle}; border: 1px solid {pal.accent}; }}"
            )
        self.body_stack.setStyleSheet(
            f"QStackedWidget#OfficeRibbonBody {{ background: {pal.ribbon_body_bg}; border-bottom: 1px solid {pal.control_border}; }}"
            f"QFrame#RibbonGroupSep {{ background: {pal.control_border}; border: none; }}"
            f"QLabel {{ color: {pal.text_primary}; background: transparent; }}"
            f"QLabel#RibbonGroupLabel {{ color: {pal.text_subtle}; background: transparent; }}"
            f"QComboBox {{ background: {pal.control_bg}; color: {pal.text_primary}; border: 1px solid {pal.control_border}; border-radius: 3px; padding: 1px 6px; }}"
            f"QComboBox QAbstractItemView {{ background: {pal.page_bg}; color: {pal.text_primary}; selection-background-color: {pal.accent_tint}; }}"
            f"QToolButton {{ border: 1px solid transparent; border-radius: 3px; color: {pal.text_primary}; background: transparent; padding: 2px 4px; }}"
            f"QToolButton:hover {{ background: {pal.accent_tint}; border-color: {pal.accent}; }}"
            f"QToolButton:checked {{ background: {pal.accent_tint}; border-color: {pal.accent}; font-weight: 600; }}"
            + menu_button_qss(pal)
            + arrow_qss(pal)
        )
        for qb, qcmd in self._qat_buttons:
            qb.setIcon(render_command_icon(qcmd.icon_key, pal, size=QAT_ICON, on_header=True))
        for btn in self.body_stack.findChildren(QToolButton):
            ikey = btn.property("icon_key")
            if not ikey:
                continue
            is_large = bool(btn.property("is_large"))
            btn.setIcon(render_command_icon(str(ikey), pal, size=LARGE_ICON if is_large else SMALL_ICON))
