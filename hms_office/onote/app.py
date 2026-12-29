"""HMS-ONOTE main application: Sections, Subpages, Note Containers, Ink & Parallel Search."""

from __future__ import annotations

import base64
import copy
import datetime as _dt
import hashlib
import hmac
import html
import itertools
import json
import math
from pathlib import Path
import re
import time
from collections.abc import Callable
from typing import Any
import uuid

from PySide6.QtCore import QBuffer, QByteArray, QEventLoop, QIODevice, QPoint, QPointF, QRectF, QSizeF, QUrl, Qt, Signal
from PySide6.QtGui import (
    QColor,
    QDesktopServices,
    QFont,
    QGuiApplication,
    QImage,
    QKeySequence,
    QMouseEvent,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
    QShortcut,
    QTextDocument,
)
from PySide6.QtPrintSupport import QPrinter
from PySide6.QtWidgets import (
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

import hms_office_core
from hms_office.common.base_window import OfficeAppMainWindow
from hms_office.common.i18n import get_suite_language, tr
from hms_office.common.printing import PrintPages, TextPages, text_area
from hms_office.common.ribbon import RibbonCommandDef, RibbonGroupDef, RibbonTabDef
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.common.safe_files import atomic_path, write_text_file
from hms_office.common.snapping import Guide, Page, along_axis, paint_guides, snap_move, snap_resize
from hms_office.onote import extras, notebook_state as state
from hms_office.onote.extras import ONoteExtras


class _NoteContainerBox(QFrame):
    """Draggable and right-edge resizable OneNote-style note container."""

    moved = Signal(int, int)
    resized = Signal(int)

    def __init__(self, blk: dict[str, Any], parent: QWidget | None = None, *, read_only: bool = False) -> None:
        super().__init__(parent)
        self._blk = blk
        self._read_only = read_only
        self._dragging = False
        self._resizing = False
        self._drag_offset = QPoint()
        self._drag_from = QPoint()
        self._resize_start_x = 0
        self._resize_start_w = 0
        self.text_fields: list[tuple[dict[str, Any], str, QLineEdit | QPlainTextEdit]] = []
        self.setMouseTracking(True)

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if not self._read_only and event.button() == Qt.MouseButton.LeftButton:
            if event.position().x() >= self.width() - 10:
                self._resizing = True
                self._resize_start_x = int(event.globalPosition().x())
                self._resize_start_w = self.width()
                self.raise_()
                event.accept()
                return
            if event.position().y() <= 34:
                self._dragging = True
                self._drag_offset = event.position().toPoint()
                self._drag_from = self.pos()
                self.raise_()
                event.accept()
                return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        if self._resizing and not self._read_only:
            dx = int(event.globalPosition().x()) - self._resize_start_x
            nw = max(200, min(780, self._resize_start_w + dx))
            rect = self._caught((self.x(), self.y(), nw, self.height()), "e", event)
            nw = max(200, min(780, round(rect[2])))
            self.resize(nw, self.height())
            self._blk["w"] = float(nw)
            event.accept()
            return
        if self._dragging and not self._read_only:
            parent_pos = self.mapToParent(event.position().toPoint()) - self._drag_offset
            if event.modifiers() & Qt.KeyboardModifier.ShiftModifier:
                dx, dy = along_axis(parent_pos.x() - self._drag_from.x(), parent_pos.y() - self._drag_from.y())
                parent_pos = self._drag_from + QPoint(int(dx), int(dy))
            rect = self._caught((parent_pos.x(), parent_pos.y(), self.width(), self.height()), "", event)
            nx = max(4, round(rect[0]))
            ny = max(4, round(rect[1]))
            self.move(nx, ny)
            self._blk["x"] = float(nx)
            self._blk["y"] = float(ny)
            event.accept()
            return
        if not self._read_only and event.position().x() >= self.width() - 10:
            self.setCursor(Qt.CursorShape.SizeHorCursor)
        else:
            self.unsetCursor()
        super().mouseMoveEvent(event)

    def _caught(self, rect: tuple[float, float, float, float], side: str, event: QMouseEvent) -> tuple[float, float, float, float]:
        """The place or width pulled to the other notes, whose lines the page shows; Alt lets go."""
        page = self.parentWidget()
        if not isinstance(page, _InkOverlayCanvas) or event.modifiers() & (Qt.KeyboardModifier.AltModifier | Qt.KeyboardModifier.ShiftModifier):
            self._show_guides([])
            return rect
        others = [tuple(map(float, b.geometry().getRect())) for b in page.findChildren(_NoteContainerBox) if b is not self and b.isVisibleTo(page)]
        lines = Page(None, (40.0,), (40.0,))  # where a new note is put
        if side:
            rect, guides = snap_resize(rect, side, others, tol=6.0, page=lines, min_size=200.0)
        else:
            rect, guides = snap_move(rect, others, tol=6.0, page=lines)
        self._show_guides(guides)
        return rect

    def _show_guides(self, guides: list[Guide]) -> None:
        page = self.parentWidget()
        if isinstance(page, _InkOverlayCanvas) and page.smart_guides != guides:
            page.smart_guides = guides
            page.update()

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        self._show_guides([])
        if self._resizing:
            self._resizing = False
            self.resized.emit(int(self._blk["w"]))
            event.accept()
            return
        if self._dragging:
            self._dragging = False
            self.moved.emit(int(self._blk["x"]), int(self._blk["y"]))
            event.accept()
            return
        super().mouseReleaseEvent(event)


class _InkOverlayCanvas(QFrame):
    """Freeform page canvas hosting Note Containers and vector Ink strokes."""

    page_mutated = Signal()
    text_typed = Signal(str, str)  # (block id, "title" or "body")
    internal_link_clicked = Signal(str)
    attachment_extract_requested = Signal(str)
    PAGE_SIZE = (860, 960)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setMinimumSize(*self.PAGE_SIZE)
        self.setStyleSheet("QFrame { background: #FFFFFF; border: 1px solid #D4D4D4; }")
        self._page: dict[str, Any] = {"blocks": [], "ink_strokes": []}
        self._media: dict[str, str] = {}
        self.ink_mode = False
        self.eraser_mode = False
        self.pen_color = "#7719AA"
        self.pen_width = 2.6
        self.rule_style = "ruled"  # "ruled" | "grid" | "plain"
        self.paper_color = "#FFFFFF"
        self.read_only = False
        self._is_dark = False
        self._drawing = False
        self.smart_guides: list[Guide] = []
        self._containers: list[QWidget] = []

    def set_theme_dark(self, is_dark: bool) -> None:
        self._is_dark = bool(is_dark)
        self.setStyleSheet(
            f"QFrame {{ background: {'#26282C' if is_dark else '#FFFFFF'}; border: 1px solid {'#4B4E56' if is_dark else '#D4D4D4'}; }}"
        )
        self.set_page(self._page, self._media)

    def set_page(self, page: dict[str, Any], media: dict[str, str]) -> None:
        self._page = page
        self._media = media
        pg_bg = str(page.get("bg_color") or "").strip()
        self.paper_color = pg_bg if pg_bg.startswith("#") else "#FFFFFF"
        pg_rl = str(page.get("rule_lines") or "").strip().lower()
        self.rule_style = pg_rl if pg_rl else "plain"
        for w in self._containers:
            w.setParent(None)
            w.deleteLater()
        self._containers.clear()
        for blk in self._page.get("blocks") or []:
            self._spawn_container(blk)
        self.fit_to_content()
        self.update()

    def fit_to_content(self) -> None:
        """Grow the page so that the scroll bars reach every note, stroke and shape."""
        right, bottom = 0.0, 0.0
        for box in self._containers:
            right, bottom = max(right, box.x() + box.width()), max(bottom, box.y() + box.height())
        points = [pt for st in self._page.get("ink_strokes") or [] for pt in st.get("points") or []]
        points += [(float(sh.get(f"x{n}", 0.0)), float(sh.get(f"y{n}", 0.0))) for sh in self._page.get("shapes") or [] for n in (1, 2)]
        for x, y in points:
            right, bottom = max(right, x), max(bottom, y)
        self.setMinimumSize(max(self.PAGE_SIZE[0], int(right) + 40), max(self.PAGE_SIZE[1], int(bottom) + 60))

    def take_open_cell(self) -> None:
        """A value still being typed into a table cell belongs to the page as well."""
        QGuiApplication.inputMethod().commit()
        for box in self._containers:
            for tbl in box.findChildren(QTableWidget):
                for editor in tbl.viewport().findChildren(QLineEdit):
                    tbl.itemDelegate().commitData.emit(editor)

    def _changed_by_mouse(self) -> None:
        self.fit_to_content()
        self.setFocus()  # so that Ctrl+Z means this and not the last typing in some note
        self.page_mutated.emit()

    def text_fields(self) -> list[tuple[dict[str, Any], str, QLineEdit | QPlainTextEdit]]:
        return [f for box in self._containers for f in box.text_fields]  # type: ignore[attr-defined]

    def _spawn_container(self, blk: dict[str, Any]) -> None:
        box = _NoteContainerBox(blk, self, read_only=self.read_only)
        has_table = isinstance(blk.get("table_rows"), list) and len(blk.get("table_rows") or []) > 0
        box_h = 205 if has_table else 165
        box.setGeometry(int(blk.get("x", 40)), int(blk.get("y", 40)), int(max(240 if has_table else 200, blk.get("w", 380 if has_table else 320))), box_h)
        box.moved.connect(lambda _x, _y: self._changed_by_mouse())
        box.resized.connect(lambda _w: self._changed_by_mouse())
        d_mode = self._is_dark
        custom_bg = str(blk.get("bg_color") or "").strip()
        use_light_tint = bool(custom_bg)
        box_bg = custom_bg if use_light_tint else ("#263019" if d_mode else "#F7FEE7")
        box_bdr = "#A3E635" if use_light_tint else ("#4D7C0F" if d_mode else "#BEF264")
        title_fg = "#1F1F1F" if use_light_tint else ("#F1F5F9" if d_mode else "#1F1F1F")
        body_bg = "#FFFFFF" if use_light_tint else ("#1E2024" if d_mode else "#FFFFFF")
        tag_fg = "#3F6212" if use_light_tint else ("#BEF264" if d_mode else "#4D7C0F")
        btn_bg = "#FFFFFF" if use_light_tint else ("#2F3B1E" if d_mode else "#FFFFFF")
        btn_fg = "#3F6212" if use_light_tint else ("#D9F99D" if d_mode else "#3F6212")
        btn_hov = "#ECFCCB" if use_light_tint else ("#3F5222" if d_mode else "#ECFCCB")
        box.setStyleSheet(f"QFrame {{ background: {box_bg}; border: 1px solid {box_bdr}; border-radius: 5px; }}")
        vl = QVBoxLayout(box)
        vl.setContentsMargins(6, 4, 6, 6)
        vl.setSpacing(3)

        hdr = QHBoxLayout()
        grip = QLabel("⋮⋮", box)
        grip.setFixedWidth(14)
        grip.setCursor(Qt.CursorShape.SizeAllCursor)
        grip.setStyleSheet(f"border: none; color: {tag_fg}; font-weight: 700; background: transparent;")
        grip.setToolTip("Kéo để di chuyển khối ghi chú")
        hdr.addWidget(grip)
        tag_str = str(blk.get("tag") or "")
        if tag_str in ("todo", "todo_done"):
            chk = QCheckBox(box)
            chk.setChecked(tag_str == "todo_done")
            chk.setEnabled(not self.read_only)
            chk.toggled.connect(lambda c, b=blk: self._toggle_todo(b, c))
            hdr.addWidget(chk)
        elif tag_str:
            t_lbl = QLabel(f"★ {tag_str.upper()}", box)
            t_lbl.setStyleSheet(f"border: none; color: {tag_fg}; font-weight: 700; font-size: 8pt;")
            hdr.addWidget(t_lbl)
        body_lines = str(blk.get("body") or "").splitlines()
        cl_total = sum(1 for ln in body_lines if ln.lstrip().startswith(("[ ] ", "[x] ", "[X] ", "☐ ", "☑ ")))
        cl_done = sum(1 for ln in body_lines if ln.lstrip().startswith(("[x] ", "[X] ", "☑ ")))
        if cl_total > 0:
            cl_lbl = QLabel(f"☑ {cl_done}/{cl_total}", box)
            cl_lbl.setStyleSheet(f"border: none; color: {tag_fg}; font-weight: 700; font-size: 8pt; padding: 0 3px;")
            hdr.addWidget(cl_lbl)

        title_ed = QLineEdit(str(blk.get("title") or ""), box)
        title_ed.setCursorPosition(0)
        title_ed.setPlaceholderText("Tiêu đề khối...")
        title_ed.setReadOnly(self.read_only)
        title_ed.setStyleSheet(f"border: none; background: transparent; font-weight: 600; color: {title_fg};")
        title_ed.textChanged.connect(lambda t, b=blk: self._update_field(b, "title", t))
        box.text_fields.append((blk, "title", title_ed))
        hdr.addWidget(title_ed, 1)

        box_btn_css = (
            f"QPushButton {{ padding: 0px; border: 1px solid {box_bdr}; border-radius: 3px; "
            f"background: {btn_bg}; color: {btn_fg}; font-weight: 700; font-size: 9pt; }}"
            f"QPushButton:hover {{ background: {btn_hov}; border-color: {tag_fg}; }}"
        )
        tag_b = QPushButton("★", box)
        tag_b.setFixedSize(22, 20)
        tag_b.setStyleSheet(box_btn_css)
        tag_b.setToolTip("Đổi thẻ (To-Do / Quan trọng / Câu hỏi / Trống)")
        tag_b.clicked.connect(lambda _c=False, b=blk: self._cycle_block_tag(b))
        col_b = QPushButton("🎨", box)
        col_b.setFixedSize(22, 20)
        col_b.setStyleSheet(box_btn_css)
        col_b.setToolTip("Đổi màu nền khối ghi chú")
        col_b.clicked.connect(lambda _c=False, b=blk: self._cycle_block_bg_color(b))
        dup_b = QPushButton("⧉", box)
        dup_b.setFixedSize(22, 20)
        dup_b.setStyleSheet(box_btn_css)
        dup_b.setToolTip("Nhân bản khối ghi chú")
        dup_b.clicked.connect(lambda _c=False, b=blk: self._duplicate_block(b))
        move_r = QPushButton("→", box)
        move_r.setFixedSize(22, 20)
        move_r.setStyleSheet(box_btn_css)
        move_r.setToolTip("Dịch sang phải")
        move_r.clicked.connect(lambda _c=False, bx=box, b=blk: self._nudge_box(bx, b, 30, 0))
        move_d = QPushButton("↓", box)
        move_d.setFixedSize(22, 20)
        move_d.setStyleSheet(box_btn_css)
        move_d.setToolTip("Dịch xuống dưới")
        move_d.clicked.connect(lambda _c=False, bx=box, b=blk: self._nudge_box(bx, b, 0, 30))
        del_b = QPushButton("×", box)
        del_b.setFixedSize(22, 20)
        del_b.setStyleSheet(box_btn_css)
        del_b.setToolTip("Xóa khối ghi chú")
        del_b.clicked.connect(lambda _c=False, b=blk: self._delete_block(b))
        for btn in (tag_b, col_b, dup_b, move_r, move_d, del_b):
            btn.setEnabled(not self.read_only)
            hdr.addWidget(btn)
        vl.addLayout(hdr)

        if has_table:
            rows_data: list[list[str]] = [list(r) for r in (blk.get("table_rows") or [])]
            ncols = max((len(r) for r in rows_data), default=2)
            tbl = QTableWidget(len(rows_data), ncols, box)
            tbl.setStyleSheet(
                f"QTableWidget {{ background: {body_bg}; color: {title_fg}; gridline-color: {box_bdr}; border: 1px solid {box_bdr}; }}"
                f"QHeaderView::section {{ background: {box_bg}; color: {tag_fg}; font-weight: 600; border: 1px solid {box_bdr}; padding: 2px; }}"
            )
            tbl.horizontalHeader().setStretchLastSection(True)
            tbl.horizontalHeader().setVisible(False)
            tbl.verticalHeader().setVisible(False)
            for ri, row in enumerate(rows_data):
                for ci in range(ncols):
                    it = QTableWidgetItem(str(row[ci] if ci < len(row) else ""))
                    if ri == 0:
                        f_b = it.font()
                        f_b.setBold(True)
                        it.setFont(f_b)
                        it.setBackground(QColor(box_bg))
                    tbl.setItem(ri, ci, it)
            if self.read_only:
                tbl.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)

            def _sync_tbl(t_w: QTableWidget = tbl, b: dict[str, Any] = blk) -> None:
                b["table_rows"] = [
                    [t_w.item(r, c).text() if t_w.item(r, c) else "" for c in range(t_w.columnCount())]
                    for r in range(t_w.rowCount())
                ]
                self.page_mutated.emit()

            tbl.itemChanged.connect(lambda _it: _sync_tbl())
            vl.addWidget(tbl, 1)
            t_ctrl = QHBoxLayout()
            add_r_btn = QPushButton("+ Hàng", box)
            add_r_btn.setFixedHeight(20)
            add_r_btn.setStyleSheet(box_btn_css)
            add_c_btn = QPushButton("+ Cột", box)
            add_c_btn.setFixedHeight(20)
            add_c_btn.setStyleSheet(box_btn_css)
            del_r_btn = QPushButton("- Hàng", box)
            del_r_btn.setFixedHeight(20)
            del_r_btn.setStyleSheet(box_btn_css)
            del_c_btn = QPushButton("- Cột", box)
            del_c_btn.setFixedHeight(20)
            del_c_btn.setStyleSheet(box_btn_css)

            def _add_row(_checked: bool = False, t_w: QTableWidget = tbl) -> None:
                r = t_w.rowCount()
                t_w.blockSignals(True)
                t_w.insertRow(r)
                for c in range(t_w.columnCount()):
                    t_w.setItem(r, c, QTableWidgetItem(""))
                t_w.blockSignals(False)
                _sync_tbl()

            def _add_col(_checked: bool = False, t_w: QTableWidget = tbl) -> None:
                c = t_w.columnCount()
                t_w.blockSignals(True)
                t_w.insertColumn(c)
                for r in range(t_w.rowCount()):
                    it_new = QTableWidgetItem(f"Cột {c + 1}" if r == 0 else "")
                    if r == 0:
                        f_b = it_new.font()
                        f_b.setBold(True)
                        it_new.setFont(f_b)
                        it_new.setBackground(QColor(box_bg))
                    t_w.setItem(r, c, it_new)
                t_w.blockSignals(False)
                _sync_tbl()

            def _del_row(_checked: bool = False, t_w: QTableWidget = tbl) -> None:
                if t_w.rowCount() <= 1:
                    return
                idx = t_w.currentRow()
                if idx < 0:
                    idx = t_w.rowCount() - 1
                t_w.blockSignals(True)
                t_w.removeRow(idx)
                t_w.blockSignals(False)
                _sync_tbl()

            def _del_col(_checked: bool = False, t_w: QTableWidget = tbl) -> None:
                if t_w.columnCount() <= 1:
                    return
                idx = t_w.currentColumn()
                if idx < 0:
                    idx = t_w.columnCount() - 1
                t_w.blockSignals(True)
                t_w.removeColumn(idx)
                t_w.blockSignals(False)
                _sync_tbl()

            add_r_btn.clicked.connect(_add_row)
            add_c_btn.clicked.connect(_add_col)
            del_r_btn.clicked.connect(_del_row)
            del_c_btn.clicked.connect(_del_col)
            for tb in (add_r_btn, del_r_btn, add_c_btn, del_c_btn):
                tb.setEnabled(not self.read_only)
                t_ctrl.addWidget(tb)
            t_ctrl.addStretch(1)
            vl.addLayout(t_ctrl)
        else:
            body_ed = QPlainTextEdit(str(blk.get("body") or ""), box)
            body_ed.setReadOnly(self.read_only)
            body_ed.setStyleSheet(f"border: none; background: {body_bg}; color: {title_fg};")
            body_ed.textChanged.connect(lambda ed=body_ed, b=blk: self._update_field(b, "body", ed.toPlainText()))
            box.text_fields.append((blk, "body", body_ed))
            vl.addWidget(body_ed, 1)

        link_url = str(blk.get("link_url") or "").strip()
        if link_url:
            is_internal = link_url.startswith("hms-note://")
            link_btn = QPushButton(f"{'↪' if is_internal else '🔗'} {link_url}", box)
            link_btn.setCursor(Qt.CursorShape.PointingHandCursor)
            link_btn.setStyleSheet(
                f"QPushButton {{ text-align: left; border: none; color: {'#A3E635' if is_internal and d_mode else ('#4D7C0F' if is_internal else ('#93C5FD' if d_mode else '#0F6CBD'))}; "
                f"text-decoration: underline; background: transparent; padding: 2px 4px; font-size: 8.5pt; }}"
            )
            if is_internal:
                link_btn.clicked.connect(lambda _c=False, u=link_url: self.internal_link_clicked.emit(u))
            else:
                link_btn.clicked.connect(lambda _c=False, u=link_url: QDesktopServices.openUrl(QUrl(u)))
            vl.addWidget(link_btn)

        att_name = str(blk.get("attachment_name") or "").strip()
        if att_name:
            att_sz = int(blk.get("attachment_size") or 0)
            sz_lbl = f"{att_sz / 1024.0:.1f} KB" if att_sz >= 1024 else f"{att_sz} B"
            att_btn = QPushButton(f"📎 {att_name} ({sz_lbl})", box)
            att_btn.setCursor(Qt.CursorShape.PointingHandCursor)
            att_btn.setToolTip("Bấm để lưu tệp đính kèm ra đĩa")
            att_btn.setStyleSheet(
                f"QPushButton {{ text-align: left; border: 1px solid {box_bdr}; border-radius: 4px; "
                f"background: {'#2A3318' if d_mode else '#F7FEE7'}; color: {'#D9F99D' if d_mode else '#3F6212'}; "
                f"padding: 4px 8px; font-weight: 600; font-size: 8.5pt; }}"
            )
            att_btn.clicked.connect(lambda _c=False, an=att_name: self.attachment_extract_requested.emit(an))
            vl.addWidget(att_btn)

        audio_name = str(blk.get("audio_name") or "").strip()
        if audio_name:
            dur = int(blk.get("audio_duration_sec") or 0)
            aud_lbl = QLabel(f"🎙️ {audio_name} ({dur}s)", box)
            aud_lbl.setStyleSheet(
                f"QLabel {{ border: 1px solid {box_bdr}; border-radius: 4px; "
                f"background: {'#263019' if d_mode else '#F7FEE7'}; color: {'#D9F99D' if d_mode else '#3F6212'}; "
                f"padding: 4px 8px; font-weight: 600; font-size: 8.5pt; }}"
            )
            vl.addWidget(aud_lbl)

        img_name = str(blk.get("image_name") or "")
        if img_name and img_name in self._media:
            try:
                im = QImage.fromData(base64.b64decode(self._media[img_name]))
                if not im.isNull():
                    lbl_i = QLabel(box)
                    lbl_i.setPixmap(QPixmap.fromImage(im).scaled(220, 80, Qt.AspectRatioMode.KeepAspectRatio))
                    vl.addWidget(lbl_i)
            except Exception:
                pass

        box.show()
        self._containers.append(box)

    def _toggle_todo(self, blk: dict[str, Any], checked: bool) -> None:
        blk["tag"] = "todo_done" if checked else "todo"
        self.page_mutated.emit()

    def _update_field(self, blk: dict[str, Any], key: str, val: str) -> None:
        blk[key] = val
        self.text_typed.emit(str(blk.get("id") or ""), key)

    def _nudge_box(self, box: QFrame, blk: dict[str, Any], dx: int, dy: int) -> None:
        blk["x"] = float(blk.get("x", 40)) + dx
        blk["y"] = float(blk.get("y", 40)) + dy
        box.move(int(blk["x"]), int(blk["y"]))
        self._changed_by_mouse()

    def _cycle_block_tag(self, blk: dict[str, Any]) -> None:
        order = ("", "todo", "important", "question")
        cur = str(blk.get("tag") or "")
        if cur == "todo_done":
            cur = "todo"
        nxt = order[(order.index(cur) + 1) % len(order)] if cur in order else "todo"
        blk["tag"] = nxt
        self.set_page(self._page, self._media)
        self.page_mutated.emit()

    def _cycle_block_bg_color(self, blk: dict[str, Any]) -> None:
        palette = ("", "#FEF9C3", "#ECFCCB", "#DBEAFE", "#FCE7F3")
        cur = str(blk.get("bg_color") or "").upper()
        nxt = palette[(palette.index(cur) + 1) % len(palette)] if cur in palette else palette[1]
        blk["bg_color"] = nxt
        self.set_page(self._page, self._media)
        self.page_mutated.emit()

    def _duplicate_block(self, blk: dict[str, Any]) -> None:
        clone = copy.deepcopy(blk)
        clone["id"] = uuid.uuid4().hex[:6]
        clone["x"] = float(blk.get("x", 40.0)) + 24.0
        clone["y"] = float(blk.get("y", 40.0)) + 32.0
        self._page.setdefault("blocks", []).append(clone)
        self.set_page(self._page, self._media)
        self.page_mutated.emit()

    def _delete_block(self, blk: dict[str, Any]) -> None:
        self._page["blocks"] = [b for b in (self._page.get("blocks") or []) if b.get("id") != blk.get("id")]
        self.set_page(self._page, self._media)
        self.page_mutated.emit()

    def paintEvent(self, event: object) -> None:
        super().paintEvent(event)  # type: ignore[misc]
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        bg_hex = "#26282C" if (self._is_dark and self.paper_color.upper() == "#FFFFFF") else self.paper_color
        p.fillRect(self.rect(), QColor(bg_hex))
        rs = (self.rule_style or "plain").strip().lower()
        step_map = {"narrow": 20, "college": 28, "ruled": 28, "wide": 36, "grid_sm": 20, "grid_lg": 28, "grid": 28}
        if rs in step_map:
            step = step_map[rs]
            p.setPen(QPen(QColor("#3E3256" if self._is_dark else "#D9F99D"), 1.0))
            for y in range(40, self.height(), step):
                p.drawLine(24, y, self.width() - 24, y)
            if rs in ("grid", "grid_sm", "grid_lg"):
                for x in range(24, self.width() - 24, step):
                    p.drawLine(x, 24, x, self.height() - 24)
        self.paint_drawing(p, self._page)
        paint_guides(p, self.smart_guides, QPointF)
        p.end()

    @staticmethod
    def paint_drawing(p: QPainter, page: dict[str, Any]) -> None:
        """Ink strokes and shapes of a page."""
        for st in page.get("ink_strokes") or []:
            pts = st.get("points") or []
            if len(pts) < 2:
                continue
            col = QColor(str(st.get("color") or "#7719AA"))
            w_val = float(st.get("width", 2.5))
            if w_val >= 8.0:
                col.setAlpha(110)
            p.setPen(QPen(col, w_val, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
            path = QPainterPath(QPointF(pts[0][0], pts[0][1]))
            for x, y in pts[1:]:
                path.lineTo(x, y)
            p.drawPath(path)
        # Draw OneNote 16 Vector Shapes (line, rect, ellipse, arrow)
        for sh in page.get("shapes") or []:
            kind = str(sh.get("kind") or "line").strip().lower()
            x1 = float(sh.get("x1", 0.0))
            y1 = float(sh.get("y1", 0.0))
            x2 = float(sh.get("x2", 0.0))
            y2 = float(sh.get("y2", 0.0))
            col = QColor(str(sh.get("color") or "#7719AA"))
            w_val = max(1.0, float(sh.get("width", 2.5) or 2.5))
            p.setPen(QPen(col, w_val, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
            p.setBrush(Qt.BrushStyle.NoBrush)
            if kind == "rect":
                p.drawRect(QRectF(min(x1, x2), min(y1, y2), abs(x2 - x1), abs(y2 - y1)))
            elif kind == "ellipse":
                p.drawEllipse(QRectF(min(x1, x2), min(y1, y2), abs(x2 - x1), abs(y2 - y1)))
            elif kind == "arrow":
                p.drawLine(QPointF(x1, y1), QPointF(x2, y2))
                ang = math.atan2(y2 - y1, x2 - x1)
                head_len = max(10.0, w_val * 4.5)
                for delta in (2.6, -2.6):
                    hx = x2 + head_len * math.cos(ang + delta)
                    hy = y2 + head_len * math.sin(ang + delta)
                    p.drawLine(QPointF(x2, y2), QPointF(hx, hy))
            else:
                p.drawLine(QPointF(x1, y1), QPointF(x2, y2))

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if self.read_only or event.button() != Qt.MouseButton.LeftButton:
            return
        if self.ink_mode:
            self._drawing = True
            self._page.setdefault("ink_strokes", []).append({"color": self.pen_color, "width": float(self.pen_width), "points": [[event.position().x(), event.position().y()]]})
            self.update()
        elif self.eraser_mode:
            px, py = event.position().x(), event.position().y()
            strokes = self._page.get("ink_strokes") or []
            self._page["ink_strokes"] = [
                st for st in strokes
                if not any(abs(pt[0] - px) < 16 and abs(pt[1] - py) < 16 for pt in st.get("points") or [])
            ]
            if len(self._page["ink_strokes"]) != len(strokes):
                self._changed_by_mouse()
            self.update()

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        if self._drawing and self.ink_mode and not self.read_only:
            strokes = self._page.get("ink_strokes") or []
            if strokes:
                strokes[-1]["points"].append([event.position().x(), event.position().y()])
                self.update()

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if self._drawing:
            self._drawing = False
            self._changed_by_mouse()

    def mouseDoubleClickEvent(self, event: QMouseEvent) -> None:
        if self.read_only or self.ink_mode or self.eraser_mode or event.button() != Qt.MouseButton.LeftButton:
            return
        x = max(12.0, float(event.position().x()) - 24.0)
        y = max(12.0, float(event.position().y()) - 14.0)
        blk = {
            "id": uuid.uuid4().hex[:6],
            "x": x,
            "y": y,
            "w": 320.0,
            "title": "",
            "body": "",
            "tag": "",
        }
        self._page.setdefault("blocks", []).append(blk)
        self._spawn_container(blk)
        self.fit_to_content()
        self._containers[-1].text_fields[-1][2].setFocus()  # type: ignore[attr-defined]
        self.page_mutated.emit()


class ONoteMainWindow(ONoteExtras, OfficeAppMainWindow):
    """HMS-ENOTE multi-section notebook workspace with search, tags, ink & LAN co-edit."""

    def __init__(self, runtime_paths: SuiteRuntimePaths | None = None) -> None:
        lang = get_suite_language(runtime_paths)
        tabs, qat = self.build_ribbon_defs(lang)
        super().__init__("enote", tabs, qat_commands=qat, runtime_paths=runtime_paths)

        self._nb: dict[str, Any] = {
            "title": "Sổ tay HMS-ENOTE",
            "sections": [
                {
                    "id": "sec1",
                    "title": "Ghi chú nhanh",
                    "color": "#4D7C0F",
                    "pages": [
                        {
                            "id": "pg1",
                            "title": "Trang chào mừng",
                            "created_at": _dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
                            "level": 0,
                            "blocks": [
                                {"id": "b1", "x": 36, "y": 32, "w": 360, "title": "Ý tưởng hôm nay", "body": "Ghi chép tự do, kéo thả và gắn thẻ To-Do.", "tag": "todo"}
                            ],
                            "ink_strokes": [],
                        }
                    ],
                }
            ],
            "media": {},
        }
        self._sec_idx = 0
        self._page_idx = 0
        self._suppress = False
        self._full_page_mode = False
        self._ink_redo_stack: list[dict[str, Any]] = []
        # [state before, state after, (section, page) shown before]; see _record_change
        self._nb_undo_stack: list[list[Any]] = []
        self._nb_redo_stack: list[list[Any]] = []
        self._hist_base: dict[str, Any] = {}
        self._hist_pos = (0, 0)
        self._typing: tuple[Any, ...] | None = None
        self._typed_at = 0.0
        self._pen_sizes = (1.5, 3.0, 6.0)
        self._pen_size_idx = 1
        self._collapsed_parents: set[str] = set()
        self._section_keys: dict[str, state.SectionKey] = {}  # protected sections that are open now
        self._old_protected: dict[str, dict[str, Any]] = {}  # hidden parts of sections older versions "protected"

        self._build_workspace()
        self.backstage.print_page.set_choices(
            scopes=(
                ("page", ("Trang đang mở", "This page", "현재 페이지")),
                ("section", ("Cả mục", "This section", "현재 섹션")),
                ("notebook", ("Cả sổ ghi chú", "The whole notebook", "전체 전자 필기장")),
            )
        )
        self._install_onote_shortcuts()
        self.ribbon.command_triggered.connect(self._on_command)
        self.ribbon.command_toggled.connect(self._on_toggled)
        self.status_metrics_clicked.connect(lambda: self._on_command("note.page_stats"))
        # As in OneNote, and as the menu of the page list says; a new notebook is in the File page
        self._shortcut_new.activated.disconnect()
        self._shortcut_new.activated.connect(lambda: self._on_command("note.add_page"))
        self._refresh_nav()
        self._reset_history()

    def build_ribbon_defs(self, lang: str) -> tuple[tuple[RibbonTabDef, ...], tuple[RibbonCommandDef, ...]]:
        tabs = (
            RibbonTabDef(
                "home",
                tr("Trang chủ", "Home", "홈", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Sổ tay & Trang", "Notebooks & Pages", "전자 필기장 및 페이지", lang=lang),
                        (
                            RibbonCommandDef("note.add_sec", tr("Thêm Mục", "New Section", "새 섹션", lang=lang), "new_section", large=True),
                            RibbonCommandDef("note.add_page", tr("Trang mới", "New Page", "새 페이지", lang=lang), "new_page", large=True),
                            RibbonCommandDef("note.add_subpage", tr("Trang con", "Subpage", "하위 페이지", lang=lang), "new_subpage"),
                            RibbonCommandDef("note.duplicate_page", tr("Nhân đôi", "Duplicate", "복제", lang=lang), "duplicate_page", tooltip=tr("Nhân đôi trang", "Duplicate Page", "페이지 복제", lang=lang)),
                            RibbonCommandDef("note.del_page", tr("Xóa Trang", "Delete Page", "페이지 삭제", lang=lang), "delete_page"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Khối ghi chú", "Notes", "메모", lang=lang),
                        (
                            RibbonCommandDef("note.add_block", tr("Ghi chú mới", "New Note", "새 메모", lang=lang), "note_block", large=True),
                            RibbonCommandDef("note.add_image", tr("Chèn Ảnh", "Picture", "그림", lang=lang), "insert_image", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Thẻ", "Tags", "태그", lang=lang),
                        (
                            RibbonCommandDef("note.add_todo", tr("Việc cần làm", "To Do", "할 일", lang=lang), "todo", large=True),
                            RibbonCommandDef("note.add_important", tr("Quan trọng", "Important", "중요", lang=lang), "tag_star", large=True),
                            RibbonCommandDef("note.find_tags", tr("Tìm thẻ", "Find Tags", "태그 찾기", lang=lang), "find_tags", large=True, checkable=True),
                        ),
                    ),
                    extras.review_group(lang),
                    RibbonGroupDef(
                        tr("Xuất & Chia sẻ", "Export & Share", "내보내기 및 공유", lang=lang),
                        (
                            RibbonCommandDef("note.export_docx", tr("Xuất Word", "Export Word", "Word 내보내기", lang=lang), "file_word"),
                            RibbonCommandDef("note.export_html", tr("Xuất HTML", "Export HTML", "HTML 내보내기", lang=lang), "file_html"),
                            RibbonCommandDef("note.export_md", tr("Xuất MD", "Export MD", "MD 내보내기", lang=lang), "file_markdown"),
                            RibbonCommandDef("note.lan_share", tr("Chia sẻ LAN", "LAN Share", "LAN 공유", lang=lang), "lan_share", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "insert",
                tr("Chèn", "Insert", "삽입", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Nội dung", "Content", "내용", lang=lang),
                        (
                            RibbonCommandDef("note.add_block", tr("Ghi chú mới", "New Note", "새 메모", lang=lang), "note_block", large=True),
                            RibbonCommandDef("note.add_table", tr("Bảng ghi chú", "Table Note", "표 메모", lang=lang), "insert_table", large=True),
                            RibbonCommandDef("note.add_image", tr("Chèn Ảnh", "Picture", "그림", lang=lang), "insert_image", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Liên kết & Tệp", "Links & Files", "링크 및 파일", lang=lang),
                        (
                            RibbonCommandDef("note.add_link", tr("Liên kết", "Link", "링크", lang=lang), "hyperlink", large=True),
                            RibbonCommandDef("note.attach_file", tr("Đính kèm tệp", "Attach File", "파일 첨부", lang=lang), "attach_file", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Thời gian", "Time Stamp", "시간", lang=lang),
                        (
                            RibbonCommandDef("note.add_date", tr("Ngày giờ", "Date/Time", "날짜/시간", lang=lang), "calendar", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Trang", "Page", "페이지", lang=lang),
                        (
                            RibbonCommandDef("note.page_template", tr("Mẫu trang", "Templates", "페이지 서식", lang=lang), "page_template", large=True),
                            RibbonCommandDef("note.import_md", tr("Nhập MD", "Import MD", "MD 가져오기", lang=lang), "file_markdown", large=True),
                        ),
                    ),
                    extras.pages_group(lang),
                    RibbonGroupDef(
                        tr("Phiên bản", "Versions", "버전", lang=lang),
                        (
                            RibbonCommandDef("note.page_versions", tr("Phiên bản trang", "Page Versions", "페이지 버전", lang=lang), "page_versions", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "draw",
                tr("Vẽ tay", "Draw", "그리기", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Công cụ", "Tools", "도구", lang=lang),
                        (
                            RibbonCommandDef("note.ink_toggle", tr("Bút mực", "Ink Pen", "잉크 펜", lang=lang), "ink_pen", large=True, checkable=True),
                            RibbonCommandDef("note.eraser_toggle", tr("Tẩy nét", "Eraser", "지우개", lang=lang), "ink_eraser", large=True, checkable=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Màu & Cỡ nét", "Colors & Size", "색상 및 굵기", lang=lang),
                        (
                            RibbonCommandDef("note.pen_purple", tr("Tím", "Purple", "보라", lang=lang), "pen_purple"),
                            RibbonCommandDef("note.pen_blue", tr("Xanh", "Blue", "파랑", lang=lang), "pen_blue"),
                            RibbonCommandDef("note.pen_red", tr("Đỏ", "Red", "빨강", lang=lang), "pen_red"),
                            RibbonCommandDef("note.pen_highlight", tr("Dạ quang", "Highlighter", "형광펜", lang=lang), "highlight"),
                            RibbonCommandDef("note.pen_size", tr("Cỡ nét", "Pen Size", "펜 굵기", lang=lang), "pen_size"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Chỉnh nét", "Edit Ink", "잉크 편집", lang=lang),
                        (
                            RibbonCommandDef("note.undo_ink", tr("Hoàn tác nét", "Undo Stroke", "획 실행 취소", lang=lang), "undo", large=True),
                            RibbonCommandDef("note.redo_ink", tr("Làm lại nét", "Redo Stroke", "획 다시 실행", lang=lang), "redo", large=True),
                            RibbonCommandDef("note.clear_ink", tr("Xóa hết", "Clear Ink", "모두 지우기", lang=lang), "clear_ink", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "view",
                tr("Hiển thị", "View", "보기", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Giấy", "Paper", "용지", lang=lang),
                        (
                            RibbonCommandDef("note.rule_plain", tr("Trang trơn", "Plain Paper", "백지", lang=lang), "paper_white"),
                            RibbonCommandDef("note.rule_lines", tr("Dòng kẻ", "Rule Lines", "눈금선", lang=lang), "rule_lines"),
                            RibbonCommandDef("note.rule_grid", tr("Lưới ô", "Grid Lines", "모눈종이", lang=lang), "grid_lines"),
                            RibbonCommandDef("note.paper_tint", tr("Màu giấy", "Paper Color", "용지 색", lang=lang), "paper_cream", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Trang", "Page", "페이지", lang=lang),
                        (
                            RibbonCommandDef("note.full_page", tr("Toàn trang (F11)", "Full Page (F11)", "전체 페이지 (F11)", lang=lang), "full_screen", large=True, checkable=True),
                            RibbonCommandDef("note.page_stats", tr("Thống kê trang", "Page Stats", "페이지 통계", lang=lang), "word_count", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Bảo vệ", "Protect", "보호", lang=lang),
                        (
                            RibbonCommandDef("note.pin_page", tr("Ghim trang", "Pin Page", "페이지 고정", lang=lang), "pin", tooltip=tr("Đưa trang lên đầu mục; bấm lại để bỏ", "Keeps the page at the top; press again to unpin", "페이지를 맨 위에 고정; 다시 누르면 해제", lang=lang)),
                            RibbonCommandDef("note.lock_page", tr("Khóa trang", "Lock Page", "페이지 잠금", lang=lang), "lock", tooltip=tr("Trang chỉ đọc; bấm lại để mở", "Makes the page read-only; press again to unlock", "페이지 읽기 전용; 다시 누르면 해제", lang=lang)),
                        ),
                    ),
                    extras.notebook_group(lang),
                    RibbonGroupDef(
                        tr("Sổ tay", "Notebook", "전자 필기장", lang=lang),
                        (
                            RibbonCommandDef("note.export_notebook", tr("Xuất Sổ tay", "Export Notebook", "필기장 내보내기", lang=lang), "export_pdf", large=True),
                            RibbonCommandDef("note.recycle_bin", tr("Thùng rác", "Recycle Bin", "휴지통", lang=lang), "empty_trash", large=True),
                        ),
                    ),
                ),
            ),
        )
        qat = (
            RibbonCommandDef("note.save", tr("Lưu (.hnote)", "Save (.hnote)", "저장 (.hnote)", lang=lang), "save"),
            RibbonCommandDef("note.add_block", tr("Ghi chú mới", "New Note", "새 메모", lang=lang), "text_frame"),
            RibbonCommandDef("note.export_pdf", tr("Xuất PDF", "Export PDF", "PDF 내보내기", lang=lang), "export_pdf"),
        )
        return tabs, qat

    def retranslate_workspace(self, lang: str) -> None:
        self.search_in.setPlaceholderText(
            tr("Tìm toàn sổ tay (tìm song song)...", "Search notebook (parallel)...", "전자 필기장 전체 검색...", lang=lang)
        )
        self._sec_hdr.setText(tr("<b>Mục (Sections)</b>", "<b>Sections</b>", "<b>섹션</b>", lang=lang))
        self._pages_hdr.setText(tr("<b>Trang & Trang con</b>", "<b>Pages & Subpages</b>", "<b>페이지 및 하위 페이지</b>", lang=lang))
        if hasattr(self, "_add_sec_tab_btn"):
            self._add_sec_tab_btn.setToolTip(tr("Thêm mục mới", "Add Section", "새 섹션 추가", lang=lang))
        if hasattr(self, "_tags_hdr"):
            self._tags_hdr.setText(tr("<b>Tổng hợp Thẻ (Tags)</b>", "<b>Tag Summary</b>", "<b>태그 요약</b>", lang=lang))
            if hasattr(self, "tags_unchecked_chk"):
                self.tags_unchecked_chk.setText(tr("Chỉ hiện việc chưa làm", "Unchecked To-Do only", "미완료 할 일만", lang=lang))
            self._tags_refresh_btn.setText(tr("Cập nhật thẻ", "Refresh Tags", "태그 새로 고침", lang=lang))
            if hasattr(self, "_tags_summary_page_btn"):
                self._tags_summary_page_btn.setText(tr("Tạo trang tổng hợp", "Create Summary Page", "요약 페이지 만들기", lang=lang))
        if hasattr(self, "_nb"):
            self._refresh_nav()

    def _build_workspace(self) -> None:
        split = QSplitter(Qt.Orientation.Horizontal, self.content_host)

        left = QWidget(split)
        self._nav_pane = left
        left.setFixedWidth(238)
        ll = QVBoxLayout(left)
        ll.setContentsMargins(8, 8, 8, 8)
        self.search_in = QLineEdit(left)
        self.search_in.setPlaceholderText(
            tr("Tìm toàn sổ tay (tìm song song)...", "Search notebook (parallel)...", "전자 필기장 전체 검색...", lang=self._lang)
        )
        self.search_in.textChanged.connect(self._on_search)
        ll.addWidget(self.search_in)
        self.search_results_list = QListWidget(left)
        self.search_results_list.setMaximumHeight(130)
        self.search_results_list.setWordWrap(True)
        self.search_results_list.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.search_results_list.setVisible(False)
        self.search_results_list.itemClicked.connect(self._on_search_result_clicked)
        ll.addWidget(self.search_results_list)
        self._pages_hdr = QLabel(tr("<b>Trang & Trang con</b>", "<b>Pages & Subpages</b>", "<b>페이지 및 하위 페이지</b>", lang=self._lang), left)
        ll.addWidget(self._pages_hdr)
        self.page_list = QListWidget(left)
        self.page_list.currentRowChanged.connect(self._on_page_selected)
        self.page_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.page_list.customContextMenuRequested.connect(self._show_page_context_menu)
        ll.addWidget(self.page_list, 1)
        self._sec_hdr = QLabel(tr("<b>Mục (Sections)</b>", "<b>Sections</b>", "<b>섹션</b>", lang=self._lang), left)
        ll.addWidget(self._sec_hdr)
        self.sec_list = QListWidget(left)
        self.sec_list.setMaximumHeight(110)
        self.sec_list.currentRowChanged.connect(self._on_sec_selected)
        self.sec_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.sec_list.customContextMenuRequested.connect(self._show_sec_list_menu)
        ll.addWidget(self.sec_list)

        right = QWidget(split)
        rl = QVBoxLayout(right)
        rl.setContentsMargins(10, 6, 10, 8)
        rl.setSpacing(6)

        # Colored horizontal OneNote Section Tab Strip
        self.sec_tabs_bar = QFrame(right)
        self.sec_tabs_bar.setFixedHeight(32)
        self.sec_tabs_bar.setStyleSheet("QFrame { background: #F3F2F1; border-bottom: 2px solid #4D7C0F; }")
        self._sec_tabs_lay = QHBoxLayout(self.sec_tabs_bar)
        self._sec_tabs_lay.setContentsMargins(6, 4, 6, 0)
        self._sec_tabs_lay.setSpacing(4)
        self._add_sec_tab_btn = QPushButton("+", self.sec_tabs_bar)
        self._add_sec_tab_btn.setFixedSize(26, 24)
        self._add_sec_tab_btn.setStyleSheet("QPushButton { padding: 0px; font-weight: 700; color: #4D7C0F; border: 1px dashed #A3E635; border-radius: 4px; background: #FFFFFF; }")
        self._add_sec_tab_btn.clicked.connect(lambda: self._on_command("note.add_sec"))
        self._sec_tabs_lay.addWidget(self._add_sec_tab_btn)
        self._sec_tabs_lay.addStretch(1)
        rl.addWidget(self.sec_tabs_bar)

        self.page_title_in = QLineEdit(right)
        self.page_title_in.setStyleSheet("font-size: 14pt; font-weight: 700; border: none; border-bottom: 2px solid #4D7C0F; background: transparent;")
        self.page_title_in.textChanged.connect(self._on_page_title_changed)
        rl.addWidget(self.page_title_in)

        self.page_created_lbl = QLabel("", right)
        self.page_created_lbl.setStyleSheet("color: #605E5C; font-size: 8.5pt; padding-left: 2px;")
        rl.addWidget(self.page_created_lbl)

        scroll = QScrollArea(right)
        scroll.setWidgetResizable(True)
        self.canvas = _InkOverlayCanvas(scroll)
        self.canvas.page_mutated.connect(self._on_mutated)
        self.canvas.text_typed.connect(lambda bid, key: self._on_mutated(typing=(bid, key)))
        self.canvas.internal_link_clicked.connect(self.navigate_to_internal_link)
        self.canvas.attachment_extract_requested.connect(self._extract_attachment_dialog)
        scroll.setWidget(self.canvas)
        self._scroll = scroll
        rl.addWidget(scroll, 1)

        # Right Tag Summary Pane (Find Tags)
        self.tags_pane = QFrame(split)
        self.tags_pane.setFixedWidth(250)
        tl = QVBoxLayout(self.tags_pane)
        tl.setContentsMargins(8, 8, 8, 8)
        tl.setSpacing(6)
        self._tags_hdr = QLabel(tr("<b>Tổng hợp Thẻ (Tags)</b>", "<b>Tag Summary</b>", "<b>태그 요약</b>", lang=self._lang), self.tags_pane)
        tl.addWidget(self._tags_hdr)
        self.tags_unchecked_chk = QCheckBox(
            tr("Chỉ hiện việc chưa làm", "Unchecked To-Do only", "미완료 할 일만", lang=self._lang),
            self.tags_pane,
        )
        self.tags_unchecked_chk.toggled.connect(lambda _c: self._refresh_tag_summary())
        tl.addWidget(self.tags_unchecked_chk)
        self.tags_filter_cb = QComboBox(self.tags_pane)
        self.tags_filter_cb.addItem(tr("Tất cả thẻ", "All Tags", "모든 태그", lang=self._lang), "")
        self.tags_filter_cb.addItem(tr("☐ Việc chưa làm", "☐ Open To-Do", "☐ 미완료 할 일", lang=self._lang), "todo")
        self.tags_filter_cb.addItem(tr("☑ Đã hoàn thành", "☑ Completed To-Do", "☑ 완료된 할 일", lang=self._lang), "todo_done")
        self.tags_filter_cb.addItem(tr("★ Quan trọng", "★ Important", "★ 중요", lang=self._lang), "important")
        self.tags_filter_cb.addItem(tr("? Câu hỏi", "? Question", "? 질문", lang=self._lang), "question")
        self.tags_filter_cb.currentIndexChanged.connect(lambda _i: self._refresh_tag_summary())
        tl.addWidget(self.tags_filter_cb)
        self.tags_list = QListWidget(self.tags_pane)
        self.tags_list.itemClicked.connect(self._on_tag_summary_clicked)
        tl.addWidget(self.tags_list, 1)
        self._tags_refresh_btn = QPushButton(tr("Cập nhật thẻ", "Refresh Tags", "태그 새로 고침", lang=self._lang), self.tags_pane)
        self._tags_refresh_btn.clicked.connect(self._refresh_tag_summary)
        tl.addWidget(self._tags_refresh_btn)
        self._tags_summary_page_btn = QPushButton(tr("Tạo trang tổng hợp", "Create Summary Page", "요약 페이지 만들기", lang=self._lang), self.tags_pane)
        self._tags_summary_page_btn.setProperty("accent", True)
        self._tags_summary_page_btn.clicked.connect(lambda: self.create_tag_summary_page())
        tl.addWidget(self._tags_summary_page_btn)
        self.tags_pane.setVisible(False)

        split.setSizes([238, 962, 250])
        self.content_layout.addWidget(split, 1)
        self._apply_onote_styles()

    def _apply_onote_styles(self) -> None:
        pal = self._palette
        if not hasattr(self, "sec_tabs_bar"):
            return
        btn_bg = pal.control_bg if pal.is_dark else "#FFFFFF"
        btn_fg = "#BEF264" if pal.is_dark else "#4D7C0F"
        self._add_sec_tab_btn.setStyleSheet(
            f"QPushButton {{ padding: 0px; font-weight: 700; color: {btn_fg}; border: 1px dashed #A3E635; border-radius: 4px; background: {btn_bg}; }}"
        )
        self.page_title_in.setStyleSheet(
            f"font-size: 14pt; font-weight: 700; color: {pal.text_primary}; border: none; border-bottom: 2px solid #4D7C0F; background: transparent;"
        )
        if hasattr(self, "page_created_lbl"):
            self.page_created_lbl.setStyleSheet(f"color: {pal.text_subtle}; font-size: 8.5pt; padding-left: 2px;")
        if hasattr(self, "tags_pane"):
            self.tags_pane.setStyleSheet(f"QFrame {{ background: {pal.ribbon_body_bg}; border-left: 1px solid {pal.control_border}; }}")
        if hasattr(self, "search_results_list"):
            sr_bg = "#263019" if pal.is_dark else "#F7FEE7"
            self.search_results_list.setStyleSheet(
                f"QListWidget {{ background: {sr_bg}; color: {pal.text_primary}; border: 1px solid #A3E635; border-radius: 4px; font-size: 8.5pt; }}"
                "QListWidget::item { padding: 3px 5px; }"
            )
        self.canvas.set_theme_dark(pal.is_dark)
        self._refresh_section_tabs()

    def apply_office_theme(self, theme_name: str) -> None:
        super().apply_office_theme(theme_name)
        self._apply_onote_styles()

    def _cur_section(self) -> dict[str, Any]:
        secs = self._nb["sections"]
        if not secs:
            secs.append({"id": "sec1", "title": "Mục 1", "color": "#4D7C0F", "pages": []})
        self._sec_idx = max(0, min(self._sec_idx, len(secs) - 1))
        return secs[self._sec_idx]

    def _cur_page(self) -> dict[str, Any]:
        sec = self._cur_section()
        if self.is_section_locked():
            return {
                "id": "_locked",
                "title": tr("🔒 Mục được bảo vệ bằng mật khẩu", "🔒 Password-Protected Section", "🔒 암호로 보호된 섹션", lang=self._lang),
                "blocks": [],
                "ink_strokes": [],
            }
        pages = sec.setdefault("pages", [])
        if not pages:
            pages.append({"id": uuid.uuid4().hex[:6], "title": "Trang mới", "level": 0, "blocks": [], "ink_strokes": []})
        self._page_idx = max(0, min(self._page_idx, len(pages) - 1))
        return pages[self._page_idx]

    def _refresh_section_tabs(self) -> None:
        while self._sec_tabs_lay.count() > 0:
            it = self._sec_tabs_lay.takeAt(0)
            w = it.widget()
            if w is not None and w is not self._add_sec_tab_btn:
                w.hide()
                w.setParent(None)
                w.deleteLater()
        pal = self._palette
        bar_bg = pal.ribbon_body_bg if pal.is_dark else "#F3F2F1"
        active_bg = pal.page_bg if pal.is_dark else "#FFFFFF"
        palette_cols = ("#4D7C0F", "#0F6CBD", "#7719AA", "#CA5010", "#C4314B")
        for idx, sec in enumerate(self._nb["sections"]):
            col = str(sec.get("color") or palette_cols[idx % len(palette_cols)])
            sec_lock_pref = "🔒 " if self.is_section_locked(idx) else ""
            grp_name = str(sec.get("section_group") or "").strip()
            grp_pref = f"[{grp_name}] " if grp_name else ""
            btn = QPushButton(f"{sec_lock_pref}{grp_pref}{sec['title']}", self.sec_tabs_bar)
            btn.setFixedHeight(26)
            btn.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
            btn.customContextMenuRequested.connect(lambda pos, si=idx, b=btn: self._sec_tab_menu(b, si, pos))
            active = idx == self._sec_idx
            if active:
                active_fg = "#D9F99D" if pal.is_dark and col == "#4D7C0F" else (pal.text_primary if pal.is_dark else col)
                btn.setStyleSheet(
                    f"QPushButton {{ background: {active_bg}; color: {active_fg}; border: 1px solid {col}; border-top: 3px solid {col}; border-bottom: none; border-top-left-radius: 4px; border-top-right-radius: 4px; padding: 2px 12px; font-weight: 700; }}"
                )
                self.sec_tabs_bar.setStyleSheet(f"QFrame {{ background: {bar_bg}; border-bottom: 2px solid {col}; }}")
            else:
                btn.setStyleSheet(
                    f"QPushButton {{ background: {col}; color: #FFFFFF; border: none; border-top-left-radius: 4px; border-top-right-radius: 4px; padding: 2px 12px; opacity: 0.9; }}"
                    f"QPushButton:hover {{ opacity: 1.0; }}"
                )
            btn.clicked.connect(lambda _c=False, si=idx: self._on_sec_selected(si))
            self._sec_tabs_lay.addWidget(btn)
        self._sec_tabs_lay.addWidget(self._add_sec_tab_btn)
        self._sec_tabs_lay.addStretch(1)

    def _show_sec_list_menu(self, pos: QPoint) -> None:
        it = self.sec_list.itemAt(pos)
        idx = self.sec_list.row(it) if it is not None else self._sec_idx
        if 0 <= idx < len(self._nb["sections"]):
            self._sec_tab_menu(self.sec_list, idx, pos)

    def move_section(self, sec_idx: int, delta: int) -> bool:
        """Reorder a section tab left (delta=-1) or right (delta=+1)."""
        secs = self._nb.get("sections") or []
        target = sec_idx + int(delta)
        if self._read_only or not (0 <= sec_idx < len(secs)) or not (0 <= target < len(secs)) or target == sec_idx:
            return False
        sec = secs.pop(sec_idx)
        secs.insert(target, sec)
        self._sec_idx = target
        self._refresh_nav()
        self._on_mutated()
        return True

    def _sec_tab_menu(self, btn: QWidget, sec_idx: int, pos: QPoint) -> None:
        if self._read_only or not (0 <= sec_idx < len(self._nb["sections"])):
            return
        menu = QMenu(btn)
        act_rename = menu.addAction(tr("Đổi tên mục...", "Rename Section...", "섹션 이름 바꾸기...", lang=self._lang))
        act_color = menu.addAction(tr("Chọn màu mục...", "Section Color...", "섹션 색 선택...", lang=self._lang))
        act_left = menu.addAction(tr("Di chuyển sang trái", "Move Section Left", "왼쪽으로 이동", lang=self._lang))
        act_left.setEnabled(sec_idx > 0)
        act_right = menu.addAction(tr("Di chuyển sang phải", "Move Section Right", "오른쪽으로 이동", lang=self._lang))
        act_right.setEnabled(sec_idx + 1 < len(self._nb["sections"]))
        act_exp_sec = menu.addAction(tr("Xuất Mục ra Word (.docx)...", "Export Section to Word (.docx)...", "섹션을 Word(.docx)로 내보내기...", lang=self._lang))
        locked = self.is_section_locked(sec_idx)
        act_exp_sec.setEnabled(not locked)
        is_open = not locked and str(self._nb["sections"][sec_idx].get("id") or "") in self._section_keys
        has_pw = locked or is_open
        if locked:
            pw_label = tr("Mở khóa Mục bằng mật khẩu...", "Unlock Section...", "섹션 잠금 해제...", lang=self._lang)
        elif is_open:
            pw_label = tr("Khóa lại Mục ngay", "Lock Section Now", "지금 섹션 잠그기", lang=self._lang)
        else:
            pw_label = tr("Đặt mật khẩu bảo vệ Mục...", "Password-Protect Section...", "섹션 암호 설정...", lang=self._lang)
        act_pw_set = menu.addAction(pw_label)
        act_pw_rm = menu.addAction(tr("Gỡ mật khẩu Mục...", "Remove Section Password...", "섹션 암호 제거...", lang=self._lang)) if has_pw else None
        menu.addSeparator()
        act_del = menu.addAction(tr("Xóa mục", "Delete Section", "섹션 삭제", lang=self._lang))
        act_del.setEnabled(len(self._nb["sections"]) > 1 and not locked)
        chosen = menu.exec(btn.mapToGlobal(pos))
        if chosen == act_rename:
            cur_t = str(self._nb["sections"][sec_idx]["title"])
            new_t, ok = QInputDialog.getText(self, "HMS-ENOTE", tr("Tên mục:", "Section name:", "섹션 이름:", lang=self._lang), text=cur_t)
            if ok and new_t.strip():
                self._push_nb_undo()
                self._nb["sections"][sec_idx]["title"] = new_t.strip()
                self._refresh_nav()
                self._on_mutated()
        elif chosen == act_color:
            c = QColorDialog.getColor(QColor(str(self._nb["sections"][sec_idx].get("color") or "#4D7C0F")), self)
            if c.isValid():
                self._push_nb_undo()
                self._nb["sections"][sec_idx]["color"] = c.name()
                self._refresh_section_tabs()
                self._on_mutated()
        elif chosen == act_left:
            self.move_section(sec_idx, -1)
        elif chosen == act_right:
            self.move_section(sec_idx, 1)
        elif chosen == act_exp_sec:
            sec_t = str(self._nb["sections"][sec_idx].get("title") or "Section")
            p, _ = QFileDialog.getSaveFileName(
                self,
                tr("Xuất toàn bộ Mục ra Word (.docx)", "Export Section to Word (.docx)", "섹션 Word(.docx) 내보내기", lang=self._lang),
                f"{sec_t}.docx",
                "Word Document (*.docx)",
            )
            cnt = self._write_export(p, lambda out: self.export_section_docx(out, sec_idx=sec_idx))
            if cnt is not None:
                self.status_left.setText(
                    tr(f"Đã xuất mục ({cnt} trang) ra {Path(p).name}", f"Exported section ({cnt} pages) to {Path(p).name}", f"섹션({cnt}페이지) 내보냄: {Path(p).name}", lang=self._lang)
                )
        elif chosen == act_pw_set:
            if locked:
                pw, ok = QInputDialog.getText(self, "HMS-ENOTE", tr("Nhập mật khẩu mở khóa mục:", "Enter section password:", "섹션 암호 입력:", lang=self._lang), QLineEdit.EchoMode.Password)
                if ok and not self.unlock_section(pw, sec_idx=sec_idx):
                    QMessageBox.warning(self, "HMS-ENOTE", tr("Sai mật khẩu!", "Incorrect password!", "암호가 일치하지 않습니다!", lang=self._lang))
            elif is_open:
                self.lock_open_section(sec_idx)
            elif pw := self._ask_new_password():
                self.set_section_password(pw, sec_idx=sec_idx)
        elif act_pw_rm is not None and chosen == act_pw_rm:
            pw, ok = QInputDialog.getText(self, "HMS-ENOTE", tr("Nhập mật khẩu hiện tại để gỡ:", "Enter current password to remove:", "현재 암호 입력:", lang=self._lang), QLineEdit.EchoMode.Password)
            if ok and not self.remove_section_password(pw, sec_idx=sec_idx):
                QMessageBox.warning(self, "HMS-ENOTE", tr("Sai mật khẩu!", "Incorrect password!", "암호가 일치하지 않습니다!", lang=self._lang))
        elif chosen == act_del and len(self._nb["sections"]) > 1:
            self._push_nb_undo()
            self._nb["sections"].pop(sec_idx)
            self._sec_idx = max(0, min(self._sec_idx, len(self._nb["sections"]) - 1))
            self._page_idx = 0
            self._refresh_nav()
            self._on_mutated()

    def _ask_new_password(self) -> str:
        """Ask twice, after saying what a forgotten password means. "" when the user gave up."""
        l = self._lang
        answer = QMessageBox.warning(
            self,
            "HMS-ENOTE",
            tr(
                "Nội dung của Mục sẽ được mã hóa bằng mật khẩu.\n\nNẾU QUÊN MẬT KHẨU, KHÔNG AI CÓ THỂ LẤY LẠI NỘI DUNG, kể cả HMS. "
                "Hãy ghi lại mật khẩu ở nơi an toàn.\n\nCác bản sao lưu cũ của tệp vẫn chứa nội dung chưa được bảo vệ.",
                "The content of the section will be encrypted with the password.\n\nIF YOU FORGET THE PASSWORD, NOBODY CAN RECOVER THE CONTENT, not even HMS. "
                "Write the password down in a safe place.\n\nOlder copies of the file still hold the content unprotected.",
                "섹션 내용이 암호로 암호화됩니다.\n\n암호를 잊으면 HMS를 포함해 아무도 내용을 복구할 수 없습니다. "
                "암호를 안전한 곳에 적어 두세요.\n\n파일의 이전 사본에는 보호되지 않은 내용이 남아 있습니다.",
                lang=l,
            ),
            QMessageBox.StandardButton.Ok | QMessageBox.StandardButton.Cancel,
            QMessageBox.StandardButton.Cancel,
        )
        if answer != QMessageBox.StandardButton.Ok:
            return ""
        first, ok = QInputDialog.getText(self, "HMS-ENOTE", tr("Đặt mật khẩu cho mục này:", "Set password for this section:", "섹션 암호 설정:", lang=l), QLineEdit.EchoMode.Password)
        if not ok or not first:
            return ""
        again, ok = QInputDialog.getText(self, "HMS-ENOTE", tr("Nhập lại mật khẩu:", "Enter the password again:", "암호를 다시 입력하세요:", lang=l), QLineEdit.EchoMode.Password)
        if not ok:
            return ""
        if again != first:
            QMessageBox.warning(
                self,
                "HMS-ENOTE",
                tr(
                    "Hai lần nhập không giống nhau. Mục CHƯA được đặt mật khẩu.",
                    "The two entries differ. The section is NOT protected yet.",
                    "두 입력이 서로 다릅니다. 섹션이 아직 보호되지 않았습니다.",
                    lang=l,
                ),
            )
            return ""
        return first

    def _write_export(self, path: str, write: Callable[[Path], Any]) -> Any:
        """Write a file the user chose; the result of ``write``, or None after telling why it failed."""
        if not path:
            return None
        self.canvas.take_open_cell()
        try:
            done = write(Path(path))
        except Exception as exc:
            self._report_file_error(tr("CHƯA XUẤT ĐƯỢC tệp", "The file was NOT EXPORTED", "파일을 내보내지 못했습니다", lang=self._lang), Path(path), exc)
            return None
        return True if done is None else done

    def _refresh_nav(self) -> None:
        self._suppress = True
        try:
            self.sec_list.clear()
            for si, s in enumerate(self._nb["sections"]):
                slock = "🔒 " if self.is_section_locked(si) else ""
                self.sec_list.addItem(f"{slock}{s['title']}")
            self.sec_list.setCurrentRow(self._sec_idx)
            self._refresh_section_tabs()

            sec = self._cur_section()
            sec_locked = self.is_section_locked(self._sec_idx)
            self.page_list.clear()
            pages_list = sec["pages"]
            cur_parent_id = ""
            selected_row = 0
            for pi, p in enumerate(pages_list):
                lvl = int(p.get("level", 0) or 0)
                pid = str(p.get("id") or f"p{pi}")
                if lvl == 0:
                    cur_parent_id = pid
                    # Count immediate subpages under this parent
                    sub_cnt = 0
                    j = pi + 1
                    while j < len(pages_list) and int(pages_list[j].get("level", 0) or 0) > 0:
                        sub_cnt += 1
                        j += 1
                    col_tag = ""
                    if sub_cnt > 0:
                        col_tag = f"▸({sub_cnt}) " if pid in self._collapsed_parents else "▾ "
                    pin_tag = "📌 " if bool(p.get("pinned", False)) else ""
                    lock_tag = "🔒 " if bool(p.get("locked", False)) else ""
                    it = QListWidgetItem(f"{col_tag}{pin_tag}{lock_tag}{p['title']}")
                    it.setData(Qt.ItemDataRole.UserRole, pi)
                    self.page_list.addItem(it)
                    if pi == self._page_idx:
                        selected_row = self.page_list.count() - 1
                else:
                    if cur_parent_id and cur_parent_id in self._collapsed_parents:
                        continue
                    pin_tag = "📌 " if bool(p.get("pinned", False)) else ""
                    lock_tag = "🔒 " if bool(p.get("locked", False)) else ""
                    it = QListWidgetItem(f"{pin_tag}{lock_tag}    ↳ {p['title']}")
                    it.setData(Qt.ItemDataRole.UserRole, pi)
                    self.page_list.addItem(it)
                    if pi == self._page_idx:
                        selected_row = self.page_list.count() - 1
            if self.page_list.count() > 0:
                self.page_list.setCurrentRow(selected_row)

            pg = self._cur_page()
            if sec_locked:
                self.page_title_in.setText(pg["title"])
                self.page_title_in.setReadOnly(True)
                if hasattr(self, "page_created_lbl"):
                    self.page_created_lbl.setText(tr("Nhấp chuột phải vào tab Mục để nhập mật khẩu mở khóa.", "Right-click the Section tab to enter password and unlock.", "섹션 탭을 마우스 오른쪽 버튼으로 클릭하여 잠금을 해제하세요.", lang=self._lang))
                self.canvas.read_only = True
                self.canvas.set_page({"id": "_locked", "title": "", "blocks": [], "ink_strokes": []}, {})
            else:
                eff_ro = self._read_only or bool(pg.get("locked", False))
                self.page_title_in.setText(str(pg["title"]))
                self.page_title_in.setReadOnly(eff_ro)
                if hasattr(self, "page_created_lbl"):
                    ts = str(pg.get("created_at") or _dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
                    pg.setdefault("created_at", ts)
                    v_cnt = len(pg.get("versions") or [])
                    v_hint = f"  •  v{v_cnt}" if v_cnt > 0 else ""
                    lock_hint = tr("  •  🔒 Trang đang khóa (Chỉ đọc)", "  •  🔒 Page locked (Read-only)", "  •  🔒 잠긴 페이지 (읽기 전용)", lang=self._lang) if bool(pg.get("locked", False)) else ""
                    self.page_created_lbl.setText(f"{ts}{v_hint}{lock_hint}")
                self.canvas.read_only = eff_ro
                self.canvas.set_page(pg, self._nb.get("media") or {})
            if hasattr(self, "tags_pane") and self.tags_pane.isVisible():
                self._refresh_tag_summary()
            self._update_status_metrics()
        finally:
            self._suppress = False

    def _update_status_metrics(self) -> None:
        sec = self._cur_section()
        pg = self._cur_page()
        self.status_metrics.setText(
            tr(
                f"{sec['title']}  |  {len(pg.get('blocks') or [])} khối  |  {len(pg.get('ink_strokes') or [])} nét mực",
                f"{sec['title']}  |  {len(pg.get('blocks') or [])} blocks  |  {len(pg.get('ink_strokes') or [])} ink strokes",
                f"{sec['title']}  |  블록 {len(pg.get('blocks') or [])}개  |  잉크 {len(pg.get('ink_strokes') or [])}획",
                lang=self._lang,
            )
        )

    def _on_sec_selected(self, row: int) -> None:
        if self._suppress or row < 0:
            return
        self._sec_idx = row
        self._page_idx = 0
        self._refresh_nav()
        self._hist_pos = (self._sec_idx, self._page_idx)

    def _on_page_selected(self, row: int) -> None:
        if self._suppress or row < 0:
            return
        it = self.page_list.item(row)
        real_idx = it.data(Qt.ItemDataRole.UserRole) if it is not None else None
        self._page_idx = int(real_idx) if isinstance(real_idx, int) else row
        self._refresh_nav()
        self._hist_pos = (self._sec_idx, self._page_idx)

    def _on_page_title_changed(self, text: str) -> None:
        if self._suppress or self._read_only or self.is_current_page_locked() or self.is_section_locked(self._sec_idx):
            return
        self._cur_page()["title"] = text
        item = self.page_list.currentItem()
        if item:
            pin_tag = "📌 " if bool(self._cur_page().get("pinned", False)) else ""
            lock_tag = "🔒 " if bool(self._cur_page().get("locked", False)) else ""
            pref = "    ↳ " if self._cur_page().get("level", 0) > 0 else ""
            item.setText(f"{pin_tag}{lock_tag}{pref}{text}")
        self._on_mutated(typing=(self._cur_page().get("id"), "page title"))

    def _refresh_tag_summary(self) -> list[dict[str, Any]]:
        self.tags_list.clear()
        found: list[dict[str, Any]] = []
        todo_total = 0
        todo_done = 0
        only_unchecked = bool(hasattr(self, "tags_unchecked_chk") and self.tags_unchecked_chk.isChecked())
        tag_filter = str(self.tags_filter_cb.currentData() or "") if hasattr(self, "tags_filter_cb") else ""
        icon_map = {"todo": "☐", "todo_done": "☑", "important": "★", "question": "?", "star": "★"}
        for si, sec in enumerate(self._nb.get("sections") or []):
            for pi, pg in enumerate(sec.get("pages") or []):
                for blk in pg.get("blocks") or []:
                    tag = str(blk.get("tag") or "")
                    if not tag:
                        continue
                    if tag in ("todo", "todo_done"):
                        todo_total += 1
                        if tag == "todo_done":
                            todo_done += 1
                    if only_unchecked and tag != "todo":
                        continue
                    if tag_filter and tag != tag_filter:
                        continue
                    glyph = icon_map.get(tag, "•")
                    label = str(blk.get("title") or blk.get("body") or "(Trống)").splitlines()[0][:40]
                    entry = {"sec_idx": si, "page_idx": pi, "tag": tag, "label": label}
                    found.append(entry)
                    it = QListWidgetItem(f"{glyph} {label}\n   {sec['title']} / {pg['title']}")
                    it.setData(Qt.ItemDataRole.UserRole, (si, pi))
                    self.tags_list.addItem(it)
        if hasattr(self, "_tags_hdr"):
            prog = f" (☑ {todo_done}/{todo_total})" if todo_total > 0 else ""
            self._tags_hdr.setText(
                tr(f"<b>Tổng hợp Thẻ{prog}</b>", f"<b>Tag Summary{prog}</b>", f"<b>태그 요약{prog}</b>", lang=self._lang)
            )
        return found

    def _on_tag_summary_clicked(self, item: QListWidgetItem) -> None:
        loc = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(loc, tuple) and len(loc) == 2:
            self._sec_idx, self._page_idx = int(loc[0]), int(loc[1])
            self._refresh_nav()

    def export_page_html(self, dest: Path) -> None:
        pg = self._cur_page()
        pg_bg = str(pg.get("bg_color") or "#FFFFFF").strip() or "#FFFFFF"
        pg_rl = str(pg.get("rule_lines") or "").strip().lower()
        bg_css = f"background-color:{html.escape(pg_bg)};"
        if pg_rl in ("ruled", "narrow", "college", "wide"):
            stp = 20 if pg_rl == "narrow" else (36 if pg_rl == "wide" else 28)
            bg_css += f"background-image:repeating-linear-gradient(transparent,transparent {stp-1}px,#D9F99D {stp}px);"
        elif pg_rl in ("grid", "grid_sm", "grid_lg"):
            stp = 20 if pg_rl == "grid_sm" else 28
            bg_css += f"background-image:linear-gradient(#D9F99D 1px,transparent 1px),linear-gradient(90deg,#D9F99D 1px,transparent 1px);background-size:{stp}px {stp}px;"
        parts = [
            "<!DOCTYPE html><html lang='vi'><head><meta charset='utf-8'>",
            f"<title>{html.escape(str(pg.get('title') or 'HMS-ENOTE'))}</title>",
            f"<style>body{{font-family:Segoe UI,Arial,sans-serif;max-width:860px;margin:24px auto;padding:18px;color:#1F1F1F;{bg_css}}}h1{{color:#4D7C0F;border-bottom:2px solid #4D7C0F;padding-bottom:6px}}.meta{{color:#605E5C;font-size:12px;margin-bottom:18px}}.blk{{background:#F7FEE7;border:1px solid #BEF264;border-radius:6px;padding:12px 14px;margin-bottom:12px}}.tag{{color:#4D7C0F;font-weight:700;font-size:12px}}</style></head><body>",
            f"<h1>{html.escape(str(pg.get('title') or ''))}</h1>",
            f"<div class='meta'>{html.escape(str(pg.get('created_at') or ''))}</div>",
        ]
        for blk in pg.get("blocks") or []:
            tag = str(blk.get("tag") or "")
            tag_html = f"<div class='tag'>[{html.escape(tag.upper())}]</div>" if tag else ""
            t_html = f"<h3>{html.escape(str(blk.get('title') or ''))}</h3>" if blk.get("title") else ""
            trows = blk.get("table_rows") or []
            if trows:
                rows_html = "".join(
                    "<tr>" + "".join(f"<{'th' if ri == 0 else 'td'} style='border:1px solid #BEF264;padding:4px 8px'>{html.escape(str(c))}</{'th' if ri == 0 else 'td'}>" for c in row) + "</tr>"
                    for ri, row in enumerate(trows)
                )
                b_html = f"<table style='border-collapse:collapse;width:100%'>{rows_html}</table>"
            else:
                b_html = "<br>".join(html.escape(ln) for ln in str(blk.get("body") or "").splitlines())
            parts.append(f"<div class='blk'>{tag_html}{t_html}<div>{b_html}</div>{self._attached_html(blk)}</div>")
        parts.append(self._drawing_html(pg))
        parts.append("</body></html>")
        write_text_file(dest, "\n".join(parts))

    def _attached_html(self, blk: dict[str, Any]) -> str:
        """Picture, link and names of the files of a note, for a page that stands alone."""
        out = ""
        name = str(blk.get("image_name") or "")
        data = (self._nb.get("media") or {}).get(name)
        if data:
            kind = "jpeg" if name.lower().endswith((".jpg", ".jpeg")) else (Path(name).suffix.lstrip(".").lower() or "png")
            out += f"<p><img alt='{html.escape(name)}' style='max-width:100%' src='data:image/{html.escape(kind)};base64,{data}'></p>"
        url = str(blk.get("link_url") or "").strip()
        if url and not url.startswith("hms-note://"):
            out += f"<p><a href='{html.escape(url)}'>{html.escape(url)}</a></p>"
        for key, glyph in (("attachment_name", "📎"), ("audio_name", "🎙️")):
            if blk.get(key):
                out += f"<p>{glyph} {html.escape(str(blk[key]))}</p>"
        return out

    @staticmethod
    def _drawing_png(pg: dict[str, Any]) -> tuple[bytes, int, int]:
        """Ink and shapes of a page as a picture (bytes, width, height); no bytes when there are none."""
        pts = [QPointF(float(x), float(y)) for st in pg.get("ink_strokes") or [] for x, y in st.get("points") or []]
        pts += [QPointF(float(sh.get(f"x{n}", 0.0)), float(sh.get(f"y{n}", 0.0))) for sh in pg.get("shapes") or [] for n in (1, 2)]
        if not pts:
            return b"", 0, 0
        left, top = min(p.x() for p in pts) - 16, min(p.y() for p in pts) - 16
        w = max(1, min(8000, int(max(p.x() for p in pts) + 16 - left)))
        h = max(1, min(8000, int(max(p.y() for p in pts) + 16 - top)))
        zoom = 2 if max(w, h) <= 4000 else 1
        im = QImage(w * zoom, h * zoom, QImage.Format.Format_ARGB32_Premultiplied)
        im.fill(QColor("#FFFFFF"))
        p = QPainter(im)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.scale(zoom, zoom)
        p.translate(-left, -top)
        _InkOverlayCanvas.paint_drawing(p, pg)
        p.end()
        raw = QByteArray()
        buf = QBuffer(raw)
        buf.open(QIODevice.OpenModeFlag.WriteOnly)
        im.save(buf, "PNG")
        return bytes(raw.data()), w, h

    def _drawing_html(self, pg: dict[str, Any]) -> str:
        png, w, _h = self._drawing_png(pg)
        if not png:
            return ""
        return f"<p><img alt='' style='max-width:100%' width='{w}' src='data:image/png;base64,{base64.b64encode(png).decode('ascii')}'></p>"

    # ── Undo: every change reports to _on_mutated, which keeps the state before and after it ──

    def _reset_history(self) -> None:
        """Another notebook, or a section was locked or opened: older states must not come back."""
        self._nb_undo_stack.clear()
        self._nb_redo_stack.clear()
        self._ink_redo_stack.clear()
        self._typing = None
        self._hist_base = state.snapshot(self._nb)
        self._hist_pos = (self._sec_idx, self._page_idx)

    def _push_nb_undo(self) -> None:
        """Remember the state before a change; the change becomes one step of undo in `_on_mutated`."""
        if self._read_only:
            return
        self._hist_base = state.snapshot(self._nb, self._hist_base)
        self._hist_pos = (self._sec_idx, self._page_idx)
        self._typing = None

    def _record_change(self, typing: tuple[Any, ...] | None) -> None:
        before = self._hist_base
        now = self._typed_state(before) if typing else state.snapshot(self._nb, before)
        if now is before:
            return
        now = self._stamp_page(before, now)
        going_on = typing is not None and typing == self._typing and time.monotonic() - self._typed_at < 5.0
        if going_on and self._nb_undo_stack and self._nb_undo_stack[-1][1] is before:
            self._nb_undo_stack[-1][1] = now  # typing goes on in the same field
        else:
            self._nb_undo_stack.append([before, now, self._hist_pos, (self._sec_idx, self._page_idx)])
            del self._nb_undo_stack[:-100]
        self._nb_redo_stack.clear()
        self._typing, self._typed_at = typing, time.monotonic()
        self._hist_base = now
        self._hist_pos = (self._sec_idx, self._page_idx)

    def _stamp_page(self, before: dict[str, Any], now: dict[str, Any]) -> dict[str, Any]:
        """Write down when the open page changed, for the list of recent edits."""
        try:
            page = now["sections"][self._sec_idx]["pages"][self._page_idx]
            old = before["sections"][self._sec_idx]["pages"]
        except (KeyError, IndexError):
            return now
        minute = _dt.datetime.now().strftime("%Y-%m-%dT%H:%M")
        if self.is_section_locked() or any(page is p for p in old) or str(page.get("modified_at") or "").startswith(minute):
            return now
        given = page.get("modified_at")
        if given and self._page_idx < len(old) and given != old[self._page_idx].get("modified_at"):
            return now  # the change itself set the time
        self._cur_page()["modified_at"] = minute
        return self._typed_state(now)

    def _typed_state(self, before: dict[str, Any]) -> dict[str, Any]:
        """Like a snapshot, but looks only at the page being typed in: this runs for every key."""
        try:
            si, pi = self._sec_idx, self._page_idx
            sections = list(before["sections"])
            pages = list(sections[si]["pages"])
            page = state.snapshot(self._cur_page(), pages[pi])
            if page is pages[pi]:
                return before
            pages[pi] = page
            sections[si] = {**sections[si], "pages": pages}
            return {**before, "sections": sections}
        except (KeyError, IndexError):
            return state.snapshot(self._nb, before)

    def _step_back(self, taken: list[list[Any]], given: list[list[Any]], *, undo: bool) -> bool:
        if self._read_only:
            return False
        self.canvas.take_open_cell()
        now = state.snapshot(self._nb, self._hist_base)
        while taken:
            step = taken.pop()
            target = state.snapshot(step[0] if undo else step[1], now)
            if target is now:
                continue  # already taken back inside the text field
            self._nb = copy.deepcopy(target)
            given.append(step)
            self._sec_idx, self._page_idx = step[2] if undo else step[3]
            self._sec_idx = max(0, min(self._sec_idx, len(self._nb.get("sections") or []) - 1))
            self._page_idx = max(0, min(self._page_idx, len(self._cur_section().get("pages") or []) - 1))
            self._refresh_nav()
            self._hist_base = state.snapshot(self._nb, now)
            self._hist_pos = (self._sec_idx, self._page_idx)
            self._typing = None
            self._after_change()
            return True
        return False

    def undo_notebook(self) -> bool:
        """Undo the last change of the notebook, whatever it was."""
        return self._step_back(self._nb_undo_stack, self._nb_redo_stack, undo=True)

    def redo_notebook(self) -> bool:
        """Redo the last undone change."""
        return self._step_back(self._nb_redo_stack, self._nb_undo_stack, undo=False)

    def is_current_page_locked(self) -> bool:
        return self.is_section_locked() or bool(self._cur_page().get("locked", False))

    def toggle_lock_page(self, page_idx: int | None = None) -> bool:
        """Lock or unlock a page read-only to prevent accidental edits (persisted in .hnote)."""
        if self._read_only:
            return False
        pages = self._cur_section().get("pages") or []
        idx = self._page_idx if page_idx is None else int(page_idx)
        if not (0 <= idx < len(pages)):
            return False
        self._push_nb_undo()
        target = pages[idx]
        nxt = not bool(target.get("locked", False))
        target["locked"] = nxt
        self._refresh_nav()
        self._on_mutated()
        self.status_left.setText(
            tr(
                "Đã khóa trang (Chỉ đọc 🔒)" if nxt else "Đã mở khóa trang",
                "Page locked (Read-only 🔒)" if nxt else "Page unlocked",
                "페이지 잠김 (읽기 전용 🔒)" if nxt else "페이지 잠금 해제됨",
                lang=self._lang,
            )
        )
        return nxt

    def toggle_pin_page(self, page_idx: int | None = None) -> bool:
        """Pin or unpin a page in the current section and float pinned pages to the top."""
        if self._read_only:
            return False
        pages = self._cur_section().get("pages") or []
        idx = self._page_idx if page_idx is None else int(page_idx)
        if not (0 <= idx < len(pages)):
            return False
        self._push_nb_undo()
        target = pages[idx]
        nxt = not bool(target.get("pinned", False))
        target["pinned"] = nxt
        groups = self._page_groups(pages)
        for group in groups:  # a pinned subpage goes to the top of its page
            group[1:] = sorted(group[1:], key=lambda p: not p.get("pinned"))
        groups.sort(key=lambda g: not g[0].get("pinned"))
        pages[:] = [p for g in groups for p in g]
        self._page_idx = pages.index(target)
        self._refresh_nav()
        self._on_mutated()
        return nxt

    @staticmethod
    def _page_groups(pages: list[dict[str, Any]]) -> list[list[dict[str, Any]]]:
        """Every page together with the subpages that follow it."""
        groups: list[list[dict[str, Any]]] = []
        for pg in pages:
            if groups and int(pg.get("level", 0) or 0) > 0:
                groups[-1].append(pg)
            else:
                groups.append([pg])
        return groups

    def sort_section_pages(self, by: str = "title") -> None:
        """Sort pages in current section by title or created_at while keeping pinned pages on top."""
        if self._read_only:
            return
        pages = self._cur_section().get("pages") or []
        if len(pages) <= 1:
            return
        self._push_nb_undo()
        active_pg = pages[self._page_idx] if 0 <= self._page_idx < len(pages) else pages[0]
        groups = self._page_groups(pages)
        if by == "created":
            groups.sort(key=lambda g: str(g[0].get("created_at") or ""), reverse=True)
        else:
            groups.sort(key=lambda g: str(g[0].get("title") or "").casefold())
        groups.sort(key=lambda g: not g[0].get("pinned"))
        pages[:] = [p for g in groups for p in g]
        if active_pg in pages:
            self._page_idx = pages.index(active_pg)
        self._refresh_nav()
        self._on_mutated()

    def export_notebook_html(self, dest: Path) -> int:
        """Export the entire multi-section notebook to a single standalone HTML file with TOC."""
        nb_title = str(self._nb.get("title") or "Sổ tay HMS-ENOTE")
        toc_items: list[str] = []
        body_sections: list[str] = []
        total_pages = 0
        for si, sec in enumerate(self._nb.get("sections") or [], start=1):
            sec_title = str(sec.get("title") or f"Section {si}")
            sec_col = str(sec.get("color") or "#4D7C0F")
            toc_items.append(f"<li><strong style='color:{html.escape(sec_col)}'>{html.escape(sec_title)}</strong><ul>")
            body_sections.append(f"<section class='sec'><h2 style='color:{html.escape(sec_col)};border-bottom:2px solid {html.escape(sec_col)}'>{html.escape(sec_title)}</h2>")
            for pi, pg in enumerate(sec.get("pages") or [], start=1):
                total_pages += 1
                anchor = f"s{si}_p{pi}"
                pin_lbl = "📌 " if pg.get("pinned") else ""
                pg_title = str(pg.get("title") or f"Page {pi}")
                toc_items.append(f"<li><a href='#{anchor}'>{pin_lbl}{html.escape(pg_title)}</a></li>")
                body_sections.append(f"<article id='{anchor}' class='page'><h3>{pin_lbl}{html.escape(pg_title)}</h3><div class='meta'>{html.escape(str(pg.get('created_at') or ''))}</div>")
                for blk in pg.get("blocks") or []:
                    bg = str(blk.get("bg_color") or "").strip() or "#FAF5FF"
                    tag = str(blk.get("tag") or "")
                    tag_html = f"<div class='tag'>[{html.escape(tag.upper())}]</div>" if tag else ""
                    t_html = f"<h4>{html.escape(str(blk.get('title') or ''))}</h4>" if blk.get("title") else ""
                    trows = blk.get("table_rows") or []
                    if trows:
                        rows_html = "".join(
                            "<tr>" + "".join(f"<{'th' if ri == 0 else 'td'}>{html.escape(str(c))}</{'th' if ri == 0 else 'td'}>" for c in row) + "</tr>"
                            for ri, row in enumerate(trows)
                        )
                        b_html = f"<table>{rows_html}</table>"
                    else:
                        b_html = "<br>".join(html.escape(ln) for ln in str(blk.get("body") or "").splitlines())
                    body_sections.append(f"<div class='blk' style='background:{html.escape(bg)}'>{tag_html}{t_html}<div>{b_html}</div>{self._attached_html(blk)}</div>")
                body_sections.append(self._drawing_html(pg))
                body_sections.append("</article>")
            toc_items.append("</ul></li>")
            body_sections.append("</section>")
        doc_html = "\n".join([
            "<!DOCTYPE html><html lang='vi'><head><meta charset='utf-8'>",
            f"<title>{html.escape(nb_title)}</title>",
            "<style>body{font-family:Segoe UI,Arial,sans-serif;max-width:920px;margin:24px auto;color:#1F1F1F;line-height:1.5}h1{color:#4D7C0F}nav.toc{background:#F8FAFC;border:1px solid #E2E8F0;border-radius:8px;padding:12px 18px;margin-bottom:22px}.page{margin:18px 0 26px}.meta{color:#605E5C;font-size:12px;margin-bottom:10px}.blk{border:1px solid #BEF264;border-radius:6px;padding:10px 14px;margin-bottom:10px}.tag{color:#4D7C0F;font-weight:700;font-size:11px}table{border-collapse:collapse;width:100%;margin-top:6px}th,td{border:1px solid #BEF264;padding:4px 8px;text-align:left}</style></head><body>",
            f"<h1>{html.escape(nb_title)}</h1>",
            f"<nav class='toc'><strong>Mục lục Sổ tay ({total_pages} trang)</strong><ul>{''.join(toc_items)}</ul></nav>",
            "".join(body_sections),
            "</body></html>",
        ])
        dest.parent.mkdir(parents=True, exist_ok=True)
        write_text_file(dest, doc_html)
        return total_pages

    def _on_mutated(self, *, typing: tuple[Any, ...] | None = None) -> None:
        self._record_change(typing)
        self._after_change()

    def _after_change(self) -> None:
        self.set_dirty(True)
        self._update_status_metrics()
        if hasattr(self, "tags_pane") and self.tags_pane.isVisible():
            self._refresh_tag_summary()

    def _on_search(self, query: str) -> None:
        q = query.strip()
        if not q:
            if hasattr(self, "search_results_list"):
                self.search_results_list.clear()
                self.search_results_list.setVisible(False)
            self.status_left.setText(tr("Sẵn sàng", "Ready", "준비", lang=self._lang))
            return
        hits = json.loads(hms_office_core.onote_search_json(json.dumps({**self._nb, "media": {}}), q))
        self.status_left.setText(
            tr(
                f"Tìm thấy {len(hits)} trang khớp '{q}'",
                f"Found {len(hits)} page(s) matching '{q}'",
                f"'{q}' 일치 페이지 {len(hits)}개 찾음",
                lang=self._lang,
            )
        )
        if hasattr(self, "search_results_list"):
            self.search_results_list.clear()
            first_loc: tuple[int, int] | None = None
            for h in hits:
                for si, sec in enumerate(self._nb["sections"]):
                    if sec["id"] == h["section_id"]:
                        for pi, pg in enumerate(sec["pages"]):
                            if pg["id"] == h["page_id"]:
                                if first_loc is None:
                                    first_loc = (si, pi)
                                snip = str(h.get("snippet") or "").strip()[:36]
                                lbl = f"🔍 {pg['title']} ({sec['title']})"
                                if snip:
                                    lbl += f"\n   {snip}"
                                it = QListWidgetItem(lbl)
                                it.setData(Qt.ItemDataRole.UserRole, (si, pi))
                                self.search_results_list.addItem(it)
                                break
                        break
            self.search_results_list.setVisible(True)
            if first_loc is not None:
                self._sec_idx, self._page_idx = first_loc
                self._refresh_nav()

    def _on_search_result_clicked(self, item: QListWidgetItem) -> None:
        loc = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(loc, tuple) and len(loc) == 2:
            self._sec_idx, self._page_idx = int(loc[0]), int(loc[1])
            self._refresh_nav()

    def import_markdown_page(self, path: Path) -> dict[str, Any]:
        """Parse a Markdown (.md) file into a structured HMS-ENOTE page with To-Do & Table blocks."""
        raw = path.read_text(encoding="utf-8-sig", errors="replace")
        lines = raw.splitlines()
        page_title = path.stem
        blocks: list[dict[str, Any]] = []
        y_cur = 28.0
        cur_title = ""
        cur_body: list[str] = []

        def _flush_text() -> None:
            nonlocal y_cur, cur_title, cur_body
            body_txt = "\n".join(cur_body).strip()
            if cur_title or body_txt:
                blocks.append({
                    "id": uuid.uuid4().hex[:6],
                    "x": 36.0,
                    "y": y_cur,
                    "w": 420.0,
                    "title": cur_title or tr("Nội dung ghi chú", "Note Block", "메모 블록", lang=self._lang),
                    "body": body_txt,
                    "tag": "",
                })
                y_cur += 178.0
            cur_title = ""
            cur_body = []

        i = 0
        while i < len(lines):
            ln = lines[i]
            s = ln.strip()
            if s.startswith("# ") and page_title == path.stem and not blocks and not cur_body:
                page_title = s[2:].strip() or path.stem
                i += 1
                continue
            if s.startswith("## "):
                _flush_text()
                cur_title = s[3:].strip()
                i += 1
                continue
            if s.startswith("- [ ] ") or s.startswith("- [x] ") or s.startswith("- [X] "):
                _flush_text()
                done = s[3].lower() == "x"
                todo_txt = s[6:].strip()
                blocks.append({
                    "id": uuid.uuid4().hex[:6],
                    "x": 36.0,
                    "y": y_cur,
                    "w": 380.0,
                    "title": todo_txt[:60] or tr("Việc cần làm", "To Do", "할 일", lang=self._lang),
                    "body": todo_txt,
                    "tag": "todo_done" if done else "todo",
                })
                y_cur += 178.0
                i += 1
                continue
            if s.startswith("|") and "|" in s[1:]:
                _flush_text()
                trows: list[list[str]] = []
                while i < len(lines) and lines[i].strip().startswith("|"):
                    row_s = lines[i].strip().strip("|")
                    cells = [c.strip() for c in row_s.split("|")]
                    if cells and not all(set(c) <= set("-: ") for c in cells):
                        trows.append(cells)
                    i += 1
                if trows:
                    blocks.append({
                        "id": uuid.uuid4().hex[:6],
                        "x": 36.0,
                        "y": y_cur,
                        "w": 440.0,
                        "title": cur_title or tr("Bảng nhập từ Markdown", "Markdown Table", "Markdown 표", lang=self._lang),
                        "body": "",
                        "tag": "",
                        "table_rows": trows,
                    })
                    cur_title = ""
                    y_cur += 218.0
                continue
            if s or cur_body:
                cur_body.append(ln)
            i += 1
        _flush_text()

        pg: dict[str, Any] = {
            "id": uuid.uuid4().hex[:6],
            "title": page_title,
            "created_at": _dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
            "level": 0,
            "blocks": blocks,
            "ink_strokes": [],
        }
        sec = self._cur_section()
        sec.setdefault("pages", []).append(pg)
        self._page_idx = len(sec["pages"]) - 1
        self._refresh_nav()
        self._on_mutated()
        return pg

    def _store_file(self, name: str, raw: bytes) -> str:
        """Keep a picture or file in the notebook, under another name when the name belongs to another one."""
        media = self._nb.setdefault("media", {})
        data = base64.b64encode(raw).decode("ascii")
        key = name if media.get(name) == data else state.free_name(name, media)
        media[key] = data
        return key

    def _add_note_block(self, tag: str = "") -> None:
        if self._read_only or self.is_current_page_locked():
            return
        self._push_nb_undo()
        pg = self._cur_page()
        n = len(pg.get("blocks") or [])
        pg.setdefault("blocks", []).append({
            "id": uuid.uuid4().hex[:6],
            "x": 40.0 + (n % 2) * 350.0,
            "y": 32.0 + (n // 2) * 185.0,
            "w": 320.0,
            "title": "Việc cần làm" if tag == "todo" else ("Lưu ý" if tag == "important" else "Ghi chú mới"),
            "body": "",
            "tag": tag,
        })
        self._refresh_nav()
        self._on_mutated()

    # What needs the pages of the section on the screen
    _PAGE_COMMANDS = ("note.add_", "note.del_", "note.page_template", "note.rule_", "note.paper_", "note.import_", "note.clear_",
                      "note.undo_", "note.redo_", "note.export_md", "note.export_html", "note.export_docx",
                      "note.duplicate_", "note.attach_", "note.page_versions", "note.pin_page", "note.lock_page")  # fmt: skip

    def _on_command(self, cmd_id: str) -> None:
        if self.is_section_locked() and cmd_id != "note.add_sec" and cmd_id.startswith(self._PAGE_COMMANDS):
            self._say_section_is_locked()
            return
        blocks_before = len(self.canvas._containers)
        self._run_command(cmd_id)
        if cmd_id.startswith("note.add_") and len(self.canvas._containers) > blocks_before:
            QGuiApplication.processEvents(QEventLoop.ProcessEventsFlag.ExcludeUserInputEvents)
            self._scroll.ensureWidgetVisible(self.canvas._containers[-1])

    def _say_section_is_locked(self) -> None:
        self.status_left.setText(
            tr("Mục đang khóa. Nhấp chuột phải vào tab Mục để mở khóa.", "The section is locked. Right-click its tab to unlock it.", "섹션이 잠겨 있습니다. 탭을 마우스 오른쪽 버튼으로 클릭하여 잠금을 해제하세요.", lang=self._lang)
        )

    def _ribbon_actions(self) -> dict[str, Callable[[], object]]:
        """Buttons that call one function each; the longer ones are in the command function below."""
        return {
            **self._extra_actions(),
            "note.duplicate_page": self.duplicate_page,
            "note.attach_file": self._attach_file_dialog,
            "note.page_versions": self._page_versions_dialog,
            "note.pin_page": self.toggle_pin_page,
            "note.lock_page": self.toggle_lock_page,
            "note.recycle_bin": self._recycle_bin_dialog,
        }

    def duplicate_page(self) -> None:
        """A copy of the open page, right under it."""
        if self._read_only:
            return
        pages = self._cur_section().get("pages") or []
        cloned = copy.deepcopy(self._cur_page())
        cloned["id"] = uuid.uuid4().hex[:6]
        cloned["pinned"] = False
        cloned["title"] = f"{cloned.get('title', 'Trang')} (2)"
        for b in cloned.get("blocks") or []:
            b["id"] = uuid.uuid4().hex[:6]
        self._push_nb_undo()
        pages.insert(self._page_idx + 1, cloned)
        self._page_idx += 1
        self._refresh_nav()
        self._on_mutated()

    def _attach_file_dialog(self) -> None:
        if self._read_only:
            return
        fp, _ = QFileDialog.getOpenFileName(self, tr("Chọn tệp đính kèm", "Attach File", "첨부 파일 선택", lang=self._lang))
        if fp:
            self.attach_file_to_page(Path(fp))

    def _run_command(self, cmd_id: str) -> None:
        if (action := self._ribbon_actions().get(cmd_id)) is not None:
            action()
            return
        if cmd_id == "note.save":
            self.save_document()
        elif cmd_id == "note.export_pdf":
            self.export_pdf_dialog()
        elif cmd_id == "note.add_sec" and not self._read_only:
            name, ok = QInputDialog.getText(
                self,
                tr("Thêm Mục mới", "New Section", "새 섹션 추가", lang=self._lang),
                tr("Tên mục:", "Section name:", "섹션 이름:", lang=self._lang),
            )
            if ok and name.strip():
                self._push_nb_undo()
                self._nb["sections"].append({"id": uuid.uuid4().hex[:6], "title": name.strip(), "color": "#4D7C0F", "pages": []})
                self._sec_idx = len(self._nb["sections"]) - 1
                self._page_idx = 0
                self._refresh_nav()
                self._on_mutated()
        elif cmd_id in ("note.add_page", "note.add_subpage") and not self._read_only:
            self._push_nb_undo()
            sec = self._cur_section()
            pages = sec["pages"]
            at = len(pages)
            if cmd_id == "note.add_subpage":  # below the page it was made for, after its other subpages
                at = min(self._page_idx + 1, at)
                while at < len(pages) and int(pages[at].get("level", 0) or 0) > 0:
                    at += 1
                parent = next((p for p in reversed(pages[:at]) if not int(p.get("level", 0) or 0)), {})
                self._collapsed_parents.discard(str(parent.get("id") or ""))
            pages.insert(at, {
                "id": uuid.uuid4().hex[:6],
                "title": (
                    tr("Trang con", "Subpage", "하위 페이지", lang=self._lang)
                    if cmd_id == "note.add_subpage"
                    else tr(f"Trang {len(sec['pages']) + 1}", f"Page {len(sec['pages']) + 1}", f"페이지 {len(sec['pages']) + 1}", lang=self._lang)
                ),
                "created_at": _dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
                "level": 1 if cmd_id == "note.add_subpage" else 0,
                "blocks": [],
                "ink_strokes": [],
            })
            self._page_idx = at
            self._refresh_nav()
            self._on_mutated()
        elif cmd_id == "note.del_page" and not self._read_only and not self.is_current_page_locked():
            self.delete_current_page()
        elif cmd_id == "note.add_block":
            self._add_note_block("")
        elif cmd_id == "note.add_todo":
            self._add_note_block("todo")
        elif cmd_id == "note.add_important":
            self._add_note_block("important")
        elif cmd_id == "note.add_image" and not self._read_only and not self.is_current_page_locked():
            p, _ = QFileDialog.getOpenFileName(
                self,
                tr("Chèn ảnh ghi chú", "Insert Note Image", "노트 이미지 삽입", lang=self._lang),
                "",
                tr("Ảnh (*.png *.jpg *.jpeg)", "Images (*.png *.jpg *.jpeg)", "이미지 (*.png *.jpg *.jpeg)", lang=self._lang),
            )
            if p:
                ip = Path(p)
                try:
                    raw = ip.read_bytes()
                    if QImage.fromData(raw).isNull():
                        raise ValueError("not a picture")
                except (OSError, ValueError) as exc:
                    self._report_file_error(tr("Không chèn được ảnh", "The picture cannot be inserted", "그림을 삽입할 수 없습니다", lang=self._lang), ip, exc)
                    return
                self._push_nb_undo()
                y_pos = max((c.y() + c.height() + 14.0 for c in self.canvas._containers), default=36.0)
                self._cur_page().setdefault("blocks", []).append({"id": uuid.uuid4().hex[:6], "x": 40.0, "y": y_pos, "w": 320.0, "title": ip.name, "body": "", "image_name": self._store_file(ip.name, raw)})
                self._refresh_nav()
                self._on_mutated()
        elif cmd_id == "note.add_date" and not self._read_only and not self.is_current_page_locked():
            self._push_nb_undo()
            now_s = _dt.datetime.now().strftime("%d/%m/%Y %H:%M")
            self._cur_page().setdefault("blocks", []).append({
                "id": uuid.uuid4().hex[:6],
                "x": 40.0,
                "y": 40.0,
                "w": 320.0,
                "title": tr("Ngày giờ ghi chú", "Timestamp", "날짜/시간", lang=self._lang),
                "body": now_s,
                "tag": "",
            })
            self._refresh_nav()
            self._on_mutated()
        elif cmd_id == "note.add_table" and not self._read_only and not self.is_current_page_locked():
            self._push_nb_undo()
            self._cur_page().setdefault("blocks", []).append({
                "id": uuid.uuid4().hex[:6],
                "x": 40.0,
                "y": 215.0,
                "w": 420.0,
                "title": tr("Bảng tóm tắt", "Quick Table", "요약 표", lang=self._lang),
                "body": "",
                "tag": "",
                "table_rows": [
                    [tr("Hạng mục", "Item", "항목", lang=self._lang), tr("Tiến độ", "Progress", "진행", lang=self._lang), tr("Ghi chú", "Notes", "비고", lang=self._lang)],
                    [tr("Công việc 1", "Task 1", "작업 1", lang=self._lang), "100%", tr("Hoàn tất", "Done", "완료", lang=self._lang)],
                    [tr("Công việc 2", "Task 2", "작업 2", lang=self._lang), "50%", tr("Đang làm", "In Progress", "진행 중", lang=self._lang)],
                ],
            })
            self._refresh_nav()
            self._on_mutated()
        elif cmd_id == "note.add_link" and not self._read_only and not self.is_current_page_locked():
            url, ok = QInputDialog.getText(
                self,
                tr("Chèn Liên kết (Ctrl+K)", "Insert Hyperlink (Ctrl+K)", "하이퍼링크 삽입 (Ctrl+K)", lang=self._lang),
                tr("Địa chỉ URL (https://...):", "URL address (https://...):", "URL 주소 (https://...):", lang=self._lang),
                text="https://",
            )
            if ok and url.strip():
                self.add_hyperlink_block(tr("Tài liệu liên kết", "Linked Resource", "연결된 리소스", lang=self._lang), url.strip())
        elif cmd_id == "note.page_template" and not self._read_only:
            opts = [
                tr("Biên bản họp", "Meeting Notes", "회의록", lang=self._lang),
                tr("Kế hoạch dự án", "Project Plan", "프로젝트 계획", lang=self._lang),
                tr("Ghi chú học tập", "Study Notes", "학습 노트", lang=self._lang),
            ]
            own = self.list_custom_page_templates()
            opts += [f"{i}. {t['name']}" for i, t in enumerate(own, 1)]
            choice, ok = QInputDialog.getItem(
                self,
                tr("Áp dụng Mẫu trang — HMS-ENOTE", "Apply Page Template — HMS-ENOTE", "페이지 서식 파일 적용 — HMS-ENOTE", lang=self._lang),
                tr("Chọn mẫu trang:", "Select template:", "서식 선택:", lang=self._lang),
                opts,
                0,
                False,
            )
            if ok and choice in opts:
                at = opts.index(choice)
                if at < 3:
                    self.apply_page_template(("meeting", "project", "study")[at])
                else:
                    self.apply_custom_page_template(own[at - 3]["id"])
        elif cmd_id == "note.pen_purple":
            self.canvas.pen_color = "#7719AA"
            self.canvas.pen_width = 2.6
            self.canvas.ink_mode = True
            self.canvas.eraser_mode = False
        elif cmd_id == "note.pen_blue":
            self.canvas.pen_color = "#0F6CBD"
            self.canvas.pen_width = 2.6
            self.canvas.ink_mode = True
            self.canvas.eraser_mode = False
        elif cmd_id == "note.pen_red":
            self.canvas.pen_color = "#DC2626"
            self.canvas.pen_width = 2.8
            self.canvas.ink_mode = True
            self.canvas.eraser_mode = False
        elif cmd_id == "note.pen_highlight":
            self.canvas.pen_color = "#FACC15"
            self.canvas.pen_width = 12.0
            self.canvas.ink_mode = True
            self.canvas.eraser_mode = False
        elif cmd_id == "note.pen_size":
            self._pen_size_idx = (self._pen_size_idx + 1) % len(self._pen_sizes)
            sz = self._pen_sizes[self._pen_size_idx]
            self.canvas.pen_width = sz
            self.canvas.ink_mode = True
            self.canvas.eraser_mode = False
            self.status_left.setText(
                tr(f"Cỡ nét bút: {sz:.1f} px", f"Pen width: {sz:.1f} px", f"펜 굵기: {sz:.1f} px", lang=self._lang)
            )
        elif cmd_id == "note.rule_lines":
            self.set_page_rule_lines("college")
        elif cmd_id == "note.rule_grid":
            self.set_page_rule_lines("grid_lg")
        elif cmd_id == "note.rule_plain":
            self.set_page_rule_lines("none")
        elif cmd_id == "note.paper_tint":
            cols = ("#FFFFFF", "#FEF9EE", "#FAF5FF", "#F0F9FF", "#ECFDF5")
            cur_c = str(self._cur_page().get("bg_color") or "#FFFFFF").upper()
            cur_i = cols.index(cur_c) if cur_c in cols else 0
            self.set_page_bg_color(cols[(cur_i + 1) % len(cols)])
        elif cmd_id == "note.page_stats":
            st = self.get_page_stats()
            QMessageBox.information(
                self,
                tr("Thống kê trang — HMS-ENOTE", "Page Statistics — HMS-ENOTE", "페이지 통계 — HMS-ENOTE", lang=self._lang),
                tr(
                    f"Số khối ghi chú: {st['blocks']}\nSố từ: {st['words']}\nSố bảng: {st['tables']}\nSố nét mực: {st['ink_strokes']}\nViệc cần làm (To-Do): {st['todo_done']}/{st['todo_total']}",
                    f"Note blocks: {st['blocks']}\nWords: {st['words']}\nTables: {st['tables']}\nInk strokes: {st['ink_strokes']}\nTo-Do completed: {st['todo_done']}/{st['todo_total']}",
                    f"메모 블록: {st['blocks']}\n단어 수: {st['words']}\n표: {st['tables']}\n잉크 획: {st['ink_strokes']}\n할 일 완료: {st['todo_done']}/{st['todo_total']}",
                    lang=self._lang,
                ),
            )
        elif cmd_id == "note.undo_ink" and not self._read_only:
            self.undo_last_ink_stroke()
        elif cmd_id == "note.redo_ink" and not self._read_only:
            self.redo_last_ink_stroke()
        elif cmd_id == "note.clear_ink" and not self._read_only and not self.is_current_page_locked():
            self._push_nb_undo()
            self._cur_page()["ink_strokes"] = []
            self._ink_redo_stack.clear()
            self._refresh_nav()
            self._on_mutated()
        elif cmd_id == "note.export_md":
            p, _ = QFileDialog.getSaveFileName(
                self,
                tr("Xuất Markdown", "Export Markdown", "Markdown 내보내기", lang=self._lang),
                f"{self._cur_page()['title']}.md",
                "Markdown (*.md)",
            )
            self._write_export(p, self._export_markdown)
        elif cmd_id == "note.import_md" and not self._read_only:
            p, _ = QFileDialog.getOpenFileName(
                self,
                tr("Nhập ghi chú từ Markdown (.md)", "Import Markdown (.md)", "Markdown 가져오기 (.md)", lang=self._lang),
                "",
                "Markdown (*.md *.txt)",
            )
            if p:
                try:
                    pg = self.import_markdown_page(Path(p))
                except OSError as exc:
                    self._report_file_error(tr("Không nhập được tệp", "The file cannot be imported", "파일을 가져올 수 없습니다", lang=self._lang), Path(p), exc)
                    return
                self.status_left.setText(
                    tr(f"Đã nhập trang '{pg['title']}' ({len(pg['blocks'])} khối)", f"Imported page '{pg['title']}' ({len(pg['blocks'])} blocks)", f"'{pg['title']}' 페이지 가져옴 ({len(pg['blocks'])}블록)", lang=self._lang)
                )
        elif cmd_id == "note.export_html":
            p, _ = QFileDialog.getSaveFileName(
                self,
                tr("Xuất HTML", "Export HTML", "HTML 내보내기", lang=self._lang),
                f"{self._cur_page()['title']}.html",
                "HTML (*.html)",
            )
            self._write_export(p, self.export_page_html)
        elif cmd_id == "note.export_notebook":
            p, _ = QFileDialog.getSaveFileName(
                self,
                tr("Xuất toàn bộ sổ tay ra HTML", "Export Full Notebook to HTML", "전체 전자 필기장 HTML 내보내기", lang=self._lang),
                f"{self._nb.get('title', 'HMS-ENOTE')}.html",
                "HTML (*.html)",
            )
            cnt = self._write_export(p, self.export_notebook_html)
            if cnt is not None:
                self.status_left.setText(
                    tr(f"Đã xuất toàn bộ sổ tay ({cnt} trang) ra {Path(p).name}", f"Exported full notebook ({cnt} pages) to {Path(p).name}", f"전체 필기장({cnt}페이지) 내보냄: {Path(p).name}", lang=self._lang)
                )
        elif cmd_id == "note.export_docx":
            p, _ = QFileDialog.getSaveFileName(
                self,
                tr("Xuất trang ghi chú ra Word (.docx)", "Export Page to Word (.docx)", "Word(.docx)로 페이지 내보내기", lang=self._lang),
                f"{self._cur_page()['title']}.docx",
                "Word Document (*.docx)",
            )
            if self._write_export(p, self.export_page_docx):
                self.status_left.setText(tr(f"Đã xuất Word: {Path(p).name}", f"Exported Word: {Path(p).name}", f"Word 내보냄: {Path(p).name}", lang=self._lang))
        elif cmd_id == "note.lan_share":
            if self._current_path is None:
                if not self.save_document_as():
                    return
            assert self._current_path is not None
            self._teardown_lan()
            self._attach_lan_session(self._current_path)

    def _export_markdown(self, dest: Path, page: dict[str, Any] | None = None) -> None:
        """A page as Markdown; its pictures go into a folder beside the file, where the text refers to them."""
        pg = copy.deepcopy(page if page is not None else self._cur_page())
        pictures: dict[str, bytes] = {}
        for blk in pg.get("blocks") or []:
            name = str(blk.get("image_name") or "")
            data = (self._nb.get("media") or {}).get(name)
            if data:
                file = re.sub(r'[<>:"/\\|?*\s()\[\]]+', "_", name)
                pictures[file] = base64.b64decode(data)
                blk["body"] = f"{blk.get('body') or ''}\n\n![{file}](<{dest.stem}_files/{file}>)".strip()
        md = hms_office_core.onote_page_markdown(json.dumps(pg, ensure_ascii=False))
        drawing = self._drawing_png(pg)[0]
        if drawing:
            pictures["drawing.png"] = drawing
            md += f"![drawing.png](<{dest.stem}_files/drawing.png>)\n"
        write_text_file(dest, md)
        if pictures:
            folder = dest.with_name(f"{dest.stem}_files")
            folder.mkdir(exist_ok=True)
            for file, raw in pictures.items():
                with atomic_path(folder / file) as tmp:
                    tmp.write_bytes(raw)

    def _on_toggled(self, cmd_id: str, checked: bool) -> None:
        if cmd_id == "note.ink_toggle":
            self.canvas.ink_mode = checked
            if checked:
                self.canvas.eraser_mode = False
        elif cmd_id == "note.eraser_toggle":
            self.canvas.eraser_mode = checked
            if checked:
                self.canvas.ink_mode = False
        elif cmd_id == "note.full_page":
            self._set_full_page_view(checked)
        elif cmd_id == "note.find_tags":
            self.tags_pane.setVisible(bool(checked))
            if checked:
                self._refresh_tag_summary()

    def _set_full_page_view(self, enabled: bool) -> None:
        self._full_page_mode = bool(enabled)
        self._nav_pane.setVisible(not self._full_page_mode)
        if self._full_page_mode != self.ribbon._collapsed:
            self.ribbon.toggle_collapsed()
        if btn := self.ribbon.button("note.full_page"):
            btn.blockSignals(True)
            btn.setChecked(self._full_page_mode)
            btn.blockSignals(False)

    def _toggle_full_page_view(self) -> None:
        self._set_full_page_view(not self._full_page_mode)

    def _on_escape_key(self) -> None:
        if self._full_page_mode:
            self._set_full_page_view(False)
            return
        super()._on_escape_key()

    def on_new_template(self, template_id: str) -> None:
        _ = template_id
        self._adopt_notebook(
            {
                "title": tr("Sổ tay HMS-ENOTE", "HMS-ENOTE Notebook", "HMS-ENOTE 전자 필기장", lang=self._lang),
                "sections": [
                    {
                        "id": uuid.uuid4().hex[:6],
                        "title": tr("Ghi chú nhanh", "Quick Notes", "빠른 메모", lang=self._lang),
                        "color": "#4D7C0F",
                        "pages": [
                            {
                                "id": uuid.uuid4().hex[:6],
                                "title": tr("Trang 1", "Page 1", "페이지 1", lang=self._lang),
                                "created_at": _dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
                                "level": 0,
                                "blocks": [],
                                "ink_strokes": [],
                            }
                        ],
                    }
                ],
                "media": {},
            }
        )

    def _install_onote_shortcuts(self) -> None:
        self._note_shortcuts: list[QShortcut] = []

        def _sc(seq: str, cb) -> None:
            s = QShortcut(QKeySequence(seq), self)
            s.activated.connect(cb)
            self._note_shortcuts.append(s)

        _sc("Ctrl+Shift+N", lambda: self._on_command("note.add_subpage"))
        _sc("Ctrl+T", lambda: self._on_command("note.add_sec"))
        _sc("Ctrl+E", self._focus_notebook_search)
        _sc("Ctrl+F", self._focus_notebook_search)
        _sc("Ctrl+1", lambda: self._on_command("note.add_todo"))
        _sc("Ctrl+2", lambda: self._on_command("note.add_important"))
        _sc("Alt+Shift+D", lambda: self._on_command("note.add_date"))
        _sc("Ctrl+K", lambda: self._on_command("note.add_link"))
        _sc("Ctrl+Z", self._smart_undo_ink)
        _sc("Ctrl+Y", self._smart_redo_ink)
        _sc("Ctrl+H", self._find_replace_page_dialog)
        _sc("Ctrl+M", self.evaluate_page_math)
        _sc("Alt+Shift+Up", lambda: self.move_page(-1))
        _sc("Alt+Shift+Down", lambda: self.move_page(1))
        _sc("F11", self._toggle_full_page_view)

    def undo_last_ink_stroke(self) -> bool:
        """Remove the most recent ink stroke on the active page and push to redo stack."""
        if self._read_only or self.is_current_page_locked():
            return False
        strokes = self._cur_page().get("ink_strokes") or []
        if not strokes:
            return False
        popped = strokes.pop()
        self._ink_redo_stack.append(copy.deepcopy(popped))
        self._refresh_nav()
        self._on_mutated()
        return True

    def redo_last_ink_stroke(self) -> bool:
        """Restore the most recently undone ink stroke on the active page."""
        if self._read_only or self.is_current_page_locked() or not self._ink_redo_stack:
            return False
        stroke = self._ink_redo_stack.pop()
        self._cur_page().setdefault("ink_strokes", []).append(stroke)
        self._refresh_nav()
        self._on_mutated()
        return True

    def get_page_stats(self) -> dict[str, int]:
        """Compute summary metrics for the active OneNote page."""
        pg = self._cur_page()
        blocks = pg.get("blocks") or []
        words = 0
        tables = 0
        todo_total = 0
        todo_done = 0
        for blk in blocks:
            words += len(f"{blk.get('title') or ''} {blk.get('body') or ''}".split())
            trows = blk.get("table_rows") or []
            if isinstance(trows, list) and trows:
                tables += 1
                for row in trows:
                    for cell in row:
                        words += len(str(cell or "").split())
            tag = str(blk.get("tag") or "")
            if tag in ("todo", "todo_done"):
                todo_total += 1
                if tag == "todo_done":
                    todo_done += 1
            for ln in str(blk.get("body") or "").splitlines():
                ls = ln.lstrip()
                if ls.startswith(("[ ] ", "☐ ")):
                    todo_total += 1
                elif ls.startswith(("[x] ", "[X] ", "☑ ")):
                    todo_total += 1
                    todo_done += 1
        return {
            "blocks": len(blocks),
            "words": words,
            "tables": tables,
            "ink_strokes": len(pg.get("ink_strokes") or []),
            "todo_done": todo_done,
            "todo_total": todo_total,
        }

    def add_hyperlink_block(self, title: str, url: str) -> dict[str, Any]:
        """Insert a note container carrying a clickable hyperlink cleanly below existing blocks."""
        existing = self._cur_page().get("blocks") or []
        next_y = (
            max(float(b.get("y", 32.0)) + (215.0 if b.get("table_rows") else 175.0) for b in existing) + 14.0
            if existing
            else 36.0
        )
        blk = {
            "id": uuid.uuid4().hex[:6],
            "x": 36.0,
            "y": next_y,
            "w": 380.0,
            "title": title.strip() or url.strip(),
            "body": tr("Nhấp vào liên kết bên dưới để mở.", "Click the link below to open.", "아래 링크를 클릭하여 여세요.", lang=self._lang),
            "tag": "",
            "link_url": url.strip(),
        }
        self._cur_page().setdefault("blocks", []).append(blk)
        self._refresh_nav()
        self._on_mutated()
        return blk

    def apply_page_template(self, template_key: str) -> dict[str, Any]:
        """Create a new structured OneNote 16 page from a built-in template."""
        now_s = _dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        if template_key == "project":
            pg = {
                "id": uuid.uuid4().hex[:6],
                "title": tr("Kế hoạch Dự án", "Project Plan", "프로젝트 계획", lang=self._lang),
                "created_at": now_s,
                "level": 0,
                "blocks": [
                    {"id": uuid.uuid4().hex[:6], "x": 36, "y": 24, "w": 380, "title": tr("Mục tiêu & Phạm vi", "Goals & Scope", "목표 및 범위", lang=self._lang), "body": "• Mục tiêu chính:\n• Thời hạn bàn giao:", "tag": "important"},
                    {"id": uuid.uuid4().hex[:6], "x": 36, "y": 204, "w": 440, "title": tr("Bảng tiến độ mốc dự án", "Milestones Table", "마일스톤 표", lang=self._lang), "body": "", "tag": "", "table_rows": [["Giai đoạn", "Phụ trách", "Hạn chót"], ["Phân tích", "Kỹ thuật", "Tuần 1"], ["Triển khai", "Phát triển", "Tuần 2"]]},
                ],
                "ink_strokes": [],
            }
        elif template_key == "study":
            pg = {
                "id": uuid.uuid4().hex[:6],
                "title": tr("Ghi chú Học tập", "Study Notes", "학습 노트", lang=self._lang),
                "created_at": now_s,
                "level": 0,
                "blocks": [
                    {"id": uuid.uuid4().hex[:6], "x": 36, "y": 24, "w": 380, "title": tr("Khái niệm trọng tâm", "Key Concepts", "핵심 개념", lang=self._lang), "body": "• Định nghĩa:\n• Ví dụ minh họa:", "tag": "important"},
                    {"id": uuid.uuid4().hex[:6], "x": 36, "y": 204, "w": 380, "title": tr("Bài tập cần ôn", "Review Tasks", "복습 과제", lang=self._lang), "body": "Hoàn thành bài tập chương hiện tại.", "tag": "todo"},
                ],
                "ink_strokes": [],
            }
        else:
            pg = {
                "id": uuid.uuid4().hex[:6],
                "title": tr("Biên bản Họp", "Meeting Notes", "회의록", lang=self._lang),
                "created_at": now_s,
                "level": 0,
                "blocks": [
                    {"id": uuid.uuid4().hex[:6], "x": 36, "y": 24, "w": 380, "title": tr("Thông tin cuộc họp", "Meeting Details", "회의 정보", lang=self._lang), "body": f"Thời gian: {now_s}\nThành phần tham dự:\nNội dung chính:", "tag": ""},
                    {"id": uuid.uuid4().hex[:6], "x": 36, "y": 204, "w": 440, "title": tr("Việc cần hành động", "Action Items", "실행 항목", lang=self._lang), "body": "", "tag": "todo", "table_rows": [["Hạng mục", "Người phụ trách", "Hạn"], ["Tổng hợp báo cáo", "Nhóm sản phẩm", "Thứ 6"]]},
                ],
                "ink_strokes": [],
            }
        sec = self._cur_section()
        sec.setdefault("pages", []).append(pg)
        self._page_idx = len(sec["pages"]) - 1
        self._refresh_nav()
        self._on_mutated()
        return pg

    def _smart_undo_ink(self) -> None:
        fw = self.focusWidget()
        if isinstance(fw, (QLineEdit, QPlainTextEdit)):
            can = fw.isUndoAvailable() if isinstance(fw, QLineEdit) else fw.document().isUndoAvailable()
            if can or not self._is_page_text(fw):
                fw.undo()
                return
        if not self.undo_notebook():
            self.undo_last_ink_stroke()

    def _is_page_text(self, field: QWidget) -> bool:
        return field is self.page_title_in or any(field is w for _b, _k, w in self.canvas.text_fields())

    def _smart_redo_ink(self) -> None:
        fw = self.focusWidget()
        if isinstance(fw, (QLineEdit, QPlainTextEdit)):
            can = fw.isRedoAvailable() if isinstance(fw, QLineEdit) else fw.document().isRedoAvailable()
            if can or not self._is_page_text(fw):
                fw.redo()
                return
        if not self.redo_notebook():
            self.redo_last_ink_stroke()

    def _page_to_word_blocks(self, pg: dict[str, Any], media: dict[str, str], *, page_break: bool = False) -> list[dict[str, Any]]:
        """Paragraphs and tables of a page; its pictures are added to ``media`` of the Word document."""

        def picture(raw: bytes, ext: str, w: int, h: int) -> None:
            name = f"note{len(media) + 1}.{ext}"
            media[name] = base64.b64encode(raw).decode("ascii")
            fit = min(1.0, 600 / max(1, w), 860 / max(1, h))
            size = {"image_width_px": max(1, round(w * fit)), "image_height_px": max(1, round(h * fit))}
            blocks.append({"kind": "paragraph", "runs": [{"text": "", "image_name": name, **size}]})

        blocks: list[dict[str, Any]] = [
            {
                "kind": "paragraph",
                "style_id": "Title",
                "page_break_before": bool(page_break),
                "runs": [{"text": str(pg.get("title") or "Ghi chú"), "bold": True, "font_size_pt": 20.0, "color": "#4D7C0F"}],
            }
        ]
        for blk in pg.get("blocks") or []:
            t = str(blk.get("title") or "").strip()
            tag = str(blk.get("tag") or "")
            prefix = "☑ " if tag == "todo_done" else ("☐ " if tag == "todo" else ("★ " if tag == "important" else ""))
            if t:
                blocks.append(
                    {
                        "kind": "paragraph",
                        "style_id": "Heading2",
                        "keep_with_next": True,
                        "runs": [{"text": f"{prefix}{t}", "bold": True, "font_size_pt": 13.0, "color": "#3F6212"}],
                    }
                )
            trows = blk.get("table_rows") or []
            if isinstance(trows, list) and trows:
                wrows = [
                    [
                        {"text": str(c), "bold": (ri == 0), "shading": "#ECFCCB" if ri == 0 else ""}
                        for c in row
                    ]
                    for ri, row in enumerate(trows)
                ]
                blocks.append({"kind": "table", "header_row": True, "rows": wrows})
            else:
                body = str(blk.get("body") or "")
                for line in body.splitlines():
                    blocks.append({"kind": "paragraph", "runs": [{"text": line, "font_size_pt": 11.0}]})
            name = str(blk.get("image_name") or "")
            data = (self._nb.get("media") or {}).get(name)
            if data:
                raw = base64.b64decode(data)
                im = QImage.fromData(raw)
                if not im.isNull():
                    picture(raw, "jpg" if raw[:2] == b"\xff\xd8" else "png", im.width(), im.height())
            url = str(blk.get("link_url") or "").strip()
            if url and not url.startswith("hms-note://"):
                blocks.append({"kind": "paragraph", "runs": [{"text": url, "hyperlink": url, "color": "#0F6CBD", "underline": True, "font_size_pt": 11.0}]})
            for key in ("attachment_name", "audio_name"):
                if blk.get(key):
                    blocks.append({"kind": "paragraph", "runs": [{"text": f"📎 {blk[key]}", "font_size_pt": 11.0}]})
        drawing, w, h = self._drawing_png(pg)
        if drawing:
            picture(drawing, "png", w, h)
        return blocks

    def export_page_docx(self, dest: Path) -> Path:
        """Export the active OneNote page (blocks + real tables) to a Word 16 .docx file."""
        pg = self._cur_page()
        media: dict[str, str] = {}
        model = {
            "doc_title": str(pg.get("title") or "HMS-ENOTE"),
            "blocks": self._page_to_word_blocks(pg, media, page_break=False),
            "media": media,
            "header_text": f"HMS-ENOTE — {self._cur_section().get('title', '')}",
            "footer_text": "Trang {PAGE}",
        }
        dest.parent.mkdir(parents=True, exist_ok=True)
        hms_office_core.word_write_docx_json(json.dumps(model, ensure_ascii=False), str(dest), False)
        return dest

    def export_section_docx(self, dest: Path, *, sec_idx: int | None = None) -> int:
        """Export all pages in a section into a multi-page Word 16 .docx with page breaks."""
        secs = self._nb.get("sections") or []
        idx = self._sec_idx if sec_idx is None else int(sec_idx)
        if not (0 <= idx < len(secs)):
            return 0
        sec = secs[idx]
        pages = sec.get("pages") or []
        all_blocks: list[dict[str, Any]] = []
        media: dict[str, str] = {}
        for pi, pg in enumerate(pages):
            all_blocks.extend(self._page_to_word_blocks(pg, media, page_break=(pi > 0)))
        model = {
            "media": media,
            "doc_title": str(sec.get("title") or "HMS-ENOTE"),
            "blocks": all_blocks,
            "header_text": f"HMS-ENOTE — {sec.get('title', '')}",
            "footer_text": "Trang {PAGE}",
        }
        dest.parent.mkdir(parents=True, exist_ok=True)
        hms_office_core.word_write_docx_json(json.dumps(model, ensure_ascii=False), str(dest), False)
        return len(pages)

    def export_notebook_docx(self, dest: Path) -> int:
        """Export the entire multi-section OneNote notebook into a single Word 16 .docx with section headers & page breaks."""
        secs = self._nb.get("sections") or []
        all_blocks: list[dict[str, Any]] = []
        media: dict[str, str] = {}
        total_pages = 0
        for si, sec in enumerate(secs):
            sec_title = str(sec.get("title") or f"Section {si + 1}")
            all_blocks.append(
                {
                    "kind": "paragraph",
                    "style_id": "Title",
                    "page_break_before": si > 0,
                    "runs": [{"text": sec_title, "bold": True, "font_size_pt": 20.0, "color": "#4D7C0F"}],
                }
            )
            for pi, pg in enumerate(sec.get("pages") or []):
                all_blocks.extend(self._page_to_word_blocks(pg, media, page_break=(pi > 0)))
                total_pages += 1
        if not all_blocks:
            all_blocks.append({"kind": "paragraph", "runs": [{"text": ""}]})
        model = {
            "doc_title": str(self._nb.get("title") or "HMS-ENOTE Notebook"),
            "blocks": all_blocks,
            "media": media,
            "header_text": f"HMS-ENOTE — {self._nb.get('title', '')}",
            "footer_text": "Trang {PAGE} / {NUMPAGES}",
        }
        dest.parent.mkdir(parents=True, exist_ok=True)
        hms_office_core.word_write_docx_json(json.dumps(model, ensure_ascii=False), str(dest), False)
        return total_pages

    def add_canvas_shape(
        self,
        kind: str,
        x1: float,
        y1: float,
        x2: float,
        y2: float,
        *,
        color: str = "#7719AA",
        width: float = 2.5,
    ) -> dict[str, Any]:
        """Insert a persistent OneNote 16 Draw -> Shapes vector primitive onto the current page."""
        clean_k = kind.strip().lower() if kind.strip().lower() in ("line", "rect", "ellipse", "arrow") else "line"
        sh = {
            "kind": clean_k,
            "x1": float(x1),
            "y1": float(y1),
            "x2": float(x2),
            "y2": float(y2),
            "color": color or "#7719AA",
            "width": max(1.0, float(width)),
        }
        self._cur_page().setdefault("shapes", []).append(sh)
        self.canvas.update()
        self._on_mutated()
        return sh

    # ── Round 18 OneNote 16: Audio Note Card, Full Notebook PDF & Tag Summary Page ──

    def attach_audio_note(self, audio_path: str | Path, title: str = "") -> dict[str, Any]:
        """Embed a WAV/audio voice note into the notebook media store and add an Audio Note container."""
        import wave

        p = Path(audio_path)
        raw = p.read_bytes()
        dur_sec = 0
        if p.suffix.lower() == ".wav":
            try:
                with wave.open(str(p), "rb") as wf:
                    fr = wf.getframerate() or 1
                    dur_sec = max(1, int(round(wf.getnframes() / float(fr))))
            except Exception:
                dur_sec = 0
        self._push_nb_undo()
        key = self._store_file(p.name, raw)
        pg = self._cur_page()
        blks = pg.setdefault("blocks", [])
        y_pos = max((float(b.get("y", 40.0)) + 205.0 for b in blks), default=40.0)
        blk: dict[str, Any] = {
            "id": uuid.uuid4().hex[:6],
            "x": 40.0,
            "y": y_pos,
            "w": 360.0,
            "title": title.strip() or f"Ghi âm: {p.stem}",
            "body": f"Tệp âm thanh đính kèm ({len(raw)} bytes, {dur_sec}s)",
            "tag": "",
            "audio_name": key,
            "audio_duration_sec": dur_sec,
        }
        blks.append(blk)
        self.canvas.set_page(pg, self._nb.get("media") or {})
        self._on_mutated()
        return blk

    def build_tag_summary(self) -> list[dict[str, Any]]:
        """OneNote 16 Find Tags: collect all tagged blocks (todo, important, question, star) across the notebook."""
        hits: list[dict[str, Any]] = []
        for sec in self._nb.get("sections") or []:
            sec_title = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                pg_title = str(pg.get("title") or "")
                for blk in pg.get("blocks") or []:
                    tg = str(blk.get("tag") or "").strip()
                    if tg in ("todo", "todo_done", "important", "question", "star"):
                        hits.append(
                            {
                                "section": sec_title,
                                "page": pg_title,
                                "tag": tg,
                                "title": str(blk.get("title") or ""),
                                "body": str(blk.get("body") or ""),
                            }
                        )
        return hits

    def export_markdown_vault(self, dest_dir: str | Path) -> list[Path]:
        """Export every notebook section & page as an organized Markdown folder tree (Obsidian/Git-ready)."""
        root = Path(dest_dir)
        root.mkdir(parents=True, exist_ok=True)
        written: list[Path] = []
        for si, sec in enumerate(self._nb.get("sections") or [], start=1):
            sec_name = re.sub(r'[<>:"/\\|?*]+', "_", str(sec.get("title") or f"Section_{si}")).strip() or f"Section_{si}"
            sec_dir = root / f"{si:02d}_{sec_name}"
            sec_dir.mkdir(parents=True, exist_ok=True)
            for pi, pg in enumerate(sec.get("pages") or [], start=1):
                pg_name = re.sub(r'[<>:"/\\|?*]+', "_", str(pg.get("title") or f"Page_{pi}")).strip() or f"Page_{pi}"
                out_f = sec_dir / f"{pi:02d}_{pg_name}.md"
                self._export_markdown(out_f, pg)
                written.append(out_f)
        return written

    def export_notebook_pdf(self, dest: str | Path) -> int:
        """Export the entire multi-section OneNote notebook (blocks, tables, audio, ink, shapes) to PDF."""
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
        printer.setOutputFileName(str(out_p))
        p = QPainter(printer)
        pr = QRectF(printer.pageRect(QPrinter.Unit.DevicePixel))
        margin = pr.width() * 0.07
        content_w = pr.width() - margin * 2.0
        page_count = 0
        try:
            for si, sec in enumerate(self._nb.get("sections") or []):
                sec_title = str(sec.get("title") or f"Section {si + 1}")
                for pg in sec.get("pages") or []:
                    if page_count > 0:
                        printer.newPage()
                    page_count += 1
                    y = pr.top() + margin * 0.7
                    # Section breadcrumb + Page title
                    f_sec = QFont("Segoe UI", 9)
                    f_sec.setBold(True)
                    p.setFont(f_sec)
                    p.setPen(QColor("#4D7C0F"))
                    p.drawText(QRectF(pr.left() + margin, y, content_w, pr.height() * 0.025), Qt.AlignmentFlag.AlignLeft, f"{self._nb.get('title', 'HMS-ENOTE')}  ›  {sec_title}")
                    y += pr.height() * 0.028
                    f_title = QFont("Segoe UI", 16)
                    f_title.setBold(True)
                    p.setFont(f_title)
                    p.setPen(QColor("#111827"))
                    p.drawText(QRectF(pr.left() + margin, y, content_w, pr.height() * 0.045), Qt.AlignmentFlag.AlignLeft, str(pg.get("title") or "Untitled"))
                    y += pr.height() * 0.052
                    p.setPen(QPen(QColor("#4D7C0F"), max(1.0, pr.width() * 0.002)))
                    p.drawLine(QPointF(pr.left() + margin, y), QPointF(pr.right() - margin, y))
                    y += pr.height() * 0.02

                    f_hdr = QFont("Segoe UI", 11)
                    f_hdr.setBold(True)
                    f_body = QFont("Segoe UI", 10)
                    for blk in pg.get("blocks") or []:
                        if y > pr.bottom() - margin * 1.4:
                            printer.newPage()
                            page_count += 1
                            y = pr.top() + margin * 0.7
                        b_title = str(blk.get("title") or "").strip()
                        tag_s = f"[{blk.get('tag')}] " if blk.get("tag") else ""
                        if b_title or tag_s:
                            p.setFont(f_hdr)
                            p.setPen(QColor("#1F2937"))
                            p.drawText(QRectF(pr.left() + margin, y, content_w, pr.height() * 0.03), Qt.AlignmentFlag.AlignLeft, f"{tag_s}{b_title}")
                            y += pr.height() * 0.032
                        b_body = str(blk.get("body") or "").strip()
                        if b_body:
                            p.setFont(f_body)
                            p.setPen(QColor("#374151"))
                            est_h = max(pr.height() * 0.035, min(pr.height() * 0.28, (b_body.count("\n") + 2) * pr.height() * 0.024))
                            p.drawText(QRectF(pr.left() + margin, y, content_w, est_h), int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop | Qt.TextFlag.TextWordWrap), b_body)
                            y += est_h + pr.height() * 0.012
                        if blk.get("audio_name"):
                            p.setFont(f_body)
                            p.setPen(QColor("#3F6212"))
                            p.drawText(QRectF(pr.left() + margin, y, content_w, pr.height() * 0.026), Qt.AlignmentFlag.AlignLeft, f"Audio: {blk['audio_name']} ({blk.get('audio_duration_sec', 0)}s)")
                            y += pr.height() * 0.028
                        trows = blk.get("table_rows") or []
                        if trows:
                            p.setFont(f_body)
                            p.setPen(QColor("#1F2937"))
                            for trw in trows[:10]:
                                p.drawText(QRectF(pr.left() + margin, y, content_w, pr.height() * 0.025), Qt.AlignmentFlag.AlignLeft, "  |  ".join(str(c) for c in trw))
                                y += pr.height() * 0.025
                            y += pr.height() * 0.01
                    # Draw vector shapes & ink scaled into bottom summary strip if present
                    shapes = pg.get("shapes") or []
                    strokes = pg.get("ink_strokes") or []
                    if shapes or strokes:
                        scale = content_w / 720.0
                        oy = min(y + pr.height() * 0.015, pr.bottom() - margin * 2.2)
                        for sh in shapes:
                            p.setPen(QPen(QColor(str(sh.get("color") or "#7719AA")), max(1.0, float(sh.get("width", 2.0)) * scale * 0.35)))
                            p.setBrush(Qt.BrushStyle.NoBrush)
                            sx1 = pr.left() + margin + float(sh.get("x1", 0)) * scale * 0.5
                            sy1 = oy + float(sh.get("y1", 0)) * scale * 0.35
                            sx2 = pr.left() + margin + float(sh.get("x2", 80)) * scale * 0.5
                            sy2 = oy + float(sh.get("y2", 40)) * scale * 0.35
                            if sh.get("kind") == "rect":
                                p.drawRect(QRectF(QPointF(sx1, sy1), QPointF(sx2, sy2)).normalized())
                            elif sh.get("kind") == "ellipse":
                                p.drawEllipse(QRectF(QPointF(sx1, sy1), QPointF(sx2, sy2)).normalized())
                            else:
                                p.drawLine(QPointF(sx1, sy1), QPointF(sx2, sy2))
        finally:
            p.end()
        return page_count

    def _focus_notebook_search(self) -> None:
        if self._full_page_mode:
            self._set_full_page_view(False)
        self.search_in.setFocus()
        self.search_in.selectAll()

    def move_page_to_section(self, target_sec_idx: int) -> bool:
        """Move current page to another section (creating a blank page if source becomes empty)."""
        if self._read_only:
            return False
        secs = self._nb.get("sections") or []
        if not (0 <= target_sec_idx < len(secs)) or target_sec_idx == self._sec_idx or self.is_section_locked(target_sec_idx):
            return False
        src_pages = secs[self._sec_idx].setdefault("pages", [])
        if not (0 <= self._page_idx < len(src_pages)):
            return False
        self._push_nb_undo()
        end = self._page_idx + 1
        while not int(src_pages[self._page_idx].get("level", 0) or 0) and end < len(src_pages) and int(src_pages[end].get("level", 0) or 0):
            end += 1  # its subpages go with it
        moved = src_pages[self._page_idx : end]
        del src_pages[self._page_idx : end]
        if not src_pages:
            src_pages.append({
                "id": uuid.uuid4().hex[:6],
                "title": tr("Trang mới", "New Page", "새 페이지", lang=self._lang),
                "created_at": _dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
                "level": 0,
                "blocks": [],
                "ink_strokes": [],
            })
        dst_pages = secs[target_sec_idx].setdefault("pages", [])
        dst_pages.extend(moved)
        self._sec_idx = target_sec_idx
        self._page_idx = len(dst_pages) - len(moved)
        self._refresh_nav()
        self._on_mutated()
        return True

    def toggle_block_checkbox(self, block_idx: int, line_idx: int = 0) -> bool:
        """Toggle an inline checklist line ([ ] <-> [x] or ☐ <-> ☑) inside a note block."""
        if self._read_only or self.is_current_page_locked():
            return False
        blocks = self._cur_page().get("blocks") or []
        if not (0 <= block_idx < len(blocks)):
            return False
        blk = blocks[block_idx]
        lines = str(blk.get("body") or "").splitlines()
        if not (0 <= line_idx < len(lines)):
            return False
        raw = lines[line_idx]
        lead = raw[: len(raw) - len(raw.lstrip())]
        s = raw.lstrip()
        if s.startswith("[ ] "):
            lines[line_idx] = f"{lead}[x] {s[4:]}"
        elif s.startswith(("[x] ", "[X] ")):
            lines[line_idx] = f"{lead}[ ] {s[4:]}"
        elif s.startswith("☐ "):
            lines[line_idx] = f"{lead}☑ {s[2:]}"
        elif s.startswith("☑ "):
            lines[line_idx] = f"{lead}☐ {s[2:]}"
        else:
            lines[line_idx] = f"{lead}[x] {s}"
        self._push_nb_undo()
        blk["body"] = "\n".join(lines)
        self._refresh_nav()
        self._on_mutated()
        return True

    def copy_page_to_section(self, target_sec_idx: int) -> bool:
        """Copy the active page (deep-cloned with fresh IDs) to another section."""
        if self._read_only:
            return False
        secs = self._nb.get("sections") or []
        if not (0 <= target_sec_idx < len(secs)) or self.is_section_locked() or self.is_section_locked(target_sec_idx):
            return False
        self._push_nb_undo()
        cloned = copy.deepcopy(self._cur_page())
        cloned["id"] = uuid.uuid4().hex[:6]
        cloned["pinned"] = False
        cloned["locked"] = False
        for b in cloned.get("blocks") or []:
            b["id"] = uuid.uuid4().hex[:6]
        dst_pages = secs[target_sec_idx].setdefault("pages", [])
        dst_pages.append(cloned)
        self._sec_idx = target_sec_idx
        self._page_idx = len(dst_pages) - 1
        self._refresh_nav()
        self._on_mutated()
        return True

    def get_page_internal_link(self, sec_idx: int | None = None, page_idx: int | None = None) -> str:
        """Return a OneNote-style internal page URI (hms-note://<sec_id>/<page_id>)."""
        secs = self._nb.get("sections") or []
        si = self._sec_idx if sec_idx is None else max(0, min(len(secs) - 1, int(sec_idx)))
        if not secs:
            return ""
        sec = secs[si]
        pages = sec.get("pages") or []
        if not pages:
            return ""
        pi = self._page_idx if page_idx is None else max(0, min(len(pages) - 1, int(page_idx)))
        return f"hms-note://{sec.get('id', f'sec{si}')}/{pages[pi].get('id', f'pg{pi}')}"

    def navigate_to_internal_link(self, uri: str) -> bool:
        """Jump directly to the section & page referenced by a ``hms-note://<sec_id>/<page_id>`` URI."""
        clean = uri.strip()
        if not clean.startswith("hms-note://"):
            return False
        parts = clean[len("hms-note://") :].split("/", 1)
        if len(parts) != 2:
            return False
        target_sid, target_pid = parts[0].strip(), parts[1].strip()
        for si, sec in enumerate(self._nb.get("sections") or []):
            for pi, pg in enumerate(sec.get("pages") or []):
                if str(pg.get("id") or "") == target_pid and (not target_sid or str(sec.get("id") or "") == target_sid):
                    self._sec_idx = si
                    self._page_idx = pi
                    self._refresh_nav()
                    self.status_left.setText(
                        tr(f"Đã mở liên kết trang: {pg.get('title', '')}", f"Opened page link: {pg.get('title', '')}", f"페이지 링크 열림: {pg.get('title', '')}", lang=self._lang)
                    )
                    return True
        return False

    def create_tag_summary_page(self) -> dict[str, Any] | None:
        """OneNote 16 'Create Summary Page': collect all tagged items across sections into a new summary page."""
        if self._read_only:
            return None
        if self.is_section_locked():
            self._say_section_is_locked()
            return None
        only_unchecked = bool(hasattr(self, "tags_unchecked_chk") and self.tags_unchecked_chk.isChecked())
        groups: dict[str, list[tuple[str, str, str]]] = {"todo": [], "todo_done": [], "important": [], "question": []}
        for si, sec in enumerate(self._nb.get("sections") or []):
            for pi, pg in enumerate(sec.get("pages") or []):
                uri = self.get_page_internal_link(si, pi)
                loc = f"{sec.get('title', '')} / {pg.get('title', '')}"
                for blk in pg.get("blocks") or []:
                    tag = str(blk.get("tag") or "").strip()
                    if tag not in groups:
                        continue
                    if only_unchecked and tag != "todo":
                        continue
                    lbl = str(blk.get("title") or blk.get("body") or "(Trống)").splitlines()[0][:80]
                    groups[tag].append((lbl, loc, uri))
        if not any(groups.values()):
            return None
        self._push_nb_undo()
        now_s = _dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        titles = {
            "todo": tr("☐ Việc cần làm (To-Do)", "☐ To-Do Items", "☐ 할 일 목록", lang=self._lang),
            "todo_done": tr("☑ Đã hoàn thành", "☑ Completed", "☑ 완료됨", lang=self._lang),
            "important": tr("★ Quan trọng", "★ Important", "★ 중요", lang=self._lang),
            "question": tr("? Câu hỏi cần giải đáp", "? Questions", "? 질문", lang=self._lang),
        }
        blocks: list[dict[str, Any]] = []
        y_cur = 28.0
        for tkey in ("todo", "important", "question", "todo_done"):
            items = groups[tkey]
            if not items:
                continue
            prefix = "[ ] " if tkey == "todo" else ("[x] " if tkey == "todo_done" else "• ")
            lines = [f"{prefix}{lbl}  ({loc})" for lbl, loc, _u in items]
            first_uri = items[0][2]
            blocks.append({
                "id": uuid.uuid4().hex[:6],
                "x": 36.0,
                "y": y_cur,
                "w": 460.0,
                "title": titles[tkey],
                "body": "\n".join(lines),
                "tag": "",
                "link_url": first_uri,
            })
            y_cur += 192.0
        summary_pg: dict[str, Any] = {
            "id": uuid.uuid4().hex[:6],
            "title": tr(f"Tổng hợp Thẻ ({now_s[:10]})", f"Tag Summary ({now_s[:10]})", f"태그 요약 ({now_s[:10]})", lang=self._lang),
            "created_at": now_s,
            "level": 0,
            "blocks": blocks,
            "ink_strokes": [],
        }
        sec = self._cur_section()
        sec.setdefault("pages", []).append(summary_pg)
        self._page_idx = len(sec["pages"]) - 1
        self._refresh_nav()
        self._on_mutated()
        self.status_left.setText(
            tr(f"Đã tạo trang tổng hợp Thẻ ({len(blocks)} nhóm)", f"Created Tag Summary page ({len(blocks)} group(s))", f"태그 요약 페이지 생성됨 ({len(blocks)}그룹)", lang=self._lang)
        )
        return summary_pg

    def move_page(self, delta: int) -> bool:
        """Move active page up (delta=-1) or down (delta=+1) within the active section."""
        if self._read_only:
            return False
        pages = self._cur_section().get("pages") or []
        target = self._page_idx + int(delta)
        if not (0 <= target < len(pages)) or target == self._page_idx:
            return False
        self._push_nb_undo()
        pg = pages.pop(self._page_idx)
        pages.insert(target, pg)
        self._page_idx = target
        self._refresh_nav()
        self._on_mutated()
        return True

    def find_replace_in_page(self, query: str, replacement: str, *, case_sensitive: bool = False) -> int:
        """Replace ``query`` with ``replacement`` across all blocks & tables in the active page."""
        if self._read_only or self.is_current_page_locked() or not query:
            return 0
        import re as _re

        flags = 0 if case_sensitive else _re.IGNORECASE
        pat = _re.compile(_re.escape(query), flags)
        pg = self._cur_page()
        total = 0
        for blk in pg.get("blocks") or []:
            total += len(pat.findall(str(blk.get("title") or "")))
            total += len(pat.findall(str(blk.get("body") or "")))
            for row in blk.get("table_rows") or []:
                for cell in row:
                    total += len(pat.findall(str(cell or "")))
        if total <= 0:
            return 0
        self._push_nb_undo()
        for blk in pg.get("blocks") or []:
            if blk.get("title"):
                blk["title"] = pat.sub(lambda _m: replacement, str(blk["title"]))
            if blk.get("body"):
                blk["body"] = pat.sub(lambda _m: replacement, str(blk["body"]))
            if blk.get("table_rows"):
                blk["table_rows"] = [
                    [pat.sub(lambda _m: replacement, str(c or "")) for c in row]
                    for row in blk["table_rows"]
                ]
        self._refresh_nav()
        self._on_mutated()
        self.status_left.setText(
            tr(f"Đã thay thế {total} vị trí trong trang hiện tại", f"Replaced {total} match(es) in current page", f"현재 페이지에서 {total}개 항목 바꿈", lang=self._lang)
        )
        return total

    def _find_replace_page_dialog(self) -> None:
        if self._read_only or self.is_current_page_locked():
            return
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Tìm & Thay thế trong trang — HMS-ENOTE", "Find & Replace in Page — HMS-ENOTE", "페이지 내 찾기 및 바꾸기 — HMS-ENOTE", lang=l))
        fl = QFormLayout(dlg)
        find_in = QLineEdit(dlg)
        rep_in = QLineEdit(dlg)
        chk_case = QCheckBox(tr("Phân biệt HOA/thường", "Match case", "대/소문자 구분", lang=l), dlg)
        fl.addRow(tr("Tìm:", "Find:", "찾기:", lang=l), find_in)
        fl.addRow(tr("Thay bằng:", "Replace with:", "바꿀 내용:", lang=l), rep_in)
        fl.addRow("", chk_case)
        ok_b = QPushButton(tr("Thay tất cả", "Replace All", "모두 바꾸기", lang=l), dlg)
        ok_b.setProperty("accent", True)
        ok_b.clicked.connect(dlg.accept)
        fl.addRow(ok_b)
        if dlg.exec() == QDialog.DialogCode.Accepted and find_in.text():
            self.find_replace_in_page(find_in.text(), rep_in.text(), case_sensitive=chk_case.isChecked())

    def set_page_bg_color(self, hex_color: str) -> str:
        """Persist OneNote 16 View -> Page Color on the current page."""
        if self._read_only or self.is_current_page_locked():
            return ""
        clean = str(hex_color or "").strip()
        if clean and not clean.startswith("#"):
            clean = f"#{clean}"
        self._push_nb_undo()
        self._cur_page()["bg_color"] = "" if clean.upper() == "#FFFFFF" else clean
        self.canvas.paper_color = clean or "#FFFFFF"
        self.canvas.update()
        self._on_mutated()
        return clean or "#FFFFFF"

    def set_page_rule_lines(self, style: str) -> str:
        """Persist OneNote 16 View -> Rule Lines ('none'|'narrow'|'college'|'wide'|'grid_sm'|'grid_lg')."""
        if self._read_only or self.is_current_page_locked():
            return "none"
        clean = str(style or "none").strip().lower()
        if clean not in ("none", "plain", "narrow", "college", "ruled", "wide", "grid_sm", "grid_lg", "grid"):
            clean = "none"
        stored = "" if clean in ("none", "plain") else clean
        self._push_nb_undo()
        self._cur_page()["rule_lines"] = stored
        self.canvas.rule_style = stored or "plain"
        self.canvas.update()
        self._on_mutated()
        return stored or "none"

    def delete_current_page(self) -> bool:
        """Soft-delete current page into OneNote 16 Notebook Recycle Bin (deleted_pages)."""
        if self._read_only or self.is_current_page_locked():
            return False
        sec = self._cur_section()
        pages = sec.get("pages") or []
        if len(pages) <= 1:
            return False
        self._push_nb_undo()
        removed = pages.pop(self._page_idx)
        self._nb.setdefault("deleted_pages", []).append(
            {
                "origin_section_id": str(sec.get("id") or ""),
                "origin_section_title": str(sec.get("title") or ""),
                "deleted_at": _dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
                "page": removed,
            }
        )
        self._page_idx = max(0, self._page_idx - 1)
        self._refresh_nav()
        self._on_mutated()
        self.status_left.setText(
            tr("Đã chuyển trang vào Thùng rác Sổ tay", "Moved page to Notebook Recycle Bin", "페이지를 휴지통으로 이동함", lang=self._lang)
        )
        return True

    def restore_deleted_page(self, bin_idx: int) -> bool:
        """Restore a soft-deleted page from Notebook Recycle Bin back to its origin (or active) section."""
        if self._read_only:
            return False
        deleted = self._nb.setdefault("deleted_pages", [])
        if not (0 <= bin_idx < len(deleted)):
            return False
        self._push_nb_undo()
        entry = deleted.pop(bin_idx)
        pg = entry.get("page")
        if not isinstance(pg, dict):
            return False
        orig_sid = str(entry.get("origin_section_id") or "")
        target_si = next(
            (i for i, s in enumerate(self._nb.get("sections") or []) if str(s.get("id") or "") == orig_sid),
            self._sec_idx,
        )
        secs = self._nb.get("sections") or []
        if not secs:
            return False
        target_si = max(0, min(target_si, len(secs) - 1))
        secs[target_si].setdefault("pages", []).append(pg)
        self._sec_idx = target_si
        self._page_idx = len(secs[target_si]["pages"]) - 1
        self._refresh_nav()
        self._on_mutated()
        return True

    def empty_recycle_bin(self) -> int:
        if self._read_only:
            return 0
        deleted = self._nb.setdefault("deleted_pages", [])
        cnt = len(deleted)
        if cnt:
            self._push_nb_undo()
            deleted.clear()
            self._on_mutated()
        return cnt

    def _recycle_bin_dialog(self) -> None:
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Thùng rác Sổ tay (Recycle Bin) — HMS-ENOTE", "Notebook Recycle Bin — HMS-ENOTE", "전자 필기장 휴지통", lang=l))
        dlg.resize(440, 280)
        vl = QVBoxLayout(dlg)
        lst = QListWidget(dlg)
        vl.addWidget(lst, 1)

        def _fill() -> None:
            lst.clear()
            for entry in self._nb.get("deleted_pages") or []:
                pg = entry.get("page") or {}
                lst.addItem(f"{pg.get('title', 'Trang')}  —  [{entry.get('origin_section_title', '')}] ({entry.get('deleted_at', '')})")

        _fill()
        brow = QHBoxLayout()
        res_b = QPushButton(tr("Khôi phục trang", "Restore Page", "페이지 복원", lang=l), dlg)
        res_b.setProperty("accent", True)
        emp_b = QPushButton(tr("Dọn sạch thùng rác", "Empty Bin", "휴지통 비우기", lang=l), dlg)
        cls_b = QPushButton(tr("Đóng", "Close", "닫기", lang=l), dlg)
        res_b.clicked.connect(lambda: (self.restore_deleted_page(lst.currentRow()), _fill()) if lst.currentRow() >= 0 else None)
        emp_b.clicked.connect(lambda: (self.empty_recycle_bin(), _fill()))
        cls_b.clicked.connect(dlg.accept)
        brow.addWidget(res_b)
        brow.addWidget(emp_b)
        brow.addStretch(1)
        brow.addWidget(cls_b)
        vl.addLayout(brow)
        dlg.exec()

    @staticmethod
    def _math_result(line: str, lang: str) -> str | None:
        """The result of the calculation before the "=" that ends ``line``; None when it can be read in two ways.

        Numbers are written the Vietnamese way (1.500,5) or the English way (1,500.5).
        """
        import ast
        import operator

        funcs = {"sqrt": math.sqrt, "abs": abs, "round": round, "sin": math.sin, "cos": math.cos, "tan": math.tan}
        consts = {"pi": math.pi, "e": math.e}
        ops = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv, ast.FloorDiv: operator.floordiv, ast.Mod: operator.mod, ast.Pow: operator.pow}

        text = line.rstrip()[:-1].rstrip()
        token = re.compile(r"(?P<num>(?<![\w.,])\d[\d.,]*(?![.,]))|(?P<word>(?<![\w])(?:sqrt|abs|round|sin|cos|tan|pi|e)(?!\w))|(?P<op>\*\*|//|[-+*/%^()×÷·:−–])|(?P<x>(?<=[\d\s)])[xX](?=[\s\d(]))|(?P<space>\s+)", re.IGNORECASE)
        spaced = re.sub(r"(?<=\d)([xX])(?=\d)", r" \1 ", text)
        # The calculation is the longest end of the line that has only numbers and signs
        parts: list[tuple[str, str, int]] = []
        for m in token.finditer(spaced):
            if parts and parts[-1][2] != m.start():
                parts = []
            parts.append((str(m.lastgroup), m.group(), m.end()))
        if not parts or parts[-1][2] != len(spaced):
            return None
        label_before = parts[0][2] - len(parts[0][1]) > 0
        for i in range(len(parts) - 1, -1, -1):  # "Phòng 3: 25*4" and "Tổng: 5+3", but not "12:4" or "12 : 4"
            if parts[i][1] == ":" and (i == 0 or (parts[i - 1][0] != "space" and i + 1 < len(parts) and parts[i + 1][0] == "space")):
                parts, label_before = parts[i + 1 :], False
                break
        parts = [p for p in parts if p[0] != "space"]
        if not parts or (label_before and parts[0][0] == "op" and parts[0][1] != "("):
            return None  # the first number belongs to something that was not understood

        numbers = [p[1] for p in parts if p[0] == "num"]
        roles: dict[str, str] = {}

        def role(sep: str, what: str) -> None:
            if roles.setdefault(sep, what) != what or any(k != sep and v == what for k, v in roles.items()):
                raise ValueError("a sign with two meanings")

        try:
            for num in numbers:
                seps = [c for c in num if c in ".,"]
                if not seps:
                    continue
                last = seps[-1]
                groups = re.fullmatch(r"[1-9]\d{0,2}(?:[.,]\d{3})+", num) is not None and len(set(seps)) == 1
                if len(set(seps)) == 2:
                    whole, _, _part = num.rpartition(last)
                    other = "," if last == "." else "."
                    if last in whole or not re.fullmatch(rf"[1-9]\d{{0,2}}(?:\{other}\d{{3}})+", whole):
                        return None
                    role(last, "decimal")
                    role(other, "thousands")
                elif len(seps) > 1:
                    if not groups:
                        return None
                    role(last, "thousands")
                elif not groups:
                    role(last, "decimal")
            for num in numbers:  # one sign and three digits: 1.500 or 1,500
                if len([c for c in num if c in ".,"]) == 1 and re.fullmatch(r"[1-9]\d{0,2}[.,]\d{3}", num):
                    sep = next(c for c in num if c in ".,")
                    if roles.get(sep) == "decimal" and (sep == ".") == (lang == "vi"):
                        return None  # 1.500*2.5
                    if sep not in roles:
                        if lang == "vi" and sep == ",":
                            return None  # 1,5 is one and a half here, but many also write 1,500 for 1500
                        role(sep, "thousands" if (sep == ".") == (lang == "vi") else "decimal")

            code = []
            for i, (kind, tok, _end) in enumerate(parts):
                follows = parts[i + 1] if i + 1 < len(parts) else ("", "", 0)
                if kind == "num":
                    for sep in ".,":
                        if roles.get(sep) == "thousands":
                            tok = tok.replace(sep, "")
                    code.append(repr(float(tok.replace(",", "."))))
                elif kind == "x":
                    code.append("*")
                elif tok == "%" and follows[0] not in ("num", "word") and follows[1] != "(":
                    if any(p[1] in "+-−–" for p in parts):
                        return None  # 200+10%: ten hundredths, or ten percent of 200?
                    code.append("/100")
                else:
                    code.append({"×": "*", "·": "*", "÷": "/", ":": "/", "−": "-", "–": "-", "^": "**"}.get(tok, tok.lower()))

            def value(node: ast.AST) -> float:
                if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
                    return float(node.value)
                if isinstance(node, ast.Name) and node.id in consts:
                    return consts[node.id]
                if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
                    return -value(node.operand) if isinstance(node.op, ast.USub) else value(node.operand)
                if isinstance(node, ast.BinOp) and type(node.op) in ops:
                    left, right = value(node.left), value(node.right)
                    if isinstance(node.op, ast.Pow) and abs(right) > 100:
                        raise ValueError("Exponent too large")
                    return float(ops[type(node.op)](left, right))
                if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in funcs and len(node.args) == 1:
                    return float(funcs[node.func.id](value(node.args[0])))
                raise ValueError("Unsupported expression")

            tree = ast.parse(" ".join(code), mode="eval").body
            if isinstance(tree, (ast.Constant, ast.Name)):
                return None  # "Năm 2024=" is no calculation
            result = value(tree)
            if not math.isfinite(result):
                return None
        except (ValueError, TypeError, SyntaxError, ArithmeticError, RecursionError):
            return None
        shown = f"{result:.10g}" if abs(result) >= 1e15 else f"{round(result, 6):.6f}".rstrip("0").rstrip(".")
        if shown in ("0", "-0"):
            shown = "0" if abs(result) < 1e-12 else f"{result:.6g}"
        decimal = next((s for s, what in roles.items() if what == "decimal"), None)
        if decimal is None:
            decimal = {".": ",", ",": "."}.get(next(iter(roles), ""), "," if lang == "vi" else ".")
        return shown.replace(".", decimal)

    @classmethod
    def evaluate_math_in_text(cls, text: str, lang: str | None = None) -> tuple[str, int]:
        """Quick Math: write the result behind every line that ends with a calculation and "="."""
        lang = lang or get_suite_language()
        out_lines: list[str] = []
        count = 0
        for line in text.splitlines():
            result = cls._math_result(line, lang) if line.rstrip().endswith("=") else None
            out_lines.append(line if result is None else f"{line.rstrip()}{result}")
            count += result is not None
        return "\n".join(out_lines), count

    def evaluate_page_math(self) -> int:
        """Evaluate all trailing 'expr=' quick-math expressions across blocks in the active page."""
        if self._read_only or self.is_current_page_locked():
            return 0
        pg = self._cur_page()
        total = 0
        updates: list[tuple[dict[str, Any], str]] = []
        for blk in pg.get("blocks") or []:
            body = str(blk.get("body") or "")
            new_body, cnt = self.evaluate_math_in_text(body, self._lang)
            if cnt > 0:
                updates.append((blk, new_body))
                total += cnt
        if total > 0:
            self._push_nb_undo()
            for blk, new_body in updates:
                blk["body"] = new_body
            self._refresh_nav()
            self._on_mutated()
        if any(line.rstrip().endswith("=") for blk in pg.get("blocks") or [] for line in str(blk.get("body") or "").splitlines()):
            self.status_left.setText(
                tr("Có biểu thức chưa tính được: hãy viết lại cho rõ, ví dụ 1.500+500=", "Some lines could not be calculated; please write them more clearly, for example 1,500+500=", "계산하지 못한 식이 있습니다. 예: 1,500+500=", lang=self._lang)
            )
        elif total > 0:
            self.status_left.setText(
                tr(f"Quick Math: đã tính {total} biểu thức", f"Quick Math: evaluated {total} expression(s)", f"빠른 수식: {total}개 계산됨", lang=self._lang)
            )
        return total

    def _show_page_context_menu(self, pos: QPoint) -> None:
        if self._read_only or self.is_section_locked():
            return
        it = self.page_list.itemAt(pos)
        if it is not None:
            self.page_list.setCurrentItem(it)
        pages = self._cur_section()["pages"]
        l = self._lang
        menu = QMenu(self)
        act_new = menu.addAction(tr("Trang mới (Ctrl+N)", "New Page (Ctrl+N)", "새 페이지 (Ctrl+N)", lang=l))
        act_sub = menu.addAction(tr("Tạo trang con (Ctrl+Shift+N)", "New Subpage (Ctrl+Shift+N)", "하위 페이지 (Ctrl+Shift+N)", lang=l))
        cur_lvl = int(self._cur_page().get("level", 0))
        act_lvl = menu.addAction(
            tr("Nâng thành trang chính", "Promote Subpage", "상위 페이지로 올리기", lang=l)
            if cur_lvl > 0
            else tr("Thụt làm trang con", "Make Subpage", "하위 페이지로 만들기", lang=l)
        )
        act_dup = menu.addAction(tr("Nhân đôi trang", "Duplicate Page", "페이지 복제", lang=l))
        is_pinned = bool(self._cur_page().get("pinned", False))
        act_pin = menu.addAction(
            tr("Bỏ ghim trang", "Unpin Page", "페이지 고정 해제", lang=l)
            if is_pinned
            else tr("Ghim trang lên đầu (📌)", "Pin Page to Top (📌)", "페이지 상단 고정 (📌)", lang=l)
        )
        is_locked = bool(self._cur_page().get("locked", False))
        act_lock = menu.addAction(
            tr("Mở khóa trang", "Unlock Page", "페이지 잠금 해제", lang=l)
            if is_locked
            else tr("Khóa trang (Chỉ đọc 🔒)", "Lock Page (Read-only 🔒)", "페이지 잠금 (읽기 전용 🔒)", lang=l)
        )
        sort_menu = menu.addMenu(tr("Sắp xếp trang trong mục", "Sort Section Pages", "섹션 페이지 정렬", lang=l))
        act_sort_title = sort_menu.addAction(tr("Theo tiêu đề (A→Z)", "By Title (A→Z)", "제목순 (A→Z)", lang=l))
        act_sort_date = sort_menu.addAction(tr("Theo ngày tạo (Mới nhất)", "By Created Date (Newest)", "생성 날짜순 (최신순)", lang=l))
        move_actions: dict[Any, int] = {}
        copy_actions: dict[Any, int] = {}
        secs = self._nb.get("sections") or []
        if len(secs) > 1:
            move_menu = menu.addMenu(tr("Chuyển sang mục...", "Move to Section...", "섹션으로 이동...", lang=l))
            copy_menu = menu.addMenu(tr("Sao chép sang mục...", "Copy to Section...", "섹션으로 복사...", lang=l))
            for si, sec in enumerate(secs):
                if si != self._sec_idx and not self.is_section_locked(si):
                    ma = move_menu.addAction(str(sec.get("title") or f"Section {si + 1}"))
                    move_actions[ma] = si
                    ca = copy_menu.addAction(str(sec.get("title") or f"Section {si + 1}"))
                    copy_actions[ca] = si
        act_copy_link = menu.addAction(tr("Sao chép liên kết trang (hms-note://)", "Copy Link to Page (hms-note://)", "페이지 링크 복사 (hms-note://)", lang=l))
        act_up = menu.addAction(tr("Di chuyển trang lên (Alt+Shift+↑)", "Move Page Up (Alt+Shift+↑)", "페이지 위로 이동", lang=l))
        act_up.setEnabled(self._page_idx > 0)
        act_dn = menu.addAction(tr("Di chuyển trang xuống (Alt+Shift+↓)", "Move Page Down (Alt+Shift+↓)", "페이지 아래로 이동", lang=l))
        act_dn.setEnabled(self._page_idx + 1 < len(pages))
        act_frep = menu.addAction(tr("Tìm & Thay thế trong trang (Ctrl+H)...", "Find & Replace in Page (Ctrl+H)...", "페이지 내 찾기/바꾸기...", lang=l))
        act_math = menu.addAction(tr("Tính nhanh biểu thức toán (=)", "Evaluate Quick Math (=)", "빠른 수식 계산 (=)", lang=l))
        act_att = menu.addAction(tr("Đính kèm tệp vào trang (📎)...", "Attach File to Page (📎)...", "페이지에 파일 첨부 (📎)...", lang=l))
        act_snap = menu.addAction(tr("Chụp bản lưu phiên bản trang (Snapshot)", "Save Page Version Snapshot", "페이지 버전 스냅샷 저장", lang=l))
        ver_cnt = len(self._cur_page().get("versions") or [])
        act_vers = menu.addAction(tr(f"Lịch sử phiên bản trang ({ver_cnt})...", f"Page Version History ({ver_cnt})...", f"페이지 버전 기록 ({ver_cnt})...", lang=l))
        act_colsub = None
        if int(self._cur_page().get("level", 0) or 0) == 0:
            pid = str(self._cur_page().get("id") or "")
            act_colsub = menu.addAction(
                tr("Mở rộng các trang con", "Expand Subpages", "하위 페이지 펼치기", lang=l)
                if pid in self._collapsed_parents
                else tr("Thu gọn các trang con", "Collapse Subpages", "하위 페이지 접기", lang=l)
            )
        style_menu = menu.addMenu(tr("Màu trang & Dòng kẻ (Page Setup)", "Page Color & Rule Lines", "페이지 색 및 괘선", lang=l))
        rule_acts: dict[Any, str] = {
            style_menu.addAction(tr("Không dòng kẻ", "No Rule Lines", "괘선 없음", lang=l)): "none",
            style_menu.addAction(tr("Dòng kẻ hẹp (Narrow)", "Narrow Ruled", "좁은 괘선", lang=l)): "narrow",
            style_menu.addAction(tr("Dòng kẻ vừa (College)", "College Ruled", "보통 괘선", lang=l)): "college",
            style_menu.addAction(tr("Dòng kẻ rộng (Wide)", "Wide Ruled", "넓은 괘선", lang=l)): "wide",
            style_menu.addAction(tr("Ô lưới nhỏ (Small Grid)", "Small Grid", "작은 눈금", lang=l)): "grid_sm",
            style_menu.addAction(tr("Ô lưới lớn (Large Grid)", "Large Grid", "큰 눈금", lang=l)): "grid_lg",
        }
        style_menu.addSeparator()
        act_pgcol = style_menu.addAction(tr("Chọn màu nền trang...", "Pick Page Color...", "페이지 배경색 선택...", lang=l))
        del_cnt = len(self._nb.get("deleted_pages") or [])
        act_bin = menu.addAction(
            tr(f"Thùng rác Sổ tay ({del_cnt})...", f"Notebook Recycle Bin ({del_cnt})...", f"전자 필기장 휴지통 ({del_cnt})...", lang=l)
        )
        menu.addSeparator()
        act_del = menu.addAction(tr("Xóa trang (chuyển vào Thùng rác)", "Delete Page (to Recycle Bin)", "페이지 삭제 (휴지통)", lang=l))
        act_del.setEnabled(len(pages) > 1)
        chosen = menu.exec(self.page_list.mapToGlobal(pos))
        if chosen in rule_acts:
            self.set_page_rule_lines(rule_acts[chosen])
            return
        if chosen is act_pgcol:
            col = QColorDialog.getColor(QColor(str(self._cur_page().get("bg_color") or "#FFFFFF")), self, tr("Màu nền trang", "Page Color", "페이지 색", lang=l))
            if col.isValid():
                self.set_page_bg_color(col.name())
            return
        if chosen is act_math:
            self.evaluate_page_math()
            return
        if chosen is act_att:
            fp, _ = QFileDialog.getOpenFileName(self, tr("Chọn tệp đính kèm", "Attach File", "첨부 파일 선택", lang=l))
            if fp:
                self.attach_file_to_page(Path(fp))
            return
        if chosen is act_snap:
            self.save_page_version()
            return
        if chosen is act_vers:
            self._page_versions_dialog()
            return
        if act_colsub is not None and chosen is act_colsub:
            self.toggle_subpages_collapsed()
            return
        if chosen is act_bin:
            self._recycle_bin_dialog()
            return
        if chosen is act_new:
            self._on_command("note.add_page")
        elif chosen is act_sub:
            self._on_command("note.add_subpage")
        elif chosen is act_lvl:
            self._cur_page()["level"] = 0 if cur_lvl > 0 else 1
            self._refresh_nav()
            self._on_mutated()
        elif chosen is act_dup:
            self.duplicate_page()
        elif chosen is act_pin:
            self.toggle_pin_page()
        elif chosen is act_lock:
            self.toggle_lock_page()
        elif chosen is act_sort_title:
            self.sort_section_pages("title")
        elif chosen is act_sort_date:
            self.sort_section_pages("created")
        elif chosen in move_actions:
            self.move_page_to_section(move_actions[chosen])
        elif chosen in copy_actions:
            self.copy_page_to_section(copy_actions[chosen])
        elif chosen is act_copy_link:
            from PySide6.QtWidgets import QApplication

            uri = self.get_page_internal_link()
            if uri and QApplication.clipboard() is not None:
                QApplication.clipboard().setText(uri)
                self.status_left.setText(tr(f"Đã chép liên kết trang: {uri}", f"Copied page link: {uri}", f"페이지 링크 복사됨: {uri}", lang=l))
        elif chosen is act_up:
            self.move_page(-1)
        elif chosen is act_dn:
            self.move_page(1)
        elif chosen is act_frep:
            self._find_replace_page_dialog()
        elif chosen is act_del:
            self._on_command("note.del_page")

    # ── Password-protected sections: the file holds their content encrypted, and so does the notebook while they are locked ──

    def is_section_locked(self, sec_idx: int | None = None) -> bool:
        secs = self._nb.get("sections") or []
        idx = self._sec_idx if sec_idx is None else int(sec_idx)
        if not (0 <= idx < len(secs)):
            return False
        return state.is_sealed(secs[idx]) or bool(str(secs[idx].get("password_hash") or "").strip())

    def _unlocked_protected(self) -> set[str]:
        return {str(s.get("id") or "") for s in self._nb.get("sections") or [] if not state.is_sealed(s)} & set(self._section_keys)

    def set_section_password(self, password: str, *, sec_idx: int | None = None) -> bool:
        """Protect a section and lock it. Nobody can open it again without the password."""
        secs = self._nb.get("sections") or []
        idx = self._sec_idx if sec_idx is None else int(sec_idx)
        if self._read_only or not password or not (0 <= idx < len(secs)) or self.is_section_locked(idx):
            return False
        self._section_keys[str(secs[idx].get("id") or "")] = state.SectionKey(password)
        self.lock_open_section(idx)
        self._on_mutated()
        return True

    def lock_open_section(self, sec_idx: int) -> bool:
        """Hide a protected section that is open; its password opens it again."""
        secs = self._nb.get("sections") or []
        sid = str(secs[sec_idx].get("id") or "") if 0 <= sec_idx < len(secs) else ""
        if sid not in self._unlocked_protected():
            return False
        self.canvas.take_open_cell()
        nb, private = state.take_out(self._nb, sid, self._unlocked_protected())
        nb["sections"][sec_idx].update(self._section_keys.pop(sid).seal(sid, private))
        self._nb = nb
        self._refresh_nav()
        self._reset_history()
        return True

    def lock_section(self, password: str, sec_idx: int | None = None) -> bool:
        return self.is_section_locked(sec_idx) or self.set_section_password(password, sec_idx=sec_idx)

    def unlock_section(self, password: str, sec_idx: int | None = None) -> bool:
        """Open a protected section until it is locked again or the notebook is closed."""
        secs = self._nb.get("sections") or []
        idx = self._sec_idx if sec_idx is None else int(sec_idx)
        if not (0 <= idx < len(secs)):
            return False
        sec = secs[idx]
        sid = str(sec.get("id") or "")
        if state.is_sealed(sec):
            try:
                key = state.SectionKey.for_section(sec, password)
            except ValueError:
                return False
            private = key.open(sec)
            if private is None:
                return False
            nb = state.open_section(self._nb, sid, private)
            if key.iterations < state.ITERATIONS:
                key = state.SectionKey(password)
        elif self.is_section_locked(idx):  # older versions only kept a hash beside the readable content
            salt, _, digest = str(sec["password_hash"]).partition(":")
            if not hmac.compare_digest(hashlib.sha256(f"{salt}:{password}".encode("utf-8")).hexdigest(), digest):
                return False
            nb = state.put_back(self._nb, sid, self._old_protected.pop(sid, {}))
            nb["sections"][idx] = {**nb["sections"][idx], "password_hash": ""}
            key = state.SectionKey(password)
        else:
            return sid not in self._section_keys or self._section_keys[sid].same_password(password)
        old_way = not state.is_sealed(sec)
        self._nb = nb
        self._section_keys[sid] = key
        if idx == self._sec_idx:
            self._page_idx = 0
        self._refresh_nav()
        self._reset_history()
        if old_way and not self._read_only:
            self._after_change()
            self.status_left.setText(
                tr("Hãy lưu sổ tay để mã hóa nội dung của mục này.", "Save the notebook to encrypt the content of this section.", "이 섹션의 내용을 암호화하려면 필기장을 저장하세요.", lang=self._lang)
            )
        return True

    def remove_section_password(self, password: str, *, sec_idx: int | None = None) -> bool:
        """Verify current password and remove protection from section."""
        if self._read_only or not self.unlock_section(password, sec_idx=sec_idx):
            return False
        idx = self._sec_idx if sec_idx is None else int(sec_idx)
        self._section_keys.pop(str(self._nb["sections"][idx].get("id") or ""), None)
        self._refresh_nav()
        self._after_change()
        return True

    def _adopt_notebook(self, nb: dict[str, Any]) -> None:
        """Show another notebook. Nothing of the one before may stay behind."""
        self._section_keys.clear()
        self._old_protected.clear()
        self._collapsed_parents.clear()
        nb = {**nb, "sections": [dict(s) for s in nb.get("sections") or []]}
        seen: set[str] = set()
        for sec in nb["sections"]:
            if state.is_sealed(sec):  # older versions put a notice in the place of the pages
                sec["pages"] = [p for p in sec.get("pages") or [] if not str(p.get("id") or "").startswith("locked_")]
            elif sec.get("id") in seen:
                sec["id"] = uuid.uuid4().hex[:6]
            seen.add(str(sec.get("id") or ""))
        for sec in list(nb["sections"]):
            if not state.is_sealed(sec) and str(sec.get("password_hash") or "").strip():
                sid = str(sec["id"])
                nb, self._old_protected[sid] = state.take_out(nb, sid, set())
        self._nb = nb
        self._sec_idx = 0
        self._page_idx = 0
        self.search_in.clear()
        self._refresh_nav()
        self._reset_history()

    def _nb_for_file(self) -> dict[str, Any]:
        """The notebook as others may see it: protected sections are encrypted, also those that are open here."""
        nb = self._nb
        for sid in self._unlocked_protected():
            nb, private = state.take_out(nb, sid, self._unlocked_protected())
            sealed = self._section_keys[sid].seal(sid, private)
            nb["sections"] = [{**s, **sealed} if str(s.get("id") or "") == sid else s for s in nb["sections"]]
        for sid, private in self._old_protected.items():
            nb = state.put_back(nb, sid, private)
        return nb

    def toggle_subpages_collapsed(self, parent_page_id: str | None = None) -> bool:
        """Collapse or expand subpages under the active (or specified) top-level page."""
        pid = parent_page_id or str(self._cur_page().get("id") or "")
        if not pid:
            return False
        if pid in self._collapsed_parents:
            self._collapsed_parents.discard(pid)
            collapsed = False
        else:
            self._collapsed_parents.add(pid)
            collapsed = True
        self._refresh_nav()
        return collapsed

    def save_page_version(self, author: str = "HMS-ENOTE") -> dict[str, Any]:
        """Capture a persisted OneNote 16 Page Version snapshot inside the active page."""
        if self._read_only or self.is_section_locked(self._sec_idx):
            return {}
        pg = self._cur_page()
        snap = {
            "id": f"v_{uuid.uuid4().hex[:6]}",
            "saved_at": _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "author": author,
            "title": str(pg.get("title") or ""),
            "blocks": copy.deepcopy(pg.get("blocks") or []),
        }
        vers = pg.setdefault("versions", [])
        vers.insert(0, snap)
        del vers[25:]
        self._refresh_nav()
        self._on_mutated()
        self.status_left.setText(
            tr(f"Đã lưu bản chụp trang ({len(vers)} phiên bản)", f"Saved page version ({len(vers)} total)", f"페이지 버전 저장됨 (총 {len(vers)}개)", lang=self._lang)
        )
        return snap

    def restore_page_version(self, version_ref: int | str) -> bool:
        """Restore active page from either a numeric index (R16 ``versions``) or string ``version_id`` (R23 ``version_history``)."""
        if self._read_only or self.is_current_page_locked() or self.is_section_locked(self._sec_idx):
            return False
        pg = self._cur_page()
        chosen: dict[str, Any] | None = None
        if isinstance(version_ref, int) and not isinstance(version_ref, bool):
            vers = pg.get("versions") or []
            if 0 <= version_ref < len(vers):
                chosen = copy.deepcopy(vers[version_ref])
            else:
                hist = pg.get("version_history") or []
                if 0 <= version_ref < len(hist):
                    chosen = copy.deepcopy(hist[version_ref])
        else:
            ref_s = str(version_ref)
            hist = pg.get("version_history") or []
            chosen = next((copy.deepcopy(v) for v in hist if str(v.get("version_id")) == ref_s), None)
            if chosen is None:
                vers = pg.get("versions") or []
                chosen = next((copy.deepcopy(v) for v in vers if str(v.get("id")) == ref_s), None)
        if chosen is None:
            return False
        self._push_nb_undo()
        pg["title"] = str(chosen.get("title") or pg.get("title") or "")
        pg["blocks"] = copy.deepcopy(chosen.get("blocks") or [])
        if "strokes" in chosen:
            pg["strokes"] = copy.deepcopy(chosen.get("strokes") or [])
        if "shapes" in chosen:
            pg["shapes"] = copy.deepcopy(chosen.get("shapes") or [])
        self._refresh_nav()
        self._on_mutated()
        return True

    def _page_versions_dialog(self) -> None:
        l = self._lang
        pg = self._cur_page()
        vers = pg.get("versions") or []
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Lịch sử phiên bản trang — HMS-ENOTE", "Page Version History — HMS-ENOTE", "페이지 버전 기록 — HMS-ENOTE", lang=l))
        dlg.resize(480, 320)
        vl = QVBoxLayout(dlg)
        lw = QListWidget(dlg)
        for v in vers:
            lw.addItem(f"{v.get('saved_at', '')}  —  {v.get('title', '')}  ({len(v.get('blocks') or [])} khối)")
        vl.addWidget(lw, 1)
        row = QHBoxLayout()
        b_snap = QPushButton(tr("+ Chụp bản hiện tại", "+ Save Snapshot", "+ 현재 스냅샷 저장", lang=l), dlg)
        b_rest = QPushButton(tr("Khôi phục bản chọn", "Restore Selected", "선택 버전 복원", lang=l), dlg)
        b_rest.setProperty("accent", True)
        b_close = QPushButton(tr("Đóng", "Close", "닫기", lang=l), dlg)

        def _do_snap() -> None:
            self.save_page_version()
            lw.clear()
            for v in self._cur_page().get("versions") or []:
                lw.addItem(f"{v.get('saved_at', '')}  —  {v.get('title', '')}  ({len(v.get('blocks') or [])} khối)")

        def _do_rest() -> None:
            r = lw.currentRow()
            if r >= 0 and self.restore_page_version(r):
                dlg.accept()

        b_snap.clicked.connect(_do_snap)
        b_rest.clicked.connect(_do_rest)
        b_close.clicked.connect(dlg.accept)
        row.addWidget(b_snap)
        row.addWidget(b_rest)
        row.addStretch(1)
        row.addWidget(b_close)
        vl.addLayout(row)
        dlg.exec()

    def attach_file_to_page(self, path: Path) -> dict[str, Any]:
        """Embed an arbitrary file as an OneNote 16 File Attachment Card inside .hnote media."""
        if self._read_only or self.is_current_page_locked() or self.is_section_locked(self._sec_idx):
            return {}
        if not path.is_file():
            return {}
        raw = path.read_bytes()
        safe_name = path.name
        self._push_nb_undo()
        key = self._store_file(safe_name, raw)
        pg = self._cur_page()
        existing_blks = pg.get("blocks") or []
        y_off = max((int(float(b.get("y", 32))) + 170 for b in existing_blks), default=32)
        blk = {
            "id": f"att_{uuid.uuid4().hex[:6]}",
            "x": 36.0,
            "y": float(y_off),
            "w": 360.0,
            "title": f"Tệp đính kèm: {safe_name}",
            "body": "",
            "tag": "",
            "attachment_name": key,
            "attachment_size": len(raw),
        }
        pg.setdefault("blocks", []).append(blk)
        self._refresh_nav()
        self._on_mutated()
        return blk

    def extract_attachment_to(self, attachment_name: str, dest: Path) -> Path | None:
        """Extract an embedded File Attachment Card payload from .hnote media to disk."""
        b64 = (self._nb.get("media") or {}).get(attachment_name)
        if not b64:
            return None
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_bytes(base64.b64decode(b64))
        return dest

    def _extract_attachment_dialog(self, attachment_name: str) -> None:
        p, _ = QFileDialog.getSaveFileName(
            self,
            tr("Lưu tệp đính kèm ra đĩa", "Save Attachment As", "첨부 파일 저장", lang=self._lang),
            attachment_name,
        )
        if p and self.extract_attachment_to(attachment_name, Path(p)):
            self.status_left.setText(tr(f"Đã trích xuất tệp: {Path(p).name}", f"Saved attachment: {Path(p).name}", f"첨부 파일 저장됨: {Path(p).name}", lang=self._lang))

    def serialize_lan_snapshot(self) -> dict[str, Any]:
        return self._nb_for_file()

    # ── Round 19 OneNote 16 Parity: Section Groups, Page Keyword Tags & Markdown Importer ──

    def set_section_group(self, sec_idx: int, group_name: str) -> str:
        """Assign a OneNote 16 Section Group name to ``sec_idx``."""
        secs = self._nb.get("sections") or []
        if self._read_only or not (0 <= int(sec_idx) < len(secs)):
            return ""
        clean = str(group_name or "").strip()
        self._push_nb_undo()
        secs[int(sec_idx)]["section_group"] = clean
        self._refresh_nav()
        self._on_mutated()
        return clean

    def list_section_groups(self) -> dict[str, list[str]]:
        """Return mapping of Section Group name -> list of section titles."""
        groups: dict[str, list[str]] = {}
        for sec in self._nb.get("sections") or []:
            g = str(sec.get("section_group") or "").strip() or "(Mặc định)"
            groups.setdefault(g, []).append(str(sec.get("title") or ""))
        return groups

    def set_page_tags(self, tags: list[str]) -> list[str]:
        """Set searchable page-level keyword tags (persisted in .hnote tags_meta)."""
        if self._read_only:
            return []
        clean = [str(t).strip() for t in tags if str(t).strip()]
        self._push_nb_undo()
        pg = self._cur_page()
        pg["tags_meta"] = clean
        self._on_mutated()
        return clean

    def get_page_tags(self) -> list[str]:
        return list(self._cur_page().get("tags_meta") or [])

    def import_markdown_file(self, md_path: str | Path, *, sec_idx: int | None = None) -> dict[str, Any]:
        """Import a Markdown (.md) document (headings, checklists, tags, tables) as a structured OneNote page."""
        if self._read_only:
            return {}
        src = Path(md_path)
        raw = src.read_text(encoding="utf-8-sig")
        lines = raw.splitlines()
        page_title = src.stem
        tags_meta: list[str] = []
        blocks: list[dict[str, Any]] = []
        cur_title = ""
        cur_body: list[str] = []
        cur_tag = ""
        cur_table: list[list[str]] = []
        y_pos = 32.0

        def _flush() -> None:
            nonlocal cur_title, cur_body, cur_tag, cur_table, y_pos
            if cur_title or cur_body or cur_table:
                blocks.append(
                    {
                        "id": f"md_{uuid.uuid4().hex[:6]}",
                        "x": 36.0,
                        "y": y_pos,
                        "w": 460.0,
                        "title": cur_title or page_title,
                        "body": "\n".join(cur_body).strip(),
                        "tag": cur_tag,
                        "table_rows": cur_table,
                    }
                )
                y_pos += 170.0
            cur_title = ""
            cur_body = []
            cur_tag = ""
            cur_table = []

        for ln in lines:
            s = ln.strip()
            if s.startswith("# ") and page_title == src.stem and not blocks and not cur_body:
                page_title = s[2:].strip() or src.stem
            elif s.lower().startswith("tags:") and not blocks and not cur_body:
                tags_meta = [t.strip() for t in s.split(":", 1)[1].split(",") if t.strip()]
            elif s.startswith("## "):
                _flush()
                hdr = s[3:].strip()
                if hdr.startswith("- [ ] "):
                    cur_tag, hdr = "todo", hdr[6:].strip()
                elif hdr.startswith("- [x] ") or hdr.startswith("- [X] "):
                    cur_tag, hdr = "todo_done", hdr[6:].strip()
                cur_title = hdr
            elif s.startswith("|") and s.endswith("|"):
                cells = [c.strip() for c in s.strip("|").split("|")]
                if not all(set(c) <= {"-", ":", " "} for c in cells):
                    cur_table.append(cells)
            elif s.startswith("- [ ] "):
                if not cur_tag:
                    cur_tag = "todo"
                cur_body.append(f"[ ] {s[6:]}")
            elif s.startswith("- [x] ") or s.startswith("- [X] "):
                if not cur_tag:
                    cur_tag = "todo_done"
                cur_body.append(f"[x] {s[6:]}")
            elif s:
                cur_body.append(ln)
        _flush()
        if not blocks:
            blocks.append({"id": f"md_{uuid.uuid4().hex[:6]}", "x": 36.0, "y": 32.0, "w": 460.0, "title": page_title, "body": raw.strip(), "tag": ""})
        now_s = _dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        new_pg: dict[str, Any] = {
            "id": uuid.uuid4().hex[:6],
            "title": page_title,
            "created_at": now_s,
            "updated_at": now_s,
            "level": 0,
            "tags_meta": tags_meta,
            "blocks": blocks,
            "ink_strokes": [],
        }
        self._push_nb_undo()
        secs = self._nb.get("sections") or []
        si = self._sec_idx if sec_idx is None else max(0, min(len(secs) - 1, int(sec_idx)))
        pages = secs[si].setdefault("pages", [])
        pages.append(new_pg)
        self._sec_idx = si
        self._page_idx = len(pages) - 1
        self._refresh_nav()
        self._on_mutated()
        return new_pg

    # ── Round 20 OneNote 16 Parity: Wiki Backlinks, Static HTML Wiki Export & Notebook Stats ──

    def insert_wiki_link(self, target_title: str, *, note_text: str = "") -> dict[str, Any]:
        """Insert a OneNote/Wiki [[Page Title]] block linking to another page in the notebook."""
        if self._read_only:
            return {}
        clean = str(target_title or "").strip()
        if not clean:
            return {}
        self._push_nb_undo()
        pg = self._cur_page()
        blks = pg.setdefault("blocks", [])
        y_pos = 36.0 + len(blks) * 140.0
        target_uri = ""
        for si, sec in enumerate(self._nb.get("sections") or []):
            for pi, cand in enumerate(sec.get("pages") or []):
                if str(cand.get("title") or "").strip().lower() == clean.lower():
                    target_uri = self.get_page_internal_link(si, pi)
                    break
            if target_uri:
                break
        body = f"Liên kết nhanh: [[{clean}]]" + (f"\n{note_text.strip()}" if note_text.strip() else "")
        blk: dict[str, Any] = {
            "id": f"wl_{uuid.uuid4().hex[:6]}",
            "x": 36.0,
            "y": y_pos,
            "w": 420.0,
            "title": f"Tham chiếu → {clean}",
            "body": body,
            "tag": "",
            "link_url": target_uri,
        }
        blks.append(blk)
        self.canvas.set_page(pg, self._nb.get("media") or {})
        self._on_mutated()
        return blk

    def find_backlinks(self, page_id: str | None = None) -> list[dict[str, Any]]:
        """Find every page across all sections referencing ``page_id`` (or active page) via [[Title]] or hms-note:// URI."""
        pid = str(page_id or self._cur_page().get("id") or "").strip()
        if not pid:
            return []
        raw = hms_office_core.onote_find_backlinks_json(json.dumps(self._nb, ensure_ascii=False), pid)
        return list(json.loads(raw))

    def export_html_notebook(self, dest_dir: str | Path) -> Path:
        """Export the entire multi-section notebook into a clean linked static HTML wiki with sidebar."""
        import html as _html

        root = Path(dest_dir)
        root.mkdir(parents=True, exist_ok=True)
        secs = self._nb.get("sections") or []
        title_to_file: dict[str, str] = {}
        page_entries: list[tuple[str, str, dict[str, Any], str]] = []
        for si, sec in enumerate(secs):
            sec_title = str(sec.get("title") or f"Section {si + 1}")
            sec_col = str(sec.get("color") or "#4D7C0F")
            for pi, pg in enumerate(sec.get("pages") or []):
                pid = re.sub(r"[^A-Za-z0-9_-]+", "_", str(pg.get("id") or f"s{si}_p{pi}"))
                fname = f"page_{pid}.html"
                ptitle = str(pg.get("title") or f"Page {pi + 1}")
                title_to_file[ptitle.lower()] = fname
                page_entries.append((sec_title, sec_col, pg, fname))

        nav_items: list[str] = []
        last_sec = None
        for sec_title, sec_col, pg, fname in page_entries:
            if sec_title != last_sec:
                nav_items.append(f"<div class=\"sec\" style=\"border-left:4px solid {_html.escape(sec_col)};\">{_html.escape(sec_title)}</div>")
                last_sec = sec_title
            nav_items.append(f"<a class=\"pg\" href=\"{_html.escape(fname)}\">{_html.escape(str(pg.get('title') or 'Untitled'))}</a>")
        nav_html = "\n".join(nav_items)

        def _render_wiki_text(text: str) -> str:
            esc = _html.escape(text)
            def _repl(m: re.Match[str]) -> str:
                inner = m.group(1)
                href = title_to_file.get(inner.strip().lower())
                if href:
                    return f"<a class=\"wiki\" href=\"{_html.escape(href)}\">{inner}</a>"
                return f"<span class=\"wiki-missing\">[[{inner}]]</span>"
            return re.sub(r"\[\[([^\]]+)\]\]", _repl, esc).replace("\n", "<br>")

        css = (
            "body{margin:0;font-family:'Segoe UI',sans-serif;display:flex;min-height:100vh;background:#F8FAFC;color:#0F172A;}"
            "aside{width:250px;background:#FFFFFF;border-right:1px solid #E2E8F0;padding:16px;box-sizing:border-box;}"
            "aside h2{color:#4D7C0F;font-size:16px;margin:0 0 12px;}"
            "aside .sec{font-weight:700;font-size:13px;padding:4px 8px;margin-top:12px;color:#334155;}"
            "aside a.pg{display:block;padding:5px 10px;color:#1E293B;text-decoration:none;border-radius:4px;font-size:13px;}"
            "aside a.pg:hover{background:#ECFCCB;color:#4D7C0F;}"
            "main{flex:1;padding:28px 36px;max-width:880px;}"
            "h1{color:#4D7C0F;margin-top:0;border-bottom:2px solid #D9F99D;padding-bottom:8px;}"
            ".card{background:#FFF;border:1px solid #E2E8F0;border-radius:8px;padding:14px 18px;margin-bottom:14px;}"
            ".card h3{margin:0 0 6px;font-size:15px;color:#1E293B;}"
            "a.wiki{color:#4D7C0F;font-weight:600;text-decoration:underline;}"
            ".tags{margin-bottom:12px;}.tag{display:inline-block;background:#ECFCCB;color:#3F6212;padding:2px 8px;border-radius:10px;font-size:12px;margin-right:6px;}"
        )
        nb_title = str(self._nb.get("title") or "HMS-ENOTE Notebook")
        for sec_title, _col, pg, fname in page_entries:
            cards: list[str] = []
            for blk in pg.get("blocks") or []:
                bt = _html.escape(str(blk.get("title") or ""))
                bb = _render_wiki_text(str(blk.get("body") or ""))
                cards.append(f"<div class=\"card\">{f'<h3>{bt}</h3>' if bt else ''}<div>{bb}</div></div>")
            tags = [f"<span class=\"tag\">#{_html.escape(str(t))}</span>" for t in (pg.get("tags_meta") or [])]
            tags_html = f"<div class=\"tags\">{''.join(tags)}</div>" if tags else ""
            doc = (
                f"<!DOCTYPE html><html lang=\"vi\"><head><meta charset=\"utf-8\">"
                f"<title>{_html.escape(str(pg.get('title') or nb_title))}</title><style>{css}</style></head><body>"
                f"<aside><h2>{_html.escape(nb_title)}</h2>{nav_html}</aside>"
                f"<main><h1>{_html.escape(str(pg.get('title') or 'Untitled'))}</h1>{tags_html}{''.join(cards)}</main>"
                f"</body></html>\n"
            )
            (root / fname).write_text(doc, encoding="utf-8")
        first_href = page_entries[0][3] if page_entries else ""
        index_html = (
            f"<!DOCTYPE html><html lang=\"vi\"><head><meta charset=\"utf-8\"><title>{_html.escape(nb_title)}</title><style>{css}</style></head><body>"
            f"<aside><h2>{_html.escape(nb_title)}</h2>{nav_html}</aside>"
            f"<main><h1>{_html.escape(nb_title)}</h1><p>Tổng số phân mục: {len(secs)} | Tổng số trang: {len(page_entries)}.</p>"
            f"{f'<p><a class=\"wiki\" href=\"{_html.escape(first_href)}\">Mở trang đầu tiên →</a></p>' if first_href else ''}"
            f"</main></body></html>\n"
        )
        idx_path = root / "index.html"
        idx_path.write_text(index_html, encoding="utf-8")
        return idx_path

    def get_notebook_stats(self) -> dict[str, int]:
        """Compute full notebook metrics (sections, pages, blocks, words, ink strokes, attachments, audio)."""
        secs = self._nb.get("sections") or []
        pages = 0
        blocks = 0
        words = 0
        ink_strokes = 0
        attachments = 0
        audio_notes = 0
        for sec in secs:
            for pg in sec.get("pages") or []:
                pages += 1
                ink_strokes += len(pg.get("ink_strokes") or [])
                for blk in pg.get("blocks") or []:
                    blocks += 1
                    txt = f"{blk.get('title', '')} {blk.get('body', '')}"
                    words += len(txt.split())
                    if blk.get("attachment_name"):
                        attachments += 1
                    if blk.get("audio_name"):
                        audio_notes += 1
        return {
            "sections": len(secs),
            "pages": pages,
            "blocks": blocks,
            "words": words,
            "ink_strokes": ink_strokes,
            "attachments": attachments,
            "audio_notes": audio_notes,
        }

    # ── Round 21 OneNote 16 Parity: Safe Inline Math Calculator, Notebook Find/Replace, Meeting Notes & TOC Outline ──

    @staticmethod
    def _safe_eval_math_expr(expr: str) -> float:
        import ast
        import math as _m
        import operator as _op

        clean = str(expr or "").strip().replace("^", "**").replace("×", "*").replace("÷", "/")
        if not clean or len(clean) > 160:
            raise ValueError("Invalid math expression length")
        tree = ast.parse(clean, mode="eval")
        bin_ops = {
            ast.Add: _op.add,
            ast.Sub: _op.sub,
            ast.Mult: _op.mul,
            ast.Div: _op.truediv,
            ast.FloorDiv: _op.floordiv,
            ast.Mod: _op.mod,
            ast.Pow: _op.pow,
        }
        un_ops = {ast.UAdd: _op.pos, ast.USub: _op.neg}
        funcs = {
            "sqrt": _m.sqrt,
            "abs": abs,
            "round": round,
            "sin": _m.sin,
            "cos": _m.cos,
            "tan": _m.tan,
            "log": _m.log,
            "log10": _m.log10,
            "pow": pow,
        }
        consts = {"pi": _m.pi, "e": _m.e}

        def _eval(node: ast.AST) -> float:
            if isinstance(node, ast.Expression):
                return _eval(node.body)
            if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)) and not isinstance(node.value, bool):
                return float(node.value)
            if isinstance(node, ast.Name) and node.id in consts:
                return float(consts[node.id])
            if isinstance(node, ast.UnaryOp) and type(node.op) in un_ops:
                return float(un_ops[type(node.op)](_eval(node.operand)))
            if isinstance(node, ast.BinOp) and type(node.op) in bin_ops:
                lv = _eval(node.left)
                rv = _eval(node.right)
                if isinstance(node.op, ast.Pow) and abs(rv) > 100:
                    raise ValueError("Exponent too large")
                return float(bin_ops[type(node.op)](lv, rv))
            if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in funcs:
                args = [_eval(a) for a in node.args]
                return float(funcs[node.func.id](*args))
            raise ValueError(f"Unsupported syntax node: {type(node).__name__}")

        res = _eval(tree)
        if not _m.isfinite(res):
            raise ValueError("Non-finite result")
        return res

    def evaluate_inline_math(self, page: dict[str, Any] | None = None) -> list[dict[str, Any]]:
        """OneNote 16 Inline Calculator: safely evaluate lines ending with '=' (e.g. '125 * 4.5 + 30 =') using AST."""
        if self._read_only:
            return []
        pg = page if page is not None else self._cur_page()
        evaluated: list[dict[str, Any]] = []
        changed = False
        pending_updates: list[tuple[dict[str, Any], str]] = []
        for blk in pg.get("blocks") or []:
            body = str(blk.get("body") or "")
            if "=" not in body:
                continue
            new_lines: list[str] = []
            blk_changed = False
            for ln in body.splitlines():
                stripped = ln.rstrip()
                if stripped.endswith("=") and not stripped.endswith("=="):
                    expr_part = stripped[:-1].strip()
                    if expr_part:
                        try:
                            val = self._safe_eval_math_expr(expr_part)
                            fmt = str(int(round(val))) if abs(val - round(val)) < 1e-9 else f"{val:.6g}"
                            new_lines.append(f"{stripped} {fmt}")
                            evaluated.append({"expr": expr_part, "result": val, "formatted": fmt})
                            blk_changed = True
                            continue
                        except Exception:
                            pass
                new_lines.append(ln)
            if blk_changed:
                pending_updates.append((blk, "\n".join(new_lines)))
                changed = True
        if changed:
            self._push_nb_undo()
            for blk, new_body in pending_updates:
                blk["body"] = new_body
            self.canvas.set_page(pg, self._nb.get("media") or {})
            self._on_mutated()
            self.status_left.setText(f"Evaluated {len(evaluated)} inline math expression(s)")
        return evaluated

    def find_and_replace_notebook(
        self,
        needle: str,
        replacement: str,
        *,
        case_sensitive: bool = False,
    ) -> dict[str, int]:
        """Atomically find and replace text across all sections, page titles, and note blocks with Undo support."""
        if self._read_only or not needle:
            return {"replacements": 0, "pages_touched": 0}
        flags = 0 if case_sensitive else re.IGNORECASE
        pat = re.compile(re.escape(needle), flags)

        def put(text: Any) -> tuple[str, int]:
            return pat.subn(lambda _m: replacement, str(text or ""))

        pages = [p for i, sec in enumerate(self._nb.get("sections") or []) if not self.is_section_locked(i) for p in sec.get("pages") or [] if not p.get("locked")]
        cells = lambda b: [c for row in b.get("table_rows") or [] for c in row]  # noqa: E731
        if not any(pat.search(str(t or "")) for p in pages for t in [p.get("title"), *(x for b in p.get("blocks") or [] for x in (b.get("title"), b.get("body"), *cells(b)))]):
            return {"replacements": 0, "pages_touched": 0}  # and no step of undo
        self._push_nb_undo()
        total_repl = 0
        pages_touched = 0
        for pg in pages:
            hits = 0
            for part in (pg, *(pg.get("blocks") or [])):
                for k in ("title", "body"):
                    if part.get(k):
                        part[k], n = put(part[k])
                        hits += n
                for row in part.get("table_rows") or []:
                    for c, cell in enumerate(row):
                        row[c], n = put(cell)
                        hits += n
            total_repl += hits
            pages_touched += hits > 0
        self._refresh_nav()
        self._on_mutated()
        self.status_left.setText(
            tr(f"Đã thay {total_repl} chỗ trên {pages_touched} trang", f"Replaced {total_repl} match(es) across {pages_touched} page(s)", f"{pages_touched}개 페이지에서 {total_repl}개를 바꿨습니다", lang=self._lang)
        )
        return {"replacements": total_repl, "pages_touched": pages_touched}

    def insert_meeting_notes_page(
        self,
        title: str,
        date_str: str,
        attendees: list[str],
        agenda: list[str],
    ) -> dict[str, Any]:
        """Insert a structured OneNote 16 Meeting Details page (date, attendees checklist, agenda & action items)."""
        if self._read_only:
            return {}
        self._push_nb_undo()
        att_lines = "\n".join(f"☑ {str(a).strip()}" for a in (attendees or []) if str(a).strip()) or "☐ (Chưa liệt kê)"
        ag_lines = "\n".join(f"{i}. {str(it).strip()}" for i, it in enumerate((agenda or []), 1) if str(it).strip()) or "1. Nội dung trao đổi"
        pg: dict[str, Any] = {
            "id": f"mtg_{uuid.uuid4().hex[:6]}",
            "title": str(title or "Biên bản họp").strip(),
            "created_at": str(date_str or _dt.datetime.now().strftime("%Y-%m-%d %H:%M")).strip(),
            "level": 0,
            "tags_meta": ["meeting"],
            "blocks": [
                {
                    "id": f"mb1_{uuid.uuid4().hex[:5]}",
                    "x": 36.0,
                    "y": 24.0,
                    "w": 490.0,
                    "title": "Thông tin cuộc họp",
                    "body": f"Thời gian: {str(date_str or '').strip()}\nThành phần tham dự:\n{att_lines}",
                    "tag": "important",
                },
                {
                    "id": f"mb2_{uuid.uuid4().hex[:5]}",
                    "x": 36.0,
                    "y": 195.0,
                    "w": 490.0,
                    "title": "Chương trình nghị sự & Hành động",
                    "body": ag_lines,
                    "tag": "todo",
                },
            ],
            "ink_strokes": [],
        }
        sec = self._cur_section()
        sec.setdefault("pages", []).append(pg)
        self._page_idx = len(sec["pages"]) - 1
        self._refresh_nav()
        self._on_mutated()
        return pg

    def export_toc_outline_md(self, dest: str | Path | None = None) -> str:
        """Generate a hierarchical Markdown Table of Contents outline across all notebook sections & pages."""
        nb_title = str(self._nb.get("title") or "HMS-ENOTE Notebook")
        lines = [f"# {nb_title} — Mục lục tổng quan", ""]
        for si, sec in enumerate(self._nb.get("sections") or [], start=1):
            lines.append(f"## {si}. {sec.get('title') or f'Section {si}'}")
            for pg in sec.get("pages") or []:
                lvl = max(0, min(2, int(pg.get("level") or 0)))
                indent = "  " * lvl
                ptitle = str(pg.get("title") or "Untitled")
                tags = pg.get("tags_meta") or []
                tag_sfx = ("  " + " ".join(f"`#{t}`" for t in tags)) if tags else ""
                lines.append(f"{indent}- [[{ptitle}]]{tag_sfx}")
            lines.append("")
        md = "\n".join(lines)
        if dest is not None:
            out_p = Path(dest)
            out_p.parent.mkdir(parents=True, exist_ok=True)
            out_p.write_text(md, encoding="utf-8")
        return md

    # ── Round 22 OneNote 16 Parity: Embedded Table Blocks, Global To-Do Dashboard, Section Merge & Integrity Check ──

    def insert_table_block(
        self,
        title: str,
        rows: list[list[str]],
        *,
        x: float = 36.0,
        y: float = 480.0,
        w: float = 490.0,
    ) -> dict[str, Any]:
        """Insert a OneNote 16 structured Table Block onto the current page canvas (persisted in .hnote)."""
        if self._read_only or not rows:
            return {}
        clean_rows = [[str(c or "") for c in r] for r in rows]
        self._push_nb_undo()
        blk: dict[str, Any] = {
            "id": f"tbl_{uuid.uuid4().hex[:6]}",
            "x": float(x),
            "y": float(y),
            "w": max(240.0, float(w)),
            "title": str(title or "Bảng dữ liệu").strip(),
            "body": "",
            "tag": "",
            "table_rows": clean_rows,
        }
        self._cur_page().setdefault("blocks", []).append(blk)
        self._refresh_nav()
        self._on_mutated()
        return blk

    def update_table_block_cell(self, block_id: str, row_idx: int, col_idx: int, value: str) -> bool:
        """Update a cell inside an embedded OneNote table block with Undo support."""
        if self._read_only:
            return False
        for blk in self._cur_page().get("blocks") or []:
            if blk.get("id") == block_id and isinstance(blk.get("table_rows"), list):
                trows = blk["table_rows"]
                if 0 <= row_idx < len(trows) and 0 <= col_idx < len(trows[row_idx]):
                    self._push_nb_undo()
                    trows[row_idx][col_idx] = str(value)
                    self._refresh_nav()
                    self._on_mutated()
                    return True
        return False

    def export_table_block_csv(self, block_id: str, dest: str | Path) -> Path:
        """Export an embedded OneNote table block to UTF-8 CSV."""
        import csv as _csv

        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        for blk in self._cur_page().get("blocks") or []:
            if blk.get("id") == block_id and isinstance(blk.get("table_rows"), list):
                with out_p.open("w", encoding="utf-8-sig", newline="") as fh:
                    writer = _csv.writer(fh)
                    for row in blk["table_rows"]:
                        writer.writerow([str(c) for c in row])
                return out_p
        raise ValueError(f"Không tìm thấy khối bảng: {block_id!r}")

    def list_all_todo_items(self) -> dict[str, Any]:
        """Aggregate every ☐/☑ checklist action item across all sections and pages into a To-Do Dashboard."""
        items: list[dict[str, Any]] = []
        for si, sec in enumerate(self._nb.get("sections") or []):
            for pi, pg in enumerate(sec.get("pages") or []):
                for blk in pg.get("blocks") or []:
                    lines = str(blk.get("body") or "").splitlines()
                    for li, ln in enumerate(lines):
                        s = ln.strip()
                        if s.startswith(("☐ ", "☑ ", "[ ] ", "[x] ", "[X] ")):
                            done = s.startswith(("☑ ", "[x] ", "[X] "))
                            label = s[2:].strip() if s[0] in ("☐", "☑") else s[4:].strip()
                            items.append(
                                {
                                    "sec_idx": si,
                                    "section_title": str(sec.get("title") or ""),
                                    "page_idx": pi,
                                    "page_id": str(pg.get("id") or ""),
                                    "page_title": str(pg.get("title") or ""),
                                    "block_id": str(blk.get("id") or ""),
                                    "line_idx": li,
                                    "done": done,
                                    "text": label,
                                }
                            )
        done_cnt = sum(1 for it in items if it["done"])
        total = len(items)
        return {
            "total": total,
            "completed": done_cnt,
            "pending": total - done_cnt,
            "completion_pct": round((done_cnt / total) * 100.0, 1) if total else 0.0,
            "items": items,
        }

    def toggle_todo_item(self, page_id: str, block_id: str, line_idx: int) -> bool:
        """Toggle a specific ☐/☑ checklist line anywhere in the notebook with Undo support."""
        if self._read_only:
            return False
        for sec in self._nb.get("sections") or []:
            for pg in sec.get("pages") or []:
                if str(pg.get("id") or "") != page_id:
                    continue
                for blk in pg.get("blocks") or []:
                    if str(blk.get("id") or "") != block_id:
                        continue
                    lines = str(blk.get("body") or "").splitlines()
                    if not (0 <= line_idx < len(lines)):
                        return False
                    ln = lines[line_idx]
                    self._push_nb_undo()
                    if "☐" in ln:
                        lines[line_idx] = ln.replace("☐", "☑", 1)
                    elif "☑" in ln:
                        lines[line_idx] = ln.replace("☑", "☐", 1)
                    elif "[ ]" in ln:
                        lines[line_idx] = ln.replace("[ ]", "[x]", 1)
                    elif "[x]" in ln or "[X]" in ln:
                        lines[line_idx] = re.sub(r"\[[xX]\]", "[ ]", ln, count=1)
                    else:
                        return False
                    blk["body"] = "\n".join(lines)
                    self._refresh_nav()
                    self._on_mutated()
                    return True
        return False

    def merge_sections(self, source_sec_idx: int, target_sec_idx: int) -> int:
        """Merge all pages from ``source_sec_idx`` into ``target_sec_idx`` and remove the source section (Undoable)."""
        secs = self._nb.get("sections") or []
        if self._read_only or source_sec_idx == target_sec_idx:
            return 0
        if not (0 <= source_sec_idx < len(secs)) or not (0 <= target_sec_idx < len(secs)):
            return 0
        if self.is_section_locked(source_sec_idx) or self.is_section_locked(target_sec_idx):
            return 0
        self._push_nb_undo()
        moved_pages = list(secs[source_sec_idx].get("pages") or [])
        secs[target_sec_idx].setdefault("pages", []).extend(moved_pages)
        secs.pop(source_sec_idx)
        self._sec_idx = target_sec_idx - (1 if source_sec_idx < target_sec_idx else 0)
        self._page_idx = max(0, len(secs[self._sec_idx].get("pages") or []) - 1)
        self._refresh_nav()
        self._on_mutated()
        return len(moved_pages)

    def verify_notebook_integrity(self) -> dict[str, Any]:
        """Audit notebook health: broken [[wiki links]], duplicate page IDs, and orphaned media keys."""
        all_titles: set[str] = set()
        seen_ids: set[str] = set()
        dup_ids: list[str] = []
        used_media: set[str] = set()
        wiki_refs: list[tuple[str, str]] = []
        for sec in self._nb.get("sections") or []:
            for pg in sec.get("pages") or []:
                pid = str(pg.get("id") or "")
                if pid in seen_ids:
                    dup_ids.append(pid)
                seen_ids.add(pid)
                pt = str(pg.get("title") or "").strip()
                if pt:
                    all_titles.add(pt.lower())
                for blk in pg.get("blocks") or []:
                    for mk in ("image_name", "attachment_name", "audio_name"):
                        mv = str(blk.get(mk) or "").strip()
                        if mv:
                            used_media.add(mv)
                    for m in re.finditer(r"\[\[([^\[\]]+)\]\]", f"{blk.get('title', '')}\n{blk.get('body', '')}"):
                        wiki_refs.append((pt, m.group(1).strip()))
        broken_links = [{"source_page": src, "target": tgt} for src, tgt in wiki_refs if tgt.lower() not in all_titles]
        orphaned_media = sorted(set((self._nb.get("media") or {}).keys()) - used_media)
        return {
            "healthy": not broken_links and not dup_ids and not orphaned_media,
            "broken_wiki_links": broken_links,
            "duplicate_page_ids": dup_ids,
            "orphaned_media": orphaned_media,
        }

    # ── Round 23 OneNote 16 Parity: Page Version History & File Attachment Block ──

    def snapshot_page_version(self, label: str = "") -> dict[str, Any]:
        """OneNote 16 Page Versions: capture an immutable snapshot of the current page for later restore."""
        from datetime import datetime as _dt

        pg = self._cur_page()
        ver_id = f"v_{uuid.uuid4().hex[:8]}"
        snap = {
            "version_id": ver_id,
            "label": str(label or "").strip() or _dt.now().strftime("Snapshot %Y-%m-%d %H:%M:%S"),
            "captured_at": _dt.now().strftime("%Y-%m-%dT%H:%M:%S"),
            "title": str(pg.get("title") or ""),
            "blocks": json.loads(json.dumps(pg.get("blocks") or [])),
            "strokes": json.loads(json.dumps(pg.get("strokes") or [])),
            "shapes": json.loads(json.dumps(pg.get("shapes") or [])),
        }
        hist = pg.setdefault("version_history", [])
        hist.append(snap)
        if len(hist) > 20:
            del hist[:-20]
        self._on_mutated()
        return {"version_id": ver_id, "label": snap["label"], "count": len(hist)}

    def list_page_versions(self) -> list[dict[str, Any]]:
        pg = self._cur_page()
        return [
            {
                "version_id": str(v.get("version_id") or ""),
                "label": str(v.get("label") or ""),
                "captured_at": str(v.get("captured_at") or ""),
                "title": str(v.get("title") or ""),
                "block_count": len(v.get("blocks") or []),
            }
            for v in (pg.get("version_history") or [])
        ]

    def insert_attachment_block(self, file_path: str | Path, title: str = "") -> dict[str, Any]:
        """Embed an arbitrary file attachment with SHA-256 integrity hash into the active notebook page."""
        import hashlib

        p = Path(file_path)
        raw = p.read_bytes()
        sha = hashlib.sha256(raw).hexdigest()[:16]
        self._push_nb_undo()
        key = self._store_file(p.name, raw)
        pg = self._cur_page()
        blks = pg.setdefault("blocks", [])
        y_pos = max((float(b.get("y", 40.0)) + 205.0 for b in blks), default=40.0)
        blk = {
            "id": uuid.uuid4().hex[:6],
            "x": 40.0,
            "y": y_pos,
            "w": 380.0,
            "title": str(title or "").strip() or f"Tệp đính kèm: {p.name}",
            "body": f"Kích thước: {len(raw):,} bytes | SHA-256: {sha}",
            "tag": "",
            "attachment_name": key,
            "attachment_size": len(raw),
            "attachment_sha256": sha,
            "attachment_bytes": len(raw),
        }
        blks.append(blk)
        self._refresh_nav()
        self._on_mutated()
        return blk

    # ── Round 24 OneNote 16 Parity: Custom Page Templates, Find by Author / Recent Edits & Obsidian Markdown YAML ──

    def save_custom_page_template(self, name: str, description: str = "") -> dict[str, Any]:
        """Save the active page's layout, background, rule lines & blocks as a reusable custom Page Template (.hnote)."""
        nm = str(name or "").strip()
        if self._read_only or not nm:
            return {}
        pg = self._cur_page()
        tpl: dict[str, Any] = {
            "id": f"tpl_{uuid.uuid4().hex[:6]}",
            "name": nm,
            "description": str(description or "").strip(),
            "bg_color": str(pg.get("bg_color") or ""),
            "rule_lines": str(pg.get("rule_lines") or ""),
            "blocks": copy.deepcopy(pg.get("blocks") or []),
        }
        self._push_nb_undo()
        templates = self._nb.setdefault("templates", [])
        templates.append(tpl)
        self._on_mutated()
        return tpl

    def list_custom_page_templates(self) -> list[dict[str, Any]]:
        """List all custom Page Templates stored in this notebook."""
        return [
            {
                "id": str(t.get("id") or ""),
                "name": str(t.get("name") or ""),
                "description": str(t.get("description") or ""),
                "bg_color": str(t.get("bg_color") or ""),
                "rule_lines": str(t.get("rule_lines") or ""),
                "block_count": len(t.get("blocks") or []),
            }
            for t in (self._nb.get("templates") or [])
        ]

    def apply_custom_page_template(self, template_id: str, *, title: str = "") -> dict[str, Any]:
        """Create a new page in the active section cloned from custom template ``template_id``."""
        if self._read_only:
            return {}
        tpl = next((t for t in (self._nb.get("templates") or []) if str(t.get("id") or "") == str(template_id)), None)
        if tpl is None:
            return {}
        now_s = _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S")
        cloned_blocks = copy.deepcopy(tpl.get("blocks") or [])
        for b in cloned_blocks:
            b["id"] = uuid.uuid4().hex[:6]
        pg: dict[str, Any] = {
            "id": uuid.uuid4().hex[:6],
            "title": str(title or tpl.get("name") or "New Page").strip(),
            "created_at": now_s[:16].replace("T", " "),
            "modified_at": now_s,
            "author": str(self._cur_page().get("author") or "HMS User"),
            "level": 0,
            "bg_color": str(tpl.get("bg_color") or ""),
            "rule_lines": str(tpl.get("rule_lines") or ""),
            "blocks": cloned_blocks,
            "ink_strokes": [],
        }
        self._push_nb_undo()
        sec = self._cur_section()
        sec.setdefault("pages", []).append(pg)
        self._page_idx = len(sec["pages"]) - 1
        self._refresh_nav()
        self._on_mutated()
        return pg

    def set_section_default_template(self, template_id: str, sec_idx: int | None = None) -> str:
        """Assign a custom Page Template ID as the default template for a section."""
        secs = self._nb.get("sections") or []
        idx = self._sec_idx if sec_idx is None else int(sec_idx)
        if self._read_only or not (0 <= idx < len(secs)):
            return ""
        self._push_nb_undo()
        secs[idx]["default_template_id"] = str(template_id or "").strip()
        self._on_mutated()
        return str(secs[idx]["default_template_id"])

    def set_page_author(self, author: str, modified_at: str | None = None) -> dict[str, str]:
        """Set OneNote 16 page author & ISO-8601 modification timestamp for Find by Author / Recent Edits."""
        pg = self._cur_page()
        if not self._read_only:
            pg["author"] = str(author or "").strip()
            pg["modified_at"] = str(modified_at or _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S")).strip()
            self._on_mutated()
        return {"author": str(pg.get("author") or ""), "modified_at": str(pg.get("modified_at") or "")}

    def list_pages_by_author(self, author: str) -> list[dict[str, Any]]:
        """OneNote 16 History -> Find by Author across all notebook sections."""
        needle = str(author or "").strip().casefold()
        if not needle:
            return []
        hits: list[dict[str, Any]] = []
        for si, sec in enumerate(self._nb.get("sections") or []):
            for pi, pg in enumerate(sec.get("pages") or []):
                au = str(pg.get("author") or "").strip()
                if needle in au.casefold():
                    hits.append(
                        {
                            "sec_idx": si,
                            "section": str(sec.get("title") or ""),
                            "page_idx": pi,
                            "page_id": str(pg.get("id") or ""),
                            "title": str(pg.get("title") or ""),
                            "author": au,
                            "modified_at": str(pg.get("modified_at") or pg.get("updated_at") or pg.get("created_at") or ""),
                        }
                    )
        return hits

    def get_recent_edits(self, days: int = 7, *, now_iso: str | None = None) -> list[dict[str, Any]]:
        """OneNote 16 History -> Recent Edits returning pages modified within the last ``days`` days sorted newest-first."""
        try:
            ref = _dt.datetime.fromisoformat(str(now_iso).replace(" ", "T")) if now_iso else _dt.datetime.now()
        except Exception:
            ref = _dt.datetime.now()
        cutoff = ref - _dt.timedelta(days=max(0, int(days)))
        hits: list[dict[str, Any]] = []
        for si, sec in enumerate(self._nb.get("sections") or []):
            for pi, pg in enumerate(sec.get("pages") or []):
                ts_raw = str(pg.get("modified_at") or pg.get("updated_at") or pg.get("created_at") or "").strip()
                if not ts_raw:
                    continue
                try:
                    dt_val = _dt.datetime.fromisoformat(ts_raw.replace(" ", "T"))
                except Exception:
                    continue
                if dt_val >= cutoff:
                    hits.append(
                        {
                            "sec_idx": si,
                            "section": str(sec.get("title") or ""),
                            "page_idx": pi,
                            "page_id": str(pg.get("id") or ""),
                            "title": str(pg.get("title") or ""),
                            "author": str(pg.get("author") or ""),
                            "modified_at": ts_raw,
                        }
                    )
        hits.sort(key=lambda r: str(r["modified_at"]), reverse=True)
        return hits

    def export_page_markdown_frontmatter(self, dest: str | Path | None = None) -> str:
        """Export active page as Obsidian-compatible Markdown with YAML frontmatter, headings, checklists & GFM tables."""
        pg = self._cur_page()
        title = str(pg.get("title") or "Untitled").strip()
        author = str(pg.get("author") or "").strip()
        created = str(pg.get("created_at") or "").strip()
        modified = str(pg.get("modified_at") or "").strip()
        tags = [str(t).strip() for t in (pg.get("tags_meta") or []) if str(t).strip()]
        lines: list[str] = [
            "---",
            f'title: "{title.replace(chr(34), chr(39))}"',
        ]
        if author:
            lines.append(f'author: "{author.replace(chr(34), chr(39))}"')
        if created:
            lines.append(f'created_at: "{created}"')
        if modified:
            lines.append(f'modified_at: "{modified}"')
        if tags:
            lines.append(f"tags: [{', '.join(tags)}]")
        lines.extend(["---", "", f"# {title}", ""])
        for blk in pg.get("blocks") or []:
            bt = str(blk.get("title") or "").strip()
            if bt:
                lines.append(f"## {bt}")
                lines.append("")
            trows = blk.get("table_rows") or []
            if isinstance(trows, list) and trows:
                hdr = [str(c) for c in trows[0]]
                lines.append("| " + " | ".join(hdr) + " |")
                lines.append("| " + " | ".join("---" for _ in hdr) + " |")
                for row in trows[1:]:
                    lines.append("| " + " | ".join(str(c) for c in row) + " |")
                lines.append("")
            body = str(blk.get("body") or "").strip()
            if body:
                for bl in body.splitlines():
                    s = bl.strip()
                    if s.startswith("☐ "):
                        lines.append(f"- [ ] {s[2:]}")
                    elif s.startswith("☑ "):
                        lines.append(f"- [x] {s[2:]}")
                    else:
                        lines.append(bl)
                lines.append("")
        md = "\n".join(lines).rstrip() + "\n"
        if dest is not None:
            out_p = Path(dest)
            out_p.parent.mkdir(parents=True, exist_ok=True)
            out_p.write_text(md, encoding="utf-8")
        return md

    def import_obsidian_markdown(self, md_text_or_path: str | Path, sec_idx: int | None = None) -> dict[str, Any]:
        """Import an Obsidian/Markdown file or string (with optional YAML frontmatter & ## sections) as a new page."""
        if self._read_only:
            return {}
        if isinstance(md_text_or_path, Path) or (isinstance(md_text_or_path, str) and "\n" not in md_text_or_path and Path(md_text_or_path).is_file()):
            raw = Path(md_text_or_path).read_text(encoding="utf-8")
            fallback_title = Path(md_text_or_path).stem
        else:
            raw = str(md_text_or_path or "")
            fallback_title = "Imported Markdown"

        meta: dict[str, str] = {}
        tags: list[str] = []
        body_text = raw
        if raw.startswith("---"):
            parts = raw.split("---", 2)
            if len(parts) == 3:
                for fm_line in parts[1].splitlines():
                    if ":" in fm_line:
                        k, v = fm_line.split(":", 1)
                        k_c = k.strip().lower()
                        v_c = v.strip().strip('"').strip("'")
                        if k_c == "tags":
                            tags = [t.strip().strip('"').strip("'") for t in v_c.strip("[]").split(",") if t.strip()]
                        else:
                            meta[k_c] = v_c
                body_text = parts[2].lstrip("\r\n")

        page_title = meta.get("title") or fallback_title
        blocks: list[dict[str, Any]] = []
        cur_title = ""
        cur_lines: list[str] = []
        y_pos = 28.0

        def _flush_block() -> None:
            nonlocal y_pos
            if not cur_title and not any(ln.strip() for ln in cur_lines):
                return
            norm_lines: list[str] = []
            for ln in cur_lines:
                s = ln.strip()
                if s.startswith("- [ ] "):
                    norm_lines.append(f"☐ {s[6:]}")
                elif s.startswith(("- [x] ", "- [X] ")):
                    norm_lines.append(f"☑ {s[6:]}")
                else:
                    norm_lines.append(ln)
            blocks.append(
                {
                    "id": uuid.uuid4().hex[:6],
                    "x": 36.0,
                    "y": y_pos,
                    "w": 480.0,
                    "title": cur_title or page_title,
                    "body": "\n".join(norm_lines).strip(),
                    "tag": "",
                }
            )
            y_pos += 185.0

        for line in body_text.splitlines():
            if line.startswith("# ") and not meta.get("title"):
                page_title = line[2:].strip() or page_title
            elif line.startswith("## "):
                _flush_block()
                cur_title = line[3:].strip()
                cur_lines = []
            elif line.startswith("# "):
                continue
            else:
                cur_lines.append(line)
        _flush_block()

        now_s = _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S")
        pg: dict[str, Any] = {
            "id": uuid.uuid4().hex[:6],
            "title": page_title,
            "created_at": meta.get("created_at") or now_s[:16].replace("T", " "),
            "modified_at": meta.get("modified_at") or now_s,
            "author": meta.get("author") or "",
            "tags_meta": tags,
            "level": 0,
            "blocks": blocks,
            "ink_strokes": [],
        }
        secs = self._nb.get("sections") or []
        idx = self._sec_idx if sec_idx is None else max(0, min(len(secs) - 1, int(sec_idx)))
        self._push_nb_undo()
        secs[idx].setdefault("pages", []).append(pg)
        self._sec_idx = idx
        self._page_idx = len(secs[idx]["pages"]) - 1
        self._refresh_nav()
        self._on_mutated()
        return pg

    # ── Round 25 OneNote 16 Parity: Audio Bookmarks, Docked Linked Sources & Quick Notes ──

    def add_audio_bookmark(
        self,
        label: str,
        timestamp_sec: float,
        *,
        transcript: str = "",
        audio_path: str = "",
        page_idx: int | None = None,
    ) -> dict[str, Any]:
        """Attach a timestamped Audio/Voice Note bookmark to the active (or specified) OneNote page."""
        if self._read_only:
            return {}
        sec = self._cur_section()
        pages = sec.get("pages") or []
        if not pages:
            return {}
        idx = self._page_idx if page_idx is None else max(0, min(len(pages) - 1, int(page_idx)))
        self._push_nb_undo()
        entry = {
            "id": f"ab_{uuid.uuid4().hex[:6]}",
            "label": str(label or "Bookmark").strip(),
            "timestamp_sec": round(max(0.0, float(timestamp_sec)), 2),
            "transcript": str(transcript or "").strip(),
            "audio_path": str(audio_path or "").strip(),
        }
        pages[idx].setdefault("audio_bookmarks", []).append(entry)
        self._on_mutated()
        return entry

    def list_audio_bookmarks(self, page_idx: int | None = None) -> list[dict[str, Any]]:
        pages = self._cur_section().get("pages") or []
        if not pages:
            return []
        idx = self._page_idx if page_idx is None else max(0, min(len(pages) - 1, int(page_idx)))
        return list(pages[idx].get("audio_bookmarks") or [])

    def search_audio_transcripts(self, query: str) -> list[dict[str, Any]]:
        """Search timestamped audio transcripts and bookmark labels across all notebook sections & pages."""
        q = str(query or "").strip().lower()
        if not q:
            return []
        hits: list[dict[str, Any]] = []
        for s_idx, sec in enumerate(self._nb.get("sections") or []):
            for p_idx, pg in enumerate(sec.get("pages") or []):
                for bm in pg.get("audio_bookmarks") or []:
                    hay = f"{bm.get('label', '')} {bm.get('transcript', '')}".lower()
                    if q in hay:
                        hits.append(
                            {
                                "section_idx": s_idx,
                                "page_idx": p_idx,
                                "page_title": str(pg.get("title") or ""),
                                "bookmark": dict(bm),
                            }
                        )
        return hits

    def add_linked_source(
        self,
        url: str,
        *,
        app_name: str = "HMS-EDOC",
        title: str = "",
        excerpt: str = "",
        page_idx: int | None = None,
    ) -> dict[str, Any]:
        """Attach a OneNote 16 Docked Linked Note citation/source anchor to the page."""
        if self._read_only:
            return {}
        pages = self._cur_section().get("pages") or []
        if not pages:
            return {}
        idx = self._page_idx if page_idx is None else max(0, min(len(pages) - 1, int(page_idx)))
        self._push_nb_undo()
        entry = {
            "id": f"ls_{uuid.uuid4().hex[:6]}",
            "url": str(url or "").strip(),
            "app_name": str(app_name or "HMS-EDOC").strip(),
            "title": str(title or url or "Linked Source").strip(),
            "excerpt": str(excerpt or "").strip(),
            "captured_at": _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
        }
        pages[idx].setdefault("linked_sources", []).append(entry)
        self._on_mutated()
        return entry

    def list_linked_sources(self, page_idx: int | None = None) -> list[dict[str, Any]]:
        pages = self._cur_section().get("pages") or []
        if not pages:
            return []
        idx = self._page_idx if page_idx is None else max(0, min(len(pages) - 1, int(page_idx)))
        return list(pages[idx].get("linked_sources") or [])

    def add_quick_note(
        self,
        title: str,
        body: str = "",
        *,
        color: str = "#FEF3C7",
        pinned: bool = False,
    ) -> dict[str, Any]:
        """Create a OneNote 16 Quick Note / Sticky Scratchpad item persisted inside the notebook."""
        if self._read_only:
            return {}
        self._push_nb_undo()
        entry = {
            "id": f"qn_{uuid.uuid4().hex[:6]}",
            "title": str(title or "Quick Note").strip(),
            "body": str(body or ""),
            "color": str(color or "#FEF3C7").strip(),
            "pinned": bool(pinned),
            "created_at": _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
        }
        self._nb.setdefault("quick_notes", []).append(entry)
        self._on_mutated()
        return entry

    def list_quick_notes(self) -> list[dict[str, Any]]:
        return list(self._nb.get("quick_notes") or [])

    def delete_quick_note(self, note_id: str) -> bool:
        if self._read_only:
            return False
        qns = self._nb.get("quick_notes") or []
        before = len(qns)
        kept = [q for q in qns if str(q.get("id") or "") != str(note_id)]
        if len(kept) == before:
            return False
        self._push_nb_undo()
        self._nb["quick_notes"] = kept
        self._on_mutated()
        return True

    # ── Round 26 OneNote 16 Parity: Math Assistant Blocks, Custom Tag Definitions, Review Sign-Off & Ink-to-Shape ──

    @staticmethod
    def _safe_eval_arithmetic(expr: str, variables: dict[str, float] | None = None) -> float:
        import ast as _ast
        import operator as _op

        ops = {
            _ast.Add: _op.add,
            _ast.Sub: _op.sub,
            _ast.Mult: _op.mul,
            _ast.Div: _op.truediv,
            _ast.Pow: _op.pow,
            _ast.USub: _op.neg,
            _ast.UAdd: _op.pos,
        }
        env = {str(k): float(v) for k, v in (variables or {}).items()}

        def _eval(node: _ast.AST) -> float:
            if isinstance(node, _ast.Constant) and isinstance(node.value, (int, float)):
                return float(node.value)
            if isinstance(node, _ast.Name) and node.id in env:
                return env[node.id]
            if isinstance(node, _ast.UnaryOp) and type(node.op) in ops:
                return float(ops[type(node.op)](_eval(node.operand)))
            if isinstance(node, _ast.BinOp) and type(node.op) in ops:
                return float(ops[type(node.op)](_eval(node.left), _eval(node.right)))
            raise ValueError(f"Unsupported math node: {type(node).__name__}")

        tree = _ast.parse(str(expr or "").strip().replace("^", "**"), mode="eval")
        return _eval(tree.body)

    def add_math_block(
        self,
        expression: str,
        *,
        latex: str = "",
        variables: dict[str, float] | None = None,
        page_idx: int | None = None,
    ) -> dict[str, Any]:
        """Add & solve a OneNote 16 Math Assistant equation block (arithmetic or linear ax + b = c) persisted in .hnote."""
        if self._read_only:
            return {}
        pages = self._cur_section().get("pages") or []
        if not pages:
            return {}
        idx = self._page_idx if page_idx is None else max(0, min(len(pages) - 1, int(page_idx)))
        expr = str(expression or "").strip()
        if not expr:
            return {}
        vars_map = {str(k): float(v) for k, v in (variables or {}).items()}
        steps: list[str] = []
        result_str = ""
        if "=" in expr:
            lhs, rhs = [p.strip() for p in expr.split("=", 1)]
            # Detect single unknown variable name not in variables
            import re as _re

            syms = sorted({m for m in _re.findall(r"\b[a-zA-Z]\b", expr) if m not in vars_map})
            if len(syms) == 1:
                var = syms[0]
                f0 = self._safe_eval_arithmetic(f"({lhs}) - ({rhs})", {**vars_map, var: 0.0})
                f1 = self._safe_eval_arithmetic(f"({lhs}) - ({rhs})", {**vars_map, var: 1.0})
                slope = f1 - f0
                if abs(slope) > 1e-12:
                    sol = -f0 / slope
                    vars_map[var] = round(sol, 6)
                    sol_txt = str(int(round(sol))) if abs(sol - round(sol)) < 1e-9 else f"{sol:.4f}"
                    steps.append(f"Rearrange: {slope:g}*{var} = {-f0:g}")
                    steps.append(f"Divide both sides by {slope:g}: {var} = {sol_txt}")
                    result_str = f"{var} = {sol_txt}"
        if not result_str:
            val = self._safe_eval_arithmetic(expr, vars_map)
            val_txt = str(int(round(val))) if abs(val - round(val)) < 1e-9 else f"{val:.4f}"
            steps.append(f"Evaluate {expr} -> {val_txt}")
            result_str = val_txt
        self._push_nb_undo()
        entry = {
            "id": f"mb_{uuid.uuid4().hex[:6]}",
            "expression": expr,
            "latex": str(latex or expr).strip(),
            "evaluated_result": result_str,
            "steps": steps,
            "variables": vars_map,
        }
        pages[idx].setdefault("math_blocks", []).append(entry)
        self._on_mutated()
        return entry

    def list_math_blocks(self, page_idx: int | None = None) -> list[dict[str, Any]]:
        pages = self._cur_section().get("pages") or []
        if not pages:
            return []
        idx = self._page_idx if page_idx is None else max(0, min(len(pages) - 1, int(page_idx)))
        return list(pages[idx].get("math_blocks") or [])

    def define_custom_tag(
        self,
        key: str,
        label: str,
        *,
        icon: str = "star",
        color: str = "#7719AA",
        priority: int = 3,
    ) -> dict[str, Any]:
        """Define or update a structured OneNote 16 Custom Tag persisted in .hnote custom_tags."""
        if self._read_only or not str(key or "").strip():
            return {}
        self._push_nb_undo()
        k = str(key).strip().lower()
        entry = {
            "key": k,
            "label": str(label or k).strip(),
            "icon": str(icon or "star").strip(),
            "color": str(color or "#7719AA").strip(),
            "priority": max(1, min(9, int(priority))),
        }
        tags = self._nb.setdefault("custom_tags", [])
        for i, ex in enumerate(tags):
            if str(ex.get("key") or "").strip().lower() == k:
                tags[i] = entry
                self._on_mutated()
                return entry
        tags.append(entry)
        self._on_mutated()
        return entry

    def list_custom_tags(self) -> list[dict[str, Any]]:
        return sorted(list(self._nb.get("custom_tags") or []), key=lambda t: int(t.get("priority", 9)))

    def generate_structured_tag_report(self) -> dict[str, Any]:
        """Aggregate all tagged blocks across all sections grouped by custom tag priority."""
        tag_defs = {str(t["key"]).lower(): t for t in self.list_custom_tags()}
        groups: dict[str, list[dict[str, Any]]] = {}
        for sec in self._nb.get("sections") or []:
            for pg in sec.get("pages") or []:
                for blk in pg.get("blocks") or []:
                    tk = str(blk.get("tag") or "").strip().lower()
                    if tk:
                        groups.setdefault(tk, []).append(
                            {
                                "section": str(sec.get("title") or ""),
                                "page": str(pg.get("title") or ""),
                                "block_id": str(blk.get("id") or ""),
                                "title": str(blk.get("title") or ""),
                                "body": str(blk.get("body") or ""),
                            }
                        )
        ordered = []
        for tk, items in groups.items():
            td = tag_defs.get(tk, {"key": tk, "label": tk.title(), "color": "#64748B", "priority": 9})
            ordered.append(
                {
                    "key": tk,
                    "label": td.get("label", tk),
                    "priority": int(td.get("priority", 9)),
                    "color": td.get("color", "#64748B"),
                    "count": len(items),
                    "items": items,
                }
            )
        ordered.sort(key=lambda g: (g["priority"], -g["count"], g["key"]))
        return {"total_tagged_blocks": sum(g["count"] for g in ordered), "groups": ordered}

    def set_page_review_status(self, status: str, reviewer: str = "HMS Reviewer", *, page_idx: int | None = None) -> dict[str, str]:
        """Set OneNote page review workflow state ('draft', 'in_review', 'approved') persisted in .hnote."""
        if self._read_only:
            return {}
        pages = self._cur_section().get("pages") or []
        if not pages:
            return {}
        idx = self._page_idx if page_idx is None else max(0, min(len(pages) - 1, int(page_idx)))
        st = str(status or "draft").strip().lower()
        if st not in ("draft", "in_review", "approved"):
            st = "draft"
        self._push_nb_undo()
        pages[idx]["review_status"] = st
        pages[idx]["reviewed_by"] = str(reviewer or "").strip()
        self._on_mutated()
        return {"review_status": st, "reviewed_by": pages[idx]["reviewed_by"]}

    def get_page_review_status(self, page_idx: int | None = None) -> dict[str, str]:
        pages = self._cur_section().get("pages") or []
        if not pages:
            return {"review_status": "", "reviewed_by": ""}
        idx = self._page_idx if page_idx is None else max(0, min(len(pages) - 1, int(page_idx)))
        return {
            "review_status": str(pages[idx].get("review_status") or ""),
            "reviewed_by": str(pages[idx].get("reviewed_by") or ""),
        }

    def recognize_ink_stroke_shape(self, points: list[tuple[float, float]], *, convert_to_shape: bool = True) -> dict[str, Any]:
        """OneNote 16 Ink-to-Shape: classify a freehand ink polyline into line, rect, or ellipse and optionally add shape."""
        import math as _math

        pts = [(float(p[0]), float(p[1])) for p in points]
        if len(pts) < 2:
            return {"kind": "unknown"}
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        x1, x2 = min(xs), max(xs)
        y1, y2 = min(ys), max(ys)
        bw, bh = max(1.0, x2 - x1), max(1.0, y2 - y1)
        diag = _math.hypot(bw, bh)
        end_dist = _math.hypot(pts[-1][0] - pts[0][0], pts[-1][1] - pts[0][1])
        path_len = sum(_math.hypot(pts[i + 1][0] - pts[i][0], pts[i + 1][1] - pts[i][1]) for i in range(len(pts) - 1))
        if path_len > 1e-6 and (end_dist / path_len) >= 0.88:
            kind = "line"
        else:
            cx, cy = (x1 + x2) * 0.5, (y1 + y2) * 0.5
            rx, ry = max(1.0, bw * 0.5), max(1.0, bh * 0.5)
            norm_radii = [_math.hypot((px - cx) / rx, (py - cy) / ry) for px, py in pts]
            mean_r = sum(norm_radii) / len(norm_radii)
            var_r = sum((r - mean_r) ** 2 for r in norm_radii) / len(norm_radii)
            # Closed loop with nearly constant normalized radius (~1.0) -> ellipse; corners -> rect
            kind = "ellipse" if (var_r < 0.035 and 0.82 <= mean_r <= 1.18 and end_dist <= diag * 0.45) else "rect"
        shape = {
            "kind": kind,
            "x1": round(pts[0][0] if kind == "line" else x1, 2),
            "y1": round(pts[0][1] if kind == "line" else y1, 2),
            "x2": round(pts[-1][0] if kind == "line" else x2, 2),
            "y2": round(pts[-1][1] if kind == "line" else y2, 2),
            "color": "#7719AA",
            "width": 2.5,
        }
        if convert_to_shape and not self._read_only:
            pages = self._cur_section().get("pages") or []
            if pages:
                self._push_nb_undo()
                pages[self._page_idx].setdefault("shapes", []).append(shape)
                self._on_mutated()
        return shape

    # ── Round 27 OneNote 16 Parity: Page Templates, Meeting Notes/Action Items & Knowledge Bundle Export ──

    def save_page_as_template(
        self,
        name: str,
        *,
        description: str = "",
        set_as_section_default: bool = False,
    ) -> dict[str, Any]:
        """Save current page layout, background, rule lines & blocks as a reusable OneNote Page Template."""
        if self._read_only:
            return {}
        nm = str(name or "").strip()
        if not nm:
            raise ValueError("Template name cannot be empty")
        pg = self._cur_page()
        tpl_id = f"tpl_{uuid.uuid4().hex[:6]}"
        tpl: dict[str, Any] = {
            "id": tpl_id,
            "name": nm,
            "description": str(description or "").strip(),
            "bg_color": str(pg.get("bg_color") or ""),
            "rule_lines": str(pg.get("rule_lines") or ""),
            "blocks": copy.deepcopy(pg.get("blocks") or []),
        }
        self._push_nb_undo()
        tpls = self._nb.setdefault("templates", [])
        tpls[:] = [t for t in tpls if str(t.get("name", "")).lower() != nm.lower()]
        tpls.append(tpl)
        if set_as_section_default:
            self._cur_section()["default_template_id"] = tpl_id
        self._on_mutated()
        return dict(tpl)

    def list_page_templates(self) -> list[dict[str, Any]]:
        return [dict(t) for t in (self._nb.get("templates") or [])]

    def create_page_from_template(self, template_id_or_name: str, *, title: str | None = None) -> dict[str, Any]:
        """Instantiate a new page in the current section cloned from a saved OneNote Page Template."""
        if self._read_only:
            return {}
        key = str(template_id_or_name or "").strip().lower()
        tpl = next(
            (
                t
                for t in (self._nb.get("templates") or [])
                if str(t.get("id", "")).lower() == key or str(t.get("name", "")).lower() == key
            ),
            None,
        )
        if tpl is None:
            raise ValueError(f"Page template not found: {template_id_or_name}")
        from datetime import datetime as _dt

        now_s = _dt.now().strftime("%Y-%m-%d %H:%M")
        new_blocks = copy.deepcopy(tpl.get("blocks") or [])
        for b in new_blocks:
            b["id"] = uuid.uuid4().hex[:6]
        new_pg: dict[str, Any] = {
            "id": uuid.uuid4().hex[:6],
            "title": str(title or tpl.get("name") or "New Page").strip(),
            "created_at": now_s,
            "updated_at": now_s,
            "bg_color": str(tpl.get("bg_color") or ""),
            "rule_lines": str(tpl.get("rule_lines") or ""),
            "blocks": new_blocks,
            "ink_strokes": [],
            "shapes": [],
            "meeting_notes": [],
        }
        self._push_nb_undo()
        pages = self._cur_section().setdefault("pages", [])
        pages.append(new_pg)
        self._page_idx = len(pages) - 1
        self._refresh_nav()
        self._on_mutated()
        return dict(new_pg)

    def add_meeting_note_entry(
        self,
        text: str,
        *,
        timestamp_mmss: str = "00:00",
        speaker: str = "",
        owner: str = "",
        is_action_item: bool = False,
        done: bool = False,
    ) -> dict[str, Any]:
        """Add a timestamped meeting timeline entry (and optional action item) onto the active page."""
        if self._read_only:
            return {}
        body = str(text or "").strip()
        if not body:
            return {}
        entry: dict[str, Any] = {
            "id": f"mn_{uuid.uuid4().hex[:6]}",
            "timestamp_mmss": str(timestamp_mmss or "00:00").strip(),
            "speaker": str(speaker or "").strip(),
            "text": body,
            "owner": str(owner or "").strip(),
            "is_action_item": bool(is_action_item or body.upper().startswith("TODO:") or bool(owner)),
            "done": bool(done),
        }
        self._push_nb_undo()
        self._cur_page().setdefault("meeting_notes", []).append(entry)
        self._on_mutated()
        return dict(entry)

    def extract_action_items(self, *, include_completed: bool = False) -> list[dict[str, Any]]:
        """Aggregate all open (or all) action items from meeting_notes and TODO:/@owner blocks across the notebook."""
        import re as _re

        items: list[dict[str, Any]] = []
        for sec in self._nb.get("sections") or []:
            stitle = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                ptitle = str(pg.get("title") or "")
                for mn in pg.get("meeting_notes") or []:
                    if not mn.get("is_action_item"):
                        continue
                    if not include_completed and mn.get("done"):
                        continue
                    items.append(
                        {
                            "source": "meeting_note",
                            "section": stitle,
                            "page": ptitle,
                            "timestamp": str(mn.get("timestamp_mmss") or ""),
                            "owner": str(mn.get("owner") or ""),
                            "text": str(mn.get("text") or ""),
                            "done": bool(mn.get("done", False)),
                        }
                    )
                for blk in pg.get("blocks") or []:
                    btxt = str(blk.get("body") or "")
                    for line in btxt.splitlines():
                        ls = line.strip()
                        if ls.upper().startswith("TODO:") or "[ ]" in ls:
                            m_own = _re.search(r"@([A-Za-z0-9_.-]+)", ls)
                            items.append(
                                {
                                    "source": "block",
                                    "section": stitle,
                                    "page": ptitle,
                                    "timestamp": "",
                                    "owner": m_own.group(1) if m_own else "",
                                    "text": ls,
                                    "done": False,
                                }
                            )
        return items

    def export_notebook_knowledge_bundle(self, dest: str | Path, *, fmt: str = "html") -> dict[str, Any]:
        """Export the full notebook tree (sections, pages, blocks, math blocks, tags & meeting actions) as HTML or Markdown."""
        import html as _html

        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        nb_title = str(self._nb.get("title") or "HMS-ENOTE Notebook")
        secs = self._nb.get("sections") or []
        actions = self.extract_action_items(include_completed=True)
        fmt_l = str(fmt or "html").strip().lower()
        page_cnt = 0
        if fmt_l == "markdown":
            lines = [f"# {nb_title}", ""]
            for sec in secs:
                grp = f" [{sec.get('section_group')}]" if sec.get("section_group") else ""
                lines.append(f"## Section: {sec.get('title', 'Section')}{grp}")
                for pg in sec.get("pages") or []:
                    page_cnt += 1
                    lines.append(f"### {pg.get('title', 'Untitled')}")
                    for blk in pg.get("blocks") or []:
                        if blk.get("title"):
                            lines.append(f"**{blk['title']}**")
                        if blk.get("body"):
                            lines.append(str(blk["body"]))
                    for mb in pg.get("math_blocks") or []:
                        lines.append(f"- Math: `{mb.get('expression')}` => `{mb.get('evaluated_result')}`")
                    for mn in pg.get("meeting_notes") or []:
                        lines.append(f"- [{mn.get('timestamp_mmss')}] {mn.get('speaker')}: {mn.get('text')}")
                    lines.append("")
            if actions:
                lines.append("## Extracted Action Items")
                for a in actions:
                    mark = "x" if a["done"] else " "
                    own = f" (@{a['owner']})" if a["owner"] else ""
                    lines.append(f"- [{mark}] {a['text']}{own} — *{a['section']} / {a['page']}*")
            content = "\n".join(lines) + "\n"
        else:
            parts = [f"<html><head><meta charset='utf-8'><title>{_html.escape(nb_title)}</title></head><body><h1>{_html.escape(nb_title)}</h1>"]
            for sec in secs:
                parts.append(f"<h2>{_html.escape(str(sec.get('title') or 'Section'))}</h2>")
                for pg in sec.get("pages") or []:
                    page_cnt += 1
                    parts.append(f"<article><h3>{_html.escape(str(pg.get('title') or 'Untitled'))}</h3>")
                    for blk in pg.get("blocks") or []:
                        if blk.get("title"):
                            parts.append(f"<h4>{_html.escape(str(blk['title']))}</h4>")
                        if blk.get("body"):
                            parts.append(f"<p>{_html.escape(str(blk['body']))}</p>")
                    for mb in pg.get("math_blocks") or []:
                        parts.append(f"<pre>{_html.escape(str(mb.get('expression')))} =&gt; {_html.escape(str(mb.get('evaluated_result')))}</pre>")
                    for mn in pg.get("meeting_notes") or []:
                        parts.append(f"<p><b>[{_html.escape(str(mn.get('timestamp_mmss')))}] {_html.escape(str(mn.get('speaker')))}</b>: {_html.escape(str(mn.get('text')))}</p>")
                    parts.append("</article>")
            if actions:
                parts.append("<h2>Action Items</h2><ul>")
                for a in actions:
                    parts.append(f"<li>{_html.escape(a['text'])} ({_html.escape(a['owner'] or 'unassigned')})</li>")
                parts.append("</ul>")
            parts.append("</body></html>")
            content = "\n".join(parts)
        out_p.write_text(content, encoding="utf-8")
        return {
            "path": str(out_p),
            "format": fmt_l,
            "section_count": len(secs),
            "page_count": page_cnt,
            "action_item_count": len(actions),
        }

    def apply_lan_snapshot(self, payload: dict[str, Any]) -> None:
        """Take over the notebook of a colleague, and stay on the page and in the open sections."""
        if not payload or "sections" not in payload:
            return
        sec_id, page_id, keys = self._cur_section().get("id"), self._cur_page().get("id"), dict(self._section_keys)
        scrolled = self._scroll.verticalScrollBar().value()
        collapsed, query = set(self._collapsed_parents), self.search_in.text()
        self._adopt_notebook(payload)
        for sid, key in keys.items():
            sec = next((s for s in self._nb["sections"] if s.get("id") == sid and state.is_sealed(s)), None)
            private = key.open(sec) if sec is not None else None
            if private is not None:
                self._nb = state.open_section(self._nb, sid, private)
                self._section_keys[sid] = key
        self._collapsed_parents = collapsed
        sections = self._nb["sections"]
        self._sec_idx = next((i for i, s in enumerate(sections) if s.get("id") == sec_id), 0)
        pages = self._cur_section().get("pages") or []
        self._page_idx = next((i for i, p in enumerate(pages) if p.get("id") == page_id), 0)
        blocked = self.search_in.blockSignals(True)
        self.search_in.setText(query)
        self.search_in.blockSignals(blocked)
        self._refresh_nav()
        self._reset_history()
        self._scroll.verticalScrollBar().setValue(scrolled)

    def on_load_file(self, path: Path) -> None:
        self._adopt_notebook(json.loads(hms_office_core.onote_read_hnote_json(str(path))))

    def on_save_file(self, path: Path) -> None:
        self.canvas.take_open_cell()
        self.write_recovery_copy(path)

    def write_recovery_copy(self, path: Path) -> None:
        hms_office_core.onote_write_hnote_json(json.dumps(self._nb_for_file(), ensure_ascii=False), str(path))

    def confirm_close_if_dirty(self, *, force_prompt: bool = False) -> bool:
        self.canvas.take_open_cell()
        return super().confirm_close_if_dirty(force_prompt=force_prompt)

    def print_pages(self, layout: QPageLayout, settings: dict[str, Any]) -> PrintPages:
        self.canvas.take_open_cell()
        scope = settings.get("scope")
        pages = [self._cur_page()]
        if scope in ("section", "notebook") and not self.is_section_locked():
            pages = list(self._cur_section()["pages"])
        if scope == "notebook":
            pages = [p for i, s in enumerate(self._nb["sections"]) if not self.is_section_locked(i) for p in s["pages"]]
        return TextPages(layout, self._print_text(text_area(layout), pages or [self._cur_page()]))

    def _print_text(self, area: QSizeF, pages: list[dict[str, Any]]) -> QTextDocument:
        """The pages as running text for paper with the room ``area``: all of every note, black on white."""
        doc = QTextDocument()
        doc.setDefaultFont(QFont("Segoe UI", 10))
        room = QSizeF(area.width() - 8, area.height() * 0.9)

        def picture(raw: bytes, w: float = 0, h: float = 0) -> str:
            im = QImage.fromData(raw)
            if im.isNull():
                return ""
            w, h = w or im.width(), h or im.height()
            fit = min(1.0, room.width() / w, room.height() / h)
            url = f"note-{next(numbers)}"
            doc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(url), im)
            return f"<p><img src='{url}' width='{max(1, int(w * fit))}' height='{max(1, int(h * fit))}'></p>"

        numbers = itertools.count()
        glyphs = {"todo": "☐ ", "todo_done": "☑ ", "important": "★ ", "star": "★ ", "question": "? "}
        out = []
        for n, pg in enumerate(pages):
            new_page = "page-break-before:always;" if n else ""
            out.append(f"<h2 style='color:#4D7C0F;{new_page}'>{html.escape(str(pg.get('title') or ''))}</h2>")
            out.append(f"<p style='color:#605E5C;font-size:8pt'>{html.escape(str(pg.get('created_at') or ''))}</p>")
            for blk in sorted(pg.get("blocks") or [], key=lambda b: (float(b.get("y", 0) or 0), float(b.get("x", 0) or 0))):
                title = glyphs.get(str(blk.get("tag") or ""), "") + str(blk.get("title") or "")
                if title:
                    out.append(f"<p style='font-size:11pt;font-weight:600;margin-top:12px;margin-bottom:2px'>{html.escape(title)}</p>")
                body = "<br>".join(html.escape(ln) for ln in str(blk.get("body") or "").splitlines())
                if body:
                    out.append(f"<p style='white-space:pre-wrap;margin-top:0'>{body}</p>")
                rows = blk.get("table_rows") or []
                if rows:
                    cols = max(len(r) for r in rows)
                    cells = "".join(
                        "<tr>" + "".join(f"<td>{'<b>' if not ri else ''}{html.escape(str(r[c]) if c < len(r) else '')}{'</b>' if not ri else ''}</td>" for c in range(cols)) + "</tr>"
                        for ri, r in enumerate(rows)
                    )
                    out.append(f"<table border='1' cellspacing='0' cellpadding='4' width='100%' style='border-collapse:collapse;border-color:#A0A0A0'>{cells}</table>")
                data = (self._nb.get("media") or {}).get(str(blk.get("image_name") or ""))
                if data:
                    out.append(picture(base64.b64decode(data)))
                url = str(blk.get("link_url") or "").strip()
                if url and not url.startswith("hms-note://"):
                    out.append(f"<p style='color:#0F6CBD'>{html.escape(url)}</p>")
                for key in ("attachment_name", "audio_name"):
                    if blk.get(key):
                        out.append(f"<p>📎 {html.escape(str(blk[key]))}</p>")
            drawing, w, h = self._drawing_png(pg)
            if drawing:
                out.append(picture(drawing, w, h))
        doc.setHtml(f"<body style='color:#1F1F1F'>{''.join(out)}</body>")
        return doc

    def on_export_pdf(self, path: Path) -> None:
        self.write_pages_pdf(path)

    # ── Round 28 OneNote Pro Parity: Version Diff, Cornell/Kanban Layouts, Link Graph Audit & SM-2 Flashcards ──

    def diff_page_versions(self, version_id_a: str, version_id_b: str | None = None) -> dict[str, Any]:
        """Compute unified line diff and block delta between two saved page snapshots or snapshot vs live page."""
        import difflib as _difflib

        pg = self._cur_page()
        if pg is None:
            return {"added_lines": 0, "removed_lines": 0, "diff_lines": []}

        def _extract_lines(blocks: list[dict[str, Any]]) -> list[str]:
            lines: list[str] = []
            for b in blocks:
                t = str(b.get("title") or "").strip()
                body = str(b.get("body") or "").strip()
                if t:
                    lines.append(f"# {t}")
                if body:
                    lines.extend(body.splitlines())
            return lines

        snaps: dict[str, dict[str, Any]] = {}
        for v in (pg.get("versions") or []):
            snaps[str(v.get("id") or "")] = v
        for v in (pg.get("version_history") or []):
            if isinstance(v, dict):
                vid = str(v.get("id") or v.get("version_id") or "")
                if vid and vid not in snaps:
                    snaps[vid] = v
        if version_id_a not in snaps:
            raise ValueError(f"Version snapshot not found: {version_id_a}")
        va = snaps[version_id_a]
        lines_a = _extract_lines(va.get("blocks") or [])
        if version_id_b is None:
            label_b = "current"
            lines_b = _extract_lines(pg.get("blocks") or [])
        else:
            if version_id_b not in snaps:
                raise ValueError(f"Version snapshot not found: {version_id_b}")
            label_b = version_id_b
            lines_b = _extract_lines(snaps[version_id_b].get("blocks") or [])
        diff_lines = list(_difflib.unified_diff(lines_a, lines_b, fromfile=version_id_a, tofile=label_b, lineterm=""))
        added = sum(1 for ln in diff_lines if ln.startswith("+") and not ln.startswith("+++"))
        removed = sum(1 for ln in diff_lines if ln.startswith("-") and not ln.startswith("---"))
        return {
            "from_version": version_id_a,
            "to_version": label_b,
            "added_lines": added,
            "removed_lines": removed,
            "changed": (added + removed) > 0,
            "diff_lines": diff_lines,
        }

    def apply_cornell_note_layout(self, topic: str = "") -> dict[str, Any]:
        """Structure the current page into a Cornell Note layout (Cues | Main Notes | Summary)."""
        pg = self._cur_page()
        if pg is None:
            return {}
        title_txt = str(topic or pg.get("title") or "Cornell Study Note").strip()
        pg["title"] = title_txt
        pg["layout_kind"] = "cornell"
        pg["blocks"] = [
            {"id": "cn_cue", "x": 24.0, "y": 24.0, "w": 220.0, "title": "Cues / Questions", "body": "• Key concepts\n• Exam questions", "bg_color": "#FEF9C3"},
            {"id": "cn_notes", "x": 264.0, "y": 24.0, "w": 520.0, "title": f"Notes — {title_txt}", "body": "• Detailed lecture/meeting notes\n• Supporting evidence", "bg_color": "#FFFFFF"},
            {"id": "cn_sum", "x": 24.0, "y": 320.0, "w": 760.0, "title": "Summary", "body": "Concise 2-3 sentence takeaway.", "bg_color": "#EFF6FF"},
        ]
        self.set_dirty(True)
        self._refresh_nav()
        return {"page_id": pg.get("id", ""), "layout_kind": "cornell", "block_count": len(pg["blocks"])}

    def create_kanban_board_page(
        self,
        title: str = "Kanban Board",
        columns: list[str] | None = None,
    ) -> dict[str, Any]:
        """Create a structured Kanban task-board page with native column blocks inside the active section."""
        sec = self._cur_section()
        if sec is None:
            return {}
        cols = [str(c).strip() for c in (columns or ["To Do", "In Progress", "Done"]) if str(c).strip()]
        pid = f"pg_kb_{len(sec.get('pages') or []) + 1}"
        blocks = []
        for idx, cname in enumerate(cols):
            bg = ["#FEF3C7", "#DBEAFE", "#ECFCCB"][idx % 3]
            blocks.append(
                {
                    "id": f"kb_col_{idx + 1}",
                    "x": 24.0 + idx * 305.0,
                    "y": 24.0,
                    "w": 285.0,
                    "title": cname,
                    "body": "",
                    "bg_color": bg,
                }
            )
        new_pg = {
            "id": pid,
            "title": str(title or "Kanban Board").strip(),
            "layout_kind": "kanban",
            "blocks": blocks,
            "ink_strokes": [],
            "shapes": [],
            "versions": [],
            "meeting_notes": [],
        }
        sec.setdefault("pages", []).append(new_pg)
        self._page_idx = len(sec["pages"]) - 1
        self.set_dirty(True)
        self._refresh_nav()
        return {"page_id": pid, "title": new_pg["title"], "columns": cols}

    def move_kanban_card(self, card_text: str, target_column: str) -> bool:
        """Move a card line across Kanban column blocks on the current page."""
        pg = self._cur_page()
        if pg is None:
            return False
        needle = str(card_text or "").strip()
        tgt = str(target_column or "").strip().lower()
        if not needle or not tgt:
            return False
        target_blk: dict[str, Any] | None = None
        removed = False
        for b in pg.get("blocks") or []:
            if str(b.get("title") or "").strip().lower() == tgt:
                target_blk = b
        if target_blk is None:
            return False
        for b in pg.get("blocks") or []:
            lines = [ln for ln in str(b.get("body") or "").splitlines() if ln.strip()]
            kept = [ln for ln in lines if needle.lower() not in ln.lower()]
            if len(kept) != len(lines):
                b["body"] = "\n".join(kept)
                removed = True
        cur_lines = [ln for ln in str(target_blk.get("body") or "").splitlines() if ln.strip()]
        card_line = needle if needle.startswith(("-", "•", "[")) else f"- {needle}"
        cur_lines.append(card_line)
        target_blk["body"] = "\n".join(cur_lines)
        self.set_dirty(True)
        self._refresh_nav()
        return removed or True

    def audit_notebook_links(self) -> dict[str, Any]:
        """Audit all [[Wiki Links]] and hms-note:// cross-links across sections for broken links, orphans, and hubs."""
        import re as _re

        pages_by_title: dict[str, str] = {}
        pages_by_id: dict[str, str] = {}
        all_pages: list[tuple[str, str, dict[str, Any]]] = []
        for sec in self._nb.get("sections") or []:
            for pg in sec.get("pages") or []:
                pid = str(pg.get("id") or "")
                pt = str(pg.get("title") or "").strip()
                if pid:
                    pages_by_id[pid] = pt
                    if pt:
                        pages_by_title[pt.lower()] = pid
                    all_pages.append((pid, pt, pg))
        in_deg: dict[str, int] = {pid: 0 for pid, _, _ in all_pages}
        out_deg: dict[str, int] = {pid: 0 for pid, _, _ in all_pages}
        broken: list[dict[str, Any]] = []
        edges = 0
        rx_wiki = _re.compile(r"\[\[([^\[\]]+)\]\]")
        rx_uri = _re.compile(r"hms-note://([A-Za-z0-9_.-]+)")
        for pid, pt, pg in all_pages:
            blob = "\n".join(f"{b.get('title', '')}\n{b.get('body', '')}\n{b.get('link_url', '')}" for b in (pg.get("blocks") or []))
            for m in rx_wiki.finditer(blob):
                tgt_title = m.group(1).strip()
                tid = pages_by_title.get(tgt_title.lower())
                if tid:
                    edges += 1
                    out_deg[pid] += 1
                    in_deg[tid] = in_deg.get(tid, 0) + 1
                else:
                    broken.append({"source_page_id": pid, "source_title": pt, "target": tgt_title, "kind": "wiki"})
            for m in rx_uri.finditer(blob):
                tid = m.group(1).strip()
                if tid in pages_by_id:
                    edges += 1
                    out_deg[pid] += 1
                    in_deg[tid] = in_deg.get(tid, 0) + 1
                else:
                    broken.append({"source_page_id": pid, "source_title": pt, "target": tid, "kind": "uri"})
        orphans = [pages_by_id[pid] for pid, _, _ in all_pages if in_deg.get(pid, 0) == 0 and out_deg.get(pid, 0) == 0]
        hubs = sorted(
            [{"page_id": pid, "title": pt, "in_degree": in_deg.get(pid, 0), "out_degree": out_deg.get(pid, 0)} for pid, pt, _ in all_pages if in_deg.get(pid, 0) > 0],
            key=lambda x: (-x["in_degree"], x["title"]),
        )
        return {
            "total_pages": len(all_pages),
            "valid_links": edges,
            "broken_count": len(broken),
            "broken_links": broken,
            "orphan_pages": orphans,
            "hub_pages": hubs,
        }

    def extract_study_flashcards(self, *, save_to_notebook: bool = True) -> list[dict[str, Any]]:
        """Extract Q:/A: and term :: definition flashcards across all notebook pages for SM-2 spaced repetition."""
        import re as _re
        from datetime import date as _date

        today = _date.today().isoformat()
        cards: list[dict[str, Any]] = []
        seq = 1
        for sec in self._nb.get("sections") or []:
            for pg in sec.get("pages") or []:
                pid = str(pg.get("id") or "")
                lines: list[str] = []
                for b in pg.get("blocks") or []:
                    lines.extend(str(b.get("body") or "").splitlines())
                i = 0
                while i < len(lines):
                    ln = lines[i].strip()
                    if "::" in ln:
                        front, back = [p.strip() for p in ln.split("::", 1)]
                        if front and back:
                            cards.append(
                                {
                                    "id": f"fc_{seq}",
                                    "page_id": pid,
                                    "front": front,
                                    "back": back,
                                    "ease_factor": 2.5,
                                    "interval_days": 0,
                                    "repetitions": 0,
                                    "next_review_date": today,
                                }
                            )
                            seq += 1
                    elif _re.match(r"(?i)^Q:\s*(.+)$", ln) and i + 1 < len(lines):
                        m_a = _re.match(r"(?i)^A:\s*(.+)$", lines[i + 1].strip())
                        if m_a:
                            q_txt = _re.sub(r"(?i)^Q:\s*", "", ln).strip()
                            cards.append(
                                {
                                    "id": f"fc_{seq}",
                                    "page_id": pid,
                                    "front": q_txt,
                                    "back": m_a.group(1).strip(),
                                    "ease_factor": 2.5,
                                    "interval_days": 0,
                                    "repetitions": 0,
                                    "next_review_date": today,
                                }
                            )
                            seq += 1
                            i += 1
                    i += 1
        if save_to_notebook:
            self._nb["flashcards"] = cards
            self.set_dirty(True)
        return [dict(c) for c in cards]

    def record_flashcard_review(self, card_id: str, quality: int) -> dict[str, Any]:
        """Update flashcard schedule using SM-2 spaced-repetition algorithm (quality 0..5)."""
        from datetime import date as _date, timedelta as _td

        q = max(0, min(5, int(quality)))
        for card in self._nb.get("flashcards") or []:
            if card.get("id") == card_id:
                ef = float(card.get("ease_factor") or 2.5)
                reps = int(card.get("repetitions") or 0)
                iv = int(card.get("interval_days") or 0)
                if q < 3:
                    reps = 0
                    iv = 1
                else:
                    if reps == 0:
                        iv = 1
                    elif reps == 1:
                        iv = 6
                    else:
                        iv = max(1, int(round(iv * ef)))
                    reps += 1
                ef = max(1.3, round(ef + (0.1 - (5 - q) * (0.08 + (5 - q) * 0.02)), 3))
                next_due = (_date.today() + _td(days=iv)).isoformat()
                card["ease_factor"] = ef
                card["repetitions"] = reps
                card["interval_days"] = iv
                card["next_review_date"] = next_due
                self.set_dirty(True)
                return dict(card)
        return {}

    # ── Round 29 OneNote Pro Parity: TF-IDF Related Pages, Table Formulas, AES-GCM Encrypted Bundle & PPTX Outline ──

    def find_related_pages(self, *, page_id: str | None = None, top_k: int = 5) -> list[dict[str, Any]]:
        """Rank semantically related pages across the notebook using TF-IDF cosine similarity."""
        import math as _m
        import re as _re

        tok_rx = _re.compile(r"[^\W\d_]{2,}", _re.UNICODE)
        stops = {"the", "and", "for", "with", "that", "this", "from", "are", "was", "have", "has", "not", "but", "you"}
        docs: list[tuple[str, str, str, dict[str, int]]] = []
        target_id = str(page_id or self._cur_page().get("id") or "")
        for sec in self._nb.get("sections") or []:
            stitle = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                pid = str(pg.get("id") or "")
                ptitle = str(pg.get("title") or "")
                parts = [ptitle, ptitle]  # Boost title terms slightly
                for b in pg.get("blocks") or []:
                    parts.append(str(b.get("title") or ""))
                    parts.append(str(b.get("body") or ""))
                    for row in b.get("table_rows") or []:
                        parts.extend(str(c or "") for c in row)
                tf: dict[str, int] = {}
                for m in tok_rx.finditer(" ".join(parts).lower()):
                    w = m.group(0)
                    if w not in stops:
                        tf[w] = tf.get(w, 0) + 1
                docs.append((stitle, pid, ptitle, tf))
        n_docs = len(docs)
        if n_docs < 2:
            return []
        df: dict[str, int] = {}
        for _st, _pid, _pt, tf in docs:
            for w in tf:
                df[w] = df.get(w, 0) + 1
        vecs: dict[str, dict[str, float]] = {}
        norms: dict[str, float] = {}
        for _st, pid, _pt, tf in docs:
            tot = max(1, sum(tf.values()))
            vec = {w: (cnt / tot) * (_m.log((n_docs + 1.0) / (df[w] + 1.0)) + 1.0) for w, cnt in tf.items()}
            vecs[pid] = vec
            norms[pid] = _m.sqrt(sum(v * v for v in vec.values())) or 1.0
        t_vec = vecs.get(target_id)
        if not t_vec:
            return []
        t_norm = norms[target_id]
        ranked: list[dict[str, Any]] = []
        for stitle, pid, ptitle, _tf in docs:
            if pid == target_id:
                continue
            ov = vecs.get(pid) or {}
            shared = [w for w in t_vec if w in ov]
            if not shared:
                continue
            dot = sum(t_vec[w] * ov[w] for w in shared)
            sim = dot / (t_norm * norms[pid])
            if sim > 0.001:
                shared_sorted = sorted(shared, key=lambda w: -(t_vec[w] * ov[w]))[:6]
                ranked.append(
                    {
                        "section_title": stitle,
                        "page_id": pid,
                        "page_title": ptitle,
                        "similarity": round(sim, 4),
                        "shared_terms": shared_sorted,
                    }
                )
        ranked.sort(key=lambda r: (-r["similarity"], r["page_title"]))
        return ranked[: max(1, int(top_k))]

    def evaluate_table_block_formulas(self, *, block_id: str | None = None) -> dict[str, Any]:
        """Evaluate Excel/OneNote formulas (=SUM(ABOVE), =AVG(LEFT), =COUNT(ABOVE), =B2*C2) in a table block."""
        import re as _re

        pg = self._cur_page()
        target_blk = None
        for b in pg.get("blocks") or []:
            if block_id and b.get("id") == block_id:
                target_blk = b
                break
            if not block_id and b.get("table_rows"):
                target_blk = b
                break
        if target_blk is None or not target_blk.get("table_rows"):
            return {"evaluated_cells": 0, "results": {}, "table_rows": []}
        rows = [list(r) for r in (target_blk.get("table_rows") or [])]
        formulas = dict(target_blk.get("table_formulas") or {})
        nrows = len(rows)

        def _to_num(val: Any) -> float | None:
            s = str(val or "").strip().replace(",", "").replace("$", "").replace("₫", "")
            if not s or s.startswith("="):
                return None
            try:
                return float(s)
            except ValueError:
                return None

        def _col_idx(letters: str) -> int:
            idx = 0
            for ch in letters.upper():
                idx = idx * 26 + (ord(ch) - ord("A") + 1)
            return idx - 1

        def _fmt_num(v: float) -> str:
            if abs(v - round(v)) < 1e-9:
                return str(int(round(v)))
            return f"{v:.2f}".rstrip("0").rstrip(".")

        def _eval_expr(expr: str, cur_r: int, cur_c: int) -> float | None:
            s = expr.strip()
            m_fn = _re.match(r"^([A-Za-z]+)\s*\(([^)]+)\)$", s)
            if m_fn:
                fn = m_fn.group(1).upper()
                arg = m_fn.group(2).strip().upper()
                nums: list[float] = []
                if arg == "ABOVE":
                    for rr in range(cur_r):
                        if cur_c < len(rows[rr]):
                            nv = _to_num(rows[rr][cur_c])
                            if nv is not None:
                                nums.append(nv)
                elif arg == "LEFT":
                    for cc in range(cur_c):
                        nv = _to_num(rows[cur_r][cc])
                        if nv is not None:
                            nums.append(nv)
                elif ":" in arg:
                    m_rg = _re.match(r"^([A-Z]+)(\d+):([A-Z]+)(\d+)$", arg)
                    if m_rg:
                        c1, r1 = _col_idx(m_rg.group(1)), int(m_rg.group(2)) - 1
                        c2, r2 = _col_idx(m_rg.group(3)), int(m_rg.group(4)) - 1
                        for rr in range(max(0, min(r1, r2)), min(nrows, max(r1, r2) + 1)):
                            for cc in range(max(0, min(c1, c2)), min(len(rows[rr]), max(c1, c2) + 1)):
                                nv = _to_num(rows[rr][cc])
                                if nv is not None:
                                    nums.append(nv)
                if fn == "SUM":
                    return sum(nums)
                if fn in ("AVG", "AVERAGE"):
                    return (sum(nums) / len(nums)) if nums else 0.0
                if fn == "COUNT":
                    return float(len(nums))
                if fn == "MIN":
                    return min(nums) if nums else 0.0
                if fn == "MAX":
                    return max(nums) if nums else 0.0
                return None

            # Cell reference arithmetic like B2*C2 or B2+C2-D2
            def _sub_ref(m: Any) -> str:
                cc = _col_idx(m.group(1))
                rr = int(m.group(2)) - 1
                if 0 <= rr < nrows and 0 <= cc < len(rows[rr]):
                    nv = _to_num(rows[rr][cc])
                    if nv is not None:
                        return repr(nv)
                return "0.0"

            subst = _re.sub(r"\b([A-Za-z]{1,2})(\d+)\b", _sub_ref, s)
            if not _re.fullmatch(r"[\d\s.+\-*/()eE]+", subst):
                return None
            try:
                return float(eval(subst, {"__builtins__": {}}, {}))  # noqa: S307
            except Exception:
                return None

        results: dict[str, float] = {}
        # Pass 1: collect explicit formulas from cells or stored table_formulas
        for r_i, row in enumerate(rows):
            for c_i, cell in enumerate(row):
                key = f"{r_i},{c_i}"
                raw_s = str(cell or "").strip()
                if raw_s.startswith("="):
                    formulas[key] = raw_s
        # Pass 2: evaluate row-by-row (so =B2*C2 evaluates before bottom =SUM(ABOVE))
        for r_i in range(nrows):
            for c_i in range(len(rows[r_i])):
                key = f"{r_i},{c_i}"
                f_str = formulas.get(key)
                if not f_str or not str(f_str).startswith("="):
                    continue
                val = _eval_expr(str(f_str)[1:], r_i, c_i)
                if val is not None:
                    rows[r_i][c_i] = _fmt_num(val)
                    results[key] = round(val, 6)
        target_blk["table_rows"] = rows
        target_blk["table_formulas"] = formulas
        if results:
            self.set_dirty(True)
            self._refresh_nav()
        return {"evaluated_cells": len(results), "results": results, "table_rows": rows}

    def export_encrypted_notebook_bundle(self, dest: str | Path, password: str) -> dict[str, Any]:
        """Export the full notebook into an AES-256-GCM authenticated encrypted bundle (.hnote.enc)."""
        import base64 as _b64
        import os as _os
        from cryptography.hazmat.primitives import hashes
        from cryptography.hazmat.primitives.ciphers.aead import AESGCM
        from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

        pw = str(password or "")
        if len(pw) < 4:
            raise ValueError("Password must be at least 4 characters")
        salt = _os.urandom(16)
        nonce = _os.urandom(12)
        iters = 200_000
        kdf = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters)
        key = kdf.derive(pw.encode("utf-8"))
        aad = b"HMS-ENOTE-ENC-V1"
        plaintext = json.dumps(self._nb_for_file(), ensure_ascii=False).encode("utf-8")
        ct = AESGCM(key).encrypt(nonce, plaintext, aad)
        envelope = {
            "magic": "HMS-ENOTE-ENC-V1",
            "kdf": "PBKDF2-HMAC-SHA256",
            "iterations": iters,
            "cipher": "AES-256-GCM",
            "salt_b64": _b64.b64encode(salt).decode("ascii"),
            "nonce_b64": _b64.b64encode(nonce).decode("ascii"),
            "ciphertext_b64": _b64.b64encode(ct).decode("ascii"),
        }
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(envelope, indent=2), encoding="utf-8")
        return {
            "path": str(out_p),
            "size_bytes": out_p.stat().st_size,
            "cipher": "AES-256-GCM",
            "iterations": iters,
        }

    def import_encrypted_notebook_bundle(self, src: str | Path, password: str) -> dict[str, Any]:
        """Decrypt, authenticate, and load a password-protected .hnote.enc notebook bundle."""
        import base64 as _b64
        from cryptography.hazmat.primitives import hashes
        from cryptography.hazmat.primitives.ciphers.aead import AESGCM
        from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

        env = json.loads(Path(src).read_text(encoding="utf-8"))
        if env.get("magic") != "HMS-ENOTE-ENC-V1":
            raise ValueError("Unsupported encrypted notebook format")
        salt = _b64.b64decode(env["salt_b64"])
        nonce = _b64.b64decode(env["nonce_b64"])
        ct = _b64.b64decode(env["ciphertext_b64"])
        iters = int(env.get("iterations") or 200_000)
        kdf = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters)
        key = kdf.derive(str(password or "").encode("utf-8"))
        try:
            plain = AESGCM(key).decrypt(nonce, ct, b"HMS-ENOTE-ENC-V1")
        except Exception as exc:
            raise ValueError("Invalid password or corrupted encrypted notebook") from exc
        nb = json.loads(plain.decode("utf-8"))
        self._adopt_notebook(nb)
        self.set_dirty(False)
        secs = self._nb.get("sections") or []
        total_pages = sum(len(s.get("pages") or []) for s in secs)
        return {"sections": len(secs), "pages": total_pages, "verified_auth": True}

    def export_page_to_slide_outline(
        self,
        dest_pptx: str | Path,
        *,
        sec_idx: int | None = None,
        page_idx: int | None = None,
    ) -> dict[str, Any]:
        """Convert a OneNote page into a structured multi-slide PowerPoint (.pptx) deck via hms_office_core."""
        import hms_office_core

        secs = self._nb.get("sections") or []
        si = self._sec_idx if sec_idx is None else max(0, min(len(secs) - 1, int(sec_idx)))
        sec = secs[si]
        pages = sec.get("pages") or []
        pi = self._page_idx if page_idx is None else max(0, min(len(pages) - 1, int(page_idx)))
        pg = pages[pi]
        ptitle = str(pg.get("title") or "Untitled Note")
        stitle = str(sec.get("title") or "Notebook")
        slides: list[dict[str, Any]] = [
            {
                "bg_color": "#FFFFFF",
                "layout_type": "title",
                "notes": f"Generated from HMS-ENOTE: {stitle} / {ptitle}",
                "elements": [
                    {
                        "id": "el_title",
                        "kind": "textbox",
                        "x_pt": 64.0,
                        "y_pt": 170.0,
                        "w_pt": 832.0,
                        "h_pt": 90.0,
                        "text": ptitle,
                        "font_family": "Calibri",
                        "font_size_pt": 36.0,
                        "bold": True,
                        "text_color": "#7719AA",
                        "align": "center",
                    },
                    {
                        "id": "el_sub",
                        "kind": "textbox",
                        "x_pt": 64.0,
                        "y_pt": 270.0,
                        "w_pt": 832.0,
                        "h_pt": 44.0,
                        "text": f"Section: {stitle}  |  HMS-ENOTE Export",
                        "font_family": "Calibri",
                        "font_size_pt": 18.0,
                        "text_color": "#475569",
                        "align": "center",
                    },
                ],
            }
        ]
        for bidx, blk in enumerate(pg.get("blocks") or [], 1):
            btitle = str(blk.get("title") or f"Section {bidx}").strip()
            bbody = str(blk.get("body") or "").strip()
            trows = blk.get("table_rows") or []
            elems: list[dict[str, Any]] = [
                {
                    "id": f"s{bidx}_hdr",
                    "kind": "textbox",
                    "x_pt": 56.0,
                    "y_pt": 36.0,
                    "w_pt": 848.0,
                    "h_pt": 52.0,
                    "text": btitle,
                    "font_family": "Calibri",
                    "font_size_pt": 26.0,
                    "bold": True,
                    "text_color": "#1E293B",
                }
            ]
            if trows:
                elems.append(
                    {
                        "id": f"s{bidx}_tbl",
                        "kind": "table",
                        "x_pt": 56.0,
                        "y_pt": 110.0,
                        "w_pt": 848.0,
                        "h_pt": min(360.0, max(120.0, float(len(trows) * 44))),
                        "table_rows": [[str(c or "") for c in r] for r in trows],
                    }
                )
            elif bbody:
                elems.append(
                    {
                        "id": f"s{bidx}_body",
                        "kind": "textbox",
                        "x_pt": 56.0,
                        "y_pt": 110.0,
                        "w_pt": 848.0,
                        "h_pt": 370.0,
                        "text": bbody,
                        "font_family": "Calibri",
                        "font_size_pt": 18.0,
                        "list_kind": "bullet",
                        "text_color": "#334155",
                    }
                )
            slides.append({"bg_color": "#FFFFFF", "layout_type": "content", "elements": elems})
        out_p = Path(dest_pptx)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        deck = {"slide_width_pt": 960.0, "slide_height_pt": 540.0, "doc_title": ptitle, "doc_author": "HMS-ENOTE", "slides": slides}
        hms_office_core.ppt_write_pptx_json(json.dumps(deck, ensure_ascii=False), str(out_p), False)
        return {"path": str(out_p), "slide_count": len(slides), "source_page": ptitle}

    # ── Round 30 OneNote Pro Parity: Glossary Index, Searchable Docs Site, Action-Item Kanban & Markdown Folder Import ──

    def build_notebook_glossary_index(self, *, create_page: bool = False) -> dict[str, Any]:
        """Extract 'Term :: Definition' and '**Term**: Definition' entries across all sections into a sorted A-Z glossary."""
        entries: list[dict[str, str]] = []
        seen_terms: set[str] = set()
        pat_dbl = re.compile(r"^\s*([^:\n]{2,60}?)\s*::\s*(.+?)\s*$")
        pat_bold = re.compile(r"^\s*\*\*([^*]{2,60}?)\*\*\s*:\s*(.+?)\s*$")
        for sec in self._nb.get("sections") or []:
            stitle = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                ptitle = str(pg.get("title") or "")
                for blk in pg.get("blocks") or []:
                    for ln in str(blk.get("body") or "").splitlines():
                        m = pat_dbl.match(ln) or pat_bold.match(ln)
                        if m:
                            term = m.group(1).strip()
                            defn = m.group(2).strip()
                            key = term.lower()
                            if term and defn and key not in seen_terms:
                                seen_terms.add(key)
                                entries.append(
                                    {
                                        "term": term,
                                        "definition": defn,
                                        "section": stitle,
                                        "page": ptitle,
                                    }
                                )
        entries.sort(key=lambda e: e["term"].lower())
        created_page_id = ""
        if create_page and entries and not self._read_only:
            trows = [["Term", "Definition", "Source Page"]] + [
                [e["term"], e["definition"], f"{e['section']} / {e['page']}"] for e in entries
            ]
            now_s = _dt.datetime.now().strftime("%Y-%m-%d %H:%M")
            gid = f"gloss_{uuid.uuid4().hex[:6]}"
            new_pg: dict[str, Any] = {
                "id": gid,
                "title": "Glossary Index (A-Z)",
                "created_at": now_s,
                "updated_at": now_s,
                "level": 0,
                "tags_meta": ["glossary", "auto"],
                "blocks": [
                    {
                        "id": f"gl_tbl_{uuid.uuid4().hex[:5]}",
                        "x": 36.0,
                        "y": 32.0,
                        "w": 620.0,
                        "title": f"Glossary ({len(entries)} terms)",
                        "body": "",
                        "tag": "",
                        "table_rows": trows,
                    }
                ],
                "ink_strokes": [],
            }
            self._push_nb_undo()
            secs = self._nb.get("sections") or []
            if secs:
                secs[self._sec_idx].setdefault("pages", []).append(new_pg)
                created_page_id = gid
                self._refresh_nav()
                self._on_mutated()
        return {"term_count": len(entries), "entries": entries, "created_page_id": created_page_id}

    def export_notebook_searchable_site(self, dest_dir: str | Path) -> dict[str, Any]:
        """Export notebook into a searchable static HTML docs site with search-index.json, native tables, and rewritten hms-note:// links."""
        import html as _html

        root = Path(dest_dir)
        root.mkdir(parents=True, exist_ok=True)
        secs = self._nb.get("sections") or []
        id_to_file: dict[str, str] = {}
        title_to_file: dict[str, str] = {}
        entries: list[tuple[str, str, dict[str, Any], str]] = []
        for si, sec in enumerate(secs):
            stitle = str(sec.get("title") or f"Section {si + 1}")
            scol = str(sec.get("color") or "#4D7C0F")
            for pi, pg in enumerate(sec.get("pages") or []):
                pid = str(pg.get("id") or f"s{si}_p{pi}")
                fname = f"doc_{re.sub(r'[^A-Za-z0-9_-]+', '_', pid)}.html"
                id_to_file[pid] = fname
                title_to_file[str(pg.get("title") or "").strip().lower()] = fname
                entries.append((stitle, scol, pg, fname))
        nav_html = "".join(
            f'<a class="nav-link" href="{_html.escape(fn)}" data-title="{_html.escape(str(pg.get("title") or "").lower())}">'
            f'<span class="dot" style="background:{_html.escape(sc)}"></span>{_html.escape(str(pg.get("title") or "Untitled"))}</a>'
            for _st, sc, pg, fn in entries
        )
        search_docs: list[dict[str, str]] = []
        nb_title = str(self._nb.get("title") or "HMS-ENOTE Docs")
        css = (
            ":root{--bg:#f8fafc;--card:#fff;--fg:#0f172a;--border:#e2e8f0;--accent:#4D7C0F}"
            "body.dark{--bg:#0f172a;--card:#1e293b;--fg:#f1f5f9;--border:#334155;--accent:#A3E635}"
            "body{margin:0;font-family:'Segoe UI',sans-serif;background:var(--bg);color:var(--fg);display:flex;min-height:100vh}"
            "aside{width:270px;background:var(--card);border-right:1px solid var(--border);padding:16px;box-sizing:border-box}"
            "aside input{width:100%;padding:7px 10px;border:1px solid var(--border);border-radius:6px;margin-bottom:10px;box-sizing:border-box}"
            "a.nav-link{display:flex;align-items:center;gap:8px;padding:6px 8px;color:var(--fg);text-decoration:none;border-radius:5px;font-size:13px}"
            "a.nav-link:hover{background:rgba(119,25,170,.12)}.dot{width:8px;height:8px;border-radius:50%;display:inline-block}"
            "main{flex:1;padding:28px 36px;max-width:900px}.card{background:var(--card);border:1px solid var(--border);border-radius:8px;padding:16px;margin-bottom:14px}"
            "table{width:100%;border-collapse:collapse;margin-top:8px}th,td{border:1px solid var(--border);padding:6px 10px;text-align:left}"
            "th{background:rgba(119,25,170,.1)}"
        )

        def _rewrite_links(text: str) -> str:
            esc = _html.escape(text)
            esc = re.sub(
                r"hms-note://([A-Za-z0-9_/-]+)",
                lambda m: (
                    f'<a href="{_html.escape(id_to_file[m.group(1).split("/")[-1]])}">{m.group(0)}</a>'
                    if m.group(1).split("/")[-1] in id_to_file
                    else m.group(0)
                ),
                esc,
            )
            esc = re.sub(
                r"\[\[([^\]]+)\]\]",
                lambda m: (
                    f'<a href="{_html.escape(title_to_file[m.group(1).strip().lower()])}">{m.group(1)}</a>'
                    if m.group(1).strip().lower() in title_to_file
                    else m.group(0)
                ),
                esc,
            )
            return esc.replace("\n", "<br>")

        js = (
            "<script>function filterNav(q){q=q.toLowerCase();document.querySelectorAll('a.nav-link').forEach(a=>{"
            "a.style.display=a.dataset.title.includes(q)?'flex':'none';});}"
            "function toggleDark(){document.body.classList.toggle('dark');}</script>"
        )
        for stitle, _scol, pg, fname in entries:
            cards: list[str] = []
            text_chunks: list[str] = []
            for blk in pg.get("blocks") or []:
                bt = str(blk.get("title") or "")
                bb = str(blk.get("body") or "")
                text_chunks.extend([bt, bb])
                tbl_html = ""
                trows = blk.get("table_rows") or []
                if trows:
                    hdr = "".join(f"<th>{_html.escape(str(c))}</th>" for c in trows[0])
                    bdy = "".join(
                        "<tr>" + "".join(f"<td>{_html.escape(str(c))}</td>" for c in r) + "</tr>"
                        for r in trows[1:]
                    )
                    tbl_html = f"<table><thead><tr>{hdr}</tr></thead><tbody>{bdy}</tbody></table>"
                cards.append(
                    f'<div class="card">{f"<h3>{_html.escape(bt)}</h3>" if bt else ""}<div>{_rewrite_links(bb)}</div>{tbl_html}</div>'
                )
            search_docs.append(
                {
                    "file": fname,
                    "section": stitle,
                    "title": str(pg.get("title") or "Untitled"),
                    "excerpt": " ".join(text_chunks)[:400],
                }
            )
            page_html = (
                f'<!doctype html><html lang="en"><head><meta charset="utf-8"><title>{_html.escape(str(pg.get("title") or nb_title))}</title>'
                f"<style>{css}</style></head><body>"
                f'<aside><h2>{_html.escape(nb_title)}</h2>'
                f'<input type="search" placeholder="Filter pages..." oninput="filterNav(this.value)"/>'
                f'<button onclick="toggleDark()" style="margin-bottom:10px">Theme</button>{nav_html}</aside>'
                f'<main><h1>{_html.escape(str(pg.get("title") or "Untitled"))}</h1>{"".join(cards)}</main>{js}</body></html>'
            )
            (root / fname).write_text(page_html, encoding="utf-8")
        (root / "search-index.json").write_text(json.dumps(search_docs, ensure_ascii=False, indent=2), encoding="utf-8")
        idx_html = (
            f'<!doctype html><html lang="en"><head><meta charset="utf-8"><title>{_html.escape(nb_title)}</title><style>{css}</style></head><body>'
            f'<aside><h2>{_html.escape(nb_title)}</h2><input type="search" placeholder="Filter pages..." oninput="filterNav(this.value)"/>'
            f'<button onclick="toggleDark()" style="margin-bottom:10px">Theme</button>{nav_html}</aside>'
            f'<main><h1>{_html.escape(nb_title)}</h1><p>Searchable static wiki: {len(entries)} page(s) indexed in search-index.json.</p></main>{js}</body></html>'
        )
        (root / "index.html").write_text(idx_html, encoding="utf-8")
        return {
            "dest_dir": str(root),
            "index_path": str(root / "index.html"),
            "search_index_path": str(root / "search-index.json"),
            "page_count": len(entries),
        }

    def build_action_item_kanban_board(self, *, create_page: bool = False) -> dict[str, Any]:
        """Scan every checklist/tag item across all sections into todo/in_progress/done columns with @owner extraction."""
        columns: dict[str, list[dict[str, str]]] = {"todo": [], "in_progress": [], "done": []}
        owner_re = re.compile(r"@([A-Za-z0-9_.-]+)")
        for sec in self._nb.get("sections") or []:
            stitle = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                ptitle = str(pg.get("title") or "")
                for blk in pg.get("blocks") or []:
                    btag = str(blk.get("tag") or "").strip().lower()
                    body = str(blk.get("body") or "")
                    matched_line = False
                    for ln in body.splitlines():
                        s = ln.strip()
                        col = ""
                        txt = ""
                        if s.startswith(("[ ] ", "- [ ] ")):
                            col = "todo"
                            txt = s.split("] ", 1)[1].strip()
                        elif s.startswith(("[~] ", "- [~] ", "[/] ", "- [/] ")):
                            col = "in_progress"
                            txt = s.split("] ", 1)[1].strip()
                        elif s.startswith(("[x] ", "[X] ", "- [x] ", "- [X] ")):
                            col = "done"
                            txt = s.split("] ", 1)[1].strip()
                        if col and txt:
                            matched_line = True
                            om = owner_re.search(txt)
                            columns[col].append(
                                {
                                    "text": txt,
                                    "owner": om.group(1) if om else "",
                                    "section": stitle,
                                    "page": ptitle,
                                }
                            )
                    if not matched_line and btag in ("todo", "todo_done", "important", "question"):
                        col = "done" if btag == "todo_done" else ("in_progress" if btag in ("important", "question") else "todo")
                        txt = str(blk.get("title") or body.splitlines()[0] if body.strip() else "").strip()
                        if txt:
                            om = owner_re.search(f"{txt} {body}")
                            columns[col].append({"text": txt, "owner": om.group(1) if om else "", "section": stitle, "page": ptitle})
        total = sum(len(v) for v in columns.values())
        done_pct = round((len(columns["done"]) / total * 100.0), 1) if total else 0.0
        created_page_id = ""
        if create_page and total > 0 and not self._read_only:
            trows = [["Status", "Action Item", "Owner", "Source"]]
            for st_key, label in (("todo", "To Do"), ("in_progress", "In Progress"), ("done", "Done")):
                for it in columns[st_key]:
                    trows.append([label, it["text"], f"@{it['owner']}" if it["owner"] else "-", f"{it['section']} / {it['page']}"])
            now_s = _dt.datetime.now().strftime("%Y-%m-%d %H:%M")
            kid = f"kanban_{uuid.uuid4().hex[:6]}"
            new_pg: dict[str, Any] = {
                "id": kid,
                "title": "Action Item Kanban Board",
                "created_at": now_s,
                "updated_at": now_s,
                "level": 0,
                "tags_meta": ["kanban", "tasks"],
                "blocks": [
                    {
                        "id": f"kb_tbl_{uuid.uuid4().hex[:5]}",
                        "x": 36.0,
                        "y": 32.0,
                        "w": 660.0,
                        "title": f"Action Items ({done_pct}% done)",
                        "body": "",
                        "tag": "",
                        "table_rows": trows,
                    }
                ],
                "ink_strokes": [],
            }
            self._push_nb_undo()
            secs = self._nb.get("sections") or []
            if secs:
                secs[self._sec_idx].setdefault("pages", []).append(new_pg)
                created_page_id = kid
                self._refresh_nav()
                self._on_mutated()
        return {
            "total_items": total,
            "completion_pct": done_pct,
            "counts": {k: len(v) for k, v in columns.items()},
            "columns": columns,
            "created_page_id": created_page_id,
        }

    def import_markdown_folder(
        self,
        src_dir: str | Path,
        *,
        section_title: str = "Imported Markdown",
    ) -> dict[str, Any]:
        """Recursively import all .md files from ``src_dir`` into a dedicated notebook section."""
        if self._read_only:
            return {"imported_count": 0, "section_title": section_title, "page_titles": []}
        root = Path(src_dir)
        md_files = sorted(p for p in root.rglob("*.md") if p.is_file())
        if not md_files:
            return {"imported_count": 0, "section_title": section_title, "page_titles": []}
        self._push_nb_undo()
        secs = self._nb.setdefault("sections", [])
        sec_title = str(section_title or "Imported Markdown").strip() or "Imported Markdown"
        new_sec_idx = len(secs)
        secs.append(
            {
                "id": f"sec_{uuid.uuid4().hex[:6]}",
                "title": sec_title,
                "color": "#0F766E",
                "pages": [],
            }
        )
        imported_titles: list[str] = []
        for md_p in md_files:
            pg = self.import_markdown_file(md_p, sec_idx=new_sec_idx)
            if pg:
                imported_titles.append(str(pg.get("title") or md_p.stem))
        self._sec_idx = new_sec_idx
        self._page_idx = max(0, len(secs[new_sec_idx]["pages"]) - 1)
        self._refresh_nav()
        self._on_mutated()
        return {
            "section_index": new_sec_idx,
            "section_title": sec_title,
            "imported_count": len(imported_titles),
            "page_titles": imported_titles,
        }

    # ── Round 31 OneNote Pro Parity: SVG Mind Map, Code Snippets Catalog, SM-2 Flashcards & Duplicate Page Merger ──

    def build_mindmap_svg_from_notebook(
        self,
        dest_svg: str | Path,
        *,
        root_title: str = "",
    ) -> dict[str, Any]:
        """Generate a horizontal hierarchical SVG Mind Map from Notebook -> Sections -> Pages -> Block Titles."""
        from xml.sax.saxutils import escape as _xesc

        secs = self._nb.get("sections") or []
        nb_title = str(root_title or self._nb.get("title") or "HMS Notebook").strip() or "HMS Notebook"
        palette = ("#4D7C0F", "#185ABD", "#0F766E", "#C43E1C", "#D97706", "#2563EB")

        # Count vertical leaf slots
        leaf_rows: list[tuple[int, dict[str, Any], dict[str, Any]]] = []
        for si, sec in enumerate(secs):
            pgs = sec.get("pages") or []
            if not pgs:
                leaf_rows.append((si, sec, {"title": "(Empty)", "blocks": []}))
            else:
                for pg in pgs:
                    leaf_rows.append((si, sec, pg))

        row_h = 56
        total_h = max(240, len(leaf_rows) * row_h + 60)
        total_w = 960
        root_x, root_y = 32, total_h // 2

        svg_parts = [
            f'<svg xmlns="http://www.w3.org/2000/svg" width="{total_w}" height="{total_h}" viewBox="0 0 {total_w} {total_h}">',
            f'<rect width="{total_w}" height="{total_h}" fill="#F8FAFC"/>',
        ]
        # Group rows by section for balanced section anchor Y
        sec_y_map: dict[int, list[int]] = {}
        for r_i, (si, _sec, _pg) in enumerate(leaf_rows):
            sec_y_map.setdefault(si, []).append(40 + r_i * row_h)

        node_count = 1
        edge_count = 0
        for si, sec in enumerate(secs):
            ys = sec_y_map.get(si) or [root_y]
            sy = sum(ys) // len(ys)
            scol = str(sec.get("color") or palette[si % len(palette)])
            sx = 270
            # Cubic curve root -> section
            svg_parts.append(
                f'<path d="M {root_x + 170} {root_y} C {root_x + 220} {root_y}, {sx - 45} {sy}, {sx} {sy}" fill="none" stroke="{_xesc(scol)}" stroke-width="2.4"/>'
            )
            edge_count += 1
            svg_parts.append(
                f'<rect x="{sx}" y="{sy - 16}" width="170" height="32" rx="8" fill="{_xesc(scol)}"/>'
                f'<text x="{sx + 85}" y="{sy + 5}" fill="#FFFFFF" font-family="Segoe UI, Arial" font-size="12" font-weight="bold" text-anchor="middle">{_xesc(str(sec.get("title") or f"Section {si+1}")[:22])}</text>'
            )
            node_count += 1

        for r_i, (si, sec, pg) in enumerate(leaf_rows):
            py = 40 + r_i * row_h
            ys = sec_y_map.get(si) or [py]
            sy = sum(ys) // len(ys)
            scol = str(sec.get("color") or palette[si % len(palette)])
            px = 505
            svg_parts.append(
                f'<path d="M 440 {sy} C 472 {sy}, 472 {py}, {px} {py}" fill="none" stroke="{_xesc(scol)}" stroke-width="1.6" stroke-opacity="0.8"/>'
            )
            edge_count += 1
            pt = str(pg.get("title") or "Untitled")[:26]
            blks = pg.get("blocks") or []
            svg_parts.append(
                f'<rect x="{px}" y="{py - 14}" width="195" height="28" rx="6" fill="#FFFFFF" stroke="{_xesc(scol)}" stroke-width="1.4"/>'
                f'<text x="{px + 10}" y="{py + 4}" fill="#0F172A" font-family="Segoe UI, Arial" font-size="11">{_xesc(pt)}</text>'
            )
            node_count += 1
            chip_titles = [str(b.get("title") or "").strip() for b in blks if str(b.get("title") or "").strip()][:2]
            if chip_titles:
                chip_txt = " · ".join(c[:18] for c in chip_titles)
                svg_parts.append(
                    f'<line x1="{px + 195}" y1="{py}" x2="{px + 220}" y2="{py}" stroke="#94A3B8" stroke-width="1.2"/>'
                    f'<rect x="{px + 220}" y="{py - 12}" width="205" height="24" rx="12" fill="#F1F5F9" stroke="#CBD5E1"/>'
                    f'<text x="{px + 230}" y="{py + 4}" fill="#475569" font-family="Segoe UI, Arial" font-size="10">{_xesc(chip_txt[:32])}</text>'
                )
                node_count += 1
                edge_count += 1

        # Draw root card last so it sits cleanly above branch roots
        svg_parts.append(
            f'<rect x="{root_x}" y="{root_y - 22}" width="170" height="44" rx="10" fill="#1E293B"/>'
            f'<text x="{root_x + 85}" y="{root_y + 5}" fill="#FFFFFF" font-family="Segoe UI, Arial" font-size="13" font-weight="bold" text-anchor="middle">{_xesc(nb_title[:20])}</text>'
        )
        svg_parts.append("</svg>")
        svg_text = "\n".join(svg_parts) + "\n"
        out_p = Path(dest_svg)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(svg_text, encoding="utf-8")
        return {
            "path": str(out_p),
            "root_title": nb_title,
            "sections": len(secs),
            "nodes": node_count,
            "edges": edge_count,
            "bytes": len(svg_text.encode("utf-8")),
        }

    def extract_code_snippets_catalog(self, *, language_filter: str = "") -> dict[str, Any]:
        """Scan every notebook page for fenced Markdown code blocks (```lang ... ```) and build a searchable catalog."""
        import re as _re

        lang_f = str(language_filter or "").strip().lower()
        fence_re = _re.compile(r"```([A-Za-z0-9_+#.-]*)\s*\n(.*?)```", _re.DOTALL)
        snippets: list[dict[str, Any]] = []
        lang_counts: dict[str, int] = {}
        for sec in self._nb.get("sections") or []:
            stitle = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                ptitle = str(pg.get("title") or "")
                for blk in pg.get("blocks") or []:
                    body = str(blk.get("body") or "")
                    for m in fence_re.finditer(body):
                        lang = (m.group(1) or "text").strip().lower() or "text"
                        code = m.group(2).rstrip("\r\n")
                        lang_counts[lang] = lang_counts.get(lang, 0) + 1
                        if lang_f and lang != lang_f:
                            continue
                        snippets.append({
                            "language": lang,
                            "code": code,
                            "line_count": len(code.splitlines()) if code else 0,
                            "section": stitle,
                            "page": ptitle,
                            "block_id": str(blk.get("id") or ""),
                            "block_title": str(blk.get("title") or ""),
                        })
        return {
            "total_snippets": len(snippets),
            "language_filter": lang_f,
            "languages": lang_counts,
            "snippets": snippets,
        }

    def compute_spaced_repetition_flashcards(
        self,
        *,
        deck_tag: str = "",
        review_results: dict[str, int] | None = None,
        reference_date: str = "",
    ) -> dict[str, Any]:
        """Parse Q:/A: and Term :: Definition flashcards across notebook pages and compute SM-2 review schedules."""
        import datetime as _dt
        import hashlib as _hl

        tag_f = str(deck_tag or "").strip().lower()
        today = (
            _dt.date.fromisoformat(str(reference_date).strip()[:10])
            if str(reference_date or "").strip()
            else _dt.date.today()
        )
        sm2_store = self._nb.setdefault("flashcard_sm2", {})
        cards: list[dict[str, Any]] = []
        seen_ids: set[str] = set()

        for sec in self._nb.get("sections") or []:
            stitle = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                ptitle = str(pg.get("title") or "")
                ptags = {str(t).strip().lower() for t in (pg.get("tags_meta") or [])}
                for blk in pg.get("blocks") or []:
                    btag = str(blk.get("tag") or "").strip().lower()
                    if tag_f and tag_f not in ptags and btag != tag_f:
                        continue
                    lines = str(blk.get("body") or "").splitlines()
                    pending_q: str | None = None
                    for raw_ln in lines:
                        ln = raw_ln.strip()
                        if not ln:
                            continue
                        if ln.startswith(("Q:", "q:")):
                            pending_q = ln[2:].strip()
                        elif ln.startswith(("A:", "a:")) and pending_q:
                            q_txt, a_txt = pending_q, ln[2:].strip()
                            pending_q = None
                            cid = _hl.sha256(q_txt.lower().encode("utf-8")).hexdigest()[:10]
                            if cid not in seen_ids:
                                seen_ids.add(cid)
                                cards.append({"id": cid, "question": q_txt, "answer": a_txt, "section": stitle, "page": ptitle})
                        elif "::" in ln:
                            left, right = ln.split("::", 1)
                            q_txt, a_txt = left.strip(), right.strip()
                            if q_txt and a_txt:
                                cid = _hl.sha256(q_txt.lower().encode("utf-8")).hexdigest()[:10]
                                if cid not in seen_ids:
                                    seen_ids.add(cid)
                                    cards.append({"id": cid, "question": q_txt, "answer": a_txt, "section": stitle, "page": ptitle})

        mutated = False
        due_count = 0
        out_cards: list[dict[str, Any]] = []
        for c in cards:
            cid = c["id"]
            st = dict(sm2_store.get(cid) or {"easiness": 2.5, "interval_days": 0, "repetitions": 0, "next_review_date": today.isoformat()})
            if review_results and cid in review_results:
                q = max(0, min(5, int(review_results[cid])))
                ef = float(st.get("easiness", 2.5))
                reps = int(st.get("repetitions", 0))
                iv = int(st.get("interval_days", 0))
                ef_new = max(1.3, ef + 0.1 - (5 - q) * (0.08 + (5 - q) * 0.02))
                if q < 3:
                    reps = 0
                    iv = 1
                else:
                    reps += 1
                    if reps == 1:
                        iv = 1
                    elif reps == 2:
                        iv = 6
                    else:
                        iv = max(1, int(round(iv * ef_new)))
                st = {
                    "easiness": round(ef_new, 3),
                    "interval_days": iv,
                    "repetitions": reps,
                    "next_review_date": (today + _dt.timedelta(days=iv)).isoformat(),
                }
                sm2_store[cid] = st
                mutated = True
            is_due = str(st.get("next_review_date") or "") <= today.isoformat()
            if is_due:
                due_count += 1
            out_cards.append({**c, **st, "is_due": is_due})

        if mutated and not self._read_only:
            self._on_mutated()
        return {
            "reference_date": today.isoformat(),
            "deck_tag": tag_f,
            "card_count": len(out_cards),
            "due_count": due_count,
            "cards": out_cards,
        }

    def merge_duplicate_pages(self, *, dry_run: bool = True) -> dict[str, Any]:
        """Detect duplicate page titles across notebook sections and optionally merge unique blocks into primary pages."""
        secs = self._nb.get("sections") or []
        groups: dict[str, list[tuple[int, int, dict[str, Any]]]] = {}
        for si, sec in enumerate(secs):
            for pi, pg in enumerate(sec.get("pages") or []):
                norm = " ".join(str(pg.get("title") or "").strip().lower().split())
                if not norm:
                    continue
                groups.setdefault(norm, []).append((si, pi, pg))

        dup_groups = {k: v for k, v in groups.items() if len(v) >= 2}
        report_groups: list[dict[str, Any]] = []
        merged_blocks = 0
        to_remove: list[tuple[int, int]] = []

        if dup_groups and not dry_run and not self._read_only:
            self._push_nb_undo()

        for norm_title, entries in sorted(dup_groups.items()):
            primary_si, primary_pi, primary_pg = entries[0]
            existing_sigs = {
                (str(b.get("title") or "").strip().lower(), str(b.get("body") or "").strip())
                for b in (primary_pg.get("blocks") or [])
            }
            max_y = max((float(b.get("y", 24.0)) + 140.0 for b in (primary_pg.get("blocks") or [])), default=32.0)
            added_here = 0
            for sec_i, pg_i, dup_pg in entries[1:]:
                to_remove.append((sec_i, pg_i))
                if not dry_run and not self._read_only:
                    for b in dup_pg.get("blocks") or []:
                        sig = (str(b.get("title") or "").strip().lower(), str(b.get("body") or "").strip())
                        if sig not in existing_sigs:
                            existing_sigs.add(sig)
                            nb_blk = dict(b)
                            nb_blk["id"] = f"mblk_{uuid.uuid4().hex[:6]}"
                            nb_blk["y"] = round(max_y, 1)
                            max_y += 140.0
                            primary_pg.setdefault("blocks", []).append(nb_blk)
                            added_here += 1
                    ptags = primary_pg.setdefault("tags_meta", [])
                    for t in dup_pg.get("tags_meta") or []:
                        if t not in ptags:
                            ptags.append(t)
            merged_blocks += added_here
            report_groups.append({
                "normalized_title": norm_title,
                "primary_section_index": primary_si,
                "primary_page_index": primary_pi,
                "duplicate_count": len(entries) - 1,
                "blocks_merged": added_here,
            })

        removed = 0
        if to_remove and not dry_run and not self._read_only:
            for si, pi in sorted(to_remove, key=lambda pair: (pair[0], pair[1]), reverse=True):
                pgs = secs[si].get("pages") or []
                if 0 <= pi < len(pgs):
                    pgs.pop(pi)
                    removed += 1
            self._sec_idx = max(0, min(self._sec_idx, max(0, len(secs) - 1)))
            cur_pgs = secs[self._sec_idx].get("pages") or [] if secs else []
            self._page_idx = max(0, min(self._page_idx, max(0, len(cur_pgs) - 1)))
            self._refresh_nav()
            self._on_mutated()

        return {
            "dry_run": bool(dry_run),
            "duplicate_group_count": len(report_groups),
            "duplicates_found": len(to_remove),
            "blocks_merged": merged_blocks,
            "removed_pages": removed,
            "duplicate_groups": report_groups,
        }

    # ── Round 32 OneNote Pro Parity: Daily Journal, Obsidian Markdown Vault, Reading Time/Word Freq & EPUB 3 Export ──

    def create_or_open_daily_journal_page(
        self,
        date_iso: str = "",
        *,
        section_title: str = "Daily Journal",
    ) -> dict[str, Any]:
        """Idempotently open or create a structured Daily Journal note for ``date_iso``."""
        import datetime as _dt

        d_iso = str(date_iso or "").strip()[:10] or _dt.date.today().isoformat()
        page_title = f"{d_iso} — Daily Journal"
        secs = self._nb.setdefault("sections", [])
        sec_idx = next((i for i, s in enumerate(secs) if str(s.get("title") or "").strip().lower() == section_title.strip().lower()), -1)
        if sec_idx < 0:
            secs.append({"title": section_title, "color": "#0F766E", "pages": []})
            sec_idx = len(secs) - 1
        pages = secs[sec_idx].setdefault("pages", [])
        pg_idx = next((i for i, p in enumerate(pages) if str(p.get("title") or "").strip().lower() == page_title.lower()), -1)
        created = False
        if pg_idx < 0:
            created = True
            pages.append({
                "id": f"dj_{uuid.uuid4().hex[:8]}",
                "title": page_title,
                "created_at": d_iso,
                "modified_at": d_iso,
                "tags_meta": ["daily-journal", d_iso[:7]],
                "blocks": [
                    {
                        "id": f"djb1_{uuid.uuid4().hex[:6]}", "kind": "text",
                        "x": 28.0, "y": 24.0, "w": 520.0, "h": 110.0,
                        "text": f"# Top 3 Priorities ({d_iso})\n[ ] Priority 1\n[ ] Priority 2\n[ ] Priority 3",
                    },
                    {
                        "id": f"djb2_{uuid.uuid4().hex[:6]}", "kind": "text",
                        "x": 28.0, "y": 152.0, "w": 520.0, "h": 120.0,
                        "text": "## Notes & Decisions\n- ",
                    },
                    {
                        "id": f"djb3_{uuid.uuid4().hex[:6]}", "kind": "text",
                        "x": 28.0, "y": 290.0, "w": 520.0, "h": 95.0,
                        "text": "## End-of-Day Reflection\n- Wins:\n- Carry-over:",
                    },
                ],
            })
            pg_idx = len(pages) - 1
        self._sec_idx = sec_idx
        self._page_idx = pg_idx
        self._refresh_nav()
        if created:
            self._on_mutated()
        return {
            "created": created,
            "date_iso": d_iso,
            "section_title": str(secs[sec_idx].get("title") or section_title),
            "section_index": sec_idx,
            "page_index": pg_idx,
            "title": page_title,
        }

    def export_obsidian_markdown_vault(self, dest_dir: str | Path) -> dict[str, Any]:
        """Export the entire notebook as an Obsidian-compatible Markdown Vault with YAML frontmatter & assets."""
        import base64 as _b64

        def _slug(name: str, fallback: str) -> str:
            cleaned = re.sub(r'[<>:"/\\|?*]+', "_", str(name or "")).strip(" .")
            return cleaned[:80] or fallback

        root = Path(dest_dir)
        root.mkdir(parents=True, exist_ok=True)
        att_dir = root / "attachments"
        files_written: list[str] = []
        assets_written = 0
        img_seq = 0
        for si, sec in enumerate(self._nb.get("sections") or []):
            sec_name = str(sec.get("title") or f"Section_{si + 1}")
            sec_dir = root / _slug(sec_name, f"Section_{si + 1}")
            sec_dir.mkdir(parents=True, exist_ok=True)
            for pi, pg in enumerate(sec.get("pages") or []):
                pg_title = str(pg.get("title") or f"Page_{pi + 1}")
                tags = [str(t) for t in (pg.get("tags_meta") or []) if str(t).strip()]
                fm_lines = [
                    "---",
                    f'title: "{pg_title.replace(chr(34), chr(39))}"',
                    f'section: "{sec_name.replace(chr(34), chr(39))}"',
                    f"tags: [{', '.join(tags)}]",
                    "---",
                    "",
                    f"# {pg_title}",
                    "",
                ]
                for blk in pg.get("blocks") or []:
                    bkind = str(blk.get("kind") or "text")
                    if bkind == "image" and blk.get("image_b64"):
                        img_seq += 1
                        fname = _slug(str(blk.get("image_name") or f"asset_{img_seq}.png"), f"asset_{img_seq}.png")
                        att_dir.mkdir(parents=True, exist_ok=True)
                        try:
                            (att_dir / fname).write_bytes(_b64.b64decode(str(blk["image_b64"])))
                            fm_lines.append(f"![[{fname}]]")
                            fm_lines.append("")
                            assets_written += 1
                        except Exception:
                            pass
                    else:
                        txt = str(blk.get("text") or "").strip()
                        if txt:
                            fm_lines.append(txt)
                            fm_lines.append("")
                md_path = sec_dir / f"{_slug(pg_title, f'Page_{pi + 1}')}.md"
                md_path.write_text("\n".join(fm_lines).strip() + "\n", encoding="utf-8")
                files_written.append(str(md_path))
        return {
            "vault_dir": str(root),
            "markdown_count": len(files_written),
            "asset_count": assets_written,
            "files": files_written,
        }

    def compute_reading_time_and_word_frequency(
        self,
        *,
        top_n: int = 20,
        min_len: int = 4,
    ) -> dict[str, Any]:
        """Compute per-page reading time estimates (200 WPM) and top notebook vocabulary frequencies."""
        from collections import Counter as _Counter

        stop = {
            "this", "that", "with", "from", "have", "were", "will", "your", "into", "then",
            "than", "them", "they", "what", "when", "where", "which", "about", "there", "their",
        }
        mlen = max(2, int(min_len))
        counts: _Counter[str] = _Counter()
        pages_out: list[dict[str, Any]] = []
        total_words = 0
        for si, sec in enumerate(self._nb.get("sections") or []):
            for pi, pg in enumerate(sec.get("pages") or []):
                chunks = [str(pg.get("title") or "")]
                for blk in pg.get("blocks") or []:
                    t = str(blk.get("text") or "")
                    if t:
                        chunks.append(t)
                full_txt = "\n".join(chunks)
                tokens = re.findall(r"[A-Za-zÀ-ỹ0-9_]+", full_txt.lower())
                wc = len(tokens)
                total_words += wc
                for tok in tokens:
                    if len(tok) >= mlen and tok not in stop and not tok.isdigit():
                        counts[tok] += 1
                pages_out.append({
                    "section": str(sec.get("title") or f"Section {si + 1}"),
                    "page": str(pg.get("title") or f"Page {pi + 1}"),
                    "words": wc,
                    "reading_minutes": round(wc / 200.0, 2),
                })
        return {
            "total_pages": len(pages_out),
            "total_words": total_words,
            "total_reading_minutes": round(total_words / 200.0, 2),
            "top_words": [{"word": w, "count": int(c)} for w, c in counts.most_common(max(1, int(top_n)))],
            "pages": pages_out,
        }

    def export_notebook_epub(self, dest_epub: str | Path, *, author: str = "HMS-ENOTE") -> dict[str, Any]:
        """Export the notebook as a standards-compliant EPUB 3 e-book ZIP (uncompressed mimetype, OPF, nav & XHTML chapters)."""
        import html as _html
        import zipfile as _zf

        out_p = Path(dest_epub)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        book_title = str(self._nb.get("title") or "HMS-ENOTE Notebook")
        book_id = f"urn:uuid:{uuid.uuid4()}"
        chapters: list[tuple[str, str, str]] = []  # (id, href, title)
        chap_bodies: dict[str, str] = {}
        pictures: list[tuple[str, str, bytes]] = []  # (name, kind, content)

        def add_picture(raw: bytes, kind: str, alt: str, parts: list[str]) -> None:
            file = f"img_{len(pictures) + 1:03d}.{kind.split('+')[0]}"
            pictures.append((file, kind, raw))
            parts.append(f'<p><img src="{file}" alt="{_html.escape(alt)}"/></p>')

        for si, sec in enumerate(self._nb.get("sections") or [], 1):
            stitle = str(sec.get("title") or f"Section {si}")
            cid = f"chap_{si:02d}"
            href = f"{cid}.xhtml"
            parts = [f"<h1>{_html.escape(stitle)}</h1>"]
            for pg in [] if self.is_section_locked(si - 1) else sec.get("pages") or []:
                parts.append(f"<h2>{_html.escape(str(pg.get('title') or 'Untitled'))}</h2>")
                for blk in sorted(pg.get("blocks") or [], key=lambda b: (float(b.get("y") or 0), float(b.get("x") or 0))):
                    if blk.get("title"):
                        parts.append(f"<h3>{_html.escape(str(blk['title']))}</h3>")
                    parts += [f"<p>{_html.escape(para)}</p>" for para in str(blk.get("body") or blk.get("text") or "").splitlines() if para.strip()]
                    if rows := blk.get("table_rows"):
                        parts.append("<table>" + "".join("<tr>" + "".join(f"<td>{_html.escape(str(c))}</td>" for c in row) + "</tr>" for row in rows) + "</table>")
                    name = str(blk.get("image_name") or "")
                    data = blk.get("image_b64") or (self._nb.get("media") or {}).get(name)
                    kind = {"jpg": "jpeg", "jpeg": "jpeg", "png": "png", "gif": "gif", "webp": "webp", "svg": "svg+xml"}.get(name.rsplit(".", 1)[-1].lower())
                    if data and kind:
                        add_picture(base64.b64decode(data), kind, name, parts)
                    url = str(blk.get("link_url") or "").strip()
                    if url and not url.startswith("hms-note://"):
                        parts.append(f'<p><a href="{_html.escape(url)}">{_html.escape(url)}</a></p>')
                drawing = self._drawing_png(pg)[0]
                if drawing:
                    add_picture(drawing, "png", "", parts)
            xhtml = (
                '<?xml version="1.0" encoding="UTF-8"?>\n'
                '<!DOCTYPE html>\n'
                '<html xmlns="http://www.w3.org/1999/xhtml" lang="en">\n'
                f'<head><meta charset="utf-8"/><title>{_html.escape(stitle)}</title>'
                '<link rel="stylesheet" type="text/css" href="style.css"/></head>\n'
                f'<body>{"".join(parts)}</body></html>\n'
            )
            chapters.append((cid, href, stitle))
            chap_bodies[href] = xhtml

        container_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            '<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">\n'
            '  <rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles>\n'
            '</container>\n'
        )
        manifest_items = [
            '<item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/>',
            '<item id="css" href="style.css" media-type="text/css"/>',
        ]
        manifest_items += [f'<item id="{file.partition(".")[0]}" href="{file}" media-type="image/{kind}"/>' for file, kind, _raw in pictures]
        spine_items: list[str] = []
        nav_lis: list[str] = []
        for cid, href, stitle in chapters:
            manifest_items.append(f'<item id="{cid}" href="{href}" media-type="application/xhtml+xml"/>')
            spine_items.append(f'<itemref idref="{cid}"/>')
            nav_lis.append(f'<li><a href="{href}">{_html.escape(stitle)}</a></li>')

        opf_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            '<package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="pub-id">\n'
            '  <metadata xmlns:dc="http://purl.org/dc/elements/1.1/">\n'
            f'    <dc:identifier id="pub-id">{book_id}</dc:identifier>\n'
            f'    <dc:title>{_html.escape(book_title)}</dc:title>\n'
            f'    <dc:creator>{_html.escape(str(author or "HMS-ENOTE"))}</dc:creator>\n'
            f'    <dc:language>{self._lang}</dc:language>\n'
            f'    <meta property="dcterms:modified">{_dt.datetime.now(_dt.UTC):%Y-%m-%dT%H:%M:%SZ}</meta>\n'
            '  </metadata>\n'
            f'  <manifest>{"".join(manifest_items)}</manifest>\n'
            f'  <spine>{"".join(spine_items)}</spine>\n'
            '</package>\n'
        )
        nav_xhtml = (
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            '<!DOCTYPE html>\n'
            '<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops">\n'
            f'<head><meta charset="utf-8"/><title>{_html.escape(book_title)}</title></head>\n'
            f'<body><nav epub:type="toc"><h1>{tr("Mục lục", "Contents", "목차", lang=self._lang)}</h1><ol>{"".join(nav_lis)}</ol></nav></body></html>\n'
        )
        css = "body { font-family: Georgia, serif; line-height: 1.55; margin: 1.2em; color: #1F2937; }\nh1 { color: #0F172A; }\nimg { max-width: 100%; }\ntable { border-collapse: collapse; }\ntd { border: 1px solid #94A3B8; padding: 4px 8px; }\n"

        with _zf.ZipFile(out_p, "w") as zf:
            # EPUB 3 requires 'mimetype' as the very first entry, stored uncompressed with no extra fields.
            zf.writestr("mimetype", b"application/epub+zip", compress_type=_zf.ZIP_STORED)
            zf.writestr("META-INF/container.xml", container_xml.encode("utf-8"), compress_type=_zf.ZIP_DEFLATED)
            zf.writestr("OEBPS/content.opf", opf_xml.encode("utf-8"), compress_type=_zf.ZIP_DEFLATED)
            zf.writestr("OEBPS/nav.xhtml", nav_xhtml.encode("utf-8"), compress_type=_zf.ZIP_DEFLATED)
            zf.writestr("OEBPS/style.css", css.encode("utf-8"), compress_type=_zf.ZIP_DEFLATED)
            for href, xhtml in chap_bodies.items():
                zf.writestr(f"OEBPS/{href}", xhtml.encode("utf-8"), compress_type=_zf.ZIP_DEFLATED)
            for file, _kind, raw in pictures:
                zf.writestr(f"OEBPS/{file}", raw, compress_type=_zf.ZIP_STORED)
        return {
            "path": str(out_p),
            "chapter_count": len(chapters),
            "epub_bytes": out_p.stat().st_size,
        }

    # ── Round 33 OneNote Pro Parity: WikiLink Backlinks Graph, Cornell Study Note, Task Kanban Rollup & Self-Contained HTML Wiki ──

    def compute_notebook_backlinks_graph(self) -> dict[str, Any]:
        """Parse [[WikiLinks]] across all pages to compute nodes, directed edges, incoming backlinks, hubs & orphans."""
        title_to_node: dict[str, dict[str, Any]] = {}
        nodes: list[dict[str, Any]] = []
        for si, sec in enumerate(self._nb.get("sections") or []):
            stitle = str(sec.get("title") or f"Section {si + 1}")
            for pi, pg in enumerate(sec.get("pages") or []):
                ptitle = str(pg.get("title") or f"Page {pi + 1}").strip()
                nid = str(pg.get("id") or f"p_{si}_{pi}")
                nd = {"id": nid, "title": ptitle, "section": stitle, "in_degree": 0, "out_degree": 0}
                nodes.append(nd)
                title_to_node[ptitle.lower()] = nd

        edges: list[dict[str, str]] = []
        backlinks: dict[str, list[str]] = {n["title"]: [] for n in nodes}
        unresolved: list[str] = []
        link_re = re.compile(r"\[\[([^\[\]|]+)(?:\|[^\[\]]+)?\]\]")

        for si, sec in enumerate(self._nb.get("sections") or []):
            for pi, pg in enumerate(sec.get("pages") or []):
                src_title = str(pg.get("title") or f"Page {pi + 1}").strip()
                src_node = title_to_node.get(src_title.lower())
                raw_chunks = [str(blk.get("text") or blk.get("body") or "") for blk in (pg.get("blocks") or [])]
                seen_targets: set[str] = set()
                for m in link_re.finditer("\n".join(raw_chunks)):
                    tgt_raw = m.group(1).strip()
                    if not tgt_raw or tgt_raw.lower() in seen_targets:
                        continue
                    seen_targets.add(tgt_raw.lower())
                    tgt_node = title_to_node.get(tgt_raw.lower())
                    if tgt_node is None:
                        if tgt_raw not in unresolved:
                            unresolved.append(tgt_raw)
                        continue
                    edges.append({"source": src_title, "target": tgt_node["title"]})
                    if src_node is not None:
                        src_node["out_degree"] += 1
                    tgt_node["in_degree"] += 1
                    backlinks.setdefault(tgt_node["title"], []).append(src_title)

        orphans = [n["title"] for n in nodes if n["in_degree"] == 0 and n["out_degree"] == 0]
        hubs = sorted(
            [n["title"] for n in nodes if n["in_degree"] + n["out_degree"] > 0],
            key=lambda t: -(title_to_node[t.lower()]["in_degree"] + title_to_node[t.lower()]["out_degree"]),
        )[:5]
        return {
            "node_count": len(nodes),
            "edge_count": len(edges),
            "nodes": nodes,
            "edges": edges,
            "backlinks": backlinks,
            "orphans": orphans,
            "hubs": hubs,
            "unresolved_links": unresolved,
        }

    def create_cornell_study_note_page(
        self,
        topic: str,
        *,
        course: str = "",
        section_title: str = "Study Notes",
    ) -> dict[str, Any]:
        """Create a 3-zone Cornell Note-Taking page (Header, Left Cue Column, Right Main Notes, Bottom Summary Box)."""
        import datetime as _dt

        t_clean = str(topic or "Untitled Study Topic").strip()
        c_clean = str(course or "General").strip()
        today_s = _dt.date.today().isoformat()
        secs = self._nb.setdefault("sections", [])
        sec_idx = next(
            (i for i, s in enumerate(secs) if str(s.get("title") or "").strip().lower() == section_title.strip().lower()),
            -1,
        )
        if sec_idx < 0:
            secs.append({"title": section_title, "color": "#4F46E5", "pages": []})
            sec_idx = len(secs) - 1
        pages = secs[sec_idx].setdefault("pages", [])
        page_obj = {
            "id": f"cornell_{uuid.uuid4().hex[:8]}",
            "title": f"Cornell: {t_clean}",
            "created_at": today_s,
            "modified_at": today_s,
            "tags_meta": ["cornell-note", c_clean.lower().replace(" ", "-")],
            "blocks": [
                {
                    "id": f"cn_hdr_{uuid.uuid4().hex[:6]}", "kind": "text",
                    "x": 24.0, "y": 20.0, "w": 640.0, "h": 64.0,
                    "text": f"# {t_clean}\nCourse: {c_clean}  |  Date: {today_s}",
                },
                {
                    "id": f"cn_cue_{uuid.uuid4().hex[:6]}", "kind": "text",
                    "x": 24.0, "y": 98.0, "w": 200.0, "h": 270.0,
                    "text": "## Cues & Questions\n- Key term 1?\n- Why does it matter?\n- How does it connect?",
                },
                {
                    "id": f"cn_main_{uuid.uuid4().hex[:6]}", "kind": "text",
                    "x": 238.0, "y": 98.0, "w": 426.0, "h": 270.0,
                    "text": f"## Main Notes ({t_clean})\n- Core concept definition\n- Supporting evidence & formulas\n- Examples & edge cases",
                },
                {
                    "id": f"cn_sum_{uuid.uuid4().hex[:6]}", "kind": "text",
                    "x": 24.0, "y": 384.0, "w": 640.0, "h": 92.0,
                    "text": "## Summary (3-Sentence Synthesis)\n- Key takeaway:",
                },
            ],
        }
        pages.append(page_obj)
        self._sec_idx = sec_idx
        self._page_idx = len(pages) - 1
        self._refresh_nav()
        self._on_mutated()
        return {
            "section_index": sec_idx,
            "page_index": self._page_idx,
            "page_id": page_obj["id"],
            "title": page_obj["title"],
            "block_count": len(page_obj["blocks"]),
        }

    def run_task_kanban_rollup(self) -> dict[str, Any]:
        """Roll up [ ] (todo), [~]/[! ] (in_progress) and [x]/[X] (done) tasks across all pages into Kanban columns."""
        task_re = re.compile(r"^\s*(?:[-*]\s+)?\[([ xX~!])\]\s*(.+)$")
        columns: dict[str, list[dict[str, Any]]] = {"todo": [], "in_progress": [], "done": []}
        for si, sec in enumerate(self._nb.get("sections") or []):
            stitle = str(sec.get("title") or f"Section {si + 1}")
            for pi, pg in enumerate(sec.get("pages") or []):
                ptitle = str(pg.get("title") or f"Page {pi + 1}")
                for blk in pg.get("blocks") or []:
                    txt = str(blk.get("text") or blk.get("body") or "")
                    for line in txt.splitlines():
                        m = task_re.match(line)
                        if not m:
                            continue
                        mark, desc = m.group(1), m.group(2).strip()
                        if mark in ("x", "X"):
                            col = "done"
                        elif mark in ("~", "!"):
                            col = "in_progress"
                        else:
                            col = "todo"
                        columns[col].append({
                            "section": stitle,
                            "page": ptitle,
                            "status": col,
                            "text": desc,
                        })
        total = sum(len(v) for v in columns.values())
        done_n = len(columns["done"])
        return {
            "total_tasks": total,
            "todo_count": len(columns["todo"]),
            "in_progress_count": len(columns["in_progress"]),
            "done_count": done_n,
            "completion_pct": round(100.0 * done_n / max(1, total), 1) if total else 0.0,
            "columns": columns,
        }

    def export_notebook_self_contained_html_wiki(self, dest_html: str | Path) -> dict[str, Any]:
        """Export the entire notebook as a single self-contained HTML5 Knowledge Wiki with sidebar, instant JS search & clickable [[WikiLinks]]."""
        import html as _html

        out_p = Path(dest_html)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        nb_title = str(self._nb.get("title") or "HMS-ENOTE Knowledge Wiki")
        slug_map: dict[str, str] = {}
        pages_meta: list[dict[str, Any]] = []
        seq = 0
        for si, sec in enumerate(self._nb.get("sections") or []):
            stitle = str(sec.get("title") or f"Section {si + 1}")
            for pi, pg in enumerate(sec.get("pages") or []):
                seq += 1
                ptitle = str(pg.get("title") or f"Page {pi + 1}").strip()
                anchor = f"pg-{seq}"
                slug_map[ptitle.lower()] = anchor
                pages_meta.append({"anchor": anchor, "section": stitle, "title": ptitle, "pg": pg})

        link_re = re.compile(r"\[\[([^\[\]|]+)(?:\|([^\[\]]+))?\]\]")

        def _render_body(raw_text: str) -> str:
            esc = _html.escape(raw_text)
            def _sub(m: re.Match[str]) -> str:
                tgt = _html.unescape(m.group(1)).strip()
                lbl = _html.unescape(m.group(2)).strip() if m.group(2) else tgt
                anc = slug_map.get(tgt.lower())
                if anc:
                    return f'<a class="wikilink" href="#{anc}">{_html.escape(lbl)}</a>'
                return f'<span class="broken-link">{_html.escape(lbl)}</span>'
            return link_re.sub(_sub, esc).replace("\n", "<br/>")

        nav_items: list[str] = []
        articles: list[str] = []
        for pm in pages_meta:
            nav_items.append(
                f'<li><a href="#{pm["anchor"]}" data-title="{_html.escape(pm["title"].lower())}">'
                f'{_html.escape(pm["title"])} <small>{_html.escape(pm["section"])}</small></a></li>'
            )
            blk_html = "".join(
                f'<div class="blk">{_render_body(str(b.get("text") or b.get("body") or ""))}</div>'
                for b in (pm["pg"].get("blocks") or [])
                if str(b.get("text") or b.get("body") or "").strip()
            )
            articles.append(
                f'<article id="{pm["anchor"]}" data-search="{_html.escape(pm["title"].lower())}">'
                f'<div class="crumb">{_html.escape(pm["section"])}</div>'
                f'<h2>{_html.escape(pm["title"])}</h2>{blk_html}</article>'
            )

        wiki_html = (
            "<!DOCTYPE html>\n"
            f'<html lang="en"><head><meta charset="utf-8"/><title>{_html.escape(nb_title)}</title>'
            "<style>"
            "body{margin:0;font-family:'Segoe UI',system-ui,sans-serif;display:flex;min-height:100vh;color:#0F172A;background:#F8FAFC}"
            "aside{width:270px;background:#FFFFFF;border-right:1px solid #E2E8F0;padding:16px;position:sticky;top:0;height:100vh;overflow:auto}"
            "aside input{width:100%;box-sizing:border-box;padding:8px 10px;border:1px solid #CBD5E1;border-radius:6px;margin-bottom:12px}"
            "aside ul{list-style:none;padding:0;margin:0}aside li{margin:4px 0}"
            "aside a{display:block;padding:6px 8px;border-radius:6px;color:#1E293B;text-decoration:none}aside a:hover{background:#EEF2FF}"
            "aside small{display:block;color:#64748B;font-size:11px}"
            "main{flex:1;padding:28px 36px;max-width:860px}"
            "article{background:#FFFFFF;border:1px solid #E2E8F0;border-radius:10px;padding:20px 24px;margin-bottom:20px}"
            ".crumb{font-size:11px;text-transform:uppercase;color:#6366F1;font-weight:600}"
            ".blk{margin:10px 0;line-height:1.55}"
            "a.wikilink{color:#185ABD;font-weight:600;text-decoration:underline}"
            ".broken-link{color:#94A3B8;border-bottom:1px dashed #94A3B8}"
            "</style></head><body>"
            f'<aside><h1>{_html.escape(nb_title)}</h1><input id="q" type="search" placeholder="Search wiki..."/>'
            f'<ul id="nav">{"".join(nav_items)}</ul></aside>'
            f'<main>{"".join(articles)}</main>'
            "<script>"
            "document.getElementById('q').addEventListener('input',e=>{"
            "const q=e.target.value.trim().toLowerCase();"
            "document.querySelectorAll('#nav li').forEach(li=>{li.style.display=!q||li.textContent.toLowerCase().includes(q)?'':'none';});"
            "document.querySelectorAll('main article').forEach(a=>{a.style.display=!q||a.textContent.toLowerCase().includes(q)?'':'none';});"
            "});"
            "</script></body></html>\n"
        )
        out_p.write_text(wiki_html, encoding="utf-8")
        return {
            "path": str(out_p),
            "page_count": len(pages_meta),
            "bytes": out_p.stat().st_size,
        }

    # ── Round 34 OneNote Pro Parity: SWOT Matrix, Spaced-Repetition Flashcards, Regex Search & Verified JSON Backup ──

    def create_swot_analysis_matrix_page(
        self,
        subject: str,
        *,
        section_title: str = "Strategy",
    ) -> dict[str, Any]:
        """Create a structured 2x2 colored SWOT Analysis quadrant page inside ``section_title``."""
        subj = str(subject or "Strategic Initiative").strip() or "Strategic Initiative"
        sec_name = str(section_title or "Strategy").strip() or "Strategy"
        self._push_nb_undo()
        secs = self._nb.setdefault("sections", [])
        sec_idx = next(
            (i for i, s in enumerate(secs) if str(s.get("title") or "").strip().lower() == sec_name.lower()),
            None,
        )
        if sec_idx is None:
            secs.append({"id": f"sec_{uuid.uuid4().hex[:6]}", "title": sec_name, "color": "#185ABD", "pages": []})
            sec_idx = len(secs) - 1
        quadrants = [
            ("Strengths", 40.0, 40.0, "important", "#ECFDF5", "☐ Core engineering & native speed\n☐ Full offline desktop control"),
            ("Weaknesses", 440.0, 40.0, "question", "#FEF2F2", "☐ Initial onboarding documentation\n☐ Third-party plugin ecosystem"),
            ("Opportunities", 40.0, 280.0, "idea", "#EFF6FF", "☐ Enterprise LAN co-editing adoption\n☐ Cross-suite AI automation"),
            ("Threats", 440.0, 280.0, "warning", "#FFFBEB", "☐ Rapid cloud suite pricing changes\n☐ Evolving file format extensions"),
        ]
        blocks = [
            {
                "id": f"swot_{idx + 1}_{uuid.uuid4().hex[:4]}",
                "x": qx,
                "y": qy,
                "w": 360.0,
                "title": qname,
                "body": qbody,
                "text": qbody,
                "tag": qtag,
                "bg_color": qbg,
            }
            for idx, (qname, qx, qy, qtag, qbg, qbody) in enumerate(quadrants)
        ]
        now_s = _dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        pg = {
            "id": f"pg_{uuid.uuid4().hex[:6]}",
            "title": f"SWOT Analysis: {subj}",
            "created_at": now_s,
            "modified_at": now_s.replace(" ", "T") + ":00",
            "author": "HMS User",
            "level": 0,
            "bg_color": "#FFFFFF",
            "rule_lines": "grid",
            "blocks": blocks,
            "strokes": [],
        }
        secs[sec_idx].setdefault("pages", []).append(pg)
        self._sec_idx = sec_idx
        self._page_idx = len(secs[sec_idx]["pages"]) - 1
        self._refresh_nav()
        self._on_mutated()
        return {
            "section_title": sec_name,
            "page_id": pg["id"],
            "page_title": pg["title"],
            "quadrant_count": len(blocks),
            "quadrants": [b["title"] for b in blocks],
        }

    def generate_flashcards_spaced_repetition_deck(self) -> dict[str, Any]:
        """Extract Q:/A: pairs and 'Term :: Definition' lines across the notebook into an SM-2 flashcard deck."""
        cards: list[dict[str, Any]] = []
        for sec in self._nb.get("sections") or []:
            stitle = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                ptitle = str(pg.get("title") or "")
                pid = str(pg.get("id") or "")
                for blk in pg.get("blocks") or []:
                    raw = str(blk.get("body") or blk.get("text") or "")
                    if not raw.strip():
                        continue
                    lines = [ln.strip() for ln in raw.splitlines() if ln.strip()]
                    pending_q = ""
                    for ln in lines:
                        if "::" in ln and not ln.lower().startswith(("http://", "https://")):
                            front, back = ln.split("::", 1)
                            if front.strip() and back.strip():
                                cards.append({
                                    "card_id": f"fc_{len(cards) + 1:03d}",
                                    "front": front.strip(),
                                    "back": back.strip(),
                                    "section": stitle,
                                    "page_id": pid,
                                    "page_title": ptitle,
                                    "ease_factor": 2.5,
                                    "interval_days": 1,
                                    "repetitions": 0,
                                })
                                pending_q = ""
                                continue
                        qm = re.match(r"^(?:Q|Question)\s*:\s*(.+)$", ln, flags=re.IGNORECASE)
                        if qm:
                            pending_q = qm.group(1).strip()
                            continue
                        am = re.match(r"^(?:A|Answer)\s*:\s*(.+)$", ln, flags=re.IGNORECASE)
                        if am and pending_q:
                            cards.append({
                                "card_id": f"fc_{len(cards) + 1:03d}",
                                "front": pending_q,
                                "back": am.group(1).strip(),
                                "section": stitle,
                                "page_id": pid,
                                "page_title": ptitle,
                                "ease_factor": 2.5,
                                "interval_days": 1,
                                "repetitions": 0,
                            })
                            pending_q = ""
        return {
            "card_count": len(cards),
            "algorithm": "SM-2",
            "cards": cards,
        }

    def search_notes_with_regex_context(
        self,
        pattern: str,
        *,
        case_sensitive: bool = False,
        context_chars: int = 40,
    ) -> dict[str, Any]:
        """Search all notebook sections, pages, and blocks with a regular expression returning snippet context."""
        pat_s = str(pattern or "")
        if not pat_s:
            return {"pattern": "", "match_count": 0, "matches": []}
        flags = 0 if case_sensitive else re.IGNORECASE
        rx = re.compile(pat_s, flags)
        ctx = max(8, min(200, int(context_chars)))
        matches: list[dict[str, Any]] = []
        for sec in self._nb.get("sections") or []:
            stitle = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                ptitle = str(pg.get("title") or "")
                pid = str(pg.get("id") or "")
                for blk in pg.get("blocks") or []:
                    bid = str(blk.get("id") or "")
                    text_src = f"{blk.get('title', '')}\n{blk.get('body') or blk.get('text') or ''}"
                    for m in rx.finditer(text_src):
                        s0 = max(0, m.start() - ctx)
                        e0 = min(len(text_src), m.end() + ctx)
                        matches.append({
                            "section": stitle,
                            "page_id": pid,
                            "page_title": ptitle,
                            "block_id": bid,
                            "match": m.group(0),
                            "start": m.start(),
                            "end": m.end(),
                            "snippet": text_src[s0:e0].replace("\n", " "),
                        })
        return {
            "pattern": pat_s,
            "match_count": len(matches),
            "matches": matches,
        }

    def export_notebook_json_backup_and_restore(
        self,
        backup_path: str | Path,
        *,
        mode: str = "export",
    ) -> dict[str, Any]:
        """Export or restore a SHA-256 checksummed portable JSON backup of the entire notebook."""
        import hashlib as _hashlib

        bp = Path(backup_path)
        m = str(mode or "export").strip().lower()
        if m == "export":
            bp.parent.mkdir(parents=True, exist_ok=True)
            nb = self._nb_for_file()
            nb_json = json.dumps(nb, ensure_ascii=False, sort_keys=True)
            digest = _hashlib.sha256(nb_json.encode("utf-8")).hexdigest()
            envelope = {
                "format": "hms-enote-backup-v1",
                "sha256": digest,
                "exported_at": _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
                "notebook": nb,
            }
            bp.write_text(json.dumps(envelope, ensure_ascii=False, indent=2), encoding="utf-8")
            sec_cnt = len(self._nb.get("sections") or [])
            pg_cnt = sum(len(s.get("pages") or []) for s in (self._nb.get("sections") or []))
            return {
                "mode": "export",
                "path": str(bp),
                "sha256": digest,
                "section_count": sec_cnt,
                "page_count": pg_cnt,
                "bytes": bp.stat().st_size,
            }
        if m == "restore":
            if not bp.is_file():
                raise FileNotFoundError(f"Backup file not found: {bp}")
            envelope = json.loads(bp.read_text(encoding="utf-8"))
            nb_data = envelope.get("notebook")
            expected = str(envelope.get("sha256") or "").strip().lower()
            if not isinstance(nb_data, dict):
                raise ValueError("Invalid backup envelope: missing notebook dictionary")
            actual = _hashlib.sha256(json.dumps(nb_data, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()
            if expected and actual != expected:
                raise ValueError(f"Backup checksum mismatch: expected {expected}, got {actual}")
            self._adopt_notebook(copy.deepcopy(nb_data))
            self._after_change()
            sec_cnt = len(self._nb.get("sections") or [])
            pg_cnt = sum(len(s.get("pages") or []) for s in (self._nb.get("sections") or []))
            return {
                "mode": "restore",
                "path": str(bp),
                "verified": True,
                "sha256": actual,
                "section_count": sec_cnt,
                "page_count": pg_cnt,
            }
        raise ValueError(f"Unsupported backup mode: {mode}")

    # ── Round 35 OneNote Parity: Cornell Study Notes, Tag Matrix, Action Tracker & Printable Booklet ──

    def create_cornell_study_notes_page(
        self,
        topic: str,
        *,
        section_title: str = "Study",
    ) -> dict[str, Any]:
        """Create a structured Cornell Notes page (Header, Cues, Detailed Notes, Summary) in a section."""
        sec_name = str(section_title or "Study").strip() or "Study"
        topic_s = str(topic or "Untitled Study Topic").strip() or "Untitled Study Topic"
        self._push_nb_undo()
        sections = self._nb.setdefault("sections", [])
        target_sec_idx = None
        for idx, s in enumerate(sections):
            if str(s.get("title") or "").strip().lower() == sec_name.lower():
                target_sec_idx = idx
                break
        if target_sec_idx is None:
            sections.append({"id": f"sec_{len(sections) + 1}", "title": sec_name, "color": "#0F766E", "pages": []})
            target_sec_idx = len(sections) - 1
        sec = sections[target_sec_idx]
        pages = sec.setdefault("pages", [])
        pid = f"cornell_{len(pages) + 1:03d}"
        blocks = [
            {
                "id": f"{pid}_hdr",
                "title": f"Cornell Header — {topic_s}",
                "body": f"Topic: {topic_s}\nDate: 2026-12-05\nTags: #cornell #study",
                "x": 24.0,
                "y": 24.0,
                "w": 680.0,
                "h": 76.0,
                "tags": ["cornell", "study"],
            },
            {
                "id": f"{pid}_cues",
                "title": "Cues & Key Questions",
                "body": f"- Core concepts of {topic_s}?\n- Key formulas & trade-offs?\n- Open questions to review?",
                "x": 24.0,
                "y": 116.0,
                "w": 210.0,
                "h": 280.0,
                "tags": ["cues"],
            },
            {
                "id": f"{pid}_notes",
                "title": "Detailed Notes",
                "body": f"1. Definition and architecture of {topic_s}.\n2. Worked examples and observations.\n[ ] Review practice problems @student due:2026-12-12",
                "x": 250.0,
                "y": 116.0,
                "w": 454.0,
                "h": 280.0,
                "tags": ["notes"],
            },
            {
                "id": f"{pid}_summary",
                "title": "Summary & Takeaways",
                "body": f"Synthesis: {topic_s} distilled into actionable mental models.",
                "x": 24.0,
                "y": 412.0,
                "w": 680.0,
                "h": 96.0,
                "tags": ["summary"],
            },
        ]
        pages.append({
            "id": pid,
            "title": f"Cornell: {topic_s}",
            "tags": ["cornell", "study"],
            "blocks": blocks,
            "strokes": [],
        })
        self._sec_idx = target_sec_idx
        self._page_idx = len(pages) - 1
        self._refresh_nav()
        self._on_mutated()
        return {
            "section": sec_name,
            "page_id": pid,
            "title": f"Cornell: {topic_s}",
            "block_count": len(blocks),
            "blocks": [b["title"] for b in blocks],
        }

    def compute_notebook_tag_matrix_summary(self) -> dict[str, Any]:
        """Compute cross-section tag frequency matrix from page/block tags and inline #hashtags."""
        tag_counts: dict[str, int] = {}
        sec_matrix: dict[str, dict[str, int]] = {}
        total_pages = 0
        total_blocks = 0
        for sec in self._nb.get("sections") or []:
            stitle = str(sec.get("title") or "Untitled")
            s_map = sec_matrix.setdefault(stitle, {})
            for pg in sec.get("pages") or []:
                total_pages += 1
                for t in pg.get("tags") or []:
                    tn = str(t).strip().lstrip("#").lower()
                    if tn:
                        tag_counts[tn] = tag_counts.get(tn, 0) + 1
                        s_map[tn] = s_map.get(tn, 0) + 1
                for blk in pg.get("blocks") or []:
                    total_blocks += 1
                    seen_inline: set[str] = set()
                    for t in blk.get("tags") or []:
                        tn = str(t).strip().lstrip("#").lower()
                        if tn:
                            seen_inline.add(tn)
                    body_txt = f"{blk.get('title', '')} {blk.get('body') or blk.get('text') or ''}"
                    for m in re.finditer(r"(?<![A-Za-z0-9_])#([A-Za-z][A-Za-z0-9_-]{1,31})", body_txt):
                        seen_inline.add(m.group(1).lower())
                    for tn in seen_inline:
                        tag_counts[tn] = tag_counts.get(tn, 0) + 1
                        s_map[tn] = s_map.get(tn, 0) + 1
        return {
            "total_pages": total_pages,
            "total_blocks": total_blocks,
            "unique_tags": len(tag_counts),
            "tag_counts": dict(sorted(tag_counts.items(), key=lambda kv: (-kv[1], kv[0]))),
            "section_matrix": sec_matrix,
        }

    def generate_meeting_action_items_tracker(self) -> dict[str, Any]:
        """Extract checkbox/TODO/ACTION items with @owner and due:YYYY-MM-DD across the notebook."""
        items: list[dict[str, Any]] = []
        owners: set[str] = set()
        for sec in self._nb.get("sections") or []:
            stitle = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                ptitle = str(pg.get("title") or "")
                pid = str(pg.get("id") or "")
                for blk in pg.get("blocks") or []:
                    raw = str(blk.get("body") or blk.get("text") or "")
                    for line in raw.splitlines():
                        ln = line.strip()
                        if not ln:
                            continue
                        done = False
                        task_txt = ""
                        m_cb = re.match(r"^(?:-\s*)?\[( |x|X)\]\s+(.+)$", ln)
                        m_kw = re.match(r"^(?:TODO|ACTION)\s*:\s*(.+)$", ln, flags=re.IGNORECASE)
                        if m_cb:
                            done = m_cb.group(1).lower() == "x"
                            task_txt = m_cb.group(2).strip()
                        elif m_kw:
                            task_txt = m_kw.group(1).strip()
                        else:
                            continue
                        om = re.search(r"@([A-Za-z0-9_.-]+)", task_txt)
                        owner = om.group(1) if om else ""
                        if owner:
                            owners.add(owner)
                        dm = re.search(r"due\s*:\s*(\d{4}-\d{2}-\d{2})", task_txt, flags=re.IGNORECASE)
                        due_date = dm.group(1) if dm else ""
                        items.append({
                            "section": stitle,
                            "page_id": pid,
                            "page_title": ptitle,
                            "text": task_txt,
                            "done": done,
                            "owner": owner,
                            "due_date": due_date,
                        })
        return {
            "total_items": len(items),
            "open_count": sum(1 for it in items if not it["done"]),
            "done_count": sum(1 for it in items if it["done"]),
            "owners": sorted(owners),
            "items": items,
        }

    def export_notebook_static_printable_booklet_html(self, dest_html: str | Path) -> dict[str, Any]:
        """Export the full notebook as a self-contained print-ready HTML5 booklet with TOC."""
        import html as _html

        out_path = Path(dest_html)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        sections = self._nb.get("sections") or []
        toc_items: list[str] = []
        body_parts: list[str] = []
        page_cnt = 0
        block_cnt = 0
        for si, sec in enumerate(sections):
            stitle = _html.escape(str(sec.get("title") or f"Section {si + 1}"))
            toc_items.append(f"<li><strong>{stitle}</strong><ul>")
            body_parts.append(f'<section class="nb-sec"><h1>{stitle}</h1>')
            for pi, pg in enumerate(sec.get("pages") or []):
                page_cnt += 1
                anchor = f"s{si}_p{pi}"
                ptitle = _html.escape(str(pg.get("title") or f"Page {pi + 1}"))
                toc_items.append(f'<li><a href="#{anchor}">{ptitle}</a></li>')
                body_parts.append(f'<article id="{anchor}" class="nb-page"><h2>{ptitle}</h2>')
                for blk in pg.get("blocks") or []:
                    block_cnt += 1
                    btitle = _html.escape(str(blk.get("title") or ""))
                    bbody = _html.escape(str(blk.get("body") or blk.get("text") or "")).replace("\n", "<br/>")
                    body_parts.append(f'<div class="nb-blk"><h3>{btitle}</h3><p>{bbody}</p></div>')
                body_parts.append("</article>")
            toc_items.append("</ul></li>")
            body_parts.append("</section>")

        html_doc = (
            "<!DOCTYPE html><html lang=\"en\"><head><meta charset=\"utf-8\"/>"
            "<title>HMS-ENOTE Printable Booklet</title>"
            "<style>body{font-family:'Segoe UI',sans-serif;max-width:860px;margin:24px auto;color:#0f172a;line-height:1.5;}"
            "nav.toc{background:#f8fafc;border:1px solid #cbd5e1;padding:16px;border-radius:8px;margin-bottom:24px;}"
            ".nb-page{border-top:2px solid #0f766e;padding-top:12px;margin-bottom:28px;page-break-after:always;}"
            ".nb-blk{background:#ffffff;border:1px solid #e2e8f0;padding:12px;border-radius:6px;margin:10px 0;}"
            "@media print{nav.toc{page-break-after:always;} .nb-page{page-break-after:always;}}</style></head>"
            f"<body><nav class=\"toc\"><h1>Table of Contents</h1><ul>{''.join(toc_items)}</ul></nav>"
            f"{''.join(body_parts)}</body></html>\n"
        )
        out_path.write_text(html_doc, encoding="utf-8")
        return {
            "path": str(out_path),
            "section_count": len(sections),
            "page_count": page_cnt,
            "block_count": block_cnt,
            "html_bytes": len(html_doc.encode("utf-8")),
        }

    # ── Round 36 OneNote Pro Parity: Project Roadmap Page, Weekly Digest, Native DOCX Export & Bookmarks/Cross-Links ──

    def create_project_roadmap_milestone_page(
        self,
        project_name: str,
        *,
        milestones: list[dict[str, str]] | None = None,
        section_title: str = "Roadmaps",
    ) -> dict[str, Any]:
        """Create a structured quarterly project roadmap page with executive brief, milestones, and risk register."""
        proj = str(project_name or "HMS Initiative").strip() or "HMS Initiative"
        sec_name = str(section_title or "Roadmaps").strip() or "Roadmaps"
        sections = self._nb.setdefault("sections", [])
        target_sec_idx = next((i for i, s in enumerate(sections) if str(s.get("title") or "").strip().lower() == sec_name.lower()), -1)
        if target_sec_idx < 0:
            sections.append({"title": sec_name, "color": "#0F766E", "pages": []})
            target_sec_idx = len(sections) - 1
        ms_list = list(milestones or [
            {"quarter": "Q1", "title": "Architecture & OOXML Parity", "owner": "core-team", "status": "DONE"},
            {"quarter": "Q2", "title": "DirectWrite UI & Packaging", "owner": "ui-team", "status": "IN PROGRESS"},
            {"quarter": "Q3", "title": "Enterprise Rollout", "owner": "release-ops", "status": "PLANNED"},
        ])
        ms_lines = [
            f"- [{m.get('quarter', 'Q1')}] {m.get('title', 'Milestone')} | Owner: @{m.get('owner', 'lead')} | Status: {m.get('status', 'PLANNED')}"
            for m in ms_list
        ]
        pid = f"roadmap_{uuid.uuid4().hex[:8]}"
        blocks = [
            {
                "id": f"{pid}_brief",
                "title": f"Roadmap Brief — {proj}",
                "body": f"Project: {proj}\nMilestones tracked: {len(ms_list)}\nTags: #roadmap #planning",
                "x": 24.0,
                "y": 24.0,
                "w": 680.0,
                "h": 84.0,
                "tags": ["roadmap", "brief"],
            },
            {
                "id": f"{pid}_milestones",
                "title": "Quarterly Milestones",
                "body": "\n".join(ms_lines),
                "x": 24.0,
                "y": 120.0,
                "w": 430.0,
                "h": 240.0,
                "tags": ["milestones"],
            },
            {
                "id": f"{pid}_risks",
                "title": "Risks & Dependencies",
                "body": "[ ] Validate Office 16 COM parity @qa due:2026-12-20\n[ ] Complete release smoke matrix @ops due:2026-12-28",
                "x": 468.0,
                "y": 120.0,
                "w": 236.0,
                "h": 240.0,
                "tags": ["risks"],
            },
        ]
        pages = sections[target_sec_idx].setdefault("pages", [])
        pages.append({
            "id": pid,
            "title": f"Roadmap: {proj}",
            "tags": ["roadmap", "project"],
            "blocks": blocks,
            "strokes": [],
        })
        self._sec_idx = target_sec_idx
        self._page_idx = len(pages) - 1
        self._refresh_nav()
        self._on_mutated()
        return {
            "section": sec_name,
            "page_id": pid,
            "title": f"Roadmap: {proj}",
            "milestone_count": len(ms_list),
            "block_count": len(blocks),
        }

    def generate_weekly_review_digest_page(
        self,
        week_label: str = "2026-W49",
        *,
        section_title: str = "Weekly Reviews",
    ) -> dict[str, Any]:
        """Synthesize a weekly executive review page summarizing notebook pages, tags, and open/done tasks."""
        tracker = self.generate_meeting_action_items_tracker()
        tags = self.compute_notebook_tag_matrix_summary()
        sec_name = str(section_title or "Weekly Reviews").strip() or "Weekly Reviews"
        sections = self._nb.setdefault("sections", [])
        target_sec_idx = next((i for i, s in enumerate(sections) if str(s.get("title") or "").strip().lower() == sec_name.lower()), -1)
        if target_sec_idx < 0:
            sections.append({"title": sec_name, "color": "#7C3AED", "pages": []})
            target_sec_idx = len(sections) - 1
        top_tags = ", ".join(f"#{k} ({v})" for k, v in list(tags["tag_counts"].items())[:8]) or "None"
        open_items = [it for it in tracker["items"] if not it["done"]][:8]
        focus_body = "\n".join(f"[ ] {it['text']}" for it in open_items) or "[ ] Plan next week priorities"
        pid = f"weekly_{uuid.uuid4().hex[:8]}"
        blocks = [
            {
                "id": f"{pid}_kpi",
                "title": f"Weekly Snapshot ({week_label})",
                "body": (
                    f"Pages reviewed: {tags['total_pages']}\n"
                    f"Total blocks: {tags['total_blocks']}\n"
                    f"Open tasks: {tracker['open_count']} | Completed: {tracker['done_count']}\n"
                    f"Top tags: {top_tags}"
                ),
                "x": 24.0,
                "y": 24.0,
                "w": 680.0,
                "h": 110.0,
                "tags": ["weekly", "digest"],
            },
            {
                "id": f"{pid}_focus",
                "title": "Next-Week Carry-Over Focus",
                "body": focus_body,
                "x": 24.0,
                "y": 148.0,
                "w": 680.0,
                "h": 220.0,
                "tags": ["focus"],
            },
        ]
        pages = sections[target_sec_idx].setdefault("pages", [])
        pages.append({
            "id": pid,
            "title": f"Weekly Review {week_label}",
            "tags": ["weekly", "review"],
            "blocks": blocks,
            "strokes": [],
        })
        self._sec_idx = target_sec_idx
        self._page_idx = len(pages) - 1
        self._refresh_nav()
        self._on_mutated()
        return {
            "section": sec_name,
            "page_id": pid,
            "week_label": str(week_label),
            "pages_scanned": tags["total_pages"],
            "open_tasks": tracker["open_count"],
            "done_tasks": tracker["done_count"],
        }

    def export_notebook_to_docx_outline(self, dest_docx: str | Path) -> dict[str, Any]:
        """Export the full notebook hierarchy into a real Word 16 .docx document via hms_office_core."""
        import hms_office_core as _core

        out_p = Path(dest_docx)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        nb_title = str(self._nb.get("title") or "HMS-ENOTE Notebook")
        doc_blocks: list[dict[str, Any]] = [
            {
                "kind": "paragraph",
                "style_id": "Title",
                "align": "left",
                "runs": [{"text": nb_title, "bold": True, "font_size_pt": 22.0, "color": "#0F2B5B"}],
            }
        ]
        sec_cnt = 0
        page_cnt = 0
        blk_cnt = 0
        for sec in self._nb.get("sections") or []:
            sec_cnt += 1
            stitle = str(sec.get("title") or f"Section {sec_cnt}")
            doc_blocks.append({
                "kind": "paragraph",
                "style_id": "Heading1",
                "runs": [{"text": stitle, "bold": True, "font_size_pt": 16.0, "color": "#185ABD"}],
            })
            for pg in sec.get("pages") or []:
                page_cnt += 1
                ptitle = str(pg.get("title") or f"Page {page_cnt}")
                doc_blocks.append({
                    "kind": "paragraph",
                    "style_id": "Heading2",
                    "runs": [{"text": ptitle, "bold": True, "font_size_pt": 13.0, "color": "#0F766E"}],
                })
                for blk in pg.get("blocks") or []:
                    blk_cnt += 1
                    btitle = str(blk.get("title") or "").strip()
                    bbody = str(blk.get("body") or blk.get("text") or "").strip()
                    if btitle:
                        doc_blocks.append({
                            "kind": "paragraph",
                            "style_id": "Heading3",
                            "runs": [{"text": btitle, "bold": True, "font_size_pt": 11.5, "color": "#1F4E79"}],
                        })
                    if bbody:
                        doc_blocks.append({
                            "kind": "paragraph",
                            "style_id": "Normal",
                            "runs": [{"text": bbody, "font_size_pt": 11.0, "color": "#1E293B"}],
                        })
        model = {
            "blocks": doc_blocks,
            "doc_title": nb_title,
            "doc_author": "HMS-ENOTE",
        }
        _core.word_write_docx_json(json.dumps(model, ensure_ascii=False), str(out_p), False)
        return {
            "path": str(out_p),
            "section_count": sec_cnt,
            "page_count": page_cnt,
            "block_count": blk_cnt,
            "docx_bytes": out_p.stat().st_size if out_p.exists() else 0,
        }

    def manage_page_bookmarks_and_cross_links(
        self,
        action: str = "list",
        *,
        page_id: str = "",
        label: str = "",
        target_page_id: str = "",
    ) -> dict[str, Any]:
        """Manage persistent notebook bookmarks and bidirectional page cross-links ('add', 'remove', 'list', 'resolve')."""
        bms = self._nb.setdefault("bookmarks", [])
        links = self._nb.setdefault("cross_links", [])
        act = str(action or "list").strip().lower()
        pid = str(page_id or "").strip()
        lbl = str(label or "").strip()
        tpid = str(target_page_id or "").strip()

        page_index: dict[str, dict[str, str]] = {}
        for sec in self._nb.get("sections") or []:
            st = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                g_id = str(pg.get("id") or "")
                if g_id:
                    page_index[g_id] = {"page_id": g_id, "title": str(pg.get("title") or ""), "section": st}

        if act == "add":
            if pid and not tpid:
                bms[:] = [b for b in bms if str(b.get("page_id")) != pid]
                bms.append({"page_id": pid, "label": lbl or page_index.get(pid, {}).get("title", pid)})
            elif pid and tpid:
                exists = any(l.get("from_page_id") == pid and l.get("to_page_id") == tpid for l in links)
                if not exists:
                    links.append({"from_page_id": pid, "to_page_id": tpid, "label": lbl or "see also"})
            self._on_mutated()
        elif act == "remove":
            if pid and not tpid:
                bms[:] = [b for b in bms if str(b.get("page_id")) != pid]
            elif pid and tpid:
                links[:] = [l for l in links if not (l.get("from_page_id") == pid and l.get("to_page_id") == tpid)]
            self._on_mutated()

        resolved_bms = [
            {
                **b,
                "exists": str(b.get("page_id")) in page_index,
                "page_title": page_index.get(str(b.get("page_id")), {}).get("title", ""),
            }
            for b in bms
        ]
        resolved_links = [
            {
                **l,
                "valid": (str(l.get("from_page_id")) in page_index and str(l.get("to_page_id")) in page_index),
                "from_title": page_index.get(str(l.get("from_page_id")), {}).get("title", ""),
                "to_title": page_index.get(str(l.get("to_page_id")), {}).get("title", ""),
            }
            for l in links
        ]
        return {
            "action": act,
            "bookmark_count": len(resolved_bms),
            "cross_link_count": len(resolved_links),
            "bookmarks": resolved_bms,
            "cross_links": resolved_links,
        }

    # ── Round 37 OneNote Pro Parity: Incident Postmortem Page, ADR Decision Index, PPTX Summary Deck & Stale/Broken-Link Audit ──

    def create_incident_postmortem_page(
        self,
        incident_id: str,
        title: str,
        *,
        severity: str = "SEV-2",
        impact_summary: str = "Elevated latency across regional API workers for 18 minutes.",
        timeline: list[tuple[str, str]] | None = None,
        root_cause_whys: list[str] | None = None,
        corrective_actions: list[tuple[str, str, str]] | None = None,
        section_title: str = "Incident Reviews",
    ) -> dict[str, Any]:
        """Create a structured SRE Incident Postmortem page with Severity, Timeline, 5-Whys RCA, and Corrective Action checklist."""
        inc_id = str(incident_id or "INC-001").strip()
        inc_title = str(title or "Service Degradation").strip()
        sev = str(severity or "SEV-2").strip().upper()
        tl = list(timeline or [
            ("09:14 UTC", "Alert triggered on p99 latency > 1500ms"),
            ("09:19 UTC", "On-call isolated connection pool saturation"),
            ("09:32 UTC", "Rollback deployed and traffic stabilized"),
        ])
        whys = list(root_cause_whys or [
            "1. Worker queue backed up on burst traffic.",
            "2. Upstream timeout lacked exponential jitter.",
            "3. Load test profile omitted cold-cache scenario.",
        ])
        acts = list(corrective_actions or [
            ("Add jittered retry backoff", "@backend", "2026-12-12"),
            ("Expand soak-test traffic fixture", "@sre", "2026-12-16"),
        ])
        sec_name = str(section_title or "Incident Reviews").strip() or "Incident Reviews"
        sections = self._nb.setdefault("sections", [])
        target_sec_idx = next((i for i, s in enumerate(sections) if str(s.get("title") or "").strip().lower() == sec_name.lower()), -1)
        if target_sec_idx < 0:
            sections.append({"title": sec_name, "color": "#C43E1C", "pages": []})
            target_sec_idx = len(sections) - 1
        pid = f"pm_{uuid.uuid4().hex[:8]}"
        now_iso = _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S")
        blocks = [
            {
                "id": f"{pid}_summary",
                "title": f"[{sev}] {inc_id} — {inc_title}",
                "body": f"Severity: {sev}\nImpact: {impact_summary}\nStatus: Blameless Postmortem Ready",
                "x": 24.0,
                "y": 24.0,
                "w": 680.0,
                "h": 92.0,
                "tags": ["postmortem", sev.lower()],
            },
            {
                "id": f"{pid}_timeline",
                "title": "Incident Timeline",
                "body": "\n".join(f"• {ts} — {ev}" for ts, ev in tl),
                "x": 24.0,
                "y": 130.0,
                "w": 330.0,
                "h": 190.0,
                "tags": ["timeline"],
            },
            {
                "id": f"{pid}_rca",
                "title": "5-Whys Root Cause Analysis",
                "body": "\n".join(whys),
                "x": 374.0,
                "y": 130.0,
                "w": 330.0,
                "h": 190.0,
                "tags": ["rca"],
            },
            {
                "id": f"{pid}_actions",
                "title": "Corrective Actions",
                "body": "\n".join(f"[ ] {desc} {owner} due:{due}" for desc, owner, due in acts),
                "x": 24.0,
                "y": 334.0,
                "w": 680.0,
                "h": 130.0,
                "tags": ["action-items"],
            },
        ]
        pages = sections[target_sec_idx].setdefault("pages", [])
        pages.append({
            "id": pid,
            "title": f"{inc_id}: {inc_title}",
            "tags": ["postmortem", sev.lower()],
            "updated_at": now_iso,
            "blocks": blocks,
            "strokes": [],
        })
        self._sec_idx = target_sec_idx
        self._page_idx = len(pages) - 1
        self._refresh_nav()
        self._on_mutated()
        return {
            "section": sec_name,
            "page_id": pid,
            "incident_id": inc_id,
            "severity": sev,
            "timeline_count": len(tl),
            "action_count": len(acts),
            "block_count": len(blocks),
        }

    def generate_decision_log_adr_index_page(
        self,
        *,
        section_title: str = "Architecture Decisions",
    ) -> dict[str, Any]:
        """Scan all notebook pages for ADR / Decision entries and generate a consolidated ADR Index page."""
        import re as _re

        adr_rx = _re.compile(r"\b(ADR[-_ ]?\d+|DECISION)\b", _re.IGNORECASE)
        status_rx = _re.compile(r"\b(ACCEPTED|PROPOSED|DEPRECATED|SUPERSEDED|APPROVED)\b", _re.IGNORECASE)
        decisions: list[dict[str, str]] = []
        for sec in self._nb.get("sections") or []:
            st = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                ptitle = str(pg.get("title") or "")
                pid = str(pg.get("id") or "")
                ptags = [str(t).lower() for t in (pg.get("tags") or [])]
                body_all = "\n".join(
                    f"{b.get('title') or ''} {b.get('body') or b.get('text') or ''}"
                    for b in (pg.get("blocks") or [])
                )
                if "adr" in ptags or "decision" in ptags or adr_rx.search(ptitle) or adr_rx.search(body_all):
                    sm = status_rx.search(body_all) or status_rx.search(ptitle)
                    decisions.append({
                        "page_id": pid,
                        "section": st,
                        "title": ptitle,
                        "status": sm.group(1).upper() if sm else "PROPOSED",
                    })
        sec_name = str(section_title or "Architecture Decisions").strip() or "Architecture Decisions"
        sections = self._nb.setdefault("sections", [])
        target_sec_idx = next((i for i, s in enumerate(sections) if str(s.get("title") or "").strip().lower() == sec_name.lower()), -1)
        if target_sec_idx < 0:
            sections.append({"title": sec_name, "color": "#0F766E", "pages": []})
            target_sec_idx = len(sections) - 1
        idx_pid = f"adr_idx_{uuid.uuid4().hex[:8]}"
        lines = [
            f"• [{d['status']}] {d['title']}  (Section: {d['section']})"
            for d in decisions
        ] or ["• No ADR decision pages recorded yet."]
        blocks = [
            {
                "id": f"{idx_pid}_tbl",
                "title": f"Architecture Decision Record Index ({len(decisions)} entries)",
                "body": "\n".join(lines),
                "x": 24.0,
                "y": 24.0,
                "w": 680.0,
                "h": 280.0,
                "tags": ["adr", "index"],
            }
        ]
        pages = sections[target_sec_idx].setdefault("pages", [])
        pages.append({
            "id": idx_pid,
            "title": "ADR Decision Log Index",
            "tags": ["adr", "index"],
            "updated_at": _dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
            "blocks": blocks,
            "strokes": [],
        })
        self._sec_idx = target_sec_idx
        self._page_idx = len(pages) - 1
        self._refresh_nav()
        self._on_mutated()
        return {
            "section": sec_name,
            "page_id": idx_pid,
            "decision_count": len(decisions),
            "decisions": decisions,
        }

    def export_notebook_to_pptx_summary_deck(self, dest_pptx: str | Path) -> dict[str, Any]:
        """Export a clean executive PowerPoint 16 .pptx summary deck (cover slide + 1 slide per section) via hms_office_core."""
        import hms_office_core as _core

        out_p = Path(dest_pptx)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        nb_title = str(self._nb.get("title") or "HMS-ENOTE Executive Notebook")
        sections = self._nb.get("sections") or []
        slides: list[dict[str, Any]] = [
            {
                "id": "sl_cover",
                "bg_color": "#0F2B5B",
                "elements": [
                    {
                        "id": "el_title",
                        "kind": "textbox",
                        "x_pt": 64.0,
                        "y_pt": 170.0,
                        "w_pt": 830.0,
                        "h_pt": 90.0,
                        "text": nb_title,
                        "font_family": "Segoe UI",
                        "font_size_pt": 34.0,
                        "bold": True,
                        "text_color": "#FFFFFF",
                        "align": "left",
                    },
                    {
                        "id": "el_sub",
                        "kind": "textbox",
                        "x_pt": 64.0,
                        "y_pt": 270.0,
                        "w_pt": 760.0,
                        "h_pt": 48.0,
                        "text": f"Executive Summary Deck  •  {len(sections)} Sections  •  Exported from HMS-ENOTE",
                        "font_family": "Segoe UI",
                        "font_size_pt": 16.0,
                        "text_color": "#CBD5E1",
                        "align": "left",
                    },
                ],
                "notes": f"Auto-generated from HMS-ENOTE notebook: {nb_title}",
            }
        ]
        for si, sec in enumerate(sections, 1):
            stitle = str(sec.get("title") or f"Section {si}")
            sec_pages = sec.get("pages") or []
            bullets: list[str] = []
            for pg in sec_pages[:8]:
                ptitle = str(pg.get("title") or "Untitled Page")
                first_blk = (pg.get("blocks") or [{}])[0]
                snippet = str(first_blk.get("body") or first_blk.get("text") or "").splitlines()[0][:80] if first_blk else ""
                bullets.append(f"{ptitle}: {snippet}" if snippet else ptitle)
            slides.append({
                "id": f"sl_sec_{si}",
                "bg_color": "#FFFFFF",
                "elements": [
                    {
                        "id": f"el_hdr_{si}",
                        "kind": "rect",
                        "x_pt": 0.0,
                        "y_pt": 0.0,
                        "w_pt": 960.0,
                        "h_pt": 72.0,
                        "fill_color": "#0F2B5B",
                        "text": f"{si}. {stitle}",
                        "font_family": "Segoe UI",
                        "font_size_pt": 22.0,
                        "bold": True,
                        "text_color": "#FFFFFF",
                        "align": "left",
                        "margin_left_pt": 36.0,
                    },
                    {
                        "id": f"el_body_{si}",
                        "kind": "textbox",
                        "x_pt": 48.0,
                        "y_pt": 98.0,
                        "w_pt": 864.0,
                        "h_pt": 390.0,
                        "text": "\n".join(bullets) if bullets else "No pages in section.",
                        "list_kind": "bullet",
                        "font_family": "Segoe UI",
                        "font_size_pt": 15.0,
                        "text_color": "#1E293B",
                        "align": "left",
                    },
                ],
                "notes": f"Section '{stitle}' ({len(sec_pages)} pages)",
            })
        deck = {
            "slide_width_pt": 960.0,
            "slide_height_pt": 540.0,
            "doc_title": nb_title,
            "doc_author": "HMS-ENOTE",
            "slides": slides,
            "media": {},
        }
        _core.ppt_write_pptx_json(json.dumps(deck, ensure_ascii=False), str(out_p), False)
        return {
            "path": str(out_p),
            "slide_count": len(slides),
            "section_count": len(sections),
            "pptx_bytes": out_p.stat().st_size if out_p.exists() else 0,
        }

    def audit_notebook_stale_pages_and_broken_links(
        self,
        *,
        stale_days: int = 30,
        reference_date_iso: str = "2026-12-05",
    ) -> dict[str, Any]:
        """Audit notebook hygiene: identify stale pages older than stale_days, empty pages, and broken cross-links/bookmarks."""
        ref_dt = _dt.datetime.strptime(str(reference_date_iso or "2026-12-05").strip()[:10], "%Y-%m-%d")
        thresh = max(1, int(stale_days))
        valid_ids: set[str] = set()
        stale_pages: list[dict[str, Any]] = []
        empty_pages: list[dict[str, str]] = []
        total_pages = 0

        for sec in self._nb.get("sections") or []:
            st = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                total_pages += 1
                pid = str(pg.get("id") or "")
                ptitle = str(pg.get("title") or "")
                if pid:
                    valid_ids.add(pid)
                blks = pg.get("blocks") or []
                has_txt = any(str(b.get("body") or b.get("text") or b.get("title") or "").strip() for b in blks)
                if not has_txt:
                    empty_pages.append({"page_id": pid, "section": st, "title": ptitle})
                raw_ts = str(pg.get("updated_at") or pg.get("modified_at") or pg.get("created_at") or "").strip()[:10]
                if len(raw_ts) == 10:
                    try:
                        pg_dt = _dt.datetime.strptime(raw_ts, "%Y-%m-%d")
                        age = (ref_dt - pg_dt).days
                        if age > thresh:
                            stale_pages.append({
                                "page_id": pid,
                                "section": st,
                                "title": ptitle,
                                "updated_at": raw_ts,
                                "age_days": age,
                            })
                    except ValueError:
                        pass

        broken_links: list[dict[str, str]] = []
        for lk in self._nb.get("cross_links") or []:
            fid = str(lk.get("from_page_id") or "")
            tid = str(lk.get("to_page_id") or "")
            if fid not in valid_ids or tid not in valid_ids:
                broken_links.append({"kind": "cross_link", "from_page_id": fid, "to_page_id": tid})
        for bm in self._nb.get("bookmarks") or []:
            bpid = str(bm.get("page_id") or "")
            if bpid not in valid_ids:
                broken_links.append({"kind": "bookmark", "page_id": bpid, "label": str(bm.get("label") or "")})

        return {
            "total_pages": total_pages,
            "stale_days_threshold": thresh,
            "stale_page_count": len(stale_pages),
            "empty_page_count": len(empty_pages),
            "broken_link_count": len(broken_links),
            "healthy": (len(stale_pages) == 0 and len(empty_pages) == 0 and len(broken_links) == 0),
            "stale_pages": stale_pages,
            "empty_pages": empty_pages,
            "broken_links": broken_links,
        }

    # ── Round 38 OneNote Parity: OKR Quarterly Tracker, Flashcard Study Deck, Standalone HTML Wiki & Readability Stats ──

    def create_okr_quarterly_tracker_page(
        self,
        quarter: str,
        objectives: list[dict[str, Any]],
        *,
        section_idx: int | None = None,
    ) -> dict[str, Any]:
        """Create a structured OKR quarterly tracker page with weighted Key Result progress bars and status rollup."""
        sections = self._nb.get("sections") or []
        if not sections:
            sections.append({"title": "General", "color": "#4D7C0F", "pages": []})
            self._nb["sections"] = sections
        s_i = self._sec_idx if section_idx is None else max(0, min(len(sections) - 1, int(section_idx)))
        sec = sections[s_i]
        q_lbl = str(quarter or "Q4 2026").strip()
        blocks: list[dict[str, Any]] = []
        obj_summaries: list[dict[str, Any]] = []
        total_pct_acc = 0.0

        for oi, obj in enumerate(objectives or []):
            otitle = str(obj.get("title") or f"Objective {oi + 1}").strip()
            owner = str(obj.get("owner") or "Team Lead").strip()
            krs = list(obj.get("key_results") or [])
            kr_lines: list[str] = []
            w_sum = 0.0
            p_sum = 0.0
            for kr in krs:
                kname = str(kr.get("title") or "Key Result").strip()
                cur_v = float(kr.get("current") or 0.0)
                tgt_v = max(1e-6, float(kr.get("target") or 100.0))
                wt = max(0.1, float(kr.get("weight") or 1.0))
                pct = max(0.0, min(100.0, (cur_v / tgt_v) * 100.0))
                w_sum += wt
                p_sum += pct * wt
                filled = int(round(pct / 10.0))
                bar = "#" * filled + "-" * (10 - filled)
                kr_lines.append(f"[{bar}] {pct:5.1f}%  {kname} ({cur_v:g} / {tgt_v:g})")
            obj_pct = round((p_sum / w_sum) if w_sum > 0 else 0.0, 1)
            status = "On Track" if obj_pct >= 70.0 else ("At Risk" if obj_pct >= 40.0 else "Behind")
            total_pct_acc += obj_pct
            obj_summaries.append({
                "title": otitle,
                "owner": owner,
                "progress_pct": obj_pct,
                "status": status,
                "kr_count": len(krs),
            })
            blocks.append({
                "id": f"okr_{oi + 1}",
                "kind": "text",
                "x": 28.0,
                "y": 32.0 + oi * 155.0,
                "w": 560.0,
                "h": 140.0,
                "title": f"O{oi + 1}: {otitle}  ({obj_pct:.1f}% - {status})",
                "body": f"Owner: {owner}\n" + "\n".join(kr_lines),
            })

        overall_pct = round(total_pct_acc / max(1, len(obj_summaries)), 1) if obj_summaries else 0.0
        overall_status = "On Track" if overall_pct >= 70.0 else ("At Risk" if overall_pct >= 40.0 else "Behind")
        now_iso = _dt.datetime.now().strftime("%Y-%m-%d")
        page_id = f"okr_{q_lbl.lower().replace(' ', '_')}_{len(sec.get('pages') or []) + 1}"
        new_pg = {
            "id": page_id,
            "title": f"OKR Tracker - {q_lbl}",
            "created_at": now_iso,
            "updated_at": now_iso,
            "okr_meta": {
                "quarter": q_lbl,
                "overall_progress_pct": overall_pct,
                "overall_status": overall_status,
                "objectives": obj_summaries,
            },
            "blocks": blocks,
        }
        sec.setdefault("pages", []).append(new_pg)
        self._sec_idx = s_i
        self._page_idx = len(sec["pages"]) - 1
        self._refresh_nav()
        self.set_dirty(True)
        return {
            "page_id": page_id,
            "quarter": q_lbl,
            "objective_count": len(obj_summaries),
            "overall_progress_pct": overall_pct,
            "overall_status": overall_status,
            "objectives": obj_summaries,
        }

    def create_flashcard_study_deck_from_section(
        self,
        *,
        section_idx: int | None = None,
        deck_title: str = "",
    ) -> dict[str, Any]:
        """Extract Q/A, Term :: Definition, and Title/Body study flashcards into a Leitner spaced-repetition deck."""
        sections = self._nb.get("sections") or []
        if not sections:
            return {"deck_title": deck_title, "card_count": 0, "cards": []}
        s_i = self._sec_idx if section_idx is None else max(0, min(len(sections) - 1, int(section_idx)))
        sec = sections[s_i]
        d_title = str(deck_title or f"{sec.get('title') or 'Section'} Study Deck").strip()
        next_rev = (_dt.datetime.now() + _dt.timedelta(days=1)).strftime("%Y-%m-%d")
        cards: list[dict[str, Any]] = []
        for pg in sec.get("pages") or []:
            ptitle = str(pg.get("title") or "")
            for blk in pg.get("blocks") or []:
                btitle = str(blk.get("title") or "").strip()
                body = str(blk.get("body") or blk.get("text") or "").strip()
                lines = [ln.strip() for ln in body.splitlines() if ln.strip()]
                extracted_here = False
                pending_q = ""
                for ln in lines:
                    if "::" in ln:
                        front, back = ln.split("::", 1)
                        if front.strip() and back.strip():
                            cards.append({"front": front.strip(), "back": back.strip(), "source_page": ptitle, "box": 1, "next_review": next_rev})
                            extracted_here = True
                    elif ln.upper().startswith("Q:"):
                        pending_q = ln[2:].strip()
                    elif ln.upper().startswith("A:") and pending_q:
                        cards.append({"front": pending_q, "back": ln[2:].strip(), "source_page": ptitle, "box": 1, "next_review": next_rev})
                        pending_q = ""
                        extracted_here = True
                if not extracted_here and btitle and body:
                    cards.append({"front": btitle, "back": body[:240], "source_page": ptitle, "box": 1, "next_review": next_rev})

        deck_obj = {
            "title": d_title,
            "section": str(sec.get("title") or ""),
            "created_at": _dt.datetime.now().strftime("%Y-%m-%d"),
            "card_count": len(cards),
            "cards": cards,
        }
        decks = self._nb.setdefault("flashcard_decks", [])
        decks.append(deck_obj)
        self.set_dirty(True)
        return deck_obj

    def export_notebook_to_standalone_html_wiki(
        self,
        dest_html: str | Path,
        *,
        include_toc: bool = True,
        theme: str = "light",
    ) -> dict[str, Any]:
        """Export the entire notebook to a self-contained single-file HTML5 wiki with sidebar TOC and instant search."""
        import html as _html

        out_p = Path(dest_html)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        nb_title = str(self._nb.get("title") or "HMS-ENOTE Wiki")
        is_dark = str(theme or "light").strip().lower() == "dark"
        bg_c = "#0F172A" if is_dark else "#F8FAFC"
        card_c = "#1E293B" if is_dark else "#FFFFFF"
        fg_c = "#F1F5F9" if is_dark else "#0F172A"
        mut_c = "#94A3B8" if is_dark else "#475569"
        bdr_c = "#334155" if is_dark else "#E2E8F0"

        nav_parts: list[str] = []
        art_parts: list[str] = []
        page_total = 0
        for si, sec in enumerate(self._nb.get("sections") or []):
            stitle = _html.escape(str(sec.get("title") or f"Section {si + 1}"))
            nav_parts.append(f"<div class='sec-hdr'>{stitle}</div><ul>")
            for pi, pg in enumerate(sec.get("pages") or []):
                page_total += 1
                anchor = f"sec{si}_pg{pi}"
                ptitle = _html.escape(str(pg.get("title") or f"Page {pi + 1}"))
                nav_parts.append(f"<li><a href='#{anchor}'>{ptitle}</a></li>")
                blk_html: list[str] = []
                for blk in pg.get("blocks") or []:
                    bt = str(blk.get("title") or "").strip()
                    bd = str(blk.get("body") or blk.get("text") or "").strip()
                    if bt:
                        blk_html.append(f"<h3>{_html.escape(bt)}</h3>")
                    if bd:
                        blk_html.append(f"<pre>{_html.escape(bd)}</pre>")
                art_parts.append(
                    f"<article id='{anchor}' class='wiki-page'>"
                    f"<div class='crumb'>{stitle}</div>"
                    f"<h2>{ptitle}</h2>"
                    f"{''.join(blk_html) or '<p class=\"muted\">(Empty page)</p>'}"
                    f"</article>"
                )
            nav_parts.append("</ul>")

        sidebar_html = (
            f"<aside class='sidebar'><h1>{_html.escape(nb_title)}</h1>"
            "<input id='q' type='search' placeholder='Filter pages...' oninput='filterWiki()'/>"
            f"<nav>{''.join(nav_parts)}</nav></aside>"
            if include_toc
            else ""
        )
        html_doc = (
            "<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'/>"
            f"<title>{_html.escape(nb_title)}</title>"
            f"<style>body{{margin:0;display:flex;font-family:'Segoe UI',system-ui,sans-serif;background:{bg_c};color:{fg_c};}}"
            f".sidebar{{width:260px;min-height:100vh;padding:18px;border-right:1px solid {bdr_c};background:{card_c};box-sizing:border-box;}}"
            f".sidebar h1{{font-size:16px;margin:0 0 12px;color:#4D7C0F;}}"
            f".sidebar input{{width:100%;padding:7px 9px;border:1px solid {bdr_c};border-radius:6px;margin-bottom:12px;box-sizing:border-box;}}"
            f".sec-hdr{{font-size:11px;font-weight:700;text-transform:uppercase;color:{mut_c};margin-top:12px;}}"
            f".sidebar ul{{list-style:none;padding-left:8px;margin:4px 0 8px;}}.sidebar a{{color:{fg_c};text-decoration:none;font-size:13px;}}"
            f"main{{flex:1;padding:24px 32px;max-width:920px;}}"
            f".wiki-page{{background:{card_c};border:1px solid {bdr_c};border-radius:10px;padding:18px 22px;margin-bottom:18px;}}"
            f".crumb{{font-size:11px;color:#4D7C0F;font-weight:600;}}.wiki-page pre{{white-space:pre-wrap;font-family:inherit;line-height:1.5;}}"
            f".muted{{color:{mut_c};}}</style></head><body>{sidebar_html}<main>{''.join(art_parts)}</main>"
            "<script>function filterWiki(){var v=(document.getElementById('q')||{}).value||'';v=v.toLowerCase();"
            "document.querySelectorAll('.wiki-page').forEach(function(el){el.style.display=el.innerText.toLowerCase().indexOf(v)>=0?'':'none';});}</script>"
            "</body></html>"
        )
        out_p.write_text(html_doc, encoding="utf-8")
        return {
            "path": str(out_p),
            "title": nb_title,
            "section_count": len(self._nb.get("sections") or []),
            "page_count": page_total,
            "include_toc": bool(include_toc),
            "html_bytes": out_p.stat().st_size if out_p.exists() else 0,
        }

    def compute_notebook_readability_and_word_stats(self) -> dict[str, Any]:
        """Compute notebook-wide word count, sentence count, Flesch Reading Ease score, and estimated reading time."""
        import re as _re

        def _count_syllables(word: str) -> int:
            w = _re.sub(r"[^a-z]", "", word.lower())
            if not w:
                return 1
            if len(w) <= 3:
                return 1
            groups = _re.findall(r"[aeiouy]+", w)
            cnt = len(groups)
            if w.endswith("e") and cnt > 1:
                cnt -= 1
            return max(1, cnt)

        total_words = 0
        total_sents = 0
        total_sylls = 0
        per_section: list[dict[str, Any]] = []
        for sec in self._nb.get("sections") or []:
            sw = 0
            sp = 0
            for pg in sec.get("pages") or []:
                sp += 1
                chunks = [str(pg.get("title") or "")]
                for blk in pg.get("blocks") or []:
                    chunks.append(str(blk.get("title") or ""))
                    chunks.append(str(blk.get("body") or blk.get("text") or ""))
                txt = "\n".join(c for c in chunks if c.strip())
                words = _re.findall(r"[A-Za-z0-9\u00C0-\u024F\u1E00-\u1EFF]+", txt)
                sents = [s for s in _re.split(r"[.!?\n]+", txt) if s.strip()]
                sw += len(words)
                total_words += len(words)
                total_sents += max(1, len(sents)) if words else 0
                total_sylls += sum(_count_syllables(w) for w in words)
            per_section.append({
                "section": str(sec.get("title") or ""),
                "pages": sp,
                "words": sw,
            })

        avg_wps = round(total_words / max(1, total_sents), 2) if total_words else 0.0
        avg_spw = (total_sylls / max(1, total_words)) if total_words else 1.0
        flesch = round(206.835 - 1.015 * avg_wps - 84.6 * avg_spw, 1) if total_words else 100.0
        read_mins = round(total_words / 220.0, 2) if total_words else 0.0
        return {
            "total_words": total_words,
            "total_sentences": total_sents,
            "avg_words_per_sentence": avg_wps,
            "flesch_reading_ease": flesch,
            "estimated_reading_minutes": read_mins,
            "sections": per_section,
        }

    # ── Round 39 OneNote Parity: Meeting Actions, Page Version Diff/Rollback, Ink Bounds Indexing & Graph Orphan Audit ──

    def extract_meeting_action_items_and_owners(self, *, section_filter: str = "") -> dict[str, Any]:
        """Extract ACTION/TODO/checklist items with @owner, due:YYYY-MM-DD dates, and priority across notebook pages."""
        sec_f = str(section_filter or "").strip().lower()
        owner_rx = re.compile(r"@([A-Za-z0-9_.-]+)")
        due_rx = re.compile(r"(?:due:|by\s+)(\d{4}-\d{2}-\d{2})", re.IGNORECASE)
        prio_rx = re.compile(r"(!high|\[P1\]|!urgent|\[HIGH\])", re.IGNORECASE)
        items: list[dict[str, Any]] = []
        by_owner: dict[str, int] = {}
        for sec in self._nb.get("sections") or []:
            stitle = str(sec.get("title") or "")
            if sec_f and sec_f not in stitle.lower():
                continue
            for pg in sec.get("pages") or []:
                ptitle = str(pg.get("title") or "")
                for blk in pg.get("blocks") or []:
                    body = str(blk.get("body") or blk.get("text") or "")
                    for ln in body.splitlines():
                        s = ln.strip()
                        done = False
                        task_txt = ""
                        if s.startswith(("[ ] ", "- [ ] ")):
                            task_txt = s.split("] ", 1)[1].strip()
                        elif s.startswith(("[x] ", "[X] ", "- [x] ", "- [X] ")):
                            done = True
                            task_txt = s.split("] ", 1)[1].strip()
                        elif s.upper().startswith(("ACTION:", "TODO:", "FOLLOW-UP:")):
                            task_txt = s.split(":", 1)[1].strip()
                        if task_txt:
                            om = owner_rx.search(task_txt)
                            dm = due_rx.search(task_txt)
                            owner = om.group(1) if om else "unassigned"
                            due = dm.group(1) if dm else ""
                            prio = "high" if prio_rx.search(task_txt) else "normal"
                            items.append(
                                {
                                    "section": stitle,
                                    "page": ptitle,
                                    "task": task_txt,
                                    "owner": owner,
                                    "due_date": due,
                                    "priority": prio,
                                    "done": done,
                                }
                            )
                            by_owner[owner] = by_owner.get(owner, 0) + 1
        return {
            "total_items": len(items),
            "open_count": sum(1 for it in items if not it["done"]),
            "done_count": sum(1 for it in items if it["done"]),
            "by_owner": by_owner,
            "items": items,
        }

    def compare_page_versions_and_rollback(
        self,
        *,
        version_index: int = 0,
        rollback: bool = False,
        sec_idx: int | None = None,
        page_idx: int | None = None,
    ) -> dict[str, Any]:
        """Compute unified line diff between a saved page version snapshot and current page, optionally rolling back losslessly."""
        import copy as _copy
        import difflib as _difflib

        secs = self._nb.get("sections") or []
        si = self._sec_idx if sec_idx is None else max(0, min(len(secs) - 1, int(sec_idx)))
        pages = secs[si].get("pages") or []
        pi = self._page_idx if page_idx is None else max(0, min(len(pages) - 1, int(page_idx)))
        pg = pages[pi]
        versions = pg.setdefault("versions", [])
        if not versions:
            return {"has_versions": False, "diff_lines": [], "rolled_back": False}
        vi = max(0, min(len(versions) - 1, int(version_index)))
        snap = versions[vi]

        def _page_text_lines(obj: dict[str, Any]) -> list[str]:
            out = [f"# {str(obj.get('title') or '')}"]
            for b in obj.get("blocks") or []:
                bt = str(b.get("title") or "").strip()
                bb = str(b.get("body") or b.get("text") or "")
                if bt:
                    out.append(f"## {bt}")
                out.extend(bb.splitlines())
            return out

        snap_lines = _page_text_lines(snap)
        cur_lines = _page_text_lines(pg)
        diff_lines = list(
            _difflib.unified_diff(
                snap_lines,
                cur_lines,
                fromfile=f"version_{vi}",
                tofile="current",
                lineterm="",
            )
        )
        rolled = False
        if rollback and not self._read_only:
            self._push_nb_undo()
            now_s = _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            # Preserve current state before rolling back
            versions.append(
                {
                    "saved_at": now_s,
                    "title": str(pg.get("title") or ""),
                    "blocks": _copy.deepcopy(pg.get("blocks") or []),
                }
            )
            pg["title"] = str(snap.get("title") or pg.get("title") or "")
            pg["blocks"] = _copy.deepcopy(snap.get("blocks") or [])
            pg["updated_at"] = now_s
            rolled = True
            self._refresh_nav()
            self._on_mutated()
        return {
            "has_versions": True,
            "version_index": vi,
            "version_count": len(versions),
            "added_lines": sum(1 for ln in diff_lines if ln.startswith("+") and not ln.startswith("+++")),
            "removed_lines": sum(1 for ln in diff_lines if ln.startswith("-") and not ln.startswith("---")),
            "diff_lines": diff_lines,
            "rolled_back": rolled,
        }

    def index_ink_stroke_bounds_and_tag_regions(
        self,
        *,
        sec_idx: int | None = None,
        page_idx: int | None = None,
    ) -> dict[str, Any]:
        """Compute spatial bounding boxes, path lengths, colors, and text-block intersections for all ink strokes on a page."""
        import math as _mi

        secs = self._nb.get("sections") or []
        si = self._sec_idx if sec_idx is None else max(0, min(len(secs) - 1, int(sec_idx)))
        pages = secs[si].get("pages") or []
        pi = self._page_idx if page_idx is None else max(0, min(len(pages) - 1, int(page_idx)))
        pg = pages[pi]
        strokes = pg.get("ink_strokes") or []
        indexed: list[dict[str, Any]] = []
        colors: set[str] = set()
        total_len = 0.0
        for idx, st in enumerate(strokes):
            pts_raw = st.get("points") or []
            pts: list[tuple[float, float]] = []
            for pt in pts_raw:
                if isinstance(pt, (list, tuple)) and len(pt) >= 2:
                    pts.append((float(pt[0]), float(pt[1])))
                elif isinstance(pt, dict) and "x" in pt and "y" in pt:
                    pts.append((float(pt["x"]), float(pt["y"])))
            if not pts:
                continue
            xs = [p[0] for p in pts]
            ys = [p[1] for p in pts]
            slen = sum(_mi.hypot(pts[k + 1][0] - pts[k][0], pts[k + 1][1] - pts[k][1]) for k in range(len(pts) - 1))
            total_len += slen
            col = str(st.get("color") or "#1E293B")
            colors.add(col)
            bbox = [round(min(xs), 1), round(min(ys), 1), round(max(xs), 1), round(max(ys), 1)]
            indexed.append(
                {
                    "stroke_idx": idx,
                    "color": col,
                    "width": float(st.get("width") or 2.0),
                    "point_count": len(pts),
                    "length_px": round(slen, 1),
                    "bbox": bbox,
                }
            )
        block_hits: dict[str, int] = {}
        for blk in pg.get("blocks") or []:
            bid = str(blk.get("id") or "")
            bx = float(blk.get("x") or 0.0)
            by = float(blk.get("y") or 0.0)
            bw = float(blk.get("w") or 320.0)
            bh = float(blk.get("h") or 120.0)
            hits = 0
            for ix in indexed:
                x0, y0, x1, y1 = ix["bbox"]
                if not (x1 < bx or x0 > bx + bw or y1 < by or y0 > by + bh):
                    hits += 1
            if hits > 0 and bid:
                block_hits[bid] = hits
        return {
            "page_title": str(pg.get("title") or ""),
            "stroke_count": len(indexed),
            "total_length_px": round(total_len, 1),
            "colors_used": sorted(colors),
            "annotated_blocks": block_hits,
            "strokes": indexed,
        }

    def audit_notebook_graph_orphans_and_broken_links(self) -> dict[str, Any]:
        """Audit the notebook's [[wiki]] and hms-note:// link graph for broken links, orphan pages, and top hub pages."""
        wiki_rx = re.compile(r"\[\[([^\]]+)\]\]")
        uri_rx = re.compile(r"hms-note://([A-Za-z0-9_/-]+)")
        pages_by_id: dict[str, str] = {}
        pages_by_title_low: dict[str, str] = {}
        all_pages: list[tuple[str, str, dict[str, Any]]] = []
        for sec in self._nb.get("sections") or []:
            stitle = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                pid = str(pg.get("id") or "")
                ptitle = str(pg.get("title") or "Untitled").strip()
                if pid:
                    pages_by_id[pid] = ptitle
                pages_by_title_low[ptitle.lower()] = pid or ptitle
                all_pages.append((stitle, pid or ptitle, pg))

        in_deg: dict[str, int] = {k: 0 for _, k, _ in all_pages}
        out_deg: dict[str, int] = {k: 0 for _, k, _ in all_pages}
        broken_links: list[dict[str, str]] = []
        edge_count = 0
        for stitle, pkey, pg in all_pages:
            ptitle = str(pg.get("title") or "Untitled")
            text_all = "\n".join(str(b.get("body") or b.get("text") or "") for b in (pg.get("blocks") or []))
            for m in wiki_rx.finditer(text_all):
                tgt_name = m.group(1).strip()
                tgt_key = pages_by_title_low.get(tgt_name.lower())
                if tgt_key:
                    out_deg[pkey] = out_deg.get(pkey, 0) + 1
                    in_deg[tgt_key] = in_deg.get(tgt_key, 0) + 1
                    edge_count += 1
                else:
                    broken_links.append({"source_page": ptitle, "section": stitle, "target": f"[[{tgt_name}]]"})
            for m in uri_rx.finditer(text_all):
                tid = m.group(1).split("/")[-1]
                if tid in pages_by_id:
                    out_deg[pkey] = out_deg.get(pkey, 0) + 1
                    in_deg[tid] = in_deg.get(tid, 0) + 1
                    edge_count += 1
                else:
                    broken_links.append({"source_page": ptitle, "section": stitle, "target": m.group(0)})

        orphans = [
            str(pg.get("title") or "Untitled")
            for _, pkey, pg in all_pages
            if in_deg.get(pkey, 0) == 0 and out_deg.get(pkey, 0) == 0
        ]
        hubs = sorted(
            [
                {"page": str(pg.get("title") or "Untitled"), "in_degree": in_deg.get(pkey, 0), "out_degree": out_deg.get(pkey, 0)}
                for _, pkey, pg in all_pages
            ],
            key=lambda x: (x["in_degree"] + x["out_degree"]),
            reverse=True,
        )[:5]
        return {
            "page_count": len(all_pages),
            "edge_count": edge_count,
            "broken_link_count": len(broken_links),
            "broken_links": broken_links,
            "orphan_count": len(orphans),
            "orphan_pages": orphans,
            "top_hubs": hubs,
        }

    # ── Round 40 OneNote Pro Parity: ADR Decision Log, Markdown Importer, Tag/Task Burndown & Section-to-DOCX Export ──

    def create_decision_adr_log_page(
        self,
        adr_id: str,
        title: str,
        *,
        status: str = "Accepted",
        context: str = "",
        decision: str = "",
        consequences: str = "",
        section_title: str = "Architecture",
    ) -> dict[str, Any]:
        """Create a structured Architecture Decision Record (ADR) page with Status, Context, Decision, and Consequences blocks."""
        sec_name = str(section_title or "Architecture").strip() or "Architecture"
        aid = str(adr_id or "ADR-001").strip()
        ttl = str(title or "Architecture Decision").strip()
        st = str(status or "Accepted").strip()
        self._push_nb_undo()
        secs = self._nb.setdefault("sections", [])
        sec_idx = next((i for i, s in enumerate(secs) if str(s.get("title") or "").strip().lower() == sec_name.lower()), None)
        if sec_idx is None:
            secs.append({"id": f"sec_{uuid.uuid4().hex[:6]}", "title": sec_name, "color": "#0F766E", "pages": []})
            sec_idx = len(secs) - 1
        pid = f"adr_{uuid.uuid4().hex[:8]}"
        blocks = [
            {
                "id": f"{pid}_meta", "x": 24.0, "y": 24.0, "w": 680.0,
                "title": f"{aid}: {ttl}",
                "body": f"Status: {st}\nDate: 2026-12-05\nTags: #adr #{st.lower()}",
                "text": f"Status: {st}\nDate: 2026-12-05\nTags: #adr #{st.lower()}",
                "tags": ["adr", st.lower()],
            },
            {
                "id": f"{pid}_ctx", "x": 24.0, "y": 116.0, "w": 680.0,
                "title": "1. Context & Problem Statement",
                "body": str(context or "Document the architectural constraints and operational context."),
                "text": str(context or "Document the architectural constraints and operational context."),
                "tags": ["context"],
            },
            {
                "id": f"{pid}_dec", "x": 24.0, "y": 228.0, "w": 680.0,
                "title": "2. Decision Outcome",
                "body": str(decision or "Adopt native Rust OOXML core with Live Office 16 verification."),
                "text": str(decision or "Adopt native Rust OOXML core with Live Office 16 verification."),
                "tags": ["decision"],
            },
            {
                "id": f"{pid}_cons", "x": 24.0, "y": 340.0, "w": 680.0,
                "title": "3. Consequences & Follow-up Tasks",
                "body": str(consequences or "[x] Verify Office 16 COM round-trip\n[ ] Publish release notes"),
                "text": str(consequences or "[x] Verify Office 16 COM round-trip\n[ ] Publish release notes"),
                "tags": ["consequences"],
            },
        ]
        page_obj = {
            "id": pid,
            "title": f"{aid} - {ttl}",
            "tags": ["adr", st.lower()],
            "blocks": blocks,
            "strokes": [],
        }
        secs[sec_idx].setdefault("pages", []).append(page_obj)
        self._sec_idx = sec_idx
        self._page_idx = len(secs[sec_idx]["pages"]) - 1
        self._refresh_nav()
        self._on_mutated()
        return {
            "section": sec_name,
            "page_id": pid,
            "adr_id": aid,
            "status": st,
            "title": page_obj["title"],
            "block_count": len(blocks),
        }

    def convert_markdown_document_to_notebook_pages(
        self,
        markdown_text: str,
        *,
        section_title: str = "Imported Markdown",
    ) -> dict[str, Any]:
        """Parse Markdown H1 (#) pages and H2 (##) sections into structured OneNote pages and note blocks."""
        sec_name = str(section_title or "Imported Markdown").strip() or "Imported Markdown"
        self._push_nb_undo()
        secs = self._nb.setdefault("sections", [])
        sec_idx = next((i for i, s in enumerate(secs) if str(s.get("title") or "").strip().lower() == sec_name.lower()), None)
        if sec_idx is None:
            secs.append({"id": f"sec_{uuid.uuid4().hex[:6]}", "title": sec_name, "color": "#185ABD", "pages": []})
            sec_idx = len(secs) - 1

        pages_spec: list[dict[str, Any]] = []
        cur_page: dict[str, Any] | None = None
        cur_blk_title = "Notes"
        cur_lines: list[str] = []

        def _flush_block() -> None:
            nonlocal cur_lines
            if cur_page is not None and any(ln.strip() for ln in cur_lines):
                body = "\n".join(cur_lines).strip()
                y_pos = 24.0 + len(cur_page["blocks"]) * 124.0
                cur_page["blocks"].append({
                    "id": f"md_{uuid.uuid4().hex[:6]}",
                    "x": 24.0,
                    "y": y_pos,
                    "w": 660.0,
                    "title": cur_blk_title,
                    "body": body,
                    "text": body,
                    "tags": ["markdown"],
                })
            cur_lines = []

        for raw_ln in str(markdown_text or "").splitlines():
            m1 = re.match(r"^#\s+(.+)$", raw_ln.strip())
            m2 = re.match(r"^##\s+(.+)$", raw_ln.strip())
            if m1:
                _flush_block()
                cur_page = {
                    "id": f"mdpg_{uuid.uuid4().hex[:8]}",
                    "title": m1.group(1).strip(),
                    "tags": ["markdown"],
                    "blocks": [],
                    "strokes": [],
                }
                pages_spec.append(cur_page)
                cur_blk_title = "Overview"
            elif m2:
                if cur_page is None:
                    cur_page = {
                        "id": f"mdpg_{uuid.uuid4().hex[:8]}",
                        "title": "Imported Notes",
                        "tags": ["markdown"],
                        "blocks": [],
                        "strokes": [],
                    }
                    pages_spec.append(cur_page)
                _flush_block()
                cur_blk_title = m2.group(1).strip()
            else:
                if cur_page is None and raw_ln.strip():
                    cur_page = {
                        "id": f"mdpg_{uuid.uuid4().hex[:8]}",
                        "title": "Imported Notes",
                        "tags": ["markdown"],
                        "blocks": [],
                        "strokes": [],
                    }
                    pages_spec.append(cur_page)
                cur_lines.append(raw_ln)
        _flush_block()

        target_pages = secs[sec_idx].setdefault("pages", [])
        target_pages.extend(pages_spec)
        if pages_spec:
            self._sec_idx = sec_idx
            self._page_idx = len(target_pages) - 1
            self._refresh_nav()
            self._on_mutated()
        return {
            "section": sec_name,
            "imported_page_count": len(pages_spec),
            "imported_block_count": sum(len(p["blocks"]) for p in pages_spec),
            "page_titles": [p["title"] for p in pages_spec],
        }

    def compute_tag_frequency_and_task_burndown(self) -> dict[str, Any]:
        """Compute global tag frequency distribution and per-section checkbox task burndown metrics."""
        tag_freq: dict[str, int] = {}
        sec_burndown: list[dict[str, Any]] = []
        tot_open = 0
        tot_done = 0
        task_rx = re.compile(r"^\s*(?:[-*]\s+)?\[( |x|X)\]\s+(.+)$")
        for sec in self._nb.get("sections") or []:
            stitle = str(sec.get("title") or "Untitled")
            s_open = 0
            s_done = 0
            for pg in sec.get("pages") or []:
                for t in pg.get("tags") or []:
                    tn = str(t).strip().lstrip("#").lower()
                    if tn:
                        tag_freq[tn] = tag_freq.get(tn, 0) + 1
                for blk in pg.get("blocks") or []:
                    for t in blk.get("tags") or []:
                        tn = str(t).strip().lstrip("#").lower()
                        if tn:
                            tag_freq[tn] = tag_freq.get(tn, 0) + 1
                    txt = str(blk.get("body") or blk.get("text") or "")
                    for m in re.finditer(r"(?<![A-Za-z0-9_])#([A-Za-z][A-Za-z0-9_-]{1,31})", txt):
                        tn = m.group(1).lower()
                        tag_freq[tn] = tag_freq.get(tn, 0) + 1
                    for ln in txt.splitlines():
                        mt = task_rx.match(ln)
                        if mt:
                            if mt.group(1).lower() == "x":
                                s_done += 1
                            else:
                                s_open += 1
            tot_open += s_open
            tot_done += s_done
            s_tot = s_open + s_done
            sec_burndown.append({
                "section": stitle,
                "open_tasks": s_open,
                "done_tasks": s_done,
                "total_tasks": s_tot,
                "completion_pct": round(100.0 * s_done / s_tot, 1) if s_tot else 0.0,
            })
        grand_tot = tot_open + tot_done
        return {
            "unique_tags": len(tag_freq),
            "tag_frequencies": dict(sorted(tag_freq.items(), key=lambda kv: (-kv[1], kv[0]))),
            "total_tasks": grand_tot,
            "open_tasks": tot_open,
            "done_tasks": tot_done,
            "remaining_ratio": round(tot_open / grand_tot, 3) if grand_tot else 0.0,
            "completion_pct": round(100.0 * tot_done / grand_tot, 1) if grand_tot else 0.0,
            "sections": sec_burndown,
        }

    def export_section_to_word_docx_report(
        self,
        dest_docx: str | Path,
        *,
        section_index: int | None = None,
    ) -> dict[str, Any]:
        """Export an entire OneNote section directly to a native Word 16 .docx report via hms_office_core."""
        import hms_office_core as _hoc

        secs = self._nb.get("sections") or []
        if not secs:
            raise RuntimeError("Notebook contains no sections to export")
        s_idx = self._sec_idx if section_index is None else int(section_index)
        s_idx = max(0, min(len(secs) - 1, s_idx))
        sec = secs[s_idx]
        stitle = str(sec.get("title") or f"Section {s_idx + 1}")
        blocks: list[dict[str, Any]] = [
            {
                "kind": "paragraph",
                "style_id": "Title",
                "align": "left",
                "space_after_twips": 160,
                "runs": [{"text": f"HMS-ENOTE Section Report: {stitle}", "bold": True, "font_size_pt": 20.0, "color": "#185ABD"}],
            }
        ]
        page_cnt = 0
        block_cnt = 0
        for pg in sec.get("pages") or []:
            page_cnt += 1
            ptitle = str(pg.get("title") or f"Page {page_cnt}")
            blocks.append({
                "kind": "paragraph",
                "style_id": "Heading1",
                "space_before_twips": 200,
                "space_after_twips": 80,
                "runs": [{"text": ptitle, "bold": True, "font_size_pt": 14.0, "color": "#0F172A"}],
            })
            for blk in pg.get("blocks") or []:
                block_cnt += 1
                btitle = str(blk.get("title") or "").strip()
                bbody = str(blk.get("body") or blk.get("text") or "").strip()
                if btitle:
                    blocks.append({
                        "kind": "paragraph",
                        "style_id": "Heading2",
                        "space_before_twips": 100,
                        "runs": [{"text": btitle, "bold": True, "font_size_pt": 11.5, "color": "#0F766E"}],
                    })
                if bbody:
                    for ln in bbody.splitlines():
                        if ln.strip():
                            blocks.append({
                                "kind": "paragraph",
                                "style_id": "Normal",
                                "runs": [{"text": ln, "font_size_pt": 10.5, "color": "#1E293B"}],
                            })

        doc_model = {
            "doc_title": f"Section Report: {stitle}",
            "doc_author": "HMS-ENOTE",
            "header_text": f"HMS-ENOTE  |  {stitle}",
            "footer_text": "Exported natively to Word 16 OOXML (.docx)",
            "blocks": blocks,
        }
        out_p = Path(dest_docx)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        _hoc.word_write_docx_json(json.dumps(doc_model, ensure_ascii=False), str(out_p), False)
        return {
            "path": str(out_p),
            "section": stitle,
            "page_count": page_cnt,
            "block_count": block_cnt,
            "docx_bytes": out_p.stat().st_size if out_p.exists() else 0,
        }

    # ── Round 41 OneNote/Knowledge Parity: Sprint Retrospective, Backlink Graph, Static Wiki Bundle & Spaced-Repetition Queue ──

    def create_retrospective_sprint_review_page(
        self,
        sprint_name: str,
        *,
        went_well: list[str] | None = None,
        needs_improvement: list[str] | None = None,
        action_items: list[str] | None = None,
        section_title: str = "Retrospectives",
    ) -> dict[str, Any]:
        """Create a structured Agile Sprint Retrospective page with Went Well, Needs Improvement, Action Checklist, and Summary Table."""
        if self._read_only:
            return {}
        sname = str(sprint_name or "Sprint 41").strip()
        sec_t = str(section_title or "Retrospectives").strip() or "Retrospectives"
        well = [str(x).strip() for x in (went_well or ["Native OOXML parity passed 100%", "Zero regressions across all Rust crates"]) if str(x).strip()]
        impr = [str(x).strip() for x in (needs_improvement or ["Reduce release packaging turnaround time"]) if str(x).strip()]
        acts = [str(x).strip() for x in (action_items or ["Automate COM probe fixture warm-up @Minh", "Expand visual regression baseline @Lan"]) if str(x).strip()]

        self._push_nb_undo()
        secs = self._nb.setdefault("sections", [])
        target_sec_idx = next((i for i, s in enumerate(secs) if str(s.get("title") or "").strip().lower() == sec_t.lower()), None)
        if target_sec_idx is None:
            target_sec_idx = len(secs)
            secs.append({
                "id": f"sec_{uuid.uuid4().hex[:6]}",
                "title": sec_t,
                "color": "#0F766E",
                "pages": [],
            })

        now_s = _dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        pid = f"retro_{uuid.uuid4().hex[:6]}"
        blocks = [
            {
                "id": f"r_well_{uuid.uuid4().hex[:5]}",
                "x": 36.0,
                "y": 32.0,
                "w": 310.0,
                "title": "What Went Well",
                "body": "\n".join(f"- {item}" for item in well),
                "tag": "important",
            },
            {
                "id": f"r_impr_{uuid.uuid4().hex[:5]}",
                "x": 368.0,
                "y": 32.0,
                "w": 310.0,
                "title": "Needs Improvement",
                "body": "\n".join(f"- {item}" for item in impr),
                "tag": "question",
            },
            {
                "id": f"r_act_{uuid.uuid4().hex[:5]}",
                "x": 36.0,
                "y": 210.0,
                "w": 642.0,
                "title": "Action Items",
                "body": "\n".join(f"- [ ] {item}" for item in acts),
                "tag": "todo",
            },
            {
                "id": f"r_sum_{uuid.uuid4().hex[:5]}",
                "x": 36.0,
                "y": 360.0,
                "w": 642.0,
                "title": f"{sname} Summary Metrics",
                "body": "",
                "tag": "",
                "table_rows": [
                    ["Category", "Count"],
                    ["Went Well", str(len(well))],
                    ["Needs Improvement", str(len(impr))],
                    ["Action Items", str(len(acts))],
                ],
            },
        ]
        new_pg = {
            "id": pid,
            "title": f"Retrospective - {sname}",
            "created_at": now_s,
            "updated_at": now_s,
            "level": 0,
            "tags_meta": ["retrospective", "sprint", sname.lower().replace(" ", "_")],
            "blocks": blocks,
            "ink_strokes": [],
        }
        secs[target_sec_idx].setdefault("pages", []).append(new_pg)
        self._sec_idx = target_sec_idx
        self._page_idx = len(secs[target_sec_idx]["pages"]) - 1
        self._refresh_nav()
        self._on_mutated()
        return {
            "page_id": pid,
            "section_title": sec_t,
            "title": new_pg["title"],
            "went_well_count": len(well),
            "needs_improvement_count": len(impr),
            "action_item_count": len(acts),
            "block_count": len(blocks),
        }

    def build_wikilink_backlinks_knowledge_graph(self) -> dict[str, Any]:
        """Build a directed knowledge graph of [[WikiLinks]] and hms-note:// references with backlinks, orphans, and hub rankings."""
        nodes: dict[str, dict[str, Any]] = {}
        title_to_id: dict[str, str] = {}
        for sec in self._nb.get("sections") or []:
            stitle = str(sec.get("title") or "")
            for pg in sec.get("pages") or []:
                pid = str(pg.get("id") or "")
                ptitle = str(pg.get("title") or "Untitled")
                if not pid:
                    continue
                nodes[pid] = {"id": pid, "title": ptitle, "section": stitle, "out_links": [], "backlinks": []}
                title_to_id[ptitle.strip().lower()] = pid

        edges: list[dict[str, str]] = []
        unresolved: list[dict[str, str]] = []
        wl_rx = re.compile(r"\[\[([^\]]+)\]\]")
        uri_rx = re.compile(r"hms-note://([A-Za-z0-9_/-]+)")

        for sec in self._nb.get("sections") or []:
            for pg in sec.get("pages") or []:
                src_id = str(pg.get("id") or "")
                if src_id not in nodes:
                    continue
                blob = "\n".join(
                    f"{blk.get('title') or ''}\n{blk.get('body') or ''}"
                    for blk in (pg.get("blocks") or [])
                )
                seen_targets: set[str] = set()
                for m in wl_rx.finditer(blob):
                    raw_t = m.group(1).strip()
                    tgt_id = title_to_id.get(raw_t.lower(), "")
                    if tgt_id and tgt_id != src_id:
                        if tgt_id not in seen_targets:
                            seen_targets.add(tgt_id)
                            edges.append({"source": src_id, "target": tgt_id, "kind": "wikilink", "label": raw_t})
                    elif raw_t:
                        unresolved.append({"source": src_id, "target_text": raw_t})
                for m in uri_rx.finditer(blob):
                    cand = m.group(1).split("/")[-1].strip()
                    if cand in nodes and cand != src_id and cand not in seen_targets:
                        seen_targets.add(cand)
                        edges.append({"source": src_id, "target": cand, "kind": "uri", "label": m.group(0)})

        for e in edges:
            nodes[e["source"]]["out_links"].append(e["target"])
            nodes[e["target"]]["backlinks"].append(e["source"])

        orphans = [n["id"] for n in nodes.values() if not n["out_links"] and not n["backlinks"]]
        hubs = sorted(
            [
                {
                    "id": n["id"],
                    "title": n["title"],
                    "in_degree": len(n["backlinks"]),
                    "out_degree": len(n["out_links"]),
                    "degree": len(n["backlinks"]) + len(n["out_links"]),
                }
                for n in nodes.values()
            ],
            key=lambda x: (-x["degree"], x["title"]),
        )
        return {
            "node_count": len(nodes),
            "edge_count": len(edges),
            "orphan_count": len(orphans),
            "orphans": orphans,
            "unresolved_links": unresolved,
            "hubs": hubs,
            "nodes": nodes,
            "edges": edges,
        }

    def export_notebook_to_static_html_wiki_bundle(self, dest_dir: str | Path) -> dict[str, Any]:
        """Export the notebook to a static HTML wiki bundle with resolved [[WikiLinks]], per-page Backlinks, and graph.json."""
        import html as _html

        root = Path(dest_dir)
        root.mkdir(parents=True, exist_ok=True)
        graph = self.build_wikilink_backlinks_knowledge_graph()
        nodes = graph["nodes"]

        id_to_file: dict[str, str] = {}
        title_to_file: dict[str, str] = {}
        page_records: list[tuple[str, dict[str, Any], str]] = []
        for si, sec in enumerate(self._nb.get("sections") or []):
            stitle = str(sec.get("title") or f"Section {si + 1}")
            for pi, pg in enumerate(sec.get("pages") or []):
                pid = str(pg.get("id") or f"p_{si}_{pi}")
                slug = re.sub(r"[^A-Za-z0-9_-]+", "_", pid).strip("_") or f"page_{si}_{pi}"
                fname = f"wiki_{slug}.html"
                id_to_file[pid] = fname
                title_to_file[str(pg.get("title") or "").strip().lower()] = fname
                page_records.append((stitle, pg, fname))

        def _render_body(txt: str) -> str:
            esc = _html.escape(str(txt or ""))
            esc = re.sub(
                r"\[\[([^\]]+)\]\]",
                lambda m: (
                    f'<a class="wl" href="{_html.escape(title_to_file[m.group(1).strip().lower()])}">{m.group(1)}</a>'
                    if m.group(1).strip().lower() in title_to_file
                    else f'<span class="wl-missing">{m.group(0)}</span>'
                ),
                esc,
            )
            return esc.replace("\n", "<br>")

        css = (
            "body{font-family:'Segoe UI',sans-serif;margin:0;background:#F8FAFC;color:#0F172A;display:flex;min-height:100vh}"
            "nav{width:250px;background:#FFFFFF;border-right:1px solid #E2E8F0;padding:18px;box-sizing:border-box}"
            "nav a{display:block;padding:6px 8px;color:#1E293B;text-decoration:none;border-radius:5px;font-size:13px}"
            "nav a:hover{background:#ECFCCB;color:#3F6212}"
            "main{flex:1;padding:28px 36px;max-width:860px}.blk{background:#FFFFFF;border:1px solid #E2E8F0;border-radius:8px;padding:16px;margin-bottom:14px}"
            "a.wl{color:#4D7C0F;font-weight:600;text-decoration:none;border-bottom:1px dashed #4D7C0F}"
            ".backlinks{margin-top:24px;padding:14px;background:#F7FEE7;border:1px solid #D9F99D;border-radius:8px}"
        )
        nav_links = "".join(
            f'<a href="{_html.escape(fn)}">{_html.escape(str(pg.get("title") or "Untitled"))}</a>'
            for _st, pg, fn in page_records
        )
        nb_title = str(self._nb.get("title") or "HMS-ENOTE Wiki")
        written_files: list[str] = []
        for stitle, pg, fname in page_records:
            pid = str(pg.get("id") or "")
            ptitle = str(pg.get("title") or "Untitled")
            blks_parts: list[str] = []
            for b in pg.get("blocks") or []:
                bt_h = f"<h3>{_html.escape(str(b.get('title') or ''))}</h3>" if b.get("title") else ""
                bb_h = _render_body(str(b.get("body") or ""))
                blks_parts.append(f'<section class="blk">{bt_h}<div>{bb_h}</div></section>')
            blks_html = "".join(blks_parts)
            bl_ids = (nodes.get(pid) or {}).get("backlinks") or []
            bl_html = ""
            if bl_ids:
                bl_items = "".join(
                    f'<li><a href="{_html.escape(id_to_file.get(bid, "#"))}">{_html.escape(str((nodes.get(bid) or {}).get("title") or bid))}</a></li>'
                    for bid in bl_ids
                )
                bl_html = f'<aside class="backlinks"><h4>Backlinks ({len(bl_ids)})</h4><ul>{bl_items}</ul></aside>'
            html_out = (
                f'<!doctype html><html lang="en"><head><meta charset="utf-8"><title>{_html.escape(ptitle)}</title><style>{css}</style></head><body>'
                f'<nav><h2>{_html.escape(nb_title)}</h2><a href="index.html">Home</a>{nav_links}</nav>'
                f'<main><small>{_html.escape(stitle)}</small><h1>{_html.escape(ptitle)}</h1>{blks_html}{bl_html}</main></body></html>'
            )
            (root / fname).write_text(html_out, encoding="utf-8")
            written_files.append(fname)

        index_html = (
            f'<!doctype html><html lang="en"><head><meta charset="utf-8"><title>{_html.escape(nb_title)}</title><style>{css}</style></head><body>'
            f'<nav><h2>{_html.escape(nb_title)}</h2>{nav_links}</nav>'
            f'<main><h1>{_html.escape(nb_title)}</h1><p>Exported {len(page_records)} wiki pages and {graph["edge_count"]} wikilink edge(s).</p></main></body></html>'
        )
        (root / "index.html").write_text(index_html, encoding="utf-8")
        (root / "graph.json").write_text(json.dumps(graph, ensure_ascii=False, indent=2), encoding="utf-8")
        return {
            "dest_dir": str(root),
            "index_path": str(root / "index.html"),
            "graph_path": str(root / "graph.json"),
            "page_count": len(page_records),
            "edge_count": graph["edge_count"],
            "files": written_files,
        }

    def run_spaced_repetition_flashcard_review_queue(
        self,
        *,
        quality_map: dict[str, int] | None = None,
    ) -> dict[str, Any]:
        """Extract Q:/A: and Term :: Definition flashcards, return due review queue, and apply SM-2 updates for quality_map."""
        from datetime import date as _date, timedelta as _td

        today_s = _date.today().isoformat()
        existing_by_front = {
            str(c.get("front") or "").strip().lower(): dict(c)
            for c in (self._nb.get("flashcards") or [])
            if isinstance(c, dict) and str(c.get("front") or "").strip()
        }
        cards: list[dict[str, Any]] = []
        seen_fronts: set[str] = set()
        seq = 1
        for sec in self._nb.get("sections") or []:
            for pg in sec.get("pages") or []:
                pid = str(pg.get("id") or "")
                for blk in pg.get("blocks") or []:
                    lines = [ln.strip() for ln in str(blk.get("body") or "").splitlines() if ln.strip()]
                    i = 0
                    while i < len(lines):
                        ln = lines[i]
                        front, back = "", ""
                        if "::" in ln:
                            f_p, b_p = ln.split("::", 1)
                            front, back = f_p.strip(), b_p.strip()
                        elif re.match(r"(?i)^Q:\s*(.+)$", ln) and i + 1 < len(lines):
                            m_a = re.match(r"(?i)^A:\s*(.+)$", lines[i + 1])
                            if m_a:
                                front = re.sub(r"(?i)^Q:\s*", "", ln).strip()
                                back = m_a.group(1).strip()
                                i += 1
                        if front and back and front.lower() not in seen_fronts:
                            seen_fronts.add(front.lower())
                            prev = existing_by_front.get(front.lower())
                            if prev:
                                card = dict(prev)
                                card["back"] = back
                            else:
                                card = {
                                    "id": f"sr_{seq}",
                                    "page_id": pid,
                                    "front": front,
                                    "back": back,
                                    "ease_factor": 2.5,
                                    "interval_days": 0,
                                    "repetitions": 0,
                                    "next_review_date": today_s,
                                }
                            cards.append(card)
                            seq += 1
                        i += 1

        reviewed_ids: list[str] = []
        qmap = {str(k).strip().lower(): max(0, min(5, int(v))) for k, v in (quality_map or {}).items()}
        for card in cards:
            cid_low = str(card["id"]).lower()
            fr_low = str(card["front"]).lower()
            q = qmap.get(cid_low, qmap.get(fr_low))
            if q is not None:
                ef = float(card.get("ease_factor") or 2.5)
                reps = int(card.get("repetitions") or 0)
                iv = int(card.get("interval_days") or 0)
                if q < 3:
                    reps = 0
                    iv = 1
                else:
                    iv = 1 if reps == 0 else (6 if reps == 1 else max(1, int(round(iv * ef))))
                    reps += 1
                ef = max(1.3, round(ef + (0.1 - (5 - q) * (0.08 + (5 - q) * 0.02)), 3))
                card["ease_factor"] = ef
                card["repetitions"] = reps
                card["interval_days"] = iv
                card["next_review_date"] = (_date.today() + _td(days=iv)).isoformat()
                reviewed_ids.append(str(card["id"]))

        self._nb["flashcards"] = cards
        if reviewed_ids or cards:
            self.set_dirty(True)
        due_cards = [c for c in cards if str(c.get("next_review_date") or today_s) <= today_s]
        return {
            "total_cards": len(cards),
            "due_count": len(due_cards),
            "reviewed_count": len(reviewed_ids),
            "reviewed_ids": reviewed_ids,
            "due_cards": due_cards,
            "cards": cards,
        }

    # ── Round 42 Knowledge & Note Parity: ADR Decision Page, Code Snippet Library, Regex Search/Replace & Master TOC ──

    def create_adr_architecture_decision_record_page(
        self,
        *,
        adr_number: int = 1,
        title: str = "Adopt Native Rust OOXML Engines",
        status: str = "Accepted",
        context: str = "Desktop suites need sub-second OOXML serialization with strict Office 16 schema compliance.",
        decision: str = "Compile Rust PyO3 wheels for Excel, Word, and PowerPoint XML codecs.",
        consequences: list[str] | None = None,
    ) -> dict[str, Any]:
        """Create a structured Architecture Decision Record (ADR) page inside the active notebook section."""
        sec = self._cur_section()
        if sec is None:
            return {}
        num = max(1, int(adr_number or 1))
        st = str(status or "Accepted").strip()
        cons_list = [str(c).strip() for c in (consequences or [
            "Zero runtime cloud dependency and 10x faster save/load.",
            "Strict Rust type checking prevents malformed OOXML regressions.",
        ]) if str(c).strip()]
        pid = f"pg_adr_{num:04d}_{len(sec.get('pages') or []) + 1}"
        full_title = f"ADR-{num:04d}: {str(title or 'Decision').strip()}"
        blocks = [
            {
                "id": f"adr_meta_{num}",
                "x": 24.0,
                "y": 24.0,
                "w": 620.0,
                "title": f"Status: {st}",
                "body": f"ADR-ID: ADR-{num:04d}\nStatus: {st}\nContext:\n{context}",
                "bg_color": "#EFF6FF",
            },
            {
                "id": f"adr_dec_{num}",
                "x": 24.0,
                "y": 180.0,
                "w": 620.0,
                "title": "Decision",
                "body": str(decision),
                "bg_color": "#ECFCCB",
            },
            {
                "id": f"adr_cons_{num}",
                "x": 24.0,
                "y": 320.0,
                "w": 620.0,
                "title": "Consequences",
                "body": "\n".join(f"- {c}" for c in cons_list),
                "bg_color": "#FEF3C7",
            },
        ]
        new_pg = {
            "id": pid,
            "title": full_title,
            "layout_kind": "adr",
            "adr_number": num,
            "adr_status": st,
            "blocks": blocks,
            "ink_strokes": [],
            "shapes": [],
            "versions": [],
            "meeting_notes": [],
        }
        sec.setdefault("pages", []).append(new_pg)
        self._page_idx = len(sec["pages"]) - 1
        self.set_dirty(True)
        self._refresh_nav()
        return {
            "page_id": pid,
            "adr_id": f"ADR-{num:04d}",
            "title": full_title,
            "status": st,
            "block_count": len(blocks),
        }

    def extract_code_blocks_and_export_snippet_library(
        self,
        dest_dir: str | Path | None = None,
    ) -> dict[str, Any]:
        """Scan all notebook pages for fenced Markdown code blocks (```lang ... ```) and optionally export snippets + index.json."""
        import json as _json

        fence_re = re.compile(r"```([A-Za-z0-9_+-]*)\r?\n(.*?)```", re.DOTALL)
        ext_map = {
            "python": "py", "py": "py", "rust": "rs", "rs": "rs", "sql": "sql",
            "js": "js", "ts": "ts", "json": "json", "xml": "xml", "bash": "sh", "sh": "sh",
        }
        snippets: list[dict[str, Any]] = []
        seq = 1
        for sec in self._nb.get("sections") or []:
            sname = str(sec.get("name") or "")
            for pg in sec.get("pages") or []:
                ptitle = str(pg.get("title") or "")
                pid = str(pg.get("id") or "")
                for blk in pg.get("blocks") or []:
                    body = str(blk.get("body") or "")
                    for m in fence_re.finditer(body):
                        lang = (m.group(1) or "txt").strip().lower() or "txt"
                        code = m.group(2).rstrip()
                        ext = ext_map.get(lang, "txt")
                        fname = f"snippet_{seq:03d}_{lang}.{ext}"
                        snippets.append({
                            "id": f"snip_{seq}",
                            "section": sname,
                            "page_id": pid,
                            "page_title": ptitle,
                            "language": lang,
                            "filename": fname,
                            "line_count": len(code.splitlines()),
                            "code": code,
                        })
                        seq += 1
        out_dir_str = ""
        manifest_path = ""
        if dest_dir is not None:
            out_p = Path(dest_dir)
            out_p.mkdir(parents=True, exist_ok=True)
            out_dir_str = str(out_p)
            for sn in snippets:
                (out_p / sn["filename"]).write_text(sn["code"], encoding="utf-8")
            mp = out_p / "snippets_index.json"
            mp.write_text(_json.dumps({"snippet_count": len(snippets), "snippets": snippets}, indent=2, ensure_ascii=False), encoding="utf-8")
            manifest_path = str(mp)
        return {
            "snippet_count": len(snippets),
            "languages": sorted({s["language"] for s in snippets}),
            "dest_dir": out_dir_str,
            "manifest_path": manifest_path,
            "snippets": snippets,
        }

    def run_notebook_fulltext_regex_search_and_replace(
        self,
        pattern: str,
        replacement: str | None = None,
        *,
        case_sensitive: bool = False,
        dry_run: bool = False,
    ) -> dict[str, Any]:
        """Run regex full-text search across every section/page/block with optional in-place replacement."""
        pat_s = str(pattern or "")
        if not pat_s:
            raise ValueError("Regex pattern cannot be empty.")
        flags = 0 if case_sensitive else re.IGNORECASE
        rx = re.compile(pat_s, flags)
        matches: list[dict[str, Any]] = []
        total_hits = 0
        total_replaced = 0
        for sec in self._nb.get("sections") or []:
            sname = str(sec.get("name") or "")
            for pg in sec.get("pages") or []:
                pid = str(pg.get("id") or "")
                ptitle = str(pg.get("title") or "")
                for blk in pg.get("blocks") or []:
                    body = str(blk.get("body") or "")
                    found = list(rx.finditer(body))
                    if not found:
                        continue
                    total_hits += len(found)
                    matches.append({
                        "section": sname,
                        "page_id": pid,
                        "page_title": ptitle,
                        "block_id": str(blk.get("id") or ""),
                        "hit_count": len(found),
                        "samples": [m.group(0) for m in found[:5]],
                    })
                    if replacement is not None and not dry_run:
                        new_body, n_sub = rx.subn(str(replacement), body)
                        if n_sub > 0:
                            blk["body"] = new_body
                            total_replaced += n_sub
        if total_replaced > 0:
            self.set_dirty(True)
            self._refresh_nav()
        return {
            "pattern": pat_s,
            "total_hits": total_hits,
            "matched_blocks": len(matches),
            "replaced_count": total_replaced,
            "dry_run": bool(dry_run),
            "matches": matches,
        }

    def generate_notebook_table_of_contents_master_page(
        self,
        *,
        title: str = "Notebook Master Table of Contents",
    ) -> dict[str, Any]:
        """Build a master TOC page indexing all sections and pages with [[wiki-link]] references and block counts."""
        sec = self._cur_section()
        if sec is None:
            return {}
        lines: list[str] = [f"# {title}", ""]
        indexed_pages = 0
        sections_list = self._nb.get("sections") or []
        for s_obj in sections_list:
            sname = str(s_obj.get("name") or "Section")
            pgs = [p for p in (s_obj.get("pages") or []) if str(p.get("layout_kind") or "") != "toc_master"]
            lines.append(f"## {sname} ({len(pgs)} pages)")
            for pg in pgs:
                pt = str(pg.get("title") or "Untitled")
                bcnt = len(pg.get("blocks") or [])
                lines.append(f"- [[{pt}]] ({bcnt} blocks)")
                indexed_pages += 1
            lines.append("")
        toc_body = "\n".join(lines).strip()
        pid = f"pg_toc_master_{len(sec.get('pages') or []) + 1}"
        new_pg = {
            "id": pid,
            "title": str(title or "Notebook Master Table of Contents").strip(),
            "layout_kind": "toc_master",
            "blocks": [
                {
                    "id": "toc_master_body",
                    "x": 24.0,
                    "y": 24.0,
                    "w": 660.0,
                    "title": "Master Index",
                    "body": toc_body,
                    "bg_color": "#F8FAFC",
                }
            ],
            "ink_strokes": [],
            "shapes": [],
            "versions": [],
            "meeting_notes": [],
        }
        sec.setdefault("pages", []).insert(0, new_pg)
        self._page_idx = 0
        self.set_dirty(True)
        self._refresh_nav()
        return {
            "page_id": pid,
            "title": new_pg["title"],
            "section_count": len(sections_list),
            "indexed_pages": indexed_pages,
            "markdown": toc_body,
        }

    # ── Round 43 OneNote 16 Parity: Cornell Study Notes, Markdown Table+Checklist Importer, Standalone Styled PDF Handout & Stale Task/Orphan Audit ──

    def create_cornell_study_notes_structured_page(
        self,
        title: str = "Cornell Study Notes",
        *,
        topic: str = "Office 16 OOXML Architecture",
        cues: list[str] | None = None,
        notes_body: str = "",
        summary_text: str = "",
    ) -> dict[str, Any]:
        """Create a 3-zone Cornell Notes page (Cues column, Detailed Notes column, Bottom Summary box)."""
        sec = self._cur_section()
        if sec is None:
            return {}
        cue_list = [str(c).strip() for c in (cues or [
            "What is XML Data Binding?",
            "How do 3D Surface Charts map Z-bands?",
            "Why track pPrChange / tblPrChange?",
        ]) if str(c).strip()]
        notes = str(notes_body or (
            "1. Word 16 binds <w:sdt> controls to customXml/item1.xml via <w:dataBinding w:xpath='...'/>.\n"
            "2. PowerPoint 16 renders <c:surface3DChart> with <c:serAx> depth axis and <c:bandFmts> elevation ranges.\n"
            "3. Property revisions record author/date metadata inside <w:pPrChange>, <w:tblPrChange>, <w:tcPrChange>, and <w:sectPrChange>."
        )).strip()
        summary = str(summary_text or (
            "Key Takeaway: Native Rust OOXML serialization guarantees lossless round-trip parity with Microsoft Office 16 COM."
        )).strip()
        pid = f"pg_cornell_{uuid.uuid4().hex[:6]}"
        blocks = [
            {
                "id": f"cn_hdr_{uuid.uuid4().hex[:5]}",
                "x": 24.0,
                "y": 18.0,
                "w": 680.0,
                "title": f"Topic: {topic}",
                "body": f"Date: {_dt.datetime.now().strftime('%Y-%m-%d')}  |  Method: Cornell Structured Study System",
                "bg_color": "#EFF6FF",
                "tag": "important",
            },
            {
                "id": f"cn_cues_{uuid.uuid4().hex[:5]}",
                "x": 24.0,
                "y": 110.0,
                "w": 220.0,
                "title": "Cues & Questions",
                "body": "\n".join(f"• {c}" for c in cue_list),
                "bg_color": "#FEF9C3",
                "tag": "question",
            },
            {
                "id": f"cn_notes_{uuid.uuid4().hex[:5]}",
                "x": 260.0,
                "y": 110.0,
                "w": 444.0,
                "title": "Detailed Notes",
                "body": notes,
                "bg_color": "#FFFFFF",
                "tag": "",
            },
            {
                "id": f"cn_sum_{uuid.uuid4().hex[:5]}",
                "x": 24.0,
                "y": 380.0,
                "w": 680.0,
                "title": "Bottom Summary",
                "body": summary,
                "bg_color": "#ECFDF5",
                "tag": "idea",
            },
        ]
        new_pg = {
            "id": pid,
            "title": str(title or "Cornell Study Notes").strip(),
            "layout_kind": "cornell",
            "blocks": blocks,
            "ink_strokes": [],
            "shapes": [],
            "versions": [],
            "meeting_notes": [],
        }
        sec.setdefault("pages", []).append(new_pg)
        self._page_idx = len(sec["pages"]) - 1
        self.set_dirty(True)
        self._refresh_nav()
        return {
            "page_id": pid,
            "title": new_pg["title"],
            "topic": str(topic),
            "block_count": len(blocks),
            "cue_count": len(cue_list),
            "summary_len": len(summary),
        }

    def convert_markdown_table_and_checklist_to_structured_page(
        self,
        markdown_text: str,
        *,
        page_title: str = "Structured Markdown Import",
    ) -> dict[str, Any]:
        """Parse inline Markdown headings, pipe tables and task checklists (- [ ] / - [x]) into a structured OneNote page."""
        sec = self._cur_section()
        if sec is None:
            return {}
        lines = str(markdown_text or "").splitlines()
        resolved_title = str(page_title or "Structured Markdown Import").strip()
        blocks: list[dict[str, Any]] = []
        cur_hdr = ""
        cur_body: list[str] = []
        cur_table: list[list[str]] = []
        cur_tag = ""
        task_done = 0
        task_open = 0
        table_count = 0
        y_pos = 28.0

        def _flush_blk() -> None:
            nonlocal cur_hdr, cur_body, cur_table, cur_tag, table_count, y_pos
            if cur_hdr or cur_body or cur_table:
                if cur_table:
                    table_count += 1
                blocks.append({
                    "id": f"mdblk_{uuid.uuid4().hex[:6]}",
                    "x": 28.0,
                    "y": y_pos,
                    "w": 620.0,
                    "title": cur_hdr or resolved_title,
                    "body": "\n".join(cur_body).strip(),
                    "tag": cur_tag,
                    "table_rows": cur_table,
                })
                y_pos += 165.0
            cur_hdr = ""
            cur_body = []
            cur_table = []
            cur_tag = ""

        for raw in lines:
            s = raw.strip()
            if not s:
                continue
            if s.startswith("# ") and not blocks and not cur_body and not cur_hdr:
                resolved_title = s[2:].strip() or resolved_title
            elif s.startswith("## "):
                _flush_blk()
                cur_hdr = s[3:].strip()
            elif s.startswith("|") and s.endswith("|"):
                cells = [c.strip() for c in s.strip("|").split("|")]
                if not all(set(c) <= {"-", ":", " "} for c in cells):
                    cur_table.append(cells)
            elif s.startswith("- [ ] "):
                task_open += 1
                if not cur_tag:
                    cur_tag = "todo"
                cur_body.append(f"[ ] {s[6:].strip()}")
            elif s.startswith("- [x] ") or s.startswith("- [X] "):
                task_done += 1
                if not cur_tag:
                    cur_tag = "todo_done"
                cur_body.append(f"[x] {s[6:].strip()}")
            else:
                cur_body.append(s)
        _flush_blk()

        pid = f"pg_md_{uuid.uuid4().hex[:6]}"
        new_pg = {
            "id": pid,
            "title": resolved_title,
            "blocks": blocks,
            "ink_strokes": [],
            "shapes": [],
            "versions": [],
            "meeting_notes": [],
        }
        sec.setdefault("pages", []).append(new_pg)
        self._page_idx = len(sec["pages"]) - 1
        self.set_dirty(True)
        self._refresh_nav()
        return {
            "page_id": pid,
            "title": resolved_title,
            "block_count": len(blocks),
            "table_count": table_count,
            "task_total": task_open + task_done,
            "task_done": task_done,
            "task_open": task_open,
        }

    def export_page_to_standalone_styled_pdf_handout(
        self,
        dest_pdf: str | Path,
        *,
        page_idx: int | None = None,
        include_metadata_header: bool = True,
    ) -> dict[str, Any]:
        """Export the active (or specified) OneNote page with blocks, tables & checklists to a styled A4 PDF handout."""
        import html as _html
        import fitz as _fitz
        from PySide6.QtCore import QMarginsF
        from PySide6.QtGui import QPageLayout, QPageSize, QTextDocument

        sec = self._cur_section()
        pages = (sec.get("pages") or []) if sec else []
        idx = self._page_idx if page_idx is None else max(0, min(len(pages) - 1, int(page_idx)))
        if not (0 <= idx < len(pages)):
            raise ValueError("No OneNote page available to export.")
        pg = pages[idx]
        ptitle = str(pg.get("title") or "Untitled Page")
        sname = str(sec.get("name") or sec.get("title") or "Notebook")
        out_p = Path(dest_pdf)
        out_p.parent.mkdir(parents=True, exist_ok=True)

        parts: list[str] = [
            "<html><head><meta charset='utf-8'/><style>"
            "body{font-family:'Segoe UI',Calibri,sans-serif;color:#0F172A;font-size:10.5pt;}"
            "h1{color:#3F6212;border-bottom:2px solid #7C3AED;padding-bottom:6px;margin-bottom:4px;}"
            ".meta{color:#475569;font-size:9pt;margin-bottom:14px;}"
            ".card{border:1px solid #CBD5E1;border-radius:6px;padding:10px 12px;margin-bottom:12px;background:#F8FAFC;}"
            ".card h3{margin:0 0 6px 0;color:#0F2B5B;font-size:11pt;}"
            "table{border-collapse:collapse;width:100%;margin-top:8px;}"
            "th,td{border:1px solid #CBD5E1;padding:5px 8px;font-size:9.5pt;text-align:left;}"
            "th{background:#ECFCCB;color:#4C1D95;}"
            "</style></head><body>"
            f"<h1>{_html.escape(ptitle)}</h1>"
        ]
        if include_metadata_header:
            parts.append(
                f"<div class='meta'>Section: {_html.escape(sname)} &bull; "
                f"Exported: {_dt.datetime.now().strftime('%Y-%m-%d %H:%M')} &bull; HMS-ENOTE Handout</div>"
            )
        blocks = pg.get("blocks") or []
        for blk in blocks:
            bt = _html.escape(str(blk.get("title") or "Note"))
            bb = _html.escape(str(blk.get("body") or "")).replace("\n", "<br/>")
            bg = str(blk.get("bg_color") or "#F8FAFC")
            tbl_html = ""
            trows = blk.get("table_rows") or []
            if trows:
                hdr_cells = "".join(f"<th>{_html.escape(str(c))}</th>" for c in trows[0])
                body_rows = "".join(
                    "<tr>" + "".join(f"<td>{_html.escape(str(c))}</td>" for c in r) + "</tr>"
                    for r in trows[1:]
                )
                tbl_html = f"<table><thead><tr>{hdr_cells}</tr></thead><tbody>{body_rows}</tbody></table>"
            parts.append(f"<div class='card' style='background:{bg};'><h3>{bt}</h3><div>{bb}</div>{tbl_html}</div>")
        parts.append("</body></html>")

        doc = QTextDocument()
        doc.setHtml("".join(parts))
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
        printer.setOutputFileName(str(out_p))
        printer.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
        printer.setPageMargins(QMarginsF(14.0, 14.0, 14.0, 14.0), QPageLayout.Unit.Millimeter)
        doc.print_(printer)

        pdf_pages = 0
        if out_p.exists():
            pd = _fitz.open(str(out_p))
            try:
                pdf_pages = len(pd)
            finally:
                pd.close()
        return {
            "path": str(out_p),
            "page_title": ptitle,
            "block_count": len(blocks),
            "pdf_pages": pdf_pages,
            "bytes": out_p.stat().st_size if out_p.exists() else 0,
        }

    def audit_notebook_stale_tasks_and_orphan_pages(self, *, min_body_chars: int = 5) -> dict[str, Any]:
        """Audit the entire notebook for open/completed tasks, orphan/sparse pages, and broken [[wiki-links]]."""
        sections = self._nb.get("sections") or []
        all_titles: set[str] = set()
        inbound_refs: set[str] = set()
        wiki_rx = re.compile(r"\[\[([^\[\]]+)\]\]")

        for sec in sections:
            for pg in sec.get("pages") or []:
                t = str(pg.get("title") or "").strip()
                if t:
                    all_titles.add(t.lower())

        open_tasks: list[dict[str, Any]] = []
        completed_tasks: list[dict[str, Any]] = []
        orphan_pages: list[dict[str, Any]] = []
        broken_links: list[dict[str, Any]] = []
        total_pages = 0

        for sec in sections:
            sname = str(sec.get("name") or sec.get("title") or "Section")
            for pg in sec.get("pages") or []:
                total_pages += 1
                ptitle = str(pg.get("title") or "Untitled").strip()
                blocks = pg.get("blocks") or []
                for blk in blocks:
                    body = str(blk.get("body") or "")
                    for m in wiki_rx.finditer(body):
                        tgt = m.group(1).strip()
                        if tgt.lower() in all_titles:
                            inbound_refs.add(tgt.lower())
                        else:
                            broken_links.append({"section": sname, "page_title": ptitle, "target": tgt})
                    for ln in body.splitlines():
                        ls = ln.strip()
                        if ls.startswith("[ ] ") or ls.startswith("- [ ] "):
                            open_tasks.append({"section": sname, "page_title": ptitle, "task": ls})
                        elif ls.startswith("[x] ") or ls.startswith("[X] ") or ls.startswith("- [x] ") or ls.startswith("- [X] "):
                            completed_tasks.append({"section": sname, "page_title": ptitle, "task": ls})

        for sec in sections:
            sname = str(sec.get("name") or sec.get("title") or "Section")
            for pg in sec.get("pages") or []:
                ptitle = str(pg.get("title") or "Untitled").strip()
                total_chars = sum(len(str(b.get("body") or "").strip()) for b in (pg.get("blocks") or []))
                if total_chars < max(1, int(min_body_chars)) and ptitle.lower() not in inbound_refs:
                    orphan_pages.append({"section": sname, "page_id": str(pg.get("id") or ""), "page_title": ptitle, "body_chars": total_chars})

        penalties = len(broken_links) * 15 + len(orphan_pages) * 10
        health_score = max(0, min(100, 100 - penalties))
        return {
            "section_count": len(sections),
            "page_count": total_pages,
            "open_task_count": len(open_tasks),
            "completed_task_count": len(completed_tasks),
            "open_tasks": open_tasks,
            "completed_tasks": completed_tasks,
            "orphan_page_count": len(orphan_pages),
            "orphan_pages": orphan_pages,
            "broken_wiki_link_count": len(broken_links),
            "broken_wiki_links": broken_links,
            "health_score": health_score,
        }

    # ── Round 44 OneNote Knowledge Workspace Parity (Kanban Board, Master Action Tracker, Static Wiki, Tag Taxonomy) ──

    def create_kanban_sprint_board_structured_page(
        self,
        sprint_name: str = "Sprint 44 — OOXML Parity",
        *,
        columns: dict[str, list[dict[str, Any]]] | None = None,
    ) -> dict[str, Any]:
        """Create a 4-column structured Kanban Sprint Board page with story-point rollup and priority cards."""
        sec = self._cur_section()
        if sec is None:
            return {}
        board_cols = columns if columns else {
            "To Do": [
                {"title": "Export CMYK Plates", "owner": "An", "points": 3, "priority": "High", "tag": "todo"},
                {"title": "Verify DirectWrite DPI", "owner": "Binh", "points": 2, "priority": "Medium", "tag": "todo"},
            ],
            "In Progress": [
                {"title": "Word 16 SDT Locks & Glossary", "owner": "Minh", "points": 5, "priority": "High", "tag": "important"},
            ],
            "Review": [
                {"title": "PPT Glued Connectors & WAV", "owner": "Linh", "points": 5, "priority": "High", "tag": "question"},
            ],
            "Done": [
                {"title": "Excel 16 Bubble & UpDownBars", "owner": "Minh", "points": 8, "priority": "High", "tag": "todo_done"},
            ],
        }
        col_colors = {
            "To Do": "#F1F5F9",
            "In Progress": "#EFF6FF",
            "Review": "#FFFBEB",
            "Done": "#ECFDF5",
        }

        blocks: list[dict[str, Any]] = []
        col_summary: dict[str, dict[str, int]] = {}
        total_cards = 0
        total_points = 0
        done_points = 0
        col_w = 240.0
        col_gap = 20.0

        for cidx, (cname, cards) in enumerate(board_cols.items()):
            cx = 24.0 + cidx * (col_w + col_gap)
            pts_col = 0
            bg = col_colors.get(cname, "#F8FAFC")
            blocks.append({
                "id": f"kb_hdr_{cidx}_{uuid.uuid4().hex[:5]}",
                "x": cx,
                "y": 24.0,
                "w": col_w,
                "title": f"{cname.upper()} ({len(cards)})",
                "body": f"Kanban Lane: {cname}",
                "bg_color": bg,
                "tag": "kanban_lane",
            })
            for ridx, card in enumerate(cards):
                ctitle = str(card.get("title") or f"Task {ridx + 1}")
                owner = str(card.get("owner") or "Unassigned")
                pts = max(0, int(card.get("points") or 1))
                prio = str(card.get("priority") or "Medium")
                ctag = str(card.get("tag") or ("todo_done" if cname.lower() == "done" else "todo"))
                chk = "[x]" if cname.lower() == "done" else "[ ]"
                pts_col += pts
                total_cards += 1
                total_points += pts
                if cname.lower() == "done":
                    done_points += pts
                blocks.append({
                    "id": f"kb_card_{cidx}_{ridx}_{uuid.uuid4().hex[:5]}",
                    "x": cx,
                    "y": 108.0 + ridx * 130.0,
                    "w": col_w,
                    "title": ctitle,
                    "body": f"{chk} {ctitle}\nOwner: {owner}  |  {pts} pts  |  Priority: {prio}  #{prio.lower()} #sprint",
                    "bg_color": bg,
                    "tag": ctag,
                })
            col_summary[cname] = {"cards": len(cards), "points": pts_col}

        # Summary telemetry block
        summary_rows = [["Column", "Cards", "Story Points"]]
        for cname, st in col_summary.items():
            summary_rows.append([cname, str(st["cards"]), str(st["points"])])
        velocity_pct = round(100.0 * done_points / max(1, total_points), 1)
        blocks.append({
            "id": f"kb_sum_{uuid.uuid4().hex[:5]}",
            "x": 24.0,
            "y": 420.0,
            "w": 680.0,
            "title": f"Sprint Velocity — {sprint_name}",
            "body": f"Total Cards: {total_cards} | Total Points: {total_points} | Completed: {done_points} ({velocity_pct}%)",
            "bg_color": "#FAF5FF",
            "tag": "summary",
            "table_rows": summary_rows,
        })

        pid = f"pg_kanban_{uuid.uuid4().hex[:6]}"
        new_pg = {
            "id": pid,
            "title": str(sprint_name),
            "blocks": blocks,
            "ink_strokes": [],
            "shapes": [],
            "versions": [],
            "meeting_notes": [],
        }
        sec.setdefault("pages", []).append(new_pg)
        self._page_idx = len(sec["pages"]) - 1
        self.set_dirty(True)
        self._refresh_nav()
        return {
            "page_id": pid,
            "sprint_name": str(sprint_name),
            "column_count": len(board_cols),
            "total_cards": total_cards,
            "total_points": total_points,
            "done_points": done_points,
            "completion_pct": velocity_pct,
            "columns": col_summary,
        }

    def extract_all_notebook_action_items_to_master_tracker_page(
        self,
        *,
        page_title: str = "Master Action Item Tracker",
    ) -> dict[str, Any]:
        """Scan every section/page for checkbox/TODO/ACTION items and build a Master Action Item Tracker page with [[backlinks]]."""
        sec_cur = self._cur_section()
        if sec_cur is None:
            return {}
        sections = self._nb.get("sections") or []
        open_items: list[dict[str, Any]] = []
        done_items: list[dict[str, Any]] = []

        for sec in sections:
            sname = str(sec.get("name") or sec.get("title") or "Section")
            for pg in sec.get("pages") or []:
                ptitle = str(pg.get("title") or "Untitled").strip()
                if ptitle == page_title:
                    continue
                for blk in pg.get("blocks") or []:
                    body = str(blk.get("body") or "")
                    for raw_ln in body.splitlines():
                        ls = raw_ln.strip()
                        if not ls:
                            continue
                        low = ls.lower()
                        if ls.startswith("[ ] ") or ls.startswith("- [ ] "):
                            txt = ls.split("] ", 1)[1].strip()
                            open_items.append({"section": sname, "page": ptitle, "status": "Open", "item": txt})
                        elif ls.startswith("[x] ") or ls.startswith("[X] ") or ls.startswith("- [x] ") or ls.startswith("- [X] "):
                            txt = ls.split("] ", 1)[1].strip()
                            done_items.append({"section": sname, "page": ptitle, "status": "Done", "item": txt})
                        elif low.startswith("todo:") or low.startswith("action:"):
                            txt = ls.split(":", 1)[1].strip()
                            open_items.append({"section": sname, "page": ptitle, "status": "Open", "item": txt})

        table_rows = [["Status", "Section", "Source Page", "Action Item"]]
        body_lines: list[str] = []
        for it in open_items:
            table_rows.append(["Open", it["section"], f"[[{it['page']}]]", it["item"]])
            body_lines.append(f"[ ] {it['item']} — from [[{it['page']}]] ({it['section']})")
        for it in done_items:
            table_rows.append(["Done", it["section"], f"[[{it['page']}]]", it["item"]])
            body_lines.append(f"[x] {it['item']} — from [[{it['page']}]] ({it['section']})")

        pid = f"pg_tracker_{uuid.uuid4().hex[:6]}"
        tracker_pg = {
            "id": pid,
            "title": str(page_title),
            "blocks": [
                {
                    "id": f"trk_blk_{uuid.uuid4().hex[:6]}",
                    "x": 28.0,
                    "y": 28.0,
                    "w": 720.0,
                    "title": f"{page_title} ({len(open_items)} Open / {len(done_items)} Done)",
                    "body": "\n".join(body_lines) or "No action items found.",
                    "bg_color": "#F8FAFC",
                    "tag": "action_tracker",
                    "table_rows": table_rows,
                }
            ],
            "ink_strokes": [],
            "shapes": [],
            "versions": [],
            "meeting_notes": [],
        }
        sec_cur.setdefault("pages", []).append(tracker_pg)
        self._page_idx = len(sec_cur["pages"]) - 1
        self.set_dirty(True)
        self._refresh_nav()
        return {
            "page_id": pid,
            "page_title": str(page_title),
            "open_count": len(open_items),
            "done_count": len(done_items),
            "total_items": len(open_items) + len(done_items),
            "open_items": open_items,
            "done_items": done_items,
        }

    def export_notebook_section_to_static_wiki_html_site(
        self,
        dest_dir: str | Path,
        *,
        section_idx: int | None = None,
    ) -> dict[str, Any]:
        """Export all pages in a section to a multi-page static HTML5 wiki with sidebar navigation, search filter, and [[wiki-links]]."""
        import html as _html

        sections = self._nb.get("sections") or []
        if not sections:
            raise ValueError("Notebook has no sections.")
        sidx = self._sec_idx if section_idx is None else max(0, min(len(sections) - 1, int(section_idx)))
        sec = sections[sidx]
        sname = str(sec.get("name") or sec.get("title") or "Section")
        pages = sec.get("pages") or []
        out_dir = Path(dest_dir)
        out_dir.mkdir(parents=True, exist_ok=True)

        title_to_file: dict[str, str] = {}
        page_entries: list[tuple[dict[str, Any], str, str]] = []
        for idx, pg in enumerate(pages):
            ptitle = str(pg.get("title") or f"Page {idx + 1}").strip()
            slug = re.sub(r"[^A-Za-z0-9_-]+", "_", ptitle).strip("_")[:48] or f"page_{idx + 1}"
            fname = f"{idx + 1:02d}_{slug}.html"
            title_to_file[ptitle.lower()] = fname
            page_entries.append((pg, ptitle, fname))

        wiki_rx = re.compile(r"\[\[([^\[\]]+)\]\]")

        def _render_body(text: str) -> str:
            esc = _html.escape(str(text or ""))
            def _sub_link(m: re.Match[str]) -> str:
                tgt = m.group(1).strip()
                href = title_to_file.get(tgt.lower())
                if href:
                    return f"<a class='wikilink' href='{href}'>{tgt}</a>"
                return f"<span class='wikilink-missing'>{tgt}</span>"
            esc = wiki_rx.sub(_sub_link, esc)
            return esc.replace("\n", "<br/>")

        css = (
            "body{margin:0;font-family:'Segoe UI',system-ui,sans-serif;display:flex;min-height:100vh;background:#F8FAFC;color:#0F172A;}"
            "nav{width:250px;background:#1E1B4B;color:#E2E8F0;padding:18px;box-sizing:border-box;flex-shrink:0;}"
            "nav h2{margin:0 0 12px 0;font-size:15px;color:#C4B5FD;}"
            "nav input{width:100%;padding:7px 9px;border-radius:6px;border:none;margin-bottom:12px;box-sizing:border-box;}"
            "nav a{display:block;padding:7px 10px;border-radius:6px;color:#E2E8F0;text-decoration:none;font-size:13px;margin-bottom:3px;}"
            "nav a:hover,nav a.active{background:#4338CA;color:#FFFFFF;}"
            "main{flex:1;padding:28px 36px;max-width:960px;}"
            ".card{background:#FFFFFF;border:1px solid #CBD5E1;border-radius:8px;padding:14px 16px;margin-bottom:14px;}"
            ".card h3{margin:0 0 6px 0;color:#0F2B5B;}"
            "a.wikilink{color:#4F46E5;font-weight:600;}"
            "table{border-collapse:collapse;width:100%;margin-top:8px;}th,td{border:1px solid #CBD5E1;padding:6px 8px;font-size:13px;}"
            "th{background:#ECFCCB;color:#4C1D95;text-align:left;}"
        )
        js = (
            "<script>function filterNav(q){q=q.toLowerCase();document.querySelectorAll('nav a.pitem').forEach(a=>{"
            "a.style.display=a.textContent.toLowerCase().includes(q)?'block':'none';});}</script>"
        )

        exported_files: list[str] = []
        for pg, ptitle, fname in page_entries:
            nav_links = [f"<a href='index.html'>Home / Index</a>"]
            for _, nt, nf in page_entries:
                cls = "pitem active" if nf == fname else "pitem"
                nav_links.append(f"<a class='{cls}' href='{nf}'>{_html.escape(nt)}</a>")
            cards_html: list[str] = []
            for blk in pg.get("blocks") or []:
                bt = _html.escape(str(blk.get("title") or "Note"))
                bb = _render_body(str(blk.get("body") or ""))
                tbl_html = ""
                trows = blk.get("table_rows") or []
                if trows:
                    hdr = "".join(f"<th>{_html.escape(str(c))}</th>" for c in trows[0])
                    rows_h = "".join(
                        "<tr>" + "".join(f"<td>{_render_body(str(c))}</td>" for c in r) + "</tr>"
                        for r in trows[1:]
                    )
                    tbl_html = f"<table><thead><tr>{hdr}</tr></thead><tbody>{rows_h}</tbody></table>"
                cards_html.append(f"<div class='card'><h3>{bt}</h3><div>{bb}</div>{tbl_html}</div>")
            doc_html = (
                f"<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'/><title>{_html.escape(ptitle)} — {_html.escape(sname)}</title>"
                f"<style>{css}</style></head><body>"
                f"<nav><h2>{_html.escape(sname)}</h2><input placeholder='Filter pages...' oninput='filterNav(this.value)'/>{''.join(nav_links)}</nav>"
                f"<main><h1>{_html.escape(ptitle)}</h1>{''.join(cards_html)}</main>{js}</body></html>"
            )
            fp = out_dir / fname
            fp.write_text(doc_html, encoding="utf-8")
            exported_files.append(str(fp))

        idx_links = "".join(
            f"<li><a class='wikilink' href='{nf}'>{_html.escape(nt)}</a> ({len(pg.get('blocks') or [])} blocks)</li>"
            for pg, nt, nf in page_entries
        )
        nav_all = "".join(f"<a class='pitem' href='{nf}'>{_html.escape(nt)}</a>" for _, nt, nf in page_entries)
        index_html = (
            f"<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'/><title>{_html.escape(sname)} — HMS-ENOTE Wiki</title>"
            f"<style>{css}</style></head><body>"
            f"<nav><h2>{_html.escape(sname)}</h2><input placeholder='Filter pages...' oninput='filterNav(this.value)'/>"
            f"<a class='active' href='index.html'>Home / Index</a>{nav_all}</nav>"
            f"<main><h1>{_html.escape(sname)} — Knowledge Wiki</h1>"
            f"<div class='card'><h3>Pages ({len(page_entries)})</h3><ul>{idx_links}</ul></div></main>{js}</body></html>"
        )
        index_p = out_dir / "index.html"
        index_p.write_text(index_html, encoding="utf-8")
        return {
            "dest_dir": str(out_dir),
            "section_name": sname,
            "index_path": str(index_p),
            "page_count": len(page_entries),
            "exported_files": exported_files,
        }

    def compute_notebook_tag_taxonomy_and_word_frequency_stats(
        self,
        *,
        top_n: int = 15,
    ) -> dict[str, Any]:
        """Compute tag taxonomy counts, tag co-occurrences, reading time, and top word frequency statistics across the notebook."""
        sections = self._nb.get("sections") or []
        stop_words = {
            "the", "and", "for", "with", "that", "this", "from", "are", "was", "were",
            "have", "has", "had", "not", "but", "all", "can", "will", "into", "your", "our",
        }
        tag_counts: dict[str, int] = {}
        cooccur: dict[str, int] = {}
        word_counts: dict[str, int] = {}
        total_words = 0
        total_pages = 0
        total_blocks = 0
        hashtag_rx = re.compile(r"#([A-Za-z][A-Za-z0-9_-]{1,30})")
        word_rx = re.compile(r"[A-Za-z0-9_]{3,}")

        for sec in sections:
            for pg in sec.get("pages") or []:
                total_pages += 1
                page_tags: set[str] = set()
                for blk in pg.get("blocks") or []:
                    total_blocks += 1
                    btag = str(blk.get("tag") or "").strip().lower()
                    if btag:
                        tag_counts[btag] = tag_counts.get(btag, 0) + 1
                        page_tags.add(btag)
                    text = f"{blk.get('title') or ''} {blk.get('body') or ''}"
                    for ht in hashtag_rx.findall(text):
                        ht_l = ht.lower()
                        tag_counts[ht_l] = tag_counts.get(ht_l, 0) + 1
                        page_tags.add(ht_l)
                    for tok in word_rx.findall(text.lower()):
                        total_words += 1
                        if tok not in stop_words and not tok.isdigit():
                            word_counts[tok] = word_counts.get(tok, 0) + 1
                sorted_pt = sorted(page_tags)
                for i in range(len(sorted_pt)):
                    for j in range(i + 1, len(sorted_pt)):
                        pair = f"{sorted_pt[i]}+{sorted_pt[j]}"
                        cooccur[pair] = cooccur.get(pair, 0) + 1

        k = max(1, min(50, int(top_n or 15)))
        top_words = [
            {"word": w, "count": c}
            for w, c in sorted(word_counts.items(), key=lambda kv: (-kv[1], kv[0]))[:k]
        ]
        taxonomy = [
            {"tag": t, "count": c}
            for t, c in sorted(tag_counts.items(), key=lambda kv: (-kv[1], kv[0]))
        ]
        return {
            "section_count": len(sections),
            "page_count": total_pages,
            "block_count": total_blocks,
            "total_words": total_words,
            "unique_words": len(word_counts),
            "estimated_reading_minutes": round(total_words / 200.0, 2),
            "unique_tag_count": len(tag_counts),
            "tag_taxonomy": taxonomy,
            "tag_cooccurrences": cooccur,
            "top_words": top_words,
        }

    # ── Round 45 OneNote Knowledge, Minutes, Diff & Obsidian Vault Parity Methods ──

    def create_meeting_minutes_agenda_and_decisions_page(
        self,
        *,
        meeting_title: str = "Architecture Sync — Round 45",
        meeting_date: str = "2026-12-06",
        attendees: list[str] | None = None,
        agenda_items: list[str] | None = None,
        decisions: list[str] | None = None,
        action_items: list[dict[str, str]] | None = None,
    ) -> dict[str, Any]:
        """Create a structured meeting minutes page with attendees, agenda, decisions, and action items."""
        sec = self._cur_section()
        if sec is None:
            return {}
        att_list = [str(a).strip() for a in (attendees or ["Minh Tran", "Lan Pham", "HMS Core Bot"]) if str(a).strip()]
        ag_list = [str(a).strip() for a in (agenda_items or ["Review OOXML parity gaps", "Approve release gate", "Plan Q1 roadmap"]) if str(a).strip()]
        dec_list = [str(d).strip() for d in (decisions or ["Lock Excel/Word/PPT 16 schemas via live COM", "Ship Round 45 installers"]) if str(d).strip()]
        act_list = list(
            action_items
            or [
                {"owner": "Minh Tran", "task": "Verify live COM artifacts", "due": "2026-12-08"},
                {"owner": "Lan Pham", "task": "Publish Obsidian markdown vault", "due": "2026-12-10"},
            ]
        )

        blocks: list[dict[str, Any]] = [
            {
                "id": f"mm_meta_{uuid.uuid4().hex[:6]}",
                "x": 28.0,
                "y": 24.0,
                "w": 640.0,
                "title": f"Meeting Header — {meeting_date}",
                "body": f"Date: {meeting_date}\nAttendees: {', '.join(att_list)}\nTags: #meeting #minutes #r45",
                "tag": "important",
            },
            {
                "id": f"mm_ag_{uuid.uuid4().hex[:6]}",
                "x": 28.0,
                "y": 148.0,
                "w": 640.0,
                "title": "Agenda",
                "body": "\n".join(f"{i + 1}. {item}" for i, item in enumerate(ag_list)),
                "tag": "agenda",
            },
            {
                "id": f"mm_dec_{uuid.uuid4().hex[:6]}",
                "x": 28.0,
                "y": 284.0,
                "w": 640.0,
                "title": "Key Decisions",
                "body": "\n".join(f"- [DECISION] {d}" for d in dec_list),
                "tag": "decision",
            },
            {
                "id": f"mm_act_{uuid.uuid4().hex[:6]}",
                "x": 28.0,
                "y": 416.0,
                "w": 640.0,
                "title": "Action Items",
                "body": "\n".join(
                    f"[ ] {a.get('task', '')} — Owner: {a.get('owner', 'TBD')} (Due: {a.get('due', 'TBD')})"
                    for a in act_list
                ),
                "tag": "todo",
            },
        ]
        page_id = f"pg_mm_{uuid.uuid4().hex[:6]}"
        page_obj: dict[str, Any] = {
            "id": page_id,
            "title": str(meeting_title).strip() or "Meeting Minutes",
            "created_at": f"{meeting_date}T09:00:00Z",
            "updated_at": f"{meeting_date}T09:00:00Z",
            "blocks": blocks,
            "ink": [],
        }
        pages = sec.setdefault("pages", [])
        pages.append(page_obj)
        self._page_idx = len(pages) - 1
        self.set_dirty(True)
        self._refresh_nav()
        return {
            "page_id": page_id,
            "title": page_obj["title"],
            "attendee_count": len(att_list),
            "agenda_count": len(ag_list),
            "decision_count": len(dec_list),
            "action_item_count": len(act_list),
            "block_count": len(blocks),
        }

    def compare_two_notebook_pages_and_highlight_diff(
        self,
        page_a_ref: str,
        page_b_ref: str,
    ) -> dict[str, Any]:
        """Compare two notebook pages by id or title and compute unified diff, added/removed lines, and similarity."""
        import difflib as _difflib

        def _find_page(ref: str) -> dict[str, Any] | None:
            r_clean = str(ref or "").strip().lower()
            for sec in self._nb.get("sections") or []:
                for pg in sec.get("pages") or []:
                    if str(pg.get("id") or "").strip().lower() == r_clean or str(pg.get("title") or "").strip().lower() == r_clean:
                        return pg
            return None

        pa = _find_page(page_a_ref)
        pb = _find_page(page_b_ref)
        if pa is None or pb is None:
            raise KeyError(f"Page not found for diff: {page_a_ref!r} vs {page_b_ref!r}")

        def _page_lines(pg: dict[str, Any]) -> list[str]:
            lines: list[str] = []
            for blk in pg.get("blocks") or []:
                t = str(blk.get("title") or "").strip()
                if t:
                    lines.append(f"## {t}")
                for ln in str(blk.get("body") or "").splitlines():
                    lines.append(ln)
            return lines

        la = _page_lines(pa)
        lb = _page_lines(pb)
        diff_lines = list(
            _difflib.unified_diff(
                la,
                lb,
                fromfile=str(pa.get("title") or "Page A"),
                tofile=str(pb.get("title") or "Page B"),
                lineterm="",
            )
        )
        added = [ln[1:] for ln in diff_lines if ln.startswith("+") and not ln.startswith("+++")]
        removed = [ln[1:] for ln in diff_lines if ln.startswith("-") and not ln.startswith("---")]
        ratio = round(_difflib.SequenceMatcher(None, la, lb).ratio(), 4)
        return {
            "page_a_title": str(pa.get("title") or ""),
            "page_b_title": str(pb.get("title") or ""),
            "similarity_ratio": ratio,
            "added_count": len(added),
            "removed_count": len(removed),
            "added_lines": added,
            "removed_lines": removed,
            "unified_diff": "\n".join(diff_lines),
        }

    def build_notebook_backlink_knowledge_graph_json(
        self,
        *,
        dest_json: str | Path | None = None,
    ) -> dict[str, Any]:
        """Build a directed [[WikiLink]] backlink knowledge graph across all notebook sections and pages."""
        import json as _json

        wiki_rx = re.compile(r"\[\[([^\[\]|]+)(?:\|[^\[\]]+)?\]\]")
        title_to_id: dict[str, str] = {}
        nodes: dict[str, dict[str, Any]] = {}
        for sec in self._nb.get("sections") or []:
            sname = str(sec.get("name") or "Section")
            for pg in sec.get("pages") or []:
                pid = str(pg.get("id") or uuid.uuid4().hex[:6])
                ptitle = str(pg.get("title") or "Untitled").strip()
                title_to_id[ptitle.lower()] = pid
                nodes[pid] = {
                    "id": pid,
                    "title": ptitle,
                    "section": sname,
                    "in_degree": 0,
                    "out_degree": 0,
                    "backlinks": [],
                }

        edges: list[dict[str, Any]] = []
        for sec in self._nb.get("sections") or []:
            for pg in sec.get("pages") or []:
                src_id = str(pg.get("id") or "")
                src_title = str(pg.get("title") or "Untitled").strip()
                blob = "\n".join(
                    f"{blk.get('title') or ''} {blk.get('body') or ''}" for blk in (pg.get("blocks") or [])
                )
                seen_targets: set[str] = set()
                for raw_tgt in wiki_rx.findall(blob):
                    tgt_title = raw_tgt.strip()
                    if not tgt_title or tgt_title.lower() in seen_targets:
                        continue
                    seen_targets.add(tgt_title.lower())
                    tgt_id = title_to_id.get(tgt_title.lower(), "")
                    resolved = bool(tgt_id)
                    edges.append({
                        "source_id": src_id,
                        "source_title": src_title,
                        "target_title": tgt_title,
                        "target_id": tgt_id,
                        "resolved": resolved,
                    })
                    if src_id in nodes:
                        nodes[src_id]["out_degree"] += 1
                    if resolved and tgt_id in nodes:
                        nodes[tgt_id]["in_degree"] += 1
                        nodes[tgt_id]["backlinks"].append(src_title)

        node_list = list(nodes.values())
        orphans = [n["title"] for n in node_list if n["in_degree"] == 0 and n["out_degree"] == 0]
        payload: dict[str, Any] = {
            "node_count": len(node_list),
            "edge_count": len(edges),
            "resolved_edge_count": sum(1 for e in edges if e["resolved"]),
            "orphan_pages": orphans,
            "nodes": node_list,
            "edges": edges,
            "json_path": "",
        }
        if dest_json is not None:
            jp = Path(dest_json)
            jp.parent.mkdir(parents=True, exist_ok=True)
            jp.write_text(_json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
            payload["json_path"] = str(jp)
        return payload

    def export_notebook_full_markdown_vault_obsidian_bundle(
        self,
        dest_dir: str | Path,
    ) -> dict[str, Any]:
        """Export the full notebook as an Obsidian-compatible Markdown vault with YAML frontmatter and section folders."""
        out_root = Path(dest_dir)
        out_root.mkdir(parents=True, exist_ok=True)

        def _slug(name: str, fallback: str) -> str:
            cleaned = re.sub(r'[<>:"/\\|?*]+', "_", str(name or "").strip()).strip(". ")
            return cleaned or fallback

        exported_files: list[str] = []
        index_lines = [
            "---",
            f"title: \"{str(self._nb.get('title') or 'HMS-ENOTE Vault')}\"",
            "generator: HMS-ENOTE",
            "---",
            "",
            f"# {str(self._nb.get('title') or 'HMS-ENOTE Knowledge Vault')}",
            "",
        ]
        section_count = 0
        for sidx, sec in enumerate(self._nb.get("sections") or []):
            section_count += 1
            sname = str(sec.get("name") or f"Section_{sidx + 1}").strip()
            sdir = out_root / _slug(sname, f"Section_{sidx + 1}")
            sdir.mkdir(parents=True, exist_ok=True)
            index_lines.append(f"## {sname}")
            for pidx, pg in enumerate(sec.get("pages") or []):
                ptitle = str(pg.get("title") or f"Page_{pidx + 1}").strip()
                pfile = sdir / f"{_slug(ptitle, f'Page_{pidx + 1}')}.md"
                tags = sorted({str(b.get("tag") or "").strip() for b in (pg.get("blocks") or []) if str(b.get("tag") or "").strip()})
                md_lines = [
                    "---",
                    f"title: \"{ptitle.replace(chr(34), '')}\"",
                    f"section: \"{sname.replace(chr(34), '')}\"",
                    f"tags: [{', '.join(tags)}]",
                    f"updated: \"{str(pg.get('updated_at') or '')}\"",
                    "---",
                    "",
                    f"# {ptitle}",
                    "",
                ]
                for blk in pg.get("blocks") or []:
                    bt = str(blk.get("title") or "").strip()
                    bb = str(blk.get("body") or "").strip()
                    if bt:
                        md_lines.append(f"## {bt}")
                    if bb:
                        md_lines.append(bb)
                    md_lines.append("")
                pfile.write_text("\n".join(md_lines), encoding="utf-8")
                rel = pfile.relative_to(out_root).as_posix()
                exported_files.append(rel)
                index_lines.append(f"- [[{ptitle}]] (`{rel}`)")
            index_lines.append("")

        readme_p = out_root / "README.md"
        readme_p.write_text("\n".join(index_lines), encoding="utf-8")
        return {
            "vault_dir": str(out_root),
            "readme_path": str(readme_p),
            "section_count": section_count,
            "markdown_file_count": len(exported_files),
            "exported_files": exported_files,
        }
