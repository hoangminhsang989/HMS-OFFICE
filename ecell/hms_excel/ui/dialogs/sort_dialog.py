"""Office16-styled multi-level Custom Sort dialog."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QPushButton,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge, col_to_letters
from hms_excel.ui.localize import OWN_TEXT, say
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    EXCEL_GREEN,
    EXCEL_GREEN_DARK,
    GRID_BG_COLOR,
    GRID_LINE_COLOR,
    HEADER_BG_COLOR,
    UI_FONT_FAMILY,
    UI_FONT_PT,
)


class SortDialog(QDialog):
    """Multi-column Excel Sort dialog supporting Sort On, Order, Add/Delete/Move, Header & Case."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge

        r0, c0, r1, c1 = self._bridge.effective_data_range()
        self._range = (r0, c0, r1, c1)
        self._col_labels: list[tuple[int, str]] = []
        width = max(1, c1 - c0 + 1)
        for off in range(width):
            hdr = self._bridge.get_cell_display(r0, c0 + off).strip()
            col_ltr = col_to_letters(c0 + off)
            self._col_labels.append((off, say(f"Column {col_ltr} ({hdr})" if hdr else f"Column {col_ltr}")))

        self.setWindowTitle("Sort")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(500, 340)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QPushButton {{ padding: 4px 10px; border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; background: {HEADER_BG_COLOR}; }}"
            f"QPushButton#primaryBtn {{ background: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QTableWidget {{ border: 1px solid {GRID_LINE_COLOR}; gridline-color: {GRID_LINE_COLOR}; background: #FFFFFF; }}"
        )

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(8)

        toolbar = QHBoxLayout()
        add_btn = QPushButton("Add Level", self)
        add_btn.clicked.connect(lambda: self._add_level())
        del_btn = QPushButton("Delete Level", self)
        del_btn.clicked.connect(self._delete_level)
        up_btn = QPushButton("Move Up", self)
        up_btn.clicked.connect(lambda: self._move_level(-1))
        down_btn = QPushButton("Move Down", self)
        down_btn.clicked.connect(lambda: self._move_level(1))
        self.has_header_chk = QCheckBox("My data has headers", self)
        self.has_header_chk.setChecked(True)
        self.has_header_chk.toggled.connect(self._refresh_all_color_combos)
        self.case_chk = QCheckBox("Case sensitive", self)
        toolbar.addWidget(add_btn)
        toolbar.addWidget(del_btn)
        toolbar.addWidget(up_btn)
        toolbar.addWidget(down_btn)
        toolbar.addStretch(1)
        toolbar.addWidget(self.has_header_chk)
        toolbar.addWidget(self.case_chk)
        layout.addLayout(toolbar)

        self.table = QTableWidget(0, 4, self)
        self.table.setHorizontalHeaderLabels(["Column", "Sort On", "Order", "Sort Color"])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        layout.addWidget(self.table, 1)

        self.error_lbl = QLabel("", self)
        self.error_lbl.setStyleSheet("color: #C42B1C; font-size: 8.5pt;")
        self.error_lbl.hide()
        layout.addWidget(self.error_lbl)

        btns = QHBoxLayout()
        btns.addStretch(1)
        ok_btn = QPushButton("OK", self)
        ok_btn.setObjectName("primaryBtn")
        ok_btn.clicked.connect(self.accept)
        cancel_btn = QPushButton("Cancel", self)
        cancel_btn.clicked.connect(self.reject)
        btns.addWidget(ok_btn)
        btns.addWidget(cancel_btn)
        layout.addLayout(btns)

        self._add_level(col_offset=0, sort_on="value", order="ascending")

    @staticmethod
    def _parse_rgb_val(raw: Any) -> int | None:
        if raw is None or isinstance(raw, bool):
            return None
        if isinstance(raw, int):
            return raw & 0xFFFFFF
        txt = str(raw).strip().lstrip("#")
        if not txt:
            return None
        return int(txt, 16) & 0xFFFFFF

    def _detect_column_colors(self, col_offset: int, sort_on: str) -> list[int]:
        if sort_on not in ("cell_color", "font_color"):
            return []
        r0, c0, r1, _ = self._range
        scan_r0 = r0 + 1 if self.has_header_chk.isChecked() and r1 > r0 else r0
        abs_col = c0 + col_offset
        seen: list[int] = []
        seen_set: set[int] = set()
        for r, _, _disp, _num, _sid, _crgb, _kind in self._bridge.iter_styled_cells(
            scan_r0, abs_col, r1, abs_col
        ):
            st = self._bridge.get_cell_style(r, abs_col)
            rgb: int | None = None
            if sort_on == "cell_color":
                fill = st.get("fill", {})
                if fill.get("pattern", "none") != "none" and fill.get("fg_rgb") is not None:
                    rgb = int(fill["fg_rgb"]) & 0xFFFFFF
            else:
                c_rgb = st.get("font", {}).get("color_rgb")
                if c_rgb is not None:
                    rgb = int(c_rgb) & 0xFFFFFF
            if rgb is not None and rgb not in seen_set:
                seen_set.add(rgb)
                seen.append(rgb)
        return seen

    def _populate_color_combo(
        self,
        col_cb: QComboBox,
        on_cb: QComboBox,
        clr_cb: QComboBox,
        *,
        preferred_rgb: Any = None,
    ) -> None:
        sort_on = str(on_cb.currentData() or "value")
        is_color = sort_on in ("cell_color", "font_color")
        clr_cb.blockSignals(True)
        try:
            clr_cb.clear()
            if not is_color:
                clr_cb.addItem("(None)", None)
                clr_cb.setEnabled(False)
                clr_cb.setVisible(False)
                return
            clr_cb.setVisible(True)
            clr_cb.setEnabled(True)
            col_off = int(col_cb.currentData() or 0)
            colors = self._detect_column_colors(col_off, sort_on)
            pref = self._parse_rgb_val(preferred_rgb)
            if pref is not None and pref not in colors:
                colors.append(pref)
            for rgb in colors:
                clr_cb.addItem(f"#{rgb:06X}", rgb)
            clr_cb.addItem("No Fill" if sort_on == "cell_color" else "Automatic Font", None)
            if pref is not None:
                idx = clr_cb.findData(pref)
                if idx >= 0:
                    clr_cb.setCurrentIndex(idx)
            elif colors:
                clr_cb.setCurrentIndex(0)
        finally:
            clr_cb.blockSignals(False)
            self._sync_color_column_visibility()

    def _sync_color_column_visibility(self) -> None:
        any_color = False
        for r in range(self.table.rowCount()):
            on_w = self.table.cellWidget(r, 1)
            if isinstance(on_w, QComboBox) and on_w.currentData() in ("cell_color", "font_color"):
                any_color = True
                break
        self.table.setColumnHidden(3, not any_color)

    def _refresh_all_color_combos(self) -> None:
        for row in range(self.table.rowCount()):
            col_cb = self.table.cellWidget(row, 0)
            on_cb = self.table.cellWidget(row, 1)
            clr_cb = self.table.cellWidget(row, 3)
            if isinstance(col_cb, QComboBox) and isinstance(on_cb, QComboBox) and isinstance(clr_cb, QComboBox):
                self._populate_color_combo(col_cb, on_cb, clr_cb, preferred_rgb=clr_cb.currentData())

    def _add_level(
        self,
        *,
        col_offset: int = 0,
        sort_on: str = "value",
        order: str = "ascending",
        target_rgb: Any = None,
    ) -> None:
        row = self.table.rowCount()
        self.table.insertRow(row)

        col_cb = QComboBox(self.table)
        col_cb.setProperty(OWN_TEXT, True)
        for off, label in self._col_labels:
            col_cb.addItem(label, off)
        idx = col_cb.findData(col_offset)
        if idx >= 0:
            col_cb.setCurrentIndex(idx)

        on_cb = QComboBox(self.table)
        for lbl, val in (("Cell Values", "value"), ("Cell Color", "cell_color"), ("Font Color", "font_color")):
            on_cb.addItem(lbl, val)
        idx_on = on_cb.findData(sort_on)
        if idx_on >= 0:
            on_cb.setCurrentIndex(idx_on)

        ord_cb = QComboBox(self.table)
        ord_cb.addItem("A to Z / Ascending", "ascending")
        ord_cb.addItem("Z to A / Descending", "descending")
        idx_ord = ord_cb.findData(order)
        if idx_ord >= 0:
            ord_cb.setCurrentIndex(idx_ord)

        clr_cb = QComboBox(self.table)

        self.table.setCellWidget(row, 0, col_cb)
        self.table.setCellWidget(row, 1, on_cb)
        self.table.setCellWidget(row, 2, ord_cb)
        self.table.setCellWidget(row, 3, clr_cb)

        self._populate_color_combo(col_cb, on_cb, clr_cb, preferred_rgb=target_rgb)

        col_cb.currentIndexChanged.connect(
            lambda _i, c=col_cb, o=on_cb, k=clr_cb: self._populate_color_combo(c, o, k)
        )
        on_cb.currentIndexChanged.connect(
            lambda _i, c=col_cb, o=on_cb, k=clr_cb: self._populate_color_combo(c, o, k)
        )

    def _delete_level(self) -> None:
        row = self.table.currentRow()
        if row < 0:
            row = self.table.rowCount() - 1
        if self.table.rowCount() > 1 and row >= 0:
            self.table.removeRow(row)
            self._sync_color_column_visibility()

    def _move_level(self, delta: int) -> None:
        row = self.table.currentRow()
        target = row + delta
        if row < 0 or target < 0 or target >= self.table.rowCount():
            return
        levels = self.levels()
        levels[row], levels[target] = levels[target], levels[row]
        self.set_levels(levels)
        self.table.selectRow(target)

    def levels(self) -> list[dict[str, Any]]:
        out: list[dict[str, Any]] = []
        for row in range(self.table.rowCount()):
            col_cb = self.table.cellWidget(row, 0)
            on_cb = self.table.cellWidget(row, 1)
            ord_cb = self.table.cellWidget(row, 2)
            clr_cb = self.table.cellWidget(row, 3)
            assert (
                isinstance(col_cb, QComboBox)
                and isinstance(on_cb, QComboBox)
                and isinstance(ord_cb, QComboBox)
                and isinstance(clr_cb, QComboBox)
            )
            sort_on = str(on_cb.currentData())
            entry: dict[str, Any] = {
                "col_offset": int(col_cb.currentData()),
                "sort_on": sort_on,
                "order": str(ord_cb.currentData()),
            }
            if sort_on in ("cell_color", "font_color"):
                rgb = clr_cb.currentData()
                entry["target_rgb"] = None if rgb is None else int(rgb)
            out.append(entry)
        return out

    def set_levels(self, levels: list[dict[str, Any]]) -> None:
        """Replace sort levels programmatically."""
        self.table.setRowCount(0)
        for lvl in levels:
            self._add_level(
                col_offset=int(lvl.get("col_offset", 0)),
                sort_on=str(lvl.get("sort_on", "value")),
                order=str(lvl.get("order", "ascending")),
                target_rgb=lvl.get("target_rgb"),
            )

    def accept(self) -> None:
        keys = self.levels()
        if not keys:
            return
        try:
            r0, c0, r1, c1 = self._range
            self._bridge.sort_range(
                r0,
                c0,
                r1,
                c1,
                keys,
                has_header=self.has_header_chk.isChecked(),
                case_sensitive=self.case_chk.isChecked(),
            )
        except Exception as exc:  # noqa: BLE001
            self.error_lbl.setText(str(exc))
            self.error_lbl.show()
            return
        super().accept()
