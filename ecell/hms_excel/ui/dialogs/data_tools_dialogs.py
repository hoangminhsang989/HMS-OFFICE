"""Office16-styled Data Tools dialogs: Remove Duplicates, Goal Seek, and Subtotal."""

from __future__ import annotations

import csv
import io

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QRadioButton,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge, a1_to_coord, col_to_letters, coord_to_a1
from hms_excel.ui.localize import OWN_TEXT, say
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    EXCEL_GREEN,
    EXCEL_GREEN_DARK,
    GRID_BG_COLOR,
    GRID_LINE_COLOR,
    HEADER_BG_COLOR,
    SUBTLE_TEXT_COLOR,
    UI_FONT_FAMILY,
    UI_FONT_PT,
)


def _dialog_style() -> str:
    return (
        f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
        f"QLineEdit, QComboBox, QListWidget {{ border: 1px solid {GRID_LINE_COLOR}; padding: 3px 6px; background: #FFFFFF; border-radius: 2px; }}"
        f"QPushButton {{ padding: 4px 12px; border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; background: {HEADER_BG_COLOR}; }}"
        f"QPushButton#primaryBtn {{ background: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
    )


def _effective_data_range(bridge: WorkbookBridge) -> tuple[int, int, int, int]:
    return bridge.effective_data_range()


class RemoveDuplicatesDialog(QDialog):
    """Remove duplicate rows dialog across selectable key columns."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._range = _effective_data_range(bridge)
        self.last_result: dict[str, int] | None = None

        self.setWindowTitle("Remove Duplicates")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(340, 320)
        self.setStyleSheet(_dialog_style())

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(8)

        top = QHBoxLayout()
        sel_all = QPushButton("Select All", self)
        sel_all.clicked.connect(lambda: self._set_all_checked(True))
        unsel_all = QPushButton("Unselect All", self)
        unsel_all.clicked.connect(lambda: self._set_all_checked(False))
        self.headers_chk = QCheckBox("My data has headers", self)
        self.headers_chk.setChecked(True)
        top.addWidget(sel_all)
        top.addWidget(unsel_all)
        top.addStretch(1)
        top.addWidget(self.headers_chk)
        layout.addLayout(top)

        self.col_list = QListWidget(self)
        r0, c0, _, c1 = self._range
        for off in range(c1 - c0 + 1):
            hdr = self._bridge.get_cell_display(r0, c0 + off).strip()
            letters = col_to_letters(c0 + off)
            lbl = say(f"Column {letters} ({hdr})" if hdr else f"Column {letters}")
            item = QListWidgetItem(lbl, self.col_list)
            item.setData(Qt.ItemDataRole.UserRole, off)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(Qt.CheckState.Checked)
        layout.addWidget(self.col_list, 1)

        self.status_lbl = QLabel("", self)
        self.status_lbl.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR}; font-size: 8.5pt;")
        layout.addWidget(self.status_lbl)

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

    def _set_all_checked(self, checked: bool) -> None:
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        for i in range(self.col_list.count()):
            item = self.col_list.item(i)
            if item is not None:
                item.setCheckState(state)

    def accept(self) -> None:
        offsets = [
            int(self.col_list.item(i).data(Qt.ItemDataRole.UserRole))
            for i in range(self.col_list.count())
            if self.col_list.item(i).checkState() == Qt.CheckState.Checked
        ]
        if not offsets:
            self.status_lbl.setText("Select at least one column.")
            return
        try:
            r0, c0, r1, c1 = self._range
            self.last_result = self._bridge.remove_duplicates(
                r0, c0, r1, c1, offsets, has_header=self.headers_chk.isChecked()
            )
        except Exception as exc:  # noqa: BLE001
            self.status_lbl.setText(str(exc))
            return
        super().accept()


class GoalSeekDialog(QDialog):
    """Goal Seek root-finding dialog driving target formula cell via changing input cell."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.last_result: dict | None = None
        ar, ac = self._bridge.active_cell()

        self.setWindowTitle("Goal Seek")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(330)
        self.setStyleSheet(_dialog_style())

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(8)

        form = QFormLayout()
        form.setSpacing(8)
        self.set_cell_edit = QLineEdit(coord_to_a1(ar, ac), self)
        self.to_value_edit = QLineEdit("0", self)
        self.by_changing_edit = QLineEdit("", self)
        form.addRow("Set cell:", self.set_cell_edit)
        form.addRow("To value:", self.to_value_edit)
        form.addRow("By changing cell:", self.by_changing_edit)
        layout.addLayout(form)

        self.result_lbl = QLabel("", self)
        self.result_lbl.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR}; font-size: 8.5pt;")
        self.result_lbl.setWordWrap(True)
        layout.addWidget(self.result_lbl)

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

    def set_inputs(self, target_a1: str, target_value: float, changing_a1: str) -> None:
        """Populate Set cell, To value, and By changing cell inputs."""
        self.set_cell_edit.setText(target_a1)
        self.to_value_edit.setText(str(target_value))
        self.by_changing_edit.setText(changing_a1)

    def run_goal_seek(self) -> dict | None:
        """Execute Goal Seek without closing on error; returns result dict on success."""
        try:
            tr, tc = a1_to_coord(self.set_cell_edit.text().strip())
            tval = float(self.to_value_edit.text().strip())
            cr, cc = a1_to_coord(self.by_changing_edit.text().strip())
            res = self._bridge.goal_seek(tr, tc, tval, cr, cc)
            self.last_result = res
            self.result_lbl.setText(
                f"{'Converged' if res['converged'] else 'Stopped'} in {res['iterations']} iters: "
                f"input={res['input_value']:.6g}, achieved={res['achieved_value']:.6g}"
            )
            return res
        except Exception as exc:  # noqa: BLE001
            self.result_lbl.setText(str(exc))
            return None

    def accept(self) -> None:
        if self.run_goal_seek() is not None:
            super().accept()


class SubtotalDialog(QDialog):
    """Insert grouped SUBTOTAL summary rows & outline levels over selection."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._range = _effective_data_range(bridge)
        self.last_result: dict[str, int] | None = None

        self.setWindowTitle("Subtotal")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(360, 360)
        self.setStyleSheet(_dialog_style())

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(8)

        form = QFormLayout()
        self.group_by_combo = QComboBox(self)
        self.group_by_combo.setProperty(OWN_TEXT, True)
        self.func_combo = QComboBox(self)
        for lbl, key in (
            ("Sum", "sum"),
            ("Average", "average"),
            ("Count", "count"),
            ("Count Numbers", "count_nums"),
            ("Max", "max"),
            ("Min", "min"),
        ):
            self.func_combo.addItem(lbl, key)
        form.addRow("At each change in:", self.group_by_combo)
        form.addRow("Use function:", self.func_combo)
        layout.addLayout(form)

        layout.addWidget(QLabel("Add subtotal to:", self))
        self.subtotal_list = QListWidget(self)
        r0, c0, _, c1 = self._range
        width = c1 - c0 + 1
        for off in range(width):
            hdr = self._bridge.get_cell_display(r0, c0 + off).strip()
            lbl = hdr if hdr else say(f"Column {col_to_letters(c0 + off)}")
            self.group_by_combo.addItem(lbl, off)
            item = QListWidgetItem(lbl, self.subtotal_list)
            item.setData(Qt.ItemDataRole.UserRole, off)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(
                Qt.CheckState.Checked if (width > 1 and off == width - 1) else Qt.CheckState.Unchecked
            )
        layout.addWidget(self.subtotal_list, 1)

        self.replace_chk = QCheckBox("Replace current subtotals", self)
        self.replace_chk.setChecked(True)
        self.summary_below_chk = QCheckBox("Summary below data", self)
        self.summary_below_chk.setChecked(True)
        layout.addWidget(self.replace_chk)
        layout.addWidget(self.summary_below_chk)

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

    def accept(self) -> None:
        sub_cols = [
            int(self.subtotal_list.item(i).data(Qt.ItemDataRole.UserRole))
            for i in range(self.subtotal_list.count())
            if self.subtotal_list.item(i).checkState() == Qt.CheckState.Checked
        ]
        if not sub_cols:
            self.error_lbl.setText("Select at least one subtotal column.")
            self.error_lbl.show()
            return
        try:
            r0, c0, r1, c1 = self._range
            self.last_result = self._bridge.insert_subtotal_groups(
                r0,
                c0,
                r1,
                c1,
                int(self.group_by_combo.currentData()),
                str(self.func_combo.currentData()),
                sub_cols,
                replace_existing=self.replace_chk.isChecked(),
                summary_below=self.summary_below_chk.isChecked(),
            )
        except Exception as exc:  # noqa: BLE001
            self.error_lbl.setText(str(exc))
            self.error_lbl.show()
            return
        super().accept()


def _resolve_single_cell_ref(bridge: WorkbookBridge, ref_text: str) -> tuple[str, int, int]:
    sheet, (r0, c0), _rngs = bridge.resolve_reference_targets(ref_text.strip())
    return sheet, int(r0), int(c0)


class DataTableDialog(QDialog):
    """What-If Analysis -> Data Table dialog (1-var row, 1-var column, or 2-variable)."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.last_result: dict | None = None
        ranges = bridge.selection_ranges()
        if ranges:
            r0, c0, r1, c1 = ranges[0]
        else:
            r0, c0 = bridge.active_cell()
            r1, c1 = r0, c0
        default_rng = (
            coord_to_a1(r0, c0)
            if (r0 == r1 and c0 == c1)
            else f"{coord_to_a1(r0, c0)}:{coord_to_a1(r1, c1)}"
        )

        self.setWindowTitle("Data Table")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(340)
        self.setStyleSheet(_dialog_style())

        root = QVBoxLayout(self)
        form = QFormLayout()
        self.target_range_edit = QLineEdit(default_rng, self)
        self.target_range_edit.setObjectName("data_table_range_edit")
        self.row_input_edit = QLineEdit("", self)
        self.row_input_edit.setObjectName("data_table_row_input_edit")
        self.row_input_edit.setPlaceholderText("Optional (e.g. $B$1)")
        self.col_input_edit = QLineEdit("", self)
        self.col_input_edit.setObjectName("data_table_col_input_edit")
        self.col_input_edit.setPlaceholderText("Optional (e.g. $B$2)")
        form.addRow("Table range:", self.target_range_edit)
        form.addRow("Row input cell:", self.row_input_edit)
        form.addRow("Column input cell:", self.col_input_edit)
        root.addLayout(form)

        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.status_label)

        btns = QHBoxLayout()
        btns.addStretch(1)
        ok_btn = QPushButton("OK", self)
        ok_btn.setObjectName("primaryBtn")
        ok_btn.clicked.connect(self._on_ok)
        cancel_btn = QPushButton("Cancel", self)
        cancel_btn.clicked.connect(self.reject)
        btns.addWidget(ok_btn)
        btns.addWidget(cancel_btn)
        root.addLayout(btns)

    def _on_ok(self) -> None:
        try:
            sheet, _anc, rngs = self._bridge.resolve_reference_targets(
                self.target_range_edit.text().strip()
            )
            r0, c0, r1, c1 = rngs[0]
            row_txt = self.row_input_edit.text().strip()
            col_txt = self.col_input_edit.text().strip()
            row_in: tuple[int, int] | None = None
            if row_txt:
                r_sh, rr, rc = _resolve_single_cell_ref(self._bridge, row_txt)
                if r_sh.lower() != sheet.lower():
                    raise ValueError("Data Table row input cell must be on the same worksheet")
                row_in = (rr, rc)
            col_in: tuple[int, int] | None = None
            if col_txt:
                c_sh, cr, cc = _resolve_single_cell_ref(self._bridge, col_txt)
                if c_sh.lower() != sheet.lower():
                    raise ValueError("Data Table column input cell must be on the same worksheet")
                col_in = (cr, cc)
            res = self._bridge.set_data_table(
                r0, c0, r1, c1, row_input=row_in, col_input=col_in, sheet=sheet
            )
        except Exception as exc:  # noqa: BLE001
            self.status_label.setText(str(exc))
            return
        self.last_result = res
        super().accept()


class _ScenarioEditDialog(QDialog):
    """Add / Edit modal sub-dialog for a named What-If Scenario."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        *,
        name: str = "",
        changing_coords: list[tuple[int, int]] | None = None,
        values: dict[tuple[int, int], str] | None = None,
        comment: str = "",
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.result_spec: dict | None = None
        coords = changing_coords or [bridge.active_cell()]
        default_refs = ",".join(coord_to_a1(r, c) for r, c in coords)

        self.setWindowTitle("Edit Scenario" if name else "Add Scenario")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(360)
        self.setStyleSheet(_dialog_style())

        root = QVBoxLayout(self)
        form = QFormLayout()
        self.name_edit = QLineEdit(name, self)
        self.name_edit.setObjectName("scenario_name_edit")
        self.changing_edit = QLineEdit(default_refs, self)
        self.changing_edit.setObjectName("scenario_changing_edit")
        val_defaults = []
        for r, c in coords:
            if values and (r, c) in values:
                val_defaults.append(values[(r, c)])
            else:
                val_defaults.append(bridge.get_cell_raw(r, c))
        csv_buf = io.StringIO()
        csv.writer(csv_buf, lineterminator="").writerow(val_defaults)
        self.values_edit = QLineEdit(csv_buf.getvalue(), self)
        self.values_edit.setObjectName("scenario_values_edit")
        self.comment_edit = QLineEdit(comment, self)
        self.comment_edit.setObjectName("scenario_comment_edit")
        form.addRow("Scenario name:", self.name_edit)
        form.addRow("Changing cells:", self.changing_edit)
        form.addRow("Values (comma-sep):", self.values_edit)
        form.addRow("Comment:", self.comment_edit)
        root.addLayout(form)

        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.status_label)

        btns = QHBoxLayout()
        btns.addStretch(1)
        ok_btn = QPushButton("OK", self)
        ok_btn.setObjectName("primaryBtn")
        ok_btn.clicked.connect(self._on_ok)
        cancel_btn = QPushButton("Cancel", self)
        cancel_btn.clicked.connect(self.reject)
        btns.addWidget(ok_btn)
        btns.addWidget(cancel_btn)
        root.addLayout(btns)

    def _on_ok(self) -> None:
        sc_name = self.name_edit.text().strip()
        if not sc_name:
            self.status_label.setText("Scenario name cannot be empty")
            return
        try:
            active_sh = self._bridge.active_sheet()
            sh, _anc, rngs = self._bridge.resolve_reference_targets(
                self.changing_edit.text().strip()
            )
            if sh.lower() != active_sh.lower():
                raise ValueError("Scenario changing cells must be on the active worksheet")
            coords: list[tuple[int, int]] = []
            for r0, c0, r1, c1 in rngs:
                for rr in range(r0, r1 + 1):
                    for cc in range(c0, c1 + 1):
                        if (rr, cc) not in coords:
                            coords.append((rr, cc))
            parsed_row = next(csv.reader([self.values_edit.text()], skipinitialspace=True), [])
            raw_vals = [v.strip() for v in parsed_row]
            if not raw_vals and len(coords) == 1:
                raw_vals = [""]
            if len(raw_vals) == 1 and len(coords) > 1:
                raw_vals = raw_vals * len(coords)
            if len(raw_vals) != len(coords):
                raise ValueError(
                    f"Provide {len(coords)} comma-separated values matching changing cells"
                )
            changing_cells = [
                (r, c, v) for (r, c), v in zip(coords, raw_vals)
            ]
        except Exception as exc:  # noqa: BLE001
            self.status_label.setText(str(exc))
            return
        self.result_spec = {
            "name": sc_name,
            "changing_cells": changing_cells,
            "comment": self.comment_edit.text().strip(),
        }
        super().accept()


class ScenarioManagerDialog(QDialog):
    """What-If Analysis -> Scenario Manager dialog."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.last_summary: dict | None = None

        self.setWindowTitle("Scenario Manager")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(420, 340)
        self.setStyleSheet(_dialog_style())

        root = QVBoxLayout(self)
        root.addWidget(QLabel("Scenarios:", self))

        mid = QHBoxLayout()
        self.scenario_list = QListWidget(self)
        self.scenario_list.setObjectName("scenario_list")
        mid.addWidget(self.scenario_list, 1)

        side = QVBoxLayout()
        self.show_btn = QPushButton("Show", self)
        self.show_btn.setObjectName("primaryBtn")
        self.show_btn.clicked.connect(self._on_show)
        self.add_btn = QPushButton("Add...", self)
        self.add_btn.clicked.connect(self._on_add)
        self.edit_btn = QPushButton("Edit...", self)
        self.edit_btn.clicked.connect(self._on_edit)
        self.delete_btn = QPushButton("Delete", self)
        self.delete_btn.clicked.connect(self._on_delete)
        self.summary_btn = QPushButton("Summary...", self)
        self.summary_btn.clicked.connect(self._on_summary)
        for btn in (self.show_btn, self.add_btn, self.edit_btn, self.delete_btn, self.summary_btn):
            side.addWidget(btn)
        side.addStretch(1)
        mid.addLayout(side)
        root.addLayout(mid, 1)

        res_row = QFormLayout()
        self.result_cells_edit = QLineEdit("", self)
        self.result_cells_edit.setObjectName("scenario_result_cells_edit")
        self.result_cells_edit.setPlaceholderText("Optional summary result cells (e.g. C5,C6)")
        res_row.addRow("Result cells:", self.result_cells_edit)
        root.addLayout(res_row)

        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.status_label)

        btns = QHBoxLayout()
        btns.addStretch(1)
        close_btn = QPushButton("Close", self)
        close_btn.clicked.connect(self.accept)
        btns.addWidget(close_btn)
        root.addLayout(btns)

        self.refresh()

    def refresh(self) -> None:
        self.scenario_list.clear()
        for sc in self._bridge.get_scenarios():
            label = str(sc["name"])
            if sc.get("active"):
                label = f"{label} (Active)"
            item = QListWidgetItem(label)
            item.setData(Qt.ItemDataRole.UserRole, sc)
            self.scenario_list.addItem(item)
        if self.scenario_list.count() > 0:
            self.scenario_list.setCurrentRow(0)

    def _selected_scenario(self) -> dict | None:
        item = self.scenario_list.currentItem()
        if item is None:
            return None
        data = item.data(Qt.ItemDataRole.UserRole)
        return data if isinstance(data, dict) else None

    def _on_add(self) -> None:
        dlg = _ScenarioEditDialog(self._bridge, parent=self)
        if dlg.exec() == QDialog.DialogCode.Accepted and dlg.result_spec is not None:
            spec = dlg.result_spec
            try:
                self._bridge.save_scenario(
                    spec["name"], spec["changing_cells"], comment=spec["comment"]
                )
            except Exception as exc:  # noqa: BLE001
                self.status_label.setText(str(exc))
                return
            self.refresh()

    def _on_edit(self) -> None:
        sc = self._selected_scenario()
        if sc is None:
            return
        coords = [(int(c["row"]), int(c["col"])) for c in sc.get("changing_cells", [])]
        vals = {(int(c["row"]), int(c["col"])): str(c["value"]) for c in sc.get("changing_cells", [])}
        dlg = _ScenarioEditDialog(
            self._bridge,
            name=str(sc["name"]),
            changing_coords=coords,
            values=vals,
            comment=str(sc.get("comment", "")),
            parent=self,
        )
        if dlg.exec() == QDialog.DialogCode.Accepted and dlg.result_spec is not None:
            spec = dlg.result_spec
            try:
                with self._bridge.undo_group("Edit Scenario"):
                    if spec["name"] != sc["name"]:
                        self._bridge.delete_scenario(str(sc["name"]))
                    self._bridge.save_scenario(
                        spec["name"], spec["changing_cells"], comment=spec["comment"]
                    )
            except Exception as exc:  # noqa: BLE001
                self.status_label.setText(str(exc))
                return
            self.refresh()

    def _on_delete(self) -> None:
        sc = self._selected_scenario()
        if sc is None:
            return
        try:
            self._bridge.delete_scenario(str(sc["name"]))
        except Exception as exc:  # noqa: BLE001
            self.status_label.setText(str(exc))
            return
        self.refresh()

    def _on_show(self) -> None:
        sc = self._selected_scenario()
        if sc is None:
            return
        try:
            self._bridge.show_scenario(str(sc["name"]))
        except Exception as exc:  # noqa: BLE001
            self.status_label.setText(str(exc))
            return
        self.status_label.setText(f"Applied scenario '{sc['name']}'")
        self.refresh()

    def _on_summary(self) -> None:
        raw = self.result_cells_edit.text().strip()
        res_coords: list[tuple[int, int]] = []
        if raw:
            try:
                active_sh = self._bridge.active_sheet()
                sh, _anc, rngs = self._bridge.resolve_reference_targets(raw)
                if sh.lower() != active_sh.lower():
                    raise ValueError("Scenario result cells must be on the active worksheet")
                for r0, c0, r1, c1 in rngs:
                    for rr in range(r0, r1 + 1):
                        for cc in range(c0, c1 + 1):
                            if (rr, cc) not in res_coords:
                                res_coords.append((rr, cc))
            except Exception as exc:  # noqa: BLE001
                self.status_label.setText(str(exc))
                return
        try:
            self.last_summary = self._bridge.create_scenario_summary_sheet(res_coords)
        except Exception as exc:  # noqa: BLE001
            self.status_label.setText(str(exc))
            return
        self.status_label.setText(f"Created '{self.last_summary['sheet_name']}'")


class ConsolidateDialog(QDialog):
    """Data -> Consolidate dialog merging multiple ranges with optional link formulas."""

    _FUNCS: tuple[tuple[str, str], ...] = (
        ("Sum", "sum"),
        ("Count", "count"),
        ("Average", "average"),
        ("Max", "max"),
        ("Min", "min"),
        ("Product", "product"),
        ("Count Numbers", "count_nums"),
        ("StdDev", "stdev"),
        ("StdDevp", "stdevp"),
        ("Var", "var"),
        ("Varp", "varp"),
        ("Median", "median"),
    )

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.last_result: dict | None = None
        ar, ac = self._bridge.active_cell()

        self.setWindowTitle("Consolidate")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(420, 360)
        self.setStyleSheet(_dialog_style())

        root = QVBoxLayout(self)
        form = QFormLayout()
        self.func_combo = QComboBox(self)
        self.func_combo.setObjectName("consolidate_func_combo")
        for label, key in self._FUNCS:
            self.func_combo.addItem(label, key)
        form.addRow("Function:", self.func_combo)

        ref_row = QHBoxLayout()
        self.ref_input = QLineEdit("", self)
        self.ref_input.setObjectName("consolidate_ref_input")
        self.ref_input.setPlaceholderText("e.g. Sheet1!A1:C4")
        self.add_ref_btn = QPushButton("Add", self)
        self.add_ref_btn.clicked.connect(self._on_add_ref)
        ref_row.addWidget(self.ref_input, 1)
        ref_row.addWidget(self.add_ref_btn)
        form.addRow("Reference:", ref_row)

        self.dest_input = QLineEdit(coord_to_a1(ar, ac), self)
        self.dest_input.setObjectName("consolidate_dest_input")
        form.addRow("Destination:", self.dest_input)
        root.addLayout(form)

        list_row = QHBoxLayout()
        self.refs_list = QListWidget(self)
        self.refs_list.setObjectName("consolidate_refs_list")
        self.del_ref_btn = QPushButton("Delete", self)
        self.del_ref_btn.clicked.connect(self._on_del_ref)
        list_row.addWidget(self.refs_list, 1)
        list_row.addWidget(self.del_ref_btn)
        root.addLayout(list_row, 1)

        self.top_row_chk = QCheckBox("Top row", self)
        self.top_row_chk.setChecked(True)
        self.left_col_chk = QCheckBox("Left column", self)
        self.left_col_chk.setChecked(True)
        self.create_links_chk = QCheckBox("Create links to source data", self)
        root.addWidget(self.top_row_chk)
        root.addWidget(self.left_col_chk)
        root.addWidget(self.create_links_chk)

        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.status_label)

        btns = QHBoxLayout()
        btns.addStretch(1)
        ok_btn = QPushButton("OK", self)
        ok_btn.setObjectName("primaryBtn")
        ok_btn.clicked.connect(self._on_ok)
        cancel_btn = QPushButton("Cancel", self)
        cancel_btn.clicked.connect(self.reject)
        btns.addWidget(ok_btn)
        btns.addWidget(cancel_btn)
        root.addLayout(btns)

    def _on_add_ref(self) -> None:
        txt = self.ref_input.text().strip()
        if not txt:
            return
        self.refs_list.addItem(txt)
        self.ref_input.clear()

    def _on_del_ref(self) -> None:
        row = self.refs_list.currentRow()
        if row >= 0:
            self.refs_list.takeItem(row)

    def _on_ok(self) -> None:
        raw_refs = [self.refs_list.item(i).text().strip() for i in range(self.refs_list.count())]
        if not raw_refs and self.ref_input.text().strip():
            raw_refs.append(self.ref_input.text().strip())
        if not raw_refs:
            self.status_label.setText("Add at least one source reference")
            return
        try:
            dest_sheet, dest_r0, dest_c0 = _resolve_single_cell_ref(
                self._bridge, self.dest_input.text().strip()
            )
            sources: list[tuple[str, int, int, int, int]] = []
            for rtxt in raw_refs:
                sh, _anc, rngs = self._bridge.resolve_reference_targets(rtxt)
                for r0, c0, r1, c1 in rngs:
                    sources.append((sh, int(r0), int(c0), int(r1), int(c1)))
            func = str(self.func_combo.currentData() or "sum")
            self.last_result = self._bridge.consolidate_ranges(
                dest_r0,
                dest_c0,
                sources,
                function=func,
                use_top_row=self.top_row_chk.isChecked(),
                use_left_col=self.left_col_chk.isChecked(),
                create_links=self.create_links_chk.isChecked(),
                dest_sheet=dest_sheet,
            )
        except Exception as exc:  # noqa: BLE001
            self.status_label.setText(str(exc))
            return
        super().accept()


class ForecastSheetDialog(QDialog):
    """Data -> Forecast Sheet dialog creating FORECAST.ETS worksheet and chart."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.last_result: dict | None = None
        r0, c0, r1, c1 = _effective_data_range(bridge)
        if c1 > c0:
            tl_default = f"{coord_to_a1(r0, c0)}:{coord_to_a1(r1, c0)}"
            vl_default = f"{coord_to_a1(r0, c0 + 1)}:{coord_to_a1(r1, c0 + 1)}"
        else:
            tl_default = f"{coord_to_a1(r0, c0)}:{coord_to_a1(r1, c0)}"
            vl_default = tl_default

        end_default = ""
        try:
            vals = [bridge.get_cell_value(r, c0) for r in range(r0, r1 + 1)]
            nums = [float(v) for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
            if len(nums) >= 2:
                step = nums[-1] - nums[-2]
                if step > 0:
                    nxt = nums[-1] + step * 4
                    end_default = repr(nxt) if abs(nxt - round(nxt)) > 1e-12 else str(int(round(nxt)))
        except Exception:  # noqa: BLE001
            pass

        self.setWindowTitle("Create Forecast Worksheet")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(380)
        self.setStyleSheet(_dialog_style())

        root = QVBoxLayout(self)
        form = QFormLayout()
        self.timeline_edit = QLineEdit(tl_default, self)
        self.timeline_edit.setObjectName("forecast_timeline_edit")
        self.values_edit = QLineEdit(vl_default, self)
        self.values_edit.setObjectName("forecast_values_edit")
        self.forecast_end_edit = QLineEdit(end_default, self)
        self.forecast_end_edit.setObjectName("forecast_end_edit")
        self.confidence_spin = QDoubleSpinBox(self)
        self.confidence_spin.setObjectName("forecast_conf_spin")
        self.confidence_spin.setRange(1.0, 99.9)
        self.confidence_spin.setDecimals(1)
        self.confidence_spin.setValue(95.0)
        self.confidence_spin.setSuffix("%")
        self.seasonality_spin = QSpinBox(self)
        self.seasonality_spin.setObjectName("forecast_seasonality_spin")
        self.seasonality_spin.setRange(0, 366)
        self.seasonality_spin.setValue(1)
        self.include_chart_chk = QCheckBox("Include Line Chart", self)
        self.include_chart_chk.setChecked(True)

        form.addRow("Timeline Range:", self.timeline_edit)
        form.addRow("Values Range:", self.values_edit)
        form.addRow("Forecast End:", self.forecast_end_edit)
        form.addRow("Confidence Interval:", self.confidence_spin)
        form.addRow("Seasonality (1=Auto):", self.seasonality_spin)
        form.addRow("", self.include_chart_chk)
        root.addLayout(form)

        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.status_label)

        btns = QHBoxLayout()
        btns.addStretch(1)
        create_btn = QPushButton("Create", self)
        create_btn.setObjectName("primaryBtn")
        create_btn.clicked.connect(self._on_create)
        cancel_btn = QPushButton("Cancel", self)
        cancel_btn.clicked.connect(self.reject)
        btns.addWidget(create_btn)
        btns.addWidget(cancel_btn)
        root.addLayout(btns)

    def _on_create(self) -> None:
        try:
            self.last_result = self._bridge.create_forecast_sheet(
                self.timeline_edit.text().strip(),
                self.values_edit.text().strip(),
                self.forecast_end_edit.text().strip(),
                confidence_level=float(self.confidence_spin.value()) / 100.0,
                seasonality=int(self.seasonality_spin.value()),
                include_chart=self.include_chart_chk.isChecked(),
            )
        except Exception as exc:  # noqa: BLE001
            self.status_label.setText(str(exc))
            return
        super().accept()


class EditLinksDialog(QDialog):
    """Manage external workbook references ([Book.xlsx]Sheet1!A1) & break links."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge

        self.setWindowTitle("Edit Links")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(460, 320)
        self.setStyleSheet(_dialog_style())

        root = QVBoxLayout(self)
        root.addWidget(QLabel("External Workbook Links:", self))

        mid = QHBoxLayout()
        self.links_list = QListWidget(self)
        self.links_list.setObjectName("edit_links_list")
        mid.addWidget(self.links_list, 1)

        side = QVBoxLayout()
        self.update_btn = QPushButton("Update Values", self)
        self.update_btn.setObjectName("primaryBtn")
        self.update_btn.clicked.connect(self._on_update)
        self.change_src_btn = QPushButton("Change Source...", self)
        self.change_src_btn.clicked.connect(self._on_change_source)
        self.break_btn = QPushButton("Break Link", self)
        self.break_btn.clicked.connect(self._on_break)
        side.addWidget(self.update_btn)
        side.addWidget(self.change_src_btn)
        side.addWidget(self.break_btn)
        side.addStretch(1)
        mid.addLayout(side)
        root.addLayout(mid, 1)

        src_form = QFormLayout()
        self.source_path_edit = QLineEdit("", self)
        self.source_path_edit.setObjectName("edit_links_source_path_edit")
        self.source_path_edit.setPlaceholderText("Optional local .xlsx/.ods path override")
        src_form.addRow("Source path:", self.source_path_edit)
        root.addLayout(src_form)

        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.status_label)

        btns = QHBoxLayout()
        btns.addStretch(1)
        close_btn = QPushButton("Close", self)
        close_btn.clicked.connect(self.accept)
        btns.addWidget(close_btn)
        root.addLayout(btns)

        self.refresh()

    def refresh(self) -> None:
        self.links_list.clear()
        for link in self._bridge.list_external_links():
            name = str(link.get("name", ""))
            target = str(link.get("target", ""))
            cnt = int(link.get("cached_cell_count", 0))
            item = QListWidgetItem(f"{name}   |   {target}   ({cnt} cached)")
            item.setData(Qt.ItemDataRole.UserRole, name)
            self.links_list.addItem(item)
        if self.links_list.count() > 0:
            self.links_list.setCurrentRow(0)

    def _selected_book(self) -> str | None:
        item = self.links_list.currentItem()
        if item is None:
            return None
        val = item.data(Qt.ItemDataRole.UserRole)
        return str(val) if val else None

    def _on_update(self) -> None:
        book = self._selected_book()
        if not book:
            return
        path_override = self.source_path_edit.text().strip() or None
        try:
            count = self._bridge.update_external_link(book, path_override)
            self.status_label.setText(f"Updated {count} cached cell(s) from '{book}'")
            self.refresh()
        except Exception as exc:  # noqa: BLE001
            self.status_label.setText(str(exc))

    def _on_change_source(self) -> None:
        book = self._selected_book()
        if not book:
            return
        chosen = self.source_path_edit.text().strip()
        if not chosen:
            chosen, _ = QFileDialog.getOpenFileName(
                self,
                f"Select Source Workbook for {book}",
                "",
                "Spreadsheet Workbooks (*.xlsx);;All Files (*.*)",
            )
        if not chosen:
            return
        try:
            count = self._bridge.update_external_link(book, chosen)
            self.source_path_edit.setText(chosen)
            self.status_label.setText(f"Updated source for '{book}' ({count} cell(s))")
            self.refresh()
        except Exception as exc:  # noqa: BLE001
            self.status_label.setText(str(exc))

    def _on_break(self) -> None:
        book = self._selected_book()
        if not book:
            return
        try:
            n = self._bridge.break_external_link(book)
            self.status_label.setText(f"Broke link '{book}' ({n} formula(s) converted to values)")
            self.refresh()
        except Exception as exc:  # noqa: BLE001
            self.status_label.setText(str(exc))


class FillSeriesDialog(QDialog):
    """Excel Home -> Editing -> Fill -> Series dialog (Linear, Growth, AutoFill)."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.setWindowTitle("Series")
        self.setModal(True)
        self.resize(360, 250)
        self.setStyleSheet(_dialog_style())

        root = QVBoxLayout(self)
        root.setSpacing(10)

        top_row = QHBoxLayout()
        in_box = QGroupBox("Series in", self)
        in_lay = QVBoxLayout(in_box)
        self.rows_radio = QRadioButton("Rows", in_box)
        self.cols_radio = QRadioButton("Columns", in_box)
        r0, c0, r1, c1 = bridge.selection_range()
        if (c1 - c0) > (r1 - r0):
            self.rows_radio.setChecked(True)
        else:
            self.cols_radio.setChecked(True)
        in_lay.addWidget(self.rows_radio)
        in_lay.addWidget(self.cols_radio)
        in_lay.addStretch(1)
        top_row.addWidget(in_box)

        type_box = QGroupBox("Type", self)
        type_lay = QVBoxLayout(type_box)
        self.linear_radio = QRadioButton("Linear", type_box)
        self.growth_radio = QRadioButton("Growth", type_box)
        self.autofill_radio = QRadioButton("AutoFill", type_box)
        self.linear_radio.setChecked(True)
        for rb in (self.linear_radio, self.growth_radio, self.autofill_radio):
            rb.toggled.connect(self._sync_inputs)
            type_lay.addWidget(rb)
        top_row.addWidget(type_box, 1)
        root.addLayout(top_row)

        form = QFormLayout()
        self.step_edit = QLineEdit("1", self)
        self.stop_edit = QLineEdit("", self)
        self.stop_edit.setPlaceholderText("(optional stop limit)")
        form.addRow("Step value:", self.step_edit)
        form.addRow("Stop value:", self.stop_edit)
        root.addLayout(form)

        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR}; font-size: 8.5pt;")
        root.addWidget(self.status_label)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        self.ok_btn = QPushButton("OK", self)
        self.ok_btn.setObjectName("primaryBtn")
        self.ok_btn.clicked.connect(self._on_apply)
        self.cancel_btn = QPushButton("Cancel", self)
        self.cancel_btn.clicked.connect(self.reject)
        btn_row.addWidget(self.ok_btn)
        btn_row.addWidget(self.cancel_btn)
        root.addLayout(btn_row)
        self._sync_inputs()

    def _sync_inputs(self) -> None:
        enabled = not self.autofill_radio.isChecked()
        self.step_edit.setEnabled(enabled)
        self.stop_edit.setEnabled(enabled)

    def _on_apply(self) -> None:
        from hms_excel.bridge import MAX_COLS, MAX_ROWS
        from hms_excel.ui.fill_series import format_fill_number, resolve_series_fill_values

        r0, c0, r1, c1 = self._bridge.selection_range()
        used = self._bridge.used_range()
        if r1 == MAX_ROWS - 1:
            r1 = max(r0, used[1][0]) if used is not None else r0
        if c1 == MAX_COLS - 1:
            c1 = max(c0, used[1][1]) if used is not None else c0
        if (r1 - r0 + 1) * (c1 - c0 + 1) > 50_000:
            self.status_label.setText("Selection exceeds 50,000-cell limit.")
            return

        by_rows = self.rows_radio.isChecked()
        edits: list[tuple[int, int, str]] = []
        if self.autofill_radio.isChecked():
            def _autofill_line(start_r: int, start_c: int, count: int, is_row_dir: bool) -> None:
                if count <= 0:
                    return
                raw0 = self._bridge.get_cell_raw(start_r, start_c)
                if not raw0:
                    return
                val0 = self._bridge.get_cell_value(start_r, start_c)
                offsets = list(range(1, count + 1))
                vals = resolve_series_fill_values([(str(raw0), val0, str(raw0))], offsets)
                if vals is None:
                    vals = [str(raw0)] * len(offsets)
                for offset, val in zip(offsets, vals):
                    tr = start_r if is_row_dir else start_r + offset
                    tc = start_c + offset if is_row_dir else start_c
                    edits.append((tr, tc, val))

            if by_rows:
                for rr in range(r0, r1 + 1):
                    _autofill_line(rr, c0, max(0, c1 - c0), True)
            else:
                for cc in range(c0, c1 + 1):
                    _autofill_line(r0, cc, max(0, r1 - r0), False)
        else:
            try:
                step = float(self.step_edit.text().strip() or "1")
            except ValueError:
                self.status_label.setText("Step value must be numeric.")
                return
            stop_txt = self.stop_edit.text().strip()
            stop_val: float | None = None
            if stop_txt:
                try:
                    stop_val = float(stop_txt)
                except ValueError:
                    self.status_label.setText("Stop value must be numeric.")
                    return
            growth = self.growth_radio.isChecked()

            def _gen(start_r: int, start_c: int, count: int, is_row_dir: bool) -> None:
                raw0 = self._bridge.get_cell_raw(start_r, start_c).strip()
                val0 = self._bridge.get_cell_value(start_r, start_c)
                if isinstance(val0, (int, float)) and not isinstance(val0, bool):
                    cur = float(val0)
                else:
                    try:
                        cur = float(raw0) if raw0 else 0.0
                    except ValueError:
                        return
                for step_idx in range(1, count + 1):
                    nxt = cur * step if growth else cur + step
                    if stop_val is not None:
                        if (
                            growth
                            and (
                                (step >= 1.0 and nxt > stop_val + 1e-12)
                                or (0 < step < 1.0 and nxt < stop_val - 1e-12)
                            )
                        ) or (
                            not growth
                            and (
                                (step >= 0 and nxt > stop_val + 1e-12)
                                or (step < 0 and nxt < stop_val - 1e-12)
                            )
                        ):
                            break
                    cur = nxt
                    tr = start_r if is_row_dir else start_r + step_idx
                    tc = start_c + step_idx if is_row_dir else start_c
                    edits.append((tr, tc, format_fill_number(cur)))

            if by_rows:
                for rr in range(r0, r1 + 1):
                    _gen(rr, c0, max(0, c1 - c0), True)
            else:
                for cc in range(c0, c1 + 1):
                    _gen(r0, cc, max(0, r1 - r0), False)

        if edits:
            try:
                self._bridge.set_range_inputs(edits)
            except Exception as exc:  # noqa: BLE001
                self.status_label.setText(str(exc))
                return
        self.accept()
