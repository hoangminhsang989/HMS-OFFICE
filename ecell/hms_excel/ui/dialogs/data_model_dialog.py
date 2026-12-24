"""Office16-styled Power Pivot Data Model, Relationships & DAX Measures Dialog."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QBrush, QColor, QFont, QPen
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QFormLayout,
    QGraphicsItem,
    QGraphicsLineItem,
    QGraphicsRectItem,
    QGraphicsScene,
    QGraphicsSimpleTextItem,
    QGraphicsView,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QMessageBox,
    QPushButton,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge, coord_to_a1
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


class _DiagramConnectorItem(QGraphicsLineItem):
    """Interactive M:1 relationship line between two Data Model cards."""

    def __init__(
        self,
        dialog: "DataModelDialog",
        rel: dict[str, Any],
    ) -> None:
        super().__init__()
        self._dialog = dialog
        self.rel = dict(rel)
        self.many_lbl = QGraphicsSimpleTextItem("*", self)
        self.one_lbl = QGraphicsSimpleTextItem("1", self)
        f = QFont(UI_FONT_FAMILY, 8)
        f.setBold(True)
        self.many_lbl.setFont(f)
        self.one_lbl.setFont(f)
        self.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsSelectable, True)
        self.setZValue(1.0)
        self.apply_style(selected=False)

    def apply_style(self, *, selected: bool) -> None:
        active = bool(self.rel.get("active", True))
        color = QColor("#217346" if selected else ("#2F5597" if active else "#7A7A7A"))
        pen = QPen(color, 2.5 if selected else 1.8)
        pen.setStyle(Qt.PenStyle.SolidLine if active else Qt.PenStyle.DashLine)
        self.setPen(pen)
        self.many_lbl.setBrush(QBrush(color))
        self.one_lbl.setBrush(QBrush(color))

    def update_endpoints(self, start: QPointF, end: QPointF) -> None:
        self.setLine(start.x(), start.y(), end.x(), end.y())
        dx = end.x() - start.x()
        dy = end.y() - start.y()
        norm = max((dx * dx + dy * dy) ** 0.5, 1.0)
        ux, uy = dx / norm, dy / norm
        self.many_lbl.setPos(start.x() + ux * 12.0 - 4.0, start.y() + uy * 12.0 - 12.0)
        self.one_lbl.setPos(end.x() - ux * 16.0 - 4.0, end.y() - uy * 16.0 - 12.0)

    def mousePressEvent(self, event: Any) -> None:  # noqa: N802
        self._dialog._select_diagram_relationship(self.rel)
        super().mousePressEvent(event)


class _DiagramTableCard(QGraphicsRectItem):
    """Draggable table card displaying columns (with fx calculated / measure markers)."""

    HEADER_H = 26.0
    ROW_H = 20.0
    CARD_W = 196.0

    def __init__(
        self,
        dialog: "DataModelDialog",
        table: dict[str, Any],
        measures: list[dict[str, Any]],
        pos: QPointF,
    ) -> None:
        self._dialog = dialog
        self.table_name = str(table["name"])
        cols = list(table.get("columns") or [])
        tbl_measures = [m for m in measures if str(m.get("table", "")).lower() == self.table_name.lower()]
        self._entries: list[tuple[str, str]] = []  # (kind: 'col'|'calc'|'measure', name)
        for c in cols:
            cname = str(c["name"])
            kind = "calc" if c.get("calculated_expr") else "col"
            self._entries.append((kind, cname))
        for m in tbl_measures:
            self._entries.append(("measure", str(m["name"])))

        total_h = self.HEADER_H + max(1, len(self._entries)) * self.ROW_H + 6.0
        super().__init__(0.0, 0.0, self.CARD_W, total_h)
        self.setPos(pos)
        self.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsMovable, True)
        self.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsSelectable, True)
        self.setFlag(QGraphicsItem.GraphicsItemFlag.ItemSendsGeometryChanges, True)
        self.setZValue(2.0)
        self.setPen(QPen(QColor("#BDBDBD"), 1.0))
        self.setBrush(QBrush(QColor("#FFFFFF")))

        hdr_rect = QGraphicsRectItem(0.0, 0.0, self.CARD_W, self.HEADER_H, self)
        hdr_rect.setPen(QPen(Qt.PenStyle.NoPen))
        hdr_rect.setBrush(QBrush(QColor(EXCEL_GREEN)))
        hdr_txt = QGraphicsSimpleTextItem(f"{self.table_name} ({table.get('row_count', 0)})", self)
        hdr_txt.setBrush(QBrush(QColor("#FFFFFF")))
        hf = QFont(UI_FONT_FAMILY, 9)
        hf.setBold(True)
        hdr_txt.setFont(hf)
        hdr_txt.setPos(8.0, 5.0)

        self._row_rects: list[tuple[str, str, QGraphicsRectItem]] = []
        rf = QFont(UI_FONT_FAMILY, 8)
        for idx, (kind, ename) in enumerate(self._entries):
            y = self.HEADER_H + idx * self.ROW_H
            rr = QGraphicsRectItem(1.0, y, self.CARD_W - 2.0, self.ROW_H, self)
            rr.setPen(QPen(Qt.PenStyle.NoPen))
            rr.setBrush(QBrush(QColor("#FFFFFF")))
            prefix = "fx " if kind == "calc" else ("Σ " if kind == "measure" else "")
            lbl = QGraphicsSimpleTextItem(f"{prefix}{ename}", rr)
            lbl.setFont(rf)
            lbl.setBrush(QBrush(QColor("#217346" if kind == "calc" else ("#2F5597" if kind == "measure" else "#222222"))))
            lbl.setPos(8.0, y + 3.0)
            self._row_rects.append((kind, ename, rr))

    def row_anchor_y(self, col_name: str) -> float:
        low = col_name.lower()
        for idx, (_kind, ename) in enumerate(self._entries):
            if ename.lower() == low:
                return self.pos().y() + self.HEADER_H + (idx + 0.5) * self.ROW_H
        return self.pos().y() + self.HEADER_H * 0.5

    def refresh_highlights(self, selected_fields: list[tuple[str, str]]) -> None:
        sel_low = {(t.lower(), c.lower()) for t, c in selected_fields}
        for kind, ename, rr in self._row_rects:
            is_sel = kind != "measure" and (self.table_name.lower(), ename.lower()) in sel_low
            rr.setBrush(QBrush(QColor("#D9EAD3" if is_sel else "#FFFFFF")))

    def mousePressEvent(self, event: Any) -> None:  # noqa: N802
        y = float(event.pos().y())
        if y >= self.HEADER_H:
            idx = int((y - self.HEADER_H) // self.ROW_H)
            if 0 <= idx < len(self._entries):
                kind, ename = self._entries[idx]
                if kind != "measure":
                    self._dialog._toggle_diagram_field(self.table_name, ename)
        super().mousePressEvent(event)

    def itemChange(self, change: QGraphicsItem.GraphicsItemChange, value: Any) -> Any:  # noqa: N802
        res = super().itemChange(change, value)
        if change == QGraphicsItem.GraphicsItemChange.ItemPositionHasChanged:
            self._dialog._on_card_moved(self.table_name, self.pos())
        return res


class DataModelDialog(QDialog):
    """Manage Power Pivot Data Model tables, M:1 relationships, DAX columns & measures."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._card_positions: dict[str, tuple[float, float]] = {}
        self._card_items: dict[str, _DiagramTableCard] = {}
        self._connector_items: list[_DiagramConnectorItem] = []
        self._diagram_selected_fields: list[tuple[str, str]] = []
        self._selected_diagram_rel: dict[str, Any] | None = None

        self.setWindowTitle("Manage Data Model (Power Pivot & DAX)")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(680, 520)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QLineEdit, QComboBox, QListWidget, QTableWidget {{ border: 1px solid {GRID_LINE_COLOR}; padding: 3px 6px; background: #FFFFFF; border-radius: 2px; }}"
            f"QPushButton {{ padding: 4px 12px; border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; background: {HEADER_BG_COLOR}; }}"
            f"QPushButton#primaryBtn {{ background: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(8)

        hdr = QLabel("Power Pivot Relational Data Model", self)
        hdr.setStyleSheet("font-size: 13pt; font-weight: 600;")
        root.addWidget(hdr)

        self.tabs = QTabWidget(self)
        root.addWidget(self.tabs, 1)

        self._build_tables_tab()
        self._build_relationships_tab()
        self._build_dax_tab()
        self._build_diagram_tab()

        footer = QHBoxLayout()
        self.status_lbl = QLabel("", self)
        self.status_lbl.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        footer.addWidget(self.status_lbl, 1)

        close_btn = QPushButton("Close", self)
        close_btn.clicked.connect(self.accept)
        footer.addWidget(close_btn)
        root.addLayout(footer)

        self.refresh_all()

    def _build_tables_tab(self) -> None:
        tab = QWidget(self.tabs)
        lay = QVBoxLayout(tab)

        r0, c0, r1, c1 = self._bridge.effective_data_range()
        default_ref = f"{coord_to_a1(r0, c0)}:{coord_to_a1(r1, c1)}"

        imp_box = QGroupBox("Add Worksheet Range to Data Model", tab)
        imp_row = QHBoxLayout(imp_box)
        self.imp_name_edit = QLineEdit(imp_box)
        self.imp_name_edit.setPlaceholderText("Table Name (e.g. Sales)")
        self.imp_name_edit.setText(self._bridge.active_sheet())
        self.imp_sheet_edit = QLineEdit(imp_box)
        self.imp_sheet_edit.setText(self._bridge.active_sheet())
        self.imp_range_edit = QLineEdit(imp_box)
        self.imp_range_edit.setText(default_ref)
        add_btn = QPushButton("Add Range to Model", imp_box)
        add_btn.setObjectName("primaryBtn")
        add_btn.clicked.connect(self.import_selected_range)
        imp_row.addWidget(QLabel("Name:", imp_box))
        imp_row.addWidget(self.imp_name_edit, 1)
        imp_row.addWidget(QLabel("Sheet:", imp_box))
        imp_row.addWidget(self.imp_sheet_edit, 1)
        imp_row.addWidget(QLabel("Range:", imp_box))
        imp_row.addWidget(self.imp_range_edit, 1)
        imp_row.addWidget(add_btn)
        lay.addWidget(imp_box)

        mid = QHBoxLayout()
        left = QVBoxLayout()
        left.addWidget(QLabel("Model Tables:", tab))
        self.table_list = QListWidget(tab)
        self.table_list.currentRowChanged.connect(self._on_table_selected)
        left.addWidget(self.table_list, 1)
        rm_tbl_btn = QPushButton("Remove Selected Table", tab)
        rm_tbl_btn.clicked.connect(self.remove_selected_table)
        left.addWidget(rm_tbl_btn)
        mid.addLayout(left, 1)

        right = QVBoxLayout()
        right.addWidget(QLabel("Columns & Calculated Expressions:", tab))
        self.col_table = QTableWidget(0, 3, tab)
        self.col_table.setHorizontalHeaderLabels(["Column", "Sample Values", "DAX Expression"])
        self.col_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        right.addWidget(self.col_table, 1)
        mid.addLayout(right, 2)
        lay.addLayout(mid, 1)

        self.tabs.addTab(tab, "Tables & Columns")

    def _build_relationships_tab(self) -> None:
        tab = QWidget(self.tabs)
        lay = QVBoxLayout(tab)

        form_box = QGroupBox("Create Many-to-One (M:1) Relationship", tab)
        row = QHBoxLayout(form_box)
        self.rel_from_tbl = QComboBox(form_box)
        self.rel_from_col = QComboBox(form_box)
        self.rel_to_tbl = QComboBox(form_box)
        self.rel_to_col = QComboBox(form_box)
        self.rel_from_tbl.currentIndexChanged.connect(
            lambda: self._populate_rel_cols(self.rel_from_tbl, self.rel_from_col)
        )
        self.rel_to_tbl.currentIndexChanged.connect(
            lambda: self._populate_rel_cols(self.rel_to_tbl, self.rel_to_col)
        )
        add_rel_btn = QPushButton("Create Relationship", form_box)
        add_rel_btn.setObjectName("primaryBtn")
        add_rel_btn.clicked.connect(self.add_relationship)

        row.addWidget(QLabel("Fact:", form_box))
        row.addWidget(self.rel_from_tbl, 1)
        row.addWidget(self.rel_from_col, 1)
        row.addWidget(QLabel("→ Lookup (1):", form_box))
        row.addWidget(self.rel_to_tbl, 1)
        row.addWidget(self.rel_to_col, 1)
        row.addWidget(add_rel_btn)
        lay.addWidget(form_box)

        self.rel_table = QTableWidget(0, 5, tab)
        self.rel_table.setHorizontalHeaderLabels(
            ["From Table (Many)", "Column", "To Table (One)", "Column", "Active"]
        )
        self.rel_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        lay.addWidget(self.rel_table, 1)

        del_rel_btn = QPushButton("Delete Selected Relationship", tab)
        del_rel_btn.clicked.connect(self.delete_selected_relationship)
        lay.addWidget(del_rel_btn, alignment=Qt.AlignmentFlag.AlignRight)

        self.tabs.addTab(tab, "Relationships")

    def _build_dax_tab(self) -> None:
        tab = QWidget(self.tabs)
        lay = QVBoxLayout(tab)

        m_box = QGroupBox("Define DAX Measure", tab)
        m_form = QFormLayout(m_box)
        self.measure_name_edit = QLineEdit(m_box)
        self.measure_name_edit.setPlaceholderText("Total Revenue")
        self.measure_table_combo = QComboBox(m_box)
        self.measure_expr_edit = QLineEdit(m_box)
        self.measure_expr_edit.setPlaceholderText("SUMX(FactSales, FactSales[Qty] * FactSales[Price])")
        self.measure_fmt_edit = QLineEdit(m_box)
        self.measure_fmt_edit.setPlaceholderText("Optional number format, e.g. $#,##0")
        m_form.addRow("Measure Name:", self.measure_name_edit)
        m_form.addRow("Home Table:", self.measure_table_combo)
        m_form.addRow("DAX Formula:", self.measure_expr_edit)
        m_form.addRow("Number Format:", self.measure_fmt_edit)

        m_btns = QHBoxLayout()
        save_m_btn = QPushButton("Save DAX Measure", m_box)
        save_m_btn.setObjectName("primaryBtn")
        save_m_btn.clicked.connect(self.save_measure)
        eval_m_btn = QPushButton("Test / Evaluate", m_box)
        eval_m_btn.clicked.connect(self.evaluate_preview)
        del_m_btn = QPushButton("Delete Measure", m_box)
        del_m_btn.clicked.connect(self.delete_selected_measure)
        self.eval_result_lbl = QLabel("", m_box)
        m_btns.addWidget(save_m_btn)
        m_btns.addWidget(eval_m_btn)
        m_btns.addWidget(del_m_btn)
        m_btns.addWidget(self.eval_result_lbl, 1)
        m_form.addRow("", m_btns)
        lay.addWidget(m_box)

        c_box = QGroupBox("Add DAX Calculated Column", tab)
        c_row = QHBoxLayout(c_box)
        self.calc_tbl_combo = QComboBox(c_box)
        self.calc_col_edit = QLineEdit(c_box)
        self.calc_col_edit.setPlaceholderText("Column Name (e.g. Margin)")
        self.calc_expr_edit = QLineEdit(c_box)
        self.calc_expr_edit.setPlaceholderText("RELATED(DimProduct[Cost])")
        add_c_btn = QPushButton("Add Column", c_box)
        add_c_btn.clicked.connect(self.add_calculated_column)
        c_row.addWidget(self.calc_tbl_combo, 1)
        c_row.addWidget(self.calc_col_edit, 1)
        c_row.addWidget(self.calc_expr_edit, 2)
        c_row.addWidget(add_c_btn)
        lay.addWidget(c_box)

        self.measure_table = QTableWidget(0, 4, tab)
        self.measure_table.setHorizontalHeaderLabels(["Measure", "Table", "DAX Expression", "Format"])
        self.measure_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.measure_table.currentCellChanged.connect(lambda r, *_: self._load_measure_row(r))
        lay.addWidget(self.measure_table, 1)

        self.tabs.addTab(tab, "DAX Measures & Columns")

    def _build_diagram_tab(self) -> None:
        tab = QWidget(self.tabs)
        lay = QVBoxLayout(tab)

        bar = QHBoxLayout()
        self.diagram_sel_lbl = QLabel("Click two columns across cards to link (Many -> One), or click a line.", tab)
        self.diagram_link_btn = QPushButton("Link Selected Columns", tab)
        self.diagram_link_btn.setObjectName("primaryBtn")
        self.diagram_link_btn.clicked.connect(self.link_diagram_columns)
        self.diagram_toggle_btn = QPushButton("Toggle Active", tab)
        self.diagram_toggle_btn.clicked.connect(self.toggle_selected_diagram_relationship)
        self.diagram_del_btn = QPushButton("Delete Link", tab)
        self.diagram_del_btn.clicked.connect(self.delete_selected_diagram_relationship)
        self.diagram_arrange_btn = QPushButton("Auto Arrange", tab)
        self.diagram_arrange_btn.clicked.connect(self.auto_arrange_diagram)
        bar.addWidget(self.diagram_sel_lbl, 1)
        bar.addWidget(self.diagram_link_btn)
        bar.addWidget(self.diagram_toggle_btn)
        bar.addWidget(self.diagram_del_btn)
        bar.addWidget(self.diagram_arrange_btn)
        lay.addLayout(bar)

        self.diagram_scene = QGraphicsScene(tab)
        self.diagram_scene.setBackgroundBrush(QBrush(QColor("#F7F9FA")))
        self.diagram_view = QGraphicsView(self.diagram_scene, tab)
        self.diagram_view.setDragMode(QGraphicsView.DragMode.NoDrag)
        lay.addWidget(self.diagram_view, 1)

        self.tabs.addTab(tab, "Diagram View")

    def refresh_all(self) -> None:
        self._model = self._bridge.get_data_model()
        tables = self._model.get("tables") or []
        rels = self._model.get("relationships") or []
        measures = self._model.get("measures") or []

        self.table_list.clear()
        for t in tables:
            self.table_list.addItem(f"{t['name']} ({t['row_count']} rows, {len(t['column_names'])} cols)")
        if tables:
            self.table_list.setCurrentRow(0)
        else:
            self.col_table.setRowCount(0)

        for combo in (self.rel_from_tbl, self.rel_to_tbl, self.measure_table_combo, self.calc_tbl_combo):
            prev = combo.currentText()
            combo.blockSignals(True)
            combo.clear()
            for t in tables:
                combo.addItem(str(t["name"]))
            idx = combo.findText(prev)
            if idx >= 0:
                combo.setCurrentIndex(idx)
            combo.blockSignals(False)

        self._populate_rel_cols(self.rel_from_tbl, self.rel_from_col)
        self._populate_rel_cols(self.rel_to_tbl, self.rel_to_col)

        self.rel_table.setRowCount(len(rels))
        for ri, r in enumerate(rels):
            self.rel_table.setItem(ri, 0, QTableWidgetItem(str(r["from_table"])))
            self.rel_table.setItem(ri, 1, QTableWidgetItem(str(r["from_column"])))
            self.rel_table.setItem(ri, 2, QTableWidgetItem(str(r["to_table"])))
            self.rel_table.setItem(ri, 3, QTableWidgetItem(str(r["to_column"])))
            self.rel_table.setItem(ri, 4, QTableWidgetItem("Yes" if r.get("active", True) else "No"))

        self.measure_table.setRowCount(len(measures))
        for mi, m in enumerate(measures):
            self.measure_table.setItem(mi, 0, QTableWidgetItem(str(m["name"])))
            self.measure_table.setItem(mi, 1, QTableWidgetItem(str(m["table"])))
            self.measure_table.setItem(mi, 2, QTableWidgetItem(str(m["expression"])))
            self.measure_table.setItem(mi, 3, QTableWidgetItem(str(m.get("num_format") or "")))

        self.status_lbl.setText(
            f"{len(tables)} table(s), {len(rels)} relationship(s), {len(measures)} measure(s)"
        )
        self._refresh_diagram()

    def _refresh_diagram(self) -> None:
        self.diagram_scene.clear()
        self._card_items.clear()
        self._connector_items.clear()
        tables = self._model.get("tables") or []
        rels = self._model.get("relationships") or []
        measures = self._model.get("measures") or []

        for idx, t in enumerate(tables):
            tname = str(t["name"])
            if tname not in self._card_positions:
                col_i = idx % 3
                row_i = idx // 3
                self._card_positions[tname] = (24.0 + col_i * 250.0, 24.0 + row_i * 220.0)
            px, py = self._card_positions[tname]
            card = _DiagramTableCard(self, t, measures, QPointF(px, py))
            self.diagram_scene.addItem(card)
            self._card_items[tname] = card

        for r in rels:
            conn = _DiagramConnectorItem(self, r)
            self.diagram_scene.addItem(conn)
            self._connector_items.append(conn)

        self._update_diagram_highlights()
        self._update_diagram_connectors()

    def _update_diagram_connectors(self) -> None:
        for conn in self._connector_items:
            r = conn.rel
            c_from = self._card_items.get(str(r["from_table"]))
            c_to = self._card_items.get(str(r["to_table"]))
            if c_from is None or c_to is None:
                continue
            y1 = c_from.row_anchor_y(str(r["from_column"]))
            y2 = c_to.row_anchor_y(str(r["to_column"]))
            if c_from.pos().x() <= c_to.pos().x():
                x1 = c_from.pos().x() + c_from.CARD_W
                x2 = c_to.pos().x()
            else:
                x1 = c_from.pos().x()
                x2 = c_to.pos().x() + c_to.CARD_W
            conn.update_endpoints(QPointF(x1, y1), QPointF(x2, y2))

    def _update_diagram_highlights(self) -> None:
        for card in self._card_items.values():
            card.refresh_highlights(self._diagram_selected_fields)
        sel = self._selected_diagram_rel
        for conn in self._connector_items:
            is_sel = sel is not None and (
                str(conn.rel["from_table"]).lower() == str(sel["from_table"]).lower()
                and str(conn.rel["from_column"]).lower() == str(sel["from_column"]).lower()
                and str(conn.rel["to_table"]).lower() == str(sel["to_table"]).lower()
                and str(conn.rel["to_column"]).lower() == str(sel["to_column"]).lower()
            )
            conn.apply_style(selected=is_sel)
        if len(self._diagram_selected_fields) == 2:
            f, t = self._diagram_selected_fields
            self.diagram_sel_lbl.setText(f"Selected: {f[0]}[{f[1]}] → {t[0]}[{t[1]}]")
        elif len(self._diagram_selected_fields) == 1:
            f = self._diagram_selected_fields[0]
            self.diagram_sel_lbl.setText(f"Source: {f[0]}[{f[1]}] — click target column")
        elif sel is not None:
            st = "Active" if sel.get("active", True) else "Inactive"
            self.diagram_sel_lbl.setText(
                f"Link ({st}): {sel['from_table']}[{sel['from_column']}] -> {sel['to_table']}[{sel['to_column']}]"
            )
        else:
            self.diagram_sel_lbl.setText(
                "Click two columns across cards to link (Many -> One), or click a line."
            )

    def _on_card_moved(self, table_name: str, pos: QPointF) -> None:
        self._card_positions[table_name] = (float(pos.x()), float(pos.y()))
        self._update_diagram_connectors()

    def _toggle_diagram_field(self, table_name: str, col_name: str) -> None:
        pair = (table_name, col_name)
        if pair in self._diagram_selected_fields:
            self._diagram_selected_fields.remove(pair)
        else:
            if len(self._diagram_selected_fields) >= 2:
                self._diagram_selected_fields = [pair]
            else:
                self._diagram_selected_fields.append(pair)
        self._update_diagram_highlights()

    def _select_diagram_relationship(self, rel: dict[str, Any]) -> None:
        self._selected_diagram_rel = dict(rel)
        self._update_diagram_highlights()

    def link_diagram_columns(self) -> None:
        if len(self._diagram_selected_fields) != 2:
            QMessageBox.information(
                self, "Link Columns", "Select one column in the source table and one in the lookup table."
            )
            return
        (ft, fc), (tt, tc) = self._diagram_selected_fields
        try:
            self._bridge.add_model_relationship(ft, fc, tt, tc, active=True)
            self._diagram_selected_fields.clear()
            self.refresh_all()
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Relationship Error", str(exc))

    def toggle_selected_diagram_relationship(self) -> None:
        rel = self._selected_diagram_rel
        if rel is None:
            return
        new_active = not bool(rel.get("active", True))
        try:
            self._bridge.add_model_relationship(
                str(rel["from_table"]),
                str(rel["from_column"]),
                str(rel["to_table"]),
                str(rel["to_column"]),
                active=new_active,
            )
            rel["active"] = new_active
            self._selected_diagram_rel = dict(rel)
            self.refresh_all()
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Relationship Error", str(exc))

    def delete_selected_diagram_relationship(self) -> None:
        rel = self._selected_diagram_rel
        if rel is None:
            return
        self._bridge.remove_model_relationship(
            str(rel["from_table"]),
            str(rel["from_column"]),
            str(rel["to_table"]),
            str(rel["to_column"]),
        )
        self._selected_diagram_rel = None
        self.refresh_all()

    def auto_arrange_diagram(self) -> None:
        self._card_positions.clear()
        self._refresh_diagram()

    def _populate_rel_cols(self, tbl_combo: QComboBox, col_combo: QComboBox) -> None:
        tname = tbl_combo.currentText()
        col_combo.clear()
        for t in self._model.get("tables") or []:
            if str(t["name"]).lower() == tname.lower():
                for cname in t.get("column_names") or []:
                    col_combo.addItem(str(cname))
                break

    def _on_table_selected(self, row: int) -> None:
        tables = self._model.get("tables") or []
        if row < 0 or row >= len(tables):
            self.col_table.setRowCount(0)
            return
        cols = tables[row].get("columns") or []
        self.col_table.setRowCount(len(cols))
        for ci, c in enumerate(cols):
            self.col_table.setItem(ci, 0, QTableWidgetItem(str(c["name"])))
            samples = ", ".join(str(v) for v in (c.get("sample_values") or []))
            self.col_table.setItem(ci, 1, QTableWidgetItem(samples))
            self.col_table.setItem(ci, 2, QTableWidgetItem(str(c.get("calculated_expr") or "")))

    def _load_measure_row(self, row: int) -> None:
        measures = self._model.get("measures") or []
        if row < 0 or row >= len(measures):
            return
        m = measures[row]
        self.measure_name_edit.setText(str(m["name"]))
        idx = self.measure_table_combo.findText(str(m["table"]))
        if idx >= 0:
            self.measure_table_combo.setCurrentIndex(idx)
        self.measure_expr_edit.setText(str(m["expression"]))
        self.measure_fmt_edit.setText(str(m.get("num_format") or ""))

    def import_selected_range(self) -> None:
        tname = self.imp_name_edit.text().strip()
        sheet = self.imp_sheet_edit.text().strip() or None
        rng = self.imp_range_edit.text().strip()
        try:
            self._bridge.import_sheet_to_data_model(tname, sheet=sheet, range_ref=rng, has_headers=True)
            self.refresh_all()
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Data Model Import", str(exc))

    def remove_selected_table(self) -> None:
        row = self.table_list.currentRow()
        tables = self._model.get("tables") or []
        if row < 0 or row >= len(tables):
            return
        self._bridge.remove_data_model_table(str(tables[row]["name"]))
        self.refresh_all()

    def add_relationship(self) -> None:
        try:
            self._bridge.add_model_relationship(
                self.rel_from_tbl.currentText(),
                self.rel_from_col.currentText(),
                self.rel_to_tbl.currentText(),
                self.rel_to_col.currentText(),
                active=True,
            )
            self.refresh_all()
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Relationship Error", str(exc))

    def delete_selected_relationship(self) -> None:
        row = self.rel_table.currentRow()
        rels = self._model.get("relationships") or []
        if row < 0 or row >= len(rels):
            return
        r = rels[row]
        self._bridge.remove_model_relationship(
            str(r["from_table"]),
            str(r["from_column"]),
            str(r["to_table"]),
            str(r["to_column"]),
        )
        self.refresh_all()

    def save_measure(self) -> None:
        name = self.measure_name_edit.text().strip()
        table = self.measure_table_combo.currentText()
        expr = self.measure_expr_edit.text().strip()
        fmt = self.measure_fmt_edit.text().strip() or None
        try:
            self._bridge.set_dax_measure(name, table, expr, num_format=fmt)
            self.refresh_all()
            val = self._bridge.evaluate_dax_measure(name)
            self.eval_result_lbl.setText(f"= {val}")
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "DAX Measure Error", str(exc))

    def evaluate_preview(self) -> None:
        expr = self.measure_expr_edit.text().strip()
        tbl = self.measure_table_combo.currentText() or None
        try:
            val = self._bridge.evaluate_dax(expr, default_table=tbl)
            self.eval_result_lbl.setText(f"= {val}")
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "DAX Evaluate Error", str(exc))

    def delete_selected_measure(self) -> None:
        row = self.measure_table.currentRow()
        measures = self._model.get("measures") or []
        name = (
            str(measures[row]["name"])
            if 0 <= row < len(measures)
            else self.measure_name_edit.text().strip()
        )
        if not name:
            return
        self._bridge.remove_dax_measure(name)
        self.refresh_all()

    def add_calculated_column(self) -> None:
        tbl = self.calc_tbl_combo.currentText()
        col = self.calc_col_edit.text().strip()
        expr = self.calc_expr_edit.text().strip()
        try:
            self._bridge.add_dax_calculated_column(tbl, col, expr)
            self.calc_col_edit.clear()
            self.calc_expr_edit.clear()
            self.refresh_all()
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "DAX Calculated Column Error", str(exc))
