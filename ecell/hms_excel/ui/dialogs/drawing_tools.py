from __future__ import annotations

from collections.abc import Callable
from typing import Any

from PySide6.QtCore import QRectF, QSignalBlocker, QSize, Qt
from PySide6.QtGui import QColor, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import (
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFormLayout,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QToolButton,
    QVBoxLayout,
    QWidget,
    QWidgetAction,
)

from hms_excel.bridge import WorkbookBridge
from hms_excel.ui import connectors, dml_edit
from hms_excel.ui.dml_shape import paint_drawing
from hms_excel.ui.theme import GRID_LINE_COLOR, HEADER_BG_COLOR

SHAPE_PRESET_CHOICES: tuple[tuple[str, str], ...] = (
    ("Rectangle", "rect"),
    ("Rounded Rectangle", "roundRect"),
    ("Ellipse / Oval", "ellipse"),
    ("Triangle", "triangle"),
    ("Diamond", "diamond"),
    ("Pentagon / Home Plate", "pentagon"),
    ("Hexagon", "hexagon"),
    ("Right Arrow", "rightArrow"),
    ("Left Arrow", "leftArrow"),
    ("Up Arrow", "upArrow"),
    ("Down Arrow", "downArrow"),
    ("5-Point Star", "star5"),
    ("Plus", "plus"),
    ("Callout", "callout_rect"),
    ("Line", "line"),
    ("Text Box", "textbox"),
)

_LINES: tuple[tuple[str, str], ...] = (
    ("Line", "line"),
    ("Line Arrow", "straightConnector1>"),
    ("Line Arrow: Double", "straightConnector1<>"),
    ("Connector: Elbow", "bentConnector3"),
    ("Connector: Elbow Arrow", "bentConnector3>"),
    ("Connector: Elbow Double-Arrow", "bentConnector3<>"),
    ("Connector: Curved", "curvedConnector3"),
    ("Connector: Curved Arrow", "curvedConnector3>"),
    ("Connector: Curved Double-Arrow", "curvedConnector3<>"),
)

_SHAPES_GALLERY_SECTIONS: tuple[tuple[str, tuple[tuple[str, str], ...]], ...] = (
    (
        "Lines & Rectangles",
        (
            *_LINES,
            ("Rectangle", "rect"),
            ("Rounded Rectangle", "roundRect"),
            ("Rectangle: Single Corner Snipped", "snip1Rect"),
            ("Rectangle: Top Corners Rounded", "round2SameRect"),
            ("Text Box", "textbox"),
        ),
    ),
    (
        "Basic Shapes",
        (
            ("Oval", "ellipse"),
            ("Triangle", "triangle"),
            ("Right Triangle", "rtTriangle"),
            ("Parallelogram", "parallelogram"),
            ("Trapezoid", "trapezoid"),
            ("Diamond", "diamond"),
            ("Arrow: Pentagon", "pentagon"),
            ("Hexagon", "hexagon"),
            ("Octagon", "octagon"),
            ("Plus", "plus"),
            ("Cylinder", "can"),
            ("Cube", "cube"),
            ("Frame", "frame"),
            ("Circle: Hollow", "donut"),
            ("Not Allowed Symbol", "noSmoking"),
            ("Block Arc", "blockArc"),
            ("Arc", "arc"),
            ("Heart", "heart"),
            ("Lightning Bolt", "lightningBolt"),
            ("Sun", "sun"),
            ("Moon", "moon"),
            ("Cloud", "cloud"),
            ("Smiley Face", "smileyFace"),
            ("Double Bracket", "bracketPair"),
            ("Double Brace", "bracePair"),
            ("Left Brace", "leftBrace"),
            ("Right Brace", "rightBrace"),
        ),
    ),
    (
        "Block Arrows",
        (
            ("Right Arrow", "rightArrow"),
            ("Left Arrow", "leftArrow"),
            ("Up Arrow", "upArrow"),
            ("Down Arrow", "downArrow"),
            ("Left-Right Arrow", "leftRightArrow"),
            ("Up-Down Arrow", "upDownArrow"),
            ("Quad Arrow", "quadArrow"),
            ("Left-Right-Up Arrow", "leftRightUpArrow"),
            ("Left-Up Arrow", "leftUpArrow"),
            ("Bent-Up Arrow", "bentUpArrow"),
            ("Striped Right Arrow", "stripedRightArrow"),
            ("Notched Right Arrow", "notchedRightArrow"),
            ("Bent Arrow", "bentArrow"),
            ("U-Turn Arrow", "uturnArrow"),
            ("Chevron", "chevron"),
        ),
    ),
    (
        "Flowchart",
        (
            ("Flowchart: Process", "flowChartProcess"),
            ("Flowchart: Decision", "flowChartDecision"),
            ("Flowchart: Data", "flowChartInputOutput"),
            ("Flowchart: Document", "flowChartDocument"),
            ("Flowchart: Terminator", "flowChartTerminator"),
            ("Flowchart: Connector", "flowChartConnector"),
            ("Flowchart: Magnetic Disk", "flowChartMagneticDisk"),
        ),
    ),
    (
        "Stars & Callouts",
        (
            ("4-Point Star", "star4"),
            ("5-Point Star", "star5"),
            ("6-Point Star", "star6"),
            ("8-Point Star", "star8"),
            ("Explosion", "irregularSeal1"),
            ("Ribbon: Tilted Up", "ribbon2"),
            ("Ribbon: Tilted Down", "ribbon"),
            ("Scroll: Vertical", "verticalScroll"),
            ("Scroll: Horizontal", "horizontalScroll"),
            ("Wave", "wave"),
            ("Rectangular Callout", "callout_rect"),
            ("Rounded Rectangular Callout", "wedgeRoundRectCallout"),
            ("Oval Callout", "wedgeEllipseCallout"),
            ("Thought Bubble: Cloud", "cloudCallout"),
            ("Callout: Line", "borderCallout1"),
            ("Callout: Bent Line", "borderCallout2"),
        ),
    ),
)


def _make_shape_preview_icon(preset: str, *, size: int = 24) -> QIcon:
    """Render a crisp HiDPI thumbnail of ``preset`` drawn as on the sheet."""
    pm = QPixmap(size * 2, size * 2)
    pm.fill(Qt.GlobalColor.transparent)
    pm.setDevicePixelRatio(2.0)
    painter = QPainter(pm)
    try:
        known, _text, style, xml = dml_edit.new_shape(preset, "Aa" if preset == "textbox" else "", accent=0x5B6B8C)
        line = known == "line"

        def look(root: Any) -> None:
            dml_edit.set_line(root, rgb=0x2F5597, width_pt=1.0)
            if not line:
                dml_edit.set_fill(root, 0xD9E1F2)

        drw = {"kind": "shape", "preset": known, "text": "", "style": style, "source": dml_edit.edit(xml, look)}
        inset = 5.0 if line else 3.0
        paint_drawing(painter, drw, QRectF(inset, inset, size - 2 * inset, size - 2 * inset), pt=0.8, image=lambda _id: None)
    finally:
        painter.end()
    return QIcon(pm)


def populate_shapes_gallery_menu(
    menu: QMenu,
    *,
    on_pick: Callable[[str, str], None],
    lines: bool = True,
) -> None:
    """Populate a categorized Excel-style visual Shapes gallery ``QMenu``."""
    container = QWidget(menu)
    root = QVBoxLayout(container)
    root.setContentsMargins(6, 6, 6, 6)
    root.setSpacing(6)

    for sec_title, items in _SHAPES_GALLERY_SECTIONS:
        hdr = QLabel(sec_title, container)
        hdr.setStyleSheet(
            f"background-color: {HEADER_BG_COLOR}; color: #323130; font-size: 8.5pt;"
            "font-weight: 600; padding: 3px 6px; border-radius: 2px;"
        )
        root.addWidget(hdr)

        grid = QGridLayout()
        grid.setContentsMargins(2, 0, 2, 0)
        grid.setSpacing(3)
        for idx, (label, preset) in enumerate(i for i in items if lines or i not in _LINES):
            btn = QToolButton(container)
            btn.setObjectName(f"shape_gallery_{preset}")
            btn.setAutoRaise(True)
            btn.setIcon(_make_shape_preview_icon(preset))
            btn.setIconSize(QSize(22, 22))
            btn.setFixedSize(28, 28)
            btn.setToolTip(label)
            btn.setStyleSheet(
                "QToolButton { background: transparent; border: 1px solid transparent; border-radius: 3px; }"
                f"QToolButton:hover {{ background: #E8E7FB; border-color: {GRID_LINE_COLOR}; }}"
            )

            def _triggered(_checked: bool = False, p: str = preset, lbl: str = label) -> None:
                menu.close()
                on_pick(p, lbl)

            btn.clicked.connect(_triggered)
            grid.addWidget(btn, idx // 9, idx % 9)
        root.addLayout(grid)

    wact = QWidgetAction(menu)
    wact.setDefaultWidget(container)
    menu.addAction(wact)


class CommentDialog(QDialog):
    """Create or edit a worksheet cell Comment (`row`, `col`)."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        row: int,
        col: int,
        *,
        sheet: str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._row = int(row)
        self._col = int(col)
        self._sheet = sheet
        existing = ""
        existing_author = "User"
        for cmt in bridge.list_comments(sheet=sheet):
            if int(cmt["row"]) == self._row and int(cmt["col"]) == self._col:
                existing = str(cmt.get("text", ""))
                existing_author = str(cmt.get("author") or "User")
                break

        self.setWindowTitle("Edit Cell Comment" if existing else "New Cell Comment")
        self.setMinimumWidth(360)
        root = QVBoxLayout(self)

        form = QFormLayout()
        self.author_edit = QLineEdit(existing_author, self)
        self.text_edit = QPlainTextEdit(existing, self)
        self.text_edit.setMinimumHeight(110)
        form.addRow("Author:", self.author_edit)
        form.addRow("Comment:", self.text_edit)
        root.addLayout(form)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            Qt.Orientation.Horizontal,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def set_comment_values(self, text: str, *, author: str | None = None) -> None:
        """Programmatically set CommentDialog text and optional author."""
        self.text_edit.setPlainText(text)
        if author is not None:
            self.author_edit.setText(author)

    def accept(self) -> None:
        txt = self.text_edit.toPlainText()
        auth = self.author_edit.text().strip() or "User"
        try:
            self._bridge.set_comment(self._row, self._col, txt, author=auth, sheet=self._sheet)
        except Exception as exc:
            QMessageBox.warning(self, "Comment Error", str(exc))
            return
        super().accept()


class ShapeEditDialog(QDialog):
    """Edit text, preset geometry, fill/border style, and rotation on a Shape/TextBox drawing."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        drawing_id: int,
        *,
        sheet: str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._drawing_id = int(drawing_id)
        self._sheet = sheet
        self._cur: dict[str, Any] | None = None
        for dr in bridge.list_drawings(sheet=sheet):
            if int(dr["id"]) == self._drawing_id:
                self._cur = dr
                break

        self.setWindowTitle("Format Shape / Text Box")
        self.setMinimumWidth(380)
        root = QVBoxLayout(self)
        form = QFormLayout()

        self.text_edit = QPlainTextEdit(str((self._cur or {}).get("text") or ""), self)
        self.text_edit.setMaximumHeight(90)
        form.addRow("Text:", self.text_edit)

        self.preset_combo = QComboBox(self)
        for lbl, key in SHAPE_PRESET_CHOICES:
            self.preset_combo.addItem(lbl, key)
        if self._cur and self._cur.get("preset"):
            p_idx = self.preset_combo.findData(self._cur["preset"])
            if p_idx >= 0:
                self.preset_combo.setCurrentIndex(p_idx)
        form.addRow("Shape Preset:", self.preset_combo)

        st = (self._cur or {}).get("style") or {}
        self._fill_rgb = st.get("fill_rgb")
        self._line_rgb = st.get("stroke_rgb")
        self._before = (self._fill_rgb, self._line_rgb)

        clr_row = QHBoxLayout()
        self.fill_btn = QPushButton("Fill Color...", self)
        self.fill_btn.clicked.connect(self._pick_fill)
        self.line_btn = QPushButton("Border Color...", self)
        self.line_btn.clicked.connect(self._pick_line)
        clr_row.addWidget(self.fill_btn)
        clr_row.addWidget(self.line_btn)
        form.addRow("Colors:", clr_row)

        self.line_width_spin = QDoubleSpinBox(self)
        self.line_width_spin.setRange(0.0, 20.0)
        self.line_width_spin.setValue(float(st.get("stroke_width_pt") or 1.0))
        form.addRow("Line Width (pt):", self.line_width_spin)

        self.rot_spin = QDoubleSpinBox(self)
        self.rot_spin.setRange(0.0, 359.9)
        self.rot_spin.setValue(float((self._cur or {}).get("rotation_deg") or 0.0))
        form.addRow("Rotation (deg):", self.rot_spin)

        rect = (self._cur or {}).get("rect") or (0.0, 0.0, 96.0, 96.0)
        self._box = connectors.upright(tuple(rect), self.rot_spin.value())
        self.width_spin, self.height_spin = QDoubleSpinBox(self), QDoubleSpinBox(self)
        for spin, px in ((self.width_spin, self._box[2]), (self.height_spin, self._box[3])):
            spin.setRange(0.0, 400.0)
            spin.setDecimals(2)
            spin.setSuffix(" cm")
            spin.setValue(px * 2.54 / 96.0)
        self.keep_ratio = QCheckBox("Lock aspect ratio", self)
        self.keep_ratio.setChecked((self._cur or {}).get("kind") == "picture")
        self.width_spin.valueChanged.connect(lambda cm: self._follow_ratio(self.height_spin, cm, self._box[2], self._box[3]))
        self.height_spin.valueChanged.connect(lambda cm: self._follow_ratio(self.width_spin, cm, self._box[3], self._box[2]))
        form.addRow("Width:", self.width_spin)
        form.addRow("Height:", self.height_spin)
        form.addRow("", self.keep_ratio)
        self._start = self._values()
        if (self._cur or {}).get("kind") == "picture":
            for field in (self.text_edit, self.preset_combo):
                form.setRowVisible(field, False)
        root.addLayout(form)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            Qt.Orientation.Horizontal,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def _values(self) -> dict[str, Any]:
        return {
            "text": self.text_edit.toPlainText(),
            "preset": str(self.preset_combo.currentData()),
            "rotation_deg": self.rot_spin.value(),
            "size": (self.width_spin.value(), self.height_spin.value()),
            "stroke_width_pt": self.line_width_spin.value(),
        }

    def _follow_ratio(self, other: QDoubleSpinBox, cm: float, own_px: float, other_px: float) -> None:
        if self.keep_ratio.isChecked() and own_px > 0:
            with QSignalBlocker(other):
                other.setValue(cm * other_px / own_px)

    def _pick_fill(self) -> None:
        base = self._fill_rgb if self._fill_rgb is not None else 0x4472C4
        col = QColorDialog.getColor(QColor(f"#{int(base):06X}"), self, "Shape Fill Color")
        if col.isValid():
            self._fill_rgb = (col.red() << 16) | (col.green() << 8) | col.blue()

    def _pick_line(self) -> None:
        base = self._line_rgb if self._line_rgb is not None else 0x2F5597
        col = QColorDialog.getColor(QColor(f"#{int(base):06X}"), self, "Shape Border Color")
        if col.isValid():
            self._line_rgb = (col.red() << 16) | (col.green() << 8) | col.blue()

    def accept(self) -> None:
        try:
            # Only what was changed here: the rest stays as the file has it.
            now = self._values()
            changes: dict[str, Any] = {
                key: now[key] for key in ("text", "preset", "rotation_deg") if now[key] != self._start[key]
            }
            style: dict[str, Any] = {}
            if now["stroke_width_pt"] != self._start["stroke_width_pt"]:
                style["stroke_width_pt"] = now["stroke_width_pt"]
            for key, rgb, before in zip(("fill_rgb", "stroke_rgb"), (self._fill_rgb, self._line_rgb), self._before):
                if rgb != before:
                    style[key] = rgb
            if style and (self._cur or {}).get("kind") == "picture":
                xml = dml_edit.xml_of(self._cur or {})
                if xml:
                    changes["source_xml"] = dml_edit.follow_fields(xml, text=None, preset=None, style=style)
            elif style:
                changes["style"] = style
            if now["size"] != self._start["size"] or "rotation_deg" in changes:
                w, h = (cm * 96.0 / 2.54 for cm in now["size"])
                if now["size"] == self._start["size"]:
                    w, h = self._box[2:]
                turned = connectors.upright((self._box[0], self._box[1], w, h), now["rotation_deg"])
                changes.update(x=max(0.0, turned[0]), y=max(0.0, turned[1]), width=turned[2], height=turned[3])
            if changes:
                with self._bridge.undo_group("Format Object"):
                    self._bridge.update_drawing(self._drawing_id, sheet=self._sheet, **changes)
                    connectors.follow(self._bridge, [self._drawing_id], sheet=self._sheet)
        except Exception as exc:
            QMessageBox.warning(self, "Shape Edit Error", str(exc))
            return
        super().accept()


DrawingToolsDialog = ShapeEditDialog
