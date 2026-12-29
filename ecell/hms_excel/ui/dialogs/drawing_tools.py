from __future__ import annotations

from collections.abc import Callable
from typing import Any

from PySide6.QtCore import QRectF, QSize, Qt
from PySide6.QtGui import QColor, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import (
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
from hms_excel.ui.cell_render_helpers import paint_shape_or_textbox_parity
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

_SHAPES_GALLERY_SECTIONS: tuple[tuple[str, tuple[tuple[str, str], ...]], ...] = (
    (
        "Lines & Rectangles",
        (
            ("Line", "line"),
            ("Rectangle", "rect"),
            ("Rounded Rectangle", "roundRect"),
            ("Text Box", "textbox"),
        ),
    ),
    (
        "Basic Shapes",
        (
            ("Oval", "ellipse"),
            ("Triangle", "triangle"),
            ("Diamond", "diamond"),
            ("Pentagon", "pentagon"),
            ("Hexagon", "hexagon"),
            ("Plus", "plus"),
        ),
    ),
    (
        "Block Arrows",
        (
            ("Right Arrow", "rightArrow"),
            ("Left Arrow", "leftArrow"),
            ("Up Arrow", "upArrow"),
            ("Down Arrow", "downArrow"),
        ),
    ),
    (
        "Stars & Callouts",
        (
            ("5-Point Star", "star5"),
            ("Rectangular Callout", "callout_rect"),
        ),
    ),
)


def _make_shape_preview_icon(preset: str, *, size: int = 24) -> QIcon:
    """Render a crisp HiDPI thumbnail of ``preset`` using ``paint_shape_or_textbox_parity``."""
    pm = QPixmap(size * 2, size * 2)
    pm.fill(Qt.GlobalColor.transparent)
    pm.setDevicePixelRatio(2.0)
    painter = QPainter(pm)
    try:
        drw = {
            "preset": preset,
            "kind": "textbox" if preset == "textbox" else "shape",
            "text": "Aa" if preset == "textbox" else "",
            "style": {"fill_rgb": 0xD9E1F2, "line_rgb": 0x2F5597, "line_width_pt": 1.3},
        }
        paint_shape_or_textbox_parity(painter, drw, QRectF(3.0, 3.0, size - 6.0, size - 6.0), scale=0.8)
    finally:
        painter.end()
    return QIcon(pm)


def populate_shapes_gallery_menu(
    menu: QMenu,
    *,
    on_pick: Callable[[str, str], None],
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
        for idx, (label, preset) in enumerate(items):
            btn = QToolButton(container)
            btn.setObjectName(f"shape_gallery_{preset}")
            btn.setAutoRaise(True)
            btn.setIcon(_make_shape_preview_icon(preset))
            btn.setIconSize(QSize(22, 22))
            btn.setFixedSize(28, 28)
            btn.setToolTip(label)
            btn.setStyleSheet(
                "QToolButton { background: transparent; border: 1px solid transparent; border-radius: 3px; }"
                f"QToolButton:hover {{ background: #E0F3EC; border-color: {GRID_LINE_COLOR}; }}"
            )

            def _triggered(_checked: bool = False, p: str = preset, lbl: str = label) -> None:
                menu.close()
                on_pick(p, lbl)

            btn.clicked.connect(_triggered)
            grid.addWidget(btn, idx // 6, idx % 6)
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
        self._line_rgb = st.get("line_rgb")

        clr_row = QHBoxLayout()
        self.fill_btn = QPushButton("Fill Color...", self)
        self.fill_btn.clicked.connect(self._pick_fill)
        self.line_btn = QPushButton("Border Color...", self)
        self.line_btn.clicked.connect(self._pick_line)
        clr_row.addWidget(self.fill_btn)
        clr_row.addWidget(self.line_btn)
        form.addRow("Colors:", clr_row)

        self.line_width_spin = QDoubleSpinBox(self)
        self.line_width_spin.setRange(0.25, 20.0)
        self.line_width_spin.setValue(float(st.get("line_width_pt") or 1.25))
        form.addRow("Line Width (pt):", self.line_width_spin)

        self.rot_spin = QDoubleSpinBox(self)
        self.rot_spin.setRange(0.0, 359.9)
        self.rot_spin.setValue(float((self._cur or {}).get("rotation_deg") or 0.0))
        form.addRow("Rotation (deg):", self.rot_spin)
        root.addLayout(form)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            Qt.Orientation.Horizontal,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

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
            style: dict[str, Any] = {"line_width_pt": self.line_width_spin.value()}
            if self._fill_rgb is not None:
                style["fill_rgb"] = self._fill_rgb
            if self._line_rgb is not None:
                style["line_rgb"] = self._line_rgb
            self._bridge.update_drawing(
                self._drawing_id,
                sheet=self._sheet,
                text=self.text_edit.toPlainText(),
                preset=str(self.preset_combo.currentData()),
                rotation_deg=self.rot_spin.value(),
                style=style,
            )
        except Exception as exc:
            QMessageBox.warning(self, "Shape Edit Error", str(exc))
            return
        super().accept()


DrawingToolsDialog = ShapeEditDialog
